-- Phase 1: Foundation, Environment & Security Hardening (additive, idempotent)
-- IMPORTANT: Review carefully and execute manually in Supabase SQL Editor.
-- Do NOT modify 0000_migration.sql.
--
-- Shared PostgreSQL transaction-level advisory lock key for all admin count /
-- role / status / first-admin bootstrap mutations:
--   918273645  (pg_advisory_xact_lock(918273645))

begin;

-- 1. Safe UUID cast helper (returns NULL instead of throwing on non-UUID storage paths)
create or replace function public.try_cast_uuid(_value text)
returns uuid
language plpgsql
immutable
as $$
begin
  if _value is null or btrim(_value) = '' then
    return null;
  end if;
  return _value::uuid;
exception when invalid_text_representation then
  return null;
end $$;

grant execute on function public.try_cast_uuid(text) to authenticated, service_role;

-- 2. Fix unsafe UUID cast in templates storage read policy
drop policy if exists "assigned staff read template files" on storage.objects;
create policy "assigned staff read template files"
  on storage.objects
  for select
  to authenticated
  using (
    bucket_id = 'templates'
    and public.try_cast_uuid((storage.foldername(name))[1]) is not null
    and public.can_use_template(public.try_cast_uuid((storage.foldername(name))[1]), auth.uid())
  );

-- 3. Serialize first-admin bootstrap with shared transaction-level advisory lock
create or replace function public.handle_new_user()
returns trigger
language plpgsql
security definer
set search_path = public
as $$
declare
  has_admin boolean;
begin
  perform pg_advisory_xact_lock(918273645);

  select exists (
    select 1 from public.user_roles where role = 'admin'
  ) into has_admin;

  if has_admin and coalesce(new.raw_app_meta_data->>'created_by_admin', 'false') <> 'true' then
    raise exception 'Public sign-up is disabled. Ask an administrator for an account.';
  end if;

  insert into public.profiles (id, full_name, email)
  values (new.id, coalesce(new.raw_user_meta_data->>'full_name', ''), coalesce(new.email, ''));

  insert into public.user_roles (user_id, role)
  values (new.id, case when has_admin then 'staff'::public.app_role else 'admin'::public.app_role end);

  return new;
end $$;

-- 4. Atomic role update with shared transaction-level advisory lock & last-active-admin guard
create or replace function public.set_user_role_atomic(_user_id uuid, _new_role public.app_role)
returns void
language plpgsql
security definer
set search_path = public
as $$
declare
  active_admin_count int;
  is_target_active_admin boolean;
begin
  if _user_id is null then
    raise exception 'Invalid user ID.';
  end if;

  -- Acquire shared lock before profile-existence and last-admin checks
  perform pg_advisory_xact_lock(918273645);

  if not exists (select 1 from public.profiles where id = _user_id) then
    raise exception 'User not found.';
  end if;

  select exists (
    select 1
    from public.user_roles ur
    join public.profiles p on p.id = ur.user_id
    where ur.user_id = _user_id
      and ur.role = 'admin'
      and p.status = 'active'
  ) into is_target_active_admin;

  if is_target_active_admin and _new_role <> 'admin' then
    select count(*)
    into active_admin_count
    from public.user_roles ur
    join public.profiles p on p.id = ur.user_id
    where ur.role = 'admin'
      and p.status = 'active';

    if active_admin_count <= 1 then
      raise exception 'Cannot demote the last active administrator.';
    end if;
  end if;

  delete from public.user_roles where user_id = _user_id;
  insert into public.user_roles (user_id, role) values (_user_id, _new_role);
end $$;

revoke all on function public.set_user_role_atomic(uuid, public.app_role) from public, anon, authenticated;
grant execute on function public.set_user_role_atomic(uuid, public.app_role) to service_role;

-- 5. Atomic status update with shared transaction-level advisory lock & last-active-admin guard
create or replace function public.set_user_status_atomic(_user_id uuid, _status text)
returns void
language plpgsql
security definer
set search_path = public
as $$
declare
  active_admin_count int;
  is_target_active_admin boolean;
begin
  if _user_id is null then
    raise exception 'Invalid user ID.';
  end if;

  if _status not in ('active', 'suspended') then
    raise exception 'Invalid status.';
  end if;

  -- Acquire shared lock before profile-existence and last-admin checks
  perform pg_advisory_xact_lock(918273645);

  if not exists (select 1 from public.profiles where id = _user_id) then
    raise exception 'User not found.';
  end if;

  select exists (
    select 1
    from public.user_roles ur
    join public.profiles p on p.id = ur.user_id
    where ur.user_id = _user_id
      and ur.role = 'admin'
      and p.status = 'active'
  ) into is_target_active_admin;

  if is_target_active_admin and _status = 'suspended' then
    select count(*)
    into active_admin_count
    from public.user_roles ur
    join public.profiles p on p.id = ur.user_id
    where ur.role = 'admin'
      and p.status = 'active';

    if active_admin_count <= 1 then
      raise exception 'Cannot suspend the last active administrator.';
    end if;
  end if;

  update public.profiles
  set status = _status,
      updated_at = now()
  where id = _user_id;
end $$;

revoke all on function public.set_user_status_atomic(uuid, text) from public, anon, authenticated;
grant execute on function public.set_user_status_atomic(uuid, text) to service_role;

-- 6. Strengthen activity_logs RLS: validate permitted action/entity combinations
--    and block non-admin users from spoofing administrative, template, or settings logs.
drop policy if exists "log own actions" on public.activity_logs;
create policy "log own actions"
  on public.activity_logs
  for insert
  to authenticated
  with check (
    actor_id = auth.uid()
    and public.is_active_user(auth.uid())
    and (
      -- Legitimate client-side document generation logs allowed for any active user
      (entity_type = 'document' and action = 'Generated document')
      or (entity_type = 'batch' and action = 'Bulk generated')
      -- Administrative client-side actions restricted to active admins with valid combos
      or (
        public.is_admin(auth.uid())
        and (
          (entity_type = 'document' and action = 'Deleted document')
          or (entity_type = 'template' and action in (
            'Created template',
            'Updated template',
            'Deleted template',
            'Uploaded template version',
            'Updated template fields',
            'Updated template assignments',
            'Activated template',
            'Archived template'
          ))
          or (entity_type = 'settings' and action = 'Updated settings')
        )
      )
    )
  );

commit;

-- ============================================================================
-- ROLLBACK SQL (run manually ONLY if reverting 0001_phase1_hardening.sql)
--
-- IMPORTANT SAFETY NOTE:
-- Do NOT restore the original unsafe direct `((storage.foldername(name))[1])::uuid`
-- cast from 0000_migration.sql. That cast throws Postgres error 22P02 if any
-- root-level or non-UUID folder exists in the `templates` bucket.
-- Preserve `public.try_cast_uuid(text)` and the safe `"assigned staff read
-- template files"` storage policy during rollback unless a separate, explicitly
-- documented decision confirms zero non-UUID objects exist.
-- ============================================================================
-- begin;
--
-- drop policy if exists "log own actions" on public.activity_logs;
-- create policy "log own actions" on public.activity_logs
--   for insert to authenticated
--   with check (actor_id = auth.uid() and public.is_active_user(auth.uid()));
--
-- drop function if exists public.set_user_status_atomic(uuid, text);
-- drop function if exists public.set_user_role_atomic(uuid, public.app_role);
--
-- create or replace function public.handle_new_user()
-- returns trigger language plpgsql security definer set search_path = public as $$
-- declare has_admin boolean;
-- begin
--   select exists (select 1 from public.user_roles where role = 'admin') into has_admin;
--   if has_admin and coalesce(new.raw_app_meta_data->>'created_by_admin','false') <> 'true' then
--     raise exception 'Public sign-up is disabled. Ask an administrator for an account.';
--   end if;
--   insert into public.profiles (id, full_name, email)
--   values (new.id, coalesce(new.raw_user_meta_data->>'full_name', ''), coalesce(new.email, ''));
--   insert into public.user_roles (user_id, role)
--   values (new.id, case when has_admin then 'staff'::public.app_role else 'admin'::public.app_role end);
--   return new;
-- end $$;
--
-- -- Intentionally preserving public.try_cast_uuid(text) and the safe
-- -- "assigned staff read template files" storage policy to avoid reintroducing
-- -- unsafe direct ::uuid casting on storage paths.
--
-- commit;
