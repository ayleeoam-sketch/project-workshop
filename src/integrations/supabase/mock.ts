// In-memory fallback stub used only when Supabase environment variables are not configured.
// Allows the app to boot cleanly in environments without an attached Supabase project.

const NOT_CONFIGURED_MESSAGE =
  "Supabase is not configured. Set VITE_SUPABASE_URL and VITE_SUPABASE_PUBLISHABLE_KEY in your environment to connect.";

type QueryResult = {
  data: unknown;
  count: number;
  error: null;
};

function createQueryBuilder(isSingle = false) {
  const result = (): QueryResult => ({
    data: isSingle ? null : [],
    count: 0,
    error: null,
  });

  const builder: Record<string, unknown> = {
    select: () => createQueryBuilder(false),
    insert: () => createQueryBuilder(false),
    update: () => createQueryBuilder(false),
    upsert: () => createQueryBuilder(false),
    delete: () => createQueryBuilder(false),
    eq: () => builder,
    neq: () => builder,
    gt: () => builder,
    gte: () => builder,
    lt: () => builder,
    lte: () => builder,
    like: () => builder,
    ilike: () => builder,
    in: () => builder,
    is: () => builder,
    order: () => builder,
    limit: () => builder,
    range: () => builder,
    single: () => Promise.resolve({ data: null, count: 0, error: null }),
    maybeSingle: () => Promise.resolve({ data: null, count: 0, error: null }),
    then: (
      onfulfilled?: ((value: QueryResult) => unknown) | null,
      onrejected?: ((reason: unknown) => unknown) | null,
    ) => Promise.resolve(result()).then(onfulfilled, onrejected),
  };

  return builder;
}

export function createMockSupabaseClient<T>(): T {
  const notConfiguredError = () => new Error(NOT_CONFIGURED_MESSAGE);

  const client = {
    auth: {
      getUser: async () => ({ data: { user: null }, error: null }),
      getSession: async () => ({ data: { session: null }, error: null }),
      getClaims: async () => ({ data: null, error: notConfiguredError() }),
      onAuthStateChange: () => ({
        data: {
          subscription: {
            unsubscribe: () => {},
          },
        },
      }),
      signInWithPassword: async () => ({
        data: { user: null, session: null },
        error: notConfiguredError(),
      }),
      signUp: async () => ({
        data: { user: null, session: null },
        error: notConfiguredError(),
      }),
      signOut: async () => ({ error: null }),
      admin: {
        createUser: async () => ({ data: { user: null }, error: notConfiguredError() }),
        updateUserById: async () => ({ data: { user: null }, error: notConfiguredError() }),
      },
    },
    from: () => createQueryBuilder(false),
    rpc: async (fn: string) => ({
      data: fn === "admin_exists" ? true : false,
      error: null,
    }),
    storage: {
      from: () => ({
        download: async () => ({ data: null, error: notConfiguredError() }),
        upload: async () => ({ data: null, error: notConfiguredError() }),
        remove: async () => ({ data: null, error: null }),
      }),
    },
  };

  return client as unknown as T;
}
