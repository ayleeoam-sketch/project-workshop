# AY-LEE LibreOffice DOCX Rendering Worker

Self-hosted HTTP worker that converts DOCX templates and filled DOCX previews into Print-Layout PDFs using headless LibreOffice Writer.

- **No paid third-party APIs**
- **No external npm dependencies**
- **Non-root, read-only container filesystem** with ephemeral `/tmp` tmpfs
- **Per-request isolated LibreOffice profile** and automatic temp-file cleanup
- **Original DOCX files are never modified** and downloads remain DOCX

## Quick Start (Docker Compose)

1. Generate a shared Bearer token:
   ```bash
   export RENDER_WORKER_TOKEN="$(openssl rand -hex 32)"
   ```
2. Build and start the worker:
   ```bash
   cd services/docx-renderer
   docker compose up -d --build
   ```
3. Verify health:
   ```bash
   curl http://127.0.0.1:8080/health
   ```
4. Configure the AY-LEE app server environment (never expose these as `VITE_*` variables):
   ```env
   DOCX_RENDER_WORKER_URL=https://renderer.your-domain.internal
   DOCX_RENDER_WORKER_TOKEN=<same secret token>
   DOCX_RENDER_TIMEOUT_MS=30000
   DOCX_RENDER_MAX_MB=25
   ```

## Production Hosting Notes

- Recommended minimum resources: **1–2 vCPU, 1.5–2 GB RAM** per worker replica (LibreOffice Writer needs ~350–700 MB per concurrent conversion).
- Keep the worker on a **private network** or behind TLS termination with a strong `RENDER_WORKER_TOKEN`.
- For platforms like **Google Cloud Run**, **Fly.io**, **Railway**, or **ECS/Fargate**, deploy this directory directly using `Dockerfile` with `PORT=8080`, `RENDER_WORKER_TOKEN` stored in a secret manager, and `concurrency=2` per instance.

## API

- `GET /health` → Returns `{ ok, engine, active, queued, authConfigured }`.
- `POST /render` → Accepts raw DOCX binary (`application/vnd.openxmlformats-officedocument.wordprocessingml.document`) with `Authorization: Bearer <RENDER_WORKER_TOKEN>`. Returns raw `application/pdf` bytes.

## Font Compatibility

The image installs open-source metric-compatible font substitutes:
- `Carlito` (metric-compatible with **Calibri**)
- `Caladea` (metric-compatible with **Cambria**)
- `Liberation` (metric-compatible with **Arial**, **Times New Roman**, **Courier New**)
- `Noto Core` and `DejaVu` (broad international and symbol coverage)

Exact line breaks and kerning can still vary slightly from Microsoft Word if a template uses proprietary commercial fonts (such as licensed Microsoft fonts or custom corporate fonts) that are not installed inside the container.
