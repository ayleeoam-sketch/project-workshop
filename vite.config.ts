// @lovable.dev/vite-tanstack-config already includes the following — do NOT add them manually
// or the app will break with duplicate plugins:
//   - TanStack devtools (dev-only, first), tanstackStart, viteReact, tailwindcss, tsConfigPaths,
//     nitro (build-only using cloudflare as a default target), VITE_* env injection, @ path alias,
//     React/TanStack dedupe, error logger plugins, and sandbox detection (port/host/strictPort).
// You can pass additional config via defineConfig({ vite: { ... }, etc... }) if needed.
import { existsSync, readFileSync } from "node:fs";
import { resolve } from "node:path";
import { parseEnv } from "node:util";
import { defineConfig } from "@lovable.dev/vite-tanstack-config";

const SERVER_ENV_KEYS = [
  "SUPABASE_URL",
  "SUPABASE_PUBLISHABLE_KEY",
  "SUPABASE_SERVICE_ROLE_KEY",
  "SUPABASE_PROJECT_ID",
  "DOCX_RENDER_WORKER_URL",
  "DOCX_RENDER_WORKER_TOKEN",
  "DOCX_RENDER_TIMEOUT_MS",
  "DOCX_RENDER_MAX_MB",
  "CLOUDCONVERT_API_KEY",
] as const;

function loadDevServerEnv() {
  const envPath = resolve(process.cwd(), ".env.local");
  if (!existsSync(envPath)) return;
  const parsed = parseEnv(readFileSync(envPath, "utf8"));
  for (const key of SERVER_ENV_KEYS) {
    const value = parsed[key];
    if (value !== undefined && process.env[key] === undefined) {
      process.env[key] = value;
    }
  }
}

export default defineConfig({
  nitro: {
    preset: "node-server",
  },
  vite: {
    server: {
      host: "0.0.0.0",
      port: 3000,
      allowedHosts: true,
    },
    plugins: [
      {
        name: "load-dev-server-env",
        config(_, { command, mode }) {
          if (
            command === "serve" &&
            mode !== "production" &&
            process.env["NODE_ENV"] !== "production"
          ) {
            loadDevServerEnv();
          }
        },
      },
    ],
  },
  tanstackStart: {
    // Redirect TanStack Start's bundled server entry to src/server.ts (our SSR error wrapper).
    // nitro/vite builds from this
    server: { entry: "server" },
  },
});
