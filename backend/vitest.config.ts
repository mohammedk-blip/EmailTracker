import { cloudflareTest, readD1Migrations } from "@cloudflare/vitest-plugin";
import { defineConfig } from "vitest/config";

export default defineConfig(async () => {
  const migrations = await readD1Migrations("./migrations");
  return {
    plugins: [
      cloudflareTest({
        wrangler: { configPath: "./wrangler.jsonc" },
        miniflare: {
          bindings: {
            API_KEY: "test-key",
            LINK_SIGNING_SECRET: "test-link-secret",
            ALLOWED_ORIGINS: "https://addin.test",
            // Pinned so a local .dev.vars (used for the browser e2e tests) can't change test behaviour.
            SENDER_MATCH: "ip_or_ua_network",
            AUTOMATED_WINDOW_SECONDS: "10",
            RETENTION_DAYS: "90",
            SENDER_FINGERPRINT_DAYS: "30",
            TEST_MIGRATIONS: migrations,
          },
        },
      }),
    ],
    test: { setupFiles: ["./test/apply-migrations.ts"] },
  };
});
