import { defineConfig } from "vitest/config";

export default defineConfig({
  test: { include: ["{sidecar,scripts}/test/**/*.test.ts"] },
});
