import { defineConfig } from "vitest/config";

export default defineConfig({
  test: { include: ["{sidecar,scripts,controller}/test/**/*.test.ts"] },
});
