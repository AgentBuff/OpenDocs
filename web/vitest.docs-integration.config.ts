import { defineConfig } from "vitest/config";

export default defineConfig({
  test: { include: ["apps/editor/integration/**/*.test.tsx"] },
});
