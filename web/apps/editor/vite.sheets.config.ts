import config from "./vite.config.js";
import { defineConfig } from "vite";

// Keep the test server independent of the local editor's dependency cache.
export default defineConfig({ ...config, server: { ...config.server, hmr: false }, cacheDir: "node_modules/.vite-sheets" });
