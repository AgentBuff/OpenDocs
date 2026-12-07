import { localOcrAssets } from "./ocr-assets.plugin.js";
import react from "@vitejs/plugin-react";
import { defineConfig, type Plugin } from "vite";
import { readFileSync } from "node:fs";
import { createHash } from "node:crypto";

function offlineShell(): Plugin {
  const template = () => readFileSync(new URL("./offline-worker.template.js", import.meta.url), "utf8");
  const source = (name: string, assets: string[]) => template().replace("__OO_CACHE_NAME__", name).replace("__OO_SHELL_ASSETS__", JSON.stringify(assets));
  return {
    name: "open-office-offline-shell",
    configureServer(server) {
      server.middlewares.use((request, response, next) => {
        if (request.url?.split("?")[0] !== "/oo-offline-worker.js") return next();
        response.setHeader("Content-Type", "application/javascript");
        response.setHeader("Cache-Control", "no-store");
        response.end(source("open-office-shell-dev-v1", ["/"]));
      });
    },
    generateBundle(_options, bundle) {
      const assets = Object.keys(bundle).filter(file => !file.startsWith("ocr/") && /\.(?:js|css|wasm)$/.test(file)).map(file => `/${file}`);
      const version = createHash("sha256").update(JSON.stringify(assets)).digest("hex").slice(0, 16);
      this.emitFile({type:"asset", fileName:"oo-offline-worker.js", source:source(`open-office-shell-${version}`, ["/", ...assets])});
    },
  };
}

const API_TARGET = process.env.OO_API ?? "http://127.0.0.1:8787";

export default defineConfig({
  plugins: [react(), localOcrAssets(), offlineShell()],
  server: {
    // 固定绑定本地 IPv4，避免 Vite 自动落到 IPv6 或占用其它服务的端口。
    host: "127.0.0.1",
    port: 5174,
    // 走代理而不是直连后端，前端代码里就不必区分开发和生产的 API 地址。
    proxy: {
      "/api": { target: API_TARGET, changeOrigin: true },
    },
  },
  worker: { format: "es" },
  build: { target: "es2022" },
});
