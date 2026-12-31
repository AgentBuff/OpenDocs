import { localWps } from "./local-wps.plugin.js";
import { localPdfAssets } from "./pdf-assets.plugin.js";
import { localOcrAssets } from "./ocr-assets.plugin.js";
import react from "@vitejs/plugin-react";
import { fileURLToPath } from "node:url";
import { searchForWorkspaceRoot, defineConfig, type Plugin } from "vite";
import { readFileSync } from "node:fs";
import { createHash } from "node:crypto";

function offlineShell(): Plugin {
  const template = () => readFileSync(new URL("./offline-worker.template.js", import.meta.url), "utf8");
  const source = (name: string, assets: string[]) => template().replace("__OO_CACHE_NAME__", name).replace("__OO_SHELL_ASSETS__", JSON.stringify(assets));
  const devCacheName = `open-office-shell-dev-${Date.now().toString(36)}`;
  const devCacheCleanup = `\nself.addEventListener("activate",event=>{event.waitUntil(caches.keys().then(names=>Promise.all(names.filter(n=>n.startsWith("open-office-shell-dev-")&&n!==CACHE).map(n=>caches.delete(n)))).catch(()=>undefined));});\n`;
  return {
    name: "open-office-offline-shell",
    transformIndexHtml(_html, context) {
      if (!context.server) return;
      // Dev serves hundreds of separate modules before main.tsx can register
      // the shell observer. Keep those URLs past the default 250-entry buffer.
      // Production precaches the emitted bundle from generateBundle instead.
      return [{ tag: "script", injectTo: "head-prepend", children: "performance.setResourceTimingBufferSize?.(4096)" }];
    },
    configureServer(server) {
      server.middlewares.use((request, response, next) => {
        if (request.url?.split("?")[0] !== "/oo-offline-worker.js") return next();
        response.setHeader("Content-Type", "application/javascript");
        response.setHeader("Cache-Control", "no-store");
        response.end(source(devCacheName, ["/"]) + devCacheCleanup);
      });
    },
    generateBundle(_options, bundle) {
      const assets = Object.keys(bundle).filter(file => !file.startsWith("ocr/") && !file.startsWith("pdf-resources/") && /\.(?:js|css|wasm)$/.test(file)).map(file => `/${file}`);
      const version = createHash("sha256").update(JSON.stringify(assets)).digest("hex").slice(0, 16);
      this.emitFile({type:"asset", fileName:"oo-offline-worker.js", source:source(`open-office-shell-${version}`, ["/", ...assets])});
    },
  };
}

const API_TARGET = process.env.OO_API ?? "http://127.0.0.1:8787";

export default defineConfig({
  base: process.env.VITE_BASE_PATH || "/",
  plugins: [localWps(API_TARGET), react(), localOcrAssets(), localPdfAssets(), offlineShell()],
  server: {
    fs: {
      allow: [
        searchForWorkspaceRoot(process.cwd()),
        fileURLToPath(new URL("../../../../packages", import.meta.url)),
        fileURLToPath(new URL("../../../shared/diagram-shapes.json", import.meta.url)),
        fileURLToPath(new URL("../../../shared/document-styles.json", import.meta.url)),
        fileURLToPath(new URL("../../../shared/document-shapes.json", import.meta.url)),
      ],
    },
    // 固定绑定本地 IPv4，避免 Vite 自动落到 IPv6 或占用其它服务的端口。
    host: "127.0.0.1",
    port: 5174,
    strictPort: true,
    // 走代理而不是直连后端，前端代码里就不必区分开发和生产的 API 地址。
    proxy: {
      "/api": { target: API_TARGET, changeOrigin: true },
    },
  },
  worker: { format: "es" },
  build: { target: "es2022" },
});
