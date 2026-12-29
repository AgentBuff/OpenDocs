import { createRequire } from "node:module";
import { dirname, join } from "node:path";
import { readFileSync, readdirSync } from "node:fs";
import type { Plugin } from "vite";

// Only ship PDF.js resources with known static filenames. CJK CMaps and
// compressed image decoders must also work on a disconnected deployment.
export function localPdfAssets(): Plugin {
  const root = dirname(createRequire(import.meta.url).resolve("pdfjs-dist/package.json"));
  const files = new Map<string, string>();
  for (const dir of ["cmaps", "standard_fonts", "iccs", "wasm"]) {
    for (const file of readdirSync(join(root, dir), { withFileTypes: true })) {
      if (file.isFile()) files.set("/pdf-resources/" + dir + "/" + file.name, join(root, dir, file.name));
    }
  }
  files.set("/pdf-resources/LICENSE", join(root, "LICENSE"));
  return {
    name: "agentbuff-pdf-resources",
    configureServer(server) {
      server.middlewares.use((req, res, next) => {
        const path = files.get(req.url?.split("?")[0] ?? "");
        if (!path) return next();
        res.setHeader(
          "Content-Type",
          path.endsWith(".wasm")
            ? "application/wasm"
            : path.endsWith(".js")
              ? "application/javascript"
              : "application/octet-stream",
        );
        res.end(readFileSync(path));
      });
    },
    generateBundle() {
      for (const [url, path] of files)
        this.emitFile({ type: "asset", fileName: url.slice(1), source: readFileSync(path) });
    },
  };
}
