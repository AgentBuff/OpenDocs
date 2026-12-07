import { createRequire } from "node:module";
import { dirname, join } from "node:path";
import { readFileSync, readdirSync } from "node:fs";
import type { Plugin } from "vite";

const require = createRequire(import.meta.url);
/** Fixed dependency bytes are shipped with the app. No user image or runtime model request leaves this origin. */
export function localOcrAssets(): Plugin {
  const assets = new Map<string, { file: string; type: string }>();
  const root = (name: string) => dirname(require.resolve(`${name}/package.json`));
  const add = (name: string, file: string, type: string) => assets.set(`/ocr/v7/${name}`, { file, type });
  add("worker.min.js", join(root("tesseract.js"), "dist/worker.min.js"), "application/javascript");
  add("LICENSE-tesseract.txt", join(root("tesseract.js"), "LICENSE.md"), "text/plain");
  const core = root("tesseract.js-core");
  // Include scalar, SIMD and relaxed-SIMD choices; the official loader chooses the compatible variant.
  for (const file of readdirSync(core).filter(file => /^tesseract-core.*\.wasm(?:\.js)?$/.test(file))) add(`core/${file}`, join(core, file), file.endsWith(".js") ? "application/javascript" : "application/wasm");
  add("LICENSE-core-and-tessdata.txt", join(core, "LICENSE"), "text/plain");
  for (const language of ["eng", "chi_sim"]) add(`lang/${language}.traineddata.gz`, join(root(`@tesseract.js-data/${language}`), `4.0.0_best_int/${language}.traineddata.gz`), "application/gzip");
  return {
    name: "open-office-local-ocr",
    configureServer(server) {
      server.middlewares.use((request, response, next) => {
        const asset = assets.get(request.url?.split("?")[0] ?? "");
        if (!asset) return next();
        response.setHeader("Content-Type", asset.type);
        response.setHeader("Cache-Control", "public, max-age=31536000, immutable");
        response.end(readFileSync(asset.file));
      });
    },
    generateBundle() { for (const [path, asset] of assets) this.emitFile({ type: "asset", fileName: path.slice(1), source: readFileSync(asset.file) }); },
  };
}
