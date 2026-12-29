import { execFile } from "node:child_process";
import { mkdtemp, rm } from "node:fs/promises";
import type { IncomingMessage, ServerResponse } from "node:http";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { promisify } from "node:util";
import type { Plugin, PreviewServer, ViteDevServer } from "vite";

const endpoint = "/api/local/wps-paste";
const loopback = new Set(["127.0.0.1", "::1", "::ffff:127.0.0.1"]);
const localNames = ["localhost", "127.0.0.1", "[::1]"];
const execute = promisify(execFile);
type Reader = (digest: string) => Promise<Buffer | null>;

// The helper is read-only and accepts only the digest on stdin. Never pass
// credentials, browser HTML or local image paths to the child process.
export async function prepareReader(directory: string): Promise<Reader> {
  const output = join(directory, "office-paste");
  const source = fileURLToPath(new URL("../../../scripts/wps-clipboard.swift", import.meta.url));
  await execute("/usr/bin/swiftc", ["-D", "OFFICE_PASTE", source, "-o", output], { timeout: 30000 });
  return digest => new Promise(resolve => {
    const child = execFile(output, [], {
      timeout: 3500, encoding: "buffer", env: {}, maxBuffer: 5_000_000,
    }, (error, data) => resolve(error || !data.length ? null : data));
    child.stdin?.on("error", () => resolve(null));
    child.stdin?.end(digest + "\n");
  });
}

function trustedApi(target: string) {
  try {
    const url = new URL(target);
    return url.protocol === "http:" && ["127.0.0.1", "[::1]"].includes(url.hostname)
      && !url.username && !url.password && url.pathname === "/" && !url.search && !url.hash
      ? url.origin : null;
  } catch { return null; }
}

export function localPasteHandler(target: string, prepare?: () => Promise<Reader>) {
  const api = trustedApi(target);
  let read: Reader | undefined;
  let busy = false;
  return async (req: IncomingMessage, res: ServerResponse, next: () => void) => {
    if (req.url?.split("?")[0] !== endpoint) return next();
    res.setHeader("cache-control", "private, no-store");
    res.setHeader("x-content-type-options", "nosniff");
    const end = (status: number, data?: Buffer) => {
      res.writeHead(status, { "content-type": "text/plain; charset=utf-8" });
      res.end(data);
    };
    const h = req.headers;
    const socket = req.socket;
    if (!prepare || !api || !loopback.has(socket.remoteAddress ?? "") || !loopback.has(socket.localAddress ?? "")) return end(404);
    if (req.method !== "POST" || req.url !== endpoint || h["sec-fetch-site"] !== "same-origin"
      || !localNames.some(host => h.host === host + ":" + socket.localPort)
      || h.origin !== "http://" + h.host
      || Object.keys(h).some(name => name === "forwarded" || name.startsWith("x-forwarded-"))) return end(403);
    const authorization = h.authorization;
    if (!authorization || !/^Bearer [^\s,]+$/.test(authorization)) return end(401);
    const id = h["x-office-paste-document"];
    const digest = h["x-office-paste-sha256"];
    if (typeof id !== "string" || !/^[a-f0-9]{8}-(?:[a-f0-9]{4}-){3}[a-f0-9]{12}$/.test(id)
      || typeof digest !== "string" || !/^[a-f0-9]{64}$/.test(digest)
      || h["transfer-encoding"] || Number(h["content-length"] ?? 0) !== 0) return end(400);
    if (busy) return end(429);
    busy = true;
    try {
      const check = async () => {
        const response = await fetch(api + "/api/artifacts/" + id + "/access", {
          headers: { authorization }, redirect: "error", signal: AbortSignal.timeout(2500),
        });
        if (!response.ok) {
          await response.body?.cancel();
          if (response.status === 401) return 401;
          return [403, 404].includes(response.status) ? 403 : 503;
        }
        const access = await response.json();
        return access.artifactId === id && access.kind === "document"
          && ["owner", "editor"].includes(access.role) ? 200 : 403;
      };
      const before = await check();
      if (res.destroyed) return;
      if (before !== 200) return end(before);
      // Only an authorized editor can start compilation. A cold build may take
      // seconds, so recheck permissions immediately before the first read.
      if (!read) {
        read = await prepare();
        if (res.destroyed) return;
        const ready = await check();
        if (res.destroyed) return;
        if (ready !== 200) return end(ready);
      }
      const data = await read(digest);
      if (res.destroyed) return;
      if (!data) return end(409);
      const after = await check();
      if (res.destroyed) return;
      if (after !== 200) return end(after);
      res.setHeader("x-office-paste-sha256", digest);
      end(200, data);
    } catch {
      if (!res.destroyed) end(503);
    } finally { busy = false; }
  };
}

export function localWps(target: string, buildReader = prepareReader): Plugin {
  function configure(server: ViteDevServer | PreviewServer) {
    const http = server.httpServer;
    if (!http || process.platform !== "darwin" || process.env.OO_WPS_PASTE === "0" || !trustedApi(target)) {
      // Reserve the local route even when disabled. Never let Vite proxy
      // clipboard digests to the configured API.
      server.middlewares.use(localPasteHandler(target));
      return;
    }
    let pending: Promise<Reader> | undefined;
    let closed = false;
    let directory: Promise<string> | undefined;
    const prepare = () => {
      const address = http.address();
      if (closed || !address || typeof address === "string" || !loopback.has(address.address))
        throw new Error("WPS 粘贴仅支持本机服务");
      directory ??= mkdtemp(join(tmpdir(), "office-wps-"));
      pending ??= directory.then(buildReader).catch(error => {
        pending = undefined;
        throw error;
      });
      return pending;
    };
    http.once("close", async () => {
      closed = true;
      await pending?.catch(() => {});
      await directory?.then(dir => rm(dir, { recursive: true, force: true })).catch(() => {});
    });
    server.middlewares.use(localPasteHandler(target, prepare));
  }
  return { name: "office-local-wps", configureServer: configure, configurePreviewServer: configure };
}
