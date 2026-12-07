import { execFileSync, spawn } from "node:child_process";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { createInterface } from "node:readline";

/** Carry ordinary HTTP requests to an Axum router when a test environment has no loopback listener. */
export async function openRouterTransport() {
  const metadata = JSON.parse(execFileSync("cargo", ["metadata", "--format-version", "1", "--no-deps"], { encoding: "utf8" })) as { target_directory: string };
  const file = process.platform === "win32" ? "docs_test_transport.exe" : "docs_test_transport";
  const dataDir = await mkdtemp(join(tmpdir(), "oo-docs-integration-"));
  const server = spawn(resolve(metadata.target_directory, "debug", "examples", file), [dataDir], { stdio: ["pipe", "pipe", "inherit"] });
  const closed = new Promise<void>(resolve => server.once("close", () => resolve()));
  const lines = createInterface({ input: server.stdout });
  const pending = new Map<number, { resolve: (response: Response) => void; reject: (error: Error) => void }>();
  let seq = 0;
  let transportFailure: Error | undefined;
  const rejectPending = (error: Error) => {
    transportFailure = error;
    for (const request of pending.values()) request.reject(error);
    pending.clear();
  };
  server.on("close", code => rejectPending(new Error(`Docs test transport exited (${code})`)));
  server.on("error", rejectPending);
  server.stdin.on("error", rejectPending);
  lines.on("line", line => {
    const item = JSON.parse(line) as { seq: number; status: number; headers: Record<string, string>; body: number[] };
    const body = [204, 205, 304].includes(item.status) ? null : Uint8Array.from(item.body);
    pending.get(item.seq)?.resolve(new Response(body, { status: item.status, headers: item.headers }));
    pending.delete(item.seq);
  });

  const fetchRequest: typeof fetch = async (input, init) => {
    const request = new Request(input instanceof Request ? input : new URL(String(input), "http://localhost"), init);
    const path = new URL(request.url);
    const number = ++seq;
    const message = JSON.stringify({
      seq: number, uri: path.pathname + path.search, method: request.method,
      headers: Object.fromEntries(request.headers), body: [...new Uint8Array(await request.arrayBuffer())],
    });
    if (transportFailure) throw transportFailure;
    return new Promise<Response>((resolve, reject) => {
      pending.set(number, { resolve, reject });
      server.stdin.write(message + "\n");
    });
  };
  const close = async () => {
    server.stdin.end();
    try { await closed; }
    finally {
      lines.close();
      await rm(dataDir, { recursive: true, force: true });
    }
  };
  return { fetchRequest, close };
}
