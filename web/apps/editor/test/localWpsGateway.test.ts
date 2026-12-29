import { createServer, type Server, type RequestListener } from "node:http";
import { once } from "node:events";
import { afterEach, describe, expect, it, vi } from "vitest";
import { localPasteHandler } from "../local-wps.plugin.js";

const servers: Server[] = [];
async function start(handler: RequestListener) {
  const server = createServer(handler);
  servers.push(server);
  server.listen(0, "127.0.0.1");
  await once(server, "listening");
  const address = server.address();
  if (!address || typeof address === "string") throw new Error("Missing port");
  return "http://127.0.0.1:" + address.port;
}
afterEach(async () => {
  for (const server of servers.splice(0)) {
    server.close();
    server.closeAllConnections();
    await once(server, "close");
  }
});

const id = "12345678-0000-4000-8000-123456789abc";
const digest = "a".repeat(64);
const grant = { artifactId: id, role: "editor", kind: "document" };
const markup = Buffer.from("<p>图文</p>");
async function harness(target?: string) {
  const access = vi.fn((): number | typeof grant => grant);
  const requests: [string | undefined, string | undefined][] = [];
  const api = await start((req, res) => {
    requests.push([req.url, req.headers.authorization]);
    const result = access();
    if (typeof result === "number") res.writeHead(result);
    res.end(JSON.stringify(result));
  });
  const read = vi.fn(async (_hash: string): Promise<Buffer | null> => markup);
  const prepare = vi.fn(async () => read);
  const handler = localPasteHandler(target ?? api, prepare);
  const origin = await start((req, res) => handler(req, res, () => { res.writeHead(404); res.end(); }));
  const paste = (headers: Record<string, string> = {}, body?: string) =>
    fetch(origin + "/api/local/wps-paste", {
      method: "POST", body, headers: {
        authorization: "Bearer fixture", origin, "sec-fetch-site": "same-origin",
        "x-office-paste-document": id, "x-office-paste-sha256": digest, ...headers,
      },
    });
  return { access, prepare, read, paste, requests };
}

describe("Local WPS and Core artifact access", () => {
  it("checks the same actor and document both before and after conversion", async () => {
    const { paste, requests, read } = await harness();
    const result = await paste();
    expect(result.status).toBe(200);
    expect(result.headers.get("cache-control")).toContain("no-store");
    expect(result.headers.get("x-office-paste-sha256")).toBe(digest);
    expect(await result.text()).toBe(markup.toString());
    expect(read.mock.calls).toEqual([[digest]]);
    expect(requests).toEqual(Array(3).fill(["/api/artifacts/" + id + "/access", "Bearer fixture"]));
    expect((await paste()).status).toBe(200);
    expect(requests).toHaveLength(5);
  });
  it("does not read on unauthorized documents, wrong kinds, or unavailable access checks", async () => {
    const { paste, read, access, prepare } = await harness();
    for (const answer of [401, 403, 404, 503, { ...grant, role: "viewer" },
      { ...grant, kind: "spreadsheet" }, { ...grant, artifactId: "other" }]) {
      access.mockReturnValueOnce(answer);
      expect((await paste()).ok).toBe(false);
    }
    expect(prepare).not.toHaveBeenCalled();
    expect(read).not.toHaveBeenCalled();
  });
  it("does not read when access is revoked while the helper compiles", async () => {
    const { paste, read, access, prepare } = await harness();
    access.mockReturnValueOnce(grant).mockReturnValueOnce(403);
    expect((await paste()).status).toBe(403);
    expect(prepare).toHaveBeenCalledOnce();
    expect(read).not.toHaveBeenCalled();
  });
  it("withholds the result on revocation, token expiry, or changed copies", async () => {
    const { paste, access, read } = await harness();
    expect((await paste()).status).toBe(200);
    read.mockClear();
    for (const code of [401, 403, 503]) {
      access.mockReturnValueOnce(grant).mockReturnValueOnce(code);
      const result = await paste();
      expect(result.status).toBe(code);
      expect(await result.text()).toBe("");
    }
    expect(read).toHaveBeenCalledTimes(3);
    read.mockResolvedValueOnce(null);
    expect((await paste()).status).toBe(409);
  });
  it("rejects untrusted origins, proxies, bodies and incomplete headers before dispatch", async () => {
    const { paste, requests, read } = await harness();
    const cases: Record<string, string>[] = [
      { origin: "http://localhost:1" }, { "x-forwarded-for": "127.0.0.1" },
      { "sec-fetch-site": "cross-site" }, { authorization: "" },
      { "x-office-paste-document": ".." }, { "x-office-paste-sha256": "" },
    ];
    for (const headers of cases) expect((await paste(headers)).ok).toBe(false);
    expect((await paste({}, "clipboard")).status).toBe(400);
    expect(requests).toHaveLength(0);
    expect(read).not.toHaveBeenCalled();
  });
  it("never forwards credentials to a remote backend", async () => {
    const { paste, read } = await harness("https://example.invalid");
    expect((await paste()).status).toBe(404);
    expect(read).not.toHaveBeenCalled();
  });
  it("does not read two clipboard generations concurrently", async () => {
    const { read, paste } = await harness();
    let release!: () => void;
    const waiting = new Promise<void>(resolve => { release = resolve; });
    read.mockImplementationOnce(async () => { await waiting; return markup; });
    const first = paste();
    try {
      await vi.waitFor(() => expect(read).toHaveBeenCalledOnce());
      expect((await paste()).status).toBe(429);
    } finally { release(); }
    expect((await first).status).toBe(200);
  });
});
