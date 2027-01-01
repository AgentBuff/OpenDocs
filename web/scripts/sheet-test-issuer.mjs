// Loopback-only stand-in for Core. The runner signs its own short-lived test
// sessions. No production keys, token endpoints or trusted identity headers.
import { createServer } from "node:http";
import { createPublicKey, verify } from "node:crypto";
export function createTestIssuer(jwk, extraMembers = []) {
  const fixtureMembers = new Set();
  const publicKey = createPublicKey({ format: "jwk", key: jwk });
  return createServer((req, res) => {
    res.setHeader("content-type", "application/json");
    if (req.url === "/.well-known/jwks.json") return res.end(JSON.stringify({ keys: [jwk] }));
    const [header, body, signature] = (req.headers.authorization || "").replace(/^Bearer /, "").split(".");
    if (!signature || !verify("RSA-SHA256", Buffer.from(header + "." + body), publicKey, Buffer.from(signature, "base64url")))
      return res.writeHead(401).end();
    const { sub, tid, apps, testEnabledApps, testActiveTenant } = JSON.parse(Buffer.from(body, "base64url").toString());
    if (req.method === "POST" && req.url === "/fixtures/member") {
      if (tid !== "test-office" || typeof sub !== "string" || !/^[a-zA-Z0-9_-]{1,96}$/.test(sub))
        return res.writeHead(403).end();
      fixtureMembers.add(sub);
      return res.writeHead(204).end();
    }
    if (req.url === "/api/v1/tenants/" + tid + "/members") {
      const roster = new Set([sub, ...extraMembers, "dev-user", "reader", "writer", "second", "trusted", "coordinate-writer",
        "pivot-writer", "shift-readonly", "shift-editor", "design-01", "design-02", "pm-01", "sheet-link-reader", "sheet-link-editor",
        "internal-reader", "internal-editor", "batch-link-editor", "media-reader", "range-window-viewer",
        "cut-editor", "review-reader", "review-editor",
        ...Array.from({ length: 48 }, (_, i) => "roster-worker-" + i)]);
      if (tid === "test-office") {
        for (const user of fixtureMembers) roster.add(user);
        for (const user of [
          "editor", "viewer", "alice", "teammate", "member", "outside-01", "read-only-user", "writer-102",
          "video-reader", "doc-link-reader", "floating-viewer", "shape-connection-viewer", "shape-viewer",
          "box-viewer", "review-writer", "partial-writer", "other-editor", "scan-viewer", "office-reader",
          "pdf-copy-reader", "pdf-reader", "restricted-pdf", "preview-retry", "card-reader", "file-reader",
          "card-editor", "topic-reader", "frame-reader",
        ]) roster.add(user);
      }
      if (tid === "other-office") roster.add("other-tenant-only");
      const data = [...roster].map(userId => ({ tenantId: tid, userId, username: userId, status: 1 }));
      return res.end(JSON.stringify({ code: 0, data }));
    }
    if (req.url !== "/api/v1/directory/me") return res.writeHead(404).end();
    res.end(JSON.stringify({ code: 0, data: { userId: sub, activeTenantId: testActiveTenant ?? tid, enabledApps: testEnabledApps ?? apps ?? ["office"] } }));
  });
}

if (import.meta.main) {
  createTestIssuer(JSON.parse(process.env.SHEET_TEST_JWK))
    .listen(Number(new URL(process.env.CORE_ISSUER).port), "127.0.0.1");
}
