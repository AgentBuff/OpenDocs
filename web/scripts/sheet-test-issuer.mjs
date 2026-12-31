// Loopback-only stand-in for Core. The runner signs its own short-lived test
// sessions. No production keys, token endpoints or trusted identity headers.
import { createServer } from "node:http";
import { createPublicKey, verify } from "node:crypto";
const jwk = JSON.parse(process.env.SHEET_TEST_JWK);
const publicKey = createPublicKey({ format: "jwk", key: jwk });
createServer((req, res) => {
  res.setHeader("content-type", "application/json");
  if (req.url === "/.well-known/jwks.json") return res.end(JSON.stringify({ keys: [jwk] }));
  const [header, body, signature] = (req.headers.authorization || "").replace(/^Bearer /, "").split(".");
  if (!signature || !verify("RSA-SHA256", Buffer.from(header + "." + body), publicKey, Buffer.from(signature, "base64url")))
    return res.writeHead(401).end();
  const { sub, tid } = JSON.parse(Buffer.from(body, "base64url").toString());
  if (req.url === "/api/v1/tenants/" + tid + "/members") {
    const roster = new Set([sub, "dev-user", "reader", "writer", "second", "trusted", "coordinate-writer",
      "pivot-writer", "shift-readonly", "shift-editor", "design-01", "design-02", "pm-01", "sheet-link-reader", "sheet-link-editor",
      "internal-reader", "internal-editor", "batch-link-editor", "media-reader", "range-window-viewer",
      "cut-editor", "review-reader", "review-editor",
      ...Array.from({ length: 24 }, (_, i) => "roster-worker-" + i)]);
    const data = [...roster].map(userId => ({ tenantId: tid, userId, username: userId, status: 1 }));
    return res.end(JSON.stringify({ code: 0, data }));
  }
  if (req.url !== "/api/v1/directory/me") return res.writeHead(404).end();
  res.end(JSON.stringify({ code: 0, data: { userId: sub, activeTenantId: tid, enabledApps: ["office"] } }));
}).listen(Number(new URL(process.env.CORE_ISSUER).port), "127.0.0.1");
