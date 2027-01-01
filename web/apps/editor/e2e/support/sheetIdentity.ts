import { sign } from "node:crypto";

export const sheetIssuer = "http://127.0.0.1:19874";
export const sheetOrigin = "http://127.0.0.1:" + (process.env.OO_E2E_WEB_PORT ?? 15296);
const encode = (obj: object) => Buffer.from(JSON.stringify(obj)).toString("base64url");
type TestClaims = { exp?: number; roles?: string[]; apps?: string[]; tid?: string; testEnabledApps?: string[]; testActiveTenant?: string };
function token(sub: string, claimsOverride?: TestClaims) {
  const head = encode({ alg: "RS256", kid: "sheet-test", typ: "JWT" });
  const claims = encode({ iss: sheetIssuer, sub, tid: "test-office", ttype: "enterprise",
    apps: ["office"], roles: [], exp: Math.floor(Date.now() / 1000) + 3600, ...claimsOverride });
  const input = head + "." + claims;
  return input + "." + sign("RSA-SHA256", Buffer.from(input), process.env.SHEET_TEST_KEY!).toString("base64url");
}
export function sheetHeaders(user: string, claims?: TestClaims): Record<string, string> {
  return { Authorization: "Bearer " + token(user, claims) };
}
export function sheetSession(user: string, claims?: TestClaims, origin = "http://127.0.0.1:" + (process.env.OO_E2E_WEB_PORT ?? 15296)) {
  return sessionForToken(token(user, claims), origin);
}
export function sessionForToken(accessToken: string, origin: string) {
  return { extraHTTPHeaders: {}, storageState: { cookies: [], origins: [{ origin, localStorage: [
    { name: "agentbuff.office.oidc.tokens.v1", value: JSON.stringify({ accessToken, tokenType: "Bearer", obtainedAt: Date.now() }) },
  ] }] } };
}
