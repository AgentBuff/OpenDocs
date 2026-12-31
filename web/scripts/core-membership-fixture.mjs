import { randomBytes } from "node:crypto";
import assert from "node:assert/strict";
import { expect } from "@playwright/test";

// This fixture only receives the isolated H2 issuer created by test-core-login.
export async function membership({ browser, issuer, office, api, ownerToken, tenant, id, tokenKey, menu }) {
  const admin = async (method, path, body) => {
    const response = await fetch(issuer + "/api/v1" + path, { method, redirect: "error",
      headers: { authorization: "Bearer " + ownerToken, "content-type": "application/json" },
      body: JSON.stringify(body) });
    assert.equal(response.status, 200, method + " " + path);
    const result = await response.json();
    assert.equal(result.code, 0, method + " " + path);
    return result.data;
  };
  const username = "docs_member";
  const password = randomBytes(18).toString("hex");
  const member = await admin("POST", "/users", { username, password, joinTenantId: tenant, tenantRole: "member" });
  assert.ok(member.id);
  const path = "/api/artifacts/" + id;
  const grant = await fetch(api + path + "/collaborators/" + member.id, { method: "PUT", redirect: "error",
    headers: { authorization: "Bearer " + ownerToken, "content-type": "application/json" },
    body: JSON.stringify({ role: "editor" }) });
  assert.equal(grant.status, 204);

  const context = await browser.newContext({ serviceWorkers: "block" });
  try {
    await context.route("**/*", route => [office, issuer].includes(new URL(route.request().url()).origin)
      ? route.continue() : route.abort());
    const page = await context.newPage();
    page.setDefaultTimeout(10000);
    await page.goto(office);
    await page.locator('input[name="username"]').waitFor();
    assert.equal(new URL(page.url()).origin, issuer);
    await page.locator('input[name="username"]').fill(username);
    await page.locator('input[name="password"]').fill(password);
    await page.locator("#loginForm button[type=submit]").click();
    await expect(menu(page)).toBeVisible({ timeout: 15000 });
    const token = await page.evaluate(key => JSON.parse(localStorage.getItem(key)).accessToken, tokenKey);
    const headers = { authorization: "Bearer " + token };
    const get = tail => fetch(api + path + tail, { headers, redirect: "error" });
    const before = await get("/snapshot");
    assert.equal(before.status, 200);
    const original = (await before.json()).artifact;
    await page.goto(office + "/?doc=" + id);
    await expect(page.locator(".block-row__content").first()).toHaveText("core-session-check");
    const stream = await get("/event-stream");
    assert.equal(stream.status, 200);
    const reader = stream.body.getReader();
    try {
      assert.equal((await reader.read()).done, false);
      await admin("PUT", "/users/" + member.id, { status: 0 });
      const revoked = await get("/snapshot");
      assert.ok([401, 403].includes(revoked.status), "disabled H2 member still reads the document: " + revoked.status);
      const write = await fetch(api + path, { method: "PATCH", redirect: "error", headers: {
        ...headers, "content-type": "application/json", "if-match": '"' + original.revision + '"',
      }, body: JSON.stringify({ title: "禁止写入" }) });
      assert.ok([401, 403].includes(write.status), "disabled H2 member can still submit changes");
      const closed = (async () => { while (!(await reader.read()).done) { /* drain already buffered events */ } })();
      let timer;
      try {
        await Promise.race([closed, new Promise((_, reject) => {
          timer = setTimeout(() => reject(new Error("event stream remained open after disable")), 5000);
        })]);
      } finally { clearTimeout(timer); }
      await expect(page.locator(".block-row__content")).toHaveCount(0, { timeout: 8000 });
      await expect(page.locator("#oo-forbidden-title")).toBeVisible();
      assert.equal(await page.evaluate(key => localStorage.getItem(key) === null, tokenKey), true);
    } finally { await reader.cancel(); }
    // A second tab can still present a valid SSO cookie after the account was disabled.
    const peer = await context.newPage();
    const exchange = peer.waitForResponse(r => r.url() === issuer + "/oauth2/token" && r.request().method() === "POST");
    await peer.goto(office);
    const denied = await exchange;
    assert.equal(denied.status(), 400);
    assert.equal((await denied.json()).error, "invalid_grant");
    await peer.close();
    await admin("PUT", "/users/" + member.id, { status: 1 });
    const reauthenticate = async () => {
      const stale = await get("/snapshot");
      assert.ok([401, 403].includes(stale.status), "restored membership revived a revoked token");
      await page.goto(office);
      await expect(menu(page)).toBeVisible({ timeout: 15000 });
      headers.authorization = "Bearer " + await page.evaluate(
        key => JSON.parse(localStorage.getItem(key)).accessToken, tokenKey);
    };
    await reauthenticate();
    const restored = await get("/snapshot");
    assert.equal(restored.status, 200);
    assert.deepEqual((await restored.json()).artifact, original);
    await page.goto(office);
    await expect(menu(page)).toBeVisible();
    await admin("DELETE", "/tenants/" + tenant + "/members/" + member.id);
    const departed = await get("/snapshot");
    assert.ok([401, 403].includes(departed.status), "departed member retained document access");
    // No document event stream and no interaction after membership removal.
    await expect(page.locator("#oo-forbidden-title")).toBeVisible({ timeout: 10000 });
    await expect(menu(page)).toHaveCount(0);
    assert.equal(await page.evaluate(key => localStorage.getItem(key) === null, tokenKey), true);
    await admin("POST", "/tenants/" + tenant + "/members", { userId: member.id, tenantRole: "member" });
    await reauthenticate();
    assert.equal((await get("/snapshot")).status, 200);
  } finally { await context.close(); }
}
