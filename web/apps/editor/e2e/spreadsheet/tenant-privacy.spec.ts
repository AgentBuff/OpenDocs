import { randomUUID } from "node:crypto";
import { expect, test, type APIRequestContext, type APIResponse } from "@playwright/test";
import { sheetHeaders, sheetSession } from "../support/sheetIdentity.js";

test.skip(!process.env.SHEET_TEST_KEY, "需要两个租户的签名测试身份");
const root = "/api/artifacts";
const sheetId = "sheet-1";
const owner = "dev-user";
const writer = "writer";
const peer = "second";
const viewer = "reader";
const records = ["员工编号", "EMP-28376", "EMP-74016"];
const other = "other-office";
const history = "/spreadsheet-cell-history?sheetId=sheet-1&row=1&column=0&expectedRevision=2";
const versions = ["/revisions", "/revisions/2", "/export/xlsx?version=2", history];
const reads = ["", "/access", "/snapshot", "/reviews", "/spreadsheet-protections", "/collaborators",
  "/presence", "/export/csv", "/export/xlsx", ...versions];
const comment = (body: string, mentions: string[] = []) => ({
  body, threadId: randomUUID(), messageId: randomUUID(), mentions,
  anchor: { version: 1, revision: 2, sheetId, row: 1, column: 0 },
});

async function status(response: APIResponse, expected: number) {
  expect(response.status(), response.url()).toBe(expected);
}

async function fixture(request: APIRequestContext) {
  const res = await request.post(root, { data: { kind: "spreadsheet", title: "入职表-" + randomUUID() } });
  await status(res, 201);
  const { id } = await res.json();
  const url = root + "/" + id;
  const transactionId = randomUUID();
  const cleanup = async () => { await status(await request.delete(url), 204); };
  try {
    await status(await request.post(url + "/transactions", {
      headers: { "If-Match": '"1"', "x-transaction-id": transactionId },
      data: { protocolVersion: 1, transactionId, intentId: randomUUID(), artifactId: id, actorId: owner,
        origin: "local", baseRevision: 1, commands: records.map((value, row) => ({
          typeId: "spreadsheet.setCell", commandId: randomUUID(),
          payload: { type: "setCell", sheetId, row, column: 0, value },
        })) },
    }), 200);
    for (const user of [writer, peer, viewer]) {
      await status(await request.put(url + "/collaborators/" + user, { data: { role: user === viewer ? "viewer" : "editor" } }), 204);
    }
    const protect = async () => {
      await status(await request.patch(url + "/spreadsheet-protections", {
        data: { expectedVersion: 0, expectedRevision: 2, sheetId, column: 0, enabled: true, wholeRow: true,
          publicHeader: true, assignments: [{ row: 1, userId: writer }, { row: 2, userId: peer }] },
      }), 200);
    };
    // Notifications cover every workbook shared with this account. Parallel tests
    // must distinguish the protected note from a visible note in another file.
    const oldNote = id + " 旧批注仅供内部核对";
    return { id, url, protect, cleanup, oldNote };
  } catch (reason) { await cleanup(); throw reason; }
}

test("双租户同号的所有者、编辑者、只读成员与租户管理员不能跨租户读写或接收提及", async ({ request }) => {
  const { id, url, cleanup, oldNote } = await fixture(request);
  try {
    await status(await request.post(url + "/reviews", { data: comment(oldNote, [writer]) }), 201);
    expect(await (await request.get(root + "/notifications", { headers: sheetHeaders(writer) })).text()).toContain(oldNote);
    for (const member of [owner, writer, viewer]) {
      const headers = sheetHeaders(member, { tid: other, roles: ["tenant_admin"] });
      const identity = await request.get("/api/auth/me", { headers });
      expect(await identity.json()).toMatchObject({ userId: member, tenantId: other, roles: ["tenant_admin"] });
      for (const path of [root, root + "/notifications"]) {
        const list = await request.get(path, { headers });
        await status(list, 200);
        expect(await list.text()).not.toContain(id);
      }
      for (const part of reads) await status(await request.get(url + part, { headers }), 403);
      await status(await request.put(url + "/collaborators/" + viewer, { headers, data: { role: "editor" } }), 403);
      await status(await request.delete(url + "/collaborators/" + writer, { headers }), 403);
      await status(await request.post(url + "/reviews", { headers, data: comment("跨租户批注") }), 403);
    }
    const stale = sheetHeaders(owner, { testActiveTenant: other });
    const refused = await request.get(url + "/snapshot", { headers: stale });
    await status(refused, 403);
    expect((await refused.json()).code).toBe("core_access_revoked");
    const admin = sheetHeaders("design-02", { roles: ["tenant_admin"] });
    await status(await request.get(url + "/snapshot", { headers: admin }), 403);
    await status(await request.put(url + "/collaborators/other-tenant-only", { data: { role: "viewer" } }), 403);
    const current = await request.get(url + "/reviews", { headers: sheetHeaders(writer) });
    expect((await current.json()).threads).toHaveLength(1);
    expect((await (await request.get(url + "/access", { headers: sheetHeaders(viewer) })).json()).role).toBe("viewer");
  } finally { await cleanup(); }
});

test("名单生效后隔离旧批注、通知、版本和导出，彻底撤权清除已打开的行且重新分享不恢复名单", async ({ request, browser, baseURL }) => {
  const { id, url, protect, cleanup, oldNote } = await fixture(request);
  const page = await browser.newPage({ baseURL, ...sheetSession(writer) });
  try {
    await status(await request.post(url + "/reviews", { data: comment(oldNote, [writer]) }), 201);
    const prior = await request.get(root + "/notifications", { headers: sheetHeaders(writer) });
    await status(prior, 200);
    expect((await prior.json()).items).toContainEqual(expect.objectContaining({ artifactId:id, event:"mention", preview:oldNote }));
    await protect();
    const { unzipSync, strFromU8 } = await import("fflate");
    for (const user of [owner, writer, peer, viewer]) {
      const headers = sheetHeaders(user);
      const allowed = user === owner ? [1, 2] : user === writer ? [1] : user === peer ? [2] : [];
      for (const part of ["/snapshot", "/export/csv", "/export/xlsx", "/export/xlsx?valuesOnly=true"]) {
        const res = await request.get(url + part, { headers });
        await status(res, 200);
        const text = part.includes("xlsx")
          ? Object.values(unzipSync(await res.body())).map(bytes => strFromU8(bytes)).join("\n")
          : await res.text();
        expect(text).toContain(records[0]);
        for (const i of [1, 2]) expect(text.includes(records[i]), user + part + " row " + i).toBe(allowed.includes(i));
        expect(text).not.toContain(oldNote);
      }
      for (const part of versions) await status(await request.get(url + part, { headers }), user === owner ? 200 : 403);
      if (user === owner) continue;
      for (const path of [url + "/reviews", root + "/notifications"]) {
        const res = await request.get(path, { headers });
        await status(res, 200);
        expect(await res.text()).not.toContain(oldNote);
        if (path === root + "/notifications") {
          for (const item of (await res.json()).items) {
            if (item.artifactId === id) expect(item.preview).toBeFalsy();
          }
        }
      }
      await status(await request.post(url + "/reviews", { headers, data: comment("隐私行批注") }), 403);
      await status(await request.put(url + "/collaborators/design-01", { headers, data: { role: "viewer" } }), 403);
    }
    await page.goto("/?doc=" + id);
    const self = page.locator('[data-cell="1:0"]');
    await expect(self).toHaveText(records[1]);
    await page.getByRole("tab", { name: "协作", exact: true }).click();
    await page.getByRole("toolbar", { name: "协作" }).getByRole("button", { name: "分享", exact: true }).click();
    const share = page.getByRole("complementary", { name: "表格分享" });
    await expect(share).toContainText("writer · 可编辑");
    await expect(share).not.toContainText(peer);
    await expect(share).not.toContainText(viewer);
    await share.getByRole("button", { name: "关闭", exact: true }).click();
    await self.dblclick();
    const edit = page.locator(".ss-grid__editor");
    await edit.fill("未提交的敏感内容");
    await status(await request.delete(url + "/collaborators/" + writer), 204);
    await expect(self).toHaveCount(0);
    await expect(edit).toHaveCount(0);
    await expect(page.locator("body")).not.toContainText(records[1]);
    for (const part of reads) await status(await request.get(url + part, { headers: sheetHeaders(writer) }), 403);
    await status(await request.put(url + "/collaborators/" + writer, { data: { role: "editor" } }), 204);
    await page.reload();
    await expect(self).toHaveAttribute("data-access", "hidden");
    await expect(self).toHaveText("");
    const snapshot = await (await request.get(url + "/snapshot")).text();
    expect(snapshot).toContain(records[1]);
    expect(snapshot).not.toContain("未提交的敏感内容");
  } finally { await page.close(); await cleanup(); }
});

test("受保护的成功响应与拒绝响应都禁止 HTTP 缓存复用", async ({ request }) => {
  const { url, cleanup } = await fixture(request);
  try {
    for (const member of [owner, "design-02", null]) {
      for (const part of reads) {
        const res = await request.get(url + part, { headers: member ? sheetHeaders(member) : { Authorization: "" } });
        await status(res, member === owner ? 200 : member ? 403 : 401);
        expect.soft(res.headers()["cache-control"], member + part).toBe("private, no-store");
      }
    }
  } finally { await cleanup(); }
});

test("启用单列隐私时，分享和公开列提及不列出其他填报人，所有者仍能管理成员", async ({ request }) => {
  const { url, cleanup } = await fixture(request);
  try {
    const headers = sheetHeaders(writer);
    const list = async (as: string) => {
      const res = await request.get(url + "/collaborators", { headers: sheetHeaders(as) });
      await status(res, 200);
      return (await res.json()).collaborators.map((item: {userId: string}) => item.userId);
    };
    const candidates = async () => {
      const res = await request.post(url + "/spreadsheet-mention-candidates", {
        headers, data: { sheetId, row: 0, column: 1 },
      });
      await status(res, 200);
      return (await res.json()).map((item: {id: string}) => item.id);
    };
    expect(await list(writer)).toContain(peer);
    expect(await candidates()).toContain(peer);
    await status(await request.patch(url + "/spreadsheet-protections", {
      data: { expectedVersion: 0, expectedRevision: 2, sheetId, column: 0, enabled: true },
    }), 200);
    expect.soft(await list(writer)).toEqual([writer]);
    expect.soft(await candidates()).toEqual([owner]);
    expect((await list(owner)).sort()).toEqual([writer, peer, viewer].sort());
  } finally { await cleanup(); }
});
