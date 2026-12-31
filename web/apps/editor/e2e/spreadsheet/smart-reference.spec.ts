import { sheetHeaders } from "../support/sheetIdentity.js";
import { test, expect, type APIRequestContext } from "@playwright/test";
import { randomUUID } from "node:crypto";

const root = "/api/artifacts";
const sheetId = "sheet-1";
const peer = "design-01";
const cell = (row: number, column: number, value: string) => ({ type: "setCell", row, column, value, attrs: {} });

async function create(request: APIRequestContext, title: string) {
  const { id } = await (await request.post(root, { data: { title, kind: "spreadsheet" } })).json();
  const url = root + "/" + id;
  const snapshot = async () => (await (await request.get(url + "/snapshot")).json()).artifact;
  const send = (baseRevision: number, commands: { type: string; [key: string]: unknown }[], user?: string) => {
    const transactionId = randomUUID();
    return request.post(url + "/transactions", {
      headers: { "If-Match": '"' + baseRevision + '"', "x-transaction-id": transactionId,
        ...(user ? sheetHeaders(user) : {}) },
      data: { protocolVersion: 1, transactionId, artifactId: id, intentId: randomUUID(), origin: "local",
        actorId: "smart-reference", baseRevision, commands: commands.map(payload => ({
          commandId: randomUUID(), typeId: "spreadsheet." + payload.type, payload: { sheetId, ...payload },
        })) },
    });
  };
  const initialize = async (data?: string) => {
    const fields = [{ name: "事项", kind: "text", options: [] }];
    const metadata = { smartTable: { version: 1, announcement: "", fields,
      views: [{ name: "表格", kind: "grid", descending: false, query: "" }] } };
    const result = await send(1, [
      cell(0, 0, fields[0]!.name), ...(data ? [cell(1, 0, data)] : []),
      { type: "setSheetMetadata", metadata },
    ]);
    expect(result.ok(), await result.text()).toBeTruthy();
  };
  const grant = async (role: string) => {
    const result = await request.put(url + "/collaborators/" + peer, { data: { role } });
    expect(result.ok(), await result.text()).toBeTruthy();
  };
  return { id, url, snapshot, send, initialize, grant,
    revoke: () => request.delete(url + "/collaborators/" + peer), remove: () => request.delete(url) };
}

test("关联记录拒绝未授权、禁复制、隐藏、已撤权和过期来源，成员不授予权限", async ({ request }) => {
  const source = await create(request, "保密源表");
  const target = await create(request, "接收表");
  try {
    await source.initialize("密文不得复制");
    const fields = [{ name: "成员", kind: "member", options: [] }, { name: "来源", kind: "relation", options: [] },
      { name: "备注", kind: "text", options: [] }];
    const metadata = { smartTable: { version: 1, announcement: "", fields,
      views: [{ name: "表格", kind: "grid", descending: false, query: "" }] } };
    const init = await target.send(1, [...fields.map((f, i) => cell(0, i, f.name)), { type: "setSheetMetadata", metadata }]);
    expect(init.ok(), await init.text()).toBeTruthy();
    const member = cell(1, 0, peer);
    expect((await target.send(2, [member])).status()).toBe(400);
    expect((await request.get(target.url + "/snapshot", { headers: sheetHeaders(peer) })).ok()).toBeFalsy();
    await target.grant("editor");
    const link = cell(1, 1, source.id + "@2:0:1");
    const submit = () => target.send(2, [member, link], peer);
    const denied = await submit();
    expect(denied.status(), await denied.text()).toBe(400);
    await source.grant("viewer");
    const copy = async (allowCopy: boolean) => {
      const initial = await (await request.get(source.url + "/security")).json();
      expect((await request.put(source.url + "/security", { data: { ...initial, allowCopy } })).ok()).toBeTruthy();
    };
    await copy(false);
    expect((await submit()).status()).toBe(400);
    await copy(true);
    const hide = async (expectedVersion: number, yes: boolean) => {
      const range = { startRow: 1, endRow: 1, startColumn: 0, endColumn: 0 };
      const response = await request.put(source.url + "/spreadsheet-protections", {
        data: { expectedVersion, expectedRevision: 2, rules: yes ? [{ sheetId, range, defaultAccess: "hidden", members: {} }] : [] },
      });
      expect(response.ok(), await response.text()).toBeTruthy();
    };
    await hide(0, true);
    expect((await submit()).status()).toBe(400);
    await hide(1, false);
    const saved = await submit();
    expect(saved.ok(), await saved.text()).toBeTruthy();
    expect(JSON.stringify(await target.snapshot())).not.toContain("密文不得复制");
    expect((await source.revoke()).ok()).toBeTruthy();
    const second = { ...link, row: 2 };
    expect((await target.send(3, [second], peer)).status()).toBe(400);
    await source.grant("viewer");
    expect((await source.send(2, [cell(1, 0, "新记录")])).ok()).toBeTruthy();
    expect((await target.send(3, [second], peer)).status()).toBe(400);
    await target.revoke();
    expect((await target.send(3, [{ ...member, row: 2 }])).status()).toBe(400);
    expect((await target.send(3, [cell(1, 2, "保留旧关联")])).ok()).toBeTruthy();
    expect((await target.snapshot()).revision).toBe(4);
  } finally {
    await source.remove();
    await target.remove();
  }
});

test("成员与关联记录列选择、精确筛选、重开和源表换版确认", async ({ page, request }) => {
  const source = await create(request, "关联的产品清单");
  const target = await create(request, "关系管理");
  const desk = page.getByRole("dialog", { name: "智能表", exact: true });
  const form = page.getByRole("dialog", { name: "智能表编辑", exact: true });
  const click = (name: string) => desk.getByRole("button", { name, exact: true }).click();
  const save = async () => {
    const sent = page.waitForResponse(r => r.url().endsWith("/transactions") && r.request().method() === "POST");
    await form.getByRole("button", { name: "保存", exact: true }).click();
    const response = await sent;
    expect(response.ok(), await response.text()).toBeTruthy();
    await expect(form).toBeHidden();
  };
  try {
    await source.initialize("源表的项目甲");
    await target.initialize("未关联记录");
    await target.grant("editor");
    await page.goto("/?doc=" + target.id + "&smartSheet=" + sheetId);
    await expect(desk).toBeVisible();
    for (const [name, kind] of [["跟进人", "member"], ["关联任务", "relation"]]) {
      await click("＋ 添加列");
      await form.getByLabel("列名").fill(name);
      await form.getByLabel("列类型").selectOption(kind);
      await save();
    }
    await click("＋ 新增记录");
    await form.getByLabel("事项").fill("外部合作");
    await form.getByLabel("跟进人", { exact: true }).filter({ visible: true }).locator("option").filter({ hasText: /林安.*design-01/ }).waitFor({ state: "attached" });
    await form.getByRole("combobox", { name: "跟进人" }).selectOption(peer);
    await form.getByLabel("关联任务 · 来源工作簿").selectOption(source.id);
    const record = form.getByLabel("关联任务 · 记录");
    await expect(record).toContainText("源表的项目甲");
    const ref = source.id + "@2:0:1";
    await record.selectOption(ref);
    await save();
    await expect(desk.locator("tbody")).toContainText("@design-01");
    await expect(desk.locator("tbody")).not.toContainText("源表的项目甲");
    await click("视图设置");
    await form.getByLabel("筛选列", { exact: true }).selectOption("1");
    await form.getByLabel("筛选值", { exact: true }).selectOption(peer);
    await save();
    await expect(desk.locator("tbody")).not.toContainText("未关联记录");
    await page.reload();
    await expect(desk.locator("tbody")).toContainText("外部合作");
    await expect(desk.locator("tbody")).not.toContainText("未关联记录");
    await click("打开记录 2");
    await form.getByRole("button", { name: "核对关联" }).click();
    await expect(record).toHaveValue(ref);
    expect((await source.send(2, [cell(1, 0, "源表的项目乙")])).ok()).toBeTruthy();
    await form.getByRole("button", { name: "核对关联" }).click();
    await expect(form).toContainText("原关联已变化，请重新选择记录");
    await expect(record).toHaveValue("");
    const updated = source.id + "@3:0:1";
    await record.selectOption(updated);
    await save();
    const snapshot = JSON.stringify(await target.snapshot());
    expect(snapshot).toContain(updated);
    expect(snapshot).not.toContain("源表的项目");
  } finally {
    await source.remove();
    await target.remove();
  }
});
