import { sheetHeaders, sheetSession } from "../support/sheetIdentity.js";
import { randomUUID } from "node:crypto";
import { expect, test } from "@playwright/test";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";

const root = "http://127.0.0.1:8788/api/artifacts";
const as = sheetHeaders;
const anchor = { version: 1, revision: 1, sheetId: "sheet-1", row: 0, column: 0 };
const create = (body: string, cell = anchor) => ({ threadId: randomUUID(), messageId: randomUUID(), body, anchor: cell, mentions: [] });
let id: string, url: string;
test.beforeEach(async ({ request }) => {
  const created = await request.post(root, { data: { kind: "spreadsheet", title: "单元格批注测试" } });
  id = (await created.json()).id;
  url = root + "/" + id;
});
test.afterEach(async ({ request }) => { await request.delete(url); });

test("右键插入、回复、搜索与定位批注，解决后可恢复，工作簿未改动", async ({ page, request }) => {
  const before = await (await request.get(url + "/snapshot")).json();
  await page.goto("/?doc=" + id);
  const b3 = page.locator('[data-cell="2:1"]');
  await b3.click({ button: "right" });
  await page.getByRole("menuitem", { name: "插入", exact: true }).click();
  const insert = page.getByRole("menu", { name: "插入", exact: true });
  await insert.getByRole("menuitem", { name: "批注" }).click();
  const panel = page.getByRole("complementary", { name: "表格批注" });
  await expect(panel).toContainText("B3");
  checkedControl("表格", "单元格右键菜单", "插入");
  checkedControl("表格", "右键插入", "批注");
  await panel.getByLabel("批注内容").fill("核对下季度预算");
  await panel.getByText("发送批注").click();
  await expect(panel.getByRole("article")).toContainText("核对下季度预算");
  checkedControl("表格", "新建批注", "批注内容");
  checkedControl("表格", "新建批注", "发送批注");
  await panel.getByLabel("回复内容").fill("金额已复核");
  await panel.getByText("发送回复").click();
  await expect(panel.getByRole("article")).toHaveCount(2);
  checkedControl("表格", "批注讨论", "回复内容");
  checkedControl("表格", "批注讨论", "发送回复");
  await page.reload();
  await b3.getByRole("button", { name: "查看批注 B3" }).click();
  await expect(panel).toContainText("金额已复核");
  await panel.getByText("解决批注").click();
  await expect(panel.getByText("这条批注已解决")).toBeVisible();
  await expect(b3.getByRole("button")).toHaveCount(0);
  checkedControl("表格", "批注讨论", "解决批注");
  await panel.getByLabel("关闭批注").click();
  await expect(panel).toBeHidden();
  checkedControl("表格", "已解决批注", "关闭批注");
  await page.locator('[data-cell="0:0"]').click();
  await page.getByRole("tab", { name: "协作" }).click();
  const bar = page.getByRole("toolbar", { name: "协作" });
  await bar.getByText("批注列表").click();
  await expect(panel.getByText("暂无待处理批注")).toBeVisible();
  checkedControl("表格", "协作", "批注列表");
  await panel.getByRole("button", { name: "已解决", exact: true }).click();
  await expect(panel.getByText("核对下季度预算")).toBeVisible();
  checkedControl("表格", "批注列表", "已解决");
  await panel.getByLabel("搜索表格批注").fill("C5");
  await expect(panel.getByText("没有匹配的批注")).toBeVisible();
  await panel.getByLabel("搜索表格批注").fill("金额");
  await panel.getByText("核对下季度预算").click();
  await expect(page.locator(".ss__formula-cell")).toHaveText("B3");
  checkedControl("表格", "批注列表", "搜索表格批注");
  await page.locator('[data-cell="0:0"]').click();
  await panel.getByText("定位单元格").click();
  await expect(page.locator(".ss__formula-cell")).toHaveText("B3");
  checkedControl("表格", "已解决批注", "定位单元格");
  await panel.getByText("全部批注").click();
  await expect(panel.getByLabel("搜索表格批注")).toHaveValue("金额");
  checkedControl("表格", "已解决批注", "‹ 全部批注");
  await panel.getByText("核对下季度预算").click();
  await panel.getByText("重新打开").click();
  await expect(b3.getByLabel("查看批注 B3")).toBeVisible();
  checkedControl("表格", "已解决批注", "重新打开");
  await panel.getByText("全部批注").click();
  await panel.getByRole("button", { name: "未解决", exact: true }).click();
  await expect(panel.getByText("核对下季度预算")).toBeVisible();
  checkedControl("表格", "批注列表", "未解决");
  checkedControl("表格", "批注讨论", "‹ 全部批注");
  await panel.getByText("添加批注").click();
  await expect(panel.getByLabel("批注内容")).toBeVisible();
  checkedControl("表格", "批注列表", "添加批注");
  await panel.getByText("全部批注").click();
  await expect(panel.getByLabel("搜索表格批注")).toBeVisible();
  checkedControl("表格", "新建批注", "‹ 全部批注");
  await panel.getByLabel("关闭批注").click();
  await expect(panel).toBeHidden();
  checkedControl("表格", "批注列表", "关闭批注");
  await bar.getByText("插入批注").click();
  await expect(panel).toContainText("B3");
  checkedControl("表格", "协作", "插入批注");
  const reviews = await (await request.get(url + "/reviews")).json();
  expect(reviews.threads).toHaveLength(1);
  expect(reviews.threads[0]).toMatchObject({ anchor: { ...anchor, row: 2, column: 1 }, state: "open", stateVersion: 2 });
  expect(await (await request.get(url + "/snapshot")).json()).toEqual(before);
});

test.describe("批注请求重放", () => {
  // Route interception must see the real network request instead of the offline shell.
  test.use({ serviceWorkers: "block" });
  test("丢失成功响应后切换单元格，草稿分离且重试不重复创建", async ({ page, request }) => {
    await page.goto("/?doc=" + id);
    const posts: unknown[] = [];
    await page.route(`**/artifacts/${id}/reviews`, async route => {
      if (route.request().method() !== "POST") return route.continue();
      posts.push(route.request().postDataJSON());
      if (posts.length > 1) return route.continue();
      expect((await route.fetch()).status()).toBe(201);
      await route.abort("failed");
    });
    await page.locator('[data-cell="0:0"]').click();
    await page.getByRole("tab", { name: "插入" }).click();
    const add = page.getByRole("toolbar", { name: "插入" }).getByRole("button", { name: "批注", exact: true });
    await add.click();
    const panel = page.getByRole("complementary", { name: "表格批注" });
    await panel.getByLabel("批注内容").fill("网络丢包");
    await panel.getByText("发送批注").click();
    await expect(panel.getByRole("alert")).toBeVisible();
    await panel.getByLabel("关闭批注").click();
    await expect(panel).toBeHidden();
    checkedControl("表格", "新建批注", "关闭批注");
    await page.locator('[data-cell="1:1"]').click();
    await add.click();
    await expect(panel.getByLabel("批注内容")).toHaveValue("");
    await panel.getByLabel("关闭批注").click();
    await page.locator('[data-cell="0:0"]').click();
    await add.click();
    await expect(panel.getByLabel("批注内容")).toHaveValue("网络丢包");
    await panel.getByText("发送批注").click();
    await expect(panel.getByRole("article")).toHaveCount(1);
    expect(posts).toHaveLength(2);
    expect(posts[0]).toEqual(posts[1]);
    expect((await (await request.get(url + "/reviews")).json()).threads).toHaveLength(1);
    checkedControl("表格", "插入", "批注");
    checkedControl("表格", "新建批注", "批注内容");
    checkedControl("表格", "新建批注", "发送批注");
  });

});

test("跨账号隐藏批注、只读与编辑授权，拒绝越权回复及过期状态", async ({ page, request, browser }) => {
  test.skip(!process.env.SHEET_TEST_KEY, "需要独立的 Core 测试身份");
  const api = url + "/reviews";
  for (const [user, role] of [["writer", "editor"], ["reader", "viewer"]]) {
    expect((await request.put(url + "/collaborators/" + user, { data: { role } })).status()).toBe(204);
  }
  const hidden = create("保密预算");
  const visible = create("公开数据", { ...anchor, column: 1 });
  for (const data of [hidden, visible]) expect((await request.post(api, { data })).status()).toBe(201);
  const rule = { sheetId: anchor.sheetId, range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
    defaultAccess: "hidden", members: { reader: "view" } };
  expect((await request.put(url + "/spreadsheet-protections", { data: { expectedVersion: 0, expectedRevision: 1, rules: [rule] } })).status()).toBe(200);
  const writer = as("writer");
  const list = await (await request.get(api, { headers: writer })).text();
  expect(list).not.toContain(hidden.threadId);
  expect(list).not.toContain(hidden.body);
  expect(list).toContain(visible.body);
  const status = { state: "resolved", expectedStateVersion: 0 };
  for (const headers of [writer, as("reader")]) {
    expect((await request.post(api, { headers, data: create("绕过") })).status()).toBe(403);
    expect((await request.post(api + "/" + hidden.threadId + "/messages", { headers, data: { messageId: randomUUID(), body: "越权" } })).status()).toBe(403);
    expect((await request.patch(api + "/" + hidden.threadId, { headers, data: status })).status()).toBe(403);
  }
  await page.goto("/?doc=" + id);
  const link = new URL("/?doc=" + id + "&shared=1", page.url()).href;
  const editor = await browser.newPage(sheetSession("writer"));
  const viewer = await browser.newPage(sheetSession("reader"));
  try {
    await editor.goto(link);
    await editor.getByLabel("查看批注 B1").click();
    await expect(editor.getByLabel("查看批注 A1")).toHaveCount(0);
    await editor.getByLabel("回复内容").fill("成员回复");
    await editor.getByLabel("回复内容").press("Control+Enter");
    await expect(editor.getByText("成员回复")).toBeVisible();
    await viewer.goto(link);
    await viewer.getByLabel("查看批注 A1").click();
    await expect(viewer.getByText("保密预算")).toBeVisible();
    await expect(viewer.getByLabel("回复内容")).toHaveCount(0);
    await viewer.getByText("批注列表").click();
    await viewer.getByText("公开数据").click();
    await expect(viewer.getByText("成员回复")).toBeVisible();
    await expect(viewer.getByLabel("回复内容")).toHaveCount(0);
    const changeComments = async (allowComments: boolean) => {
      const settings = await (await request.get(url + "/security")).json();
      expect((await request.put(url + "/security", { data: { ...settings, allowComments } })).ok()).toBeTruthy();
      await viewer.evaluate(() => window.dispatchEvent(new Event("focus")));
    };
    await changeComments(true);
    await viewer.getByLabel("回复内容").fill("已核对公开数据");
    await viewer.getByText("发送回复").click();
    await expect(viewer.getByRole("article").last()).toContainText("已核对公开数据");
    await expect(viewer.getByText("解决批注")).toHaveCount(0);
    const publicThread = api + "/" + visible.threadId;
    expect((await request.patch(publicThread, { headers: as("reader"), data: status })).status()).toBe(403);
    await viewer.getByLabel("查看批注 A1").click();
    await expect(viewer.getByText("当前仅可查看批注")).toBeVisible();
    await expect(viewer.getByLabel("回复内容")).toHaveCount(0);
    expect((await request.post(api + "/" + hidden.threadId + "/messages", {
      headers: as("reader"), data: { messageId: randomUUID(), body: "仍不可回复" } })).status()).toBe(403);
    await viewer.getByLabel("查看批注 B1").click();
    await expect(viewer.getByLabel("回复内容")).toBeVisible();
    await changeComments(false);
    await expect(viewer.getByLabel("回复内容")).toHaveCount(0);
    expect((await request.post(publicThread + "/messages", {
      headers: as("reader"), data: { messageId: randomUUID(), body: "已撤回授权" } })).status()).toBe(403);
    const messages = (await (await request.get(api, { headers: writer })).json()).threads[0].messages;
    expect(messages.map((m: { body: string }) => m.body)).toEqual(["公开数据", "成员回复", "已核对公开数据"]);
    checkedControl("表格", "批注讨论", "回复内容");
    checkedControl("表格", "批注讨论", "发送回复");
  } finally { await editor.close(); await viewer.close(); }
  const thread = api + "/" + visible.threadId;
  expect((await request.patch(thread, { headers: writer, data: status })).status()).toBe(204);
  expect((await request.patch(thread, { data: { state: "open", expectedStateVersion: 0 } })).status()).toBe(409);
  expect((await request.post(thread + "/messages", { data: { messageId: randomUUID(), body: "过期回复" } })).status()).toBe(409);
});

test("拒绝无效地址、其他类型锚点及旧工作簿版本", async ({ request }) => {
  for (const patch of [{ sheetId: "missing" }, { row: 1048576 }, { column: 16384 }, { version: 2 }]) {
    expect((await request.post(url + "/reviews", { data: create("地址", { ...anchor, ...patch }) })).status()).toBe(400);
  }
  expect((await request.post(url + "/reviews", { data: { ...create("画布"), anchor: { version: 1, revision: 1, x: 0, y: 0 } } })).status()).toBe(400);
  expect((await request.post(url + "/reviews", { data: create("过期", { ...anchor, revision: 0 }) })).status()).toBe(409);
  expect((await (await request.get(url + "/reviews")).json()).threads).toEqual([]);
});

test("列表可跨工作表定位，删除工作表后不在同地址误显，撤销后恢复", async ({ page, request }) => {
  await page.goto("/?doc=" + id);
  await page.locator('[data-cell="0:0"]').click();
  await page.getByTitle("新建工作表").click();
  const tabs = page.locator(".ss__sheet-tab");
  await expect(tabs).toHaveCount(2);
  await expect(tabs.last()).toHaveClass(/is-active/);
  await page.locator('[data-cell="1:2"]').click();
  await page.getByRole("tab", { name: "协作" }).click();
  const bar = page.getByRole("toolbar", { name: "协作" });
  await bar.getByText("插入批注").click();
  const panel = page.getByRole("complementary", { name: "表格批注" });
  await panel.getByLabel("批注内容").fill("仅第二张表");
  await panel.getByText("发送批注").click();
  await expect(panel.getByRole("article")).toContainText("仅第二张表");
  await tabs.first().click();
  await expect(page.getByLabel("查看批注 C2")).toHaveCount(0);
  await panel.getByText("定位单元格").click();
  await expect(tabs.last()).toHaveClass(/is-active/);
  await expect(page.locator(".ss__formula-cell")).toHaveText("C2");
  await expect(page.getByLabel("查看批注 C2")).toBeVisible();
  checkedControl("表格", "批注讨论", "定位单元格");
  await panel.getByLabel("关闭批注").click();
  await expect(panel).toBeHidden();
  checkedControl("表格", "批注讨论", "关闭批注");
  await tabs.last().click({ button: "right" });
  page.once("dialog", dialog => dialog.accept());
  await page.getByRole("menuitem", { name: "删除工作表" }).click();
  await expect(tabs).toHaveCount(1);
  const threads = async () => (await (await request.get(url + "/reviews")).json()).threads;
  await expect.poll(threads).toEqual([]);
  await page.getByRole("group", { name: "表格快捷操作" }).getByRole("button", { name: "撤销" }).click();
  await expect(tabs).toHaveCount(2);
  await expect.poll(threads).toHaveLength(1);
  await bar.getByText("批注列表").click();
  await panel.getByText("仅第二张表").click();
  await expect(page.getByLabel("查看批注 C2")).toBeVisible();
});

test("合并区域只接受左上角锚点，覆盖其他格的保护也约束整条讨论", async ({ request, browser, baseURL }) => {
  test.skip(!process.env.SHEET_TEST_KEY, "需要独立的 Core 测试身份");
  const transactionId = randomUUID();
  const range = { startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 };
  const merge = await request.post(url + "/transactions", {
    headers: { "If-Match": '"1"', "x-transaction-id": transactionId },
    data: { protocolVersion: 1, transactionId, artifactId: id, intentId: randomUUID(), origin: "local",
      actorId: "review-test", baseRevision: 1, commands: [{ typeId: "spreadsheet.mergeCells", commandId: randomUUID(),
        payload: { type: "mergeCells", sheetId: anchor.sheetId, range } }] },
  });
  expect(merge.ok(), await merge.text()).toBeTruthy();
  const api = url + "/reviews";
  const data = create("合并区域讨论", { ...anchor, revision: 2 });
  expect((await request.post(api, { data: create("不应创建", { ...data.anchor, column: 1 }) })).status()).toBe(400);
  expect((await request.post(api, { data })).status()).toBe(201);
  const headers = as("writer");
  expect((await request.put(url + "/collaborators/writer", { data: { role: "editor" } })).status()).toBe(204);
  const peer = await browser.newPage(sheetSession("writer"));
  try {
    await peer.goto(new URL("/?doc=" + id + "&shared=1", baseURL).href);
    const a1 = peer.locator('[data-cell="0:0"]');
    const panel = peer.getByRole("complementary", { name: "表格批注" });
    const marker = peer.getByLabel("查看批注 A1");
    await marker.click();
    await expect(panel.getByLabel("回复内容")).toBeVisible();
    await panel.getByLabel("关闭批注").click();
    await peer.getByRole("tab", { name: "协作", exact: true }).click();
    const button = peer.getByRole("toolbar", { name: "协作" }).getByRole("button", { name: "插入批注" });
    await button.click();
    await expect(panel.getByLabel("批注内容")).toBeVisible();
    await panel.getByLabel("关闭批注").click();
    checkedControl("表格", "协作", "插入批注");
    for (const [version, defaultAccess] of ["view", "hidden"].entries()) {
      const rule = { sheetId: anchor.sheetId, range: { ...range, startColumn: 1 }, defaultAccess, members: {} };
      expect((await request.put(url + "/spreadsheet-protections", {
        data: { expectedVersion: version, expectedRevision: 2, rules: [rule] },
      })).status()).toBe(200);
      expect((await (await request.get(api, { headers })).json()).threads).toHaveLength(version ? 0 : 1);
      expect((await request.post(api, { headers, data: create("绕过", data.anchor) })).status()).toBe(403);
      expect((await request.patch(api + "/" + data.threadId, { headers, data: { state: "resolved", expectedStateVersion: 0 } })).status()).toBe(403);
      const ownerPolicy = await (await request.get(url + "/spreadsheet-protections")).json();
      expect(ownerPolicy.rules).toEqual([rule]);
      const peerPolicy = await (await request.get(url + "/spreadsheet-protections", { headers })).json();
      expect(peerPolicy.rules).toContainEqual({ ...rule, range });
      await peer.evaluate(() => window.dispatchEvent(new Event("focus")));
      await expect(a1).toHaveAttribute("data-access", defaultAccess);
      // A new policy version remounts the editor so stale cells and drafts are discarded.
      await peer.getByRole("tab", { name: "协作", exact: true }).click();
      await a1.click();
      await expect(button).toBeDisabled();
      await button.evaluate((el: HTMLButtonElement) => el.click());
      await expect(panel.getByLabel("批注内容")).toHaveCount(0);
      checkedGuard("表格", "协作", "插入批注");
      if (!version) {
        const preview = peer.getByRole("region", { name: "A1 批注预览" });
        await a1.click();
        await expect(preview).toContainText(data.body);
        await preview.getByText("打开讨论").click();
        await expect(panel).toContainText("当前仅可查看批注");
        await expect(panel.getByLabel("回复内容")).toHaveCount(0);
        await expect(panel.getByText("解决批注")).toHaveCount(0);
        checkedControl("表格", "单元格批注预览", "打开讨论");
      } else {
        await expect(marker).toHaveCount(0);
        await expect(peer.getByText(data.body)).toHaveCount(0);
        await expect(peer.getByRole("region", { name: "A1 批注预览" })).toHaveCount(0);
      }
    }
    expect((await request.put(url + "/spreadsheet-protections", {
      data: { expectedVersion: 2, expectedRevision: 2, rules: [] },
    })).ok()).toBeTruthy();
    await peer.evaluate(() => window.dispatchEvent(new Event("focus")));
    await expect(a1).toHaveAttribute("data-access", "edit");
    await peer.getByRole("tab", { name: "协作", exact: true }).click();
    await expect(button).toBeEnabled();
    await marker.click();
    await panel.getByLabel("回复内容").fill("权限已恢复");
    await panel.getByText("发送回复").click();
    await expect(panel.getByRole("article").last()).toContainText("权限已恢复");
    expect((await (await request.get(url + "/snapshot")).json()).artifact.revision).toBe(2);
  } finally { await peer.close(); }
});

test("批注快捷键绑定当前选区，输入中不触发，发送与刷新不写入快照", async ({ page, request }) => {
  const before = await (await request.get(url + "/snapshot")).json();
  await page.goto("/?doc=" + id);
  const b3 = page.locator('[data-cell="2:1"]');
  const panel = page.getByRole("complementary", { name: "表格批注" });
  await b3.dblclick();
  await page.locator("input.ss-grid__editor").press("Control+Alt+m");
  await expect(panel).toBeHidden();
  await page.keyboard.press("Escape");
  await b3.click();
  await page.keyboard.press("Control+Alt+m");
  await expect(panel).toContainText("B3");
  await panel.getByLabel("批注内容").fill("核对当月明细");
  await panel.getByText("发送批注").click();
  await expect(panel.getByRole("article")).toContainText("核对当月明细");
  await page.reload();
  await expect(b3.getByRole("button", { name: "查看批注 B3" })).toBeVisible();
  await page.locator('[data-cell="1:2"]').click();
  await page.keyboard.press("Meta+Alt+m");
  await expect(panel).toContainText("C2");
  await expect(panel.getByLabel("批注内容")).toHaveValue("");
  expect(await (await request.get(url + "/snapshot")).json()).toEqual(before);
});

test("B3 批注提及只送达已授权成员，隐藏 B3 后通知摘要消失",async({page,request,browser})=>{
  const reader="review-reader", outsider="guest-"+randomUUID();
  expect((await request.put(url+"/collaborators/"+reader,{data:{role:"viewer"}})).status()).toBe(204);
  await page.goto("/?doc="+id);
  await page.locator('[data-cell="2:1"]').click({button:"right"});
  await page.getByRole("menuitem",{name:"插入",exact:true}).click();
  await page.getByRole("menu",{name:"插入",exact:true}).getByRole("menuitem",{name:"批注"}).click();
  const panel=page.getByRole("complementary",{name:"表格批注"});
  const body="请核对 @"+reader+"，抄送 @"+outsider;
  await panel.getByLabel("批注内容").fill(body);
  await panel.getByText("发送批注").click();
  await expect(panel.getByRole("article")).toContainText(body);
  const inbox=async(user:string)=>(await (await request.get(root+"/notifications",{headers:as(user)})).json()).items;
  expect(await inbox(outsider)).toEqual([]);
  expect((await inbox(reader))[0]).toMatchObject({artifactId:id,preview:body,event:"mention"});
  const peer = await browser.newPage(sheetSession(reader));
  try {
    const thread = peer.getByRole("complementary", {name:"表格批注"});
    await peer.goto("/");
    await peer.getByRole("button",{name:"协作通知",exact:true}).click();
    await peer.getByRole("dialog",{name:"协作通知"}).getByRole("link").filter({hasText:body}).click();
    await expect(thread.getByRole("article")).toContainText(body);
    await expect(thread.getByLabel("回复内容")).toHaveCount(0);
    await expect(thread).toContainText("B3");
  } finally { await peer.close(); }
  const rule={sheetId:"sheet-1",range:{startRow:2,endRow:2,startColumn:1,endColumn:1},defaultAccess:"hidden",members:{}};
  expect((await request.put(url+"/spreadsheet-protections",{data:{expectedVersion:0,expectedRevision:1,rules:[rule]}})).status()).toBe(200);
  expect(await inbox(reader)).toEqual([expect.objectContaining({event:"share",preview:null})]);
  checkedControl("表格","新建批注","批注内容");
  checkedControl("表格","新建批注","发送批注");
});

test("单击单元格查看同格多条批注，保留当前讨论、键盘切换与窄窗口定位", async ({ page, request }, info) => {
  const before = await (await request.get(url + "/snapshot")).json();
  const point = { ...anchor, row: 2, column: 1 };
  const first = create("门店退货是否已从销量中扣除？", point);
  const second = create("请复核第二季度的华南区销售额。", point);
  const api = url + "/reviews";
  for (const data of [first, second]) expect((await request.post(api, { data })).status()).toBe(201);
  async function reply(threadId: string, body: string) {
    expect((await request.post(api + "/" + threadId + "/messages", {
      data: { messageId: randomUUID(), body, mentions: [] },
    })).status()).toBe(201);
  }
  await reply(second.threadId, "已与财务核对，金额一致。");
  await page.goto("/?doc=" + id);
  const cell = page.locator('[data-cell="2:1"]');
  const marker = cell.getByRole("button", { name: "查看批注 B3" });
  await expect(marker).toHaveAttribute("title", "2 条批注");
  await cell.click();
  const preview = page.getByRole("region", { name: "B3 批注预览" });
  const btn = (name: string) => preview.getByRole("button", { name, exact: true });
  await expect(preview).toContainText(second.body);
  await expect(preview).toContainText("1 条回复");
  await expect(preview).toContainText("已与财务核对");
  await expect(page.locator(".ss-grid__viewport")).toBeFocused();
  await expect(page.locator(".ss__formula-cell")).toHaveText("B3");
  await expect(preview).toBeInViewport({ ratio: 1 });
  await info.attach("批注预览.png", { body: await page.screenshot(), contentType: "image/png" });
  await btn("下一条批注").click();
  await expect(preview).toContainText(first.body);
  await expect(preview).toContainText("0 条回复");
  checkedControl("表格", "单元格批注预览", "下一条批注");
  await btn("上一条批注").click();
  await expect(preview).toContainText(second.body);
  checkedControl("表格", "单元格批注预览", "上一条批注");
  await reply(first.threadId, "已扣除退货。");
  await page.evaluate(() => window.dispatchEvent(new Event("focus")));
  await expect(preview).toContainText("2 / 2");
  await expect(preview).toContainText(second.body);
  await btn("关闭批注预览").click();
  await expect(preview).toHaveCount(0);
  checkedControl("表格", "单元格批注预览", "关闭批注预览");
  await marker.press("Enter");
  await expect(btn("打开讨论")).toBeFocused();
  await expect(preview).toContainText("已扣除退货");
  await page.keyboard.press("ArrowRight");
  await expect(preview).toContainText(second.body);
  await page.keyboard.press("ArrowLeft");
  await expect(preview).toContainText(first.body);
  await page.keyboard.press("Escape");
  await expect(preview).toHaveCount(0);
  await expect(page.locator(".ss-grid__viewport")).toBeFocused();
  await cell.click();
  await page.keyboard.press("ArrowDown");
  await expect(preview).toHaveCount(0);
  await expect(page.locator(".ss__formula-cell")).toHaveText("B4");
  await cell.click();
  await expect(preview).toBeVisible();
  await page.setViewportSize({ width: 390, height: 540 });
  await expect(preview).toBeInViewport({ ratio: 1 });
  await info.attach("窄窗口批注.png", { body: await page.screenshot(), contentType: "image/png" });
  await btn("打开讨论").click();
  const panel = page.getByRole("complementary", { name: "表格批注" });
  await expect(preview).toHaveCount(0);
  await expect(panel.getByRole("article").first()).toContainText(first.body);
  await expect(panel.getByRole("article").last()).toContainText("已扣除退货");
  checkedControl("表格", "单元格批注预览", "打开讨论");
  await page.setViewportSize({ width: 1440, height: 960 });
  await panel.getByText("解决批注").click();
  await expect(panel.getByText("这条批注已解决")).toBeVisible();
  await panel.getByLabel("关闭批注").click();
  await cell.click();
  await expect(preview).toContainText(second.body);
  await expect(btn("上一条批注")).toHaveCount(0);
  await expect(btn("下一条批注")).toHaveCount(0);
  expect((await request.patch(api + "/" + second.threadId, { data: { state: "resolved", expectedStateVersion: 0 } })).ok()).toBeTruthy();
  await page.evaluate(() => window.dispatchEvent(new Event("focus")));
  await expect(preview).toHaveCount(0);
  await expect(marker).toHaveCount(0);
  expect(await (await request.get(url + "/snapshot")).json()).toEqual(before);
});

test.describe("批注同步边界", () => {
  test.use({ serviceWorkers: "block" });
  test("回复已保存但响应丢失，换到另一条讨论后重试不会重复或串发", async ({ page, request }) => {
    const first = create("一月销量");
    const second = create("二月销量", { ...anchor, column: 1 });
    for (const data of [first, second]) expect((await request.post(url + "/reviews", { data })).ok()).toBeTruthy();
    const before = await (await request.get(url + "/snapshot")).json();
    const posts: unknown[] = [];
    await page.route("**/artifacts/" + id + "/reviews/*/messages", async route => {
      expect(new URL(route.request().url()).pathname).toBe("/api/artifacts/" + id + "/reviews/" + first.threadId + "/messages");
      posts.push(route.request().postDataJSON());
      if (posts.length > 1) return route.continue();
      expect((await route.fetch()).status()).toBe(201);
      await route.abort("failed");
    });
    await page.goto("/?doc=" + id);
    const panel = page.getByRole("complementary", { name: "表格批注" });
    const draft = panel.getByLabel("回复内容");
    const send = panel.getByRole("button", { name: "发送回复" });
    await page.getByLabel("查看批注 A1").click();
    await draft.fill("仅回复一月");
    await send.click();
    await expect(panel.getByRole("alert")).toBeVisible();
    await panel.getByLabel("关闭批注").click();
    await page.getByLabel("查看批注 B1").click();
    await expect(draft).toHaveValue("");
    await draft.fill("二月未发的草稿");
    await panel.getByLabel("关闭批注").click();
    await page.getByLabel("查看批注 A1").click();
    await expect(draft).toHaveValue("仅回复一月");
    await send.click();
    await expect(draft).toHaveValue("");
    await expect(panel.getByRole("article")).toHaveCount(2);
    expect(posts).toHaveLength(2);
    expect(posts[1]).toEqual(posts[0]);
    await panel.getByLabel("关闭批注").click();
    await page.getByLabel("查看批注 B1").click();
    await expect(draft).toHaveValue("二月未发的草稿");
    const threads = (await (await request.get(url + "/reviews")).json()).threads;
    expect(threads.find((t: typeof first) => t.threadId === first.threadId).messages).toHaveLength(2);
    expect(threads.find((t: typeof second) => t.threadId === second.threadId).messages).toHaveLength(1);
    expect(await (await request.get(url + "/snapshot")).json()).toEqual(before);
    for (const label of ["回复内容", "发送回复", "关闭批注"]) checkedControl("表格", "批注讨论", label);
  });

  test("等待工作簿同步时按钮和快捷键都不发送，确认后保留原草稿与新版本", async ({ page, request }) => {
    const hold = Promise.withResolvers<void>();
    const sending = Promise.withResolvers<void>();
    const posts: { anchor: typeof anchor; body: string }[] = [];
    await page.route("**/artifacts/" + id + "/transactions", async route => {
      sending.resolve();
      await hold.promise;
      await route.continue();
    }, { times: 1 });
    await page.route("**/artifacts/" + id + "/reviews", route => {
      if (route.request().method() === "POST") posts.push(route.request().postDataJSON());
      return route.continue();
    });
    await page.goto("/?doc=" + id);
    const a1 = page.locator('[data-cell="0:0"]');
    await a1.dblclick();
    await page.locator("input.ss-grid__editor").fill("未确认数值");
    await page.keyboard.press("Enter");
    await sending.promise;
    const panel = page.getByRole("complementary", { name: "表格批注" });
    const send = panel.getByRole("button", { name: "发送批注" });
    const text = panel.getByLabel("批注内容");
    try {
      await a1.click();
      await page.keyboard.press("Control+Alt+m");
      await text.fill("待确认的批注草稿");
      await expect(send).toBeDisabled();
      await expect(panel).toContainText("等待文件同步后发送");
      for (const key of ["Control+Enter", "Meta+Enter"]) await text.press(key);
      await expect(text).toHaveValue("待确认的批注草稿");
      expect(posts).toEqual([]);
      expect((await (await request.get(url + "/reviews")).json()).threads).toEqual([]);
      checkedGuard("表格", "新建批注", "发送批注");
    } finally { hold.resolve(); }
    await expect(send).toBeEnabled();
    await text.press("Control+Enter");
    await expect(panel.getByRole("article")).toContainText("待确认的批注草稿");
    expect(posts).toHaveLength(1);
    expect(posts[0]).toMatchObject({ anchor: { ...anchor, revision: 2 }, body: "待确认的批注草稿" });
    expect((await (await request.get(url + "/snapshot")).json()).artifact.revision).toBe(2);
    checkedControl("表格", "新建批注", "发送批注");
    checkedControl("表格", "新建批注", "批注内容");
  });
});

test("所有者可导出含批注的 Excel，重导入只恢复未解决的文本和坐标，不恢复身份或通知",async ({request,page},info)=>{
  const {readFile}=await import("node:fs/promises");
  const {unzipSync,strFromU8}=await import("fflate");
  const api=url+"/reviews";
  const editor="review-editor";
  const endpoint=url+"/export/xlsx?includeComments=true";
  const note=create("核对 <预算> & 设计 @未授权人员",{...anchor,row:2,column:1});
  const done=create("已关闭的讨论");
  expect((await request.put(url+"/collaborators/"+editor,{data:{role:"editor"}})).ok()).toBe(true);
  expect((await request.post(api,{headers:as(editor),data:note})).status()).toBe(201);
  expect((await request.post(api+"/"+note.threadId+"/messages",{
    data:{messageId:randomUUID(),body:"已核对 300 元",mentions:[]},
  })).status()).toBe(201);
  expect((await request.post(api,{data:done})).status()).toBe(201);
  expect((await request.patch(api+"/"+done.threadId,{data:{state:"resolved",expectedStateVersion:0}})).ok()).toBe(true);
  expect((await request.get(endpoint,{headers:as(editor)})).status()).toBe(403);
  expect((await request.get(endpoint+"&version=1")).status()).toBe(400);
  expect((await request.get(endpoint+"&valuesOnly=true")).status()).toBe(400);
  const plain=await request.get(url+"/export/xlsx");
  expect(plain.ok()).toBe(true);
  expect(unzipSync(await plain.body())["xl/comments1.xml"]).toBeUndefined();
  await page.goto("/?doc="+id);
  await page.locator(".ss__header").getByRole("button",{name:"文件",exact:true}).click();
  const downloading=page.waitForEvent("download");
  await page.getByRole("menuitem",{name:"导出 Excel（含批注）",exact:true}).click();
  const file=await downloading;
  expect(file.suggestedFilename()).toContain("-含批注.xlsx");
  const path=info.outputPath("notes.xlsx");
  await file.saveAs(path);
  const bytes=await readFile(path);
  const xml=strFromU8(unzipSync(bytes)["xl/comments1.xml"]);
  expect(xml).toContain('ref="B3"');
  expect(xml).not.toContain(editor);
  expect(xml).not.toContain(done.body);
  const uploaded=await request.post(root+"/import",{multipart:{file:{name:"重新导入.xlsx",mimeType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",buffer:bytes}}});
  expect(uploaded.ok(),await uploaded.text()).toBe(true);
  const imported=root+"/"+(await uploaded.json()).id;
  try {
    const {threads}=await (await request.get(imported+"/reviews")).json();
    expect(threads).toHaveLength(1);
    expect(threads[0].anchor).toMatchObject({row:2,column:1,revision:1});
    expect(threads[0].messages).toHaveLength(1);
    expect(threads[0].messages[0]).toMatchObject({body:note.body+"\n\n已核对 300 元",mentions:[]});
    expect(threads[0].messages[0].authorId).not.toBe(editor);
    const {artifact}=await (await request.get(imported+"/snapshot")).json();
    expect(artifact.revision).toBe(1);
    expect(JSON.stringify(artifact)).not.toContain("未授权人员");
    checkedControl("表格","文件菜单","导出 Excel（含批注）");
  } finally {await request.delete(imported);}
});
