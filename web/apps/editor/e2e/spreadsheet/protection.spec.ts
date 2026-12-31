import { sheetHeaders, sheetSession } from "../support/sheetIdentity.js";
import { readFile } from "node:fs/promises";
import { randomUUID } from "node:crypto";
import { expect, test, type APIRequestContext } from "@playwright/test";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";

const root = "http://127.0.0.1:8788/api/artifacts";
const as = sheetHeaders;
const sheetId = "sheet-1";
const point = { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 };
const set = (column: number, value: string) => ({ type: "setCell", sheetId, row: 0, column, value });
function submit(request: APIRequestContext, id: string, baseRevision: number, user: string, inputs: Array<{ type: string; [key: string]: unknown }>) {
  const transactionId = randomUUID();
  return request.post(`${root}/${id}/transactions`, {
    headers: { ...(user ? as(user) : {}), "If-Match": `"${baseRevision}"`, "x-transaction-id": transactionId },
    data: { protocolVersion: 1, transactionId, intentId: randomUUID(), artifactId: id, actorId: "protection", baseRevision,
      origin: inputs[0].type === "history" ? inputs[0].action ?? "undo" : "local",
      commands: inputs.map(payload => ({ commandId: randomUUID(), typeId: "spreadsheet." + payload.type, payload: payload.type === "history" ? { action: payload.action ?? "undo" } : payload })) },
  });
}
let id: string;
test.beforeEach(async ({ request }) => {
  const created = await request.post(root, { data: { kind: "spreadsheet", title: "表格保护测试" } });
  id = (await created.json()).id;
  expect((await submit(request, id, 1, "", [set(0, "保密内容"), set(1, "可见内容")])).status()).toBe(200);
});
test.afterEach(async ({ request }) => { await request.delete(root + "/" + id); });

test("分享链接、选区权限与整张工作表的保护、修改及解除", async ({ page, browser }) => {
  await page.goto("/?doc=" + id);
  await page.locator('[data-cell="0:0"]').click();
  await page.getByRole("tab", { name: "协作" }).click();
  const bar = page.getByRole("toolbar", { name: "协作" });
  const share = page.getByRole("complementary", { name: "表格分享" });
  const scope = page.getByRole("complementary", { name: "表格保护" });
  const open = () => bar.getByRole("button", { name: "表格保护" }).click();
  await open();
  await scope.getByText("整张工作表", { exact: true }).click();
  const current = scope.getByRole("button", { name: "当前选区 A1", exact: true });
  await expect(current).toHaveAttribute("aria-pressed", "false");
  await current.click();
  await expect(current).toHaveAttribute("aria-pressed", "true");
  await expect(scope.locator("legend")).toContainText("A1");
  await scope.getByText("关闭").click();
  await expect(scope).toBeHidden();
  await open();
  await scope.getByText("分享给协作者").click();
  await expect(share).toBeVisible();
  for (const label of ["关闭", "当前选区 A1", "分享给协作者"]) checkedControl("表格", "表格保护", label);
  await share.getByText("关闭").click();
  await expect(share).toBeHidden();
  await bar.getByRole("button", { name: "分享" }).click();
  const link = await share.getByLabel("表格链接").inputValue();
  expect(new URL(link).searchParams.get("shared")).toBe("1");
  const field = share.getByLabel("表格链接");
  await field.click();
  expect(await field.evaluate((input: HTMLInputElement) => input.value.slice(input.selectionStart!, input.selectionEnd!))).toBe(link);
  await page.evaluate(() => Object.defineProperty(navigator, "clipboard", {
    configurable: true, value: { writeText: async (text: string) => { document.body.dataset.copied = text; } },
  }));
  await share.getByText("复制链接").click();
  await expect(page.locator("body")).toHaveAttribute("data-copied", link);
  for (const label of ["关闭", "表格链接", "复制链接"]) checkedControl("表格", "分享与授权", label);
  await share.getByLabel("用户 ID").fill("reader");
  await share.getByRole("button", { name: "保存权限" }).click();
  await expect(share.getByText("reader · 可查看")).toBeVisible();
  await share.getByLabel("用户 ID").fill("writer");
  await share.getByRole("combobox", { name: "权限" }).click();
  await page.getByRole("option", { name: "可编辑" }).click();
  await share.getByRole("button", { name: "保存权限" }).click();
  await expect(share.getByText("writer · 可编辑")).toBeVisible();
  checkedControl("表格", "协作", "分享");
  await share.getByText("关闭").click();
  await bar.getByRole("button", { name: "表格保护" }).click();
  const panel = page.getByRole("complementary", { name: "表格保护" });
  await panel.getByLabel("其他协作者").selectOption("hidden");
  await panel.getByLabel("reader 的区域权限").selectOption("view");
  await expect(panel.getByLabel("reader 的区域权限").locator('[value="edit"]')).toHaveCount(0);
  await panel.getByText("保存保护").click();
  await expect(panel.getByRole("listitem")).toContainText("默认不可查看");
  if (process.env.SHEET_TEST_KEY) {
    const viewer = await browser.newPage(sheetSession("reader"));
    const editor = await browser.newPage(sheetSession("writer"));
    try {
      await viewer.goto(link);
      await expect(viewer.getByRole("main", { name: "只读表格" })).toBeVisible();
      await expect(viewer.locator('[data-cell="0:0"]')).toHaveText("保密内容");
      await viewer.locator('[data-cell="0:0"]').dblclick();
      await expect(viewer.locator(".ss-grid__editor")).toHaveCount(0);
      await editor.goto(link);
      const a1 = editor.locator('[data-cell="0:0"]');
      await expect(a1).toHaveAttribute("data-access", "hidden");
      await expect(a1).toHaveText("");
      await a1.dblclick();
      await expect(editor.locator(".ss-grid__editor")).toHaveCount(0);
      await expect(editor.locator(".ss__formula-input")).toHaveAttribute("readonly", "");
      await editor.getByRole("tab", { name: "协作" }).click();
      for (const name of ["历史版本", "生成副本"]) await expect(editor.getByRole("toolbar", { name: "协作" }).getByRole("button", { name, exact: true })).toBeDisabled();
      await editor.getByRole("tab", { name: "开始" }).click();
      await expect(editor.getByRole("button", { name: "剪切", exact: true })).toBeDisabled();
      const b1 = editor.locator('[data-cell="0:1"]');
      await b1.dblclick();
      await editor.locator(".ss-grid__editor").fill("协作者更新");
      await editor.locator(".ss-grid__editor").press("Enter");
      await expect(b1).toHaveText("协作者更新");
      await expect(page.locator('[data-cell="0:1"]')).toHaveText("协作者更新");
      expect(await editor.evaluate(key => Object.keys(localStorage).filter(k => k.includes(key) && /offline-(artifact|snapshot)|input-draft/.test(k)), id)).toEqual([]);
      await panel.getByText("修改").click();
      await panel.getByLabel("writer 的区域权限").selectOption("edit");
      await panel.getByText("保存保护").click();
      await expect(a1).toHaveText("保密内容");
    } finally { await viewer.close(); await editor.close(); }
  }
  await panel.getByRole("button", { name: "整张工作表" }).click();
  await panel.getByText("保存保护").click();
  await expect(panel.getByRole("listitem")).toHaveCount(2);
  await page.reload();
  await page.getByRole("tab", { name: "协作" }).click();
  await bar.getByRole("button", { name: "表格保护" }).click();
  await expect(panel.getByRole("listitem")).toHaveCount(2);
  await panel.getByText("解除保护").first().click();
  await expect(panel.getByRole("listitem")).toHaveCount(1);
  await panel.getByText("解除保护").click();
  await expect(panel.getByText("已保护范围（0）")).toBeVisible();
  checkedControl("表格", "协作", "表格保护");
  for (const label of ["整张工作表", "其他协作者", "保存保护"]) checkedControl("表格", "表格保护", label);
  for (const label of ["用户 ID", "权限", "保存权限"]) checkedControl("表格", "分享与授权", label);
});

test("服务端阻止绕过区域权限，原始快照保持完整", async ({ request, browser, baseURL }, info) => {
  test.skip(!process.env.SHEET_TEST_KEY, "需要独立的 Core 测试身份");
  const url = root + "/" + id;
  const permissions = url + "/spreadsheet-protections";
  const writer = as("writer");
  const grant = async (name: string, role: string) => expect((await request.put(url + "/collaborators/" + name, { data: { role } })).status()).toBe(204);
  await grant("writer", "editor"); await grant("reader", "viewer"); await grant("trusted", "editor");
  const rule = { sheetId, range: point, defaultAccess: "hidden", members: { trusted: "edit" } };
  const data = { expectedVersion: 0, expectedRevision: 2, rules: [rule] };
  expect((await request.put(permissions, { headers: writer, data })).status()).toBe(403);
  expect((await request.put(permissions, { data: { ...data, rules: [{ ...rule, members: { reader: "edit" } }] } })).status()).toBe(400);
  expect((await request.put(permissions, { data })).status()).toBe(200);
  expect((await request.put(permissions, { data })).status()).toBe(409);
  expect(await (await request.get(permissions, { headers: writer })).text()).not.toContain("trusted");
  for (const endpoint of ["/source", "/events", "/revisions/2", "/export/xlsx?version=2", "/assets"]) {
    expect((await request.get(url + endpoint, { headers: writer })).status(), endpoint).toBe(403);
  }
  for (const endpoint of ["/snapshot", "/projection/spreadsheet?sheetId=sheet-1&startRow=0&endRow=1&startColumn=0&endColumn=2"]) {
    const response = await request.get(url + endpoint, { headers: writer });
    expect(response.status()).toBe(200);
    expect(await response.text()).not.toContain("保密内容");
    expect(await response.text()).toContain("可见内容");
  }
  const targets = await (await request.get(root + "?scope=linkable", { headers: writer })).json();
  expect(targets.targets).toContainEqual(expect.objectContaining({ artifactId: id, kind: "spreadsheet", role: "editor" }));
  for (const format of ["csv", "tsv", "html"]) {
    const response = await request.get(url + "/export/" + format, { headers: writer });
    expect(response.status()).toBe(200);
    expect(await response.text()).toContain("可见内容");
    expect(await response.text()).not.toContain("保密内容");
  }
  const workbook = await request.get(url + "/export/xlsx", { headers: writer });
  expect(workbook.status()).toBe(200);
  const imported = await request.post(root + "/import", { multipart: { mode: "strict", file: {
    name: "export.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: await workbook.body(),
  } } });
  expect(imported.ok(), await imported.text()).toBeTruthy();
  const copy = root + "/" + (await imported.json()).id;
  try {
    const content = await (await request.get(copy + "/snapshot")).text();
    expect(content).not.toContain("保密内容"); expect(content).toContain("可见内容");
  } finally { await request.delete(copy); }
  const reader = await browser.newPage(sheetSession("reader"));
  try {
    await reader.goto(new URL("/?doc=" + id + "&shared=1", baseURL).href);
    await expect(reader.locator('[data-cell="0:0"]')).toHaveAttribute("data-access", "hidden");
    const [download] = await Promise.all([reader.waitForEvent("download"),
      reader.getByRole("button", { name: "下载 Excel", exact: true }).click()]);
    const { unzipSync, strFromU8 } = await import("fflate");
    const files = unzipSync(await readFile(await download.path()));
    const xml = Object.entries(files).filter(([name]) => name.endsWith(".xml")).map(([, data]) => strFromU8(data)).join("");
    expect(xml).not.toContain("保密内容");
    expect(xml).toContain("可见内容");
  } finally { await reader.close(); }
  const editor = await browser.newPage(sheetSession("writer"));
  try {
    await editor.goto(new URL("/?doc=" + id + "&shared=1", baseURL).href);
    await expect(editor.locator('[data-cell="0:0"]')).toHaveAttribute("data-access", "hidden");
    const before = await (await request.get(url + "/snapshot")).json();
    for (const [label, name] of [
      ["导出当前表 CSV (.csv)", "restricted.csv"], ["导出当前表 TSV (.tsv)", "restricted.tsv"],
      ["导出网页 (.html)", "restricted.html"], ["导出 Excel (.xlsx)", "restricted.xlsx"],
      ["导出 Excel（仅保留值）", "restricted-values.xlsx"],
    ]) {
      await editor.getByRole("button", { name: "文件", exact: true }).click();
      const [download] = await Promise.all([
        editor.waitForEvent("download"), editor.getByRole("menuitem", { name: label, exact: true }).click(),
      ]);
      const buffer = await readFile(await download.path());
      await info.attach(name, { body: buffer, contentType: "application/octet-stream" });
      let content = buffer.toString();
      if (name.endsWith("xlsx")) {
        const result = await request.post(root + "/import", { multipart: { mode: "strict", file: {
          name, mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer,
        } } });
        expect(result.ok(), await result.text()).toBeTruthy();
        const target = root + "/" + (await result.json()).id;
        try { content = await (await request.get(target + "/snapshot")).text(); }
        finally { await request.delete(target); }
      }
      expect(content).toContain("可见内容");
      expect(content).not.toContain("保密内容");
      checkedControl("表格", "文件菜单", label);
    }
    expect(await (await request.get(url + "/snapshot")).json()).toEqual(before);
  } finally { await editor.close(); }
  expect((await submit(request, id, 2, "writer", [{ type: "history" }])).status()).toBe(403);
  const forbidden = [
    set(0, "越权"), { type: "insertRows", sheetId, at: 0, count: 1 },
    { type: "clearRange", sheetId, range: { ...point, endColumn: 1 }, mode: "all" },
    { type: "pasteRange", sheetId, startRow: 0, startColumn: 0, rowCount: 1, columnCount: 2, cells: [], mode: "all" },
    { type: "fillRange", sourceSheetId: sheetId, destinationSheetId: sheetId, sourceRange: point, destinationRange: { ...point, startColumn: 1, endColumn: 1 } },
  ];
  for (const operation of forbidden) {
    const result = await submit(request, id, 2, "writer", [set(1, "不能部分提交"), operation]);
    expect(result.status(), await result.text()).toBe(403);
  }
  const ok = await submit(request, id, 2, "writer", [set(1, "更新")]);
  expect(ok.status()).toBe(200);
  expect(await ok.text()).not.toContain("保密内容");
  expect(await (await request.get(url + "/snapshot")).text()).toContain("保密内容");
  expect((await submit(request, id, 3, "trusted", [set(0, "授权更新")])).status()).toBe(200);
  const whole = { ...rule, range: null, defaultAccess: "view", members: {} };
  expect((await request.put(permissions, { data: { expectedVersion: 1, expectedRevision: 4, rules: [whole, rule] } })).status()).toBe(200);
  expect((await submit(request, id, 4, "trusted", [set(0, "越权")])).status()).toBe(403);
  expect((await submit(request, id, 4, "writer", [set(1, "越权")])).status()).toBe(403);
  await request.delete(url + "/collaborators/trusted");
  await grant("trusted", "editor");
  expect(await (await request.get(url + "/snapshot", { headers: as("trusted") })).text()).not.toContain("授权更新");
});

test("部门编辑与全员查看不覆盖表格保护，降级后下一笔事务按新权限校验", async ({ request }) => {
  const url = root + "/" + id;
  const grant = async (departmentId: string, expectedRole: string, role: string) => {
    const res = await request.put(url + "/organization", { data: { organizationId: "demo", departmentId, expectedRole, role } });
    expect(res.status()).toBe(204);
  };
  const snapshot = (user: string) => request.get(url + "/snapshot", { headers: as(user) });
  await grant("", "none", "viewer");
  await grant("design", "none", "editor");
  const res = await request.put(url + "/spreadsheet-protections", { data: {
    expectedVersion: 0, expectedRevision: 2, rules: [{ sheetId, range: point, defaultAccess: "hidden", members: {} }],
  } });
  expect(res.status()).toBe(200);
  for (const person of ["design-01","pm-01"]) {
    const content = await (await snapshot(person)).text();
    expect(content).toContain("可见内容");
    expect(content).not.toContain("保密内容");
  }
  expect((await submit(request,id,2,"pm-01",[set(1,"只读")])).status()).toBe(403);
  expect((await submit(request,id,2,"design-01",[set(1,"整批失败"),set(0,"不可写")])).status()).toBe(403);
  expect((await submit(request,id,2,"design-01",[set(1,"设计部更新")])).status()).toBe(200);
  await grant("design","editor","none");
  expect((await submit(request,id,3,"design-01",[set(1,"权限已变更")])).status()).toBe(403);
  expect(await (await snapshot("design-01")).text()).toContain("设计部更新");
  await grant("","viewer","none");
  expect((await snapshot("design-01")).status()).toBe(403);
  const full = await (await request.get(url + "/snapshot")).text();
  expect(full).toContain("保密内容");
  expect(full).toContain("设计部更新");
  expect(full).not.toContain("整批失败");
});

test("混合选区不能部分剪切、清空、格式化或粘贴，保护区之外仍能正常写入", async ({ request, browser, baseURL }, info) => {
  test.skip(!process.env.SHEET_TEST_KEY, "需要独立的 Core 测试身份");
  const url = root + "/" + id;
  const before = await (await request.get(url + "/snapshot")).json();
  expect((await request.put(url + "/collaborators/writer", { data: { role: "editor" } })).ok()).toBeTruthy();
  const rules = [{ sheetId, range: { ...point, startColumn: 1, endColumn: 1 }, defaultAccess: "view", members: {} }];
  expect((await request.put(url + "/spreadsheet-protections", { data: { expectedVersion: 0, expectedRevision: 2, rules } })).ok()).toBeTruthy();
  const page = await browser.newPage(sheetSession("writer"));
  try {
    const transactions: unknown[] = [];
    page.on("request", req => {
      if (req.method() === "POST" && req.url().endsWith("/transactions")) transactions.push(req.postDataJSON());
    });
    await page.goto(new URL("/?doc=" + id + "&shared=1", baseURL).href);
    const cell = (col: number) => page.locator('[data-cell="0:' + col + '"]');
    await expect(cell(1)).toHaveAttribute("data-access", "view");
    await page.evaluate(() => {
      document.body.dataset.clip = "甲\t乙";
      Object.defineProperty(navigator, "clipboard", { configurable: true, value: {
        writeText: async (value: string) => { document.body.dataset.clip = value; },
        readText: async () => document.body.dataset.clip,
      } });
    });
    const home = page.getByRole("toolbar", { name: "开始", exact: true });
    const control = (name: string) => home.getByRole("button", { name, exact: true });
    const notice = page.getByText("目标区域包含只读或不可见的单元格，未修改任何内容。", { exact: true });
    await cell(0).click();
    await cell(1).click({ modifiers: ["Shift"] });
    await expect(control("剪切")).toBeDisabled();
    await expect(control("加粗")).toBeDisabled();
    for (const key of ["Control+x", "Control+b", "Delete"]) {
      await page.keyboard.press(key);
      await expect(notice).toBeVisible();
    }
    await expect(page.locator("body")).toHaveAttribute("data-clip", "甲\t乙");
    await cell(0).click({ button: "right" });
    for (const name of ["剪切", "清除内容", "清除格式"]) {
      await expect(page.getByRole("menuitem", { name, exact: true })).toBeDisabled();
    }
    await page.keyboard.press("Escape");
    await cell(0).click();
    await page.keyboard.press("Control+v");
    await expect(notice).toBeVisible();
    await info.attach("混合选区.png", { body: await page.screenshot(), contentType: "image/png" });
    expect(await (await request.get(url + "/snapshot")).json()).toEqual(before);
    expect(transactions).toHaveLength(0);
    await cell(2).click();
    await page.keyboard.press("Control+v");
    await expect(cell(2)).toHaveText("甲");
    await expect(cell(3)).toHaveText("乙");
    await control("加粗").click();
    await expect(cell(2)).toHaveCSS("font-weight", "700");
    await control("剪切").click();
    await expect(cell(2)).toHaveText("");
    await expect(page.locator("body")).toHaveAttribute("data-clip", "甲");
    await expect(cell(0)).toHaveText("保密内容");
    await expect(cell(1)).toHaveText("可见内容");
    expect(transactions).toHaveLength(3);
    expect((await (await request.get(url + "/snapshot")).json()).artifact.revision).toBe(5);
    for (const name of ["剪切", "加粗"]) {
      checkedControl("表格", "开始", name);
      checkedGuard("表格", "开始", name);
    }
  } finally { await page.close(); }
});

test("保护和批注随行列增删、局部移动、撤销重做及版本恢复，保持当前授权", async ({ request }) => {
  test.skip(!process.env.SHEET_TEST_KEY, "需要独立协作者");
  const url = root + "/" + id;
  const rulesUrl = url + "/spreadsheet-protections";
  const writer = as("coordinate-writer");
  expect((await request.put(url + "/collaborators/coordinate-writer", { data: {role:"editor"} })).status()).toBe(204);
  const comment = { threadId:randomUUID(), messageId:randomUUID(), body:"原格讨论", mentions:[],
    anchor:{version:1,revision:2,sheetId,row:0,column:0} };
  expect((await request.post(url + "/reviews", {data:comment})).status()).toBe(201);
  const rule = {sheetId,range:point,defaultAccess:"hidden",members:{}};
  expect((await request.put(rulesUrl,{data:{expectedVersion:0,expectedRevision:2,rules:[rule]}})).status()).toBe(200);
  const verify = async (revision:number,row:number,column:number) => {
    const permission = await (await request.get(rulesUrl)).json();
    expect(permission.rules).toEqual([{...rule,range:{startRow:row,endRow:row,startColumn:column,endColumn:column}}]);
    const { threads }=await (await request.get(url + "/reviews")).json();
    expect(threads).toMatchObject([{threadId:comment.threadId,anchor:{row,column,revision}}]);
    for (const path of ["/snapshot","/reviews"]) {
      const response = await request.get(url + path,{headers:writer});
      expect(response.status()).toBe(200);
      expect(await response.text()).not.toMatch(/保密内容|原格讨论/);
    }
    expect((await submit(request,id,revision,"coordinate-writer",[{...set(column,"越权"),row}])).status()).toBe(403);
    return permission.version;
  };
  const edit = async (revision:number, ...inputs:Parameters<typeof submit>[4]) => {
    const response = await submit(request,id,revision,"",inputs);
    expect(response.status(),await response.text()).toBe(200);
  };
  expect(await verify(2,0,0)).toBe(1);
  await edit(2,{type:"insertRows",sheetId,at:0,count:2},{type:"insertColumns",sheetId,at:0,count:3});
  expect(await verify(3,2,3)).toBe(2);
  const deletion = {type:"deleteColumns",sheetId,at:0,count:2};
  expect((await submit(request,id,3,"",[deletion,{...deletion,at:1}])).status()).toBe(400);
  expect(await verify(3,2,3)).toBe(2);
  await edit(3,deletion);
  expect(await verify(4,2,1)).toBe(3);
  await edit(4,{type:"history"});
  expect(await verify(5,2,3)).toBe(4);
  await edit(5,{type:"history",action:"redo"});
  expect(await verify(6,2,1)).toBe(5);
  await edit(6,{type:"shiftCells",sheetId,range:{...point,startRow:2,endRow:2},direction:"right"});
  expect(await verify(7,2,2)).toBe(6);
  const restored = await request.post(url + "/revisions/2/restore",{headers:{"If-Match":'"7"',"x-transaction-id":randomUUID()}});
  expect(restored.status(),await restored.text()).toBe(200);
  expect(await verify(8,0,0)).toBe(7);
  await edit(8,{type:"history"});
  expect(await verify(9,2,2)).toBe(8);
  await edit(9,{type:"history",action:"redo"});
  expect(await verify(10,0,0)).toBe(9);
  expect((await request.post(url+"/reviews",{data:comment})).status()).toBe(201);
  await verify(10,0,0);
});

test("区域内部插行扩大保护，局部拆分后撤销保留最新协作者授权", async ({ request }) => {
  const url = root + "/" + id;
  const rulesUrl = url + "/spreadsheet-protections";
  const rule = {sheetId,range:{...point,endRow:3,endColumn:2},defaultAccess:"view",members:{}};
  expect((await request.put(rulesUrl,{data:{expectedVersion:0,expectedRevision:2,rules:[rule]}})).status()).toBe(200);
  const insert = {type:"insertRows",sheetId,at:2,count:2};
  const empty = await submit(request,id,2,"",[insert]);
  expect(empty.status()).toBe(400);
  expect(await empty.text()).toContain("没有产生 Spreadsheet 变更");
  expect((await (await request.get(rulesUrl)).json()).rules).toEqual([rule]);
  const moved = await submit(request,id,2,"",[{...set(0,"尾行"),row:3},insert]);
  expect(moved.status(),await moved.text()).toBe(200);
  const expanded = {...rule,range:{...rule.range,endRow:5}};
  expect((await (await request.get(rulesUrl)).json()).rules).toEqual([expanded]);
  expect((await submit(request,id,3,"",[{type:"shiftCells",sheetId,range:point,direction:"right"}])).status()).toBe(200);
  const parts = [{...point,startColumn:1,endColumn:3}, {...expanded.range,startRow:1}];
  expect((await (await request.get(rulesUrl)).json()).rules).toEqual(parts.map(range=>({...rule,range})));
  const rules = parts.map(range=>({...rule,range,defaultAccess:"hidden"}));
  expect((await request.put(rulesUrl,{data:{expectedVersion:3,expectedRevision:4,rules}})).status()).toBe(200);
  expect((await submit(request,id,4,"",[{type:"history"}])).status()).toBe(200);
  expect((await (await request.get(rulesUrl)).json()).rules).toEqual([{...expanded,defaultAccess:"hidden"}]);
  expect((await submit(request,id,5,"",[{type:"history"}])).status()).toBe(200);
  expect((await (await request.get(rulesUrl)).json()).rules).toEqual([{...rule,defaultAccess:"hidden"}]);
});

test("排序批注跟随原格，受限内容不能越界，撤销和恢复不改变现有授权", async ({ request }) => {
  const url = root + "/" + id;
  const rulesUrl = url + "/spreadsheet-protections";
  const anchor = { version:1, revision:2, sheetId, row:0, column:0 };
  for (const column of [0,1]) {
    const data = {threadId:randomUUID(),messageId:randomUUID(),body:"原列" + column,mentions:[],anchor:{...anchor,column}};
    expect((await request.post(url+"/reviews",{data})).status()).toBe(201);
  }
  const rule = {sheetId, range:point, defaultAccess:"hidden", members:{}};
  const protect = async (expectedVersion:number, expectedRevision:number, endRow:number) => {
    const rules = [{...rule,range:{...point,endRow}}];
    const response = await request.put(rulesUrl,{data:{expectedVersion,expectedRevision,rules}});
    expect(response.status(),await response.text()).toBe(200);
  };
  const verify = async (row:number) => {
    const {threads} = await (await request.get(url+"/reviews")).json();
    expect(threads.map((t:{anchor:{column:number;row:number}}) => [t.anchor.column,t.anchor.row]).sort()).toEqual([[0,row],[1,0]]);
  };
  await protect(0,2,0);
  const sort = {type:"sortRange",sheetId,range:{...point,endRow:4},keys:[{column:0,direction:"ascending"}]};
  const batch = [{...set(0,"B"),row:2},{...set(0,"A"),row:4},sort];
  const blocked = await submit(request,id,2,"",batch);
  expect(blocked.status()).toBe(400);
  expect(await blocked.text()).toContain("保护区域边界");
  await verify(0);
  await protect(1,2,4);
  const sorted = await submit(request,id,2,"",batch);
  expect(sorted.status(),await sorted.text()).toBe(200);
  await verify(4);
  await protect(2,3,0);
  expect((await submit(request,id,3,"",[{type:"history"}])).status()).toBe(400);
  await verify(4);
  await protect(3,3,4);
  expect((await submit(request,id,3,"",[{type:"history"}])).status()).toBe(200);
  await verify(0);
  expect((await submit(request,id,4,"",[{type:"history",action:"redo"}])).status()).toBe(200);
  await verify(4);
  expect((await request.post(url+"/revisions/2/restore",{headers:{"If-Match":'"5"',"x-transaction-id":randomUUID()}})).status()).toBe(200);
  await verify(0);
  expect((await (await request.get(rulesUrl)).json()).version).toBe(4);
});

test("整行保护覆盖未来列，指定编辑者能写，其他人只能填写下一行", async ({ page, request }) => {
  test.skip(!process.env.SHEET_TEST_KEY, "需要独立的 Core 测试身份");
  const url = root + "/" + id;
  for (const name of ["writer", "second"]) {
    expect((await request.put(url + "/collaborators/" + name, { data: { role: "editor" } })).status()).toBe(204);
  }
  await page.goto("/?doc=" + id);
  await page.locator('[data-cell="0:1"]').click();
  await page.getByRole("tab", { name: "协作" }).click();
  await page.getByRole("toolbar", { name: "协作" }).getByRole("button", { name: "表格保护" }).click();
  const panel = page.getByRole("complementary", { name: "表格保护" });
  await panel.getByRole("button", { name: "整行保护" }).click();
  await panel.getByLabel("其他协作者").selectOption("hidden");
  await panel.getByLabel("writer 的区域权限").selectOption("edit");
  await panel.getByText("保存保护").click();
  await expect(panel.getByRole("listitem")).toContainText("A1:XFD1");
  expect((await submit(request, id, 2, "second", [set(26, "新列")])).status()).toBe(403);
  expect((await submit(request, id, 2, "writer", [set(1, "指定填写")])).status()).toBe(200);
  expect((await submit(request, id, 3, "second", [{...set(1, "下一行"), row: 1}])).status()).toBe(200);
  const visible = await (await request.get(url + "/snapshot", { headers: as("second") })).text();
  expect(visible).toContain("下一行");
  expect(visible).not.toContain("指定填写");
  expect(visible).not.toContain("保密内容");
});

test("两名编辑者同时认领空行只有一方能写，清空及重试也不能换人", async ({ request }) => {
  const url = root + "/" + id;
  const users = ["writer", "second"];
  for (const user of users) {
    expect((await request.put(url + "/collaborators/" + user, { data: { role: "editor" } })).status()).toBe(204);
  }
  expect((await request.patch(url + "/spreadsheet-protections", { data: {
    expectedVersion: 0, expectedRevision: 2, sheetId, column: 0, enabled: true, wholeRow: true,
  } })).status()).toBe(200);
  const entry = (column: number, value: string | null) => ({ type: "setCell", row: 1, column, sheetId, value });
  const values = ["甲的测试号码001", "乙的测试号码002"];
  const attempts = await Promise.all(users.map((user, i) => submit(request, id, 2, user, [entry(i, values[i])])));
  const winner = attempts.findIndex(result => result.ok());
  expect(attempts.filter(result => result.ok())).toHaveLength(1);
  const loser = 1 - winner;
  expect([403, 409, 412]).toContain(attempts[loser].status());
  expect(await attempts[loser].text()).not.toContain(values[winner]);
  const snapshot = async (index?: number) => {
    const response = await request.get(url + "/snapshot", { headers: index === undefined ? {} : as(users[index]) });
    expect(response.status()).toBe(200);
    return (await response.json()).artifact;
  };
  const owner = await snapshot();
  expect(owner.revision).toBe(3);
  expect(JSON.stringify(owner)).toContain(values[winner]);
  expect(JSON.stringify(owner)).not.toContain(values[loser]);
  expect(JSON.stringify(await snapshot(loser))).not.toContain(values[winner]);
  expect((await submit(request, id, 3, users[loser], [entry(loser, values[loser])])).status()).toBe(403);
  expect((await submit(request, id, 3, users[winner], [entry(winner, null)])).status()).toBe(200);
  expect((await submit(request, id, 4, users[loser], [entry(loser, values[loser])])).status()).toBe(403);
  expect((await submit(request, id, 4, users[winner], [entry(25, "重新填写")])).status()).toBe(200);
  expect(JSON.stringify(await snapshot(loser))).not.toContain("重新填写");
  expect((await snapshot()).revision).toBe(5);
});

test("整列保护覆盖第一行和未来行，插入、撤销、恢复和整行保护互不削弱", async ({page,request}) => {
  const url = root + "/" + id;
  expect((await request.put(url+"/collaborators/second",{data:{role:"editor"}})).status()).toBe(204);
  await page.goto("/?doc="+id);
  await page.locator('[data-cell="0:0"]').click();
  await page.getByRole("tab",{name:"协作"}).click();
  await page.getByRole("toolbar",{name:"协作"}).getByRole("button",{name:"表格保护"}).click();
  const panel = page.getByRole("complementary",{name:"表格保护"});
  await panel.getByRole("button",{name:"整列保护"}).click();
  await panel.getByLabel("其他协作者").selectOption("hidden");
  await panel.getByText("保存保护").click();
  await expect(panel.getByRole("listitem")).toContainText("A1:A1048576");
  await panel.getByRole("button",{name:"整行保护"}).click();
  await panel.getByLabel("其他协作者").selectOption("hidden");
  await panel.getByText("保存保护").click();
  await expect(panel.getByRole("listitem")).toHaveCount(2);
  await panel.getByText("关闭").click();
  const verify = async (version:number, offset:number) => {
    const {rules} = await (await request.get(url+"/spreadsheet-protections")).json();
    expect(rules.map((r:{range:unknown})=>r.range)).toEqual([
      {startRow:0,endRow:1048575,startColumn:offset,endColumn:offset},
      {startRow:offset,endRow:offset,startColumn:0,endColumn:16383}]);
    for (const [row,col] of [[0,offset],[offset,0],[1048575,offset],[offset,16383]]) {
      expect((await submit(request,id,version,"second",[{...set(col,"不应写入"),row}])).status()).toBe(403);
    }
    expect(await (await request.get(url+"/snapshot",{headers:as("second")})).text()).not.toContain("保密内容");
  };
  await verify(2,0);
  const edit = async (version:number,...payload:Parameters<typeof submit>[4]) => {
    const res = await submit(request,id,version,"",payload);
    expect(res.status(),await res.text()).toBe(200);
  };
  await edit(2,{type:"insertRows",sheetId,at:0,count:1},{type:"insertColumns",sheetId,at:0,count:1});
  await verify(3,1);
  await edit(3,{type:"history"});
  await verify(4,0);
  await edit(4,{type:"history",action:"redo"});
  await verify(5,1);
  expect((await request.post(url+"/revisions/2/restore",{headers:{"If-Match":'"5"',"x-transaction-id":randomUUID()}})).status()).toBe(200);
  await verify(6,0);
});

test("整行隐私开启后服务端拒绝拼音、色彩、图标和序列排序，名单与工作簿版本不变",async({request})=>{
  const url=root+"/"+id;
  expect((await request.put(url+"/collaborators/writer",{data:{role:"editor"}})).status()).toBe(204);
  expect((await submit(request,id,2,"",[{...set(0,"个人记录"),row:1}])).status()).toBe(200);
  expect((await request.patch(url+"/spreadsheet-protections",{data:{
    expectedVersion:0,expectedRevision:3,sheetId,column:0,enabled:true,wholeRow:true,
    assignments:[{row:1,userId:"writer"}],
  }})).status()).toBe(200);
  for (const user of ["","writer"]) {
    for (const rule of [{type:"pinyin"},{type:"custom",values:["一","二"]},{type:"fillColor",color:"#00ccff"},{type:"fontColor",color:""},
      {type:"icon",icon:{icons:"3Arrows",index:2}},{type:"icon",icon:null}]) {
      const response=await submit(request,id,3,user,[{type:"sortRange",sheetId,range:{...point,endRow:1,endColumn:1},
        keys:[{column:0,direction:"ascending"}],criteria:[rule]}]);
      expect([400,403]).toContain(response.status());
      expect(await response.text()).not.toContain("保密内容");
    }
  }
  const artifact=(await (await request.get(url+"/snapshot",{headers:as("writer")})).json()).artifact;
  expect(artifact.revision).toBe(3);
  expect(JSON.stringify(artifact)).not.toContain("保密内容");
  expect(artifact.payload.data.sheets[0].cells).toContainEqual(expect.objectContaining({row:1,column:0,value:"个人记录"}));
});

test("局部右移分成三块，协作者实时看到新边界，批注、下载与撤销均按当前权限处理", async ({page, request, browser},info) => {
  test.skip(!process.env.SHEET_TEST_KEY, "需要独立协作者");
  const url = root+"/"+id;
  const policy = url+"/spreadsheet-protections";
  const rules = async () => {
    const result = await (await request.get(policy)).json();
    if (process.env.OO_E2E_ENCRYPTED === "1") expect(result.storageEncrypted).toBe(true);
    return result.rules;
  };
  const peer = "writer";
  const trustee = "trusted";
  for (const user of [peer,trustee]) {
    const share = await request.put(url+"/collaborators/"+user,{data:{role:"editor"}});
    expect(share.ok(), await share.text()).toBe(true);
  }
  const input = ["内部甲","内部乙","内部丙","公开项"].map((v,i)=>({...set(i,v),row:1}));
  expect((await submit(request,id,2,"",input)).status()).toBe(200);
  const comment={threadId:randomUUID(),messageId:randomUUID(),body:"讨论乙",mentions:[],
    anchor:{version:1,revision:3,sheetId,row:1,column:1}};
  expect((await request.post(url+"/reviews",{data:comment})).status()).toBe(201);
  const rule = {sheetId,range:{...point,endRow:2,endColumn:2},defaultAccess:"hidden",members:{[trustee]:"edit"}};
  expect((await request.put(policy,{data:{expectedVersion:0,expectedRevision:3,rules:[rule]}})).ok()).toBe(true);
  const editor = await browser.newPage(sheetSession(peer));
  const outsider = (col:number) => editor.locator('[data-cell="1:'+col+'"]');
  const anchor = async () => (await (await request.get(url+"/reviews")).json()).threads[0].anchor;
  try {
    await page.goto("/?doc="+id);
    await editor.goto("/?doc="+id+"&shared=1");
    await expect(outsider(3)).toHaveText("公开项");
    await expect(outsider(0)).toHaveAttribute("data-access","hidden");
    const marker = (address:string) => page.getByRole("button",{name:"查看批注 "+address,exact:true});
    await expect(marker("B2")).toBeVisible();
    await page.locator('[data-cell="1:0"]').click({button:"right"});
    await page.getByRole("menuitem",{name:"插入单元格",exact:true}).click();
    await page.getByRole("menuitem",{name:"现有单元格右移",exact:true}).click();
    await expect(page.locator(".ss__status")).toContainText("revision 4");
    const parts = [
      {...point,endColumn:2},
      {startRow:1,endRow:1,startColumn:1,endColumn:3},
      {startRow:2,endRow:2,startColumn:0,endColumn:2},
    ].map(range=>({...rule,range}));
    expect(await rules()).toEqual(parts);
    await expect(outsider(4)).toHaveText("公开项");
    await expect(outsider(0)).not.toHaveAttribute("data-access","hidden");
    for(const col of [1,2,3]) {
      await expect(outsider(col)).toHaveAttribute("data-access","hidden");
      await expect(outsider(col)).toHaveText("");
    }
    expect(await anchor()).toMatchObject({revision:4,row:1,column:2});
    await expect(marker("C2")).toBeVisible({timeout:4000});
    await expect(marker("B2")).toHaveCount(0);
    await expect(editor.getByRole("button",{name:"查看批注 C2"})).toHaveCount(0);
    for (const path of ["/snapshot","/reviews","/export/tsv"]) {
      const res=await request.get(url+path,{headers:as(peer)});
      expect(res.ok()).toBe(true);
      expect(await res.text()).not.toMatch(/内部甲|内部乙|内部丙|讨论乙|保密内容/);
    }
    expect(await (await request.get(url+"/snapshot",{headers:as(trustee)})).text()).toContain("内部丙");
    expect((await submit(request,id,4,peer,[{...set(0,"不应写入"),row:1},{...set(3,"越界"),row:1}])).status()).toBe(403);
    await page.getByRole("tab",{name:"协作",exact:true}).click();
    await page.getByRole("toolbar",{name:"协作"}).getByRole("button",{name:"表格保护"}).click();
    const panel=page.getByRole("complementary",{name:"表格保护"});
    await expect(panel.getByRole("listitem")).toHaveCount(3);
    await page.screenshot({path:info.outputPath("protected-strips.png")});
    await panel.getByRole("button",{name:/定位 .* B2:D2/}).click();
    await expect(panel).toBeHidden();
    await expect(page.locator(".ss__formula-input")).toHaveValue("内部甲");
    await page.getByRole("toolbar",{name:"协作"}).getByRole("button",{name:"表格保护"}).click();
    await expect(panel.getByRole("button",{name:"当前选区 B2:D2"})).toBeVisible();
    await panel.getByText("关闭").click();
    await page.getByRole("tab",{name:"开始",exact:true}).click();
    await page.getByTitle("撤销",{exact:true}).click();
    await expect(outsider(3)).toHaveText("公开项");
    await expect(outsider(0)).toHaveAttribute("data-access","hidden");
    expect(await rules()).toEqual([rule]);
    expect(await anchor()).toMatchObject({revision:5,row:1,column:1});
    await expect(marker("B2")).toBeVisible({timeout:4000});
    await expect(marker("C2")).toHaveCount(0);
    await page.getByTitle("重做",{exact:true}).click();
    await expect(outsider(3)).toHaveAttribute("data-access","hidden");
    await expect(outsider(4)).toHaveText("公开项");
    expect(await rules()).toEqual(parts);
    await expect(marker("C2")).toBeVisible({timeout:4000});
    const changed=parts.map((r,i)=>i===1?{...r,members:{}}:r);
    expect((await request.put(policy,{data:{expectedVersion:4,expectedRevision:6,rules:changed}})).ok()).toBe(true);
    const restored=await request.post(url+"/revisions/3/restore",{headers:{"If-Match":'"6"',"x-transaction-id":randomUUID()}});
    expect(restored.status(),await restored.text()).toBe(200);
    changed[1].range={...point,startRow:1,endRow:1,endColumn:2};
    expect(await rules()).toEqual(changed);
    expect(await anchor()).toMatchObject({revision:7,row:1,column:1});
    const snapshot=await (await request.get(url+"/snapshot",{headers:as(trustee)})).text();
    expect(snapshot).toContain("保密内容");
    expect(snapshot).not.toContain("内部乙");
    expect((await submit(request,id,7,trustee,[{...set(1,"已撤权"),row:1}])).status()).toBe(403);
  } finally { await editor.close(); }
});

test("局部上移与左移按顺序拆分，整批撤销合并，越界或重复范围不写入", async ({request})=>{
  const url=root+"/"+id;
  const permissions=url+"/spreadsheet-protections";
  const policy=async()=> (await (await request.get(permissions)).json());
  const snapshot=async()=> (await (await request.get(url+"/snapshot")).json()).artifact;
  const area=(r:number,e:number,c:number,d:number)=>({startRow:r,endRow:e,startColumn:c,endColumn:d});
  const protect=(range:typeof point)=>({sheetId,range,defaultAccess:"hidden",members:{}});
  const save=async(expectedVersion:number,expectedRevision:number,rules:ReturnType<typeof protect>[])=>{
    const res=await request.put(permissions,{data:{expectedVersion,expectedRevision,rules}});
    expect(res.ok(),await res.text()).toBe(true);
  };
  const seed=await submit(request,id,2,"",[0,1,2].flatMap(i=>[0,1,2].map(j=>({...set(j+2,"样本"+i+j),row:i+3}))));
  expect(seed.ok(),await seed.text()).toBe(true);
  const original=await snapshot();
  const outer=protect(area(3,5,2,4));
  const up={type:"shiftCells",sheetId,direction:"up",range:area(1,1,3,3)};
  const left={type:"shiftCells",sheetId,direction:"left",range:area(3,3,0,0)};
  await save(0,3,[outer]);
  const result=await submit(request,id,3,"",[up,left]);
  expect(result.ok(),await result.text()).toBe(true);
  const split=[area(3,3,1,1),area(4,5,2,2),area(2,2,3,3),area(3,3,2,2),area(4,4,3,3),
    area(3,3,3,3),area(4,5,4,4)].map(protect);
  expect(await policy()).toMatchObject({version:2,rules:split});
  const undo=await submit(request,id,4,"",[{type:"history"}]);
  expect(undo.ok(),await undo.text()).toBe(true);
  expect(await policy()).toMatchObject({version:3,rules:[outer]});
  expect((await snapshot()).payload).toEqual(original.payload);
  const fail=async(message:string,cmd=up)=>{
    const before=await policy();
    const res=await submit(request,id,5,"",[set(0,"整笔应回滚"),cmd]);
    expect(res.status()).toBe(400);
    expect(await res.text()).toContain(message);
    expect(await policy()).toEqual(before);
    expect(await snapshot()).toEqual({...original,revision:5});
  };
  await fail("保护区域边界",{...up,range:area(3,3,3,3)});
  await save(3,5,[outer,protect(area(3,5,2,2))]);
  await fail("重复的保护范围");
  await save(4,5,[protect(area(3,3,0,16383))]);
  await fail("拆分保护区域");
  await save(5,5,[outer,...Array.from({length:254},(_,i)=>protect(area(0,0,i,i)))]);
  await fail("256");
});

test("只读窗口关闭批注面板时，标记跟随连续两次移动，旧格不显示讨论内容", async ({request,browser})=>{
  test.skip(!process.env.SHEET_TEST_KEY, "需要独立协作者");
  const url=root+"/"+id;
  expect((await request.put(url+"/collaborators/reader",{data:{role:"viewer"}})).ok()).toBe(true);
  const note={threadId:randomUUID(),messageId:randomUUID(),body:"跟随工号",mentions:[],
    anchor:{version:1,revision:2,sheetId,row:0,column:1}};
  expect((await request.post(url+"/reviews",{data:note})).status()).toBe(201);
  const viewer=await browser.newPage(sheetSession("reader"));
  const marker=(ref:string)=>viewer.getByRole("button",{name:"查看批注 "+ref,exact:true});
  try {
    await viewer.goto("/?doc="+id+"&shared=1");
    await expect(marker("B1")).toBeVisible();
    const first={type:"shiftCells",sheetId,range:point,direction:"right"};
    const second={...first,direction:"down",range:{...point,startColumn:2,endColumn:2}};
    expect((await submit(request,id,2,"",[first])).ok()).toBe(true);
    expect((await submit(request,id,3,"",[second])).ok()).toBe(true);
    await expect(viewer.locator('[data-cell="1:2"]')).toHaveText("可见内容");
    await expect(marker("C2")).toBeVisible({timeout:4000});
    await expect(marker("B1")).toHaveCount(0);
    await expect(marker("C1")).toHaveCount(0);
    await marker("C2").click();
    const panel=viewer.getByRole("complementary",{name:"表格批注"});
    await expect(panel).toContainText("跟随工号");
    await expect(panel).toContainText("C2");
    expect((await submit(request,id,4,"",[{type:"history"}])).ok()).toBe(true);
    await expect(viewer.locator('[data-cell="0:2"]')).toHaveText("可见内容");
    await expect(panel).toContainText("C1",{timeout:4000});
    await expect(panel).toContainText("跟随工号");
  } finally {await viewer.close();}
});
