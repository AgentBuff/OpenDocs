import { readFile } from "node:fs/promises";
import { randomUUID } from "node:crypto";
import { expect, test, type APIRequestContext } from "@playwright/test";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";

const root = "http://127.0.0.1:8788/api/artifacts";
const as = (user: string) => ({ "x-oo-user": user });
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
  if (process.env.OO_TRUST_USER_HEADER === "1") {
    const viewer = await browser.newPage({ extraHTTPHeaders: as("reader") });
    const editor = await browser.newPage({ extraHTTPHeaders: as("writer") });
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
  test.skip(process.env.OO_TRUST_USER_HEADER !== "1", "需要测试身份头");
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
  const editor = await browser.newPage({ extraHTTPHeaders: writer });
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
  test.skip(process.env.OO_TRUST_USER_HEADER !== "1", "需要测试身份头");
  const url = root + "/" + id;
  const before = await (await request.get(url + "/snapshot")).json();
  expect((await request.put(url + "/collaborators/writer", { data: { role: "editor" } })).ok()).toBeTruthy();
  const rules = [{ sheetId, range: { ...point, startColumn: 1, endColumn: 1 }, defaultAccess: "view", members: {} }];
  expect((await request.put(url + "/spreadsheet-protections", { data: { expectedVersion: 0, expectedRevision: 2, rules } })).ok()).toBeTruthy();
  const page = await browser.newPage({ extraHTTPHeaders: as("writer") });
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
  test.skip(process.env.OO_TRUST_USER_HEADER !== "1", "需要独立协作者");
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

test("区域内部插行扩大保护，禁止局部拆分，撤销保留最新协作者授权", async ({ request }) => {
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
  expect((await submit(request,id,3,"",[{type:"shiftCells",sheetId,range:point,direction:"right"}])).status()).toBe(400);
  expect((await request.put(rulesUrl,{data:{expectedVersion:2,expectedRevision:3,rules:[{...expanded,defaultAccess:"hidden"}]}})).status()).toBe(200);
  expect((await submit(request,id,3,"",[{type:"history"}])).status()).toBe(200);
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
