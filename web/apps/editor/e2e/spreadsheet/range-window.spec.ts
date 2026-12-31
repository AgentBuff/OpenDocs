import { sheetSession } from "../support/sheetIdentity.js";
import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import { randomUUID } from "node:crypto";
import { checkedControl } from "../support/toolbarChecks.js";
const api = "/api/artifacts";
const sheetId = "sheet-1";
const root = (id: string) => api + "/" + id;
const value = (row: number, column: number, v: unknown) => ({ type: "setCell", sheetId, row, column, value: v });
async function save(
  request: APIRequestContext,
  id: string,
  baseRevision: number,
  inputs: Record<string, unknown>[],
) {
  const transactionId = randomUUID();
  const res = await request.post(root(id) + "/transactions", {
    headers: { "If-Match": '"' + baseRevision + '"', "x-transaction-id": transactionId },
    data: {
      protocolVersion: 1,
      transactionId,
      intentId: randomUUID(),
      artifactId: id,
      actorId: "range-tests",
      origin: "local",
      baseRevision,
      commands: inputs.map((payload) => ({
        typeId: "spreadsheet." + payload.type,
        commandId: randomUUID(),
        payload,
      })),
    },
  });
  expect(res.ok(), await res.text()).toBeTruthy();
}
const ids: string[] = [];
async function create(request: APIRequestContext, title: string) {
  const response = await request.post(api, { data: { kind: "spreadsheet", title } });
  expect(response.ok()).toBe(true);
  const id: string = (await response.json()).id;
  ids.push(id);
  return id;
}
test.afterEach(async ({ request }) => {
  for (const id of ids.splice(0)) await request.delete(root(id));
});

async function picker(page: Page, request: APIRequestContext, peer = false) {
  const source = await create(request, "源窗口");
  const dest = await create(request, "区域汇总");
  await save(request, source, 1, [value(0,0,"华东"),value(1,1,42)]);
  if (peer) {
    const user = "range-window-viewer";
    for (const [id,role] of [[source,"viewer"],[dest,"editor"]]) {
      expect((await request.put(root(id)+"/collaborators/"+user,{data:{role}})).ok()).toBeTruthy();
    }
  }
  await page.goto("/?doc="+dest);
  await page.locator('[data-cell="0:0"]').click();
  await page.getByRole("tab", {name:"公式",exact:true}).click();
  await page.getByRole("button", {name:"查找与引用",exact:true}).click();
  await page.locator(".ssr__fn-option").getByText("IMPORTRANGE",{exact:true}).click();
  await page.getByRole("button",{name:"选择源表格"}).click();
  const dialog = page.getByRole("dialog",{name:"跨文件引用"});
  await dialog.getByLabel("源表格",{exact:true}).selectOption(source);
  const input = dialog.getByLabel("引用区域");
  const open = async () => {
    const launch = dialog.getByRole("button",{name:"在新窗口选择区域"});
    await expect(launch).toBeEnabled();
    await expect(dialog.getByLabel("源表格",{exact:true})).toHaveValue(source);
    const [popup] = await Promise.all([page.waitForEvent("popup"), launch.click()]);
    await expect(popup.getByRole("table")).toBeVisible();
    return popup;
  };
  return {source, dialog, input, open};
}

test("源表窗口反向拖选，跨页扩选与整列，取消不覆盖，确认填入公式", async ({page, request}) => {
  const {dialog,input,open} = await picker(page,request);
  const popup = await open();
  await expect(popup.getByLabel("A1",{exact:true})).toHaveText("华东");
  await expect(popup.getByLabel("B2",{exact:true})).toHaveText("42");
  await popup.getByLabel("B2",{exact:true}).dragTo(popup.getByLabel("A1",{exact:true}));
  await expect(popup.locator("output")).toHaveText("A1:B2");
  await popup.getByText("下一页",{exact:true}).click();
  await popup.getByLabel("B21",{exact:true}).click({modifiers:["Shift"]});
  await expect(popup.locator("output")).toHaveText("B2:B21");
  await popup.getByRole("columnheader",{name:"C",exact:true}).dragTo(popup.getByRole("columnheader",{name:"A",exact:true}));
  await expect(popup.locator("output")).toHaveText("A:C");
  await Promise.all([popup.waitForEvent("close"), popup.getByText("取消").click()]);
  await expect(input).toHaveValue("A1");
  const second = await open();
  await second.getByLabel("C4",{exact:true}).dragTo(second.getByLabel("B2",{exact:true}));
  await Promise.all([second.waitForEvent("close"), second.getByText("使用选区").click()]);
  await expect(input).toHaveValue("B2:C4");
  checkedControl("表格", "跨文件引用", "在新窗口选择区域");
  await dialog.getByText("填入公式").click();
  await expect(page.getByRole("textbox",{name:"公式栏",exact:true})).toHaveValue(/!B2:C4"\)$/);
});

test("跨窗口预览更新后需复核，源表被移除时清空预览且禁止确认", async ({page,request}) => {
  const {source,input,open} = await picker(page,request);
  const popup = await open();
  await popup.getByLabel("B2",{exact:true}).click();
  await save(request,source,2,[value(1,1,99)]);
  const apply = popup.getByText("使用选区");
  await apply.click();
  await expect(popup.getByRole("alert")).toContainText("重新确认");
  await expect(popup.getByLabel("B2",{exact:true})).toHaveText("99");
  await expect(input).toHaveValue("A1");
  expect((await request.delete(root(source))).ok()).toBeTruthy();
  await expect(popup.getByRole("alert")).toContainText("复制权限", { timeout: 3500 });
  await expect(popup.getByRole("table")).toHaveCount(0);
  await expect(apply).toBeDisabled();
  await expect(input).toHaveValue("A1");
});

test("源表查看者在选区窗口内被禁复制，不能继续查看预览或带回地址",async ({browser,request}) => {
  test.skip(!process.env.SHEET_TEST_KEY,"需要本地多账号测试环境");
  const page = await browser.newPage(sheetSession("range-window-viewer"));
  try {
    const {source,input,open,dialog} = await picker(page,request,true);
    const popup = await open();
    await popup.getByLabel("B2",{exact:true}).click();
    const url = root(source)+"/security";
    const settings = await (await request.get(url)).json();
    expect((await request.put(url,{data:{...settings,allowCopy:false}})).ok()).toBeTruthy();
    await expect(popup.getByRole("alert")).toContainText("复制权限", { timeout: 3500 });
    await expect(popup.getByText("华东")).toHaveCount(0);
    await expect(popup.getByText("使用选区")).toBeDisabled();
    await expect(input).toHaveValue("A1");
    await popup.getByText("取消").click();
    await dialog.getByText("填入公式").click();
    await expect(dialog.getByRole("alert")).toContainText("复制权限");
    await expect(dialog).toBeVisible();
  } finally { await page.close(); }
});

test("直接在格内输入 IMPORTRANGE 后打开源表，取消保留草稿，跨窗口选区只写入目标格", async ({ page, request }) => {
  const source = await create(request, "跨文件明细");
  const dest = await create(request, "格内汇总");
  await save(request, source, 1, [value(0, 0, 12), value(1, 0, 30)]);
  await page.goto("/?doc=" + dest);
  const target = page.locator('[data-cell="3:2"]');
  await target.click();
  await page.keyboard.type("=SUM(IMPORTRANGE(");
  const trigger = page.getByRole("button", { name: "选择源表格" });
  await trigger.click();
  const dialog = page.getByRole("dialog", { name: "跨文件引用" });
  await dialog.getByText("取消").click();
  const bar = page.getByRole("textbox", { name: "公式栏", exact: true });
  await expect(bar).toBeFocused();
  await expect(bar).toHaveValue("=SUM(IMPORTRANGE(");
  await trigger.click();
  await dialog.getByLabel("源表格", { exact: true }).selectOption(source);
  const [popup] = await Promise.all([page.waitForEvent("popup"), dialog.getByText("在新窗口选择区域").click()]);
  await popup.getByLabel("A1", { exact: true }).dragTo(popup.getByLabel("A2", { exact: true }));
  await popup.getByText("使用选区").click();
  await expect(dialog.getByLabel("引用区域")).toHaveValue("A1:A2");
  await dialog.getByText("填入公式").click();
  await expect(bar).toBeFocused();
  await expect(bar).toHaveValue(/!A1:A2"\)$/);
  expect((await (await request.get(root(dest))).json()).version).toBe(1);
  await page.keyboard.type(")");
  await bar.press("Enter");
  await expect(target).toHaveText("42");
  await page.reload();
  await expect(target).toHaveText("42");
  expect((await (await request.get(root(dest))).json()).version).toBe(2);
});

test("源窗口按工作表边界停止翻页，刷新后可选择远处新增的数据", async ({ page, request }) => {
  const { source, input, open } = await picker(page, request);
  await input.fill("Z1000");
  const popup = await open();
  const right = popup.getByRole("button", { name: "向右" });
  const down = popup.getByRole("button", { name: "下一页" });
  await expect(popup.getByLabel("Z1000", { exact: true })).toBeVisible();
  await expect(popup.getByLabel("AA1001", { exact: true })).toHaveCount(0);
  await expect(right).toBeDisabled();
  await expect(down).toBeDisabled();
  await save(request, source, 2, [value(1020, 36, "末格")]);
  await popup.getByRole("button", { name: "刷新" }).click();
  await right.click();
  await down.click();
  const last = popup.getByLabel("AK1021", { exact: true });
  await expect(last).toHaveText("末格");
  await expect(right).toBeDisabled();
  await expect(down).toBeDisabled();
  await last.click();
  await popup.getByRole("button", { name: "使用选区" }).click();
  await expect(input).toHaveValue("AK1021");
});

test("选区窗口随源表隐私规则清除旧值，拖选和手输均禁止引用隐藏区域", async ({browser,request}) => {
  test.skip(!process.env.SHEET_TEST_KEY,"需要本地多账号测试环境");
  const page = await browser.newPage(sheetSession("range-window-viewer"));
  try {
    const {source,input,open,dialog} = await picker(page,request,true);
    const popup = await open();
    const a1 = popup.getByLabel("A1",{exact:true});
    await expect(a1).toHaveText("华东");
    const reply = await request.patch(root(source)+"/spreadsheet-protections", { data: {
      sheetId, column: 0, enabled: true, expectedRevision: 2, expectedVersion: 0
    } });
    expect(reply.status()).toBe(200);
    await expect(a1).toHaveAttribute("data-hidden","true",{timeout:3500});
    await expect(a1).toHaveText("");
    await expect(popup.getByText("使用选区")).toBeDisabled();
    await popup.getByLabel("B2",{exact:true}).click();
    await expect(popup.getByText("使用选区")).toBeEnabled();
    await popup.getByRole("rowheader",{name:"2",exact:true}).click();
    await expect(popup.getByText("使用选区")).toBeEnabled();
    await popup.getByRole("rowheader",{name:"1",exact:true}).click();
    await expect(popup.getByText("使用选区")).toBeDisabled();
    await popup.getByRole("columnheader",{name:"A",exact:true}).click();
    await expect(popup.getByText("使用选区")).toBeDisabled();
    await Promise.all([popup.waitForEvent("close"), popup.getByText("取消").click()]);
    await input.fill("A:B");
    await dialog.getByText("填入公式").click();
    await expect(dialog.getByRole("alert")).toContainText("不可见");
    await input.fill("B2");
    await dialog.getByText("填入公式").click();
    await expect(dialog).toBeHidden();
  } finally { await page.close(); }
});

test("跨文件工作簿复制时遇到慢请求，立即粘贴会等待公式并平移引用", async ({ page, request }) => {
  const source = await create(request, "编号来源");
  const dest = await create(request, "公式复制");
  await save(request, source, 1, [value(0, 0, 12)]);
  await save(request, dest, 1, [
    { ...value(0, 0, null), formula: "=B1+1" },
    value(0, 1, 4), value(1, 1, 7),
    { ...value(0, 2, null), formula: `=IMPORTRANGE("${source}","Sheet 1!A1")` },
  ]);
  await page.goto("/?doc=" + dest);
  const a1 = page.locator('[data-cell="0:0"]');
  const a2 = page.locator('[data-cell="1:0"]');
  await expect(a1).toHaveText("5");
  await a1.click();
  let release!: () => void;
  const delayed = new Promise<void>(done => { release = done; });
  const copy = (url: URL) => url.pathname === root(dest) + "/projection/spreadsheet"
    && url.searchParams.get("endRow") === "1" && url.searchParams.get("endColumn") === "1";
  await page.route(copy, async route => { await delayed; await route.continue(); });
  // Keep the system clipboard isolated and verify that stale text is never used.
  await page.evaluate(() => {
    let text = "旧剪贴板";
    Object.defineProperty(navigator, "clipboard", { configurable: true, value: {
      writeText: async (s: string) => { text = s; }, readText: async () => text,
    } });
  });
  try {
    const started = page.waitForRequest(req => copy(new URL(req.url())), { timeout: 8000 });
    await page.keyboard.press("ControlOrMeta+c");
    await started;
    await a2.click();
    await page.keyboard.press("ControlOrMeta+v");
  } finally { release(); }
  await expect(a2).toHaveText("8");
  await expect(page.locator(".ss__formula-input")).toHaveValue("=B2+1");
});

test("整行反选、跨页扩选、倒序校验和源表新增列后的展开", async ({ page, request }, info) => {
  const { source, input, open, dialog } = await picker(page, request);
  const apply = dialog.getByRole("button", { name: "填入公式" });
  for (const invalid of ["0:1", "2:1", "1:10001", "1048577:1048577"]) {
    await input.fill(invalid);
    await expect(apply).toBeDisabled();
  }
  await input.fill("$2:$3");
  await expect(dialog.getByRole("status")).toContainText("整行引用 2 行");
  const popup = await open();
  const row = (n: number) => popup.getByRole("rowheader", { name: String(n), exact: true });
  await expect(popup.locator("output")).toHaveText("2:3");
  await expect(popup.getByLabel("I2", { exact: true })).toHaveAttribute("aria-selected", "true");
  await popup.getByText("下一页", { exact: true }).click();
  await row(22).click({ modifiers: ["Shift"] });
  await expect(popup.locator("output")).toHaveText("2:22");
  await popup.getByText("上一页", { exact: true }).click();
  await popup.getByText("上一页", { exact: true }).click();
  await row(2).dragTo(row(1));
  await expect(popup.locator("output")).toHaveText("1:2");
  await popup.screenshot({ path: info.outputPath("whole-rows.png") });
  await popup.getByText("使用选区").click();
  await expect(input).toHaveValue("1:2");
  await apply.click();
  const field = page.getByRole("textbox", { name: "公式栏", exact: true });
  await expect(field).toHaveValue(/!1:2"\)$/);
  await field.press("Enter");
  await expect(page.locator('[data-cell="0:0"]')).toHaveText("华东");
  await expect(page.locator('[data-cell="1:1"]')).toHaveText("42");
  await save(request, source, 2, [value(1, 4, 138), value(2, 5, "额外行")]);
  await expect(page.locator('[data-cell="1:4"]')).toHaveText("138", { timeout: 15000 });
  await expect(page.locator('[data-cell="2:5"]')).toHaveText("");
});

const nameDef = (local: boolean, start: number, end: number) => ({
  name: "预算", scopeSheetId: local ? "scope" : null, sheetId,
  range: { startRow: 0, startColumn: start, endRow: 1, endColumn: end },
});
const define = (after: ReturnType<typeof nameDef> | null, before: ReturnType<typeof nameDef> | null = null) =>
  ({ type: "editNamedRange", before, after });

async function pickName(page: Page, request: APIRequestContext, peer = false) {
  const source = await create(request, "区域来源");
  const dest = await create(request, "预算汇总");
  const local = nameDef(true, 0, 1);
  await save(request, source, 1, [
    { type: "createSheet", id: "scope", name: "O'Brien 华东" },
    value(0, 0, 7381), value(1, 1, 5142), value(0, 2, 1629), value(1, 2, 1402),
    define(nameDef(false, 2, 2)), define(local),
  ]);
  if (peer) {
    for (const [id, role] of [[source, "viewer"], [dest, "editor"]]) {
      expect((await request.put(root(id) + "/collaborators/range-window-viewer", { data: { role } })).ok()).toBeTruthy();
    }
  }
  await page.goto("/?doc=" + dest);
  await page.locator('[data-cell="0:0"]').click();
  await page.keyboard.type("=IMPORTRANGE(");
  await page.getByRole("button", { name: "选择源表格" }).click();
  const dialog = page.getByRole("dialog", { name: "跨文件引用" });
  await dialog.getByLabel("源表格", { exact: true }).selectOption(source);
  const names = dialog.getByLabel("源表命名区域");
  await names.selectOption({ label: "预算（工作簿） · Sheet 1!C1:C2" });
  await expect(dialog.getByLabel("引用区域")).toHaveValue("C1:C2");
  await names.selectOption({ label: "预算（O'Brien 华东） · Sheet 1!A1:B2" });
  return { source, dest, local, names, dialog, apply: dialog.getByRole("button", { name: "填入公式" }) };
}

test("跨文件局部名称与全局同名，修改定义先复核，展开后迁移或删除不回退到全局", async ({ page, request }, info) => {
  test.setTimeout(65000);
  const { source, dest, local, names, dialog, apply } = await pickName(page, request);
  await expect(dialog.getByLabel("引用区域")).toHaveValue("A1:B2");
  await dialog.screenshot({ path: info.outputPath("import-name.png") });
  const moved = nameDef(true, 0, 0);
  await save(request, source, 2, [define(moved, local)]);
  await apply.click();
  await expect(dialog.getByRole("alert")).toContainText("命名区域已变更");
  await expect(apply).toBeDisabled();
  await names.selectOption({ label: "预算（O'Brien 华东） · Sheet 1!A1:A2" });
  await apply.click();
  const bar = page.getByRole("textbox", { name: "公式栏", exact: true });
  await expect(bar).toHaveValue(`=IMPORTRANGE("${source}", "'O''Brien 华东'!预算")`);
  await bar.press("Enter");
  const a1 = page.locator('[data-cell="0:0"]');
  const b2 = page.locator('[data-cell="1:1"]');
  await expect(a1).toHaveText("7381");
  await expect(b2).toHaveText("");
  await save(request, source, 3, [define(local, moved)]);
  await expect(b2).toHaveText("5142", { timeout: 15000 });
  await page.reload();
  await expect(b2).toHaveText("5142");
  await save(request, source, 4, [define(null, local)]);
  await expect(a1).toHaveText("#REF!", { timeout: 15000 });
  await expect(b2).toHaveText("");
  const snapshot = await (await request.get(root(dest) + "/snapshot")).json();
  expect(snapshot.artifact.revision).toBe(2);
  expect(snapshot.artifact.payload.data.sheets[0].cells).toHaveLength(1);
  expect(snapshot.artifact.payload.data.sheets[0].cells[0].value ?? null).toBeNull();
});

test("源表访问收紧时立即移除待选的命名区域与旧地址", async ({ request, browser }) => {
  test.skip(!process.env.SHEET_TEST_KEY, "需要测试成员");
  const page = await browser.newPage(sheetSession("range-window-viewer"));
  try {
    const { source, names, apply, dialog } = await pickName(page, request, true);
    await expect(names).toBeVisible();
    const security = await (await request.get(root(source) + "/security")).json();
    expect((await request.put(root(source) + "/security", { data: { ...security, allowCopy: false } })).ok()).toBeTruthy();
    await expect(names).toHaveCount(0, { timeout: 10000 });
    await expect(dialog.getByLabel("引用区域")).toHaveValue("");
    await expect(apply).toBeDisabled();
    await expect(dialog.getByRole("alert")).toContainText("源表访问状态已变化");
  } finally { await page.close(); }
});
