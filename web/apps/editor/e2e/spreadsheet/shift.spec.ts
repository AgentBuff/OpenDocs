import { sheetHeaders, sheetSession } from "../support/sheetIdentity.js";
import { readFile, writeFile } from "node:fs/promises";
import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";

const base = "http://127.0.0.1:8788/api/artifacts";
const sheetId = "sheet-1";
const range = { startRow: 1, endRow: 2, startColumn: 1, endColumn: 2 };
const href = "https://example.org/b2";
const grid = (page: Page, row: number, col: number) => page.locator(`[data-cell="${row}:${col}"]`);
const checked = (area: string, label: string) => checkedControl("表格", area, label);
const routes = ["开始", "插入", "右键"] as const;
let id: string;
async function snapshot(request: APIRequestContext) {
  return (await (await request.get(base + "/" + id + "/snapshot")).json()).artifact;
}
async function transaction(
  request: APIRequestContext,
  revision: number,
  patches: Record<string, unknown>[],
  user?: string
) {
  const transactionId = crypto.randomUUID();
  return request.post(base + "/" + id + "/transactions", {
    headers: {
      "if-match": '"' + revision + '"',
      "x-transaction-id": transactionId,
      ...(user ? sheetHeaders(user) : {}),
    },
    data: {
      protocolVersion: 1,
      baseRevision: revision,
      transactionId,
      artifactId: id,
      origin: "local",
      actorId: "shift",
      intentId: crypto.randomUUID(),
      commands: patches.map((payload) => ({
        typeId: "spreadsheet." + payload.type,
        commandId: crypto.randomUUID(),
        payload: { sheetId, ...payload },
      })),
    },
  });
}
test.beforeEach(async ({ request }) => {
  id = (await (await request.post(base, { data: { kind: "spreadsheet", title: "单元格移动验证" } })).json()).id;
  const cells: Record<string, unknown>[] = [];
  for (let row = 0; row < 5; row++)
    for (let column = 0; column < 5; column++) {
      cells.push({
        type: "setCell",
        row,
        column,
        value: row * 10 + column,
        attrs: row === 1 && column === 1 ? { hyperlink: href } : {},
      });
    }
  cells.push({ type: "setCell", row: 0, column: 5, formula: "=B2*2" });
  const res = await transaction(request, 1, cells);
  expect(res.ok(), await res.text()).toBeTruthy();
});
test.afterEach(async ({ request }) => {
  await request.delete(base + "/" + id);
});

async function toolbar(page: Page, tab: "开始" | "插入", label: string) {
  await page.getByRole("tab", { name: tab, exact: true }).click();
  const trigger = tab === "开始" ? "插入" : "行列";
  await page
    .getByRole("toolbar", { name: tab, exact: true })
    .getByRole("button", { name: trigger, exact: true })
    .click();
  await page.getByRole("menuitem", { name: label, exact: true }).click();
  return () => {
    checked(tab, trigger);
    checked(tab + " · " + trigger, label);
  };
}

for (const route of routes)
  test(route + "入口在 B2:C3 执行四向移动，保留外围数据并逐次撤销", async ({ page, request }) => {
    const original = (await snapshot(request)).payload;
    await page.goto("/?doc=" + id);
    await expect(grid(page, 0, 5)).toHaveText("22");
    let revision = 2;
    for (const [direction, label] of [
      ["right", "现有单元格右移"],
      ["down", "现有单元格下移"],
      ["left", "右侧单元格左移"],
      ["up", "下方单元格上移"],
    ] as const) {
      const insert = direction === "right" || direction === "down";
      const title = insert ? "插入单元格" : "删除单元格";
      await grid(page, 1, 1).click();
      await grid(page, 2, 2).click({ modifiers: ["Shift"] });
      let record: () => void;
      if (route === "右键") {
        await grid(page, 2, 1).click({ button: "right" });
        const menu = page.getByRole("menu", { name: "单元格菜单" });
        await menu.getByRole("menuitem", { name: title, exact: true }).click();
        await menu
          .getByRole("menu", { name: title, exact: true })
          .getByRole("menuitem", { name: label, exact: true })
          .click();
        record = () => {
          checked("单元格右键菜单", title);
          checked("右键" + title, label);
        };
      } else record = await toolbar(page, route, title + "，" + label);
      const target = direction === "right" ? [1, 3] : [3, 1];
      await expect(grid(page, 1, 1)).toHaveText(insert ? "" : direction === "up" ? "31" : "13");
      await expect(grid(page, 0, 5)).toHaveText(insert ? "22" : "#REF!");
      if (insert) await expect(grid(page, target[0], target[1]).getByRole("link")).toHaveAttribute("href", href);
      const rev = ++revision;
      await expect.poll(async () => (await snapshot(request)).revision).toBe(rev);
      const actual = (await snapshot(request)).payload.data.sheets[0].cells;
      const expected = [];
      for (const source of original.data.sheets[0].cells) {
        const c = { ...source };
        if (c.formula) c.formula = insert ? (direction === "right" ? "=D2*2" : "=B4*2") : "=#REF!*2";
        else if (direction === "right" || direction === "left") {
          if (c.row >= 1 && c.row <= 2 && c.column >= 1) {
            if (!insert && c.column <= 2) continue;
            c.column += insert ? 2 : -2;
          }
        } else if (c.column >= 1 && c.column <= 2 && c.row >= 1) {
          if (!insert && c.row <= 2) continue;
          c.row += insert ? 2 : -2;
        }
        expected.push(c);
      }
      expect(actual).toEqual(expected.sort((a, b) => a.row - b.row || a.column - b.column));
      record();
      await page.getByTitle("撤销", { exact: true }).click();
      const undo = ++revision;
      await expect.poll(async () => (await snapshot(request)).revision).toBe(undo);
      expect((await snapshot(request)).payload).toEqual(original);
      await expect(grid(page, 1, 1)).toHaveText("11");
      await expect(grid(page, 0, 5)).toHaveText("22");
    }
    await page.getByTitle("重做", { exact: true }).click();
    await expect(grid(page, 1, 1)).toHaveText("31");
    await page.reload();
    await expect(grid(page, 1, 1)).toHaveText("31");
    await expect(grid(page, 0, 5)).toHaveText("#REF!");
  });

for (const tab of ["开始", "插入"] as const)
  test(tab + "栏的整行整列命令与局部移动互相独立", async ({ page, request }) => {
    await page.goto("/?doc=" + id);
    const initial = (await snapshot(request)).payload;
    let revision = 2;
    for (const [label, row, column, val] of [
      ["在上方插入行", 2, 4, "14"],
      ["在下方插入行", 3, 4, "24"],
      ["在左侧插入列", 4, 2, "41"],
      ["在右侧插入列", 4, 3, "42"],
      ["删除所选行", 1, 4, "24"],
      ["删除所选列", 4, 1, "42"],
    ] as const) {
      await grid(page, 1, 1).click();
      const record = await toolbar(page, tab, label);
      await expect(grid(page, row, column)).toHaveText(val);
      revision++;
      await expect.poll(async () => (await snapshot(request)).revision).toBe(revision);
      record();
      await page.getByTitle("撤销", { exact: true }).click();
      revision++;
      await expect.poll(async () => (await snapshot(request)).revision).toBe(revision);
      expect((await snapshot(request)).payload).toEqual(initial);
    }
  });

test("选区外的合并格与受保护数据不会被局部移动拆开或覆盖", async ({ page, request, browser }) => {
  const merge = { startRow: 1, endRow: 3, startColumn: 3, endColumn: 4 };
  expect((await transaction(request, 2, [{ type: "mergeCells", range: merge }])).ok()).toBeTruthy();
  const original = await snapshot(request);
  const shift = { type: "shiftCells", range, direction: "right" };
  const denied = await transaction(request, 3, [{ type: "clearCell", row: 0, column: 0 }, shift]);
  expect(denied.status()).toBe(400);
  expect(await denied.text()).toContain("合并单元格");
  expect(await snapshot(request)).toEqual(original);
  await page.goto("/?doc=" + id);
  await grid(page, 1, 1).click();
  await grid(page, 2, 2).click({ modifiers: ["Shift"] });
  await toolbar(page, "插入", "插入单元格，现有单元格右移");
  await expect(page.getByText(/移动会拆分合并单元格/).first()).toBeVisible();
  await expect(grid(page, 1, 1)).toHaveText("11");
  expect(await snapshot(request)).toEqual(original);
  if (process.env.SHEET_TEST_KEY) {
    await grid(page, 1, 1).click({ button: "right" });
    for (const label of ["插入单元格", "删除单元格"]) {
      const trigger = page.getByRole("menuitem", { name: label, exact: true });
      await trigger.click();
      await expect(page.getByRole("menu", { name: label, exact: true })).toBeVisible();
      checked("单元格右键菜单", label);
    }
    await page.keyboard.press("Escape");
    const user = "shift-editor";
    const path = base + "/" + id;
    expect((await request.put(path + "/collaborators/" + user, { data: { role: "editor" } })).ok()).toBeTruthy();
    const rule = {
      sheetId,
      range: { startRow: 4, endRow: 4, startColumn: 1, endColumn: 1 },
      defaultAccess: "view",
      members: {},
    };
    expect(
      (
        await request.put(path + "/spreadsheet-protections", {
          data: { expectedRevision: 3, expectedVersion: 0, rules: [rule] },
        })
      ).ok()
    ).toBeTruthy();
    expect((await transaction(request, 3, [{ ...shift, direction: "down" }], user)).status()).toBe(403);
    const peer = await browser.newPage(sheetSession(user));
    try {
      await peer.goto(page.url() + "&shared=1");
      await grid(peer, 1, 1).click({ button: "right" });
      for (const label of ["插入单元格", "删除单元格"]) {
        const trigger = peer.getByRole("menuitem", { name: label, exact: true });
        await expect(trigger).toBeDisabled();
        await trigger.evaluate((button: HTMLButtonElement) => button.click());
        await expect(peer.getByRole("menu", { name: label, exact: true })).toHaveCount(0);
        checkedGuard("表格", "单元格右键菜单", label);
      }
      expect(await snapshot(request)).toEqual(original);
    } finally {
      await peer.close();
    }
  }
});

test("跨表引用、IFERROR 与导出跟随插入和删除，撤销恢复工作簿", async ({ page, request }) => {
  const name = (await snapshot(request)).payload.data.sheets[0].name;
  const ref = "'" + name + "'!$B$2";
  const setup = await transaction(request, 2, [
    { type: "createSheet", id: "report", name: "统计" },
    { type: "setCell", sheetId: "report", row: 0, column: 0, formula: "=" + ref },
    { type: "setCell", sheetId: "report", row: 0, column: 1, formula: '=IFERROR(A1,"已删除")' },
  ]);
  expect(setup.ok(), await setup.text()).toBeTruthy();
  const initial = await snapshot(request);
  await page.goto("/?doc=" + id);
  await grid(page, 1, 1).click();
  const inserted = await toolbar(page, "插入", "插入单元格，现有单元格下移");
  await expect(grid(page, 2, 1)).toHaveText("11");
  await expect.poll(async () => (await snapshot(request)).revision).toBe(4);
  expect((await snapshot(request)).payload.data.sheets[1].cells[0].formula).toBe("='" + name + "'!$B$3");
  await grid(page, 2, 1).click();
  inserted();
  const deleted = await toolbar(page, "开始", "删除单元格，下方单元格上移");
  await expect(grid(page, 2, 1)).toHaveText("21");
  await expect.poll(async () => (await snapshot(request)).revision).toBe(5);
  const tsv = await request.get(base + "/" + id + "/export/tsv?sheetId=report");
  expect(tsv.ok()).toBeTruthy();
  expect(await tsv.text()).toContain("#REF!\t已删除");
  deleted();
  await page.locator(".ss__sheet-tab").last().click();
  await expect(grid(page, 0, 0)).toHaveText("#REF!");
  await expect(grid(page, 0, 1)).toHaveText("已删除");
  for (const rev of [6, 7]) {
    await page.getByTitle("撤销", { exact: true }).click();
    await expect.poll(async () => (await snapshot(request)).revision).toBe(rev);
  }
  expect((await snapshot(request)).payload).toEqual(initial.payload);
  await expect(grid(page, 0, 1)).toHaveText("11");
});

test("保存中断后重载只移动一次，仍可滚到原网格边缘之外", async ({ page, request }) => {
  const seed = await transaction(request, 2, [{ type: "setCell", row: 1199, column: 1, value: "末行" }]);
  expect(seed.ok(), await seed.text()).toBeTruthy();
  await page.goto("/?doc=" + id);
  await grid(page, 1, 1).click();
  let unavailable = true;
  const transactions = new Set<string>();
  await page.route("**/transactions", async (route) => {
    transactions.add(route.request().headers()["x-transaction-id"]);
    if (unavailable) await route.fulfill({ status: 503, json: { message: "暂时无法保存" } });
    else await route.continue();
  });
  await page.keyboard.press("Shift+F10");
  const item = page.getByRole("menuitem", { name: "插入单元格", exact: true });
  for (let step = 0; step < 15 && !await item.evaluate(el => el === document.activeElement); step++) {
    await page.keyboard.press("ArrowDown");
  }
  await expect(item).toBeFocused();
  await page.keyboard.press("Enter");
  await page.keyboard.press("ArrowDown");
  await page.keyboard.press("ArrowDown");
  await expect(page.getByRole("menuitem", { name: "现有单元格下移" })).toBeFocused();
  await page.keyboard.press("Enter");
  await expect(grid(page, 2, 1)).toHaveText("11");
  await expect(page.locator(".ss-grid__viewport")).toBeFocused();
  await expect(page.locator("[aria-label=离线同步]")).toContainText("已保存在本机");
  expect((await snapshot(request)).revision).toBe(3);
  unavailable = false;
  page.on("dialog", (d) => void d.accept());
  await page.reload();
  await expect.poll(async () => (await snapshot(request)).revision).toBe(4);
  expect([...transactions]).toEqual([expect.any(String)]);
  await expect(grid(page, 1, 1)).toHaveText("");
  await expect(grid(page, 2, 1)).toHaveText("11");
  await page.locator(".ss-grid__viewport").evaluate((el) => el.scrollTo(0, el.scrollHeight));
  await expect(grid(page, 1200, 1)).toHaveText("末行");
  checked("单元格右键菜单", "插入单元格");
  checked("右键插入单元格", "现有单元格下移");
  await expect(grid(page, 1199, 1)).toHaveText("");
});

test("右键菜单随窗口缩小保持可操作，键盘可进出插入和删除子菜单", async ({ page, request },info) => {
  await page.goto("/?doc=" + id);
  await grid(page, 1, 1).click({ button: "right" });
  const menu = page.getByRole("menu", { name: "单元格菜单" });
  const last = menu.getByRole("menuitem", { name: "降序排序" });
  await expect(last).toBeInViewport({ ratio: 1 });
  for (const height of [900,800,768,720]) {
    await page.setViewportSize({width:1280, height});
    await expect(menu.getByRole("menuitem",{name:"插入",exact:true})).toBeInViewport({ratio:1});
    await expect(last).toBeInViewport({ratio:1});
  }
  await page.screenshot({path:info.outputPath("cell-menu-720.png")});
  await page.setViewportSize({ width: 900, height: 540 });
  for (const [label, option] of [
    ["插入单元格", "现有单元格右移"],
    ["删除单元格", "右侧单元格左移"],
  ]) {
    const trigger = menu.getByRole("menuitem", { name: label, exact: true });
    await trigger.focus();
    await page.keyboard.press("ArrowRight");
    await expect(menu.getByRole("menuitem", { name: option })).toBeFocused();
    await page.keyboard.press("End");
    const nested = menu.getByRole("menu", { name: label, exact: true });
    await expect(nested.getByRole("menuitem").last()).toBeFocused();
    await page.keyboard.press("ArrowDown");
    await expect(nested.getByRole("menuitem").first()).toBeFocused();
    await page.keyboard.press("ArrowUp");
    await expect(nested.getByRole("menuitem").last()).toBeFocused();
    await page.keyboard.press("Home");
    await expect(nested.getByRole("menuitem").first()).toBeFocused();
    await page.keyboard.press("ArrowLeft");
    await expect(trigger).toBeFocused();
    checked("单元格右键菜单", label);
    await expect(menu.getByRole("menu", { name: label, exact: true })).toHaveCount(0);
  }
  await page.keyboard.press("Tab");
  await expect(menu).toHaveCount(0);
  await expect(page.locator(".ss-grid__viewport")).toBeFocused();
  expect((await snapshot(request)).revision).toBe(2);
  await page.keyboard.press("Shift+F10");
  await page.keyboard.press("End");
  await expect(last).toBeFocused();
  await expect(last).toBeInViewport({ ratio: 1 });
  await last.click();
  await expect(menu).toBeHidden();
});

test("月度销量样表从右键插入空白格，操作前后按文件菜单导出并严格导入 XLSX", async ({ page, request }) => {
  const data = [
    ["门店", "一月", "二月", "三月", "四月", "五月", "六月"],
    ["南山店", 126, 142, 155, 168],
    ["福田店", 88, 103, 127, 149],
    ["宝安店", 93, 107, 126, 122, 146, 177],
    ["龙华店", 52, 64, 70, 85, 104, 117],
    [], ["两店合计", "=SUM(B2:E3)"], ["首笔销量", "=B2"],
  ];
  const seed = await transaction(request, 2, data.flatMap((values, row) =>
    values.map((value, column) => ({ type: "setCell", row, column, attrs: {},
      ...(String(value).startsWith("=") ? { formula: value } : { value }) }))));
  expect(seed.ok(), await seed.text()).toBeTruthy();
  await page.goto("/?doc=" + id);
  const initial = (await snapshot(request)).payload;
  for (const shifted of [false, true]) {
    if (shifted) {
      await grid(page, 1, 1).click();
      await grid(page, 2, 2).click({ modifiers: ["Shift"] });
      await page.keyboard.press("Shift+F10");
      const menu = page.getByRole("menu", { name: "单元格菜单" });
      await menu.getByRole("menuitem", { name: "插入单元格", exact: true }).click();
      await menu.getByRole("menuitem", { name: "现有单元格右移", exact: true }).click();
      await expect.poll(async () => (await snapshot(request)).revision).toBe(4);
      await expect(grid(page, 1, 1)).toHaveText("");
    }
    await expect(grid(page, 6, 1)).toHaveText("1058");
    await expect(grid(page, 7, 1)).toHaveText("126");
    await page.getByRole("button", { name: "文件", exact: true }).click();
    const [download] = await Promise.all([
      page.waitForEvent("download"),
      page.getByRole("menuitem", { name: "导出 Excel (.xlsx)", exact: true }).click(),
    ]);
    const buffer = await readFile(await download.path());
    const name = shifted ? "shift-after.xlsx" : "shift-before.xlsx";
    if (process.env.OO_MEDIA_SAMPLE_DIR) await writeFile(process.env.OO_MEDIA_SAMPLE_DIR + "/" + name, buffer);
    const res = await request.post(base + "/import", { multipart: { mode: "strict",
      file: { name, mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer } } });
    expect(res.ok(), await res.text()).toBeTruthy();
    const imported = await res.json();
    try {
      expect(imported.warnings).toEqual([]);
      const sheet = (await (await request.get(base + "/" + imported.id + "/snapshot")).json()).artifact.payload.data.sheets[0];
      const at = (row: number, column: number) => sheet.cells.find((c: { row: number; column: number }) => c.row === row && c.column === column);
      for (const [row, values] of data.slice(0, 5).entries()) {
        const offset = shifted && (row === 1 || row === 2) ? 2 : 0;
        expect(at(row, 0).value).toBe(values[0]);
        for (let col = 1; col < 7; col++) expect(at(row, col)?.value ?? null).toBe(col <= offset ? null : values[col - offset] ?? null);
      }
      expect(at(6, 1).formula).toBe(shifted ? "=SUM(D2:G3)" : "=SUM(B2:E3)");
      expect(at(7, 1).formula).toBe(shifted ? "=D2" : "=B2");
    } finally { await request.delete(base + "/" + imported.id); }
  }
  checked("文件菜单", "导出 Excel (.xlsx)");
  checked("单元格右键菜单", "插入单元格");
  checked("右键插入单元格", "现有单元格右移");
  await page.getByTitle("撤销", { exact: true }).click();
  await expect.poll(async () => (await snapshot(request)).revision).toBe(5);
  expect((await snapshot(request)).payload).toEqual(initial);
});

test("不连续选区清除、填充、下方上移分别只产生一次提交且可撤销", async ({page,request}) => {
  await page.goto("/?doc=" + id);
  const original = (await snapshot(request)).payload;
  const select = async () => {
    await grid(page,0,2).click();
    await grid(page,0,3).click({ modifiers:["Shift"] });
    await grid(page,2,2).click({modifiers:["ControlOrMeta"]});
    await grid(page,2,3).click({modifiers:["Shift"]});
    for (const r of [0,2]) for (const c of [2,3]) await expect(grid(page,r,c)).toHaveClass(/is-selected/);
    await expect(grid(page,1,2)).not.toHaveClass(/is-selected/);
  };
  let revision = 2;
  for (const op of ["清除","填充","上移"]) {
    await select();
    if (op === "填充") await page.getByRole("button",{name:"用首个区域填充"}).click();
    else if (op === "清除") await page.keyboard.press("Delete");
    else await toolbar(page,"开始","删除单元格，下方单元格上移");
    const next = ++revision;
    await expect.poll(async () => (await snapshot(request)).revision).toBe(next);
    await expect(grid(page,0,2)).toHaveText(op === "清除" ? "" : op === "填充" ? "2" : "12");
    await expect(grid(page,2,3)).toHaveText(op === "清除" ? "" : op === "填充" ? "3" : "43");
    await expect(grid(page,1,1)).toHaveText("11");
    await page.getByTitle("撤销",{exact:true}).click();
    const undo = ++revision;
    await expect.poll(async () => (await snapshot(request)).revision).toBe(undo);
    expect((await snapshot(request)).payload).toEqual(original);
  }
  await select();
  await page.keyboard.press("Escape");
  await expect(grid(page,0,2)).not.toHaveClass(/is-selected/);
  expect((await snapshot(request)).revision).toBe(revision);
});

test("不连续选区按行列顺序复制、配对粘贴，剪切及撤销整批生效", async ({page,request,context,baseURL}) => {
  await context.grantPermissions(["clipboard-read","clipboard-write"],{origin:baseURL});
  await page.goto("/?doc=" + id);
  const original = (await snapshot(request)).payload;
  const select = async (r:number, c:number) => {
    await grid(page,r,c+2).click();
    await grid(page,r,c).click({modifiers:["ControlOrMeta"]});
    await expect(grid(page,r,c+1)).not.toHaveClass(/is-selected/);
  };
  const revision = (value:number) => expect.poll(async () => (await snapshot(request)).revision).toBe(value);
  await select(0,1);
  await page.keyboard.press("ControlOrMeta+c");
  await expect.poll(() => page.evaluate(() => navigator.clipboard.readText())).toBe("1\t3");
  await select(3,0);
  await page.keyboard.press("ControlOrMeta+v");
  await revision(3);
  await expect(grid(page,3,0)).toHaveText("1");
  await expect(grid(page,3,1)).toHaveText("31");
  await expect(grid(page,3,2)).toHaveText("3");
  await page.getByTitle("撤销",{exact:true}).click();
  await revision(4);
  expect((await snapshot(request)).payload).toEqual(original);
  await select(1,1);
  await page.keyboard.press("ControlOrMeta+x");
  await revision(5);
  await expect(grid(page,1,1)).toHaveText("");
  await expect(grid(page,1,2)).toHaveText("12");
  await expect(grid(page,1,3)).toHaveText("");
  await grid(page,4,0).click();
  await page.keyboard.press("ControlOrMeta+v");
  await revision(6);
  await expect(grid(page,4,0)).toHaveText("11");
  await expect(grid(page,4,1)).toHaveText("13");
  for (const n of [7,8]) {
    await page.getByTitle("撤销",{exact:true}).click();
    await revision(n);
  }
  expect((await snapshot(request)).payload).toEqual(original);
});
