import { checkedControl } from "../support/toolbarChecks.js";
import { expect, test, type Page, type APIRequestContext } from "@playwright/test";

import { deleteFixture } from "../support/fixtures.js";

/**
 * Excel 核心交互回归：
 * ① 单击选中后直接打字 → 覆盖式进入编辑 → Enter 提交 → 服务端持久化；
 * ② 单元格右键菜单可见且"清除内容"生效。
 */

test.describe("Spreadsheet cell input and context menu", () => {
  let artifactId: string;

  test.beforeEach(async ({ request }) => {
    const response = await request.post("http://127.0.0.1:8788/api/artifacts", {
      data: { kind: "spreadsheet", title: "E2E 输入与右键" },
    });
    expect(response.ok()).toBeTruthy();
    artifactId = (await response.json() as { id: string }).id;
  });

  test.afterEach(async ({ request }) => {
    await deleteFixture(request, { artifactId, revision: 1 });
  });

  test("typing directly on a selected cell edits and persists", async ({ page }) => {
    await page.goto(`/?doc=${artifactId}`);
    const a1 = page.locator("[data-cell='0:0']");
    await expect(a1).toBeVisible();

    // 直接打字：不双击，Excel 覆盖式编辑。首字符触发进入编辑（值为 h），
    // 后续字符由编辑框自身接收（React 状态传播快于连续 keydown），
    // 最终编辑框承载完整文本——与 Excel 行为一致。
    await a1.click();
    await page.keyboard.type("hello!");
    const editor = page.locator("input.ss-grid__editor");
    await expect(editor).toBeVisible();
    await expect(editor).toHaveValue("hello!");
    await page.keyboard.press("Enter");
    await expect(page.locator(".ss__error")).toHaveCount(0);

    // 持久化验证：等服务端快照写盘后 A1 显示完整文本。
    await expect(a1).toHaveText("hello!", { timeout: 10_000 });
  });

  test("IME composition does not trigger type-to-edit", async ({ page }) => {
    await page.goto(`/?doc=${artifactId}`);
    const a1 = page.locator("[data-cell='0:0']");
    await expect(a1).toBeVisible();

    await a1.click();
    // 模拟中文输入法 composition keydown：isComposing=true，key="Process"。
    // 这类事件必须被忽略——不进入编辑、不吞字符。
    await page.locator(".ss-grid__viewport").dispatchEvent("keydown", {
      key: "Process",
      code: "KeyA",
      isComposing: true,
      bubbles: true,
      cancelable: true,
    });
    await page.waitForTimeout(300);
    await expect(page.locator("input.ss-grid__editor")).toHaveCount(0);

    // 非 composition 的普通字符仍然进入编辑（对照）。
    await page.keyboard.type("x");
    await expect(page.locator("input.ss-grid__editor")).toBeVisible();
    await page.keyboard.press("Escape");
  });

  test("cell context menu clears contents", async ({ page }) => {
    await page.goto(`/?doc=${artifactId}`);
    const a1 = page.locator("[data-cell='0:0']");
    await expect(a1).toBeVisible();

    // 先写入一个值。
    await a1.dblclick();
    const editor = page.locator("input.ss-grid__editor");
    await editor.fill("temp");
    await editor.press("Enter");
    await expect(a1).toHaveText("temp", { timeout: 10_000 });

    // 右键 → 清除内容。
    await a1.click({ button: "right" });
    const menu = page.locator(".ss__ctxmenu");
    await expect(menu).toBeVisible();
    await menu.getByRole("menuitem", { name: "清除内容" }).click();
    await expect(menu).toHaveCount(0);
    await expect(a1).toHaveText("", { timeout: 10_000 });
    checkedControl("表格", "单元格右键菜单", "清除内容");
  });
  const cell = (page: Page, pos: string) => page.locator(`[data-cell="${pos}"]`);
  const checked = (label: string) => checkedControl("表格", "单元格右键菜单", label);
  async function menu(page: Page, pos: string, name: string) {
    await cell(page, pos).click({ button: "right" });
    const menu = page.getByRole("menu", { name: "单元格菜单" });
    await menu.getByRole("menuitem", { name, exact: true }).click();
    await expect(menu).toBeHidden();
  }
  async function seed(request: APIRequestContext, page: Page) {
    const transactionId = crypto.randomUUID();
    const entries = [[0, 0, 3], [0, 1, "丙"], [1, 0, 1], [1, 1, "甲"], [2, 0, 2], [2, 1, "乙"],
      [0, 2, null, "=A1*2"], [0, 3, "分组"], [1, 3, "分组"], [2, 3, "保持"]];
    const res = await request.post(`http://127.0.0.1:8788/api/artifacts/${artifactId}/transactions`, {
      headers: { "if-match": '"1"', "x-transaction-id": transactionId },
      data: { transactionId, intentId: crypto.randomUUID(), artifactId, actorId: "menu", baseRevision: 1,
        protocolVersion: 1, origin: "local", commands: entries.map(([row, column, value, formula]) => ({
          commandId: crypto.randomUUID(), typeId: "spreadsheet.setCell",
          payload: { type: "setCell", sheetId: "sheet-1", row, column, value, formula },
        })) },
    });
    expect(res.ok(), await res.text()).toBeTruthy();
    await page.goto(`/?doc=${artifactId}`);
    await expect(cell(page, "0:2")).toHaveText("6");
  }

  test("连续右键排序在第一笔保存期间保留菜单，确认后再允许反向排序",async({page,request})=>{
    await seed(request,page);
    await cell(page,"0:0").click();
    await cell(page,"2:1").click({modifiers:["Shift"]});
    let release!:()=>void;
    const gate=new Promise<void>(resolve=>{release=resolve;});
    await page.route("**/transactions",async route=>{await gate; await route.continue();},{times:1});
    const started=page.waitForRequest(r=>r.url().endsWith("/transactions") && r.method()==="POST");
    const reverse=page.getByRole("menuitem",{name:"降序排序",exact:true});
    try {
      await menu(page,"1:0","升序排序");
      await started;
      await cell(page,"1:0").click({button:"right"});
      await expect(reverse).toBeDisabled({timeout:3000});
    } finally { release(); }
    await expect(reverse).toBeEnabled();
    await reverse.click();
    await expect(cell(page,"0:1")).toHaveText("丙");
    await expect(cell(page,"2:1")).toHaveText("甲");
    await expect.poll(async()=> (await (await request.get("http://127.0.0.1:8788/api/artifacts/"+artifactId+"/snapshot")).json()).artifact.revision).toBe(4);
  });

  test("right click keeps the selected rectangle for sorting, merging, widgets and charts", async ({ page, request }) => {
    await seed(request, page);
    await cell(page, "0:0").click();
    await cell(page, "2:1").click({ modifiers: ["Shift"] });
    for (const [label, first, last] of [["升序排序", "甲", "丙"], ["降序排序", "丙", "甲"]]) {
      await menu(page, "1:0", label);
      await expect(cell(page, "0:1")).toHaveText(first);
      await expect(cell(page, "2:1")).toHaveText(last);
      await expect(cell(page, "2:3")).toHaveText("保持");
      checked(label);
    }
    await cell(page, "0:3").click();
    await cell(page, "2:3").click({ modifiers: ["Shift"] });
    await menu(page, "1:3", "合并相同单元格");
    await expect(cell(page, "0:3")).toHaveCSS("height", "56px");
    await expect(cell(page, "1:3")).toHaveCount(0);
    checked("合并相同单元格");
    await cell(page, "4:0").click();
    await cell(page, "5:0").click({ modifiers: ["Shift"] });
    await menu(page, "5:0", "插入/切换复选框");
    await expect(cell(page, "4:0").getByRole("checkbox")).toBeVisible();
    // The controlled checkbox renders its committed state asynchronously.
    await expect(cell(page, "5:0").getByRole("checkbox")).not.toBeChecked();
    await cell(page, "5:0").getByRole("checkbox").click();
    await expect(cell(page, "5:0").getByRole("checkbox")).toBeChecked();
    await expect.poll(async () => {
      const response = await request.get(`http://127.0.0.1:8788/api/artifacts/${artifactId}/snapshot`);
      const { artifact } = await response.json();
      return artifact.payload.data.sheets[0].cells.find((c: { row: number; column: number }) => c.row === 5 && c.column === 0);
    }).toMatchObject({ value: true, attrs: { widget: "checkbox" } });
    checked("插入/切换复选框");
    // Focus can scroll the checked row to the top. Return to the chart source
    // explicitly since the grid unmounts cells above the viewport.
    await page.locator(".ss-grid__viewport").evaluate(el => el.scrollTo(0, 0));
    await cell(page, "0:0").click();
    await cell(page, "2:1").click({ modifiers: ["Shift"] });
    await menu(page, "2:1", "创建图表");
    await expect(page.getByRole("complementary", { name: "图表面板" })).toBeVisible();
    await page.reload();
    await expect(page.locator(".ss-grid-chart")).toHaveCount(1);
    checked("创建图表");
  });

  test("行插入还在保存时禁止再次插删，保存完成后原菜单可以继续删除", async ({page, request}) => {
    await seed(request, page);
    let resume!: () => void;
    const gate = new Promise<void>(resolve => { resume = resolve; });
    await page.route("**/transactions", async route => { await gate; await route.continue(); }, { times: 1 });
    const started = page.waitForRequest(r => r.url().endsWith("/transactions") && r.method() === "POST");
    const item = (name: string) => page.getByRole("menuitem", { name, exact: true });
    try {
      await menu(page, "0:0", "在上方插入行");
      await started;
      await cell(page, "0:0").click({button:"right"});
      for (const name of ["在上方插入行","在下方插入行","删除行","在左侧插入列","在右侧插入列","删除列"])
        await expect(item(name)).toBeDisabled({timeout:3000});
    } finally { resume(); }
    await expect(item("删除行")).toBeEnabled();
    await expect(cell(page, "1:0")).toHaveText("3");
    await item("删除行").click();
    await expect(cell(page, "0:0")).toHaveText("3");
    await expect.poll(async () => (await (await request.get("http://127.0.0.1:8788/api/artifacts/"+artifactId+"/snapshot")).json()).artifact.revision).toBe(4);
    await page.reload();
    await expect(cell(page,"0:2")).toHaveText("6");
  });

  test("insert and delete rows and columns on both sides of the cell", async ({ page, request }) => {
    await seed(request, page);
    for (const [pos, action, next, value] of [
      ["0:0", "在上方插入行", "1:0", "3"], ["0:0", "删除行", "0:0", "3"],
      ["0:0", "在下方插入行", "2:0", "1"], ["1:0", "删除行", "1:0", "1"],
      ["0:0", "在左侧插入列", "0:1", "3"], ["0:0", "删除列", "0:0", "3"],
      ["0:0", "在右侧插入列", "0:2", "丙"], ["0:1", "删除列", "0:1", "丙"],
    ]) {
      await menu(page, pos, action);
      await expect(cell(page, next)).toHaveText(value);
      checked(action);
    }
    await page.reload();
    await expect(cell(page, "0:2")).toHaveText("6");
  });

  test("copy, values, format, cut, paste and transpose reuse the original data across sheets", async ({ page, context, request }) => {
    await context.grantPermissions(["clipboard-read", "clipboard-write"]);
    await seed(request, page);
    await cell(page, "0:2").click();
    await page.getByTitle("加粗", { exact: true }).click();
    await expect(cell(page, "0:2")).toHaveCSS("font-weight", "700");
    await menu(page, "0:2", "复制");
    await expect.poll(() => page.evaluate(() => navigator.clipboard.readText())).toBe("=A1*2");
    checked("复制");
    await menu(page, "2:3", "仅粘贴格式");
    await expect(cell(page, "2:3")).toHaveCSS("font-weight", "700");
    await expect(cell(page, "2:3")).toHaveText("保持");
    checked("仅粘贴格式");
    await menu(page, "2:3", "清除格式");
    await expect(cell(page, "2:3")).not.toHaveCSS("font-weight", "700");
    await expect(cell(page, "2:3")).toHaveText("保持");
    checked("清除格式");
    await menu(page, "3:2", "仅粘贴数值");
    await expect(cell(page, "3:2")).toHaveText("6");
    await expect(cell(page, "3:2")).not.toHaveCSS("font-weight", "700");
    await expect(page.locator(".ss__formula-input")).toHaveValue("6");
    checked("仅粘贴数值");
    await menu(page, "1:2", "粘贴");
    await expect(cell(page, "1:2")).toHaveText("2");
    await expect(page.locator(".ss__formula-input")).toHaveValue("=A2*2");
    checked("粘贴");
    await cell(page, "0:0").click();
    await cell(page, "0:2").click({ modifiers: ["Shift"] });
    await menu(page, "0:0", "剪切");
    await expect(cell(page, "0:0")).toHaveText("");
    await expect(cell(page, "0:2")).toHaveText("");
    checked("剪切");
    await page.getByTitle("新建工作表").click();
    await expect(page.locator(".ss__sheet-tab")).toHaveCount(2);
    await expect(page.locator(".ss__sheet-tab").last()).toHaveClass(/is-active/);
    await menu(page, "1:1", "转置粘贴");
    for (const [index, value] of ["3", "丙", "6"].entries()) await expect(cell(page, `${index+1}:1`)).toHaveText(value);
    checked("转置粘贴");
    await page.getByTitle("撤销", { exact: true }).click();
    for (const index of [1,2,3]) await expect(cell(page, `${index}:1`)).toHaveText("");
  });

  test("keyboard can insert a cell comment and dismiss the menu without editing", async ({ page }) => {
    await page.goto(`/?doc=${artifactId}`);
    await cell(page, "1:1").click();
    await page.keyboard.press("Shift+F10");
    const insert = page.getByRole("menuitem", { name: "插入", exact: true });
    await expect(insert).toBeFocused();
    await page.keyboard.press("Escape");
    await expect(page.locator(".ss-grid__viewport")).toBeFocused();
    await page.keyboard.press("Shift+F10");
    await expect(insert).toBeFocused();
    await page.keyboard.press("Enter");
    await page.keyboard.press("ArrowDown");
    await expect(page.getByRole("menuitem", { name: "批注", exact: true })).toBeFocused();
    await page.keyboard.press("Enter");
    await expect(page.getByLabel("批注内容")).toBeFocused();
    await expect(page.getByRole("complementary", { name: "表格批注" })).toContainText("B2");
  });
});
