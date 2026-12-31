import { expect, test, type Page } from "@playwright/test";
import { deleteFixture, readArtifactRevision } from "../support/fixtures.js";

const api = "http://127.0.0.1:8788/api/artifacts";
const cell = (page: Page, key: string) => page.locator('[data-cell="' + key + '"]');
let artifactId: string;
test.beforeEach(async ({ page, request }) => {
  const response = await request.post(api, { data: { kind: "spreadsheet", title: "公式选区和手动扩展" } });
  expect(response.ok()).toBeTruthy();
  artifactId = (await response.json()).id;
  await page.goto("/?doc=" + artifactId);
  await cell(page, "0:0").click();
});
test.afterEach(async ({ request }) => {
  await deleteFixture(request, { artifactId, revision: 1 });
});

test("键入等号后点击单格、加号和反向拖选，Enter 仅提交原格，Esc 放弃", async ({ page, request }) => {
  const grid = page.locator(".ss-grid__editor");
  const bar = page.getByRole("textbox", { name: "公式栏" });
  const revision = () => readArtifactRevision(request, artifactId);
  for (const [key, number] of [["0:0", "2"], ["1:0", "3"], ["2:0", "4"]]) {
    await cell(page, key).dblclick();
    await grid.fill(number);
    await grid.press("Enter");
    await expect(cell(page, key)).toHaveText(number);
  }
  await expect.poll(revision).toBe(4);
  await cell(page, "0:2").click();
  await page.keyboard.press("=");
  await expect(grid).toHaveValue("=");
  await cell(page, "0:0").click();
  await expect(grid).toBeFocused();
  await expect(grid).toHaveValue("=A1");
  await page.keyboard.type("+SUM(");
  await cell(page, "2:0").dragTo(cell(page, "1:0"));
  await expect(grid).toHaveValue("=A1+SUM(A2:A3");
  await expect(bar).toHaveValue("=A1+SUM(A2:A3");
  await expect(page.locator(".is-referenced")).toHaveCount(2);
  await page.keyboard.type(")");
  expect(await revision()).toBe(4);
  await grid.press("Enter");
  await expect(cell(page, "0:2")).toHaveText("9");
  await expect.poll(revision).toBe(5);
  await cell(page, "0:2").dblclick();
  await grid.fill("=");
  await cell(page, "1:0").click();
  await cell(page, "2:0").click();
  await expect(grid).toHaveValue("=A3");
  await grid.press("Escape");
  await expect(cell(page, "0:2")).toHaveText("9");
  await page.reload();
  await cell(page, "0:2").click();
  await expect(bar).toHaveValue("=A1+SUM(A2:A3)");
  expect(await revision()).toBe(5);
});

test("公式栏在光标处替换选区，保留后续参数和目标位置", async ({ page }) => {
  const bar = page.getByRole("textbox", { name: "公式栏" });
  await bar.fill("=SUM(B1,10)");
  await bar.evaluate((field: HTMLInputElement) => field.setSelectionRange(5, 7));
  await cell(page, "1:1").dragTo(cell(page, "2:2"));
  await expect(bar).toBeFocused();
  await expect(bar).toHaveValue("=SUM(B2:C3,10)");
  await bar.press("Enter");
  await expect(cell(page, "0:0")).toHaveText("10");
});

test("空表到达边界后手动扩展，刷新及撤销保留准确尺寸", async ({ page, request }) => {
  const viewport = page.locator(".ss-grid__viewport");
  const edge = () => viewport.evaluate(node => node.scrollTo(node.scrollWidth, node.scrollHeight));
  const add = page.getByRole("button", { name: "在底部添加行" });
  const count = page.getByRole("spinbutton", { name: "添加行数" });
  const column = page.getByRole("button", { name: "在右侧添加一列" });
  const revision = () => readArtifactRevision(request, artifactId);
  await edge();
  await expect(cell(page, "999:25")).toBeInViewport();
  await expect(cell(page, "1000:25")).toHaveCount(0);
  await expect(cell(page, "999:26")).toHaveCount(0);
  await expect(count).toHaveValue("10");
  await count.fill("0");
  await expect(add).toBeDisabled();
  await count.fill("7");
  await add.click();
  await expect.poll(revision).toBe(2);
  await edge();
  await expect(cell(page, "1006:25")).toBeInViewport();
  await column.click();
  await expect.poll(revision).toBe(3);
  await page.reload();
  await expect(cell(page, "0:0")).toBeVisible();
  await edge();
  await expect(cell(page, "1006:26")).toBeInViewport();
  await cell(page, "1006:26").click();
  await page.keyboard.press("ControlOrMeta+z");
  await expect.poll(revision).toBe(4);
  await expect(cell(page, "1006:26")).toHaveCount(0);
  await expect(cell(page, "1006:25")).toBeInViewport();
  await edge();
  await count.fill("0");
  await page.getByRole("button", { name: "在底部添加一行" }).click();
  await expect.poll(revision).toBe(5);
  await edge();
  await expect(cell(page, "1007:25")).toBeInViewport();
  await expect(cell(page, "1008:25")).toHaveCount(0);
});

test("滚动到表尾后仍在原格写公式并引用末行", async ({ page }) => {
  await page.keyboard.type("=SUM(");
  const input = page.locator(".ss-grid__editor");
  await expect(input).toHaveValue("=SUM(");
  await page.locator(".ss-grid__viewport").evaluate(node => node.scrollTo(0, node.scrollHeight));
  await expect(cell(page, "999:1")).toBeInViewport();
  await cell(page, "998:1").dragTo(cell(page, "999:1"));
  await expect(input).toBeFocused();
  await expect(input).toHaveValue("=SUM(B999:B1000");
  await page.keyboard.type(")");
  await page.keyboard.press("Enter");
  await page.locator(".ss-grid__viewport").evaluate(node => node.scrollTo(0, 0));
  await expect(cell(page, "0:0")).toHaveText("0");
});

test("在单元格写公式时跨表拖选，引用带单引号的表名并回到原格提交", async ({ page, request }) => {
  const tabs = page.locator(".ss__sheet-tab");
  const bar = page.getByRole("textbox", { name: "公式栏" });
  const input = page.locator(".ss-grid__editor");
  const revision = () => readArtifactRevision(request, artifactId);
  await page.getByTitle("新建工作表").click();
  await expect(tabs.last()).toContainText("Sheet 2");
  await tabs.last().locator("span").dblclick();
  const rename = page.locator(".ss__sheet-rename");
  await rename.fill("O'Brien 分部");
  await rename.press("Enter");
  await expect(tabs.last()).toContainText("O'Brien 分部");
  for (const [key, value] of [["0:1", "8"], ["1:1", "9"]]) {
    await cell(page, key).dblclick();
    await input.fill(value);
    await input.press("Enter");
    await expect(cell(page, key)).toHaveText(value);
  }
  await expect.poll(revision).toBe(5);
  await tabs.first().click();
  await cell(page, "3:2").click();
  await page.keyboard.type("=SUM(");
  await expect(input).toHaveValue("=SUM(");
  await tabs.last().click();
  await expect(bar).toBeFocused();
  await expect(page.locator(".ss__formula-cell")).toHaveText("C4");
  await expect(cell(page, "1:1")).toHaveText("9");
  await cell(page, "1:1").dragTo(cell(page, "0:1"));
  await expect(bar).toHaveValue("=SUM('O''Brien 分部'!B1:B2");
  await bar.press("F4");
  await expect(bar).toHaveValue("=SUM('O''Brien 分部'!$B$1:$B$2");
  await page.keyboard.type(")+");
  await tabs.first().click();
  await cell(page, "0:0").click();
  await expect(bar).toHaveValue("=SUM('O''Brien 分部'!$B$1:$B$2)+A1");
  expect(await revision()).toBe(5);
  await bar.press("Enter");
  await expect(cell(page, "3:2")).toHaveText("17");
  await expect.poll(revision).toBe(6);
  await page.reload();
  await tabs.first().click();
  await cell(page, "3:2").click();
  await expect(bar).toHaveValue("=SUM('O''Brien 分部'!$B$1:$B$2)+A1");
  await expect(cell(page, "3:2")).toHaveText("17");
  await tabs.last().click();
  await expect(cell(page, "0:1")).toHaveText("8");
  await expect(cell(page, "1:1")).toHaveText("9");
});

test("公式栏跨表替换参数保留后缀，取消和确认都返回目标工作表", async ({ page, request }) => {
  const tabs = page.locator(".ss__sheet-tab");
  const bar = page.getByRole("textbox", { name: "公式栏" });
  await page.getByTitle("新建工作表").click();
  await expect(tabs.last()).toContainText("Sheet 2");
  await tabs.first().click();
  await cell(page, "2:2").click();
  for (const key of ["Escape", "Enter"]) {
    await bar.fill("=SUM(A1,42)");
    await bar.evaluate((field: HTMLInputElement) => field.setSelectionRange(5, 7));
    await tabs.last().click();
    await cell(page, "1:1").click();
    await cell(page, "2:2").click({ modifiers: ["Shift"] });
    await expect(bar).toHaveValue("=SUM('Sheet 2'!B2:C3,42)");
    await bar.press(key);
    await expect(tabs.first()).toHaveClass(/is-active/);
    await expect(cell(page, "2:2")).toHaveText(key === "Escape" ? "" : "42");
    await expect.poll(() => readArtifactRevision(request, artifactId)).toBe(key === "Escape" ? 2 : 3);
  }
});

test("格内 F4 循环引用模式并保持输入光标", async ({ page }) => {
  await page.keyboard.press("=");
  await cell(page, "2:1").click();
  const input = page.locator(".ss-grid__editor");
  for (const address of ["$B$3", "B$3", "$B3", "B3"]) {
    await input.press("F4");
    await expect(input).toHaveValue("=" + address);
  }
  await page.keyboard.type("+4");
  await input.press("Enter");
  await expect(cell(page, "0:0")).toHaveText("4");
});

test("拖到表格外沿自动滚动扩选，松开后停止，取消不写入", async ({ page, request }) => {
  const viewport = page.locator(".ss-grid__viewport");
  const input = page.locator(".ss-grid__editor");
  await page.keyboard.type("=SUM(");
  const start = (await cell(page, "1:1").boundingBox())!;
  const bounds = (await viewport.boundingBox())!;
  const x = start.x + start.width / 2;
  const row = async () => Number((await input.inputValue()).match(/B2:B(\d+)$/)?.[1] ?? 0);
  const top = () => viewport.evaluate(node => node.scrollTop);
  await page.mouse.move(x, start.y + start.height / 2);
  await page.mouse.down();
  await page.mouse.move(x, bounds.y + bounds.height + 2, { steps: 5 });
  await expect.poll(row).toBeGreaterThan(Math.ceil(bounds.height / start.height) + 3);
  await page.mouse.up();
  const last = await row(), stopped = await top();
  expect(stopped).toBeGreaterThan(0);
  await page.mouse.move(x, bounds.y);
  await page.evaluate(() => new Promise<void>(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))));
  expect(await row()).toBe(last);
  expect(await top()).toBe(stopped);
  await expect(input).toBeFocused();
  await input.press("Escape");
  await expect(input).toHaveCount(0);
  expect(await readArtifactRevision(request, artifactId)).toBe(1);
});

test("格内点列头、反向拖列和拖行号，整列公式随新值重算并保留绝对引用", async ({ page, request }) => {
  const grid = page.locator(".ss-grid__editor");
  const bar = page.getByRole("textbox", { name: "公式栏" });
  const col = (n: number) => page.locator(".ss-grid__colhead-cell[data-col='" + n + "']");
  const row = (n: number) => page.locator(".ss-grid__rowhead-cell[data-row='" + n + "']");
  async function enter(address: string, value: string) {
    await cell(page, address).dblclick();
    await grid.fill(value);
    await grid.press("Enter");
    await expect(cell(page, address)).toHaveText(value);
  }
  await enter("0:0", "8");
  await enter("1:1", "3");
  await cell(page, "3:3").click();
  await page.keyboard.type("=SUM(");
  await col(0).click();
  await expect(grid).toHaveValue("=SUM(A:A");
  await expect(grid).toBeFocused();
  await col(1).dragTo(col(0));
  await expect(grid).toHaveValue("=SUM(A:B");
  await grid.press("F4");
  await expect(grid).toHaveValue("=SUM($A:$B");
  await page.keyboard.type(")+SUM(");
  await row(1).dragTo(row(0));
  await expect(grid).toHaveValue("=SUM($A:$B)+SUM(1:2");
  await page.keyboard.type(")");
  await expect(page.locator(".ss-grid__reference")).toHaveCount(2);
  await grid.press("Enter");
  await expect(cell(page, "3:3")).toHaveText("22");
  await enter("6:0", "19");
  await expect(cell(page, "3:3")).toHaveText("41");
  await expect.poll(() => readArtifactRevision(request, artifactId)).toBe(5);
  await page.reload();
  await cell(page, "3:3").click();
  await expect(bar).toHaveValue("=SUM($A:$B)+SUM(1:2)");
  await expect(cell(page, "3:3")).toHaveText("41");
  await bar.fill("=SUM(,10)");
  await bar.evaluate((input: HTMLInputElement) => input.setSelectionRange(5, 5));
  await row(1).click();
  await bar.press("F4");
  await expect(bar).toHaveValue("=SUM($2:$2,10)");
  await bar.press("Escape");
  await expect(cell(page, "3:3")).toHaveText("41");
  expect(await readArtifactRevision(request, artifactId)).toBe(5);
  const excel = await request.get(api + "/" + artifactId + "/export/xlsx");
  expect(excel.ok()).toBeTruthy();
  const uploaded = await request.post(api + "/import", { multipart: { mode: "strict", file: {
    name: "整行整列引用.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: await excel.body(),
  } } });
  expect(uploaded.ok(), await uploaded.text()).toBeTruthy();
  const copy = await uploaded.json();
  try {
    expect(copy.warnings).toEqual([]);
    await page.goto("/?doc=" + copy.id);
    await cell(page, "3:3").click();
    await expect(bar).toHaveValue("=SUM($A:$B)+SUM(1:2)");
    await expect(cell(page, "3:3")).toHaveText("41");
    await enter("7:0", "12");
    await expect(cell(page, "3:3")).toHaveText("53");
    await expect.poll(() => readArtifactRevision(request, copy.id)).toBe(2);
  } finally { await request.delete(api + "/" + copy.id); }
});

test("方向键移动引用，Shift 扩选，F4 锁定后继续移动，跨表引用区分来源", async ({ page }) => {
  const grid = page.locator(".ss-grid__editor");
  const bar = page.getByRole("textbox", { name: "公式栏" });
  const tabs = page.locator(".ss__sheet-tab");
  await page.getByTitle("新建工作表").click();
  await cell(page, "0:0").dblclick();
  await grid.fill("17");
  await grid.press("Enter");
  await tabs.first().click();
  await cell(page, "2:3").click();
  await page.keyboard.type("=SUM(");
  await grid.press("ArrowLeft");
  await expect(grid).toHaveValue("=SUM(C3");
  await grid.press("Shift+ArrowUp");
  await expect(grid).toHaveValue("=SUM(C2:C3");
  await grid.press("F4");
  await grid.press("Shift+ArrowLeft");
  await expect(grid).toHaveValue("=SUM($B$2:$C$3");
  await page.keyboard.type(")+SUM(");
  await tabs.last().click();
  await expect(page.locator(".ss-grid__reference")).toHaveCount(0);
  await page.locator(".ss-grid__colhead-cell[data-col='0']").click();
  await expect(bar).toHaveValue("=SUM($B$2:$C$3)+SUM('Sheet 2'!A:A");
  await expect(page.locator(".ss-grid__reference")).toHaveCount(1);
  await page.keyboard.type(")");
  await bar.press("Enter");
  await expect(cell(page, "2:3")).toHaveText("17");
  await expect(page.locator(".ss-grid__reference")).toHaveCount(0);
});

test("格内函数提示支持方向键、Tab 和鼠标，选区后回车补足括号，取消不落盘", async ({ page, request }) => {
  const grid = page.locator(".ss-grid__editor");
  const bar = page.getByRole("textbox", { name: "公式栏" });
  const list = page.getByRole("listbox", { name: "函数自动补全" });
  await cell(page, "0:0").dblclick();
  await grid.fill("7");
  await grid.press("Enter");
  await expect.poll(() => readArtifactRevision(request, artifactId)).toBe(2);
  await cell(page, "1:2").click();
  await page.keyboard.type("=su");
  await expect(list).toBeVisible();
  await expect(list.getByRole("option", { selected: true })).toContainText("SUM(");
  await grid.press("ArrowDown");
  await expect(list.getByRole("option", { selected: true })).toContainText("SUMIF(");
  await grid.press("ArrowUp");
  await grid.press("Tab");
  await expect(grid).toBeFocused();
  await expect(grid).toHaveValue("=SUM(");
  await expect(list).toHaveCount(0);
  await page.locator(".ss-grid__colhead-cell[data-col='0']").click();
  await expect(grid).toHaveValue("=SUM(A:A");
  await expect(list).toHaveCount(0);
  await grid.press("Enter");
  await expect(cell(page, "1:2")).toHaveText("7");
  await expect(bar).toHaveValue("=SUM(A:A)");
  await cell(page, "3:4").click();
  await page.keyboard.type("=IF(1=1,ave");
  await list.getByRole("option", { name: /^AVERAGE\s*AVERAGE\(/ }).click();
  await expect(grid).toBeFocused();
  await expect(grid).toHaveValue("=IF(1=1,AVERAGE(");
  await cell(page, "0:0").click();
  await grid.press("Enter");
  await expect(cell(page, "3:4")).toHaveText("7");
  await expect(bar).toHaveValue("=IF(1=1,AVERAGE(A1))");
  await expect.poll(() => readArtifactRevision(request, artifactId)).toBe(4);
  await bar.fill("=su");
  await list.getByRole("option").first().click();
  await expect(bar).toHaveValue("=SUM(");
  await expect(bar).toBeFocused();
  await bar.fill('=CONCAT("SUM');
  await expect(list).toHaveCount(0);
  await bar.press("Escape");
  await expect(cell(page, "3:4")).toHaveText("7");
  expect(await readArtifactRevision(request, artifactId)).toBe(4);
});

test("已保存的公式无需先输入字符，选中参数后直接点选或跨表替换", async ({ page, request }) => {
  const bar = page.getByRole("textbox", { name: "公式栏" });
  const tabs = page.locator(".ss__sheet-tab");
  await page.getByTitle("新建工作表").click();
  await tabs.first().click();
  await cell(page, "1:3").click();
  await bar.fill("=SUM(B:B,10)");
  await bar.press("Enter");
  await expect(cell(page, "1:3")).toHaveText("10");
  await expect.poll(() => readArtifactRevision(request, artifactId)).toBe(3);
  await page.reload();
  await tabs.first().click();
  await cell(page, "1:3").click();
  await expect(bar).toHaveValue("=SUM(B:B,10)");
  const selectArgument = async () => {
    await bar.click();
    await bar.evaluate((field: HTMLInputElement) => field.setSelectionRange(5, 8));
  };
  await selectArgument();
  await cell(page, "2:0").dragTo(cell(page, "5:0"));
  await expect(bar).toHaveValue("=SUM(A3:A6,10)");
  await bar.press("Escape");
  await expect(bar).toHaveValue("=SUM(B:B,10)");
  expect(await readArtifactRevision(request, artifactId)).toBe(3);
  await selectArgument();
  await tabs.last().click();
  await page.locator(".ss-grid__colhead-cell[data-col='0']").click();
  await expect(bar).toHaveValue("=SUM('Sheet 2'!A:A,10)");
  await bar.press("Enter");
  await expect(tabs.first()).toHaveClass(/is-active/);
  await expect.poll(() => readArtifactRevision(request, artifactId)).toBe(4);
});

test("上一格还在同步时，下一格可立即输入等号并点列头，连续两笔按序落盘", async ({page, request})=>{
  let release!:()=>void;
  const barrier=new Promise<void>(resolve=>{release=resolve;});
  await page.route("**/transactions", async route=>{
    await barrier;
    await route.continue();
  },{times:1});
  const grid=page.locator(".ss-grid__editor");
  try {
    await cell(page,"0:0").dblclick();
    await grid.fill("8");
    await grid.press("Enter");
    await expect(page.locator(".ss__status")).toContainText("正在保存");
    await expect(cell(page,"0:0")).toHaveText("8");
    await cell(page,"3:3").click();
    await page.keyboard.type("=SUM(");
    await expect(grid).toHaveValue("=SUM(",{timeout:2500});
    await page.locator(".ss-grid__colhead-cell[data-col='0']").click();
    await expect(grid).toHaveValue("=SUM(A:A");
    await grid.press("Enter");
    await expect(cell(page,"3:3")).toHaveText("8");
    expect(await readArtifactRevision(request,artifactId)).toBe(1);
  } finally {release();}
  await expect.poll(()=>readArtifactRevision(request,artifactId)).toBe(3);
  await page.reload();
  await expect(cell(page,"0:0")).toHaveText("8");
  await expect(cell(page,"3:3")).toHaveText("8");
  await cell(page,"3:3").click();
  await expect(page.getByRole("textbox",{name:"公式栏"})).toHaveValue("=SUM(A:A)");
});
