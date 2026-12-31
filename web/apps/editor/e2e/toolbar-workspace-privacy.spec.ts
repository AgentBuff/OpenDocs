import { sheetHeaders, sheetSession } from "./support/sheetIdentity.js";
import { expect, test, type Page } from "@playwright/test";
import { checkedControl, checkedGuard } from "./support/toolbarChecks.js";

const root = "http://127.0.0.1:8788/api/artifacts";
const cell = (p: Page, row: number) => p.locator('[data-cell="' + row + ':0"]');
const privacy = (p: Page) => p.getByRole("toolbar", { name: "协作" }).getByRole("button", { name: "隐私填写", exact: true });
async function fill(p: Page, row: number, value: string) {
  await cell(p, row).dblclick();
  const input = p.locator(".ss-grid__editor");
  await input.fill(value);
  const submitted = p.waitForResponse(r => r.url().endsWith("/transactions") && r.request().method() === "POST");
  await input.press("Enter");
  expect((await submitted).status()).toBe(200);
  await expect(cell(p, row)).toHaveText(value);
}

test("列头开启隐私填写，两个编辑者隔离填写，所有者在协作栏取消或确认关闭", async ({ page, browser, request }, info) => {
  test.skip(!process.env.SHEET_TEST_KEY, "需要独立的 Core 测试身份");
  test.setTimeout(90_000);
  const created = await request.post(root, { data: { kind: "spreadsheet", title: "报名信息 · 隐私填写" } });
  const { id } = await created.json();
  const url = root + "/" + id;
  const writer = await browser.newPage(sheetSession("writer"));
  const other = await browser.newPage(sheetSession("second"));
  const dialog = page.getByRole("dialog", { name: "隐私填写" });
  try {
    for (const name of ["writer", "second"]) {
      expect((await request.put(url + "/collaborators/" + name, { data: { role: "editor" } })).status()).toBe(204);
    }
    await page.setViewportSize({ width: 1360, height: 800 });
    await page.goto("/?doc=" + id);
    await cell(page, 0).click();
    const header = page.locator('.ss-grid__colhead-cell[data-col="0"]');
    await header.hover();
    await header.getByRole("button", { name: "A 列操作" }).click();
    await page.getByRole("menu", { name: "列操作" }).getByRole("menuitem", { name: "隐私填写" }).click();
    await expect(dialog).toContainText("A 列");
    await expect(dialog.getByText("开启隐私填写")).toBeVisible();
    await page.screenshot({ path: info.outputPath("privacy.png") });
    await dialog.getByText("开启隐私填写").click();
    await expect(header).toHaveAttribute("data-private", "true");
    await expect(dialog).toBeHidden();
    await writer.goto("/?doc=" + id);
    await fill(writer, 0, "001234567890123456");
    await expect(cell(page, 0)).toHaveText("001234567890123456", { timeout: 15000 });
    await writer.reload();
    await expect(cell(writer, 0)).toHaveText("001234567890123456");
    await other.goto("/?doc=" + id);
    await expect(cell(other, 0)).toHaveAttribute("data-access", "hidden");
    await expect(cell(other, 0)).toHaveText("");
    await cell(other, 0).dblclick();
    await expect(other.locator(".ss-grid__editor")).toHaveCount(0);
    await other.getByRole("tab", { name: "协作" }).click();
    await expect(privacy(other)).toBeDisabled();
    await privacy(other).dispatchEvent("click");
    await expect(other.getByRole("dialog", { name: "隐私填写" })).toHaveCount(0);
    await fill(other, 1, "第二位填写者");
    await expect(cell(page, 1)).toHaveText("第二位填写者", { timeout: 15000 });
    await expect(cell(writer, 1)).toHaveAttribute("data-access", "hidden", { timeout: 15000 });
    await expect(cell(writer, 1)).toHaveText("");
    await other.screenshot({ path: info.outputPath("writer.png") });
    for (const path of ["/snapshot", "/projection/spreadsheet?sheetId=sheet-1&startRow=0&endRow=2&startColumn=0&endColumn=1", "/export/csv", "/export/html"]) {
      const res = await request.get(url + path, { headers: sheetHeaders("second") });
      expect(res.status()).toBe(200);
      const text = await res.text();
      expect(text).toContain("第二位填写者");
      expect(text).not.toContain("001234567890123456");
    }
    checkedControl("表格", "列头", "A 列操作");
    checkedControl("表格", "列操作", "隐私填写");
    checkedControl("表格", "隐私填写", "开启隐私填写");
    await cell(page, 0).click();
    await page.getByRole("tab", { name: "协作" }).click();
    await privacy(page).click();
    await expect(dialog.getByText("确认关闭")).toBeEnabled();
    await dialog.getByText("取消").click();
    await expect(header).toHaveAttribute("data-private", "true");
    await expect(dialog).toBeHidden();
    checkedControl("表格", "隐私填写", "取消");
    await privacy(page).click();
    await dialog.getByText("确认关闭").click();
    await expect(header).not.toHaveAttribute("data-private", "true");
    await expect(cell(other, 0)).toHaveText("001234567890123456", { timeout: 15000 });
    await expect(cell(writer, 1)).toHaveText("第二位填写者", { timeout: 15000 });
    checkedControl("表格", "协作", "隐私填写");
    checkedGuard("表格", "协作", "隐私填写");
  } finally {
    await writer.close();
    await other.close();
    await request.delete(url);
  }
});

test("整行隐私保留只读表头，同步隐藏已认领行及空白列", async ({ page, browser, request }) => {
  test.skip(!process.env.SHEET_TEST_KEY, "需要独立的 Core 测试身份");
  test.setTimeout(90_000);
  const created = await request.post(root, { data: { kind: "spreadsheet", title: "整行报名" } });
  const { id } = await created.json();
  const url = root + "/" + id;
  const writer = await browser.newPage(sheetSession("writer"));
  const other = await browser.newPage(sheetSession("second"));
  try {
    for (const name of ["writer", "second"]) {
      expect((await request.put(url + "/collaborators/" + name, { data: { role: "editor" } })).status()).toBe(204);
    }
    await page.goto("/?doc=" + id);
    await fill(page, 0, "姓名");
    await page.getByRole("tab", { name: "协作" }).click();
    await privacy(page).click();
    const dialog = page.getByRole("dialog", { name: "隐私填写" });
    await expect(dialog).toContainText(process.env.OO_E2E_ENCRYPTED === "1"
      ? "服务端数据库和文件已加密存储" : "当前服务未启用存储加密");
    await dialog.getByLabel("按填写者锁定整行").check();
    await dialog.getByLabel("首行是公开表头，协作者只读").check();
    await dialog.getByText("开启隐私填写").click();
    await expect(dialog).toBeHidden();
    for (const p of [writer, other]) {
      await p.goto("/?doc=" + id);
      await expect(cell(p, 0)).toHaveText("姓名");
      await expect(cell(p, 0)).toHaveAttribute("data-access", "view");
    }
    await fill(writer, 1, "甲方");
    await expect(cell(other, 1)).toHaveAttribute("data-access", "hidden", { timeout: 15000 });
    await expect(cell(other, 1)).toHaveText("");
    const blank = other.locator('[data-cell="1:1"]');
    await expect(blank).toHaveAttribute("data-access", "hidden");
    await blank.dblclick();
    await expect(other.locator(".ss-grid__editor")).toHaveCount(0);
    await fill(other, 2, "乙方");
    await expect(cell(writer, 2)).toHaveAttribute("data-access", "hidden", { timeout: 15000 });
    await expect(cell(page, 1)).toHaveText("甲方", { timeout: 15000 });
    await expect(cell(page, 2)).toHaveText("乙方", { timeout: 15000 });
    await writer.reload();
    await expect(cell(writer, 1)).toHaveText("甲方");
    await expect(cell(writer, 2)).toHaveText("");
  } finally {
    await writer.close();
    await other.close();
    await request.delete(url);
  }
});
