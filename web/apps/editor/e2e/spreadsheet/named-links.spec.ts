import { expect, type Page } from "@playwright/test";
import { strFromU8, unzipSync } from "fflate";
import { test } from "./ribbon-fixture.js";
import { writeFile } from "node:fs/promises";
import { sheetHeaders, sheetSession } from "../support/sheetIdentity.js";

const api = "http://127.0.0.1:8788/api/artifacts/";
const panel = (page: Page) => page.getByRole("dialog", { name: "名称管理器" });
const launch = (page: Page) => page.getByRole("button", { name: "打开名称管理器" }).click();
const jump = (page: Page, address = "A1") => page.getByRole("button", { name: "跳转表内链接 " + address, exact: true });
const dialog = (page: Page) => page.locator("dialog.ss-link-dialog");
const names = (page: Page) => dialog(page).getByLabel("命名区域", { exact: true });

test("批量按名称链接，切回固定地址，名称移动、删除和撤销后分别跳转", async ({ sheet, page, request }, info) => {
  await sheet.write("季度明细");
  await sheet.write("原始位置", 0, 1);
  await sheet.select(1, 2, 2, 3);
  await sheet.commit(async () => {
    await page.getByRole("button", { name: "名称框", exact: true }).click();
    const box = page.getByRole("textbox", { name: "名称框" });
    await box.fill("季度预算");
    await box.press("Enter");
  });
  await sheet.select(0, 0, 0, 1);
  await page.keyboard.press("Control+k");
  await dialog(page).getByText("单元格 / 工作表", { exact: true }).click();
  await names(page).selectOption({ label: "季度预算（工作簿） · Sheet 1!C2:D3" });
  await dialog(page).getByLabel("链接提示").fill("查看部门预算");
  await dialog(page).screenshot({ path: info.outputPath("named-links.png") });
  await sheet.commit(() => dialog(page).getByRole("button", { name: "插入", exact: true }).click());
  await expect(jump(page)).toHaveAttribute("title", /季度预算 · Sheet 1!C2:D3/);
  await sheet.cell(0, 1).click();
  await page.keyboard.press("Control+k");
  await expect(names(page)).toHaveValue("0");
  await names(page).selectOption({ label: "手动指定地址" });
  await expect(dialog(page).getByLabel("单元格或区域")).toHaveValue("C2:D3");
  await sheet.commit(() => dialog(page).getByRole("button", { name: "保存", exact: true }).click());
  await launch(page);
  await panel(page).getByRole("button", { name: "编辑" }).click();
  await panel(page).getByRole("textbox", { name: "名称", exact: true }).fill("年度预算");
  await panel(page).getByLabel("引用区域").fill("F5:G6");
  await sheet.commit(() => panel(page).getByRole("button", { name: "保存" }).click());
  await expect(jump(page)).toHaveAttribute("title", /年度预算 · Sheet 1!F5:G6/);
  await expect(jump(page, "B1")).toHaveAttribute("title", "查看部门预算\n跳转到 Sheet 1!C2:D3");
  const response = await request.get(api + sheet.id + "/export/xlsx");
  expect(response.ok()).toBeTruthy();
  const buffer = await response.body();
  await writeFile(info.outputPath("named-links.xlsx"), buffer);
  const xml = strFromU8(unzipSync(buffer)["xl/worksheets/sheet1.xml"]);
  expect(xml).toContain('location="年度预算"');
  await page.reload();
  await jump(page).click();
  await expect(sheet.cell(5, 6)).toHaveClass(/is-selected/);
  await jump(page, "B1").click();
  await expect(sheet.cell(2, 3)).toHaveClass(/is-selected/);
  await launch(page);
  await panel(page).getByRole("button", { name: "删除", exact: true }).click();
  await sheet.commit(() => panel(page).getByRole("button", { name: "确认删除" }).click());
  await expect(jump(page)).toHaveAttribute("title", "查看部门预算\n跳转到 Sheet 1!F5:G6");
  await sheet.click("撤销");
  await expect(jump(page)).toHaveAttribute("title", /年度预算 · Sheet 1!F5:G6/);
  await expect(sheet.cell()).toHaveText("季度明细");
});

test("另一位编辑者看到名称链接同步，保护开启后隐藏名称和链接提示", async ({ sheet, page, browser, request }) => {
  test.skip(!process.env.SHEET_TEST_KEY, "需要独立测试账号");
  await sheet.write("数据入口");
  await launch(page);
  await panel(page).getByText("新建名称", { exact: true }).click();
  await panel(page).getByRole("textbox", { name: "名称", exact: true }).fill("部门金额");
  await panel(page).getByLabel("引用区域").fill("C2");
  await sheet.commit(() => panel(page).getByRole("button", { name: "保存" }).click());
  await sheet.cell().click();
  await page.keyboard.press("Control+k");
  await dialog(page).getByText("单元格 / 工作表", { exact: true }).click();
  await names(page).selectOption("0");
  await dialog(page).getByLabel("链接提示").fill("内部金额");
  await sheet.commit(() => dialog(page).getByRole("button", { name: "插入", exact: true }).click());
  expect((await request.put(api + sheet.id + "/collaborators/writer", { data: { role: "editor" } })).status()).toBe(204);
  const peer = await browser.newPage(sheetSession("writer"));
  try {
    await peer.goto("/?doc=" + sheet.id);
    await expect(jump(peer)).toHaveAttribute("title", /部门金额 · Sheet 1!C2/);
    await launch(page);
    await panel(page).getByRole("button", { name: "编辑" }).click();
    await panel(page).getByLabel("引用区域").fill("C4");
    await sheet.commit(() => panel(page).getByRole("button", { name: "保存" }).click());
    await expect(jump(peer)).toHaveAttribute("title", /部门金额 · Sheet 1!C4/, { timeout: 15000 });
    await jump(peer).click();
    await expect(peer.locator('[data-cell="3:2"]')).toHaveClass(/is-selected|is-active/);
    expect((await request.put(api + sheet.id + "/spreadsheet-protections", { data: {
      expectedRevision: (await sheet.read()).revision, expectedVersion: 0,
      rules: [{ sheetId: "sheet-1", range: { startRow: 3, endRow: 3, startColumn: 2, endColumn: 2 },
        defaultAccess: "hidden", members: {} }],
    } })).ok()).toBeTruthy();
    const masked = await request.get(api + sheet.id + "/snapshot", { headers: sheetHeaders("writer") });
    expect(masked.ok()).toBeTruthy();
    expect(await masked.text()).not.toMatch(/internalLink|部门金额|内部金额/);
    await expect(jump(peer)).toHaveCount(0, { timeout: 15000 });
    await expect(peer.locator('[data-cell="0:0"]')).toHaveText("数据入口");
    await expect(jump(page)).toHaveAttribute("title", /部门金额/);
  } finally { await peer.close(); }
});
