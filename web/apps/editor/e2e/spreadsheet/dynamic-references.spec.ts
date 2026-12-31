import { writeFile } from "node:fs/promises";
import { expect } from "@playwright/test";
import { test } from "./ribbon-fixture.js";

const api = "http://127.0.0.1:8788/api/artifacts/";

test("格内补全 INDIRECT，地址切换、空格写入、手动重算与撤销都更新下游", async ({ page, sheet }) => {
  const { cell, write, commit } = sheet;
  await write("12");
  await write("A1", 0, 1);
  await cell(0, 2).click();
  await page.keyboard.type("=INDIR");
  const editor = page.locator("input.ss-grid__editor");
  await expect(page.getByRole("option", { name: /INDIRECT/ })).toBeVisible();
  await editor.press("Tab");
  await expect(editor).toHaveValue("=INDIRECT(");
  await cell(0, 1).click();
  await expect(editor).toHaveValue("=INDIRECT(B1");
  await commit(() => editor.press("Enter"));
  await expect(cell(0, 2)).toHaveText("12");
  await write("=C1*2", 0, 3);
  await expect(cell(0, 3)).toHaveText("24");
  await write("A2", 0, 1);
  await expect(cell(0, 3)).toHaveText("0");
  await write("13", 1);
  await expect(cell(0, 3)).toHaveText("26");
  await write("=INDIRECT(\"RC[-4]\",FALSE)", 1, 4);
  await expect(cell(1, 4)).toHaveText("13");
  await write("不存在!A1", 0, 1);
  await expect(cell(0, 2)).toHaveText("#REF!");
  await sheet.click("撤销");
  await expect(cell(0, 3)).toHaveText("26");
  await page.getByRole("tab", { name: "公式", exact: true }).click();
  await page.getByRole("toolbar", { name: "公式", exact: true }).getByRole("button", { name: "计算选项" }).click();
  await commit(() => page.getByRole("menuitem", { name: "手动计算", exact: true }).click());
  await write("A1", 0, 1);
  await expect(cell(0, 3)).toHaveText("26");
  await page.keyboard.press("F9");
  await expect(cell(0, 3)).toHaveText("24");
});

test("动态区域随高度、命名区域与跨表数据变化，严格回读 XLSX 后仍可编辑", async ({ page, sheet, request }, info) => {
  const { write, commit, cell } = sheet;
  const tabs = page.locator(".ss__sheet-tab");
  await commit(() => page.getByTitle("新建工作表").click());
  await write("10");
  await write("20", 1);
  await write("30", 2);
  await sheet.select(0, 0, 2, 0);
  await page.getByRole("button", { name: "名称框", exact: true }).click();
  const nameBox = page.getByRole("textbox", { name: "名称框" });
  await nameBox.fill("季度金额");
  await commit(() => nameBox.press("Enter"));
  await tabs.first().click();
  await write("2");
  await write("季度金额", 0, 1);
  await write('=SUM(INDIRECT(B1))', 0, 2);
  await write("=SUM(OFFSET('Sheet 2'!$A$1,0,0,A1,1))", 1, 2);
  await write('=INDIRECT(ADDRESS(A1,1,,,"Sheet 2"))', 2, 2);
  await write("=SUM('Sheet 2'!A1:OFFSET('Sheet 2'!A1,A1-1,0))", 3, 2);
  const results = async (expected: string[]) => {
    for (const [i, value] of expected.entries()) await expect(cell(i, 2)).toHaveText(value);
  };
  await results(["60", "30", "20", "30"]);
  await write("3");
  await results(["60", "60", "30", "60"]);
  await tabs.last().click();
  await write("40", 2);
  await tabs.first().click();
  await results(["70", "70", "40", "70"]);
  await cell(3, 2).click();
  await page.screenshot({ path: info.outputPath("dynamic-reference.png") });
  const download = await request.get(api + sheet.id + "/export/xlsx");
  expect(download.ok()).toBeTruthy();
  const buffer = await download.body();
  await writeFile(info.outputPath("dynamic-reference.xlsx"), buffer);
  const result = await request.post(api + "import", { multipart: { mode: "strict", file: {
    name: "动态引用.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    buffer,
  } } });
  expect(result.ok(), await result.text()).toBeTruthy();
  const { id } = await result.json();
  try {
    await page.goto("/?doc=" + id);
    await results(["70", "70", "40", "70"]);
    await cell().dblclick();
    const editor = page.locator("input.ss-grid__editor");
    await editor.fill("1");
    await editor.press("Enter");
    await results(["70", "10", "10", "10"]);
  } finally { await request.delete(api + id); }
});
