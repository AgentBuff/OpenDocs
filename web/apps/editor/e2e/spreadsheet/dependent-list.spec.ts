import { expect, type Page } from "@playwright/test";
import { test } from "./ribbon-fixture.js";

async function define(page: Page, name: string) {
  await page.getByRole("button", { name: "名称框", exact: true }).click();
  const input = page.getByRole("textbox", { name: "名称框" });
  await input.fill(name);
  await input.press("Enter");
}

async function rule(page: Page, row: number, column: number) {
  await page.locator('[data-cell="' + row + ':' + column + '"]').click({ button: "right" });
  await page.getByRole("menuitem", { name: "数据验证", exact: true }).click();
  const dialog = page.getByRole("dialog", { name: "数据验证", exact: true });
  await dialog.getByLabel("验证规则").selectOption("listRange");
  return dialog;
}

async function open(page: Page, row: number, column: number, address: string) {
  await page.locator('[data-cell="' + row + ':' + column + '"]').click();
  await page.getByRole("button", { name: "展开 " + address + " 下拉选项" }).click();
  return page.getByRole("dialog", { name: "下拉选择 " + address });
}

test("命名来源在跨表预览、下拉与源数据变更后保持一致，无效名称不能保存", async ({ page, sheet }) => {
  const tabs = page.locator(".ss__sheet-tab");
  await sheet.commit(() => page.getByTitle("新建工作表").click());
  await sheet.write("华东");
  await sheet.write("=2+3", 1);
  await sheet.write("华东", 2);
  await sheet.select(0, 0, 2, 0);
  await sheet.commit(() => define(page, "区域清单"));
  await tabs.first().click();
  const dialog = await rule(page, 0, 0);
  const source = dialog.getByLabel("选项来源区域");
  await source.fill("=尚未定义");
  await expect(dialog).toContainText("找不到有效来源");
  const apply = dialog.getByText("应用验证");
  await expect(apply).toBeDisabled();
  await dialog.getByLabel("选择命名区域").selectOption("=区域清单");
  await expect(source).toHaveValue("=区域清单");
  await expect(dialog).toContainText("已从「Sheet 2」解析 2 个去重选项");
  await expect(dialog.getByLabel("引用选项颜色")).toContainText("5");
  const saved = await sheet.commit(() => apply.click());
  expect(saved.metadata.dataValidations[0].kind).toEqual({ type: "listRange", value: "=区域清单" });
  const picker = await open(page, 0, 0, "A1");
  await expect(picker.getByRole("option")).toHaveText(["华东", "5"]);
  await picker.press("Escape");
  await tabs.last().click();
  await sheet.write("华南", 2);
  await tabs.first().click();
  await open(page, 0, 0, "A1");
  await expect(picker.getByRole("option")).toHaveText(["华东", "5", "华南"]);
  await sheet.commit(() => picker.getByRole("option", { name: "华南" }).click());
  await expect(sheet.cell()).toHaveText("华南");
});

test("逐行联动下拉支持更换上级、刷新和 XLSX 严格回读", async ({ page, sheet, request }, info) => {
  await sheet.write("上海", 0, 3);
  await sheet.write("杭州", 1, 3);
  await sheet.select(0, 3, 1, 3);
  await sheet.commit(() => define(page, "华东"));
  await sheet.write("广州", 0, 4);
  await sheet.write("深圳", 1, 4);
  await sheet.select(0, 4, 1, 4);
  await sheet.commit(() => define(page, "华南"));
  await sheet.write("华东", 1);
  await sheet.write("华南", 2);
  const dialog = await rule(page, 1, 1);
  await dialog.getByLabel("应用范围").fill("B2:B4");
  await dialog.getByRole("button", { name: "按左列联动" }).click();
  await expect(dialog.getByLabel("选项来源区域")).toHaveValue("=INDIRECT($A2)");
  await expect(dialog).toContainText("解析 2 个去重选项");
  await dialog.screenshot({ path: info.outputPath("linked.png") });
  const saved = await sheet.commit(() => dialog.getByText("应用验证").click());
  expect(saved.metadata.dataValidations[0].kind).toEqual({ type: "listRange", value: "=INDIRECT($A2)" });
  const empty = await open(page, 3, 1, "B4");
  await expect(empty.getByRole("status")).toContainText("请先填写上级单元格");
  await empty.press("Escape");
  const first = await open(page, 1, 1, "B2");
  await expect(first.getByRole("option")).toHaveText(["上海", "杭州"]);
  await sheet.commit(() => first.getByRole("option", { name: "上海" }).click());
  const second = await open(page, 2, 1, "B3");
  await expect(second.getByRole("option")).toHaveText(["广州", "深圳"]);
  await sheet.commit(() => second.getByRole("option", { name: "深圳" }).click());
  await sheet.write("华东", 2);
  await expect(sheet.cell(2, 1)).toHaveText("深圳");
  await expect(sheet.cell(2, 1)).toHaveAttribute("aria-invalid", "true");
  await page.reload();
  await open(page, 2, 1, "B3");
  await expect(second.getByRole("option")).toHaveText(["上海", "杭州"]);
  await sheet.commit(() => second.getByRole("option", { name: "杭州" }).click());
  await expect(sheet.cell(2, 1)).not.toHaveAttribute("aria-invalid", "true");
  const api = "http://127.0.0.1:8788/api/artifacts/";
  const download = await request.get(api + sheet.id + "/export/xlsx");
  expect(download.ok()).toBeTruthy();
  const result = await request.post(api + "import", { multipart: { mode: "strict", file: {
    name: "联动.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    buffer: await download.body(),
  } } });
  expect(result.ok(), await result.text()).toBeTruthy();
  const { id } = await result.json();
  try {
    await page.goto("/?doc=" + id);
    await expect(sheet.cell(2, 1)).toHaveText("杭州");
    await open(page, 2, 1, "B3");
    await expect(second.getByRole("option")).toHaveText(["上海", "杭州"]);
  } finally { await request.delete(api + id); }
});

test("跨列联动逐级读取上一列，修改上级时标记原值", async ({ page, sheet }) => {
  await sheet.write("上海", 0, 4);
  await sheet.commit(() => define(page, "华东"));
  await sheet.write("浦东", 1, 4);
  await sheet.commit(() => define(page, "上海"));
  await sheet.write("华东", 1, 0);
  const dialog = await rule(page, 1, 1);
  await dialog.getByLabel("应用范围").fill("B2:C8");
  await dialog.getByRole("button", { name: "按左列联动" }).click();
  await expect(dialog.getByLabel("选项来源区域")).toHaveValue("=INDIRECT(A2)");
  await sheet.commit(() => dialog.getByText("应用验证").click());
  const city = await open(page, 1, 1, "B2");
  await sheet.commit(() => city.getByRole("option", { name: "上海" }).click());
  const area = await open(page, 1, 2, "C2");
  await expect(area.getByRole("option")).toHaveText(["浦东"]);
  await sheet.commit(() => area.getByRole("option", { name: "浦东" }).click());
  await sheet.write("华北", 1, 0);
  await expect(sheet.cell(1, 1)).toHaveAttribute("aria-invalid", "true");
  await expect(sheet.cell(1, 2)).toHaveText("浦东");
});
