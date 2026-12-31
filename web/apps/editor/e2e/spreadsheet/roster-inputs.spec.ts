import { expect, type Page } from "@playwright/test";
import { sheetSession } from "../support/sheetIdentity.js";
import { test } from "./ribbon-fixture.js";

const cell = (page: Page, row: number, column: number) => page.locator('[data-cell="' + row + ':' + column + '"]');
const privacy = (page: Page) => page.getByRole("toolbar", { name: "协作" }).getByRole("button", { name: "隐私填写", exact: true });
const root = "http://127.0.0.1:8788/api/artifacts/";

test("员工仅能填本人金额列，保护工号和合计，管理员在线暂停再恢复", async ({ sheet, page, request, browser }, info) => {
  await sheet.write("员工编号");
  await sheet.write("A021", 1);
  await sheet.write("A029", 2);
  await sheet.write("=SUM(B2:C2)", 1, 3);
  const url = root + sheet.id;
  expect((await request.put(url + "/collaborators/writer", { data: { role: "editor" } })).status()).toBe(204);
  const dialog = page.getByRole("dialog", { name: "隐私填写" });
  await page.getByRole("tab", { name: "协作" }).click();
  await privacy(page).click();
  await dialog.getByLabel("按名单分配整行").check();
  await dialog.getByLabel("首行是公开表头，协作者只读").check();
  await dialog.getByLabel("仅允许填写指定列").check();
  const columns = dialog.getByLabel("可填写列", {exact:true});
  await columns.fill("C:B");
  await dialog.getByLabel("分配名单").fill("2\twriter");
  await dialog.getByLabel(/已核对名单/).check();
  await expect(dialog.getByRole("alert")).toContainText("从左到右");
  await expect(dialog.getByText("开启隐私填写")).toBeDisabled();
  await columns.fill("b：c");
  await dialog.getByText("开启隐私填写").click();
  await expect(dialog).toBeHidden();
  const writer = await browser.newPage(sheetSession("writer"));
  const input = writer.locator(".ss-grid__editor");
  const pause = async (enabled: boolean) => {
    await privacy(page).click();
    await dialog.getByText("设置填写范围").click();
    await expect(columns).toHaveValue("B:C");
    await dialog.getByLabel("暂停填写").setChecked(enabled);
    if (enabled) await dialog.screenshot({path:info.outputPath("pause.png")});
    await dialog.getByText("保存填写范围").click();
    await expect(dialog).toBeHidden();
  };
  try {
    await writer.goto("/?doc=" + sheet.id);
    await expect(writer.getByText("可填列 B:C", {exact:true})).toBeVisible();
    await writer.getByRole("button", { name: "定位我的行（1）" }).click();
    await expect(cell(writer,1,1)).toHaveClass(/is-active/);
    await expect(cell(writer,1,0)).toHaveText("A021");
    await expect(cell(writer,1,0)).toHaveAttribute("data-access","view");
    await expect(cell(writer,1,3)).toHaveAttribute("data-access","view");
    await expect(cell(writer,1,4)).toHaveAttribute("data-access","view");
    await expect(cell(writer,2,1)).toHaveAttribute("data-access","hidden");
    await expect(cell(writer,2,0)).toHaveText("");
    await cell(writer,1,1).dblclick();
    await input.fill("33");
    await input.press("Enter");
    await expect(cell(writer,1,3)).toHaveText("33");
    await expect(sheet.cell(1,3)).toHaveText("33",{timeout:15000});
    await cell(writer,1,2).dblclick();
    await input.fill("9997");
    await pause(true);
    await expect(writer.getByText("已暂停填写", {exact:true})).toBeVisible({timeout:15000});
    await expect(input).toHaveCount(0);
    await expect(cell(writer,1,1)).toHaveAttribute("data-access","view");
    await expect(cell(writer,1,3)).toHaveText("33");
    await expect(cell(writer,2,0)).toHaveAttribute("data-access","hidden");
    await pause(false);
    await expect(cell(writer,1,2)).toHaveAttribute("data-access","edit",{timeout:15000});
    await cell(writer,1,2).dblclick();
    await expect(input).toHaveValue("");
    await input.fill("12");
    await input.press("Enter");
    await expect(sheet.cell(1,3)).toHaveText("45",{timeout:15000});
    expect((await sheet.read()).revision).toBe(7);
    await privacy(page).click();
    await expect(dialog.getByLabel("分配名单")).toHaveValue("2\twriter");
    await dialog.getByText("取消").click();
  } finally {
    await writer.close();
  }
});

test("先填先得只开放指定列，窄屏下可调整并保留行归属", async ({ sheet, page, request, browser }) => {
  const url = root + sheet.id;
  expect((await request.put(url + "/collaborators/writer", { data: { role: "editor" } })).status()).toBe(204);
  await page.getByRole("tab", { name: "协作" }).click();
  await privacy(page).click();
  const dialog = page.getByRole("dialog", { name: "隐私填写" });
  await dialog.getByLabel("按填写者锁定整行").check();
  await dialog.getByLabel("仅允许填写指定列").check();
  await dialog.getByLabel("可填写列",{exact:true}).fill("B, D");
  await dialog.getByText("开启隐私填写").click();
  await expect(dialog).toBeHidden();
  const writer = await browser.newPage(sheetSession("writer"));
  try {
    await writer.goto("/?doc=" + sheet.id);
    await expect(cell(writer,1,0)).toHaveAttribute("data-access","view");
    await cell(writer,1,1).dblclick();
    await writer.locator(".ss-grid__editor").fill("本人");
    await writer.locator(".ss-grid__editor").press("Enter");
    await expect(sheet.cell(1,1)).toHaveText("本人",{timeout:15000});
    await privacy(page).click();
    await page.setViewportSize({width:390,height:660});
    await dialog.getByText("设置填写范围").click();
    expect(await dialog.evaluate(el=>el.scrollWidth <= el.clientWidth+1)).toBe(true);
    await dialog.getByLabel("可填写列",{exact:true}).fill("D");
    await dialog.getByText("保存填写范围").click();
    await expect(dialog).toBeHidden();
    await expect(cell(writer,1,1)).toHaveAttribute("data-access","view",{timeout:15000});
    await expect(cell(writer,1,1)).toHaveText("本人");
    await expect(cell(writer,1,3)).toHaveAttribute("data-access","edit");
  } finally {
    await writer.close();
  }
});
