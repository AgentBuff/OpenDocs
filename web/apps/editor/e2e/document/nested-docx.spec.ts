import { readFile } from "node:fs/promises";
import { expect, test } from "@playwright/test";

test("嵌套 DOCX 展开后可编辑，保留图片、合并邻格和原件", async ({ page, request }) => {
  const buffer = await readFile(new URL("../../../../../fixtures/import-export/nested-cell-pictures.docx", import.meta.url));
  await page.goto("/");
  const picker = page.waitForEvent("filechooser");
  await page.locator(".head-actions").getByText("导入文件").click();
  const pending = page.waitForResponse((r) => new URL(r.url()).pathname === "/api/artifacts/import" && r.request().method() === "POST");
  await (await picker).setFiles({
    name: "嵌套表格.docx",
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    buffer,
  });
  const response = await pending;
  expect(response.status(), await response.text()).toBe(201);
  const { id } = await response.json();
  const api = "/api/artifacts/" + id;
  try {
    const report = page.getByLabel("DOCX 导入报告");
    await expect(report).toContainText("嵌套表格已展开");
    const downloading = page.waitForEvent("download");
    await report.getByText("下载原始文件").click();
    const download = await downloading;
    expect((await readFile(await download.path())).equals(buffer)).toBe(true);
    await report.getByRole("button", { name: "关闭报告" }).click();

    const cells = page.locator(".block-table__cell");
    const check = async (neighbor: string) => {
      await expect(cells).toHaveText(["上层开始", "相邻外格", "甲🙂中尾", neighbor, "下层结束"]);
      await expect(cells.nth(0)).toHaveAttribute("colspan", "2");
      await expect(cells.nth(1)).toHaveAttribute("rowspan", "3");
      await expect(cells.nth(4)).toHaveAttribute("colspan", "2");
      const pictures = cells.nth(2).locator("img");
      await expect(pictures).toHaveCount(2);
      await expect(pictures.first()).toHaveAttribute("alt", "首图");
      await expect(pictures.last()).toHaveAttribute("alt", "次图");
      await expect.poll(() => pictures.evaluateAll((els) => els.every((el) => (el as HTMLImageElement).naturalWidth > 0))).toBe(true);
    };
    await check("乙");
    await cells.nth(3).click();
    await page.keyboard.press("End");
    await page.keyboard.insertText("已核对");
    await check("乙已核对");
    await expect.poll(async () => (await (await request.get(api)).json()).version).toBe(2);
    await page.reload();
    await check("乙已核对");
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await check("乙");
    await expect.poll(async () => (await (await request.get(api)).json()).version).toBe(3);
  } finally {
    expect((await request.delete(api)).ok()).toBeTruthy();
  }
});
