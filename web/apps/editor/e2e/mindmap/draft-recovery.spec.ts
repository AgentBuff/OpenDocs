import { expect, test } from "@playwright/test";
import { deleteFixture } from "../support/fixtures.js";

test("a failed mindmap text commit survives reload in the durable local queue", async ({ page, request }) => {
  page.on("dialog", dialog => { void dialog.accept(); });
  const response = await request.post("http://127.0.0.1:8788/api/artifacts", { data: { kind: "mindmap", title: "E2E mindmap failed draft" } });
  expect(response.ok()).toBeTruthy();
  const artifactId = (await response.json() as { id: string }).id;
  try {
    await page.goto(`/?doc=${artifactId}`);
    await page.getByRole("button", { name: "中心主题", exact:true }).click();
    const editor = page.getByRole("textbox", { name: "主题文字" });
    await editor.fill("recoverable draft");
    await page.route("**/transactions", async route => {
      const body = route.request().postDataJSON() as { commands: Array<{ typeId: string }> };
      if (body.commands.some(command => command.typeId === "mindmap.replaceNodeText")) {
        await route.fulfill({ status: 503, contentType: "application/json", body: JSON.stringify({ message: "temporary save failure" }) });
      } else await route.continue();
    });
    await editor.press("Enter");
    await expect(page.getByLabel("离线同步")).toContainText("保存在本机");
    await expect(editor).toHaveCount(0);
    await expect(page.locator(".mindmap-node")).toContainText("recoverable draft");
    await page.reload();
    await expect(page.locator(".mindmap-node")).toContainText("recoverable draft");
    await expect(page.getByLabel("离线同步")).toContainText("保存在本机");
    const downloads: string[] = [];
    page.on("download", download => downloads.push(download.suggestedFilename()));
    await page.getByRole("button",{name:"文件菜单"}).click();
    await page.getByRole("menuitem",{name:"导出完整数据 (.json)"}).click();
    await expect(page.getByText("最新更改尚未同步，请同步后再导出或打印")).toBeVisible();
    expect(downloads).toEqual([]);
    await page.unroute("**/transactions");
    await page.getByRole("button", { name: "重试同步" }).click();
    await expect(page.getByLabel("离线同步")).toHaveCount(0);
    await page.reload();
    await expect(page.locator(".mindmap-node")).toContainText("recoverable draft");
  } finally {
    await deleteFixture(request, { artifactId, revision: 1 });
  }
});
