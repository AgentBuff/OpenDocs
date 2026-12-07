import { expect, test } from "@playwright/test";
import { deleteFixture } from "../support/fixtures.js";

test("canceling presentation text exits editing and the next edit can save", async ({ page, request }) => {
  const response = await request.post("http://127.0.0.1:8788/api/artifacts", { data: { kind: "presentation", title: "E2E cancel text" } });
  expect(response.ok()).toBeTruthy();
  const artifactId = (await response.json() as { id: string }).id;
  try {
    await page.goto(`/?doc=${artifactId}`);
    await page.getByRole("button", { name: "创建首张幻灯片" }).click();
    await page.getByRole("button", { name: "文本框", exact: true }).first().click();
    const node = page.locator(".presentation-studio__node").filter({ hasText: "双击输入文本" });
    await node.dblclick();
    const editor = page.getByLabel("编辑文本对象");
    await editor.fill("discard this draft");
    await editor.press("Escape");
    await expect(editor).toHaveCount(0);
    await expect(node).toContainText("双击输入文本");
    await node.dblclick();
    await editor.fill("saved after cancellation");
    await editor.press("ControlOrMeta+Enter");
    await expect(editor).toHaveCount(0);
    await expect(page.locator(".presentation-studio__stage .presentation-studio__paragraph")).toContainText("saved after cancellation");
    await expect(page.locator(".presentation-studio__status")).toContainText("已同步");
    await page.reload();
    await expect(page.locator(".presentation-studio__stage .presentation-studio__paragraph")).toContainText("saved after cancellation");
  } finally {
    await deleteFixture(request, { artifactId, revision: 1 });
  }
});

test("a rejected presentation transaction preserves its canonical local result across reload", async ({ page, request }) => {
  page.on("dialog", dialog => { void dialog.accept(); });
  const response = await request.post("http://127.0.0.1:8788/api/artifacts", { data: { kind: "presentation", title: "E2E failed presentation draft" } });
  expect(response.ok()).toBeTruthy();
  const artifactId = (await response.json() as { id: string }).id;
  try {
    await page.goto(`/?doc=${artifactId}`);
    await page.getByRole("button", { name: "创建首张幻灯片" }).click();
    await page.getByRole("button", { name: "文本框", exact: true }).first().click();
    await page.locator(".presentation-studio__node").filter({ hasText: "双击输入文本" }).dblclick();
    const editor = page.getByLabel("编辑文本对象");
    await editor.fill("recoverable presentation draft");
    await page.route("**/transactions", async route => {
      const body = route.request().postDataJSON() as { commands: Array<{ typeId: string }> };
      if (body.commands.some(command => command.typeId === "presentation.setTextContent")) {
        await route.fulfill({ status: 503, contentType: "application/json", body: JSON.stringify({ message: "temporary save failure" }) });
      } else await route.continue();
    });
    await editor.press("ControlOrMeta+Enter");
    await expect(page.getByLabel("离线同步")).toContainText("保存在本机");
    await expect(editor).toHaveCount(0);
    await page.reload();
    await expect(page.locator(".presentation-studio__stage .presentation-studio__paragraph")).toContainText("recoverable presentation draft");
    await expect(page.getByLabel("离线同步")).toContainText("保存在本机");
    await page.unroute("**/transactions");
    await page.getByRole("button", { name: "重试同步" }).click();
    await expect(page.getByLabel("离线同步")).toHaveCount(0);
    await page.reload();
    await expect(page.locator(".presentation-studio__stage .presentation-studio__paragraph")).toContainText("recoverable presentation draft");
  } finally {
    await deleteFixture(request, { artifactId, revision: 1 });
  }
});
