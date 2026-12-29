import { expect, type Page, type APIRequestContext } from "@playwright/test";

export type Kind = "presentation" | "mindmap" | "whiteboard";
export const origin = "http://127.0.0.1:8788/api/artifacts";
export async function read(request: APIRequestContext, id: string) {
  const response = await request.get(`${origin}/${id}/snapshot`); expect(response.ok()).toBeTruthy();
  return await response.json() as { artifact: { revision: number; payload: { data: unknown } } };
}
export async function create(request: APIRequestContext, kind: Kind | "document" | "spreadsheet") {
  const response = await request.post(origin, { data: { kind, title: `E2E offline ${kind}` } }); expect(response.ok()).toBeTruthy();
  return (await response.json() as { id: string }).id;
}
export function editor(page: Page, kind: Kind) {
  return kind === "presentation" ? page.getByLabel("编辑文本对象") : page.getByRole("textbox", { name: kind === "mindmap" ? "主题文字" : "白板文字", exact: true });
}
export async function prepare(page: Page, request: APIRequestContext, id: string, kind: Kind) {
  page.on("dialog", dialog => { void dialog.accept(); });
  await page.goto(`/?doc=${id}`);
  if (kind === "presentation") {
    await page.getByRole("button", { name: "创建首张幻灯片" }).click();
    await page.getByRole("button", { name: "文本框", exact: true }).first().click();
    await expect(page.locator(".presentation-studio__status")).toContainText("已同步 · revision 3");
    await page.locator(".presentation-studio__stage .presentation-studio__node").filter({ hasText: "双击输入文本" }).press("F2");
  } else if (kind === "mindmap") await page.getByRole("button", { name: "中心主题", exact: true }).click();
  else {
    await page.getByRole("button", { name: "文本 (T)", exact: true }).click();
    await page.getByLabel("白板画布", { exact: true }).click();
  }
  await expect(editor(page, kind)).toBeVisible();
  if (kind === "whiteboard") {
    await expect.poll(async () => (await read(request, id)).artifact.payload.data).toMatchObject({
      elements: [{ typeId: "whiteboard.text", attrs: { text: "" } }],
    });
  } else {
    await expect.poll(async () => JSON.stringify((await read(request, id)).artifact.payload.data)).toContain(kind === "presentation" ? "双击输入文本" : "中心");
  }
  await expect(page.getByLabel("离线同步")).toHaveCount(0);
  await expect(page.locator("html")).toHaveAttribute("data-offline-shell", "ready");
}
export async function commit(page: Page, kind: Kind) {
  if (kind === "whiteboard") await editor(page, kind).blur();
  else await editor(page, kind).press(kind === "presentation" ? "ControlOrMeta+Enter" : "Enter");
}
