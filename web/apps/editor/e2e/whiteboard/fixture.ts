import { expect, test, type Page } from "@playwright/test";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { deleteFixture } from "../support/fixtures.js";

export const base = "http://127.0.0.1:8788/api/artifacts";
export const testImage = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAHgAAAA8CAIAAAAiz+n/AAAAhklEQVR4nO3QAQkAIADAMOMY0bCGsYXCHTzA2Zhr60Lj+cEngQbdCjToVqBBtwINuhVo0K1Ag24FGnQr0KBbgQbdCjToVqBBtwINuhVo0K1Ag24FGnQr0KBbgQbdCjToVqBBtwINuhVo0K1Ag24FGnQr0KBbgQbdCjToVqBBtwINuhVo0K0OaBXB6OCZ1igAAAAASUVORK5CYII=", "base64");
export const board = test.extend<{ board: { id: string; read: () => Promise<{ revision: number; elements: import("@open-office/schema/artifact").SceneElement[] }> } }>({
  board: async ({ request, page }, use) => {
    const response = await request.post(base, { data: { kind: "whiteboard", title: "E2E 白板对象" } });
    expect(response.ok()).toBeTruthy();
    const { id } = await response.json();
    const read = async () => {
      const snapshot = await request.get(`${base}/${id}/snapshot`);
      const { artifact } = await snapshot.json() as SnapshotEnvelope;
      if (artifact.payload.kind !== "whiteboard") throw new Error("白板类型错误");
      return { revision: artifact.revision, elements: artifact.payload.data.elements };
    };
    try {
      await page.goto(`/?doc=${id}`);
      await expect(page.getByRole("button", { name: "一键插入流程图" })).toBeVisible();
      await use({ id, read });
    } finally {
      await deleteFixture(request, { artifactId: id, revision: 1 });
    }
  },
});
export const canvas = (page: Page) => page.getByLabel("白板画布", { exact: true });
export const button = (page: Page, name: string) => page.getByRole("button", { name, exact: true });
export const item = (page: Page, name: string) => page.getByRole("menuitem", { name, exact: true });
export async function file(page: Page, name: string) {
  await button(page, "文件菜单").click();
  await item(page, name).click();
}
