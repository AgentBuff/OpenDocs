import { expect, type APIRequestContext, type Page } from "@playwright/test";
import type { MindmapModel, PresentationDeck, SnapshotEnvelope } from "@open-office/schema/artifact";
import { deleteFixture } from "./fixtures.js";

export async function insertFixture<K extends "mindmap" | "presentation">(request: APIRequestContext, page: Page, kind: K) {
  const api = "http://127.0.0.1:8788/api/artifacts";
  const response = await request.post(api, { data: { kind, title: "插入操作回归" } });
  expect(response.ok()).toBeTruthy();
  const { id } = await response.json() as { id: string };
  const snapshot = async () => {
    const result = await request.get(api + "/" + id + "/snapshot");
    expect(result.ok()).toBeTruthy();
    const { artifact } = await result.json() as SnapshotEnvelope;
    if (artifact.payload.kind !== kind) throw new Error("意外的文件类型");
    const model = artifact.payload.data as K extends "mindmap" ? MindmapModel : PresentationDeck;
    return { revision: artifact.revision, model };
  };
  const remove = () => deleteFixture(request, { artifactId: id, revision: 1 });
  const button = (name: string) => page.getByRole("button", { name, exact: true });
  const item = (name: string) => page.getByRole("menuitem", { name, exact: true });
  const insert = async (label: string) => {
    if (kind === "mindmap") {
      await button("插入").click();
      await item(label).click();
    } else {
      await page.getByRole("tab", { name: "插入", exact: true }).click();
      await page.getByRole("toolbar", { name: "插入工具栏" }).getByRole("button", { name: label, exact: true }).click();
    }
  };
  const commit = async (action: () => Promise<unknown>) => {
    const before = await snapshot();
    await action();
    await expect.poll(async () => (await snapshot()).revision).toBe(before.revision + 1);
    if (kind === "mindmap") await expect(button("插入")).toBeVisible();
    return (await snapshot()).model;
  };
  try {
    await page.goto("/?doc=" + id);
    if (kind === "mindmap") {
      await commit(async () => {
        await button("中心主题").click();
        await page.getByRole("textbox", { name: "主题文字" }).press("Escape");
      });
      await page.locator(".mindmap-node").click();
    } else await expect(button("创建首张幻灯片")).toBeEnabled();
    return { id, snapshot, remove, button, item, insert, commit };
  } catch (error) { await remove(); throw error; }
}

