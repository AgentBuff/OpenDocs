import { expect, type Locator, type Page, type APIRequestContext } from "@playwright/test";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture, openDocument, waitForPersistedText } from "./fixtures.js";

export const api = "http://127.0.0.1:8788/api/artifacts/";
export const sample = "前🙂字符测试AB后";

export async function select(content: Locator, start = 1, end = 8) {
  await content.focus();
  await content.evaluate((el, [from, to]) => {
    const text = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    const range = document.createRange();
    let at = 0;
    for (let node = text.nextNode(); node; node = text.nextNode()) {
      const chars = Array.from(node.textContent ?? "");
      // A collapsed selection on a run boundary (or at the very end)
      // needs a start before we break on its matching end.
      if (from >= at && (from < at + chars.length || (from === to && from === at + chars.length))) {
        range.setStart(node, chars.slice(0, from - at).join("").length);
      }
      if (to <= at + chars.length) { range.setEnd(node, chars.slice(0, to - at).join("").length); break; }
      at += chars.length;
    }
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
    document.dispatchEvent(new Event("selectionchange"));
  }, [start, end] as const);
}

export async function expectUnderline(line: import("@playwright/test").Locator, style: string) {
  if (style === "thick") {
    await expect(line).toHaveAttribute("data-underline-style", style);
    await expect(line).toHaveCSS("text-decoration-thickness", /[0-9.]+px/);
  } else if (style === "dotDash" || style === "dotDotDash") {
    await expect(line).toHaveAttribute("data-underline-style", style);
    await expect(line.locator("[data-run-start]")).toHaveCSS("background-image", /repeating-linear-gradient/);
  } else await expect(line).toHaveCSS("text-decoration-style", style);
}

export async function setup(page: Page, request: APIRequestContext, mode: "开始" | "简约" = "开始") {
  const file = await createDocumentFixture(request, "字符格式验证");
  const url = api + file.artifactId;
  const body = page.locator(".block-row__content").first();
  const toolbar = mode === "简约" ? page.locator(".editor__toolbar-bar") : page.getByRole("tabpanel", { name: "开始", exact: true });
  const button = (name: string) => toolbar.getByRole("button", { name, exact: true });
  async function read() {
    const response = await request.get(url + "/snapshot");
    expect(response.ok()).toBeTruthy();
    const { artifact } = await response.json() as SnapshotEnvelope;
    if (artifact.payload.kind !== "document") throw new Error("文档类型不匹配");
    return { revision: artifact.revision, model: artifact.payload.data, content: artifact.payload.data.blocks[0]!.content! };
  }
  const transact = async (action: () => Promise<unknown>) => {
    const before = await read();
    await action();
    await expect.poll(async () => (await read()).revision, { intervals: [150, 200, 250] }).toBe(before.revision + 1);
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    return read();
  };
  const commit = async (action: () => Promise<unknown>) => (await transact(action)).content;
  const remove = () => deleteFixture(request, file);
  try {
    await openDocument(page, file.artifactId);
    if (mode === "简约") {
      await page.getByRole("button", { name: "工具栏切换" }).click();
      await page.getByRole("menuitem", { name: "简约工具栏" }).click();
      await expect(toolbar).toBeVisible();
    }
    await body.click();
    await page.keyboard.insertText(sample);
    await waitForPersistedText(request, file.artifactId, sample);
    await select(body);
    return { body, url, button, toolbar, commit, transact, read, remove };
  } catch (error) { await remove(); throw error; }
}
