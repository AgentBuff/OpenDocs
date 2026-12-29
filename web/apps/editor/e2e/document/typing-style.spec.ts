import { expect, test, type APIRequestContext } from "@playwright/test";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture, openDocument, type DocumentFixture } from "../support/fixtures.js";

async function readBody(request: APIRequestContext, id: string) {
  const response = await request.get(`http://127.0.0.1:8788/api/artifacts/${id}/snapshot`);
  expect(response.ok()).toBeTruthy();
  const value = await response.json() as SnapshotEnvelope;
  if (value.artifact.payload.kind !== "document") throw new Error("not a document");
  return { revision: value.artifact.revision, content: value.artifact.payload.data.blocks.find((block) => block.id === (value.artifact.payload.kind === "document" ? value.artifact.payload.data.root[0] : ""))!.content! };
}

test.describe("Document collapsed caret typing attributes", () => {
  let fixture: DocumentFixture;
  test.beforeEach(async ({ request }) => { fixture = await createDocumentFixture(request, "E2E typing attributes"); });
  test.afterEach(async ({ request }) => { await deleteFixture(request, fixture); });

  test("Cmd/Ctrl+B presets an empty body without a transaction and persists the next text as bold", async ({ page, request }) => {
    await openDocument(page, fixture.artifactId);
    const body = page.locator(".block-row__content").first();
    await body.focus();
    const before = await readBody(request, fixture.artifactId);
    await body.press("ControlOrMeta+b");
    await expect(page.getByRole("group", { name: "字体与文本格式" }).getByRole("button", { name: "加粗", exact: true })).toHaveAttribute("aria-pressed", "true");
    expect(await readBody(request, fixture.artifactId)).toEqual(before);
    await page.keyboard.type("BOLD");
    await expect.poll(() => body.locator("strong").allTextContents().then((parts) => parts.join(""))).toBe("BOLD");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    const saved = await readBody(request, fixture.artifactId);
    expect(saved.content.text).toBe("BOLD");
    expect(saved.content.runs.every((run) => run.style.bold)).toBe(true);
    await page.reload();
    await expect.poll(() => body.locator("strong").allTextContents().then((parts) => parts.join(""))).toBe("BOLD");
    await body.press("ControlOrMeta+ArrowRight");
    await body.press("ControlOrMeta+b");
    await page.keyboard.type("plain");
    await expect(body).toHaveText("BOLDplain");
    await expect.poll(() => body.locator("strong").allTextContents().then((parts) => parts.join(""))).toBe("BOLD");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    const mixed = (await readBody(request, fixture.artifactId)).content;
    expect(mixed.runs.map((run) => [run.start, run.end, run.style.bold])).toEqual([[0, 4, true], [4, 9, false]]);
  });

  test("moving the caret clears the preset and a nonempty selection keeps canonical formatting", async ({ page, request }) => {
    await openDocument(page, fixture.artifactId);
    const body = page.locator(".block-row__content").first();
    await body.fill("abc");
    await body.press("ControlOrMeta+ArrowRight");
    await body.press("ControlOrMeta+b");
    await expect(page.getByRole("group", { name: "字体与文本格式" }).getByRole("button", { name: "加粗", exact: true })).toHaveAttribute("aria-pressed", "true");
    await body.press("ControlOrMeta+ArrowLeft");
    await expect(page.getByRole("group", { name: "字体与文本格式" }).getByRole("button", { name: "加粗", exact: true })).toHaveAttribute("aria-pressed", "false");
    await page.keyboard.type("X");
    await expect(body).toHaveText("Xabc");
    await expect(body.locator("strong")).toHaveCount(0);
    await body.press("ControlOrMeta+ArrowLeft"); await body.press("ControlOrMeta+Shift+ArrowRight");
    await page.getByRole("group", { name: "字体与文本格式" }).getByRole("button", { name: "斜体", exact: true }).click();
    await expect(body.locator("em")).toHaveText("Xabc");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    expect((await readBody(request, fixture.artifactId)).content.runs.every((run) => run.style.italic && !run.style.bold)).toBe(true);
  });

  test("commits the final IME text with the preset once, without an extra input undo entry", async ({ page, request }) => {
    await openDocument(page, fixture.artifactId);
    const body = page.locator(".block-row__content").first();
    await body.focus(); await body.press("ControlOrMeta+b");
    const before = await readBody(request, fixture.artifactId);
    await body.evaluate((element) => {
      element.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true, data: "" }));
      element.textContent = "中文🙂";
      const range = document.createRange(); range.selectNodeContents(element); range.collapse(false);
      window.getSelection()?.removeAllRanges(); window.getSelection()?.addRange(range);
      document.dispatchEvent(new Event("selectionchange"));
      element.dispatchEvent(new InputEvent("input", { bubbles: true, data: "中文🙂", inputType: "insertCompositionText", isComposing: true }));
    });
    expect(await readBody(request, fixture.artifactId)).toEqual(before);
    await body.evaluate((element) => {
      element.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true, data: "中文🙂" }));
      element.dispatchEvent(new InputEvent("input", { bubbles: true, data: "中文🙂", inputType: "insertText" }));
    });
    await expect(body.locator("strong")).toHaveText("中文🙂");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    const saved = await readBody(request, fixture.artifactId);
    expect(saved.content.runs.map((run) => [run.start, run.end, run.style.bold])).toEqual([[0, 3, true]]);
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect(body).toHaveText("");
    expect((await readBody(request, fixture.artifactId)).content.text).toBe("");
  });

  for (const [mode, color, highlight] of [
    ["简约", /^#ff0000$/i, /^#ffff00$/i],
    ["专业", /^#ff0000$/i, /^#ffff00$/i],
  ] as const) {
    test(mode + " combines toolbar size, color, highlight and marks before the first character", async ({ page, request }) => {
      await openDocument(page, fixture.artifactId);
      if (mode === "简约") {
        await page.getByRole("button", { name: "工具栏切换" }).click();
        await page.getByRole("menuitem", { name: "简约工具栏" }).click();
      }
      const body = page.locator(".block-row__content").first();
      await body.focus();
      const before = await readBody(request, fixture.artifactId);
      await expect(page.getByRole("combobox", { name: "字体", exact: true })).toBeEnabled();
      await page.getByRole("combobox", { name: "字号", exact: true }).click();
      await page.getByRole("option", { name: "小一", exact: true }).click();
      await page.getByRole("button", { name: "字体颜色", exact: true }).click();
      await page.getByRole("button", { name: "文字高亮", exact: true }).click();
      await page.getByRole("button", { name: "下划线", exact: true }).click();
      await page.getByRole("button", { name: "删除线", exact: true }).click();
      expect(await readBody(request, fixture.artifactId)).toEqual(before);
      await page.keyboard.type("styled");
      await expect(body).toHaveText("styled");
      await expect(body.locator("u s, s u")).toHaveText("styled");
      await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
      const saved = (await readBody(request, fixture.artifactId)).content;
      expect(saved.runs).toHaveLength(1);
      expect(saved.runs[0].style).toMatchObject({
        fontSize: 24, color: expect.stringMatching(color), highlight: expect.stringMatching(highlight),
        underline: true, strikethrough: true,
      });
      await page.reload();
      await expect(body.locator("u s, s u")).toHaveText("styled");
    });
  }
});
