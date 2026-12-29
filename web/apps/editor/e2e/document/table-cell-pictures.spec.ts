import { test, expect } from "@playwright/test";
import { createDocumentFixture, deleteFixture, openDocument, readArtifactRevision } from "../support/fixtures.js";
import { mediaPng } from "../support/mediaFixture.js";
import { seedTable, selectText } from "./table-fixture.js";

test("单元格右键粘贴图文、剪切图片、跨格复用资源和逐次撤销", async ({ page, request }) => {
  const file = await createDocumentFixture(request);
  try {
    const id = file.artifactId;
    const revision = () => readArtifactRevision(request, id);
    await seedTable(request, id);
    const initial = await revision();
    await openDocument(page, id);
    const cells = page.locator(".block-table__cell");
    const first = cells.nth(0);
    const second = cells.nth(1);
    await page.evaluate(data => {
      const html = '<b>甲🙂</b><img src="data:image/png;base64,' + data + '" alt="演示图片" width="60" height="30">乙';
      let items = [new ClipboardItem({ "text/html": new Blob([html], { type: "text/html" }) })];
      Object.defineProperty(navigator, "clipboard", { configurable: true, value: {
        read: async () => items,
        write: async (copy: ClipboardItem[]) => { items = copy; },
      } });
    }, mediaPng.toString("base64"));
    const menu = async (index: number, command: string) => {
      await cells.nth(index).evaluate(el => el.dispatchEvent(new MouseEvent("contextmenu", {
        bubbles: true, cancelable: true, clientX: 260, clientY: 250,
      })));
      await page.getByRole("menu", { name: "单元格操作菜单" }).getByRole("menuitem", { name: command, exact: true }).click();
    };
    await selectText(first, 1, 3);
    await menu(0, "粘贴");
    await expect(first).toHaveText("a甲🙂乙d");
    await expect(first.locator("img")).toHaveAttribute("alt", "演示图片");
    const src = await first.locator("img").getAttribute("src");
    expect(src).toContain("/assets/");
    await expect.poll(revision).toBe(initial + 1);
    await first.locator("img").evaluate(img => {
      const range = document.createRange();
      range.selectNode(img);
      window.getSelection()!.removeAllRanges();
      window.getSelection()!.addRange(range);
      document.dispatchEvent(new Event("selectionchange"));
    });
    await menu(0, "剪切");
    await expect(first.locator("img")).toHaveCount(0);
    await expect(first).toHaveText("a甲🙂乙d");
    await expect.poll(revision).toBe(initial + 2);
    const fallback = await page.evaluate(async () => (await (await navigator.clipboard.read())[0].getType("text/plain")).text());
    expect(fallback).toBe("[图片：演示图片]");
    await selectText(second, 2, 2);
    await menu(1, "粘贴");
    await expect(second.locator("img")).toHaveAttribute("src", src!);
    await expect.poll(revision).toBe(initial + 3);
    await page.reload();
    await expect(second.locator("img")).toHaveAttribute("alt", "演示图片");
    await expect.poll(() => second.locator("img").evaluate(el => (el as HTMLImageElement).naturalWidth)).toBe(120);
    for (let i = 0; i < 3; i++) {
      await page.getByRole("button", { name: "撤销", exact: true }).click();
      await expect.poll(revision).toBe(initial + 4 + i);
      await expect(second.locator("img")).toHaveCount(0);
      await expect(first.locator("img")).toHaveCount(i === 1 ? 1 : 0);
    }
    await expect(cells).toHaveText(["abcd", "abcd", "other", "other"]);
  } finally {
    await deleteFixture(request, file);
  }
});
