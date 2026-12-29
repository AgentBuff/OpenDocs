import {
  test as base,
  expect,
  type Page,
  type APIRequestContext,
} from "@playwright/test";
import { seed, snapshot } from "./documentCommands.js";
import {
  createDocumentFixture,
  deleteFixture,
  openDocument,
} from "./fixtures.js";
import { checkedControl } from "./toolbarChecks.js";

export const text = ["甲段开头", "乙段中间", "丙段末尾"];
export function paired(label: string, note: string, area = "开始") {
  checkedControl("文档", area, label);
  base.info().annotations.push({
    type: "toolbar-tencent-sample",
    description: JSON.stringify(["文档", area, label, "同样本 · " + note]),
  });
}

async function prepare(page: Page, request: APIRequestContext, id: string) {
  const { read } = snapshot(request, id);
  const first = (await read()).model.blocks[0]!;
  expect(first.presentation).toMatchObject({
    align: "justify",
    wordBreak: false,
    spacingBefore: 4,
    spacingAfter: 4,
  });
  await seed(request, id, [
    {
      type: "replaceBlockText",
      blockId: first.id,
      content: { text: text[0]!, runs: [] },
    },
    ...text.slice(1).map((str, i) => ({
      type: "insertBlock" as const,
      index: i + 1,
      block: { ...first, id: "p" + (i + 2), content: { text: str, runs: [] } },
    })),
  ]);
  await openDocument(page, id);
  const home = page.getByRole("tabpanel", { name: "开始", exact: true });
  const tool = (name: string) =>
    home.getByRole("button", { name, exact: true });
  const bodies = page.locator(".block-row__content");
  const rows = page.locator(".block-row__body");
  const panel = page.getByRole("dialog", { name: "段落", exact: true });
  const field = (name: string) => panel.getByLabel(name, { exact: true });
  const original = await read();
  const selected = async () => {
    await expect
      .poll(() =>
        page.evaluate(() => {
          const s = getSelection();
          if (!s?.rangeCount || s.isCollapsed) return null;
          const r = s.getRangeAt(0);
          return [
            r.startContainer.parentElement
              ?.closest("[data-block-id]")
              ?.getAttribute("data-block-id"),
            r.startOffset,
            r.endContainer.parentElement
              ?.closest("[data-block-id]")
              ?.getAttribute("data-block-id"),
            r.endOffset,
          ];
        }),
      )
      .toEqual(["p2", 2, "p3", 2]);
  };
  const span = async () => {
    await bodies.nth(2).focus();
    await bodies.evaluateAll((els) => {
      const a = document
        .createTreeWalker(els[1]!, NodeFilter.SHOW_TEXT)
        .nextNode()!;
      const b = document
        .createTreeWalker(els[2]!, NodeFilter.SHOW_TEXT)
        .nextNode()!;
      window.getSelection()!.setBaseAndExtent(b, 2, a, 2);
      document.dispatchEvent(new Event("selectionchange"));
    });
    await selected();
  };
  const commit = async (action: () => Promise<unknown>) => {
    const before = await read();
    await action();
    await expect
      .poll(async () => (await read()).revision)
      .toBe(before.revision + 1);
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    const result = await read();
    expect(result.model.blocks.map((b) => b.content?.text)).toEqual(text);
    expect(result.model.blocks[0]).toEqual(original.model.blocks[0]);
    return result.model.blocks.slice(1).map((b) => b.presentation);
  };
  const click = (label: string) => commit(() => tool(label).click());
  const press = (keys: string) => commit(() => page.keyboard.press(keys));
  const dialog = async () => {
    await tool("段落设置").click();
    await expect(panel).toBeVisible();
  };
  const cancel = async () => {
    await panel.getByRole("button", { name: "取消", exact: true }).click();
    await expect(panel).toBeHidden();
  };
  await span();
  return {
    id,
    read,
    commit,
    tool,
    click,
    press,
    bodies,
    rows,
    selected,
    span,
    dialog,
    cancel,
    panel,
    field,
    original,
  };
}

export const test = base.extend<{ doc: Awaited<ReturnType<typeof prepare>> }>({
  doc: async ({ page, request }, use) => {
    const f = await createDocumentFixture(request, "段落格式对照");
    try {
      await use(await prepare(page, request, f.artifactId));
    } finally {
      await deleteFixture(request, f);
    }
  },
});
