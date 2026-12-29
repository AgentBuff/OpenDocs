import { expect, test, type Page, type APIRequestContext } from "@playwright/test";
import { seedTable, selectText } from "./table-fixture.js";
import { seed, snapshot } from "../support/documentCommands.js";
import { createDocumentFixture, deleteFixture, openDocument } from "../support/fixtures.js";
import type { DocumentModel, DocumentCommand } from "@open-office/schema/artifact";
import { sample, select, setup } from "../support/formattedDocument.js";
import { checkedControl } from "../support/toolbarChecks.js";

for (const mode of ["开始", "简约"] as const) {
  test(mode + "双击格式刷连续应用，Esc 或单击退出，每次可独立撤销", async ({ page, request }) => {
    const { body, button, commit, read, remove } = await setup(page, request, mode);
    try {
      const label = mode === "开始" ? "格式刷" : "格式刷（再次点击应用）";
      const brush = button(label);
      await commit(() => button("加粗").click());
      await select(body);
      const before = await read();
      await brush.dblclick();
      await expect(brush).toHaveAttribute("aria-pressed", "true");
      await expect(brush).toHaveAttribute("title", /连续格式刷/);
      expect(await read()).toEqual(before);
      // Drag over the first and last Chinese characters. The emoji in the source
      // consumes two UTF-16 code units but only one engine offset.
      const drag = async (last: boolean) => {
        const { left, right, y } = await body.evaluate((el, last) => {
          const tree = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
          let node = tree.nextNode()!;
          if (last) for (let next = tree.nextNode(); next; next = tree.nextNode()) node = next;
          const range = document.createRange(),
            at = last ? node.textContent!.length - 1 : 0;
          range.setStart(node, at);
          range.setEnd(node, at + 1);
          const r = range.getBoundingClientRect();
          return { left: r.left + 1, right: r.right - 1, y: r.top + r.height / 2 };
        }, last);
        await page.mouse.move(left, y);
        await page.mouse.down();
        await page.mouse.move(right, y, { steps: 6 });
        await page.mouse.up();
      };
      const first = await commit(() => drag(false));
      expect(first.runs.map((r) => [r.start, r.end, r.style.bold])).toEqual([
        [0, 8, true],
        [8, 9, false],
      ]);
      await expect(brush).toHaveAttribute("aria-pressed", "true");
      const second = await commit(() => drag(true));
      expect(second.text).toBe(sample);
      expect(second.runs.map((r) => [r.start, r.end, r.style.bold])).toEqual([[0, 9, true]]);
      await expect(brush).toHaveAttribute("aria-pressed", "true");
      await page.keyboard.press("Escape");
      await expect(brush).toHaveAttribute("aria-pressed", "false");
      expect(await commit(() => button("撤销").click())).toEqual(first);
      expect(await commit(() => button("撤销").click())).toEqual(before.content);
      await select(body);
      const restored = await read();
      await brush.dblclick();
      await brush.click();
      await expect(brush).toHaveAttribute("aria-pressed", "false");
      await drag(false);
      expect(await read()).toEqual(restored);
      checkedControl("文档", mode, label);
    } finally {
      await remove();
    }
  });
}

type Mode = "开始" | "简约";
const three = ["甲段开头", "乙段中间", "丙段末尾"];
const english = ["甲段开头", "Hello world easy", "乙段 中间"];
const demo = "https://example.org/demo";
function paired(label: string, note: string) {
  checkedControl("文档", "开始", label);
  test.info().annotations.push({
    type: "toolbar-tencent-sample",
    description: JSON.stringify(["文档", "开始", label, "同样本 · " + note]),
  });
}
async function paragraphs(
  page: Page,
  request: APIRequestContext,
  id: string,
  mode: Mode,
  lines = three,
  sourceLink = false,
  plain = false,
) {
  const { read } = snapshot(request, id);
  const block = (await read()).model.blocks[0]!;
  await seed(request, id, [
    { type: "replaceBlockText", blockId: block.id, content: { text: lines[0]!, runs: [] } },
    ...lines.slice(1).map((text, i): DocumentCommand => ({
      type: "insertBlock",
      index: i + 1,
      block: { ...block, id: "target-" + i, content: { text, runs: [] } },
    })),
    ...[block.id, "target-0", "target-1"].map((blockId, i): DocumentCommand => ({
      type: "setBlockPresentation",
      blockId,
      patch: {
        align: i === 0 && !plain && lines === three ? "center" : "justify",
        lineHeight: 1,
        spacingAfter: 4,
        spacingBefore: 4,
      },
    })),
    ...(plain
      ? []
      : [
          {
            type: "patchInlineRange" as const,
            blockId: block.id,
            range: { start: 0, end: 4 },
            patch: { bold: true, ...(sourceLink ? { link: { type: "external" as const, url: demo } } : {}) },
          },
        ]),
  ]);
  const before = await read();
  await openDocument(page, id);
  if (mode === "简约") {
    await page.getByRole("button", { name: "工具栏切换" }).click();
    await page.getByRole("menuitem", { name: "简约工具栏" }).click();
  }
  const bar =
    mode === "开始" ? page.getByRole("tabpanel", { name: "开始", exact: true }) : page.locator(".editor__toolbar-bar");
  const button = (name: string) => bar.getByRole("button", { name, exact: true });
  const brush = button(mode === "开始" ? "格式刷" : "格式刷（再次点击应用）");
  const body = page.locator(".block-row__content");
  await expect(body).toHaveCount(3);
  const saved = async (step: number) => {
    await expect.poll(async () => (await read()).revision).toBe(before.revision + step);
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    const model = (await read()).model;
    expect(model.blocks.map((b) => b.content?.text)).toEqual(lines);
    return model;
  };
  const drag = async (i: number, start: number, end: number) => {
    const [a, b] = await body.nth(i).evaluate(
      (el, [from, to]) => {
        const text = document.createTreeWalker(el, NodeFilter.SHOW_TEXT).nextNode()!;
        const r = document.createRange();
        r.setStart(text, from);
        r.setEnd(text, to);
        const box = r.getBoundingClientRect();
        return [
          { x: box.left + 1, y: box.top + box.height / 2 },
          { x: box.right - 1, y: box.top + box.height / 2 },
        ];
      },
      [start, end],
    );
    await page.mouse.move(a.x, a.y);
    await page.mouse.down();
    await page.mouse.move(b.x, b.y, { steps: 8 });
    await page.mouse.up();
  };
  return { brush, body, button, saved, read, before, drag };
}
function boldRanges(model: DocumentModel, index: number) {
  return model.blocks[index]!.content!.runs.filter((run) => run.style.bold).map((run) => [run.start, run.end]);
}
for (const mode of ["开始", "简约"] as const) {
  test(mode + "再次点击格式刷可取消，来源含混合字形时不产生额外历史", async ({ page, request }) => {
    const { body, button, commit, read, remove } = await setup(page, request, mode);
    try {
      await commit(() => button("加粗").click());
      await select(body, 0, 4);
      const before = await read();
      const brush = button(mode === "开始" ? "格式刷" : "格式刷（再次点击应用）");
      await brush.click();
      await expect(brush).toHaveAttribute("aria-pressed", "true");
      await brush.click();
      await expect(brush).toHaveAttribute("aria-pressed", "false");
      await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
      expect(await read()).toEqual(before);
      const restored = await commit(() => button("撤销").click());
      expect(restored.runs.some((run) => run.style.bold)).toBe(false);
    } finally {
      await remove();
    }
  });
  test(mode + "光标吸取格式，拖选两字刷字符和段落，一步撤销恢复两者", async ({ page, request }, info) => {
    const file = await createDocumentFixture(request, "光标格式刷");
    try {
      const { brush, body, button, saved, read, before, drag } = await paragraphs(page, request, file.artifactId, mode);
      await select(body.first(), 1, 1);
      await brush.click();
      await expect(brush).toHaveAttribute("aria-pressed", "true");
      expect(await read()).toEqual(before);
      await drag(1, 0, 2);
      const painted = await saved(1);
      expect(painted.blocks[1]!.presentation.align).toBe("center");
      expect(boldRanges(painted, 1)).toEqual([[0, 2]]);
      expect(painted.blocks[0]).toEqual(before.model.blocks[0]);
      expect(painted.blocks[2]).toEqual(before.model.blocks[2]);
      await expect(brush).toHaveAttribute("aria-pressed", "false");
      await expect.poll(() => page.evaluate(() => getSelection()?.toString())).toBe("乙段");
      if (mode === "开始") await info.attach("paint.png", { body: await page.screenshot(), contentType: "image/png" });
      await button("撤销").click();
      expect(await saved(2)).toEqual(before.model);
      await button("重做").click();
      expect(await saved(3)).toEqual(painted);
      if (mode === "开始") paired("格式刷", "无选区吸取加粗居中，拖选乙段两字，整段居中、仅选区加粗。一次撤销恢复两者");
    } finally {
      await deleteFixture(request, file);
    }
  });
  test(mode + "双击吸取局部格式，两段分别应用后 Esc 退出", async ({ page, request }) => {
    const file = await createDocumentFixture(request, "跨段连续刷");
    try {
      const { brush, body, button, saved, before, drag } = await paragraphs(page, request, file.artifactId, mode);
      await select(body.first(), 0, 2);
      await brush.dblclick();
      await drag(1, 0, 2);
      const once = await saved(1);
      await expect(brush).toHaveAttribute("aria-pressed", "true");
      await drag(2, 2, 4);
      const twice = await saved(2);
      expect(twice.blocks.map((b) => b.presentation.align)).toEqual(["center", "center", "center"]);
      expect(boldRanges(twice, 1)).toEqual([[0, 2]]);
      expect(boldRanges(twice, 2)).toEqual([[2, 4]]);
      await page.keyboard.press("Escape");
      await expect(brush).toHaveAttribute("aria-pressed", "false");
      await button("撤销").click();
      expect(await saved(3)).toEqual(once);
      await button("撤销").click();
      expect(await saved(4)).toEqual(before.model);
    } finally {
      await deleteFixture(request, file);
    }
  });
  for (const [name, from, to] of [
    ["光标", 1, 1],
    ["局部", 0, 2],
    ["整段", 0, 4],
  ] as const) {
    test(mode + name + "清除格式按选区范围恢复对齐或字形", async ({ page, request }) => {
      const file = await createDocumentFixture(request, "清除格式");
      try {
        const { body, button, saved, before } = await paragraphs(page, request, file.artifactId, mode);
        await select(body.first(), from, to);
        await button("清除格式").click();
        const cleared = await saved(1);
        expect(cleared.blocks[0]!.presentation.align).toBe(name === "局部" ? "center" : "justify");
        expect(boldRanges(cleared, 0)).toEqual(name === "光标" ? [[0, 4]] : name === "局部" ? [[2, 4]] : []);
        expect(cleared.blocks.slice(1)).toEqual(before.model.blocks.slice(1));
        await button("撤销").click();
        expect(await saved(2)).toEqual(before.model);
        if (mode === "开始" && name === "整段")
          paired("清除格式", "首段四字整段清除，粗体居中恢复非粗体和两端对齐，其他段不变");
      } finally {
        await deleteFixture(request, file);
      }
    });
  }
}
test("光标处清除格式后输入，继续沿用所在文字的加粗", async ({ page, request }) => {
  const file = await createDocumentFixture(request, "清除后输入");
  try {
    const { body, button, saved, read, before } = await paragraphs(page, request, file.artifactId, "开始");
    await select(body.first(), 1, 1);
    await button("清除格式").click();
    const cleared = await saved(1);
    expect(cleared.blocks[0]!.presentation.align).toBe("justify");
    await page.keyboard.insertText("x");
    await expect.poll(async () => (await read()).revision).toBe(before.revision + 2);
    const typed = (await read()).model;
    expect(typed.blocks[0]!.content!.text).toBe("甲x段开头");
    expect(boldRanges(typed, 0)).toEqual([[0, 5]]);
    expect(typed.blocks.slice(1)).toEqual(before.model.blocks.slice(1));
    await button("撤销").click();
    expect(await saved(3)).toEqual(cleared);
    await button("撤销").click();
    expect(await saved(4)).toEqual(before.model);
  } finally {
    await deleteFixture(request, file);
  }
});
test("单击选择整个英文段落，来源链接不扩散且目标链接不丢失", async ({ page, request }, info) => {
  const file = await createDocumentFixture(request, "单击刷整段");
  try {
    const { brush, body, button, saved, before, drag } = await paragraphs(
      page,
      request,
      file.artifactId,
      "开始",
      english,
      true,
    );
    const link = { type: "external", url: demo };
    expect(before.model.blocks[0]!.content!.runs[0]!.style.link).toEqual(link);
    await select(body.first(), 0, 4);
    await brush.click();
    await body.nth(1).click({ position: { x: 55, y: 10 } });
    const first = await saved(1);
    expect(boldRanges(first, 1)).toEqual([[0, 16]]);
    expect(first.blocks[1]!.content!.runs.some((r) => r.style.link)).toBe(false);
    await expect.poll(() => page.evaluate(() => getSelection()?.toString())).toBe(english[1]);
    await info.attach("whole-paragraph.png", { body: await page.screenshot(), contentType: "image/png" });
    await select(body.nth(2), 1, 1);
    await brush.click();
    await drag(0, 0, 4);
    const second = await saved(2);
    expect(boldRanges(second, 0)).toEqual([]);
    expect(second.blocks[0]!.content!.runs[0]!.style.link).toEqual(link);
    await button("撤销").click();
    expect(await saved(3)).toEqual(first);
    await button("撤销").click();
    expect(await saved(4)).toEqual(before.model);
  } finally {
    await deleteFixture(request, file);
  }
});

for (const reverse of [false, true]) {
  test("跨段刷格式和清除，" + (reverse ? "反向" : "正向") + "拖选后历史按次恢复", async ({ page, request }, info) => {
    const file = await createDocumentFixture(request, "跨段刷格式");
    try {
      const { brush, body, button, saved, before } = await paragraphs(
        page,
        request,
        file.artifactId,
        "开始",
        three,
        false,
        true,
      );
      await select(body.first(), 0, 4);
      await button("加粗").click();
      const bold = await saved(1);
      expect(boldRanges(bold, 0)).toEqual([[0, 4]]);
      expect(bold.blocks[0]!.presentation.align).toBe("justify");
      expect(bold.blocks.slice(1)).toEqual(before.model.blocks.slice(1));
      await button("居中对齐").click();
      const centered = await saved(2);
      expect(centered.blocks[0]!.presentation.align).toBe("center");
      expect(centered.blocks.slice(1)).toEqual(before.model.blocks.slice(1));
      await expect.poll(() => page.evaluate(() => getSelection()?.toString())).toBe("甲段开头");
      await brush.click();
      const midpoint = async (i: number) =>
        body.nth(i).evaluate((el) => {
          const text = document.createTreeWalker(el, NodeFilter.SHOW_TEXT).nextNode()!;
          const r = document.createRange();
          r.setStart(text, 0);
          r.setEnd(text, 2);
          const box = r.getBoundingClientRect();
          return { x: box.right, y: box.top + box.height / 2 };
        });
      const crossDrag = async () => {
        const a = await midpoint(reverse ? 2 : 1),
          b = await midpoint(reverse ? 1 : 2);
        await page.mouse.move(a.x, a.y);
        await page.mouse.down();
        await page.mouse.move(b.x, b.y, { steps: 12 });
        await page.mouse.up();
      };
      await crossDrag();
      const painted = await saved(3);
      expect(painted.blocks.map((b) => b.presentation.align)).toEqual(["center", "center", "center"]);
      expect(boldRanges(painted, 1)).toEqual([[2, 4]]);
      expect(boldRanges(painted, 2)).toEqual([[0, 2]]);
      if (!reverse) await info.attach("cross.png", { body: await page.screenshot(), contentType: "image/png" });
      await button("撤销").click();
      expect(await saved(4)).toEqual(centered);
      await button("重做").click();
      expect(await saved(5)).toEqual(painted);
      await crossDrag();
      await button("清除格式").click();
      const cleared = await saved(6);
      expect(cleared.blocks.map((b) => b.presentation.align)).toEqual(["center", "justify", "justify"]);
      expect(boldRanges(cleared, 1)).toEqual([]);
      expect(boldRanges(cleared, 2)).toEqual([]);
      await button("撤销").click();
      expect(await saved(7)).toEqual(painted);
      if (!reverse) {
        paired("加粗", "三段十二字，第一段四字设为加粗，后两段保留常规字重");
        paired("居中对齐", "第一段加粗后居中，后两段仍为两端对齐");
        paired("撤销", "跨段刷格式后撤销一次，两段同时恢复非粗体和两端对齐");
        paired("重做", "重做后两段居中，第二段末两字与第三段首两字恢复加粗");
      }
    } finally {
      await deleteFixture(request, file);
    }
  });
}

test("单元格局部取样后应用至相邻格，刷新和撤销保留各格内容与范围", async ({ page, request }) => {
  const file = await createDocumentFixture(request, "表格格式刷");
  try {
    await seedTable(request, file.artifactId);
    const { read } = snapshot(request, file.artifactId);
    await openDocument(page, file.artifactId);
    const cells = page.locator('[data-block-id="table"] td');
    const button = (name: string) =>
      page.getByRole("tabpanel", { name: "开始", exact: true }).getByRole("button", { name, exact: true });
    await selectText(cells.nth(0), 1, 3);
    await button("加粗").click();
    await expect(cells.first().locator("strong")).toHaveText("bc");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    const before = await read();
    await button("格式刷").click();
    await selectText(cells.nth(1), 2, 4);
    await button("格式刷").click();
    await expect(cells.nth(1).locator("strong")).toHaveText("cd");
    await expect.poll(async () => (await read()).revision).toBe(before.revision + 1);
    await page.reload();
    await expect(cells.nth(1).locator("strong")).toHaveText("cd");
    await expect(cells.first().locator("strong")).toHaveText("bc");
    await expect(cells.nth(2).locator("strong")).toHaveCount(0);
    await expect(cells.nth(3).locator("strong")).toHaveCount(0);
    await button("撤销").click();
    await expect.poll(async () => (await read()).revision).toBe(before.revision + 2);
    expect((await read()).model).toEqual(before.model);
  } finally {
    await deleteFixture(request, file);
  }
});
