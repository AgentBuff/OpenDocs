import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import { snapshot, seed } from "../support/documentCommands.js";
import type { DocumentCommand, DocumentModel } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture, openDocument } from "../support/fixtures.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";
import { select } from "../support/formattedDocument.js";
import { seedTable } from "./table-fixture.js";

const original = " 中文A1测试 Ｂ，Hi! 3.14\n\n尾🙂字";
const url = "https://example.org/a";
const cleanup = "一键删除",
  processGroup = "段落处理";
const item = (page: Page, name: string) => page.getByRole("menuitem", { name, exact: true });
const tab = (page: Page, name: string) => page.getByRole("tab", { name, exact: true }).click();
const button = (page: Page, name: string) =>
  page.locator(".doc-ribbon__card").getByRole("button", { name, exact: true });
const key = (area: string, group: string) => area + " · 全文调整" + (group ? " · " + group : "");

async function scenario(page: Page, request: APIRequestContext, id: string) {
  const { read } = snapshot(request, id);
  const start = await read(),
    first = start.model.blocks[0]!;
  const commands: DocumentCommand[] = [
    {
      type: "replaceBlockText",
      blockId: first.id,
      content: { text: original, runs: [] },
    },
    {
      type: "patchInlineRange",
      blockId: first.id,
      range: { start: 3, end: 5 },
      patch: {
        bold: true,
        westernFontFamily: "Arial",
        link: { type: "external", url },
      },
    },
    {
      type: "patchInlineRange",
      blockId: first.id,
      range: {
        start: Array.from(original).length - 2,
        end: Array.from(original).length,
      },
      patch: { italic: true },
    },
    {
      type: "setBlockPresentation",
      blockId: first.id,
      patch: { indentStart: 2, hangingIndent: 1 },
    },
    {
      type: "upsertNote",
      noteKind: "footnote",
      note: {
        id: "first-note",
        anchor: {
          blockId: first.id,
          start: 3,
          end: 5,
          rowId: null,
          cellId: null,
        },
        content: [{ text: "编号", runs: [] }],
      },
    },
    {
      type: "upsertNote",
      noteKind: "endnote",
      note: {
        id: "last-note",
        anchor: {
          blockId: first.id,
          start: Array.from(original).length - 2,
          end: Array.from(original).length,
          rowId: null,
          cellId: null,
        },
        content: [{ text: "末尾", runs: [] }],
      },
    },
  ];
  const lines = ["第二段", "", "分页前", "", "  ", "末页", "末页下段", ""];
  lines.forEach((text, i) =>
    commands.push({
      type: "insertBlock",
      index: i + 1,
      block: {
        ...first,
        id: "line-" + i,
        content: { text, runs: [] },
        presentation: {
          ...first.presentation,
          firstLineIndent: i === 0 ? 2 : 0,
          pageBreakBefore: [3, 5, 7].includes(i),
        },
      },
    }),
  );
  await seed(request, id, commands);
  await seedTable(request, id, () => ({ text: " 表A1格 Ｂ，Hi!", runs: [] }));
  const initial = await read();
  await openDocument(page, id);
  await page.locator(".block-row__content").first().click();
  const commit = async (action: () => Promise<unknown>) => {
    const before = await read();
    await action();
    await expect.poll(async () => (await read()).revision).toBe(before.revision + 1);
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    return (await read()).model;
  };
  return { read, initial, commit };
}

function content(model: DocumentModel, id = model.root[0]!) {
  return model.blocks.find((b) => b.id === id)!.content!;
}
function cellText(model: DocumentModel) {
  const table = model.blocks.find((b) => b.id === "table")!.data;
  if (table.type !== "table") throw Error("表格丢失");
  return table.data.rows[1]!.cells[1]!.content.text;
}
function assertLinkedText(model: DocumentModel) {
  const text = content(model);
  const linked = text.runs.find((r) => r.style.link)!;
  expect(linked.style).toMatchObject({
    bold: true,
    link: { type: "external", url },
  });
  const anchor = model.pageSemantics.footnotes[0]!.anchor;
  expect(Array.from(text.text).slice(linked.start, linked.end).join("")).toBe("A1");
  expect([anchor.start, anchor.end]).toEqual([linked.start, linked.end]);
}

for (const area of ["开始", "效率工具"]) {
  for (const group of ["", cleanup, processGroup]) {
    test(area + "全文调整逐项操作和单步撤销 · " + (group || "常用"), async ({ page, request }, info) => {
      const file = await createDocumentFixture(request, "全文调整");
      try {
        const { initial, read, commit } = await scenario(page, request, file.artifactId);
        const verify = async (label: string, check: (data: DocumentModel) => void) => {
          await tab(page, area);
          await button(page, "全文调整").click();
          if (group) await item(page, group).click();
          if (label === "中英文间距" && area === "开始")
            await info.attach("paragraphs.png", {
              body: await page.screenshot({ animations: "disabled" }),
              contentType: "image/png",
            });
          const result = await commit(async () => {
            await item(page, label).click();
            if (["删除段前空格", "删除文中空格", "删除空段", "移除超链接"].includes(label)) {
              const dialog = page.getByRole("dialog", { name: label });
              if (label === "删除空段") await expect(dialog).toContainText("2 处空段");
              await dialog.getByRole("button", { name: "确定" }).click();
            }
          });
          check(result);
          if (label === "增加空段") {
            const saved = await read();
            await button(page, "全文调整").click();
            await item(page, group).click();
            await item(page, label).click();
            await expect(
              page.getByText("当前文档段落间无需额外插入空段", {
                exact: true,
              }),
            ).toBeVisible();
            expect(await read()).toEqual(saved);
          }
          await tab(page, "开始");
          expect(await commit(() => button(page, "撤销").click())).toEqual(initial.model);
          checkedControl("文档", key(area, group), label);
        };
        if (!group) {
          await verify("段落首行缩进两字符", (m) =>
            expect(m.blocks[0]!.presentation).toMatchObject({
              firstLineIndent: 2,
              hangingIndent: 0,
            }),
          );
          await verify("一键优化行距与段间距", (m) =>
            expect(m.blocks[0]!.presentation).toMatchObject({
              lineHeight: 1.6,
              spacingAfter: 6,
            }),
          );
          await verify("统一正文默认字体字号", (m) => {
            expect(content(m).runs.every((r) => r.style.fontSize === 11 && !r.style.westernFontFamily)).toBe(true);
            assertLinkedText(m);
          });
        } else if (group === cleanup) {
          await verify("清除格式", (m) => {
            expect(content(m).runs.every((r) => !r.style.bold && !r.style.italic && !r.style.westernFontFamily)).toBe(
              true,
            );
            expect(content(m).runs.some((r) => r.style.link)).toBe(true);
          });
          await verify("删除段前空格", (m) => {
            expect(content(m).text).toBe(original.slice(1));
            expect(cellText(m)).toBe("表A1格 Ｂ，Hi!");
            assertLinkedText(m);
          });
          await verify("删除文中空格", (m) => {
            expect(content(m).text).toBe("中文A1测试Ｂ，Hi!3.14\n\n尾🙂字");
            expect(cellText(m)).toBe("表A1格Ｂ，Hi!");
            assertLinkedText(m);
          });
          await verify("移除缩进", (m) => {
            expect(m.blocks[0]!.presentation).toMatchObject({
              indentStart: 2,
              hangingIndent: 1,
            });
            expect(m.blocks.find((block) => block.id === "line-0")!.presentation.firstLineIndent).toBe(0);
          });
          await verify("删除空段", (m) =>
            expect(m.root).toEqual(initial.model.root.filter((id) => !["line-1", "line-4"].includes(id))),
          );
          await verify("移除超链接", (m) => {
            expect(content(m).runs.every((r) => !r.style.link)).toBe(true);
            expect(content(m).runs.some((r) => r.style.bold)).toBe(true);
          });
        } else {
          await verify("全角转换为半角", (m) => expect(content(m).text).toBe(" 中文A1测试 Ｂ,Hi! 3.14\n\n尾🙂字"));
          await verify("半角转换为全角", (m) => expect(content(m).text).toBe("　中文A1测试　Ｂ，Hi！　3.14\n\n尾🙂字"));
          await verify("中文符号转换为英文", (m) => expect(content(m).text).toBe(original.replace("，", ",")));
          await verify("英文符号转换为中文", (m) => expect(content(m).text).toBe(original.replace("!", "！")));
          await verify("换行变段落", (m) => {
            expect(m.root.slice(0, 3).map((id) => content(m, id).text)).toEqual(original.split("\n"));
            expect(content(m, m.root[2]!).runs.at(-1)!.style.italic).toBe(true);
            expect(m.pageSemantics.endnotes[0]!.anchor).toMatchObject({
              blockId: m.root[2],
              start: 1,
              end: 3,
            });
            assertLinkedText(m);
          });
          await verify("中英文间距", (m) => {
            expect(content(m)).toEqual(content(initial.model));
            expect(m.blocks[0]!.presentation).toMatchObject({
              autoSpaceLatin: true,
              autoSpaceDigits: true,
            });
            expect(cellText(m)).toBe(cellText(initial.model));
            assertLinkedText(m);
          });
          await tab(page, area);
          await button(page, "全文调整").click();
          await item(page, processGroup).click();
          const spaced = await commit(() => item(page, "中英文间距").click({ modifiers: ["Shift"] }));
          expect(content(spaced).text).toBe(original.replace("A1", " A1 "));
          expect(cellText(spaced)).toBe(" 表 A1 格 Ｂ，Hi!");
          assertLinkedText(spaced);
          await tab(page, "开始");
          expect(await commit(() => button(page, "撤销").click())).toEqual(initial.model);
          await verify("增加空段", (m) => {
            expect(m.root.length).toBe(initial.model.root.length + 1);
            expect(content(m, m.root[m.root.indexOf("line-5") + 1]!).text).toBe("");
          });
        }
        if (group) checkedControl("文档", key(area, ""), group);
        checkedControl("文档", area, "全文调整");
      } finally {
        await deleteFixture(request, file);
      }
    });
  }
  test(area + "全文调整删除空白页依赖分页，保留正文中的空段和表格，重开后撤销", async ({ page, request }, info) => {
    const file = await createDocumentFixture(request, "空白页");
    try {
      const { initial, read, commit } = await scenario(page, request, file.artifactId);
      const open = async () => {
        await tab(page, area);
        await button(page, "全文调整").click();
        await item(page, cleanup).click();
      };
      await open();
      const option = item(page, "删除空白页");
      await expect(option).toBeDisabled();
      await option.click({ force: true });
      expect(await read()).toEqual(initial);
      checkedGuard("文档", key(area, cleanup), "删除空白页");
      await page.keyboard.press("Escape");
      await tab(page, "视图");
      await button(page, "分页视图").click();
      const stage = page.locator('.block-editor__stage[data-layout-mode="paged"]');
      await expect(stage).toHaveAttribute("data-sheet-count", "4");
      await open();
      await expect(option).toBeEnabled();
      if (area === "开始")
        await info.attach("cleanup.png", {
          body: await page.screenshot({ animations: "disabled" }),
          contentType: "image/png",
        });
      await option.click();
      const dialog = page.getByRole("dialog", { name: "删除空白页" });
      await expect(dialog).toContainText("在全文中检测到 2 处空白页，是否全部删除？");
      await expect(dialog.getByRole("button", { name: "取消" })).toBeFocused();
      await page.keyboard.press("Escape");
      await expect(dialog).toBeHidden();
      expect(await read()).toEqual(initial);
      await open();
      await option.click();
      const result = await commit(() => dialog.getByRole("button", { name: "确定" }).click());
      expect(result.root).toEqual(initial.model.root.filter((id) => !["line-3", "line-4", "line-7"].includes(id)));
      await expect(stage).toHaveAttribute("data-sheet-count", "2");
      await page.reload();
      await expect(stage).toHaveAttribute("data-sheet-count", "2");
      await tab(page, "开始");
      expect(await commit(() => button(page, "撤销").click())).toEqual(initial.model);
      await expect(stage).toHaveAttribute("data-sheet-count", "4");
      expect(await commit(() => button(page, "重做").click())).toEqual(result);
      await expect(stage).toHaveAttribute("data-sheet-count", "2");
      checkedControl("文档", key(area, cleanup), "删除空白页");
    } finally {
      await deleteFixture(request, file);
    }
  });
}

test("全文调整支持悬停和方向键选择，退出不提交修改", async ({ page, request }) => {
  const file = await createDocumentFixture(request, "键盘操作");
  try {
    const { initial, read } = await scenario(page, request, file.artifactId);
    await button(page, "全文调整").click();
    await item(page, cleanup).hover();
    await expect(item(page, "清除格式")).toBeVisible();
    await item(page, processGroup).hover();
    await expect(item(page, "清除格式")).toBeHidden();
    await item(page, processGroup).press("ArrowRight");
    await expect(item(page, "全角转换为半角")).toBeFocused();
    await page.keyboard.press("ArrowLeft");
    await expect(item(page, processGroup)).toBeFocused();
    await expect(item(page, "全角转换为半角")).toBeHidden();
    await page.keyboard.press("Escape");
    await expect(item(page, processGroup)).toBeHidden();
    expect(await read()).toEqual(initial);
  } finally {
    await deleteFixture(request, file);
  }
});

// Tencent desktop, 2026-12-27. Each operation started from the same paragraph.
// The two initial ASCII spaces and final ideographic space are intentional.
const sample = '  中文A1测试  Hello  world  甲 Ｂ，Hi! 3.14 中文,好? "早" (A) [中] 2026年“中文”、‘好’。　尾';
const observed = [
  ["中英文间距", sample, "复制的混排文本未增加空格，仅比对文字"],
  ["删除段前空格", sample.slice(2), "仅删除段首 2 个半角空格", "2 个段前空格"],
  [
    "删除文中空格",
    '中文A1测试Hello world甲Ｂ，Hi!3.14中文,好?"早"(A)[中]2026年“中文”、‘好’。　尾',
    "删除 14 个空格，Hello world 之间保留一个，尾字前全角空格保留",
    "14 个空格",
  ],
  [
    "全角转换为半角",
    '  中文A1测试  Hello  world  甲 Ｂ,Hi! 3.14 中文,好? "早" (A) [中] 2026年“中文”、‘好’。 尾',
    "全角逗号和空格转半角，Ｂ 保留",
  ],
  [
    "半角转换为全角",
    "　　中文A1测试　　Hello　　world　　甲　Ｂ，Hi！　3.14　中文，好？　＂早＂　（A）　［中］　2026年“中文”、‘好’。　尾",
    "空格和符号转全角，A1 与 3.14 保留",
  ],
  [
    "中文符号转换为英文",
    '  中文A1测试  Hello  world  甲 Ｂ,Hi! 3.14 中文,好? "早" (A) [中] 2026年"中文",\'好\'.　尾',
    "弯引号转直引号，顿号转逗号，句号转点",
  ],
  [
    "英文符号转换为中文",
    "  中文A1测试  Hello  world  甲 Ｂ，Hi！ 3.14 中文，好？ “早” （A） 【中】 2026年“中文”、‘好’。　尾",
    "直引号配对、方括号转【】，保留 3.14",
  ],
] as const;

function paired(area: string, label: string, note: string) {
  checkedControl("文档", area, label);
  test.info().annotations.push({
    type: "toolbar-tencent-sample",
    description: JSON.stringify(["文档", area, label, "同样本 · " + note]),
  });
}

for (const area of ["开始", "效率工具"]) {
  for (const [label, expected, note, quantity] of observed) {
    if (area === "效率工具" && !["删除段前空格", "删除文中空格", "中英文间距", "半角转换为全角"].includes(label))
      continue;
    test(area + "全文调整对照腾讯混排原文 · " + label, async ({ page, request }) => {
      const file = await createDocumentFixture(request, "混排文本");
      try {
        const id = file.artifactId;
        const { read } = snapshot(request, id);
        const blockId = (await read()).model.root[0]!;
        await seed(request, id, [
          {
            type: "replaceBlockText",
            blockId,
            content: { text: sample, runs: [] },
          },
        ]);
        const before = await read();
        expect(content(before.model).text).toBe(sample);
        await openDocument(page, id);
        await tab(page, area);
        const group = quantity ? cleanup : processGroup;
        const run = async () => {
          await button(page, "全文调整").click();
          await item(page, group).click();
          await item(page, label).click();
        };
        await run();
        if (quantity) {
          const dialog = page.getByRole("dialog", { name: label });
          await expect(dialog).toContainText("在全文中检测到 " + quantity + "，是否全部删除？");
          await expect(dialog.getByRole("button", { name: "取消" })).toBeFocused();
          if (area === "开始")
            await test.info().attach(label + ".png", {
              body: await dialog.screenshot(),
              contentType: "image/png",
            });
          if (label === "删除段前空格") await page.keyboard.press("Escape");
          else await dialog.getByRole("button", { name: "取消" }).click();
          await expect(dialog).toBeHidden();
          expect(await read()).toEqual(before);
          await run();
          await dialog.getByRole("button", { name: "确定" }).click();
        }
        await expect.poll(async () => (await read()).revision).toBe(before.revision + 1);
        expect(content((await read()).model).text).toBe(expected);
        if (label === "中英文间距") {
          await expect(page.locator(".block-row__content").first()).toHaveCSS("text-autospace", "normal");
        }
        await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
        await tab(page, "开始");
        await button(page, "撤销").click();
        await expect.poll(read).toEqual({ revision: before.revision + 2, model: before.model });
        paired(key(area, group), label, note);
      } finally {
        await deleteFixture(request, file);
      }
    });
  }

  test(area + "全文调整，四段正文两次增加空段，再取消和确认删除", async ({ page, request }) => {
    const file = await createDocumentFixture(request, "四段正文");
    try {
      const id = file.artifactId;
      const { read } = snapshot(request, id);
      const block = (await read()).model.blocks[0]!;
      const lines = ["第一段", "第二段", "第三段", "第四段"];
      await seed(
        request,
        id,
        lines.map((text, index): DocumentCommand =>
          index
            ? {
                type: "insertBlock",
                index,
                block: { ...block, id: "p" + index, content: { text, runs: [] } },
              }
            : {
                type: "replaceBlockText",
                blockId: block.id,
                content: { text, runs: [] },
              },
        ),
      );
      const before = await read();
      await openDocument(page, id);
      await tab(page, area);
      const run = async (group: string, name: string) => {
        await button(page, "全文调整").click();
        await item(page, group).click();
        await item(page, name).click();
      };
      await run(processGroup, "增加空段");
      await expect.poll(async () => (await read()).revision).toBe(before.revision + 1);
      const added = await read();
      expect(added.model.root.map((id) => content(added.model, id).text)).toEqual([
        "第一段",
        "",
        "第二段",
        "",
        "第三段",
        "",
        "第四段",
      ]);
      const dialog = page.getByRole("dialog", { name: "删除空段" });
      for (const action of ["取消", "确定"]) {
        if (action === "确定") await run(processGroup, "增加空段");
        await run(cleanup, "删除空段");
        await expect(dialog).toContainText("在全文中检测到 3 处空段，是否全部删除？");
        expect(await read()).toEqual(added);
        await dialog.getByRole("button", { name: action }).click();
        await expect(dialog).toBeHidden();
      }
      await expect.poll(read).toEqual({ revision: before.revision + 2, model: before.model });
      paired(key(area, processGroup), "增加空段", "四段正文增加 3 处空段，第二次执行仍为 3 处");
      paired(key(area, cleanup), "删除空段", "检测到 3 处空段，取消后再次检测仍为 3 处");
    } finally {
      await deleteFixture(request, file);
    }
  });
}

test("删除确认期间另一窗口替换等量空格，旧确认不可提交", async ({ page, request, browser, baseURL }) => {
  const file = await createDocumentFixture(request, "清理协作");
  const other = await browser.newPage({ baseURL });
  try {
    const id = file.artifactId;
    const { read } = snapshot(request, id);
    const blockId = (await read()).model.root[0]!;
    await seed(request, id, [
      {
        type: "replaceBlockText",
        blockId,
        content: { text: "甲 乙", runs: [] },
      },
    ]);
    await openDocument(page, id);
    await openDocument(other, id);
    const before = await read();
    await button(page, "全文调整").click();
    await item(page, cleanup).click();
    await item(page, "删除文中空格").click();
    const dialog = page.getByRole("dialog", { name: "删除文中空格" });
    const submit = dialog.getByRole("button", { name: "确定" });
    await expect(submit).toBeEnabled();
    await other.locator(".block-row__content").first().fill("丙 丁");
    await expect.poll(async () => content((await read()).model).text).toBe("丙 丁");
    await expect(submit).toBeDisabled({ timeout: 25000 });
    await expect(dialog).toContainText("文档或权限已变化");
    await page.keyboard.press("Escape");
    await expect(dialog).toBeHidden();
    const after = await read();
    expect(after.revision).toBe(before.revision + 1);
    expect(content(after.model).text).toBe("丙 丁");
  } finally {
    await other.close();
    await deleteFixture(request, file);
  }
});

const three = ["甲段开头", "乙段中间", "丙段末尾"];
async function setupAdjust(
  page: Page,
  request: APIRequestContext,
  id: string,
  lines: string[],
  extra: (ids: string[]) => DocumentCommand[] = () => [],
) {
  const { read } = snapshot(request, id);
  const block = (await read()).model.blocks[0]!;
  const ids = lines.map((_, i) => (i ? "p" + i : block.id));
  await seed(request, id, [
    ...lines.map((text, index): DocumentCommand =>
      index
        ? {
            type: "insertBlock",
            index,
            block: { ...block, id: ids[index]!, content: { text, runs: [] } },
          }
        : {
            type: "replaceBlockText",
            blockId: block.id,
            content: { text, runs: [] },
          },
    ),
    ...extra(ids),
  ]);
  const before = await read();
  await openDocument(page, id);
  const run = async (label: string, group = cleanup) => {
    await button(page, "全文调整").click();
    if (group) await item(page, group).click();
    await item(page, label).click();
  };
  const saved = async (step: number) => {
    await expect.poll(async () => (await read()).revision).toBe(before.revision + step);
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    return (await read()).model;
  };
  return {
    ids,
    before,
    read,
    run,
    saved,
    body: page.locator(".block-row__content"),
  };
}

test("开始全文调整覆盖悬挂为首行，移除首行时保留两侧和其他段的悬挂", async ({ page, request }) => {
  const file = await createDocumentFixture(request, "首行与悬挂");
  try {
    const { before, run, saved } = await setupAdjust(page, request, file.artifactId, three, (ids) => [
      {
        type: "setBlockPresentation",
        blockId: ids[0]!,
        patch: { indentStart: 2, indentEnd: 3, hangingIndent: 2 },
      },
      {
        type: "setBlockPresentation",
        blockId: ids[1]!,
        patch: { firstLineIndent: 2 },
      },
      {
        type: "setBlockPresentation",
        blockId: ids[2]!,
        patch: { firstLineIndent: 2 },
      },
    ]);
    await run("移除缩进");
    const cleared = await saved(1);
    expect(cleared.blocks[0]).toEqual(before.model.blocks[0]);
    for (const block of cleared.blocks.slice(1)) expect(block.presentation.firstLineIndent).toBe(0);
    await run("段落首行缩进两字符", "");
    const indented = await saved(2);
    expect(indented.blocks[0]!.presentation).toMatchObject({
      indentStart: 2,
      indentEnd: 3,
      hangingIndent: 0,
      firstLineIndent: 2,
    });
    expect(indented.blocks.slice(1)).toEqual(before.model.blocks.slice(1));
    await run("移除缩进");
    const after = await saved(3);
    expect(after.blocks[0]!.presentation).toMatchObject({
      indentStart: 2,
      indentEnd: 3,
      hangingIndent: 0,
      firstLineIndent: 0,
    });
    expect(after.blocks.map((b) => b.content?.text)).toEqual(three);
    await button(page, "撤销").click();
    expect(await saved(4)).toEqual(indented);
    paired(key("开始", ""), "段落首行缩进两字符", "三段均变首行两字符，原悬挂被替换，左二右三保留");
    paired(key("开始", cleanup), "移除缩进", "移除首行缩进，保留左右缩进与悬挂");
  } finally {
    await deleteFixture(request, file);
  }
});

test("清除格式区分整段选区和全文，恢复段落排版并保留正文", async ({ page, request }) => {
  const file = await createDocumentFixture(request, "清理段落");
  try {
    const { before, run, saved, body } = await setupAdjust(page, request, file.artifactId, three, (ids) => [
      {
        type: "setBlockPresentation",
        blockId: ids[0]!,
        patch: {
          align: "center",
          indentStart: 2,
          indentEnd: 3,
          firstLineIndent: 2,
        },
      },
      {
        type: "patchInlineRange",
        blockId: ids[0]!,
        range: { start: 0, end: 4 },
        patch: { bold: true, italic: true },
      },
      {
        type: "setBlockPresentation",
        blockId: ids[1]!,
        patch: { firstLineIndent: 2 },
      },
      {
        type: "setBlockPresentation",
        blockId: ids[2]!,
        patch: { firstLineIndent: 2 },
      },
    ]);
    await select(body.first(), 0, 4);
    await run("清除格式");
    const scoped = await saved(1);
    const defaults = {
      align: "justify",
      indentStart: 0,
      indentEnd: 0,
      firstLineIndent: 0,
      hangingIndent: 0,
      spacingBefore: 4,
      spacingAfter: 4,
      lineHeight: 1,
    };
    expect(scoped.blocks[0]!.presentation).toMatchObject(defaults);
    expect(content(scoped).runs.every((r) => !r.style.bold && !r.style.italic)).toBe(true);
    expect(scoped.blocks.slice(1)).toEqual(before.model.blocks.slice(1));
    await button(page, "撤销").click();
    expect(await saved(2)).toEqual(before.model);
    await body.nth(1).click();
    await run("清除格式");
    const all = await saved(3);
    for (const block of all.blocks) expect(block.presentation).toMatchObject(defaults);
    expect(all.blocks.map((b) => b.content?.text)).toEqual(three);
    paired(key("开始", cleanup), "清除格式", "整段选区清除粗斜体、居中及缩进，其他段不变。无选区时清理全文");
  } finally {
    await deleteFixture(request, file);
  }
});

test("同一地址按两处链接计数，选中一处直接移除，其余链接经确认移除", async ({ page, request }, info) => {
  const file = await createDocumentFixture(request, "链接计数");
  try {
    const { before, read, run, saved, body } = await setupAdjust(page, request, file.artifactId, three, (ids) =>
      ids.slice(0, 2).map((blockId) => ({
        type: "patchInlineRange",
        blockId,
        range: { start: 0, end: 4 },
        patch: {
          link: { type: "external", url: "https://example.org/demo" },
        },
      })),
    );
    const dialog = page.getByRole("dialog", { name: "移除超链接" });
    await run("移除超链接");
    await expect(dialog).toContainText("在全文中检测到 2 处超链接，是否全部移除？");
    await info.attach("unlink.png", {
      body: await dialog.screenshot(),
      contentType: "image/png",
    });
    await dialog.getByRole("button", { name: "取消" }).click();
    expect(await read()).toEqual(before);
    await select(body.first(), 0, 4);
    await run("移除超链接");
    await expect(dialog).toBeHidden();
    const scoped = await saved(1);
    expect(content(scoped).runs.some((r) => r.style.link)).toBe(false);
    expect(scoped.blocks.slice(1)).toEqual(before.model.blocks.slice(1));
    await body.last().click();
    await run("移除超链接");
    await expect(dialog).toContainText("1 处超链接");
    await dialog.getByRole("button", { name: "确定" }).click();
    const after = await saved(2);
    expect(after.blocks.some((b) => b.content?.runs.some((r) => r.style.link))).toBe(false);
    expect(after.blocks.map((b) => b.content?.text)).toEqual(three);
    await button(page, "撤销").click();
    expect(await saved(3)).toEqual(scoped);
    paired(key("开始", cleanup), "移除超链接", "同一网址分两处，取消后选中首段只移除该段，再检测为 1 处");
  } finally {
    await deleteFixture(request, file);
  }
});

for (const area of ["开始", "效率工具"]) {
  test(area + "仅调整选中四字符，后半段的空格和叹号不变", async ({ page, request }) => {
    const file = await createDocumentFixture(request, "选区清理");
    try {
      const { body, run, saved, before } = await setupAdjust(page, request, file.artifactId, ["甲 乙! 丙 丁!"]);
      await select(body.first(), 0, 4);
      await tab(page, area);
      await run("删除文中空格");
      await expect(page.getByRole("dialog", { name: "删除文中空格" })).toBeHidden();
      expect(content(await saved(1)).text).toBe("甲乙! 丙 丁!");
      await tab(page, "开始");
      await button(page, "撤销").click();
      expect(await saved(2)).toEqual(before.model);
      await select(body.first(), 0, 4);
      await tab(page, area);
      await run("英文符号转换为中文", processGroup);
      expect(content(await saved(3)).text).toBe("甲 乙！ 丙 丁!");
    } finally {
      await deleteFixture(request, file);
    }
  });
}

test("表格单元格局部调整不改邻格与正文", async ({ page, request }) => {
  const file = await createDocumentFixture(request, "表格选区");
  try {
    const id = file.artifactId;
    const { read } = snapshot(request, id);
    const blockId = (await read()).model.root[0]!;
    await seed(request, id, [
      {
        type: "replaceBlockText",
        blockId,
        content: { text: "正文!", runs: [] },
      },
    ]);
    await seedTable(request, id, () => ({ text: "甲 乙! 丙 丁!", runs: [] }));
    const before = await read();
    await openDocument(page, id);
    await select(page.locator('[data-table-cell-id="r2-b"][contenteditable]').first(), 0, 4);
    await button(page, "全文调整").click();
    await item(page, processGroup).click();
    await item(page, "英文符号转换为中文").click();
    await expect.poll(async () => (await read()).revision).toBe(before.revision + 1);
    const after = (await read()).model;
    expect(content(after).text).toBe("正文!");
    expect(cellText(after)).toBe("甲 乙！ 丙 丁!");
    const table = after.blocks.find((b) => b.id === "table")!.data;
    if (table.type !== "table") throw Error("表格丢失");
    expect(table.data.rows.flatMap((row) => row.cells.map((c) => c.content.text))).toEqual([
      "甲 乙! 丙 丁!",
      "甲 乙! 丙 丁!",
      "甲 乙! 丙 丁!",
      "甲 乙！ 丙 丁!",
    ]);
  } finally {
    await deleteFixture(request, file);
  }
});
test("全文调整仅清理选中矩形中的文字，未选区域不变，撤销一次还原", async ({ page, request }) => {
  const file = await createDocumentFixture(request, "表格矩形");
  try {
    const id = file.artifactId;
    const { read } = snapshot(request, id);
    await seedTable(request, id, () => ({ text: "中文 文本", runs: [] }));
    const before = await read();
    await openDocument(page, id);
    const cells = page.locator('[data-block-id="table"] td');
    await cells.nth(0).click();
    await cells.nth(1).click({ modifiers: ["Shift"] });
    await expect(page.locator(".block-table__cell--selected")).toHaveCount(2);
    await button(page, "全文调整").click();
    await item(page, cleanup).click();
    await item(page, "删除文中空格").click();
    await expect(page.getByRole("dialog", { name: "删除文中空格" })).toBeHidden();
    await expect.poll(async () => (await read()).revision).toBe(before.revision + 1);
    const table = (await read()).model.blocks.find((b) => b.id === "table")!.data;
    if (table.type !== "table") throw Error("表格丢失");
    expect(table.data.rows.flatMap((row) => row.cells.map((c) => c.content.text))).toEqual([
      "中文文本",
      "中文文本",
      "中文 文本",
      "中文 文本",
    ]);
    await button(page, "撤销").click();
    await expect.poll(read).toEqual({ revision: before.revision + 2, model: before.model });
  } finally {
    await deleteFixture(request, file);
  }
});

test("展开调整菜单后另一窗口改写相同长度的选区，不得按旧偏移转换", async ({ page, request, browser, baseURL }) => {
  const file = await createDocumentFixture(request, "选区失效");
  const other = await browser.newPage({ baseURL });
  try {
    const { body, before, read } = await setupAdjust(page, request, file.artifactId, ["甲!乙!"]);
    await openDocument(other, file.artifactId);
    await select(body.first(), 0, 2);
    await button(page, "全文调整").click();
    await item(page, processGroup).click();
    const operation = item(page, "英文符号转换为中文");
    await expect(operation).toBeVisible();
    await other.locator(".block-row__content").first().fill("丙!丁!");
    await expect(body.first()).toHaveText("丙!丁!", { timeout: 25000 });
    await operation.click();
    await expect(page.getByText("文档已变化，请重新选择要调整的内容")).toBeVisible();
    const after = await read();
    expect(after.revision).toBe(before.revision + 1);
    expect(content(after.model).text).toBe("丙!丁!");
  } finally {
    await other.close();
    await deleteFixture(request, file);
  }
});

for (const area of ["开始", "效率工具"]) {
  test(area + "全文调整按页确认，取消不提交，撤销恢复分页和原文", async ({ page, request }, info) => {
    const file = await createDocumentFixture(request, "空白页确认");
    try {
      const middle = area === "开始";
      const original = ["甲段开头", "", middle ? "丙段末尾" : ""];
      const { before, read, run, saved } = await setupAdjust(page, request, file.artifactId, original, (ids) =>
        ids.slice(1).map((blockId) => ({
          type: "setBlockPresentation",
          blockId,
          patch: { pageBreakBefore: true },
        })),
      );
      await tab(page, "视图");
      await button(page, "分页视图").click();
      const stage = page.locator('.block-editor__stage[data-layout-mode="paged"]');
      await expect(stage).toHaveAttribute("data-sheet-count", "3");
      await tab(page, area);
      const dialog = page.getByRole("dialog", { name: "删除空白页" });
      for (const action of ["取消", "确定"]) {
        await run("删除空白页");
        await expect(dialog).toContainText("在全文中检测到 " + (middle ? 1 : 2) + " 处空白页，是否全部删除？");
        expect(await read()).toEqual(before);
        if (!middle) await expect(dialog.getByLabel("保留一张手动插入的空白尾页")).toBeChecked();
        if (action === "取消")
          await info.attach(middle ? "middle.png" : "trailing.png", {
            body: await dialog.screenshot(),
            contentType: "image/png",
          });
        await dialog.getByRole("button", { name: action }).click();
        await expect(dialog).toBeHidden();
        if (action === "取消") {
          await expect(stage).toHaveAttribute("data-sheet-count", "3");
          expect(await read()).toEqual(before);
        }
      }
      const next = await saved(1);
      expect(next.root.map((id) => content(next, id).text)).toEqual(middle ? original.filter(Boolean) : original.slice(0,2));
      await expect(stage).toHaveAttribute("data-sheet-count", "2");
      if (!middle) {
        await tab(page, "视图");
        await button(page,"分页预览").click();
        const preview = page.getByRole("dialog", {name:"分页预览"});
        await expect(preview.getByRole("status")).toHaveText("第 1 / 2 页");
        await preview.getByRole("button", {name:"关闭",exact:true}).click();
      }
      await tab(page, "开始");
      await button(page, "撤销").click();
      expect(await saved(2)).toEqual(before.model);
      await expect(stage).toHaveAttribute("data-sheet-count", "3");
      if (!middle) {
        await tab(page,area);
        await run("删除空白页");
        await dialog.getByLabel("保留一张手动插入的空白尾页").uncheck();
        await dialog.getByRole("button",{name:"确定"}).click();
        const removed = await saved(3);
        expect(removed.root.map(id => content(removed, id).text)).toEqual(["甲段开头"]);
        await expect(stage).toHaveAttribute("data-sheet-count","1");
        await tab(page,"开始");
        await button(page,"撤销").click();
        expect(await saved(4)).toEqual(before.model);
      }
      paired(
        key(area, cleanup),
        "删除空白页",
        middle
          ? "3 页 8 字，取消仍 3 页，确认剩 2 页，撤销恢复"
          : "提示 2 处空白页，确认后均保留 2 页 4 字，本地可取消保留尾页",
      );
    } finally {
      await deleteFixture(request, file);
    }
  });

  test(area + "全文调整软换行计入字符数，拆分保留空段，撤销还原", async ({ page, request }, info) => {
    const file = await createDocumentFixture(request, "换行字符数");
    try {
      const repeated = area === "开始";
      const lines = repeated ? ["甲段开头", "乙段中间", "", "丙段末尾"] : ["甲段开头", "乙段中间"];
      const { before, run, saved } = await setupAdjust(page, request, file.artifactId, [lines.join("\n")]);
      const stats = async (chars: number, image?: string) => {
        await page.locator("footer.editor__statusbar").getByRole("button", { name: "字数统计", exact: true }).click();
        const dialog = page.getByRole("dialog", { name: "字数统计详情" });
        const count = repeated ? "12" : "8";
        await expect(dialog.locator("dd")).toHaveText([count, count, String(chars), count]);
        if (image)
          await info.attach(image, {
            body: await dialog.screenshot(),
            contentType: "image/png",
          });
        await page.keyboard.press("Escape");
        await expect(dialog).toBeHidden();
      };
      await stats(repeated ? 15 : 9, repeated ? "before-split.png" : undefined);
      await tab(page, area);
      await run("换行变段落", processGroup);
      const model = await saved(1);
      expect(model.root.map((id) => content(model, id).text)).toEqual(lines);
      await stats(repeated ? 12 : 8, repeated ? "after-split.png" : undefined);
      await tab(page, "开始");
      await button(page, "撤销").click();
      expect(await saved(2)).toEqual(before.model);
      await stats(repeated ? 15 : 9);
      paired(
        key(area, processGroup),
        "换行变段落",
        repeated
          ? "连续软换行，腾讯 15 → 13 → 12 字符，本地 15 → 12，一次保留中间空段"
          : "两行 8 字，转换后字符数 9 → 8，撤销还原",
      );
    } finally {
      await deleteFixture(request, file);
    }
  });
}

test("分页确认期间版式重排，拒绝用旧页号删除", async ({ page, request }) => {
  const file = await createDocumentFixture(request, "重排失效");
  try {
    const { before, read, run } = await setupAdjust(
      page,
      request,
      file.artifactId,
      ["第一段", "第二段", "", "末页"],
      (ids) =>
        ids.slice(2).map((blockId) => ({
          type: "setBlockPresentation",
          blockId,
          patch: { pageBreakBefore: true },
        })),
    );
    await tab(page, "视图");
    await button(page, "分页视图").click();
    const stage = page.locator('.block-editor__stage[data-layout-mode="paged"]');
    await expect(stage).toHaveAttribute("data-sheet-count", "3");
    await tab(page, "开始");
    await run("删除空白页");
    const dialog = page.getByRole("dialog", { name: "删除空白页" });
    await expect(dialog).toContainText("1 处空白页");
    // Trigger the real resize observer without touching the document revision.
    await page.addStyleTag({
      content: ".block-editor__stage [data-virtual-block-id]:first-child {min-height:1600px!important}",
    });
    await expect(stage).toHaveAttribute("data-sheet-count", "4");
    await dialog.getByRole("button", { name: "确定" }).click();
    await expect(page.getByText("分页已变化，请重新检查空白页", { exact: true })).toBeVisible();
    expect(await read()).toEqual(before);
  } finally {
    await deleteFixture(request, file);
  }
});

const addressSample = `it's don't 'abc' 'x' "a" 3.14 hi.there a@b.com https://example.org/p?q=1&v=2!`;
const chineseSample = "it‘s don’t ‘abc’ ‘x’ “a” 3.14 hi。there a@b。com https：//example。org/p？q=1&v=2！";
const wideSample =
  "it＇s　don＇t　＇abc＇　＇x＇　＂a＂　3.14　hi．there　a＠b．com　https：／／example．org／p？q＝1＆v＝2！";
const quoteSample = `"don't", '3.14'.`;
const convertedQuote = "“don‘t”， ’3.14‘。";
for (const [label, input, expected, reverse, note] of [
  [
    "英文符号转换为中文",
    addressSample,
    chineseSample,
    "",
    "缩写中的撇号参与配对，邮箱和网址中的可见标点也转换，3.14 保留",
  ],
  ["半角转换为全角", addressSample, wideSample, "全角转换为半角", "网址和邮箱可见标点往返一致，绑定目标另在本地核验"],
  ["英文符号转换为中文", quoteSample, convertedQuote, "中文符号转换为英文", "奇数撇号和引号逐字恢复，保留 3.14"],
] as const) {
  test("全文调整英文缩写与链接 " + (reverse || label), async ({ page, request }) => {
    const file = await createDocumentFixture(request, "标点对照");
    try {
      const start = input.indexOf("https:");
      const { before, run, saved } = await setupAdjust(page, request, file.artifactId, [input], (ids) =>
        start < 0
          ? []
          : [
              {
                type: "patchInlineRange",
                blockId: ids[0]!,
                range: { start, end: input.length - 1 },
                patch: {
                  link: { type: "external", url: input.slice(start, -1) },
                  bold: true,
                },
              },
            ],
      );
      await tab(page, reverse ? "开始" : "效率工具");
      await run(label, processGroup);
      const first = await saved(1);
      expect(content(first)).toEqual({
        ...content(before.model),
        text: expected,
      });
      if (reverse) {
        await tab(page, "效率工具");
        await run(reverse, processGroup);
        expect(await saved(2)).toEqual(before.model);
      }
      await tab(page, "开始");
      await button(page, "撤销").click();
      expect(await saved(reverse ? 3 : 2)).toEqual(reverse ? first : before.model);
      paired(key("效率工具", processGroup), reverse || label, note);
    } finally {
      await deleteFixture(request, file);
    }
  });
}

test("效率工具单段首行两字符再移除，保留正文和两侧缩进", async ({ page, request }) => {
  const file = await createDocumentFixture(request, "单段缩进");
  try {
    const { before, run, saved } = await setupAdjust(page, request, file.artifactId, ["甲段开头"]);
    await tab(page, "效率工具");
    await run("段落首行缩进两字符", "");
    const indented = await saved(1);
    expect(indented.blocks[0]!.presentation).toMatchObject({
      firstLineIndent: 2,
      indentStart: 0,
      indentEnd: 0,
      hangingIndent: 0,
    });
    expect(content(indented)).toEqual(content(before.model));
    await run("移除缩进");
    expect(await saved(2)).toEqual(before.model);
    await tab(page, "开始");
    await button(page, "撤销").click();
    expect(await saved(3)).toEqual(indented);
    paired(key("效率工具", ""), "段落首行缩进两字符", "单段四字，首行 2 字符，左右缩进均为 0");
    paired(key("效率工具", cleanup), "移除缩进", "单段移除后特殊格式为无，首行和左右均为 0");
  } finally {
    await deleteFixture(request, file);
  }
});

test("效率工具无选区清除四字粗体与居中样式", async ({ page, request }) => {
  const file = await createDocumentFixture(request, "清除样式");
  try {
    const { before, run, saved } = await setupAdjust(page, request, file.artifactId, ["甲段开头"], (ids) => [
      { type: "patchInlineRange", blockId: ids[0]!, range: { start: 0, end: 4 }, patch: { bold: true } },
      { type: "setBlockPresentation", blockId: ids[0]!, patch: { align: "center" } },
    ]);
    expect(content(before.model).runs[0]!.style.bold).toBe(true);
    await tab(page, "效率工具");
    await run("清除格式");
    const cleared = await saved(1);
    expect(content(cleared).text).toBe("甲段开头");
    expect(content(cleared).runs.some((run) => run.style.bold)).toBe(false);
    expect(cleared.blocks[0]!.presentation.align).toBe("justify");
    await tab(page, "开始");
    await button(page, "撤销").click();
    expect(await saved(2)).toEqual(before.model);
    paired(key("效率工具", cleanup), "清除格式", "单段粗体、居中，清除后恢复非粗体和两端对齐，保留 4 字");
  } finally {
    await deleteFixture(request, file);
  }
});

test("效率工具单段移除超链接，确认前不产生新版本", async ({ page, request }) => {
  const file = await createDocumentFixture(request, "单段移除链接");
  try {
    const { before, read, run, saved } = await setupAdjust(page, request, file.artifactId, ["甲段开头"], (ids) => [
      {
        type: "patchInlineRange",
        blockId: ids[0]!,
        range: { start: 0, end: 4 },
        patch: { link: { type: "external", url: "https://example.org/demo" } },
      },
    ]);
    await tab(page, "效率工具");
    const dialog = page.getByRole("dialog", { name: "移除超链接" });
    for (const action of ["取消", "确定"]) {
      await run("移除超链接");
      await expect(dialog).toContainText("在全文中检测到 1 处超链接，是否全部移除？");
      expect(await read()).toEqual(before);
      await dialog.getByRole("button", { name: action }).click();
      await expect(dialog).toBeHidden();
    }
    const cleared = await saved(1);
    expect(content(cleared).text).toBe("甲段开头");
    expect(content(cleared).runs.some((r) => r.style.link)).toBe(false);
    await run("移除超链接");
    await expect(page.getByText("当前没有可清除的超链接", { exact: true })).toBeVisible();
    expect((await read()).revision).toBe(before.revision + 1);
    await tab(page, "开始");
    await button(page, "撤销").click();
    expect(await saved(2)).toEqual(before.model);
    paired(key("效率工具", cleanup), "移除超链接", "1 处链接，取消后再次提示，确认后仅留下 4 字");
  } finally {
    await deleteFixture(request, file);
  }
});
