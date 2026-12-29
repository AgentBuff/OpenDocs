import { strToU8, zipSync } from "fflate";
import { select } from "../support/formattedDocument.js";
import {
  test,
  expect,
  type APIRequestContext,
  type Page,
} from "@playwright/test";
import {
  createDocumentFixture,
  deleteFixture,
  openDocument,
} from "../support/fixtures.js";
import { seed, snapshot } from "../support/documentCommands.js";
import { paired } from "../support/threeParagraphs.js";

const sample = ["项目概览", "本期工作", "交付清单"];
const gallery = "开始 · 更多段落样式";
const names = [
  "标题",
  "副标题",
  "不明显强调",
  "强调",
  "明显强调",
  "要点",
  "引用",
  "明显引用",
  "不明显参考",
  "明显参考",
  "书籍标题",
  "列表样式",
];
const levels = Array.from({ length: 9 }, (_, i) => "标题 " + (i + 1));
async function prepare(
  page: Page,
  request: APIRequestContext,
  id: string,
  lines = sample,
) {
  const { read, endpoint } = snapshot(request, id);
  const first = (await read()).model.blocks[0]!;
  await seed(request, id, [
    {
      type: "replaceBlockText",
      blockId: first.id,
      content: { text: lines[0]!, runs: [] },
    },
    ...lines.slice(1).map((text, i) => ({
      type: "insertBlock" as const,
      index: i + 1,
      block: { ...first, id: "p" + (i + 2), content: { text, runs: [] } },
    })),
  ]);
  await openDocument(page, id);
  const body = page.locator(".block-row__content");
  await expect(body).toHaveText(lines);
  const home = page.getByRole("tabpanel", { name: "开始", exact: true });
  const tool = (name: string) =>
    home.getByRole("button", { name, exact: true });
  const more = async (name: string) => {
    await tool("更多样式").click();
    await page
      .getByRole("menu", { name: "更多段落样式" })
      .getByRole("menuitem", { name, exact: true })
      .click();
  };
  const save = async (doIt: () => Promise<void>) => {
    const { revision } = await read();
    await doIt();
    await expect.poll(async () => (await read()).revision).toBe(revision + 1);
    return (await read()).model.blocks;
  };
  return { body, tool, read, more, save, endpoint };
}

for (const direct of [true, false]) {
  test(
    "三段样本逐项检查字号、字形、大纲和段落布局 · " +
      (direct ? "开始" : "更多段落样式"),
    async ({ page, request }) => {
      test.setTimeout(120000);
      await page.setViewportSize({ width: direct ? 1920 : 1280, height: 960 });
      const file = await createDocumentFixture(request, "快速样式三段");
      try {
        const { body, read, more, save, endpoint, tool } = await prepare(
          page,
          request,
          file.artifactId,
        );
        const original = (await read()).model.blocks;
        const middle = body.nth(1);
        for (const label of [
          ...(direct
            ? levels.slice(0, 5)
            : [
                ...levels,
                ...names.filter((n) => !/强调|参考|要点|书籍标题/.test(n)),
              ]),
          "正文",
          ...(direct
            ? []
            : names.filter((n) => /强调|参考|要点|书籍标题/.test(n))),
        ]) {
          await middle.click();
          await middle.press("Home");
          await middle.press("ArrowRight");
          await middle.press("ArrowRight");
          const character = /强调|参考|要点|书籍标题/.test(label);
          const snapshotBefore = await read();
          if (character) await more(label);
          const blocks = character
            ? (await read()).model.blocks
            : await save(() =>
                direct
                  ? page
                      .getByRole("option", { name: label, exact: true })
                      .click()
                  : more(label),
              );
          expect([blocks[0], blocks[2]]).toEqual([original[0], original[2]]);
          expect(blocks[1]!.content).toEqual(original[1]!.content);
          const level = levels.indexOf(label) + 1;
          const title = label === "标题" ? 1 : label === "副标题" ? 2 : 0;
          const bold = !!(
            level ||
            title ||
            ["要点", "明显参考", "书籍标题"].includes(label)
          );
          const italic = /强调|引用|书籍标题/.test(label);
          const pt =
            title === 1
              ? 24
              : title === 2
                ? 22
                : ([11, 18, 16, 14, 12][level] ?? 11);
          const line = level >= 5 ? 2 : 1;
          const inset = label === "明显引用";
          const left = inset ? 2.4 : label === "列表样式" ? 2 : 0;
          const right = inset ? 2.4 : 0;
          const before = inset ? 18 : label === "引用" ? 8 : 3;
          const after = inset ? 18 : 3;
          const align = title || /引用/.test(label) ? "center" : "justify";
          const p = blocks[1]!.presentation;
          expect(blocks[1]!.kind).toEqual(
            level ? { type: "heading", level } : { type: "paragraph" },
          );
          expect(p.outlineLevel ?? 0).toBe(title);
          expect(p).toMatchObject({
            align,
            lineHeight: line,
            firstLineIndent: 0,
            hangingIndent: 0,
          });
          for (const [actual, expected] of [
            [p.indentStart, left],
            [p.indentEnd, right],
            [p.spacingBefore, (before * 4) / 3],
            [p.spacingAfter, (after * 4) / 3],
          ] as const)
            expect(actual).toBeCloseTo(expected, 3);
          const css = await middle.evaluate((el) => {
            const s = getComputedStyle(el),
              row = getComputedStyle(el.closest(".block-row__body")!);
            return {
              size: parseFloat(s.fontSize) * 0.75,
              line: parseFloat(s.lineHeight) / parseFloat(s.fontSize),
              bold: Number(s.fontWeight) >= 600,
              italic: s.fontStyle === "italic",
              align: s.textAlign,
              left: parseFloat(row.marginLeft),
              right: parseFloat(row.marginRight),
              before: parseFloat(row.paddingTop),
              after: parseFloat(row.paddingBottom),
            };
          });
          if (character) {
            await expect(tool("加粗")).toHaveAttribute(
              "aria-pressed",
              String(bold),
            );
            await expect(tool("斜体")).toHaveAttribute(
              "aria-pressed",
              String(italic),
            );
            expect(css, label).toMatchObject({
              bold: false,
              italic: false,
              align,
            });
            expect(await read()).toEqual(snapshotBefore);
          } else expect(css, label).toMatchObject({ bold, italic, align });
          expect(css.size, label).toBeCloseTo(pt, 2);
          expect(css.line, label).toBeCloseTo(line, 2);
          expect(css.left).toBeCloseTo(left * 24, 2);
          expect(css.right).toBeCloseTo(right * 24, 2);
          expect(css.before).toBeCloseTo((before * 4) / 3, 2);
          expect(css.after).toBeCloseTo((after * 4) / 3, 2);
          const toc = (await (await request.get(endpoint + "/toc")).json()).data
            .items;
          expect(toc.map((it: { level: number }) => it.level)).toEqual(
            level || title ? [level || title] : [],
          );
          paired(
            label,
            "项目概览／本期工作／交付清单，中段 " +
              (character ? "光标输入预设，原文不变，" : "") +
              pt +
              " 磅" +
              (bold ? "加粗" : "") +
              (italic ? "斜体" : "") +
              "，" +
              (align === "center" ? "居中" : "两端对齐") +
              "，" +
              line +
              " 倍行距，段前后 " +
              before +
              "／" +
              after +
              " 磅" +
              (left
                ? "，左右缩进 " +
                  (left * 0.635).toFixed(2) +
                  "／" +
                  (right * 0.635).toFixed(2) +
                  " 厘米"
                : "") +
              "，" +
              (level || title ? "大纲 " + (level || title) + " 级" : "正文级"),
            direct ? "开始" : gallery,
          );
        }
        if (!direct)
          paired(
            "更多样式",
            "同一三段逐项套用 22 种样式，检查段落布局、目录和前后两段",
          );
        await page.reload();
        await expect(body).toHaveText(sample);
        expect((await read()).model.blocks).toEqual(original);
      } finally {
        await deleteFixture(request, file);
      }
    },
  );
}

test("只选项目两字点要点，标题仍作用于整段，撤销保留选区字形", async ({
  page,
  request,
}) => {
  const file = await createDocumentFixture(request, "局部要点");
  try {
    const { body, more, save, tool, read } = await prepare(
      page,
      request,
      file.artifactId,
    );
    const line = body.first();
    await line.click();
    await line.press("Home");
    await page.keyboard.press("Shift+ArrowRight");
    await page.keyboard.press("Shift+ArrowRight");
    await expect
      .poll(() => page.evaluate(() => getSelection()?.toString()))
      .toBe("项目");
    const before = (await read()).model.blocks;
    const after = await save(() => more("要点"));
    expect(after[0]!.content!.runs.filter((r) => r.style.bold)).toMatchObject([
      { start: 0, end: 2 },
    ]);
    expect(after[0]!.presentation).toEqual(before[0]!.presentation);
    expect(after.slice(1)).toEqual(before.slice(1));
    await expect(line.locator("[data-run-start='0']")).toHaveCSS(
      "font-weight",
      "700",
    );
    const titled = await save(() => more("标题"));
    expect(titled[0]!.presentation.outlineLevel).toBe(1);
    expect(await save(() => tool("撤销").click())).toEqual(after);
    await page.reload();
    await expect(body).toHaveText(sample);
    expect((await read()).model.blocks).toEqual(after);
  } finally {
    await deleteFixture(request, file);
  }
});

test("光标处预设书籍标题再选正文，只有新增 XYZ 为粗斜体，重开和 Word 回读保持范围", async ({
  page,
  request,
}) => {
  const file = await createDocumentFixture(request, "光标样式");
  try {
    const { body, more, read, endpoint, tool } = await prepare(
      page,
      request,
      file.artifactId,
    );
    const line = body.nth(1);
    const original = await read();
    await select(line, 2, 2);
    await more("书籍标题");
    await expect(line).toBeFocused();
    await expect(line).toHaveCSS("font-style", "normal");
    await expect(tool("加粗")).toHaveAttribute("aria-pressed", "true");
    await expect(tool("斜体")).toHaveAttribute("aria-pressed", "true");
    await page.getByRole("option", { name: "正文", exact: true }).click();
    expect(await read()).toEqual(original);
    await page.keyboard.type("XYZ");
    await expect(line).toHaveText("本期XYZ工作");
    await expect(line.locator("strong")).toHaveText("XYZ");
    await expect(line.locator("em")).toHaveText("XYZ");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    const check = (model: typeof original.model) => {
      const item = model.blocks.find((b) => b.content?.text === "本期XYZ工作")!;
      expect(item.presentation.namedStyle).toBeNull();
      expect(
        item.content!.runs.filter((r) => r.style.bold || r.style.italic),
      ).toMatchObject([
        { start: 2, end: 5, style: { bold: true, italic: true } },
      ]);
    };
    check((await read()).model);
    await page.reload();
    await expect(line.locator("strong")).toHaveText("XYZ");
    const docx = await request.get(endpoint + "/export/docx");
    expect(docx.ok()).toBe(true);
    const id = await importSample(request, await docx.body());
    try {
      check((await snapshot(request, id).read()).model);
    } finally {
      await deleteFixture(request, { artifactId: id, revision: 1 });
    }
  } finally {
    await deleteFixture(request, file);
  }
});

test("整段要点回正文保留加粗，强调替换前一字形，引用后回正文保留书籍标题，清除和撤销生效", async ({
  page,
  request,
}) => {
  const file = await createDocumentFixture(request, "切换样式");
  try {
    const { body, more, read, save, tool } = await prepare(
      page,
      request,
      file.artifactId,
    );
    const line = body.last();
    await select(line, 0, 4);
    const applied = await save(() => more("要点"));
    expect(applied[2]!.content!.runs).toMatchObject([
      { start: 0, end: 4, style: { bold: true, italic: false } },
    ]);
    await more("正文");
    await expect(line.locator("strong")).toHaveText("交付清单");
    const em = await save(() => more("强调"));
    expect(em[2]!.content!.runs).toMatchObject([
      { start: 0, end: 4, style: { bold: false, italic: true } },
    ]);
    await save(() => more("书籍标题"));
    await save(() => more("引用"));
    await expect(line).toHaveCSS("text-align", "center");
    const retained = await save(() => more("正文"));
    await expect(line).toHaveCSS("text-align", "justify");
    expect(retained[2]!.content!.runs).toMatchObject([
      { start: 0, end: 4, style: { bold: true, italic: true } },
    ]);
    const cleared = await save(() => tool("清除格式").click());
    expect(
      cleared[2]!.content!.runs.every((r) => !r.style.bold && !r.style.italic),
    ).toBeTruthy();
    expect(await save(() => tool("撤销").click())).toEqual(retained);
    expect((await read()).model.blocks.map((b) => b.content?.text)).toEqual(
      sample,
    );
  } finally {
    await deleteFixture(request, file);
  }
});

test("全文选择要点后返回正文，三段仍加粗，清除与撤销均只提交一次", async ({
  page,
  request,
}) => {
  const file = await createDocumentFixture(request, "全选要点");
  try {
    const { body, more, read, save, tool } = await prepare(
      page,
      request,
      file.artifactId,
    );
    const middle = body.nth(1);
    await select(middle, 2, 2);
    await more("书籍标题");
    await more("正文");
    await page.keyboard.type("XYZ");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await middle.press("ControlOrMeta+a");
    const applied = await save(() => more("要点"));
    const texts = ["项目概览", "本期XYZ工作", "交付清单"];
    expect(applied.map((b) => b.content?.text)).toEqual(texts);
    for (const b of applied) {
      expect(b.content!.runs.length).toBeGreaterThan(0);
      expect(
        b.content!.runs.every((r) => r.style.bold && !r.style.italic),
      ).toBeTruthy();
    }
    await more("正文");
    await expect(body.locator("strong")).toHaveText(texts);
    const cleared = await save(() => tool("清除格式").click());
    expect(
      cleared.every((b) =>
        b.content?.runs.every((r) => !r.style.bold && !r.style.italic),
      ),
    ).toBe(true);
    expect(await save(() => tool("撤销").click())).toEqual(applied);
    expect((await read()).model.blocks).toEqual(applied);
  } finally {
    await deleteFixture(request, file);
  }
});

test("从标题切到强调，恢复正文和所选斜体是一个可撤销的操作", async ({
  page,
  request,
}) => {
  const file = await createDocumentFixture(request, "标题切为强调");
  try {
    const { body, more, save, tool } = await prepare(
      page,
      request,
      file.artifactId,
    );
    const last = body.last();
    await select(last, 0, 4);
    const heading = await save(() => more("标题 1"));
    const em = await save(() => more("强调"));
    expect(em[2]).toMatchObject({
      kind: { type: "paragraph" },
      presentation: { namedStyle: null },
      content: {
        runs: [{ start: 0, end: 4, style: { italic: true, bold: false } }],
      },
    });
    await expect(last.locator("em")).toHaveText("交付清单");
    await expect(last).toHaveCSS("font-weight", "400");
    expect(await save(() => tool("撤销").click())).toEqual(heading);
  } finally {
    await deleteFixture(request, file);
  }
});

test("预设要点后移动光标取消预设，不污染别处和历史", async ({
  page,
  request,
}) => {
  const file = await createDocumentFixture(request, "光标移动");
  try {
    const { body, more, read, tool } = await prepare(
      page,
      request,
      file.artifactId,
    );
    const before = await read();
    await select(body.last(), 2, 2);
    await more("要点");
    await expect(tool("加粗")).toHaveAttribute("aria-pressed", "true");
    await page.keyboard.press("ArrowLeft");
    await expect(tool("加粗")).toHaveAttribute("aria-pressed", "false");
    expect(await read()).toEqual(before);
    await page.keyboard.insertText("新");
    await expect(body.last()).toHaveText("交新付清单");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    const { model } = await read();
    expect(
      model.blocks[2]!.content!.runs.every((r) => !r.style.bold),
    ).toBeTruthy();
  } finally {
    await deleteFixture(request, file);
  }
});

test("要点输入预设随引用和正文切换保留，原文不被加粗", async ({
  page,
  request,
}) => {
  const file = await createDocumentFixture(request, "引用中预设");
  try {
    const { body, read, more, save, tool } = await prepare(
      page,
      request,
      file.artifactId,
    );
    const line = body.first();
    await select(line, 2, 2);
    await more("要点");
    await save(() => more("引用"));
    await expect(line).toHaveCSS("text-align", "center");
    await expect(tool("加粗")).toHaveAttribute("aria-pressed", "true");
    await save(() => more("正文"));
    await expect(line).toHaveCSS("text-align", "justify");
    await expect(tool("加粗")).toHaveAttribute("aria-pressed", "true");
    await page.keyboard.insertText("中");
    await expect(line.locator("strong")).toHaveText("中");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    const content = (await read()).model.blocks[0]!.content!;
    expect(content.text).toBe("项目中概览");
    expect(content.runs.filter((r) => r.style.bold)).toMatchObject([
      { start: 2, end: 3 },
    ]);
  } finally {
    await deleteFixture(request, file);
  }
});

// Independent expectations from the four-run reference, not the editor catalog.
const mixedStyles = [
  {
    label: "不明显强调",
    color: "#404040",
    bold: false,
    italic: true,
    small: false,
    twips: 0,
  },
  {
    label: "明显强调",
    color: "#0F4761",
    bold: false,
    italic: true,
    small: false,
    twips: 0,
  },
  {
    label: "不明显参考",
    color: "#5A5A5A",
    bold: false,
    italic: false,
    small: true,
    twips: 0,
  },
  {
    label: "明显参考",
    color: "#0F4761",
    bold: true,
    italic: false,
    small: true,
    twips: 5,
  },
];
const mixedLines = mixedStyles.map(() => "前AaBb后");
type ProbeBlock = Awaited<
  ReturnType<ReturnType<typeof snapshot>["read"]>
>["model"]["blocks"][number];

function checkLatin(
  block: ProbeBlock,
  expected: (typeof mixedStyles)[number],
  direct = false,
) {
  const content = block.content!;
  expect(content.text).toBe("前AaBb后");
  const inner = content.runs.find((run) => run.start === 1 && run.end === 5);
  expect(inner, expected.label).toBeDefined();
  const attrs = inner!.style;
  expect(attrs.color?.toUpperCase()).toBe(expected.color);
  expect(attrs.bold).toBe(expected.bold);
  expect(attrs.italic).toBe(!direct && expected.italic);
  expect(attrs.fontCaps ?? null).toBe(expected.small ? "smallCaps" : null);
  expect(attrs.letterSpacing ?? 0).toBeCloseTo(
    direct ? 0 : expected.twips / 15,
    5,
  );
  for (const run of content.runs.filter((r) => r !== inner)) {
    expect(
      run.style.bold ||
        run.style.italic ||
        run.style.fontCaps ||
        run.style.letterSpacing,
    ).toBeFalsy();
    expect(run.style.color ?? "#000000").toBe("#000000");
  }
}

async function importSample(
  request: APIRequestContext,
  buffer: Buffer,
): Promise<string> {
  const imported = await request.post(
    "http://127.0.0.1:8788/api/artifacts/import",
    {
      multipart: {
        file: {
          name: "styles.docx",
          mimeType:
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
          buffer,
        },
      },
    },
  );
  expect(imported.ok(), await imported.text()).toBeTruthy();
  return (await imported.json()).id;
}

test("混排四行分别应用强调和参考，保留两端汉字，重开和 Word 回读保留字形、字距与颜色", async ({
  page,
  request,
}) => {
  const file = await createDocumentFixture(request, "四种字符样式");
  try {
    const { body, more, save, read, endpoint } = await prepare(
      page,
      request,
      file.artifactId,
      mixedLines,
    );
    for (const [index, style] of mixedStyles.entries()) {
      const row = body.nth(index);
      await select(row, 1, 5);
      const blocks = await save(() => more(style.label));
      checkLatin(blocks[index], style);
      await expect(row).toHaveText(mixedLines[index]);
      const css = await row.evaluate((el) => {
        const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
        for (let text = walker.nextNode(); text; text = walker.nextNode()) {
          if (text.textContent !== "AaBb") continue;
          const computed = getComputedStyle(text.parentElement!);
          return {
            caps: computed.fontVariantCaps,
            italic: computed.fontStyle,
            spacing: parseFloat(computed.letterSpacing) || 0,
          };
        }
        return null;
      });
      expect(css?.italic).toBe(style.italic ? "italic" : "normal");
      expect(css?.caps).toBe(style.small ? "small-caps" : "normal");
      expect(css?.spacing).toBeCloseTo(style.twips / 15, 4);
    }
    await page.reload();
    await expect(body).toHaveText(mixedLines);
    const saved = await read();
    const docx = await request.get(endpoint + "/export/docx");
    expect(docx.ok()).toBe(true);
    const id = await importSample(request, await docx.body());
    try {
      const copy = await snapshot(request, id).read();
      for (const [index, style] of mixedStyles.entries()) {
        checkLatin(saved.model.blocks[index], style);
        checkLatin(copy.model.blocks[index], style);
      }
    } finally {
      await deleteFixture(request, { artifactId: id, revision: 1 });
    }
  } finally {
    await deleteFixture(request, file);
  }
});

test("同一选区连续切换四种样式，替换加粗、小型大写、斜体、颜色和字距，撤销恢复上一步", async ({
  page,
  request,
}) => {
  const file = await createDocumentFixture(request, "连续切换样式");
  try {
    const { body, more, save, tool } = await prepare(
      page,
      request,
      file.artifactId,
      mixedLines,
    );
    await select(body.first(), 1, 5);
    for (const index of [0, 3, 1, 2, 0]) {
      const style = mixedStyles[index]!;
      checkLatin((await save(() => more(style.label)))[0], style);
    }
    checkLatin((await save(() => tool("撤销").click()))[0], mixedStyles[2]!);
  } finally {
    await deleteFixture(request, file);
  }
});

test("导入 Word 字符样式引用时直接格式优先，显式关闭斜体和零字距不影响颜色", async ({
  page,
  request,
}) => {
  const ns =
    ' xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const styles = mixedStyles
    .map(
      (style, i) =>
        '<w:style w:type="character" w:styleId="char' +
        i +
        '"><w:rPr>' +
        (style.bold ? "<w:b/>" : "") +
        (style.italic ? "<w:i/>" : "") +
        (style.small ? "<w:smallCaps/>" : "") +
        '<w:color w:val="' +
        style.color.slice(1) +
        '"/><w:spacing w:val="' +
        style.twips +
        '"/></w:rPr></w:style>',
    )
    .join("");
  const paragraphs = mixedStyles
    .map(
      (_, i) =>
        '<w:p><w:r><w:t>前</w:t></w:r><w:r><w:rPr><w:i w:val="0"/>' +
        '<w:rStyle w:val="char' +
        i +
        '"/><w:spacing w:val="0"/></w:rPr><w:t>AaBb</w:t></w:r><w:r><w:t>后</w:t></w:r></w:p>',
    )
    .join("");
  const id = await importSample(
    request,
    Buffer.from(
      zipSync({
        "word/styles.xml": strToU8(
          "<w:styles" + ns + ">" + styles + "</w:styles>",
        ),
        "word/document.xml": strToU8(
          "<w:document" +
            ns +
            "><w:body>" +
            paragraphs +
            "</w:body></w:document>",
        ),
      }),
    ),
  );
  try {
    await openDocument(page, id);
    const rows = page.locator(".block-row__content");
    await expect(rows).toHaveText(mixedLines);
    await expect(rows.locator("em")).toHaveCount(0);
    const copy = await snapshot(request, id).read();
    for (const [index, style] of mixedStyles.entries())
      checkLatin(copy.model.blocks[index], style, true);
  } finally {
    await deleteFixture(request, { artifactId: id, revision: 1 });
  }
});
