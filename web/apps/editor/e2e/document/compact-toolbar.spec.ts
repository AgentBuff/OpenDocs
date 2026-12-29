import quickStyles from "../../../../../shared/document-styles.json" with { type: "json" };
import { readFile } from "node:fs/promises";
import { expect, test, type Page } from "@playwright/test";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { api, sample, setup, select } from "../support/formattedDocument.js";
import { mediaPng } from "../support/mediaFixture.js";
import { deleteFixture } from "../support/fixtures.js";
import { checkedControl } from "../support/toolbarChecks.js";

test.describe.configure({ mode: "parallel" });

const check = (label: string, area = "简约") => checkedControl("文档", area, label);
const choose = async (page: Page, name: string, label: string) => {
  await page.locator(".editor__toolbar-bar").getByRole("combobox", { name, exact: true }).click();
  await page.getByRole("listbox", { name, exact: true }).getByRole("option", { name: label, exact: true }).click();
};

test("简约字符按钮、格式刷、撤销重做和清除格式保持选区边界", async ({ page, request }) => {
  const { body, button, commit, remove } = await setup(page, request, "简约");
  try {
    for (const [name, key, expected] of [
      ["加粗", "bold", true], ["斜体", "italic", true], ["下划线", "underline", true], ["删除线", "strikethrough", true],
      ["上标", "verticalAlign", "superscript"], ["下标", "verticalAlign", "subscript"],
      ["增大字号", "fontSize", 12], ["减小字号", "fontSize", 11],
    ] as const) {
      const text = await commit(() => button(name).click());
      expect(text.runs.map(run => [run.start, run.end, run.style[key] || null]), name)
        .toEqual([[0, 1, null], [1, 8, expected], [8, 9, null]]);
      check(name);
    }
    const brush = "格式刷（再次点击应用）";
    await button(brush).click();
    await select(body, 8, 9);
    const painted = await commit(() => button(brush).click());
    expect(painted.runs.at(-1)).toMatchObject({ start: 1, end: 9, style: {
      bold: true, italic: true, underline: true, strikethrough: true, verticalAlign: "subscript", fontSize: 11,
    } });
    check(brush);
    const undone = await commit(() => button("撤销").click());
    expect(undone.runs.map(r => r.style.bold)).toEqual([false, true, false]);
    check("撤销");
    expect(await commit(() => button("重做").click())).toEqual(painted);
    check("重做");
    await select(body, 1, 9);
    const cleared = await commit(() => button("清除格式").click());
    expect(cleared.text).toBe(sample);
    expect(cleared.runs.every(({style: r}) => !(r.bold || r.italic || r.underline || r.strikethrough || r.verticalAlign || r.fontSize))).toBe(true);
    check("清除格式");
  } finally { await remove(); }
});

test("简约逐项切换块样式且保留原文", async ({ page, request }) => {
  const { transact, body, remove } = await setup(page, request, "简约");
  try {
    for (const [label, kind] of [
      ...Array.from({ length: 9 }, (_, i) => ["标题 " + (i + 1), { type: "heading", level: i + 1 }] as const),
      ["引用块", { type: "quote" }], ["高亮块", { type: "callout" }], ["代码块", { type: "code" }],
      ["待办事项", { type: "todo" }], ["正文", { type: "paragraph" }],
    ] as const) {
      const { model } = await transact(() => choose(page, "块样式", label));
      expect(model.blocks).toHaveLength(1);
      expect(model.blocks[0]).toMatchObject({ kind, content: { text: sample } });
      check(label, "简约 · 块样式");
    }
    for (const { label, id, bold, italic, color, smallCaps, spacingTwips } of quickStyles) {
      await select(body,1,8);
      if (/强调|要点|参考|书籍标题/.test(label)) {
        const { content,model } = await transact(() => choose(page, "块样式", label));
        expect(content.text).toBe(sample);
        expect(model.blocks[0].presentation.namedStyle).toBeNull();
        const run = content.runs.find(r => r.start === 1 && r.end === 8);
        expect(run?.style).toMatchObject({bold:!!bold,italic:!!italic});
        expect(run?.style.color?.toLowerCase()).toBe(color?.toLowerCase());
        expect(run?.style.fontCaps ?? null).toBe(smallCaps?"smallCaps":null);
        expect(run?.style.letterSpacing ?? 0).toBeCloseTo((spacingTwips ?? 0)/15, 5);
        check(label,"简约 · 块样式");
        continue;
      }
      const { model } = await transact(() => choose(page, "块样式", label));
      expect(model.blocks[0]).toMatchObject({ kind: { type: "paragraph" }, presentation: { namedStyle: { name: id } }, content: { text: sample } });
      check(label, "简约 · 块样式");
    }
    await page.reload();
    await expect(body).toHaveText(sample);
    await expect(page.locator(".block-row__body")).toHaveCSS("margin-left", "48px");
    check("块样式");
  } finally { await remove(); }
});

test("简约对齐、行距、列表层级和待办均写入当前段落", async ({ page, request }) => {
  const { transact, button, remove } = await setup(page, request, "简约");
  try {
    for (const [label, key] of [["项目符号", "I"], ["编号列表", "U"], ["待办事项", "Y"]] as const) {
      await expect(button(label)).toHaveAttribute("aria-keyshortcuts", new RegExp("(Meta|Control)\\+Shift\\+" + key + " Alt\\+Shift\\+" + key));
    }
    for (const [name, expected] of [
      ["居中对齐", { align: "center" }], ["右对齐", { align: "right" }], ["分散对齐", { align: "justify", wordBreak: true }],
      ["两端对齐", { align: "justify", wordBreak: false }], ["左对齐", { align: "left" }],
      ["项目符号", { list: { kind: "bullet", level: 0 } }], ["编号列表", { list: { kind: "ordered", level: 0 } }],
      ["增加缩进", { indentStart: 1, list: { level: 1 } }], ["减少缩进", { indentStart: 0, list: { level: 0 } }],
    ] as const) {
      const { model } = await transact(() => button(name).click());
      expect(model.blocks[0]!.presentation, name).toMatchObject(expected);
      if ("align" in expected) {
        await expect(button(name)).toHaveAttribute("aria-pressed", "true");
        await expect(button(name === "分散对齐" ? "两端对齐" : "分散对齐")).toHaveAttribute("aria-pressed", "false");
      }
      check(name);
    }
    for (const value of [1.15, 1.3, 1.5, 1.75, 2, 2.5, 3, 1]) {
      const { model } = await transact(() => choose(page, "行距", String(value)));
      expect(model.blocks[0]!.presentation.lineHeight).toBe(value);
      check(String(value), "简约 · 行距");
    }
    check("行距");
    const { model } = await transact(() => button("待办事项").click());
    expect(model.blocks[0]).toMatchObject({ kind: { type: "todo" }, content: { text: sample }, presentation: { list: null } });
    check("待办事项");
  } finally { await remove(); }
});

async function menu(page: Page, name: string) {
  await page.locator(".editor__toolbar-bar").getByRole("button", { name: "菜单", exact: true }).click();
  await page.getByRole("menu", { name: "功能菜单" }).getByRole("menuitem", { name, exact: true }).click();
}

for (const fromMenu of [false, true]) {
  const area = fromMenu ? "简约菜单" : "简约";
  test(area + "文字链接、书签、页眉和纸张方向持久化", async ({ page, request }) => {
    const { body, button, transact, remove } = await setup(page, request, "简约");
    const run = (label: string) => fromMenu ? menu(page, label) : button(label).click();
    try {
      const link = fromMenu ? "文字链接 (⌘K)" : "文字链接";
      await run(link);
      const dialog = page.getByRole("dialog", { name: "文字超链接" });
      await dialog.getByLabel("链接地址", { exact: true }).fill("https://example.org/agentbuff");
      const linked = await transact(() => dialog.getByRole("button", { name: "确定", exact: true }).click());
      expect(linked.content.runs.filter(r => r.style.link).map(r => [r.start, r.end])).toEqual([[1, 8]]);
      await expect(body.locator("a")).toHaveText("🙂字符测试AB");
      check(link, area);
      const refs = fromMenu ? "书签、题注与引用" : "书签与引用";
      await run(refs);
      const panel = page.getByRole("complementary", { name: "书签与引用" });
      await panel.getByLabel("书签名称", { exact: true }).fill("重点段落");
      const marked = await transact(() => panel.getByRole("button", { name: "添加书签", exact: true }).click());
      expect(marked.model.references.bookmarks).toMatchObject([{ name: "重点段落", blockId: marked.model.root[0] }]);
      check(refs, area);
      const header = fromMenu ? "页眉页脚与注释" : "页眉与注释";
      await run(header);
      const section = page.getByRole("complementary", { name: "页眉页脚与注释" });
      await section.getByLabel("页眉内容").fill("季度报告");
      const updated = await transact(() => section.getByRole("button", { name: "应用到当前节" }).click());
      expect(updated.model.pageSemantics.sections).toHaveLength(1);
      await expect(page.locator(".block-editor__header")).toContainText("季度报告");
      check(header, area);
      await section.getByLabel("关闭页眉页脚与注释").click();
      await run("页面设置");
      await page.getByRole("combobox", { name: "纸张方向" }).click();
      const changed = await transact(() => page.getByRole("option", { name: "横向" }).click());
      const paper = changed.model.pageSetup!;
      expect(paper.width).toBeGreaterThan(paper.height);
      await page.reload();
      await expect(body.locator("a")).toHaveAttribute("href", "https://example.org/agentbuff");
      await expect(page.locator(".block-editor__header")).toContainText("季度报告");
      await run("页面设置");
      await expect(page.getByRole("combobox", { name: "纸张方向" })).toContainText("横向");
      check("页面设置", area);
    } finally { await remove(); }
  });

  test(area + "查找定位和下载 Word 回读", async ({ page, request }) => {
    const { button, read, remove } = await setup(page, request, "简约");
    const run = (label: string) => fromMenu ? menu(page, label) : button(label).click();
    try {
      const before = await read();
      const find = fromMenu ? "查找和替换 (⌘F)" : "查找";
      await run(find);
      await page.getByRole("searchbox", { name: "查找内容" }).fill("字符");
      await expect(page.locator(".document-find output")).toHaveText("1/1");
      await page.getByRole("button", { name: "下一个匹配" }).click();
      await expect.poll(() => page.evaluate(() => String(window.getSelection()))).toBe("字符");
      await page.getByRole("button", { name: "关闭查找" }).click();
      check(find, area);
      const docx = fromMenu ? "导出 Word (.docx)" : "导出 DOCX";
      const [download] = await Promise.all([page.waitForEvent("download"), run(docx)]);
      expect(download.suggestedFilename()).toMatch(/\.docx$/);
      const buffer = await readFile(await download.path());
      const imported = await request.post(api + "import", { multipart: { file: {
        name: "简约.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", buffer,
      } } });
      expect(imported.ok(), await imported.text()).toBeTruthy();
      const copy = await imported.json() as { id: string };
      try {
        const { artifact } = await (await request.get(api + copy.id + "/snapshot")).json() as SnapshotEnvelope;
        if (artifact.payload.kind !== "document") throw new Error("文档类型错误");
        expect(artifact.payload.data.blocks[0]!.content!.text).toBe(sample);
      } finally { await deleteFixture(request, { artifactId: copy.id, revision: 1 }); }
      check(docx, area);
      if (fromMenu) {
        const md = "导出 Markdown (.md)";
        const [file] = await Promise.all([page.waitForEvent("download"), menu(page, md)]);
        expect(file.suggestedFilename()).toMatch(/\.md$/);
        expect(await readFile(await file.path(), "utf8")).toContain(sample);
        check(md, area);
      }
      expect(await read()).toEqual(before);
    } finally { await remove(); }
  });
}

test("简约立即保存并预览旧版本，保持当前内容", async ({ page, request }) => {
  const { body, button, read, transact, remove } = await setup(page, request, "简约");
  try {
    const before = await read();
    await expect(button("保存")).toBeDisabled();
    const latest = await transact(async () => {
      await body.fill("最新稿");
      await button("保存").click({ timeout: 3500 });
    });
    expect(latest.content.text).toBe("最新稿");
    await expect(button("保存")).toBeDisabled();
    check("保存");
    await button("历史版本").click();
    const history = page.getByRole("complementary", { name: "历史版本" });
    await history.getByRole("button", { name: new RegExp("^版本 " + before.revision + " ") }).click();
    await expect(history.getByRole("article", { name: "版本 " + before.revision + " 预览" })).toContainText(sample);
    await expect(body).toHaveText("最新稿");
    expect(await read()).toEqual(latest);
    check("历史版本");
  } finally { await remove(); }
});

test("切换工具栏保留原选区和最近用色，三个调色板相互独立", async ({ page, request }) => {
  const { button, read, commit, remove } = await setup(page, request, "简约");
  const palette = page.getByRole("menu", { name: "字体颜色选择" });
  const theme = (name: string) => palette.getByRole("menuitemradio", { name, exact: true }).click();
  try {
    await button("字体颜色更多选项").click();
    await commit(() => theme("主题色 4 #2865f0"));
    const blue = await read();
    await button("工具栏切换").click();
    await page.getByRole("menuitem", { name: "专业工具栏" }).click();
    const pro = page.getByRole("tabpanel", { name: "开始" });
    await pro.getByRole("button", { name: "字体颜色更多选项" }).click();
    await expect(palette.getByRole("menuitemradio", { name: "最近使用 #2865f0" })).toHaveAttribute("aria-checked", "true");
    expect(await read()).toEqual(blue);
    const green = await commit(() => theme("主题色 6 #2b9060"));
    expect(green.runs.map(r => [r.start, r.end, r.style.color])).toEqual([[0, 1, null], [1, 8, "#2b9060"], [8, 9, null]]);
    await page.getByRole("button", { name: "工具栏切换" }).click();
    await page.getByRole("menuitem", { name: "简约工具栏" }).click();
    await button("字体颜色更多选项").click();
    const recent = palette.getByRole("group", { name: "最近使用" }).getByRole("menuitemradio");
    await expect(recent).toHaveCount(2);
    await expect(recent.first()).toHaveAttribute("aria-label", "最近使用 #2b9060");
    expect(await commit(() => recent.last().click())).toEqual(blue.content);
    for (const name of ["底纹颜色", "文字高亮"]) {
      await button(name + "更多选项").click();
      await expect(page.getByRole("group", { name: "最近使用" }).getByRole("menuitemradio")).toHaveCount(0);
      await page.keyboard.press("Escape");
    }
    check("工具栏切换");
  } finally { await remove(); }
});

const insertCases = {
  插入引用: "quote", 插入高亮块: "callout", 引用块: "quote", 高亮内容块: "callout", 待办事项: "todo",
  代码块: "code", 分隔线: "divider", 在下方插入空白块: "paragraph", "分页符 (⌘Enter)": "paragraph",
  "数学公式 (LaTeX)": "oo.formula", 文档目录: "oo.toc", 倒计时: "oo.countdown",
  图片: "image", 附件: "attachment", 插入表格: "table", 链接块: "link", 符号与日期: "symbol",
  会议纪要: "template", 工作日报: "template", 项目里程碑: "template", 任务清单: "template", 工作计划: "template", 个人简历: "template",
};
const quickCases = {
  图片: "image", "本地文件 / 附件": "attachment", 插入表格: "table", "文字链接 (⌘K)": "inlineLink",
  引用块: "quote", 高亮块: "callout", 代码块: "code", 待办事项: "todo",
  "数学公式 (LaTeX)": "oo.formula", 文档目录: "oo.toc", 电子签名: "oo.signature", 倒计时: "oo.countdown",
  分隔线: "divider", 分页符: "paragraph",
};
for (const [area, cases] of [["快捷插入", quickCases], ["简约插入", insertCases]] as const) {
  for (const [name, kind] of Object.entries(cases)) {
    test(area + "与单次撤销 · " + name, async ({ page, request }) => {
      const quick = area === "快捷插入";
      const { button, transact, read, remove } = await setup(page, request, quick ? "开始" : "简约");
      const direct = name === "插入引用" || name === "插入高亮块";
      try {
        const before = await read();
        const { model, content } = await transact(async () => {
          if (direct) return button(name).click();
          await button(quick ? "插入菜单" : "插入内容").click();
          const chooser = ["image", "attachment"].includes(kind) ? page.waitForEvent("filechooser") : null;
          await page.getByRole("menu", { name: quick ? "快捷插入菜单" : "插入内容" }).getByRole("menuitem", { name, exact: true }).click();
          if (chooser) await (await chooser).setFiles(kind === "image"
            ? { name: "说明.png", mimeType: "image/png", buffer: mediaPng }
            : { name: "附录.txt", mimeType: "text/plain", buffer: Buffer.from("appendix") });
          if (kind === "table") await page.getByRole("gridcell", { name: "2行3列表格", exact: true }).click();
          if (kind === "symbol") await page.getByRole("button", { name: "Ω", exact: true }).click();
          if (kind === "link" || kind === "inlineLink") {
            const dialog = page.getByRole("dialog", { name: kind === "link" ? "插入链接卡片" : "文字超链接" });
            await dialog.getByLabel("链接地址").fill("https://example.org/demo");
            await dialog.getByRole("button", { name: "确定" }).click();
          }
        });
        const second = model.blocks.find(b => b.id === model.root[1]);
        if (kind === "symbol") expect(content.text).toBe("前Ω后");
        else if (kind === "inlineLink") {
          expect(content.text).toBe(sample);
          expect(content.runs.filter(r => r.style.link)).toMatchObject([{ start: 1, end: 8, style: { link: { type: "external", url: "https://example.org/demo" } } }]);
        } else if (kind === "image") {
          expect(model.root.map(id => {
            const block = model.blocks.find(b => b.id === id)!;
            return block.kind.type === "image" ? "image" : block.content?.text;
          })).toEqual(["前", "image", "后"]);
          expect(second?.data).toMatchObject({ type: "image", data: { assetId: expect.any(String) } });
        } else {
          expect(content).toEqual(before.content);
          if (kind === "template") {
            expect(model.root.length).toBeGreaterThan(3);
            expect(second?.kind.type).toBe("heading");
            expect(second?.content?.text).toContain(name);
          } else {
            expect(model.root).toHaveLength(2);
            expect(second?.kind).toMatchObject(kind.startsWith("oo.") ? { type: "extension", typeId: kind } : { type: kind });
            if (kind === "attachment") expect(second?.data).toMatchObject({ type: "attachment", data: { fileName: "附录.txt" } });
            if (kind === "link") expect(second?.data).toMatchObject({ type: "link", data: { url: "https://example.org/demo" } });
            if (kind === "paragraph") expect(second?.presentation.pageBreakBefore).toBe(name.startsWith("分页符"));
            if (kind === "table") {
              if (second?.data.type !== "table") throw new Error("表格缺失");
              expect(second.data.data.rows).toHaveLength(2);
              expect(second.data.data.columns).toHaveLength(3);
            }
          }
        }
        const restored = await transact(() => button("撤销").click());
        expect(restored.model.blocks).toEqual(before.model.blocks);
        expect(restored.model.root).toEqual(before.model.root);
        if (!direct && !quick) check("插入内容");
        check(name, direct ? "简约" : area);
      } finally { await remove(); }
    });
  }
}

const checkedMenu = (label: string) => check(label, "简约菜单");

test("简约菜单切换审阅、大纲、宽屏、专注及专业模式不写入文档", async ({ page, request }) => {
  const { read, remove } = await setup(page, request, "简约");
  try {
    const before = await read();
    await menu(page, "批注与审阅面板");
    await expect(page.getByRole("complementary", { name: "文档审阅" })).toBeVisible();
    await menu(page, "✓ 批注与审阅面板");
    await expect(page.getByRole("complementary", { name: "文档审阅" })).toBeHidden();
    checkedMenu("批注与审阅面板");
    const toc = page.getByRole("complementary", { name: "文档目录" });
    await expect(toc).toBeVisible();
    await menu(page, "✓ 显示左侧大纲");
    await expect(toc).toBeHidden();
    await menu(page, "显示左侧大纲");
    await expect(toc).toBeVisible();
    checkedMenu("✓ 显示左侧大纲");
    await menu(page, "切换 Web 宽屏版式");
    await expect(page.locator(".block-editor__stage--wide")).toBeVisible();
    await menu(page, "切换连页纸张版式");
    await expect(page.locator(".block-editor__stage--wide")).toHaveCount(0);
    checkedMenu("切换 Web 宽屏版式");
    await menu(page, "专注全屏模式");
    await expect(page.locator(".editor--focus-mode")).toBeVisible();
    await expect(toc).toBeHidden();
    await page.getByRole("button", { name: /^退出专注模式/ }).click();
    await expect(toc).toBeVisible();
    checkedMenu("专注全屏模式");
    await menu(page, "切换到专业工具栏");
    await expect(page.getByRole("tablist", { name: "专业功能区标签" })).toBeVisible();
    expect(await read()).toEqual(before);
    checkedMenu("切换到专业工具栏");
  } finally { await remove(); }
});

test("简约菜单显示字数与指南并能跨刷新关闭 Markdown 快捷输入", async ({ page, request }) => {
  const { body, button, read, remove } = await setup(page, request, "简约");
  try {
    const before = await read();
    await menu(page, "字数统计");
    const stats = page.getByRole("dialog", { name: "字数统计详情" });
    await expect(stats.locator("dt", { hasText: "字符数（计空格）" }).locator("..").locator("dd")).toHaveText("7/9");
    await page.keyboard.press("Escape");
    await expect(stats).toBeHidden();
    check("菜单");
    checkedMenu("字数统计");
    await menu(page, "快捷键指南 (⌘/)");
    const shortcuts = page.getByRole("dialog", { name: "快捷键与 Markdown 指南" });
    await expect(shortcuts).toContainText("撤销");
    await page.keyboard.press("Escape");
    await expect(shortcuts).toBeHidden();
    checkedMenu("快捷键指南 (⌘/)");
    await menu(page, "Markdown 快捷输入：已开启");
    await page.reload();
    await expect(body).toHaveText(sample);
    await button("菜单").click();
    await expect(page.getByRole("menuitem", { name: "Markdown 快捷输入：已关闭" })).toBeVisible();
    await page.keyboard.press("Escape");
    expect(await read()).toEqual(before);
    await body.fill("#");
    await page.keyboard.press("Space");
    await expect.poll(async () => (await read()).content.text.trim()).toBe("#");
    expect((await read()).model.blocks[0]!.kind.type).toBe("paragraph");
    checkedMenu("Markdown 快捷输入：已开启");
  } finally { await remove(); }
});

test("简约菜单演示、预览与打印向浏览器提交相同正文", async ({ page, request }) => {
  await page.addInitScript(() => {
    window.print = () => {
      document.documentElement.dataset.printedText = document.querySelector(".document-preview-print .document-preview__paper")?.textContent ?? "";
    };
  });
  const { read, remove } = await setup(page, request, "简约");
  try {
    const before = await read();
    await menu(page, "本地演示");
    const presentation = page.getByRole("dialog", { name: "文档演示模式" });
    await expect(presentation).toContainText("第 1 / 2 页");
    await presentation.press("ArrowRight");
    await expect(presentation).toContainText(sample);
    await presentation.press("Escape");
    await expect(presentation).toBeHidden();
    checkedMenu("本地演示");
    for (const name of ["分页预览", "打印 / 另存 PDF"]) {
      await menu(page, name);
      const preview = page.getByRole("dialog", { name: "分页预览" });
      await expect(preview.locator(".document-preview__paper").first()).toContainText(sample);
      if (name === "分页预览") await expect(page.locator("html")).not.toHaveAttribute("data-printed-text");
      else await expect(page.locator("html")).toHaveAttribute("data-printed-text", new RegExp(sample));
      await preview.getByRole("button", { name: "关闭", exact: true }).click();
      await expect(preview).toBeHidden();
      checkedMenu(name);
    }
    expect(await read()).toEqual(before);
  } finally { await remove(); }
});

test("简约窄屏可左右浏览操作栏，查找和工具栏切换一直可用", async ({ page, request }, info) => {
  const { button, toolbar, read, remove } = await setup(page, request, "简约");
  try {
    const before = await read();
    for (const width of [1440, 900, 390, 1680]) {
      await page.setViewportSize({ width, height: 880 });
      const row = toolbar.locator(".oo-toolbar__row");
      const left = button("向左滚动工具栏");
      const right = button("向右滚动工具栏");
      if (width <= 900) {
        await expect(right).toBeEnabled();
        await expect(left).toBeDisabled();
        for (let i = 0; i < 10 && await row.evaluate(el => el.scrollLeft + el.clientWidth < el.scrollWidth - 1); i++) {
          await right.click({ timeout: 2000 });
        }
        await expect(right).toBeDisabled();
        await expect(left).toBeEnabled();
        await expect(button("保存")).toBeInViewport({ ratio: 1 });
        await button("页面设置").click({ timeout: 4000 });
        await expect(page.getByRole("combobox", { name: "纸张方向" })).toBeVisible();
        await page.keyboard.press("Escape");
        for (let i = 0; i < 10 && await row.evaluate(el => el.scrollLeft > 1); i++) {
          await left.click({ timeout: 2000 });
        }
        await expect(left).toBeDisabled();
        await expect(button("菜单")).toBeInViewport({ ratio: 1 });
      } else {
        await expect(left).toHaveCount(0);
        await expect.poll(() => row.evaluate(el => el.scrollWidth - el.clientWidth)).toBe(0);
      }
      const size = toolbar.getByRole("combobox", { name: "字号" }).locator(".oo-toolbar-select__value");
      await expect.poll(() => size.evaluate(el => el.scrollWidth - el.clientWidth)).toBe(0);
      await toolbar.screenshot({ path: info.outputPath("compact-" + width + ".png") });
      await expect(button("查找")).toBeInViewport({ ratio: 1 });
      await expect(button("工具栏切换")).toBeInViewport({ ratio: 1 });
    }
    expect(await read()).toEqual(before);
    await choose(page, "字号", "10.5");
    const size = toolbar.getByRole("combobox", { name: "字号" }).locator(".oo-toolbar-select__value");
    await expect(size).toHaveText("五号");
    expect(await size.evaluate(el => el.scrollWidth - el.clientWidth)).toBe(0);
    await expect.poll(async () => (await read()).content.runs[1]?.style.fontSize).toBe(10.5);
  } finally { await remove(); }
});
