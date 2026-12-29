import { test as base, expect } from "@playwright/test";
import { seed, snapshot } from "../support/documentCommands.js";
import { createDocumentFixture, deleteFixture, openDocument } from "../support/fixtures.js";
import { checkedControl } from "../support/toolbarChecks.js";
import { select } from "../support/formattedDocument.js";

import { test, paired, text } from "../support/threeParagraphs.js";
const alignments = [
  ["左对齐", "left", false, "Shift+l", "L"],
  ["居中对齐", "center", false, "e", "E"],
  ["右对齐", "right", false, "Shift+r", "R"],
  ["分散对齐", "justify", true, "Shift+j", "D"],
  ["两端对齐", "justify", false, "j", "J"],
] as const;

base("空白文档正文默认两端对齐，回车继承，显式左对齐重载后保留", async ({ page, request }) => {
  const f = await createDocumentFixture(request, "新建段落默认对齐");
  try {
    await openDocument(page, f.artifactId);
    const { read } = snapshot(request, f.artifactId);
    const bodies = page.locator(".block-row__content");
    await bodies.first().click();
    await expect(
      page.getByRole("tabpanel", { name: "开始" }).getByRole("button", { name: "两端对齐", exact: true }),
    ).toHaveAttribute("aria-pressed", "true");
    await page.keyboard.insertText("第一段");
    await page.keyboard.press("Enter");
    await page.keyboard.insertText("第二段");
    const alignments = async () => (await read()).model.blocks.map((block) => block.presentation.align);
    await expect.poll(alignments).toEqual(["justify", "justify"]);
    await page.keyboard.press("ControlOrMeta+Shift+l");
    await page.keyboard.press("Enter");
    await page.keyboard.insertText("第三段");
    await expect.poll(alignments).toEqual(["justify", "left", "left"]);
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await page.reload();
    await expect(bodies).toHaveText(["第一段", "第二段", "第三段"]);
    await expect(bodies.first()).toHaveCSS("text-align", "justify");
    await expect(bodies.last()).toHaveCSS("text-align", "left");
  } finally {
    await deleteFixture(request, f);
  }
});

for (const path of ["专业栏", "主快捷键", "备用快捷键"] as const) {
  test(path + "逐项切换五种对齐，首段不变、跨段四字范围保留", async ({ doc, page }, info) => {
    for (const [name, align, wordBreak, key, backup] of alignments) {
      const ps =
        path === "专业栏"
          ? await doc.click(name)
          : await doc.press(path === "主快捷键" ? "ControlOrMeta+" + key : "Alt+Shift+Key" + backup);
      await doc.selected();
      for (const [i, p] of ps.entries()) {
        expect(p).toEqual({ ...doc.original.model.blocks[i + 1]!.presentation, align, wordBreak });
        await expect(doc.bodies.nth(i + 1)).toHaveCSS("text-align", align);
        await expect(doc.bodies.nth(i + 1)).toHaveCSS("text-align-last", wordBreak ? "justify" : "auto");
      }
      await expect(doc.tool(name)).toHaveAttribute("aria-pressed", "true");
      if (path === "专业栏") {
        await expect(doc.tool(name)).toHaveAttribute("aria-keyshortcuts", new RegExp(" Alt\\+Shift\\+" + backup + "$"));
        if (name === "居中对齐") checkedControl("文档", "开始", name);
        else paired(name, "跨段选中“中间”和“丙段”，点" + name + "后按钮选中，仍为 4/12 字");
        if (wordBreak)
          await info.attach("distribute.png", {
            body: await page.screenshot({ animations: "disabled" }),
            contentType: "image/png",
          });
      }
    }
    expect((await doc.press("ControlOrMeta+z")).every((p) => p.align === "justify" && p.wordBreak)).toBe(true);
    await doc.selected();
    expect((await doc.press("ControlOrMeta+Shift+z")).every((p) => p.align === "justify" && !p.wordBreak)).toBe(true);
    await doc.selected();
  });
}

test("工具栏和快捷键进退两字符，跨段保留首段、间距和原选四字", async ({ page, doc }, info) => {
  const mac = await page.evaluate(() => /Mac|iPhone|iPad/.test(navigator.platform));
  await expect(doc.tool("增加缩进")).toHaveAttribute("aria-keyshortcuts", mac ? "Control+Shift+M" : "Control+M");
  await expect(doc.tool("减少缩进")).toHaveAttribute("aria-keyshortcuts", mac ? "Meta+Shift+M" : "Control+Shift+M");
  const px = async (i: number) => doc.rows.nth(i).evaluate((el) => parseFloat(getComputedStyle(el).marginLeft));
  for (const [input, characters] of [
    ["增加缩进", 2],
    [mac ? "Control+Shift+m" : "Control+m", 4],
    ["减少缩进", 2],
    ["ControlOrMeta+Shift+m", 0],
  ] as const) {
    const ps = input.includes("+") ? await doc.press(input) : await doc.click(input);
    await doc.selected();
    for (const [i, p] of ps.entries()) {
      expect(p).toEqual({
        ...doc.original.model.blocks[i + 1]!.presentation,
        indentStart: expect.closeTo((characters * 11) / 18, 5),
      });
      expect(await px(i + 1)).toBeCloseTo((characters * 11 * 4) / 3, 2);
    }
    expect(await px(0)).toBe(0);
    await doc.dialog();
    await expect(doc.field("左侧单位")).toHaveValue("字符");
    await expect(doc.field("左侧")).toHaveValue(String(characters));
    if (characters === 4)
      await info.attach("indent.png", {
        body: await doc.panel.screenshot({ animations: "disabled" }),
        contentType: "image/png",
      });
    await doc.cancel();
    await doc.selected();
  }
  paired("增加缩进", "11 磅正文按按钮从零到两字符，键盘再到四字符，仍选择四字");
  paired("减少缩进", "四字符经按钮和键盘降到两字符、零，零处再次减少仍为零");
  await doc.tool("减少缩进").click();
  const undo = await doc.click("撤销");
  expect(undo.map((p) => p.indentStart)).toEqual([expect.closeTo(22 / 18, 5), expect.closeTo(22 / 18, 5)]);
  await page.reload();
  await expect(doc.bodies.nth(2)).toHaveText(text[2]!);
  expect(await px(2)).toBeCloseTo((22 * 4) / 3, 2);
});

test("半字符和负缩进，增加保留小数，减少最低到零", async ({ doc }) => {
  for (const [start, values] of [
    [1.5, [3.5, 1.5, 0]],
    [-1.5, [0]],
    [-3.5, [-1.5, 0.5]],
  ] as const) {
    await doc.dialog();
    await doc.field("左侧").fill(String(start));
    await doc.commit(() => doc.panel.getByRole("button", { name: "确定", exact: true }).click());
    let last: number = start;
    for (const chars of values) {
      await doc.selected();
      const ps = await doc.click(chars !== 0 && chars > last ? "增加缩进" : "减少缩进");
      expect(ps.map((p) => (p.indentStart * 18) / 11)).toEqual([expect.closeTo(chars, 5), expect.closeTo(chars, 5)]);
      last = chars;
    }
  }
});

test("六档行距逐项检查对话框、存储值和正文行高", async ({ doc, page }, info) => {
  for (const n of [1.15, 1.3, 1.5, 2, 3, 1]) {
    const name = n + " 倍行距";
    const ps = await doc.commit(async () => {
      await doc.tool("调整行距").click();
      await page.getByRole("menu", { name: "行距", exact: true }).getByRole("menuitem", { name, exact: true }).click();
    });
    await doc.selected();
    for (const [i, p] of ps.entries()) {
      expect(p.lineHeight).toBeCloseTo(n, 5);
      expect(
        await doc.bodies
          .nth(i + 1)
          .evaluate((el) => parseFloat(getComputedStyle(el).lineHeight) / parseFloat(getComputedStyle(el).fontSize)),
      ).toBeCloseTo(n, 2);
    }
    await doc.dialog();
    const mode = n === 1 ? "单倍行距" : [1.5, 2].includes(n) ? name : "多倍行距";
    await expect(doc.field("行距").locator("option:checked")).toHaveText(mode);
    await expect(doc.field("设置值")).toHaveValue(String(n));
    if (n === 1.3)
      await info.attach("line-height.png", {
        body: await doc.panel.screenshot({ animations: "disabled" }),
        contentType: "image/png",
      });
    await doc.cancel();
    await doc.selected();
    paired(name, "跨段四字，设置值 " + n + "，对话框显示" + mode, "开始 · 行距");
  }
  paired("调整行距", "依次应用 1.15、1.3、1.5、2、3、1 倍行距，回读段落面板和四字选区");
});

test("标题输入、段落对话框不改正文，逻辑全选逐段换算字号", async ({ doc, page, request }) => {
  const title = page.getByRole("textbox", { name: "文档标题" });
  await title.focus();
  await page.keyboard.press("Alt+Shift+KeyD");
  await page.keyboard.press("ControlOrMeta+Shift+m");
  expect(await doc.read()).toEqual(doc.original);
  await doc.span();
  await doc.dialog();
  await doc.field("左侧").focus();
  await page.keyboard.press("Alt+Shift+KeyR");
  await doc.cancel();
  expect(await doc.read()).toEqual(doc.original);
  await seed(request, doc.id, [
    { type: "patchInlineRange", blockId: "p2", range: { start: 0, end: 1 }, patch: { fontSize: 24 } },
  ]);
  await page.reload();
  await expect(doc.bodies.nth(1)).toHaveText(text[1]!);
  await select(doc.bodies.nth(1), 1, 1);
  const before = await doc.read();
  await page.keyboard.press("ControlOrMeta+a");
  await doc.tool("增加缩进").click();
  await expect.poll(async () => (await doc.read()).revision).toBe(before.revision + 1);
  expect((await doc.read()).model.blocks.map((b) => b.presentation.indentStart * 18)).toEqual([
    expect.closeTo(22, 5),
    expect.closeTo(48, 5),
    expect.closeTo(22, 5),
  ]);
});
