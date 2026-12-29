import {
  test as base,
  expect,
  type Page,
  type APIRequestContext,
} from "@playwright/test";
import { parseInlineStyle, type RichText } from "@open-office/schema/artifact";
import { seed, snapshot } from "../support/documentCommands.js";
import {
  createDocumentFixture,
  deleteFixture,
  openDocument,
} from "../support/fixtures.js";
import { select, expectUnderline } from "../support/formattedDocument.js";
import { checkedControl } from "../support/toolbarChecks.js";

const sample = "甲乙丙丁戊己庚辛";
const float = "划词快捷工具栏";
const lines = [
  ["单实线 ───────", "solid"],
  ["双下划线 ═══════", "double"],
  ["粗实线 ━━━━━━━", "thick"],
  ["点线 ·········", "dotted"],
  ["虚线 - - - - -", "dashed"],
  ["点划线 ─·─·─·─", "dotDash"],
  ["双点划线 ─··─··─", "dotDotDash"],
  ["波浪线 ～～～～", "wavy"],
] as const;

function paired(label: string, note: string, area = "开始") {
  checkedControl("文档", area, label);
  base.info().annotations.push({
    type: "toolbar-tencent-sample",
    description: JSON.stringify(["文档", area, label, "同样本 · " + note]),
  });
}
function at(text: RichText, offset: number) {
  return (
    text.runs.find((r) => r.start <= offset && offset < r.end)?.style ??
    parseInlineStyle(undefined)
  );
}
async function prepare(page: Page, request: APIRequestContext, id: string) {
  const { read } = snapshot(request, id);
  const block = (await read()).model.blocks[0]!;
  await seed(request, id, [
    {
      type: "replaceBlockText",
      blockId: block.id,
      content: { text: sample, runs: [] },
    },
  ]);
  await openDocument(page, id);
  const body = page.locator(".block-row__content").first();
  const home = page.getByRole("tabpanel", { name: "开始", exact: true });
  const floating = page.getByRole("toolbar", { name: float });
  const button = (name: string, bar = home) =>
    bar.getByRole("button", { name, exact: true });
  const press = (key: string) => page.keyboard.press(key);
  async function commit(action: () => Promise<unknown>) {
    const before = await read();
    await action();
    await expect
      .poll(async () => (await read()).revision)
      .toBe(before.revision + 1);
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    const result = (await read()).model.blocks[0]!.content!;
    expect(result.text).toBe(sample);
    return result;
  }
  const click = (label: string, bar = home) =>
    commit(() => button(label, bar).click());
  const line = (label: string, bar = home) =>
    commit(async () => {
      await button("下划线更多选项", bar).click();
      const menu = page.getByRole("menu", { name: "下划线样式" });
      await expect(menu.getByRole("menuitem")).toHaveCount(8);
      await menu.getByRole("menuitem", { name: label, exact: true }).click();
    });
  const keyboard = (key: string) => commit(() => press(key));
  const selected = (value: string) =>
    expect
      .poll(() => page.evaluate(() => getSelection()?.toString()))
      .toBe(value);
  await select(body, 1, 5);
  await selected("乙丙丁戊");
  return {
    read,
    body,
    home,
    floating,
    button,
    click,
    keyboard,
    selected,
    line,
    commit,
  };
}
const test = base.extend<{ doc: Awaited<ReturnType<typeof prepare>> }>({
  doc: async ({ page, request }, use) => {
    const file = await createDocumentFixture(request, "字符格式对照");
    try {
      await use(await prepare(page, request, file.artifactId));
    } finally {
      await deleteFixture(request, file);
    }
  },
});

test("开始栏叠加格式，键盘切换删除线和上下标，逐次撤销且原文不变", async ({
  page,
  doc,
}, info) => {
  const { click, keyboard, body, selected, button, commit, line } = doc;
  const check = async (text: RichText, style: Record<string, unknown>) => {
    await selected("乙丙丁戊");
    expect(text.runs.map((r) => [r.start, r.end])).toEqual([
      [0, 1],
      [1, 5],
      [5, 8],
    ]);
    expect(at(text, 0)).toMatchObject({
      italic: false,
      underline: false,
      strikethrough: false,
      verticalAlign: null,
    });
    expect(at(text, 7)).toEqual(at(text, 0));
    expect(at(text, 2)).toMatchObject(style);
  };
  await check(await click("斜体"), { italic: true });
  paired("斜体", "选乙丙丁戊四字倾斜，后续添加删除线与上下标时保留");
  await check(await click("删除线"), { italic: true, strikethrough: true });
  await check(await click("下划线"), {
    italic: true,
    strikethrough: true,
    underline: true,
  });
  await check(await line(lines[7][0]), { underlineStyle: "wavy" });
  await expectUnderline(body.locator("u"), "wavy");
  paired(
    lines[7][0],
    "第八项为波浪线，与倾斜和删除线并存",
    "开始 · 下划线样式",
  );
  const vertical = (name: string) =>
    commit(async () => {
      await button("上标下标").click();
      await page.getByRole("menuitem", { name, exact: true }).click();
    });
  const shared = {
    italic: true,
    underline: true,
    underlineStyle: "wavy",
    strikethrough: true,
  };
  await check(await vertical("上标 (X²)"), {
    ...shared,
    verticalAlign: "superscript",
  });
  await check(await vertical("下标 (X₂)"), {
    ...shared,
    verticalAlign: "subscript",
  });
  paired(
    "上标 (X²)",
    "乙丙丁戊切换为上标，仍可继续切换到下标",
    "开始 · 上标下标",
  );
  paired(
    "下标 (X₂)",
    "下标开启，字体设置显示上标关闭，倾斜和删除线保留",
    "开始 · 上标下标",
  );
  await check(await keyboard("ControlOrMeta+Shift+x"), {
    ...shared,
    strikethrough: false,
    verticalAlign: "subscript",
  });
  await check(await keyboard("ControlOrMeta+Shift+x"), {
    ...shared,
    verticalAlign: "subscript",
  });
  paired("删除线", "快捷键连续切换两次，四字选区及内容保持不变");
  const raised = await keyboard("ControlOrMeta+Shift+Period");
  await check(raised, { ...shared, verticalAlign: "superscript" });
  const lowered = await keyboard("ControlOrMeta+Shift+Comma");
  await check(lowered, { ...shared, verticalAlign: "subscript" });
  await info.attach("scripts.png", {
    body: await page.screenshot({ animations: "disabled" }),
    contentType: "image/png",
  });
  await check(await keyboard("ControlOrMeta+Shift+Comma"), {
    ...shared,
    verticalAlign: null,
  });
  expect(await click("撤销")).toEqual(lowered);
  expect(await click("撤销")).toEqual(raised);
  expect(await click("重做")).toEqual(lowered);
  await page.reload();
  await expect(body.locator("sub,[data-run-start='1']").first()).toHaveText(
    "乙丙丁戊",
  );
  paired("上标下标", "菜单与快捷键均可切换上下标，重复下标恢复基线");
});

test("下划线记住最近线型，跨选区、快捷键和划词菜单互通", async ({
  page,
  doc,
}, info) => {
  const { body, click, keyboard, floating, line, button, selected } = doc;
  await click("下划线");
  await line(lines[7][0]);
  const off = await keyboard("ControlOrMeta+u");
  expect(at(off, 2).underline).toBe(false);
  expect(at(off, 2).underlineStyle).toBeFalsy();
  expect(at(await keyboard("ControlOrMeta+u"), 2).underlineStyle).toBe("wavy");
  await select(body, 6, 8);
  const last = await click("下划线");
  expect(
    last.runs.map((r) => [r.start, r.end, r.style.underlineStyle ?? null]),
  ).toEqual([
    [0, 1, null],
    [1, 5, "wavy"],
    [5, 6, null],
    [6, 8, "wavy"],
  ]);
  paired(
    "下划线",
    "波浪线关闭重开后仍为波浪线，改选庚辛再点主按钮也沿用波浪线",
  );
  expect(at(await line(lines[1][0]), 6).underlineStyle).toBe("double");
  paired("下划线更多选项", "八个线型按顺序显示，依次使用波浪线和双线");
  paired(
    lines[1][0],
    "庚辛切换双线，另选甲按下划线快捷键得到双线",
    "开始 · 下划线样式",
  );
  await select(body, 0, 1);
  expect(at(await keyboard("ControlOrMeta+u"), 0).underlineStyle).toBe(
    "double",
  );
  await button("下划线更多选项", floating).click();
  const menu = page.getByRole("menu", { name: "下划线样式" });
  await expect(
    menu.getByRole("menuitem", { name: lines[1][0] }).locator("svg"),
  ).toHaveCount(1);
  await info.attach("lines.png", {
    body: await page.screenshot({ animations: "disabled" }),
    contentType: "image/png",
  });
  await page.keyboard.press("Escape");
  await expect(menu).toBeHidden();
  await selected("甲");
  const dotted = await line(lines[3][0], floating);
  expect([0, 1, 5, 6].map((i) => at(dotted, i).underlineStyle ?? null)).toEqual(
    ["dotted", "wavy", null, "double"],
  );
  await button("下划线更多选项").click();
  await expect(
    menu.getByRole("menuitem", { name: lines[3][0] }).locator("svg"),
  ).toHaveCount(1);
  await page.keyboard.press("Escape");
  paired("下划线更多选项", "划词菜单勾选双线，改点线后主栏同步勾选点线", float);
  paired(
    lines[3][0],
    "甲改为点线，乙丙丁戊保留波浪线，庚辛保留双线",
    float + " · 下划线样式",
  );
});
test("首字按磅增减，划词和开始栏共享字号及半磅选项", async ({
  page,
  doc,
}, info) => {
  const { body, click, keyboard, floating, home, commit, selected } = doc;
  await select(body, 0, 1);
  const size = async (text: RichText, expected: number) => {
    await selected("甲");
    expect(text.runs.map((r) => [r.start, r.end, r.style.fontSize])).toEqual([
      [0, 1, expected],
      [1, 8, null],
    ]);
    await expect
      .poll(() =>
        body
          .locator('[data-run-start="0"]')
          .first()
          .evaluate((el) => parseFloat(getComputedStyle(el).fontSize)),
      )
      .toBeCloseTo((expected * 4) / 3, 2);
  };
  const option = (name: string) =>
    commit(async () => {
      await home.getByRole("combobox", { name: "字号", exact: true }).click();
      await page
        .getByRole("listbox", { name: "字号", exact: true })
        .getByRole("option", { name, exact: true })
        .click();
    });
  await size(await click("增大字号"), 12);
  await size(await click("减小字号"), 11);
  await size(await click("减小字号", floating), 10);
  paired("减小字号", "首字由 11 磅减至 10 磅", float);
  await size(await click("增大字号", floating), 11);
  paired("增大字号", "首字由 10 磅恢复为 11 磅", float);
  await size(await keyboard("Alt+Period"), 12);
  await size(await keyboard("Alt+Period"), 13);
  await size(await keyboard("Alt+Comma"), 12);
  paired("减小字号", "开始栏从 12 减到 11 磅，快捷键从 13 减到 12 磅");
  await size(await option("10.5"), 10.5);
  await size(await click("增大字号"), 11.5);
  paired("10.5", "首字选择 10.5 后放大至 11.5 磅", "开始 · 字号");
  await size(await option("24"), 24);
  await size(await click("增大字号"), 25);
  paired("24", "首字选择 24 后放大至 25 磅", "开始 · 字号");
  paired("字号", "首字依次试用 10.5 磅和 24 磅，其他文字不变");
  paired("增大字号", "开始栏从 11 增至 12 磅，10.5 增至 11.5，24 增至 25");
  await info.attach("sizes.png", {
    body: await page.screenshot({ animations: "disabled" }),
    contentType: "image/png",
  });
  await size(await click("撤销"), 24);
  await size(await click("重做"), 25);
});

test("划词快捷工具栏的四种字形、颜色、高亮和清除格式保留两侧文字", async ({
  doc,
}) => {
  const { floating, click, selected } = doc;
  for (const [name, field] of [
    ["加粗", "bold"],
    ["斜体", "italic"],
    ["下划线", "underline"],
    ["删除线", "strikethrough"],
  ] as const) {
    const text = await click(name, floating);
    expect(text.runs.map((r) => [r.start, r.end, r.style[field]])).toEqual([
      [0, 1, false],
      [1, 5, true],
      [5, 8, false],
    ]);
    await selected("乙丙丁戊");
    checkedControl("文档", float, name);
  }
  for (const color of ["#e03131", "#1971c2", "#2f9e44", "#f08c00"]) {
    const name = "文字颜色 " + color;
    const text = await click(name, floating);
    expect(text.runs.map((r) => r.style.color?.toLowerCase() ?? null)).toEqual([
      null,
      color,
      null,
    ]);
    checkedControl("文档", float, name);
  }
  const text = await click("高亮底色", floating);
  expect(at(text, 1).highlight?.toLowerCase()).toBe("#fff2ac");
  checkedControl("文档", float, "高亮底色");
  const clear = await click("清除格式", floating);
  expect(
    clear.runs.every(
      (r) =>
        !r.style.color &&
        !r.style.highlight &&
        !r.style.bold &&
        !r.style.italic &&
        !r.style.underline &&
        !r.style.strikethrough,
    ),
  ).toBe(true);
  checkedControl("文档", float, "清除格式");
  expect(await click("撤销")).toEqual(text);
});

test("划词八种线型保留选区，缩窄窗口后菜单可见且可退出", async ({
  page,
  doc,
}, info) => {
  const { body, line, floating, selected, button, read } = doc;
  for (const [name, style] of lines) {
    const text = await line(name, floating);
    await selected("乙丙丁戊");
    expect(text.runs.map((r) => [r.start, r.end, r.style.underline])).toEqual([
      [0, 1, false],
      [1, 5, true],
      [5, 8, false],
    ]);
    expect(at(text, 2).underlineStyle ?? "solid").toBe(style);
    await expectUnderline(body.locator("u"), style);
    checkedControl("文档", float + " · 下划线样式", name);
  }
  const before = await read();
  await page.setViewportSize({ width: 390, height: 780 });
  await select(body, 1, 5);
  await expect(floating).toBeInViewport({ ratio: 0.99 });
  await expect(button("清除格式", floating)).toBeInViewport({ ratio: 0.99 });
  await button("下划线更多选项", floating).click();
  const menu = page.getByRole("menu", { name: "下划线样式" });
  await expect(menu).toBeInViewport({ ratio: 0.99 });
  await info.attach("narrow.png", {
    body: await page.screenshot({ animations: "disabled" }),
    contentType: "image/png",
  });
  await page.keyboard.press("Escape");
  await expect(menu).toBeHidden();
  expect(await read()).toEqual(before);
});

test("划词的文字链接和批注定位到原四字，批注不写入快照", async ({
  page,
  doc,
}) => {
  const { floating, button, body, commit, read } = doc;
  await button("添加文字链接", floating).click();
  const dialog = page.getByRole("dialog", { name: "文字超链接" });
  await dialog
    .getByLabel("链接地址", { exact: true })
    .fill("https://example.org/selection");
  const text = await commit(() =>
    dialog.getByRole("button", { name: "确定", exact: true }).click(),
  );
  expect(at(text, 1).link).toMatchObject({
    type: "external",
    url: "https://example.org/selection",
  });
  await expect(body.locator("a")).toHaveText("乙丙丁戊");
  checkedControl("文档", float, "添加文字链接");
  await select(body, 1, 5);
  const before = await read();
  await button("添加批注", floating).click();
  const panel = page.getByRole("complementary", { name: "文档审阅" });
  await expect(panel).toContainText("已选择1段“乙丙丁戊”");
  await panel.getByPlaceholder("评论内容，可使用 @用户ID").fill("核对四字");
  const sent = page.waitForResponse(
    (r) =>
      r.request().method() === "POST" &&
      new URL(r.url()).pathname.endsWith("/reviews"),
  );
  await panel.getByRole("button", { name: "添加评论", exact: true }).click();
  expect((await sent).ok()).toBe(true);
  await expect(panel).toContainText("核对四字");
  expect(await read()).toEqual(before);
  checkedControl("文档", float, "添加批注");
});

test("跨段与逻辑全选的删除线快捷键不能触发剪切，普通剪切仍可撤销", async ({
  page,
  doc,
  context,
}) => {
  await context.grantPermissions(["clipboard-read", "clipboard-write"]);
  const { body, read } = doc;
  await select(body, 4, 4);
  await page.keyboard.press("Enter");
  const all = page.locator(".block-row__content");
  await expect(all).toHaveCount(2);
  await expect.poll(async () => (await read()).model.blocks.length).toBe(2);
  const before = await read();
  const point = (i: number) =>
    all.nth(i).evaluate((el) => {
      const r = document.createRange();
      const n = document.createTreeWalker(el, NodeFilter.SHOW_TEXT).nextNode()!;
      r.setStart(n, 0);
      r.setEnd(n, 2);
      const b = r.getBoundingClientRect();
      return { x: b.right, y: b.top + b.height / 2 };
    });
  const a = await point(0),
    b = await point(1);
  await page.mouse.move(a.x, a.y);
  await page.mouse.down();
  await page.mouse.move(b.x, b.y, { steps: 12 });
  await page.mouse.up();
  await page.keyboard.press("ControlOrMeta+Shift+x");
  await expect
    .poll(async () => (await read()).revision)
    .toBe(before.revision + 1);
  const mixed = (await read()).model.blocks;
  expect(mixed.map((b) => b.content?.text)).toEqual(["甲乙丙丁", "戊己庚辛"]);
  expect(
    mixed.map((b) =>
      b
        .content!.runs.filter((r) => r.style.strikethrough)
        .map((r) => [r.start, r.end]),
    ),
  ).toEqual([[[2, 4]], [[0, 2]]]);
  await page.keyboard.press("ControlOrMeta+a");
  await page.keyboard.press("ControlOrMeta+Shift+x");
  await expect
    .poll(async () => (await read()).revision)
    .toBe(before.revision + 2);
  const whole = await read();
  expect(whole.model.blocks.map((b) => b.content!.text)).toEqual([
    "甲乙丙丁",
    "戊己庚辛",
  ]);
  expect(
    whole.model.blocks.map((b) =>
      b.content!.runs.map((r) => r.style.strikethrough),
    ),
  ).toEqual([[true], [true]]);
  await page.keyboard.press("ControlOrMeta+a");
  await page.keyboard.press("ControlOrMeta+x");
  await expect
    .poll(async () => (await read()).revision)
    .toBe(before.revision + 3);
  expect((await read()).model.blocks.map((b) => b.content?.text)).toEqual([""]);
  await doc.button("撤销").click();
  await expect.poll(async () => (await read()).model).toEqual(whole.model);
});
