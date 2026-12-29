import { readFile } from "node:fs/promises";
import {
  test,
  expect,
  type Browser,
  type Page,
  type Locator,
} from "@playwright/test";
import { setup, select } from "../support/formattedDocument.js";
import { checkedControl } from "../support/toolbarChecks.js";
import { deleteFixture } from "../support/fixtures.js";
const check = (label: string, area = "段落设置 · 制表位") =>
  checkedControl("文档", area, label);
const units = ["磅", "英寸", "厘米", "毫米", "字符"];
const align = ["左", "居中", "右", "小数点对齐"];
const leaders = ["无", "------", "..............", "_______", "·······"];

async function open(page: Page) {
  await page
    .getByRole("tabpanel", { name: "开始", exact: true })
    .getByRole("button", { name: "段落设置", exact: true })
    .click();
  await page.getByRole("button", { name: "制表位", exact: true }).click();
  const panel = page.getByRole("dialog", { name: "制表位", exact: true });
  await expect(panel).toBeVisible();
  const field = (name: string) => panel.getByLabel(name, { exact: true });
  const button = (name: string) =>
    panel.getByRole("button", { name, exact: true });
  return {
    panel,
    field,
    button,
    pos: field("制表位位置"),
    unit: field("制表位位置单位"),
    interval: field("默认制表位"),
    intervalUnit: field("默认制表位单位"),
    radio: (name: string) => panel.getByRole("radio", { name, exact: true }),
    list: panel.locator("ul"),
    ok: button("确定"),
  };
}

async function replaceText(
  page: Page,
  t: Awaited<ReturnType<typeof setup>>,
  text: string,
) {
  await select(t.body, 0, Array.from((await t.read()).content.text).length);
  await t.transact(() => page.keyboard.insertText(text));
  await expect(t.body).toHaveJSProperty("textContent", text);
}

async function offlineHtml(
  browser: Browser,
  html: string,
  checkPage: (p: Locator) => Promise<void>,
) {
  const view = await browser.newPage({
    javaScriptEnabled: false,
    offline: true,
  });
  try {
    await view.setContent(html);
    await expect(view.locator("script")).toHaveCount(0);
    const paragraph = view.locator("article p").first();
    const selection = await paragraph.evaluate((p) => {
      const range = document.createRange();
      range.selectNodeContents(p);
      const selected = window.getSelection()!;
      selected.removeAllRanges();
      selected.addRange(range);
      const copied = selected.toString();
      selected.removeAllRanges();
      return copied;
    });
    expect(selection).toEqual(await paragraph.textContent());
    await checkPage(paragraph);
    await view.emulateMedia({ media: "print" });
    await checkPage(paragraph);
  } finally {
    await view.close();
  }
}

async function glyph(paragraph: Locator, char: string) {
  return paragraph.evaluate((node, char) => {
    const walker = document.createTreeWalker(node, NodeFilter.SHOW_TEXT);
    while (walker.nextNode()) {
      const index = walker.currentNode.textContent?.indexOf(char) ?? -1;
      if (index < 0) continue;
      const range = document.createRange();
      range.setStart(walker.currentNode, index);
      range.setEnd(walker.currentNode, index + 1);
      const rect = range.getBoundingClientRect();
      return {
        left: rect.left - node.getBoundingClientRect().left,
        right: rect.right - node.getBoundingClientRect().left,
      };
    }
    throw Error("未找到 " + char);
  }, char);
}

test("五种单位与对齐、引导符的草稿，添加、更新、移除、全部清除和取消", async ({
  page,
  request,
}, info) => {
  const t = await setup(page, request);
  try {
    const initial = await t.read();
    const f = await open(page);
    await expect(f.pos).toHaveValue("0");
    await expect(f.interval).toHaveValue("1.91");
    await expect(f.radio("左")).toBeChecked();
    await expect(f.radio("无")).toBeChecked();
    await f.pos.press("ArrowUp");
    await expect(f.pos).toHaveValue("0.5");
    await f.unit.selectOption("磅");
    await expect(f.pos).toHaveValue("5.5");
    await f.intervalUnit.selectOption("磅");
    await expect(f.interval).toHaveValue("21");
    await f.pos.fill("72");
    await f.interval.fill("72");
    for (const [select, input, area] of [
      [f.unit, f.pos, "制表位 · 位置单位"],
      [f.intervalUnit, f.interval, "制表位 · 默认单位"],
    ] as const) {
      await expect(select.locator("option")).toHaveText(units);
      for (const [i, unit] of units.entries()) {
        await select.selectOption(unit);
        await expect(input).toHaveValue(["72", "1", "2.54", "25.4", "6.55"][i]);
        check(unit, area);
      }
    }
    await f.unit.selectOption("磅");
    await f.intervalUnit.selectOption("磅");
    await f.interval.fill("0");
    await expect(f.ok).toBeDisabled();
    await f.interval.fill("21");
    await f.pos.fill("1585");
    await expect(f.ok).toBeDisabled();
    await f.pos.fill("5.5");
    await f.button("添加").click();
    await expect(f.list).toContainText("0.5 字符");
    await f.list.getByRole("button").first().click();
    await f.radio("右").check();
    await f.radio("------").check();
    await f.button("更新").click();
    await expect(f.list.locator("li")).toHaveCount(1);
    await expect(f.list).toContainText("右");
    await f.button("移除 0.5 字符").click();
    await expect(f.list).toContainText("尚未添加");
    for (const [i, name] of leaders.entries()) {
      await f.pos.fill(String(72 * (i + 1)));
      await f.radio(align[i % 4]).check();
      await f.radio(name).check();
      await f.button("添加").click();
      await expect(f.list.locator("li").last()).toContainText(name);
      check(name);
      check(align[i % 4]);
    }
    await f.list.getByRole("button").nth(6).click();
    await expect(f.radio("小数点对齐")).toBeChecked();
    await info.attach("tabs.png", {
      body: await f.panel.screenshot(),
      contentType: "image/png",
    });
    await f.button("全部清除").click();
    await expect(f.pos).toHaveValue("0");
    await expect(f.interval).toHaveValue("21");
    await f.button("取消").click();
    expect(await t.read()).toEqual(initial);
    await open(page);
    await expect(f.list).toContainText("尚未添加");
    await f.panel.locator("header button").click();
    await expect(f.panel).toBeHidden();
    check("制表位", "开始 · 段落设置");
    for (const label of [
      "制表位位置",
      "制表位位置单位",
      "默认制表位",
      "默认制表位单位",
      "添加",
      "全部清除",
      "取消",
      "关闭制表位",
    ])
      check(label);
    for (const label of ["更新", "选择 0.5 字符", "移除 0.5 字符"])
      check(label, "制表位 · 编辑位置");
  } finally {
    await t.remove();
  }
});

test("真实 Tab 字符在正文与分页预览中按左、中、右和小数点定位，保存和 DOCX 保留设置", async ({
  page,
  browser,
  request,
}, info) => {
  const t = await setup(page, request);
  const text = "名\tA\tBC\tDE\t73.45";
  try {
    await replaceText(page, t, text);
    const initial = await t.read();
    const f = await open(page);
    await f.unit.selectOption("磅");
    await f.intervalUnit.selectOption("磅");
    await f.interval.fill("30");
    for (const [i, name] of align.entries()) {
      await f.pos.fill(String([60, 144, 228, 324][i]));
      await f.radio(name).check();
      await f.radio(leaders[i + 1]).check();
      await f.button("添加").click();
    }
    const saved = await t.transact(() => f.ok.click());
    const stops = saved.model.blocks[0].presentation.tabStops;
    expect(stops?.map((s) => s.positionTwips)).toEqual([
      1200, 2880, 4560, 6480,
    ]);
    expect(saved.model.pageSemantics.defaultTabStopTwips).toBe(600);
    expect(saved.content.text).toBe(text);
    const verify = async (paragraph: Locator) => {
      await expect(
        paragraph.locator("[data-tab-align], .oo-tab-char"),
      ).toHaveCount(4);
      const xs = [
        (await glyph(paragraph, "A")).left,
        ((await glyph(paragraph, "B")).left +
          (await glyph(paragraph, "C")).right) /
          2,
        (await glyph(paragraph, "E")).right,
        (await glyph(paragraph, ".")).left,
      ];
      xs.forEach((x, i) =>
        expect(Math.abs(x - [80, 192, 304, 432][i])).toBeLessThan(1.5),
      );
      await expect(paragraph).toHaveJSProperty("textContent", text);
    };
    await verify(t.body);
    await info.attach("tabs-text.png", {
      body: await t.body.screenshot(),
      contentType: "image/png",
    });
    expect((await t.transact(() => t.button("撤销").click())).model).toEqual(
      initial.model,
    );
    expect((await t.transact(() => t.button("重做").click())).model).toEqual(
      saved.model,
    );
    await page.reload();
    await verify(t.body);
    const area = "转换与图片";
    await page.getByRole("tab", { name: area, exact: true }).click();
    const [image] = await Promise.all([
      page.waitForEvent("download"),
      page
        .getByRole("tabpanel", { name: area, exact: true })
        .getByRole("button", { name: "生成图片", exact: true })
        .click(),
    ]);
    const png = await readFile(await image.path());
    await info.attach("tabs-generated.png", {
      body: png,
      contentType: "image/png",
    });
    const ink = await page.evaluate(async (data) => {
      const image = new Image();
      image.src = "data:image/png;base64," + data;
      await image.decode();
      const canvas = document.createElement("canvas");
      canvas.width = image.width;
      canvas.height = image.height;
      const ctx = canvas.getContext("2d")!;
      ctx.drawImage(image, 0, 0);
      // 2x PNG, 64px left margin. Only inspect the body below the title.
      const {
        data: pixels,
        width,
        height,
      } = ctx.getImageData(128, 216, 960, 68);
      const columns = Array.from({ length: width }, (_, x) => {
        let count = 0;
        for (let y = 0; y < height; y++)
          if (pixels[4 * (y * width + x)]! < 160) count++;
        return count;
      });
      const dense = (start: number, end: number) =>
        columns.slice(start * 2, end * 2).filter((n) => n >= 6).length;
      const leaders = [
        [25, 70],
        [105, 165],
        [218, 270],
        [325, 400],
      ].map(
        ([a, b]) => columns.slice(a! * 2, b! * 2).filter((n) => n > 0).length,
      );
      return {
        leaders,
        letters: [
          dense(79, 94),
          dense(178, 205),
          dense(280, 306),
          dense(410, 460),
        ],
      };
    }, png.toString("base64"));
    for (const count of ink.letters) expect(count).toBeGreaterThan(3);
    for (const count of ink.leaders) expect(count).toBeGreaterThan(12);
    check("生成图片", area);
    await page.getByRole("tab", { name: "开始", exact: true }).click();
    await t.button("PDF转换").click();
    const [download] = await Promise.all([
      page.waitForEvent("download"),
      page
        .getByRole("menuitem", { name: "导出网页 (.html)", exact: true })
        .click(),
    ]);
    const html = await readFile(await download.path(), "utf8");
    await info.attach("tabs.html", {
      body: Buffer.from(html),
      contentType: "text/html",
    });
    await offlineHtml(browser, html, async (paragraph) => {
      await verify(paragraph);
      const lines = await paragraph.locator(".oo-leader").evaluateAll((nodes) =>
        nodes.map((n) => ({
          kind: n.classList[1],
          width: n.getBoundingClientRect().width,
          ink: getComputedStyle(n).backgroundImage,
        })),
      );
      expect(lines.map((line) => line.kind)).toEqual([
        "hyphen",
        "dot",
        "underscore",
        "middle-dot",
      ]);
      for (const line of lines) {
        expect(line.width).toBeGreaterThan(50);
        expect(line.ink).toContain("gradient");
      }
    });
    check("导出网页 (.html)", "PDF 转换");
    const bytes = await (await request.get(t.url + "/export/docx")).body();
    await info.attach("tabs.docx", {
      body: bytes,
      contentType:
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
    const url = "http://127.0.0.1:8788/api/artifacts";
    const imported = await request.post(url + "/import", {
      multipart: {
        file: {
          name: "tabs.docx",
          mimeType:
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
          buffer: bytes,
        },
      },
    });
    expect(imported.ok()).toBeTruthy();
    const { id } = await imported.json();
    try {
      const back = (
        await (await request.get(url + "/" + id + "/snapshot")).json()
      ).artifact.payload.data;
      expect(back.blocks[0].presentation.tabStops).toEqual(stops);
      expect(back.blocks[0].content.text).toBe(text);
      expect(back.pageSemantics.defaultTabStopTwips).toBe(600);
    } finally {
      await deleteFixture(request, { artifactId: id, revision: 1 });
    }
    await page.getByRole("tab", { name: "视图", exact: true }).click();
    await page
      .locator(".doc-ribbon__card")
      .getByRole("button", { name: "分页预览", exact: true })
      .click();
    await verify(
      page.locator(".document-preview__paper p[data-tab-layout]").first(),
    );
    check("确定");
  } finally {
    await t.remove();
  }
});

test("正文 Tab 插入、后续输入和自定义位置清除后恢复整篇默认间距", async ({
  page,
  browser,
  request,
}) => {
  const t = await setup(page, request);
  try {
    await replaceText(page, t, "甲乙");
    await select(t.body, 1, 1);
    const edited = await t.transact(() => page.keyboard.press("Tab"));
    expect(edited.content.text).toBe("甲\t乙");
    expect((await glyph(t.body, "乙")).left).toBeCloseTo(28, 0);
    const f = await open(page);
    await f.unit.selectOption("磅");
    await f.pos.fill("72");
    await f.intervalUnit.selectOption("磅");
    await f.interval.fill("36");
    await t.transact(() => f.ok.click());
    expect((await glyph(t.body, "乙")).left).toBeCloseTo(96, 0);
    await select(t.body, 2, 2);
    const typed = await t.transact(() => page.keyboard.insertText("丙"));
    expect(typed.content.runs.some((run) => run.style.highlight)).toBe(false);
    expect(typed.content.text).toBe("甲\t丙乙");
    expect((await glyph(t.body, "丙")).left).toBeCloseTo(96, 0);
    await open(page);
    await f.button("全部清除").click();
    const cleared = await t.transact(() => f.ok.click());
    expect(cleared.model.blocks[0].presentation.tabStops).toBeUndefined();
    expect(cleared.model.pageSemantics.defaultTabStopTwips).toBe(720);
    expect((await glyph(t.body, "丙")).left).toBeCloseTo(48, 0);
    await offlineHtml(
      browser,
      await (await request.get(t.url + "/export/html")).text(),
      async (p) => {
        await expect(p).toHaveJSProperty("textContent", "甲\t丙乙");
        expect((await glyph(p, "丙")).left).toBeCloseTo(48, 0);
      },
    );
  } finally {
    await t.remove();
  }
});

test("反向混选段落时只改默认间距保留各段位置，显式更新再统一并撤销", async ({
  page,
  request,
}) => {
  const t = await setup(page, request);
  try {
    await replaceText(page, t, "第一段第二段");
    await select(t.body, 3, 3);
    await t.transact(() => page.keyboard.press("Enter"));
    const rows = page.locator(".block-row__content");
    await expect(rows).toHaveText(["第一段", "第二段"]);
    await rows.first().click();
    const f = await open(page);
    await f.pos.fill("6");
    await f.radio("居中").check();
    const before = await t.transact(() => f.ok.click());
    const first = before.model.blocks[0].presentation.tabStops;
    expect(first).toEqual([
      { positionTwips: 1320, align: "center", leader: "none" },
    ]);
    expect(before.model.blocks[1].presentation.tabStops).toBeUndefined();

    async function inspectFirst() {
      await rows.first().focus();
      await rows.evaluateAll((els) => {
        const text = (e: Element) =>
          document.createTreeWalker(e, NodeFilter.SHOW_TEXT).nextNode()!;
        window
          .getSelection()!
          .setBaseAndExtent(text(els[1]), 2, text(els[0]), 1);
        document.dispatchEvent(new Event("selectionchange"));
      });
      await open(page);
      await expect(f.panel).toContainText("选区的制表位不同");
      await f.button("选择 6 字符").click();
      await expect(f.radio("居中")).toBeChecked();
    }
    await inspectFirst();
    await f.intervalUnit.selectOption("磅");
    await f.interval.fill("32");
    const intervalOnly = await t.transact(() => f.ok.click());
    expect(intervalOnly.model.pageSemantics.defaultTabStopTwips).toBe(640);
    expect(intervalOnly.model.blocks).toEqual(before.model.blocks);
    await inspectFirst();
    await f.radio("右").check();
    await f.button("更新").click();
    const both = await t.transact(() => f.ok.click());
    for (const block of both.model.blocks) {
      expect(block.presentation.tabStops).toEqual([
        { positionTwips: 1320, align: "right", leader: "none" },
      ]);
    }
    expect((await t.transact(() => t.button("撤销").click())).model).toEqual(
      intervalOnly.model,
    );
  } finally {
    await t.remove();
  }
});

test("独立网页按行重置位置，保留混排、空字段与越过小数后的默认制表间距", async ({
  page,
  browser,
  request,
}, info) => {
  const t = await setup(page, request);
  const text = "前🙂\tA\t73．45\tX\tY\n乙\t\t6.7\tZ";
  try {
    const initial = await t.read();
    const blockId = initial.model.blocks[0].id;
    const transactionId = crypto.randomUUID();
    const commands: import("@open-office/schema/artifact").DocumentCommand[] = [
      { type: "replaceBlockText", blockId, content: { text, runs: [] } },
      {
        type: "patchInlineRange",
        blockId,
        range: { start: 3, end: 7 },
        patch: { bold: true, fontSize: 14 },
      },
      { type: "setDefaultTabStop", twips: 600 },
      {
        type: "setBlockPresentation",
        blockId,
        patch: {
          tabStops: [
            { positionTwips: 1440, align: "center", leader: "none" },
            { positionTwips: 2880, align: "decimal", leader: "dot" },
          ],
        },
      },
    ];
    const response = await request.post(t.url + "/transactions", {
      headers: {
        "if-match": JSON.stringify(String(initial.revision)),
        "x-transaction-id": transactionId,
      },
      data: {
        protocolVersion: 1,
        artifactId: t.url.split("/").at(-1),
        baseRevision: initial.revision,
        transactionId,
        intentId: crypto.randomUUID(),
        actorId: "tab-test",
        origin: "local",
        commands: commands.map((payload) => ({
          commandId: crypto.randomUUID(),
          typeId: "document." + payload.type,
          payload,
        })),
      },
    });
    expect(response.ok(), await response.text()).toBeTruthy();
    const html = await (await request.get(t.url + "/export/html")).text();
    await info.attach("tabs-mixed.html", {
      body: Buffer.from(html),
      contentType: "text/html",
    });
    await offlineHtml(browser, html, async (p) => {
      await expect(p).toHaveJSProperty("textContent", text);
      await expect(p.locator("strong")).toHaveText(["A", "73"]);
      await expect(p.locator(".oo-leader.dot")).toHaveCount(2);
      const a = await glyph(p, "A");
      expect((a.left + a.right) / 2).toBeCloseTo(96, 0);
      for (const [char, x] of [
        ["．", 192],
        [".", 192],
        ["X", 240],
        ["Y", 280],
        ["Z", 240],
      ] as const)
        expect((await glyph(p, char)).left, char).toBeCloseTo(x, 0);
    });
    expect((await t.read()).revision).toBe(initial.revision + 1);
  } finally {
    await t.remove();
  }
});
