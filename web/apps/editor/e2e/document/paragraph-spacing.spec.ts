import { expect, test, type Page } from "@playwright/test";
import { api, setup, select } from "../support/formattedDocument.js";
import { checkedControl } from "../support/toolbarChecks.js";
import { deleteFixture, openDocument } from "../support/fixtures.js";

const check = (name: string, area = "段落设置") =>
  checkedControl("文档", "开始 · " + area, name);
const settings = (page: Page) => {
  const panel = page.getByRole("dialog", { name: "段落", exact: true });
  const field = (name: string) => panel.getByLabel(name, { exact: true });
  return {
    panel,
    field,
    mode: field("行距"),
    amount: field("设置值"),
    apply: panel.getByRole("button", { name: "确定", exact: true }),
    tab: (name: string) => panel.getByRole("tab", { name, exact: true }),
  };
};

test("六种行距、五种尺寸单位、预览和越界拦截，取消不写入", async ({
  page,
  request,
}, info) => {
  const t = await setup(page, request);
  try {
    const before = await t.read();
    const { panel, field, mode, amount, apply } = settings(page);
    await t.button("段落设置").click();
    await expect(mode.locator("option")).toHaveText([
      "单倍行距",
      "1.5 倍行距",
      "2 倍行距",
      "最小值",
      "固定值",
      "多倍行距",
    ]);
    for (const m of ["1.5", "2", "1"]) {
      await mode.selectOption(m);
      await expect(amount).toHaveValue(m);
      await expect(amount).toHaveJSProperty("readOnly", true);
    }
    await mode.selectOption("exact");
    await expect(amount).toHaveValue("12");
    for (const [unit, n] of [
      ["英寸", "1"],
      ["厘米", "2.54"],
      ["毫米", "25.4"],
      ["字符", "6"],
      ["磅", "72"],
    ]) {
      await field("设置值单位").selectOption(unit);
      if (unit === "英寸") await amount.fill(n);
      await expect(amount).toHaveValue(n);
      await expect(panel.locator("[data-preview-paragraph]")).toHaveCSS(
        "line-height",
        "96px",
      );
    }
    for (const n of ["", "0", "-2", "1600"]) {
      await amount.fill(n);
      await expect(apply).toBeDisabled();
      await expect(panel.getByRole("alert")).toBeVisible();
    }
    await amount.fill("21");
    await field("特殊格式").selectOption("first");
    await expect(field("首行")).toHaveValue("2");
    await field("特殊格式").selectOption("hanging");
    await expect(field("首行")).toHaveValue("0");
    await expect(field("悬挂")).toHaveValue("2");
    await field("特殊格式").selectOption("none");
    await expect(field("悬挂")).toHaveValue("0");
    await field("左侧单位").selectOption("px");
    await field("左侧").fill("48");
    await field("右侧").fill("1");
    for (const name of ["首行", "悬挂", "段前", "段后", "右侧"]) {
      const unit = field(name + "单位");
      await unit.selectOption("磅");
      await field(name).fill("12");
      await unit.selectOption("px");
      await expect(field(name)).toHaveValue("16");
      await unit.selectOption("磅");
    }
    await expect(field("首行")).toHaveValue("0");
    await field("首行").fill("12");
    await expect(field("悬挂")).toHaveValue("0");
    await expect(panel.locator("[data-preview-paragraph]")).toHaveCSS(
      "padding-top",
      "16px",
    );
    await expect(panel.locator("[data-preview-paragraph]")).toHaveCSS(
      "margin-left",
      "48px",
    );
    await info.attach("paragraph.png", {
      body: await panel.screenshot(),
      contentType: "image/png",
    });
    await panel.getByRole("button", { name: "取消", exact: true }).click();
    await expect(panel).toBeHidden();
    expect(await t.read()).toEqual(before);
    for (const label of [
      "取消",
      "设置值单位",
      "特殊格式",
      "左侧",
      "首行",
      "右侧",
      "悬挂",
      "首行单位",
      "悬挂单位",
      "右侧单位",
      "段前单位",
      "段后单位",
    ])
      check(label);
    await select(t.body);
    await t.button("段落设置").click();
    await expect(mode).toHaveValue("1");
    await field("关闭段落设置").click();
    await expect(panel).toBeHidden();
    expect(await t.read()).toEqual(before);
    check("关闭段落设置");
    await select(t.body);
    await t.button("段落设置").click();
    await page.setViewportSize({ width: 375, height: 667 });
    await mode.selectOption("multiple");
    await amount.fill("10.1");
    await expect(apply).toBeDisabled();
    await amount.fill("1.375");
    expect(
      await panel.evaluate(
        (p) =>
          p.scrollWidth <= p.clientWidth &&
          Array.from(p.querySelectorAll("fieldset")).every(
            (e) => e.scrollWidth <= e.clientWidth + 1,
          ),
      ),
    ).toBe(true);
    await info.attach("paragraph-mobile.png", {
      body: await page.screenshot(),
      contentType: "image/png",
    });
    await page.keyboard.press("Escape");
    await expect(panel).toBeHidden();
    expect(await t.read()).toEqual(before);
  } finally {
    await t.remove();
  }
});

for (const [m, value, expected] of [
  ["atLeast", "24", { rule: "atLeast", twips: 480 }],
  ["exact", "18.25", { rule: "exact", twips: 365 }],
  ["multiple", "1.375", 1.375],
] as const) {
  test("保留行距并切回快捷倍数 " + m, async ({ page, request }) => {
    const t = await setup(page, request);
    try {
      const { panel, mode, amount, apply } = settings(page);
      await t.button("段落设置").click();
      await mode.selectOption(m);
      await amount.fill(value);
      const after = await t.transact(() => apply.click());
      expect(after.model.blocks[0].presentation.lineHeight).toEqual(expected);
      await page.reload();
      await select(t.body);
      await t.button("段落设置").click();
      await expect(mode).toHaveValue(m);
      await expect(amount).toHaveValue(value);
      await panel.getByRole("button", { name: "取消", exact: true }).click();
      await select(t.body);
      await t.button("调整行距").click();
      const next = await t.transact(() =>
        page.getByRole("menuitem", { name: "1.3 倍行距", exact: true }).click(),
      );
      expect(next.model.blocks[0].presentation.lineHeight).toBe(1.3);
      const undo = await t.transact(() =>
        page.getByRole("button", { name: "撤销", exact: true }).click(),
      );
      expect(undo.model).toEqual(after.model);
      for (const label of ["行距", "设置值", "确定"]) check(label);
    } finally {
      await t.remove();
    }
  });
}

test("多段设置保留选区外内容，同样式间距、分页、中文版式与 DOCX 往返", async ({
  page,
  request,
}, info) => {
  const t = await setup(page, request);
  try {
    const rows = page.locator(".block-row__content");
    await page.keyboard.press("ArrowRight");
    await page.keyboard.press("ControlOrMeta+ArrowRight");
    for (const line of [
      "行距测试 ABC123 中文排版示例。".repeat(4),
      "下一段保持原始样式。",
    ]) {
      await page.keyboard.press("Enter");
      await page.keyboard.insertText(line);
    }
    await expect
      .poll(async () => (await t.read()).model.blocks.at(-1)?.content?.text)
      .toBe("下一段保持原始样式。");
    const before = await t.read();
    await rows.first().focus();
    await rows.evaluateAll((els) => {
      const text = (e: Element) =>
        document.createTreeWalker(e, NodeFilter.SHOW_TEXT).nextNode()!;
      window.getSelection()!.setBaseAndExtent(text(els[1]), 3, text(els[0]), 1);
      document.dispatchEvent(new Event("selectionchange"));
    });
    const { panel, mode, field, amount, tab, apply } = settings(page);
    await t.button("段落设置").click();
    await field("对齐方式").click();
    await page.getByRole("option", { name: "居中对齐", exact: true }).click();
    await mode.selectOption("exact");
    await amount.fill("21");
    await field("段前单位").selectOption("磅");
    await field("段前").fill("9");
    await field("段后单位").selectOption("px");
    await field("段后").fill("8");
    const same = "不要在相同样式的段落间增加间距";
    await field(same).check();
    const paging = ["孤行控制", "与下段同页", "段中不分页", "段前分页"];
    const cjk = [
      "按中文习惯控制首尾字符",
      "允许西文在单词中间换行",
      "自动调整中文与西文的间距",
      "自动调整中文与数字的间距",
      "中文断行",
    ];
    await tab("换行和分页").click();
    for (const name of paging) await field(name).check();
    await info.attach("breaks.png", {
      body: await panel.screenshot(),
      contentType: "image/png",
    });
    await tab("中文版式").click();
    for (const name of cjk) await field(name).click();
    await expect(field("中文断行")).toBeChecked();
    await field("中文断行").uncheck();
    await info.attach("cjk.png", {
      body: await panel.screenshot(),
      contentType: "image/png",
    });
    await tab("缩进和间距").click();
    await expect(amount).toHaveValue("21");
    const after = await t.transact(() => apply.click());
    const expected = {
      lineHeight: { rule: "exact", twips: 420 },
      spacingBefore: 12,
      spacingAfter: 8,
      contextualSpacing: true,
      keepLines: true,
      keepNext: true,
      widowControl: true,
      pageBreakBefore: true,
      kinsoku: false,
      wrapLatin: true,
      autoSpaceLatin: false,
      autoSpaceDigits: false,
      align: "center",
    };
    for (const b of after.model.blocks.slice(0, 2))
      expect(b.presentation).toMatchObject(expected);
    expect(after.model.blocks[2]).toEqual(before.model.blocks[2]);
    await expect(rows.nth(1)).toHaveCSS("line-height", "28px");
    await expect(rows.nth(1)).toHaveCSS("word-break", "break-all");
    await expect(rows.nth(1)).toHaveCSS("line-break", "loose");
    const body = page.locator(".block-row__body");
    await expect(body.first()).toHaveCSS("padding-top", "12px");
    await expect(body.first()).toHaveCSS("padding-bottom", "0px");
    await expect(body.nth(1)).toHaveCSS("padding-top", "0px");
    await expect(rows.nth(1)).toHaveCSS("break-after", "avoid");
    const undo = await t.transact(() =>
      page.getByRole("button", { name: "撤销", exact: true }).click(),
    );
    expect(undo.model).toEqual(before.model);
    await t.transact(() =>
      page.getByRole("button", { name: "重做", exact: true }).click(),
    );
    await page.reload();
    await expect(rows.nth(1)).toHaveCSS("line-height", "28px");
    await info.attach("paragraph-body.png", {
      body: await page.locator(".block-editor__page-body").first().screenshot(),
      contentType: "image/png",
    });
    for (const name of [
      "段前",
      "段后",
      "对齐方式",
      "换行和分页",
      "中文版式",
      "缩进和间距",
      same,
    ])
      check(name);
    for (const name of paging) check(name, "换行和分页");
    for (const name of cjk) check(name, "中文版式");
    await page.getByRole("button", { name: "分页预览", exact: true }).click();
    const print = page
      .getByRole("dialog", { name: "分页预览" })
      .locator(".document-preview__paper p")
      .first();
    await expect(print).toHaveCSS("line-height", "28px");
    await expect(print).toHaveAttribute("data-keep-next", "true");
    const buffer = await (await request.get(t.url + "/export/docx")).body();
    const mimeType =
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
    await info.attach("paragraph.docx", {
      body: buffer,
      contentType: mimeType,
    });
    const res = await request.post(api + "import", {
      multipart: { file: { name: "paragraph.docx", mimeType, buffer } },
    });
    expect(res.ok(), await res.text()).toBeTruthy();
    const { id } = await res.json();
    try {
      const b = (await (await request.get(api + id + "/snapshot")).json())
        .artifact.payload.data.blocks;
      for (const block of b.slice(0, 2))
        expect(block.presentation).toMatchObject(expected);
      await openDocument(page, id);
      await expect(rows.nth(1)).toHaveCSS("line-height", "28px");
    } finally {
      await deleteFixture(request, { artifactId: id, revision: 1 });
    }
  } finally {
    await t.remove();
  }
});

test("中文与西文、数字间距各自生效，不插入空格也不改变段落内容", async ({
  page,
  request,
}) => {
  const t = await setup(page, request);
  try {
    await t.body.focus();
    await page.keyboard.press("ControlOrMeta+ArrowRight");
    await t.transact(() => page.keyboard.insertText("第3版Testing混排"));
    const before = await t.read();
    const { panel, field, tab, apply } = settings(page);
    for (const [toggle, mode] of [
      ["自动调整中文与数字的间距", "latin"],
      ["自动调整中文与西文的间距", "digits"],
    ] as const) {
      await select(t.body);
      await t.button("段落设置").click();
      await tab("中文版式").click();
      await field(toggle).uncheck();
      const selector = '[data-autospace="' + mode + '"]';
      await expect(panel.locator(selector).first()).toBeVisible();
      const saved = await t.transact(() => apply.click());
      expect(saved.content).toEqual(before.content);
      await expect(t.body.locator(selector).first()).toBeVisible();
      await expect(t.body).toHaveText(before.content.text);
      await page.reload();
      await expect(t.body.locator(selector).first()).toBeVisible();
      const undo = await t.transact(() =>
        page.getByRole("button", { name: "撤销", exact: true }).click(),
      );
      expect(undo.model).toEqual(before.model);
    }
  } finally {
    await t.remove();
  }
});
