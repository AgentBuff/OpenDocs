import { test, expect, type Page } from "@playwright/test";
import { api, setup } from "../support/formattedDocument.js";
import { openDocument, deleteFixture } from "../support/fixtures.js";
import { outlineFixture } from "../support/outlineFixture.js";
import { checkedControl } from "../support/toolbarChecks.js";

function dialog(page: Page) {
  const panel = page.getByRole("dialog", { name: "段落", exact: true });
  const field = (name: string) => panel.getByLabel(name, { exact: true });
  const apply = panel.getByRole("button", { name: "确定", exact: true });
  const preview = panel.locator("[data-preview-paragraph]");
  return { panel, field, apply, preview };
}

test("左右负半字符、五种物理和字符单位、段距行数与自动回切，取消不落盘", async ({
  page,
  request,
}, info) => {
  const t = await setup(page, request);
  try {
    const original = await t.read();
    const { field, panel, preview, apply } = dialog(page);
    await t.button("段落设置").click();
    for (const side of ["左侧", "右侧"]) {
      const unit = field(side + "单位");
      await expect(unit.locator("option")).toHaveText([
        "磅",
        "英寸",
        "厘米",
        "毫米",
        "字符",
        "px",
      ]);
      await field(side).press("ArrowDown");
      await expect(field(side)).toHaveValue("-0.5");
      await unit.selectOption("磅");
      await expect(field(side)).toHaveValue("-5.5");
      await field(side).press("ArrowUp");
      await expect(field(side)).toHaveValue("-5");
      await field(side).fill("-72");
      for (const [name, value] of [
        ["英寸", "-1"],
        ["厘米", "-2.54"],
        ["毫米", "-25.4"],
        ["px", "-96"],
      ]) {
        await unit.selectOption(name);
        await expect(field(side)).toHaveValue(value);
      }
      await field(side).fill("-481");
      await expect(apply).toBeDisabled();
      await field(side).fill("-12");
      await expect(apply).toBeEnabled();
    }
    await expect(preview).toHaveCSS("margin-left", "-12px");
    await expect(preview).toHaveCSS("margin-right", "-12px");
    for (const name of ["段前", "段后"]) {
      const unit = field(name + "单位");
      await expect(unit.locator("option")).toHaveText([
        "磅",
        "英寸",
        "厘米",
        "毫米",
        "行",
        "自动",
        "px",
      ]);
      await expect(unit).toHaveValue("磅");
      await expect(field(name)).toHaveValue("3");
      await unit.selectOption("行");
      await expect(field(name)).toHaveValue("0.25");
      await field(name).press("ArrowUp");
      await expect(field(name)).toHaveValue("0.5");
      await field(name).fill("63");
      await expect(apply).toBeDisabled();
      await field(name).fill("0.75");
      await unit.selectOption("自动");
      await expect(field(name)).toBeDisabled();
      await expect(field(name)).toHaveValue("0");
      await unit.selectOption("磅");
      await expect(field(name)).toHaveValue("9");
    }
    await page.setViewportSize({ width: 375, height: 740 });
    await expect(panel).toBeVisible();
    expect(
      await panel.evaluate((el) => el.scrollWidth <= el.clientWidth + 1),
    ).toBe(true);
    await info.attach("measures-narrow.png", {
      body: await page.screenshot(),
      contentType: "image/png",
    });
    await panel.getByRole("button", { name: "取消", exact: true }).click();
    expect(await t.read()).toEqual(original);
    checkedControl("文档", "开始 · 段落设置", "左侧单位");
  } finally {
    await t.remove();
  }
});

test("分散对齐与有符号缩进、行和自动间距同步到编辑、预览、打印与 DOCX", async ({
  page,
  request,
}, info) => {
  const t = await outlineFixture(request);
  try {
    await openDocument(page, t.file.artifactId);
    const body = page.locator(".block-row__content").nth(3);
    const row = page.locator(".block-row__body").nth(3);
    await body.click();
    const before = await t.read();
    const show = () =>
      page.getByRole("button", { name: "段落设置", exact: true }).click();
    await show();
    const { field, panel, apply, preview } = dialog(page);
    await field("对齐方式").click();
    await page.getByRole("option", { name: "分散对齐", exact: true }).click();
    await expect(preview).toHaveCSS("text-align-last", "justify");
    await field("左侧单位").selectOption("磅");
    await field("左侧").fill("-9");
    await field("右侧单位").selectOption("磅");
    await field("右侧").fill("22.5");
    await field("段前单位").selectOption("行");
    await field("段前").fill("0.75");
    await field("段后单位").selectOption("自动");
    await info.attach("measures-panel.png", {
      body: await panel.screenshot(),
      contentType: "image/png",
    });
    await apply.click();
    await expect
      .poll(async () => (await t.read()).revision)
      .toBe(before.revision + 1);
    const expected = {
      align: "justify",
      wordBreak: true,
      indentStart: -0.5,
      indentEnd: 1.25,
      spacingBefore: { lineHundredths: 75 },
      spacingAfter: "auto",
    };
    const after = await t.read();
    expect(after.model.blocks[3].presentation).toMatchObject(expected);
    expect(after.model.blocks[3].content).toEqual(
      before.model.blocks[3].content,
    );
    expect(after.model.blocks[4]).toEqual(before.model.blocks[4]);
    await page.reload();
    await expect(body).toHaveCSS("text-align-last", "justify");
    await expect(row).toHaveCSS("margin-left", "-12px");
    await expect(row).toHaveCSS("margin-right", "30px");
    const lengths = await row.evaluate((el) => {
      const s = getComputedStyle(el);
      return [
        parseFloat(s.paddingTop) / parseFloat(s.lineHeight),
        parseFloat(s.paddingBottom) / parseFloat(s.fontSize),
      ];
    });
    expect(lengths[0]).toBeCloseTo(0.75, 2);
    expect(lengths[1]).toBeCloseTo(0.5, 2);
    await info.attach("measures-body.png", {
      body: await page.screenshot(),
      contentType: "image/png",
    });
    await body.click();
    await show();
    await expect(field("对齐方式")).toContainText("分散对齐");
    await expect(field("段前单位")).toHaveValue("行");
    await expect(field("段前")).toHaveValue("0.75");
    await expect(field("段后单位")).toHaveValue("自动");
    await expect(field("段后")).toBeDisabled();
    await field("对齐方式").click();
    await page.getByRole("option", { name: "两端对齐", exact: true }).click();
    await apply.click();
    await expect
      .poll(async () => (await t.read()).model.blocks[3].presentation.wordBreak)
      .toBe(false);
    await expect(body).toHaveCSS("text-align-last", "auto");
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(async () => (await t.read()).model).toEqual(after.model);

    const mimeType =
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
    const buffer = await (await request.get(t.url + "/export/docx")).body();
    await info.attach("measures.docx", { body: buffer, contentType: mimeType });
    const imported = await request.post(api + "import", {
      multipart: { file: { name: "measures.docx", mimeType, buffer } },
    });
    expect(imported.ok(), await imported.text()).toBeTruthy();
    const { id } = await imported.json();
    try {
      const blocks = (await (await request.get(api + id + "/snapshot")).json())
        .artifact.payload.data.blocks;
      expect(blocks[3].presentation).toMatchObject(expected);
    } finally {
      await deleteFixture(request, { artifactId: id, revision: 1 });
    }
    await page.getByRole("tab", { name: "视图", exact: true }).click();
    await page
      .locator(".doc-ribbon__card")
      .getByRole("button", { name: "分页预览", exact: true })
      .click();
    const view = page.getByRole("dialog", { name: "分页预览" });
    const paragraph = view.locator(
      '.document-preview__paper [data-block-id="walk-2"]',
    );
    await expect(paragraph).toHaveCSS("margin-left", "-12px");
    await expect(paragraph).toHaveCSS("margin-right", "30px");
    await expect(paragraph).toHaveCSS("text-align-last", "justify");
    const checkFirstGlyph = async (target: typeof paragraph) => {
      // Check the ink to the left of the flow, including on non-interactive print sheets.
      const clip = await target.evaluate((el) => {
        const range = document.createRange();
        const text = document
          .createTreeWalker(el, NodeFilter.SHOW_TEXT)
          .nextNode()!;
        range.setStart(text, 0);
        range.setEnd(text, 1);
        const box = range.getBoundingClientRect();
        const boundary = el
          .closest(".document-preview__slice")!
          .getBoundingClientRect().left;
        return {
          x: box.x,
          y: box.y,
          width: boundary - box.x - 1,
          height: box.height,
        };
      });
      expect(clip.width).toBeGreaterThan(6);
      const pixels = (await page.screenshot({ clip })).toString("base64");
      const ink = await page.evaluate(async (data) => {
        const img = await createImageBitmap(
          await (await fetch("data:image/png;base64," + data)).blob(),
        );
        const canvas = document.createElement("canvas");
        canvas.width = img.width;
        canvas.height = img.height;
        const ctx = canvas.getContext("2d")!;
        ctx.drawImage(img, 0, 0);
        img.close();
        return ctx
          .getImageData(0, 0, canvas.width, canvas.height)
          .data.filter((x, i) => i % 4 === 0 && x < 155).length;
      }, pixels);
      expect(ink).toBeGreaterThan(8);
    };
    await checkFirstGlyph(paragraph);
    await info.attach("measures-preview.png", {
      body: await page.screenshot(),
      contentType: "image/png",
    });
    await page.evaluate(() => {
      window.print = () => {
        document.documentElement.dataset.printed = "yes";
      };
    });
    await view.getByRole("button", { name: "打印 / 另存 PDF" }).click();
    await expect(page.locator("html")).toHaveAttribute("data-printed", "yes");
    await page.emulateMedia({ media: "print" });
    const printed = page.locator(
      '#document-preview-print [data-block-id="walk-2"]',
    );
    // Printed clones are positioned at measured coordinates with zero margins.
    await expect(printed).toHaveCSS("left", "-12px");
    await checkFirstGlyph(printed);
    await expect(printed).toHaveCSS("text-align-last", "justify");
    await info.attach("measures.pdf", {
      body: await page.pdf({ preferCSSPageSize: true, printBackground: true }),
      contentType: "application/pdf",
    });
  } finally {
    await t.remove();
  }
});

test("相对段距和负缩进一次提交，撤销恢复原稿，重做后保持", async ({
  page,
  request,
}) => {
  const t = await setup(page, request, "简约");
  try {
    const before = await t.read();
    await t.button("段落设置").click();
    const { field, apply } = dialog(page);
    await field("左侧单位").selectOption("毫米");
    await field("左侧").fill("6.35");
    await field("右侧单位").selectOption("英寸");
    await field("右侧").fill("-0.125");
    await field("段前单位").selectOption("自动");
    await field("段后单位").selectOption("行");
    await field("段后").fill("1.25");
    const after = await t.transact(() => apply.click());
    expect(after.model.blocks[0].presentation).toMatchObject({
      indentStart: 1,
      indentEnd: -0.5,
      spacingBefore: "auto",
      spacingAfter: { lineHundredths: 125 },
    });
    expect((await t.transact(() => t.button("撤销").click())).model).toEqual(
      before.model,
    );
    expect((await t.transact(() => t.button("重做").click())).model).toEqual(
      after.model,
    );
  } finally {
    await t.remove();
  }
});

test("分页标尺两侧可拖入页边距，标记位置和对话框单位一致，双击归零", async ({
  page,
  request,
}) => {
  const t = await setup(page, request);
  try {
    const tab = (name: string) =>
      page.getByRole("tab", { name, exact: true }).click();
    const action = (name: string) =>
      page
        .locator(".doc-ribbon__card")
        .getByRole("button", { name, exact: true })
        .click();
    await tab("视图");
    await action("分页视图");
    await tab("页面");
    const ruler = page.getByLabel("文档标尺", { exact: true });
    if (!(await ruler.isVisible())) await action("标尺");
    await expect(ruler).toBeVisible();
    await t.body.click();
    const handle = (name: string) =>
      ruler.getByRole("button", { name, exact: true });
    for (const [name, delta, field] of [
      ["左缩进", -12, "indentStart"],
      ["右缩进", 12, "indentEnd"],
    ] as const) {
      const btn = handle(name);
      await expect(btn).toBeEnabled();
      const offset = () =>
        btn.evaluate((el) => parseFloat(getComputedStyle(el).left));
      const left = await offset();
      const box = (await btn.boundingBox())!;
      const x = box.x + box.width / 2,
        y = box.y + box.height / 2;
      const after = await t.transact(async () => {
        await page.mouse.move(x, y);
        await page.mouse.down();
        await page.mouse.move(x + delta, y, { steps: 5 });
        await page.mouse.up();
      });
      expect(after.model.blocks[0].presentation[field]).toBeCloseTo(-0.5, 3);
      await expect(btn).toHaveAttribute("title", /-9 磅/);
      await expect.poll(async () => (await offset()) - left).toBe(delta);
    }
    await tab("开始");
    await t.button("段落设置").click();
    const { field, panel } = dialog(page);
    for (const side of ["左侧", "右侧"]) {
      await field(side + "单位").selectOption("磅");
      await expect(field(side)).toHaveValue("-9");
    }
    await panel.getByRole("button", { name: "取消", exact: true }).click();
    for (const name of ["左缩进", "右缩进"])
      await t.transact(() => handle(name).dblclick());
    expect((await t.read()).model.blocks[0].presentation).toMatchObject({
      indentStart: 0,
      indentEnd: 0,
    });
  } finally {
    await t.remove();
  }
});

test("空白文档的三磅段距随换行继承，显式零值刷新后不恢复默认", async ({
  page,
  request,
}) => {
  const t = await setup(page, request);
  try {
    await page.keyboard.press("ArrowRight");
    await t.transact(() => page.keyboard.press("Enter"));
    const after = await t.read();
    expect(
      after.model.blocks.map(({ presentation: p }) => [
        p.spacingBefore,
        p.spacingAfter,
        p.lineHeight,
      ]),
    ).toEqual([
      [4, 4, 1],
      [4, 4, 1],
    ]);
    const { field, apply } = dialog(page);
    await page.locator(".block-row__content").nth(1).click();
    await t.button("段落设置").click();
    for (const name of ["段前", "段后"]) {
      await expect(field(name)).toHaveValue("3");
      await field(name).fill("0");
    }
    const changed = await t.transact(() => apply.click());
    expect(
      changed.model.blocks.map(({ presentation: p }) => [
        p.spacingBefore,
        p.spacingAfter,
      ]),
    ).toEqual([
      [4, 4],
      [0, 0],
    ]);
    await page.reload();
    await page.locator(".block-row__content").nth(1).click();
    await t.button("段落设置").click();
    for (const name of ["段前", "段后"])
      await expect(field(name)).toHaveValue("0");
    expect(await t.read()).toEqual(changed);
  } finally {
    await t.remove();
  }
});

test("工具栏增减缩进以两个字符为步长，减少最低为零，撤销恢复并保留段距", async ({ page, request }) => {
  const t = await setup(page, request);
  try {
    await t.button("段落设置").click();
    const { field, apply } = dialog(page);
    await field("左侧单位").selectOption("磅");
    await field("左侧").fill("-9");
    const initial = await t.transact(() => apply.click());
    const moved = await t.transact(() => t.button("增加缩进").click());
    expect(moved.model.blocks[0].presentation).toEqual({
      ...initial.model.blocks[0].presentation,
      indentStart: expect.closeTo(13 / 18, 5),
    });
    const zero = await t.transact(() => t.button("减少缩进").click());
    expect(zero.model.blocks[0].presentation).toEqual({
      ...initial.model.blocks[0].presentation,
      indentStart: 0,
    });
    await t.button("减少缩进").click();
    const undone = await t.transact(() => t.button("撤销").click());
    expect(undone.model).toEqual(moved.model);
    expect((await t.transact(() => t.button("撤销").click())).model).toEqual(initial.model);
  } finally {
    await t.remove();
  }
});
