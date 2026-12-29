import { outlineFixture } from "../support/outlineFixture.js";
import { openDocument } from "../support/fixtures.js";
import { test, expect, type Page } from "@playwright/test";
import { setup, select, sample } from "../support/formattedDocument.js";
import { checkedControl } from "../support/toolbarChecks.js";

const check = (area: string, label: string) =>
  checkedControl("文档", area, label);
const tab = (page: Page, name: string) =>
  page.getByRole("tab", { name, exact: true }).click();
async function openGrid(page: Page) {
  await tab(page, "页面");
  await page.getByRole("button", { name: "页面设置", exact: true }).click();
  const panel = page.getByRole("group", { name: "文档网格" });
  await expect(panel).toBeVisible();
  return {
    panel,
    mode: panel.getByRole("combobox", { name: "网格类型" }),
    choose: async (name: string) => {
      await panel.getByRole("combobox", { name: "网格类型" }).click();
      await page.getByRole("option", { name, exact: true }).click();
    },
    pitch: panel.getByLabel("行跨度（磅）"),
    space: panel.getByLabel("字符附加间距（磅）"),
    apply: panel.getByRole("button", { name: "应用网格" }),
  };
}
async function closeGrid(page: Page) {
  await page.keyboard.press("Escape");
  await expect(page.getByRole("group", { name: "文档网格" })).toBeHidden();
  await tab(page, "开始");
}

test("文档网格四种模式、边界校验、取消、应用和撤销", async ({
  page,
  request,
}, info) => {
  const t = await setup(page, request);
  try {
    const initial = await t.read();
    const g = await openGrid(page);
    await expect(g.mode).toHaveText("无网格");
    await g.choose("只指定行网格");
    await expect(g.space).toHaveCount(0);
    await g.pitch.fill("0");
    await expect(g.apply).toBeDisabled();
    await g.pitch.fill("24");
    await g.choose("只指定字符网格");
    await expect(g.pitch).toHaveCount(0);
    await g.space.fill("-11");
    await expect(g.apply).toBeDisabled();
    await g.space.fill("-0.5");
    await g.choose("指定行和字符网格");
    await expect(g.pitch).toHaveValue("24");
    await expect(g.apply).toBeEnabled();
    await info.attach("grid-panel.png", {
      body: await page.locator(".page-setup-panel").screenshot(),
      contentType: "image/png",
    });
    await closeGrid(page);
    expect(await t.read()).toEqual(initial);
    for (const [mode, grid, label] of [
      ["lines", { linePitchTwips: 480 }, "只指定行网格"],
      ["snapToChars", { charSpace: -2048 }, "只指定字符网格"],
      ["none", undefined, "无网格"],
    ] as const) {
      await openGrid(page);
      await g.choose(label);
      if (mode === "lines") await g.pitch.fill("24");
      if (mode === "snapToChars") await g.space.fill("-0.5");
      const saved = await t.transact(() => g.apply.click());
      await closeGrid(page);
      expect(saved.model.pageSetup?.grid).toEqual(grid);
      expect(saved.model.blocks).toEqual(initial.model.blocks);
      if (mode === "lines")
        await expect(t.body).toHaveCSS("line-height", "32px");
      if (mode === "snapToChars")
        await expect(t.body).toHaveCSS("letter-spacing", /^-0\.66/);
      check("页面设置 · 网格类型", label);
    }
    const undo = await t.transact(() => t.button("撤销").click());
    expect(undo.model.pageSetup?.grid).toEqual({ charSpace: -2048 });
    await expect(t.body).toHaveCSS("letter-spacing", /^-0\.66/);
    const redo = await t.transact(() => t.button("重做").click());
    expect(redo.model.pageSetup?.grid).toBeUndefined();
    await expect(t.body).not.toHaveAttribute("data-character-grid", "true");
    for (const label of [
      "网格类型",
      "行跨度（磅）",
      "字符附加间距（磅）",
      "应用网格",
    ])
      check("页面 · 文档网格", label);
    check("页面", "页面设置");
  } finally {
    await t.remove();
  }
});

test("段落和字体可独立退出网格，保留原间距、混合选区、重开、DOCX 与分页投影", async ({
  page,
  request,
}, info) => {
  const t = await setup(page, request);
  try {
    const before = await t.read();
    const original = await t.body.evaluate(
      (el) => getComputedStyle(el).lineHeight,
    );
    const g = await openGrid(page);
    await g.choose("指定行和字符网格");
    await g.pitch.fill("24");
    await g.space.fill("1.5");
    const snapped = await t.transact(() => g.apply.click());
    expect(snapped.model.pageSetup?.grid).toEqual({
      linePitchTwips: 480,
      charSpace: 6144,
    });
    await closeGrid(page);
    await expect(t.body).toHaveCSS("line-height", "32px");
    await expect(t.body).toHaveCSS("letter-spacing", "2px");
    check("页面设置 · 网格类型", "指定行和字符网格");
    const openFont = async () => {
      await t.button("字体设置").click();
      const dialog = page.getByRole("dialog", { name: "字体设置" });
      await dialog.getByRole("tab", { name: "高级" }).click();
      return {
        dialog,
        toggle: dialog.getByLabel("定义文档网格时对齐网格", { exact: true }),
      };
    };
    await select(t.body);
    const f = await openFont();
    await expect(f.toggle).toBeChecked();
    await f.toggle.uncheck();
    const chars = await t.transact(() =>
      f.dialog.getByRole("button", { name: "确定" }).click(),
    );
    expect(
      chars.content.runs.filter((r) => r.style.snapToGrid === false),
    ).toMatchObject([{ start: 1, end: 8 }]);
    expect(
      chars.content.runs.every((r) => r.style.letterSpacing == null),
    ).toBeTruthy();
    const excluded = t.body.locator('[data-snap-to-grid="false"]');
    await expect(excluded).toHaveCSS("letter-spacing", /^(normal|0px)$/);
    await expect(t.body).toHaveCSS("line-height", "32px");
    await select(t.body, 0, 8);
    await openFont();
    await expect(f.toggle).toHaveJSProperty("indeterminate", true);
    await f.dialog.getByRole("button", { name: "取消" }).click();
    check("字体设置 · 高级", "定义文档网格时对齐网格");
    await select(t.body);
    await t.button("段落设置").click();
    const dialog = page.getByRole("dialog", { name: "段落", exact: true });
    const snap = dialog.getByLabel("在定义文档网格时对齐网格");
    await expect(snap).toBeChecked();
    await snap.uncheck();
    const saved = await t.transact(() =>
      dialog.getByRole("button", { name: "确定" }).click(),
    );
    expect(saved.model.blocks[0].presentation).toEqual({
      ...before.model.blocks[0].presentation,
      snapToGrid: false,
    });
    expect(saved.content.text).toBe(sample);
    await expect(t.body).toHaveCSS("line-height", original);
    await expect(t.body).toHaveCSS("letter-spacing", "2px");
    expect((await t.transact(() => t.button("撤销").click())).model).toEqual(
      chars.model,
    );
    await expect(t.body).toHaveCSS("line-height", "32px");
    expect((await t.transact(() => t.button("重做").click())).model).toEqual(
      saved.model,
    );
    await page.reload();
    await expect(t.body).toHaveCSS("line-height", original);
    await expect(excluded).toHaveCSS("letter-spacing", /^(normal|0px)$/);
    await select(t.body);
    await t.button("段落设置").click();
    await expect(snap).not.toBeChecked();
    await dialog.getByRole("button", { name: "取消" }).click();
    check("开始 · 段落设置", "在定义文档网格时对齐网格");
    const docx = await request.get(t.url + "/export/docx");
    expect(docx.ok()).toBeTruthy();
    await info.attach("grid.docx", {
      body: await docx.body(),
      contentType:
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
    await tab(page, "视图");
    await page
      .locator(".doc-ribbon__card")
      .getByRole("button", { name: "分页预览", exact: true })
      .click();
    const paragraph = page
      .locator(".document-preview__paper p[data-character-grid]")
      .first();
    await expect(paragraph).toHaveCSS("letter-spacing", "2px");
    await expect(paragraph.locator('[data-snap-to-grid="false"]')).toHaveCSS(
      "letter-spacing",
      /^(normal|0px)$/,
    );
  } finally {
    await t.remove();
  }
});

test("按节读取网格，整篇应用保留各节纸张与边距并可一次撤销", async ({
  page,
  request,
}) => {
  const t = await outlineFixture(request);
  try {
    const { model, revision } = await t.read();
    const transactionId = crypto.randomUUID();
    const response = await request.post(t.url + "/transactions", {
      headers: {
        "If-Match": '"' + revision + '"',
        "x-transaction-id": transactionId,
      },
      data: {
        artifactId: t.file.artifactId,
        transactionId,
        intentId: transactionId,
        baseRevision: revision,
        protocolVersion: 1,
        actorId: "grid-fixture",
        origin: "local",
        commands: [model.root[0], model.root[2]].map((startBlockId, index) => ({
          commandId: crypto.randomUUID(),
          typeId: "document.upsertSection",
          payload: {
            type: "upsertSection",
            index,
            section: {
              id: "grid-" + index,
              startBlockId,
              header: null,
              footer: null,
              pageNumbering: null,
              pageSetup: {
                width: 600 + index * 50,
                height: 800,
                marginLeft: 72 + index * 12,
                marginTop: 72,
                marginRight: 72,
                marginBottom: 72,
                grid: { linePitchTwips: index ? 600 : 480 },
              },
            },
          },
        })),
      },
    });
    expect(response.ok(), await response.text()).toBeTruthy();
    const before = await t.read();
    await openDocument(page, t.file.artifactId);
    const section = (i: number) =>
      page
        .locator('[data-section-id="grid-' + i + '"] .block-row__content')
        .first();
    await expect(section(0)).toHaveCSS("line-height", "32px");
    await expect(section(1)).toHaveCSS("line-height", "40px");
    const g = await openGrid(page);
    await g.choose("只指定行网格");
    await g.pitch.fill("27");
    await g.apply.click();
    await closeGrid(page);
    await expect
      .poll(async () => (await t.read()).revision)
      .toBe(before.revision + 1);
    const saved = await t.read();
    expect(saved.model.pageSemantics.sections).toEqual(
      before.model.pageSemantics.sections.map((section) => ({
        ...section,
        pageSetup: { ...section.pageSetup, grid: { linePitchTwips: 540 } },
      })),
    );
    for (const i of [0, 1])
      await expect(section(i)).toHaveCSS("line-height", "36px");
    await page
      .getByRole("tabpanel", { name: "开始", exact: true })
      .getByRole("button", { name: "撤销", exact: true })
      .click();
    await expect.poll(async () => (await t.read()).model).toEqual(before.model);
    await expect(section(1)).toHaveCSS("line-height", "40px");
  } finally {
    await t.remove();
  }
});

test("网格字距与显式间距叠加，输入、取消和重开仍使用原字号与间距", async ({
  page,
  request,
}) => {
  const t = await setup(page, request);
  try {
    const g = await openGrid(page);
    await g.choose("指定行和字符网格");
    await g.space.fill("1.5");
    await g.pitch.fill("24");
    await t.transact(() => g.apply.click());
    await closeGrid(page);
    const advanced = async () => {
      await select(t.body);
      await t.button("字体设置").click();
      const panel = page.getByRole("dialog", { name: "字体设置" });
      await panel.getByRole("tab", { name: "高级" }).click();
      return panel;
    };
    const panel = await advanced();
    const mode = panel.getByLabel("间距方式");
    await expect(mode).toHaveValue("标准");
    await mode.selectOption("加宽");
    await panel.getByLabel("间距值").fill("1.5");
    const saved = await t.transact(() =>
      panel.getByRole("button", { name: "确定" }).click(),
    );
    const run = t.body.locator("[data-letter-spacing]").first();
    await expect(run).toHaveCSS("letter-spacing", "4px");
    expect(
      saved.content.runs.find((r) => r.start === 1)?.style.letterSpacing,
    ).toBe(2);
    await advanced();
    await expect(panel.getByLabel("间距值")).toHaveValue("1.5");
    await panel.getByRole("button", { name: "取消" }).click();
    await select(t.body, 3, 4);
    await t.transact(() => page.keyboard.insertText("汉"));
    await expect(run).toHaveCSS("letter-spacing", "4px");
    expect(
      (await t.read()).content.runs.some((r) => r.style.letterSpacing === 4),
    ).toBeFalsy();
    await tab(page, "视图");
    await page
      .locator(".doc-ribbon__card")
      .getByRole("button", { name: "分页预览", exact: true })
      .click();
    const projected = page
      .locator(".document-preview__paper p[data-character-grid]")
      .first();
    await expect(projected).toHaveCSS("line-height", "32px");
    await expect(projected.locator("[data-letter-spacing]").first()).toHaveCSS(
      "letter-spacing",
      "4px",
    );
  } finally {
    await t.remove();
  }
});

test("网格保留固定行距，最小值向上取整，倍数随网格变化", async ({
  page,
  request,
}) => {
  const t = await setup(page, request);
  try {
    const g = await openGrid(page);
    await g.choose("只指定行网格");
    await g.pitch.fill("24");
    await t.transact(() => g.apply.click());
    await closeGrid(page);
    for (const [mode, amount, height] of [
      ["exact", "15", "20px"],
      ["atLeast", "25", "64px"],
      ["1.5", null, "48px"],
    ] as const) {
      await select(t.body);
      await t.button("段落设置").click();
      const panel = page.getByRole("dialog", { name: "段落", exact: true });
      await panel.getByLabel("行距", { exact: true }).selectOption(mode);
      if (amount)
        await panel.getByLabel("设置值", { exact: true }).fill(amount);
      await t.transact(() =>
        panel.getByRole("button", { name: "确定", exact: true }).click(),
      );
      await expect(t.body).toHaveCSS("line-height", height);
    }
  } finally {
    await t.remove();
  }
});
