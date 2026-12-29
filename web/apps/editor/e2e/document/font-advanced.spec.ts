import { test, expect, type Page, type Locator } from "@playwright/test";
import { type SnapshotEnvelope } from "@open-office/schema/artifact";
import { api, setup, select, sample } from "../support/formattedDocument.js";
import { deleteFixture } from "../support/fixtures.js";
import { checkedControl } from "../support/toolbarChecks.js";

function fontSettings(page: Page) {
  const dialog = page.getByRole("dialog", { name: "字体设置", exact: true });
  const tab = (name: string) => dialog.getByRole("tab", { name, exact: true });
  const field = (name: string) => dialog.getByLabel(name, { exact: true });
  return {
    dialog,
    field,
    tab,
    advanced: () => tab("高级").click(),
    apply: () => dialog.getByRole("button", { name: "确定" }).click(),
    mode: field("间距方式"),
    unit: field("间距单位"),
    amount: field("间距值"),
    scale: field("字符缩放"),
    preview: dialog.locator(".font-settings__preview > span"),
  };
}
const check = (label: string, area = "字体设置 · 高级") =>
  checkedControl("文档", area, label);
const expectPoints = (field: Locator, points: number) =>
  expect
    .poll(() =>
      field.evaluate((el) => parseFloat(getComputedStyle(el).fontSize) * 0.75),
    )
    .toBeCloseTo(points, 2);

test("字体高级选项按四种单位预览，切换不丢精度，取消与非法值不落盘", async ({
  page,
  request,
}, info) => {
  const t = await setup(page, request);
  const f = fontSettings(page);
  try {
    const before = await t.read();
    await expectPoints(t.body, 11);
    await expect(
      t.toolbar.getByRole("combobox", { name: "字号", exact: true }),
    ).toContainText("11");
    await t.button("字体设置").click();
    await expect(f.field("字号")).toHaveValue("11");
    await expect(f.field("加粗")).not.toBeChecked();
    await f.advanced();
    await expect(f.scale).toHaveValue("100");
    await expect(f.mode).toHaveValue("标准");
    await expect(f.amount).toHaveValue("0");
    await expect(f.unit).toHaveValue("磅");
    check("高级", "开始 · 字体设置");
    await f.mode.selectOption("加宽");
    await expect(f.amount).toHaveValue("1");
    check("加宽", "字体设置 · 间距方式");
    for (const [unit, number] of [
      ["毫米", "0.35"],
      ["厘米", "0.04"],
      ["英寸", "0.01"],
      ["磅", "1"],
    ]) {
      await f.unit.selectOption(unit);
      await expect(f.amount).toHaveValue(number);
      await expect
        .poll(() =>
          f.preview.evaluate((el) =>
            parseFloat(getComputedStyle(el).letterSpacing),
          ),
        )
        .toBeCloseTo(4 / 3, 4);
      check(unit, "字体设置 · 间距单位");
    }
    check("间距单位");
    await f.mode.selectOption("紧缩");
    await expect(f.amount).toHaveValue("1");
    await expect
      .poll(() =>
        f.preview.evaluate((el) =>
          parseFloat(getComputedStyle(el).letterSpacing),
        ),
      )
      .toBeCloseTo(-4 / 3, 4);
    check("紧缩", "字体设置 · 间距方式");
    await f.mode.selectOption("标准");
    await expect(f.amount).toHaveValue("0");
    check("标准", "字体设置 · 间距方式");
    check("间距方式");
    const ok = f.dialog.getByRole("button", { name: "确定" });
    for (const bad of ["0", "1.2", "601", ""]) {
      await f.scale.fill(bad);
      await expect(ok).toBeDisabled();
    }
    await f.scale.fill("125");
    await expect(f.preview).toHaveCSS(
      "transform",
      "matrix(1.25, 0, 0, 1, 0, 0)",
    );
    check("字符缩放");
    for (const bad of ["-1", "96.01", ""]) {
      await f.amount.fill(bad);
      await expect(ok).toBeDisabled();
      await expect(f.unit).toBeDisabled();
    }
    await f.amount.fill("1.5");
    await expect(f.mode).toHaveValue("加宽");
    await expect(f.preview).toHaveCSS("letter-spacing", "2px");
    await expect(ok).toBeEnabled();
    check("间距值");
    await f.tab("字体选项").click();
    await f.field("加粗").check();
    await f.advanced();
    await expect(f.preview).toHaveCSS("font-weight", "700");
    check("字体选项", "开始 · 字体设置");
    await info.attach("advanced.png", {
      body: await f.dialog.screenshot(),
      contentType: "image/png",
    });
    await page.setViewportSize({ width: 390, height: 780 });
    expect(
      await f.dialog.evaluate((el) => el.scrollWidth - el.clientWidth),
    ).toBe(0);
    await info.attach("advanced-narrow.png", {
      body: await page.screenshot(),
      contentType: "image/png",
    });
    await f.dialog.getByRole("button", { name: "取消" }).click();
    expect(await t.read()).toEqual(before);
    await page.setViewportSize({ width: 1440, height: 960 });
    await t.button("字体设置").click();
    await f.advanced();
    await expect(f.scale).toHaveValue("100");
    await expect(f.mode).toHaveValue("标准");
    await expect(f.amount).toHaveValue("0");
    await f.apply();
    await expect(f.dialog).toBeHidden();
    expect(await t.read()).toEqual(before);
  } finally {
    await t.remove();
  }
});

test("缩放和紧缩与基本字形一起提交，重开、DOCX、混合选区及撤销保留原格式", async ({
  page,
  request,
}, info) => {
  const t = await setup(page, request);
  const f = fontSettings(page);
  try {
    const before = await t.read();
    await t.button("字体设置").click();
    await f.field("斜体").check();
    await f.advanced();
    await f.mode.selectOption("紧缩");
    await f.amount.fill("1.5");
    await f.scale.fill("125");
    await f.unit.selectOption("毫米");
    await expect(f.amount).toHaveValue("0.53");
    const saved = await t.transact(f.apply);
    expect(
      saved.content.runs.map((r) => [
        r.start,
        r.end,
        r.style.italic,
        r.style.charScale ?? null,
        r.style.letterSpacing ?? null,
      ]),
    ).toEqual([
      [0, 1, false, null, null],
      [1, 8, true, 125, -2],
      [8, 9, false, null, null],
    ]);
    await page.reload();
    const run = t.body.locator('[data-run-start="1"]');
    await expect(run).toHaveCSS("letter-spacing", "-2px");
    await expect(t.body.locator('[data-char-scale="125"]')).toHaveText(
      "🙂字符测试AB",
    );
    await select(t.body);
    await t.button("字体设置").click();
    await f.advanced();
    await expect(f.amount).toHaveValue("1.5");
    await expect(f.mode).toHaveValue("紧缩");
    await expect(f.scale).toHaveValue("125");
    await f.unit.selectOption("英寸");
    await f.apply();
    await expect(f.dialog).toBeHidden();
    expect(await t.read()).toEqual(saved);
    const file = await request.get(t.url + "/export/docx");
    expect(file.ok()).toBe(true);
    const buffer = await file.body();
    await info.attach("advanced.docx", {
      body: buffer,
      contentType:
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
    const imported = await request.post(api + "import", {
      multipart: {
        file: {
          name: "advanced.docx",
          mimeType:
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
          buffer,
        },
      },
    });
    expect(imported.ok()).toBeTruthy();
    const { id } = (await imported.json()) as { id: string };
    try {
      const { artifact } = (await (
        await request.get(api + id + "/snapshot")
      ).json()) as SnapshotEnvelope;
      if (artifact.payload.kind !== "document") throw Error("文档类型不符");
      const text = artifact.payload.data.blocks[0].content!;
      expect(text.text).toBe(sample);
      expect(text.runs.map((r) => r.style.fontSize)).toEqual([11, 11, 11]);
      expect(text.runs[1].style).toMatchObject({
        charScale: 125,
        letterSpacing: -2,
        italic: true,
      });
    } finally {
      await deleteFixture(request, { artifactId: id, revision: 1 });
    }
    await select(t.body, 0, 9);
    await t.button("字体设置").click();
    await f.advanced();
    await expect(f.scale).toHaveValue("");
    await expect(f.mode).toHaveValue("");
    await expect(f.amount).toHaveValue("");
    await f.scale.fill("108");
    const changed = await t.transact(f.apply);
    expect(
      changed.content.runs.map((r) => [
        r.style.charScale,
        r.style.letterSpacing ?? null,
      ]),
    ).toEqual([
      [108, null],
      [108, -2],
      [108, null],
    ]);
    expect((await t.transact(() => t.button("撤销").click())).model).toEqual(
      saved.model,
    );
    await select(t.body);
    await t.button("字体设置").click();
    await f.advanced();
    await f.scale.fill("100");
    await f.mode.selectOption("标准");
    const reset = await t.transact(f.apply);
    expect(
      reset.content.runs.every(
        (r) => !r.style.charScale && !r.style.letterSpacing,
      ),
    ).toBe(true);
    expect(reset.content.runs[1].style.italic).toBe(true);
    expect((await t.transact(() => t.button("撤销").click())).model).toEqual(
      saved.model,
    );
    expect((await t.transact(() => t.button("撤销").click())).model).toEqual(
      before.model,
    );
  } finally {
    await t.remove();
  }
});

test("下划线线型、文字颜色和上下标同批提交，恢复自动不抹除无关样式", async ({
  page,
  request,
}, info) => {
  const t = await setup(page, request);
  const f = fontSettings(page);
  try {
    const before = await t.read();
    await t.button("字体设置").click();
    const line = f.field("下划线线型");
    const names = [
      "无",
      "单实线 ───────",
      "双下划线 ═══════",
      "粗实线 ━━━━━━━",
      "点线 ·········",
      "虚线 - - - - -",
      "点划线 ─·─·─·─",
      "双点划线 ─··─··─",
      "波浪线 ～～～～",
      "双波浪线 〰〰〰",
    ];
    await expect(line.locator("option")).toHaveText(names);
    for (const [i, key] of [
      "solid",
      "double",
      "thick",
      "dotted",
      "dashed",
      "dotDash",
      "dotDotDash",
      "wavy",
      "doubleWavy",
      "",
    ].entries()) {
      await line.selectOption(key);
      await expect(f.field("下划线")).toBeChecked({ checked: !!key });
      if (key === "dotDash" || key === "dotDotDash")
        await expect(f.preview).toHaveCSS(
          "background-image",
          /repeating-linear-gradient/,
        );
      else if (key === "thick")
        await expect(f.preview).toHaveCSS(
          "text-decoration-thickness",
          /[0-9.]+px/,
        );
      else if (key === "doubleWavy") {
        await expect(f.preview).toHaveCSS("text-decoration-style", "wavy");
        await expect(f.preview.locator("span")).toHaveCSS(
          "text-decoration-style",
          "wavy",
        );
      } else if (key)
        await expect(f.preview).toHaveCSS("text-decoration-style", key);
      else await expect(f.preview).toHaveCSS("text-decoration-line", "none");
      check(names[(i + 1) % names.length], "字体设置 · 下划线线型");
    }
    await line.selectOption("wavy");
    await f.field("字体颜色").fill("#165dff");
    await expect(f.preview).toHaveCSS("color", "rgb(22, 93, 255)");
    await f.field("上标").check();
    await expect(f.field("下标")).not.toBeChecked();
    await expect(f.preview).toHaveCSS("top", /^-/);
    await f.field("下标").check();
    await expect(f.field("上标")).not.toBeChecked();
    await expect(f.preview).toHaveCSS("top", /^[0-9.]+px$/);
    await info.attach("metrics-effects.png", {
      body: await f.dialog.screenshot(),
      contentType: "image/png",
    });
    const saved = await t.transact(f.apply);
    expect(saved.content.runs[1]).toMatchObject({
      start: 1,
      end: 8,
      style: {
        underline: true,
        underlineStyle: "wavy",
        verticalAlign: "subscript",
        color: "#165dff",
      },
    });
    for (const label of ["下划线线型", "字体颜色", "上标", "下标"])
      check(label, "开始 · 字体设置");
    await page.reload();
    await expect(t.body.locator("u")).toHaveCSS(
      "text-decoration-style",
      "wavy",
    );
    await expect(t.body.locator("u")).toHaveCSS(
      "text-decoration-color",
      "rgb(22, 93, 255)",
    );
    await select(t.body);
    await t.button("字体设置").click();
    await expect(line).toHaveValue("wavy");
    await expect(f.field("下标")).toBeChecked();
    await expect(f.field("字体颜色")).toHaveValue("#165dff");
    await f.dialog.getByRole("button", { name: "自动字体颜色" }).click();
    await f.field("下标").uncheck();
    const reset = await t.transact(f.apply);
    expect(reset.content.runs[1].style).toMatchObject({
      underline: true,
      underlineStyle: "wavy",
      verticalAlign: null,
      color: null,
    });
    check("自动字体颜色", "开始 · 字体设置");
    expect((await t.transact(() => t.button("撤销").click())).model).toEqual(
      saved.model,
    );
    expect((await t.transact(() => t.button("撤销").click())).model).toEqual(
      before.model,
    );
  } finally {
    await t.remove();
  }
});

test("双波浪线独立着色，删除线与字母效果各自互斥，原文和选区在保存、重开与撤销后不变", async ({
  page,
  request,
}, info) => {
  const t = await setup(page, request);
  const f = fontSettings(page);
  const ink = f.dialog.getByRole("button", { name: "下划线颜色", exact: true });
  const palette = page.getByRole("menu", { name: "下划线颜色选择" });
  const line = f.field("下划线线型");
  const text = "前🙂Id Docs后";
  try {
    await select(t.body, 0, 9);
    const before = await t.transact(() => page.keyboard.insertText(text));
    expect(before.content.text).toBe(text);
    await select(t.body, 1, 9);
    await t.button("字体设置").click();
    await expect(ink).toBeDisabled();
    await line.selectOption("doubleWavy");
    await ink.click();
    await expect(palette).toBeVisible();
    await palette
      .getByRole("menuitemradio", { name: "标准色 #0070c0" })
      .click();
    await expect(f.preview).toHaveCSS(
      "text-decoration-color",
      "rgb(0, 112, 192)",
    );
    check("下划线颜色", "开始 · 字体设置");
    for (const [one, two] of [
      ["删除线", "双删除线"],
      ["全部大写字母", "小型大写字母"],
      ["上标", "下标"],
    ]) {
      await f.field(one).check();
      await expect(f.field(two)).not.toBeChecked();
      await f.field(two).check();
      await expect(f.field(one)).not.toBeChecked();
      await expect(f.field(two)).toBeChecked();
      check(two, "开始 · 字体设置");
    }
    await f.field("下标").uncheck();
    await expect(f.preview.locator("s")).toHaveCSS(
      "text-decoration-style",
      "double",
    );
    await expect(f.preview).toHaveCSS("font-variant-caps", "small-caps");
    await info.attach("effects.png", {
      body: await f.dialog.screenshot(),
      contentType: "image/png",
    });
    const saved = await t.transact(f.apply);
    expect(saved.content.text).toBe(text);
    expect(saved.content.runs[1]).toMatchObject({
      start: 1,
      end: 9,
      style: {
        doubleStrike: true,
        strikethrough: true,
        fontCaps: "smallCaps",
        underline: true,
        underlineStyle: "doubleWavy",
        underlineColor: "#0070c0",
        color: null,
      },
    });
    await select(t.body, 1, 9);
    await t.button("字体设置").click();
    await ink.click();
    await palette
      .getByRole("menuitemradio", { name: "最近使用 #0070c0" })
      .click();
    await page.setViewportSize({ width: 390, height: 780 });
    await expect(f.dialog).toBeInViewport();
    expect(
      await f.dialog.evaluate((el) => el.scrollWidth - el.clientWidth),
    ).toBeLessThanOrEqual(1);
    await expect(f.preview).toBeInViewport({ ratio: 1 });
    await info.attach("effects-narrow.png", {
      body: await f.dialog.screenshot(),
      contentType: "image/png",
    });
    await f.dialog.getByRole("button", { name: "取消" }).click();
    expect(await t.read()).toEqual(saved);
    await page.setViewportSize({ width: 1440, height: 960 });
    await select(t.body, 1, 9);
    await t.button("格式刷").click();
    await select(t.body, 9, 10);
    const painted = await t.transact(() => t.button("格式刷").click());
    expect(painted.content.runs.at(-1)).toMatchObject({
      start: 1,
      end: 10,
      style: saved.content.runs[1].style,
    });
    expect((await t.transact(() => t.button("撤销").click())).model).toEqual(
      saved.model,
    );
    const file = await request.get(t.url + "/export/docx");
    expect(file.ok()).toBeTruthy();
    await info.attach("effects.docx", {
      body: await file.body(),
      contentType:
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
    await page.reload();
    await expect(t.body.locator("s")).toHaveCSS(
      "text-decoration-style",
      "double",
    );
    await expect(t.body.locator("u")).toHaveCSS(
      "text-decoration-color",
      "rgb(0, 112, 192)",
    );
    await expect(t.body.locator("u [data-run-start]")).toHaveCSS(
      "font-variant-caps",
      "small-caps",
    );
    await info.attach("effects-text.png", {
      body: await t.body.screenshot(),
      contentType: "image/png",
    });
    await select(t.body, 1, 9);
    await t.button("字体设置").click();
    await expect(f.field("双删除线")).toBeChecked();
    await expect(f.field("小型大写字母")).toBeChecked();
    await expect(line).toHaveValue("doubleWavy");
    await ink.click();
    await expect(
      palette.getByRole("menuitemradio", { name: "最近使用 #0070c0" }),
    ).toHaveCount(0);
    await palette.getByRole("menuitemradio", { name: "自动" }).click();
    await f.field("全部大写字母").check();
    await f.field("删除线").check();
    await expect(f.preview).toHaveCSS("text-transform", "uppercase");
    await expect(f.field("双删除线")).not.toBeChecked();
    await expect(f.field("小型大写字母")).not.toBeChecked();
    const changed = await t.transact(f.apply);
    expect(changed.content.text).toBe(text);
    expect(changed.content.runs[1].style).toMatchObject({
      strikethrough: true,
      fontCaps: "allCaps",
      underlineStyle: "doubleWavy",
    });
    expect(changed.content.runs[1].style.underlineColor).toBeUndefined();
    expect(changed.content.runs[1].style.doubleStrike).toBeFalsy();
    await expect(t.body.locator("u [data-run-start]")).toHaveCSS(
      "text-transform",
      "uppercase",
    );
    check("全部大写字母", "开始 · 字体设置");
    expect((await t.transact(() => t.button("撤销").click())).model).toEqual(
      saved.model,
    );
    await select(t.body, 1, 9);
    const cleared = await t.transact(() => t.button("清除格式").click());
    expect(cleared.content.text).toBe(text);
    expect(
      cleared.content.runs.some(
        (r) =>
          r.style.doubleStrike || r.style.fontCaps || r.style.underlineColor,
      ),
    ).toBe(false);
  } finally {
    await t.remove();
  }
});

test("下划线颜色逐项预览所有色块，支持自定义、自动与取消", async ({
  page,
  request,
}, info) => {
  const t = await setup(page, request);
  const f = fontSettings(page);
  const menu = page.getByRole("menu", { name: "下划线颜色选择" });
  const area = "字体设置 · 下划线颜色";
  const open = () =>
    f.dialog.getByRole("button", { name: "下划线颜色", exact: true }).click();
  try {
    const before = await t.read();
    await t.button("字体设置").click();
    await f.field("下划线线型").selectOption("doubleWavy");
    await open();
    const swatches = menu.locator(".toolbar-color-swatch");
    await expect(swatches).toHaveCount(70);
    const items = await swatches.evaluateAll((nodes) =>
      nodes.map((node) => ({
        label: node.getAttribute("aria-label")!,
        ink: getComputedStyle(node).backgroundColor,
      })),
    );
    expect(items.filter((i) => i.label.startsWith("主题色 "))).toHaveLength(60);
    expect(items.filter((i) => i.label.startsWith("标准色 "))).toHaveLength(10);
    await info.attach("effects-palette.png", {
      body: await menu.screenshot(),
      contentType: "image/png",
    });
    for (const { label, ink } of items) {
      await menu
        .getByRole("menuitemradio", { name: label, exact: true })
        .click();
      await expect(f.preview).toHaveCSS("text-decoration-color", ink);
      await expect(f.preview.locator("span")).toHaveCSS(
        "text-decoration-color",
        ink,
      );
      check(label, area);
      await open();
    }
    await menu.getByRole("menuitem", { name: "更多颜色" }).click();
    await menu.getByLabel("选择自定义颜色").fill("#345678");
    await expect(menu.getByLabel("Hex",{exact:true})).toHaveValue("345678");
    await menu.getByRole("button",{name:"应用"}).click();
    await expect(f.preview).toHaveCSS(
      "text-decoration-color",
      "rgb(52, 86, 120)",
    );
    check("更多颜色", area);
    await open();
    await menu.getByRole("menuitemradio", { name: "自动" }).click();
    await expect(f.preview).toHaveCSS(
      "text-decoration-color",
      await f.preview.evaluate((el) => getComputedStyle(el).color),
    );
    check("自动", area);
    await f.dialog.getByRole("button", { name: "取消" }).click();
    expect(await t.read()).toEqual(before);
  } finally {
    await t.remove();
  }
});

test("混合选区分别回显三组部分效果，改动其他属性不覆盖原样式", async ({
  page,
  request,
}, info) => {
  const t = await setup(page, request);
  const f = fontSettings(page);
  const open = () => t.button("字体设置").click();
  try {
    await select(t.body, 0, 2);
    await open();
    await f.field("双删除线").check();
    await f.field("小型大写字母").check();
    await f.field("下标").check();
    await f.field("下划线线型").selectOption("doubleWavy");
    await f.dialog
      .getByRole("button", { name: "下划线颜色", exact: true })
      .click();
    await page.getByRole("menuitemradio", { name: "标准色 #0070c0" }).click();
    await t.transact(f.apply);
    await select(t.body, 2, 9);
    await open();
    await f.field("删除线").check();
    await f.field("全部大写字母").check();
    await f.field("上标").check();
    await f.field("下划线线型").selectOption("double");
    const before = await t.transact(f.apply);
    await select(t.body, 0, 9);
    await open();
    for (const name of [
      "删除线",
      "双删除线",
      "小型大写字母",
      "全部大写字母",
      "上标",
      "下标",
    ])
      await expect(f.field(name)).toHaveJSProperty("indeterminate", true);
    await expect(f.field("下划线线型")).toHaveValue("mixed");
    await expect(
      f.dialog.getByRole("button", { name: "下划线颜色", exact: true }),
    ).toHaveText("混合");
    await f.field("斜体").check();
    await info.attach("effects-mixed.png", {
      body: await f.dialog.screenshot(),
      contentType: "image/png",
    });
    const after = await t.transact(f.apply);
    expect(after.content.runs).toEqual(
      before.content.runs.map((r) => ({
        ...r,
        style: { ...r.style, italic: true },
      })),
    );
    expect((await t.transact(() => t.button("撤销").click())).model).toEqual(
      before.model,
    );
  } finally {
    await t.remove();
  }
});

test("中文和西文字体独立选择、四种字形预览、跟随与统一字体可撤销", async ({
  page,
  request,
}, info) => {
  const t = await setup(page, request);
  const f = fontSettings(page);
  const open = async (start = 1, end = 8) => {
    await select(t.body, start, end);
    await t.button("字体设置").click();
  };
  const picker = (name: string) =>
    f.dialog.getByRole("combobox", { name, exact: true });
  const choose = async (name: string, option: string) => {
    await picker(name).click();
    const list = page.getByRole("listbox", { name, exact: true });
    await list.getByRole("option", { name: option, exact: true }).click();
    await expect(list).toBeHidden();
    await expect(picker(name)).toContainText(option);
  };
  try {
    await open();
    await choose("西文字体", "Arial");
    await choose("中文字体", "思源宋体");
    await expect(picker("西文字体")).toContainText("Arial");
    await expect(f.preview).toHaveCSS("font-family", /Noto Serif SC/);
    await expect(f.preview.locator("span")).toHaveCSS("font-family", /Arial/);
    for (const [label, bold, italic] of [
      ["加粗", true, false],
      ["倾斜", false, true],
      ["常规", false, false],
      ["加粗 倾斜", true, true],
    ] as const) {
      await picker("字形").selectOption({ label });
      await expect(f.field("加粗")).toBeChecked({ checked: bold });
      await expect(f.field("斜体")).toBeChecked({ checked: italic });
      await expect(f.preview).toHaveCSS("font-weight", bold ? "700" : "400");
      await expect(f.preview).toHaveCSS(
        "font-style",
        italic ? "italic" : "normal",
      );
      check(label, "字体设置 · 字形");
    }
    for (const name of ["字形", "西文字体", "中文字体"])
      check(name, "开始 · 字体设置");
    check("Arial", "字体设置 · 西文字体");
    await f.field("字号").fill("22");
    await info.attach("scripts.png", {
      body: await f.dialog.screenshot(),
      contentType: "image/png",
    });
    const saved = await t.transact(f.apply);
    expect(saved.content.text).toBe(sample);
    expect(saved.content.runs).toHaveLength(3);
    expect(saved.content.runs[1]).toMatchObject({
      start: 1,
      end: 8,
      style: {
        westernFontFamily: "Arial, sans-serif",
        fontFamily: expect.stringContaining("Noto Serif SC"),
        bold: true,
        italic: true,
      },
    });
    const western = t.body.locator("[data-font-script=western]");
    await expect(western).toHaveText("AB");
    await expect(western).toHaveCSS("font-family", /Arial/);
    const file = await request.get(t.url + "/export/docx");
    expect(file.ok()).toBeTruthy();
    await info.attach("scripts.docx", {
      body: await file.body(),
      contentType:
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
    await page.reload();
    await expect(western).toHaveText("AB");
    await info.attach("scripts-text.png", {
      body: await t.body.screenshot(),
      contentType: "image/png",
    });
    await open(0, 8);
    await expect(picker("西文字体")).toContainText("多种字体");
    await expect(picker("字形")).toHaveValue("");
    await f.dialog.getByRole("button", { name: "取消" }).click();
    expect(await t.read()).toEqual(saved);
    await open(6, 8);
    await expect(picker("中文字体")).toContainText("思源宋体");
    await expect(picker("西文字体")).toContainText("Arial");
    await choose("西文字体", "使用中文字体");
    const follow = await t.transact(f.apply);
    expect(follow.content.runs.find((r) => r.start === 6)?.style).toMatchObject(
      { fontFamily: saved.content.runs[1].style.fontFamily, bold: true },
    );
    await expect(western).toHaveCount(0);
    check("使用中文字体", "字体设置 · 西文字体");
    expect((await t.transact(() => t.button("撤销").click())).model).toEqual(
      saved.model,
    );
    await select(t.body);
    await t.toolbar
      .getByRole("combobox", { name: "字体", exact: true })
      .click();
    const reset = await t.transact(() =>
      page.getByRole("option", { name: "默认字体", exact: true }).click(),
    );
    expect(reset.content.runs[1].style.fontFamily).toBeNull();
    expect(reset.content.runs[1].style.westernFontFamily).toBeUndefined();
    expect((await t.transact(() => t.button("撤销").click())).model).toEqual(
      saved.model,
    );
  } finally {
    await t.remove();
  }
});
