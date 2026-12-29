import { seedTable, selectText } from "./table-fixture.js";
import { createDocumentFixture, openDocument } from "../support/fixtures.js";
import { expect, test, type Locator } from "@playwright/test";
import { strFromU8, unzipSync } from "fflate";
import { api, setup, select, sample } from "../support/formattedDocument.js";
import { deleteFixture } from "../support/fixtures.js";
import { checkedControl } from "../support/toolbarChecks.js";

const paths = [
  ["开始", "字体颜色", "color"],
  ["简约", "字体颜色", "color"],
  ["开始", "底纹颜色", "shading"],
  ["简约", "底纹颜色", "shading"],
  ["开始", "文字高亮", "highlight"],
  ["简约", "文字高亮", "highlight"],
  ["开始", "下划线颜色", "underlineColor"],
] as const;
const custom = async (menu: Locator) => {
  const more = menu.getByRole("menuitem", { name: "更多颜色" });
  await more.click();
  return menu.getByRole("group", { name: "自定义颜色", exact: true });
};
for (const [mode, label, key] of paths) {
  test(
    mode + " · " + label + " 的取色、输入联动、透明度、取消及原选区单次提交",
    async ({ page, request }, info) => {
      const t = await setup(page, request, mode);
      const underline = key === "underlineColor";
      const area = (underline ? "字体设置" : mode) + " · " + label;
      const mark = (name: string) => checkedControl("文档", area, name);
      const menu = page.getByRole("menu", { name: label + "选择" });
      const font = page.getByRole("dialog", { name: "字体设置", exact: true });
      try {
        const before = await t.read();
        if (underline) {
          await t.button("字体设置").click();
          await font.getByLabel("下划线线型").selectOption("doubleWavy");
          await font.getByRole("button", { name: label, exact: true }).click();
        } else {
          await t
            .button(
              mode === "开始" && key === "highlight"
                ? "高亮文本更多选项"
                : label + "更多选项",
            )
            .click();
          if (key === "highlight") {
            await menu.getByRole("menuitem", { name: "扩展色板" }).click();
            mark("扩展色板");
          }
        }
        const panel = await custom(menu);
        const field = (name: string) => panel.getByLabel(name, { exact: true });
        const apply = panel.getByRole("button", { name: "应用" });
        const initial = key === "color" ? "333333" : "000000";
        await expect(field("Hex")).toHaveValue(initial);
        await expect(field("不透明度 A")).toHaveValue("100");
        await field("Hex").fill("");
        await field("Hex").pressSequentially("0000FF");
        await expect(field("不透明度 A")).toHaveValue("100");
        await expect(field("色相")).toHaveValue("240");
        await field("色相").press("Home");
        await expect(field("Hex")).toHaveValue("ff0000");
        const plane = panel.getByRole("button", { name: "饱和度和明度" });
        // The popover repositions when the temporary Hex validation error clears.
        // Hit-test the plane after layout settles before computing its center.
        await plane.hover({ position: { x: 10, y: 10 } });
        const box = await plane.boundingBox();
        if (!box) throw new Error("缺少取色区域");
        await page.mouse.down();
        await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2, {
          steps: 4,
        });
        await page.mouse.up();
        expect(Number(await field("红色 R").inputValue())).toBeCloseTo(128, -1);
        expect(Number(await field("绿色 G").inputValue())).toBeCloseTo(64, -1);
        await plane.press("Shift+ArrowUp");
        expect(Number(await field("红色 R").inputValue())).toBeGreaterThan(145);
        await field("不透明度滑块").press("Home");
        await expect(field("不透明度 A")).toHaveValue("0");
        await field("选择自定义颜色").fill("#2288aa");
        await expect(field("Hex")).toHaveValue("2288aa");
        for (const [name, bad] of [
          ["Hex", "gggggg"],
          ["不透明度 A", "101"],
          ["红色 R", "256"],
        ]) {
          await field(name).fill(bad);
          await expect(apply).toBeDisabled();
          await expect(panel.getByRole("alert")).toBeVisible();
          await field(name).fill(name === "Hex" ? "aa3311" : "20");
          await expect(apply).toBeEnabled();
        }
        await panel.getByRole("button", { name: "取消" }).click();
        await expect(panel).toBeHidden();
        expect(await t.read()).toEqual(before);
        await custom(menu);
        await expect(field("Hex")).toHaveValue(initial);
        await field("红色 R").fill("35");
        await field("绿色 G").fill("87");
        await field("蓝色 B").fill("196");
        await field("不透明度 A").fill("50");
        await expect(field("Hex")).toHaveValue("2357c4");
        await expect(panel.locator("output")).toHaveText("#2357C480");
        if (mode === "开始" && key === "color")
          await info.attach("color-mixer.png", {
            body: await menu.screenshot(),
            contentType: "image/png",
          });
        expect(await t.read()).toEqual(before);
        const updated = await t.commit(async () => {
          await apply.click();
          if (underline) {
            await expect(
              font.locator(".font-settings__preview > span"),
            ).toHaveCSS("text-decoration-color", /rgba\(35, 87, 196, 0.5/);
            expect(await t.read()).toEqual(before);
            await font.getByRole("button", { name: "确定" }).click();
          }
        });
        expect(updated.text).toBe(sample);
        expect(
          updated.runs.map((r) => [r.start, r.end, r.style[key] ?? null]),
        ).toEqual([
          [0, 1, null],
          [1, 8, "#2357c480"],
          [8, 9, null],
        ]);
        expect(await t.commit(() => t.button("撤销").click())).toEqual(
          before.content,
        );
        for (const name of [
          "取消",
          "应用",
          "饱和度和明度",
          "色相",
          "不透明度滑块",
          "选择自定义颜色",
          "Hex",
          "红色 R",
          "绿色 G",
          "蓝色 B",
          "不透明度 A",
        ])
          mark(name);
      } finally {
        await t.remove();
      }
    },
  );
}

const highlights = [
  "ffff00",
  "00ff00",
  "00ffff",
  "ff00ff",
  "0000ff",
  "ff0000",
  "000080",
  "008080",
  "008000",
  "800080",
  "800000",
  "808000",
  "808080",
  "c0c0c0",
  "000000",
];
for (const mode of ["开始", "简约"] as const) {
  test(
    mode + " · 高亮色板逐个设置十五种颜色，清除时保留底纹",
    async ({ page, request }, info) => {
      const t = await setup(page, request, mode);
      try {
        const before = await t.commit(() => t.button("底纹颜色").click());
        const menu = page.getByRole("menu", { name: "文字高亮选择" });
        const open = () =>
          t
            .button(mode === "开始" ? "高亮文本更多选项" : "文字高亮更多选项")
            .click();
        for (const [i, hex] of highlights.entries()) {
          await open();
          const group = menu.getByRole("group", { name: "高亮颜色" });
          const swatches = group.getByRole("menuitemradio");
          await expect(swatches).toHaveCount(15);
          if (!i) {
            const grid = await swatches.evaluateAll((els) =>
              els.map((e) => e.getBoundingClientRect().y),
            );
            expect(new Set(grid).size).toBe(3);
            if (mode === "开始")
              await info.attach("highlight.png", {
                body: await menu.screenshot(),
                contentType: "image/png",
              });
          }
          const item = swatches.nth(i);
          const name = await item.getAttribute("aria-label");
          await expect(item).toHaveAttribute("title", "#" + hex);
          const content = await t.commit(() => item.click());
          expect(content.runs[1].style).toMatchObject({
            highlight: "#" + hex,
            shading: "#ffff00",
          });
          checkedControl("文档", mode + " · 文字高亮", name!);
        }
        await open();
        expect(
          await t.commit(() =>
            menu.getByRole("menuitemradio", { name: "无颜色" }).click(),
          ),
        ).toEqual(before);
      } finally {
        await t.remove();
      }
    },
  );
}

test("多层透明色保存、重开、回填和网页与 DOCX 往返，未确认的色值可用 Esc 放弃", async ({
  page,
  request,
}, info) => {
  const t = await setup(page, request);
  try {
    const inks = {
      color: "#2054a6c0",
      highlight: "#ffff0066",
      shading: "#19a68130",
    };
    for (const [key, trigger] of [
      ["shading", "底纹颜色更多选项"],
      ["highlight", "高亮文本更多选项"],
      ["color", "字体颜色更多选项"],
    ] as const) {
      await select(t.body);
      await t.button(trigger).click();
      const menu = page.locator(".toolbar-color-panel");
      if (key === "highlight")
        await menu.getByRole("menuitem", { name: "扩展色板" }).click();
      const panel = await custom(menu);
      const hex = panel.getByLabel("Hex", { exact: true });
      await hex.fill(inks[key]);
      await t.commit(() => hex.press("Enter"));
    }
    const before = await t.read();
    expect(before.content.runs[1].style).toMatchObject(inks);
    await page.reload();
    await expect(t.body).toHaveText(sample);
    await info.attach("layered.png", {
      body: await t.body.screenshot(),
      contentType: "image/png",
    });
    await select(t.body);
    await t.button("字体颜色更多选项").click();
    const panel = await custom(page.locator(".toolbar-color-panel"));
    await expect(panel.getByLabel("Hex", { exact: true })).toHaveValue(
      "2054a6",
    );
    await expect(panel.getByLabel("不透明度 A", { exact: true })).toHaveValue(
      "75",
    );
    await panel.getByLabel("Hex", { exact: true }).fill("ff1111");
    await page.keyboard.press("Escape");
    await expect(panel).toBeHidden();
    expect(await t.read()).toEqual(before);
    const html = await (await request.get(t.url + "/export/html")).text();
    for (const color of Object.values(inks))
      expect(html.toLowerCase()).toContain(color);
    await info.attach("colors.html", {
      body: Buffer.from(html),
      contentType: "text/html",
    });
    const buffer = await (await request.get(t.url + "/export/docx")).body();
    const xml = strFromU8(unzipSync(buffer)["word/document.xml"]);
    for (const color of Object.values(inks)) expect(xml).toContain(color);
    const mimeType =
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
    await info.attach("colors.docx", { body: buffer, contentType: mimeType });
    const imported = await request.post(api + "import", {
      multipart: { file: { name: "颜色.docx", buffer, mimeType } },
    });
    expect(imported.ok()).toBeTruthy();
    const { id } = await imported.json();
    try {
      const { artifact } = await (
        await request.get(api + id + "/snapshot")
      ).json();
      expect(
        artifact.payload.data.blocks[0].content.runs[1].style,
      ).toMatchObject(inks);
    } finally {
      await deleteFixture(request, { artifactId: id, revision: 1 });
    }
  } finally {
    await t.remove();
  }
});

test("取消自定义颜色恢复原选区，完全透明的黑色与无颜色可区分", async ({
  page,
  request,
}) => {
  const t = await setup(page, request);
  try {
    const menu = page.getByRole("menu", { name: "底纹颜色选择" });
    await t.button("底纹颜色更多选项").click();
    const panel = await custom(menu);
    const hex = panel.getByLabel("Hex", { exact: true });
    await hex.fill("#00000000");
    await t.commit(() => hex.press("Enter"));
    await select(t.body);
    await t.button("底纹颜色更多选项").click();
    const clear = menu.getByRole("menuitemradio", { name: "无颜色" });
    await expect(clear).toHaveAttribute("aria-checked", "false");
    await custom(menu);
    await expect(panel.getByLabel("不透明度 A", { exact: true })).toHaveValue(
      "0",
    );
    await hex.fill("ffbb22");
    await page.keyboard.press("Escape");
    await expect(menu).toBeHidden();
    await expect
      .poll(() => page.evaluate(() => window.getSelection()?.toString()))
      .toBe("🙂字符测试AB");
    expect((await t.read()).content.runs[1].style.shading).toBe("#00000000");
  } finally {
    await t.remove();
  }
});

test("自定义颜色在单元格内只写入原选字符，并可撤销", async ({
  page,
  request,
}) => {
  const file = await createDocumentFixture(request, "单元格调色");
  try {
    await seedTable(request, file.artifactId);
    await openDocument(page, file.artifactId);
    const cells = page.locator('[data-block-id="table"] td');
    await selectText(cells.first(), 1, 3);
    const bar = page.getByRole("tabpanel", { name: "开始", exact: true });
    await bar.getByRole("button", { name: "字体颜色更多选项" }).click();
    const panel = await custom(
      page.getByRole("menu", { name: "字体颜色选择" }),
    );
    await panel.getByLabel("Hex", { exact: true }).fill("11335580");
    await panel.getByRole("button", { name: "应用" }).click();
    const target = cells.first().locator('[data-run-start="1"]');
    await expect(target).toHaveText("bc");
    await expect(target).toHaveCSS("color", /rgba\(17, 51, 85, 0.5/);
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await expect(cells.nth(1).locator('[data-run-start="1"]')).toHaveCount(0);
    await bar.getByRole("button", { name: "撤销", exact: true }).click();
    await expect(target).toHaveCount(0);
    await expect(cells.first()).toHaveText("abcd");
  } finally {
    await deleteFixture(request, file);
  }
});
test("先在光标处设置半透明文字，再输入新字，不影响左右原文", async ({
  page,
  request,
}) => {
  const t = await setup(page, request);
  try {
    await select(t.body, 2, 2);
    const before = await t.read();
    await t.button("字体颜色更多选项").click();
    const panel = await custom(
      page.getByRole("menu", { name: "字体颜色选择" }),
    );
    await panel.getByLabel("Hex", { exact: true }).fill("ff2200aa");
    await panel.getByRole("button", { name: "应用" }).click();
    await expect(panel).toBeHidden();
    expect(await t.read()).toEqual(before);
    await page.keyboard.insertText("彩");
    await expect(t.body).toHaveText("前🙂彩字符测试AB后");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    expect(
      (await t.read()).content.runs.map((r) => [
        r.start,
        r.end,
        r.style.color ?? null,
      ]),
    ).toEqual([
      [0, 2, null],
      [2, 3, "#ff2200aa"],
      [3, 10, null],
    ]);
  } finally {
    await t.remove();
  }
});
