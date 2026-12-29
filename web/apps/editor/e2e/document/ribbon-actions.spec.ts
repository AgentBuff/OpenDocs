import { expectTheme, themeCycle } from "../support/themeChecks.js";
import { test as base, expect, type Page } from "@playwright/test";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { readFile } from "node:fs/promises";
import { createDocumentFixture, deleteFixture, openDocument, waitForPersistedText } from "../support/fixtures.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";

const sample = "国标 2026 中国";
const card = (page: Page) => page.locator(".doc-ribbon__card");
const button = (page: Page, name: string) => card(page).getByRole("button", { name, exact: true });
const tab = (page: Page, name: string) => page.getByRole("tab", { name, exact: true }).click();
const click = (page: Page, name: string) => button(page, name).click();
const menu = async (page: Page, name: string, option: string | RegExp) => {
  await click(page, name);
  await page.getByRole("menuitem", { name: option, exact: true }).click();
};
const mark = (area: string, ...names: string[]) => names.forEach((name) => checkedControl("文档", area, name));
const body = (page: Page) => page.locator(".block-row__content").first();
const test = base.extend<{ doc: Awaited<ReturnType<typeof setup>> }>({
  doc: async ({ request, page }, use) => {
    const file = await createDocumentFixture(request, "专业工具栏 " + crypto.randomUUID().slice(-6));
    try {
      await openDocument(page, file.artifactId);
      await body(page).fill(sample);
      await waitForPersistedText(request, file.artifactId, sample);
      await use(await setup(page, file.artifactId));
    } finally {
      await deleteFixture(request, file);
    }
  },
});
async function setup(page: Page, id: string) {
  const read = async () => {
    const response = await page.request.get("http://127.0.0.1:8788/api/artifacts/" + id + "/snapshot");
    expect(response.ok()).toBeTruthy();
    const { artifact } = (await response.json()) as SnapshotEnvelope;
    if (artifact.payload.kind !== "document") throw Error("文档类型不符");
    return { revision: artifact.revision, model: artifact.payload.data };
  };
  const initial = await read();
  const commit = async (action: () => Promise<unknown>) => {
    const before = await read();
    await action();
    await expect.poll(async () => (await read()).revision).toBe(before.revision + 1);
    return (await read()).model;
  };
  const undo = async (area: string) => {
    await tab(page, "开始");
    expect(await commit(() => click(page, "撤销"))).toEqual(initial.model);
    await body(page).click();
    await tab(page, area);
  };
  return { read, initial, commit, undo, id };
}

for (const area of ["页面", "引用", "视图", "效率工具", "审阅", "公文助手", "转换与图片"])
  test(area + "查找定位与切换简约工具栏", async ({ page, doc }) => {
    await tab(page, area);
    await click(page, "查找");
    const input = page.getByRole("searchbox", { name: "查找内容" });
    await input.fill("中国");
    await expect(page.locator(".document-find output")).toHaveText("1/1");
    await page.getByRole("button", { name: "下一个匹配" }).click();
    await expect.poll(() => page.evaluate(() => String(window.getSelection()))).toBe("中国");
    await page.getByRole("button", { name: "关闭查找" }).click();
    await expect(page.getByRole("tab", { name: area, exact: true })).toHaveAttribute("aria-selected", "true");
    mark(area, "查找");
    const switcher = page.getByRole("button", { name: "工具栏切换" });
    await switcher.click();
    await page.getByRole("menuitem", { name: "简约工具栏" }).click();
    const compact = page.getByRole("toolbar", { name: "文档工具栏" });
    await expect(compact).toBeVisible();
    await switcher.click();
    await page.getByRole("menuitem", { name: "专业工具栏" }).click();
    await expect(card(page)).toBeVisible();
    expect(await doc.read()).toEqual(doc.initial);
    mark(area, "工具栏切换");
  });

test("全屏模式进入、按钮退出、浏览器退出以及权限受限降级", async ({ page, doc }) => {
  await tab(page, "视图");
  const exit = page.locator(".editor__focus-exit");
  const fullscreen = () => page.evaluate(() => document.fullscreenElement === document.documentElement);
  for (const source of ["button", "browser"]) {
    await click(page, "全屏模式");
    await expect.poll(fullscreen).toBe(true);
    await expect(exit).toBeVisible();
    if (source === "button") await exit.click();
    else await page.evaluate(() => document.exitFullscreen());
    await expect(exit).toHaveCount(0);
    await expect.poll(fullscreen).toBe(false);
  }
  await page.evaluate(() => {
    document.documentElement.requestFullscreen = async () => {
      throw new Error("denied");
    };
  });
  await click(page, "全屏模式");
  await expect(exit).toBeVisible();
  await expect(page.getByText("浏览器未允许全屏，已切换为专注模式")).toBeVisible();
  await exit.click();
  await expect(page.locator(".editor__topbar")).toBeVisible();
  expect(await doc.read()).toEqual(doc.initial);
  mark("视图", "全屏模式");
});

test("视图切换版式、分页预览、大纲和全部缩放档位", async ({ page, doc }) => {
  await tab(page, "视图");
  const stage = page.locator(".block-editor__stage");
  for (const [label, value] of [
    ["Web版式", "wide"],
    ["连页视图", "page"],
  ] as const) {
    await click(page, label);
    await expect(stage).toHaveAttribute("data-layout-mode", value);
    mark("视图", label);
  }
  await click(page, "分页视图");
  await expect(stage).toHaveAttribute("data-layout-mode", "paged");
  await expect(stage).toHaveAttribute("data-sheet-count", "1");
  await expect(body(page)).toBeEditable();
  await click(page, "分页预览");
  const preview = page.getByRole("dialog", { name: "分页预览" });
  await expect(preview.locator(".document-preview__frame")).toContainText(sample);
  await preview.getByRole("button", { name: "关闭", exact: true }).click();
  mark("视图", "分页视图","分页预览");
  const toc = page.getByLabel("文档目录", { exact: true });
  const initial = await toc.isVisible();
  for (const state of [!initial, initial]) {
    await menu(page, "大纲", "显示文档大纲");
    await expect(toc).toBeVisible({ visible: state });
  }
  mark("视图", "大纲");
  for (const zoom of [50, 75, 100, 125, 150, 200, 300]) {
    await menu(page, "显示比例", zoom + "%");
    await expect(stage).toHaveCSS("zoom", String(zoom / 100));
  }
  await click(page, "显示100%");
  await expect(stage).toHaveCSS("zoom", "1");
  expect(await doc.read()).toEqual(doc.initial);
  mark("视图", "显示比例", "显示100%");
});

test("视图演示正文、偏好设置与三种主题外观", async ({ page, doc }) => {
  await tab(page, "视图");
  await click(page, "开始演示");
  const dialog = page.getByRole("dialog", { name: "文档演示模式" });
  await dialog.getByRole("button", { name: /下一页/ }).click();
  await expect(dialog.locator(".doc-present__stage")).toContainText(sample);
  await dialog.getByRole("button", { name: /退出演示/ }).click();
  mark("视图", "开始演示");
  await click(page, "偏好设置");
  const prefs = page.getByRole("dialog", { name: "偏好设置" });
  await expect(prefs.getByRole("button", { name: "专业工具栏" })).toHaveClass(/is-active/);
  const group = prefs.getByRole("radiogroup", { name: "主题外观" });
  for (const [, label, id] of themeCycle) {
    const option = group.getByRole("radio", { name: label });
    await option.click();
    await expect(option).toBeChecked();
    await expectTheme(page, label, id);
    mark("偏好设置 · 主题外观", label);
  }
  await prefs.getByRole("button", { name: "关闭" }).click();
  for (const [current, label, id] of themeCycle) {
    await click(page, "主题外观：" + current);
    const menu = page.getByRole("menu", { name: "主题外观" });
    await menu.getByRole("menuitem", { name: label, exact: true }).click();
    await expect(menu).toBeHidden();
    await expectTheme(page, label, id);
    mark("视图 · 主题外观", label);
  }
  expect(await doc.read()).toEqual(doc.initial);
  mark("视图", "偏好设置", "主题外观：纯净白");
});

for (const area of ["效率工具", "审阅"])
  test(area + "纠错建议单项应用且能撤销", async ({ page, doc }) => {
    await body(page).fill("因该完成");
    await expect.poll(async () => (await doc.read()).model.blocks[0]?.content?.text).toBe("因该完成");
    await tab(page, area);
    await click(page, "智能纠错");
    const drawer = page.locator('aside[aria-label="智能纠错"]');
    await expect(drawer).toContainText("应该");
    if (area === "审阅") {
      await menu(page, "显示标记", "显示智能纠错建议");
      await expect(drawer).toBeHidden();
      await click(page, "显示标记");
      const suggestions = page.getByRole("menuitem", { name: "显示智能纠错建议" });
      await expect(suggestions).toContainText("(1)");
      await suggestions.click();
      await expect(drawer).toContainText("应该");
      mark("审阅 · 显示标记", "显示智能纠错建议");
      await drawer.getByRole("button", { name: "关闭" }).click();
      await menu(page, "接受", "打开智能纠错一键修复");
      await expect(drawer).toContainText("应该");
    }
    const fixed = await doc.commit(() => drawer.getByRole("button", { name: "一键修复", exact: true }).click());
    expect(fixed.blocks[0]?.content?.text).toBe("应该完成");
    if (area === "审阅") mark("审阅 · 接受修订", "打开智能纠错一键修复");
    await drawer.getByRole("button", { name: "关闭" }).click();
    await tab(page, "开始");
    const reverted = await doc.commit(() => click(page, "撤销"));
    expect(reverted.blocks[0]?.content?.text).toBe("因该完成");
    mark(area, "智能纠错");
  });

test("效率工具切换 Markdown、快捷工具字数与两个导出入口", async ({ page, doc }) => {
  const area = "效率工具";
  await tab(page, area);
  await click(page, "Markdown");
  await click(page, "插件");
  await expect(page.getByRole("menuitem", { name: "Markdown（已关闭）" })).toBeVisible();
  await page.getByRole("menuitem", { name: "Markdown（已关闭）" }).click();
  await click(page, "插件");
  await expect(page.getByRole("menuitem", { name: "Markdown（已启用）" })).toBeVisible();
  await page.keyboard.press("Escape");
  mark(area, "插件", "Markdown");
  await menu(page, "快捷工具", "字数统计");
  const stats = page.getByRole("dialog", { name: "字数统计详情" });
  await expect(stats.locator("dt", { hasText: "字符数（计空格）" }).locator("..").locator("dd")).toHaveText(
    String(sample.length),
  );
  await page.keyboard.press("Escape");
  mark(area, "快捷工具");
  const waiting = page.waitForEvent("download");
  await click(page, "生成图片");
  const image = await waiting;
  const data = await readFile(await image.path());
  expect(data.subarray(1, 4).toString()).toBe("PNG");
  expect(data.readUInt32BE(16)).toBeGreaterThan(500);
  expect(data.readUInt32BE(20)).toBeGreaterThan(60);
  mark(area, "生成图片");
  await page.evaluate(() => {
    window.print = () => {
      document.body.dataset.printContent = document.querySelector("#document-preview-print")?.textContent ?? "";
      window.dispatchEvent(new Event("afterprint"));
    };
  });
  await menu(page, "PDF转换", "文档转 PDF（打印另存）");
  await expect.poll(() => page.locator("body").getAttribute("data-print-content")).toContain(sample);
  expect(await doc.read()).toEqual(doc.initial);
  mark(area, "PDF转换");
});

test("效率工具插入简历和全文调整各可单步撤销", async ({ page, doc }) => {
  const area = "效率工具";
  await tab(page, area);
  const resume = await doc.commit(() => click(page, "简历助手"));
  expect(resume.blocks[0]).toEqual(doc.initial.model.blocks[0]);
  expect(resume.blocks[1]?.content?.text).toContain("个人简历");
  await doc.undo(area);
  mark(area, "简历助手");
  const result = await doc.commit(async () => {
    await menu(page, "全文调整", "一键删除");
    await page.getByRole("menuitem", { name: "删除文中空格", exact: true }).click();
    await page.getByRole("dialog", { name: "删除文中空格" }).getByRole("button", { name: "确定" }).click();
  });
  expect(result.blocks[0]?.content?.text).toBe("国标2026中国");
  await doc.undo(area);
  mark(area, "全文调整");
});

test("公文助手逐项应用四套模板及展开菜单，不替换原文", async ({ page, doc }) => {
  const area = "公文助手";
  await tab(page, area);
  for (const [title, expected] of [
    ["党政通知：红头版头 · 发文字号 · 标准正文 · 落款版记", "特此通知"],
    ["上行请示：签发人版头 · 事由正文 · 妥否请批示", "专项预算的请示"],
    ["会议纪要：纪要红头 · 议题决议 · 出席与抄送版记", "专题办公会议"],
    ["正式公函：信函红头 · 商洽正文 · 函复致敬", "联调测试"],
    ["展开公文模板", "特此通知"],
  ] as const) {
    const result = await doc.commit(() =>
      title === "展开公文模板" ? menu(page, title, /^党政通知/) : card(page).getByTitle(title, { exact: true }).click(),
    );
    expect(result.blocks[0]).toEqual(doc.initial.model.blocks[0]);
    expect(result.blocks.length).toBeGreaterThan(5);
    expect(result.blocks.map((b) => b.content?.text).join("\n")).toContain(expected);
    await doc.undo(area);
    mark(area, title);
  }
});

test("公文版头、红线、机关、版记与排版逐项读回并撤销", async ({ page, doc }) => {
  const area = "公文助手";
  await tab(page, area);
  for (const [title, option, expected] of [
    ["版头", "上行文（单机关）", "签发人"],
    ["分隔线", "五角星分隔线 ★", "★"],
    ["单个发文机关", /^插入单个/, "××单位办公室"],
    ["联合发文机关", /^插入联合/, "××综合管理部"],
    ["单行版记", /^插入单行/, "印发"],
    ["抄送机关 + 印发机关与日期", /^插入多行/, "抄送："],
  ] as const) {
    const result = await doc.commit(() => menu(page, title.startsWith("抄送机关") ? "多行版记" : title, option));
    expect(result.blocks[0]).toEqual(doc.initial.model.blocks[0]);
    expect(
      result.blocks
        .slice(1)
        .map((b) => b.content?.text)
        .join("\n"),
    ).toContain(expected);
    await doc.undo(area);
    mark(area, title);
  }
  const model = await doc.commit(() => click(page, "一键国标排版"));
  expect(model.pageSetup).toMatchObject({
    width: 595.28,
    height: 841.89,
    marginTop: 104.88,
    marginBottom: 99.21,
    marginLeft: 79.37,
    marginRight: 73.7,
  });
  expect(model.blocks[0]?.presentation).toMatchObject({ firstLineIndent: 2, lineHeight: 1.75, align: "justify" });
  expect(model.blocks[0]?.content?.text).toBe(sample);
  await doc.undo(area);
  mark(area, "一键国标排版");
});

test("页面纸张、方向、边距和设置面板修改相同页面规格", async ({ page, doc }) => {
  const area = "页面";
  await tab(page, area);
  const margins = await doc.commit(() => menu(page, "页边距", /^窄/));
  expect(margins.pageSetup).toMatchObject({ marginTop: 36, marginBottom: 36, marginLeft: 36, marginRight: 36 });
  mark(area, "页边距");
  const paper = await doc.commit(() => menu(page, "页面大小", /^16开/));
  expect(paper.pageSetup).toMatchObject({ width: 521.57, height: 737.01, marginTop: 36 });
  mark(area, "页面大小");
  const horizontal = await doc.commit(() => menu(page, "页面方向", "横向"));
  expect(horizontal.pageSetup).toMatchObject({ height: 521.57, width: 737.01, marginTop: 36 });
  mark(area, "页面方向");
  await click(page, "页面设置");
  const panel = page.locator(".page-setup-panel");
  const updated = await doc.commit(() => panel.getByRole("button", { name: "适中", exact: true }).click());
  expect(updated.pageSetup).toMatchObject({ height: 521.57, width: 737.01, marginTop: 72, marginLeft: 54, marginRight: 54 });
  await page.reload();
  await expect(body(page)).toHaveText(sample);
  expect((await doc.read()).model.pageSetup).toEqual(updated.pageSetup);
  mark(area, "页面设置");
});

test("页面分节页码、页眉页脚和分页符保存", async ({ page, doc }) => {
  await tab(page, "页面");
  const panel = page.getByRole("complementary", { name: "页眉页脚与注释" });
  const apply = () => panel.getByRole("button", { name: "应用到当前节" }).click();
  await menu(page, "页码", "设置页脚页码");
  await panel.getByLabel("在页脚显示页码").check();
  await panel.getByLabel("起始页码").fill("7");
  const first = await doc.commit(apply);
  expect(first.pageSemantics.sections[0]?.pageNumbering?.startAt).toBe(7);
  expect(first.pageSemantics.sections[0]?.footer?.default.segments).toContainEqual({ type: "pageNumber" });
  mark("页面", "页码");
  await panel.getByLabel("关闭页眉页脚与注释").click();
  await menu(page, "页眉页脚", "插入 / 编辑页眉");
  await panel.getByPlaceholder(/输入页眉文字/).fill("文件头");
  await panel.getByPlaceholder(/输入页脚说明/).fill("文件尾");
  const second = await doc.commit(apply);
  const section = second.pageSemantics.sections[0]!;
  expect(section.header?.default.segments).toMatchObject([{ type: "text", content: { text: "文件头" } }]);
  expect(section.footer?.default.segments).toMatchObject([
    { type: "text", content: { text: "文件尾" } },
    { type: "pageNumber" },
  ]);
  mark("页面", "页眉页脚");
  await panel.getByLabel("关闭页眉页脚与注释").click();
  await body(page).click();
  const third = await doc.commit(() => menu(page, "分隔符", "分页符 (⌘↵)"));
  expect(third.blocks[1]?.presentation.pageBreakBefore).toBe(true);
  expect(third.pageSemantics).toEqual(second.pageSemantics);
  mark("页面", "分隔符");
});

test("侧边大纲与标尺只影响当前视图", async ({ page, doc }) => {
  const area = "页面";
  await tab(page, area);
  const ruler=button(page,"标尺");
  await expect(ruler).toBeDisabled();
  await ruler.evaluate(el=>(el as HTMLButtonElement).click());
  await expect(page.getByLabel("文档标尺")).toHaveCount(0);
  checkedGuard("文档",area,"标尺");
  await tab(page,"视图");
  await click(page,"分页视图");
  await tab(page,area);
  for (const [title, locator] of [
    ["大纲", "文档目录"],
    ["标尺", "文档标尺"],
  ] as const) {
    const widget = page.getByLabel(locator, { exact: true });
    const initial = await widget.isVisible();
    for (const state of [!initial, initial]) {
      if (title === "大纲") await menu(page, title, "显示侧边大纲");
      else await click(page, title);
      await expect(widget).toBeVisible({ visible: state });
    }
    mark(area, title);
  }
  expect(await doc.read()).toEqual(doc.initial);
});

test("五种分栏与纸张底色持久化、撤销并还原默认外观", async ({ page, doc }) => {
  await tab(page, "页面");
  const paper = page.locator(".block-editor__page").first();
  for (const [option, columns, count] of [
    ["两栏排布", "two", "2"], ["三栏排布", "three", "3"],
    ["偏左（左窄右宽）", "left", "2"], ["偏右（左宽右窄）", "right", "2"],
    ["一栏（默认）", "single", "1"],
  ] as const) {
    const model = await doc.commit(() => menu(page, "分栏", option));
    await expect(paper).toHaveAttribute("data-column-layout", columns);
    if (columns === "single") {
      await expect(paper).not.toHaveAttribute("data-columns", /./);
      expect(model).toEqual(doc.initial.model);
    } else {
      expect(model.pageSemantics.appearance).toEqual({ columns, shading: "#FFFFFF", watermark: null });
      await expect(paper).toHaveAttribute("data-columns", count);
      if (columns === "left" || columns === "right") {
        const ratio = await paper.locator(".page-column-grid").evaluate(el =>
          el.children[0].getBoundingClientRect().width / el.children[1].getBoundingClientRect().width);
        expect(ratio).toBeCloseTo(columns === "left" ? 0.5 : 2, 2);
      } else await expect(paper.locator(".block-editor__page-body")).toHaveCSS("column-count", count);
    }
    mark("页面 · 分栏", option);
  }
  mark("页面", "分栏");
  for (const [name, shading] of [
    ["护眼绿", "#EDF7EE"], ["羊皮纸", "#FAF4E4"], ["晴空蓝", "#EEF5FC"], ["晨曦粉", "#FDF2F5"],
    ["柔米黄", "#FEFBE8"], ["极简灰", "#F3F5F8"], ["暗夜纸", "#1E2430"], ["纯净白", "#FFFFFF"],
  ]) {
    const model = await doc.commit(() => menu(page, "页面底纹", name));
    expect(model.pageSemantics.appearance?.shading ?? "#FFFFFF").toBe(shading);
    if (name === "护眼绿") await expect(paper).toHaveCSS("background-color", "rgb(237, 247, 238)");
    if (name === "纯净白") expect(model).toEqual(doc.initial.model);
    mark("页面 · 底纹", name);
  }
  await click(page, "页面底纹");
  const custom = await doc.commit(() => page.getByLabel("自定义纸张底色").fill("#abcdec"));
  expect(custom.pageSemantics.appearance?.shading).toBe("#abcdec");
  await doc.undo("页面");
  mark("页面 · 底纹", "自定义纸张底色");
  mark("页面", "页面底纹");
});

test("水印各项设置、取消和移除只改变文档外观", async ({ page, doc }) => {
  const area = "页面 · 水印";
  const modal = page.getByRole("dialog", { name: "文档水印" });
  await tab(page, "页面");
  await click(page, "水印");
  await modal.getByRole("checkbox").check();
  await modal.getByRole("textbox").fill("  ");
  await expect(modal.getByText("应用水印")).toBeDisabled();
  await modal.getByText("关闭").click();
  await expect(modal).toBeHidden();
  expect(await doc.read()).toEqual(doc.initial);
  mark(area, "关闭");
  for (const color of ["#64748B", "#71717A", "#18181B", "#C43D4B", "#168053", "#B45309"]) {
    await click(page, "水印");
    if (color === "#64748B") {
      await expect(modal.getByRole("checkbox")).not.toBeChecked();
      await expect(modal.getByRole("textbox")).toHaveValue("内部资料 · 请勿外传");
    }
    const density = color === "#71717A" ? "sparse" : "dense";
    const label = density === "dense" ? "密集型" : "宽松型";
    await modal.getByRole("checkbox").check();
    await modal.getByText(label).click();
    await modal.getByLabel("水印颜色 " + color).click();
    await modal.getByRole("slider").press("End");
    const model = await doc.commit(() => modal.getByText("应用水印").click());
    expect(model.pageSemantics.appearance?.watermark).toMatchObject({ color, density, opacity: 0.35 });
    mark(area, "水印颜色 " + color);
  }
  mark(area, "宽松型", "密集型", "启用文档背景水印", "水印不透明度", "应用水印");
  await click(page, "水印");
  expect(await doc.commit(() => modal.getByText("清除水印").click())).toEqual(doc.initial.model);
  await expect(page.locator("[data-watermark-text]")).toHaveCount(0);
  mark(area, "清除水印");
});

test("偏左分栏、底纹及文字水印在重开、分页预览与 DOCX 往返中保留原页眉", async ({ page, doc, request }, info) => {
  await tab(page, "插入");
  await menu(page, "页码", "页眉页脚与页码设置");
  const panel = page.getByRole("complementary", { name: "页眉页脚与注释" });
  await panel.getByLabel("页眉内容").fill("年度核对");
  await doc.commit(() => panel.getByRole("button", { name: "应用到当前节" }).click());
  await panel.getByLabel("关闭页眉页脚与注释").click();
  await tab(page, "页面");
  await doc.commit(() => menu(page, "分栏", "偏左（左窄右宽）"));
  await doc.commit(() => menu(page, "页面底纹", "护眼绿"));
  await click(page, "水印");
  const modal = page.getByRole("dialog", { name: "文档水印" });
  const text = '内审 <甲> & "乙"';
  await modal.getByRole("textbox").fill(text);
  await modal.getByText("密集型").click();
  await modal.getByLabel("水印颜色 #168053").click();
  const model = await doc.commit(() => modal.getByText("应用水印").click());
  const appearance = { columns: "left", shading: "#EDF7EE", watermark: { text, density: "dense", color: "#168053", opacity: 0.14 } };
  expect(model.pageSemantics.appearance).toEqual(appearance);
  await page.reload();
  const paper = page.locator(".block-editor__page").first();
  await expect(paper.locator("[data-watermark-text]")).toHaveAttribute("data-watermark-text", text);
  await expect(paper).toHaveCSS("background-color", "rgb(237, 247, 238)");
  await expect(paper).toHaveAttribute("data-column-layout", "left");
  await tab(page,"视图");
  await click(page,"分页预览");
  const preview = page.getByRole("dialog", { name: "分页预览" });
  const sheet = preview.locator(".document-preview__paper").first();
  await expect(sheet).toHaveAttribute("data-watermark-text", text);
  await expect(sheet).toHaveCSS("background-color", "rgb(237, 247, 238)");
  await expect(sheet.locator('[data-column-layout="left"]')).toContainText(sample);
  await expect(sheet).toContainText("年度核对");
  await info.attach("page-appearance.png", { body: await page.screenshot({ animations: "disabled" }), contentType: "image/png" });
  await page.evaluate(() => {
    window.print = () => {
      const printed = document.querySelector<HTMLElement>(".document-preview-print .document-preview__paper");
      if (printed) document.documentElement.dataset.outputPaper = JSON.stringify({
        text: printed.querySelector(".document-preview__slice")?.textContent,
        watermark: printed.dataset.watermarkText,
        shading: printed.style.backgroundColor,
      });
    };
  });
  await preview.getByRole("button", { name: "打印 / 另存 PDF" }).click();
  await expect(page.locator("html")).toHaveAttribute("data-output-paper", JSON.stringify({
    text: sample, watermark: text, shading: "rgb(237, 247, 238)",
  }));
  await preview.getByRole("button", { name:"关闭", exact:true }).click();
  const base = "http://127.0.0.1:8788/api/artifacts";
  const exported = await request.get(base + "/" + doc.id + "/export/docx");
  expect(exported.ok()).toBeTruthy();
  const file = { name: "page-appearance.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", buffer: await exported.body() };
  await info.attach(file.name, { body: file.buffer, contentType: file.mimeType });
  const imported = await request.post(base + "/import", { multipart: { file } });
  expect(imported.ok(), await imported.text()).toBeTruthy();
  const { id } = await imported.json();
  try {
    const { initial } = await setup(page, id);
    expect(initial.model.pageSemantics.appearance).toEqual(appearance);
    expect(initial.model.pageSemantics.sections[0]?.header).toEqual(model.pageSemantics.sections[0]?.header);
    expect(initial.model.blocks[0].content?.text).toBe(sample);
  } finally {
    await deleteFixture(request, { artifactId: id, revision: 1 });
  }
  mark("页面 · 水印", "水印文字（最多 20 字）");
  mark("页面", "水印");
});

test("页面书签与引用书签打开同一条持久记录", async ({ page, doc }) => {
  await tab(page, "页面");
  await click(page, "书签");
  const panel = page.getByRole("complementary", { name: "书签与引用" });
  await panel.getByLabel("书签名称").fill("样本锚点");
  const changed = await doc.commit(() => panel.getByRole("button", { name: "添加书签" }).click());
  expect(changed.references.bookmarks).toMatchObject([{ blockId: doc.initial.model.root[0], name: "样本锚点" }]);
  mark("页面", "书签");
  await page.reload();
  await expect(body(page)).toHaveText(sample);
  await tab(page, "引用");
  await click(page, "书签引用");
  const empty = await doc.commit(() => panel.getByRole("button", { name: "删除书签 样本锚点" }).click());
  expect(empty.references.bookmarks).toEqual([]);
  mark("引用", "书签引用");
});

test("引用目录插入后刷新不重复写入、独立设置和分隔线", async ({ page, doc }) => {
  const area = "引用";
  await tab(page, area);
  for (const name of ["更新目录","设置目录"]){
    const control=button(page,name);
    await expect(control).toBeDisabled();
    await control.evaluate(el=>(el as HTMLButtonElement).click());
    await expect(page.getByRole("dialog",{name:"设置目录"})).toHaveCount(0);
    await expect(page.getByLabel("文档内嵌目录")).toHaveCount(0);
    expect(await doc.read()).toEqual(doc.initial);
    checkedGuard("文档",area,name);
  }
  await click(page,"自定义目录");
  const form=page.getByRole("dialog",{name:"设置目录"});
  await expect(form.getByRole("button",{name:"插入目录"})).toBeVisible();
  await form.getByRole("button",{name:"取消"}).click();
  expect(await doc.read()).toEqual(doc.initial);
  mark(area,"自定义目录");
  const model = await doc.commit(() => click(page, "目录"));
  expect(model.blocks[1]?.kind).toMatchObject({ type: "extension", typeId: "oo.toc" });
  mark(area, "目录");
  const before = await doc.read();
  await click(page, "更新目录");
  await expect(page.getByText(/已刷新文档目录/)).toBeVisible();
  expect(await doc.read()).toEqual(before);
  mark(area, "更新目录");
  const toc = page.getByLabel("文档目录", { exact: true });
  const initial = await toc.isVisible();
  const dialog = page.getByRole("dialog", { name: "设置目录" });
  await click(page, "设置目录");
  await expect(dialog.getByLabel("目录标题")).toHaveValue("文档目录");
  await dialog.getByLabel("目录标题").fill("取消更改");
  await dialog.getByRole("button", { name: "取消" }).click();
  await expect(dialog).toHaveCount(0);
  await expect(toc).toBeVisible({ visible: initial });
  expect(await doc.read()).toEqual(before);
  checkedControl("文档", "引用 · 设置目录", "取消");
  mark(area, "设置目录");
  await body(page).click();
  const result = await doc.commit(() => menu(page, "分隔线", /^标准细实线/));
  expect(result.blocks.find((b) => b.id === result.root[1])?.kind.type).toBe("divider");
  mark(area, "分隔线");
  const saved = await doc.read();
  await tab(page, "审阅");
  await click(page, "限制编辑");
  await page.getByRole("dialog", { name: "限制编辑" }).getByRole("button", { name: "仅本窗口只读" }).click();
  await tab(page, area);
  for (const label of ["目录", "更新目录", "设置目录"]) {
    const action = button(page, label);
    await expect(action).toBeDisabled();
    await action.evaluate(el => (el as HTMLButtonElement).click());
    await expect(dialog).toHaveCount(0);
    await expect(page.getByLabel("文档内嵌目录")).toHaveCount(1);
    expect(await doc.read()).toEqual(saved);
    checkedGuard("文档", area, label);
  }
});

for (const [name, key] of [
  ["脚注", "footnotes"],
  ["尾注", "endnotes"],
] as const)
  test("引用" + name + "空时提示，插入后按正反方向循环定位", async ({ page, doc }) => {
    const area = "引用";
    await tab(page, area);
    const panel = page.getByRole("complementary", { name: "页眉页脚与注释" });
    for (const prefix of ["上一条", "下一条"]) {
      const control = button(page, prefix + name);
      await expect(control).toBeEnabled();
      await control.click();
      await expect(page.getByText("当前文档暂无"+name,{exact:true})).toBeVisible();
      await expect(panel).toHaveCount(0);
      expect(await doc.read()).toEqual(doc.initial);
    }
    for (let i = 1; i <= 2; i++) {
      const model = await doc.commit(() => click(page, "插入" + name));
      const notes = model.pageSemantics[key];
      expect(notes).toHaveLength(i);
      expect(notes[i - 1]?.anchor.blockId).toEqual(doc.initial.model.root[0]);
      await expect(panel.getByRole("radio", { name })).toHaveAttribute("aria-checked", "true");
      await expect(panel.getByRole("button", { name: name + " " + i, exact: true })).toHaveAttribute(
        "aria-current",
        "location",
      );
    }
    mark(area, "插入" + name);
    const before = await doc.read();
    for (const [prefix, index] of [
      ["下一条", 1],
      ["上一条", 2],
      ["上一条", 1],
      ["下一条", 2],
    ] as const) {
      await click(page, prefix + name);
      const current = panel.locator('[aria-current="location"]');
      await expect(current).toHaveText(name + " " + index);
      await expect(current).toBeInViewport();
      mark(area, prefix + name);
    }
    expect(await doc.read()).toEqual(before);
  });

const reviewPanel = (page: Page) => page.getByRole("complementary", { name: "文档审阅" });
const selectText = async (page: Page, start: number, end: number) => {
  await body(page).evaluate(
    (el, range) => {
      const locate = (offset: number): [Node, number] => {
        const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
        while (walker.nextNode()) {
          const length = walker.currentNode.textContent!.length;
          if (offset <= length) return [walker.currentNode, offset];
          offset -= length;
        }
        throw new Error("选区超出正文范围");
      };
      window.getSelection()!.setBaseAndExtent(...locate(range.start), ...locate(range.end));
      document.dispatchEvent(new Event("selectionchange"));
    },
    { start, end },
  );
};
test("审阅统计、标记显隐与解除本窗口只读", async ({ page, doc }) => {
  const area = "审阅";
  const panel = reviewPanel(page);
  await tab(page, area);
  await click(page, "字数统计");
  const stats = page.getByRole("dialog", { name: "字数统计详情" });
  await expect(stats.locator("dt", { hasText: "字符数（计空格）" }).locator("..").locator("dd")).toHaveText(
    String(sample.length),
  );
  await page.keyboard.press("Escape");
  mark(area, "字数统计");
  await menu(page, "显示标记", "显示批注与修订面板");
  await expect(panel).toBeVisible();
  mark(area, "显示标记");
  mark("审阅 · 显示标记", "显示批注与修订面板");
  await menu(page, "标记选项", "最终状态（隐藏批注）");
  const preview = page.getByRole("dialog", { name: "修订预览" });
  await expect(preview.getByRole("article", { name: "最终正文" })).toContainText(sample);
  await expect(preview.getByRole("button", { name: "接受建议" })).toHaveCount(0);
  await page.keyboard.press("Escape");
  await expect(preview).toBeHidden();
  mark("审阅 · 标记选项", "最终状态（隐藏批注）");
  await menu(page, "标记选项", "显示标记的最终状态");
  await expect(preview.getByRole("article", { name: "带标记的正文" })).toContainText(sample);
  await expect(preview).toContainText("暂无待处理的修订建议");
  for (const name of ["上一处修订", "下一处修订", "接受建议", "拒绝建议"]) {
    await expect(preview.getByRole("button", { name, exact: true })).toBeDisabled();
    checkedGuard("文档", "审阅 · 修订预览", name);
  }
  await preview.getByRole("button", { name: "关闭预览" }).click();
  await expect(panel).toBeVisible();
  mark("审阅 · 标记选项", "显示标记的最终状态");
  await panel.getByRole("button", { name: "关闭", exact: true }).click();
  await menu(page, "标记选项", "显示原始历史版本");
  const history = page.getByRole("complementary", { name: "历史版本" });
  await expect(history).toContainText("版本 " + doc.initial.revision + "（当前）");
  await history.getByRole("button", { name: "关闭", exact: true }).click();
  await menu(page, "拒绝", "查看历史快照回退");
  await expect(history).toContainText("版本 " + doc.initial.revision + "（当前）");
  await history.getByRole("button", { name: "关闭", exact: true }).click();
  mark("审阅 · 拒绝修订", "查看历史快照回退");
  mark(area, "标记选项");
  mark("审阅 · 标记选项", "显示原始历史版本");
  await click(page, "限制编辑");
  await page.getByRole("dialog", { name: "限制编辑" }).getByRole("button", { name: "仅本窗口只读" }).click();
  await expect(body(page)).not.toBeEditable();
  await expect(button(page, "修订模式")).toBeDisabled();
  await click(page, "解除保护");
  await expect(body(page)).toBeEditable();
  expect(await doc.read()).toEqual(doc.initial);
  mark(area, "限制编辑");
});

test("修订模式保护原文，提交两处建议，前后定位并分别拒绝和接受", async ({ page, doc }) => {
  const area = "审阅";
  const panel = reviewPanel(page);
  const thread = (text: string) => panel.locator("[data-review-thread-id]").filter({ hasText: text });
  await tab(page, area);
  for(const name of ["上一条","下一条"]){
    const action=button(page,name);
    await expect(action).toBeDisabled();
    await action.evaluate(el=>(el as HTMLButtonElement).click());
    await expect(panel).not.toBeVisible();
    expect(await doc.read()).toEqual(doc.initial);
    checkedGuard("文档",area,name);
  }
  await click(page, "修订模式");
  await expect(panel).toBeVisible();
  await expect(body(page)).not.toBeEditable();
  await expect(page.getByTitle("点击关闭修订模式")).toBeVisible();
  await tab(page, "开始");
  await selectText(page, 0, 2);
  for (const name of ["加粗", "斜体", "下划线", "下划线更多选项", "删除线", "字符间距", "字符缩放", "上标下标", "增大字号", "减小字号"]) await expect(button(page, name)).toBeEnabled();
  await expect(button(page, "清除格式")).toBeDisabled();
  await tab(page, area);
  for (const [start, end, original, next, reason] of [
    [0, 2, "国标", "标准", "调整表述"],
    [3, 7, "2026", "2030", "更正年份"],
  ] as const) {
    await selectText(page, start, end);
    await panel.getByRole("button", { name: "使用当前选区" }).click();
    await panel.getByPlaceholder("评论内容，可使用 @用户ID").fill(reason);
    await panel.getByPlaceholder("建议替换为…").fill(next);
    await panel.getByRole("button", { name: "提出建议" }).click();
    await expect(thread(reason).locator("del")).toHaveText(original);
    await expect(thread(reason).locator("ins")).toHaveText(next);
    mark("审阅 · 批注与建议", "使用当前选区", "评论内容", "建议替换为", "提出建议");
    await expect(thread(reason).getByRole("button", { name: "接受", exact: true })).toBeEnabled();
    expect(await doc.read()).toEqual(doc.initial);
  }
  await click(page, "修订模式");
  await expect(body(page)).toBeEditable();
  mark(area, "修订模式");
  const current = panel.locator('[aria-current="location"]');
  const targets = await panel
    .locator("[data-review-thread-id]")
    .evaluateAll((items) => items.map((item) => item.getAttribute("data-review-thread-id")));
  expect(targets).toHaveLength(2);
  for (const [label, index] of [
    ["下一条", 0],
    ["上一条", 1],
    ["下一条", 0],
  ] as const) {
    await click(page, label);
    await expect(current).toHaveAttribute("data-review-thread-id", targets[index]!);
    await expect(current).toBeInViewport();
    const quote = await current.locator("del").innerText();
    await expect.poll(() => page.evaluate(() => String(window.getSelection()))).toBe(quote);
    mark(area, label);
  }
  for (const [label, reason] of [
    ["拒绝", "更正年份"],
    ["接受", "调整表述"],
  ] as const) {
    await panel.getByRole("button", { name: "关闭", exact: true }).click();
    await menu(page, label, "在审阅面板中" + label + "修订");
    await thread(reason).getByRole("button", { name: label, exact: true }).click();
    await expect(thread(reason)).toContainText("已" + label);
    mark("审阅 · " + label + "修订", "在审阅面板中" + label + "修订");
    if (label === "拒绝") {
      expect(await doc.read()).toEqual(doc.initial);
      await click(page,"下一条");
      await expect(current).toContainText("调整表述");
    } else {
      for(const name of ["上一条","下一条"]) await expect(button(page,name)).toBeDisabled();
      await expect(body(page)).toHaveText("标准 2026 中国");
      const saved = await doc.read();
      expect(saved.revision).toBe(doc.initial.revision + 1);
      expect(saved.model.blocks[0]?.content?.text).toBe("标准 2026 中国");
    }
    mark(area, label);
  }
});

test("转换与图片直接生成长图、打印 PDF、应用简历和个性装扮", async ({ page, doc }) => {
  const area = "转换与图片";
  await tab(page, area);
  const waiting = page.waitForEvent("download");
  await click(page, "生成图片");
  const png = await readFile(await (await waiting).path());
  expect(png.subarray(1, 4).toString()).toBe("PNG");
  expect(png.readUInt32BE(16)).toBeGreaterThan(500);
  mark(area, "生成图片");
  await page.evaluate(() => {
    window.print = () => {
      document.body.dataset.printContent = document.querySelector("#document-preview-print")?.textContent ?? "";
      window.dispatchEvent(new Event("afterprint"));
    };
  });
  for (const name of ["PDF转换", "导出为PDF"]) {
    await page.evaluate(() => delete document.body.dataset.printContent);
    if (name === "PDF转换") await menu(page, name, "文档转 PDF（打印另存）");
    else await click(page, name);
    await expect.poll(() => page.locator("body").getAttribute("data-print-content")).toContain(sample);
    const preview = page.getByRole("dialog", { name: "分页预览" });
    await preview.getByRole("button", { name: "关闭", exact: true }).click();
    await expect(preview).toBeHidden();
    mark(area, name);
  }
  await click(page, "个性装扮");
  const panel = page.getByRole("complementary", { name: "个性装扮" });
  await expect(panel.getByRole("button", { name: "默认" })).toHaveAttribute("aria-pressed", "true");
  await click(page, "个性装扮");
  await expect(panel).toBeHidden();
  expect(await doc.read()).toEqual(doc.initial);
  mark(area, "个性装扮");
  const resume = await doc.commit(() => click(page, "简历助手"));
  expect(resume.blocks[1]?.content?.text).toContain("个人简历");
  await doc.undo(area);
  mark(area, "简历助手");
});
