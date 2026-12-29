import { checkHeaderThemes, expectTheme, themeCycle } from "../support/themeChecks.js";
import { test as base, expect, type Page } from "@playwright/test";
import { readFile } from "node:fs/promises";
import { insertFixture } from "../support/insertFixture.js";
import { createDocumentFixture, deleteFixture } from "../support/fixtures.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";

const api = "http://127.0.0.1:8788/api/artifacts/";
const fixture = (request: Parameters<typeof insertFixture>[0], page: Page) => insertFixture(request, page, "presentation");
type Deck = Awaited<ReturnType<typeof fixture>>;
const test = base.extend<{ deck: Deck }>({
  deck: async ({ request, page }, use) => {
    const deck = await fixture(request, page);
    try {
      await use(deck);
    } finally {
      await deck.remove();
    }
  },
});
const mark = (area: string, ...labels: string[]) => labels.forEach((label) => checkedControl("幻灯片", area, label));
const tab = (page: Page, name: string) => page.getByRole("tab", { name, exact: true }).click();
const button = (page: Page, name: string) => page.getByRole("button", { name, exact: true });
const bar = (page: Page, name: string) => page.getByRole("toolbar", { name: name + "工具栏" });
const control = (page: Page, area: string, label: string) => {
  if (area === "文件菜单") return page.getByRole("menuitem", { name: label, exact: true });
  if (area === "顶栏") return button(page, label);
  const ribbon = bar(page, area);
  if (label === "切换时长") return ribbon.getByLabel(label);
  return ribbon.getByRole("button", { name: label, exact: true }).or(ribbon.getByRole("link", { name: label, exact: true }));
};
const open = async (page: Page, area: string) => {
  if (area === "文件菜单") await button(page, "文件").click();
  else if (area !== "顶栏") await tab(page, area);
};
const action = async (page: Page, area: string, name: string) => {
  await open(page, area);
  await control(page, area, name).click();
};
const stage = (page: Page) => page.locator(".presentation-studio__stage");
const add = async (page: Page, deck: Deck) => {
  await deck.commit(() => action(page, "开始", "创建首张幻灯片"));
  return deck.commit(() => control(page, "开始", "文本框").click());
};
async function two(page: Page, deck: Deck) {
  await add(page, deck);
  await deck.commit(() => control(page, "开始", "新建幻灯片").click());
  await deck.commit(() => control(page, "开始", "文本框").click());
  await stage(page).locator(".presentation-studio__node").first().dblclick();
  const editor = page.getByLabel("编辑文本对象");
  await editor.fill("第二页内容");
  await deck.commit(() => editor.press("ControlOrMeta+Enter"));
}
const downloads: Record<string, Record<string, string>> = {
  文件菜单: {
    "导出 PowerPoint (.pptx)": "pptx",
    "导出 HTML 讲义 (.html)": "html",
    "导出 Markdown 大纲 (.md)": "md",
    "导出当前页图片 (.png)": "png",
    "打印 / 另存 PDF": "print",
  },
  放映: { "导出讲义 HTML": "html", 打印讲义: "print" },
  效率工具: {
    "导出单页 PNG": "png",
    "导出 HTML": "html",
    "导出 Markdown": "md",
    "下载 PPTX": "pptx",
    "打印 / PDF": "print",
  },
  模板与导出: { "下载 PPTX": "pptx", "导出 HTML": "html", "导出 Markdown": "md", 生成图片: "png" },
};
test("无页面时禁止放映、动画、切换和导出，打开菜单不产生事务", async ({ page, deck }) => {
  const before = await deck.snapshot();
  const attempts: string[] = [];
  page.on("download", (d) => attempts.push(d.url()));
  page.on("request", (r) => {
    if (r.url().includes("/transactions")) attempts.push(r.url());
  });
  await page.evaluate(() => {
    window.print = () => {
      document.body.dataset.print = "called";
    };
  });
  const disabled: Record<string, string[]> = {
    顶栏: ["▶ 放映"],
    美化: ["应用配色：商务深蓝", "应用配色：活力暖橙", "应用配色：自然翠绿", "统一字体", "设置背景"],
    切换: ["无切换", "淡化", "推进", "擦除", "应用到全部", "切换时长"],
    动画: ["出现", "淡入", "飞入", "擦除", "动画窗格", "播放预览"],
    放映: ["从头播放", "从当前页播放", "演讲者视图"],
    审阅: ["添加评论", "查找替换"],
    效率工具: ["查找替换"],
    模板与导出: [],
    文件菜单: [],
  };
  for (const [area, names] of Object.entries(disabled)) {
    await open(page, area);
    for (const name of [...names, ...Object.keys(downloads[area] ?? {})]) {
      const target = control(page, area, name);
      await expect(target).toBeDisabled();
      await target.evaluate((el) => (el as HTMLButtonElement).click());
      checkedGuard("幻灯片", area, name);
    }
    await expect(page.getByRole("dialog")).toHaveCount(0);
  }
  expect(await deck.snapshot()).toEqual(before);
  expect(attempts).toEqual([]);
  await expect(page.locator("body")).not.toHaveAttribute("data-print", "called");
  await expect(page.locator(".presentation-playback")).toHaveCount(0);
});

test("切换时长独立于页面，应用到全部支持清除、撤销和重开", async ({ page, deck }) => {
  await two(page, deck);
  const buttonFor = (name: string) => control(page, "切换", name);
  await tab(page, "切换");
  const duration = buttonFor("切换时长");
  await duration.click();
  await page.getByRole("option", { name: "0.8 秒", exact: true }).click();
  for (const [label, kind] of [
    ["淡化", "fade"],
    ["推进", "push"],
    ["擦除", "wipe"],
  ] as const) {
    const model = await deck.commit(() => buttonFor(label).click());
    expect(model.slides[1]!.transition).toEqual({ kind, durationMs: 800 });
    expect(model.slides[0]!.transition).toBeNull();
    await expect(buttonFor(label)).toHaveAttribute("aria-pressed", "true");
    mark("切换", label);
  }
  await duration.click();
  const adjusted = await deck.commit(() => page.getByRole("option", { name: "1.2 秒", exact: true }).click());
  expect(adjusted.slides[1]!.transition?.durationMs).toBe(1200);
  await page.locator(".presentation-studio__thumbnail").first().click();
  await expect(duration).toContainText("0.5 秒");
  await page.locator(".presentation-studio__thumbnail").last().click();
  await expect(duration).toContainText("1.2 秒");
  mark("切换", "切换时长");
  mark("切换 · 时长", "0.8 秒", "1.2 秒");
  for (const [label, ms] of [
    ["0.3 秒", 300],
    ["0.5 秒", 500],
    ["1.2 秒", 1200],
  ] as const) {
    await duration.click();
    const model = await deck.commit(() => page.getByRole("option", { name: label, exact: true }).click());
    expect(model.slides[1]!.transition).toEqual({ kind: "wipe", durationMs: ms });
    if (ms !== 1200) mark("切换 · 时长", label);
  }
  const all = await deck.commit(() => buttonFor("应用到全部").click());
  expect(all.slides.map((s) => s.transition)).toEqual(Array(2).fill({ kind: "wipe", durationMs: 1200 }));
  const single = await deck.commit(() => buttonFor("无切换").click());
  expect(single.slides[0]!.transition?.kind).toBe("wipe");
  expect(single.slides[1]!.transition).toBeNull();
  const cleared = await deck.commit(() => buttonFor("应用到全部").click());
  expect(cleared.slides.map((s) => s.transition)).toEqual([null, null]);
  expect((await deck.commit(() => action(page, "开始", "撤销"))).slides).toEqual(single.slides);
  await page.reload();
  await tab(page, "切换");
  await expect(buttonFor("擦除")).toHaveAttribute("aria-pressed", "true");
  mark("切换", "应用到全部", "无切换");
});

test("四种动画保存目标与顺序，窗格和预览使用当前页", async ({ page, deck }) => {
  await two(page, deck);
  const target = stage(page).locator(".presentation-studio__node").first();
  await target.click();
  await tab(page, "动画");
  for (const [label, preset] of [
    ["出现", "appear"],
    ["淡入", "fade"],
    ["飞入", "flyIn"],
    ["擦除", "wipe"],
  ] as const) {
    const model = await deck.commit(() => control(page, "动画", label).click());
    const slide = model.slides[1]!;
    expect(slide.timeline.entries.at(-1)).toMatchObject({ targetNodeId: slide.nodes[0]!.id, preset, trigger: "onClick" });
    expect(model.slides[0]!.timeline.entries).toHaveLength(0);
    mark("动画", label);
  }
  await control(page, "动画", "动画窗格").click();
  await expect(page.getByLabel("4 个动画", { exact: true })).toBeVisible();
  mark("动画", "动画窗格");
  const before = await deck.snapshot();
  await control(page, "动画", "播放预览").click();
  await expect(page.getByRole("group", { name: "当前幻灯片，点击播放下一步" })).toBeVisible();
  await page.keyboard.press("ArrowRight");
  await expect(page.locator(".presentation-playback__slide").first()).toContainText("第二页内容");
  await page.keyboard.press("Escape");
  expect(await deck.snapshot()).toEqual(before);
  mark("动画", "播放预览");
});

test("主题应用到全部页面，单页配色只改目标页并保留默认主题", async ({ page, deck }) => {
  for (let i = 0; i < 2; i++)
    await deck.commit(async () => {
      await deck.insert("模板页面");
      await deck.item("封面页").click();
    });
  await tab(page, "美化");
  const names = ["商务深蓝", "活力暖橙", "自然翠绿", "极客深蓝", "雅致紫韵", "极简石墨"];
  const colors = ["#2458d3", "#e8590c", "#0f8b6d", "#6366f1", "#6d28d9", "#1e293b"];
  const accent = (hex: string) => ({
    type: "rgba",
    value: { r: parseInt(hex.slice(1, 3), 16), g: parseInt(hex.slice(3, 5), 16), b: parseInt(hex.slice(5, 7), 16), a: 255 },
  });
  const checkSlide = (slide: Awaited<ReturnType<Deck["snapshot"]>>["model"]["slides"][number], i: number) => {
    expect(slide.nodes.find((n) => n.name === "顶部装饰条")?.kind).toMatchObject({
      data: { style: { fill: { type: "solid", value: accent(colors[i]!) } } },
    });
    expect(slide.nodes.some((n) => n.kind.type === "text" && n.kind.data.frame.body.text.includes("年度项目"))).toBe(true);
  };
  for (const i of [1, 2, 0, 3, 4, 5]) {
    const label = "主题 " + names[i];
    const changed = await deck.commit(() => control(page, "美化", label).click());
    expect(changed.theme.name).toBe(names[i]);
    for (const slide of changed.slides) checkSlide(slide, i);
    if (i === 3) {
      const title = changed.slides[1]!.nodes.find((n) => n.kind.type === "text")!;
      expect(title.kind).toMatchObject({ data: { frame: { body: { runs: [{ style: { color: accent("#f8fafc") } }] } } } });
    }
    mark("美化", label);
  }
  for (const i of [0, 1, 2]) {
    const before = await deck.snapshot();
    const label = "应用配色：" + names[i];
    const changed = await deck.commit(() => control(page, "美化", label).click());
    expect(changed.theme).toEqual(before.model.theme);
    expect(changed.slides[0]).toEqual(before.model.slides[0]);
    checkSlide(changed.slides[1]!, i);
    mark("美化", label);
  }
  await page.reload();
  await expect(page.locator(".ppt-statusbar")).toContainText("极简石墨");
  checkSlide((await deck.snapshot()).model.slides[1]!, 2);
});

test("统一字体作用于两页，比例预设、背景与母版面板可用", async ({ page, deck }) => {
  await two(page, deck);
  await tab(page, "美化");
  const tool = (name: string) => control(page, "美化", name);
  for (const family of ["PingFang SC", "Microsoft YaHei", "Noto Sans SC", "Inter", "Georgia", "JetBrains Mono"]) {
    await tool("统一字体").click();
    const model = await deck.commit(() => deck.item(family).click());
    for (const slide of model.slides)
      expect(slide.nodes[0]?.kind).toMatchObject({
        data: { frame: { body: { runs: [{ style: { fontFamily: family } }] } } },
      });
    mark("美化 · 统一字体", family);
  }
  mark("美化", "统一字体");
  for (const [label, ratio] of [
    ["标准 4:3", 4 / 3],
    ["宽屏 16:9（推荐）", 16 / 9],
  ] as const) {
    await tool("幻灯片比例").click();
    const model = await deck.commit(() => deck.item(label).click());
    expect(model.pageSpec.width / model.pageSpec.height).toBeCloseTo(ratio);
    const rect = await stage(page).boundingBox();
    expect(rect!.width / rect!.height).toBeCloseTo(ratio, 1);
    mark("美化 · 幻灯片比例", label);
  }
  mark("美化", "幻灯片比例");
  await tool("设置背景").click();
  const solid = page.getByRole("checkbox", { name: "使用纯色背景" });
  await solid.click();
  const enabled = await solid.isChecked();
  const result = await deck.commit(() => button(page, "应用背景").click());
  expect(result.slides[1]!.background?.type).toBe(enabled ? "solid" : "none");
  mark("美化", "设置背景");
  await tool("母版与版式").click();
  await expect(button(page, "应用页面比例")).toBeVisible();
  await expect(button(page, "应用主题")).toBeVisible();
  mark("美化", "母版与版式");
});

test("顶栏更名再改回原名、刷新同步、切换主题与返回工作台", async ({ page, request, deck }) => {
  await add(page, deck);
  const meta = async () => (await request.get(api + deck.id)).json();
  const original = (await meta()).title;
  const title = page.getByLabel("演示文稿标题");
  for (const next of ["财务计划", original]) {
    await title.fill(" " + next + " ");
    await title.press("Enter");
    await expect.poll(async () => (await meta()).title).toBe(next);
    await expect(title).toHaveValue(next);
  }
  mark("顶栏", "演示文稿标题");
  const before = await deck.snapshot();
  const reading = page.waitForResponse(
    (r) => r.request().method() === "GET" && new URL(r.url()).pathname.endsWith("/" + deck.id + "/snapshot"),
  );
  await deck.button("刷新").click();
  expect((await reading).ok()).toBe(true);
  await expect(stage(page)).toContainText("双击输入文本");
  mark("顶栏", "刷新");
  await checkHeaderThemes(page, "幻灯片");
  expect(await deck.snapshot()).toEqual(before);
  await deck.button("所有文件").click();
  await expect(deck.button("工作台概览")).toBeVisible();
  expect(new URL(page.url()).searchParams.has("doc")).toBe(false);
  mark("顶栏", "所有文件");
});

for (const area of ["顶栏", "文件菜单"])
  test(area + "新建空文稿不覆盖当前内容", async ({ page, request, deck }) => {
    await add(page, deck);
    const before = await deck.snapshot();
    const creation = page.waitForResponse(
      (r) => r.request().method() === "POST" && new URL(r.url()).pathname === "/api/artifacts",
    );
    await action(page, area, "新建演示文稿");
    const { id } = await (await creation).json();
    expect(id).toBeTruthy();
    expect(id).not.toBe(deck.id);
    try {
      await expect(page).toHaveURL(new RegExp(id));
      await expect(deck.button("创建首张幻灯片")).toBeEnabled();
      const artifact = (await (await request.get(api + id + "/snapshot")).json()).artifact;
      expect(artifact.payload.kind).toBe("presentation");
      expect(artifact.payload.data.slides).toHaveLength(0);
      expect(await deck.snapshot()).toEqual(before);
      mark(area, "新建演示文稿");
    } finally {
      await deleteFixture(request, { artifactId: id, revision: 1 });
    }
  });

test("从各工具栏打开模板、信息和快捷键，不写入文稿", async ({ page, deck }) => {
  await add(page, deck);
  const before = await deck.snapshot();
  for (const area of ["美化", "效率工具", "模板与导出", "文件菜单"]) {
    const name = area === "文件菜单" ? "免费 PPT 模板库…" : "免费模板库";
    await action(page, area, name);
    const dialog = page.getByRole("dialog", { name: "免费演示模板库" });
    await expect(dialog.getByRole("button", { name: "商业汇报与项目总结" })).toBeEnabled();
    await dialog.getByRole("button", { name: "关闭", exact: true }).click();
    await expect(dialog).toHaveCount(0);
    mark(area, name);
  }
  for (const name of ["关闭模板库", "关闭"]) {
    await deck.insert("整套模板");
    const dialog = page.getByRole("dialog", { name: "免费演示模板库" });
    await dialog.getByRole("button", { name, exact: true }).click();
    await expect(dialog).toHaveCount(0);
    mark("整套模板", name);
  }
  for (const area of ["文件菜单", "审阅"]) {
    await action(page, area, "文稿信息");
    const info = page.getByRole("dialog", { name: "演示文稿信息" });
    await expect(info).toContainText("插入操作回归");
    await expect(info).toContainText("1 页");
    await deck.button("关闭文稿信息").click();
    mark(area, "文稿信息");
    const label = area === "审阅" ? "快捷键" : "快捷键指南";
    await action(page, area, label);
    await expect(page.getByRole("dialog", { name: "快捷键指南" })).toContainText("撤销");
    await deck.button("关闭快捷键指南").click();
    mark(area, label);
  }
  expect(await deck.snapshot()).toEqual(before);
});

test("链接关闭与取消不写入，在线文档自定义显示文字保留正确地址", async ({ page, request, deck }) => {
  const title = "引用目标-" + deck.id;
  const target = await createDocumentFixture(request, title);
  try {
    await deck.commit(() => deck.insert("空白页面"));
    const before = await deck.snapshot();
    const panel = page.getByRole("dialog");
    for (const [entry, area, label] of [
      ["链接", "网页链接", "关闭链接设置"],
      ["在线文档", "插入在线文档", "关闭链接设置"],
      ["在线文档", "插入在线文档", "取消"],
    ] as const) {
      await deck.insert(entry);
      await panel.getByLabel("显示文字").fill("不提交");
      await panel.getByRole("button", { name: label, exact: true }).click();
      await expect(panel).toHaveCount(0);
      expect(await deck.snapshot()).toEqual(before);
      mark(area, label);
    }
    await deck.insert("在线文档");
    await panel.getByLabel("搜索在线文档").fill(title);
    await panel.getByRole("radio", { name: title }).check();
    await panel.getByLabel("显示文字").fill("调研资料");
    const model = await deck.commit(() => panel.getByRole("button", { name: "插入", exact: true }).click());
    expect(model.slides[0]!.nodes[0]!.name).toBe("调研资料");
    await page.reload();
    await expect(page.getByRole("link", { name: "打开 调研资料" })).toHaveAttribute(
      "href",
      "?doc=" + target.artifactId + "&shared=1",
    );
    mark("插入在线文档", "显示文字");
  } finally {
    await deleteFixture(request, target);
  }
});

test("审阅、效率工具逐页查找替换，替换文字按字面量保存并可撤销", async ({ page, deck }) => {
  await two(page, deck);
  const before = await deck.snapshot();
  for (const area of ["审阅", "效率工具"]) {
    await action(page, area, "查找替换");
    const panel = page.getByRole("dialog", { name: "幻灯片查找与替换" });
    await panel.getByLabel("查找内容").fill("第二页");
    await expect(panel).toContainText("共 1 处匹配");
    await panel.getByLabel("替换为").fill("方案$&");
    const model = await deck.commit(() => panel.getByRole("button", { name: "全部替换" }).click());
    expect(model.slides[0]).toEqual(before.model.slides[0]);
    expect(JSON.stringify(model.slides[1])).toContain("方案$&内容");
    await deck.button("关闭查找与替换").click();
    expect((await deck.commit(() => action(page, "开始", "撤销"))).slides).toEqual(before.model.slides);
    mark(area, "查找替换");
  }
});

test("视图七项只改变显示，浏览、标尺、辅助线、备注、深色和适应窗口", async ({ page, deck }) => {
  await two(page, deck);
  const before = await deck.snapshot();
  await tab(page, "视图");
  const change = async (label: string, pressed = true) => {
    const tool = control(page, "视图", label);
    await tool.click();
    await expect(tool).toHaveAttribute("aria-pressed", String(pressed));
  };
  await change("幻灯片浏览");
  await expect(page.locator(".ppt-sorter__preview")).toHaveCount(2);
  await expect(stage(page)).toHaveCount(0);
  await change("普通视图");
  await expect(stage(page)).toContainText("第二页内容");
  mark("视图", "幻灯片浏览", "普通视图");
  await change("显示标尺");
  await expect(page.locator(".ppt-ruler")).toHaveCount(2);
  await change("显示标尺", false);
  await expect(page.locator(".ppt-ruler")).toHaveCount(0);
  mark("视图", "显示标尺");
  await change("网格辅助线");
  await expect(stage(page)).toHaveClass(/has-gridlines/);
  await change("网格辅助线", false);
  await expect(stage(page)).not.toHaveClass(/has-gridlines/);
  mark("视图", "网格辅助线");
  await change("演讲者备注栏", false);
  await expect(page.getByLabel("底部备注栏")).toHaveCount(0);
  await change("演讲者备注栏");
  await expect(page.getByLabel("底部备注栏")).toBeVisible();
  mark("视图", "演讲者备注栏");
  for (const [current, label, id] of themeCycle) {
    await control(page, "视图", "主题：" + current).click();
    await expectTheme(page, label, id);
    await expect(control(page, "视图", "主题：" + label)).toHaveAttribute("aria-pressed", String(id !== "office-light"));
  }
  mark("视图", "主题：纯净白");
  await deck.button("放大画布").click();
  await expect(page.locator(".ppt-zoom-ctrl")).toContainText("110%");
  await change("适应窗口");
  await expect(page.locator(".ppt-zoom-ctrl")).toContainText("适应");
  expect(await deck.snapshot()).toEqual(before);
  mark("视图", "适应窗口");
});

test("顶栏放映、从头播放、从当前页播放和演讲者视图的起始页", async ({ page, deck }) => {
  await two(page, deck);
  const before = await deck.snapshot();
  for (const [area, label, expected] of [
    ["顶栏", "▶ 放映", "双击输入文本"],
    ["放映", "从头播放", "双击输入文本"],
    ["放映", "从当前页播放", "第二页内容"],
  ] as const) {
    await page.locator(".presentation-studio__thumbnail").last().click();
    await action(page, area, label);
    await expect(page.getByRole("group", { name: "当前幻灯片，点击播放下一步" })).toContainText(expected);
    await page.keyboard.press("Escape");
    await expect(stage(page)).toBeVisible();
    mark(area, label);
  }
  await page.locator(".presentation-studio__thumbnail").last().click();
  const popup = page.waitForEvent("popup");
  await action(page, "放映", "演讲者视图");
  const audience = await popup;
  try {
    await expect(page.getByRole("complementary", { name: "演讲者控制台" })).toContainText("已连接");
    await expect(audience.getByRole("group", { name: "观众幻灯片" })).toContainText("第二页内容");
    await page.keyboard.press("Escape");
    expect(await deck.snapshot()).toEqual(before);
    mark("放映", "演讲者视图");
  } finally {
    if (!audience.isClosed()) await audience.close();
  }
});

test("顶栏与审阅历史指向同一版本，命名、下载、生成副本保留文稿", async ({ page, deck, request }) => {
  await two(page, deck);
  const before = await deck.snapshot();
  const panel = page.getByRole("dialog", { name: "历史版本" });
  const area = "历史版本 · 当前版";
  await deck.button("历史").click();
  await panel.getByRole("button", { name: /（当前）/ }).click();
  await deck.button("命名版本").click();
  await panel.getByLabel("版本名称").fill("工作稿");
  await deck.button("保存名称").click();
  await expect(panel.getByText("工作稿", { exact: true })).toBeVisible();
  mark("顶栏", "历史");
  mark(area, "命名版本");
  await deck.button("关闭历史版本").click();
  await action(page, "审阅", "历史版本");
  await panel.getByRole("button", { name: /（当前）/ }).click();
  await expect(panel.getByText("工作稿", { exact: true })).toBeVisible();
  mark("审阅", "历史版本");
  const download = page.waitForEvent("download");
  await deck.button("下载此版").click();
  const data = await readFile(await (await download).path());
  expect(data.includes(Buffer.from("ppt/slides/slide2.xml"))).toBe(true);
  mark(area, "下载此版");
  const copying = page.waitForResponse((r) => r.url().endsWith("/revisions/" + before.revision + "/copy"));
  await panel.getByRole("button", { name: "生成副本" }).click();
  const { id } = await (await copying).json();
  expect(id).toBeTruthy();
  expect(id).not.toBe(deck.id);
  try {
    await expect(page).toHaveURL(new RegExp(id));
    const copy = await (await request.get(api + id + "/snapshot")).json();
    expect(copy.artifact.payload.data.slides).toEqual(before.model.slides);
    expect(await deck.snapshot()).toEqual(before);
    mark(area, "生成副本");
  } finally {
    await deleteFixture(request, { artifactId: id, revision: 1 });
  }
});

async function downloadFile(page: Page, area: string, label: string) {
  const wait = page.waitForEvent("download");
  await action(page, area, label);
  const file = await wait;
  const data = await readFile(await file.path());
  return { name: file.suggestedFilename(), data };
}
for (const [area, formats] of Object.entries(downloads))
  test(area + "逐个导出入口核对文件内容、页序及打印范围", async ({ page, deck }) => {
    await two(page, deck);
    const before = await deck.snapshot();
    for (const [label, ext] of Object.entries(formats)) {
      if (ext === "print") {
        await page.evaluate(() => {
          window.print = () => {
            document.body.dataset.printedSlides = JSON.stringify(
              Array.from(document.querySelectorAll(".presentation-print section"), (el) => el.textContent),
            );
          };
        });
        await action(page, area, label);
        await expect(page.locator("body")).toHaveAttribute(
          "data-printed-slides",
          JSON.stringify(["双击输入文本", "第二页内容"]),
        );
        await expect(page.locator(".presentation-print")).toHaveCount(0);
      } else {
        const { name, data } = await downloadFile(page, area, label);
        expect(name.endsWith("." + ext)).toBe(true);
        if (ext === "pptx") {
          expect(data.subarray(0, 2).toString()).toBe("PK");
          for (const n of [1, 2]) expect(data.includes(Buffer.from("ppt/slides/slide" + n + ".xml"))).toBe(true);
        } else if (ext === "png") {
          expect(name).toContain("第2页");
          expect(data.subarray(1, 4).toString()).toBe("PNG");
          expect([data.readUInt32BE(16), data.readUInt32BE(20)]).toEqual([1920, 1080]);
        } else {
          const content = data.toString("utf8");
          expect(content).toContain("双击输入文本");
          expect(content.indexOf("第二页内容")).toBeGreaterThan(content.indexOf("双击输入文本"));
          if (ext === "html") expect(content).toMatch(/<html/i);
        }
      }
      mark(area, label);
    }
    expect(await deck.snapshot()).toEqual(before);
  });

test("PNG 图表实际像素保留横向条形、纵向柱形及线段", async ({ page, deck }, info) => {
  const counts: Record<string, { area: number; largestRow: number; largestColumn: number }> = {};
  for (const label of ["折线图", "条形图", "柱状图"]) {
    await deck.commit(() => deck.insert("空白页面"));
    await deck.commit(async () => {
      await deck.insert("图表");
      await deck.item(label).click();
    });
    const { data } = await downloadFile(page, "效率工具", "导出单页 PNG");
    await info.attach(label, { body: data, contentType: "image/png" });
    counts[label] = await page.evaluate(
      async (source) => {
        const image = new Image();
        image.src = source;
        await image.decode();
        const canvas = document.createElement("canvas");
        const w = (canvas.width = image.naturalWidth),
          h = (canvas.height = image.naturalHeight);
        const ctx = canvas.getContext("2d")!;
        ctx.drawImage(image, 0, 0);
        const rgba = ctx.getImageData(0, 0, w, h).data;
        let area = 0,
          largestRow = 0,
          largestColumn = 0;
        const columns = new Uint32Array(w);
        for (let y = 0; y < h; y++) {
          let run = 0;
          for (let x = 0; x < w; x++) {
            const i = (y * w + x) * 4;
            if (rgba[i] === 36 && rgba[i + 1] === 88 && rgba[i + 2] === 211) {
              area++;
              run++;
              columns[x] = columns[x]! + 1;
              largestRow = Math.max(largestRow, run);
              largestColumn = Math.max(largestColumn, columns[x]!);
            } else {
              run = 0;
              columns[x] = 0;
            }
          }
        }
        return { area, largestRow, largestColumn };
      },
      "data:image/png;base64," + data.toString("base64"),
    );
  }
  const line = counts["折线图"]!,
    barChart = counts["条形图"]!,
    column = counts["柱状图"]!;
  expect(line.area).toBeGreaterThan(100);
  expect(line.area).toBeLessThan(barChart.area / 3);
  expect(barChart.largestRow).toBeGreaterThan(barChart.largestColumn * 2);
  expect(column.largestColumn).toBeGreaterThan(column.largestRow);
});

test("未同步时禁止下载服务端旧版本，重试后导出最新文字", async ({ page, deck }) => {
  await add(page, deck);
  const before = await deck.snapshot();
  const downloaded: string[] = [];
  page.on("download", (file) => downloaded.push(file.suggestedFilename()));
  const reads: string[] = [];
  page.on("request", (request) => {
    if (request.url().includes("/export/")) reads.push(request.url());
  });
  await page.route("**/transactions", (route) =>
    route.fulfill({ status: 503, contentType: "application/json", body: JSON.stringify({ message: "暂时断网" }) }),
  );
  await stage(page).locator(".presentation-studio__node").first().dblclick();
  const input = page.getByLabel("编辑文本对象");
  await input.fill("本机最新内容");
  await input.press("ControlOrMeta+Enter");
  await expect(page.getByLabel("离线同步")).toContainText("保存在本机");
  for (const [area, label] of [
    ["效率工具", "下载 PPTX"],
    ["文件菜单", "导出 HTML 讲义 (.html)"],
    ["模板与导出", "导出 Markdown"],
  ] as const) {
    await action(page, area, label);
    const toast = page.getByText("最新更改尚未同步，请同步后再导出文件");
    await expect(toast).toBeVisible();
    await expect(page.getByLabel("离线同步")).toContainText("保存在本机");
  }
  expect(await deck.snapshot()).toEqual(before);
  expect(reads).toEqual([]);
  expect(downloaded).toEqual([]);
  await page.unroute("**/transactions");
  await deck.button("重试同步").click();
  await expect(page.getByLabel("离线同步")).toHaveCount(0);
  await expect.poll(async () => (await deck.snapshot()).revision).toBe(before.revision + 1);
  const { data } = await downloadFile(page, "效率工具", "导出 Markdown");
  expect(data.toString()).toContain("本机最新内容");
});

test("两个选中对象同次入场且一次撤销", async ({ page, deck }) => {
  await add(page, deck);
  const before = await deck.commit(() => control(page, "开始", "形状").click());
  const nodes = stage(page).locator(".presentation-studio__node");
  await nodes.nth(0).press("Enter");
  await nodes.nth(1).press("Shift+Enter");
  const result = await deck.commit(() => action(page, "动画", "淡入"));
  const entries = result.slides[0]!.timeline.entries;
  expect(entries.map((entry) => entry.trigger)).toEqual(["onClick", "withPrevious"]);
  expect(entries.map((entry) => entry.targetNodeId).sort()).toEqual(before.slides[0]!.nodes.map((node) => node.id).sort());
  expect(entries.every((entry) => entry.preset === "fade")).toBe(true);
  expect((await deck.commit(() => action(page, "开始", "撤销"))).slides).toEqual(before.slides);
});

test("PNG 保留链接卡片的背景、标题和说明，不请求外链", async ({ page, deck }) => {
  await deck.commit(() => action(page, "开始", "创建首张幻灯片"));
  await deck.insert("链接");
  const dialog = page.getByRole("dialog", { name: "插入链接" });
  const external: string[] = [];
  page.on("request", (request) => {
    if (request.url().startsWith("https://example.org/")) external.push(request.url());
  });
  await dialog.getByLabel("链接地址").fill("https://example.org/reference?q=private");
  await dialog.getByLabel("显示文字").fill("示例资料");
  await deck.commit(() => dialog.getByRole("button", { name: "插入", exact: true }).click());
  const { data } = await downloadFile(page, "效率工具", "导出单页 PNG");
  const counts = await page.evaluate(
    async (source) => {
      const img = new Image();
      img.src = source;
      await img.decode();
      const canvas = document.createElement("canvas");
      const w = (canvas.width = img.width),
        h = (canvas.height = img.height);
      const ctx = canvas.getContext("2d")!;
      ctx.drawImage(img, 0, 0);
      const pixels = ctx.getImageData(0, 0, w, h).data;
      const hits = [0, 0, 0];
      for (let i = 0; i < pixels.length; i += 4) {
        const color = pixels[i]! * 65536 + pixels[i + 1]! * 256 + pixels[i + 2]!;
        if (color === 0xf4f8ff) hits[0]!++;
        if (color === 0x174c9b) hits[1]!++;
        if (color === 0x586c8d) hits[2]!++;
      }
      return hits;
    },
    "data:image/png;base64," + data.toString("base64"),
  );
  expect(counts[0]).toBeGreaterThan(500);
  expect(counts[1]).toBeGreaterThan(10);
  expect(counts[2]).toBeGreaterThan(10);
  expect(external).toEqual([]);
});

test("连续改名等待上次确认，中文组词回车不误提交", async ({ page, deck, request }) => {
  const input = page.getByLabel("演示文稿标题");
  const original = await input.inputValue();
  const calls: Array<{ title: string; expectedTitle: string }> = [];
  let release!: () => void;
  const waiting = new Promise<void>((resolve) => {
    release = resolve;
  });
  await page.route("**/api/artifacts/" + deck.id, async (route) => {
    if (route.request().method() !== "PATCH") return route.continue();
    calls.push(route.request().postDataJSON());
    if (calls.length === 1) await waiting;
    await route.continue();
  });
  try {
    await input.fill("初稿");
    await input.dispatchEvent("keydown", { key: "Enter", isComposing: true });
    await expect(input).toBeFocused();
    expect(calls).toHaveLength(0);
    await input.press("Enter");
    await expect.poll(() => calls.length).toBe(1);
    await input.fill(original);
    await input.press("Enter");
  } finally {
    release();
  }
  await expect.poll(() => calls.length).toBe(2);
  expect(calls).toMatchObject([
    { title: "初稿", expectedTitle: original },
    { title: original, expectedTitle: "初稿" },
  ]);
  await expect.poll(async () => (await (await request.get(api + deck.id)).json()).title).toBe(original);
  await page.reload();
  await expect(input).toHaveValue(original);
});
