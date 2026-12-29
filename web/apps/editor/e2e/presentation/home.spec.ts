import { expect, test as base, type Page } from "@playwright/test";
import { readFile } from "node:fs/promises";
import type { PresentationDeck } from "@open-office/schema/artifact";
import { mediaPng } from "../support/mediaFixture.js";
import { insertFixture } from "../support/insertFixture.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";

const mark = (name: string, area = "开始") => checkedControl("幻灯片", area, name);
const ribbon = (page: Page) => page.getByRole("toolbar", { name: "开始工具栏" });
const tool = (page: Page, name: string) => ribbon(page).getByRole("button", { name, exact: true });
const nodes = (page: Page) => page.locator(".presentation-studio__stage .presentation-studio__node");
const textFrame = (deck: PresentationDeck) => {
  const kind = deck.slides[0]!.nodes[0]!.kind;
  if (kind.type !== "text") throw new Error("需要文本框");
  return kind.data.frame;
};
const select = async (page: Page, start: number, end: number) => {
  await page.getByLabel("编辑文本对象").evaluate((el: HTMLTextAreaElement, [a, b]) => {
    el.focus();
    el.setSelectionRange(a!, b!);
    el.dispatchEvent(new Event("select", { bubbles: true }));
  }, [start, end]);
};
const fixture = (request: Parameters<typeof insertFixture>[0], page: Page) => insertFixture(request, page, "presentation");
const test = base.extend<{ deck: Awaited<ReturnType<typeof fixture>> }>({
  deck: async ({ page, request }, use) => {
    const deck = await fixture(request, page);
    try { await use(deck); } finally { await deck.remove(); }
  },
});
const add = async (page: Page, deck: Awaited<ReturnType<typeof fixture>>, label = "文本框") => {
  await deck.commit(() => tool(page, "创建首张幻灯片").click());
  return deck.commit(() => tool(page, label).click());
};
const choose = async (page: Page, label: string, option: string) => {
  await tool(page, label).click();
  await page.getByRole("option", { name: option, exact: true }).click();
};

test("空演示禁用无目标命令，设计与模板入口不写版本", async ({ page, deck }) => {
  const before = await deck.snapshot();
  const disabled = ["字体", "字号", "增大字号", "减小字号", "加粗", "斜体", "下划线", "删除线", "文字颜色",
    "项目符号", "编号列表", "居左", "居中", "居右", "顶端", "垂直居中", "底端", "排列", "填充颜色", "边框颜色",
    "动画", "导出HTML", "生成图片", "打印", "下载 PPTX", "搜索"];
  const downloads: string[] = [];
  page.on("download", file => downloads.push(file.suggestedFilename()));
  for (const name of disabled) {
    const control = name === "字体" ? ribbon(page).getByRole("combobox", { name, exact: true }) : tool(page, name);
    await expect(control).toBeDisabled();
    await control.evaluate(el => (el as HTMLButtonElement).click());
    await expect(page.getByRole("dialog")).toHaveCount(0);
    await expect(page.getByRole("listbox")).toHaveCount(0);
  }
  expect(downloads).toEqual([]);
  expect(await deck.snapshot()).toEqual(before);
  for (const name of disabled) checkedGuard("幻灯片", "开始", name);
  await tool(page, "快捷美化").click();
  const templates = page.getByRole("dialog", { name: "免费演示模板库" });
  await expect(templates.getByRole("button", { name: "团队周会与复盘报告" })).toBeVisible();
  await templates.getByRole("button", { name: "关闭模板库" }).click();
  await tool(page, "设计：页面比例与主题").click();
  await expect(page.getByRole("button", { name: "应用页面比例" })).toBeVisible();
  await expect(page.getByRole("button", { name: "应用主题" })).toBeVisible();
  expect(await deck.snapshot()).toEqual(before);
  mark("设计：页面比例与主题");
  mark("快捷美化");
});

test("开始栏保留草稿与局部 Unicode 范围，提交一次，混排字号逐段增减", async ({ page, deck }) => {
  const before = await add(page, deck);
  const editor = page.getByLabel("编辑文本对象");
  await nodes(page).filter({ hasText: /双击输入文本|第一段/ }).dblclick();
  await editor.fill("甲🙂中乙\n第二段");
  await select(page, 1, 4);
  await choose(page, "字号", "24 pt");
  for (const label of ["加粗", "斜体", "下划线", "删除线", "项目符号", "居右", "底端"]) {
    await tool(page, label).click();
    await expect(tool(page, label)).toHaveAttribute("aria-pressed", "true");
  }
  await choose(page, "文字颜色", "#2458d3");
  const fonts = ribbon(page).getByRole("combobox", { name: "字体", exact: true });
  await fonts.click();
  await page.getByLabel("搜索字体").fill("思源黑体");
  await page.getByRole("option", { name: "思源黑体", exact: true }).click();
  await expect(fonts).toContainText("思源黑体");
  await expect(editor).toBeVisible();
  expect(await editor.evaluate((el: HTMLTextAreaElement) => [el.selectionStart, el.selectionEnd])).toEqual([1, 4]);
  expect((await deck.snapshot()).model).toEqual(before);
  const saved = await deck.commit(() => editor.press("ControlOrMeta+Enter"));
  const frame = textFrame(saved);
  expect(frame.verticalAlign).toBe("bottom");
  expect(frame.body.text).toBe("甲🙂中乙\n第二段");
  expect(frame.body.runs).toMatchObject([
    { start: 0, end: 1, style: { bold: false, fontSize: null } },
    { start: 1, end: 3, style: { fontFamily: '"Noto Sans SC", sans-serif', bold: true, italic: true, underline: true,
      strikethrough: true, fontSize: 24, color: { type: "rgba", value: { r: 36, g: 88, b: 211, a: 255 } } } },
    { start: 3, end: 8, style: { bold: false, fontSize: null } },
  ]);
  expect(frame.body.paragraphs).toMatchObject([{ alignment: "right", list: { type: "bullet" } }, { alignment: "left", list: null }]);
  const styled = nodes(page).first().locator("span").filter({ hasText: "🙂中" }).last();
  await expect(styled).toHaveCSS("font-weight", "700");
  await expect(styled).toHaveCSS("color", "rgb(36, 88, 211)");
  await expect(styled).toHaveCSS("text-decoration-line", "underline line-through");
  for (const name of ["字体", "字号", "加粗", "斜体", "下划线", "删除线", "文字颜色", "项目符号", "居右", "底端"]) mark(name);
  await expect(tool(page, "字号")).toHaveText("字号");
  for (const [name, expected] of [["增大字号", [14, 26, 14]], ["减小字号", [12, 24, 12]]] as const) {
    const changed = await deck.commit(() => tool(page, name).click());
    expect(textFrame(changed).body.runs.map(run => run.style.fontSize)).toEqual(expected);
    mark(name);
  }
  for (let i = 0; i < 2; i++) await deck.commit(() => tool(page, "撤销").click());
  expect((await deck.snapshot()).model).toEqual(saved);
  expect(await deck.commit(() => tool(page, "撤销").click())).toEqual(before);
  expect(await deck.commit(() => tool(page, "重做").click())).toEqual(saved);
  await page.reload();
  await expect(styled).toHaveCSS("font-style", "italic");
  expect((await deck.snapshot()).model).toEqual(saved);
});

test("光标样式只影响新输入，第二段开头的编号不波及第一段，可取消", async ({ page, deck }) => {
  await add(page, deck);
  const editor = page.getByLabel("编辑文本对象");
  await nodes(page).filter({ hasText: /双击输入文本|第一段/ }).dblclick();
  await editor.fill("第一段\nB");
  await select(page, 4, 4);
  await tool(page, "编号列表").click();
  await tool(page, "加粗").click();
  await page.keyboard.insertText("新🙂");
  const saved = await deck.commit(() => editor.press("ControlOrMeta+Enter"));
  const { body } = textFrame(saved);
  expect(body.text).toBe("第一段\n新🙂B");
  expect(body.runs.map(r => [r.start, r.end, r.style.bold])).toEqual([[0, 4, false], [4, 6, true], [6, 7, false]]);
  expect(body.paragraphs).toMatchObject([{ list: null }, { list: { type: "ordered", startAt: 1 } }]);
  await expect(nodes(page).first().locator(".presentation-studio__list-marker")).toHaveText("1.");
  mark("编号列表");
  const before = await deck.snapshot();
  await nodes(page).filter({ hasText: /双击输入文本|第一段/ }).dblclick();
  await select(page, 0, 2);
  await tool(page, "斜体").click();
  await editor.press("Escape");
  await expect(editor).toBeHidden();
  expect(await deck.snapshot()).toEqual(before);
});

test("整框水平和垂直对齐、动画入口、文字搜索及定位", async ({ page, deck }) => {
  await add(page, deck);
  for (const [label, alignment] of [["居中", "center"], ["居左", "left"]]) {
    const changed = await deck.commit(() => tool(page, label!).click());
    expect(textFrame(changed).body.paragraphs[0]?.alignment).toBe(alignment);
    await expect(nodes(page).first().locator(".presentation-studio__paragraph")).toHaveCSS("text-align", alignment!);
    mark(label!);
  }
  for (const [label, align, css] of [["顶端", "top", "flex-start"], ["垂直居中", "middle", "center"]]) {
    const changed = await deck.commit(() => tool(page, label!).click());
    expect(textFrame(changed).verticalAlign).toBe(align);
    await expect(nodes(page).first().locator(".presentation-studio__text-content")).toHaveCSS("justify-content", css!);
    mark(label!);
  }
  await tool(page, "动画").click();
  const animation = page.getByRole("toolbar", { name: "动画工具栏" });
  const animated = await deck.commit(() => animation.getByRole("button", { name: "淡入", exact: true }).click());
  expect(animated.slides[0]!.timeline.entries).toMatchObject([{ targetNodeId: animated.slides[0]!.nodes[0]!.id, preset: "fade" }]);
  mark("动画");
  await page.getByRole("tab", { name: "开始", exact: true }).click();
  const before = await deck.snapshot();
  await tool(page, "搜索").click();
  const find = page.getByRole("dialog", { name: "幻灯片查找与替换" });
  await find.getByLabel("查找内容").fill("双击输入");
  await expect(find).toContainText("共 1 处匹配");
  await find.getByLabel("查找内容").fill("不存在");
  await expect(find).toContainText("未找到匹配文本");
  expect(await deck.snapshot()).toEqual(before);
  mark("搜索");
});


const colors = ["#0f172a", "#334155", "#64748b", "#ffffff", "#2458d3", "#17a88b", "#e8590c", "#f59f00", "#e64980", "#6d28d9", "#ef4444", "#2f9e44"];
const rgba = (hex: string) => {
  const [r, g, b] = [1, 3, 5].map(start => parseInt(hex.slice(start, start + 2), 16));
  return { type: "rgba", value: { r, g, b, a: 255 } };
};

test("开始栏字号列表和文字色板逐项提交并回显", async ({ page, deck }) => {
  await add(page, deck);
  for (const pt of [12, 14, 16, 18, 20, 24, 28, 32, 36, 42, 48, 56, 72]) {
    const saved = await deck.commit(() => choose(page, "字号", pt + " pt"));
    expect(textFrame(saved).body.runs[0]?.style.fontSize).toBe(pt);
    await expect(tool(page, "字号")).toContainText(String(pt));
    mark(pt + " pt", "开始 · 字号");
  }
  for (const hex of colors) {
    const saved = await deck.commit(() => choose(page, "文字颜色", hex));
    expect(textFrame(saved).body.runs[0]?.style).toMatchObject({ color: rgba(hex), fontSize: 72 });
    await expect(nodes(page).first().locator(".presentation-studio__paragraph span").first())
      .toHaveCSS("color", "rgb(" + Object.values(rgba(hex).value).slice(0, 3).join(", ") + ")");
    mark(hex, "开始 · 文字颜色");
  }
});

test("矩形填充与边框颜色逐项独立保存", async ({ page, deck }) => {
  await add(page, deck, "形状");
  for (const name of ["填充颜色", "边框颜色"]) {
    for (const hex of colors) {
      const saved = await deck.commit(() => choose(page, name, hex));
      const kind = saved.slides[0]!.nodes[0]!.kind;
      if (kind.type !== "shape") throw Error("需要形状");
      expect(kind.data.style.fill).toEqual({ type: "solid", value: rgba(name === "填充颜色" ? hex : colors.at(-1)!) });
      expect(kind.data.style.stroke).toEqual(name === "边框颜色" ? { color: rgba(hex), width: 2 } : null);
      await tool(page, name).click();
      await expect(page.getByRole("option", { name: hex })).toHaveAttribute("aria-selected", "true");
      await page.keyboard.press("Escape");
      mark(hex, "开始 · " + name);
    }
    mark(name);
  }
});

test("表格选区保留每格原有对齐和字色，批量填色一步撤销", async ({ page, deck }) => {
  await deck.commit(() => tool(page, "创建首张幻灯片").click());
  const initial = await deck.commit(async () => {
    await deck.insert("表格");
    await deck.button("2 行 2 列").click();
  });
  const cells = (model: PresentationDeck) => {
    const kind = model.slides[0]!.nodes[0]!.kind;
    if (kind.type !== "table") throw Error("需要表格");
    return kind.data.cells;
  };
  const grid = page.locator(".presentation-studio__stage").getByRole("gridcell");
  await page.getByRole("tab", { name: "开始", exact: true }).click();
  await grid.nth(0).press("Enter");
  await expect(tool(page, "边框颜色")).toBeDisabled();
  await deck.commit(() => tool(page, "底端").click());
  await grid.nth(1).press("Enter");
  await deck.commit(() => tool(page, "居右").click());
  const aligned = await deck.commit(() => tool(page, "顶端").click());
  await grid.nth(0).press("Shift+Enter");
  for (const label of ["居中", "居右", "顶端", "底端"]) {
    await expect(tool(page, label)).toHaveAttribute("aria-pressed", "false");
  }
  const filled = await deck.commit(() => choose(page, "填充颜色", "#2458d3"));
  expect(cells(filled).map(cell => cell.content)).toEqual(cells(initial).map(cell => cell.content));
  expect(cells(filled).slice(2)).toEqual(cells(initial).slice(2));
  expect(cells(filled).slice(0, 2).map(cell => cell.style)).toEqual(["center", "right"].map((horizontalAlign, index) => ({
    horizontalAlign, verticalAlign: index ? "top" : "bottom", fill: { type: "solid", value: rgba("#2458d3") },
  })));
  await expect(grid.first()).toHaveCSS("background-color", "rgb(36, 88, 211)");
  expect(await deck.commit(() => tool(page, "撤销").click())).toEqual(aligned);
  expect(await deck.commit(() => tool(page, "重做").click())).toEqual(filled);
  await grid.first().press("Enter");
  await grid.nth(1).press("Shift+Enter");
  const styled = await deck.commit(() => tool(page, "斜体").click());
  expect(cells(styled).map(cell => cell.content.runs[0]?.style.italic)).toEqual([true, true, false, false]);
  await page.reload();
  await expect(grid.nth(1).locator(".presentation-studio__paragraph")).toHaveCSS("text-align", "right");
  await expect(grid.first()).toHaveCSS("align-content", "end");
  await expect(grid.nth(1)).toHaveCSS("align-content", "start");
  await expect(grid.nth(1)).toHaveCSS("background-color", "rgb(36, 88, 211)");
});

test("幻灯片导出交付 HTML、高清 PNG 和 PPTX 文件", async ({ page, deck }) => {
  await add(page, deck);
  const before = await deck.snapshot();
  for (const name of ["导出HTML", "生成图片", "下载 PPTX"]) {
    const download = page.waitForEvent("download");
    if (name === "下载 PPTX") await ribbon(page).getByRole("link", { name }).click();
    else await tool(page, name).click();
    const file = await download;
    const data = await readFile(await file.path());
    expect(data.length).toBeGreaterThan(500);
    if (name === "导出HTML") {
      expect(data.toString()).toContain("双击输入文本");
      expect(data.toString()).toMatch(/<html/i);
    } else if (name === "生成图片") {
      expect(data.subarray(1, 4).toString()).toBe("PNG");
      expect(data.readUInt32BE(16)).toBeGreaterThanOrEqual(1280);
      expect(data.readUInt32BE(16) / data.readUInt32BE(20)).toBeCloseTo(16 / 9, 2);
    } else {
      expect(data.subarray(0, 2).toString()).toBe("PK");
      expect(data.includes(Buffer.from("ppt/slides/slide1.xml"))).toBe(true);
    }
    mark(name);
  }
  expect(await deck.snapshot()).toEqual(before);
});

test("开始栏打印与原生打印按页面顺序输出整套演示，隐藏编辑界面", async ({ page, deck }) => {
  await add(page, deck);
  await deck.commit(() => tool(page, "新建幻灯片").click());
  await deck.commit(() => tool(page, "文本框").click());
  await nodes(page).first().dblclick();
  const editor = page.getByLabel("编辑文本对象");
  await editor.fill("打印第二页");
  await deck.commit(() => editor.press("ControlOrMeta+Enter"));
  const before = await deck.snapshot();
  await page.emulateMedia({ media: "print" });
  await page.evaluate(() => {
    window.print = () => {
      document.body.dataset.printedSlides = JSON.stringify({
        contents: Array.from(document.querySelectorAll(".presentation-print section"), el => el.textContent),
        chrome: getComputedStyle(document.querySelector("#root")!).display,
      });
    };
    (document.querySelector('[aria-label="开始工具栏"] [aria-label="打印"]') as HTMLButtonElement).click();
  });
  await expect(page.locator("body")).toHaveAttribute("data-printed-slides",
    JSON.stringify({ contents: ["双击输入文本", "打印第二页"], chrome: "none" }));
  await expect(page.locator(".presentation-print")).toHaveCount(0);
  const pdf = (await page.pdf({ preferCSSPageSize: true, printBackground: true })).toString("latin1");
  expect(pdf.match(/\/Type\s*\/Page\b/g)).toHaveLength(2);
  const box = pdf.match(/\/MediaBox\s*\[0 0 ([\d.]+) ([\d.]+)\]/);
  expect(Number(box?.[1]) / Number(box?.[2])).toBeCloseTo(16 / 9, 2);
  await page.emulateMedia({ media: "screen" });
  await expect(ribbon(page)).toBeVisible();
  expect(await deck.snapshot()).toEqual(before);
  mark("打印");
});

const slideIds = (slides: PresentationDeck["slides"]) => {
  const ids = slides.map(slide => slide.id);
  expect(order(slides)).toEqual(ids);
  return ids;
};
const order = <T extends { id: string; orderKey: string }>(items: T[]) =>
  [...items].sort((a, b) => a.orderKey.localeCompare(b.orderKey)).map(item => item.id);

test("单页边界、复制独立对象、移动、删除、新建与播放", async ({ page, deck }) => {
  const original = await add(page, deck);
  expect(textFrame(original).body.text).toBe("双击输入文本");
  mark("文本框", "开始 · 页面工具");
  const area = "开始 · 幻灯片操作";
  const before = await deck.snapshot();
  for (const name of ["上移幻灯片", "下移幻灯片"]) {
    await expect(tool(page, name)).toBeDisabled();
    await tool(page, name).evaluate(el => (el as HTMLButtonElement).click());
    expect(await deck.snapshot()).toEqual(before);
    checkedGuard("幻灯片", area, name);
  }
  const action = (name: string) => deck.commit(() => tool(page, name).click());
  const copy = await action("复制当前幻灯片");
  const first = original.slides[0]!;
  const second = copy.slides.find(slide => slide.id !== first.id)!;
  expect(second.nodes[0]!.id).not.toBe(first.nodes[0]!.id);
  expect(second.nodes[0]!.kind).toEqual(first.nodes[0]!.kind);
  expect(slideIds(copy.slides)).toEqual([first.id, second.id]);
  mark("复制当前幻灯片", area);
  expect(slideIds((await action("上移幻灯片")).slides)).toEqual([second.id, first.id]);
  const thumbs = page.locator(".presentation-studio__thumbnail");
  await expect(thumbs.first()).toHaveClass(/is-active/);
  await expect(thumbs.first().getByRole("img")).toHaveAccessibleName(/副本/);
  await page.reload();
  await expect(thumbs.first().getByRole("img")).toHaveAccessibleName(/副本/);
  await thumbs.first().click();
  mark("上移幻灯片", area);
  expect(slideIds((await action("下移幻灯片")).slides)).toEqual([first.id, second.id]);
  await expect(thumbs.last()).toHaveClass(/is-active/);
  mark("下移幻灯片", area);
  expect(slideIds((await action("删除当前幻灯片")).slides)).toEqual([first.id]);
  mark("删除当前幻灯片", area);
  const added = await action("新建幻灯片");
  expect(added.slides).toHaveLength(2);
  expect(added.slides.find(slide => slide.id !== first.id)?.nodes).toEqual([]);
  mark("新建幻灯片", area);
  await tool(page, "播放演示").click();
  await expect(page.locator(".presentation-playback__slide")).toContainText("双击输入文本");
  await page.getByRole("button", { name: /退出播放/ }).click();
  await expect(ribbon(page)).toBeVisible();
  expect((await deck.snapshot()).model).toEqual(added);
  mark("播放演示", "开始 · 页面工具");
});

test("开始栏插入菜单的对象类型、图片资源和模板入口", async ({ page, deck }) => {
  await deck.commit(() => tool(page, "创建首张幻灯片").click());
  const area = "开始 · 插入";
  const insert = async (name: string) => {
    await tool(page, "插入").click();
    await deck.item(name).click();
  };
  const samples = [
    ["文本框", { type: "text", data: { frame: { body: { text: "双击输入文本" } } } }],
    ["表格 (3×3)", { type: "table", data: { rows: 3, columns: 3 } }],
    ["矩形", { type: "shape", data: { geometry: "rectangle" } }],
    ["圆形", { type: "shape", data: { geometry: "ellipse" } }],
    ["直线", { type: "shape", data: { geometry: "line" } }],
    ["箭头", { type: "shape", data: { geometry: "arrow" } }],
    ["连接线", { type: "connector" }],
    ["柱状图", { type: "chart", data: { spec: { chartType: "column" } } }],
    ["折线图", { type: "chart", data: { spec: { chartType: "line" } } }],
    ["饼图", { type: "chart", data: { spec: { chartType: "pie" } } }],
  ] as const;
  for (const [i, [name, expected]] of samples.entries()) {
    const model = await deck.commit(() => insert(name));
    expect(model.slides[0]!.nodes).toHaveLength(i + 1);
    expect(model.slides[0]!.nodes.at(-1)!.kind).toMatchObject(expected);
    mark(name, area);
  }
  const saved = await deck.commit(async () => {
    const picker = page.waitForEvent("filechooser");
    await insert("本地图片…");
    await (await picker).setFiles({ name: "home.png", mimeType: "image/png", buffer: mediaPng });
  });
  expect(saved.slides[0]!.nodes.at(-1)!.kind).toMatchObject({ type: "image", data: { assetId: saved.assets[0]!.assetId } });
  await expect.poll(() => nodes(page).locator("img").evaluate((img: HTMLImageElement) => img.naturalWidth)).toBe(120);
  mark("本地图片…", area);
  const before = await deck.snapshot();
  await insert("免费模板页面…");
  await expect(page.getByRole("dialog", { name: "免费演示模板库" })).toBeVisible();
  await deck.button("关闭模板库").click();
  expect(await deck.snapshot()).toEqual(before);
  mark("免费模板页面…", area);
  mark("插入", "开始 · 页面工具");
});

const arrange = async (page: Page, name: string) => {
  await tool(page, "排列").click();
  await page.getByRole("group", { name: "排列菜单" }).getByRole("menuitem", { name, exact: true }).click();
};
const selectNodes = async (page: Page, indices: number[]) => {
  for (const [index, i] of indices.entries()) await nodes(page).nth(i).press(index ? "Shift+Enter" : "Enter");
};
const arrangement = "开始 · 排列";

test("图层边界、单对象升降和跨层多选的前后顺序", async ({ page, deck }) => {
  const first = await add(page, deck, "形状");
  expect(first.slides[0]!.nodes[0]!.kind).toMatchObject({ type: "shape", data: { geometry: "rectangle" } });
  mark("形状", "开始 · 页面工具");
  const create = () => deck.commit(() => tool(page, "形状").click());
  await create();
  const initial = await create();
  const before = await deck.snapshot();
  await tool(page, "排列").click();
  const menu = page.getByRole("group", { name: "排列菜单" });
  for (const name of ["置于顶层", "上移一层", "组合对象", "取消组合", "左对齐", "水平居中", "右对齐", "顶端对齐", "垂直居中", "底端对齐", "水平分布", "垂直分布"]) {
    const item = menu.getByRole("menuitem", { name, exact: true });
    await expect(item).toBeDisabled();
    await item.evaluate(el => (el as HTMLButtonElement).click());
    await expect(menu).toBeVisible();
    checkedGuard("幻灯片", arrangement, name);
  }
  await page.keyboard.press("Escape");
  expect(await deck.snapshot()).toEqual(before);
  const [a, b, c] = order(initial.slides[0]!.nodes);
  for (const [name, expected] of [["下移一层", [a, c, b]], ["上移一层", [a, b, c]], ["置于底层", [c, a, b]], ["置于顶层", [a, b, c]]] as const) {
    const changed = await deck.commit(() => arrange(page, name));
    expect(order(changed.slides[0]!.nodes)).toEqual(expected);
    await expect.poll(() => nodes(page).evaluateAll(elements => elements.map(el => el.getAttribute("data-node-id")))).toEqual(expected);
    mark(name, arrangement);
  }
  mark("排列");
  await selectNodes(page, [0, 2]);
  const moved = await deck.commit(() => arrange(page, "置于顶层"));
  expect(order(moved.slides[0]!.nodes)).toEqual([b, a, c]);
  expect(order((await deck.commit(() => tool(page, "撤销").click())).slides[0]!.nodes)).toEqual([a, b, c]);
});

test("不同位置的对象按边界对齐、等间距分布，再组合和取消组合", async ({ page, deck }) => {
  await add(page, deck, "形状");
  for (let i = 0; i < 2; i++) await deck.commit(() => tool(page, "形状").click());
  const stage = page.locator(".presentation-studio__stage");
  await deck.commit(() => stage.press("Shift+ArrowRight"));
  const initial = await deck.commit(() => stage.press("Shift+ArrowDown"));
  for (const [name, axis, factor] of [
    ["左对齐", "x", 0], ["水平居中", "x", 0.5], ["右对齐", "x", 1],
    ["顶端对齐", "y", 0], ["垂直居中", "y", 0.5], ["底端对齐", "y", 1],
    ["水平分布", "x", null], ["垂直分布", "y", null],
  ] as const) {
    await selectNodes(page, [0, 1, 2]);
    const coords = (m: PresentationDeck) => m.slides[0]!.nodes.map(n => n.transform[axis]).sort((a, b) => a - b);
    const [first, middle, last] = coords(initial) as [number, number, number];
    const center = (first + last) / 2;
    expect(middle).not.toBe(center);
    const model = await deck.commit(() => arrange(page, name));
    const target = first + (last - first) * (factor ?? 0.5);
    expect(coords(model)).toEqual(factor === null ? [first, center, last] : [target, target, target]);
    expect(await deck.commit(() => tool(page, "撤销").click())).toEqual(initial);
    mark(name, arrangement);
  }
  await selectNodes(page, [0, 1, 2]);
  const grouped = await deck.commit(() => arrange(page, "组合对象"));
  const group = grouped.slides[0]!.nodes.find(node => node.kind.type === "group")!;
  expect(grouped.slides[0]!.nodes.filter(n => n.parentId === group.id)).toHaveLength(3);
  mark("组合对象", arrangement);
  const ungrouped = await deck.commit(() => arrange(page, "取消组合"));
  expect(ungrouped.slides[0]!.nodes).toHaveLength(3);
  expect(ungrouped.slides[0]!.nodes.every(n => n.parentId === null)).toBe(true);
  expect(order(ungrouped.slides[0]!.nodes)).toEqual(order(initial.slides[0]!.nodes));
  mark("取消组合", arrangement);
});

test("重叠色块调层后画布、缩略图、重开和放映同步", async ({ page, deck }) => {
  await add(page, deck, "形状");
  await deck.commit(() => choose(page, "填充颜色", "#ef4444"));
  await deck.commit(() => tool(page, "形状").click());
  await deck.commit(() => choose(page, "填充颜色", "#17a88b"));
  const stage = page.locator(".presentation-studio__stage");
  const pixel = () => stage.evaluate(root => {
    const canvas = root.querySelector("canvas")!;
    const bounds = canvas.getBoundingClientRect();
    const boxes = Array.from(root.querySelectorAll(".presentation-studio__node"), el => el.getBoundingClientRect());
    const x = (Math.max(...boxes.map(r => r.left)) + Math.min(...boxes.map(r => r.right))) / 2;
    const y = (Math.max(...boxes.map(r => r.top)) + Math.min(...boxes.map(r => r.bottom))) / 2;
    return Array.from(canvas.getContext("2d")!.getImageData(
      (x - bounds.x) * canvas.width / bounds.width, (y - bounds.y) * canvas.height / bounds.height, 1, 1,
    ).data);
  });
  await expect.poll(pixel).toEqual([23, 168, 139, 255]);
  await deck.commit(() => arrange(page, "置于底层"));
  await expect.poll(pixel).toEqual([239, 68, 68, 255]);
  await expect(page.locator(".presentation-studio__thumbnail-svg rect").last()).toHaveCSS("fill", "rgb(239, 68, 68)");
  await page.reload();
  await expect(stage).toBeVisible();
  await expect.poll(pixel).toEqual([239, 68, 68, 255]);
  await tool(page, "播放演示").click();
  await expect(page.locator(".presentation-playback__slide .presentation-playback__shape").last())
    .toHaveCSS("background-color", "rgb(239, 68, 68)");
});
