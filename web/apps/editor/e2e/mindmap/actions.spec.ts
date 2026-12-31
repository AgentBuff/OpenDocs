import { checkHeaderThemes } from "../support/themeChecks.js";
import { expect, test as base, type Page, type Locator } from "@playwright/test";
import { readFile } from "node:fs/promises";
import { insertFixture } from "../support/insertFixture.js";
import { deleteFixture } from "../support/fixtures.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";
import { mediaPng } from "../support/mediaFixture.js";

const fixture = (request: Parameters<typeof insertFixture>[0], page: Page) => insertFixture(request, page, "mindmap");
type MapFixture = Awaited<ReturnType<typeof fixture>>;
const test = base.extend<{ map: MapFixture }>({
  map: async ({ page, request }, use) => {
    const map = await fixture(request, page);
    try {
      await use(map);
    } finally {
      await map.remove();
    }
  },
});
const mark = (label: string, area = "主题右键") => checkedControl("思维导图", area, label);
const main = (label: string) => mark(label, "主工具栏");
const editor = (page: Page) => page.getByRole("textbox", { name: "主题文字" });
const topic = (page: Page, id: string) => page.locator('.mindmap-node[data-node-id="' + id + '"]');
async function context(map: MapFixture, target: Locator, label: string) {
  await target.click({ button: "right" });
  await map.item(label).click();
}
async function add(page: Page, map: MapFixture, label: string, target?: Locator) {
  const before = await map.snapshot();
  const model = await map.commit(async () => {
    if (target) await context(map, target, label);
    else await map.button(label).click();
    await editor(page).press("Escape");
  });
  const created = model.nodes.filter((node) => !before.model.nodes.some((n) => n.id === node.id));
  expect(created).toHaveLength(1);
  return created[0]!;
}
async function guarded(map: MapFixture, target: Locator, label: string, area = "主题右键") {
  const before = await map.snapshot();
  await expect(target).toBeDisabled();
  await target.evaluate((button: HTMLButtonElement) => button.click());
  expect(await map.snapshot()).toEqual(before);
  checkedGuard("思维导图", area, label);
}
async function clipboard(page: Page, initial = "", deny = false) {
  await page.evaluate(
    ({ initial, deny }) => {
      let content = initial;
      Object.defineProperty(navigator, "clipboard", {
        configurable: true,
        value: {
          writeText: async (text: string) => {
            if (deny) throw new DOMException("Denied", "NotAllowedError");
            content = text;
          },
          readText: async () => content,
        },
      });
    },
    { initial, deny },
  );
}

test("右键增删改与同级顺序，根节点和首尾边界禁止越界", async ({ page, map }) => {
  const root = (await map.snapshot()).model.root!;
  const center = topic(page, root);
  await expect(center).toContainText("中心主题");
  main("新建中心主题");
  await center.click({ button: "right" });
  for (const label of [
    "添加同级主题 Enter",
    "添加上级主题 ⇧Tab",
    "复制副本 ⌘D",
    "上移同级 ⌥↑",
    "下移同级 ⌥↓",
    "添加关联线",
    "添加概要",
  ]) {
    await guarded(map, map.item(label), label);
  }
  await page.keyboard.press("Escape");
  const a = await add(page, map, "添加子主题 Tab", center);
  expect(a.parentId).toBe(root);
  mark("添加子主题 Tab");
  const first = topic(page, a.id);
  await context(map, first, "编辑文字 F2");
  await editor(page).fill("出发前");
  const renamed = await map.commit(() => editor(page).press("Enter"));
  expect(renamed.nodes.find((n) => n.id === a.id)?.content?.text).toBe("出发前");
  mark("编辑文字 F2");
  const b = await add(page, map, "添加同级主题 Enter", first);
  expect(b.parentId).toBe(root);
  mark("添加同级主题 Enter");
  await first.click({ button: "right" });
  await expect(map.item("上移同级 ⌥↑")).toBeDisabled();
  await map.item("下移同级 ⌥↓").click();
  const order = async () => (await map.snapshot()).model.nodes.filter((n) => n.parentId === root).map((n) => n.id);
  await expect.poll(order).toEqual([b.id, a.id]);
  mark("下移同级 ⌥↓");
  await first.click({ button: "right" });
  await expect(map.item("下移同级 ⌥↓")).toBeDisabled();
  await map.commit(() => map.item("上移同级 ⌥↑").click());
  expect(await order()).toEqual([a.id, b.id]);
  mark("上移同级 ⌥↑");
  const parent = await add(page, map, "添加上级主题 ⇧Tab", first);
  expect(parent.parentId).toBe(root);
  expect((await map.snapshot()).model.nodes.find((n) => n.id === a.id)?.parentId).toBe(parent.id);
  mark("添加上级主题 ⇧Tab");
  const remaining = await map.commit(() => context(map, topic(page, parent.id), "删除主题 Del"));
  expect(remaining.nodes.map((n) => n.id)).toEqual([root, b.id]);
  mark("删除主题 Del");
});

test("主栏插入父级与同级，格式刷只修改目标，删除可撤销", async ({ page, map }) => {
  const root = (await map.snapshot()).model.root!;
  const a = await add(page, map, "子主题");
  const b = await add(page, map, "同级主题");
  expect(b.parentId).toBe(root);
  main("添加同级主题 (Enter)");
  const p = await add(page, map, "上级主题");
  expect((await map.snapshot()).model.nodes.find((n) => n.id === b.id)?.parentId).toBe(p.id);
  main("添加上级主题 (⇧Tab)");
  const panel = page.locator(".mm-inspector-shell");
  if (await panel.isVisible()) await map.button("格式").click();
  await expect(panel).toBeHidden();
  await map.button("格式").click();
  await expect(panel).toBeVisible();
  main("格式");
  await map.button("关闭格式面板").click();
  await context(map, topic(page, a.id), "设置格式");
  const shape = panel.getByLabel("形状", { exact: true });
  await shape.click();
  const styled = await map.commit(() => page.getByRole("option", { name: "胶囊形" }).click());
  expect(styled.nodes.find((n) => n.id === a.id)?.style.shape).toBe("pill");
  mark("设置格式");
  await map.button("格式刷").click();
  await expect(map.button("格式刷")).toHaveAttribute("aria-pressed", "true");
  const target = topic(page, b.id);
  await target.click({ button: "right" });
  await expect(map.item("设置格式")).toBeVisible();
  await page.keyboard.press("Escape");
  await expect(map.button("格式刷")).toHaveAttribute("aria-pressed", "true");
  const painted = await map.commit(() => target.click());
  expect(painted.nodes.find((n) => n.id === b.id)?.style).toEqual(styled.nodes.find((n) => n.id === a.id)?.style);
  expect(painted.nodes.find((n) => n.id === p.id)).toEqual(styled.nodes.find((n) => n.id === p.id));
  await expect(map.button("格式刷")).toHaveAttribute("aria-pressed", "false");
  main("格式刷");
  await topic(page, root).click();
  const blank = await map.commit(() => map.button("删除").click());
  expect(blank.nodes).toHaveLength(0);
  main("删除");
  for (const [name, label] of [
    ["格式刷", "格式刷"],
    ["删除", "删除"],
    ["上级主题", "添加上级主题 (⇧Tab)"],
    ["同级主题", "添加同级主题 (Enter)"],
  ] as const) {
    await guarded(map, map.button(name), label, "主工具栏");
  }
  expect((await map.commit(() => map.button("撤销").click())).nodes).toEqual(painted.nodes);
});

test("剪贴板拒绝写入时不删原主题，复制与剪切完整保留分支结构", async ({ page, map }) => {
  const root = (await map.snapshot()).model.root!;
  const a = await add(page, map, "子主题");
  const b = await add(page, map, "子主题");
  const node = topic(page, a.id);
  const center = topic(page, root);
  await map.commit(() => context(map, node, "添加外框"));
  const before = await map.snapshot();
  await clipboard(page, "旧内容", true);
  await context(map, node, "剪切 ⌘X");
  await expect(page.getByText("无法写入剪贴板，原主题已保留")).toBeVisible();
  expect(await map.snapshot()).toEqual(before);
  await context(map, node, "复制 ⌘C");
  const local = await map.commit(() => context(map, center, "粘贴 ⌘V"));
  expect(local.nodes).toHaveLength(5);
  expect(local.boundaries).toHaveLength(2);
  await map.commit(() => map.button("撤销").click());
  await clipboard(page);
  await context(map, node, "复制 ⌘C");
  const payload = JSON.parse(await page.evaluate(() => navigator.clipboard.readText()));
  expect(payload.nodes.map((n: { id: string }) => n.id)).toEqual([a.id, b.id]);
  mark("复制 ⌘C");
  const pasted = await map.commit(() => context(map, center, "粘贴 ⌘V"));
  expect(pasted.boundaries).toHaveLength(2);
  const copies = pasted.nodes.filter((n) => !before.model.nodes.some((o) => o.id === n.id));
  expect(copies).toHaveLength(2);
  expect(copies[1]!.parentId).toBe(copies[0]!.id);
  mark("粘贴 ⌘V");
  const clone = await map.commit(() => context(map, node, "复制副本 ⌘D"));
  expect(clone.nodes).toHaveLength(7);
  expect(clone.boundaries).toHaveLength(3);
  mark("复制副本 ⌘D");
  const cut = await map.commit(() => context(map, node, "剪切 ⌘X"));
  expect(cut.nodes.some((n) => n.id === a.id || n.id === b.id)).toBe(false);
  expect(cut.boundaries).toHaveLength(2);
  expect(JSON.parse(await page.evaluate(() => navigator.clipboard.readText()))).toEqual(payload);
  mark("剪切 ⌘X");
});

test("聚焦后全选、查找替换和外框只作用于当前分支", async ({ page, map }) => {
  const a = await add(page, map, "子主题");
  const b = await add(page, map, "同级主题");
  await map.commit(() => context(map, topic(page, b.id), "添加外框"));
  await topic(page, a.id).click();
  const child = await add(page, map, "子主题");
  const before = await map.snapshot();
  await context(map, topic(page, a.id), "只看此分支");
  await expect(page.locator(".mindmap-node")).toHaveCount(2);
  await expect(page.getByRole("button", { name: /^外框：/ })).toHaveCount(0);
  await page.keyboard.press("ControlOrMeta+a");
  await expect(page.locator(".mindmap-node.is-selected")).toHaveCount(2);
  await map.button("查找替换").click();
  await page.getByLabel("搜索主题", { exact: true }).fill("主题");
  await expect(page.locator(".mm-find-popover output")).toHaveText("0/2");
  await map.button("展开替换").click();
  await page.getByLabel("替换为").fill("改$&");
  const changed = await map.commit(() => map.button("全部替换").click());
  for (const original of before.model.nodes) {
    const row = changed.nodes.find((n) => n.id === original.id);
    if ([a.id, child.id].includes(original.id)) expect(row?.content?.text).toContain("改$&");
    else expect(row).toEqual(original);
  }
  await map.button("关闭查找").click();
  await map.button("返回完整导图").click();
  await expect(page.locator(".mindmap-node")).toHaveCount(4);
  await expect(page.getByRole("button", { name: /^外框：/ })).toHaveCount(1);
  mark("只看此分支");
});

test("右键图标、表情、标签、备注及配图必须保存，清空备注需确认", async ({ page, map }) => {
  const node = page.locator(".mindmap-node");
  const dialog = page.locator("dialog[open]");
  const confirm = () => dialog.getByText("确定", { exact: true }).click();
  for (const [label, token, expected] of [
    ["图标 / 优先级标记", "P1", ["P1"]],
    ["表情", "🎉", ["P1", "🎉"]],
    ["标签", "研发", ["研发"]],
  ] as const) {
    await context(map, node, label);
    if (label === "标签") await dialog.getByLabel("主题标记").fill(token);
    else await dialog.getByLabel("标记 " + token, { exact: true }).click();
    expect((await map.commit(confirm)).nodes[0]!.supplement.markers).toEqual(expected);
    mark(label);
  }
  await context(map, node, "备注说明");
  await dialog.getByLabel("主题备注").fill("保留原稿");
  expect((await map.commit(confirm)).nodes[0]!.supplement.note?.text).toBe("保留原稿");
  mark("备注说明");
  const before = await map.snapshot();
  await map.insert("备注说明");
  await map.button("清空").click();
  await expect(dialog.getByLabel("主题备注")).toHaveValue("");
  expect(await map.snapshot()).toEqual(before);
  expect((await map.commit(confirm)).nodes[0]!.supplement.note).toBeNull();
  mark("清空", "主题备注");
  const image = await map.commit(async () => {
    const chooser = page.waitForEvent("filechooser");
    await context(map, node, "节点配图");
    await (await chooser).setFiles({ name: "branch.png", mimeType: "image/png", buffer: mediaPng });
  });
  expect(image.nodes[0]!.supplement.image?.assetId).toBeTruthy();
  await page.reload();
  await expect(node.getByRole("img", { name: "branch.png" })).toBeVisible();
  await expect(map.button("查看备注")).toHaveCount(0);
  mark("节点配图");
});

test("关闭与取消不能写入草稿，公式从块级切回行内", async ({ page, map }) => {
  const before = await map.snapshot();
  const dialog = page.locator("dialog[open]");
  for (const [entry, area, input, button] of [
    ["标签", "主题标记", "主题标记", "关闭编辑"],
    ["备注说明", "主题备注", "主题备注", "关闭编辑"],
    ["超链接", "主题链接", "链接地址", "关闭编辑"],
    ["超链接", "主题链接", "链接地址", "取消"],
    ["插入 LaTeX 公式", "插入公式", "公式源码", "关闭公式"],
  ] as const) {
    await map.insert(entry);
    await dialog.getByLabel(input).fill(entry === "超链接" ? "https://example.com/" : "abc");
    await map.button(button).click();
    await expect(dialog).toHaveCount(0);
    expect(await map.snapshot()).toEqual(before);
    mark(button, area);
  }
  await map.insert("插入 LaTeX 公式");
  await dialog.getByLabel("公式源码").fill("x^2");
  await map.button("块级").click();
  await map.button("行内").click();
  const model = await map.commit(() => map.button("插入公式").click());
  expect(model.formulas[0]).toMatchObject({ source: "x^2", display: "inline" });
  await expect(page.locator(".mindmap-node .inline sup")).toHaveText("2");
  mark("行内", "插入公式");
});

const api = "http://127.0.0.1:8788/api/artifacts";
const file = async (map: MapFixture, label: string) => {
  await map.button("文件菜单").click();
  await map.item(label).click();
};
const fileMark = (label: string) => mark(label, "文件菜单");
const topMark = (label: string) => mark(label, "顶栏");

test("标题与收藏写入文件信息，深色切换、分享链接和演说不修改导图", async ({ page, request, map }) => {
  await add(page, map, "子主题");
  const before = await map.snapshot();
  const meta = async () => (await request.get(api + "/" + map.id)).json();
  const title = page.getByLabel("思维导图标题");
  await title.fill("  项目计划  ");
  await title.press("Enter");
  await expect.poll(async () => (await meta()).title).toBe("项目计划");
  topMark("思维导图标题");
  await map.button("收藏").click();
  await expect.poll(async () => (await meta()).starred).toBe(true);
  await page.reload();
  await expect(title).toHaveValue("项目计划");
  await map.button("取消收藏").click();
  await expect.poll(async () => (await meta()).starred).toBe(false);
  topMark("收藏");
  await clipboard(page);
  await map.button("分享").click();
  const share = page.getByRole("complementary", {name:"思维导图分享"});
  await share.getByRole("button", { name:"复制链接" }).click();
  expect(await page.evaluate(() => navigator.clipboard.readText())).toBe(new URL("/?doc=" + map.id + "&shared=1", page.url()).href);
  await share.getByRole("button",{name:"关闭"}).click();
  topMark("分享");
  await checkHeaderThemes(page, "思维导图", page.locator(".mm-header"));
  await map.button("演说模式").click();
  const bar = page.getByRole("region", { name: "思维导图演示控制栏" });
  await expect(bar).toContainText("1 / 2");
  await map.button("下一主题 →").click();
  await expect(bar).toContainText("2 / 2 · 分支主题");
  await page.keyboard.press("Escape");
  await expect(bar).toHaveCount(0);
  expect(await map.snapshot()).toEqual(before);
  topMark("演说模式");
  await map.button("所有文件").click();
  await expect(page.getByRole("button", { name: "工作台概览" })).toBeVisible();
  expect(new URL(page.url()).searchParams.has("doc")).toBe(false);
  topMark("所有文件");
});

for (const source of ["文件菜单", "主工具栏"])
  test(source + "应用模板和 Markdown，撤销恢复模板", async ({ page, map }) => {
    const fromFile = source === "文件菜单";
    const open = (label: string) => (fromFile ? file(map, label) : map.button(label).click());
    const template = fromFile ? "免费模板库…" : "模板库";
    await open(template);
    const card = page.locator(".mm-tpl-card").first();
    const built = await map.commit(() => card.click());
    expect(built.nodes.length).toBeGreaterThan(3);
    expect(built.nodes.some((n) => n.parentId === built.root)).toBe(true);
    mark(template, source);
    const markdown = fromFile ? "Markdown 转思维导图…" : "Markdown转导图";
    await open(markdown);
    await page.getByLabel("Markdown 导图文本").fill("# 上线方案\n## 自测\n- 回归\n## 发布");
    const converted = await map.commit(() => map.button("生成思维导图").click());
    expect(converted.nodes.map((n) => n.content?.text)).toEqual(["上线方案", "自测", "回归", "发布"]);
    expect(converted.nodes[2]!.parentId).toBe(converted.nodes[1]!.id);
    expect((await map.commit(() => map.button("撤销").click())).nodes).toEqual(built.nodes);
    mark(markdown, source);
  });

test("文件菜单的查找、文档信息和快捷键指南", async ({ page, map }) => {
  const before = await map.snapshot();
  await file(map, "查找与替换 (⌘F)");
  await page.getByLabel("搜索主题", { exact: true }).fill("中心");
  await map.button("下一个结果").click();
  await expect(page.locator(".mm-find-popover output")).toHaveText("1/1");
  await map.button("关闭查找").click();
  fileMark("查找与替换 (⌘F)");
  await file(map, "文档信息");
  const dialog = page.getByRole("dialog", { name: "文档信息" });
  await expect(dialog).toContainText(map.id);
  await expect(dialog).toContainText("revision " + before.revision);
  await map.button("关闭文档信息").click();
  fileMark("文档信息");
  await file(map, "键盘快捷键 (⌘/)");
  await expect(page.getByRole("dialog", { name: "快捷键指南" })).toContainText("添加同级主题");
  await map.button("关闭快捷键指南").click();
  expect(await map.snapshot()).toEqual(before);
  fileMark("键盘快捷键 (⌘/)");
});

for (const action of ["新建思维导图", "新建空白思维导图", "导入本地导图 (.xmind / .mm / .md)"])
  test(action + " 创建独立文件", async ({ page, request, map }) => {
    const before = await map.snapshot();
    const importing = action.startsWith("导入");
    const created = page.waitForResponse(
      (r) =>
        r.request().method() === "POST" && new URL(r.url()).pathname === "/api/artifacts" + (importing ? "/import" : ""),
    );
    if (importing) {
      const chooser = page.waitForEvent("filechooser");
      await file(map, action);
      await (
        await chooser
      ).setFiles({ name: "大纲.md", mimeType: "text/markdown", buffer: Buffer.from("# 总览\n## 行动清单") });
    } else if (action === "新建思维导图") await map.button(action).click();
    else await file(map, action);
    const response = await created;
    expect(response.ok()).toBeTruthy();
    const payload = await response.json();
    const id = payload.id;
    expect(id).toBeTruthy();
    expect(id).not.toBe(map.id);
    try {
      await expect(page).toHaveURL(new RegExp(id));
      const { artifact } = await (await request.get(api + "/" + id + "/snapshot")).json();
      expect(artifact.payload.kind).toBe("mindmap");
      if (importing) {
        expect(artifact.payload.data.nodes).toHaveLength(2);
        await expect(page.locator(".mindmap-node__text")).toHaveText(["总览", "行动清单"]);
      } else {
        expect(artifact.payload.data.nodes).toHaveLength(0);
        await expect(map.button("中心主题")).toBeVisible();
      }
      expect(await map.snapshot()).toEqual(before);
      mark(action, action === "新建思维导图" ? "顶栏" : "文件菜单");
    } finally {
      await deleteFixture(request, { artifactId: id, revision: 1 });
    }
  });

test("历史当前版命名、下载和生成独立副本，副本保留结构", async ({ page, request, map }) => {
  await add(page, map, "子主题");
  const before = await map.snapshot();
  const area = "历史版本 · 当前版";
  await file(map, "历史版本");
  const panel = page.getByRole("dialog", { name: "历史版本" });
  await panel.getByRole("button", { name: /（当前）/ }).click();
  await map.button("命名版本").click();
  await panel.getByLabel("版本名称").fill("评审基线");
  await map.button("保存名称").click();
  await expect(panel.getByText("评审基线", { exact: true })).toBeVisible();
  mark("命名版本", area);
  const [download] = await Promise.all([page.waitForEvent("download"), map.button("下载此版").click()]);
  expect(JSON.parse(await readFile(await download.path(), "utf8")).model).toEqual(before.model);
  mark("下载此版", area);
  const copying = page.waitForResponse((r) => r.url().endsWith("/revisions/" + before.revision + "/copy"));
  await panel.getByRole("button", { name: "生成副本" }).click();
  const { id } = await (await copying).json();
  expect(id).toBeTruthy();
  expect(id).not.toBe(map.id);
  try {
    await expect(page).toHaveURL(new RegExp(id));
    const { artifact } = await (await request.get(api + "/" + id + "/snapshot")).json();
    expect(artifact.payload.data).toEqual(before.model);
    expect(await map.snapshot()).toEqual(before);
    mark("生成副本", area);
  } finally {
    await deleteFixture(request, { artifactId: id, revision: 1 });
  }
});

test("导出 SVG、PNG、两种 PDF、网页、大纲与完整数据，打印仅渲染导图", async ({ page, map }) => {
  await add(page, map, "子主题");
  const before = await map.snapshot();
  const download = async (label: string, ext: string, mode?: string) => {
    // Authenticated downloads use a blob URL. Check the actual PDF request.
    const [fileObject, response] = await Promise.all([
      page.waitForEvent("download"),
      mode ? page.waitForResponse(r => new URL(r.url()).pathname === new URL(api).pathname + "/" + map.id + "/export/pdf") : undefined,
      file(map, label),
    ]);
    expect(fileObject.suggestedFilename()).toMatch(new RegExp("\\." + ext + "$"));
    if (mode) {
      expect(response?.ok()).toBe(true);
      expect(new URL(response!.url()).searchParams.get("mode")).toBe(mode);
    }
    return readFile(await fileObject.path());
  };
  const svgLabel = "导出矢量图 (.svg)";
  const svg = (await download(svgLabel, "svg")).toString("utf8");
  const size = await page.evaluate((source) => {
    const xml = new DOMParser().parseFromString(source, "image/svg+xml");
    const root = xml.documentElement;
    if (!(root instanceof SVGSVGElement)) throw new Error("SVG 解析失败");
    return { width: root.width.baseVal.value, height: root.height.baseVal.value, text: root.textContent };
  }, svg);
  expect(size.text).toContain("分支主题");
  expect(size.width).toBeGreaterThan(0);
  expect(size.height).toBeGreaterThan(0);
  fileMark(svgLabel);
  const pngLabel = "导出高清图片 (.png)";
  const png = await download(pngLabel, "png");
  expect(png.subarray(1, 4).toString()).toBe("PNG");
  const w = png.readUInt32BE(16),
    h = png.readUInt32BE(20);
  expect(Math.max(w, h)).toBeGreaterThanOrEqual(1600);
  expect(w / h).toBeCloseTo(size.width / size.height, 1);
  fileMark(pngLabel);
  for (const [label, mode] of [
    ["导出单页 PDF (.pdf)", "fit"],
    ["导出分页 PDF (.pdf)", "tile"],
  ] as const) {
    const pdf = await download(label, "pdf", mode);
    expect(pdf.subarray(0, 5).toString()).toBe("%PDF-");
    expect(pdf.toString("latin1")).toContain("%%EOF");
    fileMark(label);
  }
  for (const [label, ext] of [
    ["导出网页与大纲 (.html)", "html"],
    ["导出 Markdown 大纲 (.md)", "md"],
    ["导出完整数据 (.json)", "json"],
  ] as const) {
    const output = (await download(label, ext)).toString("utf8");
    expect(output).toContain("分支主题");
    if (ext === "json") expect(JSON.parse(output).model).toEqual(before.model);
    if (ext === "html") expect(output).toMatch(/<html/i);
    if (ext === "md") expect(output).toContain("# 中心主题");
    fileMark(label);
  }
  await page.emulateMedia({ media: "print" });
  await page.evaluate(() => {
    window.print = () => {
      const img = document.querySelector<HTMLImageElement>("body > .mm-print-page");
      if (img?.naturalWidth && img.getClientRects().length && !document.querySelector(".mm-header")?.getClientRects().length)
        document.body.dataset.printed = String(img.naturalWidth);
    };
  });
  await file(map, "打印 / 另存 PDF");
  await expect(page.locator("body")).toHaveAttribute("data-printed", String(Math.round(size.width)));
  await expect(page.locator(".mm-print-page")).toHaveCount(0);
  await page.emulateMedia({ media: "screen" });
  await expect(page.locator(".mm-header")).toBeVisible();
  expect(await map.snapshot()).toEqual(before);
  fileMark("打印 / 另存 PDF");
});

test("空白导图可粘贴完整长文本，空剪贴板和损坏片段不得落库", async ({ page, map }) => {
  await map.commit(() => map.button("删除").click());
  const long = "计划".repeat(130) + "🙂";
  await clipboard(page, long);
  const canvas = page.getByLabel("脑图画布", { exact: true });
  await canvas.focus();
  const model = await map.commit(() => page.keyboard.press("ControlOrMeta+v"));
  expect(model.nodes[0]!.content?.text).toBe(long);
  await page.locator(".mindmap-node").click();
  await page.keyboard.press("ControlOrMeta+c");
  await expect.poll(() => page.evaluate(() => navigator.clipboard.readText())).toContain("mindmap-fragment");
  const before = await map.snapshot();
  for (const [text, message] of [
    ["", "剪贴板里没有可粘贴的主题内容"],
    ['{"type":"open-office/mindmap-fragment","version":2}', "剪贴板中的主题数据不完整，未粘贴"],
  ] as const) {
    await clipboard(page, text);
    await page.keyboard.press("ControlOrMeta+v");
    await expect(page.getByText(message)).toBeVisible();
    expect(await map.snapshot()).toEqual(before);
  }
});

test("四种主题筛选与十六套风格逐项核对，背景随撤销和重开恢复", async ({ page, map }) => {
  test.setTimeout(65000);
  const open = () => map.button("主题风格").click();
  const picker = page.locator(".mm-theme-popover");
  const cards = picker.locator(".mm-theme-card");
  const groups = [
    ["默认", ["纯色经典蓝", "青竹森绿", "暖杏落日", "暮光魅紫", "极简商务灰", "彩虹灵感"]],
    ["艺术", ["红黑经典", "海上升明月", "为霞尚晚", "黑板报", "书香雅致"]],
    ["多彩", ["极光绿", "法式洋红", "天青拂晓", "金盏日出", "胡桃木"]],
  ] as const;
  await open();
  const all = groups.flatMap(([, names]) => [...names]);
  for (const [name, names] of [...groups, ["全部", all] as const]) {
    const category = picker.getByRole("button", { name, exact: true });
    await category.click();
    await expect(category).toHaveAttribute("aria-pressed", "true");
    await expect(cards).toHaveText([...names]);
    mark(name, "主题风格");
  }
  const ids = [
    "ocean",
    "forest",
    "sunset",
    "violet",
    "graphite",
    "rainbow",
    "crimson-ink",
    "moonlight",
    "evening-glow",
    "chalkboard",
    "scholar",
    "aurora-green",
    "french-rose",
    "sky-cyan",
    "marigold",
    "walnut",
  ];
  const canvas = page.getByLabel("脑图画布", { exact: true });
  const center = page.locator(".mindmap-node--root");
  for (const i of [...ids.keys()].slice(1).concat(0)) {
    const card = cards.nth(i);
    const color = await card
      .locator("rect")
      .first()
      .evaluate((el) => getComputedStyle(el).fill);
    const bg = await card.locator("svg").evaluate((el) => getComputedStyle(el).backgroundColor);
    const model = await map.commit(() => card.click());
    expect(model.settings.themeId).toBe(ids[i]);
    await expect(center).toHaveCSS("background-color", color);
    await expect(canvas).toHaveCSS("background-color", bg);
    if (ids[i] === "chalkboard") {
      await map.commit(() => map.button("撤销").click());
      await expect(canvas).not.toHaveCSS("background-color", bg);
      await map.commit(() => map.button("重做").click());
      await page.reload();
      await expect(canvas).toHaveCSS("background-color", bg);
    }
    await open();
    await expect(card).toHaveAttribute("aria-pressed", "true");
    mark(all[i]!, "主题风格");
  }
  await page.keyboard.press("Escape");
});

test("八种画布背景与色卡一致，手动指定纯白后切换应用配色不覆盖画布", async ({ page, map }) => {
  const before = await map.snapshot();
  const canvas = page.getByLabel("脑图画布", { exact: true });
  await canvas.click({ button: "right", position: { x: 30, y: 75 } });
  await map.item("画布格式设置").click();
  const palette = page.getByRole("group", { name: "画布背景" });
  for (const label of ["雾灰", "暖米", "淡蓝", "薄荷", "浅粉", "深岩", "黑板", "纯白"]) {
    const name = "画布背景 " + label;
    const swatch = palette.getByRole("button", { name });
    const color = await swatch.evaluate(el => getComputedStyle(el).backgroundColor);
    await swatch.click();
    await expect(swatch).toHaveAttribute("aria-pressed", "true");
    await expect(palette.getByRole("button", { pressed: true })).toHaveCount(1);
    await expect(canvas).toHaveCSS("background-color", color);
    mark(name, "画布背景");
  }
  await page.getByRole("button", { name: "选择配色（当前为纯净白）" }).click();
  await page.getByRole("menuitemradio", { name: "深邃黑" }).click();
  await expect(page.locator("html")).toHaveAttribute("data-oo-theme", "office-dark");
  await expect(canvas).toHaveCSS("background-color", "rgb(255, 255, 255)");
  expect(await map.snapshot()).toEqual(before);
});

test("画布右键调节视图与折叠级别，聚焦时不改隐藏分支", async ({ page, map }) => {
  const root = (await map.snapshot()).model.root!;
  const a = await add(page, map, "子主题");
  const b = await add(page, map, "子主题");
  await add(page, map, "子主题");
  await map.button("定位中心主题").click();
  const hidden = await add(page, map, "子主题");
  await add(page, map, "子主题");
  const canvas = page.getByLabel("脑图画布", { exact: true });
  const action = async (label: string) => {
    await canvas.click({ button: "right", position: { x: 30, y: 85 } });
    await page.getByRole("menu", { name: "画布右键菜单" }).getByRole("menuitem", { name: label, exact: true }).click();
  };
  const checked = (label: string) => mark(label, "画布右键");
  await map.button("适合画布").click();
  await context(map, topic(page, a.id), "只看此分支");
  await action("全选主题 ⌘A");
  await expect(page.locator(".mindmap-node.is-selected")).toHaveCount(3);
  checked("全选主题 ⌘A");
  const collapsed = await map.commit(() => action("收起到一级主题"));
  expect(collapsed.nodes.filter((n) => n.collapsed).map((n) => n.id)).toEqual([b.id]);
  await expect(page.locator(".mindmap-node")).toHaveCount(2);
  checked("收起到一级主题");
  const expanded = await map.commit(() => action("展开全部主题"));
  expect(expanded.nodes.filter((n) => n.collapsed)).toHaveLength(0);
  await expect(page.locator(".mindmap-node")).toHaveCount(3);
  checked("展开全部主题");
  await action("定位中心主题 ⌘R");
  await expect(topic(page, root)).toHaveClass(/is-selected/);
  await expect(topic(page, hidden.id)).toBeVisible();
  checked("定位中心主题 ⌘R");
  await map.button("缩放比例").click();
  await map.item("50%").click();
  await action("适合画布");
  await expect(map.button("缩放比例")).not.toHaveText("50%");
  await expect(topic(page, b.id)).toBeInViewport();
  checked("适合画布");
  await action("画布格式设置");
  await expect(page.getByRole("tab", { name: "画布" })).toHaveAttribute("aria-selected", "true");
  checked("画布格式设置");
  await clipboard(page, "右键粘贴");
  const pasted = await map.commit(() => action("粘贴 ⌘V"));
  expect(pasted.nodes.find((n) => n.content?.text === "右键粘贴")?.parentId).toBe(root);
  checked("粘贴 ⌘V");
});

test("等待剪贴板授权期间发生编辑时，剪切只保留复制结果", async ({ page, map }) => {
  const branch = await add(page, map, "子主题");
  await page.evaluate(() => {
    Object.defineProperty(navigator, "clipboard", { configurable: true, value: {
      writeText: (text: string) => new Promise<void>((resolve) => {
        document.body.dataset.pendingCopy = text;
        window.addEventListener("clipboardGranted", () => resolve(), { once: true });
      }),
    } });
  });
  await context(map, topic(page, branch.id), "剪切 ⌘X");
  await expect(page.locator("body")).toHaveAttribute("data-pending-copy", /mindmap-fragment/);
  const added = await add(page, map, "子主题");
  expect(added.parentId).toBe(branch.id);
  const afterEdit = await map.snapshot();
  await page.evaluate(() => window.dispatchEvent(new Event("clipboardGranted")));
  await expect(page.getByText("导图已更改，仅复制了原主题")).toBeVisible();
  expect(await map.snapshot()).toEqual(afterEdit);
  await expect(topic(page, branch.id)).toBeVisible();
  await expect(topic(page, added.id)).toBeVisible();
});
