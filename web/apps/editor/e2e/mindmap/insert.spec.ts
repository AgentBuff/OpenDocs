import { expect, test } from "@playwright/test";
import { insertFixture } from "../support/insertFixture.js";
import { mediaPng } from "../support/mediaFixture.js";
import { checkedControl } from "../support/toolbarChecks.js";

const check = (label: string, area = "插入") => checkedControl("思维导图", area, label);

test("插入标记、表情、标签、备注、超链接与配图，重开后可清空和撤销", async ({ page, request }, info) => {
  const { snapshot, remove, button, commit, insert, item } = await insertFixture(request, page, "mindmap");
  const dialog = page.locator("dialog[open]");
  const node = page.locator(".mindmap-node");
  const confirm = () => dialog.getByText("确定", { exact: true }).click();
  try {
    const before = await snapshot();
    await insert("图标 / 优先级标记");
    await dialog.getByLabel("标记 P1", { exact: true }).click();
    await dialog.getByText("任务进度").click();
    await dialog.getByLabel("标记 ✅").click();
    await dialog.getByText("旗帜与星标").click();
    await dialog.getByLabel("标记 🚩").click();
    await expect(dialog.getByLabel("主题标记")).toHaveValue("P1, ✅, 🚩");
    await dialog.getByText("优先级", { exact: true }).click();
    await expect(dialog.getByLabel("标记 P1", { exact: true })).toHaveAttribute("aria-pressed", "true");
    await dialog.screenshot({ path: info.outputPath("markers.png") });
    expect(await snapshot()).toEqual(before);
    const first = await commit(confirm);
    expect(first.nodes[0]!.supplement.markers).toEqual(["P1", "✅", "🚩"]);
    check("图标 / 优先级标记");
    check("插入", "主工具栏");
    for (const label of ["优先级", "任务进度", "旗帜与星标", "主题标记", "确定"]) check(label, "主题标记");
    for (const [label, area] of [["P1", "优先级"], ["✅", "任务进度"], ["🚩", "旗帜与星标"]]) check("标记 " + label, area === "优先级" ? "主题标记" : "标记 · " + area);

    await insert("表情");
    await dialog.getByLabel("标记 🎉").click();
    expect((await commit(confirm)).nodes[0]!.supplement.markers.at(-1)).toBe("🎉");
    check("表情");
    check("标记 🎉", "标记 · 表情与提醒");
    await insert("标签");
    await dialog.getByLabel("主题标记").fill("重".repeat(22));
    await expect(dialog.getByText("确定")).toBeDisabled();
    await dialog.getByLabel("主题标记").fill("P1, ✅, 🚩, 🎉, 研发，研发, 待评审");
    const tags = ["P1", "✅", "🚩", "🎉", "研发", "待评审"];
    expect((await commit(confirm)).nodes[0]!.supplement.markers).toEqual(tags);
    await expect(node.locator("em")).toHaveText(tags);
    check("标签");
    const note = "讨论目标\n复核上线时间";
    await insert("备注说明");
    await expect(dialog.getByLabel("主题备注")).toBeFocused();
    await page.keyboard.insertText(note);
    expect((await commit(confirm)).nodes[0]!.supplement.note?.text).toBe(note);
    await expect(button("查看备注")).toHaveAttribute("title", note);
    check("备注说明");
    check("主题备注", "主题备注");
    check("确定", "主题备注");
    await button("查看备注").click();
    await dialog.getByLabel("主题备注").fill("不保存");
    await dialog.getByText("取消").click();
    await expect(button("查看备注")).toHaveAttribute("title", note);
    check("取消", "主题备注");

    const href = "https://example.com/roadmap?a=2#demo";
    await insert("超链接");
    const input = dialog.getByLabel("链接地址");
    await expect(input).toBeFocused();
    await input.fill("file:///draft");
    await expect(dialog.getByRole("alert")).toContainText("有效");
    await expect(dialog.getByText("确定")).toBeDisabled();
    await input.fill(href);
    await expect(dialog.getByRole("link")).toHaveAttribute("href", href);
    expect((await commit(confirm)).nodes[0]!.supplement.hyperlink).toBe(href);
    await expect(node.getByRole("link")).toHaveAttribute("href", href);
    check("超链接");
    check("链接地址", "主题链接");
    check("确定", "主题链接");
    const model = await commit(async () => {
      const chooser = page.waitForEvent("filechooser");
      await insert("节点配图");
      await (await chooser).setFiles({ name: "target.png", mimeType: "image/png", buffer: mediaPng });
    });
    const image = node.getByRole("img", { name: "target.png" });
    await expect.poll(() => image.evaluate((el: HTMLImageElement) => el.naturalWidth)).toBe(120);
    expect(model.nodes[0]!.supplement.image?.assetId).toBeTruthy();
    check("节点配图");
    await page.reload();
    await expect(node.locator("em")).toHaveText(tags);
    await expect(image).toBeVisible();
    await expect(button("查看备注")).toHaveAttribute("title", note);
    await expect(node.getByRole("link")).toHaveAttribute("href", href);
    expect(await node.evaluate(el => {
      const rect = el.getBoundingClientRect();
      return [...el.querySelectorAll("img,em,.mindmap-node__text,.mindmap-node__badges")].every(child => {
        const box = child.getBoundingClientRect();
        return box.left >= rect.left && box.right <= rect.right && box.top >= rect.top && box.bottom <= rect.bottom;
      });
    })).toBe(true);
    await node.screenshot({ path: info.outputPath("topic.png") });
    await node.click({ button: "right" });
    await item("超链接").click();
    await expect(input).toHaveValue(href);
    await dialog.getByText("清空").click();
    expect((await commit(confirm)).nodes[0]!.supplement.hyperlink).toBeNull();
    await expect(node.getByRole("link")).toHaveCount(0);
    check("超链接", "主题右键");
    check("清空", "主题链接");
    expect(await commit(() => button("撤销").click())).toEqual(model);
    await button("大纲模式").click();
    await expect(page.getByRole("treeitem").getByRole("link")).toHaveAttribute("href", href);
    await expect(page.getByRole("treeitem").getByTitle(note)).toBeVisible();
  } finally { await remove(); }
});

test("公式先预览再提交，块级及行内公式可分别改动、撤销、重开", async ({ page, request }, info) => {
  const { commit, insert, item, snapshot, remove, button } = await insertFixture(request, page, "mindmap");
  const node = page.locator(".mindmap-node");
  const dialog = page.locator("dialog[open]");
  try {
    const original = await snapshot();
    await insert("插入 LaTeX 公式");
    await expect(button("插入公式")).toBeDisabled();
    await button("圆面积").click();
    await expect(dialog.locator("sup")).toHaveText("2");
    await button("取消").click();
    expect(await snapshot()).toEqual(original);
    await insert("插入 LaTeX 公式");
    await button("勾股定理").click();
    await expect(dialog.locator("sup")).toHaveCount(3);
    await button("二次方程求根").click();
    await button("块级").click();
    await expect(dialog.locator(".oo-math__frac-den")).toHaveText("2a");
    await dialog.screenshot({ path: info.outputPath("formula.png") });
    const math = await commit(() => button("插入公式").click());
    expect(math.formulas[0]).toMatchObject({ display: "block", nodeId: math.root, source: expect.stringContaining("\\sqrt") });
    await expect(node.locator(".block .oo-math__frac-den")).toHaveText("2a");
    await node.click({ button: "right" });
    await item("添加公式").click();
    await dialog.getByLabel("公式源码").fill("S=\\pi r^2");
    const two = await commit(() => button("插入公式").click());
    expect(two.formulas).toHaveLength(2);
    await expect(node.locator(".inline sup")).toHaveText("2");
    await page.getByLabel("公式 LaTeX").fill("r^3");
    const edited = await commit(() => page.getByLabel("公式 LaTeX").blur());
    expect(edited.formulas.find(f => f.display === "inline")?.source).toBe("r^3");
    await expect(node.locator(".inline sup")).toHaveText("3");
    expect(await commit(() => button("撤销").click())).toEqual(two);
    await page.reload();
    await expect(node.locator(".inline sup")).toHaveText("2");
    await expect(node.locator(".block .oo-math__frac-num")).toBeVisible();
    await node.locator(".inline").click();
    const reduced = await commit(() => button("删除公式").click());
    expect(reduced.formulas).toEqual(math.formulas);
    check("插入 LaTeX 公式");
    check("添加公式", "主题右键");
    for (const label of ["取消", "圆面积", "勾股定理", "二次方程求根", "块级", "公式源码", "插入公式"]) check(label, "插入公式");
  } finally { await remove(); }
});

test("关联线、概要、外框保存实际选择，右键和快捷按钮支持同一操作", async ({ page, request }) => {
  const { button, commit, insert, item, snapshot, remove } = await insertFixture(request, page, "mindmap");
  try {
    const root = page.locator(".mindmap-node--root");
    const nodes = page.locator(".mindmap-node--branch");
    for (let i = 0; i < 3; i++) {
      await root.click();
      await commit(async () => {
        await button("子主题").click();
        await page.getByRole("textbox", { name: "主题文字" }).press("Escape");
      });
      await expect(nodes).toHaveCount(i + 1);
    }
    const ids = await nodes.evaluateAll(list => list.map(el => el.getAttribute("data-node-id")!));
    const select = async (...which: number[]) => {
      for (const [index, pos] of which.entries()) await nodes.nth(pos).click({ modifiers: index ? ["Shift"] : [] });
    };
    for (const area of ["插入", "主工具栏", "主题右键"]) {
      const add = async (label: string, quick: string, target: number) => {
        if (area === "主工具栏") return button(quick).click();
        if (area === "插入") return insert(label);
        await nodes.nth(target).click({ button: "right" });
        await item(label).click();
      };
      const original = (await snapshot()).model;
      await select(2, 0);
      const linked = await commit(() => add("添加关联线", "关联线", 0));
      expect(linked.edges).toMatchObject([{ sourceId: ids[2], targetId: ids[0] }]);
      await expect(page.locator(".mindmap-link-hit")).toHaveCount(1);
      await page.getByLabel("关联线标签").fill("相关");
      await commit(() => page.getByLabel("关联线标签").blur());
      await expect(page.locator(".mindmap-link-label")).toHaveText("相关");
      await select(2, 0, 1);
      const grouped = await commit(() => add("添加概要", "概要", 1));
      expect(grouped.summaries).toMatchObject([{ startNodeId: ids[0], endNodeId: ids[2] }]);
      await page.getByLabel("概要标签").fill("阶段任务");
      await commit(() => page.getByLabel("概要标签").blur());
      await select(1);
      const framed = await commit(() => add("添加外框", "外框", 1));
      expect(framed.boundaries).toMatchObject([{ rootNodeId: ids[1] }]);
      await page.getByLabel("外框标签").fill("本期目标");
      const edited = await commit(() => page.getByLabel("外框标签").blur());
      await page.reload();
      await expect(button("外框：本期目标")).toBeVisible();
      await expect(button("概要：阶段任务")).toBeVisible();
      await expect(page.locator(".mindmap-link-label")).toHaveText("相关");
      expect((await snapshot()).model).toEqual(edited);
      for (let i = 0; i < 6; i++) await commit(() => button("撤销").click());
      expect((await snapshot()).model).toEqual(original);
      for (const label of area === "主工具栏" ? ["添加关联线", "添加分支概要", "添加子树外框"] : ["添加关联线", "添加概要", "添加外框"]) check(label, area);
    }
  } finally { await remove(); }
});


test("逐个选择四组标记，核对节点和服务端数组，整组撤销", async ({ page, request }) => {
  const { button, insert, remove, commit, snapshot } = await insertFixture(request, page, "mindmap");
  const dialog = page.locator("dialog[open]");
  try {
    const original = (await snapshot()).model;
    for (const [group, symbols] of [
      ["优先级", ["P1", "P2", "P3", "P4", "P5", "1️⃣", "2️⃣", "3️⃣", "4️⃣", "5️⃣"]],
      ["任务进度", ["⭕", "◔", "◑", "◕", "✅", "⏳", "🚫", "🔄"]],
      ["旗帜与星标", ["🚩", "⚑", "⭐", "🌟", "🔥", "💡", "🎯", "📌"]],
      ["表情与提醒", ["👍", "❤️", "🎉", "⚠️", "❓", "💬", "🚀", "🏆"]],
    ] as const) {
      await insert("图标 / 优先级标记");
      await dialog.getByText(group, { exact: true }).click();
      const expected: string[] = [];
      for (const symbol of symbols) {
        const tool = dialog.getByRole("button", { name: "标记 " + symbol, exact: true });
        await tool.click();
        expected.push(symbol);
        await expect(tool).toHaveAttribute("aria-pressed", "true");
        await expect(dialog.getByLabel("主题标记")).toHaveValue(expected.join(", "));
      }
      const saved = await commit(() => dialog.getByText("确定").click());
      expect(saved.nodes[0]?.supplement.markers).toEqual(symbols);
      await expect(page.locator(".mindmap-node em")).toHaveText(expected);
      await insert("图标 / 优先级标记");
      await dialog.getByText("清空").click();
      await expect(dialog.getByLabel("主题标记")).toHaveValue("");
      await dialog.getByText("取消").click();
      expect((await snapshot()).model).toEqual(saved);
      expect(await commit(() => button("撤销").click())).toEqual(original);
      check(group, "主题标记");
      for (const symbol of symbols) check("标记 " + symbol, group === "优先级" ? "主题标记" : "标记 · " + group);
    }
    check("取消", "主题标记");
    check("清空", "主题标记");
  } finally { await remove(); }
});

