import { expect, test as base, type Locator, type Page } from "@playwright/test";
import type { InlineStyle, SnapshotEnvelope, TableBlock } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture, openDocument } from "../support/fixtures.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";
import { seedTable, selectText } from "./table-fixture.js";

const normal: InlineStyle = {
  bold: false, italic: false, underline: false, strikethrough: false,
  fontFamily: null, fontSize: 12, color: null, highlight: null, verticalAlign: null,
};
const names = [["计划", "预算"], ["产品", "市场"]];
const test = base.extend<{ grid: {
  id: string; read: () => Promise<{ table: TableBlock; revision: number }>;
  next: () => Promise<TableBlock>; undo: (before: TableBlock) => Promise<void>;
} }>({
  grid: async ({ page, request }, use) => {
    const fixture = await createDocumentFixture(request, "E2E 表格选区");
    const id = fixture.artifactId;
    try {
      await seedTable(request, id, (r, c) => ({
        text: names[r][c], runs: [{ start: 0, end: 2, style: { ...normal, fontSize: 12 + 4 * c + 2 * r } }],
      }));
      const read = async () => {
        const response = await request.get("http://127.0.0.1:8788/api/artifacts/" + id + "/snapshot");
        const { artifact } = await response.json() as SnapshotEnvelope;
        if (artifact.payload.kind !== "document") throw new Error("文档类型错误");
        const block = artifact.payload.data.blocks.find(b => b.id === "table")?.data;
        if (block?.type !== "table") throw new Error("表格不存在");
        return { table: block.data, revision: artifact.revision };
      };
      let revision = (await read()).revision;
      const next = async () => {
        await expect.poll(async () => (await read()).revision).toBe(++revision);
        await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
        return (await read()).table;
      };
      const undo = async (before: TableBlock) => {
        await page.getByRole("tabpanel", { name: "开始", exact: true }).getByRole("button", { name: "撤销", exact: true }).click();
        expect(await next()).toEqual(before);
      };
      await openDocument(page, id);
      await expect(cells(page)).toHaveCount(4);
      await use({ id, read, next, undo });
    } finally { await deleteFixture(request, fixture); }
  },
});

const cells = (page: Page) => page.locator('[data-block-id="table"] td');
const float = (page: Page) => page.locator(".block-table__selection-toolbar");
const menu = (page: Page, name: string) => page.getByRole("menu", { name, exact: true });
const item = (scope: Locator, name: string) => scope.getByRole("menuitem", { name, exact: true });
const button = (scope: Locator, name: string) => scope.getByRole("button", { name, exact: true });
const mark = (area: string, name: string) => checkedControl("文档", area, name);
const toolbar = "两格选区浮栏";
type Axis = "行" | "列";
const context = (axis: Axis) => "表格" + axis + "右键";
const choose = async (page: Page, axis: Axis, index = 1) => {
  const rail = page.getByRole("button", { name: "选择第 " + index + " " + axis, exact: true });
  await rail.click();
  await rail.click({ button: "right" });
  const root = menu(page, axis + "操作菜单");
  await expect(root).toBeVisible();
  return root;
};
async function rectangle(page: Page, end = 1) {
  await cells(page).first().click();
  await cells(page).nth(end).click({ modifiers: ["Shift"] });
  await expect(page.locator(".block-table__cell--selected")).toHaveCount(end === 3 ? 4 : 2);
}
const text = (table: TableBlock) => table.rows.map(row => row.cells.map(cell => cell.content.text));
const selected = (table: TableBlock, axis: Axis) => axis === "行" ? table.rows[0].cells : table.rows.map(r => r.cells[0]);
const rest = (table: TableBlock, axis: Axis) => axis === "行" ? table.rows[1].cells : table.rows.map(r => r.cells[1]);

test("浮栏保留混合字号差异，四种字形与三种色板连续应用到原选区", async ({ page, grid: { read, next } }) => {
  const initial = (await read()).table;
  await rectangle(page);
  const click = (name: string) => button(float(page), name).click();
  const updated = async (name: string) => {
    const table = await next();
    expect(table.rows[1]).toEqual(initial.rows[1]);
    expect(text(table)).toEqual(names);
    await expect(page.locator(".block-table__cell--selected")).toHaveCount(2);
    mark(toolbar, name);
    return table.rows[0].cells;
  };
  for (const [label, sizes] of [["增大字号", [13, 17]], ["减小字号", [12, 16]]] as const) {
    await click(label);
    expect((await updated(label)).map(cell => cell.content.runs[0].style.fontSize)).toEqual(sizes);
  }
  for (const [label, key] of [["加粗", "bold"], ["斜体", "italic"], ["下划线", "underline"], ["删除线", "strikethrough"]] as const) {
    await click(label);
    expect((await updated(label)).map(cell => cell.content.runs[0].style[key])).toEqual([true, true]);
  }
  for (const [label, key, defaultColor, color] of [
    ["底纹颜色", "shading", "#ffff00", "#ffc000"],
    ["字体颜色", "color", "#ff0000", "#0070c0"],
    ["单元格填充颜色", "fillColor", "#f53f3f", "#00b050"],
  ] as const) {
    const values = async (control: string) => (await updated(control)).map(cell =>
      (key === "fillColor" ? cell.style?.fillColor : cell.content.runs[0].style[key])?.toLowerCase());
    await click(label);
    expect(await values(label)).toEqual([defaultColor, defaultColor]);
    await click(label + "更多选项");
    await menu(page, label + "选择").getByRole("menuitemradio", { name: "标准色 " + color }).click();
    expect(await values(label + "更多选项")).toEqual([color, color]);
  }
  await page.reload();
  await expect(cells(page).first()).toHaveCSS("background-color", "rgb(0, 176, 80)");
  await expect(cells(page).first().locator("strong")).toHaveText("计划");
});

test("浮栏只调整选中的字符，合并和拆分保留全部原始格值", async ({ page, grid: { read, next, undo } }) => {
  const before = (await read()).table;
  await selectText(cells(page).first(), 1, 2);
  await button(float(page), "增大字号").click();
  const updated = await next();
  expect(updated.rows[0].cells[0].content.runs.map(run => [run.start, run.end, run.style.fontSize])).toEqual([[0, 1, 12], [1, 2, 13]]);
  expect(updated.rows[0].cells[1]).toEqual(before.rows[0].cells[1]);
  await undo(before);
  await rectangle(page);
  await button(float(page), "合并单元格").click();
  const merged = await next();
  expect(merged.mergedRanges).toEqual([{ startRowId: "r1", endRowId: "r1", startColumnId: "c1", endColumnId: "c2" }]);
  await expect(cells(page).first()).toHaveAttribute("colspan", "2");
  await button(float(page), "拆分单元格").click();
  expect(await next()).toEqual(before);
  mark(toolbar, "合并单元格");
});

for (const source of ["浮栏", "行", "列"] as const) {
  const axis = source === "列" ? "列" : "行";
  const area = source === "浮栏" ? toolbar : context(axis);
  test(area + "六种对齐逐项比对快照与可见位置", async ({ page, grid: { read, next } }) => {
    const before = (await read()).table;
    for (const [key, group, options] of [
      ["horizontalAlign", "水平对齐方式", [["居中对齐", "center"], ["右对齐", "right"], ["左对齐", "left"]]],
      ["verticalAlign", "垂直对齐方式", [["垂直居中", "middle"], [source === "浮栏" ? "底部对齐" : "底端对齐", "bottom"], [source === "浮栏" ? "顶部对齐" : "顶端对齐", "top"]]],
    ] as const) {
      const title = source === "浮栏" ? group : "单元格对齐方式";
      for (const [option, value] of options) {
        if (source === "浮栏") {
          await rectangle(page);
          await button(float(page), title).click();
        } else await item(await choose(page, axis), title).click();
        await item(menu(page, title), option).click();
        const table = await next();
        expect(selected(table, axis).map(cell => cell.style?.[key])).toEqual([value, value]);
        expect(rest(table, axis)).toEqual(rest(before, axis));
        await expect(cells(page).first()).toHaveCSS(key === "horizontalAlign" ? "text-align" : "vertical-align", value);
        mark(area + " · " + title, option);
      }
      mark(area, source === "浮栏" ? title : title + "›");
    }
    const last = (await read()).table;
    await page.reload();
    await expect(cells(page)).toHaveCount(4);
    expect((await read()).table).toEqual(last);
  });
}


for (const axis of ["行", "列"] as const) {
  const area = context(axis);
  test(area + "在目标两侧插入，删除后仅剩一条时保护表格结构", async ({ page, grid: { read, next, undo } }) => {
    const before = (await read()).table;
    const begin = async (label: string) => {
      await item(await choose(page, axis), label).click();
      return menu(page, label);
    };
    const records = (table: TableBlock) => axis === "行" ? table.rows : table.columns;
    const labels = axis === "行" ? ["在上方插入行", "在下方插入行"] : ["在左侧插入列", "在右侧插入列"];
    for (const [i, name] of labels.entries()) {
      await item(await begin("插入行列"), name).click();
      const result = await next();
      const ids = records(result).map(v => v.id);
      expect(new Set(ids).size).toBe(3);
      ids.splice(i, 1);
      expect(ids).toEqual(records(before).map(v => v.id));
      if (axis === "行") expect(text(result)[i]).toEqual(["", ""]);
      else expect(text(result).map(row => row[i])).toEqual(["", ""]);
      await undo(before);
      mark(area + " · 插入行列", name);
    }
    mark(area, "插入行列›");
    const remove = "删除当前" + axis;
    await item(await begin("删除行列"), remove).click();
    const after = await next();
    expect(records(after)).toEqual(records(before).slice(1));
    expect(text(after)).toEqual(axis === "行" ? names.slice(1) : names.map(row => row.slice(1)));
    await expect(item(await begin("删除行列"), remove)).toBeDisabled();
    await page.keyboard.press("Escape");
    await page.keyboard.press("Escape");
    await undo(before);
    mark(area + " · 删除行列", remove);
    mark(area, "删除行列›");
  });

  test(area + "合并拆分往返、禁用方向与重开", async ({ page, grid: { read, next } }) => {
    const before = await read();
    const root = await choose(page, axis);
    const split = item(root, "拆分单元格");
    await expect(split).toBeDisabled();
    await split.evaluate(el => (el as HTMLButtonElement).click());
    expect(await read()).toEqual(before);
    checkedGuard("文档", area, "拆分单元格");
    await item(root, "合并单元格").click();
    const after = await next();
    expect(after.mergedRanges).toEqual([{
      startRowId: "r1", endRowId: axis === "行" ? "r1" : "r2",
      startColumnId: "c1", endColumnId: axis === "行" ? "c2" : "c1",
    }]);
    await page.reload();
    await expect(cells(page).first()).toHaveAttribute(axis === "行" ? "colspan" : "rowspan", "2");
    await choose(page, axis);
    await expect(item(root, "合并单元格")).toBeDisabled();
    await split.click();
    expect(await next()).toEqual(before.table);
    await expect(cells(page)).toHaveCount(4);
    mark(area, "合并单元格");
    mark(area, "拆分单元格");
  });

  test(area + "复制、剪切和粘贴核对剪贴板文本、稳定标识和撤销", async ({ page, grid: { read, next, undo } }) => {
    await page.context().grantPermissions(["clipboard-write", "clipboard-read"]);
    const before = await read();
    const contents = axis === "行" ? "计划\t预算" : "计划\n产品";
    const readClipboard = () => page.evaluate(() => navigator.clipboard.readText());
    const write = (value: string) => page.evaluate(str => navigator.clipboard.writeText(str), value);
    const act = async (action: string) => {
      const root = await choose(page, axis);
      await item(root, action).click();
      await expect(root).toBeHidden();
    };
    await act("复制");
    await expect.poll(readClipboard).toBe(contents);
    expect(await read()).toEqual(before);
    mark(area, "复制⌘C");
    await write("覆盖");
    await act("剪切");
    const cut = await next();
    expect(await readClipboard()).toBe(contents);
    expect(selected(cut, axis).map(c => c.content.text)).toEqual(["", ""]);
    expect(selected(cut, axis).map(c => c.id)).toEqual(selected(before.table, axis).map(c => c.id));
    expect(rest(cut, axis)).toEqual(rest(before.table, axis));
    await undo(before.table);
    mark(area, "剪切⌘X");
    await write(axis === "行" ? '"标题\t内容"\t🙂' : '"标题\t内容"\n🙂');
    await act("粘贴");
    const pasted = await next();
    expect(selected(pasted, axis).map(c => c.content.text)).toEqual(["标题\t内容", "🙂"]);
    expect(rest(pasted, axis)).toEqual(rest(before.table, axis));
    await undo(before.table);
    mark(area, "粘贴⌘V");
  });

  test(area + "设置字号、清除格式、调整行高或列宽并撤销", async ({ page, grid: { read, next, undo } }) => {
    const before = (await read()).table;
    await item(await choose(page, axis), "字体设置").click();
    const font = page.getByRole("dialog", { name: "字体设置" });
    await font.getByRole("combobox",{name:"西文字体",exact:true}).click();
    await page.getByRole("option",{name:"Arial",exact:true}).click();
    await font.getByRole("spinbutton", { name: "字号" }).fill("24");
    await font.getByLabel("下划线线型").selectOption("dotted");
    await button(font, "下划线颜色").click();
    await page.getByRole("menuitemradio", {name:"标准色 #ff0000",exact:true}).click();
    await font.getByLabel("双删除线",{exact:true}).check();
    await font.getByLabel("全部大写字母",{exact:true}).check();
    await font.getByLabel("上标",{exact:true}).check();
    await font.getByRole("tab",{name:"高级"}).click();
    await font.getByLabel("间距方式").selectOption("紧缩");
    await font.getByLabel("间距值").fill("1.5");
    await font.getByLabel("字符缩放").fill("108");
    await button(font, "确定").click();
    const styled = await next();
    for (const cell of selected(styled, axis)) {
      expect(cell.content.runs[0].style).toMatchObject({westernFontFamily:"Arial, sans-serif",fontSize:24, underline:true,underlineStyle:"dotted",underlineColor:"#ff0000",fontCaps:"allCaps",doubleStrike:true,strikethrough:true,verticalAlign:"superscript",letterSpacing:-2,charScale:108});
    }
    expect(rest(styled, axis)).toEqual(rest(before, axis));
    mark(area, "字体设置");
    await item(await choose(page, axis), "清除格式").click();
    const cleared = await next();
    for (const cell of selected(cleared, axis)) {
      expect(cell.content.runs[0].style.westernFontFamily).toBeUndefined();
      expect(cell.content.runs).toMatchObject([{ start: 0, end: 2, style: { ...normal, fontSize: null } }]);
      expect(cell.content.runs.some(r=>r.style.underlineColor || r.style.fontCaps || r.style.doubleStrike)).toBe(false);
    }
    expect(rest(cleared, axis)).toEqual(rest(before, axis));
    expect(text(cleared)).toEqual(names);
    await undo(styled);
    await undo(before);
    mark(area, "清除格式");
    await item(await choose(page, axis), "表格属性").click();
    const properties = page.getByRole("dialog", { name: "表格属性" });
    if (axis === "行") await properties.getByLabel("行高（px）").fill("81");
    else await properties.getByLabel("列宽（px）").fill("240");
    await button(properties, "应用").click();
    const resized = await next();
    if (axis === "行") expect(resized.rows.map(r => r.height)).toEqual([81, before.rows[1].height]);
    else expect(resized.columns.map(c => c.width)).toEqual([240, before.columns[1].width]);
    expect(text(resized)).toEqual(names);
    await undo(before);
    mark(area, "表格属性");
  });

  test(area + "批注定位到所选单元格，题注和书签关联原表格", async ({ page, request, grid: { id, read, next } }) => {
    const before = await read();
    await item(await choose(page, axis), "批注").click();
    const review = page.getByRole("complementary", { name: "文档审阅" });
    await review.getByPlaceholder("评论内容，可使用 @用户ID").fill("核对" + axis);
    await button(review, "添加评论").click();
    const endpoint = "http://127.0.0.1:8788/api/artifacts/" + id;
    await expect.poll(async () => (await (await request.get(endpoint + "/reviews")).json()).threads[0]?.anchor.ranges)
      .toEqual(selected(before.table, axis).map(cell => ({
        blockId: "table", rowId: cell.id.slice(0, 2), cellId: cell.id, start: 0, end: 2,
      })));
    expect(await read()).toEqual(before);
    mark(area, "批注");
    await page.reload();
    await item(await choose(page, axis), "书签").click();
    const panel = page.getByRole("complementary", { name: "书签与引用" });
    const refs = async () => (await (await request.get(endpoint + "/snapshot")).json()).artifact.payload.data.references;
    await panel.getByLabel("书签名称", { exact: true }).fill("预算表");
    await button(panel, "添加书签").click();
    expect(await next()).toEqual(before.table);
    expect((await refs()).bookmarks).toMatchObject([{ name: "预算表", blockId: "table" }]);
    mark(area, "书签");
    await button(panel, "关闭书签与引用").click();
    await item(await choose(page, axis), "题注").click();
    await expect(panel.getByPlaceholder("图 / 表")).toHaveValue("表");
    await panel.getByLabel("题注说明", { exact: true }).fill("项目预算");
    await button(panel, "插入题注").click();
    expect(await next()).toEqual(before.table);
    expect((await refs()).captions).toMatchObject([{ targetBlockId: "table", label: "表" }]);
    await page.reload();
    await expect(page.locator('[data-reference-kind="caption"]')).toHaveText("表 1");
    mark(area, "题注");
  });
}

const presets = [
  ["下框线", "bottom"], ["上框线", "top"], ["左框线", "left"], ["右框线", "right"],
  ["所有框线", "all"], ["外部框线", "outer"], ["内部框线", "inner"],
  ["内部横框线", "innerHorizontal"], ["内部竖框线", "innerVertical"],
  ["斜向下框线", "diagonalDown"], ["斜向上框线", "diagonalUp"],
] as const;

function edgeKeys(preset: string, axis: Axis, i: number): string[] {
  const start = axis === "行" ? "left" : "top";
  const end = axis === "行" ? "right" : "bottom";
  if (preset.startsWith("inner")) return [i ? start : end];
  if (preset === "all") return ["bottom", "left", "right", "top"];
  if (preset === "outer") return edgeKeys("all", axis, i).filter(key => key !== (i ? start : end));
  return (preset === start && i === 1) || (preset === end && i === 0) ? [] : [preset];
}

for (const source of ["浮栏", "行", "列"] as const) {
  const axis = source === "列" ? "列" : "行";
  const area = source === "浮栏" ? toolbar : context(axis);
  const title = source === "浮栏" ? "边框和框线" : "边框";
  const section = area + " · 边框";
  const open = async (page: Page, vertical = false) => {
    if (source === "浮栏") {
      await rectangle(page, vertical ? 2 : 1);
      await button(float(page), title).click();
    } else await item(await choose(page, axis), title).click();
    const panel = menu(page, title);
    await expect(panel).toBeVisible();
    return panel;
  };
  test(section + "逐边核验四周、内部、外框、斜线与清除", async ({ page, grid: { read, next, undo } }) => {
    const initial = await read();
    const panel = await open(page);
    const blocked = axis === "行" ? "内部横框线" : "内部竖框线";
    const disabled = item(panel, blocked);
    await expect(disabled).toBeDisabled();
    await disabled.evaluate(el => (el as HTMLButtonElement).click());
    expect(await read()).toEqual(initial);
    checkedGuard("文档", section, blocked);
    await page.keyboard.press("Escape");
    if (source !== "浮栏") await page.keyboard.press("Escape");
    for (const [label, preset] of presets) {
      if (label === blocked && source !== "浮栏") continue;
      const orientation = label === blocked ? "列" : axis;
      await item(await open(page, orientation === "列"), label).click();
      const changed = await next();
      expect(rest(changed, orientation)).toEqual(rest(initial.table, orientation));
      for (const [i, cell] of selected(changed, orientation).entries()) {
        const borders = cell.style?.borders ?? {};
        const expected = edgeKeys(preset, orientation, i);
        expect(Object.keys(borders).sort(), label).toEqual(expected);
        for (const edge of Object.values(borders)) {
          expect(edge).toMatchObject({ style: "solid", width: 1 });
          expect(edge.color.toLowerCase()).toBe("#86909c");
        }
      }
      if (preset === "diagonalDown" || preset === "diagonalUp") {
        const prop = preset === "diagonalDown" ? "--oo-table-diagonal-down" : "--oo-table-diagonal-up";
        const gradient = await cells(page).first().evaluate((node, key) => getComputedStyle(node).getPropertyValue(key), prop);
        expect(gradient).toContain(preset === "diagonalDown" ? "to top right" : "to bottom right");
      }
      if (preset === "all") {
        await item(await open(page), "无框线").click();
        const cleared = await next();
        for (const cell of selected(cleared, axis)) expect(cell.style?.borders ?? {}).toEqual({});
        await page.emulateMedia({ media: "print" });
        await expect(cells(page).first()).toHaveCSS("border-top-style", "none");
        await page.emulateMedia({ media: "screen" });
        await undo(changed);
        mark(section, "无框线");
      }
      await undo(initial.table);
      mark(section, label);
    }
    mark(area, source === "浮栏" ? title : title + "›");
  });

  test(section + "自定义颜色和线型线宽，返回无写入，应用单步撤销", async ({ page, grid: { read, next, undo } }) => {
    const original = await read();
    const panel = await open(page);
    await item(panel, "边框设置").click();
    await expect(panel.getByLabel("边框颜色")).toBeVisible();
    await item(panel, "返回").click();
    await expect(item(panel, "下框线")).toBeVisible();
    expect(await read()).toEqual(original);
    mark(section, "边框设置");
    mark(section + "设置", "返回");
    await item(panel, "边框设置").click();
    await panel.getByLabel("边框颜色").fill("#123abc");
    for (const [label, option] of [["边框线型", "虚线"], ["边框宽度", "3 px"]]) {
      await panel.getByRole("combobox", { name: label, exact: true }).click();
      await page.getByRole("option", { name: option, exact: true }).click();
    }
    await item(panel, "应用到所有框线").click();
    const applied = await next();
    await expect(panel).toBeHidden();
    expect(rest(applied, axis)).toEqual(rest(original.table, axis));
    for (const cell of selected(applied, axis)) {
      const edges = cell.style?.borders ?? {};
      expect(Object.keys(edges).sort()).toEqual(["bottom", "left", "right", "top"]);
      for (const edge of Object.values(edges)) {
        expect(edge).toMatchObject({ style: "dashed", width: 3 });
        expect(edge.color.toLowerCase()).toBe("#123abc");
      }
    }
    await expect(cells(page).first()).toHaveCSS("border-top-style", "dashed");
    await expect(cells(page).first()).toHaveCSS("border-top-color", "rgb(18, 58, 188)");
    await page.emulateMedia({ media: "print" });
    await expect(cells(page).first()).toHaveCSS("border-top-width", "3px");
    await page.emulateMedia({ media: "screen" });
    await undo(original.table);
    for (const control of ["边框颜色", "边框线型", "边框宽度", "应用到所有框线"]) mark(section + "设置", control);
  });
}


test("弹层逐级退出，窄窗口可以操作子菜单和最后一项，空格不会替换选区", async ({ page, grid: { read, next } }) => {
  const before = await read();
  await rectangle(page);
  for (const [trigger, panel] of [["字体颜色更多选项", "字体颜色选择"], ["边框和框线", "边框和框线"], ["水平对齐方式", "水平对齐方式"]]) {
    await button(float(page), trigger).click();
    await expect(menu(page, panel)).toBeVisible();
    await page.keyboard.press("Escape");
    await expect(menu(page, panel)).toBeHidden();
    await expect(page.locator(".block-table__cell--selected")).toHaveCount(2);
  }
  const root = await choose(page, "行");
  const align = item(root, "单元格对齐方式");
  await align.focus();
  await align.press("ArrowRight");
  const nested = menu(page, "单元格对齐方式");
  await expect(item(nested, "左对齐")).toBeFocused();
  await page.keyboard.press("ArrowLeft");
  await expect(nested).toBeHidden();
  await expect(align).toBeFocused();
  await align.press("Space");
  await expect(nested).toBeVisible();
  await page.keyboard.press("Escape");
  await expect(nested).toBeHidden();
  await expect(root).toBeVisible();
  expect(await read()).toEqual(before);
  await page.setViewportSize({ width: 540, height: 330 });
  await expect(root).toBeInViewport({ ratio: 1 });
  await item(root, "边框").click();
  const borders = menu(page, "边框");
  await expect(borders).toBeInViewport({ ratio: 1 });
  await item(borders, "边框设置").click();
  await expect(borders.getByLabel("边框颜色")).toBeInViewport();
  await page.keyboard.press("Escape");
  await expect(borders).toBeHidden();
  await item(root, "清除格式").click();
  const cleared = await next();
  expect(text(cleared)).toEqual(names);
  expect(cleared.rows[0].cells.map(c => c.content.runs[0].style.fontSize)).toEqual([null, null]);
  expect(cleared.rows[1]).toEqual(before.table.rows[1]);
});

test("剪切权限被拒时保留原行，重新打开菜单不会遗留错误", async ({ page, grid: { read } }) => {
  await page.evaluate(() => {
    const denied = () => Promise.reject(new DOMException("未授权", "NotAllowedError"));
    Object.defineProperty(navigator, "clipboard", { configurable: true, value: { write: denied, writeText: denied } });
  });
  const before = await read();
  const root = await choose(page, "行");
  await item(root, "剪切").click();
  await expect(root.getByRole("alert")).toContainText("剪切失败");
  expect(await read()).toEqual(before);
  await page.keyboard.press("Escape");
  await expect(root).toBeHidden();
  await choose(page, "行", 2);
  await expect(root.getByRole("alert")).toHaveCount(0);
  expect(await read()).toEqual(before);
});
