import { expect, test, type Page } from "@playwright/test";
import { select, setup, sample, api } from "../support/formattedDocument.js";
import { checkedControl } from "../support/toolbarChecks.js";

const tab = (page: Page, name: string) => page.getByRole("tab", { name, exact: true }).click();
const click = (page: Page, name: string) => page.locator(".doc-ribbon__card").getByRole("button", { name, exact: true }).click();
async function menu(page: Page, label: string, item: string | RegExp) {
  await click(page, label);
  await page.getByRole("menuitem", { name: item, exact: true }).click();
}

// The Tencent sample covers opening each menu without changing the file.
// Persistence, reload and undo checks below only run against disposable local fixtures.
function compared(area: string, name: string, note: string) {
  checkedControl("文档", area, name);
  test.info().annotations.push({
    type: "toolbar-tencent-menu",
    description: JSON.stringify(["文档", area, name, "菜单核对 · " + note]),
  });
}

test("页面大小的十二个腾讯纸型和本地扩展规格在两个入口一致，横向保留原选择", async ({ page, request }) => {
  test.setTimeout(120000);
  const doc = await setup(page, request);
  const sizes = [
    ["A4", 210, 297], ["6号信封", 120, 230], ["7号信封", 162, 229], ["9号信封", 229, 324],
    ["A3", 297, 420], ["8开", 260, 368], ["16开", 184, 260], ["大16开", 210, 285],
    ["32开", 130, 184], ["大32开", 140, 203], ["3号信封", 125, 176], ["5号信封", 110, 220],
    ["B5", 176, 250], ["Letter", 215.9, 279.4],
  ] as const;
  try {
    await tab(page, "页面");
    await click(page, "页面大小");
    const entries = page.getByRole("menu", { name: "页面大小" }).getByRole("menuitem");
    await expect(entries).toHaveText([...sizes.map(([n, w, h]) => n === "Letter" ? "Letter (8.5×11in)" : n + " (" + w + "×" + h + "mm)"), "自定义页面大小"]);
    await page.keyboard.press("Escape");
    await doc.transact(() => menu(page, "页面方向", "横向"));
    for (const [name, w, h] of [...sizes.slice(1), sizes[0]]) {
      const { model } = await doc.transact(() => menu(page, "页面大小", new RegExp("^" + name + " ")));
      expect(model.pageSetup!.width * 25.4 / 72).toBeCloseTo(h, 2);
      expect(model.pageSetup!.height * 25.4 / 72).toBeCloseTo(w, 2);
      await click(page, "页面设置");
      await expect(page.getByRole("combobox", { name: "纸张规格" })).toContainText(name);
      await page.keyboard.press("Escape");
    }
    compared("页面", "页面大小", "12 种纸型的顺序与尺寸相同，本地另保留 B5、Letter");
    compared("页面", "页面方向", "纵向、横向两项");
  } finally { await doc.remove(); }
});

test("页边距四组预设与厘米数值，自定义尺寸校验、撤销和刷新", async ({ page, request }) => {
  const doc = await setup(page, request);
  try {
    await tab(page, "页面");
    for (const [name, vertical, horizontal, cm] of [
      ["窄", 36, 36, "1.27、左右 1.27"], ["常规", 72, 90, "2.54、左右 3.18"],
      ["适中", 72, 54, "2.54、左右 1.91"], ["宽", 72, 144, "2.54、左右 5.08"],
    ] as const) {
      const label = name + "（上下 " + cm + " 厘米）";
      const { model } = await doc.transact(() => menu(page, "页边距", label));
      expect(model.pageSetup).toMatchObject({ marginLeft: horizontal, marginRight: horizontal, marginTop: vertical, marginBottom: vertical });
    }
    await menu(page, "页边距", "自定义页边距");
    const panel = page.locator(".page-setup-panel");
    await expect(panel.locator(".page-setup-panel__preset-btn.is-active")).toHaveText("宽");
    await page.keyboard.press("Escape");
    await menu(page, "页面大小", "自定义页面大小");
    const width = panel.getByLabel("宽度（毫米）");
    const apply = panel.getByRole("button", { name: "应用尺寸" });
    const original = await doc.read();
    for (const value of ["", "100", "900"]) {
      await width.fill(value);
      await expect(apply).toBeDisabled();
      await expect(panel.getByRole("alert")).toBeVisible();
    }
    expect(await doc.read()).toEqual(original);
    await width.fill("210");
    await panel.getByLabel("高度（毫米）").fill("278.5");
    const updated = await doc.transact(() => apply.click());
    expect(updated.model.pageSetup!.height * 25.4 / 72).toBeCloseTo(278.5, 2);
    await expect(panel.getByRole("combobox", { name: "纸张规格" })).toHaveText("自定义");
    await page.keyboard.press("Escape");
    await tab(page, "开始");
    expect((await doc.transact(() => click(page, "撤销"))).model).toEqual(original.model);
    await doc.transact(() => click(page, "重做"));
    await page.reload();
    await tab(page, "页面");
    await click(page, "页面设置");
    await expect(panel.getByLabel("高度（毫米）")).toHaveValue("278.5");
    expect((await doc.read()).model).toEqual(updated.model);
    compared("页面", "页边距", "常规、窄、适中、宽和自定义入口，常规左右 3.18 厘米，宽左右 5.08 厘米");
  } finally { await doc.remove(); }
});

test("视图缩放覆盖腾讯七档和本地 50%，底栏可继续放大至 400%，不写入快照", async ({ page, request }) => {
  const doc = await setup(page, request);
  try {
    const saved = await doc.read();
    await tab(page, "视图");
    const stage = page.locator(".block-editor__stage");
    const plus = page.getByRole("button", { name: "放大页面", exact: true });
    for (const z of [50, 75, 100, 125, 150, 200, 300, 400]) {
      await menu(page, "显示比例", z + "%");
      await expect(stage).toHaveCSS("zoom", String(z / 100));
      if (z === 300) {
        await plus.click();
        await expect(stage).toHaveCSS("zoom", "3.1");
      }
    }
    await expect(plus).toBeDisabled();
    await page.getByRole("button", { name: "缩小页面", exact: true }).click();
    await expect(stage).toHaveCSS("zoom", "3.9");
    await click(page, "显示100%");
    await expect(stage).toHaveCSS("zoom", "1");
    expect(await doc.read()).toEqual(saved);
    compared("视图", "显示比例", "75%、100%、125%、150%、200%、300%、400%，本地额外提供 50%");
  } finally { await doc.remove(); }
});

test("自定义页边距在厘米和磅间切换不累积误差，整组保存并拒绝过小纸型", async ({ page, request }) => {
  const doc = await setup(page, request);
  try {
    await tab(page, "页面");
    const before = await doc.read();
    expect(before.model.pageSetup).toMatchObject({ marginTop: 72, marginBottom: 72, marginLeft: 90, marginRight: 90 });
    await menu(page, "页边距", "自定义页边距");
    const panel = page.locator(".page-setup-panel");
    const field = (key: string) => panel.getByRole("spinbutton", { name: key, exact: true });
    const apply = panel.getByRole("button", { name: "应用页边距" });
    const unit = async (name: string) => {
      await panel.getByRole("combobox", { name: "边距单位" }).click();
      await page.getByRole("option", { name, exact: true }).click();
    };
    await expect(field("右")).toHaveValue("3.18");
    for (const invalid of ["", "-1", "19"]) {
      await field("左").fill(invalid);
      await expect(apply).toBeDisabled();
      await expect(panel.getByRole("alert")).toBeVisible();
    }
    await field("左").fill("8");
    await unit("磅");
    await expect(field("左")).toHaveValue("226.77");
    await expect(field("右")).toHaveValue("90");
    await field("上").fill("65.5");
    await unit("厘米");
    await expect(field("上")).toHaveValue("2.31");
    expect(await doc.read()).toEqual(before);
    const saved = await doc.transact(() => apply.click());
    expect(saved.model.pageSetup).toMatchObject({ marginTop: 65.5, marginLeft: 226.77, marginRight: 90, marginBottom: 72 });
    await page.keyboard.press("Escape");
    await menu(page, "页面大小", /^5号信封/);
    await expect(page.getByText("两侧页边距之和须小于纸张尺寸，请先调整页边距或纸张大小", { exact: true })).toBeVisible();
    expect(await doc.read()).toEqual(saved);
    await tab(page, "开始");
    expect((await doc.transact(() => click(page, "撤销"))).model).toEqual(before.model);
  } finally { await doc.remove(); }
});

for (const [label, type, pages] of [
  ["奇数页分节符", "oddPage", 3], ["偶数页分节符", "evenPage", 2],
  ["连续分节符", "continuous", 1], ["下一页分节符", "nextPage", 2], ["分栏符", "nextColumn", 1],
] as const) {
  test(label + "从光标拆段，编辑、预览、重开和 Word 往返", async ({ page, request }) => {
    const doc = await setup(page, request);
    try {
      if (type === "nextColumn") {
        await tab(page, "页面");
        await doc.transact(() => menu(page, "分栏", "两栏排布"));
      }
      await select(doc.body, 3, 3);
      await tab(page, pages === 1 ? "插入" : "页面");
      const { model } = await doc.transact(() => menu(page, "分隔符", label));
      expect(model.pageSemantics.sections).toHaveLength(2);
      expect(model.pageSemantics.sections[1]).toMatchObject({ startBlockId: model.root[1], breakType: type });
      const text = model.root.map(id => model.blocks.find(block => block.id === id)?.content?.text);
      expect(text).toEqual([Array.from(sample).slice(0,3).join(""), Array.from(sample).slice(3).join("")]);
      await doc.transact(() => page.keyboard.press("ControlOrMeta+z"));
      expect((await doc.read()).model.pageSemantics.sections).toHaveLength(0);
      await doc.transact(() => page.keyboard.press("ControlOrMeta+Shift+z"));
      await page.reload();
      await expect(page.locator(".block-row__content")).toHaveCount(2);
      await tab(page, "视图");
      await click(page, "分页预览");
      const preview = page.getByRole("dialog", { name: "分页预览" });
      await expect(preview.getByRole("status")).toHaveText("第 1 / " + pages + " 页");
      if (type === "nextColumn") {
        await expect(preview.locator(".document-preview__paper .page-column-grid > div").nth(1)).toContainText(text[1]!);
      }
      const download = await request.get(doc.url + "/export/docx");
      expect(download.ok()).toBe(true);
      const imported = await request.post(api + "import", { multipart: { file: { name: "section.docx",
        mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", buffer: await download.body() } } });
      expect(imported.ok(), await imported.text()).toBeTruthy();
      const { id } = await imported.json();
      try {
        const { artifact } = await (await request.get(api + id + "/snapshot")).json();
        expect(artifact.payload.data.pageSemantics.sections[1]?.breakType).toBe(type);
        checkedControl("文档", "分隔符", label);
      } finally { await request.delete(api + id); }
    } finally { await doc.remove(); }
  });
}

test("页面设置同窗按节调纸张、分栏和页码，关闭不提交草稿", async ({ page, request }) => {
  const doc = await setup(page, request);
  const panel = page.locator(".page-setup-panel");
  try {
    await select(doc.body, 3, 3);
    await tab(page, "页面");
    const before = await doc.transact(() => menu(page, "分隔符", "下一页分节符"));
    await click(page, "页面设置");
    await panel.getByRole("combobox", {name:"页面设置应用范围"}).click();
    await page.getByRole("option", {name:"第 2 节", exact:true}).click();
    const narrow = await doc.transact(() => panel.getByRole("button", { name: "窄", exact: true }).click());
    expect(narrow.model.pageSetup).toEqual(before.model.pageSetup);
    expect(narrow.model.pageSemantics.sections[0].pageSetup).toBeNull();
    expect(narrow.model.pageSemantics.sections[1].pageSetup?.marginLeft).toBe(36);
    await panel.getByRole("button", { name: "布局和页码" }).click();
    await panel.getByLabel("当前节", { exact: true }).selectOption("1");
    await doc.transact(() => panel.getByLabel("本节分栏").selectOption("three"));
    await panel.getByLabel("起始页码").fill("9");
    const result = await doc.transact(() => panel.getByRole("button", { name: "应用到当前节" }).click());
    expect(result.model.pageSemantics.sections[1]).toMatchObject({
      breakType: "nextPage", columns: "three", pageNumbering: { startAt: 9 }, pageSetup: { marginLeft: 36 },
    });
    await panel.getByLabel("起始页码").fill("15");
    await page.keyboard.press("Escape");
    await expect(panel).toHaveCount(0);
    await page.reload();
    await expect(page.locator(".block-editor__page").nth(1)).toHaveAttribute("data-column-layout", "three");
    expect((await doc.read()).model.pageSemantics.sections[1].pageNumbering?.startAt).toBe(9);
    const all = await doc.transact(async () => {
      await tab(page, "页面");
      await menu(page, "页边距", "宽（上下 2.54、左右 5.08 厘米）");
    });
    expect(all.model.pageSetup?.marginLeft).toBe(144);
    expect(all.model.pageSemantics.sections[1].pageSetup?.marginLeft).toBe(144);
  } finally { await doc.remove(); }
});

test("批量设置按节调纸张、页眉与分栏，可取消、关闭或一次保存并撤销", async ({ page, request }) => {
  test.setTimeout(90000);
  const doc = await setup(page, request);
  const panel = page.locator(".page-setup-panel");
  const action = (name: string) => panel.getByRole("button", {name, exact:true}).click();
  try {
    await select(doc.body,3,3);
    await tab(page,"页面");
    const original = await doc.transact(() => menu(page,"分隔符","下一页分节符"));
    await click(page,"页面设置");
    await action("批量设置");
    await action("窄");
    await action("布局和页码");
    await panel.getByLabel("起始页码").fill("17");
    await action("取消全部设置");
    await expect(panel.getByLabel("起始页码")).not.toHaveValue("17");
    await action("批量设置");
    await panel.getByLabel("起始页码").fill("18");
    await page.keyboard.press("Escape");
    await expect(panel).toHaveCount(0);
    expect(await doc.read()).toEqual(original);
    await click(page,"页面设置");
    await action("批量设置");
    await panel.getByRole("combobox",{name:"页面设置应用范围"}).click();
    await page.getByRole("option",{name:"第 2 节",exact:true}).click();
    await action("窄");
    await action("布局和页码");
    await panel.getByLabel("当前节",{exact:true}).selectOption("1");
    await panel.getByLabel("本节分栏").selectOption("three");
    await panel.getByLabel("页眉内容",{exact:true}).fill("月度计划");
    await panel.getByLabel("起始页码").fill("9");
    await action("将本节页眉页脚复制到各节");
    await panel.getByLabel("当前节",{exact:true}).selectOption("0");
    await expect(panel.getByLabel("页眉内容",{exact:true})).toHaveValue("月度计划");
    await expect(panel.getByLabel("起始页码")).not.toHaveValue("9");
    await action("纸张和页边距");
    expect(await doc.read()).toEqual(original);
    const saved = await doc.transact(() => action("确认全部设置"));
    const [first, second] = saved.model.pageSemantics.sections;
    expect(first.pageSetup).toEqual(original.model.pageSemantics.sections[0].pageSetup);
    expect(first.pageNumbering).toEqual(original.model.pageSemantics.sections[0].pageNumbering);
    expect(second).toMatchObject({columns:"three", pageNumbering:{startAt:9},pageSetup:{marginLeft:36}});
    expect(first.header).toEqual(second.header);
    expect(JSON.stringify(first.header)).toContain("月度计划");
    await page.keyboard.press("Escape");
    await tab(page,"开始");
    const undone = await doc.transact(() => doc.button("撤销").click());
    expect(undone.model.pageSemantics).toEqual(original.model.pageSemantics);
    checkedControl("文档","页面设置 · 批量入口","批量设置");
    for (const action of ["确认全部设置","取消全部设置"])
      checkedControl("文档","页面设置 · 批量操作",action);
  } finally {await doc.remove();}
});

test("自定义分栏验证比例与间距，全文与本节可分别撤销，预览和 DOCX 保留分隔线", async ({page,request}) => {
  test.setTimeout(90000);
  const doc = await setup(page,request);
  const dialog = page.getByRole("dialog",{name:"自定义分栏"});
  const apply = () => dialog.getByRole("button",{name:"应用分栏"}).click();
  const columns = {custom:{widths:[25,30,45],gapTwips:240,separator:true}};
  const layout = page.locator(".block-editor__page[data-column-layout=custom]");
  try {
    const original = await doc.read();
    await tab(page,"页面");
    await menu(page,"分栏","自定义分栏");
    await dialog.getByLabel("栏数").selectOption("3");
    await dialog.getByLabel("第一栏宽度").fill("80");
    await expect(dialog.getByRole("button",{name:"应用分栏"})).toBeDisabled();
    await dialog.getByLabel("第一栏宽度").fill("25");
    await dialog.getByLabel("第二栏宽度").fill("30");
    await dialog.getByLabel("栏间距").fill("73");
    await expect(dialog.getByRole("alert")).toBeVisible();
    await dialog.getByLabel("栏间距").fill("12");
    const after = await doc.transact(apply);
    expect(after.model.pageSemantics.appearance?.columns).toEqual(columns);
    await expect(layout).toHaveCount(1);
    await tab(page,"开始");
    expect((await doc.transact(()=>doc.button("撤销").click())).model).toEqual(original.model);
    await doc.transact(()=>doc.button("重做").click());
    await page.reload();
    await expect(layout).toBeVisible();
    await tab(page,"视图");
    await click(page,"分页预览");
    const preview = page.getByRole("dialog",{name:"分页预览"});
    const grid = preview.locator(".document-preview__paper .page-column-grid").first();
    await expect(grid).toHaveAttribute("data-column-layout","custom");
    // The paginator mounts a measuring grid before revealing the finished paper.
    await expect.poll(() => grid.evaluate(el => {
      const widths = [...el.children].map(child=>child.getBoundingClientRect().width);
      if (widths.length !== 3 || widths.some(width => width <= 0)) return null;
      return {gap:getComputedStyle(el).columnGap,ratio:widths[0]/widths[2],
        border:getComputedStyle(el.children[1],"::before").borderLeftWidth};
    })).toEqual({
      ratio: expect.closeTo(25/45,2),
      border: "1px",
      gap: expect.stringContaining("16px"),
    });
    await preview.getByRole("button",{name:"关闭",exact:true}).click();
    const download = await request.get(doc.url+"/export/docx");
    expect(download.ok()).toBe(true);
    const buffer = await download.body();
    await test.info().attach("columns.docx",{body:buffer,contentType:"application/octet-stream"});
    const imported = await request.post(api+"import",{multipart:{file:{name:"columns.docx",
      mimeType:"application/vnd.openxmlformats-officedocument.wordprocessingml.document",buffer}}});
    expect(imported.ok(),await imported.text()).toBeTruthy();
    const {id} = await imported.json();
    try {
      const {artifact} = await (await request.get(api+id+"/snapshot")).json();
      expect(artifact.payload.data.pageSemantics.appearance.columns).toEqual(columns);
    } finally { await request.delete(api+id); }
    await tab(page,"页面");
    await menu(page,"分栏","本节分栏设置");
    await page.getByLabel("本节分栏",{exact:true}).selectOption("configure");
    await dialog.getByLabel("栏数").selectOption("2");
    await dialog.getByLabel("显示栏间线").uncheck();
    const section = await doc.transact(apply);
    expect(section.model.pageSemantics.sections[0]?.columns).toEqual({custom:{widths:[50,50,0],gapTwips:240,separator:false}});
    expect(section.model.pageSemantics.appearance?.columns).toEqual(columns);
    await page.keyboard.press("Escape");
    await tab(page,"开始");
    expect((await doc.transact(()=>doc.button("撤销").click())).model).toEqual(after.model);
    checkedControl("文档","页面 · 分栏","自定义分栏");
    checkedControl("文档","页面 · 分栏","本节分栏设置");
    checkedControl("文档","页眉页脚设置","本节分栏");
  } finally { await doc.remove(); }
});
