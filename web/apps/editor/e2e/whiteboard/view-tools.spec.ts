import diagramShapes from "../../../../../shared/diagram-shapes.json" with { type: "json" };
import { checkHeaderThemes } from "../support/themeChecks.js";
import { expect, type Page } from "@playwright/test";
import { readFile } from "node:fs/promises";
import { base, board, button, canvas, file, item } from "./fixture.js";
import { checkedControl } from "../support/toolbarChecks.js";
import { deleteFixture } from "../support/fixtures.js";

const mark = (area: string, ...names: string[]) => names.forEach(name => checkedControl("白板", area, name));
const scene = (page: Page) => page.locator(".wb-scene");
const camera = (page: Page) => scene(page).evaluate(el => {
  const m = new DOMMatrix(getComputedStyle(el).transform);
  return [m.a, m.e, m.f];
});
async function drag(page: Page, x: number, y: number, dx: number, dy: number) {
  const box = (await canvas(page).boundingBox())!;
  await page.mouse.move(box.x + x, box.y + y);
  await page.mouse.down();
  await page.mouse.move(box.x + x + dx, box.y + y + dy, { steps: 8 });
  await page.mouse.up();
}

board("七种网格、十种底色与滚轮模式在本机按白板保存，视图操作不写入快照", async ({ page, board: { read } }, info) => {
  const area = canvas(page);
  await button(page, "文件菜单").click();
  const patterns = new Set<string>();
  for (const [name, kind] of [["点阵", "dots"], ["网格", "grid"], ["等距网格", "isometric"], ["十字标记", "cross"],
    ["虚线网格", "dashed"], ["横线纸", "lined"], ["无网格", "none"]]) {
    const option = button(page, name);
    await option.click();
    await expect(option).toHaveAttribute("aria-pressed", "true");
    await expect(area).toHaveClass(new RegExp("wb-canvas--grid-" + kind));
    const pattern = await area.evaluate(el => getComputedStyle(el).backgroundImage);
    expect(pattern === "none").toBe(kind === "none");
    patterns.add(pattern);
    if (["isometric", "cross", "dashed"].includes(kind)) {
      await page.screenshot({ path: info.outputPath(kind + ".png"), clip: { x: 200, y: 250, width: 250, height: 140 } });
    }
    mark("文件菜单", name);
  }
  expect(patterns.size).toBe(7);
  await button(page, "十字标记").click();
  for (const [name, hex] of [["白色","f8f9fc"],["纯白","ffffff"],["浅灰色","f0f2f6"],["浅蓝色","eef5ff"],
    ["暖黄色","fdfaf0"],["薄荷绿","effaf3"],["浅粉色","fdf2f6"],["淡紫色","f5f2ff"],["深灰色","1e222b"],["深蓝色","131b2e"]]) {
    const label = "画布颜色 " + name;
    await button(page, label).click();
    await expect(button(page, label)).toHaveAttribute("aria-pressed", "true");
    await expect(area).toHaveCSS("background-color", "rgb(" + hex.match(/../g)!.map(s => parseInt(s,16)).join(", ") + ")");
    mark("文件菜单", label);
  }
  await button(page, "跟随应用配色").click();
  await expect(button(page, "跟随应用配色")).toHaveAttribute("aria-pressed", "true");
  await expect(area).toHaveCSS("background-color", "rgb(246, 246, 247)");
  mark("文件菜单", "跟随应用配色");
  await button(page, "画布颜色 深蓝色").click();
  const change = "鼠标滚轮：滚动画布（点击切缩放）";
  await item(page, change).click();
  await page.reload();
  await expect(area).toHaveClass(/grid-cross/);
  await expect(area).toHaveCSS("background-color", "rgb(19, 27, 46)");
  const wheel = (deltaY: number, ctrlKey = false) => area.evaluate((el, args) => {
    const rect = el.getBoundingClientRect();
    return el.dispatchEvent(new WheelEvent("wheel", {
      bubbles: true, cancelable: true, clientX: rect.left + 200, clientY: rect.top + 300, ...args,
    }));
  }, { deltaY, ctrlKey });
  expect(await wheel(-120)).toBe(false);
  await expect.poll(() => camera(page)).toEqual([1.105,-21,-31.5]);
  await wheel(120);
  await expect.poll(() => camera(page)).toEqual([1,0,0]);
  await file(page, "鼠标滚轮：缩放画布（点击切滚动）");
  await wheel(50);
  await expect.poll(() => camera(page)).toEqual([1,0,-50]);
  await wheel(-120, true);
  await expect.poll(() => camera(page)).toEqual([1.105,-21,-86.75]);
  expect(await read()).toEqual({ revision: 1, elements: [] });
  mark("文件菜单", change);
});

board("抓手和平移后切回指针，八档缩放、适应、重置和缩略导航命中世界坐标", async ({ page, board: { read } }) => {
  await page.keyboard.press("r");
  await drag(page, 330, 210, 550, 120);
  await expect.poll(async () => (await read()).revision).toBe(2);
  await button(page, "抓手拖动 (H)").click();
  await drag(page, 700, 420, 54, 36);
  await expect.poll(() => camera(page)).toEqual([1,54,36]);
  await button(page, "指针选择 (V)").click();
  await drag(page, 520, 300, 60, 20);
  await expect.poll(async () => (await read()).elements[0].transform).toMatchObject({ x:390, y:230 });
  mark("主工具栏", "指针选择 (V)", "抓手拖动 (H)");
  const saved = await read();
  const zoom = button(page, "画布缩放比例");
  for (const [name, pct] of [["放大画布",115],["缩小画布",100]] as const) {
    await button(page, name).click();
    await expect(zoom).toHaveText(pct + "%");
    expect((await camera(page))[0]).toBe(pct/100);
    mark("视图与历史", name);
  }
  for (const pct of [25,50,75,100,125,150,200,300]) {
    await zoom.click();
    await item(page, pct+"%").click();
    await expect(zoom).toHaveText(pct+"%");
    expect((await camera(page))[0]).toBe(pct/100);
    mark("缩放比例", pct+"%");
  }
  await zoom.click();
  await item(page, "适应全部内容").click();
  const fit = await camera(page);
  const box = (await canvas(page).boundingBox())!;
  expect(fit[1] + 665 * fit[0]).toBeCloseTo(box.width/2, 1);
  expect(fit[2] + 290 * fit[0]).toBeCloseTo(box.height/2, 1);
  await zoom.click();
  await item(page, "重置 100%").click();
  await expect.poll(() => camera(page)).toEqual([1,0,0]);
  await button(page, "适应屏幕").click();
  await expect.poll(() => camera(page)).toEqual(fit);
  mark("缩放比例", "适应全部内容", "重置 100%");
  mark("视图与历史","画布缩放比例","适应屏幕");
  await button(page,"视图导航").click();
  const mini = page.locator(".wb-minimap__svg");
  const point = await mini.evaluate(async (svg: SVGSVGElement) => {
    // The popover scales and translates while opening. Measure the same
    // screen transform that will be inverted by the click handler.
    const overlay = svg.closest(".oo-overlay")!;
    await Promise.allSettled(overlay.getAnimations().map(animation => animation.finished));
    const screen = svg.getScreenCTM()!;
    const p = new DOMPoint(580,245).matrixTransform(screen);
    return { x: p.x, y: p.y, tolerance: 1.1 / screen.a };
  });
  await page.mouse.click(point.x, point.y);
  await expect.poll(async () => {
    const [scale,x,y] = await camera(page);
    return Math.max(Math.abs((box.width/2-x)/scale-580), Math.abs((box.height/2-y)/scale-245));
  }).toBeLessThan(point.tolerance);
  expect(await read()).toEqual(saved);
  mark("视图与历史","视图导航");
});

board("图形库按五十二个入口添加不同图形并重开", async ({ page, board: { read } }) => {
  board.setTimeout(90_000);
  const area = canvas(page);
  const presets = [
    ["圆角矩形","roundedRect"],["圆形 / 椭圆","ellipse"],["菱形（判断）","diamond"],["三角形","triangle"],
    ["平行四边形","parallelogram"],["六边形","hexagon"],["五角星","star"],["对话标注","callout"],
    ["数据库","cylinder"],["云朵","cloud"],["粗箭头","arrowRight"],["矩形","rectangle"],
    ...diagramShapes.map(([kind,label])=>[label,kind]),
  ];
  for (const [i,[label, shape]] of presets.entries()) {
    await button(page, "图形 (S)").click();
    await page.locator(".wb-popover-panel--shapes").getByRole("button",{name:label,exact:true}).click();
    await expect(area).toHaveClass(/wb-cursor--shape/);
    await area.click({ position: { x: 680 + (i % 6) * 60, y: 220 + Math.floor(i / 6) * 35 } });
    const field = page.getByRole("textbox",{name:"图形文字"});
    await expect(field).toBeFocused();
    await field.blur();
    await expect.poll(async () => (await read()).elements[i]).toMatchObject({typeId:"whiteboard.shape",attrs:{shape}});
    mark("图形库",label);
  }
  await page.reload();
  await expect(page.locator(".wb-node--shape")).toHaveCount(presets.length);
  const saved = await read();
  expect(saved.elements.map(el => el.attrs.shape)).toEqual(presets.map(pair => pair[1]));
  expect(saved.revision).toBe(53);
  mark("主工具栏","图形 (S)");
});

board("三种连线箭头分别保存路径并显示", async ({ page, board: { read } }) => {
  const routes = [["曲线箭头","curved"],["折线箭头","elbow"],["直线箭头","straight"]];
  for (const [i,[name,routing]] of routes.entries()) {
    await button(page,"连线 (L)").click();
    await item(page,name).click();
    await drag(page, 310, 200 + i*140, 440, 76);
    await expect.poll(async () => (await read()).elements[i]).toMatchObject({typeId:"whiteboard.connector",attrs:{routing}});
    const d = await page.locator(".wb-connector-group").nth(i).locator("path").nth(1).getAttribute("d");
    if (i === 0) expect(d).toContain("C");
    else expect(d!.match(/L/g)).toHaveLength(i === 1 ? 3 : 1);
    mark("连线类型",name);
  }
  await page.reload();
  await expect(page.locator(".wb-connector-group")).toHaveCount(3);
  mark("主工具栏","连线 (L)");
});

board("九种笔色、线宽和荧光透明度逐笔保存", async ({ page, board: { read } }) => {
  const colors = ["#1d2129","#2458d3","#f53f3f","#00b42a","#ff7d00","#722ed1","#0fc6c2","#f59f00","#e64980"];
  for (const [i, color] of colors.entries()) {
    const highlighter = i % 2 === 1;
    const name = highlighter ? "荧光笔" : "马克笔";
    await button(page, "马克笔 (P)").click();
    await button(page, name).click();
    const width = page.getByRole("slider");
    if (i === 0) await expect(width).toHaveValue("3");
    await width.press("ArrowRight");
    await expect(width).toHaveValue(String(4+i));
    await button(page,"画笔颜色 " + color).click();
    await drag(page,280,130+i*55,390,16);
    await expect.poll(async () => (await read()).elements[i]?.attrs).toMatchObject({
      stroke:color, tool:highlighter ? "highlighter" : "pen", strokeWidth: highlighter ? Math.max(14, (4+i)*3) : 4+i,
      opacity:highlighter ? 0.38 : 1,
    });
    mark("画笔设置","画笔颜色 " + color);
  }
  await page.reload();
  await expect(canvas(page)).toBeVisible();
  expect((await read()).elements.map(el => el.attrs.stroke)).toEqual(colors);
  mark("画笔设置","粗细 3px","马克笔","荧光笔");
  mark("主工具栏","马克笔 (P)");
});

board("新建、收藏、改名、冲突、取消、深浅主题和返回文件列表", async ({ page, request, board: { id, read } }) => {
  const input = page.getByLabel("白板标题");
  const meta = async () => (await request.get(base + "/" + id)).json();
  const original = await input.inputValue();
  const writes: string[] = [];
  page.on("request", r => { if (r.url().endsWith(id) && r.method()==="PATCH") writes.push(r.postData()!); });
  await input.fill("放弃的草稿");
  await input.press("Escape");
  await expect(input).toHaveValue(original);
  await input.focus();
  await input.blur();
  await button(page,"收藏").click();
  await expect(button(page,"取消收藏")).toHaveAttribute("aria-pressed","true");
  expect(writes).toHaveLength(1);
  await input.fill("  设计会议 " + id + "  ");
  await input.press("Enter");
  await expect.poll(meta).toMatchObject({title:"设计会议 " + id, starred:true});
  await page.reload();
  await expect(input).toHaveValue("设计会议 " + id);
  await button(page,"取消收藏").click();
  await expect.poll(meta).toMatchObject({starred:false});
  await input.fill("冲突草稿");
  expect((await request.patch(base + "/" + id, {data:{ title:original }})).ok()).toBeTruthy();
  await input.press("Enter");
  await expect(page.getByText(/重命名失败/)).toBeVisible();
  expect((await meta()).title).toBe(original);
  await expect(input).toHaveValue(original);
  await input.fill("重试标题");
  await input.press("Enter");
  await expect.poll(meta).toMatchObject({ title: "重试标题" });
  await input.fill(original);
  await input.press("Enter");
  await expect.poll(meta).toMatchObject({ title: original });
  await page.reload();
  await expect(input).toHaveValue(original);
  mark("顶栏", "收藏","白板标题");
  await checkHeaderThemes(page, "白板", canvas(page));
  expect((await read()).revision).toBe(1);
  await button(page,"所有文件").click();
  await expect(page).not.toHaveURL(new RegExp(id));
  await expect(page.getByText(original, { exact:true }).first()).toBeVisible();
  mark("顶栏","所有文件");
});

board("顶栏和文件菜单创建独立空白白板", async ({ page, request, board: { id, read } }) => {
  await page.keyboard.press("r");
  await drag(page,320,260,200,110);
  await expect.poll(async () => (await read()).revision).toBe(2);
  const before = await read();
  for (const [area,label] of [["顶栏","新建白板"],["文件菜单","新建空白白板"]]) {
    const response = page.waitForResponse(r => r.url().endsWith("/api/artifacts") && r.request().method()==="POST");
    if (area === "顶栏") await button(page,label).click(); else await file(page,label);
    const created = await (await response).json();
    expect(created.id).toBeTruthy();
    expect(created.id).not.toBe(id);
    try {
      await expect(page).toHaveURL(new RegExp(created.id));
      await expect(button(page,"一键插入流程图")).toBeVisible();
      const { artifact } = await (await request.get(base + "/" + created.id + "/snapshot")).json();
      expect(artifact.payload).toMatchObject({ kind:"whiteboard", data:{ elements:[] } });
      expect(await read()).toEqual(before);
      mark(area,label);
      await page.goto("/?doc=" + id);
      await expect(page.locator(".wb-node--shape")).toBeVisible();
    } finally { await deleteFixture(request, {artifactId:created.id,revision:1}); }
  }
});

board("模板、信息、快捷键和 Mermaid 错误纠正、查找与整图撤销", async ({ page, board: { read } }) => {
  for (const [label,name,content] of [
    ["文档信息","白板文档信息","E2E 白板对象"],["快捷键指南 (⌘/)","白板快捷键指南","橡皮擦"],
    ["免费模板与内容块 (M)","内容块与免费模板库","Mermaid 导入"],["内容块与模板 (M)","内容块与免费模板库","Mermaid 导入"],
  ]) {
    const dock = label === "内容块与模板 (M)";
    if (dock) await button(page,label).click(); else await file(page,label);
    const dialog = page.getByRole("dialog",{name});
    await expect(dialog).toContainText(content);
    await dialog.getByRole("button",{name:/^关闭.+/}).click();
    await expect(dialog).toBeHidden();
    mark(dock ? "主工具栏" : "文件菜单",label);
  }
  await file(page,"导入 Mermaid 图表…");
  const dialog = page.getByRole("dialog",{name:"内容块与免费模板库"});
  const source = dialog.getByLabel("Mermaid 代码");
  const draft = "flowchart RL\nA[开始] --> B{审核}\nB -->|通过| C((上线)";
  await source.fill(draft);
  await button(page,"生成白板图形").click();
  await expect(dialog.getByRole("alert")).toContainText("第 3 行");
  await expect(source).toHaveValue(draft);
  expect(await read()).toEqual({revision:1,elements:[]});
  await source.fill("flowchart RL; A[开始] --> B{审核} -->|通过| C((上线))");
  await button(page,"生成白板图形").click();
  await expect(dialog).toBeHidden();
  await expect.poll(async () => (await read()).revision).toBe(2);
  const { elements } = await read();
  expect(elements).toHaveLength(5);
  expect(elements[0].transform.x).toBeGreaterThan(elements[1].transform.x);
  expect(elements[4].attrs).toMatchObject({ fromElementId:elements[1].id,toElementId:elements[2].id,label:"通过" });
  await file(page,"查找画布内容 (⌘F)");
  const search = page.getByLabel("查找画布文字");
  await search.fill("审核");
  await expect(page.locator(".wb-find-wrap output")).toHaveText("1/1");
  await search.press("Enter");
  await expect(page.locator(".wb-node--shape.is-selected")).toContainText("审核");
  await search.press("Escape");
  await button(page, "撤销").click();
  await expect.poll(read).toEqual({revision:3,elements:[]});
  mark("文件菜单","导入 Mermaid 图表…","查找画布内容 (⌘F)");
});

board("四种实际下载、浏览器打印和当前版本命名、下载、复制", async ({ page, request, board: { id, read } }) => {
  await button(page,"文本 (T)").click();
  await canvas(page).click({position:{x:500,y:310}});
  const field = page.getByRole("textbox",{name:"白板文字"});
  await field.fill("画布样本");
  await field.blur();
  await expect.poll(async () => (await read()).elements[0]?.attrs.text).toBe("画布样本");
  const saved = await read();
  for (const [name,format] of [["高清图片","png"],["矢量图","svg"],["网页讲义","html"],["白板数据","json"]]) {
    const label = "导出" + name + " (." + format + ")";
    const [result] = await Promise.all([page.waitForEvent("download"),file(page,label)]);
    expect(result.suggestedFilename()).toBe("E2E 白板对象." + (format === "json" ? "whiteboard.json" : format));
    const bytes = await readFile(await result.path());
    if (format === "png") {
      expect(bytes.subarray(1,4).toString()).toBe("PNG");
      expect(bytes.readUInt32BE(16)).toBeGreaterThan(100);
    } else if (format === "json") expect(JSON.parse(bytes.toString()).elements).toEqual(saved.elements);
    else {
      expect(bytes.toString()).toContain("画布样本");
      expect(bytes.toString()).toContain("<"+format);
    }
    mark("文件菜单",label);
  }
  await page.evaluate(() => { window.print = () => {document.body.dataset.print = "requested";}; });
  await file(page,"打印 / 另存 PDF");
  await expect(page.locator("body")).toHaveAttribute("data-print","requested");
  mark("文件菜单","打印 / 另存 PDF");
  await file(page,"历史版本");
  const panel = page.getByRole("dialog",{name:"历史版本"});
  await panel.getByRole("button",{name:/（当前）/}).click();
  await button(page,"命名版本").click();
  await panel.getByLabel("版本名称").fill("校对样本");
  await button(page,"保存名称").click();
  await expect(panel.locator("small")).toHaveText("校对样本");
  const [version] = await Promise.all([page.waitForEvent("download"),button(page,"下载此版").click()]);
  expect(JSON.parse(await readFile(await version.path(),"utf8")).elements).toEqual(saved.elements);
  mark("历史版本 · 当前版","命名版本","下载此版");
  const copying = page.waitForResponse(r => r.url().endsWith("/revisions/" + saved.revision + "/copy"));
  await panel.getByRole("button",{name:"生成副本"}).click();
  const copy = await (await copying).json();
  expect(copy.id).toBeTruthy();
  expect(copy.id).not.toBe(id);
  try {
    await expect(page).toHaveURL(new RegExp(copy.id));
    const {artifact} = await (await request.get(base + "/" + copy.id + "/snapshot")).json();
    expect(artifact.payload.data.elements).toEqual(saved.elements);
    expect(await read()).toEqual(saved);
    mark("历史版本 · 当前版","生成副本");
  } finally { await deleteFixture(request,{artifactId:copy.id,revision:1}); }
});
