import { actorHeaders, fixtureMember, hasTestIdentities } from "../support/officeIdentity.js";
import { expect, test } from "@playwright/test";
import { readFile, writeFile } from "node:fs/promises";
import { createDocumentFixture, deleteFixture } from "../support/fixtures.js";
import { insertFixture } from "../support/insertFixture.js";
import { mediaPng } from "../support/mediaFixture.js";
import { checkedControl } from "../support/toolbarChecks.js";

const check = (name: string, area = "插入") => checkedControl("幻灯片", area, name);

test("链接、在线文档与附件在编辑和放映时可访问，不推进播放或授予文件权限", async ({ request, context, page }, info) => {
  const { id, insert, snapshot, remove, button, commit } = await insertFixture(request, page, "presentation");
  const title = "限本人查看-" + crypto.randomUUID();
  const target = await createDocumentFixture(request, title);
  const api = "http://127.0.0.1:8788/api/artifacts/";
  const dialog = page.getByRole("dialog");
  const save = () => dialog.getByRole("button", { name: "插入", exact: true }).click();
  const href = "https://example.test/demo?a=1#b";
  const contents = Buffer.from("演示附件\n第 2 行");
  const verifyDownload = async () => {
    const downloaded = page.waitForEvent("download");
    await page.getByRole("link", { name: "下载 资料.txt" }).click();
    const file = await downloaded;
    expect(file.suggestedFilename()).toBe("资料.txt");
    expect(await readFile(await file.path())).toEqual(contents);
  };
  await context.route("https://example.test/**", route => route.fulfill({ contentType: "text/html", body: "<title>演示页面</title>" }));
  try {
    const empty = await commit(() => insert("空白页面"));
    expect(empty.slides).toHaveLength(1);
    expect(empty.slides[0]?.nodes).toEqual([]);
    check("空白页面");
    const before = await snapshot();
    await insert("链接");
    await dialog.getByLabel("链接地址").fill("file:///tmp/example");
    await expect(dialog.getByRole("button", { name: "插入", exact: true })).toBeDisabled();
    await dialog.getByText("取消").click();
    expect(await snapshot()).toEqual(before);
    await insert("链接");
    await dialog.getByLabel("链接地址").fill(href);
    await dialog.getByLabel("显示文字").fill("资料网站");
    await dialog.getByLabel("屏幕提示").fill("打开产品介绍");
    const first = await commit(save);
    expect(first.slides[0]?.nodes[0]).toMatchObject({ name: "资料网站", kind: { type: "embed", data: { source: href, tooltip: "打开产品介绍" } } });
    const web = page.getByRole("link", { name: "打开 资料网站" });
    await expect(web).toHaveAttribute("href", href);
    await expect(web).toHaveAttribute("title", "打开产品介绍");
    check("屏幕提示", "网页链接");
    check("链接");
    for (const name of ["链接地址", "显示文字", "取消", "插入"]) check(name, "网页链接");
    await insert("在线文档");
    await dialog.getByLabel("搜索在线文档").fill(title);
    await dialog.getByRole("radio", { name: title }).check();
    const withDoc = await commit(save);
    expect(JSON.stringify(withDoc)).not.toContain(title);
    const doc = page.getByRole("link", { name: "打开 在线文档" });
    await expect(doc).toHaveAttribute("href", "?doc=" + target.artifactId + "&shared=1");
    check("在线文档");
    for (const name of ["搜索在线文档", "插入"]) check(name, "插入在线文档");
    const withFile = await commit(async () => {
      const chooser = page.waitForEvent("filechooser");
      await insert("本地文件");
      await (await chooser).setFiles({ name: "资料.txt", mimeType: "text/plain", buffer: contents });
    });
    expect(withFile.assets).toHaveLength(1);
    expect(withFile.slides[0]?.nodes[2]).toMatchObject({ name: "资料.txt", kind: { type: "embed", data: { source: "agentbuff-asset:" + withFile.assets[0]!.assetId } } });
    await verifyDownload();
    check("本地文件");
    for (const format of ["html", "md", "pptx"]) {
      const exported = await request.get(api + id + "/export/" + format);
      expect(exported.ok()).toBeTruthy();
      if (format === "pptx") {
        expect(exported.headers()["x-pptx-losses"]).toBeTruthy();
      } else {
        const data = await exported.text();
        expect(data).toContain(href);
        expect(data).toContain("资料.txt");
        expect(data).not.toContain(target.artifactId);
        expect(data).not.toContain(withFile.assets[0]!.assetId);
      }
      await writeFile(info.outputPath("links." + format), await exported.body());
    }
    await expect(page.locator(".presentation-studio__thumbnail-svg").getByText("资料网站")).toBeVisible();
    await page.getByRole("tab", { name: "开始" }).click();
    expect(await commit(() => button("撤销").click())).toEqual(withDoc);
    expect(await commit(() => button("重做").click())).toEqual(withFile);
    await commit(() => insert("空白页面"));
    await page.reload();
    await page.getByRole("tab", { name: "放映", exact: true }).click();
    await button("从头播放").click();
    const slide = page.getByRole("group", { name: "当前幻灯片，点击播放下一步" });
    await expect(slide.getByRole("link")).toHaveCount(3);
    await slide.screenshot({ path: info.outputPath("links.png") });
    await verifyDownload();
    for (const link of [web, doc]) {
      const popup = page.waitForEvent("popup");
      await link.focus();
      await link.press("Enter");
      const opened = await popup;
      if (link === doc) await expect(opened).toHaveURL(new RegExp(target.artifactId));
      else await expect(opened).toHaveURL(href);
      await opened.close();
      await expect(slide.getByRole("link")).toHaveCount(3);
    }
    if (hasTestIdentities) {
      const viewer = await fixtureMember("ppt-" + crypto.randomUUID());
      const headers = actorHeaders(viewer);
      expect((await request.put(api + id + "/collaborators/" + viewer, { data: { role: "viewer" } })).ok()).toBeTruthy();
      const asset = api + id + "/assets/" + withFile.assets[0]!.assetId;
      expect(await (await request.get(asset, { headers })).body()).toEqual(contents);
      expect([403, 404]).toContain((await request.get(api + target.artifactId + "/snapshot", { headers })).status());
      await request.delete(api + id + "/collaborators/" + viewer);
      expect([403, 404]).toContain((await request.get(asset, { headers })).status());
    }
  } finally { await remove(); await deleteFixture(request, target); }
});


test("文本框、图片、行列选择和页码生成可编辑对象，重开后一致", async ({ request, page }) => {
  const { remove, snapshot, commit, insert, button } = await insertFixture(request, page, "presentation");
  const stage = page.locator(".presentation-studio__stage");
  try {
    await commit(() => insert("空白页面"));
    const withText = await commit(() => insert("文本框"));
    const text = withText.slides[0]!.nodes[0]!;
    expect(text.kind).toMatchObject({ type: "text", data: { frame: { body: { text: "双击输入文本" } } } });
    await expect(stage.getByText("双击输入文本")).toBeVisible();
    check("文本框");
    const withImage = await commit(async () => {
      const chooser = page.waitForEvent("filechooser");
      await insert("图片");
      await (await chooser).setFiles({ name: "slide.png", mimeType: "image/png", buffer: mediaPng });
    });
    expect(withImage.slides[0]!.nodes[1]).toMatchObject({ kind: { type: "image", data: { assetId: withImage.assets[0]!.assetId } } });
    await expect.poll(() => stage.locator("img").evaluate((img: HTMLImageElement) => img.naturalWidth)).toBe(120);
    check("图片");
    for (const [rows, columns] of [[1, 1], [6, 6], [2, 4]] as const) {
      const label = rows + " 行 " + columns + " 列";
      const withTable = await commit(async () => {
        await insert("表格");
        await button(label).hover();
        await expect(page.locator(".pptr__table-picker-title")).toHaveText("插入 " + rows + " × " + columns + " 表格");
        await button(label).click();
      });
      const table = withTable.slides[0]!.nodes.at(-1)!.kind;
      expect(table).toMatchObject({ type: "table", data: { rows, columns } });
      await expect(stage.getByRole("grid").getByRole("gridcell")).toHaveCount(rows * columns);
      if (rows !== 2) {
        await page.getByRole("tab", { name: "开始" }).click();
        expect(await commit(() => button("撤销").click())).toEqual(withImage);
      }
      check(label, "插入 · 表格");
    }
    check("表格");
    await insert("页脚页码");
    const deck = await commit(() => page.getByRole("button", { name: "应用到当前页", exact: true }).click());
    expect(deck.slides[0]!.nodes.at(-1)).toMatchObject({ name: "页脚", kind: { type: "text", data: { frame: { body: { text: expect.stringContaining("第 1 页") } } } } });
    await page.reload();
    await expect(stage.getByText(/第 1 页/)).toBeVisible();
    await expect(stage.getByRole("gridcell")).toHaveCount(8);
    await expect(stage.locator("img")).toBeVisible();
    await expect(stage.getByText("双击输入文本")).toBeVisible();
    expect((await snapshot()).model).toEqual(deck);
    check("页脚页码");
  } finally { await remove(); }
});

test("形状列表、两种连接线入口和四种图表分别创建对应对象", async ({ request, page }) => {
  const { id, remove, snapshot, commit, insert, item } = await insertFixture(request, page, "presentation");
  try {
    await commit(() => insert("空白页面"));
    const stage = page.locator(".presentation-studio__stage");
    for (const [label, geometry] of [["矩形", "rectangle"], ["圆形 / 椭圆", "ellipse"], ["直线", "line"], ["箭头", "arrow"], ["连接线", null]] as const) {
      const deck = await commit(async () => { await insert("形状"); await item(label).click(); });
      const node = deck.slides[0]!.nodes.at(-1)!;
      if (geometry) {
        expect(node.kind).toMatchObject({ type: "shape", data: { geometry } });
        await expect(stage.locator('[data-node-id="' + node.id + '"]')).toBeVisible();
      } else expect(node.kind.type).toBe("connector");
      check(label, "插入 · 形状");
    }
    check("形状");
    const lines = await commit(() => insert("连接线"));
    expect(lines.slides[0]!.nodes.filter(n => n.kind.type === "connector")).toHaveLength(2);
    await expect(stage.getByRole("button", { name: /^连接线(，已选择)?$/ })).toHaveCount(2);
    check("连接线");
    for (const [label, chartType] of [["柱状图", "column"], ["条形图", "bar"], ["折线图", "line"], ["饼图", "pie"]] as const) {
      const deck = await commit(async () => { await insert("图表"); await item(label).click(); });
      const node = deck.slides[0]!.nodes.at(-1)!;
      expect(node.kind).toMatchObject({ type: "chart", data: { spec: { chartType } } });
      if (node.kind.type === "chart") expect(node.kind.data.spec.series[0]?.values[0]).toBe(chartType === "pie" ? 35 : 42);
      await expect(stage.locator('[data-node-id="' + node.id + '"]')).toBeVisible();
      check(label, "插入 · 图表");
    }
    const saved = await snapshot();
    const inserted = saved.model.slides[0]!.nodes;
    expect(new Set(inserted.map(n => [n.transform.x, n.transform.y].join(","))).size).toBe(10);
    for (const line of inserted) if (line.kind.type === "connector") {
      expect(line.kind.data.start).toMatchObject({ type: "free", value: { x: line.transform.x, y: line.transform.y } });
    }
    await page.reload();
    await expect(stage.locator(".presentation-studio__node")).toHaveCount(8);
    expect(await snapshot()).toEqual(saved);
    const thumbnail = page.locator(".presentation-studio__thumbnail-svg");
    await expect(thumbnail.locator("[data-chart=bar] rect")).toHaveCount(8);
    await expect(thumbnail.locator("[data-chart=pie] path")).toHaveCount(4);
    await expect(thumbnail.locator("[data-chart=line] path")).toHaveCount(2);
    await page.getByRole("tab", { name: "放映", exact: true }).click();
    await page.getByRole("button", { name: "从头播放", exact: true }).click();
    const playing = page.locator(".presentation-playback__slide");
    await expect(playing.locator("[data-chart=bar] rect").first()).toBeVisible();
    const bar = await playing.locator("[data-chart=bar] rect").first().boundingBox();
    const column = await playing.locator("[data-chart=column] rect").first().boundingBox();
    expect(bar!.width).toBeGreaterThan(bar!.height);
    expect(column!.height).toBeGreaterThan(column!.width);
    await expect(playing.locator("[data-chart=pie] path")).toHaveCount(4);
    await expect(playing.locator("[data-chart=line] path")).toHaveCount(2);
    const html = await request.get("http://127.0.0.1:8788/api/artifacts/" + id + "/export/html");
    expect(html.ok()).toBeTruthy();
    const directions = await page.evaluate(source => {
      const doc = new DOMParser().parseFromString(source, "text/html");
      return ["季度数据对比", "数据图表"].map(title => {
        const svg = Array.from(doc.querySelectorAll("svg")).find(el => el.querySelector("text")?.textContent === title)!;
        const rect = svg.querySelector("rect")!;
        return Number(rect.getAttribute("width")) > Number(rect.getAttribute("height")) ? "bar" : "column";
      });
    }, await html.text());
    expect(directions).toEqual(["bar", "column"]);
    check("图表");
  } finally { await remove(); }
});

test("六个单页版式均能通过插入菜单和模板库添加", async ({ request, page }) => {
  const { remove, commit, insert, item, button } = await insertFixture(request, page, "presentation");
  const layouts = ["封面页", "目录页", "标题与正文", "双栏对比", "数据图表页", "致谢结束页"];
  const titles = ["年度项目汇报", "目录 · CONTENTS", "核心结论与执行要点", "方案对比与优势分析", "季度业绩与核心数据表现", "感谢聆听"];
  const dialog = page.getByRole("dialog", { name: "免费演示模板库" });
  try {
    for (const area of ["插入 · 模板页面", "模板库单页"]) {
      for (const [index, label] of layouts.entries()) {
        const deck = await commit(async () => {
          if (area === "模板库单页") {
            await insert("整套模板");
            await dialog.getByRole("tab", { name: /单页版式/ }).click();
            await dialog.getByRole("button", { name: label, exact: true }).click();
          } else { await insert("模板页面"); await item(label).click(); }
        });
        expect(deck.slides).toHaveLength(1);
        expect(JSON.stringify(deck.slides[0]?.nodes)).toContain(titles[index]!);
        await expect(page.locator(".presentation-studio__stage")).toContainText(titles[index]!);
        await page.getByRole("tab", { name: "开始" }).click();
        expect((await commit(() => button("撤销").click())).slides).toHaveLength(0);
        check(label, area);
      }
    }
    check("模板页面");
    check("单页版式模板（6）", "整套模板");
  } finally { await remove(); }
});

test("四套演示模板追加至已有页面，可整套撤销、重做与重开", async ({ request, page }) => {
  const { remove, snapshot, commit, insert, button } = await insertFixture(request, page, "presentation");
  const dialog = page.getByRole("dialog", { name: "免费演示模板库" });
  try {
    const blank = await commit(() => insert("空白页面"));
    for (const [label, count] of [["商业汇报与项目总结", 5], ["产品发布与方案路演", 5], ["团队周会与复盘报告", 4], ["教育培训与知识分享", 4]] as const) {
      const deck = await commit(async () => {
        await insert("整套模板");
        await dialog.getByRole("tab", { name: /单页版式/ }).click();
        await dialog.getByRole("tab", { name: /整套多页/ }).click();
        await dialog.getByRole("button", { name: label, exact: true }).click();
      });
      expect(deck.slides).toHaveLength(count + 1);
      expect(deck.slides[0]).toEqual(blank.slides[0]);
      expect(deck.slides.slice(1).every(slide => slide.nodes.some(node => node.kind.type === "text"))).toBe(true);
      await page.getByRole("tab", { name: "开始" }).click();
      expect(await commit(() => button("撤销").click())).toEqual(blank);
      check(label, "整套模板");
    }
    await commit(() => button("重做").click());
    const last = await snapshot();
    await page.reload();
    await expect(page.locator(".presentation-studio__thumbnail")).toHaveCount(5);
    expect(await snapshot()).toEqual(last);
    check("整套多页模板（4）", "整套模板");
    check("整套模板");
  } finally { await remove(); }
});


for (const rows of [1, 2, 3, 4, 5, 6]) {
  test("表格选择器第 " + rows + " 行的六种列数逐项插入和撤销", async ({ request, page }) => {
    const { remove, commit, insert, button } = await insertFixture(request, page, "presentation");
    try {
      const blank = await commit(() => insert("空白页面"));
      for (let columns = 1; columns <= 6; columns++) {
        const label = rows + " 行 " + columns + " 列";
        const result = await commit(async () => {
          await insert("表格");
          await button(label).click();
        });
        const table = result.slides[0]!.nodes[0]!.kind;
        if (table.type !== "table") throw new Error("应为表格");
        expect([table.data.rows, table.data.columns, table.data.cells.length]).toEqual([rows, columns, rows * columns]);
        await expect(page.getByRole("gridcell")).toHaveCount(rows * columns);
        await page.getByRole("tab", { name: "开始" }).click();
        expect(await commit(() => button("撤销").click())).toEqual(blank);
        checkedControl("幻灯片", "插入 · 表格", label);
      }
    } finally { await remove(); }
  });
}

test("加载快照期间禁用新建页面，加载完成后一次点击只创建一张", async ({ request, page }) => {
  const api = "http://127.0.0.1:8788/api/artifacts";
  const response = await request.post(api, { data: { kind: "presentation", title: "慢速加载" } });
  expect(response.ok()).toBeTruthy();
  const { id } = await response.json() as { id: string };
  let release!: () => void;
  const ready = new Promise<void>(resolve => { release = resolve; });
  const button = (name: string) => page.getByRole("button", { name, exact: true });
  try {
    await page.route("**/artifacts/" + id + "/snapshot", async route => {
      await ready;
      await route.continue();
    });
    await page.goto("/?doc=" + id);
    await expect(button("创建首张幻灯片")).toBeDisabled();
    await expect(page.getByText("正在加载演示文稿…", { exact: true })).toBeVisible();
    await expect(button("创建空白幻灯片")).toHaveCount(0);
    await page.getByRole("tab", { name: "插入", exact: true }).click();
    const actions = ["空白页面", "模板页面", "整套模板"];
    for (const name of actions) await expect(button(name)).toBeDisabled();
    release();
    await expect(button("创建空白幻灯片")).toBeEnabled();
    await expect(button("使用免费模板库")).toBeEnabled();
    for (const name of actions) await expect(button(name)).toBeEnabled();
    await button("空白页面").click();
    await expect.poll(async () => {
      const snapshot = await request.get(api + "/" + id + "/snapshot");
      const { artifact } = await snapshot.json();
      return [artifact.revision, artifact.payload.data.slides.length];
    }).toEqual([2, 1]);
  } finally {
    release();
    await deleteFixture(request, { artifactId: id, revision: 1 });
  }
});

test("指定页链接和放映动作在编辑、重开和播放中按目标定位", async ({request, page}) => {
  const {insert, commit, remove, button} = await insertFixture(request, page, "presentation");
  const dialog = page.getByRole("dialog");
  try {
    const first = await commit(() => insert("空白页面"));
    await commit(() => insert("空白页面"));
    await expect(page.getByText("第 2 / 2 张", {exact:true})).toBeVisible();
    const add = async (target: string, label: string) => {
      await insert("链接");
      await dialog.getByLabel("链接到", {exact:true}).selectOption(target);
      await dialog.getByLabel("显示文字").fill(label);
      return commit(() => dialog.getByRole("button",{name:"插入",exact:true}).click());
    };
    const target = "#slide:" + first.slides[0]!.id;
    const saved = await add(target,"返回封面");
    expect(saved.slides[1].nodes[0].kind).toMatchObject({ type: "embed", data: { source: target } });
    await page.getByRole("link", {name:"跳转 返回封面"}).click();
    await expect(page.getByText("第 1 / 2 张",{exact:true})).toBeVisible();
    await add("#action:nextslide","继续阅读");
    await page.reload();
    await page.getByRole("tab", { name: "放映", exact: true }).click();
    await button("从头播放").click();
    const visible = page.getByRole("group", { name: "当前幻灯片，点击播放下一步" });
    await visible.getByRole("link", {name:"跳转 继续阅读"}).click();
    await visible.getByRole("link", {name:"跳转 返回封面"}).press("Enter");
    await expect(visible.getByRole("link", {name:"跳转 继续阅读"})).toBeVisible();
    check("链接到", "网页链接");
  } finally { await remove(); }
});
