import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import { readFile } from "node:fs/promises";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { deleteFixture } from "../support/fixtures.js";

import { checkedControl } from "../support/toolbarChecks.js";

const checked = (area: string, ...labels: string[]) => labels.forEach(label => checkedControl("表格", area, label));
const api = "http://127.0.0.1:8788/api/artifacts";

async function fixture(request: APIRequestContext) {
  const created = await request.post(api, { data: { kind: "spreadsheet", title: "E2E 图表" } });
  expect(created.ok()).toBeTruthy();
  const { id, version } = await created.json() as { id: string; version: number };
  const transactionId = crypto.randomUUID();
  const entries = [
    [0, 0, "月份"], [0, 1, "收入"], [1, 0, "一月"], [1, 1, 120], [2, 0, "二月"], [2, 1, -32],
    [1001, 0, "远端"], [1001, 1, null, "=B2*2"],
  ];
  const seeded = await request.post(`${api}/${id}/transactions`, {
    headers: { "if-match": `"${version}"`, "x-transaction-id": transactionId },
    data: {
      protocolVersion: 1, artifactId: id, baseRevision: version, actorId: "charts-test", origin: "local",
      transactionId, intentId: crypto.randomUUID(),
      commands: entries.map(([row, column, value, formula]) => ({
        typeId: "spreadsheet.setCell", commandId: crypto.randomUUID(),
        payload: { type: "setCell", sheetId: "sheet-1", row, column, value, formula, attrs: {} },
      })),
    },
  });
  expect(seeded.ok(), await seeded.text()).toBeTruthy();
  const snapshot = async () => {
    const response = await request.get(`${api}/${id}/snapshot`);
    const { artifact } = await response.json() as SnapshotEnvelope;
    if (artifact.payload.kind !== "spreadsheet") throw new Error("工作簿类型不匹配");
    return { revision: artifact.revision, charts: artifact.payload.data.sheets[0].metadata.charts ?? [] };
  };
  return { id, snapshot, remove: () => deleteFixture(request, { artifactId: id, revision: version }) };
}

const panel = (page: Page) => page.getByRole("complementary", { name: "图表面板" });
async function create(page: Page, id: string) {
  await page.goto(`/?doc=${id}`);
  await page.locator("[data-cell='0:0']").click();
  await page.locator("[data-cell='2:1']").click({ modifiers: ["Shift"] });
  await page.getByRole("tab", { name: "插入", exact: true }).click();
  await page.getByRole("toolbar", { name: "插入", exact: true }).getByRole("button", { name: "图表", exact: true }).click();
  await page.getByRole("menuitem", { name: "条形图", exact: true }).click();
  await expect(panel(page).getByLabel("数据范围")).toHaveValue("A1:B3");
  await expect(panel(page).getByRole("img")).toContainText("二月 · 收入: -32");
}

test("chart settings and deletion survive a fresh session, undo and redo", async ({ page, browser, request }) => {
  const { id, snapshot, remove } = await fixture(request);
  const other = await browser.newContext();
  try {
    await create(page, id);
    const chart = panel(page);
    await expect.poll(snapshot).toMatchObject({ revision: 3, charts: [{ type: "bar" }] });
    const title = chart.getByLabel("图表标题");
    await title.fill("单次修改");
    await title.press("Escape");
    await expect(title).not.toHaveValue("单次修改");
    await title.fill("每月收入");
    await chart.getByRole("button", { name: "折线图" }).click();
    await expect.poll(snapshot).toMatchObject({ revision: 5, charts: [{ title: "每月收入", type: "line" }] });
    await chart.getByLabel("显示图例").uncheck();
    await chart.getByLabel("显示数值标签").uncheck();
    await expect.poll(snapshot).toMatchObject({ revision: 7, charts: [{ showLegend: false, showDataLabels: false }] });
    const saved = await snapshot();
    const peer = await other.newPage();
    await peer.goto(page.url());
    await peer.locator(".ss__header").getByRole("button", { name: "图表", exact: true }).click();
    await expect(panel(peer).getByRole("img", { name: "每月收入" })).toContainText("一月 · 收入: 120");
    await expect(panel(peer).getByLabel("显示图例")).not.toBeChecked();
    expect(await snapshot()).toEqual(saved);
    await panel(peer).getByRole("button", { name: "删除图表" }).click();
    await expect.poll(snapshot).toEqual({ revision: 8, charts: [] });
    await peer.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(snapshot).toEqual({ ...saved, revision: 9 });
    await expect(panel(peer).getByLabel("图表标题")).toHaveValue("每月收入");
    await peer.getByRole("button", { name: "重做", exact: true }).click();
    await expect.poll(snapshot).toEqual({ revision: 10, charts: [] });
    await expect(panel(peer)).toContainText("0 个图表");
    checked("图表面板", "图表标题", "显示图例", "显示数值标签", "删除图表");
    checked("顶栏", "图表");
  } finally {
    await other.close();
    await remove();
  }
});

test("chart range validates bounds, follows offscreen formulas and exports a standalone SVG and PNG", async ({ page, request }) => {
  const { id, snapshot, remove } = await fixture(request);
  try {
    await create(page, id);
    const chart = panel(page);
    const range = chart.getByLabel("数据范围");
    await range.fill("A0:B999");
    await range.press("Enter");
    await expect(chart.getByRole("alert")).toBeVisible();
    await range.fill("$A$1002:$B$1002");
    await range.press("Enter");
    await expect(chart.getByRole("img")).toContainText("远端 · 系列 1: 240");
    await expect.poll(snapshot).toMatchObject({ revision: 4, charts: [{ range: { startRow: 1001, endRow: 1001 } }] });
    await page.locator("[data-cell='1:1']").dblclick();
    await page.locator("input.ss-grid__editor").fill("42");
    await page.locator("input.ss-grid__editor").press("Enter");
    await expect(chart.getByRole("img")).toContainText("远端 · 系列 1: 84");
    checked("图表面板", "数据范围");
    for (const format of ["SVG", "PNG"]) {
      const downloading = page.waitForEvent("download");
      await chart.getByRole("button", { name: `导出 ${format}` }).click();
      const bytes = await readFile(await (await downloading).path());
      if (format === "SVG") {
        expect(bytes.toString()).toContain("远端 · 系列 1: 84");
        expect(bytes.toString()).toContain("font-size:");
      } else {
        expect(bytes.readUInt32BE(16)).toBe(1040);
        expect(bytes.readUInt32BE(20)).toBe(640);
      }
      checked("图表面板", "导出 " + format);
    }
  } finally { await remove(); }
});

async function exportExcel(page: Page) {
  await page.getByRole("button", { name: "文件", exact: true }).click();
  await page.getByRole("menuitem", { name: "导出 Excel (.xlsx)", exact: true }).click();
}

test("the file menu exports the latest chart title and strict XLSX reimport keeps the editable chart", async ({ page, request }) => {
  const { id, snapshot, remove } = await fixture(request);
  let imported: string | undefined;
  try {
    await create(page, id);
    await dragChart(page, 28, 34);
    await page.mouse.up();
    await expect.poll(snapshot).toMatchObject({ revision: 4 });
    await dragChart(page, 39, 24, "se");
    await page.mouse.up();
    await expect.poll(snapshot).toMatchObject({ revision: 5, charts: [{ frame: { width: 455, height: 280 } }] });
    await panel(page).getByLabel("图表标题").fill("销售 & 成本");
    const downloading = page.waitForEvent("download");
    await exportExcel(page);
    const file = await downloading;
    const result = await request.post(`${api}/import`, { multipart: {
      mode: "strict",
      file: { name: file.suggestedFilename(), mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: await readFile(await file.path()) },
    } });
    expect(result.ok(), await result.text()).toBeTruthy();
    const data = await result.json() as { id: string; warnings: string[] };
    imported = data.id;
    expect(data.warnings).toEqual([]);
    const restored = (await (await request.get(`${api}/${imported}/snapshot`)).json()).artifact.payload.data.sheets[0];
    expect(restored.metadata.charts).toEqual((await snapshot()).charts);
    await page.goto(`/?doc=${imported}`);
    await page.locator(".ss__header").getByRole("button", { name: "图表", exact: true }).click();
    await expect(panel(page).getByRole("img", { name: "销售 & 成本" })).toContainText("二月 · 收入: -32");
    await panel(page).getByRole("button", { name: "面积图" }).click();
    await expect.poll(async () => (await (await request.get(`${api}/${imported}/snapshot`)).json()).artifact.payload.data.sheets[0].metadata.charts[0].type).toBe("area");
    expect((await snapshot()).charts[0].type).toBe("bar");
    checked("文件菜单", "导出 Excel (.xlsx)");
  } finally {
    if (imported && imported !== id) await deleteFixture(request, { artifactId: imported, revision: 1 });
    await remove();
  }
});

test("offline chart edits survive reload and block outdated workbook downloads and copies", async ({ page, request }) => {
  const { id, snapshot, remove } = await fixture(request);
  try {
    await create(page, id);
    await expect.poll(snapshot).toMatchObject({ revision: 3, charts: [{ type: "bar" }] });
    let unavailable = true;
    let exports = 0;
    let copies = 0;
    page.on("request", req => { if (req.url().endsWith("/copy")) copies++; });
    page.on("request", req => { if (req.url().includes("/export/xlsx")) exports++; });
    await page.route("**/transactions", route => unavailable
      ? route.fulfill({ status: 503, contentType: "application/json", body: JSON.stringify({ message: "offline" }) })
      : route.continue());
    await panel(page).getByRole("button", { name: "环形图" }).click();
    await expect(page.getByLabel("离线同步")).toContainText("已保存在本机");
    await exportExcel(page);
    await expect(page.getByText(/工作簿尚未同步/)).toBeVisible();
    expect(exports).toBe(0);
    await page.getByRole("button", { name: "文件", exact: true }).click();
    await page.getByRole("menuitem", { name: "生成副本", exact: true }).click();
    await expect(page.getByText(/最新更改尚未同步/)).toBeVisible();
    expect(copies).toBe(0);
    page.on("dialog", dialog => void dialog.accept());
    await page.reload();
    await page.locator(".ss__header").getByRole("button", { name: "图表", exact: true }).click();
    await expect(panel(page).getByRole("button", { name: "环形图" })).toHaveAttribute("aria-pressed", "true");
    expect((await snapshot()).charts[0].type).toBe("bar");
    unavailable = false;
    await page.getByRole("button", { name: "重试同步" }).click();
    await expect.poll(snapshot).toMatchObject({ revision: 4, charts: [{ type: "donut" }] });
  } finally { await remove(); }
});

test("all seven chart types, series direction, tab selection and workbook copies keep their own settings", async ({ page, request }, info) => {
  const { id, snapshot, remove } = await fixture(request);
  let copyId: string | undefined;
  try {
    await page.setViewportSize({ width: 1280, height: 720 });
    await create(page, id);
    const chart = panel(page);
    const svg = chart.getByRole("img");
    const footerVisible = async () => {
      await expect(chart.getByRole("button", { name: "删除图表" })).toBeInViewport({ ratio: 1 });
      await expect(chart.getByRole("button", { name: "导出 SVG" })).toBeInViewport({ ratio: 1 });
    };
    const types = [
      ["柱状图", "column"], ["折线图", "line"], ["面积图", "area"], ["饼图", "pie"],
      ["环形图", "donut"], ["散点图", "scatter"], ["条形图", "bar"],
    ];
    for (const [label, type] of types) {
      await chart.getByRole("button", { name: label, exact: true }).click();
      await expect.poll(async () => (await snapshot()).charts[0]?.type).toBe(type);
      await expect(svg).toBeVisible();
      await expect(svg.locator("title").first()).toContainText("120");
      checked("图表面板", label);
    }
    await footerVisible();
    await chart.screenshot({ path: info.outputPath("chart-panel.png") });
    const bounds = await svg.evaluate(node => ({ chart: node.clientHeight, visible: node.parentElement!.clientHeight }));
    expect(bounds.chart).toBeGreaterThan(160);
    expect(bounds.visible).toBeGreaterThanOrEqual(bounds.chart - 1);
    await chart.getByLabel("切换行/列系列").check();
    await expect.poll(async () => (await snapshot()).charts[0]?.seriesInRows).toBe(true);
    await chart.getByRole("button", { name: /从选区新建/ }).click();
    await expect.poll(async () => (await snapshot()).charts).toHaveLength(2);
    await expect(chart.locator(".ss-chart-panel__tab")).toHaveCount(2);
    await footerVisible();
    const original = (await snapshot()).charts;
    await chart.getByRole("button", { name: original[0].title, exact: true }).click();
    await expect(chart.getByLabel("切换行/列系列")).toBeChecked();
    checked("图表面板", "切换行/列系列", "＋ 从选区新建");
    await page.getByRole("button", { name: "文件", exact: true }).click();
    const creation = page.waitForResponse(response => response.url().endsWith("/copy") && response.request().method() === "POST");
    await page.getByRole("menuitem", { name: "生成副本", exact: true }).click();
    copyId = (await (await creation).json() as { id: string }).id;
    await expect(page).toHaveURL(new RegExp(copyId));
    const copy = (await (await request.get(`${api}/${copyId}/snapshot`)).json() as SnapshotEnvelope).artifact.payload;
    if (copy.kind !== "spreadsheet") throw new Error("副本不是工作簿");
    const charts = copy.data.sheets[0].metadata.charts!;
    expect(charts.map(c => c.id)).not.toEqual(original.map(c => c.id));
    expect(charts.map(({ id, ...settings }) => settings)).toEqual(original.map(({ id, ...settings }) => settings));
    checked("文件菜单", "生成副本");
  } finally {
    if (copyId && copyId !== id) await deleteFixture(request, { artifactId: copyId, revision: 1 });
    await remove();
  }
});

for (const keepLocal of [false, true]) {
  test(`concurrent title edits show both chart versions and preserve the chosen ${keepLocal ? "local" : "remote"} title`, async ({ page, browser, request }) => {
    const { id, snapshot, remove } = await fixture(request);
    const peer = await browser.newPage();
    try {
      await create(page, id);
      await expect.poll(snapshot).toMatchObject({ revision: 3, charts: [{ type: "bar" }] });
      await peer.goto(page.url());
      await peer.locator(".ss__header").getByRole("button", { name: "图表", exact: true }).click();
      const rename = async (tab: Page, name: string) => {
        const field = panel(tab).getByLabel("图表标题");
        await field.fill(name);
        await field.press("Enter");
      };
      // Put both edits on the same base revision. Hold the local POST in
      // transit so SSE delivery cannot turn the scenario into sequential edits.
      const endpoint = `**/artifacts/${id}/transactions`;
      let release!: () => void;
      const gate = new Promise<void>(resolve => { release = resolve; });
      await page.route(endpoint, async route => { await gate; await route.continue(); }, { times: 1 });
      try {
        const [pending] = await Promise.all([page.waitForRequest(endpoint), rename(page, "本机收入")]);
        expect(pending.postDataJSON().baseRevision).toBe(3);
        await rename(peer, "远端收入");
        await expect.poll(snapshot).toMatchObject({ revision: 4, charts: [{ title: "远端收入" }] });
      } finally { release(); }
      const conflict = page.getByLabel("离线同步");
      await conflict.getByText("比较本机和远端内容").click();
      await expect(conflict).toContainText("本机收入");
      await expect(conflict).toContainText("远端收入");
      await expect(conflict).toContainText("A1:B3");
      await conflict.getByRole("button", { name: keepLocal ? "保留我的修改" : "采用远端修改" }).click();
      const title = keepLocal ? "本机收入" : "远端收入";
      await expect.poll(snapshot).toMatchObject({ revision: keepLocal ? 5 : 4, charts: [{ title }] });
      await expect(conflict).toHaveCount(0);
      await expect(panel(page).getByLabel("图表标题")).toHaveValue(title);
    } finally {
      await peer.close();
      await remove();
    }
  });
}

const gridChart = (page: Page) => page.locator(".ss-grid-chart");

async function dragChart(page: Page, dx: number, dy: number, handle?: string) {
  const box = await (handle ? gridChart(page).locator(`[data-handle="${handle}"]`) : gridChart(page)).boundingBox();
  if (!box) throw new Error("找不到图表或控制点");
  const x = box.x + box.width / 2;
  const y = box.y + box.height / 2;
  await page.mouse.move(x, y);
  await page.mouse.down();
  await page.mouse.move(x + dx, y + dy, { steps: 8 });
}

test("grid charts commit once per drag, cancel with Escape, resize, undo and persist after reload", async ({ page, request }, info) => {
  const { id, snapshot, remove } = await fixture(request);
  try {
    await create(page, id);
    await panel(page).getByLabel("关闭图表面板").click();
    const chart = gridChart(page);
    await expect(chart.getByRole("img")).toContainText("二月 · 收入: -32");
    await expect.poll(snapshot).toMatchObject({ revision: 3 });
    const start = (await snapshot()).charts[0].frame!;
    expect(start).toMatchObject({ width: 416, height: 256 });
    const moved = { ...start, x: start.x + 68, y: start.y + 40 };
    await dragChart(page, 68, 40);
    await expect(chart.locator("output")).toContainText(`(${moved.x}, ${moved.y})`);
    expect((await snapshot()).revision).toBe(3);
    await page.mouse.up();
    await expect.poll(snapshot).toMatchObject({ revision: 4, charts: [{ frame: moved }] });
    await expect(chart.locator("[data-handle]")).toHaveCount(8);
    await dragChart(page, 32, 16, "nw");
    await page.keyboard.press("Escape");
    await page.mouse.up();
    await expect(chart).toHaveCSS("width", "416px");
    expect((await snapshot()).revision).toBe(4);
    await dragChart(page, 60, 20, "se");
    await page.mouse.up();
    const resized = { ...moved, width: 476, height: 276 };
    await expect.poll(snapshot).toMatchObject({ revision: 5, charts: [{ frame: resized }] });
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(snapshot).toMatchObject({ revision: 6, charts: [{ frame: moved }] });
    await page.getByRole("button", { name: "重做", exact: true }).click();
    await expect.poll(snapshot).toMatchObject({ revision: 7, charts: [{ frame: resized }] });
    await page.reload();
    await expect(chart).toHaveCSS("width", "476px");
    await expect(chart).toHaveCSS("top", `${resized.y}px`);
    await expect(chart).toHaveCSS("left", `${resized.x}px`);
    await chart.dblclick();
    await expect(panel(page).getByLabel("数据范围")).toHaveValue("A1:B3");
    await expect(chart.getByRole("img")).toContainText("二月 · 收入: -32");
    await page.screenshot({ path: info.outputPath("grid-chart.png") });
    expect((await snapshot()).revision).toBe(7);
  } finally { await remove(); }
});

test("zoom and scroll preserve chart coordinates, keyboard actions target the chart instead of selected cells", async ({ page, request }) => {
  const { id, snapshot, remove } = await fixture(request);
  try {
    await create(page, id);
    await expect.poll(snapshot).toMatchObject({ revision: 3 });
    const start = (await snapshot()).charts[0].frame!;
    const chart = gridChart(page);
    await page.getByRole("tab", { name: "视图", exact: true }).click();
    const visibility = page.getByRole("button", { name: "显示图表", exact: true });
    await visibility.press("Enter");
    await expect(visibility).toHaveAttribute("aria-pressed", "false");
    await expect(chart).toHaveCount(0);
    await page.locator("[data-cell='2:3']").click();
    await expect(page.locator(".ss__formula-cell")).toHaveText("D3");
    await panel(page).getByRole("button", { name: "定位" }).press("Enter");
    await expect(visibility).toHaveAttribute("aria-pressed", "true");
    await expect(chart).toBeVisible();
    checked("视图", "显示图表");
    checked("图表面板", "定位到工作表中的图表");
    await page.locator("[data-cell='0:0']").click();
    await page.getByRole("button", { name: "比例 100%" }).click();
    await page.getByRole("menuitem", { name: "125%", exact: true }).click();
    await expect(chart).toHaveCSS("width", "520px");
    const viewport = page.locator(".ss-grid__viewport");
    await viewport.evaluate(el => el.scrollTo(900, 1100));
    await expect(chart).toHaveCount(0);
    await panel(page).getByRole("button", { name: "定位" }).click();
    await expect(chart).toBeInViewport();
    expect((await snapshot()).revision).toBe(3);
    await dragChart(page, 50, 25);
    await page.mouse.up();
    const frame = { ...start, x: start.x + 40, y: start.y + 20 };
    await expect.poll(snapshot).toMatchObject({ revision: 4, charts: [{ frame }] });
    await chart.press("ArrowRight");
    frame.x += 8;
    await expect.poll(snapshot).toMatchObject({ revision: 5, charts: [{ frame }] });
    await chart.press("Shift+ArrowDown");
    frame.height += 8;
    await expect.poll(snapshot).toMatchObject({ revision: 6, charts: [{ frame }] });
    await chart.press("Delete");
    await expect.poll(snapshot).toEqual({ revision: 7, charts: [] });
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(snapshot).toMatchObject({ revision: 8, charts: [{ frame }] });
    await expect(chart.getByRole("img")).toContainText("一月 · 收入: 120");
  } finally { await remove(); }
});

test("live chart updates preserve unsubmitted field drafts until either value is chosen", async ({ page, request, browser }) => {
  const { id, snapshot, remove } = await fixture(request);
  const peer = await browser.newPage();
  try {
    await create(page, id);
    await expect.poll(snapshot).toMatchObject({ revision: 3 });
    await peer.goto(page.url());
    await peer.locator(".ss__header").getByRole("button", { name: "图表", exact: true }).click();
    const title = panel(page).getByLabel("图表标题");
    const other = panel(peer).getByLabel("图表标题");
    await title.fill("未提交的标题");
    await other.fill("实时标题");
    await other.press("Enter");
    await expect(panel(page).getByRole("alert")).toContainText("实时标题");
    await expect(title).toHaveValue("未提交的标题");
    await title.blur();
    await panel(page).getByRole("button", { name: "采用新值" }).click();
    await expect(title).toHaveValue("实时标题");
    await expect.poll(snapshot).toMatchObject({ revision: 4, charts: [{ title: "实时标题" }] });
    const range = panel(page).getByLabel("数据范围");
    await range.fill("A1:B4");
    await panel(peer).getByLabel("数据范围").fill("A1:B2");
    await panel(peer).getByLabel("数据范围").press("Enter");
    await expect(panel(page).getByRole("alert")).toContainText("A1:B2");
    await expect(range).toHaveValue("A1:B4");
    await range.press("Enter");
    expect((await snapshot()).revision).toBe(5);
    await panel(page).getByRole("button", { name: "保留输入" }).click();
    await expect.poll(snapshot).toMatchObject({ revision: 6, charts: [{ title: "实时标题", range: { endRow: 3 } }] });
    await expect(panel(peer).getByLabel("数据范围")).toHaveValue("A1:B4");
    await expect(panel(page).getByRole("alert")).toHaveCount(0);
  } finally {
    await peer.close();
    await remove();
  }
});

test("history previews distant formula results and a chart deleted from the active sheet", async ({ page, request }) => {
  const { id, snapshot, remove } = await fixture(request);
  try {
    await create(page, id);
    await expect.poll(snapshot).toMatchObject({ revision: 3, charts: [{ type: "bar" }] });
    const [chart] = (await snapshot()).charts;
    await panel(page).getByRole("button", { name: "删除图表", exact: true }).click();
    await expect.poll(snapshot).toEqual({ revision: 4, charts: [] });
    await page.getByRole("button", { name: "文件", exact: true }).click();
    await page.getByRole("menuitem", { name: "历史版本", exact: true }).click();
    const history = page.getByRole("dialog", { name: "历史版本" });
    const oldVersion = `**/artifacts/${id}/revisions/3`;
    await page.route(oldVersion, route => route.fulfill({ status: 503 }));
    await history.getByRole("button", { name: /^版本 3 / }).click();
    const retry = history.getByRole("button", { name: "重试预览" });
    await expect(retry).toBeVisible();
    await page.unroute(oldVersion);
    await retry.click();
    const preview = history.getByRole("article", { name: "版本 3 预览" });
    const select = preview.getByLabel("预览区域或图表");
    await expect(preview.getByRole("cell", { name: "一月" })).toBeVisible();
    await select.selectOption("1");
    await expect(preview.getByRole("cell", { name: "240" })).toHaveAttribute("title", "=B2*2");
    await select.selectOption(`chart:${chart.id}`);
    await expect(preview.getByRole("img")).toContainText("二月 · 收入: -32");
    await history.getByRole("button", { name: "放大预览" }).click();
    await expect(preview.getByRole("img")).toContainText("二月 · 收入: -32");
    await page.keyboard.press("Escape");
    await expect(history.getByRole("button", { name: "放大预览" })).toBeVisible();
    expect(await snapshot()).toEqual({ revision: 4, charts: [] });
  } finally {
    await remove();
  }
});

test("插入图表子菜单的七个入口分别创建独立图表，关闭面板不删除结果", async ({ page, request }) => {
  const { id, snapshot, remove } = await fixture(request);
  try {
    await page.goto("/?doc=" + id);
    await page.locator('[data-cell="0:0"]').click();
    await page.locator('[data-cell="2:1"]').click({ modifiers: ["Shift"] });
    await page.getByRole("tab", { name: "插入", exact: true }).click();
    const expected: string[] = [];
    for (const [label, type] of Object.entries({ 柱状图: "column", 条形图: "bar", 折线图: "line", 面积图: "area",
      饼图: "pie", 环形图: "donut", 散点图: "scatter" })) {
      await page.getByRole("toolbar", { name: "插入" }).getByRole("button", { name: "图表", exact: true }).click();
      await page.getByRole("menuitem", { name: label, exact: true }).click();
      expected.push(type);
      await expect.poll(async () => (await snapshot()).charts.map(c => c.type)).toEqual(expected);
      await expect(panel(page).getByRole("button", { name: label, exact: true })).toHaveAttribute("aria-pressed", "true");
      await expect(panel(page).getByRole("img")).toContainText("120");
      checked("插入 · 图表", label);
      await panel(page).getByLabel("关闭图表面板").click();
      await expect(panel(page)).toHaveCount(0);
    }
    await page.reload();
    await page.locator(".ss__header").getByRole("button", { name: "图表", exact: true }).click();
    await expect(panel(page)).toContainText("7 个图表");
    expect((await snapshot()).revision).toBe(9);
    checked("插入", "图表");
    checked("图表面板", "关闭图表面板");
  } finally { await remove(); }
});

test("快捷工具、空面板、常用工具与右键分别从同一选区创建柱状图", async ({ page, request }) => {
  const { id, snapshot, remove } = await fixture(request);
  try {
    await page.goto("/?doc=" + id);
    await page.locator('[data-cell="0:0"]').click();
    await page.locator('[data-cell="2:1"]').click({ modifiers: ["Shift"] });
    let count = 0;
    let revision = (await snapshot()).revision;
    const verify = async () => {
      count++;
      revision++;
      // Deletion and immediate recreation can both leave a single chart.
      // Match the revision, count and actual result on the same read.
      await expect.poll(async () => {
        const state = await snapshot();
        return { revision: state.revision, count: state.charts.length, last: state.charts.at(-1) };
      }).toMatchObject({ revision, count, last: { type: "column", range: { startRow: 0, endRow: 2, startColumn: 0, endColumn: 1 } } });
      await expect(panel(page).getByRole("img")).toContainText("120");
      await panel(page).getByLabel("关闭图表面板").click();
    };
    const header = page.locator(".ss__header").getByRole("button", { name: "图表", exact: true });
    const clearPanel = async () => {
      await panel(page).getByText("删除图表").click();
      revision++;
      count = 0;
      await expect(panel(page).getByText("生成柱状图")).toBeEnabled();
    };
    await header.click();
    await expect.poll(async () => (await snapshot()).charts.length).toBe(1);
    revision++;
    await clearPanel();
    await panel(page).getByText("生成柱状图").click();
    await verify();
    checked("空图表面板", "生成柱状图");
    await header.click();
    await clearPanel();
    await panel(page).getByRole("button", { name: /从选区新建/ }).click();
    await verify();
    checked("空图表面板", "＋ 从选区新建");
    await page.getByRole("tab", { name: "开始", exact: true }).click();
    await page.getByRole("button", { name: "快捷工具", exact: true }).click();
    await page.getByRole("menuitem", { name: "插入图表", exact: true }).click();
    await verify();
    checked("开始", "快捷工具");
    checked("开始 · 快捷工具", "插入图表");
    await page.getByRole("tab", { name: "常用工具", exact: true }).click();
    await page.getByRole("toolbar", { name: "常用工具" }).getByRole("button", { name: "插入图表" }).click();
    await verify();
    checked("常用工具", "插入图表");
    await page.locator('[data-cell="0:0"]').click({ button: "right" });
    await page.getByRole("menuitem", { name: "创建图表" }).click();
    await verify();
    checked("单元格右键菜单", "创建图表");
    await header.click();
    for (let remaining = count - 1; remaining >= 0; remaining--) {
      await panel(page).getByText("删除图表").click();
      await expect.poll(async () => (await snapshot()).charts.length).toBe(remaining);
    }
    await expect(panel(page).getByText("生成柱状图")).toBeEnabled();
    await panel(page).getByLabel("关闭图表面板").click();
    await expect(panel(page)).toHaveCount(0);
    checked("空图表面板", "关闭图表面板");
  } finally { await remove(); }
});
