import { checkHeaderThemes } from "../support/themeChecks.js";
import { readXlsxSheets } from "../support/workbookExport.js";
import { readFile } from "node:fs/promises";
import { deleteFixture } from "../support/fixtures.js";
import { expect, type Page, type APIRequestContext, type Download } from "@playwright/test";
import { test } from "./ribbon-fixture.js";
import { checkedControl } from "../support/toolbarChecks.js";

const mark = (area: string, ...labels: string[]) => labels.forEach(label => checkedControl("表格", area, label));
async function tab(page: Page, name: string) {
  await page.getByRole("tab", { name, exact: true }).click();
  const bar = page.getByRole("toolbar", { name, exact: true });
  await expect(bar).toBeVisible();
  return (label: string) => bar.getByRole("button", { name: label, exact: true });
}
const item = (page: Page, name: string) => page.getByRole("menuitem", { name, exact: true });

const root = "http://127.0.0.1:8788/api/artifacts";
const header = (page: Page, name: string) => page.locator(".ss__header").getByRole("button", { name, exact: true });
async function file(page: Page, name: string) {
  await header(page, "文件").click();
  await item(page, name).click();
}

test("改回原名、取消、切换主题和刷新保持已保存的内容", async ({ page, sheet, request }) => {
  await sheet.write("校对");
  const input = page.getByLabel("表格标题");
  const original = await input.inputValue();
  const url = root + "/" + sheet.id;
  for (const title of ["临时名称", original]) {
    await input.fill(" " + title + " ");
    const saved = page.waitForResponse(r => r.request().method() === "PATCH" && r.url().endsWith(sheet.id));
    await input.press("Enter");
    expect((await saved).ok()).toBeTruthy();
    await expect(input).toHaveValue(title);
    expect((await (await request.get(url)).json()).title).toBe(title);
  }
  await input.fill("取消");
  await input.press("Escape");
  await expect(input).toHaveValue(original);
  await checkHeaderThemes(page, "表格");
  await expect(sheet.cell()).toHaveText("校对");
  const refreshed = page.waitForResponse(r => r.url().endsWith(sheet.id + "/snapshot"));
  await header(page, "刷新").click();
  expect((await refreshed).ok()).toBeTruthy();
  await expect(sheet.cell()).toHaveText("校对");
  await header(page, "所有文件").click();
  await expect(page).not.toHaveURL(new RegExp(sheet.id));
  await expect(page.getByText(original, { exact: true }).first()).toBeVisible();
  mark("顶栏", "所有文件", "表格标题", "刷新");
});

test("连续改名按顺序提交，后一次被拒时恢复最近成功的标题", async ({ page, sheet, request }) => {
  const input = page.getByLabel("表格标题");
  let release!: () => void;
  const gate = new Promise<void>(resolve => { release = resolve; });
  const titles: string[] = [];
  await page.route("**/api/artifacts/" + sheet.id, async route => {
    if (route.request().method() !== "PATCH") return route.continue();
    titles.push(route.request().postDataJSON().expectedTitle);
    if (titles.length === 1) { await gate; return route.continue(); }
    await route.fulfill({ status: 409, json: { message: "标题冲突" } });
  });
  const original = await input.inputValue();
  try {
    await input.fill("第一版");
    await input.press("Enter");
    await expect.poll(() => titles).toEqual([original]);
    await input.fill("第二版");
    await input.press("Enter");
  } finally { release(); }
  await expect.poll(() => titles).toEqual([original, "第一版"]);
  await expect(input).toHaveValue("第一版");
  expect((await (await request.get(root + "/" + sheet.id)).json()).title).toBe("第一版");
});

test("工作簿信息、快捷键、模板及复制链接失败时的手动入口", async ({ page, sheet }) => {
  const button = await tab(page, "协作");
  for (const [name, content] of [["工作簿信息", "E2E 表格操作栏"], ["快捷键指南", "Ctrl"], ["免费表格模板", "免费表格模板库"]]) {
    const dialog = page.getByRole("dialog", { name });
    const close = async () => {
      await expect(dialog).toContainText(content);
      await dialog.getByRole("button", { name: /^关闭.+/ }).click();
      await expect(dialog).toBeHidden();
    };
    const label = name === "免费表格模板" ? name + "…" : name;
    await file(page, label);
    await close();
    mark("文件菜单", label);
    if (name === "免费表格模板") continue;
    const action = name === "快捷键指南" ? "快捷键" : name;
    await button(action).click();
    await close();
    mark("协作", action);
  }
  await page.evaluate(() => { Object.defineProperty(navigator, "clipboard", { configurable: true, value: undefined }); });
  await button("复制链接").click();
  const share = page.getByRole("complementary", { name: "表格分享" });
  const link = await share.getByLabel("表格链接").inputValue();
  expect(new URL(link).searchParams.get("doc")).toBe(sheet.id);
  await share.getByText("关闭").click();
  await page.evaluate(() => { Object.defineProperty(navigator, "clipboard", {
    configurable: true, value: { writeText: async (text: string) => { document.body.dataset.copied = text; } },
  }); });
  await button("复制链接").click();
  await expect(page.locator("body")).toHaveAttribute("data-copied", link);
  mark("协作", "复制链接");
});

async function artifact(request: APIRequestContext, id: string) {
  const response = await request.get(root + "/" + id + "/snapshot");
  expect(response.ok()).toBeTruthy();
  return (await response.json()).artifact;
}

async function verifyXlsx(request: APIRequestContext, download: Download, marker: string) {
  const name = download.suggestedFilename();
  expect(name).toMatch(/\.xlsx$/);
  const [sheet] = await readXlsxSheets(request, await readFile(await download.path()), name);
  expect(JSON.stringify(sheet.cells)).toContain(marker);
}

test("文件菜单在桌面完整显示，矮窗口内可滚动到末项并下载仅值副本", async ({ page, sheet, request }, info) => {
  await sheet.write("小窗口复核");
  const menu = page.locator(".ss__filemenu");
  const last = item(page, "快捷键指南");
  for (const height of [540, 320]) {
    await page.setViewportSize({ width: 900, height });
    await header(page, "文件").click();
    await expect(menu).toBeInViewport({ ratio: 1 });
    await expect(menu.getByRole("menuitem")).toHaveCount(14);
    await expect(menu.getByRole("menuitem", {name:"导出 Excel（含批注）"})).toHaveCount(1);
    const needsScroll = await menu.evaluate(node => node.scrollHeight > node.clientHeight);
    expect(needsScroll).toBe(height === 320);
    if (needsScroll) await last.scrollIntoViewIfNeeded();
    await expect(last).toBeInViewport({ ratio: 1 });
    await page.screenshot({ path: info.outputPath("menu-" + height + ".png"), animations: "disabled" });
    const download = page.waitForEvent("download");
    await item(page, "导出 Excel（仅保留值）").click();
    await verifyXlsx(request, await download, "小窗口复核");
  }
});

for (const source of ["效率工具", "文件菜单"]) {
  test(source + "下载普通和仅值 XLSX，保留类型、更新计算值和保护原稿", async ({ page, sheet, request }, info) => {
    await sheet.write("17");
    await sheet.write("=A1*2", 0, 1);
    await sheet.write("=B1>40", 0, 2);
    await sheet.write('="=1+2"', 0, 3);
    await sheet.write("21.5");
    const before = await artifact(request, sheet.id);
    for (const valuesOnly of [true, false]) {
      const label = valuesOnly ? "导出 Excel（仅保留值）" : "导出 Excel (.xlsx)";
      const result = page.waitForEvent("download");
      if (source === "文件菜单") {
        await header(page, "文件").click();
      } else {
        await (await tab(page, source))("导出表格").click();
      }
      if (valuesOnly) {
        await expect(item(page, label)).toBeInViewport({ ratio: 1 });
        await page.screenshot({ path: info.outputPath("menu.png"), animations: "disabled" });
      }
      await item(page, label).click();
      const download = await result;
      expect(download.suggestedFilename()).toBe(valuesOnly ? "E2E 表格操作栏-仅值.xlsx" : "E2E 表格操作栏.xlsx");
      await download.saveAs(info.outputPath(valuesOnly ? "values.xlsx" : "editable.xlsx"));
      const [copy] = await readXlsxSheets(request, await readFile(await download.path()));
      expect(copy.cells.map(c => c.value)).toEqual([21.5, 43, true, "=1+2"]);
      expect(copy.cells.filter(c => c.formula).map(c => c.formula)).toEqual(valuesOnly ? [] : ["=A1*2", "=B1>40", '="=1+2"']);
      expect(await artifact(request, sheet.id)).toEqual(before);
      mark(source === "文件菜单" ? source : "效率工具 · 导出表格", label);
    }
    for (const query of ["csv?valuesOnly=true", "xlsx?sheetId=sheet-1&valuesOnly=true", "xlsx?version=1&valuesOnly=true"]) {
      expect((await request.get(root + "/" + sheet.id + "/export/" + query)).status()).toBe(400);
    }
  });
}

for (const source of ["效率工具", "文件菜单"]) {
  test(source + "导出四种格式并调用打印", async ({ page, sheet, request }) => {
    await sheet.write("导出样本");
    await sheet.write("=27+15", 0, 1);
    await page.evaluate(() => { window.print = () => { document.body.dataset.print = "requested"; }; });
    const open = async (name: string) => {
      if (source === "文件菜单") return file(page, name);
      await (await tab(page, source))("导出表格").click();
      await item(page, name).click();
    };
    const area = source === "文件菜单" ? source : "效率工具 · 导出表格";
    for (const [extension, format] of [["xlsx", "Excel"], ["csv", "CSV"], ["tsv", "TSV"], ["html", "网页"]]) {
      const current = source === "文件菜单" && ["csv", "tsv"].includes(extension);
      const label = (current ? "导出当前表 " : extension === "html" ? "导出" : "导出 ") + format + " (." + extension + ")";
      const result = page.waitForEvent("download");
      await open(label);
      const download = await result;
      expect(download.suggestedFilename()).toBe("E2E 表格操作栏." + extension);
      if (extension === "xlsx") await verifyXlsx(request, download, "导出样本");
      else {
        const text = await readFile(await download.path(), "utf8");
        if (extension === "html") expect(text).toMatch(/<table[\s\S]*导出样本[\s\S]*42/);
        else expect(text).toContain("导出样本" + (extension === "csv" ? "," : "\t") + "42");
      }
      mark(area, label);
    }
    await open("打印 / 另存 PDF");
    await page.getByRole("dialog",{name:"打印预览"}).getByRole("button",{name:"打印 / 另存 PDF"}).click();
    await expect(page.locator("body")).toHaveAttribute("data-print", "requested");
    mark(area, "打印 / 另存 PDF");
    if (source === "效率工具") mark(source, "导出表格");
  });
}

test("顶栏、协作、常用工具导出可重新导入的工作簿", async ({ page, sheet, request }) => {
  await sheet.write("工作簿样本");
  for (const source of ["顶栏", "协作", "常用工具"]) {
    const label = source === "顶栏" ? "导出" : "导出 Excel";
    const button = source === "顶栏" ? header(page, label) : (await tab(page, source))(label);
    const download = page.waitForEvent("download");
    await button.click();
    await verifyXlsx(request, await download, "工作簿样本");
    mark(source, label);
  }
});

for (const [area, action] of [["顶栏", "新建表格"], ["文件菜单", "新建表格"], ["文件菜单", "生成副本"], ["协作", "生成副本"], ["历史版本 · 当前版", "生成副本"]]) {
  test(area + " " + action + "打开独立工作簿并保留源数据", async ({ page, sheet, request }) => {
    await sheet.write("版本样本");
    const history = area === "历史版本 · 当前版";
    const copy = action === "生成副本";
    const drawer = page.getByRole("dialog", { name: "历史版本" });
    if (history) {
      await sheet.commit(() => page.getByTitle("新建工作表").click());
      await header(page, "历史").click();
      await expect(drawer).toContainText("（当前）");
      await drawer.getByRole("button", { name: "关闭历史版本" }).click();
      await expect(drawer).toBeHidden();
      await (await tab(page, "协作"))("历史版本").click();
      await drawer.getByRole("button", { name: /（当前）/ }).click();
      const select = drawer.getByLabel("预览工作表");
      await select.selectOption("1");
      await expect(select).toHaveValue("1");
      await expect(drawer.getByRole("cell", { name: "版本样本" })).toBeHidden();
      await select.selectOption("0");
      await expect(drawer.getByRole("cell", { name: "版本样本" })).toBeVisible();
      mark("顶栏", "历史");
      mark("协作", "历史版本");
      mark("历史版本 · 预览", "预览工作表");
      await drawer.getByRole("button", { name: "命名版本", exact: true }).click();
      await drawer.getByLabel("版本名称").fill("当前样本");
      await drawer.getByRole("button", { name: "保存名称" }).click();
      await expect(drawer.locator("small")).toHaveText("当前样本");
      const download = page.waitForEvent("download");
      await drawer.getByRole("button", { name: "下载此版" }).click();
      await verifyXlsx(request, await download, "版本样本");
      mark(area, "命名版本", "下载此版");
    }
    const before = await artifact(request, sheet.id);
    const response = page.waitForResponse(r => r.request().method() === "POST" &&
      r.url().endsWith(copy ? sheet.id + "/revisions/" + before.revision + "/copy" : "/api/artifacts"));
    if (history) await drawer.getByRole("button", { name: action }).click();
    else if (area === "文件菜单") await file(page, action);
    else if (area === "顶栏") await header(page, action).click();
    else await (await tab(page, area))(action).click();
    const { id } = await (await response).json();
    expect(id).toBeTruthy();
    expect(id).not.toBe(sheet.id);
    try {
      await expect(page).toHaveURL(new RegExp(id));
      const created = await artifact(request, id);
      expect(created.revision).toBe(1);
      if (copy) expect(created.payload).toEqual(before.payload);
      else expect(created.payload.data.sheets[0].cells).toEqual([]);
      expect(await artifact(request, sheet.id)).toEqual(before);
      mark(area, action);
    } finally {
      await deleteFixture(request, { artifactId: id, revision: 1 });
    }
  });
}
