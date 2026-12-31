import { expect, test, type Page } from "@playwright/test";
import { readFile, writeFile } from "node:fs/promises";
import { base, board, button, canvas } from "./fixture.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";
import { deleteFixture } from "../support/fixtures.js";

const click = (p: Page, n: string) => button(p, n).click();
const mark = (area: string, ...labels: string[]) => labels.forEach((label) => checkedControl("白板", area, label));
async function download(p: Page, n: string) {
  const pending = p.waitForEvent("download", { timeout: 15000 });
  await click(p, n);
  return readFile(await (await pending).path());
}
test("工作台创建流程图、横竖页面、网格与整本及单页导出", async ({ request, page }, info) => {
  test.setTimeout(90000);
  await page.setViewportSize({ width: 1440, height: 960 });
  await page.goto("/");
  await click(page, "新建文件");
  const creating = page.waitForResponse(
    (r) => r.request().method() === "POST" && r.url().endsWith("/api/artifacts"),
  );
  await page.getByRole("menuitem", { name: /流程图/ }).click();
  const { id } = await (await creating).json();
  const read = async () => (await (await request.get(base + "/" + id + "/snapshot")).json()).artifact;
  try {
    await expect(page.locator('.wb-frame[data-grid="dots"]')).toHaveCount(1);
    await expect
      .poll(read)
      .toMatchObject({
        revision: 2,
        payload: { kind: "whiteboard", data: { elements: [{ transform: { width: 1123, height: 794 } }] } },
      });
    checkedControl("工作台", "在线文档", "流程图");
    await click(page, "收起绘制工具栏");
    await expect(page.locator(".wb-dock")).toBeHidden();
    await click(page, "展开绘制工具栏");
    await expect(page.locator(".wb-dock")).toBeVisible();
    mark("画布工具", "收起绘制工具栏", "展开绘制工具栏");
    await click(page, "页面设置");
    await page.getByLabel("名称", { exact: true }).fill("立项评审");
    await page.getByLabel("背景颜色", { exact: true }).fill("#e0f2fe");
    await page.getByLabel("页面网格").selectOption("squares");
    await click(page, "应用设置");
    await expect(page.locator('.wb-frame[data-grid="squares"]')).toHaveCSS(
      "background-color",
      "rgb(224, 242, 254)",
    );
    await click(page, "新建页面");
    await page.getByLabel("纸张尺寸").selectOption("A3");
    await page.getByLabel("页面方向").selectOption("vertical");
    await expect(page.getByLabel("高度 (px)")).toHaveValue("1587");
    await page.getByLabel("宽度 (px)").fill("640");
    await page.getByLabel("高度 (px)").fill("960");
    await page.getByLabel("页面网格").selectOption("none");
    await click(page, "应用设置");
    await expect
      .poll(read)
      .toMatchObject({
        revision: 4,
        payload: {
          data: {
            elements: [
              { attrs: { title: "立项评审", diagram: { grid: "squares" } } },
              { transform: { width: 640, height: 960 }, attrs: { diagram: { grid: "none" } } },
            ],
          },
        },
      });
    await click(page, "页面设置");
    await page.getByLabel("名称", { exact: true }).fill("取消修改");
    await click(page, "取消");
    await page.reload();
    await expect(page.locator(".wb-frame[data-grid=none]")).toHaveCount(1);
    const [first, second] = (await read()).payload.data.elements;
    await page.getByLabel("流程图分区").selectOption(second.id);
    await click(page, "定位分区");
    await expect(page.locator(".wb-node--frame.is-selected")).toContainText("页面 2");
    mark(
      "流程图 · 页面设置",
      "名称",
      "背景颜色",
      "页面网格",
      "页面方向",
      "宽度 (px)",
      "高度 (px)",
      "纸张尺寸",
      "取消",
      "应用设置",
    );
    mark("流程图工具栏", "新建页面", "页面设置", "流程图分区", "定位分区");
    const pdf = (await download(page, "全部页面 PDF")).toString("latin1");
    expect(pdf).toMatch(/^%PDF/);
    expect(pdf).toContain("/Count 2");
    expect(pdf).toContain("/MediaBox [0 0 842.25 595.5]");
    expect(pdf).toContain("/MediaBox [0 0 480 720]");
    const one = (await download(page, "本页 PDF")).toString("latin1");
    expect(one).toContain("/Count 1");
    expect(one).toContain("/MediaBox [0 0 480 720]");
    expect(one).not.toContain("842.25");
    await page.getByLabel("流程图分区").selectOption(first.id);
    const svg = (await download(page, "本页 SVG")).toString();
    expect(svg).toContain("#e0f2fe");
    expect(svg).toContain("patternUnits");
    const png = await download(page, "本页 PNG");
    expect(png.toString("ascii", 1, 4)).toBe("PNG");
    expect(png.readUInt32BE(16) / png.readUInt32BE(20)).toBeCloseTo(1123 / 794, 2);
    expect((await request.get(base + "/" + id + "/export/pdf?pageId=missing")).status()).toBe(400);
    expect((await read()).revision).toBe(4);
    mark("流程图工具栏", "全部页面 PDF", "本页 PDF", "本页 SVG", "本页 PNG");
    await page.screenshot({ path: info.outputPath("paper.png") });
  } finally {
    await deleteFixture(request, { artifactId: id, revision: 1 });
  }
});

board("泳道调整带动图形和连线，撤销重做后重开并拒绝误删", async ({ page, board: { id, read }, request }, info) => {
  test.setTimeout(90000);
  await page.setViewportSize({ width: 1440, height: 960 });
  await click(page, "流程图工具");
  await click(page, "新建页面");
  await click(page, "应用设置");
  await expect.poll(async () => (await read()).revision).toBe(2);
  await click(page, "插入泳池");
  const modal = page.getByRole("dialog", { name: "泳池设置" });
  const field = (name: string) => modal.getByLabel(name, { exact: true });
  for (const label of ["前移泳道 1", "后移泳道 3"]) {
    const control = button(page, label);
    await expect(control).toBeDisabled();
    await control.evaluate((el) => (el as HTMLButtonElement).click());
    await expect(field("泳道名称 1")).toHaveValue("申请");
    await expect(field("泳道名称 3")).toHaveValue("执行");
    checkedGuard("白板", "流程图 · 泳池设置", label);
  }
  await field("名称").fill("采购审批");
  await field("背景颜色").fill("#f8fafc");
  await field("宽度 (px)").fill("960");
  await field("高度 (px)").fill("540");
  await modal.getByRole("combobox", { name: "泳道方向" }).selectOption("vertical");
  await field("泳道名称 1").fill("提交");
  await field("泳道名称 2").fill("复核");
  await field("泳道名称 3").fill("归档");
  await click(page, "添加泳道");
  await click(page, "删除泳道 3");
  await click(page, "应用设置");
  await expect.poll(async () => (await read()).revision).toBe(3);
  const names = page.locator(".wb-pool span");
  await expect(names).toHaveText(["提交", "复核", "泳道 4"]);
  await click(page, "编辑泳道");
  await click(page, "前移泳道 3");
  await click(page, "后移泳道 1");
  await click(page, "前移泳道 2");
  await click(page, "后移泳道 2");
  await click(page, "删除泳道 2");
  await click(page, "删除泳道 1");
  await click(page, "取消");
  await expect(names).toHaveText(["提交", "复核", "泳道 4"]);
  mark("画布工具", "流程图工具");
  mark("流程图工具栏", "插入泳池", "编辑泳道");
  mark(
    "流程图 · 泳池设置",
    "名称",
    "宽度 (px)",
    "高度 (px)",
    "背景颜色",
    "泳道方向",
    "泳道名称 1",
    "泳道名称 2",
    "泳道名称 3",
    "删除泳道 3",
    "添加泳道",
    "应用设置",
    "取消",
  );
  const pool = page.locator(".wb-pool");
  const box = (await pool.boundingBox())!;
  await click(page, "图形 (S)");
  const lib = page.locator(".wb-popover-panel--shapes");
  await lib.getByLabel("图形分类").selectOption("flowchart");
  await expect(lib.getByRole("button")).toHaveCount(19);
  await lib.getByRole("button", { name: "开始或结束" }).click();
  await expect(canvas(page)).toHaveClass(/wb-cursor--shape/);
  // Drag-draw directly on top of vertical lane 2 of the swimlane pool.
  await page.mouse.move(box.x + box.width * 0.42, box.y + box.height * 0.3);
  await page.mouse.down();
  await page.mouse.move(box.x + box.width * 0.58, box.y + box.height * 0.48, { steps: 6 });
  await expect(page.locator(".wb-placement svg")).toBeVisible();
  await page.mouse.up();
  await expect(page.locator(".wb-node--shape.is-selected")).toBeVisible();
  await page.keyboard.press("F2");
  const text = page.getByRole("textbox", { name: "图形文字" });
  await expect(text).toBeFocused();
  await text.fill("采购申请");
  await text.blur();
  await page.getByLabel("文字边距").selectOption("16");
  await expect(page.locator(".wb-shape-box__text")).toHaveCSS("padding", "16px");
  await expect
    .poll(async () => (await read()).elements[2]?.attrs)
    .toMatchObject({ shape: "terminal", textInset: 16, text: "采购申请" });
  mark("图形库", "图形分类");
  mark("图形属性", "文字边距");
  await page.keyboard.press("l");
  await page.mouse.move(box.x + box.width * 0.44, box.y + box.height * 0.73);
  await page.mouse.down();
  await page.mouse.move(box.x + box.width * 0.56, box.y + box.height * 0.73, { steps: 8 });
  await page.mouse.up();
  await expect.poll(async () => (await read()).elements[3]?.typeId).toBe("whiteboard.connector");
  const before = await read();
  await click(page, "编辑泳道");
  await click(page, "删除泳道 2");
  await click(page, "应用设置");
  await expect(modal.getByRole("alert")).toContainText("仍有内容");
  expect(await read()).toEqual(before);
  await click(page, "取消");
  await click(page, "编辑泳道");
  await click(page, "前移泳道 2");
  await click(page, "应用设置");
  await expect.poll(async () => (await read()).revision).toBe(before.revision + 1);
  const after = await read();
  for (const i of [2, 3])
    expect(after.elements[i]!.transform.x).toBeCloseTo(before.elements[i]!.transform.x - 320, 2);
  await expect(names).toHaveText(["复核", "提交", "泳道 4"]);
  await click(page, "撤销");
  await expect.poll(async () => (await read()).elements).toEqual(before.elements);
  await click(page, "重做");
  await expect.poll(async () => (await read()).elements).toEqual(after.elements);
  await page.reload();
  await expect(names).toHaveText(["复核", "提交", "泳道 4"]);
  await expect(page.locator(".wb-shape-box__text")).toHaveText("采购申请");
  const svg = await (await request.get(base + "/" + id + "/export/svg?pageId=" + after.elements[0]!.id)).text();
  expect(svg).toContain("复核");
  expect(svg).toContain("采购申请");
  expect(svg).toContain("M25 2 H75");
  const pdf = await download(page, "本页 PDF");
  expect(pdf.toString("latin1")).toContain("/Count 1");
  await writeFile(info.outputPath("pool.pdf"), pdf);
  const historical = await request.get(base + "/" + id + "/export/svg?version=2&pageId=" + after.elements[0]!.id);
  expect(historical.ok()).toBeTruthy();
  expect(await historical.text()).not.toContain("采购申请");
  mark("流程图 · 泳池设置", "前移泳道 2", "删除泳道 2", "删除泳道 1", "后移泳道 1", "后移泳道 2", "前移泳道 3");
  await page.screenshot({ path: info.outputPath("pool.png") });
});
