import diagramShapes from "../../../../../shared/diagram-shapes.json" with { type: "json" };
import { checkedControl } from "../support/toolbarChecks.js";
import { expect, test, type Page } from "@playwright/test";
import { readFile } from "node:fs/promises";

import { base, board, button, canvas, testImage } from "./fixture.js";

async function pasteImage(page: Page) {
  await page.evaluate(async data => {
    const blob = await (await fetch("data:image/png;base64," + data)).blob();
    await navigator.clipboard.write([new ClipboardItem({ "image/png": blob })]);
  }, testImage.toString("base64"));
  await page.keyboard.press("ControlOrMeta+v");
}

board("shape search filters without changing the scene and supports insertion, drag and undo", async ({ page, board: { read } }, info) => {
  const area = canvas(page);
  const menu = page.locator(".wb-popover-panel--shapes");
  const search = menu.getByRole("searchbox", { name: "搜索图形" });
  const results = menu.getByRole("button");
  const hint = page.locator(".wb-topic-hint");
  const open = async () => {
    await button(page, "图形 (S)").click();
    await expect(search).toBeFocused();
    await expect(search).toHaveValue("");
    await expect(results).toHaveCount(52);
  };
  await open();
  await expect(menu.locator("svg")).toHaveCount(52);
  await expect(menu.getByRole("checkbox")).toHaveCount(0);
  await page.screenshot({ path: info.outputPath("shapes.png") });
  await search.pressSequentially("nothing");
  await expect(menu.getByRole("status")).toContainText("没有匹配的图形");
  await search.press("Enter");
  await expect(results).toHaveCount(0);
  await search.fill("流程图");
  await expect(results).toHaveText(["菱形（判断）", "平行四边形", "六边形", "数据库", ...diagramShapes.filter(row => row[2] === "flowchart").map(row=>row[1]!)]);
  await search.press("Enter");
  await expect(search).toBeFocused();
  await page.keyboard.press("Escape");
  await expect(menu).toBeHidden();
  expect(await read()).toEqual({ revision: 1, elements: [] });

  await open();
  await search.fill(" 流程图   判断 ");
  await expect(results).toHaveText(["菱形（判断）"]);
  await search.press("Enter");
  checkedControl("白板", "图形库", "搜索图形");
  await expect(menu).toBeHidden();
  await expect(area).toHaveClass(/wb-cursor--shape/);
  await expect(area).toHaveCSS("cursor", "crosshair");
  await expect(hint).toHaveText("绘制「菱形（判断）」· 在画布上按住拖动绘制（Shift 等比），单击默认大小，Esc / 右键取消");
  expect(await read()).toEqual({ revision: 1, elements: [] });
  await area.click({ position: { x: 460, y: 280 } });
  await expect(page.getByRole("textbox", { name: "图形文字" })).toBeFocused();
  await page.getByRole("textbox", { name: "图形文字" }).blur();
  await expect(area).not.toHaveClass(/wb-cursor--shape/);
  await expect.poll(read).toMatchObject({ revision: 2, elements: [{ attrs: { shape: "diamond" } }] });
  await open();
  await search.fill("ＳＴＡＲ");
  await button(page, "五角星").dragTo(area, { targetPosition: { x: 930, y: 280 } });
  await expect.poll(read).toMatchObject({ revision: 3, elements: [
    { attrs: { shape: "diamond" } }, { attrs: { shape: "star" }, transform: { x: 860, y: 210 } },
  ] });
  await open();
  await search.fill("圆角");
  await button(page, "圆角矩形").click();
  await expect(menu).toBeHidden();
  await expect(area).toHaveClass(/wb-cursor--shape/);
  await expect(hint).toContainText("绘制「圆角矩形」");
  expect((await read()).revision).toBe(3);
  const box = (await area.boundingBox())!;
  await page.mouse.move(box.x + 420, box.y + 420);
  await page.mouse.down();
  await page.mouse.move(box.x + 620, box.y + 530, { steps: 6 });
  await page.mouse.up();
  await expect.poll(async () => (await read()).elements.map(el => el.attrs.shape)).toEqual(["diamond", "star", "roundedRect"]);
  await expect.poll(async () => (await read()).elements[2]?.transform).toMatchObject({ x: 420, y: 420, width: 200, height: 110 });
  await button(page, "撤销").click();
  await expect.poll(async () => (await read()).revision).toBe(5);
  await page.reload();
  await expect(area.locator(".wb-shape-box")).toHaveCount(2);
  expect((await read()).elements.map(el => el.attrs.shape)).toEqual(["diamond", "star"]);
});

board("menu and keyboard support click, reverse drag, Shift and cancelled drawing", async ({ page, board: { read } }) => {
  const canvasEl = canvas(page);
  const area = (await canvasEl.boundingBox())!;
  const start = { x: area.x + 950, y: area.y + 570 };
  const menu = page.locator(".wb-popover-panel--shapes");
  const hint = page.locator(".wb-topic-hint");
  const ctxMenu = page.getByRole("menu", { name: "画布右键菜单" });

  // Opening the shape library and dismissing it by clicking empty canvas must not create a shape.
  await button(page, "图形 (S)").click();
  await expect(menu).toBeVisible();
  await page.mouse.click(area.x + 500, area.y + 300);
  await expect(menu).toBeHidden();
  await expect(canvasEl).not.toHaveClass(/wb-cursor--shape/);
  await expect(hint).toHaveCount(0);
  expect(await read()).toEqual({ revision: 1, elements: [] });

  // Picking a shape directly arms shape drawing mode without needing an extra checkbox.
  await button(page, "图形 (S)").click();
  await button(page, "菱形（判断）").click();
  await expect(menu).toBeHidden();
  await expect(canvasEl).toHaveClass(/wb-cursor--shape/);
  await expect(canvasEl).toHaveCSS("cursor", "crosshair");
  await expect(hint).toHaveText("绘制「菱形（判断）」· 在画布上按住拖动绘制（Shift 等比），单击默认大小，Esc / 右键取消");

  const drag = async () => {
    await page.mouse.move(start.x, start.y);
    await page.mouse.down();
    await page.mouse.move(start.x - 280, start.y - 160, { steps: 6 });
    await expect(page.locator(".wb-placement svg")).toBeVisible();
    await expect(hint).toHaveText("菱形（判断） · 280 × 160");
  };

  // First Escape mid-drag cancels the active drag but keeps shape mode armed.
  await drag();
  expect(await read()).toEqual({ revision: 1, elements: [] });
  await page.keyboard.press("Escape");
  await page.mouse.up();
  await expect(page.locator(".wb-placement")).toHaveCount(0);
  await expect(canvasEl).toHaveClass(/wb-cursor--shape/);
  await expect(hint).toHaveText("绘制「菱形（判断）」· 在画布上按住拖动绘制（Shift 等比），单击默认大小，Esc / 右键取消");

  // Right-click mid-drag cancels the active drag without opening the context menu and keeps tool armed.
  await drag();
  await page.mouse.down({ button: "right" });
  await page.mouse.up({ button: "right" });
  await page.mouse.up();
  await expect(page.locator(".wb-placement")).toHaveCount(0);
  await expect(ctxMenu).toHaveCount(0);
  await expect(canvasEl).toHaveClass(/wb-cursor--shape/);
  expect(await read()).toEqual({ revision: 1, elements: [] });

  // Second Escape while idle exits back to select.
  await page.keyboard.press("Escape");
  await expect(canvasEl).not.toHaveClass(/wb-cursor--shape/);
  await expect(hint).toHaveCount(0);

  // Idle right-click in shape mode also exits back to select without opening the context menu.
  await button(page, "图形 (S)").click();
  await button(page, "菱形（判断）").click();
  await expect(canvasEl).toHaveClass(/wb-cursor--shape/);
  await canvasEl.click({ button: "right", position: { x: 500, y: 300 } });
  await expect(canvasEl).not.toHaveClass(/wb-cursor--shape/);
  await expect(hint).toHaveCount(0);
  await expect(ctxMenu).toHaveCount(0);

  // Re-enter with S and complete the reverse drag.
  await page.keyboard.press("s");
  await expect(canvasEl).toHaveClass(/wb-cursor--shape/);
  await drag();
  await page.mouse.up();
  await expect(canvasEl).not.toHaveClass(/wb-cursor--shape/);
  await expect.poll(read).toMatchObject({ revision: 2, elements: [{
    typeId: "whiteboard.shape", attrs: { shape: "diamond" }, transform: { x: 670, y: 410, width: 280, height: 160 },
  }] });

  // Live Shift toggle during drag immediately updates preview dimensions and aspect ratio.
  await page.keyboard.press("o");
  await expect(canvasEl).toHaveClass(/wb-cursor--shape/);
  await page.mouse.move(area.x + 350, area.y + 210);
  await page.mouse.down();
  await page.mouse.move(area.x + 460, area.y + 280, { steps: 4 });
  await expect(hint).toHaveText("圆形 / 椭圆 · 110 × 70");
  await expect(page.locator(".wb-placement")).toHaveCSS("width", "110px");
  await expect(page.locator(".wb-placement")).toHaveCSS("height", "70px");
  await page.keyboard.down("Shift");
  await expect(hint).toHaveText("圆形 / 椭圆 · 110 × 110");
  await expect(page.locator(".wb-placement")).toHaveCSS("width", "110px");
  await expect(page.locator(".wb-placement")).toHaveCSS("height", "110px");
  await page.keyboard.up("Shift");
  await expect(hint).toHaveText("圆形 / 椭圆 · 110 × 70");
  await expect(page.locator(".wb-placement")).toHaveCSS("height", "70px");
  await page.keyboard.down("Shift");
  await expect(page.locator(".wb-placement")).toHaveCSS("height", "110px");
  await page.mouse.up();
  await page.keyboard.up("Shift");
  await expect.poll(async () => (await read()).elements[1]).toMatchObject({ attrs: { shape: "ellipse" }, transform: { width: 110, height: 110 } });

  // Choosing rectangle and clicking on canvas places default-sized rectangle and focuses inline text edit.
  await button(page, "图形 (S)").click();
  await button(page, "矩形").click();
  await expect(canvasEl).toHaveClass(/wb-cursor--shape/);
  await expect(hint).toContainText("绘制「矩形」");
  expect((await read()).revision).toBe(3);
  await canvasEl.click({ position: { x: 240, y: 480 } });
  await expect(page.getByRole("textbox", { name: "图形文字" })).toBeFocused();
  await page.getByRole("textbox", { name: "图形文字" }).blur();
  await expect.poll(async () => (await read()).revision).toBe(4);
  await expect.poll(async () => (await read()).elements[2]).toMatchObject({
    attrs: { shape: "rectangle" },
    transform: { width: 180, height: 110 },
  });
  await page.reload();
  await expect(canvasEl.locator(".wb-shape-box")).toHaveCount(3);
});

board("shape and sticker drops follow canvas zoom and pan, clicks and undo stay independent", async ({ page, board: { read } }) => {
  await button(page, "放大画布").click();
  const area = canvas(page);
  const box = (await area.boundingBox())!;
  await page.mouse.move(box.x + 670, box.y + 240);
  await page.mouse.wheel(0, 80);
  await expect(button(page, "画布缩放比例")).toContainText("115%");
  const drop = async (tool: string, label: string, x: number, y: number) => {
    await button(page, tool).click();
    await button(page, label).dragTo(area, { targetPosition: { x, y } });
    const el = area.locator("[data-element-id]").last();
    await expect.poll(async () => {
      const rect = await el.boundingBox();
      return rect ? Math.hypot(rect.x + rect.width / 2 - box.x - x, rect.y + rect.height / 2 - box.y - y) : Infinity;
    }).toBeLessThan(2);
  };
  await drop("图形 (S)", "五角星", 740, 520);
  await expect.poll(read).toMatchObject({ revision: 2, elements: [{ attrs: { shape: "star" } }] });
  await drop("贴纸与图标", "🎯", 960, 310);
  await expect.poll(async () => (await read()).elements[1]).toMatchObject({ typeId: "whiteboard.sticker", attrs: { emoji: "🎯" } });
  await button(page, "贴纸与图标").click();
  await button(page, "👍").click();
  await expect.poll(async () => (await read()).revision).toBe(4);
  await button(page, "撤销").click();
  await expect.poll(async () => (await read()).elements.map(e => e.attrs.emoji ?? e.attrs.shape)).toEqual(["star", "🎯"]);
  await button(page, "重做").click();
  await expect.poll(async () => (await read()).revision).toBe(6);
  const saved = await read();
  await page.reload();
  await expect(area.locator(".wb-sticker")).toHaveCount(2);
  expect(await read()).toEqual(saved);
});

board("clipboard PNG, object copy and cut, repeat paste and independent downloads preserve pixels", async ({ page, context, board: { read, id } }, info) => {
  await context.grantPermissions(["clipboard-read", "clipboard-write"]);
  await canvas(page).click({ position: { x: 730, y: 180 } });
  await pasteImage(page);
  const image = canvas(page).locator(".wb-image-card img");
  await expect(image).toHaveJSProperty("naturalWidth", 120);
  await expect.poll(read).toMatchObject({ revision: 2, elements: [{ typeId: "whiteboard.image", transform: { width: 120, height: 60 } }] });
  await page.keyboard.press("ControlOrMeta+c");
  await page.keyboard.press("ControlOrMeta+v");
  await expect.poll(async () => (await read()).revision).toBe(3);
  const [original, copied] = (await read()).elements;
  expect(copied.attrs.assetId).toBe(original.attrs.assetId);
  expect(copied.id).not.toBe(original.id);
  await page.keyboard.press("ControlOrMeta+x");
  await expect.poll(async () => (await read()).revision).toBe(4);
  await page.keyboard.press("ControlOrMeta+v");
  await expect.poll(async () => (await read()).revision).toBe(5);
  await pasteImage(page);
  await expect.poll(async () => (await read()).revision).toBe(6);
  const all = (await read()).elements;
  expect(all).toHaveLength(3);
  expect(all[2].attrs.assetId).not.toBe(original.attrs.assetId);
  await page.reload();
  await expect(image).toHaveCount(3);
  await expect(image.first()).toHaveAttribute("src", new RegExp(`/api/artifacts/${id}/assets/`));
  await expect(image.first()).toHaveJSProperty("naturalHeight", 60);
  for (const extension of ["svg", "html", "png"]) {
    await button(page, "文件菜单").click();
    const download = page.waitForEvent("download");
    await page.getByRole("menuitem", { name: new RegExp(`导出.*\\.${extension}\\)`) }).click();
    const file = await download;
    const bytes = await readFile(await file.path());
    if (extension !== "png") {
      expect(bytes.toString().match(/data:image\/png;base64,/g)).toHaveLength(3);
      expect(bytes.toString()).not.toContain("[图片]");
    } else {
      await file.saveAs(info.outputPath("board.png"));
      const colors = await page.evaluate(async base64 => {
        const pixel = async (url: string, x: number, y: number) => {
          const img = new Image();
          img.src = url;
          await img.decode();
          const c = document.createElement("canvas").getContext("2d")!;
          c.drawImage(img, x, y, 1, 1, 0, 0, 1, 1);
          return Array.from(c.getImageData(0, 0, 1, 1).data);
        };
        return [await pixel(document.querySelector<HTMLImageElement>(".wb-image-card img")!.src, 40, 20),
          await pixel("data:image/png;base64," + base64, 416, 336)];
      }, bytes.toString("base64"));
      expect(colors[1]).toEqual(colors[0]);
    }
  }
});

board("picker groups images into one undo and file drop recovers from failed upload", async ({ page, board: { read } }) => {
  const area = canvas(page);
  const box = (await area.boundingBox())!;
  const choose = async (names: string[]) => {
    const picker = page.waitForEvent("filechooser");
    await button(page, "插入图片 (I)").click();
    await (await picker).setFiles(names.map(name => ({ name, mimeType: "image/png", buffer: testImage })));
  };
  await choose(["first.png", "second.png"]);
  await expect.poll(read).toMatchObject({ revision: 2, elements: [
    { attrs: { alt: "first.png" } }, { attrs: { alt: "second.png" } },
  ] });
  await button(page, "撤销").click();
  await expect.poll(read).toEqual({ revision: 3, elements: [] });
  checkedControl("白板","主工具栏","插入图片 (I)");
  await page.route("**/artifacts/*/assets", route => route.fulfill({ status: 503, json: { error: "上传失败" } }), { times: 1 });
  await choose(["failed.png"]);
  await expect(page.getByText(/插入图片失败/)).toBeVisible();
  expect(await read()).toEqual({ revision: 3, elements: [] });
  const files = await page.evaluateHandle(async data => {
    const dt = new DataTransfer();
    const blob = await (await fetch("data:image/png;base64," + data)).blob();
    dt.items.add(new File([blob], "dropped.png", { type: "image/png" }));
    return dt;
  }, testImage.toString("base64"));
  await area.dispatchEvent("drop", { dataTransfer: files, clientX: box.x + 700, clientY: box.y + 300 });
  await expect.poll(read).toMatchObject({ revision: 4, elements: [
    { attrs: { alt: "dropped.png" }, transform: { x: 640, y: 270, width: 120, height: 60 } },
  ] });
});

board("editing text keeps native paste and a menu copy can be pasted by keyboard", async ({ page, context, board: { read } }) => {
  await context.grantPermissions(["clipboard-read", "clipboard-write"]);
  await button(page, "文本 (T)").click();
  await canvas(page).click();
  const editor = page.getByRole("textbox", { name: "白板文字" });
  await expect(editor).toBeFocused();
  await pasteImage(page);
  await page.evaluate(() => navigator.clipboard.writeText("讨论目标"));
  await page.keyboard.press("ControlOrMeta+v");
  await expect(editor).toHaveValue("讨论目标");
  await editor.blur();
  await expect.poll(async () => (await read()).elements.map(el => el.attrs.text)).toEqual(["讨论目标"]);
  await page.evaluate(() => navigator.clipboard.writeText("其他内容"));
  await canvas(page).locator("[data-element-id]").first().click({ button: "right" });
  await page.getByRole("menuitem", { name: /^复制\s*⌘C/ }).click();
  await expect.poll(() => page.evaluate(() => navigator.clipboard.readText())).toBe("讨论目标");
  await page.keyboard.press("ControlOrMeta+v");
  await expect.poll(async () => (await read()).elements.map(el => el.attrs.text)).toEqual(["讨论目标", "讨论目标"]);
});

board("eraser removes the entire targeted stroke and preserves a crossing highlighter", async ({ page, board: { read } }) => {
  const area = canvas(page);
  const box = (await area.boundingBox())!;
  const draw = async (mode: string, x: number, y: number, dx: number, dy: number) => {
    await button(page, "马克笔 (P)").click();
    await button(page, mode).click();
    await button(page, mode === "马克笔" ? "画笔颜色 #2458d3" : "画笔颜色 #f59f00").click();
    await expect(page.getByLabel("画笔设置")).toBeHidden();
    await page.mouse.move(box.x + x, box.y + y);
    await page.mouse.down();
    await page.mouse.move(box.x + x + dx, box.y + y + dy, { steps: 12 });
    await page.mouse.up();
  };
  await draw("马克笔", 400, 360, 600, 0);
  await expect.poll(async () => (await read()).revision).toBe(2);
  await draw("荧光笔", 650, 200, 0, 420);
  await expect.poll(async () => (await read()).revision).toBe(3);
  const strokes = (await read()).elements;
  expect(strokes.map(el => el.attrs)).toMatchObject([
    { tool: "pen", stroke: "#2458d3", opacity: 1 },
    { tool: "highlighter", stroke: "#f59f00", opacity: 0.38 },
  ]);
  await button(page, "橡皮擦 (E)").click();
  await page.mouse.click(box.x + 450, box.y + 360);
  await expect.poll(read).toEqual({ revision: 4, elements: [strokes[1]] });
  checkedControl("白板","主工具栏","橡皮擦 (E)");
  await button(page, "撤销").click();
  await expect.poll(read).toEqual({ revision: 5, elements: strokes });
  await button(page, "重做").click();
  await expect.poll(read).toEqual({ revision: 6, elements: [strokes[1]] });
  await page.reload();
  await expect(area.locator(".wb-path-group")).toHaveCount(1);
});

board("multi-selection aligns and distributes different widths in separate undoable transactions", async ({ page, board: { read } }) => {
  const area = canvas(page);
  const targets = [[280, 210, "矩形"], [560, 390, "五角星"], [1010, 510, "数据库"]] as const;
  for (const [i, [x, y, label]] of targets.entries()) {
    await button(page, "图形 (S)").click();
    await button(page, label).dragTo(area, { targetPosition: { x, y } });
    await expect.poll(async () => (await read()).revision).toBe(i + 2);
  }
  const start = (await read()).elements;
  await page.keyboard.press("ControlOrMeta+a");
  const bar = page.getByRole("toolbar", { name: "多选属性工具栏" });
  await bar.getByRole("button", { name: "顶端对齐" }).click();
  await expect.poll(async () => (await read()).revision).toBe(5);
  const aligned = (await read()).elements;
  expect(aligned.map(e => e.transform.y)).toEqual(start.map(() => start[0].transform.y));
  await bar.getByTitle("水平等距分布").click();
  await expect.poll(async () => (await read()).revision).toBe(6);
  const final = (await read()).elements;
  const [a, b, c] = final.map(e => e.transform);
  expect(a.x).toBe(start[0].transform.x);
  expect(c.x).toBe(start[2].transform.x);
  expect(b.x - a.x - a.width).toBe(c.x - b.x - b.width);
  await button(page, "撤销").click();
  await expect.poll(read).toEqual({ revision: 7, elements: aligned });
  await button(page, "撤销").click();
  await expect.poll(read).toEqual({ revision: 8, elements: start });
});

board("bound connector controls, movement and undo agree with the exported path", async ({ page, request, board: { id, read } }, info) => {
  const area = canvas(page);
  const box = (await area.boundingBox())!;
  async function drag(x: number, y: number, toX: number, toY: number) {
    await page.mouse.move(box.x + x, box.y + y);
    await page.mouse.down();
    await page.mouse.move(box.x + toX, box.y + toY, { steps: 8 });
    await page.mouse.up();
  }
  const saved = async (revision: number) => {
    await expect.poll(async () => (await read()).revision).toBe(revision);
    return (await read()).elements;
  };
  await page.keyboard.press("r");
  await drag(240, 240, 400, 340);
  await saved(2);
  await page.keyboard.press("r");
  await drag(780, 320, 940, 420);
  const [a, b] = await saved(3);
  await button(page, "连线 (L)").click();
  await page.getByRole("menuitem", { name: "直线箭头" }).click();
  await drag(320, 290, 860, 370);
  const link = (await saved(4))[2];
  expect(link).toMatchObject({ typeId: "whiteboard.connector", attrs: { fromElementId: a.id, toElementId: b.id, routing: "straight" } });
  const path = area.locator(".wb-connector-group > path").nth(1);
  await expect(path).toHaveAttribute("d", "M 400.0 290.0 L 780.0 370.0");
  const props = page.getByRole("toolbar", { name: "对象属性浮窗" });
  const set = async (name: string, value: string) => {
    await props.getByRole("combobox", { name, exact: true }).click();
    await page.getByRole("option", { name: value, exact: true }).click();
  };
  await set("连线类型", "折线");
  expect((await saved(5))[2].attrs.routing).toBe("elbow");
  await set("箭头样式", "双向箭头 ↔");
  expect((await saved(6))[2].attrs).toMatchObject({ startArrow: "arrow", endArrow: "arrow" });
  await props.getByLabel("连线标签").fill("待审批");
  expect((await saved(7))[2].attrs.label).toBe("待审批");
  await props.getByRole("button", { name: "互换起终点" }).click();
  expect((await saved(8))[2].attrs).toMatchObject({ fromElementId: b.id, toElementId: a.id });
  for (const action of ["连线类型","箭头样式","连线标签","互换起终点"]) checkedControl("白板","连线属性",action);
  await drag(860, 370, 960, 470);
  const moved = await saved(9);
  const expected = "M 880.0 470.0 L 640.0 470.0 L 640.0 290.0 L 400.0 290.0";
  await expect(path).toHaveAttribute("d", expected);
  await page.keyboard.press("Delete");
  expect((await saved(10)).map(el => el.id)).toEqual([a.id, link.id]);
  await button(page, "撤销").click();
  expect(await saved(11)).toEqual(moved);
  await page.reload();
  await expect(path).toHaveAttribute("d", expected);
  await expect(area.locator('marker[id$="-arrow-start"]')).toHaveAttribute("orient", "auto");
  await expect(path).toHaveAttribute("marker-start", /arrow-start/);
  await expect(path).toHaveAttribute("marker-end", /arrow-end/);
  await expect(area.locator(".wb-connector-group text")).toHaveText("待审批");
  await page.screenshot({ path: info.outputPath("connector.png") });
  for (const format of ["svg", "html"]) {
    const response = await request.get(`${base}/${id}/export/${format}`);
    expect(response.ok()).toBeTruthy();
    const exported = await response.text();
    expect(exported).toContain(`d="${expected}"`);
    expect(exported).toContain("待审批");
    expect(exported).toContain('marker-start="url(#wb-arrow-start)"');
    expect(exported).toContain('marker-end="url(#wb-arrow-end)"');
  }
});

board("copying a locked shape's style keeps the target geometry, text and lock independent", async ({ page, board: { read } }) => {
  const area = canvas(page);
  const add = async (shortcut: string, x: number, text: string) => {
    await page.keyboard.press(shortcut);
    await area.click({ position: { x, y: 320 } });
    const editor = page.getByRole("textbox", { name: "图形文字" });
    await editor.fill(text);
    await editor.blur();
    await expect.poll(async () => (await read()).elements.at(-1)?.attrs.text).toBe(text);
  };
  await add("r", 340, "样式来源");
  await button(page, "填充颜色").click();
  await page.getByRole("option", { name: "填充 #ffd6e7" }).click();
  await expect.poll(async () => (await read()).elements[0].attrs.fill).toBe("#ffd6e7");
  await button(page, "锁定").click();
  await expect.poll(async () => (await read()).elements[0].attrs.locked).toBe(true);
  await area.locator(".wb-shape-box").click({ button: "right" });
  await page.getByRole("menuitem", { name: "复制样式" }).click();
  await add("o", 800, "保留文字");
  const before = await read();
  const [source, target] = before.elements;
  expect(target.attrs.shape).toBe("ellipse");
  expect(target.attrs.fill).not.toBe(source.attrs.fill);
  await area.locator(".wb-shape-box").last().click({ button: "right" });
  await page.getByRole("menuitem", { name: "粘贴样式" }).click();
  await expect.poll(read).toEqual({ revision: before.revision + 1, elements: [
    source, { ...target, attrs: { ...target.attrs, fill: "#ffd6e7" } },
  ] });
  await button(page, "撤销").click();
  await expect.poll(read).toEqual({ revision: before.revision + 2, elements: before.elements });
  // The server revision can advance before the browser applies the undo response.
  await expect(button(page, "重做")).toBeEnabled();
  await expect(area.locator(".wb-shape-box").last().locator("[fill][stroke]").first()).toHaveAttribute("fill", String(target.attrs.fill));
  await page.keyboard.press("Control+Alt+v");
  await expect.poll(read).toMatchObject({ revision: before.revision + 3, elements: [
    source, { id: target.id, attrs: { shape: "ellipse", text: "保留文字", fill: "#ffd6e7" } },
  ] });
});

board("eraser sweeps whole strokes in one transaction, skips locked ink, frames, shapes and connectors", async ({ page, board: { read } }) => {
  const area = canvas(page);
  const box = (await area.boundingBox())!;
  const at = (x: number, y: number) => page.mouse.move(box.x + x, box.y + y);
  const draw = async (x: number, y: number, dx: number, dy: number) => {
    await at(x, y);
    await page.mouse.down();
    await page.mouse.move(box.x + x + dx, box.y + y + dy, { steps: 10 });
    await page.mouse.up();
  };
  await page.keyboard.press("f");
  await area.click({ position: { x: 620, y: 360 } });
  await page.keyboard.press("r");
  await area.click({ position: { x: 730, y: 300 } });
  await page.getByLabel("图形文字").blur();
  await page.keyboard.press("l");
  await draw(460, 260, 0, 260);
  await expect.poll(read).toMatchObject({ revision: 4 });
  const initial = await read();
  expect(initial.elements[2].attrs).toMatchObject({ fromElementId: null, toElementId: null });
  await page.keyboard.press("p");
  for (const x of [340, 580, 790]) await draw(x, 210, 0, 290);
  await expect.poll(read).toMatchObject({ revision: 7 });
  await page.keyboard.press("v");
  await area.click({ position: { x: 580, y: 460 } });
  await page.keyboard.press("ControlOrMeta+Shift+l");
  await expect.poll(read).toMatchObject({ revision: 8 });
  const withInk = await read();
  expect(withInk.elements[4].attrs.locked).toBeTruthy();
  await page.keyboard.press("e");
  await area.click({ position: { x: 730, y: 300 } });
  await area.click({ position: { x: 460, y: 352 } });
  await area.click({ position: { x: 278, y: 374 } });
  const sweep = async () => {
    await at(285, 418);
    await page.mouse.down();
    await at(892, 418);
    await expect(area.locator('.wb-path-group[opacity="0.16"]')).toHaveCount(2);
    expect(await read()).toEqual(withInk);
  };
  await sweep();
  await page.keyboard.press("Escape");
  await page.mouse.up();
  await expect(area.locator('.wb-path-group[opacity="0.16"]')).toHaveCount(0);
  await sweep();
  await page.mouse.up();
  await expect.poll(read).toEqual({ revision: 9, elements: [...initial.elements, withInk.elements[4]] });
  await button(page, "撤销").click();
  await expect.poll(read).toEqual({ ...withInk, revision: 10 });
});

board("clicking the crossing erases only the topmost ink, including at reduced zoom", async ({ page, board: { read } }) => {
  const area = canvas(page);
  const box = (await area.boundingBox())!;
  await page.keyboard.press("p");
  const x = box.x + box.width / 2, y = box.y + box.height / 2;
  for (const [dx, dy] of [[135, 0], [0, 135]]) {
    await page.mouse.move(x - dx, y - dy);
    await page.mouse.down();
    await page.mouse.move(x + dx, y + dy, { steps: 12 });
    await page.mouse.up();
  }
  await expect.poll(read).toMatchObject({ revision: 3 });
  const { elements } = await read();
  await button(page, "缩小画布").click();
  await button(page, "缩小画布").click();
  await page.keyboard.press("e");
  await page.mouse.click(x, y);
  await expect.poll(read).toEqual({ revision: 4, elements: [elements[0]] });
});

board("every shape switch, fill, outline and text swatch updates the selected object and the live rendering", async ({ page, board: { read } }) => {
  test.setTimeout(90_000);
  await page.keyboard.press("r");
  await canvas(page).click({ position: { x: 635, y: 315 } });
  await page.getByLabel("图形文字").fill("议题");
  await page.getByLabel("图形文字").blur();
  await expect.poll(read).toMatchObject({ revision: 3 });
  const id = (await read()).elements[0].id;
  const geometry = page.locator(".wb-node--shape .wb-shape-svg");
  const body = geometry.locator("[fill][stroke]").first();
  let version = 3;
  const check = async (patch: Record<string, unknown>) => {
    version++;
    await expect.poll(read).toMatchObject({ revision: version, elements: [{ id, attrs: { ...patch, text: "议题" } }] });
  };
  const paths = new Set<string>();
  for (const [label, kind] of [
    ["圆角矩形", "roundedRect"], ["圆形 / 椭圆", "ellipse"], ["菱形（判断）", "diamond"], ["三角形", "triangle"],
    ["平行四边形", "parallelogram"], ["六边形", "hexagon"], ["五角星", "star"], ["对话标注", "callout"],
    ["数据库", "cylinder"], ["云朵", "cloud"], ["粗箭头", "arrowRight"], ["矩形","rectangle"],
    ...diagramShapes.map(([kind,label])=>[label,kind]),
  ]) {
    await page.getByTitle("切换图形", { exact: true }).click();
    await page.getByRole("menuitem", { name: label, exact: true }).click();
    await check({ shape: kind });
    paths.add(await geometry.innerHTML());
    checkedControl("白板", "图形 · 切换图形", label);
  }
  expect(paths.size).toBe(52);
  checkedControl("白板","图形属性","切换图形");
  for (const [label, prefix, attr, count] of [
    ["填充颜色", "填充 ", "fill", 11], ["边框颜色", "描边 ", "stroke", 8], ["文字颜色", "文字颜色 ", "color", 8],
  ] as const) {
    await button(page, label).click();
    const swatches = page.getByRole("option", { name: new RegExp("^" + prefix) });
    const colors = await swatches.evaluateAll((nodes, pre) => nodes.map(el => el.getAttribute("aria-label")!.slice(pre.length)), prefix);
    expect(new Set(colors).size).toBe(count);
    // Start with a different value from the default, then test the original chip too.
    const current = (await read()).elements[0].attrs[attr];
    colors.sort((a, b) => Number(a === current) - Number(b === current));
    for (const [i, hex] of colors.entries()) {
      if (i) await button(page, label).click();
      await page.getByRole("option", { name: prefix + hex, exact: true }).click();
      await check({ [attr]: hex });
      if (attr === "color") {
        const rgb = hex.slice(1).match(/../g)!.map(component => parseInt(component, 16));
        await expect(page.locator(".wb-shape-box__text span")).toHaveCSS("color", "rgb(" + rgb.join(", ") + ")");
      } else await expect(body).toHaveAttribute(attr, hex === "transparent" ? "none" : hex);
      checkedControl("白板", attr === "stroke" ? "图形 · 边框/线条样式" : "图形 · " + label, prefix + hex);
    }
  }
  await button(page, "边框颜色").click();
  for (const width of [1, 2, 3, 5, 8]) {
    await button(page, width + "px").click();
    await check({ strokeWidth: width });
    await expect(body).toHaveAttribute("stroke-width", String(width));
    checkedControl("白板", "图形 · 边框/线条样式", width + "px");
  }
  for (const [name, strokeStyle, dash] of [["虚线", "dashed", "8 5"], ["点线", "dotted", "2.5 4.5"], ["实线", "solid", ""]]) {
    await button(page, name).click();
    await check({ strokeStyle });
    expect(await body.getAttribute("stroke-dasharray")).toEqual(dash || null);
    checkedControl("白板", "图形 · 边框/线条样式", name);
  }
  await page.keyboard.press("Escape");
  await button(page, "撤销").click();
  await expect.poll(read).toMatchObject({ revision: version + 1, elements: [{ id, attrs: { strokeStyle: "dotted" } }] });
  await page.reload();
  await expect(body).toHaveAttribute("stroke-dasharray", "2.5 4.5");
  for (const name of ["填充颜色","边框颜色","文字颜色"]) checkedControl("白板","图形属性",name);
});

board("each sticky color and all three sticker collections persist the item selected by its label", async ({ page, board: { read } }) => {
  test.setTimeout(90_000);
  const expected = [];
  for (const [label, fill] of [["暖黄", "#fff3a8"], ["樱花粉", "#ffd6e7"], ["薄荷绿", "#d3f9d8"], ["天空蓝", "#d0ebff"],
    ["淡紫", "#e5dbff"], ["蜜桃橙", "#ffe8cc"], ["纯白", "#ffffff"]]) {
    await button(page, "便签 (N)").click();
    await button(page, "便签颜色 " + label).click();
    await page.getByLabel("便签文字").blur();
    expected.push({ typeId: "whiteboard.sticky", attrs: { fill } });
    await expect.poll(async () => (await read()).revision).toBe(1 + expected.length);
  }
  await button(page, "贴纸与图标").click();
  const items = page.locator(".wb-sticker-grid button");
  const labels = await items.allTextContents();
  expect(new Set(labels).size).toBe(36);
  for (const [i, emoji] of labels.entries()) {
    if (i) await button(page, "贴纸与图标").click();
    await button(page, emoji).click();
    expected.push({ typeId: "whiteboard.sticker", attrs: { emoji } });
    await expect.poll(async () => (await read()).revision).toBe(1 + expected.length);
    await expect(page.locator(".wb-node--sticker").last()).toHaveText(emoji);
  }
  expect((await read()).elements).toMatchObject(expected);
  for (const name of ["暖黄", "樱花粉", "薄荷绿", "天空蓝", "淡紫", "蜜桃橙", "纯白"]) checkedControl("白板", "便签颜色", "便签颜色 " + name);
  for (const name of ["便签 (N)","贴纸与图标"]) checkedControl("白板","主工具栏",name);
  for (const emoji of labels) checkedControl("白板", "贴纸库", emoji);
  await page.reload();
  await expect(page.locator(".wb-node--sticker")).toHaveText(labels);
});
