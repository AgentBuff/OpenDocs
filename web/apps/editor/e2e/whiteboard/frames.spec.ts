import { actorHeaders, actorSession, hasTestIdentities } from "../support/officeIdentity.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";
import { expect, test, type Page } from "@playwright/test";
import { readFile } from "node:fs/promises";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { deleteFixture } from "../support/fixtures.js";

const base = "http://127.0.0.1:8788/api/artifacts";
const board = test.extend<{ board: { id: string; read: () => Promise<{ revision: number; elements: import("@open-office/schema/artifact").SceneElement[] }> } }>({
  board: async ({ request, page }, use) => {
    const response = await request.post(base, { data: { kind: "whiteboard", title: "E2E 白板对象" } });
    expect(response.ok()).toBeTruthy();
    const { id } = await response.json();
    const read = async () => {
      const snapshot = await request.get(`${base}/${id}/snapshot`);
      const { artifact } = await snapshot.json() as SnapshotEnvelope;
      if (artifact.payload.kind !== "whiteboard") throw new Error("白板类型错误");
      return { revision: artifact.revision, elements: artifact.payload.data.elements };
    };
    try {
      await page.goto(`/?doc=${id}`);
      await expect(page.getByRole("button", { name: "一键插入流程图" })).toBeVisible();
      await use({ id, read });
    } finally {
      await deleteFixture(request, { artifactId: id, revision: 1 });
    }
  },
});
const canvas = (page: Page) => page.getByLabel("白板画布", { exact: true });
const button = (page: Page, name: string) => page.getByRole("button", { name, exact: true });

async function frameSettings(page: Page) {
  await button(page, "分区 (F)").click();
  await page.getByRole("menuitem", { name: "自定义尺寸…" }).click();
  const dialog = page.getByRole("dialog", { name: "自定义分区" });
  await expect(dialog).toBeVisible();
  return {
    width: dialog.getByLabel("宽度（像素）"), height: dialog.getByLabel("高度（像素）"),
    place: button(page, "在画布上放置"),
  };
}

board("custom frame validates dimensions, previews under zoom, cancels, renames and resizes", async ({ page, board: { read } }, info) => {
  await button(page, "放大画布").click();
  const area = canvas(page);
  const rect = (await area.boundingBox())!;
  for (const label of ["关闭","取消"]) {
    await frameSettings(page);
    const dialog = page.getByRole("dialog", { name: "自定义分区" });
    await dialog.getByRole("button", { name: label, exact: true }).click();
    await expect(dialog).toBeHidden();
    expect((await read()).revision).toBe(1);
    checkedControl("白板","自定义分区",label);
  }
  const { width, height, place } = await frameSettings(page);
  await width.fill("0");
  await expect(place).toBeDisabled();
  await width.fill("480");
  await height.fill("265.1");
  await expect(place).toBeDisabled();
  await height.fill("260");
  await page.screenshot({ path: info.outputPath("frame-settings.png") });
  await place.click();
  await page.mouse.move(rect.x + 482, rect.y + 322);
  const preview = page.locator(".wb-frame-preview");
  await expect(preview).toBeVisible();
  const box = (await preview.boundingBox())!;
  expect(box.width).toBeCloseTo(480 * 1.15, 0);
  expect(box.height).toBeCloseTo(260 * 1.15, 0);
  await page.keyboard.press("Escape");
  await expect(preview).toHaveCount(0);
  expect(await read()).toEqual({ revision: 1, elements: [] });
  await frameSettings(page);
  await expect(width).toHaveValue("480");
  await place.click();
  await area.click({ position: { x: 482, y: 322 } });
  await expect.poll(read).toMatchObject({ revision: 2, elements: [{ typeId: "whiteboard.frame", transform: { width: 480, height: 260 } }] });
  for (const label of ["宽度（像素）","高度（像素）","在画布上放置"]) checkedControl("白板","自定义分区",label);
  checkedControl("白板","分区尺寸","自定义尺寸…");
  checkedControl("白板","主工具栏","分区 (F)");
  const frame = page.locator(".wb-node--frame");
  const placed = (await frame.boundingBox())!;
  expect(placed.x).toBeCloseTo(box.x, 0);
  expect(placed.y).toBeCloseTo(box.y, 0);
  await frame.locator(".wb-frame__label").dblclick();
  await page.getByLabel("分区标题").fill("用户访谈");
  await page.getByLabel("分区标题").press("Enter");
  await expect.poll(read).toMatchObject({ revision: 3, elements: [{ attrs: { title: "用户访谈" } }] });
  const east = (await frame.locator(".wb-handle--e").boundingBox())!;
  await page.mouse.move(east.x + 4, east.y + 4);
  await page.mouse.down();
  await page.mouse.move(east.x + 119, east.y + 4, { steps: 8 });
  await page.mouse.up();
  await expect.poll(read).toMatchObject({ revision: 4, elements: [{ transform: { width: 580, height: 260 } }] });
  await button(page, "撤销").click();
  await expect.poll(read).toMatchObject({ revision: 5, elements: [{ transform: { width: 480, height: 260 } }] });
  await page.reload();
  await expect(page.getByText("用户访谈", { exact: true })).toBeVisible();
});

board("frame PNG exports the selected viewport of the synced version from both menus", async ({ page, board: { read } }, info) => {
  const area = canvas(page);
  await page.keyboard.press("r");
  await area.click({ position: { x: 410, y: 274 } });
  await page.getByLabel("图形文字").blur();
  await button(page, "填充颜色").click();
  await page.getByRole("option", { name: "填充 #2458d3" }).click();
  await expect.poll(read).toMatchObject({ revision: 3 });
  const { width, height, place } = await frameSettings(page);
  await width.fill("400");
  await height.fill("220");
  await place.click();
  await area.click({ position: { x: 410, y: 274 } });
  await expect.poll(read).toMatchObject({ revision: 4 });
  await button(page, "填充颜色").click();
  await page.getByRole("option", { name: "填充 #ffd6e7" }).click();
  await expect.poll(read).toMatchObject({ revision: 5 });
  await page.keyboard.press("o");
  await area.click({ position: { x: 1000, y: 355 } });
  await page.getByLabel("图形文字").blur();
  await expect.poll(read).toMatchObject({ revision: 6 });
  const label = page.locator(".wb-frame__label");
  await label.dblclick();
  await page.getByLabel("分区标题").fill("方案预览");
  await page.getByLabel("分区标题").press("Enter");
  await expect.poll(read).toMatchObject({ revision: 7 });
  await button(page, "放大画布").click();
  for (const via of ["context", "toolbar"]) {
    if (via === "context") await label.click({ button: "right" });
    const pending = page.waitForEvent("download");
    const response = page.waitForResponse(r => r.url().includes("/export/svg?version=7"));
    await page.getByRole(via === "context" ? "menuitem" : "button", { name: "生成分区图片" }).click();
    expect((await response).status()).toBe(200);
    const saved = await pending;
    expect(saved.suggestedFilename()).toBe("方案预览.png");
    await saved.saveAs(info.outputPath(via + ".png"));
    const pixels = await page.evaluate(async data => {
      const img = new Image();
      img.src = "data:image/png;base64," + data;
      await img.decode();
      const canvas = document.createElement("canvas");
      canvas.width = img.naturalWidth;
      canvas.height = img.naturalHeight;
      const ctx = canvas.getContext("2d")!;
      ctx.drawImage(img, 0, 0);
      const pixel = (x: number, y: number) => [...ctx.getImageData(x, y, 1, 1).data];
      return [canvas.width, canvas.height, pixel(26, 26), pixel(200, 110)];
    }, (await readFile(await saved.path())).toString("base64"));
    expect(pixels).toEqual([400, 220, [255, 214, 231, 255], [36, 88, 211, 255]]);
    checkedControl("白板", via === "context" ? "分区右键" : "分区属性", "生成分区图片");
  }
  expect((await read()).revision).toBe(7);
});

async function placeFrame(page: Page, x: number, y: number, width = 440, height = 300) {
  const form = await frameSettings(page);
  await form.width.fill(String(width));
  await form.height.fill(String(height));
  await form.place.click();
  await canvas(page).click({ position: { x, y } });
}
async function shape(page: Page, x: number, y: number, name = "") {
  await page.keyboard.press("r");
  await canvas(page).click({ position: { x, y } });
  const editor = page.getByLabel("图形文字");
  if (name) await editor.fill(name);
  await editor.blur();
}
async function drag(page: Page, x: number, y: number, dx: number, dy: number) {
  await page.mouse.move(x, y);
  await page.mouse.down();
  await page.mouse.move(x + dx, y + dy, { steps: 10 });
  await page.mouse.up();
}

board("frame movement carries complete objects and free lines once through preview, undo and refresh", async ({ page, board: { read } }) => {
  await shape(page, 410, 310);
  await shape(page, 628, 310);
  const area = (await canvas(page).boundingBox())!;
  await page.keyboard.press("l");
  await drag(page, area.x + 260, area.y + 412, 200, 16);
  await placeFrame(page, 410, 310);
  await expect.poll(read).toMatchObject({ revision: 5 });
  const original = await read();
  const [inside, crossing, line, frame] = original.elements;
  expect(line.typeId).toBe("whiteboard.connector");
  expect(frame.typeId).toBe("whiteboard.frame");
  const label = (await page.locator(".wb-frame__label").boundingBox())!;
  const object = page.locator(`[data-element-id="${inside.id}"]`);
  const old = (await object.boundingBox())!;
  await page.mouse.move(label.x + 10, label.y + 6);
  await page.mouse.down();
  await page.mouse.move(label.x + 82, label.y + 50, { steps: 8 });
  await expect.poll(async () => (await object.boundingBox())?.x).toBe(old.x + 72);
  expect(await read()).toEqual(original);
  await page.mouse.up();
  const expected = (dx: number, dy: number) => original.elements.map(el => el === crossing ? el : {
    ...el, transform: { ...el.transform, x: el.transform.x + dx, y: el.transform.y + dy },
    attrs: el === line ? { ...el.attrs, x1: Number(el.attrs.x1) + dx, y1: Number(el.attrs.y1) + dy,
      x2: Number(el.attrs.x2) + dx, y2: Number(el.attrs.y2) + dy } : el.attrs,
  });
  await expect.poll(read).toEqual({ revision: 6, elements: expected(72, 44) });
  await page.keyboard.press("Shift+ArrowDown");
  await expect.poll(read).toEqual({ revision: 7, elements: expected(72, 60) });
  await button(page, "撤销").click();
  await expect.poll(read).toEqual({ revision: 8, elements: expected(72, 44) });
  await button(page, "重做").click();
  await expect.poll(read).toEqual({ revision: 9, elements: expected(72, 60) });
  await page.reload();
  await expect(object).toBeVisible();
  expect((await object.boundingBox())!.y).toBe(old.y + 60);
  await page.locator(".wb-frame__label").click();
  await page.keyboard.press("Delete");
  await expect.poll(read).toEqual({ revision: 10, elements: expected(72, 60).slice(0, 3) });
});

board("frame copy preserves internal bindings, locks block partial moves and cuts", async ({ page, board: { read } }) => {
  await shape(page, 330, 320);
  await shape(page, 620, 320);
  const area = (await canvas(page).boundingBox())!;
  await page.keyboard.press("l");
  await drag(page, area.x + 330, area.y + 320, 290, 0);
  await placeFrame(page, 475, 320, 580);
  await expect.poll(read).toMatchObject({ revision: 5 });
  const original = await read();
  expect(original.elements[2].attrs).toMatchObject({ fromElementId: original.elements[0].id, toElementId: original.elements[1].id });
  await page.keyboard.press("ControlOrMeta+d");
  await expect.poll(read).toMatchObject({ revision: 6 });
  const copied = await read();
  expect(copied.elements).toHaveLength(8);
  const [a, b, line, frame] = copied.elements.slice(4);
  expect(line.attrs).toMatchObject({ fromElementId: a.id, toElementId: b.id });
  expect(frame.transform.x).toBeGreaterThan(original.elements[3].transform.x + 580);
  expect(a.transform.x - frame.transform.x).toBe(original.elements[0].transform.x - original.elements[3].transform.x);
  await page.locator(`[data-element-id="${a.id}"]`).click();
  await page.keyboard.press("ControlOrMeta+Shift+l");
  await expect.poll(read).toMatchObject({ revision: 7 });
  const locked = await read();
  expect(locked.elements[4].attrs.locked).toBe(true);
  await expect(page.getByText("已同步 · revision 7", { exact: true })).toBeVisible();
  const label = page.locator(`[data-element-id="${frame.id}"] .wb-frame__label`);
  await label.click();
  await page.keyboard.press("ArrowRight");
  await page.keyboard.press("ControlOrMeta+x");
  await label.click({ button: "right" });
  await expect(page.getByRole("menuitem", { name: /剪切/ })).toBeDisabled();
  await page.keyboard.press("Escape");
  expect(await read()).toEqual(locked);
  await button(page, "撤销").click();
  await expect.poll(read).toEqual({ revision: 8, elements: copied.elements });
  // The snapshot can be visible to another client before this editor receives the undo response.
  await expect(page.getByText("已同步 · revision 8", { exact: true })).toBeVisible();
  await label.click({ button: "right" });
  await expect(page.getByRole("menuitem", { name: /剪切/ })).toBeEnabled();
  await page.keyboard.press("Escape");
  await label.click();
  await page.keyboard.press("ControlOrMeta+x");
  await expect.poll(read).toEqual({ revision: 9, elements: original.elements });
  await expect(page.getByText("已同步 · revision 9", { exact: true })).toBeVisible();
  await page.keyboard.press("ControlOrMeta+v");
  await expect.poll(async () => (await read()).elements.length).toBe(8);
  expect((await read()).revision).toBe(10);
});

board("presenting clips the viewport, supports keyboard, swipe and autoplay and restores the exact editing view", async ({ page, board: { read } }, info) => {
  await shape(page, 352, 342, "调研问题");
  await shape(page, 944, 342, "执行计划");
  await placeFrame(page, 352, 342);
  await placeFrame(page, 944, 342, 460, 220);
  await expect.poll(read).toMatchObject({ revision: 7 });
  await button(page, "放大画布").click();
  const before = await read();
  const original = await page.locator(".wb-scene").getAttribute("style");
  await page.getByTitle("从本分区演示").click();
  const controls = page.getByRole("region", { name: "分区演示控制栏" });
  await expect(controls).toContainText("2 / 2 · 分区 2");
  await expect(button(page, "下一分区 →")).toBeDisabled();
  await expect(canvas(page)).toHaveCount(0);
  const clip = page.locator(".wb-stage-clip");
  const viewport = (await clip.boundingBox())!;
  expect(viewport.width / viewport.height).toBeCloseTo(460 / 220, 2);
  const center = { x: viewport.x + viewport.width / 2, y: viewport.y + viewport.height / 2 };
  await expect(page.getByText("调研问题", { exact: true })).not.toBeInViewport();
  await expect(page.getByText("执行计划", { exact: true })).toBeInViewport();
  await page.mouse.dblclick(center.x, center.y);
  await page.keyboard.press("Delete");
  await page.keyboard.press("ControlOrMeta+z");
  await page.mouse.wheel(0, -240);
  await expect(page.getByRole("textbox")).toHaveCount(0);
  expect(await clip.boundingBox()).toEqual(viewport);
  await page.keyboard.press("Home");
  await expect(controls).toContainText("1 / 2 · 分区 1");
  await expect(page.getByText("调研问题", { exact: true })).toBeInViewport();
  await page.setViewportSize({ width: 880, height: 640 });
  await expect.poll(async () => (await clip.boundingBox())!.width).toBeLessThanOrEqual(880);
  await page.screenshot({ path: info.outputPath("presentation.png") });
  await drag(page, 460, 272, -116, 5);
  await expect(controls).toContainText("2 / 2");
  await page.keyboard.press("PageUp");
  await expect(controls).toContainText("1 / 2");
  await page.keyboard.press("Space");
  await expect(controls).toContainText("2 / 2");
  await button(page, "▶ 自动轮播").click();
  await expect(controls).toContainText("1 / 2");
  await button(page, "⏸ 停止轮播").click();
  await page.keyboard.press("Escape");
  await expect(controls).toHaveCount(0);
  await expect(page.locator(".wb-node--frame.is-selected")).toHaveText("分区 2");
  expect(await page.locator(".wb-scene").getAttribute("style")).toEqual(original);
  expect(await read()).toEqual(before);
});

board("the drawer and a shared viewer can present without creating a revision", async ({ page, browser, request, board: { id, read } }) => {
  await button(page, "分区演示").click();
  const drawer = page.getByRole("complementary", { name: "分区管理" });
  await expect(drawer.getByRole("button", { name: "▶ 分区演示" })).toBeDisabled();
  await drawer.getByRole("button", { name: "＋ 新建分区" }).click();
  await expect.poll(read).toMatchObject({ revision: 2 });
  await drawer.getByRole("button", { name: "▶ 分区演示" }).click();
  await expect(button(page, "▶ 自动轮播")).toBeDisabled();
  await button(page, "退出演示 (Esc)").click();
  if (hasTestIdentities) {
    expect((await request.put(base + "/" + id + "/collaborators/frame-reader", { data: { role: "viewer" } })).ok()).toBeTruthy();
    const viewer = await browser.newPage(actorSession(actorHeaders("frame-reader")));
    try {
      await viewer.goto("/?doc=" + id + "&shared=1");
      await button(viewer, "分区演示").click();
      await expect(viewer.getByRole("region", { name: "分区演示控制栏" })).toContainText("1 / 1");
      await viewer.keyboard.press("Escape");
      await expect(viewer.getByRole("main", { name: "只读白板" })).toBeVisible();
      await expect(viewer.locator(".wb-dock")).toHaveCount(0);
    } finally { await viewer.close(); }
  }
  expect((await read()).revision).toBe(2);
});

board("frame management orders only frames across intervening content and persists playback order", async ({ page, board: { read } }) => {
  // This test requires the two frames to be separated by a shape in the snapshot.
  const synced = (revision: number) => expect(page.getByText("已同步 · revision " + revision, { exact: true })).toBeVisible();
  await placeFrame(page, 340, 310);
  await synced(2);
  await shape(page, 340, 310);
  await synced(3);
  await placeFrame(page, 902, 435);
  await synced(4);
  await shape(page, 902, 435);
  await synced(5);
  const prior = await read();
  expect(prior.revision).toBe(5);
  expect(prior.elements.map(item => item.typeId)).toEqual(["whiteboard.frame", "whiteboard.shape", "whiteboard.frame", "whiteboard.shape"]);
  const [f1, s1, f2, s2] = prior.elements;
  await button(page, "分区管理").click();
  await expect(button(page, "上移第 1 个分区")).toBeDisabled();
  await expect(button(page, "下移第 2 个分区")).toBeDisabled();
  await button(page, "上移第 2 个分区").click();
  const after = { revision: 6, elements: [f2, f1, s1, s2] };
  await expect.poll(read).toEqual(after);
  await button(page, "关闭分区管理").click();
  await button(page, "撤销").click();
  await expect.poll(read).toEqual({ ...prior, revision: 7 });
  await button(page, "重做").click();
  await expect.poll(read).toEqual({ ...after, revision: 8 });
  await page.reload();
  await expect(page.locator(".wb-frame__label")).toHaveCount(2);
  await button(page, "分区演示").click();
  await expect(page.getByRole("region", { name: "分区演示控制栏" })).toContainText("1 / 2 · 分区 2");
  await button(page, "下一分区 →").click();
  await expect(page.getByRole("region", { name: "分区演示控制栏" })).toContainText("2 / 2 · 分区 1");
  await page.keyboard.press("Escape");
  await page.locator(".wb-frame__label").first().click();
  await page.locator(".wb-frame__label").last().click({ modifiers: ["Shift"] });
  await button(page, "顶端对齐").click();
  const moved = (item: typeof f2) => ({ ...item, transform: { ...item.transform, y: item.transform.y - 125 } });
  await expect.poll(read).toEqual({ revision: 9, elements: [moved(f2), f1, s1, moved(s2)] });
});

board("the flowchart template presents intact and can be duplicated as a self-contained scene", async ({ page, board: { read } }, info) => {
  await button(page, "一键插入流程图").click();
  await expect.poll(read).toMatchObject({ revision: 2 });
  const template = await read();
  await button(page, "分区演示").click();
  await expect(page.getByText("提交需求", { exact: true })).toBeInViewport();
  await expect(page.getByText("上线验收", { exact: true })).toBeInViewport();
  await expect(page.locator(".wb-connector-group")).toHaveCount(4);
  await page.screenshot({ path: info.outputPath("flowchart.png") });
  await page.keyboard.press("Escape");
  await page.keyboard.press("ControlOrMeta+d");
  await expect.poll(read).toMatchObject({ revision: 3 });
  const elements = (await read()).elements;
  expect(elements).toHaveLength(template.elements.length * 2);
  const copies = elements.slice(template.elements.length);
  const ids = new Set(copies.map(el => el.id));
  for (const link of copies.filter(el => el.typeId === "whiteboard.connector")) {
    expect(ids.has(String(link.attrs.fromElementId))).toBeTruthy();
    expect(ids.has(String(link.attrs.toElementId))).toBeTruthy();
  }
  await button(page, "撤销").click();
  await expect.poll(read).toEqual({ ...template, revision: 4 });
});

board("all six preset sizes create matching frames and a single undo removes the last one", async ({ page, board: { read } }) => {
  const sizes = [[880, 560], [1280, 720], [1024, 768], [800, 800], [595, 842], [360, 640]];
  for (const [i, [width, height]] of sizes.entries()) {
    await button(page, "分区 (F)").click();
    const choice = page.getByRole("menuitem", { name: new RegExp(width + "×" + height) });
    const title = await choice.innerText();
    await choice.click();
    await expect.poll(read).toMatchObject({ revision: 2 + i });
    const frame = (await read()).elements[i];
    expect(frame).toMatchObject({ typeId: "whiteboard.frame", transform: { width, height } });
    const node = page.locator(`[data-element-id="${frame.id}"]`);
    await expect(node).toHaveCSS("width", width + "px");
    await expect(node).toHaveCSS("height", height + "px");
    checkedControl("白板", "分区尺寸", title);
  }
  const all = await read();
  await button(page, "撤销").click();
  await expect.poll(read).toEqual({ revision: 8, elements: all.elements.slice(0, -1) });
  await page.reload();
  await expect(page.locator(".wb-frame")).toHaveCount(5);
});

board("minimum-size frame keeps its selected border in the editor and all four PNG edges", async ({ page, board: { read } }) => {
  await placeFrame(page, 620, 330, 48, 32);
  await button(page, "边框颜色").click();
  await page.getByRole("option", { name: "描边 #2458d3" }).click();
  await button(page, "边框颜色").click();
  for (const [i, width] of [1, 2, 3, 5, 8].entries()) {
    await button(page, width + "px").click();
    await expect.poll(read).toMatchObject({ revision: 4 + i, elements: [{ attrs: { strokeWidth: width } }] });
    await expect(page.locator(".wb-frame")).toHaveCSS("border-top-width", width + "px");
    checkedControl("白板", "分区 · 边框/线条样式", width + "px");
  }
  await page.keyboard.press("Escape");
  await expect(page.locator(".wb-frame")).toHaveCSS("width", "48px");
  await expect(page.locator(".wb-frame")).toHaveCSS("height", "32px");
  const pending = page.waitForEvent("download");
  await button(page, "生成分区图片").click();
  const file = await pending;
  const pixels = await page.evaluate(async data => {
    const img = new Image();
    img.src = "data:image/png;base64," + data;
    await img.decode();
    const canvas = document.createElement("canvas");
    canvas.width = img.naturalWidth;
    canvas.height = img.naturalHeight;
    const ctx = canvas.getContext("2d")!;
    ctx.drawImage(img, 0, 0);
    return [canvas.width, canvas.height, ...[[6, 16], [41, 16], [24, 6], [24, 25], [24, 16]].map(([x, y]) =>
      [...ctx.getImageData(x, y, 1, 1).data])];
  }, (await readFile(await file.path())).toString("base64"));
  expect(pixels).toEqual([48, 32, ...Array(4).fill([36, 88, 211, 255]), [255, 255, 255, 255]]);
  await page.reload();
  await expect(page.locator(".wb-frame")).toHaveCSS("border-top-width", "8px");
});

board("all frame fill and stroke colors affect the visible frame, presentation and committed snapshot", async ({ page, board: { read } }) => {
  await placeFrame(page, 560, 342);
  await expect.poll(read).toMatchObject({ revision: 2 });
  let version = 2;
  const frame = page.locator(".wb-frame");
  for (const [label, prefix, key, property, count] of [
    ["填充颜色", "填充 ", "fill", "background-color", 11], ["边框颜色", "描边 ", "stroke", "border-top-color", 8],
  ] as const) {
    await button(page, label).click();
    const options = page.getByRole("option", { name: new RegExp("^" + prefix) });
    const colors = await options.evaluateAll((nodes, pre) => nodes.map(el => el.getAttribute("aria-label")!.slice(pre.length)), prefix);
    expect(new Set(colors).size).toBe(count);
    for (const [i, hex] of colors.entries()) {
      if (i) await button(page, label).click();
      await page.getByRole("option", { name: prefix + hex, exact: true }).click();
      await expect.poll(read).toMatchObject({ revision: ++version, elements: [{ attrs: { [key]: hex } }] });
      const css = hex === "transparent" ? "rgba(0, 0, 0, 0)"
        : "rgb(" + hex.slice(1).match(/../g)!.map(component => parseInt(component, 16)).join(", ") + ")";
      await expect(frame).toHaveCSS(property, css);
      checkedControl("白板", key === "fill" ? "分区 · 填充颜色" : "分区 · 边框/线条样式", prefix + hex);
    }
    checkedControl("白板", "分区属性", label);
  }
  const styles = () => frame.evaluate(el => [getComputedStyle(el).backgroundColor, getComputedStyle(el).borderTopColor]);
  const before = await styles();
  await page.getByTitle("从本分区演示").click();
  await expect(page.getByRole("region", { name: "分区演示控制栏" })).toBeVisible();
  expect(await styles()).toEqual(before);
  checkedControl("白板", "分区属性", "从本分区演示");
  await page.keyboard.press("Escape");
  expect((await read()).revision).toBe(version);
});

board("分区管理从空白到三页，检查定位、顺序、轮播边界和退出", async ({ page, board: { read } }) => {
  const drawer = page.getByRole("complementary", {name:"分区管理"});
  const controls = page.getByRole("region", {name:"分区演示控制栏"});
  const empty = "分区管理（空白）", single = "分区管理（单分区）", pair = "分区管理（双分区）";
  const one = "演示控制栏（单分区）", first = "演示控制栏（首页）", last = "演示控制栏（末页轮播）";
  const active = async (area: string, label: string, check: () => Promise<unknown>) => {
    await button(page,label).click();
    await check();
    checkedControl("白板",area,label);
  };
  const guard = async (area: string, ...labels: string[]) => {
    const before = await read();
    for (const label of labels) {
      const action = button(page,label);
      await expect(action).toBeDisabled();
      await action.evaluate(node => (node as HTMLButtonElement).click());
      await expect(action).toBeDisabled();
      checkedGuard("白板",area,label);
    }
    expect(await read()).toEqual(before);
  };
  const reopen = async (area: string) => {
    await active(area,"关闭分区管理",() => expect(drawer).toBeHidden());
    await button(page,"分区管理").click();
    await expect(drawer).toBeVisible();
  };
  const add = (area: string, count: number) => active(area,"＋ 新建分区",() =>
    expect.poll(async () => (await read()).elements.length).toBe(count));
  const locate = async (area: string, index: number) => {
    const name = "分区 " + index;
    await button(page,"放大画布").click();
    const scene = page.locator(".wb-scene");
    const before = await scene.getAttribute("style");
    await active(area, "定位第 " + index + " 个分区「" + name + "」", async () => {
      await expect(page.locator(".wb-node--frame.is-selected")).toHaveText(name);
      await expect(scene).not.toHaveAttribute("style",before!);
    });
  };
  const play = (area: string, count: number) => active(area,"▶ 分区演示",() => expect(controls).toContainText("1 / " + count));
  const exit = (area: string) => active(area,"退出演示 (Esc)",() => expect(controls).toBeHidden());
  await active("顶栏","分区演示",() => expect(drawer).toBeVisible());
  await guard(empty,"▶ 分区演示");
  await reopen(empty);
  await add(empty,1);
  await guard(single,"上移第 1 个分区","下移第 1 个分区");
  await reopen(single);
  await locate(single,1);
  await play(single,1);
  await guard(one,"← 上一分区","下一分区 →","▶ 自动轮播");
  await exit(one);
  await button(page,"分区管理").click();
  await add(single,2);
  const before = await read();
  const [a,b] = before.elements;
  expect(b.transform.x).toBeGreaterThan(a.transform.x+a.transform.width);
  await expect(page.locator('[data-element-id="'+b.id+'"]')).toBeInViewport();
  await guard(pair,"上移第 1 个分区","下移第 2 个分区");
  await reopen(pair);
  await locate(pair,1);
  await locate(pair,2);
  await active(pair,"下移第 1 个分区",() => expect.poll(async () => (await read()).elements).toEqual([b,a]));
  await button(page,"撤销").click();
  await expect.poll(async () => (await read()).elements).toEqual([a,b]);
  await active(pair,"上移第 2 个分区",() => expect.poll(async () => (await read()).elements).toEqual([b,a]));
  await play(pair,2);
  await guard(first,"← 上一分区");
  await active(first,"下一分区 →",() => expect(controls).toContainText("2 / 2 · 分区 1"));
  await button(page,"▶ 自动轮播").click();
  await guard(last,"下一分区 →");
  await active(last,"⏸ 停止轮播",() => expect(button(page,"▶ 自动轮播")).toHaveAttribute("aria-pressed","false"));
  await button(page,"▶ 自动轮播").click();
  await active(last,"← 上一分区",() => expect(controls).toContainText("1 / 2 · 分区 2"));
  await button(page,"⏸ 停止轮播").click();
  await active(first,"▶ 自动轮播",() => expect(controls).toContainText("2 / 2 · 分区 1"));
  await exit(last);
  await button(page,"分区演示").click();
  await expect(controls).toContainText("1 / 2");
  await exit(first);
  expect((await read()).revision).toBe(before.revision + 3);
  await button(page,"分区管理").click();
  await add(pair,3);
  const c = (await read()).elements[2];
  expect(c.transform.x).toBeGreaterThan(b.transform.x + b.transform.width);
});
