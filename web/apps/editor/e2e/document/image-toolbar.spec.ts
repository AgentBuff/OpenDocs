import { expect, test as base, type Page } from "@playwright/test";
import { readFile } from "node:fs/promises";
import type { ImageBlock, SnapshotEnvelope } from "@open-office/schema/artifact";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";
import { createDocumentFixture, deleteFixture, openDocument } from "../support/fixtures.js";
import { blockMenuTrigger } from "../support/selectors.js";

const area = "图片选中浮栏";
const mark = (label: string) => checkedControl("文档", area, label);
const cropArea = area + " · 裁剪控制栏";
const markCrop = (label: string) => checkedControl("文档", cropArea, label);
const button = (page: Page, name: string) => page.getByRole("button", { name, exact: true });
const picture = (page: Page) => page.locator(".block-image");
const test = base.extend<{ image: {
  id: string; bytes: Buffer; read: () => Promise<{ revision: number; data: ImageBlock | null }>;
  next: () => Promise<ImageBlock>;
} }>({
  image: async ({ page, request }, use) => {
    const fixture = await createDocumentFixture(request, "E2E 图片浮栏");
    const id = fixture.artifactId;
    try {
      const read = async () => {
        const response = await request.get("http://127.0.0.1:8788/api/artifacts/" + id + "/snapshot");
        const { artifact } = await response.json() as SnapshotEnvelope;
        if (artifact.payload.kind !== "document") throw new Error("文档类型错误");
        const block = artifact.payload.data.blocks.find(b => b.data.type === "image");
        return { revision: artifact.revision, data: block?.data.type === "image" ? block.data.data : null };
      };
      let revision = fixture.revision;
      const next = async () => {
        await expect.poll(async () => (await read()).revision).toBe(++revision);
        const data = (await read()).data;
        if (!data) throw new Error("没有找到图片");
        return data;
      };
      await openDocument(page, id);
      // Use a real screenshot as the PNG fixture so the WebP conversion must decode a raster source.
      const bytes = await page.screenshot({ clip: { x: 0, y: 0, width: 600, height: 300 } });
      await blockMenuTrigger(page, "插入块").click();
      const popup = page.getByRole("menu", { name: "块菜单" });
      await popup.getByRole("menuitem", { name: "图片", exact: true }).click();
      await popup.getByLabel("在此处上传图片", { exact: true }).setInputFiles({
        name: "工具栏截图.png", mimeType: "image/png", buffer: bytes,
      });
      await next();
      await expect(picture(page).locator("img")).toBeVisible();
      await picture(page).click();
      await use({ id, bytes, read, next });
    } finally { await deleteFixture(request, fixture); }
  },
});

test("裁剪与翻转独立持久化，恢复原图同时恢复宽高，重复确认不写版本", async ({ page, image: { read, next } }) => {
  const frame = page.locator(".block-image__frame");
  const initial = await read();
  const size = (await frame.boundingBox())!;
  const restore = button(page, "恢复原图");
  await expect(restore).toBeDisabled();
  await restore.evaluate(el => (el as HTMLButtonElement).click());
  expect(await read()).toEqual(initial);
  checkedGuard("文档", area, "恢复原图");
  const crop = button(page, "裁剪图片");
  await crop.click();
  const panel = page.getByRole("dialog", { name: "裁剪控制栏" });
  const action = (name: string) => panel.getByRole("button", { name, exact: true }).click();
  const selection = page.locator(".block-image__crop-selection");
  const expectRatio = async (ratio: number) => {
    const bounds = (await selection.boundingBox())!;
    expect(bounds.width / bounds.height).toBeCloseTo(ratio, 2);
  };
  const reset = panel.getByRole("button", { name: "重置", exact: true });
  await expect(reset).toBeDisabled();
  await reset.evaluate(el => (el as HTMLButtonElement).click());
  await expectRatio(2);
  checkedGuard("文档", cropArea, "重置");
  await action("4:3");
  await expectRatio(4 / 3);
  markCrop("4:3");
  await action("重置");
  await expect(button(page, "重置")).toBeDisabled();
  await expectRatio(2);
  markCrop("重置");
  await action("16:9");
  await expectRatio(16 / 9);
  markCrop("16:9");
  await action("取消");
  await expect(panel).toBeHidden();
  expect(await read()).toEqual(initial);
  markCrop("取消");
  await crop.click();
  await action("完成裁剪");
  expect(await read()).toEqual(initial);
  await crop.click();
  await action("1:1");
  await action("完成裁剪");
  const cropped = await next();
  expect(cropped.size.width).toBe(cropped.size.height);
  expect(cropped.transform.crop.left).toBeCloseTo(0.25, 2);
  expect(cropped.transform.crop.right).toBeCloseTo(0.25, 2);
  await expect.poll(async () => (await frame.boundingBox())!.width).toBeCloseTo(size.height, 0);
  mark("裁剪图片");
  markCrop("1:1");
  markCrop("完成裁剪");
  await button(page, "翻转图片").click();
  await button(page, "水平翻转").click();
  expect((await next()).transform).toEqual({ ...cropped.transform, flipHorizontal: true });
  await button(page, "垂直翻转").click();
  const flipped = await next();
  expect(flipped.transform).toEqual({ ...cropped.transform, flipHorizontal: true, flipVertical: true });
  await page.reload();
  await expect(picture(page).locator("img")).toHaveCSS("transform", "matrix(-1, 0, 0, -1, 0, 0)");
  await picture(page).click();
  mark("翻转图片");
  for (const direction of ["水平翻转", "垂直翻转"]) checkedControl("文档", area + " · 翻转图片", direction);
  await restore.click();
  const restored = await next();
  expect(restored.assetId).toBe(initial.data?.assetId);
  expect(restored.transform).toEqual(initial.data?.transform);
  await expect.poll(async () => (await frame.boundingBox())!.width).toBeCloseTo(size.width, 0);
  expect((await frame.boundingBox())!.height).toBeCloseTo(size.height, 0);
  await expect(restore).toBeDisabled();
  await button(page, "撤销").click();
  expect(await next()).toEqual(flipped);
  mark("恢复原图");
});

test("下载逐字节回读，压缩替换为更小的 WebP，重开后可找回原件并撤销删除", async ({ page, image: { bytes, read, next } }) => {
  const download = async () => {
    const event = page.waitForEvent("download");
    await button(page, "下载图片").click();
    return readFile(await (await event).path());
  };
  const initial = await read();
  expect((await download()).equals(bytes)).toBe(true);
  expect(await read()).toEqual(initial);
  mark("下载图片");
  await button(page, "压缩图片").click();
  const compressed = await next();
  expect(compressed.assetId).not.toBe(initial.data!.assetId);
  expect(compressed.originalAssetId).toBe(initial.data!.assetId);
  await page.reload();
  await picture(page).click();
  const result = await download();
  expect(result.subarray(8, 12).toString()).toBe("WEBP");
  expect(result.length).toBeLessThan(bytes.length);
  expect(await picture(page).locator("img").evaluate((el: HTMLImageElement) => [el.naturalWidth, el.naturalHeight])).toEqual([600, 300]);
  mark("压缩图片");
  await button(page, "恢复原图").click();
  expect(await next()).toEqual(initial.data);
  await expect(button(page, "恢复原图")).toBeDisabled();
  expect((await download()).equals(bytes)).toBe(true);
  const restored = await read();
  await button(page, "删除图片").click();
  await expect.poll(read).toEqual({ revision: restored.revision + 1, data: null });
  await expect(picture(page)).toHaveCount(0);
  await button(page, "撤销").click();
  await expect.poll(read).toEqual({ revision: restored.revision + 2, data: initial.data });
  await expect(picture(page).locator("img")).toBeVisible();
  mark("删除图片");
});

test("压缩上传期间删除图片，迟到结果清理资源且不复活对象", async ({ page, image: { id, read } }) => {
  const initial = await read();
  let release!: () => void;
  const gate = new Promise<void>(resolve => { release = resolve; });
  const path = "**/artifacts/" + id + "/assets";
  await page.route(path, async route => {
    if (route.request().method() === "POST") await gate;
    await route.continue();
  });
  const uploading = page.waitForRequest(req => req.url().endsWith(id + "/assets") && req.method() === "POST");
  const removed = page.waitForResponse(res => res.url().includes(id + "/assets/") && res.request().method() === "DELETE");
  try {
    await button(page, "压缩图片").click();
    await uploading;
    await button(page, "删除图片").click();
    await expect.poll(read).toEqual({ revision: initial.revision + 1, data: null });
  } finally { release(); }
  expect((await removed).ok()).toBe(true);
  expect(await read()).toEqual({ revision: initial.revision + 1, data: null });
  await button(page, "撤销").click();
  await expect.poll(read).toEqual({ revision: initial.revision + 2, data: initial.data });
});


test("切回自由裁剪后，八个手柄各自只移动对应的边，取消不写版本", async ({ page, image: { read } }) => {
  const initial = await read();
  await button(page, "裁剪图片").click();
  const selection = page.locator(".block-image__crop-selection");
  for (const edge of ["n", "e", "s", "w", "nw", "ne", "se", "sw"]) {
    await button(page, "1:1").click();
    await button(page, "自由").click();
    const before = (await selection.boundingBox())!;
    const handle = selection.locator(".block-image__crop-handle--" + edge);
    const box = (await handle.boundingBox())!;
    const x = box.x + box.width / 2, y = box.y + box.height / 2;
    const dx = edge.includes("w") ? 24 : edge.includes("e") ? -24 : 0;
    const dy = edge.includes("n") ? 16 : edge.includes("s") ? -16 : 0;
    await page.mouse.move(x, y);
    await page.mouse.down();
    await page.mouse.move(x + dx, y + dy, { steps: 4 });
    await page.mouse.up();
    const after = (await selection.boundingBox())!;
    expect(after.x, edge).toBeCloseTo(before.x + Math.max(0, dx), 0);
    expect(after.y, edge).toBeCloseTo(before.y + Math.max(0, dy), 0);
    expect(after.width, edge).toBeCloseTo(before.width - Math.abs(dx), 0);
    expect(after.height, edge).toBeCloseTo(before.height - Math.abs(dy), 0);
    checkedControl("文档", area + " · 裁剪手柄", (await handle.getAttribute("aria-label"))!);
    await button(page, "重置").click();
  }
  await button(page, "取消").click();
  expect(await read()).toEqual(initial);
  markCrop("自由");
});

test("80% 下移动及八向缩放按原尺寸落盘，固定对边，点击手柄不写入", async ({ page, image: { read, next } }) => {
  const initial = await read();
  await button(page, "缩小页面").click();
  await button(page, "缩小页面").click();
  const frame = picture(page).locator(".block-image__frame");
  // A portrait A4 text column is narrower than this screenshot. Verify its
  // proportional fit before testing absolute pixel deltas on a wider page.
  const portrait = (await frame.boundingBox())!;
  expect(portrait.width).toBeLessThan(480);
  expect(portrait.width / portrait.height).toBeCloseTo(2, 2);
  expect(await read()).toEqual(initial);
  await page.getByRole("tab", { name: "页面", exact: true }).click();
  await page.locator(".doc-ribbon__card").getByRole("button", { name: "页面方向", exact: true }).click();
  await page.getByRole("menuitem", { name: "横向", exact: true }).click();
  expect(await next()).toEqual(initial.data);
  await page.getByRole("tab", { name: "开始", exact: true }).click();
  await expect.poll(async () => (await frame.boundingBox())!.width).toBeCloseTo(480, 0);
  await picture(page).click();
  const drag = async (x: number, y: number, dx: number, dy: number) => {
    await page.mouse.move(x, y);
    await page.mouse.down();
    await page.mouse.move(x + dx, y + dy, { steps: 5 });
    await page.mouse.up();
  };
  const box = (await frame.boundingBox())!;
  await drag(box.x + 80, box.y + 80, 8, 16);
  const moved = await next();
  expect(moved.placement).toEqual({ offsetX: 10, offsetY: 20 });
  expect(moved.size).toEqual(initial.data?.size);
  for (const edge of ["nw", "n", "ne", "e", "se", "s", "sw", "w"]) {
    const handle = page.locator(".block-image__resize-handle--" + edge);
    const bounds = (await frame.boundingBox())!;
    const west = edge.includes("w"), north = edge.includes("n");
    const horizontal = west || edge.includes("e"), vertical = north || edge.includes("s");
    const x = bounds.x + (horizontal ? west ? 2 : bounds.width - 2 : bounds.width / 2);
    const y = bounds.y + (vertical ? north ? 2 : bounds.height - 2 : bounds.height / 2);
    const label = (await handle.getAttribute("aria-label"))!;
    const before = await read();
    await page.mouse.click(x, y);
    expect(await read()).toEqual(before);
    await drag(x, y, horizontal ? west ? 32 : -32 : 0, vertical ? north ? 16 : -16 : 0);
    const resized = await next();
    expect(resized.size).toMatchObject({ width: horizontal ? 560 : 600, height: vertical ? 280 : 300 });
    expect(resized.placement).toEqual({ offsetX: west ? 50 : 10, offsetY: north ? 40 : 20 });
    const after = (await frame.boundingBox())!;
    expect(after.x + (west ? after.width : 0)).toBeCloseTo(bounds.x + (west ? bounds.width : 0), 0);
    expect(after.y + (north ? after.height : 0)).toBeCloseTo(bounds.y + (north ? bounds.height : 0), 0);
    await button(page, "撤销").click();
    expect(await next()).toEqual(moved);
    await picture(page).click();
    checkedControl("文档", area + " · 尺寸手柄", label);
  }
  await page.reload();
  await expect(picture(page).locator("img")).toBeVisible();
  expect((await read()).data).toEqual(moved);
});
