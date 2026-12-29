import { expect, test } from "@playwright/test";
import { readFile } from "node:fs/promises";
import { crc32, deflateSync } from "node:zlib";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { unzipSync } from "fflate";
import { createDocumentFixture, deleteFixture, openDocument } from "../support/fixtures.js";

function word(n: number) {
  const b = Buffer.alloc(4);
  b.writeUInt32BE(n);
  return b;
}
function pngBlock(type: string, ...payload: Buffer[]) {
  const data = Buffer.concat([Buffer.from(type), ...payload]);
  return Buffer.concat([word(data.length - 4), data, word(crc32(data))]);
}

// Two full-size frames with a partially transparent corner that changes alpha.
function sample() {
  const size = Buffer.concat([word(160), word(96)]);
  const pixels = (pixel: number[]) => {
    const row = Buffer.concat([Buffer.from([0]), Buffer.alloc(160 * 4, Buffer.from(pixel))]);
    return deflateSync(Buffer.concat(Array(96).fill(row)), { level: 0 });
  };
  return Buffer.concat([
    Buffer.from("89504e470d0a1a0a", "hex"),
    pngBlock("IHDR", size, Buffer.from([8, 6, 0, 0, 0])),
    pngBlock("acTL", word(2), word(3)),
    pngBlock("fcTL", word(0), size, Buffer.alloc(8), Buffer.from([0, 9, 0, 100, 0, 0])),
    pngBlock("IDAT", pixels([255, 0, 0, 128])),
    pngBlock("fcTL", word(1), size, Buffer.alloc(8), Buffer.from([0, 14, 0, 100, 0, 0])),
    pngBlock("fdAT", word(2), pixels([0, 0, 255, 64])),
    pngBlock("IEND"),
  ]);
}

test("动态 PNG 逐帧加水印与压缩保留半透明、时长及有限循环", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "动态 PNG");
  try {
    await openDocument(page, fixture.artifactId);
    await page.locator(".block-row__content").first().click();
    const ribbon = page.locator(".doc-ribbon__card");
    await page.getByRole("tab", { name: "插入", exact: true }).click();
    const chooser = page.waitForEvent("filechooser");
    await ribbon.getByRole("button", { name: "图片", exact: true }).click();
    await page.getByRole("menuitem", { name: "从本地上传图片", exact: true }).click();
    const buffer = sample();
    await (await chooser).setFiles({ name: "animation.png", mimeType: "image/png", buffer });
    await expect(page.locator(".block-editor__page img").first()).toBeVisible();
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    const url = "/api/artifacts/" + fixture.artifactId;
    const persisted = async () => {
      const { artifact } = (await (await request.get(url + "/snapshot")).json()) as SnapshotEnvelope;
      if (artifact.payload.kind !== "document") throw new Error("预期文档");
      const image = artifact.payload.data.blocks.find(b => b.data.type === "image");
      if (image?.data.type !== "image") throw new Error("缺少动图");
      return { revision: artifact.revision, image: image.data.data };
    };
    const original = await persisted();
    let stamped: Uint8Array | undefined;
    for (const mark of [true, false]) {
      await page.getByRole("tab", { name: "转换与图片", exact: true }).click();
      await ribbon.getByRole("button", { name: mark ? "批量图片加水印" : "批量图片压缩" }).click();
      const dialog = page.getByRole("dialog", { name: "批量处理图片" });
      if (mark) await dialog.getByLabel("水印文字").fill("Demo");
      const download = page.waitForEvent("download");
      await dialog.getByText("批量下载图片").click();
      const files = unzipSync(await readFile(await (await download).path()));
      expect(Object.keys(files)[0]).toMatch(/\.png$/);
      const image = Object.values(files)[0]!;
      expect(image.length).toBeLessThan(buffer.length);
      if (mark) stamped = image;
      const result = await page.evaluate(async bytes => {
        const decoder = new ImageDecoder({ data: Uint8Array.from(bytes), type: "image/png" });
        await decoder.tracks.ready;
        const track = decoder.tracks.selectedTrack!;
        const samples = [];
        const canvas = document.createElement("canvas");
        canvas.width = 160;
        canvas.height = 96;
        const ctx = canvas.getContext("2d")!;
        for (let frameIndex = 0; frameIndex < track.frameCount; frameIndex++) {
          const { image } = await decoder.decode({ frameIndex });
          ctx.clearRect(0, 0, 160, 96);
          ctx.drawImage(image, 0, 0);
          const data = ctx.getImageData(0, 0, 160, 96).data;
          samples.push([image.duration, ...data.slice(0, 4), data.some((v, i) => i % 4 === 1 && v > 60)]);
          image.close();
        }
        const repeat = track.repetitionCount;
        decoder.close();
        return { repeat, samples };
      }, Array.from(image));
      expect(result).toEqual({ repeat: 2, samples: [[90000, 255, 0, 0, 128, mark], [140000, 0, 0, 255, 64, mark]] });
    }
    await page.getByRole("tab", { name: "转换与图片", exact: true }).click();
    await ribbon.getByRole("button", { name: "批量图片加水印" }).click();
    const panel = page.getByRole("dialog", { name: "批量处理图片" });
    await panel.getByLabel("水印文字").fill("Demo");
    await panel.getByText("批量替换原图").click();
    await expect.poll(async () => (await persisted()).revision).toBe(original.revision + 1);
    const updated = await persisted();
    expect(updated.image.originalAssetId).toBe(original.image.assetId);
    const stored = await request.get(url + "/assets/" + updated.image.assetId);
    expect(stored.ok()).toBeTruthy();
    expect((await stored.body()).equals(stamped!)).toBeTruthy();
    await page.getByRole("tab", { name: "开始", exact: true }).click();
    await ribbon.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(async () => (await persisted()).image).toEqual(original.image);
  } finally {
    await deleteFixture(request, fixture);
  }
});

test("超过帧数限制时提示并保留原动图和版本", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "动图限制");
  try {
    const size = Buffer.concat([word(2), word(2)]);
    const frame = deflateSync(Buffer.alloc(18));
    const frames = Array.from({ length: 241 }, (_, index) => [
      pngBlock("fcTL", word(index ? index * 2 - 1 : 0), size, Buffer.alloc(8), Buffer.from([0, 1, 0, 10, 0, 0])),
      index ? pngBlock("fdAT", word(index * 2), frame) : pngBlock("IDAT", frame),
    ]);
    const buffer = Buffer.concat([
      Buffer.from("89504e470d0a1a0a", "hex"),
      pngBlock("IHDR", size, Buffer.from([8, 6, 0, 0, 0])),
      pngBlock("acTL", word(frames.length), word(0)),
      ...frames.flat(),
      pngBlock("IEND"),
    ]);
    await openDocument(page, fixture.artifactId);
    await page.locator(".block-row__content").first().click();
    const ribbon = page.locator(".doc-ribbon__card");
    await page.getByRole("tab", { name: "插入", exact: true }).click();
    const chooser = page.waitForEvent("filechooser");
    await ribbon.getByRole("button", { name: "图片", exact: true }).click();
    await page.getByRole("menuitem", { name: "从本地上传图片", exact: true }).click();
    await (await chooser).setFiles({ name: "long.png", mimeType: "image/png", buffer });
    await expect(page.locator(".block-editor__page img").first()).toBeVisible();
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    const snapshot = async () => (await (await request.get("/api/artifacts/" + fixture.artifactId + "/snapshot")).json()).artifact;
    const initial = await snapshot();
    await page.getByRole("tab", { name: "转换与图片", exact: true }).click();
    await ribbon.getByRole("button", { name: "批量图片压缩" }).click();
    const panel = page.getByRole("dialog", { name: "批量处理图片" });
    await panel.getByText("批量替换原图").click();
    await expect(panel.getByRole("alert")).toContainText("动图超过 240 帧或累计 3200 万像素，已保留原图");
    expect(await snapshot()).toEqual(initial);
  } finally {
    await deleteFixture(request, fixture);
  }
});
