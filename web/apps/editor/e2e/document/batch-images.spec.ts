import { test, expect, type Page } from "@playwright/test";
import { readFile } from "node:fs/promises";
import gifenc from "gifenc";
import { unzipSync } from "fflate";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture, openDocument } from "../support/fixtures.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";

const area = "转换与图片";
const labels = ["批量图片下载", "批量图片重命名", "批量图片加水印", "批量图片压缩"];
const modes = ["全部", "重命名", "水印", "压缩"];
const tab = (page: Page, name: string) => page.getByRole("tab", { name, exact: true }).click();
const button = (page: Page, name: string) =>
  page.locator(".doc-ribbon__card").getByRole("button", { name, exact: true });
const modal = (page: Page) => page.getByRole("dialog", { name: "批量处理图片" });

test("开始与效率工具可直接打开四种图片操作，空文档不能提交", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "空文档图片");
  try {
    await openDocument(page, fixture.artifactId);
    const dialog = modal(page);
    for (const source of ["开始", "效率工具"]) {
      await tab(page, source);
      for (const [index, label] of labels.entries()) {
        await button(page, "快捷工具").click();
        await page.getByRole("menuitem", { name: label, exact: true }).click();
        await expect(dialog.getByRole("button", { name: modes[index], exact: true })).toHaveAttribute(
          "aria-pressed",
          "true",
        );
        await expect(dialog.getByText("文档中还没有图片")).toBeVisible();
        await expect(dialog.getByText("批量下载图片")).toBeDisabled();
        await expect(dialog.getByText("批量替换原图")).toBeDisabled();
        await page.keyboard.press("Escape");
        await expect(dialog).toBeHidden();
        checkedControl("文档", source + " · 批量处理图片", label);
      }
    }
  } finally {
    await deleteFixture(request, fixture);
  }
});

test("同名图片批量下载、改名、水印、三档压缩，替换整批撤销及中途失败清理", async ({ page, request }, info) => {
  const fixture = await createDocumentFixture(request, "图片批处理");
  const base = "http://127.0.0.1:8788/api/artifacts/" + fixture.artifactId;
  const assets = async () =>
    (await (await request.get(base + "/assets")).json()).assets as { assetId: string; fileName: string }[];
  const read = async () => {
    const { artifact } = (await (await request.get(base + "/snapshot")).json()) as SnapshotEnvelope;
    if (artifact.payload.kind !== "document") throw Error("不是文档");
    const model = artifact.payload.data;
    const images = model.blocks.flatMap((b) => (b.data.type === "image" ? [b.data.data] : []));
    return { revision: artifact.revision, model, images };
  };
  const commit = async (action: () => Promise<unknown>) => {
    const before = await read();
    await action();
    await expect.poll(async () => (await read()).revision).toBe(before.revision + 1);
    return read();
  };
  const dialog = modal(page);
  const download = async () => {
    const waiting = page.waitForEvent("download");
    await dialog.getByText("批量下载图片").click();
    const zip = unzipSync(await readFile(await (await waiting).path()));
    await expect(dialog).toBeHidden();
    return zip;
  };
  const open = async (index: number) => {
    await tab(page, area);
    await button(page, labels[index]).click();
    await expect(dialog.getByRole("button", { name: modes[index], exact: true })).toHaveAttribute(
      "aria-pressed",
      "true",
    );
    await expect(dialog.getByLabel("全选图片")).toBeEnabled();
    await expect(dialog.getByText(/已选 2 项/)).toBeVisible();
  };
  try {
    await openDocument(page, fixture.artifactId);
    const buffer = Buffer.from(
      await page.evaluate(() => {
        const canvas = document.createElement("canvas");
        canvas.width = 600;
        canvas.height = 320;
        const ctx = canvas.getContext("2d")!;
        const gradient = ctx.createLinearGradient(0, 0, 600, 320);
        gradient.addColorStop(0, "#2d469c");
        gradient.addColorStop(1, "#26b1a1");
        ctx.fillStyle = gradient;
        ctx.fillRect(0, 0, 600, 320);
        ctx.fillStyle = "#fff";
        ctx.font = "bold 48px sans-serif";
        ctx.fillText("AgentBuff Office", 64, 170);
        return canvas.toDataURL().split(",")[1];
      }),
      "base64",
    );
    for (let n = 0; n < 2; n++)
      await commit(async () => {
        await page.locator(".block-row__content").first().click();
        await tab(page, "插入");
        const chooser = page.waitForEvent("filechooser");
        await button(page, "图片").click();
        await page.getByRole("menuitem", { name: "从本地上传图片", exact: true }).click();
        await (await chooser).setFiles({ name: "same.png", mimeType: "image/png", buffer });
      });
    const before = await read();
    expect(before.images).toHaveLength(2);
    await open(0);
    await dialog.getByText("列表视图").click();
    await dialog.getByLabel("全选图片").uncheck();
    await expect(dialog.getByText("批量下载图片")).toBeDisabled();
    await dialog.getByLabel("选择第 2 张图片").check();
    await expect(dialog.getByText(/已选 1 项/)).toBeVisible();
    await dialog.getByLabel("全选图片").check();
    const raw = await download();
    expect(Object.keys(raw)).toEqual(["same.png", "same_2.png"]);
    for (const file of Object.values(raw)) expect(buffer.equals(file)).toBe(true);
    checkedControl("文档", area, labels[0]);
    await open(1);
    await dialog.getByLabel("图片原名").uncheck();
    await dialog.getByLabel("自定义名称内容").fill("项目");
    await dialog.getByLabel("编号在最后面").check();
    await expect(dialog.getByText("项目_2", { exact: true })).toBeVisible();
    await info.attach("batch-images.png", { body: await page.screenshot(), contentType: "image/png" });
    const renamed = await download();
    expect(Object.keys(renamed)).toEqual(["项目_1.png", "项目_2.png"]);
    for (const file of Object.values(renamed)) expect(buffer.equals(file)).toBe(true);
    checkedControl("文档", area, labels[1]);
    for (const name of ["轻度", "中度", "重度"]) {
      await open(3);
      await dialog.getByLabel(name).check();
      const zip = await download();
      expect(Object.keys(zip)).toEqual(["same.webp", "same_2.webp"]);
      for (const file of Object.values(zip)) {
        expect(Buffer.from(file).toString("ascii", 8, 12)).toBe("WEBP");
        expect(file.length).toBeLessThan(buffer.length);
      }
    }
    checkedControl("文档", area, labels[3]);
    await open(2);
    await expect(dialog.getByText("批量替换原图")).toBeDisabled();
    await dialog.getByLabel("水印文字").fill("DRAFT");
    await dialog.getByLabel("斜向平铺").check();
    await dialog.getByText("预览", { exact: true }).click();
    const preview = dialog.getByRole("img", { name: "处理效果" });
    await expect.poll(() => preview.evaluate((el) => (el as HTMLImageElement).naturalWidth)).toBe(600);
    await dialog.getByText("下一张").click();
    await expect(dialog.getByText(/same_2.*2 \/ 2/)).toBeVisible();
    await expect(preview).toBeVisible();
    await info.attach("watermark.png", { body: await page.screenshot(), contentType: "image/png" });
    await page.keyboard.press("Escape");
    await expect(dialog.getByText("预览", { exact: true })).toBeVisible();
    const stamped = await download();
    expect(Object.keys(stamped)).toEqual(["same.png", "same_2.png"]);
    for (const file of Object.values(stamped)) expect(buffer.equals(file)).toBe(false);
    expect(await read()).toEqual(before);
    for (const index of [1, 2, 3]) {
      await open(index);
      if (index === 2) await dialog.getByLabel("水印文字").fill("内部");
      const after = await commit(() => dialog.getByText("批量替换原图").click());
      expect(after.images.map((i) => i.originalAssetId)).toEqual(before.images.map((i) => i.assetId));
      const metadata = await assets();
      for (const [n, image] of after.images.entries()) {
        expect(image.assetId).not.toBe(before.images[n].assetId);
        const name = metadata.find((item) => item.assetId === image.assetId)?.fileName;
        if (index === 1) expect(name).toMatch(/^[12]_same\.png$/);
        if (index === 3) expect(name).toMatch(/\.webp$/);
      }
      if (index === 1) {
        // Verify the stored filenames from a separate page before undoing.
        const reader = await page.context().newPage();
        try {
          await openDocument(reader, fixture.artifactId);
          await tab(reader, "审阅");
          await button(reader, "限制编辑").click();
          await reader.getByRole("dialog", { name:"限制编辑" }).getByRole("button", { name:"仅本窗口只读" }).click();
          await tab(reader, area);
          for (const label of ["简历助手","图片转文档"]) {
            const action = button(reader, label);
            await expect(action).toBeDisabled();
            await action.evaluate(el => (el as HTMLButtonElement).click());
            await expect(reader.getByRole("dialog")).toHaveCount(0);
            expect(await read()).toEqual(after);
          }
          await button(reader, labels[1]).click();
          const panel = modal(reader);
          await expect(panel.getByLabel("全选图片")).toBeEnabled();
          await expect(panel.locator(".doc-images__item [title]")).toHaveText(["1_1_same", "2_2_same"]);
          const replace = panel.getByText("批量替换原图");
          await expect(replace).toBeDisabled();
          await replace.evaluate(el => (el as HTMLButtonElement).click());
          await expect(panel.getByText("批量下载图片")).toBeEnabled();
          expect(await read()).toEqual(after);
        } finally {
          await reader.close();
        }
      }
      await tab(page, "开始");
      if (index !== 2) {
        expect((await commit(() => button(page, "撤销").click())).model).toEqual(before.model);
        continue;
      }
      // The server already committed undo, but the editor still has the old image IDs.
      let release!: () => void;
      const held = new Promise<void>(resolve => { release = resolve; });
      await page.route("**/api/artifacts/" + fixture.artifactId + "/transactions", async route => {
        const response = await route.fetch();
        await held;
        await route.fulfill({response});
      }, { times: 1 });
      try {
        expect((await commit(() => button(page, "撤销").click())).model).toEqual(before.model);
        await tab(page, area);
        for (const label of labels) {
          const action = button(page, label);
          await expect(action).toBeDisabled();
          await action.evaluate(el => (el as HTMLButtonElement).click());
          await expect(dialog).toBeHidden();
          checkedGuard("文档", area, label);
        }
        await tab(page,"效率工具");
        await button(page,"快捷工具").click();
        for (const label of labels) {
          const item = page.getByRole("menuitem", {name:label,exact:true});
          await expect(item).toBeDisabled();
          await item.evaluate(el => (el as HTMLButtonElement).click());
          await expect(dialog).toBeHidden();
        }
        await page.keyboard.press("Escape");
      } finally {
        release();
      }
      await tab(page, area);
      await expect(button(page,labels[3])).toBeEnabled();
    }
    checkedControl("文档", area, labels[2]);
    await open(1);
    const original = await read(),
      ids = await assets();
    let count = 0;
    await page.route("**/api/artifacts/" + fixture.artifactId + "/assets", (route) =>
      route.request().method() === "POST" && ++count === 2
        ? route.fulfill({ status: 400, json: { message: "模拟失败" } })
        : route.continue(),
    );
    await dialog.getByText("批量替换原图").click();
    await expect(dialog.getByRole("alert")).toContainText("本次替换未完成");
    expect(count).toBe(2);
    expect(await read()).toEqual(original);
    expect(await assets()).toEqual(ids);
  } finally {
    await deleteFixture(request, fixture);
  }
});

test("批量水印保留 GIF 两帧、时长、循环与每帧颜色，压缩不丢动画", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "动图水印");
  const gif = gifenc.GIFEncoder();
  const palette = [[255,0,0],[0,0,255]];
  for (const index of [0,1]) gif.writeFrame(new Uint8Array(160 * 96).fill(index), 160, 96, {
    palette, delay: index === 0 ? 120 : 240, repeat: 2,
  });
  gif.finish();
  try {
    await openDocument(page, fixture.artifactId);
    await page.locator(".block-row__content").first().click();
    await tab(page,"插入");
    const chooser = page.waitForEvent("filechooser");
    await button(page, "图片").click();
    await page.getByRole("menuitem", {name:"从本地上传图片",exact:true}).click();
    await (await chooser).setFiles({name:"animation.gif",mimeType:"image/gif",buffer:Buffer.from(gif.bytes())});
    await expect(page.locator(".block-editor__page img").first()).toBeVisible();
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    for (const index of [2,3]) {
      await tab(page, area);
      await button(page, labels[index]).click();
      const dialog = modal(page);
      if (index === 2) await dialog.getByLabel("水印文字").fill("Demo");
      const download = page.waitForEvent("download");
      await dialog.getByText("批量下载图片").click();
      const files = unzipSync(await readFile(await (await download).path()));
      const image = Object.values(files)[0]!;
      expect(Object.keys(files)[0]).toMatch(/\.gif$/);
      const result = await page.evaluate(async bytes => {
        const decoder = new ImageDecoder({data:Uint8Array.from(bytes),type:"image/gif"});
        await decoder.tracks.ready;
        const track = decoder.tracks.selectedTrack!;
        const samples = [];
        const canvas = document.createElement("canvas");
        canvas.width = 160; canvas.height = 96;
        const ctx = canvas.getContext("2d")!;
        for (let frameIndex = 0; frameIndex < track.frameCount; frameIndex++) {
          const {image} = await decoder.decode({frameIndex});
          ctx.drawImage(image,0,0);
          const data = ctx.getImageData(0,0,160,96).data;
          samples.push([image.duration, data[0] > data[2], data.some((v,i) => i%4 === 1 && v > 60)]);
          image.close();
        }
        const repeat = track.repetitionCount;
        decoder.close();
        return {repeat, samples};
      }, Array.from(image));
      expect(result).toEqual({repeat:2,samples:[[120000,true,index === 2],[240000,false,index === 2]]});
    }
  } finally { await deleteFixture(request, fixture); }
});
