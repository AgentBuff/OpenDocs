import { expect, test, type Page, type APIRequestContext } from "@playwright/test";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { readFile } from "node:fs/promises";
import jsQR from "jsqr";
import { createDocumentFixture, deleteFixture, openDocument, waitForPersistedText } from "../support/fixtures.js";
import { checkedControl } from "../support/toolbarChecks.js";

const tab = (p: Page, name: string) => p.getByRole("tab", { name, exact: true }).click();
const button = (p: Page, name: string) => p.locator(".doc-ribbon__card").getByRole("button", { name, exact: true });
const menu = (p: Page, name: string) => p.getByRole("menuitem", { name, exact: true });
const text = "北京 上海 北京 上海 北京 设计 体验 体验";
const qrText = "https://example.org/测试?q=AgentBuff";
async function setup(page: Page, request: APIRequestContext, id: string) {
  const base = "http://127.0.0.1:8788/api/artifacts/" + id;
  const read = async () => {
    const { artifact } = (await (await request.get(base + "/snapshot")).json()) as SnapshotEnvelope;
    if (artifact.payload.kind !== "document") throw Error("文档缺失");
    return { revision: artifact.revision, model: artifact.payload.data };
  };
  await openDocument(page, id);
  await page.locator(".block-row__content").first().click();
  await page.keyboard.insertText(text);
  await waitForPersistedText(request, id, text);
  const before = await read();
  const open = async (area: string, name: string) => {
    await tab(page, area);
    await button(page, "插件").click();
    await menu(page, name).click();
    const dialog = page.getByRole("dialog", { name, exact: true });
    await expect(dialog).toBeVisible();
    return dialog;
  };
  return { open, base, before, read };
}
function silentAudio() {
  const wav = Buffer.alloc(16044, 0);
  wav.write("RIFF");
  wav.writeUInt32LE(wav.length - 8, 4);
  wav.write("WAVEfmt ", 8);
  wav.writeUInt32LE(16, 16);
  wav.writeUInt16LE(1, 20);
  wav.writeUInt16LE(1, 22);
  wav.writeUInt32LE(8000, 24);
  wav.writeUInt32LE(16000, 28);
  wav.writeUInt16LE(2, 32);
  wav.writeUInt16LE(16, 34);
  wav.write("data", 36);
  wav.writeUInt32LE(16000, 40);
  return wav;
}
const images = new Map([
  ["词云助手", [960, 600]],
  ["表情贴纸", [400, 400]],
  ["二维码", [720, 720]],
  ["弹幕动图", [600, 128]],
  ["制作证件照", [295, 413]],
  ["数据图表", [960, 600]],
]);
for (const area of ["开始", "效率工具"]) {
  const mark = (label: string) => checkedControl("文档", area === "开始" ? "插件" : "效率工具 · 插件", label);
  for (const name of [...images.keys(), "电子合同", "简历优化", "简历分析匹配", "本地音频"]) {
    test(area + "插件 · " + name + "预览、保存、重开和单步撤销", async ({ page, request }, info) => {
      const doc = await createDocumentFixture(request, "插件回归");
      try {
        const { open, before, read, base } = await setup(page, request, doc.artifactId);
        const modal = await open(area, name);
        const input = (label: string) => modal.getByLabel(label, { exact: true });
        const apply = modal.getByRole("button", { name: "插入文档" });
        const generate = modal.getByRole("button", { name: name === "本地音频" ? "试听" : "生成预览" });
        await expect(apply).toBeDisabled();
        if (name === "二维码") await input("网址或文本").fill(qrText);
        if (name === "表情贴纸") {
          await input("搜索表情").fill("加油");
          await modal.getByRole("button", { name: "加油" }).click();
          await input("贴纸文字").fill("继续加油");
        }
        if (name === "词云助手") await expect(input("词云文本")).toHaveValue(text);
        if (name === "制作证件照") {
          const png = await page.evaluate(() => {
            const c = document.createElement("canvas");
            c.width = 480;
            c.height = 640;
            const ctx = c.getContext("2d")!;
            ctx.fillStyle = "white";
            ctx.fillRect(0, 0, 480, 640);
            ctx.fillStyle = "black";
            ctx.fillRect(150, 140, 180, 330);
            return c.toDataURL().split(",")[1];
          });
          await input("选择照片").setInputFiles({
            name: "image.png",
            mimeType: "image/png",
            buffer: Buffer.from(png, "base64"),
          });
          await modal.getByLabel("底色").selectOption("#438edb");
          await input("换底容差").press("ArrowRight");
        }
        if (name === "弹幕动图") await input("滚动文字").fill("协作进行中");
        if (name === "数据图表") {
          await input("图表标题").fill("季度销售额");
          await input("图表数据").fill("一月\t42\n二月\t73\n三月\t51");
          if (area === "效率工具") await modal.getByLabel("图表类型").selectOption("环形图");
        }
        if (name === "电子合同") {
          await input("合同标题").fill("测试合同");
          await input("甲方").fill("样本甲");
          await input("乙方").fill("样本乙");
          await input("合同正文").fill("第一段\n第二段");
        }
        if (name === "简历优化") await input("简历文本").fill(" * 本人负责   排版  ");
        if (name === "简历分析匹配") {
          await input("简历文本").fill("React Rust");
          await input("岗位要求").fill("React Go");
        }
        if (name === "本地音频")
          await input("选择音频").setInputFiles({ name: "sample.wav", mimeType: "audio/wav", buffer: silentAudio() });
        await generate.click();
        await expect(apply).toBeEnabled();
        expect(await read()).toEqual(before);
        if (name === "词云助手") await expect(modal.locator(".plugin-result")).toContainText("北京 × 3");
        if (area === "开始" && ["数据图表", "电子合同", "词云助手"].includes(name))
          await info.attach(
            (name === "数据图表" ? "plugin-chart" : name === "电子合同" ? "plugin-contract" : "plugin-cloud") + ".png",
            { body: await page.screenshot({ animations: "disabled" }), contentType: "image/png" },
          );
        let bytes: Buffer | undefined;
        if (images.has(name)) {
          const [download] = await Promise.all([
            page.waitForEvent("download"),
            modal.getByRole("link", { name: /下载/ }).click(),
          ]);
          bytes = await readFile(await download.path());
          expect(bytes.length).toBeGreaterThan(400);
          if (name === "弹幕动图") expect(bytes.toString("latin1").split("\x21\xf9\x04").length).toBeGreaterThan(20);
        }
        await apply.click();
        await expect(modal).toBeHidden();
        await expect.poll(async () => (await read()).revision).toBe(before.revision + 1);
        await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
        await page.reload();
        await expect(page.locator(".block-row__content").first()).toHaveText(text);
        const model = (await read()).model;
        expect(model.blocks[0]).toEqual(before.model.blocks[0]);
        const inserted = model.blocks[1];
        if (images.has(name)) {
          if (inserted.data.type !== "image") throw Error("未保存图片");
          const saved = await (await request.get(base + "/assets/" + inserted.data.data.assetId)).body();
          expect(saved.equals(bytes!)).toBe(true);
          const img = page.locator(".block-image__content").first();
          await expect(img).toBeVisible();
          const actual = await img.evaluate(async (el: HTMLImageElement) => {
            await el.decode();
            return [el.naturalWidth, el.naturalHeight];
          });
          expect(actual).toEqual(images.get(name));
          if (name === "二维码" || name === "制作证件照") {
            const px = await img.evaluate((el: HTMLImageElement) => {
              const c = document.createElement("canvas");
              c.width = c.height = 300;
              const ctx = c.getContext("2d")!;
              ctx.drawImage(el, 0, 0, 300, 300);
              return [...ctx.getImageData(0, 0, 300, 300).data];
            });
            if (name === "二维码") expect(jsQR(Uint8ClampedArray.from(px), 300, 300)?.data).toBe(qrText);
            else {
              expect(px.slice(0, 3)).toEqual([67, 142, 219]);
              expect(px.slice(180600, 180603)).toEqual([0, 0, 0]);
            }
          }
        } else if (name === "电子合同") {
          expect(model.blocks.slice(1, 6).map((b) => b.content?.text)).toEqual([
            "测试合同",
            "甲方：样本甲",
            "乙方：样本乙",
            "第一段",
            "第二段",
          ]);
          expect(model.blocks.slice(-2).map((b) => b.data)).toMatchObject(
            ["样本甲", "样本乙"].map((signer) => ({
              type: "extension",
              data: { typeId: "oo.signature", raw: { signer, strokes: [] } },
            })),
          );
          await expect(page.locator(".block-signature")).toHaveCount(2);
        } else if (name === "简历优化") expect(inserted.content?.text).toBe("• 负责排版");
        else if (name === "简历分析匹配")
          expect(model.blocks.slice(1).map((b) => b.content?.text)).toEqual([
            "岗位关键词覆盖率 50%（1/2）",
            "已出现：React",
            "未出现：Go",
          ]);
        else {
          expect(inserted.data).toMatchObject({ type: "attachment", data: { fileName: "sample.wav" } });
          const audio = page.locator(".block-attachment audio");
          await expect(audio).toBeVisible();
          const seconds = await audio.evaluate(async (el: HTMLAudioElement) => {
            el.muted = true;
            await el.play();
            el.pause();
            return el.duration;
          });
          expect(seconds).toBeCloseTo(1);
        }
        await tab(page, "开始");
        await button(page, "撤销").click();
        await expect.poll(async () => (await read()).revision).toBe(before.revision + 2);
        expect((await read()).model).toEqual(before.model);
        mark(name);
      } finally {
        await deleteFixture(request, doc);
      }
    });
  }
  test(area + "插件管理、跨栏偏好和获取更多", async ({ page, request }, info) => {
    const doc = await createDocumentFixture(request, "插件管理");
    try {
      const { open, read, before } = await setup(page, request, doc.artifactId);
      const modal = await open(area, "管理插件");
      const hide = modal.getByRole("switch", { name: "词云助手" });
      await hide.click();
      await expect(hide).toHaveAttribute("aria-checked", "false");
      await page.keyboard.press("Escape");
      await page.reload();
      const other = area === "开始" ? "效率工具" : "开始";
      await tab(page, other);
      await button(page, "插件").click();
      await expect(menu(page, "管理插件")).toBeVisible();
      await expect(menu(page, "词云助手")).toHaveCount(0);
      await page.keyboard.press("Escape");
      const all = await open(area, "获取更多");
      if (area === "开始")
        await info.attach("plugin-library.png", {
          body: await page.screenshot({ animations: "disabled" }),
          contentType: "image/png",
        });
      await all.getByRole("searchbox").fill("词频");
      await all.getByRole("button", { name: "词云助手" }).click();
      await expect(page.getByLabel("词云文本")).toHaveValue(text);
      await page.keyboard.press("Escape");
      await open(area, "管理插件");
      await modal.getByRole("button", { name: "全部显示" }).click();
      await expect(hide).toHaveAttribute("aria-checked", "true");
      await page.keyboard.press("Escape");
      await button(page, "插件").click();
      await expect(menu(page, "词云助手")).toBeVisible();
      expect(await read()).toEqual(before);
      mark("管理插件");
      mark("获取更多");
    } finally {
      await deleteFixture(request, doc);
    }
  });
}

test("插件预览改动后失效，非法数值、关闭及键盘操作均不写入正文", async ({ page, request }) => {
  const doc = await createDocumentFixture(request, "插件取消");
  try {
    const { open, before, read } = await setup(page, request, doc.artifactId);
    const modal = await open("开始", "数据图表");
    const values = modal.getByLabel("图表数据", { exact: true });
    await values.fill("一月,20\n二月,30");
    await modal.getByLabel("图表类型").selectOption("折线图");
    const generate = modal.getByRole("button", { name: "生成预览" });
    const insert = modal.getByRole("button", { name: "插入文档" });
    await generate.click();
    await expect(insert).toBeEnabled();
    await values.fill("一月,未知");
    await expect(insert).toBeDisabled();
    await expect(modal.getByRole("link")).toHaveCount(0);
    await generate.click();
    await expect(modal.getByRole("status")).toContainText("第 1 行");
    await values.press("Control+a");
    await page.keyboard.press("Escape");
    await expect(modal).toBeHidden();
    expect(await read()).toEqual(before);
  } finally {
    await deleteFixture(request, doc);
  }
});

test("只读模式插件可预览，提交被禁用且不上传素材", async ({ page, request }) => {
  const doc = await createDocumentFixture(request, "插件只读");
  try {
    const { open, before, read, base } = await setup(page, request, doc.artifactId);
    const assets = async () => await (await request.get(base + "/assets")).json();
    const files = await assets();
    await tab(page, "审阅");
    await button(page, "限制编辑").click();
    await page.getByRole("dialog", { name: "限制编辑" }).getByRole("button", { name: "仅本窗口只读" }).click();
    const modal = await open("效率工具", "二维码");
    await modal.getByLabel("网址或文本").fill(qrText);
    await modal.getByRole("button", { name: "生成预览" }).click();
    await expect(modal.getByRole("img")).toBeVisible();
    const insert = modal.getByRole("button", { name: "插入文档" });
    await expect(insert).toBeDisabled();
    await insert.click({ force: true });
    await page.keyboard.press("Escape");
    expect(await read()).toEqual(before);
    expect(await assets()).toEqual(files);
  } finally {
    await deleteFixture(request, doc);
  }
});

test("390 像素窗口可打开插件目录、搜索和生成二维码", async ({ page, request }, info) => {
  const doc = await createDocumentFixture(request, "窄屏插件");
  try {
    const { open, before, read } = await setup(page, request, doc.artifactId);
    await page.setViewportSize({ width: 390, height: 844 });
    const all = await open("开始", "获取更多");
    await all.getByRole("searchbox").fill("二维码");
    await all.getByRole("button", { name: "二维码" }).click();
    const modal = page.getByRole("dialog", { name: "二维码" });
    await modal.getByLabel("网址或文本").fill(qrText);
    await modal.getByRole("button", { name: "生成预览" }).click();
    await expect(modal.getByRole("img")).toBeVisible();
    await expect(modal.getByRole("button", { name: "插入文档" })).toBeEnabled();
    expect(await modal.evaluate((el) => el.scrollWidth - el.clientWidth)).toBe(0);
    await info.attach("plugin-phone.png", {
      body: await page.screenshot({ animations: "disabled" }),
      contentType: "image/png",
    });
    await page.keyboard.press("Escape");
    expect(await read()).toEqual(before);
  } finally {
    await deleteFixture(request, doc);
  }
});

test("插图上传失败保留可重试的预览，不改原文，重试只保存一次", async ({ page, request }) => {
  const doc = await createDocumentFixture(request, "插件重试");
  try {
    const { open, read, before, base } = await setup(page, request, doc.artifactId);
    const assets = async () => (await (await request.get(base + "/assets")).json()).assets;
    const initial = await assets();
    const modal = await open("开始", "二维码");
    await modal.getByLabel("网址或文本").fill(qrText);
    await modal.getByRole("button", { name: "生成预览" }).click();
    await expect(modal.getByRole("img")).toBeVisible();
    const path = "**/api/artifacts/" + doc.artifactId + "/assets";
    await page.route(path, (route) =>
      route.request().method() === "POST"
        ? route.fulfill({ status: 503, json: { message: "素材服务暂时不可用" } })
        : route.continue(),
    );
    const apply = modal.getByRole("button", { name: "插入文档" });
    await apply.click();
    await expect(modal.getByRole("status")).toContainText("无法插入");
    await expect(modal.getByRole("img")).toBeVisible();
    expect(await read()).toEqual(before);
    expect(await assets()).toEqual(initial);
    await page.unroute(path);
    await apply.click();
    await expect(modal).toBeHidden();
    await expect.poll(async () => (await read()).revision).toBe(before.revision + 1);
    const { model } = await read();
    expect(model.blocks[0]).toEqual(before.model.blocks[0]);
    expect(model.blocks.filter((b) => b.data.type === "image")).toHaveLength(1);
    expect(await assets()).toHaveLength(initial.length + 1);
  } finally {
    await deleteFixture(request, doc);
  }
});
