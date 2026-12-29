import { expect, type Page } from "@playwright/test";
import { readFile } from "node:fs/promises";
import { createDocumentFixture, deleteFixture } from "../support/fixtures.js";
import { checkedControl } from "../support/toolbarChecks.js";
import { board, button, canvas, item, testImage } from "./fixture.js";

const properties = (page: Page) => page.getByRole("toolbar", { name: "对象属性浮窗" });
const textTypes = {
  文本: ["t", "白板文字"],
  图形: ["r", "图形文字"],
  便签: ["n", "便签文字"],
  脑图节点: ["脑图", "脑图节点文字"],
};

async function insert(page: Page, label: string) {
  const area = canvas(page);
  const position = { x: 490, y: 340 };
  if (Object.hasOwn(textTypes, label)) {
    const [key, name] = textTypes[label as keyof typeof textTypes];
    if (key === "脑图") await button(page, key).click();
    else await page.keyboard.press(key);
    await area.click({ position });
    const editor = page.getByRole("textbox", { name });
    await editor.fill("排版检查");
    await editor.blur();
  } else if (label === "连线") {
    const { x, y } = (await area.boundingBox())!;
    await page.keyboard.press("l");
    await page.mouse.move(x + 360, y + 300);
    await page.mouse.down();
    await page.mouse.move(x + 750, y + 430, { steps: 6 });
    await page.mouse.up();
  } else if (label === "分区") {
    await page.keyboard.press("f");
    await area.click({ position });
  } else if (label === "贴纸") {
    await button(page, "贴纸与图标").click();
    await button(page, "🎯").click();
  } else if (label === "图片") {
    await page.locator('input[type=file][accept*="image"]').setInputFiles({
      name: "original.png", mimeType: "image/png", buffer: testImage,
    });
  } else if (label === "链接卡片") {
    await page.keyboard.press("ControlOrMeta+k");
    await page.getByLabel("链接地址").fill("https://example.org/manual");
    await page.getByLabel("显示名称").fill("使用手册");
    await button(page, "插入").click();
  } else if (label === "附件") {
    await page.getByLabel("白板本地文件").setInputFiles({
      name: "资料.txt", mimeType: "text/plain", buffer: Buffer.from("白板测试"),
    });
  }
}

for (const label of [...Object.keys(textTypes), "连线", "分区", "贴纸", "图片", "链接卡片", "附件", "在线文档"]) {
  board(label + "属性支持锁定、解锁、图层菜单与可撤销删除", async ({ page, request, board: { id, read } }) => {
    const mark = (name: string) => checkedControl("白板", label + "属性", name);
    const bar = properties(page);
    const control = (name: string) => bar.getByRole("button", { name, exact: true });
    const target = label === "在线文档" ? await createDocumentFixture(request, "目标 " + id) : null;
    try {
      if (target) {
        await button(page, "更多工具").click();
        await item(page, "在线文档").click();
        await page.getByLabel("搜索在线文档").fill(id);
        await page.getByRole("radio", { name: "目标 " + id }).check();
        await button(page, "插入").click();
        await expect(page.getByRole("link", { name: "打开文档" })).toBeVisible();
      } else await insert(page, label);
      await expect(control("删除")).toBeEnabled();
      const expectedRevision = label in textTypes ? 3 : 2;
      await expect.poll(async () => (await read()).revision).toBe(expectedRevision);
      let revision = expectedRevision;
      const saved = async (name: string, attrs: Record<string, unknown>) => {
        await expect.poll(read).toMatchObject({ revision: ++revision, elements: [{ attrs }] });
        mark(name);
      };
      if (label === "图片") {
        const download = page.waitForEvent("download");
        await bar.getByTitle("下载原图").click();
        expect((await readFile(await (await download).path())).equals(testImage)).toBe(true);
        mark("下载原图");
      }
      if (label === "连线") {
        await control("边框颜色").click();
        await page.getByRole("option", { name: "描边 #f53f3f" }).click();
        await saved("边框颜色", { stroke: "#f53f3f" });
      }
      if (label === "分区") {
        const zoom = button(page, "画布缩放比例");
        const before = await zoom.innerText();
        await bar.getByTitle("缩放至分区").click();
        await expect(zoom).not.toHaveText(before);
        expect((await read()).revision).toBe(revision);
        mark("缩放至分区");
      }
      if (label === "文本" || label === "图形") {
        const shape = label === "图形";
        const body = page.locator(shape ? ".wb-shape-box__text span" : ".wb-text-box__body");
        const choose = async (name: string, option: string) => {
          await bar.getByRole("combobox", { name, exact: true }).click();
          await page.getByRole("option", { name: option, exact: true }).click();
        };
        if (!shape) {
          await choose("字体", "思源黑体");
          await saved("字体", { fontFamily: '"Noto Sans SC", sans-serif' });
          await expect(body).toHaveCSS("font-family", /Noto Sans SC/);
          await control("文字颜色").click();
          await page.getByRole("option", { name: "文字颜色 #2458d3" }).click();
          await saved("文字颜色", { color: "#2458d3" });
          await expect(body).toHaveCSS("color", "rgb(36, 88, 211)");
        }
        await choose("字号", "24");
        await saved("字号", { fontSize: 24 });
        await expect(body).toHaveCSS("font-size", "24px");
        for (const [name, key] of [["加粗", "bold"], ["斜体", "italic"], ["下划线", "underline"], ["删除线", "strikethrough"]]) {
          await control(name).click();
          await saved(name, { [key]: true });
        }
        await expect(body).toHaveCSS("font-weight", "700");
        await expect(body).toHaveCSS("font-style", "italic");
        await expect(body).toHaveCSS("text-decoration-line", "underline line-through");
        await expect(control("切换对齐")).toHaveText(shape ? "居中" : "居左");
        await expect(body).toHaveCSS("text-align", shape ? "center" : "left");
        await control("切换对齐").click();
        await saved("切换对齐", { align: shape ? "right" : "center" });
        await expect(body).toHaveCSS("text-align", shape ? "right" : "center");
        if (shape) await expect(body.locator("..")).toHaveCSS("justify-content", "flex-end");
      }
      await control("锁定").click();
      await saved("锁定", { locked: true });
      await expect(control("删除")).toBeDisabled();
      await control("解锁").click();
      await expect.poll(read).toMatchObject({ revision: ++revision, elements: [{ attrs: { locked: false } }] });
      await control("更多操作").click();
      await expect(page.getByRole("menu", { name: "更多对象操作" }).getByRole("menuitem", { name: "删除对象" })).toBeEnabled();
      await page.keyboard.press("Escape");
      await expect(page.getByRole("menu", { name: "更多对象操作" })).toBeHidden();
      mark("更多操作");
      const { elements } = await read();
      await control("删除").click();
      await expect.poll(read).toEqual({ revision: ++revision, elements: [] });
      await button(page, "撤销").click();
      await expect.poll(read).toEqual({ revision: ++revision, elements });
      mark("删除");
    } finally {
      if (target) await deleteFixture(request, target);
    }
  });
}
