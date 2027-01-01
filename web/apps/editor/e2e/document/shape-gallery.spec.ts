import { actorHeaders, actorSession } from "../support/officeIdentity.js";
import { strFromU8, unzipSync } from "fflate";
import { expect, test, type Page } from "@playwright/test";
import { readFile } from "node:fs/promises";
import { api, setup } from "../support/formattedDocument.js";
import { checkedControl } from "../support/toolbarChecks.js";
import { shapeGroups } from "../../src/blocks/shapes/catalog.js";
import type { DocumentModel } from "@open-office/schema/artifact";

const counts = [9, 9, 41, 27, 6, 28, 20, 16, 11];
const tab = (page: Page, name: string) =>
  page.getByRole("tab", { name, exact: true }).click();
async function gallery(page: Page, quick: boolean) {
  await page
    .getByRole("button", { name: quick ? "插入菜单" : "形状", exact: true })
    .click();
  if (quick)
    await page.getByRole("menuitem", { name: "形状", exact: true }).click();
  return page.getByRole("menu", {
    name: quick ? "快捷插入 · 形状" : "插入形状",
    exact: true,
  });
}
const mark = (label: string) => checkedControl("文档", "形状格式", label);
function shapes(model: DocumentModel) {
  return model.blocks.flatMap((b) =>
    b.data.type === "extension" && b.data.data.typeId === "oo.shape"
      ? [b.data.data.raw as Record<string, unknown>]
      : [],
  );
}

for (const quick of [false, true]) {
  const area = quick ? "快捷插入 · 形状" : "插入形状";
  for (const [index, { title, items }] of shapeGroups.entries()) {
    test(
      area + "逐项插入、保存和重开 · " + title,
      async ({ page, request }, info) => {
        test.setTimeout(180000);
        const doc = await setup(page, request);
        try {
          expect(items).toHaveLength(counts[index]);
          const errors: string[] = [];
          page.on("console", (msg) => {
            if (msg.type() === "error" && msg.text().includes("<path>"))
              errors.push(msg.text());
          });
          await doc.body.click();
          if (!quick) await tab(page, "插入");
          const inserted = new Set<string>();
          for (const item of items) {
            const menu = await gallery(page, quick);
            const group = menu.getByRole("group", { name: title, exact: true });
            const button = group.getByRole("menuitem", {
              name: item.name,
              exact: true,
            });
            await expect(button).toHaveAttribute("data-preset", item.id);
            if (
              item === items[0] &&
              ["线条", "流程图"].includes(title) &&
              !quick
            ) {
              if (index)
                await group.evaluate((e) =>
                  e.scrollIntoView({ block: "start" }),
                );
              await button.hover();
              await info.attach(index ? "symbols.png" : "gallery.png", {
                body: await page.screenshot({ animations: "disabled" }),
                contentType: "image/png",
              });
            }
            const { model } = await doc.transact(() => button.click());
            inserted.add(item.id);
            expect(
              shapes(model)
                .map((o) => o.shapeKind)
                .sort(),
            ).toEqual([...inserted].sort());
            const svg = page.locator('svg[data-shape="' + item.id + '"]');
            await expect(svg).toHaveCount(1);
            expect(
              await svg
                .locator("path")
                .evaluateAll((nodes) =>
                  nodes.map((n) => (n as SVGPathElement).getTotalLength()),
                ),
            ).toEqual(
              [item.path, item.detail]
                .filter(Boolean)
                .map(() => expect.any(Number)),
            );
            expect(
              await svg
                .locator("path")
                .first()
                .evaluate((n) => (n as SVGPathElement).getTotalLength()),
            ).toBeGreaterThan(0);
            checkedControl("文档", area, item.name);
          }
          expect(errors).toEqual([]);
          await page.reload();
          await expect(doc.body).toBeVisible();
          const { model } = await doc.read();
          expect(
            shapes(model)
              .map((o) => o.shapeKind)
              .sort(),
          ).toEqual([...inserted].sort());
          if (!quick) {
            const html = await request.get(doc.url + "/export/html");
            expect(html.ok()).toBeTruthy();
            const exported = await html.text();
            expect(
              Array.from(
                exported.matchAll(/data-shape="([^"]+)"/g),
                (m) => m[1],
              ).sort(),
            ).toEqual([...inserted].sort());
          }
          // Virtualized blocks outside the viewport are deliberately unmounted.
          for (const block of model.blocks) {
            if (block.data.type !== "extension") continue;
            const kind = (block.data.data.raw as { shapeKind: string })
              .shapeKind;
            const row = page.locator(
              '[data-virtual-block-id="' + block.id + '"]',
            );
            if (await row.count())
              await row.evaluate((e) => e.scrollIntoView({ block: "center" }));
            await expect(
              page.locator(
                '[data-block-id="' + block.id + '"] svg.document-shape',
              ),
            ).toHaveAttribute("data-shape", kind);
          }
        } finally {
          await doc.remove();
        }
      },
    );
  }
}

test("格式修改、拖动、共享阅览、撤销和只读保护", async ({
  page,
  request,
  browser,
}, info) => {
  test.setTimeout(120000);
  const doc = await setup(page, request);
  try {
    await tab(page, "插入");
    const menu = await gallery(page, false);
    await doc.transact(() =>
      menu.getByRole("menuitem", { name: "心形", exact: true }).click(),
    );
    await tab(page, "开始");
    const card = page.getByRole("group", { name: "形状图形块" });
    const svg = card.getByRole("img");
    const bar = card.getByRole("group", { name: "形状格式" });
    const button = (name: string) =>
      card.getByRole("button", { name, exact: true });
    await svg.click();
    await expect(bar).toBeVisible();
    const change = async (
      name: string,
      patch: object,
      action: () => Promise<unknown>,
    ) => {
      if (!(await bar.isVisible())) await svg.click();
      const { model } = await doc.transact(action);
      expect(shapes(model)).toMatchObject([patch]);
      mark(name);
    };
    for (const [key, label, value] of [
      ["label", "形状文字", "小组协作"],
      ["width", "形状宽度", 198],
      ["height", "形状高度", 160],
    ] as const) {
      await change(label, { [key]: value }, async () => {
        const field = card.getByLabel(label, { exact: true });
        await field.fill(String(value));
        await field.press("Enter");
      });
    }
    await change("形状文字环绕", { wrapSide:"right", align:"right" }, () =>
      card.getByLabel("形状文字环绕").selectOption("right"),
    );
    await change("形状文字环绕", { wrapSide:"none" }, () =>
      card.getByLabel("形状文字环绕").selectOption("none"),
    );
    await change("形状对齐", { align: "left" }, () =>
      card.getByLabel("形状对齐").selectOption("left"),
    );
    for (const [key, name, c] of [
      ["fill", "填充", "#fee2e2"],
      ["stroke", "轮廓", "#db2777"],
      ["ink", "文字", "#831843"],
    ]) {
      const label = "形状" + name + "颜色";
      await change(label, { [key]: c }, () =>
        card.getByLabel(label, { exact: true }).fill(c),
      );
    }
    await change("形状线宽", { weight: 3 }, () =>
      card.getByLabel("形状线宽").selectOption("3"),
    );
    await change("无填充", { noFill: true }, () => button("无填充").click());
    await expect(svg.locator("path")).toHaveAttribute("fill", "none");
    await change("无填充", { noFill: false }, () => button("无填充").click());
    await change("移动形状", {offsetX:10,align:"left"},()=>button("移动形状").press("Shift+ArrowRight"));
    await change("移动形状", {offsetY:10},()=>button("移动形状").press("Shift+ArrowDown"));
    await change("重置位置", {offsetX:0,offsetY:0,align:"center"},()=>button("重置位置").click());
    await change("形状对齐", {align:"left"},()=>card.getByLabel("形状对齐").selectOption("left"));
    const handle = button("调整形状大小");
    await change("调整形状大小", { width: 218, height: 170 }, async () => {
      const bounds = (await handle.boundingBox())!;
      const x = bounds.x + bounds.width / 2,
        y = bounds.y + bounds.height / 2;
      await page.mouse.move(x, y);
      await page.mouse.down();
      await page.mouse.move(x + 20, y + 10, { steps: 4 });
      await page.mouse.up();
    });
    await expect(svg).toHaveAttribute("viewBox", "0 0 218 170");
    await expect(svg.locator("text")).toHaveText("小组协作");
    await info.attach("heart.png", {
      body: await page.screenshot({ animations: "disabled" }),
      contentType: "image/png",
    });
    for (const [key, label, val] of [
      ["dashed", "虚线", true],
      ["flipX", "水平翻转", true],
      ["flipY", "垂直翻转", true],
      ["angle", "右转 90°", 90],
    ] as const) {
      await change(label, { [key]: val }, () => button(label).click());
    }
    await expect(svg).toHaveAttribute("viewBox", "0 0 170 218");
    await expect(svg.locator("path")).toHaveAttribute("fill", "#fee2e2");
    await expect(svg.locator("g").last()).toHaveAttribute("stroke", "#db2777");
    await expect(svg.locator("g").last()).toHaveAttribute(
      "stroke-dasharray",
      "9 6",
    );
    const before = await doc.read();
    const rendering = await svg.evaluate((el) => el.outerHTML);
    expect(
      shapes((await doc.transact(() => button("删除形状块").click())).model),
    ).toHaveLength(0);
    await expect(card).toHaveCount(0);
    expect(
      (await doc.transact(() => doc.button("撤销").click())).model,
    ).toEqual(before.model);
    mark("删除形状块");
    await page.reload();
    await expect(svg).toBeVisible();
    expect(await svg.evaluate((el) => el.outerHTML)).toBe(rendering);
    await page.getByRole("button", { name: "分页预览", exact: true }).click();
    const pages = page.getByRole("dialog", { name: "分页预览" });
    const printed = pages.locator(
      ".document-preview__paper svg.document-shape",
    );
    await expect(printed).toBeVisible();
    await expect(printed).toHaveAttribute("viewBox", "0 0 170 218");
    await expect(printed.locator("text")).toHaveText("小组协作");
    await page.keyboard.press("Escape");
    await expect(pages).toBeHidden();
    const user = "shape-viewer";
    expect(
      (
        await request.put(doc.url + "/collaborators/" + user, {
          data: { role: "viewer" },
        })
      ).ok(),
    ).toBeTruthy();
    const reader = await browser.newPage({
      ...actorSession(actorHeaders(user)),
    });
    try {
      await reader.goto("/?doc=" + doc.url.split("/").pop() + "&shared=1");
      const copy = reader.locator(".document-reader svg.document-shape");
      await expect(copy).toBeVisible();
      expect(await copy.evaluate((el) => el.outerHTML)).toBe(rendering);
      await expect(reader.locator(".shape-bar")).toHaveCount(0);
    } finally {
      await reader.close();
    }
    await tab(page, "审阅");
    await page.getByRole("button", { name: "限制编辑", exact: true }).click();
    await page
      .getByRole("dialog", { name: "限制编辑" })
      .getByRole("button", { name: "仅本窗口只读" })
      .click();
    await svg.click();
    await expect(bar).toHaveCount(0);
    await expect(handle).toHaveCount(0);
    await tab(page, "插入");
    await expect(
      page.getByRole("button", { name: "形状", exact: true }),
    ).toBeDisabled();
    expect((await doc.read()).model).toEqual(before.model);
  } finally {
    await doc.remove();
  }
});

test("旋转形状的长图像素、网页矢量、可编辑 Word 往返", async ({
  page,
  request,
}, info) => {
  test.setTimeout(120000);
  const doc = await setup(page, request);
  let importedId = "";
  try {
    await tab(page, "插入");
    const menu = await gallery(page, false);
    await doc.transact(() =>
      menu.getByRole("menuitem", { name: "心形", exact: true }).click(),
    );
    await tab(page, "开始");
    const card = page.getByRole("group", { name: "形状图形块" });
    const svg = card.getByRole("img");
    const bar = card.getByRole("group", { name: "形状格式" });
    const change = async (action: () => Promise<unknown>) => {
      if (!(await bar.isVisible())) await svg.click();
      await doc.transact(action);
    };
    for (const [name, value] of [
      ["形状宽度", "218"],
      ["形状高度", "170"],
      ["形状文字", "小组协作"],
    ]) {
      await change(async () => {
        const input = bar.getByLabel(name, { exact: true });
        await input.fill(value);
        await input.press("Enter");
      });
    }
    for (const [name, value] of [
      ["填充", "#fee2e2"],
      ["文字", "#831843"],
      ["轮廓", "#db2777"],
    ]) {
      await change(() =>
        bar.getByLabel("形状" + name + "颜色", { exact: true }).fill(value),
      );
    }
    await change(() => bar.getByLabel("形状对齐").selectOption("right"));
    await change(() => bar.getByLabel("形状线宽").selectOption("3"));
    for (const name of ["虚线", "水平翻转", "垂直翻转", "右转 90°"])
      await change(() =>
        bar.getByRole("button", { name, exact: true }).click(),
      );
    const before = await doc.read();
    const expected = await svg.evaluate((node) => node.outerHTML);
    const [download] = await Promise.all([
      page.waitForEvent("download"),
      doc.button("生成图片").click(),
    ]);
    const bytes = await readFile(await download.path());
    await info.attach("shape.png", { body: bytes, contentType: "image/png" });
    const scan = async (bytes: Buffer) =>
      page.evaluate(async (data) => {
        const img = new Image();
        img.src = "data:image/png;base64," + data;
        await img.decode();
        const c = document.createElement("canvas");
        c.width = img.width;
        c.height = img.height;
        const ctx = c.getContext("2d")!;
        ctx.drawImage(img, 0, 0);
        const raw = ctx.getImageData(0, 0, c.width, c.height).data;
        let fill = 0,
          stroke = 0,
          ink = 0,
          minX = c.width,
          minY = c.height,
          maxX = 0,
          maxY = 0;
        for (let i = 0; i < raw.length; i += 4) {
          const rgb = (raw[i] << 16) + (raw[i + 1] << 8) + raw[i + 2];
          if (rgb === 0x831843) ink++;
          if (rgb === 0xdb2777) stroke++;
          if (rgb !== 0xfee2e2) continue;
          fill++;
          const x = (i / 4) % c.width,
            y = Math.floor(i / 4 / c.width);
          minX = Math.min(x, minX);
          maxX = Math.max(x, maxX);
          minY = Math.min(y, minY);
          maxY = Math.max(y, maxY);
        }
        return {
          width: c.width,
          fill,
          ink,
          stroke,
          minX,
          w: maxX - minX,
          h: maxY - minY,
        };
      }, bytes.toString("base64"));
    const pixels = await scan(bytes);
    expect(pixels.width).toBe(1588);
    expect(pixels.fill).toBeGreaterThan(50000);
    expect(pixels.ink).toBeGreaterThan(40);
    expect(pixels.stroke).toBeGreaterThan(1000);
    expect(pixels.minX).toBeGreaterThan(1100);
    expect(pixels.h).toBeGreaterThan(pixels.w);
    checkedControl("文档", "开始", "生成图片");
    async function fromMenu(name: string) {
      await doc.button("PDF转换").click();
      const [item] = await Promise.all([
        page.waitForEvent("download"),
        page.getByRole("menuitem", { name, exact: true }).click(),
      ]);
      return readFile(await item.path());
    }
    const html = (await fromMenu("导出网页 (.html)")).toString("utf8");
    await info.attach("shape.html", {
      body: Buffer.from(html),
      contentType: "text/html",
    });
    const view = await page.context().newPage();
    try {
      await view.setContent(html);
      const vector = view.locator('.oo-shape svg[data-shape="heart"]');
      await expect(vector).toBeVisible();
      await expect(vector).toHaveAttribute("viewBox", "0 0 170 218");
      await expect(vector.locator("text")).toHaveText("小组协作");
      await expect(vector.locator("path")).toHaveAttribute(
        "d",
        (await svg.locator("path").getAttribute("d"))!,
      );
      await expect(vector.locator("g").last()).toHaveAttribute(
        "stroke-dasharray",
        "9 6",
      );
      await expect(vector.locator("g").first()).toHaveAttribute(
        "transform",
        /rotate\(90\)/,
      );
      await expect(vector.locator("g").last()).toHaveAttribute(
        "transform",
        /scale\(-2\.12 -1\.64\)/,
      );
    } finally {
      await view.close();
    }
    checkedControl("文档", "PDF 转换", "导出网页 (.html)");
    const file = {
      name: "shape.docx",
      mimeType:
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      buffer: await fromMenu("导出 Word (.docx)"),
    };
    await info.attach(file.name, {
      body: file.buffer,
      contentType: file.mimeType,
    });
    expect(await doc.read()).toEqual(before);
    const imported = await request.post(api + "import", {
      multipart: { file },
    });
    expect(imported.ok(), await imported.text()).toBeTruthy();
    importedId = (await imported.json()).id;
    const reopened = await page.context().newPage();
    try {
      const model = async () =>
        (await (await request.get(api + importedId + "/snapshot")).json())
          .artifact.payload.data as DocumentModel;
      await reopened.goto("/?doc=" + importedId);
      const restored = reopened.locator("svg.document-shape");
      await expect(restored).toBeVisible();
      expect(await restored.evaluate((node) => node.outerHTML)).toEqual(
        expected,
      );
      expect((await model()).root).toHaveLength(before.model.root.length);
      await restored.click();
      const text = reopened.getByLabel("形状文字", { exact: true });
      await text.fill("再次编辑");
      await text.press("Enter");
      await expect
        .poll(async () => shapes(await model())[0].label)
        .toBe("再次编辑");
      await reopened.reload();
      await expect(restored.locator("text")).toHaveText("再次编辑");
      checkedControl("文档", "PDF 转换", "导出 Word (.docx)");
    } finally {
      await reopened.close();
    }
    await page.getByRole("button", { name: "分页预览", exact: true }).click();
    const panel = page.getByRole("dialog", { name: "分页预览" });
    await expect(
      panel.locator(".document-preview__paper svg.document-shape"),
    ).toBeVisible();
    const [ofd] = await Promise.all([
      page.waitForEvent("download"),
      panel.getByRole("button", { name: "导出 OFD", exact: true }).click(),
    ]);
    const ofdBytes = await readFile(await ofd.path());
    await info.attach("shape.ofd", {
      body: ofdBytes,
      contentType: "application/ofd",
    });
    const zip = unzipSync(ofdBytes);
    const images = Object.keys(zip).filter((key) => key.endsWith(".png"));
    expect(images).toHaveLength(1);
    const object = strFromU8(zip["Doc_0/Pages/Page_0/Content.xml"]!);
    expect(object.match(/<ofd:ImageObject /g)).toHaveLength(1);
    const embedded = await scan(Buffer.from(zip[images[0]!]!));
    expect(embedded.width).toBeCloseTo(340, 0);
    expect(embedded.h).toBeGreaterThan(embedded.w);
    expect(embedded.stroke).toBeGreaterThan(1000);
    expect(embedded.ink).toBeGreaterThan(40);
    expect(embedded.fill).toBeGreaterThan(50000);
    checkedControl("文档", "分页预览", "导出 OFD");
    await page.evaluate(() => {
      window.print = () => {
        document.documentElement.dataset.printShape = document.querySelector(
          ".document-preview-print svg.document-shape",
        )?.outerHTML;
      };
    });
    await panel
      .getByRole("button", { name: "打印 / 另存 PDF", exact: true })
      .click();
    await expect(page.locator("html")).toHaveAttribute(
      "data-print-shape",
      expected,
    );
    const pdf = await page.pdf({
      printBackground: true,
      preferCSSPageSize: true,
    });
    expect(pdf.subarray(0, 5).toString()).toBe("%PDF-");
    await info.attach("shape.pdf", {
      body: pdf,
      contentType: "application/pdf",
    });
    checkedControl("文档", "分页预览", "打印 / 另存 PDF");
    expect(await doc.read()).toEqual(before);
  } finally {
    if (importedId) await request.delete(api + importedId);
    await doc.remove();
  }
});
