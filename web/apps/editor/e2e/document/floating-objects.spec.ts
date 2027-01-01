import { actorHeaders, actorSession } from "../support/officeIdentity.js";
import { test, expect, type Locator, type Page } from "@playwright/test";
import { unzipSync, strFromU8 } from "fflate";
import { readFile, writeFile, mkdir } from "node:fs/promises";
import { pathToFileURL } from "node:url";
import { execFile } from "node:child_process";
import { promisify } from "node:util";
import { api, setup, select } from "../support/formattedDocument.js";

const tab = (page: Page, name: string) =>
  page.getByRole("tab", { name, exact: true }).click();
const box = (card: Locator) => card.locator(".shape-frame");
async function pixel(page: Page, locator: Locator) {
  const rect = (await locator.boundingBox())!;
  const data = await page.screenshot({
    clip: {
      x: Math.round(rect.x + 46),
      y: Math.round(rect.y + 38),
      width: 1,
      height: 1,
    },
  });
  return page.evaluate(async (base64) => {
    const image = new Image();
    image.src = "data:image/png;base64," + base64;
    await image.decode();
    const c = document.createElement("canvas").getContext("2d")!;
    c.drawImage(image, 0, 0);
    return Array.from(c.getImageData(0, 0, 1, 1).data).slice(0, 3);
  }, data.toString("base64"));
}

test("形状浮动不占正文行，叠放、置底、撤销、重开、打印和分享", async ({
  page,
  request,
  browser,
}) => {
  await page.setViewportSize({ width: 1440, height: 1050 });
  const doc = await setup(page, request);
  try {
    await doc.body.click();
    await tab(page, "插入");
    const cards = page.locator(".block-shape-card");
    for (const color of ["#ff0000", "#0000ff"]) {
      await page.getByRole("button", { name: "形状", exact: true }).click();
      await doc.transact(() =>
        page
          .getByRole("menu", { name: "插入形状", exact: true })
          .getByRole("menuitem", { name: "矩形", exact: true })
          .first()
          .click(),
      );
      await cards.last().focus();
      await doc.transact(() =>
        cards.last().getByLabel("形状填充颜色").fill(color),
      );
    }
    await expect(cards).toHaveCount(2);
    const [a, b] = [cards.first(), cards.last()];
    for (const card of [a, b]) {
      await card.focus();
      await doc.transact(() =>
        card.getByLabel("形状文字环绕").selectOption("front"),
      );
      await expect(card).toHaveAttribute("data-floating-layer", "front");
      await expect(
        card.getByRole("button", { name: "与下一形状组合" }),
      ).toHaveCount(0);
    }
    await doc.body.focus();
    const geometry = async () => {
      const ra = (await box(a).boundingBox())!,
        rb = (await box(b).boundingBox())!;
      expect(Math.abs(ra.x - rb.x)).toBeLessThan(1);
      expect(Math.abs(ra.y - rb.y)).toBeLessThan(1);
      for (const card of [a, b])
        expect(
          await card.evaluate(
            (e) =>
              e.closest("[data-virtual-block-id]")!.getBoundingClientRect()
                .height,
          ),
        ).toBe(0);
    };
    await geometry();
    expect(await pixel(page, box(a))).toEqual([0, 0, 255]);
    const before = await doc.read();
    await b.focus();
    await doc.transact(() =>
      b.getByRole("button", { name: "置于底层" }).click(),
    );
    expect(await pixel(page, box(a))).toEqual([255, 0, 0]);
    await doc.body.focus();
    expect(await pixel(page, box(a))).toEqual([255, 0, 0]);
    await tab(page, "开始");
    expect(
      (await doc.transact(() => doc.button("撤销").click())).model,
    ).toEqual(before.model);
    expect(await pixel(page, box(a))).toEqual([0, 0, 255]);
    await b.focus();
    await doc.transact(() =>
      b.getByLabel("形状文字环绕").selectOption("behind"),
    );
    await page.reload();
    await expect(a).toBeVisible();
    await geometry();
    expect(await pixel(page, box(a))).toEqual([255, 0, 0]);
    await b.getByRole("button", { name: "浮动对象锚点" }).click();
    await expect(b).toBeFocused();
    await b.getByLabel("选择浮动对象").selectOption({ index: 1 });
    await expect(a).toBeFocused();
    await a.getByLabel("选择浮动对象").selectOption({ index: 0 });
    await expect(b).toBeFocused();
    await doc.body.focus();
    await page.getByRole("button", { name: "分页预览", exact: true }).click();
    const panel = page.getByRole("dialog", { name: "分页预览" });
    const paper = panel.locator(".document-preview__paper");
    const projected = paper.locator("[data-shape-floating]");
    await expect(projected).toHaveCount(2);
    expect(await pixel(page, projected.first())).toEqual([255, 0, 0]);
    await page.evaluate(() => {
      window.print = () => {
        document.body.dataset.floats = String(
          document.querySelectorAll(
            ".document-preview-print [data-shape-floating]",
          ).length,
        );
      };
    });
    await panel
      .getByRole("button", { name: "打印 / 另存 PDF", exact: true })
      .click();
    await expect(page.locator("body")).toHaveAttribute("data-floats", "2");
    const user = "floating-viewer";
    expect(
      (
        await request.put(doc.url + "/collaborators/" + user, {
          data: { role: "viewer" },
        })
      ).ok(),
    ).toBeTruthy();
    const viewer = await browser.newPage({
      ...actorSession(actorHeaders(user)),
    });
    try {
      await viewer.goto("/?doc=" + doc.url.split("/").pop() + "&shared=1");
      const shared = viewer.locator(".document-reader [data-shape-floating]");
      await expect(shared).toHaveCount(2);
      expect(await pixel(viewer, shared.first())).toEqual([255, 0, 0]);
      await expect(viewer.locator(".shape-floating-tools")).toHaveCount(0);
    } finally {
      await viewer.close();
    }
  } finally {
    await doc.remove();
  }
});

test("文本框有符号偏移、拖动取消、分页放大、Word 锚点往返和还原", async ({
  page,
  request,
}, info) => {
  const doc = await setup(page, request);
  let copy = "";
  try {
    await doc.body.click();
    await tab(page, "插入");
    await page.getByRole("button", { name: "文本框", exact: true }).click();
    await doc.transact(() =>
      page.getByRole("menuitem", { name: "横排文本框", exact: true }).click(),
    );
    const card = page.getByRole("group", { name: "文本框块", exact: true });
    await card.focus();
    await doc.transact(() =>
      card.getByLabel("文本框文字环绕").selectOption("front"),
    );
    const field = (axis: string) => card.getByLabel("浮动对象" + axis + "偏移");
    for (const [axis, v] of [
      ["水平", "30"],
      ["垂直", "-12"],
    ]) {
      await card.focus();
      await doc.transact(async () => {
        await field(axis!).fill(v!);
        await field(axis!).press("Enter");
      });
    }
    await card.focus();
    const move = card.getByRole("button", { name: "移动文本框" });
    async function drag(cancel: boolean) {
      await move.scrollIntoViewIfNeeded();
      const rect = (await move.boundingBox())!;
      const x = rect.x + rect.width / 2,
        y = rect.y + rect.height / 2;
      await page.mouse.move(x, y);
      await page.mouse.down();
      await page.mouse.move(x + 36, y + 48, { steps: 10 });
      if (cancel) await page.keyboard.press("Escape");
      await page.mouse.up();
    }
    const old = await doc.read();
    await drag(true);
    expect((await doc.read()).revision).toBe(old.revision);
    await card.focus();
    await doc.transact(() => drag(false));
    await card.focus();
    await expect(field("水平")).toHaveValue("66");
    await expect(field("垂直")).toHaveValue("36");
    await tab(page, "视图");
    await page
      .locator(".doc-ribbon__card")
      .getByRole("button", { name: "分页视图", exact: true })
      .click();
    await page.getByRole("button", { name: "放大页面", exact: true }).click();
    await card.focus();
    await doc.transact(() => move.press("Shift+ArrowRight"));
    await card.focus();
    await expect(field("水平")).toHaveValue("76");
    const file = {
      name: "float.docx",
      mimeType:
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      buffer: await (await request.get(doc.url + "/export/docx")).body(),
    };
    await info.attach(file.name, {
      body: file.buffer,
      contentType: file.mimeType,
    });
    const xml = strFromU8(unzipSync(file.buffer)["word/document.xml"]!);
    expect(xml).toContain("<wp:wrapNone/>");
    expect(xml).toContain(
      '<wp:positionH relativeFrom="column"><wp:posOffset>723900</wp:posOffset>',
    );
    if (process.env.OO_TEST_SOFFICE) {
      const src = info.outputPath("float.docx");
      const dest = info.outputPath("writer");
      await mkdir(dest, { recursive: true });
      await writeFile(src, file.buffer);
      await promisify(execFile)(
        process.env.OO_TEST_SOFFICE,
        [
          "-env:UserInstallation=" +
            pathToFileURL(info.outputPath("lo-profile")).href,
          "--headless",
          "--convert-to",
          "docx",
          "--outdir",
          dest,
          src,
        ],
        { timeout: 60000 },
      );
      const buffer = await readFile(info.outputPath("writer", "float.docx"));
      await info.attach("writer-floating.docx", {
        body: buffer,
        contentType: file.mimeType,
      });
      const imported = await request.post(api + "import", {
        multipart: { file: { ...file, buffer } },
      });
      expect(imported.ok(), await imported.text()).toBeTruthy();
      const url = api + (await imported.json()).id;
      try {
        const model = (await (await request.get(url + "/snapshot")).json())
          .artifact.payload.data;
        const shape = model.blocks.find(
          (b: { data: { data?: { typeId: string } } }) =>
            b.data.data?.typeId === "oo.shape",
        );
        expect(shape?.data.data.raw).toMatchObject({
          textBox: true,
          floating: {
            x: 76,
            y: 36,
            behind: false,
            relativeH: "column",
            relativeV: "paragraph",
          },
        });
      } finally {
        await request.delete(url);
      }
    }
    const result = await request.post(api + "import", { multipart: { file } });
    expect(result.ok(), await result.text()).toBeTruthy();
    copy = (await result.json()).id;
    const other = await page.context().newPage();
    try {
      await other.goto("/?doc=" + copy);
      const restored = other.getByRole("group", {
        name: "文本框块",
        exact: true,
      });
      await restored.focus();
      await expect(restored.getByLabel("浮动对象水平偏移")).toHaveValue("76");
      await expect(restored.getByLabel("浮动对象垂直偏移")).toHaveValue("36");
    } finally {
      await other.close();
    }
    await card.focus();
    await doc.transact(() =>
      card.getByRole("button", { name: "重置位置" }).click(),
    );
    await expect(card).not.toHaveAttribute("data-floating-layer", "front");
    await expect(card.getByLabel("文本框文字环绕")).toHaveValue("none");
  } finally {
    if (copy) await request.delete(api + copy);
    await doc.remove();
  }
});

test("浮动艺术字从第一页拖到下一节正文，定位、重开与撤销", async ({
  page,
  request,
}) => {
  await page.setViewportSize({ width: 1500, height: 2600 });
  const doc = await setup(page, request);
  try {
    await select(doc.body, 3, 3);
    await tab(page, "页面");
    const split = await doc.transact(async () => {
      await page
        .locator(".doc-ribbon__card")
        .getByRole("button", { name: "分隔符", exact: true })
        .click();
      await page
        .getByRole("menuitem", { name: "下一页分节符", exact: true })
        .click();
    });
    const [first, last] = split.model.root;
    await doc.body.click();
    await page.keyboard.press("End");
    await tab(page, "插入");
    await page.getByRole("button", { name: "文本框", exact: true }).click();
    await page
      .getByRole("menuitem", { name: "艺术字形状", exact: true })
      .click();
    const added = await doc.transact(() =>
      page.getByRole("menuitem", { name: "上弧", exact: true }).click(),
    );
    const id = added.model.root[1]!;
    expect(added.model.root).toEqual([first, id, last]);
    const card = page.getByRole("group", { name: "文本框块", exact: true });
    await card.focus();
    const before = await doc.transact(() =>
      card.getByLabel("文本框文字环绕").selectOption("front"),
    );
    await tab(page, "视图");
    await page
      .locator(".doc-ribbon__card")
      .getByRole("button", { name: "分页视图", exact: true })
      .click();
    const next = page.locator(".block-editor__page[data-section-id]").nth(1);
    const target = next.locator('[data-virtual-block-id="' + last + '"]');
    const move = card.getByRole("button", { name: "移动文本框" });
    async function cross() {
      await card.focus();
      await expect(target).toBeVisible();
      await move.scrollIntoViewIfNeeded();
      const start = (await move.boundingBox())!;
      await page.mouse.move(
        start.x + start.width / 2,
        start.y + start.height / 2,
      );
      await page.mouse.down();
      const surface = (await page
        .locator(".editor__surface--blocks")
        .boundingBox())!;
      const edge = surface.y + surface.height;
      if ((await target.boundingBox())!.y > edge) {
        await page.mouse.move(start.x + 10, edge - 6, { steps: 8 });
        await page.waitForFunction(
          (bottom) => {
            const el = document
              .querySelectorAll(".block-editor__page[data-section-id]")[1]
              ?.querySelector("[data-virtual-block-id]");
            return el && el.getBoundingClientRect().top < bottom - 100;
          },
          edge,
          { timeout: 6000 },
        );
        await page.mouse.move(start.x + 10, edge - 140);
      }
      const end = (await target.boundingBox())!;
      await page.mouse.move(end.x + 255, end.y + 12, { steps: 8 });
      await page.mouse.up();
    }
    const moved = await doc.transact(cross);
    expect(
      moved.model.pageSemantics.sections.map((s) => s.startBlockId),
    ).toEqual([first, id]);
    const check = async () => {
      await expect(
        next.locator('svg[data-text-warp="textArchUpPour"]'),
      ).toHaveCount(1);
      await expect
        .poll(async () => {
          const a = (await move.boundingBox())!,
            b = (await target.boundingBox())!;
          return (
            Math.abs(a.x + a.width / 2 - b.x - 255) +
            Math.abs(a.y + a.height / 2 - b.y - 12)
          );
        })
        .toBeLessThan(3);
    };
    await check();
    await tab(page, "开始");
    expect(
      (await doc.transact(() => doc.button("撤销").click())).model,
    ).toEqual(before.model);
    await page.setViewportSize({ width: 1366, height: 768 });
    await doc.transact(cross);
    await check();
    await page.reload();
    await check();
    const xml = strFromU8(
      unzipSync(await (await request.get(doc.url + "/export/docx")).body())[
        "word/document.xml"
      ]!,
    );
    expect(xml).toContain("textArchUpPour");
    expect(xml).toContain("<wp:wrapNone/>");
    expect(xml.indexOf("<wp:anchor ")).toBeGreaterThan(
      xml.indexOf("</w:sectPr>"),
    );
  } finally {
    await doc.remove();
  }
});
