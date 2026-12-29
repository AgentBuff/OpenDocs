import { expect, test, type Page, type Locator } from "@playwright/test";
import { readFile } from "node:fs/promises";
import { unzipSync, strFromU8 } from "fflate";
import { api, select, setup } from "../support/formattedDocument.js";
import { checkedControl } from "../support/toolbarChecks.js";
import { artPresets } from "../../src/blocks/shapes/catalog.js";
import type { DocumentModel } from "@open-office/schema/artifact";
const sources = ["插入文本框", "快捷插入 · 文本框", "文本框格式"] as const;
const label = "艺术字形状";
function boxes(model: DocumentModel) {
  return model.blocks.flatMap((b) =>
    b.data.type === "extension" && b.data.data.typeId === "oo.shape"
      ? [b.data.data.raw as Record<string, unknown>]
      : [],
  );
}
async function palette(page: Page, source: (typeof sources)[number]) {
  if (source === "文本框格式") {
    const trigger = page.getByRole("button", { name: label, exact: true });
    if (!(await trigger.isVisible()))
      await page.getByLabel("文本框内容").click();
    await trigger.click();
  } else {
    const quick = source === "快捷插入 · 文本框";
    await page
      .getByRole("button", { name: quick ? "插入菜单" : "文本框", exact: true })
      .click();
    if (quick)
      await page.getByRole("menuitem", { name: "文本框", exact: true }).click();
    await page.getByRole("menuitem", { name: label, exact: true }).click();
  }
  const menu = page.getByRole("menu", {
    name: source + " · " + label,
    exact: true,
  });
  await expect(menu.getByRole("menuitem")).toHaveCount(34);
  return menu;
}
const tile = (menu: Locator, name: string) =>
  menu.getByRole("menuitem", { name, exact: true });
const tab = (p: Page, name: string) =>
  p.getByRole("tab", { name, exact: true }).click();

for (const source of sources) {
  test(source + "逐项使用 34 种艺术字形状", async ({ page, request }, info) => {
    test.setTimeout(200000);
    const doc = await setup(page, request);
    try {
      await doc.body.click();
      const editing = source === "文本框格式";
      if (source === "插入文本框") await tab(page, "插入");
      if (editing) {
        await doc.transact(async () =>
          tile(await palette(page, "快捷插入 · 文本框"), "下弧").click(),
        );
      }
      const inserted: string[] = [];
      const transforms = new Set<string>();
      for (const item of artPresets) {
        const menu = await palette(page, source);
        const button = tile(menu, item.name);
        await expect(button).toHaveAttribute("data-art-preset", item.id);
        if (item === artPresets[0]) {
          await button.focus();
          await button.press("ArrowDown");
          await expect(tile(menu, "直排拉伸")).toBeFocused();
          if (source === "插入文本框")
            await info.attach("gallery.png", {
              body: await menu.screenshot(),
              contentType: "image/png",
            });
        }
        const { model } = await doc.transact(() => button.click());
        await expect(menu).toBeHidden();
        inserted.push(item.id);
        expect(
          boxes(model)
            .map((b) => b.textWarp)
            .sort(),
        ).toEqual(editing ? [item.id] : [...inserted].sort());
        const svg = page.locator(
          ".shape-frame svg.document-shape" +
            (item.id === "textNoShape"
              ? ""
              : '[data-text-warp="' + item.id + '"]'),
        );
        await expect(svg).toHaveCount(1);
        await expect(svg).toHaveText("在此输入艺术字");
        const matrices = await svg
          .locator("text[transform]")
          .evaluateAll((nodes) =>
            nodes.map((n) => n.getAttribute("transform")),
          );
        expect(matrices).toHaveLength(item.id === "textNoShape" ? 0 : 7);
        transforms.add(JSON.stringify(matrices));
        checkedControl("文档", source, label);
        checkedControl("文档", source + " · " + label, item.name);
      }
      expect(transforms.size).toBe(34);
      await page.reload();
      await expect(doc.body).toBeVisible();
      const { model } = await doc.read();
      expect(
        boxes(model)
          .map((b) => b.textWarp)
          .sort(),
      ).toEqual(editing ? [inserted.at(-1)] : inserted.sort());
      const html = await (await request.get(doc.url + "/export/html")).text();
      expect(html.match(/data-text-warp=/g)).toHaveLength(editing ? 1 : 33);
      if (source === "插入文本框") {
        const word = await request.get(doc.url + "/export/docx");
        expect(word.ok()).toBeTruthy();
        const buffer = await word.body();
        const xml = strFromU8(unzipSync(buffer)["word/document.xml"]);
        for (const preset of artPresets)
          expect(xml).toContain('<a:prstTxWarp prst="' + preset.id + '">');
        await info.attach("art-all.docx", {
          body: buffer,
          contentType:
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        });
        await info.attach("art-all.html", {
          body: html,
          contentType: "text/html",
        });
      }
    } finally {
      await doc.remove();
    }
  });
}

test("艺术字改字、还原、重做、导出和重新编辑", async ({
  page,
  request,
}, info) => {
  const doc = await setup(page, request);
  let imported = "";
  try {
    await tab(page, "插入");
    await doc.transact(async () =>
      tile(await palette(page, "插入文本框"), "波形一").click(),
    );
    await tab(page, "开始");
    const text = page.getByLabel("文本框内容");
    const svg = page.locator(".shape-frame svg.document-shape");
    const title = "春日创意市集";
    const edited = await doc.transact(async () => {
      await text.fill(title);
      await text.press("Control+Enter");
    });
    await expect(svg).toHaveText(title);
    const change = async (name: string) =>
      doc.transact(async () =>
        tile(await palette(page, "文本框格式"), name).click(),
      );
    const after = await change("上弧");
    expect(boxes(after.model)[0]).toMatchObject({
      textWarp: "textArchUpPour",
      label: title,
    });
    await expect(svg).toHaveAttribute("data-text-warp", "textArchUpPour");
    expect(
      (await doc.transact(() => doc.button("撤销").click())).model,
    ).toEqual(edited.model);
    expect(
      (await doc.transact(() => doc.button("重做").click())).model,
    ).toEqual(after.model);
    await page.reload();
    await expect(svg).toHaveText(title);
    await info.attach("art-edit.png", {
      body: await svg.screenshot(),
      contentType: "image/png",
    });
    const matrices = async (s: Locator) =>
      s
        .locator("text")
        .evaluateAll((nodes) => nodes.map((n) => n.getAttribute("transform")));
    const original = await matrices(svg);
    const download = async (name: string, ext: string, contentType: string) => {
      if (ext !== "png") await doc.button("PDF转换").click();
      const [download] = await Promise.all([
        page.waitForEvent("download"),
        page
          .getByRole(ext === "png" ? "button" : "menuitem", {
            name,
            exact: true,
          })
          .click(),
      ]);
      const body = await readFile(await download.path());
      await info.attach("art." + ext, { body, contentType });
      return body;
    };
    const png = await download("生成图片", "png", "image/png");
    const ink = await page.evaluate(async (data) => {
      const im = new Image();
      im.src = "data:image/png;base64," + data;
      await im.decode();
      const cv = document.createElement("canvas");
      cv.width = im.width;
      cv.height = im.height;
      const ctx = cv.getContext("2d")!;
      ctx.drawImage(im, 0, 0);
      const p = ctx.getImageData(0, 0, cv.width, cv.height).data;
      const points: number[][] = [];
      for (let i = 0; i < p.length; i += 4)
        if (p[i + 2] - p[i] > 105 && p[i + 1] < 130)
          points.push([(i / 4) % cv.width, Math.floor(i / 4 / cv.width)]);
      if (!points.length) return null;
      const xs = points.map(([x]) => x),
        lo = Math.min(...xs),
        width = Math.max(...xs) - lo;
      return [0, 2, 4].map((part) =>
        Math.min(
          ...points
            .filter(([x]) => Math.floor(((x - lo) * 5) / width) === part)
            .map(([, y]) => y),
        ),
      );
    }, png.toString("base64"));
    expect(ink).not.toBeNull();
    expect(ink![1] + 6).toBeLessThan(Math.min(ink![0], ink![2]));
    const html = await download("导出网页 (.html)", "html", "text/html");
    const view = await page.context().newPage();
    try {
      await view.setContent(html.toString("utf8"));
      const art = view.locator('svg[data-text-warp="textArchUpPour"]');
      await expect(art).toHaveText(title);
      expect(await matrices(art)).toEqual(original);
    } finally {
      await view.close();
    }
    const mimeType =
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
    const buffer = await download("导出 Word (.docx)", "docx", mimeType);
    expect(strFromU8(unzipSync(buffer)["word/document.xml"])).toContain(
      '<a:prstTxWarp prst="textArchUpPour">',
    );
    expect(strFromU8(unzipSync(buffer)["word/document.xml"])).toContain(
      "</a:prstGeom><a:noFill/>",
    );
    const res = await request.post(api + "import", {
      multipart: { file: { name: "art.docx", mimeType, buffer } },
    });
    expect(res.ok()).toBeTruthy();
    imported = (await res.json()).id;
    await page.goto("/?doc=" + imported);
    await expect(text).toHaveValue(title);
    expect(await matrices(svg)).toEqual(original);
    await text.fill("夏日创意市集");
    await text.blur();
    await expect(svg).toHaveText("夏日创意市集");
    await expect
      .poll(
        async () =>
          boxes(
            (await (await request.get(api + imported + "/snapshot")).json())
              .artifact.payload.data,
          )[0]?.label,
      )
      .toBe("夏日创意市集");
    await page.reload();
    await expect(text).toHaveValue("夏日创意市集");
    await expect(svg).toHaveAttribute("data-text-warp", "textArchUpPour");
    await tab(page, "视图");
    await page
      .getByRole("tabpanel", { name: "视图" })
      .getByRole("button", { name: "分页预览", exact: true })
      .click();
    const preview = page.locator(
      ".document-preview__paper svg[data-text-warp]",
    );
    await expect(preview).toHaveText("夏日创意市集");
    expect(await matrices(preview)).toEqual(original);
  } finally {
    if (imported) await request.delete(api + imported);
    await doc.remove();
  }
});

test("窄屏艺术字、竖排改字、超长回退和只读限制", async ({
  page,
  request,
}, info) => {
  const doc = await setup(page, request);
  try {
    await tab(page, "插入");
    await page.setViewportSize({ width: 360, height: 740 });
    const menu = await palette(page, "插入文本框");
    const last = tile(menu, "向下级联");
    await last.scrollIntoViewIfNeeded();
    await expect(last).toBeInViewport({ ratio: 0.95 });
    await info.attach("art-mobile.png", {
      body: await page.screenshot(),
      contentType: "image/png",
    });
    await doc.transact(() => last.click());
    await page.setViewportSize({ width: 1440, height: 960 });
    const text = page.getByLabel("文本框内容");
    await text.click();
    const svg = page.locator(".shape-frame svg.document-shape");
    await doc.transact(() =>
      page.getByLabel("文字方向", { exact: true }).selectOption("vertical"),
    );
    await expect(svg).toHaveAttribute("data-text-box", "vertical");
    const write = (value: string) =>
      doc.transact(async () => {
        await text.fill(value);
        await text.blur();
      });
    const content = "甲👩‍💻乙\né春";
    await write(content);
    await expect(svg.locator("text")).toHaveText(["甲", "👩‍💻", "乙", "é", "春"]);
    const long = "字".repeat(1025);
    const fallback = await write(long);
    expect(boxes(fallback.model)[0]).toMatchObject({
      label: long,
      textWarp: "textCascadeDown",
    });
    await expect(svg.locator("text[transform]")).toHaveCount(0);
    await text.click();
    await expect(page.getByText(/内容过长，已按普通文本框显示/)).toBeVisible();
    const restored = await write(content);
    await expect(svg.locator("text[transform]")).toHaveCount(5);
    await tab(page, "审阅");
    await page.getByRole("button", { name: "限制编辑", exact: true }).click();
    await page
      .getByRole("dialog", { name: "限制编辑" })
      .getByRole("button", { name: "仅本窗口只读" })
      .click();
    await expect(text).toHaveCount(0);
    await expect(svg.locator("text[transform]")).toHaveCount(5);
    await expect(
      page.getByRole("button", { name: label, exact: true }),
    ).toHaveCount(0);
    expect((await doc.read()).model).toEqual(restored.model);
  } finally {
    await doc.remove();
  }
});

test("艺术字跨节移动后保留形状、节边界及 Word 回读位置，可一次撤销", async ({
  page,
  request,
}) => {
  const doc = await setup(page, request);
  let imported = "";
  try {
    await select(doc.body, 3, 3);
    await tab(page, "页面");
    const split = await doc.transact(async () => {
      await page.locator(".doc-ribbon__card").getByRole("button", { name: "分隔符", exact: true }).click();
      await page.getByRole("menuitem", { name: "下一页分节符", exact: true }).click();
    });
    const [first, last] = split.model.root;
    await doc.body.click();
    await page.keyboard.press("End");
    await tab(page, "插入");
    const added = await doc.transact(async () =>
      tile(await palette(page, "插入文本框"), "上弧").click(),
    );
    const id = added.model.root[1]!;
    expect(added.model.root).toEqual([first, id, last]);
    await tab(page, "开始");
    const title = "第二节的活动安排";
    const edited = await doc.transact(async () => {
      const text = page.getByLabel("文本框内容");
      await text.fill(title);
      await text.press("Control+Enter");
    });
    await page.getByLabel("文本框内容").click();
    const moved = await doc.transact(() => page.getByLabel("移动文本框").press("Alt+ArrowDown"));
    expect(moved.model.root).toEqual([first, last, id]);
    expect(moved.model.pageSemantics.sections.map(section => section.startBlockId)).toEqual([first, last]);
    const second = page.locator(".block-editor__page[data-section-id]").nth(1);
    const art = second.locator('svg[data-text-warp="textArchUpPour"]');
    await page.reload();
    await expect(art).toHaveText(title);
    const file = await request.get(doc.url + "/export/docx");
    expect(file.ok()).toBeTruthy();
    const res = await request.post(api + "import", {
      multipart: { file: {
        name: "section-art.docx",
        mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        buffer: await file.body(),
      } },
    });
    expect(res.ok()).toBeTruthy();
    imported = (await res.json()).id;
    expect((await doc.transact(() => doc.button("撤销").click())).model).toEqual(edited.model);
    await page.goto("/?doc=" + imported);
    await expect(page.locator(".block-editor__page[data-section-id]")).toHaveCount(2);
    await expect(art).toHaveText(title);
    await expect(second.getByLabel("文本框内容")).toHaveValue(title);
  } finally {
    if (imported) await request.delete(api + imported);
    await doc.remove();
  }
});
