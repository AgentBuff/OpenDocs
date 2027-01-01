import { actorHeaders, actorSession } from "../support/officeIdentity.js";
import { expect, test, type Page, type Locator } from "@playwright/test";
import { readFile } from "node:fs/promises";
import { unzipSync } from "fflate";
import { api, select, setup } from "../support/formattedDocument.js";
import { checkedControl } from "../support/toolbarChecks.js";
import type { DocumentModel } from "@open-office/schema/artifact";

function frame(model: DocumentModel) {
  const found = model.blocks.find(
    (b) => b.data.type === "extension" && b.data.data.typeId === "oo.shape",
  );
  if (found?.data.type !== "extension") throw Error("未找到文本框");
  return found.data.data.raw as Record<string, unknown>;
}
const tab = (p: Page, name: string) =>
  p.getByRole("tab", { name, exact: true }).click();
async function insert(page: Page, vertical = false) {
  await tab(page, "插入");
  await page.getByRole("button", { name: "文本框", exact: true }).click();
  await page
    .getByRole("menuitem", {
      name: vertical ? "竖排文本框" : "横排文本框",
      exact: true,
    })
    .click();
  await tab(page, "开始");
}
async function drag(
  page: Page,
  handle: Locator,
  dx: number,
  dy: number,
  cancel = false,
) {
  await handle.hover();
  const rect = (await handle.boundingBox())!;
  const x = rect.x + rect.width / 2,
    y = rect.y + rect.height / 2;
  await page.mouse.move(x, y);
  await page.mouse.down();
  await page.mouse.move(x + dx, y + dy, { steps: 6 });
  if (cancel) await page.keyboard.press("Escape");
  await page.mouse.up();
}
const mark = (name: string) => checkedControl("文档", "文本框格式", name);
test("框内编辑、格式、拖动定位、调整尺寸、撤销和只读限制", async ({
  page,
  request,
  browser,
}, info) => {
  const doc = await setup(page, request);
  try {
    const first = await doc.transact(() => insert(page));
    const card = page.getByRole("group", { name: "文本框块" });
    const text = card.getByLabel("文本框内容");
    const svg = card.locator("svg.document-shape");
    const bar = card.getByRole("group", { name: "文本框格式" });
    const button = (name: string) =>
      card.getByRole("button", { name, exact: true });
    const field = (name: string) => card.getByLabel(name, { exact: true });
    const change = async (
      name: string,
      patch: Record<string, unknown>,
      action: () => Promise<unknown>,
    ) => {
      if (!(await bar.isVisible())) await text.click();
      const result = await doc.transact(action);
      expect(frame(result.model)).toMatchObject(patch);
      mark(name);
      return result;
    };
    await text.fill("取消输入");
    await text.press("Escape");
    await expect(text).toHaveValue("");
    expect((await doc.read()).revision).toEqual(first.revision);
    const label = "协作计划\n本周完成初稿";
    await text.fill("协作计划");
    await text.press("Enter");
    await page.keyboard.insertText("本周完成初稿");
    await expect(text).toHaveValue(label);
    await change("文本框内容", { label }, () => text.press("Control+Enter"));
    await expect(svg.locator("text")).toHaveText(["协作计划", "本周完成初稿"]);
    await text.click();
    for (const [name, key, n] of [
      ["文本框宽度", "width", 306],
      ["文本框高度", "height", 140],
      ["文本框字号", "fontPx", 20],
    ] as const) {
      await change(name, { [key]: n }, async () => {
        await field(name).fill(String(n));
        await field(name).press("Enter");
      });
    }
    for (const [name, key] of [
      ["加粗", "bold"],
      ["倾斜", "italic"],
      ["虚线", "dashed"],
      ["无填充", "noFill"],
      ["无轮廓", "noStroke"],
    ] as const) {
      await change(name, { [key]: true }, () => button(name).click());
      await expect(button(name)).toHaveAttribute("aria-pressed", "true");
    }
    await expect(svg.locator("rect")).toHaveAttribute("fill", "none");
    await expect(svg.locator("rect")).toHaveAttribute("stroke", "none");
    for (const [name, key, c] of [
      ["文本框填充颜色", "fill", "#eff6ff"],
      ["文本框轮廓颜色", "stroke", "#2563eb"],
      ["文本框文字颜色", "ink", "#173182"],
    ] as const) {
      await change(name, { [key]: c }, () => field(name).fill(c));
    }
    for (const [name, key, val] of [
      ["文本框线宽", "weight", 3],
      ["框内文字对齐", "textAlign", "center"],
      ["文本框对齐", "align", "right"],
    ] as const) {
      await change(name, { [key]: val }, () =>
        field(name).selectOption(String(val)),
      );
    }
    await expect(svg.locator("rect")).toHaveAttribute(
      "stroke-dasharray",
      "9 6",
    );
    await change("文字方向", { vertical: true, width: 140, height: 306 }, () =>
      field("文字方向").selectOption("vertical"),
    );
    await expect(svg).toHaveAttribute("data-text-box", "vertical");
    await expect(svg.locator("g")).toHaveAttribute(
      "writing-mode",
      "vertical-rl",
    );
    await change("适应文字", { width: 78 }, () => button("适应文字").click());
    await change("重置位置", { offsetX: 0, offsetY: 0, align: "left" }, () =>
      button("重置位置").click(),
    );
    const start = await doc.read();
    const handle = button("移动文本框");
    // Formatting can scroll the move grip behind the ribbon. Measure after scrolling.
    await handle.hover();
    const orig = (await svg.boundingBox())!;
    await drag(page, handle, 37, 38, true);
    expect(await doc.read()).toEqual(start);
    const moved = await change("移动文本框", { offsetX: 54, offsetY: 33 }, () =>
      drag(page, handle, 54, 33),
    );
    const after = (await svg.boundingBox())!;
    expect(after.x - orig.x).toBeCloseTo(54, 0);
    expect(after.y - orig.y).toBeCloseTo(33, 0);
    expect(
      (await doc.transact(() => doc.button("撤销").click())).model,
    ).toEqual(start.model);
    expect(
      (await doc.transact(() => doc.button("重做").click())).model,
    ).toEqual(moved.model);
    await text.click();
    await change("移动文本框", { offsetY: 43 }, () =>
      handle.press("Shift+ArrowDown"),
    );
    await change("调整文本框大小", { width: 108, height: 326 }, () =>
      drag(page, button("调整文本框大小"), 30, 20),
    );
    const before = await doc.read();
    await info.attach("frame.png", {
      body: await page.screenshot(),
      contentType: "image/png",
    });
    const deleted = await doc.transact(() => button("删除文本框块").click());
    expect(deleted.model.blocks.some((b) => b.data.type === "extension")).toBe(
      false,
    );
    await doc.transact(() => doc.button("撤销").click());
    expect((await doc.read()).model).toEqual(before.model);
    mark("删除文本框块");
    await page.reload();
    await expect(text).toHaveValue(label);
    await expect(svg).toHaveAttribute("viewBox", "0 0 108 326");
    const user = "box-viewer";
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
      const rendered = viewer.locator(".document-reader svg.document-shape");
      await expect(rendered.locator("text")).toHaveText([
        "协作计划",
        "本周完成初稿",
      ]);
      await expect(rendered).toHaveCSS("margin-top", "43px");
      await expect(rendered).toHaveCSS("margin-left", "54px");
      await expect(
        viewer.locator(".shape-bar,.shape-text-editor,.shape-move"),
      ).toHaveCount(0);
    } finally {
      await viewer.close();
    }
    await tab(page, "审阅");
    await page.getByRole("button", { name: "限制编辑", exact: true }).click();
    await page
      .getByRole("dialog", { name: "限制编辑" })
      .getByRole("button", { name: "仅本窗口只读" })
      .click();
    await expect(text).toHaveCount(0);
    await expect(handle).toHaveCount(0);
    await expect(bar).toHaveCount(0);
    await tab(page, "插入");
    await expect(
      page.getByRole("button", { name: "文本框", exact: true }),
    ).toBeDisabled();
    expect((await doc.read()).model).toEqual(before.model);
  } finally {
    await doc.remove();
  }
});

test("竖排文本框跨格式保留文字、位置和可编辑性", async ({
  page,
  request,
}, info) => {
  const doc = await setup(page, request);
  let importedId = "";
  try {
    await doc.transact(() => insert(page, true));
    const card = page.getByRole("group", { name: "文本框块" });
    const text = card.getByLabel("文本框内容");
    const label = "项目进展\n本周评审\n完成交付";
    await doc.transact(async () => {
      await text.fill(label);
      await text.blur();
    });
    await text.click();
    for (const [name, c] of [
      ["填充", "#ffedcf"],
      ["轮廓", "#b45309"],
      ["文字", "#1635af"],
    ] as const) {
      await doc.transact(() =>
        card.getByLabel("文本框" + name + "颜色").fill(c),
      );
    }
    await doc.transact(() => card.getByLabel("文本框线宽").selectOption("3"));
    await doc.transact(() => drag(page, card.getByLabel("移动文本框"), 46, 24));
    const before = await doc.read();
    expect(frame(before.model)).toMatchObject({
      vertical: true,
      label,
      offsetX: 46,
      offsetY: 24,
    });
    const exported = async (name: string, ext: string, contentType: string) => {
      const isMenu = ext === "docx" || ext === "html";
      if (isMenu) await doc.button("PDF转换").click();
      const [download] = await Promise.all([
        page.waitForEvent("download"),
        page
          .getByRole(isMenu ? "menuitem" : "button", { name, exact: true })
          .click(),
      ]);
      const body = await readFile(await download.path());
      await info.attach("box." + ext, { body, contentType });
      return body;
    };
    const png = await exported("生成图片", "png", "image/png");
    async function blue(bytes: Buffer) {
      return page.evaluate(async (base64) => {
        const image = new Image();
        image.src = "data:image/png;base64," + base64;
        await image.decode();
        const canvas = document.createElement("canvas");
        canvas.width = image.width;
        canvas.height = image.height;
        const ctx = canvas.getContext("2d")!;
        ctx.drawImage(image, 0, 0);
        const pixels = ctx.getImageData(0, 0, image.width, image.height).data;
        let ink = 0,
          fill = 0,
          minX = image.width,
          minY = image.height,
          maxX = 0,
          maxY = 0;
        for (let i = 0; i < pixels.length; i += 4) {
          const r = pixels[i]!,
            g = pixels[i + 1]!,
            b = pixels[i + 2]!;
          if (b - r > 90 && g < 110) ink++;
          if (r === 255 && g === 237 && b === 207) {
            fill++;
            const x = (i / 4) % image.width,
              y = Math.floor(i / 4 / image.width);
            minX = Math.min(x, minX);
            minY = Math.min(y, minY);
            maxX = Math.max(x, maxX);
            maxY = Math.max(y, maxY);
          }
        }
        return { ink, fill, minX, minY, w: maxX - minX, h: maxY - minY };
      }, bytes.toString("base64"));
    }
    const stats = await blue(png);
    expect(stats.ink).toBeGreaterThan(200);
    expect(stats.fill).toBeGreaterThan(80000);
    expect(stats.minX).toBeGreaterThanOrEqual(220);
    expect(stats.h).toBeGreaterThan(490);
    checkedControl("文档", "开始", "生成图片");
    const html = await exported("导出网页 (.html)", "html", "text/html");
    const view = await page.context().newPage();
    try {
      await view.setContent(html.toString("utf8"));
      const frame = view.locator(".oo-text-box");
      await expect(frame).toHaveCSS("writing-mode", "vertical-rl");
      await expect(frame).toHaveCSS("color", "rgb(22, 53, 175)");
      expect(await frame.textContent()).toEqual(label);
      await expect(view.locator(".oo-shape")).toHaveCSS("padding-left", "46px");
    } finally {
      await view.close();
    }
    checkedControl("文档", "PDF 转换", "导出网页 (.html)");
    const mimeType =
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
    const buffer = await exported("导出 Word (.docx)", "docx", mimeType);
    const imported = await request.post(api + "import", {
      multipart: { file: { name: "box.docx", mimeType, buffer } },
    });
    expect(imported.ok()).toBeTruthy();
    importedId = (await imported.json()).id;
    const opened = await page.context().newPage();
    try {
      await opened.goto("/?doc=" + importedId);
      const field = opened.getByLabel("文本框内容");
      await expect(field).toHaveValue(label);
      const model = async () =>
        (await (await request.get(api + importedId + "/snapshot")).json())
          .artifact.payload.data as DocumentModel;
      expect(frame(await model())).toMatchObject(frame(before.model));
      await field.fill("重新编辑\n第二列");
      await field.blur();
      await expect
        .poll(async () => frame(await model()).label)
        .toBe("重新编辑\n第二列");
      await opened.reload();
      await expect(field).toHaveValue("重新编辑\n第二列");
    } finally {
      await opened.close();
    }
    checkedControl("文档", "PDF 转换", "导出 Word (.docx)");
    await page.getByRole("button", { name: "分页预览", exact: true }).click();
    const panel = page.getByRole("dialog", { name: "分页预览" });
    const preview = panel.locator(
      ".document-preview__paper svg.document-shape",
    );
    await expect(preview.locator("text")).toHaveText(label.split("\n"));
    await expect(preview).toHaveCSS("margin-top", "24px");
    await expect(preview).toHaveCSS("margin-left", "46px");
    const ofd = await exported("导出 OFD", "ofd", "application/ofd");
    const images = Object.entries(unzipSync(ofd)).filter(([path]) =>
      path.endsWith(".png"),
    );
    expect(images).toHaveLength(1);
    const embedded = await blue(Buffer.from(images[0]![1]));
    expect(embedded.ink).toBeGreaterThan(200);
    expect(embedded.fill).toBeGreaterThan(80000);
    checkedControl("文档", "分页预览", "导出 OFD");
    await info.attach("box-print.png", {
      body: await preview.screenshot(),
      contentType: "image/png",
    });
    expect(await doc.read()).toEqual(before);
  } finally {
    if (importedId) await request.delete(api + importedId);
    await doc.remove();
  }
});

test("插入后直接输入、组合键、自动扩高与窄屏定位", async ({
  page,
  request,
}, info) => {
  const doc = await setup(page, request);
  try {
    const initial = await doc.read();
    await doc.transact(async () => {
      await tab(page, "插入");
      await page.getByRole("button", { name: "文本框", exact: true }).click();
      await page
        .getByRole("menuitem", { name: "横排文本框", exact: true })
        .click();
    });
    const text = page.getByLabel("文本框内容");
    await expect(text).toBeFocused();
    const value = [
      "工作安排",
      "周一　提交方案",
      "周二　确认工期",
      "周三　补充材料",
      "周四　联合调试",
      "周五　发布",
    ].join("\n");
    await page.keyboard.insertText(value);
    for (const key of ["b", "i"]) {
      const state = await doc.transact(() => text.press("Control+" + key));
      expect(frame(state.model)[key === "b" ? "bold" : "italic"]).toBe(true);
      await expect(text).toHaveValue(value);
    }
    const saved = await doc.transact(() => text.press("Control+s"));
    expect(frame(saved.model).label).toBe(value);
    expect(Number(frame(saved.model).height)).toBeGreaterThan(110);
    expect(initial.content).toEqual(saved.content);
    await text.click();
    const handle = page.getByLabel("移动文本框");
    const before = await doc.transact(() => drag(page, handle, 180, 26));
    expect(frame(before.model)).toMatchObject({ offsetX: 180, offsetY: 26 });
    const outline = page.getByRole("complementary", { name: "文档目录" });
    await expect(outline).toBeVisible();
    await page.setViewportSize({ width: 390, height: 844 });
    await expect(outline).toBeHidden();
    await page.reload();
    await expect(text).toHaveValue(value);
    await expect(outline).toBeHidden();
    await page.getByRole("button", { name: "目录", exact: true }).click();
    await expect(outline).toBeVisible();
    await outline.getByRole("button", { name: "关闭目录" }).click();
    await expect(outline).toBeHidden();
    const frameEl = page.locator(".shape-frame");
    const bounds = await frameEl.evaluate((el) => ({
      left: el.getBoundingClientRect().left,
      right: el.getBoundingClientRect().right,
      parent: el.parentElement!.getBoundingClientRect().right,
    }));
    expect(bounds.right).toBeLessThanOrEqual(bounds.parent + 1);
    await text.click();
    await expect(page.getByRole("group", { name: "文本框格式" })).toBeVisible();
    await info.attach("box-phone.png", {
      body: await page.screenshot(),
      contentType: "image/png",
    });
    await page.setViewportSize({ width: 1440, height: 960 });
    await text.blur();
    await expect(frameEl.locator("text")).toHaveCount(6);
    expect(await doc.read()).toEqual(before);
  } finally {
    await doc.remove();
  }
});

test("手机端标题、分享、预览和缩放操作可见可用", async ({
  page,
  request,
}, info) => {
  const doc = await setup(page, request);
  try {
    const initial = await doc.read();
    const status = page.getByRole("contentinfo", { name: "文档状态栏" });
    const control = (name: string) =>
      status.getByRole("button", { name, exact: true });
    const top = page.locator(".editor__topbar");
    for (const width of [720, 390, 320]) {
      await page.setViewportSize({ width, height: 844 });
      await expect(
        page.getByRole("complementary", { name: "文档目录" }),
      ).toBeHidden();
      for (const item of [
        top.getByLabel("文档标题"),
        top.getByRole("button", { name: "分享", exact: true }),
        control("大纲"),
        control("分页预览"),
        control("字数统计"),
        control("缩小页面"),
        control("放大页面"),
        status.locator(".statusbar__revision"),
      ]) {
        await expect(item).toBeInViewport({ ratio: 0.98 });
        const rect = (await item.boundingBox())!;
        expect(rect.x).toBeGreaterThanOrEqual(0);
        expect(rect.x + rect.width).toBeLessThanOrEqual(width);
      }
      await control("放大页面").click();
      await expect(control("重置缩放为 100%")).toHaveText("110%");
      await control("重置缩放为 100%").click();
      await expect(control("重置缩放为 100%")).toHaveText("100%");
      if (width === 320)
        await info.attach("box-small.png", {
          body: await page.screenshot(),
          contentType: "image/png",
        });
    }
    await control("分页预览").click();
    await expect(page.getByRole("dialog", { name: "分页预览" })).toBeVisible();
    await page.keyboard.press("Escape");
    expect(await doc.read()).toEqual(initial);
  } finally {
    await doc.remove();
  }
});

test("跨段移动文本框，左右环绕、分页、撤销和导出", async ({
  page,
  request,
}, info) => {
  const doc = await setup(page, request);
  try {
    const paragraphs = page.locator(".block-row__content");
    await doc.transact(() => doc.body.fill("项目评审安排"));
    await doc.transact(() =>
      doc.body.press("End").then(() => page.keyboard.press("Enter")),
    );
    // Include a full line below the float even on systems with narrower CJK font metrics.
    const story =
      "这次评审只讨论两个问题。用户在手机上能否直接填写表单？断网以后，已填写的内容能否在恢复连接时完整保存？请各组带上一份匿名样例，现场从打开链接开始，演示填写、保存和重新打开的全过程。设计组记录在哪一步需要额外说明，研发组同步检查各端保存的数据。对于还不能复现的问题，请注明设备型号、浏览器和操作顺序。会后由项目负责人整理结论，周五前确认修复日期和回归范围。对于无法现场处理的问题，请在会后补上对应的截图和操作记录，标明问题首次出现的版本，并附上临时处理方法与下一次验证的时间。复核通过以后再关闭相关任务。";
    await doc.transact(() => paragraphs.nth(1).fill(story));
    await doc.transact(async () => {
      await doc.button("调整行距").click();
      await page
        .getByRole("menuitem", { name: "1.5 倍行距", exact: true })
        .click();
    });
    await doc.transact(() => insert(page));
    const card = page.getByRole("group", { name: "文本框块" });
    const text = card.getByLabel("文本框内容");
    await doc.transact(async () => {
      await text.fill("本周议程\n周三 14:00\n设计与研发联合评审");
      await text.blur();
    });
    await text.click();
    const handle = card.getByLabel("移动文本框");
    const wrap = card.getByLabel("文本框文字环绕");
    await doc.transact(async () => {
      const w = card.getByLabel("文本框宽度");
      await w.fill("210");
      await w.press("Enter");
    });
    const positioned = await doc.transact(() => drag(page, handle, 28, 18));
    // Editing the width can scroll the first paragraph behind the ribbon.
    // Pointer hit testing needs both the handle and the target on screen.
    const showDragTargets = async () => {
      await doc.body.evaluate(node => node.scrollIntoView({block:"start",behavior:"instant"}));
      await expect(doc.body).toBeInViewport();
      await expect(handle).toBeInViewport();
    };
    // drag() starts at the handle centre. Target the lower/upper quarter of
    // the actual paragraph so changes in line height cannot flip the drop side.
    const dropOnFirst = async (after: boolean) => {
      await showDragTargets();
      const original = (await handle.boundingBox())!;
      const para = (await doc.body.boundingBox())!;
      const y = para.y + para.height * (after ? 0.75 : 0.25);
      return drag(page, handle, 45, y - original.y - original.height / 2);
    };
    const after = await doc.transact(() => dropOnFirst(true));
    expect(after.model.root).toEqual([
      positioned.model.root[0], positioned.model.root[2], positioned.model.root[1],
    ]);
    expect(
      (await doc.transact(() => doc.button("撤销").click())).model,
    ).toEqual(positioned.model);
    await text.click();
    const shifted = await doc.transact(() => dropOnFirst(false));
    expect(shifted.model.root[0]).toBe(positioned.model.root.at(-1));
    expect(frame(shifted.model)).toMatchObject({ offsetX: 73, offsetY: 0 });
    expect(
      (await doc.transact(() => doc.button("撤销").click())).model,
    ).toEqual(positioned.model);
    await text.click();
    const before = await doc.transact(() => wrap.selectOption("left"));
    expect(frame(before.model)).toMatchObject({
      wrapSide: "left",
      align: "left",
    });
    await showDragTargets();
    const target = await doc.body.boundingBox(),
      start = await handle.boundingBox();
    const move = async (cancel = false) =>
      drag(
        page,
        handle,
        target!.x - start!.x + 55,
        target!.y + target!.height / 4 - start!.y - start!.height / 2,
        cancel,
      );
    await move(true);
    expect(await doc.read()).toEqual(before);
    const moved = await doc.transact(() => move());
    expect(moved.model.root).toEqual([
      before.model.root[2],
      ...before.model.root.slice(0, 2),
    ]);
    expect(
      (await doc.transact(() => doc.button("撤销").click())).model,
    ).toEqual(before.model);
    expect(
      (await doc.transact(() => doc.button("重做").click())).model,
    ).toEqual(moved.model);
    const svg = card.locator("svg.document-shape");
    async function layout(side: "left" | "right") {
      const drawing = (await svg.boundingBox())!;
      const run = async (i: number) =>
        paragraphs.nth(i).evaluate((el) => {
          const r = document.createRange();
          r.selectNodeContents(el);
          return Array.from(r.getClientRects())
            .filter((b) => b.width > 0)
            .map((b) => ({ left: b.left, right: b.right, y: b.y }));
        });
      const first = (await run(0))[0]!,
        lines = await run(1);
      expect(first.y).toBeLessThan(drawing.y + 30);
      expect(lines[0]!.y).toBeLessThan(drawing.y + drawing.height);
      const beside = lines.filter((r) => r.y < drawing.y + drawing.height - 8);
      for (const r of [first, ...beside]) {
        if (side === "left")
          expect(r.left).toBeGreaterThan(drawing.x + drawing.width + 5);
        else expect(r.right).toBeLessThan(drawing.x - 5);
      }
      const below = lines.filter((r) => r.y > drawing.y + drawing.height);
      expect(
        below.some(
          (r) =>
            r.left < drawing.x + 10 && r.right > drawing.x + drawing.width - 20,
        ),
      ).toBe(true);
    }
    await expect(async () => layout("left")).toPass({ timeout: 5000 });
    const capture = async (name: string) =>
      info.attach(name + ".png", {
        body: await page
          .locator(".block-editor__page-body")
          .first()
          .screenshot(),
        contentType: "image/png",
      });
    await capture("wrap-left");
    await text.click();
    const right = await doc.transact(() => wrap.selectOption("right"));
    expect(frame(right.model)).toMatchObject({
      wrapSide: "right",
      align: "right",
    });
    mark("文本框文字环绕");
    await page.reload();
    await expect(svg).toBeVisible();
    await expect(async () => layout("right")).toPass({ timeout: 5000 });
    await capture("wrap-right");
    await page.setViewportSize({ width: 320, height: 760 });
    await expect(page.locator("[data-beside-frame]")).toHaveCount(0);
    expect((await doc.body.boundingBox())!.width).toBeLessThanOrEqual(320);
    expect((await doc.body.boundingBox())!.y).toBeGreaterThanOrEqual(
      (await svg.boundingBox())!.y + (await svg.boundingBox())!.height,
    );
    await page.setViewportSize({ width: 1440, height: 960 });
    await expect(async () => layout("right")).toPass({ timeout: 5000 });
    expect((await doc.read()).model).toEqual(right.model);
    await tab(page, "视图");
    await page.getByRole("button", { name: "分页视图", exact: true }).click();
    await expect(page.locator(".block-editor__stage")).toHaveAttribute(
      "data-sheet-count",
      /^[1-9]/,
    );
    await expect(async () => layout("right")).toPass({ timeout: 5000 });
    await capture("wrap-paged");
    await doc.transact(() => handle.press("Alt+ArrowDown"));
    expect((await doc.read()).model.root[1]).toBe(right.model.root[0]);
    await doc.transact(() => handle.press("Alt+ArrowUp"));
    expect((await doc.read()).model).toEqual(right.model);
    await expect(async () => layout("right")).toPass({ timeout: 5000 });
    await tab(page, "开始");
    for (const [name, ext] of [
      ["生成图片", "png"],
      ["导出 Word (.docx)", "docx"],
      ["导出网页 (.html)", "html"],
    ] as const) {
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
      const bytes = await readFile(await download.path());
      if (ext === "docx") {
        const xml = Buffer.from(
          unzipSync(bytes)["word/document.xml"]!,
        ).toString();
        expect(xml).toContain('<wp:wrapSquare wrapText="left"');
        expect(xml).toContain("<wp:align>right</wp:align>");
      }
      if (ext === "png") {
        const counts = await page.evaluate(async (data) => {
          const image = new Image();
          image.src = "data:image/png;base64," + data;
          await image.decode();
          const canvas = document.createElement("canvas");
          canvas.width = image.width;
          canvas.height = image.height;
          const ctx = canvas.getContext("2d")!;
          ctx.drawImage(image, 0, 0);
          const pixels = ctx.getImageData(0, 0, image.width, image.height).data;
          // Locate the actual outline and check for text beside and below it.
          const bounds = {
            left: image.width,
            right: 0,
            top: image.height,
            bottom: 0,
          };
          for (let i = 0; i < pixels.length; i += 4) {
            if (
              pixels[i] !== 100 ||
              pixels[i + 1] !== 116 ||
              pixels[i + 2] !== 139
            )
              continue;
            const x = (i / 4) % image.width,
              y = Math.floor(i / 4 / image.width);
            bounds.left = Math.min(bounds.left, x);
            bounds.right = Math.max(bounds.right, x);
            bounds.top = Math.min(bounds.top, y);
            bounds.bottom = Math.max(bounds.bottom, y);
          }
          const { left, right, top, bottom } = bounds;
          let gap = 0,
            beside = 0,
            below = 0;
          for (let y = top; y < image.height; y++) {
            for (let x = 0; x < right; x++) {
              if (pixels[(y * image.width + x) * 4]! > 80) continue;
              if (y > bottom && x > left) below++;
              if (y <= bottom && x < left - 24) beside++;
              if (y <= bottom && x >= left - 16 && x < left) gap++;
            }
          }
          return { gap, beside, below, width: right - left };
        }, bytes.toString("base64"));
        expect(counts.width).toBeGreaterThan(410);
        expect(counts.beside).toBeGreaterThan(200);
        expect(counts.gap).toBe(0);
        expect(counts.below).toBeGreaterThan(100);
      }
      if (ext === "html") {
        const view = await page.context().newPage();
        try {
          await view.setContent(bytes.toString());
          await expect(view.locator(".oo-shape")).toHaveCSS("float", "right");
          await view.evaluate(() => document.fonts.ready.then(() => undefined));
          const rect = (await view.locator(".oo-text-box").boundingBox())!;
          const lines = await view
            .locator("article p")
            .last()
            .evaluate((el) => {
              const range = document.createRange();
              range.selectNodeContents(el);
              return Array.from(range.getClientRects(), (r) => ({
                x: r.right,
                y: r.top,
              }));
            });
          expect(
            lines.some((r) => r.y < rect.y + rect.height && r.x < rect.x),
          ).toBe(true);
          expect(
            lines.some((r) => r.y > rect.y + rect.height && r.x > rect.x + 20),
            "正文应在文本框下方恢复通栏 " + JSON.stringify({ rect, lines }),
          ).toBe(true);
        } finally {
          await view.close();
        }
      }
      await info.attach("wrap." + ext, {
        body: bytes,
        contentType:
          ext === "png"
            ? "image/png"
            : ext === "html"
              ? "text/html"
              : "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      });
    }
    await tab(page, "视图");
    await page
      .getByRole("tabpanel", { name: "视图" })
      .getByRole("button", { name: "分页预览", exact: true })
      .click();
    const paper = page.locator(".document-preview__paper").first();
    await expect(paper.locator("svg.document-shape").locator("..")).toHaveCSS(
      "float",
      "right",
    );
    // Font loading and the first ResizeObserver pass replace the measured
    // sheet. Read the final geometry and capture the page region directly.
    await page.evaluate(async () => {
      await document.fonts.ready;
      await new Promise<void>((resolve) =>
        requestAnimationFrame(() => requestAnimationFrame(() => resolve())),
      );
    });
    const box = (await paper.boundingBox())!;
    const ink = (await paper.locator("svg.document-shape").boundingBox())!;
    expect(ink.x).toBeGreaterThan(box.x + box.width / 2);
    const paragraph = paper.locator("p").filter({ hasText: story }).first();
    await expect(paragraph).toBeVisible();
    const lines = await paragraph.evaluate((el) => {
      const range = document.createRange();
      range.selectNodeContents(el);
      return Array.from(range.getClientRects(), (rect) => ({
        right: rect.right,
        top: rect.top,
      }));
    });
    expect(
      lines.some((r) => r.top < ink.y + ink.height && r.right < ink.x),
    ).toBe(true);
    expect(
      lines.some((r) => r.top > ink.y + ink.height && r.right > ink.x + 20),
    ).toBe(true);
    await info.attach("wrap-preview.png", {
      body: await page.screenshot({
        clip: { ...box, height: Math.min(box.height, 480) },
      }),
      contentType: "image/png",
    });
  } finally {
    await doc.remove();
  }
});

test("文本框拖到下一节首段前时保留两节，重开和键盘移回按同一事务撤销", async ({page,request}) => {
  await page.setViewportSize({width:1440,height:2700});
  const doc = await setup(page,request);
  try {
    await select(doc.body,3,3);
    await tab(page,"页面");
    const split = await doc.transact(async () => {
      await page.locator(".doc-ribbon__card").getByRole("button",{name:"分隔符",exact:true}).click();
      await page.getByRole("menuitem",{name:"下一页分节符",exact:true}).click();
    });
    const [first,last] = split.model.root;
    await doc.body.click();
    await page.keyboard.press("End");
    const added = await doc.transact(() => insert(page));
    const id = added.model.root[1]!;
    expect(added.model.root).toEqual([first,id,last]);
    const card = page.getByRole("group",{name:"文本框块"});
    await card.getByLabel("文本框内容").click();
    const handle = card.getByLabel("移动文本框");
    const pages = page.locator(".block-editor__page[data-section-id]");
    await expect(pages).toHaveCount(2);
    const target = pages.nth(1).locator(".block-row__content").first();
    const rect = (await target.boundingBox())!;
    const original = (await handle.boundingBox())!;
    const moved = await doc.transact(() => drag(page, handle,
      rect.x + 32 - original.x - original.width / 2, rect.y + 3 - original.y - original.height / 2));
    expect(moved.model.pageSemantics.sections.map(section=>section.startBlockId)).toEqual([first,id]);
    await page.reload();
    await expect(pages.nth(1).getByRole("group",{name:"文本框块"})).toBeVisible();
    await card.getByLabel("文本框内容").click();
    const back = await doc.transact(() => handle.press("Alt+ArrowUp"));
    expect(back.model.root).toEqual([id,first,last]);
    expect(back.model.pageSemantics.sections.map(section=>section.startBlockId)).toEqual([id,last]);
    expect((await doc.transact(() => doc.button("撤销").click())).model).toEqual(moved.model);
    expect((await doc.transact(() => doc.button("撤销").click())).model).toEqual(added.model);
  } finally { await doc.remove(); }
});
