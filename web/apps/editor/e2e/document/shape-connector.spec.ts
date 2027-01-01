import { actorHeaders, actorSession } from "../support/officeIdentity.js";
import { readFile, writeFile, mkdir } from "node:fs/promises";
import { pathToFileURL } from "node:url";
import { execFile } from "node:child_process";
import { promisify } from "node:util";
import {
  test,
  expect,
  type Page,
  type APIRequestContext,
} from "@playwright/test";
import { strFromU8, unzipSync } from "fflate";
import { api, setup } from "../support/formattedDocument.js";
import { checkedControl } from "../support/toolbarChecks.js";

async function diagram(page: Page, request: APIRequestContext) {
  await page.setViewportSize({ width: 1400, height: 1150 });
  const doc = await setup(page, request);
  try {
    await doc.body.click();
    await page.getByRole("tab", { name: "插入", exact: true }).click();
    for (const name of ["矩形", "圆角矩形"]) {
      await page.getByRole("button", { name: "形状", exact: true }).click();
      const menu = page.getByRole("menu", { name: "插入形状", exact: true });
      await doc.transact(() =>
        menu.getByRole("menuitem", { name, exact: true }).first().click(),
      );
    }
    const cards = page.getByRole("group", { name: "形状图形块", exact: true });
    const source = cards.first(),
      target = cards.last();
    const toggle = source.getByRole("button", { name: "连接形状" });
    await source.focus();
    await toggle.click();
    const ids = await page
      .locator("[data-shape-frame]")
      .evaluateAll((nodes) =>
        nodes.map((n) => n.getAttribute("data-shape-frame")!),
      );
    expect(ids).toHaveLength(2);
    return {
      doc,
      source,
      target,
      toggle,
      ids,
      line: page.locator(".shape-connections polyline"),
    };
  } catch (error) {
    await doc.remove();
    throw error;
  }
}

test("拖动端点吸附、取消、缩放、调整目标宽度和撤销", async ({
  page,
  request,
}) => {
  const { doc, source, target, toggle, ids, line } = await diagram(
    page,
    request,
  );
  try {
    const before = await doc.read();
    async function drag(cancel = false) {
      const a = (await source
        .getByRole("button", { name: "从右侧连线" })
        .boundingBox())!;
      const b = (await target.locator(".shape-frame").boundingBox())!;
      await page.mouse.move(a.x + a.width / 2, a.y + a.height / 2);
      await page.mouse.down();
      await page.mouse.move(b.x + b.width + 8, b.y + b.height / 2, {
        steps: 10,
      });
      await expect(page.locator(".shape-connections circle")).toHaveCount(1);
      if (cancel) await page.keyboard.press("Escape");
      await page.mouse.up();
    }
    await drag(true);
    await expect(line).toHaveCount(0);
    expect((await doc.read()).revision).toBe(before.revision);
    const connected = await doc.transact(() => drag());
    expect(
      connected.model.blocks.find((b) => b.id === ids[0])?.data,
    ).toMatchObject({
      data: {
        raw: {
          connections: [
            {
              source: ids[0],
              target: ids[1],
              start: "right",
              end: "right",
              line: "elbow",
            },
          ],
        },
      },
    });
    await toggle.click();
    async function verify() {
      await expect(line).toHaveCount(1);
      await expect
        .poll(() =>
          line.evaluate((element) => {
            const path = element as SVGPolylineElement;
            const frames = [...document.querySelectorAll(".shape-frame")];
            return Math.max(
              ...frames.map((f, i) => {
                const r = f.getBoundingClientRect();
                const p = path.points
                  .getItem(i ? path.points.length - 1 : 0)
                  .matrixTransform(path.getScreenCTM()!);
                return Math.hypot(r.right - p.x, r.top + r.height / 2 - p.y);
              }),
            );
          }),
        )
        .toBeLessThan(1);
    }
    await verify();
    await page.reload();
    await verify();
    await page.getByRole("button", { name: "放大页面", exact: true }).click();
    await verify();
    await target.focus();
    await doc.transact(() =>
      target
        .getByRole("button", { name: "调整形状大小" })
        .press("Shift+ArrowRight"),
    );
    await verify();
    await page.getByRole("tab", { name: "开始", exact: true }).click();
    expect(
      (await doc.transact(() => doc.button("撤销").click())).model,
    ).toEqual(connected.model);
    await verify();
    expect(
      (await doc.transact(() => doc.button("撤销").click())).model,
    ).toEqual(before.model);
    await expect(line).toHaveCount(0);
    checkedControl("文档", "形状格式", "连接形状");
  } finally {
    await doc.remove();
  }
});

test("键盘添加直线、避免重复、删除目标后不误连、断开和撤销", async ({
  page,
  request,
}) => {
  const { doc, source, target, toggle, line } = await diagram(page, request);
  try {
    await source.getByLabel("连线样式").selectOption("straight");
    const add = source.getByRole("button", { name: "添加连线" });
    const connected = await doc.transact(() => add.press("Enter"));
    await expect(line).toHaveCount(1);
    expect(
      await line.evaluate((e) => (e as SVGPolylineElement).points.length),
    ).toBe(2);
    await add.press("Enter");
    await expect(source.getByRole("alert")).toContainText("已经连接");
    expect((await doc.read()).revision).toBe(connected.revision);
    await target.focus();
    await doc.transact(() =>
      target.getByRole("button", { name: "删除形状块" }).click(),
    );
    await expect(line).toHaveCount(0);
    await page.getByRole("tab", { name: "开始", exact: true }).click();
    expect(
      (await doc.transact(() => doc.button("撤销").click())).model,
    ).toEqual(connected.model);
    await expect(line).toHaveCount(1);
    await source.focus();
    if ((await toggle.getAttribute("aria-expanded")) !== "true")
      await toggle.click();
    await doc.transact(() =>
      source.getByRole("button", { name: /断开/ }).click(),
    );
    await expect(line).toHaveCount(0);
  } finally {
    await doc.remove();
  }
});

test("只读分享、分页预览和打印保留连接，不暴露编辑操作", async ({
  page,
  request,
  browser,
}) => {
  const { doc, source } = await diagram(page, request);
  try {
    await source.getByLabel("连线起点").selectOption("right");
    await source.getByLabel("连线终点").selectOption("right");
    await doc.transact(() => source.getByLabel("形状轮廓颜色").fill("#db2777"));
    await doc.transact(() =>
      source.getByRole("button", { name: "添加连线" }).click(),
    );
    await source.getByRole("button", { name: "链接动作" }).click();
    const address = source.getByLabel("形状链接地址");
    await address.fill("https://bad:secret@example.org/");
    await expect(
      source.getByRole("button", { name: "应用链接" }),
    ).toBeDisabled();
    await address.fill("https://example.org/guide?a=1&b=2");
    await doc.transact(() =>
      source.getByRole("button", { name: "应用链接" }).click(),
    );
    const user = "shape-connection-viewer";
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
      await expect(
        viewer.locator(".document-reader .shape-connections polyline"),
      ).toHaveCount(1);
      await expect(viewer.locator(".shape-bar,.shape-ports")).toHaveCount(0);
      const link = viewer.locator(".document-reader a:has(svg.document-shape)");
      await expect(link).toHaveAttribute(
        "href",
        "https://example.org/guide?a=1&b=2",
      );
      await expect(link).toHaveAttribute("rel", "noopener noreferrer");
    } finally {
      await viewer.close();
    }
    await page.getByRole("tab", { name: "开始", exact: true }).click();
    const [png] = await Promise.all([
      page.waitForEvent("download"),
      doc.button("生成图片").click(),
    ]);
    const pixels = await page.evaluate(
      async (data) => {
        const img = new Image();
        img.src = "data:image/png;base64," + data;
        await img.decode();
        const canvas = document.createElement("canvas");
        canvas.width = img.width;
        canvas.height = img.height;
        const ctx = canvas.getContext("2d")!;
        ctx.drawImage(img, 0, 0);
        // 18px outside the right edge of the 240px centered rectangle.
        const raw = ctx.getImageData(
          img.width / 2 + 2 * (120 + 18) - 1,
          0,
          2,
          img.height,
        ).data;
        let count = 0;
        for (let i = 0; i < raw.length; i += 4)
          if (raw[i] === 219 && raw[i + 1] === 39 && raw[i + 2] === 119)
            count++;
        return count;
      },
      (await readFile(await png.path())).toString("base64"),
    );
    expect(pixels).toBeGreaterThan(200);
    await page.getByRole("button", { name: "分页预览", exact: true }).click();
    const panel = page.getByRole("dialog", { name: "分页预览" });
    await expect(
      panel.locator(".document-preview__paper .shape-connections polyline"),
    ).toHaveCount(1);
    const [ofd] = await Promise.all([
      page.waitForEvent("download"),
      panel.getByRole("button", { name: "导出 OFD", exact: true }).click(),
    ]);
    const zip = unzipSync(await readFile(await ofd.path()));
    expect(Object.keys(zip).filter((n) => n.endsWith(".png"))).toHaveLength(3);
    await page.evaluate(() => {
      window.print = () => {
        document.documentElement.dataset.lineCount = String(
          document.querySelectorAll(
            ".document-preview-print .shape-connections polyline",
          ).length,
        );
      };
    });
    await panel
      .getByRole("button", { name: "打印 / 另存 PDF", exact: true })
      .click();
    await expect(page.locator("html")).toHaveAttribute("data-line-count", "1");
  } finally {
    await doc.remove();
  }
});

test("文本框与形状组合、移动后导出原生 Word 组合和连接线，再导入并拆组", async ({
  page,
  request,
}, info) => {
  const doc = await setup(page, request);
  let importedId = "";
  try {
    await doc.body.click();
    await page.getByRole("tab", { name: "插入", exact: true }).click();
    await page.getByRole("button", { name: "文本框", exact: true }).click();
    await doc.transact(() =>
      page.getByRole("menuitem", { name: "横排文本框", exact: true }).click(),
    );
    const box = page.getByRole("group", { name: "文本框块", exact: true });
    await box.focus();
    await box.getByRole("button", { name: "链接动作" }).click();
    await box.getByLabel("形状链接地址").fill("https://example.org/intro");
    await doc.transact(() => box.getByRole("button", { name: "应用链接" }).click());
    const link = box.getByRole("link", { name: /example.org/ });
    await expect(link).toHaveAttribute("href", "https://example.org/intro");
    await box.focus();
    await box.getByRole("button", { name: "链接动作" }).click();
    await doc.transact(() => box.getByRole("button", { name: "删除链接" }).click());
    await expect(link).toHaveCount(0);
    checkedControl("文档", "文本框格式", "链接动作");
    await box.focus();
    await page.getByRole("button", { name: "形状", exact: true }).click();
    await doc.transact(() =>
      page
        .getByRole("menu", { name: "插入形状", exact: true })
        .getByRole("menuitem", { name: "矩形", exact: true })
        .first()
        .click(),
    );
    await box.focus();
    const toggle = box.getByRole("button", { name: "连接形状" });
    await toggle.click();
    await box.getByLabel("连线起点").selectOption("right");
    await box.getByLabel("连线终点").selectOption("right");
    await doc.transact(() =>
      box.getByRole("button", { name: "添加连线" }).click(),
    );
    await toggle.click();
    checkedControl("文档", "文本框格式", "连接形状");
    await box.focus();
    await doc.transact(() =>
      box.getByRole("button", { name: "与下一形状组合" }).click(),
    );
    await box.focus();
    await doc.transact(() =>
      box.getByRole("button", { name: "移动文本框" }).press("Alt+ArrowUp"),
    );
    await expect(page.locator(".shape-connections polyline")).toHaveCount(1);
    const response = await request.get(doc.url + "/export/docx");
    expect(response.ok()).toBeTruthy();
    const file = {
      name: "diagram.docx",
      mimeType:
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      buffer: await response.body(),
    };
    await info.attach(file.name, {
      body: file.buffer,
      contentType: file.mimeType,
    });
    const xml = strFromU8(unzipSync(file.buffer)["word/document.xml"]!);
    expect(xml).toContain("<wpg:wgp ");
    checkedControl("文档", "文本框格式", "与下一形状组合");
    expect(xml.match(/<wps:cNvPr /g)).toHaveLength(3);
    expect(xml).toContain("<a:stCxn ");
    expect(xml).toContain("<a:endCxn ");
    if (process.env.OO_TEST_SOFFICE) {
      const src = info.outputPath("diagram.docx");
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
      const buffer = await readFile(info.outputPath("writer", "diagram.docx"));
      await info.attach("writer.docx", {
        body: buffer,
        contentType: file.mimeType,
      });
      const converted = await request.post(api + "import", {
        multipart: { file: { ...file, buffer } },
      });
      expect(converted.ok(), await converted.text()).toBeTruthy();
      const url = api + (await converted.json()).id;
      try {
        const docx = (await (await request.get(url + "/snapshot")).json())
          .artifact.payload.data;
        const shapes = docx.blocks.filter(
          (b: { data: { data?: { typeId: string } } }) =>
            b.data?.data?.typeId === "oo.shape",
        );
        expect(shapes).toHaveLength(2);
        const first = shapes[0].data.data.raw;
        expect(first.groupMembers).toEqual([shapes[0].id, shapes[1].id]);
        expect(first.connections).toEqual([
          {
            source: shapes[0].id,
            target: shapes[1].id,
            start: "right",
            end: "right",
            line: "elbow",
          },
        ]);
        expect(Math.abs(first.width - 320)).toBeLessThanOrEqual(2);
      } finally {
        await request.delete(url);
      }
    }
    const imported = await request.post(api + "import", {
      multipart: { file },
    });
    expect(imported.ok(), await imported.text()).toBeTruthy();
    importedId = (await imported.json()).id;
    const reopened = await page.context().newPage();
    try {
      await reopened.goto("/?doc=" + importedId);
      const restored = reopened.getByRole("group", {
        name: "文本框块",
        exact: true,
      });
      await expect(reopened.locator(".shape-connections polyline")).toHaveCount(
        1,
      );
      await restored.focus();
      await restored.getByRole("button", { name: "解除组合" }).click();
      await expect(
        restored.getByRole("button", { name: "解除组合" }),
      ).toHaveCount(0);
      await expect(reopened.locator(".editor__status")).toHaveText(
        "所有更改已保存",
      );
      await reopened.reload();
      await expect(reopened.locator(".shape-connections polyline")).toHaveCount(
        1,
      );
    } finally {
      await reopened.close();
    }
  } finally {
    if (importedId) await request.delete(api + importedId);
    await doc.remove();
  }
});
