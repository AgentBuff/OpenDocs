import { expect, test, type Locator } from "@playwright/test";
import { setup, select } from "../support/formattedDocument.js";

async function pasteAll(body: Locator, html: string) {
  await body.press("ControlOrMeta+a");
  await body.evaluate((node, value) => {
    const clipboardData = new DataTransfer();
    clipboardData.setData("text/html", value);
    node.dispatchEvent(
      new ClipboardEvent("paste", {
        clipboardData,
        bubbles: true,
        cancelable: true,
      }),
    );
  }, html);
}

test("粘贴整段和嵌套字号，重新选择、按字符缩进、刷新及撤销保留磅值", async ({
  page,
  request,
}) => {
  const t = await setup(page, request);
  try {
    const before = await t.read();
    const saved = await t.transact(() =>
      pasteAll(
        t.body,
        '<p style="font-size:16px">前<span style="font-size:125%">🙂</span><span style="font-size:10.5pt">后</span></p>',
      ),
    );
    expect(saved.content.text).toBe("前🙂后");
    expect(saved.content.runs.map((r) => r.style.fontSize)).toEqual([
      12, 15, 10.5,
    ]);
    await page.reload();
    const runs = t.body.locator("[data-run-start]");
    for (const [i, css] of ["16px", "20px", "14px"].entries()) {
      await expect(runs.nth(i)).toHaveCSS("font-size", css);
      await select(t.body, i, i + 1);
      await expect(
        t.toolbar.getByRole("combobox", { name: "字号", exact: true }),
      ).toContainText(["小四", "小三", "五号"][i]);
    }
    await t.button("段落设置").click();
    const panel = page.getByRole("dialog", { name: "段落", exact: true });
    await panel.getByLabel("左侧", { exact: true }).fill("1");
    await panel.getByLabel("左侧单位").selectOption("磅");
    await expect(panel.getByLabel("左侧", { exact: true })).toHaveValue("12");
    await panel.getByRole("button", { name: "取消" }).click();
    expect(await t.read()).toEqual(saved);
    const undone = await t.transact(() => t.button("撤销").click());
    expect(undone.model).toEqual(before.model);
  } finally {
    await t.remove();
  }
});

test("整篇粘贴文档与表格时继承字号，单元格和行内覆盖分别按磅显示", async ({
  page,
  request,
}) => {
  const t = await setup(page, request);
  try {
    const before = await t.read();
    const saved = await t.transact(() =>
      pasteAll(
        t.body,
        '<div style="font-size:16px"><p>说明</p><table style="font-size:18pt"><tr><td style="font-size:50%">甲</td><td>乙<span style="font-size:20px">丙</span></td></tr></table></div>',
      ),
    );
    expect(saved.content.runs[0].style.fontSize).toBe(12);
    const grid = saved.model.blocks.find(
      (block) => block.kind.type === "table",
    )?.data;
    if (grid?.type !== "table") throw Error("缺少表格");
    expect(
      grid.data.rows[0].cells.map((cell) =>
        cell.content.runs.map((r) => r.style.fontSize),
      ),
    ).toEqual([[9], [18, 15]]);
    await page.reload();
    const runs = page.locator(".block-table__cell [data-run-start]");
    for (const [i, size] of ["12px", "24px", "20px"].entries())
      await expect(runs.nth(i)).toHaveCSS("font-size", size);
    const undone = await t.transact(() => t.button("撤销").click());
    expect(undone.model).toEqual(before.model);
  } finally {
    await t.remove();
  }
});

test("默认正文和表格沿用 11 磅，打印及 HTML 导出与 DOCX 模板一致", async ({
  page,
  request,
}, info) => {
  const t = await setup(page, request);
  try {
    const draft = await t.transact(() =>
      pasteAll(
        t.body,
        "<p>项目进度 2026</p><table><tr><td>样本 314</td><td>通过 286</td></tr></table><p>本周完成 98%</p>",
      ),
    );
    expect(draft.content.runs.every((run) => run.style.fontSize === null)).toBe(
      true,
    );
    const pointSize = async (el: Locator) => {
      await expect
        .poll(() =>
          el.evaluate(
            (node) => parseFloat(getComputedStyle(node).fontSize) * 0.75,
          ),
        )
        .toBeCloseTo(11, 2);
    };
    await pointSize(t.body);
    await pointSize(page.locator(".block-table__cell").first());
    const html = await (await request.get(t.url + "/export/html")).text();
    const htmlPage = await page.context().newPage();
    try {
      await htmlPage.setContent(html);
      await pointSize(htmlPage.locator("article p").first());
      await pointSize(htmlPage.locator("td").first());
      await info.attach("body.html", {
        body: Buffer.from(html),
        contentType: "text/html",
      });
    } finally {
      await htmlPage.close();
    }
    const file = await request.get(t.url + "/export/docx");
    expect(file.ok()).toBeTruthy();
    await info.attach("body.docx", {
      body: await file.body(),
      contentType:
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
    await page.getByRole("tab", { name: "视图", exact: true }).click();
    await page
      .getByRole("button", { name: "分页预览", exact: true })
      .first()
      .click();
    const dialog = page.getByRole("dialog", { name: "分页预览" });
    await expect(dialog).toContainText("项目进度");
    await pointSize(dialog.locator(".document-preview__paper p").first());
    await pointSize(dialog.locator(".document-preview__paper td").first());
    await page.evaluate(() => {
      window.print = () => {
        document.documentElement.dataset.printed = "yes";
      };
    });
    await dialog.getByRole("button", { name: "打印 / 另存 PDF" }).click();
    await expect(page.locator("html")).toHaveAttribute("data-printed", "yes");
    await page.emulateMedia({ media: "print" });
    const pdf = await page.pdf({
      preferCSSPageSize: true,
      printBackground: true,
    });
    await info.attach("body.pdf", {
      body: pdf,
      contentType: "application/pdf",
    });
    const { getDocument } = await import("pdfjs-dist/legacy/build/pdf.mjs");
    const task = getDocument({
      data: new Uint8Array(pdf),
      useSystemFonts: true,
    });
    try {
      const doc = await task.promise;
      const text = await (await doc.getPage(1)).getTextContent();
      const digits = [];
      for (const item of text.items) {
        if (!("str" in item) || !/[0-9]/.test(item.str)) continue;
        expect(Math.hypot(item.transform[0], item.transform[1])).toBeCloseTo(
          11,
          1,
        );
        digits.push(item.str.replace(/[^0-9]/g, ""));
      }
      expect(digits.join("")).toBe("202631428698");
    } finally {
      await task.destroy();
    }
    expect(await t.read()).toEqual(draft);
  } finally {
    await t.remove();
  }
});

test("粘贴段落和表格继承大小写字形，嵌套文字可取消，独立线色保留且不改原文", async ({
  page,
  request,
}) => {
  const t = await setup(page, request);
  try {
    const before = await t.read();
    const pasted = await t.transact(() =>
      pasteAll(
        t.body,
        '<div style="text-transform:uppercase"><p>Id<span style="text-transform:none">Ab</span><span style="text-decoration:underline wavy #165dff">🙂xy</span></p>' +
          '<table style="font-variant-caps:small-caps"><tr><td><span style="text-decoration: line-through double">Doc</span></td><td style="font-variant-caps:normal">Ab</td></tr></table></div>',
      ),
    );
    expect(pasted.content.text).toBe("IdAb🙂xy");
    const [first, reset, underlined] = pasted.content.runs;
    expect(first.style.fontCaps).toBe("allCaps");
    expect(reset.style.fontCaps).toBeUndefined();
    expect(underlined).toMatchObject({
      start: 4,
      end: 7,
      style: {
        fontCaps: "allCaps",
        underline: true,
        underlineStyle: "wavy",
        underlineColor: "rgb(22, 93, 255)",
      },
    });
    const table = pasted.model.blocks.find(
      (b) => b.kind.type === "table",
    )?.data;
    if (table?.type !== "table") throw Error("缺少表格");
    const [left, right] = table.data.rows[0].cells;
    expect(left.content).toMatchObject({
      text: "Doc",
      runs: [
        {
          style: {
            fontCaps: "smallCaps",
            strikethrough: true,
            doubleStrike: true,
          },
        },
      ],
    });
    expect(right.content.runs[0].style.fontCaps).toBeUndefined();
    await page.reload();
    await expect(t.body.locator("u")).toHaveCSS(
      "text-decoration-color",
      "rgb(22, 93, 255)",
    );
    await expect(page.locator("[data-table-cell-id] s")).toHaveCSS(
      "text-decoration-style",
      "double",
    );
    expect((await t.transact(() => t.button("撤销").click())).model).toEqual(
      before.model,
    );
  } finally {
    await t.remove();
  }
});

test("混排粘贴、英文内插入汉字、分页预览沿用各自字体", async ({
  page,
  request,
}) => {
  const t = await setup(page, request);
  try {
    const content = await t.transact(() =>
      pasteAll(
        t.body,
        '<p><span style="font-family:SimSun" data-western-font="Arial">前<span data-font-script="western" style="font-family:Arial">AB12</span>，后</span></p>',
      ),
    );
    expect(content.content.text).toBe("前AB12，后");
    expect(content.content.runs).toHaveLength(1);
    const letters = '[data-font-script="western"]';
    await expect(t.body.locator(letters)).toHaveText("AB12");
    await select(t.body, 2, 2);
    const edited = await t.transact(() => page.keyboard.insertText("汉"));
    expect(edited.content.text).toBe("前A汉B12，后");
    expect(edited.content.runs).toHaveLength(1);
    expect(edited.content.runs[0].style).toMatchObject({
      fontFamily: "SimSun",
      westernFontFamily: "Arial",
    });
    await expect(t.body.locator(letters)).toHaveText(["A", "B12"]);
    await page.getByRole("tab", { name: "视图", exact: true }).click();
    await page
      .getByRole("button", { name: "分页预览", exact: true })
      .first()
      .click();
    const paper = page
      .getByRole("dialog", { name: "分页预览" })
      .locator(".document-preview__paper");
    await expect(paper.locator(letters)).toHaveText(["A", "B12"]);
    await expect(paper.locator(letters).first()).toHaveCSS(
      "font-family",
      /Arial/,
    );
    await expect(paper.locator("[data-western-font]").first()).toHaveCSS(
      "font-family",
      /SimSun/,
    );
    expect(await t.read()).toEqual(edited);
  } finally {
    await t.remove();
  }
});
