import { test, expect, type Page } from "@playwright/test";
import { strFromU8, unzipSync } from "fflate";
import { api, setup, select, sample } from "../support/formattedDocument.js";
import {
  createDocumentFixture,
  deleteFixture,
  openDocument,
} from "../support/fixtures.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";
import { seedTable, selectText } from "./table-fixture.js";
const area = "拼音指南 · 带圈字符";
const mark = (name: string) => checkedControl("文档", area, name);
const prompts = "拼音指南 · 空选区";
const presets = ["A", "a", "!", "1", "21", "一", "壹", "印"];
const shapes = [
  ["○", "circle"],
  ["□", "square"],
  ["△", "triangle"],
  ["◇", "diamond"],
];
async function action(page: Page, name: string) {
  await page
    .locator(".doc-ribbon__card")
    .getByRole("button", { name: "拼音指南", exact: true })
    .click();
  await page.getByRole("menuitem", { name, exact: true }).click();
}
async function open(page: Page) {
  await action(page, "带圈字符");
  const dialog = page.getByRole("dialog", { name: "带圈字符" });
  await expect(dialog).toBeVisible();
  const button = (name: string) =>
    dialog.getByRole("button", { name, exact: true });
  return {
    dialog,
    button,
    input: dialog.getByRole("textbox", { name: "字符" }),
    ok: button("确定"),
  };
}
test("带圈字符的三个样式、八个预设与四种圈号可预览，取消和关闭不改文档", async ({
  page,
  request,
}, info) => {
  const t = await setup(page, request);
  try {
    await select(t.body, 2, 2);
    const before = await t.read();
    const { dialog, button, input, ok } = await open(page);
    await expect(input).toHaveValue("");
    await expect(ok).toBeDisabled();
    await expect(button("缩小文字")).toHaveAttribute("aria-pressed", "true");
    await expect(button("○")).toHaveAttribute("aria-pressed", "true");
    for (const char of presets) {
      await button(char).click();
      await expect(input).toHaveValue(char);
      await expect(button(char)).toHaveAttribute("aria-pressed", "true");
      await expect(button("增大圈号").locator(".ab-enclosure")).toHaveText(
        char,
      );
      mark(char);
    }
    for (const [raw, value] of [
      ["AB", "A"],
      ["1234", "12"],
      ["1A", "1"],
      ["A1", "A1"],
      ["汉字", "汉"],
      ["印2", "印2"],
    ]) {
      await input.fill(raw);
      await expect(input).toHaveValue(value);
    }
    await button("无").click();
    await expect(button("◇")).toBeDisabled();
    await button("增大圈号").click();
    await button("◇").click();
    await button("21").click();
    await info.attach("enclosure-settings.png", {
      body: await dialog.screenshot(),
      contentType: "image/png",
    });
    await button("取消").click();
    await expect(dialog).toBeHidden();
    await select(t.body, 2, 3);
    const next = await open(page);
    await expect(next.input).toHaveValue("字");
    await next.button("关闭").click();
    expect(await t.read()).toEqual(before);
    for (const label of ["取消", "关闭", "字符"]) mark(label);
    checkedGuard("文档", area, "确定");
    checkedControl("文档", "开始 · 拼音指南", "带圈字符");
  } finally {
    await t.remove();
  }
});

test("选中的汉字保留加粗，四种圈号和增大圈号写入快照，无可清除，撤销与重做保持原字", async ({
  page,
  request,
}) => {
  const t = await setup(page, request);
  try {
    await select(t.body, 2, 3);
    const before = await t.commit(() => t.button("加粗").click());
    let width = 0;
    for (const [symbol, shape] of shapes) {
      await select(t.body, 2, 3);
      const f = await open(page);
      await f.button("缩小文字").click();
      await f.button(symbol).click();
      const content = await t.commit(() => f.ok.click());
      expect(content.text).toBe(sample);
      expect(content.runs.find((r) => r.start === 2)?.style).toMatchObject({
        bold: true,
        enclosure: { shape, size: "shrink" },
      });
      const ring = t.body.locator("strong .ab-enclosure");
      await expect(ring).toHaveText("字");
      await expect(ring).toHaveAttribute("data-enclosure", shape);
      width = await ring.evaluate((e) => e.getBoundingClientRect().width);
      expect(width).toBeGreaterThan(10);
      mark(symbol);
    }
    await select(t.body, 2, 3);
    const f = await open(page);
    await expect(f.button("◇")).toHaveAttribute("aria-pressed", "true");
    await f.button("增大圈号").click();
    const enlarged = await t.commit(() => f.ok.click());
    expect(
      await t.body
        .locator(".ab-enclosure")
        .evaluate((e) => e.getBoundingClientRect().width),
    ).toBeGreaterThan(width * 1.3);
    await select(t.body, 2, 3);
    const g = await open(page);
    await g.button("无").click();
    expect(await t.commit(() => g.ok.click())).toEqual(before);
    expect(await t.commit(() => t.button("撤销").click())).toEqual(enlarged);
    expect(await t.commit(() => t.button("重做").click())).toEqual(before);
    for (const label of ["无", "缩小文字", "增大圈号", "确定"]) mark(label);
  } finally {
    await t.remove();
  }
});

test("空选区点击拼音指南提示先选基准文字，两种退出方式都不改正文", async ({
  page,
  request,
}) => {
  const t = await setup(page, request);
  try {
    const before = await t.read();
    for (const label of ["确定", "取消"]) {
      await select(t.body, 2, 2);
      await action(page, "拼音指南");
      const d = page.getByRole("alertdialog", { name: "拼音指南" });
      await expect(d).toContainText("请为“拼音指南”选择基准文字。");
      await d.getByRole("button", { name: label }).click();
      await expect(d).toBeHidden();
      checkedControl("文档", prompts, label);
    }
    expect(await t.read()).toEqual(before);
  } finally {
    await t.remove();
  }
});

test("表格单元格内带圈字符只影响目标文字，复制后可移除格式", async ({
  page,
  request,
}) => {
  const file = await createDocumentFixture(request, "单元格圈号");
  try {
    await seedTable(request, file.artifactId, () => ({
      text: "前🙂印后",
      runs: [],
    }));
    await openDocument(page, file.artifactId);
    const cells = page.locator('[data-block-id="table"] td');
    await selectText(cells.first(), 2, 3);
    const f = await open(page);
    await expect(f.input).toHaveValue("印");
    await f.button("□").click();
    await f.ok.click();
    await expect(cells.locator(".ab-enclosure")).toHaveCount(1);
    await expect(cells.first().locator(".ab-enclosure")).toHaveText("印");
    await selectText(cells.first(), 2, 3);
    const data = await cells.first().evaluate((el) => {
      const clipboardData = new DataTransfer();
      el.dispatchEvent(
        new ClipboardEvent("copy", {
          bubbles: true,
          cancelable: true,
          clipboardData,
        }),
      );
      return {
        html: clipboardData.getData("text/html"),
        text: clipboardData.getData("text/plain"),
      };
    });
    expect(data.text).toBe("印");
    expect(data.html).toContain('data-enclosure="square"');
    await page
      .locator(".doc-ribbon__card")
      .getByRole("button", { name: "清除格式", exact: true })
      .click();
    await expect(cells.locator(".ab-enclosure")).toHaveCount(0);
    await expect(cells.first()).toHaveText("前🙂印后");
  } finally {
    await deleteFixture(request, file);
  }
});

test("光标插入双字符圈号，后续输入不继承，复制、粘贴、刷新、网页、DOCX 与打印保留一个圈", async ({
  page,
  request,
}, info) => {
  const t = await setup(page, request);
  try {
    await select(t.body, 2, 2);
    const d = await open(page);
    await d.button("21").click();
    await d.button("增大圈号").click();
    await d.button("◇").click();
    const rich = await t.commit(() => d.ok.click());
    expect(rich.text).toBe("前🙂21字符测试AB后");
    expect(rich.runs.find((r) => r.start === 2)?.style.enclosure).toEqual({
      size: "enlarge",
      shape: "diamond",
      pair: true,
    });
    const ring = t.body.locator(".ab-enclosure");
    await expect(ring).toHaveCount(1);
    await expect(ring).toHaveText("21");
    await select(t.body, 4, 4);
    const extra = await t.commit(() => page.keyboard.insertText("续"));
    expect(extra.text).toBe("前🙂21续字符测试AB后");
    await expect(ring).toHaveText("21");
    await select(t.body, 2, 4);
    const data = await t.body.evaluate((el) => {
      const clipboardData = new DataTransfer();
      el.dispatchEvent(
        new ClipboardEvent("copy", {
          bubbles: true,
          cancelable: true,
          clipboardData,
        }),
      );
      return [
        clipboardData.getData("text/html"),
        clipboardData.getData("text/plain"),
      ];
    });
    expect(data[1]).toBe("21");
    expect(data[0]).toContain('data-enclosure="diamond"');
    await select(t.body, 5, 5);
    const pasted = await t.commit(() =>
      t.body.evaluate((el, [html, text]) => {
        const clipboardData = new DataTransfer();
        clipboardData.setData("text/html", html);
        clipboardData.setData("text/plain", text);
        el.dispatchEvent(
          new ClipboardEvent("paste", {
            bubbles: true,
            cancelable: true,
            clipboardData,
          }),
        );
      }, data),
    );
    expect(pasted.text).toBe("前🙂21续21字符测试AB后");
    await expect(ring).toHaveCount(2);
    expect(await t.commit(() => t.button("撤销").click())).toEqual(extra);
    await page.reload();
    await expect(ring).toHaveText("21");
    await info.attach("enclosure-editor.png", {
      body: await t.body.screenshot(),
      contentType: "image/png",
    });
    const html = await (await request.get(t.url + "/export/html")).text();
    expect(html).toContain('data-enclosure="diamond"');
    expect(html).toContain("rotate(45deg)");
    await info.attach("enclosure.html", {
      body: Buffer.from(html),
      contentType: "text/html",
    });
    const bytes = await (await request.get(t.url + "/export/docx")).body();
    const xml = strFromU8(unzipSync(bytes)["word/document.xml"]);
    expect(xml).toContain("EQ \\o\\ac(◇,21)");
    const mimeType =
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
    await info.attach("enclosure.docx", { body: bytes, contentType: mimeType });
    const imported = await request.post(api + "import", {
      multipart: { file: { name: "enclosure.docx", mimeType, buffer: bytes } },
    });
    expect(imported.ok()).toBeTruthy();
    const { id } = await imported.json();
    try {
      const back = (await (await request.get(api + id + "/snapshot")).json())
        .artifact.payload.data.blocks[0].content;
      expect(back.text).toBe(extra.text);
      expect(
        back.runs.find((r: { start: number }) => r.start === 2).style.enclosure,
      ).toEqual({ size: "enlarge", shape: "diamond", pair: true });
    } finally {
      await deleteFixture(request, { artifactId: id, revision: 1 });
    }
    await page.getByRole("tab", { name: "视图", exact: true }).click();
    await page
      .locator(".doc-ribbon__card")
      .getByRole("button", { name: "分页预览", exact: true })
      .click();
    const preview = page.getByRole("dialog", { name: "分页预览" });
    await expect(
      preview.locator(".document-preview__paper .ab-enclosure"),
    ).toHaveText("21");
    await page.evaluate(() => {
      window.print = () => {
        document.documentElement.dataset.printed = "yes";
      };
    });
    await preview.getByRole("button", { name: "打印 / 另存 PDF" }).click();
    await expect(page.locator("html")).toHaveAttribute("data-printed", "yes");
    await page.emulateMedia({ media: "print" });
    await expect(
      page.locator("#document-preview-print .ab-enclosure"),
    ).toHaveText("21");
    if (page.context().browser()?.browserType().name() === "chromium") {
      const pdf = await page.pdf({
        printBackground: true,
        preferCSSPageSize: true,
      });
      await info.attach("enclosure.pdf", {
        body: pdf,
        contentType: "application/pdf",
      });
      // Positioned text may look right yet be copied after the rest of the line.
      const { getDocument } = await import("pdfjs-dist/legacy/build/pdf.mjs");
      const task = getDocument({
        data: new Uint8Array(pdf),
        useSystemFonts: true,
      });
      try {
        const doc = await task.promise;
        expect(doc.numPages).toBe(1);
        const printed = await (await doc.getPage(1)).getTextContent();
        const text = printed.items
          .map((item) => ("str" in item ? item.str : ""))
          .join("");
        expect(text.normalize("NFKC").replace(/\s/g, "")).toBe(extra.text);
      } finally {
        await task.destroy();
      }
    }
  } finally {
    await t.remove();
  }
});

test("新建空白文档无需先输入正文即可打开带圈字符，Esc 放弃，再次打开按回车写入", async ({
  page,
  request,
}) => {
  const file = await createDocumentFixture(request, "空白文档");
  try {
    await openDocument(page, file.artifactId);
    const body = page.locator(".block-row__content").first();
    await expect(body).toBeVisible();
    const draft = await open(page);
    await draft.input.pressSequentially("ABC123");
    await expect(draft.input).toHaveValue("A1");
    await draft.input.press("Escape");
    await expect(draft.dialog).toBeHidden();
    await expect(body.locator(".ab-enclosure")).toHaveCount(0);
    const next = await open(page);
    await expect(next.input).toHaveValue("");
    await next.input.fill("印");
    await next.input.press("Enter");
    await expect(
      body.locator(
        '.ab-enclosure[data-enclosure="circle"][data-enclosure-size="shrink"]',
      ),
    ).toHaveText("印");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await page.reload();
    await expect(body.locator(".ab-enclosure")).toHaveText("印");
  } finally {
    await deleteFixture(request, file);
  }
});
