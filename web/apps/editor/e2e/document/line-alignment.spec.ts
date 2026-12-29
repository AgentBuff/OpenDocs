import {
  expect,
  test,
  type APIRequestContext,
  type Locator,
  type Page,
} from "@playwright/test";
import type {
  DocumentCommand,
  InlineStyle,
  LineTextAlignment,
  SnapshotEnvelope,
} from "@open-office/schema/artifact";
import { api, setup } from "../support/formattedDocument.js";
import {
  createDocumentFixture,
  deleteFixture,
  openDocument,
} from "../support/fixtures.js";
import { checkedControl } from "../support/toolbarChecks.js";

const names = {
  top: "顶端",
  center: "居中",
  baseline: "基线",
  bottom: "底部",
  auto: "自动",
} as const;
const modes = Object.keys(names) as LineTextAlignment[];
function settings(page: Page) {
  const panel = page.getByRole("dialog", { name: "段落", exact: true });
  const choice = panel.getByLabel("文本对齐方式", { exact: true });
  const apply = panel.getByRole("button", { name: "确定", exact: true });
  const tab = panel.getByRole("tab", { name: "中文版式" });
  const button = (name: string) =>
    page
      .locator(".doc-ribbon__card")
      .getByRole("button", { name, exact: true });
  const open = async () => {
    await button("段落设置").click();
    await tab.click();
  };
  return { panel, choice, apply, tab, button, open };
}
async function example(request: APIRequestContext) {
  const file = await createDocumentFixture(request, "混合字号排版");
  const url = api + file.artifactId;
  const read = async () => {
    const { artifact } = (await (
      await request.get(url + "/snapshot")
    ).json()) as SnapshotEnvelope;
    if (artifact.payload.kind !== "document") throw Error("需要文档");
    return { revision: artifact.revision, model: artifact.payload.data };
  };
  const remove = () => deleteFixture(request, file);
  try {
    const { model, revision } = await read();
    const first = model.blocks[0]!;
    const run = (
      start: number,
      end: number,
      fontSize: number,
      custom: Partial<InlineStyle> = {},
    ) => ({
      start,
      end,
      style: {
        bold: false,
        italic: false,
        underline: false,
        strikethrough: false,
        color: null,
        highlight: null,
        fontFamily: null,
        verticalAlign: null,
        fontSize,
        ...custom,
      },
    });
    const commands: DocumentCommand[] = [
      {
        type: "replaceBlockText",
        blockId: first.id,
        content: {
          text: "项目进度与完成率",
          runs: [run(0, 8, 24, { bold: true })],
        },
      },
    ];
    for (const [i, mode] of modes.entries()) {
      commands.push({
        type: "insertBlock",
        index: i + 1,
        block: {
          ...first,
          id: "metric-" + mode,
          presentation: {
            ...first.presentation,
            spacingBefore: 16,
            spacingAfter: 12,
            textAlignment: mode,
          },
          content: {
            text: names[mode] + "　完成率 86%",
            runs: [
              run(0, 2, 16, { bold: true }),
              run(2, 7, 14),
              run(7, 9, 40, { bold: true, color: "#2659BC" }),
              run(9, 10, 16),
            ],
          },
        },
      });
    }
    const id = crypto.randomUUID();
    const response = await request.post(url + "/transactions", {
      headers: { "If-Match": '"' + revision + '"', "x-transaction-id": id },
      data: {
        protocolVersion: 1,
        artifactId: file.artifactId,
        baseRevision: revision,
        actorId: "alignment-test",
        intentId: id,
        transactionId: id,
        origin: "local",
        commands: commands.map((payload) => ({
          commandId: crypto.randomUUID(),
          typeId: "document." + payload.type,
          payload,
        })),
      },
    });
    expect(response.ok(), await response.text()).toBeTruthy();
    return { read, remove, url, file };
  } catch (error) {
    await remove();
    throw error;
  }
}

async function measure(row: Locator, mode: LineTextAlignment) {
  const runs = row.locator("[data-run-start]");
  await expect(runs).toHaveCount(4);
  const small = runs.nth(1),
    large = runs.nth(2);
  for (const run of [small, large])
    await expect(run).toHaveCSS(
      "vertical-align",
      mode === "center" ? "middle" : mode === "auto" ? "baseline" : mode,
    );
  for (const [index, points] of [16, 14, 40, 16].entries()) {
    const pixels = await runs
      .nth(index)
      .evaluate((el) => parseFloat(getComputedStyle(el).fontSize));
    expect(pixels).toBeCloseTo((points * 4) / 3, 2);
  }
  const boxes = await runs.evaluateAll((nodes) =>
    nodes.map((el) => {
      const r = el.getBoundingClientRect();
      return { y: r.y, h: r.height };
    }),
  );
  const dy = boxes[1].y - boxes[2].y;
  const height = boxes[2].h - boxes[1].h;
  expect(height).toBeGreaterThan(10);
  if (mode === "center") expect(Math.abs(dy - height / 2)).toBeLessThan(3);
  if (mode === "top") expect(Math.abs(dy)).toBeLessThan(5);
  if (mode === "bottom") expect(Math.abs(dy - height)).toBeLessThan(5);
  if (mode === "auto" || mode === "baseline")
    expect(dy).toBeGreaterThan(height / 2);
  return dy;
}

test("中文版式五档文本对齐，预览、取消、逐项提交、撤销和重开", async ({
  page,
  request,
}, info) => {
  const t = await setup(page, request);
  try {
    const { panel, choice, apply, tab } = settings(page);
    const open = async () => {
      await t.button("段落设置").click();
      await tab.click();
    };
    const before = await t.read();
    await open();
    await expect(choice).toHaveValue("auto");
    await expect(choice.locator("option")).toHaveText(Object.values(names));
    await choice.selectOption("top");
    await expect(
      panel.locator("[data-preview-paragraph] [data-run-start]").first(),
    ).toHaveCSS("vertical-align", "top");
    await panel.getByRole("button", { name: "取消" }).click();
    expect(await t.read()).toEqual(before);
    let prior = "auto";
    for (const mode of modes) {
      await open();
      await expect(choice).toHaveValue(prior);
      await choice.selectOption(mode);
      if (mode === "center")
        await info.attach("align-dialog.png", {
          body: await panel.screenshot(),
          contentType: "image/png",
        });
      const next = await t.transact(() => apply.click());
      expect(next.model.blocks[0]).toEqual({
        ...before.model.blocks[0],
        presentation: {
          ...before.model.blocks[0].presentation,
          textAlignment: mode,
        },
      });
      await expect(t.body.locator("[data-run-start]").first()).toHaveCSS(
        "vertical-align",
        mode === "center" ? "middle" : mode === "auto" ? "baseline" : mode,
      );
      prior = mode;
    }
    expect(
      (await t.transact(() => t.button("撤销").click())).model.blocks[0]
        .presentation.textAlignment,
    ).toBe("bottom");
    const final = await t.transact(() => t.button("重做").click());
    await page.reload();
    await t.body.click();
    await open();
    await expect(choice).toHaveValue("auto");
    await page.keyboard.press("Escape");
    expect(await t.read()).toEqual(final);
    checkedControl("文档", "开始 · 中文版式", "文本对齐方式");
  } finally {
    await t.remove();
  }
});

test("不同字号实际行框在正文、分页预览、打印和原生 DOCX 回读中保持五档对齐", async ({
  page,
  request,
}, info) => {
  const t = await example(request);
  try {
    await openDocument(page, t.file.artifactId);
    const before = await t.read();
    const rows = page.locator(".block-row__content");
    const deltas = [];
    for (const [i, m] of modes.entries())
      deltas.push(await measure(rows.nth(i + 1), m));
    expect(deltas[2]).toBeCloseTo(deltas[4], 1);
    expect(deltas[3]).toBeGreaterThan(deltas[2]);
    await info.attach("align-body.png", {
      body: await page.screenshot(),
      contentType: "image/png",
    });
    const mime =
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
    const bytes = await (await request.get(t.url + "/export/docx")).body();
    await info.attach("align.docx", { body: bytes, contentType: mime });
    const imported = await request.post(api + "import", {
      multipart: {
        file: { name: "align.docx", mimeType: mime, buffer: bytes },
      },
    });
    expect(imported.ok(), await imported.text()).toBe(true);
    const { id } = await imported.json();
    try {
      const { artifact } = (await (
        await request.get(api + id + "/snapshot")
      ).json()) as SnapshotEnvelope;
      if (artifact.payload.kind !== "document") throw Error("需要文档");
      const blocks = artifact.payload.data.blocks;
      expect(blocks.slice(1).map((b) => b.presentation.textAlignment)).toEqual(
        modes,
      );
      expect(blocks.map((b) => b.content?.text)).toEqual(
        before.model.blocks.map((b) => b.content?.text),
      );
      for (const block of blocks.slice(1))
        expect(block.content?.runs.map((run) => run.style.fontSize)).toEqual([
          16, 14, 40, 16,
        ]);
      const roundtrip = await page.context().newPage();
      try {
        await openDocument(roundtrip, id);
        for (const [i, mode] of modes.entries())
          await measure(
            roundtrip.locator(".block-row__content").nth(i + 1),
            mode,
          );
        await info.attach("align-import.png", {
          body: await roundtrip.screenshot(),
          contentType: "image/png",
        });
      } finally {
        await roundtrip.close();
      }
    } finally {
      await deleteFixture(request, { artifactId: id, revision: 1 });
    }
    await page.getByRole("tab", { name: "视图", exact: true }).click();
    await settings(page).button("分页预览").click();
    const dialog = page.getByRole("dialog", { name: "分页预览" });
    for (const mode of modes)
      await measure(
        dialog.locator(
          '.document-preview__paper [data-block-id="metric-' + mode + '"]',
        ),
        mode,
      );
    await info.attach("align-preview.png", {
      body: await page.screenshot(),
      contentType: "image/png",
    });
    await page.evaluate(() => {
      window.print = () => {
        document.documentElement.dataset.printed = "yes";
      };
    });
    await dialog.getByRole("button", { name: "打印 / 另存 PDF" }).click();
    await expect(page.locator("html")).toHaveAttribute("data-printed", "yes");
    await page.emulateMedia({ media: "print" });
    for (const mode of modes)
      await measure(
        page.locator(
          '#document-preview-print [data-block-id="metric-' + mode + '"]',
        ),
        mode,
      );
    const pdf = await page.pdf({
      preferCSSPageSize: true,
      printBackground: true,
    });
    await info.attach("align.pdf", {
      body: pdf,
      contentType: "application/pdf",
    });
    // Verify the actual PDF output independently of the editable DOM and CSSOM.
    // Font subsetting can split adjacent digits into separate text items.
    const { getDocument } = await import("pdfjs-dist/legacy/build/pdf.mjs");
    const task = getDocument({
      data: new Uint8Array(pdf),
      useSystemFonts: true,
    });
    try {
      const doc = await task.promise;
      expect(doc.numPages).toBe(1);
      const printed = await (await doc.getPage(1)).getTextContent();
      const digits: string[] = [];
      for (const item of printed.items) {
        if (!("str" in item)) continue;
        const numbers = item.str.replace(/[^0-9]/g, "");
        if (!numbers) continue;
        digits.push(numbers);
        const [a, b] = item.transform;
        expect(Math.hypot(a, b)).toBeCloseTo(40, 1);
      }
      expect(digits.join("")).toBe("86".repeat(modes.length));
    } finally {
      await task.destroy();
    }
    const html = await (await request.get(t.url + "/export/html")).text();
    expect(html.match(/font-size:40pt/g)).toHaveLength(modes.length);
    expect(html).not.toContain("font-size:40px");
    expect(await t.read()).toEqual(before);
  } finally {
    await t.remove();
  }
});

test("反向混合选区只提交改动字段，对齐逐段保留并可统一和撤销", async ({
  page,
  request,
}) => {
  const t = await example(request);
  try {
    await openDocument(page, t.file.artifactId);
    const { open, button, choice, panel, apply } = settings(page);
    const rows = page.locator(".block-row__content");
    const select = async () => {
      await rows.nth(1).focus();
      await rows.evaluateAll((els) => {
        const text = (i: number) =>
          document.createTreeWalker(els[i], NodeFilter.SHOW_TEXT).nextNode()!;
        window.getSelection()!.setBaseAndExtent(text(3), 0, text(1), 0);
        document.dispatchEvent(new Event("selectionchange"));
      });
    };
    const before = await t.read();
    const commit = async (action: () => Promise<void>) => {
      const { revision } = await t.read();
      await action();
      await expect
        .poll(async () => (await t.read()).revision)
        .toBe(revision + 1);
      await expect(page.locator(".editor__status")).toHaveText(
        "所有更改已保存",
      );
      return (await t.read()).model;
    };
    await select();
    await open();
    await expect(choice).toHaveValue("");
    await expect(choice.locator("option:checked")).toHaveText("多种对齐方式");
    await panel.getByLabel("允许西文在单词中间换行").check();
    const changed = await commit(() => apply.click());
    expect(changed.blocks).toEqual(
      before.model.blocks.map((b, i) =>
        i === 1 || i === 2
          ? { ...b, presentation: { ...b.presentation, wrapLatin: true } }
          : b,
      ),
    );
    await select();
    await open();
    await choice.selectOption("bottom");
    const unified = await commit(() => apply.click());
    expect(unified.blocks).toEqual(
      changed.blocks.map((b, i) =>
        i === 1 || i === 2
          ? {
              ...b,
              presentation: { ...b.presentation, textAlignment: "bottom" },
            }
          : b,
      ),
    );
    await measure(rows.nth(1), "bottom");
    await measure(rows.nth(2), "bottom");
    expect(await commit(() => button("撤销").click())).toEqual(changed);
    await measure(rows.nth(1), "top");
    await measure(rows.nth(2), "center");
  } finally {
    await t.remove();
  }
});

test("窄屏简约工具栏可直接修改行内对齐，输入不增加字符标记", async ({
  page,
  request,
}, info) => {
  const t = await setup(page, request, "简约");
  try {
    const { choice, tab, panel, apply } = settings(page);
    await t.button("段落设置").click();
    await page.setViewportSize({ width: 390, height: 780 });
    await tab.click();
    await choice.selectOption("bottom");
    expect(
      await panel.evaluate((el) => el.scrollWidth - el.clientWidth),
    ).toBeLessThanOrEqual(1);
    await info.attach("align-narrow.png", {
      body: await panel.screenshot(),
      contentType: "image/png",
    });
    const after = await t.transact(() => apply.click());
    expect(after.model.blocks[0].presentation.textAlignment).toBe("bottom");
    await t.body.evaluate((el) => {
      el.focus();
      const range = document.createRange();
      range.selectNodeContents(el);
      range.collapse(false);
      window.getSelection()!.removeAllRanges();
      window.getSelection()!.addRange(range);
    });
    const typed = await t.transact(() => page.keyboard.insertText("进度"));
    expect(typed.content.text).toEqual(after.content.text + "进度");
    expect(typed.content.runs.every((r) => r.style.verticalAlign == null)).toBe(
      true,
    );
    expect(typed.model.blocks[0].presentation.textAlignment).toBe("bottom");
    await page.reload();
    await expect(t.body).toHaveText(typed.content.text);
    await expect(t.body.locator("[data-run-start]").first()).toHaveCSS(
      "vertical-align",
      "bottom",
    );
  } finally {
    await t.remove();
  }
});
