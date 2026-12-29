import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import type { DocumentBlock, DocumentCommand, PageColumns, SnapshotEnvelope } from "@open-office/schema/artifact";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";
import { createDocumentFixture, deleteFixture, openDocument } from "../support/fixtures.js";

const base = "http://127.0.0.1:8788/api/artifacts/";
const text = (text: string) => ({ text, runs: [] });

async function prepare(request: APIRequestContext, page: Page, id: string, columns: PageColumns,
  commands: (first: DocumentBlock) => DocumentCommand[]) {
  const read = async () => (await (await request.get(base + id + "/snapshot")).json() as SnapshotEnvelope).artifact;
  const { revision, payload } = await read();
  if (payload.kind !== "document") throw new Error("需要在线文档");
  const transactionId = crypto.randomUUID();
  const operations: DocumentCommand[] = [
    { type: "setPageSetup", pageSetup: { width: 390, height: 320, marginTop: 24, marginRight: 24, marginBottom: 24, marginLeft: 24 } },
    { type: "setPageAppearance", appearance: { columns, shading: "#EDF7EE", watermark: null } },
    ...commands(payload.data.blocks[0]),
  ];
  const result = await request.post(base + id + "/transactions", {
    headers: { "If-Match": '"' + revision + '"', "x-transaction-id": transactionId },
    data: {
      protocolVersion: 1, transactionId, intentId: transactionId, artifactId: id, actorId: "e2e-columns",
      baseRevision: revision, origin: "local",
      commands: operations.map(payload => ({ commandId: crypto.randomUUID(), typeId: "document." + payload.type, payload })),
    },
  });
  expect(result.ok(), await result.text()).toBeTruthy();
  const before = await read();
  await openDocument(page, id);
  await page.getByRole("tab", { name: "视图", exact: true }).click();
  await page.locator(".doc-ribbon__card").getByRole("button", { name: "分页预览", exact: true }).click();
  const preview = page.getByRole("dialog", { name: "分页预览" });
  const paper = preview.locator(".document-preview__paper");
  await expect(paper.locator(".page-column-grid")).toHaveAttribute("data-column-layout", columns);
  await page.evaluate(() => document.fonts.ready.then(() => undefined));
  const status = preview.getByRole("status");
  const count = Number((await status.innerText()).match(/\/\s*(\d+)/)?.[1]);
  const next = async (number: number) => {
    await preview.getByRole("button", { name: "下一页" }).click();
    await expect(status).toHaveText("第 " + number + " / " + count + " 页");
  };
  const print = async () => {
    await page.evaluate(() => { window.print = () => { document.documentElement.dataset.printed = "yes"; }; });
    await preview.getByRole("button", { name: "打印 / 另存 PDF" }).click();
    await expect(page.locator("html")).toHaveAttribute("data-printed", "yes");
    await page.emulateMedia({ media: "print" });
    const output = page.locator("#document-preview-print .document-preview__paper");
    await expect(output).toHaveCount(count);
    return output;
  };
  const close = async () => {
    await page.emulateMedia({ media: "screen" });
    await preview.getByRole("button", { name: "关闭", exact: true }).click();
    await expect(preview).toHaveCount(0);
    expect(await read()).toEqual(before);
  };
  return { count, paper, next, close, print };
}

const paragraph = Array.from({ length: 64 }, (_, i) =>
  "S" + String(i + 1).padStart(3, "0") + " 核对表格与正文，保留标题和链接。" + (i % 9 === 3 ? "👩‍💻e\u0301\n" : "")
).join("");
const last = "此段必须独占新页";

for (const layout of ["two", "three", "left", "right"] as const) {
  test(layout + " 分栏长段按页逐栏续排，打印保留样式、手动分页和全文", async ({ page, request, browserName }, info) => {
    const file = await createDocumentFixture(request, "分栏续排 " + layout);
    try {
      const { count, paper, next, close, print } = await prepare(request, page, file.artifactId, layout, first => [
        { type: "replaceBlockText", blockId: first.id, content: text(paragraph) },
        { type: "patchInlineRange", blockId: first.id, range: { start: 0, end: Array.from(paragraph).length },
          patch: { link: { type: "external", url: "https://example.org/columns" } } },
        { type: "patchInlineRange", blockId: first.id, range: { start: 3, end: 39 }, patch: { bold: true, color: "#17644D" } },
        { type: "setBlockPresentation", blockId: first.id, patch: { firstLineIndent: 1, lineHeight: 1.5, spacingBefore: 8, spacingAfter: 6 } },
        { type: "insertBlock", index: 1, block: { ...first, id: "new-sheet", content: text(last),
          presentation: { ...first.presentation, pageBreakBefore: true } } },
      ]);
      expect(count).toBeGreaterThan(2);
      const prev = page.getByRole("button", { name: "上一页", exact: true });
      await expect(prev).toBeDisabled();
      await prev.evaluate(button => (button as HTMLButtonElement).click());
      await expect(page.getByRole("dialog", { name: "分页预览" }).getByRole("status")).toHaveText("第 1 / " + count + " 页");
      const pages: string[][] = [];
      for (let i = 0; i < count; i++) {
        if (i) await next(i + 1);
        const columns = paper.locator(".page-column-grid > div");
        await expect(columns).toHaveCount(layout === "three" ? 3 : 2);
        const contents = await columns.evaluateAll(nodes => nodes.map(node => {
          const part = node.querySelector("p");
          if (!part) return "";
          const slice = node.closest(".document-preview__slice")!.getBoundingClientRect();
          if (part.getBoundingClientRect().bottom > slice.bottom + 0.1) throw new Error("栏尾内容溢出");
          if (part.hasAttribute("data-continuation") && getComputedStyle(part).textIndent !== "0px") throw new Error("续排重复缩进");
          return (part as HTMLElement).innerText;
        }));
        if (i < count - 2) expect(contents.every(Boolean)).toBeTruthy();
        if (i < count - 1) {
          await expect(paper.locator("a").first()).toBeVisible();
          if (!i) await expect(paper.locator("strong").first()).toBeVisible();
          expect(contents.join("")).not.toContain(last);
        }
        if (i === 0 && (layout === "left" || layout === "right")) {
          const ratio = contents[0].length / contents[1].length;
          if (layout === "left") expect(ratio).toBeLessThan(0.75);
          else expect(ratio).toBeGreaterThan(1.4);
          await info.attach(layout + "-preview.png", { body: await page.screenshot({ animations: "disabled" }), contentType: "image/png" });
        }
        pages.push(contents);
      }
      expect(pages.at(-1)?.join("")).toBe(last);
      const nav = page.getByRole("navigation", { name: "预览翻页" });
      const nextButton = nav.getByRole("button", { name: "下一页" });
      await expect(nextButton).toBeDisabled();
      await nextButton.evaluate(button => (button as HTMLButtonElement).click());
      await expect(nav.getByRole("status")).toHaveText("第 " + count + " / " + count + " 页");
      await nav.getByRole("button", { name: "上一页" }).click();
      await expect(nav.getByRole("status")).toHaveText("第 " + (count - 1) + " / " + count + " 页");
      await expect(paper).not.toContainText(last);
      expect(pages.slice(0, -1).flat().join("")).toBe(paragraph);
      const output = await print();
      const printed = await output.evaluateAll(sheets => sheets.map(sheet =>
        Array.from(sheet.querySelectorAll<HTMLElement>(".page-column-grid > div"), column => column.querySelector("p")?.innerText ?? "")));
      expect(printed).toEqual(pages);
      if (browserName === "chromium") {
        const pdf = await page.pdf({ printBackground: true, preferCSSPageSize: true });
        expect(pdf.toString("latin1").match(/\/Type\s*\/Page\b/g)?.length).toBe(count);
        await info.attach(layout + "-columns.pdf", { body: pdf, contentType: "application/pdf" });
      }
      await close();
      for (const label of ["上一页", "下一页", "打印 / 另存 PDF", "关闭"]) checkedControl("文档", "分页预览", label);
      for (const label of ["上一页", "下一页"]) checkedGuard("文档", "分页预览", label);
    } finally { await deleteFixture(request, file); }
  });
}

test("多页表格在完整行之间换栏，纵向合并组只打印一次", async ({ page, request }, info) => {
  const file = await createDocumentFixture(request, "分栏表格");
  const labels = Array.from({ length: 45 }, (_, i) => "T" + String(i + 1).padStart(2, "0"));
  try {
    const { count, paper, next, print, close } = await prepare(request, page, file.artifactId, "left", first => [
      { type: "replaceBlockText", blockId: first.id, content: text("分栏核对记录") },
      { type: "insertBlock", index: 1, block: { ...first, id: "table", kind: { type: "table" }, content: null,
        data: { type: "table", data: {
          columns: [{ id: "c1", width: 80 }, { id: "c2", width: 120 }],
          rows: labels.map((label, index) => ({ id: "r" + index, height: 35,
            cells: [{ id: label + "a", content: text(label) }, { id: label + "b", content: text("第" + (index + 1) + "行") }] })),
          mergedRanges: [{ startRowId: "r7", endRowId: "r10", startColumnId: "c2", endColumnId: "c2" }],
        } },
      } },
      { type: "insertBlock", index: 2, block: { ...first, id: "summary", content: text("记录结束") } },
    ]);
    expect(count).toBeGreaterThan(1);
    const runs: string[][] = [];
    for (let i = 0; i < count; i++) {
      if (i) await next(i + 1);
      const tables = paper.locator("table");
      const results = await tables.evaluateAll(elements => elements.map(table => {
        const parent = table.parentElement!.getBoundingClientRect();
        const rect = table.getBoundingClientRect();
        const slice = table.closest(".document-preview__slice")!.getBoundingClientRect();
        if (rect.width > parent.width + 1 || rect.bottom > slice.bottom + 1) throw new Error("表格溢出正文");
        const firstWidth = table.querySelector("td")!.getBoundingClientRect().width;
        if (Math.abs(firstWidth / rect.width - 0.4) > 0.02) throw new Error("续表未保留原列宽比例");
        return Array.from(table.querySelectorAll("tr"), row => row.cells[0].textContent ?? "");
      }));
      runs.push(...results);
      if (i === 0) await info.attach("table-preview.png", { body: await page.screenshot({ animations: "disabled" }), contentType: "image/png" });
    }
    expect(runs.flat()).toEqual(labels);
    expect(runs.find(rows => rows.includes("T08"))).toEqual(expect.arrayContaining(["T09", "T10", "T11"]));
    await expect(paper).toContainText("记录结束");
    const output = await print();
    expect(await output.locator("table").evaluateAll(elements =>
      elements.map(table => Array.from(table.querySelectorAll("tr"), row => row.cells[0].textContent ?? "")))).toEqual(runs);
    await expect(output.locator("td[rowspan='4']")).toHaveCount(1);
    await close();
  } finally { await deleteFixture(request, file); }
});

test("段中不分页保持整段，手动分隔后的短文平衡两栏", async ({ page, request }) => {
  const file = await createDocumentFixture(request, "分栏整段");
  try {
    const lines = Array.from({ length: 8 }, (_, i) => "行" + i).join("\n");
    const { count, paper, next, print, close } = await prepare(request, page, file.artifactId, "two", first => [
      { type: "replaceBlockText", blockId: first.id, content: text(lines) },
      { type: "setBlockPresentation", blockId: first.id, patch: { lineHeight: 1.5 } },
      { type: "insertBlock", index: 1, block: { ...first, id: "kept", content: text(lines),
        presentation: { ...first.presentation, lineHeight: 1.5, keepLines: true } } },
      { type: "insertBlock", index: 2, block: { ...first, id: "balanced", content: text(lines),
        presentation: { ...first.presentation, lineHeight: 1.5, pageBreakBefore: true } } },
    ]);
    expect(count).toBe(2);
    await expect(paper.locator('[data-block-id="kept"]')).toHaveCount(1);
    expect(await paper.locator(".page-column-grid > div").nth(1).locator("p").innerText()).toBe(lines);
    await next(2);
    const pieces = paper.locator('[data-block-id="balanced"]');
    await expect(pieces).toHaveCount(2);
    const heights = await pieces.evaluateAll(nodes => nodes.map(node => node.getBoundingClientRect().height));
    expect(Math.abs(heights[0] - heights[1])).toBeLessThanOrEqual(24);
    expect((await pieces.allInnerTexts()).join("")).toBe(lines);
    const output = await print();
    await expect(output.first().locator('[data-block-id="kept"]')).toHaveCount(1);
    await expect(output.last().locator('[data-block-id="balanced"]')).toHaveCount(2);
    await close();
  } finally { await deleteFixture(request, file); }
});

for (const layout of ["two", "three", "left", "right"] as const) {
  test(layout + " 换栏保护孤行、连续标题和表格首组，手动分页优先", async ({ request, page, browserName }, info) => {
    const file = await createDocumentFixture(request, "栏间段落保护 " + layout);
    const intro = "周五确认场地\n周六搭建展台\n周日开放参观";
    const wrapped = "一二三四五六七八九十".repeat(55);
    try {
      const { count, paper, next, print, close } = await prepare(request, page, file.artifactId, layout, first => {
        const blocks = [
          { id: "plan", value: "工作安排", style: { keepNext: true } },
          { id: "dates", value: "开放日程", style: { keepNext: true } },
          { id: "intro", value: intro, style: { widowControl: true } },
          { id: "budget", value: "经费清单", style: { pageBreakBefore: true, keepNext: true } },
          { id: "prices", value: "经费明细", style: {} },
          { id: "before", value: "资料附后", style: { pageBreakBefore: true, keepNext: true } },
          { id: "after", value: "项目资料", style: { pageBreakBefore: true, keepNext: true } },
          { id: "text", value: wrapped, style: { widowControl: true } },
        ];
        return [
          { type: "replaceBlockText", blockId: first.id, content: text("活动简报") },
          ...blocks.map(({ id, value, style }, i): DocumentCommand => ({
            type: "insertBlock", index: i + 1, block: id === "prices"
              ? { ...first, id, kind: { type: "table" }, content: null, data: { type: "table", data: {
                columns: [{ id: "a", width: 70 }, { id: "b", width: 50 }],
                rows: ["布展", "物料", "交通"].map((label, j) => ({ id: "r" + j, height: 38, cells: [
                  { id: "item" + j, content: text(label) }, { id: "sum" + j, content: text("300") },
                ] })),
                mergedRanges: [{ startRowId: "r0", endRowId: "r1", startColumnId: "b", endColumnId: "b" }],
              } } }
              : { ...first, id, presentation: { ...first.presentation, lineHeight: { rule: "exact", twips: 360 }, ...style }, content: text(value) },
          })),
        ];
      });
      const read = () => paper.locator(".page-column-grid > div").allInnerTexts();
      const sheets: string[][] = [];
      for (let i = 0; i < count; i++) {
        if (i) await next(i + 1);
        sheets.push(await read());
        if (i < 2 && layout === "two") {
          await info.attach("group-" + i + ".png", { body: await paper.screenshot({ animations: "disabled" }), contentType: "image/png" });
        }
      }
      await info.attach(layout + ".json", { body: JSON.stringify(sheets), contentType: "application/json" });
      const output = await print();
      const printed = await output.evaluateAll(pages => pages.map(sheet => Array.from(
        sheet.querySelectorAll<HTMLElement>(".page-column-grid > div"), column => column.innerText)));
      expect(printed).toEqual(sheets);
      expect(sheets[0].some(column => column.includes("工作安排") && column.includes("开放日程") && column.includes(intro))).toBe(true);
      expect(sheets[1].some(column => column.includes("经费清单") && column.includes("布展") && column.includes("物料"))).toBe(true);
      expect(sheets[2].join("").trim()).toBe("资料附后");
      expect(sheets[3][0]).toContain("项目资料");
      const runs = output.locator('[data-block-id="text"]');
      expect((await runs.allTextContents()).join("")).toBe(wrapped);
      const lines = await runs.evaluateAll(nodes => nodes.map(node => Math.round(
        node.getBoundingClientRect().height / parseFloat(getComputedStyle(node).lineHeight))));
      expect(lines.length).toBeGreaterThan(1);
      expect(Math.min(...lines)).toBeGreaterThanOrEqual(2);
      await expect(output.locator("td[rowspan='2']")).toHaveCount(1);
      if (browserName === "chromium") {
        // The afterprint handler removes the print projection, so capture
        // the column boundaries in PDF points before asking Chromium to print.
        const origins = await output.evaluateAll(pages => pages.map(sheet =>
          Array.from(sheet.querySelectorAll(".page-column-grid > div"), column =>
            (column.getBoundingClientRect().left - sheet.getBoundingClientRect().left) * 72 / 96)));
        const pdf = await page.pdf({ printBackground: true, preferCSSPageSize: true });
        await info.attach(layout + ".pdf", { body: pdf, contentType: "application/pdf" });
        const { getDocument } = await import("pdfjs-dist/legacy/build/pdf.mjs");
        const task = getDocument({ data: new Uint8Array(pdf), useSystemFonts: true });
        try {
          const doc = await task.promise;
          expect(doc.numPages).toBe(count);
          for (const [i, columns] of sheets.entries()) {
            const content = await (await doc.getPage(i + 1)).getTextContent();
            const starts = origins[i];
            const printedColumns = columns.map(() => "");
            for (const item of content.items) {
              if (!("str" in item) || !item.str.trim()) continue;
              const x = item.transform[4];
              const index = starts.filter(start => start <= x + 1).length - 1;
              expect(index).toBeGreaterThanOrEqual(0);
              printedColumns[index] += item.str;
            }
            // Some macOS PDF font subsets map shared glyphs to Kangxi
            // radicals. Fold only that range in the extracted PDF text.
            const compact = (value: string) => value.replace(/\s/g, "");
            expect(printedColumns.map(value =>
              compact(value).replace(/[\u2f00-\u2fd5]/gu, glyph => glyph.normalize("NFKC"))))
              .toEqual(columns.map(compact));
          }
        } finally { await task.destroy(); }
      }
      await close();
    } finally { await deleteFixture(request, file); }
  });
}

test("孤行控制只影响启用段，跨页续排保留末两行，超长连排可向前推进", async ({ request, page }) => {
  const file = await createDocumentFixture(request, "同文对照");
  try {
    const short = "起草\n核对\n签发";
    const long = Array.from({ length: 29 }, (_, i) => "记录" + (i + 1)).join("\n");
    const { count, paper, next, print, close } = await prepare(request, page, file.artifactId, "two", first => [
      { type: "replaceBlockText", blockId: first.id, content: text(short) },
      { type: "setBlockPresentation", blockId: first.id, patch: { widowControl: false, lineHeight: { rule: "exact", twips: 360 } } },
      ...[short, long, ...Array.from({ length: 24 }, (_, i) => "编号" + (i + 1))].map((value, i): DocumentCommand => ({
        type: "insertBlock", index: i + 1, block: {
          ...first, id: "part-" + i, content: text(value), presentation: {
            ...first.presentation, lineHeight: { rule: "exact", twips: 360 },
            pageBreakBefore: i < 3, widowControl: true, keepNext: i >= 2,
          },
        },
      })),
    ]);
    const shortParts = () => paper.locator(".page-column-grid p").allInnerTexts();
    const split = await shortParts();
    expect(split).toHaveLength(2);
    expect(split.join("")).toBe(short);
    await next(2);
    expect(await shortParts()).toEqual([short]);
    const output = await print();
    const continuation = output.locator('[data-block-id="part-1"]');
    const pieces = await continuation.allInnerTexts();
    expect(pieces.length).toBeGreaterThanOrEqual(3);
    expect(pieces.join("")).toBe(long);
    for (const piece of pieces) expect(piece.trim().split("\n").length).toBeGreaterThanOrEqual(2);
    const labels = (await output.locator(".page-column-grid p").allInnerTexts()).filter(label => label.startsWith("编号"));
    expect(labels).toEqual(Array.from({ length: 24 }, (_, i) => "编号" + (i + 1)));
    expect(count).toBeLessThan(10);
    for (const sheet of await output.all()) expect((await sheet.innerText()).trim()).not.toBe("");
    await close();
  } finally { await deleteFixture(request, file); }
});
