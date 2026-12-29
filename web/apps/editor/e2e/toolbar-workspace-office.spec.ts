import { defaultImageTransform, type DocumentCommand, type SnapshotEnvelope } from "@open-office/schema/artifact";
import { test, expect, type Page, type APIRequestContext } from "@playwright/test";
import { readFile } from "node:fs/promises";
import { unzipSync, strFromU8 } from "fflate";
import { pdfFixture, pdfRoot, uploadPdf, pdfButton } from "./support/pdfFixture.js";
import { checkedControl } from "./support/toolbarChecks.js";
import { createDocumentFixture, deleteFixture, openDocument, waitForPersistedText } from "./support/fixtures.js";
const table = [
  ["Code", "Item", "Qty"],
  ["0017", "A & B", "12.5"],
  ["0024", null, "-9"],
  ["0042", "=2+3", "100"],
]
  .map((row, i) =>
    row.map((s, k) => (s ? `BT /F1 14 Tf ${55 + 120 * k} ${305 - i * 35} Td (${s}) Tj ET\n` : "")).join(""),
  )
  .join("");
const fixture = pdfFixture(["0.24 0.37 0.87 rg BT /F1 18 Tf 55 350 Td (Table <One>) Tj ET 0 0 0 rg\n" + table]);
const office = (page: Page) => page.getByRole("dialog", { name: "PDF 转 Office" });
const mark = (...labels: string[]) => labels.forEach((label) => checkedControl("PDF", "转 Office", label));
const options = [
  ["Word", "docx"],
  ["Excel", "xlsx"],
  ["PPT", "pptx"],
] as const;
const localFile = { name: "季度清单.pdf", mimeType: "application/pdf", buffer: fixture };
async function download(page: Page, ext: string, prefix: string) {
  const panel = office(page);
  const action = panel.getByRole("button", { name: "转换并下载" });
  const [saved] = await Promise.all([page.waitForEvent("download", { timeout: 60000 }), action.click()]);
  expect(saved.suggestedFilename()).toMatch(new RegExp("\\." + ext + "$"));
  const bytes = await readFile(await saved.path());
  await expect(panel).toBeHidden();
  await test.info().attach(prefix + "." + ext, { body: bytes, contentType: "application/octet-stream" });
  const zip = unzipSync(bytes);
  const text = (name: string) => strFromU8(zip[name]!);
  expect(text("[Content_Types].xml")).toContain("officedocument");
  return { bytes, zip, text };
}
async function reimport(request: APIRequestContext, ext: string, buffer: Buffer) {
  const response = await request.post(pdfRoot + "/import", {
    multipart: { file: { name: "转换." + ext, mimeType: "application/octet-stream", buffer } },
  });
  expect(response.ok(), await response.text()).toBeTruthy();
  const { id } = await response.json();
  try {
    const model = (await (await request.get(pdfRoot + "/" + id + "/snapshot")).json()).artifact.payload;
    expect(model.kind).toBe(
      ({ docx: "document", xlsx: "spreadsheet", pptx: "presentation" } as Record<string, string>)[ext],
    );
    expect(JSON.stringify(model.data)).toContain("Procurement");
    expect(JSON.stringify(model.data)).toContain("Settlement");
  } finally {
    await request.delete(pdfRoot + "/" + id);
  }
}
for (const [index, [label, ext]] of options.entries()) {
  test("三个专业工具栏的 PDF 转 " + label + " 均输出有内容且能重新导入的文件", async ({ request, page }) => {
    const file = await createDocumentFixture(request, "本地转换 " + ext);
    const snapshot = async () =>
      (await (await request.get(pdfRoot + "/" + file.artifactId + "/snapshot")).json()).artifact;
    try {
      await openDocument(page, file.artifactId);
      await page.locator(".block-row__content").first().fill("不可覆盖原文");
      await waitForPersistedText(request, file.artifactId, "不可覆盖原文");
      const original = await snapshot();
      const uploads: string[] = [];
      page.on("request", (req) => {
        if (req.method() === "POST" && req.url().includes("/import")) uploads.push(req.url());
      });
      const name = "PDF 转 " + label + " (." + ext + ")";
      for (const area of ["开始", "效率工具", "转换与图片"]) {
        await page.getByRole("tab", { name: area, exact: true }).click();
        await page.locator(".doc-ribbon__card").getByRole("button", { name: "PDF转换", exact: true }).click();
        await page.getByRole("menuitem", { name, exact: true }).click();
        const panel = office(page);
        await expect(panel.getByLabel("目标格式")).toHaveValue(ext);
        await expect(panel.getByText("转换并下载")).toBeDisabled();
        const picker = panel.getByLabel("本地 PDF");
        if (area === "开始" && index === 0) {
          await picker.setInputFiles({ ...localFile, buffer: Buffer.from("not a pdf") });
          await expect(panel.getByRole("alert")).toContainText("有效的 PDF");
        }
        await picker.setInputFiles(localFile);
        await expect(panel.getByText("共 3 页")).toBeVisible();
        if (area === "开始" && index === 0) {
          await test.info().attach("source.pdf", { body: fixture, contentType: "application/pdf" });
          await test.info().attach("office.png", { body: await page.screenshot(), contentType: "image/png" });
        }
        const { bytes, text, zip } = await download(page, ext, area === "开始" ? "editable" : area);
        if (ext === "docx") {
          const body = text("word/document.xml");
          expect(body).toContain("Table &lt;One&gt;");
          expect(body).toContain("A &amp; B");
          expect(body.match(/<w:sectPr>/g)).toHaveLength(3);
          expect(body).toContain("Delivery");
          expect(zip["word/media/page1.png"]).toBeDefined();
        } else if (ext === "xlsx") {
          const first = text("xl/worksheets/sheet1.xml");
          expect(first).toContain("0017");
          expect(first).toContain("<v>12.5</v>");
          expect(first).toMatch(/<c r="C6" t="n"><v>-9<\/v>/);
          expect(first).not.toContain('r="B6"');
          expect(first).toContain("=2+3");
          expect(first).not.toContain("<f>");
          expect(text("xl/worksheets/sheet2.xml")).toContain("Delivery");
        } else {
          expect(text("ppt/slides/slide1.xml")).toContain("<a:t>Procurement</a:t>");
          expect(text("ppt/slides/slide2.xml")).toContain("<a:t>Delivery</a:t>");
          expect(zip["ppt/media/page1.png"]).toBeDefined();
        }
        if (area === "开始") await reimport(request, ext, bytes);
        expect(await snapshot()).toEqual(original);
        checkedControl("文档", area, "PDF转换");
      }
      checkedControl("文档", "PDF 转换", name);
      expect(uploads).toEqual([]);
    } finally {
      await deleteFixture(request, file);
    }
  });
}
test("在线 PDF 转 Office 支持当前页、指定页序、整页图片和取消", async ({ page, request }) => {
  const id = await uploadPdf(page);
  const url = pdfRoot + "/" + id;
  const panel = office(page);
  const open = () => pdfButton(page, "PDF 转 Office").click();
  try {
    const original = await (await request.get(url + "/snapshot")).json();
    await pdfButton(page, "下一页").click();
    await open();
    await panel.getByText("取消", { exact: true }).click();
    await expect(panel).toBeHidden();
    mark("取消");
    await open();
    await panel.getByLabel("转换范围").selectOption("custom");
    await panel.getByLabel("指定页码", { exact: true }).fill("1,4");
    await panel.getByText("转换并下载").click();
    await expect(panel.getByRole("alert")).toContainText("超出范围");
    await panel.getByLabel("指定页码", { exact: true }).fill("3,1,3");
    await expect(panel.getByRole("alert")).toBeHidden();
    await test.info().attach("pages.png", { body: await page.screenshot(), contentType: "image/png" });
    const { text } = await download(page, "docx", "ordered");
    const body = text("word/document.xml");
    expect(body.indexOf("Settlement")).toBeLessThan(body.indexOf("Procurement"));
    expect(body).not.toContain("Delivery");
    expect(body.match(/<w:sectPr>/g)).toHaveLength(2);
    mark("转换范围", "指定页码", "转换并下载");
    for (const ext of ["docx", "pptx"]) {
      await open();
      await panel.getByLabel("目标格式").selectOption(ext);
      await panel.getByLabel("转换范围").selectOption("current");
      await panel.getByLabel("输出方式").selectOption("image");
      const { text, zip } = await download(page, ext, "raster");
      const word = ext === "docx";
      expect(text(word ? "word/document.xml" : "ppt/slides/slide1.xml")).not.toContain("Delivery");
      const png = Buffer.from(zip[(word ? "word" : "ppt") + "/media/page1.png"]!);
      expect([png.readUInt32BE(16), png.readUInt32BE(20)]).toEqual([1200, 1000]);
      expect(Object.keys(zip).filter((k) => k.endsWith(".png"))).toHaveLength(1);
    }
    mark("输出方式", "目标格式");
    await open();
    await panel.getByLabel("目标格式").selectOption("xlsx");
    await panel.getByLabel("转换范围").selectOption("current");
    await panel.getByRole("checkbox").uncheck();
    await expect(panel.getByText(/无文本层的页面保留为图片/)).toBeVisible();
    const book = await download(page, "xlsx", "current");
    expect(book.text("xl/workbook.xml")).toContain("第 2 页");
    expect(book.text("xl/worksheets/sheet1.xml")).toContain("Delivery");
    expect(await (await request.get(url + "/snapshot")).json()).toEqual(original);
    expect(await (await request.get(url + "/source")).body()).toEqual(pdfFixture());
    mark("识别扫描页文字（中英文 OCR）");
    checkedControl("PDF", "阅读与文件", "PDF 转 Office");
  } finally {
    await request.delete(url);
  }
});

test("在线 PDF 转换完成时重查复制权限，带强制水印时拒绝无水印的 Office 输出", async ({
  page,
  request,
  browser,
}) => {
  test.skip(process.env.OO_TRUST_USER_HEADER !== "1", "需本机多身份测试服务");
  const id = await uploadPdf(page),
    url = pdfRoot + "/" + id;
  const viewer = await browser.newPage({ extraHTTPHeaders: { "x-oo-user": "office-reader" } });
  try {
    expect(
      (await request.put(url + "/collaborators/office-reader", { data: { role: "viewer" } })).ok(),
    ).toBeTruthy();
    await viewer.goto("/?doc=" + id + "&shared=1");
    await expect(viewer.locator(".pdf-paper[data-ready=true]")).toBeVisible();
    const security = async (watermark: boolean, allowCopy: boolean) => {
      const current = await (await request.get(url + "/security")).json();
      expect(
        (await request.put(url + "/security", { data: { ...current, watermark, allowCopy } })).ok(),
      ).toBeTruthy();
    };
    const downloaded: string[] = [];
    viewer.on("download", (d) => downloaded.push(d.suggestedFilename()));
    await pdfButton(viewer, "PDF 转 Office").click();
    const panel = office(viewer);
    const action = panel.getByText("转换并下载");
    await security(true, true);
    await action.click();
    await expect(panel.getByRole("alert")).toContainText("安全水印");
    await security(false, true);
    let calls = 0;
    await viewer.route("**/api/artifacts/" + id + "/access", async (route) => {
      if (++calls === 2) await security(false, false);
      await route.continue();
    });
    await action.click();
    await expect(panel.getByRole("alert")).toContainText("禁止复制或导出");
    expect(calls).toBe(2);
    expect(downloaded).toEqual([]);
  } finally {
    await viewer.close();
    await request.delete(url);
  }
});

// Tiny PDF serializer for local CJK and raster-only test pages. Binary strings
// keep object offsets byte-exact even for an embedded JPEG.
function onePage(resources: string, commands: string, extra: string[]) {
  const parts = [
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 525 105] /Resources << ${resources} >> /Contents 4 0 R >>`,
    `<< /Length ${commands.length} >>\nstream\n${commands}\nendstream`,
    ...extra,
  ];
  let pdf = "%PDF-1.4\n",
    xref = "xref\n0 " + (parts.length + 1) + "\n0000000000 65535 f \n";
  for (const [index, obj] of parts.entries()) {
    xref += String(pdf.length).padStart(10, "0") + " 00000 n \n";
    pdf += `${index + 1} 0 obj\n${obj}\nendobj\n`;
  }
  return Buffer.from(
    pdf + xref + `trailer\n<< /Root 1 0 R /Size ${parts.length + 1} >>\nstartxref\n${pdf.length}\n%%EOF\n`,
    "latin1",
  );
}
test("中英文 PDF 文字层和扫描页支持本机识别，关闭 OCR 后保留原图", async ({ page, request }) => {
  test.setTimeout(120000);
  const file = await createDocumentFixture(request, "本机识别 PDF");
  try {
    await openDocument(page, file.artifactId);
    const open = async (buffer: Buffer) => {
      await page.locator(".doc-ribbon__card").getByRole("button", { name: "PDF转换", exact: true }).click();
      await page.getByRole("menuitem", { name: "PDF 转 Word (.docx)", exact: true }).click();
      const panel = office(page);
      await panel.getByLabel("本地 PDF").setInputFiles({ ...localFile, buffer });
      await expect(panel.getByText("共 1 页")).toBeVisible();
      return panel;
    };
    const cjk = onePage("/Font << /F1 5 0 R >>", "BT /F1 30 Tf 30 42 Td <5b635ea662a5544a> Tj ET", [
      "<< /Type /Font /Subtype /Type0 /BaseFont /STSong-Light /Encoding /UniGB-UCS2-H /DescendantFonts [6 0 R] >>",
      "<< /Type /Font /Subtype /CIDFontType0 /BaseFont /STSong-Light /CIDSystemInfo << /Registry (Adobe) /Ordering (GB1) /Supplement 4 >> /DW 1000 >>",
    ]);
    await open(cjk);
    expect((await download(page, "docx", "chinese")).text("word/document.xml")).toContain("季度报告");
    const data = await page.evaluate(() => {
      const canvas = document.createElement("canvas");
      canvas.width = 1050;
      canvas.height = 210;
      const ctx = canvas.getContext("2d")!;
      ctx.fillStyle = "white";
      ctx.fillRect(0, 0, 1050, 210);
      ctx.font = "80px Arial";
      ctx.fillStyle = "black";
      ctx.fillText("LOCAL DOCS 2026", 72, 132);
      return canvas.toDataURL("image/jpeg", 0.97).split(",")[1];
    });
    const jpeg = Buffer.from(data, "base64");
    const scan = onePage("/XObject << /Img 5 0 R >>", "q 525 0 0 105 0 0 cm /Img Do Q", [
      `<< /Type /XObject /Subtype /Image /Width 1050 /Height 210 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${jpeg.length} >>\nstream\n${jpeg.toString("latin1")}\nendstream`,
    ]);
    await test.info().attach("scan.pdf", { body: scan, contentType: "application/pdf" });
    const panel = await open(scan);
    await panel.getByRole("checkbox").uncheck();
    const png = await download(page, "docx", "scan-image");
    expect(png.zip["word/media/page1.png"]).toBeDefined();
    expect(png.text("word/document.xml")).not.toContain("LOCAL");
    await open(scan);
    const read = await download(page, "docx", "scan");
    expect(read.text("word/document.xml")).toMatch(/LOCAL\s+DOCS\s+2026/i);
    expect(read.zip["word/media/page1.png"]).toBeUndefined();
  } finally {
    await deleteFixture(request, file);
  }
});

test("文档转 OFD 保留跨页文字、底纹、水印和图片，预览可再次导出", async ({ page, request }) => {
  const file = await createDocumentFixture(request, "分页报告");
  const id = file.artifactId,
    url = pdfRoot + "/" + id;
  const read = async () => ((await (await request.get(url + "/snapshot")).json()) as SnapshotEnvelope).artifact;
  try {
    const upload = await request.post(url + "/assets", {
      multipart: {
        file: {
          name: "quarter.svg",
          mimeType: "image/svg+xml",
          buffer: Buffer.from(
            '<svg xmlns="http://www.w3.org/2000/svg" width="120" height="60"><rect width="120" height="60" fill="#1570ce"/><circle cx="39" cy="30" r="18" fill="white"/></svg>',
          ),
        },
      },
    });
    expect(upload.ok()).toBeTruthy();
    const { assetId } = await upload.json();
    const { revision, payload } = await read();
    if (payload.kind !== "document") throw Error("需要在线文档");
    const first = payload.data.blocks[0]!;
    const text = (text: string) => ({ text, runs: [] });
    const commands: DocumentCommand[] = [
      {
        type: "setPageSetup",
        pageSetup: { width: 390, height: 320, marginTop: 24, marginRight: 24, marginBottom: 24, marginLeft: 24 },
      },
      {
        type: "setPageAppearance",
        appearance: {
          columns: "single",
          shading: "#EDF7EE",
          watermark: { text: "样张", density: "dense", color: "#168053", opacity: 0.14 },
        },
      },
      { type: "replaceBlockText", blockId: first.id, content: text("AgentBuff 季度报告 <Q1> & Q2") },
      {
        type: "patchInlineRange",
        blockId: first.id,
        range: { start: 0, end: 9 },
        patch: { bold: true, color: "#17644D" },
      },
      {
        type: "insertBlock",
        index: 1,
        block: {
          ...first,
          id: "report-image",
          kind: { type: "image" },
          content: null,
          children: [],
          data: {
            type: "image",
            data: {
              assetId,
              alt: "report",
              originalAssetId: null,
              transform: defaultImageTransform(),
              size: { width: 120, height: 60, lockAspectRatio: true },
              placement: { offsetX: 0, offsetY: 0 },
              caption: "",
            },
          },
        },
      },
      {
        type: "insertBlock",
        index: 2,
        block: {
          ...first,
          id: "next-sheet",
          content: text("结算明细 Settlement"),
          presentation: { ...first.presentation, pageBreakBefore: true },
        },
      },
    ];
    const transactionId = crypto.randomUUID();
    const res = await request.post(url + "/transactions", {
      headers: { "If-Match": '"' + revision + '"', "x-transaction-id": transactionId },
      data: {
        protocolVersion: 1,
        transactionId,
        intentId: transactionId,
        artifactId: id,
        actorId: "e2e-ofd",
        baseRevision: revision,
        origin: "local",
        commands: commands.map((payload) => ({
          commandId: crypto.randomUUID(),
          typeId: "document." + payload.type,
          payload,
        })),
      },
    });
    expect(res.ok(), await res.text()).toBeTruthy();
    const original = await read();
    await openDocument(page, id);
    const preview = page.getByRole("dialog", { name: "分页预览" });
    const item = "文档转 OFD (.ofd)";
    const save = async (button: ReturnType<Page["getByRole"]>) => {
      const [saved] = await Promise.all([page.waitForEvent("download", { timeout: 15000 }), button.click()]);
      expect(saved.suggestedFilename()).toMatch(/\.ofd$/);
      const bytes = await readFile(await saved.path());
      const zip = unzipSync(bytes);
      const xml = (file: string) => strFromU8(zip[file]!);
      expect(xml("OFD.xml")).toContain("Doc_0/Document.xml");
      const doc = xml("Doc_0/Document.xml");
      expect(doc.match(/<ofd:Page ID=/g)).toHaveLength(2);
      const one = xml("Doc_0/Pages/Page_0/Content.xml"),
        two = xml("Doc_0/Pages/Page_1/Content.xml");
      expect(one).toContain("AgentBuff");
      expect(one).toContain("季度报告 &lt;Q1&gt; &amp; Q2");
      expect(one).toContain('Value="23 100 77"');
      expect(one).toContain('Value="237 247 238"');
      expect(one).not.toContain("Settlement");
      expect(two).toContain("结算明细 Settlement");
      expect(two).not.toContain("季度报告");
      expect(one.match(/<ofd:ImageObject /g)).toHaveLength(2);
      expect(two.match(/<ofd:ImageObject /g)).toHaveLength(1);
      expect(Object.keys(zip).filter((k) => k.endsWith(".png"))).toHaveLength(3);
      await expect(page.locator(".document-ofd-measure")).toHaveCount(0);
      return bytes;
    };
    for (const area of ["开始", "效率工具", "转换与图片"]) {
      await page.getByRole("tab", { name: area, exact: true }).click();
      await page.locator(".doc-ribbon__card").getByRole("button", { name: "PDF转换", exact: true }).click();
      const body = await save(page.getByRole("menuitem", { name: item, exact: true }));
      if (area === "开始") {
        await test.info().attach("example.ofd", { body, contentType: "application/ofd" });
        await save(preview.getByRole("button", { name: "导出 OFD" }));
        checkedControl("文档", "分页预览", "导出 OFD");
        // Simulate a permission change between rendering and saving.
        let checks = 0;
        const pattern = "**/api/artifacts/" + id + "/access";
        await page.route(pattern, async (route) => {
          const response = await route.fetch();
          const data = await response.json();
          if (++checks > 1) {
            data.role = "viewer";
            data.security.allowCopy = false;
          }
          await route.fulfill({ response, json: data });
        });
        const downloads: string[] = [];
        page.on("download", (d) => downloads.push(d.suggestedFilename()));
        await preview.getByRole("button", { name: "导出 OFD" }).click();
        await expect(preview.getByRole("alert")).toContainText("禁止复制或导出");
        await expect(page.locator(".document-ofd-measure")).toHaveCount(0);
        expect(downloads).toEqual([]);
        await page.unroute(pattern);
      }
      await preview.getByRole("button", { name: "关闭", exact: true }).click();
    }
    checkedControl("文档", "PDF 转换", item);
    expect(await read()).toEqual(original);
  } finally {
    await deleteFixture(request, file);
  }
});

test("101 页 PDF 可一次转换为单个 Excel，首尾顺序和全部工作表保留", async ({ page, request }) => {
  const file = await createDocumentFixture(request, "长 PDF 转换");
  try {
    await openDocument(page, file.artifactId);
    await page.getByRole("tab", { name: "开始", exact: true }).click();
    await page.locator(".doc-ribbon__card").getByRole("button", { name: "PDF转换", exact: true }).click();
    await page.getByRole("menuitem", {name:"PDF 转 Excel (.xlsx)",exact:true}).click();
    const titles = Array.from({length:101}, (_, i) => "Report" + (i + 1));
    await office(page).getByLabel("本地 PDF").setInputFiles({...localFile,buffer:pdfFixture([],titles)});
    await expect(office(page).getByText("共 101 页")).toBeVisible();
    const { zip, text } = await download(page, "xlsx", "long-pdf");
    expect(Object.keys(zip).filter(name => /^xl\/worksheets\/sheet\d+\.xml$/.test(name))).toHaveLength(101);
    for (const [i,title] of titles.entries()) expect(text("xl/worksheets/sheet"+(i+1)+".xml")).toContain(title);
  } finally {
    await deleteFixture(request, file);
  }
});
