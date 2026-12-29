import { expect, test } from "@playwright/test";
import { readFile } from "node:fs/promises";
import { pdfButton, pdfRoot, uploadPdf } from "./support/pdfFixture.js";

function fixture(special = "") {
  const stream = (body: string, attrs = "") =>
    "<< " +
    attrs +
    " /Length " +
    body.length +
    " >>\nstream\n" +
    body +
    "\nendstream";
  const box = (content: string) =>
    stream(
      "q 1 g 0 0 20 20 re f 0 G 1 1 18 18 re S " + content + " Q",
      "/Type /XObject /Subtype /Form /Resources <<>> /BBox [0 0 20 20]",
    );
  const objs = [
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [7 0 R 8 0 R 9 0 R 10 0 R 15 0 R] /DA (/F1 12 Tf 0 g) /DR << /Font << /F1 3 0 R >> >> >> >>",
    "<< /Type /Pages /Count 2 /Kids [4 0 R 5 0 R] /MediaBox [0 0 420 560] /Resources << /Font << /F1 3 0 R >> >> >>",
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
    "<< /Type /Page /Parent 2 0 R /Contents 6 0 R /Annots [7 0 R 8 0 R 9 0 R 11 0 R 12 0 R] >>",
    "<< /Type /Page /Parent 2 0 R /Contents 16 0 R /Annots [15 0 R] >>",
    stream("BT /F1 24 Tf 55 470 Td (Invoice) Tj ET"),
    "<< /Type /Annot /Subtype /Widget /P 4 0 R /FT /Tx /T (customer) /V (Taylor) /MaxLen 40 /Ff 2 /F 4 /Rect [55 348 300 376] " +
      special +
      " >>",
    "<< /Type /Annot /Subtype /Widget /P 4 0 R /FT /Btn /T (approved) /V /Yes /AS /Yes /AP << /N << /Yes 13 0 R /Off 14 0 R >> >> /F 4 /Rect [55 284 75 304] >>",
    "<< /Type /Annot /Subtype /Widget /P 4 0 R /FT /Ch /T (region) /V (E) /Ff 131072 /Opt [[(E)(East)] [(W)(West)]] /F 4 /Rect [55 228 240 255] >>",
    "<< /FT /Btn /Ff 32768 /T (plan) /V /A /Kids [11 0 R 12 0 R] >>",
    "<< /Type /Annot /Subtype /Widget /Parent 10 0 R /P 4 0 R /AS /A /AP << /N << /A 13 0 R /Off 14 0 R >> >> /F 4 /Rect [55 168 75 188] >>",
    "<< /Type /Annot /Subtype /Widget /Parent 10 0 R /P 4 0 R /AS /Off /AP << /N << /B 13 0 R /Off 14 0 R >> >> /F 4 /Rect [100 168 120 188] >>",
    box("0 g 5 5 10 10 re f"),
    box(""),
    "<< /Type /Annot /Subtype /Widget /P 5 0 R /FT /Tx /T (office) /V <feff4e0a6d77> /Ff 1 /F 4 /Rect [55 340 260 370] >>",
    stream("BT /F1 24 Tf 55 470 Td (Notes) Tj ET"),
  ];
  let pdf = "%PDF-1.7\n";
  let offsets = "xref\n0 " + (objs.length + 1) + "\n0000000000 65535 f \n";
  for (const [i, obj] of objs.entries()) {
    offsets += String(pdf.length).padStart(10, "0") + " 00000 n \n";
    pdf += i + 1 + " 0 obj\n" + obj + "\nendobj\n";
  }
  return Buffer.from(
    pdf +
      offsets +
      "trailer\n<< /Size " +
      (objs.length + 1) +
      " /Root 1 0 R >>\nstartxref\n" +
      pdf.length +
      "\n%%EOF\n",
  );
}

test("PDF 原文替换后保留两页可填写字段、单选组及中文只读字段，重开仍可识别", async ({
  page,
  request,
}, info) => {
  const source = fixture();
  const original = pdfRoot + "/" + (await uploadPdf(page, source));
  let copy = "";
  try {
    const panel = page.getByRole("dialog", { name: "替换 PDF 原文" });
    const form = panel.getByLabel("保留可填写表单");
    await pdfButton(page, "替换原文").click();
    await expect(form).not.toBeChecked();
    await form.check();
    await expect(panel).toContainText(/已核对\s*5\s*个字段/);
    await panel.getByLabel("替换为").fill("订单");
    await panel.getByLabel("保留其他横排文字的搜索和复制").check();
    const [download] = await Promise.all([
      page.waitForEvent("download"),
      panel.getByText("下载替换副本").click(),
    ]);
    const result = await readFile(await download.path());
    expect(result.toString("latin1")).toContain("/AcroForm");
    expect(result.toString("latin1")).not.toContain("Invoice");
    await info.attach("form.pdf", {
      body: result,
      contentType: "application/pdf",
    });
    expect(await (await request.get(original + "/source")).body()).toEqual(
      source,
    );
    copy = pdfRoot + "/" + (await uploadPdf(page, result));
    await expect(page.locator(".pdf-text")).toContainText("订单");
    await pdfButton(page, "替换原文").click();
    await form.check();
    await expect(panel).toContainText(/已核对\s*5\s*个字段/);
    await panel.getByText("取消").click();
    await pdfButton(page, "下一页").click();
    await expect(page.locator(".pdf-text")).toContainText("Notes");
  } finally {
    if (copy) await request.delete(copy);
    await request.delete(original);
  }
});

test("PDF 表单包含动作时不导出交互副本，明确取消后可导出静态副本", async ({
  page,
  request,
}) => {
  const url =
    pdfRoot +
    "/" +
    (await uploadPdf(
      page,
      fixture("/AA << /K << /S /JavaScript /JS (void 0) >> >>"),
    ));
  try {
    await pdfButton(page, "替换原文").click();
    const panel = page.getByRole("dialog", { name: "替换 PDF 原文" });
    await panel.getByLabel("替换为").fill("新单据");
    const keep = panel.getByLabel("保留可填写表单");
    await keep.check();
    await expect(panel).toContainText("无法保留表单");
    await expect(panel.getByText("下载替换副本")).toBeDisabled();
    await keep.uncheck();
    const [download] = await Promise.all([
      page.waitForEvent("download"),
      panel.getByText("下载替换副本").click(),
    ]);
    const bytes = (await readFile(await download.path())).toString("latin1");
    expect(bytes).not.toMatch(/\/AcroForm|\/JavaScript/);
  } finally {
    await request.delete(url);
  }
});
