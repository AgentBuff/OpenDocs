import { expect, test } from "@playwright/test";
import { readFile } from "node:fs/promises";
import { unzipSync, strFromU8 } from "fflate";
import { createDocumentFixture, deleteFixture, openDocument } from "./support/fixtures.js";
import { pdfFixture } from "./support/pdfFixture.js";

for (const format of ["xlsx","docx","pptx"]) test("PDF 转 " + format + " 按页面方向还原跨列标题、跨行编号和公式文本", async ({page, request}) => {
  const file = await createDocumentFixture(request, "旋转合并单元格");
  try {
    await openDocument(page, file.artifactId);
    await page.getByRole("tab", {name:"开始", exact:true}).click();
    await page.locator(".doc-ribbon__card").getByRole("button", {name:"PDF转换",exact:true}).click();
    await page.getByRole("menuitem", {name:"PDF 转 Excel (.xlsx)",exact:true}).click();
    const panel = page.getByRole("dialog",{name:"PDF 转 Office"});
    await panel.getByLabel("目标格式").selectOption(format);
    const table = `q 1 0 0 1 40 200 cm
0 G 1 w 0 0 330 120 re S
0 80 m 330 80 l 110 40 m 330 40 l S
110 0 m 110 80 l 220 0 m 220 80 l S
BT /F1 14 Tf 138 95 Td (Inventory) Tj ET
BT /F1 14 Tf 10 35 Td (0017) Tj ET
BT /F1 14 Tf 120 55 Td (=2+3) Tj ET
BT /F1 14 Tf 230 55 Td (7.5) Tj ET
BT /F1 14 Tf 230 15 Td (-9) Tj ET
Q\n`;
    const buffer = pdfFixture(Array(4).fill(table), ["North","East","South","West"], [0,90,180,270]);
    await panel.getByLabel("本地 PDF").setInputFiles({name:"旋转.pdf",mimeType:"application/pdf",buffer});
    await expect(panel.getByText("共 4 页")).toBeVisible();
    const [download] = await Promise.all([page.waitForEvent("download"),panel.getByText("转换并下载").click()]);
    const bytes = await readFile(await download.path());
    const zip = unzipSync(bytes);
    await test.info().attach("rotated."+format,{body:bytes,contentType:"application/octet-stream"});
    if (format === "docx") {
      const doc = strFromU8(zip["word/document.xml"]!);
      for (const tag of ['<w:tbl>', '<w:gridSpan w:val="3"/>','<w:vMerge w:val="restart"/>','<w:vMerge w:val="continue"/>','>Inventory</w:t>','>0017</w:t>'])
        expect(doc.split(tag).length - 1, tag).toBe(4);
      return;
    }
    for (let i = 1; i <= 4; i++) {
      if (format === "pptx") {
        const slide = strFromU8(zip["ppt/slides/slide"+i+".xml"]!);
        expect(slide).toContain("<a:t>Inventory</a:t>");
        expect(slide).toContain("<a:t>0017</a:t>");
        expect(slide).toContain("<a:t>=2+3</a:t>");
        expect(slide.indexOf("Inventory")).toBeLessThan(slide.indexOf("0017"));
        continue;
      }
      const sheet = strFromU8(zip["xl/worksheets/sheet"+i+".xml"]!);
      expect(sheet).toContain('<mergeCell ref="A3:C3"/>');
      expect(sheet).toContain('<mergeCell ref="A4:A5"/>');
      expect(sheet).toContain('>Inventory</t>');
      expect(sheet).toContain('>0017</t>');
      expect(sheet).toContain('>=2+3</t>');
      expect(sheet).not.toContain('<f>');
      expect(sheet).not.toContain('r="B5"');
      expect(sheet).toContain('<c r="C5" t="n"><v>-9</v>');
    }
  } finally {
    await deleteFixture(request,file);
  }
});

test("同一页左右及上下三张表保留独立合并、旋转标签、居间文字与前导零", async ({page, request}) => {
  const file = await createDocumentFixture(request, "多张表格");
  const table = (x:number, y:number, title:string, cells:string) => `q 1 0 0 1 ${x} ${y} cm
0 G 1 w 0 0 160 100 re S 0 65 m 160 65 l 80 0 m 80 65 l S
BT /F1 12 Tf 17 77 Td (${title}) Tj ET
${cells}
Q\n`;
  const extra = table(20,250,"First grid",`BT /F1 11 Tf 0 -1 1 0 16 52 Tm (Down) Tj ET
BT /F1 11 Tf 0 1 -1 0 103 8 Tm (Up) Tj ET`) +
    table(220,250,"Second grid",`BT /F1 12 Tf 10 24 Td (00173) Tj 80 0 Td (=7+8) Tj ET`) +
    "BT /F1 12 Tf 20 205 Td (Between the tables) Tj ET\n" +
    table(20,70,"Third grid",`BT /F1 12 Tf 10 24 Td (Value) Tj 80 0 Td (-27) Tj ET`) +
    "BT /F1 11 Tf 20 37 Td (End note) Tj ET\n";
  const buffer = pdfFixture([extra],["Balance report"]);
  try {
    await openDocument(page, file.artifactId);
    for (const format of ["docx","xlsx","pptx"]) {
      await page.getByRole("tab", {name:"开始",exact:true}).click();
      await page.locator(".doc-ribbon__card").getByRole("button",{name:"PDF转换",exact:true}).click();
      await page.getByRole("menuitem",{name:"PDF 转 Excel (.xlsx)",exact:true}).click();
      const panel = page.getByRole("dialog",{name:"PDF 转 Office"});
      await panel.getByLabel("目标格式").selectOption(format);
      await panel.getByLabel("本地 PDF").setInputFiles({name:"三张表.pdf",mimeType:"application/pdf",buffer});
      await expect(panel.getByText("共 1 页")).toBeVisible();
      const [download] = await Promise.all([page.waitForEvent("download"),panel.getByText("转换并下载").click()]);
      const bytes = await readFile(await download.path());
      await test.info().attach("grids."+format,{body:bytes,contentType:"application/octet-stream"});
      const zip = unzipSync(bytes);
      const path = format === "docx" ? "word/document.xml" : format === "xlsx" ? "xl/worksheets/sheet1.xml" : "ppt/slides/slide1.xml";
      const xml = strFromU8(zip[path]!);
      for (const text of ["First grid","Second grid","Third grid","Between the tables","Down","Up","00173","=7+8","End note"])
        expect(xml.split(">"+text+"<").length - 1, format+" "+text).toBe(1);
      if (format === "xlsx") {
        for (const range of ["A3:B3","D3:E3","A6:B6"]) expect(xml).toContain(`<mergeCell ref="${range}"/>`);
        expect(xml).toContain('<c r="A4" s="1"');
        expect(xml).toContain('<c r="B4" s="2"');
        expect(xml).toContain('<c r="D4" t="inlineStr">');
        expect(xml).toContain('<c r="B7" t="n"><v>-27</v>');
        expect(xml).not.toContain("<f>");
        const styles = strFromU8(zip["xl/styles.xml"]!);
        expect(styles).toContain('textRotation="180"');
        expect(styles).toContain('textRotation="90"');
      } else if (format === "docx") {
        expect(xml.match(/<w:tbl>/g)).toHaveLength(3);
        expect(xml.match(/<w:gridSpan w:val="2"/g)).toHaveLength(3);
        expect(xml).toContain('<w:textDirection w:val="tbRl"/>');
        expect(xml).toContain('<w:textDirection w:val="btLr"/>');
      } else {
        expect(xml).toContain('rot="5400000"');
        expect(xml).toContain('rot="16200000"');
      }
      if (await panel.isVisible()) await page.keyboard.press("Escape");
    }
  } finally { await deleteFixture(request,file); }
});
