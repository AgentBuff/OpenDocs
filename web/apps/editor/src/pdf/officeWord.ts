import { Package, xml, emu, relNS, artNS, type Relationship } from "./officePackage.js";
import { wordTable } from "./officeWordTable.js";
import type { PdfPageOutput, Fragment } from "./officeLayout.js";
const twips = (pt: number) => Math.round(pt * 20);
function pageArt(w: number, h: number, id: number) {
  const extent = `cx="${emu(w)}" cy="${emu(h)}"`;
  return `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="0" behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1">
 <wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>
 <wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>
 <wp:extent ${extent}/><wp:wrapNone/><wp:docPr id="${id}" name="页面背景 ${id}"/>
 <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
 <pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="page${id}.png"/><pic:cNvPicPr/></pic:nvPicPr>
 <pic:blipFill><a:blip r:embed="rId${id}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
 <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${extent}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>
 </pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
}

export function writeWord(pages: PdfPageOutput[]) {
  const pkg = new Package();
  const links: Relationship[] = [];
  const path = "word/document.xml";
  const body = pages
    .map(({ width, height, background, lines, table }, i) => {
      const scale = Math.min(1, 1584 / Math.max(width, height));
      const w = width * scale,
        h = height * scale;
      let drawing = "";
      if (background) {
        const target = `media/page${i + 1}.png`;
        pkg.png("word/" + target, background);
        links.push(["image", target]);
        drawing = pageArt(w, h, links.length);
      }
      const section = `<w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="${twips(w)}" w:h="${twips(h)}" w:orient="${w > h ? "landscape" : "portrait"}"/><w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>`;
      // Editable Word paragraphs with tab stops for PDF columns. Explicit spacing
      // restores baseline positions while allowing normal reflow when edited.
      let bottom = 0;
      const run = (item: Fragment, j = 0) => {
        const sz = Math.max(2, Math.round(item.size * 2 * scale));
        return `<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Microsoft YaHei"/>${item.bold ? "<w:b/>" : ""}${item.italic ? "<w:i/>" : ""}<w:color w:val="${item.color ?? "000000"}"/><w:sz w:val="${sz}"/></w:rPr>${j ? "<w:tab/>" : ""}<w:t xml:space="preserve">${xml(item.text)}</w:t></w:r>`;
      };
      const paragraphs = (items: Fragment[][], art: string) => items
        .map((row, k) => {
          const first = row[0]!;
          const size = Math.max(...row.map((a) => a.size)) * scale;
          const line = Math.max(1, size * 1.14);
          const before = Math.max(0, first.y * scale - size - bottom);
          bottom += before + line;
          const tabs = row
            .slice(1)
            .map((item) => `<w:tab w:val="left" w:pos="${twips(item.x * scale)}"/>`)
            .join("");
          const runs = row.map(run).join("");
          return `<w:p><w:pPr><w:widowControl w:val="0"/>${tabs ? "<w:tabs>" + tabs + "</w:tabs>" : ""}<w:spacing w:before="${twips(before)}" w:after="0" w:line="${twips(line)}" w:lineRule="exact"/><w:ind w:left="${twips(first.x * scale)}"/></w:pPr>${k === 0 ? art : ""}${runs}</w:p>`;
        })
        .join("");
      let text: string;
      if (table && table.bands.every(band => band.tables.every(({xs,ys}) =>
          xs.length <= 64 && xs[0]! >= 0 && xs.at(-1)! <= width && ys[0]! >= 0 && ys.at(-1)! <= height))) {
        text = "";
        for (const {above, tables} of table.bands) {
          text += paragraphs(above, text ? "" : drawing);
          const top = Math.min(...tables.map(t => t.ys[0]!)) * scale;
          const end = Math.max(...tables.map(t => t.ys.at(-1)!)) * scale;
          const positioned = tables.length > 1;
          const gap = Math.max(1, twips((positioned ? end : top) - bottom));
          text += `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="${gap}" w:lineRule="exact"/></w:pPr>${text ? "" : drawing}</w:p>`;
          for (const grid of tables) text += wordTable(grid, scale, run, positioned);
          bottom = end;
        }
        text += paragraphs(table.below, "");
        if (!table.below.length && i === pages.length - 1) text += "<w:p/>";
      } else text = paragraphs(lines, drawing);
      const last = i === pages.length - 1;
      const anchor = `<w:p><w:pPr><w:spacing w:line="20" w:lineRule="exact"/>${last ? "" : section}</w:pPr>${lines.length ? "" : drawing}</w:p>`;
      return text + (!last || !lines.length ? anchor : "") + (last ? section : "");
    })
    .join("");
  pkg.part(
    path,
    `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:r="${relNS}" xmlns:a="${artNS}" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:body>${body}</w:body></w:document>`,
    "wordprocessingml.document.main",
  );
  if (links.length) pkg.rels(path, links);
  return pkg.finish(path, "docx");
}
