import { artNS, emu, Package, relNS, xml, type Relationship } from "./officePackage.js";
import { numericValue, sheetGrid, type PdfPageOutput } from "./officeLayout.js";
const ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
function column(i: number): string {
  return (i < 26 ? "" : column(Math.floor(i / 26) - 1)) + String.fromCharCode(65 + (i % 26));
}
function pageImage(pkg: Package, page: PdfPageOutput, id: number, path: string) {
  if (!page.background) return "";
  const drawing = `xl/drawings/drawing${id}.xml`;
  pkg.png(`xl/media/page${id}.png`, page.background);
  pkg.rels(path, [["drawing", `../drawings/drawing${id}.xml`]]);
  pkg.rels(drawing, [["image", `../media/page${id}.png`]]);
  pkg.part(
    drawing,
    `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="${artNS}" xmlns:r="${relNS}">
 <xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
 <xdr:ext cx="${emu(page.width)}" cy="${emu(page.height)}"/>
 <xdr:pic><xdr:nvPicPr><xdr:cNvPr id="1" name="第 ${page.number} 页"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>
 <xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>`,
    "drawing",
  );
  return '<drawing r:id="rId1"/>';
}
export function writeExcel(pages: PdfPageOutput[]) {
  const pkg = new Package();
  const path = "xl/workbook.xml";
  const links: Relationship[] = [];
  const sheets = pages
    .map((page, i) => {
      const id = i + 1,
        target = `worksheets/sheet${id}.xml`;
      links.push(["worksheet", target]);
      const grid = page.table?.rows ?? sheetGrid(page.lines);
      const ranges = page.table?.merges.map(({top,left,bottom,right}) =>
        `<mergeCell ref="${column(left)}${top + 1}:${column(right)}${bottom + 1}"/>`);
      const merges = ranges?.length ? `<mergeCells count="${ranges.length}">${ranges.join("")}</mergeCells>` : "";
      const widths: number[] = [];
      const data = grid
        .map((row, r) => {
          const cells = row
            .map((text, c) => {
              if (text === undefined) return "";
              if (text.length > 32767) throw new Error("存在超过 Excel 长度限制的单元格，请改用 Word。");
              widths[c] = Math.max(widths[c] ?? 10, Math.min(90, 2 + text.replace(/[^\x00-\xff]/g, "xx").length));
              const ref = column(c) + (r + 1);
              const number = numericValue(text);
              const rotation = page.table?.rotations.get(r)?.get(c);
              const style = rotation ? ` s="${rotation === 1 ? 1 : 2}"` : "";
              return number === null
                ? `<c r="${ref}"${style} t="inlineStr"><is><t xml:space="preserve">${xml(text.replace(/_x([0-9a-f]{4})_/gi, "_x005f_x$1_"))}</t></is></c>`
                : `<c r="${ref}"${style} t="n"><v>${number}</v></c>`;
            })
            .join("");
          const vertical = page.table?.rotations.get(r);
          const height = vertical ? Math.min(409, Math.max(20, ...[...vertical.keys()].map(c => (row[c]?.length ?? 0) * 11))) : 0;
          return `<row r="${r + 1}"${height ? ` ht="${height}" customHeight="1"` : ""}>${cells}</row>`;
        })
        .join("");
      const cols = widths
        .map((w, c) => `<col min="${c + 1}" max="${c + 1}" width="${w}" customWidth="1"/>`)
        .join("");
      const image = pageImage(pkg, page, id, "xl/" + target);
      pkg.part(
        "xl/" + target,
        `<worksheet xmlns="${ns}" xmlns:r="${relNS}">${cols ? "<cols>" + cols + "</cols>" : ""}<sheetData>${data}</sheetData>${merges}${image}</worksheet>`,
        "spreadsheetml.worksheet",
      );
      return `<sheet name="第 ${page.number} 页" sheetId="${id}" r:id="rId${id}"/>`;
    })
    .join("");
  pkg.part(
    path,
    `<workbook xmlns="${ns}" xmlns:r="${relNS}"><sheets>${sheets}</sheets></workbook>`,
    "spreadsheetml.sheet.main",
  );
  if (pages.some(page => page.table?.rotations.size)) {
    const xf = 'numFmtId="0" fontId="0" fillId="0" borderId="0"';
    const rotated = [180,90].map(angle => `<xf ${xf} xfId="0" applyAlignment="1"><alignment textRotation="${angle}"/></xf>`).join("");
    pkg.part("xl/styles.xml", `<styleSheet xmlns="${ns}">
      <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
      <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
      <borders count="1"><border/></borders>
      <cellStyleXfs count="1"><xf ${xf}/></cellStyleXfs>
      <cellXfs count="3"><xf ${xf} xfId="0"/>${rotated}</cellXfs>
      <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
    </styleSheet>`, "spreadsheetml.styles");
    links.push(["styles", "styles.xml"]);
  }
  pkg.rels(path, links);
  return pkg.finish(path, "xlsx");
}
