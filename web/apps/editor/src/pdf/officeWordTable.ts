import type { Fragment } from "./officeLayout.js";
import { cellRotation, type RuledTable } from "./ruledTable.js";

// Preserve the PDF's borders in the page background. The editable table uses
// native grid spans and vertical continuations, without duplicating cell text.
export function wordTable(table: RuledTable, scale: number, render: (item: Fragment) => string, positioned = false) {
  const {xs,ys,cellLines} = table;
  const units = (pt: number) => Math.round(pt * scale * 20);
  const columns = xs.length - 1;
  const merged = new Map<number,{span:number; start:boolean; vertical:boolean}>();
  for (const {top,bottom,left,right} of table.merges) {
    for (let row = top; row <= bottom; row++) {
      merged.set(row*columns + left, {span:right-left+1,start:row===top,vertical:top!==bottom});
    }
  }
  const grid = xs.slice(1).map((x,c) => `<w:gridCol w:w="${units(x-xs[c]!)}"/>`).join("");
  const rows = ys.slice(1).map((y,r) => {
    let cells = "";
    for (let c = 0; c < columns;) {
      const id = r * columns + c;
      const merge = merged.get(id);
      const span = merge?.span ?? 1;
      const w = units(xs[c+span]! - xs[c]!);
      const across = span > 1 ? `<w:gridSpan w:val="${span}"/>` : "";
      const down = merge?.vertical ? `<w:vMerge w:val="${merge.start ? "restart" : "continue"}"/>` : "";
      const lines = cellLines.get(id);
      const turn = cellRotation(lines);
      const direction = turn ? `<w:textDirection w:val="${turn === 1 ? "tbRl" : "btLr"}"/>` : "";
      const text = lines?.map(line => {
        const height = Math.max(...line.map(p => p.size));
        const indent = line[0]!.turn ? 0 : Math.max(0, units(line[0]!.x-xs[c]!));
        const runs = line.map((item,i) => {
          const prev = line[i-1];
          const gap = prev && item.x-prev.x-prev.width > item.size * 0.14;
          return render(gap ? {...item,text:" "+item.text} : item);
        }).join("");
        return `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="${units(height*1.1)}" w:lineRule="exact"/><w:ind w:left="${indent}"/></w:pPr>${runs}</w:p>`;
      }).join("") ?? "<w:p/>";
      cells += `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${across}${down}${direction}<w:vAlign w:val="center"/></w:tcPr>${text}</w:tc>`;
      c += span;
    }
    return `<w:tr><w:trPr><w:trHeight w:val="${units(y-ys[r]!)}" w:hRule="atLeast"/></w:trPr>${cells}</w:tr>`;
  }).join("");
  const margins = ["top","left","bottom","right"].map(side => `<w:${side} w:w="0" w:type="dxa"/>`).join("");
  const position = positioned ? `<w:tblpPr w:horzAnchor="page" w:vertAnchor="page" w:tblpX="${units(xs[0]!)}" w:tblpY="${units(ys[0]!)}"/>` : "";
  return `<w:tbl><w:tblPr>${position}<w:tblW w:w="${units(xs.at(-1)!-xs[0]!)}" w:type="dxa"/><w:tblInd w:w="${positioned ? 0 : units(xs[0]!)}" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar>${margins}</w:tblCellMar></w:tblPr><w:tblGrid>${grid}</w:tblGrid>${rows}</w:tbl>`;
}
