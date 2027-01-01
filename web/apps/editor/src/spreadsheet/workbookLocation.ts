import type { SpreadsheetModel } from "@open-office/schema/artifact";
import { rangeRef } from "@open-office/spreadsheet-ui";
import { matchingName, visibleNames } from "./namedRanges.js";

// Keep the worksheet qualifier outside the A1 parser. A quoted name can
// contain list separators, exclamation marks and escaped apostrophes.
const part = /(?:'((?:[^']|'')+)'\s*!|([^'!,，、;]+)!)?([^'!,，、;]+)([,，、;]|$)/y;

export function workbookLocation(book:SpreadsheetModel, active:string, text:string, allowNames:boolean) {
  let target:string | undefined;
  let offset=0;
  const refs:string[]=[];
  do {
    while (offset<text.length && /\s/.test(text[offset])) offset++;
    part.lastIndex=offset;
    const match=part.exec(text);
    if (!match || !match[3].trim()) throw Error("请输入地址，例如 '销售 明细'!B2:D8。");
    const qualifier=match[1]?.replaceAll("''","'") ?? match[2]?.trim();
    const scope:string | undefined=qualifier===undefined ? target ?? active :
      book.sheets.find(s=>s.name.toLowerCase()===qualifier.toLowerCase() && s.metadata.visibility==="visible")?.id;
    if (!scope) throw Error("找不到可见的目标工作表。");
    const ref=match[3].trim();
    const named=allowNames && !ref.includes(':') && !/^\$?[A-Z]{1,3}\$?\d+$/i.test(ref)
      ? matchingName(visibleNames(book.metadata.namedRanges,scope),ref) : undefined;
    const id:string=named?.sheetId ?? scope;
    if (target && target!==id) throw Error("多个区域必须位于同一张工作表。");
    target=id;
    refs.push(named ? rangeRef(named.range) : ref);
    if (refs.length>32) throw Error("一次最多定位 32 个区域。");
    offset=part.lastIndex;
    if (!match[4]) break;
  } while (true);
  const sheet=book.sheets.find(s=>s.id===target && s.metadata.visibility==="visible");
  if (!sheet) throw Error("找不到可见的目标工作表。");
  return {sheet,address:refs.join(",")};
}
