import { parseCellStyle, type CellStyle, type GridRange, type SheetColumnLayout } from "@open-office/schema/artifact";
import { sheetPrefix } from "./formulaReferences.js";
import { columnToLetters, parseSpreadsheetClipboard, type SpreadsheetClipboardCellProjection as Entry,
  type SpreadsheetClipboardProjection as Projection, type SpreadsheetPasteMode } from "@open-office/spreadsheet-ui";
import { layoutChanges } from "./columnLayout.js";

export type PasteChoice = SpreadsheetPasteMode | "formulas" | "valuesFormats" | "keepWidths" | "widths" | "links";
export type Widths = (number | null | undefined)[];
export const pasteValues = (choice: PasteChoice) => choice === "values" || choice === "valuesFormats";

export function pastedWidths(plans: {source:Projection;area:GridRange}[], sources: Projection[],
  widths: Widths[], layout?: readonly SheetColumnLayout[]) {
  const bySource = new Map(sources.map((source,i) => [source,widths[i]]));
  const changed = new Map<number,number|null>();
  for (const {source,area} of plans) {
    const sizes = bySource.get(source);
    for (let offset=0;offset<=area.endColumn-area.startColumn;offset++) {
      const column = area.startColumn + offset, width = sizes?.[offset % source.columnCount];
      if (width === undefined) throw Error("剪贴板缺少完整列宽，请复制含列宽的表格。未修改任何内容。");
      if (changed.has(column) && changed.get(column) !== width) throw Error("多个复制区域的列宽冲突，请分别粘贴。");
      changed.set(column,width);
    }
  }
  return layoutChanges(layout,Array.from(changed.keys(),start=>({start,end:start})),column=>({width:changed.get(column)!}));
}

// Expand only after the planner has bounded all rectangles. Destination-specific
// types, validation, protection and server ACLs must see every repeated offset.
export function repeatClipboard(source:Projection,area:GridRange) {
  const rowCount=area.endRow-area.startRow+1, columnCount=area.endColumn-area.startColumn+1;
  if (rowCount===source.rowCount && columnCount===source.columnCount) return {expanded:source};
  if (rowCount*columnCount>100_000 || rowCount%source.rowCount || columnCount%source.columnCount)
    throw Error("选区不能完整重复粘贴。");
  const copies=(rowCount/source.rowCount)*(columnCount/source.columnCount);
  if (JSON.stringify(source.cells).length*copies > 32*1024*1024)
    throw Error("重复粘贴内容过大，请分批粘贴。");
  const cells:Entry[]=[];
  for (let top=0;top<rowCount;top+=source.rowCount) {
    for (const cell of source.cells) for (let left=0;left<columnCount;left+=source.columnCount)
      cells.push({...cell,rowOffset:top+cell.rowOffset,columnOffset:left+cell.columnOffset});
  }
  cells.sort((a,b)=>a.rowOffset-b.rowOffset || a.columnOffset-b.columnOffset);
  const sourceOrigin = source.sourceOrigin ?? {row:area.startRow,column:area.startColumn};
  return {expanded:{rowCount,columnCount,cells,sourceOrigin},sourcePeriod:{rows:source.rowCount,columns:source.columnCount}};
}

// Only callers holding the current in-app source may create live links.
// Absolute addresses keep repeated copies tied to the same source cells.
export function linkClipboard(source:Projection, sheetName:string|undefined,
  transpose:boolean, skipBlanks:boolean):Projection {
  const origin=source.sourceOrigin;
  if (!origin || source.rowCount*source.columnCount>100_000) throw Error("请在当前工作簿内重新复制一个连续区域。");
  const prefix=sheetName===undefined?"":sheetPrefix(sheetName);
  const cells:Entry[]=[];
  const occupied=new Set(source.cells.filter(c=>c.formula || c.value!=null)
    .map(c=>c.rowOffset*source.columnCount+c.columnOffset));
  for (let r=0;r<source.rowCount;r++) for (let c=0;c<source.columnCount;c++) {
    if (skipBlanks && !occupied.has(r*source.columnCount+c)) continue;
    const row=origin.row+(transpose?c:r);
    const column=origin.column+(transpose?r:c);
    const formula="="+prefix+"$"+columnToLetters(column)+"$"+(row+1);
    cells.push({rowOffset:r,columnOffset:c,formula,attrs:{}});
  }
  return {rowCount:source.rowCount,columnCount:source.columnCount,cells};
}

// The protected-row preflight must use exactly the address the engine will
// translate from, including for rectangular transposes and repeated copies.
export function pasteTranslation(source:Projection,area:GridRange,row:number,column:number,transposed:boolean) {
  const r=(row-area.startRow)%source.rowCount, c=(column-area.startColumn)%source.columnCount;
  const start=source.sourceOrigin??{row:area.startRow,column:area.startColumn};
  return {rows:row-start.row-(transposed?c:r),columns:column-start.column-(transposed?r:c)};
}

// Format-preserving paste still translates formulas through the canonical paste command.
// Include styled destination blanks, which are absent from the sparse copied cells.
export function formulaContents(source: Projection, area: GridRange, find: (r:number,c:number)=>{style?:CellStyle|null}|null): Projection {
  const cells: Entry[] = [];
  let i = 0;
  for (let r=0;r<source.rowCount;r++) for (let c=0;c<source.columnCount;c++) {
    const item=source.cells[i], style=find(r+area.startRow,c+area.startColumn)?.style;
    const base={rowOffset:r,columnOffset:c,attrs:{},style};
    if (item?.rowOffset===r && item.columnOffset===c) {
      cells.push({...base,value:item.value,formula:item.formula});
      i++;
    } else if (style) cells.push(base);
  }
  return {...source,cells};
}

const maxHTML = 8 * 1024 * 1024;
const escapeHTML = (s:string) => s.replaceAll("&","&amp;").replaceAll("<","&lt;").replaceAll(">","&gt;").replaceAll('"',"&quot;");
const hex = (s?:string|null) => s && /^#[a-f\d]{6}$/i.test(s) ? s : null;
const family = (s?:string|null) => s && /^[\p{L}\p{N} _-]{1,80}$/u.test(s) ? s : null;
const sides = ["top","bottom","left","right"] as const;

function cssFor(style:CellStyle) {
  const {font,fill,alignment,borders}=style;
  const css:string[]=[];
  if (style.numberFormat && /^[@0#.,%ymdhs\-/: ]{1,80}$/i.test(style.numberFormat))
    css.push('mso-number-format:"'+style.numberFormat+'"');
  if (font?.bold) css.push("font-weight:bold");
  if (font?.italic) css.push("font-style:italic");
  if (font?.size) css.push("font-size:"+font.size+"pt");
  if (family(font?.family)) css.push("font-family:"+font!.family);
  if (hex(font?.color)) css.push("color:"+font!.color);
  if (font?.underline || font?.strikethrough) css.push("text-decoration:"+(font.underline?"underline ":"")+(font.strikethrough?"line-through":""));
  const background = hex(fill?.background) ?? hex(fill?.foreground);
  if (background) css.push("background-color:"+background);
  if (alignment?.horizontal && ["left","right","center","justify"].includes(alignment.horizontal)) css.push("text-align:"+alignment.horizontal);
  if (alignment?.vertical && ["top","bottom","middle","center"].includes(alignment.vertical))
    css.push("vertical-align:"+(alignment.vertical==="center"?"middle":alignment.vertical));
  if (alignment?.wrap) css.push("white-space:pre-wrap");
  for (const side of sides) {
    const edge = borders?.[side];
    if (!edge?.style) continue;
    const weight = edge.style==="medium"?2:edge.style==="thick"||edge.style==="double"?3:1;
    const line = ["double","dashed","dotted"].includes(edge.style)?edge.style:"solid";
    css.push("border-"+side+":"+weight+"px "+line+" "+(hex(edge.color)??"#000000"));
  }
  return css.join(";");
}

// Never export internal attrs, document/actor IDs, review anchors or authorization state.
function tableHTML(source:Projection, values:Projection, widths:Widths, stamp:string) {
  const origin=source.sourceOrigin;
  if (!origin) return;
  let html='<table data-ab-copy="'+stamp+'" data-ab-origin="'+origin.row+','+origin.column+'"><colgroup>';
  for(const w of widths) html+='<col width="'+(w??100)+'"'+(w==null?' data-ab-default="1"':'')+'>';
  html+='</colgroup><tbody>';
  let i=0;
  for(let r=0;r<source.rowCount;r++) {
    html+="<tr>";
    for(let c=0;c<source.columnCount;c++) {
      const item=source.cells[i];
      if (item?.rowOffset !== r || item.columnOffset !== c) { html+="<td></td>"; continue; }
      const value=values.cells[i++].value;
      const style=item.style;
      const attrs=style?' style="'+escapeHTML(cssFor(style))+'" data-ab-style="'+escapeHTML(JSON.stringify(style))+'"':'';
      html+='<td'+attrs+(item.formula?' data-ab-formula="1"':'')+(typeof value==="string"?' data-ab-string="1"':'')+'>'
        +escapeHTML(String(value??"")).replace(/\r\n?|\n/g,"<br>")+"</td>";
      if (html.length>maxHTML) return;
    }
    html+="</tr>";
  }
  return html+"</tbody></table>";
}

export async function writeSheetClipboard(text:string, sources:Projection[], values:Projection[], widths:Widths[]) {
  const clipboard=navigator.clipboard;
  if (clipboard?.write && typeof ClipboardItem!=="undefined" && sources.length===1 && text.length<=maxHTML) {
    const stamp=crypto.randomUUID();
    const html=tableHTML(sources[0],values[0],widths[0],stamp);
    if (html && html.length<=maxHTML) {
      try {
        await clipboard.write([new ClipboardItem({"text/plain":new Blob([text],{type:"text/plain"}),
          "text/html":new Blob([html],{type:"text/html"})})]);
        return stamp;
      } catch (error) {
        if (!(error instanceof DOMException && error.name==="NotSupportedError")) throw error;
      }
    }
  }
  await clipboard.writeText(text);
  return undefined;
}

export async function readSheetClipboard() {
  const clipboard=navigator.clipboard;
  if (clipboard?.read) {
    try {
      const items=await clipboard.read();
      const item=items.find(i=>i.types.includes("text/html")||i.types.includes("text/plain"));
      if (!item) return {text:"",html:""};
      const text=item.types.includes("text/plain")?await (await item.getType("text/plain")).text():"";
      const data=item.types.includes("text/html")?await item.getType("text/html"):undefined;
      return {text,html:data && data.size<=maxHTML?await data.text():""};
    } catch {
      // Some browsers expose read() but only allow the text channel.
    }
  }
  return {text:await clipboard.readText(),html:undefined};
}

function color(value:string|null) {
  if (!value) return null;
  if (hex(value)) return value.toLowerCase();
  const rgb=/^rgb\((\d+),\s*(\d+),\s*(\d+)\)$/.exec(value);
  if (rgb) return "#"+rgb.slice(1).map(n=>Number(n).toString(16).padStart(2,"0")).join("");
  return ({black:"#000000",white:"#ffffff",red:"#ff0000",blue:"#0000ff",green:"#008000",yellow:"#ffff00"} as Record<string,string>)[value]??null;
}

function widthOf(el:HTMLElement) {
  const raw=el.style.width || el.getAttribute("width") || "";
  if (!/^\d+(?:\.\d+)?(?:pt|px)?$/i.test(raw)) return;
  const size=Math.round(parseFloat(raw)*(raw.endsWith("pt")?4/3:1));
  return size>0 && size<=1785 ? size : undefined;
}

function importStyle(td:HTMLTableCellElement, css:CSSStyleDeclaration, declarations:string):CellStyle|null {
  const fontTag=td.querySelector("font");
  const bold=td.tagName==="TH" || !!td.querySelector("b,strong") || css.fontWeight==="bold" || Number(css.fontWeight)>=600;
  const italic=!!td.querySelector("i,em") || css.fontStyle==="italic";
  const underline=!!td.querySelector("u") || css.textDecorationLine.includes("underline");
  const strikethrough=!!td.querySelector("s,strike") || css.textDecorationLine.includes("line-through");
  const name=family(css.fontFamily.split(",")[0].replace(/["']/g,"")||fontTag?.face);
  const fg=color(css.color||fontTag?.color||"");
  const size=/^[.\d]+(?:px|pt)$/.test(css.fontSize)?Math.round(parseFloat(css.fontSize)*(css.fontSize.endsWith("px")?.75:1)*10)/10:null;
  const background=color(css.backgroundColor||td.bgColor);
  const horizontal=[css.textAlign,td.align].find(x=>["left","center","right","justify"].includes(x))??null;
  const vertical=[css.verticalAlign,td.vAlign].find(x=>["top","middle","bottom"].includes(x))??null;
  const wrap=["pre-wrap","normal"].includes(css.whiteSpace)||td.dataset.abBreak==="1";
  const borders:NonNullable<CellStyle["borders"]>={left:null,right:null,top:null,bottom:null};
  for (const side of sides) {
    const line=css.getPropertyValue("border-"+side+"-style");
    if (!line || line==="none" || line==="hidden") continue;
    const width=parseFloat(css.getPropertyValue("border-"+side+"-width"));
    const style=["dashed","dotted","double"].includes(line)?line:width>=3?"thick":width>=2?"medium":"thin";
    borders[side]={style,color:color(css.getPropertyValue("border-"+side+"-color"))};
  }
  const fmt=/mso-number-format\s*:\s*["']?([^;"']+)/i.exec(declarations)?.[1].trim().replace(/\\/g,"");
  const numberFormat=fmt && /^[@0#.,%ymdhs\-/: ]{1,80}$/i.test(fmt)?fmt:null;
  const font=bold||italic||underline||strikethrough||name||fg||size?
    {family:name,color:fg,size:size&&size>0&&size<=409?size:null,bold,italic,underline,strikethrough}:null;
  if (!font && !background && !horizontal && !vertical && !wrap && !Object.values(borders).some(Boolean) && !numberFormat) return null;
  return {font,numberFormat,fill:background?{background,foreground:null}:null,
    alignment:horizontal||vertical||wrap?{horizontal,vertical,wrap}:null,borders:Object.values(borders).some(Boolean)?borders:null};
}

export interface ClipboardTable {
  source:Projection;
  widths:Widths;
  strings:Set<number>;
}

// Parse in inert template contents. No nodes, style sheets or event handlers are
// adopted into the editor. Formulas require the text channel, never an HTML attribute.
export function clipboardTable(html:string, text:string, choice:PasteChoice): ClipboardTable | undefined {
  if (!html || html.length>maxHTML || !/<table[\s>]/i.test(html)) return;
  const doc=document.implementation.createHTMLDocument("");
  const template=doc.createElement("template");
  template.innerHTML=html;
  const fragment=template.content;
  const table=fragment.querySelector("table");
  if (!table || !table.rows.length || fragment.querySelectorAll("table").length!==1) return;
  const limit=()=>{throw Error("剪贴板表格过大或跨行列范围无效，未修改任何内容。");};
  if (table.rows.length>100000) return limit();
  const classes=new Map<string,string>();
  for (const style of fragment.querySelectorAll("style")) {
    for (const match of (style.textContent??"").matchAll(/\.([\w-]+)\s*\{([^{}]{0,4096})\}/g)) classes.set(match[1],match[2]);
  }
  for (const node of table.querySelectorAll("style,script,template,iframe,object,svg,[hidden]")) node.remove();
  for (const br of table.querySelectorAll("br")) {
    br.closest("td,th")?.setAttribute("data-ab-break","1");
    br.replaceWith("\n");
  }
  const origin=/^(\d{1,7}),(\d{1,5})$/.exec(table.dataset.abOrigin??"");
  const own=!!origin && !!table.dataset.abCopy;
  const rowCount=table.rows.length;
  if (!rowCount) return;
  const widths:Widths=[];
  for (const col of table.querySelectorAll<HTMLTableColElement>("colgroup,col")) {
    if (col.tagName==="COLGROUP" && col.querySelector("col")) continue;
    if (widths.length+col.span>16384) return limit();
    const width=own && col.dataset.abDefault==="1"?null:widthOf(col) ?? (col.parentElement?.tagName==="COLGROUP"?widthOf(col.parentElement):undefined);
    for (let j=0;j<col.span;j++) widths.push(width);
  }
  const css=doc.createElement("span").style;
  const strings=new Set<number>();
  const cells:Entry[]=[];
  const spans:number[]=[];
  const raw=text.includes("=")?parseSpreadsheetClipboard(text,{tabDelimited:true,asText:true}):null;
  const plain=new Map(raw?.cells.map(c=>[c.rowOffset*16384+c.columnOffset,c.value]));
  let columnCount=0;
  for (const [r,tr] of Array.from(table.rows).entries()) {
    let c=0;
    for (const td of tr.cells) {
      while (spans[c]>r) c++;
      const end=c+td.colSpan, bottom=td.rowSpan===0?rowCount:r+td.rowSpan;
      if (end>16384 || end*rowCount>100000 || bottom>rowCount) return limit();
      for (let j=c;j<end;j++) {
        if (spans[j]>r) return limit();
        spans[j]=bottom;
      }
      if (td.colSpan===1 && widths[c]===undefined) widths[c]=widthOf(td);
      const declarations=[...Array.from(td.classList,cl=>classes.get(cl)),td.getAttribute("style")].join(";");
      css.cssText=declarations;
      const key=r*16384+c;
      let value=td.textContent??"";
      if (!own) value=value.trim().replaceAll("\u00a0"," ");
      let style:CellStyle|null=null;
      if (own && td.dataset.abStyle) {
        style=parseCellStyle(JSON.parse(td.dataset.abStyle),"剪贴板格式");
      } else if (!own) style=importStyle(td,css,declarations);
      const formula=own && td.dataset.abFormula==="1" && !pasteValues(choice) && choice!=="formats" && choice!=="widths";
      const input=plain.get(key);
      if (formula) {
        if (typeof input!=="string" || !input.startsWith("=")) throw Error("缺少公式原文，请重新复制或仅粘贴数值。");
        value=input;
      } else if (own ? td.dataset.abString==="1" : value.startsWith("=") && value!==input) strings.add(key);
      if (value || style || strings.has(key)) cells.push({rowOffset:r,columnOffset:c,value,attrs:{},style});
      c=end;
    }
    columnCount=Math.max(columnCount,c);
  }
  if (!columnCount) return;
  const sourceOrigin=own && +origin[1]+rowCount<=1048576 && +origin[2]+columnCount<=16384
    ? {row:+origin[1],column:+origin[2]} : undefined;
  return {source:{rowCount,columnCount,sourceOrigin,cells},widths,strings};
}
