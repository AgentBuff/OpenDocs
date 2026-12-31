import type { CellStyle, CellBorderEdge } from "@open-office/schema/artifact";
import type { CellStyleField } from "@open-office/spreadsheet-ui";

export const formatLabels = {
  fill:"填充颜色", color:"文字颜色", font:"字体", number:"数字格式",
  alignment:"对齐方式", borders:"边框", all:"全部格式",
};
export type FormatPart = keyof typeof formatLabels;
export type FormatSample = { address:string; style:CellStyle };
export const formatFields:Record<FormatPart,CellStyleField[]|undefined> = {
  fill:["fillBackground"], color:["fontColor"], number:["numberFormat"],
  font:["fontFamily","fontSize","fontBold","fontItalic","fontUnderline","fontStrikethrough","fontColor"],
  alignment:["horizontalAlignment","verticalAlignment","wrap"], borders:["borders"], all:undefined,
};

const edge = (e?:CellBorderEdge|null) => [e?.style,e?.color?.toLowerCase()];
// Style objects can have different property order and explicit false defaults.
export function formatKey(style:CellStyle|null|undefined,part:FormatPart):string {
  const fill=style?.fill?.background?.toLowerCase() ?? "";
  const f=style?.font, color=f?.color?.toLowerCase() ?? "";
  const number=style?.numberFormat ?? "";
  if (part==="fill") return fill;
  if (part==="color") return color;
  if (part==="number") return number;
  const font=[f?.family,f?.size,!!f?.bold,!!f?.italic,!!f?.underline,!!f?.strikethrough,color];
  if (part==="font") return JSON.stringify(font);
  const a=style?.alignment, alignment=[a?.horizontal,a?.vertical,!!a?.wrap];
  if (part==="alignment") return JSON.stringify(alignment);
  const b=style?.borders, borders=[edge(b?.left),edge(b?.right),edge(b?.top),edge(b?.bottom)];
  if (part==="borders") return JSON.stringify(borders);
  return JSON.stringify([fill,style?.fill?.foreground?.toLowerCase(),font,number,alignment,borders]);
}
