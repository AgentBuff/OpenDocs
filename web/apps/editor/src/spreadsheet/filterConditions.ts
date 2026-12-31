import type { CellModel, FilterPredicate, GridRange } from "@open-office/schema/artifact";
import type { FilterCellStyleEntry } from "@open-office/artifact-engine";

export type Condition = Exclude<FilterPredicate["type"],"values"|"icon">;
export const conditionNames = {
  contains:"包含", notContains:"不包含", startsWith:"开头是", endsWith:"结尾是",
  equals:"等于", notEquals:"不等于", greaterThan:"大于", greaterThanOrEqual:"大于或等于",
  lessThan:"小于", lessThanOrEqual:"小于或等于", between:"介于",
  isBlank:"为空", isNotBlank:"不为空", fillColor:"填充颜色", fontColor:"字体颜色",
} satisfies Record<Condition,string>;
export const withoutValue=(type:Condition)=>type==="isBlank" || type==="isNotBlank";
export const byColor=(type:Condition)=>type==="fillColor" || type==="fontColor";

export function condition(type:Condition, raw:string, end=""): FilterPredicate | undefined {
  const text=raw.trim();
  if (type==="isBlank" || type==="isNotBlank") return {type};
  if (type==="fillColor" || type==="fontColor") return {type,value:text || null};
  if (!text) return;
  if (type==="contains" || type==="notContains" || type==="startsWith" || type==="endsWith") return {type,value:text};
  if (type==="equals" || type==="notEquals") {
    if (text.startsWith("'")) return {type,value:text.slice(1)};
    const value=text==="true" || text==="false" ? text==="true" :
      Number.isFinite(Number(text)) && !/^[-+]?0\d/.test(text) ? Number(text) : text;
    return {type,value};
  }
  const n=Number(text);
  if (!Number.isFinite(n)) return;
  if (type==="between") {
    const max=Number(end);
    return end.trim() && Number.isFinite(max) && n<=max ? {type,value:{min:n,max}} : undefined;
  }
  return {type,value:n};
}

export function conditionFields(predicate?:FilterPredicate) {
  if (!predicate || predicate.type==="values" || predicate.type==="icon") return {type:"values" as const,first:"",second:""};
  if (predicate.type==="between") return {type:predicate.type,first:String(predicate.value.min),second:String(predicate.value.max)};
  if ((predicate.type==="equals" || predicate.type==="notEquals") && predicate.value==null) {
    return {type:predicate.type==="equals"?"isBlank" as const:"isNotBlank" as const,first:"",second:""};
  }
  let first="value" in predicate ? String(predicate.value ?? "") : "";
  if ((predicate.type==="equals" || predicate.type==="notEquals") && typeof predicate.value==="string") {
    const parsed=condition(predicate.type,first);
    if (!parsed || !("value" in parsed) || parsed.value!==first) first="'"+first;
  }
  return {type:predicate.type,first,second:""};
}

export function filterStyles(cells:readonly CellModel[],range:GridRange, columns:Set<number>) {
  const styles:FilterCellStyleEntry[]=[];
  if (!columns.size) return styles;
  for (const {row,column,style} of cells) {
    if (!columns.has(column) || !style || row<=range.startRow || row>range.endRow) continue;
    const fill=style.fill?.background ?? null, font=style.font?.color ?? null;
    if (fill || font) styles.push([row,column,fill,font]);
  }
  return styles;
}
