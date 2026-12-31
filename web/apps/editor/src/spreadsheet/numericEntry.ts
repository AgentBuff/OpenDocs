import type { DateSystem } from "@open-office/schema/artifact";
import { decimalFormat, spreadsheetLiteral } from "@open-office/spreadsheet-ui";
import { dateSerial, parseTimeInput } from "./spreadsheetValidation.js";

type ParsedNumber = {value:number; numberFormat?:string};

function percentFraction(raw:string) {
  // Shift the decimal exponent before parsing to avoid another rounding step.
  const [mantissa,exponent]=raw.toLowerCase().split("e");
  const value=Number(mantissa+"e"+(Number(exponent ?? 0)-2));
  if (Number.isFinite(value) && (value!==0 || Number(raw)===0)) return value;
}

export function percentEditText(value:number,format?:string|null) {
  if (!format || !decimalFormat(format)?.percent || !Number.isFinite(value)) return;
  const [base,exponent]=String(value).toLowerCase().split("e");
  const shifted=Number(base+"e"+(Number(exponent ?? 0)+2));
  if (!Number.isFinite(shifted)) return;
  const text=String(shifted);
  if (numberEntry(text+"%",format,true)?.value===value) return text+"%";
  // Moving the point can add trailing zeros beyond the input digit limit.
  const scientific=shifted.toExponential()+"%";
  if (numberEntry(scientific,format,true)?.value===value) return scientific;
}

// Commas between fields remain CSV separators. Explicit currency, a decimal
// fraction or a numeric template disambiguates a single column of amounts.
export function groupedAmounts(text:string,format?:string|null) {
  if (!text.includes(",") || text.includes("\t")) return false;
  const numeric=!!format && !!decimalFormat(format);
  // Determine the shape before applying destination types. A text target
  // must keep the entire amount as text rather than overwrite the next cell.
  return text.trim().split(/\r?\n/).every(line=>{
    if (!line.includes(",")) return true;
    return (numeric || /[.¥￥$€£%％]/.test(line)) &&
      /^\(?[+-]?(?:[¥￥$€£]\s*)?[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?[%％]?\)?$/.test(line.trim());
  });
}

export function numberEntry(text:string,format:string|null|undefined,typing:boolean):ParsedNumber|undefined {
  const general=!format || format.toLowerCase()==="general";
  const target=format ? decimalFormat(format) : undefined;
  if (!general && !target) return;
  const bracket=text.startsWith("(") && text.endsWith(")");
  const raw=bracket ? text.slice(1,-1).trim() : text;
  const parts=/^([+-]?)(?:([¥￥$€£])\s*)?([+-]?)((?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?|\.\d+)([eE][+-]?\d+)?\s*([%％]?)$/.exec(raw);
  if (!parts) return;
  const [,prefix,symbol,sign,body,exponent="",mark]=parts;
  const currency=symbol==="￥" ? "¥" : symbol ?? "";
  const grouped=body.includes(",");
  if ((prefix && sign) || (bracket && (sign || prefix)) || (mark && currency)) return;
  if (!mark && !currency && !grouped && !(typing && target?.percent)) return;
  if (currency && (target?.percent || (target?.currency && target.currency!==currency))) return;
  const literal=(bracket ? "-" : prefix || sign)+body.replaceAll(",","")+exponent;
  const n=spreadsheetLiteral(literal);
  if (typeof n!=="number") return;
  const percent=mark || (typing && target?.percent && Math.abs(n)>=1);
  const value=percent ? percentFraction(literal) : n;
  if (value==null) return;
  if (!general) return {value};
  const places=Math.max(currency ? 2 : 0,body.split(".")[1]?.length ?? 0);
  if (places>15) return;
  const decimals=places ? "."+"0".repeat(places) : "";
  return {value,numberFormat:currency+(currency || grouped ? "#,##0":"0")+decimals+(mark ? "%":"")};
}

export function temporalEntry(text:string,system?:DateSystem):ParsedNumber|undefined {
  // Require a four-digit year. Do not infer a local month/day order from IDs.
  if (/^\d{4}[-/年]/.test(text)) {
    const day=dateSerial(text,system);
    if (day!=null) return {value:day,numberFormat:text.includes("/")?"yyyy/mm/dd":"yyyy-mm-dd"};
    if (!text.includes(":")) return;
    const numberFormat="yyyy-mm-dd hh:mm:ss";
    const value=parseTimeInput(text,numberFormat,system);
    if (value!=null) return {value,numberFormat};
  }
  const clock=/^(\d{1,8}):\d\d(:\d\d)?\s*(?:am|pm)?$/i.exec(text);
  if (!clock) return;
  const numberFormat=Number(clock[1])>=24 ? "[h]:mm:ss" : clock[2] ? "hh:mm:ss" : "hh:mm";
  const value=parseTimeInput(text,numberFormat,system);
  if (value!=null) return {value,numberFormat};
}

type TimeKey = Pick<KeyboardEvent,"code"|"key"|"altKey"|"ctrlKey"|"shiftKey"|"metaKey">;
export function timestampKey(event:TimeKey,now?:Date) {
  if (event.altKey || !(event.ctrlKey || event.metaKey) ||
    !(event.code==="Semicolon" || [";",":","；","："].includes(event.key))) return;
  const local=now ?? new Date();
  const pad=(n:number)=>String(n).padStart(2,"0");
  // Excel on macOS uses Command+; for time and Control+; for date.
  return event.metaKey || event.shiftKey
    ? [local.getHours(),local.getMinutes(),local.getSeconds()].map(pad).join(":")
    : [local.getFullYear(),pad(local.getMonth()+1),pad(local.getDate())].join("-");
}
