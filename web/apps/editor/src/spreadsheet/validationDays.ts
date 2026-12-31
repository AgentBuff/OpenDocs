import type { DataValidationKind } from "@open-office/schema/artifact";
import { lastDay } from "./spreadsheetValidation.js";

type DateBounds = Extract<DataValidationKind,{type:"date"}>["value"];
type Interval = [number, number];
export type DateChoice = {type:"date"; min:number; max:number; allowed:Interval[]};

// Intersect whole calendar days, retaining both sides of an exclusion.
// Excel's fictitious 1900-02-29 is not selectable in the Gregorian picker.
export function dateChoices(rules: DateBounds[], offset: number):DateChoice {
  let allowed:Interval[] = [[offset || 1,lastDay]];
  for (const rule of rules) {
    const a=rule.min_serial+offset, b=rule.max_serial+offset;
    let min=1,max=lastDay,exclude=false;
    switch (rule.operator) {
      case "lessThan": max=Math.ceil(a)-1; break;
      case "lessThanOrEqual": max=Math.floor(a); break;
      case "greaterThan": min=Math.floor(a)+1; break;
      case "greaterThanOrEqual": min=Math.ceil(a); break;
      case "equal": case "notEqual":
        min=Math.ceil(a); max=Math.floor(a); exclude=rule.operator==="notEqual"; break;
      default: min=Math.ceil(a); max=Math.floor(b); exclude=rule.operator==="notBetween";
    }
    if (exclude && min>max) continue;
    const next:Interval[]=[];
    for (const [lo,hi] of allowed) {
      if (exclude) {
        if (lo<min) next.push([lo,Math.min(hi,min-1)]);
        if (hi>max) next.push([Math.max(lo,max+1),hi]);
      } else if (min<=max && hi>=min && lo<=max) next.push([Math.max(lo,min),Math.min(hi,max)]);
    }
    allowed=next;
  }
  // Serial bounds remain meaningful for numeric entry, including serial 60.
  const min=allowed[0]?.[0] ?? 1, max=allowed.at(-1)?.[1] ?? 0;
  const calendar:Interval[]=[];
  for (const [lo,hi] of allowed) {
    if (lo<60) calendar.push([lo,Math.min(hi,59)]);
    if (hi>60) calendar.push([Math.max(lo,61),hi]);
  }
  return {type:"date",min,max,allowed:calendar};
}

export function allowedDay(days:Interval[], n:number) {
  return days.some(([lo,hi])=>lo<=n && n<=hi);
}
export function seekDay(days:Interval[], n:number, direction:number) {
  let previous=days[0]?.[0] ?? 1;
  for (const [lo,hi] of days) {
    if (n<lo) return direction<0 || (direction===0 && n-previous<lo-n) ? previous : lo;
    if (n<=hi) return n;
    previous=hi;
  }
  return previous;
}
