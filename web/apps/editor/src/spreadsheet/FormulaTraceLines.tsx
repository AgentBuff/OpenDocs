import { useId } from "react";
import type { GridRange } from "@open-office/schema/artifact";
import { atPoint, type TraceArrow } from "./formulaTrace.js";

type Props={
  arrows:readonly TraceArrow[]; sheetId:string; top:number; left:number; width:number; height:number;
  x:(column:number)=>number; y:(row:number)=>number;
  rows:number; columns:number; fixedRows:number; fixedCols:number; scroll:{left:number;top:number};
  merges:Map<string,GridRange>|ReadonlyMap<string,GridRange>;
  hasError:(key:string)=>boolean;
};

// Split a reference at the pinned pane boundary before clipping it. A cell
// scrolled underneath a frozen header must not appear on top of that header.
export function traceExtent(start:number,end:number,fixed:number,offset:number,limit:number,
  size:number,position:(index:number)=>number) {
  if (start>=size) return;
  const stop=Math.min(size,end+1);
  const boundary=position(fixed);
  const a=start<fixed ? position(start) : Math.max(boundary,position(start)-offset);
  const b=Math.min(limit,stop<=fixed ? position(stop) :
    Math.max(start<fixed ? boundary:0,position(stop)-offset));
  if (b>a+1) return {start:a,length:b-a};
}

export function FormulaTraceLines(p:Props) {
  const id=useId().replace(/:/g,"");
  const {sheetId,width,height,top,left}=p;
  function box(area:GridRange) {
    const r=area.startColumn===area.endColumn && area.startRow===area.endRow
      ? p.merges.get(area.startRow+":"+area.startColumn) ?? area : area;
    const x=traceExtent(r.startColumn,r.endColumn,p.fixedCols,p.scroll.left,width,p.columns,p.x);
    const y=traceExtent(r.startRow,r.endRow,p.fixedRows,p.scroll.top,height,p.rows,p.y);
    if (!x || !y) return;
    return {x:x.start+Math.min(15,x.length/2),y:y.start+Math.min(22,y.length*0.78),
      rect:{x:x.start+1,y:y.start+1,width:Math.max(0,x.length-2),height:Math.max(0,y.length-2)}};
  }
  const colors={normal:"#2871e4",external:"var(--oo-color-text)",error:"#dd394c"};
  return <svg className="ss-trace-lines" width={width} height={height} style={{top,left}} aria-hidden="true">
    <defs>{Object.entries(colors).map(([kind,color])=>
      <marker key={kind} id={id+kind} orient="auto" refX="7" refY="4" markerWidth="8" markerHeight="8" markerUnits="userSpaceOnUse">
        <path fill={color} d="M0 0 8 4 0 8 2 4Z"/>
      </marker>)}</defs>
    {p.arrows.map(({formula,sheetId:sourceSheet,source,level},i)=>{
      const from=sourceSheet===sheetId ? box(source):undefined;
      const dest=formula.sheetId===sheetId ? box(atPoint(formula)):undefined;
      const local=from ?? dest;
      if (!local) return null;
      const external=sourceSheet!==formula.sheetId;
      const error=dest && p.hasError(formula.row+":"+formula.column);
      const kind=external ? "external" : error ? "error":"normal";
      const color=colors[kind];
      const tab={x:local.x+(local.x>66 ? -41:41), y:local.y+(local.y>46 ? -29:29)};
      const a=from ?? tab, b=dest ?? tab;
      const loop=a.x===b.x && a.y===b.y;
      const path=loop ? "M"+a.x+" "+a.y+"c35 -24 35 24 0 0" : "M"+a.x+" "+a.y+"L"+b.x+" "+b.y;
      return <g key={i} data-trace-level={level} data-cross-sheet={external || undefined}
        stroke={color} fill="none" opacity={level===1 ? 1:0.8}>
        {from && <rect {...from.rect} strokeWidth="1.4" strokeDasharray="4 2" rx="1"/>}
        {dest && <rect {...dest.rect} strokeWidth="1.25" rx="1"/>}
        {(external || (from && dest)) && <>
          {/* A separate hit stroke accommodates integer mouse coordinates,
              diagonal segments and fractional renderer zoom. */}
          <path data-trace-index={i} d={path} stroke="transparent" strokeWidth="7"/>
          <path data-trace-line={kind} d={path} strokeDasharray={external ? "4 3":undefined}
            strokeWidth="1.6" markerEnd={"url(#"+id+kind+")"}/>
          {from && <circle cx={from.x} cy={from.y} r="2.6" fill={color}/>}
          {external && <g transform={"translate("+tab.x+","+tab.y+")"}>
            <rect x="-7" y="-6" width="14" height="12" rx="1" fill="var(--oo-color-surface)"/>
            <path d="M-7 -2h14 M-7 2h14 M-2 -2v8 M3 -2v8"/>
          </g>}
        </>}
      </g>;
    })}
  </svg>;
}
