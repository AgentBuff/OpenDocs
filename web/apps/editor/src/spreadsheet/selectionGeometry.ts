import type { GridRange } from "@open-office/schema/artifact";
import { spreadsheetReadingOrder } from "@open-office/spreadsheet-ui";

export const maxLocatedAreas=512;
export const overlaps=(a:GridRange,b:GridRange)=>a.startRow<=b.endRow && b.startRow<=a.endRow &&
  a.startColumn<=b.endColumn && b.startColumn<=a.endColumn;
export const covers=(a:GridRange,b:GridRange)=>a.startRow<=b.startRow && b.endRow<=a.endRow &&
  a.startColumn<=b.startColumn && b.endColumn<=a.endColumn;
export const point=(row:number,column:number):GridRange=>({startRow:row,endRow:row,startColumn:column,endColumn:column});
export const areaSize=(a:GridRange)=>(a.endRow-a.startRow+1)*(a.endColumn-a.startColumn+1);

type Level=0|1|2;
type Event={row:number;level:Level;rect:GridRange;add:boolean};

// Sweep row boundaries. All cells in a band have identical coverage. The
// three counters track the scope, qualifying cells and holes respectively.
// Whole rows, columns and sparse selections never need a dense cell matrix.
export function selectBands(scope:readonly GridRange[],hits:readonly GridRange[]|undefined,holes:readonly GridRange[],
  merges:readonly GridRange[]=[], address=false) {
  const events:Event[]=[];
  function push(rect:GridRange,level:Level) {
    events.push({row:rect.startRow,level,rect,add:true},{row:rect.endRow+1,level,rect,add:false});
  }
  for (const a of scope) push(a,0);
  for (const a of hits ?? []) push(a,1);
  for (const a of holes) push(a,2);
  // A merge is atomic. Resolve it from the anchor, never from an empty
  // covered child. Do not let the normal grid selection expand across a hole.
  const whole:GridRange[]=[];
  for (const m of merges) {
    if (!scope.some(a=>overlaps(a,m))) continue;
    push(m,2);
    const anchor=point(m.startRow,m.startColumn);
    if (!address && !scope.some(a=>covers(a,m))) continue;
    if (hits && !hits.some(a=>covers(a,anchor))) continue;
    if (holes.some(a=>overlaps(a,m))) continue;
    whole.push(m);
  }
  if (whole.length>maxLocatedAreas) throw fragmentation();
  events.sort((a,b)=>a.row-b.row);
  const columns=new Map<number,number[]>();
  let previous=new Map<number,GridRange>();
  const result:GridRange[]=[];
  for (let i=0;i<events.length;) {
    const row=events[i].row;
    do {
      const {level,rect,add}=events[i++];
      for (const col of [rect.startColumn,rect.endColumn+1]) {
        const delta=columns.get(col) ?? [0,0,0];
        delta[level]+=(col===rect.startColumn ? 1:-1)*(add ? 1:-1);
        if (!delta[0] && !delta[1] && !delta[2]) columns.delete(col);
        else columns.set(col,delta);
      }
    } while (i<events.length && events[i].row===row);
    if (i===events.length) break;
    const next=new Map<number,GridRange>();
    let inScope=0,matched=hits ? 0:1,excluded=0,start=-1;
    for (const col of [...columns.keys()].sort((a,b)=>a-b)) {
      const delta=columns.get(col)!;
      inScope+=delta[0]; matched+=delta[1]; excluded+=delta[2];
      if (inScope && matched && !excluded) {
        if (start<0) start=col;
      } else if (start>=0) {
        let area=previous.get(start);
        if (!area || area.endColumn!==col-1) {
          area={startRow:row,endRow:row,startColumn:start,endColumn:col-1};
          result.push(area);
          if (result.length+whole.length>maxLocatedAreas) throw fragmentation();
        }
        area.endRow=events[i].row-1;
        next.set(start,area);
        start=-1;
      }
    }
    previous=next;
  }
  return spreadsheetReadingOrder([...result,...whole]);
}

function fragmentation() {
  return new Error("匹配结果超过 "+maxLocatedAreas+" 个分散区域，请缩小范围。未改变选区。");
}
