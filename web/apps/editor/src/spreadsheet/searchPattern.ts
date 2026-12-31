type Span = { start: number; end: number };
const escape = (char:string) => char.replace(/[.*+?^$(){}|[\]\\]/g,"\\$&");
const endOfCell = "(?![\\s\\S])";

// Keep compiled expressions small even when an entire long cell is pasted
// into Find. Only the first chunk scans; following chunks must be adjacent.
function fixedRun(tokens:string[], flags:string, fromStart=false, toEnd=false) {
  const chunks:RegExp[]=[];
  for (let i=0;i<tokens.length;i+=128) {
    const body=tokens.slice(i,i+128).join("");
    const source=(fromStart && !i ? "^" : "")+body+(toEnd && i+128>=tokens.length ? endOfCell : "");
    chunks.push(new RegExp(source,flags+(i ? "y":"g")));
  }
  return (text:string,offset:number):Span|undefined=>{
    if (!chunks.length) return {start:offset,end:offset};
    const first=chunks[0];
    first.lastIndex=offset;
    while (first.lastIndex+tokens.length<=text.length) {
      const match=first.exec(text);
      if (!match) break;
      let end=first.lastIndex, i=1;
      for (;i<chunks.length;i++) {
        const next=chunks[i];
        next.lastIndex=end;
        if (!next.test(text)) break;
        end=next.lastIndex;
      }
      if (i===chunks.length) return {start:match.index,end};
      if (fromStart) break;
      first.lastIndex=match.index+(text.codePointAt(match.index)!>0xffff ? 2 : 1);
    }
  };
}

/** Compile only fixed-width runs. Stars separate the runs and never backtrack. */
export function searchPattern(search:string, matchCase:boolean, exact:boolean, wildcards=false) {
  const chars = Array.from(search);
  const runs: string[][] = [[]];
  for (let i=0;i<chars.length;i++) {
    const c=chars[i], tail=runs[runs.length-1];
    if (wildcards && c==="*") {
      if (tail.length || runs.length===1) runs.push([]);
    } else if (wildcards && c==="~" && ["~","*","?"].includes(chars[i+1])) {
      tail.push(escape(chars[++i]));
    } else tail.push(wildcards && c==="?" ? "." : escape(c));
  }
  const flags = matchCase ? "su" : "isu";
  if (runs.length===1) {
    const find=fixedRun(runs[0],flags,exact,exact);
    return {
      test: (text:string) => !!search && !!find(text,0),
      span: (text:string) => search ? find(text,0) : undefined,
      replace(text:string,value:string) {
        if (!search) return text;
        const parts:string[]=[];
        let at=0;
        for (let m=find(text,at);m;m=find(text,at)) {
          parts.push(text.slice(at,m.start),value);
          at=m.end;
        }
        return parts.join("")+text.slice(at);
      },
    };
  }
  const last=runs.pop()!;
  const forward=runs.map((run,i)=>fixedRun(run,flags,exact && i===0));
  // Search the suffix backwards to include the last possible (even overlapping)
  // occurrence. Reverse code points, but keep slice offsets in UTF-16 units.
  const suffix=last.length ? fixedRun(last.reverse(),flags,exact) : undefined;
  function span(text:string):Span|undefined {
    if (!text) return;
    let start=0, cursor=0;
    for (const [i,find] of forward.entries()) {
      const m=find(text,cursor);
      if (!m) return;
      if (i===0) start=m.start;
      cursor=m.end;
    }
    if (!suffix) return {start,end:text.length};
    const m=suffix(Array.from(text.slice(cursor)).reverse().join(""),0);
    if (m) return {start,end:text.length-m.start};
  }
  return {
    test: (text:string) => !!span(text),
    span,
    replace(text:string,value:string) {
      const hit=span(text);
      return hit ? text.slice(0,hit.start)+value+text.slice(hit.end) : text;
    },
  };
}
