import type { PromptRun } from "@open-office/schema/artifact";

type Style = PromptRun["style"];
export type PromptRange = {start:number;end:number};

function merge(parts: PromptRun[]) {
  const runs: PromptRun[] = [];
  for (const {start,end,style} of parts) {
    if (end <= start) continue;
    const prev = runs.at(-1);
    if (prev && JSON.stringify(prev.style) === JSON.stringify(style)) prev.end = end;
    else runs.push({start,end,style});
  }
  return runs.some(run => Object.values(run.style).some(Boolean)) ? runs : [];
}

export function formatPrompt(value: string, source: PromptRun[], range: PromptRange, patch: Style | null) {
  const runs = source.length ? source : [{start:0,end:Array.from(value).length,style:{}}];
  return merge(runs.flatMap(run => {
    if (run.end <= range.start || run.start >= range.end) return [run];
    const start = Math.max(range.start,run.start), end = Math.min(range.end,run.end);
    return [
      { ...run, end:start },
      { start, end, style:patch ? {...run.style,...patch} : {} },
      { ...run, start:end },
    ];
  }));
}

// Anchor the edit to the caret after input, so inserting a repeated character
// at a style boundary does not shift formatting onto its identical neighbour.
export function editPrompt(before:string, after:string, runs: PromptRun[], caret:number) {
  if (!runs.length || !after) return [];
  const old = Array.from(before), next = Array.from(after);
  let start = 0, suffix = 0;
  while (suffix < old.length && suffix < next.length-caret &&
    old[old.length-1-suffix] === next[next.length-1-suffix]) suffix++;
  while (start < caret && start < old.length-suffix && old[start] === next[start]) start++;
  const delta = next.length-old.length;
  const inherit = start < old.length-suffix ? start : Math.max(0,start-1);
  const style = runs.find(r => r.end > inherit)?.style ?? {};
  return merge([
    ...runs.map(r => ({ ...r, end: Math.min(r.end,start) })),
    { start,end:next.length-suffix,style },
    ...runs.map(r => ({...r,start:Math.max(r.start,old.length-suffix)+delta,end:r.end+delta})),
  ]);
}
