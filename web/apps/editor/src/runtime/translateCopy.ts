import type { DocumentCommand, DocumentModel, RichText } from "@open-office/schema/artifact";
import { mergedCellProjection } from "../blocks/table/model.js";
import { translateParagraphBatch, type TranslateSourceLang, type TranslateTargetLang } from "./translateService.js";

// Translate the sentence naturally, then locate each separately translated styled
// phrase. Never style half of a word, choose between repeated phrases, or guess
// which run owns an overlap. Offsets in snapshots count Unicode scalars.
type Run = RichText["runs"][number];
interface Sentence { content: RichText; styled: Run[]; base: Run; phrases: string[] }

function sentencePlan(content: RichText, chars: string[], count: number): Sentence | undefined {
  if (/[\n\r\t]/u.test(content.text)) return;
  // A nonempty run list must cover every Unicode scalar. Keep a default
  // style for any translated text outside the highlighted phrases.
  const plain = (run: Run) => Object.entries(run.style).every(([key,value]) =>
    value == null || (value === false && key !== "snapToGrid"));
  const styled = content.runs.filter(run => !plain(run));
  if (styled.length >= count) return;
  const phrases = styled.map(run => chars.slice(run.start, run.end).join("").trim());
  if (!phrases.every(Boolean)) return;
  const base = content.runs.find(plain);
  if (base) return { content, styled, phrases, base };
}

function alignPhrases({content,styled,base}: Sentence, translated: string, phrases: string[]): RichText | undefined {
  if (/[\uE000\uE001]/u.test(translated)) return;
  const text = content.text.replace(content.text.trim(), () => translated.trim());
  const runs: RichText["runs"] = [];
  const chars = Array.from(text);
  const word = /[\p{Script=Latin}\p{Script=Cyrillic}\p{Script=Greek}\p{Script=Arabic}\p{N}\p{M}_]/u;
  const joined = (a: string, b: string) => word.test(a) && word.test(b);
  for (const [i, run] of styled.entries()) {
    const phrase = phrases[i]!.trim();
    const offset = text.indexOf(phrase);
    if (offset < 0 || offset !== text.lastIndexOf(phrase)) return;
    const start = Array.from(text.slice(0,offset)).length;
    const end = start + Array.from(phrase).length;
    if (joined(chars[start - 1] ?? "", chars[start]!) ||
        joined(chars[end - 1]!, chars[end] ?? "")) return;
    runs.push({...run, start, end});
  }
  runs.sort((a,b) => a.start - b.start);
  if (runs.some((run,i) => i > 0 && run.start < runs[i-1]!.end)) return;
  const filled: Run[] = [];
  let start = 0;
  for (const run of runs) {
    if (start < run.start) filled.push({...base,start,end:run.start});
    filled.push(run);
    start = run.end;
  }
  const end = chars.length;
  if (start < end) filled.push({...base,start,end});
  return {text, runs:filled};
}

// Numbered boundaries remain useful for fully styled paragraphs or unclear matches.
// The source snapshot, linked assets, section metadata and tables remain untouched.
export async function translationCommands(model: DocumentModel, source: TranslateSourceLang, target: TranslateTargetLang, signal?: AbortSignal) {
  const parts: string[] = [];
  const groups: { start: number; count: number; marked: string }[] = [];
  const sentences: (Sentence & { start: number; count: number })[] = [];
  const aligned = new Map<number,RichText>();
  const jobs: Array<(values: string[]) => DocumentCommand> = [];
  function plan(content: RichText, command: (value: RichText) => DocumentCommand) {
    if (!content.text.trim()) return;
    const chars = Array.from(content.text);
    const segments: { start: number; end: number; index: number; text: string; run?: RichText["runs"][number] }[] = [];
    function add(start: number, end: number, run?: RichText["runs"][number]) {
      if (end <= start) return;
      const text = chars.slice(start,end).join("");
      const index = text.trim() ? parts.push(text.trim()) - 1 : -1;
      segments.push({start,end,index,text,run});
    }
    const startIndex = parts.length;
    let position = 0;
    for (const run of content.runs) {
      add(position,run.start);
      add(run.start,run.end,run);
      position = run.end;
    }
    add(position,chars.length);
    const count = parts.length - startIndex;
    if (count > 1 && count <= 64 && chars.length <= 1400 && !/[\uE000\uE001]/u.test(content.text)) {
      let boundary = 0;
      const marked = segments.map(segment => segment.index <= startIndex
        ? segment.text
        : "\uE000" + (++boundary) + "\uE001" + segment.text).join("");
      groups.push({ start: startIndex, count, marked });
      const plan = sentencePlan(content, chars, count);
      if (plan) sentences.push({...plan, start: startIndex, count});
    }
    jobs.push(values => {
      const sentence = aligned.get(startIndex);
      if (sentence) return command(sentence);
      let text = "", offset = 0;
      const runs: RichText["runs"] = [];
      for (const part of segments) {
        const value = part.index < 0 ? part.text : part.text.replace(part.text.trim(), () => values[part.index].trim());
        const end = offset + Array.from(value).length;
        if (part.run) runs.push({ ...part.run, start: offset, end });
        text += value;
        offset = end;
      }
      return command({text, runs});
    });
  }
  for (const block of model.blocks) {
    const blockId = block.id;
    if (block.content && ["paragraph","heading","quote","todo","callout"].includes(block.kind.type)) {
      plan(block.content, content => ({ type:"replaceBlockText", blockId, content }));
    }
    if (block.data.type !== "table") continue;
    const table = block.data.data;
    for (const row of table.rows) for (const [index, cell] of row.cells.entries()) {
      // A merge hides the other cells without erasing them. Never send those
      // values to a provider, or overwrite them in the copy.
      if (table.mergedRanges.length && mergedCellProjection(table, row.id, table.columns[index]!.id) === null) continue;
      plan(cell.content, content => ({ type:"replaceTableCellText", blockId, rowId:row.id, cellId:cell.id, content }));
    }
  }
  if (!jobs.length) throw new Error("文档没有可翻译的段落或单元格。");
  const values = new Array<string>(parts.length).fill("");
  const translate = async (list: string[]) => {
    signal?.throwIfAborted();
    const response = await translateParagraphBatch(list, source, target, signal);
    signal?.throwIfAborted();
    if (response.length !== list.length || response.some(text => !text?.trim()))
      throw new Error("翻译结果不完整，未创建副本。");
    return response;
  };
  const pending = new Set(parts.keys());
  if (sentences.length) {
    const answers = await translate(sentences.flatMap(group => [group.content.text.trim(), ...group.phrases]));
    let cursor = 0;
    for (const sentence of sentences) {
      const {start, count, phrases} = sentence;
      const whole = answers[cursor++]!;
      const matched = alignPhrases(sentence, whole, answers.slice(cursor, cursor + phrases.length));
      cursor += phrases.length;
      if (!matched) continue;
      aligned.set(start, matched);
      for (let j = 0; j < count; j++) pending.delete(start+j);
    }
  }
  const marked = groups.filter(group => !aligned.has(group.start));
  if (marked.length) {
    const context = await translate(marked.map(group => group.marked));
    marked.forEach(({ start, count }, i) => {
      const pieces = context[i]!.split(/\uE000([0-9]+)\uE001/u);
      if (pieces.length !== count * 2 - 1 || pieces.some((piece, j) => j % 2
        ? piece !== String((j + 1) / 2)
        : !piece.trim() || /[\uE000\uE001]/u.test(piece))) return;
      for (let j = 0; j < count; j++) {
        values[start + j] = pieces[j * 2]!;
        pending.delete(start+j);
      }
    });
  }
  // Single-style paragraphs, and only those mixed paragraphs that could not
  // be aligned, use the original runs. No marker is ever persisted.
  const missing = [...pending];
  if (missing.length) {
    const remaining = await translate(missing.map(index => parts[index]!));
    missing.forEach((index, i) => { values[index] = remaining[i]!; });
  }
  return jobs.map(build => build(values));
}
