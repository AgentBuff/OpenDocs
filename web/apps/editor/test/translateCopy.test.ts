import { expect, it, vi } from "vitest";
import { parseInlineStyle, type DocumentModel } from "@open-office/schema/artifact";
import { translationCommands } from "../src/runtime/translateCopy.js";
import { translateParagraphBatch } from "../src/runtime/translateService.js";

vi.mock("../src/runtime/translateService.js", () => ({ translateParagraphBatch: vi.fn() }));

const source = {
  blocks: [
    { id:"heading", kind:{type:"heading"}, data:{type:"none"}, content:{text:"第一 章", runs:[
      {start:0,end:2,style:parseInlineStyle({bold:true})},
      {start:2,end:4,style:parseInlineStyle({italic:true})},
    ]}},
    { id:"table", kind:{type:"table"}, data:{type:"table",data:{mergedRanges:[],rows:[
      {id:"row",cells:[{id:"cell",content:{text:" 北 ",runs:[]}},{id:"empty",content:{text:"",runs:[]}}]},
    ]}}},
    { id:"code", kind:{type:"code"}, content:{text:"return 42",runs:[]}, data:{type:"code"}},
    { id:"image", kind:{type:"image"}, data:{type:"image"}},
  ],
} as unknown as DocumentModel;

it("translates only editable text and cells, preserving Unicode run boundaries and the source", async () => {
  const before = structuredClone(source);
  vi.mocked(translateParagraphBatch).mockResolvedValueOnce(["First🙂\uE0001\uE001 chapter"]).mockResolvedValueOnce(["North"]);
  const commands = await translationCommands(source,"zh-CN","en");
  expect(translateParagraphBatch).toHaveBeenCalledWith(["第一\uE0001\uE001 章"],"zh-CN","en",undefined);
  expect(translateParagraphBatch).toHaveBeenCalledWith(["北"],"zh-CN","en",undefined);
  expect(commands).toMatchObject([
    {type:"replaceBlockText",blockId:"heading",content:{text:"First🙂 chapter",runs:[
      {start:0,end:6,style:{bold:true}},{start:6,end:14,style:{italic:true}},
    ]}},
    {type:"replaceTableCellText",blockId:"table",rowId:"row",cellId:"cell",content:{text:" North ",runs:[]}},
  ]);
  expect(source).toEqual(before);
});

it("does not generate a partial copy when a translation is missing", async () => {
  vi.mocked(translateParagraphBatch).mockResolvedValueOnce(["No boundaries"]).mockResolvedValueOnce(["First","","North"]);
  await expect(translationCommands(source,"zh-CN","en")).rejects.toThrow("翻译结果不完整");
});

it.each(["Wrong\uE0002\uE001 order", "Erased boundaries", "Empty\uE0001\uE001 "])("realigns damaged markers via the original runs (%s)", async damaged => {
  const translate = vi.mocked(translateParagraphBatch);
  translate.mockResolvedValueOnce([damaged]).mockResolvedValueOnce(["First","chapter","North"]);
  const commands = await translationCommands(source, "zh-CN", "en");
  expect(translate).toHaveBeenLastCalledWith(["第一","章","北"], "zh-CN", "en", undefined);
  expect(commands).toMatchObject([
    {content:{text:"First chapter",runs:[{start:0,end:5,style:{bold:true}},{start:5,end:13,style:{italic:true}}]}},
    {content:{text:" North "}},
  ]);
});

it("does not start fallback requests after cancellation", async () => {
  const controller = new AbortController();
  const translate = vi.mocked(translateParagraphBatch).mockClear().mockImplementationOnce(async () => {
    controller.abort();
    return ["No boundaries"];
  });
  await expect(translationCommands(source, "zh-CN", "en", controller.signal)).rejects.toMatchObject({name:"AbortError"});
  expect(translate).toHaveBeenCalledTimes(1);
});

const plain = parseInlineStyle({});
function mixed(text: string, spans: [number,number][]) {
  const runs = [];
  let offset = 0;
  for (const [i, [start, end]] of spans.entries()) {
    if (offset < start) runs.push({start:offset, end:start, style:plain});
    runs.push({start, end, style:parseInlineStyle(i ? {italic:true} : {bold:true})});
    offset = end;
  }
  const length = Array.from(text).length;
  if (offset < length) runs.push({start:offset, end:length, style:plain});
  return {blocks:[{id:"sample",kind:{type:"paragraph"},data:{type:"none"},content:{text,runs}}]} as unknown as DocumentModel;
}

it("uses a full sentence for a styled phrase instead of translating articles in isolation", async () => {
  const translate = vi.mocked(translateParagraphBatch).mockClear()
    .mockResolvedValueOnce(["桌子上有一支蓝色铅笔。","蓝色铅笔"]);
  const commands = await translationCommands(mixed(" A blue pencil is on the table. ",[[3,14]]),"en","zh-CN");
  expect(translate).toHaveBeenCalledExactlyOnceWith(["A blue pencil is on the table.","blue pencil"],"en","zh-CN",undefined);
  expect(commands).toMatchObject([{content:{text:" 桌子上有一支蓝色铅笔。 ",runs:[{start:0,end:7,style:plain},{start:7,end:11,style:{bold:true}},{start:11,end:13,style:plain}]}}]);
});

it("reorders nonoverlapping styles with the translated phrases in a table using scalar offsets", async () => {
  const doc = mixed("Roses and orchids.",[[0,5],[10,17]]);
  const cell = doc.blocks[0]!.content!;
  const table = {blocks:[{id:"t",kind:{type:"table"},data:{type:"table",data:{mergedRanges:[],rows:[{id:"r",cells:[{id:"c",content:cell}]}]}}}]} as unknown as DocumentModel;
  vi.mocked(translateParagraphBatch).mockResolvedValueOnce(["🌺兰花与玫瑰。","玫瑰","兰花"]);
  const commands = await translationCommands(table,"en","zh-CN");
  expect(commands).toMatchObject([{type:"replaceTableCellText",cellId:"c",rowId:"r",content:{
    text:"🌺兰花与玫瑰。",runs:[{start:0,end:1,style:plain},{start:1,end:3,style:{italic:true}},{start:3,end:4,style:plain},{start:4,end:6,style:{bold:true}},{start:6,end:7,style:plain}],
  }}]);
});

it.each(["book book","notebook","booklet","𝟙book","book𝟙","different"])("does not attach formatting to an uncertain match (%s)", async translated => {
  const translate = vi.mocked(translateParagraphBatch).mockClear()
    .mockResolvedValueOnce([translated,"book"])
    .mockResolvedValueOnce(["Read\uE0001\uE001 book"]);
  const commands = await translationCommands(mixed("看 书",[[1,3]]),"zh-CN","en");
  expect(commands).toMatchObject([{content:{text:"Read book",runs:[{start:0,end:4,style:plain},{start:4,end:9,style:{bold:true}}]}}]);
  expect(translate).toHaveBeenCalledTimes(2);
});

it("preserves the complete run partition emitted by the browser when the word order changes", async () => {
  const doc = mixed("A blue pencil is on the table.", [[2,13]]);
  const translate = vi.mocked(translateParagraphBatch).mockClear().mockResolvedValueOnce(["桌子上有一支蓝色铅笔。","蓝色铅笔"]);
  expect(await translationCommands(doc,"en","zh-CN")).toMatchObject([{content:{
    text:"桌子上有一支蓝色铅笔。",
    runs:[{start:0,end:6,style:plain},{start:6,end:10,style:{bold:true}},{start:10,end:11,style:plain}],
  }}]);
  expect(translate).toHaveBeenCalledExactlyOnceWith(["A blue pencil is on the table.","blue pencil"],"en","zh-CN",undefined);
});
