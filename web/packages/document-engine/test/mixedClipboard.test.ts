// @vitest-environment jsdom
import { readFileSync } from "node:fs";
import { resolve } from "node:path";
import { describe, expect, it, vi } from "vitest";
import { CURRENT_SCHEMA_VERSION, type DocumentBlock, type DocumentModel, type SnapshotEnvelope } from "@open-office/schema/artifact";
import { initSync, loadSnapshot } from "../wasm/oo_document_wasm.js";
import { DocumentEngineAdapter } from "../src/index.js";
import { BlockProjectionStore } from "../../../apps/editor/src/store/blockProjectionStore.js";
import { mixedReplacement, mixedClipboard, readMixedTextRange } from "../../../apps/editor/src/interaction/mixedDocumentSelection.js";
import { parseRichClipboard, richPasteCommands } from "../../../apps/editor/src/interaction/richClipboard.js";

initSync({ module: readFileSync(resolve("packages/document-engine/wasm/oo_document_wasm_bg.wasm")) });
const adapter = new DocumentEngineAdapter({ loadSnapshot });
const paragraph = (id: string, text: string): DocumentBlock => ({ id, kind: { type: "paragraph" }, children: [], data: { type: "none" }, content: { text, runs: [] }, presentation: { align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false } });
function fixture(): SnapshotEnvelope {
  const table: DocumentBlock = { ...paragraph("table", ""), content: null, kind: { type: "table" }, data: { type: "table", data: { columns: [{ id: "c1", width: null }, { id: "c2", width: null }], rows: [{ id: "row", height: null, cells: [{ id: "a", content: { text: "beta", runs: [] } }, { id: "b", content: { text: "delta", runs: [] } }] }], mergedRanges: [] } } };
  const blocks = [paragraph("first", "abc🙂"), table, paragraph("last", "tail")];
  return { protocolVersion: 1, artifact: { format: "open-office-artifact", schemaVersion: CURRENT_SCHEMA_VERSION, artifactId: "mixed", revision: 1, kind: "document", payload: { kind: "document", data: { blocks, root: blocks.map(block => block.id), pageSetup: null, pageSemantics: { sections: [], footnotes: [], endnotes: [] }, references: { bookmarks: [], captions: [], crossReferences: [] } } } } };
}
function model(snapshot: SnapshotEnvelope): DocumentModel { if (snapshot.artifact.payload.kind !== "document") throw new Error("kind"); return snapshot.artifact.payload.data; }
describe("mixed document selection through canonical commands", () => {
  it("replaces a body-to-cell range, preserving endpoint grid IDs and undoing in one step", () => {
    const session = adapter.loadSnapshot(fixture()); const before = model(session.readSnapshot());
    const range = { start: { blockId: "first", offset: 1 }, end: { blockId: "table", rowId: "row", cellId: "b", offset: 1 } };
    const payload = mixedClipboard(before, range, id => id)!;
    expect(payload.text).toBe("bc🙂\nbeta\td");
    const plan = mixedReplacement(before, range, [{ text: "X", runs: [] }])!;
    session.dispatch({ baseRevision: 1, commands: plan.commands });
    const after = model(session.readSnapshot());
    expect(after.blocks[0].content?.text).toBe("aX");
    const table = after.blocks.find(block => block.id === "table")!;
    if (table.data.type !== "table") throw new Error("table");
    expect(table.data.data.rows[0].cells.map(cell => [cell.id, cell.content.text])).toEqual([["a", ""], ["b", "elta"]]);
    expect(after.blocks[2].content?.text).toBe("tail");
    session.undo(); expect(model(session.readSnapshot())).toEqual(before); expect(session.canUndo()).toBe(false);
    session.redo(); expect(model(session.readSnapshot())).toEqual(after); session.dispose();
  });
  it("replaces a cell-to-body range and does not use DOM text as a second model", () => {
    const session = adapter.loadSnapshot(fixture()); const before = model(session.readSnapshot());
    const range = { start: { blockId: "table", rowId: "row", cellId: "a", offset: 2 }, end: { blockId: "last", offset: 2 } };
    const plan = mixedReplacement(before, range, [{ text: "🙂", runs: [] }])!;
    session.dispatch({ baseRevision: 1, commands: plan.commands });
    const after = model(session.readSnapshot()); const table = after.blocks[1];
    if (table.data.type !== "table") throw new Error("table");
    expect(table.data.data.rows[0].cells.map(cell => cell.content.text)).toEqual(["be🙂", ""]);
    expect(after.blocks[2].content?.text).toBe("il"); expect(plan.focus).toEqual({ blockId: "table", rowId: "row", cellId: "a", offset: 3 });
    session.undo(); expect(model(session.readSnapshot())).toEqual(before); session.dispose();
  });
  it("captures DOM endpoints in Unicode scalars including a table cell", () => {
    document.body.innerHTML = '<div class="block-editor__stage"><div data-block-id="first"><div class="block-row__content" contenteditable="true">甲🙂乙</div></div><div data-block-id="table"><div data-table-row-id="row" data-table-cell-id="a" contenteditable="true">丙丁</div></div></div>';
    const roots = document.querySelectorAll("[contenteditable]"); const range = document.createRange();
    range.setStart(roots[0].firstChild!, 3); range.setEnd(roots[1].firstChild!, 1);
    window.getSelection()!.removeAllRanges(); window.getSelection()!.addRange(range);
    expect(readMixedTextRange()).toEqual({ start: { blockId: "first", offset: 2 }, end: { blockId: "table", rowId: "row", cellId: "a", offset: 1 } });
  });
  it("copies notes and hidden merged cells before a mixed cut deletes their whole table", async () => {
    const snapshot = fixture(); const original = model(snapshot);
    const middle = structuredClone(original.blocks[1]); middle.id = "middle-table";
    if (middle.data.type !== "table") throw new Error("table");
    middle.data.data.mergedRanges = [{ startRowId: "row", endRowId: "row", startColumnId: "c1", endColumnId: "c2" }];
    middle.data.data.rows[0].cells[1].content.text = "hidden-source";
    original.blocks.splice(2, 0, middle); original.root.splice(2, 0, middle.id);
    original.pageSemantics.footnotes.push({ id: "note", anchor: { blockId: middle.id, rowId: "row", cellId: "b", start: 0, end: 2 }, content: [{ text: "footnote-source", runs: [] }] });
    const session = adapter.loadSnapshot(snapshot); const before = model(session.readSnapshot());
    const range = { start: { blockId: "table", rowId: "row", cellId: "a", offset: 2 }, end: { blockId: "last", offset: 2 } };
    const copied = mixedClipboard(before, range, id => id)!;
    expect(copied.text).toContain("hidden-source"); expect(copied.text).toContain("footnote-source");
    const blocks = await parseRichClipboard(copied.html, async () => "unused");
    const table = blocks.find(block => block.data.type === "table" && block.data.data.mergedRanges.length);
    if (table?.data.type !== "table") throw new Error("missing merged table");
    expect(table.data.data.rows[0].cells[1].content.text).toBe("hidden-source");
    expect(table.data.data.rows[0].cells[0].id).not.toBe("a");
    session.dispatch({ baseRevision: 1, commands: mixedReplacement(before, range, [{ text: "", runs: [] }])!.commands });
    expect(model(session.readSnapshot()).blocks.some(block => block.id === middle.id)).toBe(false);
    expect(model(session.readSnapshot()).pageSemantics.footnotes).toHaveLength(0);
    session.undo(); expect(model(session.readSnapshot())).toEqual(before); session.dispose();
    const dom = new DOMParser().parseFromString(copied.html, "text/html");
    dom.querySelector("td")!.textContent = "changed externally";
    await expect(parseRichClipboard(dom.body.innerHTML, async () => "unused")).rejects.toThrow("内容与保留数据不一致");
  });
});
describe("rich HTML object paste", () => {
  it("imports formatted text, a merged table and an image in one reversible transaction", async () => {
    const session = adapter.loadSnapshot(fixture()); const before = model(session.readSnapshot()); let next = 0;
    const resolve = vi.fn(async () => "image-asset");
    const blocks = await parseRichClipboard('<h2>Title</h2><p><strong>A<img src="data:image/png;base64,AA==" alt="sample">B</strong></p><table><tr><td rowspan="2">one</td><td><em>two</em></td></tr><tr><td>three</td></tr></table>', resolve, () => `id${next++}`);
    expect(blocks.map(block => block.kind.type)).toEqual(["heading", "paragraph", "image", "paragraph", "table"]);
    expect(blocks[1].content?.runs[0].style.bold).toBe(true); expect(blocks[3].content?.runs[0].style.bold).toBe(true);
    const table = blocks[4]; if (table.data.type !== "table") throw new Error("table");
    expect(table.data.data.mergedRanges).toHaveLength(1); expect(table.data.data.rows[1].cells[0].content.text).toBe("");
    const plan = richPasteCommands(new BlockProjectionStore(session.readSnapshot()), before, "document", blocks)!;
    session.dispatch({ baseRevision: 1, commands: plan.commands });
    expect(model(session.readSnapshot()).blocks.map(block => block.kind.type)).toEqual([...blocks.map(block => block.kind.type), "paragraph"]);
    expect(resolve).toHaveBeenCalledTimes(1);
    session.undo(); expect(model(session.readSnapshot())).toEqual(before); expect(session.canUndo()).toBe(false); session.dispose();
  });
  it("splits a body range around inserted objects and keeps its suffix", async () => {
    const session = adapter.loadSnapshot(fixture()); const before = model(session.readSnapshot());
    const blocks = await parseRichClipboard('<table><tr><td>X</td></tr></table>', async () => { throw new Error("unused"); });
    const plan = richPasteCommands(new BlockProjectionStore(session.readSnapshot()), before, { start: { blockId: "first", offset: 1 }, end: { blockId: "last", offset: 2 } }, blocks)!;
    session.dispatch({ baseRevision: 1, commands: plan.commands });
    const after = model(session.readSnapshot()); expect(after.root).toHaveLength(3);
    const byId = new Map(after.blocks.map(block => [block.id, block]));
    expect(after.root.map(id => byId.get(id)?.content?.text ?? byId.get(id)?.kind.type)).toEqual(["a", "table", "il"]);
    session.undo(); expect(model(session.readSnapshot())).toEqual(before); session.dispose();
  });
  it("rejects malformed merged tables or unresolved images before any command is dispatched", async () => {
    await expect(parseRichClipboard('<table><tr><td rowspan="3">bad</td></tr></table>', async () => "id")).rejects.toThrow("跨度越界");
    await expect(parseRichClipboard('<p>preserve</p><img src="broken">', async () => { throw new Error("network unavailable"); })).rejects.toThrow("network unavailable");
    await expect(parseRichClipboard('<iframe src="https://example.com"></iframe>', async () => "id")).rejects.toThrow("原文已保留");
  });
});

describe("Word table pictures", () => {
  const html = '<table class="MsoTableGrid"><tr><td rowspan="2">甲🙂<img src="cid:a" alt="首" style="width:24pt;height:12pt"><b>乙</b><img src="cid:b">尾</td><td>丙</td></tr><tr><td>丁</td></tr></table>';
  it("preserves native anchors and merged cells, remaps clipboard assets and rejects missing images", async () => {
    const resolve = vi.fn(async ({source}: {source: string}) => source.slice(-1));
    await expect(parseRichClipboard(html, resolve, undefined, () => false)).rejects.toThrow("原文已保留");
    expect(resolve).not.toHaveBeenCalled();
    const blocks = await parseRichClipboard(html, resolve);
    expect(blocks.map(b => b.kind.type)).toEqual(["table"]);
    const session = adapter.loadSnapshot(fixture());
    const before = model(session.readSnapshot());
    const plan = richPasteCommands(new BlockProjectionStore(session.readSnapshot()), before, "document", blocks)!;
    session.dispatch({ baseRevision: 1, commands: plan.commands });
    const saved = model(session.readSnapshot());
    const table = saved.blocks.find(block => block.data.type === "table")!;
    if (table.data.type !== "table") throw Error();
    const grid = table.data.data;
    const first = grid.rows[0].cells[0];
    expect(first.content.text).toBe("甲🙂\ufffc乙\ufffc尾");
    expect(first.content.runs.some(r => r.start === 3 && r.end === 4 && r.style.bold)).toBe(true);
    expect(first.images).toEqual([
      { assetId:"a", width:32, height:16, alt:"首" },
      { assetId:"b", width:null, height:null, alt:"" },
    ]);
    expect(grid.mergedRanges).toHaveLength(1);
    const range = { start: { blockId: table.id, rowId: grid.rows[0].id, cellId: first.id, offset: 3 },
      end: { blockId: table.id, rowId: grid.rows[0].id, cellId: grid.rows[0].cells[1].id, offset: 1 } };
    const copied = mixedClipboard(saved, range, id => "cid:" + id)!;
    expect(copied.text).toContain("乙[图片]尾");
    const [copy] = await parseRichClipboard(copied.html, async image => "new-" + image.source);
    if (copy.data.type !== "table") throw Error();
    expect(copy.data.data.rows[0].cells[0].images?.map(i => i.assetId)).toEqual(["new-cid:b"]);
    await expect(parseRichClipboard(copied.html.replace(/<img[^>]*>/, ""), resolve)).rejects.toThrow("不一致");
    const commands = mixedReplacement(saved, range, [{text:"", runs:[]}])!.commands;
    session.dispatch({ baseRevision:2, commands });
    const retained = model(session.readSnapshot()).blocks.find(b => b.id === table.id)!;
    if (retained.data.type !== "table") throw Error();
    expect(retained.data.data.rows[0].cells[0].images?.map(i => i.assetId)).toEqual(["a"]);
    session.undo(); expect(model(session.readSnapshot())).toEqual(saved);
    session.undo(); expect(model(session.readSnapshot())).toEqual(before);
    session.dispose();
  });
});
