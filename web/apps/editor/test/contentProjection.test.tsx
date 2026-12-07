// @vitest-environment jsdom
import { act } from "react";
import { createRoot, type Root } from "react-dom/client";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { CURRENT_SCHEMA_VERSION, type DocumentBlock, type RichText, type SnapshotEnvelope } from "@open-office/schema/artifact";
import { BlockNode } from "../src/blocks/BlockNode.js";
import { createEditorBlockRegistry } from "../src/blocks/editorRegistry.js";
import { TableCellView } from "../src/blocks/table/TableCellView.js";
import type { BlockSessionApi } from "../src/hooks/useBlockSession.js";
import { BlockProjectionStore } from "../src/store/blockProjectionStore.js";
import { InteractionStore } from "../src/interaction/interactionStore.js";

const plain = { bold: false, italic: false, underline: false, strikethrough: false, fontFamily: null, fontSize: null, color: null, highlight: null, verticalAlign: null };
const text = (bold = false): RichText => ({ text: "测试内容", runs: [{ start: 0, end: 4, style: { ...plain, bold } }] });

describe("editable content projection", () => {
  let container: HTMLDivElement;
  let root: Root;
  beforeEach(() => {
    vi.stubGlobal("IS_REACT_ACT_ENVIRONMENT", true);
    container = document.createElement("div");
    document.body.append(container);
    root = createRoot(container);
  });
  afterEach(() => {
    act(() => root.unmount());
    container.remove();
    vi.unstubAllGlobals();
  });

  it.each(["todo", "link"] as const)("renders saved %s text and styles on first mount", (kind) => {
    const block: DocumentBlock = {
      id: "saved-block", kind: { type: kind }, children: [], content: text(true),
      presentation: { align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1.75, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false },
      data: kind === "todo" ? { type: "todo", data: { checked: false } } : { type: "link", data: { url: "https://example.com" } },
    };
    const snapshot = {
      protocolVersion: 1,
      artifact: { format: "open-office-artifact", schemaVersion: CURRENT_SCHEMA_VERSION, artifactId: "saved", revision: 1, kind: "document", payload: { kind: "document", data: { root: [block.id], blocks: [block], pageSetup: null, references: { bookmarks: [], captions: [], crossReferences: [] }, pageSemantics: { sections: [], footnotes: [], endnotes: [] } } } },
    } satisfies SnapshotEnvelope;
    const store = new BlockProjectionStore(snapshot);
    const session = { state: { editingLocked: false }, setActiveBlock: vi.fn() } as unknown as BlockSessionApi;
    act(() => root.render(<BlockNode blockId={block.id} store={store} registry={createEditorBlockRegistry()} session={session} sessionKey="saved" interaction={new InteractionStore()} activeBlockId={null} depth={0} listOrdinal={0} />));
    expect(container.querySelector('[role="textbox"]')?.textContent).toBe("测试内容");
    expect(container.querySelector('[role="textbox"] strong')?.textContent).toBe("测试内容");
  });

  it("applies semantic formatting to a focused cell without losing the selected text", () => {
    const session = { state: { editingLocked: false }, setActiveBlock: vi.fn() } as unknown as BlockSessionApi;
    const render = (content: RichText) => act(() => root.render(<table><tbody><tr><TableCellView blockId="table" rowId="row" columnId="column" cellId="cell" rowIndex={0} columnIndex={0} content={content} session={session} /></tr></tbody></table>));
    render(text());
    const cell = container.querySelector("td")!;
    cell.focus();
    const range = document.createRange();
    range.selectNodeContents(cell);
    const selection = window.getSelection()!;
    selection.removeAllRanges();
    selection.addRange(range);
    render(text(true));
    expect(cell.querySelector("strong")?.textContent).toBe("测试内容");
    expect(document.activeElement).toBe(cell);
    expect(selection.toString()).toBe("测试内容");
    render(text());
    expect(cell.querySelector("strong")).toBeNull();
    expect(selection.toString()).toBe("测试内容");
  });
});
