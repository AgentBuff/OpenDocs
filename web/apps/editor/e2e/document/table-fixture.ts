import { expect, type APIRequestContext, type Locator } from "@playwright/test";
import type { DocumentBlock, RichText, SnapshotEnvelope } from "@open-office/schema/artifact";

const endpoint = "http://127.0.0.1:8788/api/artifacts";

export async function seedTable(request: APIRequestContext, id: string, contents?: (row: number, column: number) => RichText) {
  const response = await request.get(`${endpoint}/${id}/snapshot`);
  const value = await response.json() as SnapshotEnvelope;
  if (value.artifact.payload.kind !== "document") throw new Error("not a document");
  const base = value.artifact.payload.data.blocks[0];
  const table: DocumentBlock = { ...base, id: "table", kind: { type: "table" }, content: null, data: { type: "table", data: {
    columns: ["c1", "c2"].map((id) => ({ id, width: null })),
    rows: ["r1", "r2"].map((id, r) => ({ id, height: null, cells: ["a", "b"].map((suffix, c) => ({ id: `${id}-${suffix}`, content: contents?.(r, c) ?? { text: id === "r1" ? "abcd" : "other", runs: [] } })) })), mergedRanges: [],
  } } };
  const transactionId = crypto.randomUUID();
  const result = await request.post(`${endpoint}/${id}/transactions`, {
    headers: { "if-match": `"${value.artifact.revision}"`, "x-transaction-id": transactionId },
    data: { protocolVersion: 1, artifactId: id, baseRevision: value.artifact.revision, transactionId, intentId: crypto.randomUUID(), actorId: "table-inline-fixture", origin: "local", commands: [{ commandId: crypto.randomUUID(), typeId: "document.insertBlock", payload: { type: "insertBlock", block: table, index: 1 } }] },
  });
  expect(result.ok(), await result.text()).toBeTruthy();
}

export async function selectText(cell: Locator, start: number, end: number) {
  await cell.focus();
  await cell.evaluate((element, bounds) => {
    const point = (offset: number): [Node, number] => {
      const walker = document.createTreeWalker(element, NodeFilter.SHOW_TEXT);
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        const symbols = Array.from(node.textContent ?? "");
        if (offset <= symbols.length) return [node, symbols.slice(0, offset).join("").length];
        offset -= symbols.length;
      }
      throw new Error("单元格选区超出正文范围");
    };
    const range = document.createRange();
    range.setStart(...point(bounds.start));
    range.setEnd(...point(bounds.end));
    window.getSelection()?.removeAllRanges(); window.getSelection()?.addRange(range);
    document.dispatchEvent(new Event("selectionchange"));
  }, { start, end });
}
