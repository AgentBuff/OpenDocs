// @vitest-environment jsdom
import { act } from "react";
import { createRoot, type Root } from "react-dom/client";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { parseSpreadsheetModel } from "@open-office/schema/artifact";
import type { SpreadsheetGridProjection, SpreadsheetProjectionRequest } from "@open-office/schema/api";
import { SpreadsheetGrid } from "../src/spreadsheet/SpreadsheetGrid.js";

const remoteProjection = vi.hoisted(() => vi.fn());
vi.mock("@open-office/sdk", () => ({ OpenOfficeSdk: class { spreadsheet = remoteProjection; } }));
const noop = () => undefined;
let container: HTMLDivElement, root: Root;
beforeEach(() => {
  vi.stubGlobal("IS_REACT_ACT_ENVIRONMENT", true);
  vi.stubGlobal("ResizeObserver", class { observe() {} disconnect() {} });
  vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
  remoteProjection.mockReset(); remoteProjection.mockRejectedValue(new TypeError("Failed to fetch"));
  container = document.createElement("div"); document.body.append(container); root = createRoot(container);
});
afterEach(() => { act(() => root.unmount()); container.remove(); vi.useRealTimers(); vi.unstubAllGlobals(); });

it("reloads a visible offscreen merge anchor through the canonical provider after formatting offline", async () => {
  const sheet = parseSpreadsheetModel({ metadata: {}, sheets: [{ id: "s", name: "Sheet", cells: [], metadata: { mergedRanges: [{ startRow: 0, endRow: 59, startColumn: 0, endColumn: 1 }] } }] }).sheets[0];
  const provider = (revision: number, formatted: boolean) => vi.fn(async (request: SpreadsheetProjectionRequest) => {
    const includeAnchor = request.startRow === 0 && request.startColumn === 0;
    return { revision, data: {
      sheetId: "s", startRow: request.startRow, endRow: request.endRow, startColumn: request.startColumn, endColumn: request.endColumn,
      cells: includeAnchor ? [{ address: { sheetId: "s", row: 0, column: 0 }, formula: "=SUM(20,22)", attrs: {}, style: { numberFormat: formatted ? "¥#,##0.00" : null, font: null, fill: null, alignment: null, borders: null } }] : [],
      values: includeAnchor ? { "0:0": { type: "number", value: 42 } } : {}, cellCount: includeAnchor ? 1 : 0, sparse: true, conditionalStyles: {}, filteredOutRows: [],
    } as SpreadsheetGridProjection };
  });
  const render = (revision: number, projectWindow: ReturnType<typeof provider>) => act(async () => {
    root.render(<SpreadsheetGrid id="a" sheetId="s" sheet={sheet} revision={revision} selection={null} editing={null} canEdit={true} onSelect={noop} onSelectRow={noop} onSelectColumn={noop} onSelectAll={noop} onActivate={noop} onEditCommit={noop} onEditCancel={noop} projectWindow={projectWindow} />);
    await vi.advanceTimersByTimeAsync(50);
  });
  await render(2, provider(2, false));
  await act(async () => { await vi.advanceTimersByTimeAsync(50); });
  expect(container.querySelector('[data-cell="0:0"]')?.textContent).toBe("42");
  const viewport = container.querySelector<HTMLDivElement>(".ss-grid__viewport")!;
  await act(async () => { viewport.scrollTop = 600; viewport.dispatchEvent(new Event("scroll", { bubbles: true })); });
  const updated = provider(3, true); await render(3, updated);
  await act(async () => { await vi.advanceTimersByTimeAsync(50); });
  expect(updated).toHaveBeenCalledWith({ sheetId: "s", startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 });
  expect(container.querySelector('[data-cell="0:0"]')?.textContent).toBe("¥42.00");
  expect(viewport.scrollTop).toBe(600);
  expect(remoteProjection).not.toHaveBeenCalled();
});
