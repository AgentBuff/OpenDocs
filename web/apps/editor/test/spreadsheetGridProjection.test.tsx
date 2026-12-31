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

it("drops both cached cells and delayed windows after a conflict replaces a snapshot at the same revision", async () => {
  const sheet = parseSpreadsheetModel({ metadata: {}, sheets: [{ id: "s", name: "Sheet", cells: [], metadata: {} }] }).sheets[0];
  const projection = (request: SpreadsheetProjectionRequest, column: number, value: string) => ({
    revision: 4,
    data: {
      ...request, cells: [{ address: { sheetId: "s", row: 0, column }, value, attrs: {} }],
      values: { [`0:${column}`]: { type: "text", value } },
      cellCount: 1, sparse: true, conditionalStyles: {}, filteredOutRows: [],
    } satisfies SpreadsheetGridProjection,
  });
  const show = async (projectWindow: (request: SpreadsheetProjectionRequest) => Promise<ReturnType<typeof projection>>) => {
    act(() => root.render(<SpreadsheetGrid id="a" sheetId="s" sheet={sheet} revision={4} selection={null}
      editing={null} canEdit onSelect={noop} onSelectRow={noop} onSelectColumn={noop} onSelectAll={noop}
      onActivate={noop} onEditCommit={noop} onEditCancel={noop} projectWindow={projectWindow} />));
    await act(async () => { await vi.advanceTimersByTimeAsync(50); });
  };
  const text = (column: number) => container.querySelector(`[data-cell="0:${column}"]`)?.textContent;
  await show(async request => projection(request, 2, "local"));
  expect(text(2)).toBe("local");
  let finish!: () => void;
  await show(request => new Promise(resolve => { finish = () => resolve(projection(request, 3, "stale")); }));
  expect(text(2)).toBe("local");
  await show(async request => projection(request, 0, "remote"));
  await act(async () => { finish(); });
  expect([text(0), text(2), text(3)]).toEqual(["remote", "", ""]);
});

it("shows only authorized snapshot literals before calculation and handles unsorted imports", async () => {
  const sheet = parseSpreadsheetModel({metadata:{},sheets:[{id:"s",name:"Sheet",cells:[],metadata:{}}]}).sheets[0];
  const source = [
    {row:0,column:0,value:"本人数据",attrs:{}},
    {row:0,column:1,value:"他人数据",attrs:{}},
    {row:0,column:2,value:"旧结果",formula:"=B1",attrs:{}},
    {row:0,column:3,value:0,attrs:{}},
  ];
  const pending = () => new Promise<never>(()=>{});
  const text = (col:number) => container.querySelector('[data-cell="0:'+col+'"]')?.textContent;
  for (const cells of [source,[...source].reverse()]) {
    act(()=>root.render(<SpreadsheetGrid id="a" sheetId="s" sheet={sheet} fullSheetCells={cells}
      revision={1} selection={null} editing={null} canEdit accessAt={(_,c)=>c===1?"hidden":"edit"}
      onSelect={noop} onSelectRow={noop} onSelectColumn={noop} onSelectAll={noop}
      onActivate={noop} onEditCommit={noop} onEditCancel={noop} projectWindow={pending}/>));
    expect([0,1,2,3].map(text)).toEqual(["本人数据","","","0"]);
    await act(async()=>{await vi.advanceTimersByTimeAsync(10000);});
    expect(container.textContent).not.toContain("他人数据");
    expect(container.textContent).not.toContain("旧结果");
  }
});
