import { expect, type APIRequestContext, type Page } from "@playwright/test";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { deleteFixture } from "./fixtures.js";

const api = "http://127.0.0.1:8788/api/artifacts";
const grid = (page: Page, key: string) => page.locator('[data-cell="' + key + '"]');

export async function pivotFixture(request: APIRequestContext, page: Page, extraChoices = 0) {
  const data = await request.post(api, { data: { kind: "spreadsheet", title: "季度销售 · 透视表" } });
  const { id, version } = await data.json();
  const write = async (baseRevision: number, cells: object[]) => {
    const transactionId = crypto.randomUUID();
    const result = await request.post(api + "/" + id + "/transactions", {
      headers: { "if-match": '"' + baseRevision + '"', "x-transaction-id": transactionId },
      data: { protocolVersion: 1, artifactId: id, baseRevision, actorId: "pivot-test", origin: "local", transactionId,
        intentId: crypto.randomUUID(), commands: cells.map(cell => ({ commandId: crypto.randomUUID(), typeId: "spreadsheet.setCell",
          payload: { type: "setCell", sheetId: "sheet-1", attrs: {}, ...cell } })) },
    });
    expect(result.ok(), await result.text()).toBeTruthy();
  };
  const rows = [
    ["地区", "产品", "渠道", "金额"], ["华东", "B", "线上", 100], ["华东", "A", "门店", 200],
    ["华北", "B", "线上", 150], ["华北", "B", "线上", 50], ["华南", "A", "门店", 25],
  ];
  await write(version, [...rows.flatMap((line, row) => line.map((value, column) => ({ row, column, value }))),
    ...Array.from({ length: extraChoices }, (_, index) => ({ row: index + 10, column: 2, value: "渠道-" + (index + 1) })),
    { row: 1200, column: 0, value: "华南" }, { row: 1200, column: 1, value: "B" },
    { row: 1200, column: 3, formula: "=D2*2" }]);
  const snapshot = async () => {
    const { artifact } = await (await request.get(api + "/" + id + "/snapshot")).json() as SnapshotEnvelope;
    if (artifact.payload.kind !== "spreadsheet") throw new Error("工作簿类型不匹配");
    return { revision: artifact.revision, sheets: artifact.payload.data.sheets };
  };
  await page.goto("/?doc=" + id);
  await grid(page, "0:0").click();
  await grid(page, "4:3").click({ modifiers: ["Shift"] });
  return { id, snapshot, write, remove: () => deleteFixture(request, { artifactId: id, revision: version }) };
}
