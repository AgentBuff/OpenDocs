import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import { randomUUID } from "node:crypto";
const api = "/api/artifacts";
export const sheetId = "sheet-1";
export const root = (id: string) => api + "/" + id;
export const value = (row: number, column: number, v: unknown) => ({ type: "setCell", sheetId, row, column, value: v });
export async function save(
  request: APIRequestContext,
  id: string,
  baseRevision: number,
  inputs: Record<string, unknown>[],
) {
  const transactionId = randomUUID();
  const res = await request.post(root(id) + "/transactions", {
    headers: { "If-Match": '"' + baseRevision + '"', "x-transaction-id": transactionId },
    data: {
      protocolVersion: 1,
      transactionId,
      intentId: randomUUID(),
      artifactId: id,
      actorId: "range-tests",
      origin: "local",
      baseRevision,
      commands: inputs.map((payload) => ({
        typeId: "spreadsheet." + payload.type,
        commandId: randomUUID(),
        payload,
      })),
    },
  });
  expect(res.ok(), await res.text()).toBeTruthy();
}
const ids: string[] = [];
export async function create(request: APIRequestContext, title: string) {
  const response = await request.post(api, { data: { kind: "spreadsheet", title } });
  expect(response.ok()).toBe(true);
  const id: string = (await response.json()).id;
  ids.push(id);
  return id;
}
test.afterEach(async ({ request }) => {
  for (const id of ids.splice(0)) await request.delete(root(id));
});

export const cell = (p: Page, r: number, c: number) => p.locator('[data-cell="' + r + ':' + c + '"]');
export async function select(p: Page, r: number, c: number, endRow: number, endColumn: number) {
  await cell(p, r, c).click();
  await cell(p, endRow, endColumn).click({ modifiers: ["Shift"] });
}
export async function book(page: Page, request: APIRequestContext, data: Record<string, unknown>[], title = "选区与公式填充") {
  const id = await create(request, title);
  await save(request, id, 1, data);
  await page.goto("/?doc=" + id);
  await cell(page, 0, 0).click();
  const snapshot = async () => (await (await request.get(root(id) + "/snapshot")).json()).artifact;
  return async (revision: number) => {
    await expect.poll(async () => (await snapshot()).revision, { timeout: 13000 }).toBe(revision);
    const cells = (await snapshot()).payload.data.sheets[0].cells;
    return (row: number, col: number) => {
      const x = cells.find((c: {row:number; column:number}) => c.row === row && c.column === col);
      return x?.formula ?? x?.value;
    };
  };
}
