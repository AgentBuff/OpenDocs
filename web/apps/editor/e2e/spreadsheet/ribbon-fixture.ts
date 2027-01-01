import { expect, test as base, type Page, type APIRequestContext } from "@playwright/test";
import type { SheetModel } from "@open-office/schema/artifact";
import { deleteFixture } from "../support/fixtures.js";

const api = "http://127.0.0.1:8788/api/artifacts";
async function openSheet(page: Page, request: APIRequestContext, id: string) {
  const cell = (row = 0, column = 0) => page.locator('[data-cell="' + row + ':' + column + '"]');
  const ribbon = page.locator(".ssr__homebar");
  const button = (name: string) => ribbon.getByRole("button", { name, exact: true });
  const option = (name: string) => page.getByRole("option", { name, exact: true });
  const read = async (): Promise<{ revision: number; sheet: SheetModel }> => {
    const response = await request.get(api + "/" + id + "/snapshot");
    expect(response.ok()).toBeTruthy();
    const { artifact } = await response.json();
    return { revision: artifact.revision, sheet: artifact.payload.data.sheets[0] };
  };
  await page.goto("./?doc=" + id);
  await expect(cell()).toBeVisible();
  let { revision } = await read();
  const commit = async (apply: () => Promise<void>) => {
    await apply();
    // Protected workbooks show a separate offline-storage notice next to the revision.
    await expect(page.locator(".ss__status > span").first()).toHaveText("已同步 · revision " + ++revision, { timeout: 15000 });
    const saved = await read();
    expect(saved.revision).toBe(revision);
    return saved.sheet;
  };
  const write = async (value: string, row = 0, column = 0) => {
    await commit(async () => {
      await cell(row, column).dblclick();
      const editor = page.locator("input.ss-grid__editor");
      await editor.fill(value);
      await editor.press("Enter");
    });
    await cell(row, column).click();
  };
  const select = async (r1: number, c1: number, r2: number, c2: number) => {
    const start = await cell(r1, c1).boundingBox();
    const end = await cell(r2, c2).boundingBox();
    await page.mouse.move(start!.x + 30, start!.y + 12);
    await page.mouse.down();
    await page.mouse.move(end!.x + 30, end!.y + 12, { steps: 4 });
    await page.mouse.up();
  };
  const choose = async (menu: string, name: string) => commit(async () => {
    await button(menu).click();
    await option(name).click();
  });
  const click = (label: string) => commit(() => button(label).click());
  return { id, cell, button, ribbon, option, read, commit, write, select, choose, click };
}

export const test = base.extend<{ sheet: Awaited<ReturnType<typeof openSheet>> }>({
  sheet: async ({ page, request }, use) => {
    const response = await request.post(api, { data: { kind: "spreadsheet", title: "E2E 表格操作栏" } });
    expect(response.ok()).toBeTruthy();
    const { id } = await response.json();
    try {
      await use(await openSheet(page, request, id));
    } finally {
      await deleteFixture(request, { artifactId: id, revision: 1 });
    }
  },
});
