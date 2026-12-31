import { expect, type Page } from "@playwright/test";
import { test } from "./ribbon-fixture.js";
import { sheetHeaders, sheetSession } from "../support/sheetIdentity.js";

const menu = (page: Page) => page.getByRole("menuitem", {name: "查看编辑记录", exact: true});
const dialog = (page: Page) => page.getByRole("dialog", {name: "A1 编辑记录"});
async function openHistory(page: Page) {
  await page.locator('[data-cell="0:0"]').click({ button: "right" });
  await menu(page).click();
  await expect(dialog(page)).toBeVisible();
  return dialog(page);
}

test("单格历史跳过格式和重算，按现值重算旧公式并保留加粗，可撤销重做和恢复空白", async ({page, sheet}, info) => {
  await sheet.write("5", 0, 1);
  await sheet.write("=B1*2");
  await sheet.write("8", 0, 1);
  await sheet.write("已确认");
  await sheet.click("加粗");
  const log = await openHistory(page);
  await expect(log.getByRole("article")).toHaveCount(2);
  await expect(log.getByRole("article", {name:"版本 3"})).toContainText("=B1*2");
  await expect(log.getByRole("article", {name:"版本 5"})).toContainText("已确认");
  await page.setViewportSize({width: 390, height: 720});
  await expect.poll(() => log.evaluate(el => el.scrollWidth <= el.clientWidth)).toBe(true);
  await log.screenshot({path: info.outputPath("history.png")});
  await page.setViewportSize({width: 1400, height: 880});
  const recover = log.getByRole("button", {name:"恢复版本 3 修改后"});
  await recover.click();
  await log.getByRole("button", {name:"取消"}).click();
  expect((await sheet.read()).revision).toBe(6);
  await recover.click();
  const result = await sheet.commit(() => log.getByRole("button", {name:"确认恢复"}).click());
  await expect(log).toBeHidden();
  await expect(sheet.cell()).toHaveText("16");
  expect(result.cells.find(c => c.row===0 && c.column===0)).toMatchObject({formula:"=B1*2", style:{font:{bold:true}}});
  await expect(sheet.cell(0, 1)).toHaveText("8");
  await sheet.click("撤销");
  await expect(sheet.cell()).toHaveText("已确认");
  await sheet.click("重做");
  await expect(sheet.cell()).toHaveText("16");
  await openHistory(page);
  await log.getByRole("button", {name:"恢复版本 3 修改前"}).click();
  await sheet.commit(() => log.getByRole("button", {name:"确认恢复"}).click());
  await expect(sheet.cell()).toHaveText("");
  await expect(sheet.cell(0, 1)).toHaveText("8");
});

test("协作者更新时旧确认立即关闭，启用分行收集后不能读取旧记录", async ({page, sheet, browser, request}) => {
  test.skip(!process.env.SHEET_TEST_KEY, "需要独立的 Core 测试身份");
  const url = "http://127.0.0.1:8788/api/artifacts/" + sheet.id;
  await sheet.write("旧文本");
  expect((await request.put(url+"/collaborators/writer", {data: {role:"editor"}})).status()).toBe(204);
  const peer = await browser.newPage(sheetSession("writer"));
  try {
    await peer.goto("/?doc="+sheet.id);
    const log = await openHistory(page);
    await log.getByRole("button", {name:"恢复版本 2 修改前"}).click();
    await peer.locator('[data-cell="0:0"]').dblclick();
    const input = peer.locator("input.ss-grid__editor");
    await input.fill("协作更新");
    await input.press("Enter");
    await expect(log).toBeHidden({timeout:15000});
    await expect(sheet.cell()).toHaveText("协作更新");
    const otherLog = await openHistory(peer);
    await expect(otherLog.getByRole("article", {name:"版本 3"})).toContainText("writer");
    const policy = await request.patch(url + "/spreadsheet-protections", {data: {
      expectedRevision:3, expectedVersion:0, enabled:true, wholeRow:true,
      sheetId:"sheet-1", column:0, assignments:[{row:1,userId:"writer"}],
    }});
    expect(policy.status()).toBe(200);
    await expect(otherLog).toBeHidden({timeout:15000});
    const history = url + "/spreadsheet-cell-history?sheetId=sheet-1&row=0&column=0&expectedRevision=3";
    expect((await request.get(history,{headers:sheetHeaders("writer")})).status()).toBe(403);
    await expect(peer.getByText("协作更新", {exact:true})).toHaveCount(0);
    await peer.locator('[data-cell="1:0"]').click({ button:"right" });
    await expect(menu(peer)).toBeDisabled();
    await expect(page.getByText("按名单分配整行", {exact:true})).toBeVisible();
    await expect((await openHistory(page)).getByRole("article", {name:"版本 2"})).toContainText("旧文本");
  } finally {
    await peer.close();
  }
});

test("按下确认后其他人先提交，恢复请求不会重试覆盖新内容", async ({page, sheet, browser, request}) => {
  test.skip(!process.env.SHEET_TEST_KEY, "需要独立的 Core 测试身份");
  const url = "http://127.0.0.1:8788/api/artifacts/" + sheet.id;
  await sheet.write("起始内容");
  expect((await request.put(url+"/collaborators/writer", {data: {role:"editor"}})).status()).toBe(204);
  const peer = await browser.newPage(sheetSession("writer"));
  let release!: () => void;
  const gate = new Promise<void>(resolve => { release = resolve; });
  let attempts = 0;
  try {
    await peer.goto("/?doc="+sheet.id);
    await page.route("**/artifacts/"+sheet.id+"/transactions", async route => {
      ++attempts;
      await gate;
      await route.continue();
    });
    const log = await openHistory(page);
    await log.getByRole("button", {name:"恢复版本 2 修改前"}).click();
    await log.getByRole("button", {name:"确认恢复"}).click();
    await expect.poll(() => attempts).toBe(1);
    await peer.locator('[data-cell="0:0"]').dblclick();
    await peer.locator("input.ss-grid__editor").fill("抢先提交");
    await peer.locator("input.ss-grid__editor").press("Enter");
    await expect.poll(async () => (await sheet.read()).revision).toBe(3);
    const response = page.waitForResponse(res => res.url().endsWith("/"+sheet.id+"/transactions"));
    release();
    expect((await response).status()).toBe(409);
    await expect(log).toBeHidden();
    await expect(sheet.cell()).toHaveText("抢先提交");
    expect((await sheet.read()).revision).toBe(3);
    expect(attempts).toBe(1);
  } finally {
    release();
    await peer.close();
  }
});
