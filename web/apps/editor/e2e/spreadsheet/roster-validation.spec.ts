import { expect } from "@playwright/test";
import { sheetHeaders, sheetSession } from "../support/sheetIdentity.js";
import { test } from "./ribbon-fixture.js";

test("名单填写只下发本行的编号选项，两人分别选择后前导零仍保留", async ({ sheet, page, browser, request }) => {
  const url = "http://127.0.0.1:8788/api/artifacts/" + sheet.id;
  const people = [
    { userId: "writer", row: 0, code: "001", label: "甲部门专用" },
    { userId: "second", row: 1, code: "002", label: "乙部门专用" },
  ];
  for (const { row, code, label } of people) {
    await sheet.cell(row).click({ button: "right" });
    await page.getByRole("menuitem", { name: "数据验证", exact: true }).click();
    const rule = page.getByRole("dialog", { name: "数据验证", exact: true });
    await rule.getByRole("textbox", { name: "下拉选项", exact: true }).fill(code + "\n" + label);
    if (row === 1) {
      await rule.getByLabel("允许多选").check();
      await rule.getByLabel(/仅警告/).check();
    }
    await rule.getByLabel("错误提示").fill("内部编号规则");
    await sheet.commit(() => rule.getByText("应用验证").click());
  }
  const protect = (expectedVersion: number, assignments: { row: number; userId: string }[]) =>
    request.patch(url + "/spreadsheet-protections", { data: {
      expectedRevision: 3, expectedVersion, enabled: true, wholeRow: true, sheetId: "sheet-1", column: 0, assignments,
    } });
  expect((await protect(0, [])).ok()).toBeTruthy();
  for (const person of people) {
    expect((await request.put(url + "/collaborators/" + person.userId, { data: { role: "editor" } })).ok()).toBeTruthy();
    const empty = await request.get(url + "/snapshot", { headers: sheetHeaders(person.userId) });
    expect(empty.ok()).toBeTruthy();
    expect(await empty.text()).not.toMatch(/部门专用|内部编号规则/);
  }
  expect((await protect(1, people.map(({ row, userId }) => ({ row, userId })))).ok()).toBeTruthy();
  const peers = await Promise.all(people.map(p => browser.newPage(sheetSession(p.userId))));
  try {
    await Promise.all(peers.map(peer => peer.goto("/?doc=" + sheet.id)));
    // Start the second person's draft before the first submission.
    const secondMenu = peers[1].getByRole("dialog", { name: "下拉选择 A2" });
    await peers[1].getByRole("button", { name: "展开 A2 下拉选项" }).click();
    await secondMenu.getByRole("option", { name: people[1].label }).click();
    for (const { userId, row, code, label } of people) {
      const peer = peers[row];
      const other = people[1 - row];
      const snapshot = await request.get(url + "/snapshot", { headers: sheetHeaders(userId) });
      expect(snapshot.ok()).toBeTruthy();
      const text = await snapshot.text();
      expect(text).toContain(label);
      expect(text).not.toContain(other.label);
      expect(text).not.toContain("内部编号规则");
      await expect(peer.locator('[data-cell="' + other.row + ':0"]')).toHaveAttribute("data-access", "hidden");
      if (row === 0) await peer.getByRole("button", { name: "展开 A1 下拉选项" }).click();
      else {
        await expect(peer.locator(".ss__status")).toContainText("revision 4");
        await expect(secondMenu.getByRole("option",{name:label})).toHaveAttribute("aria-selected","true");
      }
      await expect(peer.getByRole("listbox").getByRole("option")).toHaveText([code, label]);
      await peer.getByRole("option", { name: code, exact: true }).click();
      if (row === 1) {
        const menu = peer.getByRole("dialog",{name:"下拉选择 A2"});
        await expect(menu).toContainText("仅警告");
        await menu.getByRole("button",{name:"确定"}).click();
      }
      await expect(sheet.cell(row)).toHaveText(row === 1 ? code + ", " + label : code);
    }
    for (const { row, code, label } of people) {
      await peers[row].reload();
      await expect(peers[row].locator('[data-cell="' + row + ':0"]')).toHaveText(row === 1 ? code + ", " + label : code);
      await expect(peers[row].locator('[data-cell="' + (1 - row) + ':0"]')).toHaveAttribute("data-access", "hidden");
    }
    const stored = (await sheet.read()).sheet.cells;
    for (const { row, code, label } of people) {
      expect(stored.find(c => c.row === row && c.column === 0)?.value).toBe(row === 1 ? code + ", " + label : code);
    }
  } finally {
    await Promise.all(peers.map(peer => peer.close()));
  }
});

test("本人草稿遇到同格更新时关闭，撤权后移除下拉选项及旧值", async ({sheet,page,browser,request})=>{
  const url = "http://127.0.0.1:8788/api/artifacts/" + sheet.id;
  await sheet.cell().click({button:"right"});
  await page.getByRole("menuitem",{name:"数据验证",exact:true}).click();
  const rule=page.getByRole("dialog",{name:"数据验证",exact:true});
  await rule.getByRole("textbox", { name: "下拉选项", exact: true }).fill("研发\n运营");
  await rule.getByLabel("允许多选").check();
  await sheet.commit(()=>rule.getByText("应用验证").click());
  expect((await request.put(url+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  const assign=(enabled:boolean)=>request.patch(url+"/spreadsheet-protections",{data:{
    expectedRevision:enabled?2:3,expectedVersion:enabled?0:1,enabled:true,wholeRow:true,
    sheetId:"sheet-1",column:0,assignments:enabled?[{row:0,userId:"writer"}]:[],
  }});
  expect((await assign(true)).ok()).toBeTruthy();
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    await peer.goto("/?doc="+sheet.id);
    const open=peer.getByRole("button",{name:"展开 A1 下拉选项"});
    const dialog=peer.getByRole("dialog",{name:"下拉选择 A1"});
    const choice=dialog.getByRole("option",{name:"研发"});
    const cell=peer.locator('[data-cell="0:0"]');
    await open.click();
    await choice.click();
    await expect(choice).toHaveAttribute("aria-selected","true");
    await sheet.write("运营");
    await expect(page.locator(".ss__status").getByText("不保存离线副本", {exact: true})).toBeVisible();
    await expect(cell).toHaveText("运营");
    await expect(dialog).toHaveCount(0);
    await open.click();
    await expect(choice).toHaveAttribute("aria-selected","false");
    await choice.click();
    expect((await assign(false)).ok()).toBeTruthy();
    await expect(cell).toHaveAttribute("data-access","hidden");
    await expect(dialog).toHaveCount(0);
    await expect(open).toHaveCount(0);
    await expect(cell).toHaveText("");
    expect((await sheet.read()).revision).toBe(3);
    await expect(sheet.cell()).toHaveText("运营");
  } finally {await peer.close();}
});

test("名单填写不向受限账号下发其他行的列表来源、值或提示", async ({sheet,page,request,browser})=>{
  const url = "http://127.0.0.1:8788/api/artifacts/" + sheet.id;
  await sheet.write("内部选项乙",1);
  await sheet.cell().click({button:"right"});
  await page.getByRole("menuitem",{name:"数据验证",exact:true}).click();
  const rule=page.getByRole("dialog",{name:"数据验证",exact:true});
  await rule.getByLabel("验证规则").selectOption("listRange");
  await rule.getByLabel("选项来源区域").fill("A2:A3");
  await rule.getByLabel("错误提示").fill("内部校验说明");
  const saved=await sheet.commit(()=>rule.getByText("应用验证").click());
  expect(saved.metadata.dataValidations[0].kind).toEqual({type:"listRange",value:"=A2:A3"});
  expect((await request.put(url+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  expect((await request.patch(url+"/spreadsheet-protections",{data:{
    expectedRevision:3,expectedVersion:0,enabled:true,wholeRow:true,
    sheetId:"sheet-1",column:0,assignments:[{row:0,userId:"writer"}],
  }})).ok()).toBeTruthy();
  const snapshot=await request.get(url+"/snapshot",{headers:sheetHeaders("writer")});
  expect(snapshot.ok()).toBeTruthy();
  expect(await snapshot.text()).not.toMatch(/内部选项乙|内部校验说明|A2:A3|listRange/);
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    await peer.goto("/?doc="+sheet.id);
    await expect(peer.locator('[data-cell="0:0"]')).toHaveAttribute("data-access","edit");
    await expect(peer.locator('[data-cell="1:0"]')).toHaveAttribute("data-access","hidden");
    await expect(peer.getByRole("button",{name:"展开 A1 下拉选项"})).toHaveCount(0);
  } finally {await peer.close();}
});
