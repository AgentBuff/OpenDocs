import { sheetSession } from "../support/sheetIdentity.js";
import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import { randomUUID } from "node:crypto";
const api = "/api/artifacts";
const sheetId = "sheet-1";
const root = (id: string) => api + "/" + id;
const value = (row: number, column: number, v: unknown) => ({ type: "setCell", sheetId, row, column, value: v });
async function save(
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
async function create(request: APIRequestContext, title: string) {
  const response = await request.post(api, { data: { kind: "spreadsheet", title } });
  expect(response.ok()).toBe(true);
  const id: string = (await response.json()).id;
  ids.push(id);
  return id;
}
test.afterEach(async ({ request }) => {
  for (const id of ids.splice(0)) await request.delete(root(id));
});

import { readArtifactRevision } from "../support/fixtures.js";
const cell = (page: Page, row: number) => page.locator('[data-cell="'+row+':0"]');
const button = (page: Page, name: string) => page.getByRole("button",{ name, exact:true });
async function startPersonal(page: Page) {
  const direct = button(page, "个人筛选");
  const dataTab = page.getByRole("tab", { name: "数据", exact: true });
  await expect(direct.or(dataTab).first()).toBeVisible();
  if (await direct.isVisible()) {
    await direct.click();
    return;
  }
  await dataTab.click();
  await page.getByRole("toolbar", { name: "数据", exact: true }).getByRole("button", { name: "筛选视图", exact: true }).click();
  await page.getByRole("menuitem", { name: "开启个人筛选", exact: true }).click();
}
const data = [value(0,0,"部门"), value(1,0,"运营"), value(2,0,"研发"), value(3,0,"研发")];
const shared = { type:"setAutoFilter", sheetId, range:{startRow:0,startColumn:0,endRow:3,endColumn:0} };
async function menu(page: Page) {
  await button(page,"筛选 A 列").click();
  const dialog = page.getByRole("dialog",{name:"筛选 A 列"});
  await expect(dialog.getByLabel(/全选/)).toBeVisible();
  return dialog;
}

test("个人筛选跟随协作更新，显式发布才改变其他编辑者的视图，保留正在输入的行", async ({ request, page, browser }) => {
  const id = await create(request,"多人筛选");
  await save(request,id,1,[...data,shared]);
  expect((await request.put(root(id)+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  const peer = await browser.newPage(sheetSession("writer"));
  try {
    await Promise.all([page.goto("/?doc="+id),peer.goto("/?doc="+id)]);
    await expect(cell(peer,1)).toContainText("运营");
    const panel = await menu(page);
    const share = panel.getByLabel("筛选对所有人可见");
    await expect(share).toBeChecked();
    await share.uncheck();
    await expect(panel.getByText("↑ 升序排列")).toHaveCount(0);
    await expect(panel.getByText("↑ 个人升序")).toBeEnabled();
    await panel.getByLabel("运营").uncheck();
    await panel.getByText("确定").click();
    await expect(cell(page,1)).toHaveCount(0);
    await expect(cell(peer,1)).toContainText("运营");
    expect(await readArtifactRevision(request,id)).toBe(2);
    await cell(page,0).click({position:{x:12,y:12}});
    await page.keyboard.press("ArrowDown");
    await expect(cell(page,2)).toHaveClass(/is-selected/);
    await cell(peer,1).dblclick();
    await peer.locator(".ss-grid__editor").fill("研发");
    await peer.keyboard.press("Enter");
    await expect(cell(page,1)).toContainText("研发");
    await cell(peer,2).dblclick();
    await peer.locator(".ss-grid__editor").fill("运营");
    await peer.keyboard.press("Enter");
    await expect(cell(page,2)).toHaveCount(0);
    await cell(peer,2).dblclick();
    await peer.locator(".ss-grid__editor").fill("尚未提交的新部门");
    await menu(page);
    await share.check();
    await panel.getByText("确定").click();
    await expect.poll(() => readArtifactRevision(request,id)).toBe(5);
    await expect(button(page,"退出个人筛选")).toHaveCount(0);
    await expect(peer.locator(".ss-grid__editor")).toHaveValue("尚未提交的新部门");
    await peer.keyboard.press("Escape");
    await expect(cell(peer,2)).toHaveCount(0);
    await menu(peer);
    await peer.getByRole("dialog",{name:"筛选 A 列"}).getByText("清除筛选").click();
    await expect(cell(page,2)).toContainText("运营");
  } finally { await peer.close(); }
});

test("只读成员可单独筛选，不发布条件，退出恢复原表", async ({ request, page, browser }) => {
  const id = await create(request,"只读筛选");
  await save(request,id,1,data);
  expect((await request.put(root(id)+"/collaborators/reader",{data:{role:"viewer"}})).ok()).toBeTruthy();
  const peer = await browser.newPage(sheetSession("reader"));
  try {
    await Promise.all([page.goto("/?doc="+id),peer.goto("/?doc="+id)]);
    await button(peer,"个人筛选").click();
    const panel = await menu(peer);
    await expect(panel.getByLabel("筛选对所有人可见")).toBeDisabled();
    await panel.getByLabel("研发").uncheck();
    await panel.getByText("确定").click();
    await expect(cell(peer,2)).toHaveCount(0);
    await expect(cell(page,2)).toContainText("研发");
    await button(peer,"退出个人筛选").click();
    await expect(cell(peer,2)).toContainText("研发");
    await expect(button(peer,"筛选 A 列")).toHaveCount(0);
    expect(await readArtifactRevision(request,id)).toBe(2);
  } finally { await peer.close(); }
});

test("第 6001 行公式结果可筛选，压缩空白行并保持原始地址", async ({ request, page }) => {
  const id = await create(request,"远端公式筛选");
  await save(request,id,1,[...data,{...value(6000,0,null),formula:"=123+4"}]);
  await page.goto("/?doc="+id);
  await startPersonal(page);
  const panel = await menu(page);
  await expect(panel.getByText("（空白）")).toBeVisible();
  await panel.getByLabel(/全选/).uncheck();
  await panel.getByLabel("127").check();
  await panel.getByText("确定").click();
  await expect(cell(page,6000)).toContainText("127");
  const head = (await cell(page,0).boundingBox())!;
  expect((await cell(page,6000).boundingBox())!.y).toBeCloseTo(head.y+head.height,0);
  await button(page,"退出个人筛选").click();
  await expect(cell(page,1)).toContainText("运营");
  expect(await readArtifactRevision(request,id)).toBe(2);
});

test("跨筛选行复制只包含可见值，删除不改写中间行", async ({ request, page, context, baseURL }) => {
  const id = await create(request,"筛选复制");
  await save(request,id,1,[...data,value(1,1,"甲"),value(2,1,"中间行"),{...value(3,1,null),formula:"=10+5"},value(0,1,"结果")]);
  await context.grantPermissions(["clipboard-read","clipboard-write"],{origin:baseURL});
  await page.goto("/?doc="+id);
  await startPersonal(page);
  await button(page,"筛选 B 列").click();
  const panel = page.getByRole("dialog",{name:"筛选 B 列"});
  await panel.getByLabel("中间行").uncheck();
  await panel.getByText("确定").click();
  await expect(cell(page,2)).toHaveCount(0);
  await page.locator('[data-cell="1:1"]').dragTo(page.locator('[data-cell="3:1"]'));
  await page.keyboard.press("Control+C");
  await expect.poll(()=>page.evaluate(()=>navigator.clipboard.readText())).toBe("甲\n15");
  await page.keyboard.press("Delete");
  await expect(page.getByText(/目标区域跨过已筛掉的行/)).toBeVisible();
  await button(page,"退出个人筛选").click();
  await expect(page.locator('[data-cell="2:1"]')).toContainText("中间行");
  expect(await readArtifactRevision(request,id)).toBe(2);
});

test("个人筛选期间共享条件已变更，旧视图不能覆盖新条件", async ({request,page,browser}) => {
  const id = await create(request,"筛选更新冲突");
  await save(request,id,1,[...data,shared]);
  expect((await request.put(root(id)+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  const peer = await browser.newPage(sheetSession("writer"));
  try {
    await Promise.all([page.goto("/?doc="+id),peer.goto("/?doc="+id)]);
    await startPersonal(page);
    const panel = await menu(peer);
    await panel.getByLabel("运营").uncheck();
    await panel.getByText("确定").click();
    await expect(page.getByText("共享筛选已变更，退出后查看")).toBeVisible();
    await expect(cell(page,1)).toContainText("运营");
    await expect((await menu(page)).getByLabel("筛选对所有人可见")).toBeDisabled();
    await page.keyboard.press("Escape");
    await button(page,"退出个人筛选").click();
    await expect(cell(page,1)).toHaveCount(0);
    expect(await readArtifactRevision(request,id)).toBe(3);
  } finally { await peer.close(); }
});

const saved = (p:Page)=>p.getByRole("dialog",{name:"我的筛选视图"});
async function openViews(p:Page) {
  const direct = button(p, "我的筛选视图");
  const dataTab = p.getByRole("tab", { name: "数据", exact: true });
  await expect(direct.or(dataTab).first()).toBeVisible();
  if (await direct.isVisible()) {
    await direct.click();
  } else {
    await dataTab.click();
    await p.getByRole("toolbar", { name: "数据", exact: true }).getByRole("button", { name: "筛选视图", exact: true }).click();
    await p.getByRole("menuitem", { name: "我的筛选视图…", exact: true }).click();
  }
  await expect(saved(p).getByRole("button",{name:"刷新列表",exact:true})).toBeEnabled();
  return saved(p);
}
async function createView(p:Page,name:string) {
  const dialog=await openViews(p);
  await dialog.getByText("保存为新视图").click();
  await dialog.getByLabel("视图名称").fill(name);
  await dialog.getByText("确认保存").click();
  await expect(dialog.getByRole("listitem",{name})).toBeVisible();
}
test("只读成员跨设备打开个人视图，改名和删除均不影响工作簿或其他账号",async({page,request,browser})=>{
  const id=await create(request,"跨设备个人筛选");
  await save(request,id,1,[...data,shared]);
  expect((await request.put(root(id)+"/collaborators/reader",{data:{role:"viewer"}})).ok()).toBeTruthy();
  const first=await browser.newPage(sheetSession("reader"));
  const second=await browser.newPage(sheetSession("reader"));
  try {
    await Promise.all([page,first,second].map(p=>p.goto("/?doc="+id)));
    const panel=await menu(first);
    await panel.getByLabel("运营").uncheck();
    await panel.getByText("确定").click();
    await expect(cell(first,1)).toHaveCount(0);
    await createView(first,"我的研发部门");
    await expect(cell(second,1)).toContainText("运营");
    await expect(cell(page,1)).toContainText("运营");
    const list=await openViews(second);
    const view=list.getByRole("listitem",{name:"我的研发部门"});
    await view.getByText("打开").click();
    await expect(cell(second,1)).toHaveCount(0);
    await expect(cell(second,2)).toContainText("研发");
    await page.getByRole("tab",{name:"数据",exact:true}).click();
    const empty=await openViews(page);
    await expect(empty).toContainText("还没有保存的视图");
    await expect(empty).not.toContainText("我的研发部门");
    await openViews(second);
    await view.getByText("重命名").click();
    await list.getByLabel("视图名称").fill("改名研发");
    await list.getByText("确认重命名").click();
    await expect(list.getByRole("listitem",{name:"改名研发"})).toBeVisible();
    // The original device must not delete or reopen an obsolete version.
    await saved(first).getByText("删除",{exact:true}).click();
    await saved(first).getByText("确认删除").click();
    await expect(saved(first).getByRole("alert")).toContainText("其他窗口");
    await saved(first).getByRole("button",{name:"刷新列表",exact:true}).click();
    await expect(saved(first).getByRole("listitem",{name:"改名研发"})).toBeVisible();
    await second.reload();
    await expect(cell(second,1)).toContainText("运营");
    await openViews(second);
    await list.getByText("删除",{exact:true}).click();
    await list.getByText("确认删除").click();
    await expect(list).toContainText("还没有保存的视图");
    expect(await readArtifactRevision(request,id)).toBe(2);
  } finally {await first.close();await second.close();}
});

test("保存视图跟随整行整列插入，原筛选列删除后不误筛相邻列",async({page,request})=>{
  const id=await create(request,"跟随列移动");
  await save(request,id,1,[...data,value(0,1,"编号"), value(1,1,"甲"), value(2,1,"乙"),shared]);
  await page.goto("/?doc="+id);
  const panel=await menu(page);
  await panel.getByLabel("筛选对所有人可见").uncheck();
  await panel.getByLabel("运营").uncheck();
  await panel.getByText("确定").click();
  await createView(page,"筛研发");
  await saved(page).getByLabel("关闭筛选视图").click();
  await button(page,"退出个人筛选").click();
  await save(request,id,2,[{type:"insertRows",sheetId,at:0,count:1},{type:"insertColumns",sheetId,at:0,count:1}]);
  await page.reload();
  await page.getByRole("tab",{name:"数据",exact:true}).click();
  const dialog=await openViews(page);
  const preset=dialog.getByRole("listitem",{name:"筛研发"});
  await expect(preset).toContainText("B2:B5");
  await preset.getByText("打开").click();
  await expect(cell(page,2)).toHaveCount(0);
  await expect(page.locator('[data-cell="3:1"]')).toHaveText("研发");
  await openViews(page);
  await preset.getByText("更新",{exact:true}).click();
  await dialog.getByText("确认更新").click();
  await expect(dialog.getByRole("status")).toContainText("已更新");
  await save(request,id,3,[{type:"setAutoFilter",range:null,sheetId},{type:"deleteColumns",sheetId,at:1,count:1}]);
  await page.reload();
  await page.getByRole("tab",{name:"数据",exact:true}).click();
  await openViews(page);
  await expect(preset).toContainText("原区域已变更");
  await expect(preset.getByText("打开")).toBeDisabled();
  await expect(page.locator('[data-cell="2:1"]')).toHaveText("甲");
});

test("开启隐私填写后关闭其他账号的已存视图面板，旧会话不能再获取条件",async({page,request,browser})=>{
  const id=await create(request,"视图授权");
  await save(request,id,1,[...data,shared]);
  expect((await request.put(root(id)+"/collaborators/writer",{data:{role:"viewer"}})).ok()).toBeTruthy();
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    await peer.goto("/?doc="+id);
    const panel=await menu(peer);
    await panel.getByLabel("研发").uncheck();
    await panel.getByText("确定").click();
    await createView(peer,"局部条件");
    const response=await request.patch(root(id)+"/spreadsheet-protections",{data:{
      sheetId,column:0,expectedRevision:2,expectedVersion:0,enabled:true,wholeRow:true,assignments:[],
    }});
    expect(response.ok()).toBeTruthy();
    await expect(saved(peer)).toHaveCount(0);
    await expect(peer.locator('[data-cell="1:0"]')).toHaveAttribute("data-access","hidden");
    await expect(button(peer,"我的筛选视图")).toHaveCount(0);
    await expect(peer.getByText("局部条件")).toHaveCount(0);
  } finally {await peer.close();}
});

test("窄屏查看个人筛选视图，重名时保留输入，退出个人视图后仍显示共享条件",async({page,request})=>{
  const id=await create(request,"窄屏筛选");
  await save(request,id,1,[...data,shared]);
  await page.goto("/?doc="+id);
  const panel=await menu(page);
  await panel.getByLabel("筛选对所有人可见").uncheck();
  await panel.getByLabel("研发").uncheck();
  await panel.getByText("确定").click();
  await createView(page,"运营周报");
  const dialog=saved(page);
  await expect(dialog.getByRole("listitem")).toContainText("当前条件");
  await dialog.getByText("保存为新视图").click();
  await dialog.getByLabel("视图名称").fill("运营周报");
  await dialog.getByText("确认保存").click();
  await expect(dialog.getByRole("alert")).toContainText("名称已使用");
  await expect(dialog.getByLabel("视图名称")).toHaveValue("运营周报");
  await page.keyboard.press("Escape");
  await expect(dialog).toBeVisible();
  for (const width of [1280,390]) {
    await page.setViewportSize({width,height:720});
    await expect.poll(()=>dialog.evaluate(el=>el.scrollWidth<=el.clientWidth)).toBe(true);
    await expect(dialog.getByRole("button",{name:"打开"})).toBeInViewport();
    if(process.env.OO_FILTER_EVIDENCE) await dialog.screenshot({path:process.env.OO_FILTER_EVIDENCE+"-"+width+".png"});
  }
  await page.keyboard.press("Escape");
  await expect(dialog).toHaveCount(0);
  await button(page,"退出个人筛选").click();
  await expect(cell(page,2)).toContainText("研发");
  expect(await readArtifactRevision(request,id)).toBe(2);
});

const scores=[value(0,0,"分数"),value(0,1,"姓名"),value(1,0,30),value(1,1,"甲"),value(2,0,10),value(2,1,"乙"),
  value(3,0,20),value(3,1,"丙"),{...shared,range:{...shared.range,endColumn:1}}];
async function personalAsc(page:Page) {
  const panel=await menu(page);
  const share=panel.getByLabel("筛选对所有人可见");
  if (await share.isChecked()) await share.uncheck();
  await panel.getByText("↑ 个人升序").click();
  await expect(button(page,"清除个人排序")).toBeVisible();
}
async function visualRows(page:Page, rows:number[]) {
  return (await Promise.all(rows.map(async row=>({row,y:(await cell(page,row).boundingBox())?.y ?? Infinity}))))
    .sort((a,b)=>a.y-b.y).map(p=>p.row);
}
const nameCell=(p:Page,r:number)=>p.locator('[data-cell="'+r+':1"]');

test("个人排序保留原行号，键盘和编辑指向实际记录，远端更新重排，不改他人顺序",async({page,request,browser})=>{
  const id=await create(request,"个人顺序");
  await save(request,id,1,[...scores,{type:"setFreezePane",sheetId,rows:1,columns:1}]);
  expect((await request.put(root(id)+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    await Promise.all([page,peer].map(p=>p.goto("/?doc="+id)));
    await personalAsc(page);
    await expect.poll(()=>visualRows(page,[0,1,2,3])).toEqual([0,2,3,1]);
    await expect.poll(()=>visualRows(peer,[0,1,2,3])).toEqual([0,1,2,3]);
    expect(await readArtifactRevision(request,id)).toBe(2);
    await nameCell(page,0).click({position:{x:12,y:10}});
    await page.keyboard.press("ArrowDown");
    await expect(nameCell(page,2)).toHaveClass(/is-selected/);
    await expect(nameCell(page,2)).toHaveText("乙");
    await nameCell(page,2).dblclick();
    await page.locator(".ss-grid__editor").fill("乙完成");
    await page.keyboard.press("Enter");
    await expect(nameCell(peer,2)).toHaveText("乙完成");
    await expect(nameCell(peer,1)).toHaveText("甲");
    await cell(peer,1).dblclick();
    await peer.locator(".ss-grid__editor").fill("5");
    await peer.keyboard.press("Enter");
    await expect.poll(()=>visualRows(page,[0,1,2,3])).toEqual([0,1,2,3]);
    await (await menu(page)).getByText("↓ 个人降序").click();
    await expect.poll(()=>visualRows(page,[0,1,2,3])).toEqual([0,3,2,1]);
    await button(page,"清除个人排序").click();
    await expect.poll(()=>visualRows(page,[0,1,2,3])).toEqual([0,1,2,3]);
    await expect(button(page,"退出个人筛选")).toBeVisible();
    expect(await readArtifactRevision(request,id)).toBe(4);
  } finally {await peer.close();}
});

test("只读成员跨窗口恢复仅含排序的视图，删除排序列后视图失效",async({request,browser})=>{
  const id=await create(request,"个人排序保存");
  await save(request,id,1,scores);
  expect((await request.put(root(id)+"/collaborators/reader",{data:{role:"viewer"}})).ok()).toBeTruthy();
  const first=await browser.newPage(sheetSession("reader")),second=await browser.newPage(sheetSession("reader"));
  try {
    await first.goto("/?doc="+id);
    await personalAsc(first);
    await createView(first,"看分数");
    await second.goto("/?doc="+id);
    const views=await openViews(second);
    const preset=views.getByRole("listitem",{name:"看分数"});
    await expect(preset).toContainText("A 列升序");
    await preset.getByText("打开").click();
    await expect.poll(()=>visualRows(second,[0,1,2,3])).toEqual([0,2,3,1]);
    expect(await readArtifactRevision(request,id)).toBe(2);
    await save(request,id,2,[{type:"insertColumns",sheetId,at:0,count:1}]);
    await second.reload();
    await openViews(second);
    await expect(preset).toContainText("B 列升序");
    await save(request,id,3,[{type:"setAutoFilter",range:null,sheetId},{type:"deleteColumns",sheetId,at:1,count:1}]);
    await second.reload();
    await openViews(second);
    await expect(preset.getByText("打开")).toBeDisabled();
  } finally {await first.close();await second.close();}
});

test("个人排序显示远端公式，跨行复制按显示顺序，批量删除不动原表，预览顺序一致",async({page,context,baseURL,request})=>{
  const id=await create(request,"个人排序公式");
  await save(request,id,1,[...scores.slice(0,-1),{...value(6000,0,null),formula:"=2+3"},value(6000,1,"丁"),
    {...shared,range:{...shared.range,endColumn:1,endRow:6000}}]);
  await context.grantPermissions(["clipboard-read","clipboard-write"],{origin:baseURL});
  await page.goto("/?doc="+id);
  await personalAsc(page);
  await expect(cell(page,6000)).toHaveText("5");
  await expect.poll(()=>visualRows(page,[0,6000,2,3])).toEqual([0,6000,2,3]);
  await expect(cell(page,1)).toHaveCount(0);
  await cell(page,6000).click();
  await nameCell(page,3).click({modifiers:["Shift"]});
  await page.keyboard.press("Control+C");
  await expect.poll(()=>page.evaluate(()=>navigator.clipboard.readText())).toBe("5\t丁\n10\t乙\n20\t丙");
  await page.keyboard.press("Delete");
  expect(await readArtifactRevision(request,id)).toBe(2);
  await page.locator(".ssr__homebar").getByRole("button",{name:"打印",exact:true}).click();
  const preview=page.getByRole("dialog",{name:"打印预览"});
  await expect(preview.locator(".ss-print__sample")).toContainText(/丁.*乙.*丙/);
  await page.keyboard.press("Escape");
  await button(page,"退出个人筛选").click();
  await expect(cell(page,1)).toHaveText("30");
});

test("个人排序同时应用本次勾选的筛选条件，清除顺序仍保留条件，发布不移动记录",async({page,request,browser})=>{
  const id=await create(request,"排序结合筛选");
  await save(request,id,1,scores);
  expect((await request.put(root(id)+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    await Promise.all([page,peer].map(p=>p.goto("/?doc="+id)));
    await expect(cell(peer,3)).toHaveText("20");
    const panel=await menu(page);
    await panel.getByLabel("筛选对所有人可见").uncheck();
    await panel.getByRole("checkbox",{name:"20",exact:true}).uncheck();
    await panel.getByText("↑ 个人升序").click();
    await expect(cell(page,3)).toHaveCount(0);
    await expect.poll(()=>visualRows(page,[0,1,2])).toEqual([0,2,1]);
    await button(page,"清除个人排序").click();
    await expect(cell(page,3)).toHaveCount(0);
    await expect.poll(()=>visualRows(page,[0,1,2])).toEqual([0,1,2]);
    await personalAsc(page);
    await expect.poll(()=>visualRows(page,[0,1,2])).toEqual([0,2,1]);
    expect(await readArtifactRevision(request,id)).toBe(2);
    await menu(page);
    await panel.getByLabel("筛选对所有人可见").check();
    await panel.getByText("确定").click();
    await expect(button(page,"退出个人筛选")).toHaveCount(0);
    await expect(cell(page,3)).toHaveCount(0);
    await expect.poll(()=>visualRows(page,[0,1,2])).toEqual([0,1,2]);
    await expect.poll(()=>readArtifactRevision(request,id)).toBe(3);
    await expect(cell(peer,3)).toHaveCount(0);
    await expect(cell(peer,1)).toHaveText("30");
    await expect(cell(peer,2)).toHaveText("10");
    await expect.poll(()=>visualRows(peer,[0,1,2])).toEqual([0,1,2]);
    const snapshot=(await (await request.get(root(id)+"/snapshot")).json()).artifact;
    expect(snapshot.revision).toBe(3);
    expect(snapshot.payload.data.sheets[0].metadata.autoFilter).not.toHaveProperty("sort");
    expect(snapshot.payload.data.sheets[0].cells).toContainEqual(expect.objectContaining({row:1,column:0,value:30}));
  } finally {await peer.close();}
});

test("开启整行隐私，已打开的个人排序停止显示其他人的行，表头不能继续排序",async({page,request,browser})=>{
  const id=await create(request,"排序和名单");
  await save(request,id,1,scores);
  expect((await request.put(root(id)+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    await Promise.all([page,peer].map(p=>p.goto("/?doc="+id)));
    await personalAsc(peer);
    await expect.poll(()=>visualRows(peer,[0,1,2,3])).toEqual([0,2,3,1]);
    const response=await request.patch(root(id)+"/spreadsheet-protections",{data:{
      sheetId,column:0,expectedRevision:2,expectedVersion:0,enabled:true,wholeRow:true,publicHeader:true,
      assignments:[{row:1,userId:"writer"}],
    }});
    expect(response.status(),await response.text()).toBe(200);
    await expect(nameCell(peer,2)).toHaveAttribute("data-access","hidden");
    await expect(nameCell(peer,2)).toHaveText("");
    await expect(nameCell(peer,1)).toHaveText("甲");
    await expect.poll(()=>visualRows(peer,[0,1,2,3])).toEqual([0,1,2,3]);
    await expect(button(peer,"我的筛选视图")).toHaveCount(0);
    for (const p of [peer,page]) {
      if (!(await button(p,"筛选 A 列").count())) {
        await startPersonal(p);
      }
      const panel=await menu(p);
      await expect(panel.getByText(/个人升序|升序排列/)).toHaveCount(0);
      await p.keyboard.press("Escape");
    }
    expect(await readArtifactRevision(request,id)).toBe(2);
  } finally {await peer.close();}
});

async function personalLevels(page:Page) {
  const panel=await menu(page);
  const share=panel.getByLabel("筛选对所有人可见");
  if (await share.isChecked()) await share.uncheck();
  await panel.getByRole("button",{name:"个人多级排序…"}).click();
  const dialog=page.getByRole("dialog",{name:"个人多级排序"});
  await expect(dialog).toBeVisible();
  return dialog;
}

const priorities=[
  value(0,0,"优先级"),value(0,1,"姓名"),value(0,2,"分数"),
  value(1,0,"高"),value(1,1,"张"),value(1,2,60),
  value(2,0,"高"),value(2,1,"李"),{...value(2,2,null),formula:"=30+30"},
  value(3,0,"中"),value(3,1,"陈"),value(3,2,95),
  value(4,0,"高"),value(4,1,"王"),value(4,2,95),
  {...shared,range:{...shared.range,endColumn:2,endRow:4}},
];
async function priorityLevels(page:Page) {
  const dialog=await personalLevels(page);
  await dialog.getByLabel("第1级排序依据").selectOption("custom");
  await dialog.getByRole("button",{name:"优先级",exact:true}).click();
  await dialog.getByText("＋ 添加条件").click();
  await dialog.getByLabel("第2级排序依据").selectOption("pinyin");
  await dialog.getByText("＋ 添加条件").click();
  await dialog.getByLabel("第3级顺序").selectOption("descending");
  await dialog.getByLabel("上移次要关键字 2").click();
  await expect(dialog.getByLabel("第2级顺序")).toHaveValue("descending");
  await expect(dialog.getByLabel("第3级排序依据")).toHaveValue("pinyin");
  await expect(dialog.getByText("＋ 添加条件")).toBeDisabled();
  await dialog.getByText("确定排序").click();
  await expect.poll(()=>visualRows(page,[0,1,2,3,4])).toEqual([0,4,2,1,3]);
  await expect(button(page,"清除个人排序")).toContainText("3 级排序");
}

test("个人多级排序按优先级、公式结果和拼音比较，取消不覆盖，修改仍写回源行",async({page,request,browser})=>{
  const id=await create(request,"个人排序编辑");
  await save(request,id,1,priorities);
  expect((await request.put(root(id)+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    await Promise.all([page,peer].map(p=>p.goto("/?doc="+id)));
    await priorityLevels(page);
    await expect.poll(()=>visualRows(peer,[0,1,2,3,4])).toEqual([0,1,2,3,4]);
    const dialog=await personalLevels(page);
    await expect(dialog.getByLabel("第1级自定义序列")).toHaveValue("高\n中\n低");
    await dialog.getByLabel("删除主要关键字").click();
    await expect(dialog.getByLabel("第1级顺序")).toHaveValue("descending");
    await dialog.getByText("取消").click();
    await expect.poll(()=>visualRows(page,[0,1,2,3,4])).toEqual([0,4,2,1,3]);
    expect(await readArtifactRevision(request,id)).toBe(2);
    await nameCell(page,4).dblclick();
    await page.locator(".ss-grid__editor").fill("王完成");
    await page.keyboard.press("Enter");
    await expect(nameCell(peer,4)).toHaveText("王完成");
    await expect(nameCell(peer,1)).toHaveText("张");
    await expect.poll(()=>readArtifactRevision(request,id)).toBe(3);
    await save(request,id,3,[value(1,2,99)]);
    await expect.poll(()=>visualRows(page,[0,1,2,3,4])).toEqual([0,1,4,2,3]);
    await button(page,"清除个人排序").click();
    await expect.poll(()=>visualRows(page,[0,1,2,3,4])).toEqual([0,1,2,3,4]);
  } finally {await peer.close();}
});

test("只读个人多级排序跨窗口恢复，插列跟随次关键字，删除次关键字后不可打开",async({request,browser})=>{
  const id=await create(request,"多级排序保存");
  await save(request,id,1,priorities);
  expect((await request.put(root(id)+"/collaborators/reader",{data:{role:"viewer"}})).ok()).toBeTruthy();
  const first=await browser.newPage(sheetSession("reader")),second=await browser.newPage(sheetSession("reader"));
  try {
    await first.goto("/?doc="+id);
    await priorityLevels(first);
    await createView(first,"多列条件");
    await second.goto("/?doc="+id);
    const views=await openViews(second);
    const preset=views.getByRole("listitem",{name:"多列条件"});
    await expect(preset).toContainText("A 列自定义升序 → C 列降序 → B 列拼音升序");
    await preset.getByText("打开").click();
    await expect.poll(()=>visualRows(second,[0,1,2,3,4])).toEqual([0,4,2,1,3]);
    await save(request,id,2,[{type:"insertColumns",sheetId,at:1,count:1}]);
    await second.reload();
    await openViews(second);
    await expect(preset).toContainText("A 列自定义升序 → D 列降序 → C 列拼音升序");
    await preset.getByText("打开").click();
    await expect.poll(()=>visualRows(second,[0,1,2,3,4])).toEqual([0,4,2,1,3]);
    await save(request,id,3,[{type:"setAutoFilter",range:null,sheetId},{type:"deleteColumns",sheetId,at:2,count:1}]);
    await second.reload();
    await openViews(second);
    await expect(preset.getByText("打开")).toBeDisabled();
  } finally {await first.close();await second.close();}
});

test("个人多级排序同时使用颜色和本次勾选的值，小窗口可调整和保存",async({page,request})=>{
  const id=await create(request,"个人颜色");
  const style=(row:number,column:number,style:object)=>({type:"formatRange",sheetId,
    range:{startRow:row,endRow:row,startColumn:column,endColumn:column},style});
  await save(request,id,1,[...priorities,style(2,0,{fill:{background:"#ff3300"}}),style(4,0,{fill:{background:"#ff3300"}}),
    style(2,1,{font:{color:"#0066cc"}})]);
  await page.goto("/?doc="+id);
  const panel=await menu(page);
  await panel.getByLabel("筛选对所有人可见").uncheck();
  await panel.getByRole("checkbox",{name:"中",exact:true}).uncheck();
  await panel.getByRole("button",{name:"个人多级排序…"}).click();
  const dialog=page.getByRole("dialog",{name:"个人多级排序"});
  await dialog.getByLabel("第1级排序依据").selectOption("fillColor");
  await dialog.getByText("＋ 添加条件").click();
  await dialog.getByLabel("第2级排序依据").selectOption("fontColor");
  await dialog.getByLabel("第2级顺序").selectOption("descending");
  await page.setViewportSize({width:360,height:510});
  expect(await dialog.evaluate(el=>el.scrollWidth<=el.clientWidth && el.querySelector("fieldset")!.scrollWidth<=el.querySelector("fieldset")!.clientWidth)).toBe(true);
  await dialog.getByText("确定排序").click();
  await expect(cell(page,3)).toHaveCount(0);
  await expect.poll(()=>visualRows(page,[0,1,2,4])).toEqual([0,4,2,1]);
  await page.setViewportSize({width:1280,height:780});
  await createView(page,"颜色顺序");
  await page.reload();
  await page.getByRole("tab",{name:"数据",exact:true}).click();
  await (await openViews(page)).getByRole("listitem",{name:"颜色顺序"}).getByText("打开").click();
  await expect.poll(()=>visualRows(page,[0,1,2,4])).toEqual([0,4,2,1]);
  await expect(cell(page,3)).toHaveCount(0);
  expect(await readArtifactRevision(request,id)).toBe(2);
});

test("启用名单时关闭个人多级排序对话框，移除他人值且不能继续排列",async({request,browser})=>{
  const id=await create(request,"多级排序遇到整行隐私");
  await save(request,id,1,priorities);
  expect((await request.put(root(id)+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    await peer.goto("/?doc="+id);
    await priorityLevels(peer);
    const dialog=await personalLevels(peer);
    await expect(dialog.getByLabel("第2级顺序")).toHaveValue("descending");
    const response=await request.patch(root(id)+"/spreadsheet-protections",{data:{
      sheetId,column:0,expectedRevision:2,expectedVersion:0,enabled:true,wholeRow:true,publicHeader:true,
      assignments:[{row:2,userId:"writer"}],
    }});
    expect(response.status(),await response.text()).toBe(200);
    await expect(dialog).toHaveCount(0);
    await expect(nameCell(peer,4)).toHaveAttribute("data-access","hidden");
    await expect(nameCell(peer,4)).toHaveText("");
    await expect(nameCell(peer,2)).toHaveText("李");
    await expect.poll(()=>visualRows(peer,[0,1,2,3,4])).toEqual([0,1,2,3,4]);
    await expect(button(peer,"我的筛选视图")).toHaveCount(0);
    await expect(button(peer,"个人多级排序…")).toHaveCount(0);
    expect(await readArtifactRevision(request,id)).toBe(2);
  } finally {await peer.close();}
});

test("个人颜色筛选包含只有底色的空白格，可选无颜色并保留表头",async({page,request})=>{
  const id=await create(request,"颜色筛选");
  const style=(row:number,style:object)=>({type:"formatRange",sheetId,style,
    range:{startRow:row,endRow:row,startColumn:0,endColumn:0}});
  await save(request,id,1,[...data,
    style(0,{fill:{background:"#ff00ff"}}),
    style(1,{fill:{background:"#136b37"}}),
    style(2,{font:{color:"#244cef"}}),
    style(4,{fill:{background:"#136b37"}}),
    {...shared,range:{...shared.range,endRow:4}},
  ]);
  await page.goto("/?doc="+id);
  const cell=(row:number)=>page.locator('[data-cell="'+row+':0"]');
  const panel=page.getByRole("dialog",{name:"筛选 A 列"});
  const open=button(page,"筛选 A 列");
  await open.click();
  await panel.getByLabel("筛选对所有人可见").uncheck();
  await panel.getByRole("tab",{name:"按颜色筛选",exact:true}).click();
  await expect(panel.getByRole("button",{name:"按填充色筛选 #ff00ff"})).toHaveCount(0);
  await panel.getByRole("button",{name:"按填充色筛选 #136b37"}).click();
  await panel.getByText("确定",{exact:true}).click();
  await expect(cell(2)).toHaveCount(0);
  await expect(cell(0)).toContainText("部门");
  await expect(cell(1)).toBeVisible();
  await expect(cell(4)).toBeVisible();
  await open.click();
  await panel.getByRole("button",{name:"按填充色筛选 无填充"}).click();
  await panel.getByText("确定",{exact:true}).click();
  await expect(cell(1)).toHaveCount(0);
  await expect(cell(4)).toHaveCount(0);
  await expect(cell(2)).toBeVisible();
  await open.click();
  await panel.getByRole("button",{name:"按字体色筛选 #244cef"}).click();
  await panel.getByText("确定",{exact:true}).click();
  await expect(cell(3)).toHaveCount(0);
  await expect(cell(2)).toBeVisible();
  await expect(open).toBeVisible();
  expect((await (await request.get(root(id)+"/snapshot")).json()).artifact.revision).toBe(2);
});

test("条件格式筛选计数与共享小计同步，覆盖的底色不重复计入", async({page,request},info)=>{
  const id=await create(request,"按实际颜色筛选");
  const range={startRow:1,endRow:4,startColumn:0,endColumn:0};
  const custom=(name:string,formula:string,style:object)=>({type:"upsertConditionalFormat",sheetId,
    rule:{id:name,range,predicate:{type:"formula",value:formula},style}});
  await save(request,id,1,[value(0,0,"金额"),value(1,0,10),value(2,0,65),value(3,0,80),
    value(4,1,"待补充"),{...value(5,0,null),formula:"=SUBTOTAL(9,A2:A5)"},
    {type:"formatRange",sheetId,range:{...range,startRow:2,endRow:2},style:{fill:{background:"#445566"}}},
    custom("red","=A2>=60",{fill:{background:"#ff3300"}}),
    custom("blank","=ISBLANK(A2)",{fill:{background:"#ffaa22"}}),
    custom("text","=A2>=75",{font:{color:"#0066cc"}}),
    {...shared,range:{...shared.range,endRow:4,endColumn:1}}]);
  await page.goto("/?doc="+id);
  await expect(cell(page,5)).toHaveText("155");
  const panel=await menu(page);
  await panel.getByRole("tab",{name:"按颜色筛选"}).click();
  const pick=(s:string)=>panel.getByRole("button",{name:s,exact:true});
  await expect(pick("按填充色筛选 #ff3300")).toBeVisible();
  await expect(pick("按填充色筛选 #445566")).toHaveCount(0);
  await pick("按填充色筛选 #ffaa22").click();
  await expect(panel).toContainText("匹配 1 行");
  await pick("按填充色筛选 #ff3300").click();
  await expect(panel).toContainText("匹配 2 行");
  await page.screenshot({path:info.outputPath("filter-colors.png")});
  await panel.getByText("确定",{exact:true}).click();
  await expect(cell(page,1)).toHaveCount(0);
  await expect(cell(page,4)).toHaveCount(0);
  await expect(cell(page,5)).toHaveText("145");
  await button(page,"筛选 A 列").click();
  await pick("按字体色筛选 #0066cc").click();
  await panel.getByText("确定",{exact:true}).click();
  await expect(cell(page,5)).toHaveText("80");
  await page.reload();
  await expect(cell(page,2)).toHaveCount(0);
  await expect(cell(page,3)).toHaveText("80");
  await expect(cell(page,5)).toHaveText("80");
  const file=await request.get(root(id)+"/export/xlsx");
  expect(file.ok(),file.statusText()).toBeTruthy();
  const imported=await request.post(api+"/import",{multipart:{mode:"strict",file:{
    name:"按实际颜色筛选.xlsx",mimeType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",buffer:await file.body()
  }}});
  expect(imported.ok(),await imported.text()).toBeTruthy();
  const copy=(await imported.json()).id;
  ids.push(copy);
  await page.goto("/?doc="+copy);
  await expect(cell(page,3)).toHaveCSS("color","rgb(0, 102, 204)");
  await expect(cell(page,2)).toHaveCount(0);
  await expect(cell(page,5)).toHaveText("80");
  await button(page,"筛选 A 列").click();
  await expect(pick("按字体色筛选 #0066cc")).toHaveAttribute("aria-pressed","true");
});

test("个人同列多色排序按条件格式和数值组合，保存后重新打开不改共享顺序",async({page,request})=>{
  const id=await create(request,"个人同列多色");
  const range={startRow:1,endRow:4,startColumn:0,endColumn:0};
  const color=(name:string,n:number,hex:string)=>({type:"upsertConditionalFormat",sheetId,
    rule:{id:name,range,predicate:{type:"formula",value:"=A2>="+n},style:{fill:{background:hex}}}});
  await save(request,id,1,[value(0,0,"分数"),value(1,0,20),value(2,0,91),value(3,0,60),value(4,0,80),
    color("high",80,"#ff3300"),color("mid",50,"#ffcc00"),{...shared,range:{...shared.range,endRow:4}}]);
  await page.goto("/?doc="+id);
  const panel=await menu(page);
  await panel.getByLabel("筛选对所有人可见").uncheck();
  await panel.getByRole("button",{name:"个人多级排序…"}).click();
  const dialog=page.getByRole("dialog",{name:"个人多级排序"});
  await dialog.getByLabel("第1级排序依据").selectOption("fillColor");
  await dialog.getByLabel("第1级选择 #ff3300").click();
  await dialog.getByLabel("第1级追加同列颜色").click();
  await dialog.getByLabel("第2级选择 #ffcc00").click();
  await dialog.getByText("＋ 添加条件").click();
  await dialog.getByText("确定排序").click();
  const order=()=>visualRows(page,[0,1,2,3,4]);
  await expect.poll(order).toEqual([0,4,2,3,1]);
  await createView(page,"按分档排序");
  await page.reload();
  await expect.poll(order).toEqual([0,1,2,3,4]);
  await page.getByRole("tab",{name:"数据",exact:true}).click();
  await (await openViews(page)).getByRole("listitem",{name:"按分档排序"}).getByText("打开").click();
  await expect.poll(order).toEqual([0,4,2,3,1]);
  expect(await readArtifactRevision(request,id)).toBe(2);
});


const iconsRule=(column:number,icons:string,endRow:number,reverse=true)=>({type:"upsertConditionalFormat",sheetId,
  rule:{id:icons,range:{startRow:1,endRow,startColumn:column,endColumn:column},predicate:{type:"iconSet",value:{
    icons,reverse,showValue:true,thresholds:[0,40,80].map(value=>({threshold:{type:"num",value},exclusive:false}))}}}});

test("共享图标筛选匹配反向箭头和无图标，联动小计并严格往返 XLSX",async({page,request},info)=>{
  const id=await create(request,"按实际图标筛选");
  await save(request,id,1,[value(0,0,"得分"),...[10,80,20,50,7].map((v,i)=>value(i+1,0,v)),
    value(6,1,"待补充"),{...value(7,0,null),formula:"=SUBTOTAL(9,A2:A7)"},
    iconsRule(0,"3Arrows",4),{...shared,range:{...shared.range,endRow:6,endColumn:1}}]);
  await page.goto("/?doc="+id);
  await expect(cell(page,7)).toHaveText("167");
  const panel=await menu(page);
  await panel.getByRole("tab",{name:"按图标筛选"}).click();
  const pick=(name:string)=>panel.getByRole("button",{name:"按图标筛选 "+name,exact:true});
  const up="三向箭头 · 向上";
  await pick(up).click();
  await expect(panel).toContainText("匹配 2 行");
  await page.screenshot({path:info.outputPath("icon-filter.png")});
  const apply=()=>panel.getByText("确定",{exact:true}).click();
  await apply();
  await expect(cell(page,2)).toHaveCount(0);
  await expect(cell(page,7)).toHaveText("30");
  for (const [name,sum,file] of [[up,"30","icons"],["无图标","7","no-icons"]] as const) {
    if (name!==up) {
      await button(page,"筛选 A 列").click();
      await pick(name).click();
      await expect(panel).toContainText("匹配 2 行");
      await apply();
      await expect(cell(page,1)).toHaveCount(0);
      await expect(cell(page,6)).toBeVisible();
      await expect(cell(page,7)).toHaveText(sum);
    }
    await expect.poll(()=>readArtifactRevision(request,id)).toBe(name===up ? 3 : 4);
    const download=page.waitForEvent("download");
    await button(page,"导出").click();
    const path=info.outputPath(file+".xlsx");
    await (await download).saveAs(path);
    const buffer=await (await import("node:fs/promises")).readFile(path);
    const imported=await request.post(api+"/import",{multipart:{mode:"strict",file:{
      name:file+".xlsx",mimeType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",buffer
    }}});
    expect(imported.ok(),await imported.text()).toBeTruthy();
    const copy=(await imported.json()).id;
    ids.push(copy);
    await page.goto("/?doc="+copy);
    await expect(cell(page,7)).toHaveText(sum);
    await button(page,"筛选 A 列").click();
    await expect(pick(name)).toHaveAttribute("aria-pressed","true");
    await page.goto("/?doc="+id);
    await expect(cell(page,7)).toHaveText(sum);
  }
});

test("个人图标排序和图标筛选同时保存，重开不改共享顺序和版本",async({page,request})=>{
  const id=await create(request,"按图标的个人视图");
  await save(request,id,1,[value(0,0,"得分"),value(0,1,"状态"),
    ...[90,50,10,80,"缺考"].flatMap((n,i)=>[value(i+1,0,n),value(i+1,1,i===3?10:95)]),
    iconsRule(0,"3Arrows",5),iconsRule(1,"3Flags",5,false),
    {...shared,range:{...shared.range,endRow:5,endColumn:1}}]);
  await page.goto("/?doc="+id);
  const panel=await menu(page);
  await panel.getByLabel("筛选对所有人可见").uncheck();
  await panel.getByRole("button",{name:"个人多级排序…"}).click();
  const dialog=page.getByRole("dialog",{name:"个人多级排序"});
  await dialog.getByLabel("第1级排序依据").selectOption("icon");
  await dialog.getByLabel("第1级选择 无图标").click();
  await dialog.getByLabel("第1级追加同列图标").click();
  await dialog.getByLabel("第2级选择 三向箭头 · 向上").click();
  await dialog.getByText("确定排序").click();
  await expect.poll(()=>visualRows(page,[0,1,2,3,4,5])).toEqual([0,5,3,1,2,4]);
  await button(page,"筛选 B 列").click();
  const filter=page.getByRole("dialog",{name:"筛选 B 列"});
  await filter.getByRole("tab",{name:"按图标筛选"}).click();
  await filter.getByRole("button",{name:"按图标筛选 三色旗帜 · 第 3 级"}).click();
  await filter.getByText("确定",{exact:true}).click();
  await expect(cell(page,4)).toHaveCount(0);
  await createView(page,"图标视图");
  await page.reload();
  await expect.poll(()=>visualRows(page,[0,1,2,3,4,5])).toEqual([0,1,2,3,4,5]);
  await page.getByRole("tab",{name:"数据",exact:true}).click();
  await (await openViews(page)).getByRole("listitem",{name:"图标视图"}).getByText("打开").click();
  await expect(cell(page,4)).toHaveCount(0);
  await expect.poll(()=>visualRows(page,[0,1,2,3,5])).toEqual([0,5,3,1,2]);
  expect(await readArtifactRevision(request,id)).toBe(2);
});

test("图标个人筛选跟随协作者修改，图标暂时消失时保留条件，发布后两端一致",async({page,request,browser})=>{
  test.skip(!process.env.SHEET_TEST_KEY,"需要独立协作者");
  const id=await create(request,"协作图标筛选");
  await save(request,id,1,[value(0,0,"分数"),value(1,0,10),value(2,0,50),value(3,0,90),iconsRule(0,"3Arrows",3),shared]);
  expect((await request.put(root(id)+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    await Promise.all([page.goto("/?doc="+id),peer.goto("/?doc="+id)]);
    const panel=await menu(page);
    const share=panel.getByLabel("筛选对所有人可见");
    await share.uncheck();
    await panel.getByRole("tab",{name:"按图标筛选"}).click();
    const up=panel.getByRole("button",{name:"按图标筛选 三向箭头 · 向上"});
    await up.click();
    const apply=()=>panel.getByText("确定",{exact:true}).click();
    await apply();
    await expect(cell(page,2)).toHaveCount(0);
    await expect(cell(peer,2)).toHaveText("50");
    const change=async(row:number,n:number)=>{
      await cell(peer,row).dblclick();
      await peer.locator(".ss-grid__editor").fill(String(n));
      await peer.keyboard.press("Enter");
    };
    await change(1,75);
    await expect(cell(page,1)).toHaveCount(0);
    await button(page,"筛选 A 列").click();
    await expect(up).toHaveAttribute("aria-pressed","true");
    await expect(panel).toContainText("匹配 0 行");
    await panel.press("Escape");
    await change(3,11);
    await expect(cell(page,3)).toHaveText("11");
    await expect(cell(peer,1)).toHaveText("75");
    expect(await readArtifactRevision(request,id)).toBe(4);
    await button(page,"筛选 A 列").click();
    await expect(up).toHaveAttribute("aria-pressed","true");
    await share.check();
    await apply();
    await expect(cell(peer,1)).toHaveCount(0);
    await expect(cell(peer,2)).toHaveCount(0);
    await expect(cell(peer,3)).toHaveText("11");
    expect(await readArtifactRevision(request,id)).toBe(5);
  } finally {await peer.close();}
});
