import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import { randomUUID } from "node:crypto";
import { sheetHeaders, sheetSession } from "../support/sheetIdentity.js";

const sheetId = "sheet-1";
const patch = { sheetId, column: 0, enabled: true, wholeRow: true, publicHeader: true, expectedRevision: 2 };
const assignments = [{ row: 1, userId: "writer" }, { row: 2, userId: "second" }];
const grid = (page: Page, row: number, col = 0) => page.locator(`[data-cell="${row}:${col}"]`);
const dialog = (page: Page) => page.getByRole("dialog", { name: "隐私填写" });
async function open(page: Page) {
  await page.getByRole("tab", { name: "协作", exact: true }).click();
  await page.getByRole("toolbar", { name: "协作" }).getByRole("button", { name: "隐私填写", exact: true }).click();
  await dialog(page).getByRole("button", { name: "设置脱敏显示" }).click();
}
async function seed(request: APIRequestContext) {
  const { id } = await (await request.post("/api/artifacts", { data: { kind: "spreadsheet", title: "合成数据尾号核对" } })).json();
  const url = "/api/artifacts/" + id, transactionId = randomUUID();
  const data = [["手机号", "证件号"],["13800000001","00000000000000001X"],["13800000002","00000000000000002X"],["13800000003","00000000000000003X"]];
  const response = await request.post(url + "/transactions", {
    headers: { "If-Match": '"1"', "x-transaction-id": transactionId },
    data: { protocolVersion: 1, transactionId, intentId: randomUUID(), artifactId: id, actorId: "test",
      origin: "local", baseRevision: 1, commands: data.flatMap((values,row) => values.map((value,column) => ({
        typeId: "spreadsheet.setCell", commandId: randomUUID(), payload: { type:"setCell", sheetId,row,column,value }
      }))) }
  });
  expect(response.status(),await response.text()).toBe(200);
  for (const a of assignments) {
    expect((await request.put(url+"/collaborators/"+a.userId,{ data:{ role:"editor" } })).status()).toBe(204);
  }
  const result=await request.patch(url+"/spreadsheet-protections",{data:{...patch,expectedVersion:0,assignments}});
  expect(result.status(),await result.text()).toBe(200);
  return { url, doc: "/?doc="+id };
}

test("名单填写默认隐藏，确认后只显示尾号，更新不覆盖草稿，恢复完全隐藏不改变分配", async ({page,browser,request})=>{
  const {url,doc}=await seed(request);
  const writer=await browser.newPage(sheetSession("writer"));
  try {
    await Promise.all([writer.goto(doc),page.goto(doc)]);
    await expect(grid(writer,1)).toHaveText("13800000001");
    await expect(grid(writer,2)).toHaveAttribute("data-access","hidden");
    await expect(grid(writer,2)).toHaveText("");
    await grid(writer,1).dblclick();
    const input=writer.locator(".ss-grid__editor");
    await input.fill("等待确认");
    await open(page);
    const d=dialog(page);
    const save=d.getByRole("button",{name:"保存脱敏设置"});
    const confirm=d.getByLabel(/我已核对列号/);
    await expect(save).toBeDisabled();
    await d.getByLabel("第 1 条脱敏列号").fill("A");
    await confirm.check();
    await d.getByRole("button",{name:"添加脱敏列"}).click();
    await expect(confirm).not.toBeChecked();
    await d.getByLabel("第 2 条脱敏列号").fill("A");
    await expect(d.getByRole("alert")).toContainText("同一列");
    await d.getByLabel("第 2 条脱敏列号").fill("B");
    await d.getByLabel("第 2 条脱敏类型").selectOption("identity");
    await confirm.check();
    if (process.env.OO_MASK_EVIDENCE) await d.screenshot({path:process.env.OO_MASK_EVIDENCE+"-setup.png"});
    const preview=writer.waitForResponse(r=>r.url().endsWith("/spreadsheet-privacy-preview") && r.ok());
    await save.click();
    await expect(d).toBeHidden();
    const res=await preview;
    expect(res.headers()["cache-control"]).toContain("no-store");
    expect(await res.json()).toEqual([{row:2,column:0,suffix:"0002"},{row:2,column:1,suffix:"002X"}]);
    await expect(grid(writer,2)).toHaveText("•••• 0002");
    await expect(grid(writer,2,1)).toHaveText("•••• 002X");
    await expect(grid(writer,3)).toHaveText("");
    await expect(grid(writer,2)).toHaveAttribute("data-access","hidden");
    await expect(input).toHaveValue("等待确认");
    await input.press("Escape");
    await grid(writer,2).dblclick();
    await expect(input).toHaveCount(0);
    await expect(writer.locator("body")).not.toContainText("13800000002");
    if (process.env.OO_MASK_EVIDENCE) await writer.screenshot({path:process.env.OO_MASK_EVIDENCE+"-grid.png"});
    const snapshot=await request.get(url+"/snapshot",{headers:sheetHeaders("writer")});
    expect(snapshot.ok()).toBeTruthy();
    expect(await snapshot.text()).not.toMatch(/13800000002|00000000000000002X/);
    await writer.reload();
    await expect(grid(writer,2,1)).toHaveText("•••• 002X");
    await open(page);
    await d.getByRole("button",{name:"移除第 2 条脱敏规则"}).click();
    await d.getByRole("button",{name:"移除第 1 条脱敏规则"}).click();
    await d.getByRole("button",{name:"恢复完全隐藏"}).click();
    await expect(d).toBeHidden();
    await expect(grid(writer,2)).toHaveText("");
    await expect(grid(writer,2,1)).toHaveText("");
    await expect(grid(writer,1)).toHaveText("13800000001");
    const policy=await (await request.get(url+"/spreadsheet-protections")).json();
    expect(policy.privateColumns[0].assignments).toEqual(assignments);
    expect(policy.privateColumns[0].maskRules).toBeUndefined();
    expect((await (await request.get(url)).json()).version).toBe(2);
  } finally { await writer.close(); await request.delete(url); }
});

test("旧窗口不能覆盖脱敏规则，名单撤权清除尾号，窄屏可操作", async ({page,browser,request})=>{
  const {url,doc}=await seed(request);
  const writer=await browser.newPage(sheetSession("writer"));
  const update=async(data:unknown)=>{
    const res=await request.patch(url+"/spreadsheet-protections",{data});
    expect(res.status(),await res.text()).toBe(200);
  };
  try {
    await Promise.all([writer.goto(doc),page.goto(doc)]);
    await open(page);
    await page.setViewportSize({width:390,height:740});
    const d=dialog(page);
    await d.getByLabel(/我已核对列号/).check();
    if (process.env.OO_MASK_EVIDENCE) await d.screenshot({path:process.env.OO_MASK_EVIDENCE+"-390.png"});
    await update({...patch,expectedVersion:1,maskRules:[{column:1,kind:"identity"}]});
    await expect(grid(writer,2,1)).toHaveText("•••• 002X");
    await d.getByRole("button",{name:"保存脱敏设置"}).click();
    await expect(d.getByRole("alert")).toContainText("已更新");
    await expect(grid(writer,2)).toHaveText("");
    await update({...patch,expectedVersion:2,assignments:[assignments[1]]});
    await expect(writer.getByText("尚未分配填写行")).toBeVisible();
    await expect(grid(writer,2,1)).toHaveText("");
    await expect(grid(writer,1)).toHaveText("");
    await writer.reload();
    await expect(grid(writer,2,1)).toHaveText("");
    const hints=await request.post(url+"/spreadsheet-privacy-preview",{headers:sheetHeaders("writer"),
      data:{sheetId,rows:[1,2],expectedVersion:3,expectedRevision:2}});
    expect(await hints.json()).toEqual([]);
  } finally { await writer.close(); await request.delete(url); }
});

test("收集答卷仅问题列可显示末四位，提交时间和填写账号保持不可见",async ({page,browser,request})=>{
  const {id} = await (await request.post("/api/artifacts",{data:{kind:"spreadsheet",title:"虚构报名"}})).json();
  const url="/api/artifacts/"+id;
  const writer=await browser.newPage(sheetSession("writer"));
  const headers=(user:string)=>({...sheetHeaders(user),"x-transaction-id":randomUUID(),"if-match":'"1"'});
  try {
    const result=await request.put(url+"/collection",{headers:headers("dev-user"),data:{
      type:"save",version:0,access:{published:true,allowed:["writer","second"],once:true,deadline:null},
      form:{title:"报名",description:"虚构数据",closing:"收到",questions:[
        {title:"联系号码",kind:"text",required:true,options:[],min:0,max:1},
      ]},
    }});
    expect(result.status(),await result.text()).toBe(200);
    const {current}=await result.json();
    const answer=async (who:string, value:string)=>{
      const sent=await request.post("/api/artifacts/collections/"+current.id,{headers:headers(who),data:{answers:[[value]]}});
      expect(sent.status(),await sent.text()).toBe(204);
    };
    await answer("writer","13800000001");
    await answer("second","13800000002");
    const toggle=await request.patch(url+"/spreadsheet-protections",{data:{...patch, sheetId:current.sheetId, expectedVersion:0,expectedRevision:4}});
    expect(toggle.status(),await toggle.text()).toBe(200);
    expect((await request.put(url+"/collaborators/writer",{data:{role:"editor"}})).status()).toBe(204);
    await Promise.all([page.goto("/?doc="+id),writer.goto("/?doc="+id)]);
    for(const p of [page,writer]) await p.getByText("收集结果",{exact:true}).click();
    await expect(grid(writer,1,2)).toHaveText("13800000001");
    await expect(grid(writer,2,2)).toHaveText("");
    await open(page);
    const d=dialog(page);
    const col=d.getByLabel("第 1 条脱敏列号");
    await expect(col).toHaveValue("C");
    await col.fill("B");
    await expect(d.getByRole("alert")).toContainText("填写账号不可设置尾号");
    await col.fill("C");
    await d.getByLabel(/我已核对列号/).check();
    await d.getByRole("button",{name:"保存脱敏设置"}).click();
    await expect(d).toBeHidden();
    await expect(grid(writer,2,2)).toHaveText("•••• 0002",{timeout:15000});
    // Reload also exercises the server policy on a fresh session.
    await writer.reload();
    await writer.getByText("收集结果",{exact:true}).click();
    await expect(grid(writer,2,2)).toHaveText("•••• 0002");
    for(const column of [0,1]){
      await expect(grid(writer,2,column)).toHaveText("");
      await expect(grid(writer,2,column)).toHaveAttribute("data-access","hidden");
    }
    await expect(grid(writer,1,2)).toHaveAttribute("data-access","view");
  } finally { await writer.close(); await request.delete(url); }
});

test("在空行填写后本人可见其他行尾号，对方更正号码后只展示最新末四位",async ({browser,request})=>{
  const {id}=await (await request.post("/api/artifacts",{data:{kind:"spreadsheet",title:"空行认领"}})).json();
  const url="/api/artifacts/"+id;
  const writer=await browser.newPage(sheetSession("writer"));
  const other=await browser.newPage(sheetSession("second"));
  try {
    for (const name of ["writer","second"]) {
      expect((await request.put(url+"/collaborators/"+name,{data:{role:"editor"}})).status()).toBe(204);
    }
    for(const data of [{expectedVersion:0},{expectedVersion:1,maskRules:[{column:0,kind:"mobile"}]}]){
      const res=await request.patch(url+"/spreadsheet-protections",{data:{...patch,expectedRevision:1,...data}});
      expect(res.status(),await res.text()).toBe(200);
    }
    const write=async(p:Page,row:number,value:string)=>{
      await grid(p,row).dblclick();
      const edit=p.locator(".ss-grid__editor");
      await edit.fill(value);
      await edit.press("Enter");
      await expect(grid(p,row)).toHaveText(value);
    };
    await writer.goto("/?doc="+id);
    await write(writer,1,"13800000001");
    await other.goto("/?doc="+id);
    await expect(grid(other,1)).toHaveAttribute("data-access","hidden");
    await expect(grid(other,1)).toHaveText("");
    await write(other,2,"13800000002");
    await expect(grid(other,1)).toHaveText("•••• 0001",{timeout:15000});
    await expect(grid(writer,2)).toHaveText("•••• 0002",{timeout:15000});
    await write(writer,1,"13800000009");
    await expect(grid(other,1)).toHaveText("•••• 0009",{timeout:15000});
    await write(writer,1,"格式不匹配");
    await expect(grid(other,1)).toHaveText("",{timeout:15000});
    await expect(grid(other,1)).toHaveAttribute("data-access","hidden");
  } finally { await writer.close(); await other.close(); await request.delete(url); }
});
