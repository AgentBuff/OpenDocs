import { sheetHeaders } from "../support/sheetIdentity.js";
import { test, expect, type APIRequestContext } from "@playwright/test";
import { randomUUID } from "node:crypto";

const root = "/api/artifacts";
const sheetId = "sheet-1";
type Command = { type:string; [key:string]:unknown };
async function fixture(request:APIRequestContext){
  const created = await request.post(root,{data:{title:"批注剪切",kind:"spreadsheet"}});
  expect(created.ok()).toBeTruthy();
  const {id} = await created.json();
  const url = root + "/" + id;
  const send = (baseRevision:number, commands:Command[], actorId="grid", user?:string) => {
    const transactionId = randomUUID();
    return request.post(url+"/transactions",{
      headers:{"If-Match":'"'+baseRevision+'"',"x-transaction-id":transactionId,...(user?sheetHeaders(user):{})},
      data:{protocolVersion:1,transactionId,artifactId:id,intentId:randomUUID(),origin:"local",actorId,baseRevision,
        commands:commands.map(payload=>({commandId:randomUUID(),typeId:"spreadsheet."+payload.type,payload:{sheetId,...payload}}))},
    });
  };
  const seed = await send(1,[{type:"setCell",row:0,column:0,value:"预算",attrs:{}},{type:"setCell",row:1,column:0,value:0,attrs:{}}]);
  expect(seed.ok(),await seed.text()).toBe(true);
  const add = async (revision:number,row:number,column:number,body:string)=>{
    const threadId=randomUUID();
    const res=await request.post(url+"/reviews",{data:{threadId,messageId:randomUUID(),body,mentions:[],
      anchor:{version:1,sheetId,revision,row,column}}});
    expect(res.status(),await res.text()).toBe(201);
    return threadId;
  };
  const locate = async () => {
    const {threads}=await (await request.get(url+"/reviews")).json();
    return Object.fromEntries(threads.map((t:{threadId:string;anchor:{row:number;column:number}})=>
      [t.threadId,[t.anchor.row,t.anchor.column]]));
  };
  const snapshot=async ()=>(await (await request.get(url+"/snapshot")).json()).artifact;
  return {send,add,locate,snapshot,url,id};
}

test("剪切后一次移动批注，撤销及重做不影响目标已有讨论和剪切后新建的批注",async ({page,request,context,baseURL})=>{
  const {id,url,add,locate,snapshot}=await fixture(request);
  try{
    const moved=await add(2,0,0,"预算讨论"),target=await add(2,2,1,"目标已有");
    await context.grantPermissions(["clipboard-read","clipboard-write"],{origin:baseURL});
    await page.goto("/?doc="+id);
    const cell=(key:string)=>page.locator('[data-cell="'+key+'"]');
    await expect(cell("0:0").getByRole("button",{name:"查看批注 A1"})).toBeVisible();
    const key=async (key:string,version:number)=>{
      const sent=page.waitForResponse(r=>r.url().endsWith("/transactions") && r.request().method()==="POST");
      await page.keyboard.press(key);
      const response=await sent;
      expect(response.ok(), await response.text()).toBeTruthy();
      await expect.poll(async ()=>(await snapshot()).revision).toBe(version);
    };
    await cell("0:0").click();
    await key("ControlOrMeta+x",3);
    const later=await add(3,0,0,"剪切以后新增");
    const at=(r:number,c:number)=>({[moved]:[r,c],[later]:[0,0],[target]:[2,1]});
    expect(await locate()).toEqual(at(0,0));
    await cell("2:1").click();
    await key("ControlOrMeta+v",4);
    expect(await locate()).toEqual(at(2,1));
    await key("ControlOrMeta+z",5);
    expect(await locate()).toEqual(at(0,0));
    await key("ControlOrMeta+Shift+z",6);
    expect(await locate()).toEqual(at(2,1));
    await cell("3:1").click();
    await key("ControlOrMeta+v",7);
    expect(await locate()).toEqual(at(2,1));
    await page.reload();
    await expect(cell("2:1").getByRole("button",{name:"查看批注 B3"})).toHaveAttribute("title","2 条批注");
    expect(JSON.stringify(await snapshot())).not.toContain("预算讨论");
    const notes=await request.get(url+"/export/xlsx?includeComments=true");
    expect(notes.ok()).toBe(true);
    const imported=await request.post(root+"/import",{multipart:{file:{
      name:"剪切复核.xlsx",mimeType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",buffer:await notes.body(),
    }}});
    expect(imported.ok()).toBe(true);
    const copy=root+"/"+(await imported.json()).id;
    try{
      const {threads}=await (await request.get(copy+"/reviews")).json();
      expect(threads).toHaveLength(2);
      const texts=new Map<string,string>(threads.map((t:{anchor:{row:number;column:number};messages:{body:string}[]})=>
        [t.anchor.row+":"+t.anchor.column,t.messages[0].body]));
      expect(texts.get("0:0")).toBe("剪切以后新增");
      expect(texts.get("2:1")).toContain("预算讨论");
      expect(texts.get("2:1")).toContain("目标已有");
    }finally{await request.delete(copy);}
  }finally{await request.delete(url);}
});

test("剪切关联不能跨账号、编辑会话或旧版本重放，多选按区域配对",async({request})=>{
  const {url,send,add,locate,snapshot}=await fixture(request);
  try{
    const first=await add(2,0,0,"甲"),second=await add(2,1,0,"乙");
    const cutId=randomUUID();
    const peer="cut-editor";
    expect((await request.put(url+"/collaborators/"+peer,{data:{role:"editor"}})).ok()).toBe(true);
    const cut=[0,1].map(r=>({type:"clearRange",cutId,range:{startRow:r,endRow:r,startColumn:0,endColumn:0},mode:"contents"}));
    const paste=[0,1].map(r=>({type:"pasteRange",cutId,startRow:4+r,startColumn:2,rowCount:1,columnCount:1,
      sourceOrigin:{row:r,column:0},cells:[{rowOffset:0,columnOffset:0,attrs:{},value:r?0:"预算"}],mode:"all"}));
    const clear=await send(2,cut);
    expect(clear.ok(),await clear.text()).toBe(true);
    expect((await send(3,paste,"grid",peer)).status()).toBe(400);
    expect((await send(3,paste,"other")).status()).toBe(400);
    expect((await send(3,paste.slice().reverse())).status()).toBe(400);
    expect((await send(3,[paste[0]])).status()).toBe(400);
    expect((await snapshot()).revision).toBe(3);
    expect(await locate()).toEqual({[first]:[0,0],[second]:[1,0]});
    const commit=await send(3,paste);
    expect(commit.ok(),await commit.text()).toBe(true);
    expect(await locate()).toEqual({[first]:[4,2],[second]:[5,2]});
    expect((await send(4,paste)).status()).toBe(400);
    expect((await snapshot()).revision).toBe(4);
  }finally{await request.delete(url);}
});
