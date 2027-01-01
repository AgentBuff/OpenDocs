import { randomUUID } from "node:crypto";
import { expect, test, type APIRequestContext } from "@playwright/test";
import { apiRoot as root } from "../support/fixtures.js";
import { sheetHeaders } from "../support/sheetIdentity.js";

const headers = () => sheetHeaders("dev-user", { apps: ["office","studio"] });
test.skip(!process.env.SHEET_TEST_KEY, "需要隔离的 Office 和 Studio 测试身份");

async function setup(request: APIRequestContext, kind: "document" | "presentation" | "whiteboard") {
  const {id} = await (await request.post(root + "/artifacts", { data: { kind, title: "文字提案权限" } })).json();
  const url = root + "/artifacts/" + id;
  const snapshot = async () => (await (await request.get(url + "/snapshot")).json()).artifact;
  const write = async (commands: { type: string; [k: string]: unknown }[]) => {
    const transactionId = randomUUID();
    const res = await request.post(url + "/transactions", {
      headers: { "x-transaction-id":transactionId, "if-match":'"1"' },
      data: { protocolVersion:1,artifactId:id,baseRevision:1,actorId:"fixture",origin:"local",
        transactionId,intentId:transactionId,commands:commands.map(payload=>({
          commandId:randomUUID(),typeId:kind+"."+payload.type,payload,
        })) },
    });
    expect(res.status(), await res.text()).toBe(200);
  };
  const reserve = async (metadata:Record<string,unknown>) => {
    const issued=await request.post(url+"/agent-context",{headers:headers(),
      data:{title:"测试",selectionText:"原始文字",metadata:{artifactId:id,revision:2,...metadata}}});
    expect(issued.status(),await issued.text()).toBe(200);
    const result = await request.post(root+"/office-context/consume",{headers:headers(),data:await issued.json()});
    expect(result.status(),await result.text()).toBe(200);
    const {requestId}=await result.json();
    const path=root+"/office-context/proposals/"+requestId;
    return {
      requestId,
      offer:(data:unknown)=>request.post(path,{headers:headers(),data}),
      accept:()=>request.post(url+"/agent-proposals/"+requestId+"/accept",{headers:headers()}),
      status:async()=> (await (await request.get(path,{headers:headers()})).json()).status,
      list:async()=> (await (await request.get(url+"/agent-proposals",{headers:headers()})).json()),
    };
  };
  return {url,write,snapshot,reserve,close:()=>request.delete(url)};
}

test("文档改写核对引文与范围，限制额外字段，预览后开启只读会清除原文并阻止写入",async({request})=>{
  const doc=await setup(request,"document");
  try {
    const blockId=(await doc.snapshot()).payload.data.root[0];
    await doc.write([{type:"replaceBlockText",blockId,content:{text:"原始文字未变",runs:[]}}]);
    const range={format:"doc",anchor:"para-1",blockId,paragraphIndex:1,selectionStart:0,selectionEnd:4};
    const mismatch=await doc.reserve({...range,selectionStart:1,selectionEnd:5});
    expect((await mismatch.offer({replacement:"错误目标"})).status()).toBe(400);
    const item=await doc.reserve(range);
    expect(item.requestId).toBeTruthy();
    for (const data of [{notes:"跨类型"},{replacement:"原始文字"},{replacement:"换\n段"},{replacement:"超".repeat(1201)}]) {
      expect((await item.offer(data)).status()).toBe(400);
    }
    expect((await item.offer({replacement:"越界",blockId:"other"})).ok()).toBe(false);
    expect((await item.offer({replacement:"新文字"})).status()).toBe(200);
    expect((await item.list())[0]).toMatchObject({before:"原始文字",after:"新文字",range:{start:0,end:4}});
    const protectedDoc=await request.put(doc.url+"/document-protection",{
      data:{mode:"readOnly",password:"test-password-2027",expectedVersion:0,expectedRevision:2},
    });
    expect(protectedDoc.status(),await protectedDoc.text()).toBe(200);
    expect(await item.list()).toEqual([{id:item.requestId,stale:true}]);
    expect((await item.accept()).status()).toBe(409);
    expect(await item.status()).toBe("pending");
    expect((await doc.snapshot()).revision).toBe(2);
  } finally {await doc.close();}
});

test("演讲者备注只写原页，协作者持有页锁时拦截预览与保存，解锁后并发确认只写一次",async({request})=>{
  const deck=await setup(request,"presentation");
  try {
    await deck.write(["a","b"].map((id,index)=>({type:"createSlide",index,slide:{id,orderKey:id,name:id,notes:"原始文字"}})));
    const selection={format:"deck",slideNumber:2,slideId:"b",anchor:"slide-2"};
    const item=await deck.reserve(selection);
    const data={notes:"发言要点\n项目进度"};
    expect((await item.offer(data)).status()).toBe(200);
    const peer=sheetHeaders("design-01",{apps:["office","studio"]});
    expect((await request.put(deck.url+"/collaborators/design-01",{data:{role:"editor"}})).ok()).toBe(true);
    const lock=deck.url+"/presence/peer-tab/slide-lock";
    expect((await request.put(lock,{headers:peer,data:{slideId:"b"}})).status()).toBe(204);
    const other=await deck.reserve(selection);
    expect((await other.offer(data)).status()).toBe(423);
    expect((await item.accept()).status()).toBe(423);
    expect(await item.status()).toBe("pending");
    expect((await deck.snapshot()).revision).toBe(2);
    expect((await request.delete(lock,{headers:peer})).status()).toBe(204);
    for(const result of await Promise.all([item.accept(),item.accept()])) {
      expect(result.status(),await result.text()).toBe(200);
      expect(await result.json()).toEqual({status:"accepted",revision:3});
    }
    const snapshot=await deck.snapshot();
    expect(snapshot.revision).toBe(3);
    expect(snapshot.payload.data.slides.map((slide:{notes:string})=>slide.notes)).toEqual(["原始文字",data.notes]);
  } finally {await deck.close();}
});

test("白板只改选中且未锁定的单个文本框，锁定便签、多选和非文本对象不会被改写",async({request})=>{
  const board=await setup(request,"whiteboard");
  try {
    await board.write(["text","sticky","shape"].map((name,index)=>({
      type:"addElement",index,element:{id:name,typeId:"whiteboard."+name,attrs:{text:"原始文字",locked:index===1,fontSize:22},
        transform:{x:100*index,y:20,width:90,height:50}},
    })));
    const select=(id:string, selectedIds=[id])=>board.reserve({format:"whiteboard",objectId:id,anchor:"obj-"+id,selectedIds,objectType:"whiteboard.text"});
    expect((await select("text",["text","sticky"])).requestId).toBeUndefined();
    const edit={text:"明天\n验收"};
    expect((await (await select("sticky")).offer(edit)).status()).toBe(403);
    expect((await (await select("shape")).offer(edit)).status()).toBe(400);
    const selected=await select("text");
    expect((await selected.offer({...edit,elementId:"sticky"})).ok()).toBe(false);
    expect((await selected.offer(edit)).status()).toBe(200);
    const before=await board.snapshot();
    expect(before.revision).toBe(2);
    expect((await selected.accept()).status()).toBe(200);
    const after=await board.snapshot();
    expect(after.revision).toBe(3);
    before.payload.data.elements[0].attrs.text=edit.text;
    expect(after.payload.data).toEqual(before.payload.data);
  } finally {await board.close();}
});
