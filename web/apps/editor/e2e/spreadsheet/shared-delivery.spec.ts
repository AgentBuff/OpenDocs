import { randomUUID } from "node:crypto";
import { expect, test, type APIRequestContext, type Browser, type Page, type TestInfo } from "@playwright/test";
import { sheetHeaders, sheetOrigin, sheetSession } from "../support/sheetIdentity.js";

const dual = !!process.env.OO_TEST_PEER;
const root = "http://127.0.0.1:"+Number(process.env.OO_TEST_PRIMARY ?? 8788)+"/api/artifacts";
const peerOrigin = "http://127.0.0.1:"+(Number(new URL(sheetOrigin).port)+1);
const grid = (page: Page, row: number) => page.locator(`[data-cell="${row}:0"]`);
const input = (page: Page) => page.locator(".ss-grid__editor");
const status = (page: Page) => page.locator(".ss__status-meta").last();
const now = () => Math.round(performance.now());
function distribution(values: number[]) {
  const sorted = [...values].sort((a,b) => a-b);
  const percentile = (p: number) => sorted[Math.ceil(p * sorted.length) - 1];
  return { samples: sorted.length, p50: percentile(.5), p95: percentile(.95), max: sorted.at(-1) };
}

// Historical records belong to the owner. The workers only have access to
// the individually assigned empty rows at the top of the same worksheet.
async function seedHistory(request: APIRequestContext, id:string, firstRow:number, rows:number) {
  let revision=1;
  for (let offset=0;offset<rows;offset+=1000) {
    const rowCount=Math.min(1000,rows-offset);
    const cells=Array.from({length:rowCount*10},(_,i)=>({
      rowOffset:Math.floor(i/10),columnOffset:i%10,value:"历史-"+(offset*10+i),
    }));
    const tx=randomUUID();
    const result=await request.post(root+"/"+id+"/transactions",{
      headers:{"if-match":'"'+revision+'"',"x-transaction-id":tx},
      data:{protocolVersion:1,transactionId:tx,intentId:randomUUID(),artifactId:id,actorId:"dev-user",origin:"local",
        baseRevision:revision,commands:[{commandId:randomUUID(),typeId:"spreadsheet.pasteRange",
          payload:{type:"pasteRange",sheetId:"sheet-1",startRow:firstRow+offset,startColumn:0,rowCount,columnCount:10,cells,mode:"all"}}]},
    });
    if(!result.ok()) throw new Error("预填失败 "+result.status()+" "+(await result.text()).slice(0,180));
    expect((await result.json()).revision).toBe(++revision);
    await result.dispose();
  }
  return revision;
}

async function workbook(browser: Browser, request: APIRequestContext, count: number, privateRows: boolean, historyRows=0) {
  const { id } = await (await request.post(root, { data: { kind: "spreadsheet", title: "协作传输验收" } })).json();
  const url = root + "/" + id;
  const tx = "**/artifacts/" + id + "/transactions";
  const pages: Page[] = [];
  const streams = Array<number>(count).fill(0);
  const assignments = Array.from({ length: count }, (_, row) => ({ row, userId: "roster-worker-" + row }));
  const close = async () => {
    await Promise.all(pages.map(p => p.close()));
    await request.delete(url);
  };
  try {
    const initial=await seedHistory(request,id,count,historyRows);
    for (const {userId} of assignments) {
      expect((await request.put(url + "/collaborators/" + userId, {data: {role: "editor"}})).status()).toBe(204);
    }
    if (privateRows) {
      const policy = await request.patch(url + "/spreadsheet-protections", {data: {
        sheetId: "sheet-1", column: 0, wholeRow: true, enabled: true, expectedVersion: 0, expectedRevision: initial, assignments
      }});
      expect(policy.status()).toBe(200);
    }
    for (const {row,userId} of assignments) {
      const session = sheetSession(userId);
      const origin = dual && row%2 ? peerOrigin : sheetOrigin;
      session.storageState.origins[0].origin = origin;
      pages.push(await browser.newPage({...session,baseURL:origin}));
    }
    await Promise.all(pages.map(async (page,i) => {
      page.on("request", req => { if (req.url().includes("/artifacts/"+id+"/event-stream?")) streams[i]++; });
      await page.goto("/?doc=" + id);
      await expect(status(page)).toHaveText("revision "+initial, {timeout: 30000});
    }));
    const snapshot = async (row?: number) => {
      const headers = row === undefined ? {} : sheetHeaders(assignments[row].userId);
      const reply = await request.get(url + "/snapshot", {headers});
      expect(reply.ok()).toBeTruthy();
      const {artifact} = await reply.json();
      await reply.dispose();
      return {revision: artifact.revision as number, cells: artifact.payload.data.sheets[0].cells as {row:number;column:number;value:string}[]};
    };
    return {id, url, tx, pages, snapshot, close, streams, initial};
  } catch (error) { await close(); throw error; }
}

async function enter(page: Page, row: number, text: string) {
  await grid(page,row).dblclick();
  await input(page).fill(text);
  await input(page).press("Enter");
}

test.beforeEach(() => test.skip(!process.env.SHEET_TEST_KEY, "需要独立的 Core 测试身份"));

test("共享填报在请求丢失、回执丢失和确认后读失败时不重写，撤权立即阻止重试", async ({browser,request}) => {
  const {pages:[page],tx,url,snapshot,close} = await workbook(browser,request,1,true);
  const attempts: {transactionId:string;baseRevision:number}[] = [];
  let readLost = false;
  let phase = "";
  try {
    await page.route("**/artifacts/*/snapshot", async route => {
      if (phase === "read" && !readLost) {
        readLost = true;
        return route.abort("connectionreset");
      }
      return route.continue();
    });
    const responses: number[] = [];
    await page.route(tx, async route => {
      attempts.push(route.request().postDataJSON());
      if (attempts.length === 1) {
        if (phase === "request") return route.abort("connectionreset");
        if (phase === "receipt") {
          const reply = await route.fetch();
          responses.push(reply.status());
          return route.abort("connectionreset");
        }
        if (phase === "revoke") {
          responses.push((await request.delete(url + "/collaborators/roster-worker-0")).status());
          return route.abort("connectionreset");
        }
      }
      return route.continue();
    });
    for (const [i, fault] of ["request","receipt","read"].entries()) {
      phase = fault;
      attempts.length = 0;
      // The grid can render the optimistic revision before Playwright even
      // dispatches the request. Wait for the receipt delivered to the page,
      // including the retry after an aborted request or lost response.
      const received = page.waitForResponse(res=>res.url().endsWith("/transactions") &&
        res.status()===200 && res.request().postDataJSON().baseRevision===i+1,{timeout:12000});
      await enter(page,0,"填报-" + i);
      const receipt = await (await received).json();
      expect(receipt.revision).toBe(i+2);
      await expect(input(page)).toHaveCount(0, {timeout:10000});
      await expect(grid(page,0)).toHaveText("填报-" + i);
      await expect(status(page)).toHaveText("revision " + (i+2),{timeout:12000});
      if (fault==="read") await expect.poll(()=>readLost).toBe(true);
      expect(attempts).toHaveLength(i === 2 ? 1 : 2);
      expect(attempts[0].transactionId).toBe(receipt.transactionId);
      expect(attempts[0]).toEqual(attempts.at(-1));
      expect(await snapshot()).toMatchObject({revision:i+2,cells:[{row:0,column:0,value:"填报-"+i}]});
    }
    expect(readLost).toBe(true);
    expect(responses).toEqual([200]);
    phase = "revoke";
    attempts.length = 0;
    await enter(page,0,"撤权后不保存");
    await expect.poll(() => responses).toEqual([200,204]);
    await expect(page.locator(".ss-grid")).toHaveCount(0,{timeout:12000});
    expect((await request.get(url+"/snapshot",{headers:sheetHeaders("roster-worker-0")})).status()).toBe(403);
    expect(await snapshot()).toMatchObject({revision:4,cells:[{value:"填报-2"}]});
    expect(await page.evaluate(() => JSON.stringify(localStorage))).not.toContain("填报-");
  } finally { await close(); }
});

test("多人在同格同时按回车，仅一人成功，其他人的原输入可保留或放弃", async ({browser,request}) => {
  const {pages,tx,snapshot,close} = await workbook(browser,request,4,false);
  let release!: () => void;
  const gate = new Promise<void>(resolve => { release = resolve; });
  const starts: number[] = [];
  const conditions: string[] = [];
  try {
    await Promise.all(pages.map(async (page,i) => {
      await page.route(tx, async route => {
        conditions.push(route.request().headers()["if-match"]);
        starts.push(route.request().postDataJSON().baseRevision);
        await gate;
        return route.continue();
      });
      await enter(page,0,"同格-" + i);
    }));
    await expect.poll(() => starts.length).toBe(pages.length);
    expect(starts).toEqual([1,1,1,1]);
    expect(conditions).toEqual(pages.map(() => '"ss-cell-v1:0:1"'));
    release();
    await Promise.all(pages.map(page => expect(status(page)).toHaveText("revision 2",{timeout:15000})));
    const saved = await snapshot();
    expect(saved.cells).toHaveLength(1);
    const winner = saved.cells[0].value;
    expect(winner).toMatch(/^同格-[0-3]$/);
    for (const [i,page] of pages.entries()) {
      if ("同格-"+i !== winner) {
        const conflict = page.getByRole("alert",{name:"单元格输入冲突"});
        await expect(conflict).toContainText(winner);
        await expect(input(page)).toHaveValue("同格-"+i);
        await conflict.getByText("采用当前单元格").click();
      }
      await expect(input(page)).toHaveCount(0);
      await expect(grid(page,0)).toHaveText(winner);
    }
    expect(starts).toHaveLength(4);
    expect(await snapshot()).toEqual(saved);
  } finally { release(); await close(); }
});

test("协作者连续修改数值，其他页面逐次显示公式结果并保留未提交草稿", async ({browser,request}, info) => {
  test.setTimeout(60000);
  const {pages,streams,close,snapshot} = await workbook(browser,request,4,false);
  const [writer,...peers] = pages;
  const displayMs:number[] = [];
  const afterAckMs:number[] = [];
  try {
    await enter(writer,0,"1");
    await expect(status(writer)).toHaveText("revision 2");
    await enter(writer,1,"=A1*2");
    await Promise.all(pages.map(page => expect(grid(page,1)).toHaveText("2")));
    await grid(peers[0],3).dblclick();
    await input(peers[0]).fill("未提交草稿");
    for(let i=0;i<10;i++){
      const value = 10+i;
      await grid(writer,0).dblclick();
      await input(writer).fill(String(value));
      const receipt = writer.waitForResponse(res => res.url().endsWith("/transactions") &&
        res.request().method()==="POST").then(response => ({at:now(),status:response.status()}));
      const start = now();
      await input(writer).press("Enter");
      const visible = await Promise.all(peers.map(async page => {
        const handle = await page.waitForFunction(({revision,value}) => {
          const cell = (row:number) => document.querySelector('[data-cell="'+row+':0"]')?.textContent;
          return Array.from(document.querySelectorAll(".ss__status-meta")).at(-1)?.textContent === "revision "+revision &&
            cell(0) === String(value) && cell(1) === String(value*2);
        },{revision:4+i,value},{timeout:8000,polling:20});
        const at = now();
        await handle.dispose();
        return at;
      }));
      const ack = await receipt;
      expect(ack.status).toBe(200);
      for (const at of visible) {
        displayMs.push(at-start);
        afterAckMs.push(at-ack.at);
      }
      await expect(input(peers[0])).toHaveValue("未提交草稿");
      await expect(status(writer)).toHaveText("revision "+(4+i));
      await expect(input(writer)).toHaveCount(0);
    }
    const final = await snapshot();
    expect(final.revision).toBe(13);
    expect(final.cells).toHaveLength(2);
    expect(final.cells).toContainEqual(expect.objectContaining({row:1,column:0,formula:"=A1*2"}));
    expect(streams).toEqual([1,1,1,1]);
    const stats={rounds:10,peers:peers.length,displayMs:distribution(displayMs),afterAckMs:distribution(afterAckMs)};
    console.log("FORMULA_DELIVERY",JSON.stringify(stats));
    await info.attach("formula-delivery.json",{body:JSON.stringify(stats),contentType:"application/json"});
  } finally { await close(); }
});

test("十二个独立页面连续同版本填报，逐轮核对回执、同步延迟、落库和行隔离", async ({browser,request}, info: TestInfo) => {
  const rounds = Number(process.env.OO_COLLAB_ROUNDS ?? 3);
  expect(Number.isSafeInteger(rounds) && rounds >= 1 && rounds <= 500).toBe(true);
  test.setTimeout(90000 + 30000 * rounds);
  const historyRows=Number(process.env.OO_COLLAB_SEED_ROWS ?? 0);
  expect(Number.isSafeInteger(historyRows) && historyRows>=0 && historyRows<=10000).toBe(true);
  const {id,pages,tx,snapshot,close,streams,initial} = await workbook(browser,request,12,true,historyRows);
  const profile=process.env.OO_SHEET_PROFILE==="1";
  const notices=pages.map(()=>new Map<number,number>());
  let intermediateNotices=0, overlappingReads=0;
  const noticeMs:number[]=[];
  const afterAckMs:number[]=[];
  const reads: number[]=[];
  const firstRead: number[]=[];
  const readStatuses:Record<number,number>={};
  const startedAt = now();
  const commits: number[] = [], synced: number[] = [], writes = new Set<string>();
  const results: {base:number;attempts:number;ackMs:number;allVisibleMs:number}[] = [];
  let release = () => {};
  let gate = Promise.resolve();
  let start = 0;
  let requests: {transactionId:string;baseRevision:number}[][] = [];
  const errors: string[] = [];
  const receipts = new Map<string,number>();
  try {
    await Promise.all(pages.map(async (page,i) => {
      if(profile){
        // Count overlaps per browser page, independently of the server's
        // internal attempts. No cell values or request headers are logged.
        const active = new Set<import("@playwright/test").Request>();
        page.on("request", req=>{
          if(!req.url().endsWith("/artifacts/"+id+"/snapshot")) return;
          if(active.size) overlappingReads++;
          active.add(req);
        });
        page.on("requestfinished", req=>{active.delete(req);});
        page.on("requestfailed", req=>{
          if(active.delete(req)) errors.push("snapshot transport failure");
        });
        // Only observe the cursor of the real client-side SSE dispatch. Use
        // the same monotonic runner clock as the HTTP receipt measurements.
        await page.exposeFunction("recordSheetRevision",(revision:number)=>{
          if(!notices[i].has(revision)) notices[i].set(revision,now());
        });
        await page.evaluate(()=>{
          const original=EventTarget.prototype.dispatchEvent;
          EventTarget.prototype.dispatchEvent=function(event:Event) {
            if(event.type==="revision" && event instanceof MessageEvent && event.lastEventId){
              const report=(window as Window & {recordSheetRevision?:(revision:number)=>Promise<void>}).recordSheetRevision;
              void report?.(Number(event.lastEventId));
            }
            return original.call(this,event);
          };
        });
      }
      page.on("response",res=>{
        if (res.url().endsWith("/artifacts/"+id+"/snapshot")) {
          const status=res.status();
          readStatuses[status]=(readStatuses[status] ?? 0)+1;
          if(status!==200 && status!==409) errors.push("unexpected snapshot "+status);
        }
      });
      page.on("requestfinished",req=>{
        const timing=req.timing();
        if(req.url().endsWith("/artifacts/"+id+"/snapshot") && timing.responseEnd>=0){
          reads.push(Math.round(timing.responseEnd));
          firstRead.push(Math.round(timing.responseStart));
        }
      });
      await page.route(tx, async route => {
        const body = route.request().postDataJSON();
        if (dual && new URL(route.request().url()).origin !== (i%2 ? peerOrigin : sheetOrigin))
          errors.push("unexpected service origin");
        if (route.request().headers()["if-match"] !== '"ss-cell-v1:1:' + body.baseRevision + '"') errors.push("unexpected precondition");
        requests[i].push({transactionId:body.transactionId,baseRevision:body.baseRevision});
        await gate;
        const response = await route.fetch();
        const data = await response.json();
        if (response.status() === 200) {
          if (receipts.has(data.transactionId) || body.transactionId !== data.transactionId ||
              data.invalidation.changedEntities.length || data.events.length || data.mutations.length) errors.push("unexpected receipt");
          receipts.set(data.transactionId,data.revision);
          commits.push(now()-start);
        } else if (response.status() !== 409 || data.code !== "version_conflict" || data.details?.changedEntities?.length) {
          errors.push("unexpected conflict " + response.status());
        }
        await route.fulfill({response});
      });
    }));
    for (let round=0; round<rounds; round++) {
      const base = round * pages.length + initial, end = base + pages.length;
      const value = (row:number) => "记录-" + round + "-" + row;
      requests = pages.map(() => []);
      gate = new Promise<void>(resolve => {release=resolve;});
      await Promise.all(pages.map((page,i) => enter(page,i,value(i))));
      await expect.poll(() => requests.every(r => r.length > 0)).toBe(true);
      expect(requests.map(r=>r[0].baseRevision)).toEqual(pages.map(()=>base));
      start = now();
      release();
      await Promise.all(pages.map(async (page,i) => {
        await page.waitForFunction(expected => Array.from(document.querySelectorAll(".ss__status-meta")).at(-1)?.textContent === expected,
          "revision " + end, {timeout:20000, polling:50});
        synced.push(now()-start);
        await expect(input(page)).toHaveCount(0);
        await expect(grid(page,i)).toHaveText(value(i));
      }));
      expect(errors).toEqual([]);
      expect(requests.flat()).toHaveLength(pages.length);
      for (const batch of requests) {
        expect(new Set(batch.map(item=>item.transactionId)).size).toBe(1);
        writes.add(batch[0].transactionId);
        expect(receipts.has(batch[0].transactionId)).toBe(true);
      }
      expect(writes.size).toBe(end-initial);
      expect([...receipts.values()].sort((a,b)=>a-b)).toEqual(Array.from({length:end-initial},(_,i)=>i+initial+1));
      if(profile){
        await expect.poll(()=>notices.every(n=>n.has(end)),{timeout:10000,intervals:[25,50,100]}).toBe(true);
        const lastAck=Math.max(...commits.slice(-pages.length));
        for(const n of notices){
          intermediateNotices += [...n.keys()].filter(rev=>rev>base && rev<end).length;
          const latency=n.get(end)!-start;
          noticeMs.push(latency);
          afterAckMs.push(latency-lastAck);
          n.clear();
        }
      }
      const all = await snapshot();
      expect(all.revision).toBe(end);
      expect(all.cells).toHaveLength(pages.length+historyRows*10);
      if(historyRows>0){
        const seen=new Set<number>();
        for(const c of all.cells){
          if(c.row<pages.length) continue;
          const index=(c.row-pages.length)*10+c.column;
          if(c.column<0 || c.column>=10 || index>=historyRows*10 || c.value!=="历史-"+index) throw new Error("历史数据不一致");
          seen.add(index);
        }
        expect(seen.size).toBe(historyRows*10);
      }
      await Promise.all(pages.map(async (_,i) => {
        const cell = {row:i,column:0,value:value(i)};
        expect(all.cells).toContainEqual(expect.objectContaining(cell));
        expect(await snapshot(i)).toMatchObject({revision:end,cells:[cell]});
      }));
      results.push({base,attempts:requests.flat().length,ackMs:Math.max(...commits.slice(-pages.length)),allVisibleMs:Math.max(...synced.slice(-pages.length))});
      if (results.length % 10 === 0) {
        console.log("COLLAB_PROGRESS", JSON.stringify({rounds:results.length,receipts:receipts.size,
          streams:streams.reduce((a,b)=>a+b,0),elapsedMs:now()-startedAt,
          recentAckMs:distribution(commits.slice(-10*pages.length)),recentVisibleMs:distribution(synced.slice(-10*pages.length))}));
      }
    }
    // The same SSE connection must survive changes of the durable revision.
    expect(streams).toEqual(pages.map(()=>1));
    expect(errors).toEqual([]);
  } finally {
    release();
    const data={pages:pages.length,historyRows,initial,streams,services:dual ? 2 : 1,
      ...(profile && {intermediateNotices,overlappingReads,noticeMs:distribution(noticeMs),noticeAfterLastAckMs:distribution(afterAckMs)}),
      snapshotMs:distribution(reads),snapshotHeadersMs:distribution(firstRead),readStatuses,elapsedMs:now()-startedAt,roundsVerified:results.length,receipts:receipts.size,ackMs:distribution(commits),allVisibleMs:distribution(synced),errors,results};
    console.log("COLLAB_METRICS",JSON.stringify(data));
    await info.attach("delivery.json",{body:JSON.stringify(data),contentType:"application/json"});
    await close();
  }
});

test("协作者断线期间同格已更新，重连后保留输入并要求选择，继续接收后续修改", async ({browser,request}) => {
  const {pages:[writer,peer],snapshot,close} = await workbook(browser,request,2,false);
  try {
    await grid(writer,0).dblclick();
    await input(writer).fill("断线草稿");
    await writer.context().setOffline(true);
    await enter(peer,0,"远端更新");
    await expect(status(peer)).toHaveText("revision 2");
    await expect(writer.locator(".ss-grid")).toHaveCount(0);
    await expect(writer.getByText("网络已断开", {exact:false})).toBeVisible();
    await expect(writer.locator("body")).not.toContainText("断线草稿");
    expect(await writer.evaluate(() => JSON.stringify(localStorage))).not.toContain("断线草稿");
    await writer.context().setOffline(false);
    await expect(grid(writer,0)).toHaveText("远端更新");
    await writer.getByRole("button",{name:"继续填写 A1"}).click();
    const conflict = writer.getByRole("alert", {name:"单元格输入冲突"});
    await expect(conflict).toContainText("远端更新",{timeout:12000});
    await expect(conflict).toContainText("断线草稿");
    await conflict.getByText("保留输入并继续").click();
    expect((await snapshot()).revision).toBe(2);
    await input(writer).press("Enter");
    await expect(grid(peer,0)).toHaveText("断线草稿",{timeout:12000});
    let dropped = false;
    await writer.route("**/artifacts/*/snapshot", async route => {
      dropped = true;
      return route.abort("connectionreset");
    }, {times:1});
    await enter(peer,1,"重连后的第二行");
    await expect(grid(writer,1)).toHaveText("重连后的第二行",{timeout:12000});
    expect(dropped).toBe(true);
    expect((await snapshot()).revision).toBe(4);
  } finally { await close(); }
});

test("名单成员离线期间被改派，重连不显示旧行草稿，也不写到新行", async ({browser,request}) => {
  const {pages:[page],url,snapshot,close} = await workbook(browser,request,1,true);
  try {
    await grid(page,0).dblclick();
    await input(page).fill("只属于第一行的草稿");
    await page.context().setOffline(true);
    await expect(page.locator(".ss-grid")).toHaveCount(0);
    const policy = await request.patch(url+"/spreadsheet-protections",{data:{
      sheetId:"sheet-1",column:0,wholeRow:true,enabled:true,expectedVersion:1,expectedRevision:1,
      assignments:[{row:1,userId:"roster-worker-0"}]
    }});
    expect(policy.ok()).toBeTruthy();
    await page.context().setOffline(false);
    await expect(grid(page,1)).toBeVisible();
    await expect(page.getByRole("button",{name:/继续填写/})).toHaveCount(0);
    await expect(page.locator("body")).not.toContainText("只属于第一行的草稿");
    expect(await page.evaluate(() => JSON.stringify(localStorage))).not.toContain("只属于第一行的草稿");
    await enter(page,1,"重新填写");
    await expect(status(page)).toHaveText("revision 2");
    expect(await snapshot()).toMatchObject({revision:2,cells:[{row:1,value:"重新填写"}]});
  } finally { await close(); }
});
