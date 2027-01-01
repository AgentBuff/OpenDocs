// Isolated Office services and a loopback issuer. No live Studio requests.
import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { once } from "node:events";
import { randomBytes, randomUUID } from "node:crypto";
import { mkdir, mkdtemp, readFile, readdir, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { sheetHeaders } from "../apps/editor/e2e/support/sheetIdentity.ts";
import { env, startIssuer, waitFor, unusedPort, stop } from "./sheet-loopback.mjs";

const binary = resolve(process.argv[2]);
const root = await mkdtemp(join(tmpdir(),"office-review-"));
const key = join(root,"key"), data = join(root,"data"), cache = join(root,"review");
const owner = "dev-user", editor = "design-01", apps = ["office","studio"];
const servers = [], urls = [];
let issuer;
async function start(i) {
  const addr = "127.0.0.1:"+await unusedPort();
  urls[i] = "http://"+addr+"/api";
  servers[i] = spawn(binary,[],{env:{...env,OO_BIND:addr,OO_DATA_DIR:data,OO_STORAGE_KEY_FILE:key,
    OO_STUDIO_CACHE_DIR:cache},stdio:"inherit"});
  await waitFor(urls[i]+"/health",servers[i]);
}
async function rejectStartup(overrides, reason) {
  const proc = spawn(binary,[],{env:{...env,OO_BIND:"127.0.0.1:0",OO_DATA_DIR:data,
    OO_STORAGE_KEY_FILE:key,OO_STUDIO_CACHE_DIR:cache,...overrides},stdio:["ignore","ignore","pipe"]});
  let message="";
  proc.stderr.on("data",chunk=>{message+=chunk.toString()});
  const timer=setTimeout(()=>proc.kill("SIGKILL"),45000);
  try {
    const [code,signal]=await once(proc,"exit");
    assert.equal(signal,null,message);
    assert.notEqual(code,0);
    assert.match(message,reason);
  } finally { clearTimeout(timer); }
}
async function restart(whileStopped) {
  await Promise.all(servers.map(async p=>assert.deepEqual(await stop(p),[0,null])));
  if (whileStopped) await whileStopped();
  await start(0);
  await start(1);
}
async function call(i,path,method="GET",body,status=200,user=owner,claims={apps}) {
  const res = await fetch(urls[i]+path,{method,headers:{...sheetHeaders(user,claims),"Content-Type":"application/json"},
    body:JSON.stringify(body),signal:AbortSignal.timeout(15000)});
  assert.match(res.headers.get("cache-control")??"",/no-store/);
  assert.equal(res.status,status,method+" "+path.split("/").slice(1,3).join("/")+" on "+i+" got "+res.status);
  return status===204 ? null : res.json();
}
const consume = (i,reference,status=200,user,claims) =>
  call(i,"/office-context/consume","POST",{reference},status,user,claims);
const selection = "private-studio-"+randomUUID();
const create = async () => (await call(0,"/artifacts","POST",{kind:"spreadsheet",title:"审阅测试"},201)).id;
const issue = async (i,id,revision=1,user=owner,status=200) =>
  (await call(i,"/artifacts/"+id+"/agent-context","POST",{title:"审阅测试",selectionText:selection,
    metadata:{artifactId:id,format:"sheet",revision,sheetId:"sheet-1",anchor:"B2:D2",range:"B2:D2",
      reviewCells:["B2","C2","D2"]}},status,user)).reference;
const offer = id => "/office-context/proposals/"+id;
async function checkCache(reference) {
  const files=await readdir(cache);
  assert.ok(files.length);
  for (const file of files) {
    const bytes=await readFile(join(cache,file));
    for (const value of ["SQLite format 3",selection,reference]) assert.equal(bytes.includes(value),false);
  }
}
try {
  await mkdir(cache,{mode:0o700});
  await writeFile(key,randomBytes(64),{mode:0o600});
  issuer=startIssuer();
  await waitFor(env.CORE_JWKS_URI,issuer);
  await rejectStartup({OO_STUDIO_CACHE_DIR:data},/数据目录外/);
  await start(0);
  await start(1);
  await rejectStartup({CORE_CLIENT_ID:"different-office-client"},/身份提供方或客户端/);
  const id=await create(), book="/artifacts/"+id, list=book+"/agent-proposals";
  const ticket = await issue(0,id);
  await consume(1,ticket,403,editor);
  await consume(1,ticket,403,owner,{apps,tid:"elsewhere"});
  await consume(1,ticket,403,owner,{apps:["office"]});
  const {requestId,selectionText}=await consume(1,ticket);
  assert.equal(selectionText,selection);
  assert.ok(requestId);
  await consume(0,ticket,403);
  const url=offer(requestId), decision=list+"/"+requestId;
  const edit={cells:[{cell:"B2",value:110},{cell:"C2",value:10},{cell:"D2",formula:"=B2+C2"}]};
  await call(0,url,"POST",edit,403,editor);
  await call(0,url,"POST",edit);
  await call(1,url,"POST",edit);
  await call(1,url,"POST",{cell:"B2",value:999},409);
  const preview=await call(1,list);
  assert.equal(preview.length,1);
  assert.equal(preview[0].id,requestId);
  assert.equal(preview[0].cells[2].after,"=B2+C2");
  const uniqueTicket=await issue(1,id);
  await checkCache(uniqueTicket);
  await restart();
  assert.deepEqual(await call(0,list),preview);
  const race=await Promise.all([0,1].map(i=>fetch(urls[i]+"/office-context/consume",{method:"POST",
    headers:{...sheetHeaders(owner,{apps}),"Content-Type":"application/json"},body:JSON.stringify({reference:uniqueTicket})})));
  assert.deepEqual(race.map(r=>r.status).sort(),[200,403]);
  const other=(await race.find(r=>r.ok).json()).requestId;
  await call(1,offer(other),"POST",{cell:"B2",value:90});
  await call(0,list+"/"+other+"/reject","POST");
  await call(1,list+"/"+other+"/accept","POST",undefined,409);
  // Simulate losing the cache update after the Office commit. Only a disposable
  // test cache is rewound, with no outstanding selection tickets at this point.
  let pendingImage,cacheFile;
  await restart(async()=>{
    const files = await readdir(cache);
    assert.equal(files.length,1);
    cacheFile=join(cache,files[0]);
    pendingImage=await readFile(cacheFile);
  });
  const receipt={status:"accepted",revision:2};
  for (const result of await Promise.all([0,1].map(i=>call(i,decision+"/accept","POST")))) assert.deepEqual(result,receipt);
  await restart(async()=>writeFile(cacheFile,pendingImage));
  assert.deepEqual(await call(1,list),[]);
  assert.deepEqual(await call(0,url),receipt);
  assert.deepEqual(await call(1,decision+"/accept","POST"),receipt);
  assert.deepEqual(await call(1,list),[]);
  assert.deepEqual(await call(0,offer(other)),{status:"rejected"});
  await consume(1,uniqueTicket,403);
  const saved=(await call(1,book+"/snapshot")).artifact;
  assert.equal(saved.revision,2);
  assert.equal(saved.payload.data.sheets[0].cells.find(c=>c.column===3).formula,"=B2+C2");
  const tx=randomUUID();
  const undo=await fetch(urls[1]+book+"/transactions",{method:"POST",
    headers:{...sheetHeaders(owner,{apps}),"Content-Type":"application/json","If-Match":'"2"',"x-transaction-id":tx},
    body:JSON.stringify({protocolVersion:1,transactionId:tx,intentId:tx,actorId:owner,artifactId:id,baseRevision:2,origin:"undo",
      commands:[{commandId:randomUUID(),typeId:"spreadsheet.history",payload:{action:"undo"}}]})});
  assert.equal(undo.status,200);
  assert.deepEqual((await call(0,book+"/snapshot")).artifact.payload.data.sheets[0].cells,[]);
  assert.deepEqual(await call(0,decision+"/accept","POST"),receipt);
  assert.equal((await call(1,book)).version,3);
  const member=book+"/collaborators/"+editor;
  await call(0,member,"PUT",{role:"editor"},204);
  const late=await issue(1,id,3,editor);
  const pending=(await consume(1,await issue(0,id,3,editor),200,editor)).requestId;
  await call(0,offer(pending),"POST",edit,200,editor);
  await call(1,member,"DELETE",undefined,204);
  await consume(0,late,403,editor);
  await call(0,list+"/"+pending+"/accept","POST",undefined,403,editor);
  await call(1,member,"PUT",{role:"editor"},204);
  await consume(1,late,403,editor);
  for(let i=0;i<8;i++) await issue(i%2,id,3);
  await issue(0,id,3,owner,400);
  await call(1,book,"DELETE",undefined,204);
  await call(0,url,"GET",undefined,403);
  await consume(0,await issue(0,await create()));
  if (process.env.OO_COLLAB_DIST || process.env.OO_STUDIO_TEST_DIST) {
    assert.ok(process.env.OO_COLLAB_DIST && process.env.OO_STUDIO_TEST_DIST,"请同时指定两个前端构建目录");
    const runner=spawn("pnpm",["exec","playwright","test","-c","playwright.shared-review.config.ts",
      "--workers=2","--timeout=60000","--reporter=list","--output",join(root,"results")],{
      cwd:resolve(import.meta.dirname,".."),stdio:"inherit",env:{...env,
        SHEET_TEST_KEY:process.env.SHEET_TEST_KEY,
        OO_E2E_WEB_PORT:process.env.OO_E2E_WEB_PORT || "15296",
        OO_COLLAB_DIST:resolve(process.env.OO_COLLAB_DIST),
        OO_STUDIO_TEST_DIST:resolve(process.env.OO_STUDIO_TEST_DIST),
        OO_TEST_PRIMARY:new URL(urls[0]).port,OO_REVIEW_PEER_PORT:new URL(urls[1]).port,
      }});
    assert.deepEqual(await once(runner,"exit"),[0,null]);
  }
  console.log("双入口交接、跨进程单次兑换、审阅与回执、三次冷启动、丢失缓存回执后按事务恢复、并发确认、撤销、撤权和配额通过");
} finally {
  await Promise.all([...servers,issuer].map(stop));
  await rm(root,{recursive:true,force:true});
}
