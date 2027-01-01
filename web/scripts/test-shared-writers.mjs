// Two real encrypted services, one temporary local data directory. Only loopback
// test identities are accepted. No retry loop is allowed to hide a lost commit.
import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { once } from "node:events";
import { randomBytes, randomUUID } from "node:crypto";
import { mkdir, mkdtemp, readdir, rm, rmdir, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { sheetHeaders } from "../apps/editor/e2e/support/sheetIdentity.ts";
import { env, startIssuer, waitFor, unusedPort, stop } from "./sheet-loopback.mjs";

const rounds = Number(process.argv[3] ?? 10);
assert.ok(Number.isInteger(rounds) && rounds > 0 && rounds <= 100);
const binary = resolve(process.argv[2]);
const root = await mkdtemp(join(tmpdir(),"office-writers-"));
const key = join(root,"key"), data = join(root,"data");
const owner = "dev-user", sheetId = "sheet-1";
const assignments = Array.from({length:12},(_,row)=>({row,userId:"roster-worker-"+row}));
const servers = [], urls = [];
let issuer, id;
async function start(i) {
  const addr = "127.0.0.1:"+await unusedPort();
  urls[i] = "http://"+addr+"/api";
  servers[i] = spawn(binary,[],{env:{...env,OO_BIND:addr,OO_DATA_DIR:data,OO_STORAGE_KEY_FILE:key},stdio:"inherit"});
  await waitFor(urls[i]+"/health",servers[i]);
}
function url(i,path,book=id) {
  return urls[i]+"/artifacts"+(book ? "/"+book : "")+path;
}
async function request(i,user,path,method="GET",body,headers={},book=id) {
  const response = await fetch(url(i,path,book),{method,headers:{...sheetHeaders(user),"Content-Type":"application/json",...headers},
    body:JSON.stringify(body),signal:AbortSignal.timeout(20000)});
  return {status:response.status, body:response.status===204 ? null : await response.json()};
}
async function call(i,user,path,method,body,expected=200) {
  const reply = await request(i,user,path,method,body);
  assert.equal(reply.status,expected,method+" "+path+" on "+i+" status "+reply.status);
  return reply.body;
}
function edit(row,baseRevision,value,version=1,user=assignments[row].userId,book=id) {
  const transactionId = randomUUID();
  const body = {protocolVersion:1,transactionId,intentId:randomUUID(),actorId:user,baseRevision,
    artifactId:book,origin:"local",commands:[{typeId:"spreadsheet.setCell",commandId:randomUUID(),
      payload:{type:"setCell",sheetId,row,column:0,value}}]};
  return {transactionId, send:i=>request(i,user,"/transactions","POST",body,{
    "If-Match":'"ss-cell-v1:'+version+':'+baseRevision+'"',"x-transaction-id":transactionId},book)};
}
const policy = (i,expectedRevision,expectedVersion,rows)=>call(i,owner,"/spreadsheet-protections","PATCH",
  {sheetId,column:0,wholeRow:true,enabled:true,expectedVersion,expectedRevision,assignments:rows});
async function check(i,user,revision,values,path="/snapshot") {
  const {artifact} = await call(i,user,path,"GET");
  assert.equal(artifact.revision,revision);
  const cells = artifact.payload.data.sheets[0].cells;
  assert.deepEqual(cells.map(c=>[c.row,c.column,c.value]).sort((a,b)=>a[0]-b[0]),values);
}
function receipt(tx,reply) {
  assert.equal(reply.status,200);
  const body=reply.body;
  assert.equal(body.transactionId,tx.transactionId);
  assert.deepEqual(body.events,[]);
  assert.deepEqual(body.mutations,[]);
  assert.deepEqual(body.invalidation.changedEntities,[]);
  return body.revision;
}
// Optional local Unix fault injection. Hold only the empty coordination
// file, then terminate its owner without an unlock. No database is opened.
async function holdWriter(tx) {
  const holder = spawn("python3",["-c",[
    "import fcntl,sys",
    "lock=open(sys.argv[1], 'r+b')",
    "fcntl.flock(lock.fileno(), fcntl.LOCK_EX)",
    "print('ready',flush=True)",
    "sys.stdin.read()"
  ].join("\n"),join(data,".oo-write.lock")],{stdio:["pipe","pipe","inherit"]});
  const exited = once(holder,"exit");
  try {
    const ready = await Promise.race([once(holder.stdout,"data"),exited]);
    assert.equal(String(ready[0]).trim(),"ready");
    const blocked = await Promise.all([tx.send(0),tx.send(1)]);
    for (const reply of blocked) {
      assert.equal(reply.status,503);
      assert.equal(reply.body.code,"database_busy");
      assert.equal(reply.body.retryable,true);
    }
    for (const i of [0,1]) await check(i,owner,1,[]);
  } finally {
    holder.kill("SIGKILL");
    await exited;
  }
  console.log("两端持锁超时均拒绝写入，读取仍为初始版本，已终止临时持锁进程");
}
// Restrict fault injection to this run's disposable data directory. Both
// writers must observe the same old revision until the next rename succeeds.
async function failSnapshotPublication(tx, revision, current) {
  assert.match(id,/^[A-Za-z0-9_-]+$/);
  const snapshots = join(data,"blobs",id,"artifacts");
  const previous = (await readdir(snapshots)).sort();
  const obstacle = join(snapshots,(revision+1)+".json");
  await mkdir(obstacle);
  try {
    const blocked = await Promise.all([tx[0].send(0), tx[1].send(1)]);
    for (const reply of blocked) {
      assert.equal(reply.status,500);
      assert.equal(reply.body.code,"internal");
      assert.equal(reply.body.retryable,true);
      assert.ok(!JSON.stringify(reply.body).includes(root));
    }
    for (const i of [0,1]) {
      await check(i,owner,revision,current);
      const revisions = await call(i,owner,"/revisions","GET");
      assert.equal(revisions.length,revision);
      await check(i,assignments[1-i].userId,revision,current.length ? [current[1-i]] : []);
    }
  } finally {
    await rmdir(obstacle);
  }
  assert.deepEqual((await readdir(snapshots)).sort(),previous);
  console.log("两个入口均拒绝替换失败的快照，原版本、行隔离和历史仍正确，临时文件已清理");
}
async function notifications(i,user,revision) {
  const res = await fetch(url(i,"/event-stream?sinceRevision="+revision), {
    headers:sheetHeaders(user),signal:AbortSignal.timeout(15000)});
  assert.equal(res.status,200);
  const reader = res.body.pipeThrough(new TextDecoderStream()).getReader();
  let pending = "";
  return async kind => {
    for (;;) {
      const end = pending.indexOf("\n\n");
      if (end < 0) {
        const {value,done} = await reader.read();
        if (done) {
          assert.equal(kind,"closed");
          return;
        }
        pending+=value;
        continue;
      }
      const lines = pending.slice(0,end).split("\n");
      pending = pending.slice(end+2);
      const event = lines.find(l=>l.startsWith("event:"))?.slice(6).trim();
      if (!event || event==="presence") continue;
      assert.equal(event,kind);
      return JSON.parse(lines.find(l=>l.startsWith("data:")).slice(5));
    }
  };
}
try {
  issuer = startIssuer();
  await waitFor(env.CORE_JWKS_URI,issuer);
  await writeFile(key,randomBytes(64),{mode:0o600,flag:"wx"});
  await start(0);
  await start(1);
  if (process.env.OO_TEST_BOOK_ROUNDS || process.env.OO_TEST_PARALLEL_ROUNDS || process.env.OO_TEST_BOOK_LOCK === "1") {
    const { verifyWorkbooks } = await import("./workbook-isolation.mjs");
    await verifyWorkbooks({data, request, edit, receipt, owner, assignments});
  }
  if (process.env.OO_COLLAB_DIST) {
    const runner = spawn("pnpm",["exec","playwright","test","-c","playwright.shared-writers.config.ts",
      "--workers=1","--reporter=list","--output",join(root,"results")],{
      cwd:resolve(import.meta.dirname,".."),stdio:"inherit",env:{...process.env,
        OO_COLLAB_DIST:resolve(process.env.OO_COLLAB_DIST), OO_SHEET_PROFILE:"1",
        OO_TEST_PRIMARY:new URL(urls[0]).port,OO_TEST_PEER:new URL(urls[1]).port}});
    assert.deepEqual(await once(runner,"exit"),[0,null]);
  }
  ({id}=await call(0,owner,"","POST",{kind:"spreadsheet",title:"双实例协作"},201));
  for (const {row,userId} of assignments)
    await call(row%2,owner,"/collaborators/"+userId,"PUT",{role:"editor"},204);
  await policy(1,1,0,assignments);
  let revision = 1, values;
  const history = [[]], current = [];
  const record = (row,value)=>{
    current[row] = [row,0,value];
    history.push(current.filter(Boolean));
  };
  for (let round=0;round<rounds;round++) {
    values = assignments.map(({row})=>[row,0,"value-"+round+"-"+row]);
    const tx = values.map(([row,,value])=>edit(row,revision,value));
    if (round === 0 && process.env.OO_TEST_LOCK_FAILURE === "1") await holdWriter(tx[0]);
    if (round === Math.min(rounds-1,1) && process.env.OO_TEST_PUBLICATION_FAILURE === "1")
      await failSnapshotPublication(tx,revision,current);
    const replies = await Promise.all(tx.map((t,i)=>t.send((round+i)%2)));
    if (replies.some(r=>r.status!==200)) {
      const reads = await Promise.all(urls.map((_,i)=>request(i,owner,"/snapshot")));
      throw Error("提交状态 "+replies.map(r=>r.status)+"。所有者读取状态 "+reads.map(r=>r.status));
    }
    const versions = replies.map((r,i)=>receipt(tx[i],r));
    assert.deepEqual([...versions].sort((a,b)=>a-b),tx.map((_,i)=>revision+i+1));
    for (const v of [...versions].sort((a,b)=>a-b)) {
      const row = versions.indexOf(v);
      record(row,values[row][2]);
    }
    revision += tx.length;
    await Promise.all(urls.map((_,i)=>check(i,owner,revision,values)));
    await Promise.all(assignments.map(({userId,row})=>check((round+row+1)%2,userId,revision,[values[row]])));
    assert.equal(receipt(tx[0],await tx[0].send(1-round%2)),versions[0]);
  }
  const first = assignments[0].userId;
  // Two devices of the same assigned editor, different values and transaction IDs.
  const competing = [edit(0,revision,"left"),edit(0,revision,"right")];
  const results = await Promise.all(competing.map((t,i)=>t.send(i)));
  const winner = results.findIndex(r=>r.status===200);
  assert.notEqual(winner,-1);
  assert.equal(receipt(competing[winner],results[winner]),++revision);
  assert.equal(results[1-winner].status,409);
  assert.equal(results[1-winner].body.code,"version_conflict");
  assert.ok(!results[1-winner].body.details?.changedEntities?.length);
  record(0,winner===0?"left":"right");
  await check(1-winner,owner,revision,current);
  // Identical transaction in flight on both servers must commit exactly once.
  const duplicate = edit(0,revision,"once");
  const copies = await Promise.all([duplicate.send(0),duplicate.send(1)]);
  revision++;
  for (const result of copies) assert.equal(receipt(duplicate,result),revision);
  record(0,"once");
  const next = await notifications(0,first,revision);
  const access = await next("spreadsheet-access");
  assert.equal(access.protectionVersion,1);
  const remote = edit(1,revision,"private-change");
  assert.equal(receipt(remote,await remote.send(1)),++revision);
  record(1,"private-change");
  const notice = await next("revision");
  assert.deepEqual(notice,{kind:"revision",artifactId:id,revision,changedEntities:[],structureChanged:true});
  const stale = edit(0,revision,"stale");
  const reassigned = assignments.map(a=>a.row===0?{...a,row:12}:a);
  await policy(1,revision,1,reassigned);
  assert.deepEqual(await next("spreadsheet-access"),{...access,protectionVersion:2});
  await check(0,first,revision,[]);
  assert.equal((await request(0,first,"/snapshot","GET",undefined,{"x-spreadsheet-protection-version":"1"})).status,409);
  assert.ok([403,409].includes((await stale.send(0)).status));
  const valid = edit(12,revision,"assigned",2,first);
  assert.equal(receipt(valid,await valid.send(1)),++revision);
  record(12,"assigned");
  assert.equal((await next("revision")).revision,revision);
  await check(0,first,revision,[current[12]]);
  await call(1,owner,"/collaborators/"+first,"DELETE",undefined,204);
  await next("closed");
  assert.equal((await valid.send(0)).status,403);
  for (const i of [0,1]) {
    await call(i,first,"/snapshot","GET",undefined,403);
    await check(i,owner,revision,current);
  }
  // Cold reopen and compare every historical snapshot with receipt order.
  await Promise.all(servers.map(async p=>assert.deepEqual(await stop(p),[0,null])));
  await start(0);
  await call(0,first,"/snapshot","GET",undefined,403);
  await check(0,owner,revision,current);
  assert.equal(history.length,revision);
  const list = await call(0,owner,"/revisions","GET");
  assert.equal(list.length,revision);
  for (const [v,expected] of history.entries()) {
    await check(0,owner,v+1,expected,"/revisions/"+(v+1));
  }
  console.log("双进程分行填写、同格竞争、重复提交、通知、改派、撤权与重启回读通过",
    {rounds,independent:rounds*assignments.length,replayed:rounds,verifiedSnapshots:revision});
} finally {
  await Promise.all([...servers,issuer].map(stop));
  await rm(root,{recursive:true,force:true});
}
