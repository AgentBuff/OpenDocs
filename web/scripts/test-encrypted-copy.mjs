// Exercise the actual plaintext -> encrypted deployment boundary on loopback.
// Usage: node web/scripts/test-encrypted-copy.mjs <plain-server> <copy-tool> <encrypted-server> [previous-encrypted-server]
import assert from "node:assert/strict";
import { spawn, execFileSync } from "node:child_process";
import { randomBytes, randomUUID } from "node:crypto";
import { cp, mkdtemp, readdir, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { env, startIssuer, waitFor, unusedPort, stop } from "./sheet-loopback.mjs";
import { sheetHeaders } from "../apps/editor/e2e/support/sheetIdentity.ts";

const [plain, convert, encrypted, previous] = process.argv.slice(2).map(p => resolve(p));
if (!encrypted) throw Error("需要普通服务、加密复制工具和加密服务三个可执行文件路径");
const owner = "dev-user";
const users = ["writer","second"];
const records = [["00031","123456789012345678",20,3],["00032","000000000000004069",19,6]];
const sheetId = "sheet-1";
const dir = await mkdtemp(join(tmpdir(),"office-enc-test-"));
const src = join(dir,"original"), dest = join(dir,"copy"), key = join(dir,"test.key");
const fallback = join(dir,"rollback"), backup = join(dir,"backup"), restored = join(dir,"restore");
const copyOffline = (from, to) => cp(from, to, { recursive:true, force:false, errorOnExist:true });
const gatewaySecret = randomBytes(32).toString("hex");
let issuer, api, base, path;
async function start(binary, root, secure) {
  const addr = "127.0.0.1:" + await unusedPort();
  base = "http://" + addr + "/api";
  api = spawn(binary, [], {env:{...env,OO_BIND:addr,OO_DATA_DIR:root,
    ...(root===restored?{OO_STUDIO_SECRET:gatewaySecret}:{}),
    ...(secure?{OO_STORAGE_KEY_FILE:key}:{})},stdio:"inherit"});
  await waitFor(base+"/health",api);
}
async function call(user, route, method = "GET", data, headers = {}) {
  const response = await fetch(base+route, {method,headers:{...sheetHeaders(user),
    "Content-Type":"application/json", ...headers},body:JSON.stringify(data),signal:AbortSignal.timeout(20000)});
  if (!response.ok) throw Error(method+" "+route+" failed ("+response.status+")");
  return response.status===204 ? null : response.json();
}
async function setRow(index, revision, values) {
  const row = index+1, transactionId = randomUUID();
  const cells = [...values.map((value,column)=>({rowOffset:0,columnOffset:column,value})),
    {rowOffset:0,columnOffset:4,formula:"=SUM(C"+(row+1)+":D"+(row+1)+")"}];
  await call(users[index],path+"/transactions","POST",{
    protocolVersion:1,transactionId,intentId:randomUUID(),actorId:users[index],baseRevision:revision,
    artifactId:path.split("/").at(-1),origin:"local",commands:[{
      typeId:"spreadsheet.pasteRange",commandId:randomUUID(),payload:{
        type:"pasteRange",sheetId,startRow:row,startColumn:0,rowCount:1,columnCount:5,mode:"all",cells,
      }
    }]
  },{"If-Match":'"'+revision+'"',"x-transaction-id":transactionId});
}
const inputPolicy = {allColumns:false,columns:[0,1,2,3,4],paused:false};
const protect = data => call(owner,path+"/spreadsheet-protections","PATCH",{
  sheetId,column:0,wholeRow:true,publicHeader:true,enabled:true,...data,
});
const cells = async user => (await call(user,path+"/snapshot")).artifact.payload.data.sheets[0].cells;
async function verify(secure, version, expectedInputs) {
  const policy = await call(owner,path+"/spreadsheet-protections");
  assert.equal(policy.storageEncrypted,secure);
  assert.equal(policy.version,version);
  assert.deepEqual(policy.privateColumns[0].inputPolicy,expectedInputs);
  assert.equal((await cells(owner)).length,10);
  for (const [index,user] of users.entries()) {
    const data = await cells(user);
    assert.equal(data.length,5);
    assert(data.every(c=>c.row===index+1));
    assert.deepEqual(data.slice(0,4).map(c=>c.value),records[index]);
    assert.equal(data[4].formula,index===0?"=SUM(C2:D2)":"=SUM(C3:D3)");
    const masks = await call(user,path+"/spreadsheet-privacy-preview","POST",{
      sheetId,rows:[1,2],expectedRevision:3,expectedVersion:version,
    });
    assert.deepEqual(masks,[{row:2-index,column:1,suffix:records[1-index][1].slice(-4)}]);
  }
  assert.equal((await call(owner,path+"/revisions")).length,3);
}
// Only the isolated restore enables the optional server-to-server Studio gateway.
async function verifyGateway() {
  const gateway = {Authorization:"Bearer "+gatewaySecret,"X-Studio-User":"42"};
  const identity = await call(owner,"/auth/me","GET",undefined,gateway);
  assert.equal(identity.tenantId,"studio");
  assert.equal(identity.userId,"studio-42");
  await assert.rejects(call(owner,path+"/snapshot","GET",undefined,gateway), /failed \(403\)/);
  const created = await call(owner,"/artifacts","POST",{kind:"spreadsheet",title:"Studio 模拟样本"},gateway);
  const doc = "/artifacts/"+created.id;
  assert.equal((await call(owner,doc+"/access","GET",undefined,gateway)).role,"owner");
  for (const subject of ["42","studio-42"]) {
    await assert.rejects(call(subject,doc+"/snapshot"), /failed \(403\)/);
  }
  await assert.rejects(call(owner,doc+"/snapshot","GET",undefined,{
    ...gateway,"X-Studio-Tenant":"other-office",
  }), /failed \(403\)/);
  await call(owner,doc,"DELETE",undefined,gateway);
}
async function verifyAfterRevocation() {
  const policy = await call(owner,path+"/spreadsheet-protections");
  assert.equal(policy.storageEncrypted,true);
  assert.equal(policy.version,5);
  assert.deepEqual(policy.privateColumns[0].assignments,[{row:2,userId:users[1]}]);
  assert.deepEqual(await cells(users[0]),[]);
  assert.equal((await cells(owner)).length,10);
  const visible = await cells(users[1]);
  assert.deepEqual(visible.slice(0,4).map(c=>c.value),["00032",records[1][1],48,9]);
  assert.equal(visible[4].formula,"=SUM(C3:D3)");
  assert.equal((await call(owner,path+"/revisions")).length,4);
  await assert.rejects(call(users[0],path+"/revisions/3"), /failed \(403\)/);
}
try {
  issuer = startIssuer();
  await waitFor(env.CORE_JWKS_URI,issuer);
  await writeFile(key,randomBytes(64),{mode:0o600,flag:"wx"});
  await start(plain,src,false);
  const {id} = await call(owner,"/artifacts","POST",{kind:"spreadsheet",title:"模拟企业填报"});
  path = "/artifacts/"+id;
  for (const user of users) await call(owner,path+"/collaborators/"+user,"PUT",{role:"editor"});
  const assignments = users.map((userId,i)=>({userId,row:i+1}));
  await protect({expectedRevision:1,expectedVersion:0,assignments,inputPolicy});
  await setRow(0,1,records[0]);
  await setRow(1,2,records[1]);
  await protect({expectedRevision:3,expectedVersion:1,maskRules:[{column:1,kind:"identity"}]});
  await verify(false,2,inputPolicy);
  const paused = {...inputPolicy,paused:true};
  await protect({expectedRevision:3,expectedVersion:2,inputPolicy:paused});
  const stream = await fetch(base+path+"/event-stream?sinceRevision=3",
    {headers:sheetHeaders(users[0]),signal:AbortSignal.timeout(22000)});
  assert.equal(stream.status,200);
  const reader = stream.body.getReader();
  assert.equal((await reader.read()).done,false);
  assert.deepEqual(await stop(api),[0,null]);
  await reader.cancel().catch(()=>{});
  const original = await readFile(join(src,"open-office.db"));
  assert(original.includes(Buffer.from(records[0][1])));
  execFileSync(convert,[src,dest],{env:{...env,OO_STORAGE_KEY_FILE:key},stdio:"inherit",timeout:30000});
  assert.deepEqual(await readFile(join(src,"open-office.db")),original);
  // A pre-cutover rollback is valid only until encrypted writes resume.
  // Reopen a disposable copy so the original stays untouched.
  await copyOffline(src,fallback);
  await start(plain,fallback,false);
  await verify(false,3,paused);
  await assert.rejects(setRow(0,3,records[0]), /failed \(403\)/);
  assert.deepEqual(await stop(api),[0,null]);
  await start(encrypted,dest,true);
  await verify(true,3,paused);
  await assert.rejects(setRow(1,3,["00032",records[1][1],48,9]), /failed \(403\)/);
  await protect({expectedRevision:3,expectedVersion:3,assignments:[assignments[1]]});
  assert.deepEqual((await call(users[1],path+"/spreadsheet-protections")).privateColumns[0].inputPolicy,paused);
  await protect({expectedRevision:3,expectedVersion:4,inputPolicy});
  assert.deepEqual(await cells(users[0]),[]);
  await setRow(1,3,["00032",records[1][1],48,9]);
  assert.deepEqual(await stop(api),[0,null]);
  await start(encrypted,dest,true);
  await verifyAfterRevocation();
  assert.deepEqual(await stop(api),[0,null]);
  // Restore from an offline encrypted backup with the key stored separately.
  await copyOffline(dest,backup);
  if (previous) {
    // A same-schema release comparison uses only a disposable copy. Do not
    // expose the original directory or the restore fixture to the other build.
    const cross = join(dir,"cross-build");
    await copyOffline(backup,cross);
    await start(previous,cross,true);
    await verifyAfterRevocation();
    await setRow(1,4,["00032",records[1][1],78,4]);
    assert.deepEqual(await stop(api),[0,null]);
    await start(encrypted,cross,true);
    assert.deepEqual(await cells(users[0]),[]);
    assert.deepEqual((await cells(users[1])).slice(0,4).map(c=>c.value),["00032",records[1][1],78,4]);
    assert.equal((await call(owner,path+"/revisions")).length,5);
    await assert.rejects(call(users[0],path+"/revisions/4"), /failed \(403\)/);
    assert.deepEqual(await stop(api),[0,null]);
    console.log("两个构建已互读加密快照，旧构建写入后新构建复核本人行、撤权及历史通过。");
  }
  await copyOffline(backup,restored);
  const wrong = join(dir,"wrong.key");
  await writeFile(wrong,randomBytes(64),{mode:0o600,flag:"wx"});
  const addr = "127.0.0.1:" + await unusedPort();
  await assert.rejects(async () => execFileSync(encrypted,[],{
    env:{...env,OO_BIND:addr,OO_DATA_DIR:restored,OO_STORAGE_KEY_FILE:wrong},
    stdio:"pipe", timeout:15000,
  }), error => error.status === 1 && !error.signal);
  await start(encrypted,restored,true);
  await verifyGateway();
  await verifyAfterRevocation();
  await setRow(1,4,["00032",records[1][1],55,6]);
  assert.equal((await cells(users[1]))[2].value,55);
  assert.equal((await call(owner,path+"/revisions")).length,5);
  assert.deepEqual(await stop(api),[0,null]);
  await start(encrypted,dest,true);
  await verifyAfterRevocation();
  assert.deepEqual(await stop(api),[0,null]);
  assert.deepEqual(await readFile(join(src,"open-office.db")),original);
  for (const file of await readdir(dest,{recursive:true,withFileTypes:true})) {
    if (!file.isFile()) continue;
    const data = await readFile(join(file.parentPath,file.name));
    for (const values of records) assert(!data.includes(Buffer.from(values[1])));
  }
  console.log("测试通过。已验证停服迁移、写入前回退、名单撤权、离线备份、错误密钥拒绝和恢复后独立写入。");
} finally {
  await Promise.all([stop(api),stop(issuer)]);
  await rm(dir,{recursive:true,force:true});
}
