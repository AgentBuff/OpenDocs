// Exercise the actual plaintext -> encrypted deployment boundary on loopback.
// Usage: node web/scripts/test-encrypted-copy.mjs <plain-server> <copy-tool> <encrypted-server>
import assert from "node:assert/strict";
import { spawn, execFileSync } from "node:child_process";
import { generateKeyPairSync, randomBytes, randomUUID } from "node:crypto";
import { once } from "node:events";
import { mkdtemp, readdir, readFile, rm, writeFile } from "node:fs/promises";
import { createServer } from "node:net";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { setTimeout as sleep } from "node:timers/promises";
import { sheetIssuer, sheetHeaders } from "../apps/editor/e2e/support/sheetIdentity.ts";

const [plain, convert, encrypted] = process.argv.slice(2).map(p => resolve(p));
if (!encrypted) throw Error("需要普通服务、加密复制工具和加密服务三个可执行文件路径");
const {privateKey, publicKey} = generateKeyPairSync("rsa", {modulusLength: 2048});
process.env.SHEET_TEST_KEY = privateKey.export({type:"pkcs8",format:"pem"}).toString();
const env = Object.fromEntries(Object.entries(process.env).filter(([k]) =>
  !k.startsWith("CORE_") && !k.startsWith("OO_") && !k.startsWith("SHEET_")));
env.CORE_ISSUER = sheetIssuer;
env.CORE_JWKS_URI = sheetIssuer + "/.well-known/jwks.json";
env.OO_DIRECTORY_FILE = resolve(import.meta.dirname, "../apps/editor/e2e/support/directory.json");
env.RUST_LOG = "warn";
const owner = "dev-user";
const users = ["writer","second"];
const records = [["00031","123456789012345678",20,3],["00032","000000000000004069",19,6]];
const sheetId = "sheet-1";
const waitFor = async (url, proc) => {
  for (let attempt = 0; attempt < 150; attempt++) {
    if (proc.exitCode !== null || proc.signalCode) throw Error("测试服务提前结束");
    if (await fetch(url,{signal:AbortSignal.timeout(1000)}).then(res=>res.ok).catch(()=>false)) return;
    await sleep(100);
  }
  throw Error("测试服务未启动");
};
async function unusedPort() {
  const s = createServer();
  s.listen(0,"127.0.0.1");
  await once(s,"listening");
  const {port} = s.address();
  await new Promise(done => s.close(done));
  return port;
}
async function stop(proc) {
  if (!proc || proc.exitCode !== null || proc.signalCode) return;
  const timer = setTimeout(()=>proc.kill("SIGKILL"),19000);
  try {
    const done = once(proc,"exit");
    proc.kill("SIGTERM");
    return await done;
  } finally { clearTimeout(timer); }
}
const dir = await mkdtemp(join(tmpdir(),"office-enc-test-"));
const src = join(dir,"original"), dest = join(dir,"copy"), key = join(dir,"test.key");
let issuer, api, base, path;
async function start(binary, root, secure) {
  const addr = "127.0.0.1:" + await unusedPort();
  base = "http://" + addr + "/api";
  api = spawn(binary, [], {env:{...env,OO_BIND:addr,OO_DATA_DIR:root,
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
try {
  const jwk = {...publicKey.export({format:"jwk"}),kid:"sheet-test",use:"sig",alg:"RS256"};
  issuer = spawn(process.execPath,[join(import.meta.dirname,"sheet-test-issuer.mjs")],
    {env:{...env,SHEET_TEST_JWK:JSON.stringify(jwk)},stdio:"inherit"});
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
  assert.deepEqual(await cells(users[0]),[]);
  assert.equal((await cells(owner)).length,10);
  assert.equal((await cells(users[1]))[2].value,48);
  assert.equal((await call(owner,path+"/revisions")).length,4);
  assert.deepEqual(await stop(api),[0,null]);
  for (const file of await readdir(dest,{recursive:true,withFileTypes:true})) {
    if (!file.isFile()) continue;
    const data = await readFile(join(file.parentPath,file.name));
    for (const values of records) assert(!data.includes(Buffer.from(values[1])));
  }
  console.log("测试通过：在线订阅期间停服，复制，权限和历史复核，撤权，继续填写，再次启动。");
} finally {
  await Promise.all([stop(api),stop(issuer)]);
  await rm(dir,{recursive:true,force:true});
}
