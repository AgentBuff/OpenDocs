import { test } from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";

const script = fileURLToPath(new URL("./sheet-write-report.mjs", import.meta.url));
const times = {samples:1, p50:9, p95:9, max:9};
const delivery = {pages:1, historyRows:0, roundsVerified:1, receipts:1, streams:[1],
  results:[{attempts:1,ackMs:100,allVisibleMs:126}], elapsedMs:10, errors:[], readStatuses:{200:1}, snapshotMs:times,
  ackMs:times, allVisibleMs:times, noticeMs:times, noticeAfterLastAckMs:{...times, p50:-1}};
const sample = {queue:1000, authorize:10, load:10, preconditions:10, engineInit:10, execute:10,
  metadata:10, envelope:10, encode:10, store:10, events:10, commit:10, history:10, total:1120};

function run(write={}, browser={}, args=[], events=[]) {
  const json = JSON.stringify({...sample,...write});
  const input = events.map(name=>"[WebServer] SHEET_SNAPSHOT "+name+"\n").join("") +
    "[WebServer] SHEET_WRITE_US " + json.slice(0,12) + "[WebServer] " + json.slice(12)
    + "\nCOLLAB_METRICS " + JSON.stringify({...delivery,...browser});
  return spawnSync(process.execPath, [script, ...args], {input, encoding:"utf8"});
}

test("分段日志只保留计数和耗时，区分等锁与处理，允许通知先到", () => {
  const {stdout,status} = run({extra:"private"}, {ackMs:{...times,extra:"private"}});
  assert.equal(status,0);
  assert.ok(!stdout.includes("private"));
  const result = JSON.parse(stdout);
  assert.equal(result.serverMs.processing.p50,0.12);
  assert.equal(result.serverMs.queue.p95,1);
  assert.equal(result.noticeAfterLastAckMs.p50,-1);
  assert.equal(result.lastPageAfterLastAckMs.p95,26);
});

test("拒绝不完整计时、缺失回执和额外连接", () => {
  for (const result of [run({total:999}), run({load:undefined}), run({}, {receipts:0}),
    run({}, {noticeMs:undefined}), run({}, {streams:[2]}), run({}, {results:[{attempts:2}]}), run({}, {results:[{attempts:1}]})]) {
    assert.notEqual(result.status,0);
    assert.equal(result.stdout,"");
  }
});

test("区分没有复用计数的旧构建、冷读取和已校验复用", () => {
  for (const [write, count] of [[{}, null], [{reused:false}, 0], [{reused:true}, 1]]) {
    const result = run(write);
    assert.equal(result.status,0);
    const report = JSON.parse(result.stdout);
    assert.equal(report.reusedHeads,count);
    const load = {samples:1,p50:0.01,p95:0.01,max:0.01};
    assert.deepEqual(report.reusedLoadMs,count === 1 ? load : null);
    assert.deepEqual(report.coldLoadMs,count === 0 ? load : null);
  }
  assert.notEqual(run({reused:"true"}).status,0);
});

test("要求复用时，旧版日志和零命中样本都不能作为性能验收结果", () => {
  const required = ["--require-reuse"];
  assert.equal(run({reused:true},{},required).status,0);
  for (const write of [{}, {reused:false}]) {
    const result = run(write,{},required);
    assert.notEqual(result.status,0);
    assert.equal(result.stdout,"");
    assert.match(result.stderr,/没有实际复用/);
  }
});

test("固定名单分别核对中间通知、客户端重叠读取、保护变化与服务端补读", () => {
  const browser = {overlappingReads:0,intermediateNotices:3};
  const args = ["--verify-snapshots"];
  const ok = run({},browser,args,["retry","recovered"]);
  assert.equal(ok.status,0);
  assert.deepEqual(JSON.parse(ok.stdout).snapshotEvents,
    {retry:1,recovered:1,revision_conflict:0,protection_changed:0});
  assert.equal(run({},{...browser,readStatuses:{409:1}},args,["retry","revision_conflict"]).status,0);
  for(const bad of [
    run({},{},args),
    run({},browser,args,["retry"]),
    run({},browser,args,["protection_changed"]),
    run({},browser,args,["retry","revision_conflict"]),
    run({},{...browser,readStatuses:{200:2}},args),
    run({},{...browser,overlappingReads:-1},args),
  ]) {
    assert.notEqual(bad.status,0);
    assert.equal(bad.stdout,"");
  }
});

test("同一笔存储按阶段核对，额外字段不进入汇总，旧版缺测与零耗时分开", () => {
  const storeUs = {prepare:1, seal:1, create:1, write:1, fileSync:2, rename:1,
    directorySync:1, putComplete:0, checksum:1, untrusted:"private"};
  const args = ["--verify-store"];
  const ok = run({storeUs},{},args);
  assert.equal(ok.status,0);
  assert.ok(!ok.stdout.includes("private"));
  const {storageMs,serverMs} = JSON.parse(ok.stdout);
  assert.equal(storageMs.samples,1);
  assert.equal(storageMs.slowest.total,serverMs.store.max);
  assert.equal(storageMs.stages.fileSync.p95,0.002);
  assert.equal(storageMs.slowest.outside,0.001);
  assert.equal(storageMs.slowest.putComplete,0);
  assert.equal(JSON.parse(run().stdout).storageMs,null);
  for (const parts of [undefined, null, {...storeUs,write:undefined}, {...storeUs,checksum:-1},
    {...storeUs,seal:0.8}, {...storeUs,fileSync:5}]) {
    const bad = run({storeUs:parts},{},args);
    assert.notEqual(bad.status,0);
    assert.equal(bad.stdout,"");
  }
});

test("最慢写入的各阶段取自同一笔，混用有无计时的日志会失败", () => {
  const parts = {prepare:0, seal:0, create:0, write:0, fileSync:0, rename:0,
    directorySync:0, putComplete:0, checksum:0};
  const two = {...times,samples:2};
  const d = {...delivery,pages:2,receipts:2,streams:[1,1],results:[{...delivery.results[0],attempts:2}],
    ackMs:two, allVisibleMs:two, noticeMs:two, noticeAfterLastAckMs:two};
  const first = {...sample, storeUs:{...parts,seal:10}};
  const second = {...sample, store:20, total:sample.total+10, storeUs:{...parts,seal:2,fileSync:18}};
  function report(w) {
    const input = [first,w].map(row=>"SHEET_WRITE_US "+JSON.stringify(row)+"\n").join("") +
      "COLLAB_METRICS "+JSON.stringify(d);
    return spawnSync(process.execPath, [script], {input,encoding:"utf8"});
  }
  const {storageMs} = JSON.parse(report(second).stdout);
  assert.equal(storageMs.samples,2);
  assert.equal(storageMs.stages.seal.max,0.01);
  assert.equal(storageMs.slowest.seal,0.002);
  assert.equal(storageMs.slowest.fileSync,0.018);
  assert.notEqual(report(sample).status,0);
  assert.notEqual(report({...second,storeUs:{...second.storeUs,
    flush:0,syncQueue:0,syncReturn:0,publishQueue:0,publishReturn:0}}).status,0);
});

test("缓冲写入、文件同步与线程等待独立计时，分段必须完整且不能超过总耗时", () => {
  const legacy = {prepare:0,seal:0,create:0,write:1,fileSync:2,rename:0,
    directorySync:1,putComplete:0,checksum:0};
  const parts = {...legacy, flush:1, syncQueue:2, syncReturn:1, publishQueue:1, publishReturn:1};
  const args = ["--verify-sync"];
  const good = run({storeUs:parts},{},args);
  assert.equal(good.status,0);
  const {stages, slowest} = JSON.parse(good.stdout).storageMs;
  assert.equal(stages.syncQueue.p95,0.002);
  assert.equal(slowest.flush,0.001);
  assert.equal(slowest.fileSync,0.002);
  assert.equal(slowest.outside,0);
  assert.equal(run({storeUs:legacy}).status,0);
  for (const storeUs of [undefined,legacy,{...parts,flush:undefined},{...parts,syncQueue:-1},
    {...parts,publishQueue:0.5},{...parts,syncReturn:2}]) {
    const bad = run({storeUs},{},args);
    assert.notEqual(bad.status,0);
    assert.equal(bad.stdout,"");
  }
});

test("最慢百分之五按同一组写入累计，样本数向上取整", () => {
  const n = 21;
  const metrics = {...times,samples:n};
  const browser = {...delivery, pages:n, receipts:n, streams:Array(n).fill(1),
    results:[{...delivery.results[0],attempts:n}], ackMs:metrics, allVisibleMs:metrics,
    noticeMs:metrics, noticeAfterLastAckMs:metrics};
  const storage = {prepare:0,seal:0,create:0,write:0,fileSync:0,rename:0,
    directorySync:0,putComplete:0,checksum:0};
  const lines = Array.from({length:n}, (_,i)=>{
    const store = 10+i;
    const storeUs = i === 19 ? {...storage,fileSync:29} : i === 20 ?
      {...storage,fileSync:10,directorySync:19} : {...storage,write:store};
    return "SHEET_WRITE_US "+JSON.stringify({...sample,store,total:sample.total+i,storeUs});
  });
  const input = lines.reverse().join("\n")+"\nCOLLAB_METRICS "+JSON.stringify(browser);
  const result = spawnSync(process.execPath,[script,"--verify-store"],{input,encoding:"utf8"});
  assert.equal(result.status,0);
  const {slowestFivePercent:tail} = JSON.parse(result.stdout).storageMs;
  assert.equal(tail.samples,2);
  assert.equal(tail.total,0.059);
  assert.equal(tail.fileSync,0.039);
  assert.equal(tail.directorySync,0.019);
  assert.equal(tail.write,0);
  assert.equal(tail.outside,0.001);
});

test("普通协作日志按轮次配对回执和可见时间，拒绝缺失版本与混合校验", () => {
  const record = {...delivery, initial:1, receipts:2, roundsVerified:2, elapsedMs:50,
    ackMs:{samples:2,p50:10,p95:20,max:20}, allVisibleMs:{samples:2,p50:21,p95:25,max:25},
    results:[{base:1,attempts:1,ackMs:20,allVisibleMs:21},
      {base:2,attempts:1,ackMs:10,allVisibleMs:25,secret:"private"}]};
  const report = (change={}, opts=["--browser-only"]) => spawnSync(process.execPath,[script,...opts],
    {input:"COLLAB_METRICS "+JSON.stringify({...record,...change}),encoding:"utf8"});
  const result = report();
  assert.equal(result.status,0);
  assert.ok(!result.stdout.includes("private"));
  assert.deepEqual(JSON.parse(result.stdout).worst,{round:2,ackMs:10,allVisibleMs:25,lastPageAfterLastAckMs:15});
  for (const bad of [report({},[]),report({},["--browser-only","--verify-sync"]),report({initial:2}),
    report({receipts:1}),report({allVisibleMs:{...record.allVisibleMs,max:26}})]) {
    assert.notEqual(bad.status,0);
    assert.equal(bad.stdout,"");
  }
});
