// Summarize a single shared-delivery profile run. Keep only counts and times.
import { createReadStream } from "node:fs";
import { stripVTControlCharacters } from "node:util";
import { createInterface } from "node:readline";

const flags = new Set(["--require-reuse", "--verify-snapshots", "--verify-store", "--verify-sync"]);
const browserOnly = process.argv.includes("--browser-only");
if (browserOnly && process.argv.slice(2).some(arg => flags.has(arg)))
  throw new Error("浏览器日志无法校验服务端存储或快照重试");
const file = process.argv.slice(2).find(arg => arg !== "--browser-only" && !flags.has(arg));
const input = file ? createReadStream(file) : process.stdin;
const writes = [];
const stages = ["queue", "authorize", "load", "preconditions", "engineInit", "execute",
  "metadata", "envelope", "encode", "store", "events", "commit", "history"];
const storage = ["prepare", "seal", "create", "write", "fileSync", "rename",
  "directorySync", "putComplete", "checksum"];
// Older writers include pending writes and scheduling in fileSync. Never
// combine that duration with isolated sync_all timings in one distribution.
const syncStages = ["flush", "syncQueue", "syncReturn", "publishQueue", "publishReturn"];
let splitSync;
const snapshotEvents = {retry:0, recovered:0, revision_conflict:0, protection_changed:0};
let delivery;
for await (const line of createInterface({input})) {
  // Playwright can prefix each stderr chunk, even inside one JSON line.
  const clean = stripVTControlCharacters(line).replaceAll("[WebServer] ", "");
  const event = clean.match(/SHEET_SNAPSHOT (\w+)/)?.[1];
  if (event) {
    if (!Object.hasOwn(snapshotEvents,event)) throw new Error("快照计数类型无效");
    snapshotEvents[event]++;
    continue;
  }
  const match = clean.match(/(SHEET_WRITE_US|COLLAB_METRICS) (\{.*\})/);
  if (!match) continue;
  const data = JSON.parse(match[2]);
  if (match[1] === "COLLAB_METRICS") {
    if (delivery) throw new Error("一次只汇总一份连续填写测试");
    delivery = data;
    continue;
  }
  if ("reused" in data && typeof data.reused !== "boolean") throw new Error("快照复用标记无效");
  if (![...stages, "total"].every(k => Number.isSafeInteger(data[k]) && data[k] >= 0))
    throw new Error("服务端耗时字段缺失或无效");
  const delta = data.total - stages.reduce((n,k) => n + data[k], 0);
  if (delta < 0 || delta > stages.length) throw new Error("各阶段耗时与总耗时不符");
  if ("storeUs" in data) {
    const parts = data.storeUs;
    if (!parts || !storage.every(k => Number.isSafeInteger(parts[k]) && parts[k] >= 0))
      throw new Error("存储分段缺失或无效");
    const split = syncStages.some(k => Object.hasOwn(parts, k));
    if (split && !syncStages.every(k => Number.isSafeInteger(parts[k]) && parts[k] >= 0))
      throw new Error("文件同步分段缺失或无效");
    if (splitSync !== undefined && splitSync !== split) throw new Error("不能混用不同的文件同步计时口径");
    splitSync = split;
    const accounted = split ? storage.concat(syncStages) : storage;
    const outside = data.store - accounted.reduce((n,k) => n + parts[k], 0);
    if (outside < 0) throw new Error("存储分段超过本笔存储总耗时");
    // Outside includes releasing the model and dispatching a decode before put.
    parts.outside = outside;
  }
  writes.push({...data, processing: data.total - data.queue});
}
if (!delivery || !Array.isArray(delivery.errors) || delivery.errors.length ||
    !Array.isArray(delivery.results) || !Array.isArray(delivery.streams) ||
    !Number.isSafeInteger(delivery.receipts) || delivery.receipts < 1 ||
    delivery.receipts !== delivery.pages * delivery.roundsVerified ||
    (browserOnly ? writes.length !== 0 : writes.length !== delivery.receipts) ||
    delivery.streams.length !== delivery.pages || delivery.streams.some(n => n !== 1) ||
    delivery.results.length !== delivery.roundsVerified ||
    delivery.results.some(r => r.attempts !== delivery.pages)) {
  throw new Error("写入记录、回执或订阅通知不完整");
}
function distribution(values, divisor = 1) {
  const sorted = values.sort((a,b) => a-b);
  const percentile = p => sorted[Math.ceil(sorted.length*p)-1] / divisor;
  return {p50:percentile(.5), p95:percentile(.95), max:percentile(1)};
}
// Subtract timestamps within each round. Subtracting two independent P95s
// would combine different writes and can hide the slowest observer.
const remaining = delivery.results.map(({ackMs, allVisibleMs}) => {
  if (![ackMs, allVisibleMs].every(n => Number.isSafeInteger(n) && n >= 0))
    throw new Error("每轮最终同步计时缺失");
  return allVisibleMs - ackMs;
});
function browserTimes(key, expected = delivery.receipts) {
  const {samples, p50, p95, max} = delivery[key] ?? {};
  if (samples !== expected || ![samples, p50, p95, max].every(Number.isSafeInteger) ||
      samples < 1 || p50 > p95 || p95 > max || (p50 < 0 && key !== "noticeAfterLastAckMs")) {
    throw new Error("浏览器计时不完整 " + key);
  }
  return {samples, p50, p95, max};
}
const {pages, historyRows, roundsVerified, receipts, elapsedMs} = delivery;
const readStatuses = {200:delivery.readStatuses[200] ?? 0, 409:delivery.readStatuses[409] ?? 0};
if (![pages, historyRows, roundsVerified, receipts, elapsedMs, ...Object.values(readStatuses)]
      .every(n => Number.isSafeInteger(n) && n >= 0)) throw new Error("计数无效");
// Ordinary runs have no server spans. Keep receipt and visibility times
// paired by round so a slow start cannot be mistaken for a slow UI refresh.
function reportBrowser() {
  const ackMs = browserTimes("ackMs"), allVisibleMs = browserTimes("allVisibleMs");
  const snapshotMs = browserTimes("snapshotMs", readStatuses[200] + readStatuses[409]);
  const rounds = delivery.results.map((r, i) => {
    if (!Number.isSafeInteger(delivery.initial) || delivery.initial < 1 ||
        r.base !== delivery.initial + i * pages || r.ackMs > elapsedMs || r.allVisibleMs > elapsedMs)
      throw new Error("轮次基准版本或计时无效");
    return {round: i + 1, ackMs: r.ackMs, allVisibleMs: r.allVisibleMs, lastPageAfterLastAckMs: remaining[i]};
  });
  const worst = rounds.reduce((a,b) => a.allVisibleMs >= b.allVisibleMs ? a : b);
  if (worst.allVisibleMs !== allVisibleMs.max || !rounds.some(r => r.ackMs === ackMs.max) ||
      rounds.some(r => r.ackMs > ackMs.max)) throw new Error("轮次计时与汇总不符");
  console.log(JSON.stringify({scope: "browser", pages, historyRows, receipts, roundsVerified,
    elapsedMs, readStatuses, snapshotMs, ackMs, allVisibleMs, worst, rounds}, null, 2));
}

if (browserOnly) reportBrowser();
else reportProfile();

function reportProfile() {
  // Older builds do not report reuse. Distinguish missing data from zero hits.
  const tracked = writes.filter(w => "reused" in w);
  if (tracked.length && tracked.length !== writes.length) throw new Error("快照复用标记不完整");
  const reusedHeads = tracked.length ? tracked.filter(w => w.reused).length : null;
  if (process.argv.includes("--require-reuse") && !reusedHeads)
    throw new Error("本次测试没有实际复用已校验的快照，请检查数据规模与并发写入条件");
  function loadByReuse(reused) {
    const samples = tracked.filter(w => w.reused === reused).map(w => w.load);
    return samples.length ? {samples:samples.length, ...distribution(samples, 1000)} : null;
  }
  // Nested timings are already included in store. Retain the actual breakdown
  // of the slowest write rather than adding unrelated high percentiles.
  const measured = writes.filter(w => w.storeUs);
  if ((measured.length || process.argv.includes("--verify-store")) && measured.length !== writes.length)
    throw new Error("本次测试的存储分段不完整");
  if (process.argv.includes("--verify-sync") && (!splitSync || measured.length !== writes.length))
    throw new Error("本次测试缺少独立的文件同步计时");
  const sections = [...storage, ...(splitSync ? syncStages : []), "outside"];
  // Sum stages of the *same* slowest 5% of puts (rounded up). A single
  // maximum cannot tell whether a stage repeatedly delayed the other writers.
  const tail = measured.slice().sort((a,b) => b.store - a.store).slice(0, Math.ceil(measured.length / 20));
  const slowest = tail[0];
  const storageMs = slowest ? {
    samples: measured.length,
    stages: Object.fromEntries(sections.map(k => [k, distribution(measured.map(w => w.storeUs[k]), 1000)])),
    slowestFivePercent: {samples: tail.length, total: tail.reduce((sum,w) => sum+w.store,0)/1000,
      ...Object.fromEntries(sections.map(k => [k, tail.reduce((sum,w) => sum+w.storeUs[k],0)/1000]))},
    slowest: {total: slowest.store / 1000,
      ...Object.fromEntries(sections.map(k => [k, slowest.storeUs[k] / 1000]))},
  } : null;
  const {intermediateNotices,overlappingReads} = delivery;
  if ([intermediateNotices,overlappingReads].some(v => v !== undefined) &&
      ![intermediateNotices,overlappingReads].every(v=>Number.isSafeInteger(v) && v>=0))
    throw new Error("中间版本通知和并发读取计数不完整");
  // For pinned, stable-roster runs, every retry either recovers the request or
  // ends in a revision conflict. Require explicit opt-in for this invariant:
  // older server binaries did not emit diagnostic events.
  const checkReads = process.argv.includes("--verify-snapshots");
  if (checkReads && (intermediateNotices === undefined ||
      snapshotEvents.retry !== snapshotEvents.recovered + snapshotEvents.revision_conflict ||
      snapshotEvents.protection_changed !== 0 || snapshotEvents.revision_conflict !== readStatuses[409] ||
      readStatuses[200] + readStatuses[409] !== delivery.snapshotMs.samples))
    throw new Error("读取冲突、恢复计数或保护规则不符合固定名单场景");
  console.log(JSON.stringify({pages, historyRows, roundsVerified, receipts, elapsedMs, reusedHeads,
    intermediateNotices, overlappingReads,
    snapshotEvents:checkReads ? snapshotEvents : null,
    reusedLoadMs:loadByReuse(true), coldLoadMs:loadByReuse(false),
    storageMs,
    serverMs:Object.fromEntries([...stages,"processing","total"].map(key => [key,distribution(writes.map(w => w[key]), 1000)])),
    ackMs:browserTimes("ackMs"), snapshotMs:browserTimes("snapshotMs",delivery.snapshotMs.samples),
    readStatuses, allVisibleMs:browserTimes("allVisibleMs"), noticeMs:browserTimes("noticeMs"),
    lastPageAfterLastAckMs:{samples:remaining.length, ...distribution(remaining)},
    noticeAfterLastAckMs:browserTimes("noticeAfterLastAckMs")}, null, 2));
}
