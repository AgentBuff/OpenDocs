#!/usr/bin/env node

/**
 * Safe HTTP fault-injection smoke. It only sends malformed/stale requests and must never mutate
 * an artifact. Set OO_ARTIFACT_ID to a disposable document when testing the conflict path.
 */
const api = process.env.OO_API_URL ?? "http://127.0.0.1:8787";
const artifactId = process.env.OO_ARTIFACT_ID;
const json = async (url, options) => {
  const headers = new Headers(options?.headers);
  if (process.env.OO_DRILL_AUTHORIZATION) {
    if (new URL(url).hostname !== "127.0.0.1") throw new Error("恢复演练只访问本机临时服务");
    headers.set("authorization", process.env.OO_DRILL_AUTHORIZATION);
  }
  const response = await fetch(url, { ...options, headers, redirect: "error" });
  let body = null;
  try { body = await response.json(); } catch { /* error bodies may be empty */ }
  return { response, body };
};

const health = await json(`${api}/api/health`);
if (!health.response.ok || health.body?.status !== "ok") throw new Error("health check 失败");
const malformed = await json(`${api}/api/artifacts/not-an-id/transactions`, {
  method: "POST",
  headers: { "content-type": "application/json", "if-match": '"0"', "x-transaction-id": "fault-malformed" },
  body: JSON.stringify({ commands: "not-an-array" }),
});
if (![400, 404, 409, 422].includes(malformed.response.status)) {
  throw new Error(`malformed transaction 返回异常状态 ${malformed.response.status}`);
}

let conflict = "skipped";
if (artifactId) {
  const root = `${api}/api/artifacts/${encodeURIComponent(artifactId)}`;
  const snapshot = async () => {
    const result = await json(`${root}/snapshot`);
    if (!result.response.ok || result.body?.artifact?.payload?.kind !== "document" || !(result.body.artifact.revision > 0)) {
      throw new Error("需要已保存的临时文档");
    }
    return result.body;
  };
  const before = await snapshot();
  const transactionId = crypto.randomUUID();
  const stale = await json(`${root}/transactions`, {
    method: "POST",
    headers: {
      "content-type": "application/json",
      "if-match": '"0"',
      "x-transaction-id": transactionId,
    },
    body: JSON.stringify({
      protocolVersion: 1,
      transactionId,
      intentId: transactionId,
      artifactId,
      actorId: "dev-user",
      baseRevision: 0,
      origin: "local",
      // A nonempty envelope reaches revision validation. A nonexistent block
      // keeps the request harmless even if the guard regresses.
      commands: [{
        commandId: "probe",
        typeId: "document.replaceBlockText",
        payload: { type: "replaceBlockText", blockId: crypto.randomUUID(), content: { text: "", runs: [] } },
      }],
    }),
  });
  if (JSON.stringify(before) !== JSON.stringify(await snapshot())) {
    throw new Error("冲突请求后快照发生了变化");
  }
  if (stale.response.status !== 409 || stale.body?.code !== "version_conflict") {
    throw new Error(`stale revision 没有返回预期冲突状态：${stale.response.status}`);
  }
  conflict = stale.response.status;
}
console.log(JSON.stringify({ api, malformed: malformed.response.status, staleRevision: conflict }, null, 2));
