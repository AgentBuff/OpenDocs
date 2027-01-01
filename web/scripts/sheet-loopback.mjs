// Isolated loopback identity and process helpers for encrypted Office tests.
import { spawn } from "node:child_process";
import { generateKeyPairSync } from "node:crypto";
import { once } from "node:events";
import { createServer } from "node:net";
import { join, resolve } from "node:path";
import { setTimeout as sleep } from "node:timers/promises";
import { sheetIssuer } from "../apps/editor/e2e/support/sheetIdentity.ts";

const {privateKey, publicKey} = generateKeyPairSync("rsa", {modulusLength: 2048});
process.env.SHEET_TEST_KEY = privateKey.export({type:"pkcs8",format:"pem"}).toString();
const env = Object.fromEntries(Object.entries(process.env).filter(([k]) =>
  !k.startsWith("CORE_") && !k.startsWith("OO_") && !k.startsWith("SHEET_")));
env.CORE_ISSUER = sheetIssuer;
env.CORE_JWKS_URI = sheetIssuer + "/.well-known/jwks.json";
env.OO_DIRECTORY_FILE = resolve(import.meta.dirname, "../apps/editor/e2e/support/directory.json");
env.RUST_LOG = "warn";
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

function startIssuer() {
  const jwk = {...publicKey.export({format:"jwk"}),kid:"sheet-test",use:"sig",alg:"RS256"};
  return spawn(process.execPath,[join(import.meta.dirname,"sheet-test-issuer.mjs")],
    {env:{...env,SHEET_TEST_JWK:JSON.stringify(jwk)},stdio:"inherit"});
}

export {env, startIssuer, waitFor, unusedPort, stop};
