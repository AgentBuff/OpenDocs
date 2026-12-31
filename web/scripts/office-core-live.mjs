// Real local OIDC. Creates only synthetic QA artifacts and grants access to the
// supplied tenant member on one newly created file. Never changes Core roles.
import { chromium, expect } from "@playwright/test";
import assert from "node:assert/strict";
import { randomUUID, createHash } from "node:crypto";

const origin = "http://127.0.0.1:5174";
const core = "http://127.0.0.1:18000";
const tokenKey = "agentbuff.office.oidc.tokens.v1";
const { OFFICE_TEST_MEMBER: memberName, OFFICE_TEST_PASSWORD: memberPass,
  AGENTBUFF_TEST_PASSWORD: ownerPass, OFFICE_TEST_ADMIN: ownerName = "admin" } = process.env;
assert(memberName && memberPass && ownerPass && memberName !== ownerName);
const browser = await chromium.launch({ executablePath: process.env.CHROME_EXE });
const tag = "Office RC " + randomUUID().slice(0, 8);
const api = async (token, path, expected = 200, method = "GET", body, headers = {}) => {
  const res = await fetch(origin + "/api/" + path, {
    method, redirect: "error", signal: AbortSignal.timeout(20000),
    headers: { authorization: "Bearer " + token, ...(body ? {"content-type":"application/json"} : {}), ...headers },
    body: JSON.stringify(body),
  });
  assert([expected].flat().includes(res.status), method + " " + path + " HTTP " + res.status);
  if (res.status >= 400 || res.status === 204) return res.status;
  return path.includes("/export/") ? Buffer.from(await res.arrayBuffer()) : res.json();
};
async function signin(username, password) {
  const ctx = await browser.newContext({locale:"zh-CN", viewport:{width:1440,height:960}});
  const page = await ctx.newPage();
  page.setDefaultTimeout(30000);
  await page.goto(origin);
  await page.waitForURL(core + "/login**");
  await page.locator('input[name="username"]').fill(username);
  await page.locator('input[name="password"]').fill(password);
  await page.locator("#loginForm button[type=submit]").click();
  await page.locator(".topbar-avatar-btn").waitFor();
  const token = await page.evaluate(key => JSON.parse(localStorage.getItem(key)).accessToken, tokenKey);
  return { page, token, who: await api(token, "auth/me") };
}

async function run() {
  const owner = await signin(ownerName, ownerPass);
  const member = await signin(memberName, memberPass);
  assert.equal(owner.who.tenantId, member.who.tenantId);
  assert.deepEqual(member.who.roles, ["member"]);
  assert.notEqual(owner.who.userId, member.who.userId);
  const studio = await member.page.context().newPage();
  const [exchange] = await Promise.all([
    studio.waitForResponse(r => r.url().endsWith("/api/auth/oidc/exchange")),
    studio.goto("http://127.0.0.1:5175/"),
  ]);
  const payload = (await exchange.json()).data;
  const identity = JSON.parse(Buffer.from(payload.accessToken.split(".")[1], "base64url"));
  assert.equal(String(identity.sub), String(member.who.userId));
  await studio.waitForURL("http://127.0.0.1:5175/superagent**");
  await studio.close();
  console.log("PASS Office to Studio SSO", member.who.tenantId);
  const a = (path, ...args) => api(owner.token, "artifacts" + path, ...args);
  const m = (path, ...args) => api(member.token, "artifacts" + path, ...args);
  const folder = await a("/folders", 201, "POST", {name:tag,parentId:null});
  let doc;
  for (const [kind, format] of Object.entries({
    document:"docx", spreadsheet:"xlsx", presentation:"pptx", mindmap:"json", whiteboard:"json",
  })) {
    const meta = await a("", 201, "POST", {kind, title:tag+" "+kind});
    const base = "/"+meta.id;
    if (kind === "document") doc = base;
    await a(base+"/folder", 204, "PUT", {from:null,to:folder.id});
    assert.equal((await a(base+"/snapshot")).artifact.revision, 1);
    if (kind === "presentation") {
      await a(base+"/export/pptx",400);
      await owner.page.goto(origin+"/?doc="+meta.id);
      await owner.page.getByRole("button",{name:"创建首张幻灯片",exact:true}).first().click();
      await expect.poll(async () => (await a(base+"/snapshot")).artifact.payload.data.slides.length,
        {timeout:15000}).toBe(1);
    }
    const data = await a(base+"/export/"+format);
    if (format === "json") assert(JSON.parse(data.toString()));
    else assert.equal(data.subarray(0,2).toString(),"PK");
    await m(base+"/snapshot",[403,404]);
    await m(base+"/export/"+format,[403,404]);
    console.log("PASS create, file, export, private",kind,meta.id,data.length,createHash("sha256").update(data).digest("hex"));
  }
  assert(!JSON.stringify(await m("/folders")).includes(folder.id));
  const grant = doc+"/collaborators/"+member.who.userId;
  const directory = await a(doc+"/organization");
  assert(directory.members.some(u => String(u.userId) === String(member.who.userId)), "active member missing");
  try {
    await a(grant,204,"PUT",{role:"viewer"});
    assert.equal((await m(doc+"/access")).role,"viewer");
    await m(doc,403,"PATCH",{title:"not allowed"},{"if-match":'"1"'});
    await a(grant,204,"PUT",{role:"editor"});
    assert.equal((await m(doc+"/access")).role,"editor");
    const page = member.page;
    const url = origin+"/?doc="+doc.slice(1);
    await page.goto(url);
    const row = page.locator(".block-row__content").first();
    await row.click();
    const marker = "office-save-"+randomUUID().slice(0,8);
    await page.keyboard.type(marker);
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存",{timeout:20000});
    await page.reload();
    await expect(row).toHaveText(marker,{timeout:20000});
    const snapshot = (await m(doc+"/snapshot")).artifact;
    assert(JSON.stringify(snapshot).includes(marker));
    const rev = snapshot.revision;
    assert(rev > 1);
    const history = await a(doc+"/revisions");
    assert(history.some(item=>item.version===rev));
    assert(!JSON.stringify(await a(doc+"/revisions/1")).includes(marker));
    assert(JSON.stringify(await a(doc+"/revisions/"+rev)).includes(marker));
    assert((await m(doc+"/export/txt")).toString().includes(marker));
    await a(doc+"/revisions/1/restore",409,"POST",undefined,{"if-match":'"1"',"x-transaction-id":randomUUID()});
    assert.deepEqual((await a(doc+"/snapshot")).artifact,snapshot);
    if (process.env.OFFICE_TEST_SCREENSHOT) await page.screenshot({path:process.env.OFFICE_TEST_SCREENSHOT});
    await a(grant,204,"DELETE");
    await m(doc+"/snapshot",[403,404]);
    await m(doc+"/export/docx",[403,404]);
    await m(doc,[403,404],"PATCH",{title:"forbidden"},{"if-match":'"'+rev+'"'});
    assert.deepEqual((await a(doc+"/snapshot")).artifact,snapshot);
    console.log("PASS viewer, editor, save, reload, history, stale 409, revoke",rev);
    await a(grant,204,"PUT",{role:"editor"});
    assert.deepEqual((await m(doc+"/snapshot")).artifact,snapshot);
    await page.goto(origin);
    await page.locator(".topbar-avatar-btn").click();
    await page.getByRole("button",{name:"退出登录",exact:true}).click();
    await page.getByRole("button",{name:"退出统一登录",exact:true}).click();
    await page.getByTestId("sso-login-button").waitFor();
    assert.equal(await page.evaluate(key => localStorage.getItem(key),tokenKey),null);
    console.log("PASS restore grant and logout");
  } finally {
    await a(grant,[204,404],"DELETE");
  }
}

try { await run(); } finally { await browser.close(); }
