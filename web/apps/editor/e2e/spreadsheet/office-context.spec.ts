import { readXlsxSheets } from "../support/workbookExport.js";
import { textCases, original, replacement, selectSample, verifyTextReview } from "../support/studioTextReview.js";
import { checkTree } from "../support/mindmapRouting.js";
import { randomUUID } from "node:crypto";
import { expect, test, type APIRequestContext, type APIResponse } from "@playwright/test";
import { apiRoot as root } from "../support/fixtures.js";
import { sheetHeaders, sheetSession } from "../support/sheetIdentity.js";

const both = { apps: ["office", "studio"] };
const owner = () => sheetHeaders("dev-user", both);
const consume = (request: APIRequestContext, reference: string, headers = owner()) =>
  request.post(root + "/office-context/consume", { data: { reference }, headers });

// UUIDs can contain the same digits as protected cells. Validate the ID
// separately and inspect every other response field for leaked content.
async function rejectionBody(response: APIResponse) {
  const { requestId, ...body } = await response.json();
  expect(requestId).toMatch(/^err-[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/);
  expect(body).toEqual({error:expect.any(String),code:expect.any(String),retryable:false});
  return JSON.stringify(body);
}

async function create(request: APIRequestContext, kind = "spreadsheet") {
  const response = await request.post(root + "/artifacts", { data: { kind, title: kind === "mindmap" ? "年度研发规划" : "内部预算-0101" } });
  expect(response.ok()).toBeTruthy();
  const { id } = await response.json();
  const url = root + "/artifacts/" + id;
  const issue = (headers = owner(), revision = 1, reviewCells?: string[], sourceRanges?: SourceRange[]) => request.post(url + "/agent-context", {
    headers, data: { title: "内部预算", selectionText: "模拟选区", metadata: { artifactId: id, format: "sheet", revision, sheetId:"sheet-1", anchor:"B2:D12", range:"B2:D12", reviewCells, sourceRanges } },
  });
  return { id, url, issue };
}

type SourceRange = {sheetId:string;range:string};
const source = (range:string) => ({sheetId:"detail",range});
const crossFormula = "=SUM('销售 明细'!B2:B3)";
async function seedSources(request:APIRequestContext,id:string,url:string) {
  const tx=randomUUID();
  const result=await request.post(url+"/transactions",{
    headers:{"if-match":'"1"',"x-transaction-id":tx},
    data:{protocolVersion:1,transactionId:tx,intentId:randomUUID(),artifactId:id,actorId:"dev-user",origin:"local",baseRevision:1,
      commands:[
        {type:"createSheet",id:"detail",name:"销售 明细"},
        {type:"setCell",sheetId:"sheet-1",row:1,column:1,value:100},
        {type:"setCell",sheetId:"detail",row:1,column:1,value:40},
        {type:"setCell",sheetId:"detail",row:2,column:1,value:65},
        {type:"setCell",sheetId:"detail",row:3,column:1,value:7654321},
        {type:"setCell",sheetId:"detail",row:1,column:2,formula:"=B4"},
        {type:"setCell",sheetId:"detail",row:2,column:2,formula:"=IF(TRUE,B2,'sheet-1'!B2)"},
        {type:"setRowLayout",sheetId:"detail",startRow:4,endRow:4,hidden:true},
      ].map(payload=>({commandId:randomUUID(),typeId:"spreadsheet."+payload.type,payload}))},
  });
  expect(result.ok(),await result.text()).toBeTruthy();
}

test.skip(!process.env.SHEET_TEST_KEY, "需要隔离的 Office 和 Studio 测试身份");

for (const [kind, format] of Object.entries({
  spreadsheet: "sheet", document: "doc", presentation: "deck", mindmap: "mindmap", whiteboard: "whiteboard",
})) {
  test(kind + " 只传一次性引用，地址和浏览器交接缓存不含标题与选区", async ({ browser, request, baseURL }) => {
    const { id, url } = await create(request, kind);
    const page = await browser.newPage({ baseURL, ...sheetSession("dev-user", both) });
    try {
      // Never contact a live Studio while exercising the real window.open action.
      await page.context().route("**/superagent**", route => route.fulfill({ contentType: "text/html", body: "Studio" }));
      await page.goto("/?doc=" + id + (kind === "spreadsheet" ? "#sheet=sheet-1&range=B2%3AD12" : ""));
      if (kind === "spreadsheet") {
        await expect(page.getByRole("button", { name: "名称框", exact: true })).toHaveText("B2");
        await expect(page.locator(".ss-grid__cell.is-selected")).toHaveCount(33);
        const cell = page.locator('[data-cell="1:1"]');
        await cell.dblclick();
        const input = page.locator(".ss-grid__editor");
        await input.fill("=145+996");
        await input.press("Enter");
        await expect(cell).toHaveText("1141");
        await expect.poll(async () => (await (await request.get(url)).json()).version).toBe(2);
        await cell.click();
      }
      const [tab, created] = await Promise.all([
        page.context().waitForEvent("page"),
        page.waitForResponse(res => res.url().endsWith("/agent-context"), { timeout: 8000 }),
        page.getByRole("button", { name: "问 Studio" }).click(),
      ]);
      expect(created.status()).toBe(200);
      await tab.waitForURL("**/superagent**");
      const params = new URL(tab.url()).searchParams;
      const { reference } = await created.json();
      expect(params.get("office_ref")).toBe(reference);
      expect(Array.from(params.keys())).toEqual(["office_ref"]);
      expect(await tab.evaluate(() => window.opener === null)).toBeTruthy();
      expect(await page.evaluate(() => localStorage.getItem("agentbuff.pending_agent_context"))).toBeNull();
      const response = await consume(request, reference);
      expect(response.status(), await response.text()).toBe(200);
      expect(response.headers()["cache-control"]).toContain("no-store");
      const body = await response.json();
      expect(body.metadata).toMatchObject({ artifactId: id, format });
      if (kind === "spreadsheet") {
        expect(body.metadata).toMatchObject({ anchor: "B2", sheetId: "sheet-1", revision: 2 });
        expect(body.selectionText).toBe("=145+996");
      }
      expect((await consume(request, reference)).status()).toBe(403);
    } finally {
      await page.context().close();
      await request.delete(url);
    }
  });
}

test("选区引用绑定租户、账号和应用权限，重复发送只有一笔成功", async ({request}) => {
  const { url, issue } = await create(request);
  try {
    expect((await issue(sheetHeaders("dev-user"))).status()).toBe(403);
    const { reference } = await (await issue()).json();
    expect(reference).toBeTruthy();
    for (const headers of [sheetHeaders("guest", both), sheetHeaders("dev-user", {...both, tid: "elsewhere"}),
      sheetHeaders("dev-user", {...both, testEnabledApps: ["office"]}), sheetHeaders("dev-user")]) {
      expect((await consume(request, reference, headers)).status()).toBe(403);
    }
    const results = await Promise.all([consume(request, reference),consume(request, reference)]);
    expect(results.map(r=>r.status()).sort()).toEqual([200,403]);
  } finally { await request.delete(url); }
});

test("发送前撤权、禁止复制或开启整行隐私都使旧引用失效", async ({ request }) => {
  const { url, issue } = await create(request);
  const editor = sheetHeaders("design-01", both);
  const member = url + "/collaborators/design-01";
  try {
    const invite = await request.put(member, { data: { role: "editor" } });
    expect(invite.ok(), await invite.text()).toBeTruthy();
    const first = await (await issue(editor)).json();
    expect(first.reference).toBeTruthy();
    expect((await request.delete(member)).ok()).toBeTruthy();
    expect((await consume(request, first.reference, editor)).status()).toBe(403);
    const second = await (await issue()).json();
    const security = await (await request.get(url + "/security")).json();
    expect((await request.put(url + "/security", {data: {...security, allowCopy:false}})).ok()).toBeTruthy();
    expect((await consume(request, second.reference)).status()).toBe(403);
    expect((await issue()).status()).toBe(403);
    expect((await request.put(url + "/security", {data: {...security,version:1}})).ok()).toBeTruthy();
    const third = await (await issue()).json();
    expect(third.reference).toBeTruthy();
    const policy = await request.patch(url + "/spreadsheet-protections", { data: {
      sheetId:"sheet-1",column:0,wholeRow:true,enabled:true,expectedVersion:0,expectedRevision:1,
    } });
    expect(policy.ok(),await policy.text()).toBeTruthy();
    expect((await consume(request, third.reference)).status()).toBe(403);
    expect((await issue()).status()).toBe(403);
  } finally { await request.delete(url); }
});

test("文件更新后不把旧选区发送给 Studio", async ({request}) => {
  const {id,url,issue} = await create(request);
  try {
    const { reference } = await (await issue()).json();
    expect(reference).toBeTruthy();
    const transactionId = crypto.randomUUID();
    const response = await request.post(url + "/transactions", {
      headers: { "if-match": '"1"', "x-transaction-id": transactionId },
      data: {
        protocolVersion:1, artifactId:id, baseRevision:1, actorId:"context-test", origin:"local", transactionId,
        intentId:crypto.randomUUID(),commands:[{commandId:crypto.randomUUID(),typeId:"spreadsheet.setCell",
          payload:{type:"setCell",sheetId:"sheet-1",row:0,column:0,value:100,attrs:{}}}],
      },
    });
    expect(response.ok(),await response.text()).toBeTruthy();
    expect((await consume(request,reference)).status()).toBe(409);
    expect((await issue()).status()).toBe(409);
  } finally {await request.delete(url);}
});

// Supply the Studio Vite output to exercise both real browser bundles. Intercept all
// Studio traffic; only Office traffic goes to the isolated Office test service.
const topicName = "产品体验";
const proposedTopics = ["跨端同步", "隐私填报", "导出验收"];
const renameTo = "协作体验";
const node = (nodeId: string, parentId: string | null, text: string, index = 0) => ({
  type: "addNode", nodeId, parentId, content: { text, runs: [] }, attrs: {}, index,
});

async function mapTransaction(request: APIRequestContext, url: string, baseRevision: number,
    commands: { type: string; [field: string]: unknown }[], headers = owner()) {
  const transactionId = randomUUID();
  const result = await request.post(url + "/transactions", {
    headers: { ...headers, "x-transaction-id": transactionId, "If-Match": JSON.stringify(String(baseRevision)) },
    data: { protocolVersion: 1, intentId: transactionId, transactionId, artifactId: url.split("/").at(-1),
      actorId: "test-mindmap", origin: "local", baseRevision,
      commands: commands.map(payload => ({ typeId: "mindmap." + payload.type, commandId: randomUUID(), payload })),
    },
  });
  expect(result.status(), await result.text()).toBe(200);
}

async function seedMap(request: APIRequestContext, url: string, collapsed = false) {
  await mapTransaction(request, url, 1, [
    node("plan", null, "2026 年度研发规划"), node("engine", "plan", "核心引擎"),
    node("ux", "plan", topicName, 1), node("outline", "ux", "思维导图大纲模式"),
    node("qa", "plan", "质量保障", 2),
    ...(collapsed ? [{ type: "setNodeCollapsed", nodeId: "ux", collapsed: true }] : []),
  ]);
}

const studioDist = process.env.OO_STUDIO_TEST_DIST;
const stepFormula="=SEQUENCE(2,2,10,B2)";
async function seedRecalculation(request:APIRequestContext,id:string,url:string,scalar=false) {
  const tx=randomUUID();
  const result=await request.post(url+"/transactions",{
    headers:{"if-match":'"1"',"x-transaction-id":tx},
    data:{protocolVersion:1,transactionId:tx,intentId:randomUUID(),artifactId:id,actorId:"dev-user",origin:"local",baseRevision:1,
      commands:[
        {type:"setCell",sheetId:"sheet-1",row:1,column:1,value:100},
        ...scalar ? [
          {type:"setCell",sheetId:"sheet-1",row:1,column:2,formula:"=B2*2"},
          {type:"setCell",sheetId:"sheet-1",row:1,column:3,formula:"=C2+B2"},
          {type:"setCell",sheetId:"sheet-1",row:2,column:2,formula:"=IF(B2>0,1,0)"},
        ] : [{type:"setCell",sheetId:"sheet-1",row:2,column:2,formula:stepFormula}],
      ].map(payload=>({commandId:randomUUID(),typeId:"spreadsheet."+payload.type,payload}))},
  });
  expect(result.ok(),await result.text()).toBeTruthy();
}

if (studioDist) for (const scenario of ["send", "revoked", "edit", "formula", "formula-batch", "formula-array", "formula-cross", "recalculate", "scalar-recalculate", "batch", "invalid-batch", "rename", "expand", "invalid-map", ...textCases.map(item=>item.kind)]) {
  const sample = textCases.find(item=>item.kind===scenario);
  const revoked = scenario === "revoked";
  const batch = scenario === "batch" || scenario === "invalid-batch";
  const invalidBatch = scenario === "invalid-batch";
  const mixed = scenario === "formula-batch";
  const array = scenario === "formula-array";
  const cross = scenario === "formula-cross";
  const formula = scenario === "formula" || mixed || array || cross;
  const scalar = scenario === "scalar-recalculate";
  const recalc = scenario === "recalculate" || scalar;
  const edit = scenario === "edit" || batch || formula || recalc;
  const sheetPrompt = cross ? "在 B2 插入公式，汇总销售 明细的 B2 到 B3" : array ? "在 C3 输入动态数组公式，用 B2 为起点，每次加 5，填满 C3:D4" : formula ? (mixed ? "把 B3 填为 50，B4 求和，C4 计算 B4 的 15%" : "在 B4 用公式求 B2 至 B3 的和") : batch ? "把 B2 改成 120，在 C4 填编号 0012，D3 填已核对" : "把 B2 改成 120";
  const map = ["rename", "expand", "invalid-map"].includes(scenario);
  const expand = scenario === "expand";
  const invalid = scenario === "invalid-map";
  const mapAction = expand ? "追加三个子主题" : invalid ? "带有额外目标字段时只显示建议" : "重命名选中主题";
  test(scalar ? "Studio 普通公式多级重算、定位、确认、刷新和撤销重做" : recalc ? "Studio 已有数组同范围重算逐格对照、定位、保存和撤销" : cross ? "Studio 跨表只读来源定位、确认、刷新、撤销重做" : sample ? "Studio 文字提案 · "+sample.title+"，预览后保存并跨刷新撤销重做" : map ? "Studio 脑图" + mapAction : array ? "Studio 动态数组逐格审阅、确认、刷新、撤销与重做" : formula ? (mixed ? "Studio 公式与数值一起试算、保存并整批撤销" : "Studio 单格公式定位、试算、重开与修改来源后重算") : batch ? (invalidBatch ? "Studio 批量回复含截断未发送的选中格时只显示建议" : "Studio 多格提案逐格定位，一次确认，刷新后整批撤销重做") : edit ? "Studio 提议 B2 改为 120，断网保留预览，成功保存才回执，刷新可撤销" : "Studio 在发送时读取选区" + (revoked ? "，撤权后停止" : "，只提交一次"), async ({ browser, request, baseURL }) => {
    const { id, url, issue } = await create(request, sample?.kind ?? (map ? "mindmap" : "spreadsheet"));
    const office = edit || map || sample ? await browser.newPage({baseURL, ...sheetSession("dev-user", both)}) : null;
    const cell = office?.locator('[data-cell="1:1"]');
    let reference: string;
    if (office && cell) {
      await office.context().route("**/superagent**", route => route.fulfill({ body:"Studio" }));
      if (sample) {
        await selectSample(office,request,id,url,sample);
      } else if (map) {
        await seedMap(request, url);
        await office.goto("/?doc=" + id + "#node=ux");
        await expect(office.locator(".mindmap-node.is-selected")).toContainText(topicName);
      } else if (recalc) {
        await seedRecalculation(request,id,url,scalar);
        await office.goto("/?doc=" + id + "#sheet=sheet-1&range=B2%3AD4");
        await expect(cell).toHaveText("100");
        await expect(office.locator(".ss-grid__cell.is-selected")).toHaveCount(9);
      } else if (cross) {
        await seedSources(request,id,url);
        await office.goto("/?doc=" + id + "#sheet=detail&range=B2");
        await expect(cell).toHaveText("40");
        await cell.click();
        await office.locator('[data-cell="2:1"]').click({modifiers:["Shift"]});
        const sources = office.getByRole("button",{name:"管理跨表来源"});
        await sources.click();
        await office.getByRole("button",{name:"将选区添加为只读来源"}).click();
        await expect(office.getByRole("button",{name:"问 Studio"})).toBeDisabled();
        await office.locator(".ss__sheet-tab").first().click();
        await expect(cell).toHaveText("100");
        await cell.click();
        await expect(sources).toHaveText("1");
      } else {
        await office.goto("/?doc=" + id + "#sheet=sheet-1&range=B2");
        await cell.dblclick();
        const editor = office.locator(".ss-grid__editor");
        await editor.fill("100");
        await editor.press("Enter");
        await expect(cell).toHaveText("100");
        await expect.poll(async () => (await (await request.get(url)).json()).version).toBe(2);
        await cell.click();
        if (batch || formula) {
          if (invalidBatch) {
            // D18 is in the selection but omitted by the 16-row context limit.
            await office.goto("/?doc=" + id + "#sheet=sheet-1&range=B2%3AD18");
            await office.reload();
            await expect(office.locator('[data-cell="2:2"]')).toHaveClass(/is-selected/);
          } else await office.locator('[data-cell="3:3"]').click({modifiers:["Shift"]});
        }
      }
      const [issued] = await Promise.all([
        office.waitForResponse(r => r.url().endsWith("/agent-context")),
        office.getByRole("button",{name:"问 Studio"}).click(),
      ]);
      reference=(await issued.json()).reference;
    } else reference=(await (await issue()).json()).reference;
    expect(reference).toBeTruthy();
    const page = await browser.newPage({ extraHTTPHeaders: {}, storageState: { cookies: [], origins: [] } });
    const accessToken = owner().Authorization.slice("Bearer ".length);
    let reads = 0;
    const prompts: string[] = [];
    try {
      await page.addInitScript(token => localStorage.setItem("agentbuff_studio_oidc_tokens_v1",
        JSON.stringify({ accessToken:token, tokenType:"Bearer", obtainedAt:Date.now() })), accessToken);
      await page.route("**/*", async route => {
        const req = route.request();
        const target = new URL(req.url());
        if (target.origin !== "http://127.0.0.1:15941") return route.abort();
        const path = target.pathname;
        if (path === "/superagent") return route.fulfill({ path:studioDist + "/index.html" });
        if (/^\/assets\/[\w.-]+$/.test(path)) return route.fulfill({ path:studioDist + path });
        if (path === "/office/api/office-context/consume") {
          reads++;
          const { authorization } = await req.allHeaders();
          expect(authorization === "Bearer " + accessToken).toBeTruthy();
          const response = await consume(request, req.postDataJSON().reference, { Authorization:authorization });
          return route.fulfill({response});
        }
        if (path.startsWith("/office/api/office-context/proposals/")) {
          const { authorization } = await req.allHeaders();
          expect(authorization === "Bearer " + accessToken).toBeTruthy();
          const response = await request.fetch(root + path.substring("/office/api".length),{
            headers:{Authorization:authorization}, method:req.method(),data:req.postData() ? req.postDataJSON() : undefined,
          });
          return route.fulfill({ response });
        }
        if (path.endsWith("/run")) {
          prompts.push(req.postDataJSON().input);
          const reply = sample ? JSON.stringify({[sample.field]:replacement}) : map ? JSON.stringify(expand ? { children: proposedTopics } :
            invalid ? { rename: renameTo, nodeId: "qa" } : { rename: renameTo }) :
            cross ? JSON.stringify({cell:"B2",formula:crossFormula}) :
            array ? JSON.stringify({cell:"C3",formula:"=SEQUENCE(2,2,B2,5)"}) :
            mixed ? JSON.stringify({cells:[{cell:"C4",formula:"=B4*0.15"},{cell:"B4",formula:"=SUM(B2:B3)"},{cell:"B3",value:50}]}) :
            formula ? JSON.stringify({cell:"B4",formula:"=SUM(B2:B3)"}) :
            batch ? JSON.stringify({cells:[{cell:"B2",value:120},{cell:"C4",value:"0012"},
              {cell:invalidBatch ? "D18" : "D3",value:"已核对"}]}) :
            edit ? JSON.stringify({cell:"B2",value:120}) : "ok";
          return route.fulfill({contentType:"text/event-stream", body:"event: text\ndata: "+reply+"\n\nevent: done\ndata: "+reply+"\n\n"});
        }
        const data = path.endsWith("/me") ? {id:1, username:"demo", roles:[], permissions:[]} :
          path.endsWith("/agents") ? [{id:7,status:1,name:"演示",identifier:"platform-superagent",isBuiltin:true}] :
          path.endsWith("/sessions") && req.method()==="POST" ? {id:8,agentId:7,title:"demo"} : [];
        await route.fulfill({json:{code:0,data}});
      });
      await page.goto("http://127.0.0.1:15941/superagent?office_ref=" + reference);
      await expect(page.getByText(/Office 选区 · 发送时读取/)).toBeVisible();
      expect(page.url()).not.toContain(reference);
      expect(reads).toBe(0);
      if (revoked) {
        const security = await (await request.get(url + "/security")).json();
        expect((await request.put(url + "/security",{data:{...security,allowCopy:false}})).ok()).toBeTruthy();
      }
      if (sample) await page.locator("textarea:visible").last().fill(sample.title);
      if (map) await page.locator("textarea:visible").last().fill(expand ? "追加三个子主题" : "将本主题改名为协作体验");
      if (edit) await page.locator("textarea:visible").last().fill(sheetPrompt);
      await page.locator("textarea:visible").last().press("Enter");
      if (revoked) {
        await expect(page.getByText(/选区已失效或当前账号无权读取/)).toBeVisible();
        expect(prompts).toHaveLength(0);
      } else {
        await expect.poll(() => prompts.length).toBe(1);
        expect(prompts[0]).toContain(sample ? original : map ? topicName : edit ? "100" : "模拟选区");
        if (sample && office) {
          expect(prompts[0]).toContain('{"'+sample.field+'"');
          await verifyTextReview(office,page,request,url,sample);
        } else if (map && office) {
          expect(prompts[0]).toContain("思维导图大纲模式");
          expect(prompts[0]).toContain('{"rename"');
          expect(prompts[0]).not.toContain("RequestId:");
          const offer = page.getByRole("button", { name: "发送到脑图预览" });
          const version = async () => (await (await request.get(url)).json()).version;
          if (invalid) {
            await expect(page.getByText("仅供参考，未修改文件")).toBeVisible();
            await expect(offer).toHaveCount(0);
            expect(await version()).toBe(2);
          } else {
            await offer.click();
            await office.bringToFront();
            const geometry = async () => {
              const {artifact} = await (await request.get(url + "/snapshot")).json();
              await checkTree(office, artifact.payload.data);
            };
            const preview = office.getByRole("complementary", { name: "Studio 脑图修改预览" });
            await expect(preview).toContainText(topicName, { timeout: 10000 });
            const texts = office.locator(".mindmap-node__text");
            const proposed = expand ? proposedTopics : [renameTo];
            for (const value of proposed) {
              await expect(preview).toContainText(value);
              await expect(texts.filter({ hasText: value })).toHaveCount(0);
            }
            await office.locator('[data-node-id="qa"]').click();
            await preview.getByRole("button", {name: "定位主题"}).click();
            await expect(office.locator(".mindmap-node.is-selected")).toContainText(topicName);
            expect(await version()).toBe(2);
            await test.info().attach("mindmap-" + scenario + ".png", { body: await office.screenshot({path: process.env.OO_MAP_EVIDENCE ? process.env.OO_MAP_EVIDENCE + "-" + scenario + ".png" : undefined}), contentType: "image/png" });
            if (scenario === "rename") {
              const desktop = office.viewportSize()!;
              await office.setViewportSize({ width: 320, height: 800 });
              await expect(preview).toBeInViewport({ ratio: 1 });
              for (const button of await preview.getByRole("button").all()) {
                await expect(button).toBeInViewport({ ratio: 1 });
              }
              await preview.getByRole("button", {name: "定位主题"}).click();
              await expect(office.locator(".mm-inspector-shell")).toHaveCount(0);
              const target = office.locator('[data-node-id="ux"].is-selected');
              await expect(target).toBeInViewport({ratio: 1});
              await target.click({ trial: true });
              if (process.env.OO_MAP_EVIDENCE) await office.screenshot({path: process.env.OO_MAP_EVIDENCE + "-mobile.png"});
              await office.setViewportSize(desktop);
            }
            await preview.getByRole("button", { name: "确认并保存" }).click();
            await expect(preview).toHaveCount(0);
            await expect(page.getByText("原画布已采纳")).toBeVisible({ timeout: 10000 });
            for (const value of proposed) await expect(texts.filter({hasText:value})).toHaveCount(1);
            expect(await version()).toBe(3);
            await geometry();
            await office.reload();
            for (const value of proposed) await expect(texts.filter({hasText:value})).toHaveCount(1);
            await expect(texts.filter({hasText:"质量保障"})).toHaveCount(1);
            await geometry();
            await office.getByRole("button", { name: "撤销", exact: true }).click();
            await expect.poll(version).toBe(4);
            await expect(office.locator('[data-node-id="ux"]')).toContainText(topicName);
            for (const value of proposed) await expect(texts.filter({hasText:value})).toHaveCount(0);
            await geometry();
            await office.getByRole("button", { name: "重做", exact: true }).click();
            await expect.poll(version).toBe(5);
            for (const value of proposed) await expect(texts.filter({hasText:value})).toHaveCount(1);
            await geometry();
            if (expand && process.env.OO_MAP_EVIDENCE) {
              await office.getByRole("button",{name:"适合画布",exact:true}).click();
              await office.mouse.move(0,0);
              await geometry();
              await office.screenshot({path:process.env.OO_MAP_EVIDENCE + "-saved.png"});
            }
          }
        } else if (office && cell && scalar) {
          expect(prompts[0]).toContain("=B2*2");
          await page.getByRole("button",{name:"发送到表格预览"}).click();
          await office.bringToFront();
          const panel=office.getByRole("complementary",{name:"Studio 表格修改预览"});
          const output=office.locator('[data-cell="1:1"],[data-cell="1:2"],[data-cell="1:3"],[data-cell="2:2"]');
          const before=["100","200","300","1"], after=["120","240","360","1"];
          await expect(panel).toContainText("另有 2 个公式结果会变化，原公式保留。",{timeout:10000});
          await expect(panel.locator("tbody tr")).toHaveCount(3);
          await expect(panel.getByRole("button",{name:"定位 C3"})).toHaveCount(0);
          for(const [i,addr] of ["C2","D2"].entries()){
            const row=panel.getByRole("row").filter({has:office.getByRole("button",{name:"定位 "+addr})});
            await expect(row.locator("td").first()).toHaveText(before[i+1]);
            await expect(row).toContainText(["=B2*2","=C2+B2"][i]);
            await expect(row).toContainText("试算　"+after[i+1]);
          }
          await panel.getByRole("button",{name:"定位 D2"}).click();
          await expect(office.getByRole("button",{name:"名称框",exact:true})).toHaveText("D2");
          if(process.env.OO_MAP_EVIDENCE) await panel.screenshot({path:process.env.OO_MAP_EVIDENCE+"-scalar.png"});
          await expect(output).toHaveText(before);
          expect((await (await request.get(url)).json()).version).toBe(2);
          await panel.getByRole("button",{name:"确认并保存"}).click();
          await expect(output).toHaveText(after);
          await expect(page.getByText("原画布已采纳")).toBeVisible({timeout:10000});
          await office.reload();
          await expect(output).toHaveText(after);
          const snapshot=(await (await request.get(url+"/snapshot")).json()).artifact;
          expect(snapshot.revision).toBe(3);
          expect(snapshot.payload.data.sheets[0].cells).toMatchObject([
            {row:1,column:1,value:120},{row:1,column:2,formula:"=B2*2"},
            {row:1,column:3,formula:"=C2+B2"},{row:2,column:2,formula:"=IF(B2>0,1,0)"}]);
          await office.getByRole("button",{name:"撤销",exact:true}).click();
          await expect(output).toHaveText(before);
          await office.getByRole("button",{name:"重做",exact:true}).click();
          await expect(output).toHaveText(after);
        } else if (office && cell && recalc) {
          expect(prompts[0]).toContain(stepFormula);
          await page.getByRole("button",{name:"发送到表格预览"}).click();
          await office.bringToFront();
          const panel=office.getByRole("complementary",{name:"Studio 表格修改预览"});
          const output=office.locator('[data-cell="2:2"],[data-cell="2:3"],[data-cell="3:2"],[data-cell="3:3"]');
          const before=["10","110","210","310"], after=["10","130","250","370"];
          await expect(panel).toContainText("已有数组的 3 个结果会联动变化",{timeout:10000});
          await expect(panel.locator("tbody tr")).toHaveCount(4);
          await expect(panel.getByRole("button",{name:"定位 C3"})).toHaveCount(0);
          for (const [i,addr] of ["D3","C4","D4"].entries()) {
            const row=panel.getByRole("row").filter({has:office.getByRole("button",{name:"定位 "+addr})});
            await expect(row.locator("td").first()).toHaveText(before[i+1]);
            await expect(row).toContainText("C3 数组重算");
            await expect(row).toContainText("试算　"+after[i+1]);
          }
          await panel.getByRole("button",{name:"定位 D4"}).click();
          await expect(office.getByRole("button",{name:"名称框",exact:true})).toHaveText("D4");
          if(process.env.OO_MAP_EVIDENCE) await panel.screenshot({path:process.env.OO_MAP_EVIDENCE+"-recalculation.png"});
          await expect(output).toHaveText(before);
          await panel.getByRole("button",{name:"确认并保存"}).click();
          await expect(cell).toHaveText("120");
          await expect(output).toHaveText(after);
          await office.reload();
          await expect(output).toHaveText(after);
          const snapshot=(await (await request.get(url+"/snapshot")).json()).artifact;
          expect(snapshot.revision).toBe(3);
          expect(snapshot.payload.data.sheets[0].cells).toMatchObject([
            {row:1,column:1,value:120},{row:2,column:2,formula:stepFormula}]);
          await office.getByRole("button",{name:"撤销",exact:true}).click();
          await expect(output).toHaveText(before);
          await office.getByRole("button",{name:"重做",exact:true}).click();
          await expect(output).toHaveText(after);
        } else if (office && cell && cross) {
          expect(prompts[0]).toContain(sheetPrompt);
          expect(prompts[0]).toContain("来源表仅供读取");
          expect(prompts[0]).toContain('"B2":40');
          expect(prompts[0]).toContain('"B3":65');
          expect(prompts[0]).not.toContain("7654321");
          const sent = page.waitForResponse(r => r.url().includes("/office-context/proposals/") && r.request().method() === "POST");
          await page.getByRole("button",{name:"发送到表格预览"}).click();
          const response = await sent;
          expect(response.ok(),await response.text()).toBeTruthy();
          await office.bringToFront();
          const preview = office.getByRole("complementary",{name:"Studio 表格修改预览"});
          await expect(preview).toContainText("试算　105",{timeout:10000});
          await expect(preview).toContainText(crossFormula);
          await expect(office.getByRole("button",{name:"管理跨表来源"})).toHaveText("");
          if (process.env.OO_MAP_EVIDENCE) await preview.screenshot({path:process.env.OO_MAP_EVIDENCE+"-sources.png"});
          await preview.getByRole("button",{name:"销售 明细 · B2:B3"}).click();
          await expect(cell).toHaveText("40");
          await expect(office.locator(".ss-grid__cell.is-selected")).toHaveCount(2);
          await preview.getByRole("button",{name:"定位单元格"}).click();
          await expect(cell).toHaveText("100");
          await preview.getByRole("button",{name:"确认并保存"}).click();
          await expect(cell).toHaveText("105");
          await office.reload();
          // Reload follows the original deep link to the read-only source.
          await expect(cell).toHaveText("40");
          await office.locator(".ss__sheet-tab").first().click();
          await expect(cell).toHaveText("105");
          await office.getByRole("button",{name:"撤销",exact:true}).click();
          await expect(cell).toHaveText("100");
          await office.getByRole("button",{name:"重做",exact:true}).click();
          await expect(cell).toHaveText("105");
          const sheets=(await (await request.get(url+"/snapshot")).json()).artifact.payload.data.sheets;
          expect(sheets[1].cells).toContainEqual(expect.objectContaining({row:1,column:1,value:40}));
          expect(sheets[1].cells).toContainEqual(expect.objectContaining({row:2,column:1,value:65}));
        } else if (office && cell && array) {
          expect(prompts[0]).toContain("溢出区必须");
          expect(prompts[0]).toContain(sheetPrompt);
          const sent = page.waitForResponse(r => r.url().includes("/office-context/proposals/") && r.request().method() === "POST");
          await page.getByRole("button",{name:"发送到表格预览"}).click();
          const response = await sent;
          expect(response.ok(),await response.text()).toBeTruthy();
          await office.bringToFront();
          const panel = office.getByRole("complementary",{name:"Studio 表格修改预览"});
          const version = async () => (await (await request.get(url)).json()).version;
          const output = office.locator('[data-cell="2:2"],[data-cell="2:3"],[data-cell="3:2"],[data-cell="3:3"]');
          const results = ["100","105","110","115"];
          await expect(panel).toContainText("另溢出到 3 格");
          await expect(panel).toContainText("=SEQUENCE(2,2,B2,5)");
          for (const [i,addr] of ["C3","D3","C4","D4"].entries()) {
            const row = panel.getByRole("row").filter({has:office.getByRole("button",{name:"定位 "+addr})});
            await expect(row).toContainText("试算　"+results[i]);
            if (i) await expect(row).toContainText("由 C3 溢出");
          }
          await panel.getByRole("button",{name:"定位 D4"}).click();
          await expect(office.getByRole("button",{name:"名称框",exact:true})).toHaveText("D4");
          if (process.env.OO_MAP_EVIDENCE) await panel.screenshot({path:process.env.OO_MAP_EVIDENCE+"-array.png"});
          expect(await version()).toBe(2);
          await expect(output).toHaveText(["","","",""]);
          await panel.getByRole("button",{name:"确认并保存"}).click();
          await expect(output).toHaveText(results);
          await expect(page.getByText("原画布已采纳")).toBeVisible({timeout:10000});
          await office.reload();
          await expect(output).toHaveText(results);
          const snapshot = (await (await request.get(url+"/snapshot")).json()).artifact;
          expect(snapshot.revision).toBe(3);
          expect(snapshot.payload.data.sheets[0].cells).toMatchObject([
            {row:1,column:1,value:100},{row:2,column:2,formula:"=SEQUENCE(2,2,B2,5)"}]);
          for (const flat of [false,true]) {
            const exported = await request.get(url + "/export/xlsx" + (flat ? "?valuesOnly=true" : ""));
            expect(exported.ok()).toBeTruthy();
            const bytes = await exported.body();
            if (process.env.OO_MAP_EVIDENCE) await (await import("node:fs/promises")).writeFile(
              process.env.OO_MAP_EVIDENCE + (flat ? "-array-flat.xlsx" : "-array.xlsx"),bytes);
            const [copy] = await readXlsxSheets(request,bytes);
            const block = copy.cells.filter(c=>c.row>=2 && c.column>=2);
            const {strFromU8,unzipSync} = await import("fflate");
            const xml = strFromU8(unzipSync(bytes)["xl/worksheets/sheet1.xml"]);
            for (const [pos,value] of [["D3",105],["C4",110],["D4",115]]) {
              expect(xml).toContain('<c r="'+pos+'"><v>'+value+'</v></c>');
            }
            if (flat) {
              expect(block.map(c=>c.value)).toEqual([100,105,110,115]);
              expect(block.every(c=>!c.formula)).toBe(true);
            } else {
              expect(block).toMatchObject([{row:2,column:2,formula:"=SEQUENCE(2,2,B2,5)"}]);
            }
          }
          await office.getByRole("button",{name:"撤销",exact:true}).click();
          await expect(output).toHaveText(["","","",""]);
          await expect.poll(version).toBe(4);
          await office.getByRole("button",{name:"重做",exact:true}).click();
          await expect(output).toHaveText(results);
          await expect.poll(version).toBe(5);
        } else if (office && cell && formula) {
          expect(prompts[0]).toContain(sheetPrompt);
          expect(prompts[0]).toContain('"formula":"=SUM(B2:B3)"');
          expect(prompts[0]).toContain("B2 100");
          const sent = page.waitForResponse(r => r.url().includes("/office-context/proposals/") && r.request().method() === "POST");
          await page.getByRole("button",{name:"发送到表格预览"}).click();
          const response = await sent;
          expect(response.ok(),await response.text()).toBeTruthy();
          await office.bringToFront();
          const preview = office.getByRole("complementary",{name:"Studio 表格修改预览"});
          const base = office.locator('[data-cell="2:1"]');
          const sum = office.locator('[data-cell="3:1"]');
          const share = office.locator('[data-cell="3:2"]');
          const version = async () => (await (await request.get(url)).json()).version;
          await expect(preview).toContainText("=SUM(B2:B3)",{timeout:10000});
          await expect(preview).toContainText(mixed ? "试算　150" : "试算　100");
          if (mixed) {
            await expect(preview).toContainText("试算　22.5");
            await preview.getByRole("button",{name:"定位 B4"}).click();
          } else await preview.getByRole("button",{name:"定位单元格"}).click();
          await expect(office.getByRole("button",{name:"名称框",exact:true})).toHaveText("B4");
          if (process.env.OO_MAP_EVIDENCE) await preview.screenshot({path:process.env.OO_MAP_EVIDENCE+"-"+scenario+".png"});
          expect(await version()).toBe(2);
          await expect(sum).toHaveText("");
          await expect(base).toHaveText("");
          await preview.getByRole("button",{name:"确认并保存"}).click();
          await expect(sum).toHaveText(mixed ? "150" : "100");
          await expect(page.getByText("原画布已采纳")).toBeVisible({timeout:10000});
          await office.reload();
          await expect(sum).toHaveText(mixed ? "150" : "100");
          expect(await version()).toBe(3);
          const saved = (await (await request.get(url+"/snapshot")).json()).artifact.payload.data.sheets[0].cells;
          expect(saved).toContainEqual(expect.objectContaining({row:3,column:1,formula:"=SUM(B2:B3)"}));
          if (mixed) {
            await expect(share).toHaveText("22.5");
            await expect(base).toHaveText("50");
            for (const onlyValues of [false,true]) {
              const file = await request.get(url+"/export/xlsx"+(onlyValues ? "?valuesOnly=true" : ""));
              expect(file.ok()).toBeTruthy();
              const data = await file.body();
              if (process.env.OO_MAP_EVIDENCE) await (await import("node:fs/promises")).writeFile(
                process.env.OO_MAP_EVIDENCE + (onlyValues ? "-values.xlsx" : "-formulas.xlsx"),data);
              const [copy] = await readXlsxSheets(request,data);
              const row = copy.cells.filter(c=>c.row===3).sort((a,b)=>a.column-b.column);
              expect(row.map(c=>c.value)).toEqual([150,22.5]);
              expect(row.map(c=>c.formula).filter(Boolean)).toEqual(onlyValues ? [] : ["=SUM(B2:B3)","=B4*0.15"]);
            }
            await office.getByRole("button",{name:"撤销",exact:true}).click();
            for (const target of [sum,share,base]) await expect(target).toHaveText("");
            await expect.poll(version).toBe(4);
            await office.getByRole("button",{name:"重做",exact:true}).click();
            await expect(share).toHaveText("22.5");
            await expect.poll(version).toBe(5);
          } else {
            await base.dblclick();
            await office.locator(".ss-grid__editor").fill("75");
            await office.locator(".ss-grid__editor").press("Enter");
            await expect(sum).toHaveText("175");
            await expect.poll(version).toBe(4);
          }
        } else if (office && cell && batch) {
          expect(prompts[0]).toContain(sheetPrompt);
          expect(prompts[0]).toContain("B2 100");
          expect(prompts[0]).toContain("C4 null");
          expect(prompts[0]).toContain('{"cells":[');
          const offer = page.getByRole("button",{name:"发送到表格预览"});
          const version = async () => (await (await request.get(url)).json()).version;
          if (invalidBatch) {
            expect(prompts[0]).toContain('"partialSelection":true');
            expect(prompts[0]).not.toContain("D18 null");
            await expect(page.getByText(/Studio 只收到部分数据/)).toBeVisible();
            await expect(page.getByText("仅供参考，未修改文件")).toBeVisible();
            await expect(offer).toHaveCount(0);
            expect(await version()).toBe(2);
          } else {
            await offer.click();
            await office.bringToFront();
            const preview = office.getByRole("complementary",{name:"Studio 表格修改预览"});
            const table = preview.getByRole("table",{name:"逐格修改对照"});
            await expect(table).toBeVisible({timeout:10000});
            await expect(table.locator("tbody tr")).toHaveText([
              "B2100120",'C4（空白）"0012"','D3（空白）"已核对"',
            ]);
            await table.getByRole("button",{name:"定位 C4"}).click();
            await expect(office.getByRole("button",{name:"名称框",exact:true})).toHaveText("C4");
            const code = office.locator('[data-cell="3:2"]');
            const note = office.locator('[data-cell="2:3"]');
            const check = async (saved:boolean, rev:number) => {
              await expect(cell).toHaveText(saved ? "120" : "100");
              await expect(code).toHaveText(saved ? "0012" : "");
              await expect(note).toHaveText(saved ? "已核对" : "");
              await expect.poll(version).toBe(rev);
            };
            await check(false,2);
            if (process.env.OO_MAP_EVIDENCE) await preview.screenshot({path:process.env.OO_MAP_EVIDENCE + "-batch.png"});
            await preview.getByRole("button",{name:"确认并保存"}).click();
            await check(true,3);
            await expect(page.getByText("原画布已采纳")).toBeVisible({timeout:10000});
            await office.reload();
            await check(true,3);
            await office.getByRole("button",{name:"撤销",exact:true}).click();
            await check(false,4);
            await office.getByRole("button",{name:"重做",exact:true}).click();
            await check(true,5);
          }
        } else if (office && cell) {
          expect(prompts[0]).toContain("把 B2 改成 120");
          await page.getByRole("button",{name:"发送到表格预览"}).click();
          await office.bringToFront();
          const preview=office.getByRole("complementary",{name:"Studio 表格修改预览"});
          await expect(preview).toContainText("B2",{timeout:10000});
          await expect(preview).toContainText("原值　100");
          await expect(preview).toContainText("改为　120");
          if (process.env.OO_MAP_EVIDENCE) await office.screenshot({path:process.env.OO_MAP_EVIDENCE + "-sheet.png"});
          await expect(cell).toHaveText("100");
          const save=preview.getByRole("button",{name:"确认并保存"});
          await office.route("**/agent-proposals/*/accept", route => route.abort("internetdisconnected"),{times:1});
          await save.click();
          await expect(preview).toContainText("未收到保存结果");
          await expect(page.getByText("原画布已采纳")).toHaveCount(0);
          expect((await (await request.get(url)).json()).version).toBe(2);
          await save.click();
          await expect(cell).toHaveText("120");
          await expect(page.getByText("原画布已采纳")).toBeVisible({timeout:10000});
          await expect(preview).toHaveCount(0);
          await office.reload();
          await expect(cell).toHaveText("120");
          expect((await (await request.get(url)).json()).version).toBe(3);
          await office.getByRole("button",{name:"撤销",exact:true}).click();
          await expect(cell).toHaveText("100");
          await expect.poll(async () => (await (await request.get(url)).json()).version).toBe(4);
        } else await expect(page.getByText("仅供参考，未修改文件")).toBeVisible();
      }
      expect(reads).toBe(1);
      const store = await page.evaluate(() => JSON.stringify([localStorage,sessionStorage]));
      expect(store).not.toContain("模拟选区");
      expect(store).not.toContain(reference);
    } finally {
      await office?.context().close();
      await page.context().close();
      await request.delete(url);
    }
  });
}

async function review(request: APIRequestContext, book: Awaited<ReturnType<typeof create>>, headers = owner(), revision = 1, reviewCells?: string[], sourceRanges?: SourceRange[]) {
  const {reference} = await (await book.issue(headers, revision, reviewCells, sourceRanges)).json();
  const {requestId} = await (await consume(request,reference,headers)).json();
  expect(requestId).toBeTruthy();
  const status = root + "/office-context/proposals/" + requestId;
  const list = book.url + "/agent-proposals";
  const send = (data:unknown, actor = headers) => request.post(status,{data, headers:actor});
  const decide = (decision:string, actor = headers, url=book.url) =>
    request.post(url+"/agent-proposals/"+requestId+"/"+decision,{headers:actor});
  return {send,decide,requestId,read:()=>request.get(list,{headers}),status:()=>request.get(status,{headers})};
}

test("提案只能写入原选区，禁止代签、改写已预览内容和跨文件确认，并发确认只增加一个版本",async({request})=>{
  const a=await create(request);
  const b=await create(request);
  try {
    const proposal=await review(request,a);
    const edit={cell:"B2",value:120};
    for(const value of [{cell:"B1",value:120},{cell:"E2",value:120},{cell:"B2",value:"=A2"}]){
      expect((await proposal.send(value)).status()).toBe(400);
    }
    expect((await proposal.send({...edit,sheetId:"any"})).status()).toBe(422);
    expect((await proposal.send(edit,sheetHeaders("guest",both))).status()).toBe(403);
    expect((await proposal.send(edit)).ok()).toBeTruthy();
    expect((await proposal.send(edit)).ok()).toBeTruthy();
    expect((await proposal.send({...edit,value:999})).status()).toBe(409);
    const pending=await proposal.read();
    expect(pending.headers()["cache-control"]).toContain("no-store");
    expect(await pending.json()).toMatchObject([{sheetId:"sheet-1",cell:"B2",before:null,after:120,revision:1}]);
    for (const actor of [sheetHeaders("guest",both),sheetHeaders("dev-user",{...both,tid:"elsewhere"}),
        sheetHeaders("dev-user",{...both,testEnabledApps:["office"]})]){
      expect((await proposal.decide("accept",actor)).status()).toBe(403);
    }
    expect((await proposal.decide("accept",owner(),b.url)).status()).toBe(403);
    expect((await (await proposal.status()).json()).status).toBe("pending");
    const bothReplies=await Promise.all([proposal.decide("accept"),proposal.decide("accept")]);
    for(const response of bothReplies) expect(await response.json()).toEqual({status:"accepted",revision:2});
    expect((await (await request.get(a.url)).json()).version).toBe(2);
    expect((await (await request.get(b.url)).json()).version).toBe(1);
    expect((await proposal.decide("reject")).status()).toBe(409);
    expect(await (await proposal.read()).json()).toEqual([]);
  } finally {await request.delete(a.url);await request.delete(b.url);}
});

test("提案冲突后隐藏旧值，拒绝可回执，重试不会覆盖他人的修改",async({request})=>{
  const book=await create(request);
  try {
    const first=await review(request,book);
    const stale=await review(request,book);
    expect((await first.send({cell:"B2",value:true})).ok()).toBeTruthy();
    expect((await stale.send({cell:"B2",value:"待确认"})).ok()).toBeTruthy();
    expect((await first.decide("accept")).ok()).toBeTruthy();
    expect((await stale.decide("accept")).status()).toBe(409);
    expect(await (await stale.read()).json()).toEqual([{id:stale.requestId,stale:true}]);
    expect(await (await stale.status()).json()).toEqual({status:"pending"});
    expect(await (await stale.decide("reject")).json()).toEqual({status:"rejected"});
    expect(await (await stale.status()).json()).toEqual({status:"rejected"});
    expect((await stale.decide("accept")).status()).toBe(409);
    expect((await (await request.get(book.url)).json()).version).toBe(2);
  } finally {await request.delete(book.url);}
});

test("提案待确认时撤销成员或禁止复制均阻止读取和写入",async({request})=>{
  const book=await create(request);
  const member=book.url+"/collaborators/design-01";
  try {
    expect((await request.put(member,{data:{role:"editor"}})).ok()).toBeTruthy();
    const proposal=await review(request,book,sheetHeaders("design-01",both));
    expect((await proposal.send({cell:"D12",value:"员工编号"})).ok()).toBeTruthy();
    expect((await request.delete(member)).ok()).toBeTruthy();
    expect((await proposal.read()).status()).toBe(403);
    expect((await proposal.decide("accept")).status()).toBe(403);
    const mine=await review(request,book);
    expect((await mine.send({cell:"B2",value:120})).ok()).toBeTruthy();
    const security=await (await request.get(book.url+"/security")).json();
    expect((await request.put(book.url+"/security",{data:{...security,allowCopy:false}})).ok()).toBeTruthy();
    expect((await mine.read()).status()).toBe(403);
    expect((await mine.decide("accept")).status()).toBe(403);
    expect((await (await request.get(book.url)).json()).version).toBe(1);
  } finally {await request.delete(book.url);}
});

test("成员提案遵循单元格只读限制，权限变化后旧预览失效",async({request})=>{
  const book=await create(request);
  const actor=sheetHeaders("design-01",both);
  try {
    expect((await request.put(book.url+"/collaborators/design-01",{data:{role:"editor"}})).ok()).toBeTruthy();
    const prior=await review(request,book,actor);
    expect((await prior.send({cell:"B2",value:777})).ok()).toBeTruthy();
    const response=await request.put(book.url+"/spreadsheet-protections",{data:{
      expectedVersion:0,expectedRevision:1,rules:[{sheetId:"sheet-1",defaultAccess:"view",members:{},
        range:{startRow:1,endRow:1,startColumn:1,endColumn:1}}],
    }});
    expect(response.ok(),await response.text()).toBeTruthy();
    expect((await prior.decide("accept")).status()).toBe(409);
    expect(await (await prior.read()).json()).toEqual([{id:prior.requestId,stale:true}]);
    const next=await review(request,book,actor);
    expect((await next.send({cells:[{cell:"C2",value:50},{cell:"B2",value:120}]})).status()).toBe(403);
    // The earlier proposal still exists as a redacted marker. No new preview was queued.
    expect(await (await next.read()).json()).toEqual([{id:prior.requestId,stale:true}]);
    expect(await (await next.status()).json()).toEqual({status:"waiting"});
    expect((await (await request.get(book.url)).json()).version).toBe(1);
    expect((await next.send({cell:"B2",value:120})).status()).toBe(403);
    expect((await next.send({cell:"C2",value:120})).ok()).toBeTruthy();
    expect((await next.decide("accept")).ok()).toBeTruthy();
    expect((await (await request.get(book.url)).json()).version).toBe(2);
  } finally {await request.delete(book.url);}
});

for (const reason of ["撤权","冲突"]) test("预览后" + reason + "时阻止确认并提示，Studio 保持待处理",async({browser,baseURL,request})=>{
  const book=await create(request);
  const page=await browser.newPage({baseURL,...sheetSession("dev-user",both)});
  try {
    const preview=await review(request,book);
    expect((await preview.send({cell:"B2",value:"待确认数据"})).ok()).toBeTruthy();
    await page.goto("/?doc="+book.id+"#sheet=sheet-1&range=B2");
    const panel=page.getByRole("complementary",{name:"Studio 表格修改预览"});
    await expect(panel).toContainText("待确认数据");
    const confirm=panel.getByRole("button",{name:"确认并保存"});
    await expect(confirm).toBeEnabled();
    if (reason==="撤权"){
      const security=await (await request.get(book.url+"/security")).json();
      expect((await request.put(book.url+"/security",{data:{...security,allowCopy:false}})).ok()).toBeTruthy();
    }else{
      const other=await review(request,book);
      expect((await other.send({cell:"B2",value:"新版本"})).ok()).toBeTruthy();
      expect((await other.decide("accept")).ok()).toBeTruthy();
    }
    if(await confirm.isEnabled()) await confirm.click({timeout:2000}).catch(()=>undefined);
    await expect(confirm).toBeDisabled();
    await expect(panel.getByRole("alert")).toContainText(reason==="撤权" ? "无权" : /已更新|冲突/);
    await expect(panel).not.toContainText("待确认数据");
    expect(await (await preview.status()).json()).toEqual({status:"pending"});
    expect((await (await request.get(book.url)).json()).version).toBe(reason==="撤权"?1:2);
  } finally {await page.context().close();await request.delete(book.url);}
});

function mapSelection(request: APIRequestContext, book: Awaited<ReturnType<typeof create>>,
  revision: number, selectedCount = 1, anchor = "node-ux") {
  return { ...book, issue: (headers = owner()) => request.post(book.url + "/agent-context", {
    headers, data: { title: "研发规划", selectionText: "此处不能作为原值",
      metadata: { artifactId: book.id, format: "mindmap", nodeId: "ux", selectedCount, anchor, revision } },
  }) };
}

test("脑图只能修改最初选中的主题，折叠时追加分支一次提交，重复确认不重复创建", async ({request}) => {
  const book = await create(request, "mindmap");
  const { url } = book;
  try {
    await seedMap(request, url, true);
    for (const ref of [mapSelection(request, book, 2, 2), mapSelection(request, book, 2, 1, "node-qa")]) {
      const {reference} = await (await ref.issue()).json();
      expect((await (await consume(request,reference)).json()).requestId).toBeUndefined();
    }
    const proposal = await review(request, mapSelection(request, book, 2));
    for (const input of [{rename:topicName},{rename:" "},{rename:"换\n行"}, {rename:"新".repeat(161)},
      {children:[]}, {children:["重复","重复"]}, {children:["思维导图大纲模式"]},
      {children:Array.from({length:9},(_,i)=>String(i))}, {cell:"B2",value:2}]) {
      expect((await proposal.send(input)).status(),JSON.stringify(input)).toBe(400);
    }
    for (const input of [{rename:renameTo,nodeId:"qa"},{children:["甲"],rename:"乙"}, {children:[12]}]) {
      expect((await proposal.send(input)).status()).toBe(422);
    }
    const change = { children:proposedTopics };
    expect((await proposal.send(change)).ok()).toBeTruthy();
    expect((await proposal.send(change)).ok()).toBeTruthy();
    expect((await proposal.send({rename:renameTo})).status()).toBe(409);
    expect(await (await proposal.read()).json()).toMatchObject([
      {nodeId:"ux",before:topicName,children:proposedTopics,expand:true,revision:2},
    ]);
    expect((await proposal.decide("accept",sheetHeaders("dev-user",{...both,tid:"elsewhere"}))).status()).toBe(403);
    const replies = await Promise.all([proposal.decide("accept"),proposal.decide("accept")]);
    for (const reply of replies) expect(await reply.json()).toEqual({status:"accepted",revision:3});
    const {artifact} = await (await request.get(url+"/snapshot")).json();
    expect(artifact.revision).toBe(3);
    const nodes: {id:string;parentId:string|null;content:{text:string};collapsed:boolean}[] = artifact.payload.data.nodes;
    expect(nodes.find(n=>n.id==="ux")?.collapsed).toBe(false);
    expect(nodes.filter(n=>n.parentId==="ux").map(n=>n.content.text)).toEqual(["思维导图大纲模式",...proposedTopics]);
  } finally { await request.delete(url); }
});

test("脑图主题改名保留单段样式和 Unicode 字符范围，多段样式禁止改名", async ({request}) => {
  const book = await create(request,"mindmap");
  const {url} = book;
  try {
    await seedMap(request,url);
    const patch = (runs: object[]) => ({type:"replaceNodeText", nodeId:"ux",content:{text:topicName,runs}});
    await mapTransaction(request,url,2,[patch([{start:0,end:4,style:{bold:true}}])]);
    const first = await review(request, mapSelection(request,book,3));
    expect((await first.send({rename:"体验🎯"})).ok()).toBeTruthy();
    expect((await first.decide("accept")).ok()).toBeTruthy();
    const snapshot = await (await request.get(url+"/snapshot")).json();
    expect(snapshot.artifact.payload.data.nodes.find((n:{id:string})=>n.id==="ux").content)
      .toMatchObject({text:"体验🎯",runs:[{start:0,end:3,style:{bold:true}}]});
    await mapTransaction(request,url,4,[patch([{start:0,end:2,style:{bold:true}},{start:2,end:4,style:{italic:true}}])]);
    const second = await review(request,mapSelection(request,book,5));
    const denied = await second.send({rename:renameTo});
    expect(denied.status()).toBe(400);
    expect((await denied.json()).error).toContain("多段格式");
    expect(await (await second.read()).json()).toEqual([]);
    expect((await (await request.get(url)).json()).version).toBe(5);
  } finally { await request.delete(url); }
});

test("协作者先修改时脑图预览清除原值，不覆盖新版，撤销编辑权限后也不能确认", async ({request,browser,baseURL}) => {
  const book = await create(request,"mindmap");
  const {url,id} = book;
  const page = await browser.newPage({baseURL,...sheetSession("dev-user",both)});
  const peer = sheetHeaders("writer",both);
  try {
    await seedMap(request,url);
    expect((await request.put(url+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
    const proposal = await review(request,mapSelection(request,book,2));
    expect((await proposal.send({rename:renameTo})).ok()).toBeTruthy();
    await page.goto("/?doc="+id);
    const preview = page.getByRole("complementary",{name:"Studio 脑图修改预览"});
    await expect(preview).toContainText(renameTo);
    await mapTransaction(request,url,2,[{type:"replaceNodeText",nodeId:"ux",content:{text:"协作者已修改",runs:[]}}],peer);
    await expect(preview.getByRole("alert")).toContainText("脑图或权限已更新");
    await expect(preview).not.toContainText(renameTo);
    await expect(preview).not.toContainText(topicName);
    await expect(preview.getByRole("button",{name:"确认并保存"})).toBeDisabled();
    expect((await proposal.decide("accept")).status()).toBe(409);
    await preview.getByRole("button",{name:"拒绝"}).click();
    await expect(preview).toHaveCount(0);
    expect(await (await proposal.status()).json()).toEqual({status:"rejected"});
    const pending = await review(request,mapSelection(request,book,3),peer);
    expect((await pending.send({children:proposedTopics})).ok()).toBeTruthy();
    expect((await request.delete(url+"/collaborators/writer")).ok()).toBeTruthy();
    expect((await pending.read()).status()).toBe(403);
    expect((await pending.decide("accept")).status()).toBe(403);
    await expect(page.locator('[data-node-id="ux"]')).toContainText("协作者已修改");
    expect((await (await request.get(url)).json()).version).toBe(3);
  } finally { await page.context().close(); await request.delete(url); }
});

test("连续删除文件立即释放选区与待审提案，失败的删除和其他文件不受影响", async ({request}) => {
  const headers = sheetHeaders("pm-01", both);
  const grant = async (url:string) => {
    expect((await request.put(url + "/collaborators/pm-01", {data:{role:"editor"}})).ok()).toBeTruthy();
  };
  const retained = await create(request);
  try {
    await grant(retained.url);
    const keep = await review(request, retained, headers);
    expect((await keep.send({cell:"B2",value:86})).ok()).toBeTruthy();
    expect((await request.delete(retained.url,{headers})).status()).toBe(403);
    // Cross the per-user limit for both unredeemed and redeemed selections.
    for (let i=0;i<9;i++) {
      const doc = await create(request);
      try {
        await grant(doc.url);
        const abandoned = await doc.issue(headers);
        expect(abandoned.ok()).toBeTruthy();
        const pending = await review(request,doc,headers);
        expect((await pending.send({cell:"B2",value:i})).ok()).toBeTruthy();
      } finally { expect((await request.delete(doc.url)).ok()).toBeTruthy(); }
    }
    expect(await (await keep.read()).json()).toMatchObject([{cell:"B2",after:86}]);
    expect(await (await keep.decide("accept")).json()).toEqual({status:"accepted",revision:2});
  } finally { await request.delete(retained.url); }
});

test("批量提案限制 32 格，拒绝重复、公式与越界，重复确认整批只保存一次", async ({request}) => {
  const book = await create(request);
  try {
    const proposal = await review(request,book);
    const cells = Array.from({length:33}, (_,i) => ({cell:"BCD"[i%3]+String(2+Math.floor(i/3)),value:i+1}));
    for (const invalid of [[],cells,cells.slice(0,1),[cells[0],cells[0]],[cells[0],{cell:"C2",value:" =A2"}],
      [cells[0],{cell:"E2",value:15}]]) {
      expect((await proposal.send({cells:invalid})).status()).toBe(400);
    }
    expect(await (await proposal.read()).json()).toEqual([]);
    const long = "x".repeat(4096);
    expect((await proposal.send({cells:[{cell:"B2",value:long},{cell:"C2",value:long}]})).status()).toBe(413);
    cells.pop();
    const batch = {cells};
    expect((await proposal.send(batch)).ok()).toBeTruthy();
    expect((await proposal.send(batch)).ok()).toBeTruthy();
    expect((await proposal.send({cells:cells.slice(1)})).status()).toBe(409);
    expect((await (await proposal.read()).json())[0].cells).toHaveLength(32);
    expect((await proposal.decide("accept",sheetHeaders("design-01",both))).status()).toBe(403);
    const replies = await Promise.all([proposal.decide("accept"),proposal.decide("accept")]);
    for (const response of replies) expect(await response.json()).toEqual({status:"accepted",revision:2});
    const snapshot = (await (await request.get(book.url+"/snapshot")).json()).artifact;
    expect(snapshot.revision).toBe(2);
    expect(snapshot.payload.data.sheets[0].cells).toHaveLength(32);
    for (let i=0;i<32;i++) expect(snapshot.payload.data.sheets[0].cells).toContainEqual(
      expect.objectContaining({row:1+Math.floor(i/3),column:1+i%3,value:i+1}));
  } finally { await request.delete(book.url); }
});

test("批量修改中最后一格违反数据验证时，前面的修改不落盘，回执没有显示采纳", async ({request}) => {
  const book = await create(request);
  try {
    const transactionId = randomUUID();
    const configured = await request.post(book.url+"/transactions",{
      headers:{"if-match":'"1"',"x-transaction-id":transactionId},
      data:{protocolVersion:1,artifactId:book.id,baseRevision:1,actorId:"context-test",origin:"local",transactionId,
        intentId:randomUUID(), commands:[{commandId:randomUUID(),typeId:"spreadsheet.upsertDataValidation",
          payload:{type:"upsertDataValidation",sheetId:"sheet-1",rule:{id:"limit",allowBlank:true,
            range:{startRow:1,startColumn:2,endRow:1,endColumn:2},
            kind:{type:"wholeNumber",value:{min:0,max:10}},errorMessage:null}}}]},
    });
    expect(configured.ok(),await configured.text()).toBeTruthy();
    const proposal = await review(request,book,owner(),2);
    expect((await proposal.send({cells:[{cell:"B2",value:100},{cell:"C2",value:11}]})).ok()).toBeTruthy();
    const result = await proposal.decide("accept");
    expect(result.status(),await result.text()).toBe(400);
    expect(await (await proposal.status()).json()).toEqual({status:"pending"});
    const snapshot = (await (await request.get(book.url+"/snapshot")).json()).artifact;
    expect(snapshot.revision).toBe(2);
    expect(snapshot.payload.data.sheets[0].cells).toEqual([]);
    expect(await (await proposal.decide("reject")).json()).toEqual({status:"rejected"});
  } finally { await request.delete(book.url); }
});

test("320 像素宽的多格预览能查看末项且拒绝整批不改版本", async ({browser,baseURL,request}) => {
  const book = await create(request);
  const page = await browser.newPage({baseURL,...sheetSession("dev-user",both),viewport:{width:320,height:568}});
  try {
    const proposal = await review(request,book);
    const cells = Array.from({length:32},(_,i) => ({
      cell:"BCD"[i%3]+String(2+Math.floor(i/3)), value:i === 31 ? "复核完成" : i+1,
    }));
    expect((await proposal.send({cells})).ok()).toBeTruthy();
    await page.goto("/?doc="+book.id+"#sheet=sheet-1&range=B2");
    const panel = page.getByRole("complementary",{name:"Studio 表格修改预览"});
    const last = panel.getByRole("button",{name:"定位 C12"});
    await last.scrollIntoViewIfNeeded();
    await expect(last).toBeInViewport({ratio:1});
    await expect(panel.getByText("确认并保存")).toBeInViewport({ratio:1});
    expect(await panel.evaluate(el => el.scrollWidth <= el.clientWidth)).toBe(true);
    if (process.env.OO_MAP_EVIDENCE) await panel.screenshot({path:process.env.OO_MAP_EVIDENCE + "-narrow.png"});
    await panel.getByRole("button",{name:"拒绝",exact:true}).click();
    await expect(panel).toHaveCount(0);
    expect(await (await proposal.status()).json()).toEqual({status:"rejected"});
    expect((await (await request.get(book.url)).json()).version).toBe(1);
  } finally { await page.context().close(); await request.delete(book.url); }
});

test("批量提案确认前另一人修改任意目标，原提案只剩过期标记，不补写其余单元格",async({request})=>{
  const book = await create(request);
  try {
    const batch = await review(request,book);
    expect((await batch.send({cells:[{cell:"B2",value:"待确认"},{cell:"D12",value:88}]})).ok()).toBeTruthy();
    const actor = sheetHeaders("design-01",both);
    expect((await request.put(book.url+"/collaborators/design-01",{data:{role:"editor"}})).ok()).toBeTruthy();
    const other = await review(request,book,actor);
    expect((await other.send({cell:"D12",value:99})).ok()).toBeTruthy();
    expect((await other.decide("accept")).ok()).toBeTruthy();
    expect(await (await batch.read()).json()).toEqual([{id:batch.requestId,stale:true}]);
    expect((await batch.decide("accept")).status()).toBe(409);
    const snapshot = (await (await request.get(book.url+"/snapshot")).json()).artifact;
    expect(snapshot.revision).toBe(2);
    expect(snapshot.payload.data.sheets[0].cells).toMatchObject([{row:11,column:3,value:99}]);
  } finally { await request.delete(book.url); }
});

test("公式提案只在已发送范围试算，不能代填结果，目标被设为只读后旧预览不再可用",async ({request})=>{
  const book = await create(request);
  const actor = sheetHeaders("design-01",both);
  const authorized = ["B2","C2","D2","B3","D3"];
  try {
    expect((await request.put(book.url+"/collaborators/design-01",{data:{role:"editor"}})).ok()).toBeTruthy();
    const plan = await review(request,book,actor,1,authorized);
    for (const formula of ["=IF(TRUE,1,C3)","=SUM(B3:D3)","=SUM(B2:B4)","=SUM(A:A)","=1/0",
      "=D2","=IFERROR(INDIRECT(\"C2\"),1)","=Other!C2","=SEQUENCE(3)","=IMPORTRANGE(\"x\",\"A1\")"]) {
      expect((await plan.send({cell:"D2",formula})).status(),formula).toBe(400);
    }
    expect((await plan.send({cells:[{cell:"C2",formula:"=D2"},{cell:"D2",formula:"=C2"}]})).status()).toBe(400);
    expect((await plan.send({cell:"D2",formula:"=2",computed:100})).status()).toBe(422);
    expect((await plan.send({cell:"D2",formula:"=2",value:100})).status()).toBe(422);
    expect(await (await plan.read()).json()).toEqual([]);
    const edit = {cell:"D2",formula:"=SUM(B2:C2)+1"};
    expect((await plan.send(edit)).ok()).toBeTruthy();
    expect(await (await plan.read()).json()).toMatchObject([{cell:"D2",after:edit.formula,computed:1}]);
    const policy = await request.put(book.url+"/spreadsheet-protections",{data:{
      expectedVersion:0,expectedRevision:1,rules:[{sheetId:"sheet-1",defaultAccess:"view",members:{},
        range:{startRow:1,endRow:1,startColumn:3,endColumn:3}}],
    }});
    expect(policy.ok(),await policy.text()).toBeTruthy();
    expect(await (await plan.read()).json()).toEqual([{id:plan.requestId,stale:true}]);
    expect((await plan.decide("accept")).status()).toBe(409);
    const next = await review(request,book,actor,1,authorized);
    expect((await next.send(edit)).status()).toBe(403);
    expect((await next.send({cells:[{cell:"B2",value:100},edit]})).status()).toBe(403);
    expect((await (await request.get(book.url)).json()).version).toBe(1);
    // D2 is read-only, so it can still serve as a source for an editable target.
    const allowed = await next.send({cell:"B2",formula:"=SUM(C2:D2)+10"});
    expect(allowed.ok(),await allowed.text()).toBeTruthy();
    expect(await (await next.read()).json()).toContainEqual(expect.objectContaining({cell:"B2",computed:10}));
    expect(await (await next.decide("accept")).json()).toEqual({status:"accepted",revision:2});
    const snapshot = (await (await request.get(book.url+"/snapshot")).json()).artifact;
    expect(snapshot.payload.data.sheets[0].cells).toMatchObject([{row:1,column:1,formula:"=SUM(C2:D2)+10"}]);
  } finally { await request.delete(book.url); }
});

test("命名区域按实际地址核验，跨表同名数据不可读，溢出子格变为只读后整批失效",async({request})=>{
  const book = await create(request);
  const actor = sheetHeaders("design-01",both);
  const coords = ["B2","B3","C2","C3","D2","D3"];
  try {
    const named = (name:string,sheetId:string,endRow=2) => ({type:"editNamedRange",before:null,after:{
      name,sheetId,scopeSheetId:null,range:{startRow:1,startColumn:1,endRow,endColumn:1}}});
    const tx = randomUUID();
    const seeded = await request.post(book.url+"/transactions",{
      headers:{"if-match":'"1"',"x-transaction-id":tx},
      data:{protocolVersion:1,transactionId:tx,intentId:randomUUID(),artifactId:book.id,actorId:"dev-user",origin:"local",baseRevision:1,
        commands:[
          {type:"createSheet",id:"detail",name:"明细"},
          {type:"setCell",sheetId:"sheet-1",row:1,column:1,value:56},
          {type:"setCell",sheetId:"sheet-1",row:2,column:1,value:12},
          {type:"setCell",sheetId:"detail",row:1,column:1,value:7654321},
          named("Sales","sheet-1"),named("Extended","sheet-1",3),named("OtherSales","detail"),
        ].map(payload=>({commandId:randomUUID(),typeId:"spreadsheet."+payload.type,payload}))},
    });
    expect(seeded.ok(),await seeded.text()).toBeTruthy();
    expect((await request.put(book.url+"/collaborators/design-01",{data:{role:"editor"}})).ok()).toBeTruthy();
    const plan = await review(request,book,actor,2,coords);
    for (const formula of ["=SUM(Extended)","=SUM(OtherSales)","=IF(FALSE,明细!B2,10)","=SEQUENCE(3)","=SEQUENCE(1,3)"]) {
      const rejected = await plan.send({cell:"C2",formula});
      expect(rejected.status(),formula).toBe(400);
      expect(await rejectionBody(rejected)).not.toContain("7654321");
    }
    const edit = {cells:[{cell:"C2",formula:"=SORT(Sales)"},{cell:"D2",formula:"=SUM(Sales)"}]};
    const sent = await plan.send(edit);
    expect(sent.ok(),await sent.text()).toBeTruthy();
    expect(await (await plan.read()).json()).toMatchObject([{cells:[{computed:12},{computed:68}],
      spill:[{cell:"C3",anchor:"C2",computed:56}]}]);
    const policy = await request.put(book.url+"/spreadsheet-protections",{data:{
      expectedVersion:0,expectedRevision:2,rules:[{sheetId:"sheet-1",defaultAccess:"view",members:{},
        range:{startRow:2,endRow:2,startColumn:2,endColumn:2}}],
    }});
    expect(policy.ok(),await policy.text()).toBeTruthy();
    expect(await (await plan.read()).json()).toEqual([{id:plan.requestId,stale:true}]);
    expect((await plan.decide("accept")).status()).toBe(409);
    const next = await review(request,book,actor,2,coords);
    expect((await next.send(edit)).status()).toBe(403);
    expect((await (await request.get(book.url)).json()).version).toBe(2);
    const permitted = await review(request,book,owner(),2,coords);
    expect((await permitted.send(edit)).ok()).toBeTruthy();
    expect(await (await permitted.decide("accept")).json()).toEqual({status:"accepted",revision:3});
    const snapshot = (await (await request.get(book.url+"/snapshot")).json()).artifact;
    expect(snapshot.payload.data.sheets[0].cells).toMatchObject([
      {row:1,column:1,value:56},{row:1,column:2,formula:"=SORT(Sales)"},
      {row:1,column:3,formula:"=SUM(Sales)"},{row:2,column:1,value:12}]);
    const overwrite = await review(request,book,owner(),3,coords);
    for (const cell of ["C2","C3"]) expect((await overwrite.send({cell,value:123})).status()).toBe(400);
    expect((await (await request.get(book.url)).json()).version).toBe(3);
  } finally { await request.delete(book.url); }
});

test("Studio 六种数组函数按整批新值试算，拒绝后不留下公式或结果",async({request})=>{
  const book = await create(request);
  const coords = ["B2","B3","B4","C2","C3","C4","B5","C5","D5"];
  const source = [25,10,25].map((value,i)=>({cell:"B"+(i+2),value}));
  try {
    for (const [formula,results] of [
      ["=SORT(B2:B4)",[10,25,25]],
      ["=SORTBY(B2:B4,B2:B4,-1)",[25,25,10]],
      ["=FILTER(B2:B4,B2:B4>15)",[25,25]],
      ["=UNIQUE(B2:B4)",[25,10]],
      ["=TRANSPOSE(B2:B4)",[25,10,25]],
      ["=SEQUENCE(3,1,B3,5)",[10,15,20]],
    ] as const) {
      const targets = formula.includes("TRANSPOSE") ? ["B5","C5","D5"] : ["C2","C3","C4"];
      const plan = await review(request,book,owner(),1,coords);
      const response = await plan.send({cells:[{cell:targets[0],formula},...source]});
      expect(response.ok(),formula + await response.text()).toBeTruthy();
      const [preview] = await (await plan.read()).json();
      expect(preview.cells[0]).toMatchObject({cell:targets[0],computed:results[0],after:formula});
      expect(preview.spill).toEqual(results.slice(1).map((computed,i)=>({cell:targets[i+1],anchor:targets[0],computed})));
      expect((await plan.decide("reject")).ok()).toBeTruthy();
      expect(await (await plan.read()).json()).toEqual([]);
    }
    const snapshot = (await (await request.get(book.url+"/snapshot")).json()).artifact;
    expect(snapshot.revision).toBe(1);
    expect(snapshot.payload.data.sheets[0].cells).toHaveLength(0);
  } finally { await request.delete(book.url); }
});

test("跨表来源严格限制直接和间接引用，禁止越界、跨表循环及撤权后确认",async({request})=>{
  const book=await create(request);
  const actor=sheetHeaders("design-01",both);
  try {
    await seedSources(request,book.id,book.url);
    expect((await request.put(book.url+"/collaborators/design-01",{data:{role:"editor"}})).ok()).toBeTruthy();
    const issue=(sources:SourceRange[])=>book.issue(actor,2,["B2"],sources);
    for(const sources of [[],[source("B2:B5")],[source("B2:B3"),source("B3")],[source("A1:A17")],
      [source("A1:K16"),source("L1")],[{sheetId:"sheet-1",range:"D2"}]]) {
      const rejected=await issue(sources);
      expect(rejected.status(),JSON.stringify(sources)).toBe(400);
      expect(await rejectionBody(rejected)).not.toContain("7654321");
    }
    const ranges=[source("B2:C3")];
    const plan=await review(request,book,actor,2,["B2"],ranges);
    for(const formula of ["=IF(FALSE,'销售 明细'!B4,0)","=SUM('销售 明细'!B2:B4)","='销售 明细'!C2","='销售 明细'!C3","=B3","=SEQUENCE(2)"]) {
      const rejected=await plan.send({cell:"B2",formula});
      expect(rejected.status(),formula).toBe(400);
      expect(await rejectionBody(rejected)).not.toContain("7654321");
    }
    const edit={cell:"B2",formula:crossFormula};
    expect((await plan.send({cell:"B3",value:0})).status()).toBe(400);
    expect((await plan.send({cell:"B2",value:0,sheetId:"detail"})).ok()).toBeFalsy();
    const sent=await plan.send(edit);
    expect(sent.ok(),await sent.text()).toBeTruthy();
    expect(await (await plan.read()).json()).toMatchObject([{sheetId:"sheet-1",computed:105,
      sourceRanges:[{...ranges[0],sheetName:"销售 明细"}]}]);
    const pending=await (await issue(ranges)).json();
    const policy=await request.put(book.url+"/spreadsheet-protections",{data:{
      expectedVersion:0,expectedRevision:2,rules:[{sheetId:"detail",defaultAccess:"hidden",members:{},
        range:{startRow:1,endRow:2,startColumn:1,endColumn:2}}],
    }});
    expect(policy.ok(),await policy.text()).toBeTruthy();
    expect((await issue(ranges)).status()).toBe(403);
    expect((await consume(request,pending.reference,actor)).status()).toBe(403);
    expect((await plan.decide("accept")).ok()).toBeFalsy();
    expect((await (await request.get(book.url)).json()).version).toBe(2);
  }finally{await request.delete(book.url)}
});

test("跨表多来源按表解析多级依赖，允许只读输入并将溢出限制在目标表",async({request})=>{
  const book=await create(request);
  const actor=sheetHeaders("design-01",both);
  try {
    await seedSources(request,book.id,book.url);
    expect((await request.put(book.url+"/collaborators/design-01",{data:{role:"editor"}})).ok()).toBeTruthy();
    const policy=await request.put(book.url+"/spreadsheet-protections",{data:{
      expectedVersion:0,expectedRevision:2,rules:[{sheetId:"detail",defaultAccess:"view",members:{},
        range:{startRow:1,endRow:3,startColumn:1,endColumn:2}}],
    }});
    expect(policy.ok(),await policy.text()).toBeTruthy();
    const plan=await review(request,book,actor,2,["B2","C2","D2"],[source("C2"),source("B4"),source("B2:B3")]);
    const sent=await plan.send({cells:[
      {cell:"B2",formula:"='销售 明细'!C2+1"},
      {cell:"C2",formula:"=TRANSPOSE('销售 明细'!B2:B3)"},
    ]});
    expect(sent.ok(),await sent.text()).toBeTruthy();
    expect(await (await plan.read()).json()).toMatchObject([{sheetId:"sheet-1",
      cells:[{cell:"B2",computed:7654322},{cell:"C2",computed:40}],spill:[{cell:"D2",computed:65}]}]);
    const accepted=await plan.decide("accept");
    expect(accepted.ok(),await accepted.text()).toBeTruthy();
    expect((await (await request.get(book.url)).json()).version).toBe(3);
  }finally{await request.delete(book.url)}
});

test("跨表相同坐标不能代替另一张表的授权，表名含单引号时按实际名称绑定",async({request})=>{
  const book=await create(request);
  try {
    await seedSources(request,book.id,book.url);
    const tx=randomUUID();
    const seeded=await request.post(book.url+"/transactions",{
      headers:{"if-match":'"2"',"x-transaction-id":tx},
      data:{protocolVersion:1,transactionId:tx,intentId:randomUUID(),artifactId:book.id,actorId:"dev-user",origin:"local",baseRevision:2,
        commands:[
          {type:"createSheet",id:"returns",name:"Q1'退货"},
          {type:"setCell",sheetId:"returns",row:1,column:1,value:7},
        ].map(payload=>({commandId:randomUUID(),typeId:"spreadsheet."+payload.type,payload}))},
    });
    expect(seeded.ok(),await seeded.text()).toBeTruthy();
    const edit={cell:"B2",formula:"='销售 明细'!B2-'Q1''退货'!B2"};
    const partial=await review(request,book,owner(),3,["B2"],[source("B2")]);
    expect((await partial.send(edit)).status()).toBe(400);
    const ranges=[source("B2"),{sheetId:"returns",range:"B2"}];
    const full=await review(request,book,owner(),3,["B2"],ranges);
    const sent=await full.send(edit);
    expect(sent.ok(),await sent.text()).toBeTruthy();
    expect(await (await full.read()).json()).toMatchObject([{sheetId:"sheet-1",computed:33,
      sourceRanges:[{...ranges[0],sheetName:"销售 明细"},{...ranges[1],sheetName:"Q1'退货"}]}]);
    expect((await full.decide("accept")).ok()).toBeTruthy();
  }finally{await request.delete(book.url)}
});

test("已有数组重算要求完整授权，预览后保护一个结果格即阻止整批写入",async({request})=>{
  const book=await create(request);
  const actor=sheetHeaders("design-01",both);
  try {
    await seedRecalculation(request,book.id,book.url);
    expect((await request.put(book.url+"/collaborators/design-01",{data:{role:"editor"}})).ok()).toBeTruthy();
    const coords=["B2","C3","D3","C4","D4"];
    const edit={cell:"B2",value:120};
    for(const missing of ["C3","D4"]) {
      const incomplete=await review(request,book,actor,2,coords.filter(c=>c!==missing));
      const rejected=await incomplete.send(edit);
      expect(rejected.status()).toBe(400);
      expect(await rejectionBody(rejected)).not.toContain("370");
    }
    const plan=await review(request,book,actor,2,coords);
    const sent=await plan.send(edit);
    expect(sent.ok(),await sent.text()).toBeTruthy();
    expect(await (await plan.read()).json()).toMatchObject([{cell:"B2",recalculated:[
      {cell:"D3",before:110,computed:130},{cell:"C4",before:210,computed:250},{cell:"D4",before:310,computed:370},
    ]}]);
    const policy=await request.put(book.url+"/spreadsheet-protections",{data:{
      expectedVersion:0,expectedRevision:2,rules:[{sheetId:"sheet-1",defaultAccess:"view",members:{},
        range:{startRow:3,endRow:3,startColumn:3,endColumn:3}}],
    }});
    expect(policy.ok(),await policy.text()).toBeTruthy();
    expect(await (await plan.read()).json()).toEqual([{id:plan.requestId,stale:true}]);
    expect((await plan.decide("accept")).status()).toBe(409);
    const locked=await review(request,book,actor,2,coords);
    expect((await locked.send(edit)).status()).toBe(403);
    expect((await (await request.get(book.url)).json()).version).toBe(2);
  }finally{await request.delete(book.url)}
});

test("来源表改名时清空旧选择，重新选择后使用新表名并拒绝旧交接",async({browser,request,baseURL})=>{
  const book=await create(request);
  const office=await browser.newPage({baseURL,...sheetSession("dev-user",both)});
  try {
    await seedSources(request,book.id,book.url);
    await office.context().route("**/superagent**",route=>route.fulfill({body:"Studio"}));
    await office.goto("/?doc="+book.id+"#sheet=detail&range=B2");
    const cell=office.locator('[data-cell="1:1"]');
    const sources=office.getByRole("button",{name:"管理跨表来源"});
    const pin=async()=>{
      await expect(cell).toHaveText("40");
      await cell.click();
      await office.locator('[data-cell="2:1"]').click({modifiers:["Shift"]});
      await sources.click();
      await office.getByRole("button",{name:"将选区添加为只读来源"}).click();
      await expect(sources).toHaveText("1");
    };
    await pin();
    const pending=await (await book.issue(owner(),2,["B2"],[source("B2:B3")])).json();
    expect(pending.reference).toBeTruthy();
    await office.locator(".ss__sheet-tab").last().click({button:"right"});
    await office.getByRole("menuitem",{name:"重命名工作表",exact:true}).click();
    const input=office.locator(".ss__sheet-rename");
    await input.fill("Q1 O'Brien");
    await input.press("Enter");
    await expect.poll(async()=>(await (await request.get(book.url)).json()).version).toBe(3);
    await expect(sources).toHaveText("");
    expect((await consume(request,pending.reference)).status()).toBe(409);
    await pin();
    await sources.click();
    await office.getByRole("button",{name:"移除来源 Q1 O'Brien B2:B3"}).click();
    await expect(sources).toHaveText("");
    await pin();
    await office.locator(".ss__sheet-tab").first().click();
    await expect(cell).toHaveText("100");
    await cell.click();
    const [issued]=await Promise.all([
      office.waitForResponse(r=>r.url().endsWith("/agent-context")),
      office.getByRole("button",{name:"问 Studio"}).click(),
    ]);
    const resolved=await (await consume(request,(await issued.json()).reference)).json();
    expect(resolved.metadata.sourceRanges).toEqual([{...source("B2:B3"),sheetName:"Q1 O'Brien"}]);
    expect(resolved.selectionText).not.toContain("销售 明细");
    const status=root+"/office-context/proposals/"+resolved.requestId;
    const send=(formula:string)=>request.post(status,{headers:owner(),data:{cell:"B2",formula}});
    expect((await send(crossFormula)).status()).toBe(400);
    expect((await send("=SUM('Q1 O''Brien'!B2:B3)")).ok()).toBeTruthy();
    await expect(office.getByRole("complementary",{name:"Studio 表格修改预览"})).toContainText("试算　105");
  }finally{
    await office.context().close();
    await request.delete(book.url);
  }
});

for (const scalar of [true,false]) test((scalar ? "普通公式" : "已有数组")+"跨表重算按方向核验，来源可读但不能连带改动另一张表的结果",async({request})=>{
  const book=await create(request);
  try {
    const tx=randomUUID();
    const result=await request.post(book.url+"/transactions",{
      headers:{"if-match":'"1"',"x-transaction-id":tx},
      data:{protocolVersion:1,transactionId:tx,intentId:randomUUID(),artifactId:book.id,actorId:"dev-user",origin:"local",baseRevision:1,
        commands:[
          {type:"createSheet",id:"detail",name:"销售 明细"},
          {type:"setCell",sheetId:"detail",row:1,column:1,value:50},
          {type:"setCell",sheetId:"sheet-1",row:1,column:1,value:10},
          {type:"setCell",sheetId:"sheet-1",row:2,column:1,value:20},
          {type:"setCell",sheetId:"sheet-1",row:1,column:2,formula:scalar ? "=B2+'销售 明细'!B2" : "=SEQUENCE(2,1,'销售 明细'!B2,B2)"},
          {type:"setCell",sheetId:"detail",row:1,column:2,formula:scalar ? "='sheet-1'!B3+876543" : "=SEQUENCE(2,1,876543,'sheet-1'!B3)"},
        ].map(payload=>({commandId:randomUUID(),typeId:"spreadsheet."+payload.type,payload}))},
    });
    expect(result.ok(),await result.text()).toBeTruthy();
    const coords=["B2","B3","C2","C3"];
    const plain=await review(request,book,owner(),2,coords);
    const edit={cell:"B2",value:12};
    expect((await plain.send(edit)).status()).toBe(400);
    const withSource=await review(request,book,owner(),2,coords,[source("B2")]);
    const rejected=await withSource.send({cells:[edit,{cell:"B3",value:21}]});
    expect(rejected.status()).toBe(403);
    expect(await rejectionBody(rejected)).not.toContain("876543");
    expect(await (await withSource.read()).json()).toEqual([]);
    const sent=await withSource.send(edit);
    expect(sent.ok(),await sent.text()).toBeTruthy();
    expect(await (await withSource.read()).json()).toMatchObject([scalar ? {formulaEffects:[
      {cell:"C2",formula:"=B2+'销售 明细'!B2",before:60,computed:62}
    ]} : {recalculated:[
      {anchor:"C2",cell:"C3",before:60,computed:62}
    ]}]);
    expect((await withSource.decide("accept")).ok()).toBeTruthy();
    const snapshot=(await (await request.get(book.url+"/snapshot")).json()).artifact;
    expect(snapshot.revision).toBe(3);
    expect(snapshot.payload.data.sheets[0].cells).toContainEqual(expect.objectContaining({row:2,column:1,value:20}));
  }finally{await request.delete(book.url)}
});

test("普通公式联动需完整授权，保护下游公式后旧预览失效",async({request})=>{
  const book=await create(request);
  const actor=sheetHeaders("design-01",both);
  try {
    await seedRecalculation(request,book.id,book.url,true);
    expect((await request.put(book.url+"/collaborators/design-01",{data:{role:"editor"}})).ok()).toBeTruthy();
    const coords=["B2","C2","D2","C3"];
    const edit={cell:"B2",value:120};
    for(const missing of ["C2","D2"]) {
      const incomplete=await review(request,book,actor,2,coords.filter(c=>c!==missing));
      const rejected=await incomplete.send(edit);
      expect(rejected.status()).toBe(400);
      expect(await rejectionBody(rejected)).not.toMatch(/=C2\+B2|=B2\*2|360/);
      expect(await (await incomplete.read()).json()).toEqual([]);
    }
    const plan=await review(request,book,actor,2,coords);
    expect((await plan.send({...edit,formulaEffects:[]})).status()).toBe(422);
    const sent=await plan.send(edit);
    expect(sent.ok(),await sent.text()).toBeTruthy();
    expect(await (await plan.read()).json()).toMatchObject([{cell:"B2",formulaEffects:[
      {cell:"C2",formula:"=B2*2",before:200,computed:240},{cell:"D2",formula:"=C2+B2",before:300,computed:360},
    ]}]);
    const policy=await request.put(book.url+"/spreadsheet-protections",{data:{
      expectedVersion:0,expectedRevision:2,rules:[{sheetId:"sheet-1",defaultAccess:"view",members:{},
        range:{startRow:1,endRow:1,startColumn:3,endColumn:3}}],
    }});
    expect(policy.ok(),await policy.text()).toBeTruthy();
    expect(await (await plan.read()).json()).toEqual([{id:plan.requestId,stale:true}]);
    expect((await plan.decide("accept")).status()).toBe(409);
    const locked=await review(request,book,actor,2,coords);
    expect((await locked.send(edit)).status()).toBe(403);
    expect((await (await request.get(book.url)).json()).version).toBe(2);
  }finally{await request.delete(book.url)}
});
