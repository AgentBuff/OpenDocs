import { randomUUID } from "node:crypto";
import { sheetHeaders, sheetSession } from "../support/sheetIdentity.js";
import { expect, test, type Page } from "@playwright/test";

const root = "http://127.0.0.1:8788/api/artifacts";
const cell = (p: Page, row: number) => p.locator('[data-cell="' + row + ':0"]');
const privacy = (p: Page) => p.getByRole("toolbar", { name: "协作" }).getByRole("button", { name: "隐私填写", exact: true });
async function fill(p: Page, row: number, value: string) {
  await cell(p, row).dblclick();
  const input = p.locator(".ss-grid__editor");
  await input.fill(value);
  // A peer may have committed before this tab received its revision event.
  // A 409 is only intermediate if the same transaction succeeds afterwards.
  const attempts: string[] = [];
  const submitted = p.waitForResponse(r => {
    if (!r.url().endsWith("/transactions") || r.request().method() !== "POST") return false;
    attempts.push(r.request().postDataJSON().transactionId);
    return r.status() !== 409;
  }, {timeout: 12000});
  await input.press("Enter");
  expect((await submitted).status()).toBe(200);
  expect(new Set(attempts).size).toBe(1);
  await expect(cell(p, row)).toHaveText(value);
}

test("先锁定后分享，按账号批量分配已有行和空行，在线收回填写权限", async ({ page, browser, request }, info) => {
  test.skip(!process.env.SHEET_TEST_KEY, "需要独立的 Core 测试身份");
  const { id } = await (await request.post(root, { data: { kind: "spreadsheet", title: "企业分行收集" } })).json();
  const url = root + "/" + id;
  const writer = await browser.newPage(sheetSession("writer"));
  const other = await browser.newPage(sheetSession("second"));
  const dialog = page.getByRole("dialog", { name: "隐私填写" });
  const confirm = dialog.getByLabel(/已核对名单/);
  const roster = dialog.getByLabel("分配名单");
  try {
    await page.goto("/?doc=" + id);
    await fill(page, 0, "部门");
    await fill(page, 1, "财务");
    await fill(page, 2, "技术");
    await page.getByRole("tab", { name: "协作" }).click();
    await privacy(page).click();
    const encrypted = process.env.OO_E2E_ENCRYPTED === "1";
    await expect(dialog).toContainText(encrypted ? "服务端数据库和文件已加密存储" : "当前服务未启用存储加密");
    expect((await (await request.get(url+"/spreadsheet-protections")).json()).storageEncrypted).toBe(encrypted);
    await dialog.getByLabel("按名单分配整行").check();
    await dialog.getByLabel("首行是公开表头，协作者只读").check();
    await expect(dialog).toContainText("空名单");
    await confirm.check();
    await dialog.getByText("开启隐私填写").click();
    await expect(dialog).toBeHidden();
    for (const name of ["writer","second"]) {
      expect((await request.put(url + "/collaborators/" + name, { data: { role: "editor" } })).status()).toBe(204);
    }
    await writer.goto("/?doc=" + id);
    await expect(writer.getByText("尚未分配填写行")).toBeVisible();
    await expect(cell(writer, 0)).toHaveText("部门");
    await expect(cell(writer, 1)).toHaveAttribute("data-access", "hidden");
    await expect(cell(writer, 3)).toHaveAttribute("data-access", "hidden");
    await privacy(page).click();
    await dialog.getByLabel("工作表行号").fill("2");
    await dialog.getByLabel("指定编辑者").selectOption("writer");
    await dialog.getByRole("button", { name: "添加" }).click();
    await expect(roster).toHaveValue("2\twriter");
    await roster.fill("2\twriter\n2\tsecond");
    await expect(dialog.getByRole("alert")).toContainText("重复分配");
    await expect(dialog.getByText("保存名单")).toBeDisabled();
    await roster.fill("2\twriter\n3\tsecond\n900\twriter");
    await confirm.check();
    await dialog.screenshot({ path: info.outputPath("roster.png") });
    await dialog.getByText("保存名单").click();
    await expect(dialog).toBeHidden();
    await expect(cell(writer, 1)).toHaveText("财务", { timeout: 15000 });
    await expect(cell(writer, 2)).toHaveAttribute("data-access", "hidden");
    await expect(cell(writer, 2)).toHaveText("");
    await writer.getByRole("tab", { name: "数据", exact: true }).click();
    await writer.getByRole("toolbar", { name: "数据", exact: true }).getByRole("button", { name: "筛选视图", exact: true }).click();
    await writer.getByRole("menuitem", { name: "开启个人筛选", exact: true }).click();
    await writer.getByRole("button", { name: "筛选 A 列", exact: true }).click();
    const picker = writer.getByRole("dialog", { name: "筛选 A 列" });
    await expect(picker.getByLabel("财务")).toBeVisible();
    await expect(picker).not.toContainText("技术");
    await expect(picker.getByLabel("筛选对所有人可见")).toBeDisabled();
    await picker.getByRole("searchbox").press("Escape");
    await writer.getByRole("button", { name: "退出个人筛选" }).click();
    await other.goto("/?doc=" + id);
    await expect(cell(other, 1)).toHaveAttribute("data-access", "hidden");
    await expect(cell(other, 2)).toHaveText("技术");
    await fill(other, 2, "研发");
    await expect(cell(page, 2)).toHaveText("研发", { timeout: 15000 });
    await cell(writer, 1).click();
    await writer.getByRole("button", { name: "定位我的行（2）" }).click();
    await fill(writer, 899, "财务补录");
    const saved = (await (await request.get(url + "/snapshot")).json()).artifact;
    expect(saved.revision).toBe(6);
    expect(saved.payload.data.sheets[0].cells).toContainEqual(expect.objectContaining({ row: 899, column: 0, value: "财务补录" }));
    for (const path of ["/snapshot", "/export/csv", "/export/html", "/projection/spreadsheet?sheetId=sheet-1&startRow=0&endRow=900&startColumn=0&endColumn=1"]) {
      const reply = await request.get(url + path, { headers: sheetHeaders("second") });
      expect(reply.ok()).toBeTruthy();
      const text = await reply.text();
      expect(text).toContain("研发");
      expect(text).not.toContain("财务");
    }
    await writer.reload();
    await expect(cell(writer, 1)).toHaveText("财务");
    await page.reload();
    await cell(page, 1).click();
    await page.getByRole("tab", { name: "协作" }).click();
    await privacy(page).click();
    await expect(roster).toHaveValue("2\twriter\n3\tsecond\n900\twriter");
    await roster.fill("3\tsecond");
    await confirm.check();
    await dialog.getByText("保存名单").click();
    await expect(dialog).toBeHidden();
    await expect(cell(writer, 1)).toHaveAttribute("data-access", "hidden", { timeout: 15000 });
    await expect(cell(writer, 1)).toHaveText("");
    await expect(cell(page, 1)).toHaveText("财务");
  } finally {
    await Promise.all([writer.close(), other.close()]);
    await request.delete(url);
  }
});

test("权限变更即时生效，改派他人行保留我的草稿，撤回本人行关闭编辑器", async ({ browser, request }) => {
  test.skip(!process.env.SHEET_TEST_KEY, "需要独立的 Core 测试身份");
  const { id } = await (await request.post(root, { data: { kind: "spreadsheet", title: "分工调整" } })).json();
  const url = root + "/" + id;
  const writer = await browser.newPage(sheetSession("writer"));
  const mine = { row: 1, userId: "writer" };
  const second = { row: 2, userId: "second" };
  const patch = async (expectedVersion: number, assignments: typeof mine[]) => {
    const result = await request.patch(url + "/spreadsheet-protections", { data: { sheetId: "sheet-1",
      column: 0, wholeRow: true, enabled: true, expectedVersion, expectedRevision: 1, assignments } });
    expect(result.status(), await result.text()).toBe(200);
  };
  try {
    for (const name of ["writer", "second"]) {
      expect((await request.put(url + "/collaborators/" + name, { data: { role: "editor" } })).status()).toBe(204);
    }
    await patch(0,[mine]);
    await writer.goto("/?doc=" + id);
    await cell(writer, 1).dblclick();
    const input = writer.locator(".ss-grid__editor");
    await input.fill("未提交的个人信息");
    const seen = writer.waitForResponse(async res => res.url().endsWith("/spreadsheet-protections") &&
      res.ok() && (await res.json()).version === 2, { timeout: 3500 });
    await patch(1,[mine, second]);
    await seen;
    await expect(input).toBeFocused();
    await expect(input).toHaveValue("未提交的个人信息");
    await patch(2,[second]);
    await expect(cell(writer, 1)).toHaveAttribute("data-access", "hidden", { timeout: 3500 });
    await expect(input).toHaveCount(0);
    await expect(writer.getByRole("textbox", { name: "公式栏", exact: true })).toHaveValue("");
    expect((await (await request.get(url)).json()).version).toBe(1);
    expect(await (await request.get(url+"/snapshot")).text()).not.toContain("未提交的个人信息");
  } finally {
    await writer.close();
    await request.delete(url);
  }
});

test("开启整行隐私后，已打开的批注和历史版本关闭，重连只显示最新授权数据", async ({ browser, request }) => {
  test.skip(!process.env.SHEET_TEST_KEY, "需要独立的 Core 测试身份");
  const { id } = await (await request.post(root, { data: { kind: "spreadsheet", title: "权限同步" } })).json();
  const url = root + "/" + id;
  const writer = await browser.newPage(sheetSession("writer"));
  const other = await browser.newPage(sheetSession("second"));
  try {
    const thread = { threadId: randomUUID(), messageId: randomUUID(), body: "旧批注中的敏感信息",
      anchor: { version: 1, revision: 1, sheetId: "sheet-1", row: 0, column: 0 }, mentions: [] };
    expect((await request.post(url + "/reviews", { data: thread })).status()).toBe(201);
    for (const name of ["writer","second"]) {
      expect((await request.put(url + "/collaborators/" + name, { data: { role: "editor" } })).status()).toBe(204);
    }
    await writer.goto("/?doc=" + id);
    await cell(writer,0).getByLabel("查看批注 A1").click();
    await expect(writer.getByText(thread.body)).toBeVisible();
    await other.goto("/?doc=" + id);
    const history = other.getByRole("dialog", { name: "历史版本" });
    await other.getByRole("button", { name: "历史", exact: true }).click();
    await expect(history).toBeVisible();
    const data = { sheetId: "sheet-1", column: 0, expectedRevision: 1, enabled: true, wholeRow: true };
    const path = url + "/spreadsheet-protections";
    expect((await request.patch(path, { data: { ...data, expectedVersion: 0, assignments: [{ row: 0, userId: "writer" }] } })).ok()).toBeTruthy();
    await expect(history).toHaveCount(0,{timeout:3500});
    await expect(writer.getByText(thread.body)).toHaveCount(0,{timeout:3500});
    await expect(writer.getByRole("button",{name:"定位我的行（1）"})).toBeVisible();
    await expect(other.getByRole("button", { name: "历史", exact: true })).toBeDisabled();
    const headers = sheetHeaders("writer");
    for (const endpoint of ["/events", "/revisions", "/revisions/1", "/export/xlsx?version=1"]) {
      expect((await request.get(url+endpoint,{headers})).status()).toBe(403);
    }
    const reviews = await request.get(url + "/reviews", { headers });
    expect(reviews.status()).toBe(200);
    expect(await reviews.text()).not.toContain(thread.body);
    await writer.context().setOffline(true);
    await expect(cell(writer,0)).toHaveCount(0);
    expect((await request.patch(path, { data: { ...data, expectedVersion: 1, assignments: [] } })).ok()).toBeTruthy();
    await writer.context().setOffline(false);
    await expect(cell(writer,0)).toHaveAttribute("data-access","hidden");
    await expect(writer.getByText(thread.body)).toHaveCount(0);
  } finally {
    await Promise.all([writer.close(),other.close()]);
    await request.delete(url);
  }
});

test("所有者在名单中间插行，未提交输入不会落到旧坐标，删除空行后权限跟回", async ({page,browser,request})=>{
  const {id}=await (await request.post(root,{data:{kind:"spreadsheet",title:"调整员工行号"}})).json();
  const url=root+"/"+id;
  const peer=await browser.newPage(sheetSession("writer"));
  const policy=async()=> (await (await request.get(url+"/spreadsheet-protections")).json()).privateColumns[0];
  const row=(r:number)=>page.locator('[data-row="'+r+'"]');
  try {
    await page.goto("/?doc="+id);
    await fill(page,0,"姓名");
    await fill(page,1,"甲员工");
    await fill(page,2,"乙员工");
    for (const user of ["writer","second"])
      expect((await request.put(url+"/collaborators/"+user,{data:{role:"editor"}})).ok()).toBeTruthy();
    const assignments=[{row:1,userId:"writer"},{row:2,userId:"second"},{row:999,userId:"writer"}];
    expect((await request.patch(url+"/spreadsheet-protections",{data:{expectedVersion:0,expectedRevision:4,sheetId:"sheet-1",column:0,
      enabled:true,wholeRow:true,publicHeader:true,assignments}})).ok()).toBeTruthy();
    await page.reload();
    await peer.goto("/?doc="+id);
    await expect(cell(peer,1)).toHaveText("甲员工");
    await expect(cell(peer,2)).toHaveAttribute("data-access","hidden");
    await peer.locator('[data-row="1"]').click({button:"right"});
    await expect(peer.getByRole("menuitem",{name:"在上方插入"})).toBeDisabled();
    await peer.keyboard.press("Escape");
    await cell(peer,1).dblclick();
    await peer.locator(".ss-grid__editor").fill("不能自动写到新位置");
    await row(0).click({button:"right"});
    await expect(page.getByRole("menuitem",{name:"在上方插入"})).toBeDisabled();
    await page.keyboard.press("Escape");
    await row(1).click({button:"right"});
    await page.getByRole("spinbutton",{name:"插入行数"}).fill("2");
    await page.getByRole("menuitem",{name:"在上方插入"}).click();
    await expect.poll(async()=> (await policy()).assignments).toEqual(assignments.map(a=>({...a,row:a.row+2})));
    await expect(cell(peer,3)).toHaveText("甲员工");
    await expect(cell(peer,1)).toHaveAttribute("data-access","hidden");
    await expect(cell(peer,4)).toHaveAttribute("data-access","hidden");
    await expect(peer.locator(".ss-grid__editor")).toHaveCount(0);
    expect(await (await request.get(url+"/snapshot")).text()).not.toContain("不能自动写到新位置");
    await peer.getByRole("button",{name:"继续填写 A4"}).click();
    await expect(peer.locator(".ss-grid__editor")).toHaveValue("不能自动写到新位置");
    await peer.locator(".ss-grid__editor").fill("甲已核对");
    await peer.keyboard.press("Enter");
    await expect(cell(page,3)).toHaveText("甲已核对");
    await row(3).click({button:"right"});
    await page.getByRole("menuitem",{name:"删除所在行"}).click();
    await expect(page.getByText(/不能删除已分配的行/)).toBeVisible();
    await row(1).click();
    await row(2).click({modifiers:["Shift"]});
    await row(2).click({button:"right"});
    await page.getByRole("menuitem",{name:"删除所在行"}).click();
    await expect.poll(async()=> (await policy()).assignments).toEqual(assignments);
    await expect(cell(peer,1)).toHaveText("甲已核对");
    await expect(cell(peer,2)).toHaveAttribute("data-access","hidden");
    expect((await (await request.get(url)).json()).version).toBe(7);
    await cell(peer,1).dblclick();
    await peer.locator(".ss-grid__editor").fill("列移动后核对");
    await page.locator(".ss-grid__colhead-cell[data-col='0']").click({button:"right"});
    await page.getByRole("menuitem",{name:"在左侧插入列",exact:true}).click();
    await expect(peer.locator('[data-cell="1:1"]')).toHaveText("甲已核对");
    await expect(cell(peer,1)).toHaveText("");
    await peer.getByRole("button",{name:"继续填写 B2"}).click();
    await expect(peer.locator(".ss-grid__editor")).toHaveValue("列移动后核对");
    await peer.keyboard.press("Enter");
    await expect(page.locator('[data-cell="1:1"]')).toHaveText("列移动后核对");
    await expect(cell(page,1)).toHaveText("");
    await expect(peer.locator('[data-cell="2:1"]')).toHaveAttribute("data-access","hidden");
  } finally {await peer.close(); await request.delete(url);}
});

test("名单填写前检查公式和合并区域，单列只查本列，定位表外公式不写入任何内容",async({page,request})=>{
  const {id}=await (await request.post(root,{data:{kind:"spreadsheet",title:"隐私填写条件检查"}})).json();
  const url=root+"/"+id, sheetId="sheet-1";
  const transactionId=randomUUID();
  const formula=(row:number,column:number)=>({type:"setCell",sheetId,row,column,value:null,formula:"=A1+8"});
  const commands=[formula(8100,2),formula(7999,1),
    {type:"mergeCells",sheetId,range:{startRow:1,startColumn:3,endRow:2,endColumn:4}}];
  try{
    const result=await request.post(url+"/transactions",{
      headers:{"If-Match":'"1"',"x-transaction-id":transactionId},
      data:{protocolVersion:1,transactionId,intentId:randomUUID(),artifactId:id,actorId:"privacy-tests",origin:"local",baseRevision:1,
        commands:commands.map(payload=>({typeId:"spreadsheet."+payload.type,commandId:randomUUID(),payload}))},
    });
    expect(result.ok(),await result.text()).toBeTruthy();
    await page.goto("/?doc="+id);
    await cell(page,0).click();
    await page.getByRole("tab",{name:"协作",exact:true}).click();
    await privacy(page).click();
    const dialog=page.getByRole("dialog",{name:"隐私填写"});
    const check=dialog.getByRole("region",{name:"保护范围检查"});
    const submit=dialog.getByRole("button",{name:"开启隐私填写"});
    await expect(submit).toBeEnabled();
    await expect(check).toHaveCount(0);
    await dialog.getByLabel("按名单分配整行").check();
    await expect(check).toContainText("公式 · 2 处");
    await expect(check).toContainText("合并单元格 · 1 处");
    await expect(check.getByText("定位 D2:E3")).toBeVisible();
    await expect(dialog.getByLabel("分配名单")).toHaveCount(0);
    await expect(submit).toBeDisabled();
    await dialog.getByLabel("仅当前列").check();
    await expect(submit).toBeEnabled();
    await dialog.getByLabel("按填写者锁定整行").check();
    await expect(submit).toBeDisabled();
    await check.getByText("定位 B8000").click();
    await expect(dialog).toHaveCount(0);
    const point=page.locator('[data-cell="7999:1"]');
    await expect(point).toBeInViewport();
    await expect(point).toHaveClass(/is-selected/);
    await expect(point).toHaveText("8");
    await privacy(page).click();
    await expect(check).toContainText("公式 · 1 处");
    await expect(check).not.toContainText("合并单元格");
    await expect(submit).toBeDisabled();
    expect((await (await request.get(url+"/spreadsheet-protections")).json()).version).toBe(0);
    expect((await (await request.get(url+"/snapshot")).json()).artifact.revision).toBe(2);
  } finally {await request.delete(url);}
});

test("名单填写前检查期间另一窗口修改了表格，必须重新核对才能开启",async({page,request,browser})=>{
  const {id}=await (await request.post(root,{data:{kind:"spreadsheet",title:"并行检查名单"}})).json();
  const url=root+"/"+id;
  const peer=await browser.newPage(sheetSession("dev-user"));
  try {
    await Promise.all([page,peer].map(p=>p.goto("/?doc="+id)));
    const dialog=page.getByRole("dialog",{name:"隐私填写"});
    const open=dialog.getByRole("button",{name:"开启隐私填写"});
    await page.getByRole("tab",{name:"协作",exact:true}).click();
    await privacy(page).click();
    await dialog.getByLabel("按名单分配整行").check();
    await dialog.getByLabel(/已核对名单/).check();
    await expect(open).toBeEnabled();
    await fill(peer,2,"新数据");
    await expect(dialog.getByRole("alert")).toContainText("工作表已更新");
    await expect(open).toBeDisabled();
    await dialog.getByRole("button",{name:"取消"}).click();
    await expect(cell(page,2)).toHaveText("新数据");
    await privacy(page).click();
    await dialog.getByLabel("按名单分配整行").check();
    await expect(dialog.getByLabel(/已核对名单/)).not.toBeChecked();
    await expect(open).toBeDisabled();
    expect((await (await request.get(url+"/spreadsheet-protections")).json()).version).toBe(0);
  } finally {await peer.close();await request.delete(url);}
});
