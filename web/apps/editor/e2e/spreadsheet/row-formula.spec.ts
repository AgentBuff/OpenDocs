import { expect, test, type Page } from "@playwright/test";
import { sheetHeaders, sheetSession } from "../support/sheetIdentity.js";
import { readArtifactRevision } from "../support/fixtures.js";

const root="http://127.0.0.1:8788/api/artifacts";
const cell=(p:Page,r:number,c:number)=>p.locator('[data-cell="'+r+':'+c+'"]');
const input=(p:Page)=>p.locator(".ss-grid__editor");
const bar=(p:Page)=>p.getByRole("textbox",{name:"公式栏"});
async function commit(p:Page) {
  const pending=p.waitForResponse(res=>res.url().endsWith("/transactions") &&
    res.request().method()==="POST" && res.status()!==409,{timeout:15000});
  await input(p).press("Enter");
  const res=await pending;
  expect(res.status(),await res.text()).toBe(200);
  await expect(input(p)).toHaveCount(0);
}
async function write(p:Page,r:number,c:number,text:string) {
  await cell(p,r,c).dblclick();
  await input(p).fill(text);
  await commit(p);
}

test("整行隐私保留同行公式，名单成员键入等号拖选计算，撤权隐藏公式、计算结果和导出",async({request,browser,page})=>{
  const {id}=await (await request.post(root,{data:{kind:"spreadsheet",title:"员工填报与本行计算"}})).json();
  const url=root+"/"+id,doc="/?doc="+id;
  const peer=await browser.newPage(sheetSession("writer"));
  const second=await browser.newPage(sheetSession("second"));
  try {
    await page.goto(doc);
    await write(page,0,0,"编号");
    await write(page,2,1,"7162");
    await write(page,2,2,"55");
    await write(page,2,3,"=B3+C3");
    await expect(cell(page,2,3)).toHaveText("7217");
    await page.getByRole("tab",{name:"协作",exact:true}).click();
    await page.getByRole("toolbar",{name:"协作"}).getByRole("button",{name:"隐私填写",exact:true}).click();
    const dialog=page.getByRole("dialog",{name:"隐私填写"});
    await expect(dialog.getByRole("region",{name:"保护范围检查"})).toContainText("公式 · 1 处");
    await dialog.getByLabel("按名单分配整行").check();
    await expect(dialog).toContainText("支持同行公式");
    await dialog.getByLabel("首行是公开表头，协作者只读").check();
    await dialog.getByLabel(/已核对名单/).check();
    await dialog.getByText("开启隐私填写").click();
    await expect(dialog).toHaveCount(0);
    for (const name of ["writer","second"]) {
      expect((await request.put(url+"/collaborators/"+name,{data:{role:"editor"}})).status()).toBe(204);
    }
    const policy=url+"/spreadsheet-protections";
    const list=[{row:1,userId:"writer"},{row:2,userId:"second"}];
    const assign=async(assignments:typeof list)=>{
      const {version}=await (await request.get(policy)).json();
      const result=await request.patch(policy,{data:{expectedVersion:version,expectedRevision:await readArtifactRevision(request,id),
        sheetId:"sheet-1",column:0,wholeRow:true,enabled:true,publicHeader:true,assignments}});
      expect(result.status(),await result.text()).toBe(200);
    };
    await assign(list);
    await Promise.all([peer.goto(doc),second.goto(doc)]);
    await expect(cell(second,2,3)).toHaveText("7217");
    await expect(cell(peer,2,3)).toHaveAttribute("data-access","hidden");
    await write(peer,1,0,"001002030405060708");
    await write(peer,1,1,"1234");
    await write(peer,1,2,"56.5");
    await cell(peer,1,3).click();
    await peer.keyboard.press("=");
    await expect(input(peer)).toHaveValue("=");
    await peer.keyboard.type("SUM(");
    await cell(peer,1,2).dragTo(cell(peer,1,1));
    await expect(input(peer)).toHaveValue("=SUM(B2:C2");
    await commit(peer);
    await expect(cell(peer,1,3)).toHaveText("1290.5");
    await expect(cell(page,1,3)).toHaveText("1290.5");
    await expect(cell(second,1,3)).toHaveText("");
    await peer.reload();
    await expect(cell(peer,1,0)).toHaveText("001002030405060708");
    await cell(peer,1,3).click();
    await expect(bar(peer)).toHaveValue("=SUM(B2:C2)");
    await expect(cell(peer,1,3)).toHaveText("1290.5");
    await write(peer,1,4,"=XMATCH(56.5,B2:C2,0,-1)");
    await expect(cell(peer,1,4)).toHaveText("2");
    await expect(cell(page,1,4)).toHaveText("2");
    await expect(cell(second,1,4)).toHaveAttribute("data-access","hidden");
    const revision=await readArtifactRevision(request,id);
    for (const formula of ["=XMATCH(56.5,B2:C3)", "=XLOOKUP(1234,B2:C2,B2:C2,B3)", "=IF(FALSE,B3,1)", '=INDIRECT("B2")', "=OFFSET(B2,0,0)"]) {
      await cell(peer,1,3).dblclick();
      await input(peer).fill(formula);
      await input(peer).press("Enter");
      await expect(peer.getByText(/整行隐私只支持本行公式/)).toBeVisible();
      await expect(input(peer)).toHaveValue(formula);
      await input(peer).press("Escape");
      expect(await readArtifactRevision(request,id)).toBe(revision);
    }
    for(const endpoint of ["/snapshot","/projection/spreadsheet?sheetId=sheet-1&startRow=0&endRow=4&startColumn=0&endColumn=5","/export/csv","/export/html"]){
      for(const who of ["writer","second"]){
        const response=await request.get(url+endpoint,{headers:sheetHeaders(who)});
        expect(response.status()).toBe(200);
        const text=await response.text();
        expect(text).toContain(who==="writer" ? "001002030405060708" : "7162");
        expect(text).not.toMatch(who==="writer" ? /(?<![\w.-])(?:7162|7217)(?![\w.-])|B3\+C3/ : /001002030405060708|1290\.5|SUM\(B2:C2\)|XMATCH/);
      }
    }
    await assign([list[1]]);
    await expect(cell(peer,1,3)).toHaveAttribute("data-access","hidden");
    await expect(cell(peer,1,3)).toHaveText("");
    await expect(cell(peer,1,4)).toHaveText("");
    await expect(bar(peer)).not.toHaveValue("=SUM(B2:C2)");
    await expect(cell(page,1,3)).toHaveText("1290.5");
    for(const path of ["/revisions","/export/xlsx?version="+revision]) {
      expect((await request.get(url+path,{headers:sheetHeaders("writer")})).status()).toBe(403);
    }
  } finally { await peer.close();await second.close();await request.delete(url); }
});

test("整行隐私首次用公式认领，同行值更新触发重算，清空后其他人仍不能编辑",async({request,browser,page})=>{
  const {id}=await (await request.post(root,{data:{kind:"spreadsheet",title:"首填公式"}})).json();
  const url=root+"/"+id;
  const peer=await browser.newPage(sheetSession("writer"));
  const second=await browser.newPage(sheetSession("second"));
  try {
    const res=await request.patch(url+"/spreadsheet-protections",{data:{expectedVersion:0,expectedRevision:1,sheetId:"sheet-1",column:0,enabled:true,wholeRow:true}});
    expect(res.status()).toBe(200);
    for (const name of ["writer","second"]) {
      expect((await request.put(url+"/collaborators/"+name,{data:{role:"editor"}})).status()).toBe(204);
    }
    await Promise.all([peer,second,page].map(p=>p.goto("/?doc="+id)));
    await write(peer,1,1,"=A2*2");
    await expect(cell(second,1,1)).toHaveAttribute("data-access","hidden");
    await write(peer,1,0,"487");
    await expect(cell(peer,1,1)).toHaveText("974");
    await expect(cell(page,1,1)).toHaveText("974");
    await write(peer,1,0,"");
    await write(peer,1,1,"");
    await second.reload();
    await expect(cell(second,1,1)).toHaveAttribute("data-access","hidden");
    await expect(cell(second,1,0)).toHaveText("");
    expect(await readArtifactRevision(request,id)).toBe(5);
  } finally { await peer.close();await second.close();await request.delete(url); }
});
