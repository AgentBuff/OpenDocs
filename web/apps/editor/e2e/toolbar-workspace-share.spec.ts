import { actorHeaders, actorSession, fixtureMember, signInAs } from "./support/officeIdentity.js";
import { randomUUID } from "node:crypto";
import { readFile } from "node:fs/promises";
import jsQR from "jsqr";
import { test, expect, type Locator, type Page } from "@playwright/test";
import { checkedControl, checkedGuard } from "./support/toolbarChecks.js";
const root = "http://127.0.0.1:8788/api/artifacts";
const button = (target: Page | Locator, name: string) => target.getByRole("button", { name, exact: true });
const account = () => "reader-" + randomUUID().slice(0,8);
const as = (id: string) => (actorHeaders(id));
const mark = (editor:string, area:string,...labels:string[]) => labels.forEach(label=>checkedControl(editor,area,label));
const kinds = [
  ["document","文档","文档"],
  ["spreadsheet","表格","表格"],
  ["presentation","演示文稿","幻灯片"],
  ["mindmap","思维导图","思维导图"],
  ["whiteboard","白板","白板"],
] as const;

async function decode(page:Page, svg:string) {
  const pixels = await page.evaluate(async source => {
    const image = new Image();
    image.src="data:image/svg+xml;charset=utf-8," + encodeURIComponent(source);
    await image.decode();
    const bitmap = new OffscreenCanvas(280,280);
    const ctx = bitmap.getContext("2d")!;
    ctx.drawImage(image,0,0,280,280);
    return Array.from(ctx.getImageData(0,0,280,280).data);
  },svg);
  return jsQR(Uint8ClampedArray.from(pixels),280,280)?.data;
}
async function openShare(page: Page, label: string) {
  if (label === "表格") await page.getByRole("tab",{name:"协作",exact:true}).click();
  await button(page,"分享").click();
  const share=page.getByRole("complementary",{name:label+"分享",exact:true});
  await expect(share).toBeVisible();
  return share;
}

for (const [kind,label,editor] of kinds) test(editor+"分享二维码解码、只读、编辑、撤权和无快照写入",async({page,request,browser},info)=>{
  test.setTimeout(90000);
  const guest=await fixtureMember(account());
  const created=await request.post(root,{data:{kind,title:"协作样例 · "+label}});
  expect(created.status()).toBe(201);
  const {id}=await created.json();
  const url=root+"/"+id;
  const peer=await browser.newPage(actorSession(as(guest)));
  try {
    await page.context().grantPermissions(["clipboard-read","clipboard-write"]);
    await page.goto("/?doc="+id+"&space=private&token=local#selection");
    const share=await openShare(page,label);
    const field=share.getByLabel(label+"链接",{exact:true});
    await field.click();
    const clean=new URL("/?doc="+id+"&shared=1",page.url()).href;
    expect(await field.evaluate((e:HTMLInputElement)=>e.value.slice(e.selectionStart!,e.selectionEnd!))).toBe(clean);
    await button(share,"复制链接").click();
    await expect.poll(()=>page.evaluate(()=>navigator.clipboard.readText())).toBe(clean);
    await button(share,"分享二维码").click();
    const svg=share.getByRole("img",{name:label+"分享二维码"});
    await expect(svg).toBeVisible();
    const [download]=await Promise.all([page.waitForEvent("download"),button(share,"下载二维码").click()]);
    const saved=await readFile(await download.path(),"utf-8");
    const decoded=await decode(page,saved);
    expect(decoded).toBe(clean);
    expect(await decode(page,await svg.evaluate(el=>new XMLSerializer().serializeToString(el)))).toBe(clean);
    await peer.goto(decoded!);
    await expect(peer.locator(".viewer-error")).toContainText(/权限|无权|授权|禁止/);
    expect((await request.get(url+"/access",{headers:as(guest)})).status()).toBe(403);
    if(kind==="document") await share.screenshot({path:info.outputPath("code.png")});
    await button(share,"分享二维码").click();
    await expect(svg).toBeHidden();
    mark(editor,"分享与授权",label+"链接","复制链接","分享二维码","下载二维码");
    mark(editor,kind==="spreadsheet"?"协作":"顶栏","分享");
    await share.getByLabel("用户 ID").fill(guest);
    await button(share,"保存权限").click();
    await expect(share.getByText(guest+" · 可查看",{exact:true})).toBeVisible();
    await peer.reload();
    const readers = {
      document:".document-reader", spreadsheet:"[aria-label=只读表格]", whiteboard:"[aria-label=只读白板]",
      mindmap:".space-map img", presentation:".presentation-playback",
    };
    await expect(peer.locator(readers[kind])).toBeVisible();
    await button(share,"调整权限 "+guest).click();
    await expect(share.getByLabel("用户 ID")).toHaveValue(guest);
    await share.getByRole("combobox",{name:"权限"}).click();
    await page.getByRole("option",{name:"可编辑",exact:true}).click();
    await button(share,"保存权限").click();
    await expect(share.getByText(guest+" · 可编辑",{exact:true})).toBeVisible();
    mark(editor,"分享与授权","用户 ID","权限","保存权限","调整权限");
    await peer.reload();
    const editors = {document:".doc-ribbon__card", spreadsheet:".ssr [role=toolbar]",whiteboard:".wb-dock",presentation:".pptr [role=toolbar]",mindmap:".mm-toolbar"};
    await expect(peer.locator(editors[kind]).first()).toBeVisible();
    const peerShare=await openShare(peer,label);
    await expect(peerShare.getByLabel("用户 ID")).toHaveCount(0);
    await expect(peerShare.getByRole("listitem")).toContainText(guest);
    await expect(peerShare.getByRole("button",{name:/移除|调整权限/})).toHaveCount(0);
    expect((await request.put(url+"/collaborators/other",{headers:as(guest),data:{role:"editor"}})).status()).toBe(403);
    await button(share,"移除 "+guest).click();
    await expect(share.getByRole("listitem")).toHaveCount(0);
    await peer.evaluate(()=>window.dispatchEvent(new Event("focus")));
    await expect(peer.locator(".viewer-error")).toBeVisible();
    expect((await request.get(url+"/snapshot",{headers:as(guest)})).status()).toBe(403);
    mark(editor,"分享与授权","移除成员");
    await button(share,"关闭").click();
    await expect(share).toHaveCount(0);
    mark(editor,"分享与授权","关闭");
    expect((await (await request.get(url)).json()).version).toBe(1);
  } finally {
    await peer.close();
    await request.delete(url);
  }
});

test("通知分页、未读筛选、单条与本页已读、从提及定位讨论、撤权清除",async({page,request},info)=>{
  const guest=await fixtureMember(account());
  const {id}=await (await request.post(root,{data:{kind:"spreadsheet",title:"项目预算"}})).json();
  const url=root+"/"+id;
  const grant=url+"/collaborators/"+guest;
  const inbox=page.getByRole("dialog",{name:"协作通知"});
  const open=async()=>{
    await button(page,"协作通知").click();
    await expect(inbox).toBeVisible();
  };
  const note=(...labels:string[])=>mark("工作台","通知中心",...labels);
  const create = async (i:number) => {
    const res=await request.post(url+"/reviews",{data:{threadId:randomUUID(),messageId:randomUUID(),
      body:"预算说明 "+i+"，请确认",mentions:[guest],anchor:{version:1,revision:1,sheetId:"sheet-1",row:i,column:0}}});
    expect(res.ok(),await res.text()).toBeTruthy();
  };
  try {
    expect((await request.put(grant,{data:{role:"editor"}})).status()).toBe(204);
    for(let i=1;i<=11;i++) await create(i);
    await signInAs(page, as(guest));
    await page.goto("/");
    await expect(button(page,"协作通知")).toHaveAttribute("title","有未读通知");
    await open();
    const links=inbox.getByRole("link");
    await expect(links).toHaveCount(10);
    await expect(links.first()).toContainText("预算说明 11，");
    mark("工作台","通知入口","协作通知");
    await button(inbox,"下一页通知").click();
    await expect(links).toHaveCount(2);
    await expect(links.last()).toContainText("更新了你的访问权限");
    await button(inbox,"上一页通知").click();
    await expect(links).toHaveCount(10);
    note("上一页通知","下一页通知");
    await button(inbox,"标记已读").first().click();
    await expect(inbox.locator(".is-seen")).toContainText("预算说明 11，");
    await button(inbox,"未读通知").click();
    await expect(inbox.getByText("预算说明 11，请确认")).toHaveCount(0);
    await expect(links.first()).toContainText("预算说明 10，");
    note("标记已读","未读通知");
    await button(inbox,"本页全部已读").click();
    await expect(links).toHaveCount(1);
    await expect(links.first()).toContainText("更新了你的访问权限");
    await button(inbox,"本页全部已读").click();
    await expect(inbox.getByText("暂无未读通知")).toBeVisible();
    await button(inbox,"关闭通知").click();
    await expect(inbox).toBeHidden();
    await expect(button(page,"协作通知")).toHaveAttribute("title","协作通知");
    note("本页全部已读","关闭通知");
    await page.reload();
    await open();
    await expect(inbox.locator(".is-seen")).toHaveCount(10);
    await create(12);
    await button(inbox,"刷新通知").click();
    await expect(links.first()).toContainText("预算说明 12，");
    await button(inbox,"未读通知").click();
    await expect(links).toHaveCount(1);
    await button(inbox,"全部通知").click();
    await expect(links).toHaveCount(10);
    note("刷新通知","全部通知");
    await inbox.screenshot({path:info.outputPath("inbox.png")});
    await links.first().click();
    const discussion=page.getByRole("complementary",{name:"表格批注"});
    await expect(discussion.getByText("预算说明 12，请确认")).toBeVisible();
    await discussion.getByLabel("回复内容").fill("确认 @dev-user");
    const [saved]=await Promise.all([
      page.waitForResponse(response=>response.request().method()==="POST"
        && response.url().includes("/artifacts/"+id+"/reviews/") && response.url().endsWith("/messages")),
      button(discussion,"发送回复").click(),
    ]);
    expect(saved.status()).toBe(201);
    await expect(discussion.getByText("确认 @dev-user")).toBeVisible();
    const item=(await (await request.get(root+"/notifications")).json()).items.find((n:{artifactId:string})=>n.artifactId===id);
    expect(item).toMatchObject({event:"mention",actor:guest,preview:"确认 @dev-user"});
    await page.goto("/");
    await open();
    await expect(links.first()).toContainText("预算说明 12，");
    await expect(inbox.locator(".is-new")).toHaveCount(0);
    await request.delete(grant);
    await page.evaluate(()=>window.dispatchEvent(new Event("focus")));
    await expect(inbox.getByText("暂无协作通知")).toBeVisible();
    await expect(links).toHaveCount(0);
    expect((await (await request.get(url)).json()).version).toBe(1);
  } finally { await request.delete(url); }
});

test("提及通知打开文档审阅和只读讨论，回复通知返回原讨论",async({page,request},info)=>{
  const guest=await fixtureMember(account()), owner=account();
  const {id}=await (await request.post(root,{headers:as(owner),data:{kind:"document",title:"新产品介绍"}})).json();
  const url=root+"/"+id;
  const transactionId=randomUUID();
  const threadId=randomUUID();
  const open=async(user:string,preview:string)=>{
    await signInAs(page, as(user));
    await page.goto("/");
    await button(page,"协作通知").click();
    const inbox=page.getByRole("dialog",{name:"协作通知"});
    const row=inbox.getByRole("link").filter({hasText:preview});
    await expect(row).toBeVisible();
    if(user===guest && preview==="重点段落") await inbox.screenshot({path:info.outputPath("mention.png")});
    await row.click();
    await expect(page).toHaveURL(new RegExp("reviewThread="+threadId));
  };
  try {
    expect((await request.post(url+"/transactions",{headers:{...as(owner),"x-transaction-id":transactionId,"If-Match":'"1"'},
      data:{protocolVersion:1,transactionId,intentId:randomUUID(),artifactId:id,actorId:owner,baseRevision:1,origin:"local",
        commands:[{commandId:randomUUID(),typeId:"document.replaceBlockText",payload:{type:"replaceBlockText",blockId:"block-1",content:{text:"请审阅",runs:[]}}}]}})).ok()).toBeTruthy();
    const grant=async(role:string)=>expect((await request.put(url+"/collaborators/"+guest,{headers:as(owner),data:{role}})).status()).toBe(204);
    await grant("viewer");
    expect((await request.post(url+"/reviews",{headers:as(owner),data:{threadId,messageId:randomUUID(),body:"重点段落 @"+guest,mentions:[guest],
      anchor:{version:2,revision:2,ranges:[{blockId:"block-1",start:0,end:3}]}}})).status()).toBe(201);
    await open(guest,"重点段落");
    await expect(page.getByRole("complementary",{name:"通知关联的讨论"})).toContainText("重点段落");
    await expect(page.locator('[contenteditable="true"]')).toHaveCount(0);
    await grant("editor");
    await open(guest,"重点段落");
    const panel=page.getByRole("complementary",{name:"文档审阅"});
    await expect(panel).toContainText("重点段落");
    await panel.getByLabel("回复 "+threadId).fill("已经核对");
    await button(panel,"回复").click();
    await expect(panel.getByText("已经核对",{exact:true})).toBeVisible();
    await open(owner,"已经核对");
    await expect(panel).toContainText("已经核对");
    expect((await (await request.get(url,{headers:as(owner)})).json()).version).toBe(2);
  } finally { await request.delete(url,{headers:as(owner)}); }
});

test("窄屏通知进入白板原讨论，回复提及使用单一收件条目",async({page,request},info)=>{
  const guest=await fixtureMember(account()), owner=account();
  const {id}=await (await request.post(root,{headers:as(owner),data:{kind:"whiteboard",title:"设计走查"}})).json();
  const url=root+"/"+id;
  const threadId=randomUUID();
  try {
    expect((await request.put(url+"/collaborators/"+guest,{headers:as(owner),data:{role:"editor"}})).status()).toBe(204);
    expect((await request.post(url+"/reviews",{headers:as(owner),data:{threadId,messageId:randomUUID(),body:"核对主图",mentions:[guest],
      anchor:{version:1,revision:1,x:123,y:23}}})).status()).toBe(201);
    await signInAs(page, as(guest));
    await page.setViewportSize({width:390,height:844});
    await page.goto("/");
    for (const width of [320,390]) {
      await page.setViewportSize({ width, height:844 });
      for (const layout of ["顶部横向导航","左侧纵向导航"]) {
        await expect(button(page,"协作通知")).toBeInViewport();
        await expect(button(page,"打开工具箱")).toBeInViewport({ratio:1});
        if (process.env.SHEET_TEST_KEY) {
          const product = page.getByRole("button", {name:/^切换应用，当前/});
          const tenant = page.getByRole("button", {name:/^切换工作区，当前/});
          const account = page.getByRole("button", {name:/^账号菜单，/});
          for (const control of [product, tenant, account]) await expect(control).toBeInViewport({ratio:1});
          await tenant.click();
          await expect(page.getByRole("listbox", {name:"切换工作区"})).toBeInViewport({ratio:1});
          await tenant.click();
          await account.click();
          await expect(page.getByRole("dialog", {name:"工作区设置"})).toBeInViewport({ratio:1});
          await account.click();
        }
        const tools = page.locator(".topbar-actions");
        expect(await tools.evaluate(el => el.scrollWidth <= el.clientWidth + 1)).toBeTruthy();
        await button(page,"切换为" + layout).click();
      }
    }
    await button(page,"协作通知").click();
    const inbox=page.getByRole("dialog",{name:"协作通知"});
    const link=inbox.getByRole("link").filter({hasText:"核对主图"});
    await expect(link).toBeVisible();
    expect(await inbox.evaluate(el=>el.scrollWidth<=el.clientWidth+1)).toBeTruthy();
    await page.screenshot({path:info.outputPath("small.png")});
    await link.click();
    await page.setViewportSize({width:1440,height:960});
    const discussion=page.getByRole("complementary",{name:"白板评论"});
    await expect(discussion).toContainText("核对主图");
    await discussion.getByLabel("回复内容").fill("请确认 @"+owner+" @"+owner);
    await button(discussion,"发送回复").click();
    await expect.poll(async()=> (await (await request.get(root+"/notifications",{headers:as(owner)})).json()).items)
      .toEqual([expect.objectContaining({event:"mention",threadId,actor:guest})]);
    expect((await (await request.get(url,{headers:as(owner)})).json()).version).toBe(1);
  } finally {await request.delete(url,{headers:as(owner)});}
});

for (const [kind,label,editor] of kinds) test(editor+"组织目录选择、部门动态授权及全体成员加入规则",async({page,request},info)=>{
  test.setTimeout(70000);
  const {id}=await (await request.post(root,{data:{kind,title:"团队共创 · "+label}})).json();
  const url=root+"/"+id;
  const access=async(user:string,role:string)=>{
    const res=await request.get(url+"/access",{headers:as(user)});
    if(role==="none") expect(res.status()).toBe(403);
    else expect((await res.json()).role).toBe(role);
  };
  try {
    await page.goto("/?doc="+id);
    const share=await openShare(page,label);
    const directory=share.getByRole("region",{name:"成员目录"});
    const select=async(name:string,choice:string)=>{
      await directory.getByRole("combobox",{name,exact:true}).click();
      await page.getByRole("option",{name:choice,exact:true}).click();
    };
    const save=button(directory,"保存范围权限");
    const search=directory.getByLabel("搜索成员");
    await button(directory,"选择成员").click();
    await expect(directory.getByText("林安",{exact:true})).toHaveCount(2);
    await expect(directory).not.toContainText("其他企业用户");
    await expect(save).toBeDisabled();
    await save.evaluate((el:HTMLButtonElement)=>el.click());
    await access("design-02","none");
    checkedGuard(editor,"分享与授权","保存范围权限");
    await search.fill("design-01");
    await expect(directory.getByText("林安",{exact:true})).toHaveCount(1);
    await button(directory,"选择成员 design-01").click();
    await expect(share.getByLabel("用户 ID")).toHaveValue("design-01");
    await access("design-01","none");
    await button(share,"保存权限").click();
    await expect(button(share,"调整权限 design-01")).toBeVisible();
    await access("design-01","viewer");
    mark(editor,"分享与授权","选择成员","搜索成员","选择成员条目");
    await button(directory,"选择成员").click();
    await select("成员范围","设计部");
    await expect(directory.getByText("林安",{exact:true})).toHaveCount(1);
    await search.fill("周晴");
    await expect(button(directory,"选择成员 design-01")).toHaveCount(0);
    await select("按范围授权","可编辑");
    await expect(save).toHaveText("设置设计部可编辑");
    await save.click();
    await expect(directory.getByRole("status")).toHaveText("设计部已设为可编辑");
    await access("design-02","editor");
    await access("design-01","editor");
    await access("pm-01","none");
    await select("成员范围","全体成员");
    await select("按范围授权","可查看");
    await save.click();
    await expect(directory.getByRole("status")).toHaveText("全体成员已设为可查看");
    await access("pm-01","viewer");
    await access("outside-01","none");
    await access("design-01","editor");
    await button(share,"关闭").click();
    await openShare(page,label);
    await expect(directory).toContainText("全体成员 · 可查看，设计部 · 可编辑");
    await button(directory,"选择成员").click();
    if(kind==="document"){
      await page.screenshot({path:info.outputPath("directory.png")});
      await page.setViewportSize({width:320,height:740});
      await save.scrollIntoViewIfNeeded();
      expect(await share.evaluate(el=>el.scrollWidth<=el.clientWidth+1)).toBe(true);
      await page.screenshot({path:info.outputPath("directory-mobile.png")});
      await page.setViewportSize({width:1440,height:960});
    }
    await select("成员范围","设计部");
    await select("按范围授权","不授权");
    await save.click();
    await expect(directory.getByRole("status")).toHaveText("设计部授权已移除");
    await access("design-02","viewer");
    await select("成员范围","全体成员");
    await select("按范围授权","不授权");
    await save.click();
    await expect(directory.getByRole("status")).toHaveText("全体成员授权已移除");
    await access("design-02","none");
    await access("design-01","viewer");
    await access("pm-01","none");
    expect((await (await request.get(url)).json()).version).toBe(1);
    mark(editor,"分享与授权","成员范围","按范围授权","保存范围权限");
  } finally { await request.delete(url); }
});

test("另一个窗口先保存后，冲突会重新读取组织范围并要求重新选择", async ({page,request})=>{
  const {id}=await (await request.post(root,{data:{kind:"document",title:"加入规则变更"}})).json();
  const url=root+"/"+id;
  try {
    await page.goto("/?doc="+id);
    const share=await openShare(page,"文档");
    await button(share,"选择成员").click();
    await share.getByRole("combobox",{name:"按范围授权"}).click();
    await page.getByRole("option",{name:"可编辑",exact:true}).click();
    expect((await request.put(url+"/organization",{data:{organizationId:"demo",departmentId:"",expectedRole:"none",role:"viewer"}})).status()).toBe(204);
    await button(share,"保存范围权限").click();
    await expect(share.getByRole("status")).toContainText("其他窗口已修改权限");
    await expect(share.getByRole("combobox",{name:"按范围授权"})).toHaveText("可查看");
    await expect(button(share,"保存范围权限")).toBeDisabled();
    expect((await (await request.get(url+"/access",{headers:as("pm-01")})).json()).role).toBe("viewer");
  } finally {await request.delete(url);}
});

test("无本地组织的所有者按成员 ID 查找，拒绝向其他租户授权", async ({page,request})=>{
  const headers=as(account());
  const guest=account();
  const make=async()=> (await (await request.post(root,{headers,data:{kind:"document",title:"常用成员"}})).json()).id;
  const first=await make(), second=await make();
  try {
    const grant = () => request.put(root+"/"+first+"/collaborators/"+guest, { headers, data: {role:"viewer"} });
    if (process.env.SHEET_TEST_KEY) expect((await grant()).status()).toBe(403);
    await fixtureMember(guest);
    expect((await grant()).status()).toBe(204);
    await signInAs(page, headers);
    await page.goto("/?doc="+second);
    const share=await openShare(page,"文档");
    await button(share,"选择成员").click();
    await expect(share.getByText("成员目录")).toBeVisible();
    await expect(share.getByRole("combobox",{name:"按范围授权"})).toHaveCount(0);
    const search = share.getByRole("searchbox", {name:"搜索成员"});
    if (process.env.SHEET_TEST_KEY) {
      await search.fill("other-tenant-only");
      await expect(share.getByText("未找到匹配成员")).toBeVisible();
      const denied = await request.put(root+"/"+second+"/collaborators/other-tenant-only", {headers,data:{role:"editor"}});
      expect(denied.status()).toBe(403);
    }
    await search.fill(guest);
    await button(share,"选择成员 "+guest).click();
    await button(share,"保存权限").click();
    await expect(button(share,"调整权限 "+guest)).toBeVisible();
    expect((await (await request.get(root+"/"+second+"/access",{headers:as(guest)})).json()).role).toBe("viewer");
  } finally {
    await request.delete(root+"/"+first,{headers});
    await request.delete(root+"/"+second,{headers});
  }
});

test("文档关闭成员搜索后恢复空段光标与正文选区，字体工具仍可用", async({page,request})=>{
  const {id}=await (await request.post(root,{data:{kind:"document",title:"选区保留"}})).json();
  try {
    await page.goto("/?doc="+id);
    const text=page.locator(".block-row__content").first();
    const font=page.locator(".doc-ribbon__card").getByRole("combobox",{name:"字体",exact:true});
    const search=async()=>{
      const share=await openShare(page,"文档");
      await button(share,"选择成员").click();
      await share.getByLabel("搜索成员").fill("林安");
      return share;
    };
    await text.click();
    await expect(font).toBeEnabled();
    await button(await search(),"关闭").click();
    await expect(font).toBeEnabled();
    await page.keyboard.insertText("示例内容");
    await expect(text).toHaveText("示例内容");
    await expect.poll(async()=> (await (await request.get(root+"/"+id)).json()).version).toBe(2);
    await page.keyboard.press("End");
    await page.keyboard.press("Shift+ArrowLeft");
    await page.keyboard.press("Shift+ArrowLeft");
    await expect.poll(()=>page.evaluate(()=>getSelection()?.toString())).toBe("内容");
    const share=await search();
    await share.getByLabel("搜索成员").press("Escape");
    await expect(share).toBeHidden();
    await expect.poll(()=>page.evaluate(()=>getSelection()?.toString())).toBe("内容");
    await expect(font).toBeEnabled();
    expect((await (await request.get(root+"/"+id)).json()).version).toBe(2);
  } finally {await request.delete(root+"/"+id);}
});

for (const [kind,label,editor] of kinds) test(editor+"转交所有权的确认、原链接、角色切换与通知",async({page,browser,request},info)=>{
  test.setTimeout(80000);
  const recipient="design-01";
  const headers=as(recipient);
  const title="设计评审 · "+editor+" "+account();
  const {id}=await (await request.post(root,{data:{kind,title}})).json();
  const url=root+"/"+id;
  const peer=await browser.newPage(actorSession(headers));
  const check=async(user:string,role:string)=>{
    const response=await request.get(url+"/access",{headers:as(user)});
    expect((await response.json()).role).toBe(role);
  };
  try {
    const before=await (await request.get(url+"/snapshot")).json();
    expect((await request.put(url+"/collaborators/"+recipient,{data:{role:"viewer"}})).status()).toBe(204);
    await page.goto("/?doc="+id);
    const share=await openShare(page,label);
    const link=await share.getByLabel(label+"链接",{exact:true}).inputValue();
    const trigger=button(share,"转交所有权给 "+recipient);
    const dialog=page.getByRole("dialog",{name:"转交所有权"});
    const ack=dialog.getByRole("checkbox",{name:"我已核对接收人和权限变化"});
    const confirm=button(dialog,"确认转交");
    await trigger.click();
    await expect(ack).toBeVisible();
    await expect(dialog).toContainText(title);
    await expect(dialog).toContainText(recipient);
    await expect(confirm).toBeDisabled();
    await confirm.evaluate((el:HTMLButtonElement)=>el.click());
    await check("dev-user","owner");
    checkedGuard(editor,"转交所有权","确认转交");
    await button(dialog,"取消转交").click();
    await expect(dialog).toBeHidden();
    await check(recipient,"viewer");
    mark(editor,"分享与授权","转交所有权");
    mark(editor,"转交所有权","取消转交");
    await trigger.click();
    await ack.check();
    await expect(confirm).toBeEnabled();
    await ack.uncheck();
    await expect(confirm).toBeDisabled();
    await ack.check();
    if(kind==="document") await page.screenshot({path:info.outputPath("transfer.png")});
    const [response]=await Promise.all([
      page.waitForResponse(res=>res.url().endsWith("/ownership")&&res.request().method()==="PUT"),
      confirm.click(),
    ]);
    expect(response.status()).toBe(204);
    await expect(page).toHaveURL(link);
    await check("dev-user","editor");
    await check(recipient,"owner");
    const oldPanel=await openShare(page,label);
    await expect(oldPanel.getByLabel("用户 ID")).toHaveCount(0);
    await expect(oldPanel.getByText("dev-user · 可编辑",{exact:true})).toBeVisible();
    expect((await request.delete(url)).status()).toBe(403);
    expect((await request.patch(url,{data:{starred:true}})).status()).toBe(403);
    expect(await (await request.get(url+"/snapshot",{headers})).json()).toEqual(before);
    const history=await (await request.get(url+"/revisions",{headers})).json();
    expect(history[0]).toMatchObject({authorId:"dev-user",version:1,canCopy:true,canRestore:true});
    await peer.goto("/");
    await button(peer,"协作通知").click();
    const item=peer.getByRole("dialog",{name:"协作通知"}).getByRole("link").filter({hasText:title});
    await expect(item).toContainText("dev-user 将文件所有权转交给了你");
    if(kind==="document") await peer.screenshot({path:info.outputPath("transfer-inbox.png")});
    await item.click();
    await expect(peer).toHaveURL(new RegExp("[?]doc="+id+"$"));
    const newPanel=await openShare(peer,label);
    await expect(button(newPanel,"调整权限 dev-user")).toBeVisible();
    await expect(button(newPanel,"转交所有权给 dev-user")).toBeVisible();
    await button(newPanel,"移除 dev-user").click();
    await expect(button(newPanel,"调整权限 dev-user")).toBeHidden();
    await page.evaluate(()=>window.dispatchEvent(new Event("focus")));
    await expect(page.locator(".viewer-error")).toBeVisible();
    expect((await request.get(url+"/snapshot")).status()).toBe(403);
    mark(editor,"转交所有权","我已核对接收人和权限变化","确认转交");
  } finally {
    await peer.close();
    const cleanup=await request.delete(url,{headers});
    if(!cleanup.ok()) await request.delete(url);
  }
});

test("转交预览列出移出的空间，成员加入后旧确认失效，窄屏可重新确认",async({page,request},info)=>{
  const user=account(), guest=await fixtureMember(account());
  const headers=as(user), spaceUrl=root+"/spaces";
  const team=await (await request.post(spaceUrl,{headers,data:{name:"项目资料"}})).json();
  const space=spaceUrl+"/"+team.id;
  const {id}=await (await request.post(root,{headers,data:{kind:"document",title:"空间转交示例",spaceId:team.id}})).json();
  const url=root+"/"+id;
  const list=async()=> (await request.get(spaceUrl,{headers})).json();
  const change=async(action:object)=> {
    const version=(await list()).spaces[0].version;
    expect((await request.patch(space,{headers,data:{version,action}})).status()).toBe(204);
  };
  try {
    expect((await request.put(url+"/collaborators/"+guest,{headers,data:{role:"editor"}})).status()).toBe(204);
    await signInAs(page, headers);
    await page.goto("/?doc="+id);
    const share=await openShare(page,"文档");
    const dialog=page.getByRole("dialog",{name:"转交所有权"});
    const show=()=>button(share,"转交所有权给 "+guest).click();
    const confirm=async()=>{
      await dialog.getByRole("checkbox").check();
      await button(dialog,"确认转交").click();
    };
    await show();
    await expect(dialog).toContainText("将移出共享空间「项目资料」");
    await page.setViewportSize({width:320,height:720});
    expect(await dialog.evaluate(el=>el.scrollWidth<=el.clientWidth+1)).toBe(true);
    await page.screenshot({path:info.outputPath("transfer-mobile.png")});
    await change({op:"setMember",userId:guest,role:"viewer"});
    await confirm();
    await expect(dialog.getByRole("alert")).toContainText("重新核对");
    expect((await list()).files[0].ownerId).toBe(user);
    await button(dialog,"取消转交").click();
    await show();
    await expect(dialog).toContainText("保留在共享空间「项目资料」");
    await confirm();
    await expect(page).toHaveURL(/shared=1/);
    expect((await list()).files[0].ownerId).toBe(guest);
  } finally {
    await request.delete(url,{headers:as(guest)});
    await request.delete(url,{headers});
    await change({op:"dissolve"});
  }
});

test("转交已成功但响应丢失时重试同一请求，不重复发送通知",async({page,request})=>{
  const owner=account(), guest=await fixtureMember(account()), headers=as(owner);
  const {id}=await (await request.post(root,{headers,data:{kind:"document",title:"接收一次"}})).json();
  const url=root+"/"+id;
  try {
    await request.put(url+"/collaborators/"+guest,{headers,data:{role:"viewer"}});
    await signInAs(page, headers);
    const keys:string[]=[];
    await page.route("**/api/artifacts/"+id+"/ownership",async route=>{
      if(route.request().method()!=="PUT") return route.continue();
      keys.push(route.request().headers()["x-transaction-id"]);
      if(keys.length>1) return route.continue();
      const saved=await route.fetch();
      expect(saved.status()).toBe(204);
      await route.abort("failed");
    });
    await page.goto("/?doc="+id);
    const share=await openShare(page,"文档");
    await button(share,"转交所有权给 "+guest).click();
    const dialog=page.getByRole("dialog",{name:"转交所有权"});
    await dialog.getByRole("checkbox").check();
    await button(dialog,"确认转交").click();
    await expect(dialog.getByRole("alert")).toContainText("尚未确认");
    await button(dialog,"确认转交").click();
    await expect(page).toHaveURL(/shared=1/);
    expect(keys).toHaveLength(2);
    expect(keys[0]).toBeTruthy();
    expect(keys[1]).toBe(keys[0]);
    const inbox=await (await request.get(root+"/notifications",{headers:as(guest)})).json();
    expect(inbox.items).toEqual([expect.objectContaining({event:"ownership",actor:owner,artifactId:id})]);
  } finally {
    await request.delete(url,{headers:as(guest)});
    await request.delete(url,{headers});
  }
});

test("跨组织转交必须由目录审批人批准，所有者复核后旧窗口降权", async ({page,request,browser})=>{
  const {id}=await (await request.post(root,{data:{kind:"document",title:"跨组织交接"}})).json();
  const url=root+"/"+id;
  const reviewer=await browser.newPage(actorSession(as("pm-01")));
  const target="outside-01";
  try {
    for (const [user,role] of [["pm-01","editor"],[target,"viewer"]])
      expect((await request.put(url+"/collaborators/"+user,{data:{role}})).status()).toBe(204);
    await page.goto("/?doc="+id);
    const share=await openShare(page,"文档");
    const dialog=page.getByRole("dialog",{name:"转交所有权"});
    const begin=async()=>{
      await button(share,"转交所有权给 "+target).click();
      await dialog.getByRole("checkbox",{name:"我已核对接收人和权限变化"}).check();
    };
    await begin();
    await button(dialog,"申请跨组织转交").click();
    await expect(button(dialog,"等待审批")).toBeDisabled();
    await button(dialog,"取消转交").click();
    await reviewer.goto("/?doc="+id+"&shared=1");
    const panel=await openShare(reviewer,"文档");
    await expect(panel.getByRole("region",{name:"跨组织转交审批"})).toContainText(target);
    await button(panel,"批准跨组织转交").click();
    await expect(panel.getByText(/已批准/)).toBeVisible();
    expect((await (await request.get(url+"/access")).json()).role).toBe("owner");
    await begin();
    await expect(dialog).toContainText("审批已通过");
    await button(dialog,"确认转交").click();
    await expect(page).toHaveURL(/shared=1/);
    await expect.poll(async()=> (await (await request.get(url+"/access")).json()).role).toBe("editor");
    expect((await request.get(url+"/security")).status()).toBe(403);
    expect((await (await request.get(url+"/access",{headers:as(target)})).json()).role).toBe("owner");
  } finally {
    await reviewer.close();
    for (const who of ["dev-user",target]) if ((await request.delete(url,{headers:as(who)})).ok()) break;
  }
});
