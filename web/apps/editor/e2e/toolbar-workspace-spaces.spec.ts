import { actorHeaders, actorSession, fixtureMember, signInAs } from "./support/officeIdentity.js";
import { randomUUID } from "node:crypto";
import { readFile } from "node:fs/promises";
import { expect, test, type Page } from "@playwright/test";
import { checkedControl } from "./support/toolbarChecks.js";

const root = "http://127.0.0.1:8788/api/artifacts";
const headers = (id: string) => (actorHeaders(id));
const user = () => "team-" + randomUUID().slice(0, 12);
const mark = (area: string, ...labels: string[]) => labels.forEach(label => checkedControl("工作台",area,label));
const ui = (page: Page) => {
  const panel = page.getByRole("region", { name: "共享空间" });
  const dialog = panel.getByRole("dialog");
  const button = (name: string) => panel.getByRole("button", { name, exact: true });
  const click = (name: string) => button(name).click();
  const link = (name: string) => panel.getByRole("link", { name, exact: true });
  const submit = async (name = "确定") => {
    await dialog.getByRole("button", { name, exact: true }).click();
    await expect(dialog).toBeHidden();
  };
  const start = async (name: string) => {
    await page.goto("/");
    await page.getByRole("tab", { name: "共享空间", exact: true }).click();
    await click("新建共享空间");
    await dialog.getByLabel("空间名称").fill(name);
    await submit();
    await expect(button(name)).toBeVisible();
    mark("视图范围","共享空间");
    mark("空间导航","新建共享空间");
    mark("新建共享空间","空间名称","确定");
  };
  const member = async (id: string, role: string) => {
    await click("空间成员");
    await dialog.getByLabel("成员账号").fill(id);
    await dialog.getByLabel("成员权限").selectOption(role);
    await submit("保存成员");
    await click("空间成员");
    await expect(dialog.locator(".space-member").filter({ hasText: id })).toContainText(role === "viewer" ? "只读" : "可编辑");
    await submit("取消");
    mark("空间管理","空间成员");
    mark("空间成员","成员账号","成员权限","保存成员","取消");
  };
  return { panel, dialog, button, click, link, submit, start, member };
};

test("目录读写继承、右键、个人文件引用、空间内移动和原件导入", async ({page, request}, info) => {
  const auth = headers(user());
  await signInAs(page, auth);
  const personal = await (await request.post(root, { headers: auth, data: { title: "调研记录", kind: "document" } })).json();
  const { panel, dialog, button, click, link, submit, start } = ui(page);
  await start("设计小组");
  await click("全部空间");
  await click("新建共享空间");
  await submit("取消");
  await expect(button("打开空间 设计小组")).toBeVisible();
  mark("新建共享空间","取消");
  await click("打开空间 设计小组");
  for (const action of ["重命名空间","新建空间文件夹","新建空间文件","添加已有文件","导入空间文件"]) {
    await click(action);
    await submit("取消");
    await expect(button("设计小组")).toBeVisible();
    mark(action,"取消");
  }
  await click("重命名空间");
  await dialog.getByLabel("空间名称").fill("设计协作");
  await submit();
  await expect(button("设计协作")).toBeVisible();
  mark("空间管理","重命名空间");
  mark("重命名空间","空间名称","确定");
  await click("新建空间文件夹");
  await dialog.getByLabel("目录名称").fill("素材");
  await submit();
  await button("打开目录 素材").click({ button: "right" });
  await dialog.getByLabel("目录名称").fill("公开资料");
  await submit();
  await expect(button("打开目录 公开资料")).toBeVisible();
  mark("空间操作","新建空间文件夹");
  mark("新建空间文件夹","目录名称","确定");
  mark("管理空间文件夹","目录名称","确定");
  await click("管理目录");
  await submit("取消");
  await expect(button("打开目录 公开资料")).toBeVisible();
  mark("管理空间文件夹","取消");
  await click("管理目录");
  await dialog.getByRole("button", { name: "成员只读" }).click();
  await expect(dialog).toBeHidden();
  await expect(panel.getByText("成员只读",{exact:true})).toBeVisible();
  mark("空间条目","管理目录");
  mark("管理空间文件夹","成员只读");
  await click("添加已有文件");
  await dialog.getByLabel("个人文件").selectOption(personal.id);
  await submit();
  await expect(link("调研记录")).toBeVisible();
  mark("空间操作","添加已有文件");
  mark("添加已有文件","个人文件","确定");
  await click("移动文件");
  await submit("取消");
  await expect(link("调研记录")).toBeVisible();
  mark("移动空间文件","取消");
  await click("移动文件");
  await dialog.getByLabel("目标目录").selectOption({ index: 1 });
  await submit();
  await expect(link("调研记录")).toHaveCount(0);
  await click("打开目录 公开资料");
  await page.reload();
  await expect(link("调研记录")).toBeVisible();
  mark("空间条目","移动文件");
  mark("移动空间文件","目标目录","确定");
  await click("移出空间");
  await submit("移出空间");
  await expect(link("调研记录")).toHaveCount(0);
  expect((await request.get(root+"/"+personal.id,{headers:auth})).ok()).toBeTruthy();
  mark("空间条目","移出空间");
  await click("设计协作");
  await click("管理目录");
  await click("删除空目录");
  await submit("删除空目录");
  await expect(button("打开目录 公开资料")).toHaveCount(0);
  mark("管理空间文件夹","删除空目录");
  const original = await readFile(new URL("../../../../fixtures/minimal.docx",import.meta.url));
  await click("导入空间文件");
  await dialog.getByLabel("本地文件").setInputFiles({ name: "交接清单.docx", buffer: original, mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });
  await submit();
  const imported = (await (await request.get(root+"/spaces",{headers:auth})).json()).files[0];
  await expect(link(imported.title)).toBeVisible();
  expect((await (await request.get(root+"/"+imported.id+"/source",{headers:auth})).body()).equals(original)).toBeTruthy();
  mark("空间操作","导入空间文件");
  mark("导入空间文件","确定");
  await click("全部空间");
  await click("打开空间 设计协作");
  await expect(link(imported.title)).toBeVisible();
  mark("空间导航","全部空间");
  await page.setViewportSize({width:390,height:820});
  await expect(button("新建空间文件")).toBeInViewport();
  expect(await panel.evaluate(el => el.scrollWidth <= el.clientWidth+1)).toBeTruthy();
  await page.screenshot({path:info.outputPath("mobile.png")});
  await click("解散空间");
  await submit("解散空间");
  await expect(button("打开空间 设计协作")).toHaveCount(0);
  mark("空间管理","解散空间");
  for (const file of [personal, imported]) await request.delete(root+"/"+file.id,{ headers:auth });
});

test("成员管理、五种类型创建、共享只读访问和水印、撤权、转让与退出", async ({ page, request, browser }, info) => {
  test.setTimeout(120000);
  const owner = user(), guest = await fixtureMember(user());
  await signInAs(page, headers(owner));
  const other = await browser.newPage(actorSession(headers(guest)));
  const { panel, dialog, button, click, link, submit, start, member } = ui(page);
  const reader = ui(other);
  try {
    await start("产品协作");
    await member(guest, "editor");
    await member(guest, "viewer");
    await click("预览水印");
    await submit("开启水印");
    await expect(button("预览水印")).toHaveAttribute("aria-pressed","true");
    const titles = { document:"迭代记录", spreadsheet:"任务清单", mindmap:"需求梳理", presentation:"产品发布", whiteboard:"灵感墙" };
    for (const [kind, title] of Object.entries(titles)) {
      await click("新建空间文件");
      await dialog.getByLabel("文件类型").selectOption(kind);
      await dialog.getByLabel("文件名称").fill(title);
      await submit();
      await expect(link(title)).toBeVisible();
    }
    mark("空间操作","新建空间文件");
    mark("新建空间文件","文件类型","文件名称","确定");
    await page.setViewportSize({width:1440,height:960});
    await page.mouse.move(0,0);
    await page.screenshot({path:info.outputPath("space.png")});
    await click("空间成员");
    await dialog.screenshot({path:info.outputPath("members.png")});
    await submit("取消");
    const url = page.url();
    await other.goto(url);
    await expect(reader.button("退出空间")).toBeVisible();
    await expect(reader.button("新建空间文件")).toHaveCount(0);
    await reader.link(titles.document).click();
    await expect(other.getByRole("article",{name:"文档正文"})).toBeVisible();
    await expect(other.locator(".space-watermark span").first()).toHaveText(guest);
    mark("空间管理","预览水印");
    await other.getByRole("button",{name:"返回文件列表"}).click();
    for (const [title, label, back] of [[titles.spreadsheet,"只读表格","‹ 所有文件"],[titles.whiteboard,"只读白板","返回文件列表"]] as const) {
      await reader.link(title).click();
      await expect(other.getByRole("main",{name:label})).toBeVisible();
      await other.getByRole("button",{name:back}).click();
    }
    await reader.link(titles.mindmap).click();
    await expect.poll(() => other.locator(".space-map img").evaluate((img: HTMLImageElement) => img.naturalWidth)).toBeGreaterThan(0);
    await other.getByRole("button",{name:"返回文件列表"}).click();
    await reader.link(titles.presentation).click();
    await expect(other.getByRole("main",{name:"产品发布播放视图"})).toBeVisible();
    await other.getByRole("button",{name:"退出播放 Esc"}).click();
    const files = (await (await request.get(root+"/spaces",{headers:headers(owner)})).json()).files;
    const deck = files.find((f: { kind: string }) => f.kind === "presentation");
    const transactionId = randomUUID();
    const slide = await request.post(root+"/"+deck.id+"/transactions", {
      headers: {...headers(owner),"If-Match": '"1"', "x-transaction-id":transactionId},
      data: { protocolVersion:1, intentId:randomUUID(), transactionId, artifactId:deck.id, actorId:owner, baseRevision:1, origin:"local",
        commands:[{commandId:randomUUID(),typeId:"presentation.createSlide",
          payload:{type:"createSlide",index:0,slide:{id:"first",orderKey:"a",name:"前言"}}}] },
    });
    expect(slide.ok(),await slide.text()).toBeTruthy();
    await reader.link(titles.presentation).click();
    await expect(other.getByLabel("当前幻灯片，点击播放下一步")).toBeVisible();
    await other.getByRole("button",{name:"退出播放 Esc"}).click();
    await expect(reader.link(titles.document)).toBeVisible();
    await click("空间成员");
    await click("移除成员");
    await submit("移除成员");
    await reader.click("刷新空间");
    await expect(reader.panel.getByText(/空间或目录已不可用/)).toBeVisible();
    await expect(reader.link(titles.document)).toHaveCount(0);
    mark("空间导航","刷新空间");
    mark("空间成员","移除成员");
    await member(guest,"editor");
    await click("空间成员");
    await click("转让空间");
    await submit("转让空间");
    await expect(button("退出空间")).toBeVisible();
    await reader.click("刷新空间");
    await expect(reader.button("空间成员")).toBeVisible();
    mark("空间成员","转让空间");
    await click("退出空间");
    await submit("退出空间");
    await expect(panel.getByText(/还没有共享空间/)).toBeVisible();
    await reader.click("刷新空间");
    await expect(reader.panel.getByText("此目录暂无文件")).toBeVisible();
    mark("空间成员视图","退出空间");
    await reader.click("解散空间");
    await reader.submit("解散空间");
  } finally {
    await other.close();
    const list = await (await request.get(root,{headers:headers(owner)})).json();
    for (const file of list.artifacts) await request.delete(root+"/"+file.id,{headers:headers(owner)});
  }
});

test("协作者提交正文后父目录设为只读，已打开的编辑页降权，移除后无法继续读取", async ({page, request}) => {
  const owner = headers(user()), guest = await fixtureMember(user());
  const team = await (await request.post(root+"/spaces", {headers:owner, data:{name:"评审"}})).json();
  const space = root+"/spaces/"+team.id;
  const list = async () => (await request.get(root+"/spaces",{headers:owner})).json();
  const change = async (action: unknown) => {
    const version = (await list()).spaces[0].version;
    expect((await request.patch(space,{headers:owner,data:{version,action}})).status()).toBe(204);
  };
  let doc: string | undefined;
  try {
    await change({op:"createFolder",name:"上级"});
    const parent = (await list()).folders[0].id;
    await change({op:"createFolder",name:"子目录",parentId:parent});
    const child = (await list()).folders.find((f:{parentId:string|null})=>f.parentId===parent).id;
    await change({op:"setMember",role:"editor",userId:guest});
    const file = await (await request.post(root,{headers:owner,data:{kind:"document",title:"审阅稿",spaceId:team.id,spaceFolderId:child}})).json();
    doc = file.id;
    const url = root+"/"+doc;
    await signInAs(page, headers(guest));
    await page.goto("/?space="+team.id+"&spaceFolder="+child);
    const {link,button} = ui(page);
    await expect(button("新建空间文件")).toBeVisible();
    await link("审阅稿").click();
    const editable = page.locator('[contenteditable="true"]').first();
    await editable.click();
    await page.keyboard.insertText("最终审阅");
    await expect.poll(async () => (await (await request.get(url+"/snapshot",{headers:owner})).text())).toContain("最终审阅");
    await change({op:"setReadOnly",folderId:parent,readOnly:true});
    await page.evaluate(() => window.dispatchEvent(new Event("focus")));
    await expect(page.getByRole("article",{name:"文档正文"})).toContainText("最终审阅");
    await expect(editable).toHaveCount(0);
    await page.getByRole("button",{name:"返回文件列表"}).click();
    await expect(link("审阅稿")).toBeVisible();
    await expect(button("新建空间文件")).toHaveCount(0);
    await link("审阅稿").click();
    await expect(page.getByRole("article",{name:"文档正文"})).toBeVisible();
    await change({op:"removeMember",userId:guest});
    await page.evaluate(() => window.dispatchEvent(new Event("focus")));
    await expect(page.locator(".viewer-error")).toBeVisible();
    await expect(page.getByText("最终审阅")).toHaveCount(0);
    expect((await request.get(url+"/snapshot",{headers:headers(guest)})).status()).toBe(403);
  } finally {
    await change({op:"dissolve"});
    if (doc) await request.delete(root+"/"+doc,{headers:owner});
  }
});
