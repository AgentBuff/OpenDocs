import { actorHeaders, actorSession } from "../support/officeIdentity.js";
import {test,expect} from "@playwright/test";
import {checkedControl} from "../support/toolbarChecks.js";

test("正文提及保留原文，撤权时拒绝插入，站内提醒跳转到提及文字",async ({page,request,browser,baseURL})=>{
  const root="/api/artifacts";
  const {id}=await (await request.post(root,{data:{kind:"document",title:"正文提及"}})).json();
  const url=root+"/"+id;
  const peer="design-01";
  const grant=url+"/collaborators/"+peer;
  const headers=actorHeaders(peer);
  const inbox=async()=> (await (await request.get(root+"/notifications",{headers})).json()).items
    .filter((item:{event:string;artifactId:string})=>item.event==="mention" && item.artifactId===id);
  try {
    expect((await request.put(grant,{data:{role:"editor"}})).status()).toBe(204);
    await page.goto("/?doc="+id);
    const body=page.locator(".block-row__content").first();
    const saved=page.waitForResponse(r=>r.url().endsWith("/transactions") && r.request().method()==="POST");
    await body.fill("预算复核");
    expect((await saved).ok()).toBe(true);
    await body.press("Home");
    await body.press("Shift+ArrowRight");
    await body.press("Shift+ArrowRight");
    await page.getByRole("toolbar",{name:"划词快捷工具栏"}).getByRole("button",{name:"添加批注",exact:true}).click();
    const panel=page.getByRole("complementary",{name:"文档审阅"});
    await expect(panel).toContainText("已选择1段“预算”");
    await panel.getByLabel("评论内容").fill("请 @林安");
    await panel.getByRole("option",{name:/design-01/}).click();
    const action=panel.getByRole("button",{name:"插入正文提及并评论"});
    expect((await request.delete(grant)).ok()).toBeTruthy();
    await action.click();
    await expect(panel).toContainText("有成员无法访问当前文件");
    await expect(body).toHaveText("预算复核");
    expect(await inbox()).toHaveLength(0);
    expect((await request.put(grant,{data:{role:"editor"}})).status()).toBe(204);
    await action.click();
    await expect(body).toHaveText("预算 @design-01 复核");
    await expect.poll(inbox).toHaveLength(1);
    const {threads}=await (await request.get(url+"/reviews")).json();
    expect(threads).toHaveLength(1);
    expect(threads[0].quotedText).toBe("@design-01");
    expect(threads[0].messages[0].mentions).toEqual([peer]);
    expect((await inbox())[0].threadId).toBe(threads[0].threadId);
    await page.reload();
    await expect(body).toHaveText("预算 @design-01 复核");
    const recipient = await browser.newPage({baseURL,...actorSession(headers)});
    try {
      await recipient.goto("/");
      await recipient.getByRole("button",{name:"协作通知",exact:true}).click();
      const item=recipient.getByRole("dialog",{name:"协作通知"}).getByRole("link").filter({hasText:"请 @design-01"});
      await item.click();
      await expect(recipient).toHaveURL(new RegExp("reviewThread="+threads[0].threadId));
      await expect(recipient.getByRole("complementary",{name:"文档审阅"})).toContainText("请 @design-01");
      await request.delete(grant);
      await recipient.reload();
      await expect(recipient.locator(".viewer-error")).toBeVisible();
      await expect(recipient.locator("body")).not.toContainText("预算 @design-01 复核");
    } finally {await recipient.close();}
    expect(await inbox()).toHaveLength(0);
    checkedControl("文档","审阅 · 批注与建议","插入正文提及并评论");
  }finally{await request.delete(url);}
});
