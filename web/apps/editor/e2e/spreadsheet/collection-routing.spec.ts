import { expect, test } from "@playwright/test";

test("收集表指定跳页、返回改答、必填校验与清空跳过的结果", async ({page,request}) => {
  const root = "/api/artifacts";
  const {id} = await (await request.post(root,{data:{kind:"spreadsheet",title:"分支报名"}})).json();
  try {
    await page.goto("/?doc="+id);
    await page.getByRole("tab",{name:"协作"}).click();
    await page.getByRole("toolbar",{name:"协作"}).getByRole("button",{name:"收集表",exact:true}).click();
    const dialog = page.getByRole("dialog",{name:"收集表",exact:true});
    const action = (name:string) => dialog.getByRole("button",{name,exact:true}).click();
    await action("活动报名");
    for (const title of ["集合点","确认人"]) {
      await action("＋ 添加题目");
      await dialog.getByLabel("题目标题").fill(title);
      await dialog.getByLabel("从本题开始新页").check();
    }
    await action("2. 是否参加");
    await dialog.getByText("按答案跳转",{exact:true}).click();
    await dialog.getByLabel("选择“不参加”后跳转").selectOption({label:"第 3 页 · 确认人"});
    await action("发布收集表");
    await page.goto(await dialog.getByLabel("填写链接").inputValue());
    const click = (name:string) => page.getByRole("button",{name,exact:true}).click();
    const text = (name:string) => page.getByRole("textbox",{name,exact:true});
    await text("姓名").fill("王一");
    await page.getByLabel("参加",{exact:true}).check();
    await click("下一页");
    await expect(page.getByRole("alert")).toContainText("请填写第 3 题");
    await page.getByLabel("上午场").check();
    await click("下一页");
    await text("集合点").fill("东门");
    await click("上一页");
    await page.getByLabel("不参加",{exact:true}).check();
    await click("下一页");
    await expect(text("集合点")).toHaveCount(0);
    await expect(text("确认人")).toBeVisible();
    await click("上一页");
    await page.getByLabel("参加",{exact:true}).check();
    await expect(page.getByLabel("上午场")).not.toBeChecked();
    await page.getByLabel("上午场").check();
    await click("下一页");
    await expect(text("集合点")).toHaveValue("");
    await click("上一页");
    await page.getByLabel("不参加",{exact:true}).check();
    await click("下一页");
    await click("提交答卷");
    await expect(page.getByRole("alert")).toContainText("请填写第 5 题");
    await text("确认人").fill("小杨");
    const send = page.waitForRequest(req=>req.method()==="POST" && req.postData()?.includes('"answers"')===true);
    await click("提交答卷");
    expect((await send).postDataJSON().answers).toEqual([["王一"],["不参加"],[],[],["小杨"]]);
    await expect(page.getByText("已提交",{exact:true})).toBeVisible();
  } finally {await request.delete(root+"/"+id);}
});
