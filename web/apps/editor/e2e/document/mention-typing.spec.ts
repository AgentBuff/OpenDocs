import { actorHeaders } from "../support/officeIdentity.js";
import { test, expect } from "@playwright/test";

test("键入 @ 区分邮箱和提及，撤权后不写入，选人后须明确发送才提醒", async ({ page, request }) => {
  const root = "/api/artifacts";
  const { id } = await (await request.post(root, { data: { kind: "document", title: "直接输入提及" } })).json();
  const url = root + "/" + id;
  const peer = "design-01";
  const grant = url + "/collaborators/" + peer;
  const inbox = async () => (await (await request.get(root + "/notifications", {
    headers: actorHeaders(peer),
  })).json()).items.filter((item: { artifactId: string; event: string }) => item.artifactId === id && item.event === "mention");
  try {
    expect((await request.put(grant, { data: { role: "editor" } })).ok()).toBeTruthy();
    await page.goto("/?doc=" + id);
    const body = page.locator(".block-row__content").first();
    const picker = page.getByRole("listbox", { name: "正文提及" });
    await body.click();
    await page.keyboard.insertText("user@design");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await expect(picker).toHaveCount(0);
    await page.keyboard.insertText(" 🙂 @");
    const person = picker.getByRole("option", { name: /林安.*design-01/ });
    await expect(person).toBeVisible();
    await page.keyboard.press("Escape");
    await expect(picker).toHaveCount(0);
    await expect(body).toHaveText("user@design 🙂 @");
    await page.keyboard.press("Backspace");
    await page.keyboard.insertText("@林");
    await expect(person).toBeVisible();
    expect((await request.delete(grant)).ok()).toBeTruthy();
    await person.click();
    await expect(page.getByText("该成员已无权访问文件")).toBeVisible();
    await expect(body).toHaveText("user@design 🙂 @林");
    expect((await request.put(grant, { data: { role: "editor" } })).ok()).toBeTruthy();
    await page.keyboard.press("Escape");
    await page.keyboard.press("Backspace");
    await page.keyboard.press("Backspace");
    await page.keyboard.insertText("@");
    await expect(person).toBeVisible();
    await body.evaluate(el => el.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true, data: "" })));
    await expect(picker).toHaveCount(0);
    await page.keyboard.insertText("林安");
    await body.evaluate(el => el.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true, data: "林安" })));
    await expect(body).toHaveText("user@design 🙂 @林安");
    await expect(person).toBeVisible();
    await page.keyboard.press("Enter");
    const panel = page.getByRole("complementary", { name: "文档审阅" });
    await expect(panel.getByLabel("评论内容")).toHaveValue("@design-01 ");
    await expect(body).toHaveText("user@design 🙂 @design-01");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    expect(await inbox()).toHaveLength(0);
    await panel.getByLabel("评论内容").fill("@design-01 请核对");
    await panel.getByRole("button", { name: "添加评论", exact: true }).click();
    await expect.poll(inbox).toHaveLength(1);
    const { threads } = await (await request.get(url + "/reviews")).json();
    expect(threads[0].quotedText).toBe("@design-01");
    await page.reload();
    await expect(body).toHaveText("user@design 🙂 @design-01");
  } finally {
    await request.delete(url);
  }
});
