import { actorHeaders, actorSession, fixtureMember } from "../support/officeIdentity.js";
import { expect, test, type Page } from "@playwright/test";
import { setup, api } from "../support/formattedDocument.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";

const tab = (page: Page, name: string) =>
  page.getByRole("tab", { name, exact: true }).click();
const button = (page: Page, name: string) =>
  page.getByRole("button", { name, exact: true });
const preview = (page: Page, name: string) =>
  page.getByRole("group", { name: name + "预览" });
const inspect = async (page: Page, name: string) => {
  const img = preview(page, name).getByRole("img");
  await expect(img).toBeVisible();
  await expect
    .poll(() => img.evaluate((el: HTMLImageElement) => el.naturalWidth))
    .toBeGreaterThan(0);
  return img.evaluate(async (el: HTMLImageElement) =>
    (await fetch(el.src)).text(),
  );
};
for (const [kind, name] of [
  ["mindmap", "思维导图"],
  ["whiteboard", "流程图"],
] as const) {
  const area = "插入" + name;
  const check = (label: string) => checkedControl("文档", area, label);
  const open = async (page: Page, quick: boolean) => {
    if (quick) {
      await tab(page, "开始");
      await button(page, "插入菜单").click();
      await page.getByRole("menuitem", { name, exact: true }).click();
    } else {
      await tab(page, "插入");
      await button(page, name).click();
    }
    const dialog = page.getByRole("dialog", { name: area });
    await expect(dialog).toBeVisible();
    return dialog;
  };
  test(
    name + "创建、源图编辑、回到正文、共享权限、撤销与重做",
    async ({ page, browser, request }, info) => {
      test.setTimeout(120000);
      const doc = await setup(page, request);
      let id = "";
      try {
        await doc.body.click();
        const before = await doc.read();
        const title = "源图-" + crypto.randomUUID().slice(0, 10);
        for (const action of ["关闭图示窗口", "取消"]) {
          const popup = await open(page, false);
          await popup
            .getByRole("button", { name: action, exact: true })
            .click();
          await expect(popup).toBeHidden();
          expect(await doc.read()).toEqual(before);
          check(action);
        }
        const dialog = await open(page, false);
        await dialog.getByRole("button", { name: "选择已有文件" }).click();
        await expect(dialog.getByLabel("搜索图示")).toBeVisible();
        await expect(
          dialog.getByRole("button", { name: "插入", exact: true }),
        ).toBeDisabled();
        await dialog
          .getByRole("button", { name: "插入", exact: true })
          .evaluate((el: HTMLButtonElement) => el.click());
        await expect(dialog).toBeVisible();
        expect(await doc.read()).toEqual(before);
        checkedGuard("文档", area, "插入");
        check("选择已有文件");
        await dialog.getByRole("button", { name: "新建", exact: true }).click();
        const field = dialog.getByLabel("源文件名称");
        await field.fill(" ");
        await expect(
          dialog.getByRole("button", { name: "创建并插入" }),
        ).toBeDisabled();
        await field.fill(title);
        const response = page.waitForResponse(
          (r) =>
            r.request().method() === "POST" &&
            new URL(r.url()).pathname === "/api/artifacts" &&
            r.request().postDataJSON()?.kind === kind,
        );
        const { model } = await doc.transact(async () => {
          await dialog.getByRole("button", { name: "创建并插入" }).click();
          const meta = await (await response).json();
          id = meta.id;
          expect(meta.title).toBe(title);
        });
        expect(id).toBeTruthy();
        const href = new URL(
          "/?doc=" + id + "&shared=1&diagram=" + kind,
          page.url(),
        ).href;
        expect(model.blocks.find((b) => b.id === model.root[1])).toMatchObject({
          data: { type: "link", data: { url: href } },
          content: { text: name },
        });
        expect(JSON.stringify(model)).not.toContain(title);
        const first = await inspect(page, name);
        expect(first).toContain("<svg");
        expect(first).toContain(kind === "mindmap" ? "中心主题" : "评审通过");
        await info.attach(kind + ".png", {
          body: await page.screenshot({ animations: "disabled" }),
          contentType: "image/png",
        });
        checkedControl("文档", "插入", name);
        for (const action of ["新建", "源文件名称", "创建并插入"])
          check(action);
        await preview(page, name)
          .getByRole("button", { name: "编辑链接" })
          .click();
        await expect(page.getByLabel("链接地址")).toHaveValue(href);
        await page.getByLabel("链接地址").press("Escape");
        await inspect(page, name);
        expect((await doc.read()).model).toEqual(model);
        const updated = kind === "mindmap" ? "新主题内容" : "验收通过";
        const popup = page.waitForEvent("popup");
        await preview(page, name)
          .getByText("打开源文件", { exact: false })
          .click();
        const editor = await popup;
        try {
          expect(new URL(editor.url()).searchParams.get("doc")).toBe(id);
          if (kind === "mindmap") {
            await expect(editor.locator(".mindmap-node")).toHaveCount(4);
            await editor
              .locator(".mindmap-node")
              .filter({ hasText: "中心主题" })
              .dblclick();
            const input = editor.getByRole("textbox", { name: "主题文字" });
            await input.fill("新主题内容");
            await input.press("Enter");
          } else {
            await expect(editor.locator(".wb-dock")).toBeVisible();
            await editor
              .locator(".wb-shape-box")
              .filter({ hasText: "评审通过" })
              .first()
              .dblclick();
            const input = editor.getByRole("textbox", { name: "图形文字" });
            await input.fill(updated);
            await input.blur();
          }
          await expect
            .poll(async () =>
              JSON.stringify(
                await (await request.get(api + id + "/snapshot")).json(),
              ),
            )
            .toContain(updated);
        } finally {
          await editor.close();
        }
        await page.bringToFront();
        await preview(page, name)
          .getByRole("button", { name: "刷新图示" })
          .click();
        await expect.poll(() => inspect(page, name)).toContain(updated);
        expect((await doc.read()).model).toEqual(model);
        await tab(page, "开始");
        expect(
          (await doc.transact(() => doc.button("撤销").click())).model,
        ).toEqual(before.model);
        await expect(preview(page, name)).toHaveCount(0);
        expect((await request.get(api + id + "/snapshot")).ok()).toBeTruthy();
        expect(
          (await doc.transact(() => doc.button("重做").click())).model,
        ).toEqual(model);
        await page.reload();
        await inspect(page, name);
        const user = await fixtureMember("diagram-viewer-" + kind);
        const grant = async (url: string) =>
          expect(
            (
              await request.put(url + "/collaborators/" + user, {
                data: { role: "viewer" },
              })
            ).ok(),
          ).toBeTruthy();
        await grant(doc.url);
        const reader = await browser.newPage({
          ...actorSession(actorHeaders(user)),
        });
        try {
          await reader.goto("/?doc=" + doc.url.split("/").pop() + "&shared=1");
          const card = preview(reader, name);
          await expect(card).toContainText("无法预览");
          await expect(card.getByRole("img")).toHaveCount(0);
          await expect(reader.locator("body")).not.toContainText(title);
          await grant(api + id);
          await card.getByRole("button", { name: "刷新图示" }).click();
          expect(await inspect(reader, name)).toContain(updated);
          const policy = api + id + "/security";
          const settings = await (await request.get(policy)).json();
          expect(
            (
              await request.put(policy, {
                data: { ...settings, allowCopy: false },
              })
            ).ok(),
          ).toBeTruthy();
          await card.getByRole("button", { name: "刷新图示" }).click();
          await expect(card).toContainText("此图示有查看限制");
          await expect(card.getByRole("img")).toHaveCount(0);
          expect(
            (
              await request.put(policy, {
                data: {
                  ...(await (await request.get(policy)).json()),
                  allowCopy: true,
                },
              })
            ).ok(),
          ).toBeTruthy();
          await card.getByRole("button", { name: "刷新图示" }).click();
          await inspect(reader, name);
          expect(
            (await request.delete(api + id + "/collaborators/" + user)).ok(),
          ).toBeTruthy();
          await card.getByRole("button", { name: "刷新图示" }).click();
          await expect(card).toContainText("无法预览");
          await expect(card.getByRole("img")).toHaveCount(0);
        } finally {
          await reader.close();
        }
        await tab(page, "审阅");
        await button(page, "限制编辑").click();
        await page
          .getByRole("dialog", { name: "限制编辑" })
          .getByRole("button", { name: "仅本窗口只读" })
          .click();
        await tab(page, "插入");
        await expect(button(page, name)).toBeDisabled();
        const locked = await doc.read();
        await button(page, name).evaluate((el: HTMLButtonElement) =>
          el.click(),
        );
        await expect(page.getByRole("dialog", { name: area })).toHaveCount(0);
        expect(await doc.read()).toEqual(locked);
        checkedGuard("文档", "插入", name);
      } finally {
        if (id) await request.delete(api + id);
        await doc.remove();
      }
    },
  );
  test(
    "快捷插入已有" + name + "，不复制文件内容",
    async ({ page, request }) => {
      const doc = await setup(page, request);
      const title = "已建图示-" + crypto.randomUUID().slice(0, 10);
      const { id } = await (
        await request.post(api.slice(0, -1), { data: { kind, title } })
      ).json();
      try {
        const before = await doc.read();
        const dialog = await open(page, true);
        await dialog.getByRole("button", { name: "选择已有文件" }).click();
        await dialog.getByLabel("搜索图示").fill(title);
        await dialog.getByRole("radio", { name: title, exact: true }).check();
        const { model } = await doc.transact(() =>
          dialog.getByRole("button", { name: "插入", exact: true }).click(),
        );
        const href = new URL(
          "/?doc=" + id + "&shared=1&diagram=" + kind,
          page.url(),
        ).href;
        expect(
          model.blocks.find((b) => b.id === model.root[1])?.data,
        ).toMatchObject({ type: "link", data: { url: href } });
        expect(JSON.stringify(model)).not.toContain(title);
        await expect(
          preview(page, name).getByText("打开源文件", { exact: false }),
        ).toHaveAttribute("href", href);
        expect(
          (await doc.transact(() => doc.button("撤销").click())).model,
        ).toEqual(before.model);
        checkedControl("文档", "快捷插入", name);
        check("搜索图示");
        check("插入");
      } finally {
        await request.delete(api + id);
        await doc.remove();
      }
    },
  );
}
