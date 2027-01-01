import { actorHeaders, fixtureMember, signInAs } from "./support/officeIdentity.js";
import { randomUUID } from "node:crypto";
import { test, expect } from "@playwright/test";
import { checkedControl } from "./support/toolbarChecks.js";

test("桌面提醒须主动授权，不展示文件信息，打开后复核撤权，关闭后停止", async ({ page, request }) => {
  const user = await fixtureMember("recipient-" + randomUUID());
  const root = "/api/artifacts";
  const title = "不应在桌面显示的合同";
  const { id } = await (await request.post(root, { data: { title, kind: "document" } })).json();
  const url = root + "/" + id;
  const grant = url + "/collaborators/" + user;
  try {
    await signInAs(page, actorHeaders(user));
    await page.addInitScript(() => {
      const notices: string[] = [];
      let latest: MockNotice | undefined;
      let attempts = 0;
      class MockNotice {
        static permission = "default";
        static async requestPermission() {
          return this.permission = ++attempts === 1 ? "denied" : "granted";
        }
        onclick?: () => void;
        constructor(title: string, options: unknown) {
          notices.push(JSON.stringify({ title, options }));
          latest = this;
        }
        close() { latest = undefined; }
      }
      Object.defineProperty(window, "Notification", { value: MockNotice });
      Object.defineProperty(document, "hasFocus", { value: () => false });
      Object.assign(window, { mockNotices: notices, clickNotice: () => latest?.onclick?.() });
    });
    const notices = () => page.evaluate(() => (window as Window & { mockNotices?: string[] }).mockNotices);
    const trigger = async () => {
      const response = page.waitForResponse(r => r.url().includes("/notifications?") && r.request().method() === "GET");
      await page.evaluate(() => window.dispatchEvent(new Event("online")));
      await response;
    };
    await page.goto("/");
    const bell = page.getByRole("button", { name: "协作通知", exact: true });
    await bell.click();
    const toggle = page.getByRole("button", { name: "桌面通知", exact: true });
    await expect(toggle).toHaveAttribute("aria-pressed", "false");
    await toggle.click();
    await expect(page.getByRole("alert")).toContainText("未获桌面通知权限");
    await toggle.click();
    await expect(toggle).toHaveAttribute("aria-pressed", "true");
    await page.getByRole("button", { name: "关闭通知" }).click();
    expect(await notices()).toEqual([]);
    expect((await request.put(grant, { data: { role: "editor" } })).ok()).toBeTruthy();
    await trigger();
    await expect.poll(notices).toHaveLength(1);
    expect(await notices()).toEqual([JSON.stringify({ title: "AgentBuff Office", options: {
      body: "有新的协作通知，点击查看。", silent: true,
    } })]);
    await trigger();
    expect(await notices()).toHaveLength(1);
    expect((await request.delete(grant)).ok()).toBeTruthy();
    await page.evaluate(() => (window as Window & { clickNotice?: () => void }).clickNotice!());
    const dialog = page.getByRole("dialog", { name: "协作通知" });
    await expect(dialog).toContainText("暂无协作通知");
    await expect(dialog).not.toContainText(title);
    await toggle.click();
    await expect(toggle).toHaveAttribute("aria-pressed", "false");
    await page.getByRole("button", { name: "关闭通知" }).click();
    expect((await request.put(grant, { data: { role: "viewer" } })).ok()).toBeTruthy();
    await trigger();
    await expect(bell.locator(".workspace-bell-dot")).toHaveCount(1);
    expect(await notices()).toHaveLength(1);
    checkedControl("工作台", "通知中心", "桌面通知");
  } finally {
    await request.delete(url);
  }
});
