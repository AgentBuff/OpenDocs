import { actorHeaders, signInAs } from "./support/officeIdentity.js";
import { randomUUID } from "node:crypto";
import { copyFile, mkdir, mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { expect, test } from "@playwright/test";

test("直接拖入本地空目录树，取消无副作用，确认后保留多层空目录", async ({ page }) => {
  const dir = await mkdtemp(join(tmpdir(), "docs-folder-drop-"));
  const root = join(dir, "空目录导入");
  const button = (name: string) => page.getByRole("button", { name, exact: true });
  try {
    await mkdir(join(root, "一级", "二级"), { recursive: true });
    await mkdir(join(root, "未归档"));
    await signInAs(page, actorHeaders("folder-drop-" + randomUUID()));
    await page.goto("/");
    await page.getByRole("tab", { name: "文件夹", exact: true }).click();
    await expect(button("导入文件夹")).toBeEnabled();
    const client = await page.context().newCDPSession(page);
    const drop = async (expected: string) => {
      const box = (await page.getByRole("region", { name: "个人文件夹" }).boundingBox())!;
      for (const type of ["dragEnter", "dragOver", "drop"] as const) {
        await client.send("Input.dispatchDragEvent", {
          type, x: box.x + 10, y: box.y + 10,
          data: { items: [], files: [root], dragOperationsMask: 1 },
        });
      }
      await expect(page.getByRole("dialog")).toContainText(expected);
    };
    await drop("0 个文件及 3 个子目录");
    await button("取消").click();
    await expect(button("打开文件夹 空目录导入")).toHaveCount(0);
    await copyFile(new URL("../../../../fixtures/minimal.docx", import.meta.url), join(root, "一级", "完整原件.docx"));
    await writeFile(join(root, "无法打开.invalid"), "invalid");
    await drop("2 个文件及 3 个子目录");
    await button("开始导入").click();
    await expect(page.getByRole("dialog")).toContainText("已导入 1 个文件，失败 1 个");
    await expect(page.getByRole("dialog")).toContainText("无法打开.invalid");
    await button("查看文件夹").click();
    await expect(button("打开文件夹 未归档")).toBeVisible();
    await button("打开文件夹 一级").click();
    await page.reload();
    await expect(button("打开文件夹 二级")).toBeVisible();
    await expect(page.getByText(/完整原件/).first()).toBeVisible();
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test("目录读取中可以取消，迟到结果不会打开导入对话框", async ({ page }) => {
  await signInAs(page, actorHeaders("folder-cancel-" + randomUUID()));
  await page.addInitScript(() => {
    Object.defineProperty(window, "showDirectoryPicker", { value: async () => ({
      kind: "directory", name: "延迟返回",
      async *values() {
        await new Promise<void>(resolve => window.addEventListener("release-folder", () => resolve(), { once: true }));
        yield { kind: "directory", name: "不会写入", async *values() {} };
      },
    }) });
  });
  await page.goto("/");
  await page.getByRole("tab", { name: "文件夹", exact: true }).click();
  await page.getByRole("button", { name: "导入文件夹", exact: true }).click();
  await page.getByRole("button", { name: "取消读取" }).click();
  await page.evaluate(() => window.dispatchEvent(new Event("release-folder")));
  await expect(page.getByRole("button", { name: "导入文件夹", exact: true })).toBeEnabled();
  await expect(page.getByRole("dialog")).toHaveCount(0);
});
