import { readFile } from "node:fs/promises";
import { expect, test, type Page } from "@playwright/test";
import { parseSnapshot } from "@open-office/schema/artifact";
import { checkedControl } from "./toolbarChecks.js";

export const offlineEditors = { document: "文档", spreadsheet: "表格", presentation: "幻灯片", mindmap: "思维导图", whiteboard: "白板" } as const;
type Kind = keyof typeof offlineEditors;

export async function downloadDraft(page: Page, id: string, kind: Kind, text: string) {
  const [file] = await Promise.all([
    page.waitForEvent("download"),
    page.getByRole("button", { name: "下载本地草稿", exact: true }).click(),
  ]);
  expect(file.suggestedFilename()).toBe(id + "-local-draft.json");
  const raw = JSON.parse(await readFile(await file.path(), "utf8"));
  expect(Object.keys(raw).sort()).toEqual(["artifact", "protocolVersion"]);
  const { artifact } = parseSnapshot(raw);
  expect(artifact.artifactId).toBe(id);
  expect(artifact.kind).toBe(kind);
  expect(JSON.stringify(artifact.payload.data)).toContain(text);
  return artifact;
}

export async function verifyOfflinePanel(page: Page, id: string, kind: Exclude<Kind, "document">, text: string, revision: number) {
  const panel = page.getByLabel("离线同步");
  const button = (name: string) => panel.getByRole("button", { name, exact: true });
  await expect(panel).toContainText("已保存在本机");
  await button("收起同步提示").click();
  await expect(button("展开同步提示")).toContainText("项待同步");
  await expect(button("下载本地草稿")).toHaveCount(0);
  checkedControl(offlineEditors[kind], "离线同步", "收起同步提示");
  await button("展开同步提示").click();
  await expect(button("下载本地草稿")).toBeEnabled();
  checkedControl(offlineEditors[kind], "离线同步 · 已收起", "展开同步提示");
  await button("重试同步").click();
  await expect(panel).toContainText("仍未联网");
  checkedControl(offlineEditors[kind], "离线同步", "重试同步");
  const artifact = await downloadDraft(page, id, kind, text);
  expect(artifact.revision).toBe(revision);
  checkedControl(offlineEditors[kind], "离线同步", "下载本地草稿");
  if (kind === "spreadsheet") {
    await test.info().attach("offline-sheet.png", { body: await page.screenshot({ animations: "disabled" }), contentType: "image/png" });
  }
  return artifact;
}
