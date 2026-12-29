import { expect, type Locator } from "@playwright/test";
import { checkedControl, checkedGuard } from "./toolbarChecks.js";

export async function verifyRevisionFilters(panel: Locator, editor: string, first: number, name: string) {
  const filters = panel.getByRole("group", { name: "筛选版本" });
  const reset = filters.getByRole("button", { name: "重置筛选" });
  const query = filters.getByRole("searchbox", { name: "搜索版本" });
  const author = filters.getByRole("combobox", { name: "修订人" });
  const action = filters.getByRole("combobox", { name: "版本操作" });
  const versions = panel.getByRole("listitem");
  await filters.getByRole("button", { name: "全部版本" }).click();
  await expect(reset).toBeDisabled();
  checkedGuard(editor, "历史版本 · 筛选", "重置筛选");
  const count = await versions.count();
  expect(count).toBeGreaterThan(1);
  await query.fill(name.slice(0, 2));
  await expect(versions).toHaveCount(1);
  await expect(versions).toContainText(name);
  await query.fill(String(first));
  await expect(versions).toHaveCount(1);
  await expect(versions).toContainText("版本 " + first);
  await author.selectOption("dev-user");
  await expect(versions).toContainText("修订人 dev-user");
  await action.selectOption("restore");
  await expect(versions).toHaveCount(0);
  await expect(panel.getByText("没有符合条件的版本")).toBeVisible();
  await action.selectOption("create");
  await expect(versions).toHaveCount(1);
  await expect(versions).toContainText("创建");
  await filters.getByRole("button", { name: "刷新列表" }).click();
  await expect(query).toHaveValue(String(first));
  await expect(author).toHaveValue("dev-user");
  await expect(action).toHaveValue("create");
  await expect(versions).toHaveCount(1);
  await reset.click();
  await expect(versions).toHaveCount(count);
  for (const control of [author, action, query]) await expect(control).toHaveValue("");
  for (const label of ["搜索版本", "修订人", "版本操作", "重置筛选", "刷新列表"]) {
    checkedControl(editor, "历史版本 · 筛选", label);
  }
}

export function markRestore(editor: string) {
  checkedControl(editor, "历史版本 · 旧版", "恢复此版");
  for (const label of ["取消", "确认恢复"]) checkedControl(editor, "历史版本 · 确认恢复", label);
}
