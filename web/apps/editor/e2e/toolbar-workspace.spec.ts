import { expect, test, type Page } from "@playwright/test";
import { checkedControl } from "./support/toolbarChecks.js";

test.use({ timezoneId: "Asia/Shanghai" });

const mark = (area: string, ...labels: string[]) =>
  labels.forEach(label => checkedControl("工作台", area, label));

const kinds = ["document", "spreadsheet", "presentation", "mindmap", "whiteboard"] as const;
const labels = ["文字文档", "电子表格", "演示文稿", "思维导图", "智能白板"];
const title = (index: number) => "项目 " + String(index).padStart(2, "0");
const titles = (page: Page) => page.locator(".table__body .row__title, .doc-card__title-row h3");

async function choose(page: Page, name: string, label: string) {
  await page.getByRole("combobox", { name, exact: true }).click();
  await page.getByRole("option", { name: label, exact: true }).click();
  await expect(page.getByRole("combobox", { name, exact: true })).toContainText(label);
}

test.beforeEach(async ({ page }) => {
  // Midnight in Shanghai falls on the preceding UTC date.
  await page.clock.setFixedTime(new Date("2026-01-02T10:00:00+08:00"));
  const ages = [0, 1, 6, 7, 29, 30];
  const artifacts = Array.from({ length: 20 }, (_, index) => {
    const age = ages[index] ?? index + 25;
    const timestamp = new Date(Date.UTC(2026, 0, 1 - age, 16)).toISOString();
    return {
      id: "sample-" + index, kind: kinds[index % kinds.length], title: title(index),
      ownerId: "dev-user", size: index * 100, version: 1, starred: index % 2 === 0,
      createdAt: timestamp, updatedAt: timestamp,
    };
  });
  await page.route("**/api/artifacts", route => route.fulfill({ json: { artifacts: [...artifacts].reverse() } }));
  await page.goto("/");
  await expect(titles(page)).toHaveCount(20);
});

test("组合筛选名称、类型、编号和修改日期，按本地日期处理零点并重置空结果", async ({ page }, info) => {
  const search = page.getByRole("searchbox", { name: "搜索文件" });
  await search.fill("幻灯片  项目  SAMPLE-2");
  await expect(titles(page)).toHaveText([title(2)]);
  await search.fill("");
  mark("文件筛选栏", "搜索文件");
  for (const [index, label] of labels.entries()) {
    await choose(page, "按类型筛选", label + " (4)");
    await expect(titles(page)).toHaveText([0, 5, 10, 15].map(n => title(n + index)));
    mark("按类型筛选", label);
  }
  await choose(page, "按类型筛选", "类型：全部");
  await expect(titles(page)).toHaveCount(20);
  mark("按类型筛选", "类型：全部");
  for (const [label, count] of [["今天", 1], ["近 7 天", 3], ["近 30 天", 5], ["修改时间：不限", 20]] as const) {
    await choose(page, "按修改时间筛选", label);
    await expect(titles(page)).toHaveText(Array.from({ length: count }, (_, index) => title(index)));
    mark("按修改时间筛选", label);
  }
  await choose(page, "按修改时间筛选", "近 7 天");
  await choose(page, "按类型筛选", "演示文稿 (4)");
  await search.fill("项目");
  await expect(titles(page)).toHaveText([title(2)]);
  await page.locator(".home-toolbar").screenshot({ path: info.outputPath("workspace-filters.png") });
  await choose(page, "按修改时间筛选", "今天");
  await expect(page.getByText("没有匹配的文件")).toBeVisible();
  await page.getByRole("button", { name: "重置筛选" }).click();
  await expect(search).toHaveValue("");
  await expect(titles(page)).toHaveCount(20);
  mark("文件筛选栏", "按类型筛选", "按修改时间筛选");
});

test("最近列表先取最新十八项再排序，收藏和卡片视图保持筛选结果", async ({ page }) => {
  const scope = (label: string) => page.getByRole("tablist", { name: "视图范围" }).getByRole("tab", { name: new RegExp("^" + label) });
  await scope("最近").click();
  const recent = Array.from({ length: 18 }, (_, index) => title(index));
  await expect(titles(page)).toHaveText(recent);
  for (const label of ["排序：文件名称", "排序：文件大小", "排序：最近修改"]) {
    await choose(page, "排序方式", label);
    await expect(titles(page)).toHaveText(label === "排序：最近修改" ? recent : [...recent].reverse());
    mark("排序方式", label);
  }
  mark("文件筛选栏", "排序方式");
  await scope("收藏").click();
  const starred = Array.from({ length: 10 }, (_, index) => title(index * 2));
  await expect(titles(page)).toHaveText(starred);
  for (const name of ["卡片", "表格"]) {
    const toggle = page.getByRole("group", { name: "视图切换" }).getByRole("button", { name });
    await toggle.click();
    await expect(toggle).toHaveAttribute("aria-pressed", "true");
    await expect(titles(page)).toHaveText(starred);
    mark("文件筛选栏", name);
  }
  await scope("全部文件").click();
  await expect(titles(page)).toHaveCount(20);
  mark("视图范围", "最近", "收藏", "全部文件");
});
