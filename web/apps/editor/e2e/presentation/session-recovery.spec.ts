import { expect, test } from "@playwright/test";
import { deleteFixture } from "../support/fixtures.js";

const api = "http://127.0.0.1:8788/api/artifacts";

test.describe("Presentation session completeness and recovery", () => {
  let artifactId: string;
  test.beforeEach(async ({ request }) => {
    const response = await request.post(api, { data: { kind: "presentation", title: "Presentation recovery" } });
    expect(response.ok(), await response.text()).toBeTruthy();
    artifactId = (await response.json()).id;
  });
  test.afterEach(async ({ request }) => {
    await deleteFixture(request, { artifactId, revision: 1 });
  });

  test("deleting the final slide shows the empty deck and allows creation without reloading", async ({ page }) => {
    await page.goto(`/?doc=${artifactId}`);
    await page.getByRole("button", { name: "创建首张幻灯片" }).click();
    await expect(page.locator(".presentation-studio__status")).toContainText("已同步");
    await page.getByRole("button", { name: "删除当前幻灯片" }).click();
    await expect(page.getByRole("button", { name: "创建首张幻灯片" })).toBeVisible();
    await expect(page.locator(".presentation-studio__error")).toHaveCount(0);
    await expect(page.locator(".presentation-studio__thumbnail")).toHaveCount(0);
    await page.getByRole("button", { name: "创建首张幻灯片" }).click();
    await expect(page.locator(".presentation-studio__thumbnail")).toHaveCount(1);
    await expect(page.locator(".presentation-studio__status")).toContainText("已同步");
  });

  test("navigation and playback load all pages of a 501-slide deck", async ({ page, request }) => {
    const transactionId = crypto.randomUUID();
    const response = await request.post(`${api}/${artifactId}/transactions`, {
      headers: { "If-Match": '"1"', "x-transaction-id": transactionId },
      data: {
        protocolVersion: 1, artifactId, baseRevision: 1, transactionId, intentId: crypto.randomUUID(), actorId: "e2e", origin: "local",
        commands: Array.from({ length: 501 }, (_, index) => ({
          commandId: crypto.randomUUID(), typeId: "presentation.createSlide",
          payload: { type: "createSlide", index, slide: { id: `s-${index}`, orderKey: String(index).padStart(6, "0"), name: `Slide ${index + 1}` } },
        })),
      },
    });
    expect(response.ok(), await response.text()).toBeTruthy();
    await page.goto(`/?doc=${artifactId}`);
    await expect(page.locator(".presentation-studio__thumbnail")).toHaveCount(501);
    await page.locator(".presentation-studio__thumbnail").last().click();
    await expect(page.locator(".presentation-studio__thumbnail.is-active")).toHaveAccessibleName("501 Slide 501");
    await expect(page.locator(".presentation-studio__status")).toContainText("已同步");
    await expect(page.locator(".presentation-studio__error")).toHaveCount(0);
    const reads: string[] = [];
    page.on("request", entry => {
      if (entry.url().includes("/presentation/")) reads.push(entry.url());
    });
    await page.getByRole("button", { name: "播放演示" }).click();
    await expect(page.locator(".presentation-playback__header")).toContainText("/ 501 张");
    expect(reads).toEqual([]);
  });
});
