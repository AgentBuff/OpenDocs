import { expect, test, type Response } from "@playwright/test";
import { deleteFixture, readArtifactRevision } from "../support/fixtures.js";

test("slideshow keeps presenter notes out of audience projections and syncs navigation without edits", async ({ page, request }) => {
  const api = "http://127.0.0.1:8788/api/artifacts";
  const created = await request.post(api, { data: { kind: "presentation", title: "E2E 双窗口放映" } });
  expect(created.ok()).toBeTruthy();
  const { id, version } = await created.json();
  try {
    const transactionId = crypto.randomUUID();
    const commands = ["封面", "小结"].flatMap((name, index) => {
      const slideId = `s${index}`;
      return [
        { type: "createSlide", index, slide: { id: slideId, orderKey: index ? "b" : "a", name } },
        { type: "setSlideNotes", slideId, notes: `内部提示-${name}` },
        { type: "setSlideBackground", slideId, background: {
          type: "solid", value: { type: "rgba", value: { r: index ? 255 : 0, g: 100, b: 200, a: 255 } },
        } },
      ];
    });
    const seeded = await request.post(`${api}/${id}/transactions`, {
      headers: { "if-match": `"${version}"`, "x-transaction-id": transactionId },
      data: {
        protocolVersion: 1, artifactId: id, baseRevision: version, actorId: "dev-user", origin: "local",
        transactionId, intentId: crypto.randomUUID(),
        commands: commands.map(payload => ({ typeId: `presentation.${payload.type}`, commandId: crypto.randomUUID(), payload })),
      },
    });
    expect(seeded.ok(), await seeded.text()).toBeTruthy();
    await page.goto(`/?doc=${id}`);
    const show = page.getByRole("tab", { name: "放映", exact: true });
    await show.click();
    await page.getByRole("button", { name: "从头播放", exact: true }).click();
    const slide = page.getByRole("group", { name: "当前幻灯片，点击播放下一步" });
    await expect(slide).toHaveCSS("background-color", "rgb(0, 100, 200)");
    await page.getByRole("button", { name: /激光笔/ }).click();
    await slide.hover({ position: { x: 75, y: 80 } });
    const pointer = slide.locator(".presentation-playback__laser");
    await expect(pointer).toBeVisible();
    const frame = (await slide.boundingBox())!;
    const dot = (await pointer.boundingBox())!;
    expect(Math.hypot(dot.x + dot.width / 2 - frame.x - 75, dot.y + dot.height / 2 - frame.y - 80)).toBeLessThan(2);
    await page.keyboard.press("l");
    await expect(pointer).toHaveCount(0);
    await page.keyboard.press("Escape");
    await show.click();

    // Capture the first load too. BrowserContext receives responses before the popup event.
    const responses: Response[] = [];
    page.context().on("response", response => {
      if (new URL(response.url()).pathname.startsWith(`/api/artifacts/${id}/presentation/slides/`) &&
        response.frame().page() !== page) responses.push(response);
    });
    const checkAudience = async () => {
      const paths = new Set<string>();
      for (const response of responses) {
        const url = new URL(response.url());
        paths.add(url.pathname);
        expect(url.searchParams.get("include")?.split(",")).not.toContain("notes");
        expect(await response.text()).not.toContain("内部提示");
      }
      expect(paths.size).toBe(2);
      responses.length = 0;
    };
    const popup = page.waitForEvent("popup");
    await page.getByRole("button", { name: "演讲者视图", exact: true }).click();
    const audience = await popup;
    const consolePanel = page.getByRole("complementary", { name: "演讲者控制台" });
    const screen = audience.getByRole("group", { name: "观众幻灯片" });
    await expect(consolePanel).toContainText("已连接");
    await expect(screen).toBeVisible();
    await page.keyboard.press("ArrowLeft");
    await expect(consolePanel).toContainText("内部提示-封面");
    await expect(screen).toHaveCSS("background-color", "rgb(0, 100, 200)");
    await page.getByRole("button", { name: "下一页", exact: true }).click();
    await expect(consolePanel).toContainText("内部提示-小结");
    await expect(screen).toHaveCSS("background-color", "rgb(255, 100, 200)");
    await checkAudience();
    await audience.reload();
    await expect(screen).toHaveCSS("background-color", "rgb(255, 100, 200)");
    await expect(audience.locator("body")).not.toContainText("内部提示");
    await checkAudience();
    await page.getByRole("button", { name: /退出播放/ }).click();
    await expect.poll(() => audience.isClosed()).toBe(true);
    expect(await readArtifactRevision(request, id)).toBe(version + 1);
  } finally {
    await deleteFixture(request, { artifactId: id, revision: version });
  }
});
