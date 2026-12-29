import { expect, test } from "@playwright/test";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { deleteFixture } from "../support/fixtures.js";

test("whiteboard Shift resize keeps the aspect ratio, cancels on Escape and commits once", async ({ page, request }) => {
  const api = "http://127.0.0.1:8788/api/artifacts";
  const response = await request.post(api, { data: { kind: "whiteboard", title: "E2E 图形缩放" } });
  expect(response.ok()).toBeTruthy();
  const { id, version } = await response.json();
  const read = async () => {
    const { artifact } = await (await request.get(`${api}/${id}/snapshot`)).json() as SnapshotEnvelope;
    if (artifact.payload.kind !== "whiteboard") throw new Error("白板类型不匹配");
    return { revision: artifact.revision, transform: artifact.payload.data.elements[0]?.transform };
  };
  try {
    await page.goto(`/?doc=${id}`);
    const canvas = page.getByLabel("白板画布", { exact: true });
    await expect(canvas).toBeVisible();
    await page.keyboard.press("r");
    await canvas.click();
    const shape = canvas.locator("[data-element-id]");
    await expect(shape.locator(".wb-shape-box")).toBeVisible();
    await shape.locator("textarea").blur();
    await expect.poll(async () => (await read()).revision).toBe(version + 1);
    const start = await read();
    const original = start.transform!;
    const handle = shape.locator(".wb-handle--se");
    await expect(handle).toBeVisible();
    const box = (await handle.boundingBox())!;
    const x = box.x + box.width / 2, y = box.y + box.height / 2;
    const drag = async () => {
      await page.mouse.move(x, y);
      await page.keyboard.down("Shift");
      await page.mouse.down();
      await page.mouse.move(x + 90, y + 8, { steps: 5 });
      await expect.poll(async () => (await shape.boundingBox())!.width).toBeGreaterThan(original.width);
    };
    await drag();
    await page.keyboard.press("Escape");
    await page.mouse.up();
    await page.keyboard.up("Shift");
    await expect(shape).toHaveCSS("width", `${original.width}px`);
    expect(await read()).toEqual(start);
    await drag();
    await page.mouse.up();
    await page.keyboard.up("Shift");
    await expect.poll(async () => (await read()).revision).toBe(version + 2);
    const scaled = (await read()).transform!;
    expect(scaled.width).toBeGreaterThan(original.width);
    expect(scaled.width / scaled.height).toBeCloseTo(original.width / original.height, 5);
    expect(scaled.x).toBeCloseTo(original.x);
    expect(scaled.y).toBeCloseTo(original.y);
    await page.reload();
    await expect(shape).toHaveCSS("width", `${scaled.width}px`);
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(read).toEqual({ revision: version + 3, transform: original });
    await page.getByRole("button", { name: "重做", exact: true }).click();
    await expect.poll(read).toEqual({ revision: version + 4, transform: scaled });
  } finally {
    await deleteFixture(request, { artifactId: id, revision: version });
  }
});

test("the first draw cannot be silently discarded while the initial snapshot is delayed", async ({ page, request }) => {
  const api = "http://127.0.0.1:8788/api/artifacts";
  const response = await request.post(api, { data: { kind: "whiteboard", title: "E2E 白板载入" } });
  expect(response.ok()).toBeTruthy();
  const { id, version } = await response.json();
  let release!: () => void;
  const waiting = new Promise<void>(resolve => { release = resolve; });
  await page.route(`**/api/artifacts/${id}/snapshot`, async route => {
    await waiting;
    await route.continue();
  });
  try {
    await page.goto(`/?doc=${id}`);
    const canvas = page.getByLabel("白板画布", { exact: true });
    await expect(page.getByText("正在加载无限画布…")).toBeVisible();
    await expect(canvas).toHaveCount(0);
    await expect(page.getByRole("toolbar", { name: "白板绘制工具栏" })).toHaveCount(0);
    release();
    await expect(canvas).toBeVisible();
    await page.keyboard.press("r");
    await canvas.click();
    await page.getByLabel("图形文字").blur();
    await expect.poll(async () => (await (await request.get(api + "/" + id + "/snapshot")).json()).artifact)
      .toMatchObject({ revision: version + 1, payload: { data: { elements: [{ typeId: "whiteboard.shape" }] } } });
  } finally {
    release();
    await deleteFixture(request, { artifactId: id, revision: version });
  }
});
