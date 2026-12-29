import { expect, test } from "@playwright/test";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { setup, api } from "../support/formattedDocument.js";
import { checkedControl } from "../support/toolbarChecks.js";
import { mediaPng } from "../support/mediaFixture.js";

test("正文图片左右环绕可撤销，窄屏退回单行，分页和 DOCX 往返保留位置", async ({
  page,
  request,
}) => {
  const doc = await setup(page, request);
  try {
    const story =
      "图片与说明应该始终同时可见，超过图片底边后正文要恢复整栏宽度。".repeat(
        16,
      );
    await doc.transact(async () => {
      page.once("dialog", (d) => d.accept());
      await doc.body.evaluate(
        (el, { png, story }) => {
          const data = new DataTransfer();
          data.setData(
            "text/html",
            '<p>图片说明</p><img src="cid:test" width="210" height="120" alt="插图"><p>' +
              story +
              "</p>",
          );
          data.items.add(
            new File([new Uint8Array(png)], "test.png", { type: "image/png" }),
          );
          el.dispatchEvent(
            new ClipboardEvent("paste", {
              clipboardData: data,
              bubbles: true,
              cancelable: true,
            }),
          );
        },
        { png: [...mediaPng], story },
      );
    });
    const picture = page.locator(".block-image");
    const paragraph = page
      .locator(".block-row__content")
      .filter({ hasText: story });
    const wrap = page.getByLabel("图片环绕方式");
    const choose = async (side: string) => {
      await picture.click();
      return doc.transact(() => wrap.selectOption(side));
    };
    const layout = async (side: "left" | "right") => {
      await expect(picture).toHaveAttribute("data-frame-wrap", side);
      await expect(async () => {
        const frame = (await picture.boundingBox())!;
        const lines = await paragraph.evaluate((el) => {
          const range = document.createRange();
          range.selectNodeContents(el);
          return Array.from(range.getClientRects())
            .filter((r) => r.width > 0)
            .map((r) => ({ x: r.x, y: r.y, right: r.right }));
        });
        expect(lines[0].y).toBeLessThan(frame.y + 30);
        for (const line of lines.filter(
          (r) => r.y < frame.y + frame.height - 8,
        )) {
          if (side === "left")
            expect(line.x).toBeGreaterThan(frame.x + frame.width + 5);
          else expect(line.right).toBeLessThan(frame.x - 5);
        }
        expect(
          lines.some(
            (r) =>
              r.y > frame.y + frame.height &&
              r.x < frame.x + 10 &&
              r.right > frame.x + frame.width - 20,
          ),
        ).toBe(true);
      }).toPass({ timeout: 5000 });
    };
    await expect(paragraph).toBeVisible();
    const left = await choose("left");
    await layout("left");
    const right = await choose("right");
    await layout("right");
    expect(
      (await doc.transact(() => doc.button("撤销").click())).model,
    ).toEqual(left.model);
    await layout("left");
    expect(
      (await doc.transact(() => doc.button("重做").click())).model,
    ).toEqual(right.model);
    await page.reload();
    await layout("right");
    await page.setViewportSize({ width: 320, height: 760 });
    await expect(page.locator("[data-beside-frame]")).toHaveCount(0);
    expect((await paragraph.boundingBox())!.y).toBeGreaterThanOrEqual(
      (await picture.boundingBox())!.y + (await picture.boundingBox())!.height,
    );
    await page.setViewportSize({ width: 1440, height: 960 });
    await page.getByRole("tab", { name: "视图", exact: true }).click();
    await page.getByRole("button", { name: "分页视图", exact: true }).click();
    await expect(page.locator(".block-editor__stage")).toHaveAttribute(
      "data-sheet-count",
      /^[1-9]/,
    );
    await layout("right");
    const response = await request.get(doc.url + "/export/docx");
    expect(response.ok()).toBeTruthy();
    await test.info().attach("wrap-right.docx", {
      body: await response.body(),
      contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
    const imported = await request.post(api + "import", {
      multipart: {
        file: {
          name: "wrap.docx",
          mimeType:
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
          buffer: await response.body(),
        },
      },
    });
    expect(imported.ok(), await imported.text()).toBeTruthy();
    const copy = api + (await imported.json()).id;
    try {
      const { artifact } = (await (
        await request.get(copy + "/snapshot")
      ).json()) as SnapshotEnvelope;
      if (artifact.payload.kind !== "document") throw Error();
      expect(
        artifact.payload.data.blocks.find((b) => b.data.type === "image")?.data,
      ).toMatchObject({
        data: { placement: { wrapSide: "right", offsetX: 0 } },
      });
    } finally {
      await request.delete(copy);
    }
    await choose("none");
    await expect(page.locator("[data-beside-frame]")).toHaveCount(0);
    await expect(picture).not.toHaveAttribute("data-frame-wrap", /./);
    checkedControl("文档", "图片选中浮栏", "图片环绕方式");
  } finally {
    await doc.remove();
  }
});
