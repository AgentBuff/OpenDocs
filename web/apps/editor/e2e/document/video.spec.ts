import { actorHeaders, actorSession } from "../support/officeIdentity.js";
import { expect, test, type Locator } from "@playwright/test";
import { readFile } from "node:fs/promises";
import { setup } from "../support/formattedDocument.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";

// Original silent VP8 fixture. ffmpeg -f lavfi -i color=navy:size=160x90:rate=6:duration=2
// -vf "drawbox=x=30:y=15:w=100:h=60:color=gold:t=fill:enable='gte(t,1)'" -c:v libvpx -g 6 -an -bitexact clip.webm
const buffer = Buffer.from(
  "GkXfo59ChoEBQveBAULygQRC84EIQoKEd2VibUKHgQJChYECGFOAZwEAAAAAAARXEU2bdLpNu4tTq4QVSalmU6yBoU27i1OrhBZUrmtTrIHGTbuMU6uEElTDZ1OsggETTbuMU6uEHFO7a1OsggQv7AEAAAAAAABZAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAVSalmoCrXsYMPQkBNgIRMYXZmV0GETGF2ZkSJiECfQAAAAAAAFlSua8iuAQAAAAAAAD/XgQFzxYgAAAAAAAAAAZyBACK1nIN1bmSIgQCGhVZfVlA4g4EBI+ODhAnvIargkLCBoLqBWpqBAlWwhFW5gQESVMNn0HNzzWPAi2PFiAAAAAAAAAABZ8iYRaOHRU5DT0RFUkSHi0xhdmMgbGlidnB4Z8ihRaOIRFVSQVRJT05Eh5MwMDowMDowMi4wMDAwMDAwMDAAH0O2dULB54EAo9OBAACAsAUAnQEqoABaAABHCIWFiIWEiAICAnWqAgZ5laYaqk13EOqpNdxDqqTXcQ6qk13EOqpNdxDeAP7/jeT//bQP/20D/9tA/+2gf43m81qxAKOYgQCnABECAAUQrAAYABhYL/QACICBAAAAo5iBAU0AEQIABRCsABgAGFgv9AAIgIEAAACjmIEB9AARAgAFEKwAGAAYWC/0AAiAgQAAAKOYgQKbABECAAUQrAAYABhYL/QACICBAAAAo5iBA0EAEQIABRCsABgAGFgv9AAIgIEAAACjQWKBA+iAMA8AnQEqoABaAABHCIWFiIWEiAICAtdVC/jX5HdPLcvZv5BRAf6B+Ku4gfirvAO6A8AD+oHqA/wH+weqr7AP6NoYBngP9V5Rj+h/kk+iUORaIVQgyuH3dG3FVU3Xo63d+QZqqMuBmfYKMuBmfXcFsXVsZ3KUEKquMuyEy1cGM/hveAD+/43i4o/7aB/20D/7Zo6JwhvNfxO/9//a//xVsr/62Ho4PsJb8NncD9x9ZZ7+6/VlRWAk2WDQrFVGvMYsXfh/zQTZgYISB52bxZ+LnjX6nSq5p/+pNGhYDvI/9/tNGKPxNXyD6vv7ojXIlZnRkXrxsU/l6TjW8ZYtUw/Mu/SSKnaxCBWqLI29jX51/H//gP9qI/HE8v/sfehmczxuhV9gOTayIV+Nihz5q8KXi1Tucpe/qO2ZvFKXANDYF0o80KAKd8gUZr/pTKe4cO/AxhMa+FSXULs+wZbCGcCjmIEEjwARAgAFEKwAGAAYWC/0AAiAgQAAAKOYgQU1ABECAAUQrAAYABhYL/QACICBAAAAo5iBBdwAEQIABRCsABgAGFgv9AAIgIEAAACjmIEGgwARAgAFEKwAGAAYWC/0AAiAgQAAAKOYgQcpABECAAUQrAAYABhYL/QACICBAAAAHFO7a6O7j7OBALeK94EB8YIBaPCBA7uQs4ID6LeK94EB8YIBaPCB2g==",
  "base64",
);
const name = "片段.WebM";
const media = { name, mimeType: "application/octet-stream", buffer };
async function play(player: Locator) {
  await expect(player).toBeVisible();
  await expect(player).toHaveJSProperty("controls", true);
  await expect(player).toHaveJSProperty("videoWidth", 160);
  await player.evaluate((v: HTMLVideoElement) => {
    v.currentTime = 1.1;
  });
  await expect(player).toHaveJSProperty("seeking", false);
  await player.evaluate((v: HTMLVideoElement) => v.play());
  await expect
    .poll(() => player.evaluate((v: HTMLVideoElement) => v.currentTime))
    .toBeGreaterThan(1.2);
  await player.evaluate((v: HTMLVideoElement) => v.pause());
}
for (const area of ["插入", "快捷插入", "简约插入"]) {
  test(
    area + "本地视频可播放、定位、撤销和恢复",
    async ({ page, request, browser }, info) => {
      const doc = await setup(
        page,
        request,
        area === "简约插入" ? "简约" : "开始",
      );
      const tab = (name: string) =>
        page.getByRole("tab", { name, exact: true }).click();
      const button = (name: string) =>
        page.getByRole("button", { name, exact: true });
      try {
        await doc.body.click();
        const { model } = await doc.transact(async () => {
          const chooser = page.waitForEvent("filechooser");
          if (area === "插入") {
            await tab("插入");
            await button("视频").click();
          } else {
            await doc
              .button(area === "快捷插入" ? "插入菜单" : "插入内容")
              .click();
            await page
              .getByRole("menuitem", { name: "视频", exact: true })
              .click();
          }
          const picker = await chooser;
          expect(await picker.element().getAttribute("accept")).toContain(
            ".webm",
          );
          await picker.setFiles(media);
        });
        const block = model.blocks.find((b) => b.id === model.root[1]);
        expect(block?.data).toMatchObject({
          type: "attachment",
          data: { fileName: name, size: buffer.length },
        });
        if (block?.data.type !== "attachment") throw Error("缺少视频");
        const video = page.locator(".block-attachment video");
        await play(video);
        if (area === "插入") await tab("开始");
        expect(
          (await doc.transact(() => doc.button("撤销").click())).model.root,
        ).toHaveLength(1);
        await expect(video).toHaveCount(0);
        expect(
          (await doc.transact(() => doc.button("重做").click())).model.blocks,
        ).toContainEqual(block);
        await expect(video).toHaveJSProperty("videoWidth", 160);
        checkedControl("文档", area, "视频");
        if (area !== "插入") return;
        await page.reload();
        await play(video);
        await info.attach("video.png", {
          body: await page.screenshot({ animations: "disabled" }),
          contentType: "image/png",
        });
        const wait = page.waitForEvent("download");
        await page.getByRole("link", { name: "下载 " + name }).click();
        const download = await wait;
        expect(download.suggestedFilename()).toBe(name);
        expect(await readFile(await download.path())).toEqual(buffer);
        const url = doc.url + "/assets/" + block.data.data.assetId;
        const head = await request.head(url);
        expect(head.headers()).toMatchObject({
          "accept-ranges": "bytes",
          "content-type": "video/webm",
          "content-length": String(buffer.length),
        });
        for (const [range, start, end] of [
          ["0-1", 0, 2],
          ["80-", 80, buffer.length],
          ["-16", buffer.length - 16, buffer.length],
        ] as const) {
          const part = await request.get(url, {
            headers: { Range: "bytes=" + range },
          });
          expect(part.status()).toBe(206);
          expect(part.headers()["content-range"]).toBe(
            "bytes " + start + "-" + (end - 1) + "/" + buffer.length,
          );
          expect(await part.body()).toEqual(buffer.subarray(start, end));
        }
        const invalid = await request.get(url, {
          headers: { Range: "bytes=99999-" },
        });
        expect(invalid.status()).toBe(416);
        expect(invalid.headers()["content-range"]).toBe(
          "bytes */" + buffer.length,
        );
        const stale = await request.get(url, {
          headers: { Range: "bytes=1-2", "If-Range": '"stale"' },
        });
        expect(stale.status()).toBe(200);
        expect(await stale.body()).toEqual(buffer);
        const user = "video-reader",
          collab = doc.url + "/collaborators/" + user;
        expect(
          (await request.put(collab, { data: { role: "viewer" } })).ok(),
        ).toBeTruthy();
        const policy = doc.url + "/security";
        expect(
          (
            await request.put(policy, {
              data: {
                ...(await (await request.get(policy)).json()),
                allowCopy: false,
              },
            })
          ).ok(),
        ).toBeTruthy();
        const reader = await browser.newPage({
          ...actorSession(actorHeaders(user)),
        });
        try {
          await reader.goto("/?doc=" + doc.url.split("/").pop() + "&shared=1");
          const shared = reader.locator(".document-reader__video");
          await play(shared);
          await expect(shared).toHaveAttribute("controlslist", "nodownload");
          await expect(reader.locator("a[download]")).toBeHidden();
          expect((await request.delete(collab)).ok()).toBeTruthy();
          expect([403, 404]).toContain(
            (
              await request.get(url, {
                headers: { ...actorHeaders(user), Range: "bytes=0-1" },
              })
            ).status(),
          );
          await reader.reload();
          await expect(reader.locator(".viewer-error")).toBeVisible();
          await expect(shared).toHaveCount(0);
        } finally {
          await reader.close();
        }
        await tab("审阅");
        await button("限制编辑").click();
        await page
          .getByRole("dialog", { name: "限制编辑" })
          .getByRole("button", { name: "仅本窗口只读" })
          .click();
        await tab("插入");
        const before = await doc.read();
        await expect(button("视频")).toBeDisabled();
        await button("视频").evaluate((el: HTMLButtonElement) => el.click());
        expect(await doc.read()).toEqual(before);
        checkedGuard("文档", area, "视频");
      } finally {
        await doc.remove();
      }
    },
  );
}
test("空、损坏、超限和不支持的视频不上传、不写入", async ({
  page,
  request,
}) => {
  const doc = await setup(page, request);
  try {
    const uploads: string[] = [];
    page.on("request", (r) => {
      if (r.method() === "POST" && r.url().endsWith("/assets"))
        uploads.push(r.url());
    });
    const before = await doc.read();
    await page.getByRole("tab", { name: "插入", exact: true }).click();
    for (const [filename, size, message] of [
      ["空.mp4", 0, "视频文件为空"],
      ["损坏.mp4", 20, "无法播放该文件"],
      ["过大.mp4", 33554433, "视频超过 32 MiB"],
      ["测试.txt", 1, "请选择 MP4"],
    ] as const) {
      await page.getByLabel("上传视频", { exact: true }).evaluate(
        (field: HTMLInputElement, [name, size]: [string, number]) => {
          const dt = new DataTransfer();
          dt.items.add(new File([new Uint8Array(size)], name));
          field.files = dt.files;
          field.dispatchEvent(new Event("change", { bubbles: true }));
        },
        [filename, size] as [string, number],
      );
      await expect(
        page.getByText(message, { exact: false }).first(),
      ).toBeVisible();
    }
    expect(uploads).toEqual([]);
    expect(await doc.read()).toEqual(before);
  } finally {
    await doc.remove();
  }
});

test("上传完成前切换到只读不会写入视频，清理暂存的附件", async ({
  page,
  request,
}) => {
  const doc = await setup(page, request);
  let release!: () => void;
  const hold = new Promise<void>((resolve) => {
    release = resolve;
  });
  try {
    const before = await doc.read();
    const path = new URL(doc.url).pathname + "/assets";
    let assetId = "";
    await page.route("**" + path, async (route) => {
      if (route.request().method() !== "POST") return route.continue();
      const response = await route.fetch();
      expect(response.ok()).toBeTruthy();
      assetId = (await response.json()).assetId;
      await hold;
      await route.fulfill({ response });
    });
    await page.getByRole("tab", { name: "插入", exact: true }).click();
    const picker = page.waitForEvent("filechooser");
    await page.getByRole("button", { name: "视频", exact: true }).click();
    await (await picker).setFiles(media);
    await expect.poll(() => assetId).toBeTruthy();
    await page.getByRole("tab", { name: "审阅", exact: true }).click();
    await page.getByRole("button", { name: "限制编辑", exact: true }).click();
    await page
      .getByRole("dialog", { name: "限制编辑" })
      .getByRole("button", { name: "仅本窗口只读" })
      .click();
    await page.getByRole("tab", { name: "插入", exact: true }).click();
    await expect(
      page.getByRole("button", { name: "视频", exact: true }),
    ).toBeDisabled();
    const deleted = page.waitForResponse(
      (r) =>
        r.request().method() === "DELETE" &&
        new URL(r.url()).pathname === path + "/" + assetId,
    );
    release();
    expect((await deleted).ok()).toBeTruthy();
    await expect(page.locator(".block-attachment")).toHaveCount(0);
    expect(await doc.read()).toEqual(before);
    expect((await request.get(doc.url + "/assets/" + assetId)).status()).toBe(
      404,
    );
  } finally {
    release();
    await doc.remove();
  }
});
