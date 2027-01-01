import { expect, test } from "@playwright/test";
import { readArtifactRevision } from "../support/fixtures.js";

test("Studio 请求保存时等待公式栏失焦提交，收到实际落库版本后才回执", async ({page, request}) => {
  const root = "http://127.0.0.1:8788/api/artifacts";
  const {id} = await (await request.post(root, {data:{kind:"spreadsheet", title:"公式栏同步"}})).json();
  try {
    // Use a local parent and a real editor frame. Only the parent forwards
    // Office requests to the isolated test service. No Studio account needed.
    await page.route("**/studio-flush-host", route => route.fulfill({contentType:"text/html", body:"<!doctype html><body></body>"}));
    await page.goto("./studio-flush-host");
    await page.evaluate(id => {
      const frame = document.createElement("iframe");
      frame.width = "1120";
      frame.height = "760";
      const {port1, port2} = new MessageChannel();
      window.addEventListener("message", event => {
        if (event.source === frame.contentWindow && event.origin === location.origin && event.data?.type === "docs.ready")
          frame.contentWindow!.postMessage({type:"studio.open", id, title:"公式栏同步", format:"xlsx"}, location.origin, [port2]);
      });
      port1.onmessage = async ({data, ports}) => {
        if (data.type !== "request") return;
        const headers = new Headers();
        if (data.contentType) headers.set("content-type", data.contentType);
        if (data.match) headers.set("if-match", data.match);
        if (data.transaction) headers.set("x-transaction-id", data.transaction);
        const path = data.path === "/capabilities" ? data.path : "/artifacts/" + id + data.path;
        const res = await fetch("./api" + path, {method:data.method, headers, body:data.body});
        ports[0].postMessage({status:res.status, bytes:await res.arrayBuffer(), contentType:res.headers.get("content-type")});
        ports[0].close();
      };
      Object.assign(window, {flushSheet: () => new Promise(resolve => {
        const reply = new MessageChannel();
        reply.port1.onmessage = e => { resolve(e.data); reply.port1.close(); };
        port1.postMessage({type:"flush"}, [reply.port2]);
      })});
      frame.src = "./?studio=1";
      document.body.append(frame);
    },id);
    const frame = page.frameLocator("iframe");
    const cell = frame.locator('[data-cell="1:1"]');
    await cell.click();
    const bar = frame.getByRole("textbox", {name:"公式栏"});
    await bar.fill("=40+2");
    await expect(bar).toBeFocused();
    const flush = () => page.evaluate(() => (window as Window & {flushSheet(): Promise<unknown>}).flushSheet());
    expect(await flush()).toEqual({revision:2});
    await expect(cell).toHaveText("42");
    expect(await flush()).toEqual({revision:2});
    expect(await readArtifactRevision(request,id)).toBe(2);

    // A rejected edit must not acknowledge the already saved version.
    let denied = 0;
    await page.route("**/api/artifacts/" + id + "/transactions", async route => {
      denied++;
      await route.fulfill({status:403, json:{code:"forbidden", message:"已撤销编辑权限"}});
    });
    await cell.click();
    await bar.fill("=40+3");
    const reply = await flush();
    expect(reply).toMatchObject({error:expect.any(String)});
    expect(reply).not.toHaveProperty("revision");
    expect(denied).toBe(1);
    expect(await readArtifactRevision(request,id)).toBe(2);
  } finally {
    await request.delete(root + "/" + id);
  }
});
