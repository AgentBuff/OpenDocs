import { expect, test, type Page } from "@playwright/test";
import { sheetSession, sheetHeaders } from "../support/sheetIdentity.js";

const root = "http://127.0.0.1:8788/api/artifacts";

test("六位指定编辑者在同一版本同时提交，各自只看到本行，全部内容仅保存一次", async ({ browser, request }) => {
  test.skip(!process.env.SHEET_TEST_KEY, "需要独立的 Core 测试身份");
  const { id } = await (await request.post(root, { data: { kind: "spreadsheet", title: "多人分行填写" } })).json();
  const url = root + "/" + id;
  const assignments = Array.from({ length: 6 }, (_, row) => ({ row, userId: "roster-worker-" + row }));
  const pages: Page[] = [];
  let release!: () => void;
  const gate = new Promise<void>(resolve => { release = resolve; });
  const transactionIds = assignments.map(() => new Set<string>());
  try {
    for (const {userId} of assignments) {
      expect((await request.put(url + "/collaborators/" + userId, { data: { role: "editor" } })).status()).toBe(204);
    }
    const policy = await request.patch(url + "/spreadsheet-protections", { data: {
      sheetId: "sheet-1", column: 0, wholeRow: true, enabled: true, expectedVersion: 0, expectedRevision: 1, assignments
    } });
    expect(policy.status()).toBe(200);
    await Promise.all(assignments.map(async ({userId, row}) => {
      const page = await browser.newPage(sheetSession(userId));
      pages[row] = page;
      await page.goto("/?doc=" + id);
      await page.locator('[data-cell="' + row + ':0"]').dblclick();
      await page.locator(".ss-grid__editor").fill("记录-" + row);
      await page.route("**/artifacts/" + id + "/transactions", async route => {
        transactionIds[row].add(route.request().postDataJSON().transactionId);
        await gate;
        await route.continue();
      });
    }));
    await Promise.all(pages.map(page => page.locator(".ss-grid__editor").press("Enter")));
    await expect.poll(() => transactionIds.filter(ids => ids.size > 0).length).toBe(pages.length);
    expect((await (await request.get(url)).json()).version).toBe(1);
    release();
    await expect.poll(async () => (await (await request.get(url)).json()).version, { timeout: 15000 }).toBe(pages.length + 1);
    const snapshot = async (user?: string) => {
      const result = await request.get(url + "/snapshot", user ? { headers: sheetHeaders(user) } : {});
      expect(result.ok()).toBeTruthy();
      return (await result.json()).artifact.payload.data.sheets[0].cells;
    };
    expect(await snapshot()).toHaveLength(pages.length);
    for (const {row,userId} of assignments) {
      expect(transactionIds[row].size).toBe(1);
      expect(await snapshot(userId)).toMatchObject([{ row, column: 0, value: "记录-" + row }]);
      await expect(pages[row].locator('[data-cell="' + row + ':0"]')).toHaveText("记录-" + row);
    }
  } finally {
    release();
    await Promise.all(pages.map(page => page.close()));
    await request.delete(url);
  }
});

for (const count of [24, 48]) test(`${count} 个账号同时订阅权限，改派及收回名单均收到新版本，事件不含行号和其他人的账号`, async ({request}, info) => {
  test.skip(!process.env.SHEET_TEST_KEY, "需要独立的 Core 测试身份");
  const { id } = await (await request.post(root, { data: { kind: "spreadsheet", title: "名单变更通知" } })).json();
  const url = root + "/" + id;
  const people = Array.from({length: count}, (_,row) => ({row, userId:"roster-worker-"+row}));
  const stop = new AbortController();
  const signal = AbortSignal.any([stop.signal, AbortSignal.timeout(30000)]);
  const patch = async (version: number, assignments: typeof people) => {
    const reply = await request.patch(url+"/spreadsheet-protections", {data:{
      expectedRevision:1, expectedVersion:version, sheetId:"sheet-1", column:0, wholeRow:true, enabled:true, assignments
    }});
    expect(reply.status(),await reply.text()).toBe(200);
  };
  try {
    await patch(0,[]);
    const readers = await Promise.all(people.map(async ({userId}) => {
      expect((await request.put(url+"/collaborators/"+userId,{data:{role:"editor"}})).status()).toBe(204);
      const headers=sheetHeaders(userId);
      const response=await fetch(url+"/event-stream?sinceRevision=1",{headers,signal});
      expect(response.status).toBe(200);
      const reader=response.body!.pipeThrough(new TextDecoderStream()).getReader();
      let buffer="";
      return async (version:number,expectedRows:number[]) => {
        while (true) {
          if (!buffer.includes("\n\n")) {
            const frame=await reader.read();
            if (frame.done) throw new Error("unexpected end of access stream");
            buffer+=frame.value;
            continue;
          }
          const end=buffer.indexOf("\n\n");
          const frame=buffer.slice(0,end);
          buffer=buffer.slice(end+2);
          if (!frame.includes("event: spreadsheet-access")) continue;
          const data=JSON.parse(frame.split("\n").find(line=>line.startsWith("data: "))!.slice(6));
          expect(data).toEqual({artifactId:id,protectionVersion:version,securityVersion:0,role:"editor"});
          const policy=await (await request.get(url+"/spreadsheet-protections",{headers})).json();
          expect(policy.version).toBe(version);
          expect(policy.privateColumns[0].assignedRows).toEqual(expectedRows);
          expect(JSON.stringify(policy)).not.toContain("roster-worker-");
          break;
        }
      };
    }));
    await Promise.all(readers.map(read=>read(1,[])));
    const elapsed: number[]=[];
    for (const [i, assignments] of [people,people.map(p=>({...p,row:(p.row+1)%people.length})),[]].entries()) {
      await patch(i+1,assignments);
      const start=Date.now();
      await Promise.all(readers.map((read,row)=>read(i+2,assignments[row]?[assignments[row].row]:[])));
      elapsed.push(Date.now()-start);
    }
    await info.attach("access-updates.json",{body:JSON.stringify({clients:people.length,allConfirmedMs:elapsed}),contentType:"application/json"});
    console.log(count, "clients confirmed access updates (ms)",elapsed);
    expect((await (await request.get(url)).json()).version).toBe(1);
  } finally {
    stop.abort();
    await request.delete(url);
  }
});
