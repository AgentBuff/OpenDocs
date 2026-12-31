import { expect } from "@playwright/test";
import { strFromU8, unzipSync } from "fflate";
import { sheetHeaders, sheetSession } from "../support/sheetIdentity.js";
import { test } from "./ribbon-fixture.js";

test("名单成员粘贴长号后按授权显示真实尾号，自己的 Excel 无他人内容，所有者导出后严格重导逐位一致", async ({ sheet, browser, request, baseURL }) => {
  const root = "http://127.0.0.1:8788/api/artifacts/";
  const url = root + sheet.id;
  const people = [
    { userId: "writer", row: 1, values: ["00031", "123456789012345678", "13800001111", 42, 7.5] },
    { userId: "second", row: 2, values: ["00032", "000000000000004069", "13800002222", 10, 0.5] },
  ];
  const policy = { sheetId: "sheet-1", wholeRow: true, column: 0, publicHeader: true, enabled: true };
  for (const {userId} of people) {
    expect((await request.put(url + "/collaborators/" + userId, { data: { role: "editor" } })).ok()).toBe(true);
  }
  const protect = async (data: object) => {
    const res = await request.patch(url + "/spreadsheet-protections", {data: {...policy,...data}});
    expect(res.status(), await res.text()).toBe(200);
  };
  await protect({expectedRevision: 1, expectedVersion: 0, assignments: people.map(({userId,row})=>({userId,row}))});
  const peers = await Promise.all(people.map(p => browser.newPage(sheetSession(p.userId))));
  const formula = (row: number) => "=SUM(D" + (row+1) + ":E" + (row+1) + ")";
  const grid = (i:number,r:number,c:number) => peers[i].locator('[data-cell="' + r + ':' + c + '"]');
  const exports: string[] = [];
  try {
    for (const [i, person] of people.entries()) {
      const peer = peers[i];
      await peer.context().grantPermissions(["clipboard-read","clipboard-write"], {origin:baseURL});
      await peer.goto("/?doc=" + sheet.id);
      await grid(i,person.row,0).click();
      await peer.evaluate(text=>navigator.clipboard.writeText(text),[...person.values,formula(person.row)].join("\t"));
      await peer.keyboard.press("Control+V");
      await expect(grid(i,person.row,5)).toHaveText(i===0 ? "49.5" : "10.5");
      await expect.poll(async () => (await sheet.read()).revision).toBe(2+i);
      await expect(grid(i,people[1-i].row,1)).toHaveText("");
    }
    await protect({expectedRevision:3,expectedVersion:1,maskRules:[{column:1,kind:"identity"},{column:2,kind:"mobile"}]});
    for (const [i, person] of people.entries()) {
      const other = people[1-i];
      for (const c of [1,2]) {
        await expect(grid(i,other.row,c)).toHaveText("•••• " + String(other.values[c]).slice(-4));
        await expect(grid(i,other.row,c)).toHaveAttribute("data-access","hidden");
      }
      const file = await request.get(url + "/export/xlsx", {headers:sheetHeaders(person.userId)});
      expect(file.status()).toBe(200);
      const xml = Object.entries(unzipSync(await file.body())).filter(([name])=>name.endsWith(".xml"))
        .map(([,bytes])=>strFromU8(bytes)).join("\n");
      for (const n of [0,1,2]) {
        expect(xml).toContain(person.values[n]);
        expect(xml).not.toContain(other.values[n]);
      }
      expect(xml).not.toContain(formula(other.row).slice(1));
      expect(xml).not.toContain("••••");
    }
    const book = await request.get(url + "/export/xlsx");
    expect(book.status()).toBe(200);
    const imported = await request.post(root + "import",{multipart:{mode:"strict",file:{
      name:"合成填报.xlsx",mimeType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",buffer:await book.body(),
    }}});
    expect(imported.ok(),await imported.text()).toBe(true);
    const {id} = await imported.json();
    exports.push(id);
    const snapshot = await request.get(root + id + "/snapshot");
    expect(snapshot.status()).toBe(200);
    const cells = (await snapshot.json()).artifact.payload.data.sheets[0].cells;
    expect(cells.map((c:{value?:unknown;formula?:string})=>c.formula ?? c.value))
      .toEqual(people.flatMap(p=>[...p.values,formula(p.row)]));
  } finally {
    await Promise.all(peers.map(p=>p.close()));
    for (const id of exports) await request.delete(root+id);
  }
});
