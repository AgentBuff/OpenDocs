import { expect, it } from "vitest";
import { patchPaper, pageSetupCommands } from "../src/runtime/pageSetupDraft.js";

const setup = { width: 600, height: 800, marginTop: 72, marginBottom: 72, marginLeft: 72, marginRight: 72 };
const draft = { revision: 4, sections: {} };
const section = { id: "first", startBlockId: "a", header: null, footer: null, pageNumbering: null, pageSetup: null };

it("全局和分节草稿按修改次序逐字段合并，继承整篇的节无需改写", () => {
  const sections = [section, { ...section, id: "second", startBlockId: "b", pageSetup: {...setup,width:400} }];
  let next = patchPaper(draft, 1, { marginRight: 54, marginLeft: 36 });
  next = patchPaper(next, -1, { marginRight: 100, marginTop: 60 });
  next = patchPaper(next, 1, { marginTop: 80 });
  expect(pageSetupCommands(next, setup, sections, "a", 4)).toEqual([
    {type:"setPageSetup", pageSetup:{...setup,marginRight:100,marginTop:60}},
    {type:"upsertSection", index:1, section:{...sections[1], pageSetup:{...setup,width:400,marginLeft:36,marginRight:100,marginTop:80}}},
  ]);
  expect(sections[1].pageSetup?.marginRight).toBe(72);
});

it("过期版本或某节放不下整篇页边距时拒绝生成整批命令", () => {
  const next = patchPaper(draft,-1,{marginRight:180});
  expect(() => pageSetupCommands(next, setup,[section],"a",5)).toThrow("新版本");
  const narrow = { ...section, pageSetup: {...setup,width:200} };
  expect(() => pageSetupCommands(next,setup,[narrow],"a",4)).toThrow("页边距");
});
