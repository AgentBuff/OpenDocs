import { describe, expect, it } from "vitest";
import { frameMoveCommands } from "../src/interaction/frameMove.js";

const section = (id: string, startBlockId: string) => ({
  id, startBlockId, pageSetup: null, header: null, footer: null, pageNumbering: null,
});
const source = (root: string[], second: string) => ({
  root, pageSemantics: {sections:[section("first",root[0]!),section("last",second)],footnotes:[],endnotes:[]},
});
describe("移动跨节文本框", () => {
  it("紧邻分节符时只更新第二节起点", () => {
    expect(frameMoveCommands(source(["a","box","b"],"b"),"box","b",false)).toEqual([
      { type:"upsertSection", index:1, section:section("last","box") },
    ]);
  });
  it("同时更换两节的起点，不改变原模型", () => {
    const model=source(["a","box","b"],"box");
    expect(frameMoveCommands(model,"box","a",false)).toEqual([
      { type:"moveBlock", blockId:"box", parentId:null, index:0 },
      { type:"upsertSection", index:1, section:section("last","b") },
      { type:"upsertSection", index:0, section:section("first","box") },
    ]);
    expect(model).toEqual(source(["a","box","b"],"box"));
  });
  it("拒绝搬空整节，忽略过期目标", () => {
    expect(frameMoveCommands(source(["box","b"],"b"),"box","b",true)).toBeNull();
    expect(frameMoveCommands(source(["a","box"],"box"),"box","a",false)).toBeNull();
    expect(frameMoveCommands(source(["a","box","b"],"b"),"box","gone",false)).toEqual([]);
  });
});
