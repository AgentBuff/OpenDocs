import {expect,it} from "vitest";
import type {DocumentModel} from "@open-office/schema/artifact";
import {shapeGroups} from "../src/interaction/shapeGroups.js";

function model(root=["a","b","p","q"],starts=["a"]) {
  return {
    root,
    pageSemantics:{sections:starts.map(id=>({id:"s-"+id,startBlockId:id}))},
    blocks:root.map(id=>({id,data:["p","q"].includes(id) ? {type:"none"} : {
      type:"extension",data:{typeId:"oo.shape",raw:{groupMembers:["a","b"],shapeKind:"rectangle",label:id}}
    }})),
  } as unknown as DocumentModel;
}

it("keeps members ordered in both directions and moves a section boundary once",()=>{
  const down=shapeGroups(model());
  expect(down.adjacent("a",1)).toBe("p");
  expect(down.move("b",{},{id:"q",after:true})).toMatchObject([
    {type:"moveBlock",blockId:"a",index:3},{type:"moveBlock",blockId:"b",index:3},
    {type:"upsertSection",section:{startBlockId:"p"}},
  ]);
  const up=shapeGroups(model(["p","q","a","b"],["p"]));
  expect(up.move("a",{},{id:"p",after:false})).toMatchObject([
    {type:"moveBlock",blockId:"a",index:0},{type:"moveBlock",blockId:"b",index:1},
    {type:"upsertSection",section:{startBlockId:"a"}},
  ]);
  expect(up.group("b",true)).toHaveLength(2);
  expect(JSON.stringify(up.group("a",true))).not.toContain("groupMembers");
});

it("will not absorb copied, separated or cross-section members",()=>{
  const other=shapeGroups(model(["a","b","copy","q"],["a","q"]));
  expect(other.members("copy")).toEqual(["copy"]);
  expect(()=>other.move("a",{},{id:"q",after:true})).toThrow("拆组");
  expect(shapeGroups(model(["a","p","b"])).members("a")).toEqual(["a"]);
  expect(shapeGroups(model(["a","b"],["a","b"])).group("a",false)).toEqual([]);
});

it("allows explicit web actions only, without credentials or active schemes", async () => {
  const {shapeActionUrl} = await import("../src/blocks/shapes/shapeView.js");
  expect(shapeActionUrl("https://example.org/guide")).toBe("https://example.org/guide");
  for(const value of ["javascript:void(0)", "data:text/plain,hi", "//example.org", "https://user@example.org", "https://exa mple.org", {}, null]) {
    expect(shapeActionUrl(value)).toBe("");
  }
});
