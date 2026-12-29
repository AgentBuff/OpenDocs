import { expect, it } from "vitest";
import { ruledTable, type Rule } from "../src/pdf/ruledTable.js";

const horizontal = (position: number, from = 0, to = 100): Rule => ({vertical: false, position, from, to});
const vertical = (position: number, from = 0, to = 60): Rule => ({vertical: true, position, from, to});
const frame = [horizontal(0), horizontal(60), vertical(0), vertical(100)];
const text = (x: number, y: number, text: string) => ({x,y,text,size:8,width:18});
const cells = [text(10,13,"Item"), text(10,40,"Tea"), text(10,51,"green"),text(60,40,"12")];

it("retains row offsets, multiline values and rectangular merged headers", () => {
  const rules = [...frame, horizontal(30,0,50), horizontal(30,50.1), vertical(50,30)];
  const grid = ruledTable(rules, [text(0,-6,"Heading"),...cells,text(0,100,"Notes")]);
  expect(grid?.rows).toEqual([["Heading"],["Item",undefined],["Tea\ngreen","12"],["Notes"]]);
  expect(grid?.merges).toEqual([{top:1,bottom:1,left:0,right:1}]);
});

it("declines partial strokes, L-shaped joins, open outlines and text crossing a divider", () => {
  expect(ruledTable([...frame, horizontal(30), vertical(50, 10)],cells)).toBeUndefined();
  expect(ruledTable([...frame,horizontal(30,50),vertical(50,30)],cells)).toBeUndefined();
  expect(ruledTable([...frame.slice(1),horizontal(0,5),horizontal(30),vertical(50)],cells)).toBeUndefined();
  expect(ruledTable([...frame,horizontal(30),vertical(50)],[...cells,text(43,10,"wide")])).toBeUndefined();
});

it("keeps sparse cells and does not invent merged areas in a complete grid", () => {
  const grid = ruledTable([...frame, horizontal(30),vertical(50)],cells);
  expect(grid?.merges).toEqual([]);
  expect(grid?.rows[0]).toEqual(["Item",undefined]);
});

const shifted = (dx: number, dy: number) => [...frame,horizontal(30),vertical(50,30)].map(r => ({
  ...r, position:r.position + (r.vertical ? dx : dy), from:r.from+(r.vertical ? dy : dx),to:r.to+(r.vertical ? dy : dx),
}));
const data = (dx: number, dy: number, label: string) => [
  text(dx+10,dy+14,label),text(dx+5,dy+46,"0017"),text(dx+54,dy+46,"=2+3"),
];

it("keeps independent merged cells in adjacent and stacked grids, with intervening text exactly once", () => {
  const layout = ruledTable([...shifted(0,0),...shifted(120,0),...shifted(0,100),horizontal(180)],
    [...data(0,0,"Left"), ...data(120,0,"Right"), text(10,85,"Middle"),...data(0,100,"Last"),text(5,175,"End")]);
  expect(layout?.rows).toEqual([
    ["Left",undefined,undefined,"Right",undefined], ["0017","=2+3",undefined,"0017","=2+3"],
    ["Middle"], ["Last",undefined],["0017","=2+3"], ["End"],
  ]);
  expect(layout?.merges).toEqual([
    {top:0,left:0,bottom:0,right:1}, {top:0,left:3,bottom:0,right:4}, {top:3,left:0,bottom:3,right:1},
  ]);
});

it("keeps valid tables editable while treating an ambiguous region as ordinary text", () => {
  const layout = ruledTable([...shifted(0,0),...shifted(0,100),vertical(25,112,125)],
    [...data(0,0,"First"), ...data(0,100,"Second")]);
  expect(layout?.merges).toEqual([{top:0,left:0,bottom:0,right:1}]);
  expect(layout?.rows.flat().filter(Boolean)).toEqual(["First","0017","=2+3","Second","0017","=2+3"]);
});

it("places rotated labels using their full baseline, even when the nominal width exceeds the column", () => {
  const rules = [...frame, horizontal(30), vertical(50)];
  const down = {...text(39,4,"Down"),turn:1 as const,width:21};
  const up = {...text(90,56,"Up"),turn:3 as const,width:22};
  const items = [down, up, {...text(88,12,"Back"),turn:2 as const},text(8,46,"Plain")];
  expect(ruledTable(rules,items)?.rows).toEqual([["Down","Back"],["Plain","Up"]]);
  expect(ruledTable(rules,[...items,{...down,width:51}])).toBeUndefined();
});
