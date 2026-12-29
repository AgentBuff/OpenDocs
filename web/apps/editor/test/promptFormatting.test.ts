import { expect, it } from "vitest";
import { editPrompt, formatPrompt } from "../src/blocks/extension/promptFormatting.js";

const source = [{start:0,end:1,style:{bold:true}},{start:1,end:3,style:{italic:true}}];
it("在相同字符之间键入时以光标位置决定继承的样式", () => {
  expect(editPrompt("甲甲甲","甲甲甲甲",source,2)).toEqual([
    {start:0,end:2,style:{bold:true}},{start:2,end:4,style:{italic:true}},
  ]);
  expect(editPrompt("甲甲甲","甲甲甲甲",source,4)).toEqual([
    {start:0,end:1,style:{bold:true}},{start:1,end:4,style:{italic:true}},
  ]);
});
it("控件内删除和清除格式不破坏两端的字形", () => {
  expect(editPrompt("甲🙂乙","甲乙",source,1)).toEqual([
    source[0], {start:1,end:2,style:{italic:true}},
  ]);
  const result = formatPrompt("甲🙂乙",source,{start:1,end:2},{bold:true});
  expect(result[1]).toEqual({start:1,end:2,style:{bold:true,italic:true}});
  expect(formatPrompt("甲🙂乙",result,{start:0,end:3},null)).toEqual([]);
});
