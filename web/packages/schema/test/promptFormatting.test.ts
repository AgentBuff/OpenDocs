import { expect, it } from "vitest";
import { parsePromptRuns } from "../src/artifact.js";

const raw = {controlKind:"prompt",value:"月🙂",promptRunsV1:[
  {start:0,end:1,style:{bold:true,fontFamily:"宋体"}},
  {start:1,end:2,style:{fontSize:16}},
]};

it("控件样式只覆盖输入内容，保留原始标量边界", () => {
  expect(parsePromptRuns(raw)).toEqual(raw.promptRunsV1);
  expect(parsePromptRuns({value:"旧控件"})).toEqual([]);
});

it("不接受格式字段中的链接、额外数据、空洞、非法字体或非格式控件", () => {
  for (const style of [{link:"x"}, {bold:"false"}, {fontFamily:"bad;font"}, {fontSize:150}, {fontFamily:null}]) {
    expect(() => parsePromptRuns({...raw,promptRunsV1:[{start:0,end:2,style}]})).toThrow();
  }
  expect(() => parsePromptRuns({...raw,controlKind:"date"})).toThrow();
  expect(() => parsePromptRuns({...raw,promptRunsV1:[{start:1,end:2,style:{}}]})).toThrow();
  expect(() => parsePromptRuns({...raw,promptRunsV1:[{start:0,end:2,style:{},other:true}]})).toThrow();
});
