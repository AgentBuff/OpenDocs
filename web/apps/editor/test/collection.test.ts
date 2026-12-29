import { describe, expect, it } from "vitest";
import { blank, initial, mediaProblem, questionBank, parseDraft, parseLink, parseManagement, problem, templates, visibleAnswers, type Management } from "../src/collection/model.js";

describe("collection contracts", () => {
  it("validates both open and submitted links without letting active content through", () => {
    const form = initial("收集");
    const link = { status:"open" as const, version:3, form, deadline:null };
    const good = { label:"说明", href:"https://example.org/guide" };
    form.questions[0].document = {label:"资料",href:"?doc=ref-01&shared=1"};
    form.questions[0].link = good;
    form.closingLink = good;
    expect(parseLink(link)).toBe(link);
    for (const href of ["javascript:alert(1)","//example.org","https://user:pass@example.org","data:text/html,invalid"]) {
      const bad = { href, label:"说明" };
      expect(() => parseLink({status:"submitted", closing:"谢谢",closingLink:bad})).toThrow();
      expect(() => parseLink({...link,form:{...form,closingLink:bad}})).toThrow();
    }
    form.questions[0].document.href = "?doc=ref&fill=other";
    expect(() => parseLink(link)).toThrow();
    expect(() => parseLink({status:"submitted", closing:"谢谢",closingImage:{src:"https://example.org/track",alt:""}})).toThrow();
    expect(() => parseLink({status:"submitted", closing:"谢谢",closingImage:{src:"data:image/svg+xml;base64,PHN2Zy8+",alt:""}})).toThrow();
  });

  it("checks the cumulative picture budget across all parts of the form", () => {
    const picture = { alt:"", src:"data:image/jpeg;base64," + "A".repeat(512 * 1024) };
    const form = initial("图片");
    form.cover = picture;
    form.closingImage = picture;
    expect(mediaProblem(form)).toBe("");
    form.questions[0].image = picture;
    expect(mediaProblem(form)).toContain("1 MiB");
  });

  it("validates contact entries, dropdown and rating choices in the bank", () => {
    const form = initial("反馈", questionBank().filter(q => ["phone","email","dropdown","rating"].includes(q.kind)));
    const input = [["+86 138-0000-0000"],["guest+1@example.org"],["下午"],["4"]];
    expect(problem(form,input)).toBe("");
    for (const [i, invalid] of ["abc 1234567","test..user@example.org","午夜","6"].entries()) {
      expect(problem(form,input.map((v,j) => i===j ? [invalid] : v))).toContain("第 "+(i+1)+" 题");
    }
    form.questions[3].options[4] = "6";
    expect(() => parseLink({status:"open",version:2,deadline:null,form})).toThrow();
  });

  it("rejects invalid receipt lists and misaligned revision bodies", () => {
    const open = {status:"open" as const,version:1,form:initial("报名"),deadline:null};
    const draft = {...open,revision:1,answers:[["小董"]]};
    expect(parseDraft(draft)).toBe(draft);
    expect(() => parseDraft({...draft, revision:0})).toThrow();
    expect(() => parseDraft({...draft, answers:[]})).toThrow();
    expect(() => parseLink({...open,mine:[{id:"../file",updatedAt:"2026-01-01"}]})).toThrow();
    expect(() => parseLink({...open,mine:[{id:"a".repeat(32),updatedAt:"invalid"}]})).toThrow();
  });

  it("clears a chain of hidden questions before validating required answers", () => {
    const form = initial("接龙", [
      blank("A", "single", ["Y","N"]),
      { ...blank("B","multiple",["1","2"]), condition: { index: 0, value: "Y" } },
      { ...blank("C"), condition: { index: 1, value: "2" } },
    ]);
    const values = [["N"],["2"],["previous"]];
    expect(visibleAnswers(form,values)).toEqual({ visible:[true,false,false], answers:[["N"],[],[]] });
    expect(problem(form,values)).toBe("");
    expect(problem(form,[["Y"],["2"],["   "]])).toContain("第 3 题");
  });

  it("uses the same multi-select limit for preview and responses", () => {
    const form = templates()[0];
    expect(problem(form,[["陈"],["参加"],["上午场","下午场","晚间场"]])).toContain("1 至 2");
    expect(problem(form,[["陈"],["参加"],["上午场","下午场"]])).toBe("");
  });

  it("rejects forward dependencies, unrecognized field types and malformed links", () => {
    const form = templates()[0];
    const link = { status:"open" as const, version:2, form, deadline:null };
    expect(parseLink(link)).toBe(link);
    expect(() => parseLink({ ...link, deadline: "not-a-date" })).toThrow();
    form.questions[2].condition = { index:2, value:"参加" };
    expect(() => parseLink(link)).toThrow();
    form.questions[2].condition = null;
    Object.assign(form.questions[0], { kind:"unexpected" });
    expect(() => parseLink(link)).toThrow();
  });

  it("rejects misaligned question counts and malformed access metadata", () => {
    const page: Management = { revision:4,sources:[],current:{
      id:"invitation",version:2,sheetId:"results",sheetName:"收集结果",count:1,
      form:initial("测试"),access:{ published:true,allowed:[],once:true,deadline:null },
      statistics:[{answered:1,counts:[]}],
    }};
    expect(parseManagement(page)).toBe(page);
    const current = page.current!;
    expect(() => parseManagement({...page,current:{...current,statistics:[]}})).toThrow();
    expect(() => parseManagement({...page,current:{...current,access:{...current.access,allowed: [1] as unknown as string[]}}})).toThrow();
  });
});

it("多选跳页按选项次序，清空隐藏答案后再算后续条件", () => {
  const form = initial("报名",[
    {...blank("报名","multiple",["线上","现场"]),jumps:[{value:"现场",index:1},{value:"线上",index:2}]},
    {...blank("城市","single",["北京","杭州"]), pageStart:true},
    {...blank("确认"),pageStart:true},
    {...blank("会场"),condition:{index:1,value:"北京"}},
  ]);
  const link = {status:"open" as const,version:1,form,deadline:null};
  expect(parseLink(link)).toEqual(link);
  const raw = [["现场","线上"],["北京"],[],["东区"]];
  expect(visibleAnswers(form,raw)).toEqual({
    answers:[["现场","线上"],[],[],[]], visible:[true,false,true,false]
  });
  expect(problem(form,raw,1)).toBe("");
  expect(problem(form,raw)).toContain("第 3 题");
  form.questions[1].pageStart=false;
  expect(()=>parseLink(link)).toThrow();
  form.questions[0].jumps=[{value:"现场",index:0}];
  expect(()=>parseLink(link)).toThrow();
});
