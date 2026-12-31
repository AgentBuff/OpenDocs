import { describe, it, expect } from "vitest";
import { mentionQuery } from "../src/spreadsheet/sheetMentions.js";

describe("sheet mention token", () => {
  it("only reads the token at the caret, preserving the rest of the sentence", () => {
    expect(mentionQuery("@",1,true)).toEqual({query:"",start:1,end:1});
    expect(mentionQuery("请 @林安，核对",5,true)).toEqual({query:"林安",start:3,end:5});
    expect(mentionQuery("💬 @甲 @bob",10,true)).toEqual({query:"bob",start:7,end:10});
    expect(mentionQuery("=@name",6,false)).toEqual({query:"name",start:2,end:6});
  });
  it("leaves formulas, email addresses and partial account names alone", () => {
    for (const s of ["   =@abc", "name@example", "@@bob", "@abc,", "@abc。", "a @b ", "@"+ "a".repeat(129)]) {
      expect(mentionQuery(s,s.length,true),s).toBeUndefined();
    }
    expect(mentionQuery("@bob1",4,true)).toBeUndefined();
  });
});
