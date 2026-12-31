import { describe, it, expect } from "vitest";
import { readPrivacyHints } from "../src/spreadsheet/usePrivacyHints.js";

describe("脱敏尾号边界", () => {
  it("只读入请求行的四位尾号，保留前导零", () => {
    expect([...readPrivacyHints([{ row: 3, column: 1, suffix: "002X" }, { row: 3, column: 2, suffix: "0123" }], [3])])
      .toEqual([["3:1", "002X"], ["3:2", "0123"]]);
  });
  it("拒绝完整号码、越界、重复和未请求的行", () => {
    const hint = { row: 3, column: 1, suffix: "0123" };
    for (const input of [null, [hint, hint], [{ ...hint, column: 16384 }], [{ ...hint, row: 4 }],
      ...["13800000001", "1234 ", "abcX", "123", "12X3", 1234, null].map(suffix => [{ ...hint, suffix }])]) {
      expect(() => readPrivacyHints(input, [3])).toThrow();
    }
  });
});
