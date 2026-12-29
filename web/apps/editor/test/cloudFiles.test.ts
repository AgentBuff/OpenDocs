import { expect, it } from "vitest";
import { weiyunShare } from "../src/runtime/cloudFiles.js";
it("only retains a Weiyun HTTPS share path with no credentials, access codes or redirect fields", () => {
  const clean = "https://share.weiyun.com/Ab_123-c";
  expect(weiyunShare(" " + clean + " ")).toBe(clean);
  for (const invalid of [
    "http://share.weiyun.com/ABC",
    "https://share.weiyun.com@other.example/a",
    "https://login.weiyun.com/ABC",
    "https://share.weiyun.com/",
    "https://share.weiyun.com/../a",
    clean + "?code=123",
    clean + "#x",
    clean + "/%2e",
    clean + " 提取码 123",
  ])
    expect(weiyunShare(invalid)).toBeNull();
});
