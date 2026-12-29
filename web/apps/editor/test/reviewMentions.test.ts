import { expect, it } from "vitest";
import { extractMentions } from "../src/reviews/mentions.js";

it("批注提及去重，忽略邮件地址和过长账号，不截断成其他收件人", () => {
  expect(extractMentions("请 @dev-user，联系 @team.alpha 和 @li_1 @dev-user test@example.com")).toEqual(["dev-user","team.alpha","li_1"]);
  expect(extractMentions("@" + "x".repeat(129))).toEqual([]);
  expect(extractMentions(Array.from({ length: 33 }, (_, i) => "@user" + i).join(" "))).toHaveLength(32);
});
