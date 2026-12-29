import { expect, it, vi } from "vitest";
import { mentionCandidates } from "../src/reviews/ReviewCommentInput.js";

const directory = vi.hoisted(() => vi.fn());
vi.mock("../src/api.js", () => ({ api: {
  documentCollaborators: async () => [{ userId: "direct" }],
  sharingDirectory: directory,
} }));

it("提及按父部门授权显示下属成员，撤权后保留个人直授，非所有者不查询目录", async () => {
  const child = { id: "child", parentId: "parent", name: "产品", role: null };
  const members = ["direct", "inherited"].map(userId => ({ userId, displayName: "林安", departmentId: "child" }));
  const tree = (role: string | null) => ({
    members: [...members, { userId: "unrelated", displayName: "林安", departmentId: null }],
    departments: [child, { id: "parent", name: "总部", role }],
  });
  directory.mockResolvedValueOnce(tree("viewer")).mockResolvedValueOnce(tree(null));
  expect(await mentionCandidates("doc", false)).toEqual([{ id: "direct", name: "direct" }]);
  expect(directory).not.toHaveBeenCalled();
  expect(await mentionCandidates("doc", true)).toEqual([
    { id: "direct", name: "林安", department: "产品" },
    { id: "inherited", name: "林安", department: "产品" },
  ]);
  expect((await mentionCandidates("doc", true)).map(person => person.id)).toEqual(["direct"]);
});
