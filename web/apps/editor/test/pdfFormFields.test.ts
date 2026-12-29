import { describe, expect, it, vi } from "vitest";
import type { PDFDocumentProxy } from "pdfjs-dist";
import { readForm } from "../src/pdf/formFields.js";

vi.mock("pdfjs-dist", () => ({
  PermissionFlag: { COPY: 16, MODIFY_CONTENTS: 8, FILL_INTERACTIVE_FORMS: 256 },
}));

type RecordData = Record<string, unknown>;
function documentFixture(changes: RecordData = {}, overrides: RecordData = {}) {
  const field = {
    id: "1R",
    subtype: "Widget",
    fieldType: "Tx",
    fieldFlags: 0,
    annotationFlags: 4,
    fieldName: "account.name",
    fieldValue: "李敏",
    rect: [10, 50, 100, 70],
    ...changes,
  };
  return {
    numPages: 1,
    getPermissions: async () => new Set([8, 16, 256]),
    getMetadata: async () => ({ info: {} }),
    getPage: async () => ({
      rotate: 0,
      pageNumber: 1,
      getViewport: () => ({
        width: 400,
        height: 500,
        convertToViewportPoint: (x: number, y: number) => [x, 500 - y],
      }),
      getAnnotations: async () => [field],
    }),
    getFieldObjects: async () =>
      new Map([[field.fieldName, [{ id: field.id, type: "text" }]]]),
    ...overrides,
  } as unknown as PDFDocumentProxy;
}

const read = (data?: RecordData, extra?: RecordData) =>
  readForm(documentFixture(data, extra), new AbortController().signal);

describe("PDF replacement field allowlist", () => {
  it("keeps a named Unicode field and measures it in the page viewport", async () => {
    const plan = await read({ fieldFlags: 3, maxLen: 14 });
    expect(plan.pages[0]![0]).toMatchObject({
      name: "account.name",
      value: "李敏",
      left: 10,
      top: 430,
      height: 20,
      width: 90,
      flags: 3,
      maxLen: 14,
    });
    expect(plan.groups.get("account.name")).toEqual(plan.pages[0]);
  });
  it.each([
    { fieldFlags: 8192 },
    { fieldFlags: 1048576 },
    { annotationFlags: 2 },
    { annotationFlags: 32 },
    { annotationFlags: 64 },
    { hidden: true },
    { oc: { id: "private" } },
    { fieldType: "Sig" },
    { actions: { K: ["test"] } },
    { fieldName: "a..b" },
    { fieldName: "x.".repeat(32) + "b" },
    { fieldValue: "a\u0000b" },
    { maxLen: -1 },
    { rotation: 90 },
    { rect: [-1, 20, 100, 40] },
    { rect: [10, 20, NaN, 40] },
    { rect: [10, 50, 800, 70] },
    {
      fieldType: "Btn",
      checkBox: true,
      exportValue: "a /V /b",
      fieldValue: "Off",
    },
    {
      fieldType: "Ch",
      combo: true,
      fieldFlags: 131072,
      options: [{ displayValue: "A", exportValue: "a" }],
      fieldValue: ["b"],
    },
  ])("rejects unsafe or ambiguous widget %#", async (field) => {
    await expect(read(field)).rejects.toThrow("无法保留表单");
  });
  it.each([
    { getPermissions: async () => new Set([8, 16]) },
    { getPermissions: async () => new Set([8, 256]) },
    { getPermissions: async () => new Set([16, 256]) },
    { getMetadata: async () => ({ info: { IsXFAPresent: true } }) },
    { getMetadata: async () => ({ info: { IsSignaturesPresent: true } }) },
    { getFieldObjects: async () => new Map() },
    {
      getFieldObjects: async () =>
        new Map([["account.name", [{ id: "2R", type: "text" }]]]),
    },
    {
      getFieldObjects: async () =>
        new Map([["other", [{ id: "1R", type: "text" }]]]),
    },
    {
      getFieldObjects: async () =>
        new Map([
          [
            "account.name",
            [
              { id: "1R", type: "text" },
              { id: "2R", type: "text", hidden: true },
            ],
          ],
        ]),
    },
  ])("rejects restricted or inconsistent documents %#", async (overrides) => {
    await expect(read({}, overrides)).rejects.toThrow("无法保留表单");
  });
  it("does not fetch a page after cancellation", async () => {
    const getPage = vi.fn();
    const abort = new AbortController();
    abort.abort();
    await expect(
      readForm(documentFixture({}, { getPage }), abort.signal),
    ).rejects.toMatchObject({ name: "AbortError" });
    expect(getPage).not.toHaveBeenCalled();
  });
});
