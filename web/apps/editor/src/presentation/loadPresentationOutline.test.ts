import { describe, expect, it, vi } from "vitest";
import type { OpenOfficeSdk } from "@open-office/sdk";
import type { PresentationSlideOutlineItem, ProjectionEnvelope } from "@open-office/schema/api";

import { loadPresentationOutline, nextActiveSlideId } from "./loadPresentationOutline.js";

function item(slideId: string): PresentationSlideOutlineItem {
  return { slideId, name: slideId } as PresentationSlideOutlineItem;
}

function page(ids: string[], revision = 2, nextCursor?: string): ProjectionEnvelope<{ items: PresentationSlideOutlineItem[] }> {
  return {
    protocolVersion: 1, contractVersion: 1, artifactId: "deck", projection: "presentationOutline",
    revision, data: { items: ids.map(item) }, truncated: Boolean(nextCursor), ...(nextCursor ? { nextCursor } : {}),
  };
}

describe("complete presentation outline", () => {
  it("consumes every cursor even when byte budgets cut pages before the requested limit", async () => {
    const presentationOutline = vi.fn()
      .mockResolvedValueOnce(page(["s1"], 2, "cursor-1"))
      .mockResolvedValueOnce(page(["s2"], 2, "cursor-2"))
      .mockResolvedValueOnce(page(["s3"]));
    const sdk = { presentationOutline } as Pick<OpenOfficeSdk, "presentationOutline">;
    expect(await loadPresentationOutline(sdk, "deck")).toEqual({ revision: 2, items: [item("s1"), item("s2"), item("s3")] });
    expect(presentationOutline.mock.calls.map((call) => call[1].cursor)).toEqual([undefined, "cursor-1", "cursor-2"]);
  });

  it("rejects mixed revisions instead of treating the newest number as a coherent deck", async () => {
    const presentationOutline = vi.fn().mockResolvedValueOnce(page(["s1"], 2, "next")).mockResolvedValueOnce(page(["s2"], 3));
    await expect(loadPresentationOutline({ presentationOutline }, "deck")).rejects.toThrow("发生更新");
  });

  it("rejects a truncated list without a continuation cursor", async () => {
    const presentationOutline = vi.fn().mockResolvedValue({ ...page(["s1"]), truncated: true });
    await expect(loadPresentationOutline({ presentationOutline }, "deck")).rejects.toThrow("未加载完整");
  });

  it("rejects repeated cursors rather than looping or accepting a partial deck", async () => {
    const presentationOutline = vi.fn().mockResolvedValue(page(["s1"], 2, "same"));
    await expect(loadPresentationOutline({ presentationOutline }, "deck")).rejects.toThrow("无法继续");
    expect(presentationOutline).toHaveBeenCalledTimes(2);
  });
});

describe("active slide after outline refresh", () => {
  it("clears the active slide when the final slide is deleted", () => {
    expect(nextActiveSlideId([], null, "deleted")).toBeNull();
    expect(nextActiveSlideId([], undefined, "deleted")).toBeNull();
  });

  it("falls back from deleted preferred/current IDs and preserves a valid selection", () => {
    const slides = [item("s1"), item("s2")];
    expect(nextActiveSlideId(slides, "deleted", "deleted")).toBe("s1");
    expect(nextActiveSlideId(slides, undefined, "s2")).toBe("s2");
    expect(nextActiveSlideId(slides, "s1", "s2")).toBe("s1");
    expect(nextActiveSlideId(slides, null, "s2")).toBeNull();
  });
});
