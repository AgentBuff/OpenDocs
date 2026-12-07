import type { OpenOfficeSdk } from "@open-office/sdk";
import type { PresentationSlideOutlineItem } from "@open-office/schema/api";

/** Assemble a complete outline from one immutable revision for navigation/playback. */
export async function loadPresentationOutline(
  sdk: Pick<OpenOfficeSdk, "presentationOutline">,
  artifactId: string,
  limit = 200,
  maxBytes = 256_000,
): Promise<{ revision: number; items: PresentationSlideOutlineItem[] }> {
  const items: PresentationSlideOutlineItem[] = [];
  const cursors = new Set<string>();
  let cursor: string | undefined;
  let revision: number | undefined;
  do {
    const page = await sdk.presentationOutline(artifactId, { limit, maxBytes, ...(cursor ? { cursor } : {}) });
    revision ??= page.revision;
    if (page.revision !== revision) {
      throw new Error("演示文稿在加载过程中发生更新，请重试。");
    }
    items.push(...page.data.items);
    cursor = page.nextCursor;
    if (page.truncated && !cursor) {
      throw new Error("幻灯片列表未加载完整，请重试。");
    }
    if (cursor) {
      if (cursors.has(cursor)) throw new Error("幻灯片列表分页无法继续，请重试。");
      cursors.add(cursor);
    }
  } while (cursor);
  return { revision, items };
}

export function nextActiveSlideId(
  slides: readonly PresentationSlideOutlineItem[],
  preferredSlideId: string | null | undefined,
  currentSlideId: string | null,
): string | null {
  if (preferredSlideId === null) return null;
  const candidate = preferredSlideId ?? currentSlideId;
  return slides.some((slide) => slide.slideId === candidate) ? candidate : slides[0]?.slideId ?? null;
}
