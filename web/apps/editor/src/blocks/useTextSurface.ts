import {alignTextRuns, lineAlignmentCss, spaceMixedText, type mixedSpacing} from "./paragraphLayout.js";
import { createContext, useContext, useLayoutEffect, useRef, type RefObject } from "react";
import { projectCellImages } from "./table/cellImages.js";
import { authFetch, getCurrentAccessToken } from "../auth/index.js";
import type { LineTextAlignment, RichText, TableCellImage } from "@open-office/schema/artifact";
import { reviewAddress, type reviewProjection } from "../interaction/reviewProjection.js";
import type { ProjectedTextRenderer } from "../interaction/documentSelection.js";
import { replaceChildrenPreservingSelection } from "../utils/blockSelection.js";
import { richTextEquals, richTextFromHtml, richTextToDom } from "./richText.js";

export interface InlineReview {
  artifactId: string;
  revision: number;
  plan: ReturnType<typeof reviewProjection>;
  render: ProjectedTextRenderer;
}
export const InlineReviewContext = createContext<InlineReview | null>(null);

// The editor commits multi-surface compositions synchronously during capture,
// before the composing element receives its own compositionend event.
const committing = new WeakSet<Element>();
export function commitComposition<T>(target: EventTarget, commit: () => T): T {
  if (!(target instanceof Element)) return commit();
  const surface = target.closest("[contenteditable]");
  if (!surface) return commit();
  committing.add(surface);
  try {
    return commit();
  } finally {
    committing.delete(surface);
  }
}

/** Render at the same boundary for paragraphs and cells. Browser input and IME
 * own editable text. Only read-only surfaces can carry review decorations. */
export function useTextSurface(
  ref: RefObject<HTMLElement | null>,
  composing: RefObject<boolean>,
  content: RichText | null | undefined,
  blockId: string,
  rowId?: string,
  cellId?: string,
  spacing:ReturnType<typeof mixedSpacing>=null,
  alignment?: LineTextAlignment,
  images?: TableCellImage[],
  assetUrl?: (id: string) => string,
) {
  const review = useContext(InlineReviewContext);
  const parts = review?.plan.parts.get(reviewAddress({ blockId, rowId, cellId }));
  const render = parts?.length ? review?.render : undefined;
  const decorated = useRef(false);
  useLayoutEffect(() => {
    const element = ref.current;
    if (!element || (composing.current && !committing.has(element)) || content === undefined) return;
    const marked = render && !element.isContentEditable && content ? render : null;
    const align = lineAlignmentCss(alignment) !== "baseline";
    // Native typing can leave new Han characters inside a Western span, or
    // Latin letters in the base run. The text and semantic marks still match.
    const splitFonts = content?.runs.some(run => !!run.style.westernFontFamily);
    const annotated = content?.runs.some(run => !!run.style.phonetic || !!run.style.enclosure) || element.querySelector("ruby,[data-enclosure]");
    if (!images?.length && !element.querySelector("img[data-cell-picture]") && !annotated && !splitFonts && !align && !spacing && !marked && !decorated.current && richTextEquals(richTextFromHtml(element), content)) return;
    const fragment = marked && content ? marked(content, { blockId, rowId, cellId }) : richTextToDom(content);
    alignTextRuns(fragment, alignment);
    spaceMixedText(fragment,spacing);
    const hasToken = Boolean(getCurrentAccessToken());
    if (assetUrl) projectCellImages(fragment, images, id => hasToken && assetUrl(id).startsWith("/api/") ? "" : assetUrl(id));
    replaceChildrenPreservingSelection(element, () => element.replaceChildren(fragment));
    decorated.current = !!marked || !!spacing || align;
    if (!hasToken || !images?.length || !assetUrl) return;
    // Fetch private `/api/**` cell pictures with Bearer JWT authentication.
    const abort = new AbortController();
    const urls: string[] = [];
    for (const el of element.querySelectorAll<HTMLImageElement>("img[data-cell-picture]")) {
      const image = images[Number(el.dataset.cellPicture)];
      if (!image) continue;
      const target = assetUrl(image.assetId);
      if (!target.startsWith("/api/")) continue;
      void authFetch(target, { signal: abort.signal }).then(async response => {
        if (!response.ok) return;
        const blob = await response.blob();
        if (abort.signal.aborted) return;
        const url = URL.createObjectURL(blob);
        urls.push(url);
        el.src = url;
      }).catch(() => { /* Leave the alt text on denial or cancellation. */ });
    }
    return () => {
      abort.abort();
      for (const url of urls) URL.revokeObjectURL(url);
    };
  }, [ref, composing, content, blockId, rowId, cellId, render, spacing, alignment, images, assetUrl]);
}
