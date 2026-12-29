import { useEffect, useRef, useState } from "react";
import { createPortal, flushSync } from "react-dom";
import type { PresentationV5Deck } from "@open-office/schema";
import { PlaybackNode } from "./PresentationPlayback.js";
import { presentationPaintOrder, presentationSlideOrder, slideBackgroundCss } from "./presentationGeometry.js";

// Pin a single snapshot for the entire print job, including off-screen slides.
// Native Ctrl+P needs synchronous DOM creation in beforeprint.
export function usePresentationPrint(artifactId: string, deck: PresentationV5Deck | null) {
  const [job, setJob] = useState<PresentationV5Deck | null>(null);
  const surface = useRef<HTMLDivElement>(null);
  const preparing = useRef(false);
  const open = () => {
    if (deck?.slides.length && !surface.current) flushSync(() => setJob(deck));
  };
  useEffect(() => {
    const close = () => setJob(null);
    window.addEventListener("beforeprint", open);
    window.addEventListener("afterprint", close);
    return () => {
      window.removeEventListener("beforeprint", open);
      window.removeEventListener("afterprint", close);
    };
  }, [deck]);

  const print = async () => {
    if (preparing.current) return;
    open();
    const root = surface.current;
    if (!root) return;
    preparing.current = true;
    try {
      const images = Array.from(root.querySelectorAll("img"), image => image.decode());
      try {
        await Promise.all([document.fonts.ready, ...images]);
      } catch {
        throw new Error("打印所需的图片或字体无法加载，请稍后再试");
      }
      await new Promise(requestAnimationFrame);
      if (surface.current === root) window.print();
    } finally {
      preparing.current = false;
      setJob(null);
    }
  };

  if (!job) return { print, pages: null };
  const { width, height } = job.pageSpec;
  const slides = presentationSlideOrder(job.slides);
  const pages = createPortal(
    <div ref={surface} className="presentation-print" aria-hidden="true">
      <style>{`@page presentation { size: 280mm ${280 * height / width}mm; margin: 0; }`}</style>
      {slides.map(slide => (
        <section key={slide.id} className="presentation-playback__slide"
          style={{ aspectRatio: width / height, background: slideBackgroundCss(slide.background) ?? "#fff" }}>
          {presentationPaintOrder(slide.nodes).map(node =>
            <PlaybackNode key={node.id} node={node} allNodes={slide.nodes} reducedMotion
              artifactId={artifactId} pageWidth={width} pageHeight={height} />
          )}
        </section>
      ))}
    </div>, document.body);
  return { print, pages };
}
