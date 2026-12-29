import { createContext, useContext, type ReactNode } from "react";

export const actions = [
  ["#action:firstslide", "第一张"], ["#action:previousslide", "上一张"],
  ["#action:nextslide", "下一张"], ["#action:lastslide", "最后一张"],
] as const;
type Navigation = { slides: readonly { slideId: string; name?: string | null }[]; index: number; jump: (id: string) => void };
export const SlideNavigation = createContext<Navigation>({ slides: [], index: -1, jump: () => {} });

export function resolveSlide({ slides, index }: Pick<Navigation, "slides" | "index">, target: string) {
  switch (target) {
    case "#action:firstslide": return 0;
    case "#action:previousslide": return index - 1;
    case "#action:nextslide": return index + 1;
    case "#action:lastslide": return slides.length - 1;
    default: return target.startsWith("#slide:") ? slides.findIndex(s => s.slideId === target.slice(7)) : -1;
  }
}

export function SlideJump({ target, children, tip, className, label }: {
  target: string; children: ReactNode; tip?: string; className?: string; label?: string;
}) {
  const navigation = useContext(SlideNavigation);
  const index = resolveSlide(navigation, target);
  const slide = navigation.slides[index];
  return <a role="link" tabIndex={slide ? 0 : -1} className={className} draggable={false}
    aria-label={label} aria-disabled={!slide} title={slide ? tip || "跳到第 " + (index + 1) + " 张" : "目标幻灯片不可用"}
    onPointerDown={event => event.stopPropagation()}
    onKeyDown={event => {
      event.stopPropagation();
      if (event.key === "Enter" || event.key === " ") {
        event.preventDefault();
        if (slide) navigation.jump(slide.slideId);
      }
    }}
    onClick={event => { event.stopPropagation(); event.preventDefault(); if (slide) navigation.jump(slide.slideId); }}>
    {children}
  </a>;
}
