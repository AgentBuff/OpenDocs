import type { CSSProperties } from "react";

export type RibbonIconName =
  | "undo"
  | "redo"
  | "format-painter"
  | "clear-format"
  | "insert-circle"
  | "font-inc"
  | "font-dec"
  | "circled-a"
  | "font-settings"
  | "bold"
  | "italic"
  | "underline"
  | "strikethrough"
  | "sup-sub"
  | "char-spacing"
  | "text-shading"
  | "font-color"
  | "highlight"
  | "bullet-list"
  | "ordered-list"
  | "todo"
  | "indent-dec"
  | "indent-inc"
  | "line-height"
  | "char-scale"
  | "align-left"
  | "align-center"
  | "align-right"
  | "align-justify"
  | "align-distribute"
  | "quote"
  | "callout"
  | "para-settings"
  | "styles-pane"
  | "full-adjust"
  | "gen-image"
  | "pdf-convert"
  | "quick-tools"
  | "plugins"
  | "printer"
  | "video"
  | "shapes"
  | "link"
  | "table"
  | "textbox"
  | "code"
  | "toc"
  | "toc-update"
  | "toc-settings"
  | "bookmark"
  | "formula-pi"
  | "symbol-omega"
  | "signature"
  | "countdown"
  | "divider-lines"
  | "page-break"
  | "page-number"
  | "footnote"
  | "endnote"
  | "prev-note"
  | "next-note"
  | "mindmap"
  | "flowchart"
  | "local-file"
  | "cloud-doc"
  | "cloud-file"
  | "web-embed"
  | "content-block"
  | "doc-control"
  | "more-dots"
  | "margins"
  | "paper-size"
  | "orientation"
  | "header-footer"
  | "outline"
  | "ruler"
  | "columns"
  | "watermark"
  | "page-shading"
  | "page-settings"
  | "caption"
  | "word-count"
  | "new-comment"
  | "show-markup"
  | "track-changes"
  | "markup-options"
  | "accept-change"
  | "reject-change"
  | "prev-change"
  | "next-change"
  | "restrict-edit"
  | "fullscreen"
  | "web-layout"
  | "continuous-view"
  | "paginated-view"
  | "zoom-pct"
  | "zoom-100"
  | "present"
  | "preferences"
  | "theme"
  | "decoration"
  | "smart-invert"
  | "proofread"
  | "translate"
  | "markdown"
  | "image-to-doc"
  | "resume"
  | "letterhead"
  | "agency-single"
  | "agency-joint"
  | "colophon-single"
  | "colophon-multi"
  | "gb-format"
  | "chevron-down"
  | "search";

interface Props {
  name: RibbonIconName;
  size?: number;
  className?: string;
  colorBar?: string;
  style?: CSSProperties;
}

/** Crisp 1.4px stroke icon library crafted 1:1 to match Tencent Docs Professional Ribbon. */
export function RibbonIcon({ name, size = 16, className, colorBar, style }: Props) {
  const common = {
    width: size,
    height: size,
    viewBox: "0 0 18 18",
    fill: "none",
    stroke: "currentColor",
    strokeWidth: 1.4,
    strokeLinecap: "round" as const,
    strokeLinejoin: "round" as const,
    className: className ? `ribbon-svg ${className}` : "ribbon-svg",
    "aria-hidden": true as const,
    style,
  };

  switch (name) {
    case "chevron-down":
      return (
        <svg {...common} width={size} height={size} viewBox="0 0 12 12" strokeWidth={1.3}>
          <path d="M3.2 4.6 6 7.5 8.8 4.6" fill="currentColor" stroke="none" />
        </svg>
      );
    case "search":
      return (
        <svg {...common}>
          <circle cx="8" cy="8" r="5" />
          <path d="m12 12 3.2 3.2" />
        </svg>
      );
    case "undo":
      return (
        <svg {...common}>
          <path d="M5.5 6.5H11a3.5 3.5 0 0 1 0 7H7.5" />
          <path d="M7.5 4 4.8 6.5 7.5 9" />
        </svg>
      );
    case "redo":
      return (
        <svg {...common}>
          <path d="M12.5 6.5H7a3.5 3.5 0 0 0 0 7h3.5" />
          <path d="M10.5 4 13.2 6.5 10.5 9" />
        </svg>
      );
    case "format-painter":
      return (
        <svg {...common}>
          <rect x="3" y="2.8" width="9.5" height="4.2" rx="1" />
          <path d="M12.5 5H14.5v3.5H8.8v2.2" />
          <rect x="7.4" y="10.7" width="2.8" height="4.8" rx="0.8" />
        </svg>
      );
    case "clear-format":
      return (
        <svg {...common}>
          <path d="M6.2 14.5 2.8 11.1a1.2 1.2 0 0 1 0-1.7l6-6a1.2 1.2 0 0 1 1.7 0l4 4a1.2 1.2 0 0 1 0 1.7l-5.3 5.4H6.2Z" />
          <path d="M6 7.2 11.2 12.4" />
          <path d="M9.5 14.5h5.8" />
        </svg>
      );
    case "insert-circle":
      return (
        <svg {...common}>
          <circle cx="9" cy="9" r="6.5" />
          <path d="M9 5.8v6.4M5.8 9h6.4" />
        </svg>
      );
    case "font-inc":
      return (
        <svg {...common}>
          <path d="M3.2 14 6.8 4.2 10.4 14M4.5 10.8h4.6" />
          <path d="M13.5 4.2v4.4M11.3 6.4h4.4" />
        </svg>
      );
    case "font-dec":
      return (
        <svg {...common}>
          <path d="M3.2 14 6.8 4.2 10.4 14M4.5 10.8h4.6" />
          <path d="M11.6 6.4h4.2" />
        </svg>
      );
    case "circled-a":
      return (
        <svg {...common}>
          <circle cx="9" cy="9" r="6.4" />
          <path d="M6.5 12.2 9 5.6l2.5 6.6M7.3 10.3h3.4" />
        </svg>
      );
    case "font-settings":
      return (
        <svg {...common}>
          <path d="M2.6 13.5 5.8 4.8 9 13.5M3.8 10.7h4" />
          <circle cx="13.2" cy="11.8" r="2.1" />
          <path d="M13.2 8.7v.9M13.2 14v.9M10.1 11.8h.9M15.4 11.8h.9M11 9.6l.6.6M14.8 13.4l.6.6M15.4 9.6l-.6.6M11.6 13.4l-.6.6" strokeWidth={1.1} />
        </svg>
      );
    case "bold":
      return (
        <svg {...common} strokeWidth={1.75}>
          <path d="M5.5 3.8h4.4a2.4 2.4 0 0 1 0 4.8H5.5V3.8Z" />
          <path d="M5.5 8.6h5.1a2.6 2.6 0 0 1 0 5.2H5.5V8.6Z" />
        </svg>
      );
    case "italic":
      return (
        <svg {...common}>
          <path d="M8.5 3.8h4.5M5 14.2h4.5M10.8 3.8 7.2 14.2" />
        </svg>
      );
    case "underline":
      return (
        <svg {...common}>
          <path d="M5.2 3.8v5.2a3.8 3.8 0 0 0 7.6 0V3.8" />
          <path d="M4.2 15h9.6" />
        </svg>
      );
    case "strikethrough":
      return (
        <svg {...common}>
          <path d="M12.4 5.5c-.4-1.2-1.6-1.9-3.4-1.9-2 0-3.2 1-3.2 2.3 0 1.2.9 1.9 2.6 2.3" />
          <path d="M5.4 12.6c.5 1.1 1.8 1.8 3.6 1.8 2.1 0 3.4-1 3.4-2.4 0-.7-.3-1.3-.9-1.8" />
          <path d="M3 9h12" />
        </svg>
      );
    case "sup-sub":
      return (
        <svg {...common}>
          <path d="M3.2 6.5 9.2 13.5M9.2 6.5l-6 7" />
          <path d="M11.4 5.3c.2-.8.9-1.2 1.7-1.2.9 0 1.6.5 1.6 1.3 0 .7-.4 1.2-1.3 1.9l-2 1.5h3.4" strokeWidth={1.2} />
        </svg>
      );
    case "char-spacing":
      return (
        <svg {...common}>
          <path d="M3 10.6 5.4 4.2 7.8 10.6M3.9 8.6h3" strokeWidth={1.25} />
          <path d="M10 4.2 12.4 10.6 14.8 4.2" strokeWidth={1.25} />
          <path d="M3 14h12M4.8 12.5 3 14l1.8 1.5M13.2 12.5 15 14l-1.8 1.5" strokeWidth={1.2} />
        </svg>
      );
    case "text-shading":
      return (
        <svg {...common}>
          <path d="M7.5 3.2 3.6 7.1a1.2 1.2 0 0 0 0 1.7l2.6 2.6a1.2 1.2 0 0 0 1.7 0l3.9-3.9-4.3-4.3Z" />
          <path d="M5.6 5.1 9.5 9" />
          <path d="M13.8 8.8c0 0 1.6 1.8 1.6 2.8a1.6 1.6 0 1 1-3.2 0c0-1 1.6-2.8 1.6-2.8Z" fill="currentColor" stroke="none" />
          <rect x="2.5" y="14" width="13" height="2.4" rx="0.6" fill={colorBar || "#FACC15"} stroke="none" />
        </svg>
      );
    case "font-color":
      return (
        <svg {...common}>
          <path d="M5 12.5 9 3.2l4 9.3M6.4 9.6h5.2" />
          <rect x="2.5" y="14" width="13" height="2.4" rx="0.6" fill={colorBar || "#E02424"} stroke="none" />
        </svg>
      );
    case "highlight":
      return (
        <svg {...common}>
          <path d="M5.5 3.4v4.4L7.4 10v2.4h3.2V10l1.9-2.2V3.4" />
          <path d="M5.5 6.4h7" />
          <rect x="2.5" y="14" width="13" height="2.4" rx="0.6" fill={colorBar || "#FACC15"} stroke="none" />
        </svg>
      );
    case "bullet-list":
      return (
        <svg {...common}>
          <circle cx="3.6" cy="4.8" r="1" fill="currentColor" stroke="none" />
          <circle cx="3.6" cy="9" r="1" fill="currentColor" stroke="none" />
          <circle cx="3.6" cy="13.2" r="1" fill="currentColor" stroke="none" />
          <path d="M7 4.8h8M7 9h8M7 13.2h8" />
        </svg>
      );
    case "ordered-list":
      return (
        <svg {...common}>
          <path d="M3 4.2h1v2.6M2.8 9.2h1.6l-1.6 1.8h1.7M2.8 12.8h1.5v2H2.8" strokeWidth={1.15} />
          <path d="M7.2 4.8h7.8M7.2 9h7.8M7.2 13.2h7.8" />
        </svg>
      );
    case "todo":
      return (
        <svg {...common}>
          <rect x="3" y="3" width="12" height="12" rx="2" />
          <path d="m6 9.1 2.1 2.1 4-4.2" />
        </svg>
      );
    case "indent-dec":
      return (
        <svg {...common}>
          <path d="M3 4.2h12M8.2 7.5h6.8M8.2 10.7h6.8M3 13.8h12" />
          <path d="M6.2 7.2 3.4 9.1l2.8 1.9" />
        </svg>
      );
    case "indent-inc":
      return (
        <svg {...common}>
          <path d="M3 4.2h12M8.2 7.5h6.8M8.2 10.7h6.8M3 13.8h12" />
          <path d="M3.4 7.2 6.2 9.1 3.4 11" />
        </svg>
      );
    case "line-height":
      return (
        <svg {...common}>
          <path d="M4.2 4.4v9.2M2.6 6 4.2 4.2 5.8 6M2.6 12l1.6 1.8L5.8 12" strokeWidth={1.25} />
          <path d="M8.2 5h6.8M8.2 9h6.8M8.2 13h6.8" />
        </svg>
      );
    case "char-scale":
      return (
        <svg {...common}>
          <path d="M3.2 4.5h11.6M4.8 3.2 3.2 4.5l1.6 1.3M13.2 3.2 14.8 4.5l-1.6 1.3" strokeWidth={1.2} />
          <path d="M5.6 14.5 9 7.5l3.4 7M6.7 12.2h4.6" strokeWidth={1.3} />
        </svg>
      );
    case "align-left":
      return (
        <svg {...common}>
          <path d="M3 4.2h12M3 7.5h8.2M3 10.7h12M3 13.8h8.2" />
        </svg>
      );
    case "align-center":
      return (
        <svg {...common}>
          <path d="M3 4.2h12M5 7.5h8M3 10.7h12M5 13.8h8" />
        </svg>
      );
    case "align-right":
      return (
        <svg {...common}>
          <path d="M3 4.2h12M6.8 7.5H15M3 10.7h12M6.8 13.8H15" />
        </svg>
      );
    case "align-justify":
      return (
        <svg {...common}>
          <path d="M3 4.2h12M3 7.5h12M3 10.7h12M3 13.8h8.5" />
        </svg>
      );
    case "align-distribute":
      return (
        <svg {...common}>
          <path d="M3 4.2h12M3 7.5h12M3 10.7h12M3 13.8h12" />
          <path d="M3 3v12M15 3v12" strokeWidth={1.1} opacity={0.45} />
        </svg>
      );
    case "quote":
      return (
        <svg {...common}>
          <path d="M3.4 4v10" strokeWidth={1.8} />
          <path d="M8.5 7.2h-2v2.4h2V11c0 1-.6 1.6-1.6 1.8" />
          <path d="M13.8 7.2h-2v2.4h2V11c0 1-.6 1.6-1.6 1.8" />
        </svg>
      );
    case "callout":
      return (
        <svg {...common}>
          <rect x="2.8" y="3.2" width="12.4" height="11.6" rx="2" />
          <path d="M5.6 6.8h6.8M5.6 10h4.8" />
          <rect x="2.8" y="3.2" width="12.4" height="2.4" rx="1" fill="currentColor" opacity={0.14} stroke="none" />
        </svg>
      );
    case "para-settings":
      return (
        <svg {...common}>
          <path d="M3 4.4h12M3 8h10M3 11.6h5.5" />
          <circle cx="13.2" cy="12.6" r="2" />
          <path d="M13.2 9.8v.8M13.2 14.6v.8M10.4 12.6h.8M15.2 12.6h.8" strokeWidth={1.1} />
        </svg>
      );
    case "styles-pane":
      return (
        <svg {...common}>
          <rect x="2.8" y="3" width="12.4" height="12" rx="1.8" />
          <path d="M6.4 11.8 9 5.8l2.6 6M7.2 10h3.6" strokeWidth={1.25} />
        </svg>
      );
    case "full-adjust":
      return (
        <svg {...common}>
          <rect x="3" y="3" width="4.8" height="4.8" rx="1" />
          <rect x="10.2" y="3" width="4.8" height="4.8" rx="1" />
          <rect x="3" y="10.2" width="4.8" height="4.8" rx="1" />
          <rect x="10.2" y="10.2" width="4.8" height="4.8" rx="1" />
        </svg>
      );
    case "gen-image":
      return (
        <svg {...common}>
          <rect x="2.6" y="3.2" width="12.8" height="11.6" rx="1.6" />
          <circle cx="6.2" cy="6.8" r="1.1" />
          <path d="m3 12.4 3.4-3.3 2.5 2.4 2.1-2 4.1 3.3" />
        </svg>
      );
    case "pdf-convert":
      return (
        <svg {...common}>
          <rect x="3" y="2.6" width="8.2" height="9.8" rx="1.2" />
          <path d="M11.2 5.6h2.6a1.2 1.2 0 0 1 1.2 1.2v7.4a1.2 1.2 0 0 1-1.2 1.2H7.6a1.2 1.2 0 0 1-1.2-1.2v-1.8" />
        </svg>
      );
    case "quick-tools":
      return (
        <svg {...common}>
          <path d="M10.4 2.8 5.2 9.6h4.2l-1.2 5.6 5.2-6.8H9.2l1.2-5.6Z" />
        </svg>
      );
    case "plugins":
      return (
        <svg {...common}>
          <path d="M6.8 3.2v3M11.2 3.2v3" />
          <path d="M4.6 6.2h8.8v2.6a4.4 4.4 0 0 1-8.8 0V6.2Z" />
          <path d="M9 13.2v2.4" />
        </svg>
      );
    case "printer":
      return (
        <svg {...common}>
          <path d="M5.2 6.2V3h7.6v3.2" />
          <rect x="2.8" y="6.2" width="12.4" height="6.2" rx="1.4" />
          <path d="M5.2 10.6h7.6V15H5.2v-4.4Z" fill="var(--oo-color-surface, #fff)" />
          <circle cx="12.6" cy="8.4" r="0.6" fill="currentColor" stroke="none" />
        </svg>
      );
    case "video":
      return (
        <svg {...common}>
          <rect x="2.6" y="3.6" width="12.8" height="10.8" rx="1.8" />
          <path d="M7.6 6.8 11.8 9 7.6 11.2V6.8Z" fill="currentColor" stroke="none" />
        </svg>
      );
    case "shapes":
      return (
        <svg {...common}>
          <circle cx="7" cy="7.2" r="3.6" />
          <rect x="8.2" y="8.2" width="6.8" height="6.8" rx="1" fill="var(--oo-color-surface, #fff)" />
        </svg>
      );
    case "link":
      return (
        <svg {...common}>
          <path d="M7.6 10.4 10.4 7.6" />
          <path d="M6.4 7.8 4.6 9.6a2.6 2.6 0 0 0 3.7 3.7l1.8-1.8" />
          <path d="M11.6 10.2l1.8-1.8a2.6 2.6 0 0 0-3.7-3.7L7.9 6.5" />
        </svg>
      );
    case "table":
      return (
        <svg {...common}>
          <rect x="2.6" y="3.2" width="12.8" height="11.6" rx="1.4" />
          <path d="M2.6 7h12.8M2.6 11h12.8M7 3.2v11.6M11 3.2v11.6" />
        </svg>
      );
    case "textbox":
      return (
        <svg {...common}>
          <rect x="2.8" y="3" width="12.4" height="12" rx="1.4" strokeDasharray="2.5 1.5" />
          <path d="M6.4 11.8 9 5.8l2.6 6M7.2 10h3.6" />
        </svg>
      );
    case "code":
      return (
        <svg {...common}>
          <rect x="2.6" y="3.4" width="12.8" height="11.2" rx="1.6" />
          <path d="M7.2 6.8 5 9l2.2 2.2M10.8 6.8 13 9l-2.2 2.2" />
        </svg>
      );
    case "toc":
      return (
        <svg {...common}>
          <rect x="3" y="2.8" width="12" height="12.4" rx="1.4" />
          <path d="M5.6 6.2h1.2M8.6 6.2h3.8M5.6 9h1.2M8.6 9h3.8M5.6 11.8h1.2M8.6 11.8h2.6" />
        </svg>
      );
    case "toc-update":
      return (
        <svg {...common}>
          <path d="M3 4.2h9M3 7.8h7M3 11.4h5.5" />
          <path d="M14.4 10.5a2.8 2.8 0 1 0 .4 3.1M14.8 8.6v2.1h-2.1" strokeWidth={1.25} />
        </svg>
      );
    case "toc-settings":
      return (
        <svg {...common}>
          <path d="M3 4.2h9M3 7.8h7M3 11.4h5.5" />
          <circle cx="13" cy="12.4" r="2" />
          <path d="M13 9.7v.7M13 14.4v.7M10.3 12.4h.7M15 12.4h.7" strokeWidth={1.1} />
        </svg>
      );
    case "bookmark":
      return (
        <svg {...common}>
          <path d="M4.6 3.2h8.8a1 1 0 0 1 1 1v11l-5.4-3.2-5.4 3.2v-11a1 1 0 0 1 1-1Z" />
        </svg>
      );
    case "formula-pi":
      return (
        <svg {...common}>
          <path d="M3.6 5.4h10.8M6.6 5.4v8.2M11.6 5.4v6.8c0 1 .6 1.5 1.6 1.5" />
        </svg>
      );
    case "symbol-omega":
      return (
        <svg {...common}>
          <path d="M3.4 14h3.2c-1.4-1.2-2.2-3-2.2-4.8a4.6 4.6 0 0 1 9.2 0c0 1.8-.8 3.6-2.2 4.8h3.2" />
        </svg>
      );
    case "signature":
      return (
        <svg {...common}>
          <path d="M12.2 3.2 14.8 5.8 7 13.6l-3.4.8.8-3.4 7.8-7.8Z" />
          <path d="M10.2 5.2 12.8 7.8M3 15.2h12" />
        </svg>
      );
    case "countdown":
      return (
        <svg {...common}>
          <path d="M5 3h8M5 15h8M6 3v2.5L9 9l3-3.5V3M6 15v-2.5L9 9l3 3.5V15" />
        </svg>
      );
    case "divider-lines":
      return (
        <svg {...common}>
          <path d="M3 4.8c1-.9 2-.9 3 0s2 .9 3 0 2-.9 3 0 2 .9 3 0" />
          <path d="M3 9.2h12" strokeDasharray="2.5 2" />
          <path d="M3 13.4h12" strokeWidth={1.8} />
        </svg>
      );
    case "page-break":
      return (
        <svg {...common}>
          <path d="M4.2 3h9.6v3.4H4.2V3Z" />
          <path d="M2.6 9h12.8" strokeDasharray="2.4 1.8" />
          <path d="M4.2 11.6h9.6V15H4.2v-3.4Z" />
        </svg>
      );
    case "page-number":
      return (
        <svg {...common}>
          <rect x="3" y="2.8" width="12" height="12.4" rx="1.5" />
          <path d="M8.5 6.8 9.6 6v5.8M8.2 11.8h2.6" strokeWidth={1.25} />
        </svg>
      );
    case "footnote":
      return (
        <svg {...common}>
          <text x="2.2" y="13.2" fill="currentColor" stroke="none" fontSize="9.5" fontWeight="600" fontFamily="sans-serif">ab</text>
          <text x="12.6" y="8.4" fill="currentColor" stroke="none" fontSize="7" fontWeight="700" fontFamily="sans-serif">1</text>
        </svg>
      );
    case "endnote":
      return (
        <svg {...common}>
          <text x="4.2" y="12.8" fill="currentColor" stroke="none" fontSize="10" fontWeight="600" fontFamily="serif">[i]</text>
        </svg>
      );
    case "prev-note":
      return (
        <svg {...common}>
          <path d="M12.5 6H5.5M7.8 3.6 5.2 6l2.6 2.4" />
          <path d="M5 12.6h8" opacity={0.65} />
        </svg>
      );
    case "next-note":
      return (
        <svg {...common}>
          <path d="M5.5 6h7M10.2 3.6 12.8 6l-2.6 2.4" />
          <path d="M5 12.6h8" opacity={0.65} />
        </svg>
      );
    case "mindmap":
      return (
        <svg {...common}>
          <rect x="2.2" y="6.8" width="4.4" height="4.4" rx="1" />
          <rect x="11.4" y="2.8" width="4.4" height="3.8" rx="1" />
          <rect x="11.4" y="11.4" width="4.4" height="3.8" rx="1" />
          <path d="M6.6 9h2.4M9 4.7v8.6M9 4.7h2.4M9 13.3h2.4" />
        </svg>
      );
    case "flowchart":
      return (
        <svg {...common}>
          <rect x="5.4" y="2.6" width="7.2" height="3.8" rx="1" />
          <path d="M9 6.4v2.4M9 8.8 5.2 12l3.8 3.2 3.8-3.2L9 8.8Z" />
        </svg>
      );
    case "local-file":
      return (
        <svg {...common}>
          <path d="M2.6 5.2a1.2 1.2 0 0 1 1.2-1.2h3.4l1.5 1.8h5.5a1.2 1.2 0 0 1 1.2 1.2v6.6a1.2 1.2 0 0 1-1.2 1.2H3.8a1.2 1.2 0 0 1-1.2-1.2V5.2Z" />
        </svg>
      );
    case "cloud-file":
      return (
        <svg {...common}>
          <path d="M5 13.8H4a3.4 3.4 0 0 1 .5-6.7A4.7 4.7 0 0 1 13.6 7a3.5 3.5 0 0 1 .3 6.9H13" />
          <path d="M9 8v7m-2.6-2.7L9 15l2.6-2.7" />
        </svg>
      );
    case "cloud-doc":
      return (
        <svg {...common}>
          <path d="M5.2 13.6h8a2.8 2.8 0 0 0 .4-5.6 4.2 4.2 0 0 0-8-1.1 3.1 3.1 0 0 0-.4 6.7Z" />
        </svg>
      );
    case "web-embed":
      return (
        <svg {...common}>
          <rect x="2.6" y="3.4" width="12.8" height="11.2" rx="1.6" />
          <path d="M2.6 6.8h12.8" />
          <circle cx="5" cy="5.1" r="0.6" fill="currentColor" stroke="none" />
          <circle cx="7.2" cy="5.1" r="0.6" fill="currentColor" stroke="none" />
        </svg>
      );
    case "content-block":
      return (
        <svg {...common}>
          <path d="M4.2 6h2.6a1.4 1.4 0 1 1 2.8 0H12a1 1 0 0 1 1 1v2.2a1.4 1.4 0 1 1 0 2.8V14a1 1 0 0 1-1 1H4.2a1 1 0 0 1-1-1V7a1 1 0 0 1 1-1Z" />
        </svg>
      );
    case "doc-control":
      return (
        <svg {...common}>
          <rect x="2.6" y="4.2" width="12.8" height="9.6" rx="1.6" />
          <path d="M5.2 9h4.6M11.6 8.2 13 9.8l1.4-1.6" />
        </svg>
      );
    case "more-dots":
      return (
        <svg {...common}>
          <circle cx="4.5" cy="9" r="1.2" fill="currentColor" stroke="none" />
          <circle cx="9" cy="9" r="1.2" fill="currentColor" stroke="none" />
          <circle cx="13.5" cy="9" r="1.2" fill="currentColor" stroke="none" />
        </svg>
      );
    case "margins":
      return (
        <svg {...common}>
          <rect x="3" y="2.6" width="12" height="12.8" rx="1.4" />
          <path d="M5.8 2.6v12.8M12.2 2.6v12.8M3 5.6h12M3 12.4h12" strokeDasharray="1.8 1.5" strokeWidth={1.1} />
        </svg>
      );
    case "paper-size":
      return (
        <svg {...common}>
          <rect x="4.5" y="2.8" width="10.2" height="12.4" rx="1.2" />
          <path d="M2.2 4v10M1.4 5.2 2.2 4l.8 1.2M1.4 12.8 2.2 14l.8-1.2" strokeWidth={1.1} />
        </svg>
      );
    case "orientation":
      return (
        <svg {...common}>
          <rect x="4.4" y="2.8" width="9.2" height="12.4" rx="1.3" />
          <path d="M12.2 11.4A3.2 3.2 0 1 1 9 6.6" strokeWidth={1.2} />
          <path d="M8.8 5.4 10.3 6.6 8.8 7.8" strokeWidth={1.2} />
        </svg>
      );
    case "header-footer":
      return (
        <svg {...common}>
          <rect x="3.2" y="2.6" width="11.6" height="12.8" rx="1.4" />
          <rect x="5" y="4.2" width="8" height="2" rx="0.5" fill="currentColor" stroke="none" opacity={0.35} />
          <rect x="5" y="11.8" width="8" height="2" rx="0.5" fill="currentColor" stroke="none" opacity={0.35} />
        </svg>
      );
    case "outline":
      return (
        <svg {...common}>
          <rect x="2.8" y="3" width="12.4" height="12" rx="1.5" />
          <path d="M6.4 3v12M8.6 6.4h4M8.6 9h4M8.6 11.6h2.8" />
        </svg>
      );
    case "ruler":
      return (
        <svg {...common}>
          <path d="M3 3h12v4H7v8H3V3Z" />
          <path d="M6.5 3v1.8M9.5 3v1.8M12.5 3v1.8M3 9.5h1.8M3 12.5h1.8" strokeWidth={1.1} />
        </svg>
      );
    case "columns":
      return (
        <svg {...common}>
          <path d="M3 4.5h4.8M3 7.5h4.8M3 10.5h4.8M3 13.5h4.8" />
          <path d="M10.2 4.5H15M10.2 7.5H15M10.2 10.5H15M10.2 13.5H15" />
        </svg>
      );
    case "watermark":
      return (
        <svg {...common}>
          <path d="M5.2 13 9 4.2 12.8 13M6.6 10.2h4.8" />
          <path d="M2.6 14.8c2-.8 4 .8 6 0s4 .8 6 0" strokeWidth={1.2} />
        </svg>
      );
    case "page-shading":
      return (
        <svg {...common}>
          <rect x="3" y="3" width="12" height="12" rx="1.6" />
          <path d="M4.2 13.8 13.8 4.2M4.2 9.4 9.4 4.2M8.6 13.8l5.2-5.2" strokeWidth={1.15} />
        </svg>
      );
    case "page-settings":
      return (
        <svg {...common}>
          <rect x="3.2" y="2.8" width="10.4" height="12.4" rx="1.4" />
          <circle cx="12.8" cy="12.4" r="2.2" fill="var(--oo-color-surface, #fff)" />
          <circle cx="12.8" cy="12.4" r="0.6" fill="currentColor" stroke="none" />
        </svg>
      );
    case "caption":
      return (
        <svg {...common}>
          <rect x="2.8" y="3" width="12.4" height="8.6" rx="1.4" />
          <path d="M5 14.4h8M5.8 6.4h6.4M5.8 8.8h4" />
        </svg>
      );
    case "word-count":
      return (
        <svg {...common}>
          <rect x="2.8" y="3" width="12.4" height="12" rx="1.6" />
          <text x="4.3" y="10.6" fill="currentColor" stroke="none" fontSize="6.6" fontWeight="700" fontFamily="sans-serif">123</text>
          <path d="M5 12.6h8" strokeWidth={1.1} />
        </svg>
      );
    case "new-comment":
      return (
        <svg {...common}>
          <path d="M3 4.2a1.4 1.4 0 0 1 1.4-1.4h9.2A1.4 1.4 0 0 1 15 4.2v7.2a1.4 1.4 0 0 1-1.4 1.4H8l-3 2.6v-2.6H4.4A1.4 1.4 0 0 1 3 11.4V4.2Z" />
          <path d="M9 5.6v4.4M6.8 7.8h4.4" />
        </svg>
      );
    case "show-markup":
      return (
        <svg {...common}>
          <path d="M3 4.2a1.4 1.4 0 0 1 1.4-1.4h9.2A1.4 1.4 0 0 1 15 4.2v7.2a1.4 1.4 0 0 1-1.4 1.4H8l-3 2.6v-2.6H4.4A1.4 1.4 0 0 1 3 11.4V4.2Z" />
          <path d="M6 6.8h6M6 9.4h4" />
        </svg>
      );
    case "track-changes":
      return (
        <svg {...common}>
          <rect x="3" y="2.8" width="10.8" height="12.4" rx="1.4" />
          <path d="M5.6 6.2h5.2M5.6 9.2h3.2" />
          <path d="m10.8 13.8 4-4-1.4-1.4-4 4-.4 1.8 1.8-.4Z" fill="var(--oo-color-surface, #fff)" />
        </svg>
      );
    case "markup-options":
      return (
        <svg {...common}>
          <rect x="3" y="2.8" width="10.8" height="12.4" rx="1.4" />
          <path d="M5.6 6.4h5.4M5.6 9.2h3.4" />
          <circle cx="13" cy="12.8" r="2.1" fill="var(--oo-color-surface, #fff)" />
        </svg>
      );
    case "accept-change":
      return (
        <svg {...common}>
          <rect x="3" y="2.8" width="12" height="12.4" rx="1.5" />
          <path d="m6.2 9.2 2 2 3.8-4.2" />
        </svg>
      );
    case "reject-change":
      return (
        <svg {...common}>
          <rect x="3" y="2.8" width="12" height="12.4" rx="1.5" />
          <path d="m6.6 6.8 4.8 4.8M11.4 6.8l-4.8 4.8" />
        </svg>
      );
    case "prev-change":
      return (
        <svg {...common}>
          <rect x="3.2" y="3" width="11.6" height="12" rx="1.4" />
          <path d="M11.4 9H6.6M8.6 7l-2 2 2 2" />
        </svg>
      );
    case "next-change":
      return (
        <svg {...common}>
          <rect x="3.2" y="3" width="11.6" height="12" rx="1.4" />
          <path d="M6.6 9h4.8M9.4 7l2 2-2 2" />
        </svg>
      );
    case "restrict-edit":
      return (
        <svg {...common}>
          <rect x="4" y="8" width="10" height="7" rx="1.4" />
          <path d="M6.4 8V5.8a2.6 2.6 0 0 1 5.2 0V8M9 10.6v1.8" />
        </svg>
      );
    case "fullscreen":
      return (
        <svg {...common}>
          <path d="M3.2 6.8V3.2h3.6M14.8 6.8V3.2h-3.6M3.2 11.2v3.6h3.6M14.8 11.2v3.6h-3.6" />
        </svg>
      );
    case "web-layout":
      return (
        <svg {...common}>
          <circle cx="9" cy="9" r="6" />
          <ellipse cx="9" cy="9" rx="2.8" ry="6" />
          <path d="M3.2 9h11.6" />
        </svg>
      );
    case "continuous-view":
      return (
        <svg {...common}>
          <rect x="3.4" y="2.6" width="11.2" height="12.8" rx="1.4" />
          <circle cx="6.5" cy="9" r="0.8" fill="currentColor" stroke="none" />
          <circle cx="9" cy="9" r="0.8" fill="currentColor" stroke="none" />
          <circle cx="11.5" cy="9" r="0.8" fill="currentColor" stroke="none" />
        </svg>
      );
    case "paginated-view":
      return (
        <svg {...common}>
          <path d="M4.2 2.8h9.6v4.6H4.2V2.8Z" />
          <path d="M4.2 10.6h9.6v4.6H4.2v-4.6Z" />
        </svg>
      );
    case "zoom-pct":
      return (
        <svg {...common}>
          <rect x="2.8" y="3" width="12.4" height="12" rx="1.6" />
          <path d="M6.2 11.8 11.8 6.2" />
          <circle cx="6.6" cy="6.6" r="1" />
          <circle cx="11.4" cy="11.4" r="1" />
        </svg>
      );
    case "zoom-100":
      return (
        <svg {...common}>
          <rect x="2.8" y="3" width="12.4" height="12" rx="1.6" />
          <text x="4.1" y="11.2" fill="currentColor" stroke="none" fontSize="6.4" fontWeight="700" fontFamily="sans-serif">100</text>
        </svg>
      );
    case "present":
      return (
        <svg {...common}>
          <rect x="2.6" y="3.2" width="12.8" height="9.2" rx="1.4" />
          <path d="M9 12.4v2.8M6.2 15.2h5.6" />
          <path d="M7.8 6.2 11 7.8 7.8 9.4V6.2Z" fill="currentColor" stroke="none" />
        </svg>
      );
    case "preferences":
      return (
        <svg {...common}>
          <path d="M9 2.8 14.4 5.9v6.2L9 15.2 3.6 12.1V5.9L9 2.8Z" />
          <circle cx="9" cy="9" r="2.2" />
        </svg>
      );
    case "theme":
      return <svg {...common}><path d="M9 2a7 7 0 1 0 0 14c2.3 0 2.5-1.5 1.6-2.6s-.1-2.2 1.2-2.2H14C18.3 11.2 16.5 2 9 2Z"/><path strokeWidth="2.3" d="M5 8h.1M8 5.6h.1M12 6.3h.1"/></svg>;
    case "decoration":
      return <svg {...common}><path d="M6 2.5a3.1 3.1 0 0 0 6 0l4.8 2.6-1.9 4-1.6-.9v7.3H4.7V8.2l-1.6.9-1.9-4Z" /></svg>;
    case "smart-invert":
      return (
        <svg {...common}>
          <path d="M13.6 11.2A5.2 5.2 0 0 1 6.8 4.4a5.4 5.4 0 1 0 6.8 6.8Z" />
        </svg>
      );
    case "proofread":
      return (
        <svg {...common}>
          <rect x="3" y="3" width="12" height="12" rx="2" />
          <path d="M5.6 7.5h4.2M5.6 10.6h2.6" />
          <path d="m10.4 11.4 1.3 1.3 2.5-2.8" />
        </svg>
      );
    case "translate":
      return (
        <svg {...common}>
          <path d="M3 5.2h6.2M6.1 3.4v1.8M4 5.2c.6 2.2 2 3.8 4.2 4.8M8.4 5.2c-.6 2.2-2.2 4-4.6 5" strokeWidth={1.25} />
          <path d="M10.2 14.6 12.5 9l2.3 5.6M10.9 13h3.2" strokeWidth={1.25} />
        </svg>
      );
    case "markdown":
      return (
        <svg {...common}>
          <rect x="2.6" y="3.8" width="12.8" height="10.4" rx="1.6" />
          <path d="M4.8 11.4V6.8l2 2.4 2-2.4v4.6M12.2 6.8v4.4M10.8 9.8l1.4 1.6 1.4-1.6" strokeWidth={1.2} />
        </svg>
      );
    case "image-to-doc":
      return (
        <svg {...common}>
          <rect x="3.2" y="2.8" width="11.6" height="12.4" rx="1.4" />
          <path d="M5.8 6.4 7 11.6 9 7.6l2 4 1.2-5.2" strokeWidth={1.25} />
        </svg>
      );
    case "resume":
      return (
        <svg {...common}>
          <rect x="3.4" y="2.6" width="11.2" height="12.8" rx="1.5" />
          <circle cx="9" cy="6.8" r="1.8" />
          <path d="M6.2 12.4c.5-1.4 1.5-2 2.8-2s2.3.6 2.8 2" />
        </svg>
      );
    case "letterhead":
      return (
        <svg {...common}>
          <rect x="3.2" y="2.6" width="11.6" height="12.8" rx="1.4" />
          <path d="M5.2 5.6h7.6" stroke="#D92027" strokeWidth={1.8} />
          <path d="M5.2 8.4h7.6M5.2 11.2h5.2" />
        </svg>
      );
    case "agency-single":
      return (
        <svg {...common}>
          <rect x="3" y="3" width="12" height="12" rx="1.4" />
          <path d="M8.5 9.8h4.2M9.5 12.2h3.2" />
        </svg>
      );
    case "agency-joint":
      return (
        <svg {...common}>
          <rect x="3" y="3" width="12" height="12" rx="1.4" />
          <path d="M5.2 9.5h3M9.8 9.5h3M7 12.2h4" />
        </svg>
      );
    case "colophon-single":
      return (
        <svg {...common}>
          <rect x="3" y="3" width="12" height="12" rx="1.4" />
          <path d="M4.8 12.2h8.4" strokeWidth={1.6} />
        </svg>
      );
    case "colophon-multi":
      return (
        <svg {...common}>
          <rect x="3" y="3" width="12" height="12" rx="1.4" />
          <path d="M4.8 10h8.4M4.8 12.6h8.4" />
        </svg>
      );
    case "gb-format":
      return (
        <svg {...common}>
          <rect x="3" y="2.8" width="12" height="12.4" rx="1.5" stroke="#D92027" />
          <path d="M5.4 6h7.2" stroke="#D92027" strokeWidth={1.6} />
          <path d="M6.8 9.2h5.8M5.4 11.8h7.2" />
        </svg>
      );
  }
}
