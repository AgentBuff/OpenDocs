import { isCharacterEnclosure, isPhonetic, isUnderlineStyle, parseInlineLink, type InlineStylePatch, type VerticalAlign } from "@open-office/schema/artifact";

// Clear character presentation without dropping a link or changing cell layout.
export const CLEAR_INLINE_FORMAT = {
  bold: null, italic: null, underline: null, underlineStyle: null, underlineColor: null, doubleStrike: null, enclosure: null, phonetic: null, fontCaps: null,
  letterSpacing: null, charScale: null, snapToGrid: null, strikethrough: null,
  fontFamily: null, westernFontFamily: null, fontSize: null, color: null, highlight: null, shading: null, verticalAlign: null,
} satisfies InlineStylePatch;

export function toInlineStylePatch(attrs: Record<string, unknown>, strict = false): InlineStylePatch | null {
  const patch: InlineStylePatch = {};
  for (const [key, value] of Object.entries(attrs)) {
    switch (key) {
      case "bold":
      case "italic":
      case "underline":
      case "doubleStrike":
      case "snapToGrid":
      case "strikethrough":
        if (value !== null && typeof value !== "boolean") return null;
        patch[key] = value;
        break;
      case "fontFamily":
      case "westernFontFamily":
      case "underlineColor":
      case "color":
      case "highlight":
      case "shading":
        if (value !== null && typeof value !== "string") return null;
        patch[key] = value;
        break;
      case "enclosure":
        if (value !== null && !isCharacterEnclosure(value)) return null;
        patch.enclosure = value;
        break;
      case "phonetic":
        if (value !== null && !isPhonetic(value)) return null;
        patch.phonetic = value;
        break;
      case "fontCaps":
        if (value !== null && value !== "allCaps" && value !== "smallCaps") return null;
        patch.fontCaps = value;
        break;
      case "underlineStyle":
        if (value !== null && !isUnderlineStyle(value)) return null;
        patch.underlineStyle = value;
        break;
      case "fontSizeStep":
        if (value !== 1 && value !== -1) return null;
        patch.fontSizeStep = value;
        break;
      case "letterSpacing":
      case "charScale":
      case "fontSize":
        if (value !== null && (typeof value !== "number" || !Number.isFinite(value))) return null;
        patch[key] = value;
        break;
      case "link":
        try { patch.link = value === null ? null : parseInlineLink(value); } catch { return null; }
        break;
      case "verticalAlign": {
        const align = readVerticalAlign(value);
        if (align === undefined) return null;
        patch.verticalAlign = align;
        break;
      }
      default:
        if (strict) return null;
        // Future/extension attrs remain opaque in the snapshot but are not
        // allowed to leak into this typed command. The painter simply copies
        // the supported presentation subset.
        continue;
    }
  }
  return Object.keys(patch).length > 0 ? patch : null;
}

/** Narrow an opaque painter attribute to the schema's tri-state align slot. */
function readVerticalAlign(value: unknown): VerticalAlign | null | undefined {
  if (value === null) return null;
  if (value === "baseline" || value === "superscript" || value === "subscript") return value;
  return undefined;
}
