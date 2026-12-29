import { bodyFontSizePt } from "../typography/documentSizes.js";
import { underlineNames, spacingLabel } from "../blocks/characterStyles.js";
import {
  hasPresentation,
  type ReviewClearChange,
  type ReviewAlignment,
  type ReviewLayout,
  type ReviewInlineChange,
  reviewChangesValue,
  reviewValueAttributes,
  validReviewValue,
  type DocumentReviewAnchor,
  type ReviewFormatChange,
  type ReviewToggleChange,
  type ReviewValueAttribute,
  type ReviewValueChange,
} from "@open-office/schema/api";
import type { DocumentModel, InlineStyle, RichText } from "@open-office/schema/artifact";
import { isUnderlineStyle, parseInlineStyle } from "@open-office/schema/artifact";
import { displayFontLabel } from "../typography/fonts.js";
import { sliceRichText } from "../blocks/richText.js";
import { units } from "./mixedDocumentSelection.js";

export type FormatAttribute = ReviewToggleChange["attribute"];
export interface FormatReviewActions {
  suggest: (attribute: FormatAttribute | "clearFormat" | ReviewAlignment | { field: keyof ReviewLayout; amount: number }) => void;
  apply: (attrs: Record<string, unknown>) => void;
}
export const formatLabels = { bold: "加粗", italic: "斜体", underline: "下划线", strikethrough: "删除线" };
export const formatAttributes = Object.keys(formatLabels) as FormatAttribute[];
const valueLabels = {
  fontFamily: "字体",
  fontSize: "字号",
  color: "字体颜色",
  highlight: "文字高亮",
  shading: "底纹颜色",
  letterSpacing: "字符间距",
  charScale: "字符缩放",
  verticalAlign: "上下标",
};
export function reviewLayout({lineHeight,indentStart,spacingBefore,spacingAfter}: ReviewLayout): ReviewLayout {
  return {lineHeight,indentStart,spacingBefore,spacingAfter};
}

export function formatDescription(format: ReviewFormatChange) {
  if (format.attribute === "paragraphLayout") {
    if (format.field === "lineHeight") return "行距改为 " + format.value[0] + " 倍";
    if (format.listStep) return format.listStep > 0 ? "增加列表层级" : "减少列表层级";
    if (format.field === "indentStart") return format.value.some((n,i) => n > format.original[i].indentStart) ? "增加缩进" : "减少缩进";
    return format.field === "spacingBefore" ? "段前增加间距" : "段后增加间距";
  }
  if ("enabled" in format) return (format.enabled ? "" : "取消") + formatLabels[format.attribute];
  if (format.attribute === "paragraphAlignment") {
    const { align, wordBreak } = format.value;
    return "段落" + (wordBreak ? "分散对齐" : { left: "左对齐", center: "居中对齐", right: "右对齐", justify: "两端对齐" }[align]);
  }
  if (format.attribute === "clearFormat") return "清除格式";
  const { attribute, value } = format;
  if (attribute === "fontSizeStep") return value === 1 ? "增大字号" : "减小字号";
  if (attribute === "underlineStyle") {
    if (!isUnderlineStyle(value)) return "取消下划线";
    return "下划线改为" + underlineNames[value];
  }
  if (attribute === "fontFamily" && typeof value === "string") return "字体改为 " + displayFontLabel(value);
  if (value === null)
    return (
      (["fontFamily", "fontSize", "letterSpacing", "charScale"].includes(attribute) ? "恢复默认" : "清除") +
      valueLabels[attribute]
    );
  if (attribute === "verticalAlign") return value === "superscript" ? "上标" : value === "subscript" ? "下标" : "基线";
  if (attribute === "letterSpacing" && typeof value === "number") {
    return "字符间距改为 " + spacingLabel(value);
  }
  const unit = attribute === "fontSize" ? " 磅" : attribute === "charScale" ? "%" : "";
  return valueLabels[attribute] + "改为 " + value + unit;
}

export function reviewContents(model: DocumentModel) {
  return new Map(
    units(model).map(({ target, content }) => [JSON.stringify([target.blockId, target.rowId, target.cellId]), content]),
  );
}
export function selectedRuns(contents: ReturnType<typeof reviewContents>, anchor: DocumentReviewAnchor) {
  return anchor.ranges.flatMap((r) => {
    const source = contents.get(JSON.stringify([r.blockId, r.rowId, r.cellId]));
    return source && r.end > r.start ? sliceRichText(source, r.start, r.end).runs : [];
  });
}

type Runs = ReturnType<typeof selectedRuns>;
export function toggleFormat(runs: Runs, attribute: FormatAttribute): ReviewToggleChange {
  const original = runs.map((run) => (run.style[attribute] ? "1" : "0").repeat(run.end - run.start)).join("");
  return { attribute, original, enabled: original.includes("0") };
}

function originalValues(runs: Runs, attribute: ReviewValueAttribute) {
  const original: ReviewValueChange["original"] = [];
  const key = attribute === "fontSizeStep" ? "fontSize" : attribute;
  for (const run of runs) {
    const value =
      key === "underlineStyle"
        ? run.style.underline
          ? (run.style.underlineStyle ?? "solid")
          : null
        : (run.style[key] ?? null);
    const count = run.end - run.start;
    const last = original.at(-1);
    if (last && last.value === value) last.count += count;
    else original.push({ count, value });
  }
  return original;
}

export function valueFormat(runs: Runs, attrs: Record<string, unknown>): ReviewValueChange | null {
  const attribute = reviewValueAttributes.find((key) => Object.hasOwn(attrs, key));
  if (!attribute || Object.keys(attrs).length !== 1) return null;
  const value = attrs[attribute];
  if (!validReviewValue(attribute, value)) return null;
  const format = { attribute, value, original: originalValues(runs, attribute) };
  return reviewChangesValue(format) ? format : null;
}
export function clearFormat(runs: Runs): ReviewClearChange | null {
  if (!runs.some(run => hasPresentation(run.style))) return null;
  const original: ReviewClearChange["original"] = [];
  for (const run of runs) {
    const style = parseInlineStyle({ ...run.style, link: null });
    const count = run.end - run.start;
    const last = original.at(-1);
    if (last && JSON.stringify(last.style) === JSON.stringify(style)) last.count += count;
    else original.push({ count, style });
  }
  return { attribute: "clearFormat", original };
}

export function paragraphStyles(model: DocumentModel) {
  return new Map(model.blocks.filter(b => b.content).map(b => [b.id, b.presentation]));
}

export function selectedAlignments(styles: ReturnType<typeof paragraphStyles>, anchor: DocumentReviewAnchor) {
  const original: ReviewAlignment[] = [];
  for (const range of anchor.ranges) {
    const style = styles.get(range.blockId);
    if (!style || range.cellId != null || range.rowId != null) return null;
    original.push({ align: style.align, wordBreak: style.wordBreak });
  }
  return original;
}

export function matchesFormat(runs: Runs, format: ReviewInlineChange) {
  if (format.attribute === "clearFormat") return JSON.stringify(clearFormat(runs)?.original) === JSON.stringify(format.original);
  if ("enabled" in format) return toggleFormat(runs, format.attribute).original === format.original;
  const actual = originalValues(runs, format.attribute);
  return (
    actual.length === format.original.length &&
    actual.every(({ count, value }, i) => count === format.original[i].count && value === format.original[i].value)
  );
}

function applyFormat(style: InlineStyle, format: ReviewToggleChange | ReviewValueChange) {
  if ("enabled" in format) {
    style[format.attribute] = format.enabled;
    if (format.attribute === "underline" && !format.enabled) {
      delete style.underlineStyle;
      delete style.underlineColor;
    }
    if (format.attribute === "strikethrough" && !format.enabled) delete style.doubleStrike;
  } else if (format.attribute === "underlineStyle") {
    style.underline = isUnderlineStyle(format.value);
    if (!style.underline) delete style.underlineColor;
    if (isUnderlineStyle(format.value) && format.value !== "solid") style.underlineStyle = format.value;
    else delete style.underlineStyle;
  } else if (format.attribute === "fontSizeStep") {
    const current = style.fontSize ?? bodyFontSizePt;
    style.fontSize = Math.fround(Math.min(512, Math.max(Math.min(1, current), Math.fround(current) + Number(format.value))));
  } else {
    Object.assign(style, { [format.attribute]: format.value });
  }
}
export function formattedSlice(source: RichText, formats: ReviewInlineChange[]): RichText {
  return {
    text: source.text,
    runs: source.runs.map((run) => {
      let style = { ...run.style };
      for (const format of formats) {
        if (format.attribute === "clearFormat") style = parseInlineStyle({ link: style.link });
        else applyFormat(style, format);
      }
      return { ...run, style };
    }),
  };
}
