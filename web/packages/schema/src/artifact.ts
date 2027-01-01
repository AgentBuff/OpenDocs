/**
 * 版本化 Artifact 协议的浏览器边界。
 *
 * Rust `oo-schema` 是持久化格式的权威实现；这里不复制编辑逻辑，只提供 TS 的静态
 * 消费类型和运行时入口校验。所有来自网络的快照都应先经过 `parseSnapshot`，再交给
 * editor/renderer，避免把不可信 JSON 直接当成已校验模型使用。
 */

import { webLink, validLinkTooltip } from "./web-link.js";
export { webLink, validLinkTooltip };
import { parsePresentationV5Deck, type PresentationV5Deck } from "./presentation-v5.js";
import type {
  ArtifactCommandEnvelope,
  ArtifactKind,
  CommitResult,
  DomainEventRecord,
  EntityRef,
  MutationRecord,
  TransactionOrigin,
} from "./protocol.generated.js";

// 协议 wire 类型由 Rust 契约生成(ADR-0010)，此处仅转发以保持子路径导入兼容。
export type {
  ArtifactCommandEnvelope,
  ArtifactKind,
  CommandRecord,
  CommitResult,
  DomainEventRecord,
  EntityRef,
  Invalidation,
  MutationRecord,
  OperationRecord,
  TransactionOrigin,
} from "./protocol.generated.js";

/** Runtime accepts this version only; older snapshots must go through the offline migrator. */
export const CURRENT_SCHEMA_VERSION = 36;

export interface DocumentGrid {
  linePitchTwips?: number;
  /** Extra character advance in 1/4096 pt. */
  charSpace?: number;
}

export interface ArtifactPageSetup {
  grid?: DocumentGrid;
  width: number;
  height: number;
  marginTop: number;
  marginRight: number;
  marginBottom: number;
  marginLeft: number;
}

export interface InlineRun {
  start: number;
  end: number;
  style: InlineStyle;
}

export type Color = string;
export type VerticalAlign = "baseline" | "superscript" | "subscript";

/** Strict renderer-independent inline presentation. Unknown fields are rejected at the API boundary. */
export type InlineLink = { type: "external"; url: string } | { type: "reference"; targetId: string };
export type FontCaps = "allCaps" | "smallCaps";
export type UnderlineStyle = "solid" | "double" | "thick" | "dotted" | "dashed" | "dotDash" | "dotDotDash" | "wavy" | "doubleWavy";

export function isUnderlineStyle(value: unknown): value is UnderlineStyle {
  return value === "solid" || value === "double" || value === "dotted" || value === "dashed" || value === "wavy"
    || value === "thick" || value === "dotDash" || value === "dotDotDash" || value === "doubleWavy";
}

export interface CharacterEnclosure {
  shape: "circle" | "square" | "triangle" | "diamond";
  size: "shrink" | "enlarge";
  pair?: boolean;
}

export function isCharacterEnclosure(value: unknown): value is CharacterEnclosure {
  if (!value || typeof value !== "object" || Array.isArray(value)) return false;
  const data = value as Record<string,unknown>;
  return Object.keys(data).every(key => ["shape", "size", "pair"].includes(key)) &&
    (data.shape === "circle" || data.shape === "square" || data.shape === "triangle" || data.shape === "diamond") &&
    (data.size === "shrink" || data.size === "enlarge") && (data.pair === undefined || typeof data.pair === "boolean");
}

export interface InlineStyle {
  bold: boolean;
  italic: boolean;
  underline: boolean;
  underlineStyle?: UnderlineStyle | null;
  underlineColor?: string | null;
  westernFontFamily?: string | null;
  enclosure?: CharacterEnclosure | null;
  phonetic?: string | null;
  fontCaps?: FontCaps | null;
  letterSpacing?: number | null;
  charScale?: number | null;
  snapToGrid?: boolean;
  strikethrough: boolean;
  doubleStrike?: boolean;
  fontFamily: string | null;
  /** Document type size in points. Character spacing is still in CSS pixels. */
  fontSize: number | null;
  color: Color | null;
  highlight: Color | null;
  shading?: Color | null;
  verticalAlign: VerticalAlign | null;
  link?: InlineLink | null;
}

export interface RichText {
  text: string;
  runs: InlineRun[];
}

/** A half-open Unicode scalar range inside one block's RichText. */
export interface TextRange {
  start: number;
  end: number;
}

/** Tri-state inline style patch: omitted keeps a field, null clears it. */
export interface InlineStylePatch {
  phoneticReadings?: (string | null)[];
  bold?: boolean | null;
  italic?: boolean | null;
  underline?: boolean | null;
  underlineStyle?: UnderlineStyle | null;
  underlineColor?: string | null;
  westernFontFamily?: string | null;
  enclosure?: CharacterEnclosure | null;
  phonetic?: string | null;
  fontCaps?: FontCaps | null;
  letterSpacing?: number | null;
  charScale?: number | null;
  snapToGrid?: boolean | null;
  strikethrough?: boolean | null;
  doubleStrike?: boolean | null;
  fontFamily?: string | null;
  fontSize?: number | null;
  fontSizeStep?: -1 | 1;
  color?: string | null;
  highlight?: string | null;
  shading?: string | null;
  verticalAlign?: VerticalAlign | null;
  link?: InlineLink | null;
}

export type KnownDocumentBlockKind =
  | { type: "paragraph" }
  | { type: "heading"; level: number }
  | { type: "quote" }
  | { type: "code" }
  | { type: "attachment" }
  | { type: "image" }
  | { type: "table" }
  | { type: "callout" }
  | { type: "todo" }
  | { type: "divider" }
  | { type: "page" }
  | { type: "columns" }
  | { type: "column" }
  | { type: "link" }
  | { type: "extension"; typeId: string };

/** Future block kinds keep their original object instead of being silently flattened. */
export interface UnknownDocumentBlockKind {
  type: string;
  [key: string]: unknown;
}

export type DocumentBlockKind = KnownDocumentBlockKind | UnknownDocumentBlockKind;

export interface AttachmentBlock {
  assetId: string;
  fileName: string;
  size: number;
}

export interface ImageBlock {
  assetId: string;
  alt: string;
  originalAssetId: string | null;
  transform: ImageTransform;
  size: ImageSize;
  placement: ImagePlacement;
  caption: string;
}

/** Persisted display size. Null preserves the intrinsic image dimension. */
export interface ImageSize {
  width: number | null;
  height: number | null;
  lockAspectRatio: boolean;
}

/** Flow-relative image placement. It is persistent domain state, never a renderer-only offset. */
export interface ImagePlacement {
  wrapSide?: "left" | "right";
  offsetX: number;
  offsetY: number;
}

export interface ImageTransform {
  crop: ImageCrop;
  flipHorizontal: boolean;
  flipVertical: boolean;
}

export interface ImageCrop {
  top: number;
  right: number;
  bottom: number;
  left: number;
}

export const DEFAULT_IMAGE_TRANSFORM: Readonly<ImageTransform> = Object.freeze({
  crop: Object.freeze({ top: 0, right: 0, bottom: 0, left: 0 }),
  flipHorizontal: false,
  flipVertical: false,
});

export function defaultImageTransform(): ImageTransform {
  return { crop: { ...DEFAULT_IMAGE_TRANSFORM.crop }, flipHorizontal: false, flipVertical: false };
}

/** Todo completion is persisted block data, never renderer state or a free attribute. */
export interface TodoBlock {
  checked: boolean;
}

export interface TableColumn {
  id: string;
  width: number | null;
}

export interface TableCellImage {
  assetId: string;
  alt: string;
  width: number | null;
  height: number | null;
}

export interface TableCell {
  id: string;
  /** In reading order, bound to U+FFFC scalars in content.text. */
  images?: TableCellImage[];
  content: RichText;
  style?: TableCellStyle;
}

export interface TableCellStyle {
  defaultTextStyle?: InlineStyle | null;
  fillColor?: string;
  horizontalAlign?: "left" | "center" | "right";
  verticalAlign?: "top" | "middle" | "bottom";
  borders?: TableBorderEdges;
}

export type TableBorderStyle = "solid" | "dashed" | "dotted" | "double";

export interface TableBorder {
  style: TableBorderStyle;
  color: string;
  width: number;
}

export interface TableBorderEdges {
  top?: TableBorder;
  right?: TableBorder;
  bottom?: TableBorder;
  left?: TableBorder;
  diagonalDown?: TableBorder;
  diagonalUp?: TableBorder;
}

/** Edge-level command patch: omitted leaves an edge untouched, null clears it. */
export interface TableBorderPatch {
  top?: TableBorder | null;
  right?: TableBorder | null;
  bottom?: TableBorder | null;
  left?: TableBorder | null;
  diagonalDown?: TableBorder | null;
  diagonalUp?: TableBorder | null;
}

/**
 * A grid-aware border operation. Unlike an edge patch, a preset understands
 * the selection boundary, so "outer" and "inside" never spill to cells
 * outside the selected stable-id range.
 */
export type TableBorderPreset =
  | "top"
  | "right"
  | "bottom"
  | "left"
  | "none"
  | "all"
  | "outer"
  | "inner"
  | "innerHorizontal"
  | "innerVertical"
  | "diagonalDown"
  | "diagonalUp";

export interface TableRow {
  id: string;
  height: number | null;
  cells: TableCell[];
}

export interface TableBlock {
  columns: TableColumn[];
  rows: TableRow[];
  mergedRanges: TableRange[];
}

export interface TableRange {
  startRowId: string;
  endRowId: string;
  startColumnId: string;
  endColumnId: string;
}

/** Code language/theme ids are registry keys, not a closed enum. Unknown keys are preserved so
 * adding a grammar or theme does not require a schema version bump. */
export type BuiltInCodeLanguage =
  | "plainText"
  | "javascript"
  | "typescript"
  | "rust"
  | "python"
  | "java"
  | "json"
  | "html"
  | "css"
  | "sql"
  | "bash"
  | "markdown";
export type CodeLanguage = BuiltInCodeLanguage | (string & {});
export type CodeTheme = string & {};
export type CodeIndentMode = "spaces" | "tabs";

export interface CodeBlockConfig {
  title: string;
  language: CodeLanguage;
  theme: CodeTheme;
  /** Editable viewport height in CSS pixels; the code block body scrolls beyond this height. */
  height: number;
  showLineNumbers: boolean;
  wrap: boolean;
  indentMode: CodeIndentMode;
  indentWidth: 2 | 4 | 8;
  fontSize: number;
}

export const DEFAULT_CODE_BLOCK_CONFIG: Readonly<CodeBlockConfig> = Object.freeze({
  title: "",
  language: "plainText",
  theme: "light",
  height: 200,
  showLineNumbers: true,
  wrap: false,
  indentMode: "spaces",
  indentWidth: 2,
  fontSize: 14,
});

export function defaultCodeBlockConfig(): CodeBlockConfig {
  return { ...DEFAULT_CODE_BLOCK_CONFIG };
}

export interface LinkBlock {
  url: string;
}

export type BlockAlignment = "left" | "center" | "right" | "justify";
export type ListKind = "bullet" | "ordered";

export const bulletMarkers = ["circle", "square", "diamond", "arrow", "check", "star", "dash"] as const;
export const orderedMarkers = ["decimalParen", "decimalParentheses", "chinese", "chineseParentheses", "upperAlpha", "lowerAlpha", "circled"] as const;
export type ListMarker = typeof bulletMarkers[number] | typeof orderedMarkers[number];

export const listFormats = ["decimal","upperRoman","lowerRoman","upperLetter","lowerLetter","decimalEnclosedCircle","chineseCounting","bullet","none"] as const;
export interface ListLevel {
  format: typeof listFormats[number];
  pattern: string;
  start: number;
  legal: boolean;
  align: "left" | "center" | "right";
  suffix: "tab" | "space" | "nothing";
  indent: number;
  textIndent: number;
  tab?: number;
  font?: string;
  color?: string;
  sizePt?: number;
  bold: boolean;
  italic: boolean;
}
export interface ListPresentation {
  continuePrevious?: boolean;
  levels?: ListLevel[];
  marker?: ListMarker;
  kind: ListKind;
  level: number;
}

export interface ParagraphStyleRef {
  name: string;
}

export const lineTextAlignments = ["top", "center", "baseline", "bottom", "auto"] as const;
export type LineTextAlignment = (typeof lineTextAlignments)[number];
export function parseLineTextAlignment(value: unknown): LineTextAlignment {
  const match = lineTextAlignments.find(item => item === value);
  if (!match) throw new Error("textAlignment 必须是有效的行内文本对齐方式");
  return match;
}
export type ParagraphSpacing = number | "auto" | { lineHundredths: number };
export type LineHeight = number | { rule: "exact" | "atLeast"; twips: number };

export interface BlockPresentation {
  align: BlockAlignment;
  list: ListPresentation | null;
  indentStart: number;
  indentEnd: number;
  /** First-line indent in `em` units. Independent from the block `indentStart`. */
  firstLineIndent: number;
  /** Hanging indent in `em` units. Rendered as `text-indent: -hanging em`. */
  hangingIndent: number;
  spacingBefore: ParagraphSpacing;
  spacingAfter: ParagraphSpacing;
  tabStops?: ParagraphTabStop[];
  lineHeight: LineHeight;
  /** Absent inherits the heading style, zero denotes body text. */
  outlineLevel?: number;
  keepNext?: boolean;
  widowControl?: boolean;
  contextualSpacing?: boolean;
  snapToGrid?: boolean;
  kinsoku?: boolean;
  wrapLatin?: boolean;
  autoSpaceLatin?: boolean;
  autoSpaceDigits?: boolean;
  textAlignment?: LineTextAlignment;

  namedStyle: ParagraphStyleRef | null;
  /** Force a page break immediately before this block. */
  pageBreakBefore: boolean;
  /** Keep all of the block's lines on the same page (CSS `break-inside: avoid`). */
  keepLines: boolean;
  /** Allow CJK line-breaking rules to fold punctuation onto the next line. */
  wordBreak: boolean;
}

export interface BlockExtension {
  typeId: string;
  raw: unknown;
}

export type BlockData =
  | { type: "none" }
  | { type: "attachment"; data: AttachmentBlock }
  | { type: "image"; data: ImageBlock }
  | { type: "table"; data: TableBlock }
  | { type: "code"; data: CodeBlockConfig }
  | { type: "todo"; data: TodoBlock }
  | { type: "link"; data: LinkBlock }
  | { type: "extension"; data: BlockExtension };

export interface DocumentBlock {
  id: string;
  kind: DocumentBlockKind;
  presentation: BlockPresentation;
  content: RichText | null;
  children: string[];
  data: BlockData;
}

export interface DocumentModel {
  root: string[];
  blocks: DocumentBlock[];
  pageSetup: ArtifactPageSetup | null;
  pageSemantics: DocumentPageSemantics;
  references: DocumentReferences;
}

export interface DocumentBookmark { id: string; name: string; blockId: string }
export interface DocumentCaption { chapterLevel?: number; chapterSeparator?: string; hideLabel?: boolean; id: string; targetBlockId: string; blockId: string; label: string }
export type ReferenceDisplay = "text" | "number" | "labelAndNumber";
export interface DocumentCrossReference { id: string; blockId: string; targetId: string; display: ReferenceDisplay }
export interface DocumentReferences { bookmarks: DocumentBookmark[]; captions: DocumentCaption[]; crossReferences: DocumentCrossReference[] }

export type ColumnPreset = "single" | "two" | "three" | "left" | "right";
export interface CustomColumns {
  widths: [number, number, number];
  gapTwips: number;
  separator: boolean;
}
export type PageColumns = ColumnPreset | { custom: CustomColumns };
export interface DocumentWatermark {
  text: string;
  color: string;
  density: "sparse" | "dense";
  opacity: number;
}
export interface DocumentPageAppearance {
  columns: PageColumns;
  shading: string;
  watermark: DocumentWatermark | null;
}

export interface DocumentPageSemantics {
  defaultTabStopTwips?: number;
  appearance?: DocumentPageAppearance;
  sections: DocumentSection[];
  footnotes: DocumentNote[];
  endnotes: DocumentNote[];
}

export type SectionBreak = "continuous" | "nextPage" | "nextColumn" | "oddPage" | "evenPage";
export function parseSectionBreak(value: unknown): SectionBreak {
  if (value === "continuous" || value === "nextPage" || value === "nextColumn" || value === "oddPage" || value === "evenPage") return value;
  throw new Error("分节符类型无效");
}
export interface DocumentSection {
  breakType?: SectionBreak;
  columns?: PageColumns;
  id: string;
  startBlockId: string;
  pageSetup: ArtifactPageSetup | null;
  header: DocumentHeaderFooter | null;
  footer: DocumentHeaderFooter | null;
  pageNumbering: DocumentPageNumbering | null;
}

export interface DocumentHeaderFooter {
  default: HeaderFooterContent;
  firstPage: HeaderFooterContent | null;
  evenPages: HeaderFooterContent | null;
}

export interface HeaderFooterContent {
  segments: HeaderFooterSegment[];
}

export type HeaderFooterSegment =
  | { type: "text"; content: RichText }
  | { type: "pageNumber" }
  | { type: "pageCount" };

export type PageNumberFormat = "decimal" | "upperRoman" | "lowerRoman" | "upperLetter" | "lowerLetter";

export interface DocumentPageNumbering {
  startAt: number;
  format: PageNumberFormat;
}

export interface DocumentTextAnchor {
  blockId: string;
  rowId: string | null;
  cellId: string | null;
  start: number;
  end: number;
}

export interface DocumentNote {
  id: string;
  anchor: DocumentTextAnchor;
  content: RichText[];
}

export interface SpreadsheetModel {
  metadata: SpreadsheetMetadata;
  sheets: SheetModel[];
}

export interface SheetModel {
  id: string;
  name: string;
  cells: CellModel[];
  metadata: SheetMetadata;
}

export interface SheetLink {
  sheetId: string;
  range: GridRange;
}

export interface CellLinkTarget extends SheetLink {
  namedRange?: Pick<SpreadsheetNamedRange, "name" | "scopeSheetId">;
}

type CellAttributes = Record<string, unknown> & { hyperlink?: string; internalLink?: CellLinkTarget; linkTooltip?: string };

export function parseCellAttributes(value: unknown, name: string) {
  const attrs = asRecord(value, name);
  if ("linkTooltip" in attrs && (!validLinkTooltip(attrs.linkTooltip) || !("hyperlink" in attrs || "internalLink" in attrs))) {
    throw new Error(name + ".linkTooltip 链接提示无效");
  }
  if ("hyperlink" in attrs && (typeof attrs.hyperlink !== "string" || !webLink(attrs.hyperlink))) {
    throw new Error(`${name}.hyperlink 不是有效的网页地址`);
  }
  if ("internalLink" in attrs) {
    const target = asRecord(attrs.internalLink, name + ".internalLink");
    const sheetId = asNonEmptyString(target.sheetId, name + ".internalLink.sheetId");
    const range = parseGridRange(target.range, name + ".internalLink.range");
    const link: CellLinkTarget = { sheetId, range };
    if ("namedRange" in target) {
      const key = asRecord(target.namedRange, name + ".internalLink.namedRange");
      if (Object.keys(key).some(k => k !== "name" && k !== "scopeSheetId")) throw new Error(name + ".internalLink 命名区域无效");
      link.namedRange = {
        name: asNonEmptyString(key.name, name + ".internalLink.namedRange.name"),
        scopeSheetId: key.scopeSheetId == null ? null : asNonEmptyString(key.scopeSheetId, name + ".internalLink.namedRange.scopeSheetId"),
      };
    }
    if ("hyperlink" in attrs || Object.keys(target).length !== (link.namedRange ? 3 : 2) || range.endRow >= 1_048_576 || range.endColumn >= 16_384) {
      throw new Error(name + ".internalLink 表内链接无效");
    }
    return { ...attrs, internalLink: link } as CellAttributes;
  }
  return attrs as CellAttributes;
}

export interface CellModel {
  row: number;
  column: number;
  value?: unknown;
  /** Rust 端 Option::None 在 wire 上是显式 null，因此允许 null 形态。 */
  formula?: string | null;
  attrs: CellAttributes;
  style?: CellStyle | null;
}

export type CalculationMode = "automatic" | "manual";
export type DateSystem = "excel1900" | "excel1904";
export type SheetVisibility = "visible" | "hidden" | "veryHidden";

export interface SpreadsheetMetadata {
  activeSheetId: string | null;
  calculationMode: CalculationMode;
  dateSystem: DateSystem;
  namedRanges: SpreadsheetNamedRange[];
}
export interface SpreadsheetNamedRange { name: string; scopeSheetId: string | null; sheetId: string; range: GridRange; }

export interface FreezePane {
  rows: number;
  columns: number;
}

export interface GridRange {
  startRow: number;
  startColumn: number;
  endRow: number;
  endColumn: number;
}

export type FilterPredicate =
  | { type: "values"; value: unknown[] }
  | { type: "contains"; value: string }
  | { type: "notContains"; value: string }
  | { type: "equals"; value: unknown }
  | { type: "notEquals"; value: unknown }
  | { type: "startsWith"; value: string }
  | { type: "endsWith"; value: string }
  | { type: "greaterThan"; value: number }
  | { type: "greaterThanOrEqual"; value: number }
  | { type: "lessThan"; value: number }
  | { type: "lessThanOrEqual"; value: number }
  | { type: "between"; value: { min: number; max: number } }
  | { type: "isBlank" }
  | { type: "isNotBlank" }
  | { type: "fillColor"; value: string | null }
  | { type: "fontColor"; value: string | null }
  | { type: "icon"; value: ConditionalIcon | null };

export interface FilterColumn {
  column: number;
  predicate: FilterPredicate;
}

export interface FilterSpec {
  range: GridRange;
  columns: FilterColumn[];
}

export type SortDirection = "ascending" | "descending";
export interface SortKey {
  column: number;
  direction: SortDirection;
}
export interface SortSpec {
  range: GridRange;
  keys: SortKey[];
}

export type ConditionalThreshold = { type: "min" | "max" } | { type: "num" | "percent" | "percentile"; value: number };
export const conditionalIcons = ["3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2", "3Signs", "3Symbols", "3Symbols2", "4Arrows", "4ArrowsGray", "4RedToBlack", "4Rating", "4TrafficLights", "5Arrows", "5ArrowsGray", "5Rating", "5Quarters"] as const;
export type ConditionalIcons = typeof conditionalIcons[number];
export type ConditionalIcon = { icons: ConditionalIcons; index: number };
export function parseConditionalIcon(raw: unknown): ConditionalIcon {
  const item = asRecord(raw,"条件格式图标");
  const icons = asString(item.icons,"图标集") as ConditionalIcons;
  const index = asNonNegativeInteger(item.index,"图标编号");
  if (!conditionalIcons.includes(icons) || index >= Number(icons[0])) throw new Error("图标与图标集不匹配");
  return { icons, index };
}
export type VisualPredicate =
  | { type: "colorScale"; value: { min: string; max: string; low?: ConditionalThreshold; high?: ConditionalThreshold;
      middle?: { color: string; threshold: ConditionalThreshold } } }
  | { type: "dataBar"; value: { color: string; low: ConditionalThreshold; high: ConditionalThreshold;
      minLength: number; maxLength: number; showValue: boolean } }
  | { type: "iconSet"; value: { icons: ConditionalIcons; reverse: boolean; showValue: boolean;
      thresholds: Array<{ threshold: ConditionalThreshold; exclusive: boolean }> } };

export type ConditionalPredicate =
  | { type: "cellIs"; value: { operator: ComparisonOperator; value: unknown } }
  | { type: "formula"; value: string }
  | { type: "top10"; value: { rank: number; percent: boolean; bottom: boolean } }
  | { type: "aboveAverage"; value: { above: boolean; equal: boolean; deviations: number } }
  | VisualPredicate;

export type ComparisonOperator =
  | "equal"
  | "notEqual"
  | "greaterThan"
  | "greaterThanOrEqual"
  | "lessThan"
  | "lessThanOrEqual";

export interface ConditionalFormatRule {
  id: string;
  stopIfTrue?: boolean;
  range: GridRange;
  predicate: ConditionalPredicate;
  style: CellStyle;
}

export type ValidationOperator =
  | "between"
  | "notBetween"
  | "equal"
  | "notEqual"
  | "greaterThan"
  | "greaterThanOrEqual"
  | "lessThan"
  | "lessThanOrEqual";

export type DataValidationKind =
  | { type: "list"; value: string[] }
  | { type: "listRange"; value: string }
  | { type: "wholeNumber"; value: { min: number; max: number; operator?: ValidationOperator } }
  | { type: "decimal"; value: { min: number; max: number; operator?: ValidationOperator } }
  // v15 uses the Rust enum variant field names for date bounds.
  | { type: "date"; value: { min_serial: number; max_serial: number; operator?: ValidationOperator } }
  | { type: "textLength"; value: { min?: number | null; max?: number | null; operator?: ValidationOperator } }
  | { type: "unique" }
  | { type: "customFormula"; value: string };

export interface DataValidationRule {
  id: string;
  range: GridRange;
  kind: DataValidationKind;
  allowBlank: boolean;
  multiple?: boolean;
  warningOnly?: boolean;
  errorMessage: string | null;
  optionColors?: Record<string, string>;
}

export interface OutlineGroup {
  start: number;
  end: number;
  collapsed?: boolean;
}

export type OutlineAxis = "row" | "column";
export type OutlineAxisTarget = "row" | "column" | "both";

export interface CellStyle {
  numberFormat: string | null;
  font: FontStyle | null;
  fill: FillStyle | null;
  alignment: AlignmentStyle | null;
  borders: CellBorders | null;
}
export interface FontStyle {
  family: string | null;
  size: number | null;
  bold: boolean;
  italic: boolean;
  strikethrough: boolean;
  underline: boolean;
  color: string | null;
}
export interface FillStyle {
  foreground: string | null;
  background: string | null;
}
export interface AlignmentStyle {
  horizontal: string | null;
  vertical: string | null;
  wrap: boolean;
}
export interface CellBorderEdge {
  style: string | null;
  color: string | null;
}
export interface CellBorders {
  top: CellBorderEdge | null;
  bottom: CellBorderEdge | null;
  left: CellBorderEdge | null;
  right: CellBorderEdge | null;
}
/** 边框样式封闭词表，与 Rust CellBorders::KNOWN_STYLES 对齐。 */
export const CELL_BORDER_STYLES: ReadonlySet<string> = new Set([
  "thin", "medium", "thick", "dashed", "dotted", "double", "hair",
]);
export interface SheetMedia {
  id: string;
  relationship: "cellImage" | "floatingImage" | "attachment";
  contentType: string;
  target: string;
  anchor: GridRange;
}

export interface SheetColumnLayout { column: number; width: number | null; hidden: boolean; }
export interface SheetRowLayout { row: number; height: number | null; hidden: boolean; }

export type SpreadsheetChartType = "column" | "bar" | "line" | "area" | "pie" | "donut" | "scatter";

export interface SpreadsheetChartFrame {
  x: number;
  y: number;
  width: number;
  height: number;
}

export interface SpreadsheetChart {
  frame?: SpreadsheetChartFrame;
  id: string;
  title: string;
  type: SpreadsheetChartType;
  range: GridRange;
  seriesInRows: boolean;
  showLegend: boolean;
  showDataLabels: boolean;
}

export type PivotShowAs = "normal" | "percentOfGrandTotal" | "percentOfRow" | "percentOfColumn" |
  "percentOfParentRow" | "percentOfParentColumn" | "index" | "runningTotal" | "percentRunningTotal" |
  "rankAscending" | "rankDescending" | "differenceFrom" | "percentDifferenceFrom" | "percentOfBase";
export interface PivotBase {
  axis: "row" | "column";
  field: number;
  item?: "previous" | "next" | { value: string };
}
export type PivotAggregation = "sum" | "count" | "average" | "max" | "min";
export interface PivotLevel {
  field: number;
  sort: SortDirection | null;
  label: string | null;
}
export interface PivotMeasure {
  field: number;
  aggregation: PivotAggregation;
  showAs?: PivotShowAs;
  base?: PivotBase;
  label: string | null;
}
export interface PivotFields {
  rowLevels?: PivotLevel[];
  columnLevels?: PivotLevel[];
  additionalValues?: PivotMeasure[];
  rowField: number;
  columnField: number | null;
  valueField: number;
  aggregation: PivotAggregation;
  showAs?: PivotShowAs;
  base?: PivotBase;
  filterField: number | null;
  filterValue: string | null;
  filterHeader?: boolean;
  additionalFilterValues?: string[];
  rowSubtotals?: boolean;
  columnSubtotals?: boolean;
  hiddenRowSubtotals?: number[];
  hiddenColumnSubtotals?: number[];
  rowSort: SortDirection | null;
  columnSort: SortDirection | null;
  rowLabel: string | null;
  columnLabel: string | null;
  valueLabel: string | null;
}
export interface SpreadsheetPivot {
  id: string;
  source: SheetLink;
  fields: PivotFields;
  output: GridRange;
}

export interface SmartField {
  name: string;
  kind: "text" | "number" | "date" | "checkbox" | "select" | "multiSelect" | "member" | "relation" | "image";
  options: string[];
}
export interface SmartView {
  conditions?: { column: number; query: string }[];
  thenBy?: { column: number; descending: boolean }[];
  subgroups?: number[];
  name: string;
  kind: "grid" | "board" | "gallery" | "calendar" | "gantt" | "form";
  group?: number;
  start?: number;
  end?: number;
  sort?: number;
  descending: boolean;
  filter?: number;
  query: string;
}
export interface SmartChart {
  title: string;
  kind: "bar" | "column" | "line" | "donut" | "metric";
  aggregation: "count" | "sum" | "average";
  group?: number;
  value?: number;
  wide: boolean;
}
export interface SmartRule {
  id: string;
  name: string;
  enabled: boolean;
  trigger: "created" | "updated" | "due";
  column?: number;
  filter?: number;
  equals: string;
  recipient: string;
}
export interface SmartTable {
  deletedRecords?: { row: number; revision: number }[];
  dashboard?: SmartChart[];
  automations?: SmartRule[];
  version: 1;
  fields: SmartField[];
  views: SmartView[];
  announcement: string;
}

export interface SheetMetadata {
  smartTable?: SmartTable;
  pivots?: SpreadsheetPivot[];
  charts?: SpreadsheetChart[];
  rowLayout?: SheetRowLayout[];
  columnLayout?: SheetColumnLayout[];
  rowGroups?: OutlineGroup[];
  columnGroups?: OutlineGroup[];
  visibility: SheetVisibility;
  rowCount: number | null;
  columnCount: number | null;
  freeze: FreezePane;
  autoFilter: FilterSpec | null;
  sort: SortSpec | null;
  conditionalFormats: ConditionalFormatRule[];
  dataValidations: DataValidationRule[];
  mergedRanges: GridRange[];
  media: SheetMedia[];
}

/** The only online Presentation payload. v4 generic scene graphs are offline-migration input. */
export type PresentationDeck = PresentationV5Deck;

export interface MindmapModel {
  /** Shared document semantics; viewport color mode, zoom, pan and selection are local UI state. */
  settings: MindmapSettings;
  root: string | null;
  nodes: MindmapNode[];
  edges: MindmapEdge[];
  summaries: MindmapSummary[];
  boundaries: MindmapBoundary[];
  formulas: MindmapFormula[];
}

export type MindmapLayoutKind =
  | "logicalRight"
  | "logicalLeft"
  | "mindMap"
  | "organization"
  | "catalog"
  | "timelineHorizontal"
  | "timelineVertical"
  | "fishbone";
export type MindmapConnectorShape = "orthogonal" | "curve" | "straight";
export type MindmapNodeShape = "roundedRectangle" | "rectangle" | "ellipse" | "diamond" | "pill" | "underline";
export type MindmapTextAlign = "start" | "center" | "end";

export interface MindmapConnectorStyle {
  shape: MindmapConnectorShape;
  color: string | null;
  width: number;
  dashed: boolean;
}

export interface MindmapSettings {
  layout: MindmapLayoutKind;
  /** Shared product theme id. Light/dark/high-contrast remains a personal renderer preference. */
  themeId: string | null;
  connector: MindmapConnectorStyle;
}

export interface MindmapNodeStyle {
  shape: MindmapNodeShape;
  fillColor: string | null;
  borderColor: string | null;
  textColor: string | null;
  borderWidth: number;
  textAlign: MindmapTextAlign;
  minWidth: number;
  maxWidth: number;
}

export interface MindmapImage {
  assetId: string;
  alt: string;
  width: number | null;
  height: number | null;
}

export interface MindmapNodeSupplement {
  note: RichText | null;
  hyperlink: string | null;
  image: MindmapImage | null;
  markers: string[];
}

export interface MindmapNode {
  id: string;
  parentId: string | null;
  content: RichText | null;
  style: MindmapNodeStyle;
  supplement: MindmapNodeSupplement;
  /** Extension-only compatibility data; first-party features use typed fields. */
  attrs: Record<string, unknown>;
  collapsed: boolean;
}

export interface MindmapEdge {
  id: string;
  sourceId: string;
  targetId: string;
  label: RichText | null;
  style: MindmapConnectorStyle;
  attrs: Record<string, unknown>;
}

export interface MindmapSummary {
  id: string;
  startNodeId: string;
  endNodeId: string;
  content: RichText;
}

export interface MindmapBoundary {
  id: string;
  rootNodeId: string;
  label: RichText | null;
}

export type MindmapFormulaDisplay = "inline" | "block";

export interface MindmapFormula {
  id: string;
  nodeId: string;
  source: string;
  display: MindmapFormulaDisplay;
}

export interface WhiteboardModel {
  elements: SceneElement[];
  camera: { x: number; y: number; scale: number };
}

export interface SceneElement {
  id: string;
  typeId: string;
  transform: { x: number; y: number; width: number; height: number; rotation: number };
  attrs: Record<string, unknown>;
  children: string[];
}

export type ArtifactPayload =
  | { kind: "document"; data: DocumentModel }
  | { kind: "spreadsheet"; data: SpreadsheetModel }
  | { kind: "presentation"; data: PresentationDeck }
  | { kind: "mindmap"; data: MindmapModel }
  | { kind: "whiteboard"; data: WhiteboardModel };

export interface ArtifactEnvelope {
  format: "open-office-artifact";
  schemaVersion: number;
  artifactId: string;
  revision: number;
  kind: ArtifactKind;
  payload: ArtifactPayload;
}

export interface SnapshotEnvelope {
  protocolVersion: number;
  artifact: ArtifactEnvelope;
}


/** Server-authoritative history intent. Clients never send inverse block patches. */
export type DocumentHistoryAction = "undo" | "redo";

export interface DocumentHistoryOperation {
  action: DocumentHistoryAction;
}

export const DOCUMENT_HISTORY_TYPE_ID = "document.history";
export const MINDMAP_HISTORY_TYPE_ID = "mindmap.history";



export interface CommandContext {
  artifactId: string;
  transactionId: string;
  intentId: string;
  actorId: string;
  baseRevision: number;
  origin: TransactionOrigin;
}







export interface PendingTransaction {
  sequence: number;
  envelope: ArtifactCommandEnvelope;
}

/** Document engine 的结构事务。children 只能通过结构 command 修改。 */
export type DocumentCommand =
  | {
      type: "insertBlock";
      block: DocumentBlock;
      parentId?: string | null;
      index: number;
    }
  | {
      type: "insertQuote";
      blockId: string;
      content: RichText;
      parentId?: string | null;
      index: number;
    }
  | {
      type: "insertTodo";
      blockId: string;
      content: RichText;
      checked?: boolean;
      parentId?: string | null;
      index: number;
    }
  | {
      type: "insertLink";
      blockId: string;
      content: RichText;
      url: string;
      parentId?: string | null;
      index: number;
    }
  | {
      type: "insertAttachment";
      blockId: string;
      parentId?: string | null;
      index: number;
      attachment: AttachmentBlock;
    }
  | {
      type: "insertDivider";
      blockId: string;
      parentId?: string | null;
      index: number;
    }
  | {
      type: "setBlockPresentation";
      blockId: string;
      patch: {
        align?: "left" | "center" | "right" | "justify" | null;
        list?: ListPresentation | null;
        indentStart?: number | null;
        indentEnd?: number | null;
        firstLineIndent?: number | null;
        hangingIndent?: number | null;
        spacingBefore?: ParagraphSpacing | null;
        spacingAfter?: ParagraphSpacing | null;
        tabStops?: ParagraphTabStop[] | null;
        lineHeight?: LineHeight | null;
        outlineLevel?: number | null;
        keepNext?: boolean | null;
        widowControl?: boolean | null;
        contextualSpacing?: boolean | null;
        snapToGrid?: boolean | null;
        kinsoku?: boolean | null;
        wrapLatin?: boolean | null;
        autoSpaceLatin?: boolean | null;
        autoSpaceDigits?: boolean | null;
        textAlignment?: LineTextAlignment | null;

        namedStyle?: ParagraphStyleRef | null;
        pageBreakBefore?: boolean | null;
        keepLines?: boolean | null;
        wordBreak?: boolean | null;
      };
    }
  | {
      type: "patchInlineRange";
      blockId: string;
      range: TextRange;
      patch: InlineStylePatch;
    }
  | {
      type: "formatTableCells";
      blockId: string;
      selection:
        | { kind: "cell"; rowId: string; cellId: string }
        | { kind: "range"; startRowId: string; endRowId: string; startColumnId: string; endColumnId: string }
        | { kind: "row"; rowId: string }
        | { kind: "column"; columnId: string }
        | { kind: "all" };
      patch: {
        textAttrs?: Record<string, unknown>;
        fillColor?: string | null;
        horizontalAlign?: "left" | "center" | "right";
        verticalAlign?: "top" | "middle" | "bottom";
      };
    }
  | {
      type: "setTableBorders";
      blockId: string;
      selection:
        | { kind: "cell"; rowId: string; cellId: string }
        | { kind: "range"; startRowId: string; endRowId: string; startColumnId: string; endColumnId: string }
        | { kind: "row"; rowId: string }
        | { kind: "column"; columnId: string }
        | { kind: "all" };
      patch: TableBorderPatch;
    }
  | {
      type: "applyTableBorderPreset";
      blockId: string;
      selection:
        | { kind: "cell"; rowId: string; cellId: string }
        | { kind: "range"; startRowId: string; endRowId: string; startColumnId: string; endColumnId: string }
        | { kind: "row"; rowId: string }
        | { kind: "column"; columnId: string }
        | { kind: "all" };
      preset: TableBorderPreset;
      border?: TableBorder;
    }
  | { type: "setTodoChecked"; blockId: string; checked: boolean }
  | { type: "convertToLink"; blockId: string; url: string }
  | { type: "setLinkTarget"; blockId: string; url: string }
  | { type: "setCodeConfig"; blockId: string; config: CodeBlockConfig }
  | { type: "setExtensionData"; blockId: string; data: BlockExtension }
  | {
      type: "setImageConfig";
      blockId: string;
      patch: {
        assetId?: string;
        originalAssetId?: string | null;
        transform?: ImageTransform;
        size?: ImageSize;
        placement?: ImagePlacement;
        alt?: string;
        caption?: string;
      };
    }
  | { type: "replaceBlockText"; blockId: string; content: RichText }
  | {
      type: "replaceAllText";
      query: string;
      replacement: string;
      options?: { caseSensitive?: boolean; wholeWord?: boolean };
    }
  | {
      type: "replaceTextMatch";
      target:
        | { type: "block"; blockId: string }
        | { type: "tableCell"; blockId: string; rowId: string; cellId: string };
      range: TextRange;
      query: string;
      replacement: string;
      options?: { caseSensitive?: boolean; wholeWord?: boolean };
    }
  | { type: "convertBlock"; blockId: string; kind: DocumentBlockKind }
  | { type: "replaceTableCellText"; images?: TableCellImage[]; blockId: string; rowId: string; cellId: string; content: RichText }
  | {
      type: "patchTableCellInlineRange";
      blockId: string;
      rowId: string;
      cellId: string;
      range: TextRange;
      patch: InlineStylePatch;
    }
  | { type: "insertTableRow"; blockId: string; index: number; row: TableRow }
  | { type: "insertTableColumn"; blockId: string; index: number; column: TableColumn; cells: TableCell[] }
  | { type: "deleteTableRow"; blockId: string; rowId: string }
  | { type: "deleteTableColumn"; blockId: string; columnId: string }
  | { type: "setTableColumnWidth"; blockId: string; columnId: string; width: number }
  | { type: "setTableRowHeight"; blockId: string; rowId: string; height: number }
  | { type: "mergeTableCells"; blockId: string; range: TableRange }
  | { type: "splitTableCells"; blockId: string; range: TableRange }
  | { type: "deleteBlock"; blockId: string }
  | { type: "resetBlock"; blockId: string }
  | { type: "moveBlock"; blockId: string; parentId?: string | null; index: number }
  | { type: "setDefaultTabStop"; twips: number | null }
  | { type: "setPageAppearance"; appearance: DocumentPageAppearance | null }
  | { type: "setPageSetup"; pageSetup: ArtifactPageSetup | null }
  | { type: "upsertBookmark"; bookmark: DocumentBookmark }
  | { type: "deleteBookmark"; id: string }
  | { type: "upsertCaption"; caption: DocumentCaption }
  | { type: "deleteCaption"; id: string }
  | { type: "upsertCrossReference"; reference: DocumentCrossReference }
  | { type: "deleteCrossReference"; id: string }
  | { type: "upsertSection"; section: DocumentSection; index: number }
  | { type: "deleteSection"; sectionId: string }
  | { type: "upsertNote"; noteKind: "footnote" | "endnote"; note: DocumentNote }
  | { type: "deleteNote"; noteKind: "footnote" | "endnote"; noteId: string };

export interface RemovedBlock {
  position: number;
  block: DocumentBlock;
}

/** Rust oo-document mutation journal 的稳定浏览器边界。 */
export type DocumentMutation =
  | { type: "insert"; block: DocumentBlock; parentId: string | null; index: number }
  | { type: "delete"; blockId: string; removed: RemovedBlock[]; parentId: string | null; index: number }
  | { type: "removeInserted"; block: DocumentBlock; parentId: string | null; index: number }
  | { type: "restore"; blockId: string; removed: RemovedBlock[]; parentId: string | null; index: number }
  | { type: "update"; blockId: string; before: DocumentBlock; after: DocumentBlock }
  | {
      type: "move";
      blockId: string;
      fromParentId: string | null;
      fromIndex: number;
      toParentId: string | null;
      toIndex: number;
    }
  | { type: "setPageSetup"; before: ArtifactPageSetup | null; after: ArtifactPageSetup | null }
  | { type: "setReferences"; before: DocumentReferences; after: DocumentReferences }
  | { type: "setPageSemantics"; before: DocumentPageSemantics; after: DocumentPageSemantics };

/** 解析并校验服务端返回的 Artifact 快照。 */
export function parseSnapshot(value: unknown): SnapshotEnvelope {
  const snapshot = asRecord(value, "snapshot");
  const protocolVersion = asPositiveInteger(snapshot.protocolVersion, "protocolVersion");
  const artifact = parseArtifact(snapshot.artifact);
  if (protocolVersion > 1) {
    throw new Error(`不支持的 protocol 版本：${protocolVersion}`);
  }
  return { protocolVersion, artifact };
}

/** 解析所有 Artifact 写操作的增量提交结果。完整 snapshot 不会出现在这里。 */
export function parseCommitResult(value: unknown): CommitResult {
  const record = asRecord(value, "commitResult");
  const protocolVersion = asPositiveInteger(record.protocolVersion, "commitResult.protocolVersion");
  if (protocolVersion > 1) throw new Error(`不支持的 protocol 版本：${protocolVersion}`);
  const invalidationRecord = asRecord(record.invalidation, "commitResult.invalidation");
  const changedEntities = asArray(invalidationRecord.changedEntities, "commitResult.invalidation.changedEntities")
    .map((entity, index) => parseEntityRef(entity, `commitResult.invalidation.changedEntities[${index}]`));
  const changedContainers = asArray(invalidationRecord.changedContainers, "commitResult.invalidation.changedContainers")
    .map((entity, index) => parseEntityRef(entity, `commitResult.invalidation.changedContainers[${index}]`));
  const mutations = asArray(record.mutations, "commitResult.mutations")
    .map((mutation, index) => parseMutationRecord(mutation, `commitResult.mutations[${index}]`));
  const events = asArray(record.events, "commitResult.events")
    .map((event, index) => parseDomainEvent(event, `commitResult.events[${index}]`));
  return {
    protocolVersion,
    artifactId: asNonEmptyString(record.artifactId, "commitResult.artifactId"),
    transactionId: asNonEmptyString(record.transactionId, "commitResult.transactionId"),
    revision: asNonNegativeInteger(record.revision, "commitResult.revision"),
    invalidation: {
      changedEntities,
      changedContainers,
      structureChanged: asBoolean(invalidationRecord.structureChanged, "commitResult.invalidation.structureChanged"),
    },
    mutations,
    events,
  };
}

function parseEntityRef(value: unknown, name: string): EntityRef {
  const record = asRecord(value, name);
  return {
    entityType: asNonEmptyString(record.entityType, `${name}.entityType`),
    entityId: asNonEmptyString(record.entityId, `${name}.entityId`),
  };
}

function parseMutationRecord(value: unknown, name: string): MutationRecord {
  const record = asRecord(value, name);
  return {
    typeId: asNonEmptyString(record.typeId, `${name}.typeId`),
    payload: asRecord(record.payload, `${name}.payload`),
  };
}

function parseDomainEvent(value: unknown, name: string): DomainEventRecord {
  const record = asRecord(value, name);
  return {
    eventId: asNonEmptyString(record.eventId, `${name}.eventId`),
    typeId: asNonEmptyString(record.typeId, `${name}.typeId`),
    payload: asRecord(record.payload, `${name}.payload`),
  };
}

function parseArtifact(value: unknown): ArtifactEnvelope {
  const record = asRecord(value, "artifact");
  if (record.format !== "open-office-artifact") {
    throw new Error("Artifact format 无效");
  }
  const artifactId = asNonEmptyString(record.artifactId, "artifactId");
  const schemaVersion = asPositiveInteger(record.schemaVersion, "schemaVersion");
  const revision = asNonNegativeInteger(record.revision, "revision");
  const kind = asKind(record.kind);
  if (schemaVersion !== CURRENT_SCHEMA_VERSION) {
    throw new Error(`不支持的 schema 版本：${schemaVersion}`);
  }
  // Version gates precede payload decoding: an offline migration is the sole route for old
  // snapshots, so a v4 generic presentation can never be interpreted as a v5 Deck by accident.
  const payload = parsePayload(record.payload);
  if (kind !== payload.kind) {
    throw new Error(`Artifact kind 不匹配：${kind} / ${payload.kind}`);
  }
  return { format: "open-office-artifact", schemaVersion, artifactId, revision, kind, payload };
}

function parsePayload(value: unknown): ArtifactPayload {
  const record = asRecord(value, "payload");
  const kind = asKind(record.kind);
  switch (kind) {
    case "document":
      return { kind, data: parseDocumentModel(record.data) };
    case "spreadsheet":
      return { kind, data: parseSpreadsheetModel(record.data) };
    case "presentation":
      return { kind, data: parsePresentationV5Deck(record.data) };
    case "mindmap":
      return { kind, data: parseMindmapModel(record.data) };
    case "whiteboard":
      return { kind, data: parseWhiteboardModel(record.data) };
  }
}

function parseDocumentModel(value: unknown): DocumentModel {
  const record = asRecord(value, "document data");
  const root = asStringArray(record.root, "document root");
  const rawBlocks = asArray(record.blocks, "document blocks");
  const blocks = rawBlocks.map((block, index) => parseBlock(block, index));
  const byId = new Map<string, DocumentBlock>();
  for (const block of blocks) {
    if (byId.has(block.id)) throw new Error(`block id 重复：${block.id}`);
    byId.set(block.id, block);
  }
  const roots = new Set<string>();
  for (const id of root) {
    if (roots.has(id)) throw new Error(`root 子节点重复：${id}`);
    roots.add(id);
    if (!byId.has(id)) throw new Error(`root 引用了不存在的 block：${id}`);
  }
  for (const block of blocks) {
    const children = new Set<string>();
    for (const child of block.children) {
      if (children.has(child)) throw new Error(`子节点重复：${child}`);
      children.add(child);
      if (!byId.has(child)) throw new Error(`block 引用了不存在的子节点：${child}`);
    }
  }
  validateTree(root, byId);
  const pageSetup = record.pageSetup === null ? null : parsePageSetup(record.pageSetup);
  const pageSemantics = parseDocumentPageSemantics(record.pageSemantics, root, byId);
  return { root, blocks, pageSetup, pageSemantics, references: parseDocumentReferences(record.references) };
}

export function parsePageColumns(value: unknown): PageColumns {
  if (value === "single" || value === "two" || value === "three" || value === "left" || value === "right") return value;
  const layout = asRecord(value, "appearance.columns");
  assertKnownKeys(layout, ["custom"], "appearance.columns");
  const settings = asRecord(layout.custom, "appearance.columns.custom");
  assertKnownKeys(settings, ["widths","gapTwips","separator"], "appearance.columns.custom");
  const {widths,gapTwips,separator} = settings;
  if (!Array.isArray(widths) || widths.length !== 3 ||
    widths.some((n, i) => !Number.isInteger(n) || (n < 10 && !(i === 2 && n === 0))) ||
    widths[0]+widths[1]+widths[2] !== 100 ||
    typeof gapTwips !== "number" || !Number.isInteger(gapTwips) || gapTwips < 0 || gapTwips > 1440 ||
    typeof separator !== "boolean") throw new Error("appearance.columns 无效");
  return {custom:{widths:[widths[0],widths[1],widths[2]],gapTwips,separator}};
}

export function parsePageAppearance(value: unknown): DocumentPageAppearance {
  const page = asRecord(value, "appearance");
  assertKnownKeys(page, ["columns", "shading", "watermark"], "appearance");
  const columns = parsePageColumns(page.columns);
  const { shading } = page;
  const color = (v: unknown): v is string => typeof v === "string" && /^#[a-fA-F0-9]{6}$/.test(v);
  if (!color(shading)) throw new Error("appearance.shading 无效");
  let watermark: DocumentWatermark | null = null;
  if (page.watermark !== null && page.watermark !== undefined) {
    const mark = asRecord(page.watermark, "appearance.watermark");
    assertKnownKeys(mark, ["text", "color", "density", "opacity"], "appearance.watermark");
    const { text, density, opacity } = mark;
    if (typeof text !== "string" || !text.trim() || [...text].length > 20 || /[\p{Cc}\p{Cs}\ufffe\uffff]/u.test(text) ||
        !color(mark.color) || (density !== "sparse" && density !== "dense") ||
        typeof opacity !== "number" || !Number.isFinite(opacity) || opacity < 0.06 || opacity > 0.35)
      throw new Error("appearance.watermark 无效");
    watermark = { text, density, opacity, color: mark.color };
  }
  return { columns, shading, watermark };
}

function parseDocumentPageSemantics(
  value: unknown,
  root: string[],
  byId: Map<string, DocumentBlock>,
): DocumentPageSemantics {
  const record = asRecord(value, "document.pageSemantics");
  assertKnownKeys(record, ["sections", "footnotes", "endnotes", "appearance", "defaultTabStopTwips"], "document.pageSemantics");
  const rootPositions = new Map(root.map((id, index) => [id, index]));
  let previous = -1;
  const sectionIds = new Set<string>();
  const sections = asArray(record.sections, "document.pageSemantics.sections").map((raw, index): DocumentSection => {
    const name = `document.pageSemantics.sections[${index}]`;
    const item = asRecord(raw, name);
    assertKnownKeys(item, ["id", "startBlockId", "pageSetup", "header", "footer", "pageNumbering","breakType","columns"], name);
    const id = asNonEmptyString(item.id, `${name}.id`);
    if (sectionIds.has(id)) throw new Error(`${name}.id 重复`);
    sectionIds.add(id);
    const startBlockId = asNonEmptyString(item.startBlockId, `${name}.startBlockId`);
    const position = rootPositions.get(startBlockId);
    if (position === undefined) throw new Error(`${name}.startBlockId 必须引用根 block`);
    if (index === 0 && position !== 0) throw new Error("首个 section 必须从第一个根 block 开始");
    if (position <= previous) throw new Error("section 必须按根 block 顺序排列且起点不能重复");
    previous = position;
    const pageSetup = item.pageSetup === null ? null : parsePageSetup(item.pageSetup);
    const header = item.header === null ? null : parseDocumentHeaderFooter(item.header, `${name}.header`);
    const footer = item.footer === null ? null : parseDocumentHeaderFooter(item.footer, `${name}.footer`);
    const pageNumbering = item.pageNumbering === null ? null : parseDocumentPageNumbering(item.pageNumbering, `${name}.pageNumbering`);
    return { id, startBlockId, pageSetup, header, footer, pageNumbering,
      ...(item.breakType == null ? {} : {breakType:parseSectionBreak(item.breakType)}),
      ...(item.columns == null ? {} : {columns:parsePageAppearance({columns:item.columns, shading:"#FFFFFF", watermark:null}).columns}),
    };
  });
  const noteIds = new Set<string>();
  const parseNotes = (raw: unknown, kind: "footnotes" | "endnotes"): DocumentNote[] => asArray(raw, `document.pageSemantics.${kind}`).map((value, index) => {
    const name = `document.pageSemantics.${kind}[${index}]`;
    const item = asRecord(value, name);
    assertKnownKeys(item, ["id", "anchor", "content"], name);
    const id = asNonEmptyString(item.id, `${name}.id`);
    if (noteIds.has(id)) throw new Error(`document note id 重复：${id}`);
    noteIds.add(id);
    const content = asArray(item.content, `${name}.content`).map(parseRichText);
    if (!content.length) throw new Error(`${name}.content 不能为空`);
    return { id, anchor: parseDocumentTextAnchor(item.anchor, name, byId), content };
  });
  return {
    ...(record.defaultTabStopTwips === undefined ? {} : { defaultTabStopTwips: tabPosition(record.defaultTabStopTwips, "defaultTabStopTwips") }),
    ...(record.appearance == null ? {} : { appearance: parsePageAppearance(record.appearance) }),
    sections,
    footnotes: parseNotes(record.footnotes, "footnotes"),
    endnotes: parseNotes(record.endnotes, "endnotes"),
  };
}

function parseDocumentHeaderFooter(value: unknown, name: string): DocumentHeaderFooter {
  const record = asRecord(value, name);
  assertKnownKeys(record, ["default", "firstPage", "evenPages"], name);
  return {
    default: parseHeaderFooterContent(record.default, `${name}.default`),
    firstPage: record.firstPage === null ? null : parseHeaderFooterContent(record.firstPage, `${name}.firstPage`),
    evenPages: record.evenPages === null ? null : parseHeaderFooterContent(record.evenPages, `${name}.evenPages`),
  };
}

function parseHeaderFooterContent(value: unknown, name: string): HeaderFooterContent {
  const record = asRecord(value, name);
  assertKnownKeys(record, ["segments"], name);
  const rawSegments = asArray(record.segments, `${name}.segments`);
  if (rawSegments.length > 256) throw new Error(`${name}.segments 不能超过 256 个`);
  return { segments: rawSegments.map((raw, index): HeaderFooterSegment => {
    const segment = asRecord(raw, `${name}.segments[${index}]`);
    if (segment.type === "text") {
      assertKnownKeys(segment, ["type", "content"], `${name}.segments[${index}]`);
      return { type: "text", content: parseRichText(segment.content) };
    }
    if (segment.type === "pageNumber" || segment.type === "pageCount") {
      assertKnownKeys(segment, ["type"], `${name}.segments[${index}]`);
      return { type: segment.type };
    }
    throw new Error(`${name}.segments[${index}].type 无效`);
  }) };
}

function parseDocumentPageNumbering(value: unknown, name: string): DocumentPageNumbering {
  const record = asRecord(value, name);
  assertKnownKeys(record, ["startAt", "format"], name);
  const startAt = asNonNegativeInteger(record.startAt, `${name}.startAt`);
  if (startAt < 1 || startAt > 1_000_000) throw new Error(`${name}.startAt 必须在 1 到 1000000 之间`);
  const format = record.format;
  if (format !== "decimal" && format !== "upperRoman" && format !== "lowerRoman" && format !== "upperLetter" && format !== "lowerLetter") {
    throw new Error(`${name}.format 无效`);
  }
  return { startAt, format };
}

function parseDocumentTextAnchor(value: unknown, owner: string, byId: Map<string, DocumentBlock>): DocumentTextAnchor {
  const name = `${owner}.anchor`;
  const record = asRecord(value, name);
  assertKnownKeys(record, ["blockId", "rowId", "cellId", "start", "end"], name);
  const blockId = asNonEmptyString(record.blockId, `${name}.blockId`);
  const block = byId.get(blockId);
  if (!block) throw new Error(`${name}.blockId 引用了不存在的 block`);
  const rowId = record.rowId === null ? null : asNonEmptyString(record.rowId, `${name}.rowId`);
  const cellId = record.cellId === null ? null : asNonEmptyString(record.cellId, `${name}.cellId`);
  if ((rowId === null) !== (cellId === null)) throw new Error(`${name}.rowId/cellId 必须同时存在或同时省略`);
  let textLength: number;
  if (rowId !== null && cellId !== null) {
    if (block.data.type !== "table") throw new Error(`${name}.blockId 不是表格`);
    const row = block.data.data.rows.find((candidate) => candidate.id === rowId);
    const cell = row?.cells.find((candidate) => candidate.id === cellId);
    if (!cell) throw new Error(`${name} 引用了不存在的单元格`);
    textLength = Array.from(cell.content.text).length;
  } else {
    if (!block.content) throw new Error(`${name}.blockId 不是文本 block`);
    textLength = Array.from(block.content.text).length;
  }
  const start = asNonNegativeInteger(record.start, `${name}.start`);
  const end = asNonNegativeInteger(record.end, `${name}.end`);
  if (start > end || end > textLength) throw new Error(`${name} 范围超出文本长度`);
  return { blockId, rowId, cellId, start, end };
}

function validateTree(root: string[], byId: Map<string, DocumentBlock>): void {
  const visiting = new Set<string>();
  const visited = new Set<string>();
  const owners = new Map<string, string>();
  const visit = (id: string, owner: string): void => {
    if (visiting.has(id)) throw new Error(`Block Tree 存在环：${id}`);
    const previousOwner = owners.get(id);
    if (previousOwner && previousOwner !== owner) {
      throw new Error(`block 被多个父节点引用：${id}`);
    }
    if (visited.has(id)) return;
    owners.set(id, owner);
    visiting.add(id);
    for (const child of byId.get(id)?.children ?? []) visit(child, id);
    visiting.delete(id);
    visited.add(id);
  };
  for (const id of root) visit(id, "<root>");
  if (visited.size !== byId.size) {
    const orphan = [...byId.keys()].find((id) => !visited.has(id));
    throw new Error(`节点不在 root 可达树中：${orphan ?? "unknown"}`);
  }
}

function parseBlock(value: unknown, index: number): DocumentBlock {
  const record = asRecord(value, `block[${index}]`);
  const kind = parseDocumentBlockKind(record.kind, index);
  const content = record.content === null ? null : parseRichText(record.content);
  if (!("presentation" in record)) throw new Error(`block[${index}].presentation 是必需字段`);
  if (!("data" in record)) throw new Error(`block[${index}].data 是必需字段`);
  if ("attrs" in record || "payload" in record) {
    throw new Error(`block[${index}] 不允许使用旧 attrs/payload 字段`);
  }
  const presentation = parseBlockPresentation(record.presentation, `block[${index}].presentation`);
  const data = parseBlockData(record.data, index);
  validateBlockData(kind, data, index);
  const children = asStringArray(record.children, `block[${index}].children`);
  if (kind.type === "attachment" && (content !== null || children.length !== 0)) {
    throw new Error(`block[${index}] 附件不能包含正文或子块`);
  }
  return {
    id: asNonEmptyString(record.id, `block[${index}].id`),
    kind,
    presentation,
    content,
    children,
    data,
  };
}

export function parseLineHeight(value: unknown, name = "lineHeight"): LineHeight {
  if (typeof value === "number") {
    if (!(value >= 0.1 && value <= 10)) throw new Error(name + " 必须在 0.1 到 10 之间");
    return value;
  }
  const record = asRecord(value, name);
  assertKnownKeys(record, ["rule", "twips"], name);
  const { rule, twips } = record;
  if ((rule !== "exact" && rule !== "atLeast") || typeof twips !== "number" ||
      !Number.isInteger(twips) || twips < 1 || twips > 31680) throw new Error(name + " 绝对行距无效");
  return { rule, twips };
}

export function parseParagraphSpacing(value: unknown, name = "段距"): ParagraphSpacing {
  if (value === "auto") return value;
  if (typeof value === "number") return asBoundedNonNegativeNumber(value, name);
  const item = asRecord(value, name);
  assertKnownKeys(item, ["lineHundredths"], name);
  const lineHundredths = asNonNegativeInteger(item.lineHundredths, name + ".lineHundredths");
  if (lineHundredths > 6250) throw new Error(name + " 不能超过 62.5 行");
  return { lineHundredths };
}

export function parseIndent(value: unknown, side: "indentStart" | "indentEnd") {
  const n = asFiniteNumber(value, side);
  if (n < -20 || n > (side === "indentStart" ? 20 : 1000)) throw new Error(side + " 超出缩进范围");
  return n;
}

const paragraphFlags = ["keepNext", "widowControl", "contextualSpacing", "snapToGrid", "kinsoku", "wrapLatin", "autoSpaceLatin", "autoSpaceDigits"] as const;
export interface ParagraphTabStop {
  positionTwips: number;
  align: "left" | "center" | "right" | "decimal";
  leader: "none" | "hyphen" | "dot" | "underscore" | "middleDot" | "heavy";
}

function tabPosition(value: unknown, name: string): number {
  const n = asNonNegativeInteger(value, name);
  if (n < 1 || n > 31680) throw new Error(name + " 超出制表位范围");
  return n;
}

export function parseTabStops(value: unknown): ParagraphTabStop[] {
  const stops = asArray(value, "tabStops");
  if (stops.length > 64) throw new Error("tabStops 最多 64 项");
  let previous = 0;
  return stops.map(raw => {
    const item = asRecord(raw, "tabStops");
    assertKnownKeys(item, ["positionTwips", "align", "leader"], "tabStops");
    const positionTwips = tabPosition(item.positionTwips, "tabStops.positionTwips");
    if (positionTwips <= previous) throw new Error("tabStops 位置重复或未按升序排列");
    previous = positionTwips;
    const { align, leader } = item;
    if (align !== "left" && align !== "right" && align !== "center" && align !== "decimal") throw new Error("tabStops 对齐方式无效");
    if (leader !== "none" && leader !== "hyphen" && leader !== "dot" && leader !== "underscore" && leader !== "middleDot" && leader !== "heavy") throw new Error("tabStops 引导符无效");
    return { positionTwips, align, leader };
  });
}

function parseBlockPresentation(value: unknown, name: string): BlockPresentation {
  const record = asRecord(value, name);
  assertKnownKeys(record, ["align", "list", "indentStart", "indentEnd", "firstLineIndent", "hangingIndent", "spacingBefore", "spacingAfter", "lineHeight", "outlineLevel", "namedStyle", "pageBreakBefore", "keepLines", "wordBreak", "textAlignment", "tabStops", ...paragraphFlags], name);
  // DocumentModel::blank supplies explicit justification. Missing alignment
  // on existing/imported blocks retains BlockAlignment::default (left).
  const align = record.align === undefined ? "left" : record.align;
  if (align !== "left" && align !== "center" && align !== "right" && align !== "justify") {
    throw new Error(`${name}.align 无效`);
  }
  const list = record.list === undefined || record.list === null ? null : parseListPresentation(record.list, `${name}.list`);
  const indentStart = record.indentStart === undefined ? 0 : parseIndent(record.indentStart, "indentStart");
  const indentEnd = record.indentEnd === undefined ? 0 : parseIndent(record.indentEnd, "indentEnd");
  const firstLineIndent = record.firstLineIndent === undefined ? 0 : asBoundedNonNegativeNumber(record.firstLineIndent, `${name}.firstLineIndent`);
  const hangingIndent = record.hangingIndent === undefined ? 0 : asBoundedNonNegativeNumber(record.hangingIndent, `${name}.hangingIndent`);
  const spacingBefore = record.spacingBefore === undefined ? 0 : parseParagraphSpacing(record.spacingBefore, `${name}.spacingBefore`);
  const spacingAfter = record.spacingAfter === undefined ? 0 : parseParagraphSpacing(record.spacingAfter, `${name}.spacingAfter`);
  const lineHeight = record.lineHeight === undefined ? 1 : parseLineHeight(record.lineHeight, `${name}.lineHeight`);
  const outlineLevel = record.outlineLevel === undefined ? undefined : asNonNegativeInteger(record.outlineLevel, name + ".outlineLevel");
  if (outlineLevel !== undefined && outlineLevel > 9) throw new Error(name + ".outlineLevel 必须在 0 到 9 之间");
  const textAlignment = record.textAlignment === undefined ? undefined : parseLineTextAlignment(record.textAlignment);
  const flags: Partial<Record<typeof paragraphFlags[number], boolean>> = {};
  for (const key of paragraphFlags) {
    if (record[key] !== undefined) flags[key] = asBoolean(record[key], name + "." + key);
  }
  const namedStyle = record.namedStyle === undefined || record.namedStyle === null ? null : parseParagraphStyleRef(record.namedStyle, `${name}.namedStyle`);
  const pageBreakBefore = record.pageBreakBefore === undefined ? false : asBoolean(record.pageBreakBefore, `${name}.pageBreakBefore`);
  const keepLines = record.keepLines === undefined ? false : asBoolean(record.keepLines, `${name}.keepLines`);
  const wordBreak = record.wordBreak === undefined ? false : asBoolean(record.wordBreak, `${name}.wordBreak`);
  return { ...(record.tabStops === undefined ? {} : { tabStops: parseTabStops(record.tabStops) }), align, list, indentStart, indentEnd, firstLineIndent, hangingIndent, spacingBefore, spacingAfter, lineHeight, namedStyle, pageBreakBefore, keepLines, wordBreak, ...flags, ...(textAlignment === undefined ? {} : { textAlignment }), ...(outlineLevel === undefined ? {} : { outlineLevel }) };
}

/** A deeper imported outline must not collapse when indent is already at its limit. */
export function shiftedListLevel(list: ListPresentation, delta: number) {
  return delta > 0 ? Math.min(Math.max(list.levels ? 8 : 9, list.level), list.level + delta)
    : Math.max(0, list.level + delta);
}

export function parseListPresentation(value: unknown, name: string): ListPresentation {
  const record = asRecord(value, name);
  assertKnownKeys(record, ["kind", "level", "marker", "levels", "continuePrevious"], name);
  if (record.kind !== "bullet" && record.kind !== "ordered") throw new Error(`${name}.kind 无效`);
  const level = record.level === undefined ? 0 : asNonNegativeInteger(record.level, `${name}.level`);
  if (level > 20) throw new Error(`${name}.level 必须是 0 到 20 的整数`);
  if (record.continuePrevious !== undefined && (typeof record.continuePrevious !== "boolean" || (record.continuePrevious && record.kind !== "ordered"))) throw new Error(name + ".continuePrevious 仅允许编号列表续排");
  const continuation = record.continuePrevious ? { continuePrevious: true } : {};
  if (record.levels != null) {
    const rows = asArray(record.levels, name + ".levels");
    if (rows.length !== 9 || level > 8 || record.marker != null) throw new Error(name + ".levels 必须是独立的九级定义");
    const levels = rows.map((row, i) => parseListLevel(row, i, name + ".levels[" + i + "]"));
    if (record.kind === "bullet" && levels.some(l => l.format !== "bullet")) throw new Error(name + ".levels 必须使用项目符号");
    return {kind:record.kind, level, levels, ...continuation};
  }
  if (record.marker === undefined || record.marker === null) return { kind: record.kind, level, ...continuation };
  const markers: readonly ListMarker[] = record.kind === "bullet" ? bulletMarkers : orderedMarkers;
  const marker = markers.find(candidate => candidate === record.marker);
  if (!marker) throw new Error(`${name}.marker 与列表类型不匹配`);
  return { kind: record.kind, level, marker, ...continuation };
}

function parseListLevel(value:unknown, depth:number, name:string): ListLevel {
  const r = asRecord(value, name);
  assertKnownKeys(r, ["format","pattern","start","legal","align","suffix","indent","textIndent","tab","font","color","sizePt","bold","italic"], name);
  const bounded = (key:string, max=18000, min=0) => {
    const v = asNonNegativeInteger(r[key], name+"."+key);
    if (v < min || v > max) throw new Error(name+"."+key+" 超出范围");
    return v;
  };
  const format = listFormats.find(f => f===r.format);
  const pattern = asString(r.pattern,name+".pattern");
  const {align,suffix} = r;
  if (!format || !["left","center","right"].includes(asString(align,name+".align")) ||
      !["tab","space","nothing"].includes(asString(suffix,name+".suffix")) ||
      Array.from(pattern).length > 64 || /[\p{Cc}\ufffe\uffff]/u.test(pattern) ||
      (format==="bullet" && !pattern.trim()) ||
      [...pattern.matchAll(/%([0-9])/g)].some(m=>format==="bullet" || m[1]==="0" || Number(m[1])>depth+1))
    throw new Error(name+" 编号样式无效");
  const result:ListLevel = {format,pattern,align:align as ListLevel["align"],suffix:suffix as ListLevel["suffix"],
    start:bounded("start",32767),indent:bounded("indent"),textIndent:bounded("textIndent"),
    legal:asBoolean(r.legal,name+".legal"),bold:asBoolean(r.bold,name+".bold"),italic:asBoolean(r.italic,name+".italic")};
  if (r.tab != null) {
    if (suffix!=="tab") throw new Error(name+".tab 无效");
    result.tab=bounded("tab");
  }
  if (r.sizePt!=null) result.sizePt=bounded("sizePt",96,6);
  if (r.color!=null) {
    result.color=asString(r.color,name+".color");
    if (!/^#[0-9a-f]{6}$/i.test(result.color)) throw new Error(name+".color 无效");
  }
  if (r.font!=null) {
    result.font=asString(r.font,name+".font");
    if (!result.font.trim() || !/^[\p{Alphabetic}\p{Number} _-]{1,64}$/u.test(result.font)) throw new Error(name+".font 无效");
  }
  return result;
}

function parseParagraphStyleRef(value: unknown, name: string): ParagraphStyleRef {
  const record = asRecord(value, name);
  assertKnownKeys(record, ["name"], name);
  const styleName = asNonEmptyString(record.name, `${name}.name`);
  if (Array.from(styleName).length > 256) throw new Error(`${name}.name 不能超过 256 个字符`);
  return { name: styleName };
}

function parseBlockData(value: unknown, index: number): BlockData {
  const name = `block[${index}].data`;
  const record = asRecord(value, name);
  const type = asNonEmptyString(record.type, `${name}.type`);
  if (type === "none") {
    assertKnownKeys(record, ["type"], name);
    return { type };
  }
  const data = asRecord(record.data, `${name}.data`);
  if (type === "code") {
    return { type, data: parseCodeBlockConfig(data, `${name}.data`) };
  }
  if (type === "attachment") {
    assertKnownKeys(record, ["type", "data"], name);
    assertKnownKeys(data, ["assetId", "fileName", "size"], `${name}.data`);
    const assetId = asNonEmptyString(data.assetId, `${name}.data.assetId`);
    const fileName = asNonEmptyString(data.fileName, `${name}.data.fileName`);
    if (Array.from(fileName).length > 255 || /[\/\\\p{Cc}]/u.test(fileName) || fileName === "." || fileName === "..") {
      throw new Error(`${name}.data.fileName 无效`);
    }
    const size = asPositiveInteger(data.size, `${name}.data.size`);
    return { type, data: { assetId, fileName, size } };
  }
  if (type === "image") {
    const transform = parseImageTransform(data.transform, `${name}.data.transform`);
    const originalAssetId = data.originalAssetId === undefined || data.originalAssetId === null
      ? null
      : asNonEmptyString(data.originalAssetId, `${name}.data.originalAssetId`);
    const caption = data.caption === undefined ? "" : asString(data.caption, `${name}.data.caption`);
    if (Array.from(caption).length > 512) throw new Error(`${name}.data.caption 不能超过 512 个字符`);
    const alt = data.alt === undefined ? "" : asString(data.alt, `${name}.data.alt`);
    if (Array.from(alt).length > 2_048) throw new Error(`${name}.data.alt 替代文本不能超过 2048 个字符`);
    return {
      type,
      data: {
        assetId: asNonEmptyString(data.assetId, `${name}.data.assetId`),
        alt,
        originalAssetId,
        transform,
        size: parseImageSize(data.size, `${name}.data.size`),
        placement: parseImagePlacement(data.placement, `${name}.data.placement`),
        caption,
      },
    };
  }
  if (type === "todo") {
    return { type, data: { checked: data.checked === undefined ? false : asBoolean(data.checked, `${name}.data.checked`) } };
  }
  if (type === "link") {
    const url = asNonEmptyString(data.url, `${name}.data.url`);
    if (Array.from(url).length > 8192) throw new Error(`block[${index}] link url 不能超过 8192 个字符`);
    return { type, data: { url } };
  }
  if (type === "table") {
    const columns = asArray(data.columns, `${name}.data.columns`).map((item, columnIndex) => {
      const column = asRecord(item, `${name}.data.columns[${columnIndex}]`);
      const width = column.width === undefined || column.width === null
        ? null
        : asFinitePositiveNumber(column.width, `${name}.data.columns[${columnIndex}].width`);
      return {
        id: asNonEmptyString(column.id, `${name}.data.columns[${columnIndex}].id`),
        width,
      };
    });
    if (columns.length === 0) throw new Error(`block[${index}] table 至少需要一列`);
    assertUniqueIds(columns.map((column) => column.id), `block[${index}] table columns`);
    const rows = asArray(data.rows, `${name}.data.rows`).map((item, rowIndex) => {
      const row = asRecord(item, `${name}.data.rows[${rowIndex}]`);
      const cells = asArray(row.cells, `${name}.data.rows[${rowIndex}].cells`)
        .map((cellValue, cellIndex) => {
          const cell = asRecord(cellValue, `${name}.data.rows[${rowIndex}].cells[${cellIndex}]`);
          const content = parseRichText(cell.content);
          const images = parseCellImages(cell.images, content.text);
          return {
            id: asNonEmptyString(cell.id, `${name}.data.rows[${rowIndex}].cells[${cellIndex}].id`),
            content,
            ...(images.length ? { images } : {}),
            style: parseTableCellStyle(cell.style),
          };
        });
      if (cells.length !== columns.length) {
        throw new Error(`block[${index}] table row ${row.id ?? rowIndex} 单元格数量与列数不一致`);
      }
      assertUniqueIds(cells.map((cell) => cell.id), `block[${index}] table row cells`);
      const height = row.height === undefined || row.height === null
        ? null
        : asFinitePositiveNumber(row.height, `block[${index}].payload.data.rows[${rowIndex}].height`);
      return { id: asNonEmptyString(row.id, `block[${index}] table row id`), height, cells };
    });
    assertUniqueIds(rows.map((row) => row.id), `block[${index}] table rows`);
    const mergedRanges = asArray(data.mergedRanges, `${name}.data.mergedRanges`).map((value, rangeIndex) => {
      const range = asRecord(value, `${name}.data.mergedRanges[${rangeIndex}]`);
      return {
        startRowId: asNonEmptyString(range.startRowId, "table merge startRowId"),
        endRowId: asNonEmptyString(range.endRowId, "table merge endRowId"),
        startColumnId: asNonEmptyString(range.startColumnId, "table merge startColumnId"),
        endColumnId: asNonEmptyString(range.endColumnId, "table merge endColumnId"),
      };
    });
    validateTableMergedRanges(mergedRanges, rows, columns, `${name}.data.mergedRanges`);
    return { type, data: { columns, rows, mergedRanges } };
  }
  if (type === "extension") {
    assertKnownKeys(record, ["type", "data"], name);
    if (data.typeId === "oo.control") parsePromptRuns(data.raw);
    return {
      type,
      data: {
        typeId: asNonEmptyString(data.typeId, `${name}.data.typeId`),
        raw: data.raw,
      },
    };
  }
  throw new Error(`${name}.type 不支持：${type}`);
}

function parseCellImages(value: unknown, text: string): TableCellImage[] {
  if (value === undefined) return [];
  const images = asArray(value, "cell.images");
  if (!images.length) return [];
  if (images.length > 2000 || text.split("\ufffc").length - 1 !== images.length) {
    throw new Error("单元格图片数量或锚点无效");
  }
  return images.map(item => {
    const data = asRecord(item, "单元格图片");
    if (Object.keys(data).some(k => !["assetId", "alt", "width", "height"].includes(k))) throw new Error("单元格图片属性无效");
    const alt = asString(data.alt, "单元格图片替代文本");
    if (Array.from(alt).length > 2048) throw new Error("单元格图片替代文本过长");
    const size = (v: unknown) => {
      if (v === null || v === undefined) return null;
      if (typeof v !== "number" || !(v >= 1 && v <= 8192)) throw new Error("单元格图片尺寸无效");
      return v;
    };
    return { assetId: asNonEmptyString(data.assetId, "单元格图片 assetId"), alt,
      width: size(data.width), height: size(data.height) };
  });
}

function parseImageSize(value: unknown, name: string): ImageSize {
  if (value === undefined || value === null) return { width: null, height: null, lockAspectRatio: true };
  const size = asRecord(value, name);
  assertKnownKeys(size, ["width", "height", "lockAspectRatio"], name);
  const parseAxis = (axis: "width" | "height") => {
    const raw = size[axis];
    if (raw === undefined || raw === null) return null;
    const dimension = asFinitePositiveNumber(raw, `${name}.${axis}`);
    if (dimension < 24 || dimension > 8192) throw new Error(`${name}.${axis} 必须在 24 到 8192 之间`);
    return dimension;
  };
  return {
    width: parseAxis("width"),
    height: parseAxis("height"),
    lockAspectRatio: size.lockAspectRatio === undefined ? true : asBoolean(size.lockAspectRatio, `${name}.lockAspectRatio`),
  };
}

function parseImagePlacement(value: unknown, name: string): ImagePlacement {
  if (value === undefined || value === null) return { offsetX: 0, offsetY: 0 };
  const placement = asRecord(value, name);
  assertKnownKeys(placement, ["offsetX", "offsetY", "wrapSide"], name);
  const parseOffset = (axis: "offsetX" | "offsetY") => {
    const offset = placement[axis] === undefined ? 0 : asFiniteNumber(placement[axis], `${name}.${axis}`);
    if (offset < -8192 || offset > 8192) throw new Error(`${name}.${axis} 必须在 -8192 到 8192 之间`);
    return offset;
  };
  const offsetX = parseOffset("offsetX"), offsetY = parseOffset("offsetY");
  const side = placement.wrapSide;
  if (side === undefined || side === null) return { offsetX, offsetY };
  if (side !== "left" && side !== "right") throw new Error(`${name}.wrapSide 环绕方向无效`);
  if (side === "right" && offsetX !== 0) throw new Error(`${name}.offsetX 右侧环绕须贴齐栏右侧`);
  return { offsetX, offsetY, wrapSide: side };
}

function validateTableMergedRanges(
  ranges: TableRange[],
  rows: TableRow[],
  columns: TableColumn[],
  name: string,
): void {
  const rowIndex = new Map(rows.map((row, index) => [row.id, index]));
  const columnIndex = new Map(columns.map((column, index) => [column.id, index]));
  const indexed = ranges.map((range, index) => {
    const startRow = rowIndex.get(range.startRowId);
    const endRow = rowIndex.get(range.endRowId);
    const startColumn = columnIndex.get(range.startColumnId);
    const endColumn = columnIndex.get(range.endColumnId);
    if (startRow === undefined || endRow === undefined || startColumn === undefined || endColumn === undefined) {
      throw new Error(`${name}[${index}] 引用了不存在的行或列`);
    }
    if (startRow > endRow || startColumn > endColumn) {
      throw new Error(`${name}[${index}] 必须按文档顺序表示范围`);
    }
    if (startRow === endRow && startColumn === endColumn) {
      throw new Error(`${name}[${index}] 不能只包含一个单元格`);
    }
    return { startRow, endRow, startColumn, endColumn };
  });
  for (let index = 0; index < indexed.length; index += 1) {
    const current = indexed[index];
    for (let previousIndex = 0; previousIndex < index; previousIndex += 1) {
      const previous = indexed[previousIndex];
      const overlaps = current.startRow <= previous.endRow
        && previous.startRow <= current.endRow
        && current.startColumn <= previous.endColumn
        && previous.startColumn <= current.endColumn;
      if (overlaps) throw new Error(`${name}[${index}] 与 ${name}[${previousIndex}] 重叠`);
    }
  }
}

function parseTableCellStyle(value: unknown): TableCellStyle {
  if (value === undefined || value === null) return {};
  const style = asRecord(value, "table cell style");
  const fillColor = style.fillColor === undefined ? undefined : asNonEmptyString(style.fillColor, "table cell fillColor");
  const horizontalAlign = style.horizontalAlign === undefined ? undefined : asTableCellHorizontalAlign(style.horizontalAlign);
  const verticalAlign = style.verticalAlign === undefined ? undefined : asTableCellVerticalAlign(style.verticalAlign);
  const borders = style.borders === undefined ? undefined : parseTableBorderEdges(style.borders);
  return { fillColor, horizontalAlign, verticalAlign, borders, defaultTextStyle: style.defaultTextStyle == null ? null : parseInlineStyle(style.defaultTextStyle) };
}

function parseTableBorderEdges(value: unknown): TableBorderEdges {
  const edges = asRecord(value, "table cell borders");
  return {
    top: parseTableBorder(edges.top, "table cell borders.top"),
    right: parseTableBorder(edges.right, "table cell borders.right"),
    bottom: parseTableBorder(edges.bottom, "table cell borders.bottom"),
    left: parseTableBorder(edges.left, "table cell borders.left"),
    diagonalDown: parseTableBorder(edges.diagonalDown, "table cell borders.diagonalDown"),
    diagonalUp: parseTableBorder(edges.diagonalUp, "table cell borders.diagonalUp"),
  };
}

function parseTableBorder(value: unknown, name: string): TableBorder | undefined {
  if (value === undefined || value === null) return undefined;
  const border = asRecord(value, name);
  const style = border.style;
  if (style !== "solid" && style !== "dashed" && style !== "dotted" && style !== "double") {
    throw new Error(`${name}.style 无效`);
  }
  const color = asNonEmptyString(border.color, `${name}.color`);
  if (!/^#[0-9a-fA-F]{6}([0-9a-fA-F]{2})?$/.test(color)) {
    throw new Error(`${name}.color 必须是 #RRGGBB 或 #RRGGBBAA`);
  }
  const width = asFinitePositiveNumber(border.width, `${name}.width`);
  if (width > 32) throw new Error(`${name}.width 不能超过 32`);
  return { style, color, width };
}

function asTableCellHorizontalAlign(value: unknown): TableCellStyle["horizontalAlign"] {
  if (value === "left" || value === "center" || value === "right") return value;
  throw new Error("table cell horizontalAlign 无效");
}

function asTableCellVerticalAlign(value: unknown): TableCellStyle["verticalAlign"] {
  if (value === "top" || value === "middle" || value === "bottom") return value;
  throw new Error("table cell verticalAlign 无效");
}

function parseCodeBlockConfig(data: Record<string, unknown>, name: string): CodeBlockConfig {
  const title = data.title === undefined ? "" : asString(data.title, `${name}.title`);
  if (Array.from(title).length > 256) throw new Error(`${name}.title 不能超过 256 个字符`);
  const language = data.language === undefined
    ? DEFAULT_CODE_BLOCK_CONFIG.language
    : asCodeIdentifier(data.language, `${name}.language`);
  const theme = data.theme === undefined
    ? DEFAULT_CODE_BLOCK_CONFIG.theme
    : asCodeIdentifier(data.theme, `${name}.theme`);
  const height = data.height === undefined
    ? DEFAULT_CODE_BLOCK_CONFIG.height
    : asCodeBlockHeight(data.height, `${name}.height`);
  const showLineNumbers = data.showLineNumbers === undefined
    ? DEFAULT_CODE_BLOCK_CONFIG.showLineNumbers
    : asBoolean(data.showLineNumbers, `${name}.showLineNumbers`);
  const wrap = data.wrap === undefined
    ? DEFAULT_CODE_BLOCK_CONFIG.wrap
    : asBoolean(data.wrap, `${name}.wrap`);
  const indentMode = data.indentMode === undefined
    ? DEFAULT_CODE_BLOCK_CONFIG.indentMode
    : asCodeIndentMode(data.indentMode, `${name}.indentMode`);
  const indentWidth = data.indentWidth === undefined
    ? DEFAULT_CODE_BLOCK_CONFIG.indentWidth
    : asCodeIndentWidth(data.indentWidth, `${name}.indentWidth`);
  const fontSize = data.fontSize === undefined
    ? DEFAULT_CODE_BLOCK_CONFIG.fontSize
    : asCodeFontSize(data.fontSize, `${name}.fontSize`);
  return { title, language, theme, height, showLineNumbers, wrap, indentMode, indentWidth, fontSize };
}

function parseImageTransform(value: unknown, name: string): ImageTransform {
  if (value === undefined || value === null) return defaultImageTransform();
  const transform = asRecord(value, name);
  const cropValue = transform.crop === undefined || transform.crop === null ? {} : asRecord(transform.crop, `${name}.crop`);
  const crop = {
    top: cropValue.top === undefined ? 0 : asFiniteNumber(cropValue.top, `${name}.crop.top`),
    right: cropValue.right === undefined ? 0 : asFiniteNumber(cropValue.right, `${name}.crop.right`),
    bottom: cropValue.bottom === undefined ? 0 : asFiniteNumber(cropValue.bottom, `${name}.crop.bottom`),
    left: cropValue.left === undefined ? 0 : asFiniteNumber(cropValue.left, `${name}.crop.left`),
  };
  for (const [edge, amount] of Object.entries(crop)) {
    if (amount < 0 || amount >= 1) throw new Error(`${name}.crop.${edge} 必须在 0 到 1 之间`);
  }
  if (crop.left + crop.right >= 0.95 || crop.top + crop.bottom >= 0.95) {
    throw new Error(`${name}.crop 裁剪区域不能为空`);
  }
  return {
    crop,
    flipHorizontal: transform.flipHorizontal === undefined ? false : asBoolean(transform.flipHorizontal, `${name}.flipHorizontal`),
    flipVertical: transform.flipVertical === undefined ? false : asBoolean(transform.flipVertical, `${name}.flipVertical`),
  };
}

function validateBlockData(
  kind: DocumentBlockKind,
  data: BlockData,
  index: number,
): void {
  const kindType = kind.type;
  const knownStructural = new Set(["paragraph", "heading", "quote", "code", "image", "attachment", "table", "callout", "todo", "divider", "page", "columns", "column", "link", "extension"]);
  if (kindType === "attachment" && data.type !== "attachment") {
    throw new Error(`block[${index}] attachment 必须包含 attachment data`);
  }
  if (kindType === "image" && data.type !== "image") {
    throw new Error(`block[${index}] image 必须包含 image data`);
  }
  if (kindType === "table" && data.type !== "table") {
    throw new Error(`block[${index}] table 必须包含 table data`);
  }
  if (kindType === "code") {
    if (data.type !== "code") {
      throw new Error(`block[${index}] code 必须包含 code data`);
    }
  }
  if (kindType === "todo" && data.type !== "todo") {
    throw new Error(`block[${index}] todo 必须包含 todo data`);
  }
  if (kindType === "link" && data.type !== "link") {
    throw new Error(`block[${index}] link 必须包含 link data`);
  }
  if (kindType === "extension" && (data.type !== "extension" || data.data.typeId !== kind.typeId)) {
    throw new Error(`block[${index}] extension 必须包含匹配的 extension data`);
  }
  if (!knownStructural.has(kindType) && (data.type !== "extension" || data.data.typeId !== kindType)) {
    throw new Error(`block[${index}] unknown block 必须包含匹配的 extension data`);
  }
  if (kindType === "image" && data.type === "image" && !data.data.assetId.trim()) {
    throw new Error(`block[${index}] image assetId 不能为空`);
  }
  if (knownStructural.has(kindType) && kindType !== "image" && kindType !== "attachment" && kindType !== "table" && kindType !== "code" && kindType !== "todo" && kindType !== "link" && kindType !== "extension" && data.type !== "none") {
    throw new Error(`block[${index}] 文本 block 不允许携带结构化 data`);
  }
}

function parseDocumentBlockKind(value: unknown, index: number): DocumentBlockKind {
  const record = asRecord(value, `block[${index}].kind`);
  const type = asNonEmptyString(record.type, `block[${index}].kind.type`);
  switch (type) {
    case "paragraph":
    case "quote":
    case "code":
    case "image":
    case "attachment":
    case "table":
    case "callout":
    case "todo":
    case "divider":
    case "page":
    case "columns":
    case "column":
    case "link":
      return { type };
    case "heading": {
      const level = asPositiveInteger(record.level, `block[${index}].kind.level`);
      if (level > 9) throw new Error(`block[${index}] heading level 必须在 1 到 9 之间`);
      return { type, level };
    }
    case "extension":
      return { type, typeId: asNonEmptyString(record.typeId, `block[${index}].kind.typeId`) };
    default:
      // Preserve every unknown field. The Rust schema uses the same envelope when it writes it
      // back, so a client that does not understand a future block remains lossless.
      return { ...record, type };
  }
}

export interface PromptRun {
  start: number;
  end: number;
  style: {
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    strikethrough?: boolean;
    fontFamily?: string;
    fontSize?: number;
  };
}

export function parsePromptRuns(raw: unknown): PromptRun[] {
  if (!raw || typeof raw !== "object" || !("promptRunsV1" in raw)) return [];
  const item = asRecord(raw,"oo.control");
  const runs = asArray(item.promptRunsV1, "promptRunsV1");
  if (item.controlKind !== "prompt" || !runs.length || runs.length > 4096)
    throw new Error("格式文本控件的样式无效");
  for (const value of runs) {
    const run = asRecord(value,"promptRun");
    assertKnownKeys(run, ["start","end","style"],"promptRun");
    const style = asRecord(run.style, "promptRun.style");
    assertKnownKeys(style, ["bold","italic","underline","strikethrough","fontFamily","fontSize"], "promptRun.style");
    if ("fontFamily" in style && (typeof style.fontFamily !== "string" || !style.fontFamily.trim()
      || !/^[a-zA-Z0-9 _\u3400-\u9fff-]{1,80}$/.test(style.fontFamily))) throw new Error("格式文本控件字体无效");
    if ("fontSize" in style && (typeof style.fontSize !== "number" || !Number.isInteger(style.fontSize)
      || style.fontSize < 8 || style.fontSize > 96)) throw new Error("格式文本控件字号无效");
  }
  parseRichText({text:item.value, runs});
  return runs as PromptRun[];
}

function parseRichText(value: unknown): RichText {
  const record = asRecord(value, "rich text");
  const text = asString(record.text, "rich text text");
  const textLength = Array.from(text).length;
  const runs = asArray(record.runs, "rich text runs").map((run, index) => {
    const item = asRecord(run, `run[${index}]`);
    if (!("style" in item)) throw new Error(`run[${index}].style 是必需字段；旧 attrs 不再属于在线 schema`);
    const style = parseInlineStyle(item.style, `run[${index}].style`);
    return {
      start: asNonNegativeInteger(item.start, `run[${index}].start`),
      end: asPositiveInteger(item.end, `run[${index}].end`),
      style,
    };
  });
  let expectedStart = 0;
  for (const [index, run] of runs.entries()) {
    if (run.start !== expectedStart || run.start >= run.end || run.end > textLength) {
      throw new Error(`run[${index}] 区间无效：${run.start}..${run.end}，文本长度 ${textLength}`);
    }
    expectedStart = run.end;
  }
  if (runs.length > 0 && expectedStart !== textLength) {
    throw new Error("rich text runs 未覆盖全文");
  }
  return {
    text,
    runs,
  };
}

export function isPhonetic(value: unknown): value is string {
  return typeof value === "string" && value.length > 0 && Array.from(value).length <= 24
    && !/[\s\u0000-\u001f\u007f-\u009f]/u.test(value);
}

export function parseInlineStyle(value: unknown, name = "inlineStyle"): InlineStyle {
  const style = asRecord(value ?? {}, name);
  const known = new Set(["bold", "italic", "underline", "underlineStyle", "underlineColor", "doubleStrike", "enclosure", "phonetic", "fontCaps", "letterSpacing", "charScale", "snapToGrid", "strikethrough", "westernFontFamily", "fontFamily", "fontSize", "color", "highlight", "shading", "verticalAlign", "link"]);
  for (const key of Object.keys(style)) {
    if (!known.has(key)) throw new Error(`${name}.${key} 不是受支持的行内样式字段`);
  }
  for (const key of ["bold", "italic", "underline", "strikethrough"] as const) {
    if (style[key] !== undefined && typeof style[key] !== "boolean") throw new Error(`${name}.${key} 必须是布尔值`);
  }
  const { underlineStyle, underlineColor, doubleStrike, fontCaps, letterSpacing, charScale } = style;
  if (style.snapToGrid !== undefined && typeof style.snapToGrid !== "boolean") throw new Error(name + ".snapToGrid 必须是布尔值");
  if (doubleStrike !== undefined && (typeof doubleStrike !== "boolean" || (doubleStrike && !style.strikethrough))) throw new Error(`${name}.doubleStrike 无效`);
  if (style.enclosure != null && !isCharacterEnclosure(style.enclosure)) throw new Error(name + ".enclosure 无效");
  if (style.phonetic != null && !isPhonetic(style.phonetic)) throw new Error(name + ".phonetic 无效");
  if (fontCaps != null && fontCaps !== "allCaps" && fontCaps !== "smallCaps") throw new Error(`${name}.fontCaps 无效`);
  if (underlineColor != null && (!style.underline || typeof underlineColor !== "string" || !isStrictColor(underlineColor))) throw new Error(`${name}.underlineColor 无效`);
  if (underlineStyle != null && !isUnderlineStyle(underlineStyle)) throw new Error(`${name}.underlineStyle 无效`);
  if (letterSpacing != null && (typeof letterSpacing !== "number" || !Number.isFinite(letterSpacing) || letterSpacing < -128 || letterSpacing > 128)) {
    throw new Error(`${name}.letterSpacing 必须介于 -128 和 128 像素之间`);
  }
  if (charScale != null && (typeof charScale !== "number" || !Number.isInteger(charScale) || charScale < 1 || charScale > 600)) {
    throw new Error(`${name}.charScale 必须是 1 到 600 之间的整数`);
  }
  const fontSize = style.fontSize === undefined || style.fontSize === null ? null : style.fontSize;
  if (fontSize !== null
    && (typeof fontSize !== "number" || !Number.isFinite(fontSize)
      || fontSize <= 0 || fontSize > 512)) {
    throw new Error(`${name}.fontSize 必须在 0 到 512 之间`);
  }
  for (const key of ["fontFamily", "westernFontFamily", "color", "highlight", "shading"] as const) {
    if (style[key] !== undefined && style[key] !== null && (typeof style[key] !== "string" || !style[key].trim())) {
      throw new Error(`${name}.${key} 必须是非空字符串`);
    }
  }
  if (style.color !== undefined && style.color !== null && typeof style.color === "string" && !isStrictColor(style.color)) throw new Error(`${name}.color 颜色 token 无效`);
  if (style.shading != null && (typeof style.shading !== "string" || !isStrictColor(style.shading))) throw new Error(`${name}.shading 颜色 token 无效`);
  if (style.highlight !== undefined && style.highlight !== null && typeof style.highlight === "string" && !isStrictColor(style.highlight)) throw new Error(`${name}.highlight 颜色 token 无效`);
  if (style.verticalAlign !== undefined && style.verticalAlign !== null
    && style.verticalAlign !== "baseline" && style.verticalAlign !== "superscript" && style.verticalAlign !== "subscript") {
    throw new Error(`${name}.verticalAlign 无效`);
  }
  return {
    bold: style.bold === true,
    italic: style.italic === true,
    underline: style.underline === true,
    ...(underlineStyle != null ? { underlineStyle } : {}),
    ...(underlineColor != null ? { underlineColor } : {}),
    ...(typeof style.westernFontFamily === "string" ? { westernFontFamily: style.westernFontFamily } : {}),
    ...(style.enclosure != null ? { enclosure: { shape:style.enclosure.shape, size:style.enclosure.size, ...(style.enclosure.pair ? {pair:true} : {}) } } : {}),
    ...(style.phonetic != null ? { phonetic: style.phonetic } : {}),
    ...(fontCaps != null ? { fontCaps } : {}),
    ...(doubleStrike ? { doubleStrike } : {}),
    ...(letterSpacing != null ? { letterSpacing } : {}),
    ...(style.snapToGrid !== undefined ? { snapToGrid: style.snapToGrid } : {}),
    ...(charScale != null ? { charScale } : {}),
    strikethrough: style.strikethrough === true,
    fontFamily: style.fontFamily === undefined || style.fontFamily === null ? null : style.fontFamily as string,
    fontSize: fontSize as number | null,
    color: style.color === undefined || style.color === null ? null : style.color as string,
    ...(style.shading != null ? { shading: style.shading } : {}),
    highlight: style.highlight === undefined || style.highlight === null ? null : style.highlight as string,
    verticalAlign: style.verticalAlign === undefined || style.verticalAlign === null ? null : style.verticalAlign as VerticalAlign,
    link: style.link == null ? null : parseInlineLink(style.link),
  };
}

export function isStrictColor(value: string): boolean {
  const trimmed = value.trim();
  if (/^#[0-9a-fA-F]{3,4}$/.test(trimmed) || /^#[0-9a-fA-F]{6}(?:[0-9a-fA-F]{2})?$/.test(trimmed)) return true;
  const match = trimmed.match(/^rgba?\(([^)]+)\)$/i);
  if (!match) return false;
  const parts = match[1].split(",").map((part) => part.trim());
  if ((trimmed.toLowerCase().startsWith("rgb(") && parts.length !== 3)
    || (trimmed.toLowerCase().startsWith("rgba(") && parts.length !== 4)) return false;
  if (parts.slice(0, 3).some((part) => !/^\d+$/.test(part) || Number(part) > 255)) return false;
  return parts.length === 3 || (/^\d*\.?\d+$/.test(parts[3]) && Number(parts[3]) >= 0 && Number(parts[3]) <= 1);
}

function parseGrid(value: unknown): DocumentGrid {
  const record = asRecord(value, "pageSetup.grid");
  const grid: DocumentGrid = {};
  if (!Object.keys(record).length) throw new Error("pageSetup.grid 不能为空");
  for (const [key, raw] of Object.entries(record)) {
    if (key !== "linePitchTwips" && key !== "charSpace") throw new Error("未知的 pageSetup.grid 字段");
    const n = asFiniteNumber(raw, "pageSetup.grid." + key);
    const [min, max] = key === "linePitchTwips" ? [1, 31680] : [-40960, 393216];
    if (!Number.isInteger(n) || n < min || n > max) throw new Error("pageSetup.grid 参数越界");
    grid[key] = n;
  }
  return grid;
}

function parsePageSetup(value: unknown): ArtifactPageSetup {
  const record = asRecord(value, "pageSetup");
  const pageSetup = {
    ...(record.grid !== undefined ? { grid: parseGrid(record.grid) } : {}),
    width: asFiniteNumber(record.width, "pageSetup.width"),
    height: asFiniteNumber(record.height, "pageSetup.height"),
    marginTop: asFiniteNumber(record.marginTop, "pageSetup.marginTop"),
    marginRight: asFiniteNumber(record.marginRight, "pageSetup.marginRight"),
    marginBottom: asFiniteNumber(record.marginBottom, "pageSetup.marginBottom"),
    marginLeft: asFiniteNumber(record.marginLeft, "pageSetup.marginLeft"),
  };
  if (pageSetup.width <= 0 || pageSetup.height <= 0) {
    throw new Error("pageSetup 宽高必须大于 0");
  }
  if ([pageSetup.marginTop, pageSetup.marginRight, pageSetup.marginBottom, pageSetup.marginLeft]
    .some((margin) => margin < 0)) {
    throw new Error("pageSetup 页边距不能为负数");
  }
  if (pageSetup.marginLeft + pageSetup.marginRight >= pageSetup.width
    || pageSetup.marginTop + pageSetup.marginBottom >= pageSetup.height) {
    throw new Error("pageSetup 页边距必须小于页面尺寸");
  }
  return pageSetup;
}

export function parseSpreadsheetModel(value: unknown): SpreadsheetModel {
  const record = asRecord(value, "spreadsheet data");
  const metadata = parseSpreadsheetMetadata(record.metadata, "spreadsheet.metadata");
  const rawSheets = asArray(record.sheets, "spreadsheet sheets");
  const ids = new Set<string>();
  const sheets = rawSheets.map((rawSheet, index) => {
    const sheet = asRecord(rawSheet, `sheet[${index}]`);
    const id = asNonEmptyString(sheet.id, `sheet[${index}].id`);
    if (ids.has(id)) throw new Error(`sheet id 重复：${id}`);
    ids.add(id);
    const name = asNonEmptyString(sheet.name, `sheet[${index}].name`);
    const cells = asArray(sheet.cells, `sheet[${index}].cells`).map((rawCell, cellIndex) => {
      const cell = asRecord(rawCell, `sheet[${index}].cell[${cellIndex}]`);
      const row = asNonNegativeInteger(cell.row, `sheet[${index}].cell[${cellIndex}].row`);
      const column = asNonNegativeInteger(cell.column, `sheet[${index}].cell[${cellIndex}].column`);
      const attrs = parseCellAttributes(cell.attrs, `sheet[${index}].cell[${cellIndex}].attrs`);
      return {
        row,
        column,
        // Rust 端 Option::None 序列化为显式 null（不是缺省），必须与 undefined 一并豁免。
        ...(cell.value === undefined || cell.value === null ? {} : { value: cell.value }),
        ...(cell.formula === undefined || cell.formula === null
          ? {}
          : { formula: asString(cell.formula, `sheet[${index}].cell[${cellIndex}].formula`) }),
        attrs,
        ...(cell.style === undefined || cell.style === null
          ? {}
          : { style: parseCellStyle(cell.style, `sheet[${index}].cell[${cellIndex}].style`) }),
      } satisfies CellModel;
    });
    // Strict row-major order already proves uniqueness, including across row boundaries.
    const ordered = cells.every((cell, i) => {
      if (i === 0) return true;
      const previous = cells[i - 1]!;
      return previous.row < cell.row || (previous.row === cell.row && previous.column < cell.column);
    });
    if (!ordered && new Set(cells.map((cell) => `${cell.row}:${cell.column}`)).size !== cells.length) {
      throw new Error(`sheet[${index}] 存在重复 cell 坐标`);
    }
    return {
      id,
      name,
      cells,
      metadata: parseSheetMetadata(sheet.metadata, `sheet[${index}].metadata`),
    } satisfies SheetModel;
  });
  const nameKey = (key: NonNullable<CellLinkTarget["namedRange"]>) => JSON.stringify([key.scopeSheetId, key.name.toLowerCase()]);
  const definitions = new Map(metadata.namedRanges.map(named => [nameKey(named), named]));
  if (definitions.size !== metadata.namedRanges.length) throw new Error("spreadsheet.metadata.namedRanges 同一作用域中存在重名");
  for (const sheet of sheets) {
    if (sheet.metadata.smartTable) validateSmartRecords(sheet);
    const pivots = sheet.metadata.pivots ?? [];
    const intersects = (a: GridRange, b: GridRange) =>
      a.startRow <= b.endRow && b.startRow <= a.endRow && a.startColumn <= b.endColumn && b.startColumn <= a.endColumn;
    for (const [i, { id, source, output }] of pivots.entries()) {
      if (!ids.has(source.sheetId) || (source.sheetId === sheet.id && intersects(output, source.range))
        || pivots.slice(0, i).some(p => p.id === id || intersects(p.output, output))
        || sheet.metadata.mergedRanges.some(r => intersects(r, output))
        || sheet.metadata.media.some(m => intersects(m.anchor, output))) throw new Error("透视表来源、标识或结果区域无效");
    }
    for (const { attrs } of sheet.cells) {
      const link = attrs.internalLink;
      if (link && !ids.has(link.sheetId)) throw new Error("internalLink 目标工作表不存在");
      if (link?.namedRange) {
        const named = definitions.get(nameKey(link.namedRange));
        if (!named || named.name !== link.namedRange.name || named.sheetId !== link.sheetId
          || named.range.startRow !== link.range.startRow || named.range.endRow !== link.range.endRow
          || named.range.startColumn !== link.range.startColumn || named.range.endColumn !== link.range.endColumn) {
          throw new Error("internalLink 命名区域与目标地址不符");
        }
      }
    }
  }
  if (metadata.activeSheetId !== null && !ids.has(metadata.activeSheetId)) {
    throw new Error(`spreadsheet.metadata.activeSheetId 不存在：${metadata.activeSheetId}`);
  }
  for (const named of metadata.namedRanges) {
    if (!ids.has(named.sheetId) || (named.scopeSheetId !== null && !ids.has(named.scopeSheetId))) {
      throw new Error(`spreadsheet.metadata.namedRanges 无效、重名或引用未知 sheet：${named.name}`);
    }
  }
  return { metadata, sheets };
}

function parseSpreadsheetMetadata(value: unknown, name: string): SpreadsheetMetadata {
  if (value === undefined || value === null) {
    return { activeSheetId: null, calculationMode: "automatic", dateSystem: "excel1900", namedRanges: [] };
  }
  const record = asRecord(value, name);
  const activeSheetId = record.activeSheetId === undefined || record.activeSheetId === null
    ? null
    : asNonEmptyString(record.activeSheetId, `${name}.activeSheetId`);
  const calculationMode = record.calculationMode === undefined ? "automatic" : record.calculationMode;
  if (calculationMode !== "automatic" && calculationMode !== "manual") throw new Error(`${name}.calculationMode 无效`);
  const dateSystem = record.dateSystem === undefined ? "excel1900" : record.dateSystem;
  if (dateSystem !== "excel1900" && dateSystem !== "excel1904") throw new Error(`${name}.dateSystem 无效`);
  const namedRanges = asArray(record.namedRanges ?? [], `${name}.namedRanges`).map((raw, index) => {
    const named = asRecord(raw, `${name}.namedRanges[${index}]`);
    const rangeName = asString(named.name, `${name}.namedRanges[${index}].name`);
    if (!rangeName.trim()) throw new Error(`${name}.namedRanges[${index}].name 不能为空`);
    return {
      name: rangeName,
      scopeSheetId: named.scopeSheetId === undefined || named.scopeSheetId === null ? null : asString(named.scopeSheetId, `${name}.namedRanges[${index}].scopeSheetId`),
      sheetId: asString(named.sheetId, `${name}.namedRanges[${index}].sheetId`),
      range: parseGridRange(named.range, `${name}.namedRanges[${index}].range`),
    } satisfies SpreadsheetNamedRange;
  });
  return { activeSheetId, calculationMode, dateSystem, namedRanges };
}

function parsePivot(value: unknown, path: string): SpreadsheetPivot {
  const p = asRecord(value, path);
  assertKnownKeys(p, ["id", "fields", "source", "output"], path);
  const source = asRecord(p.source, path + ".source");
  assertKnownKeys(source, ["sheetId", "range"], path);
  const area = (raw: unknown, limit: number) => {
    const r = parseGridRange(raw, path);
    if (r.endRow >= 1048576 || r.endColumn >= 16384 ||
      (r.endRow - r.startRow + 1) * (r.endColumn - r.startColumn + 1) > limit) throw new Error(path + " 区域过大");
    return r;
  };
  const range = area(source.range, 1_000_000);
  const output = area(p.output, 100_000);
  if (range.startRow === range.endRow || output.startRow + 2 > output.endRow || output.startColumn === output.endColumn)
    throw new Error(path + " 区域无效");
  const f = asRecord(p.fields, path + ".fields");
  assertKnownKeys(f, ["rowField", "columnField", "valueField", "aggregation", "showAs", "base", "filterField", "filterValue", "filterHeader", "rowSort",
    "columnSort", "rowLabel", "columnLabel", "valueLabel", "rowLevels", "columnLevels", "additionalValues",
    "additionalFilterValues", "rowSubtotals", "columnSubtotals", "hiddenRowSubtotals", "hiddenColumnSubtotals"], path);
  const field = (v: unknown) => {
    const n = asNonNegativeInteger(v, path);
    if (n < range.startColumn || n > range.endColumn) throw new Error(path + " 字段越界");
    return n;
  };
  const sort = (v: unknown) => {
    if (v == null) return null;
    if (v === "ascending" || v === "descending") return v;
    throw new Error(path + " 排序无效");
  };
  const label = (v: unknown) => {
    if (v == null) return null;
    const text = asNonEmptyString(v, path);
    if (!text.trim() || [...text].length > 128) throw new Error(path + " 名称无效");
    return text;
  };
  const aggregation = (a: unknown): PivotAggregation => {
    if (a === "sum" || a === "count" || a === "min" || a === "max" || a === "average") return a;
    throw new Error(path + " 汇总方式无效");
  };
  const extra = (v: unknown) => {
    const list = v === undefined ? [] : asArray(v, path);
    if (list.length > 7) throw new Error(path + " 每个区域最多 8 个字段");
    return list.map(item => asRecord(item, path));
  };
  const levels = (value: unknown, first: number | null): PivotLevel[] => {
    const used = new Set([first]);
    return extra(value).map(level => {
      assertKnownKeys(level, ["field", "sort", "label"], path);
      const col = field(level.field);
      if (first === null || used.has(col)) throw new Error(path + " 分组字段重复或缺少主字段");
      used.add(col);
      return { field: col, sort: sort(level.sort), label: label(level.label) };
    });
  };
  const rowField = field(f.rowField), columnField = f.columnField == null ? null : field(f.columnField);
  const rowLevels = levels(f.rowLevels, rowField), columnLevels = levels(f.columnLevels, columnField);
  const a = aggregation(f.aggregation), valueField = field(f.valueField);
  const display = (v: unknown): PivotShowAs => {
    if (v === undefined || v === "normal") return "normal";
    if (v === "percentOfGrandTotal" || v === "percentOfRow" || v === "percentOfColumn" ||
        v === "percentOfParentRow" || v === "percentOfParentColumn" || v === "index" ||
        v === "runningTotal" || v === "percentRunningTotal" || v === "rankAscending" || v === "rankDescending" ||
        v === "differenceFrom" || v === "percentDifferenceFrom" || v === "percentOfBase") return v;
    throw new Error(path + " 值显示方式无效");
  };
  const parseBase = (raw: unknown, show: PivotShowAs): PivotBase | undefined => {
    const needsItem = ["differenceFrom", "percentDifferenceFrom", "percentOfBase"].includes(show);
    if (!needsItem && !["runningTotal", "percentRunningTotal", "rankAscending", "rankDescending"].includes(show)) {
      if (raw != null) throw new Error(path + " 多余的基准字段");
      return;
    }
    const b = asRecord(raw, path + ".base");
    assertKnownKeys(b, ["axis", "field", "item"], path);
    if (b.axis !== "row" && b.axis !== "column") throw new Error(path + " 基准方向无效");
    const col = field(b.field);
    const keys = b.axis === "row" ? [rowField, ...rowLevels.map(l => l.field)] : [columnField, ...columnLevels.map(l => l.field)];
    if (!keys.includes(col)) throw new Error(path + " 请重新选择基准字段");
    const base: PivotBase = { axis: b.axis, field: col };
    if (needsItem !== (b.item != null)) throw new Error(path + " 基准项无效");
    if (b.item === "previous" || b.item === "next") base.item = b.item;
    else if (needsItem) {
      const item = asRecord(b.item, path + ".base.item");
      assertKnownKeys(item, ["value"], path);
      base.item = { value: asString(item.value, path) };
    }
    return base;
  };
  const showAs = display(f.showAs), base = parseBase(f.base, showAs);
  const used = new Set([JSON.stringify([valueField, a, showAs, base])]);
  const additionalValues = extra(f.additionalValues).map(item => {
    assertKnownKeys(item, ["field", "aggregation", "showAs", "base", "label"], path);
    const col = field(item.field), op = aggregation(item.aggregation);
    const showAs = display(item.showAs), base = parseBase(item.base, showAs);
    const key = JSON.stringify([col, op, showAs, base]);
    if (used.has(key)) throw new Error(path + " 汇总指标重复");
    used.add(key);
    return { field: col, aggregation: op, ...(showAs === "normal" ? {} : { showAs }), ...(base ? { base } : {}), label: label(item.label) };
  });
  const additionalFilterValues = f.additionalFilterValues === undefined ? [] :
    asArray(f.additionalFilterValues, path).map(v => asString(v, path));
  if (additionalFilterValues.length >= 1_000_000 || additionalFilterValues.length && (f.filterValue == null ||
      new Set([f.filterValue, ...additionalFilterValues]).size !== additionalFilterValues.length + 1))
    throw new Error(path + " 筛选取值缺失、重复或过多");
  const hiddenSubtotals = (flag: unknown, levels: PivotLevel[], omitted: unknown) => {
    if (flag !== undefined && (typeof flag !== "boolean" || flag && !levels.length)) throw new Error(path + " 小计配置无效");
    const hidden = omitted === undefined ? [] : asArray(omitted, path).map(v => asNonNegativeInteger(v, path));
    if (hidden.length && (!flag || hidden.length >= levels.length ||
        hidden.some((depth, i) => depth >= levels.length || i > 0 && depth <= hidden[i - 1])))
      throw new Error(path + " 小计层级无效");
    return hidden;
  };
  const hiddenRowSubtotals = hiddenSubtotals(f.rowSubtotals, rowLevels, f.hiddenRowSubtotals);
  const hiddenColumnSubtotals = hiddenSubtotals(f.columnSubtotals, columnLevels, f.hiddenColumnSubtotals);
  if (f.filterHeader !== undefined && typeof f.filterHeader !== "boolean") throw new Error(path + " 报表筛选行配置无效");
  if (f.filterHeader && output.startRow + 4 > output.endRow) throw new Error(path + " 报表筛选行超出输出范围");
  if (f.filterField == null && (f.filterValue != null || f.filterHeader)) throw new Error(path + " 缺少筛选字段");
  return {
    id: asNonEmptyString(p.id, path + ".id"), output,
    source: { sheetId: asNonEmptyString(source.sheetId, path + ".source.sheetId"), range },
    fields: {
      rowField, columnField, valueField,
      ...(f.filterHeader ? { filterHeader: true } : {}),
      ...(additionalFilterValues.length ? { additionalFilterValues } : {}),
      ...(f.rowSubtotals ? { rowSubtotals: true } : {}),
      ...(f.columnSubtotals ? { columnSubtotals: true } : {}),
      ...(hiddenRowSubtotals.length ? { hiddenRowSubtotals } : {}),
      ...(hiddenColumnSubtotals.length ? { hiddenColumnSubtotals } : {}),
      ...(rowLevels.length ? { rowLevels } : {}),
      ...(columnLevels.length ? { columnLevels } : {}),
      ...(additionalValues.length ? { additionalValues } : {}),
      ...(showAs === "normal" ? {} : { showAs }), ...(base ? { base } : {}),
      aggregation: a, filterField: f.filterField == null ? null : field(f.filterField),
      filterValue: f.filterValue == null ? null : asString(f.filterValue, path),
      rowSort: sort(f.rowSort), columnSort: sort(f.columnSort),
      rowLabel: label(f.rowLabel), columnLabel: label(f.columnLabel), valueLabel: label(f.valueLabel),
    },
  };
}

function parseSmartTable(value: unknown): SmartTable {
  const table = asRecord(value, "smartTable");
  assertKnownKeys(table, ["version","fields","views","announcement","dashboard","automations","deletedRecords"], "smartTable");
  const names = new Set<string>();
  function unique(value: unknown) {
    const name = asNonEmptyString(value, "智能表名称");
    if (name.trim() !== name || [...name].length > 80 || names.has(name)) throw new Error("智能表名称重复或无效");
    names.add(name);
    return name;
  }
  const fields = asArray(table.fields, "fields").map((raw): SmartField => {
    const f = asRecord(raw, "field");
    assertKnownKeys(f, ["name","kind","options"], "field");
    const options = asStringArray(f.options, "options");
    const kind = f.kind;
    if (kind !== "text" && kind !== "number" && kind !== "date" && kind !== "select" && kind !== "multiSelect" && kind !== "member" && kind !== "relation" && kind !== "checkbox" && kind !== "image")
      throw new Error("智能表列类型无效");
    if ((kind === "multiSelect" && options.some(o => /[,，\r\n]/.test(o))) || (kind === "select" || kind === "multiSelect") !== !!options.length || options.length > 100 || new Set(options).size !== options.length ||
      options.some(s => !s || s.trim() !== s || [...s].length > 80)) throw new Error("智能表列选项无效");
    return { name: unique(f.name), kind, options };
  });
  names.clear();
  const views = asArray(table.views, "views").map((raw): SmartView => {
    const v = asRecord(raw, "view");
    assertKnownKeys(v, ["name","kind","start","end","group","filter","query","sort","descending","thenBy","conditions","subgroups"], "view");
    const kind = v.kind;
    if (kind !== "grid" && kind !== "board" && kind !== "calendar" && kind !== "gallery" && kind !== "gantt" && kind !== "form")
      throw new Error("智能表视图类型无效");
    const view: SmartView = { name: unique(v.name), kind, query: asString(v.query,"query"), descending: asBoolean(v.descending,"descending") };
    for (const key of ["start","end","group","sort","filter"] as const) {
      if (v[key] == null) continue;
      const i = asNonNegativeInteger(v[key],key);
      if (!fields[i] || fields[i].kind === "image" || ((key === "start" || key === "end") && fields[i].kind !== "date"))
        throw new Error("智能表视图列引用无效");
      view[key] = i;
    }
    const column = (value: unknown) => {
      const i = asNonNegativeInteger(value, "column");
      if (!fields[i] || fields[i].kind === "image") throw new Error("智能表视图列引用无效");
      return i;
    };
    if (v.conditions !== undefined) {
      view.conditions = asArray(v.conditions, "conditions").map(item => {
        const c = asRecord(item, "condition");
        assertKnownKeys(c, ["column", "query"], "condition");
        const query = asString(c.query, "query");
        if (!query.trim() || [...query].length > 200) throw new Error("筛选条件无效");
        return { column: column(c.column), query };
      });
      if (view.conditions.length > 15) throw new Error("最多支持 16 个筛选条件");
    }
    if (v.thenBy !== undefined) {
      view.thenBy = asArray(v.thenBy, "thenBy").map(item => {
        const s = asRecord(item, "sort");
        assertKnownKeys(s, ["column", "descending"], "sort");
        return { column: column(s.column), descending: asBoolean(s.descending, "descending") };
      });
      if (view.thenBy.length && (view.sort == null || view.thenBy.length > 15 ||
        new Set([view.sort, ...view.thenBy.map(s => s.column)]).size !== view.thenBy.length + 1))
        throw new Error("排序列无效或重复");
    }
    if (v.subgroups !== undefined) {
      view.subgroups = asArray(v.subgroups, "subgroups").map(column);
      if (view.subgroups.length && (view.group == null || (kind !== "grid" && kind !== "gallery" && kind !== "board") ||
        view.subgroups.length > 2 || new Set([view.group, ...view.subgroups]).size !== view.subgroups.length + 1))
        throw new Error("分组列无效或重复");
    }
    if ([...view.query].length > 200 || (kind === "board" && view.group == null) ||
        ((kind === "calendar" || kind === "gantt") && view.start == null) || (kind === "gantt" && view.end == null))
      throw new Error("智能表视图设置无效");
    return view;
  });
  const announcement = asString(table.announcement,"announcement");
  if (table.version !== 1 || !fields.length || fields.length > 128 || !views.length || views.length > 32 ||
      [...announcement].length > 2000) throw new Error("智能表定义无效");
  function label(raw: unknown) {
    const text = asNonEmptyString(raw, "名称");
    if (text.trim() !== text || [...text].length > 80) throw new Error("智能表名称无效");
    return text;
  }
  function ref(raw: unknown, image = false) {
    if (raw == null) return undefined;
    const index = asNonNegativeInteger(raw, "列");
    if (!fields[index] || (!image && fields[index].kind === "image")) throw new Error("智能表引用列无效");
    return index;
  }
  const dashboard = asArray(table.dashboard === undefined ? [] : table.dashboard,"dashboard").map((raw): SmartChart => {
    const c = asRecord(raw,"chart");
    assertKnownKeys(c,["title","kind","group","value","aggregation","wide"],"chart");
    const {kind, aggregation} = c, group = ref(c.group), value = ref(c.value);
    if ((kind !== "metric" && kind !== "bar" && kind !== "column" && kind !== "line" && kind !== "donut") ||
        (aggregation !== "sum" && aggregation !== "count" && aggregation !== "average") ||
        (kind === "metric") !== (group === undefined) || (aggregation === "count") !== (value === undefined) ||
        (value !== undefined && fields[value].kind !== "number")) throw new Error("仪表盘设置无效");
    return {title: label(c.title), kind, aggregation, group, value, wide:asBoolean(c.wide,"wide")};
  });
  names.clear();
  const automations = asArray(table.automations === undefined ? [] : table.automations,"automations").map((raw): SmartRule => {
    const r = asRecord(raw,"rule");
    assertKnownKeys(r,["id","name","trigger","enabled","column","filter","equals","recipient"],"rule");
    const {trigger} = r, column = ref(r.column,true), filter = ref(r.filter);
    const equals = asString(r.equals,"equals"), recipient = asString(r.recipient,"recipient");
    if ((trigger !== "created" && trigger !== "updated" && trigger !== "due") ||
        (trigger === "created" && column !== undefined) || (trigger === "due" && (column === undefined || fields[column].kind !== "date")) ||
        [...equals].length > 200 || (filter === undefined) !== (equals === "") ||
        recipient.trim() !== recipient || [...recipient].length > 128) throw new Error("自动化流程设置无效");
    return {id:unique(r.id), name:label(r.name), enabled:asBoolean(r.enabled,"enabled"), trigger, column, filter, equals, recipient};
  });
  if (dashboard.length > 32 || automations.length > 16) throw new Error("智能表图表或流程超出上限");
  const deletedRecords = asArray(table.deletedRecords === undefined ? [] : table.deletedRecords, "deletedRecords").map(item => {
    const entry = asRecord(item, "deletedRecord");
    assertKnownKeys(entry, ["row", "revision"], "deletedRecord");
    const row = asNonNegativeInteger(entry.row, "row"), revision = asNonNegativeInteger(entry.revision, "revision");
    if (!row || row >= 1048576 || !revision || !Number.isSafeInteger(revision)) throw new Error("回收站记录位置无效");
    return { row, revision };
  });
  if (deletedRecords.length > 1000 || new Set(deletedRecords.map(r => r.revision + "/" + r.row)).size !== deletedRecords.length)
    throw new Error("回收站记录过多或重复");
  return {version:1, fields, views, announcement, ...(deletedRecords.length ? {deletedRecords} : {}), ...(dashboard.length ? {dashboard} : {}), ...(automations.length ? {automations} : {})};
}

// Same wire format as oo_schema::SmartRelation. Row 0 is the header.
export function smartRelation(value: unknown) {
  if (typeof value !== "string") return null;
  const parts = /^([a-f0-9]{8}-(?:[a-f0-9]{4}-){3}[a-f0-9]{12})@([1-9]\d*):(0|[1-9]\d*):([1-9]\d*)$/.exec(value);
  if (!parts) return null;
  const [, book, rev, index, record] = parts;
  const revision = Number(rev), sheet = Number(index), row = Number(record);
  if (!Number.isSafeInteger(revision) || sheet >= 65536 || row >= 1048576) return null;
  return { book: book!, revision, sheet, row };
}

export function validSmartValue(field: SmartField, value: unknown): boolean {
  switch (field.kind) {
    case "checkbox": return typeof value === "boolean";
    case "text": return typeof value === "string";
    case "number": return typeof value === "number" && Number.isFinite(value);
    case "member": return typeof value === "string" && /^[A-Za-z0-9_.-]{1,128}$/.test(value);
    case "relation": return !!smartRelation(value);
    case "multiSelect": {
      if (typeof value !== "string") return false;
      const values = value.split(",");
      return new Set(values).size === values.length && values.every(v => field.options.includes(v));
    }
    case "select": return typeof value === "string" && field.options.includes(value);
    case "image": return typeof value === "string" && value.length <= 524311 && /^data:image\/jpeg;base64,\/9j\/[A-Za-z0-9+/=]+$/.test(value);
    case "date": return typeof value === "string" && /^(?!0000)\d{4}-\d{2}-\d{2}$/.test(value) &&
      Number.isFinite(Date.parse(value)) && new Date(value).toISOString().slice(0,10) === value;
  }
}

function validateSmartRecords(sheet: SheetModel) {
  const {fields} = sheet.metadata.smartTable!;
  let headers = 0;
  for (const c of sheet.cells) {
    if (c.row >= 1_048_576 || c.formula != null) throw new Error("智能表行号或公式无效");
    if (c.value == null) continue;
    const field = fields[c.column];
    if (!field || (c.row === 0 ? c.value !== field.name : !validSmartValue(field, c.value))) throw new Error("智能表列内容无效");
    if (!c.row) headers++;
  }
  if (headers !== fields.length || sheet.metadata.mergedRanges.length || sheet.metadata.pivots?.length)
    throw new Error("智能表表头或区域无效");
}

function parseSheetMetadata(value: unknown, name: string): SheetMetadata {
  if (value === undefined || value === null) return defaultSheetMetadata();
  const record = asRecord(value, name);
  const visibility = record.visibility === undefined ? "visible" : record.visibility;
  if (visibility !== "visible" && visibility !== "hidden" && visibility !== "veryHidden") throw new Error(`${name}.visibility 无效`);
  const freeze = record.freeze === undefined ? { rows: 0, columns: 0 } : parseFreezePane(record.freeze, `${name}.freeze`);
  const rowCount = record.rowCount === undefined || record.rowCount === null ? null : asNonNegativeInteger(record.rowCount, `${name}.rowCount`);
  const columnCount = record.columnCount === undefined || record.columnCount === null ? null : asNonNegativeInteger(record.columnCount, `${name}.columnCount`);
  if (rowCount !== null && freeze.rows > rowCount || columnCount !== null && freeze.columns > columnCount) throw new Error(`${name}.freeze 超出 worksheet 边界`);
  const pivots = asArray(record.pivots === undefined ? [] : record.pivots, name + ".pivots").map((v, i) => parsePivot(v, name + ".pivots[" + i + "]"));
  const chartIds = new Set<string>();
  const charts = asArray(record.charts === undefined ? [] : record.charts, `${name}.charts`).map((item, index): SpreadsheetChart => {
    const path = `${name}.charts[${index}]`;
    const chart = asRecord(item, path);
    assertKnownKeys(chart, ["id", "title", "type", "range", "seriesInRows", "showLegend", "showDataLabels", "frame"], path);
    const id = asNonEmptyString(chart.id, `${path}.id`);
    if (chartIds.has(id)) throw new Error(`${path}.id 重复`);
    chartIds.add(id);
    const type = chart.type;
    if (type !== "column" && type !== "bar" && type !== "line" && type !== "area" && type !== "pie" && type !== "donut" && type !== "scatter") {
      throw new Error(`${path}.type 无效`);
    }
    const range = parseGridRange(chart.range, `${path}.range`);
    if (range.endRow >= 1_048_576 || range.endColumn >= 16_384) throw new Error(`${path}.range 超出工作表边界`);
    let frame: SpreadsheetChartFrame | undefined;
    if (chart.frame != null) {
      const box = asRecord(chart.frame, `${path}.frame`);
      assertKnownKeys(box, ["x", "y", "width", "height"], `${path}.frame`);
      const x = asNonNegativeInteger(box.x, `${path}.frame.x`);
      const y = asNonNegativeInteger(box.y, `${path}.frame.y`);
      const width = asNonNegativeInteger(box.width, `${path}.frame.width`);
      const height = asNonNegativeInteger(box.height, `${path}.frame.height`);
      if (x > 16_000_000 || y > 32_000_000 || width < 200 || width > 4096 || height < 128 || height > 4096) {
        throw new Error(`${path}.frame 图表位置或尺寸超出边界`);
      }
      frame = { x, y, width, height };
    }
    return {
      ...(frame && { frame }),
      id, type, range, title: asString(chart.title, `${path}.title`),
      seriesInRows: asBoolean(chart.seriesInRows, `${path}.seriesInRows`),
      showLegend: asBoolean(chart.showLegend, `${path}.showLegend`),
      showDataLabels: asBoolean(chart.showDataLabels, `${path}.showDataLabels`),
    };
  });
  const mergedRanges = parseRanges(record.mergedRanges, `${name}.mergedRanges`);
  const conditionalFormats = asArray(record.conditionalFormats ?? [], `${name}.conditionalFormats`).map((item, index) => parseConditionalFormat(item, `${name}.conditionalFormats[${index}]`));
  const dataValidations = asArray(record.dataValidations ?? [], `${name}.dataValidations`).map((item, index) => parseDataValidation(item, `${name}.dataValidations[${index}]`));
  const autoFilter = record.autoFilter === undefined || record.autoFilter === null ? null : parseFilter(record.autoFilter, `${name}.autoFilter`);
  const sort = record.sort === undefined || record.sort === null ? null : parseSort(record.sort, `${name}.sort`);
  const media = asArray(record.media ?? [], `${name}.media`).map((item, index) => parseMedia(item, `${name}.media[${index}]`));
  const mediaIds = new Set<string>(), anchors = new Set<string>();
  for (const item of media) {
    if (mediaIds.has(item.id)) throw new Error(`${name}.media 标识重复`);
    mediaIds.add(item.id);
    if (item.relationship === "floatingImage") continue;
    const { startRow: row, startColumn: column } = item.anchor;
    if (mergedRanges.some(r => row >= r.startRow && row <= r.endRow && column >= r.startColumn && column <= r.endColumn
      && (row !== r.startRow || column !== r.startColumn))) throw new Error(`${name}.media 位于合并区域内部`);
    const key = row + ":" + column;
    if (anchors.has(key)) throw new Error(`${name}.media 单元格重复`);
    anchors.add(key);
  }
  const seenRows = new Set<number>();
  const seenColumns = new Set<number>();
  const columnLayout = asArray(record.columnLayout ?? [], `${name}.columnLayout`).map((item,index): SheetColumnLayout => {
    const entry = asRecord(item, `${name}.columnLayout[${index}]`);
    const column = asNonNegativeInteger(entry.column, `${name}.columnLayout.column`);
    const width = entry.width == null ? null : asNonNegativeInteger(entry.width, `${name}.columnLayout.width`);
    if (column >= Math.min(16_384, columnCount ?? 16_384) || seenColumns.has(column) ||
        (width != null && (width < 1 || width > 1785)) ||
        (entry.hidden !== undefined && typeof entry.hidden !== "boolean") ||
        Object.keys(entry).some(k => !["column","width","hidden"].includes(k)))
      throw new Error(`${name}.columnLayout 无效`);
    seenColumns.add(column);
    return {column, width, hidden:entry.hidden === true};
  });
  const rowLayout = asArray(record.rowLayout ?? [], `${name}.rowLayout`).map((item, index): SheetRowLayout => {
    const entry = asRecord(item, `${name}.rowLayout[${index}]`);
    const row = asNonNegativeInteger(entry.row, `${name}.rowLayout.row`);
    const height = entry.height == null ? null : entry.height;
    if (row >= (rowCount ?? 1_048_576) || seenRows.has(row) || (height !== null && (typeof height !== "number" || !Number.isFinite(height) || height <= 0 || height > 409.5)) || (entry.hidden !== undefined && typeof entry.hidden !== "boolean")) throw new Error(`${name}.rowLayout 无效`);
    seenRows.add(row);
    return { row, height: height as number | null, hidden: entry.hidden === true };
  });
  const rowGroups = parseOutlineGroups(record.rowGroups ?? [], 1_048_576, `${name}.rowGroups`);
  const columnGroups = parseOutlineGroups(record.columnGroups ?? [], 16_384, `${name}.columnGroups`);
  return { ...(record.smartTable == null ? {} : {smartTable: parseSmartTable(record.smartTable)}), visibility, rowCount, columnCount, freeze, autoFilter, sort, conditionalFormats, dataValidations, mergedRanges, media, ...(pivots.length ? { pivots } : {}), ...(charts.length ? { charts } : {}), ...(columnLayout.length ? { columnLayout } : {}), ...(rowLayout.length ? { rowLayout } : {}), ...(rowGroups.length ? { rowGroups } : {}), ...(columnGroups.length ? { columnGroups } : {}) };
}

function parseOutlineGroups(value: unknown, limit: number, name: string): OutlineGroup[] {
  const groups = asArray(value, name).map((item, index): OutlineGroup => {
    const entry = asRecord(item, `${name}[${index}]`);
    const start = asNonNegativeInteger(entry.start, `${name}[${index}].start`);
    const end = asNonNegativeInteger(entry.end, `${name}[${index}].end`);
    if (start > end || end >= limit) throw new Error(`${name}[${index}] 分组范围无效`);
    const collapsed = entry.collapsed === undefined ? false : asBoolean(entry.collapsed, `${name}[${index}].collapsed`);
    return collapsed ? { start, end, collapsed } : { start, end };
  });
  for (let i = 0; i < groups.length; i++) {
    const a = groups[i]!;
    let depth = 1;
    for (let j = 0; j < groups.length; j++) {
      if (i === j) continue;
      const b = groups[j]!;
      if (a.start === b.start && a.end === b.end) throw new Error(`${name} 存在重复分组`);
      if (a.end < b.start || b.end < a.start) continue;
      const bContainsA = b.start <= a.start && a.end <= b.end;
      const aContainsB = a.start <= b.start && b.end <= a.end;
      if (!bContainsA && !aContainsB) throw new Error(`${name} 分组不能部分重叠`);
      if (bContainsA) depth += 1;
    }
    if (depth > 8) throw new Error(`${name} 分组嵌套层级不能超过 8 级`);
  }
  return groups;
}

function defaultSheetMetadata(): SheetMetadata {
  return { visibility: "visible", rowCount: null, columnCount: null, freeze: { rows: 0, columns: 0 }, autoFilter: null, sort: null, conditionalFormats: [], dataValidations: [], mergedRanges: [], media: [] };
}

function parseFreezePane(value: unknown, name: string): FreezePane {
  const record = asRecord(value, name);
  return { rows: asNonNegativeInteger(record.rows ?? 0, `${name}.rows`), columns: asNonNegativeInteger(record.columns ?? 0, `${name}.columns`) };
}

export function parseGridRange(value: unknown, name: string): GridRange {
  const record = asRecord(value, name);
  const range = {
    startRow: asNonNegativeInteger(record.startRow, `${name}.startRow`),
    startColumn: asNonNegativeInteger(record.startColumn, `${name}.startColumn`),
    endRow: asNonNegativeInteger(record.endRow, `${name}.endRow`),
    endColumn: asNonNegativeInteger(record.endColumn, `${name}.endColumn`),
  };
  if (range.startRow > range.endRow || range.startColumn > range.endColumn) throw new Error(`${name} 起点不得超过终点`);
  return range;
}

function parseRanges(value: unknown, name: string): GridRange[] {
  return asArray(value ?? [], name).map((item, index) => parseGridRange(item, `${name}[${index}]`));
}

export function parseFilter(value: unknown, name: string): FilterSpec {
  const record = asRecord(value, name);
  const range = parseGridRange(record.range, `${name}.range`);
  const columns = asArray(record.columns ?? [], `${name}.columns`).map((item, index) => {
    const column = asRecord(item, `${name}.columns[${index}]`);
    return { column: asNonNegativeInteger(column.column, `${name}.columns[${index}].column`), predicate: parseFilterPredicate(column.predicate, `${name}.columns[${index}].predicate`) };
  });
  if (columns.some((column) => column.column < range.startColumn || column.column > range.endColumn)) throw new Error(`${name}.columns 超出 range`);
  return { range, columns };
}

function parseFilterPredicate(value: unknown, name: string): FilterPredicate {
  const record = asRecord(value, name);
  if (record.type === "values") return { type: "values", value: asArray(record.value, `${name}.value`) };
  if (record.type === "contains" || record.type === "notContains" || record.type === "startsWith" || record.type === "endsWith") {
    return { type: record.type, value: asString(record.value, `${name}.value`) };
  }
  if (record.type === "equals" || record.type === "notEquals") return { type: record.type, value: record.value };
  if (record.type === "greaterThan" || record.type === "greaterThanOrEqual" || record.type === "lessThan" || record.type === "lessThanOrEqual") {
    return { type: record.type, value: asFiniteNumber(record.value, `${name}.value`) };
  }
  if (record.type === "between") {
    const data = asRecord(record.value, `${name}.value`);
    const min = asFiniteNumber(data.min, `${name}.value.min`);
    const max = asFiniteNumber(data.max, `${name}.value.max`);
    if (min > max) throw new Error(`${name}.value 范围无效`);
    return { type: "between", value: { min, max } };
  }
  if (record.type === "isBlank" || record.type === "isNotBlank") return { type: record.type };
  if (record.type === "icon") return {type:"icon",value:record.value===null?null:parseConditionalIcon(record.value)};
  if (record.type === "fillColor" || record.type === "fontColor") {
    const color = record.value === undefined || record.value === null ? null : asString(record.value, `${name}.value`);
    if (color !== null && (color.length > 96 || /[\x00-\x1f\x7f]/.test(color))) throw new Error(`${name}.value 颜色无效`);
    return { type: record.type, value: color };
  }
  throw new Error(`${name}.type 无效`);
}

function parseSort(value: unknown, name: string): SortSpec {
  const record = asRecord(value, name);
  const range = parseGridRange(record.range, `${name}.range`);
  const keys = asArray(record.keys ?? [], `${name}.keys`).map((item, index) => {
    const key = asRecord(item, `${name}.keys[${index}]`);
    const direction = key.direction === "descending" ? "descending" : key.direction === "ascending" ? "ascending" : (() => { throw new Error(`${name}.keys[${index}].direction 无效`); })();
    return { column: asNonNegativeInteger(key.column, `${name}.keys[${index}].column`), direction } satisfies SortKey;
  });
  if (keys.some((key) => key.column < range.startColumn || key.column > range.endColumn)) throw new Error(`${name}.keys 超出 range`);
  return { range, keys };
}

function parseConditionalFormat(value: unknown, name: string): ConditionalFormatRule {
  const record = asRecord(value, name);
  return { ...(record.stopIfTrue !== undefined && asBoolean(record.stopIfTrue, `${name}.stopIfTrue`) ? { stopIfTrue: true } : {}),
    id: asNonEmptyString(record.id, `${name}.id`), range: parseGridRange(record.range, `${name}.range`), predicate: parseConditionalPredicate(record.predicate, `${name}.predicate`), style: parseCellStyle(record.style, `${name}.style`) };
}

export function parseVisualPredicate(value: unknown, name = "条件格式"): VisualPredicate {
  const record = asRecord(value, name);
  const data = asRecord(record.value, name + ".value");
  const rgb = (input: unknown) => {
    const color = asString(input, name + ".color");
    if (!/^#[a-f0-9]{6}$/i.test(color)) throw new Error("请选择有效颜色");
    return color;
  };
  function point(input: unknown): ConditionalThreshold {
    const raw = asRecord(input, name + ".threshold");
    const type = raw.type;
    if (type === "min" || type === "max") return { type };
    if (type !== "percentile" && type !== "percent" && type !== "num") throw new Error("无效的阈值类型");
    const n = asFiniteNumber(raw.value, name + ".threshold.value");
    if (type !== "num" && (n < 0 || n > 100)) throw new Error("百分比和百分位数应在 0 至 100 之间");
    return { type, value: n };
  }
  const ordered = (points: ConditionalThreshold[]) => {
    for (let i=1; i<points.length; i++) {
      const a = points[i-1], b = points[i];
      if (a.type === "max" || b.type === "min" || (a.type === b.type && "value" in a && "value" in b && a.value > b.value))
        throw new Error("请按从小到大的顺序设置阈值");
    }
  };
  if (record.type === "iconSet") {
    const icons = asString(data.icons, name + ".icons") as ConditionalIcons;
    const thresholds = asArray(data.thresholds, name + ".thresholds").map(entry => {
      const t = asRecord(entry, name + ".thresholds[]");
      return { threshold: point(t.threshold), exclusive: asBoolean(t.exclusive, name + ".exclusive") };
    });
    if (!conditionalIcons.includes(icons) || thresholds.length !== Number(icons[0])) throw new Error("图标和阈值数量不符");
    ordered(thresholds.slice(1).map(t => t.threshold));
    return { type: "iconSet", value: { icons, thresholds, reverse: asBoolean(data.reverse, name + ".reverse"),
      showValue: asBoolean(data.showValue, name + ".showValue") } };
  }
  if (record.type === "dataBar") {
    const low = point(data.low), high = point(data.high);
    ordered([low, high]);
    const minLength = asNonNegativeInteger(data.minLength, name + ".minLength");
    const maxLength = asNonNegativeInteger(data.maxLength, name + ".maxLength");
    if (minLength > maxLength || maxLength > 100) throw new Error("数据条长度应在 0 至 100 之间，最短不超过最长");
    return { type: "dataBar", value: { low, high, minLength, maxLength, color: rgb(data.color),
      showValue: asBoolean(data.showValue, name + ".showValue") } };
  }
  if (record.type !== "colorScale") throw new Error("无效的条件格式");
  const mid = data.middle === undefined ? undefined : asRecord(data.middle, name + ".middle");
  const middle = mid && { color: rgb(mid.color), threshold: point(mid.threshold) };
  const low = data.low === undefined ? undefined : point(data.low);
  const high = data.high === undefined ? undefined : point(data.high);
  ordered([low ?? {type:"min"}, ...(middle ? [middle.threshold] : []), high ?? {type:"max"}]);
  const endpoint = (raw:unknown) => {
    const s = asString(raw, name + ".color");
    if (!/^#?(?:[a-f0-9]{3}|[a-f0-9]{6})$/i.test(s)) throw new Error("请选择有效颜色");
    return s;
  };
  return { type: "colorScale", value: { min: endpoint(data.min), max: endpoint(data.max),
    ...(middle && {middle}), ...(low && {low}), ...(high && {high}) } };
}

function parseConditionalPredicate(value: unknown, name: string): ConditionalPredicate {
  const record = asRecord(value, name);
  if (record.type === "formula") return { type: "formula", value: asString(record.value, `${name}.value`) };
  if (record.type === "top10") {
    const data = asRecord(record.value, name + ".value");
    const percent = asBoolean(data.percent, name + ".percent");
    const rank = asFiniteNumber(data.rank, name + ".rank");
    if (!Number.isInteger(rank) || rank < 0 || rank > (percent ? 100 : 1000)) throw new Error("条件格式排名超出范围");
    return { type: "top10", value: { rank, percent, bottom: asBoolean(data.bottom, name + ".bottom") } };
  }
  if (record.type === "aboveAverage") {
    const data = asRecord(record.value, name + ".value");
    const deviations = asFiniteNumber(data.deviations, name + ".deviations");
    if (!Number.isInteger(deviations) || deviations < 0 || deviations > 3) throw new Error("条件格式标准差倍数超出范围");
    return { type: "aboveAverage", value: { deviations, above: asBoolean(data.above, name + ".above"), equal: asBoolean(data.equal, name + ".equal") } };
  }
  if (record.type === "colorScale" || record.type === "iconSet" || record.type === "dataBar") return parseVisualPredicate(record, name);
  if (record.type === "cellIs") { const data = asRecord(record.value, `${name}.value`); const operators = ["equal", "notEqual", "greaterThan", "greaterThanOrEqual", "lessThan", "lessThanOrEqual"] as const; if (!operators.includes(data.operator as typeof operators[number])) throw new Error(`${name}.value.operator 无效`); return { type: "cellIs", value: { operator: data.operator as ComparisonOperator, value: data.value } }; }
  throw new Error(`${name}.type 无效`);
}

const VALIDATION_OPERATORS: readonly ValidationOperator[] = [
  "between", "notBetween", "equal", "notEqual",
  "greaterThan", "greaterThanOrEqual", "lessThan", "lessThanOrEqual",
];

function parseValidationOperator(value: unknown, name: string): ValidationOperator | undefined {
  if (value === undefined) return undefined;
  if (typeof value !== "string" || !VALIDATION_OPERATORS.includes(value as ValidationOperator)) {
    throw new Error(`${name}.operator 无效`);
  }
  return value === "between" ? undefined : (value as ValidationOperator);
}

function parseDataValidation(value: unknown, name: string): DataValidationRule {
  const record = asRecord(value, name);
  const kind = asRecord(record.kind, `${name}.kind`);
  const type = kind.type;
  let parsed: DataValidationKind;
  if (type === "list") {
    parsed = { type: "list", value: asArray(kind.value, `${name}.kind.value`).map((item, index) => asString(item, `${name}.kind.value[${index}]`)) };
  } else if (type === "listRange") {
    parsed = { type: "listRange", value: asNonEmptyString(kind.value, `${name}.kind.value`) };
  } else if (type === "wholeNumber" || type === "decimal") {
    const data = asRecord(kind.value, `${name}.kind.value`);
    const operator = parseValidationOperator(data.operator, `${name}.kind.value`);
    const min = asFiniteNumber(data.min, `${name}.kind.value.min`);
    const singleBound = operator !== undefined && operator !== "notBetween";
    const max = singleBound && (data.max === undefined || data.max === null) ? min : asFiniteNumber(data.max, `${name}.kind.value.max`);
    if (!singleBound && min > max) throw new Error(`${name}.kind.value 范围无效`);
    parsed = { type, value: { min, max, ...(operator ? { operator } : {}) } } as DataValidationKind;
  } else if (type === "date") {
    const data = asRecord(kind.value, `${name}.kind.value`);
    const operator = parseValidationOperator(data.operator, `${name}.kind.value`);
    const min_serial = asFiniteNumber(data.min_serial, `${name}.kind.value.min_serial`);
    const singleBound = operator !== undefined && operator !== "notBetween";
    const max_serial = singleBound && (data.max_serial === undefined || data.max_serial === null) ? min_serial : asFiniteNumber(data.max_serial, `${name}.kind.value.max_serial`);
    if (!singleBound && min_serial > max_serial) throw new Error(`${name}.kind.value 范围无效`);
    parsed = { type: "date", value: { min_serial, max_serial, ...(operator ? { operator } : {}) } };
  } else if (type === "textLength") {
    const data = asRecord(kind.value, `${name}.kind.value`);
    const operator = parseValidationOperator(data.operator, `${name}.kind.value`);
    const min = data.min === undefined || data.min === null ? null : asNonNegativeInteger(data.min, `${name}.kind.value.min`);
    const max = data.max === undefined || data.max === null ? null : asNonNegativeInteger(data.max, `${name}.kind.value.max`);
    const twoBound = operator === undefined || operator === "notBetween";
    if (twoBound) {
      if (min === null && max === null) throw new Error(`${name}.kind.value 缺少边界`);
      if (min !== null && max !== null && min > max) throw new Error(`${name}.kind.value 范围无效`);
    } else if (min === null && max === null) {
      throw new Error(`${name}.kind.value 缺少目标长度`);
    }
    parsed = {
      type: "textLength",
      value: {
        ...(min !== null ? { min } : {}),
        ...(max !== null ? { max } : {}),
        ...(operator ? { operator } : {}),
      },
    };
  } else if (type === "unique") {
    parsed = { type: "unique" };
  } else if (type === "customFormula") {
    parsed = { type: "customFormula", value: asString(kind.value, `${name}.kind.value`) };
  } else {
    throw new Error(`${name}.kind.type 无效`);
  }
  const multiple = record.multiple === undefined ? false : asBoolean(record.multiple, name + ".multiple");
  const warningOnly = record.warningOnly === undefined ? false : asBoolean(record.warningOnly, name + ".warningOnly");
  if (multiple) {
    if (parsed.type === "list") {
      if (!parsed.value.length || new Set(parsed.value).size !== parsed.value.length
          || parsed.value.some(item => !item || item.trim() !== item || /[,，;；、\r\n]/.test(item))) {
        throw new Error(name + ".multiple 多选列表无效");
      }
    } else if (parsed.type !== "listRange") {
      throw new Error(name + ".multiple 多选列表无效");
    }
  }
  let optionColors: Record<string, string> | undefined;
  if (record.optionColors !== undefined && record.optionColors !== null) {
    const rawColors = asRecord(record.optionColors, `${name}.optionColors`);
    const entries = Object.entries(rawColors);
    if (entries.length > 512) throw new Error(`${name}.optionColors 超出上限`);
    if (entries.length > 0) {
      optionColors = {};
      for (const [k, v] of entries) {
        const color = asNonEmptyString(v, `${name}.optionColors.${k}`);
        if (color.length > 64 || /[\x00-\x1f\x7f]/.test(color)) throw new Error(`${name}.optionColors.${k} 颜色无效`);
        optionColors[k] = color;
      }
    }
  }
  return { id: asNonEmptyString(record.id, name + ".id"), range: parseGridRange(record.range, name + ".range"), kind: parsed, ...(multiple && { multiple }), ...(warningOnly && { warningOnly }), ...(optionColors ? { optionColors } : {}), allowBlank: record.allowBlank === undefined ? false : asBoolean(record.allowBlank, `${name}.allowBlank`), errorMessage: record.errorMessage === undefined || record.errorMessage === null ? null : asString(record.errorMessage, `${name}.errorMessage`) };
}

function parseCellBorderEdge(value: unknown, name: string): CellBorderEdge {
  const record = asRecord(value, name);
  const style = record.style === undefined || record.style === null ? null : asString(record.style, `${name}.style`);
  const color = record.color === undefined || record.color === null ? null : asString(record.color, `${name}.color`);
  if (style !== null && !CELL_BORDER_STYLES.has(style)) {
    throw new Error(`${name}.style 无效：${style}`);
  }
  if (style === null && color === null) {
    throw new Error(`${name} 的样式与颜色不能同时为空`);
  }
  return { style, color };
}

function parseCellBorders(value: unknown, name: string): CellBorders {
  const record = asRecord(value, name);
  const side = (key: string): CellBorderEdge | null => {
    const raw = record[key];
    return raw === undefined || raw === null ? null : parseCellBorderEdge(raw, `${name}.${key}`);
  };
  return { top: side("top"), bottom: side("bottom"), left: side("left"), right: side("right") };
}

export function parseCellStyle(value: unknown, name: string): CellStyle {
  if (value === undefined || value === null) return { numberFormat: null, font: null, fill: null, alignment: null, borders: null };
  const record = asRecord(value, name);
  const font = record.font === undefined || record.font === null ? null : asRecord(record.font, `${name}.font`);
  const fill = record.fill === undefined || record.fill === null ? null : asRecord(record.fill, `${name}.fill`);
  const alignment = record.alignment === undefined || record.alignment === null ? null : asRecord(record.alignment, `${name}.alignment`);
  const borders = record.borders === undefined || record.borders === null ? null : parseCellBorders(record.borders, `${name}.borders`);
  return {
    numberFormat: record.numberFormat === undefined || record.numberFormat === null ? null : asString(record.numberFormat, `${name}.numberFormat`),
    font: font === null ? null : { family: font.family === undefined || font.family === null ? null : asString(font.family, `${name}.font.family`), size: font.size === undefined || font.size === null ? null : asFiniteNumber(font.size, `${name}.font.size`), bold: font.bold === undefined ? false : asBoolean(font.bold, `${name}.font.bold`), italic: font.italic === undefined ? false : asBoolean(font.italic, `${name}.font.italic`), strikethrough: font.strikethrough === undefined ? false : asBoolean(font.strikethrough, `${name}.font.strikethrough`), underline: font.underline === undefined ? false : asBoolean(font.underline, `${name}.font.underline`), color: font.color === undefined || font.color === null ? null : asString(font.color, `${name}.font.color`) },
    fill: fill === null ? null : { foreground: fill.foreground === undefined || fill.foreground === null ? null : asString(fill.foreground, `${name}.fill.foreground`), background: fill.background === undefined || fill.background === null ? null : asString(fill.background, `${name}.fill.background`) },
    alignment: alignment === null ? null : { horizontal: alignment.horizontal === undefined || alignment.horizontal === null ? null : asString(alignment.horizontal, `${name}.alignment.horizontal`), vertical: alignment.vertical === undefined || alignment.vertical === null ? null : asString(alignment.vertical, `${name}.alignment.vertical`), wrap: alignment.wrap === undefined ? false : asBoolean(alignment.wrap, `${name}.alignment.wrap`) },
    borders,
  };
}

function parseMedia(value: unknown, name: string): SheetMedia {
  const record = asRecord(value, name);
  const { relationship } = record;
  const target = asNonEmptyString(record.target, `${name}.target`);
  const contentType = asNonEmptyString(record.contentType, `${name}.contentType`);
  const anchor = parseGridRange(record.anchor, `${name}.anchor`);
  if (relationship !== "cellImage" && relationship !== "floatingImage" && relationship !== "attachment")
    throw new Error(`${name}.relationship 不支持`);
  if (!/^[A-Za-z0-9_-]{1,128}$/.test(target) || new TextEncoder().encode(contentType).length > 255 ||
      /[\p{Cc}]/u.test(contentType) || !contentType.trim() ||
      (relationship !== "attachment" && !/^image\/(png|jpeg|gif|webp)$/.test(contentType)))
    throw new Error(`${name} 资源标识或类型无效`);
  if (anchor.endRow >= 1_048_576 || anchor.endColumn >= 16_384 ||
      (relationship !== "floatingImage" && (anchor.startRow !== anchor.endRow || anchor.startColumn !== anchor.endColumn)))
    throw new Error(`${name}.anchor 无效`);
  return { id: asNonEmptyString(record.id, `${name}.id`), relationship, target, contentType, anchor };
}

function parseMindmapModel(value: unknown): MindmapModel {
  const record = asRecord(value, "mindmap data");
  const settings = parseMindmapSettings(record.settings);
  const root = record.root === null ? null : asNonEmptyString(record.root, "mindmap root");
  const rawNodes = asArray(record.nodes, "mindmap nodes");
  const ids = new Set<string>();
  const nodes = rawNodes.map((rawNode, index) => {
    const node = asRecord(rawNode, `mindmap node[${index}]`);
    const id = asNonEmptyString(node.id, `mindmap node[${index}].id`);
    if (ids.has(id)) throw new Error(`mindmap node id 重复：${id}`);
    ids.add(id);
    return {
      id,
      parentId: node.parentId === null
        ? null
        : asNonEmptyString(node.parentId, `mindmap node[${index}].parentId`),
      content: node.content === null ? null : parseRichText(node.content),
      style: parseMindmapNodeStyle(node.style, `mindmap node[${index}].style`),
      supplement: parseMindmapNodeSupplement(node.supplement, `mindmap node[${index}].supplement`),
      attrs: asRecord(node.attrs, `mindmap node[${index}].attrs`),
      collapsed: node.collapsed === true,
    } satisfies MindmapNode;
  });
  const rawEdges = record.edges === undefined ? [] : asArray(record.edges, "mindmap edges");
  const rawSummaries = record.summaries === undefined ? [] : asArray(record.summaries, "mindmap summaries");
  const rawBoundaries = record.boundaries === undefined ? [] : asArray(record.boundaries, "mindmap boundaries");
  const rawFormulas = record.formulas === undefined ? [] : asArray(record.formulas, "mindmap formulas");
  if (nodes.length === 0) {
    if (root !== null) throw new Error("空 mindmap 不能设置 root");
    if (rawEdges.length > 0) throw new Error("空 mindmap 不能设置 edge");
    if (rawSummaries.length || rawBoundaries.length || rawFormulas.length) throw new Error("空 mindmap 不能设置高级结构");
    return { settings, root, nodes, edges: [], summaries: [], boundaries: [], formulas: [] };
  }
  if (root === null || !ids.has(root)) throw new Error("非空 mindmap 必须引用存在的 root");
  const byId = new Map(nodes.map((node) => [node.id, node]));
  const rootNode = byId.get(root);
  if (rootNode?.parentId !== null) throw new Error("mindmap root 不能有 parentId");
  for (const node of nodes) {
    if (node.parentId === node.id) throw new Error(`mindmap 存在自环：${node.id}`);
    if (node.parentId !== null && !byId.has(node.parentId)) {
      throw new Error(`mindmap node ${node.id} 引用了不存在的 parent：${node.parentId}`);
    }
    if (node.parentId === null && node.id !== root) {
      throw new Error(`mindmap node ${node.id} 缺少 parentId`);
    }
  }
  validateMindmapParents(nodes);
  const edgeIds = new Set<string>();
  const edges = rawEdges.map((rawEdge, index) => {
    const edge = asRecord(rawEdge, `mindmap edge[${index}]`);
    const id = asNonEmptyString(edge.id, `mindmap edge[${index}].id`);
    if (edgeIds.has(id)) throw new Error(`mindmap edge id 重复：${id}`);
    edgeIds.add(id);
    const sourceId = asNonEmptyString(edge.sourceId, `mindmap edge[${index}].sourceId`);
    const targetId = asNonEmptyString(edge.targetId, `mindmap edge[${index}].targetId`);
    if (sourceId === targetId) throw new Error(`mindmap edge ${id} 不能连接自身`);
    if (!ids.has(sourceId) || !ids.has(targetId)) {
      throw new Error(`mindmap edge ${id} 引用了不存在的节点`);
    }
    return {
      id,
      sourceId,
      targetId,
      label: edge.label === undefined || edge.label === null ? null : parseRichText(edge.label),
      style: parseMindmapConnectorStyle(edge.style, `mindmap edge[${index}].style`),
      attrs: asRecord(edge.attrs, `mindmap edge[${index}].attrs`),
    } satisfies MindmapEdge;
  });
  const summaries = rawSummaries.map((rawSummary, index) => {
    const summary = asRecord(rawSummary, `mindmap summary[${index}]`);
    assertKnownKeys(summary, ["id", "startNodeId", "endNodeId", "content"], `mindmap summary[${index}]`);
    const id = asNonEmptyString(summary.id, `mindmap summary[${index}].id`);
    const startNodeId = asNonEmptyString(summary.startNodeId, `mindmap summary[${index}].startNodeId`);
    const endNodeId = asNonEmptyString(summary.endNodeId, `mindmap summary[${index}].endNodeId`);
    const start = byId.get(startNodeId);
    const end = byId.get(endNodeId);
    if (!start || !end) throw new Error(`mindmap summary ${id} 引用了不存在的节点`);
    if (start.id === end.id || start.parentId === null || start.parentId !== end.parentId) throw new Error(`mindmap summary ${id} 必须引用同一非空 parent 下的不同兄弟节点`);
    const siblings = nodes.filter((node) => node.parentId === start.parentId);
    if (siblings.findIndex((node) => node.id === start.id) >= siblings.findIndex((node) => node.id === end.id)) throw new Error(`mindmap summary ${id} 的兄弟区间必须为正向非空区间`);
    return { id, startNodeId, endNodeId, content: parseRichText(summary.content) } satisfies MindmapSummary;
  });
  const boundaries = rawBoundaries.map((rawBoundary, index) => {
    const boundary = asRecord(rawBoundary, `mindmap boundary[${index}]`);
    assertKnownKeys(boundary, ["id", "rootNodeId", "label"], `mindmap boundary[${index}]`);
    const id = asNonEmptyString(boundary.id, `mindmap boundary[${index}].id`);
    const rootNodeId = asNonEmptyString(boundary.rootNodeId, `mindmap boundary[${index}].rootNodeId`);
    if (!ids.has(rootNodeId)) throw new Error(`mindmap boundary ${id} 引用了不存在的节点`);
    return { id, rootNodeId, label: boundary.label === undefined || boundary.label === null ? null : parseRichText(boundary.label) } satisfies MindmapBoundary;
  });
  const formulas = rawFormulas.map((rawFormula, index) => {
    const formula = asRecord(rawFormula, `mindmap formula[${index}]`);
    assertKnownKeys(formula, ["id", "nodeId", "source", "display"], `mindmap formula[${index}]`);
    const id = asNonEmptyString(formula.id, `mindmap formula[${index}].id`);
    const nodeId = asNonEmptyString(formula.nodeId, `mindmap formula[${index}].nodeId`);
    if (!ids.has(nodeId)) throw new Error(`mindmap formula ${id} 引用了不存在的节点`);
    const source = asString(formula.source, `mindmap formula[${index}].source`);
    if (!source.trim() || [...source].length > 4096) throw new Error(`mindmap formula ${id} source 必须为 1 到 4096 个字符`);
    const display = formula.display === undefined ? "inline" : asMindmapFormulaDisplay(formula.display, `mindmap formula[${index}].display`);
    return { id, nodeId, source, display } satisfies MindmapFormula;
  });
  const graphIds = [...nodes.map((item) => item.id), ...edges.map((item) => item.id), ...summaries.map((item) => item.id), ...boundaries.map((item) => item.id), ...formulas.map((item) => item.id)];
  if (new Set(graphIds).size !== graphIds.length) throw new Error("mindmap graph entity id 必须全局唯一");
  return { settings, root, nodes, edges, summaries, boundaries, formulas };
}

function asMindmapFormulaDisplay(value: unknown, name: string): MindmapFormulaDisplay {
  if (value === "inline" || value === "block") return value;
  throw new Error(`${name} 无效`);
}

function parseMindmapSettings(value: unknown): MindmapSettings {
  const record = asRecord(value, "mindmap settings");
  const layout = record.layout === undefined ? "logicalRight" : asMindmapLayoutKind(record.layout);
  const themeId = record.themeId === undefined || record.themeId === null
    ? null
    : asNonEmptyString(record.themeId, "mindmap settings.themeId");
  return {
    layout,
    themeId,
    connector: parseMindmapConnectorStyle(record.connector, "mindmap settings.connector"),
  };
}

function parseMindmapConnectorStyle(value: unknown, name: string): MindmapConnectorStyle {
  const record = asRecord(value, name);
  const shape = record.shape === undefined ? "orthogonal" : asMindmapConnectorShape(record.shape, `${name}.shape`);
  const color = parseMindmapStyleToken(record.color, `${name}.color`);
  const width = record.width === undefined ? 2 : asFiniteNumber(record.width, `${name}.width`);
  if (width < 0.5 || width > 16) throw new Error(`${name}.width 必须在 0.5 到 16 之间`);
  return {
    shape,
    color,
    width,
    dashed: record.dashed === undefined ? false : asBoolean(record.dashed, `${name}.dashed`),
  };
}

function parseMindmapNodeStyle(value: unknown, name: string): MindmapNodeStyle {
  const record = asRecord(value, name);
  const borderWidth = record.borderWidth === undefined ? 1 : asFiniteNumber(record.borderWidth, `${name}.borderWidth`);
  const minWidth = record.minWidth === undefined ? 96 : asFiniteNumber(record.minWidth, `${name}.minWidth`);
  const maxWidth = record.maxWidth === undefined ? 320 : asFiniteNumber(record.maxWidth, `${name}.maxWidth`);
  if (borderWidth < 0 || borderWidth > 16) throw new Error(`${name}.borderWidth 必须在 0 到 16 之间`);
  if (minWidth < 24 || maxWidth > 2048 || minWidth > maxWidth) throw new Error(`${name} 宽度约束无效`);
  return {
    shape: record.shape === undefined ? "roundedRectangle" : asMindmapNodeShape(record.shape, `${name}.shape`),
    fillColor: parseMindmapStyleToken(record.fillColor, `${name}.fillColor`),
    borderColor: parseMindmapStyleToken(record.borderColor, `${name}.borderColor`),
    textColor: parseMindmapStyleToken(record.textColor, `${name}.textColor`),
    borderWidth,
    textAlign: record.textAlign === undefined ? "start" : asMindmapTextAlign(record.textAlign, `${name}.textAlign`),
    minWidth,
    maxWidth,
  };
}

function parseMindmapNodeSupplement(value: unknown, name: string): MindmapNodeSupplement {
  const record = asRecord(value, name);
  const hyperlink = record.hyperlink === undefined || record.hyperlink === null
    ? null
    : asNonEmptyString(record.hyperlink, `${name}.hyperlink`);
  if (hyperlink && hyperlink.length > 2048) throw new Error(`${name}.hyperlink 过长`);
  const image = record.image === undefined || record.image === null
    ? null
    : parseMindmapImage(record.image, `${name}.image`);
  const markers = record.markers === undefined ? [] : asArray(record.markers, `${name}.markers`).map((marker, index) => {
    const parsed = asNonEmptyString(marker, `${name}.markers[${index}]`);
    if (parsed.length > 64) throw new Error(`${name}.markers[${index}] 过长`);
    return parsed;
  });
  if (new Set(markers).size !== markers.length) throw new Error(`${name}.markers 不能重复`);
  return {
    note: record.note === undefined || record.note === null ? null : parseRichText(record.note),
    hyperlink,
    image,
    markers,
  };
}

function parseMindmapImage(value: unknown, name: string): MindmapImage {
  const record = asRecord(value, name);
  const width = record.width === undefined || record.width === null ? null : asFiniteNumber(record.width, `${name}.width`);
  const height = record.height === undefined || record.height === null ? null : asFiniteNumber(record.height, `${name}.height`);
  if (width !== null && (width < 8 || width > 4096)) throw new Error(`${name}.width 无效`);
  if (height !== null && (height < 8 || height > 4096)) throw new Error(`${name}.height 无效`);
  return {
    assetId: asNonEmptyString(record.assetId, `${name}.assetId`),
    alt: record.alt === undefined ? "" : asString(record.alt, `${name}.alt`),
    width,
    height,
  };
}

function parseMindmapStyleToken(value: unknown, name: string): string | null {
  if (value === undefined || value === null) return null;
  const token = asNonEmptyString(value, name);
  if (token.length > 128) throw new Error(`${name} 不能超过 128 个字符`);
  return token;
}

function asMindmapLayoutKind(value: unknown): MindmapLayoutKind {
  if (value === "logicalRight" || value === "logicalLeft" || value === "mindMap" || value === "organization" || value === "catalog" || value === "timelineHorizontal" || value === "timelineVertical" || value === "fishbone") return value;
  throw new Error("mindmap settings.layout 无效");
}

function asMindmapConnectorShape(value: unknown, name: string): MindmapConnectorShape {
  if (value === "orthogonal" || value === "curve" || value === "straight") return value;
  throw new Error(`${name} 无效`);
}

function asMindmapNodeShape(value: unknown, name: string): MindmapNodeShape {
  if (value === "roundedRectangle" || value === "rectangle" || value === "ellipse" || value === "diamond" || value === "pill" || value === "underline") return value;
  throw new Error(`${name} 无效`);
}

function asMindmapTextAlign(value: unknown, name: string): MindmapTextAlign {
  if (value === "start" || value === "center" || value === "end") return value;
  throw new Error(`${name} 无效`);
}

function validateMindmapParents(nodes: MindmapNode[]): void {
  const byId = new Map(nodes.map((node) => [node.id, node]));
  const visiting = new Set<string>();
  const visited = new Set<string>();
  const visit = (id: string): void => {
    if (visiting.has(id)) throw new Error(`mindmap 存在环：${id}`);
    if (visited.has(id)) return;
    visiting.add(id);
    const parentId = byId.get(id)?.parentId;
    if (parentId !== null && parentId !== undefined) visit(parentId);
    visiting.delete(id);
    visited.add(id);
  };
  for (const node of nodes) visit(node.id);
}

export type WhiteboardTopic = SceneElement & { typeId: "whiteboard.topic"; attrs: { text: string; locked?: boolean } };
export type TopicPlacement = { type: "root"; x: number; y: number } | { type: "child" | "sibling"; anchor: string };

export function isWhiteboardTopic(el: SceneElement): el is WhiteboardTopic {
  return el.typeId === "whiteboard.topic";
}

export type WhiteboardCard =
  | { typeId: "whiteboard.link"; attrs: { href: string; title: string; locked?: boolean } }
  | { typeId: "whiteboard.artifact"; attrs: { targetId: string; locked?: boolean } }
  | { typeId: "whiteboard.attachment"; attrs: { assetId: string; fileName: string; size: number; locked?: boolean } };

export const whiteboardWebLink = webLink;

export function isWhiteboardCard(el: SceneElement): el is SceneElement & WhiteboardCard {
  return el.typeId === "whiteboard.link" || el.typeId === "whiteboard.artifact" || el.typeId === "whiteboard.attachment";
}

function validateWhiteboardCard(el: SceneElement) {
  if (!isWhiteboardCard(el)) return;
  const id = (s: unknown) => typeof s === "string" && /^[a-zA-Z0-9_-]{1,128}$/.test(s);
  const label = (s: unknown) => typeof s === "string" && s.trim() && Array.from(s).length <= 255 && !/\p{Cc}/u.test(s);
  const only = (...keys: string[]) => Object.keys(el.attrs).every(key => key === "locked" || keys.includes(key));
  const valid = el.typeId === "whiteboard.link"
    ? only("href", "title") && label(el.attrs.title) && typeof el.attrs.href === "string" && whiteboardWebLink(el.attrs.href)
    : el.typeId === "whiteboard.artifact"
      ? only("targetId") && id(el.attrs.targetId)
      : only("assetId", "size", "fileName") && id(el.attrs.assetId) && label(el.attrs.fileName)
        && ![".", ".."].includes(el.attrs.fileName) && !/[/\\]/.test(el.attrs.fileName)
        && Number.isSafeInteger(el.attrs.size) && el.attrs.size > 0;
  if (!valid || el.children.length || (el.attrs.locked !== undefined && typeof el.attrs.locked !== "boolean")) {
    throw new Error("白板卡片的内容或引用无效");
  }
}

export type DiagramFrame =
  | {kind:"page"; grid:"none"|"dots"|"squares"}
  | {kind:"pool"; vertical:boolean; lanes:string[]};

export function diagramFrame(el: SceneElement): DiagramFrame | undefined {
  if(el.typeId !== "whiteboard.frame" || el.attrs.diagram === undefined) return undefined;
  const d = asRecord(el.attrs.diagram, "diagram"), t = el.transform;
  if(t.width < 180 || t.width > 8192 || t.height < 128 || t.height > 8192 || t.rotation !== 0)
    throw new Error("流程图尺寸或旋转角度无效");
  if(d.kind === "page"){
    assertKnownKeys(d,["kind","grid"],"diagram");
    if(d.grid !== "none" && d.grid !== "dots" && d.grid !== "squares") throw new Error("页面网格无效");
    return {kind:d.kind,grid:d.grid};
  }
  if(d.kind !== "pool") throw new Error("流程图分区类型无效");
  assertKnownKeys(d,["kind","vertical","lanes"],"diagram");
  const lanes = asStringArray(d.lanes,"lanes"), vertical = asBoolean(d.vertical,"vertical");
  if(!lanes.length || lanes.length>32 || lanes.some(s=>!s.trim() || [...s].length>48) ||
      (vertical?t.width:t.height)<48*lanes.length) throw new Error("泳道设置无效");
  return {kind:d.kind,vertical,lanes};
}

function parseWhiteboardModel(value: unknown): WhiteboardModel {
  const record = asRecord(value, "whiteboard data");
  const cameraRecord = asRecord(record.camera, "whiteboard camera");
  const camera = {
    x: asFiniteNumber(cameraRecord.x, "whiteboard camera.x"),
    y: asFiniteNumber(cameraRecord.y, "whiteboard camera.y"),
    scale: asFiniteNumber(cameraRecord.scale, "whiteboard camera.scale"),
  };
  if (camera.scale <= 0) throw new Error("whiteboard camera.scale 必须大于 0");
  const elements = parseSceneElements(record.elements, "whiteboard elements");
  elements.forEach(validateWhiteboardCard);
  if (elements.some(el=>el.typeId==="whiteboard.pdf")) {
    const pages=elements[0]?.attrs.pages;
    if(elements.length!==1 || elements[0]!.children.length || typeof pages!=="number" || !Number.isSafeInteger(pages) || pages<1 || pages>2000)
      throw new Error("PDF 页面信息无效");
  }
  for (const el of elements) {
    diagramFrame(el);
    if (el.typeId === "whiteboard.shape" && el.attrs.textInset !== undefined) {
      const n = asFiniteNumber(el.attrs.textInset, "图形文字边距");
      if(n < 0 || n > 64) throw new Error("图形文字边距无效");
    }
  }
  const topics = new Set(elements.filter(isWhiteboardTopic).map(el => el.id));
  for (const el of elements) {
    if (el.children.some(id => topics.has(id) !== isWhiteboardTopic(el))) throw new Error("白板脑图分支只能连接脑图节点");
    if (isWhiteboardTopic(el) && (typeof el.attrs.text !== "string" ||
      (el.attrs.locked !== undefined && typeof el.attrs.locked !== "boolean") ||
      Object.keys(el.attrs).some(key => key !== "text" && key !== "locked"))) throw new Error("白板脑图节点属性无效");
  }
  return { elements, camera };
}

function parseSceneElements(value: unknown, name: string): SceneElement[] {
  const rawElements = asArray(value, name);
  const ids = new Set<string>();
  const elements = rawElements.map((rawElement, index) => {
    const element = asRecord(rawElement, `${name}[${index}]`);
    const id = asNonEmptyString(element.id, `${name}[${index}].id`);
    if (ids.has(id)) throw new Error(`scene element id 重复：${id}`);
    ids.add(id);
    const typeId = asNonEmptyString(element.typeId, `${name}[${index}].typeId`);
    const transformRecord = asRecord(element.transform, `${name}[${index}].transform`);
    const transform = {
      x: asFiniteNumber(transformRecord.x, `${name}[${index}].transform.x`),
      y: asFiniteNumber(transformRecord.y, `${name}[${index}].transform.y`),
      width: asFiniteNumber(transformRecord.width, `${name}[${index}].transform.width`),
      height: asFiniteNumber(transformRecord.height, `${name}[${index}].transform.height`),
      rotation: asFiniteNumber(transformRecord.rotation, `${name}[${index}].transform.rotation`),
    };
    if (transform.width < 0 || transform.height < 0) {
      throw new Error(`${name}[${index}].transform 宽高不能为负数`);
    }
    return {
      id,
      typeId,
      transform,
      attrs: asRecord(element.attrs, `${name}[${index}].attrs`),
      children: asStringArray(element.children, `${name}[${index}].children`),
    } satisfies SceneElement;
  });
  const byId = new Map(elements.map((element) => [element.id, element]));
  const owners = new Set<string>();
  for (const element of elements) {
    const children = new Set<string>();
    for (const child of element.children) {
      if (children.has(child)) throw new Error(`scene element 子节点重复：${child}`);
      children.add(child);
      if (owners.has(child)) throw new Error(`scene element 有多个父节点：${child}`);
      owners.add(child);
      if (!byId.has(child)) throw new Error(`scene element 引用了不存在的子节点：${child}`);
    }
  }
  const visiting = new Set<string>();
  const visited = new Set<string>();
  const visit = (id: string): void => {
    if (visiting.has(id)) throw new Error(`scene graph 存在环：${id}`);
    if (visited.has(id)) return;
    visiting.add(id);
    for (const child of byId.get(id)?.children ?? []) visit(child);
    visiting.delete(id);
    visited.add(id);
  };
  for (const element of elements) visit(element.id);
  return elements;
}

function asKind(value: unknown): ArtifactKind {
  if (
    value === "document" ||
    value === "spreadsheet" ||
    value === "presentation" ||
    value === "mindmap" ||
    value === "whiteboard"
  ) {
    return value;
  }
  throw new Error("Artifact kind 无效");
}

function asRecord(value: unknown, name: string): Record<string, unknown> {
  if (typeof value !== "object" || value === null || Array.isArray(value)) {
    throw new Error(`${name} 必须是对象`);
  }
  return value as Record<string, unknown>;
}

function assertKnownKeys(record: Record<string, unknown>, allowed: readonly string[], name: string): void {
  const known = new Set(allowed);
  for (const key of Object.keys(record)) {
    if (!known.has(key)) throw new Error(`${name}.${key} 不是受支持的字段`);
  }
}

function asArray(value: unknown, name: string): unknown[] {
  if (!Array.isArray(value)) throw new Error(`${name} 必须是数组`);
  return value;
}

function asString(value: unknown, name: string): string {
  if (typeof value !== "string") throw new Error(`${name} 必须是字符串`);
  return value;
}

function asBoolean(value: unknown, name: string): boolean {
  if (typeof value !== "boolean") throw new Error(`${name} 必须是布尔值`);
  return value;
}

function asCodeIdentifier(value: unknown, name: string): string {
  const identifier = asNonEmptyString(value, name);
  if (Array.from(identifier).length > 64 || /\s/u.test(identifier)) {
    throw new Error(`${name} 必须是 1 到 64 个不含空白的字符`);
  }
  return identifier;
}

function asCodeIndentMode(value: unknown, name: string): CodeIndentMode {
  if (value !== "spaces" && value !== "tabs") throw new Error(`${name} 必须是 spaces 或 tabs`);
  return value;
}

function asCodeIndentWidth(value: unknown, name: string): 2 | 4 | 8 {
  if (value !== 2 && value !== 4 && value !== 8) throw new Error(`${name} 必须是 2、4 或 8`);
  return value;
}

function asCodeFontSize(value: unknown, name: string): number {
  if (typeof value !== "number" || !Number.isInteger(value) || value < 8 || value > 32) {
    throw new Error(`${name} 必须是 8 到 32 的整数`);
  }
  return value;
}

function asCodeBlockHeight(value: unknown, name: string): number {
  if (typeof value !== "number" || !Number.isInteger(value) || value < 160 || value > 640) {
    throw new Error(`${name} 必须是 160 到 640 的整数`);
  }
  return value;
}

function asNonEmptyString(value: unknown, name: string): string {
  const string = asString(value, name);
  if (!string.trim()) throw new Error(`${name} 不能为空`);
  return string;
}

function asStringArray(value: unknown, name: string): string[] {
  return asArray(value, name).map((item, index) => asString(item, `${name}[${index}]`));
}

function asFiniteNumber(value: unknown, name: string): number {
  if (typeof value !== "number" || !Number.isFinite(value)) {
    throw new Error(`${name} 必须是有限数字`);
  }
  return value;
}

function asFinitePositiveNumber(value: unknown, name: string): number {
  const number = asFiniteNumber(value, name);
  if (number <= 0) throw new Error(`${name} 必须是正数`);
  return number;
}

function asBoundedNonNegativeNumber(value: unknown, name: string): number {
  const number = asFiniteNumber(value, name);
  if (number < 0 || number > 1000) throw new Error(`${name} 必须在 0 到 1000 之间`);
  return number;
}

function assertUniqueIds(ids: string[], name: string): void {
  const unique = new Set(ids);
  if (unique.size !== ids.length) throw new Error(`${name} id 重复`);
}

function asNonNegativeInteger(value: unknown, name: string): number {
  const number = asFiniteNumber(value, name);
  if (!Number.isSafeInteger(number) || number < 0) throw new Error(`${name} 必须是非负整数`);
  return number;
}

function asPositiveInteger(value: unknown, name: string): number {
  const number = asNonNegativeInteger(value, name);
  if (number === 0) throw new Error(`${name} 必须大于 0`);
  return number;
}

export function parseInlineLink(value: unknown): InlineLink {
  const row = asRecord(value, "inlineLink");
  if (row.type === "external") {
    assertKnownKeys(row, ["type", "url"], "inlineLink");
    const url = asNonEmptyString(row.url, "inlineLink.url");
    if (url.trim() !== url || Array.from(url).length > 8192 || /[\x00-\x1f\x7f]/.test(url) || !/^(https?:\/\/|mailto:|tel:).+/i.test(url)) throw new Error("链接地址必须使用 http/https/mailto/tel");
    return { type: "external", url };
  }
  if (row.type === "reference") { assertKnownKeys(row, ["type", "targetId"], "inlineLink"); return { type: "reference", targetId: referenceId(row.targetId) }; }
  throw new Error("inlineLink.type 无效");
}
function referenceId(value: unknown): string { const id = asNonEmptyString(value, "reference.id"); if (!/^[A-Za-z0-9_.:-]{1,128}$/.test(id)) throw new Error("reference.id 无效"); return id; }
export function parseDocumentReferences(value: unknown): DocumentReferences {
  const row = asRecord(value, "document.references"); assertKnownKeys(row, ["bookmarks", "captions", "crossReferences"], "document.references");
  const ids = new Set<string>(); const names = new Set<string>(); const generated = new Set<string>();
  const base = (raw: unknown, keys: string[], isGenerated = false) => { const row = asRecord(raw, "reference"); assertKnownKeys(row, keys, "reference"); const id = referenceId(row.id), blockId = referenceId(row.blockId); if (ids.has(id) || (isGenerated && generated.has(blockId))) throw new Error("引用 id 或生成段落重复"); ids.add(id); if (isGenerated) generated.add(blockId); return { row, id, blockId }; };
  const bookmarks = asArray(row.bookmarks, "bookmarks").map(raw => { const { row, id, blockId } = base(raw, ["id", "name", "blockId"]); const name = asNonEmptyString(row.name, "bookmark.name"); if (!name.trim() || Array.from(name).length > 256 || names.has(name.trim())) throw new Error("书签名称无效或重复"); names.add(name.trim()); return { id, name, blockId }; });
  const captions = asArray(row.captions, "captions").map(raw => { const { row, id, blockId } = base(raw, ["id", "targetBlockId", "blockId", "label", "chapterLevel", "chapterSeparator", "hideLabel"], true); const targetBlockId = referenceId(row.targetBlockId); const label = asNonEmptyString(row.label, "caption.label"); if (!label.trim() || Array.from(label).length > 64 || targetBlockId === blockId) throw new Error("题注无效"); const caption: DocumentCaption = { id, targetBlockId, blockId, label };
    if (row.hideLabel !== undefined) caption.hideLabel = asBoolean(row.hideLabel, "hideLabel");
    if (row.chapterLevel != null) {
      caption.chapterLevel = asPositiveInteger(row.chapterLevel, "chapterLevel");
      if (caption.chapterLevel > 9) throw new Error("题注章节级别无效");
    }
    if (row.chapterSeparator != null) {
      caption.chapterSeparator = asString(row.chapterSeparator, "chapterSeparator");
      if (!caption.chapterLevel || !["-", ".", ":", "—", "–"].includes(caption.chapterSeparator)) throw new Error("题注章节分隔符无效");
    }
    return caption;
  });
  const crossReferences = asArray(row.crossReferences, "crossReferences").map((raw): DocumentCrossReference => { const { row, id, blockId } = base(raw, ["id", "blockId", "targetId", "display"], true); if (!["text", "number", "labelAndNumber"].includes(String(row.display))) throw new Error("交叉引用显示方式无效"); return { id, blockId, targetId: referenceId(row.targetId), display: row.display as ReferenceDisplay }; });
  if (ids.size > 10000) throw new Error("文档引用过多"); return { bookmarks, captions, crossReferences };
}
