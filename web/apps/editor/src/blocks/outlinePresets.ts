import type { ListLevel } from "@open-office/schema/artifact";
export const glyphs = ["●", "○", "■", "◆", "➢", "✓", "❖"];
export const formats: Record<ListLevel["format"], string> = {
  none: "无",
  decimal: "1, 2, 3, …",
  upperRoman: "I, II, III, …",
  lowerRoman: "i, ii, iii, …",
  upperLetter: "A, B, C, …",
  lowerLetter: "a, b, c, …",
  decimalEnclosedCircle: "①, ②, ③, …",
  chineseCounting: "一, 二, 三, …",
  bullet: "项目符号",
};
// Schema parsing and raw mutations can order the same properties differently.
export function sameLevels(
  a: ListLevel[] | undefined,
  b: ListLevel[] | undefined,
) {
  return (
    a === b ||
    (!!a &&
      !!b &&
      a.length === b.length &&
      a.every((l, i) => {
        const r = b[i];
        return (
          l.format === r.format &&
          l.pattern === r.pattern &&
          l.start === r.start &&
          l.align === r.align &&
          l.suffix === r.suffix &&
          l.legal === r.legal &&
          l.indent === r.indent &&
          l.textIndent === r.textIndent &&
          l.tab === r.tab &&
          l.font === r.font &&
          l.sizePt === r.sizePt &&
          l.color === r.color &&
          l.bold === r.bold &&
          l.italic === r.italic
        );
      }))
  );
}
export interface ListPreset {
  name: string;
  levels: ListLevel[];
  flat?: boolean;
}
type Rule = [ListLevel["format"], string];
export function definition(
  format: ListLevel["format"],
  pattern: string,
  i: number,
  flat = false,
): ListLevel {
  const indent = flat ? 0 : i * 335;
  return {
    format,
    pattern,
    start: 1,
    legal: false,
    align: "left",
    suffix: "tab",
    indent,
    textIndent: indent + 335,
    bold: false,
    italic: false,
  };
}
export const symbolLists: ListPreset[] = [
  ["圆点分级", "●○■"],
  ["方块分级", "■○■"],
  ["菱形分级", "◆■◆"],
  ["空心圆分级", "○■◆"],
  ["箭头分级", "➢○■"],
  ["对勾分级", "✓●◆"],
  ["花菱分级", "❖➢■"],
  ["圆方菱分级", "●■◆"],
].map(([name, symbols]) => ({
  name,
  levels: Array.from({ length: 9 }, (_, i) =>
    definition("bullet", symbols[i % 3], i),
  ),
}));
const num: Rule = ["decimal", "%."],
  cn: Rule = ["chineseCounting", "%、"],
  paren: Rule = ["decimal", "(%)"],
  letter: Rule = ["lowerLetter", "%."],
  roman: Rule = ["lowerRoman", "%."],
  chapter: Rule = ["chineseCounting", "第%章"];
function preset(name: string, rules: Rule[], flat = false): ListPreset {
  return {
    name,
    flat,
    levels: Array.from({ length: 9 }, (_, i) => {
      const [format, base] = rules[i % rules.length];
      const pattern =
        base === "outline"
          ? Array.from({ length: i + 1 }, (_, j) => "%" + (j + 1) + ".").join(
              "",
            )
          : base.replace("%", "%" + (i + 1));
      const l = definition(format, pattern, i, flat);
      if (base === "outline" && rules[0] === chapter) l.legal = true;
      // In the indented decimal gallery preset, marker origins advance
      // two 11 pt characters per level. Reserve room for each added "1.".
      // These measurements are stored in twips, also used by print and DOCX.
      if (base === "outline" && !flat) {
        l.indent = 440 * i;
        l.textIndent = l.indent + 330 + 165 * i;
      }
      return l;
    }),
  };
}
const decimalOutline: Rule = ["decimal", "outline"];
export const numberedLists = [
  preset("数字字母罗马分级", [num, letter, roman]),
  preset("数字字母罗马平齐", [num, letter, roman], true),
  preset("括号数字字母罗马", [paren, letter, roman], true),
  preset("逐级数字", [decimalOutline]),
  preset("逐级数字平齐", [decimalOutline], true),
  preset("章与中文序号", [chapter, cn, num], true),
  preset(
    "章与逐级数字",
    [chapter, ...Array<Rule>(8).fill(decimalOutline)],
    true,
  ),
  preset(
    "章节条款",
    [
      chapter,
      ["chineseCounting", "第%节"],
      ["chineseCounting", "第%条"],
      ["chineseCounting", "第%款"],
      ["chineseCounting", "第%项"],
      cn,
      paren,
      letter,
      roman,
    ],
    true,
  ),
  preset("中文数字字母", [cn, ["decimal", "%、"], ["lowerLetter", "%)"]], true),
  preset("中文数字括号", [cn, num, paren], true),
  preset("括号中文分级", [["chineseCounting", "(%)"], num, paren], true),
];
export const decimalComma = preset("数字加顿号", [["decimal", "%、"]]);
const key = "agentbuff.docs.autoNumbering";
let sessionSetting: boolean | undefined;
export function autoNumbering() {
  try {
    return sessionSetting ?? localStorage.getItem(key) !== "off";
  } catch {
    return sessionSetting ?? true;
  }
}
export function changeAutoNumbering(on: boolean) {
  sessionSetting = on;
  try {
    localStorage.setItem(key, on ? "on" : "off");
  } catch {
    /* Current tab only. */
  }
}
