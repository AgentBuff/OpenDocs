/**
 * Complete catalog of canonical Rust `oo-spreadsheet` functions grouped into
 * Tencent Docs Ribbon categories, plus live formula bar autocomplete matching.
 */

export type FormulaCategoryId =
  | "common"
  | "math"
  | "logic"
  | "text"
  | "stats"
  | "datetime"
  | "lookup"
  | "financial"
  | "info";

export interface FormulaEntry {
  name: string;
  category: FormulaCategoryId;
  signature: string;
  summary: string;
  snippet: string;
}

export const FORMULA_CATEGORIES: ReadonlyArray<{ id: FormulaCategoryId; label: string }> = [
  { id: "common", label: "求和与常用" },
  { id: "math", label: "数学与三角" },
  { id: "logic", label: "逻辑" },
  { id: "text", label: "文本" },
  { id: "stats", label: "统计" },
  { id: "datetime", label: "日期与时间" },
  { id: "lookup", label: "查找与引用" },
  { id: "financial", label: "财务" },
  { id: "info", label: "信息" },
];

export const FORMULA_CATALOG: readonly FormulaEntry[] = [
  // 常用 / 聚合
  { name: "SUM", category: "common", signature: "SUM(数值1, [数值2], ...)", summary: "计算选定单元格区域的数值总和", snippet: "=SUM(" },
  { name: "AVERAGE", category: "common", signature: "AVERAGE(数值1, [数值2], ...)", summary: "计算选定区域的算术平均值", snippet: "=AVERAGE(" },
  { name: "COUNT", category: "common", signature: "COUNT(值1, [值2], ...)", summary: "统计区域中包含数字的单元格个数", snippet: "=COUNT(" },
  { name: "COUNTA", category: "common", signature: "COUNTA(值1, [值2], ...)", summary: "统计区域中非空单元格的个数", snippet: "=COUNTA(" },
  { name: "MAX", category: "common", signature: "MAX(数值1, [数值2], ...)", summary: "返回区域中的最大值", snippet: "=MAX(" },
  { name: "MIN", category: "common", signature: "MIN(数值1, [数值2], ...)", summary: "返回区域中的最小值", snippet: "=MIN(" },
  { name: "IF", category: "common", signature: "IF(条件, 真值, 假值)", summary: "根据逻辑条件真假返回不同结果", snippet: "=IF(" },
  { name: "VLOOKUP", category: "common", signature: "VLOOKUP(查找值, 数据表, 列序数)", summary: "在数据表首列查找并返回同行的指定列值", snippet: "=VLOOKUP(" },
  { name: "XLOOKUP", category: "common", signature: "XLOOKUP(查找值, 查找数组, 返回数组, [未找到值])", summary: "现代灵活查找，支持左向查找和默认值", snippet: "=XLOOKUP(" },
  { name: "SUMIF", category: "common", signature: "SUMIF(条件区域, 条件, [求和区域])", summary: "按单个条件对符合要求的单元格求和", snippet: "=SUMIF(" },
  { name: "SUMIFS", category: "common", signature: "SUMIFS(求和区域, 条件区域1, 条件1, ...)", summary: "按多个条件对符合要求的单元格求和", snippet: "=SUMIFS(" },
  { name: "COUNTIF", category: "common", signature: "COUNTIF(区域, 条件)", summary: "统计区域内满足单个条件的单元格数量", snippet: "=COUNTIF(" },
  { name: "COUNTIFS", category: "common", signature: "COUNTIFS(条件区域1, 条件1, ...)", summary: "统计同时满足多个条件的单元格数量", snippet: "=COUNTIFS(" },

  // 数学与三角
  { name: "ROUND", category: "math", signature: "ROUND(数值, 小数位数)", summary: "按指定位数进行四舍五入", snippet: "=ROUND(" },
  { name: "ROUNDUP", category: "math", signature: "ROUNDUP(数值, 小数位数)", summary: "远离零值向上舍入", snippet: "=ROUNDUP(" },
  { name: "ROUNDDOWN", category: "math", signature: "ROUNDDOWN(数值, 小数位数)", summary: "靠近零值向下舍入", snippet: "=ROUNDDOWN(" },
  { name: "ABS", category: "math", signature: "ABS(数值)", summary: "返回数字的绝对值", snippet: "=ABS(" },
  { name: "INT", category: "math", signature: "INT(数值)", summary: "向下取整到最接近的整数", snippet: "=INT(" },
  { name: "MOD", category: "math", signature: "MOD(被除数, 除数)", summary: "返回两数相除的余数", snippet: "=MOD(" },
  { name: "POWER", category: "math", signature: "POWER(底数, 指数)", summary: "返回指定底数的幂", snippet: "=POWER(" },
  { name: "SQRT", category: "math", signature: "SQRT(数值)", summary: "返回正数的平方根", snippet: "=SQRT(" },
  { name: "CEILING", category: "math", signature: "CEILING(数值, 基数)", summary: "向上舍入到基数的最接近倍数", snippet: "=CEILING(" },
  { name: "FLOOR", category: "math", signature: "FLOOR(数值, 基数)", summary: "向下舍入到基数的最接近倍数", snippet: "=FLOOR(" },
  { name: "SUMPRODUCT", category: "math", signature: "SUMPRODUCT(数组1, [数组2], ...)", summary: "返回多个数组对应元素乘积之和", snippet: "=SUMPRODUCT(" },
  { name: "PRODUCT", category: "math", signature: "PRODUCT(数值1, [数值2], ...)", summary: "计算所有数值参数的乘积", snippet: "=PRODUCT(" },
  { name: "PI", category: "math", signature: "PI()", summary: "返回圆周率 π (3.1415926...)", snippet: "=PI()" },
  { name: "LN", category: "math", signature: "LN(数值)", summary: "返回自然对数", snippet: "=LN(" },
  { name: "LOG", category: "math", signature: "LOG(数值, [底数])", summary: "按指定底数返回对数（默认以 10 为底）", snippet: "=LOG(" },
  { name: "LOG10", category: "math", signature: "LOG10(数值)", summary: "返回以 10 为底的对数", snippet: "=LOG10(" },
  { name: "EXP", category: "math", signature: "EXP(数值)", summary: "返回自然常数 e 的幂", snippet: "=EXP(" },
  { name: "SIGN", category: "math", signature: "SIGN(数值)", summary: "返回数字的符号（正数 1、零 0、负数 -1）", snippet: "=SIGN(" },
  { name: "TRUNC", category: "math", signature: "TRUNC(数值, [小数位数])", summary: "截尾取整而不四舍五入", snippet: "=TRUNC(" },
  { name: "EVEN", category: "math", signature: "EVEN(数值)", summary: "远离零舍入到最接近的偶数", snippet: "=EVEN(" },
  { name: "ODD", category: "math", signature: "ODD(数值)", summary: "远离零舍入到最接近的奇数", snippet: "=ODD(" },
  { name: "MROUND", category: "math", signature: "MROUND(数值, 基数)", summary: "四舍五入到指定基数的倍数", snippet: "=MROUND(" },

  // 逻辑
  { name: "IFS", category: "logic", signature: "IFS(条件1, 结果1, 条件2, 结果2, ...)", summary: "依次检查多个条件并返回首个为真的结果", snippet: "=IFS(" },
  { name: "IFERROR", category: "logic", signature: "IFERROR(公式, 出错时返回值)", summary: "公式出错时返回指定容错值", snippet: "=IFERROR(" },
  { name: "IFNA", category: "logic", signature: "IFNA(公式, 未找到时返回值)", summary: "当公式返回错误时返回备用值", snippet: "=IFNA(" },
  { name: "SWITCH", category: "logic", signature: "SWITCH(表达式, 值1, 结果1, ..., [默认值])", summary: "多分支精确匹配并返回对应结果", snippet: "=SWITCH(" },
  { name: "AND", category: "logic", signature: "AND(逻辑1, [逻辑2], ...)", summary: "所有参数为真时返回 TRUE", snippet: "=AND(" },
  { name: "OR", category: "logic", signature: "OR(逻辑1, [逻辑2], ...)", summary: "任一参数为真时返回 TRUE", snippet: "=OR(" },
  { name: "TRUE", category: "logic", signature: "TRUE()", summary: "返回逻辑值 TRUE（真）", snippet: "=TRUE()" },
  { name: "FALSE", category: "logic", signature: "FALSE()", summary: "返回逻辑值 FALSE（假）", snippet: "=FALSE()" },
  { name: "NOT", category: "logic", signature: "NOT(逻辑值)", summary: "对逻辑值求反", snippet: "=NOT(" },
  { name: "XOR", category: "logic", signature: "XOR(逻辑1, [逻辑2], ...)", summary: "逻辑异或（奇数个真值时返回 TRUE）", snippet: "=XOR(" },

  // 文本
  { name: "CONCAT", category: "text", signature: "CONCAT(文本1, [文本2], ...)", summary: "合并多个单元格或文本字符串", snippet: "=CONCAT(" },
  { name: "CONCATENATE", category: "text", signature: "CONCATENATE(文本1, [文本2], ...)", summary: "按顺序连接多个文本", snippet: "=CONCATENATE(" },
  { name: "TEXTJOIN", category: "text", signature: "TEXTJOIN(分隔符, 忽略空值, 文本1, ...)", summary: "使用分隔符拼接文本区域", snippet: "=TEXTJOIN(" },
  { name: "LEFT", category: "text", signature: "LEFT(文本, [字符数])", summary: "从文本左侧提取指定个数字符", snippet: "=LEFT(" },
  { name: "RIGHT", category: "text", signature: "RIGHT(文本, [字符数])", summary: "从文本右侧提取指定个数字符", snippet: "=RIGHT(" },
  { name: "MID", category: "text", signature: "MID(文本, 起始位置, 字符数)", summary: "从指定位置开始截取子串", snippet: "=MID(" },
  { name: "LEN", category: "text", signature: "LEN(文本)", summary: "返回文本字符串中的字符数", snippet: "=LEN(" },
  { name: "UPPER", category: "text", signature: "UPPER(文本)", summary: "将文本全部转为大写", snippet: "=UPPER(" },
  { name: "LOWER", category: "text", signature: "LOWER(文本)", summary: "将文本全部转为小写", snippet: "=LOWER(" },
  { name: "PROPER", category: "text", signature: "PROPER(文本)", summary: "将每个英文单词首字母转为大写", snippet: "=PROPER(" },
  { name: "TRIM", category: "text", signature: "TRIM(文本)", summary: "清除首尾及多余连续空格", snippet: "=TRIM(" },
  { name: "SUBSTITUTE", category: "text", signature: "SUBSTITUTE(文本, 旧文本, 新文本, [替换序号])", summary: "替换全部匹配内容，或仅替换第几次出现的内容", snippet: "=SUBSTITUTE(" },
  { name: "REPLACE", category: "text", signature: "REPLACE(旧文本, 起始位, 字符数, 新文本)", summary: "按位置替换文本中的字符", snippet: "=REPLACE(" },
  { name: "FIND", category: "text", signature: "FIND(查找文本, 目标文本, [起始位])", summary: "区分大小写查找子串位置", snippet: "=FIND(" },
  { name: "SEARCH", category: "text", signature: "SEARCH(查找文本, 目标文本, [起始位])", summary: "不区分大小写查找子串位置", snippet: "=SEARCH(" },
  { name: "EXACT", category: "text", signature: "EXACT(文本1, 文本2)", summary: "严格区分大小写比较两段文本是否一致", snippet: "=EXACT(" },
  { name: "REPT", category: "text", signature: "REPT(文本, 重复次数)", summary: "按指定次数重复文本", snippet: "=REPT(" },
  { name: "VALUE", category: "text", signature: "VALUE(文本)", summary: "将数字格式字符串转换为数值", snippet: "=VALUE(" },
  { name: "TEXT", category: "text", signature: "TEXT(数值, 格式代码)", summary: "按指定格式将数值或日期转为文本", snippet: "=TEXT(" },
  { name: "T", category: "text", signature: "T(值)", summary: "若值为文本则返回本身，否则返回空文本", snippet: "=T(" },

  // 统计
  { name: "AVERAGEIF", category: "stats", signature: "AVERAGEIF(条件区域, 条件, [求平均区域])", summary: "计算满足单个条件的单元格平均值", snippet: "=AVERAGEIF(" },
  { name: "AVERAGEIFS", category: "stats", signature: "AVERAGEIFS(求平均区域, 条件区域1, 条件1, ...)", summary: "计算同时满足多个条件的单元格平均值", snippet: "=AVERAGEIFS(" },
  { name: "COUNTBLANK", category: "stats", signature: "COUNTBLANK(区域)", summary: "统计区域中空白单元格的个数", snippet: "=COUNTBLANK(" },
  { name: "MEDIAN", category: "stats", signature: "MEDIAN(数值1, [数值2], ...)", summary: "返回一组数据的中位数", snippet: "=MEDIAN(" },
  { name: "STDEV.S", category: "stats", signature: "STDEV.S(数值1, [数值2], ...)", summary: "基于样本估算标准偏差", snippet: "=STDEV.S(" },
  { name: "STDEV.P", category: "stats", signature: "STDEV.P(数值1, [数值2], ...)", summary: "基于总体计算标准偏差", snippet: "=STDEV.P(" },
  { name: "LARGE", category: "stats", signature: "LARGE(区域, k)", summary: "返回数据集中第 k 个最大值", snippet: "=LARGE(" },
  { name: "SMALL", category: "stats", signature: "SMALL(区域, k)", summary: "返回数据集中第 k 个最小值", snippet: "=SMALL(" },
  { name: "RANK", category: "stats", signature: "RANK(数值, 区域, [排序方式])", summary: "返回数值在区域中的排名", snippet: "=RANK(" },

  // 日期与时间
  { name: "TODAY", category: "datetime", signature: "TODAY()", summary: "返回当前日期序列值", snippet: "=TODAY()" },
  { name: "NOW", category: "datetime", signature: "NOW()", summary: "返回当前日期与时间序列值", snippet: "=NOW()" },
  { name: "DATE", category: "datetime", signature: "DATE(年, 月, 日)", summary: "组合年月日生成标准日期值", snippet: "=DATE(" },
  { name: "YEAR", category: "datetime", signature: "YEAR(日期)", summary: "提取日期的年份", snippet: "=YEAR(" },
  { name: "MONTH", category: "datetime", signature: "MONTH(日期)", summary: "提取日期的月份 (1–12)", snippet: "=MONTH(" },
  { name: "DAY", category: "datetime", signature: "DAY(日期)", summary: "提取日期的日 (1–31)", snippet: "=DAY(" },
  { name: "EDATE", category: "datetime", signature: "EDATE(开始日期, 月数)", summary: "计算指定月数之前或之后的日期", snippet: "=EDATE(" },
  { name: "EOMONTH", category: "datetime", signature: "EOMONTH(开始日期, 月数)", summary: "返回指定月数之前或之后的月末日期", snippet: "=EOMONTH(" },
  { name: "DATEDIF", category: "datetime", signature: "DATEDIF(开始日期, 结束日期, \"Y\"|\"M\"|\"D\")", summary: "计算两个日期相差的年/月/天数", snippet: "=DATEDIF(" },
  { name: "WEEKDAY", category: "datetime", signature: "WEEKDAY(日期, [返回类型])", summary: "返回日期对应的星期几", snippet: "=WEEKDAY(" },
  { name: "DAYS", category: "datetime", signature: "DAYS(结束日期, 开始日期)", summary: "计算两个日期之间的天数差", snippet: "=DAYS(" },
  { name: "NETWORKDAYS", category: "datetime", signature: "NETWORKDAYS(开始日期, 结束日期)", summary: "计算两个日期之间的工作日天数", snippet: "=NETWORKDAYS(" },
  { name: "TIME", category: "datetime", signature: "TIME(时, 分, 秒)", summary: "将时分秒转换为时间小数", snippet: "=TIME(" },
  { name: "HOUR", category: "datetime", signature: "HOUR(时间)", summary: "提取小时 (0–23)", snippet: "=HOUR(" },
  { name: "MINUTE", category: "datetime", signature: "MINUTE(时间)", summary: "提取分钟 (0–59)", snippet: "=MINUTE(" },
  { name: "SECOND", category: "datetime", signature: "SECOND(时间)", summary: "提取秒 (0–59)", snippet: "=SECOND(" },

  // 查找与引用
  { name: "IMPORTRANGE", category: "lookup", signature: "IMPORTRANGE(表格链接或文件 ID, 工作表与区域)", summary: "跨文件引用可访问的表格区域，源表修改后自动更新", snippet: "=IMPORTRANGE(" },
  { name: "HLOOKUP", category: "lookup", signature: "HLOOKUP(查找值, 数据表, 行序数)", summary: "在表格首行查找并返回同列指定行的值", snippet: "=HLOOKUP(" },
  { name: "INDEX", category: "lookup", signature: "INDEX(区域, 行号, [列号])", summary: "按行列序号返回区域内的单元格值", snippet: "=INDEX(" },
  { name: "MATCH", category: "lookup", signature: "MATCH(查找值, 查找区域)", summary: "返回指定值在区域中的相对位置", snippet: "=MATCH(" },
  { name: "CHOOSE", category: "lookup", signature: "CHOOSE(索引, 值1, 值2, ...)", summary: "根据索引号从参数列表中选择对应值", snippet: "=CHOOSE(" },
  { name: "ROW", category: "lookup", signature: "ROW([引用])", summary: "返回单元格的行号", snippet: "=ROW(" },
  { name: "COLUMN", category: "lookup", signature: "COLUMN([引用])", summary: "返回单元格的列号", snippet: "=COLUMN(" },
  { name: "ROWS", category: "lookup", signature: "ROWS(区域)", summary: "返回区域包含的总行数", snippet: "=ROWS(" },
  { name: "COLUMNS", category: "lookup", signature: "COLUMNS(区域)", summary: "返回区域包含的总列数", snippet: "=COLUMNS(" },

  // 财务
  { name: "PV", category: "financial", signature: "PV(利率, 期数, 每期付款, [终值], [类型])", summary: "计算投资或贷款的现值", snippet: "=PV(" },
  { name: "FV", category: "financial", signature: "FV(利率, 期数, 每期付款, [现值], [类型])", summary: "计算定期定额投资的未来终值", snippet: "=FV(" },
  { name: "PMT", category: "financial", signature: "PMT(利率, 期数, 现值, [终值], [类型])", summary: "计算等额本息贷款每期还款额", snippet: "=PMT(" },
  { name: "NPV", category: "financial", signature: "NPV(贴现率, 现金流1, ...)", summary: "计算投资项目的净现值", snippet: "=NPV(" },
  { name: "IRR", category: "financial", signature: "IRR(现金流区域, [预估值])", summary: "计算一组现金流的内部收益率", snippet: "=IRR(" },

  // 信息
  { name: "ISBLANK", category: "info", signature: "ISBLANK(值)", summary: "判断单元格是否为空", snippet: "=ISBLANK(" },
  { name: "ISNUMBER", category: "info", signature: "ISNUMBER(值)", summary: "判断值是否为数字", snippet: "=ISNUMBER(" },
  { name: "ISTEXT", category: "info", signature: "ISTEXT(值)", summary: "判断值是否为文本", snippet: "=ISTEXT(" },
  { name: "ISERROR", category: "info", signature: "ISERROR(值)", summary: "判断公式是否产生错误", snippet: "=ISERROR(" },
  { name: "ISNA", category: "info", signature: "ISNA(值)", summary: "判断是否为错误/未找到值", snippet: "=ISNA(" },
  { name: "ISLOGICAL", category: "info", signature: "ISLOGICAL(值)", summary: "判断值是否为布尔逻辑值", snippet: "=ISLOGICAL(" },
];

export function functionsByCategory(category: FormulaCategoryId): FormulaEntry[] {
  if (category === "common") {
    return FORMULA_CATALOG.filter((f) => f.category === "common");
  }
  const seen = new Set<string>();
  return FORMULA_CATALOG.filter((f) => {
    if (f.category !== category) return false;
    if (seen.has(f.name)) return false;
    seen.add(f.name);
    return true;
  });
}

export interface AutocompleteMatch {
  prefix: string;
  tokenStart: number;
  entries: FormulaEntry[];
}

/**
 * Matches the trailing identifier when a user types a formula like `=SU` or `=IF(SUMI`.
 */
export function matchFormulaAutocomplete(input: string): AutocompleteMatch | null {
  if (!input.startsWith("=")) return null;
  const match = /([A-Za-z][A-Za-z0-9.]*)$/.exec(input);
  if (!match) return null;
  const prefix = match[1].toUpperCase();
  const tokenStart = match.index;
  const seen = new Set<string>();
  const exact: FormulaEntry[] = [];
  const partial: FormulaEntry[] = [];
  for (const entry of FORMULA_CATALOG) {
    if (seen.has(entry.name)) continue;
    seen.add(entry.name);
    if (entry.name.startsWith(prefix)) exact.push(entry);
    else if (entry.name.includes(prefix)) partial.push(entry);
  }
  const entries = [...exact, ...partial].slice(0, 10);
  if (entries.length === 0) return null;
  return { prefix, tokenStart, entries };
}
