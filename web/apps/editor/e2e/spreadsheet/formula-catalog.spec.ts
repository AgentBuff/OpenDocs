import { expect, test, type APIRequestContext, type Locator } from "@playwright/test";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { FORMULA_CATALOG, FORMULA_CATEGORIES, functionsByCategory } from "../../src/spreadsheet/formulaCatalog.js";
import { checkedControl } from "../support/toolbarChecks.js";
import { deleteFixture } from "../support/fixtures.js";

const api = "http://127.0.0.1:8788/api/artifacts";

// Each case starts from the actual menu snippet. A1:B3 holds 1..3 and
// 10..30, C1:C2 is a cash flow, and C3 is intentionally blank.
type Expected = number | string;
const cases: Record<string, [args: string, expected: Expected]> = {
  SUBTOTAL: ["9,B1:B3", 60], SUM: ["A1:A3", 6], AVERAGE: ["B1:B3", 20], COUNT: ["C1:C3", 2], COUNTA: ["A1:B3", 6],
  MAX: ["A1:B3", 30], MIN: ["A1:B3", 1], IF: ['B2>15,"达标","未达标"', "达标"],
  VLOOKUP: ["2,A1:B3,2", 20], XLOOKUP: ["30,B1:B3,A1:A3", 3],
  SUMIF: ['A1:A3,">1",B1:B3', 50], SUMIFS: ['B1:B3,A1:A3,">1",B1:B3,"<30"', 20],
  COUNTIF: ['A1:A3,">1"', 2], COUNTIFS: ['A1:A3,">1",B1:B3,"<30"', 1],

  ROUND: ["2.36,1", 2.4], ROUNDUP: ["-2.31,1", -2.4], ROUNDDOWN: ["2.39,1", 2.3],
  ABS: ["-3", 3], INT: ["-2.4", -3], MOD: ["7,3", 1], POWER: ["2,3", 8], SQRT: ["25", 5],
  CEILING: ["7,3", 9], FLOOR: ["7,3", 6], SUMPRODUCT: ["A1:A3,B1:B3", 140], PRODUCT: ["A1:A3", 6],
  PI: ["", Math.PI], LN: ["1", 0], LOG: ["8,2", 3], LOG10: ["100", 2], EXP: ["1", Math.E],
  SIGN: ["-9", -1], TRUNC: ["-2.98,1", -2.9], EVEN: ["3", 4], ODD: ["4", 5], MROUND: ["8,3", 9],

  IFS: ['1>2,"甲",2>1,"乙"', "乙"], IFERROR: ["1/0,42", 42], IFNA: ["MATCH(7,A1:A3,0),17", 17],
  SWITCH: ['A2,1,"一",2,"二","其他"', "二"], AND: ["1<2,2<3", "TRUE"], OR: ["1>2,3>2", "TRUE"],
  TRUE: ["", "TRUE"], FALSE: ["", "FALSE"], NOT: ["1>2", "TRUE"], XOR: ["1<2,2<3", "FALSE"],

  CONCAT: ['"表","格"', "表格"], CONCATENATE: ['"单","元","格"', "单元格"],
  TEXTJOIN: ['"-",TRUE,"甲","","乙"', "甲-乙"], LEFT: ['"中文测试",2', "中文"],
  RIGHT: ['"中文测试",2', "测试"], MID: ['"中文测试",2,2', "文测"], LEN: ['"上海A"', 3],
  UPPER: ['"doc"', "DOC"], LOWER: ['"ABC"', "abc"], PROPER: ['"hELLo wORLD"', "Hello World"],
  TRIM: ['"  a   b  "', "a b"], SUBSTITUTE: ['"甲乙甲","甲","丙",2', "甲乙丙"],
  REPLACE: ['"abc",2,1,"X"', "aXc"], FIND: ['"文","中文"', 2], SEARCH: ['"b","ABC"', 2],
  EXACT: ['"a","A"', "FALSE"], REPT: ['"表",3', "表表表"], VALUE: ['"42.5"', 42.5],
  TEXT: ['3.5,"0.00"', "3.50"], T: ['"文本"', "文本"],

  AVERAGEIF: ['A1:A3,">1",B1:B3', 25], AVERAGEIFS: ['B1:B3,A1:A3,">1",B1:B3,"<30"', 20],
  COUNTBLANK: ["C1:C3", 1], MEDIAN: ["B1:B3", 20], "STDEV.S": ["A1:A3", 1],
  "STDEV.P": ["A1:A3", Math.sqrt(2 / 3)], LARGE: ["A1:B3,2", 20], SMALL: ["A1:B3,2", 2],
  RANK: ["20,B1:B3", 2],

  TODAY: ["", "today"], NOW: ["", "now"], DATE: ["2024,1,1", 45292], YEAR: ["45292", 2024],
  MONTH: ["45351", 2], DAY: ["45351", 29], EDATE: ["45322,1", 45351], EOMONTH: ["45292,1", 45351],
  DATEDIF: ['45292,45351,"D"', 59], WEEKDAY: ["45292,2", 1], DAYS: ["45351,45292", 59],
  NETWORKDAYS: ["45292,45298,45293", 4], "NETWORKDAYS.INTL": ['45292,45298,"0000001"', 6],
  WORKDAY: ["45296,1", 45299], "WORKDAY.INTL": ["45296,1,11", 45297],
  WEEKNUM: ["DATE(2021,1,3)", 2], ISOWEEKNUM: ["DATE(2021,1,1)", 53],
  DATEVALUE: ['"2024年2月29日"', 45351], TIMEVALUE: ['"6:00 PM"', 0.75],
  TIME: ["12,0,0", 0.5], HOUR: ["0.5", 12],
  MINUTE: ["TIME(10,23,0)", 23], SECOND: ["TIME(10,23,42)", 42],

  SEQUENCE: ["1,1,8,2", 8], FILTER: ["A1:A3,B1:B3>25", 3],
  SORT: ["B1:B1,1,-1", 10], SORTBY: ["A1:A1,B1:B1,1", 1],
  UNIQUE: ["A2:A2", 2], TRANSPOSE: ["B3:B3", 30],
  IMPORTRANGE: ['"SOURCE","B2"', 20],
  INDIRECT: ['"B"&A2', 20], OFFSET: ["A1,2,1", 30], ADDRESS: ["2,3", "$C$2"],
  ISREF: ['INDIRECT("B2")', "TRUE"],
  HLOOKUP: ["10,A1:B3,3", 30], INDEX: ["A1:B3,3,2", 30], MATCH: ["25,B1:B3", 2],
  XMATCH: ["25,B1:B3,1,-1", 3], LOOKUP: ["2.5,A1:A3,B1:B3", 20],
  CHOOSE: ['2,"一","二"', "二"], ROW: ["B3", 3], COLUMN: ["B3", 2], ROWS: ["A1:B3", 3], COLUMNS: ["A1:B3", 2],
  PV: ["0,12,-100", 1200], FV: ["0,12,-100", 1200], PMT: ["0,12,1200", -100],
  NPV: ["0.1,110,121", 200], IRR: ["C1:C2", 0.1],
  ISBLANK: ["C3", "TRUE"], ISNUMBER: ["A1", "TRUE"], ISTEXT: ['"ok"', "TRUE"],
  ISERROR: ["1/0", "TRUE"], ISNA: ["MATCH(7,A1:A3,0)", "TRUE"], NA: ["", "#N/A"], ISERR: ["1/0", "TRUE"], ISLOGICAL: ["1<2", "TRUE"],
};

async function seed(request: APIRequestContext, id: string, revision: number) {
  const tx = crypto.randomUUID();
  const result = await request.post(`${api}/${id}/transactions`, {
    headers: { "if-match": `"${revision}"`, "x-transaction-id": tx },
    data: {
      protocolVersion: 1, artifactId: id, baseRevision: revision, actorId: "formula-menu", origin: "local",
      transactionId: tx, intentId: crypto.randomUUID(),
      commands: [[1, 10, -100], [2, 20, 110], [3, 30]].flatMap((values, row) => values.map((value, column) => ({
        typeId: "spreadsheet.setCell", commandId: crypto.randomUUID(),
        payload: { type: "setCell", sheetId: "sheet-1", row, column, value },
      }))),
    },
  });
  expect(result.ok(), await result.text()).toBeTruthy();
}

async function checkValue(cell: Locator, expected: Expected, name: string) {
  if (name.startsWith("IMPORTRANGE")) await expect(cell, name).toHaveText(String(expected));
  await expect(cell, name).not.toHaveText("");
  checkResult(await cell.innerText(), expected, name);
}

function checkResult(text: string, expected: Expected, name: string) {
  expect.soft(text, name).not.toBe("");
  if (expected === "today" || expected === "now") {
    const now = Date.now() / 86_400_000 + 25569;
    if (expected === "today") expect.soft(Number(text), name).toBe(Math.floor(now));
    else expect.soft(Math.abs(Number(text) - now), name).toBeLessThan(1 / 1440);
  } else if (typeof expected === "number") expect.soft(Number(text), name + " rendered " + text).toBeCloseTo(expected, 7);
  else expect.soft(text, name).toBe(expected);
}

for (const category of FORMULA_CATEGORIES) {
  test(`formula menu ${category.label} inserts, calculates and reopens every function`, async ({ page, request }) => {
    test.setTimeout(120_000);
    expect(Object.keys(cases).sort()).toEqual(FORMULA_CATALOG.map(item => item.name).sort());
    const created = await request.post(api, { data: { kind: "spreadsheet", title: "E2E 公式 " + category.label } });
    expect(created.ok()).toBeTruthy();
    const { id, version } = await created.json();
    const errors: string[] = [];
    page.on("pageerror", e => errors.push(e.message));
    let source: string | undefined;
    try {
      if (category.id === "lookup") {
        const response = await request.post(api, { data: { kind: "spreadsheet", title: "E2E 引用来源" } });
        const other = await response.json();
        source = other.id;
        await seed(request, other.id, other.version);
      }
      await seed(request, id, version);
      await page.goto(`/?doc=${id}`);
      await page.getByRole("tab", { name: "公式", exact: true }).click();
      const toolbar = page.getByRole("toolbar", { name: "公式", exact: true });
      const field = page.getByRole("textbox", { name: "公式栏", exact: true });
      const entries = functionsByCategory(category.id);
      const targets = entries.map((entry, i) => {
        const [pattern, expected] = cases[entry.name];
        const args = pattern.replace("SOURCE", source ?? "");
        const row = i % 9, column = 3 + Math.floor(i / 9);
        return { entry, row, column, args, expected, formula: `=${entry.name}(${args})`, cell: page.locator(`[data-cell='${row}:${column}']`) };
      });
      for (const { entry, args, formula, cell, expected } of targets) {
        await test.step(entry.name, async () => {
          await cell.click();
          await toolbar.getByRole("button", { name: category.label, exact: true }).click();
          await page.locator(".ssr__fn-option").getByText(entry.name, { exact: true }).click();
          await expect(field).toHaveValue(entry.snippet);
          await expect(field).toBeFocused();
          if (args) await page.keyboard.insertText(args + ")");
          await expect(field).toHaveValue(formula);
          const [saved] = await Promise.all([
            page.waitForResponse(r => r.url().endsWith(`/${id}/transactions`) && r.request().method() === "POST", { timeout: 15_000 }),
            field.press("Enter"),
          ]);
          expect(saved.ok(), formula).toBeTruthy();
          await checkValue(cell, expected, entry.name);
        });
      }
      checkedControl("表格", "公式", category.label);
      checkedControl("表格", "公式栏", "公式栏");
      const { artifact } = await (await request.get(`${api}/${id}/snapshot`)).json() as SnapshotEnvelope;
      expect(artifact.revision).toBe(version + 1 + entries.length);
      if (artifact.payload.kind !== "spreadsheet") throw new Error("工作簿类型错误");
      const cells = artifact.payload.data.sheets[0].cells;
      // The HTTP exporter runs the native engine independently of the WASM
      // projection. None of these expected values contain newlines or tabs.
      const exportFile = await request.get(`${api}/${id}/export/tsv`);
      expect(exportFile.ok()).toBeTruthy();
      const rows = (await exportFile.text()).split(/\r?\n/).map(line => line.split("\t"));
      await page.reload();
      for (const { entry, row, column, formula, cell, expected } of targets) {
        expect(cells.find(c => c.row === row && c.column === column)?.formula).toBe(formula);
        checkResult(rows[row][column], expected, entry.name + " in TSV");
        await checkValue(cell, expected, entry.name + " after reload");
      }
      expect(errors).toEqual([]);
    } finally {
      if (source) await request.delete(api + "/" + source);
      await deleteFixture(request, { artifactId: id, revision: version });
    }
  });
}
