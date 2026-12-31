import { useState } from "react";
import { cellRef } from "@open-office/spreadsheet-ui";

const conditions = {
  between: "介于", outside: "不介于", contains: "文本包含", excludes: "文本不包含",
  begins: "文本开头是", ends: "文本结尾是", notBlank: "非空单元格", error: "错误值",
};
type Kind = keyof typeof conditions;

export function conditionFormula(kind: Kind, address: string, first: string, second: string) {
  const text = '"' + first.replaceAll('"', '""') + '"';
  const cell = address;
  switch (kind) {
    case "between":
    case "outside": {
      if (!first.trim() || !second.trim() || !Number.isFinite(Number(first)) ||
          !Number.isFinite(Number(second)) || Number(first) > Number(second)) return "";
      const test = kind === "between" ? `${cell}>=${Number(first)},${cell}<=${Number(second)}`
        : `OR(${cell}<${Number(first)},${cell}>${Number(second)})`;
      return `=AND(ISNUMBER(${cell}),${test})`;
    }
    case "error": return `=ISERROR(${cell})`;
    case "notBlank": return `=NOT(ISBLANK(${cell}))`;
    case "begins":
    case "ends": {
      if (!first) return "";
      const side = kind === "begins" ? "LEFT" : "RIGHT";
      return `=AND(ISTEXT(${cell}),LOWER(${side}(${cell},LEN(${text})))=LOWER(${text}))`;
    }
    case "contains":
    case "excludes": {
      if (!first) return "";
      const match = `ISNUMBER(FIND(LOWER(${text}),LOWER(${cell})))`;
      return `=AND(ISTEXT(${cell}),${kind === "contains" ? match : "NOT(" + match + ")"})`;
    }
  }
}

export function QuickConditions({ origin, disabled, apply }: {
  origin: { startRow: number; startColumn: number } | undefined;
  disabled: boolean;
  apply: (formula: string) => void;
}) {
  const [kind, setKind] = useState<Kind>("between");
  const [first, setFirst] = useState("");
  const [second, setSecond] = useState("");
  const between = kind === "between" || kind === "outside";
  const formula = origin && conditionFormula(kind, cellRef(origin.startRow, origin.startColumn), first, second);
  return <div className="ss-cf-edit">
    <select aria-label="快捷条件" value={kind} onChange={e => {
      setKind(e.target.value as Kind); setFirst(""); setSecond("");
    }}>
      {Object.entries(conditions).map(([value, label]) => <option value={value} key={value}>{label}</option>)}
    </select>
    {between ? <div className="ss-cf-line">
      <input type="number" aria-label="下限" placeholder="下限" value={first} onChange={e => setFirst(e.target.value)} />
      至
      <input type="number" aria-label="上限" placeholder="上限" value={second} onChange={e => setSecond(e.target.value)} />
    </div> : kind !== "error" && kind !== "notBlank" &&
      <input aria-label="匹配文本" placeholder="输入文本，不区分大小写" value={first} onChange={e => setFirst(e.target.value)} />}
    {between && first && second && !formula && <div role="alert">下限不能大于上限。</div>}
    <div className="ss-cf-line ss-cf-actions">
      <button type="button" className="primary" disabled={!formula || disabled}
        onClick={() => formula && apply(formula)}>应用</button>
    </div>
  </div>;
}
