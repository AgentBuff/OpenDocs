import { VisualSample, VisualFields, visualError } from "./VisualFields.js";
import { useState } from "react";
import type { ConditionalFormatRule, ComparisonOperator, GridRange } from "@open-office/schema/artifact";
import { rangeRef, spreadsheetAreasOverlap } from "@open-office/spreadsheet-ui";
import { StatisticalFields, validStatistic } from "./StatisticalFields.js";
import { namedAddress } from "./namedRanges.js";
import { comparisonLabels, conditionalLabel } from "./spreadsheetConditionalRules.js";

export interface ConditionalManagerProps {
  rules: readonly ConditionalFormatRule[];
  areas: readonly GridRange[];
  version: string;
  bounds: { rows: number; columns: number };
  save: (rule: ConditionalFormatRule, position?: number) => Promise<boolean>;
  remove: (id: string) => void;
  disabled: boolean;
  canDelete: boolean;
}

function Sample({ rule }: { rule: ConditionalFormatRule }) {
  const { predicate, style } = rule;
  if (predicate.type === "colorScale" || predicate.type === "dataBar" || predicate.type === "iconSet")
    return <VisualSample small predicate={predicate}/>;
  const background = style.fill?.background ?? style.fill?.foreground ?? undefined;
  return <span className="ss-cf-sample" aria-hidden="true" style={{
    background, color: style.font?.color ?? undefined, fontWeight: style.font?.bold ? 700 : 400,
    fontStyle: style.font?.italic ? "italic" : undefined, textDecoration: style.font?.underline ? "underline" : undefined,
  }}>Aa</span>;
}

function RuleEdit({ source, context, done }: {
  source: ConditionalFormatRule; context: ConditionalManagerProps; done: () => void;
}) {
  const { save, version, bounds, areas, rules, disabled } = context;
  const [original] = useState(version);
  const [ref, setRef] = useState(rangeRef(source.range));
  const [predicate, setPredicate] = useState(source.predicate);
  const [operand, setOperand] = useState(source.predicate.type === "cellIs" ? String(source.predicate.value.value) : "");
  const [kind, setKind] = useState(source.predicate.type === "cellIs" ? typeof source.predicate.value.value : "number");
  const [stop, setStop] = useState(!!source.stopIfTrue);
  const [style, setStyle] = useState(source.style);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");
  const range = namedAddress(ref);
  const position = rules.findIndex(r => r.id === source.id);
  const stale = version !== original || position < 0;
  const invalid = stale ? "工作表或权限已更新，请返回列表重新编辑。"
    : !range || range.endRow >= bounds.rows || range.endColumn >= bounds.columns ? "请输入当前工作表内的区域，如 A2:C20。"
    : predicate.type === "colorScale" || predicate.type === "dataBar" || predicate.type === "iconSet" ? visualError(predicate)
    : (predicate.type === "top10" || predicate.type === "aboveAverage") && !validStatistic(predicate) ? "请检查排名设置。"
    : predicate.type === "formula" && !/^=\s*\S/.test(predicate.value.trim()) ? "请输入以等号开头的完整公式。"
    : predicate.type === "cellIs" && kind === "number" && (!operand.trim() || !Number.isFinite(Number(operand))) ? "请输入有效数字。"
    : predicate.type === "cellIs" && kind === "boolean" && !/^(true|false)$/i.test(operand) ? "请输入 TRUE 或 FALSE。"
    : "";
  const cellValue = kind === "number" ? Number(operand) : kind === "boolean" ? operand.toUpperCase() === "TRUE" : operand;
  const draft: ConditionalFormatRule = {
    id: source.id, range: range ?? source.range, style,
    ...(stop ? { stopIfTrue: true } : {}),
    predicate: predicate.type === "cellIs" ? { type: "cellIs", value: { operator: predicate.value.operator, value: cellValue } }
      : predicate.type === "formula" ? { type: "formula", value: predicate.value.trim() } : predicate,
  };
  const submit = async (copy: boolean) => {
    if (disabled || busy || invalid) return;
    setBusy(true);
    setError("");
    try {
      const ok = copy ? await save({ ...draft, id: "cf-" + crypto.randomUUID() }, position) : await save(draft);
      if (ok) done();
      else setError("保存失败，请检查条件、范围和编辑权限。");
    } finally { setBusy(false); }
  };
  const font = style.font ?? { family: null, size: null, bold: false, italic: false, strikethrough: false, underline: false, color: null };
  const fill = style.fill?.background ?? style.fill?.foreground;
  const setFill = (color: string | null) => setStyle({ ...style, fill: color ? { background: color, foreground: null } : null });
  const setFont = (next: typeof font) => setStyle({ ...style, font: Object.values(next).some(Boolean) ? next : null });
  return <div className="ss-cf-edit" aria-label="编辑条件格式" role="group">
    <div className="ss-cf-line"><Sample rule={draft}/><b>编辑规则</b><button type="button" onClick={done}>返回列表</button></div>
    <div className="ss-cf-line">
      <label>应用于<input aria-label="规则应用范围" value={ref} onChange={e => setRef(e.target.value)} /></label>
      {areas.length === 1 && <button type="button" onClick={() => setRef(rangeRef(areas[0]))}>使用当前选区</button>}
    </div>
    {predicate.type === "cellIs" && <div className="ss-cf-line">
      <select aria-label="比较运算" value={predicate.value.operator} onChange={event =>
        setPredicate({ type: "cellIs", value: { ...predicate.value, operator: event.target.value as ComparisonOperator } })}>
        {Object.entries(comparisonLabels).map(([value, label]) => <option key={value} value={value}>{label}</option>)}
      </select>
      <select aria-label="比较值类型" value={kind} onChange={event => setKind(event.target.value as typeof kind)}>
        <option value="number">数字</option><option value="string">文本</option><option value="boolean">布尔值</option>
      </select>
      <input aria-label="比较值" value={operand} onChange={event => setOperand(event.target.value)} />
    </div>}
    {(predicate.type === "top10" || predicate.type === "aboveAverage") && <StatisticalFields predicate={predicate} change={setPredicate} />}
    {predicate.type === "formula" && <label>条件公式<input aria-label="编辑条件公式" value={predicate.value}
      onChange={event => setPredicate({ type: "formula", value: event.target.value })} /></label>}
    {predicate.type === "colorScale" || predicate.type === "dataBar" || predicate.type === "iconSet"
      ? <VisualFields predicate={predicate} change={setPredicate}/> : <>
      <div className="ss-cf-line">
        <label><input type="checkbox" checked={!!fill} onChange={e => setFill(e.target.checked ? "#fff1f0" : null)}/>填充色</label>
        <input type="color" aria-label="规则填充色" value={fill ?? "#fff1f0"} onChange={e => setFill(e.target.value)}/>
        <label><input type="checkbox" checked={!!font.color} onChange={e => setFont({ ...font, color: e.target.checked ? "#f53f3f" : null })}/>文字色</label>
        <input type="color" aria-label="规则文字色" value={font.color ?? "#f53f3f"} onChange={e => setFont({ ...font, color: e.target.value })}/>
      </div>
      <div className="ss-cf-line">
        {([["bold", "粗体"], ["italic", "斜体"], ["underline", "下划线"]] as const).map(([key, label]) =>
          <label key={key}><input type="checkbox" checked={font[key]} onChange={e => setFont({ ...font, [key]: e.target.checked })}/>{label}</label>)}
      </div>
      <label><input type="checkbox" checked={stop} onChange={e => setStop(e.target.checked)}/>条件成立时停止后续规则</label>
    </>}
    {(invalid || error) && <div role="alert">{invalid || error}</div>}
    <div className="ss-cf-line ss-cf-actions">
      <button type="button" disabled={disabled || busy || !!invalid} onClick={() => void submit(true)}>另存为新规则</button>
      <button type="button" className="primary" disabled={disabled || busy || !!invalid} onClick={() => void submit(false)}>保存规则</button>
    </div>
  </div>;
}

export function ConditionalRuleManager(props: ConditionalManagerProps) {
  const { rules, areas, save, remove, disabled, canDelete } = props;
  const [selectedOnly, setSelectedOnly] = useState(false);
  const [editing, setEditing] = useState<ConditionalFormatRule>();
  if (editing) return <RuleEdit source={editing} context={props} done={() => setEditing(undefined)} />;
  const entries = rules.map((rule, i) => ({ rule, i })).filter(({ rule }) =>
    !selectedOnly || areas.some(area => spreadsheetAreasOverlap([area, rule.range])));
  return <div className="ss-cf-manager">
    <div className="ss-cf-line">
      <label><input type="checkbox" checked={selectedOnly} onChange={e => setSelectedOnly(e.target.checked)} />仅看当前选区</label>
      <span>优先级从高到低</span>
    </div>
    {!entries.length && <p>{selectedOnly ? "当前选区没有条件格式规则" : "当前工作表没有条件格式规则"}</p>}
    <div role="list" aria-label="现有规则">
      {entries.map(({ rule, i }, visibleIndex) => <div key={rule.id} role="listitem" className="ss-cf-item">
        <div className="ss-cf-line">
          <span>{i+1}</span><Sample rule={rule} />
          <div className="ss-cf-desc"><b title={conditionalLabel(rule)}>{conditionalLabel(rule)}</b>
            <small>{rangeRef(rule.range)}{rule.stopIfTrue ? " · 成立后停止" : ""}</small></div>
        </div>
        <div className="ss-cf-line ss-cf-actions">
          <button type="button" disabled={disabled || !visibleIndex} onClick={() => void save(rule, entries[visibleIndex - 1].i)}>上移</button>
          <button type="button" disabled={disabled || visibleIndex === entries.length - 1} onClick={() => void save(rule, entries[visibleIndex + 1].i)}>下移</button>
          <button type="button" disabled={disabled} onClick={() => setEditing(rule)}>编辑</button>
          <button type="button" disabled={!canDelete} onClick={() => remove(rule.id)}>删除</button>
        </div>
      </div>)}
    </div>
  </div>;
}
