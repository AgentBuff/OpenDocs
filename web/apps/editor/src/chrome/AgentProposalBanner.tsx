import { Check, Sparkles } from "lucide-react";
import { useProposalReview, type CellDiff, type Literal, type ProposalReviewOptions } from "../hooks/useProposalReview.js";

function display(value: Literal | null) {
  return value === null ? "（空白）" : JSON.stringify(value);
}

function cellChange(diff: CellDiff) {
  if (diff.computed === undefined) return <bdi>{display(diff.after)}</bdi>;
  return <><bdi>{diff.after}</bdi>{"\n"}<strong>试算　<bdi>{display(diff.computed)}</bdi></strong>
    {diff.manual && <span>{"\n"}手动计算模式，保存后请重新计算</span>}</>;
}

export function AgentProposalBanner(props: ProposalReviewOptions) {
  const review = useProposalReview(props);
  if (!review) return null;
  const { active, count, busy, denied, warning, error, decide, dismiss } = review;
  const sheet = !denied && "sheetId" in active ? active : null;
  const spill = sheet?.spill ?? [];
  const recalculated = sheet?.recalculated ?? [];
  const effects = sheet?.formulaEffects ?? [];
  const batch = sheet && ("cells" in sheet || spill.length > 0 || recalculated.length > 0 || effects.length > 0)
    ? { sheetId: sheet.sheetId, sheetName: sheet.sheetName, cells: "cells" in sheet ? sheet.cells : [sheet] }
    : null;
  const text = !denied && "targetId" in active ? active : null;
  const topic = !denied && "nodeId" in active ? active : null;
  return <aside className="oo-agent-proposal-banner" aria-label={"Studio " + review.label + "修改预览"}
    onKeyDown={e => e.stopPropagation()}>
    <div className="oo-agent-proposal-banner__head">
      <span className="oo-agent-proposal-banner__badge"><Sparkles size={13}/>Studio</span>
      <strong className="oo-agent-proposal-banner__title">
        {denied || active.stale ? "修改提案" : batch ? <bdi>{batch.sheetName} · 修改 {batch.cells.length} 个单元格{spill.length > 0 && `，另溢出到 ${spill.length} 格`}</bdi>
          : "cell" in active ? <bdi>{active.sheetName} · {active.cell}</bdi>
          : "label" in active ? active.label : "children" in active ? `追加 ${active.children.length} 个子主题` : "修改主题名称"}
      </strong>
      {count > 1 && <span>共 {count} 项</span>}
    </div>
    {sheet?.sourceRanges?.length && <div className="oo-agent-proposal-banner__summary">本次只读来源
      {sheet.sourceRanges.map(source => <button key={JSON.stringify([source.sheetId, source.range])} type="button"
        className="btn btn--ghost btn--sm" disabled={busy || !!warning}
        onClick={() => props.locateCell?.(source.sheetId, source.range)}><bdi>{source.sheetName} · {source.range}</bdi></button>)}
    </div>}
    {(recalculated.length > 0 || effects.length > 0) && <div className="oo-agent-proposal-banner__summary">
      {effects.length > 0 && <div>另有 {effects.length} 个公式结果会变化，原公式保留。</div>}
      {recalculated.length > 0 && <div>已有数组的 {recalculated.length} 个结果会联动变化，数组公式保持不变。</div>}
      {sheet?.manualRecalculation && "手动计算模式，保存后请重新计算。"}
    </div>}
    {batch ? <div className="oo-agent-proposal-banner__diff oo-agent-cells">
      <table aria-label="逐格修改对照">
        <thead><tr><th scope="col">单元格</th><th scope="col">原值</th><th scope="col">改为</th></tr></thead>
        <tbody>{batch.cells.map(diff => <tr key={diff.cell}>
          <th scope="row"><button type="button" aria-label={"定位 " + diff.cell} disabled={busy || !!warning}
            onClick={() => props.locateCell?.(batch.sheetId, diff.cell)}>{diff.cell}</button></th>
          <td><bdi>{display(diff.before)}</bdi></td><td>{cellChange(diff)}</td>
        </tr>)}
        {spill.map(item => <tr key={item.cell}>
          <th scope="row"><button type="button" aria-label={"定位 " + item.cell} disabled={busy || !!warning}
            onClick={() => props.locateCell?.(batch.sheetId, item.cell)}>{item.cell}</button></th>
          <td>（空白）</td><td>由 {item.anchor} 溢出{"\n"}<strong>试算　<bdi>{display(item.computed)}</bdi></strong></td>
        </tr>)}
        {effects.map(item => <tr key={item.cell}>
          <th scope="row"><button type="button" aria-label={"定位 " + item.cell} disabled={busy || !!warning}
            onClick={() => props.locateCell?.(batch.sheetId, item.cell)}>{item.cell}</button></th>
          <td><bdi>{display(item.before)}</bdi></td>
          <td>公式重算　<bdi>{item.formula}</bdi>{"\n"}<strong>试算　<bdi>{display(item.computed)}</bdi></strong></td>
        </tr>)}
        {recalculated.map(item => <tr key={item.cell}>
          <th scope="row"><button type="button" aria-label={"定位 " + item.cell} disabled={busy || !!warning}
            onClick={() => props.locateCell?.(batch.sheetId, item.cell)}>{item.cell}</button></th>
          <td><bdi>{display(item.before)}</bdi></td>
          <td>{item.anchor} 数组重算{"\n"}<strong>试算　<bdi>{display(item.computed)}</bdi></strong></td>
        </tr>)}</tbody>
      </table>
    </div> : topic && "children" in topic ? <div className="oo-agent-proposal-banner__diff oo-agent-topics">
      <strong>父主题　<bdi>{topic.before || "（空白）"}</bdi></strong>
      {topic.expand && <span>（将展开）</span>}
      <ol>{topic.children.map(text => <li key={text}><bdi>{text}</bdi></li>)}</ol>
    </div> : !denied && "after" in active && <pre className="oo-agent-proposal-banner__diff">
      <bdi>{topic ? "原名" : text ? "原文" : "原值"}　{display(active.before)}</bdi>{"\n"}<span>改为　{"cell" in active ? cellChange(active) : <bdi>{display(active.after)}</bdi>}</span>
    </pre>}
    {(warning || error) && <p role="alert" className="oo-agent-proposal-banner__summary">{warning || error}</p>}
    <div className="oo-agent-proposal-banner__actions">
      {!denied && !batch && "cell" in active && props.locateCell && <button type="button" className="btn btn--ghost btn--sm"
        disabled={busy || !!warning} onClick={() => props.locateCell?.(active.sheetId, active.cell)}>定位单元格</button>}
      {text && <button type="button" className="btn btn--ghost btn--sm" disabled={busy || !!warning}
        onClick={() => props.textReview?.locate(text.targetId, text.range)}>定位原文</button>}
      {topic && <button type="button" className="btn btn--ghost btn--sm" disabled={busy || !!warning}
        onClick={() => props.locateTopic?.(topic.nodeId)}>定位主题</button>}
      <button type="button" className="btn btn--ghost btn--sm" disabled={busy}
        onClick={() => denied ? dismiss() : void decide("reject")}>{denied ? "关闭" : "拒绝"}</button>
      <button type="button" className="btn btn--primary btn--sm" disabled={review.disabled}
        onClick={() => void decide("accept")}><Check size={13}/>{busy ? "处理中…" : "确认并保存"}</button>
    </div>
  </aside>;
}
