import type { RowInputPolicy } from "../api.js";
import { inputLetters } from "./rowInputs.js";

export function inputDraft(policy?: RowInputPolicy) {
  return { limited: !!policy && !policy.allColumns, text: inputLetters(policy?.columns ?? []), paused: !!policy?.paused };
}
type Draft = ReturnType<typeof inputDraft>;

export function RowInputFields({ draft, change, invalid, busy, editing }: {
  draft: Draft; change(value: Draft): void; invalid: boolean; busy: boolean; editing: boolean;
}) {
  return <fieldset className="ss-privacy__inputs" disabled={busy}>
    <legend>填写范围</legend>
    <label><input type="checkbox" checked={draft.limited}
      onChange={e => change({ ...draft, limited: e.target.checked })} />仅允许填写指定列</label>
    {draft.limited && <>
      <input type="text" aria-label="可填写列" autoComplete="off" spellCheck={false} placeholder="例如 B:C, F"
        aria-invalid={invalid} value={draft.text} onChange={e => change({ ...draft, text: e.target.value })} />
      {invalid && <p role="alert">请输入表内列名，如 B:C, F。列范围必须从左到右，不能重叠。</p>}
      <p>本人行的其他列只读，可保护工号和合计公式。新增列默认只读。</p>
    </>}
    {editing && <>
      <label><input type="checkbox" checked={draft.paused}
        onChange={e => change({ ...draft, paused: e.target.checked })} />暂停填写</label>
      <p>{draft.paused ? "所有协作者暂停写入，仍可查看原本可见的内容。取消勾选可恢复填写。" :
        draft.limited ? "成员只能在有权填写的行内编辑指定列。" : "不限制列时，成员可编辑本人行的所有未保护列。"}</p>
      <p>工作表和区域保护仍然生效，文件所有者可随时修改。</p>
    </>}
  </fieldset>;
}
