import { useLayoutEffect, useRef } from "react";
import type { DataValidationRule, DateSystem, GridRange } from "@open-office/schema/artifact";
import { describeValidationRule, getOptionTagStyle } from "./spreadsheetValidation.js";

export interface ValidationRulesDialogProps {
  rules: readonly DataValidationRule[];
  system: DateSystem;
  busy: boolean;
  canEdit?: (range: GridRange) => boolean;
  onSelectRange: (range: GridRange) => void;
  onEditRule: (ruleId: string) => void;
  onDeleteRule: (ruleId: string) => void;
  onCreateRule: () => void;
  onClearAllRules: () => void;
  onClose: () => void;
}

export function ValidationRulesDialog({
  rules,
  system,
  busy,
  canEdit,
  onSelectRange,
  onEditRule,
  onDeleteRule,
  onCreateRule,
  onClearAllRules,
  onClose,
}: ValidationRulesDialogProps) {
  const node = useRef<HTMLDialogElement>(null);

  useLayoutEffect(() => {
    const el = node.current!;
    el.showModal();
    return () => el.close();
  }, []);

  const hasEditableRules = rules.some((rule) => !canEdit || canEdit(rule.range));

  return (
    <dialog
      ref={node}
      aria-label="管理数据验证规则"
      className="ss-validation ss-validation--manager"
      onCancel={(e) => {
        e.preventDefault();
        if (!busy) onClose();
      }}
      onKeyDown={(e) => e.stopPropagation()}
    >
      <div className="ss-validation__manager-body">
        <header>
          <div className="ss-validation__manager-title">
            <strong>管理验证规则</strong>
            <span className="ss-validation__count">{rules.length} 条</span>
          </div>
          <button type="button" disabled={busy} aria-label="关闭验证规则管理" onClick={onClose}>
            ×
          </button>
        </header>

        {rules.length === 0 ? (
          <div className="ss-validation__empty">
            <p>当前工作表暂无数据验证规则</p>
            <button type="button" className="ss-validation__primary" disabled={busy} onClick={onCreateRule}>
              ＋ 新建规则
            </button>
          </div>
        ) : (
          <ul className="ss-validation__rule-list" aria-label="当前工作表数据验证规则">
            {rules.map((rule) => {
              const info = describeValidationRule(rule, system);
              const editable = !canEdit || canEdit(rule.range);
              const colorPreview = rule.optionColors
                ? Object.entries(rule.optionColors).slice(0, 4)
                : [];
              return (
                <li key={rule.id} className="ss-validation__rule-item">
                  <div className="ss-validation__rule-meta">
                    <div className="ss-validation__rule-top">
                      <button
                        type="button"
                        className="ss-validation__range-badge"
                        title={`定位到选区 ${info.rangeText}`}
                        onClick={() => onSelectRange(rule.range)}
                      >
                        {info.rangeText}
                      </button>
                      <strong className="ss-validation__rule-kind">{info.title}</strong>
                      <span
                        className={`ss-validation__mode-pill${rule.warningOnly ? " is-warning" : " is-reject"}`}
                      >
                        {info.modeLabel}
                      </span>
                    </div>
                    <div className="ss-validation__rule-summary" title={info.summary}>
                      {info.summary}
                    </div>
                    {colorPreview.length > 0 && (
                      <div className="ss-validation__rule-pills">
                        {colorPreview.map(([label, rawColor]) => {
                          const style = getOptionTagStyle(rawColor);
                          if (!style) return null;
                          return (
                            <span
                              key={label}
                              className="ss-validation__pill"
                              style={{ backgroundColor: style.bg, color: style.fg, borderColor: style.border }}
                            >
                              {label}
                            </span>
                          );
                        })}
                      </div>
                    )}
                  </div>
                  <div className="ss-validation__rule-ops">
                    <button
                      type="button"
                      disabled={busy || !editable}
                      aria-label={`编辑规则 ${info.rangeText}`}
                      onClick={() => onEditRule(rule.id)}
                    >
                      编辑
                    </button>
                    <button
                      type="button"
                      className="ss-validation__danger-text"
                      disabled={busy || !editable}
                      aria-label={`删除规则 ${info.rangeText}`}
                      onClick={() => onDeleteRule(rule.id)}
                    >
                      删除
                    </button>
                  </div>
                </li>
              );
            })}
          </ul>
        )}

        <footer className="ss-validation__actions ss-validation__manager-footer">
          <button
            type="button"
            className="ss-validation__danger"
            disabled={busy || !hasEditableRules}
            onClick={onClearAllRules}
          >
            清除全部规则
          </button>
          <button type="button" disabled={busy} onClick={onClose}>
            关闭
          </button>
          <button type="button" className="ss-validation__primary" disabled={busy} onClick={onCreateRule}>
            ＋ 新建规则
          </button>
        </footer>
      </div>
    </dialog>
  );
}
