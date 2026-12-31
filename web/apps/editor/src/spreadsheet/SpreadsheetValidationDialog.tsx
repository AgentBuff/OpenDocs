import { useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import type {
  DateSystem,
  DataValidationKind,
  DataValidationRule,
  GridRange,
  SheetModel,
  SnapshotEnvelope,
  SpreadsheetNamedRange,
} from "@open-office/schema/artifact";
import type { SpreadsheetCalculatedValue } from "@open-office/schema/api";
import { spreadsheetValidationPreview } from "@open-office/artifact-engine";
import { visibleNames } from "./namedRanges.js";
import { cellRef, rangeRef } from "@open-office/spreadsheet-ui";
import {
  dateSerial,
  fieldsFor,
  getOptionTagStyle,
  linkedSource,
  listItems,
  names,
  operators,
  OPTION_TAG_PALETTE,
  parseValidationAreas,
  resolveListRangeOptions,
  twoBounds,
  validationKind,
  type ResolvedListRange,
  type ValidationFields,
} from "./spreadsheetValidation.js";

export interface ValidationDialogProps {
  system: DateSystem;
  rule?: DataValidationRule;
  areas: GridRange[];
  busy: boolean;
  save: (fields: ValidationFields, areasOverride?: GridRange[]) => Promise<boolean>;
  close: () => void;
  /** Pre-selects rule type when creating a new rule (e.g. `"list"` for Ribbon 下拉选项). */
  initialKind?: DataValidationKind["type"];
  /** Optional delete callback rendered when editing an existing rule. */
  onDelete?: (ruleId: string) => Promise<boolean> | void;
  /** Optional workbook sheets for live `listRange` option preview and color tag assignment. */
  sheets?: readonly SheetModel[];
  snapshot?: SnapshotEnvelope;
  namedRanges?: SpreadsheetNamedRange[];
  /** Active sheet id used for unqualified `listRange` references like `=D2:D20`. */
  activeSheetId?: string;
  /** Optional calculated formula values on the active sheet (`"row:col"` -> value). */
  computedValues?: ReadonlyMap<string, SpreadsheetCalculatedValue>;
}

function ColorTagRow({
  item,
  color,
  open,
  onToggle,
  onPick,
  onRemove,
  onRename,
}: {
  item: string;
  color?: string;
  open: boolean;
  onToggle: () => void;
  onPick: (swatch: string | undefined) => void;
  onRemove?: () => void;
  onRename?: (next: string) => void;
}) {
  const tag = getOptionTagStyle(color);
  return (
    <div className="ss-validation__option-row">
      <div className="ss-validation__option-main">
        <button
          type="button"
          className="ss-validation__swatch-trigger"
          aria-label={`设置 ${item} 的标签颜色`}
          aria-expanded={open}
          title="选择标签颜色"
          onClick={onToggle}
        >
          <span
            className="ss-validation__swatch-dot"
            style={tag ? { backgroundColor: tag.swatch, borderColor: tag.border } : undefined}
          />
        </button>
        {onRename ? (
          <input
            type="text"
            className="ss-validation__option-input"
            aria-label={`选项 ${item}`}
            defaultValue={item}
            style={tag ? { backgroundColor: tag.bg, color: tag.fg, borderColor: tag.border } : undefined}
            onBlur={({ currentTarget }) => {
              const name = currentTarget.value.trim();
              if (!name || name === item) currentTarget.value = item;
              else onRename(name);
            }}
            onKeyDown={event => {
              if (event.nativeEvent.isComposing) return;
              if (event.key === "Enter" || event.key === "Escape") {
                event.preventDefault();
                if (event.key === "Escape") event.currentTarget.value = item;
                event.currentTarget.blur();
              }
            }}
          />
        ) : (
          <span
            className={tag ? "ss-validation__pill" : "ss-validation__option-text"}
            style={tag ? { backgroundColor: tag.bg, color: tag.fg, borderColor: tag.border } : undefined}
          >
            {item}
          </span>
        )}
        {onRemove && (
          <button
            type="button"
            className="ss-validation__option-remove"
            aria-label={`删除选项 ${item}`}
            onClick={onRemove}
          >
            ×
          </button>
        )}
      </div>
      {open && (
        <div className="ss-validation__palette" role="group" aria-label={`${item} 颜色标签`}>
          <button
            type="button"
            className="ss-validation__palette-none"
            aria-label={`清除 ${item} 的颜色`}
            aria-pressed={!color}
            onClick={() => onPick(undefined)}
          >
            无
          </button>
          {OPTION_TAG_PALETTE.map((preset) => {
            const active = tag?.key === preset.key;
            return (
              <button
                key={preset.key}
                type="button"
                className="ss-validation__palette-chip"
                aria-label={`${item} 设为${preset.label}色`}
                aria-pressed={active}
                title={preset.label}
                style={{ backgroundColor: preset.bg, color: preset.fg, borderColor: active ? preset.swatch : preset.border }}
                onClick={() => onPick(preset.swatch)}
              >
                {preset.label}
              </button>
            );
          })}
          <label className="ss-validation__custom-color">自定义
            <input type="color" aria-label={`${item} 的颜色`} value={tag?.swatch ?? "#165dff"}
              onChange={event => onPick(event.target.value)} />
          </label>
        </div>
      )}
    </div>
  );
}

export function ValidationDialog({
  rule,
  areas,
  busy,
  save,
  close,
  system,
  initialKind,
  onDelete,
  sheets,
  snapshot,
  namedRanges,
  activeSheetId,
  computedValues,
}: ValidationDialogProps) {
  const node = useRef<HTMLDialogElement>(null);
  const initialRangeText = useMemo(() => areas.map(rangeRef).join(", "), [areas]);
  const [rangeText, setRangeText] = useState(initialRangeText);
  const [fields, setFields] = useState<ValidationFields>(() => {
    const base = fieldsFor(rule, system);
    if (!rule && initialKind) {
      return { ...base, type: initialKind };
    }
    return base;
  });
  const [draftOption, setDraftOption] = useState("");
  const [expandedColorItem, setExpandedColorItem] = useState<string | null>(null);
  const [deleting, setDeleting] = useState(false);
  const [error, notify] = useState("");

  const locked = busy || deleting;
  const { type, first, second } = fields;
  const update = (change: Partial<ValidationFields>) => {
    setFields((current) => ({ ...current, ...change }));
    notify("");
  };

  const isDropdown = type === "list" || type === "listRange";
  const date = type === "date";
  const pair = twoBounds(fields.operator);
  const length = type === "textLength";
  const manualItems = useMemo(() => (type === "list" ? listItems(first) : []), [type, first]);
  const sourceNames = useMemo(() => {
    if (!activeSheetId || !namedRanges?.length || !sheets) return [];
    const titles = new Map(sheets.map(sheet => [sheet.id, sheet.name]));
    const visible = visibleNames(namedRanges, activeSheetId);
    const other = namedRanges.filter(n => n.scopeSheetId && n.scopeSheetId !== activeSheetId);
    return [...visible, ...other].map(n => {
      const scope = n.scopeSheetId && titles.get(n.scopeSheetId);
      const prefix = scope && n.scopeSheetId !== activeSheetId ? "'" + scope.replaceAll("'", "''") + "'!" : "";
      return {
        value: "=" + prefix + n.name,
        label: n.name + " · " + (scope || "工作簿") + " · " + titles.get(n.sheetId) + "!" + rangeRef(n.range),
      };
    });
  }, [namedRanges, activeSheetId, sheets]);
  const draftAreas = useMemo(() => {
    if (rangeText.trim() === initialRangeText.trim()) return areas;
    try { return parseValidationAreas(rangeText); } catch { return []; }
  }, [areas, rangeText, initialRangeText]);
  const anchor = draftAreas[0];
  const linked = type === "listRange" && linkedSource(first);
  const reference = type === "listRange" ? first.trim() : "";
  const request = useMemo(() => {
    if (!reference || !snapshot || !activeSheetId || !anchor) return null;
    return { snapshot, activeSheetId, row: anchor.startRow, column: anchor.startColumn, reference };
  }, [reference, snapshot, activeSheetId, anchor?.startRow, anchor?.startColumn]);
  const [preview, setPreview] = useState<{ request: typeof request; result: ResolvedListRange }>();
  useEffect(() => {
    if (!request) return;
    let active = true;
    const timer = window.setTimeout(async () => {
      try {
        const result = await spreadsheetValidationPreview(
          request.snapshot, request.activeSheetId, request.row, request.column, request.reference,
        );
        if (active) setPreview({ request, result });
      } catch (error) {
        if (active) setPreview({ request, result: { options: [],
          error: typeof error === "string" ? error : "无法预览，请检查选项来源。",
        } });
      }
    }, 120);
    return () => { active = false; window.clearTimeout(timer); };
  }, [request]);
  const resolvedRange = useMemo(() => {
    if (snapshot) return request && preview?.request === request ? preview.result : null;
    if (!reference || !sheets?.length) return null;
    return resolveListRangeOptions(reference, sheets, activeSheetId, computedValues);
  }, [snapshot, request, preview, reference, sheets, activeSheetId, computedValues]);
  const pending = !!request && !resolvedRange;
  const blocked = pending || !!resolvedRange?.error || (linked && draftAreas.length > 1);

  const start = system === "excel1904" ? "1904-01-01" : "1900-01-01";
  const serialMode = date && ((first && dateSerial(first) == null) || (second && dateSerial(second) == null));

  useLayoutEffect(() => {
    const el = node.current!;
    el.showModal();
    return () => el.close();
  }, []);

  const setOptionColor = (item: string, swatch: string | undefined) => {
    const next = { ...(fields.optionColors ?? {}) };
    if (swatch) next[item] = swatch;
    else delete next[item];
    update({ optionColors: Object.keys(next).length ? next : undefined });
    setExpandedColorItem(null);
  };

  const addDraftOption = () => {
    const additions = listItems(draftOption);
    if (!additions.length) return;
    const merged = [...new Set([...manualItems, ...additions])];
    update({ first: merged.join("\n") });
    setDraftOption("");
  };

  const renameManualOption = (oldItem: string, nextValue: string) => {
    const trimmed = nextValue.trim();
    const updated = manualItems.map((entry) => (entry === oldItem ? nextValue : entry));
    const nextColors = fields.optionColors ? { ...fields.optionColors } : undefined;
    if (nextColors && Object.hasOwn(nextColors, oldItem)) {
      const saved = nextColors[oldItem];
      delete nextColors[oldItem];
      if (trimmed) nextColors[trimmed] = saved!;
    }
    update({
      first: updated.join("\n"),
      optionColors: nextColors && Object.keys(nextColors).length ? nextColors : undefined,
    });
  };

  const removeManualOption = (target: string) => {
    const remaining = manualItems.filter((entry) => entry !== target);
    const nextColors = fields.optionColors ? { ...fields.optionColors } : undefined;
    if (nextColors && Object.hasOwn(nextColors, target)) {
      delete nextColors[target];
    }
    update({
      first: remaining.join("\n"),
      optionColors: nextColors && Object.keys(nextColors).length ? nextColors : undefined,
    });
    if (expandedColorItem === target) setExpandedColorItem(null);
  };

  const switchListMode = (nextMode: "list" | "listRange") => {
    if (type === nextMode) return;
    update({ type: nextMode, first: "", second: "" });
    setExpandedColorItem(null);
  };

  const handleDelete = async () => {
    if (!rule || !onDelete || locked) return;
    setDeleting(true);
    try {
      const result = await onDelete(rule.id);
      if (result !== false) close();
    } catch (e) {
      notify(e instanceof Error ? e.message : "删除失败");
    } finally {
      setDeleting(false);
    }
  };

  return (
    <dialog
      ref={node}
      aria-label="数据验证"
      className="ss-validation ss-validation--rules"
      onCancel={(e) => {
        e.preventDefault();
        if (!locked) close();
      }}
      onKeyDown={(e) => e.stopPropagation()}
    >
      <form
        onSubmit={async (event) => {
          event.preventDefault();
          if (locked || blocked) return;
          try {
            const parsedAreas = rangeText.trim() === initialRangeText.trim()
              ? areas
              : parseValidationAreas(rangeText);
            validationKind(fields, system);
            if (await save(fields, parsedAreas)) close();
            else notify("未保存规则，请核对工作表版本和可编辑范围。");
          } catch (e) {
            notify(e instanceof Error ? e.message : "保存失败");
          }
        }}
      >
        <header>
          <strong>{rule ? "编辑数据验证" : initialKind === "list" ? "下拉选项" : "数据验证"}</strong>
          <button type="button" disabled={locked} aria-label="关闭数据验证" onClick={close}>
            ×
          </button>
        </header>

        <label>
          应用范围
          <input
            type="text"
            value={rangeText}
            disabled={locked}
            placeholder="例如 B2:B20"
            onChange={(e) => {
              setRangeText(e.target.value);
              notify("");
            }}
          />
        </label>

        <label>
          验证规则
          <select
            value={type}
            disabled={locked}
            onChange={(e) => {
              const nextType = e.target.value as ValidationFields["type"];
              setExpandedColorItem(null);
              update({
                type: nextType,
                first: "",
                second: "",
                multiple: nextType === "list" || nextType === "listRange" ? fields.multiple : false,
                operator: undefined,
                optionColors: nextType === "list" || nextType === "listRange" ? fields.optionColors : undefined,
              });
            }}
          >
            {Object.entries(names).map(([key, label]) => (
              <option key={key} value={key}>
                {label}
              </option>
            ))}
          </select>
        </label>

        {isDropdown && (
          <div className="ss-validation__segmented" role="group" aria-label="下拉选项来源">
            <button
              type="button"
              disabled={locked}
              aria-pressed={type === "list"}
              onClick={() => switchListMode("list")}
            >
              手动输入
            </button>
            <button
              type="button"
              disabled={locked}
              aria-pressed={type === "listRange"}
              onClick={() => switchListMode("listRange")}
            >
              引用单元格区域
            </button>
          </div>
        )}

        {type === "list" ? (
          <div className="ss-validation__list-editor">
            <label>
              下拉选项
              <textarea
                autoFocus
                rows={3}
                disabled={locked}
                value={first}
                onChange={(e) => update({ first: e.target.value })}
                placeholder="每行一个选项，或用逗号、分号批量粘贴"
              />
            </label>
            <div className="ss-validation__quick-add">
              <input
                type="text"
                disabled={locked}
                aria-label="新增下拉选项"
                value={draftOption}
                placeholder="输入新选项（支持逗号分隔）"
                onChange={(e) => setDraftOption(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === "Enter") {
                    e.preventDefault();
                    addDraftOption();
                  }
                }}
              />
              <button type="button" disabled={locked || !draftOption.trim()} onClick={addDraftOption}>
                ＋ 添加选项
              </button>
            </div>
            {manualItems.length > 0 && (
              <div className="ss-validation__option-list" aria-label="选项颜色与顺序">
                <div className="ss-validation__hint">选项标签颜色（共 {manualItems.length} 项{manualItems.length > 512 && "，显示前 512 项"}，点击色点设置）</div>
                <div className="ss-validation__option-scroll">
                  {manualItems.slice(0, 512).map((item) => (
                    <ColorTagRow
                      key={item}
                      item={item}
                      color={Object.hasOwn(fields.optionColors ?? {}, item) ? fields.optionColors?.[item] : undefined}
                      open={expandedColorItem === item}
                      onToggle={() => setExpandedColorItem((curr) => (curr === item ? null : item))}
                      onPick={(swatch) => setOptionColor(item, swatch)}
                      onRename={(next) => renameManualOption(item, next)}
                      onRemove={() => removeManualOption(item)}
                    />
                  ))}
                </div>
              </div>
            )}
          </div>
        ) : type === "listRange" ? (
          <div className="ss-validation__list-editor">
            <div className="ss-validation__source">
              <select
                aria-label="选择命名区域"
                disabled={locked || !sourceNames.length}
                value={sourceNames.find(n => n.value === first)?.value ?? ""}
                onChange={event => update({ first: event.target.value })}
              >
                <option value="" disabled>{sourceNames.length ? "选择命名区域" : "可在名称管理器中定义区域"}</option>
                {sourceNames.map(n => <option key={n.value} value={n.value}>{n.label}</option>)}
              </select>
              <button type="button" disabled={locked || !anchor?.startColumn}
                title="按左侧单元格的值查找同名区域"
                onClick={() => {
                  if (anchor?.startColumn) update({
                    first: "=INDIRECT(" + (anchor.endColumn === anchor.startColumn ? "$" : "") +
                      cellRef(anchor.startRow, anchor.startColumn - 1) + ")",
                  });
                }}>
                按左列联动
              </button>
            </div>
            <label>
              选项来源区域
              <input
                autoFocus
                disabled={locked}
                value={first}
                placeholder="例如 =D2:D20 或 Sheet2!A2:A10"
                onChange={(e) => update({ first: e.target.value })}
              />
            </label>
            {linked && <span className="ss-validation__hint">
              {draftAreas.length > 1 ? "联动需一次设置一个连续区域。" :
                "先为每个上级选项创建同名区域，例如“华东”。下方预览应用范围的首格。"}
            </span>}
            {pending ? <span className="ss-validation__hint">正在读取选项…</span> : resolvedRange ? (
              resolvedRange.error ? (
                <span className="ss-validation__hint ss-validation__hint--warn">{resolvedRange.error}</span>
              ) : (
                <>
                  <span className="ss-validation__hint">
                    {resolvedRange.sheetName
                      ? `已从「${resolvedRange.sheetName}」解析 ${resolvedRange.options.length} 个去重选项（源数据变更时自动同步）`
                      : "请填写上级单元格，并确认有对应的命名区域。"}
                  </span>
                  {resolvedRange.options.length > 0 && (
                    <div className="ss-validation__option-list" aria-label="引用选项颜色">
                      <div className="ss-validation__option-scroll">
                        {resolvedRange.options.slice(0, 64).map((item) => (
                          <ColorTagRow
                            key={item}
                            item={item}
                            color={
                              Object.hasOwn(fields.optionColors ?? {}, item)
                                ? fields.optionColors?.[item]
                                : undefined
                            }
                            open={expandedColorItem === item}
                            onToggle={() => setExpandedColorItem((curr) => (curr === item ? null : item))}
                            onPick={(swatch) => setOptionColor(item, swatch)}
                          />
                        ))}
                      </div>
                    </div>
                  )}
                </>
              )
            ) : (
              <span className="ss-validation__hint">引用当前工作簿中的单元格，打开下拉框时自动读取最新选项。</span>
            )}
          </div>
        ) : type === "unique" ? (
          <p className="ss-validation__hint">
            检查应用范围内的重复值，录入或粘贴重复项时自动拦截。文本忽略首尾空白与英文大小写，保留前导零。
          </p>
        ) : type === "customFormula" ? (
          <label>
            验证公式
            <input
              autoFocus
              disabled={locked}
              value={first}
              placeholder="=A1>0"
              onChange={(e) => update({ first: e.target.value })}
            />
          </label>
        ) : (
          <>
            <label>
              比较条件
              <select
                disabled={locked}
                value={fields.operator ?? "between"}
                onChange={(e) => update({ operator: e.target.value as ValidationFields["operator"] })}
              >
                {Object.entries(operators).map(([key, label]) => (
                  <option key={key} value={key}>
                    {label}
                  </option>
                ))}
              </select>
            </label>
            <div className="ss-validation__bounds">
              <label>
                {pair ? (date ? "开始日期" : length ? "最小长度" : "最小值") : date ? "目标日期" : length ? "目标长度" : "比较值"}
                <input
                  disabled={locked}
                  type={date && !serialMode ? "date" : "text"}
                  min={date ? start : undefined}
                  max={date ? "9999-12-31" : undefined}
                  value={first}
                  onChange={(e) => update({ first: e.target.value })}
                />
              </label>
              {pair && (
                <label>
                  {date ? "结束日期" : length ? "最大长度" : "最大值"}
                  <input
                    disabled={locked}
                    type={date && !serialMode ? "date" : "text"}
                    min={date ? start : undefined}
                    max={date ? "9999-12-31" : undefined}
                    value={second}
                    onChange={(e) => update({ second: e.target.value })}
                  />
                </label>
              )}
            </div>
          </>
        )}

        <div className="ss-validation__bounds">
          {isDropdown && (
            <label className="ss-validation__check">
              <input
                type="checkbox"
                disabled={locked}
                checked={!!fields.multiple}
                onChange={(e) => update({ multiple: e.target.checked })}
              />
              允许多选
            </label>
          )}
          <label className="ss-validation__check">
            <input
              type="checkbox"
              disabled={locked}
              checked={fields.allowBlank}
              onChange={(e) => update({ allowBlank: e.target.checked })}
            />
            允许空白
          </label>
        </div>

        <div className="ss-validation__fail-mode" role="radiogroup" aria-label="验证失败时">
          <span className="ss-validation__hint">验证失败时</span>
          <div className="ss-validation__bounds">
            <label className="ss-validation__check">
              <input
                type="radio"
                name="ss-dv-fail-mode"
                disabled={locked}
                checked={!fields.warningOnly}
                onChange={() => update({ warningOnly: false })}
              />
              拒绝输入
            </label>
            <label className="ss-validation__check">
              <input
                type="radio"
                name="ss-dv-fail-mode"
                disabled={locked}
                checked={!!fields.warningOnly}
                onChange={() => update({ warningOnly: true })}
              />
              仅警告（允许保存不符合规则的值）
            </label>
          </div>
        </div>

        <label>
          错误提示
          <input
            disabled={locked}
            value={fields.errorMessage}
            placeholder="输入不符合规则时显示"
            onChange={(e) => update({ errorMessage: e.target.value })}
          />
        </label>

        {error && <p role="alert">{error}</p>}

        <div className="ss-validation__actions">
          {rule && onDelete && (
            <button
              type="button"
              className="ss-validation__danger"
              disabled={locked}
              onClick={handleDelete}
            >
              删除规则
            </button>
          )}
          <button type="button" disabled={locked} onClick={close}>
            取消
          </button>
          <button type="submit" disabled={locked || blocked}>
            {rule ? "保存修改" : "应用验证"}
          </button>
        </div>
      </form>
    </dialog>
  );
}
