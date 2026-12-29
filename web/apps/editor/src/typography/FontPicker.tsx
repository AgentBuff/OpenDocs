import { useEffect, useId, useMemo, useRef, useState } from "react";
import { Icon, Popover } from "@open-office/ui";
import { FONT_ASSETS, loadFont, type FontAsset } from "./font-loading.js";
import { displayFontLabel, FONT_LABELS as labels, fontValue } from "./fonts.js";
import "./font-picker.css";

function scriptLabel(font: FontAsset): string {
  if (font.subsets.some(subset => subset.includes('chinese'))) return '中文';
  for (const [subset, label] of [['japanese', '日文'], ['korean', '韩文'], ['arabic', '阿拉伯文'], ['hebrew', '希伯来文'], ['devanagari', '天城文'], ['thai', '泰文']] as const) {
    if (font.subsets.includes(subset)) return label;
  }
  return '西文';
}

function FontPreview({ font, selected, onPick }: { font: FontAsset; selected: boolean; onPick: () => void }) {
  const ref = useRef<HTMLButtonElement>(null);
  const [failed, setFailed] = useState(false);
  useEffect(() => {
    const node = ref.current;
    if (!node) return;
    const observer = new IntersectionObserver(entries => {
      if (!entries.some(entry => entry.isIntersecting)) return;
      observer.disconnect();
      void loadFont(font.family, labels[font.id] ?? font.family).catch(() => setFailed(true));
    });
    observer.observe(node);
    return () => observer.disconnect();
  }, [font]);
  return <button ref={ref} type="button" data-font-preview="" role="option" aria-label={labels[font.id] ?? font.family} aria-selected={selected} className="oo-font-option" style={{ fontFamily: fontValue(font) }} onClick={onPick}>
    <span>{labels[font.id] ?? font.family}</span><small aria-hidden="true">{failed ? "加载失败 · 点击重试" : scriptLabel(font)}</small>
  </button>;
}

export function FontPicker({ name = "字体", western = false, mixed = false, value, disabled, onChange, onLoadingChange, captureChange, className = "", popupClassName = "" }: { name?: string; western?: boolean; mixed?: boolean; value: string; disabled?: boolean; onChange: (value: string) => void; onLoadingChange?: (loading: boolean) => void; captureChange?: () => (value: string) => void; className?: string; popupClassName?: string }) {
  const listId = useId();
  const capturedChange = useRef<((value: string) => void) | null>(null);
  const [open, setOpen] = useState(false);
  const [query, setQuery] = useState("");
  const [error, setError] = useState("");
  const [loading, setLoading] = useState(false);
  // A large font may still be downloading when focus moves to another
  // setting. Release the overlay without cancelling the captured selection.
  useEffect(() => {
    if (!open || !loading || !onLoadingChange) return;
    const moved = (event: FocusEvent) => {
      const picker = document.getElementById(listId)?.closest(".oo-font-picker");
      if (event.target instanceof HTMLElement && !picker?.contains(event.target) &&
          event.target.matches("input, textarea, select, button")) setOpen(false);
    };
    document.addEventListener("focusin", moved);
    return () => document.removeEventListener("focusin", moved);
  }, [open,loading,listId,onLoadingChange]);
  const primary = value.split(',')[0]?.trim().replace(/^['"]|['"]$/g, '');
  const label = mixed ? "多种字体" : western && !value ? "使用中文字体" : displayFontLabel(value);
  const presets = (western ? ["使用中文字体","Arial"] : ["默认字体"]).filter(text => text.toLowerCase().includes(query.trim().toLowerCase()));
  const chooseDefault = (family: string) => {
    (capturedChange.current ?? onChange)(family);
    setOpen(false);
  };
  const options = useMemo(() => FONT_ASSETS.filter(font => `${font.family} ${labels[font.id] ?? ''} ${font.category}`.toLowerCase().includes(query.toLowerCase())), [query]);
  const groups = useMemo(() => [
    { label: '中文与东亚文字', fonts: options.filter(font => font.subsets.some(s => s.includes('chinese') || s === 'japanese' || s === 'korean')) },
    { label: '西文与其他文字', fonts: options.filter(font => !font.subsets.some(s => s.includes('chinese') || s === 'japanese' || s === 'korean') && font.category !== 'monospace') },
    { label: '等宽', fonts: options.filter(font => font.category === 'monospace') },
  ], [options]);
  const moveFocus = (event: React.KeyboardEvent<HTMLElement>) => {
    if (!['ArrowDown', 'ArrowUp', 'Home', 'End'].includes(event.key)) return;
    if (event.target instanceof HTMLInputElement && ['Home', 'End'].includes(event.key)) return;
    const items = Array.from(document.getElementById(listId)?.querySelectorAll<HTMLButtonElement>('[role="option"]') ?? []);
    if (!items.length) return;
    event.preventDefault();
    const index = items.indexOf(document.activeElement as HTMLButtonElement);
    const next = event.key === 'Home' ? 0 : event.key === 'End' ? items.length - 1 : event.key === 'ArrowDown' ? (index + 1) % items.length : (index < 0 ? items.length - 1 : (index - 1 + items.length) % items.length);
    items[next]?.focus();
  };
  const pick = async (font: FontAsset) => {
    // Choosing an option commits the intent; closing the list during loading
    // must not retarget it to a later caret or clear its captured text range.
    const applyChange = capturedChange.current ?? onChange;
    setLoading(true); onLoadingChange?.(true); setError("");
    try {
      const sample = font.subsets.some(s => s.includes('chinese')) ? '字体中文' : font.subsets.includes('japanese') ? '日本語' : font.subsets.includes('korean') ? '한국어' : font.subsets.includes('arabic') ? 'العربية' : font.subsets.includes('devanagari') ? 'नमस्ते' : font.subsets.includes('thai') ? 'ภาษาไทย' : font.subsets.includes('hebrew') ? 'שלום' : 'BESbswy';
      await loadFont(font.family, sample);
      applyChange(fontValue(font)); setOpen(false);
    } catch { setError(`无法加载 ${labels[font.id] ?? font.family}，请重试。`); }
    finally { setLoading(false); onLoadingChange?.(false); }
  };
  return <Popover open={open} onOpenChange={next => {
    if (next) { capturedChange.current = captureChange?.() ?? null; setQuery(''); setError(''); }
    else capturedChange.current = null;
    setOpen(next);
  }} popupClassName={`oo-font-popup ${popupClassName}`} content={<div className="oo-font-picker" onKeyDown={moveFocus}>
    <input aria-label="搜索字体" placeholder="搜索字体" value={query} onChange={event => setQuery(event.target.value)} />
    <div id={listId} role="listbox" aria-label={name} aria-busy={loading}>
      <div role={western ? "group" : undefined} aria-label={western ? "西文字体设置" : undefined}>
        {presets.map(text =>
          <button type="button" key={text} role="option" aria-label={text} disabled={loading} aria-selected={label === text} className="oo-font-option" onClick={() => chooseDefault(text === "Arial" ? "Arial, sans-serif" : "")}>
            <span>{text}</span><small aria-hidden="true">{text === "使用中文字体" ? "跟随" : "系统"}</small>
          </button>)}
      </div>{groups.filter(group => group.fonts.length).map(group => <div key={group.label} role="group" aria-label={group.label}><div className="oo-font-group" aria-hidden="true">{group.label}</div>{group.fonts.map(font => <FontPreview key={font.id} font={font} selected={font.family === primary} onPick={() => { if (!loading) void pick(font); }} />)}</div>)}{!options.length && !presets.length && <p>没有匹配的字体</p>}</div>
    {(loading || error) && <p role="status">{error || '正在加载字体…'}</p>}
  </div>}><button type="button" role="combobox" aria-label={name} title={`${name}：${label}`} aria-expanded={open} aria-controls={open ? listId : undefined} disabled={disabled || loading} aria-busy={loading} className={`oo-font-trigger ${className}`} onMouseDown={event => event.preventDefault()}><span>{!open && onLoadingChange && loading ? "加载中…" : !open && error ? "加载失败，重试" : label}</span><Icon name="arrow-down" className="oo-font-trigger__arrow" /></button></Popover>;
}
