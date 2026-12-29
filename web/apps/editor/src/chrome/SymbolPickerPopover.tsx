import { useState } from "react";

interface SymbolPickerPopoverProps {
  onSelect: (text: string) => void;
  onClose: () => void;
}

const SYMBOL_GROUPS = [
  {
    id: "common",
    label: "常用符号",
    items: [
      "✓", "✗", "★", "☆", "→", "←", "↑", "↓", "⇒", "⇔",
      "•", "◆", "◇", "■", "□", "▲", "△", "§", "※", "¶",
      "©", "®", "™", "℃", "℉", "‰", "±", "×", "÷", "≠",
      "≤", "≥", "≈", "∞", "∑", "√", "π", "Δ", "Ω", "μ",
    ],
  },
  {
    id: "numbers",
    label: "序号",
    items: [
      "①", "②", "③", "④", "⑤", "⑥", "⑦", "⑧", "⑨", "⑩",
      "⑴", "⑵", "⑶", "⑷", "⑸", "Ⅰ", "Ⅱ", "Ⅲ", "Ⅳ", "Ⅴ",
      "Ⅵ", "Ⅶ", "Ⅷ", "Ⅸ", "Ⅹ", "一", "二", "三", "四", "五",
    ],
  },
  {
    id: "emoji",
    label: "效率图标",
    items: [
      "📌", "✅", "❌", "⚠️", "🔥", "💡", "🎯", "📅", "🚀", "📊",
      "📝", "🔍", "💬", "⭐", "🎉", "👏", "👍", "❤️", "🕒", "📎",
      "📁", "🔔", "🔒", "🔑", "✨", "⚡", "🎉", "🧭", "🛠️", "📈",
    ],
  },
] as const;

function datePresets(): Array<{ label: string; value: string }> {
  const now = new Date();
  const y = now.getFullYear();
  const m = now.getMonth() + 1;
  const d = now.getDate();
  const hh = String(now.getHours()).padStart(2, "0");
  const mm = String(now.getMinutes()).padStart(2, "0");
  const weekdays = ["星期日", "星期一", "星期二", "星期三", "星期四", "星期五", "星期六"];
  const iso = `${y}-${String(m).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
  return [
    { label: iso, value: iso },
    { label: `${y}年${m}月${d}日`, value: `${y}年${m}月${d}日` },
    { label: `${iso} ${hh}:${mm}`, value: `${iso} ${hh}:${mm}` },
    { label: weekdays[now.getDay()], value: weekdays[now.getDay()] },
  ];
}

export function SymbolPickerPopover({ onSelect, onClose }: SymbolPickerPopoverProps) {
  const [activeGroup, setActiveGroup] = useState<(typeof SYMBOL_GROUPS)[number]["id"]>("common");
  const group = SYMBOL_GROUPS.find((g) => g.id === activeGroup) ?? SYMBOL_GROUPS[0];
  const dates = datePresets();

  const pick = (value: string) => {
    onSelect(value);
    onClose();
  };

  return (
    <div className="symbol-picker" role="dialog" aria-label="插入符号与日期">
      <div className="symbol-picker__section">
        <div className="symbol-picker__title">快速插入日期</div>
        <div className="symbol-picker__dates">
          {dates.map((item) => (
            <button
              key={item.label}
              type="button"
              className="symbol-picker__date-btn"
              onMouseDown={(event) => event.preventDefault()}
              onClick={() => pick(item.value)}
            >
              {item.label}
            </button>
          ))}
        </div>
      </div>

      <div className="symbol-picker__tabs" role="tablist" aria-label="符号分类">
        {SYMBOL_GROUPS.map((g) => (
          <button
            key={g.id}
            type="button"
            role="tab"
            aria-selected={g.id === activeGroup}
            className={`symbol-picker__tab${g.id === activeGroup ? " is-active" : ""}`}
            onMouseDown={(event) => event.preventDefault()}
            onClick={() => setActiveGroup(g.id)}
          >
            {g.label}
          </button>
        ))}
      </div>

      <div className="symbol-picker__grid" role="grid" aria-label={group.label}>
        {group.items.map((item, idx) => (
          <button
            key={`${group.id}-${idx}`}
            type="button"
            className="symbol-picker__cell"
            onMouseDown={(event) => event.preventDefault()}
            onClick={() => pick(item)}
          >
            {item}
          </button>
        ))}
      </div>
    </div>
  );
}
