import { useState } from "react";
import { parseInlineLink, type DocumentBookmark, type InlineLink } from "@open-office/schema/artifact";
import { Portal, Select } from "@open-office/ui";

export function InlineLinkDialog({
  initial,
  bookmarks,
  showTextInput = false,
  initialText = "",
  onApply,
  onClose,
}: {
  initial: InlineLink | null;
  bookmarks: DocumentBookmark[];
  showTextInput?: boolean;
  initialText?: string;
  onApply: (link: InlineLink | null, displayText?: string) => void;
  onClose: () => void;
}) {
  const [kind, setKind] = useState(initial?.type ?? "external");
  const [url, setUrl] = useState(initial?.type === "external" ? initial.url : "https://");
  const [targetId, setTargetId] = useState(initial?.type === "reference" ? initial.targetId : bookmarks[0]?.id ?? "");
  const [displayText, setDisplayText] = useState(initialText);
  const [error, setError] = useState("");

  const submit = () => {
    try {
      const normalizedUrl = url.trim();
      const link = parseInlineLink(
        kind === "external"
          ? { type: kind, url: normalizedUrl }
          : { type: kind, targetId },
      );
      onApply(link, showTextInput ? displayText.trim() : undefined);
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : "链接无效");
    }
  };

  return (
    <Portal>
      <div className="paragraph-settings__scrim" onMouseDown={(event) => { if (event.target === event.currentTarget) onClose(); }}>
        <section
          className="paragraph-settings"
          role="dialog"
          aria-label="文字超链接"
          aria-modal="true"
          onKeyDown={(event) => {
            if (event.defaultPrevented) return;
            if (event.key === "Escape") { event.stopPropagation(); onClose(); }
            if (event.key === "Enter" && event.target instanceof HTMLInputElement) { event.preventDefault(); submit(); }
          }}
        >
          <header className="paragraph-settings__header"><h2>文字超链接</h2></header>
          <div className="paragraph-settings__body">
            {showTextInput && (
              <label>
                显示文字
                <input
                  autoFocus
                  value={displayText}
                  placeholder="留空则直接显示链接地址"
                  onChange={(event) => setDisplayText(event.target.value)}
                />
              </label>
            )}
            <label>
              链接到
              <Select aria-label="链接到" value={kind} onChange={(event) => setKind(event.target.value as "external" | "reference")}>
                <option value="external">网址或邮箱</option>
                <option value="reference">文档书签</option>
              </Select>
            </label>
            {kind === "external" ? (
              <label>
                链接地址
                <input autoFocus={!showTextInput} value={url} onChange={(event) => setUrl(event.target.value)} />
              </label>
            ) : (
              <label>
                书签
                <Select aria-label="书签" value={targetId} onChange={(event) => setTargetId(event.target.value)}>
                  <option value="">请选择书签</option>
                  {bookmarks.map((item) => <option key={item.id} value={item.id}>{item.name}</option>)}
                </Select>
              </label>
            )}
            {error && <p role="alert">{error}</p>}
          </div>
          <footer className="paragraph-settings__footer">
            {!showTextInput && <button type="button" onClick={() => onApply(null)}>移除链接</button>}
            <button type="button" onClick={onClose}>取消</button>
            <button type="button" onClick={submit}>确定</button>
          </footer>
        </section>
      </div>
    </Portal>
  );
}

export function LinkBlockDialog({
  dialogTitle = "插入链接块",
  initialUrl,
  initialLabel = "",
  showLabelInput = false,
  urlPlaceholder = "https://example.com",
  presets,
  onApply,
  onClose,
}: {
  dialogTitle?: string;
  initialUrl: string;
  initialLabel?: string;
  showLabelInput?: boolean;
  urlPlaceholder?: string;
  presets?: ReadonlyArray<{ label: string; url: string }>;
  onApply: (url: string, label?: string) => void;
  onClose: () => void;
}) {
  const [url, setUrl] = useState(initialUrl || "https://");
  const [label, setLabel] = useState(initialLabel);
  const [error, setError] = useState("");

  const submit = () => {
    const trimmed = url.trim();
    if (!trimmed || trimmed === "https://" || trimmed === "http://") {
      setError("请输入有效的链接地址。");
      return;
    }
    const candidate = /^(https?:\/\/|mailto:|tel:)/i.test(trimmed) ? trimmed : `https://${trimmed}`;
    try {
      parseInlineLink({ type: "external", url: candidate });
      onApply(candidate, label.trim() || undefined);
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : "链接地址无效");
    }
  };

  return (
    <Portal>
      <div className="paragraph-settings__scrim" onMouseDown={(event) => { if (event.target === event.currentTarget) onClose(); }}>
        <section
          className="paragraph-settings"
          role="dialog"
          aria-label={dialogTitle}
          aria-modal="true"
          onKeyDown={(event) => {
            if (event.defaultPrevented) return;
            if (event.key === "Escape") { event.stopPropagation(); onClose(); }
            if (event.key === "Enter" && event.target instanceof HTMLInputElement) { event.preventDefault(); submit(); }
          }}
        >
          <header className="paragraph-settings__header"><h2>{dialogTitle}</h2></header>
          <div className="paragraph-settings__body">
            {showLabelInput && (
              <label>
                显示标题
                <input
                  type="text"
                  value={label}
                  placeholder="例如：产品演示视频"
                  onChange={(event) => setLabel(event.target.value)}
                />
              </label>
            )}
            <label>
              链接地址
              <input
                autoFocus
                type="url"
                value={url}
                placeholder={urlPlaceholder}
                onChange={(event) => { setUrl(event.target.value); setError(""); }}
              />
            </label>
            {presets && presets.length > 0 && (
              <div className="block-formula__presets" style={{ marginTop: 4 }}>
                {presets.map((preset) => (
                  <button
                    key={preset.label}
                    type="button"
                    className="block-formula__preset-btn"
                    onClick={() => {
                      setUrl(preset.url);
                      if (showLabelInput && (!label.trim() || label === initialLabel)) {
                        setLabel(preset.label);
                      }
                      setError("");
                    }}
                  >
                    {preset.label}
                  </button>
                ))}
              </div>
            )}
            {error && <p role="alert">{error}</p>}
          </div>
          <footer className="paragraph-settings__footer">
            <button type="button" onClick={onClose}>取消</button>
            <button type="button" onClick={submit}>确定</button>
          </footer>
        </section>
      </div>
    </Portal>
  );
}
