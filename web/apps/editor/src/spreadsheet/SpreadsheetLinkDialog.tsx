import { useEffect, useRef, useState } from "react";
import { validLinkTooltip, webLink, type GridRange } from "@open-office/schema/artifact";
import { parseRangeRef, rangeRef } from "@open-office/spreadsheet-ui";
import { blankLinkSource, commonLink, hasLink, linkCommands, type LinkTarget } from "./spreadsheetLinks.js";
import { rangeVisible } from "./SpreadsheetProtection.js";
import type { SpreadsheetPolicy } from "../api.js";
import { OnlineDocumentDialog } from "../OnlineDocumentDialog.js";
import type { useSpreadsheetSession } from "./useSpreadsheetSession.js";

function targetRange(address: string): GridRange | null {
  const ref = address.trim() || "A1";
  if (!/^\$?[a-z]{1,3}\$?[1-9]\d{0,6}(:\$?[a-z]{1,3}\$?[1-9]\d{0,6})?$/i.test(ref)) return null;
  const range = parseRangeRef(ref.replaceAll("$", ""));
  return range.endRow < 1_048_576 && range.endColumn < 16_384 ? range : null;
}

type Props = {
  id: string;
  session: ReturnType<typeof useSpreadsheetSession>;
  target: LinkTarget;
  policy?: SpreadsheetPolicy;
  close(): void;
};

async function applyLinks(session: Props["session"], target: LinkTarget, commands: ReturnType<typeof linkCommands>) {
  const live = session.offlineSession.readState().snapshot?.artifact;
  const sheet = live?.payload.kind === "spreadsheet" && live.payload.data.sheets.find(s => s.id === target.sheetId);
  if (!sheet) return "工作表不存在，请重新打开链接设置。";
  const { sources } = target;
  if (sources.length > 1) {
    if (live.revision !== target.revision) return "工作簿已发生变化，请关闭后重新确认选区。";
  } else {
    const [{ row, column, original }] = sources;
    const current = sheet.cells.find(c => c.row === row && c.column === column);
    if (JSON.stringify(current) !== JSON.stringify(original)) return "单元格已发生变化，请关闭后重新打开链接设置。";
  }
  if (!commands.length) return null;
  // Leave space for command IDs and envelope fields within the 8 MiB transaction body.
  if (new Blob([JSON.stringify(commands)]).size + commands.length * 64 + 4096 > 8 * 1024 * 1024) {
    return "链接地址与选区过大，请缩小选区后重试。";
  }
  const saved = await session.submit(commands, "local", { expectedSnapshot: live });
  return saved ? null : "链接未能保存，请检查单元格权限、数据验证和同步状态。";
}

function BatchLinkOptions({ target, skipBlanks, setSkipBlanks, busy, emptyText }: {
  target: LinkTarget; skipBlanks: boolean; setSkipBlanks(value: boolean): void; busy: boolean; emptyText: string;
}) {
  const total = target.sources.length;
  const blanks = target.sources.filter(blankLinkSource).length;
  const linked = target.sources.filter(hasLink).length;
  return (
    <div className="ss-link-batch">
      <strong>应用到 {skipBlanks ? total - blanks : total} 个单元格</strong>
      <small>保留原有文字、数值、公式和格式。{linked > 0 && `选区内已有 ${linked} 个链接，保存时会替换。`}
        {blanks > 0 && !skipBlanks && `空白格将显示${emptyText}。`}</small>
      {blanks > 0 && blanks < total && (
        <label><input type="checkbox" aria-label="跳过空白单元格" checked={skipBlanks} disabled={busy}
          onChange={event => setSkipBlanks(event.target.checked)} />跳过空白单元格（{blanks} 个）</label>
      )}
    </div>
  );
}

export function SpreadsheetLinkDialog(props: Props) {
  const { target, id, close, session } = props;
  const [skipBlanks, setSkipBlanks] = useState(false);
  if (!target.picker) return <CellLinkDialog {...props} />;
  const multi = target.sources.length > 1;
  const { original } = target.sources[0];
  return <OnlineDocumentDialog id={id} close={close} location={target.location}
    initialText={!multi && typeof original?.value === "string" ? original.value : ""}
    preserveValue={multi || Boolean(original?.formula) || (original?.value != null && typeof original.value !== "string")}
    preserveHint={multi ? busy => <BatchLinkOptions {...{ target, skipBlanks, setSkipBlanks, busy }} emptyText="“在线文档”" /> : undefined}
    insert={(href, text) => applyLinks(session, target, linkCommands(target, { href }, multi ? "在线文档" : text, skipBlanks))} />;
}

function CellLinkDialog({ session, target, policy, close }: Props) {
  const dialog = useRef<HTMLDialogElement>(null);
  const { sheetId, sources } = target;
  const multi = sources.length > 1;
  const { original } = sources[0];
  const common = commonLink(sources);
  const firstTip = original?.attrs.linkTooltip ?? "";
  const mixedTips = sources.some(s => (s.original?.attrs.linkTooltip ?? "") !== firstTip);
  const [tooltip, setTooltip] = useState<string | undefined>(mixedTips ? undefined : firstTip);
  const previous = common?.hyperlink;
  const priorTarget = common?.internalLink;
  const linked = sources.some(hasLink);
  const [skipBlanks, setSkipBlanks] = useState(false);
  const [internal, setInternal] = useState(Boolean(priorTarget));
  const [destination, setDestination] = useState(priorTarget?.sheetId ?? sheetId);
  const [ref, setRef] = useState(priorTarget ? rangeRef(priorTarget.range) : "");
  const sheets = session.model?.sheets ?? [];
  const destinationSheet = sheets.find(s => s.id === destination);
  const names = (session.model?.metadata.namedRanges ?? []).filter(named =>
    rangeVisible(policy, named.sheetId, named.range));
  const [binding, setBinding] = useState(priorTarget?.namedRange);
  const selectedName = names.findIndex(named => named.name === binding?.name && named.scopeSheetId === binding.scopeSheetId);
  const supportsInternal = session.availableCapabilities.has("spreadsheet.setCellInternalLink");
  const canLabel = !multi && !original?.formula && (original?.value == null || typeof original.value === "string");
  const initialText = canLabel ? String(original?.value ?? "") : "";
  const [text, setText] = useState(initialText);
  const [href, setHref] = useState(previous ?? "");
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");
  const heading = (multi ? "批量" : "") + (linked ? "编辑链接" : "插入链接");
  const url = webLink(href.trim());
  useEffect(() => {
    const node = dialog.current!;
    node.showModal();
    node.querySelector("input")?.focus();
    return () => node.close();
  }, []);
  const save = async (remove = false) => {
    if (busy) return;
    if (!remove && tooltip && !validLinkTooltip(tooltip)) {
      setError("链接提示须为 1 到 255 个字符的单行文字。");
      return;
    }
    if (!remove && !internal && !url) {
      setError("请输入完整的 HTTP 或 HTTPS 地址，请勿包含账号或密码。");
      return;
    }
    setBusy(true);
    setError("");
    try {
      const label = !remove && canLabel && text !== initialText ? text.trim() : "";
      let commands: ReturnType<typeof linkCommands>;
      if (!remove && internal) {
        const range = targetRange(ref);
        if (!range || !destinationSheet) {
          setError("请选择目标工作表，地址应为 A1 到 XFD1048576 内的单元格或区域。");
          return;
        }
        if (!rangeVisible(policy, destination, range)) {
          setError("目标区域包含不可查看的单元格。");
          return;
        }
        if (target.revision !== session.offlineSession.readState().snapshot?.artifact.revision) {
          setError("工作簿已发生变化，请重新打开链接设置并确认目标位置。");
          return;
        }
        const fallback = binding ? "查看区域" : destinationSheet.name + (ref.trim() ? "!" + rangeRef(range) : "");
        const nextText = label || (multi || (canLabel && !initialText.trim()) ? fallback : undefined);
        commands = linkCommands(target, { internal: { sheetId: destination, range, ...(binding ? { namedRange: binding } : {}) }, tooltip }, nextText, skipBlanks);
      } else {
        commands = linkCommands(target, remove ? null : { href: href.trim(), tooltip }, label || undefined, skipBlanks);
      }
      const reason = await applyLinks(session, target, commands);
      if (reason) setError(reason);
      else close();
    } catch {
      setError("未能保存链接，请重试。");
    } finally {
      setBusy(false);
    }
  };
  return (
    <dialog
      className="ss-link-dialog"
      ref={dialog}
      aria-label={heading}
      onKeyDown={(e) => e.stopPropagation()}
      onCancel={(e) => {
        e.preventDefault();
        if (!busy) close();
      }}
    >
      <form
        onSubmit={(e) => {
          e.preventDefault();
          void save();
        }}
      >
        <header>
          <h2>{heading}</h2>
          <span>{target.location}</span>
          <button type="button" aria-label="关闭链接设置" disabled={busy} onClick={close}>
            ×
          </button>
        </header>
        {(supportsInternal || priorTarget) && (
          <div className="ss-link-modes" role="group" aria-label="链接类型">
            <button type="button" aria-pressed={!internal} disabled={busy} onClick={() => { setInternal(false); setError(""); }}>网页</button>
            <button type="button" aria-pressed={internal} disabled={busy} onClick={() => { setInternal(true); setError(""); }}>单元格 / 工作表</button>
          </div>
        )}
        {internal ? (
          <>
            {names.length > 0 && <label>
              命名区域
              <select aria-label="命名区域" value={selectedName} disabled={busy} onChange={event => {
                const named = names[Number(event.target.value)];
                setBinding(named && { name: named.name, scopeSheetId: named.scopeSheetId });
                if (named) {
                  setDestination(named.sheetId);
                  setRef(rangeRef(named.range));
                }
                setError("");
              }}>
                <option value={-1}>手动指定地址</option>
                {names.map((named, index) => {
                  const scope = sheets.find(s => s.id === named.scopeSheetId)?.name ?? "工作簿";
                  const sheet = sheets.find(s => s.id === named.sheetId)?.name;
                  return <option key={index} value={index}>{named.name}（{scope}） · {sheet}!{rangeRef(named.range)}</option>;
                })}
              </select>
              <small>{binding ? "链接跟随名称和引用区域的更改。删除名称后保留最后的地址。" : "选择名称可跟随区域变化，手动输入则按地址跳转。"}</small>
            </label>}
            <label>
              目标工作表
              <select aria-label="目标工作表" value={destination} disabled={busy}
                onChange={e => { setBinding(undefined); setDestination(e.target.value); setError(""); }}>
                {sheets.map(sheet => <option key={sheet.id} value={sheet.id}>{sheet.name}</option>)}
              </select>
            </label>
            <label>
              单元格或区域
              <input type="text" aria-label="单元格或区域" value={ref} disabled={busy} maxLength={32}
                placeholder="例如 B3 或 B3:D8" onChange={e => { setBinding(undefined); setRef(e.target.value); setError(""); }} />
              <small>留空时跳转到工作表左上角 A1。</small>
            </label>
          </>
        ) : (
          <label>
            链接地址
            <input
              type="text"
              inputMode="url"
              maxLength={8192}
              placeholder="https://example.com"
              value={href}
              disabled={busy}
              onChange={(e) => {
                setHref(e.target.value);
                setError("");
              }}
            />
          </label>
        )}
        {multi ? (
          <BatchLinkOptions {...{ target, skipBlanks, setSkipBlanks, busy }} emptyText={internal ? binding ? "“查看区域”" : "工作表名称和地址" : "链接地址"} />
        ) : canLabel ? (
          <label>
            显示文字
            <input
              type="text"
              maxLength={32767}
              disabled={busy}
              value={text}
              placeholder={initialText || (internal ? binding ? "默认显示“查看区域”" : "默认使用工作表名和地址" : "默认使用链接地址")}
              onChange={(e) => setText(e.target.value)}
            />
          </label>
        ) : (
          <small>保留现有{original?.formula ? "公式和计算结果" : "单元格值"}，仅修改链接。</small>
        )}
        <label>
          链接提示
          <input type="text" maxLength={255} disabled={busy} value={tooltip ?? ""}
            placeholder={mixedTips && tooltip === undefined ? "多个提示，留空保留各自内容" : "可选，悬停在链接图标时显示"}
            onChange={e => { setTooltip(e.target.value); setError(""); }} />
        </label>
        {error && <p role="alert">{error}</p>}
        <footer>
          {linked && (
            <button type="button" className="ss-link-remove" disabled={busy} onClick={() => void save(true)}>
              移除链接
            </button>
          )}
          <button type="button" disabled={busy} onClick={close}>
            取消
          </button>
          <button type="submit" disabled={busy}>
            {linked ? "保存" : "插入"}
          </button>
        </footer>
      </form>
    </dialog>
  );
}
