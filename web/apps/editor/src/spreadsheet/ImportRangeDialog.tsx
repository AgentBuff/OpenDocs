import { authFetch, openAuthenticatedEventStream, type EventStreamHandle } from "../auth/index.js";
import { RangeWindow, checkSourceScope, canReference, sameScope } from "./RangeWindow.js";
import { useCallback, useEffect, useRef, useState } from "react";
import { ArtifactApiClient } from "@open-office/schema/api";
import { parseRangeRef, rangeRef } from "@open-office/spreadsheet-ui";
import type { SpreadsheetModel, SpreadsheetNamedRange } from "@open-office/schema/artifact";
import { nameIssue } from "./namedRanges.js";
import { readSpreadsheetAccess } from "../runtime/fileAccessUpdates.js";


const client = new ArtifactApiClient({ fetcher: authFetch });
type Option = { id: string; name: string };
function availableNames(data: SpreadsheetModel) {
  return data.metadata.namedRanges.filter(n => !nameIssue(n.name, n.scopeSheetId, []));
}

function qualifier(name: string) {
  return "'" + name.replaceAll("'", "''").replaceAll('"', '""') + "'!";
}

export function importRangeSize(input: string): { rows: number | null; columns: number | null } | null {
  if (/^\$?[1-9]\d{0,6}:\$?[1-9]\d{0,6}$/.test(input)) {
    const [first, last] = input.replaceAll("$", "").split(":").map(Number);
    const rows = last - first + 1;
    return rows > 0 && last <= 1048576 && rows <= 10000 ? { rows, columns: null } : null;
  }
  if (/^\$?[a-z]{1,3}:\$?[a-z]{1,3}$/i.test(input)) {
    const [left, right] = input.replaceAll("$", "").split(":");
    const size = importRangeSize(left + "1:" + right + "1");
    return size ? { rows: null, columns: size.columns } : null;
  }
  if (!/^\$?[a-z]{1,3}\$?[1-9]\d{0,6}(:\$?[a-z]{1,3}\$?[1-9]\d{0,6})?$/i.test(input)) return null;
  const [first, last = first] = input.replaceAll("$", "").split(":");
  const a = parseRangeRef(first!),
    b = parseRangeRef(last!);
  const rows = b.endRow - a.startRow + 1,
    columns = b.endColumn - a.startColumn + 1;
  return rows > 0 && columns > 0 && b.endRow < 1048576 && b.endColumn < 16384 && rows * columns <= 10000
    ? { rows, columns }
    : null;
}
export function ImportRangeDialog({ id, close }: { id: string; close: (args?: string) => void }) {
  const dialog = useRef<HTMLDialogElement>(null);
  const [files, setFiles] = useState<Option[]>();
  const [source, setSource] = useState("");
  const [sheets, setSheets] = useState<Option[]>([]);
  const [names, setNames] = useState<SpreadsheetNamedRange[]>([]);
  const [binding, setBinding] = useState<SpreadsheetNamedRange>();
  const generation = useRef(0);
  const [sheet, setSheet] = useState("");
  const [address, setAddress] = useState("A1");
  const [error, setError] = useState("");
  const [checking, setChecking] = useState(false);
  const [popup, setPopup] = useState<Window>();
  const child = useRef<Window | undefined>(undefined);
  const dismiss = useCallback((next?: string) => {
    child.current?.close();
    child.current = undefined;
    setPopup(undefined);
    if (next) { setBinding(undefined); setAddress(next); setError(""); }
  }, []);
  useEffect(() => {
    const cleanup = () => child.current?.close();
    window.addEventListener("pagehide", cleanup);
    return () => {
      window.removeEventListener("pagehide", cleanup);
      cleanup();
    };
  }, []);
  const range = address.trim().toUpperCase();
  const size = importRangeSize(range);
  const selected = sheets.find((s) => s.id === sheet);
  useEffect(() => {
    dialog.current?.showModal();
    let live = true;
    void client
      .linkTargets()
      .then((list) => {
        if (live)
          setFiles(
            list.filter((f) => f.kind === "spreadsheet" && f.artifactId !== id).map((f) => ({ id: f.artifactId, name: f.title })),
          );
      })
      .catch(() => {
        if (live) setError("无法加载表格，请检查网络后重试。");
      });
    return () => {
      live = false;
    };
  }, [id]);
  useEffect(() => {
    if (!source) return;
    let stream: EventStreamHandle | undefined;
    let live = true;
    const invalidate = () => {
      if (!live) return;
      generation.current++;
      dismiss();
      setBinding(undefined);
      setNames([]);
      setAddress("");
      setError("源表访问状态已变化，请重新选择源表格。");
      setSheet("");
      setSheets([]);
      setSource("");
    };
    void checkSourceScope(source)
      .then(async before => {
        if (!live) return;
        const { data } = await client.spreadsheetStructure(source);
        if (!live) return;
        const available = availableNames(data);
        const scope = available.length && before.access.role !== "owner" ? await checkSourceScope(source) : before;
        if (!live) return;
        if (!sameScope(before, scope)) return invalidate();
        setSheets(data.sheets.map((s) => ({ id: s.id, name: s.name })));
        setSheet(data.sheets[0]?.id ?? "");
        setNames(available);
        if (!available.length || scope.access.role === "owner") return;
        stream = openAuthenticatedEventStream("/api/artifacts/" + encodeURIComponent(source) + "/event-stream");
        stream.addEventListener("spreadsheet-access", event => {
          const notice = readSpreadsheetAccess(source, event);
          if (notice && (notice.role !== scope.access.role || notice.securityVersion > scope.access.security.version
            || notice.protectionVersion > (scope.policy?.version ?? 0))) invalidate();
        });
        stream.addEventListener("error", invalidate);
        window.addEventListener("offline", invalidate);
      })
      .catch(err => {
        if (live) setError(err instanceof Error && err.message.startsWith("此表格禁止复制") ? err.message : "无法读取源表格，请确认访问权限。");
      });
    return () => {
      live = false;
      stream?.close();
      window.removeEventListener("offline", invalidate);
    };
  }, [source, dismiss]);
  return (
    <dialog
      ref={dialog}
      className="ss-import-dialog"
      aria-label="跨文件引用"
      onCancel={(e) => {
        e.preventDefault();
        close();
      }}
      onKeyDown={(e) => e.stopPropagation()}
    >
      <form
        onSubmit={async (e) => {
          e.preventDefault();
          if (!size || !selected || checking) return;
          setChecking(true);
          const token = generation.current;
          let location = qualifier(selected.name) + range;
          try {
            const [{data}, scope] = await Promise.all([client.spreadsheetStructure(source), checkSourceScope(source)]);
            if (!dialog.current?.open || token !== generation.current) return;
            if (binding) {
              const local = data.sheets.find(s => s.id === binding.scopeSheetId);
              const options = availableNames(data);
              const match = options.find(n => n.name === binding.name && n.scopeSheetId === binding.scopeSheetId);
              if (!match || match.sheetId !== sheet || rangeRef(match.range) !== range ||
                  (local && !sheets.some(s => s.id === local.id && s.name === local.name))) {
                dismiss();
                setNames(options);
                setBinding(undefined);
                setAddress("");
                setSheets(data.sheets.map(s => ({ id:s.id, name:s.name })));
                setSheet(data.sheets[0]?.id ?? "");
                setError("命名区域已变更或不可用，请重新选择。");
                return;
              }
              location = (local ? qualifier(local.name) : "") + binding.name;
            }
            if (!canReference(scope, sheet, range)) {
              setError("引用区域包含不可见单元格，请重新选择。");
              return;
            }
            if (!data.sheets.some(s => s.id === sheet && s.name === selected.name)) {
              dismiss();
              setNames(availableNames(data));
              setBinding(undefined);
              setAddress("");
              setSheets(data.sheets.map(s => ({id:s.id,name:s.name})));
              setSheet(data.sheets[0]?.id ?? "");
              setError("工作表已更名或移除，请重新核对引用区域。");
              return;
            }
          } catch {
            dismiss();
            setNames([]);
            if (binding) { setBinding(undefined); setAddress(""); }
            setError("无法核对源表格，请检查网络和复制权限。");
            return;
          } finally {
            setChecking(false);
          }
          if (Array.from(location.replaceAll('""', '"')).length > 512) {
            setError("工作表名和引用区域合计不能超过 512 个字符。");
            return;
          }
          close('"' + source + '", "' + location + '")');
        }}
      >
        <header className="ss-modal__header">
          <strong>跨文件引用</strong>
          <code>IMPORTRANGE</code>
        </header>
        <div className="ss-modal__body">
          <label className="ss-modal__field">
            源表格
            <select
              disabled={checking}
              autoFocus
              className="ss-modal__input"
              aria-label="源表格"
              value={source}
              onChange={(e) => {
                dismiss();
                setSheet("");
                setSheets([]);
                setNames([]);
                if (binding) { setBinding(undefined); setAddress("A1"); }
                setError("");
                setSource(e.target.value);
              }}
            >
              <option value="" disabled>
                {files === undefined ? "正在加载…" : files.length ? "选择可访问的表格" : "没有其他可引用的表格"}
              </option>
              {files?.map((f) => (
                <option key={f.id} value={f.id}>
                  {f.name}
                </option>
              ))}
            </select>
          </label>
          {names.length > 0 && <label className="ss-modal__field">
            源表命名区域
            <select className="ss-modal__input" aria-label="源表命名区域" disabled={checking}
              value={binding ? names.indexOf(binding) : -1} onChange={e => {
                dismiss();
                const named = names[Number(e.target.value)];
                setBinding(named);
                setError("");
                if (named) {
                  setSheet(named.sheetId);
                  setAddress(rangeRef(named.range));
                }
              }}>
              <option value={-1}>手动指定地址</option>
              {names.map((named, index) => {
                const scope = sheets.find(s => s.id === named.scopeSheetId)?.name ?? "工作簿";
                const target = sheets.find(s => s.id === named.sheetId)?.name;
                return <option key={index} value={index}>{named.name}（{scope}） · {target}!{rangeRef(named.range)}</option>;
              })}
            </select>
          </label>}
          <label className="ss-modal__field">
            源工作表
            <select
              className="ss-modal__input"
              aria-label="源工作表"
              value={sheet}
              disabled={checking || !sheets.length}
              onChange={(e) => { dismiss(); setBinding(undefined); setSheet(e.target.value); setError(""); }}
            >
              {sheets.map((s) => (
                <option key={s.id} value={s.id}>
                  {s.name}
                </option>
              ))}
            </select>
          </label>
          <label className="ss-modal__field">
            引用区域
            <input
              className="ss-modal__input"
              aria-label="引用区域"
              disabled={checking}
              placeholder="例如 A1:C10、A:C 或 1:3"
              value={address}
              onChange={(e) => { setBinding(undefined); setAddress(e.target.value); setError(""); }}
            />
          </label>
          <button type="button" className="ss-btn" disabled={checking || !selected} onClick={() => {
            if (child.current && !child.current.closed) { child.current.focus(); return; }
            const next = window.open("", "_blank", "popup,width=960,height=740");
            if (!next) { setError("浏览器阻止了选区窗口，可允许弹窗或直接填写区域。"); return; }
            next.opener = null;
            child.current = next;
            setError("");
            setPopup(next);
          }}>在新窗口选择区域</button>
          {popup && selected && <RangeWindow popup={popup} client={client} source={source} sheet={selected}
            initial={size ? range : "A1"} close={dismiss} />}
          {error ? (
            <span role="alert">{error}</span>
          ) : size ? (
            <span role="status">
              {size.rows === null ? `整列引用 ${size.columns} 列，延伸至最后一个有值的行，最多 10,000 格`
                : size.columns === null ? "整行引用 " + size.rows + " 行，延伸至最后一个有值的列，最多 10,000 格"
                : `${size.rows} 行 × ${size.columns} 列 · 将从当前单元格向右下展开`}
            </span>
          ) : (
            <span role="alert">请输入从左上到右下的有效区域，最多 10,000 个单元格。</span>
          )}
          {binding && <small>按名称引用，范围调整后自动更新。改名后需重选。手动修改地址或框选会改用坐标。</small>}
          <small>按 Enter 提交公式。数据随源表更新，每位协作者都需要源表的查看和复制权限。</small>
        </div>
        <footer className="ss-modal__footer">
          <button className="ss-btn" type="button" onClick={() => close()}>
            取消
          </button>
          <button className="ss-btn ss-btn--primary" disabled={checking || !size || !selected}>
            填入公式
          </button>
        </footer>
      </form>
    </dialog>
  );
}
