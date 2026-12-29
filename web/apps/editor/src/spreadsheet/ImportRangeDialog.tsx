import { authFetch } from "../auth/index.js";
import { RangeWindow, checkRangeAccess } from "./RangeWindow.js";
import { useCallback, useEffect, useRef, useState } from "react";
import { ArtifactApiClient } from "@open-office/schema/api";
import { parseRangeRef } from "@open-office/spreadsheet-ui";


const client = new ArtifactApiClient({ fetcher: authFetch });
type Option = { id: string; name: string };
export function importRangeSize(input: string): { rows: number | null; columns: number } | null {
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
    if (next) setAddress(next);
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
    let live = true;
    void Promise.all([client.spreadsheetStructure(source), checkRangeAccess(source)])
      .then(([{ data }]) => {
        if (!live) return;
        setSheets(data.sheets.map((s) => ({ id: s.id, name: s.name })));
        setSheet(data.sheets[0]?.id ?? "");
      })
      .catch(err => {
        if (live) setError(err instanceof Error && err.message.startsWith("此表格禁止复制") ? err.message : "无法读取源表格，请确认访问权限。");
      });
    return () => {
      live = false;
    };
  }, [source]);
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
          try {
            const [{data}] = await Promise.all([client.spreadsheetStructure(source), checkRangeAccess(source)]);
            if (!dialog.current?.open) return;
            if (!data.sheets.some(s => s.id === sheet && s.name === selected.name)) {
              dismiss();
              setSheets(data.sheets.map(s => ({id:s.id,name:s.name})));
              setSheet(data.sheets[0]?.id ?? "");
              setError("工作表已更名或移除，请重新核对引用区域。");
              return;
            }
          } catch {
            dismiss();
            setError("无法核对源表格，请检查网络和复制权限。");
            return;
          } finally {
            setChecking(false);
          }
          const name = selected.name.replaceAll("'", "''").replaceAll('"', '""');
          close('"' + source + '", "' + "'" + name + "'!" + range + '")');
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
          <label className="ss-modal__field">
            源工作表
            <select
              className="ss-modal__input"
              aria-label="源工作表"
              value={sheet}
              disabled={checking || !sheets.length}
              onChange={(e) => { dismiss(); setSheet(e.target.value); }}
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
              placeholder="例如 A1:C10 或 A:C"
              value={address}
              onChange={(e) => setAddress(e.target.value)}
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
              {size.rows === null ? `整列引用 ${size.columns} 列，延伸至最后一个有值的行，最多 10,000 格` : `${size.rows} 行 × ${size.columns} 列 · 将从当前单元格向右下展开`}
            </span>
          ) : (
            <span role="alert">请输入从左上到右下的有效区域，最多 10,000 个单元格。</span>
          )}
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
