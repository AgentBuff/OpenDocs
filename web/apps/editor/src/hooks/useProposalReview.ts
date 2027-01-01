import { useEffect, useRef, useState } from "react";
import { authFetch } from "../auth/fetch.js";

export type Literal = string | boolean | number;
export type CellDiff = { cell: string; before: Literal | null; after: Literal; computed?: Literal | null; manual?: boolean };
type FormulaEffect = { cell: string; formula: string; before: Literal | null; computed: Literal | null };
type SpillCell = { cell: string; anchor: string; computed: Literal | null };
type TextFormat = "doc" | "deck" | "whiteboard";
type Proposal = { id: string; stale: true } | ({ id: string; stale?: false; revision: number } & (
  | { format: TextFormat; targetId: string; label: string; range?: { start: number; end: number }; before: string; after: string }
  | ({ sheetId: string; sheetName: string; spill?: SpillCell[]; formulaEffects?: FormulaEffect[]; recalculated?: (SpillCell & { before: Literal | null })[]; manualRecalculation?: boolean; sourceRanges?: { sheetId: string; sheetName: string; range: string }[] } & (CellDiff | { cells: CellDiff[] }))
  | { nodeId: string; before: string; after: string }
  | { nodeId: string; before: string; children: string[]; expand: boolean }
));

export interface ProposalReviewOptions {
  artifactId: string;
  revision: number;
  askedAt: number;
  blocked: string | null;
  onSaved: (target: string) => Promise<void>;
  textReview?: { format: TextFormat; locate: (id: string, range?: { start: number; end: number }) => void };
  locateCell?: (sheetId: string, cell: string) => void;
  locateTopic?: (nodeId: string) => void;
}

// Only the authenticated server can supply a preview or approve a decision.
// One tab can safely resume a pending review when another tab is closed.
export function useProposalReview({ artifactId, revision, askedAt, blocked, onSaved, locateTopic, textReview }: ProposalReviewOptions) {
  const url = "/api/artifacts/" + encodeURIComponent(artifactId) + "/agent-proposals";
  const [items, setItems] = useState<Proposal[]>([]);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");
  const [denied, setDenied] = useState(false);
  const sending = useRef(false);
  const generation = useRef(0);
  const active = items[0];

  useEffect(() => {
    let running = false;
    const controller = new AbortController();
    const check = async () => {
      if (running || sending.current || document.hidden || !navigator.onLine) return;
      running = true;
      const epoch = generation.current;
      try {
        const response = await authFetch(url, { cache: "no-store", signal: controller.signal });
        const next: Proposal[] | null = response.ok ? await response.json() : null;
        if (epoch !== generation.current || controller.signal.aborted) return;
        if (next) {
          setDenied(false);
          setItems(prev => {
            const first = next.find(item => item.id === prev[0]?.id);
            return first ? [first, ...next.filter(item => item !== first)] : next;
          });
        } else if ([401,403,404].includes(response.status)) {
          setDenied(true);
        }
      } catch {
        // A transient outage must not dismiss a review or enqueue a write.
      } finally {
        running = false;
      }
    };
    void check();
    const timer = window.setInterval(() => {
      if (Date.now() - askedAt < 20 * 60_000 || active) void check();
    }, 3000);
    window.addEventListener("focus", check);
    window.addEventListener("online", check);
    document.addEventListener("visibilitychange", check);
    return () => {
      controller.abort();
      clearInterval(timer);
      window.removeEventListener("focus", check);
      window.removeEventListener("online", check);
      document.removeEventListener("visibilitychange", check);
    };
  }, [url, askedAt, revision, active?.id]);
  useEffect(() => setError(""), [active?.id]);

  if (!active) return null;
  const label = textReview ? { doc: "文档", deck: "演示", whiteboard: "白板" }[textReview.format] : locateTopic ? "脑图" : "表格";
  const stale = active.stale || active.revision !== revision ||
    ("nodeId" in active) !== Boolean(locateTopic) ||
    ("format" in active ? active.format : undefined) !== textReview?.format;
  const warning = denied ? "当前账号无权查看提案，请检查权限。" :
    stale ? label + "或权限已更新，无法应用旧提案。请重新选择。" : blocked;
  const decide = async (decision: "accept" | "reject") => {
    if (sending.current || denied || (decision === "accept" && warning)) return;
    sending.current = true;
    generation.current++;
    setBusy(true);
    setError("");
    try {
      const response = await authFetch(url + "/" + encodeURIComponent(active.id) + "/" + decision,
        { method: "POST", cache: "no-store", redirect: "error" });
      if (!response.ok) {
        if ([401,403,404].includes(response.status)) setDenied(true);
        setError(response.status === 423 ? "该页正在被他人编辑，请等对方结束编辑后再试。" : response.status === 409 ? "版本冲突，请重新选择。" : "操作未完成，请核对编辑权限和数据校验规则。");
        return;
      }
      const receipt = await response.json();
      if (receipt.status !== "accepted" && receipt.status !== "rejected") throw new Error();
      setItems(prev => prev.filter(item => item.id !== active.id));
      if (receipt.status === "accepted" && !active.stale) await onSaved("cells" in active ? active.cells.length + " 个单元格" : "cell" in active ? active.cell : "targetId" in active ? active.targetId : active.nodeId);
    } catch {
      setError("未收到保存结果，请检查网络并重试。重复确认不会重复写入。");
    } finally {
      sending.current = false;
      setBusy(false);
    }
  };
  return { label, active: stale ? { id: active.id, stale: true as const } : active, count: items.length, disabled: busy || !!warning, busy, denied, error, warning, decide, dismiss: () => setItems([]) };
}
