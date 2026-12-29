import { useEffect, useLayoutEffect, useRef, useState } from "react";
import { createPortal } from "react-dom";
import type { DocumentReviewAnchor } from "@open-office/schema/api";
import type { BlockSessionApi } from "../hooks/useBlockSession.js";
import { readBlockTextRange } from "../utils/blockSelection.js";
import { mentionCandidates } from "./ReviewCommentInput.js";

type Person = Awaited<ReturnType<typeof mentionCandidates>>[number];
type Props = {
  id: string;
  owner: boolean;
  session: BlockSessionApi;
  compose: (anchor: DocumentReviewAnchor, label: string) => void;
};

function readQuery(session: BlockSessionApi) {
  const selection = window.getSelection();
  const at = readBlockTextRange()?.end;
  if (!selection?.isCollapsed || !at || session.state.editingLocked) return null;
  const block = session.projection.getBlock(at.blockId);
  if (!block?.content || !["paragraph", "heading", "quote"].includes(block.kind.type)) return null;
  const letters = Array.from(block.content.text);
  if (at.offset > letters.length || /^[A-Za-z0-9_.-]/.test(letters[at.offset] ?? "")) return null;
  const query = /(?:^|[^A-Za-z0-9_.@-])@([^\s@]{0,128})$/u.exec(letters.slice(0, at.offset).join(""))?.[1];
  if (query === undefined) return null;
  const rect = selection.getRangeAt(0).getBoundingClientRect();
  const start = { blockId: at.blockId, offset: at.offset - Array.from(query).length - 1 };
  return {
    start, end: at, query, revision: session.projection.getStructureSnapshot().revision,
    left: Math.max(8, Math.min(rect.left, window.innerWidth - 292)),
    top: rect.bottom + 210 < window.innerHeight ? rect.bottom + 5 : Math.max(8, rect.top - 205),
  };
}

export function BodyMentions({ id, owner, session, compose }: Props) {
  const [prompt, show] = useState<ReturnType<typeof readQuery>>(null);
  const [people, setPeople] = useState<Person[]>([]);
  const [index, select] = useState(0);
  const [error, report] = useState("");
  const root = useRef<HTMLDivElement>(null);
  const current = useRef(session);
  const generation = useRef(0);
  const active = !!prompt;
  useLayoutEffect(() => { current.current = session; });
  useEffect(() => {
    let frame = 0;
    let tracking = false;
    const hide = () => {
      cancelAnimationFrame(frame);
      tracking = false;
      generation.current++;
      show(null);
    };
    const input = (e: Event) => {
      if (!(e.target instanceof HTMLElement) || !e.target.matches('.block-row__content[contenteditable="true"]')) return;
      if (e instanceof InputEvent && e.isComposing) return;
      // IMEs often commit just the name after an already typed @.
      if (!tracking && !(e instanceof CompositionEvent) && (!(e instanceof InputEvent) || !e.data?.includes("@"))) return;
      tracking = true;
      cancelAnimationFrame(frame);
      generation.current++;
      frame = requestAnimationFrame(() => {
        report("");
        select(0);
        const next = readQuery(current.current);
        tracking = !!next;
        show(next);
      });
    };
    const outside = (e: Event) => {
      if (!(e.target instanceof Node) || !root.current?.contains(e.target)) hide();
    };
    document.addEventListener("input", input, true);
    document.addEventListener("beforeinput", input, true);
    document.addEventListener("compositionend", input, true);
    document.addEventListener("compositionstart", hide, true);
    document.addEventListener("pointerdown", outside, true);
    document.addEventListener("focusin", outside, true);
    document.addEventListener("scroll", outside, true);
    window.addEventListener("blur", hide);
    return () => {
      cancelAnimationFrame(frame);
      generation.current++;
      document.removeEventListener("input", input, true);
      document.removeEventListener("beforeinput", input, true);
      document.removeEventListener("compositionend", input, true);
      document.removeEventListener("compositionstart", hide, true);
      document.removeEventListener("pointerdown", outside, true);
      document.removeEventListener("focusin", outside, true);
      document.removeEventListener("scroll", outside, true);
      window.removeEventListener("blur", hide);
    };
  }, []);
  useEffect(() => {
    setPeople([]);
    if (!active) return;
    let live = true;
    mentionCandidates(id, owner).then(list => { if (live) setPeople(list); })
      .catch(() => { if (live) report("暂时无法读取协作者"); });
    return () => { live = false; };
  }, [active, id, owner]);

  const matches = prompt ? people.filter(p => [p.name, p.department, p.id].some(
    text => text?.toLowerCase().includes(prompt.query.toLowerCase()))).slice(0, 8) : [];
  async function choose(person: Person) {
    if (!prompt) return;
    const token = ++generation.current;
    try {
      const allowed = await mentionCandidates(id, owner);
      if (token !== generation.current) return;
      if (!allowed.some(p => p.id === person.id)) {
        setPeople(allowed);
        report("该成员已无权访问文件");
        return;
      }
      const now = readQuery(current.current);
      if (!now || now.revision !== prompt.revision || now.query !== prompt.query ||
        now.end.blockId !== prompt.end.blockId || now.end.offset !== prompt.end.offset) {
        show(null);
        return;
      }
      const label = "@" + person.id;
      const end = current.current.replaceTextSelection([{ text: label + " ", runs: [] }], {
        start: now.start, end: now.end,
      });
      show(null);
      if (end) compose({
        version: 2, revision: current.current.projection.getStructureSnapshot().revision,
        ranges: [{ blockId: end.blockId, start: now.start.offset, end: end.offset - 1 }],
      }, label);
    } catch {
      if (token === generation.current) report("暂时无法核对访问权限");
    }
  }
  useLayoutEffect(() => {
    if (!prompt) return;
    const key = (e: KeyboardEvent) => {
      if (e.isComposing) return;
      if (e.key === "Escape" || ["ArrowLeft", "ArrowRight", "Home", "End", "Tab"].includes(e.key)) {
        generation.current++;
        show(null);
        if (e.key !== "Escape") return;
      } else if (!matches.length || e.ctrlKey || e.metaKey || e.altKey || e.shiftKey) return;
      else if (e.key === "ArrowDown") select((index + 1) % matches.length);
      else if (e.key === "ArrowUp") select((index + matches.length - 1) % matches.length);
      else if (e.key === "Enter") void choose(matches[index] ?? matches[0]!);
      else return;
      e.preventDefault();
      e.stopPropagation();
    };
    window.addEventListener("keydown", key, true);
    return () => window.removeEventListener("keydown", key, true);
  });
  useLayoutEffect(() => {
    root.current?.querySelector('[aria-selected="true"]')?.scrollIntoView({ block: "nearest" });
  }, [index, people]);
  if (!prompt || (!matches.length && !error)) return null;
  return createPortal(<div className="review-mentions body-mentions" ref={root}
    style={{ top: prompt.top, left: prompt.left }} onMouseDown={e => e.preventDefault()}>
    <p role="status">{error || "选择协作者，发送评论后通知对方"}</p>
    <div role="listbox" aria-label="正文提及">
      {matches.map((person, i) => <div key={person.id} role="option" aria-selected={i === index}
        onClick={() => void choose(person)}><strong>{person.name}</strong> {person.department} · @{person.id}</div>)}
    </div>
  </div>, document.body);
}
