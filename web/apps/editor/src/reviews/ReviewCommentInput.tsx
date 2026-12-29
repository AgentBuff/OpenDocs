import { useEffect, useRef, useState } from "react";
import { api } from "../api.js";
import { extractMentions } from "./mentions.js";

type Candidate = { id: string; name: string; department?: string };

export async function mentionCandidates(id: string, owner: boolean) {
  const [direct, directory] = await Promise.all([
    api.documentCollaborators(id),
    owner ? api.sharingDirectory(id) : undefined,
  ]);
  const people = new Map<string, Candidate>();
  for (const { userId } of direct) people.set(userId, { id: userId, name: userId });
  if (directory) {
    const departments = new Map(directory.departments.map(d => [d.id, d]));
    for (const member of directory.members) {
      const department = member.departmentId ? departments.get(member.departmentId) : undefined;
      // The validated directory is acyclic. A grant also covers child departments.
      let scope = department;
      while (scope && !scope.role) scope = scope.parentId ? departments.get(scope.parentId) : undefined;
      if (people.has(member.userId) || directory.organization?.role || scope?.role) {
        people.set(member.userId, { id: member.userId, name: member.displayName, department: department?.name });
      }
    }
  }
  return [...people.values()].filter(p => /^[A-Za-z0-9_.-]{1,128}$/.test(p.id));
}

interface Props {
  id: string;
  owner: boolean;
  disabled: boolean;
  value: string;
  change(value: string): void;
}

export function ReviewCommentInput({ id, owner, disabled, value, change }: Props) {
  const field = useRef<HTMLTextAreaElement>(null);
  const [caret, setCaret] = useState<number | null>(null);
  const [people, setPeople] = useState<Candidate[]>([]);
  const [index, select] = useState(0);
  const query = caret === null || disabled ? undefined
    : /(?:^|[^A-Za-z0-9_.@-])@([^\s@]{0,128})$/.exec(value.slice(0, caret))?.[1];
  const active = query !== undefined && caret !== null && !/^[A-Za-z0-9_.-]/.test(value.slice(caret));
  useEffect(() => {
    if (!active) return;
    let live = true;
    setPeople([]);
    mentionCandidates(id, owner).then(data => { if (live) setPeople(data); }).catch(() => {
      // A missing directory must not prevent manual input.
      if (live) setPeople([]);
    });
    return () => { live = false; };
  }, [active, id, owner]);
  const matches = active ? people.filter(p => [p.id, p.name, p.department].some(s =>
    s?.toLowerCase().includes(query!.toLowerCase()))).slice(0, 8) : [];
  const choose = (person: Candidate) => {
    if (caret === null || query === undefined) return;
    const prefix = value.slice(0, caret - query.length) + person.id + " ";
    const text = prefix + value.slice(caret);
    if (!extractMentions(text).includes(person.id)) return;
    change(text);
    setCaret(null);
    requestAnimationFrame(() => {
      field.current?.focus();
      field.current?.setSelectionRange(prefix.length, prefix.length);
    });
  };
  return <>
    <textarea ref={field} disabled={disabled} aria-label="评论内容" value={value}
      onChange={event => { change(event.target.value); setCaret(event.target.selectionStart); select(0); }}
      onBlur={() => setCaret(null)}
      onSelect={event => { if (event.currentTarget.selectionStart !== caret) setCaret(null); }}
      onKeyDown={event => {
        if (!matches.length || event.nativeEvent.isComposing) return;
        if (event.key === "Escape") setCaret(null);
        else if (event.key === "ArrowDown") select((index + 1) % matches.length);
        else if (event.key === "ArrowUp") select((index + matches.length - 1) % matches.length);
        else if (event.key === "Enter") choose(matches[index] ?? matches[0]!);
        else return;
        event.preventDefault();
        event.stopPropagation();
      }}
      placeholder="评论内容，可使用 @用户ID" />
    {matches.length > 0 && <ul className="review-mentions" role="listbox" aria-label="可提及的协作者">
      {matches.map((p,i) => <li key={p.id} role="option" aria-selected={i === index}
        onMouseDown={event => event.preventDefault()} onClick={() => choose(p)}>
        <strong>{p.name}</strong> {p.department} · @{p.id}
      </li>)}
    </ul>}
  </>;
}
