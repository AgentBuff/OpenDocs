import { useEffect, useLayoutEffect, useId, useRef, useState, type KeyboardEvent, type RefObject } from "react";
import { createPortal } from "react-dom";
import { api } from "../api.js";
import { extractMentions } from "../reviews/mentions.js";
import type { ReviewCell } from "./SpreadsheetReviews.js";
import "./sheet-mentions.css";

type Field = HTMLInputElement | HTMLTextAreaElement;
type Person = Awaited<ReturnType<typeof api.spreadsheetMentionCandidates>>[number];

export function mentionQuery(text: string, caret: number, cell: boolean) {
  if (cell && text.trimStart().startsWith("=")) return;
  if (caret < 1 || caret > text.length || /^[A-Za-z0-9_.-]/.test(text.slice(caret))) return;
  const match = /(?:^|[^A-Za-z0-9_.@-])@([^\s@，。！？；、,;!?]{0,128})$/u.exec(text.slice(0, caret));
  if (match) return { query: match[1], start: caret - match[1].length, end: caret };
}

export function useSheetMentions({ id, point, field, text, change, cell, typed = false }: {
  id: string; point?: ReviewCell; field: RefObject<Field>; text: string;
  change(text: string): void; cell: boolean; typed?: boolean;
}) {
  const uid = useId();
  const list = useRef<HTMLDivElement>(null);
  const sheetId = point?.sheetId, row = point?.row, column = point?.column;
  const key = point ? JSON.stringify([id, sheetId, row, column]) : "";
  const [prompt, setPrompt] = useState<{ key:string; caret:number; text:string }>();
  const [results, setResults] = useState<{ key:string; people: Person[]; failed?:boolean }>();
  const [index, select] = useState(0);
  const [position, place] = useState({left:0, top:0});
  const picked = useRef<{key:string; ids:Set<string>}>({key:"",ids:new Set()});
  useLayoutEffect(() => {
    if (picked.current.key !== key) picked.current = {key,ids:new Set()};
    else if (picked.current.ids.size) {
      const valid = extractMentions(text);
      for (const person of picked.current.ids) if (!valid.includes(person)) picked.current.ids.delete(person);
    }
  }, [key,text]);
  const selected = (target: ReviewCell, value:string) => {
    if (picked.current.key !== JSON.stringify([id,target.sheetId,target.row,target.column])) return [];
    return extractMentions(value).filter(person => picked.current.ids.has(person));
  };

  // Read the selection after React has accepted the change. A synchronous
  // state update from a native input listener can restore the previous value
  // before a controlled formula bar or comment textarea sees its onChange.
  const composing = useRef(false);
  const read = () => {
    const el = field.current;
    if (!key || !el || el.readOnly || el.disabled || composing.current || document.activeElement !== el ||
        el.selectionStart == null || el.selectionStart !== el.selectionEnd || !el.value.includes("@")) {
      setPrompt(undefined);
      return;
    }
    setPrompt({key,caret:el.selectionStart,text:el.value});
    select(0);
  };
  useLayoutEffect(read, [key,field,text]);
  useEffect(() => {
    const el = field.current;
    if (!el || !key) return;
    let frame=0;
    const hide = () => setPrompt(undefined);
    const start = () => { composing.current = true; hide(); };
    const end = () => { composing.current = false; frame=requestAnimationFrame(read); };
    const move = () => setPrompt(old => old && el.selectionStart === old.caret && el.selectionEnd === old.caret ? old : undefined);
    el.addEventListener("compositionstart", start);
    el.addEventListener("compositionend", end);
    el.addEventListener("blur", hide);
    el.addEventListener("select", move);
    if (typed && el.value.includes("@")) read();
    return () => {
      composing.current=false;
      cancelAnimationFrame(frame);
      el.removeEventListener("compositionstart", start);
      el.removeEventListener("compositionend", end);
      el.removeEventListener("blur", hide);
      el.removeEventListener("select", move);
    };
  }, [field,key,typed]);
  const token = prompt?.key === key && prompt.text === text ? mentionQuery(text,prompt.caret,cell) : undefined;
  const open = !!token;
  useEffect(() => {
    setResults(undefined);
    if (!open || sheetId === undefined || row === undefined || column === undefined) return;
    let live = true;
    api.spreadsheetMentionCandidates(id,{sheetId,row,column})
      .then(people => { if (live) setResults({key,people}); })
      .catch(() => { if (live) setResults({key,people:[],failed:true}); });
    return () => { live = false; };
  }, [open,id,key,sheetId,row,column]);
  const result = results?.key === key ? results : undefined;
  const matches = token ? result?.people.filter(p => [p.id,p.name,p.department].some(s =>
    s?.toLowerCase().includes(token.query.toLowerCase()))).slice(0, 8) ?? [] : [];
  const pick = (person:Person) => {
    const el = field.current;
    if (!token || !el || el.value !== text || el.selectionStart !== token.end ||
        el.selectionEnd !== token.end || el.readOnly || el.disabled) return;
    const next = person.id + (/^\s/.test(text.slice(token.end)) ? "" : " ");
    const value = text.slice(0,token.start) + next + text.slice(token.end);
    if (!extractMentions(value).includes(person.id)) return;
    if (cell) picked.current.ids.add(person.id);
    setPrompt(undefined);
    el.setRangeText(next,token.start,token.end,"end");
    change(value);
    el.focus({preventScroll:true});
  };
  function keyDown(event: KeyboardEvent<HTMLElement>) {
    if (!token || event.target !== field.current || event.nativeEvent.isComposing || event.nativeEvent.keyCode===229) return false;
    const {key} = event;
    if (key === "Escape") setPrompt(undefined);
    else if (event.ctrlKey || event.metaKey || event.altKey || event.shiftKey || !matches.length) return false;
    else if (key === "ArrowDown") select((index+1) % matches.length);
    else if (key === "ArrowUp") select((index+matches.length-1) % matches.length);
    else if (key === "Enter" || key === "Tab") pick(matches[index] ?? matches[0]);
    else { if (["ArrowLeft","ArrowRight","Home","End"].includes(key)) setPrompt(undefined); return false; }
    event.preventDefault();
    event.stopPropagation();
    return true;
  }
  useLayoutEffect(() => {
    if (!open) return;
    const update = () => {
      const el = field.current, popup = list.current;
      if (!el || !popup) return;
      // Keep the comment footer clickable even while suggestions are loading
      // or when a pasted account has no matches.
      const rect = (!cell && el.closest("form") || el).getBoundingClientRect();
      const below = rect.bottom + 4;
      const above = rect.top - popup.offsetHeight - 4;
      const top = below + popup.offsetHeight <= window.innerHeight - 6 || above < 6 ? below : above;
      place({
        left: Math.max(6, Math.min(rect.left, window.innerWidth - popup.offsetWidth - 6)),
        top: Math.max(6, Math.min(top, window.innerHeight - popup.offsetHeight - 6)),
      });
    };
    update();
    window.addEventListener("resize",update);
    window.addEventListener("scroll",update,true);
    return () => {window.removeEventListener("resize",update);window.removeEventListener("scroll",update,true);};
  }, [open,cell,field,matches.length,result]);
  useLayoutEffect(() => {
    const el=field.current;
    if (!open || !el || !matches.length) return;
    el.setAttribute("aria-controls",uid);
    el.setAttribute("aria-activedescendant",uid+"-"+index);
    list.current?.querySelector('[aria-selected=true]')?.scrollIntoView({block:"nearest"});
    return () => {
      if (el.getAttribute("aria-controls")===uid) el.removeAttribute("aria-controls");
      if (el.getAttribute("aria-activedescendant")?.startsWith(uid+"-")) el.removeAttribute("aria-activedescendant");
    };
  },[open,field,uid,index,matches.length]);
  const popup = open && createPortal(<div className="ss-mentions" ref={list} style={position}
    onPointerDown={e=>e.stopPropagation()} onMouseDown={e=>e.preventDefault()} onWheel={e=>e.stopPropagation()}>
    <div role="status">{!result ? "正在读取协作者…" : result.failed ? "暂时无法读取协作者" :
      !matches.length ? "没有匹配的协作者" : cell ? "选择成员后，保存时发送批注提醒" : "发送批注后提醒成员"}</div>
    {matches.length>0 && <div role="listbox" aria-label="可提及的协作者" id={uid}>
      {matches.map((person,i)=><div key={person.id} role="option" id={uid+"-"+i} aria-selected={index===i}
        onClick={()=>pick(person)}>
        <b>{person.name}</b>{person.department && <span>{person.department}</span>}
        {person.name!==person.id && <small>@{person.id}</small>}
      </div>)}
    </div>}
  </div>,document.body);
  return {keyDown,popup,selected};
}
