import { useEffect, useLayoutEffect, useRef, useState } from "react";
import type { DocumentCommand } from "@open-office/schema/artifact";
import type { BlockSessionApi } from "../hooks/useBlockSession.js";
import { readBlockTextSelection } from "../utils/blockSelection.js";
import { readTypingCaret } from "../utils/typingCaret.js";
import {
  isTableInlineSelection,
  readNativeTableInlineTarget,
  type ToolbarInlineSelection,
} from "../toolbar/inlineCommands.js";
import { restoreInlineRanges } from "../toolbar/mixedInlineFormatting.js";
import {
  bracketCommands,
  clearReadings,
  phoneticTargets,
  type Dictionary,
  type PhoneticAction,
  type PhoneticTarget,
} from "../toolbar/phonetic.js";
import { EnclosureDialog, PhoneticSelectionPrompt } from "./EnclosureDialog.js";
import { inlineRangeContent } from "../toolbar/mixedInlineFormatting.js";
import {
  enclosureCommand,
  enclosureInput,
  selectedBase,
} from "../toolbar/enclosure.js";
import { PhoneticDialog } from "./PhoneticDialog.js";

interface Pending {
  targets: PhoneticTarget[];
  model: string;
  dictionary: Dictionary;
  selected: boolean;
}

export function usePhoneticGuide(
  id: string,
  session: BlockSessionApi,
  disabled: boolean,
  logicalRanges: () => ToolbarInlineSelection | undefined,
  activeId: string | undefined,
  notice: (message: string) => void,
) {
  const locked = disabled || session.state.editingLocked;
  const [pending, setPending] = useState<Pending | null>(null);
  const [ring, setRing] = useState<{
    target: PhoneticTarget;
    model: string;
  } | null>(null);
  const [prompt, setPrompt] = useState(false);
  const generation = useRef(0);
  const cancelled = useRef<{
    id: string;
    model: string;
    targets: PhoneticTarget[];
  } | null>(null);
  // Restore during dialog teardown. A later animation frame could overwrite
  // the user's next selection after the dialog has already disappeared.
  useLayoutEffect(() => {
    const restore = cancelled.current;
    cancelled.current = null;
    if (
      restore &&
      !locked &&
      restore.id === id &&
      !pending &&
      !ring &&
      JSON.stringify(session.readDocumentModel()) === restore.model
    )
      restoreInlineRanges(restore.targets.map((t) => t.range));
  }, [pending, ring, locked, id, session.readDocumentModel]);
  useEffect(() => {
    setPending(null);
    setPrompt(false);
    setRing(null);
    return () => {
      generation.current++;
    };
  }, [id, locked]);

  function commit(model: string, commands: DocumentCommand[]) {
    if (locked || JSON.stringify(session.readDocumentModel()) !== model) {
      session.reportError("正文或编辑权限已变化，请重新选择文字后设置注音。");
      return;
    }
    if (!commands.length) {
      notice("选中的文字没有需要更改的注音");
      return;
    }
    if (session.insertCommandBatch(commands)) notice("已更新拼音");
  }

  async function open(action: PhoneticAction) {
    const model = session.readDocumentModel();
    if (!model || locked) return;
    const request = ++generation.current;
    const logical = logicalRanges();
    let scope: ToolbarInlineSelection =
      logical ?? readNativeTableInlineTarget() ?? readBlockTextSelection();
    const selected = isTableInlineSelection(scope) || scope.length > 0;
    if (action === "enclose") {
      let target: PhoneticTarget | undefined;
      if (selected) {
        const ranges = phoneticTargets(model, scope);
        if (ranges.length === 1) target = ranges[0];
      } else if (logical === undefined && !window.getSelection()?.toString()) {
        const caret = readTypingCaret();
        const blockId = caret?.blockId ?? activeId;
        const block = model.blocks.find((b) => b.id === blockId);
        if (block && block.kind.type !== "code") {
          const start = caret?.offset ?? 0;
          const range = {
            blockId: block.id,
            rowId: caret?.rowId,
            cellId: caret?.cellId,
            start,
            end: start,
          };
          const content = inlineRangeContent(block, range);
          if (content && (caret || !content.text)) target = { range, content };
        }
      }
      if (
        !target ||
        selectedBase(target) !== enclosureInput(selectedBase(target))
      ) {
        notice("请选一个字符或两位数字，也可将光标放在要插入的位置");
        return;
      }
      setRing({ target, model: JSON.stringify(model) });
      return;
    }
    if (!selected && action !== "brackets") {
      setPrompt(true);
      return;
    }
    if (
      !selected &&
      logical === undefined &&
      !window.getSelection()?.toString()
    ) {
      const caret = readTypingCaret();
      const blockId = caret?.blockId ?? activeId;
      const block = model.blocks.find((b) => b.id === blockId);
      if (block && caret?.rowId && caret.cellId)
        scope = {
          blockId: block.id,
          selection: { kind: "cell", rowId: caret.rowId, cellId: caret.cellId },
        };
      else if (block?.content)
        scope = [
          {
            blockId: block.id,
            start: 0,
            end: Array.from(block.content.text).length,
          },
        ];
    }
    const targets = phoneticTargets(model, scope);
    if (!targets.length) {
      notice("请先选择需要注音的文字");
      return;
    }
    const snapshot = JSON.stringify(model);
    if (action === "remove") {
      commit(snapshot, clearReadings(targets));
      return;
    }
    const count = targets.reduce(
      (total, { content, range }) =>
        total +
        Array.from(content.text)
          .slice(range.start, range.end)
          .filter((c) => /\p{Script=Han}/u.test(c)).length,
      0,
    );
    if (!count) {
      notice("请选择包含汉字的文字");
      return;
    }
    try {
      const dictionary = await import("pinyin-pro");
      if (generation.current !== request) return;
      if (action === "brackets")
        commit(snapshot, bracketCommands(targets, dictionary));
      else setPending({ targets, model: snapshot, dictionary, selected });
    } catch {
      session.reportError("拼音识别失败，请重试。");
    }
  }
  function close(commands?: DocumentCommand[]) {
    setPending(null);
    if (!pending || locked) return;
    if (commands) commit(pending.model, commands);
    else if (pending.selected)
      cancelled.current = {
        id,
        model: pending.model,
        targets: pending.targets,
      };
  }
  return {
    open,
    dialog: locked ? null : prompt ? (
      <PhoneticSelectionPrompt close={() => setPrompt(false)} />
    ) : ring ? (
      <EnclosureDialog
        target={ring.target}
        onClose={() => {
          cancelled.current = { id, model: ring.model, targets: [ring.target] };
          setRing(null);
        }}
        onSubmit={(text, format) => {
          setRing(null);
          if (JSON.stringify(session.readDocumentModel()) !== ring.model) {
            session.reportError("正文已变化，请重新选择文字后设置圈号。");
            return;
          }
          const command = enclosureCommand(ring.target, text, format);
          if (command && !session.insertCommandBatch([command])) return;
          const range = ring.target.range;
          const end = range.start + Array.from(text).length;
          requestAnimationFrame(() =>
            restoreInlineRanges([
              {
                ...range,
                start: range.start === range.end ? end : range.start,
                end,
              },
            ]),
          );
        }}
      />
    ) : (
      pending && (
        <PhoneticDialog
          targets={pending.targets}
          dictionary={pending.dictionary}
          onClose={() => close()}
          onApply={close}
        />
      )
    ),
  };
}
