const inputSurface =
  '.block-editor__page .block-row__content[contenteditable="false"], .block-editor__page [data-table-cell-id][contenteditable="false"]';

function hitTarget(target: EventTarget | null) {
  return target instanceof Element ? target.closest<HTMLElement>(inputSurface) : null;
}

export interface DirectReviewRouter {
  keydown: (event: KeyboardEvent) => void;
  click: (event: MouseEvent) => void;
  dragEnd: (event: MouseEvent) => void;
  paste: (event: ClipboardEvent) => void;
}

export function directReviewRouter(
  begin: (target: HTMLElement, first?: string, remove?: boolean) => void,
  active: () => boolean,
): DirectReviewRouter {
  function click(event: MouseEvent) {
    const target = hitTarget(event.target);
    if (!target || event.button !== 0 || event.ctrlKey || event.metaKey || event.defaultPrevented) return;
    const selection = window.getSelection();
    if (!selection) return;
    // Some browsers place the caret outside an empty read-only block.
    if (!target.textContent && selection.isCollapsed) selection.collapse(target, 0);
    begin(target);
  }
  function keydown(event: KeyboardEvent) {
    if (active() || event.defaultPrevented || event.isComposing || event.ctrlKey || event.altKey || event.metaKey)
      return;
    const target = hitTarget(event.target);
    if (!target) return;
    if (event.key === "Delete" || event.key === "Backspace") begin(target, undefined, event.key === "Backspace");
    else if (Array.from(event.key).length === 1) begin(target, event.key);
    else return;
    event.preventDefault();
    event.stopPropagation();
  }
  function paste(event: ClipboardEvent) {
    if (active() || event.defaultPrevented) return;
    const target = hitTarget(event.target);
    const text = event.clipboardData?.getData("text/plain");
    if (!target || !text) return;
    event.preventDefault();
    event.stopPropagation();
    begin(target, text.replace(/\r\n?/g, "\n"));
  }
  // A drag across blocks ends on a different element from the initial
  // press. The subsequent click can target their common ancestor.
  const dragEnd = (event: MouseEvent) => {
    if (!window.getSelection()?.isCollapsed) click(event);
  };
  return { keydown, click, dragEnd, paste };
}
