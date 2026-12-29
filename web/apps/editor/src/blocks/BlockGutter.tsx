import type { DocumentBlock, DocumentBlockKind } from "@open-office/schema/artifact";
import { Icon, Popover } from "@open-office/ui";

import type { BlockSessionApi } from "../hooks/useBlockSession.js";
import { BlockMenu } from "./BlockMenu.js";

export interface BlockGutterProps {
  block: DocumentBlock;
  emptyTextBlock: boolean;
  menuOpen: boolean;
  spacingBefore?: number | string;
  session: BlockSessionApi;
  align?: "left" | "center" | "right" | "justify";
  listType: "bullet" | "ordered" | null;
  onMenuOpenChange: (open: boolean) => void;
  onInsert: () => void;
  onDelete: () => void;
  onKind: (kind: DocumentBlockKind) => void;
  onAlignment: (align: "left" | "center" | "right" | "justify") => void;
  onList: (type: "bullet" | "ordered") => void;
  onLink: () => void;
  onInsertTable: (rows: number, columns: number) => void;
  onInsertImage: (file: File) => Promise<void> | void;
  onInsertAttachment: (file: File) => Promise<void> | void;
  onInsertQuote: () => void;
  onInsertCallout: () => void;
  onInsertTodo: () => void;
  onInsertCode: () => void;
  onDivider: () => void;
  onInsertFormula?: () => void;
  onInsertToc?: () => void;
  onInsertCountdown?: () => void;
  onInsertPageBreak?: () => void;
  onDuplicate?: () => void;
  onMoveUp?: () => void;
  onMoveDown?: () => void;
}

/**
 * Block-gutter composition only. It deliberately owns no document mutation:
 * every menu choice is provided by BlockNode as a semantic session action.
 */
export function BlockGutter({
  block,
  emptyTextBlock,
  menuOpen,
  spacingBefore = 0,
  session,
  align,
  listType,
  onMenuOpenChange,
  onInsert,
  onDelete,
  onKind,
  onAlignment,
  onList,
  onLink,
  onInsertTable,
  onInsertImage,
  onInsertAttachment,
  onInsertQuote,
  onInsertCallout,
  onInsertTodo,
  onInsertCode,
  onDivider,
  onInsertFormula,
  onInsertToc,
  onInsertCountdown,
  onInsertPageBreak,
  onDuplicate,
  onMoveUp,
  onMoveDown,
}: BlockGutterProps) {
  const moves = menuOpen ? session.projection.siblingMoves(block.id) : null;
  return (
    <div
      className="block-row__gutter"
      style={spacingBefore ? { marginTop: spacingBefore } : undefined}
    >
      <Popover
        open={menuOpen}
        onOpenChange={(open) => {
          onMenuOpenChange(open);
          if (open) session.setActiveBlock(block.id);
        }}
        placement="left-start"
        offset={8}
        role="presentation"
        popupClassName="oo-overlay--block-menu"
        content={(
          <BlockMenu
            block={block}
            onClose={() => onMenuOpenChange(false)}
            onInsert={onInsert}
            onDelete={onDelete}
            onKind={onKind}
            activeAlign={align}
            activeList={listType}
            onAlignment={onAlignment}
            onList={onList}
            onLink={onLink}
            onInsertTable={onInsertTable}
            onInsertImage={onInsertImage}
            onInsertAttachment={onInsertAttachment}
            onInsertQuote={onInsertQuote}
            onInsertCallout={onInsertCallout}
            onInsertTodo={onInsertTodo}
            onInsertCode={onInsertCode}
            onDivider={onDivider}
            onInsertFormula={onInsertFormula}
            onInsertToc={onInsertToc}
            onInsertCountdown={onInsertCountdown}
            onInsertPageBreak={onInsertPageBreak}
            onDuplicate={onDuplicate}
            canMoveUp={moves?.up != null}
            canMoveDown={moves?.down != null}
            onMoveUp={onMoveUp}
            onMoveDown={onMoveDown}
          />
        )}
      >
        <button
          className="block-row__handle"
          type="button"
          draggable
          aria-label={emptyTextBlock ? "插入块" : "打开块菜单"}
          aria-haspopup="menu"
          title="点击打开块菜单，或拖拽调整块顺序"
          onDragStart={(event) => {
            event.dataTransfer.effectAllowed = "move";
            event.dataTransfer.setData("application/x-oo-block-id", block.id);
            event.dataTransfer.setData("text/plain", block.id);
          }}
          onMouseDown={(event) => event.preventDefault()}
          onClick={() => session.setActiveBlock(block.id)}
        >
          {emptyTextBlock ? <Icon name="insert" /> : <Icon name="block-handle" />}
        </button>
      </Popover>
    </div>
  );
}
