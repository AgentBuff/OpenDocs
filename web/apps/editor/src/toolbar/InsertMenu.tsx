import { videoAccept } from "../blocks/videoAttachment.js";
import { useRef, useState } from "react";

import { Icon, MenuItem, MenuPanel, MenuSectionTitle, MenuSeparator, Popover, ToolbarMenuButton } from "@open-office/ui";
import { TableInsertPicker } from "./TableInsertPicker.js";
import { CONTENT_TEMPLATES, type ContentTemplateDescriptor } from "./contentTemplates.js";

interface InsertMenuProps {
  disabled?: boolean;
  onInsert: () => void;
  onInsertCode: () => void;
  onInsertQuote: () => void;
  onInsertCallout: () => void;
  onInsertTodo: () => void;
  onInsertDivider: () => void;
  onInsertLink: () => void;
  onInsertImage: (file: File) => Promise<void> | void;
  onInsertAttachment: (file: File, kind?: "video") => Promise<void> | void;
  onInsertTable: (rows: number, columns: number) => void;
  onInsertPageBreak?: () => void;
  onInsertFormula?: () => void;
  onInsertToc?: () => void;
  onInsertCountdown?: () => void;
  onInsertTemplate?: (templateId: ContentTemplateDescriptor["id"]) => void;
  onOpenSymbolPicker?: () => void;
}

/** 顶部工具栏的统一“插入”菜单；只有已有真实 operation 的能力才在这里出现。 */
export function InsertMenu({
  disabled = false,
  onInsert,
  onInsertCode,
  onInsertQuote,
  onInsertCallout,
  onInsertTodo,
  onInsertDivider,
  onInsertLink,
  onInsertImage,
  onInsertAttachment,
  onInsertTable,
  onInsertPageBreak,
  onInsertFormula,
  onInsertToc,
  onInsertCountdown,
  onInsertTemplate,
  onOpenSymbolPicker,
}: InsertMenuProps) {
  const [open, setOpen] = useState(false);
  const videoInputRef = useRef<HTMLInputElement>(null);
  const attachmentInputRef = useRef<HTMLInputElement>(null);
  const imageInputRef = useRef<HTMLInputElement>(null);

  const run = (callback: () => void) => {
    callback();
    setOpen(false);
  };

  const chooseImage = () => {
    imageInputRef.current?.click();
  };

  return (
    <>
      <Popover
        open={open}
        onOpenChange={setOpen}
        placement="bottom-start"
        role="presentation"
        popupClassName="oo-overlay--menu"
        className="toolbar__insert-trigger"
        content={(
          <MenuPanel className="oo-menu-panel--toolbar oo-menu-panel--insert-rich" role="menu" aria-label="插入内容">
            <MenuSectionTitle>内容</MenuSectionTitle>
            <MenuItem icon={<Icon name="image" />} onClick={chooseImage}>图片</MenuItem>
            <MenuItem icon={<Icon name="attachment" />} onClick={() => run(() => videoInputRef.current?.click())}>视频</MenuItem>
            <MenuItem icon={<Icon name="attachment" />} onClick={() => attachmentInputRef.current?.click()}>附件</MenuItem>
            <TableInsertPicker variant="menu" onSelect={(rows, columns) => run(() => onInsertTable(rows, columns))} />
            <MenuItem icon={<Icon name="quote" />} onClick={() => run(onInsertQuote)}>引用块</MenuItem>
            <MenuItem icon={<Icon name="highlight" />} onClick={() => run(onInsertCallout)}>高亮内容块</MenuItem>
            <MenuItem icon={<Icon name="todo" />} onClick={() => run(onInsertTodo)}>待办事项</MenuItem>
            <MenuItem icon={<Icon name="code" />} onClick={() => run(onInsertCode)}>代码块</MenuItem>
            <MenuItem icon={<Icon name="link" />} onClick={() => run(onInsertLink)}>链接块</MenuItem>
            {(onInsertFormula || onInsertToc || onInsertCountdown || onOpenSymbolPicker) && (
              <>
                <MenuSeparator />
                <MenuSectionTitle>智能组件</MenuSectionTitle>
                {onInsertFormula && <MenuItem icon={<Icon name="text" />} onClick={() => run(onInsertFormula)}>数学公式 (LaTeX)</MenuItem>}
                {onInsertToc && <MenuItem icon={<Icon name="ordered-list" />} onClick={() => run(onInsertToc)}>文档目录</MenuItem>}
                {onInsertCountdown && <MenuItem icon={<Icon name="history" />} onClick={() => run(onInsertCountdown)}>倒计时</MenuItem>}
                {onOpenSymbolPicker && <MenuItem icon={<Icon name="plus" />} onClick={() => run(onOpenSymbolPicker)}>符号与日期</MenuItem>}
              </>
            )}
            {onInsertTemplate && (
              <>
                <MenuSeparator />
                <MenuSectionTitle>内容块模板</MenuSectionTitle>
                {CONTENT_TEMPLATES.map((tpl) => (
                  <MenuItem key={tpl.id} icon={<Icon name="table" />} onClick={() => run(() => onInsertTemplate(tpl.id))}>
                    {tpl.title}
                  </MenuItem>
                ))}
              </>
            )}
            <MenuSeparator />
            <MenuSectionTitle>结构</MenuSectionTitle>
            {onInsertPageBreak && <MenuItem icon={<Icon name="divider" />} onClick={() => run(onInsertPageBreak)}>分页符 (⌘Enter)</MenuItem>}
            <MenuItem icon={<Icon name="divider" />} onClick={() => run(onInsertDivider)}>分隔线</MenuItem>
            <MenuItem icon={<Icon name="insert" />} onClick={() => run(onInsert)}>在下方插入空白块</MenuItem>
          </MenuPanel>
        )}
      >
        <ToolbarMenuButton
          type="button"
          disabled={disabled}
          aria-label="插入内容"
          aria-haspopup="menu"
        >
          <Icon name="insert" />
          <span>插入</span>
          <Icon name="arrow-down" className="toolbar__insert-chevron" />
        </ToolbarMenuButton>
      </Popover>
      <input ref={videoInputRef} type="file" accept={videoAccept} className="sr-only" aria-label="上传视频" tabIndex={-1}
        onChange={(event) => {
          const file = event.currentTarget.files?.[0];
          event.currentTarget.value = "";
          if (file) void onInsertAttachment(file, "video");
        }}
      />
      <input
        ref={attachmentInputRef}
        type="file"
        className="sr-only"
        tabIndex={-1}
        aria-label="上传附件"
        onChange={(event) => {
          const file = event.currentTarget.files?.[0];
          event.currentTarget.value = "";
          if (!file) return;
          setOpen(false);
          void onInsertAttachment(file);
        }}
      />
      <input
        ref={imageInputRef}
        className="sr-only"
        type="file"
        accept="image/*"
        aria-label="上传图片"
        tabIndex={-1}
        onChange={(event) => {
          const file = event.currentTarget.files?.[0];
          event.currentTarget.value = "";
          if (!file) return;
          setOpen(false);
          void onInsertImage(file);
        }}
      />
    </>
  );
}
