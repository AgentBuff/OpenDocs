import { WordArtPicker } from "../blocks/shapes/WordArtPicker.js";
import { ShapeGallery } from "../blocks/shapes/ShapeGallery.js";
import { useState } from "react";
import {
  MenuItem,
  MenuPanel,
  MenuSectionTitle,
  Popover,
} from "@open-office/ui";
import type { DocumentRibbonProps } from "./DocumentRibbon.js";
import { RibbonIcon, type RibbonIconName } from "./TencentRibbonIcons.js";
import { TableInsertPicker } from "../toolbar/TableInsertPicker.js";
import { CONTENT_TEMPLATES } from "../toolbar/contentTemplates.js";

export const controls = [
  ["格式文本控件", "prompt"],
  ["下拉列表控件", "status"],
  ["日期选择器控件", "date"],
] as const;
export const boxes = [
  ["横排文本框", "horizontal"],
  ["竖排文本框", "vertical"],
  ["插入高亮文本框", false],
  ["插入艺术字标题", true],
] as const;

type Action = () => void;
type Choice = readonly [string, Action];

function Choices({
  name,
  icon,
  items = [],
  gallery,
  wordArt,
  run,
}: {
  name: string;
  icon: RibbonIconName;
  items?: Choice[];
  wordArt?: (id: string) => void;
  gallery?: (id: string) => void;
  run: (action: Action) => void;
}) {
  const [open, setOpen] = useState(false);
  return (
    <Popover
      open={open}
      onOpenChange={setOpen}
      placement="right-start"
      role="presentation"
      popupClassName="oo-overlay--menu"
      className="quick-insert__nested"
      content={
        gallery ? (
          <ShapeGallery
            name={"快捷插入 · " + name}
            choose={(id) => run(() => gallery(id))}
          />
        ) : (
          <MenuPanel
            aria-label={"快捷插入 · " + name}
            className="oo-menu-panel--insert-rich"
          >
            {wordArt && (
              <WordArtPicker
                area="快捷插入 · 文本框"
                choose={(id) => run(() => wordArt(id))}
              />
            )}
            {items.map(([label, action]) => (
              <MenuItem key={label} onClick={() => run(action)}>
                {label}
              </MenuItem>
            ))}
          </MenuPanel>
        )
      }
    >
      <MenuItem
        icon={<RibbonIcon name={icon} size={16} />}
        trailing={<span>›</span>}
        aria-label={name}
        aria-expanded={open}
        aria-haspopup="menu"
        onKeyDown={(event) => {
          if (event.key === "ArrowRight") {
            event.preventDefault();
            setOpen(true);
          }
        }}
      >
        {name}
      </MenuItem>
    </Popover>
  );
}

export function QuickInsert({
  ribbon: r,
  close,
  image,
  video,
  file,
}: {
  ribbon: DocumentRibbonProps;
  close: Action;
  image: Action;
  video: Action;
  file: Action;
}) {
  function run(action: Action) {
    close();
    action();
  }
  const item = (label: string, icon: RibbonIconName, action: Action) => (
    <MenuItem
      icon={<RibbonIcon name={icon} size={16} />}
      onClick={() => run(action)}
    >
      {label}
    </MenuItem>
  );
  return (
    <MenuPanel
      className="quick-insert oo-menu-panel--insert-rich"
      aria-label="快捷插入菜单"
    >
      <div>
        <MenuSectionTitle>基础元素</MenuSectionTitle>
        {item("图片", "gen-image", image)}
        {item("视频", "video", video)}
        <Choices
          name="形状"
          icon="shapes"
          run={run}
          gallery={r.onInsertShape}
        />
        <TableInsertPicker
          variant="menu"
          onSelect={(rows, columns) =>
            run(() => r.actionContext.onInsertTable(rows, columns))
          }
        />
        <Choices
          name="文本框"
          icon="textbox"
          run={run}
          wordArt={(textWarp) => r.onInsertTextbox({ textWarp })}
          items={boxes.map(([label, art]) => [
            label,
            () => r.onInsertTextbox(art),
          ])}
        />
        {item("文字链接 (⌘K)", "link", r.onOpenInlineLink)}
        {item("书签", "bookmark", () => r.onToggleReferences("bookmark"))}
        <Choices
          name="内容块"
          icon="content-block"
          run={run}
          items={CONTENT_TEMPLATES.map((t) => [
            t.title,
            () => r.onInsertTemplate(t.id),
          ])}
        />
        <Choices
          name="控件"
          icon="doc-control"
          run={run}
          items={controls.map(([label, kind]) => [
            label,
            () => r.onInsertDocControl(kind),
          ])}
        />
        {item("代码块", "code", r.onInsertCode)}
        {item("倒计时", "countdown", r.onInsertCountdown)}
      </div>
      <div>
        <MenuSectionTitle>组件与排版</MenuSectionTitle>
        {item("数学公式 (LaTeX)", "formula-pi", () => r.onInsertFormula())}
        {item("符号", "symbol-omega", r.onOpenSymbolPicker)}
        {item("思维导图", "mindmap", () => r.onOpenLinkedDiagram("mindmap"))}
        {item("流程图", "flowchart", () => r.onOpenLinkedDiagram("whiteboard"))}
        {item("批注", "new-comment", r.onNewComment)}
        {item("电子签名", "signature", r.onInsertSignature)}
        {item("分隔线", "divider-lines", () => r.onInsertDivider("default"))}
        {item("页眉页脚", "header-footer", () =>
          r.onTogglePageSemantics("headerFooter", "header"),
        )}
        {item("分页符", "page-break", r.onInsertPageBreak)}
        {item("文档目录", "toc", r.onInsertToc)}
        <Choices
          name="尾注脚注"
          icon="footnote"
          run={run}
          items={[
            ["插入脚注", () => r.onInsertQuickNote("footnote")],
            ["插入尾注", () => r.onInsertQuickNote("endnote")],
          ]}
        />
      </div>
      <div>
        <MenuSectionTitle>引用与文件</MenuSectionTitle>
        {item("题注", "caption", () => r.onToggleReferences("caption"))}
        {item("页码", "page-number", () =>
          r.onTogglePageSemantics("headerFooter", "number"),
        )}
        {item("会议链接", "present", () => r.onInsertWebEmbed("会议链接", ""))}
        {item("在线文档", "cloud-doc", r.onInsertOnlineDocument)}
        {item("本地文件 / 附件", "local-file", file)}
        {item("云文件", "cloud-file", r.onInsertCloudFile)}
        {item("第三方内容", "web-embed", () =>
          r.onInsertWebEmbed("网页卡片", ""),
        )}
        <MenuSectionTitle>常用块</MenuSectionTitle>
        {item("引用块", "quote", r.onInsertQuote)}
        {item("高亮块", "callout", r.onInsertCallout)}
        {item("待办事项", "todo", r.onInsertTodo)}
      </div>
    </MenuPanel>
  );
}
