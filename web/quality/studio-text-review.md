# Studio 文字修改验收

## 操作范围

在 Office 选好内容，等文件同步后点「问 Studio」。在 Studio 明确写出希望修改的内容，发送后核对建议，点「发送到…预览」。回到原文件，在预览中点「定位原文」，核对原文和新文字。点「拒绝」不会产生版本。只有「确认并保存」成功才返回采纳回执。

| 文件 | 选取方式 | 可确认的回复示例 | 写入范围 |
| --- | --- | --- | --- |
| 文档 | 选择一个顶层段落中的连续文字 | `{"replacement":"周五完成验收"}` | 精确匹配段落、起止字符和引文，仅改一处。跨段、表格单元格、保护或仅修订模式仅供阅读 |
| 演示 | 打开要修改的幻灯片 | `{"notes":"先说明目标，再展示进度。"}` | 整页演讲者备注。页面正文和其他页不变 |
| 白板 | 选中一个可编辑便签或文本框 | `{"text":"周五完成验收"}` | 仅改文字，保留位置、尺寸、颜色及作者。多选、锁定对象、其他图形和 PDF 不支持此操作 |

新文字限 1 至 1,200 个 Unicode 字符。文档改写不能换段。演示和白板允许换行，已有备注或对象文字超过 1,200 个字符时不允许整段替换。发送的原文摘要也有 1,200 字符上限。演示优先发送备注，再附页面文字。用户发送后，选区会进入 Studio 会话。使用敏感内容前应核对企业的会话留存策略。

## 保存和权限

- Office 交接链接只带一次性引用，5 分钟内有效。待审提案保留 15 分钟。切换到另一个对象不会移动原提案的目标。刷新原文件仍可查看有效提案。默认内存模式下重启需重新发起，可按[同机跨进程审阅](studio-sheet-review.md#同机跨进程审阅)启用加密缓存。
- Studio 回复只允许相应的文字字段，不能指定文件、页、段落、对象、版本和命令。原文来自 Office 快照。预览和确认都核对目标、版本及访问权限。文档保护变化后旧预览不再显示原文。其他人持有演示页锁时不能提交。若实体内容变动，请重新选择。
- [目标识别与校验](../../crates/oo-server/src/agent_context/proposals/text.rs)调用各编辑器已有的事务入口。确认时在写锁内复核，重复确认返回同一版本。成功保存后能跨刷新撤销和重做。
- 表格与脑图分别见[单格提案](studio-sheet-review.md)和[主题提案](studio-mindmap-review.md)。

## 隔离联测

2027-01-01，Office 基线 `667644f` 和 Studio 基线 `294cb7a0` 加本地改动。用 Chromium 和两端实际构建，对接本机 Office 加密服务。测试身份、Studio 会话和流式文字回复为模拟数据。未调用真实模型，未替换本地默认服务和正式发布包。

- [两端联测](../apps/editor/e2e/spreadsheet/office-context.spec.ts)及[文字样本](../apps/editor/e2e/support/studioTextReview.ts)使用包含相同短语的文档，第二次出现前插入 emoji。重开后定位第 8 至 11 字，核对仅改第二处。演示和白板分别核对备注及薄荷绿便签。三类均检查预览前后版本、保存回执、刷新、撤销、重做。
- [权限用例](../apps/editor/e2e/spreadsheet/office-text-permissions.spec.ts)覆盖引文错位、跨类型请求、额外字段、过长内容、预览后只读、他人锁页、解锁并发确认、多选、锁定便签、图形和文本框属性保留。

在工作区根目录构建 Studio，随后在 Office 运行用例。两端需先安装依赖，并准备 Rust 加密构建依赖、WASM 和 Chromium。

```sh
studio_dist="$(mktemp -d)"
(cd agentbuff-studio/web-react && pnpm run build --outDir "$studio_dist")
cd agentbuff-office/web
OO_STUDIO_TEST_DIST="$studio_dist" OO_E2E_ENCRYPTED=1 pnpm run test:e2e:sheets \
  spreadsheet/office-context.spec.ts spreadsheet/office-text-permissions.spec.ts \
  --workers=3 --reporter=list
```

未传入 `OO_STUDIO_TEST_DIST` 时，两端发送和确认的浏览器场景不会注册。测试结果不能用于判断真实模型的指令遵循率。
