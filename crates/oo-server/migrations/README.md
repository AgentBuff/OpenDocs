# Server migrations

sqlx 按**文件名字典序**执行本目录下的 `.sql` 迁移，并在数据库 `_sqlx_migrations`
表中记录已应用版本；因此编号出现空洞没有运行时影响。

## 编号说明

当前序列为 `0001–0006`、`0008–0016`，**跳过 `0007`**。仓库在 2026-08 重新初始化
（git 历史仅保留 5 个提交），0007 在旧历史中的内容与跳号原因已不可考。

处理约定：

- **不回收空号**：新迁移接在**当前最大编号之后**（当前为 `0016`）继续编号，不要回头
  填补 `0007`。回收编号会让"同一编号在不同环境指向不同迁移集"，破坏
  `_sqlx_migrations` 的可比性；
- 若未来考古出 0007 原文且仍有价值，以新编号重新提交并注明来历。

## 新增迁移的纪律

1. 破坏式演进：一次性复制/删除旧列旧表（见 `0005_command_log.sql`、
   `0008_canonical_artifact_storage.sql`），不保留兼容视图或双读双写；
2. 迁移文件一旦合入 main 即视为不可变——需要变更就追加新迁移；
3. 每个 schema 变更同步检查 `oo-schema` 的版本字段与
   `web/packages/schema/src/artifact.ts` 边界校验。

## 0014 的历史资产引用回填

`artifact_assets.ref_count` 现在统计所有仍保留 snapshot 的引用。每个 snapshot 的索引
标记和资产引用与新事务原子提交；只有移除 snapshot 才释放其贡献，撤销、新分支和
当前正文删除图片均不会释放仍保留历史需要的资产。

SQL 迁移不能解析对象存储 JSON，因此旧 snapshot 初始没有索引标记。在线资产删除与
离线 `gc-assets` 使用同一条件：`ref_count = 0` 且该 Artifact 的当前、登记历史、
undo/redo snapshot 都已索引。回填前保守拒绝回收，继续编辑会正常索引新 revision。

升级时先停止服务、资产 GC 并备份数据库与 blobs；如旧 snapshot schema 不符合当前
版本，先运行 `migrate-artifact-schema` 离线迁移。该工具先验证已登记的原始 snapshot
checksum/size，再改写 JSON 并同步 integrity metadata；校验失败时拒绝重新认证损坏
对象，不改写原始文件。snapshot 登记版本、history 键和当前 revision 保持不变。
然后执行：

```bash
cargo run -p oo-server --bin rebuild-asset-references -- <data-dir> --apply
```

该命令校验 canonical snapshot、Artifact id/kind、资产 checksum/size 并回填引用，
可重复运行。缺失或损坏的历史资产会报错，相关 Artifact 的回收继续保持关闭；需从
备份恢复缺失对象后重试。历史 schema 的兼容处理始终留在离线迁移，不进入在线编辑。

事件 ID 采用包含 Artifact id、transactionId 长度前缀的确定性编码；旧 outbox 事件
保持原 ID 和投递状态，不需重写或重新投递。

## 0015 的跨段审阅引用

批注和建议的协作元数据统一使用 `version: 2`、`revision`、`ranges` 引用。
迁移一次性将旧单段引用包装为一个 range；在线 API 只接受新结构，不双读旧协议。
这次变更不改变 Artifact schema、snapshot、正文 revision 或 transactionId。

新引用保存所有锚定段落的完整文字作为校验证据，支持跨段和中间空段，并严格检查
连续树顺序。其他段落的编辑不会使引用失效；锚定文字变化或节点删除后保留评论和
原引用文字，明确标记 stale/detached，不用重复文字搜索猜测位置。替换建议仍仅允许
一个正文段落或一个表格单元格，不能跨段替换。

旧行没有原始全文证据，迁移不编造上下文：仅在原 revision 定位，revision 变化后
保守标为 stale。正文与评论均保留。创建请求另存稳定幂等载荷，响应丢失后可以使用
同一 threadId/messageId 重试；相同 id 携带不同载荷会被拒绝。

## 0016 审阅状态版本

`state_version` 仅在解决、重开、接受或拒绝时递增，回复不改变它。迁移按已提交的替换事务修复旧建议状态。接受建议时，正文事务和审阅决定由同一 SQLite 事务提交。

## 附件块升级

Artifact schema v12 为文档增加独立附件块。升级已有安装前先同步各浏览器中的离线更改，停止服务和资产 GC，备份数据库和 blobs。运行以下命令检查并迁移各版本快照，再启动新服务。

```bash
cargo run -p oo-server --bin migrate-artifact-schema -- <data-dir>
cargo run -p oo-server --bin migrate-artifact-schema -- <data-dir> --apply
```

迁移保留 revision、历史指针与源文件。v11 中同名的未知块会保存在 `legacy/v11/attachment` 扩展中，原始 kind 和扩展载荷可完整取回。首次改写前的备份位于 `schema-backup/<snapshot-key>`，同一快照在后续升级时的备份以内容摘要区分。
