# Contributing

open-office 是多 Artifact 平台。提交代码前请先阅读 `AGENTS.md`、`docs/architecture.md` 和
相关 ADR。

## 领域边界

- Document 使用 Block Tree；Spreadsheet 使用 Grid；Presentation/Whiteboard 使用 Scene Graph；
  Mindmap 使用 Graph。不要把其他 Artifact 伪装成 Document block。
- 所有持久化写入都通过 semantic command → engine → immutable snapshot；React、Canvas、SVG、
  WebGL 只负责 view/renderer，不持有第二份模型。
- 新能力要同步 Rust schema、typed protocol/TS parser、capability descriptor、测试和文档。
  在线路径不保留兼容双读/双写；旧数据只能走明确的离线迁移。

## 更新共享界面包

单独检出 Office 后，在 `web` 运行 `pnpm install --frozen-lockfile` 即可安装编辑器依赖。`web/vendor` 固定了 `@agentbuff/shell` 和 `@agentbuff/tokens` 的 Apache-2.0 运行时源码。pnpm 在工作区内链接两个包，Vite 直接编译 TypeScript 和 CSS。普通安装、测试和构建不需要相邻的 AgentBuff 仓库或预构建的 `dist`。

只在升级共享界面时从完整工作区同步。以下命令从 Office 根目录开始，第二个参数指向含 `agentbuff-shell` 和 `agentbuff-tokens` 的目录。

```bash
cd web
node scripts/sync-platform.mjs --update ../../packages
node scripts/sync-platform.mjs --check ../../packages
pnpm install --lockfile-only
pnpm install --frozen-lockfile
pnpm typecheck
pnpm test
pnpm build
```

`--check` 只比较文件。`--update` 会覆盖快照中的对应文件。先在共享包中完成修改，再同步并审阅源码、入口映射和锁文件的差异。若上游移除了文件，脚本会指出需要核对的路径。保留 Office 自己的选区授权和一次性 Studio 引用机制，复测主题切换、工作台、表格和跨产品跳转。

## 提交前检查

```bash
node scripts/release-check.mjs
cargo test --workspace --no-fail-fast
cd web && pnpm typecheck && pnpm test && pnpm build
```

真实 UI 变更还需使用一次性 fixture 执行 `browser:smoke`、`browser:table-smoke` 和
`browser:visual-smoke`。性能优化必须提交可重复基准和 p95 数据，不能只描述“感觉更快”。

## Pull Request 要求

PR 描述包括：领域边界、semantic commands、协议/API 影响、迁移策略、测试命令、性能预算和
已知 Unsupported。破坏性 schema/API 变更必须单独写 ADR，并在 CHANGELOG 标记。不要提交
真实用户文档、凭据、浏览器 profile、构建产物或未审计第三方素材。
