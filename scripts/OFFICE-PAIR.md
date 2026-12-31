# 本机安装与验收 Office 两种版本

|用途|前端和 API|身份|数据|
|---|---|---|---|
|独立 Office|5174 和 8787|Core OIDC 公共客户端 agentbuff-office|本仓库 .dev-data/core-local，0040|
|Studio 内嵌 Docs 第 49 包|15175 和 18788|Studio 后端代签，密钥仅供两个后端|工作区 .agentbuff-local/studio-docs，0037|

本地只监听 127.0.0.1。Frame 使用 5177。两个数据目录不可重叠。请在工作区根目录执行下列命令。独立版需要当前仓库、Cargo、wasm-pack 和已安装依赖的 pnpm 工作区。Studio 版需要已交付的 49 号压缩包，不能用 47 号包或其他构建替代。脚本不下载包，也不会向已存在的目录覆盖安装。

```sh
pair=agentbuff-office/scripts/office-pair.py
runtime="$PWD/.agentbuff-local/office-runtime"
python3 "$pair" install studio "$runtime/studio-49" --archive "$AGENTBUFF_DOCS_ARCHIVE"
python3 "$pair" install core "$runtime/core-40"
```

从独立版 0039、快照 v36 升级时，先停服，保留原数据目录和匹配的旧包、启动脚本与配置。在 agentbuff-office 内对完整的普通存储副本执行 `cargo run --locked -p oo-server --bin migrate-artifact-schema -- <副本目录> --apply`。这一步会建个人筛选视图表，已有 v36 快照不变。核对副本完整性及迁移记录后再切换目录和版本。加密存储另见[加密部署说明](../crates/oo-server/ENCRYPTED-STORAGE.md)。

支持尾号显示的构建仍使用 0040 和快照 v36。脱敏规则保存在 `spreadsheet_protections.privacy_json`，只有所有者明确保存后才写入。旧服务会拒绝无法识别的规则。若需降级，先在新版中逐一移除尾号显示规则，确认仍开启原有隐私填写，或恢复与旧包匹配的整套备份。不要清空隐私配置字段。

从首次可信构建的输出记录 Core 的 SHA256SUMS 摘要并保存在包外。下次启动用记录值验证。Studio 包和清单的摘要已固定在安装脚本里。此路径为本机联调用的 Rust debug 二进制加 Vite 构建产物，不代表已签名的分发包。

```sh
export AGENTBUFF_OFFICE_DIR="$runtime/core-40"
export AGENTBUFF_OFFICE_PIN="<首次构建输出的清单摘要>"
python3 "$pair" verify core "$AGENTBUFF_OFFICE_DIR" --pin "$AGENTBUFF_OFFICE_PIN"
python3 "$pair" verify studio "$runtime/studio-49"
./agentbuff restart office docs
```

本机可以在工作区 .agentbuff-local/office-release.json 中保存配置，权限设为 0600。内容形如 `{"directory":"core-40","pin":"<首次构建输出的清单摘要>"}`。目录名相对于 office-runtime。环境变量优先。指定包时，启动器只校验该包，重建需另选空目录并更新目录与摘要。新旧两端一起重启，避免只换前端或后端。首次启动 docs 也可由 AGENTBUFF_DOCS_ARCHIVE 自动安装，AGENTBUFF_DOCS_DIR 可重定向到已校验的 49 号 runtime。

使用源码开发时运行 `AGENTBUFF_OFFICE_DIR= ./agentbuff restart office --build`。无固定配置时这也是默认模式。启动前在临时库上检查独立版身份和自动创建的结构。已有库不符时停止，先离线迁移。不要用清空文件、互换目录或放宽签名检查来启动。

## 复验

- 账号回归使用本机测试租户的管理员和不同的普通成员。用私有环境设置 AGENTBUFF_TEST_PASSWORD、OFFICE_TEST_MEMBER、OFFICE_TEST_PASSWORD，管理员用户名可设置 OFFICE_TEST_ADMIN。运行 `node agentbuff-office/web/scripts/office-core-live.mjs`。需要 Core、Studio 和独立 Office。会留下合成文件，结束时撤销临时共享。可设置 CHROME_EXE。
- 在已启动的 Studio 里，AGENTBUFF_TEST_ADMIN 和 AGENTBUFF_TEST_PASSWORD 指向待测账号。运行 `OFFICE_QUICK_CREATE=1 node agentbuff-studio/web-react/scripts/office-live.mjs`。可设置 OFFICE_EVIDENCE 保存截图。测试会创建新会话、材料与版本。
- 隔离 H2 回归使用独立随机 Core 端口、临时库和 5174 回调。先释放 5174，设置 TEST_CORE_JAR、OO_SERVER_BIN 和 OFFICE_DIST 为本次构建的绝对路径，运行 `node --test agentbuff-office/web/scripts/test-core-login.mjs`。完成后恢复 office-web。停用与移除成员仅作用于临时库。
- 离线演练只接受停机的明文 SQLite 存档。执行 `python3 agentbuff-office/scripts/o03-recovery.py --source "$OFFLINE_COPY" --legacy "$runtime/studio-49/oo-server" --core "$AGENTBUFF_OFFICE_DIR/oo-server"`。保留输出摘要。勿把任何运行中的目录作为源。
