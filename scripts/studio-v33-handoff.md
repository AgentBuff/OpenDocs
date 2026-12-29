# Studio 本机联调切换到 Docs v33

**本说明仅适用于冻结的 v33 程序。** 独立 Docs 已升级为 v35。不能用本说明中的 v33 程序打开升级后的目录。两个版本不共用数据目录。v35 升级见[升级和回退](../RELEASE.md#升级与回退)。本次未操作 18787。

由 Studio 侧操作一次。工作目录为 open-office。除独立网关一节外，以下流程只适用于本机 18787 和下方默认 SQLite 目录。确认已暂停新请求及自动拉起，保留旧可执行文件、启动配置及原密钥。不要在命令行参数、聊天或日志里填写密钥。

如果实例已经切到 v33 和 0037，且健康检查正常，无需重复迁移。下方旧库流程与更新开发构建的步骤分开执行。

## 独立 Docs 网关

本机 15176 和 18789 是另一组服务，使用 `.dev-data/office-sso`，已停写、冷备份、离线升级并切换至 `docs-v35-p1-47`。这次操作没有重启 18787。请勿混用两组数据目录、密钥和启动命令。新版审阅可能写入跨段合并建议，旧版程序无法识别这类记录，回退必须同时恢复备份和配套前后端。

仅在独立服务已停、确认保存、完成备份后，使用下列命令重启这一组。启动器会为独立服务生成新密钥，原网页须重新登录。

```sh
bundle="$PWD/.dev-data/docs-v35-p1-47"
OO_SERVER_BIN="$bundle/oo-server" OFFICE_DIST="$bundle/dist" bash scripts/start-office-sso.sh --no-build
```

## 已升级实例更新开发构建

18787 由 Studio 侧维护，本文未执行切换。`docs-v33-p1-34` 增加正文跨段拖选、紧凑段距和跨段合并修订。首次整版有一项文本框测试落点错误，修正该用例并加入混合块拖选后，整版 1,474 项全部通过。详情见[实测记录](../web/quality/0.1.0-p1.md#整版复验)。下方核验、启动和隔离测试命令使用 `docs-v33-p1-34`，清单摘要为 `24b0e1903fc5b77277b480ed201f645590f38320d62b9b9fc1c722d7c80fa674`。未升级的旧库必须将下方 `--bin-dir` 设为 `.dev-data/docs-v33-p1-34` 并显式传入 `--bundle docs-v33-p1-34` 启动。严禁使用旧程序读取新版合并修订。

更早的历史基线为 `docs-v33-p1-32`，清单摘要为 `11277d6f8b93cef433cba7d82b61f04a7f8c16411c2ccbd8ed71b52418e47b69`。`docs-v33-p1-32` 沿用 v33 数据格式，含合并表格翻译隔离、选区恢复与跨栏修复。`docs-v33-p1-26` 在独立 OAuth 网关下可能出现修订或在线状态请求 401，`docs-v33-p1-27` 尚未加入翻译的目录权限检查。`docs-v33-p1-28` 在部分纸宽上会把 DOCX 预设偏栏读回为自定义比例。新版自定义分栏、智能表成员与关联、列表层级修订都需要配套前后端。版本号相同的旧开发构建不一定认识新字段。Studio 侧安排停写和冷备份，并保留原程序、前端和启动参数。用原服务环境启动前，先在 open-office 下核验所选开发包的文件清单。

```sh
(cd .dev-data/docs-v33-p1-34 &&
  printf '%s  SHA256SUMS\n' 24b0e1903fc5b77277b480ed201f645590f38320d62b9b9fc1c722d7c80fa674 | shasum -a 256 -c - &&
  shasum -a 256 -c SHA256SUMS) &&
sh scripts/start-studio-docs-v33.sh --bundle docs-v33-p1-34
```

启动前会确认端口和数据库未占用，核对原件、历史快照、已登记资源的校验值和数据库完整性。数据目录须为普通目录，校验失败时不会启动服务。该命令只启动后端，前端使用同目录的 `dist`。本机制品按 `VITE_STUDIO_ORIGIN=http://127.0.0.1:5175` 编译，只接收该来源及父窗口发送的嵌入消息。主机名、端口和协议都必须一致。更换来源时，应从同一份代码重建前端，在构建时设置可信的 Studio 来源。不要把共享密钥写入任何 `VITE_*` 变量。不传参数仍选用 `.dev-data/studio-v33-37`。开发包不进 Git，先核实本机目录存在。只在 Studio 侧完成一次启停，不要同时运行两个服务。按下文第 3 步联调。回退时按第 4 步恢复同一时间点的数据与配套程序，保留新写入待核对。

### 在隔离目录复测

下面的命令使用测试用身份、临时端口和临时数据库，不访问联调库。浏览器测试以拦截方式模拟 Studio 父页面，验证编译产物中的握手和报错，同时通过 Office OAuth 网关测试账号调岗、移除、恢复、事件流断开和已打开的正文清空。网关代码位于 `web/scripts/office-oauth.mjs`，不包含在 Rust 可执行文件中。使用独立 Office 网关的部署须同步更新该进程。仍需另行进行真实实例联调。

```sh
bundle="$PWD/.dev-data/docs-v33-p1-34"
OO_SERVER_BIN="$bundle/oo-server" OFFICE_DIST="$bundle/dist" \
  OO_TEST_BROWSER=1 OO_TEST_DIRECTORY=1 OO_TEST_EMBED_ORIGIN=http://127.0.0.1:5175 \
  node --test scripts/test-studio-sso.mjs
```

独立 Office 网关须与前端配套更新。新页面依赖网关注入实时订阅标识，旧页面重新连接时也无法通过新版校验。切换前让编辑者确认保存完成，更新后刷新旧页面并重新登录。用以下命令核对工作区网关和启动脚本，任何一项不匹配时先核对版本。此检查不启动服务。

```sh
# 确认运行时脚本仍与冻结的 v33 构建一致
awk -F= '/^(web\/scripts\/office-oauth.mjs|scripts\/start-office-sso.sh|scripts\/start-studio-docs-v33.sh)=/ {print $2 "  " $1}' "$bundle/BUILD.txt" | shasum -a 256 -c -
# 34 号包冻结时使用的全部脚本，含历史迁移工具和演练用例
(cd "$bundle-checks/v33-tools" && awk -F= '/^(web\/scripts|scripts)\// {print $2 "  " $1}' "$bundle/BUILD.txt" | shasum -a 256 -c -)
```

## 尚未切换的旧库

1. 可先在线演练。以下命令用 SQLite 只读备份和资源副本，演练结果不会替换原目录。实际停机后须重新复制，不能提升演练副本。

```sh
python3 scripts/upgrade-studio-docs.py ../agentbuff-studio/data/office-dev/docs --schema-version 33 --bin-dir .dev-data/docs-v33-p1-34
```

2. Studio 停止原 18787 服务，确认没有任何其他写入者。留足一整份数据库、资源和快照备份所需空间。在已导出原 OO_STUDIO_SECRET 的服务环境依次执行，任一步失败立即停止。

```sh
python3 scripts/upgrade-studio-docs.py ../agentbuff-studio/data/office-dev/docs --schema-version 33 --bin-dir .dev-data/docs-v33-p1-34 --apply &&
sh scripts/start-studio-docs-v33.sh --bundle docs-v33-p1-34
```

脚本用 lsof 检查端口与数据库占用，在同一文件系统的临时目录迁移，检查快照数量、版本、原件和历史快照存在性、登记的资源大小和 SHA-256、SQLite 完整性与外键，保留旧目录为 docs.before-v33-时间戳。两次目录改名之间请勿启动任何进程。启动脚本固定回环地址，清除开发身份头和外部数据库覆盖，前台运行。受限 PDF 预览需 pdftoppm 在 PATH 或配置 OO_PDFTOPPM。

3. 确保嵌入端加载同版前端。在 Studio 中重新打开已有文档，检查正文、历史、附件和权限，使用测试文档验证保存重开、无权限失败提示及注销。确认后再恢复业务写入。仅健康检查通过不能说明 Studio 鉴权正常。
4. 若需回退，先停止新服务并保留整个新目录，确认没有未归档的新写入。将上述原目录恢复为 docs，配套恢复旧服务和旧前端。若切换被中断且 docs 缺失，也先恢复完整原目录。禁止只回退程序，或混用两个版本的库和资源。

本机已在 .dev-data/studio-v33-37 备好调试程序，该目录不进 Git。仅在恢复到配套的 v33 源码修订后，才可使用 `cargo build --locked -p oo-server --bins`，将 target/debug 下的 oo-server、migrate-artifact-schema、rebuild-asset-references 一起放进空的同名目录。不要覆盖正在运行的程序。
