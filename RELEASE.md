# AgentBuff Office 0.1.0-alpha.1

首个开发者预览版面向本机试用。建议创建独立数据目录，只导入可信文件的副本。文档、表格、演示、脑图和白板共用 Artifact 存储，各自使用独立引擎。旧版 15176 网关使用第 47 号包和 v35 快照。前端、后端和数据目录必须配套。复杂 Office 文件的排版和功能可能有差异，导入和导出时请查看损失报告并保留原件。

## 从源码启动

当前共享源码使用 AgentBuff Core OIDC、数据库 0040 和 v36 Artifact 快照。第 47 至 49 号 Studio 冻结包仍使用数据库 0037 和 v35 Artifact 快照。请始终使用配套源码、程序与独立数据目录，不要将当前 Core 程序直接指向 Studio 冻结包或未经迁移的旧目录。

[本机封版分支](.dev-data/0.1.0-studio-freeze/README.md)为 `release/0.1.0-studio`，提交 `04671a6`。[第 49 号运行包](.dev-data/0.1.0-studio-49/README.md)包含配套网关和启动脚本。第 47 号的粘贴网关缺少目标权限复核，升级须同时更新前端和网关。不要用下方 Core 的启动命令替换 Studio 配套服务。

准备稳定版 Rust（建议 1.96）、wasm-pack 0.15、Node.js 22.22.2 或 24.15 以上的 LTS 补丁版本、pnpm 10.33.0。安装依赖和首次构建需要联网。每个终端从仓库根目录开始。

在终端一启动服务，默认数据目录是 ./data。下面的示例使用新的预览目录。

同一目录的所有写入进程须使用带[进程间写锁](web/quality/shared-delivery.md#2027-01-01-同机双进程协作)的配套版本。升级前停掉所有旧写入进程并备份。旧版不识别写锁，混用会有覆盖同一版本快照的风险。运行时保留数据目录下的空文件 `.oo-write.lock`，不要删除或替换。当前仅在同机本地文件系统验证双进程。

```bash
rustup target add wasm32-unknown-unknown
CORE_ISSUER=http://127.0.0.1:18000 OO_DATA_DIR=./.dev-data/core-preview cargo run --locked -p oo-server
```

在终端二启动前端。pnpm dev 会先编译三套 WASM。

```bash
cd web
pnpm install --frozen-lockfile
pnpm dev
```

打开 <http://127.0.0.1:5174>。可通过 <http://127.0.0.1:8787/api/health> 检查服务。需要完整本地字体时，在仓库根目录运行以下两条命令。字体文件不随源码包分发。

```bash
python3 web/scripts/fonts/acquire.py
python3 web/scripts/fonts/verify.py
```

上述命令需要单独运行的 Core 身份服务，默认地址为 `http://127.0.0.1:18000`。使用已登记的 `agentbuff-office` 客户端登录。账号需具有 office 权限和非空租户 ID。Core 还需开放配套的 `/api/v1/directory/me`。受保护请求和事件流会在线复核当前身份，目录不可用时拒绝访问。切换租户后重新授权才能取得新租户的会话。仅在本机监听回环地址。请勿使用调试身份头或向其他机器开放本机代理。

在线服务默认使用 [SQLite WAL](https://sqlite.org/wal.html)，数据库和连接须在同一台主机上，使用本地磁盘。WAL 模式会保留在数据库中。离线工具沿用已有模式。若存储环境不支持 WAL，可将 `OO_SQLITE_JOURNAL_MODE` 设为 `delete`。切换前请先停服并完整备份数据库、附属日志和 blobs，避免仅复制运行中的 `.db` 文件。

受限 PDF 预览依赖 Poppler 的 `pdftoppm`。部署到 PATH 或配置 `OO_PDFTOPPM` 为可执行文件路径，建议以受限账户运行并限制资源。缺少渲染工具时预览会报错，不会降级发送原件。水印和单页图片不能阻止屏幕截图。

## 升级与回退

**Core 新库**使用独立空目录。0038 和 0039 会给文件、私人目录和共享空间增加租户字段。旧库中未绑定租户的记录保留但不可见，未完成可信映射前请勿将旧库交给 Core 启动。参见[数据库迁移说明](crates/oo-server/migrations/README.md#0038-与-0039-的-core-租户范围)。

### Core 加密副本

普通库完成版本升级后，可按[旧库复制和回退说明](crates/oo-server/ENCRYPTED-STORAGE.md#从普通库创建加密副本)离线创建独立加密目录。需要单独构建加密版 API，配置独立密钥。普通服务和 Studio 冻结包不能直接接管加密目录。上线前核对权限、快照、附件、导出和重启读写。

### Core 离线演练（历史 0039 / v35 租户归属工具）

下方命令是 `ab7885c` 对应的历史演练，不适用于当前 0040 / v36 迁移器。`stage-core-tenants.py` 仍校验 0039 和 v35 输出，不得用当前源码编译的迁移器直接运行这一步。

在独立的 v35 冷备上使用 `ab7885c` 配套工具演练，原程序和原目录保持不变。历史支持的输入数据库为 0037、0038 和 0039，要求原库已完成 SQLite 检查点。当前 0040 / v36 的离线升级参见[迁移说明](crates/oo-server/migrations/README.md#0040-个人筛选视图)，须在完成归属核对的独立副本上另行验证，不能据此认为 0040 冷备已经被旧租户工具支持。清单须由有权限核对账号和租户归属的人员确认，不能只凭同名账号或数字相同推断身份。

```bash
cargo build --locked -p oo-server --bin migrate-artifact-schema
python3 -I -B scripts/stage-core-tenants.py ./cold-v35 ./core-rehearsal \
  --manifest ./reviewed-tenants.json --migrator ./target/debug/migrate-artifact-schema
```

清单为 JSON，`databaseSha256` 是冷备中 `open-office.db` 的 SHA-256 十六进制摘要。`verifiedSubjects` 按租户 ID 列出已核实的用户 ID 数组。`artifacts`、`artifact_folders` 和 `artifact_spaces` 分别将每个文件、私人文件夹和共享空间 ID 映射到租户 ID。所有 ID 使用字符串，空表仍需提供空对象。工具仅绑定租户，保留原账号 ID 和不可变历史。旧账号 ID 需要改写时，或多租户共用旧组织目录时，先完成独立的身份与组织迁移核对。工具不会自动切换或合并两个目录的新增编辑。

使用真实 Core 测试时，先准备配套的 Core H2 测试 JAR、JDK 21、构建后的前后端及 Chromium。进入 web 目录，用 `TEST_CORE_JAR` 指定该 JAR 后运行 `node --test scripts/test-core-login.mjs`。测试只监听回环地址，使用登记的 IPv4 5174 回调，私有 H2 库与临时 Office 数据目录在退出时清理。若同时指定 `TEST_PREVIOUS_SERVER` 为第 49 号包后端、`TEST_CORE_MIGRATOR` 为新迁移工具，还会演练旧数据升级及原库回退。

三端联调回归可同时设置 `TEST_STUDIO_JAR` 和 `TEST_STUDIO_DIST`，指定 Studio 的 H2 应用和已构建的前端目录。测试使用 IPv4 5174 和 5175 两个回调地址，请在这两个端口空闲时执行。它会检查同一浏览器从 Office 进入 Studio 时能否免密登录，并比对两个客户端的用户标识。另设 `TEST_STUDIO_OFFICE_BIN` 指向支持 Studio 私有协议的可执行文件时，测试还会在临时目录中启动草稿服务，验证匿名请求被拒绝，以及 Studio 能生成并保存 DOCX。

Core 首次访问自动跳转到统一登录页。主动退出时，其他打开的 Office 标签页也应停在退出页，刷新后不得自动发起授权。再次点击登录后才开始新会话。验收包含已登录的深链接、两个租户来回切换、停用和恢复、移除成员后空闲工作台清空，以及退出期间迟到的登录响应。详见[隔离记录](.dev-data/0.1.0-core-session-checks/README.md)。

### Studio 冻结包的升级与回退

本节下列命令只适用于 Studio 配套源码和数据库 0037。

[v33 联调切换说明](scripts/studio-v33-handoff.md)仅供冻结版使用。当前源码编译出的 v35 不得直接指向 v33 或 v34 联调目录。Studio 的 18787 仍由 Studio 侧使用原配置管理。

新建空目录可跳过本节。旧版数据库迁移和 Artifact 快照迁移分开执行。数据库迁移至 0037，快照由 v33、v34 等旧版本通过离线工具升级至 v35。v34 正文图片默认保持单独一行，若已含新版 wrapSide 字段则拒绝迁移。原有表格文字保持不变，旧快照中的对象替代字符不会被解释成图片。迁移不接受旧单元格中预先写入的 images 字段。

1. 先在所有使用过的浏览器中同步离线草稿，保留原始文件，停止旧服务和垃圾回收。备份完整数据目录，包含 SQLite 数据库、日志和 blobs，保留旧版程序。先在**备份的副本**上演练。
2. 以下命令假设副本位于 ./upgrade-copy，且数据库为其下的 open-office.db。若设置了独立 OO_DATABASE_URL，须先把配套数据库的停机副本放在此路径，工具按目录定位数据库。不要让演练连接原库。
3. 检查预览输出后再执行写入。任一步失败都要停止，保留错误记录。检查历史版本、附件下载、撤销和导出，再在停机窗口按相同流程升级正式使用的副本。

```bash
cargo run --locked -p oo-server --bin migrate-artifact-schema -- ./upgrade-copy
cargo run --locked -p oo-server --bin migrate-artifact-schema -- ./upgrade-copy --apply
cargo run --locked -p oo-server --bin rebuild-asset-references -- ./upgrade-copy --apply
cargo run --locked -p oo-server --bin migrate-artifact-schema -- ./upgrade-copy
```

**v34 原件与快照校验。** 第 42 号候选包起，接口读取原件和快照前检查归属、类型、长度和 SHA-256。写入时，版本、引用和校验记录在同一事务中提交。先用配套的目录工具在副本核验，避免旧数据缺少登记导致接口拒读。普通 v33 快照经离线迁移后会登记新校验值。历史版本没有旧校验值时，迁移不能证明升级前的内容没有受损，应先与已知良好的备份核对。

早期 v34 包中有些编辑版本没有校验记录。从 v34 升级到 v35 前，缺少登记的历史快照会阻止切换。只有已经确认过来源的独立冷备才能用于补登记。以下命令在临时副本演练，完成后不会切换目录。用实际的独立备份替换示例路径。切勿将待核验的文件再复制一份充当可信备份。

```bash
python3 -I scripts/upgrade-studio-docs.py ./upgrade-copy \
  --schema-version 35 --bin-dir .dev-data/docs-v35-p1-45 \
  --trusted-backup ./known-good-backup
```

补登记只处理缺失的原件或快照校验记录。要求相同对象路径下的备份文件与待核验文件逐字节相同，已有登记不会被覆盖。没有可信备份或出现不一致时停止切换，保留原程序和原目录。演练通过后仍需停服，使用同一组参数加 `--apply`，然后去掉 `--trusted-backup` 和 `--apply` 改用 `--verify`。停服期间保持所有写入进程关闭。两次停机检查之间如果发现目录变化，工具会放弃切换，需重新核对与备份。

使用 Studio 目录工具时，v35 必须显式提供 `--schema-version 35`，并以 `--bin-dir` 指向同一份 v35 程序目录。省略该参数仍按 v33 验证。不加 `--apply` 只在临时目录演练，加 `--verify` 仅在停机后核验。切换时会保留 `docs.before-v35-时间戳`。专用启动器 `scripts/start-studio-docs-v35.sh` 必须指定配套包名并由 Studio 侧持有原密钥，禁止混用两组联调端口和数据库。

回退时先停止新服务，另存升级后的目录，将旧程序指向升级前同一时间点的数据库和 blobs。只恢复 schema-backup 中的 JSON 不能回退整套数据。回退不会合并升级后的新编辑。详见[迁移记录](crates/oo-server/migrations/README.md)。

## WPS 图文与嵌套表格

**Mac 本机直贴**　在 WPS 文字复制图文后回到 Office，直接按 ⌘V 或用右键菜单粘贴。表格和浮动图片可能需要确认。需要本机 Swift 编译器。无需额外运行剪贴板脚本。

- 当前 Core 源码通过上述 `pnpm dev` 或编辑器的 Vite preview 启动。浏览器和 API 均须为本机 HTTP 回环地址，API 使用 `127.0.0.1` 或 `[::1]`。首次授权粘贴时编译只读组件，编译后再核对权限。纯静态托管没有本机读取接口。共享主机、反向代理或隧道环境启动前请导出 `OO_WPS_PASTE=0`。
- 第 48 和 49 号 Studio 包使用其配套源码内的 `scripts/start-office-sso.sh`，关闭选项为 `OFFICE_WPS_PASTE=0`。当前 Core 源码中的旧启动器会在打开数据库前退出。
- 在 Mac 上构建 Core 后端和前端后，使用 Node 24 在 web 目录运行 `node --test scripts/test-core-wps.mjs`。测试使用本机临时身份签发器、独立数据库、私有剪贴板和 Chromium。此测试不操作桌面 WPS。可通过 `OO_SERVER_BIN` 和 `OFFICE_DIST` 指定构建产物。

浏览器可能只能看到图片的临时路径。本次粘贴缺少图片和公开 RTF 时，登录后的本机页面向同源网关发送原始 HTML 的 SHA-256 摘要和目标文档 ID。网关核对来源、登录会话和页面上下文。读取本机 WPS 格式前及返回图文前，均须通过目标文档的所有者或编辑者权限检查。组件核对摘要、复制代次、数量和尺寸，不监听复制，不改写剪贴板，不读取 HTML 指向的临时文件。图片仍经现有文档权限与附件接口保存。无法核对时停止粘贴并保留选区。

第 47 号包的旧网关未单独检查目标文档的编辑权限。升级时请将新版 Office 网关与前端一起切换。旧标签页缺少目标文档 ID，须先保存内容，再刷新页面并重新登录。仅更新网关或仅刷新浏览器都无法完成升级。

**其他环境**　没有 Swift 编译器、使用远程网页或浏览器不能取得匹配的 HTML 时，可从工作台直接导入 DOCX。需要在 Mac 上单独转换选区时，仍可选用以下工具。

- **单次转换**　从 WPS 复制后运行 `swift scripts/wps-clipboard.swift`，再回到 Office 粘贴。执行后立即退出。
- **限时转换**　打开 [WPS 限时转换](scripts/wps-clipboard-session.command)，选定浏览器。也可以运行 `swift scripts/wps-clipboard.swift --session chrome`。在 10 分钟内，每次在 WPS 复制图文后直接切到指定浏览器，等待转换完成再按 ⌘V 或右键粘贴。中途切到其他应用时本次复制不转换。按 Control+C 提前结束。该功能对所选浏览器的所有标签页生效。

在 macOS 15.7.5、WPS 文字 12.1.26046 和 Chrome for Testing 151 上验证了单次和限时转换。其余浏览器尚未实测。工具不访问临时图片路径，不上传内容。转换后剪贴板的 HTML 会包含图片，其他可读格式会尽量保留。需要原样粘回 WPS 时请重新复制。上述两个改写剪贴板的手动模式均不会随服务启动。运行 `swift -D TEST scripts/wps-clipboard.swift` 会使用独立剪贴板，不读写系统通用剪贴板。

普通导入时，DOCX 嵌套表格展开为一张可编辑表格。原嵌套层级和部分行列尺寸无法还原，报告列出 `tableStructure`。原件可从导入报告下载，编辑后导出得到展开后的表格。严格导入在写入前拒绝该转换。嵌套最多 8 层，展开后最多 100 行、20 列，超过限制会拒绝整份导入。适用样本见[图文验收记录](web/quality/0.1.0-p1.md#外部剪贴板)。

## 发布前验收

在干净检出中安装依赖和字体，准备 rustfmt、Clippy、cargo-audit。进入 web 之前的命令在根目录执行。Office 已包含[共享界面包源码](CONTRIBUTING.md#更新共享界面包)。独立验收使用锁文件安装，不需要访问相邻的 `packages` 目录。

发布前核对 `scripts/release-check.mjs` 的 `needsReview`。2027-01-01 的本地检查列出 `webpki-root-certs 1.0.12` 使用的 `CDLA-Permissive-2.0`，仍待人工复核。

```bash
node scripts/release-check.mjs
cargo test --locked --workspace --no-fail-fast
cargo test --locked --release -p oo-whiteboard --lib -- --ignored perf_spatial_query_bounds_candidates_at_10k --nocapture
cargo clippy --locked --workspace --all-targets -- -D warnings
cargo build --locked -p oo-server --bins
node --test scripts/test-release-restore.mjs scripts/studio-pair.test.mjs
cd web
pnpm install --frozen-lockfile
pnpm typecheck
pnpm architecture:check
pnpm contract:check
pnpm check:tencent-ribbon
node --test scripts/toolbar-evidence.test.mjs scripts/p1-results.test.mjs
pnpm test
pnpm build
pnpm exec playwright install chromium
pnpm test:e2e --project=chromium
```

表格与协作专项在 `pnpm build` 后使用产物目录、临时签名身份、独立密钥及加密库。按[独立构建记录](web/quality/standalone-build.md)执行，与普通浏览器检查错开端口。该项已加入质量工作流，仍需查看目标提交的远端结果。

在 `web` 目录运行 `pnpm test:e2e:p1` 可单独验证 [P1 逐项清单](web/quality/0.1.0-p1.md)关联的测试文件。该指令对本地测试进程启用隔离身份，关闭自动重试。候选版本仍要运行上面的完整浏览器测试。

本机已有校验清单的 v35 联调包可在仓库根目录直接复验。仅使用自己构建或已核实来源的制品。将示例名称换成实际目录名。脚本使用临时数据目录、回环地址和测试身份，已有服务占用端口时终止。首行会输出报告目录。常规模式使用 8788 和 15979，强制水印模式使用 15896 和 15986。两种模式均不重建制品，开始和结束时检验文件清单，按测试编号、文件名、行号和名称校验结果。报告目录内含测试数据和截图，按本机数据规则保管。

```bash
node web/scripts/test-candidate.mjs docs-v35-p1-46 list
node web/scripts/test-candidate.mjs docs-v35-p1-46 full
node web/scripts/test-candidate.mjs docs-v35-p1-46 watermark
```

用 `python3 scripts/verify-pdf-replacement.py "$reports/run.json"` 检查本机可信的完整 Playwright 报告。需 pypdf 6.21.4 和 Poppler 的 pdftoppm。脚本检查六份 PDF 的文字顺序、字形嵌入、表单值、重填和底图，须保留 JSON 中的附件。

在装有 LibreOffice 的机器上，用 `python3 scripts/verify-pdf-office.py "$reports/run.json"` 复核本机可信的完整回归报告。`reports` 指向 full 模式输出的目录。脚本用独立配置打开由合成 PDF 转换的六个文件，检查文字、合并范围和旋转方向。用 `python3 scripts/verify-cell-office.py "$reports/run.json"` 对同次合成表格附件进行 DOCX → ODT → DOCX 转换，检查单元格、图片数量和大小、文字位置及替代文本。用 `python3 scripts/verify-picture-office.py --right-wrap "$reports/run.json"` 回读原生和右键两种粘贴路径下的四份正文图文样本，核对段落、图片尺寸、相对偏移、右侧环绕和说明。第 48 号及更早的报告仅含两份正文图片样本，复查时去掉 `--right-wrap`。独立 Office 登录需同步更新网关，详见[联调切换说明](scripts/studio-v33-handoff.md)。

如果需要核对本轮 P1 结果，在同一份构建下收集清单和执行报告。以下命令从 `web` 运行。多批次执行时，将最后一条命令中的运行报告替换为各批次互不重叠的 JSON 文件。校验脚本核对用例、首次执行结果和重复情况，无法判定构建来源，需单独记录制品标识。

```bash
pnpm build:wasm
reports=$(mktemp -d)
PLAYWRIGHT_JSON_OUTPUT_FILE="$reports/plan.json" node scripts/p1-regression.mjs --list --reporter=json
PLAYWRIGHT_JSON_OUTPUT_FILE="$reports/run.json" node scripts/p1-regression.mjs --reporter=list,json
node scripts/p1-results.mjs "$reports/plan.json" "$reports/run.json"
```

[封版评估](web/quality/0.1.0-readiness.md)区分本地验证、菜单对照和双端同内容执行。恢复演练只操作临时目录，测试停机备份、迁移副本、历史版本、原件与附件、DOCX 导出再导入和独立回退副本。升级和回退后分别重发原事务与过期写入，检查事务幂等、版本冲突和历史完整性。真实升级还需用受支持的旧版本数据和原程序单独演练。

当前源码的恢复演练使用本机临时签名身份或独立的 Studio 测试密钥，验证 v36 同版本备份及回退。脚本 `scripts/start-studio-docs-v36.sh` 仅供已有 v36 快照和 0040 数据库的本机配套演练。须提供 `OO_STUDIO_SECRET`、已验收副本的绝对路径 `OO_STUDIO_V36_DATA_DIR` 和显式参数 `--bundle docs-v36-p1-NN`。启动前核对制品版本、迁移记录、租户字段和文件完整性。旧版固定入口未变。此脚本不承担旧库迁移或账号归属转换。Python 离线校验仅适用于普通 SQLite 和明文对象目录，加密存储请按[专用恢复流程](crates/oo-server/ENCRYPTED-STORAGE.md)执行。

从仓库根目录运行 `node --test scripts/test-release-restore.mjs` 时，默认用当前二进制创建并回退样本。跨版本演练需先准备旧版可执行文件，设置 `OO_PREVIOUS_SERVER` 指向该文件的绝对路径。脚本在临时目录中用旧程序建库和验证回退，用当前程序迁移和读取副本。检查输出同时含有预期的升级版本和回退版本。请勿将数据目录用作该变量的值。

启用 Studio 时，准备好相邻 Studio 项目及登录页依赖，在仓库根目录执行 `OO_TEST_BROWSER=1 OO_TEST_DIRECTORY=1 node --test scripts/test-studio-sso.mjs`。浏览器测试使用 Studio 登录页与模拟的上游接口，发布前还要用配套的 Studio 实例复核会话过期、切换账号和未保存的内容。

本地配套版本复验时，先用下列命令在新目录记录 Studio 输入，再运行实际联调。脚本读取与测试相同的 `AGENTBUFF_STUDIO_DIR` 和 `STUDIO_TEST_JAR`，记录 JAR、OAuth、登录入口、登录插图、TypeScript 配置、依赖清单和前端源码摘要，不保存文件内容。旧记录未覆盖配置和插图，请使用相应源码包内的脚本复核历史记录。第二次执行时若内容变化，须按新组合重新验证。仅有摘要无法证明线上部署使用了同一组文件。请从可信记录独立核对初始摘要。

```bash
pair_dir=$(mktemp -d)
node scripts/studio-pair.mjs > "$pair_dir/studio-pair.json" &&
  OO_TEST_BROWSER=1 OO_TEST_DIRECTORY=1 node --test scripts/test-studio-sso.mjs &&
  OO_TEST_BROWSER=1 node --test scripts/test-studio-directory.mjs &&
  node scripts/studio-pair.mjs --check "$pair_dir/studio-pair.json"
```

上述命令需要 JDK 21、Studio 依赖和可启动的本地 JAR，详见下文的隔离测试说明。指定候选包时，将 `OO_SERVER_BIN` 和 `OFFICE_DIST` 同时设为该包内程序与 dist 目录的绝对路径。

CI 在独立的 Linux 任务运行强制水印测试，普通分片继续验证未开启全局强制水印的角色权限。离线回退检查使用本次构建，跨版本检查另行提供已核实的旧程序。

默认浏览器测试使用 8788、15175、19874 三个回环端口，启动临时 Office 服务、前端和 Core 签名测试目录。测试结束后清理数据目录。强制水印与普通权限分开执行。当前源码测试不接受旧身份头。冻结包联调仍按旧版配套脚本执行。截图基线使用 macOS 系统字体，CI 在 macOS 上做视觉对比，其余浏览器用例分四组在 Linux 上运行。使用一次性样本检查离线重连、并发保存、历史恢复、迁移失败回退、导入导出和性能。核对变更记录与已知限制后再创建标签。

在本机测试服务中新建一次性空白文档。回到仓库根目录，替换下面的文档 ID，再验证过期写入返回 409 且快照不变。

```bash
OO_ARTIFACT_ID=临时文档ID node scripts/fault-injection.mjs
```

## 已知限制

- 不提供独立的公网用户登录和生产可用性承诺。仅在受信任环境中试用。
- 预览版仍可能引入不兼容的模型更新。请勿使用唯一副本或重要业务数据。
- RustSec 将当前依赖中的 chrono、rustybuzz、ttf-parser 标为停止维护。需跟踪上游或评估替换，扫描结果会随公告库更新。

## 组织强制水印

服务启动时设置 `OO_ENFORCE_WATERMARK=1` 可对整个部署启用账号水印，默认关闭。启用后，所有者和编辑者也受约束。文件和空间设置不能取消强制水印。服务端拒绝下载源文件、未标记的 Office 文件、历史原件和非媒体附件。查看者还须具备复制权限。

在页面选择「下载水印 PDF」，用下载的文件打印。下载使用服务端已保存的版本，生成前后都会检查版本和权限。表格仅导出值。每页重新渲染为带账号水印的图片，文字不可搜索、选中或复制，排版可能与编辑器不同。上限为 200 页和 96 MiB，渲染超时为 120 秒。失败时不会退回原件。普通部署仍可按文件或空间设置显示水印，屏幕水印本身不禁止原格式导出。

部署机须安装 Poppler 的 `pdftoppm`，文档、工作表和演示还需要 LibreOffice 及相应字体。可通过 `OO_PDFTOPPM` 和 `OO_SOFFICE_BIN` 指定可执行文件。测试还会调用 `pdfinfo`。在 web 目录运行 `pnpm test:e2e:watermark`，使用独立数据目录。请勿与使用相同测试端口的普通回归同时运行。

水印用于标明来源。获得查看权限的用户仍能看到内容和内嵌媒体，无法阻止截屏或手工转录。切换策略不会追回已下载的文件或清除已有的离线副本。

## Studio 登录与目录限制

### 从 Studio 同步组织

[目录同步脚本](scripts/sync-studio-directory.py)直接调用 Studio 的 `/api/system/orgs`、`/api/system/tenants/all` 和 `/api/system/users`。使用仅有 `system:org:list`、`system:tenant:list` 和 `system:user:list` 查询权限的有效 Studio 会话。把该会话的 `satoken` 放在当前用户持有、权限为 0600 的普通文件里。请勿将令牌写入命令参数或日志。这个文件与 Office 服务间密钥、Office 浏览器 Cookie 分开管理。

```sh
# Python 3.9+，macOS 或 Linux。ROOT_ID 是 Studio 根组织数字 ID，可重复指定 --root。
python3 scripts/sync-studio-directory.py --origin "$STUDIO_ORIGIN" --root "$ROOT_ID" --token-file "$TOKEN_FILE"
# 首次接入使用新的专用输出文件，父目录只允许部署账号写入。
python3 scripts/sync-studio-directory.py --origin "$STUDIO_ORIGIN" --root "$ROOT_ID" --token-file "$TOKEN_FILE" --output "$OFFICE_DIRECTORY_FILE"
```

- 不带 `--output` 仅核验。使用 HTTPS，临时本机测试支持 HTTP 回环 IP。每轮取两份完整结果，比对通过后原子替换，单次同步最多 10 万名用户。可由部署机定时调用，另配服务端文件刷新间隔。撤权延迟包含两段间隔和请求时间。
- 根组织显式选入，部门向上查找父级。仅同步启用用户，排除未分配部门、已禁用租户和租户关系不一致的用户。组织范围标识包含租户和根组织 ID。根组织直属账号单独成组。不会将 Studio 管理员自动设为转交审批人。已有手工名单需要先核对范围标识和授权，直接改用不同标识会移除原有范围授权。
- 单次模式遇到令牌过期、上游数据不完整、两次结果不同或结构冲突时退出非零。同步失败时旧权限可能继续有效，须监控退出码、令牌续期和服务端刷新日志。全部成员停用后，只有明确传入 `--allow-empty` 才发布空名单。启用该选项会允许撤销全部组织授权。仅成员模式开启后，空名单也会阻止所有账号访问。
- 隔离联调使用 JDK 21、Node 24、已构建的前后端和相邻 Studio 工程的 H2 JAR。运行 `node --test scripts/test-studio-directory.mjs`。可通过 `STUDIO_TEST_JAR`、`AGENTBUFF_STUDIO_DIR`、`OO_SERVER_BIN` 和 `OFFICE_DIST` 指定制品。测试创建临时 H2 库和 Office 数据目录，使用随机本机端口，结束后删除测试数据。加 `OO_TEST_BROWSER=1` 可由三个实际 H2 账号通过父部门授权测试多人修订，输入法候选过程由 Chromium 模拟。

### 系统拼音和多人修订

在上面的隔离联调环境中，安装 web 锁定的 Playwright 及 Chromium，使用支持隔离网桥的 Docker。以下命令以本机第 42 号包为例。构建镜像时只传入 Dockerfile。

```sh
docker build -t open-office-ime:bookworm - < scripts/ime/Dockerfile
export OO_IME_EVIDENCE="$(mktemp -d)"
OO_SERVER_BIN="$PWD/.dev-data/docs-v35-p1-45/oo-server" \
OFFICE_DIST="$PWD/.dev-data/docs-v35-p1-45/dist" \
OO_TEST_BROWSER=1 OO_TEST_SYSTEM_IME=1 node --test scripts/test-studio-directory.mjs
```

每轮使用新的证据目录。三账号子测试在独立的 Debian 桌面内使用 X11 键盘事件和 Fcitx5 拼音，先打 `xia` 取消，再打 `shengxia` 选第 4 项“盛夏”。词库更新后如排序变化，请核对候选截图和实际选词。检查输出的 `xia.png`、`shengxia.png`、`committed.png`、`composition.json` 及测试结果。桌面只经 Playwright 连接临时 Office 网关，不挂载主机桌面、剪贴板和用户目录。此项只覆盖 Linux 的该输入法组合。

系统剪贴板验收可在同一命令中加 `OO_TEST_SYSTEM_CLIPBOARD=1`。测试在第二个临时桌面提供合成的 Word HTML、PNG 和 RTF，用 Shift 加方向键反选两段，分别从右键菜单和系统快捷键粘贴。核对取消、图片上传、撤销重做和重开前后的快照。浏览器只向键盘粘贴开放 RTF 时，右键缺图应提示改用键盘并保留原文。成功时证据目录包含 `paste-menu.png` 和 `paste-keyboard.png`。此项不能替代桌面 Word 真机验收。

### 持续同步

已完成首次核验和发布的部署，可让进程管理器运行以下命令。已有定时任务时只选一种方式，避免两个进程竞争发布。

```sh
python3 scripts/sync-studio-directory.py --origin "$STUDIO_ORIGIN" --root "$ROOT_ID" \
  --token-file "$TOKEN_FILE" --output "$OFFICE_DIRECTORY_FILE" \
  --interval-seconds 60 --timeout-seconds 45
```

- 持续模式启动即同步，每轮结束后等待指定秒数再开始，取值 1 到 86400。进程持有输出父目录的独占锁，建议单独建目录。启动参数或锁冲突导致进程退出。每轮失败会写入标准错误并在下一轮重试，须监控上次成功发布的时间。
- 每轮重读令牌文件。续期时由部署方在相同目录用仅本人可读写的临时文件原子替换。同步脚本不会自行登录或续签 Studio 令牌。
- `--timeout-seconds` 限制两次完整读取的总时间，取值 1 到 3600，持续模式默认 60 秒。单次模式也可指定。持续模式自动续期未变化的名单，失败不会改动文件。有效期需为同步间隔、读取、原子发布和服务器刷新留出余量。不要把间隔当作实际撤权延迟。

### 目录过期保护

对使用定时同步的独立部署，可设置 `OFFICE_DIRECTORY_MEMBERS_ONLY=1`、`OFFICE_DIRECTORY_REFRESH_SECONDS=10` 和 `OFFICE_DIRECTORY_MAX_AGE_SECONDS=300`。直接启动 Rust 服务使用对应的 `OO_` 前缀。示例允许名单最多使用 5 分钟，实际按同步频率、上游延迟和撤权要求确定。有效期须大于刷新间隔，默认不启用。

- 在上方带 `--output` 的同步命令末尾追加 `--renew-unchanged`。仅在两轮完整核验一致后重新发布文件，即使内容相同也刷新发布时间。先成功发布一次，再启动服务，并在到期前定期重复同步。
- 同步失败不会续期。禁止用 `touch`、重新复制旧名单或取消成员限制来处理过期告警。确保只有受信任的部署用户可写该目录，并核对时钟。监控同步退出码、上次成功时间和 API 503 错误码 `directory_expired`。健康检查只用于进程存活探测。
- 启动时名单过期会拒绝启动。运行中过期将暂停需要身份的访问，包括文件所有者，事件流在下次权限检查时关闭。核对令牌和上游状态后重新同步，已运行的服务在下次读取成功后恢复。对已禁用账号和已移除的组织授权，应继续拒绝访问。未启用有效期时仍沿用上次成功发布的权限。
- 浏览器收到 `503 directory_expired` 后卸载工作区的列表和搜索结果，隐藏文件及弹窗。工作区点“重新核对”会重新加载。编辑页可留在当前标签等待复核，或点“重新核对”。同一会话仍有原权限时可继续编辑，明确拒绝访问会移除文件内容。重新加载或离开可能丢失未同步的输入。页面隐藏无法收回先前已经送达客户端的数据，断网期间浏览器也可能收不到过期通知。

### 配置服务端

通过 `scripts/start-office-sso.sh` 启动独立 Office 时，用 `OFFICE_DIRECTORY_FILE`、`OFFICE_DIRECTORY_REFRESH_SECONDS`、`OFFICE_DIRECTORY_MEMBERS_ONLY`、`OFFICE_ENFORCE_WATERMARK` 分别配置名单路径、同步间隔、仅允许名单内成员访问和组织强制水印。独立服务不继承 Studio 内嵌草稿服务的同名 OO 配置。

直接启动服务时对应的目录开关为 `OO_DIRECTORY_FILE`、`OO_DIRECTORY_REFRESH_SECONDS` 和 `OO_DIRECTORY_MEMBERS_ONLY`。最后一项默认关闭，开启时填 1，须先备好所有允许访问的账号。Studio 身份按 `studio-数字ID` 写入。请用同一文件系统上的临时文件原子替换，格式和离职处置见[组织目录](docs/architecture.md)。名单同步失败会保留上一次成功授权，配置有效期后仅在期限内可用。移除账号会阻止后续访问，已有文件归属和直授记录保留，重新添加同一账号会恢复访问。

Studio 内嵌文件库通过原格式导出发布文件，当前中继未开放水印 PDF 下载。请勿在该草稿实例上开启强制水印，原格式发布会被拒绝。上述强制水印测试覆盖独立 Office 服务。
