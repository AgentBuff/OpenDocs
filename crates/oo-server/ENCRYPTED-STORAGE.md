# 企业表格的服务端加密存储

当前版本供本地评估。新部署可选加密版服务，覆盖同一实例的所有文档类型。启用整行隐私只改变访问权限。默认开发服务继续使用原有存储格式。

## 使用独立空目录

1. 在密钥管理系统中生成 **64 个随机字节**，以二进制文件只读挂载给服务账号。前后各 32 字节分别用于数据库和对象存储。不要把密钥放在数据目录、源码、镜像、日志、命令行或数据备份内。单独保管恢复副本，丢失密钥无法恢复数据。
2. 选择新的空目录，并确认没有继承指向其他库的 `OO_DATABASE_URL`。保持正常的 Core 登录配置。以下示例使用预先挂载的密钥文件。
3. 启动加密版服务。普通构建遇到密钥配置会报错，加密版服务缺少配置也会拒绝启动。

```bash
cargo build --locked -p oo-server --features encrypted-storage --bin oo-server
OO_DATA_DIR=/srv/office-encrypted \
OO_STORAGE_KEY_FILE=/run/secrets/office-storage \
target/debug/oo-server
```

数据库使用 [SQLCipher](https://www.zetetic.net/sqlcipher/sqlcipher-api/) 的原始密钥接口。表格操作日志、答卷归属、权限和索引随库加密。SQLite 临时表使用内存。对象存储在写入临时文件前使用 [AWS-LC 的 AES-256-GCM](https://docs.rs/aws-lc-rs/latest/aws_lc_rs/aead/struct.RandomizedNonceKey.html) 加密快照和附件，并验证对象路径。对象路径与文件大小仍可见。

## 同机并发写入

同机运行多个进程时，使用相同版本、同一数据目录与默认数据库路径、相同身份和密钥配置。运行期间保留数据目录、空文件 `.oo-write.lock` 和每个工作簿的 `blobs/<id>/artifacts` 目录。更新、回退、迁移、备份和移动目录前先停止所有写进程。不得通过删除锁文件解除等待。

macOS 与 Linux 的本地文件系统需支持目录上的系统锁。普通单格条件提交对工作簿快照目录加排他锁，并持有数据目录写锁文件的共享锁。权限变更与跨表关联校验等操作使用全局排他锁。数据根目录用于协调新写入和正在等待的排他请求。其他系统保留全局排他写入。锁等待超时返回可重试的 503，锁文件异常时拒绝写入。详见[同机工作簿并行复测](../../web/quality/shared-delivery.md#不同工作簿并行填写)。尚未验证多机或网络盘部署。

## 同机共享 Studio 审阅缓存

默认将未发送的选区和待审提案放在单个 Office 进程的内存中。需要让多个进程接力处理 Studio 请求，或在重启后继续审阅时，可以为加密服务设置 `OO_STUDIO_CACHE_DIR`。启用后，选区正文、提示词、来源范围和提案预览等会短暂写入独立的 SQLCipher 库。若企业要求未发送的选区始终留在进程内，请保持该变量未设置。

- 所有进程需使用同一台机器、同版程序、同一数据目录、存储密钥、Core 身份提供方、客户端和访问策略。使用默认数据库路径，不能设置 `OO_DATABASE_URL`。每个进程单独配置监听端口。
- 为服务账号预建独立私有目录，在 Unix 上设置权限 0700。目录放在数据目录之外，例如 `/srv/office-review`，只供该部署使用。所有进程配置同一缓存路径。目录不可用或身份提供方、客户端不一致时启动失败。
- 备份、迁移和恢复 Office 数据时排除缓存。恢复主库、切换身份系统或更换部署时，使用新的空缓存目录。不要还原旧缓存，以免重复出现之前的选区和待审请求。停用的缓存按企业临时数据清理流程处理。
- 选区引用只存摘要，5 分钟内限用一次，待审提案和回执自兑换起共保留 15 分钟。按服务时钟判断过期，启动时和运行中每 30 秒清理过期记录。停机期间清理暂停，过期限制不代表磁盘数据立即物理擦除。已保存的修改仍按 Office 文件的历史规则管理。

[双进程审阅复验](../../web/quality/studio-sheet-review.md#同机跨进程审阅)包含登录身份、重复兑换、并发确认、重启与撤销。当前仅限本机文件系统。

## 从普通库创建加密副本

适用于当前 Core 版的标准本地存储。工具读取同一实例的全部文件、历史、权限、答卷和附件。使用 [SQLCipher 的 sqlcipher_export](https://www.zetetic.net/sqlcipher/sqlcipher-api/#sqlcipher_export) 导出到新数据库，对象使用服务本身的加密读写接口。工具不切换任何服务，也不生成或备份密钥。

1. 先在隔离环境演练。确认离线编辑已同步，停止普通服务和所有写入进程，备份完整数据目录。保留配套普通版程序。旧版数据库先在备份副本上完成[版本升级](migrations/README.md)，核对当前 Core 版迁移记录。数据库连接串指向外部文件、远程对象存储、Studio 版或旧版的密文库均不能直接作为输入。
2. 准备可信的离线源目录，包含已完成检查点的 `open-office.db`、`blobs/` 和可选的 `schema-backup/`。不要混入配置、密钥或其他文件，不使用链接。根目录的 macOS `.DS_Store` 和空的普通文件 `.oo-write.lock` 会忽略。锁文件常驻，不代表进程已停止，复制前仍须确认所有实例都已退出。若存在 `-wal`、`-shm` 或 `-journal`，工具会停止。先用完整备份的独立副本和原版服务恢复，再正常停服，请勿删除这些文件来通过检查。[SQLite WAL 说明](https://www.sqlite.org/wal.html)。
3. 选择源目录以外、尚不存在的目标路径，父目录须已创建且仅允许可信管理员写入。加密副本与源库同时占用磁盘，预留额外空间。内容比较使用内存临时表，大库先测峰值内存。源目录须全程静止。通过上节所述密钥文件运行下列命令，保留现有 Core 身份和租户配置。

```bash
cargo build --locked -p oo-server --features encrypted-storage --bin encrypt-office-copy --bin oo-server
unset OO_DATABASE_URL
export OO_STORAGE_KEY_FILE=/run/secrets/office-storage
target/debug/encrypt-office-copy /srv/office-cold /srv/office-encrypted
```

4. 查看退出码和数量。工具核对迁移记录、SQLite 完整性、外键、表与索引清单、逐表行数及双向记录差集。它检查快照、历史、源文件和附件引用，核对有登记的长度和校验和，然后逐个写入并解密回读对象，包括未登记对象和备份。没有登记校验和的旧文件只能比对复制前后内容。目标从同一父目录的临时目录改名发布。进程被强制中断后，可能遗留 `.office-copy-*` 目录，不能用它启动服务。
5. 使用加密版程序在独立地址验证目标库，禁止在两个副本上同时开放编辑。先检查管理员与两名普通成员的行权限、脱敏显示、历史和下载，再检查附件与一次重启。确认后按部署流程切换应用和数据目录，限制旧库及旧备份的访问。普通开发启动器和普通存储的配套包不能直接加载该加密目录。

```bash
OO_DATA_DIR=/srv/office-encrypted OO_BIND=127.0.0.1:18789 target/debug/oo-server
```

正式开放写入之前可以停止加密服务，恢复原程序、原目录和原配置。加密库接收了新写入后，直接切回旧库会丢失这些变更。应先备份双方数据，核对新增版本，再确定恢复方案。应用只处理已提交到服务端的数据，不能撤回先前的导出、下载和其他副本。

### 复测停服与恢复

在仓库根目录运行。临时服务使用回环地址、模拟 Core 账号和独立密钥。测试身份服务需要 19874 端口空闲。两种构建的可执行文件同名，分开保存。以下命令使用 Cargo 默认输出位置。

```bash
cargo test --locked -p oo-server --features encrypted-storage --test encrypted_copy --test encrypted_storage
cargo build --locked -p oo-server --bin oo-server
cp target/debug/oo-server target/debug/oo-server-plain-test
cargo build --locked -p oo-server --features encrypted-storage --bin oo-server --bin encrypt-office-copy
node web/scripts/test-encrypted-copy.mjs target/debug/oo-server-plain-test target/debug/encrypt-office-copy target/debug/oo-server
```

[三账号演练](../../web/scripts/test-encrypted-copy.mjs)在员工仍订阅通知时发送停止信号。确认退出后复制，比较两个成员看到的本行值和公式、尾号、所有者历史及存储状态。复制前暂停填写，确认加密副本保留可填写列并拒绝暂停期间的写入。再撤回一人、恢复填写并由另一人提交，重启后复查。另有[异常与恢复测试](tests/encrypted_copy.rs)，检查错误密钥、目录冲突、未完成检查点、对象缺失、校验和错误和备份回读。

如需核对两个同版本数据库结构的服务构建，可在上述 Node 命令末尾追加前一版启用加密的服务可执行文件路径。脚本在临时备份副本上用前一版读第 4 版快照，核对可见行、撤权与历史，写入第 5 版后用当前服务重新核对内容与访问范围。该检查仅用于隔离测试，不能证明数据库结构降级兼容。

演练在加密库开放写入前，用普通库的隔离副本验证能够回退并保留暂停状态。加密库撤回一名员工的行分配、继续写入到第 4 版后，停服备份整个目录到独立位置。恢复副本用错误密钥启动失败，换回原密钥后核对行分配、公式、权限和历史。恢复副本继续写入到第 5 版，再打开原加密库仍为第 4 版。只在恢复副本启用临时 Studio 网关用于[身份隔离验证](../../web/quality/tenant-privacy.md)。未对在线业务数据执行切换。

## 恢复与边界

- 在服务完全停止后，备份整个数据目录，保留数据库伴随文件及 `blobs/.oo-key-check`。恢复时保持对象相对路径不变，使用相同构建方式和原密钥。先在隔离环境检查登录、权限、历史版本、读写与附件。
- 仓库内读取数据库和对象的 Rust 维护工具需使用相同特性和密钥。普通 SQLite 工具和明文迁移脚本不适用。此版本未提供旧库原地加密或在线换钥。不要直接替换密钥或混用新旧文件。
- 服务运行时可以解密。文件所有者仍可见全部答卷。网络传输、浏览器中的离线副本、导出文件、外部服务、日志及以前的明文备份需要另行保护。对敏感数据仅在受管设备上测试。开启权限前已经下载的副本无法撤回。
- 加密存储测试使用临时目录与测试密钥。运行 `cargo test --locked -p oo-server --features encrypted-storage --test encrypted_storage` 验证数据库、WAL、快照、重启读取和错钥拒绝。运行 `cargo test --locked -p oo-server --lib storage_cipher` 验证对象路径和内容校验。

## 加密实例离线升级

在完整副本上按照[快照迁移说明](migrations/README.md#artifact-快照升级到-v36)升级。两个维护命令都须以 `--features encrypted-storage` 构建并配置原密钥。迁移工具使用加密对象存储写入并回读 `schema-backup`，保留备份目录的密钥校验文件。旧工具可能已产生明文备份，升级无法追溯保护历史副本。请对旧备份单独核查访问范围，先确认恢复副本可用再处理。

## 隔离验证名单填写与加密状态

在 `web` 目录执行以下命令。关闭同端口的其他测试服务后再运行。测试只使用模拟身份、新临时目录和随机密钥。正常结束后删除临时数据和测试密钥。该流程不会开启现有服务的存储加密。

```sh
OO_E2E_ENCRYPTED=1 pnpm test:e2e:sheets spreadsheet/roster.spec.ts spreadsheet/roster-inputs.spec.ts spreadsheet/roster-validation.spec.ts spreadsheet/validation.spec.ts spreadsheet/roster-concurrency.spec.ts spreadsheet/search.spec.ts spreadsheet/print.spec.ts:108 spreadsheet/protection.spec.ts:479 --workers=2 --timeout=110000
```

名单用例检查所有者面板和权限接口中的存储状态、员工视野和在线撤权。填写范围用例核对工号和合计锁定，暂停与恢复时的查看和写入权限。数据验证用例检查员工只能看到自己行的选项，在线收回权限时关闭日历。并发用例检查同版填写与权限事件。查找用例还会在分配收回时复查已打开的结果。去掉环境变量可在默认测试库复测未加密提示。

### 个人排序与行权限联动

在 `web` 目录使用同一套隔离环境复测。命令使用测试身份并启动独立服务，关闭后会清理临时库和密钥。

```sh
OO_E2E_ENCRYPTED=1 pnpm test:e2e:sheets spreadsheet/personal-filter.spec.ts spreadsheet/roster.spec.ts spreadsheet/roster-concurrency.spec.ts spreadsheet/privacy-masks.spec.ts spreadsheet/protection.spec.ts spreadsheet/range-window.spec.ts spreadsheet/row-formula.spec.ts spreadsheet/roster-pointing.spec.ts spreadsheet/roster-validation.spec.ts spreadsheet/search.spec.ts --workers=2 --timeout=110000 -g '个人排序|仅含排序|隐私填写后关闭|先锁定后分享|名单填写默认隐藏|24 个账号|六位指定编辑者|整行隐私开启后|同时认领空行|个人多级排序|选区窗口随源表隐私|名单填写前检查|row-formula\.spec|roster-pointing\.spec|名单成员替换同行公式|roster-validation\.spec'
```

核对只读成员可以重新打开自己的排序、发布筛选不会调整其他成员的行序，以及开启名单后已打开的个人排序失效。多级排序测试覆盖公式结果、拼音、自定义序列和颜色。名单测试核对同行公式、跨行引用、合并格，以及确认期间工作表版本变化时是否阻止提交。并发测试分别检查六人同时提交与 24 个账号接收权限变化。

### 批量粘贴、尾号和 Excel 下载

在 `web` 目录运行以下检查。使用合成号码、独立临时库和测试账号。用例会写系统剪贴板，建议使用专门的测试环境。

```sh
OO_E2E_ENCRYPTED=1 pnpm test:e2e:sheets spreadsheet/roster-paste.spec.ts spreadsheet/roster-export.spec.ts spreadsheet/roster-pointing.spec.ts spreadsheet/roster-concurrency.spec.ts spreadsheet/privacy-masks.spec.ts spreadsheet/roster-validation.spec.ts spreadsheet/row-formula.spec.ts spreadsheet/validation.spec.ts spreadsheet/protection.spec.ts spreadsheet/search.spec.ts spreadsheet/roster.spec.ts --workers=2 --timeout=110000 -g 'roster-paste\.spec|roster-export\.spec|roster-pointing\.spec|roster-concurrency\.spec|privacy-masks\.spec|roster-validation\.spec|row-formula\.spec|名单内员工|混合选区不能|名单成员替换|名单员工仅可|先锁定后分享|同时认领空行'
```

检查两名填写者粘贴有前导零的工号、18 位号码、手机、金额和同行公式，授权后检查末四位。分别下载两份当前 Excel，读取解压后的工作表内容，核对自己的号码与他人号码、公式的可见范围。再次以所有者身份下载并严格重导，对比单元格值和公式。下载的 Excel 文件不继承本服务的权限或存储加密。
