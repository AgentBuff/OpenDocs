# 企业填报的身份与访问验收

2027-01-01 在 Office `667644f` 基础上的本地工作区复验。Core `adc0879` 和 Studio `294cb7a0` 用于核对接口。测试使用隔离的 Office 服务、临时密钥、合成数据和模拟身份目录。没有连接真实企业租户。

## 谁能看到哪一行

样本含一行公开表头、两行员工编号。所有者将两行分别分配给甲、乙。两人都有直接编辑权限，第三位成员只有查看权限。启用名单前，所有者曾在甲的行上批注并提及甲。

| 身份或操作 | 当前表格、CSV、普通及仅值 XLSX | 历史、分享与批注 |
| --- | --- | --- |
| 文件所有者 | 表头及两行 | 可查看版本、历史导出和单元格历史，可管理直接成员 |
| 甲或乙 | 表头和本人的一行 | 无权查看版本、历史导出或单元格历史。分享面板仅显示本人的直接授权，不可给其他人授权 |
| 只读成员 | 仅表头 | 无权查看上述历史或添加成员 |
| 同租户但未获文件授权的租户管理员 | 读取快照返回 403 | 管理员身份未自动授予文件权限 |
| 另一租户的同号所有者、编辑者或只读成员，均带租户管理员角色 | 列表与通知不出现测试文件，直接读取和导出返回 403 | 查看历史、批注、改授权和撤权均返回 403 |
| 移除甲的文件权限 | 已打开的表格和未提交输入框退出，后续读取和导出返回 403 | 单独重新授予编辑权限后，旧行仍隐藏。所有者看到的原值未被草稿覆盖 |

普通成员无法通过旧批注、通知预览或当前导出读取样本中的旧批注。隐私行不能新增批注。另用单列隐私样本验证，普通编辑者在公开列使用 @ 时，候选列表只提供所有者。取消隐私后恢复原有直接成员和候选列表。公开区已经写入的文字和公开讨论仍按各自权限展示，不能把整份工作簿当作匿名问卷。

## 如何判定身份

- [Office 身份校验](../../crates/oo-server/src/auth.rs)使用 Core 签名令牌的 `tid` 和 `sub`，在远程目录模式下还会核对 `/api/v1/directory/me` 返回的当前租户、用户与 Office 授权。旧令牌所属租户和目录不一致时，本次样本返回 `403 core_access_revoked`。分享对象须在调用者所属租户的有效成员列表内。
- [旧版 Studio 服务网关](../../crates/oo-server/src/studio.rs)需要单独启用。当前 Studio 的 `DocsHttpClient` 发送服务凭据和数字用户 ID，默认映射到租户 `studio`、用户 `studio-<数字>`。隔离恢复服务中，网关用户 42 创建了文件。Core 测试租户的 `42` 和 `studio-42` 都不能读取该文件。网关用户更换租户也不能读取原文件。
- [问 Studio](studio-sheet-review.md)使用当前 Core 身份和一次性引用。上述两套身份没有自动合并。旧文件归属迁移、真实网关和正式目录切换仍需独立验收。

## 复测与保护范围

- [浏览器与接口测试](../apps/editor/e2e/spreadsheet/tenant-privacy.spec.ts)使用两个测试租户。测试解压两种 XLSX 并逐项检查编号，另检查 13 个受保护读取入口在成功、无权和未登录时均返回单一的 `Cache-Control: private, no-store`。该指令不删除先前已保存的下载、截图或离线副本。
- [服务端回归](../../crates/oo-server/tests/api/spreadsheet_privacy.rs)验证隐私开关前后直接成员、公开列提及和所有者权限。[加密恢复演练](../../crates/oo-server/ENCRYPTED-STORAGE.md#复测停服与恢复)覆盖停服、回退、错误密钥和从备份继续写入。服务端存储加密覆盖已配置实例的数据库与对象目录，未给用户下载的文件加密。
- 从 Office 仓库根目录执行以下命令。浏览器测试使用仓库的签名测试配置，需要 Chromium、已构建的 WASM 和空闲的本地测试端口。本次验收使用相同身份配置、临时加密数据目录与预构建的服务端及前端。

```sh
cargo test --locked -p oo-server --features encrypted-storage --lib --test api --test encrypted_copy --test encrypted_storage
cd web
OO_E2E_ENCRYPTED=1 pnpm exec playwright test -c playwright.sheets.config.ts spreadsheet/tenant-privacy.spec.ts
```

### 通知列表与并发撤权

并行跑名单隔离和文件清理时，曾有一次通知列表返回 404。检查发现，列表检索与批注可见性复核之间存在时间差。此时若文件已删除或取消分享，旧实现会把单个文件的错误作为整页结果返回。

[通知处理](../../crates/oo-server/src/artifact_notifications.rs)现在会复核目录成员资格，再移除本页同一文件的通知，继续读取其余可见消息。目录过期、会话失效和数据库异常仍会返回错误。测试覆盖单个文件失效和全局错误的区分。2027-01-01 在加密隔离环境下使用 4 个并行进程，将租户隐私用例重复 5 轮，20 项全部通过。并行测试无法保证每次都命中相同的删除时刻。

```sh
OO_E2E_ENCRYPTED=1 pnpm exec playwright test -c playwright.sheets.config.ts \
  spreadsheet/tenant-privacy.spec.ts --workers=4 --fully-parallel --repeat-each=5
```

## 2027-01-01 受保护表格的浏览器副本

此前共享成员使用在线读取，文件所有者打开隐私表格时仍会把包含填报原文的快照写入浏览器。首次用合成数据复测，在整行隐私表和从普通表切换为隐私列的表格中都读到了原文。现由[服务端快照投影](../../crates/oo-server/src/artifact_routes/sheet_snapshot.rs)在解除所有者的显示限制前判断能否生成离线副本。

| 工作簿和身份 | 当前页行为 | 断网刷新 |
| --- | --- | --- |
| 普通工作簿所有者，快照明确允许离线 | 维持按账号隔离的离线副本、输入草稿和待同步事务 | 有有效登录和离线资格时可恢复 |
| 开启隐私列、整行隐私、区域保护或强制水印的工作簿所有者 | 不自动保存新的单元格内容、公式输入或快照到本机。断网后暂存于当前页面 | 显示联网提示，恢复网络后重新核对身份与权限 |
| 工作簿内含收集表结果 | 整份工作簿不保存离线副本，其他工作表也遵循此限制 | 需联网打开 |
| 共享成员 | 按服务器核准的范围读取，断网隐藏表格 | 需联网核对权限 |

### 升级和操作注意事项

- 配套升级服务端和网页，网关应透传当前快照的 `X-Office-Offline-Copy` 响应头。只有 `owner` 允许网页生成表格离线副本。收到 `deny`、其他值或缺少该头时，当前表格不自动落盘。旧页面不识别新响应头，升级时应先同步，再重新加载网页。
- 打开或切换到受保护表格后，同账号下已同步的该表副本会清理，当前页不再写入新副本。取消保护后需要联网重新打开才恢复离线功能。若当前页显示“不保存离线副本”，请在刷新、关闭、退出或登录过期之前联网完成同步。只在内存中的修改无法跨页面恢复。
- 切换之前未完成的事务、未确认的输入、重做内容和无法识别的旧草稿可能仍在本机。原账号应处理完这些内容。离线设备无法及时得知其他设备切换了隐私设置。此措施不加密普通工作簿浏览器存储，也不清除历史下载、截图、未归属的旧记录或其他终端的副本。服务端加密仍须单独配置。

### 复验

[浏览器回归](../apps/editor/e2e/spreadsheet/private-storage.spec.ts)使用合成内容，核对浏览器存储和服务端快照。对整行隐私、在线切换隐私列、网关未返回许可三个场景，同时观察 Web Storage 写入，检查是否短暂写入新内容。另测普通文件所有者和只读成员的响应头、未另开整行隐私的收集答卷、切换前后的两次断网填写。两次提交分别产生第 2、3 版。双标签页测试阻断第二页的权限配置请求，第一页收到变更后，第二页也停止自动持久化。解除保护后，重新打开的页面恢复离线资格，未重开的页面仍保持限制。

使用 Office `667644f` 加本地修改、临时签名身份、隔离加密存储和 Chromium。三套 WASM 均已重建。服务端库、API、文件接口和表格引擎库测试分别通过 122、135、39、215 项。前端通过 1,563 项测试、类型检查、构建、架构和协议检查。生产前端 `index-BCFdcGH9.js` 在独立入口通过 74 项、临时网关通过 30 项，其中有共用用例。

增加页面内离开确认后，前端 `index-Csr7AAit.js` 的应用缓存版本为 `c71f3ff3c53525b5`。独立入口 29 项复测全部通过，覆盖受保护工作簿、转交、登录过期和离线协作。网关复验了取消离开后继续同步和双标签页两项。另以 `OO_ENFORCE_WATERMARK=1` 验证[强制水印下的所有者](../apps/editor/integration/enforced-watermark.spec.ts)能在线查看，工作簿内容和新增输入不出现在浏览器存储中。没有替换常驻服务、启动包或正式网关。

从 Office 的 web 目录运行，两个入口依次执行。需要本地 Chromium 和工作区的网关。

```sh
pnpm build:wasm
pnpm exec vitest run offlineArtifactSession sessionDeadline accountStorage
work="$(mktemp -d)"
pnpm --filter @open-office/editor exec vite build --config vite.sheets.config.ts --outDir "$work/dist"
OO_SHEET_PROFILE=1 OO_E2E_ENCRYPTED=1 OO_COLLAB_DIST="$work/dist" \
  pnpm exec playwright test -c playwright.sheets.config.ts spreadsheet/private-storage.spec.ts --trace=off
OO_E2E_ENCRYPTED=1 pnpm exec playwright test -c playwright.gateway-offline.config.ts spreadsheet/private-storage.spec.ts --trace=off
```
