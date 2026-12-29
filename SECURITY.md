# Security policy

## 报告漏洞

请不要在公开 issue 粘贴凭据、用户文档或可复现攻击数据。生产漏洞请通过仓库配置的私密
security advisory / 维护者私下渠道提交，并提供影响范围、复现步骤、版本和修复建议。
维护者会确认收到报告、评估严重性并在修复后发布公告。

## 安全边界

- 当前源码使用 AgentBuff Core OIDC。服务器在 `require_oidc_auth` 核对 Bearer 令牌、应用授权及租户，通过配置的 Core 发行方 `/api/v1/directory/me` 复核账号、活动租户和应用权限。权限变更时拒绝请求并关闭事件流。目录不可用时停止提供受保护数据。仅在可信本机回环或受保护的 HTTPS 环境中配置身份服务。
- 所有受保护接口都必须经过认证中间件和各自的资源权限检查。Core 不信任 `X-OO-User` 或 `X-Studio-User`。用户 ID 只在对应租户内有效。未绑定租户的旧记录保持不可见，迁移须用已核实的账号和租户清单，在离线副本上演练。
- 请勿公开转发本机 Vite 和剪贴板服务。共享主机、代理和隧道场景启动 Vite 前设置 `OO_WPS_PASTE=0`。
- 使用翻译时，正文可能发往 Google 翻译或 MyMemory。不要提交敏感信息。备用服务的查询内容可能被服务方或代理写入请求日志。服务端使用标准输入向 curl 传递原文，禁用用户配置并限制子进程继承的环境变量。启用仅目录成员模式时，非成员的翻译请求返回 403。撤销账号不能收回已发出的内容。
- 冻结包的 Studio 模式需要已认证的可信网关。通过环境变量 OO_STUDIO_SECRET 配置至少 32 个非空白可打印 ASCII 字符的随机密钥。网关必须移除客户端传入的身份头，验证登录后设置 Authorization Bearer 凭据和唯一的正整数 X-Studio-User。只允许网关通过受保护连接访问后端。健康检查不要求凭据。禁止同时使用 OO_TRUST_USER_HEADER。
- API 使用 `If-Match` revision 和 `x-transaction-id` 幂等键；服务端必须校验 artifact kind、
  schema、大小限制和事务边界。
- 导入 DOCX/XLSX/PPTX 时限制 ZIP/XML 解压大小、路径穿越和外部关系；未知能力必须进入结构化
  Unsupported/loss report，禁止静默执行宏或外链。
- 上传资源使用 checksum、原子写入和孤儿回收；日志中不得输出访问令牌、原文内容或个人信息。

## 依赖与披露

运行 `node scripts/dependency-audit.mjs` 执行依赖清单、许可证复核与漏洞扫描。该脚本覆盖**完整
的第三方依赖图**（Cargo.lock 解析出的全部 crate，以及 pnpm-lock.yaml），而不是仅 workspace
成员：

- 许可证：workspace crate 与第三方 crate 都必须声明 license；不在允许列表内的许可证会列出
  供人工复核。
- Rust 漏洞：委托 `cargo audit`（RustSec）。本地需先 `cargo install cargo-audit`。
- JS 漏洞：委托 `pnpm audit`。生产依赖的漏洞会阻断；仅 devDependencies 可达的漏洞只作为警告
  列出，不阻断构建。

CI 以 `OO_REQUIRE_DEPENDENCY_SCANNERS=1` 运行该脚本，此时缺少任一扫描器即视为失败。发现依赖
漏洞时优先升级或隔离；无法立即修复时在 CHANGELOG 和安全公告中记录缓解措施。
