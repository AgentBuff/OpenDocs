# XLSX 原生透视表互操作验收

2027-01-01 · Office `667644f` 本地工作区 · 未发布

## 用户现在可以做什么

在「插入 → 透视表」选择一至八层行分组和零至八层列分组，生成后下载 XLSX。支持的表格会同时输出原生透视表、缓存和工作表单元格，并保留 AgentBuff 定义。需要并排列出金额和占比时，先放原值，再添加占比。给透视表下方预留一行，便于其他软件重排标题。

- 支持求和、计数、平均值、最大值、最小值。可映射的显示方式包括原值、总计占比、行占比、列占比、指数、累计值、差异、差异百分比、基准项占比。逐项的桌面 Excel 验收仍待完成。
- 在新工作表中创建单层透视表，首次选择与行列分组不同的筛选字段时，默认勾选「显示报表筛选行」。第一行显示字段与单选值、已选项数或全部，第二行留空。两行都计入覆盖检查、移动与撤销。旧表保持原布局。若筛选的是行或列分组本身，关闭此选项可用隐藏成员保存筛选。
- 行列共用同一个分组字段、未预留筛选行的独立筛选、父级占比、累计占比、排名，以及同一字段的比较值在原值之前等情况保留普通结果和 AgentBuff 扩展。列分组下方紧邻内容时也采用这一处理，避免 Calc 多生成的表头挤占后续数据。
- 源表头需可区分，明细不能有整行空白，公式需有可用的缓存值，分组成员需与输出位置一一匹配。每本工作簿为原生映射最多处理 100 万个源格、256 张透视表，缓存与表定义合计限 64 MiB，单部件限 16 MiB。未能映射的表仍能在 AgentBuff 编辑。
- 直接重导本产品导出的文件可使用严格模式。第三方另存剥离扩展时，使用普通导入恢复工作表来源、分组、排序和支持的指标。导入报告会提示缓存、标题与布局差异，严格模式会拒绝有损导入。若保留的扩展与原生表冲突，严格模式拒绝，普通导入保留扩展并提示未处理部件。
- 缓存只含导出投影中选定范围的明细。导入不会把第三方缓存当成新明细填回工作表。报表筛选只改变汇总，拥有完整导出权限的人能在下载后切换筛选、读取其他获准明细。企业收集应使用成员行权限和导出限制。
- 普通导入可恢复一个报表筛选字段或一个行列分组上的成员筛选。按[微软的报表筛选字段规则](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/a7a4a735-5351-4b3f-b1d3-8bafcd09dc23)，单选先查字段中对应位置的项，再找缓存成员。多选读取各项的隐藏状态。多个独立条件、外部数据源或含混的位置关系不自动转换。表上方的字段名与预留区域不符合预期时，刷新范围不向上延伸。

## 独立工具验证

用 [ECMA-376 第 4 部分](https://ecma-international.org/publications-and-standards/standards/ecma-376/)第 5 版中的 Transitional `sml.xsd` 核验五个样本。每份工作簿的 8 个 SpreadsheetML 部件均通过。部件关系参考[微软的透视表结构说明](https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/working-with-pivottables)，相邻项编码参考[微软的 dataField 说明](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/0736556b-ddde-42e4-ba59-40410c5735c2)。

在 LibreOffice Calc 26.2.4.2 中，每份样本都识别到一张可刷新的透视表。把第一张表 D2 从 100 改为 200 并刷新，结果如下。

| 样本 | 检查位置 | 修改前 | 刷新后 |
| --- | --- | --- | --- |
| pivot-sum.xlsx | 销售总额 | 500 | 600 |
| pivot-column-share.xlsx | 华东占 B 产品销售额的比例 | 40.00% | 57.14% |
| pivot-series.xlsx | 华东 A 相对 B 的差异百分比 | 100.00% | 0.00% |
| pivot-series.xlsx | 按地区累计的销售总额 | 500 | 600 |
| report-single.xlsx | 仅线上渠道 | 150 | 250 |
| report-multi.xlsx | 线上与分销渠道 | 300 | 400 |

**已知差异**。Calc 对列分组多显示一行标题。第三份样本没有华北 A 产品记录，AgentBuff 在该交叉点留空，Calc 显示 −100.00% 和延续的累计值 200。企业汇报中应复核缺项的含义。五份样本未在 Microsoft Excel 或腾讯文档中直接打开，XML 校验及 Calc 结果不证明这两款软件表现相同。

openpyxl 3.1.5 读取并另存五份样本，移除了 AgentBuff 扩展，均保留了原生表、四条缓存记录和指标。第三份另存文件经 AgentBuff 普通导入后，浏览器恢复指定产品 B 和按地区累计，改源数据、刷新、重新加载后仍为 600。两份筛选样本均验证了原件严格导入、去掉扩展后普通导入以及另存后普通导入。三条路径的筛选字段、选中成员与输出区域一致。另在适配器中验证 Calc 创建的行汇总、交叉表和双指标表能恢复字段。

## 多层行列与逐层小计

按完整分组路径匹配结果，华东和华北的「线上」各有自己的汇总。稀疏分组不补齐不存在的组合，只有开启小计的父级才会写出小计项。相邻项共用前缀的编码参考[微软的行项目说明](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.rowitem?view=openxml-3.0.1)。成员与「小计」标记冲突、结果与源分组不匹配时，仅保留结果和扩展。

新增四份工作簿，共 29 个 SpreadsheetML 部件通过同一份 XSD 校验。Calc 每份均识别一张透视表。前三份的源区域是第二张表 B3:I10，筛选已确认订单，保留六笔。最后一份由 Chromium 创建并从服务端下载。

| 样本 | 分组与小计 | 修改明细 | Calc 总额 | Calc 平均值 |
| --- | --- | --- | --- | --- |
| layers.xlsx | 行列各两层，均关闭小计 | D4 从 100 改为 400 | 600 → 900 | 100 → 150 |
| subtotals.xlsx | 行列各两层，均开启小计 | 同上 | 600 → 900 | 100 → 150 |
| selective.xlsx | 行列各三层，仅行第一层与列第二层小计 | 同上 | 600 → 900 | 100 → 150 |
| browser-nested.xlsx | 地区与渠道、产品与季度，双指标 | D2 从 100 改为 400 | 500 → 800 | 125 → 200 |

两份开启行小计的样本中，华东小计从 300 变为 600，平均值从 100 变为 200。Calc 比原布局多一行标题。浏览器样本中，Calc 显示源字段名「渠道」「季度」，华东组里「线上」排在「门店」前，和 AgentBuff 的别名与顺序有差异。桌面 Excel 和腾讯文档尚待同样本复验。

前三份经 openpyxl 3.1.5 另存后，普通导入能恢复分组、筛选、逐层小计、汇总方式和指标别名，再次改变源数据可复算。可在仓库根目录执行以下步骤。

```sh
export OO_NESTED_PIVOT_OUT="$(mktemp -d)"
cargo test --locked -p oo-xlsx nested_dimensions_roundtrip
python3 - <<'RESAVE'
import os
from pathlib import Path
import openpyxl
root = Path(os.environ["OO_NESTED_PIVOT_OUT"])
for name in ("layers", "subtotals", "selective"):
    book = openpyxl.load_workbook(root / (name + ".xlsx"))
    book.save(root / (name + "-external.xlsx"))
RESAVE
OO_NESTED_PIVOT_RESAVED="$OO_NESTED_PIVOT_OUT" cargo test --locked -p oo-xlsx nested_dimensions_roundtrip
```

浏览器样本分别执行原件严格重导、移除扩展后普通导入和 openpyxl 另存后普通导入。后两份都将 D2 从 100 改为 200，刷新后总额为 600，重新打开平均值为 150。复验另存流程时，先保留 Playwright 多层行列用例输出的 `browser-nested.xlsx`，用 openpyxl 另存，将 `OO_PIVOT_NESTED_RESAVED` 设为副本绝对路径并重跑该用例。

## 回归入口

- [XLSX 测试](../../crates/oo-xlsx/src/pivots/native_tests.rs)覆盖特殊字符、非 A1 起点、跨表引用、基准项顺序、多个透视表与图表和链接共存、被改变的缓存、非法引用与保护相邻内容。
- [隐私投影测试](../../crates/oo-server/src/spreadsheet_protection.rs)验证完整文件有缓存，受限投影移除明细、跨表结果、定义和缓存，保留公开单元格。[浏览器测试](../apps/editor/e2e/spreadsheet/pivot.spec.ts)以所有者和受限编辑者实际下载并解包普通版、仅值版。
- 运行下列命令复验。常规用例会自行移除扩展。另存用例需将 `OO_PIVOT_RESAVED` 指向将该套件输出的 `pivot-series.xlsx` 用 openpyxl 实际载入并另存的副本。可将 `OO_PIVOT_FILTER_DIR` 指向含 `report-single-external.xlsx` 和 `report-multi-external.xlsx` 的目录，这两份文件分别由对应的原件用 openpyxl 另存。

```sh
cargo test --locked -p oo-xlsx
cargo test --locked -p oo-server --features encrypted-storage --lib restricted_export_removes_native_pivot_caches
cd web
pnpm typecheck
OO_E2E_ENCRYPTED=1 pnpm exec playwright test -c playwright.sheets.config.ts spreadsheet/pivot.spec.ts
```
