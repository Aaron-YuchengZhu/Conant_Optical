---
name: order-audit
description: Audit optical lens orders from multiple customers via profiles by mapping product names across PO, internal task sheet (merge sheet) and PI/CI invoice, checking same product, quantity match and invoice price correctness. Use for 核价, 品名映射 or PI/PO/二维表 checks. Do not use to create invoices.
---

> 版本：1.1（双路线命令；1.0 基础上新增 PO 极性驱动的镜像侧别检测、1 页极简报告、一键入口；RunId 含所有判定开关）

# 订单三方核查（PO / 二维表 / 发票）

对同一订单的三份单据做核对：客户 PO、内部合并二维表、PI/CI 发票。只回答三件事——**是不是同一个产品、二维表数量是否等于来源单据、发票金额算得对不对**。

标准表是**可选中间层**，不强制、不替代默认流程。需要从已填写的标准表 D 页核对 PI 时，使用 `scripts/standard-audit.ps1`，见 [standard-table](references/standard-table.md)。

## 两条执行路线

统一入口：`scripts/run-audit.ps1`。

| 路线 | 输入 | 核对内容 | 命令模式 |
|---|---|---|---|
| 老路线 | PO + 合并二维表 + PI/CI | 品名映射、二维表 vs PO 数量、PI 金额勾稽 | `-Mode legacy` / `old` |
| 标准表路线 | 已填写标准表 D 页 + PI | 标准表产品汇总 vs PI 数量、PI 金额勾稽 | `-Mode standard` |

需要同一批数据两条路线都跑并生成对照摘要时，用 `-Mode compare`。

## 运行纪律（优先级最高）

1. **每次必须现场重跑** `scripts/audit.ps1` + `scripts/build-report.ps1`。禁止复用上次的 JSON / 报告 / "上次已经核对过"。
2. 即使文件名、订单号、修改时间都没变也要重跑，只有内容 hash 能证明文件没动。
3. 回答必须报本次 **RunId**（`Meta.RunId`）。RunId = 输入文件哈希 + 对照表哈希 + 脚本版本 + **脚本自身 SHA256** + **判定开关**（`-StrictPowerLayout` 等），改脚本或改口径都必变；`-OrderPattern` 只是筛选范围，不进哈希。
4. **基准默认绝不自动更新**：`audit_baseline.json`（文件）与 `mapping.baseline.sha256`（对照表）只有显式 `-AcceptBaseline` / `-AcceptMappingBaseline` 才重建，且必须先经业务确认。
5. **不改业务原始文件**，只读原件、另存结果。
6. **缺文件要报，但「本来就没有 PI」不算缺件**：manifest 里没写 `PI` = 本单不出 PI，价格记 `未核对（本单无 PI）`；写了 `PI` 却找不到才算缺件。PO / 二维表缺失照报。

## 快速开始

```powershell
# 老路线：PO + 二维表 + PI
pwsh run.ps1 -Mode legacy -Root "C:\orders\EU" -Manifest "C:\orders\manifest.json" -OutDir "C:\orders\输出\老路线"

# 标准表路线：D 页 + PI
pwsh run.ps1 -Mode standard -StandardTable "C:\orders\标准表.xlsx" -PI "C:\orders\PI.xlsx" -OutDir "C:\orders\输出\标准表"

# 两条路线都跑，额外生成 comparison.md/json
pwsh run.ps1 -Mode compare -Root "C:\orders\EU" -Manifest "C:\orders\manifest.json" -StandardTable "C:\orders\标准表.xlsx" -PI "C:\orders\PI.xlsx" -OutDir "C:\orders\输出\对比"
```

**最简单用法（用户给测试文件或文件夹 → 直接出报告）**：把要核的 PO / 二维表 / PI 放进一个文件夹，然后
```powershell
pwsh run.ps1 -Mode legacy -Root "C:\orders\这一批" -OutDir "C:\orders\输出"
```
即可在该目录下得到 `legacy\核对报告.xlsx`（一页：运行情况 + 问题清单），无需手工分步。`-Root` 既可以是单文件所在目录，也可以是含多单的文件夹；缺对照表时本单品名记「待确认」，不影响其余核对。

Windows 下也可直接双击/调用命令包装：`run-old.cmd`、`run-standard.cmd`、`run-compare.cmd`，参数与 `run.ps1` 相同。

批跑脚本属于工作区运维工具，不随本 skill 包发布；skill 包核心是上面的统一入口，以及它调用的 `audit.ps1` / `build-report.ps1` / `standard-audit.ps1`。

参数：`-Root` 数据目录（分目录加 `-Recurse`）、`-Manifest` 整理清单、`-Mapping` 对照表、`-U8Mapping`+`-CustomerCode` 无专属对照表时用 U8 总表、`-Out` 输出 JSON。
**默认不传 `-OrderPattern`**；确需限定订单段时才传，且结果里会写明「本次仅检查了哪些段，其余文件未纳入核对」。

## 输入

一个目录 + 三类文件 + 一份品名对照表（`客户信息汇总（中英文对照）.xlsx`，文件名可不同，靠表头识别）。订单号默认 `<客户码2-8位>-<产品线2-4位>-<5-9位数字>`，三份文件靠订单号关联；`minus` / `plus` 只表示负片/正片区间，与价格无关。文件名不统一时**先写 manifest 再核对** → [manifest-guide](references/manifest-guide.md)。

PO 模板：SPH/CYL 矩阵型（行 SPH、列 CYL、底部 `SUB` 合计）、Diameter/Base/Order QTY 明细型（底部 `TOTAL`）、双光 BASE×ADD 矩阵型（表头 `ADD/Base + 202/402/602/802`）、CSV/EDI 列表型 → [quantity-matrix](references/quantity-matrix.md)、[csv-formats](references/csv-formats.md)。

## 判定口径（细则见 references）

- **品名**：精确 → 归一化 → 别名归一 → 去光度段 → 扩展签名 → 4 段签名 → 相似度。前 6 档算「已映射」，相似度档算「近似映射」（待确认）；无对照表/U8 记「未核对」。四方不一致报「品名复核」，只有二维表被改报「二维表品名」。→ [name-mapping](references/name-mapping.md)
- **数量**：老路线唯一跨单据比对是「二维表合计 vs 来源单据（有 PO 用 PO）」。二维表内部小计 vs 明细不等 → 不一致；双光矩阵**逐格**比对；「每套数量」辅助页按品名+数量去重，不累加。另含两项独立语义检查：`光度列符号异常`、`小计与明细光度错位`。HKO 历史镜像模板默认只在有跨列错位证据时升级；全表头审计可显式传 `-StrictPowerLayout`。→ [quantity-matrix](references/quantity-matrix.md)
- **价格**：老路线 `audit.ps1` 会收取发票中的折扣、运费、税等“有金额、无数量、无单价”的调整行，按 `Σ行金额 + Σ调整 ≈ 票面总额` 勾稽，容差 `0.02`；折扣/调整行不参与单行“数量×单价”自检。标准表路线 `standard-audit.ps1` 同样核对 PI 内部算术，但不做标准表与 PI 的逐项单价比对。结论只用 `一致 / 待确认 / 不一致 / 无法核价 / 未核对`。
- **待甄别**不计入异常，只在「待甄别」小节列出。

## 输出

**对话窗口**：贴 `audit_summary.md` 的三段式（结论 / 每单一行需处理 / 请你反馈），再给 Excel。

- 第一段一句话结论（`共 N 单：X 通过 / Y 需处理 / Z 待甄别`），第二段每单一行、只写最关键证据（如「对照表 B69 漏了材质码 MR8」「J 列（光度 0.00）小计 247、明细 19，差 228（小计格 J32）」），第三段一行指引。
- 数量类异常固定三段式：①一句话（双光矩阵几格差几副 / 内部小计与明细不等）②最多 3 条按差额降序（只给光度、小计、明细合计、差额、小计格，如「① 0.00 列：小计 247、明细 19，差 228（J32）」）③「请核对上方 N 处，改完告诉我重跑」。完整格子清单进 Excel 证据页。
- 每条都能定位到 **文件 → 工作表 → 行/列/单元格**；品名异常给四方位置（对照表行/列、PO、PI、二维表）。
- 结尾固定「反馈引导 + 确认清单」（三段式，聊天窗口没有真勾选 UI，不要假装有）：
  1. 要补材料的订单 + 补什么；
  2. 需人工复核的订单，无异议回复「确认无误」，需改直接说明；
  3. 确认清单表（`# | 订单号 | 结论 | 处理选择：确认无误 / 需改单 / 需补材料`），业务复制编号回一句即可。

**Excel 1 页**（`build-report.ps1`）：开头「运行情况」一行（共 N 单 / 有问题 N 单 / 需人工复核 N 单——需人工复核含模糊映射、按规则不一定对错、缺单据，需人工决断），紧接着问题清单，列＝订单号 / 核对环节 / 问题 / 应为 / 实际 / 位置（哪个表 / 哪个 sheet / A1A2 单元格，订单号不重复、不塞长文件名）。按业务员核对流程分组：① 直径归类 → ② 光度正负（该为-填成+、该为+填成-）→ ③ 二维表填位 → ④ 数量金额（应为X实为Y）→ ⑤ 需补充再跑。长文本自动换行，行高自适应。→ [report-output](references/report-output.md)

## 边界

- 只看单据，不做账务判断、不替业务改数；待确认项必须人工确认后才能对外开票。
- 缺对照表 / U8 码时品名记「未核对」并列入「请补充材料」，不要硬猜。
- HKO 老批次 17 单 / 28 单是零差异硬门槛：任何改动都不得让这两批结论变化。

## 参考文档

| 文档 | 什么时候看 |
|---|---|
| [audit-workflow](references/audit-workflow.md) | 全流程、目录约定、批跑与 A/B、验收清单 |
| [quantity-matrix](references/quantity-matrix.md) | 数量矩阵/双光 BASE×ADD/每套数量去重/三段式提示 |
| [name-mapping](references/name-mapping.md) | 品名分级匹配、别名表、证据链、U8、待甄别 |
| [csv-formats](references/csv-formats.md) | CSV/EDI 分隔符、编码、引号、数字标点、多份 PO 合并 |
| [manifest-guide](references/manifest-guide.md) | manifest 字段、PoKey 拆单、PI 豁免、-OrderPattern |
| [baseline](references/baseline.md) | 文件基准/对照表基准、-Accept* 纪律、文件变动 |
| [report-output](references/report-output.md) | 1 页结构（运行情况+问题清单）、业务员核对流程分组、应为/实际、位置简称、换行自适应、摘要模板、对话交付 |
| [standard-table](references/standard-table.md) | 可选标准表入口、D 页最低字段、数量口径与 PI 核验限制 |

## 关键坑

- 本机没有 Python / Node；`.xls` 只能走 Excel COM，`.xlsx` 直接解 zip 读 XML 更稳；写 xlsx 用 OpenXML + zip。
- PowerShell 把 `‘’“”` 当引号，字符串里出现会截断；`@('a'+$x+'b', 0)` 会被逗号拆成多元素。
- `-File` 传参时逗号不拆数组，需自己 `-split '[,;]'`。
