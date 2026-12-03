# 全流程 / 识别顺序 / 单据字段

## 1. 端到端流程

1. 选择路线：`run-audit.ps1 -Mode legacy|standard|compare`。老路线需要目录 + 三类单据；标准表路线需要已填写标准表 D 页 + PI；compare 同时跑两条路线并生成对照摘要。
2. 老路线执行 `audit.ps1 -Root … [-Manifest …] [-Mapping …] [-U8Mapping … -CustomerCode …] -Out r.json`
   → 产出 `r.json`（结论/问题/文件/映射）+ 同目录 `audit_summary.md` + `audit_runs.log`；首次生成 `audit_baseline.json`。
3. 老路线执行 `build-report.ps1 -Data r.json -Out 核对报告.xlsx` → 1 个 worksheet（核对报告：开头运行情况 + 问题清单，按业务员核对流程分组，长文本换行自适应）；标准表路线执行 `standard-audit.ps1` → JSON + Markdown。
4. 把 summary 三段式 + 报告交给业务；业务反馈后改单再重跑，报新的 RunId。
5. 工作区批量：`.batch\run-batch.ps1`（逐单 r.json + index.json）；一键现场重跑：`run-all.ps1`；HKO 回归：`compare-regress.ps1`。这些是运维脚本，不随 skill 包发布。

## 2. 识别顺序（不假设客户码/文件名/行列位置）

| 对象 | 识别顺序 |
|---|---|
| 对照表 | `-Mapping` → 文件名含 `客户信息汇总`/`对照表`/`价目`/`mapping` → 扫描 xlsx 找同时含「客户来单品名」与「发票品名」两个表头的文件 |
| 订单号 | 文件名匹配 `-OrderPattern`（默认 `[A-Za-z]{2,8}-[A-Za-z]{2,4}-\d{5,9}`）→ 内容里 `P/O Number` / `订单编号` / `Order No` |
| PI | 文件名 `PI-` / `Invoice` / `发票` → 内容含 `Description` + `Quantity` + `Unit Price` |
| PO | 文件名含 `FOR` / `Purchase` / `PO-` / `采购订单` → 内容含 `Product Type` + `Quantity` |
| 内部二维表 | 文件名含 `合并二维表` / `任务单` / `二维表` → 内容含 `有度片任务单` 或 `订单编号` + `直径` |

客户代码只是订单号第一段，不参与逻辑；**换客户不改代码**，只有订单号结构完全不同才传 `-OrderPattern`（传了必须在输出里写明「仅检查了哪些段」）。

## 3. 对照表（客户信息汇总（中英文对照）.xlsx）

同一 sheet 两段：第一部分表头 A 列 `客户来单品名`（A 客户来单品名 / B 公司品名 / C remark / D 单价/副 / E 单价/片 / F 包装）；第二部分表头 `发票品名`（A 发票品名 / B 对应中文品种）。

- 第一部分 = 表头1 之后、表头2 之前；第二部分 = 表头2 到末尾。
- 价格列可能是数字/空/0/`#VALUE!`，只作参考，**不参与自动核价**。
- 同一公司品名对应多个客户品名时，用 PO 品名匹配第一部分，不要用公司品名反查。
- 品名格内可能用换行写多个写法（`\n` 分隔），两段都要按单元格内换行拆分。

## 4. PO（客户采购订单）

标签与值同行相邻单元格；`Order Date` / `Delivery Date` 多为 Excel 序列号（按 `1899-12-30` 加天数），也可能是文本，两种都兼容。数量取前导数字（`77PCS` → 77）。

模板 A `SPH/CYL 矩阵型`：行 SPH、列 CYL、格子片数、底部 `SUB` 行；`Quantity` = 矩阵和 = `SUB` 和。最右侧常另有行小计，**不要整表盲目求和**（会翻倍）。

模板 B `Diameter/Base/Order QTY 明细型`：每行 `Diameter + Base + Order QTY`，`TOTAL` 行合计。`Base` 是模糊基弯（`151`≈`150`、`201`→`200`），只用于生产分档，**不是产品型号也不是数量**。

模板 C `双光 BASE×ADD 矩阵型`：表头 `ADD/Base | 202 | 402 | 602 | 802 | TOTAL`，行首是该 ADD 百分比（`300` = +3.00），格子是片数，`TOT` 行合计；`202/402/602/802` 分别对应 BASE 200/400/600/800（`%100==2` 时减 2）。详见 [quantity-matrix](quantity-matrix.md)。

模板 D `CSV/EDI 列表型`：见 [csv-formats](csv-formats.md)。`PO` 字段可写成数组，逐份解析后数量合并。

本批 17 单 PO `Quantity`、PI 数量、任务单数量全部 1:1，没有 ×2/×4 换算；出现「按套/四片装」需业务确认乘数后再加规则，脚本不做隐式换算。

## 5. 内部合并二维表（MXZ-*-* 合并二维表*（780）.xls）

OLE 二进制，只能 Excel COM。一单多 sheet（分单），sheet 名是内部品名截断（31 字符、`#` 前缀、`/`→`_`、末尾 `...`）。

前 8 行是表头区，标签在左、值在右（2–3 列合并）：R2 `有度片任务单`；R3 `订单编号：`（带 `分单N`，关联时只取主干）；R4 `客户名称：`；R5 `直径：`（内部品名）+ `单位：片` + `数量：`；R6 起矩阵。

- 标签全角 `：`/半角 `:` 都要兼容，比较前 `TrimEnd(':','：')`。
- 数量三处交叉校验（矩阵逐列求和 / SUB 行逐列 / 数量标签），细则见 [quantity-matrix](quantity-matrix.md)。
- 真实片数优先 SUB 合计 → 数量标签 → 矩阵合计。
- `直径` 缺失时用 sheet 名还原（去 `#`、`_`→`/`、补全截断）。
- 品名自洽：品名格起同一行连续的产品名格（如 `C5:H5`）签名必须一致，任一格被改 → `二维表品名`。
- 二维表品名签名与对照表映射不一致时，即使 PO/PI 正常也单独报 `二维表品名`。
- 直径按集合比较（`70/75` ≡ `75/70`）；二维表出现的直径不在映射里即视为改动，反向不要求。

## 6. PI / CI 发票

xlsx，但金额是公式 → **读值走 Excel COM**（解压读 `<v>` 常为 0）。

- 表头 `Description | Quantity (Pieces) | Unit Price (Pieces) | Total Amount`；`Plastic Lens`、订单号等是表头延续，不是商品行。
- 商品行判定：A 列非空且 B、C 能转数字；遇 `Total` 停止。
- 一张 PI 可能多品种行，逐行采集后数量、金额分别求和；`Total` 行单独记录。
- 核对只做发票内部算术：行 `数量×单价` vs 票面行金额；各行合计 vs `Total`；`Total` 数量 vs 行数量合计。
- 单价是**每片**价，不与对照表单价比对。
- `Date:` 与值可能同格也可能相邻两格，两种都处理。
- CI 是客户要求的正式发票格式时，manifest `PI` 直接指 CI（解析口径相同）。

## 7. 订单号与关联

`MXZ-(SM|FI|FO|FT)-\d{7}`：`MXZ` 客户码、中段产品线、余下年月+流水；二维表 `订单编号` 带 `分单N` 后缀，关联只取主干。通用写法由 `-OrderPattern` 控制，匹配整串转大写作为订单号。

## 8. 已知坑

| 坑 | 表现 | 处理 |
|---|---|---|
| sharedStrings 富文本 | `<si><r><t>` 被读成空串，表头认不出 | 用 `local-name()='t'` 拼接所有 t |
| 空字符串单元格 | `t="s"` 无 `<v>` → 取到 `shared[0]` 串行错位 | 无 `<v>` 直接跳过 |
| Excel COM 拒绝调用 | 批量开 `.xls` 报 `RPC_E_CALL_REJECTED` | 注册 IOleMessageFilter，`RetryRejectedCall` 返回 99，逐文件重试 |
| 写 xlsx 类型错误 | COM `Range.Value2 = 二维数组` 抛无法转换 | 用 OpenXML 文本 + zip 打包 |
| 文件名方括号 | `[Content_Types].xml` 被当通配符 | `[System.IO.File]::WriteAllText` 直接写 |
| 环境 | 无 Python / Node | PowerShell 7（`C:\Program Files\PowerShell\7\pwsh.exe`）+ Excel COM |
| 多 sheet 只读第一个 | 数量偏小（11 vs 53） | 遍历全部 sheet 求和（辅助页去重，见 quantity-matrix） |
| PI 金额公式 | 解压读 0，误判缺失 | COM 读重算后的 `Value2` |
| 目录被整理过 | 根目录扫不到 | 加 `-Recurse` |
| 文件被占用 | `ZipFile.OpenRead` 报占用 | 用 `FileShare.ReadWrite` |
| 报位置缺列号 | 只说「对照表第 69 行」 | 同时记录列字母，输出 `文件 / 工作表 / 单元格` |
