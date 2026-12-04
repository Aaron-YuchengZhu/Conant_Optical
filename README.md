# Conant Optical — 订单三方核查工具

> skill 版本：**2.4.1**（2026-12-04） · 版本规则见 [版本说明.md](版本说明.md) · 逐次改动见 [CHANGELOG.md](CHANGELOG.md)

光学镜片订单的**三方核查**自动化脚本：把客户 PO、内部合并二维表、PI/CI 发票放在一起，只回答三件事——

1. **是不是同一个产品**（品名/直径/折射率/膜层是否一致）
2. **二维表数量是否等于来源单据**（PO）
3. **发票金额算得对不对**（行金额 × 数量、折扣/运费/税等调整行、票面总额勾稽）

不做账务判断、不替业务改数，只读原件、另存结果。

---

## 仓库内容

| 路径 | 说明 |
|---|---|
| `skill/order-audit/` | 可直接安装使用的 skill 包（SKILL.md + 脚本 + profiles + references + python 统一入口 + 对照基准） |
| `订单核对标准化空表.xlsx` | 标准表模板（空表） |
| `README.md` / `CHANGELOG.md` / `版本说明.md` | 使用说明 / 修改记录 / 版本规则 |

本仓库**只存工具代码、文档与空模板，不含任何真实订单数据或客户信息**。

---

## 运行环境

- **PowerShell 7**（`pwsh`）；Windows 下也可双击 `run-old.cmd` 等包装。
- **Excel COM**（仅读 `.xls` 时需要；`.xlsx` 直接解 zip 读 XML，不需要 Excel）。
- 统一入口 `python/run_audit.py <订单目录>` 自带依赖（python 目录下的 `_vendor` / `_vendor_ocr`），干净集与脏集同一条路，无需另装第三方包。
- 依赖目录（`_vendor` 3.5M / `_vendor_ocr` 305M）不入库 git，随交付 zip 与全局 skill 同步；从仓库 clone 后若需 OCR，先从发行包取回这两个目录。
- PowerShell 路线为 legacy 基线，日常核对用 Python 统一入口。

---

## 快速开始

### 统一入口（推荐）：给一个订单包目录，直接出报告

每个订单单独一个子目录（含客户 PO + 二维表 + PI + 对照表），然后：

```powershell
python skill/order-audit/python/run_audit.py "C:\orders\EU-1076" -o "C:\orders\输出\EU-1076"
```

跑完在输出目录得到 `核对中间表.xlsx` + `audit_result.json`，三段核对链（A 客户PO→二维表 / B 二维表→PI / C PO→PI）各自独立出状态，报告含「环节与错误类型说明」sheet。原 PO 是脏件/截图时 A 段标「需人工核对」并附备注/图片线索，不硬猜；可加 `--preprocess` 跑内置 OCR。

### legacy（PowerShell，冻结基线）

```powershell
pwsh skill/order-audit/run.ps1 -Mode legacy -Root "C:\orders\这一批" -OutDir "C:\orders\输出"
```

跑完在输出目录得到 `legacy/核对报告.xlsx`——**一页**报告：开头「运行情况」（共多少单 / 有问题多少单 / 需人工复核多少单），下面问题清单（订单号 / 核对环节 / 问题 / 应为 / 实际 / 位置）。长文本自动换行、行高自适应。

### 指定品名对照表

```powershell
pwsh skill/order-audit/run.ps1 -Mode legacy -Root "C:\orders\这一批" `
    -Mapping "C:\orders\客户信息汇总.xlsx" -OutDir "C:\orders\输出"
```

### 标准表路线（已填写的标准表 D 页 + PI）

```powershell
pwsh skill/order-audit/run.ps1 -Mode standard `
    -StandardTable "C:\orders\标准表_已填.xlsx" -PI "C:\orders\PI.xlsx" `
    -OutDir "C:\orders\输出\标准表"
```

### 两条路线对照

```powershell
pwsh skill/order-audit/run.ps1 -Mode compare -Root "C:\orders\这一批" `
    -StandardTable "C:\orders\标准表_已填.xlsx" -PI "C:\orders\PI.xlsx" `
    -OutDir "C:\orders\输出\对比"
```

> 两种路线输入口径不同：老路线核对 PO + 二维表 + PI；标准表路线核对已填写的标准表 D 页 + PI。数量/问题数不能直接视为同一分母。

完整参数与判定口径见 [`skill/order-audit/SKILL.md`](skill/order-audit/SKILL.md)。

---

## 核对逻辑

| 环节 | 老路线（`audit.ps1`） | 标准表路线（`standard-audit.ps1`） |
|---|---|---|
| 品名 | 分级匹配：精确 → 归一化 → 别名 → 去光度段 → 签名 → 相似度；四方位置证据 | 标准表行 ↔ PI 行名称匹配 |
| 数量 | 二维表合计 vs 来源 PO；二维表内部小计 vs 明细；双光矩阵逐格比对；镜像侧别校验 | 标准表产品汇总 vs PI 数量 |
| 价格 | `Σ行金额 + Σ调整 ≈ 票面总额`（容差 0.02）；折扣/运费/税为调整行，不参与单行数量×单价自检 | PI 内部算术勾稽 |

**镜像侧别校验（1.1 新增）**：从 PO 的 SPH/CYL 标记推极性（全负=负片 / 全正=正片）；负片数量必须填镜像矩阵左臂、正片填右臂，填反了报独立 issue 并给出纠正目标（如 `K23:K29 → I23:I29`）。

**判定开关**：`-StrictPowerLayout`（严格光度表头审计）、`-Profile`、`-Mapping` / `-U8Mapping` + `-CustomerCode` 等均纳入 RunId 指纹；运维开关 `-AcceptBaseline` / `-SkipMergeQty` 不进。每次核对必须现场重跑并报 RunId。

---

## 输出

- **Excel 报告**：`核对报告.xlsx` — 1 页，运行情况 + 问题清单；问题按业务员核对流程分组（①直径归类 → ②光度正负 → ③二维表填位 → ④数量金额 → ⑤需补充再跑），每条给出「应为 / 实际 / 位置」。
- **JSON**：逐单完整判定字段与证据。
- **摘要**：`audit_summary.md` — 三段式（结论 / 每单一行需处理 / 请你反馈）。

---

## 纪律

1. 每次必须现场重跑，禁止复用旧 JSON / 报告。
2. 回答必须报本次 RunId。
3. 基准文件 `audit_baseline.json` / `mapping.baseline.sha256` 默认绝不自动更新，只有显式 `-AcceptBaseline` / `-AcceptMappingBaseline` 且经业务确认才重建。
4. 不改业务原始文件。
5. 缺文件要报；但「本来就没有 PI」（manifest 未写）不算缺件，价格记「未核对（本单无 PI）」。
6. 待甄别项不计入异常，只列入需人工复核。

---

## 版本进化史

各阶段关键演进已移入 [CHANGELOG.md](CHANGELOG.md)，摘要如下：

| 阶段 | 时间 | 版本 | 要点 |
|---|---|---|---|
| HKO 专用期 | 11-19 ~ 11-20 | 2026-11-19.8 → 11-20.3 | 三方核对落地、品名自洽、直径比对、双基准确立 |
| 数量提示明显化 | 11-24 上午 | 2026-11-24.1 | 数量异常 = 列字母 + 光度 + 小计格及值 + 明细合计 + 差额 |
| 多公司泛化 | 11-24 下午 ~ 11-25 | 2026-11-24.2 → .7 | manifest、U8 聚合、多语区标点、8 级品名匹配、CSV 原生解析、RunId 含脚本 SHA256 |
| Less is more | 11-25 | 2026-11-24.8 | 双光矩阵逐格、每套数量去重、三段式提示、4 页报告 |
| 标准表路线与反馈 | 11-30 ~ 12-02 | v30 → v31 → 1.0 | 折扣行/光度错位/RunId 碰撞修复，版本号统一 |
| 当前 | 12-03 | **1.1** | 镜像侧别检测、1 页报告、一键入口；首次发布 GitHub |

---

## 关键设计

- **运行指纹（RunId）**：输入文件 SHA256 + 对照表 hash + 脚本版本 + **脚本自身 SHA256** + 判定开关；改脚本或改口径必变。
- **双基准**：`audit_baseline.json`（逐文件 hash）+ `mapping.baseline.sha256`（对照表 hash）；默认只记录不更新，须显式 `-AcceptBaseline` / `-AcceptMappingBaseline`。
- **品名映射源**：专属对照表优先，U8 客户存货分类总表按客户编码过滤兜底；无可用源记「未核对」而非臆造。
- **待甄别**：近似映射、弱证据单列一节，不计入异常。
