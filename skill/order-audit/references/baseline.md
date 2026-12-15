# 文件基准：怎么比较、什么时候才更新

## 1. 两个基准文件

| 文件 | 位置 | 内容 |
|---|---|---|
| `audit_baseline.json` | 与 `audit_results.json` 同目录，或 `-Baseline` 指定 | `Files[]`：文件名 / 订单号 / 角色 / SHA256 / 大小 / 修改时间；外加 `GeneratedAt`、`RunId`、`BaselineVersion` |
| `mapping.baseline.sha256` | skill 根目录（`scripts` 的上一级） | `SHA256=…`、`MappingFile=…`、`GeneratedAt=…` |

## 2. 纪律（硬性）

- 首次运行自动建；**之后只读不写**。
- 要更新必须显式 `-AcceptBaseline`（文件基准）/ `-AcceptMappingBaseline`（对照表基准），且要有业务确认。
- 输入文件集变化时**只对受影响的那几单**更新，不要整批重建（否则历史差异一次性丢失，等于没基准）。
- 每次重跑必须报 `Meta.RunId`；RunId 含输入 SHA256 + 对照表 SHA256 + **脚本自身 SHA256**，所以改代码必变，不会同版本号复用旧结论。

## 3. 比较规则

- 键是**文件名（Leaf）**，同一目录内不要有同名文件；递归多目录时同名会被当成同一个文件。
- 三类单据（PO / PI / 二维表）才进文件基准；对照表走 `mapping.baseline.sha256`。
- 差异分类：
  - **删除** → issue「文件缺失」（可导致下游判「部分核对」）。
  - **内容修改** → issue「文件变动（被改动）」，给旧 hash 前 8 位 → 新 hash 前 8 位。
  - **新增** → **不再逐条报 issue**：合并成「另有 N 个新增文件（未在基准内）见「问题清单」页对应订单位置」一行，`Meta.NewFilesNote` 记录；只有内容 hash 真的变了才报「文件变动」。
- 对照表被改 → 全局 issue「基准表被改动」，`Order=（全局）`。

## 4. 为什么要给新增文件降噪

早期版本 HKO32 有 58 条 issue，其中 45 条是「新增文件」——业务每加一单就刷屏，真正的异常被埋掉。降级后 issue 降到个位数，人一眼能看完。

## 5. 回归基线

- `.batch\regress\HKO17\r.v6.json`：17 单基线（FI-2611362/1367、FO-2611375-1378、FT-2611363-1366、SM-2611327-2611333）。
- `.batch\regress\HKO28\r.v6.json`：28 单基线；源数据在 `初版测试\28单\订单源文件`。
- 对比门槛：HKO28/32 逐字节回归（订单数、issue 文本、verdict 字段逐单一致）。历史 PowerShell 对比脚本（`compare-regress.ps1` 等）已移入 `archive/deprecated/scripts/`，现以 Python 线复跑 + 逐单比对为零差异门槛。
- **硬门槛**：任何改动后 HKO17/28 与泛化 25 单都要逐单零差异，除非任务书列明是预期变化。
