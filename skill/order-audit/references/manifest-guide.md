# manifest：多订单批跑怎么配

## 1. 何时需要

文件散在子目录、名字不统一、一单多份 PO、某些单不出 PI 时，写 `manifest.json` 比猜文件名可靠。不写也能跑（脚本按文件名/内容自动识别），但批跑建议写。

## 2. 结构

```json
{
  "Mode": "manifest",
  "Root": "F:\\path\\需要检查的订单",
  "Mapping": "对照表\\U8客户存货分类对照20261110(1).xlsx",
  "U8Mapping": "U8客户存货分类对照20261110(1).xlsx",
  "CustomerCode": "HKO",
  "Entries": [
    {
      "Order": "MXZ-SZA-2611140",
      "Dir": "MXZ-SZA-2611140",
      "PO": "MXZ-SZA-2611140 FOR 1.499 SF Round Top Bifocal 70、28mm Uncoated-CONANT.xls",
      "Merge": "MXZ-SZA-2611140 合并二维表（780）.xls",
      "PI": "PI-MXZ-SZA-2611140.xlsx",
      "PoKey": "2611140"
    }
  ]
}
```

| 字段 | 说明 |
|---|---|
| `Order` | 订单号（报告里的标识） |
| `Dir` | 相对 `Root` 的目录，可省略（= 按 Order 拼） |
| `PO` | 单份路径，或**数组**（多份 CSV/PO 合并） |
| `Merge` | 内部二维表（xls/xlsx） |
| `PI` | 发票；**省略 = 本单不出 PI**（见 §4） |
| `PoKey` | 列表型 PO 拆单键（PO 里出现多个订单段时用） |

路径可写相对 `Root`，也可写绝对路径。

## 3. PoKey 与共用 PO

一份 PO 含多个订单段（如 `Shipment` 列区分）时，`PoKey` 指定取哪一段的数量。不给 `PoKey` 且检测到多段 → 数量判「无法核对」并提示「PO 含多个订单段，请补 PoKey」。**不要**把多段相加当一单。

## 4. 没有 PI 的单（重要）

manifest 里**没写 `PI`** ⇒ 本单本来就不出 PI：

- 不报「文件缺失」；
- 价格列显示「未核对（本单无 PI）」；
- 状态按其余维度（品名/数量）判定，可以「通过」；
- 摘要注明「本单无 PI，价格未核对（业务确认本单不出 PI）」。

只对 PI 生效。缺 PO、缺二维表仍然照报缺失。若业务其实有发票（如客户改要 CI 格式），把 `PI` 指到 CI 文件即可。

## 5. 批跑

```powershell
# 逐单跑（带 manifest）
.\.batch\run-batch.ps1 -Manifest .\.batch\manifest-all.json
# 单测
pwsh -NoProfile -File .trae\skills\order-audit\scripts\audit.ps1 `
  -Root "F:\...\需要检查的订单" -Manifest .\.batch\manifest.json -Out .\.batch\tmp\r.json
```

输出：`.batch\runs\<safeDir>\r.json` + `index.json`。

## 6. 参数纪律

- **默认不传 `-OrderPattern`**。只有订单号结构与默认 `[A-Za-z]{2,8}-[A-Za-z]{2,4}-\d{5,9}` 完全不同才传；传了必须在输出里写明「本次仅检查文件名匹配 … 的订单段，其余未纳入」。
- `-AcceptBaseline` / `-AcceptMappingBaseline` 只在输入文件集**确实变化**且业务确认后，对**受影响的那几单**使用，不要整批重建。
