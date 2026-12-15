"""PI / CI / PL 解析：抽出逐行明细、数量、单价、金额、票面合计。

PI 典型结构（如 EU）：
  R5: Ship to:... | Invoice No: | P2026-11-03A
  R7: (空) | Order No:EU-1076
  R9: Bill to:... | Po No:120494588
  R10: Description... | Quantity | Unit Price | Total Amount
  R11: Plastic Lens            <- 大类标题，跳过
  R12: EU-1076(120494588)...   <- 订单/PO 抬头行，跳过
  R13+: 描述 | 数量 | 单价 | 金额
  Rn: Total | 合计数量 | | 合计金额
"""
import os
import re
from .excel import read_sheets, cell_text
from .models import Invoice, Line


def _kv(cell):
    """从 'Order No:EU-1076' 这样的单元格取 value。"""
    s = cell_text(cell)
    if ':' in s:
        k, v = s.split(':', 1)
        return k.strip(), v.strip()
    return '', s


def parse_invoice(path, is_pl_fallback=False):
    """解析一张发票，返回 Invoice。"""
    sheets = read_sheets(path)
    sheet_name, rows = next(iter(sheets.items()))
    inv = Invoice(order='', po_no='', source=os.path.basename(path),
                  is_pl_fallback=is_pl_fallback)

    # 1) 抬头信息（前 15 行找 key:value）——支持中文
    for row in rows[:15]:
        cells = [cell_text(v) for v in row]
        for c in cells:
            k, v = _kv(c)
            kl = k.lower().strip().rstrip(':')
            if kl in ('order no', 'order', '订单号', '合同号') or '订单号' in kl:
                if v:
                    inv.order = v
            elif kl in ('po no', 'po', 'po number'):
                inv.po_no = v
            elif kl in ('invoice no', 'invoice', '发票号') or '发票号' in kl:
                inv.invoice_no = v
        # 中文 PI：订单号常单独占一格（如 DI 的 'DI-482(SHOF1890)(OF3392)'）
        if not inv.order:
            for c in cells:
                s = cell_text(c).strip()
                if re.match(r'^[A-Za-z]{2,}-\d', s) or re.match(r'^[A-Z]{2}\d', s):
                    inv.order = s
                    break

    # 2) 找表头行（英文 + 中文）
    hdr_idx = None
    cols = {}
    for i, row in enumerate(rows):
        cells = [cell_text(v).strip().lower() for v in row]
        has_desc = any(('description' in c or '型号描述' in c or '品名' in c)
                       for c in cells)
        has_qty = any(c.startswith('quantity') or c == 'qty' or '数量' in c
                      for c in cells)
        has_amt = any('amount' in c or 'total' in c or '金额' in c for c in cells)
        if has_desc and (has_qty or has_amt):
            hdr_idx = i
            for j, c in enumerate(cells):
                if ('description' in c or '型号描述' in c or '品名描述' in c) and 'desc' not in cols:
                    cols['desc'] = j
                # MPG 等 PI 的明细表头是 Order Reference | Product | Country | HS-code
                # 「Product」列才是品名，Description 只是大标题——必须优先认 Product。
                elif c in ('product', 'product name', '商品') and 'product' not in cols:
                    cols['product'] = j
                elif (c.startswith('quantity') or c == 'qty' or '数量' in c) and 'qty' not in cols:
                    cols['qty'] = j
                elif ('unit price' in c or '单价' in c) and 'price' not in cols:
                    cols['price'] = j
                elif ('amount' in c or 'total' in c or '金额' in c) and 'amount' not in cols:
                    cols['amount'] = j
            break

    if hdr_idx is None:
        return inv

    # Product 列优先于 Description（MPG PI：R10 是 Description 大标题，
    # 真正的明细表头在 R13「Order Reference | Product | Country | HS-code」）
    if 'product' not in cols:
        for row in rows[hdr_idx:hdr_idx + 5]:
            for j, c in enumerate(row):
                if cell_text(c).strip().lower() in ('product', 'product name', '商品'):
                    cols['product'] = j
                    break
            if 'product' in cols:
                break
    dcol = cols.get('product', cols.get('desc', 0))
    qcol = cols.get('qty', 1)
    pcol = cols.get('price')
    acol = cols.get('amount')

    # 3) 逐行明细
    inv.sheet_name = sheet_name
    inv.desc_col_letter = chr(65 + dcol) if dcol < 26 else ''
    for r_i, row in enumerate(rows[hdr_idx + 1:], start=hdr_idx + 2):
        if dcol >= len(row):
            continue
        desc = cell_text(row[dcol]).strip()
        first = desc.lower().strip()
        if not desc:
            continue
        if first in ('total', '合计', '总计') or first.startswith('total '):
            # 票面合计行
            if qcol < len(row):
                inv.total_qty = _num(row[qcol])
            if acol is not None and acol < len(row):
                inv.total_amount = _num(row[acol])
            continue
        if first.startswith('terms') or first.startswith('bill to') or first.startswith('ship to'):
            continue
        if 'plastic lens' in first and len(first) < 20:
            continue
        if 'packing and shipping' in first:
            continue
        qty = _num(row[qcol]) if qcol < len(row) else None
        # 调整项行：无数量但有金额（如 UNT-002 的 Air Freight Cost 827 / 中文 PI 的 discount）
        # 这些行是票面合计的组成部分，但不是镜片明细，单独归集。
        if (qty is None or qty <= 0) and acol is not None and acol < len(row):
            adj_amt = _num(row[acol])
            if adj_amt is not None:
                inv.adjustments.append((desc, adj_amt))
            continue
        if qty is None or qty <= 0:
            continue
        # 订单抬头行（如 EU-1076(120494588)(C520001060) Dallas DC）没有数量，已被过滤
        price = _num(row[pcol]) if pcol is not None and pcol < len(row) else None
        amount = _num(row[acol]) if acol is not None and acol < len(row) else None
        # ponytail: 票面金额是公式且无缓存时读到 0；qty/单价是明值，直接按行算回退
        if not amount and qty and price is not None:
            amount = round(qty * price, 2)
        inv.lines.append(Line(
            raw_name=desc,
            name=desc,
            qty=qty,
            unit_price=price,
            amount=amount,
            source='%s!R%d' % (os.path.basename(path), r_i),
        ))

    if inv.total_qty is None:
        inv.total_qty = sum(l.qty for l in inv.lines)
    # ponytail: 票面合计是公式且无缓存时读到 0；用逐行金额重算
    if not inv.total_amount:
        amts = [l.amount for l in inv.lines if l.amount is not None]
        if amts:
            inv.total_amount = round(sum(amts), 2)
    # ponytail: 同上，Total 数量缓存为 0 时用逐行数量重算
    if not inv.total_qty:
        inv.total_qty = sum(l.qty for l in inv.lines)
    return inv


def _num(v):
    """Convert-Num 口径（legacy audit.ps1 L1063）：普通数/千分位/逗号小数。

    注意不能一刀切去逗号：西语小数逗号 '2,50' 是 2.5，去掉逗号会变 250。
    """
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    t = str(v).strip()
    if not t:
        return None
    if re.fullmatch(r'[-+]?\d+(\.\d+)?', t):
        return float(t)
    # 西语：千分位点 + 小数逗号，例 1.234,56 → 1234.56
    if re.fullmatch(r'[-+]?\d{1,3}(?:\.\d{3})+(?:,\d{1,2})?', t):
        return float(t.replace('.', '').replace(',', '.'))
    # 国际千分位（无小数），例 1,200 → 1200
    if re.fullmatch(r'[-+]?\d{1,3}(?:,\d{3})+', t):
        return float(t.replace(',', ''))
    # 美式：千分位逗号 + 小数点，例 1,234.56 → 1234.56
    if re.fullmatch(r'[-+]?\d{1,3}(?:,\d{3})+(?:\.\d+)?', t):
        return float(t.replace(',', ''))
    # 逗号小数（1–2 位），例 2,50 → 2.5
    if re.fullmatch(r'[-+]?\d+,\d{1,2}', t):
        return float(t.replace(',', '.'))
    return None
