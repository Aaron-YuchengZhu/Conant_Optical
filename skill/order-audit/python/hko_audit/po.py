"""PO 解析：列表型（Wk 整合表 / PO.C / CSV）与矩阵型（客户 PO）。

输出 POGroup[]：按 Shipment/PO 号分组，组内按品名（去光度）聚合数量。
"""
import os
import re
from collections import defaultdict, OrderedDict

from .excel import read_sheets, cell_text
from .names import name_key, strip_power
from .models import POGroup, Line


# 表头别名（大小写不敏感）——只覆盖「规整文档」的常见列名。
# 矩阵型/截图/网页另存不在此列，交文档处理层。
_HDR_DESC = {
    'item description', 'description', 'desc', 'product', 'product name',
    '品名', '原始描述', '客户来单品名', '装配单品号', '商品名称',
    '装箱单品名', 'lens', 'lens type', 'semifinsih', 'semifinished',
    '原单品名', '客户品名',
}
_HDR_QTY = {
    'quantity', 'qty', '数量', '主计量数量', 'pairs',
    "q'ty / pcs", 'qty / pcs', 'sea order', 'ordered quantity pcs',
    'order quantity in pcs', 'order quantity', 'ordered qty',
    '采购数量', '数量（副）', '数量，片', '数量,片', 'quantity in pieces',
    'pair', 'pair(s)',
}
_HDR_SHIP = {'shipment', 'po no', 'po', '销售订单号', '分单号'}
_HDR_ORDER = {'order no', 'order number', '订单号', '销售订单号'}


def has_list_sheet(path):
    """文件里是否至少有一个 sheet 含「品名列 + 数量列」的规整列表表头。

    用于区分「整包只有脏矩阵/截图」与「包里夹着脏文件但有现成列表表」。
    后者应直接用列表表，不要整包判需预处理。
    """
    try:
        sheets = read_sheets(path, max_rows=30)
    except Exception:
        return False
    for _sname, rows in sheets.items():
        for row in rows[:12]:
            low = [cell_text(v).strip().lower().rstrip(':：') for v in row]
            has_desc = any(c in _HDR_DESC or 'description' in c for c in low)
            has_qty = any(c in _HDR_QTY or c.startswith('quantity') or c.startswith('qty')
                          for c in low)
            if has_desc and has_qty:
                return True
    return False


def parse_matrix_po(path, pieces_to_pairs=True):
    """解析「现货订单」矩阵型 PO（如 OC-047 STOCK LENS ORDERS）。

    每个 lens sheet：R2~R4 有 BRANCH / ORDER NO / NOTE: ALL IN PIECE，
    R5 为光度列头，R6+ 为矩阵数字（片）。按 sheet 汇总，若注明 ALL IN PIECE
    则片数 ÷2 得副数。返回 POGroup[]，key 为 ORDER NO。
    """
    sheets = read_sheets(path)
    groups = OrderedDict()
    for sname, rows in sheets.items():
        if sname.strip().upper() == 'INDEX' or not rows:
            continue
        head = '\n'.join(cell_text(v) for row in rows[:5] for v in row)
        if 'order no' not in head.lower():
            continue
        # ORDER NO
        order = ''
        for row in rows[:5]:
            cells = [cell_text(v) for v in row]
            for i, c in enumerate(cells):
                if c.strip().lower().rstrip(':').startswith('order no'):
                    for v in cells[i + 1:]:
                        if v.strip():
                            order = v.strip()
                            break
        in_piece = 'all in piece' in head.lower()
        # 光度列头行：找含最多数字单元格的行
        hdr_idx, hdr_cells = 4, rows[4] if len(rows) > 4 else []
        sphcol = None
        for j, v in enumerate(hdr_cells):
            if 'SPH' in cell_text(v).upper():
                sphcol = j
        total_pieces = 0.0
        for ri in range(hdr_idx + 1, len(rows)):
            for j, v in enumerate(rows[ri]):
                if sphcol is not None and j == sphcol:
                    continue
                try:
                    n = float(cell_text(v))
                except (TypeError, ValueError):
                    continue
                if n > 0:
                    total_pieces += n
        if total_pieces <= 0:
            continue
        qty = total_pieces / 2 if (in_piece and pieces_to_pairs) else total_pieces
        key = order or sname
        g = groups.setdefault(key, POGroup(key=key, order=order))
        g.lines.append(Line(
            raw_name=sname, name=sname, name_key=name_key(sname),
            qty=qty, source='%s!%s' % (os.path.basename(path), sname),
        ))
    return list(groups.values())


def _find_header(row):
    """在一行里找各语义列，返回 dict 或 None。

    品名列优先选英文 'description'（如 DI 的 DESCRIPTION vs 装箱单品名），
    因为前者是与 PI 对齐用的规范品名。
    """
    cells = [cell_text(v) for v in row]
    low = [c.strip().lower().rstrip(':：') for c in cells]
    found = {}
    for i, c in enumerate(low):
        if c in _HDR_DESC and 'desc' not in found:
            found['desc'] = i
        elif c in _HDR_QTY and 'qty' not in found:
            found['qty'] = i
        elif c in _HDR_SHIP and 'ship' not in found:
            found['ship'] = i
        elif c in _HDR_ORDER and 'order' not in found:
            found['order'] = i
    # 规范英文描述列优先（DI：DESCRIPTION 比「装箱单品名」更适合与 PI 对齐）
    for i, c in enumerate(low):
        if c in ('description', 'item description', 'product name', 'product'):
            found['desc'] = i
            break
    # 标记为「装箱单」口径（片数）：需 ÷2 换副
    found['piece_basis'] = any(c == '装箱单品名' for c in low)
    return found if ('desc' in found and 'qty' in found) else None


def parse_list_po(path, ship_col=None, desc_col=None, qty_col=None,
                  order_default='', key_mode='ship'):
    """解析列表型 PO（一张表多行、每行一个 SKU，光度写在描述里）。

    自动找表头；也可显式指定列索引。按 Shipment 分组，组内按去光度品名聚合。
    """
    sheets = read_sheets(path)
    groups = OrderedDict()
    meta = {}

    # sheet 级去重：有些文件里两个 sheet 是同一份数据的两种排版
    # （如 WP252 的 Exported 与 PO3538），重复计数会翻倍。用每行
    # (去光度品名, 数量) 的签名集合比较，内容完全相同的 sheet 只算一次。
    seen_sheet_sigs = []

    for sheet_name, rows in sheets.items():
        low_name = sheet_name.strip().lower()
        # 明确是汇总/导单性质的 sheet 跳过（明细 sheet 才是原始 PO 行）
        if low_name in ('导单表', '导单', 'summary', '合计', '总计', 'total'):
            continue
        hdr = None
        hdr_idx = 0
        for i, row in enumerate(rows[:12]):
            h = _find_header(row)
            if h:
                hdr = h
                hdr_idx = i
                break
        if not hdr:
            # 「基片」类订货单：品名列(R0 col0)表头为空，但其后是 SPH/CYL/QTY。
            # 若某行有 QTY 表头但无品名表头，且第 0 列后续是文本 → 用第 0 列作品名。
            fallback_hdr = None
            for i, row in enumerate(rows[:12]):
                cells = [cell_text(v) for v in row]
                low = [c.strip().lower().rstrip(':：') for c in cells]
                qidx = next((j for j, c in enumerate(low)
                             if c in _HDR_QTY or c.startswith('quantity') or c.startswith('qty')), None)
                if qidx is None:
                    continue
                # col0 表头为空，但下方数据行 col0 是非数字文本 → 当作品名列
                if low and not low[0]:
                    txt = 0
                    for dr in rows[i + 1:i + 6]:
                        if dr and dr[0] and cell_text(dr[0]).strip():
                            v = cell_text(dr[0]).strip()
                            if not re.match(r'^[-+]?\d', v):
                                txt += 1
                    if txt >= 2:
                        fallback_hdr = (i, {'desc': 0, 'qty': qidx})
                        break
            if fallback_hdr:
                hdr_idx, hdr = fallback_hdr
            elif desc_col is not None and qty_col is not None:
                # 无表头：把整表当明细（列位置显式给定）
                hdr = {'desc': desc_col, 'qty': qty_col}
                hdr_idx = -1
            else:
                continue

        dcol = desc_col if desc_col is not None else hdr.get('desc')
        qcol = qty_col if qty_col is not None else hdr.get('qty')
        scol = ship_col if ship_col is not None else hdr.get('ship')
        ocol = hdr.get('order')
        piece_basis = hdr.get('piece_basis', False)

        # 先收集本 sheet 的明细行 (raw, qty, ship, order)
        detail = []
        for row in rows[hdr_idx + 1:]:
            if dcol >= len(row) or qcol >= len(row):
                continue
            raw = cell_text(row[dcol]).strip()
            if not raw:
                continue
            qv = row[qcol]
            try:
                qty = float(qv)
            except (TypeError, ValueError):
                continue
            if qty <= 0:
                continue
            ship = cell_text(row[scol]).strip() if scol is not None and scol < len(row) else ''
            order = cell_text(row[ocol]).strip() if ocol is not None and ocol < len(row) else order_default
            detail.append((raw, qty, ship, order))

        # sheet 级去重：同一文件里若多个 sheet 是「同一张 PO 的两种排版」
        # （如 WP252 的 Exported 与 PO3538，品名/数量高度重叠但编码略有差异），
        # 不应累加。用「品名集合」相似度判断：与已处理 sheet 的名称集合
        # Jaccard 重叠 > 0.7 视为重复表示，跳过。
        name_set = frozenset(name_key(r) for r, _q, _s, _o in detail)
        if name_set:
            dup = False
            for prev in seen_sheet_sigs:
                if not prev:
                    continue
                inter = len(name_set & prev)
                union = len(name_set | prev)
                if union and inter / union > 0.7:
                    dup = True
                    break
            if dup:
                continue
            seen_sheet_sigs.append(name_set)

        for raw, qty, ship, order in detail:
            # 装箱单口径（片数）→ 副数 ÷2
            if piece_basis:
                qty = qty / 2.0
            if key_mode == 'order' and order:
                key = order
            else:
                key = ship or order or order_default or '(default)'

            name, power = strip_power(raw)
            side = ''
            if re.search(r'\s+[LR]$', raw, re.I):
                side = raw.strip()[-1].upper()

            g = groups.setdefault(key, POGroup(key=key, order=order or order_default))
            found = None
            for ln in g.lines:
                if ln.name_key == name_key(raw):
                    found = ln
                    break
            if found is None:
                g.lines.append(Line(
                    raw_name=raw,
                    name=name,
                    name_key=name_key(raw),
                    qty=qty,
                    power=power,
                    side=side,
                    source='%s!%s' % (os.path.basename(path), sheet_name),
                ))
            else:
                found.qty += qty

    return list(groups.values())


def parse_merge_qty(path):
    """读二维表每个 sheet 的数量标签（R5 的「数量：」右侧），供交叉校验。

    返回 {sheet_name: {'qty': float|None, 'name': str, 'order': str}}
    """
    sheets = read_sheets(path)
    out = OrderedDict()
    for sheet_name, rows in sheets.items():
        label_qty = None
        name = ''
        order = ''
        for row in rows[:8]:
            cells = [cell_text(v) for v in row]
            for i, c in enumerate(cells):
                cc = c.strip()
                if cc.startswith('订单编号') and i + 1 < len(cells):
                    order = cells[i + 1]
                if cc.startswith('直径') and i + 1 < len(cells):
                    name = cells[i + 1]
                if cc.startswith('数量') and i + 1 < len(cells):
                    v = cells[i + 1]
                    try:
                        label_qty = float(v)
                    except ValueError:
                        for j in range(i + 1, len(cells)):
                            try:
                                label_qty = float(cells[j]); break
                            except ValueError:
                                continue
        out[sheet_name] = {'qty': label_qty, 'name': name, 'order': order}
    return out
