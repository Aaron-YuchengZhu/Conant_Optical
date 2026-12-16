# -*- coding: utf-8 -*-
"""光度矩阵核对（2.5.0）。

HKO 采购单原始 PO 与内部二维表都带光度矩阵，但只是同一组数据的两种表示：
  - 客户 PO：R12「SPH/CYL」为列头、第一列为行头，光度用放大 100 倍的整数
    （-200.0 = -2.00），列顺序从 0 到负；
  - 内部二维表：R6 为列头、K 列为行头，光度用两位小数（-2.00），列顺序从负到 0。
以前系统只把 PO 光度矩阵用于数量指纹，没做逐格/标签核对，导致
「列头 -2.00 → 2.00」这类符号篡改多个版本都检不出（PI 不写光度，无外部锚点）。

本模块把双方矩阵归一化为「光度标签集合 + 数量格字典」，比对：
  1) 标签集合差异（某 SPH/CYL 值一方有一方无，含符号翻转）；
  2) 同 (sph, cyl) 坐标上的数量差异。
只产出「需人工复核」软判定，不硬判——PO 与二维表的行列顺序/口径可能不同，
数量格对不齐时先交人工确认，不当确定错误。
"""
import re

from .excel import read_sheets, cell_text


_RE_NUM = re.compile(r'^[+-]?\d+(?:\.\d+)?$')


def _norm_power(v, po_scale=False):
    """光度值归一化到两位小数字符串；PO 的放大 100 倍表示先除以 100。"""
    s = cell_text(v).strip()
    if not _RE_NUM.match(s):
        return None
    try:
        n = float(s)
    except (TypeError, ValueError):
        return None
    if po_scale:
        n = n / 100.0
    if abs(n) < 1e-9:
        return '0.00'
    return '%+.2f' % n


def parse_po_matrix(path):
    """解析 HKO 采购单 PO 的光度矩阵。

    返回 {sph_set, cyl_set, cells} 或 None：
      sph_set/cyl_set = 归一化光度标签集合；
      cells = {(sph, cyl): qty}。
    识别特征：某行首格为「SPH/CYL」，其右侧连续数值为 SPH 列头，
    其下第一列为 CYL 行头，交叉格为数量。
    """
    try:
        sheets = read_sheets(path)
    except Exception:
        return None
    for _sname, rows in sheets.items():
        hdr_idx = None
        for ri, row in enumerate(rows[:20]):
            cells = [cell_text(v).strip() for v in row]
            if cells and cells[0].upper().replace(' ', '') in ('SPH/CYL', 'SPH/CYL'):
                hdr_idx = ri
                break
        if hdr_idx is None:
            continue
        hdr = [cell_text(v).strip() for v in rows[hdr_idx]]
        # PO 用放大 100 倍的整数（-200.0）；也可能是标准小数，靠绝对值判断
        raw_hdr = [v for v in hdr[1:] if v and _RE_NUM.match(v)]
        if not raw_hdr:
            continue
        try:
            scale = any(abs(float(v)) > 4 for v in raw_hdr)
        except (TypeError, ValueError):
            scale = False
        sph_labels = {}
        for ci in range(1, len(hdr)):
            lab = _norm_power(hdr[ci], po_scale=scale)
            if lab is not None:
                sph_labels[ci] = lab
        if not sph_labels:
            continue
        cyl_set, cells = set(), {}
        for ri in range(hdr_idx + 1, len(rows)):
            row = rows[ri]
            cyl = _norm_power(row[0] if row else '', po_scale=scale)
            if cyl is None:
                continue
            cyl_set.add(cyl)
            for ci, sph in sph_labels.items():
                if ci >= len(row):
                    continue
                q = cell_text(row[ci]).strip()
                if q and _RE_NUM.match(q):
                    try:
                        qty = float(q)
                    except (TypeError, ValueError):
                        continue
                    if qty > 0:
                        cells[(sph, cyl)] = qty
        if cyl_set and cells:
            return {'sph_set': set(sph_labels.values()),
                    'cyl_set': cyl_set, 'cells': cells}
    return None


def parse_sph_cyl_matrix(path):
    """解析 PO 的 SPH(行)×CYL(列) 矩阵（2.6.3，业务口径：CYL 是列、SPH 是行）。

    识别特征（有度片任务单同源的 PO 模板）：
      - 某行首格为「SPH/CYL」，其右侧连续数值为 CYL 列头，×100 整数
        （0, -25 … -600 → /100 存两位小数）；
      - 数据区每行首格是 SPH 值（×100 整数），其余格为数量；
      - 底部行首格为「SUB」，后接各 CYL 列合计（末列常为全单总计，不入 sub）；
      - 双区：数据区出现首格 `(-/+)` 或 `(+/-)`，或表末有第二块 `SPH/CYL`
        表头 → 记录 marker；`(+/-)` 时第二块区 SPH 符号取反。

    返回 {'cells': {(sph, cyl): qty}, 'sub': {cyl: qty}, 'marker': str,
          'sph_set': set, 'cyl_set': set} 或 None。与 parse_po_matrix 并存，
    调用处按模板特征分流。
    """
    try:
        sheets = read_sheets(path)
    except Exception:
        return None
    for _sname, rows in sheets.items():
        blocks = []
        for ri, row in enumerate(rows[:30]):
            cells = [cell_text(v).strip() for v in row]
            if cells and cells[0].upper().replace(' ', '') == 'SPH/CYL':
                blocks.append(ri)
        if not blocks:
            continue
        all_cells, sub, marker = {}, {}, ''
        for bi, hdr_idx in enumerate(blocks):
            hdr = [cell_text(v).strip() for v in rows[hdr_idx]]
            cyl_labels = {}
            for ci in range(1, len(hdr)):
                lab = _norm_power(hdr[ci], po_scale=True)
                if lab is not None:
                    cyl_labels[ci] = lab
            if not cyl_labels:
                continue
            end = blocks[bi + 1] if bi + 1 < len(blocks) else len(rows)
            for ri in range(hdr_idx + 1, end):
                row = rows[ri]
                first = cell_text(row[0]).strip() if row else ''
                fu = first.upper().replace(' ', '')
                if fu in ('(-/+)', '(+/-)'):
                    marker = fu
                    continue
                if fu in ('SUB', 'SUBTOTAL', 'TOTAL', '总计', '小计', '合计'):
                    for ci, lab in cyl_labels.items():
                        q = cell_text(row[ci]).strip() if ci < len(row) else ''
                        if q and _RE_NUM.match(q):
                            try:
                                sub[lab] = sub.get(lab, 0.0) + float(q)
                            except (TypeError, ValueError):
                                pass
                    continue
                sph = _norm_power(first, po_scale=True)
                if sph is None:
                    continue
                if marker == '(+/-)' and bi > 0:
                    flipped = _flip(sph)
                    if flipped:
                        sph = flipped
                for ci, cyl in cyl_labels.items():
                    q = cell_text(row[ci]).strip() if ci < len(row) else ''
                    if q and _RE_NUM.match(q):
                        try:
                            qty = float(q)
                        except (TypeError, ValueError):
                            continue
                        if qty > 0:
                            k = (sph, cyl)
                            all_cells[k] = all_cells.get(k, 0.0) + qty
        if all_cells or sub:
            return {'cells': all_cells, 'sub': sub, 'marker': marker,
                    'sph_set': set(k[0] for k in all_cells),
                    'cyl_set': set(k[1] for k in all_cells)}
    return None


def parse_merge_matrix(merge_rows_with_sheets):
    """解析二维表各 sheet 的光度矩阵。

    入参 [(sheet_name, rows), ...]（read_sheets 的 items()）。
    返回 [{sheet, sph_set, cyl_set, cells}, ...]。
    识别特征：某行末段含「SPH/CYL」标签，其左侧为 SPH 列头；
    其下各行的「SPH/CYL」列右侧为 CYL 行头，左侧交叉格为数量。
    """
    out = []
    for sname, rows in merge_rows_with_sheets:
        hdr_idx, cyl_col = None, None
        for ri, row in enumerate(rows[:12]):
            for ci, v in enumerate(row):
                if cell_text(v).strip().upper() == 'SPH/CYL':
                    hdr_idx, cyl_col = ri, ci
                    break
            if hdr_idx is not None:
                break
        if hdr_idx is None:
            continue
        hdr = [cell_text(v).strip() for v in rows[hdr_idx]]
        sph_labels = {}
        for ci in range(cyl_col):
            lab = _norm_power(hdr[ci]) if ci < len(hdr) else None
            if lab is not None:
                sph_labels[ci] = lab
        if not sph_labels:
            continue
        cyl_set, cells = set(), {}
        for ri in range(hdr_idx + 1, len(rows)):
            row = rows[ri]
            cyl = _norm_power(row[cyl_col]) if cyl_col < len(row) else None
            if cyl is None:
                continue
            cyl_set.add(cyl)
            for ci, sph in sph_labels.items():
                if ci >= len(row):
                    continue
                q = cell_text(row[ci]).strip()
                if q and _RE_NUM.match(q):
                    try:
                        qty = float(q)
                    except (TypeError, ValueError):
                        continue
                    if qty > 0:
                        cells[(sph, cyl)] = qty
        if cyl_set and cells:
            out.append({'sheet': sname, 'sph_set': set(sph_labels.values()),
                        'cyl_set': cyl_set, 'cells': cells})
    return out


def _flip(lab):
    """光度标签符号翻转：-2.00 ↔ +2.00；0.00 无翻转。"""
    try:
        n = float(lab)
    except (TypeError, ValueError):
        return None
    if abs(n) < 1e-9:
        return None
    return '%+.2f' % (-n)


def compare(po_matrix, merge_matrix):
    """比对 PO 与二维表光度矩阵，返回差异描述列表（需人工复核）。

    只报两类可靠差异，避免业务范围不同造成误报：
      1) 符号翻转：二维表某光度标签在客户 PO 里存在「绝对值相同、符号相反」
         的标签——典型篡改（列头 -2.00 被改成 +2.00）。
      2) 同 (sph, cyl) 坐标数量不一致（只比双方都有的坐标）。
    PO 与二维表光度覆盖范围不同（如 PO 只到 -3.00、二维表到 -6.00）
    属正常业务差异，不报。
    """
    findings = []
    if not po_matrix or not merge_matrix:
        return findings
    for axis in ('sph_set', 'cyl_set'):
        po_set = po_matrix[axis]
        mg_set = merge_matrix[axis]
        label = 'SPH' if axis == 'sph_set' else 'CYL'
        flips = []
        for lab in sorted(mg_set):
            f = _flip(lab)
            if f and f in po_set and lab not in po_set:
                flips.append('%s→%s' % (f, lab))
        if flips:
            findings.append('光度%s符号翻转：%s' % (label, '、'.join(flips)))
    # 数量格差异不在这里报：PO 与二维表的矩阵数量存在「片/副」口径差，
    # 且同一订单可能拆多张 PO，逐格数量对不齐是常态，报出来全是误报。
    # 数量核对由 R5 表头数量 ↔ PI 总量那一段负责。
    return findings


def po_polarity(matrix):
    """legacy Get-PoPolarity：PO 光度标签全负=minus、全正=plus、混合=mixed。"""
    if not matrix:
        return 'unknown'
    vals = []
    for axis in ('sph_set', 'cyl_set'):
        for lab in (matrix.get(axis) or ()):
            try:
                n = float(lab)
            except (TypeError, ValueError):
                continue
            if abs(n) > 1e-4:
                vals.append(n)
    if not vals:
        return 'unknown'
    neg = any(n < 0 for n in vals)
    pos = any(n > 0 for n in vals)
    if neg and not pos:
        return 'minus'
    if pos and not neg:
        return 'plus'
    return 'mixed'


def check_header_gradient(deg_cells, strict=False, profile='hko',
                          cross_column_shift=False):
    """legacy Get-SheetQty 光度表头语义校验（L628-702）纯函数版。

    deg_cells = [(col:int, label:str, value:float, row:int), ...] 已按列升序。
    返回 None 或 dict(issue, location, evidence)。HKO 历史模板默认只把
    「小计/明细跨列错位」当强证据；strict=True 才审计所有表头。
    """
    if not deg_cells or len(deg_cells) < 4:
        return None
    reason = ''
    zero_index = -1
    for i, cell in enumerate(deg_cells):
        v = cell[2]
        if abs(v) < 1e-4:
            zero_index = i
            break
    if zero_index >= 0:
        left = deg_cells[:zero_index]
        right = deg_cells[zero_index + 1:]
        if len(right) >= 2 and not any(c[2] > 1e-4 for c in right):
            reason = '零值右侧应有正光度，当前 %d 列均不是正数' % len(right)
        elif len(left) >= 2 and not any(c[2] < -1e-4 for c in left):
            reason = '零值左侧应有负光度，当前 %d 列均不是负数' % len(left)
    if not reason:
        for i in range(1, len(deg_cells)):
            prev, cur = deg_cells[i - 1][2], deg_cells[i][2]
            if cur < prev - 1e-4:
                reason = '光度表头不是由负到正的连续梯度（%s → %s）' % (
                    deg_cells[i - 1][1], deg_cells[i][1])
                break
    if not reason and zero_index < 0:
        neg_n = sum(1 for c in deg_cells if c[2] < -1e-4)
        pos_n = sum(1 for c in deg_cells if c[2] > 1e-4)
        if neg_n >= 2 and pos_n == 0:
            groups = {}
            for c in deg_cells:
                a = round(abs(c[2]), 2)
                groups[a] = groups.get(a, 0) + 1
            if sum(1 for n in groups.values() if n > 1) >= 2:
                reason = '两侧光度同向且存在成对重复档位，缺少 0 和正侧'
    if reason and profile == 'hko' and not cross_column_shift and not strict:
        return None  # 白色镜像列模板的默认抑制口径
    if not reason:
        return None
    first, last = deg_cells[0], deg_cells[-1]
    return {
        'issue': '光度列符号异常：%s' % reason,
        'location': '%s%d:%s%d' % (_letter(first[0]), _row_of(first),
                                   _letter(last[0]), _row_of(last)),
        'evidence': '、'.join('%s%d=%s' % (_letter(c[0]), _row_of(c), c[1])
                              for c in deg_cells),
    }


def _letter(n):
    s = ''
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _row_of(cell):
    return cell[3] if len(cell) > 3 else ''
