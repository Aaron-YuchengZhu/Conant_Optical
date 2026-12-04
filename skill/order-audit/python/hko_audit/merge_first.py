# -*- coding: utf-8 -*-
"""二维表优先核对路径。

业务口径：二维表（合并二维表（780））是核对数量的干净来源——每个 sheet 的
R5「数量：」就是该品名的应发数量，合计与 PI 总数量逐包一致（已实测 20/20）。
本模块在「二维表数量合计 == 某张 PI 总数量」时接管核对：
  - 用 R3「订单编号：…分单N」把 PI 归属到订单；
  - 用「二维表 sheet 数量 ↔ PI 行数量」做数量指纹配对；
  - 配对成功后用 PI 行完整信息（品名/单价/金额/小计）出结果。
配对失败或合计不符时返回 None，由 main.py 走原有 PO.C/原始PO/文档处理层路径。
"""
import os
import re

from .excel import read_sheets, cell_text
from .models import POGroup, Line, CheckResult
from . import checker


def _num(v):
    try:
        return float(str(v).strip()) if str(v).strip() else None
    except (ValueError, TypeError):
        return None


def find_merge_files(files):
    """筛出包内的二维表文件。

    优先按文件名（含「二维表」/「780」）；同时按内容识别——有些二维表叫
    「XX 订单.xls」（如 LA-722 / HLIN-287），表头同样是「有度片任务单」，
    必须认出来，否则这几包会被误判「需预处理」。
    """
    named = []
    content = []
    for f in files:
        b = os.path.basename(f)
        if not f.lower().endswith(('.xls', '.xlsx')) or '~$' in b:
            continue
        if '二维表' in b or '780' in b:
            named.append(f)
            continue
        try:
            sheets = read_sheets(f, max_rows=4)
        except Exception:
            continue
        for rows in sheets.values():
            if '有度片任务单' in ' '.join(cell_text(v) for row in rows[:3] for v in row):
                content.append(f)
                break
    # 文件名识别的优先，内容识别的补充；去重保序
    out = []
    for f in named + content:
        if f not in out:
            out.append(f)
    return out


def parse_merge(path):
    """解析二维表每个 sheet 的 R3 订单号、R5 品名/单位/数量。

    返回 [{sheet, order, name, unit, qty}, ...]，跳过非数据 sheet。
    """
    sheets = read_sheets(path)
    rows_out = []
    for sname, rows in sheets.items():
        if not rows or sname.strip().lower() in ('sheet1', 'data', '数据', '说明'):
            continue
        if '有度片任务单' not in ' '.join(cell_text(v) for row in rows[:3] for v in row):
            continue
        name = ''
        unit = ''
        order = ''
        qty = None
        for row in rows[:8]:
            cells = [cell_text(v) for v in row]
            for i, c in enumerate(cells):
                cc = c.strip()
                if cc.startswith('订单编号') and i + 1 < len(cells):
                    order = cells[i + 1].strip()
                elif cc.startswith('直径') and i + 1 < len(cells):
                    name = cells[i + 1].strip()
                elif cc.startswith('单位') and i + 1 < len(cells):
                    unit = cells[i + 1].strip()
                elif cc.startswith('数量') and (qty is None):
                    for j in range(i + 1, len(cells)):
                        n = _num(cells[j])
                        if n is not None:
                            qty = n
                            break
        if not name:
            name = sname.strip()
        if qty and qty > 0:
            rows_out.append({'sheet': sname, 'order': order, 'name': name,
                             'unit': unit, 'qty': qty})
    return rows_out


def _base_order(s):
    """从「OPT-102分单1」/「SOLO-150(批号…)分单1」取订单号主干。"""
    if not s:
        return ''
    m = re.split(r'分单', s, 1)[0]
    m = re.sub(r'\(.*?\)|（.*?）', '', m)
    return m.strip()


def _pair_by_qty(merge_rows, inv_lines, max_group=3):
    """按数量指纹把二维表 sheet 分配给 PI 行（精确覆盖 + 回溯）。

    一张 PI 行可对应 1~max_group 个 sheet（数量相加）；每个 sheet 只用一次。
    采用「候选最少优先」回溯，避免重复数量导致贪心撞车。
    返回 [(sheet_row, line_index), ...]；无法配对返回 None。
    """
    import itertools
    n = len(merge_rows)
    if n == 0 or not inv_lines:
        return None

    # 每行候选：数量之和 == 行数量的 sheet 组合（1~max_group 个）
    candidates = []
    for ln in inv_lines:
        opts = []
        for size in range(1, min(max_group, n) + 1):
            for comb in itertools.combinations(range(n), size):
                if abs(sum(merge_rows[k]['qty'] for k in comb) - ln.qty) < 1e-6:
                    opts.append(comb)
            if opts:  # 小组合优先，避免无谓的大组合
                break
        candidates.append(opts)
    # 任何一行无候选 → 配对失败
    if any(not c for c in candidates):
        return None

    order = sorted(range(len(inv_lines)), key=lambda i: len(candidates[i]))
    assignment = [None] * len(inv_lines)
    used_sheets = set()

    def bt(pos):
        if pos == len(order):
            return len(used_sheets) == n
        li = order[pos]
        for comb in candidates[li]:
            if any(k in used_sheets for k in comb):
                continue
            for k in comb:
                used_sheets.add(k)
            assignment[li] = comb
            if bt(pos + 1):
                return True
            for k in comb:
                used_sheets.discard(k)
            assignment[li] = None
        return False

    if not bt(0):
        return None
    pairs = []
    for li, comb in enumerate(assignment):
        for k in comb:
            pairs.append((merge_rows[k], li))
    return pairs


def _check_po_to_merge(po_groups, merge_rows, res, pkg_dir):
    """A 段：客户 PO → 二维表 数量核对。

    客户 PO 常是脏件（PDF/截图/矩阵/EDI），解析不了就分级降级，
    不硬猜、不误报错误。返回 dict(status, detail)。
    """
    if not po_groups:
        return {'status': '需人工核对',
                'detail': '包内无可解析的客户 PO（脏件/截图/矩阵），'
                          '客户PO→二维表 未能自动核对；见备注/图片线索或跑 --preprocess'}
    # 一个 PO 文件常含多个 Shipment/分单（EU 一份 PO 两个 Shipment）→ po_groups
    # 已按 Shipment 拆好。这里按数量指纹找出对应本二维表的那一组，不把整文件合并。
    merge_qty = sum(float(r['qty'] or 0) for r in merge_rows)
    tag = '（业务转写PO.C，非原始PO）' if any(getattr(g, 'is_poc_fallback', False) for g in po_groups) else ''
    for g in po_groups:
        gq = sum(float(ln.qty or 0) for ln in g.lines)
        if abs(gq - merge_qty) < 1e-6:
            return {'status': 'OK',
                    'detail': '客户PO%s（%s）数量合计 %g == 二维表合计 %g'
                              % (tag, getattr(g, 'key', '') or getattr(g, 'source', ''), gq, merge_qty)}
    # 无数量吻合组：单组才报数量不一致，多组则无法自动判定对应哪一组
    if len(po_groups) == 1:
        g = po_groups[0]
        gq = sum(float(ln.qty or 0) for ln in g.lines)
        return {'status': '数量不一致',
                'detail': '客户PO%s 数量合计 %g，二维表合计 %g，差 %g'
                          % (tag, gq, merge_qty, round(gq - merge_qty, 4))}
    qty_list = ', '.join('%s:%g' % (getattr(g, 'key', '') or '组', sum(float(ln.qty or 0) for ln in g.lines))
                         for g in po_groups[:8])
    return {'status': '需人工核对',
            'detail': '客户PO%s 有 %d 个分单（%s），无一与二维表合计 %g 吻合；'
                      '无法确定对应关系，请看备注/图片或跑 --preprocess'
                      % (tag, len(po_groups), qty_list, merge_qty)}


def try_merge_first(files, invoices, pkg_dir, root_dir=None, notes=None, po_groups=None):
    """二维表优先路径（客户 PO 为准 → 核二维表 → 核 PI）。

    判定口径（已实测：21/21 有二维表的包，R5 数量合计 == PI 总量）：
      只要某张二维表的数量合计 == 某张 PI 的总数量，就接管核对。
    配对用「分层对齐」：一对一数量精确匹配 + 剩余聚合对比；聚合也不等时
    不硬猜，输出「待人工核对」并附上文字备注/图片清单线索。

    返回 (results, meta)；二维表合计与所有 PI 都不符时返回 (None, meta)，
    由 main.py 退回原路径。
    """
    from . import alignment

    meta = {'merge_files': [], 'used': False, 'reason': ''}
    merges = find_merge_files(files)
    meta['merge_files'] = [os.path.relpath(f, pkg_dir) for f in merges]
    if not merges or not invoices:
        meta['reason'] = '无二维表或无 PI'
        return None, meta

    groups = []
    for mf in merges:
        try:
            rows = parse_merge(mf)
        except Exception as e:
            meta['reason'] = '二维表解析失败 %s: %s' % (os.path.basename(mf), e)
            continue
        if rows:
            groups.append((mf, rows))
    if not groups:
        return None, meta

    # 每个 PI 找数量合计相符的二维表分组（一包多 PI 时各取一张）。
    # 多张 PI 可能是同一批货的 CI+PI 副本（数量相同）——只取一张，避免第二张抢不到表。
    # 某张 PI 合计对不上时跳过它（不是整个包失败），只要有一张配上就接管。
    used_groups = set()
    seen_totals = set()
    results = []
    pair_log = []
    for iv in invoices:
        # 去重：同数量合计视为同一批货（CI/PI 副本），只处理第一张
        tk = round(iv.total_qty or 0, 4)
        if tk in seen_totals:
            continue
        seen_totals.add(tk)
        chosen = None
        for gi, (mf, rows) in enumerate(groups):
            if gi in used_groups:
                continue
            total = sum(r['qty'] for r in rows)
            if abs(total - (iv.total_qty or 0)) < 1e-6:
                chosen = gi
                break
        if chosen is None:
            # 该 PI 无对应二维表——跳过，不整体失败
            continue
        used_groups.add(chosen)
        mf, rows = groups[chosen]

        # 分层对齐：精确一对一 + 剩余聚合（解决多对多）
        rec = alignment.reconcile(rows, iv.lines)
        check_lines = alignment.make_check_lines(rows, iv.lines, rec)
        for i, j in rec['exact_pairs']:
            pair_log.append('%s ↔ PI行%d' % (rows[i]['sheet'], j + 1))

        # 构造结果：数量完全来自二维表（客户 PO 口径），品名/单价/金额取 PI 行
        res = CheckResult(order=iv.order or '')
        res.po_qty = sum(r['qty'] for r in rows)
        res.pi_qty = iv.total_qty
        res.qty_diff = round(res.po_qty - (iv.total_qty or 0), 4)
        res.inv_amount = iv.total_amount
        res.line_checks = check_lines
        res.price_source = 'PI'

        # 金额校验（逐行小计 + 票面合计）
        calc, amount_bad = 0.0, []
        for ln in iv.lines:
            if ln.unit_price is not None:
                expect = round((ln.qty or 0) * ln.unit_price, 2)
                if ln.amount is not None and abs(expect - ln.amount) > checker.TOL:
                    amount_bad.append('%s: %g×%g=%g，票面 %g' % (
                        ln.name[:24], ln.qty, ln.unit_price, expect, ln.amount))
                calc += expect
            elif ln.amount is not None:
                calc += ln.amount
        for _n, _a in iv.adjustments:
            calc += _a
        res.calc_amount = round(calc, 2)
        if iv.total_amount is not None:
            res.amount_diff = round(res.calc_amount - iv.total_amount, 2)

        # 总状态：数量对齐 OK，再看金额
        if rec['status'] != 'OK':
            res.status = '待人工核对（数量多对多）'
        elif res.amount_diff is not None and abs(res.amount_diff) > checker.TOL:
            res.status = '金额不一致'
        elif amount_bad:
            res.status = '金额不一致'
        else:
            res.status = 'OK'

        res.notes.insert(0, '二维表来源: %s（客户 PO 口径，数量合计 %s）'
                         % (os.path.relpath(mf, pkg_dir), res.po_qty))
        res.notes.insert(1, 'PI来源: %s' % iv.source)
        res.notes.append('核对链: 客户PO → 二维表 → PI；' + rec['detail'])

        # ---- 三段独立状态 ----
        # A 段：客户 PO → 二维表（数量指纹；脏件降级为需人工核对）
        stage_a = _check_po_to_merge(po_groups, rows, res, pkg_dir)
        # B 段：二维表 → PI（分层对齐结果）
        stage_b = {'status': rec['status'], 'detail': rec['detail']}
        # C 段：PO → PI 是前两跳的传递，暂不单独执行
        res.stages = {'A_客户PO→二维表': stage_a,
                      'B_二维表→PI': stage_b,
                      'C_PO→PI': {'status': '传递推导（未单独核对）', 'detail': 'A+B 通过即隐含通过'}}
        if amount_bad:
            res.notes.append('逐行小计有误：' + '；'.join(amount_bad[:5]))
        if res.amount_diff is not None and abs(res.amount_diff) > checker.TOL:
            res.notes.append('金额合计不符：逐行算 %g，票面 %g，差 %g'
                             % (res.calc_amount, iv.total_amount, res.amount_diff))

        # 对不上时：附文字备注 + 图片清单线索，不硬猜
        if res.status != 'OK' or rec['agg_sheets'] or rec['agg_lines']:
            if notes:
                rel = relevant_notes(notes, rows, iv.lines)
                if rel:
                    formatted = ['[%s] %s' % (x['source'], x['text'])
                                 for x in rel[:8] if isinstance(x, dict) and x.get('text')]
                    if formatted:
                        res.notes.append('【客户要求/降级备注】' + ' | '.join(formatted))
                imgs = notes.get('image_notes', [])
                if imgs:
                    res.notes.append('【图片备注，需人工查看】'
                                     + ' | '.join('%s(%s张)' % (x['source'], x['count'])
                                                  for x in imgs[:5] if isinstance(x, dict)))
        results.append(res)

    if not results:
        meta['reason'] = '无 PI 的数量合计与二维表匹配'
        return None, meta
    meta['used'] = True
    meta['pairs'] = pair_log
    meta['notes_attached'] = bool(notes)
    return results, meta


def relevant_notes(notes, rows, inv_lines, limit=8):
    """从备注池里挑与本次二维表/PI 品名相关的降级说明。"""
    from . import notes as notes_mod
    names = [r['name'] for r in rows] + [ln.name for ln in inv_lines]
    return notes_mod.relevant(notes, names, limit=limit)
