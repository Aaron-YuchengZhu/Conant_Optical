# -*- coding: utf-8 -*-
"""多对多对齐：二维表 sheet ↔ PI 行。

业务口径（用户 2026-12-04 明确）：
    客户 PO 为准 → 核二维表 → 再核 PI；客户要求有时做不到，备注会写降级了哪些；
    对不上的时候去看表格上的文字备注和图片备注，不要硬猜。

因此本模块不强求「每个 sheet 精确配一个 PI 行」，而是分层给出可核对的证据：
  1. 一对一精确数量匹配（最可靠）；
  2. 剩余部分做聚合对比（sheet 合计 vs PI 行合计）——相等即视为多对多对齐；
  3. 仍不等 → 输出「待人工核对」明细 + 备注/图片线索，交给业务判断。
"""
import re

from .names import norm

from collections import defaultdict


def _num(v):
    try:
        return float(v) if v is not None else 0.0
    except (TypeError, ValueError):
        return 0.0


def reconcile(merge_rows, inv_lines):
    """二维表 sheet ↔ PI 行的分层核对。

    返回 dict:
      exact_pairs   : [(sheet_idx, line_idx)]  数量精确一对一
      agg_sheets    : [sheet_idx]  剩余 sheet（聚合层）
      agg_lines     : [line_idx]   剩余 PI 行（聚合层）
      agg_diff      : float  剩余数量差
      status        : 'OK' | '待人工核对'
      detail        : 人读说明
    """
    rows_q = [_num(r.get('qty')) for r in merge_rows]
    lines_q = [_num(ln.qty) for ln in inv_lines]

    # 1) 一对一精确匹配：优先消耗数量唯一的项
    used_r, used_l = set(), set()
    order = sorted(range(len(rows_q)), key=lambda i: rows_q[i])
    for i in order:
        cand = [j for j in range(len(lines_q))
                if j not in used_l and abs(rows_q[i] - lines_q[j]) < 1e-6]
        if cand:
            used_r.add(i)
            used_l.add(min(cand, key=lambda j: abs(j - i)))

    agg_r = [i for i in range(len(rows_q)) if i not in used_r]
    agg_l = [j for j in range(len(lines_q)) if j not in used_l]
    mq = sum(rows_q[i] for i in agg_r)
    pq = sum(lines_q[j] for j in agg_l)
    diff = round(mq - pq, 4)

    status = 'OK' if not agg_r and not agg_l or (
        agg_r and agg_l and abs(diff) < 1e-6) else '待人工核对'
    if not agg_r and agg_l:
        # sheet 全部一对一消耗完，PI 还有剩余 → 通常是有调整/未下单行
        status = '待人工核对'
    if agg_r and not agg_l:
        status = '待人工核对'

    return {
        'exact_pairs': [(i, min([j for j in range(len(lines_q))
                                 if abs(rows_q[i] - lines_q[j]) < 1e-6],
                                default=-1)) for i in sorted(used_r)],
        'agg_sheets': agg_r, 'agg_lines': agg_l, 'agg_diff': diff,
        'status': status,
        'detail': ('一对一 %d 组；剩余二维表 sheet %d 张(%g) ↔ PI 行 %d 条(%g)，差 %g'
                   % (len(used_r), len(agg_r), mq, len(agg_l), pq, diff)),
    }


def make_check_lines(merge_rows, inv_lines, rec):
    """把 reconcile 结果转成报告的逐行明细（原单表述 / 二维表表述）。"""
    out = []
    for i, j in rec['exact_pairs']:
        ln = inv_lines[j]
        out.append({'po_name': merge_rows[i]['name'], 'po_qty': merge_rows[i]['qty'],
                    'pi_name': ln.name, 'pi_qty': ln.qty, 'qty_diff': 0,
                    'unit_price': ln.unit_price, 'line_amount': ln.amount,
                    'match': '数量精确', 'status': 'OK'})
    if rec['agg_sheets'] or rec['agg_lines']:
        mnames = '；'.join('%s(%g)' % (merge_rows[i]['name'], merge_rows[i]['qty'])
                          for i in rec['agg_sheets'][:12])
        pnames = '；'.join('%s(%g)' % (inv_lines[j].name, inv_lines[j].qty)
                          for j in rec['agg_lines'][:12])
        out.append({'po_name': mnames, 'po_qty': sum(_num(merge_rows[i]['qty']) for i in rec['agg_sheets']),
                    'pi_name': pnames, 'pi_qty': sum(_num(inv_lines[j].qty) for j in rec['agg_lines']),
                    'qty_diff': rec['agg_diff'], 'unit_price': None,
                    'line_amount': None, 'match': '多对多待核',
                    'status': '需人工核对' if rec['agg_diff'] else 'OK'})
    return out
