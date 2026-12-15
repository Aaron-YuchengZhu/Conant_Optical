"""核对逻辑：数量、金额、品名逐行对齐。

核对只依赖统一中间模型（POGroup + Invoice + Mapping）。
"""
from .names import name_key, fuzzy_ratio, norm
from .models import CheckResult


TOL = 0.02  # 金额容差（USD）


def match_invoice_line(po_name, inv_lines, mapping, po_qty=None, used=None):
    """给一个 PO 品名找对应的 PI 行。

    优先级：
      1. 对照表硬映射（PO 品名 -> 发票品名）
      2. 归一化相等
      3. 相似度兜底（>=0.82）
      4. 数量指纹兜底：PO 品名无法语意识别时，数量是稳定的一一对应键
         （如 SOLO-150 的西语 CEFIR、HLIN-287 的缩写 FIN PROG）
    返回 (line, match_type, confidence)
    """
    k = name_key(po_name)
    # 1) 对照表
    if mapping:
        m = mapping.get(k)
        if m:
            ik = m.get('invoice_key', '')
            for ln in inv_lines:
                if norm(ln.raw_name) == ik:
                    return ln, '对照表', 1.0
            for ln in inv_lines:
                if ik and ik in norm(ln.raw_name):
                    return ln, '对照表(包含)', 0.95
    # 2) 归一化相等
    for ln in inv_lines:
        if name_key(ln.raw_name) == k:
            return ln, '归一化', 1.0
    # 3) 相似度
    best, best_r = None, 0.0
    for ln in inv_lines:
        r = fuzzy_ratio(po_name, ln.raw_name)
        if r > best_r:
            best, best_r = ln, r
    if best is not None and best_r >= 0.82:
        return best, '相似度', best_r
    # 4) 数量指纹：PO 每行数量 ↔ 唯一未用 PI 行数量（容差 1e-6）
    if po_qty is not None and used is not None:
        for ln in inv_lines:
            if id(ln) in used:
                continue
            if ln.qty is not None and abs(ln.qty - po_qty) < 1e-6:
                return ln, '数量指纹', 0.6
    return None, '未匹配', best_r


def check_group(group, inv, mapping=None, merge_info=None):
    """核对一个 POGroup 与一张 Invoice。"""
    res = CheckResult(order=inv.order or group.order)
    res.po_qty = sum(l.qty for l in group.lines)
    res.pi_qty = inv.total_qty if inv.total_qty is not None else sum(l.qty for l in inv.lines)
    res.qty_diff = round(res.po_qty - res.pi_qty, 4)
    res.inv_amount = inv.total_amount
    res.price_source = 'PI'

    notes = []
    line_checks = []
    used = set()

    # 数量：总量 + 逐行
    for pl in group.lines:
        ln, mt, conf = match_invoice_line(pl.raw_name, inv.lines, mapping,
                                          po_qty=pl.qty, used=used)
        if ln is None:
            line_checks.append({
                'po_name': pl.raw_name, 'po_qty': pl.qty,
                'pi_name': '', 'pi_qty': None, 'match': '未匹配',
                'status': '品名未匹配',
            })
            notes.append('品名未匹配：%s (PO %g)' % (pl.raw_name, pl.qty))
            continue
        used.add(id(ln))
        dq = round(pl.qty - ln.qty, 4)
        line_checks.append({
            'po_name': pl.raw_name, 'po_qty': pl.qty,
            'pi_name': ln.raw_name, 'pi_qty': ln.qty,
            'qty_diff': dq, 'unit_price': ln.unit_price,
            'line_amount': ln.amount, 'match': mt,
            'confidence': round(conf, 3),
            'status': 'OK' if abs(dq) < 1e-6 else '数量不一致',
        })

    # PI 里没被匹配的明细（可能多报）
    for ln in inv.lines:
        if id(ln) not in used:
            line_checks.append({
                'po_name': '', 'po_qty': None,
                'pi_name': ln.raw_name, 'pi_qty': ln.qty,
                'status': 'PI有PO无',
            })
            notes.append('PI 有但 PO 无对应品名：%s (%g)' % (ln.raw_name, ln.qty))

    # 金额：逐行小计 + 总价
    calc = 0.0
    amount_bad = []
    for ln in inv.lines:
        if ln.unit_price is not None:
            expect = round(ln.qty * ln.unit_price, 2)
            if ln.amount is not None and abs(expect - ln.amount) > TOL:
                amount_bad.append('%s: %g×%g=%g，票面 %g' % (
                    ln.raw_name[:30], ln.qty, ln.unit_price, expect, ln.amount))
            calc += expect
        elif ln.amount is not None:
            calc += ln.amount
        else:
            notes.append('缺单价/金额：%s' % ln.raw_name[:40])
    # 调整项（运费/折扣/杂费）计入票面合计，但不计入逐行小计校验
    for adj_name, adj_amt in inv.adjustments:
        calc += adj_amt
        notes.append('调整项：%s %g' % (adj_name, adj_amt))
    res.calc_amount = round(calc, 2)
    if inv.total_amount is not None:
        res.amount_diff = round(res.calc_amount - inv.total_amount, 2)
        if abs(res.amount_diff) > TOL:
            notes.append('金额合计不符：逐行算 %g，票面 %g，差 %g' % (
                res.calc_amount, inv.total_amount, res.amount_diff))
        if amount_bad:
            notes.append('逐行小计有误：' + '；'.join(amount_bad[:5]))

    res.line_checks = line_checks
    res.notes = notes

    # 五步业务员核对规则（2.4.4）：只有 PO 与 PI 两方时，技术参数差异先记
    # 「需人工复核」，不直接判错——缺二维表做第三方投票，硬判容易误伤。
    from . import fivestep
    step_pairs = [{'客户PO': lc['po_name'], 'PI': lc['pi_name']}
                  for lc in line_checks if lc.get('po_name') and lc.get('pi_name')]
    step_findings = fivestep.evaluate_pairs(step_pairs)
    for f in step_findings:
        if f['level'] == '不一致':
            f['level'] = '需人工复核'
    fivestep.apply_to_result(res, step_findings)
    for f in step_findings:
        notes.append('【%s】%s（少数派：%s）' % (
            f['step_name'], f['detail'], '、'.join(f['minority']) or '未定位'))

    # 总状态
    if any(c['status'] == '品名未匹配' for c in line_checks):
        res.status = '品名不一致'
    elif abs(res.qty_diff) > 1e-6:
        res.status = '数量不一致'
    elif res.amount_diff is not None and abs(res.amount_diff) > TOL:
        res.status = '金额不一致'
    elif any(c['status'] == 'PI有PO无' for c in line_checks):
        res.status = '品名不一致'
    else:
        res.status = 'OK'
    return res
