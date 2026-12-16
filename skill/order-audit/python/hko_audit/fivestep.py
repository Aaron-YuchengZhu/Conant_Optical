# -*- coding: utf-8 -*-
"""五步业务员核对规则——统一判定层（2.4.4）。

规则来源：references/report-output.md「核对环节按业务员实际填写顺序分组」。
    直径归类 → 光度正负 → 二维表填位 → 数量金额 → 需补充再跑

2.4.3 及以前这套顺序只用于报告分组，没有进入判定逻辑：Python 只按数量对齐，
legacy 的 Sig4() 不含直径、光度文字被剥掉。结果品名去掉 MR74/uv++、φ65→φ75、
光度 -2.00→0.00、小计和明细同步改数量都能通过。

本模块把跨语言稳定的技术参数抽成 token 组，**逐对单据**比对（不是整包聚合，
整包聚合会让不同产品组合误报）：
    直径（直径归类）：φ65 / 65mm / 直径65
    光度（光度正负）：-2.00 / +4.00 / -0.25 / 0.00
    品名技术位（二维表填位）：折射率、基弯、材质码(MR74)、膜层(uv++)
三方投票：两份一致、第三份不同或没写 → 定位第三份；只有两份时差异记
「需人工复核」，不硬判，避免缺第三方证据时误伤。
"""
import re
from collections import Counter
import unicodedata

STEPS = {
    '1': '直径归类',
    '2': '光度正负',
    '3': '二维表填位',
    '4': '数量金额',
    '5': '需确认',
}

GROUPS = ('直径', '光度', '折射率', '基弯', '材质', '膜层')
_GROUP_STEP = {
    '直径': '1', '光度': '2',
    '折射率': '3', '基弯': '3', '材质': '3', '膜层': '3',
}

_RE_DIA_MARK = re.compile(
    r'(?:[φϕΦ¢￠Øø]|直径|diam(?:eter)?)\s*[:：]?\s*'
    r'((?:\d{2}\s*[/、,]\s*)*\d{2})', re.I)
_RE_DIA_MM = re.compile(r'(?<![\d.])(\d{2})\s*mm\b', re.I)
_RE_POWER_CAND = re.compile(r'([+-]?\d{1,2}\.\d{2})(?!\d)')
_RE_INDEX = re.compile(r'\b1\.\d{2,3}\b')
_RE_BASE = re.compile(r'(?:base|弯度|基弯)\s*[:：]?\s*(\d{3})\b', re.I)
_RE_MAT = re.compile(r'\b(MR|CR|TR)[\s\-–]*(\d{1,2})\b', re.I)
_RE_COAT = re.compile(
    r'\buv\s*\+{0,2}\b|加硬|硬膜|hard\s*coat|hmc|\bmc\b|镀膜|\bar\s*coat', re.I)


def _text(v):
    if v is None:
        return ''
    s = unicodedata.normalize('NFKC', str(v))
    return s.replace('，', ',').replace('＋', '+').replace('－', '-')


def _diameters(s):
    out = set()
    for m in _RE_DIA_MARK.finditer(s):
        for p in re.split(r'[/、,]', m.group(1)):
            p = p.strip()
            if p.isdigit() and 40 <= int(p) <= 90:
                out.add(str(int(p)))
    for m in _RE_DIA_MM.finditer(s):
        p = m.group(1)
        if 40 <= int(p) <= 90:
            out.add(str(int(p)))
    return sorted(out)


def _powers(s):
    """抽光度 token。带符号保留；无符号只收 0.xx（1.xx 是折射率）。"""
    cands = [(m.group(1), m.start()) for m in _RE_POWER_CAND.finditer(s)]
    signed = [t for t, _ in cands if t[:1] in '+-']
    out = []
    for t, _ in cands:
        if t[:1] in '+-':
            out.append(t)
        elif float(t) < 1.0 and signed:
            out.append('+' + t)
    seen, uniq = set(), []
    for t in out:
        if t not in seen:
            seen.add(t)
            uniq.append(t)
    return uniq


def _coat_token(raw):
    t = re.sub(r'\s+', '', _text(raw)).lower()
    if 'uv' in t:
        return 'uv' + ('+' * t.count('+'))
    if '加硬' in t or 'hardcoat' in t or t == 'hmc':
        return 'hardcoat'
    if '镀膜' in t or t == 'mc':
        return 'mc'
    if 'arcoat' in t or t == 'ar':
        return 'ar'
    return t


def tech_profile(text):
    """一段品名文字 → 跨语言稳定的技术参数 token 组。"""
    s = _text(text)
    if not s.strip():
        return {}
    prof = {}
    d = _diameters(s)
    if d:
        prof['直径'] = d
    p = _powers(s)
    if p:
        prof['光度'] = p
    # 1.499 与 1.50 是同一折射率的两种写法，统一到两位小数再比
    idx = sorted({'%.2f' % float(x) for x in _RE_INDEX.findall(s)})
    if idx:
        prof['折射率'] = idx
    base = sorted(set(_RE_BASE.findall(s)))
    if base:
        prof['基弯'] = base
    mat = sorted({'%s%s' % (m.group(1).upper(), m.group(2))
                  for m in _RE_MAT.finditer(s)})
    if mat:
        prof['材质'] = mat
    coat = sorted({_coat_token(m.group(0)) for m in _RE_COAT.finditer(s)})
    if coat:
        prof['膜层'] = coat
    return prof


def _fmt(group, values):
    return (' ' if group == '光度' else '/').join(values)


def _same_product(pair, profs):
    """确认几种写法说的是同一片产品，避免按数量配对时错配不同品名。

    身份证据：折射率/材质/膜层任一 shared，或原文相似度 ≥0.6。
    直径本身可能是被改字段，不能当身份证据。
    PO 缺席（矩阵型脏件）时用 PI 做锚点；此时按数量配对仍可能错配，
    所以调用方对两方证据只作「需人工复核」，不做硬判。
    """
    if '二维表' not in profs:
        return False
    anchor = profs.get('客户PO') or profs.get('PI')
    if not anchor:
        return False
    mine = profs['二维表']
    for g in ('折射率', '材质', '膜层'):
        if g in mine and g in anchor and set(mine[g]) & set(anchor[g]):
            return True
    from difflib import SequenceMatcher
    a, b = _text(pair.get('二维表')).lower(), _text(pair.get('客户PO') or pair.get('PI')).lower()
    return SequenceMatcher(None, a, b).ratio() >= 0.6


def evaluate_pairs(pairs):
    """逐对单据比对技术参数，只认「客户PO+PI 一致、二维表被改」这一种硬证据。

    pairs: [{'客户PO': 品名 or '', '二维表': 品名 or '', 'PI': 品名 or ''}, ...]
    返回 findings: [{step, step_name, level, group, values, minority, detail}]
      level = '不一致' | '需人工复核'
    """
    findings = []
    seen = set()
    for pair in pairs:
        profs = {lab: tech_profile(name) for lab, name in pair.items() if _text(name).strip()}
        # 业务口径：客户 PO 为准 → 核二维表 → 核 PI。
        # 硬证据只在「PO+PI 一致、二维表不同」时成立；PO 缺席（矩阵型脏件）
        # 时降级为「PI 锚点 + 二维表」两方软判定，记「需人工复核」不硬判，
        # 避免这类订单的品名改动被整段跳过（2.4.8 漏检边界）。
        if not {'PI', '二维表'} <= set(profs):
            continue
        if not _same_product(pair, profs):
            continue
        labs = sorted(profs)
        for group in GROUPS:
            present = {lab: profs[lab][group] for lab in labs if group in profs[lab]}
            absent = [lab for lab in labs if lab not in present]
            # 主证据：客户PO 与 PI 都写了且一致，二维表写了不同值或干脆没写。
            minority = level = None
            anchor_val = None
            if group == '直径' and '二维表' in present:
                other = present.get('客户PO') or present.get('PI')
                if other and set(other) & set(present['二维表']):
                    # 40 vs 40/68 这类「一个写全、一个写简」是正常写法差异
                    continue
            if ('客户PO' in present and 'PI' in present
                    and present['客户PO'] == present['PI']
                    and not (set(present) - {'客户PO', 'PI', '二维表'})
                    and ('二维表' not in present
                         or present['二维表'] != present['客户PO'])):
                minority, anchor_val = ['二维表'], present['客户PO']
                # 膜层各家缩写差异极大（hardcoat/uv/UV++ 混写）；直径单独不同
                # 是业务允许的写法差异（legacy 也只作待甄别）→ 都不硬判。
                level = ('需人工复核' if group in ('膜层', '直径')
                         else '不一致')
            elif ('客户PO' not in profs and 'PI' in present and '二维表' in present
                  and group in ('直径', '光度', '材质', '膜层', '折射率', '基弯')
                  and present['PI'] != present['二维表']):
                # PO 缺席（矩阵型脏件）时只有 PI 一个锚点：二维表写了不同值。
                # 「删字段」不在这里报——二维表 sheet 名本就不写膜层全称
                # （PI 写 hardcoat/uv，二维表常省略），是正常写法差异；
                # 真正的删字段（去 MR8/uv++）由 merge_first 的同 sheet
                # 品名自洽检查覆盖。按数量配对仍可能错配不同产品，
                # 统一只作待甄别，不硬判。
                minority, anchor_val = ['二维表'], present['PI']
                level = '需人工复核'
            if minority is None:
                continue
            if group == '折射率' and '二维表' not in present:
                # 二维表 sheet 名常常不写折射率，省略不算删字段
                continue
            sig = (group, tuple(anchor_val))
            if sig in seen:
                continue
            seen.add(sig)
            step = _GROUP_STEP[group]
            # 直观文案（2.5.0）：值不同写「字段 旧→新」，缺失写「值缺失」。
            # 不写 PI=xx/二维表=未写 这种内部字段名，业务一眼能看懂改了什么。
            anchor_txt = _fmt(group, anchor_val)
            mine = present.get('二维表')
            if mine is None:
                detail = '%s缺失' % anchor_txt
            else:
                detail = '%s %s→%s' % (group, anchor_txt, _fmt(group, mine))
            findings.append({
                'step': step,
                'step_name': STEPS[step],
                'level': level,
                'group': group,
                'values': {lab: (_fmt(group, profs[lab][group])
                                 if group in profs[lab] else '未写') for lab in labs},
                'minority': minority,
                'detail': detail,
            })
    return findings


def pairs_from_sources(exact_pairs, merge_rows, inv_lines,
                       po_lines=None, po_qty_lookup=None):
    """把对齐结果转成逐对品名字典，供 evaluate_pairs 使用。

    exact_pairs: [(sheet_idx, line_idx)]，只核精确配对；聚合层本来就是待人工。
    po_lines: 可选，按数量指纹给每个 sheet 找一条 PO 品名（每个只用一次）。
    """
    used_po = set()
    out = []
    for i, j in exact_pairs:
        if i >= len(merge_rows) or j >= len(inv_lines):
            continue
        pair = {'二维表': merge_rows[i].get('name', ''),
                'PI': inv_lines[j].raw_name}
        if po_lines:
            q = merge_rows[i].get('qty')
            hit = None
            for k, pl in enumerate(po_lines):
                if k in used_po:
                    continue
                if q is not None and pl.qty is not None and abs(pl.qty - q) < 1e-6:
                    hit = k
                    break
            if hit is not None:
                used_po.add(hit)
                pair['客户PO'] = po_lines[hit].raw_name
        out.append(pair)
    return out


def apply_to_result(res, findings):
    """把 findings 写进 CheckResult.steps；返回最高级别的硬判定文本（无则 None）。

    2.5.2（阶段 1）：finding 可带 should/actual/locations/hidden（namecheck
    四类判定产出），原样保留在 steps[环节]['findings']，报告按显式字段渲染；
    无显式字段的 finding（fivestep/光度矩阵）沿用「同环节合并一行」旧口径。
    """
    steps = {v: {'status': '通过', 'detail': '', 'findings': []} for v in STEPS.values()}
    hardest = None
    for f in findings:
        name = f['step_name']
        cur = steps[name]
        if cur['status'] == '通过' or f['level'] == '不一致':
            cur['status'] = f['level']
        cur['detail'] = (cur['detail'] + '；' if cur['detail'] else '') + f['detail']
        _item = {
            'detail': f['detail'], 'level': f['level'],
            'should': f.get('should'), 'actual': f.get('actual'),
            'locations': f.get('locations') or [], 'hidden': bool(f.get('hidden')),
        }
        # 2.6.6：报告渲染元数据（箭头化/区域化）必须透传，否则 F 列区域化失效
        for _k in ('kind', 'area', 'fields'):
            if _k in f:
                _item[_k] = f[_k]
        cur['findings'].append(_item)
        if f['level'] == '不一致' and hardest is None:
            hardest = name + '不一致'
    res.steps = steps
    return hardest
