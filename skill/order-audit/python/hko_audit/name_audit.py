"""阶段 1：品名映射判定（legacy audit.ps1 L1050-1245 / L1896-2110 / L2335-2386）。

只负责「对照表映射」证据：
  - 客户 PO 品名 → 公司品名时丢失材质码（典型：对照表 B69 漏 MR8）
  - 发票品名只能近似命中对照表
弱证据（仅直径/用词差异）不进 issue，写进 notes 供待甄别统计。
"""
import os
import re

from . import mapping, names
from .excel import read_sheets, cell_text

PO_LABELS = ('product type', '品名', 'item', 'description', '产品描述', '描述')


def po_product_from_file(path):
    """客户 PO 品名：从 PO 前 30 行的标签单元格取，矩阵型 PO 也适用。"""
    if not path or not os.path.isfile(path):
        return ''
    try:
        sheets = read_sheets(path, max_rows=40)
    except Exception:
        return ''
    for rows in sheets.values():
        for row in rows[:30]:
            cells = [cell_text(v) for v in row]
            for i, c in enumerate(cells):
                if c.strip().lower().rstrip(':：') not in PO_LABELS:
                    continue
                for v in cells[i + 1:]:
                    if v.strip():
                        return v.strip()
    return ''


def find_po_file(order, manifest_files, pkg_dir):
    files = manifest_files or []
    for f in files:
        if f.get('role') in ('PO', 'PO_RAW') and order and order in f.get('file', ''):
            return os.path.join(pkg_dir, f['file'])
    # HKO 部分「FOR ... minus」被 classify 误降级为 DROP，legacy 仍按 PO 读品名；
    # 这里只取同订单、非二维表/PI、文件名带 FOR 的原件，避免把备注图片当 PO。
    for f in files:
        fn = f.get('file', '')
        if (f.get('role') not in ('MERGE', 'PI') and order and order in fn
                and ' FOR ' in fn and fn.lower().endswith(('.xls', '.xlsx'))):
            return os.path.join(pkg_dir, fn)
    return ''


def strip_pi_quantity(desc):
    """PI 品名行尾的数量「...(357)」不是品名，legacy Read-Pi 已剥离。"""
    s = str(desc or '').strip()
    return re.sub(r'\(\s*\d+(?:\.\d+)?\s*\)\s*$', '', s).strip()


def _mats(sig):
    return [x for x in names.sig_part(sig, 3).split('+') if x]


def _lost_materials(po_name, company_name):
    """PO 原品名有、对照表公司品名没有的材质码。1.50 的 CR39 属可省略。"""
    raw = names.product_sig(po_name)
    mapped = names.product_sig(company_name)
    lost = [m for m in _mats(raw) if m not in _mats(mapped)]
    if names.sig_part(mapped, 0) == '1.50':
        lost = [m for m in lost if m != 'CR39']
    return sorted(set(lost))


def judge_order(order, res, po_path, pi_desc, p1, p2, merge_name=''):
    """返回 (issues, notes)。issue 为 dict(detail, note)。"""
    issues, notes = [], []
    has_merge_tamper = any(
        '二维表品名' in str((sv or {}).get('detail', ''))
        for sv in (getattr(res, 'steps', None) or {}).values()
        if isinstance(sv, dict))
    po_name = po_product_from_file(po_path)
    if po_name:
        r1, m1, ev1 = mapping.match_layered(po_name, p1, 'Customer')
        if r1:
            lost = _lost_materials(po_name, r1.get('Company', ''))
            if lost:
                codes = '/'.join(lost)
                loc = '对照表 %s%d %s列' % (
                    r1.get('Sheet', ''), r1.get('Row', 0), r1.get('CompanyCol', ''))
                issues.append({
                    'detail': '对照表未写材质码 %s；需人工复核后重测；复核位置见问题文件名处' % codes,
                    'note': '【品名复核】%s公司品名「%s」漏了材质码 %s（PO「%s」）'
                            % (loc, r1.get('Company', ''), codes, po_name),
                })
            sig_po = names.product_sig(r1.get('Company', ''))
            if m1 not in ('精确', '归一化'):
                notes.append('【品名映射】PO 品名按%s命中对照表第 %s 行'
                             % (m1, r1.get('Row', '')))
            # 弱证据：只有直径/用词差异，不计异常（legacy 的「待甄别」）
            mg = str(merge_name or '').lstrip('#').split('；')[0].strip()
            if mg and not has_merge_tamper:
                sig_mg = names.product_sig(mg)
                if (names.sig4(sig_po) == names.sig4(sig_mg)
                        and (names.sig_part(sig_po, 4) != names.sig_part(sig_mg, 4)
                             or names.residual_text(r1.get('Company', ''))
                             != names.residual_text(mg))):
                    notes.append('【待甄别】二维表与对照表仅直径/用词略有出入；无需处理')
        else:
            notes.append('【品名映射】客户 PO 品名未命中对照表：%s' % po_name)

    pi_desc = strip_pi_quantity(pi_desc)
    if pi_desc and p2:
        r2, m2, ev2 = mapping.match_layered(pi_desc, p2, 'Invoice', is_invoice=True)
        if r2 and (m2.startswith('近似') or m2 in ('签名一致(缺直径)',)):
            issues.append({
                'detail': '发票品名近似匹配；需人工复核后重测；复核位置见问题文件名处',
                'note': '【品名】发票品名「%s」%s命中「%s」（对照表 %s 第 %s 行）'
                        % (pi_desc, m2, r2.get('Invoice', ''),
                           r2.get('Sheet', ''), r2.get('Row', '')),
            })
    return issues, notes
