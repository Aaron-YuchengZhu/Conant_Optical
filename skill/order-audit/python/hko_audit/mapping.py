"""品名对照表：三级优先加载（包内 > 泛化测试集/对照表/ > U8）。

对照表典型布局：
  R9: 客户来单品名 | 发票品名 | 780品名 | 价格 | ...
  R10+: FINISHED BF FT28 1.50 CLEAR UC | 1.499 Finished Flat Top... | ... | 0.7 | ...
"""
import os
import re
from .excel import read_sheets, cell_text
from .names import (norm, norm_comma_dec, legacy_norm, match_key, legacy_sim,
                    alias_key, strip_power_loose, loose_sig, product_sig,
                    sig4, sig_usable)
from .models import Mapping

SEC1_HEADERS = ['客户来单品名', '客户品名', '客户型号', '客户来单', '客户订单号缩写',
                '来单', '原单品名', '原品名', '产品英文名', '翻单系统品名',
                'DESCRIPTION', 'DESCRIBTION', 'SPECIFICATION',
                'Customer Product', 'Customer Item', 'Customer Description',
                'Product Name', 'Item Description']
SEC2_HEADERS = ['发票品名', '发票', '发票名称', 'Invoice Product',
                'Invoice Description', 'Invoice Item', 'PI Description']
COMPANY_HEADERS = ['780品名', '780名称', '公司品名', '公司名', '公司', '中文品名',
                   '中文品种', '中文', '存货分类名称', '存货名称', '产品中文名',
                   '产品名称', '品种', '订单品名', '内部品名',
                   'Company Product', 'Internal Product', '存货']


def _col_letter(i):
    s = ''
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def _header_index(cells, headers):
    """表头按整格精确匹配；只在格子里夹了空格/序号时放宽，避免正文里的
    「公司规格」「公司条码」把备注列误认成公司品名列。"""
    lows = [h.lower() for h in headers]
    for j, c in enumerate(cells):
        t = re.sub(r'\s+', '', str(c or '').strip().lower())
        if t in lows:
            return j
    for j, c in enumerate(cells):
        t = re.sub(r'\s+', '', str(c or '').strip().lower())
        if any(h in t and len(t) <= len(h) + 4 for h in lows):
            return j
    return -1


def load_full(path):
    """加载 legacy 等价的两级映射池：p1(Customer→Company)、p2(Invoice→Company)。

    每条记录带 Sheet/Row/列字母，供报告的「应为/实为」和四方证据定位。
    无独立「发票品名」列时（HKO 表），p2 复用客户来单列，与 legacy 一致。
    """
    p1, p2 = [], []
    try:
        sheets = read_sheets(path)
    except Exception:
        return p1, p2
    for sname, rows in sheets.items():
        hrow, ccol, icol, cocol = -1, -1, -1, -1
        for i, row in enumerate(rows[:30]):
            cells = [cell_text(v) for v in row]
            a = _header_index(cells, SEC1_HEADERS)
            b = _header_index(cells, SEC2_HEADERS)
            c = _header_index(cells, COMPANY_HEADERS)
            if c >= 0 and (a >= 0 or b >= 0):
                hrow, ccol, icol, cocol = i, a, b, c
                break
        if hrow < 0:
            continue
        for i in range(hrow + 1, len(rows)):
            cells = [cell_text(v) for v in rows[i]]
            company = cells[cocol].strip() if cocol < len(cells) else ''
            customer = cells[ccol].strip() if ccol >= 0 and ccol < len(cells) else ''
            invoice = cells[icol].strip() if icol >= 0 and icol < len(cells) else customer
            row_no = i + 1
            if customer and company:
                p1.append({'Customer': customer, 'Company': company, 'Sheet': sname,
                           'Row': row_no, 'CustomerCol': _col_letter(ccol),
                           'CompanyCol': _col_letter(cocol)})
            if invoice and company:
                p2.append({'Invoice': invoice, 'Company': company, 'Sheet': sname,
                           'Row': row_no, 'InvoiceCol': _col_letter(icol if icol >= 0 else ccol),
                           'CompanyCol': _col_letter(cocol)})
    return p1, p2


def _method_for_rank(rank, score):
    return {7: '归一化', 6: '别名归一化', 5: '去光度段一致',
            4: '签名一致(扩展)', 3: '签名一致', 2: '签名一致(缺直径)'}.get(
                rank, '近似(%s)' % score)


def match_product(desc, pool, prop='Customer', threshold=0.55):
    """legacy Find-MapLoose 等价：归一化 > 别名 > 去光度 > 扩展签名 > 原签名 > 相似度。

    返回 None 或 dict(rec, method, score, rank, matched)。
    """
    if not desc or not pool:
        return None
    dkey = match_key(desc)
    dk = alias_key(desc)
    dpw = strip_power_loose(desc)
    dsig = product_sig(desc)
    dlsig = loose_sig(desc)
    ds4 = sig4(dlsig)
    cands = []
    for rec in pool:
        v = str(rec.get(prop) or '').strip()
        if not v:
            continue
        mk_eq = bool(dkey and match_key(v) == dkey)
        ck = alias_key(v)
        alias_eq = bool(dk and ck and dk == ck)
        pw_eq = bool(dpw and strip_power_loose(v) == dpw)
        c_sig = product_sig(v)
        c_lsig = loose_sig(v)
        lsig_ok = sig_usable(dlsig) and sig_usable(c_lsig)
        lsig_eq = bool(lsig_ok and c_lsig == dlsig)
        lsig4_eq = bool(lsig_ok and sig4(c_lsig) == ds4)
        score = legacy_sim(v, desc)
        if not (mk_eq or alias_eq or pw_eq or lsig_eq or lsig4_eq or score >= threshold):
            continue
        rank = 7 if mk_eq else 6 if alias_eq else 5 if pw_eq else 4 if lsig_eq else 2 if lsig4_eq else 1
        cands.append({'rec': rec, 'rank': rank, 'score': score, 'matched': v})
    if not cands:
        return None
    cands.sort(key=lambda x: (x['rank'], x['score']), reverse=True)
    top = cands[0]
    top['method'] = _method_for_rank(top['rank'], top['score'])
    top['candidates'] = cands[:3]
    return top


def match_layered(desc, pool, prop='Customer', is_invoice=False):
    """legacy 完整三级顺序：精确 → 归一化(/PI 近似≥0.7) → 分级兜底。

    返回 (rec, method, evidence)；evidence 为 match_product 结果或 None。
    """
    if not desc or not pool:
        return None, '未命中', None
    d = str(desc).strip()
    for rec in pool:
        if str(rec.get(prop) or '').strip() == d:
            return rec, '精确', None
    k = match_key(d)
    if k:
        for rec in pool:
            if match_key(rec.get(prop)) == k:
                return rec, '归一化', None
    if is_invoice:
        best, best_s = None, 0.0
        for rec in pool:
            s = legacy_sim(rec.get(prop), desc)
            if s > best_s:
                best, best_s = rec, s
        if best is not None and best_s >= 0.7:
            return best, '近似(%s)' % best_s, None
    ev = match_product(desc, pool, prop)
    if ev:
        return ev['rec'], ev['method'], ev
    return None, '未命中', None


def load_mapping(path, customer_keywords=None):
    """从一个对照表文件加载所有 sheet 的映射条目。

    返回 dict: norm(来单品名) -> {'invoice': 发票品名, 'price': float|None,
                                  'product780': str, 'sheet': str}
    """
    entries = {}
    try:
        sheets = read_sheets(path)
    except Exception:
        return entries

    for sheet_name, rows in sheets.items():
        for i, row in enumerate(rows):
            cells = [cell_text(v) for v in row]
            # 找表头：含「客户来单品名」与「发票品名」
            if i < 20 and any('客户来单品名' in c for c in cells) and any('发票品名' in c for c in cells):
                dcol = next(j for j, c in enumerate(cells) if '客户来单品名' in c)
                icol = next(j for j, c in enumerate(cells) if '发票品名' in c)
                pcol = next((j for j, c in enumerate(cells) if '价格' in c and 'USD' in c.upper() or
                             (j > icol and '价格' in c)), None)
                p780 = next((j for j, c in enumerate(cells) if '780' in c), None)
                # 从下一行开始读
                for r2 in rows[i + 1:]:
                    cs = [cell_text(v) for v in r2]
                    if dcol >= len(cs):
                        continue
                    po_name = cs[dcol].strip()
                    if not po_name:
                        continue
                    inv_name = cs[icol].strip() if icol < len(cs) else ''
                    if not inv_name:
                        continue
                    price = None
                    if pcol is not None and pcol < len(cs):
                        try:
                            price = float(cs[pcol])
                        except ValueError:
                            pass
                    product780 = cs[p780].strip() if p780 is not None and p780 < len(cs) else ''
                    # 一个单元格可能含多个来单品名（换行分隔），分别注册
                    for one in re.split(r'[\r\n]+', po_name):
                        key = norm(one)
                        if key and key not in entries:
                            entries[key] = {
                                'invoice': inv_name,
                                'invoice_key': norm(inv_name),
                                'price': price,
                                'product780': product780,
                                'sheet': sheet_name,
                            }
                break
    return entries


def load_for_package(pkg_dir, root_dir, customer_hint=''):
    """三级优先：包内 > 泛化测试集/对照表 > U8。同优先级可合并。

    返回 (merged_entries, evidence_list)
    """
    merged = {}
    evidence = []

    # 1) 包内
    for fn in os.listdir(pkg_dir):
        p = os.path.join(pkg_dir, fn)
        if not os.path.isfile(p) or not fn.lower().endswith(('.xlsx', '.xls')):
            continue
        if '对照' in fn or '对应' in fn or '品名' in fn:
            e = load_mapping(p)
            if e:
                merged.update(e)
                evidence.append(('包内', fn, len(e)))

    # 2) 泛化测试集/对照表/  —— 只在包内无覆盖时补充
    shared = os.path.join(root_dir, '对照表')
    if os.path.isdir(shared):
        for fn in os.listdir(shared):
            p = os.path.join(shared, fn)
            if not os.path.isfile(p) or not fn.lower().endswith(('.xlsx', '.xls')):
                continue
            # 用客户提示过滤（如 '美国eu' 在 sheet 名里）
            e = load_mapping(p)
            if e:
                added = 0
                for k, v in e.items():
                    if k not in merged:
                        merged[k] = v
                        added += 1
                if added:
                    evidence.append(('公共对照表', fn, added))

    # 3) U8（按客户编码过滤）—— 顶层 xlsx
    u8 = os.path.join(root_dir, 'U8客户存货分类对照20261110(1).xlsx')
    if os.path.isfile(u8):
        e = load_mapping(u8)
        added = 0
        for k, v in e.items():
            if k not in merged:
                merged[k] = v
                added += 1
        if added:
            evidence.append(('U8', os.path.basename(u8), added))

    return merged, evidence
