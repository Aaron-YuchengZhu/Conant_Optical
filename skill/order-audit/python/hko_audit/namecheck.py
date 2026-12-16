# -*- coding: utf-8 -*-
"""品名映射核对（全 Python 迁移·阶段 1）。

移植 legacy audit.ps1 的品名分级匹配与四类判定：
  - 匹配内核（L1049–1243）：Norm/MatchKey/TokenSet/Sim/AliasKey/LooseSig/
    ProductSig/Sig4/Find-MapLoose，词表由 app/profiles/generic.json 驱动。
  - 对照表行装载（L888–992）：p1（客户侧）/p2（发票侧）带行号、列号、sheet。
  - 判定链（L1896–2093 + 四类 issue L2321–2388）：
    品名复核（二维表被改且映射与 PI 不符）/ 二维表品名（仅二维表被改）/
    品名未核对（无对照表）/ 品名（未收录/不一致/近似匹配），
    弱证据（仅直径/用词出入）→ 待甄别，不计异常。

findings 直接产出核对报告最终文案（与 build-report.ps1 MakeMsg/MakeSoft 同模板），
含 step/status/text(=detail)/should/actual/locations。
"""
import json
import os
import re

from .excel import read_sheets, cell_text

_PROFILE = None
_SIG_CACHE = {}

# ---------------------------------------------------------------------------
# 词表（generic.json product/mapping/labels；hko.json 仅覆盖客户级字段）
# ---------------------------------------------------------------------------


def _profile():
    global _PROFILE
    if _PROFILE is None:
        p = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))  # app/python
        p = os.path.join(os.path.dirname(p), 'profiles')                 # app/profiles
        with open(os.path.join(p, 'generic.json'), encoding='utf-8') as f:
            prof = json.load(f)
        try:
            with open(os.path.join(p, 'hko.json'), encoding='utf-8') as f:
                prof.update(json.load(f))
        except Exception:
            pass
        _PROFILE = prof
    return _PROFILE


def _pattern_list(section):
    out = []
    for e in _profile()['product'][section]:
        if e.get('patterns'):
            pat = '|'.join('(?:%s)' % x for x in e['patterns'])
        elif e.get('regex'):
            pat = e['regex']
        else:
            pat = re.escape(e['code'])
        out.append((e['code'], pat))
    return out


def _labels():
    return _profile().get('labels', {})


# ---------------------------------------------------------------------------
# 文本/签名 helpers（对应 legacy helpers L1050–1324）
# ---------------------------------------------------------------------------


def _norm_comma_dec(s):
    """西语小数逗号归一：1,56 → 1.56；千分位 1,200 不动（3 位不转）。"""
    if not s:
        return s
    return re.sub(r'(\d),(\d{1,2})(?!\d)', r'\1.\2', s)


def _norm(s):
    if not s:
        return ''
    t = s.lower()
    t = re.sub(r'[\s\xa0]', '', t)
    t = re.sub(r'[（）()]', '', t)
    t = t.replace('mm', '')
    t = t.replace('￠', '')
    t = re.sub(r'[_/\\-]', '', t)
    return t


def _fmt_num(n):
    v = '%g' % n
    return v


def _match_key(s):
    if not s:
        return ''
    s = _norm_comma_dec(s)
    t = s.lower()
    t = re.sub(r'[\s\xa0]', '', t)
    t = t.replace('￠', '')
    t = t.replace('mm', '')
    t = re.sub(r'[（）()]', '', t)
    nums = []
    for m in re.findall(r'\d+(?:\.\d+)?', t):
        try:
            v = float(m)
        except ValueError:
            continue
        if _fmt_num(v) not in nums:
            nums.append(_fmt_num(v))
    nums.sort()
    letters = re.sub(r'[^a-z]', '', t)
    return ','.join(nums) + '|' + letters


_TOKEN_STOP = {'finished', 'lens', 'lenses', 'vision', 'single', 'the', 'and', 'mm'}


def _token_set(s):
    if not s:
        return []
    s = _norm_comma_dec(s)
    t = re.sub(r'[^a-z0-9.+]+', ' ', s.lower())
    toks = []
    for tk in t.split(' '):
        if tk and tk not in _TOKEN_STOP:
            if re.fullmatch(r'\d+(\.\d+)?', tk):
                tk = _fmt_num(float(tk))
            toks.append(tk)
    return sorted(set(toks))


def _sim(a, b):
    sa, sb = _token_set(a), _token_set(b)
    if not sa or not sb:
        return 0
    inter = len(set(sa) & set(sb))
    union = len(set(sa) | set(sb))
    return round(inter / union, 2) if union else 0


def _alias_key(s):
    if not s:
        return ''
    t = _norm_comma_dec(s)
    t = t.lower()
    t = re.sub(r'[（）()]', ' ', t)
    t = re.sub(r'[-_/\\]', ' ', t)
    t = t.replace('￠', ' ')
    t = re.sub(r'(?<![\d.])1\.499(?![\d])', '1.50', t)
    t = re.sub(r'(?<![\d.])1\.49(?![\d])', '1.50', t)
    t = re.sub(r'\bd\s*(\d{2})\b', r' \1 ', t)
    t = re.sub(r'(\d{2})\s*(?:mm|毫米)', r'\1', t)
    t = re.sub(r'\b(?:super\s*hmc|shmc|hard\s*multi(?:\s*coating)?|hmc)\b', 'hmc', t)
    t = re.sub(r'\b(?:sh[\s-]*ht|super\s*ht|super\s*hard\s*ht)\b', 'shht', t)
    t = re.sub(r'\b(?:uncoated|unc)\b', 'uc', t)
    t = re.sub(r'\b(?:hard\s*coat(?:ing)?|hc)\b', 'hc', t)
    t = re.sub(r'uv\s*\+*\s*400|uv\s*\+\+', 'uv400', t)
    t = re.sub(r'\b(?:semi[\s-]*finished|sf)\b', 'sf', t)
    t = re.sub(r'\b(?:finished|finish|fs)\b', 'finished', t)
    t = re.sub(r'[^a-z0-9.]+', ' ', t).strip()
    t = re.sub(r'\s+', ' ', t)
    return t


def _strip_power(s):
    """去掉行尾「光度/范围」噪声（+-、--、-1.25、+2.50 等）。"""
    if not s:
        return ''
    t = re.sub(r'\s+', ' ', s.lower())
    t = re.sub(r'\s*(?:\+-|--|-\+|\+\s*-)\s*$', '', t)
    t = re.sub(r'\s*(?:[-+]\d+(?:\.\d+)?\s*)+$', '', t)
    t = re.sub(r'[^\w.]+', ' ', t)
    t = re.sub(r'\s+', ' ', t)
    return t.strip()


def _get_diameters(s):
    out = []
    for m in re.finditer(r'([0-9]{2}(?:\s*[/、,]\s*[0-9]{2})*)\s*(?:mm|MM)', s or ''):
        for p in re.split(r'[/、,]', m.group(1)):
            if p.strip():
                out.append(_fmt_num(float(p.strip())))
    markers = [mk for mk in _profile()['product']['diameterMarkers'] if mk]
    if markers:
        pat = '(?:%s)\\s*[:：]?\\s*([0-9]{2}(?:\\s*[/、,]\\s*[0-9]{2})*)' % \
              '|'.join(re.escape(mk) for mk in markers)
        for m in re.finditer(pat, s or ''):
            for p in re.split(r'[/、,]', m.group(1)):
                if p.strip():
                    out.append(_fmt_num(float(p.strip())))
    return sorted({d for d in out if 40 <= float(d) <= 90})


def product_sig(s):
    """词表驱动签名：折射率|产品类型|膜层|材质码|直径。"""
    if not s:
        return None
    key = ('sig', s)
    if key in _SIG_CACHE:
        return _SIG_CACHE[key]
    sn = _norm_comma_dec(s)
    idx = ''
    m = re.search(_profile()['product']['indexPattern'], sn)
    if m:
        idx = '%.2f' % float(m.group(0))
    core = ''
    for code, pat in _pattern_list('style'):
        if re.search(pat, sn, re.I):
            core = code
            break
    coats = {code for code, pat in _pattern_list('coating')
             if re.search(pat, sn, re.I)}
    mats = []
    for code, pat in _pattern_list('material'):
        if '{n}' in code:
            for mm in re.finditer(pat, sn, re.I):
                mats.append(code.replace('{n}', mm.group(1)))
        elif re.search(pat, sn, re.I):
            mats.append(code)
    dias = _get_diameters(s)
    sig = '|'.join([idx, core, '+'.join(sorted(coats)),
                    '+'.join(sorted(set(mats))), '+'.join(dias)])
    _SIG_CACHE[key] = sig
    return sig


def sig_part(sig, i):
    if not sig:
        return ''
    p = sig.split('|')
    return p[i] if len(p) > i else ''


def sig4(sig):
    if not sig:
        return ''
    p = sig.split('|')
    return '|'.join(p[:4]) if len(p) >= 4 else sig


def _sig_usable(sig):
    if not sig:
        return False
    p = sig.split('|')
    if len(p) < 5:
        return False
    return bool(p[0] and p[1])


def _loose_sig(s):
    if not s:
        return None
    t = s
    t = re.sub(r'\bFASV\b', 'Aspheric Single Vision', t, flags=re.I)
    t = re.sub(r'\bFSV\b', 'Single Vision', t, flags=re.I)
    t = re.sub(r'\bFAS\b', 'Aspheric Single Vision', t, flags=re.I)
    t = re.sub(r'\bSFSV\b', 'Single Vision', t, flags=re.I)
    t = re.sub(r'\bPSH[\s-]*HT\b', 'SH-HT', t, flags=re.I)
    t = re.sub(r'\bLenticular\b', '白内障', t, flags=re.I)
    t = re.sub(r'白内障[球模模块片]*', '白内障', t)
    t = re.sub(r'\bExecutive\b', '一线双光', t, flags=re.I)
    t = re.sub(r'\bHivex\b', '双光', t, flags=re.I)
    sig = product_sig(t)
    if sig:
        p = sig.split('|')
        if len(p) >= 3:
            coats = sorted({c for c in p[2].split('+') if c and c != 'UC'})
            p[2] = '+'.join(coats)
            sig = '|'.join(p)
    return sig


def _residual_text(s):
    if not s:
        return ''
    t = re.sub(r'\d+(\.\d+)?', ' ', s)
    for w in _profile()['product']['ignoreWords']:
        if w:
            t = t.replace(w, ' ')
    return re.sub(r'[^\u4e00-\u9fffA-Za-z]', '', t).strip()


def _sig_diff_text(a, b):
    names = ['折射率', '产品类型', '膜层', '材质码', '直径']
    out = []
    for i in range(5):
        va, vb = sig_part(a, i), sig_part(b, i)
        if va != vb:
            ta = va.replace('+', '/') if va else '未写'
            tb = vb.replace('+', '/') if vb else '未写'
            out.append('%s「%s」→「%s」' % (names[i], ta, tb))
    return '，'.join(out)


def _test_product_like(s):
    if not s:
        return False
    sn = _norm_comma_dec(s)
    if re.search(_profile()['product']['indexPattern'], sn):
        return True
    if _get_diameters(s):
        return True
    for _code, pat in _pattern_list('style'):
        if re.search(pat, sn, re.I):
            return True
    for code, pat in _pattern_list('material'):
        if re.search(pat, sn, re.I):
            return True
    return False


def _col_letter(n):
    """1-based 列号 → 字母（ColToLetter）。"""
    s = ''
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _loose_threshold():
    try:
        return float(_profile().get('mapping', {}).get('fallbackThreshold', 0.55))
    except (TypeError, ValueError):
        return 0.55


# ---------------------------------------------------------------------------
# 兜底匹配 Find-MapLoose（L1203–1243）
# ---------------------------------------------------------------------------


def find_map_loose(desc, pool, prop):
    if not desc:
        return None
    lst = [c for c in pool if (c.get(prop) or '').strip()]
    if not lst:
        return None
    dkey = _match_key(desc)
    dk = _alias_key(desc)
    dpw = _strip_power(desc)
    dsig = product_sig(desc)
    dlsig = _loose_sig(desc)
    ds4 = sig4(dlsig)
    cands = []
    for c in lst:
        v = (c.get(prop) or '').strip()
        if not v:
            continue
        mk_eq = bool(dkey and _match_key(v) == dkey)
        ck = _alias_key(v)
        alias_eq = bool(dk and ck and dk == ck)
        pw_eq = bool(dpw and _strip_power(v) == dpw)
        clsig = _loose_sig(v)
        lsig_ok = _sig_usable(dlsig) and _sig_usable(clsig)
        lsig_eq = bool(lsig_ok and clsig == dlsig)
        lsig4_eq = bool(lsig_ok and sig4(clsig) == ds4)
        sm = _sim(v, desc)
        if not (mk_eq or alias_eq or pw_eq or lsig_eq or lsig4_eq or sm >= _loose_threshold()):
            continue
        rank = 7 if mk_eq else 6 if alias_eq else 5 if pw_eq else \
            4 if lsig_eq else 2 if lsig4_eq else 1
        cands.append({'rec': c, 'rank': rank, 'sim': sm, 'value': v})
    if not cands:
        return None
    cands.sort(key=lambda x: (x['rank'], x['sim']), reverse=True)
    pick = cands[0]
    method = {7: '归一化', 6: '别名归一化', 5: '去光度段一致', 4: '签名一致(扩展)',
              3: '签名一致', 2: '签名一致(缺直径)'}.get(pick['rank'],
                                                    '近似(%s)' % pick['sim'])
    return {'rec': pick['rec'], 'method': method, 'score': pick['sim'],
            'rank': pick['rank'], 'matched': pick['value']}


# ---------------------------------------------------------------------------
# 对照表行装载（L888–992）
# ---------------------------------------------------------------------------


def _norm_hdr(s):
    return re.sub(r'[\s《》（）()\[\]【】/／\\、,，.．:：\-_]', '', str(s or '')).lower()


def _header_match(cell, cust, inv, comp):
    if cell is None:
        return None
    n = _norm_hdr(cell_text(cell))
    if not n:
        return None
    role_rank = {'invoice': 0, 'customer': 1, 'company': 2}
    best = None  # [role, idx, exact]
    for role, lst in (('invoice', inv), ('customer', cust), ('company', comp)):
        for i, k in enumerate(lst):
            if not k:
                continue
            kk = _norm_hdr(k)
            if not kk:
                continue
            exact = (n == kk)
            if not exact and kk not in n:
                continue
            take = False
            if best is None:
                take = True
            elif exact and not best[2]:
                take = True
            elif exact == best[2] and i < best[1]:
                take = True
            elif exact == best[2] and i == best[1] \
                    and role_rank[role] < role_rank[best[0]]:
                take = True
            if take:
                best = [role, i, exact]
    return {'role': best[0], 'idx': best[1], 'exact': bool(best[2])} if best else None


def load_mapping_rows(path):
    """装载对照表为 p1（客户侧）/p2（发票侧）行，带行号/列号/sheet。"""
    empty = {'available': False, 'note': '本目录未提供品名对照表，品名未核对（仅核对数量与价格）',
             'p1': [], 'p2': [], 'sheet': '', 'file': ''}
    if not path or not os.path.isfile(path):
        return dict(empty)
    try:
        sheets = read_sheets(path)
    except Exception:
        return dict(empty, note='对照表《%s》无法解析，品名未核对（仅核对数量与价格）'
                    % os.path.basename(path))
    mconf = _profile().get('mapping', {})
    cust_hdrs, inv_hdrs = mconf['section1Headers'], mconf['section2Headers']
    comp_hdrs, comp_markers = mconf['companyHeaders'], mconf['companyDataMarkers']
    p1, p2 = [], []
    map_sheet = ''
    for sname, rows in sheets.items():
        best = None  # {'score', 'row'(0-based), 'cust', 'inv', 'comp'} col 0-based
        for ri, row in enumerate(rows[:25]):
            cells = [cell_text(v) for v in row]
            best_role = {}
            exact_count = sub_count = 0
            for ci, cval in enumerate(cells):
                m = _header_match(cval, cust_hdrs, inv_hdrs, comp_hdrs)
                if not m:
                    continue
                if m['exact']:
                    exact_count += 1
                else:
                    sub_count += 1
                cur = best_role.get(m['role'])
                better = cur is None or (m['exact'] and not cur['exact']) or \
                    (m['exact'] == cur['exact'] and m['idx'] < cur['idx']) or \
                    (m['exact'] == cur['exact'] and m['idx'] == cur['idx']
                     and ci < cur['col'])
                if better:
                    best_role[m['role']] = {'col': ci, 'idx': m['idx'], 'exact': m['exact']}
            if 'customer' in best_role or 'invoice' in best_role:
                score = len(best_role) * 100 + exact_count * 10 + sub_count
                if best is None or score > best['score']:
                    best = {'score': score, 'row': ri, 'roles': best_role}
        if best is None:
            continue
        hdr_row = best['row']
        cust_col = best['roles'].get('customer', {}).get('col')
        inv_col = best['roles'].get('invoice', {}).get('col')
        comp_col = best['roles'].get('company', {}).get('col')
        if comp_col is None:
            hits = {}
            for ri in range(hdr_row + 1, len(rows)):
                for ci, v in enumerate(rows[ri]):
                    v = cell_text(v)
                    for mk in comp_markers:
                        if mk and mk in str(v):
                            hits[ci] = hits.get(ci, 0) + 1
                            break
            if hits:
                comp_col = max(hits, key=lambda k: hits[k])
        if comp_col is None:
            continue
        if not map_sheet:
            map_sheet = sname
        comp_col_l = _col_letter(comp_col + 1)
        for ri in range(hdr_row + 1, len(rows)):
            row = rows[ri]
            comp = cell_text(row[comp_col]) if comp_col < len(row) else ''
            if not comp:
                continue
            comp_val = str(comp).strip()
            cust_val = (str(cell_text(row[cust_col])) or '').strip() \
                if cust_col is not None and cust_col < len(row) else ''
            inv_val = (str(cell_text(row[inv_col])) or '').strip() \
                if inv_col is not None and inv_col < len(row) else ''
            if cust_val:
                for cl in re.split(r'[\r\n]+', cust_val):
                    cl = cl.strip()
                    if not cl:
                        continue
                    p1.append({'customer': cl, 'company': comp_val, 'row': ri + 1,
                               'company_col': comp_col_l, 'sheet': sname,
                               'pair_raw': cell_text(row[comp_col + 1])
                               if comp_col + 1 < len(row) else None})
            inv_src = inv_val if inv_col is not None else cust_val
            inv_src_col = inv_col if inv_col is not None else cust_col
            if inv_src:
                inv_col_l = _col_letter((inv_src_col or 0) + 1)
                for il in re.split(r'[\r\n]+', inv_src):
                    il = il.strip()
                    if not il:
                        continue
                    p2.append({'invoice': il, 'company': comp_val, 'row': ri + 1,
                               'invoice_col': inv_col_l, 'company_col': comp_col_l,
                               'sheet': sname})
    if not p1 and not p2:
        return dict(empty, note='对照表《%s》未识别出可解析的表头列，品名未核对（仅核对数量与价格）'
                    % os.path.basename(path))
    return {'available': True, 'note': '', 'p1': p1, 'p2': p2,
            'sheet': map_sheet, 'file': path}


# ---------------------------------------------------------------------------
# PO 品名（标签式：Product Type: / 品名： 等，L1585–1595 + Get-AfterAnyLabelCol）
# ---------------------------------------------------------------------------


def po_product(po_path):
    if not po_path or not os.path.isfile(po_path):
        return None
    labels = _labels().get('productInPo') or []
    if not labels:
        return None
    try:
        sheets = read_sheets(po_path)
    except Exception:
        return None
    for _sname, rows in sheets.items():
        for ri, row in enumerate(rows[:30]):
            cells = [str(cell_text(v) or '') for v in row]
            for lab in labels:
                target = lab.strip().rstrip(':').rstrip('：').strip()
                if not target:
                    continue
                idx = -1
                for i, c in enumerate(cells):
                    cc = c.strip().rstrip(':').rstrip('：').strip()
                    if cc == target:
                        idx = i
                if idx < 0:
                    continue
                for i in range(idx + 1, len(cells)):
                    v = cells[i].strip()
                    if v and v != target:
                        return {'name': v, 'row': ri + 1, 'col': _col_letter(i + 1)}
    return None


# ---------------------------------------------------------------------------
# 二维表 sheet 扫描（品名格子 / 同 sheet 冲突，L1736–1815 关键路径）
# ---------------------------------------------------------------------------


def scan_merge(mf):
    """每个 sheet：品名、品名格子组、同 sheet 品名冲突（C5 vs D5:H5）。"""
    prod_labels = _labels().get('productInMerge') or []
    out = []
    try:
        sheets = read_sheets(mf)
    except Exception:
        return out
    for sname, rows in sheets.items():
        # legacy 口径（audit.ps1 L1740）：二维表 sheet 名去掉前导「#」
        sname = re.sub(r'^#', '', sname)
        if '每套' in sname:
            continue
        product = ''
        prod_row = 0
        prod_col = ''
        prod_cells = []
        for ri, row in enumerate(rows[:20]):
            cells = [str(cell_text(v) or '') for v in row]
            joined = '|'.join(cells)
            hit = None
            for lab in prod_labels:
                target = lab.strip().rstrip(':').rstrip('：').strip()
                if not target:
                    continue
                idx = -1
                for i, c in enumerate(cells):
                    cc = c.strip().rstrip(':').rstrip('：').strip()
                    if cc == target:
                        idx = i
                if idx < 0:
                    continue
                for i in range(idx + 1, len(cells)):
                    v = cells[i].strip()
                    if v and v != target:
                        hit = {'value': v, 'col': i}
                        break
                if hit:
                    break
            if not hit:
                continue
            product = hit['value']
            prod_row = ri + 1
            prod_col = _col_letter(hit['col'] + 1)
            # 同一行从品名格起收集连续产品名格子（C5:H5），用于自洽校验
            for ci in range(hit['col'], len(cells)):
                cv = cells[ci].strip()
                if cv and _test_product_like(cv):
                    prod_cells.append({'num': ci + 1, 'col': _col_letter(ci + 1),
                                       'value': cv, 'sig': product_sig(cv)})
                elif prod_cells:
                    break
            break
        if not product:
            product = sname.strip()
        conflict = None
        if len(prod_cells) > 1:
            sigs = {pc['sig'] for pc in prod_cells}
            if len(sigs) > 1:
                groups = []
                for pc in prod_cells:
                    if groups and groups[-1]['sig'] == pc['sig']:
                        groups[-1]['end'] = pc['num']
                    else:
                        groups.append({'sig': pc['sig'], 'start': pc['num'],
                                       'end': pc['num'], 'value': pc['value']})
                parts = []
                cols_text = []
                for g in groups:
                    rng = '%s%d' % (_col_letter(g['start']), prod_row) if g['start'] == g['end'] \
                        else '%s%d:%s%d' % (_col_letter(g['start']), prod_row,
                                            _col_letter(g['end']), prod_row)
                    parts.append('%s「%s」' % (rng, g['value']))
                    cols_text.append(rng)
                conflict = {'sheet': sname, 'row': prod_row,
                            'text': ' ≠ '.join(parts),
                            'cols': '、'.join(cols_text),
                            'first_value': groups[0]['value']}
        out.append({'sheet': sname, 'product': product, 'prod_row': prod_row,
                    'prod_col': prod_col, 'conflict': conflict,
                    'prod_cells': prod_cells})
    return out


# ---------------------------------------------------------------------------
# 判定链：check_order（L1896–2093）+ 四类 issue（L2321–2388）
# ---------------------------------------------------------------------------

_DIRECT_METHODS = ('精确', '归一化', '别名归一化', '去光度段一致',
                   '签名一致', '签名一致(扩展)')


def _pick_best(cands, target):
    lst = [c for c in cands if c]
    if len(lst) <= 1 or not target:
        return lst[0] if lst else None
    def key(c):
        return 0 if sig4(product_sig(c['company'])) == sig4(target) else 1
    return sorted(lst, key=key)[0]


def check_order(order, po_file, po_info, merge_file, sheets, iv, mapping,
                pi_lines=None):
    """对一单执行 legacy 品名判定链，返回 findings/pending/notes。

    sheets: scan_merge(mf) 输出。
    pi_lines: [{'desc', 'row'}]（1-based 行号，来自 pi 解析）。
    finding: {'step','status','detail','should','actual','locations','note'}
    """
    findings, pending, notes = [], [], []
    p1, p2 = mapping['p1'], mapping['p2']
    available = mapping.get('available')
    mapping_note = mapping.get('note', '')
    mapping_leaf = os.path.basename(mapping.get('file', '') or '')
    map_sheet = mapping.get('sheet', '')
    po_leaf = os.path.basename(po_file) if po_file else ''
    merge_leaf = os.path.basename(merge_file) if merge_file else ''
    pi_leaf = os.path.basename(getattr(iv, 'source', '') or '')
    po_product_name = (po_info or {}).get('name', '')
    po_loc = ('%s / %s%d' % (po_leaf, po_info['col'], po_info['row'])
              if po_info else '')
    pi_sheet = getattr(iv, 'sheet_name', '') or ''
    pi_desc_col = getattr(iv, 'desc_col_letter', '') or 'A'
    pi_lines = pi_lines or [{'desc': l.raw_name,
                             'row': _line_row(l)} for l in iv.lines]
    pi_loc1 = ('%s / %s / %s%d' % (pi_leaf, pi_sheet, pi_desc_col, pi_lines[0]['row'])
               if pi_lines else '')
    sheet_conflicts = [s for s in sheets if s.get('conflict')]

    r1 = None
    r1_method = '未命中'
    r1_ev = None
    line_res = []
    name_verdict = '未核对'
    name_note = mapping_note
    if not available:
        merge_tamper = bool(sheet_conflicts)
        # 无对照表分支：只保留二维表自洽冲突
        if merge_tamper:
            findings.append(_mk_issue(
                step='二维表填位', status='需人工复核',
                detail='二维表同一 sheet 内品名互相冲突：%s；需人工复核后重测；复核位置见问题文件名处'
                        % '；'.join(c['conflict']['text'] for c in sheet_conflicts),
                should='—', actual=sheet_conflicts[0]['conflict']['first_value'],
                locations=[pi_loc1] + ['%s / %s / %s' % (merge_leaf, c['sheet'],
                                                          c['conflict']['cols'])
                           for c in sheet_conflicts]))
        return {'verdict': '未核对', 'findings': findings, 'pending': pending,
                'notes': [mapping_note] if mapping_note else []}

    # ---- p1（PO 侧）匹配：精确 → 归一化 → 兜底 ----
    merge_target_sig = product_sig(sheets[0]['product']) if sheets else None
    cands = [c for c in p1 if c['customer'].strip() == po_product_name.strip()]
    r1 = _pick_best(cands, merge_target_sig)
    r1_method = '精确'
    if not r1:
        mk_po = _match_key(po_product_name)
        cands = [c for c in p1 if po_product_name and _match_key(c['customer']) == mk_po]
        r1 = _pick_best(cands, merge_target_sig)
        r1_method = '归一化'
    if not r1 and po_product_name:
        loose = find_map_loose(po_product_name, p1, 'customer')
        if not loose:
            loose = find_map_loose(po_product_name, p1, 'company')
        if loose:
            r1, r1_method, r1_ev = loose['rec'], loose['method'], loose
        else:
            r1_method = '未命中'

    # ---- p2（PI 侧逐行匹配：精确 → 近似≥0.7 → 兜底） ----
    for ln in pi_lines:
        rrc = [c for c in p2 if c['invoice'].strip() == ln['desc'].strip()]
        rr = _pick_best(rrc, merge_target_sig)
        m = '精确'
        best = None
        best_score = 0
        loose_ev = None
        if not rr:
            for c in p2:
                s = _sim(c['invoice'], ln['desc'])
                if s > best_score:
                    best_score, best = s, c
            if best and best_score >= 0.7:
                rr, m = best, '近似(%s)' % best_score
        if not rr:
            loose = find_map_loose(ln['desc'], p2, 'invoice')
            if not loose:
                loose = find_map_loose(ln['desc'], p2, 'company')
            if loose:
                rr, m, loose_ev = loose['rec'], loose['method'], loose
                if loose.get('score'):
                    best_score = loose['score']
        if rr and m.startswith('近似'):
            if _strip_power(rr['invoice']) == _strip_power(ln['desc']):
                m = '去光度段一致'
        if not rr:
            m = '未命中'
        line_res.append({'desc': ln['desc'], 'map': rr, 'method': m, 'row': ln['row'],
                         'loc': '%s / %s / %s%d' % (pi_leaf, pi_sheet, pi_desc_col,
                                                    ln['row']),
                         'best': best, 'best_score': best_score, 'loose': loose_ev,
                         'company': rr['company'] if rr else None,
                         'sig': product_sig(rr['company']) if rr else None})
    company_by_po = r1['company'] if r1 else None
    company_by_pi = ' / '.join({lr['company'] for lr in line_res if lr['company']})
    sig_po = product_sig(company_by_po) if company_by_po else None
    pi_sigs = []
    for lr in line_res:
        if lr['sig'] and lr['sig'] not in pi_sigs:
            pi_sigs.append(lr['sig'])

    name_verdict = '已映射'
    name_note = ''
    missing = [lr for lr in line_res if not lr['map']]
    fuzzy = []
    if missing:
        name_verdict = '未收录'
        parts = []
        for ln in missing:
            p = '「%s」（%s）' % (ln['desc'], ln['loc'])
            if ln['best'] and ln['best_score'] >= 0.3:
                p += '；最近候选「%s」（相似度 %s，对照表[%s]第 %d 行）' % (
                    ln['best']['invoice'], ln['best_score'],
                    ln['best'].get('sheet', map_sheet), ln['best']['row'])
            parts.append(p)
        name_note = '发票品名未在对照表第二部分找到，待人工确认：' + '；'.join(parts)
    else:
        fuzzy = [lr for lr in line_res if lr['method'] not in _DIRECT_METHODS]
        if fuzzy:
            name_verdict = '近似映射'
            name_note = '近似匹配，待人工确认：' + '；'.join(
                '「%s」（%s）≈ 对照表[%s]第 %d 行「%s」%s' % (
                    f['desc'], f['loc'], f['map'].get('sheet', map_sheet),
                    f['map']['row'], f['map']['invoice'], f['method'])
                for f in fuzzy)
        loose_direct = [lr for lr in line_res
                        if lr['method'] in _DIRECT_METHODS and lr['method'] != '精确']
        if loose_direct:
            name_note += '；分级匹配证据：' + '；'.join(
                '「%s」→ 对照表[%s]第 %d 行「%s」（%s）' % (
                    l['desc'], l['map'].get('sheet', map_sheet), l['map']['row'],
                    l['map']['invoice'], l['method']) for l in loose_direct)
        if sig_po and pi_sigs:
            po_core = '|'.join(sig_po.split('|')[:2])
            bad_core = [s for s in pi_sigs if '|'.join(s.split('|')[:2]) != po_core]
            sig_diff = [s for s in pi_sigs if sig4(s) != sig4(sig_po)]
            if bad_core:
                name_verdict = '不一致'
                name_note += '；产品类型不一致（PO「%s」/ PI「%s」），待人工确认' % (
                    company_by_po, company_by_pi)
            elif sig_diff:
                if name_verdict == '已映射':
                    name_verdict = '近似映射'
                coat_po, mat_po = sig_part(sig_po, 2), sig_part(sig_po, 3)
                coat_pi = '/'.join({sig_part(s, 2) for s in pi_sigs})
                mat_pi = '/'.join({sig_part(s, 3) for s in pi_sigs})
                if mat_pi != mat_po:
                    name_note += '；材质码不一致（对照表 PO 侧「%s」/ 发票 PI 侧「%s」），待人工确认' % (
                        mat_po or '未写', mat_pi or '未写')
                if coat_pi != coat_po:
                    name_note += '；膜层写法不同（PO %s / PI %s），待人工确认' % (coat_po, coat_pi)

    # ---- PO 原件 vs 对照表公司品名：材质码不能被映射丢掉（L2014–2026） ----
    lost_mats = []
    if po_product_name and r1 and company_by_po:
        mat_raw = sig_part(product_sig(po_product_name), 3)
        mat_map = sig_part(sig_po, 3)
        lost_mats = [x for x in (mat_raw.split('+') if mat_raw else [])
                     if x and x not in (mat_map.split('+') if mat_map else [])]
        if sig_part(sig_po, 0) == '1.50':
            lost_mats = [x for x in lost_mats if x != 'CR39']
        if lost_mats:
            if name_verdict == '已映射':
                name_verdict = '近似映射'
            name_note += '；PO 原品名「%s」含材质码 %s，对照表[%s]第 %d 行 %s 列公司品名「%s」未写，待人工确认' % (
                po_product_name, '/'.join(lost_mats), r1.get('sheet', map_sheet),
                r1['row'], r1['company_col'], company_by_po)
    if r1 and r1_method != '精确':
        name_note += '；PO 品名归一化匹配到对照表[%s]第 %d 行' % (
            r1.get('sheet', map_sheet), r1['row'])
    if po_product_name and not r1:
        if name_verdict == '已映射':
            name_verdict = '未收录'
        name_note += '；客户PO品名未在对照表第一部分找到（%s / 第 %s 行）' % (
            po_leaf, (po_info or {}).get('row', ''))
    elif po_product_name and r1 and not company_by_po:
        name_note += '；对照表[%s]第 %d 行公司品名为空，PO 侧未能映射' % (
            r1.get('sheet', map_sheet), r1['row'])

    # ---- 二维表品名 vs 对照表映射（L2033–2065） ----
    map_dias = [d for d in sig_part(sig_po, 4).split('+') if d] if sig_po else []
    merge_bad, merge_weak = [], []
    if company_by_po:
        for ms in sheets:
            msig = product_sig(ms['product'])
            if sig4(msig) != sig4(sig_po):
                merge_bad.append(ms)
            elif sig_part(msig, 4) != sig_part(sig_po, 4):
                merge_weak.append(ms)
        if not merge_bad and sheets:
            union = sorted({d for s in sheets
                            for d in (sig_part(product_sig(s['product']), 4).split('+')
                                      if sig_part(product_sig(s['product']), 4) else [])
                           if d})
            map_set = sorted(set(map_dias))
            if union != map_set:
                weak_names = {s['sheet'] for s in merge_weak}
                merge_weak += [s for s in sheets if s['sheet'] not in weak_names]
        map_res = _residual_text(company_by_po)
        for ms in sheets:
            if sig4(product_sig(ms['product'])) == sig4(sig_po) \
                    and _residual_text(ms['product']) != map_res:
                merge_weak.append(ms)
        seen = set()
        merge_weak = [s for s in merge_weak
                      if not (s['sheet'] in seen or seen.add(s['sheet']))]
    merge_tamper = bool(merge_bad) or bool(sheet_conflicts)
    if company_by_po and merge_bad:
        mb = merge_bad[0]
        diff_text = _sig_diff_text(sig_po, product_sig(mb['product']))
        name_note += '；二维表品名与对照表映射不一致（%s %s%d「%s」）' % (
            mb['sheet'], mb['prod_col'], mb['prod_row'], mb['product'])
        if diff_text:
            name_note += '；差异：%s' % diff_text
    if sheet_conflicts:
        name_note += '；二维表同一 sheet 内品名互相冲突：' + '；'.join(
            '%s %s' % (c['sheet'], c['conflict']['text']) for c in sheet_conflicts)
    if merge_weak and not merge_tamper:
        name_note += '；二维表与对照表仅直径/用词略有出入（待甄别）：' + '；'.join(
            '%s「%s」' % (s['sheet'], s['product']) for s in merge_weak)

    # 三方一致性：映射结果 vs 发票 vs 任务单（L2081–2093）
    map_diff_pi = bool(sig_po and pi_sigs
                       and any(sig4(s) != sig4(sig_po) for s in pi_sigs))
    if not map_diff_pi and sig_po and pi_sigs and map_dias:
        for ps in pi_sigs:
            p_dias = [d for d in (sig_part(ps, 4).split('+') if sig_part(ps, 4) else [])]
            if p_dias and not any(d in map_dias for d in p_dias):
                map_diff_pi = True
                break

    # ---- 四类 issue（L2321–2388）----
    merge_loc_arr = []
    for mb in merge_bad:
        if not any(c['sheet'] == mb['sheet'] for c in sheet_conflicts):
            merge_loc_arr.append('%s / %s / %s%d' % (merge_leaf, mb['sheet'],
                                                     mb['prod_col'], mb['prod_row']))
    for cf in sheet_conflicts:
        merge_loc_arr.append('%s / %s / %s' % (merge_leaf, cf['sheet'],
                                               cf['conflict']['cols']))
    r1_loc = ('对照表《%s》→ 工作表「%s」→ 第 %d 行 %s 列'
              % (mapping_leaf, (r1.get('sheet') or map_sheet), r1['row'],
                 r1['company_col'])) if r1 else '对照表（未匹配到行）'
    mg_name = merge_bad[0]['product'] if merge_bad else \
        (sheets[0]['product'] if sheets else '')
    base_loc = [x for x in [r1_loc, po_loc, pi_loc1] + merge_loc_arr if x]

    if merge_tamper and map_diff_pi:
        if lost_mats:
            mat = '/'.join(lost_mats)
            findings.append(_mk_issue(
                step='需确认', status='需人工复核',
                detail='对照表未写材质码 %s；需人工复核后重测；复核位置见问题文件名处' % mat,
                should=mat, actual='空', locations=base_loc,
                note=name_note))
        elif r1:
            expected = po_product_name or mg_name
            findings.append(_mk_issue(
                step='需确认', status='需人工复核',
                detail='对照表品名与客户PO/二维表不一致；需人工复核后重测；复核位置见问题文件名处',
                should=expected, actual=company_by_po or '', locations=base_loc,
                note=name_note))
        else:
            findings.append(_mk_issue(
                step='需确认', status='需人工复核',
                detail='品名四方不一致；需人工复核后重测；复核位置见问题文件名处',
                should='—', actual='—', locations=base_loc, note=name_note))
    elif merge_tamper:
        # 差异字段：mergeBad 签名 diff 或同 sheet 冲突
        diff_a = sig_po
        diff_b = None
        if merge_bad:
            diff_b = product_sig(merge_bad[0]['product'])
        elif available and sheet_conflicts:
            diff_b = product_sig(sheet_conflicts[0]['conflict']['first_value'])
        fields = []
        if diff_a and diff_b:
            for m in re.finditer(
                    r'(直径|膜层|折射率|材质码|材质|基弯|光度)「([^」]*)」→「([^」]*)」',
                    _sig_diff_text(diff_a, diff_b)):
                fields.append((m.group(1), m.group(2), m.group(3)))
        conflict_text = '；'.join(c['conflict']['text'] for c in sheet_conflicts)
        texts, shoulds, actuals = [], [], []
        # 直径应为值收敛（2.6.2 需求1）：对照表是 65/70/75 系列口径时，
        # 优先用同 sheet 冲突另一派品名的直径段定单一应为值（改数者漏改
        # 的那派就是本单真实直径），其次用客户PO 品名直径段；都缺才保留
        # 集合并加「需人工确认本单直径」提示。
        for f, old, new in fields:
            old_v = '空' if old == '未写' else old
            new_v = '空' if new == '未写' else new
            if f == '直径' and '/' in old_v and old_v != '空':
                alt_dia = None
                alts = []
                for cf in sheet_conflicts:
                    first_sig = product_sig(cf['conflict']['first_value'])
                    for sh in sheets:
                        if sh['sheet'] != cf['sheet']:
                            continue
                        for pc in (sh.get('prod_cells') or []):
                            if pc['sig'] != first_sig:
                                d = sig_part(pc['sig'], 4)
                                if d:
                                    alts.append(d)
                if alts and len(set(alts)) == 1:
                    alt_dia = alts[0]
                if not alt_dia and po_product_name:
                    d = sig_part(product_sig(po_product_name), 4)
                    if d and '/' not in d:
                        alt_dia = d
                if alt_dia and alt_dia in old_v:
                    old_v = alt_dia
                    if old_v == new_v:
                        # 收敛后实为即应为：该直径段本无差异，剔除不报
                        continue
                elif '/' in old_v:
                    old_v = old_v + '（对照表为系列口径，需人工确认本单直径）'
            # 2.6.6：品名箭头统一「字段：应为 → 实为」（应前实后）
            texts.append('%s：%s → %s' % (f, old_v, new_v))
            shoulds.append(old_v)
            actuals.append(new_v)
        if texts:
            step = '直径归类' if any(f[0] == '直径' for f in fields) else '二维表填位'
            findings.append(_mk_issue(
                step=step, status='不一致',
                detail='\n'.join(texts), should='；'.join(shoulds),
                actual='；'.join(actuals), locations=base_loc,
                kind='product', area='合并二维表品名处',
                fields=[f[0] for f in fields],
                note=(name_note + ('；同 sheet 内不一致：%s' % conflict_text
                                   if conflict_text else ''))))
        else:
            expected = company_by_po or po_product_name or '—'
            detail = '二维表品名与对照表/客户PO不一致；需人工复核后重测；复核位置见问题文件名处'
            if conflict_text:
                detail += '（同 sheet 内不一致：%s）' % conflict_text
            findings.append(_mk_issue(
                step='二维表填位', status='需人工复核', detail=detail,
                should=expected, actual=mg_name, locations=base_loc,
                note=name_note))
    elif name_verdict == '未核对':
        findings.append(_mk_issue(
            step='需确认', status='需人工复核',
            detail='缺品名对照表，品名未核；需人工复核后重测；复核位置见问题文件名处',
            should='—', actual='无可用对照表',
            locations=['对照表《%s》' % mapping_leaf] if mapping_leaf else [],
            note=mapping_note))
    elif name_verdict != '已映射':
        if name_verdict == '未收录':
            expected = po_product_name if po_product_name and not r1 else \
                (missing[0]['desc'] if missing else '')
            findings.append(_mk_issue(
                step='需确认', status='需人工复核',
                detail='品名「%s」未收录；需人工复核后重测；复核位置见问题文件名处' % expected,
                should='—', actual=expected, locations=[po_loc or pi_loc1],
                note=name_note))
        elif name_verdict == '不一致':
            findings.append(_mk_issue(
                step='需确认', status='需人工复核',
                detail='发票品名与对照表不一致；需人工复核后重测；复核位置见问题文件名处',
                should='—', actual=company_by_pi or '', locations=[pi_loc1],
                note=name_note))
        elif fuzzy:
            # 近似匹配：PI 品名 vs 对照表近似行
            findings.append(_mk_issue(
                step='需确认', status='需人工复核',
                detail='PI品名与对照表近似；需人工复核后重测；复核位置见问题文件名处',
                should=fuzzy[0]['map']['invoice'], actual=fuzzy[0]['desc'],
                locations=[fuzzy[0]['loc']], note=name_note))
        if not findings and name_note:
            findings.append(_mk_issue(
                step='需确认', status='需人工复核',
                detail='发现待确认信息；需人工复核后重测；复核位置见问题文件名处',
                should='—', actual='—', locations=[pi_loc1], note=name_note))

    # ---- 待甄别（弱证据，不计异常，L2380–2388）----
    if not merge_tamper and merge_weak:
        pending.append({
            'text': '二维表与对照表仅直径/用词略有出入（待甄别）：二维表「%s」/ 对照表「%s」'
                    % (merge_weak[0]['product'], company_by_po or ''),
            'locations': [r1_loc] + ['%s / %s / %s%d' % (merge_leaf, s['sheet'],
                                                         s['prod_col'], s['prod_row'])
                                      for s in merge_weak]})
    if name_note:
        notes.append('【品名】%s' % name_note)
    return {'verdict': name_verdict, 'findings': findings, 'pending': pending,
            'notes': notes}


def _mk_issue(step, status, detail, should='—', actual='—', locations=None,
              note='', **extra):
    d = {'step': step, 'status': status, 'detail': detail,
         'should': should, 'actual': actual,
         'locations': locations or [], 'note': note}
    d.update(extra)  # 2.6.6：kind/area/fields 供报告箭头化与区域化
    return d


def _line_row(line):
    """Line.source 形如 'PI-xxx.xlsx!R13'。"""
    src = getattr(line, 'source', '') or ''
    m = re.search(r'R(\d+)$', src)
    return int(m.group(1)) if m else 0
