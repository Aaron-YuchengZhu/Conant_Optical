# -*- coding: utf-8 -*-
"""标准表核对（standard-audit.ps1 的 Python 移植，2.6.0 阶段 4.1）。

标准表 D 页（明细长表）→ PI 逐品名核对：
  - 标准表按「详细品名原文」归一组（Normalize-Name 归一化），组内数量合计；
  - PI 按 Description/Quantity/Unit Price/Amount 表头解析商品行与调整行；
  - 品名 Jaccard 相似度匹配（阈值 0.72，最高两名差 <0.03 判歧义）；
  - 单位可比较（副/片归一化后相等）才比数量，否则待确认；
  - PI 内部勾稽：行金额=数量×单价（±0.02）、总额=行合计+调整（±0.02）、总数量。
零 PowerShell/COM 依赖：工作簿读取走 hko_audit.excel.read_sheets。
JSON 键与 ps1 版本一致（Meta/Summary/Warnings/Validation/StandardRows/Groups/PI/Matches/Issues），
router.write_standard_report 直接消费。
"""
import argparse
import datetime
import hashlib
import json
import os
import re
import sys

if __package__ in (None, ''):
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

try:
    import _bootstrap_path  # 零 pip：加载随包依赖（openpyxl 等）
except ImportError:
    pass

from hko_audit.excel import read_sheets, cell_text

SCRIPT_VERSION = '1.1'
_MAX_ROWS = 5000
_MAX_COLS = 64


# ---------- 基础转换（legacy Convert-ToText / Convert-ToNumber） ----------

def _text(v):
    if v is None:
        return ''
    return str(v).strip()


_RE_CURRENCY_EDGE = re.compile(r'^[¥￥$€£]|[¥￥$€£]$')


def _num(v):
    """Convert-ToNumber 移植：货币符号/空格剥离 + 千分位/欧式逗号小数判别。"""
    if v is None:
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    s = str(v).strip()
    if not s:
        return None
    s = s.replace('\u00a0', ' ').replace(' ', '')
    s = _RE_CURRENCY_EDGE.sub('', s)
    s = re.sub(r'[^0-9,.\-+]', '', s)
    if not s or s in ('-', '+'):
        return None
    last_comma = s.rfind(',')
    last_dot = s.rfind('.')
    if last_comma >= 0 and last_dot >= 0:
        if last_comma > last_dot:
            s = s.replace('.', '').replace(',', '.')
        else:
            s = s.replace(',', '')
    elif last_comma >= 0:
        if re.match(r'^[+-]?\d{1,3}(,\d{3})+$', s):
            s = s.replace(',', '')
        else:
            s = s.replace(',', '.')
    try:
        return float(s)
    except ValueError:
        return None


# ---------- 归一化（legacy Normalize-Header/Unit/Name + NameScore） ----------

_RE_HEADER_JUNK = re.compile(r'[\s《》（）()\[\]【】/／\\、,，.．:：\-_→]+')


def _norm_header(t):
    if not t:
        return ''
    return _RE_HEADER_JUNK.sub('', t.lower())


def _norm_unit(u):
    u = _text(u)
    if re.search(r'副|[Pp]air', u):
        return '副'
    if re.search(r'片|[Pp]iece', u):
        return '片'
    return u


_RE_1499 = re.compile(r'(?<![\d.])1\.499(?![\d])')
_RE_149 = re.compile(r'(?<![\d.])1\.49(?![\d])')
_RE_SYN = [(re.compile(r'\b(?:semi[\s-]*finished|sf)\b', re.I), ' sf '),
           (re.compile(r'\b(?:uncoated|unc)\b', re.I), ' uc '),
           (re.compile(r'\b(?:single[\s-]*vision)\b', re.I), ' sv '),
           (re.compile(r'\b(?:flat[\s-]*top)\b', re.I), ' ft '),
           (re.compile(r'\b(?:progressive)\b', re.I), ' prog '),
           (re.compile(r'\b(?:finished|lens|lenses|mm)\b', re.I), ' ')]
_RE_DIAM = re.compile(r'[￠ØøφΦ⌀]')
_RE_JUNK = re.compile(r'[^\w.]+', re.UNICODE)


def norm_name(name):
    if not name:
        return ''
    s = str(name).lower().replace('\u00a0', ' ')
    s = _RE_1499.sub('1.50', s)
    s = _RE_149.sub('1.50', s)
    for pat, rep in _RE_SYN:
        s = pat.sub(rep, s)
    s = _RE_DIAM.sub(' ', s)
    s = _RE_JUNK.sub(' ', s)
    return re.sub(r'\s+', ' ', s).strip()


def _name_tokens(name):
    n = norm_name(name)
    if not n:
        return []
    return sorted(set(t for t in n.split(' ') if t))


def name_score(left, right):
    a, b = norm_name(left), norm_name(right)
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    ta, tb = _name_tokens(left), _name_tokens(right)
    if not ta or not tb:
        return 0.0
    inter = len(set(ta) & set(tb))
    union = len(set(ta) | set(tb))
    if union == 0:
        return 0.0
    return round(inter / union, 4)


# ---------- 工作簿读取（legacy Read-WorkbookMatrix 的 read_sheets 等价） ----------

def _pick_sheet(path, preferred):
    sheets = read_sheets(path)
    if not sheets:
        raise RuntimeError('无法读取工作簿：%s' % path)
    if preferred:
        for sn in sheets:
            if sn.strip() == preferred:
                return sn, sheets[sn][: _MAX_ROWS]
        for sn in sheets:
            if preferred in sn:
                return sn, sheets[sn][: _MAX_ROWS]
    sn = next(iter(sheets))
    return sn, sheets[sn][: _MAX_ROWS]


def _matrix(path, preferred=''):
    sn, rows = _pick_sheet(path, preferred)
    rows = [list(r) for r in rows]
    for r in rows:
        if len(r) < _MAX_COLS:
            r.extend([None] * (_MAX_COLS - len(r)))
    return sn, rows


# ---------- 标准表 D 页（legacy Read-StandardRows） ----------

_ALIASES = {
    'Order': ('订单编号',),
    'SplitOrder': ('分单号',),
    'Customer': ('客户名称',),
    'Grade': ('等级',),
    'Delivery': ('发货日期',),
    'Name': ('详细品名原文', '详细品名'),
    'Index': ('折射率',),
    'Diameter1': ('直径1',),
    'Diameter2': ('直径2',),
    'ProductType': ('品名类型',),
    'Design': ('光学设计',),
    'Color': ('颜色',),
    'Process': ('工艺',),
    'Channel': ('通道',),
    'Sph': ('sph',),
    'Cyl': ('cyl',),
    'Add': ('add',),
    'Base': ('base',),
    'Eye': ('眼别',),
    'Zone': ('分区',),
    'Quantity': ('数量',),
    'OriginalUnit': ('原始单位',),
    'Pieces': ('片数',),
    'SourceSheet': ('来源子表',),
    'SourceCell': ('来源行列',),
    'MappingVersion': ('映射版本',),
}


def read_standard_rows(path, preferred_sheet='', keep_example=False,
                       assume_pair_to_piece=False):
    sheet_name, rows = _matrix(path, preferred_sheet)
    header_row = 0
    header_map = {}
    for r in range(1, min(len(rows), 20) + 1):
        temp = {}
        for c in range(1, _MAX_COLS + 1):
            h = _norm_header(_text(rows[r - 1][c - 1]))
            if h:
                temp.setdefault(h, c)
        if ('订单编号' in temp
                and ('详细品名原文' in temp or '详细品名' in temp)
                and '数量' in temp):
            header_row = r
            header_map = temp
            break
    if not header_row:
        raise RuntimeError('未在《%s》找到 D 页表头（至少需要：订单编号、详细品名、数量）' % sheet_name)

    cols = {}
    for key, names in _ALIASES.items():
        cols[key] = 0
        for nm in names:
            if nm in header_map:
                cols[key] = header_map[nm]
                break

    out, warnings_ = [], []
    for r in range(header_row + 1, len(rows) + 1):
        row = rows[r - 1]

        def get(key):
            c = cols[key]
            return row[c - 1] if c > 0 else None

        first = _text(row[0])
        if re.match(r'^说明[:：]', first):
            break
        order = _text(get('Order'))
        name = _text(get('Name'))
        quantity = _num(get('Quantity'))
        pieces = _num(get('Pieces'))
        unit = _norm_unit(_text(get('OriginalUnit')))
        if not order and not name and quantity is None and pieces is None:
            continue

        if (not keep_example and order == 'IOS-326'
                and name == '1.499￠70/28平顶双光基片'
                and _text(get('SourceCell')) == '第6行/F列'):
            warnings_.append('已跳过空表内置示例行（第 %d 行，IOS-326）；'
                             '如为真实业务行请使用 --keep-example-row。' % r)
            continue

        canonical_qty = None
        canonical_unit = unit
        quantity_note = ''
        if pieces is not None and pieces > 0:
            canonical_qty = pieces
            canonical_unit = '片'
        elif quantity is not None:
            if unit == '副' and assume_pair_to_piece:
                canonical_qty = quantity * 2
                canonical_unit = '片'
                quantity_note = '按参数 --assume-pair-to-piece 将副换算为片'
            else:
                canonical_qty = quantity
                if not canonical_unit:
                    canonical_unit = ''
                    quantity_note = '原始单位和片数均未填，单位待确认'

        out.append({
            'Row': r, 'Order': order, 'Name': name,
            'SplitOrder': _text(get('SplitOrder')),
            'Customer': _text(get('Customer')), 'Grade': _text(get('Grade')),
            'Delivery': _text(get('Delivery')),
            'Index': _text(get('Index')), 'Diameter1': _text(get('Diameter1')),
            'Diameter2': _text(get('Diameter2')), 'ProductType': _text(get('ProductType')),
            'Design': _text(get('Design')), 'Color': _text(get('Color')),
            'Process': _text(get('Process')), 'Channel': _text(get('Channel')),
            'Sph': _text(get('Sph')), 'Cyl': _text(get('Cyl')),
            'Add': _text(get('Add')), 'Base': _text(get('Base')),
            'Eye': _text(get('Eye')), 'Zone': _text(get('Zone')),
            'QuantityOriginal': quantity, 'OriginalUnit': unit, 'Pieces': pieces,
            'CanonicalQuantity': canonical_qty, 'CanonicalUnit': canonical_unit,
            'QuantityNote': quantity_note,
            'SourceSheet': _text(get('SourceSheet')),
            'SourceCell': _text(get('SourceCell')),
            'MappingVersion': _text(get('MappingVersion')),
        })

    validation = []
    for row in out:
        if not row['Name']:
            validation.append({'Row': row['Row'], 'Field': '详细品名', 'Message': '详细品名为空'})
        if row['CanonicalQuantity'] is None or row['CanonicalQuantity'] <= 0:
            validation.append({'Row': row['Row'], 'Field': '数量',
                               'Message': '数量或片数为空/非正数'})
        if not row['CanonicalUnit']:
            validation.append({'Row': row['Row'], 'Field': '单位',
                               'Message': '无法确定比较单位，数量结论将降级为待确认'})
    return {'SheetName': sheet_name, 'HeaderRow': header_row, 'Rows': out,
            'Validation': validation, 'Warnings': warnings_}


# ---------- PI（legacy Read-PiDocument） ----------

_RE_ADJ = re.compile(r'discount|adjustment|freight|shipping|tax|折扣|优惠|运费|税|手续费', re.I)


def read_pi_document(path):
    sheet_name, rows = _matrix(path)
    header_row = desc_col = qty_col = price_col = amount_col = 0
    quantity_header = ''
    for r in range(1, min(len(rows), 80) + 1):
        for c in range(1, _MAX_COLS + 1):
            t = _text(rows[r - 1][c - 1])
            if re.match(r'^Description\b', t):
                desc_col = c
            elif re.match(r'^Quantity\b', t):
                qty_col = c
                quantity_header = t
            elif re.match(r'^Unit\s*Price\b', t):
                price_col = c
            elif re.match(r'^(Total\s*Amount|Amount)\b', t):
                amount_col = c
        if desc_col and qty_col and price_col:
            header_row = r
            break
    if not header_row:
        raise RuntimeError('未在 PI 中找到 Description / Quantity / Unit Price 表头：%s' % path)
    if not amount_col:
        amount_col = price_col + 1
    pi_unit = _norm_unit(quantity_header)

    lines, adjustments = [], []
    total_qty = total_amount = None
    for r in range(header_row + 1, len(rows) + 1):
        row = rows[r - 1]
        desc = _text(row[desc_col - 1])
        qty = _num(row[qty_col - 1])
        price = _num(row[price_col - 1])
        amount = _num(row[amount_col - 1])
        if re.match(r'^(Total|总\s*计)\b', desc):
            total_qty = qty
            total_amount = amount
            break
        if desc and qty is not None and price is not None:
            calc = round(qty * price, 2)
            lines.append({'LineNo': r, 'Cell': 'A%d' % r, 'Description': desc,
                          'Quantity': qty, 'QuantityUnit': pi_unit,
                          'UnitPrice': price,
                          'Amount': amount if amount is not None else calc,
                          'CalculatedAmount': calc})
            continue
        is_adj = False
        if desc and qty is None and price is None and amount is not None:
            is_adj = amount < 0 or bool(_RE_ADJ.search(desc))
        if is_adj:
            adjustments.append({'LineNo': r, 'Cell': 'A%d' % r,
                                'Description': desc, 'Amount': amount})

    line_issues = []
    for ln in lines:
        if abs(ln['Amount'] - ln['CalculatedAmount']) > 0.02:
            line_issues.append({'Type': '行金额', 'Line': ln['LineNo'],
                                'Message': '行金额 %s ≠ 数量×单价 %s'
                                           % (_jnum(ln['Amount']), _jnum(ln['CalculatedAmount']))})
    sum_lines = round(sum(ln['Amount'] for ln in lines), 2) if lines else 0
    sum_adj = round(sum(a['Amount'] for a in adjustments), 2) if adjustments else 0
    calc_total = round(sum_lines + sum_adj, 2)
    if total_amount is not None and abs(total_amount - calc_total) > 0.02:
        line_issues.append({'Type': '总金额', 'Line': 0,
                            'Message': 'PI 总额 %s ≠ 行合计 %s + 调整 %s = %s'
                                       % (_jnum(total_amount), _jnum(sum_lines),
                                          _jnum(sum_adj), _jnum(calc_total))})
    sum_qty = sum(ln['Quantity'] for ln in lines) if lines else 0
    if total_qty is not None and abs(total_qty - sum_qty) > 0.0001:
        line_issues.append({'Type': '总数量', 'Line': 0,
                            'Message': 'PI 总数量 %s ≠ 行数量合计 %s'
                                       % (_jnum(total_qty), _jnum(sum_qty))})
    return {'Path': path, 'SheetName': sheet_name, 'Unit': pi_unit, 'Lines': lines,
            'Adjustments': adjustments, 'LineIssues': line_issues,
            'SumLines': sum_lines, 'SumAdjustments': sum_adj,
            'CalculatedTotal': calc_total, 'TotalQuantity': total_qty,
            'SumQuantity': sum_qty, 'TotalAmount': total_amount}


def _jnum(v):
    """legacy 数字内插样式：整数不带小数点，浮点原样（%g 近似）。"""
    if v is None:
        return ''
    if float(v) == int(float(v)):
        return str(int(float(v)))
    return ('%g' % float(v))


# ---------- 主核对（legacy 主流程 L500–778） ----------

def audit(standard_path, pi_path='', out_path='', sheet='D-明细长表',
          assume_pair_to_piece=False, keep_example_row=False,
          name_similarity_threshold=0.72):
    standard = read_standard_rows(standard_path, sheet, keep_example_row,
                                  assume_pair_to_piece)
    pi_result = read_pi_document(pi_path) if pi_path else None

    group_map = {}
    for row in standard['Rows']:
        key = norm_name(row['Name']) or '__row_%d' % row['Row']
        g = group_map.get(key)
        if g is None:
            g = {'Key': key, 'Name': row['Name'], 'Rows': [], 'Quantity': 0.0,
                 'Unit': row['CanonicalUnit'], 'HasInvalidQuantity': False}
            group_map[key] = g
        g['Rows'].append(row)
        q = row['CanonicalQuantity']
        if q is not None and q > 0:
            g['Quantity'] += q
        else:
            g['HasInvalidQuantity'] = True
        if g['Unit'] != row['CanonicalUnit']:
            g['Unit'] = ''
    groups = sorted(group_map.values(), key=lambda g: g['Name'])

    issues = []
    if not standard['Rows']:
        issues.append({'Type': '标准表明细', 'Verdict': '待确认',
                       'Detail': 'D 页没有有效明细行（示例行不会计入业务数据）',
                       'Location': standard['SheetName']})
    for v in standard['Validation']:
        issues.append({'Type': '标准表字段', 'Verdict': '待确认',
                       'Detail': 'D 页第 %d 行：%s - %s' % (v['Row'], v['Field'], v['Message']),
                       'Location': '%s!%d 行' % (standard['SheetName'], v['Row'])})

    matches = []
    matched_pi = set()
    line_aggregates = {}
    if pi_result:
        for group in groups:
            cands = [(i, name_score(group['Name'], ln['Description']))
                     for i, ln in enumerate(pi_result['Lines'])]
            cands.sort(key=lambda x: -x[1])
            best = cands[0] if cands else None
            second = cands[1] if len(cands) > 1 else None
            status, note = '未匹配', '标准表产品未匹配到 PI 商品行（可能需要补齐客户/发票品名映射）'
            if best and best[1] >= name_similarity_threshold:
                if second and best[1] < 0.999 and (best[1] - second[1]) < 0.03:
                    status = '歧义'
                    note = '候选分数接近：%.2f / %.2f' % (best[1], second[1])
                else:
                    status, note = '已匹配', ''
            pi_line = pi_result['Lines'][best[0]] if status == '已匹配' else None
            record = {
                'StandardName': group['Name'],
                'StandardRows': [r['Row'] for r in group['Rows']],
                'StandardQuantity': group['Quantity'],
                'StandardUnit': group['Unit'],
                'MatchStatus': status,
                'MatchScore': best[1] if best else 0,
                'PiLine': pi_line['LineNo'] if pi_line else None,
                'PiDescription': pi_line['Description'] if pi_line else '',
                'PiQuantity': pi_line['Quantity'] if pi_line else None,
                'PiUnit': pi_line['QuantityUnit'] if pi_line else '',
                'QuantityVerdict': '待确认', 'QuantityNote': note,
            }
            if pi_line:
                matched_pi.add(best[0])
                if group['HasInvalidQuantity']:
                    record['QuantityNote'] = '标准表存在无效数量'
                elif not (group['Unit'] and pi_line['QuantityUnit']
                          and group['Unit'] == pi_line['QuantityUnit']):
                    record['QuantityNote'] = ('单位不可直接比较：标准表「%s」/ PI「%s」'
                                              % (group['Unit'], pi_line['QuantityUnit']))
                else:
                    agg = line_aggregates.setdefault(best[0],
                                                     {'Quantity': 0.0, 'Records': []})
                    agg['Quantity'] += group['Quantity']
                    agg['Records'].append(record)
            matches.append(record)

        for pi_idx, agg in line_aggregates.items():
            pi_line = pi_result['Lines'][pi_idx]
            std_qty = round(agg['Quantity'], 4)
            pi_qty = round(pi_line['Quantity'], 4)
            for record in agg['Records']:
                if abs(std_qty - pi_qty) <= 0.0001:
                    record['QuantityVerdict'], record['QuantityNote'] = '一致', ''
                else:
                    record['QuantityVerdict'] = '不一致'
                    record['QuantityNote'] = ('标准表合计 %s，PI %s，差 %s'
                                              % (_jnum(std_qty), _jnum(pi_qty),
                                                 _jnum(round(std_qty - pi_qty, 4))))

        for record in matches:
            if record['QuantityVerdict'] == '不一致':
                issues.append({'Type': '数量', 'Verdict': '不一致',
                               'Detail': '%s：%s' % (record['StandardName'], record['QuantityNote']),
                               'Location': '标准表 %s 第 %s 行；PI 第 %s 行'
                                           % (standard['SheetName'],
                                              '/'.join(str(x) for x in record['StandardRows']),
                                              record['PiLine'])})
            elif record['QuantityVerdict'] == '待确认':
                issues.append({'Type': '数量', 'Verdict': '待确认',
                               'Detail': '%s：%s' % (record['StandardName'], record['QuantityNote']),
                               'Location': '标准表 %s 第 %s 行'
                                           % (standard['SheetName'],
                                              '/'.join(str(x) for x in record['StandardRows']))})
        for i, ln in enumerate(pi_result['Lines']):
            if i not in matched_pi:
                issues.append({'Type': 'PI商品', 'Verdict': '待确认',
                               'Detail': 'PI 商品行未在标准表中找到对应项：%s' % ln['Description'],
                               'Location': 'PI %s 第 %d 行' % (pi_result['SheetName'], ln['LineNo'])})
        for li in pi_result['LineIssues']:
            issues.append({'Type': 'PI-%s' % li['Type'], 'Verdict': '不一致',
                           'Detail': li['Message'],
                           'Location': ('PI %s 第 %d 行' % (pi_result['SheetName'], li['Line']))
                                       if li['Line'] > 0
                                       else 'PI %s 合计区' % pi_result['SheetName']})

    hard = [i for i in issues if i['Verdict'] == '不一致']
    pending = [i for i in issues if i['Verdict'] == '待确认']
    if hard:
        verdict = '不一致'
    elif pending:
        verdict = '待确认'
    else:
        verdict = '一致'
    if not pi_result:
        verdict = '待确认' if pending else '一致（未核对PI）'

    # RunId：脚本哈希 + 输入哈希 + 版本 + 选项盐（legacy L680–697 同构；脚本哈希
    # 天然不同——Python 版与 ps1 版 RunId 不同属预期，Issues 集合须一致）
    def _sha(p):
        h = hashlib.sha256()
        with open(p, 'rb') as f:
            for chunk in iter(lambda: f.read(1 << 20), b''):
                h.update(chunk)
        return h.hexdigest()

    script_sha = _sha(os.path.abspath(__file__))
    input_hashes = [{'File': os.path.basename(standard_path),
                     'SHA256': _sha(standard_path), 'Role': 'StandardTable'}]
    if pi_path:
        input_hashes.append({'File': os.path.basename(pi_path),
                             'SHA256': _sha(pi_path), 'Role': 'PI'})
    option_salt = '|'.join([
        'AssumePairToPiece=%s' % assume_pair_to_piece,
        'KeepExampleRow=%s' % keep_example_row,
        'NameSimilarityThreshold=%s' % ('%.4f' % name_similarity_threshold).rstrip('0').rstrip('.'),
        'Sheet=%s' % sheet,
    ])
    run_id = hashlib.sha256((script_sha + ''.join(x['SHA256'] for x in input_hashes)
                             + SCRIPT_VERSION + option_salt).encode('utf-8')).hexdigest()[:12]

    result = {
        'Meta': {
            'StandardTable': os.path.abspath(standard_path),
            'PI': os.path.abspath(pi_path) if pi_path else '',
            'Sheet': standard['SheetName'],
            'GeneratedAt': datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'RunId': run_id, 'ScriptVersion': SCRIPT_VERSION,
            'ScriptSHA256': script_sha, 'InputHashes': input_hashes,
            'PairToPieceAssumed': assume_pair_to_piece,
            'KeepExampleRow': keep_example_row,
            'NameSimilarityThreshold': name_similarity_threshold,
            'OptionSalt': option_salt,
        },
        'Summary': {
            'Verdict': verdict,
            'StandardRows': len(standard['Rows']),
            'StandardGroups': len(groups),
            'PiLines': len(pi_result['Lines']) if pi_result else 0,
            'MatchedGroups': sum(1 for m in matches if m['MatchStatus'] == '已匹配'),
            'QuantityMismatches': sum(1 for m in matches if m['QuantityVerdict'] == '不一致'),
            'PendingItems': len(pending), 'HardIssues': len(hard),
            'PiLineArithmetic': ('不一致' if (pi_result and pi_result['LineIssues'])
                                 else ('一致' if pi_result else '未核对')),
        },
        'Warnings': standard['Warnings'],
        'Validation': standard['Validation'],
        'StandardRows': standard['Rows'],
        'Groups': [{'Name': g['Name'], 'Rows': [r['Row'] for r in g['Rows']],
                    'Quantity': g['Quantity'], 'Unit': g['Unit']} for g in groups],
        'PI': pi_result,
        'Matches': matches,
        'Issues': issues,
    }

    if not out_path:
        out_path = os.path.join(os.path.dirname(os.path.abspath(standard_path)),
                                'standard_audit.json')
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    with open(out_path, 'w', encoding='utf-8', newline='\n') as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
        f.write('\n')

    summary_path = os.path.splitext(out_path)[0] + '.md'
    lines = [
        '# 标准表核对摘要', '',
        '- RunId：`%s`' % run_id,
        '- 标准表：`%s`' % os.path.abspath(standard_path),
        '- PI：%s' % ('`%s`' % os.path.abspath(pi_path) if pi_path else '未提供'),
        '- 结论：**%s**' % verdict,
        '- 标准表有效行：%d；产品组：%d；PI 商品行：%d'
        % (len(standard['Rows']), len(groups),
           len(pi_result['Lines']) if pi_result else 0),
        '- 已匹配产品组：%d；数量不一致：%d；待确认：%d'
        % (result['Summary']['MatchedGroups'], result['Summary']['QuantityMismatches'],
           result['Summary']['PendingItems']),
        '', '## 需要处理', '',
    ]
    if issues:
        for i in issues:
            lines.append('- [%s] %s（%s）' % (i['Verdict'], i['Detail'], i['Location']))
    else:
        lines.append('- 无。')
    if standard['Warnings']:
        lines += ['', '## 提示', '']
        lines += ['- %s' % w for w in standard['Warnings']]
    lines += ['',
              '> PI 价格口径：当前仅核对行金额、总金额和调整行勾稽；标准表没有价格字段，'
              '因此不执行标准表与 PI 的逐项单价比较。']
    with open(summary_path, 'w', encoding='utf-8', newline='\n') as f:
        f.write('\n'.join(lines) + '\n')

    print('Standard audit complete: %s' % verdict)
    print('JSON: %s' % out_path)
    print('Summary: %s' % summary_path)
    print('RunId: %s' % run_id)
    return 0


def main(argv=None):
    ap = argparse.ArgumentParser(description='标准表核对（Python 版）')
    ap.add_argument('standard_table', help='已填写的标准表 xlsx')
    ap.add_argument('-pi', '--pi', default='', help='PI 文件（可选）')
    ap.add_argument('-o', '--out', default='', help='JSON 输出路径（默认 <标准表>/standard_audit.json）')
    ap.add_argument('--sheet', default='D-明细长表', help='D 页 sheet 名（精确→包含匹配）')
    ap.add_argument('--assume-pair-to-piece', action='store_true', help='副×2 换算为片')
    ap.add_argument('--keep-example-row', action='store_true', help='保留 IOS-326 示例行')
    ap.add_argument('--name-threshold', type=float, default=0.72, help='品名相似度阈值')
    args = ap.parse_args(argv)
    return audit(args.standard_table, pi_path=args.pi, out_path=args.out,
                 sheet=args.sheet, assume_pair_to_piece=args.assume_pair_to_piece,
                 keep_example_row=args.keep_example_row,
                 name_similarity_threshold=args.name_threshold)


if __name__ == '__main__':
    sys.exit(main())
