"""品名/光度归一化与匹配。

核心：从描述里剥离光度、左右眼、常见修饰，得到稳定的「品名签名」。
不追求把 PO 描述翻译成 PI 描述——那是对照表的职责。
"""
import re
import unicodedata

# 末尾光度段：如 -02.00 +01.25 R / +04.00 +02.50 L / +16.00
_POWER_TOKEN = r'[-+]\d{2}\.\d{2}'
# 光度分隔符：空格或斜杠（EU-1082 用 +00.00/+01.25 L）
_SEP = r'[\s/]+'
_TAIL_RE = re.compile(
    r'(' + _SEP + _POWER_TOKEN + r')+(?:' + _SEP + r'[LR])?\s*$', re.I)
# 开头的 L/R 单独后缀（无光度时）
_SIDE_RE = re.compile(r'\s+[LR]\s*$', re.I)
# 纯光度单元格
_PURE_POWER_RE = re.compile(
    r'^\s*(' + _POWER_TOKEN + r')(' + _SEP + _POWER_TOKEN + r')*(?:' + _SEP + r'[LR])?\s*$', re.I)


def norm(s):
    """归一化：去空白/标点差异、统一大小写、NFKC。"""
    if s is None:
        return ''
    s = unicodedata.normalize('NFKC', str(s)).strip().lower()
    s = re.sub(r'[\s\u3000]+', ' ', s)
    s = re.sub(r'[，,]', ',', s)
    return s.strip()


def strip_power(desc):
    """剥掉描述末尾的光度+左右眼，返回 (品名, 光度串)。"""
    s = str(desc).strip()
    power = ''
    m = _TAIL_RE.search(s)
    if m:
        power = m.group(0).strip()
        s = s[:m.start()].strip()
    else:
        m = _SIDE_RE.search(s)
        if m:
            power = m.group(0).strip()
            s = s[:m.start()].strip()
    return s, power


def is_pure_power(v):
    return bool(_PURE_POWER_RE.match(str(v or '')))


def name_key(desc):
    """品名主键：去光度、去左右眼后的 norm。"""
    name, _ = strip_power(desc)
    return norm(name)


def signature(desc):
    """用于展示的签名：原始描述归一化。"""
    return norm(desc)


def fuzzy_ratio(a, b):
    """简单的 SequenceMatcher 比例（仅作最后兜底诊断，不作判定）。"""
    from difflib import SequenceMatcher
    return SequenceMatcher(None, norm(a), norm(b)).ratio()


# ---------------------------------------------------------------------------
# 2.5.2 阶段 1：legacy 品名签名与分级匹配的纯函数等价实现
# 词表取自 legacy profiles/generic.json；全部无副作用，可单测。
# ---------------------------------------------------------------------------

INDEX_PATTERN = r'1\.\d{1,3}'
STYLE_PATS = [
    ('双非基片', [r'双非']),
    ('非球面基片', [r'非球面基片', r'Aspheric\s+Blank']),
    ('球面基片', [r'球面基片', r'Spherical\s+Blank']),
    ('非球面', [r'非球面', r'Aspheric', r'(?<![A-Za-z])AS(?![A-Za-z0-9])']),
    ('球面模块', [r'球面模块']),
    ('平顶双光', [r'平顶双光', r'Flat-?Top']),
    ('圆顶双光', [r'圆顶双光', r'Round-?Top']),
    ('双光', [r'双光', r'Bifocal', r'(?<![A-Za-z])BI(?![A-Za-z0-9])']),
    ('渐进', [r'渐进', r'Progressive', r'(?<![A-Za-z])PR(?![A-Za-z0-9])']),
    ('单光', [r'单光', r'Single\s*Vision', r'(?<![A-Za-z])SV(?![A-Za-z0-9])']),
    ('球面', [r'(?<!非)球面', r'Spherical']),
]
COAT_PATS = [
    ('PSH-HT', [r'PSH-HT']), ('SH-HT', [r'(?<!P)SH-HT']),
    ('HMC', [r'HMC']), ('HCT', [r'HCT']), ('PMC', [r'PMC']),
    ('EMI', [r'EMI']), ('ETC', [r'ETC']),
    ('HC', [r'(?<![A-Za-z])HC(?![A-Za-z])', r'加硬']),
    ('UC', [r'(?<![A-Za-z])UC(?![A-Za-z])', r'Uncoated', r'未镀']),
    ('AR', [r'(?<![A-Za-z])AR(?![A-Za-z])', r'Anti-?Reflect']),
    ('UV380', [r'UV380', r'UV-?380', r'UV3G']),
    ('UV400', [r'UV400', r'UV\+\+\+?', r'UV-?400']),
    ('UV420', [r'UV420', r'UV-?420']),
    ('蓝光', [r'抗蓝光', r'防蓝光', r'Blue\s*light', r'HEV']),
    ('变色', [r'photobrown', r'photogray', r'光致变色', r'变棕', r'变色', r'Photochromic']),
    ('染色', [r'Tintable', r'染色', r'TINT']),
]
MAT_PATS = [
    ('MR{n}', r'MR\s*-?\s*(\d+)'),
    ('CR39', [r'CR\s*-?\s*39']),
    ('PC', [r'(?<![A-Za-z])PC(?![A-Za-z])', r'Polycarbonate']),
]
DIA_MARKERS = ['￠', 'Ø', 'ø', 'φ', 'Φ', '⌀', '直径', 'diam', 'dia']
IGNORE_WORDS = ['Finished', 'Semi-Finished', 'Single', 'Vision', 'Lens', 'Lenses',
                '镜片', '基片', '高散', '变棕', '模块', '双光', '单光', 'Aspheric',
                'Spherical', 'Bifocal', 'Progressive', 'MR', 'CR', 'PC', 'UV',
                'SH', 'HT', 'HCT', 'EMI', 'PSH', 'CSD', '￠', 'mm', 'MM', '+']
STOP_WORDS = {'finished', 'lens', 'lenses', 'vision', 'single', 'the', 'and', 'mm'}


def norm_comma_dec(s):
    """西语小数逗号归一：1,56 → 1.56；千分位 1,200 保持。"""
    if not s:
        return ''
    return re.sub(r'(\d),(\d{1,2})(?!\d)', r'\1.\2', str(s))


def legacy_norm(s):
    if not s:
        return ''
    t = str(s).lower()
    t = re.sub(r'[\s\u00a0]', '', t)
    t = t.replace('（', '').replace('）', '').replace('(', '').replace(')', '')
    t = t.replace('mm', '').replace('￠', '')
    t = re.sub(r'[_/\\-]', '', t)
    return t


def match_key(s):
    if not s:
        return ''
    t = norm_comma_dec(s).lower()
    t = re.sub(r'[\s\u00a0]', '', t).replace('￠', '').replace('mm', '')
    t = t.replace('（', '').replace('）', '').replace('(', '').replace(')', '')
    nums = sorted({float(x) for x in re.findall(r'\d+(?:\.\d+)?', t)})
    num_part = ','.join(('%g' % n) for n in nums)
    letters = re.sub(r'[^a-z]', '', t)
    return '%s|%s' % (num_part, letters)


def token_set(s):
    if not s:
        return []
    t = norm_comma_dec(s).lower()
    t = re.sub(r'[^a-z0-9.+]+', ' ', t)
    out = set()
    for tok in t.split():
        if not tok or tok in STOP_WORDS:
            continue
        if re.match(r'^\d+(\.\d+)?$', tok):
            tok = '%g' % float(tok)
        out.add(tok)
    return sorted(out)


def legacy_sim(a, b):
    sa, sb = set(token_set(a)), set(token_set(b))
    if not sa or not sb:
        return 0.0
    return round(len(sa & sb) / len(sa | sb), 2)


def get_diameters(s):
    if not s:
        return []
    out = []
    for m in re.finditer(r'(?<![\d.])([0-9]{2}(?:\s*[/、,]\s*[0-9]{2})*)\s*(?:mm|MM)', s):
        for part in re.split(r'[/、,]', m.group(1)):
            if part.strip():
                out.append('%g' % float(part.strip()))
    marks = '|'.join(re.escape(x) for x in DIA_MARKERS if x)
    if marks:
        for m in re.finditer(r'(?:%s)\s*[:：]?\s*([0-9]{2}(?:\s*[/、,]\s*[0-9]{2})*)' % marks, s):
            for part in re.split(r'[/、,]', m.group(1)):
                if part.strip():
                    out.append('%g' % float(part.strip()))
    return sorted({x for x in out if 40 <= float(x) <= 90}, key=float)


def product_sig(s):
    """legacy ProductSig 等价：折射率|品类|膜层|材质码|直径。"""
    if not s:
        return ''
    sn = norm_comma_dec(s)
    m = re.search(INDEX_PATTERN, sn)
    idx = '%.2f' % float(m.group(0)) if m else ''
    core = ''
    for code, pats in [(c, p) for c, p in _style_pairs()]:
        if any(re.search(p, sn, re.I) for p in pats):
            core = code
            break
    coats = []
    for code, pats in COAT_PATS:
        if any(re.search(p, sn, re.I) for p in pats):
            coats.append(code)
    mats = []
    for code, pat in MAT_PATS:
        if '{n}' in code:
            for mm in re.finditer(pat, sn, re.I):
                mats.append(code.replace('{n}', mm.group(1)))
        elif any(re.search(p, sn, re.I) for p in pat):
            mats.append(code)
    dias = get_diameters(s)
    return '|'.join([idx, core, '+'.join(sorted(set(coats))),
                     '+'.join(sorted(set(mats))), '+'.join(sorted(set(dias), key=float))])


def _style_pairs():
    return STYLE_PATS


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


def sig_diff_text(a, b):
    labels = ['折射率', '产品类型', '膜层', '材质码', '直径']
    out = []
    for i, lab in enumerate(labels):
        va, vb = sig_part(a, i), sig_part(b, i)
        if va != vb:
            out.append('%s「%s」→「%s」' % (lab, va.replace('+', '/') or '未写',
                                          vb.replace('+', '/') or '未写'))
    return '，'.join(out)


def alias_key(s):
    if not s:
        return ''
    t = norm_comma_dec(s).lower()
    t = re.sub(r'[（）()]', ' ', t)
    t = re.sub(r'[-_/\\]', ' ', t).replace('￠', ' ')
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
    return re.sub(r'\s+', ' ', re.sub(r'[^a-z0-9.]+', ' ', t)).strip()


def strip_power_loose(s):
    if not s:
        return ''
    t = str(s).lower()
    t = re.sub(r'\s+', ' ', t)
    t = re.sub(r'\s*(?:\+-|--|-\+|\+\s*-)\s*$', '', t)
    t = re.sub(r'\s*(?:[-+]\d+(?:\.\d+)?\s*)+$', '', t)
    t = re.sub(r'[^\w.]+', ' ', t, flags=re.UNICODE)
    return re.sub(r'\s+', ' ', t).strip()


def loose_sig(s):
    if not s:
        return ''
    t = str(s)
    for pat, rep in [(r'\bFASV\b', 'Aspheric Single Vision'),
                     (r'\bFSV\b', 'Single Vision'),
                     (r'\bFAS\b', 'Aspheric Single Vision'),
                     (r'\bSFSV\b', 'Single Vision'),
                     (r'\bPSH[\s-]*HT\b', 'SH-HT'),
                     (r'\bLenticular\b', '白内障'),
                     (r'\bExecutive\b', '一线双光'),
                     (r'\bHivex\b', '双光')]:
        t = re.sub(pat, rep, t, flags=re.I)
    t = re.sub(r'白内障[球模模块片]*', '白内障', t)
    sig = product_sig(t)
    p = sig.split('|')
    if len(p) >= 3:
        coats = sorted({x for x in p[2].split('+') if x and x != 'UC'})
        p[2] = '+'.join(coats)
        sig = '|'.join(p)
    return sig


def sig_usable(sig):
    if not sig:
        return False
    p = sig.split('|')
    return len(p) >= 5 and bool(p[0]) and bool(p[1])


def residual_text(s):
    if not s:
        return ''
    t = re.sub(r'\d+(\.\d+)?', ' ', str(s))
    for w in IGNORE_WORDS:
        if w:
            t = t.replace(w, ' ')
    return ''.join(re.findall(r'[\u4e00-\u9fffA-Za-z]', t)).strip()
