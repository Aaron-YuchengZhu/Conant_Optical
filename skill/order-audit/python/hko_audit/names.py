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
