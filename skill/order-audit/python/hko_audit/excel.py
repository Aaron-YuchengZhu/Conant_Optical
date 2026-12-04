"""Excel 读取统一封装：.xlsx 用 openpyxl，.xls 用 xlrd，HTML 伪装表用标准库解析。

返回二维 list（行优先，值为 str/float/int/None），供各解析器共用。
"""
import os
import re
from html.parser import HTMLParser

_xlrd = None


def _get_xlrd():
    global _xlrd
    if _xlrd is None:
        import xlrd
        _xlrd = xlrd
    return _xlrd


def _is_html(path):
    """PO 原件常是 Excel「另存为网页」的 .xls，xlrd 读不了，先看文件头。"""
    try:
        with open(path, 'rb') as f:
            head = f.read(512).lower()
        return b'<html' in head or b'<!doctype' in head or b'<table' in head
    except Exception:
        return False


class _TableParser(HTMLParser):
    """HTML 表格 → 行列表。空单元格保留以对齐表头列位。"""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.rows = []
        self._row = None
        self._cell = None
        self._colspan = 1
        self._skip = 0

    def handle_starttag(self, tag, attrs):
        if tag in ('script', 'style'):
            self._skip += 1
        elif tag == 'tr' and self._row is None:
            self._row = []
        elif tag in ('td', 'th') and self._row is not None and self._cell is None:
            self._cell = []
            a = dict(attrs)
            span = a.get('colspan', '1')
            try:
                n = max(1, min(int(span), 100))
            except (TypeError, ValueError):
                n = 1
            self._colspan = n
        elif tag == 'br' and self._cell is not None:
            self._cell.append(' ')

    def handle_data(self, data):
        if self._cell is not None and not self._skip:
            self._cell.append(data)

    def handle_endtag(self, tag):
        if tag in ('script', 'style') and self._skip:
            self._skip -= 1
        elif tag in ('td', 'th') and self._cell is not None:
            txt = ''.join(self._cell).replace('\xa0', ' ').strip()
            self._row.append(_html_cell(txt))
            self._row.extend([''] * (self._colspan - 1))
            self._cell = None
            self._colspan = 1
        elif tag == 'tr' and self._row is not None:
            self.rows.append(self._row)
            self._row = None


def _html_cell(t):
    """数字文本转 float（含千分位逗号与 '25.' 写法），其余原样。"""
    if not t:
        return t
    s = t.replace(',', '')
    if re.fullmatch(r'[-+]?(?:\d+\.?\d*|\.\d+)', s):
        try:
            return float(s)
        except ValueError:
            pass
    return t


def _read_html(path, max_rows):
    raw = open(path, 'rb').read()
    text = None
    for enc in ('utf-8', 'gb18030'):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        text = raw.decode('utf-8', 'replace')
    p = _TableParser()
    p.feed(text)
    rows = p.rows
    return {'html': rows[:max_rows] if max_rows else rows}


def read_sheets(path, max_rows=None):
    """Read a workbook into {sheet_name: [[cell, ...], ...]}.

    cell values: str / float / int / None. Numbers are kept numeric.
    """
    ext = os.path.splitext(path)[1].lower()
    if ext in ('.htm', '.html') or _is_html(path):
        return _read_html(path, max_rows)
    if ext in ('.xlsx', '.xlsm'):
        return _read_xlsx(path, max_rows)
    if ext == '.xls':
        return _read_xls(path, max_rows)
    if ext == '.csv':
        return _read_csv(path, max_rows)
    raise ValueError('不支持的文件格式: ' + ext)


def _read_xlsx(path, max_rows):
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True, read_only=True)
    out = {}
    for ws in wb.worksheets:
        rows = []
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            rows.append(list(row))
            if max_rows and i + 1 >= max_rows:
                break
        out[ws.title] = rows
    wb.close()
    return out


def _read_xls(path, max_rows):
    xlrd = _get_xlrd()
    bk = xlrd.open_workbook(path, formatting_info=False)
    out = {}
    for sh in bk.sheets():
        rows = []
        n = sh.nrows if not max_rows else min(sh.nrows, max_rows)
        for r in range(n):
            vals = []
            for c in range(sh.ncols):
                cell = sh.cell(r, c)
                v = cell.value
                if cell.ctype == 0:  # XL_CELL_EMPTY
                    v = None
                vals.append(v)
            rows.append(vals)
        out[sh.name] = rows
    return out


def _read_csv(path, max_rows):
    import csv
    # 业务 CSV 常见编码：utf-8-sig / gbk / gb18030
    text = None
    for enc in ('utf-8-sig', 'gb18030', 'utf-8'):
        try:
            with open(path, 'r', encoding=enc, newline='') as f:
                text = f.read()
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        raise ValueError('无法解码 CSV: ' + path)
    out = {}
    rows = list(csv.reader(text.splitlines()))
    if max_rows:
        rows = rows[:max_rows]
    out['csv'] = rows
    return out


def cell_text(v):
    """把单元格值转成可读文本。数字去掉尾部 .0。"""
    if v is None:
        return ''
    if isinstance(v, float):
        if abs(v - round(v)) < 1e-9:
            return str(int(round(v)))
        return ('%.10f' % v).rstrip('0').rstrip('.')
    return str(v).strip()
