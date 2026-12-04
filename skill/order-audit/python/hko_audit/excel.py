"""Excel 读取统一封装：.xlsx 用 openpyxl，.xls 用 xlrd，无需 Excel COM。

返回二维 list（行优先，值为 str/float/int/None），供各解析器共用。
"""
import os

_xlrd = None


def _get_xlrd():
    global _xlrd
    if _xlrd is None:
        import xlrd
        _xlrd = xlrd
    return _xlrd


def read_sheets(path, max_rows=None):
    """Read a workbook into {sheet_name: [[cell, ...], ...]}.

    cell values: str / float / int / None. Numbers are kept numeric.
    """
    ext = os.path.splitext(path)[1].lower()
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
