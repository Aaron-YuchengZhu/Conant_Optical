"""品名对照表：三级优先加载（包内 > 泛化测试集/对照表/ > U8）。

对照表典型布局：
  R9: 客户来单品名 | 发票品名 | 780品名 | 价格 | ...
  R10+: FINISHED BF FT28 1.50 CLEAR UC | 1.499 Finished Flat Top... | ... | 0.7 | ...
"""
import os
import re
from .excel import read_sheets, cell_text
from .names import norm
from .models import Mapping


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
