"""输出报告 JSON + 二维表格式的中间表（xlsx，仅供参考）。"""
import os
import json
from .excel import cell_text


def write_json(results, out_dir, filename='audit_result.json'):
    os.makedirs(out_dir, exist_ok=True)
    path = os.path.join(out_dir, filename)
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(results, f, ensure_ascii=False, indent=2, default=str)
    return path


def _load_legend():
    """环节与错误类型说明——与 PowerShell 报告共用 references/error-types.json。"""
    path = os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(
        os.path.abspath(__file__)))), 'references', 'error-types.json')
    try:
        with open(path, 'r', encoding='utf-8') as f:
            return [tuple(x) for x in json.load(f)]
    except Exception:
        return []


def _write_legend_sheet(wb, hdr_fill, hdr_font, border):
    ws = wb.create_sheet('环节与错误类型说明')
    ws.append(['类别', '名称', '含义 / 涉及问题'])
    for c in range(1, 4):
        cell = ws.cell(1, c)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.border = border
    for row in _load_legend():
        ws.append(list(row))
        for c in range(1, 4):
            ws.cell(ws.max_row, c).border = border
    for col, w in zip('ABC', (12, 20, 90)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = 'A2'
    return ws


def _fmt(v):
    if v is None:
        return ''
    if isinstance(v, float) and abs(v - round(v)) < 1e-9:
        return int(round(v))
    return v


def write_merge_style(results, out_dir, manifest=None, filename='核对中间表.xlsx'):
    """生成仿「合并二维表」格式的中间表（只读参考，不改原始二维表）。

    每张订单一个 sheet，模仿参考二维表的表头布局：
      R1 公司名 / R2 有度片任务单 / R3 订单编号 / R4 客户名称 / R5 直径+单位+数量
      R6 表头：客户来单品名 | 数量 | 发票品名 | 单价 | 小计 | 数量差 | 匹配方式 | 状态
      R7+ 逐行明细
      SUB 行 + 数量/金额合计（与参考二维表口径一致）
    """
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

    os.makedirs(out_dir, exist_ok=True)
    path = os.path.join(out_dir, filename)
    wb = Workbook()
    wb.remove(wb.active)

    hdr_fill = PatternFill('solid', fgColor='D9E1F2')
    title_font = Font(bold=True, size=12)
    hdr_font = Font(bold=True)
    thin = Side(style='thin', color='BFBFBF')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    headers = ['客户来单品名', '数量', '发票品名', '单价', '小计', '数量差', '匹配方式', '状态']
    for res in results:
        title = (res.order or '订单')[:31].replace('/', '_').replace('\\', '_')
        ws = wb.create_sheet(title=title)
        ws.append(['Shanghai Conant Optics Co., Ltd.', '订单核对中间表（仅供参考）'])
        ws.cell(1, 1).font = title_font
        ws.append(['有度片任务单', '核对用中间表（非生产二维表）'])
        ws.append(['订单编号：', res.order])
        ws.append(['客户名称：', (manifest or {}).get('package', '')])
        ws.append(['直径：', '见明细', '数量：', _fmt(res.po_qty)])
        ws.append([])
        ws.append(headers)
        hrow = ws.max_row
        for c in range(1, len(headers) + 1):
            cell = ws.cell(hrow, c)
            cell.fill = hdr_fill
            cell.font = hdr_font
            cell.alignment = Alignment(horizontal='center')
            cell.border = border
        for lc in res.line_checks:
            ws.append([
                lc.get('po_name', ''), _fmt(lc.get('po_qty')),
                lc.get('pi_name', ''), _fmt(lc.get('unit_price')),
                _fmt(lc.get('line_amount')), _fmt(lc.get('qty_diff')),
                lc.get('match', ''), lc.get('status', ''),
            ])
            for c in range(1, len(headers) + 1):
                ws.cell(ws.max_row, c).border = border
        ws.append(['SUB', _fmt(res.po_qty), '', '', '', '', '', ''])
        ws.append(['数量合计', _fmt(res.po_qty), '票面金额', _fmt(res.inv_amount),
                   '逐行计算', _fmt(res.calc_amount), '金额差', _fmt(res.amount_diff)])
        stages = getattr(res, 'stages', {}) or {}
        if stages:
            ws.append([])
            ws.append(['核对链', '状态', '说明'])
            for k, v in stages.items():
                ws.append([k, (v or {}).get('status', ''), (v or {}).get('detail', '')])
        for note in res.notes:
            ws.append(['备注', note])
        widths = [42, 10, 46, 10, 12, 10, 14, 14]
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[chr(64 + i)].width = w
        ws.freeze_panes = 'A%d' % (hrow + 1)

    # 文件识别清单 sheet
    if manifest and manifest.get('files'):
        ws = wb.create_sheet('文件识别清单')
        heads = ['文件', '角色', '置信度', '依据', '处理']
        ws.append(heads)
        for c in range(1, len(heads) + 1):
            ws.cell(1, c).fill = hdr_fill
            ws.cell(1, c).font = hdr_font
        for f in manifest['files']:
            ws.append([f['file'], f['role'], f.get('confidence', ''),
                       f.get('evidence', ''),
                       '需预处理' if f['role'] == 'DROP' else '已识别'])
        for i, w in enumerate([50, 12, 10, 40, 12], 1):
            ws.column_dimensions[chr(64 + i)].width = w
        ws.freeze_panes = 'A2'

    # 环节与错误类型说明 sheet（与 PowerShell 报告同一套词表）
    _write_legend_sheet(wb, hdr_fill, hdr_font, border)

    wb.save(path)
    return path
