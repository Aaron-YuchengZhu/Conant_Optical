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

    wb.save(path)
    return path


def _split_problem(detail):
    """从直观文案拆出（问题, 应为, 实为），供核对报告 6 列使用。"""
    import re
    d = (detail or '').strip()
    should = actual = '—'
    # 缺失：「MR-8缺失」→ 应为 MR-8、实为 空
    m = re.match(r'^(.+?)缺失$', d)
    if m:
        should, actual = m.group(1).strip(), '空'
    else:
        # 变动：「直径 75→70」「光度SPH符号翻转：-2.00→+2.00」
        # 文案统一语义：X 是正确值（客户PO/PI，应为），Y 是二维表写成的值（实为）。
        m = re.search(r'([^\s：]+)\s*→\s*([^\s：]+)', d)
        if m:
            should, actual = m.group(1).strip(), m.group(2).strip()
    return d, should, actual


def write_audit_report(results, out_dir, manifest=None, filename='核对报告.xlsx'):
    """生成 1 页核对报告（与 legacy build-report.ps1 同格式）。

    列＝订单号/问题环节/问题/应为/实为/问题文件名；R1 标题、R2 运行情况、
    R3 说明、R4 表头、冻结 A5、深蓝表头白字、全表黑字。
    """
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment

    os.makedirs(out_dir, exist_ok=True)
    path = os.path.join(out_dir, filename)
    wb = Workbook()
    ws = wb.active
    ws.title = '核对报告'

    def src_names(res):
        names = []
        for n in (res.get('notes') or []):
            if '来源:' in n:
                names.append(n.split('来源:', 1)[1].strip())
        return '\n'.join(dict.fromkeys(names)) if names else '—'

    # 汇总问题行
    rows = []
    n_problem = 0
    n_confirm = 0
    for res in results:
        res = res if isinstance(res, dict) else res.__dict__
        order = res.get('order', '')
        status = res.get('status', '') or ''
        steps = res.get('steps') or {}
        for stage, sv in steps.items():
            if not isinstance(sv, dict) or sv.get('status') in (None, '', '通过'):
                continue
            detail = sv.get('detail') or ''
            if not detail:
                continue
            prob, should, actual = _split_problem(detail)
            level = sv.get('status')
            if '不一致' in str(level) and '需人工' not in str(level):
                n_problem += 1
            else:
                n_confirm += 1
            rows.append((order, stage, prob, should, actual, src_names(res)))

    total = len(results)
    ws['A1'] = '订单三方核对报告'
    ws.merge_cells('A1:F1')
    ws['A2'] = '运行情况：共 %d 单　|　有问题 %d 单　|　需确认 %d 单' % (total, n_problem, n_confirm)
    ws.merge_cells('A2:F2')
    ws['A3'] = '说明：确定错误计入「有问题」；模糊映射/规则不一定对错/缺单据计入「需确认」，具体原因见问题清单。'
    ws.merge_cells('A3:F3')
    headers = ['订单号', '问题环节', '问题', '应为', '实为', '问题文件名']
    for c, h in enumerate(headers, 1):
        cell = ws.cell(4, c, h)
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='1F4E79')
        cell.alignment = Alignment(wrap_text=True, vertical='center')
    for r, row in enumerate(rows, 5):
        for c, v in enumerate(row, 1):
            cell = ws.cell(r, c, v)
            cell.alignment = Alignment(wrap_text=True, vertical='center')
            cell.font = Font(color='000000')
    ws.freeze_panes = 'A5'
    for col, w in zip('ABCDEF', [20, 14, 48, 16, 16, 36]):
        ws.column_dimensions[col].width = w
    wb.save(path)
    return path
