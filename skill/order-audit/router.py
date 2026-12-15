# -*- coding: utf-8 -*-
"""统一入口：按输入自动选路，两路都只交付同一份「核对报告.xlsx」。

选路规则（用户 2.5.0 口径）：
  1) 标准表（已填写的标准表/标准化空表）→ legacy -Mode standard
  2) 规整 HKO 订单包（合并二维表 + 客户采购单 + PI）→ legacy -Mode legacy
  3) 有原始 PO 的其余包 → Python run_audit.py（统一入口）
报告统一：无论哪条路，输出目录里都会有「核对报告.xlsx」（6 列单页）。

用法：
  python app/router.py <订单包目录> -o <输出目录> [--mapping 对照表.xlsx] [--pwsh pwsh]
"""
import argparse
import os
import re
import subprocess
import sys

APP = os.path.dirname(os.path.abspath(__file__))
PY = os.path.join(APP, 'python')
if PY not in sys.path:
    sys.path.insert(0, PY)


def _files(pkg):
    out = []
    for dp, _dn, fn in os.walk(pkg):
        for f in fn:
            if f.lower().endswith(('.xls', '.xlsx', '.csv', '.htm', '.html')):
                out.append(os.path.join(dp, f))
    return out


def _has_standard_table(files):
    """标准表：文件名含「标准表/标准化空表」，或 sheet 含「详细品名」+「订单编号」。"""
    from hko_audit.excel import read_sheets, cell_text
    for f in files:
        base = os.path.basename(f)
        if re.search(r'标准表|标准化空表', base):
            return f
        try:
            for _sn, rows in read_sheets(f, max_rows=5).items():
                head = ' '.join(cell_text(v) for row in rows[:5] for v in row)
                if '详细品名' in head and '订单编号' in head:
                    return f
        except Exception:
            pass
    return None


def _hko_merge_count(files):
    """规整 HKO 批量的合并二维表数量。

    多单批次（28/32 单）走 legacy；单订单包即使文件名叫「合并二维表」，
    也走 Python——用户的五步判定和品名自洽检查在单包上才有逐单意义。
    """
    return sum(1 for f in files if re.search(r'合并二维表|780', os.path.basename(f)))


def choose_route(pkg):
    files = _files(pkg)
    std = _has_standard_table(files)
    if std:
        return 'standard', std
    if _hko_merge_count(files) >= 2:
        return 'legacy', None
    # 有原始 PO（文件名含 PO/Order/Pedido/CONANT/FOR）走 Python；
    # 没有明确 PO 也走 Python——它会标「需人工核对」，不会静默通过。
    return 'python', None


def _run(cmd, **kw):
    print('+ ' + ' '.join('"%s"' % c if ' ' in c else c for c in cmd))
    return subprocess.call(cmd, **kw)


def write_standard_report(json_path, out_path):
    """把 standard-audit.ps1 的 JSON 转成同格式 6 列核对报告。"""
    import json as _json
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment

    with open(json_path, encoding='utf-8') as f:
        data = _json.load(f)
    issues = data.get('Issues') or []
    orders = data.get('Orders') or []
    hard = sum(1 for i in issues if i.get('Verdict') == '不一致')
    pending = sum(1 for i in issues if i.get('Verdict') == '待确认')
    wb = Workbook()
    ws = wb.active
    ws.title = '核对报告'
    ws['A1'] = '订单三方核对报告'
    ws.merge_cells('A1:F1')
    ws['A2'] = '运行情况：共 %d 单　|　有问题 %d 单　|　需确认 %d 单' % (len(orders), hard, pending)
    ws.merge_cells('A2:F2')
    ws['A3'] = '说明：确定错误计入「有问题」；模糊映射/规则不一定对错/缺单据计入「需确认」，具体原因见问题清单。'
    ws.merge_cells('A3:F3')
    for c, h in enumerate(['订单号', '问题环节', '问题', '应为', '实为', '问题文件名'], 1):
        cell = ws.cell(4, c, h)
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='1F4E79')
        cell.alignment = Alignment(wrap_text=True, vertical='center')
    step_map = {'数量': '数量金额', '价格': '数量金额'}
    r = 5
    for i in issues:
        typ = i.get('Type', '')
        stage = step_map.get(typ, '需确认')
        detail = i.get('Detail', '')
        ws.cell(r, 1, i.get('Order', ''))
        ws.cell(r, 2, stage)
        ws.cell(r, 3, detail)
        ws.cell(r, 4, '—')
        ws.cell(r, 5, '—')
        ws.cell(r, 6, i.get('Location', ''))
        for c in range(1, 7):
            ws.cell(r, c).font = Font(color='000000')
            ws.cell(r, c).alignment = Alignment(wrap_text=True, vertical='center')
        r += 1
    ws.freeze_panes = 'A5'
    for col, w in zip('ABCDEF', [20, 14, 48, 16, 16, 36]):
        ws.column_dimensions[col].width = w
    wb.save(out_path)
    return out_path


def main(argv=None):
    ap = argparse.ArgumentParser(description='订单核对统一入口（自动选路）')
    ap.add_argument('package', help='订单包目录')
    ap.add_argument('-o', '--out', help='输出目录')
    ap.add_argument('--mapping', help='legacy 路线必需：客户品名对照表')
    ap.add_argument('--pi', help='standard 路线可选：PI 文件')
    ap.add_argument('--preprocess', action='store_true', help='Python 路线可选：先跑 OCR 规整')
    ap.add_argument('--pwsh', default='pwsh', help='PowerShell 可执行文件（默认 pwsh）')
    args = ap.parse_args(argv)

    pkg = os.path.abspath(args.package)
    out = os.path.abspath(args.out or os.path.join(pkg, '核对结果'))
    os.makedirs(out, exist_ok=True)
    sys.path.insert(0, PY)
    from hko_audit.excel import read_sheets, cell_text  # noqa: F401

    route, info = choose_route(pkg)
    print('选路: %s%s' % (route, ('（%s）' % os.path.basename(info)) if info else ''))

    if route == 'python':
        cmd = [sys.executable, os.path.join(PY, 'run_audit.py'), pkg, '-o', out]
        if args.preprocess:
            cmd.append('--preprocess')
        rc = _run(cmd)
        return rc

    # legacy / standard → 调 PowerShell，产出 audit_results.json + 核对报告.xlsx
    run_ps1 = os.path.join(APP, 'run.ps1')
    ps_cmd = [args.pwsh, '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', run_ps1,
              '-Mode', route, '-Root' if route == 'legacy' else '-StandardTable',
              pkg if route == 'legacy' else info, '-OutDir', out]
    if route == 'legacy' and args.mapping:
        ps_cmd += ['-Mapping', os.path.abspath(args.mapping)]
    if route == 'standard' and args.pi:
        ps_cmd += ['-PI', os.path.abspath(args.pi)]
    rc = _run(ps_cmd)
    if rc != 0:
        return rc
    if route == 'standard':
        sj = os.path.join(out, 'standard', 'standard_audit.json')
        if os.path.exists(sj):
            write_standard_report(sj, os.path.join(out, '核对报告.xlsx'))
        return 0
    # legacy 报告在 out/legacy/核对报告.xlsx；复制到 out 根，统一交付位置
    nested = os.path.join(out, 'legacy', '核对报告.xlsx')
    if os.path.exists(nested):
        import shutil
        shutil.copy(nested, os.path.join(out, '核对报告.xlsx'))
    return 0


if __name__ == '__main__':
    sys.exit(main())
