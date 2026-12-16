"""输出报告 JSON + 二维表格式的中间表（xlsx，仅供参考）。"""
import os
import json
import re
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


# 2.6.6 对外统一动作句（内部纪律文档里的「重跑」不改）
REVIEW_PHRASE = '需人工复核后重测；复核位置见问题文件名处'
_REVIEW_PATS = (
    r'请按上方位置核对后重跑', r'请核对后重跑',
    r'改完告诉我重跑', r'请重跑', r'请人工核对后重跑',
)


def _tidy_phrase(detail):
    """旧动作句 → 统一对外句；没有动作句则原样保留。"""
    s = str(detail or '').strip()
    for pat in _REVIEW_PATS:
        s = re.sub(r'[；;]?\s*' + pat + r'\s*', '', s)
    s = re.sub(r'[；;]\s*$', '', s).strip()
    for pat in _REVIEW_PATS:
        if pat in s:
            s = re.sub(pat, REVIEW_PHRASE, s)
    return s


def _arrow_problem_text(f):
    """2.6.6：finding → C 列箭头文本（应为 → 实为），每条一行。

    品名类按 should/actual 分号配对生成「字段：应为 → 实为」；
    光度/数量类把 detail 里的 sph/cyl 箭头规范成「…：应为 → 实为」；
    其余原样返回，只做动作句统一。不拆行（同一 finding 仍是一行，\n 换行）。
    """
    detail = str(f.get('detail') or '').strip()
    stage = str(f.get('step_name') or f.get('stage') or '')
    kind = f.get('kind')
    area = str(f.get('area') or '')
    # 品名类：should/actual 分号配对 + fields 字段名
    if kind == 'product' or stage == '直径归类' or '品名处' in area:
        should = str(f.get('should') or '').strip()
        actual = str(f.get('actual') or '').strip()
        if should and actual and should != '—':
            fields = f.get('fields') or ['折射率', '膜层', '材质码', '直径']
            ss = [x.strip() for x in should.split('；')]
            aa = [x.strip() for x in actual.split('；')]
            out = []
            for i, sv in enumerate(ss):
                av = aa[i] if i < len(aa) else '空'
                name = fields[i] if i < len(fields) else (
                    re.search(r'(折射率|膜层|材质码|直径)', detail).group(1)
                    if re.search(r'(折射率|膜层|材质码|直径)', detail) else '差异')
                out.append('%s：%s → %s' % (name, sv or '空', av or '空'))
            return '\n'.join(out)
    # 光度/数量类：detail 已是逐行 sph/cyl 箭头，统一箭头空格
    if (kind == 'power' or stage in ('光度正负', '二维表填位')
            or '光度区' in area):
        lines = []
        for ln in detail.split('\n'):
            ln = _tidy_phrase(ln)
            if not ln:
                continue
            ln = re.sub(r'\s*→\s*', ' → ', ln)
            ln = re.sub(r'\s*：\s*', '：', ln)
            lines.append(ln)
        if lines:
            return '\n'.join(lines)
    return _tidy_phrase(detail)


def _short_loc(locations, area=None):
    """位置串缩写（2.6.4 全局应用）：每段只留单据类型，表格名/品名/格坐标丢弃。

    2.6.6：传入 area 时直接返回区域文本（F 列只写区域），跳过 sph/cyl 保留逻辑。

    用户 2026-12-16 确认全局应用（含 28/32 基线报告——位置列文本变化属
    「报告展示变化、判定不变」，JSON locations 不动）。单据类型判定：
    对照表 / PI发票 / 合并二维表 / PO；sph/cyl 段保留箭头信息
    （`合并二维表 / sph=X cyl=Y：…`）；无法识别单据类型的段走 legacy
    缩写管道兜底（U8 总表/备注文件等，保守不丢信息）。
    """
    if area:
        return area
    if not locations:
        return ''
    loc = '；'.join(str(x) for x in locations if str(x).strip())
    if not loc or loc.strip() == '/':
        return ''
    out = []
    last_doc = None  # 连续 sph/cyl 段（无文件名前缀）继承上一段单据类型
    for p in loc.split('；'):
        p = p.strip()
        if not p:
            continue
        p_chk = re.sub(r'^差异明细格\s*', '', p)
        doc = None
        if '对照表' in p_chk:
            doc = '对照表'
        elif re.search(r'PI[-发]', p_chk):
            doc = 'PI发票'
        elif ('合并二维表' in p_chk
              or re.search(r'列（光度|小计格|明细 [A-Z]+\d|合计：来源', p_chk)):
            doc = '合并二维表'
        elif ('.xls' in p_chk or '.xlsx' in p_chk or '.pdf' in p_chk
              or '.htm' in p_chk or re.search(r'\bPO\b', p_chk)):
            doc = 'PO'
        elif p_chk.startswith('sph='):
            doc = last_doc or '合并二维表'
        if doc:
            last_doc = doc
            if 'sph=' in p_chk:
                info_part = p_chk[p_chk.index('sph='):]
                info_part = re.sub(
                    r'^[A-Z]{1,2}\d+(?:\(SPH[^)]*/CYL[^)]*\))?[:：=]', '',
                    info_part)
                if info_part:
                    out.append('%s / %s' % (doc, info_part))
                else:
                    out.append(doc)
            else:
                out.append(doc)
            continue
        # 兜底：识别不了单据类型的段（U8 总表/备注文件等）走 legacy 缩写管道
        p = p_chk
        p = re.sub(r'对照表《[^》]*》', '对照表', p)
        p = re.sub(r'PI-MXZ-[A-Z]{1,4}-\d{6,7}\.xlsx', 'PI发票', p)
        p = re.sub(r'MXZ-[A-Z]{1,4}-\d{6,7}\s*FOR\s+[^/；]*?-CONANT'
                   r'(?:\s+(?:minus|plus))?\.xls', 'PO', p)
        p = p.replace('合并二维表（780）.xls', '合并二维表')
        p = re.sub(r'MXZ-[A-Z]{1,4}-\d{6,7}\s*', '', p)
        p = p.replace('工作表「', 'sheet「')
        p = re.sub(r'\s*→\s*', ' / ', p)
        p = re.sub(r'\s*/\s*', ' / ', p)
        segs = []
        for s in p.split(' / '):
            s = s.strip()
            if not s or (segs and segs[-1] == s):
                continue
            segs.append(s)
        segs = [s[:24] + '…' if len(s) > 26 else s for s in segs]
        if segs:
            out.append(' / '.join(segs))
    return '\n'.join(out)


def write_audit_report(results, out_dir, manifest=None, filename='核对报告.xlsx'):
    """生成 1 页核对报告（与 legacy build-report.ps1 同格式）。

    列＝订单号/问题环节/问题/应为/实为/问题文件名；R1 标题、R2 运行情况、
    R3 说明、R4 表头、冻结 A5、深蓝表头白字、全表黑字。

    2.5.2（阶段 1）：steps 里的 namecheck finding 带显式 should/actual/
    locations 时按 finding 逐行渲染（legacy 品名四类判定同口径），位置列走
    ShortLoc；无显式字段的 finding（fivestep/光度矩阵）沿用「同环节合并一行」
    旧口径。R2 按 legacy 订单分桶（互斥）：有硬问题行 → 有问题；仅软问题/
    待甄别/品名近似映射/未核对 → 需确认（缺资料单附注）。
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

    # 汇总问题行 + 订单分桶
    rows = []
    hard_orders = set()
    soft_orders = set()
    supply_orders = set()

    def emit(order, stage, level, prob, should, actual, loc, fallback_names, area=None):
        hard = ('不一致' in str(level) and '需人工' not in str(level))
        if hard:
            hard_orders.add(order)
        else:
            soft_orders.add(order)
            if '缺' in str(prob):
                supply_orders.add(order)
        rows.append((order, stage, prob, should, actual,
                     area or loc or fallback_names))

    for res in results:
        res = res if isinstance(res, dict) else res.__dict__
        order = res.get('order', '')
        status = res.get('status', '') or ''
        steps = res.get('steps') or {}
        fallback_names = src_names(res)
        for stage, sv in steps.items():
            if not isinstance(sv, dict):
                continue
            fl = sv.get('findings')
            if fl:
                for f in fl:
                    if f.get('hidden'):
                        # 待甄别：不渲染，只进本单需确认桶（legacy Pending 口径）
                        soft_orders.add(order)
                        continue
                    if f.get('should') is None:
                        continue  # 无显式字段的 finding 下面合并渲染
                    if not f.get('detail'):
                        continue
                    prob = _arrow_problem_text(f)
                    emit(order, stage, f.get('level'), prob,
                         f.get('should'), f.get('actual'),
                         _short_loc(f.get('locations')), fallback_names,
                         area=f.get('area'))
                implicit = [f for f in fl
                            if not f.get('hidden') and f.get('should') is None]
                if implicit:
                    # 2.6.6：逐条箭头化后换行拼接（不拆 finding 行），区域取首条
                    texts = [_arrow_problem_text(f) for f in implicit
                             if f.get('detail')]
                    detail = '\n'.join(texts)
                    if not detail:
                        continue
                    lvl = ('不一致' if any(f.get('level') == '不一致' for f in implicit)
                           else '需人工复核')
                    area = next((f.get('area') for f in implicit if f.get('area')), None)
                    prob, should, actual = _split_problem(detail)
                    emit(order, stage, lvl, prob, should, actual, '', fallback_names,
                         area=area)
            else:
                if sv.get('status') in (None, '', '通过'):
                    continue
                detail = sv.get('detail') or ''
                if not detail:
                    continue
                prob = _tidy_phrase(_arrow_problem_text({'detail': detail, 'step_name': stage}))
                prob, should, actual = _split_problem(prob)
                emit(order, stage, sv.get('status'), prob, should, actual, '',
                     fallback_names)
        # R2 分桶补充：品名映射近似/不一致/未收录/未核对 → 需确认（legacy 口径）
        nv = res.get('name_verdict', '')
        if nv and nv != '已映射':
            soft_orders.add(order)
        if str(status).startswith('未核对'):
            soft_orders.add(order)
            supply_orders.add(order)

    confirm_orders = soft_orders - hard_orders
    supply_only = supply_orders - hard_orders
    n_problem = len(hard_orders)
    n_confirm = len(confirm_orders)
    if supply_only:
        review_label = '需确认 %d 单（其中缺资料 %d 单）' % (
            n_confirm, len(supply_only))
    else:
        review_label = '需确认 %d 单' % n_confirm

    total = len(results)
    ws['A1'] = '订单三方核对报告'
    ws.merge_cells('A1:F1')
    ws['A2'] = '运行情况：共 %d 单　|　有问题 %d 单　|　%s' % (
        total, n_problem, review_label)
    ws.merge_cells('A2:F2')
    ws['A3'] = '说明：确定错误计入「有问题」；模糊映射/规则不一定对错/缺单据计入「需确认」，具体原因见问题清单。'
    ws.merge_cells('A3:F3')
    headers = ['订单号', '问题环节', '问题', '应为', '实为', '问题文件名']
    for c, h in enumerate(headers, 1):
        cell = ws.cell(4, c, h)
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='1F4E79')
        cell.alignment = Alignment(wrap_text=True, vertical='center')
    if not rows:
        rows = [('（全部通过，无问题）', '', '', '', '', '')]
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
