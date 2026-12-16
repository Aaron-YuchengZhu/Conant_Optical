"""命令行入口：python -m hko_audit <订单包目录> [-o 输出目录] [--root 泛化集根目录]"""
import os
import re
import sys
import json
import argparse

from . import classify, po, pi, mapping, checker, report

# 订单号抽取（与 legacy audit.ps1 / profiles 的 orderPattern 一致）
_ORDER_RE = re.compile(r'[A-Za-z]{2,8}-[A-Za-z]{2,4}-\d{5,9}')


def _order_id(name):
    m = _ORDER_RE.search(os.path.basename(name or ''))
    return m.group(0).upper() if m else ''


def _ok_regular(pf):
    """文件是否可能是规整列表型 PO（未被判为脏输入且扩展名可解析）。"""
    if not pf.lower().endswith(('.xlsx', '.xls', '.csv', '.htm', '.html')):
        return False
    need, _ = classify.needs_preprocessing(pf)
    return not need


def _group_from_docproc_rows(rows, source):
    """文档处理层产出的规整行 → POGroup（仅作 PO 源候选）。"""
    from .models import POGroup, Line
    groups = {}
    for r in rows:
        name = (r.get('name') or '').strip()
        if not name:
            continue
        key = r.get('source') or '_doc'
        g = groups.setdefault(key, POGroup(key='(文档处理)', order='', source=source))
        g.lines.append(Line(raw_name=r.get('raw', name), name=name,
                            qty=float(r.get('qty') or 0), source=source))
    return list(groups.values())


def audit_package(pkg_dir, out_dir, root_dir=None, def_orders=None, preprocess=False,
                  baseline=None, accept_baseline=False,
                  mapping_file=None, accept_mapping_baseline=False,
                  mapping_baseline=None, strict_power_layout=False):
    """核对一个订单包，返回 (results, manifest_info)。

    preprocess=True 时，先用文档处理层把包内 PDF/图片/截图规整成 PO 行，
    作为 PO 源候选（标注「文档处理层规整」），聊天截图产物仅作规格补充。

    阶段 0（全 Python 迁移）：内核核对完成后统一做全局规则——
    文件基准比对（0.1）、对照表基准（0.2）、同一订单多张发票（0.3）、
    缺 PI 豁免语义（0.4）——挂到对应订单 steps['需确认']，进核对报告。
    """
    results, manifest = _audit_package_inner(
        pkg_dir, out_dir, root_dir, def_orders, preprocess,
        mapping_file=mapping_file, strict_power_layout=strict_power_layout)
    try:
        _apply_global_rules(pkg_dir, out_dir, root_dir, results, manifest,
                            baseline=baseline, accept_baseline=accept_baseline,
                            mapping_file=mapping_file,
                            accept_mapping_baseline=accept_mapping_baseline,
                            mapping_baseline=mapping_baseline)
    except Exception as e:
        manifest.setdefault('baseline', {})['error'] = '全局规则(阶段0)失败: %s' % e
    try:
        _apply_name_rules(pkg_dir, results, manifest, mapping_file=mapping_file)
    except Exception as e:
        manifest.setdefault('name_mapping', {})['error'] = '品名映射(阶段1)失败: %s' % e
    return results, manifest


def _apply_name_rules(pkg_dir, results, manifest, mapping_file=None):
    """阶段 1 品名映射规则：对照表漏材质码 / 发票品名近似匹配。

    与阶段 0 一样只挂 steps['需确认']，不改数量/金额判定，不写中间表。
    """
    from . import name_audit

    mev = manifest.get('mapping_evidence') or []
    if mapping_file:
        cur = mapping_file
    elif mev:
        cur = _evidence_path(mev[0][0], mev[0][1], pkg_dir, None, mapping_file)
    else:
        cur = ''
    if not cur or not os.path.isfile(cur):
        manifest.setdefault('name_mapping', {})['note'] = '无可用对照表，跳过品名映射规则'
        return
    p1, p2 = mapping.load_full(cur)
    if not p1 and not p2:
        manifest.setdefault('name_mapping', {})['note'] = '对照表未解析出映射行'
        return
    files = manifest.get('files') or []
    # 2.5.2：merge 路径已由 namecheck（legacy 判定链移植）覆盖的单不再走
    # name_audit 旧近似判定，避免同一单品名问题重复报。
    handled = set()
    for e in (manifest.get('merge_first') or {}).get('namecheck') or []:
        if isinstance(e, dict) and e.get('order'):
            handled.add(e['order'])
    hit = 0
    for res in results:
        order = getattr(res, 'order', '') or ''
        if not order or order in handled:
            continue
        po_path = name_audit.find_po_file(order, files, pkg_dir)
        pi_desc = ''
        for lc in (getattr(res, 'line_checks', None) or []):
            if lc.get('pi_name'):
                pi_desc = lc['pi_name']
                break
        merge_name = ''
        for lc in (getattr(res, 'line_checks', None) or []):
            if lc.get('po_name'):
                merge_name = lc['po_name']
                break
        issues, notes = name_audit.judge_order(
            order, res, po_path, pi_desc, p1, p2, merge_name=merge_name)
        for item in issues:
            _attach_soft(res, item['detail'], note=item['note'])
            hit += 1
        for note in notes:
            if note not in (getattr(res, 'notes', None) or []):
                res.notes.append(note)
    pending = sum(1 for r in results for n in (getattr(r, 'notes', None) or [])
                  if '【待甄别】' in str(n))
    manifest.setdefault('name_mapping', {}).update(
        {'file': os.path.basename(cur), 'p1': len(p1), 'p2': len(p2),
         'issues': hit, 'pending': pending})


def _evidence_path(level, fn, pkg_dir, root_dir, mapping_file):
    """按 load_for_package 的证据级别还原对照表完整路径。"""
    if level == '指定':
        return mapping_file
    if level == '包内':
        return os.path.join(pkg_dir, fn)
    if level == '公共对照表':
        return os.path.join(root_dir, '对照表', fn)
    if level == 'U8':
        return os.path.join(root_dir, fn)
    return ''


def _attach_soft(res, detail, note=None):
    """把软问题挂到订单 steps['需确认']（legacy 口径：只进需确认不进有问题）。"""
    steps = getattr(res, 'steps', None)
    if not isinstance(steps, dict):
        steps = {}
        res.steps = steps
    cur = steps.get('需确认')
    if cur is None:
        cur = {'status': '需人工复核', 'detail': ''}
        steps['需确认'] = cur
    elif cur.get('status') in (None, '', '通过'):
        cur['status'] = '需人工复核'
    cur['detail'] = (cur['detail'] + '；' if cur.get('detail') else '') + detail
    if note:
        res.notes.append(note)


def _order_result(results, order):
    for r in results:
        if getattr(r, 'order', '') and r.order == order:
            return r
    from .models import CheckResult
    r = CheckResult(order=order or '（全局）')
    r.status = '需人工复核（需确认）'
    results.append(r)
    return r


def _apply_global_rules(pkg_dir, out_dir, root_dir, results, manifest,
                        baseline=None, accept_baseline=False,
                        mapping_file=None, accept_mapping_baseline=False,
                        mapping_baseline=None):
    """阶段 0 全局规则：0.1 文件基准 / 0.2 对照表基准 / 0.3 单据重复 / 0.4 缺 PI。"""
    from . import baseline as baseline_mod

    if root_dir is None:
        root_dir = os.path.dirname(os.path.abspath(pkg_dir))

    # ---- 0.3 同一订单多张发票（与 legacy 同口径：按文件名订单号分组） ----
    pi_rows = [f for f in (manifest.get('files') or [])
               if f.get('role') == 'PI']
    dup_groups = {}
    for f in pi_rows:
        oid = _order_id(f['file'])
        if oid:
            dup_groups.setdefault(oid, []).append(f['file'])
    dup_meta = []
    for oid, names in dup_groups.items():
        if len(names) > 1:
            dup_meta.append({'order': oid, 'files': names})
    if dup_meta:
        manifest['duplicate_invoices'] = dup_meta
        for g in dup_meta:
            _attach_soft(
                _order_result(results, g['order']),
                '同一订单有多张发票（%s）；需人工复核后重测；复核位置见问题文件名处'
                % '、'.join(g['files']),
                note='【单据重复】同一订单有多张发票：%s' % '、'.join(g['files']))

    # ---- 0.1 文件基准比对 ----
    baseline_path = baseline or os.path.join(out_dir, 'audit_baseline.json')
    if os.path.abspath(out_dir) != os.path.abspath(pkg_dir):
        input_files = baseline_mod.collect_files(pkg_dir, exclude_dirs=[out_dir])
    else:
        input_files = baseline_mod.collect_files(pkg_dir)
    # 文件→订单：结果订单号出现在文件名里即归该单
    order_of = {}
    for f in input_files:
        hit = next((o for o in (getattr(r, 'order', '') for r in results)
                    if o and o in os.path.basename(f)), '')
        order_of[f] = hit
    cur_entries = [baseline_mod._file_info(pkg_dir, f, order=order_of.get(f, ''))
                   for f in input_files]
    cur_map = {e['file']: e for e in cur_entries}
    base_meta = {'path': baseline_path}
    base_data = None if accept_baseline else baseline_mod.load(baseline_path)
    if base_data is None:
        baseline_mod.save(baseline_path, cur_entries)
        base_meta.update({'created': True, 'count': len(cur_entries),
                          'note': '已建立文件基准（%d 个文件），本次不检查文件变动'
                                  % len(cur_entries)})
    else:
        findings, new_files = baseline_mod.compare(cur_map, base_data)
        base_meta.update({'created': False, 'count': len(base_data),
                          'new_files': new_files})
        note = '已与基准比对（%d 个文件）' % len(base_data)
        if new_files:
            note += '；另有 %d 个新增文件（未在基准内，不计异常）' % len(new_files)
        base_meta['note'] = note
        for f in findings:
            res = _order_result(results, f['order'])
            if f['summary'] == '文件内容被修改':
                detail = '「%s」内容已变化（%s → %s）；需人工复核后重测；复核位置见问题文件名处' % (
                    f['file'], f.get('old8', ''), f.get('new8', ''))
            else:
                detail = '「%s」已被删除；需人工复核后重测；复核位置见问题文件名处' % f['file']
            _attach_soft(res, detail, note='【文件变动】%s' % f['detail'])
    manifest['baseline'] = base_meta

    # ---- 0.2 对照表基准 ----
    mapping_base_path = mapping_baseline or os.path.join(
        os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
        'mapping.baseline.sha256')
    mev = manifest.get('mapping_evidence') or []
    if mapping_file:
        cur_mapping = mapping_file
    elif mev:
        cur_mapping = _evidence_path(mev[0][0], mev[0][1], pkg_dir, root_dir, mapping_file)
    else:
        cur_mapping = ''
    map_meta = {}
    if cur_mapping and os.path.isfile(cur_mapping):
        finding, note, sha = baseline_mod.check_mapping(
            cur_mapping, mapping_base_path, accept=accept_mapping_baseline)
        map_meta = {'file': os.path.basename(cur_mapping), 'sha256': sha[:8],
                    'note': note}
        if finding:
            manifest.setdefault('mapping_baseline', map_meta)
            _attach_soft(
                _order_result(results, '（全局）'),
                '对照表已改动，本次品名映射结论可能失效（%s → %s）；需人工复核后重测；复核位置见问题文件名处'
                % (finding.get('old8', ''), finding.get('new8', '')),
                note='【基准表被改动】%s' % finding['detail'])
        else:
            manifest.setdefault('mapping_baseline', map_meta)
    else:
        manifest.setdefault('mapping_baseline', map_meta)

    # ---- 0.4 缺 PI 豁免语义：无 PI 单是「未核对」不是异常 ----
    for r in results:
        st = getattr(r, 'status', '') or ''
        if st in ('未核对（无对应PI）', '未核对（无 PI/可核对 PO）'):
            _attach_soft(r, '缺 PI/CI 发票，数量和金额未核；请补发票或确认本单不出 PI')


def _audit_package_inner(pkg_dir, out_dir, root_dir=None, def_orders=None,
                         preprocess=False, mapping_file=None,
                         strict_power_layout=False):
    if root_dir is None:
        root_dir = os.path.dirname(os.path.abspath(pkg_dir))

    files = sorted(
        os.path.join(dp, f)
        for dp, _, fs in os.walk(pkg_dir)
        for f in fs
    )

    # 1) 角色识别
    roles = []
    by_role = {}
    for f in files:
        role, conf, ev = classify.classify_file(f)
        roles.append({'file': os.path.relpath(f, pkg_dir), 'role': role,
                      'confidence': conf, 'evidence': ev})
        by_role.setdefault(role, []).append(f)

    merge_meta = {'used': False, 'reason': '', 'merge_files': []}

    # 1b) 文档处理层（可选）：把包内 PDF/图片/截图规整成 PO 行。
    #     聊天截图（规格确认）只做规格补充，不产出参与核对的 PO 行。
    docproc_rows = []
    docproc_meta = []
    docproc_supplement = []
    if preprocess:
        try:
            from . import docproc
            doc_dir = os.path.join(out_dir, '规整文档')
            docproc_rows, docproc_meta = docproc.process_package(pkg_dir, doc_dir)
            docproc_supplement = [r for r in docproc_rows if r.get('method') == 'ocr-chat']
            docproc_rows = [r for r in docproc_rows if r.get('method') != 'ocr-chat'
                            and r.get('name') and r.get('qty')]
        except Exception as e:
            docproc_meta = [{'error': '文档处理层失败: %s' % e}]

    # 2) PO 源：业务口径改为「原始客户 PO 优先」，PO.C（业务员转写）只在原始
    #    PO 不可解析时兜底，且结果里明确标注来源，便于追溯。
    raw_files = by_role.get('PO_RAW', [])
    poc_files = by_role.get('PO_C', [])
    po_files = list(raw_files) + [f for f in poc_files if f not in raw_files]
    # 去重：同名 "- 副本" / "copy" 文件在原件存在时丢弃
    def _is_copy(fn):
        b = os.path.basename(fn)
        return ('副本' in b or 'copy' in b.lower()) and any(
            os.path.basename(x) and os.path.basename(x).replace(' - 副本', '').replace('(1)', '') == b.replace(' - 副本', '').replace('(1)', '')
            for x in po_files if x != fn)
    po_files = [f for f in po_files if not _is_copy(f)]
    # 解析循环用的是 raw_files / poc_files，必须同步去重（否则「- 副本」抢先被读）
    raw_files = [f for f in raw_files if not _is_copy(f)]
    poc_files = [f for f in poc_files if not _is_copy(f)]

    # 先探查是否存在「脏输入」：有的话本版不做硬解析，输出需预处理
    dirty = []
    for pf in po_files:
        need, reason = classify.needs_preprocessing(pf)
        if need:
            dirty.append((pf, reason))
    # 也检查 PO_RAW 里被 DROP 掉但可能存在的截图/pdf（docx 已被 DROP）
    for f in files:
        if f.lower().endswith(('.pdf', '.docx', '.doc')) and '销售沟通' not in os.path.basename(f):
            # 只有确实缺少可用列表型 PO 时才提示
            pass

    po_groups = []
    po_source_note = ''
    preprocess_notes = []
    used_poc_fallback = False
    if dirty and not any(_ok_regular(pf) for pf in po_files):
        # 所有 PO 候选都是脏输入 → 明确输出需预处理，不硬解析
        for pf, reason in dirty:
            preprocess_notes.append('%s: %s' % (os.path.relpath(pf, pkg_dir), reason))
    else:
        for pf in raw_files:  # 只用原始 PO，PO.C 留到 2b 兜底
            if not pf.lower().endswith(('.xlsx', '.xls', '.csv', '.htm', '.html')):
                continue
            need, reason = classify.needs_preprocessing(pf)
            if need:
                preprocess_notes.append('%s: %s' % (os.path.relpath(pf, pkg_dir), reason))
                continue
            kind, _ = classify.is_list_or_matrix_po(pf)
            gs = []
            # 列表型优先；失败或本身就是矩阵型则展平矩阵
            if kind != 'matrix':
                try:
                    gs = po.parse_list_po(pf)
                except Exception as e:
                    po_source_note += '列表解析失败 %s: %s; ' % (os.path.basename(pf), e)
            if not gs and kind in ('matrix', 'list', ''):
                try:
                    gs = po.parse_matrix_po(pf)
                except Exception as e:
                    po_source_note += '矩阵解析失败 %s: %s; ' % (os.path.basename(pf), e)
            for g in gs:
                g.source = os.path.relpath(pf, pkg_dir)
            po_groups.extend(gs)
            if gs:
                break

    # 2b) 若原始 PO 没解析出来，改用 PO.C 兜底（业务方向：优先原始 PO）
    if not po_groups and poc_files:
        po_source_note += '原始 PO 未能解析，改用 PO.C 转写件; '
        used_poc_fallback = True
        for pf in poc_files:
            if not pf.lower().endswith(('.xlsx', '.xls', '.csv', '.htm', '.html')):
                continue
            need, reason = classify.needs_preprocessing(pf)
            if need:
                preprocess_notes.append('%s: %s' % (os.path.relpath(pf, pkg_dir), reason))
                continue
            kind, _ = classify.is_list_or_matrix_po(pf)
            gs = []
            if kind != 'matrix':
                try:
                    gs = po.parse_list_po(pf)
                except Exception as e:
                    po_source_note += 'PO.C 列表解析失败 %s: %s; ' % (os.path.basename(pf), e)
            if not gs and kind in ('matrix', 'list', ''):
                try:
                    gs = po.parse_matrix_po(pf)
                except Exception as e:
                    po_source_note += 'PO.C 矩阵解析失败 %s: %s; ' % (os.path.basename(pf), e)
            for g in gs:
                g.source = os.path.relpath(pf, pkg_dir)
                g.is_poc_fallback = True
            po_groups.extend(gs)
            if gs:
                break

    # 2c) 文档处理层产物兜底：原始 PO 与 PO.C 都读不出，但 OCR/文本层规整出了 PO 行
    if not po_groups and docproc_rows:
        doc_groups = _group_from_docproc_rows(docproc_rows, '文档处理层规整')
        for g in doc_groups:
            g.is_docproc = True
        po_groups = doc_groups
        po_source_note += 'PO 由文档处理层规整（PDF/图片 OCR 或文本层）; '

    # 2d) 链式核对第一跳：客户PO → 二维表 → PI。
    #     三段（A 客户PO→二维表、B 二维表→PI、C 传递）各自独立出状态。
    #     缺任一环则降级出「需人工核对」并附备注/图片线索，不硬猜。
    pi_files_early = by_role.get('PI', [])
    early_invoices = []
    for pf in pi_files_early:
        if not pf.lower().endswith(('.xlsx', '.xls', '.csv')):
            continue
        try:
            _iv = pi.parse_invoice(pf)
            if _iv and (_iv.lines or _iv.total_amount):
                _iv.source = os.path.relpath(pf, pkg_dir)
                early_invoices.append(_iv)
        except Exception:
            pass
    if early_invoices:
        try:
            from . import merge_first, notes as notes_mod
            pkg_notes = notes_mod.collect(files, pkg_dir)
            # 阶段 1（2.5.2）：对照表可用时装载 p1/p2 行，启用 namecheck 判定链
            mapping_info = None
            map_ev = []
            try:
                from . import namecheck as _nc
                if mapping_file:
                    mapping_info = _nc.load_mapping_rows(mapping_file)
                    map_ev = [('指定', os.path.basename(mapping_file), 0)]
                else:
                    _ent, _ev = mapping.load_for_package(pkg_dir, root_dir)
                    for lvl, fn, cnt in _ev:
                        _p = _evidence_path(lvl, fn, pkg_dir, root_dir, None)
                        if _p and os.path.isfile(_p):
                            mapping_info = _nc.load_mapping_rows(_p)
                            map_ev = [(lvl, fn, cnt)]
                            break
            except Exception:
                mapping_info = None
            mf_results, merge_meta = merge_first.try_merge_first(
                files, early_invoices, pkg_dir, root_dir=root_dir,
                notes=pkg_notes, po_groups=po_groups,
                mapping_info=mapping_info,
                strict_power_layout=strict_power_layout)
            if mf_results:
                for r in mf_results:
                    r.price_source = 'PI'
                manifest = {
                    'package': os.path.basename(os.path.abspath(pkg_dir)),
                    'strict_power_layout': strict_power_layout,
                    'files': roles,
                    'po_source': [os.path.relpath(f, pkg_dir) for f in
                                  by_role.get('PO_RAW', []) + by_role.get('PO_C', [])],
                    'po_used_poc_fallback': used_poc_fallback,
                    'pi_source': [os.path.relpath(f, pkg_dir) for f in pi_files_early],
                    'pi_fallback': False,
                    'mapping_evidence': [{'level': a, 'file': b, 'entries': c}
                                          for a, b, c in map_ev],
                    'chain': 'A 客户PO→二维表 / B 二维表→PI / C PO→PI(传递,未单独核)',
                    'merge_first': merge_meta,
                    'notes': po_source_note,
                    'remark_notes': pkg_notes,
                }
                return mf_results, manifest
        except Exception as e:
            merge_meta = {'used': False, 'reason': '链式核对异常: %s' % e, 'merge_files': []}

    # 3) PI 源：只用正式 PI/CI；PL（装箱单）不再降级顶替，直接忽略
    pi_files = pi_files_early
    is_pl = False
    if not pi_files:
        po_source_note += '未见正式 PI/CI，PL 已忽略（不再降级核对）; '
    invoices = early_invoices  # 已在 2d 解析过，避免重复读盘

    # 4) 对照表
    if mapping_file:
        mapping_entries = mapping.load_mapping(mapping_file)
        mapping_evidence = [('指定', os.path.basename(mapping_file),
                             len(mapping_entries))] if mapping_entries else []
    else:
        mapping_entries, mapping_evidence = mapping.load_for_package(pkg_dir, root_dir)

    manifest = {
        'package': os.path.basename(os.path.abspath(pkg_dir)),
        'strict_power_layout': strict_power_layout,
        'files': roles,
        'po_source': [os.path.relpath(f, pkg_dir) for f in po_files],
        'po_used_poc_fallback': used_poc_fallback,
        'pi_source': [os.path.relpath(f, pkg_dir) for f in pi_files],
        'pi_fallback': is_pl,
        'mapping_evidence': [{'level': a, 'file': b, 'entries': c}
                             for a, b, c in mapping_evidence],
        'notes': po_source_note,
        'docproc': docproc_meta,
        'docproc_supplement_rows': len(docproc_supplement),
        'merge_first': merge_meta,
    }

    # 5) 配对：PO 组的 key(ship) == PI 的 po_no；或按顺序/订单号
    results = []
    from .models import CheckResult
    if not po_groups and invoices:
        # 整个包没有解析出可用 PO。区分两种情况：
        #  (a) 存在明确的脏输入/矩阵订货单记录 → 需预处理（文档处理层）
        #  (b) 只是没解析出来（如矩阵订货单未被识别）→ 也明确标为需预处理，
        #      但保留 PI 数量/金额供人工核对，而不是误报「PI 无对应 PO」。
        pre_notes = list(preprocess_notes)
        if not pre_notes:
            for pf in po_files:
                kind, reason = classify.is_list_or_matrix_po(pf)
                pre_notes.append('%s: %s（本版列表型解析未覆盖，需文档处理层展平）'
                                 % (os.path.relpath(pf, pkg_dir), reason or kind or '无法解析'))
            if not pre_notes:
                pre_notes.append('包内未见可解析的列表型 PO/PO.C，需人工确认或文档处理层')
        for iv in invoices:
            r = CheckResult(order=iv.order or os.path.basename(os.path.abspath(pkg_dir)))
            r.status = '需预处理（订单矩阵未展平）'
            r.price_source = 'PI(仅列示)'
            r.pi_qty = iv.total_qty
            r.inv_amount = iv.total_amount
            for n in pre_notes:
                r.notes.append(n)
            r.notes.append('PI 仅列示，待 PO 规整后再核对')
            results.append(r)
        manifest['notes'] = po_source_note
        manifest['preprocess'] = pre_notes
        return results, manifest
    if preprocess_notes and not po_groups:
        # 兜底（无 PI 时）：输出一条明确的「需预处理」结果
        r = CheckResult(order=os.path.basename(os.path.abspath(pkg_dir)))
        r.status = '需预处理（文档处理层）'
        r.price_source = '无'
        for n in preprocess_notes:
            r.notes.append(n)
        results.append(r)
        manifest['notes'] = po_source_note
        manifest['preprocess'] = preprocess_notes
        return results, manifest
    used_inv = set()
    # 多组单 PI：如 OC-047 现货订单，每张 lens sheet 一个 ORDER NO，但只有一张汇总 PI。
    # 此时把所有 PO 组合并成一组，与唯一 PI 核对总量/逐行。
    if len(po_groups) > 1 and len(invoices) == 1:
        from .models import POGroup
        merged = POGroup(key='(合并)', order=po_groups[0].order,
                         source='+'.join(g.source for g in po_groups))
        for g in po_groups:
            merged.lines.extend(g.lines)
        po_groups = [merged]

    for g in po_groups:
        inv = None
        # a) ship == po_no
        for i, iv in enumerate(invoices):
            if i in used_inv:
                continue
            if g.key and iv.po_no and str(g.key).strip() == str(iv.po_no).strip():
                inv = iv
                used_inv.add(i)
                break
        # b) 订单号匹配
        if inv is None:
            for i, iv in enumerate(invoices):
                if i in used_inv:
                    continue
                if g.order and iv.order and g.order == iv.order:
                    inv = iv
                    used_inv.add(i)
                    break
        # c) 单组单 PI 兜底
        if inv is None and len(po_groups) == 1 and len(invoices) == 1:
            inv = invoices[0]
            used_inv.add(0)

        if inv is None:
            # 无 PI：数量可核（PO vs 二维表），价格未核对（piExempt 豁免语义：
            # 无 PI 不是异常，不报价格问题，只作需确认）
            from .models import CheckResult
            r = CheckResult(order=g.order or '未命名')
            r.status = '未核对（无对应PI）'
            r.po_qty = sum(l.qty for l in g.lines)
            r.price_source = '无'
            r.notes.append('缺 PI/CI 发票，数量和金额未核；请补发票或确认本单不出 PI')
            results.append(r)
            continue

        r = checker.check_group(g, inv, mapping_entries)
        if getattr(g, 'is_docproc', False):
            src_tag = 'PO来源(文档处理层规整): %s' % g.source
        elif getattr(g, 'is_poc_fallback', False):
            src_tag = 'PO来源(业务转写PO.C，非原始PO): %s' % g.source
        else:
            src_tag = 'PO来源(原始客户PO): %s' % g.source
        if docproc_supplement:
            r.notes.append('聊天截图规格补充 %d 条（不参与数量金额核对）' % len(docproc_supplement))
        r.notes.insert(0, src_tag)
        r.notes.insert(1, 'PI来源: %s' % inv.source)
        results.append(r)

    # 剩余 PI（无 PO 对应）
    for i, iv in enumerate(invoices):
        if i in used_inv:
            continue
        from .models import CheckResult
        r = CheckResult(order=iv.order or '未命名')
        r.status = '未核对（无对应PO）'
        r.pi_qty = iv.total_qty
        r.inv_amount = iv.total_amount
        r.price_source = 'PI'
        r.notes.append('PI 无对应 PO，仅列示')
        results.append(r)

    if not results:
        # 包内既无可用 PO 也无 PI（如仅有二维表）→ 明确说明无法核对
        r = CheckResult(order=os.path.basename(os.path.abspath(pkg_dir)))
        r.status = '未核对（无 PI/可核对 PO）'
        r.price_source = '无'
        r.notes.append('包内未找到 PI/CI 发票与可解析的列表型 PO，无法核价（PL 装箱单忽略）')
        results.append(r)
    manifest['notes'] = po_source_note
    return results, manifest


def main(argv=None):
    ap = argparse.ArgumentParser(description='HKO 订单数量/金额核对（Python 版）')
    ap.add_argument('package', help='订单包目录')
    ap.add_argument('-o', '--out', default=None, help='输出目录（默认 <包>/核对结果）')
    ap.add_argument('--root', default=None, help='泛化集根目录（含 对照表/ 与 U8 表）')
    ap.add_argument('--preprocess', action='store_true',
                    help='先跑文档处理层，把 PDF/图片/截图规整成 PO 行再核对')
    ap.add_argument('--keep-intermediate', action='store_true',
                    help='保留核对中间表.xlsx（默认不输出，只交付核对报告）')
    ap.add_argument('--baseline', default=None,
                    help='文件基准 JSON 路径（默认 <输出目录>/audit_baseline.json）')
    ap.add_argument('--accept-baseline', action='store_true',
                    help='重建文件基准（确认文件改动预期后使用，同名于 legacy 开关）')
    ap.add_argument('--mapping', default=None,
                    help='品名对照表 xlsx（优先于三级自动发现，并启用对照表基准比对）')
    ap.add_argument('--accept-mapping-baseline', action='store_true',
                    help='重建对照表基准指纹（同名于 legacy 开关）')
    ap.add_argument('--mapping-baseline', default=None,
                    help='对照表基准指纹文件路径（默认 app/mapping.baseline.sha256，与 legacy 共用）')
    ap.add_argument('--strict-power-layout', action='store_true',
                    help='审计所有光度表头符号/顺序（对应 legacy -StrictPowerLayout）')
    args = ap.parse_args(argv)
    pkg = os.path.abspath(args.package)
    out = os.path.abspath(args.out or os.path.join(pkg, '核对结果'))
    root = os.path.abspath(args.root) if args.root else os.path.dirname(pkg)

    results, manifest = audit_package(pkg, out, root, preprocess=args.preprocess,
                                       baseline=args.baseline,
                                       accept_baseline=args.accept_baseline,
                                       mapping_file=os.path.abspath(args.mapping)
                                       if args.mapping else None,
                                       accept_mapping_baseline=args.accept_mapping_baseline,
                                       mapping_baseline=os.path.abspath(args.mapping_baseline)
                                       if args.mapping_baseline else None,
                                       strict_power_layout=args.strict_power_layout)
    j = report.write_json({'manifest': manifest, 'results': [r.__dict__ for r in results]}, out)
    # 交付只出核对报告（与 legacy 同格式，6 列单页）；中间表默认不输出。
    rep = report.write_audit_report(results, out, manifest)
    print('JSON: ' + j)
    print('核对报告: ' + rep)
    if args.keep_intermediate:
        x = report.write_merge_style(results, out, manifest)
        print('中间表: ' + x)
    print('订单数: %d' % len(results))
    for r in results:
        print('  %s: %s (PO %s / PI %s, 差 %s)' % (
            r.order, r.status, r.po_qty, r.pi_qty, r.qty_diff))
    return 0


if __name__ == '__main__':
    sys.exit(main())
