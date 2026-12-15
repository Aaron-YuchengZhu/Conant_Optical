# -*- coding: utf-8 -*-
"""文件基准与对照表基准（迁移阶段 0.1 / 0.2，对齐 legacy audit.ps1 L2495–2574）。

口径与 legacy 完全一致：
  - 首次运行建立基准（逐文件 SHA256），此后每次运行比对；
  - 文件被删除 / 内容被修改 → 需确认 finding（带文件名与 8 位前后哈希）；
  - 新增文件多为业务新下的单，不算异常：只进 notes，不进 steps/问题清单；
  - --accept-baseline 显式重建基准，重建后本次不检查文件变动；
  - 对照表基准：换对照表文件名即跳过比对（避免跨客户误报），
    --accept-mapping-baseline 重建。

finding 结构（供 main 挂到订单 steps['需确认']）：
  {'order': str, 'type': '文件变动'/'基准表被改动',
   'summary': str, 'detail': str, 'file': str}
"""
import hashlib
import json
import os
import time

BASELINE_VERSION = 1


def sha256_of(path):
    h = hashlib.sha256()
    try:
        with open(path, 'rb') as f:
            for chunk in iter(lambda: f.read(1 << 20), b''):
                h.update(chunk)
        return h.hexdigest().upper()
    except Exception:
        return ''


def _file_info(root, path, order='', role=''):
    """基准条目：相对路径 + 订单 + 角色 + SHA256 + 大小 + 修改时间。"""
    rel = os.path.relpath(path, root).replace('\\', '/')
    try:
        st = os.stat(path)
        modified = time.strftime('%Y-%m-%d %H:%M:%S', time.localtime(st.st_mtime))
        size = st.st_size
    except OSError:
        modified, size = '', 0
    return {'file': rel, 'order': order, 'role': role,
            'sha256': sha256_of(path), 'size': size, 'modified': modified}


def save(path, entries):
    """写基准 JSON（结构与 legacy audit_baseline.json 一致，可互换读取）。"""
    d = os.path.dirname(os.path.abspath(path))
    os.makedirs(d, exist_ok=True)
    data = {
        'GeneratedAt': time.strftime('%Y-%m-%d %H:%M:%S'),
        'BaselineVersion': BASELINE_VERSION,
        'Files': entries,
    }
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    return path


def load(path):
    """读基准 → {file: entry}；不存在/损坏返回 None。"""
    if not os.path.isfile(path):
        return None
    try:
        with open(path, encoding='utf-8') as f:
            data = json.load(f)
        files = data.get('Files') or []
        if not isinstance(files, list):
            return None
        return {e['file']: e for e in files if isinstance(e, dict) and e.get('file')}
    except Exception:
        return None


def compare(current, base):
    """比对新旧两份 {file: entry}。

    返回 (findings, new_files)：
      findings: 删除/修改 → 需确认（带前后 8 位哈希）；
      new_files: 新增文件列表（不产生 issue，只进 notes）。
    """
    findings, new_files = [], []
    for name, b in base.items():
        c = current.get(name)
        if c is None:
            findings.append({
                'order': (b.get('order') or ''), 'type': '文件变动',
                'summary': '文件被删除',
                'detail': '上次运行存在的文件「%s」本次已不存在' % name,
                'file': name,
            })
        elif (b.get('sha256') or '') != (c.get('sha256') or ''):
            old = (b.get('sha256') or '')[:8]
            new = (c.get('sha256') or '')[:8]
            findings.append({
                'order': (c.get('order') or b.get('order') or ''),
                'type': '文件变动', 'summary': '文件内容被修改',
                'detail': '「%s」内容已变化（%s → %s）' % (name, old, new),
                'file': name, 'old8': old, 'new8': new,
            })
    for name in current:
        if name not in base:
            new_files.append(name)
    return findings, new_files


# ---------- 0.2 对照表基准 ----------

def _mapping_base_lines(baseline_path):
    if not os.path.isfile(baseline_path):
        return None
    with open(baseline_path, encoding='utf-8') as f:
        return [ln.rstrip('\r\n') for ln in f if ln.strip()]


def check_mapping(mapping_path, baseline_path, accept=False):
    """对照表基准检查（整流程：建/比/跳过）。

    返回 (finding|None, note, sha)：
      finding 仅在「同一份对照表且 SHA256 变化」时给出；
      换对照表文件名 → 不出 issue，note 记「已跳过比对」；
      基准不存在或 accept=True → 重建，note 记「已记录」。
    """
    if not mapping_path or not os.path.isfile(mapping_path):
        return None, '', ''
    cur_sha = sha256_of(mapping_path)
    cur_file = os.path.basename(mapping_path)
    lines = _mapping_base_lines(baseline_path)
    if lines is None or accept:
        d = os.path.dirname(os.path.abspath(baseline_path))
        os.makedirs(d, exist_ok=True)
        with open(baseline_path, 'w', encoding='utf-8') as f:
            f.write('SHA256=%s\nMappingFile=%s\nGeneratedAt=%s\n'
                    % (cur_sha, cur_file, time.strftime('%Y-%m-%d %H:%M:%S')))
        return None, '已记录对照表基准指纹', cur_sha
    old = ''
    old_file = ''
    for ln in lines:
        if ln.startswith('SHA256='):
            old = ln.split('=', 1)[1].strip()
        elif ln.startswith('MappingFile='):
            old_file = ln.split('=', 1)[1].strip()
    if old_file and old_file != cur_file:
        # 基准只对同一份对照表有效；换了对照表（不同客户/批次）不误报
        note = ('对照表基准记录的是《%s》，本次使用《%s》，已跳过对照表变动比对'
                % (old_file, cur_file))
        return None, note, cur_sha
    if old and old != cur_sha:
        finding = {
            'order': '（全局）', 'type': '基准表被改动',
            'summary': '对照表内容被修改',
            'detail': '对照表 SHA256 由 %s 变为 %s，本次品名映射结论可能失效'
                      % (old[:8], cur_sha[:8]),
            'file': cur_file, 'old8': old[:8], 'new8': cur_sha[:8],
        }
        return finding, '', cur_sha
    return None, '', cur_sha


def collect_files(pkg_dir, exclude_dirs=()):
    """包内全部文件的绝对路径（排除输出目录等子树）。"""
    exclude_abs = [os.path.abspath(d) for d in exclude_dirs if d]
    out = []
    for dp, _dn, fns in os.walk(pkg_dir):
        if any(os.path.abspath(dp).startswith(x + os.sep) or os.path.abspath(dp) == x
               for x in exclude_abs):
            continue
        for fn in fns:
            out.append(os.path.join(dp, fn))
    return sorted(out)


def build_and_store(pkg_dir, files, order_of=None, baseline_path=None):
    """首次建基准（与 legacy 首跑口径一致：本次不检查文件变动）。"""
    order_of = order_of or {}
    entries = [_file_info(pkg_dir, f, order=order_of.get(f, ''),
                           role=os.path.basename(f)) for f in files]
    save(baseline_path, entries)
    return entries
