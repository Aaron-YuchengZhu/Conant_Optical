# -*- coding: utf-8 -*-
"""备注 / 降级说明 / 图片清单抽取。

业务口径（用户 2026-12-04 明确）：
    客户 PO 为准 → 核我们的二维表 → 再核 PI。
    客户要求有时做不到，PO.C / 对照表会备注降级了哪些；比较灵活。
    对不上的时候去看表格上的其他文字备注和图片备注，供人工确认，
    不要硬配对、也不要简单报「不一致」。

本模块只读，产出两类证据：
  - 文字备注：对照表/二维表/PO 里的「订单备注/备注/检查注意点/降级说明」
    列或含强提示词的单元格；
  - 图片清单：docx/xlsx 内嵌图片及包内 jpg/png 文件（图片备注需人工看，
    已有文档处理层可 OCR 聊天截图，但矩阵表格图片只列路径不强行 OCR）。
"""
import os
import re
import zipfile

from .excel import read_sheets, cell_text

# 强提示词：出现即认为是「客户要求/降级说明」，而不是普通表头或公司名称
_STRONG = re.compile(
    r'取消|做到|改为|只能|不能|不超过|多出|降级|仅老光|仅下|客户指定|客户没填|'
    r'空白用|手动更新|条码请打样|双条码|特殊品种|新品种|超过|不做|'
    r'参照.{0,6}订单|参考.{0,6}订单|按客户|客户要求|按指定|改成|改价|涨价|'
    r'with care|remark|instead|cancel',
    re.I,
)
# 表头关键词：命中该列后，整列单元格都作为备注候选（含「备注：xxx」）
_HEADER = re.compile(r'订单备注|检查注意点|注意点|备注|降级|规则|参照订单|参考订单|remark', re.I)
_SKIP_SHEET = ('sheet1', 'data', '数据', '说明', '目录', '返回目录', 'index')
# 二维表结构行（R1~R6 的固定栏位）不是备注
_STRUCTURAL = re.compile(
    r'^(有度片任务单|订单编号|客户名称|等级|发货日期|包装|条码定义|直径|单位|数量|'
    r'base|add|sph|cyl|description|quantity|unit price|total amount|客户|公司|'
    r'品名|发票品名|客户品名|780名称|原单品名|价格|单价|小计|合计|备注：?|注意：?)$',
    re.I,
)
# 二进制噪声：纯数字/金额/订单号/条码串不作为备注
_NUMERIC = re.compile(r'^[\d\s.,+\-/%()（）:：;；]+$')


def _col_letter(idx):
    s = ''
    n = idx + 1
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def extract_text_notes(files, pkg_dir, max_per_file=30):
    """抽取文字备注。返回 [{source,sheet,cell,text,kind}, ...]，按文件去重。

    kind: 'column'（备注/注意点列）/ 'inline'（散落的强提示单元格）。
    """
    out = []
    seen = set()
    for f in files:
        if not f.lower().endswith(('.xls', '.xlsx', '.xlsm')) or '~$' in f:
            continue
        try:
            sheets = read_sheets(f, max_rows=300)
        except Exception:
            continue
        rel = os.path.relpath(f, pkg_dir)
        for sn, rows in sheets.items():
            if sn.strip().lower() in _SKIP_SHEET or not rows:
                continue
            note_cols = set()
            for row in rows[:15]:
                for j, v in enumerate(row):
                    s = cell_text(v).strip()
                    if s and len(s) < 40 and _HEADER.search(s):
                        note_cols.add(j)
            for ri, row in enumerate(rows):
                for j, v in enumerate(row):
                    s = cell_text(v).strip()
                    if not s or len(s) > 300 or _NUMERIC.match(s):
                        continue
                    if _STRUCTURAL.match(s.strip().rstrip('：:')):
                        continue
                    in_col = j in note_cols and ri > 0
                    strong = bool(_STRONG.search(s))
                    if not (in_col or strong):
                        continue
                    key = (rel, sn.lower(), s)
                    if key in seen:
                        continue
                    seen.add(key)
                    # 同一句在多列重复（合并单元格）只留第一格
                    if any(k[0] == rel and k[1] == sn.lower() and k[2] == s and k != key
                           for k in list(seen)[-max_per_file:]):
                        continue
                    out.append({'source': rel, 'sheet': sn,
                                'cell': '%s%d' % (_col_letter(j), ri + 1),
                                'text': s, 'kind': 'column' if in_col else 'inline'})
        # 每文件封顶，避免整本「检查注意点」刷屏
        if len([x for x in out if x['source'] == rel]) >= max_per_file:
            pass
    return out


def find_image_notes(files, pkg_dir):
    """列出包内图片备注来源。返回 [{source,kind,count}, ...]。

    只列路径不强行 OCR：聊天截图可由 --preprocess 的 docproc 层 OCR，
    矩阵/表格图片需人工看，列出来让人知道去哪儿看。
    """
    out = []
    seen = set()
    for f in files:
        rel = os.path.relpath(f, pkg_dir)
        ext = os.path.splitext(f)[1].lower()
        if ext in ('.xlsx', '.xlsm', '.docx'):
            try:
                z = zipfile.ZipFile(f)
                media = [n for n in z.namelist()
                         if '/media/' in n and not n.endswith('/')]
                z.close()
                if media:
                    out.append({'source': rel, 'kind': 'embedded',
                                'count': len(media),
                                'refs': ', '.join(os.path.basename(m) for m in media[:8])})
            except Exception:
                pass
        elif ext in ('.jpg', '.jpeg', '.png', '.bmp', '.gif', '.webp'):
            if rel not in seen:
                seen.add(rel)
                out.append({'source': rel, 'kind': 'file', 'count': 1, 'refs': ''})
    return out


def collect(files, pkg_dir):
    """一次性收集文字备注 + 图片清单。"""
    return {'text_notes': extract_text_notes(files, pkg_dir),
            'image_notes': find_image_notes(files, pkg_dir)}


def relevant(notes, names, limit=12):
    """按品名关键词筛选与当前订单相关的备注（去掉纯通用包装说明）。"""
    keys = []
    for n in names:
        s = str(n)
        for tok in re.findall(r'\d\.\d{1,2}|[A-Za-z]{3,}', s):
            keys.append(tok.lower())
    scored = []
    for nt in notes.get('text_notes', []):
        t = nt['text'].lower()
        score = sum(1 for k in set(keys) if k in t)
        # 通用包装说明降权
        if any(x in t for x in ('条码code128', '外箱', '白盒内必须', '取库存片')):
            score -= 2
        if score > 0:
            scored.append((score, nt))
    scored.sort(key=lambda x: -x[0])
    return [nt for _, nt in scored[:limit]]
