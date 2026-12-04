# -*- coding: utf-8 -*-
"""文档处理层：把脏输入（PDF/图片/docx 截图）转成规整 PO 行。

设计原则（见 references/document-processing.md）：
  1. PDF 文本层优先（PyMuPDF get_text），没有文本层才 OCR；
  2. OCR 用 RapidOCR（ONNXRuntime CPU，随包零 pip）；
  3. OCR 返回带坐标文本框，按 y 聚类成行、按 x 排序，还原表格行结构；
  4. 从行里抽「品名 + 光度 + 数量」，套用现有品名/光度规则；
  5. 聊天截图（销售沟通/规格确认）标记为 [规格补充]，不产出 PO 行。

对外接口：
    process_file(path, is_chat=False) -> (rows, meta)
        rows: [{name, qty, power, raw, box, source, method, confidence}]
    write_regular(rows, out_dir, order='') -> (csv_path, json_path)
"""
import os
import re
import json
import csv

# OCR / PDF 依赖通过 _bootstrap_path 已加入 sys.path；这里做惰性导入，
# 让不装 OCR 依赖时核对主流程仍可用（只有真正处理 PDF/图片才需要）。
_engine = None
_pdfmod = None


def _get_engine():
    global _engine
    if _engine is None:
        from rapidocr_onnxruntime import RapidOCR
        _engine = RapidOCR()
    return _engine


def _get_pdfmod():
    global _pdfmod
    if _pdfmod is None:
        try:
            import pymupdf as fitz
        except ImportError:
            import fitz  # 兼容旧名
        _pdfmod = fitz
    return _pdfmod


# ---------- 文本行 → PO 行 ----------

_NUM_RE = re.compile(r'^[+-]?\d{1,6}(?:\.\d+)?$')
# 光度 token：+02.00 / -03.25 / 70+02.00+01.25 / +01.25+02.00
_POWER_RE = re.compile(r'[+-]\d{2}\.\d{2}')
_DIA_RE = re.compile(r'\b(55|60|65|70|75|72|78)\s*mm\b', re.I)

# 明显不是 PO 明细的噪声行（聊天/抬头/条款）
_CHAT_HINTS = ('你好', '确认', '吗？', '吗?', '做几代', '发货', '发票',
               'OK', '好的', '嗯', '收到', '回复', '转发', '发送', '邮箱',
               'terms and conditions', 'purchase order is an offer')

# 表头/抬头噪声行（不是 PO 明细）
_LABEL_WORDS = {'order', 'order:', 'ordered', 'dated:', 'date', 'reference',
                'pieces', 'product', 'description', 'total', 'qty', 'quantity',
                'customer', 'supplier', 'address', 'po', 'invoice', 'no.',
                'allquantitiesareinpieces', 'item', 'code', 'sku', 'upc'}
# 产品信号：折射率(1.56/1.74)、常见系列/膜层关键词
_PRODUCT_RE = re.compile(r'\b\d\.\d{1,2}\b', re.I)
_PRODUCT_WORDS = ('sph', 'fsv', 'sv', 'hmc', 'uv', 'uc', 'hc', 'sh-ht', 'base',
                  'executive', 'sunfilter', 'photo', 'progressive', 'bifocal',
                  'aspheric', 'coating', 'add', 'digit', '浓', '球面', '非球面',
                  '基片', '旋涂', '模', 'un', 'unc', 'hct', 'pc', 'view')


def _looks_like_chat(texts):
    joined = ' '.join(texts)
    hits = sum(1 for h in _CHAT_HINTS if h.lower() in joined.lower())
    return hits >= 2


def _cluster_rows(ocr_result, y_tol=8):
    """RapidOCR 结果 → 行：按文本框中心 y 聚类，行内按 x 排序。

    ocr_result: [(box, text, conf), ...], box=[[x,y],...4]
    返回 [[{text, conf, x, y, box}, ...], ...]（按 y 排序）
    """
    items = []
    for box, text, conf in (ocr_result or []):
        xs = [p[0] for p in box]
        ys = [p[1] for p in box]
        items.append({'text': text, 'conf': float(conf),
                      'x': min(xs), 'y': sum(ys) / len(ys), 'box': box})
    items.sort(key=lambda d: d['y'])
    rows = []
    for it in items:
        placed = False
        for r in rows:
            if abs(r[0]['y'] - it['y']) <= y_tol:
                r.append(it)
                placed = True
                break
        if not placed:
            rows.append([it])
    for r in rows:
        r.sort(key=lambda d: d['x'])
    return rows


def _parse_row(cells):
    """一行 OCR 单元格 → 一条 PO 行（或 None）。

    常见形态：
      [数量, 品名..., 光度/描述...]  如 OPT-102: [8, '1.56Executive', '70+02.00+01.25B']
      [品名, 数量]                   如 'SV 1.74 SUNFILTER GRAY UNC 75mm', 8.5, 30
    """
    texts = [c['text'].strip() for c in cells if c['text'].strip()]
    if not texts:
        return None
    conf = sum(c['conf'] for c in cells) / len(cells)
    box = cells[0]['box']

    # 光度串（可能跨多个单元格）
    joined = ' '.join(texts)
    powers = _POWER_RE.findall(joined)
    power = ' '.join(powers)

    # 数量候选：纯数字单元格；排除光度里的数字（带 +/-/小数点）
    qty_cells = [t for t in texts if _NUM_RE.match(t)]
    # 数量：优先第一个纯数字格（通常行首是 qty）
    qty = 0.0
    for t in qty_cells:
        try:
            qty = float(t)
            break
        except ValueError:
            continue
    dia = _DIA_RE.search(joined)
    # 品名 = 去掉数量与纯光度单元格后的文本
    name_parts = []
    for t in texts:
        if _NUM_RE.match(t):
            continue
        if re.fullmatch(r'[+-]?\d{2}\.\d{2}[BRL]?', t):
            continue
        name_parts.append(t)
    name = ' '.join(name_parts).strip()
    if not name or len(name) < 3:
        return None
    if _looks_like_chat(texts):
        return None
    # 表头/抬头噪声：名字是标签词，或没有数量，跳过。
    # （产品信号用于置信度标注，不硬过滤，避免误杀产品代码行如 CR D70-1740 SILKEN）
    name_norm = name.lower().replace(' ', '').replace(':', '')
    if name_norm in _LABEL_WORDS:
        return None
    if qty <= 0:
        return None
    has_product_signal = bool(_PRODUCT_RE.search(name) or
                              any(w in name.lower() for w in _PRODUCT_WORDS) or
                              power)
    # 低置信度行（没有产品信号且文本很短）通常是表头/地址，跳过
    if not has_product_signal and len(name) < 8:
        return None
    return {'name': name, 'qty': qty, 'power': power,
            'raw': joined, 'box': box, 'confidence': round(conf, 3),
            'product_signal': has_product_signal}


def rows_from_ocr(ocr_result, is_chat=False):
    rows = _cluster_rows(ocr_result)
    out = []
    for cells in rows:
        r = _parse_row(cells)
        if r:
            r['method'] = 'ocr-chat' if is_chat else 'ocr'
            out.append(r)
    return out


def rows_from_native_text(text):
    """PDF 文本层：按行拆，套同一解析规则（无坐标，box=None）。"""
    out = []
    for ln in text.splitlines():
        parts = [p for p in ln.split() if p]
        if not parts:
            continue
        cells = [{'text': p, 'conf': 1.0, 'x': i, 'y': 0, 'box': None}
                 for i, p in enumerate(parts)]
        r = _parse_row(cells)
        if r:
            r['method'] = 'native-text'
            out.append(r)
    return out


# ---------- 文件级处理 ----------

def process_pdf(path, is_chat=False):
    fitz = _get_pdfmod()
    doc = fitz.open(path)
    all_rows, meta = [], {'file': os.path.basename(path), 'pages': len(doc), 'methods': []}
    for page in doc:
        txt = (page.get_text() or '').strip()
        if txt:
            rows = rows_from_native_text(txt)
            meta['methods'].append('native-text')
        else:
            pix = page.get_pixmap(matrix=fitz.Matrix(2.0, 2.0))
            arr = _to_numpy(pix)
            res, _ = _get_engine()(arr)
            rows = rows_from_ocr(res, is_chat=is_chat)
            meta['methods'].append('ocr')
        all_rows.extend(rows)
    doc.close()
    for r in all_rows:
        r['source'] = os.path.basename(path)
    return all_rows, meta


def _to_numpy(pix):
    import numpy as np
    from PIL import Image
    from io import BytesIO
    return np.array(Image.open(BytesIO(pix.tobytes('png'))).convert('RGB'))


def process_image(path, is_chat=False):
    res, _ = _get_engine()(path)
    rows = rows_from_ocr(res, is_chat=is_chat)
    for r in rows:
        r['source'] = os.path.basename(path)
    return rows, {'file': os.path.basename(path), 'methods': ['ocr']}


def process_docx_images(path, is_chat=True):
    """docx 内嵌图片：绝大多数是聊天截图，默认按规格补充处理。"""
    import zipfile
    rows = []
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if not name.startswith('word/media/'):
                continue
            if os.path.splitext(name)[1].lower() not in ('.png', '.jpg', '.jpeg', '.bmp'):
                continue
            import tempfile
            with tempfile.NamedTemporaryFile(suffix=os.path.splitext(name)[1], delete=False) as tf:
                tf.write(z.read(name))
                tmp = tf.name
            try:
                r, _ = process_image(tmp, is_chat=is_chat)
                rows.extend(r)
            finally:
                os.unlink(tmp)
    for r in rows:
        r['source'] = os.path.basename(path)
    return rows, {'file': os.path.basename(path), 'methods': ['ocr-chat']}


def process_file(path, is_chat=None):
    """统一入口：按扩展名分派。is_chat=None 时自动判断（文件名含'沟通/聊天'）。"""
    if is_chat is None:
        is_chat = any(k in os.path.basename(path) for k in ('沟通', '聊天', 'chat'))
    low = path.lower()
    if low.endswith('.pdf'):
        return process_pdf(path, is_chat)
    if low.endswith(('.png', '.jpg', '.jpeg', '.bmp')):
        return process_image(path, is_chat)
    if low.endswith(('.docx', '.doc')):
        return process_docx_images(path, is_chat=True)
    return [], {'file': os.path.basename(path), 'methods': [], 'skipped': 'unsupported'}


# ---------- 输出 ----------

FIELDS = ['name', 'qty', 'power', 'source', 'method', 'confidence', 'raw']


def write_regular(rows, out_dir, order=''):
    os.makedirs(out_dir, exist_ok=True)
    csv_path = os.path.join(out_dir, '规整PO.csv')
    json_path = os.path.join(out_dir, '规整PO.json')
    with open(csv_path, 'w', encoding='utf-8-sig', newline='') as f:
        w = csv.DictWriter(f, fieldnames=FIELDS, extrasaction='ignore')
        w.writeheader()
        for r in rows:
            w.writerow({k: r.get(k, '') for k in FIELDS})
    with open(json_path, 'w', encoding='utf-8') as f:
        json.dump({'order': order, 'rows': rows}, f, ensure_ascii=False, indent=2)
    return csv_path, json_path


def process_package(pkg_dir, out_dir, only_chat=False):
    """扫描整包，处理所有 PDF/图片/docx；返回 (所有行, 元数据列表)。"""
    os.makedirs(out_dir, exist_ok=True)
    all_rows, metas = [], []
    for dp, _, fs in os.walk(pkg_dir):
        for fn in sorted(fs):
            p = os.path.join(dp, fn)
            if p.lower().endswith(('.pdf', '.png', '.jpg', '.jpeg', '.bmp', '.docx')):
                if only_chat and not any(k in fn for k in ('沟通', '聊天', 'chat')):
                    continue
                try:
                    rows, meta = process_file(p)
                    all_rows.extend(rows)
                    metas.append(meta)
                except Exception as e:
                    metas.append({'file': fn, 'error': str(e)})
    write_regular(all_rows, out_dir)
    return all_rows, metas
