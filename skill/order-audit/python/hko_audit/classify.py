"""文件角色识别：内容签名优先、文件名加权。

返回每个文件的 (角色, 置信度, 证据)，供「文件识别清单」展示。
角色：PO_C / PO_RAW / PI / PL / MERGE / MAPPING / DROP
"""
import os
from .excel import read_sheets, cell_text


SIG_MERGE = ['有度片任务单', '订单编号', '直径', '数量']
SIG_PI = ['description', 'quantity', 'unit price', 'total amount']
SIG_RAW_PO = ['shipment', 'item description', 'quantity', 'supplier site']
SIG_MAPPING = ['客户来单品名', '发票品名']
SIG_PL = ['packing list', '唛头']


def _joined_text(path, max_rows=20):
    parts = []
    try:
        sheets = read_sheets(path, max_rows=max_rows)
        for rows in sheets.values():
            for row in rows:
                parts.extend(cell_text(v) for v in row if v is not None)
    except Exception:
        pass
    return ' '.join(parts)[:8000].lower()


def is_list_or_matrix_po(path):
    """文件是否含可直接读取的 PO 数据：规整列表 sheet 或可展平矩阵。

    本版据此判定「有现成 PO 可读」，即使同一文件里夹着矩阵/建议表等脏 sheet
    （如 HLIN-287 的 ORDER SUMMARY + NEW STOCK MATRIX），也不整包判需预处理。
    返回 (kind, reason)，kind 为 'list' / 'matrix' / ''。
    """
    from .po import has_list_sheet
    ext = os.path.splitext(path)[1].lower()
    if ext not in ('.xls', '.xlsx', '.xlsm', '.csv'):
        return '', ''
    # 网页另存即使扩展名对也读不了
    try:
        with open(path, 'rb') as f:
            head = f.read(200).lower()
        if b'<html' in head or b'<!doctype' in head:
            return '', '网页另存（HTML 伪装成 .xls）'
    except Exception:
        pass
    if has_list_sheet(path):
        return 'list', '含「品名列+数量列」的规整列表 sheet'
    text = _joined_text(path, max_rows=30)
    compact = text.replace(' ', '').replace('\xa0', '')
    if ('cyl(-)' in compact or 'allinpiece' in compact
            or ('orderno:' in compact and 'branch:' in compact)):
        return 'matrix', 'IN PIECE 矩阵型现货订单（可展平÷2）'
    return '', ''


def needs_preprocessing(path):
    """判断一个 PO 候选文件是否属于「脏输入」，需文档处理层先转换。

    返回 (bool, reason)。命中任一即认为本版核对层无法直接读。
    注意：矩阵型订单已由 parse_matrix_po 展平，不再判为需预处理。
    """
    ext = os.path.splitext(path)[1].lower()
    if ext in ('.pdf', '.docx', '.doc'):
        return True, 'PDF/Word 文档（可能为微信截图），需 OCR/表格抽取'
    if ext not in ('.xls', '.xlsx', '.xlsm', '.csv'):
        return False, ''
    kind, reason = is_list_or_matrix_po(path)
    if kind:
        return False, ''
    try:
        with open(path, 'rb') as f:
            head = f.read(200).lower()
        if b'<html' in head or b'<!doctype' in head:
            return True, '网页另存（HTML 伪装成 .xls），需 HTML 表格解析'
    except Exception:
        pass
    text = _joined_text(path, max_rows=30)
    if 'proposal' in text and ('stock' in text or 'rotura' in text) and 'description' in text:
        return True, '库存建议/补货表（非规整 PO），需筛选有效行'
    return False, ''


def classify_file(path):
    """判一个文件的角色，返回 (role, confidence, evidence)。"""
    name = os.path.basename(path)
    low = name.lower()
    ext = os.path.splitext(low)[1]
    text = _joined_text(path) if ext in ('.xls', '.xlsx', '.xlsm', '.csv') else ''

    # 文件类型白名单：这些不读内容
    if '~$' in name or low.endswith(('.pdf', '.docx', '.png', '.jpg', '.jpeg')):
        return 'DROP', 0.99, '非结构化/附属文件'
    if low.endswith('.xls') and ('.files' in low or low.startswith('del')):
        return 'DROP', 0.95, '网页附表/规则文件'
    # DPL / PL 前缀是装箱单/送货单，即使含列表 sheet 也不是 PO
    if low.startswith('dpl') or low.startswith('pl '):
        return 'PL', 0.9, '文件名 DPL/PL 前缀（装箱/送货单）'

    # 内容签名
    if '有度片任务单' in text and '订单编号' in text:
        return 'MERGE', 0.99, '含「有度片任务单/订单编号」'
    if all(s in text for s in SIG_PI):
        return 'PI', 0.97, '含 Description/Quantity/Unit Price/Total Amount'
    if '客户来单品名' in text and '发票品名' in text:
        return 'MAPPING', 0.97, '含「客户来单品名/发票品名」'
    # 通用：含「品名列 + 数量列」的规整 sheet。业务口径以「原始客户 PO」为核对源，
    # 只有文件名明确带转写痕迹（整理/转格式/导单/Stock Lens order/合并整理）才算 PO.C；
    # 其余（Pedido / 订单 / 原始 PO 等）算原始 PO_RAW，优先参与核对。
    from .po import has_list_sheet
    if has_list_sheet(path):
        poc_markers = ('整理', '转格式', '导单', '合并整理', 'stock lens order')
        if any(k in low for k in poc_markers):
            return 'PO_C', 0.82, '含规整列表 sheet + 文件名转写痕迹'
        # 对照表虽含「品名+数量」列，但不是 PO（如「美国PL 对照.xlsx」）
        if any(k in low for k in ('对照', '对应', 'mapping')):
            return 'MAPPING', 0.80, '含列表 sheet 但文件名含「对照/对应」'
        return 'PO_RAW', 0.82, '含规整列表 sheet（疑似原始客户 PO）'
    if 'shipment' in text and 'item description' in text:
        # 列表型原始 PO 或整理后 PO.C，按文件名区分
        if any(k in low for k in ('整理', '转格式', '导单', '订单', '合并整理')):
            return 'PO_C', 0.90, '列表型+文件名含「整理」'
        return 'PO_RAW', 0.85, '列表型原始 PO（Shipment/Item Description）'

    # 文件名兜底
    if '合并二维表' in name or '二维表' in name:
        return 'MERGE', 0.85, '文件名含「二维表」'
    if '对照' in name or '对应' in name:
        return 'MAPPING', 0.80, '文件名含「对照/对应」'
    if '订单整理' in name or '整理' in name:
        return 'PO_C', 0.75, '文件名含「整理」'
    if 'pi' in low or 'invoice' in low:
        return 'PI', 0.80, '文件名含 PI/Invoice'
    if 'po' in low or 'order' in low or 'pedido' in low:
        return 'PO_RAW', 0.70, '文件名含 PO/Order/Pedido'
    if 'pl' in low or 'packing' in low:
        return 'PL', 0.60, '文件名含 PL/Packing'

    return 'DROP', 0.50, '未命中任何签名'
