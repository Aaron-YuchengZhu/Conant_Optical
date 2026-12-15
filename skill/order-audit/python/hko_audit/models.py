"""统一中间模型：所有来源最终归约成这些结构，核对只在此模型上做。"""
from dataclasses import dataclass, field
from typing import Optional


@dataclass
class Line:
    """一行商品明细。"""

    raw_name: str            # 原始品名描述（PO/PI 各自原文）
    name: str                # 归一化品名（去光度/左右眼后）
    name_key: str = ''       # 去光度后的匹配主键（norm）
    qty: float = 0.0         # 数量（片）
    unit_price: Optional[float] = None
    amount: Optional[float] = None
    power: str = ''          # 光度/直径等修饰（用于人看，不参与分组）
    side: str = ''           # L / R
    source: str = ''         # 来源文件/行号，便于追溯
    extra: dict = field(default_factory=dict)


@dataclass
class Invoice:
    """一张 PI / CI（PL 装箱单不再作为核对源）。"""

    order: str
    po_no: str
    lines: list = field(default_factory=list)  # Line[]
    total_qty: Optional[float] = None
    total_amount: Optional[float] = None
    currency: str = 'USD'
    source: str = ''
    is_pl_fallback: bool = False
    adjustments: list = field(default_factory=list)  # 调整项 [(名称, 金额)]：运费/折扣/杂费，无数量
    sheet_name: str = ''       # 明细 sheet 名（品名证据定位用）
    desc_col_letter: str = ''  # 品名列字母（A13 这类定位）


@dataclass
class POGroup:
    """按 Shipment / PO 号拆出的一组 PO 明细。"""

    key: str                 # Shipment 号或 PO 号
    order: str = ''          # 订单号（如 EU-1076）
    ship_to: str = ''
    lines: list = field(default_factory=list)  # Line[]（按品名聚合后）
    source: str = ''
    is_poc_fallback: bool = False  # True=来自业务员转写 PO.C，非原始客户 PO


@dataclass
class Mapping:
    """品名对照表：一个客户名下的 品名 -> (发票品名, 单价, 780品名)。"""

    customer: str
    entries: dict = field(default_factory=dict)  # norm(po_name) -> dict
    source: str = ''


@dataclass
class MergeSheet:
    """二维表（只读，用于数量交叉校验）。"""

    order: str
    sheets: list = field(default_factory=list)  # 每个 sheet 的 {name, qty, unit, ...}
    total_qty: Optional[float] = None
    source: str = ''


@dataclass
class CheckResult:
    """核对结果（供报告输出）。"""

    order: str
    status: str = ''         # OK / 数量不一致 / 金额不一致 / 品名不一致 / 未核对
    po_qty: Optional[float] = None
    pi_qty: Optional[float] = None
    qty_diff: Optional[float] = None
    inv_amount: Optional[float] = None
    calc_amount: Optional[float] = None
    amount_diff: Optional[float] = None
    line_checks: list = field(default_factory=list)  # 逐行明细
    notes: list = field(default_factory=list)
    price_source: str = 'PI'  # PI / 无（PL 装箱单忽略）
    stages: dict = field(default_factory=dict)  # 三段核对独立状态: A客户PO→二维表 / B二维表→PI / C(传递,暂不做)
    steps: dict = field(default_factory=dict)   # 五步业务员核对顺序的逐级判定（2.4.4 起进入判定逻辑）
    name_verdict: str = ''  # 品名映射判定（已映射/近似映射/不一致/未收录/未核对，2.5.2 阶段1）
