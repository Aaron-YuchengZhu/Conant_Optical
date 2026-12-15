"""运行时自举：把随 skill 打包的 _vendor 加入 sys.path，零 pip、零网络。

Excel 依赖随包在 _vendor/；OCR/PDF 依赖独立安装在外部目录，
通过环境变量 ORDER_AUDIT_OCR_HOME 或 python/_vendor_ocr/（兼容旧布局）指定。
所有入口脚本第一行 import 这个模块即可。
"""
import os
import sys

_HERE = os.path.dirname(os.path.abspath(__file__))
for _name in ('_vendor', '_vendor_ocr'):
    _VENDOR = os.path.join(_HERE, _name)
    if os.path.isdir(_VENDOR) and _VENDOR not in sys.path:
        sys.path.insert(0, _VENDOR)

# OCR 依赖可选：优先环境变量；未设/未继承时自动探测常见落地位置（新对话进程可能
# 继承不到运行时写入的用户环境变量，故必须有兜底，否则 OCR 静默 0/4）。
_CANDIDATES = []
_ENV = os.environ.get('ORDER_AUDIT_OCR_HOME', '').strip()
if _ENV:
    _CANDIDATES.append(_ENV)
_CANDIDATES += [
    r'F:\WorkSpace\HKO_Audit\_pkgs',  # 重构后 OCR 依赖位置（原 ocr-deps 已迁入）
    r'F:\WorkSpace\HKO_Audit\ocr-deps',  # 兼容旧布局
    os.path.join(os.path.expanduser('~'), 'order-audit', 'ocr-deps'),
    os.path.join(_HERE, '_vendor_ocr'),
]
for _p in _CANDIDATES:
    if os.path.isdir(_p) and _p not in sys.path:
        sys.path.insert(0, _p)
        break
