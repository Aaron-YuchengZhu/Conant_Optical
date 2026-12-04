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

# OCR 依赖可选：外部目录由环境变量指定；先插入的优先于随包目录。
_OCR_HOME = os.environ.get('ORDER_AUDIT_OCR_HOME', '').strip()
if _OCR_HOME and os.path.isdir(_OCR_HOME) and _OCR_HOME not in sys.path:
    sys.path.insert(0, _OCR_HOME)
