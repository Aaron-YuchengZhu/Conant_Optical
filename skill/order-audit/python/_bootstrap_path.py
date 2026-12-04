"""运行时自举：把随 skill 打包的 _vendor 加入 sys.path，零 pip、零网络。

所有入口脚本第一行 import 这个模块即可。
"""
import os
import sys

_HERE = os.path.dirname(os.path.abspath(__file__))
for _name in ('_vendor', '_vendor_ocr'):
    _VENDOR = os.path.join(_HERE, _name)
    if os.path.isdir(_VENDOR) and _VENDOR not in sys.path:
        sys.path.insert(0, _VENDOR)
