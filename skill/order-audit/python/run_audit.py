#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""HKO 订单核对 - 启动脚本（放在 python/ 下，自动把 hko_audit 加入路径）。"""
import _bootstrap_path  # 零 pip：加载随包依赖
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from hko_audit.main import main

if __name__ == '__main__':
    sys.exit(main())
