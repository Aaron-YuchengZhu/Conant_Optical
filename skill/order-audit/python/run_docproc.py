#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""文档处理层命令行入口：把订单包里的 PDF/图片/截图规整成 PO 行。

用法：
    python run_docproc.py <订单包目录> [-o 输出目录]
    python run_docproc.py <订单包目录> --chat-only      # 只处理聊天截图（规格补充）
"""
import os
import sys
import argparse

import _bootstrap_path  # noqa: F401  —— 加载 _vendor 与 _vendor_ocr
from hko_audit import docproc

try:
    sys.stdout.reconfigure(encoding='utf-8')
except Exception:
    pass


def main(argv=None):
    ap = argparse.ArgumentParser(description='文档处理层：PDF/图片/截图 → 规整 PO 行')
    ap.add_argument('package', help='订单包目录')
    ap.add_argument('-o', '--out', default=None, help='输出目录（默认 <包>/规整文档）')
    ap.add_argument('--chat-only', action='store_true', help='只处理聊天截图（规格补充）')
    args = ap.parse_args(argv)

    pkg = os.path.abspath(args.package)
    out = os.path.abspath(args.out or os.path.join(pkg, '规整文档'))
    rows, metas = docproc.process_package(pkg, out, only_chat=args.chat_only)

    print('输出目录: ' + out)
    print('规整 PO 行: %d' % len(rows))
    for m in metas:
        if 'error' in m:
            print('  [跳过] %s: %s' % (m.get('file'), m['error']))
        else:
            print('  %s: %s (%d 行)' % (m.get('file'), '+'.join(m.get('methods', [])),
                                       sum(1 for r in rows if r.get('source') == m.get('file'))))
    return 0


if __name__ == '__main__':
    sys.exit(main())
