#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""批量核对泛化集所有订单包。"""
import _bootstrap_path  # 零 pip：加载随包依赖
import os
import sys
import json
import argparse

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from hko_audit.main import audit_package


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('root', help='泛化测试集根目录')
    ap.add_argument('-o', '--out', default=None)
    ap.add_argument('--preprocess', action='store_true',
                    help='先跑文档处理层（PDF/图片/截图规整）再核对')
    args = ap.parse_args()
    root = os.path.abspath(args.root)
    out = os.path.abspath(args.out or os.path.join(root, '..', '运行结果', 'Python批量核对'))
    os.makedirs(out, exist_ok=True)

    packages = []
    for name in sorted(os.listdir(root)):
        p = os.path.join(root, name)
        if os.path.isdir(p) and name != '对照表' and not name.startswith('.'):
            packages.append(p)

    summary = []
    for pkg in packages:
        pkg_out = os.path.join(out, os.path.basename(pkg))
        try:
            results, manifest = audit_package(pkg, pkg_out, root, preprocess=args.preprocess)
            report = {
                'package': os.path.basename(pkg),
                'statuses': [r.status for r in results],
                'orders': [(r.order, r.status, r.po_qty, r.pi_qty, r.qty_diff) for r in results],
                'po_source': manifest['po_source'],
                'pi_source': manifest['pi_source'],
                'pi_fallback': manifest['pi_fallback'],
                'docproc': manifest.get('docproc', []),
                'docproc_supplement_rows': manifest.get('docproc_supplement_rows', 0),
            }
            print('%-35s %s' % (os.path.basename(pkg), report['statuses']))
        except Exception as e:
            report = {'package': os.path.basename(pkg), 'error': repr(e)}
            print('%-35s ERROR: %s' % (os.path.basename(pkg), e))
        summary.append(report)

    with open(os.path.join(out, 'summary.json'), 'w', encoding='utf-8') as f:
        json.dump(summary, f, ensure_ascii=False, indent=2, default=str)
    print('\n汇总: %s' % os.path.join(out, 'summary.json'))


if __name__ == '__main__':
    main()
