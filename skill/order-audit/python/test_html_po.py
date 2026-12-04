"""HTML 伪装 .xls 的 PO 解析回归检查（stdlib HTMLParser，零依赖）。

运行：python test_html_po.py [泛化测试集目录]
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import _bootstrap_path  # noqa: F401
from hko_audit import excel, po

CASES = [
    (r"泛化测试集/WP249(PO3504)SLO 海运/PO3504.xls", 70957),
    (r"泛化测试集/WP252(PO3466)LAS-1.74  ups/PO3538.xls", 1939),
]


def main():
    root = sys.argv[1] if len(sys.argv) > 1 else os.path.join(
        os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))),
        "泛化测试集")
    ok = 0
    for rel, expect in CASES:
        path = os.path.join(root, rel.split('/', 1)[1])
        if not os.path.exists(path):
            print("SKIP (no file):", path)
            continue
        rows = list(excel.read_sheets(path).values())[0]
        hdr = next((r for r in rows[:12]
                    if any('description' in str(c).lower() for c in r)
                    and any('quantity' in str(c).lower() for c in r)), None)
        groups = po.parse_list_po(path)
        total = sum(sum(l.qty for l in g.lines) for g in groups)
        assert hdr, "no Description/Quantity header: " + path
        assert total == expect, "qty %s != %s for %s" % (total, expect, path)
        print("OK", os.path.basename(path), "qty=", total)
        ok += 1
    print("passed", ok, "of", len(CASES))


if __name__ == "__main__":
    main()
