#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""order-audit Python 环境自检 + 诊断（业务电脑 workbuddy 用）。

依赖已随 skill 打包在 python/_vendor/，运行时由 _bootstrap_path 自动加载，
**不需要 pip、不需要联网、不需要配 PYTHONPATH**。本脚本做的事：
  1. 确认 Python >= 3.8；
  2. 加载随包依赖后检查 openpyxl / xlrd 是否可用；
  3. 列出本机可用 Python，失败时给可复制的命令。

用法：
    python bootstrap.py            # 检查环境
    python bootstrap.py --doctor   # 详细诊断 + 列出可用 Python
"""
import os
import sys
import subprocess
import argparse
import glob

# 让自检与运行时走同一套零依赖路径：先加载随包 vendor
import _bootstrap_path  # noqa: F401

# Windows 控制台中文防乱码
try:
    sys.stdout.reconfigure(encoding='utf-8')
    sys.stderr.reconfigure(encoding='utf-8')
except Exception:
    pass

REQUIRED = {'openpyxl': '3.1.5', 'xlrd': '2.0.2'}
# OCR 依赖（文档处理层用，独立包装在 ORDER_AUDIT_OCR_HOME 指定的目录）；
# 缺失只影响 PDF/图片处理，不影响 Excel 核对。
OCR_OPTIONAL = ['rapidocr_onnxruntime', 'onnxruntime', 'cv2', 'pymupdf']


def check_imports():
    missing = []
    for mod, want in REQUIRED.items():
        try:
            m = __import__(mod)
            got = getattr(m, '__version__', '?')
            print('  [OK] %s %s (要求 %s)' % (mod, got, want))
        except ImportError:
            print('  [缺失] %s %s' % (mod, want))
            missing.append(mod)
    return missing


def find_pythons():
    cands = []
    for name in ('python', 'python3', 'py'):
        try:
            out = subprocess.check_output([name, '--version'], stderr=subprocess.STDOUT,
                                          text=True, timeout=5)
            cands.append((name, out.strip()))
        except Exception:
            pass
    for root in ('C:/Python*', 'C:/Users/*/AppData/Local/Programs/Python/Python*',
                 'C:/Program Files/Python*'):
        for exe in glob.glob(root + '/python.exe'):
            try:
                out = subprocess.check_output([exe, '--version'], stderr=subprocess.STDOUT,
                                              text=True, timeout=5)
                cands.append((exe, out.strip()))
            except Exception:
                pass
    return cands


def main():
    ap = argparse.ArgumentParser(description='order-audit Python 环境自检')
    ap.add_argument('--doctor', action='store_true', help='列出本机可用 Python')
    args = ap.parse_args()

    print('=== order-audit 运行环境检查 ===')
    print('当前 Python: %s %s' % (sys.executable, sys.version.split()[0]))
    if sys.version_info < (3, 8):
        print('  [错误] Python 版本过低，需要 3.8 以上')
        return 2

    print('依赖随 skill 打包，无需 pip / 联网 / PYTHONPATH 配置。')
    missing = check_imports()
    # OCR 依赖单独报告（可选，缺了仍可做 Excel 核对）
    ocr_ok = []
    for mod in OCR_OPTIONAL:
        try:
            __import__(mod)
            ocr_ok.append(mod)
        except ImportError:
            pass
    print('  [OCR] %d/%d 可用 (%s)%s' % (
        len(ocr_ok), len(OCR_OPTIONAL), ', '.join(OCR_OPTIONAL),
        '' if len(ocr_ok) == len(OCR_OPTIONAL)
        else ' — 文档处理层(PDF/图片)不可用：设 ORDER_AUDIT_OCR_HOME 指向 OCR 依赖目录'))
    if not missing:
        print('环境就绪，可以运行核对：python run_audit.py <订单包目录>')
        print('文档处理：python run_audit.py <订单包目录> --preprocess（PDF/图片/截图规整）')
        return 0

    if args.doctor:
        print('\n--- 本机可用 Python ---')
        for exe, ver in find_pythons():
            print('  %s  %s' % (exe, ver))
        print('\n请用上面的 Python 运行本脚本；若依赖仍缺失，检查 python/_vendor/ 是否完整。')

    print('\n缺少依赖，请确认 python/_vendor/ 目录完整（openpyxl / et_xmlfile / xlrd）。')
    return 1


if __name__ == '__main__':
    sys.exit(main())
