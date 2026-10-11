# -*- coding: utf-8 -*-
"""
SAP2000 挠度截图与OCR提取工具 - 启动入口
在最顶层确保 Python 运行时环境与依赖路径完整，防止从管理员进程(SAP2000)调用时丢失 site-packages。
"""

import sys
import os

# 1. 确保当前工作目录在 sys.path
cur_dir = os.path.dirname(os.path.abspath(__file__))
if cur_dir not in sys.path:
    sys.path.insert(0, cur_dir)

# 2. 显式锁定并补全 Python314 及其 site-packages 路径
python_base = r"C:\Users\35345\AppData\Local\Programs\Python\Python314"
candidate_paths = [
    os.path.join(python_base, "Lib", "site-packages"),
    os.path.join(python_base, "Lib", "site-packages", "win32"),
    os.path.join(python_base, "Lib", "site-packages", "win32", "lib"),
    os.path.join(python_base, "DLLs"),
    os.path.join(python_base, "Lib"),
    python_base
]

for p in candidate_paths:
    if os.path.exists(p) and p not in sys.path:
        sys.path.insert(0, p)

# 3. Windows 下添加 DLL 查找路径 (针对 onnxruntime / opencv / rapidocr)
if hasattr(os, "add_dll_directory"):
    dll_dir = os.path.join(python_base, "DLLs")
    site_dir = os.path.join(python_base, "Lib", "site-packages")
    for d in [dll_dir, site_dir]:
        if os.path.exists(d):
            try:
                os.add_dll_directory(d)
            except Exception:
                pass

from main_window import run_app

if __name__ == "__main__":
    run_app()
