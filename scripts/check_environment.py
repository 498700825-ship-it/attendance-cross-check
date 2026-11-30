#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""考勤核验技能自检：只读检查运行环境，不做任何修改。

用法:
    python scripts/check_environment.py [--json]

状态含义:
    ready    全部能力可用
    partial  核心可用，真 .xls 不可读（需另存为 .xlsx）
"""
import json
import os
import sys
import zipfile

_SKILL_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
_VENDOR = os.path.join(_SKILL_ROOT, "scripts", "vendor")
MIN_PY = (3, 10)


def main():
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

    report = {"status": "ready", "python": sys.version.split()[0],
              "min_python": "%d.%d" % MIN_PY, "xlsx": "ok", "xls": "ok", "notes": []}

    if sys.version_info < MIN_PY:
        report["status"] = "unavailable"
        report["notes"].append(
            "Python %d.%d 以下无法运行：当前 %s，需升级到 %d.%d 或更高"
            % (MIN_PY[0], MIN_PY[1], report["python"], MIN_PY[0], MIN_PY[1]))

    try:
        import xml.etree.ElementTree  # noqa: F401
        zipfile.ZipFile  # noqa: B018
    except ImportError:
        report["status"] = "unavailable"
        report["xlsx"] = "missing"
        report["notes"].append("标准库缺 zipfile/xml，Python 安装不完整，需重新安装 Python")

    if os.path.isdir(_VENDOR) and _VENDOR not in sys.path:
        sys.path.insert(0, _VENDOR)
    version = None
    try:
        import xlrd
        version = getattr(xlrd, "__version__", None) or getattr(xlrd, "__VERSION__", None)
    except ImportError:
        version = None
    if version:
        report["xls"] = version
    else:
        report["xls"] = "missing"
        if report["status"] == "ready":
            report["status"] = "partial"
        report["notes"].append(
            "读取真正的二进制 .xls 的组件缺失。两种修复方式，优先第一种：\n"
            "  1) 安装组件（约 100KB，秒级完成）：python -m pip install xlrd\n"
            "  2) 不装也行：把文件用 Excel/WPS 另存为 .xlsx 后再核验\n"
            "  伪装成 .xls 后缀的 xlsx 不受此限制，可直接核验")

    if report["status"] == "ready":
        report["notes"].append("环境完整：xlsx 与二进制 .xls 均可读取")

    if "--json" in sys.argv[1:]:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        print("status: %s" % report["status"])
        print("python: %s (要求 >= %s)" % (report["python"], report["min_python"]))
        print("xlsx  : %s" % ("可用(标准库)" if report["xlsx"] == "ok" else "不可用"))
        print("xls   : %s" % ("可用 v%s" % report["xls"] if report["xls"] not in ("ok", "missing")
                              else ("可用" if report["xls"] == "ok" else "缺失")))
        for note in report["notes"]:
            print("- %s" % note)
    return 0 if report["status"] in ("ready", "partial") else 1


if __name__ == "__main__":
    sys.exit(main())
