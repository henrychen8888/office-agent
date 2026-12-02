#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""环境自检：把「零依赖」与「可选能力所需依赖」分开说清楚。

核心应用 console.html 是单文件离线页面，**不需要任何 Python 依赖**；
只有 scripts/ 下的 7 个可选辅助脚本才需要 Python 包或外部命令。
本脚本如实区分两者，避免「零依赖」表述被误解为「所有脚本开箱即用」。

用法：python scripts/env_check.py
输出：每项 PASS / OPTIONAL / FAIL；核心项全 PASS 即返回 0。
"""

import importlib.util
import os
import shutil
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import _common as C  # noqa: E402

# 主程序与发布必备文件（缺一即 FAIL）
CORE_FILES = [
    "console.html", "SKILL.md", "README.md", "CAPABILITY-MATRIX.md",
    "FAQ.md", "TROUBLESHOOTING.md", "TRIGGER-REFERENCE.md",
    "scripts/README.md", "scripts/_common.py", "scripts/env_check.py",
    "scripts/sync_check.py", "_meta.json",
]

# 可选数据文件（齐备才能跑格式类脚本）
OPTIONAL_FILES = [
    "templates/pptx-format-spec.md",
    "templates/_pptx_layouts.json",
    "templates/_pptx_themes.json",
    "templates/_pptx_format_raw.json",
]


def mark(state, name, detail=""):
    print("  [%-8s] %-34s %s" % (state, name, detail))
    return state


def main():
    print("Hy个人办公智能体 · 环境自检")
    print("包根目录:", C.ROOT)
    print("-" * 72)

    results = []

    # 1) Python 版本
    ver = "%d.%d.%d" % sys.version_info[:3]
    results.append(mark("PASS" if sys.version_info >= (3, 9) else "FAIL",
                        "Python >= 3.9", ver))

    # 2) 核心文件（缺一即 FAIL）
    missing = [f for f in CORE_FILES if not os.path.isfile(os.path.join(C.ROOT, f))]
    results.append(mark("PASS" if not missing else "FAIL", "核心文件齐备",
                        ("%d/%d" % (len(CORE_FILES) - len(missing), len(CORE_FILES)))
                        + ("；缺失：" + "、".join(missing) if missing else "")))

    # 3) 可选数据文件
    miss_opt = [f for f in OPTIONAL_FILES if not os.path.isfile(os.path.join(C.ROOT, f))]
    mark("PASS" if not miss_opt else "OPTIONAL", "PPTX 格式样例数据",
         "齐备" if not miss_opt else "缺 " + "、".join(miss_opt))

    # 4) 可选 Python 依赖（只影响辅助脚本，不影响 console.html）
    for mod, pip_name in (("pptx", "python-pptx"), ("lxml", "lxml")):
        ok = importlib.util.find_spec(mod) is not None
        mark("PASS" if ok else "OPTIONAL", "可选依赖 " + pip_name,
             "已安装" if ok else "未安装 → python -m pip install " + pip_name)

    # 5) 可选外部命令
    node = shutil.which("node")
    if os.environ.get("HY_OFFICE_NODE_BIN"):
        node = os.environ["HY_OFFICE_NODE_BIN"]
    mark("PASS" if node else "OPTIONAL", "可选命令 node（邮件摘要）",
         node or "未找到 → 设置 HY_OFFICE_NODE_BIN，或跳过邮件类功能")

    # 6) PPTX 模板是否自备（未随包分发是已知事实，不算失败）
    tpl = C.env_path("HY_OFFICE_TPL_PPTX", "templates/月报模板v3.pptx")
    mark("PASS" if os.path.isfile(tpl) else "OPTIONAL", "自备 PPTX 模板",
         tpl if os.path.isfile(tpl) else "未提供 → 设置 HY_OFFICE_TPL_PPTX 后才可跑 PPT 脚本")

    # 7) 包目录可写（只检测，不创建目录，避免自检本身污染发布包）
    writable = os.access(C.ROOT, os.W_OK)
    results.append(mark("PASS" if writable else "FAIL", "包目录可写", C.ROOT))

    # 8) 错误码表与排障文档一致
    doc = os.path.join(C.ROOT, "TROUBLESHOOTING.md")
    ok_codes = False
    detail = "TROUBLESHOOTING.md 不存在"
    if os.path.isfile(doc):
        import io
        import re
        text = io.open(doc, encoding="utf-8").read()
        doc_codes = set(re.findall(r"E-\d{3}", text))
        missing_codes = sorted(set(C.ERRORS) - doc_codes)
        ok_codes = not missing_codes
        detail = ("%d 个错误码全部有文档" % len(C.ERRORS)) if ok_codes \
            else ("文档缺失：" + "、".join(missing_codes))
    results.append(mark("PASS" if ok_codes else "FAIL", "错误码表与文档一致", detail))

    print("-" * 72)
    failed = [r for r in results if r == "FAIL"]
    if failed:
        C.print_error("E-501", "%d 项核心检查未通过" % len(failed))
        return 1
    print("核心检查全部通过：console.html 可直接使用（双击即可，无需上述任何依赖）。")
    print("可选能力若显示 OPTIONAL，按提示安装/配置即可；详见 scripts/README.md 与 CAPABILITY-MATRIX.md。")
    return 0


if __name__ == "__main__":
    sys.exit(C.guard(main))
