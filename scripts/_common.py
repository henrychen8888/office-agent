#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Hy个人办公智能体 · 脚本公共层：统一路径解析、依赖检测与错误码。

对应 SkillHub 测评 reliability / convention 维度的整改项：

1. **不再写死开发者本机绝对路径**（旧版 9 处绝对路径还夹带可识别的个人标识）。
   所有脚本路径统一走「命令行/环境变量 > 包内相对默认」解析，见 `env_path()`。
2. **统一错误码**：失败输出 `[E-xxx] 原因 + 修复建议`，不再把底层堆栈直接抛给用户。
   完整码表见包根 `TROUBLESHOOTING.md`。
3. **顶层异常包装** `guard()`：把 ImportError / FileNotFoundError / 未知异常
   映射到错误码，保证任何脚本失败时都给出可照做的下一步。
4. **依赖预检** `check_dependencies()`：在模块级 `from pptx import ...` 之前调用，
   缺依赖时先报 E-110，而不是让 Python 抛裸 ImportError 堆栈。

本模块只用标准库，可被 `scripts/` 下任意脚本直接 `import _common as C`。
"""

import os
import sys

# 技能包根目录（scripts/ 的上一级）
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# ---------------------------------------------------------------------------
# 统一错误码（与 TROUBLESHOOTING.md 的码表一一对应，改动需同步两处）
# ---------------------------------------------------------------------------
ERRORS = {
    "E-000": ("用户中断", "重新执行上一条命令即可", 130),
    "E-101": ("Python 版本过低", "需要 Python 3.9+；执行 python --version 确认", 2),
    "E-110": ("依赖缺失", "执行 python -m pip install python-pptx lxml；node 相关功能另需 Node.js 18+", 2),
    "E-201": ("输入文件不存在", "用 HY_OFFICE_TPL_PPTX / HY_OFFICE_CMP_A / HY_OFFICE_CMP_B 指向自备文件；PPTX 模板本体未随包分发", 3),
    "E-202": ("PPTX 解包目录不存在", "先把 PPTX 解压到目录，再用 HY_OFFICE_UNPACK_DIR 指向它", 3),
    "E-203": ("参数不合法", "见 scripts/README.md 的参数与环境变量表", 2),
    "E-301": ("输出目录不可写", "用 HY_OFFICE_OUT_DIR 指向可写目录，或检查当前目录权限", 4),
    "E-401": ("外部命令或接口不可用", "设置 HY_OFFICE_NODE_BIN 指向 node 可执行文件；或跳过邮件/企微类可选功能", 5),
    "E-402": ("外部接口返回错误", "查看接口返回的 message，确认授权与网络后重试", 5),
    "E-501": ("内部解析失败", "先跑 python scripts/env_check.py 与 python scripts/sync_check.py 定位环境问题", 1),
}


class OfficeError(Exception):
    """带错误码的可预期失败。"""

    def __init__(self, code, detail="", fix=None):
        self.code = code
        self.detail = detail
        meta = ERRORS.get(code, ERRORS["E-501"])
        self.message = meta[0]
        self.fix = fix or meta[1]
        self.exit_code = meta[2]
        super().__init__("[%s] %s%s" % (code, self.message, ("：" + detail) if detail else ""))


def fail(code, detail="", fix=None):
    """直接抛带错误码的异常（供脚本入口做前置校验）。"""
    raise OfficeError(code, detail, fix)


def print_error(code, detail="", fix=None):
    """按统一格式把错误打到 stderr。"""
    meta = ERRORS.get(code, ERRORS["E-501"])
    print("[%s] %s%s" % (code, meta[0], ("：" + detail) if detail else ""), file=sys.stderr)
    print("  修复：%s" % (fix or meta[1]), file=sys.stderr)


def guard(main):
    """顶层异常包装。用法：`sys.exit(guard(main))` 或 `guard(main)`。

    把常见异常映射到统一错误码，未预期异常统一归 E-501 并提示自检入口。
    """
    try:
        return main()
    except KeyboardInterrupt:
        print_error("E-000")
        return ERRORS["E-000"][2]
    except OfficeError as e:
        print("[%s] %s%s" % (e.code, e.message, ("：" + e.detail) if e.detail else ""), file=sys.stderr)
        print("  修复：%s" % e.fix, file=sys.stderr)
        return e.exit_code
    except ImportError as e:
        print_error("E-110", str(e))
        return ERRORS["E-110"][2]
    except FileNotFoundError as e:
        print_error("E-201", str(e))
        return ERRORS["E-201"][2]
    except PermissionError as e:
        print_error("E-301", str(e))
        return ERRORS["E-301"][2]
    except Exception as e:  # noqa: BLE001 - 顶层兜底，统一转成错误码
        print_error("E-501", "%s: %s" % (type(e).__name__, e))
        return ERRORS["E-501"][2]


def check_dependencies(mods=("pptx", "lxml")):
    """在模块级 import 之前调用，缺依赖时以 E-110 退出。"""
    if sys.version_info < (3, 9):
        print_error("E-101", "当前 %d.%d" % sys.version_info[:2])
        raise SystemExit(ERRORS["E-101"][2])
    missing = []
    for m in mods:
        try:
            __import__(m)
        except ImportError:
            missing.append(m)
    if missing:
        print_error("E-110", "缺少 " + "、".join(missing))
        raise SystemExit(ERRORS["E-110"][2])


def is_absolute(raw):
    """同时识别 POSIX 与 Windows 绝对路径（本包跨平台分发）。"""
    if raw.startswith("/") or raw.startswith("\\"):
        return True
    return len(raw) >= 3 and raw[1] == ":" and raw[2] in ("/", "\\")


def env_path(env_key, default_rel):
    """三级路径解析：环境变量 > 包内相对默认。

    不再提供任何开发者本机绝对路径作为默认值；需要自备的文件（如 PPTX 模板）
    由用户通过环境变量指向，缺失时脚本用 E-201 给出明确修复提示。
    """
    raw = os.environ.get(env_key) or default_rel
    if is_absolute(raw):
        return os.path.normpath(raw)
    return os.path.normpath(os.path.join(ROOT, raw))


def require_file(path, what, code="E-201", env_key=None):
    """输入文件前置校验：不存在即抛带错误码的异常，不让它变成底层堆栈。"""
    if not os.path.isfile(path):
        fix = ("把 %s 指向实际文件（PPTX 模板本体未随包分发，需自备）" % env_key) if env_key else None
        fail(code, "%s：%s" % (what, path), fix)
    return path


def require_dir(path, what, code="E-202", env_key=None):
    """输入目录前置校验。"""
    if not os.path.isdir(path):
        fix = ("把 %s 指向实际解包目录" % env_key) if env_key else None
        fail(code, "%s：%s" % (what, path), fix)
    return path


def ensure_out_dir(path, code="E-301"):
    """输出目录创建（失败转 E-301）。"""
    d = os.path.dirname(os.path.abspath(path))
    try:
        os.makedirs(d, exist_ok=True)
    except OSError as e:
        fail(code, str(e))
    return d


if __name__ == "__main__":
    print("Hy个人办公智能体 · 脚本公共层")
    print("包根目录:", ROOT)
    print("错误码表:", ", ".join(sorted(ERRORS)))
    print("示例路径:", env_path("HY_OFFICE_TPL_PPTX", "templates/月报模板v3.pptx"))
