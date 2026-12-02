#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""发布一致性自检：把「静态发布校验」升级为可重复执行的动态断言。

对应 SkillHub 测评里指出的三类不一致与漂移风险：
  1) 版本号冲突（旧版：版本说明 v1.0.1 / 程序 v1.0.3 / 目录清单 v1.0.0）；
  2) 清单数量不准（文件数、知识条目数、模板数、视图数）；
  3) Markdown 权威源与 console.html 内置常量靠人工同步，容易漂移。

本脚本只做**只读校验**，不自动改写任何文件：发现漂移时给出「先改哪份、再同步哪份」的
明确指引（权威源顺序固定：Markdown → HTML 常量）。

用法：python scripts/sync_check.py     # 全部断言通过返回 0，否则 1
"""

import glob
import io
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import _common as C  # noqa: E402

ROOT = C.ROOT
CHECKS = []


def check(name, ok, detail=""):
    CHECKS.append((name, bool(ok), detail))
    print("  [%-4s] %-38s %s" % ("PASS" if ok else "FAIL", name, detail))
    return ok


def text(rel):
    p = os.path.join(ROOT, rel)
    if not os.path.isfile(p):
        return ""
    return io.open(p, encoding="utf-8", errors="ignore").read()


def all_text():
    out = []
    # 检测脚本自身含示例模式串，扫描时豁免，避免自我命中
    skip = {"scripts/sync_check.py", "scripts/env_check.py"}
    for r, ds, fs in os.walk(ROOT):
        ds[:] = [d for d in ds if d not in ("__pycache__", ".git", "out", ".pptx_unpack")]
        for f in fs:
            p = os.path.join(r, f)
            rel = os.path.relpath(p, ROOT).replace("\\", "/")
            if rel in skip:
                continue
            if os.path.splitext(f)[1].lower() in (".md", ".html", ".json", ".py", ".txt"):
                out.append(io.open(p, encoding="utf-8", errors="ignore").read())
    return "\n".join(out)


def main():
    print("Hy个人办公智能体 · 发布一致性自检")
    print("包根目录:", ROOT)
    print("-" * 76)

    skill = text("SKILL.md")
    html = text("console.html")
    meta_raw = text("_meta.json")

    # ---------- 1) 版本号一致性（6 处） ----------
    m = re.search(r"^version:\s*([0-9]+\.[0-9]+\.[0-9]+)\s*$", skill, re.M)
    ver_skill = m.group(1) if m else ""
    try:
        ver_meta = json.loads(meta_raw).get("version", "")
    except Exception:
        ver_meta = ""
    m = re.search(r'class="sub">v([0-9]+\.[0-9]+\.[0-9]+)', html)
    ver_html = m.group(1) if m else ""
    m = re.search(r"^#\s*版本说明\s*·\s*v([0-9]+\.[0-9]+\.[0-9]+)", text("版本说明.md"), re.M)
    ver_note = m.group(1) if m else ""
    m = re.search(r"版本：v([0-9]+\.[0-9]+\.[0-9]+)", text("发布校验报告.md"))
    ver_report = m.group(1) if m else ""
    m = re.search(r"office-agent-v([0-9]+\.[0-9]+\.[0-9]+)", text("目录清单.md"))
    ver_manifest = m.group(1) if m else ""

    versions = {
        "SKILL.md": ver_skill, "_meta.json": ver_meta, "console.html": ver_html,
        "版本说明.md": ver_note, "发布校验报告.md": ver_report, "目录清单.md": ver_manifest,
    }
    uniq = set(v for v in versions.values() if v)
    check("版本号 6 处一致",
          len(uniq) == 1 and len([v for v in versions.values() if v]) == 6,
          " / ".join("%s=%s" % (k, v or "缺失") for k, v in versions.items()))

    # ---------- 2) 模板数量：磁盘 vs HTML 常量 ----------
    tpl_files = sorted(glob.glob(os.path.join(ROOT, "templates", "[0-9][0-9]-*.md")))
    tpl_ids = set(re.findall(r"TPL-\d{2}", html))
    check("模板数 磁盘 == HTML 常量",
          len(tpl_files) == 10 and len(tpl_ids) == 10,
          "磁盘 %d 套 / HTML %d 个 TPL 编号" % (len(tpl_files), len(tpl_ids)))

    # ---------- 3) 视图数 ----------
    views = len(re.findall(r'<section class="view', html))
    check("功能视图数 == 8", views == 8, "实际 %d" % views)

    # ---------- 4) 知识/阈值常量可解析且与校验报告声明一致 ----------
    def js_array(name, key):
        """KNOW/TPL 元素用 id: 计数；THR 元素无 id 字段，用 name: 计数。"""
        mm = re.search(r"const\s+" + name + r"\s*=\s*\[(.*?)\n\];", html, re.S)
        if not mm:
            return None
        return len(re.findall(r"\b" + key + r"\s*:", mm.group(1)))

    know_n, thr_n = js_array("KNOW", "id"), js_array("THR", "name")
    report = text("发布校验报告.md")
    decl_know = re.search(r"知识条目数\s*\|\s*(\d+)", report)
    decl_thr = re.search(r"阈值条目数\s*\|\s*(\d+)", report)
    ok_know = know_n is not None and decl_know and int(decl_know.group(1)) == know_n
    ok_thr = thr_n is not None and decl_thr and int(decl_thr.group(1)) == thr_n
    check("KNOW 常量数 == 校验报告声明", ok_know,
          "HTML %s 条 / 报告 %s 条" % (know_n, decl_know.group(1) if decl_know else "缺失"))
    check("THR 常量数 == 校验报告声明", ok_thr,
          "HTML %s 项 / 报告 %s 项" % (thr_n, decl_thr.group(1) if decl_thr else "缺失"))

    # ---------- 5) 脱敏残留（含旧版脚本里的个人标识） ----------
    body = all_text()
    leaks = []
    for pat, label in ((r"/Users/[A-Za-z0-9]", "POSIX 家目录绝对路径（含用户名）"),
                       (r"00000489", "可识别个人标识"),
                       (r"[Cc]:[\\/]Users[\\/]", "Windows 家目录绝对路径"),
                       (r"skh_[A-Za-z0-9]+", "平台 token"),
                       (r"BEGIN [A-Z ]*PRIVATE KEY", "私钥")):
        n = len(re.findall(pat, body))
        if n:
            leaks.append("%s×%d" % (label, n))
    check("脱敏残留为 0", not leaks, "、".join(leaks) if leaks else "0，【工号】占位保留 %d 处" % body.count("【工号】"))

    # ---------- 6) 脚本无硬编码绝对路径 ----------
    hard = []
    for p in sorted(glob.glob(os.path.join(ROOT, "scripts", "*.py"))):
        # 检测脚本自身含「示例模式串」，豁免，避免自我命中
        if os.path.basename(p) in ("sync_check.py", "env_check.py"):
            continue
        for i, l in enumerate(io.open(p, encoding="utf-8").read().split("\n"), 1):
            if re.search(r'["\']/(?:Users|tmp)/', l):
                hard.append("%s:L%d" % (os.path.basename(p), i))
    check("脚本无本机绝对路径", not hard, "、".join(hard) if hard else "0（全部走 env_path）")

    # ---------- 7) 错误码表与排障文档一致 ----------
    doc_codes = set(re.findall(r"E-\d{3}", text("TROUBLESHOOTING.md")))
    missing_codes = sorted(set(C.ERRORS) - doc_codes)
    check("错误码表与排障文档一致", not missing_codes,
          "%d 个码全部有文档" % len(C.ERRORS) if not missing_codes else "文档缺 " + "、".join(missing_codes))

    # ---------- 8) 新增文档的入口与关键路径可达 ----------
    must = [
        "CAPABILITY-MATRIX.md", "FAQ.md", "TROUBLESHOOTING.md", "TRIGGER-REFERENCE.md",
        "scripts/README.md", "scripts/_common.py", "scripts/env_check.py", "scripts/sync_check.py",
        "console.html", "SKILL.md", "README.md", "_meta.json",
    ]
    absent = [f for f in must if not os.path.isfile(os.path.join(ROOT, f))]
    entry_ok = all(k in skill for k in ("CAPABILITY-MATRIX.md", "FAQ.md", "TROUBLESHOOTING.md", "TRIGGER-REFERENCE.md")) \
        and all(k in text("README.md") for k in ("CAPABILITY-MATRIX.md", "FAQ.md", "TROUBLESHOOTING.md"))
    check("关键文件齐备且 SKILL/README 有入口", not absent and entry_ok,
          "缺失：" + ("、".join(absent) if absent else "无") + ("；入口不齐" if not entry_ok else "；入口齐全"))

    # ---------- 9) 权威源顺序提示（人工核对项，不做硬断言） ----------
    know_md = sum(len(re.findall(r"^#{1,6} ", text(os.path.relpath(p, ROOT).replace("\\", "/")), re.M))
                  for p in glob.glob(os.path.join(ROOT, "knowledge", "*.md")))
    print("  [INFO] Markdown 权威源标题 %d 个 / HTML KNOW 常量 %s 条 → 若不等，"
          "先改 knowledge/*.md 再同步 KNOW，不要反向" % (know_md, know_n))
    print("  [INFO] 阈值权威源 memory/thresholds.md → console.html 的 THR 常量，顺序同上")

    print("-" * 76)
    failed = [n for n, ok, _ in CHECKS if not ok]
    if failed:
        C.print_error("E-501", "%d 项一致性断言未通过：%s" % (len(failed), "、".join(failed)),
                      "按上面的 FAIL 项修正后再发布；版本号改动需同步 6 处")
        return 1
    print("一致性自检全部通过（%d 项断言）。" % len(CHECKS))
    return 0


if __name__ == "__main__":
    sys.exit(C.guard(main))
