# -*- coding: utf-8 -*-
"""付费包装器：把计费脚本置于 402 闸口之后。

console.html 内的起草、记忆、知识检索全部免费，不经本包装器。仅下列四个
可计数工程产物计费，调用时必须经过本包装器：

    python3 scripts/paid_run.py --resource pptx.monthly_report -- \
        python3 scripts/build_monthly_ppt.py --out 月报.pptx

对应关系：
    pptx.monthly_report  →  scripts/build_monthly_ppt.py
    pptx.format_extract  →  scripts/extract_pptx_format.py / extract_themes.py / extract_layouts.py
    pptx.compare         →  scripts/compare_pptx.py
    mail.digest          →  scripts/mail_digest.py

行为：
  * 无有效 Payment-Proof  → 打印 402 账单（含 Payment-Needed），**不执行**目标命令
  * 有有效 Payment-Proof  → 验付通过后执行命令；命令成功才上报履约回执
  * 命令失败              → 不重试、不退款，账单保留在 paid 状态供对账排查
  * 同一凭证重放          → 直接返回历史结果，不重复执行、不重复扣费

退出码：0 成功；2 未付费（402）；3 履约/命令失败。
"""
import argparse
import json
import os
import subprocess
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import payment_gate as gate  # noqa: E402


def main(argv=None):
    ap = argparse.ArgumentParser(description="402 付费闸口包装器")
    ap.add_argument("--resource", required=True,
                    choices=sorted(gate.PRICES) + ["custom"],
                    help="计费单元")
    ap.add_argument("--proof", default="", help="Payment-Proof；缺省读环境变量 PAYMENT_PROOF")
    ap.add_argument("--query", default="", help="请求指纹附加信息（如输入文件哈希）")
    ap.add_argument("command", nargs=argparse.REMAINDER, help="-- 之后的实际命令")
    args = ap.parse_args(argv)

    cmd = args.command
    if cmd and cmd[0] == "--":
        cmd = cmd[1:]
    if not cmd:
        ap.error("必须在 -- 之后给出要执行的命令")

    proof = args.proof or os.environ.get("PAYMENT_PROOF", "")

    if proof:
        g = gate.ack(proof, args.resource, args.query)
        if g.blocked:
            print(json.dumps(g.response, ensure_ascii=False, indent=2), file=sys.stderr)
            print("\n[402] 凭证未通过验付，拒绝交付。", file=sys.stderr)
            return 2
        if g.replay:
            print("[replay] 该凭证已履约，返回历史结果，不重复执行。", file=sys.stderr)
            return 0
    else:
        g = gate.probe(args.resource, args.query)
        if g.blocked:
            print(json.dumps(g.response, ensure_ascii=False, indent=2), file=sys.stderr)
            print("\n[402] 需先完成支付宝支付，再携 Payment-Proof 重试同一命令。",
                  file=sys.stderr)
            return 2
        if g.mode == "off":
            print("[gate] 付费未启用（payment_config.json → enabled=false），直接放行。",
                  file=sys.stderr)

    # 验付通过，执行实际交付
    rc = subprocess.call(cmd)
    if rc != 0:
        print("[fail] 命令退出码 %d，本次不计履约。" % rc, file=sys.stderr)
        return 3

    result = gate.fulfill(g)
    print("[complete] 履约回执：%s" % json.dumps(result, ensure_ascii=False), file=sys.stderr)
    return 0


if __name__ == "__main__":
    sys.exit(main())
