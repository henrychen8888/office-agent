# -*- coding: utf-8 -*-
"""支付宝 AI 按量付费闸口（Pay Skill 契约层 / A2M 兼容）。

对应平台调度层的 probe → pay → complete → ack 四步编排：

  1. probe    检查调用方是否持有效支付凭证，或仍在免费试用额度内
  2. 402      未付费返回 HTTP 402 Payment Required，Payment-Needed 头携带
              Base64URL 账单（金额 / 商户 / 订单号 / 服务标识 / 卖家签名）
  3. pay      用户在支付宝完成支付，平台下发 Payment-Proof
  4. ack      与 pay 同一次重试：携 Payment-Proof 调
              alipay.aipay.agent.payment.verify 验付，并核对订单/金额/资源
  5. complete 验付通过后交付，交付完成调
              alipay.aipay.agent.fulfillment.confirm 上报回执

状态持久化于 .pay_cache/state.db，out_trade_no 唯一；同一 Payment-Proof 在
24 小时幂等窗口内只生效一次，同一订单只履约一次，不重复扣费、不重复交付。

两种运行模式（payment_config.json → payment.mode）：
  * demo —— 本地密钥自签凭证，仅用于离线联通性自测，不具备真实收款能力
  * live —— 调支付宝官方验付 / 履约接口，需配置 app_id 与服务端密钥路径

本模块零第三方依赖，仅用 Python 标准库。接口名与必填参数以支付宝 AI 付官网
当前文档为准；接入生产前须按官方文档逐项核对。
"""
import argparse
import base64
import datetime
import hashlib
import hmac
import json
import os
import random
import sqlite3
import sys

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(BASE_DIR)
STATE_DIR = os.path.join(BASE_DIR, ".pay_cache")
DB_PATH = os.path.join(STATE_DIR, "state.db")
CFG_PATH = os.path.join(BASE_DIR, "payment_config.json")

# 计费单元与单次价格（元）。仅对可计数的工程产物计费，不对 console.html 内的
# 起草、记忆、知识检索等交互功能计费——那些在浏览器本地完成，不计费单元。
PRICES = {
    "pptx.monthly_report": "0.50",    # 月报 PPTX 生成（build_monthly_ppt.py）
    "pptx.format_extract": "0.30",    # PPTX 格式/主题/版式提取（extract_*.py）
    "pptx.compare": "0.20",           # 两份 PPTX 差异对比（compare_pptx.py）
    "mail.digest": "0.10",            # 邮件列表摘要（mail_digest.py）
}
DEFAULT_PRICE = "0.50"
PROOF_WINDOW_HOURS = 24
BILL_TTL_MINUTES = 30
SERVICE_ID_SANDBOX = "api_mock_service_id"
VERIFY_API = "alipay.aipay.agent.payment.verify"
FULFILL_API = "alipay.aipay.agent.fulfillment.confirm"

SCHEMA = """
CREATE TABLE IF NOT EXISTS pay_orders(
  out_trade_no TEXT PRIMARY KEY,
  resource     TEXT,
  fingerprint  TEXT,
  subject      TEXT,
  amount       TEXT,
  currency     TEXT,
  service_id   TEXT,
  resource_id  TEXT,
  status       TEXT,
  mode         TEXT,
  proof_hash   TEXT,
  trade_no     TEXT,
  created_at   TEXT,
  expire_at    TEXT,
  paid_at      TEXT,
  fulfilled_at TEXT,
  confirm_at   TEXT,
  confirm_error TEXT,
  req_count    INTEGER DEFAULT 0
);
CREATE INDEX IF NOT EXISTS ix_pay_status ON pay_orders(status);
CREATE UNIQUE INDEX IF NOT EXISTS ux_pay_proof
  ON pay_orders(proof_hash) WHERE proof_hash IS NOT NULL;
"""


# ------------------------------------------------------------------ 基础设施
def _now():
    return datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _shift(**kw):
    return (datetime.datetime.now() + datetime.timedelta(**kw)).strftime("%Y-%m-%d %H:%M:%S")


def _cfg():
    try:
        with open(CFG_PATH, encoding="utf-8") as fh:
            return json.load(fh).get("payment") or {}
    except (OSError, ValueError):
        return {}


def _conn():
    os.makedirs(STATE_DIR, exist_ok=True)
    con = sqlite3.connect(DB_PATH, timeout=30, check_same_thread=False)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA journal_mode=WAL")
    con.executescript(SCHEMA)
    return con


def _b64e(obj):
    raw = json.dumps(obj, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    return base64.urlsafe_b64encode(raw).decode("ascii").rstrip("=")


def _b64d(text):
    pad = "=" * (-len(text) % 4)
    return json.loads(base64.urlsafe_b64decode(text + pad).decode("utf-8"))


def _demo_secret():
    return os.environ.get("PAY_DEMO_SECRET", "demo-local-only")


def _sign(payload, secret):
    return hmac.new(secret.encode("utf-8"), payload.encode("utf-8"), hashlib.sha256).hexdigest()


def _proof_hash(proof_raw):
    return hashlib.sha256(proof_raw.encode("utf-8")).hexdigest()[:48]


def _fingerprint(resource, query):
    return hashlib.sha256(("%s|%s" % (resource, query)).encode("utf-8")).hexdigest()[:32]


def _new_trade_no(resource):
    tag = hashlib.md5(resource.encode("utf-8")).hexdigest()[:1].upper()
    return "POA%s%s%04d" % (datetime.datetime.now().strftime("%Y%m%d%H%M%S"),
                            tag, random.randint(0, 9999))


def _price(resource):
    return PRICES.get(resource, DEFAULT_PRICE)


def _trial_used():
    con = _conn()
    n = con.execute("SELECT COUNT(*) n FROM pay_orders WHERE status='trial'").fetchone()["n"]
    con.close()
    return n


# ------------------------------------------------------------------ 闸口结果
class Guard:
    """一次请求的付费判定结果。blocked=True 时调用方直接返回 response，不得履约。"""

    __slots__ = ("blocked", "response", "order", "paid", "replay", "mode")

    def __init__(self, blocked=False, response=None, order=None,
                 paid=False, replay=False, mode="off"):
        self.blocked = blocked
        self.response = response
        self.order = order
        self.paid = paid
        self.replay = replay
        self.mode = mode


def bill_response(bill, http_status=402):
    """构造 402 响应：Payment-Needed 头携带 Base64URL 账单，响应体给同源摘要。"""
    body = {
        "payment_needed": True,
        "error": "PAYMENT_REQUIRED",
        "http_status": http_status,
        "out_trade_no": bill["out_trade_no"],
        "amount": bill["amount"],
        "currency": bill["currency"],
        "subject": bill["subject"],
        "resource": bill["resource"],
        "resource_id": bill["resource_id"],
        "service_id": bill["service_id"],
        "merchant": bill["merchant"]["name"],
        "expire_at": bill["expire_at"],
        "verify_api": VERIFY_API,
        "fulfillment_api": FULFILL_API,
        "next": "用户完成支付宝支付后，携带请求头 Payment-Proof 重试原请求（资源与请求体保持一致）",
    }
    return {
        "status": http_status,
        "headers": {
            "Payment-Needed": _b64e(bill),
            "WWW-Authenticate": 'Payment realm="digital-human-video-studio"',
        },
        "body": body,
    }


# ------------------------------------------------------------------ 主流程
def _bill(resource, query, cfg, mode):
    """出单：账单有效期内复用同一 fingerprint 的 pending 单，避免重复建单。"""
    fp = _fingerprint(resource, query)
    con = _conn()
    row = con.execute("SELECT * FROM pay_orders WHERE fingerprint=? AND status='pending' "
                      "AND expire_at>? ORDER BY created_at DESC LIMIT 1",
                      (fp, _now())).fetchone()
    if row is None:
        trade_no = _new_trade_no(resource)
        amount = _price(resource)
        subject = "数字人视频工坊（%s）1 次" % resource
        expire_at = _shift(minutes=BILL_TTL_MINUTES)
        resource_id = "%s:%s:%s" % (resource, fp[:8], trade_no[-4:])
        service_id = cfg.get("service_id") or SERVICE_ID_SANDBOX
        con.execute("INSERT INTO pay_orders(out_trade_no,resource,fingerprint,subject,amount,"
                    "currency,service_id,resource_id,status,mode,created_at,expire_at,req_count) "
                    "VALUES(?,?,?,?,?,?,?,?,?,?,?,?,1)",
                    (trade_no, resource, fp, subject, amount, "CNY", service_id,
                     resource_id, "pending", mode, _now(), expire_at))
        row = con.execute("SELECT * FROM pay_orders WHERE out_trade_no=?", (trade_no,)).fetchone()
    else:
        con.execute("UPDATE pay_orders SET req_count=req_count+1 WHERE out_trade_no=?",
                    (row["out_trade_no"],))
    con.commit()
    con.close()

    bill = {
        "version": "1.0",
        "out_trade_no": row["out_trade_no"],
        "amount": row["amount"],
        "currency": row["currency"],
        "subject": row["subject"],
        "resource": "/api/%s" % resource,
        "resource_id": row["resource_id"],
        "service_id": row["service_id"],
        "expire_at": row["expire_at"],
        "merchant": {"name": cfg.get("merchant_name", "数字人视频工坊"),
                     "pid": cfg.get("pid", "")},
        "verify_api": VERIFY_API,
        "fulfillment_api": FULFILL_API,
    }
    if mode == "demo":
        payload = json.dumps({k: v for k, v in bill.items() if k != "merchant"},
                             ensure_ascii=False, sort_keys=True)
        bill["seller_signature"] = _sign(payload, _demo_secret())
    return bill


def probe(resource, query=""):
    """probe：无需付费直接放行；需要付费返回 402；带凭证则转 ack。"""
    cfg = _cfg()
    if not cfg.get("enabled"):
        return Guard(mode="off")
    mode = cfg.get("mode", "demo")
    trial_calls = int(cfg.get("trial_calls", 0))
    if _trial_used() < trial_calls:
        con = _conn()
        con.execute("INSERT INTO pay_orders(out_trade_no,resource,fingerprint,subject,amount,"
                    "currency,service_id,status,mode,created_at,req_count) "
                    "VALUES(?,?,?,?,?,?,?,?,?,?,1)",
                    (_new_trade_no(resource), resource, _fingerprint(resource, query),
                     "免费试用", "0.00", "CNY", cfg.get("service_id") or SERVICE_ID_SANDBOX,
                     "trial", mode, _now()))
        con.commit()
        con.close()
        return Guard(mode="trial")
    return Guard(blocked=True, response=bill_response(_bill(resource, query, cfg, mode)), mode=mode)


def ack(proof_raw, resource, query=""):
    """ack：验付（payment.verify）+ 本地核单 + 幂等判定。"""
    cfg = _cfg()
    mode = cfg.get("mode", "demo")
    try:
        proof = _b64d(proof_raw)
    except (ValueError, UnicodeDecodeError):
        return Guard(blocked=True, response=bill_response(_bill(resource, query, cfg, mode)))

    trade_no = str(proof.get("out_trade_no") or "")
    phash = _proof_hash(proof_raw)
    con = _conn()
    order = con.execute("SELECT * FROM pay_orders WHERE out_trade_no=?", (trade_no,)).fetchone()

    # 同一凭证重放：已履约则直接放行，不再计费、不再上报
    if order is not None and order["status"] == "fulfilled" and order["proof_hash"] == phash:
        con.close()
        return Guard(paid=True, replay=True, order=dict(order), mode=mode)

    if order is None or order["status"] not in ("pending", "paid"):
        con.close()
        return Guard(blocked=True, response=bill_response(_bill(resource, query, cfg, mode)))

    ok, err = _verify_proof(proof, dict(order), cfg, mode)
    if not ok:
        con.execute("UPDATE pay_orders SET confirm_error=? WHERE out_trade_no=?",
                    ("verify:%s" % err, trade_no))
        con.commit()
        con.close()
        return Guard(blocked=True, response=bill_response(_bill(resource, query, cfg, mode)))

    if str(proof.get("amount", "")) != order["amount"]:
        con.execute("UPDATE pay_orders SET confirm_error=? WHERE out_trade_no=?",
                    ("amount_mismatch", trade_no))
        con.commit()
        con.close()
        return Guard(blocked=True, response=bill_response(_bill(resource, query, cfg, mode)))

    if str(proof.get("resource_id", "")) != str(order["resource_id"]):
        con.execute("UPDATE pay_orders SET confirm_error=? WHERE out_trade_no=?",
                    ("resource_mismatch", trade_no))
        con.commit()
        con.close()
        return Guard(blocked=True, response=bill_response(_bill(resource, query, cfg, mode)))

    con.execute("UPDATE pay_orders SET status='paid', proof_hash=?, trade_no=?, paid_at=? "
                "WHERE out_trade_no=?", (phash, str(proof.get("trade_no") or ""), _now(), trade_no))
    con.commit()
    order = dict(con.execute("SELECT * FROM pay_orders WHERE out_trade_no=?", (trade_no,)).fetchone())
    con.close()
    return Guard(paid=True, order=order, mode=mode)


def _verify_proof(proof, order, cfg, mode):
    """验付：demo 用本地密钥校验，live 调支付宝官方 payment.verify。"""
    if mode == "demo":
        payload = json.dumps({k: v for k, v in proof.items() if k != "sign"},
                             ensure_ascii=False, sort_keys=True)
        if not hmac.compare_digest(_sign(payload, _demo_secret()), str(proof.get("sign", ""))):
            return False, "bad_signature"
        try:
            ts = datetime.datetime.strptime(str(proof.get("paid_at") or ""), "%Y-%m-%d %H:%M:%S")
        except ValueError:
            return False, "bad_paid_at"
        if (datetime.datetime.now() - ts).total_seconds() > PROOF_WINDOW_HOURS * 3600:
            return False, "proof_expired"
        return True, ""
    return _alipay_verify(proof, order, cfg)


def _alipay_verify(proof, order, cfg):
    """调 alipay.aipay.agent.payment.verify（需商户私钥与支付宝公钥）。"""
    client, err = _alipay_client(cfg)
    if client is None:
        return False, err
    try:
        resp = client.api_alipay_aipay_agent_payment_verify(
            out_trade_no=order["out_trade_no"],
            trade_no=str(proof.get("trade_no") or ""),
            payment_proof=_b64e(proof),
        )
    except Exception as exc:
        return False, "verify_call_failed:%s" % type(exc).__name__
    body = resp if isinstance(resp, dict) else {}
    if str(body.get("code") or "") == "10000" and str(body.get("active", "true")).lower() == "true":
        return True, ""
    return False, "verify_rejected:%s" % (body.get("sub_code") or body.get("code") or "unknown")


def _alipay_client(cfg):
    try:
        from alipay import AliPay
    except ImportError:
        return None, "missing_alipay_sdk"
    app_id = cfg.get("app_id")
    priv = _read_key(cfg.get("private_key_path"))
    pub = _read_key(cfg.get("alipay_public_key_path"))
    if not (app_id and priv and pub):
        return None, "missing_live_credentials"
    return AliPay(appid=app_id, app_notify_url=None, app_private_key_string=priv,
                  alipay_public_key_string=pub, sign_type="RSA2", debug=False), ""


def _read_key(path):
    if not path:
        return ""
    try:
        with open(path, encoding="utf-8") as fh:
            return fh.read()
    except OSError:
        return ""


def fulfill(g):
    """complete：交付完成后上报回执；幂等重放只放行不再上报。"""
    if not g or not g.paid or g.replay or not g.order:
        return {"status": "skipped"}
    order = g.order
    cfg = _cfg()
    err = ""
    if g.mode == "live":
        client, err = _alipay_client(cfg)
        if client is not None:
            try:
                resp = client.api_alipay_aipay_agent_fulfillment_confirm(
                    out_trade_no=order["out_trade_no"],
                    trade_no=order.get("trade_no") or "")
                body = resp if isinstance(resp, dict) else {}
                if str(body.get("code") or "") != "10000":
                    err = "confirm_rejected:%s" % body.get("sub_code", "unknown")
            except Exception as exc:
                err = "confirm_call_failed:%s" % type(exc).__name__
    con = _conn()
    con.execute("UPDATE pay_orders SET status='fulfilled', fulfilled_at=?, "
                "confirm_at=?, confirm_error=? WHERE out_trade_no=?",
                (_now(), _now() if not err else "", err, order["out_trade_no"]))
    con.commit()
    con.close()
    return {"status": "fulfilled", "confirm_error": err}


def stats(limit=10):
    cfg = _cfg()
    con = _conn()
    rows = [dict(r) for r in con.execute(
        "SELECT out_trade_no,resource,amount,status,mode,created_at,fulfilled_at,"
        "confirm_error FROM pay_orders ORDER BY created_at DESC LIMIT ?", (limit,))]
    agg = {r["status"]: r["n"] for r in con.execute(
        "SELECT status,COUNT(*) n FROM pay_orders GROUP BY status")}
    con.close()
    return {
        "enabled": bool(cfg.get("enabled")),
        "mode": cfg.get("mode", "demo"),
        "prices": PRICES,
        "trial_calls": int(cfg.get("trial_calls", 0)),
        "trial_used": agg.get("trial", 0),
        "orders": agg,
        "recent": rows,
        "flow": ["probe", "402 Payment-Needed", "pay", "Payment-Proof retry",
                 "verify", "complete", "ack"],
    }


def issue_demo_proof(out_trade_no, cfg=None):
    """demo 模式模拟平台下发的 Payment-Proof，仅用于离线联通性自测。"""
    cfg = cfg or _cfg()
    if cfg.get("mode", "demo") != "demo":
        raise RuntimeError("issue_demo_proof 仅适用于 demo 模式")
    con = _conn()
    row = con.execute("SELECT * FROM pay_orders WHERE out_trade_no=?", (out_trade_no,)).fetchone()
    con.close()
    if row is None:
        raise KeyError("订单不存在: %s" % out_trade_no)
    proof = {
        "out_trade_no": out_trade_no,
        "trade_no": "DEMO" + datetime.datetime.now().strftime("%Y%m%d%H%M%S%f"),
        "amount": row["amount"],
        "currency": row["currency"],
        "resource_id": row["resource_id"],
        "paid_at": _now(),
        "channel": "alipay",
    }
    proof["sign"] = _sign(json.dumps(proof, ensure_ascii=False, sort_keys=True), _demo_secret())
    return _b64e(proof)


# ------------------------------------------------------------------ 自检
def selftest():
    """离线六步链自测：probe→402→pay→verify→complete→ack→重放→防篡改。"""
    cfg = _cfg()
    old_enabled, old_mode = cfg.get("enabled"), cfg.get("mode")
    cfg["enabled"], cfg["mode"] = True, "demo"
    with open(CFG_PATH, "w", encoding="utf-8") as fh:
        json.dump({"payment": cfg}, fh, ensure_ascii=False, indent=2)
    results = []
    try:
        resource = "pptx.monthly_report"
        for _ in range(int(cfg.get("trial_calls", 0))):
            g = probe(resource, "selftest")
            results.append(("trial", not g.blocked and g.mode == "trial"))
        g = probe(resource, "selftest")
        bill = _b64d(g.response["headers"]["Payment-Needed"])
        results.append(("402 + Payment-Needed", g.blocked and g.response["status"] == 402
                        and bool(bill.get("seller_signature"))))
        proof = issue_demo_proof(bill["out_trade_no"], cfg)
        g2 = ack(proof, resource, "selftest")
        results.append(("pay + verify", g2.paid and not g2.blocked))
        fr = fulfill(g2)
        results.append(("complete + 回执", fr["status"] == "fulfilled"))
        g3 = ack(proof, resource, "selftest")
        results.append(("ack 同订单重放", g3.paid and g3.replay))
        bad = json.loads(base64.urlsafe_b64decode(proof + "=" * (-len(proof) % 4)).decode("utf-8"))
        bad["amount"] = "0.01"
        bad_payload = json.dumps({k: v for k, v in bad.items() if k != "sign"},
                                 ensure_ascii=False, sort_keys=True)
        bad["sign"] = _sign(bad_payload, _demo_secret())
        g4 = ack(_b64e(bad), resource, "selftest")
        results.append(("篡改金额被拒", g4.blocked))
        ok = all(v for _, v in results)
        for name, v in results:
            print("  [%s] %s" % ("PASS" if v else "FAIL", name))
        return 0 if ok else 1
    finally:
        cfg["enabled"], cfg["mode"] = old_enabled, old_mode
        with open(CFG_PATH, "w", encoding="utf-8") as fh:
            json.dump({"payment": cfg}, fh, ensure_ascii=False, indent=2)


# ------------------------------------------------------------------ HTTP 402 模式
def serve(host="127.0.0.1", port=8311, resource="pptx.monthly_report"):
    """最小 HTTP 服务：真实返回 402 + Payment-Needed，便于端到端核验。

    POST /api/<resource>  无凭证 → 402；带有效 Payment-Proof → 200 + Payment-Receipt
    GET  /api/price       价目表（免费）
    """
    from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

    class Handler(BaseHTTPRequestHandler):
        protocol_version = "HTTP/1.1"

        def _send(self, status, headers, body):
            raw = json.dumps(body, ensure_ascii=False).encode("utf-8")
            self.send_response(status)
            for k, v in headers.items():
                self.send_header(k, v)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(raw)))
            self.end_headers()
            self.wfile.write(raw)

        def do_GET(self):
            if self.path.rstrip("/") in ("/api/price", "/api/price/"):
                return self._send(200, {}, {"prices": PRICES, "currency": "CNY",
                                            "trial_calls": int(_cfg().get("trial_calls", 0))})
            return self._send(404, {}, {"error": "NOT_FOUND"})

        def do_POST(self):
            res = self.path.strip("/").split("/")[-1]
            proof = self.headers.get("Payment-Proof")
            length = int(self.headers.get("Content-Length") or 0)
            self.rfile.read(length) if length else None
            if proof:
                g = ack(proof, res, "")
                if g.blocked:
                    return self._send(g.response["status"], g.response["headers"], g.response["body"])
                fr = fulfill(g)
                return self._send(200, {"Payment-Receipt": g.order["out_trade_no"],
                                        "Payment-Replay": "1" if g.replay else "0"},
                                  {"ok": True, "resource": res,
                                   "order": g.order["out_trade_no"],
                                   "replay": g.replay, "fulfillment": fr})
            g = probe(res, "")
            if g.blocked:
                return self._send(g.response["status"], g.response["headers"], g.response["body"])
            return self._send(200, {}, {"ok": True, "mode": g.mode, "resource": res})

        def log_message(self, fmt, *args):
            sys.stderr.write("[gate] " + (fmt % args) + "\n")

    srv = ThreadingHTTPServer((host, port), Handler)
    print("Payment gate serving on http://%s:%d  (resource=%s)" % (host, port, resource))
    print("  GET  /api/price        -> 价目表")
    print("  POST /api/<resource>   -> 无凭证 402 / 有凭证 200")
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print("\nstopped")
    finally:
        srv.server_close()


# ------------------------------------------------------------------ CLI
def main(argv=None):
    ap = argparse.ArgumentParser(description="Hy个人办公智能体 · 支付宝 AI 按量付费闸口")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("probe", help="probe 探测：放行或返回 402 账单")
    p.add_argument("--resource", required=True)
    p.add_argument("--query", default="")

    p = sub.add_parser("proof", help="demo 模式签发 Payment-Proof")
    p.add_argument("--order", required=True)

    p = sub.add_parser("ack", help="携 Payment-Proof 验付并核单")
    p.add_argument("--proof", required=True)
    p.add_argument("--resource", required=True)
    p.add_argument("--query", default="")

    p = sub.add_parser("fulfill", help="complete：履约回执")
    p.add_argument("--order", required=True)

    p = sub.add_parser("serve", help="启动 HTTP 402 闸口服务")
    p.add_argument("--host", default="127.0.0.1")
    p.add_argument("--port", type=int, default=8311)
    p.add_argument("--resource", default="pptx.monthly_report")

    sub.add_parser("price", help="打印价目表")
    sub.add_parser("stats", help="查看订单与幂等状态")
    sub.add_parser("selftest", help="离线六步链自测")

    args = ap.parse_args(argv)
    if args.cmd == "probe":
        g = probe(args.resource, args.query)
        if g.blocked:
            print(json.dumps(g.response, ensure_ascii=False, indent=2))
            return 2
        print(json.dumps({"status": "pass", "mode": g.mode}, ensure_ascii=False))
        return 0
    if args.cmd == "proof":
        print(issue_demo_proof(args.order))
        return 0
    if args.cmd == "ack":
        g = ack(args.proof, args.resource, args.query)
        if g.blocked:
            print(json.dumps(g.response, ensure_ascii=False, indent=2))
            return 2
        print(json.dumps({"status": "paid", "replay": g.replay,
                          "order": g.order["out_trade_no"]}, ensure_ascii=False))
        return 0
    if args.cmd == "fulfill":
        print(json.dumps(fulfill(Guard(paid=True, mode=_cfg().get("mode", "demo"),
                                       order={"out_trade_no": args.order})), ensure_ascii=False))
        return 0
    if args.cmd == "serve":
        serve(args.host, args.port, args.resource)
        return 0
    if args.cmd == "price":
        print(json.dumps({"prices": PRICES, "currency": "CNY"}, ensure_ascii=False, indent=2))
        return 0
    if args.cmd == "stats":
        print(json.dumps(stats(), ensure_ascii=False, indent=2))
        return 0
    if args.cmd == "selftest":
        return selftest()
    return 1


if __name__ == "__main__":
    sys.exit(main())
