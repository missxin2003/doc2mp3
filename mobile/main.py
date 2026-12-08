# -*- coding: utf-8 -*-
"""
doc2mp3 云端服务：TXT/DOCX 文档转 MP3 + 10 次试用 + 付费墙。

形态：单端口 HTTP 服务（Flask），部署到 sites 沙箱即可。
存储：SQLite 内嵌数据库（试用计数、许可状态），随项目部署，无需外部数据库。
语音：edge-tts 在线神经网络语音（云健男声等），需服务器能访问微软服务。

API：
  GET  /api/config            语音列表 + 试用上限
  GET  /api/quota?device=ID   查询某设备剩余次数/许可状态
  POST /api/convert           上传文档 -> MP3（multipart: file, device, voice, rate）
  POST /api/redeem            兑换许可码 {device, code}
  POST /api/admin/grant       管理员放行（需 ADMIN_TOKEN）
"""

from __future__ import annotations

import asyncio
import base64
import io
import os
import re
import sqlite3
import uuid
from datetime import datetime, timezone
from typing import Optional

import edge_tts
from flask import Flask, jsonify, request, send_from_directory

app = Flask(__name__, static_folder="static", static_url_path="/static")

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "usage.db")
FREE_LIMIT = 10
ADMIN_TOKEN = os.environ.get("DOC2MP3_ADMIN_TOKEN", "local-dev-admin")

# 允许的文档扩展名与大小上限（10 MB）
ALLOWED_EXT = {".txt", ".docx"}
MAX_BYTES = 10 * 1024 * 1024

# 在线语音（中文），云健默认
VOICES = [
    {"id": "zh-CN-YunjianNeural", "name": "云健（男声·视频同款）", "gender": "男"},
    {"id": "zh-CN-YunyangNeural", "name": "云扬（男声·新闻播报）", "gender": "男"},
    {"id": "zh-CN-YunxiNeural", "name": "云希（男声·阳光）", "gender": "男"},
    {"id": "zh-CN-YunxiaNeural", "name": "云夏（男声·少年）", "gender": "男"},
    {"id": "zh-CN-XiaoxiaoNeural", "name": "晓晓（女声·温暖）", "gender": "女"},
    {"id": "zh-CN-XiaoyiNeural", "name": "晓伊（女声·活泼）", "gender": "女"},
]


# ---------------------------------------------------------------- 存储

def db() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db() -> None:
    with db() as conn:
        conn.execute(
            """CREATE TABLE IF NOT EXISTS devices (
                device_id TEXT PRIMARY KEY,
                used       INTEGER NOT NULL DEFAULT 0,
                licensed   INTEGER NOT NULL DEFAULT 0,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )"""
        )
        # 许可码表：code -> 状态（unused/redeemed），兑换时绑定到 device
        conn.execute(
            """CREATE TABLE IF NOT EXISTS licenses (
                code       TEXT PRIMARY KEY,
                redeemed_by TEXT,
                redeemed_at TEXT
            )"""
        )
        # 支付订单表
        conn.execute(
            """CREATE TABLE IF NOT EXISTS orders (
                order_no   TEXT PRIMARY KEY,
                device_id  TEXT NOT NULL,
                amount_fen INTEGER NOT NULL,
                status     TEXT NOT NULL DEFAULT 'pending',
                transaction_id TEXT,
                created_at TEXT NOT NULL,
                paid_at    TEXT
            )"""
        )


init_db()


def _now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def get_device(conn: sqlite3.Connection, device_id: str) -> Optional[sqlite3.Row]:
    return conn.execute(
        "SELECT * FROM devices WHERE device_id = ?", (device_id,)
    ).fetchone()


def ensure_device(conn: sqlite3.Connection, device_id: str) -> sqlite3.Row:
    row = get_device(conn, device_id)
    if row is None:
        conn.execute(
            "INSERT INTO devices(device_id, used, licensed, created_at, updated_at) "
            "VALUES (?, 0, 0, ?, ?)",
            (device_id, _now(), _now()),
        )
        conn.commit()
        row = get_device(conn, device_id)
    return row


def quota_of(device_id: str) -> dict:
    with db() as conn:
        row = ensure_device(conn, device_id)
        if row["licensed"]:
            return {"licensed": True, "used": row["used"], "limit": FREE_LIMIT,
                    "remaining": -1}
        remaining = max(0, FREE_LIMIT - row["used"])
        return {"licensed": False, "used": row["used"], "limit": FREE_LIMIT,
                "remaining": remaining}


# ---------------------------------------------------------------- 文档解析

def extract_text(filename: str, raw: bytes) -> str:
    ext = os.path.splitext(filename.lower())[1]
    if ext == ".txt":
        for enc in ("utf-8-sig", "utf-8", "gb18030", "utf-16", "latin-1"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        else:
            text = raw.decode("utf-8", errors="ignore")
    elif ext == ".docx":
        from docx import Document

        doc = Document(io.BytesIO(raw))
        parts = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
        for table in doc.tables:
            for r in table.rows:
                cells = [c.text.strip() for c in r.cells if c.text.strip()]
                if cells:
                    parts.append("，".join(cells))
        text = "\n".join(parts)
    else:
        raise ValueError(f"不支持的格式：{ext}")

    # 清洗：去控制字符，丢弃无字词的纯标点行（避免 edge-tts 返回空音频）
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", text)
    lines = []
    for line in text.split("\n"):
        line = re.sub(r"[ \t]+", " ", line).strip()
        if line and re.search(r"[\u4e00-\u9fffA-Za-z0-9]", line):
            lines.append(line)
    return "\n".join(lines)


def split_chunks(text: str, max_len: int = 400) -> list[str]:
    chunks: list[str] = []
    sent_end = re.compile(r"(?<=[。！？!?；;])")
    for para in text.split("\n"):
        para = para.strip()
        if not para:
            continue
        buf = ""
        for sent in sent_end.split(para):
            if not sent:
                continue
            while len(sent) > max_len:
                if buf:
                    chunks.append(buf)
                    buf = ""
                chunks.append(sent[:max_len])
                sent = sent[max_len:]
            if buf and len(buf) + len(sent) > max_len:
                chunks.append(buf)
                buf = ""
            buf += sent
        if buf:
            chunks.append(buf)
    return chunks


# ---------------------------------------------------------------- TTS

async def synth(text: str, voice: str, rate_pct: int) -> bytes:
    rate_str = f"{max(-90, min(90, int(rate_pct))):+d}%"
    chunks = split_chunks(text)
    audio = bytearray()

    async def one(chunk: str, tries: int = 4) -> bytes:
        last = None
        for attempt in range(tries):
            buf = bytearray()
            try:
                c = edge_tts.Communicate(chunk, voice, rate=rate_str)
                async for msg in c.stream():
                    if msg["type"] == "audio":
                        buf.extend(msg["data"])
                if buf:
                    return bytes(buf)
                last = RuntimeError("空音频")
            except Exception as exc:  # noqa: BLE001
                last = exc
            await asyncio.sleep(1 + attempt)
        raise RuntimeError(f"合成失败：{last}")

    for chunk in chunks:
        audio.extend(await one(chunk))
    if not audio:
        raise RuntimeError("未产生音频")
    return bytes(audio)


# ---------------------------------------------------------------- 路由

@app.get("/")
def index():
    return send_from_directory(BASE_DIR, "index.html")


@app.get("/manifest.webmanifest")
def manifest():
    # 动态注入 sharecode 到 start_url / scope，保证从主屏幕启动也带鉴权参数
    import json
    with open(os.path.join(BASE_DIR, "static", "manifest.webmanifest"),
              encoding="utf-8") as f:
        m = json.load(f)
    sc = request.args.get("sharecode", "")
    if sc:
        m["start_url"] = "/?sharecode=" + sc
        m["scope"] = "/?sharecode=" + sc
    return jsonify(m)


@app.get("/sw.js")
def service_worker():
    return send_from_directory(os.path.join(BASE_DIR, "static"), "sw.js")


@app.get("/api/config")
def api_config():
    import wxpay
    return jsonify({
        "voices": VOICES,
        "free_limit": FREE_LIMIT,
        "price_fen": int(os.environ.get("PRICE_FEN", "990")),
        "pay_demo": wxpay.config()["demo"],
        "login_enabled": False,
    })


# ---------------------------------------------------------------- 支付

def _grant_device(device_id: str) -> None:
    """把某设备标记为永久许可（支付成功或兑换成功后调用）。"""
    with db() as conn:
        ensure_device(conn, device_id)
        conn.execute(
            "UPDATE devices SET licensed = 1, updated_at = ? WHERE device_id = ?",
            (_now(), device_id),
        )
        conn.commit()


@app.post("/api/pay/create")
def api_pay_create():
    """创建支付订单，返回二维码 code_url。device 必填。"""
    import wxpay
    data = request.get_json(silent=True) or {}
    device = str(data.get("device", "")).strip()
    if not device:
        return jsonify({"error": "缺少 device"}), 400

    amount = int(os.environ.get("PRICE_FEN", "990"))
    try:
        order = wxpay.create_order(device, amount, "文档转语音·永久使用")
    except Exception as exc:  # noqa: BLE001
        return jsonify({"error": str(exc)}), 500

    with db() as conn:
        conn.execute(
            "INSERT INTO orders(order_no, device_id, amount_fen, status, created_at) "
            "VALUES (?, ?, ?, 'pending', ?)",
            (order["order_no"], device, amount, _now()),
        )
        conn.commit()
    return jsonify({
        "order_no": order["order_no"],
        "code_url": order["code_url"],
        "amount_fen": amount,
        "demo": order["demo"],
    })


@app.post("/api/preview")
def api_preview():
    """语音试听：用固定短句合成，不扣试用次数。"""
    voice = request.form.get("voice", VOICES[0]["id"]).strip()
    valid = {v["id"] for v in VOICES}
    if voice not in valid:
        return jsonify({"error": "无效语音"}), 400
    demo_text = "你好，我是" + next((v["name"].split("（")[0] for v in VOICES
                                    if v["id"] == voice), "这段声音") + "。欢迎使用文档转语音。"
    try:
        mp3 = asyncio.run(synth(demo_text, voice, 0))
    except Exception as exc:  # noqa: BLE001
        return jsonify({"error": f"试听失败：{exc}"}), 500
    b64 = base64.b64encode(mp3).decode("ascii")
    return jsonify({"audio_b64": b64})


@app.get("/api/pay/qrcode")
def api_pay_qrcode():
    """把 code_url 生成为 PNG 二维码，避免前端依赖外部库。"""
    import io as _io
    import qrcode

    text = request.args.get("text", "").strip()
    if not text:
        return "", 400
    img = qrcode.make(text)
    buf = _io.BytesIO()
    img.save(buf, format="PNG")
    return flask_response_png(buf.getvalue())


def flask_response_png(data: bytes):
    from flask import Response
    return Response(data, mimetype="image/png",
                    headers={"Cache-Control": "no-store"})


@app.get("/api/pay/status")
def api_pay_status():
    """查询订单状态；真实模式下先主动向微信查单，防止回调丢失。"""
    import wxpay
    order_no = request.args.get("order_no", "").strip()
    device = request.args.get("device", "").strip()
    if not order_no:
        return jsonify({"error": "缺少 order_no"}), 400

    with db() as conn:
        row = conn.execute("SELECT * FROM orders WHERE order_no = ?",
                           (order_no,)).fetchone()
    if row is None:
        return jsonify({"error": "订单不存在"}), 404
    if device and row["device_id"] != device:
        return jsonify({"error": "订单不属于该设备"}), 403

    # 真实模式且未支付时主动查单
    if row["status"] == "pending" and not wxpay.config()["demo"]:
        try:
            result = wxpay.query_order(order_no)
            state = result.get("trade_state", "")
            if state == "SUCCESS":
                with db() as conn:
                    conn.execute(
                        "UPDATE orders SET status='paid', transaction_id=?, paid_at=? "
                        "WHERE order_no=? AND status='pending'",
                        (result.get("transaction_id", ""), _now(), order_no),
                    )
                    conn.commit()
                _grant_device(row["device_id"])
                row = dict(row)
                row["status"] = "paid"
        except Exception:
            pass  # 查单失败不影响前端轮询，下次再查

    status = row["status"]
    return jsonify({
        "status": status,
        "licensed": status == "paid",
        "amount_fen": row["amount_fen"],
        "quota": quota_of(row["device_id"]),
    })


@app.post("/api/pay/notify")
def api_pay_notify():
    """微信支付 v3 回调：验签解密 -> 标记订单已付 -> 放行设备。"""
    import wxpay
    body = request.get_data()
    try:
        result = wxpay.verify_and_decrypt_callback(request.headers, body)
    except Exception as exc:  # noqa: BLE001
        return jsonify({"code": "FAIL", "message": str(exc)[:200]}), 400

    order_no = result.get("out_trade_no", "")
    state = result.get("trade_state", "")
    if not order_no or state != "SUCCESS":
        return jsonify({"code": "SUCCESS"})  # 非成功通知无需处理

    with db() as conn:
        row = conn.execute("SELECT * FROM orders WHERE order_no = ?",
                           (order_no,)).fetchone()
        if row is None:
            return jsonify({"code": "SUCCESS"})
        if row["status"] != "paid":
            conn.execute(
                "UPDATE orders SET status='paid', transaction_id=?, paid_at=? "
                "WHERE order_no=?",
                (result.get("transaction_id", ""), _now(), order_no),
            )
            conn.commit()
            device_id = row["device_id"]
        else:
            device_id = None  # 幂等：已处理过不再重复放行
    if device_id:
        _grant_device(device_id)
    return jsonify({"code": "SUCCESS"})


@app.post("/api/pay/mock-confirm")
def api_pay_mock_confirm():
    """演示模式专用：模拟支付成功，用于跑通流程。真实模式下拒绝。"""
    import wxpay
    if not wxpay.config()["demo"]:
        return jsonify({"error": "真实支付模式不支持模拟确认"}), 403
    data = request.get_json(silent=True) or {}
    order_no = str(data.get("order_no", "")).strip()
    if not order_no:
        return jsonify({"error": "缺少 order_no"}), 400
    with db() as conn:
        row = conn.execute("SELECT * FROM orders WHERE order_no = ?",
                           (order_no,)).fetchone()
        if row is None:
            return jsonify({"error": "订单不存在"}), 404
        if row["status"] != "paid":
            conn.execute(
                "UPDATE orders SET status='paid', transaction_id=?, paid_at=? WHERE order_no=?",
                ("MOCK-" + order_no, _now(), order_no),
            )
            conn.commit()
        device_id = row["device_id"]
    _grant_device(device_id)
    return jsonify({"ok": True, "quota": quota_of(device_id)})


@app.get("/api/quota")
def api_quota():
    device = request.args.get("device", "").strip()
    if not device:
        return jsonify({"error": "缺少 device"}), 400
    return jsonify(quota_of(device))


@app.post("/api/convert")
def api_convert():
    device = request.form.get("device", "").strip()
    voice = request.form.get("voice", VOICES[0]["id"]).strip()
    try:
        rate = int(request.form.get("rate", "0"))
    except ValueError:
        rate = 0
    file = request.files.get("file")
    pasted = request.form.get("text", "").strip()

    if not device:
        return jsonify({"error": "缺少 device"}), 400
    valid_voices = {v["id"] for v in VOICES}
    if voice not in valid_voices:
        return jsonify({"error": "无效语音"}), 400

    # 试用量校验（服务端权威）
    with db() as conn:
        row = ensure_device(conn, device)
        if not row["licensed"] and row["used"] >= FREE_LIMIT:
            return jsonify({"error": "免费试用已用完", "need_pay": True,
                            "quota": quota_of(device)}), 402

    # 取文本
    try:
        if file and file.filename:
            ext = os.path.splitext(file.filename.lower())[1]
            if ext not in ALLOWED_EXT:
                return jsonify({"error": "仅支持 TXT / DOCX"}), 400
            raw = file.read(MAX_BYTES + 1)
            if len(raw) > MAX_BYTES:
                return jsonify({"error": "文件超过 10 MB"}), 413
            text = extract_text(file.filename, raw)
        else:
            text = pasted
    except Exception as exc:  # noqa: BLE001
        return jsonify({"error": f"文档解析失败：{exc}"}), 400

    if not text:
        return jsonify({"error": "文档中没有可朗读的文字"}), 400
    if len(text) > 60000:
        return jsonify({"error": "文本过长（上限 6 万字）"}), 413

    # 合成
    try:
        mp3 = asyncio.run(synth(text, voice, rate))
    except Exception as exc:  # noqa: BLE001
        return jsonify({"error": f"语音合成失败：{exc}"}), 500

    # 合成成功后才扣次数
    with db() as conn:
        row = get_device(conn, device)
        if row and not row["licensed"]:
            conn.execute(
                "UPDATE devices SET used = used + 1, updated_at = ? WHERE device_id = ?",
                (_now(), device),
            )
            conn.commit()

    b64 = base64.b64encode(mp3).decode("ascii")
    safe = re.sub(r"[^A-Za-z0-9_\u4e00-\u9fff-]", "_",
                  os.path.splitext(file.filename if file and file.filename else "朗读")[0])[:40]
    return jsonify({
        "audio_b64": b64,
        "filename": f"{safe}.mp3",
        "bytes": len(mp3),
        "quota": quota_of(device),
    })


@app.post("/api/redeem")
def api_redeem():
    """兑换许可码。支付接入后，由支付回调写入 licenses 表即可，前端无需改动。"""
    data = request.get_json(silent=True) or {}
    device = str(data.get("device", "")).strip()
    code = str(data.get("code", "")).strip().upper()
    if not device or not code:
        return jsonify({"error": "缺少 device 或 code"}), 400

    with db() as conn:
        lic = conn.execute("SELECT * FROM licenses WHERE code = ?", (code,)).fetchone()
        if lic is None:
            return jsonify({"error": "许可码无效"}), 404
        if lic["redeemed_by"] and lic["redeemed_by"] != device:
            return jsonify({"error": "该许可码已被使用"}), 409
        conn.execute(
            "UPDATE devices SET licensed = 1, updated_at = ? WHERE device_id = ?",
            (_now(), device),
        )
        conn.execute(
            "UPDATE licenses SET redeemed_by = ?, redeemed_at = ? WHERE code = ?",
            (device, _now(), code),
        )
        conn.commit()
    return jsonify({"ok": True, "quota": quota_of(device)})


@app.post("/api/admin/grant")
def api_admin_grant():
    data = request.get_json(silent=True) or {}
    if str(data.get("token", "")) != ADMIN_TOKEN:
        return jsonify({"error": "无权访问"}), 403
    device = str(data.get("device", "")).strip()
    if not device:
        return jsonify({"error": "缺少 device"}), 400
    with db() as conn:
        ensure_device(conn, device)
        conn.execute(
            "UPDATE devices SET licensed = 1, updated_at = ? WHERE device_id = ?",
            (_now(), device),
        )
        conn.commit()
    return jsonify({"ok": True, "quota": quota_of(device)})


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "3000"))
    app.run(host="0.0.0.0", port=port, debug=False, threaded=True)
