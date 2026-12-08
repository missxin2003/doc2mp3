# -*- coding: utf-8 -*-
"""
微信支付 Native（扫码）模块 · API v3

凭证全部从环境变量读取，绝不写入代码或数据库：
  WX_MCHID          商户号
  WX_APPID          绑定的 AppID（公众号/小程序/开放平台应用）
  WX_SERIAL_NO      商户 API 证书序列号
  WX_PRIVATE_KEY    商户 API 私钥（PEM 文本，\\n 会被还原为换行）
  WX_API_V3_KEY     APIv3 密钥（32 字节）
  WX_NOTIFY_URL     支付回调地址（公网 HTTPS，需带 sharecode 以过网关鉴权）

凭证未配置齐全时进入演示模式（DEMO_MODE=1 可强制演示）：
  - 仍能创建订单、弹出二维码（二维码指向演示页）
  - 通过 /api/pay/mock-confirm 模拟支付成功，用于跑通全流程
真实模式下实调用微信下单/查单，并对回调做 RSA 验签 + AES-GCM 解密。
"""

from __future__ import annotations

import base64
import json
import os
import time
import uuid
from datetime import datetime, timezone

API_BASE = "https://api.mch.weixin.qq.com"

# 订单有效期（分钟）
ORDER_TTL_MIN = 15


def _key_text() -> str:
    raw = os.environ.get("WX_PRIVATE_KEY", "")
    return raw.replace("\\n", "\n")


def config() -> dict:
    mchid = os.environ.get("WX_MCHID", "").strip()
    appid = os.environ.get("WX_APPID", "").strip()
    serial = os.environ.get("WX_SERIAL_NO", "").strip()
    key = _key_text().strip()
    v3key = os.environ.get("WX_API_V3_KEY", "").strip()
    notify = os.environ.get("WX_NOTIFY_URL", "").strip()
    demo_forced = os.environ.get("DEMO_MODE", "0") == "1"
    real_ready = bool(mchid and appid and serial and key and v3key and notify)
    return {
        "mchid": mchid, "appid": appid, "serial": serial,
        "key": key, "v3key": v3key, "notify": notify,
        "demo": demo_forced or not real_ready,
    }


def _rsa_sign(cfg: dict, message: str) -> str:
    from cryptography.hazmat.primitives import hashes, serialization
    from cryptography.hazmat.primitives.asymmetric import padding

    private_key = serialization.load_pem_private_key(
        cfg["key"].encode("utf-8"), password=None
    )
    signature = private_key.sign(
        message.encode("utf-8"),
        padding.PKCS1v15(),
        hashes.SHA256(),
    )
    return base64.b64encode(signature).decode("ascii")


def _auth_header(cfg: dict, method: str, url_path: str, body: str = "") -> str:
    nonce = uuid.uuid4().hex
    timestamp = str(int(time.time()))
    message = f"{method}\n{url_path}\n{timestamp}\n{nonce}\n{body}\n"
    sign = _rsa_sign(cfg, message)
    return (
        'WECHATPAY2-SHA256-RSA2048 '
        f'mchid="{cfg["mchid"]}",nonce_str="{nonce}",'
        f'signature="{sign}",timestamp="{timestamp}",serial_no="{cfg["serial"]}"'
    )


def new_order_no() -> str:
    ts = datetime.now(timezone.utc).strftime("%Y%m%d%H%M%S")
    return f"D2M{ts}{uuid.uuid4().hex[:8].upper()}"


def create_order(device_id: str, amount_fen: int, description: str) -> dict:
    """创建 Native 支付订单，返回 (order_no, code_url, demo)。"""
    cfg = config()
    order_no = new_order_no()
    if cfg["demo"]:
        # 演示模式：二维码指向一个说明页，扫码后用户仍可用订单号模拟确认
        demo_url = ("https://example.com/demo-pay?order=" + order_no +
                    "&amount=" + str(amount_fen))
        return {"order_no": order_no, "code_url": demo_url, "demo": True}

    import urllib.request
    import urllib.error

    path = "/v3/pay/transactions/native"
    payload = {
        "mchid": cfg["mchid"],
        "out_trade_no": order_no,
        "appid": cfg["appid"],
        "description": description,
        "notify_url": cfg["notify"],
        "amount": {"total": amount_fen, "currency": "CNY"},
    }
    body = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    auth = _auth_header(cfg, "POST", path, body)
    req = urllib.request.Request(
        API_BASE + path,
        data=body.encode("utf-8"),
        headers={
            "Authorization": auth,
            "Content-Type": "application/json",
            "Accept": "application/json",
            "User-Agent": "doc2mp3-mobile/1.0",
        },
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=20) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        return {"order_no": order_no, "code_url": data["code_url"], "demo": False}
    except urllib.error.HTTPError as exc:
        detail = exc.read().decode("utf-8", "ignore")
        raise RuntimeError(f"微信下单失败（HTTP {exc.code}）：{detail[:300]}") from exc


def query_order(order_no: str) -> dict:
    """主动查单，返回 {'trade_state': '...', 'transaction_id': '...'}。"""
    cfg = config()
    if cfg["demo"]:
        return {"trade_state": "NOTPAY", "transaction_id": ""}
    import urllib.parse
    import urllib.request
    import urllib.error

    path = ("/v3/pay/transactions/out-trade-no/" + order_no +
            "?mchid=" + urllib.parse.quote(cfg["mchid"]))
    auth = _auth_header(cfg, "GET", path)
    req = urllib.request.Request(
        API_BASE + path,
        headers={"Authorization": auth, "Accept": "application/json",
                 "User-Agent": "doc2mp3-mobile/1.0"},
        method="GET",
    )
    try:
        with urllib.request.urlopen(req, timeout=20) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        return {"trade_state": data.get("trade_state", ""),
                "transaction_id": data.get("transaction_id", "")}
    except urllib.error.HTTPError as exc:
        detail = exc.read().decode("utf-8", "ignore")
        if exc.code == 404:
            return {"trade_state": "NOTFOUND", "transaction_id": ""}
        raise RuntimeError(f"微信查单失败（HTTP {exc.code}）：{detail[:300]}") from exc


def verify_and_decrypt_callback(headers, body: bytes) -> dict:
    """验证微信支付 v3 回调签名并解密资源，返回解密后的 JSON。"""
    cfg = config()
    if cfg["demo"]:
        # 演示模式不做签名校验
        return {"out_trade_no": "", "trade_state": "SUCCESS",
                "transaction_id": "", "_demo": True}

    from cryptography.hazmat.primitives import hashes, serialization
    from cryptography.hazmat.primitives.asymmetric import padding as asym_padding
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM

    serial = headers.get("Wechatpay-Serial", "")
    timestamp = headers.get("Wechatpay-Timestamp", "")
    nonce = headers.get("Wechatpay-Nonce", "")
    signature = headers.get("Wechatpay-Signature", "")
    if not all([serial, timestamp, nonce, signature]):
        raise ValueError("回调缺少签名头")

    # 获取微信支付平台证书（按序列号），用于验签
    platform_cert = _get_platform_cert(serial)
    message = f"{timestamp}\n{nonce}\n{body.decode('utf-8')}\n"
    public_key = platform_cert.public_key()
    try:
        public_key.verify(base64.b64decode(signature), message.encode("utf-8"),
                          asym_padding.PKCS1v15(), hashes.SHA256())
    except Exception as exc:  # noqa: BLE001
        raise ValueError(f"回调验签失败：{exc}") from exc

    payload = json.loads(body.decode("utf-8"))
    resource = payload.get("resource", {})
    algo = resource.get("algorithm", "")
    if algo != "AEAD_AES_256_GCM":
        raise ValueError(f"不支持的加密算法：{algo}")
    aes = AESGCM(cfg["v3key"].encode("utf-8"))
    plain = aes.decrypt(
        base64.b64decode(resource["nonce"]),
        base64.b64decode(resource["ciphertext"]),
        resource.get("associated_data", "").encode("utf-8"),
    )
    return json.loads(plain.decode("utf-8"))


# 平台证书缓存：serial -> x509.Certificate
_PLATFORM_CERTS: dict = {}


def _get_platform_cert(serial: str):
    from cryptography import x509

    if serial in _PLATFORM_CERTS:
        return _PLATFORM_CERTS[serial]
    cfg = config()
    import urllib.request

    path = "/v3/certificates"
    auth = _auth_header(cfg, "GET", path)
    req = urllib.request.Request(
        API_BASE + path,
        headers={"Authorization": auth, "Accept": "application/json",
                 "User-Agent": "doc2mp3-mobile/1.0"},
        method="GET",
    )
    with urllib.request.urlopen(req, timeout=20) as resp:
        data = json.loads(resp.read().decode("utf-8"))
    aes = AESGCM(cfg["v3key"].encode("utf-8"))
    for item in data.get("data", []):
        enc = item.get("encrypt_certificate", {})
        cert_der = aes.decrypt(
            base64.b64decode(enc["nonce"]),
            base64.b64decode(enc["ciphertext"]),
            enc.get("associated_data", "").encode("utf-8"),
        )
        cert = x509.load_der_x509_certificate(cert_der)
        s = item.get("serial_no") or hex(cert.serial_number)[2:].upper()
        _PLATFORM_CERTS[s] = cert
    if serial not in _PLATFORM_CERTS:
        raise ValueError(f"找不到序列号 {serial} 对应的平台证书")
    return _PLATFORM_CERTS[serial]
