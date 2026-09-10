# -*- coding: utf-8 -*-
"""
诊断 /open-api 鉴权：白名单加上后再测一遍 7+ 种 sign 策略
"""
import json
import hashlib
import time
import uuid
import hmac
import requests
import os

APP_KEY = os.environ.get("OPENAPI_APP_KEY", "YOUR_APP_KEY")
APP_SECRET = os.environ.get("OPENAPI_APP_SECRET", "YOUR_APP_SECRET")
BASE = "https://openapi.example.com"

def show(label, resp, body):
    text = resp.text
    try:
        d = resp.json()
        code = d.get("code")
        msg = d.get("msg")
    except Exception:
        code, msg = "?", text[:200]
    print(f"=== {label} ===")
    print(f"URL: {resp.url}")
    print(f"HTTP {resp.status_code}: code={code} msg={msg}")
    if isinstance(msg, dict):
        for k, v in msg.items():
            print(f"  {k} = {v}")
    print()


def md5(s):
    return hashlib.md5(s.encode('utf-8')).hexdigest()


def test(label, method, url, **kwargs):
    r = requests.request(method, url, timeout=15, **kwargs)
    body = kwargs.get("json") or kwargs.get("data") or {}
    show(label, r, body)


# 公共 body
biz_body = {"page": 1, "page_size": 3}
body_str_compact = json.dumps(biz_body, ensure_ascii=False, separators=(',', ':'))
body_str_spaced = json.dumps(biz_body, ensure_ascii=False)
nonce = uuid.uuid4().hex[:12]
ts = str(int(time.time()))

auth_q = {
    "app_key": APP_KEY,
    "nonce": nonce,
    "timestamp": ts,
}

print(f"nonce={nonce} ts={ts}")
print(f"body_compact={body_str_compact}")
print()

# 1. 基线：sign on body-compact + secret，4 auth in query
sign1 = md5(body_str_compact + APP_SECRET)
test("1. sign=MD5(body+sec) auth_in_query",
     "POST", f"{BASE}/open-api/express/list",
     params={**auth_q, "sign": sign1},
     json=biz_body)

# 2. sign on spaced body + secret
sign2 = md5(body_str_spaced + APP_SECRET)
test("2. sign=MD5(body_spaced+sec)",
     "POST", f"{BASE}/open-api/express/list",
     params={**auth_q, "sign": sign2},
     json=biz_body)

# 3. sign on body + auth params concat
sign3 = md5(body_str_compact + APP_KEY + nonce + ts + APP_SECRET)
test("3. sign=MD5(body+key+nonce+ts+sec)",
     "POST", f"{BASE}/open-api/express/list",
     params={**auth_q, "sign": sign3},
     json=biz_body)

# 4. sign on auth params only (no body)
sign4 = md5(APP_KEY + nonce + ts + APP_SECRET)
test("4. sign=MD5(key+nonce+ts+sec) bodyless-sign",
     "POST", f"{BASE}/open-api/express/list",
     params={**auth_q, "sign": sign4},
     json=biz_body)

# 5. sign on app_secret + body (reverse)
sign5 = md5(APP_SECRET + body_str_compact)
test("5. sign=MD5(sec+body)",
     "POST", f"{BASE}/open-api/express/list",
     params={**auth_q, "sign": sign5},
     json=biz_body)

# 6. 全部放 form-urlencoded (不是 json)
sign6 = md5(body_str_compact + APP_SECRET)
form = {**auth_q, "sign": sign6, **biz_body}
test("6. all-in-form-data sign=MD5(body+sec)",
     "POST", f"{BASE}/open-api/express/list",
     data=form)

# 7. 全部放 form-urlencoded，sign on form_all
form_str = json.dumps(form, separators=(',', ':'), ensure_ascii=False)
sign7 = md5(form_str + APP_SECRET)
test("7. all-in-form-data sign=MD5(merged_form+sec)",
     "POST", f"{BASE}/open-api/express/list",
     data={**form, "sign": sign7})

# 8. HMAC-SHA256 on body+secret (有些平台用 HMAC)
sign8 = hmac.new(APP_SECRET.encode(), body_str_compact.encode(), hashlib.sha256).hexdigest()
test("8. HMAC-SHA256(sec, body) auth_in_query",
     "POST", f"{BASE}/open-api/express/list",
     params={**auth_q, "sign": sign8},
     json=biz_body)

# 9. sign=MD5(secret+key+nonce+ts+body) 全串
sign9 = md5(APP_SECRET + APP_KEY + nonce + ts + body_str_compact)
test("9. sign=MD5(sec+key+nonce+ts+body)",
     "POST", f"{BASE}/open-api/express/list",
     params={**auth_q, "sign": sign9},
     json=biz_body)

# 10. 全部放 body (4 auth + biz) - sign on body_only
sign10 = md5(body_str_compact + APP_SECRET)
all_body = {**auth_q, "sign": sign10, **biz_body}
test("10. all-in-json sign=MD5(body_only+sec)",
     "POST", f"{BASE}/open-api/express/list",
     json=all_body)

# 11. 全部放 body，sign on 全 body
sign11 = md5(json.dumps(all_body, separators=(',', ':'), ensure_ascii=False) + APP_SECRET)
all_body11 = {**auth_q, "sign": sign11, **biz_body}
test("11. all-in-json sign=MD5(full_body+sec)",
     "POST", f"{BASE}/open-api/express/list",
     json=all_body11)

# 12. timestamp 改用毫秒
ts_ms = str(int(time.time() * 1000))
auth_q_ms = {"app_key": APP_KEY, "nonce": uuid.uuid4().hex[:12], "timestamp": ts_ms}
sign12 = md5(body_str_compact + APP_SECRET)
test("12. ts_ms sign=MD5(body+sec)",
     "POST", f"{BASE}/open-api/express/list",
     params={**auth_q_ms, "sign": sign12},
     json=biz_body)

# 13. nonce 16 字符
nonce16 = uuid.uuid4().hex[:16]
auth_q16 = {"app_key": APP_KEY, "nonce": nonce16, "timestamp": ts}
sign13 = md5(body_str_compact + APP_SECRET)
test("13. nonce_16 sign=MD5(body+sec)",
     "POST", f"{BASE}/open-api/express/list",
     params={**auth_q16, "sign": sign13},
     json=biz_body)

print("done")
