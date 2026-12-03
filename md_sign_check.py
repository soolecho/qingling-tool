# -*- coding: utf-8 -*-
"""
离线校验 SecretKey（不联网、不发请求）
======================================
用途：手上有一条能用的 sign（例如从明道云 API 文档页复制的那条 URL 里
      的 sign=...），再加上一个疑似 SecretKey，本地反算一遍，看能不能
      算出**完全相同**的 sign。

能算出来 → SecretKey 正确，而且算法确定，可以直接填进「签名密钥」，
           以后换表、换应用都不用再粘 URL。
算不出来 → SecretKey 不对（或已被重置 / 复制带空格 / 属于别的应用）。

为什么能这么验：sign 是 **静态** 的（那条 URL 里只有 appKey 和 sign，
没有 timestamp），说明它只由 appKey + secretKey 决定，与时间无关。
所以同一个 appKey/secretKey 永远算出同一个 sign，可以离线复现。

用法：
    python md_sign_check.py --appkey 0123456789abcdef ^
        --secret 你的SecretKey ^
        --sign "NmE1MTc1NDkxZTc4YTBlYzFiYTg1ODljNTI5MWI5MTljNDVlZWU3ZTZmYTZmZDUzMDMwMDRiZDE5MWU0MTE1MQ=="

也可以直接把整条 URL 传进来，appKey 和 sign 自动解析：
    python md_sign_check.py --url "http://.../v1/open/app/get?appKey=xxx&sign=yyy" --secret 你的SecretKey
"""

import argparse
import base64
import hashlib
import hmac
import sys

# 明文拼法候选：全部是「与时间无关」的写法（静态 sign 只能是这些之一）。
# 键名大小写、连接符、顺序、是否带空 Timestamp，都覆盖到。
TEMPLATES = [
    ("官方键名", "AppKey={a}&SecretKey={s}"),
    ("官方键名(小写)", "appKey={a}&secretKey={s}"),
    ("官方键名+空Timestamp", "AppKey={a}&SecretKey={s}&Timestamp="),
    ("官方键名+Timestamp=0", "AppKey={a}&SecretKey={s}&Timestamp=0"),
    ("键名反序", "SecretKey={s}&AppKey={a}"),
    ("裸拼 secret+appKey", "{s}{a}"),
    ("裸拼 appKey+secret", "{a}{s}"),
    ("冒号 secret:appKey", "{s}:{a}"),
    ("冒号 appKey:secret", "{a}:{s}"),
    ("下划线 secret_appKey", "{s}_{a}"),
    ("下划线 appKey_secret", "{a}_{s}"),
]

HMAC_TEMPLATES = [
    ("HMAC(secret, appKey)", "{a}"),
    ("HMAC(secret, AppKey=..&SecretKey=..)", "AppKey={a}&SecretKey={s}"),
    ("HMAC(secret, secret+appKey)", "{s}{a}"),
    ("HMAC(secret, appKey+secret)", "{a}{s}"),
]


def b64hex(text):
    """官方写法：base64( sha256(明文).hexdigest() )，长度 88。"""
    return base64.b64encode(
        hashlib.sha256(text.encode("utf-8")).hexdigest().encode("utf-8")
    ).decode("utf-8")


def b64hex_upper(text):
    return base64.b64encode(
        hashlib.sha256(text.encode("utf-8")).hexdigest().upper().encode("utf-8")
    ).decode("utf-8")


def b64raw(text):
    """少数版本：base64(32 字节裸摘要)，长度 44。"""
    return base64.b64encode(
        hashlib.sha256(text.encode("utf-8")).digest()
    ).decode("utf-8")


def hmac_b64hex(key, text):
    return base64.b64encode(
        hmac.new(key.encode("utf-8"), text.encode("utf-8"),
                 hashlib.sha256).hexdigest().encode("utf-8")
    ).decode("utf-8")


def explain_sign(sign):
    """把 sign 解回可读信息，帮助判断它是什么。"""
    print("—— 这条 sign 是什么 ——")
    print(f"长度：{len(sign)} 位 base64")
    try:
        raw = base64.b64decode(sign).decode("ascii")
    except Exception:
        print("无法按 base64 解开（不是标准的 base64 字符串）")
        return
    print(f"解开后：{len(raw)} 位 —— {raw}")
    if len(raw) == 64 and all(c in "0123456789abcdef" for c in raw):
        print("形态：sha256 的十六进制串（64 位小写 hex）")
        print("结论：这是**签名结果**，base64 包装了 sha256(...).hexdigest()，")
        print("      不是密钥本身。sha256 不可逆，无法从它反推出 SecretKey。")
    elif len(raw) == 64:
        print("形态：sha256 十六进制串（含大小写混合）")
    else:
        print("形态：非 sha256 hex，可能是别的摘要/编码")
    print()


def parse_url(url):
    """从整条 API 地址里取 appKey / sign。"""
    from urllib.parse import parse_qs, urlparse
    q = parse_qs(urlparse(url).query)
    return ((q.get("appKey") or q.get("appkey") or [""])[0],
            (q.get("sign") or [""])[0])


def main():
    ap = argparse.ArgumentParser(description="离线校验明道云 SecretKey")
    ap.add_argument("--url", help="整条带 appKey&sign 的地址（可代替 --appkey/--sign）")
    ap.add_argument("--appkey", default="", help="AppKey")
    ap.add_argument("--secret", required=True, help="疑似 SecretKey")
    ap.add_argument("--sign", default="", help="目标 sign（要用它比对）")
    args = ap.parse_args()

    app_key, sign = args.appkey, args.sign
    if args.url:
        ua, us = parse_url(args.url)
        app_key = app_key or ua
        sign = sign or us
    if not app_key or not sign:
        print("缺少参数：需要 appKey 和 sign（用 --url 一次给也行）")
        return 2

    secret = args.secret.strip()
    if secret != args.secret:
        print("提示：SecretKey 首尾有空白，已自动去掉（复制时常见）\n")

    explain_sign(sign)

    print(f"AppKey：{app_key}")
    print(f"SecretKey：{secret[:4]}{'*' * max(0, len(secret) - 8)}"
          f"{secret[-4:] if len(secret) > 8 else ''}（共 {len(secret)} 位）")
    print()

    hits = []
    for name, tpl in TEMPLATES:
        text = tpl.format(a=app_key, s=secret)
        for algo_name, fn in (("base64(hex)", b64hex),
                              ("base64(HEX)", b64hex_upper),
                              ("base64(raw)", b64raw)):
            got = fn(text)
            if got == sign:
                hits.append((name, algo_name, text))
    for name, tpl in HMAC_TEMPLATES:
        text = tpl.format(a=app_key, s=secret)
        if hmac_b64hex(secret, text) == sign:
            hits.append((name, "HMAC base64(hex)", text))

    if hits:
        print("✅ 命中！SecretKey 是对的，可以放心填进「签名密钥」：")
        for name, algo, text in hits:
            print(f"\n   拼法：{name}")
            print(f"   算法：sha256 → base64（{algo}）")
            print(f"   明文：{text.replace(secret, '<SecretKey>')}")
            print("   对应的签名档：sign_mode=hap / sign_use_timestamp=false")
        print("\n把 SecretKey 填进界面「签名密钥」，服务地址填到")
        print("http://mingdao.example.com:8880/nocode/api 即可，不必再粘整条 URL。")
        return 0

    print("❌ 19 种静态拼法全部算不出这条 sign。这说明 SecretKey 不是这一串。")
    print("\n可能的原因，按概率排：")
    print("  1) 这个 SecretKey 属于别的应用（不同应用 = 不同 AppKey + 不同密钥）")
    print("  2) 后台重新生成过 SecretKey，旧值已失效")
    print("  3) 复制时带了不可见字符（全角空格 / 换行 / 零宽字符）")
    print("  4) 这条 sign 其实是带时间戳算的，不是静态（那就无法离线复现）")
    print("\n注意：把 sign 本身当 SecretKey 填进去，一定算不出来——")
    print("      sign 是结果，SecretKey 是原料，两者不能互换。")
    return 1


if __name__ == "__main__":
    sys.exit(main())
