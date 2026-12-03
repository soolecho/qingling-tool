# -*- coding: utf-8 -*-
"""站点登录（site_login）单元测试。全部离线，不碰内网。

覆盖：
  1. RSA 公钥解析：真站公钥（1024 位）+ 自制迷你密钥对
  2. PKCS#1 v1.5 加密回环：解密回明文，填充结构 00 02 … 00 正确
  3. 密码加密 = md5(userid+password) 再 RSA（跟 login.js 一致）
  4. Cookie 按路径/域名挑选
  5. 会话落盘回显 + 密码混淆
  6. 登录页 lt/execution 提取（用真登录页 HTML 片段）
  7. 短信响应解析（复刻 charAt 语义）
  8. 会话续命/失效判断（假 session，不发网络）
运行：python test_site_login.py
"""
import base64
import hashlib
import json
import os
import shutil
import sys
import tempfile
from datetime import datetime, timedelta

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import app_paths
import site_login as sl

PASS, FAIL = 0, 0


def check(name, cond, extra=""):
    global PASS, FAIL
    if cond:
        PASS += 1
        print(f"  [OK] {name}")
    else:
        FAIL += 1
        print(f"  [FAIL] {name} {extra}")


# ------------------------------------------------------------- 迷你 RSA

def _is_prime(n):
    if n < 2:
        return False
    for p in (2, 3, 5, 7, 11, 13, 17, 19, 23, 29, 31, 37):
        if n % p == 0:
            return n == p
    d, r = n - 1, 0
    while d % 2 == 0:
        d //= 2
        r += 1
    for a in (2, 3, 5, 7, 11, 13, 17, 19, 23, 29, 31, 37):
        x = pow(a, d, n)
        if x in (1, n - 1):
            continue
        for _ in range(r - 1):
            x = x * x % n
            if x == n - 1:
                break
        else:
            return False
    return True


def _next_prime(n):
    while not _is_prime(n):
        n += 1
    return n

def _der_len(n):
    if n < 0x80:
        return bytes([n])
    b = n.to_bytes((n.bit_length() + 7) // 8, "big")
    return bytes([0x80 | len(b)]) + b


def _der(tag, body):
    return bytes([tag]) + _der_len(len(body)) + body


def _der_int(x):
    b = x.to_bytes(max(1, (x.bit_length() + 7) // 8), "big")
    if b[0] & 0x80:
        b = b"\x00" + b
    return _der(0x02, b)


def make_spki(n, e):
    """拼一个迷你版 DER SubjectPublicKeyInfo（跟真公钥同构）。"""
    rsa_key = _der(0x30, _der_int(n) + _der_int(e))
    alg = _der(0x30, _der(0x06, bytes.fromhex("2a864886f70d010101"))
               + _der(0x05, b""))
    return _der(0x30, alg + _der(0x03, b"\x00" + rsa_key))


def decrypt(priv, cipher_bytes):
    """迷你密钥解密：m = c^d mod n。"""
    c = int.from_bytes(cipher_bytes, "big")
    m = pow(c, priv["d"], priv["n"])
    k = (priv["n"].bit_length() + 7) // 8
    return m.to_bytes(k, "big")


def main():
    tmp = tempfile.mkdtemp(prefix="qlsite_")
    old_base = app_paths.base_dir
    app_paths.base_dir = lambda: tmp
    try:
        # ---- 1. 真站公钥解析
        n, e = sl.parse_spki(sl.DEFAULT_PUBKEY_B64)
        check("真公钥是 RSA-1024", n.bit_length() == 1024,
              f"实际 {n.bit_length()} 位")
        check("真公钥指数 65537", e == 65537, f"实际 {e}")

        # ---- 迷你密钥对：两个 ~171 位素数 → n 约 341 位（k=43 字节），
        #      k-11 = 32 正好装下 32 字节 md5 摘要 + 8 字节 PKCS 随机填充
        p = _next_prime(1 << 170)
        q = _next_prime(p + 1000)
        ee = 65537
        n2 = p * q
        phi = (p - 1) * (q - 1)
        d2 = pow(ee, -1, phi)
        priv = {"n": n2, "d": d2}
        spki = base64.b64encode(make_spki(n2, ee)).decode("ascii")
        nn, ee2 = sl.parse_spki(spki)
        check("迷你公钥解析 n", nn == n2)
        check("迷你公钥解析 e", ee2 == ee)

        # ---- 2. 加密回环：解密回明文 + 填充结构
        ct = base64.b64decode(sl._rsa_encrypt(spki, b"hi"))
        k = (n2.bit_length() + 7) // 8
        check("密文长度 = k 字节", len(ct) == k, f"实际 {len(ct)}")
        em = decrypt(priv, ct)
        check("解密回明文 'hi'", em[-2:] == b"hi")
        check("填充头 00 02", em[0] == 0 and em[1] == 2, f"实际 {em[:2].hex()}")
        sep = em.find(b"\x00", 2)
        check("填充分隔 00", sep > 2, f"sep={sep}")
        check("填充随机非零", all(b != 0 for b in em[2:sep]),
              f"{em[2:sep].hex()}")

        # ---- 3. 密码加密 = md5(user+pwd)
        ct2 = base64.b64decode(sl.encrypt_password("liuruiju", "pw123",
                                                   pub_b64=spki))
        em2 = decrypt(priv, ct2)
        want = hashlib.md5(b"liuruijupw123").hexdigest().encode("ascii")
        check("密码加密内含 md5(账号+密码)", em2.endswith(want))
        check("两次加密密文不同（随机填充）",
              sl.encrypt_password("a", "b", pub_b64=spki)
              != sl.encrypt_password("a", "b", pub_b64=spki))

        # ---- 4. Cookie 按路径挑选
        entry = {"cookies": [
            {"name": "JSESSIONID", "value": "PORTAL",
             "domain": "report.example.com", "path": "/portal/"},
            {"name": "JSESSIONID", "value": "HBTM",
             "domain": "report.example.com", "path": "/hbtm-report/"},
            {"name": "CASTGC", "value": "TGT-x",
             "domain": "report.example.com", "path": "/cas/"},
            {"name": "OTHER", "value": "x",
             "domain": "other.host", "path": "/"},
        ]}
        got = sl.cookies_for_path(
            entry, "http://report.example.com:8999/hbtm-report/hbtm/report/x.do")
        check("报表地址带 /hbtm-report 的会话",
              got == {"JSESSIONID": "HBTM"}, f"实际 {got}")
        got = sl.cookies_for_path(
            entry, "http://report.example.com:8999/portal/homePage/main.do")
        check("portal 地址带 /portal/ 的会话",
              got == {"JSESSIONID": "PORTAL"}, f"实际 {got}")
        got = sl.cookies_for_path(
            entry, "http://report.example.com:8999/cas/login")
        check("cas 地址带 CASTGC",
              got == {"CASTGC": "TGT-x"}, f"实际 {got}")
        got = sl.cookies_for_path(entry, "http://report.example.com:8999/hbtm-report/")
        check("path 前缀 /hbtm-report 匹配子路径", got.get("JSESSIONID") == "HBTM")

        # ---- 5. 会话落盘回显
        sl.upsert_site("http://report.example.com:8999", "liuruiju", "明文密码",
                       [{"name": "CASTGC", "value": "TGT-1",
                         "domain": "report.example.com", "path": "/cas/"}])
        sites = sl.load_sites()
        check("落盘后有站点", "report.example.com:8999" in sites)
        ent = sl.get_site("report.example.com:8999")
        check("回显账号", ent.get("username") == "liuruiju")
        check("密码混淆存储", ent.get("password") != "明文密码")
        check("密码能还原", sl._decode_pwd(ent) == "明文密码")
        check("回显 cookie", ent["cookies"][0]["value"] == "TGT-1")
        check("base 规范化去尾斜杠", ent.get("base") == "http://report.example.com:8999")

        # ---- 6. 登录页 lt/execution 提取（真页面片段）
        page_html = (
            '<form id="fm1" action="http://report.example.com:8999/cas/login?service=x" '
            'method="post"><input type="hidden" name="lt" '
            'value="LT-245891-njB11bK1zIJVbfbplYXFfnQmEG00Sh">'
            '<input type="hidden" name="execution" value="e1s1">'
            '<input type="hidden" name="_eventId" value="submit">')
        m_lt = (re_search(page_html, r'name="lt"\s+value="([^"]+)"')
                or re_search(page_html, r'value="(LT-[^"]+)"'))
        m_ex = (re_search(page_html, r'name="execution"\s+value="([^"]+)"')
                or re_search(page_html, r'value="(e\d+s\d+)"'))
        check("lt 提取", bool(m_lt and "LT-245891" in m_lt))
        check("execution 提取", bool(m_ex and m_ex == "e1s1"))

        # ---- 7. 短信响应解析（JS charAt 语义：data[7] 是数字 N → mark = data[N]）
        check("成功标记", sl.sms_reply_mark("x1xxxxf1") == "1",
              sl.sms_reply_mark("x1xxxxf1"))
        check("数字在7位定位", sl.sms_reply_mark("abcde5f5") == "5",
              sl.sms_reply_mark("abcde5f5"))
        check("发太频标记 2", sl.sms_reply_mark("xx2xxxx2") == "2",
              sl.sms_reply_mark("xx2xxxx2"))
        check("失败标记", sl.sms_reply_mark("xxx3xxx3") == "3",
              sl.sms_reply_mark("xxx3xxx3"))
        check("非数字第7位回落第0位", sl.sms_reply_mark("abcdefgh!") == "a")
        check("空响应", sl.sms_reply_mark("") == "")

        # ---- 7b. HTML 响应（被 CAS 拦回登录页）识别 + 请求头 + 诊断
        html_resp = ("<!DOCTYPE HTML>\n<html>\n<head>\n"
                     "<meta name=\"render")
        check("HTML 响应被识别", sl._is_html(html_resp) is True)
        check("短文本不算 HTML", sl._is_html("x1xxxxf1") is False)
        check("标题能抠出来", sl._page_hint(
            "<html><title>系统繁忙</title></html>") == "系统繁忙")
        login_url = sl._login_url("http://report.example.com:8999")
        check("登录页带 service 参数",
              "service=" in login_url and "portal" in login_url
              and "%3A%2F%2F" in login_url, login_url)
        hdr = sl._ajax_headers("http://report.example.com:8999/cas/login")
        check("ajax 头带 X-Requested-With",
              hdr.get("X-Requested-With") == "XMLHttpRequest", hdr)
        check("ajax 头带 Referer",
              hdr.get("Referer", "").endswith("/cas/login"), hdr)

        # 假会话：登录页 + 短信接口两次响应，记录发出的请求头
        class SmsResp:
            def __init__(self, text, url):
                self.text, self.url = text, url
                self.status_code = 200

        login_html = ('<input name="lt" value="LT-1-abc">'
                      '<input name="execution" value="e1s1">')
        posted = {}

        class SmsSession(FakeSession):
            def post(self, url, **kw):
                posted["url"] = url
                posted["headers"] = kw.get("headers") or {}
                posted["data"] = kw.get("data") or {}
                return SmsResp(html_resp, url)

        fake_sms = SmsSession([SmsResp(login_html,
                                       "http://report.example.com:8999/cas/login")])
        old_mk = sl._mk_session
        try:
            sl._mk_session = lambda cookies=None: fake_sms
            ok, msg = sl.send_sms("http://report.example.com:8999", "liuruiju", "pw")
            check("HTML 响应判失败", ok is False)
            check("诊断说明是网页不是接口应答",
                  "返回的" in msg and "网页" in msg and "DOCTYPE" not in msg, msg)
            check("诊断给了站点地址提示", "report.example.com:8999" in msg, msg)
            check("短信请求带 ajax 头",
                  posted.get("headers", {}).get("X-Requested-With")
                  == "XMLHttpRequest", posted)
            check("短信请求带 Referer",
                  "cas/login" in posted.get("headers", {}).get("Referer", ""),
                  posted)
            check("短信请求地址正确",
                  posted.get("url", "").endswith("/cas/smValidateCodeServlet"),
                  posted)
            check("短信请求带 userid/加密密码",
                  posted.get("data", {}).get("userid") == "liuruiju"
                  and len(posted.get("data", {}).get("password", "")) > 100,
                  posted.get("data", {}))
        finally:
            sl._mk_session = old_mk

        # ---- 7c. 发短信 → 登录 复用同一会话（用户实测 bug：验证码始终「有误」）
        base = "http://report.example.com:8999"
        saved_sites = sl.load_sites()   # login 会 upsert，测完恢复避免污染第 8 节
        sl._PENDING.clear()
        jar = [{"name": "JSESSIONID", "value": "SMS-SESSION",
                "domain": "report.example.com", "path": "/cas/"}]

        class RecSession(FakeSession):
            def __init__(self, cookies=None, resp=None):
                super().__init__(resp or [], cookies or jar)
                self.cookies_given = list(cookies or [])

        class OkResp:
            status_code = 200

            def __init__(self, text, url):
                self.text, self.url = text, url

        # 发短信：返回成功标记，会话 jar 里有 SMS-SESSION
        sms_sess = RecSession()
        sms_post = {}
        login_got = {}

        def sms_post_fn(url, **kw):
            # 新实现把 session 对象整个复用：发码和登录打在同一对象上
            if "/cas/login" in url:
                login_got.update(kw)
                return OkResp("", base + "/portal/")   # 不在 /cas/login → 成功
            sms_post.update(kw)
            return OkResp("a1cdefg1z", url)   # data[7]='1'，data[1]='1' → 成功

        sms_sess.post = sms_post_fn
        sms_sess.resp_list = [OkResp(login_html, base + "/cas/login")]
        old_mk = sl._mk_session
        try:
            sl._mk_session = lambda cookies=None: sms_sess
            ok, msg = sl.send_sms(base, "liuruiju", "pw")
            check("发短信成功标记", ok is True, msg)
            check("待登录会话已缓存",
                  sl._pending_key(base, "liuruiju") in sl._PENDING)
            check("缓存里是发短信那次的 JSESSIONID",
                  any(c["value"] == "SMS-SESSION"
                      for c in sl._PENDING[sl._pending_key(base, "liuruiju")]
                      ["cookies"]))
            check("缓存里直接存了 session 对象（不再靠 cookies 重建）",
                  sl._PENDING[sl._pending_key(base, "liuruiju")]
                  .get("sess") is sms_sess)

            entry = sl.login(base, "liuruiju", "pw", "123456")
            check("登录复用了发短信那个会话对象",
                  login_got.get("data", {}).get("vcode") == "123456", login_got)
            check("登录没重新 GET 登录页（无 lt/execution 重新解析）",
                  login_got.get("data", {}).get("lt") == "LT-1-abc"
                  and login_got.get("data", {}).get("execution") == "e1s1",
                  login_got)
            check("登录提交带了短信码",
                  login_got.get("data", {}).get("vcode") == "123456", login_got)
            check("登录提交用了缓存的 lt",
                  login_got.get("data", {}).get("lt") == "LT-1-abc", login_got)
            check("登录提交带 ajax 头",
                  login_got.get("headers", {}).get("X-Requested-With")
                  == "XMLHttpRequest", login_got)
            check("登录成功后清掉待登录缓存",
                  sl._pending_key(base, "liuruiju") not in sl._PENDING)
        finally:
            sl._mk_session = old_mk
            sl._PENDING.clear()
            sl.save_sites(saved_sites)

        # ---- 7d. 发码失败（太频繁）不能覆盖上一次有效的待登录会话
        sl._PENDING.clear()
        sess_ok = RecSession()
        sess_ok.post = lambda url, **kw: OkResp("a1cdefg1z", url)

        def sess_ok_get(url, **kw):
            return OkResp(login_html, base + "/cas/login")

        sess_ok.get = sess_ok_get
        old_mk = sl._mk_session
        try:
            sl._mk_session = lambda cookies=None: sess_ok
            ok1, msg1 = sl.send_sms(base, "liuruiju", "pw")
            key = sl._pending_key(base, "liuruiju")
            check("7d 首次发码成功并记下会话",
                  ok1 is True and sl._PENDING.get(key, {}).get("sess")
                  is sess_ok, msg1)
            # 再点一次：服务端回「太频繁」（mark=2），拿的是另一个新会话
            sess_busy = RecSession()
            sess_busy.post = lambda url, **kw: OkResp("xx2xxxx2x", url)
            sess_busy.get = sess_ok_get
            sl._mk_session = lambda cookies=None: sess_busy
            ok2, msg2 = sl.send_sms(base, "liuruiju", "pw")
            check("7d 第二次发码被服务端拒绝",
                  ok2 is False and "一分钟" in msg2, msg2)
            check("7d 被拒的发码不能顶掉上一次有效会话",
                  sl._PENDING.get(key, {}).get("sess") is sess_ok,
                  "pending 被空会话覆盖了")

            # ---- 7e. 第一次提交被判「验证码有误」→ 自动换新令牌重试一次
            sl._PENDING.clear()
            posted_lt = []

            class RetrySession(RecSession):
                def get(self, url, **kw):
                    # fetch_login_page 刷新令牌时走这里（发码后的新流程令牌）
                    return OkResp('<input name="lt" value="LT-2-new">'
                                  '<input name="execution" value="e2s2">',
                                  base + "/cas/login")

                def post(self, url, **kw):
                    d = kw.get("data") or {}
                    if "/cas/login" in url:
                        posted_lt.append(d.get("lt"))
                        if d.get("lt") == "LT-1-old":
                            return OkResp(
                                '<div id="errTip">短信验证码有误！</div>',
                                base + "/cas/login")
                        return OkResp("", base + "/portal/")
                    return OkResp("", url)

            retry_sess = RetrySession()
            sl._remember_pending(base, "liuruiju", retry_sess,
                                 "LT-1-old", "e1s1")
            entry = sl.login(base, "liuruiju", "pw", "654321")
            check("7e 第一次失败后自动用新令牌重试",
                  posted_lt == ["LT-1-old", "LT-2-new"], posted_lt)
            check("7e 重试成功就算登录成功", bool(entry and entry.get("cookies")))
            check("7e 成功后清掉待登录缓存", key not in sl._PENDING)

            # ---- 7f. 两次都失败：会话回填，用户可再点一次「登录」不用重发码
            sl._PENDING.clear()
            posted_lt.clear()

            class AlwaysBad(RetrySession):
                def post(self, url, **kw):
                    d = kw.get("data") or {}
                    if "/cas/login" in url:
                        posted_lt.append(d.get("lt"))
                        return OkResp('<div id="errTip">短信验证码有误！</div>',
                                      base + "/cas/login")
                    return OkResp("", url)

            bad_sess = AlwaysBad()
            sl._remember_pending(base, "liuruiju", bad_sess, "LT-1-old", "e1s1")
            try:
                sl.login(base, "liuruiju", "pw", "654321")
                check("7f 两次失败应该报错", False, "没抛异常")
            except sl.SiteLoginError as ex:
                check("7f 报错里带会话是否一致的诊断",
                      "会话" in str(ex) and "提交" in str(ex), str(ex)[:120])
            check("7f 失败后把会话放回去（能接着再试）",
                  sl._PENDING.get(key, {}).get("sess") is bad_sess)
        finally:
            sl._mk_session = old_mk
            sl._PENDING.clear()
            sl.save_sites(saved_sites)

        # ---- 8. 会话续命（假 session，不发网络）
        ent0 = sl.get_site("report.example.com:8999")
        fake_resp = type("R", (), {"url": "http://report.example.com:8999/portal/"})()
        fake = FakeSession([fake_resp], ent0["cookies"])
        old_mk, old_req = sl._mk_session, sl.requests
        sl._mk_session = lambda cookies=None: fake
        try:
            alive, cookies = sl.session_alive("report.example.com:8999")
            check("没被踢回登录页 → 活着", alive is True)
            check("活着时 jar 存回盘",
                  any(c["name"] == "CASTGC" for c in
                      sl.get_site("report.example.com:8999")["cookies"]))
            fake.resp_list = [type("R", (), {
                "url": "http://report.example.com:8999/cas/login?service=x"})()]
            alive, _ = sl.session_alive("report.example.com:8999")
            check("被踢回 /cas/login → 失效", alive is False)
        finally:
            sl._mk_session, sl.requests = old_mk, old_req

        # ---- 9. cookie_header_for：新鲜会话直接给头（不联网）
        ent = sl.get_site("report.example.com:8999")
        ent["cookies"] = [{"name": "JSESSIONID", "value": "FRESH",
                           "domain": "report.example.com", "path": "/hbtm-report/"}]
        ent["login_time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        sites = sl.load_sites()
        sites["report.example.com:8999"] = ent
        sl.save_sites(sites)
        # 本进程已经验证过这个应用会话了（_WARMED），才会直接给头不联网。
        # 没有这个标记时一律重建 —— 光有 path=/hbtm-report 的 Cookie 不算数，
        # Tomcat 对任何请求都会发 JSESSIONID，未认证也一样。
        import time as _t
        sl._WARMED.clear()
        sl._WARMED[("report.example.com:8999", "/hbtm-report")] = _t.time()
        hdr = sl.cookie_header_for(
            "http://report.example.com:8999/hbtm-report/hbtm/report/getTTRetentionInfo"
            "?page=1")
        check("新鲜会话直接返回 Cookie 头", hdr == "JSESSIONID=FRESH",
              f"实际 {hdr}")

        # ---- 10. 过期 + 续不上 → 明确报错
        old_alive = sl.session_alive
        sl.session_alive = lambda base, entry=None, timeout=30: (False, [])
        try:
            ent["login_time"] = (datetime.now() - timedelta(hours=3)
                                 ).strftime("%Y-%m-%d %H:%M:%S")
            sites = sl.load_sites()
            sites["report.example.com:8999"] = ent
            sl.save_sites(sites)
            try:
                sl.cookie_header_for("http://report.example.com:8999/hbtm-report/x")
                check("过期且续不上要报错", False, "没抛异常")
            except sl.SiteLoginError as ex:
                check("过期且续不上要报错", "重新登录" in str(ex))
        finally:
            sl.session_alive = old_alive

        # ---- 11. 没登录过的站点返回 None（抓取流程里表示「不接管」）
        check("没登录的站点返回 None",
              sl.cookie_header_for("http://1.2.3.4/x") is None)

        # ---- 12. 建「报表应用」会话：模拟浏览器「主页 → 报表管理 → 新页面」
        #
        # 用户实拍流程：登录落到 /portal/，点「报表管理」打开 /hbtm-report/ 的新页面，
        # 报表的 JSESSIONID 是那一下才发的。只登门户 = 报表接口永远「登录失效」。
        old_mk = sl._mk_session
        host = "report.example.com:8999"
        page_url = "http://report.example.com:8999/hbtm-report/hbtm/report/InstallationDetentionJSP.do"
        api_url = "http://report.example.com:8999/hbtm-report/hbtm/report/getInstallationDetention.do"

        class RoutedSession:
            """按 URL 回不同响应；只有真正进了应用才发应用 JSESSIONID。"""

            def __init__(self, portal_html="", cas_ok=True, jsp_status=200,
                         jsp_html=None):
                self.headers, self.cookies = {}, FakeJar([])
                self.visited, self.portal_html, self.cas_ok = [], portal_html, cas_ok
                self.jsp_status = jsp_status
                # 调用页返回什么。默认是「应用自己的登录页」；传空壳 HTML 就是
                # 用户那台机器上的真实情况 —— 没认证也返回 200 的框架页。
                self.jsp_html = jsp_html

            def get(self, url, **kw):
                self.visited.append(url)
                if url.endswith("/portal/"):
                    return type("R", (), {"url": url, "status_code": 200,
                                          "text": self.portal_html})()
                if "/cas/login" in url:
                    if self.cas_ok:
                        # 有票根 → CAS 直接带着 ticket 弹回 service
                        svc = sl.urllib.parse.unquote(
                            url.split("service=", 1)[-1])
                        self.cookies.set("JSESSIONID", "APP",
                                         "report.example.com", "/hbtm-report")
                        return type("R", (), {"url": svc, "status_code": 200,
                                              "text": "<html>report</html>"})()
                    return type("R", (), {"url": "http://report.example.com:8999/cas/login",
                                          "status_code": 200,
                                          "text": "<html>login</html>"})()
                if "InstallationDetentionJSP.do" in url:
                    # 没认证时直接打调用页 = 报表应用自己的登录页（浏览器里也是）
                    text = self.jsp_html if self.jsp_html is not None else (
                        "<html><title>用户登录</title>"
                        "<form><input name=password></form></html>")
                    return type("R", (), {
                        "url": url, "status_code": self.jsp_status,
                        "text": text})()
                if "/hbtm-report/" in url:
                    self.cookies.set("JSESSIONID", "APP", "report.example.com",
                                     "/hbtm-report")
                    return type("R", (), {"url": url, "status_code": 200,
                                          "text": "<html>报表页面</html>"})()
                return type("R", (), {"url": url, "status_code": 200,
                                      "text": "<html>ok</html>"})()

        try:
            # 12a. 门户主页有「报表管理」入口（带 token）→ 优先点它
            sess = RoutedSession(
                portal_html="<a href='/hbtm-report/hbtm/report/main.do?t=abc'>报表管理</a>")
            sl._mk_session = lambda cookies=None: sess
            hdr = sl.force_refresh(api_url, page_url=page_url)
            check("建会话会打开门户主页找报表入口",
                  any(u.endswith("/portal/") for u in sess.visited), str(sess.visited))
            check("优先走门户里的报表入口（带 token 的那个）",
                  any("main.do?t=abc" in u for u in sess.visited), str(sess.visited))
            check("拿到应用路径的 Cookie", hdr == "JSESSIONID=APP", hdr)
            check("应用 Cookie 已落盘",
                  any(c["name"] == "JSESSIONID" and c["value"] == "APP"
                      for c in sl.get_site(host)["cookies"]))
        finally:
            sl._mk_session = old_mk

        try:
            # 12b. 主页里找不到入口 → 应用根 + 显式向 CAS 要该应用的票
            sess = RoutedSession(portal_html="<html>没有菜单</html>")
            sl._mk_session = lambda cookies=None: sess
            hdr = sl.force_refresh(api_url)
            check("找不到入口时向 CAS 换该应用的票",
                  any("/cas/login" in u and "hbtm-report" in u
                      for u in sess.visited), str(sess.visited))
            check("换票后能用应用 Cookie", hdr == "JSESSIONID=APP", hdr)
        finally:
            sl._mk_session = old_mk

        try:
            # 12c. 大票根过期（CAS 顶回登录页）→ 明确让人重新登录，别继续瞎打
            sess = RoutedSession(portal_html="<html>没有菜单</html>", cas_ok=False)
            sl._mk_session = lambda cookies=None: sess
            try:
                sl.force_refresh(api_url)
                check("大票根过期要报错", False, "没抛异常")
            except sl.SiteLoginError as ex:
                check("大票根过期报「重新登录」", "重新登录" in str(ex), str(ex))
                check("报错里点明是哪个应用的会话",
                      "/hbtm-report" in str(ex), str(ex))
        finally:
            sl._mk_session = old_mk

        try:
            # 12e. 调用页报 500（要 POST/要参数）不能当「进去了」，还得继续换票
            sess = RoutedSession(portal_html="<html>no menu</html>",
                                 jsp_status=500)
            sl._mk_session = lambda cookies=None: sess
            hdr = sl.force_refresh(api_url, page_url=page_url)
            check("调用页 5xx 时继续走 CAS 换票",
                  any("/cas/login" in u for u in sess.visited), str(sess.visited))
            check("5xx 后仍拿到应用 Cookie", hdr == "JSESSIONID=APP", hdr)
        finally:
            sl._mk_session = old_mk

        try:
            # 12f. ★用户机器上的真实情况★
            # 调用页返回 **HTTP 200 的空壳框架页**（不是登录页），但目标接口
            # 仍回 {"msg":"登录失效"} —— 绝不能当成功停下，必须继续走到 CAS 换票。
            sess = RoutedSession(portal_html="<html>no menu</html>",
                                 jsp_html="<html><frameset></frameset></html>")
            sl._mk_session = lambda cookies=None: sess
            sl._WARMED.clear()
            hdr = sl.force_refresh(
                api_url, page_url=page_url,
                verify=lambda s: any("/cas/login" in u for u in s.visited))
            check("调用页 200 但接口不认 → 继续走 CAS 换票",
                  any("/cas/login" in u for u in sess.visited), str(sess.visited))
            check("验证通过后才收工", hdr == "JSESSIONID=APP", hdr)
        finally:
            sl._mk_session = old_mk
            sl._WARMED.clear()

        try:
            # 12g. 每一路都验证不过 → 明确报错，别把空会话交给上层去撞接口
            sess = RoutedSession(portal_html="<html>no menu</html>",
                                 jsp_html="<html><frameset></frameset></html>")
            sl._mk_session = lambda cookies=None: sess
            sl._WARMED.clear()
            try:
                sl.force_refresh(api_url, page_url=page_url,
                                 verify=lambda s: False)
                check("验证不过要报错", False, "没抛异常")
            except sl.SiteLoginError as ex:
                check("验证不过要报错", "应用会话没能建立" in str(ex), str(ex)[:70])
                check("报错里带建会话过程", "过程：" in str(ex), str(ex)[:70])
        finally:
            sl._mk_session = old_mk
            sl._WARMED.clear()

        # ---- 12d. 只有门户票时，抓取前会先补建应用会话（不等失败）
        old_mk = sl._mk_session
        try:
            sess = RoutedSession(portal_html="<html>no menu</html>")
            sl._mk_session = lambda cookies=None: sess
            sl._WARMED.clear()
            ent = sl.get_site(host)
            ent["cookies"] = [{"name": "JSESSIONID", "value": "PORTAL",
                               "domain": "report.example.com", "path": "/portal"}]
            sites = sl.load_sites()
            sites[host] = ent
            sl.save_sites(sites)
            hdr = sl.cookie_header_for(api_url)
            check("没有应用票时先去建，而不是直接发请求",
                  any("hbtm-report" in u for u in sess.visited), str(sess.visited))
            check("补建后返回的是应用 Cookie", hdr == "JSESSIONID=APP", hdr)
        finally:
            sl._mk_session = old_mk
            sl._WARMED.clear()

        # ---- 13. 状态文案
        txt = sl.status_text("1.2.3.4")
        check("没登录 → 未登录", txt == "未登录", txt)
    finally:
        app_paths.base_dir = old_base
        shutil.rmtree(tmp, ignore_errors=True)

    print()
    print(f"通过 {PASS} / 失败 {FAIL}")
    return 1 if FAIL else 0


def re_search(s, pat):
    m = sl.re.search(pat, s)
    return m.group(1) if m else None


class FakeJar:
    def __init__(self, cookies):
        self._c = [c if isinstance(c, FakeCookie)
                   else FakeCookie(c["name"], c["value"],
                                   c.get("domain", ""), c.get("path", "/"))
                   for c in cookies]

    def set(self, name, value, domain="", path="/"):
        self._c.append(FakeCookie(name, value, domain, path))

    def __iter__(self):
        return iter(self._c)


class FakeCookie:
    def __init__(self, name, value, domain, path):
        self.name, self.value, self.domain, self.path = name, value, domain, path


class FakeSession:
    """替 requests.Session：按顺序吐预设响应，cookie 收发都记账。"""

    def __init__(self, resp_list=None, cookies=None):
        self.headers = {}
        self.cookies = FakeJar(list(cookies or []))
        self.resp_list = list(resp_list or [])

    def get(self, url, **kw):
        return self.resp_list.pop(0) if self.resp_list else fake_resp(url)

    def post(self, url, **kw):
        return self.get(url, **kw)


def fake_resp(url):
    return type("R", (), {"url": url})()


if __name__ == "__main__":
    sys.exit(main())
