# -*- coding: utf-8 -*-
"""站点登录（CAS 单点登录）会话管理 —— 纯模块，不许 import PyQt。

⚠ 本文件复制自 ../site_login.py（主软件「自动推送」），除 sessions_file()
  改为走 app_paths.sessions_file()（共享主软件登录会话）外保持一致。
  主软件那边登录流程有改动时，这份要同步改（可直接整文件覆盖后重改那 3 行）。

用在哪：内网报表站（如 report.example.com:8999 家庭业务终端管理平台）登录一次
拿到的会话，全软件共用：抓取项只要填了站点地址，发请求前自动带上
Cookie，掉线了自动用 CASTGC 续票，续不了才提示人工重新登录。

流程（抓包实测，2026-11-30）：
  1. GET /cas/login?service=... → 登录页 HTML 里藏 lt（每次变的 flow token）
     和 execution（e1s1），同时发一个 /cas 路径的 JSESSIONID
  2. POST /cas/smValidateCodeServlet  userid + password(加密) → 发短信
     响应很小，前端用 data.charAt(7) 定位结果位：'1'=已发送 '2'=发太频 其他=失败
  3. POST /cas/login  lt/execution/_eventId=submit/username/vcode/password(加密)
     → 302 带 ticket=ST-... → 跟过去各应用自己发 JSESSIONID（按路径区分）
  4. 密码加密是两步（login.js 实锤）：
        md5(userid + password) → 再用站点 RSA 公钥加密这个 32 位摘要
     RSA PKCS#1 v1.5 填充，密文 128 字节 base64（RSA-1024）。

掉线机制（这是 CAS 白送的好处）：
  · 各应用的 JSESSIONID 约 30 分钟无操作就过期 —— 但只要 CASTGC（大票根）
    还活着，带它重新走一遍目标地址，服务端自动 302 发新票，全程无感；
  · CASTGC 本身过期了（通常几个小时）才需要人工重新登录。

会话存 site_sessions.json（跟任务配置一个目录），换电脑移植时跟着走。
"""

import base64
import hashlib
import json
import os
import re
import time
import urllib.parse
from datetime import datetime as _dt

try:
    import requests
except ImportError:
    requests = None

import app_paths

# ---------------------------------------------------------------- 站点公钥
# 来自 /cas/js/cuss/login.js：var key = "MIGfMA0GCSqGSIb3..."（DER SPKI base64）。
# 写死一份默认值 + 加载不到时从 login.js 现场抠，站点换公钥也不会失灵。
DEFAULT_PUBKEY_B64 = (
    "MIGfMA0GCSqGSIb3DQEBAQUAA4GNADCBiQKBgQCPNFpPV0/rmzQgVLZh5A0nr/AV8SbP5uLV"
    "fAHBeNGqqJiU3GMPQOZecYO8vGlLGznHfXOAu0N2lcaWFC3/QbKVHSejCcczCguDzQXjFY9uj"
    "TLfJl+pAI7a/jpvQnA1JS9vP0WJCnw976cacXqC9FkvJA+jQcJz9yV4LOG2+omBOwIDAQAB"
)

LOGIN_JS_PATH = "/cas/js/cuss/login.js"

_UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
       "(KHTML, like Gecko) Chrome/93.0.4577.63 Safari/537.36")


class SiteLoginError(Exception):
    """登录/会话相关失败。消息直接给人看（进日志、进失败通知）。"""


# ================================================================= RSA 加密
# 不引 pycryptodome：公钥加密只需要 pow(m, e, n)，DER 解析几十行搞定。
# 打包体积零增长，也不用担心编译环境装不上 C 扩展。

def _der_read(buf, i):
    """读一个 ASN.1 TLV，返回 (tag, 内容字节, 下一个位置)。"""
    tag = buf[i]
    i += 1
    ln = buf[i]
    i += 1
    if ln & 0x80:
        nb = ln & 0x7F
        ln = int.from_bytes(buf[i:i + nb], "big")
        i += nb
    return tag, buf[i:i + ln], i + ln


def parse_spki(pub_b64):
    """解析 base64 的 RSA 公钥（DER SubjectPublicKeyInfo）→ (n, e)。

    结构：SEQUENCE{ SEQUENCE{OID...}, BITSTRING{ SEQUENCE{ INTEGER n,
    INTEGER e } } }。BIT STRING 内容头一个 0x00 是「未用位数」占位。
    """
    der = base64.b64decode(pub_b64)
    tag, body, _ = _der_read(der, 0)          # 外层 SEQUENCE
    if tag != 0x30:
        raise SiteLoginError("公钥格式不对（不是 SEQUENCE 开头）")
    tag, _, i = _der_read(body, 0)            # 算法 OID（跳过）
    if tag != 0x30:
        raise SiteLoginError("公钥格式不对（缺算法段）")
    tag, bits, i = _der_read(body, i)         # BIT STRING
    if tag != 0x03:
        raise SiteLoginError("公钥格式不对（缺位串段）")
    key_der = bits[1:] if bits[0] == 0 else bits   # 掉占位 0x00
    tag, body2, _ = _der_read(key_der, 0)     # 内层 SEQUENCE
    if tag != 0x30:
        raise SiteLoginError("公钥格式不对（缺 RSA 密钥段）")
    tag, n_b, i2 = _der_read(body2, 0)        # INTEGER n
    if tag != 0x02:
        raise SiteLoginError("公钥格式不对（缺模数）")
    tag, e_b, _ = _der_read(body2, i2)        # INTEGER e
    if tag != 0x02:
        raise SiteLoginError("公钥格式不对（缺指数）")
    n = int.from_bytes(n_b, "big")
    e = int.from_bytes(e_b, "big")
    if n <= 0 or e <= 0:
        raise SiteLoginError("公钥解析出全零参数")
    return n, e


def _rsa_encrypt(pub_b64, data):
    """PKCS#1 v1.5 加密 → base64 字符串。"""
    n, e = parse_spki(pub_b64)
    k = (n.bit_length() + 7) // 8
    if len(data) > k - 11:
        raise SiteLoginError(f"数据太长放不进 RSA 块（{len(data)} > {k - 11}）")
    # 填充：00 02 + 非零随机数 + 00 + 数据。随机数是协议要求，每次密文都不同。
    need = k - 3 - len(data)
    ps = bytearray()
    while len(ps) < need:
        ps += bytes(c for c in os.urandom(max(need, 16)) if c != 0)
    ps = ps[:need]
    em = b"\x00\x02" + bytes(ps) + b"\x00" + data
    c = pow(int.from_bytes(em, "big"), e, n)
    return base64.b64encode(c.to_bytes(k, "big")).decode("ascii")


def encrypt_password(user, pwd, pub_b64=None):
    """站点密码加密：md5(userid + password) 再 RSA。跟 login.js 一字不差。"""
    digest = hashlib.md5((str(user or "") + str(pwd or "")).encode("utf-8")
                         ).hexdigest()
    return _rsa_encrypt(pub_b64 or DEFAULT_PUBKEY_B64, digest.encode("ascii"))


# ================================================================= 会话存储

def sessions_file():
    # 本程序（终端流程查询）版的唯一差异：会话文件位置交给 app_paths 决定 ——
    # 优先主软件目录那份 site_sessions.json（共享登录），找不到才用自己目录。
    return app_paths.sessions_file()


def load_sites():
    """读 site_sessions.json。没有/坏了返回空 dict（不炸，让用户重新登录）。"""
    try:
        with open(sessions_file(), "r", encoding="utf-8") as f:
            d = json.load(f)
        return d.get("sites") if isinstance(d, dict) else {}
    except Exception:
        return {}


def save_sites(sites):
    with open(sessions_file(), "w", encoding="utf-8") as f:
        json.dump({"sites": sites}, f, ensure_ascii=False, indent=2)


def _host_of(base):
    m = re.match(r"^https?://([^/:]+(?::\d+)?)", str(base or "").strip(),
                 re.IGNORECASE)
    return (m.group(1) if m else str(base or "").strip()).lower()


def _norm_base(base):
    base = str(base or "").strip()
    if base and not base.lower().startswith(("http://", "https://")):
        base = "http://" + base
    return base.rstrip("/")


def _cas_url(base, service):
    """CAS 登录地址：service 决定「登录完把票发给哪个应用」。"""
    return _norm_base(base) + "/cas/login?service=" + \
        urllib.parse.quote(str(service or ""), safe="")


def _login_url(base):
    """登录页/登录提交的真实地址，带 service（浏览器表单 action 实锤）。

    浏览器打开的和提交的都是 /cas/login?service=<base>/portal/ ：
    CAS 靠 service 知道登录完要跳回哪个应用，短信接口也认这个上下文。
    少了它短信请求可能被 302 回登录页，返回整页 HTML。
    """
    return _cas_url(base, _norm_base(base) + "/portal/")


def get_site(base):
    return load_sites().get(_host_of(base)) or {}


def upsert_site(base, username, password, cookies, extra=None):
    """登录成功后落盘。密码 base64 混一下（内网工具，防的是「随手翻配置」）。"""
    sites = load_sites()
    host = _host_of(base)
    entry = {
        "base": _norm_base(base),
        "username": username or "",
        "password": base64.b64encode(str(password or "").encode("utf-8")
                                     ).decode("ascii") if password else "",
        "cookies": cookies or [],
        "login_time": _dt.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    if isinstance(extra, dict):
        entry.update(extra)
    sites[host] = entry
    save_sites(sites)
    return entry


def save_credentials(base, user, pwd):
    """只存账号密码，不碰已登录的会话（点「获取验证码」前调用）。

    按用户规则：界面配的东西都要落盘，重开程序原样回显 —— 所以账号
    密码在发送验证码那一刻就存下来，登录成不成功都不丢。
    """
    sites = load_sites()
    host = _host_of(base)
    entry = sites.get(host) or {}
    entry["base"] = _norm_base(base)
    entry["username"] = user or ""
    entry["password"] = base64.b64encode(str(pwd or "").encode("utf-8")
                                         ).decode("ascii") if pwd else ""
    entry.setdefault("cookies", [])
    entry.setdefault("login_time", "")
    sites[host] = entry
    save_sites(sites)
    return entry


def _decode_pwd(entry):
    try:
        return base64.b64decode(entry.get("password") or "").decode("utf-8")
    except Exception:
        return entry.get("password") or ""


# ================================================================= 登录流程

def _mk_session(cookies=None):
    sess = requests.Session()
    sess.headers["User-Agent"] = _UA
    for c in (cookies or []):
        try:
            sess.cookies.set(c["name"], c["value"],
                             domain=c.get("domain") or "",
                             path=c.get("path") or "/")
        except Exception:
            pass
    return sess


def _jar_cookies(sess):
    out = []
    for c in sess.cookies:
        out.append({"name": c.name, "value": c.value,
                    "domain": c.domain or "", "path": c.path or "/"})
    return out


# ---------------------------------------------------------------- 待登录会话
# 短信验证码是服务端绑在「发短信那一刻的会话」上的（CAS 存在 JSESSIONID
# 对应的 session 属性里）。界面上「获取验证码」和「登录」是两个按钮，
# 浏览器里同一个标签页共用会话；程序这里必须把那次的 Cookie 和 lt/execution
# 存下来，登录时原样复用，否则服务端在新会话里找不到验证码 → 永远「验证码有误」。
_PENDING = {}


def _pending_key(base, user):
    return (_host_of(base), str(user or "").strip())


def _pwd_sig(user, pwd):
    """账号+密码的摘要（只用于判断「这次填的密码和发码时是否一样」）。

    不能拿 RSA 密文比：PKCS#1 随机填充，同一个密码每次密文都不同。
    """
    return hashlib.md5((str(user or "") + str(pwd or "")).encode("utf-8")
                       ).hexdigest()


def _session_id(sess):
    """取 jar 里的 JSESSIONID（诊断用：一眼看出两次请求是不是同一个会话）。"""
    try:
        for c in sess.cookies:
            if "JSESSIONID" in str(c.name or "").upper():
                return str(c.value or "")
    except Exception:
        pass
    return ""


def _remember_pending(base, user, sess, lt, execution, enc=None,
                      pwd_sig=None):
    _PENDING[_pending_key(base, user)] = {
        "cookies": _jar_cookies(sess),
        # 直接存 session 对象，登录时原样复用。
        # 只用 cookies 重建会有两个问题：jar 里同名不同 path 的 Cookie 顺序
        # 不可控、domain 为空时可能不被发出去 —— 一旦服务端看到的不是同一个
        # 会话，刚发的验证码就"查无此人"，报「验证码有误」。
        "sess": sess,
        "sid": _session_id(sess),
        "lt": lt, "execution": execution,
        # 发码时用的加密密码也留着：万一界面上密码框被清空/回显成空，
        # 登录还能用这组「刚刚已经过了服务端校验」的凭据，不至于白瞎一个码。
        "enc": enc or "",
        "pwd_sig": pwd_sig or "",
        "referer": getattr(sess, "referer_url", None) or _login_url(base),
        "ts": time.time(),
    }


def _take_pending(base, user, max_age=900):
    """取回待登录会话（15 分钟内有效）；取走即删，避免重复用同一个 lt。"""
    key = _pending_key(base, user)
    pend = _PENDING.pop(key, None)
    if not pend or (time.time() - pend.get("ts", 0)) > max_age:
        return None
    return pend


def fetch_login_page(base, sess=None):
    """GET 登录页 → (lt, execution, JSESSIONID 自动进 cookie jar)。"""
    if requests is None:
        raise SiteLoginError("缺少 requests 库")
    sess = sess or _mk_session()
    url = _login_url(base)
    try:
        resp = sess.get(url, timeout=30)
    except Exception as e:
        raise SiteLoginError(f"登录页打不开：{e}（{url}）")
    html = resp.text or ""
    m_lt = re.search(r'name="lt"\s+value="([^"]+)"', html) or \
        re.search(r"value=\"(LT-[^\"]+)\"", html)
    m_ex = re.search(r'name="execution"\s+value="([^"]+)"', html) or \
        re.search(r"value=\"(e\d+s\d+)\"", html)
    if not (m_lt and m_ex):
        # 页面上没有表单 → 大概率已经登录着，CAS 直接跳走了
        if "cas/login" not in resp.url and "/cas/" not in resp.url:
            return None, None, sess      # 已有会话，不需要 lt
        raise SiteLoginError("登录页里没找到动态令牌（lt/execution），"
                             "页面结构可能变了，把登录页源码发我看一眼")
    # 记住登录页最终地址：浏览器从当前页 POST 短信接口时会带 Referer，
    # 带上它才不会被 CAS 当成「凭空发来的请求」拦下来。
    sess.referer_url = resp.url or url
    return m_lt.group(1), m_ex.group(1), sess


def _is_html(text):
    """服务端把请求重定向到登录页/错误页时返回整页 HTML，不是接口短文本。"""
    t = str(text or "").lstrip()[:200].lower()
    return ("<!doctype html" in t or "<html" in t or "<head" in t)


def _page_hint(text):
    """从 HTML 错误页里抠一句标题/错误文案，帮助用户定位。"""
    t = str(text or "")
    for pat in (r"<title[^>]*>\s*([^<]{1,80}?)\s*</title>",
                r'id="(?:errTip|status|errorMsg|error)"[^>]*>\s*([^<]{2,80}?)\s*<'):
        m = re.search(pat, t, re.IGNORECASE | re.DOTALL)
        if m and m.group(1).strip():
            return m.group(1).strip()
    return ""


def _ajax_headers(referer=None):
    """jQuery $.post 自动带的那几个头 —— CAS 前置拦截器靠它们识别 ajax。

    少了 X-Requested-With 时，服务端把短信请求当普通页面请求，校验不过就
    302 到 /cas/login，返回的是整页 HTML（现象：报错里出现 <!DOCTYPE HTML>）。
    """
    h = {"X-Requested-With": "XMLHttpRequest", "Accept": "*/*"}
    if referer:
        h["Referer"] = referer
    return h


def sms_reply_mark(data):
    """复刻 login.js 的响应解析：flag = 第 7 个字符（当数字），再看那个位置。

    mark=='1' 已发送 / '2' 发太频 / 其他 失败。data[7] 不是数字时 JS 的
    charAt 会转成 0（取第一个字符），这里保持一致。
    """
    data = str(data or "").strip()
    if not data:
        return ""
    flag = data[7:8]
    idx = int(flag) if flag.isdigit() else 0
    return data[idx:idx + 1]


def send_sms(base, user, pwd, pub_b64=None):
    """点「获取验证码」。返回 (ok, 给人看的消息)。"""
    enc = encrypt_password(user, pwd, pub_b64)
    sess = _mk_session()
    lt, execution, sess = fetch_login_page(base, sess)   # 先拿 /cas 的 JSESSIONID
    url = _norm_base(base) + "/cas/smValidateCodeServlet"
    referer = getattr(sess, "referer_url", None) or \
        (_norm_base(base) + "/cas/login")
    try:
        resp = sess.post(url, data={"userid": user, "password": enc},
                         headers=_ajax_headers(referer), timeout=30)
    except Exception as e:
        return False, f"发送验证码的请求发不出去：{e}"
    data = (resp.text or "").strip()
    if _is_html(data):
        # 被 CAS 拦回登录页/错误页：这时说「账号密码错」会误导用户白试。
        hint = _page_hint(data)
        final = getattr(resp, "url", "") or ""
        return False, ("发送失败：服务端返回的是网页（被重定向到登录/错误页），"
                       "不是验证码接口的应答。多半是会话没建立好、站点地址填错"
                       "（要填根地址，如 http://report.example.com:8999）或服务端临时故障。"
                       + (f"页面提示：{hint}。" if hint else "")
                       + (f" 最终地址：{final}" if final else ""))
    mark = sms_reply_mark(data)
    if mark == "1":
        # 只有真发出去了才记待登录会话。失败时（尤其 mark==2「太频繁」）
        # 绝对不能再记 —— 那会拿一个「没发过码的空会话」覆盖掉上一次
        # 真正发码成功的那份，用户再点「登录」就永远「验证码有误」。
        # 验证码绑在这个 JSESSIONID 上，后面点「登录」必须原样复用。
        #
        # 发码这一步会让 CAS 轮换登录流程令牌（lt/execution）：如果登录还拿发码
        # 之前那对旧令牌，服务端第一次就判「验证码有误」并让这个码作废，用户
        # 只能重新获取（实测：第一个码总无效、第二个才好）。所以在同一会话里
        # 立刻重新 GET 一次登录页，把新令牌一起存进待登录会话，登录第一次
        # 就用新令牌提交。
        lt2, ex2 = lt, execution
        try:
            nlt, nex, nsess = fetch_login_page(base, sess)
            if nlt:
                lt2, ex2, sess = nlt, nex, nsess
        except Exception:
            pass
        _remember_pending(base, user, sess, lt2, ex2, enc=enc,
                          pwd_sig=_pwd_sig(user, pwd))
        return True, "短信验证码已发送（60 秒内别重复点）"
    if mark == "2":
        return False, "发送失败：同一账号无法连续发送验证码，等一分钟再点"
    return False, ("发送失败，请核实账号及注册电话号码"
                   + (f"（服务端返回：{data[:60]}）" if data else ""))


def _post_login(sess, url, lt, execution, referer, user, enc, vcode):
    """提交一次登录表单 → (成功?, 错误文案, 最终地址)。

    抽成函数是为了「第一次失败后自动换新令牌重试一次」：
    验证码还绑在同一个会话上，不用重新发短信。
    """
    try:
        resp = sess.post(
            url,
            data={"lt": lt, "execution": execution, "_eventId": "submit",
                  "username": user, "password": enc, "vcode": vcode},
            headers=_ajax_headers(referer),
            timeout=30, allow_redirects=True)
    except Exception as e:
        raise SiteLoginError(f"登录请求发不出去：{e}")
    final = resp.url or ""
    if "/cas/login" not in final:
        return True, "", final
    html = resp.text or ""
    msg = ""
    for pat in (r'id="status"[^>]*>([^<]{2,60})<',
                r'id="errTip"[^>]*>([^<]{2,60})<',
                r"<div[^>]*class=\"error[^\"]*\"[^>]*>([^<]{2,60})<"):
        m = re.search(pat, html)
        if m and m.group(1).strip():
            msg = m.group(1).strip()
            break
    return False, msg or _page_hint(html), final


def login(base, user, pwd, vcode, pub_b64=None):
    """完整登录 → 成功返回 cookie 列表（已落盘），失败抛 SiteLoginError。"""
    if requests is None:
        raise SiteLoginError("缺少 requests 库")
    enc = encrypt_password(user, pwd, pub_b64)
    enc_input = enc          # 界面上这次真正输入的密码（诊断用）
    enc_src = "当前输入"
    pwd_sig = _pwd_sig(user, pwd)
    # 优先复用「获取验证码」那次的会话和 lt —— 验证码绑在它的 JSESSIONID 上。
    # 直接复用 session 对象本身，不拿 cookies 重建（重建会丢属性、可能发错票）。
    pend = _take_pending(base, user)
    sid_before = ""
    if pend:
        sess = pend.get("sess") or _mk_session(pend.get("cookies"))
        lt, execution = pend.get("lt"), pend.get("execution")
        referer = pend.get("referer")
        sid_before = pend.get("sid") or _session_id(sess)
        if not str(pwd or "").strip() and pend.get("enc"):
            # 界面密码框是空的（回显失败/被清掉）→ 用发码那次已经过了
            # 服务端校验的凭据，别让用户白瞎一个还能用的验证码。
            enc, enc_src = pend["enc"], "发码时"
    else:
        sess = _mk_session()
        lt, execution, sess = fetch_login_page(base, sess)
        referer = getattr(sess, "referer_url", None) or _login_url(base)
    if lt is None:
        # 不需要输入就已有会话：直接把现有 jar 存下来
        return upsert_site(base, user, pwd, _jar_cookies(sess))
    url = _login_url(base)
    ok, msg, final = _post_login(sess, url, lt, execution, referer,
                                 user, enc, vcode)
    tried = 1
    lt_used, ex_used = lt, execution
    # 第一次就失败，最常见的原因是「发码之后 CAS 轮换了流程令牌」。
    # 同一个会话重新取一次登录页令牌再提交：验证码还在这个会话里，
    # 用户不用重新发短信、也不用重填 —— 这样第一次点「登录」就能成。
    if not ok and ("验证码" in msg or not msg):
        lt2 = ex2 = None
        try:
            lt2, ex2, _ = fetch_login_page(base, sess)
        except SiteLoginError:
            pass
        if lt2 and (lt2, ex2) != (lt, execution):
            referer2 = getattr(sess, "referer_url", None) or referer
            ok2, msg2, final2 = _post_login(
                sess, url, lt2, ex2, referer2, user, enc, vcode)
            tried += 1
            lt_used, ex_used = lt2, ex2
            if ok2:
                ok, msg, final = True, "", final2
            elif msg2:
                msg = msg2
    # 这次输入的密码跟「获取验证码」那次不一样 → 大概率白提交。
    # CAS 的短信码是绑那次请求的账号密码一起校验的，密码换了必然报
    # 「验证码有误」，用户只会以为是短信码的问题，一路重试到发火。
    # 所以先用发码那次的凭据补一枪：那是唯一能让这个码生效的密码，
    # 成功的话用户连短信都不用重发。
    pend_enc = (pend or {}).get("enc") or ""
    pend_sig = (pend or {}).get("pwd_sig") or ""
    # 只有真填了不同的密码才用发码时那组密文凭据补一枪；RSA 每次密文都不同，
    # 不能拿密文比较，否则每次都会白多提交一次。
    if (not ok) and pend_enc and pend_sig and pwd_sig != pend_sig:
        ok2, msg2, final2 = _post_login(sess, url, lt_used, ex_used, referer,
                                        user, pend_enc, vcode)
        tried += 1
        if ok2:
            ok, msg, final = True, "", final2
            enc = pend_enc           # 存会话时用生效的那组
        elif msg2:
            msg = msg2
    if not ok:
        # 失败也把会话放回去：验证码还绑在这个会话上，用户改正/再点一次
        # 「登录」（不重新发码）就能接着用，不用再等一分钟冷却。
        try:
            _remember_pending(base, user, sess, lt_used, ex_used, enc=enc,
                              pwd_sig=pwd_sig)
        except Exception:
            pass
        # 把会话是否一致写进报错里：下次再出问题，日志本身就能定位。
        sid_after = _session_id(sess)
        cred_same = (not pend or not pend_sig or pwd_sig == pend_sig)
        diag = (f"提交 {tried} 次；会话"
                f"{'一致' if sid_after == sid_before else '已变化'}"
                f"（{(sid_before or '无')[:8]}→{(sid_after or '无')[:8]}）；"
                f"账号密码与发码时"
                f"{'一致' if cred_same else '不一致'}（{enc_src}）")
        hint = ""
        if not cred_same:
            hint = ("\n· 这次填的密码和点「获取验证码」时填的不一样。"
                    "验证码是跟那一次的密码绑在一起的，两个不一样必然失败 ——"
                    "重新点一次「获取验证码」，拿到码马上登录即可。")
        if "验证码" in msg:
            raise SiteLoginError(
                f"登录失败：{msg}。请重新点「获取验证码」拿新码，"
                "拿到后立刻提交登录（验证码有时效，且必须和发短信是同一次会话）"
                f"\n· {diag}{hint}")
        raise SiteLoginError("登录失败" + (f"：{msg}" if msg else
                                          "（账号、密码或短信码不对）")
                             + f"\n· {diag}{hint}")
    # 成功：CASTGC 已进 jar，Location 链路上的各应用 JSESSIONID 也在了
    entry = upsert_site(base, user, pwd, _jar_cookies(sess))
    return entry


# ================================================================ 会话续命

def session_alive(base, entry=None, timeout=30):
    """带 CASTGC 访问站点 → 没被踢回登录页就算活着（顺手把新票存下来）。

    返回 (alive: bool, 更新后的 cookie 列表)。网络不通按「活着」处理：
    站点暂时连不上时别急着清会话，等网络恢复还能接着用。
    """
    entry = entry or get_site(base)
    if not entry:
        return False, []
    sess = _mk_session(entry.get("cookies") or [])
    url = _norm_base(base) + "/portal/"
    try:
        resp = sess.get(url, timeout=timeout, allow_redirects=True)
    except Exception:
        return True, entry.get("cookies") or []     # 连不上 ≠ 会话死了
    cookies = _jar_cookies(sess)
    if "/cas/login" in str(resp.url or ""):
        return False, cookies
    # 活着：CAS 可能顺手发了新票，把 jar 存回去（登录时间不动，只动票）
    sites = load_sites()
    host = _host_of(base)
    if host in sites:
        sites[host]["cookies"] = cookies
        save_sites(sites)
    else:
        upsert_site(base, entry.get("username", ""),
                    _decode_pwd(entry), cookies)
    return True, cookies


def cookies_for_path(entry, url):
    """从 cookie 列表里挑出对 url 所在路径有效的（path 是前缀、域名匹配）。"""
    m = re.match(r"^https?://([^/]+)(/[^?#]*)?", str(url or ""),
                 re.IGNORECASE)
    host, path = (m.group(1).lower() if m else ""), (m.group(2) or "/")
    out = {}
    for c in (entry.get("cookies") or []):
        chost = str(c.get("domain") or "").lower().lstrip(".")
        if chost and chost not in host:
            continue
        cpath = c.get("path") or "/"
        if not path.lower().startswith(cpath.lower() if cpath != "/" else "/"):
            continue
        out[c["name"]] = c["value"]              # 后面的覆盖前面（右优先，跟浏览器一致）
    return out


def _save_jar(host, sess, touch_login=False):
    """把会话的 Cookie 存回 site_sessions.json。

    touch_login=False：只是补建应用会话/续票，不算「重新登录」，别把
    login_time 往后推（否则界面上的登录时间会骗人）。
    """
    sites = load_sites()
    if host in sites:
        sites[host]["cookies"] = _jar_cookies(sess)
        if touch_login:
            sites[host]["login_time"] = _dt.now().strftime("%Y-%m-%d %H:%M:%S")
        save_sites(sites)


def _same_site_url(url, base):
    """只允许用同源页面预热点应用，避免把别的站点的 Referer 带出去。"""
    u, b = str(url or ""), str(base or "")
    mu = re.match(r"^https?://([^/]+)", u, re.IGNORECASE)
    mb = re.match(r"^https?://([^/]+)", b, re.IGNORECASE)
    return bool(mu and mb and mu.group(1).lower() == mb.group(1).lower())


def force_refresh(url, timeout=30, page_url=None, verify=None):
    """带大票根重新建立目标应用的会话，返回目标路径的 Cookie。"""
    cdict, trace = warm_app_session(url, timeout=timeout, page_url=page_url,
                                    verify=verify)
    if not cdict:
        raise SiteLoginError(_warm_fail_text(url, trace))
    return "; ".join(f"{k}={v}" for k, v in cdict.items())


# ---------------------------------------------------- 建立「应用」自己的会话
#
# 真实浏览器流程（用户实拍）：
#   登录 → 落到 门户主页(/portal/) → 点「报表管理」→ **打开一个新页面**
#   （/hbtm-report/ 这个应用）→ 在那里选菜单 → 查询 / 导出 / 下载。
#
# 关键点：CAS 的票是**按应用发**的。登录只换到了 /portal/ 的票，
# /hbtm-report/ 的 JSESSIONID 根本没建立 —— 直接打报表接口，服务端当然
# 说「登录失效」。所以抓报表之前必须补上「点报表管理」那一步。
#
# 补法按可靠性排序（越靠后越接近浏览器真实动作，所以放最后，让它覆盖前面的）：
#   1. 抓取项里配的 Referer（调用页），前提是同应用
#   2. 门户主页 HTML 里指向该应用的菜单链接（可能带一次性 token）
#   3. 应用上下文根
#   4. 直接向 CAS 要一张 service=<应用> 的票（等于浏览器静默换票那一下）
#
_TRACE = []            # 最近一次建会话的过程，失败时拼进日志
_WARMED = {}           # (host, 应用路径) -> 时间戳，进程内短期防重复建


def _app_root(url):
    """接口地址 → 它所属应用的上下文根：…/hbtm-report/hbtm/report/x.do →
    …/hbtm-report/。CAS 就是按这个前缀发 JSESSIONID 的。"""
    s = str(url or "").strip()
    if s and not s.lower().startswith(("http://", "https://")):
        s = "http://" + s
    m = re.match(r"^(https?://[^/]+)(/[^?#]*)?", s, re.IGNORECASE)
    if not m:
        return ""
    seg = (m.group(2) or "/").strip("/")
    first = seg.split("/")[0] if seg else ""
    return m.group(1) + ("/" + first + "/" if first else "/")


def _path_of(url):
    m = re.match(r"^https?://[^/]+(/[^?#]*)?", str(url or ""), re.IGNORECASE)
    return (m.group(1) or "/") if m else "/"


def _is_under_app(u, app_root):
    """这个地址是不是落在应用上下文里面（同源 + 路径前缀）。"""
    if not _same_site_url(u, app_root):
        return False
    p = _path_of(u).lower().rstrip("/")
    ap = _path_of(app_root).lower().rstrip("/")
    return bool(ap) and (p == ap or p.startswith(ap + "/"))


def _has_app_cookie(entry, url):
    """是否已经有「应用自己路径」的 Cookie（path=/hbtm-report 这种）。

    path=/ 的会话不算：那多半是门户或 CAS 的，报表应用不认。
    """
    ap = _path_of(_app_root(url)).lower().rstrip("/")
    if not ap:
        # 站点根下面的接口：没有「另一个应用」要单独换票，别白折腾
        return True
    for c in (entry.get("cookies") or []):
        cp = str(c.get("path") or "/").lower().rstrip("/")
        if cp and (cp == ap or cp.startswith(ap + "/")):
            return True
    return False


def _warmed_recently(host, app_path, ttl=600):
    ts = _WARMED.get((host, str(app_path or "").lower().rstrip("/")))
    return bool(ts and (time.time() - ts) < ttl)


def _trace_get(sess, label, url, trace, timeout):
    """GET 一个候选地址，把结果记进 trace（失败也不抛，交给上层判断）。"""
    item = {"label": label, "url": url, "status": None, "final": "",
            "cookie_paths": [], "note": ""}
    trace.append(item)
    try:
        resp = sess.get(url, timeout=timeout, allow_redirects=True)
    except Exception as e:
        item["note"] = f"连不上：{e}"
        return None
    item["status"] = getattr(resp, "status_code", None)
    item["final"] = str(getattr(resp, "url", "") or url)
    try:
        item["cookie_paths"] = sorted({str(c.path or "/") for c in sess.cookies})
    except Exception:
        pass
    if "/cas/login" in item["final"]:
        item["note"] = "停在登录页（大票根过期）"
    return resp


_LINK_RE = re.compile(
    r"""(?:href|src|action|url)\s*[=:]\s*["']([^"']{4,400})["']""", re.IGNORECASE)
# 菜单也可能是 JS 里拼的：openTab('/hbtm-report/…') / tab.url = '…'
_QUOTED_RE = re.compile(r"""["']([^"'\s]{4,400})["']""")


def _discover_app_links(sess, base, app_root, trace, timeout=20):
    """打开门户主页，找出指向该应用的入口链接。

    浏览器里「点报表管理 → 打开新页面」用的就是这个链接，有些门户会带一次性
    token，所以这类链接比直接拼上下文根更管用。
    """
    home = _norm_base(base) + "/portal/"
    resp = _trace_get(sess, "门户主页", home, trace, timeout)
    if resp is None:
        return []
    html = str(getattr(resp, "text", "") or "")
    key = _path_of(app_root).strip("/").lower()
    if not key or not html:
        return []
    here = str(getattr(resp, "url", "") or home)
    cands = [m.group(1) for m in _LINK_RE.finditer(html)]
    cands += [m.group(1) for m in _QUOTED_RE.finditer(html)]
    out, seen = [], set()
    for u in cands:
        u = u.strip()
        if u.lower().startswith(("javascript:", "#", "mailto:")):
            continue
        if key not in u.lower():
            continue
        full = urllib.parse.urljoin(here, u)
        if full in seen:
            continue
        seen.add(full)
        out.append(full)
    # 带参数的（一次性 token）优先，其次是 .do 页面（入口页），最后是静态资源
    def rank(u):
        return (0 if "?" in u else 1,
                0 if ".do" in u.lower() else 1,
                len(u))
    out.sort(key=rank)
    return out[:3]


def warm_app_session(url, timeout=30, page_url=None, verify=None):
    """确保 url 所属应用的会话已建立，返回 (该地址要用的 Cookie, trace)。

    只登门户是不够的：/hbtm-report/ 这类应用要单独换一次票。大票根过期
    （CAS 把请求顶回登录页）时抛 SiteLoginError，提示人工重新登录。

    verify(sess) -> bool：可选的「真的进去了吗」探针（通常就是拿目标接口
    打一次）。**必须有**——报表系统的 JSP 调用页在未认证时也返回 HTTP 200
    （框架/空壳页），只看状态码会把空会话当成功，然后 CAS 换票那步就永远
    轮不到执行，用户看到的就是「调用页 HTTP 200，但接口还说登录失效」。
    """
    global _TRACE
    m = re.match(r"^https?://([^/:]+(?::\d+)?)", str(url or ""),
                 re.IGNORECASE)
    entry = get_site(m.group(1)) if m else {}
    if not entry:
        raise SiteLoginError(f"{url} 没有对应的站点会话，请先打开「站点登录」")
    host = _host_of(entry.get("base") or m.group(1))
    base = entry.get("base") or m.group(1)
    target = str(url) if str(url).lower().startswith("http") \
        else "http://" + str(url)
    app_root = _app_root(target)
    sess = _mk_session(entry.get("cookies") or [])
    user = entry.get("username", "")
    trace = []
    _TRACE = trace

    page = str(page_url or "").strip()
    if page and not page.lower().startswith(("http://", "https://")):
        page = "http://" + page

    expired = False              # 有哪一步被顶回登录页了

    def run(kind, label, u):
        """跑一步 → 'ok' 进得去 / 'no' 没进去 / 'expired' 被顶回登录页。"""
        nonlocal expired
        resp = _trace_get(sess, label, u, trace, timeout)
        if resp is None:
            return "no"
        if _kicked_to_login(trace[-1]):
            expired = True
            return "expired"
        if kind == "root":
            # 应用根只是「顺带戳一下」：Tomcat 对任何请求都会发 JSESSIONID，
            # 有 Cookie 不代表认证过，所以这一步不判成功，还得走 CAS 换票
            return "no"
        if int(getattr(resp, "status_code", 200) or 200) >= 400:
            # 4xx/5xx（比如调用页要 POST、要参数）不能当「进去了」
            trace[-1]["note"] = trace[-1].get("note") or "服务端报错"
            return "no"
        if _looks_unauth(resp):
            trace[-1]["note"] = trace[-1].get("note") or \
                "返回的还是登录页/登录失效"
            return "no"
        return "ok"

    def done(mark=True):
        """收工。mark=False：这次没建成功，别写 _WARMED，否则十分钟内不再重试。"""
        _save_jar(host, sess)
        cdict = cookies_for_path(get_site(host), target)
        if cdict and mark:
            _WARMED[(host, _path_of(app_root).lower().rstrip("/"))] = time.time()
        return cdict, trace

    def accepted():
        """这一步「看着进去了」→ 再问一次目标接口；真答应才算成。"""
        if verify is None:
            return True
        try:
            ok = bool(verify(sess))
        except Exception:
            return True      # 探针自己出错（超时/断网）别把好会话判死
        if not ok:
            trace[-1]["note"] = (trace[-1].get("note") or "") + \
                ("；" if trace[-1].get("note") else "") + "但目标接口仍判未登录"
        return ok

    # 1) 抓取项里配的调用页（同应用才用）—— 打到就最快
    if page and _is_under_app(page, app_root) and \
            run("page", "调用页", page) == "ok" and accepted():
        return done()

    # 2) 门户主页里的「报表管理」入口：浏览器点菜单走的就是它（可能带 token）
    for u in _discover_app_links(sess, base, app_root, trace, timeout):
        if run("page", "门户报表入口", u) == "ok" and accepted():
            return done()

    # 3) 应用根戳一下（让服务端建会话），不判成功
    run("root", "应用根", app_root)

    # 4) 显式向 CAS 要一张该应用的票 = 浏览器静默换票那一下
    cas_ok = False
    if _path_of(app_root).strip("/"):
        # service 必须和 CAS 注册值完全一致，带不带尾斜杠是两种写法 ——
        # 都试一遍，多一个请求，比「明明有票根却建不出会话」强。
        services = [app_root]
        if app_root.endswith("/"):
            services.append(app_root[:-1])
        for i, svc in enumerate(services):
            label = "CAS换票" if i == 0 else "CAS换票(无尾斜杠)"
            if run("cas", label, _cas_url(base, svc)) == "ok":
                cas_ok = True
                if accepted():
                    return done()

    # 大票根是真的死了（CAS 把我们顶回登录页，且换票也没能回到应用）
    if expired and not cas_ok:
        raise SiteLoginError(_expired_text(host, app_root, user))
    if verify is not None:
        # 每一步都试过、也每次都拿目标接口验过，还是「未登录」：别把空会话
        # 交给上层去撞接口（那样只会再失败一次），直接把过程带出去报错。
        return {}, trace
    return done(mark=False)


def _expired_text(host, app_root, user):
    return (f"站点 {host} 的登录已失效（大票根过期），没法给"
            f"「{_path_of(app_root)}」建会话。请打开软件「站点登录」"
            f"重新登录一次" + (f"（账号 {user}）" if user else "")
            + f"。过程：{last_trace_text()}")


# 「这个报错是不是登录态过期」—— 界面（main.py）、抓取（fetch_json.py）
# 都拿这一份判据，别再各写一串关键字：2026-12-03 就是因为界面那边只认
# 「登录会话已失效」「请打开软件「站点登录」重新登录」这几句原文，而抓取那边
# 新加的几句（「站点会话没有生效」「导出接口回的是网页…」）一个字都不沾，
# 结果会话过期了只往日志里写一行红字，登录框死活不弹。
#
# 判据分三层，命中任意一层就算：
#   ① 我们自己抛的话里必带的名词（大票根 / 应用会话 / 站点会话 / 登录态）
#   ② 「站点登录」+「重新登录 / 登录一次」这类指路的话（措辞改来改去也不怕）
#   ③ 服务端自己用 JSON/HTML 明说的（登录失效 / 请重新登录 / 会话过期 …）
_LOGIN_DEAD_WORDS = (
    "大票根", "登录会话已失效", "登录已失效", "会话已失效", "登录态失效",
    "站点登录态失效", "应用会话没能建立", "应用会话没有建立",
    "站点会话没有生效", "站点会话未生效", "没有已登录的同站点会话",
    "登录态没带上", "没登录过", "尚未登录",
)
_LOGIN_DEAD_MSG = (
    "登录失效", "请重新登录", "重新登录一次", "未登录", "会话过期",
    "登录已过期", "登录超时", "session expired", "not logged in",
    "invalid session", "login required",
)


def looks_login_expired(text):
    """这段报错/日志是不是在说「站点登录态过期了，得人工登一次」。

    只判文本，不发请求、不碰界面 —— 定时任务（run_once）也能用。
    """
    t = str(text or "")
    if not t.strip():
        return False
    if any(w in t for w in _LOGIN_DEAD_WORDS):
        return True
    low = t.lower()
    # 指路的话：不管前后怎么措辞，只要一边说站点登录、一边让你重新登一次
    if "站点登录" in t and any(w in t for w in
                              ("重新登录", "登录一次", "登一次", "再登录")):
        return True
    if "⑩" in t and "登录" in t:
        return True
    return any(w in low for w in _LOGIN_DEAD_MSG)


def _looks_unauth(resp):
    """这一步的响应是不是「没进去」：登录页 HTML，或 JSON 明说登录失效。

    Cookie 不能当判据 —— Tomcat 对任何请求都会发 JSESSIONID，没认证也有。
    """
    text = str(getattr(resp, "text", "") or "").lstrip()
    if not text:
        return False
    if text[:1] == "{":
        try:
            payload = json.loads(text[:200000])
        except Exception:
            return False
        if not isinstance(payload, dict):
            return False
        msg = str(payload.get("msg") or payload.get("message") or "")
        return any(w in msg for w in
                   ("登录失效", "请重新登录", "未登录", "会话过期",
                    "not logged in", "invalid session"))
    low = text[:600].lower()
    if "<title>" in low and ("登录" in text[:600]):
        return True
    # 典型登录表单：有 password 输入框 + login 字样
    return ("password" in low and ("login" in low or "登录" in text[:600])
            and "<form" in low)


def _kicked_to_login(item):
    """这一步是不是被 CAS 顶回登录页了（说明大票根过期）。"""
    return "/cas/login" in str((item or {}).get("final") or "")


def last_trace_text():
    """最近一次建会话的过程（失败时拼进报错/诊断文件）。"""
    lines = []
    for it in _TRACE:
        st = it.get("status")
        st = f"HTTP {st}" if st else "—"
        tail = f"，{it['note']}" if it.get("note") else ""
        fin = str(it.get("final") or "")
        if fin and fin != it["url"]:
            if len(fin) > 150:      # 换票成功的 final 带一长串 ticket
                fin = fin[:147] + "…"
            tail += f"，最终 {fin}"
        lines.append(f"{it['label']} {st}{tail}")
    return "；".join(lines)


def _warm_fail_text(url, trace):
    host = _host_of(url)
    return (
        f"站点 {host} 的「{_path_of(_app_root(url))}」应用会话没能建立"
        f"（只登门户不够，报表是另一个应用）。过程：{last_trace_text()}"
        f"。请打开软件「站点登录」重新登录，并确认抓取项的「站点会话」"
        f"填的是 {host}")


def cookie_header_for(url, max_age_min=25, force_renew=False, page_url=None,
                      verify=None):
    """抓取项发请求前调：返回该地址要带的 Cookie 头值（None=这个站点没登录过）。

    JSESSIONID 是服务端 30 分钟无操作过期的东西，本地记的登录时间超过
    max_age_min 分钟就先续一次票（2 个请求的事，比抓到一半断了强）。
    force_renew=True：不查新鲜度，直接走一遍目标地址换票（抓到一半被
    踢回登录页时用它重试一次）。
    verify(sess)->bool：建应用会话时拿来确认「真进去了」，见 warm_app_session。
    续不上 → 抛 SiteLoginError，消息引导用户去界面重新登录。
    """
    m = re.match(r"^https?://([^/:]+(?::\d+)?)", str(url or ""),
                 re.IGNORECASE)
    if not m:
        return None
    host = m.group(1).lower()
    entry = get_site(host)
    if not entry:
        return None
    if force_renew:
        return force_refresh(url, page_url=page_url, verify=verify)
    # 隔久了先续命（也验证一下是不是真活着）
    ts = _parse_login_time(entry.get("login_time"))
    if ts is None or (time.time() - ts) > max_age_min * 60:
        alive, cookies = session_alive(host, entry)
        if not alive:
            raise SiteLoginError(
                f"站点 {host} 的登录会话已失效（大票根过期）。"
                f"请打开软件「站点登录」重新登录一次（账号 {entry.get('username', '')}）")
        entry = get_site(host)
    # 只有门户/CAS 的票不算数：报表（/hbtm-report/ 这类）是**另一个应用**，
    # 必须先走一次「主页 → 报表管理」把它的会话建起来，否则打过去必是
    # 「登录失效」。这一步漏掉，就是登录明明成功、抓取却一直报登录失效。
    #
    # 注意这里**不看**「有没有 path=/hbtm-report 的 Cookie」：Tomcat 对任何
    # 请求都会发 JSESSIONID，未认证也一样，拿它当判据会把空会话当成功。
    # 只有本进程真的验证通过过（_WARMED）才跳过，否则老实重建一次。
    app_path = _path_of(_app_root(url))
    if app_path.strip("/") and not _warmed_recently(host, app_path):
        return force_refresh(url, page_url=page_url, verify=verify)
    cdict = cookies_for_path(entry, url)
    if not cdict:
        # 存的是别的路径的票，要抓的路径还没建会话 → 建立应用会话
        return force_refresh(url, page_url=page_url, verify=verify)
    return "; ".join(f"{k}={v}" for k, v in cdict.items())


def _parse_login_time(s):
    try:
        return _dt.strptime(str(s), "%Y-%m-%d %H:%M:%S").timestamp()
    except Exception:
        return None


def status_text(base):
    """给界面状态栏用：一句话说清登录状态。"""
    entry = get_site(base)
    if not entry:
        return "未登录"
    alive, _ = session_alive(_host_of(base), entry)
    who = entry.get("username") or ""
    when = entry.get("login_time") or ""
    return ("已登录（" + who + (f"，{when} 登录" if when else "") + "）"
            if alive else f"已失效（上次 {when}），请重新登录")
