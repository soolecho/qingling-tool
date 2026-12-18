# -*- coding: utf-8 -*-
"""终端管理平台（/usi-ntelligent-terminal/）—— 查设备 + 取流程记录。

接口来自 HAR 实测（2026-12-18，D:\\个人仓库\\10.214.52.71.har）：

  1) 搜串号（页面「快捷查询」）：
     GET  {base}/usi-ntelligent-terminal//getTMQueryDataQuest
          ?page=1&limit=10&paramName=terminalNO&paramCode={串号}
     → {"code":"0","msg":"查询成功","count":"1","data":[{ terminalNo,
        cityCode, devCode, countyCode, godownCode, staffId, statusTrip,
        statusUsable, history, orderTime, updTime, ... }]}

  2) 取流程记录（点开结果后页面下方的流程）：
     POST {base}/usi-ntelligent-terminal//getOrbitListData
          terminalNO={串号}&cityCode={cityCode}
     → {"totalProperty":6,"success":true,"root":[
          {"id":"641385110","terminalNO":"...","opeTme":"2026-11-30",
           "operator":"dw3_zc_chenglu","opeMode":"1",
           "opeContent":"2026-11-30 20:12:49 dw3_zc_chenglu 装维FTTR装机归档,...",
           "staus":"在用","remarks":null}, ...]}

要点：
  · 登录会话走 site_login（和主软件「自动推送」同一套 CAS 短信登录）。
    这个应用（/usi-ntelligent-terminal/）和报表（/hbtm-report/）一样是
    独立上下文，要单独「换票」建立会话 —— warm_app_session 已处理，
    verify 探针就用搜索接口打一发（返回 JSON 才算真进去了）。
  · 会话路径双斜杠（//getOrbitListData）是原样抄 HAR 的，别自作主张改。
"""

import json
import re
import time
import urllib.parse

import requests

import site_login

APP_PATH = "/usi-ntelligent-terminal"
SEARCH_PATH = APP_PATH + "//getTMQueryDataQuest"
ORBIT_PATH = APP_PATH + "//getOrbitListData"
PAGE_PATH = APP_PATH + "//terminal_queryIndexQuery"

UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/93.0.4577.63 Safari/537.36")

PROBE_SN = "__PROBE__"


class OrbitLoginError(Exception):
    """站点没登录 / 登录失效（大票根或应用会话过期）—— 界面据此弹登录框。"""


class OrbitApiError(Exception):
    """接口报错 / 网络异常 / 返回认不出来。"""


def norm_base(base):
    b = str(base or "").strip()
    if b and not b.lower().startswith(("http://", "https://")):
        b = "http://" + b
    return b.rstrip("/")


def host_of(base):
    m = re.match(r"^https?://([^/:]+(?::\d+)?)", norm_base(base), re.IGNORECASE)
    return (m.group(1) if m else norm_base(base)).lower()


def norm_sn(s):
    """串号归一：去空白、全角转半角、转大写。"""
    t = str(s or "").strip()
    if not t:
        return ""
    out = []
    for ch in t:
        code = ord(ch)
        if 0xFF01 <= code <= 0xFF5E:            # 全角 → 半角
            out.append(chr(code - 0xFEE0))
        elif ch in "\u3000\u00a0":
            out.append(" ")
        else:
            out.append(ch)
    return "".join(out).strip().upper()


def page_url(base, sn=""):
    """查询页地址（Referer / 建会话时的「调用页」）。"""
    q = {"godownType": "terminalNO"}
    if sn:
        q["godownCode"] = sn
    return norm_base(base) + PAGE_PATH + "?" + urllib.parse.urlencode(q)


def _headers(base, sn="", ajax=True):
    h = {
        "User-Agent": UA,
        "Accept": "application/json, text/javascript, */*; q=0.01",
        "Accept-Language": "zh-CN,zh;q=0.9",
        "Referer": page_url(base, sn),
        "Origin": norm_base(base),
        "Connection": "keep-alive",
    }
    if ajax:
        h["X-Requested-With"] = "XMLHttpRequest"
    return h


def _looks_login_text(text):
    t = str(text or "")
    if not t:
        return False
    if site_login.looks_login_expired(t):
        return True
    low = t.lower()
    if "<title>" in low and "登录" in t[:800]:
        return True
    return False


def _read_json(resp, what):
    """把响应读成 dict；返回网页/登录失效 → OrbitLoginError。"""
    final = str(getattr(resp, "url", "") or "")
    if "/cas/login" in final.lower():
        raise OrbitLoginError(
            "终端管理平台的登录会话已失效（被跳回 CAS 登录页）。"
            "请点右上角「站点登录」重新登录一次")
    status = int(getattr(resp, "status_code", 0) or 0)
    text = str(getattr(resp, "text", "") or "")
    head = text.lstrip()[:400]
    ct = str((getattr(resp, "headers", {}) or {}).get("Content-Type", ""))
    if status in (401, 403):
        raise OrbitLoginError(f"{what}说没有权限/未登录（HTTP {status}）")
    if status >= 400:
        raise OrbitApiError(f"{what}返回 HTTP {status}：{head[:160]}")
    if not head.startswith("{"):
        if ("<html" in head.lower() or "<!doctype" in head.lower()
                or "text/html" in ct.lower() or "登录" in head):
            raise OrbitLoginError(
                f"{what}返回的是网页不是数据 —— 登录会话过期了（服务端把请求"
                f"顶回登录页）。请点右上角「站点登录」重新登录一次")
        raise OrbitApiError(f"{what}返回的不是 JSON：{head[:160]}")
    try:
        data = json.loads(text)
    except Exception:
        raise OrbitApiError(f"{what}返回的 JSON 解析失败：{head[:160]}")
    if not isinstance(data, dict):
        raise OrbitApiError(f"{what}返回的结构不对（不是对象）")
    # 有的系统 200 也回 {"code":"-1","msg":"未登录"}：
    msg = str(data.get("msg") or data.get("message") or "")
    if _looks_login_text(msg) or any(w in msg for w in
                                    ("未登录", "登录失效", "会话过期", "请重新登录")):
        raise OrbitLoginError(f"{what}说：{msg}（登录会话过期，请重新登录）")
    return data


def _request(sess, method, url, *, params=None, data=None, sn="",
             timeout=25, retries=0, retry_wait=1.0, what=""):
    """带重试的发请求。网络异常/5xx 重试；登录失效不重试，直接抛。"""
    last = None
    for i in range(int(retries) + 1):
        try:
            if method == "GET":
                r = sess.get(url, params=params, headers=_headers(url, sn),
                             timeout=timeout, allow_redirects=True)
            else:
                h = _headers(url, sn)
                h["Content-Type"] = \
                    "application/x-www-form-urlencoded; charset=UTF-8"
                r = sess.post(url, data=data, headers=h, timeout=timeout,
                              allow_redirects=True)
            if int(getattr(r, "status_code", 0) or 0) >= 500 and i < retries:
                last = OrbitApiError(f"{what}返回 HTTP {r.status_code}")
                time.sleep(retry_wait)
                continue
            return r
        except requests.RequestException as e:
            last = OrbitApiError(f"{what}请求发不出去：{e}")
            if i < retries:
                time.sleep(retry_wait)
                continue
            raise last
    raise last or OrbitApiError(f"{what}失败")


# ------------------------------------------------------------ 会话（登录）

def make_verify(base):
    """建会话时的「真的进去了吗」探针：用搜索接口打一发，回 JSON 才算过。"""
    base = norm_base(base)

    def verify(sess):
        try:
            r = sess.get(base + SEARCH_PATH,
                         params={"page": 1, "limit": 1,
                                 "paramName": "terminalNO",
                                 "paramCode": PROBE_SN},
                         headers=_headers(base, PROBE_SN), timeout=20,
                         allow_redirects=True)
        except Exception:
            return False
        if int(getattr(r, "status_code", 200) or 200) != 200:
            return False
        t = str(getattr(r, "text", "") or "").lstrip()
        if not t.startswith("{"):
            return False
        try:
            d = json.loads(t)
        except Exception:
            return False
        msg = str(d.get("msg") or "")
        if any(w in msg for w in ("未登录", "登录失效", "请重新登录")):
            return False
        return ("data" in d) or str(d.get("code", "")) in ("0", "200")

    return verify


def get_cookie(base, force=False, sn="", timeout=30):
    """取该站点对这应用的 Cookie 头；没登录/续不上 → OrbitLoginError。"""
    base = norm_base(base)
    url = base + ORBIT_PATH
    try:
        ck = site_login.cookie_header_for(
            url, force_renew=bool(force), page_url=page_url(base, sn),
            verify=make_verify(base))
    except site_login.SiteLoginError as e:
        raise OrbitLoginError(str(e))
    if not ck:
        raise OrbitLoginError(
            f"站点 {host_of(base)} 还没登录过：请点右上角「站点登录」登录一次"
            f"（获取短信验证码 → 填码 → 登录）")
    return ck


def login_status(base):
    """本地看登录状态（不发网络请求）：返回 (已登录: bool, 一句话)。"""
    base = norm_base(base)
    if not base:
        return False, "还没填站点地址"
    e = site_login.get_site(base)
    if not e:
        return False, "未登录"
    who = e.get("username") or ""
    when = e.get("login_time") or ""
    return True, ("已登录（" + (who or "?")
                  + (f"，{when} 登录" if when else "") + "）")


# ------------------------------------------------------------ 业务接口

def _cookie_session(base, cookie):
    sess = requests.Session()
    if cookie:
        sess.headers["Cookie"] = cookie
    return sess


def search_devices(base, sn, cookie, timeout=25, retries=0):
    """按串号查设备。返回 data 列表（可能多条，可能空）。"""
    base = norm_base(base)
    sess = _cookie_session(base, cookie)
    r = _request(sess, "GET", base + SEARCH_PATH,
                 params={"page": 1, "limit": 10,
                         "paramName": "terminalNO", "paramCode": sn},
                 sn=sn, timeout=timeout, retries=retries,
                 what="查询设备")
    data = _read_json(r, "查询设备")
    code = str(data.get("code", ""))
    if "data" not in data and code not in ("0", "200", ""):
        raise OrbitApiError(f"查询设备报错：{data.get('msg') or code}")
    rows = data.get("data")
    if rows is None:
        rows = []
    if not isinstance(rows, list):
        raise OrbitApiError("查询设备返回的 data 不是列表")
    return [x for x in rows if isinstance(x, dict)]


def fetch_orbit(base, sn, city_code, cookie, timeout=25, retries=0):
    """取该设备的流程记录（root 列表，最新的一般在前）。"""
    base = norm_base(base)
    sess = _cookie_session(base, cookie)
    r = _request(sess, "POST", base + ORBIT_PATH,
                 data={"terminalNO": sn, "cityCode": city_code or ""},
                 sn=sn, timeout=timeout, retries=retries,
                 what="取流程记录")
    data = _read_json(r, "取流程记录")
    if data.get("success") is False:
        raise OrbitApiError(f"取流程记录报错：{data.get('msg') or data}")
    rows = data.get("root")
    if rows is None:
        rows = []
    if not isinstance(rows, list):
        raise OrbitApiError("取流程记录的 root 不是列表")
    return [x for x in rows if isinstance(x, dict)]


# ------------------------------------------------------------ 时间 / 单串号

_TS_RE = re.compile(r"(\d{4}-\d{2}-\d{2})[ T](\d{2}:\d{2}:\d{2})")


def event_time(ev):
    """流程记录的时间：优先从 opeContent 开头抠完整时间，其次 opeTme。"""
    content = str((ev or {}).get("opeContent") or "")
    m = _TS_RE.search(content[:40])
    if m:
        return f"{m.group(1)} {m.group(2)}"
    t = str((ev or {}).get("opeTme") or "").strip()
    if t:
        m2 = _TS_RE.search(t)
        if m2:
            return f"{m2.group(1)} {m2.group(2)}"
        if re.match(r"^\d{4}-\d{2}-\d{2}$", t):
            return t + " 00:00:00"
    return ""


def fetch_one(base, sn, cookie, timeout=25, retries=0):
    """查一个串号：搜设备 → 取流程。

    返回 {"sn", "found", "device", "events", "note"}：
      · 没搜到 → found=False
      · 搜到多条时优先 terminalNo 完全相等的，否则取第一条（note 里说明）
    """
    sn = norm_sn(sn)
    base = norm_base(base)
    rows = search_devices(base, sn, cookie, timeout=timeout, retries=retries)
    if not rows:
        return {"sn": sn, "found": False, "device": {}, "events": [],
                "note": "没搜到这个串号"}
    dev = None
    for r in rows:
        if norm_sn(r.get("terminalNo")) == sn:
            dev = r
            break
    note = ""
    if dev is None:
        dev = rows[0]
        note = (f"没有完全同号的，取了返回的第一条 "
                f"{dev.get('terminalNo') or '?'}（共 {len(rows)} 条）")
    real_sn = norm_sn(dev.get("terminalNo")) or sn
    city = str(dev.get("cityCode") or "").strip()
    events = fetch_orbit(base, real_sn, city, cookie, timeout=timeout,
                         retries=retries)
    return {"sn": real_sn, "queried_sn": sn, "found": True, "device": dev,
            "events": events, "note": note}
