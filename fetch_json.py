# -*- coding: utf-8 -*-
"""⑨ 抓取：按配好的请求去接口取数，转成表格文件，交给现有流程处理。

整个功能只做一件事：**把接口返回的 JSON 变成 xlsx 放在文件夹里**。
之后的读取、筛选、写模板、截图、推送，全是现有 pipeline 的事，一行都不用改。

一个任务可以挂**多条**抓取项（本项目就要四个源表）：
  一条「抓取项」= 一次请求 + 一个输出文件。四条就是四次请求、四个文件，
  依次下载到同一个目录里，文件名各不相同（否则后面的覆盖前面的）。

请求组装规则：
  · 请求头：headers 列表（key/value），原样发送
  · 请求体：默认 JSON body（body_mode="json"），也可以换成表单 form
  · 参数值支持时间占位符（见 fetch_vars）：{{本月首日}} / {{现在}} / {{今日-7}} …
  · app_secret 之类按对方的要求「直接当参数传」时，照抄成一行参数即可

为什么注释和日志都写得这么啰嗦：这地方一旦取错数（比如时间范围配错、
拿了上个月的），后面所有通报都是错的，而且很难一眼看出来。
"""

import copy
import difflib
import json
import os
import re
import tempfile
import time
from datetime import datetime as _dt

import fetch_vars
import json_report
import site_login
from defaults import DEFAULT_FETCH, DEFAULT_FETCH_ITEM

try:
    import requests
except ImportError:          # 打包环境理论上一定有，缺了给个明白话
    requests = None


class FetchError(Exception):
    """请求失败 / 响应不通。消息直接进日志，写清楚是哪一步不通。

    text / status 顺手把「那次响应的原文」带出来：出问题时这点原文
    是唯一能判断「鉴权挂」还是「参数挂」的东西，上层拿去存档。
    """

    def __init__(self, msg, text="", status=None):
        super().__init__(msg)
        self.text = text
        self.status = status


# ------------------------------------------------------------------ 配置归一

def norm_item(item):
    """补默认值，顺便把脏数据（空行、没填 key 的参数）清掉。"""
    out = copy.deepcopy(DEFAULT_FETCH_ITEM)
    if isinstance(item, dict):
        out.update({k: v for k, v in item.items() if v is not None})
    tb = dict(json_report.DEFAULT_JSON_TABLE)
    if isinstance(out.get("table"), dict):
        tb.update({k: v for k, v in out["table"].items() if v is not None})
    out["table"] = tb
    out["headers"] = _pairs(out.get("headers"), split=True)
    out["params"] = _pairs(out.get("params"))
    out["vars"] = norm_vars(out.get("vars"))
    out["paging"] = norm_paging(out.get("paging"))
    out["body"] = str(out.get("body") or "")
    out["url"] = str(out.get("url") or "").strip()
    out["method"] = "GET" if str(out.get("method") or "").upper() == "GET" \
        else "POST"
    out["body_mode"] = "form" if str(out.get("body_mode") or "") == "form" \
        else "json"
    # 响应处理：json=把响应当接口数据解析（默认，要翻页）；
    #           file=把响应当**文件**存下来（网页上点「导出」走的那条路）
    _rm = str(out.get("resp_mode") or "").strip().lower()
    out["resp_mode"] = "file" if _rm in (
        "file", "download", "xlsx", "文件", "下载") else "json"
    out["timeout"] = max(5, int(out.get("timeout") or 180))
    out["name"] = str(out.get("name") or "").strip() or "抓取项"
    out["save_name"] = str(out.get("save_name") or "").strip()
    out["save_dir"] = str(out.get("save_dir") or "").strip()
    out["enabled"] = bool(out.get("enabled", True))
    return out


def _pairs(lst, split=False):
    """[{key,value,checked}] → 只留填了 key 的、勾选的。

    split=True 时顺便拆「key: value」整行（请求头专用，见 _split_kv）。
    """
    out = []
    for p in (lst or []):
        if isinstance(p, dict):
            k = str(p.get("key") or "").strip()
            if not k or not p.get("checked", True):
                continue
            v = p.get("value", "")
            if split:
                k, v = _split_kv(k, v)
            out.append({"key": k, "value": v, "checked": True})
    return out


# ------------------------------------------------------------ 请求头自检
#
# 这一节的由来：EOMS 网关（…/ServiceOpenFrame/gate）靠**请求头**里的
# app_key / app_secret / method / v 认调用方、决定调哪个接口。少一个都
# 是 HTTP 200 + {"message":"请求失败"}，看着像「接口没数据」，其实请求
# 根本没进去。这种错在响应里一点线索都没有，只能发之前提醒。

GATE_KEYS = ("app_key", "app_secret", "method", "v")

# 这几个头**不能照抄**：长度、主机、连接方式都是按「上一次那个请求」算的，
# 抄过来就是错的。尤其 Content-Length —— 值比实际 body 短，服务端读到一半
# 就当请求结束了，报出来就是一个没有任何线索的 500。
_TRANSPORT = ("content-length", "host", "transfer-encoding", "connection")

_KV_SEP = re.compile(r"[:=：＝]")
_GUID = re.compile(r"^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-"
                   r"[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$")


def _split_kv(k, v):
    """「app_key: 7b2e…」整行粘进「参数名」列时，就地拆成 key / value。

    参数名里不会出现 : 或 =，出现了基本就是整行粘错 —— 这是从 Postman /
    接口文档抄 headers 最常见的形态，拆开比报「请求失败」让人自己猜强。
    值那列已经填了就以填报的为准（只拆参数名，不覆盖值）。
    """
    k = str(k or "").strip()
    v = "" if v is None else str(v)
    m = _KV_SEP.search(k)
    if not m:
        return k, v
    left = k[:m.start()].strip()
    right = k[m.end():].strip()
    if not left or not right:
        return k, v
    return left, (v.strip() or right)


def _looks_like_value(k):
    """这个「参数名」是不是其实是一串值（app_key / token / 密钥）。

    GUID、32 位十六进制、又长又带数字又没下划线的串 —— 都不是参数名的长相。
    """
    k = str(k or "").strip()
    if not k or " " in k:
        return False
    if _GUID.match(k) or re.fullmatch(r"[0-9a-fA-F]{32}", k):
        return True
    return len(k) >= 24 and bool(re.search(r"\d", k)) and "_" not in k


def _near_gate(k):
    """「methodc」「mehtod」「appkey」这种拼错的公共参数 → 正确名字。

    网关只认死的四个名字，多一个字母就是 api_not_exist —— 而这种错
    从响应里完全看不出来，只能在这儿抓。
    """
    low = str(k or "").strip().lower()
    if len(low) < 3 or low in GATE_KEYS:
        return ""
    hit = difflib.get_close_matches(low, list(GATE_KEYS), n=1, cutoff=0.82)
    return hit[0] if hit else ""


def check_headers(item, now=None):
    """发请求前自检请求头 → (headers, 问题列表)。问题列表是给人看的整句。"""
    item = norm_item(item)
    heads = headers_obj(item, now)
    notes = []
    bad = [k for k in heads if _looks_like_value(k)]
    for k in bad:
        notes.append("请求头的「参数名」填成了值：%s —— 左边那列要写 app_key "
                     "这种英文名，值写到右边" % _short(k, 22))
    low = {str(k).strip().lower() for k in heads}
    for k in heads:
        near = _near_gate(k)
        if near:
            notes.append("请求头「%s」像是拼错了：网关只认 %s，多一个字母少一个"
                         "字母都调不到接口" % (_short(k, 20), near))
    url = str(item.get("url") or "").lower()
    gateway = ("serviceopenframe" in url) or ("/gate" in url)
    miss = [x for x in GATE_KEYS if x not in low]
    if gateway and bad:
        notes.append("照这样改（四行，左参数名右值）：app_key / app_secret / "
                     "method / v —— 现在缺 " + ("、".join(miss) or "无"))
    elif gateway and miss:
        # 少一个（哪怕只差 method）就一定是 200 + 「请求失败」，没有第二种可能
        notes.append("网关要的请求头缺了：%s —— EOMS 网关只认请求头里的 "
                     "app_key / app_secret / method / v，少一个都返回「请求失败」"
                     % "、".join(miss))
    dropped = [str(p["key"]).strip() for p in item["headers"]
               if str(p["key"]).strip().lower() in _TRANSPORT]
    if dropped:
        notes.append("请求头里的 %s 不发（长度/主机由程序自己算；照抄别人抓包里"
                     "的值会带出莫名其妙的 500）" % "、".join(dropped))
    ct = ""
    for k, v in heads.items():
        if str(k).strip().lower() == "content-type":
            ct = str(v).strip()
    if ct and item["body_mode"] == "json" and "json" not in ct.lower():
        notes.append("Content-Type 是「%s」，但这一项发的是 JSON body —— "
                     "服务端按文本解析会取不到参数（表现就是 500）。这个头不用"
                     "手填，删掉即可（发 JSON 时程序自己带 application/json）"
                     % _short(ct, 40))
    return heads, notes


# ------------------------------------------------ 网关错误码翻人话
#
# EOMS 网关失败时只回一句短短的话，原因藏在 ResultInfo / Result 里，比如
#   {"code":"-1","message":"请求失败","ResultInfo":"api_not_exist",
#    "Result":"-1102","status":-1}
# 「api_not_exist」= 网关没找到要调的接口 —— 也就是请求头 method 没给。
# 不翻出来的话，用户只会看到「请求失败」，然后去改请求体（白改）。

_EOMS_REASONS = (
    ("api_not_exist", "接口不存在",
     "请求头 method 没给、或者值写错了 —— 网关靠 method 头挑接口，写在请求体里不算"),
    ("api_not_found", "接口不存在",
     "请求头 method 没给、或者值写错了 —— 网关靠 method 头挑接口"),
    ("app_not_exist", "调用方不存在",
     "app_key 没给或不对（它跟 app_secret 是一对，要一起给）"),
    ("appkey", "调用方不对", "app_key 没给或不对"),
    ("sign", "验签没过", "app_secret 不对，或者跟 app_key 不是一对"),
    ("token", "令牌不对", "token 过期或没带，重新取一次"),
    ("param", "参数不对",
     "请求体里有字段不合法（时间写法、报表编号这些），照接口文档核对"),
)


def _payload_codes(payload):
    """把响应里像「错误码」的短值捞出来：[(字段名, 值)]。"""
    if not isinstance(payload, dict):
        return []
    out = []
    for k in ("ResultInfo", "resultInfo", "Result", "result",
              "code", "status", "message", "msg"):
        v = payload.get(k)
        if isinstance(v, bool) or v is None:
            continue
        if isinstance(v, (str, int, float)) and str(v).strip():
            out.append((k, str(v).strip()))
    return out


def eoms_hint(payload):
    """网关错误码 → (给人看的一行, 下一步建议)。看不出来返回 ("", "")。"""
    codes = _payload_codes(payload)
    for word, what, how in _EOMS_REASONS:
        hit = [f"{k}={v}" for k, v in codes if word in str(v).lower()]
        if not hit:
            continue
        # 顺手把 Result 的码带上（api_not_exist + Result=-1102 一起报给运维有用）
        if isinstance(payload, dict):
            for k in ("Result", "result"):
                v = str(payload.get(k) or "").strip()
                if v and v not in ("0", "-0", "1") and f"{k}={v}" not in hit:
                    hit.append(f"{k}={v}")
                    break
        return f"· 网关的判断：{what}（{'、'.join(hit)}）—— {how}", how
    return "", ""


# ------------------------------------------------ HTTP 错误页翻人话
#
# 「HTTP 500」是 Tomcat 吐出来的一整段 HTML：里面有 <style> 上百个字（配色、
# 字体全写在里面），真正有用的东西只有隐藏的 Message / Exception 那两行。
# 直接把前 300 字塞进日志的后果是：用户看到一屏 CSS，以为「接口彻底坏了」，
# 而实际原因（NullPointerException = 参数没解析到）一个字都没露出来。
#
# 更关键的是**结论**：能返回 500 说明网关已经放行（否则是 api_not_exist），
# 也就是 app_key / method / v 这套是对的，再去改请求头纯属白折腾 ——
# 该改的是请求体，或者「JSON body / 表单」这种发法。

_TAG = re.compile(r"<[^>]+>")
_ENT = (("&nbsp;", " "), ("&lt;", "<"), ("&gt;", ">"), ("&quot;", '"'),
        ("&#39;", "'"), ("&amp;", "&"))


def _untag(s, keep_br=False):
    """HTML 片段 → 一行行白字（去标签、解实体、压空白）。

    <style> / <script> 整块先删掉：Tomcat 错误页的 CSS 有几百个字，
    去标签之后它们会变成正文 —— 日志里最刺眼的就是这段垃圾。
    """
    s = str(s or "")
    s = re.sub(r"(?is)<(style|script)\b.*?</\1>", " ", s)
    s = re.sub(r"(?is)<head\b.*?</head>", " ", s)
    if keep_br:
        s = re.sub(r"(?i)<br\s*/?>", "\n", s)
        s = re.sub(r"(?i)</(p|div|tr|h[1-6]|pre|li)>", "\n", s)
    s = _TAG.sub(" ", s)
    for a, b in _ENT:
        s = s.replace(a, b)
    s = re.sub(r"[ \t\u00a0]+", " ", s)
    return "\n".join(x.strip() for x in s.splitlines() if x.strip())


def html_facts(html):
    """从 Tomcat 错误页里抠出真正有用的几行：标题 / Message / 异常栈顶。

    页面里同一个值会出现两遍（`<b>Exception</b> <pre>java.lang.Xxx`），
    按值去重，否则日志里同一句话念两遍，看着像两个错。
    """
    out, seen = [], set()

    def add(line, value):
        if value and value not in seen:
            seen.add(value)
            out.append(line)

    m = re.search(r"(?is)<title>(.*?)</title>", html)
    if m:
        add("页面标题：" + _untag(m.group(1)), _untag(m.group(1)))
    for label in ("Message", "消息", "Description", "Exception", "异常"):
        m = re.search(r"(?is)<b>\s*%s\s*</b>\s*(?:<u>)?(.*?)(?:</u>)?\s*</p>"
                      % re.escape(label), html)
        if not m:
            continue
        v = _untag(m.group(1))
        if v and len(v) < 400:
            add("%s：%s" % (label, v), v)
    m = re.search(r"(?is)<pre>(.*?)</pre>", html)
    if m:
        lines = _untag(m.group(1)).splitlines()
        if lines:
            add("异常类型：" + lines[0][:160], lines[0].strip())
    return out


def _is_html(text):
    low = str(text or "")[:400].lower()
    return "<html" in low or "<!doctype" in low or "<body" in low


def _aioobe(raw):
    """错误页里是不是 java.lang.ArrayIndexOutOfBoundsException（按 ~~ 切错的那种）。"""
    s = str(raw or "")
    return ("ArrayIndexOutOfBounds" in s
            or "IndexOutOfBounds" in s or "ArrayIndex" in s)


def http_fail_text(status, text="", item=None, tried=None):
    """非 200 的完整说明：结论 + 服务器原话 + 下一步。

    `tried` 是「换发法都试过了」的结果（list[str]），有就一起说，
    免得用户再问「那是不是表单的问题」。
    """
    raw = str(text or "")
    lines = ["接口返回 HTTP %s%s" % (
        status, "（服务器错误页）" if _is_html(raw) and int(status or 0) >= 500
        else "")]
    facts = html_facts(raw) if _is_html(raw) else []
    lines.extend(facts[:4])
    try:
        st = int(status or 0)
    except (TypeError, ValueError):
        st = 0
    if st >= 500:
        lines.append("· 网关已经放行了这次请求（不放行会回 api_not_exist）→ "
                     "app_key / app_secret / method / v 这套是对的，先别动请求头")
        if _aioobe(raw):
            # 这一条有确定答案，别让用户去猜「参数名大小写」那些
            lines.append("· 服务端数组越界（ArrayIndexOutOfBoundsException）：它把某个"
                         "参数按 ~~ 切成两段去取，结果只切出一段")
            bad = _suffix_only(body_raw(item)) if isinstance(item, dict) else []
            if bad:
                lines.append("  → 就是 %s：值只有「@@ @//minute/」这种后缀，没有"
                             "「开始~~结束」那段" % "、".join(bad))
                lines.append("  → 要么清空它（不筛这项），要么写成完整区间："
                             "2026-10-01 00:00~~2026-10-31 00:00@@ @//minute/")
            else:
                lines.append("  → 找一个「只写了 @@ 后缀、没有 开始~~结束」的时间"
                             "参数（常见是 end_time / send_time）清空它或补成完整区间")
        else:
            lines.append("· 500 是网关后面那个服务自己抛的异常 → 问题在请求体："
                         "参数名对不对（大小写）、数字/字符串类型、时间写法、必填项漏没漏")
            lines.append("· 也可能是「发法」不对：有些接口只认表单，JSON body 发过去它"
                         "解析不到参数就是空指针")
    elif st in (401, 403):
        lines.append("· 这是鉴权/权限被拒：请求头里的 app_key / app_secret / token 不对")
    elif st == 404:
        lines.append("· 地址不对：接口路径少一段、多了个斜杠都可能 404")
    elif st == 400:
        lines.append("· 参数被拒：请求体里有不合法的东西（时间写法、报表编号）")
    elif st == 200:
        lines.append("· 状态码是 200，但回来的是一张网页而不是 JSON —— 网关把请求"
                     "转去了登录页/错误页（登录态没带上），或者地址指向的不是接口")
    elif st:
        lines.append("· 服务器不接受这次请求，看上面那句原话")
    if tried:
        lines.append("· 换发法都试过了：" + "；".join(tried))
        if st >= 500:
            lines.append("  → 三种发法全是 500，就不是「表单/JSON」的事，"
                         "回去核对请求体：字段名照接口文档抄，一个字都别改")
    plain = _untag(raw, keep_br=True) if _is_html(raw) else raw
    plain = re.sub(r"\s*\n\s*", " / ", plain).strip()
    if plain:
        lines.append("服务器原话（去标签，截断）："
                     + plain[:400] + ("…" if len(plain) > 400 else ""))
    return "\n".join(lines)


# ------------------------------------------------ 一键修请求头

_GATE_ORDER = ("app_key", "app_secret", "method", "v")

_MISS_HINT = {
    "app_key": "app_key 还空着：调用方标识（一串 GUID）",
    "app_secret": "app_secret 还空着：跟 app_key 配对的那串密钥",
    "method": "method 还空着：接口名 / 路由标签，platformkpi 报表是 "
              "eoms.report.platformkpi",
    "v": "v 还空着：接口版本号，一般填 2",
}


def repair_headers(pairs, common=None):
    """把请求头修成网关要的四行 → (新的 pairs, 说明列表)。

    修三件事：
    · 参数名列里填的其实是值（GUID / 一长串密钥）→ 拆成 app_key + app_secret
    · 缺 app_key / app_secret / method / v → 用 common（上次跑通的四行）补
    · 其它头（Content-Type、Authorization…）原样留在后面，不动
    说明列表是给人看的整句，界面直接打进日志。
    """
    got, extra, notes = {}, [], []
    for p in _pairs(pairs, split=True):
        k = str(p["key"]).strip()
        v = "" if p.get("value") is None else str(p["value"])
        low = k.lower()
        if low in _GATE_ORDER:
            if not str(got.get(low) or "").strip():
                got[low] = v
            continue
        near = _near_gate(low)
        if near:
            # 拼错的名字（methodc / mehtod）：值是对的，改名字就行
            if not str(got.get(near) or "").strip():
                got[near] = v
                notes.append(f"「{_short(k, 20)}」拼错了，改成 {near}"
                             "（网关只认这个名字，多一个字母也调不到接口）")
            continue
        if not _looks_like_value(k):
            extra.append({"key": k, "value": v, "checked": True})
            continue
        # 到这儿：这一行的「参数名」其实是一串值
        if _GUID.match(k) and not str(got.get("app_key") or "").strip():
            got["app_key"] = k
            if v and not str(got.get("app_secret") or "").strip():
                got["app_secret"] = v
            notes.append(
                f"「{_short(k, 22)}」这行改成 app_key = {_short(k, 22)}、"
                f"app_secret = {_mask(v)}（原来参数名列填的是值）"
                if v else f"「{_short(k, 22)}」这行改成 app_key = {_short(k, 22)}")
            continue
        if v and not str(got.get("app_secret") or "").strip():
            got["app_secret"] = v
            notes.append(f"「{_short(k, 22)}」这行当成 app_secret = {_mask(v)}")
            continue
        extra.append({"key": k, "value": v, "checked": True})

    src = {}
    for p in _pairs(common or []):
        low = str(p["key"]).strip().lower()
        if low in _GATE_ORDER and not str(src.get(low) or "").strip():
            src[low] = "" if p.get("value") is None else str(p["value"])
    for k in _GATE_ORDER:
        if not str(got.get(k) or "").strip() and str(src.get(k) or "").strip():
            got[k] = src[k]
            shown = _mask(src[k]) if k == "app_secret" else _short(src[k], 30)
            notes.append(f"从上次跑通的那套参数里补了 {k} = {shown}")

    out = [{"key": k, "value": str(got.get(k) or ""), "checked": True}
           for k in _GATE_ORDER]
    out.extend(extra)
    for k in _GATE_ORDER:
        if not str(got.get(k) or "").strip():
            notes.append(_MISS_HINT.get(k, f"{k} 还空着"))
    return out, notes


def norm_items(items):
    """只保留填了地址的项；地址都没填的空行直接丢掉（不报错，方便边配边存）。"""
    return [norm_item(i) for i in (items or [])
            if isinstance(i, dict) and str(i.get("url") or "").strip()]


def norm_cfg(cfg):
    """抓取段整体归一。cfg 可以是整个任务配置，也可以只是 fetch 段。"""
    raw = cfg or {}
    if "fetch" in raw and isinstance(raw.get("fetch"), dict):
        raw = raw["fetch"]
    out = copy.deepcopy(DEFAULT_FETCH)
    if isinstance(raw, dict):
        out.update({k: v for k, v in raw.items() if v is not None})
    out["save_dir"] = str(out.get("save_dir") or "").strip()
    out["enabled"] = _truthy(out.get("enabled"))
    out["fail_task"] = _truthy(out.get("fail_task"), True)
    out["items"] = [norm_item(i) for i in (raw.get("items") or [])
                    if isinstance(i, dict)]
    return out


def _truthy(v, default=False):
    """布尔值在 json 里可能被存成 "false"/"0"/""，别直接 bool("false")。"""
    if v is None or v == "":
        return default
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return v != 0
    return str(v).strip().lower() not in ("0", "false", "no", "off", "关", "否")


# ------------------------------------------------------------------ 分页

PAGE_MODES = ("auto", "on", "off")
DEFAULT_PAGE_SIZE = 20
# 缺页时怎么办（见 defaults.DEFAULT_FETCH_ITEM["paging"]["on_incomplete"]）
MISSING_MODES = ("abort", "warn", "ignore")

# 抓取里的等待全部走这里，测试可以换成 no-op 免得干等
_sleep = time.sleep


def _norm_missing(v):
    """缺页策略归一：认中文/老写法，认不出来的按最安全的 abort。"""
    s = str(v or "").strip().lower()
    if s in ("warn", "warn_only", "提醒", "只提醒", "提示"):
        return "warn"
    if s in ("ignore", "off", "none", "不处理", "忽略", "日志", "只记日志"):
        return "ignore"
    return "abort"


def norm_paging(p):
    """分页设置归一。enabled 支持 auto/on/off，也兼容老的 true/false。"""
    out = copy.deepcopy(DEFAULT_FETCH_ITEM["paging"])
    if isinstance(p, dict):
        out.update({k: v for k, v in p.items() if v is not None})
    raw = out.get("enabled", "auto")
    if isinstance(raw, bool):
        mode = "on" if raw else "off"
    else:
        mode = str(raw or "auto").strip().lower()
        if mode in ("1", "true", "yes", "是", "开"):
            mode = "on"
        elif mode in ("0", "false", "no", "否", "关"):
            mode = "off"
        elif mode not in PAGE_MODES:
            mode = "auto"
    out["enabled"] = mode
    out["start_key"] = str(out.get("start_key") or "start").strip() or "start"
    out["limit_key"] = str(out.get("limit_key") or "limit").strip() or "limit"
    for k, d in (("size", 0), ("max_pages", 200),
                 ("start_from", 0), ("start_step", 0)):
        try:
            out[k] = int(out.get(k, d))
        except (TypeError, ValueError):
            out[k] = d
    out["size"] = max(0, out["size"])
    out["max_pages"] = max(1, out["max_pages"])
    # 页号式：start_from = 第一页的页号（≥1），start_step = 每页推进量（≥1
    # 才算页号式；0 = 老的行偏移式，start 从 0 起每页 += size）
    out["start_from"] = max(0, out["start_from"])
    out["start_step"] = max(0, out["start_step"])
    # 每页最多试几次：0/负数没意义（等于一次都不请求），夹到 1
    for k, d, lo, hi in (("page_retry", 3, 1, 9),
                         ("missing_retry", 2, 0, 5)):
        try:
            out[k] = int(str(out.get(k, d)).strip())
        except (TypeError, ValueError):
            out[k] = d
        out[k] = max(lo, min(hi, out[k]))
    out["on_incomplete"] = _norm_missing(out.get("on_incomplete"))
    return out



def page_plan(item, body=None):
    """这一项要不要翻页、每页多少、参数叫什么。界面和日志共用一套判断。"""
    item = norm_item(item)
    pg = item["paging"]
    body = body if isinstance(body, dict) else body_obj(item)
    has = pg["start_key"] in body and pg["limit_key"] in body
    base = {"on": False, "size": 0, "start_key": pg["start_key"],
            "limit_key": pg["limit_key"]}
    if pg["enabled"] == "off":
        return dict(base, why="分页关掉了")
    if pg["enabled"] == "auto" and not has:
        return dict(base, why=f"模板里没有 {pg['start_key']}/{pg['limit_key']}，"
                             "按「一次全取」处理")
    size = pg["size"]
    if not size:
        try:
            size = int(str(body.get(pg["limit_key"]) or "").strip())
        except (TypeError, ValueError):
            size = 0
    if size <= 0:
        size = DEFAULT_PAGE_SIZE
    sf, ss = pg.get("start_from") or 0, pg.get("start_step") or 0
    why = (f"按 {pg['start_key']}/{pg['limit_key']} 翻页，每页 {size} 条"
           + (f"（页号式：第 1 页 {pg['start_key']}={sf}，每页 +{ss}）"
              if ss else ""))
    return {"on": True, "size": size, "start_key": pg["start_key"],
            "limit_key": pg["limit_key"], "start_from": sf, "start_step": ss,
            "why": why}


def _num_like(old, n):
    """按模板里原来的类型发：原来 "0" 是字符串就发字符串，是数字就发数字。"""
    if isinstance(old, bool) or isinstance(old, (int, float)):
        return n
    return str(n)


def _sig(rows):
    """一页的内容指纹：用来发现「接口根本没理 start，还是那批数据」。"""
    try:
        return tuple(json.dumps(r, ensure_ascii=False, sort_keys=True)
                     for r in rows[:3])
    except (TypeError, ValueError):
        return ()


def _put_rows(payload, path, rows):
    """把拼好的行放回第一页 JSON 的 rows 位置（payload 是我们自己的，就地改）。"""
    parts = [p for p in str(path or "").split(".") if p]
    cur = payload
    for p in parts[:-1]:
        nxt = cur.get(p) if isinstance(cur, dict) else None
        if not isinstance(nxt, (dict, list)):
            return payload
        cur = nxt
    if isinstance(cur, dict) and parts:
        cur[parts[-1]] = rows
    return payload


def fetch_all(item, now=None, log=None, auto_max=True, stat=None):
    """请求（需要时翻页），返回 (payload, 页数, 说明)。

    为什么必须翻页：报表接口模板里就是 "limit":"20"，一次只给 20 条。
    只请求一次等于「拿 20 行去生成整月通报」，而成品看着完全正常 ——
    这种错最难发现，所以默认(auto)就该翻。

    停下来的条件（任一满足，都故意做成「宁可少翻也别死循环」）：
      · 这一页一行都没有
      · 这一页不满 size 条（最后一页）
      · 已经凑够接口报的 totalCount
      · 到了页数上限
      · 这一页内容和上一页一模一样（接口没理 start）
      · 连着 3 页失败（接口多半挂了，再翻也是白翻）

    稳一点的两个手段（都是被 5 万条的报表教出来的）：
      · 每页失败自动重试（paging.page_retry，默认连第一次共试 3 次）；
      · 整轮翻完之后，对「试满次数仍没取到」的页**再补抓几轮**
        （paging.missing_retry，默认 2 轮），补回来的页按原位置插回去。
        实测接口 500 多半是瞬时的，等几秒再来一次基本都能补上；
        补不上的才叫「真缺页」，交给上层按 on_incomplete 处理。

    **缺页绝不静默**（2026-11-01 用户提的问题）：以前某页试满 3 次就跳过，
    后面的页接着取，最后照样生成一张看着正常、其实少几千行的表 ——
    拿去算通报数字全是错的，而且只有翻日志才发现。
    现在统一在返回值第 3 项（note）里写「数据不完整：…」，
    并把完整度放进 stat（可选出参），由 run_item 决定拒收还是照常生成。

    接口报的 totalCount 超出 页数上限×每页条数 时自动抬高上限
    （硬顶 5000 页），不然后面几万条永远取不到。试抓(auto_max=False)
    不抬，免得为了看个预览翻两千页。

    stat 是可选出参（传一个 dict 进来就会被填）：
      pages/rows/total/stop/missing(页号从 1 数)/repaired/complete/reason
    老调用方只关心前三个返回值，不受影响。
    """
    item = norm_item(item)
    body = body_obj(item, now)
    # 「只有 @@ 后缀」的坏字段：默认置空（= 多数报表的「这项不筛」）。
    # 只有**接口直接 500**（置空都不接受、字段必须在）时才改成「把字段删掉」
    # 再试 —— 删字段意味着对该条件彻底不筛，可能拉回全量数据，所以绝不能
    # 在「返回 0 行」时自动这么做（0 行就是没数据，见下面 empty 分支）。
    bad = _suffix_only(body_raw(item, now))
    alt_tried = False

    def _alt_body():
        return body_obj(item, now, blank=False)

    plan = page_plan(item, body)
    if not plan["on"]:
        try:
            res = request_once(item, now, body=body)
        except FetchError:
            if not bad:
                raise
            body = _alt_body()        # 要求字段必须在的报表：删了会 500，那就留着
            res = request_once(item, now, body=body)
        if stat is not None:
            # 一次全取：完整与否没有「页」可判断，只能是「接口给多少算多少」
            stat.update({"pages": 1, "rows": None, "total": None,
                         "stop": "single", "missing": [], "repaired": 0,
                         "complete": True, "reason": "", "size": 0})
        return res["payload"], 1, plan["why"]

    pg = item["paging"]
    size, skey, lkey = plan["size"], plan["start_key"], plan["limit_key"]
    tries = max(1, int(pg.get("page_retry") or 1))
    rounds = max(0, int(pg.get("missing_retry") or 0))
    chunks = {}               # 页序号 → 这一页的行（按位置存，缺的页留空）
    first, total, used = None, None, None
    prev_sig, stop = None, ""
    # 页号式（start_step≥1）：start 从 start_from（页号）起、每页 += start_step；
    # 行偏移式（默认）：start 从 0 起、每页 += size —— 老行为原样保留
    step = int(pg.get("start_step") or 0) or size
    start = int(pg.get("start_from") or 0)
    cap, raised = pg["max_pages"], False
    fail_streak, tried, n_rows = 0, 0, 0
    missing = []              # 试满次数仍没取到的页序号（从 0 数）
    t0 = time.time()

    i = 0
    while i < cap:
        b = dict(body)
        b[skey] = _num_like(body.get(skey), start)
        b[lkey] = _num_like(body.get(lkey), size)
        res = None
        for attempt in range(tries):
            try:
                res = request_once(item, now, body=b)
                break
            except FetchError:
                if i == 0:
                    if bad and not alt_tried:
                        # 置空后第一页就 500（少数报表要求这个字段必须在）→
                        # 换「删字段」那版 body 再试一次
                        alt_tried = True
                        body = _alt_body()
                        b = dict(body)
                        b[skey] = _num_like(body.get(skey), start)
                        b[lkey] = _num_like(body.get(lkey), size)
                        continue
                    raise          # 第一页就失败：没有「先用已有的」可言
                if attempt < tries - 1:
                    _sleep(1 + attempt)
        tried += 1
        if res is None:
            missing.append(i)
            fail_streak += 1
            if log:
                log(f"  第 {i + 1} 页试了 {tries} 次仍失败，先记下来"
                    + ("（已经连着 3 页失败，后面的页不再试，等会儿一起补抓）"
                       if fail_streak >= 3 else "，先把后面的页取完"))
            if fail_streak >= 3:
                stop = "error"
                break
            start += step
            i += 1
            continue
        fail_streak = 0

        payload = res["payload"]
        info = {}
        _, _cols, rows = json_report.parse(payload, item["table"], info)
        used = info.get("rows_path_used") or used or item["table"]["rows_path"]
        if first is None:
            first = payload
            total = json_report.total_count(payload, item["table"])
            if auto_max and total and cap * size < total:
                need = (total + size - 1) // size
                cap = min(max(cap, need + 20), 5000)
                raised = cap > pg["max_pages"]
                if raised and log:
                    log(f"  接口说共 {total} 条，页数上限 {pg['max_pages']} "
                        f"页不够，自动抬到 {cap} 页")

        if not rows:
            stop = "empty"
            if i == 0 and bad and log:
                # 注意：这里**不**去「删字段再来一次」。删掉字段 = 对该条件彻底
                # 不筛，会把全量历史数据拉回来，看着有数据、其实不是这个时间段
                # 的 —— 比报「没数据」危险得多（2026-11-01 教训）。0 行就是没数据。
                log("  接口一条都没给（0 行）：" + "、".join(bad) +
                    " 这几个字段已被置空当「不筛」，所以不是字段写错；"
                    "多半是这个时间范围本来就没数据。今天如果是月头、"
                    "要看的是上月报表，把抓取项的「月初按上月算」勾上，"
                    "需要的话把「上月口径截止」改到几号")
            break
        sig = _sig(rows)
        if sig and sig == prev_sig:
            stop = "same"
            if log:
                log(f"  第 {i + 1} 页和上一页一样，接口没按 {skey} 翻页，停止")
            break
        prev_sig = sig

        chunks[i] = json_report.rows_at(payload, used) or []
        n_rows += len(chunks[i])
        if log and len(chunks) % 20 == 0:
            # 几万条要翻几千页、跑上几十分钟：不报进度用户只能干等着猜挂没挂
            log(f"  进度：第 {i + 1} 页 / 已取 {n_rows}"
                + (f"/{total}" if total else "")
                + f" 条（{time.time() - t0:.0f} 秒）")
        if len(rows) < size:
            stop = "short"
            break
        if total and n_rows >= total:
            stop = "total"
            break
        start += step
        i += 1
    else:
        stop = "max"
    if i >= cap and stop == "":
        stop = "max"

    if first is None:                     # 第一页就抛了
        raise FetchError("翻页请求一次都没成功")

    # ---- 缺页补抓：整轮翻完再回头收拾没取到的那几页
    # 为什么不「就地卡住重试」：某一页一直失败时，越往后翻越慢是常态，
    # 先把手头能拿的全拿下来，最后集中补几轮，成功率更高、也不会漏页。
    repaired = 0
    if missing and rounds:
        left = list(missing)
        for rnd in range(rounds):
            if not left:
                break
            _sleep(min(3 * (rnd + 1), 8))
            if log:
                log(f"  有 {len(left)} 页没取到，补抓第 {rnd + 1}/{rounds} 轮"
                    f"（第 {'、'.join(str(x + 1) for x in left[:8])}"
                    f"{' 等' if len(left) > 8 else ''} 页）")
            still, got_n = [], 0
            for idx in left:
                b = dict(body)
                # 页号式（start_step≥1）：第 idx 页 = start_from + idx*step；
                # 行偏移式（默认 step=size, start_from=0）就是老的 idx*size
                b[skey] = _num_like(body.get(skey),
                                    int(pg.get("start_from") or 0)
                                    + idx * step)
                b[lkey] = _num_like(body.get(lkey), size)
                okp = None
                for attempt in range(tries):
                    try:
                        okp = request_once(item, now, body=b)["payload"]
                        break
                    except FetchError:
                        if attempt < tries - 1:
                            _sleep(1 + attempt)
                if okp is None:
                    still.append(idx)
                    continue
                info = {}
                _, _c, rows = json_report.parse(okp, item["table"], info)
                if not rows:
                    still.append(idx)
                    continue
                used = info.get("rows_path_used") or used or item["table"]["rows_path"]
                chunks[idx] = json_report.rows_at(okp, used) or []
                n_rows += len(chunks[idx])
                got_n += 1
            repaired += got_n
            if log and got_n:
                log(f"  补回 {got_n} 页")
            if still and len(still) == len(left):
                # 整轮一页都没救回来：接口还在挂，再等也是白等
                if log:
                    log("  这一轮一页都没补回来，接口多半还没缓过来，不再等")
                left = still
                break
            left = still
        missing = left

    rows_all = []
    for idx in sorted(chunks):
        rows_all.extend(chunks[idx])
    if len(chunks) > 1 or n_rows > size:
        _put_rows(first, used, rows_all)

    need = ((total + size - 1) // size) if (total and size) else 0
    hint = (f"（每页 {size} 条要翻 {need} 页；接口认大的 limit 的话，"
            f"把分页里的「每页」改到 500 能快十倍以上）") if need > 50 else ""

    # ---- 完整度：缺页 / 提前停 / 顶到上限 / 接口不认翻页，都算「这份数据不全」
    short = bool(total) and n_rows < total
    why = []
    if missing:
        show = "、".join(str(x + 1) for x in missing[:8])
        if len(missing) > 8:
            show += "…"
        why.append(f"第 {show} 页共 {len(missing)} 页试满 {tries} 次"
                   + (f"、补抓 {rounds} 轮" if rounds else "")
                   + "都没取到")
    if stop == "max":
        why.append(f"翻到上限 {cap} 页就停了"
                   + ("，后面还有没取的页" if short else "，后面还有没有不知道"))
    if stop == "same":
        why.append(f"接口没按 {skey} 翻页（第 2 页和第 1 页一样），只拿到第 1 页")
    if stop == "error" and not missing:
        why.append("连着几页都请求失败，后面的页没取")
    if short:
        why.append(f"接口说共 {total} 条，只取到 {n_rows} 条"
                   f"（差 {total - n_rows} 条）")
    complete = not why

    note = ""
    if why:
        note = "⚠ 数据不完整：" + "；".join(why) + (" " + hint if hint else "")
    if alt_tried and rows_all and bad:
        add = ("、" + "、".join(bad) +
               " 这次是「删掉字段」发的（置空会被接口筛成 0 行）")
        note = (note + add) if note else add.lstrip("、")
    if stat is not None:
        stat.update({"pages": tried, "rows": n_rows, "total": total,
                     "stop": stop, "missing": [x + 1 for x in missing],
                     "repaired": repaired, "complete": complete,
                     "reason": "；".join(why), "size": size})
    return first, tried, note



# ------------------------------------------------------- 可变字段（UI 里改，运行拼 JSON）

VAR_MODES = ("text", "time", "option")


def norm_vars(lst):
    """可变字段归一：[{key, mode, value, options}]。

    mode 只决定界面上给什么控件（输入框 / 时间预设下拉 / 选项下拉）；
    真正发出去的都是 value，所以手改配置也能用。
    """
    out = []
    for v in (lst or []):
        if not isinstance(v, dict):
            continue
        k = str(v.get("key") or "").strip()
        if not k:
            continue
        mode = str(v.get("mode") or "text").strip().lower()
        if mode not in VAR_MODES:
            mode = "text"
        opts = v.get("options")
        if isinstance(opts, str):
            opts = re.split(r"[|,，\n]", opts)
        opts = [str(x).strip() for x in (opts or []) if str(x).strip()]
        val = v.get("value")
        out.append({"key": k, "mode": mode,
                    "value": "" if val is None else str(val),
                    "options": opts})
    return out


def _cast(new, old):
    """按字段原来是什么类型来转：原来是数字就发数字，本来是字符串就别乱转。

    EOMS 这类接口对类型敏感（"reportid": "2" 和 2 可能一个通一个不通），
    所以以「模板里的原值」为准，用户填的只是内容。
    """
    s = "" if new is None else str(new).strip()
    if isinstance(old, bool):
        return s.lower() in ("1", "true", "yes", "on", "是", "开")
    if isinstance(old, (int, float)):
        try:
            if re.fullmatch(r"-?\d+", s):
                return int(s)
            return float(s)
        except (TypeError, ValueError):
            return new
    return new


def set_path(obj, path, value):
    """按 `a.b.c` 写进嵌套 dict（原对象是浅拷过的，不会改到调用方那份）。"""
    parts = [p for p in str(path or "").split(".") if p]
    if not parts:
        return obj
    cur = obj
    for p in parts[:-1]:
        nxt = cur.get(p)
        if isinstance(nxt, dict):
            nxt = dict(nxt)
        else:
            nxt = {}
        cur[p] = nxt
        cur = nxt
    cur[parts[-1]] = value
    return obj


def get_path(obj, path):
    cur = obj
    for p in [x for x in str(path or "").split(".") if x]:
        if not isinstance(cur, dict):
            return None
        cur = cur.get(p)
    return cur


def apply_vars(body, vars_, now=None, month_prev=False, today_prev=False,
               rollover_day=1):
    """把「可变字段」盖到 body 上，返回新的 dict（改完就是这次要发的）。

    时间字段在**这一刻**才算：{{本月首日}} → 2026-10-01，
    所以同一份模板每天/每月跑出来的范围都是对的。
    month_prev / today_prev：抓取项上的两个「月初」开关（见 fetch_vars.resolve）；
    rollover_day：上月口径用到每月几号（含），1 = 只在 1 号。
    """
    out = dict(body) if isinstance(body, dict) else {}
    for v in norm_vars(vars_):
        old = get_path(out, v["key"])
        out = set_path(out, v["key"],
                       _cast(fetch_vars.expand(v["value"], now,
                                               month_prev=month_prev,
                                               today_prev=today_prev,
                                               rollover_day=rollover_day),
                             old))
    return out


def _is_time_key(k):
    k = str(k or "").lower()
    if "time" in k or "date" in k:
        return True
    if k.startswith(("begin", "start", "from", "min", "max")):
        return True
    return k.endswith(("begin", "end", "start", "stop", "from", "to", "day",
                       "month", "year"))


def _is_opt_key(k):
    k = str(k or "").lower()
    return k in ("status", "state", "type", "reportid", "kpi", "scope", "flag",
                 "category", "class", "kind", "level", "stage", "step") \
        or k.endswith(("status", "state", "type", "flag", "reportid"))


def _time_guess(s):
    """模板里写死的时间值 → 该用哪个占位符。

    用户给的模板大多长这样，得按「形状」猜，别一律换成 {{今日}}
    （否则 00:00:00 会被丢掉，接口要 datetime 的直接报参数错）：

        2026-10-01 00:00:00 → {{本月首日}} 00:00:00
        2026-10-31 23:59:59 → {{本月末日}} 23:59:59
        2026-10-15 08:30:00 → {{今日}} 08:30:00

    EOMS 那种区间串单独处理，整串只换结尾（见 fetch_vars.eoms_retime）：

        2025-09-01 00:00~~2026-10-29 00:00@@ @//minute/
        → 2025-09-01 00:00~~{{现在:%Y-%m-%d %H:%M}}@@ @//minute/

    开始时间故意留着不动 —— 它通常是「从有数据那天起」，改成 {{本月首日}}
    等于把历史数据砍掉，那不是用户要的。
    """
    if fetch_vars.eoms_split(s):
        return fetch_vars.eoms_retime(s, "now")
    m = re.search(r"\d{4}[-/](\d{1,2})[-/](\d{1,2})", s)
    if not m:
        return "{{今日}}"
    day = int(m.group(2))
    t = re.search(r"(\d{1,2}):(\d{2})(?::(\d{2}))?", s)
    hms = ("%02d:%02d:%02d" % (int(t.group(1)), int(t.group(2)),
                               int(t.group(3) or 0))) if t else ""
    if day == 1:
        base = "{{本月首日}}"
    elif day >= 28:
        base = "{{本月末日}}"
    else:
        base = "{{今日}}"
    return (base + " " + hms).strip() if hms else base


def guess_vars(body):
    """从请求体里猜「哪些字段是要经常改的」，给「从请求体提取字段」按钮用。

    只挑有把握的：带时间名字的、值里写了占位符的、像状态/报表编号的。
    app_key / method / v 这种一次配死的字段不往里塞，免得列表长得没法看。
    """
    out = []
    if not isinstance(body, dict):
        return out
    for k, v in body.items():
        s = "" if v is None else str(v)
        if isinstance(v, (dict, list)):
            continue
        if "{{" in s and "}}" in s:
            out.append({"key": k, "mode": "time" if _is_time_key(k) else "text",
                        "value": s, "options": []})
        elif _is_time_key(k) and re.search(r"\d{4}[-/]\d{1,2}", s):
            out.append({"key": k, "mode": "time", "value": _time_guess(s),
                        "options": []})
        elif _is_opt_key(k):
            out.append({"key": k, "mode": "option", "value": s,
                        "options": [s] if s else []})
    return out


def active_items(cfg):
    """真正要跑的项：抓取开着 + 这一项勾了启用 + 有地址。"""
    c = norm_cfg(cfg)
    if not c["enabled"]:
        return []
    return [i for i in c["items"] if i["enabled"] and i["url"]]


# ------------------------------------------------------------------ 组装请求

def body_raw(item, now=None):
    """按配置拼出来的 body（**没做自检纠正**，自检要拿它来判断）。

    body 原文优先：用户在「高级」里直接写了完整 JSON 就以它为准；
    没写就用参数表格拼出来。最后再被「可变字段」盖一遍 ——
    模板不动，时间/选项这类每次要改的东西在界面上配。
    month_rollover（月初「本月」按上月算）、today_rollover（月初「今日」
    按上月最后一天算）在这一路生效；rollover_day 决定这个口径用到每月几号。
    """
    item = norm_item(item)
    mp = bool(item.get("month_rollover"))
    tp = bool(item.get("today_rollover"))
    rd = _rollover_day(item)
    raw = (item.get("body") or "").strip()
    obj = {}
    if raw:
        got = json_report.load(_with_vars(raw, now, mp, tp, rd))
        if isinstance(got, dict) and got:
            obj = got
    if not obj:
        obj = {p["key"]: _with_vars(p.get("value", ""), now, mp, tp, rd)
               for p in item["params"]}
    return apply_vars(obj, item.get("vars"), now, month_prev=mp,
                      today_prev=tp, rollover_day=rd)


def _suffix_only(obj, path=""):
    """哪些参数的「值」只有 @@ 后缀、没有「开始~~结束」区间 → [字段路径]。

    EOMS 的时间参数是一整串带语法的东西：
        2026-10-01 00:00~~2026-10-31 00:00@@ @//minute/
    服务端拿它按 ~~ 切成两段再分别取。只写后半截（"@@ @//minute/"）时
    只能切出一段，那边 `split[1]` 直接 **ArrayIndexOutOfBoundsException**
    —— 表现就是 HTTP 500 + 一张 Tomcat 错误页，一个字的提示都没有。
    这就是 2026-10-31 那次 500 的真凶（end_time / send_time 两个字段）。
    """
    out = []
    if isinstance(obj, dict):
        for k, v in obj.items():
            out.extend(_suffix_only(v, ("%s.%s" % (path, k)) if path else str(k)))
    elif isinstance(obj, str):
        if "@@" in obj and not fetch_vars.eoms_split(obj):
            out.append(path or "（没有名字的字段）")
    return out


# 「粒度」和「精度」对不上的自动纠正（2026-11-02「当月全量」取不到数据）：
# 后缀 @@@MINUTE（老写法 @@ @//minute/）= 接口按「分钟」解析起止时间，
# 「2026-10-01 00:00:00」里多出来的「:00」秒它不认 → 服务端解析失败，
# 回一个错误结构（title + 两个字的 data、没有数组），一行都取不到。
# {{区间起}}/{{区间止}} 默认精确到秒，配上 MINUTE 后缀就踩中这个坑。
_EOMS_MINUTE = re.compile(r"minute", re.I)
_HAS_SEC = re.compile(r"\d{1,2}:\d{2}:\d{2}")
_SEC_TRIM = re.compile(r"(\d{1,2}:\d{2}):\d{2}")


def _trim_eoms_granularity(obj, path=""):
    """区间串的后缀声明「分钟」粒度、起止时间却写到秒 → 去掉秒。

    只动后缀里带 minute 的区间串（@@@MINUTE / @@ @//minute/ 都算），
    其它粒度（不带后缀、到秒的报表）一个字都不碰。
    返回 (新obj, [被改过的字段路径])。
    """
    if isinstance(obj, dict):
        out, touched = {}, []
        for k, v in obj.items():
            nv, t = _trim_eoms_granularity(
                v, ("%s.%s" % (path, k)) if path else str(k))
            out[k] = nv
            touched.extend(t)
        return out, touched
    if isinstance(obj, list):
        out, touched = [], []
        for i, v in enumerate(obj):
            nv, t = _trim_eoms_granularity(
                v, ("%s.%d" % (path, i)) if path else str(i))
            out.append(nv)
            touched.extend(t)
        return out, touched
    if isinstance(obj, str):
        p = fetch_vars.eoms_split(obj)
        if (p and _EOMS_MINUTE.search(p["tail"] or "")
                and (_HAS_SEC.search(p["start"] or "")
                     or _HAS_SEC.search(p["end"] or ""))):
            a = _SEC_TRIM.sub(r"\1", p["start"])
            b = _SEC_TRIM.sub(r"\1", p["end"])
            return "%s~~%s%s" % (a, b, p["tail"]), [path or "（没有名字的字段）"]
    return obj, []


def body_obj(item, now=None, blank=True):
    """本次真正要发送的 body（dict）：在 body_raw 的基础上做两层自动纠正：

    1. 「分钟粒度却写到秒」的区间串 → 去掉秒（见 _trim_eoms_granularity）；
    2. 「只有 @@ 后缀」的坏值 → ``blank=True``（默认）清成空串（EOMS 多数
       报表把它当「这项不筛」）；``blank=False`` 把字段**整个删掉**。

    为什么留删字段那档：极少数报表要求这个字段**必须存在**，置成空串它会
    直接报参数非法（HTTP 500）。这种才需要改发「删字段」那版。

    但「删字段」= 对该条件彻底不筛，会把全量数据拉回来 —— 只有在接口明确
    500（置空被拒）时才用，返回 0 行时**不能**用（见 fetch_all 的 empty 分支，
    2026-11-01 那次「当月全量」0 行其实是当天没数据，不是参数被拒）。
    """
    obj = body_raw(item, now)
    obj, _trim = _trim_eoms_granularity(obj)
    for k in _suffix_only(obj):
        if blank:
            set_path(obj, k, "")
        else:
            drop_path(obj, k)
    return obj


def drop_path(obj, path):
    """按 `a.b.c` 删掉嵌套 dict 里的键（不存在的就算了）。"""
    parts = [p for p in str(path or "").split(".") if p]
    if not parts or not isinstance(obj, dict):
        return obj
    cur = obj
    for p in parts[:-1]:
        nxt = cur.get(p) if isinstance(cur, dict) else None
        if not isinstance(nxt, dict):
            return obj
        cur = nxt
    if isinstance(cur, dict):
        cur.pop(parts[-1], None)
    return obj


def check_body(item, now=None):
    """请求体自检 → (要发的 body, 问题列表)。问题列表是给人看的整句。"""
    raw = body_raw(item, now)
    fixed, trimmed = _trim_eoms_granularity(raw)
    bad = _suffix_only(fixed)
    notes = []
    if trimmed:
        sample = get_path(raw, trimmed[0])
        notes.append(
            "请求体里的 %s 粒度是分钟（后缀带 MINUTE），但起止时间写到了秒 "
            "—— 接口按分钟解析，带秒多半被拒（回错误结构、一行都取不到）。"
            "已自动去掉秒再发：%s → %s；配置里也可以直接写 "
            "{{区间起:%%Y-%%m-%%d %%H:%%M}}~~{{区间止:%%Y-%%m-%%d %%H:%%M}} "
            "后缀原样"
            % ("、".join(trimmed), sample, get_path(fixed, trimmed[0])))
    if bad:
        sample = ""
        for k in bad:
            v = get_path(raw, k)
            sample = "" if v is None else str(v)
            break
        notes.append(
            "请求体里的 %s 只有「%s」这种后缀、没有「开始~~结束」那段 —— "
            "服务端按 ~~ 切两段时只切出一段，直接数组越界（HTTP 500 就是这么"
            "来的）。本次已按「不筛这一项」发（置空）；要真筛就写成 "
            "2026-10-01 00:00~~2026-10-31 00:00@@ @//minute/ 这种完整区间"
            % ("、".join(bad), sample or "@@ …"))
    return body_obj(item, now), notes


def headers_obj(item, now=None):
    """本次要发的请求头。Content-Length / Host 这类照抄必错的直接不发（见 _TRANSPORT）。"""
    item = norm_item(item)
    out = {}
    for p in item["headers"]:
        if str(p["key"]).strip().lower() in _TRANSPORT:
            continue
        out[p["key"]] = _with_vars(p.get("value", ""), now)
    return out


def _with_vars(value, now, month_prev=False, today_prev=False,
               rollover_day=1):
    if isinstance(value, str):
        return fetch_vars.expand(value, now, month_prev=month_prev,
                                 today_prev=today_prev,
                                 rollover_day=rollover_day)
    return value


def _rollover_day(item):
    """上月口径截止几号（含）。脏值一律回落到 1（= 只在 1 号，老行为）。"""
    try:
        return max(1, int((item or {}).get("rollover_day") or 1))
    except (TypeError, ValueError):
        return 1


def preview(item, now=None):
    """给日志/界面看的：本次到底会发什么（占位符已换成真值）。"""
    item = norm_item(item)
    body, bnotes = check_body(item, now)
    heads, hnotes = check_headers(item, now)
    lines = [f"{item['method']} {item['url']}",
             f"方式: {'表单' if item['body_mode'] == 'form' else 'JSON body'}",
             f"请求头: {json.dumps(heads, ensure_ascii=False)}"]
    if item.get("resp_mode") == "file":
        lines.append(f"响应处理: 文件下载（不翻页、不解析；存成 {out_name(item, now)}，"
                     f"扩展名按回来的真实类型）")
    else:
        lines.append("响应处理: 接口数据（JSON）")
    site = str(item.get("site_session") or "").strip()
    if site:
        lines.append(f"站点会话: {site}（发请求前自动带登录 Cookie，掉线自动续票）")
    for n in hnotes + bnotes:
        lines.append("⚠ " + n)
    try:
        lines.append("分页: " + page_plan(item, body)["why"])
    except Exception:
        pass
    pg = item["paging"]
    lines.append("缺页: 每页最多试 %d 次，翻完再补抓 %d 轮，仍缺则%s" % (
        int(pg.get("page_retry") or 1), int(pg.get("missing_retry") or 0),
        {"abort": "拒收（不出这张表）", "warn": "照常生成但提醒"}
        .get(str(pg.get("on_incomplete") or "abort"), "只记日志")))
    try:
        txt = json.dumps(body, ensure_ascii=False, indent=2)
    except TypeError:
        txt = str(body)
    lines.append("请求体: " + txt)
    return "\n".join(lines)


# ------------------------------------------------------------------ 发请求

def request_once(item, now=None, timeout=None, body=None, headers=None,
                 _retried=False, raw_mode=False, allow_json=False):
    """发一次请求，返回 dict：{'payload':..., 'text':..., 'status':...}

    body / headers 传了就用传进来的（翻页时要改 start），
    不传就按配置现算（占位符在这一刻展开）。
    失败抛 FetchError（消息里带 URL / 状态码 / 超时，方便事后排查）。

    ``raw_mode=True``：把响应当**文件**收（不解析 JSON），返回里多带
    ``raw``（bytes）和 ``headers``。网页「导出」那种接口用这个 ——
    它回的是一整个 xlsx/zip，硬按 JSON 解析只会报「不是 JSON」。

    站点会话（item["site_session"]）：填了站点地址就先取登录好的 Cookie
    挂到请求头上。返回的是登录页 HTML（会话被踢）时自动用大票根续一次
    票重试，续不上（大票根也过期）报错让人去「站点登录」重新登 —— 只
    重试一次，_retried 防止死循环。
    """
    item = norm_item(item)
    if requests is None:
        raise FetchError("缺少 requests 库，没法发请求")
    url = str(item["url"] or "").strip()
    if not url:
        raise FetchError("没有配置接口地址")
    if not url.lower().startswith(("http://", "https://")):
        url = "http://" + url
    to = int(timeout or item["timeout"] or 180)
    headers = headers if isinstance(headers, dict) else headers_obj(item, now)
    body = body if isinstance(body, dict) else body_obj(item, now)
    site = str(item.get("site_session") or "").strip()
    if site:
        # 请求头里配的 Referer 通常就是报表调用页；续票先打开它，才能拿到
        # /hbtm-report/ 这类应用自己的 JSESSIONID（CAS 的 /portal/ 票不能替代）。
        page_url = ""
        for k, v in (headers or {}).items():
            if str(k).lower() == "referer":
                page_url = str(v or "").strip()
                break
        try:
            # 建应用会话的每一步都要拿目标接口验一次：报表系统的 JSP 调用页
            # 在未认证时也返回 200（框架页），只看状态码会误判成功，然后
            # CAS 换票那步就永远轮不到执行。
            def _probe(sess):
                # 探针用 sess 自带的 jar；手写的 Cookie 头会盖掉它，得先摘掉。
                ph = {k: v for k, v in (headers or {}).items()
                      if str(k).lower() != "cookie"}
                pt = max(10, min(to, 60))       # 探针别跟着 180 秒一起干等
                try:
                    if item["method"] == "GET":
                        r = sess.get(url, params=body, headers=ph, timeout=pt)
                    elif item["body_mode"] == "form":
                        r = sess.post(url, data=body, headers=ph, timeout=pt)
                    else:
                        r = sess.post(url, json=body, headers=ph, timeout=pt)
                except Exception:
                    return True          # 探针自己失败别拦，交给正式请求报错
                if int(getattr(r, "status_code", 0) or 0) != 200:
                    return True          # 业务报错（4xx/5xx）不是会话问题
                txt = r.text or ""
                if _is_html(txt):
                    return False
                p = json_report.load(txt)
                return not (isinstance(p, dict) and _json_session_expired(p))
            kw = {"force_renew": _retried, "verify": _probe}
            if page_url:
                kw["page_url"] = page_url
            cookie_hdr = site_login.cookie_header_for(url, **kw)
        except site_login.SiteLoginError as e:
            raise FetchError(str(e))
        if not cookie_hdr:
            raise FetchError(
                f"站点会话没有生效：{url} 没有已登录的同站点会话。"
                f"请打开软件「站点登录」登录 {site} 后，再保存任务重试")
        # 会话优先：抓取项里手写的 Cookie 头会被盖掉（正常不会同时配）
        headers = dict(headers or {})
        headers["Cookie"] = cookie_hdr
    try:
        if item["method"] == "GET":
            resp = requests.get(url, params=body, headers=headers, timeout=to)
        elif item["body_mode"] == "form":
            resp = requests.post(url, data=body, headers=headers, timeout=to)
        else:
            resp = requests.post(url, json=body, headers=headers, timeout=to)
    except Exception as e:
        raise FetchError(f"请求发不出去：{e}（地址 {url}，超时 {to} 秒）")
    text = resp.text or ""
    if resp.status_code != 200:
        raise FetchError(http_fail_text(resp.status_code, text, item),
                         text=text, status=resp.status_code)
    if raw_mode:
        return _raw_result(item, resp, site=site, _retried=_retried, now=now,
                           to=to, body=body, headers=headers,
                           allow_json=allow_json)
    payload = json_report.load(text)
    if not payload:
        if _is_html(text) and site and not _retried:
            # 会话被踢（服务端把它 302 回登录页，抓回来的是 HTML）：
            # 带大票根续票后原参数重试一次
            return request_once(item, now=now, timeout=to, body=body,
                                headers=headers, _retried=True)
        if _is_html(text):
            raise FetchError(http_fail_text(resp.status_code, text, item),
                             text=text, status=resp.status_code)
        raise FetchError(f"返回的内容不是 JSON。开头 300 字：{text[:300]}",
                         text=text, status=resp.status_code)
    # 不少内网报表不用 302，而是 HTTP 200 + {"msg":"登录失效"}。这也必须
    # 续票重试，否则一路解析到「没有数据行」，把会话问题误报成参数问题。
    if site and not _retried and _json_session_expired(payload):
        return request_once(item, now=now, timeout=to, body=body,
                            headers=headers, _retried=True)
    return {"payload": payload, "text": text, "status": resp.status_code}


def _raw_result(item, resp, site="", _retried=False, now=None, to=None,
                body=None, headers=None, allow_json=False):
    """``raw_mode`` 的收尾：网页/会话失效要续票重试，其余原样交回 bytes。"""
    raw = resp.content or b""
    low = raw[:600].lower()
    if b"<html" in low or b"<!doctype" in low or b"<body" in low:
        if site and not _retried:
            return request_once(item, now=now, timeout=to, body=body,
                                headers=headers, _retried=True, raw_mode=True)
        raise FetchError(
            "导出接口回的是网页，不是文件 —— 十有八九是登录会话过期了"
            "（服务端把你 302 回登录页）。\n"
            "→ 去「⑩ 站点登录」重新登录一次，再点「试抓一次」",
            text=raw[:2000].decode("utf-8", "replace"),
            status=resp.status_code)
    head = raw.lstrip()[:1]
    if head in (b"{", b"["):
        try:
            payload = json.loads(raw.decode("utf-8", "replace"))
        except Exception:
            payload = None
        if isinstance(payload, dict):
            if site and not _retried and _json_session_expired(payload):
                return request_once(item, now=now, timeout=to, body=body,
                                    headers=headers, _retried=True,
                                    raw_mode=True)
            if allow_json:
                # judge 预热请求本来就回 JSON（{"code":"0","msg":"开始下载"}），
                # 这里不能当「不是文件」报错
                return {"payload": payload, "text": "", "status": resp.status_code,
                        "raw": raw, "headers": dict(getattr(resp, "headers", {}) or {})}
            msg = str(payload.get("msg") or payload.get("message")
                      or "").strip()
            txt = json.dumps(payload, ensure_ascii=False)
            raise FetchError(
                "这个地址回的是 JSON 数据，不是文件"
                + (f"（接口说：{msg}）" if msg else "") + "。\n"
                "→ 它还是「查数据」的那个接口。在网页上点一次「导出」，"
                "F12「网络」面板里找那条真正下载文件的请求（名字里常带 "
                "download / export / toExcel），把它的地址和参数抄到这一项。\n"
                f"响应开头：{txt[:300]}", text=txt,
                status=resp.status_code)
    return {"payload": None, "text": "", "status": resp.status_code,
            "raw": raw, "headers": dict(getattr(resp, "headers", {}) or {})}


def _json_session_expired(payload):
    """接口是否用 JSON 明说会话失效（与 EOMS 的 token 校验错误区分开）。"""
    if not isinstance(payload, dict):
        return False
    msg = str(payload.get("msg") or payload.get("message") or "").strip()
    if not msg:
        return False
    return any(w in msg for w in
               ("登录失效", "请重新登录", "未登录", "会话过期", "session expired",
                "not logged in", "invalid session"))


# ---------------------------------------------- 换发法再试（5xx 专用）
#
# 500 是「服务端自己抛异常」。最典型的成因是它拿不到参数（空指针），而
# 「拿不到参数」有一半是**发法**问题：JSON body 和表单在服务端走两条解析
# 路径，用错那条，取到的全是 null。这种错从响应里一点线索都没有，
# 只能真的换一种发法试 —— 几秒钟的事，比让用户去猜「表单还是 JSON」便宜。
#
# 只在**试抓**时做：命中了就把结论写回配置，定时任务照配置跑，不会偷偷换。
_ALT_MODES = (("form", "POST"), ("json", "GET"), ("form", "GET"))


def try_other_modes(item, now=None, log=None):
    """换几种发法（表单/GET）各试一次 → (命中的 {body_mode, method}, 试过的话)。"""
    item = norm_item(item)
    tried = []
    for mode, method in _ALT_MODES:
        if mode == item["body_mode"] and method == item["method"]:
            continue
        alt = dict(item)
        alt["body_mode"], alt["method"] = mode, method
        tag = "%s+%s" % (method, "表单" if mode == "form" else "JSON")
        try:
            request_once(alt, now)
        except FetchError as e:
            st = getattr(e, "status", None)
            tried.append("%s → %s" % (tag, st if st else "发不出去"))
            if log:
                log(f"  换 {tag} 也是 {st or '不通'}")
            continue
        tried.append("%s → 通了" % tag)
        if log:
            log(f"  ✔ 换 {tag} 就通了（原来的发法服务端不认）")
        return {"body_mode": mode, "method": method}, tried
    return None, tried


def fetch_auto(item, now=None, log=None, auto_max=True, stat=None):
    """请求（必要时翻页）；5xx 时自动换发法再试一遍。

    返回 (payload, 页数, 说明, 命中的发法)。没换发法时第 4 项是 {}。
    stat 见 fetch_all（可选出参，装完整度）。

    试抓传 auto_max=False：预览只需要知道「通不通、长什么样」，
    不值得为 5 万条翻 2500 页（见 fetch_all）。
    """
    item = norm_item(item)
    try:
        payload, pages, note = fetch_all(item, now, log, auto_max=auto_max,
                                         stat=stat)
        return payload, pages, note, {}
    except FetchError as e:
        if (getattr(e, "status", None) or 0) < 500:
            raise
        hit, tried = try_other_modes(item, now, log)
        if not hit:
            e.tried = tried
            raise
        alt = dict(item)
        alt.update(hit)
        payload, pages, note = fetch_all(alt, now, log, auto_max=auto_max,
                                         stat=stat)
        return payload, pages, note, hit


def probe(item, now=None):
    """试抓一次：只解析、不落盘，返回行数/列数/前几行，给界面看。

    不是「跑通了」就算成功 —— 接口经常 200 但里面是空的或者报错文本，
    所以这里要求至少解析出一列、一个表头，否则当成失败。
    失败消息里带上响应的实际结构：否则「没找到数据行」这五个字
    等于什么都没说，用户只能靠猜。
    """
    item = norm_item(item)
    if item.get("resp_mode") == "file":
        # 文件模式：试抓就是**真下一次**（存到 ① 的目录里），
        # 这样用户点一次就能看到文件到底长什么样、叫什么名
        return probe_download(item, now)
    mode_fix = {}
    try:
        payload, pages, pnote, mode_fix = fetch_auto(item, now, auto_max=False)
        if mode_fix:
            pnote = ("原来的发法服务端不认（HTTP 500），已自动改成 "
                     + ("表单" if mode_fix["body_mode"] == "form" else "JSON body")
                     + " + " + mode_fix["method"] + " 抓下来"
                     + ("；" + pnote if pnote else ""))
    except FetchError as e:
        st = getattr(e, "status", None) or 0
        msg = str(e)
        if st >= 500 and getattr(e, "tried", None):
            msg = http_fail_text(st, getattr(e, "text", ""), item, e.tried)
        path = save_diag(item, text=getattr(e, "text", ""), status=st or None,
                         error=msg, kind="试抓失败")
        raise FetchError(msg + ("\n" + diag_line(path) if path else ""))
    info = {}
    heads, cols, rows = json_report.parse(payload, item["table"], info)
    if not cols:
        msg = no_rows_text(item, payload, info)
        path = save_diag(item, payload=payload, error=msg, pages=pages,
                         kind="试抓失败")
        raise FetchError(msg + ("\n" + diag_line(path) if path else ""))
    sample = [[_short(c) for c in r[:6]] for r in rows[:3]]
    _, hnotes = check_headers(item, now)
    _, bnotes = check_body(item, now)
    return {"rows": len(rows), "cols": len(cols), "headers": heads[:30],
            "sample": sample, "total": json_report.total_count(
                payload, item["table"]), "text_len": 0,
            "pages": pages, "page_note": pnote,
            "header_notes": hnotes + bnotes,
            "mode_fix": mode_fix,
            "rows_path": info.get("rows_path_used") or item["table"]["rows_path"],
            "auto_rows": bool(info.get("auto_rows")),
            "auto_title": info.get("auto_title") or ""}


def no_rows_text(item, payload, info=None):
    """「没取到数据行」的完整说明：配的路径 + 实际结构 + 请求头自检 + 下一步。"""
    item = norm_item(item)          # 调用方可能传的是界面上的裸 dict
    want = item["table"].get("rows_path")
    lines = [f"请求通了，但按「{want}」没找到数据行（接口返回的结构和这个对不上）"]
    shape = (info or {}).get("shape") or json_report.shape(payload)
    lines.extend(shape)
    hint, fix = eoms_hint(payload)
    if hint:
        lines.append(hint)
    # 响应原文截一段：出问题时要靠它判断是「鉴权挂」还是「参数挂」，
    # 光看结构列表有时候还是不够（比如 ResultInfo 里写了具体原因）
    try:
        raw = json.dumps(payload, ensure_ascii=False)
    except Exception:
        raw = str(payload)
    if raw and raw not in ("null", "{}", "[]"):
        lines.append("· 响应原文（截断）："
                     + (raw[:400] + ("…" if len(raw) > 400 else "")))
    try:
        _, hnotes = check_headers(item)
        _, bnotes = check_body(item)
    except Exception:
        hnotes, bnotes = [], []
    for n in hnotes + bnotes:
        lines.append("· " + n)
    if hnotes:
        # 请求头都还没配对，改「数据行路径」是南辕北辙
        lines.append("→ 先把上面说的请求头补齐，再点一次「试抓一次」")
    elif fix:
        lines.append("→ " + fix + "；改完再点一次「试抓一次」")
    elif any("拿它当" in s for s in shape):
        lines.append("→ 按上面标出来的路径改「数据行路径」，再点一次「试抓一次」")
    elif _json_session_expired(payload):
        lines.append("→ 这是站点登录态失效，不是请求体或数据行路径的问题。"
                     "已自动补建报表应用会话并重试，但仍被拒。"
                     "请打开软件「站点登录」重新登录，再点一次「试抓一次」")
        try:                     # 把「建应用会话」走过哪几步写出来，省得瞎猜
            tr = site_login.last_trace_text()
        except Exception:
            tr = ""
        if tr:
            lines.append("· 建会话过程：" + tr)
    elif _auth_like(json_report.api_msg(payload)):
        # 接口只丢一句「请求失败」时，九成是公共参数/鉴权没带对；
        # 这时候去改「数据行路径」纯属白折腾
        lines.append("→ 这句太笼统，先核对请求头 app_key / app_secret / method / v，"
                     "再看请求体里时间这类参数的写法（对照接口文档）")
    else:
        # 没有数组可指，多半是参数被接口拒了（时间格式、reportid 之类），
        # 这时候再怎么改路径都没用，得回去看第一句
        lines.append("→ 响应里没有能当数据行的数组：多半是请求被接口拒了"
                     "（看上面第一句），先把请求体改对再试")
    return "\n".join(lines)


_AUTH_WORDS = ("鉴权", "验签", "签名", "未授权", "无权限", "权限不足",
               "app_key", "appkey", "app_secret", "appsecret", "token",
               "请求失败", "invalid", "unauthorized", "forbidden")


def _auth_like(msg):
    """接口那句话是不是在说「鉴权/公共参数不对」。"""
    s = str(msg or "").lower()
    return bool(s) and any(w in s for w in _AUTH_WORDS)


def _short(v, n=18):
    s = "" if v is None else str(v)
    return s if len(s) <= n else s[:n] + "…"


# ------------------------------------------------------------------ 现场存档
#
# 「抓取失败」这四个字本身没有信息量，而这套东西跑在**内网**上，出问题时
# 外面的人连不过去，只能靠用户把现场抄出来。所以失败时把这一次的
# 地址 / 请求头 / 展开后的请求体 / HTTP 状态 / 响应原文 / 解析设置 / 自检结论
# 全写成一个 txt，日志里给出路径 —— 用户把文件发过来就等于把现场发过来。

_DIAG_MAX = 400_000          # 响应原文最多存这么多字，别让日志文件爆掉


def diag_dir():
    """诊断文件放哪：程序数据目录，**绝不放进下载目录**。

    下载目录会被 ① 当「源文件夹」扫，混进去一个 txt 就会出乱子。
    """
    env = os.environ.get("AUTOSEND_DIAG_DIR")      # 测试用，正式环境不会设
    if env:
        try:
            os.makedirs(env, exist_ok=True)
        except Exception:
            pass
        return env
    base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    d = os.path.join(base, "AutoSend", "_diagnose")
    try:
        os.makedirs(d, exist_ok=True)
        return d
    except Exception:
        return tempfile.gettempdir()


_SECRET_KEYS = ("secret", "token", "password", "passwd", "sign", "key",
                "authorization", "cookie", "session")


def _mask(v, key=""):
    """请求头的值打码：留头留尾，够看出「填错位了」，又不至于把密钥散出去。

    短值（`v: 2` 这种）不打码 —— 全打成 `*` 等于把唯一能核对的字也擦掉了，
    而 `v=2` 本身不是秘密。名字像密钥的（app_secret / token…）永远打码。
    """
    s = "" if v is None else str(v)
    low = str(key or "").lower()
    if len(s) <= 8:
        if any(w in low for w in _SECRET_KEYS) or len(s) > 3:
            return "*" * len(s)
        return s
    return s[:8] + "…" + (s[-4:] if len(s) > 16 else "")


def _safe_name(s, n=28):
    s = re.sub(r"[\\/:*?\"<>|\r\n\t]+", "_", str(s or "")).strip(" ._")
    return (s or "抓取项")[:n]


def diag_text(item, payload=None, text="", status=None, error="", pages=0):
    """把这一趟的现场拼成一段能直接看的文本（也是 diag 文件的内容）。"""
    item = norm_item(item)
    now = _dt.now()
    out = ["自动推送 · 抓取诊断",
           "生成时间：%s" % now.strftime("%Y-%m-%d %H:%M:%S"),
           "抓取项：%s" % item["name"],
           "结果：%s" % ("失败" if error else "成功"),
           "错误：%s" % (error or "（无）"),
           "",
           "[请求]",
           "%s %s" % (item["method"], item["url"]),
           "方式：%s" % ("表单" if item["body_mode"] == "form" else "JSON body"),
           "超时：%d 秒" % item["timeout"]]
    try:
        heads = headers_obj(item)
    except Exception:
        heads = {}
    if heads:
        out.append("请求头（值已打码）：")
        for k, v in heads.items():
            out.append("  %s: %s" % (k, _mask(v, k)))
    else:
        out.append("请求头：**一个都没有** ← 网关接口基本都会因此返回「请求失败」")
    try:
        out.append("分页：" + page_plan(item, body_obj(item))["why"]
                   + ("（实际翻了 %d 页）" % pages if pages else ""))
    except Exception:
        pass
    try:
        body, bnotes = check_body(item)
        out.append("请求体（占位符已展开、自检纠正在内）：")
        out.append(json.dumps(body, ensure_ascii=False, indent=2)
                   if not isinstance(body, str) else body)
    except Exception as e:
        body, bnotes = None, []
        out.append("请求体：（算不出来：%s）" % e)

    try:
        _, hnotes = check_headers(item)
    except Exception:
        hnotes = []
    out.append("")
    out.append("[自检]")
    out.extend(["· " + n for n in (hnotes + bnotes)] or ["（没发现问题）"])

    out.append("")
    out.append("[HTTP]")
    out.append("状态码：%s" % (status if status is not None else "（未知）"))
    raw = text
    if not raw and payload is not None:
        try:
            raw = json.dumps(payload, ensure_ascii=False)
        except Exception:
            raw = str(payload)
    out.append("响应原文（长度 %d）：" % len(raw or ""))
    out.append((raw or "（空）")[:_DIAG_MAX])

    out.append("")
    out.append("[解析设置]")
    tb = item["table"]
    out.append("表头路径：%s" % tb.get("title_path"))
    out.append("数据行路径：%s" % tb.get("rows_path"))
    out.append("总条数路径：%s" % tb.get("total_path"))
    out.append("保存在：%s" % tb.get("sheet"))
    return "\n".join(out)


def save_diag(item, payload=None, text="", status=None, error="", pages=0,
              kind="抓取失败"):
    """写诊断文件，返回路径；写不了返回 ""（不能因为存证失败再崩一次）。"""
    try:
        path = os.path.join(
            diag_dir(),
            "%s_%s_%s.txt" % (kind, _safe_name(norm_item(item)["name"]),
                              _dt.now().strftime("%Y%m%d-%H%M%S")))
        with open(path, "w", encoding="utf-8-sig") as f:
            f.write(diag_text(item, payload, text, status, error, pages))
        return path
    except Exception:
        return ""


def diag_line(path):
    """日志里那一行：把路径标出来，用户照着发就行。"""
    return (f"· 诊断文件（把整个文件发出去就能查）：{path}"
            if path else "")


# ------------------------------------------------------------------ 编排：请求 → 表格

# ---------------------------------------------------------------- 文件模式
#
# 有些报表系统除了「查数据」的分页接口，还留了一个「导出」入口：一次请求
# 直接回一整个 xlsx/zip（网页上点「导出」走的就是它）。
#
# 为什么值得走这条路：18 万行的表按 page=1&limit=20000 要翻 10 页，
# 每页 9~13 秒（实测 93 秒 / 103 秒），回来还得自己拼表写 xlsx；
# 而导出是服务端一次性生成好整个文件，拿到的就是网页上那份表。
#
# 开关在抓取项的「响应处理 = 文件下载」：翻页、JSON 解析、写表格全部跳过，
# 存盘时统一改成「输出文件名」（默认 = 抓取项名字），扩展名按回来的真实
# 类型定 —— ① 那段照旧按文件名找最新文件，一个字都不用改。

_FILE_EXTS = (".xlsx", ".xlsm", ".xls", ".csv", ".zip")
_CTYPE_EXTS = (("spreadsheetml", ".xlsx"), ("ms-excel", ".xls"),
               ("x-excel", ".xls"), ("text/csv", ".csv"),
               ("application/zip", ".zip"))


def _resp_header(resp_headers, want):
    for k, v in (resp_headers or {}).items():
        if str(k).lower() == want:
            return str(v)
    return ""


def _cd_filename(cd):
    """Content-Disposition 里的文件名（浏览器下载时那个名字）。"""
    m = re.search(r"filename\*?=(?:UTF-8'')?\"?([^\";]+)", str(cd or ""), re.I)
    if not m:
        return ""
    name = m.group(1).strip()
    try:
        import urllib.parse
        name = urllib.parse.unquote(name)
    except Exception:
        pass
    # 老系统常把 GBK 文件名按 latin-1 塞进来
    for enc in ("utf-8", "gbk"):
        try:
            name = name.encode("latin-1").decode(enc)
            break
        except Exception:
            continue
    return name


def _zip_members(raw):
    """压缩包里的成员名（只看目录，不解压）。"""
    import io as _io
    import zipfile
    try:
        with zipfile.ZipFile(_io.BytesIO(raw)) as z:
            return [i.filename for i in z.infolist() if not i.is_dir()]
    except Exception:
        return []


def _guess_ext(raw, resp_headers=None):
    """按「文件头 → Content-Type → 下载文件名」的顺序判断真实类型。

    先看文件头：服务端经常 Content-Type 写 application/octet-stream，
    只有 PK / D0CF11E0 这几个字节是骗不了人的。
    返回 (扩展名, 命中的文件名)，认不出来返回 ("", "")。
    """
    resp_headers = resp_headers or {}
    head = raw[:8]
    if head.startswith(b"PK\x03\x04"):
        # PK 开头有两种：真的 xlsx（里面是 xl/workbook.xml、xl/worksheets/…）
        # 和「把几张表打成一个包」的 zip（成员名是 盘点明细.xlsx 这种）。
        # 只看成员名以 .xlsx 结尾会把这个包误判成 xlsx —— 存下来就是个假 xlsx，
        # 后面读表会说「不是有效文件」。所以只认 xl/ 这个内部目录。
        members = _zip_members(raw)
        if any(n.lower().startswith("xl/") for n in members):
            return ".xlsx", ""
        return ".zip", ""
    if head.startswith(b"\xd0\xcf\x11\xe0"):
        return ".xls", ""
    ctype = _resp_header(resp_headers, "content-type").lower()
    for key, ext in _CTYPE_EXTS:
        if key in ctype:
            if ext == ".zip":
                return ".zip", ""
            return ext, ""
    name = _cd_filename(_resp_header(resp_headers, "content-disposition"))
    ext = os.path.splitext(name)[1].lower()
    if ext in _FILE_EXTS:
        return ext, name
    if ctype.startswith("text/"):
        return ".csv", name
    return "", name


def _name_stem(item, now=None):
    """输出文件名去掉扩展名（存盘时按真实类型再加回去）。"""
    name = out_name(item, now)
    stem, ext = os.path.splitext(name)
    return stem if ext.lower() in _FILE_EXTS else name


def size_text(n):
    """字节数 → 人看的大小（不足 1 MB 用 KB，别写成 0.0 MB）。"""
    n = float(n or 0)
    if n >= 1024 * 1024:
        return f"{n / 1024 / 1024:.1f} MB"
    return f"{max(1, int(round(n / 1024)))} KB"


def _add_note(got, text):
    """往 note 后面追加一句（已经有的提示别丢）。"""
    if not text:
        return got
    old = str(got.get("note") or "").strip()
    got["note"] = (old + "；" + text) if old else text
    return got


def _download_plan(item):
    """从「查数据」的地址推导出「导出」的地址（含网页上那个 judge 预热请求）。

    这套系统（hbtm-report）各页面命名并不统一，抓包（HAR）里实测四种写法：

        getTTBuissnessInfo  → judgeDownloadGetTTBuissnessInfo.do
                              downLoadGetTTBuissnessInfo.do
        getGridCheckInfo    → judgeDownloadGetGridCheckInfo.do
                              downloadGetGridCheckInfo.do
        getTTInventoryInfo  → judgeDownloadTTInventoryInfo.do
                              downloadTTInventoryInfo.do
        queryzaiku          → （没有 judge）downloadzaiku

    所以这里把几种写法都列出来，按可能性从高到低试；试通了把地址写回配置，
    下次就直接命中。猜错只多一两个请求，不会有副作用。
    """
    url = str(item.get("url") or "").split("?")[0]
    name = url.rsplit("/", 1)[-1]
    orig_ext = ""
    for e in (".do", ".jsp", ".action"):
        if name.lower().endswith(e):
            orig_ext = e
            name = name[:-len(e)]
            break
    if not name:
        return []
    head = url[:len(url) - len(name) - len(orig_ext)]
    low = name.lower()
    out = []
    # 后缀也得两种都试：/hbtm/report/ 下的是 xxx.do，
    # /ttzaiku/ 下的导出偏偏没有后缀（downloadzaiku）。
    sufs = [orig_ext or ".do"]
    if not orig_ext:
        sufs.append("")

    def add(judge_name, dl_name):
        for suf in sufs:
            pair = ((head + judge_name + suf) if judge_name else None,
                    head + dl_name + suf)
            if pair[1] != url and pair not in out:
                out.append(pair)

    if low.startswith("get") and len(name) > 3:
        core = name[3:]
        core = core[:1].upper() + core[1:]
        add("judgeDownloadGet" + core, "downLoadGet" + core)
        add("judgeDownloadGet" + core, "downloadGet" + core)
        add("judgeDownload" + core, "download" + core)
    elif low.startswith("query") and len(name) > 5:
        add(None, "download" + name[5:])
    return out


def _download_params(item, now=None):
    """导出接口要的参数 = 查数据那套参数去掉翻页键。

    实测：滞库查询是 page/limit/daycount/devcode，导出只要
    ``daycount=30&devcode=10``；在库那几项导出只要 ``lx=8``。
    """
    try:
        body = body_obj(item, now)
    except Exception:
        body = {}
    if not isinstance(body, dict):
        return {}
    body = dict(body)
    pg = item.get("paging") or {}
    for k in (pg.get("start_key"), pg.get("limit_key"), "page", "limit"):
        if k:
            body.pop(str(k), None)
    return {k: v for k, v in body.items() if not isinstance(v, (dict, list))}


def _judge_download(item, judge_url, params, now=None, log=None):
    """网页上点「导出」前先发的那个 judge 请求（回 {"code":"0"}）。

    照抄这一步：有的系统不先 judge 就不生成文件（生成出来是空的）。
    它自己失败不影响后面真正下载，所以这里**永不抛异常**。
    """
    try:
        res = request_once(dict(item, url=judge_url, method="POST",
                                body_mode="form"), body=dict(params or {}),
                           now=now, raw_mode=True, allow_json=True)
    except FetchError as e:
        if log:
            log(f"  · 预热请求 {os.path.basename(judge_url)} 没通"
                f"（{str(e).splitlines()[0][:50]}），直接试着下载")
        return None
    raw = res.get("raw") or b""
    try:
        obj = json.loads(raw.decode("utf-8", "replace"))
    except Exception:
        return None
    if isinstance(obj, dict):
        msg = str(obj.get("msg") or "").strip()
        code = str(obj.get("code") if obj.get("code") is not None else "").strip()
        if log and code not in ("", "0") and msg:
            log(f"  · 服务端预热回了「{msg}」")
        return msg
    return None


def download_item(item, save_dir="", now=None, log=None):
    """文件模式：请求一次，把响应当表格文件存下来（不翻页、不解析）。

    返回结构和 run_item 一样，多带 file_mode / bytes / ext，
    上层日志据此说「多少 MB」而不是「多少行」。
    """
    item = norm_item(item)
    log = log or (lambda *a, **k: None)
    got = {"name": item["name"], "ok": False, "path": "", "rows": 0,
           "cols": 0, "total": None, "pages": 1, "error": "", "note": "",
           "diag": "", "incomplete": False, "file_mode": True, "bytes": 0,
           "ext": "", "url_fix": ""}
    params = _download_params(item, now)
    own = str(item.get("url") or "")
    # 用户填的已经是导出地址（名字里有 download）→ 直接按导出发：POST 表单 + 去掉翻页键
    plans = []
    if "download" in own.lower():
        plans.append((None, own))
    else:
        plans.append((None, own))       # 先按原样试一次（万一他填的就是导出地址）
        plans += _download_plan(item)
    res = None
    url_used = ""
    first_err = None
    tried = []
    judged = set()
    for judge_url, dl_url in plans:
        if judge_url and judge_url not in judged:
            # 同一页面的几种导出写法共用同一个 judge，只发一次就够
            judged.add(judge_url)
            _judge_download(item, judge_url, params, now, log)
        if "download" in dl_url.lower() or judge_url:
            it2 = dict(item, url=dl_url, method="POST", body_mode="form")
            body_arg = params
        else:
            it2, body_arg = dict(item, url=dl_url), None
        try:
            r = request_once(it2, body=body_arg, now=now, raw_mode=True)
        except FetchError as e:
            tried.append(dl_url)
            if first_err is None:
                first_err = e
            continue
        if not (r.get("raw") or b""):
            tried.append(dl_url)
            continue
        res, url_used = r, dl_url
        break
    if res is None:
        path = save_diag(item, text=getattr(first_err, "text", ""),
                         status=getattr(first_err, "status", None),
                         error=str(first_err or "下载失败"), kind="下载失败")
        got["error"] = (str(first_err) if first_err else
                        "导出接口回的是 0 字节（没有任何内容）："
                        "检查地址、参数，或者接口是不是要求先 POST 表单") + (
            ("\n（另外还试过这些导出地址，都没给文件：\n  " +
             "\n  ".join(tried[1:] or tried)) if len(tried) > 1 else "") + (
            "\n" + diag_line(path) if path else "")
        got["diag"] = path
        return got
    if url_used and url_used != own:
        fixed = url_used
        _q = own.split("?", 1)
        if len(_q) > 1 and "?" not in fixed:
            # 原地址上挂的查询参数（有的系统要带 token）别在改写时丢掉
            fixed += "?" + _q[1]
        got["url_fix"] = fixed
        _add_note(got, f"原来的地址回的不是文件，已自动改用导出接口 "
                       f"{os.path.basename(url_used)}（地址会记进任务配置，"
                       "下次直接用这条）")
    raw = res.get("raw") or b""
    if not raw:
        got["error"] = ("导出接口回了 0 字节。检查一下地址和参数："
                        "网页上点「导出」时那条请求带了哪些查询参数，这里就要带")
        return got
    ext, cd_name = _guess_ext(raw, res.get("headers") or {})
    if not ext:
        path = save_diag(item, text=raw[:2000].decode("utf-8", "replace"),
                         error="认不出文件类型", kind="下载失败")
        got["diag"] = path
        got["error"] = (
            f"下载回来 {len(raw) / 1024:.0f} KB，但认不出是什么文件"
            f"（名称 {cd_name or '无'}，Content-Type "
            f"{_resp_header(res.get('headers'), 'content-type') or '无'}）。\n"
            "→ 网页上点「导出」后，F12 里看那条请求的「响应」标签："
            "如果显示的是 JSON/网页，说明地址还是查数据的接口"
            + ("\n" + diag_line(path) if path else ""))
        return got
    if ext == ".zip":
        return _unpack_zip_item(item, raw, save_dir, now, got, log)

    d = out_dir(save_dir, item, now)
    os.makedirs(d, exist_ok=True)
    path = os.path.join(d, _name_stem(item, now) + ext)
    try:
        with open(path, "wb") as f:
            f.write(raw)
    except Exception as e:
        got["error"] = f"文件下载回来了，但存不进 {path}：{e}"
        return got
    got.update({"ok": True, "path": path, "bytes": len(raw), "ext": ext})
    if ext != ".xlsx":
        _add_note(got, f"下载的是 {ext}：① 的「文件通配」要能匹配它"
                        f"（现在多半只写了 *.xlsx）")
    if cd_name and os.path.splitext(cd_name)[1].lower() not in ("", ext):
        _add_note(got, f"服务端给的名字是 {cd_name}，已按本项「输出文件名」改名")
    return got


def _unpack_zip_item(item, raw, save_dir, now, got, log=None):
    """导出回来是压缩包：里面有且只有一张表就解出来、改名存好。

    网页导出常见两种：直接给 xlsx，或打成一个 zip（有时还带密码）。
    带密码的包这里解不开，但文件照样留着，并说清该怎么配。
    """
    import io as _io
    import zipfile
    d = out_dir(save_dir, item, now)
    os.makedirs(d, exist_ok=True)
    stem = _name_stem(item, now)
    zpath = os.path.join(d, stem + ".zip")
    try:
        with open(zpath, "wb") as f:
            f.write(raw)
    except Exception as e:
        got["error"] = f"压缩包存不进 {zpath}：{e}"
        return got
    members = _zip_members(raw)
    tables = [n for n in members
              if n.lower().endswith((".xlsx", ".xlsm", ".xls", ".csv"))]
    if len(tables) != 1:
        got["error"] = (
            f"下载回来是个压缩包（{len(members)} 个文件，其中表格 "
            f"{len(tables)} 个" + (f"：{'、'.join(tables[:5])}" if tables else "")
            + f"），不知道该用哪一个。\n压缩包已存：{zpath}\n"
            "→ 要么在 ① 里用「压缩包」方式（能填密码、能按名字挑），"
            "要么在网页上换个「导出为 Excel」的入口")
        return got
    try:
        with zipfile.ZipFile(_io.BytesIO(raw)) as z:
            data = z.read(tables[0])
    except RuntimeError as e:
        got["error"] = (
            f"压缩包是加密的（{e}）：程序这边解不开。\n压缩包已存：{zpath}\n"
            "→ 在 ① 里把来源改成「压缩包」并填密码，或者网页上换成"
            "不加密的导出")
        return got
    except Exception as e:
        got["error"] = f"解压缩包失败：{e}\n压缩包已存：{zpath}"
        return got
    ext = os.path.splitext(tables[0])[1].lower()
    path = os.path.join(d, stem + ext)
    try:
        with open(path, "wb") as f:
            f.write(data)
    except Exception as e:
        got["error"] = f"表格存不进 {path}：{e}"
        return got
    got.update({"ok": True, "path": path, "bytes": len(data), "ext": ext})
    _add_note(got, f"下载的是压缩包，已取出里面的 {tables[0]} 并改名为 "
                   f"{os.path.basename(path)}")
    return got


def probe_download(item, now=None):
    """试抓（文件模式）：真下一次并存盘，让用户直接看到文件。"""
    got = download_item(norm_item(item), "", now)
    if not got.get("ok"):
        raise FetchError(got.get("error") or "下载失败")
    return {"file_mode": True, "path": got["path"], "bytes": got["bytes"],
            "ext": got["ext"], "rows": 0, "cols": 0, "headers": [],
            "sample": [], "total": None, "pages": 1,
            "page_note": f"{size_text(got.get('bytes'))}，"
                         f"没翻页（一次请求拿整个文件）",
            "note": got.get("note") or "", "url_fix": got.get("url_fix") or "",
            "header_notes": [], "mode_fix": {}}


def run_item(item, save_dir="", now=None, log=None):
    """跑一条抓取项：请求（必要时翻页）→ 转表格 → 落盘。返回结果 dict。

    不会抛异常：失败也返回 {'ok': False, 'error': ...}，
    批量跑的时候要的是「哪一项失败 + 为什么」，而不是整批中断。

    ``resp_mode="file"`` 的项走另一条路：一次请求拿整个文件，
    翻页 / 解析 JSON / 自己写 xlsx 全部跳过（见 download_item）。
    """
    item = norm_item(item)
    if item.get("resp_mode") == "file":
        return download_item(item, save_dir, now, log)
    got = {"name": item["name"], "ok": False, "path": "",
           "rows": 0, "cols": 0, "total": None, "pages": 0,
           "error": "", "note": "", "diag": "", "incomplete": False}
    try:
        _, hnotes = check_headers(item, now)
        _, bnotes = check_body(item, now)
    except Exception:
        hnotes, bnotes = [], []
    if log:
        # 定时任务不会点「预览请求」，问题只能在这里先说一句
        for n in hnotes + bnotes:
            log("⚠ " + n)
    note_mode = ""
    stat = {}
    try:
        payload, pages, pnote, hit = fetch_auto(item, now, log, stat=stat)
        if hit:
            # 定时任务也会自动换发法：否则这一项在界面上试通了、到点还是抓不到
            note_mode = ("原来的发法服务端 500，已自动改用 "
                         + ("表单" if hit["body_mode"] == "form" else "JSON body")
                         + " + " + hit["method"] + "（回界面点一次「试抓一次」"
                         "能把配置定下来）")
    except FetchError as e:
        path = save_diag(item, text=getattr(e, "text", ""),
                         status=getattr(e, "status", None), error=str(e))
        got["error"] = str(e) + ("\n" + diag_line(path) if path else "")
        if (getattr(e, "status", None) or 0) >= 500:
            # 500 有一半是「发法」不对（服务端那条解析路径取不到参数）。
            got["error"] += ("\n→ 回界面点这一项的「试抓一次」：程序会自动把"
                             "表单/JSON、GET/POST 各试一遍，哪种能通就改成哪种")
        got["diag"] = path
        return got
    # 有页没取到：这张表就是缺数的。默认**不出文件**—— 一份少几千行的表
    # 看着和正常的没区别，拿去算通报、上传、发群，错得悄无声息。
    # 处理方式由这一项的 paging.on_incomplete 决定（界面上「缺页时」那一行）。
    incomplete = not stat.get("complete", True)
    miss_mode = (item["paging"] or {}).get("on_incomplete") or "abort"
    if incomplete:
        why = stat.get("reason") or "有页没取到，取到的行数不全"
        got["pages"] = pages
        got["total"] = stat.get("total")
        if miss_mode == "abort":
            msg = "数据不完整，已拒绝生成这张表：" + why
            dpath = save_diag(item, payload=payload, error=msg, pages=pages)
            got["error"] = msg + (
                "\n→ 少了行，拿去算通报数字会偏低，所以这次干脆不出文件。"
                "重跑一次通常就能补上（缺的页会自动回头补抓）；"
                "接口长期不稳的话，要么把这一项的「缺页时」改成「照常生成，只提醒」，"
                "要么把每页条数调大（比如 500）少翻几页") + (
                "\n" + diag_line(dpath) if dpath else "")
            got["diag"] = dpath
            return got
        if miss_mode == "warn":
            got["incomplete"] = True
            if log:
                log("⚠ 数据不完整（按设置照常生成）：" + why)
        elif log:
            # ignore：只留一行日志，别的都不动（老做法）
            log("  提示：" + why)

    info = {}
    try:
        path = _out_path(item, save_dir, now)
        info2 = json_report.write_table(payload, path, item["table"], info,
                                         serial=bool(item.get("serial_col")))
    except ValueError:
        msg = no_rows_text(item, payload, info)
        dpath = save_diag(item, payload=payload, error=msg, pages=pages)
        got["error"] = msg + ("\n" + diag_line(dpath) if dpath else "")
        got["diag"] = dpath
        return got
    except Exception as e:
        got["error"] = f"写表格失败：{e}（保存到 {save_dir}）"
        return got
    got.update({"ok": True, "path": info2["path"], "rows": info2["rows"],
                "cols": info2["cols"], "total": info2["total"],
                "pages": pages})
    notes = []
    if note_mode:
        notes.append(note_mode)
    if info.get("auto_rows"):
        notes.append("配置的数据行路径取不到，已自动改按 "
                     f"{info['rows_path_used']} 解析"
                     + (f"（表头 {info['auto_title']}）"
                        if info.get("auto_title") else ""))
    if pages > 1:
        # 缺页的时候别写「取全」——两句话搁一块儿自相矛盾
        notes.append(f"翻了 {pages} 页" + ("" if incomplete else "取全"))
    if info2.get("dup"):
        notes.append(f"去掉 {info2['dup']} 行翻页重复")
    if pnote:
        notes.append(pnote)
    if incomplete and miss_mode == "warn":
        notes.append("⚠ 这张表是缺数生成的（" + (stat.get("reason") or "")
                     + "），别当完整数据用")
    got["note"] = "；".join(notes)
    return got


def run_text(item, text, save_dir="", now=None):
    """拿一段已有 JSON 文本直接转表格（界面「导入 JSON」和离线测试用）。"""
    item = norm_item(item)
    payload = json_report.load(text)
    if not payload:
        raise FetchError("这段内容不是合法 JSON")
    path = _out_path(item, save_dir, now)
    info = json_report.write_table(payload, path, item["table"],
                                   serial=bool(item.get("serial_col")))
    return {"ok": True, "path": info["path"], "rows": info["rows"],
            "cols": info["cols"], "total": info["total"], "name": item["name"]}


def run_items(items, save_dir="", now=None, log=None):
    """按顺序跑多条，返回 list[dict]。"""
    out = []
    for it in norm_items(items):
        if not it.get("enabled", True):
            continue
        out.append(run_item(it, save_dir, now, log))
    return out


def run_batch(cfg, log=print, now=None):
    """跑整个抓取段（多表）。给 GUI / run_once / 定时任务共用一个入口。

    返回 dict：
      ok        全部成功（或抓取没开）才 True
      skipped   抓取没开 / 一条都没配
      paths     成功产出的文件列表
      items     每条的详细结果
      errors    失败原因（每项一条，直接进日志/微信提醒）
      incomplete 生成了、但数据不全的表名（「缺页时」设成提醒/不处理才有）
    """
    c = norm_cfg(cfg)
    out = {"ok": True, "skipped": True, "enabled": c["enabled"],
           "items": [], "paths": [], "errors": [], "incomplete": [],
           "done": 0, "failed": 0, "save_dir": c["save_dir"]}
    if not c["enabled"]:
        log("抓取未启用：直接使用 ① 里指定的源文件/文件夹")
        return out
    items = active_items(c)
    if not items:
        out["ok"] = False
        out["skipped"] = False
        out["errors"].append("抓取已启用，但一条可用的抓取项都没有"
                             "（要有地址、并且勾了启用）")
        log("⚠ " + out["errors"][-1])
        return out

    out["skipped"] = False
    save_dir = c["save_dir"]
    log(f"抓取开始：共 {len(items)} 个表，保存到 {save_dir or '（未设置，用当前目录）'}")
    for i, it in enumerate(items, 1):
        label = f"[{i}/{len(items)}] {it['name']}"
        log(f"{label} 请求中…")
        r = run_item(it, save_dir, now, log)
        out["items"].append(r)
        if r["ok"]:
            out["done"] += 1
            out["paths"].append(r["path"])
            if r.get("file_mode"):
                log(f"{label} ✔ {os.path.basename(r['path'])}："
                    f"{size_text(r.get('bytes'))}（文件下载，不翻页）")
                if r.get("note"):
                    log(f"{label} 提示：{r['note']}")
                continue
            total = r["total"]
            extra = f"（接口说共 {total} 条）" if total not in (None, "") else ""
            log(f"{label} ✔ {os.path.basename(r['path'])}："
                f"{r['rows']} 行 × {r['cols']} 列{extra}")
            if r.get("incomplete"):
                out["incomplete"].append(r["name"])
                log(f"{label} ⚠ 数据不完整，这份文件是缺数生成的，"
                    "别当完整数据用")
            if r.get("note"):
                log(f"{label} 提示：{r['note']}")
        else:
            out["failed"] += 1
            msg = f"{label} 失败：{r['error']}"
            log("✘ " + msg)
            # 诊断文件路径只留在日志里：微信失败提醒里塞个本机路径没意义
            out["errors"].append("\n".join(
                x for x in msg.splitlines() if "诊断文件" not in x))
    out["ok"] = out["failed"] == 0
    if out["ok"]:
        log(f"抓取完成：{out['done']} 个表全部成功")
        if out["incomplete"]:
            log("⚠ 其中这些表是缺数生成的：" + "、".join(out["incomplete"])
                + "（数字会偏低，别直接拿去通报）")
    else:
        log(f"抓取结束：成功 {out['done']} 个，失败 {out['failed']} 个")
    return out


def fail_text(batch):
    """抓取失败的一句话摘要（进日志尾巴 / 微信失败提醒）。

    只列前 6 条：10 个表全挂时（最常见的就是会话过期）原样列 10 遍
    只会把日志刷满，真正有用的第一行反而被挤跑。省掉的那几个用一行
    说明代替，完整清单在每项自己的诊断文件里。
    """
    b = batch or {}
    errs = [str(e) for e in (b.get("errors") or [])]
    if not errs:
        return ""
    head = f"抓取失败 {b.get('failed', len(errs))} 个表"
    body = "\n".join("· " + e for e in errs[:6])
    more = len(errs) - 6
    if more > 0:
        body += f"\n· …还有 {more} 个没列（原因多半相同，完整报错在各表的诊断文件里）"
    return head + "：\n" + body


def all_errors_text(batch):
    """**全部**失败原因（每项一段），判「是不是登录态过期」时必须用它。

    fail_text 只挑前 6 条给日志看；4 个表里会话过期那条排在第 7 个位置
    时，按 fail_text 判就会漏掉，对话框不弹。
    """
    b = batch or {}
    errs = [str(r.get("error") or "") for r in (b.get("items") or [])
            if not r.get("ok")]
    if not errs:
        errs = [str(e) for e in (b.get("errors") or [])]
    return "\n".join(errs)


def warn_text(batch):
    """「生成了但缺数」的一句话摘要；没有就返回空串。"""
    b = batch or {}
    names = [str(x) for x in (b.get("incomplete") or [])]
    if not names:
        return ""
    return ("有表数据不完整（缺页），数字会偏低：" + "、".join(names[:6])
            + "—— 建议重跑一次，缺的页会自动补抓")


# ------------------------------------------------------------------ 输出路径

def out_name(item, now=None):
    """输出文件名（不含目录）。不建目录、不碰磁盘，界面预览也能安全调用。

    文件名里额外支持单花括号写法（比 {{今日}} 好敲）：
        {today} → 2026-10-31     {now} → 20261031_0935
        {month} → 2026-10        {name} → 抓取项名字
    """
    item = norm_item(item)
    now = now or _dt.now()
    name = item["save_name"] or (item["name"] + ".xlsx")
    for k, v in (("{today}", now.strftime("%Y-%m-%d")),
                 ("{now}", now.strftime("%Y%m%d_%H%M")),
                 ("{month}", now.strftime("%Y-%m")),
                 ("{name}", item["name"])):
        name = name.replace(k, v)
    name = fetch_vars.expand(name, now)
    # 文件名里的非法字符换掉，否则 Write error: [Errno 22]
    name = re.sub(r'[\\/:*?"<>|]', "_", name).strip()
    if not name.lower().endswith((".xlsx", ".xlsm", ".csv")):
        name += ".xlsx"
    return name


def out_dir(save_dir="", item=None, now=None):
    item = norm_item(item or {})
    d = str(save_dir or "").strip() or item["save_dir"]
    d = fetch_vars.expand(d, now or _dt.now())
    return d or os.getcwd()


def _out_path(item, save_dir, now=None):
    """输出文件路径：目录 + 文件名（文件名里的占位符也替换，方便留历史）。"""
    d = out_dir(save_dir, item, now)
    os.makedirs(d, exist_ok=True)
    return os.path.join(d, out_name(item, now))


def saved_names(cfg, now=None):
    """这一批会产出哪些文件名（界面用来提醒「两个表重名会互相覆盖」）。"""
    c = norm_cfg(cfg)
    names = []
    for it in active_items(c):
        names.append(out_name(it, now))
    return names


def dup_names(cfg, now=None):
    """重名的文件名列表（同一个名字下两个表 → 后下的覆盖前面的）。"""
    seen, dup = set(), []
    for n in saved_names(cfg, now):
        k = n.lower()
        if k in seen and n not in dup:
            dup.append(n)
        seen.add(k)
    return dup
