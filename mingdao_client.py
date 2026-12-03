# -*- coding: utf-8 -*-
"""
明道云 (HAP) Open API 客户端 —— 按内网《青岛综调支撑平台 API 说明》实现
=====================================================================
地址拆分（文档里两套接口并存）：
- v1：http://<host>/nocode/api/v1/open/app/get          应用信息 / 角色 / 选项集
- v2：http://<host>/nocode/api/v2/open/worksheet/xxx    工作表（结构/查/增/改/删）

请求约定（严格按文档）：
- GET  ：参数全部拼在 URL 后
- POST ：body 为 JSON，Content-Type: application/json
- appKey + sign 两种接口都必须带；v2 的示例里放在 body，这里 body/query 各带一份兜底
- 返回：{"data":..., "error_code":1, "success":true}
        失败 {"error_msg":"...", "error_code":10101, "success":false}

sign = base64( sha256(<拼接串>).hexdigest())，拼接串组成可用 config 调。

用法:
    md = MingdaoClient.from_config("mingdao_config.json")
    md.list_worksheets()                      # 应用里所有工作表
    md.get_worksheet_fields("worksheetId")    # 字段（controlId/名称/类型）
    md.fetch_rows("worksheetId")              # 全量行
    md.upsert_row(ws, key_cid, key_val, controls)   # 有则改、无则建
    md.add_rows(ws, [controls1, controls2])   # 批量新增（按表头增量上传用）

命令行自检（内网）:
    python mingdao_client.py --config mingdao_config.json
    python mingdao_client.py --config mingdao_config.json --worksheet <id>
"""

import argparse
import base64
import hashlib
import hmac
import json
import sys
import time
from datetime import date, datetime
from urllib.parse import parse_qsl, urlsplit

import requests

# ---------------------------------------------------------------- 端点表
# key: (method, api_version, path)
ENDPOINTS = {
    # v1 —— 应用层
    "app_info": ("GET", "v1", "app/get"),
    "app_roles": ("GET", "v1", "app/getRoles"),
    # v2 —— 工作表
    "ws_info": ("POST", "v2", "worksheet/getWorksheetInfo"),
    "rows": ("POST", "v2", "worksheet/getFilterRows"),
    "rows_total": ("POST", "v2", "worksheet/getFilterRowsTotalNum"),
    "row_detail": ("GET", "v2", "worksheet/getRowById"),
    "row_detail_post": ("POST", "v2", "worksheet/getRowByIdPost"),
    "add_row": ("POST", "v2", "worksheet/addRow"),
    "add_rows": ("POST", "v2", "worksheet/addRows"),
    "edit_row": ("POST", "v2", "worksheet/editRow"),
    "edit_rows": ("POST", "v2", "worksheet/editRows"),
    "delete_row": ("POST", "v2", "worksheet/deleteRow"),
    "relations": ("POST", "v2", "worksheet/getRowRelations"),
}

# 错误码（文档「错误码」章节）
ERR_CODES = {
    0: "失败",
    1: "成功",
    51: "请求限流",
    10000: "拒绝访问：IP 受限",
    10001: "参数错误",
    10002: "参数值错误",
    10005: "数据操作无权限",
    10006: "数据已存在",
    10007: "数据不存在或已经删除",
    10101: "令牌不存在（检查 appKey）",
    10102: "签名不合法（SecretKey 有误；确认无误时用 sign_mode=auto 自动匹配算法）",
    10105: "用户访问令牌失效",
    10106: "用户访问组织令牌受限",
    100005: "字段值重复",
    100006: "选项数量已达上限",
    100007: "附件数量已达上限",
    430013: "应用未找到工作表",
    430014: "工作表字段权限不足",
    430017: "应用附件上传量不足",
    430018: "草稿箱记录数量已达上限",
    430019: "必填字段值为空",
    430020: "子表数据错误",
    430021: "数据不满足业务规则",
    430022: "工作表不存在",
    90000: "请求次数超出限制",
    99999: "数据操作异常",
}

# V3 建字段时的类型代码（接口既认 "Text" 这种名字，也认数字代码）
V3_TYPE_CODE = {
    "Text": 2, "Phone": 3, "Email": 5, "Number": 6, "Money": 8,
    "SingleSelect": 11, "MultipleSelect": 10, "Date": 15, "DateTime": 16,
    "AutoNumber": 33, "Checkbox": 36,
}

# 控件类型（DataTypeEnum）
CTYPE = {
    2: "文本", 3: "电话", 4: "电话", 5: "邮箱", 6: "数值", 7: "证件",
    8: "金额", 9: "单选", 10: "多选", 11: "单选", 14: "附件", 15: "日期",
    16: "日期时间", 21: "自由连接", 22: "分段", 24: "地区", 25: "大写金额",
    26: "成员", 27: "部门", 28: "等级", 29: "关联记录", 30: "他表字段",
    31: "公式(数值)", 32: "文本组合", 33: "自动编号", 34: "子表",
    35: "级联选择", 36: "检查框", 37: "汇总", 38: "公式(日期)", 40: "定位",
    41: "富文本", 42: "签名", 45: "嵌入", 46: "时间", 47: "条码",
    48: "组织角色", 49: "API查询", 50: "API查询", 51: "查询记录",
    10010: "备注",
}
# 日期类控件：值要格式化成字符串
DATE_TYPES = {15, 16, 38}
# 数值类控件：值要转数字
NUMBER_TYPES = {6, 8, 25, 28, 31, 37}

# 「记录存在但值」标记（预过滤区分：键不存在 / 键在但手填字段空）
_EXISTS = "__ROW_EXISTS__"


class MingdaoError(Exception):
    """明道云 API 异常。code 为业务错误码（网络/HTTP 层为 None）。"""

    def __init__(self, message, code=None, response=None):
        super().__init__(message)
        self.code = code
        self.response = response


# ---------------------------------------------------------------- 签名

class SignMaker:
    """
    sign = base64( sha256(<拼接串>).hexdigest() )

    mode:
      "hap"    明道云官方算法（默认）：
                 AppKey={appKey}&SecretKey={secretKey}&Timestamp={毫秒}
               键名按字母序排列（AppKey < SecretKey < Timestamp），用 & 连接。
               官方文档 apidoc.mingdao.com 的 Go/Python/PHP/Node 示例一致；
               社区帖 bbs.mingdao.net/topic/764 同。
      "legacy" 裸拼接：按 order 把值直接首尾相连，不带键名和分隔符。
               老版本 / 某些私有化部署可能只认这种，保留作为兜底。

    注意：base64 的是 **hexdigest 的 ASCII 文本**，不是 32 字节裸摘要
    （官方 Python 示例就是 base64(sha.hexdigest())，长度 88）。
    """

    def __init__(self, secret_key, app_key, algo="sha256",
                 order=("secret_key", "app_key", "timestamp"),
                 use_timestamp=True, mode="hap", ts_unit="ms",
                 use_hmac=False):
        self.secret_key = secret_key or ""
        self.app_key = app_key or ""
        self.algo = algo
        self.order = tuple(order)
        self.use_timestamp = use_timestamp
        self.mode = mode or "hap"
        self.ts_unit = ts_unit or "ms"
        self.use_hmac = bool(use_hmac)

    def timestamp(self):
        """本次签名使用的时间戳（字符串）。官方要求 13 位毫秒。"""
        if self.ts_unit == "s":
            return str(int(time.time()))
        return str(int(time.time() * 1000))

    def sign_string(self, ts=None):
        """返回待签名的明文（调试 / 自检报告里能看到）。

        ``ts`` 必须与请求里发出去的 timestamp **完全一致**，否则服务端
        复算出来的 sign 对不上——这是 10102 最常见的原因。不传 ts 时
        才现取（仅用于展示明文）。
        """
        if self.mode == "legacy":
            parts = []
            for name in self.order:
                if name == "secret_key":
                    parts.append(self.secret_key)
                elif name == "app_key":
                    parts.append(self.app_key)
                elif name == "timestamp":
                    if self.use_timestamp:
                        parts.append(ts if ts is not None else self.timestamp())
            return "".join(parts)
        if self.mode == "hap_lower":
            s = f"appKey={self.app_key}&secretKey={self.secret_key}"
            if self.use_timestamp:
                s += f"&timestamp={ts if ts is not None else self.timestamp()}"
            return s
        s = f"AppKey={self.app_key}&SecretKey={self.secret_key}"
        if self.use_timestamp:
            s += f"&Timestamp={ts if ts is not None else self.timestamp()}"
        return s

    def make(self, ts=None):
        raw = self.sign_string(ts).encode("utf-8")
        if self.use_hmac:
            # HMAC-SHA256 的十六进制也是 64 位，base64 后同样是 88 位，
            # 光看 sign 长度区分不出来，所以两种都试。
            sig = hmac.new(self.secret_key.encode("utf-8"), raw,
                           hashlib.sha256).hexdigest()
        else:
            sig = hashlib.new(self.algo, raw).hexdigest()
        return base64.b64encode(sig.encode("utf-8")).decode("utf-8")

    def sign_and_ts(self):
        """返回 (sign, 本次用的 timestamp 或 None)。

        调用方要把这个 timestamp 原样放进请求参数里，服务端才能复算。
        """
        ts = self.timestamp() if self.use_timestamp else None
        return self.make(ts), ts


def _cand(mode, desc, order=None, use_ts=True, unit="ms", use_hmac=False):
    """一条候选签名方案。"""
    return {"mode": mode, "order": order, "use_ts": use_ts,
            "unit": unit, "hmac": use_hmac, "desc": desc}


# 自动探测用的候选：按"最可能对"的顺序排，命中即停。
# 每条同时决定三件事：明文怎么拼、带不带 timestamp（带就必须发出去）、
# 以及是 sha256 还是 HMAC-SHA256（两者 hexdigest 都是 64 位，长度区分不了）。
SIGN_CANDIDATES = (
    _cand("hap", "官方：AppKey=..&SecretKey=..&Timestamp=(毫秒) + 传 timestamp"),
    _cand("hap", "官方：AppKey=..&SecretKey=..&Timestamp=(秒) + 传 timestamp",
          unit="s"),
    _cand("hap", "官方键名但不带时间戳：AppKey=..&SecretKey=..", use_ts=False),
    _cand("hap_lower",
          "小写键名：appKey=..&secretKey=..&timestamp=(毫秒)"),
    _cand("hap_lower", "小写键名且不带时间戳：appKey=..&secretKey=..",
          use_ts=False),
    _cand("legacy", "裸拼：secret+appKey+毫秒 + 传 timestamp",
          ("secret_key", "app_key", "timestamp")),
    _cand("legacy", "裸拼：appKey+secret+毫秒 + 传 timestamp",
          ("app_key", "secret_key", "timestamp")),
    _cand("legacy", "裸拼：secret+appKey+秒 + 传 timestamp",
          ("secret_key", "app_key", "timestamp"), unit="s"),
    _cand("legacy", "裸拼：appKey+secret+秒 + 传 timestamp",
          ("app_key", "secret_key", "timestamp"), unit="s"),
    _cand("legacy", "裸拼：毫秒+secret+appKey + 传 timestamp",
          ("timestamp", "secret_key", "app_key")),
    _cand("legacy", "裸拼：secret+appKey（无时间戳）",
          ("secret_key", "app_key"), use_ts=False),
    _cand("legacy", "裸拼：appKey+secret（无时间戳）",
          ("app_key", "secret_key"), use_ts=False),
    _cand("legacy", "HMAC(secret, appKey+毫秒) + 传 timestamp",
          ("app_key", "timestamp"), use_hmac=True),
    _cand("legacy", "HMAC(secret, 毫秒+appKey) + 传 timestamp",
          ("timestamp", "app_key"), use_hmac=True),
    _cand("legacy", "HMAC(secret, appKey)（无时间戳）",
          ("app_key",), use_ts=False, use_hmac=True),
)


# ---------------------------------------------------------------- 值格式化

def norm_key(value):
    """
    判重用的键归一化：去空白、去掉数值被 JSON 化后多出来的 ``.0``。

    为什么需要：Excel 里「工单编号」是文本 ``123``，服务端把它当数值返回
    ``123.0``，直接比字符串永远对不上，整表就会被重复新增一遍。
    """
    s = str(value if value is not None else "").strip()
    if s.endswith(".0") and s[:-2].lstrip("-").isdigit():
        s = s[:-2]
    return s


def format_value(value, ctype=None, digits=None):
    """
    按控件类型把 Python 值转成明道云要的格式：
    - 日期(15)     → "2026-10-26"
    - 日期时间(16) → "2026-10-26 09:30"
    - 时间(46)     → "09:30:00"
    - 数值类       → int/float（``digits`` 给了就保留几位小数）
    - 其他         → 原样（None/空串→None）

    ``digits``：小数位数。Excel 算出来的浮点经常是一串 ``4.364687499997``，
    传上明道云后界面上就是这一长串。给它 2 就存成 4.36；本来就是整数的
    （``100.0``）仍然存成整数 100，不会变成 100.00。
    """
    if value is None:
        return None
    if isinstance(value, str) and value.strip() in ("", "-", "nan", "NaT",
                                                    "None", "null"):
        return None
    if isinstance(value, (datetime, date)):
        if ctype == 15:
            return value.strftime("%Y-%m-%d")
        if ctype == 46:
            return value.strftime("%H:%M:%S")
        if ctype == 16:
            return value.strftime("%Y-%m-%d %H:%M")
        return value.strftime("%Y-%m-%d %H:%M:%S")
    if ctype in NUMBER_TYPES:
        if isinstance(value, str):
            s = value.replace(",", "").strip()
            try:
                value = float(s)
            except ValueError:
                return value
        if isinstance(value, float) and value.is_integer():
            return int(value)
        if digits and isinstance(value, float):
            return round(value, int(digits))
        return value
    if isinstance(value, float) and value != value:   # NaN
        return None
    if isinstance(value, (int, float, bool)):
        return value
    return str(value)


def _normalize_base(base_url):
    """
    把各种写法归一到 /nocode/api：
      http://h:8880/nocode/api/v1/open          → http://h:8880/nocode/api
      http://h:8880/nocode/api/v1/open/app/get  → http://h:8880/nocode/api
      http://h:8880/nocode/api?appKey=..&sign=..→ http://h:8880/nocode/api
      http://h:8880                             → http://h:8880/nocode/api

    末尾多余的 query / #hash / 具体的接口路径都会被剪掉——现场最常见的
    错法就是把文档里「复制」出来的整条地址粘进服务地址框。
    """
    u = (base_url or "").strip()
    # 剪掉 query / fragment：粘贴整条 URL 时 appKey、sign 都在 ? 后面
    for mark in ("?", "#"):
        if mark in u:
            u = u.split(mark, 1)[0]
    u = u.rstrip("/")
    # 剪掉已经拼好的接口路径（/v1/open/app/get、/v2/open/worksheet/xxx …）
    low = u.lower()
    for seg in ("/v1/open", "/v2/open"):
        i = low.find(seg)
        if i >= 0:
            u = u[:i]
            low = u.lower()
            break
    for suffix in ("/v1", "/v2"):
        if u.lower().endswith(suffix):
            u = u[: -len(suffix)]
            break
    if not u.endswith("/nocode/api"):
        if u.endswith("/nocode"):
            u += "/api"
        else:
            u += "/nocode/api"
    return u


def parse_open_url(url):
    """
    拆「明道云接口文档页里点复制拿到的那一整条地址」。

        http://h:8880/nocode/api/v1/open/app/get?appKey=xxx&sign=yyy&timestamp=zzz
        → {"base_url": "http://h:8880/nocode/api",
           "app_key": "xxx", "sign": "yyy", "timestamp": "zzz"}

    拿到 sign 后可以**直接复用**，完全不用自己算——文档/调试台里点
    「复制」的地址本身就是能调通的，这是绕开签名算法最稳的一条路。
    不是这种形状（没有 ? 或没有 appKey/sign）时返回 None。
    """
    u = (url or "").strip()
    if not u or "?" not in u:
        return None
    head, _, query = u.partition("?")
    head = head.split("#", 1)[0]
    try:
        pairs = parse_qsl(query.split("#", 1)[0], keep_blank_values=True)
    except Exception:
        return None
    low = {}
    for k, v in pairs:
        low.setdefault(k.lower(), v)

    def pick(*names):
        for n in names:
            v = low.get(n.lower())
            if v not in (None, ""):
                return v
        return None

    app_key = pick("appKey", "app_key", "appkey")
    sign = pick("sign")
    if not (app_key or sign):
        return None
    return {
        "base_url": head,
        "app_key": app_key,
        "sign": sign,
        "timestamp": pick("timestamp", "ts"),
        "params": dict(pairs),
    }


def mask_secret(value, keep=4):
    """日志里给密钥打码：只留首尾，能对长度、看不出本体。"""
    if not value:
        return "(空)"
    s = str(value)
    if len(s) <= keep * 2:
        return "*" * len(s)
    return f"{s[:keep]}…{s[-keep:]}(共{len(s)}位)"


def mask_sign(value):
    """sign 打码：base64 很长，留前 8 位足够核对是不是同一条。"""
    if not value:
        return "(空)"
    s = str(value)
    return f"{s[:8]}…(共{len(s)}位)" if len(s) > 12 else s



# ---------------------------------------------------------------- 客户端

class MingdaoClient:
    def __init__(self, base_url, app_key, secret_key="", timeout=30, retries=2,
                 session=None, sign_algo="sha256",
                 sign_order=("secret_key", "app_key", "timestamp"),
                 sign_use_timestamp=True, use_control_id=True,
                 option_value_type=1, sign_mode="hap", on_probe=None,
                 sign_hmac=False, sign_ts_unit="ms",
                 fixed_sign=None, fixed_ts=None, round_digits=2,
                 trigger_workflow=False):
        """
        :param base_url: http://mingdao.example.com:8880/nocode/api
                         （填 .../v1/open 或整条带 ?appKey=&sign= 的 URL 也会自动归一）
        :param app_key: 应用 AppKey
        :param secret_key: 签名密钥
        :param sign_mode: "hap"（官方算法，默认）/"legacy"（裸拼接）/
                          "auto"（遇到 10102 自动逐个候选探测，命中即记住）/
                          "paste"（直接用 fixed_sign，不自己算）
        :param fixed_sign: 从文档/调试台「复制」出来的 sign，给了就优先用它
        :param fixed_ts: 与 fixed_sign 配套的 timestamp（没有就传 None）
        :param on_probe: 探测命中后的回调 fn(说明文字)，用来写日志
        :param use_control_id: 查询时只返回 controlId（推荐 True，
                               预过滤/字段映射都按 controlId 匹配）
        :param option_value_type: 单选/多选写入时的 valueType
                                  1=不新增选项（值不在选项里就写空，安全默认）
                                  2=允许自动新增选项（会往工作表里加选项）
        :param round_digits: 数值列保留几位小数（默认 2）。Excel 算出来的
                             4.364687499997 传上去就是这么长一串，取 2 存成
                             4.36；本来整数的仍是整数。<=0 表示不处理。
        :param trigger_workflow: 写入（新增/更新行）时是否触发明道云工作流
                                 （接口 triggerWorkflow 参数，默认 False）。
                                 明道云里「记录新增/更新时」那种工作流，
                                 只有这个开关开着才会被程序写入触发。
        """
        if not app_key:
            raise MingdaoError("appKey 不能为空（界面「明道云」区填写）")
        self.base = _normalize_base(base_url)
        self.app_key = app_key
        self.secret_key = secret_key
        self.fixed_sign = (fixed_sign or "").strip() or None
        self.fixed_ts = (str(fixed_ts).strip() or None) if fixed_ts else None
        self.timeout = timeout
        self.retries = max(0, int(retries))
        self.use_control_id = use_control_id
        self.option_value_type = int(option_value_type or 1)
        try:
            self.round_digits = int(float(round_digits))
        except (TypeError, ValueError):
            self.round_digits = 2
        self.trigger_workflow = bool(trigger_workflow)
        self.session = session or requests.Session()
        self.sign_mode = (sign_mode or "hap").lower()
        if self.fixed_sign:
            self.sign_mode = "paste"
        self.on_probe = on_probe
        self.signer = SignMaker(
            secret_key, app_key, algo=sign_algo,
            order=sign_order or ("secret_key", "app_key", "timestamp"),
            use_timestamp=sign_use_timestamp,
            mode="hap" if self.sign_mode in ("auto", "paste") else self.sign_mode,
            ts_unit=sign_ts_unit, use_hmac=sign_hmac)
        # auto 模式下第一次发请求前先探测；非 auto 不探测（paste 也不需要）
        self.auto_sign = self.sign_mode == "auto"
        self._sign_probed = not self.auto_sign
        self._probing = False
        self._fields_cache = {}
        self._view_cache = {}

    # ---------------- 构造

    @classmethod
    def from_config(cls, config_path):
        with open(config_path, "r", encoding="utf-8") as f:
            cfg = json.load(f)
        return cls.from_dict(cfg)

    @classmethod
    def from_dict(cls, cfg):
        order = cfg.get("sign_order") or ("secret_key", "app_key", "timestamp")
        if isinstance(order, str):
            order = tuple(x.strip() for x in order.split(",") if x.strip())
        return cls(
            base_url=cfg.get("base_url") or
            "http://mingdao.example.com:8880/nocode/api",
            app_key=cfg.get("app_key", ""),
            secret_key=cfg.get("secret_key", ""),
            timeout=cfg.get("timeout", 30),
            retries=cfg.get("retries", 2),
            sign_algo=cfg.get("sign_algo", "sha256"),
            sign_order=order,
            sign_use_timestamp=cfg.get("sign_use_timestamp", True),
            sign_mode=cfg.get("sign_mode") or "hap",
            sign_hmac=cfg.get("sign_hmac", False),
            sign_ts_unit=cfg.get("sign_ts_unit", "ms"),
            fixed_sign=cfg.get("sign_override"),
            fixed_ts=cfg.get("sign_ts_override"),
            use_control_id=cfg.get("use_control_id", True),
            option_value_type=cfg.get("option_value_type", 1),
            round_digits=cfg.get("round_digits", 2),
            trigger_workflow=cfg.get("trigger_workflow", False),
        )

    def to_config(self):
        """导出可存回 mingdao_config.json 的配置。"""
        out = {
            "base_url": self.base,
            "app_key": self.app_key,
            "secret_key": self.secret_key,
            "sign_mode": (self.signer.mode
                          if (self.auto_sign and self._sign_probed)
                          else self.sign_mode),
            "sign_algo": self.signer.algo,
            "sign_order": list(self.signer.order),
            "sign_use_timestamp": self.signer.use_timestamp,
            "sign_hmac": self.signer.use_hmac,
            "sign_ts_unit": self.signer.ts_unit,
            "use_control_id": self.use_control_id,
            "option_value_type": self.option_value_type,
            "trigger_workflow": self.trigger_workflow,
            "timeout": self.timeout,
        }
        if self.fixed_sign:
            out["sign_override"] = self.fixed_sign
            if self.fixed_ts:
                out["sign_ts_override"] = self.fixed_ts
        return out

    # ---------------- 签名探测

    def describe_sign(self):
        """当前签名方式的可读描述（日志/报告用，不含密钥本体）。"""
        if self.fixed_sign:
            ts = f", timestamp={self.fixed_ts}" if self.fixed_ts else ""
            return (f"mode=paste（直接用粘贴来的 sign："
                    f"{mask_sign(self.fixed_sign)}{ts}）")
        return (f"mode={self.signer.mode}, "
                f"明文样例={self._mask_sign(self.signer.sign_string())}")

    def _mask_sign(self, s, keep=6):
        """把明文里的密钥打码，只留首尾，便于对照长度和拼接形状。"""
        if not self.secret_key:
            return s
        sec = self.secret_key
        masked = (sec[:keep] + "*" * max(0, len(sec) - keep * 2) + sec[-keep:]) \
            if len(sec) > keep * 2 else "*" * len(sec)
        return s.replace(sec, masked)

    def probe_sign(self):
        """
        依次试 SIGN_CANDIDATES，第一个不报 10102 的就是服务端认的算法。
        探测结果记在 self.signer 上并回调 on_probe（写日志）。
        paste 模式下不探测（用的是现成的 sign，算不出来也无所谓）。
        """
        if self.fixed_sign:
            self._sign_probed = True
            return "paste"
        if self._probing:
            return self.signer.mode
        self._probing = True
        tried = []
        try:
            for cand in SIGN_CANDIDATES:
                signer = SignMaker(
                    self.secret_key, self.app_key, algo=self.signer.algo,
                    order=cand["order"] or
                    ("secret_key", "app_key", "timestamp"),
                    use_timestamp=cand["use_ts"], mode=cand["mode"],
                    ts_unit=cand["unit"], use_hmac=cand["hmac"])
                desc = cand["desc"]
                self.signer = signer
                try:
                    data = self._request_once("app_info")
                except MingdaoError as e:
                    tried.append(f"{desc} → {e}")
                    if e.code == 10102:
                        continue        # 签名不对，换下一种
                    raise               # AppKey 错/网络错，换算法也没用
                # 通了
                self.signer = signer
                msg = f"签名方式已自动匹配：{desc}"
                tried.append(msg)
                if self.on_probe:
                    self.on_probe(msg)
                return cand["mode"]
            raise MingdaoError(
                f"这个 appKey 存在，但 15 种签名算法全被判「签名不合法」(10102)。\n"
                "（appKey 不存在会报 10101 令牌不存在，所以不是 AppKey 写错）\n\n"
                "逐条结果：\n  "
                + "\n  ".join(tried)
                + f"\n\n请求地址：{self._url('app_info')}"
                + f"\nAppKey：{self.app_key}"
                + f"\nSecretKey：{mask_secret(self.secret_key)}"
                + f"\n签名明文：{self._mask_sign(self.signer.sign_string())}"
                + "\n\n说明：签名算法本身已经覆盖了官方的 "
                "AppKey=..&SecretKey=..&Timestamp=.. 、小写键名、裸拼、"
                "HMAC、带/不带时间戳。全都 10102，只剩两种可能：\n"
                "  1) 这把 SecretKey 不是这个 appKey 的 —— 到应用详情里"
                "「API 开发」重新生成一次 SecretKey 再填；\n"
                "  2) 该部署要求用别的密钥（如组织级密钥 / 用户 token），"
                "不是应用 SecretKey。\n\n"
                "最快的验证办法（绕开算法）：\n"
                "  在明道云接口文档页点「复制」，把整条地址（...?appKey=..&sign=..）"
                "直接粘进「服务地址」框，程序会自动取它的 appKey/sign 直接用，"
                "不再自己算签名。")
        finally:
            self._probing = False
            self._sign_probed = True

    # ---------------- 底层请求

    def _url(self, key):
        method, ver, path = ENDPOINTS[key]
        return f"{self.base}/{ver}/open/{path}"

    def _auth(self):
        """
        鉴权参数：appKey + sign (+ timestamp)。

        三种来源，优先级从高到低：
          1. fixed_sign —— 从文档/调试台「复制」出来的现成 sign（paste 模式），
             能调通的地址本身就带正确答案，不用自己算；
          2. 自动探测命中后的 signer（auto 模式）；
          3. 按配置算（hap / legacy）。

        带 timestamp 的算法必须把**同一个** timestamp 一起发出去：服务端
        拿它复算 sha256，sign 与 timestamp 不同源就是 10102。
        """
        if self.fixed_sign:
            auth = {"appKey": self.app_key, "sign": self.fixed_sign}
            if self.fixed_ts:
                auth["timestamp"] = self.fixed_ts
            return auth
        sign, ts = self.signer.sign_and_ts()
        auth = {"appKey": self.app_key, "sign": sign}
        if ts is not None:
            auth["timestamp"] = ts
        return auth

    def _request(self, key, params=None, payload=None):
        """
        对外入口：
          - paste 模式（用现成 sign）被拒 → 直接给「sign 失效」的指引；
          - auto 模式被拒 → 自动探测一次签名再重发。
        """
        try:
            return self._request_once(key, params, payload)
        except MingdaoError as e:
            if e.code == 10102 and self.fixed_sign:
                raise MingdaoError(
                    "签名被拒（10102）：这串 sign 服务端不认。\n"
                    "常见原因（按概率）：\n"
                    "  1) sign 是给别的应用生成的 —— 换应用必须重新生成\n"
                    "  2) sign 已过期 —— 平台「授权/新建 sign」可能是限时的\n"
                    "  3) AppKey 与这串 sign 不是一对 —— sign 本身不含 appKey，\n"
                    "     必须填生成这串 sign 时用的那个 AppKey\n"
                    "  4) 复制时少了字符 —— 正常 88 位、以 == 结尾\n\n"
                    "处理：回平台重新生成一次 sign，粘到「签名 sign」框再试。",
                    code=10102, response=e.response)
            if (e.code == 10102 and self.auto_sign
                    and not self._sign_probed and not self._probing):
                self.probe_sign()
                return self._request_once(key, params, payload)
            raise

    def _request_once(self, key, params=None, payload=None):
        """
        v1 GET : appKey/sign + 参数在 query
        v2 POST: 业务参数在 body，appKey/sign body+query 各一份（文档示例在 body）
        v2 GET : 全在 query
        """
        method, ver, _path = ENDPOINTS[key]
        url = self._url(key)
        auth = self._auth()

        if method == "GET":
            query = {**auth, **(params or {})}
            body = None
        else:
            query = dict(auth)          # 兜底，个别网关只认 query
            body = {**auth, **(payload or {})}

        last_err = None
        resp = None
        for attempt in range(self.retries + 1):
            try:
                resp = self.session.request(
                    method, url, params=query, json=body,
                    headers={"Content-Type": "application/json"},
                    timeout=self.timeout)
                # 限流/网关错误重试
                if resp.status_code in (429, 502, 503, 504) \
                        and attempt < self.retries:
                    time.sleep(1.5 * (attempt + 1))
                    continue
                break
            except requests.exceptions.RequestException as e:
                last_err = e
                if attempt < self.retries:
                    time.sleep(1.5 * (attempt + 1))
        if resp is None:
            raise MingdaoError(
                f"网络请求失败（{url}，重试 {self.retries} 次）：{last_err}")

        return self._parse(resp, url)

    @staticmethod
    def _parse(resp, url=""):
        if resp.status_code != 200:
            raise MingdaoError(f"HTTP {resp.status_code}（{url}）："
                               f"{resp.text[:300]}", response=resp)
        try:
            data = resp.json()
        except ValueError:
            raise MingdaoError(f"返回不是 JSON（{url}）：{resp.text[:300]}",
                               response=resp)
        if isinstance(data, dict) and data.get("success") is False:
            code = data.get("error_code")
            msg = data.get("error_msg") or ""
            hint = ERR_CODES.get(code, "")
            # 服务端 msg 往往比本地表更简短，hint 更具体时优先用 hint
            desc = hint if (hint and msg and hint.startswith(msg)) else \
                (msg or hint or "未知错误")
            raise MingdaoError(f"业务错误 [{code}] {desc}",
                               code=code, response=resp)
        return data

    # ---------------- 应用 / 工作表

    def get_app_info(self):
        """GET app/get —— 连通性测试 / 拿应用名和分组。"""
        return self._request("app_info")

    def test_connection(self):
        """测连通 + 鉴权，返回应用名（供界面「测试连接」用）。"""
        info = self.get_app_info()
        data = info.get("data") or {}
        name = data.get("name") or "(未命名应用)"
        n = len(self.list_worksheets())
        mode = "paste（用粘贴来的 sign）" if self.fixed_sign else self.signer.mode
        return (f"连接成功：应用「{name}」，共 {n} 个工作表"
                f"（签名方式 {mode}）")

    def list_worksheets(self):
        """解析 app/get → [{worksheet_id, name, alias, section}]。"""
        info = self.get_app_info()
        data = info.get("data") or {}
        out = []

        def walk(sections):
            for sec in sections or []:
                for item in sec.get("items") or []:
                    if item.get("type") == 0:      # 0 = 工作表
                        out.append({
                            "worksheet_id": item.get("id"),
                            "name": item.get("name"),
                            "alias": item.get("alias"),
                            "section": sec.get("name"),
                        })
                walk(sec.get("childSections"))

        walk(data.get("sections"))
        return out

    def get_worksheet_info(self, worksheet_id):
        """POST getWorksheetInfo → data（含 views / controls）。"""
        data = self._request("ws_info",
                             payload={"worksheetId": worksheet_id})
        return data.get("data") or data

    def get_worksheet_fields(self, worksheet_id, refresh=False):
        """
        字段列表：[{control_id, name, type, alias, required, type_name}]
        type 为文档 DataTypeEnum（2 文本 / 6 数值 / 15 日期 / 16 日期时间 …）
        """
        if not refresh and worksheet_id in self._fields_cache:
            return self._fields_cache[worksheet_id]
        info = self.get_worksheet_info(worksheet_id)
        out = []
        for c in info.get("controls") or []:
            cid = c.get("controlId")
            if not cid:
                continue
            try:
                ctype = int(c.get("type"))
            except (TypeError, ValueError):
                ctype = None
            out.append({
                "control_id": cid,
                "name": c.get("controlName") or c.get("alias") or cid,
                "alias": c.get("alias") or "",
                "type": ctype,
                "type_name": CTYPE.get(ctype, str(ctype)),
                "required": c.get("required"),
                "is_title": str(c.get("attribute")) == "1",
            })
        self._fields_cache[worksheet_id] = out
        return out

    def field_type(self, worksheet_id, control_id):
        """查某字段的类型；查不到返回 None。"""
        for f in self.get_worksheet_fields(worksheet_id):
            if f["control_id"] == control_id:
                return f["type"]
        return None

    # ---------------- 字段（列）管理：V3 结构接口

    def _v3_headers(self):
        """
        V3 用请求头鉴权：HAP-Appkey / HAP-Sign / HAP-Time（毫秒时间戳）。
        注意 sign 必须和发出去的时间戳同源，否则服务端复算不出来。
        """
        if self.fixed_sign:
            sign, ts = self.fixed_sign, self.fixed_ts
        else:
            sign, ts = self.signer.sign_and_ts()
        h = {"HAP-Appkey": self.app_key, "HAP-Sign": sign}
        if ts is not None:
            h["HAP-Time"] = str(ts)
        return h

    def _v3_request(self, method, tail, payload=None):
        """
        V3：{base}/v3/app/{tail}。个别私有部署的 V3 仍然吃 v2 的 body 鉴权，
        所以请求头被判 10101/10102 时再用 body 参数重发一次。
        """
        url = f"{self.base}/v3/app/{tail.lstrip('/')}"
        body = dict(payload or {})
        headers = self._v3_headers()
        headers["Content-Type"] = "application/json"

        def send(hdrs, bd):
            last = None
            resp = None
            for attempt in range(self.retries + 1):
                try:
                    resp = self.session.request(
                        method, url, json=bd, headers=hdrs, timeout=self.timeout)
                    if resp.status_code in (429, 502, 503, 504) \
                            and attempt < self.retries:
                        time.sleep(1.5 * (attempt + 1))
                        continue
                    break
                except requests.exceptions.RequestException as e:
                    last = e
                    if attempt < self.retries:
                        time.sleep(1.5 * (attempt + 1))
            if resp is None:
                raise MingdaoError(f"网络请求失败（{url}）：{last}")
            return self._parse(resp, url)

        try:
            return send(headers, body)
        except MingdaoError as e:
            if e.code in (10101, 10102):
                # 私有部署的 V3 也可能吃 v2 的 body 鉴权：把 appKey/sign
                # 放进 body 再试一次。paste 模式没有 SecretKey、算不出
                # HAP-Sign 头，这是唯一可能走通的路，不能跳过。
                retry_body = {**self._auth(), **body}
                return send({"Content-Type": "application/json"}, retry_body)
            raise

    def _post_url(self, url, body):
        """任意路径的 JSON POST（带限流重试），用于接口兼容性兜底。"""
        last, resp = None, None
        for attempt in range(self.retries + 1):
            try:
                resp = self.session.request(
                    "POST", url, json=body,
                    headers={"Content-Type": "application/json"},
                    timeout=self.timeout)
                if resp.status_code in (429, 502, 503, 504) \
                        and attempt < self.retries:
                    time.sleep(1.5 * (attempt + 1))
                    continue
                break
            except requests.exceptions.RequestException as e:
                last = e
                if attempt < self.retries:
                    time.sleep(1.5 * (attempt + 1))
        if resp is None:
            raise MingdaoError(f"网络请求失败（{url}）：{last}")
        return self._parse(resp, url)

    @staticmethod
    def _v3_field_payload(field, numeric_type=False):
        t = field.get("type") or "Text"
        if numeric_type:
            t = V3_TYPE_CODE.get(t, 2)
        out = {"name": str(field.get("name") or "")[:50],
               "type": t,
               "required": bool(field.get("required", False))}
        if (field.get("type") or "") == "Number" and field.get("precision"):
            out["precision"] = int(field["precision"])
        return out

    def add_fields(self, worksheet_id, fields, log=None):
        """
        在工作表上新增字段（列）。fields 每项：
            {"name": "区县", "type": "Text"/"Number"/"Date"/"DateTime",
             "precision": 2（仅 Number）}

        先试 POST /v3/app/worksheets/{id}/structure，再试旧写法
        POST /v3/app/worksheets/{id}；类型名不认时改用数字代码（2/6/15/16）。
        返回服务端 data；同时清掉字段缓存，调用方重新 get_worksheet_fields。
        """
        if not (worksheet_id or "").strip():
            raise MingdaoError("未选择目标工作表")
        payloads = [f for f in (fields or []) if (f.get("name") or "").strip()]
        if not payloads:
            return None

        tails = (f"worksheets/{worksheet_id}/structure",
                 f"worksheets/{worksheet_id}")
        errs, last = [], None
        auth_bad = False

        def _done(data):
            self._fields_cache.pop(worksheet_id, None)
            if log:
                log(f"已在工作表上新增 {len(payloads)} 个字段")
            return data.get("data") if isinstance(data, dict) else data
        for numeric in (False, True):
            body = {"addFields": [self._v3_field_payload(f, numeric)
                                  for f in payloads]}
            path_errs = []
            for tail in tails:
                try:
                    data = self._v3_request("POST", tail, body)
                except MingdaoError as e:
                    last = e
                    errs.append(f"{tail}（{'数字' if numeric else '名称'}类型）: {e}")
                    if e.code in (10101, 10102, 10005):
                        # 鉴权/权限不通：在 V3 上换写法没用，去 v2 兜底试
                        auth_bad = True
                        break
                    path_errs.append(e)
                    continue
                return _done(data)
            if auth_bad:
                break
            # 两条路径都 404/405：路径本身不对，换类型名也没用
            if path_errs and all(e.code is None for e in path_errs):
                break

        # V3 全败 → 试 v2 风格路径。这套部署的 v2 鉴权已验证可用（能拉
        # 工作表/字段），个别私有部署只在 v2 下开放「建字段」，值得一试。
        for tail in ("v2/open/worksheet/addFields",
                     "v2/open/worksheet/addField"):
            url = f"{self.base}/{tail}"
            for numeric in (False, True):
                one = [self._v3_field_payload(f, numeric) for f in payloads]
                body = {**self._auth(), "worksheetId": worksheet_id,
                        "fields": one, "addFields": one}
                try:
                    return _done(self._post_url(url, body))
                except MingdaoError as e:
                    errs.append(
                        f"{tail}（{'数字' if numeric else '名称'}类型）: {e}")
                    if e.code is None:
                        break            # 路径不存在，换下一条

        raise MingdaoError(
            "新增字段失败：该部署可能没开放「建字段」接口，"
            "或者这个 AppKey 没有「修改表结构」权限。\n  "
            + "\n  ".join(errs[-6:])
            + "\n\n绕开办法：先在明道云里手工建好这些字段（名字与 Excel 表头一致），"
              "再跑一次即可自动对上。")

    def get_views(self, worksheet_id):
        """
        视图列表：[{view_id, name}]（文档里 viewId 是一串真实视图：
        「全部」「昌乐」「昌乐-待反馈」…，getFilterRows 必须带）。
        """
        info = self.get_worksheet_info(worksheet_id)
        out = []
        for v in info.get("views") or []:
            vid = v.get("viewId") or v.get("id")
            if vid:
                out.append({"view_id": vid, "name": v.get("name") or vid})
        return out

    def get_view_id(self, worksheet_id, prefer="全部"):
        """
        取视图 ID：优先名字含「全部」的（数据最全），否则第一个。
        也接受别名/名字作为 prefer。
        """
        key = (worksheet_id, prefer)
        if key in self._view_cache:
            return self._view_cache[key]
        views = self.get_views(worksheet_id)
        vid = ""
        if prefer:
            for v in views:
                if prefer in (v["name"] or "") or prefer == v["view_id"]:
                    vid = v["view_id"]
                    break
        if not vid and views:
            vid = views[0]["view_id"]
        self._view_cache[key] = vid
        return vid

    @staticmethod
    def _extract_rows(data):
        """统一成行列表。"""
        if isinstance(data, list):
            return data
        if isinstance(data, dict):
            d = data.get("data", data)
            if isinstance(d, dict):
                for k in ("rows", "list", "items"):
                    if isinstance(d.get(k), list):
                        return d[k]
            for k in ("rows", "list", "items"):
                if isinstance(data.get(k), list):
                    return data[k]
        return []

    @staticmethod
    def _extract_total(data):
        d = (data or {}).get("data", data) or {}
        try:
            return int(d.get("total"))
        except (TypeError, ValueError, AttributeError):
            return None

    # ---------------- 行查询

    def get_rows(self, worksheet_id, view_id=None, page_index=1,
                 page_size=100, filters=None, list_type=1):
        """
        查一页行。viewId 不传就取第一个视图；listType=1 才拿全量数据。
        """
        payload = {
            "worksheetId": worksheet_id,
            "viewId": view_id if view_id is not None
            else self.get_view_id(worksheet_id),
            "pageSize": min(int(page_size), 1000),
            "pageIndex": int(page_index),
            "listType": list_type,
        }
        if self.use_control_id:
            payload["useControlId"] = True
        if filters:
            payload["filters"] = filters
        data = self._request("rows", payload=payload)
        return self._extract_rows(data)

    def get_rows_total(self, worksheet_id, view_id=None, filters=None):
        payload = {"worksheetId": worksheet_id,
                   "viewId": view_id if view_id is not None
                   else self.get_view_id(worksheet_id)}
        if filters:
            payload["filters"] = filters
        data = self._request("rows_total", payload=payload)
        d = data.get("data", data)
        try:
            return int(d)
        except (TypeError, ValueError):
            return None

    def fetch_rows(self, worksheet_id, page_size=500, max_pages=1000,
                   log=print):
        """分页拉全表（pageSize 文档上限 1000）。"""
        rows = []
        for page in range(1, max_pages + 1):
            batch = self.get_rows(worksheet_id, page_index=page,
                                  page_size=page_size)
            if not batch:
                break
            rows.extend(batch)
            if log:
                log(f"明道云[{worksheet_id}] 第 {page} 页 {len(batch)} 行，"
                    f"累计 {len(rows)} 行")
            if len(batch) < page_size:
                break
        return rows

    def find_row_by_key(self, worksheet_id, control_id, value,
                        data_type=None):
        """
        按关键字段精确找一行（返回 dict 或 None）。
        先用 filters(Eq) 查，查不到再分页兜底（有些字段类型不支持筛选）。
        """
        key = format_value(value, data_type)
        if key in (None, ""):
            return None
        filters = [{
            "controlId": control_id,
            "dataType": data_type or 2,
            "spliceType": 1,
            "filterType": 2,        # 2 = Eq 是（等于）
            "value": str(key),
        }]
        try:
            rows = self.get_rows(worksheet_id, filters=filters, page_size=100)
            for row in rows:
                got = self._row_field(row, control_id)
                if got is not None and str(got).strip() == str(key).strip():
                    return row
            if rows:
                return rows[0]
        except MingdaoError:
            pass

        # 兜底：全表分页找（字段不支持筛选时）
        for row in self.fetch_rows(worksheet_id, log=None):
            got = self._row_field(row, control_id)
            if got is not None and str(got).strip() == str(key).strip():
                return row
        return None

    def fetch_rows_with_index(self, worksheet_id, key_control_id,
                              value_control_id=None, log=print):
        """
        一次拉全表，返回 (index, rows)：
          index: {关键字段值: 手填字段值 或 _EXISTS}
          rows : 原始行列表（供「明道云多出字段并入生成表」用）
        """
        index = {}
        rows = []
        for row in self.fetch_rows(worksheet_id, log=log):
            rows.append(row)
            k = self._row_field(row, key_control_id)
            if k in (None, ""):
                continue
            k = str(k).strip()
            if value_control_id:
                v = self._row_field(row, value_control_id)
                index[k] = None if v in (None, "") else str(v).strip()
            else:
                index[k] = _EXISTS
        return index, rows

    def fetch_row_index(self, worksheet_id, key_control_id,
                        value_control_id=None, log=print):
        index, _rows = self.fetch_rows_with_index(
            worksheet_id, key_control_id, value_control_id, log=log)
        return index

    def fetch_rowid_index(self, worksheet_id, key_control_id, log=None,
                          stats=None):
        """
        一次拉全表，返回 {关键字段值: rowId}。

        明细上传逐行 upsert 时，如果每行都去问一次服务端「这行在不在」，
        上千行就是上千次请求；先整表拉一次建索引，判重全在内存里做。

        ``stats`` 传一个 dict 进来，会填上 ``rows``（表里一共多少行）和
        ``with_key``（有键值的行数）—— 这两个数一样就是正常；表里有行但
        with_key=0 说明关键字段整列是空的，判重必然失效。
        """
        index = {}
        dup = 0
        total = 0
        for row in self.fetch_rows(worksheet_id, log=log):
            total += 1
            k = self._row_field(row, key_control_id)
            rid = row.get("rowid") or row.get("rowId")
            if k in (None, ""):
                # 没有键值的行判重根本看不见它们 —— 一致模式要单独记下来
                if stats is not None and rid:
                    stats.setdefault("keyless_ids", []).append(rid)
                continue
            if not rid:
                continue
            nk = norm_key(k)
            if nk in index:
                dup += 1
                continue
            index[nk] = rid
        if stats is not None:
            stats["rows"] = total
            stats["with_key"] = len(index)
        if log and dup:
            log(f"注意：明道云上有 {dup} 行关键字段重复，判重按第一条算")
        return index

    # ---------------- 写入

    @staticmethod
    def _first_rowid(resp):
        """从 addRow 的返回里捞 rowId。

        服务端可能回字符串、{rowId:..}、或它们的列表 —— 三种都认，
        捞不到就返回空串（调用方据此跳过校验，绝不因此写不进去）。
        """
        data = resp.get("data") if isinstance(resp, dict) else resp
        if isinstance(data, str):
            return data.strip()
        if isinstance(data, dict):
            return str(data.get("rowId") or data.get("rowid") or "").strip()
        if isinstance(data, list) and data:
            return MingdaoClient._first_rowid(data[0])
        return ""

    def get_row_by_id(self, worksheet_id, row_id):
        """按 rowId 读回一行（写完核对用）。读不到返回 {}。"""
        row_id = str(row_id or "").strip()
        if not row_id:
            return {}
        params = {"worksheetId": worksheet_id, "rowId": row_id}
        try:
            data = self._request("row_detail", params=params)
        except MingdaoError:
            data = self._request("row_detail_post", payload=params)
        got = data.get("data") if isinstance(data, dict) else None
        return got if isinstance(got, dict) else {}

    def _probe_new_row(self, worksheet_id, controls, key_control_id,
                       log=print, pending=0):
        """
        先只写 1 行、立刻读回来核对：这些字段真的落地了吗？

        为什么要多这两个请求：明道云对「公式 / 自动编号 / 汇总 / 关联 / 子表」
        这类字段**收不下值，但也不报错** —— 行照样建好，那个字段就是空的。
        等 2845 行全写完才发现，等于往表里倒了一整批没有判重字段的空记录，
        而且下一轮判重还是全落空、继续重复灌。

        所以拿第一行试水：值没落地当场停，最多脏一行。

        只有「判重字段没落地」才抛 MingdaoError（那是必须停的）；别的字段
        没落地只提示一句，不影响继续写 —— 少一列总比一行都不写强。
        """
        sent = self._fill_controls(worksheet_id, controls)
        want = [(it["controlId"], it["value"]) for it in sent
                if it.get("value") not in (None, "")]
        if not want:
            return

        rid = self._first_rowid(self.add_row(worksheet_id, controls))
        if not rid:
            if log:
                log("提示：新增接口没回 rowId，跳过写后校验")
            return
        try:
            row = self.get_row_by_id(worksheet_id, rid)
        except Exception as e:
            if log:
                log(f"提示：读回刚写的那一行失败（{e}），跳过写后校验")
            return
        if not row:
            if log:
                log("提示：读回刚写的那一行是空的，跳过写后校验")
            return

        lost = []
        for cid, val in want:
            got = self._row_field(row, cid)
            if norm_key(got) == norm_key(val):
                continue
            lost.append((cid, val, got))
        if not lost:
            return

        key_lost = [x for x in lost if x[0] == str(key_control_id or "")]
        if not key_lost:
            # 非判重字段丢了：提醒一句就好，数据还是要写
            if log:
                nm = self._field_name(worksheet_id, lost[0][0]) or lost[0][0]
                log(f"⚠ 刚写的行里有 {len(lost)} 个字段是空的"
                    f"（例如「{nm}」：发出去「{lost[0][1]}」，读回来是空）。"
                    f"这些字段在明道云上多半是公式/自动编号/关联类型，"
                    f"API 写不进去也不报错，需要的话改成可写字段。")
            return

        cid, val, got = key_lost[0]
        name = self._field_name(worksheet_id, cid) or cid
        show = got if got not in (None, "") else "空"
        tail = (f"这一行已经建在明道云上了，确认后可以删掉；"
                f"剩下的 {pending} 行这次一行都没写。"
                if pending else
                "这一行已经建在明道云上了，确认后可以删掉。")
        raise MingdaoError(
            f"判重字段「{name}」写不进明道云 —— 这样写进去的行等于没有判重"
            f"依据，已经停下来没继续写。\n"
            f"刚试写的那一行（rowId={rid}）：发出去的是「{val}」，"
            f"读回来是「{show}」。{tail}\n\n"
            f"值被丢掉的原因，按可能性排：\n"
            f"  1) 这个字段不是「单行文本 / 数值」这类可写字段 —— 公式、"
            f"自动编号、汇总、关联、子表 都是 API 写不进去的，\n"
            f"     服务端不报错，只是不接收；\n"
            f"  2) 列映射选到了另一个同名字段（表里有两个「{name}」）；\n"
            f"  3) 字段被设成只读，或这个 API 账号没有该字段的编辑权限。\n\n"
            f"先在明道云打开这张表看一眼「{name}」的字段类型，"
            f"确认是可写字段再跑。")

    def _fill_controls(self, worksheet_id, controls, ctype_map=None):
        """按字段类型格式化值，丢掉空值；单选/多选补 valueType。"""
        types = dict(ctype_map or {})
        if not types:
            try:
                types = {f["control_id"]: f["type"]
                         for f in self.get_worksheet_fields(worksheet_id)}
            except MingdaoError:
                types = {}
        out = []
        for c in controls or []:
            cid = c.get("controlId") or c.get("control_id")
            if not cid:
                continue
            ctype = types.get(cid)
            val = format_value(c.get("value"), ctype,
                               digits=getattr(self, "round_digits", None))
            if val is None:
                continue
            item = {"controlId": cid, "value": val}
            # 单选(11)/多选(10)：valueType=1 不新增选项，2 允许自动新增
            if ctype in (10, 11) or c.get("valueType"):
                item["valueType"] = int(c.get("valueType")
                                        or self.option_value_type)
            out.append(item)
        return out

    def _tw(self, trigger_workflow):
        """解析 triggerWorkflow：None = 用实例上的默认（配置里的开关）。"""
        if trigger_workflow is None:
            return bool(getattr(self, "trigger_workflow", False))
        return bool(trigger_workflow)

    def add_row(self, worksheet_id, controls, trigger_workflow=None):
        """POST addRow → rowId"""
        return self._request("add_row", payload={
            "worksheetId": worksheet_id,
            "controls": self._fill_controls(worksheet_id, controls),
            "triggerWorkflow": self._tw(trigger_workflow),
        })

    def add_rows(self, worksheet_id, rows, trigger_workflow=None,
                 return_row_ids=True, batch_size=100):
        """
        批量新增。rows 是 [[{"controlId":..,"value":..}, ...], ...]
        按 batch_size 分批，避免单次请求过大。
        """
        results = []
        rows = list(rows or [])
        for i in range(0, len(rows), batch_size):
            chunk = [self._fill_controls(worksheet_id, r)
                     for r in rows[i:i + batch_size]]
            results.append(self._request("add_rows", payload={
                "worksheetId": worksheet_id,
                "rows": chunk,
                "triggerWorkflow": self._tw(trigger_workflow),
                "returnRowIds": return_row_ids,
            }))
        return results

    def edit_row(self, worksheet_id, row_id, controls,
                 trigger_workflow=None):
        """POST editRow"""
        return self._request("edit_row", payload={
            "worksheetId": worksheet_id,
            "rowId": row_id,
            "controls": self._fill_controls(worksheet_id, controls),
            "triggerWorkflow": self._tw(trigger_workflow),
        })

    def edit_rows(self, worksheet_id, row_ids, controls,
                  trigger_workflow=None, batch_size=100):
        """
        批量更新：把同一组字段值写到多个 rowId 上。
        文档里 editRows 支持 controls（多字段）；不同行值不同就走 addRows 不行，
        需要逐行 editRow —— 这里提供 rows 形式自动按行调用。
        """
        results = []
        row_ids = list(row_ids or [])
        for i in range(0, len(row_ids), batch_size):
            results.append(self._request("edit_rows", payload={
                "worksheetId": worksheet_id,
                "rowIds": row_ids[i:i + batch_size],
                "controls": self._fill_controls(worksheet_id, controls),
                "triggerWorkflow": self._tw(trigger_workflow),
            }))
        return results

    def delete_row(self, worksheet_id, row_ids, thorough=False):
        if isinstance(row_ids, str):
            row_ids = [row_ids]
        return self._request("delete_row", payload={
            "worksheetId": worksheet_id,
            "rowId": ",".join(row_ids),
            "thoroughDelete": thorough,
        })

    def upsert_row(self, worksheet_id, key_control_id, key_value, controls,
                   trigger_workflow=None, data_type=None):
        """
        按关键字段「有则改、无则建」（每日通报一条记录的典型用法）。
        :return: (action, response)，action = "updated" / "created"
        """
        if data_type is None:
            data_type = self.field_type(worksheet_id, key_control_id)
        row = self.find_row_by_key(worksheet_id, key_control_id, key_value,
                                   data_type=data_type)
        # 汇总上传走的是这条路（一条一行），以前直接把原值丢给接口，
        # 于是「数值列保留 2 位」只在明细上传生效、汇总那张表照样是一长串。
        # 统一在这里过一遍：按字段类型格式化（数值取位、日期成形、空值丢掉）。
        try:
            controls = self._fill_controls(worksheet_id, controls)
        except MingdaoError:
            pass          # 拉不到字段定义就原样传，不能因为这个写不进去
        if row:
            row_id = row.get("rowid") or row.get("rowId")
            if not row_id:
                raise MingdaoError(f"匹配到行但取不到 rowId：{row}")
            return "updated", self.edit_row(worksheet_id, row_id, controls,
                                            self._tw(trigger_workflow))
        return "created", self.add_row(worksheet_id, controls,
                                       self._tw(trigger_workflow))

    def _index_and_stats(self, worksheet_id, key_control_id, log=None):
        """拉索引 + 统计（表里多少行、有键值的多少、没键值的 rowId）。"""
        st = {}
        try:
            idx = self.fetch_rowid_index(worksheet_id, key_control_id,
                                         log=log, stats=st)
        except TypeError:
            # 老替身/老子类没有 stats 参数：退化成只有索引
            idx = self.fetch_rowid_index(worksheet_id, key_control_id,
                                         log=log)
            st["rows"] = st["with_key"] = len(idx)
        return idx, st

    def _field_name(self, worksheet_id, control_id):
        """controlId → 字段中文名（只为把话说清楚，取不到就算了）。"""
        try:
            for f in self.get_worksheet_fields(worksheet_id):
                if f.get("control_id") == control_id:
                    return f.get("name") or ""
        except Exception:
            pass
        return ""

    def _keyless_msg(self, worksheet_id, key_control_id, rows):
        """「表里有行、判重字段却全空」时给用户看的说明。

        这种情况不是程序读错了，是明道云那边这一列压根没值：判重全部落空，
        再写下去就是每跑一次多一整批重复行。
        """
        name = self._field_name(worksheet_id, key_control_id)
        who = f"「{name}」" if name else f"controlId={key_control_id}"
        return (
            f"明道云这张工作表已经有 {rows} 行，但判重字段 {who} 一行值都没有，"
            f"没法判断哪行是哪行 —— 这次一行都没写，也没有新增。\n\n"
            f"再写下去只会又新增 {rows} 行重复数据（之前就是这么重复的）。"
            f"多半是下面三种情况之一：\n"
            f"1. 这个字段在明道云上是「自动编号 / 公式 / 关联记录」这类只读字段，"
            f"写不进去、读出来也永远是空；判重得换成一个能写的字段"
            f"（比如「工单编号」建成单行文本）；\n"
            f"2. 列映射里「工单编号」对着的字段不是这张表的（换过工作表、"
            f"复制过上传目标，映射还是上一张表的）。回程序里重新点一次"
            f"「按表头自动匹配」；\n"
            f"3. 之前那批数据是在成品表还没算出「工单编号」时传上去的，"
            f"历史行本来就没有键值 —— 先把那批空行删掉再传。\n\n"
            f"确实要从零灌一张空表：在上传目标里勾掉这个检查"
            f"（配置项 detail.allow_keyless = true）。")

    def upsert_rows(self, worksheet_id, key_control_id, rows,
                    trigger_workflow=None, log=print,
                    on_existing="update", preindex_above=30,
                    allow_keyless=False):
        """
        批量写入明细行。

        :param on_existing: "update"（默认）有则改、无则增
                            "skip" 已存在的行原样不动，只新增新行
                                   —— 明道云上的行常常被人手填了处理结果，
                                   重跑一遍不该把这些手填内容覆盖掉
        :param preindex_above: 待写行数达到这个值就先整表拉一次建索引，
                               把「每行问一次」降成「整表拉一次」
        :param allow_keyless: 明道云上「有行但关键字段整列是空的」时是否照写。
                              默认 False —— 那种情况判重必然全部落空，接着写
                              就是每跑一次多一整批重复行（实测 2845 行×2）。
                              确实要从零灌数据再传 True。
        :return: {"created", "updated", "skipped", "exists"}
                 skipped = 关键值为空没写的，exists = 已存在按设置跳过的
        """
        data_type = self.field_type(worksheet_id, key_control_id)
        to_add = []
        stat = {"created": 0, "updated": 0, "skipped": 0, "exists": 0}
        skip_existing = str(on_existing or "").strip().lower() == "skip"

        index = None
        pending = [r for r in rows if r.get("key") not in (None, "")]
        if len(pending) >= max(1, int(preindex_above)):
            try:
                index, st = self._index_and_stats(worksheet_id,
                                                  key_control_id, log=log)
                if log:
                    log(f"已预读明道云现有 {len(index)} 行，改为内存判重"
                        f"（{'已存在的跳过' if skip_existing else '有则改'}）")
                # 表里明明有行，却一行键值都读不到 → 判重全落空，
                # 接着写就是每跑一次多一整批重复行。宁可整批中止。
                if (st.get("rows") and not st.get("with_key")
                        and not allow_keyless):
                    raise MingdaoError(self._keyless_msg(
                        worksheet_id, key_control_id, st["rows"]))
            except MingdaoError:
                raise
            except Exception as e:
                # 预读只是提速手段，拿不到就退回逐行查，绝不能因此整批不写
                index = None
                if log:
                    log(f"预读现有行失败，回落逐行查询：{e}")

        for item in rows:
            key = item.get("key")
            controls = item.get("controls") or []
            if key in (None, ""):
                stat["skipped"] += 1
                continue
            if index is not None:
                row_id = index.get(norm_key(key))
            else:
                row = self.find_row_by_key(worksheet_id, key_control_id, key,
                                           data_type=data_type)
                row_id = (row.get("rowid") or row.get("rowId")) if row else None
            if row_id:
                if skip_existing:
                    stat["exists"] += 1
                    continue
                self.edit_row(worksheet_id, row_id, controls,
                              self._tw(trigger_workflow))
                stat["updated"] += 1
            else:
                to_add.append(controls)
                stat["created"] += 1
            if log and (stat["created"] + stat["updated"]) % 50 == 0:
                log(f"明道云 {worksheet_id} 进度：新增 {stat['created']}，"
                    f"更新 {stat['updated']}")
        if to_add:
            # 先拿第一行试水：写进去、读回来、核对字段真的落地了没有。
            # 判重字段写不进去就当场停 —— 否则这一批全是「没有判重依据」的
            # 空行，下一轮还会被判成新数据再灌一批，越滚越多。
            rest = to_add
            try:
                self._probe_new_row(worksheet_id, to_add[0], key_control_id,
                                    log=log, pending=len(to_add) - 1)
                rest = to_add[1:]          # 第一行已经写进去了
            except MingdaoError:
                raise
            except Exception as e:
                # 校验只是附加保险，它自己出问题绝不能拦住正常写入
                if log:
                    log(f"提示：写前校验没做成（{e}），照原样批量写")
            if rest:
                self.add_rows(worksheet_id, rest, self._tw(trigger_workflow))
        if log:
            log(f"明道云 {worksheet_id} 完成：新增 {stat['created']} 行，"
                f"更新 {stat['updated']} 行，"
                f"已存在跳过 {stat['exists']} 行，"
                f"无关键值跳过 {stat['skipped']} 行")
        return stat

    def delete_missing_rows(self, worksheet_id, key_control_id, keep_keys,
                            log=print, max_ratio=0.5, thorough=False,
                            batch=20, dry_run=False, delete_keyless=True):
        """
        把明道云上「生成表里已经没有的行」删掉，让工作表与生成表保持一致。

        这是「一致模式」的删除半边：写入还是走 ``upsert_rows``（有则改/跳过），
        写完再按关键字段对齐 —— 生成表里没有的行才删，同一行里其它字段
        （别人手填的处理结果等）一个字都不动。

        :param keep_keys: 生成表里的关键字段值（可迭代，内部归一化后比对）
        :param max_ratio: 单次删除量占现有行数的上限，超了整个中止、一行不删。
                          多半是 sheet / 起始行 / 关键列配错了，宁可不删。
                          <=0 表示不限制。
        :param thorough: True = 彻底删除；False = 进回收站（默认，能找回来）
        :param dry_run: True 只统计不删（预演）
        :param delete_keyless: 没有关键字段值的历史行也删掉（默认 True）。
                               判重看不见这些行，留着就永远跟生成表对不上。
                               仅当「表里至少有一行能读到键值」时才动手 ——
                               整表读不到键值说明是字段类型/映射配错了，
                               那种情况一行都不删。
        :return: {"existing", "deleted", "to_delete", "rows", "keyless",
                  "aborted", "reason"}
        """
        stat = {"existing": 0, "deleted": 0, "to_delete": 0,
                "rows": 0, "aborted": False, "reason": ""}
        keep = set()
        for k in (keep_keys or []):
            nk = norm_key(k)
            if nk:
                keep.add(nk)

        # 整表拉一次拿 {关键值: rowId}，判重全在内存里做
        index, st = self._index_and_stats(worksheet_id, key_control_id,
                                          log=log)
        stat["existing"] = len(index)
        stat["rows"] = st.get("rows", len(index))
        extra = [(k, rid) for k, rid in index.items() if k not in keep]

        # 没有键值的历史行：判重看不见它们，留着就永远「对不上」。
        # 生成表那一边每行都有键值（sync_keys 全空会在上层直接报错），
        # 所以这些行不可能是同一行 —— 一致模式下一起删。
        keyless = list(st.get("keyless_ids") or [])
        stat["keyless"] = len(keyless)
        if keyless and delete_keyless:
            if st.get("with_key"):
                # 只有「读得到键值」时才敢删：证明这个字段本身是可读的。
                # 整表读不到键值是配置/字段类型的问题，那种情况一行都不能删。
                extra += [("", rid) for rid in keyless]
            elif log:
                name = self._field_name(worksheet_id, key_control_id)
                who = f"「{name}」" if name else f"controlId={key_control_id}"
                log(f"注意：明道云有 {len(keyless)} 行没有 {who} 的值。"
                    f"但整张表一行键值都读不到，没法确定是不是同一批数据，"
                    f"这些行这次不删。")
        stat["to_delete"] = len(extra)
        if not extra:
            if log:
                if stat["rows"] and not stat["existing"]:
                    # 表里有行、但一行键值都读不到 → 不是「没有多余行」，
                    # 是压根没法比对。说清楚，别让人以为已经对齐了。
                    name = self._field_name(worksheet_id, key_control_id)
                    who = f"「{name}」" if name else f"controlId={key_control_id}"
                    log(f"⚠ 一致性检查没法做：明道云这张表有 {stat['rows']} 行，"
                        f"但判重字段 {who} 一行值都没有。这些行是不是该删"
                        f"无从判断，本次一行都没删 —— 先把这个字段的值补上"
                        f"（见上面写入时的提示）。")
                else:
                    log(f"一致性检查：明道云 {len(index)} 行都在生成表里，"
                        f"不需要删除")
            return stat

        ratio = len(extra) / max(1, stat["rows"])
        # 小数据量（<=20 行）不套比例保护：3 行删 2 行也是正常业务
        if max_ratio and max_ratio > 0 and len(extra) > 20 and ratio > max_ratio:
            stat["aborted"] = True
            stat["reason"] = (f"要删 {len(extra)} 行，占现有 {len(index)} 行的 "
                              f"{ratio:.0%}，超过安全上限 {max_ratio:.0%}")
            if log:
                log(f"⚠ {stat['reason']}，本次一行都没删。"
                    f"先确认「源 sheet / 起始行 / 关键字段」是不是配错了；"
                    f"确实要删就把「最多删除」调大或填 0（不限制）")
            return stat

        if log:
            kl = stat.get("keyless") or 0
            extra_note = (f"（其中 {kl} 行没有关键字段值，是以前传空的）"
                          if kl and kl <= len(extra) else "")
            log(f"一致性检查：明道云 {stat['rows']} 行里有 {len(extra)} 行"
                f"跟生成表对不上{extra_note} → "
                + ("试运行，不实际删除" if dry_run else
                   ("彻底删除" if thorough else "删除（进回收站，可恢复）")))
        if dry_run:
            return stat

        ids = [rid for _k, rid in extra]
        step = max(1, int(batch))
        for i in range(0, len(ids), step):
            chunk = ids[i:i + step]
            self.delete_row(worksheet_id, chunk, thorough=thorough)
            stat["deleted"] += len(chunk)
            if log and (stat["deleted"] % 100 == 0 or stat["deleted"] == len(ids)):
                log(f"  已删除 {stat['deleted']}/{len(ids)} 行")
        return stat

    # ---------------- 取值

    @staticmethod
    def _row_field(row, control_id, alias=None):
        """
        取行内字段值。文档返回是「控件id/别名」直接作为 key，
        也兼容 controls 列表 / fields 字典结构。
        """
        if not isinstance(row, dict):
            return None
        for key in (control_id, alias):
            if key and key in row:
                return row[key]
        for key in ("controls", "fields", "formData"):
            nested = row.get(key)
            if isinstance(nested, dict):
                for k in (control_id, alias):
                    if k and k in nested:
                        return nested[k]
            if isinstance(nested, list):
                for item in nested:
                    if (isinstance(item, dict)
                            and item.get("controlId") == control_id):
                        return item.get("value")
        return None

    @staticmethod
    def row_values(row):
        """把一行里的业务字段拍平（剔除系统字段），供「多出字段」用。"""
        SYS = {"rowid", "rowId", "ctime", "utime", "caid", "uaid", "ownerid",
               "controls", "fields", "formData"}
        if not isinstance(row, dict):
            return {}
        return {k: v for k, v in row.items() if k not in SYS}


# ---------------------------------------------------------------- 命令行自检

def main():
    parser = argparse.ArgumentParser(
        description="明道云 API 客户端自检（内网运行）")
    parser.add_argument("--config", default="mingdao_config.json")
    parser.add_argument("--worksheet", default=None,
                        help="打印指定工作表的字段结构")
    parser.add_argument("--sign-debug", action="store_true",
                        help="只算 sign，不发请求")
    args = parser.parse_args()

    md = MingdaoClient.from_config(args.config)

    if args.sign_debug:
        print("base =", md.base)
        print("sign =", md.signer.make())
        print("返回 10102 说明拼接串不对，改 config 的 "
              "sign_order / sign_use_timestamp 再试")
        return 0

    print(f"[1/3] 获取应用信息 {md._url('app_info')} ...")
    info = md.get_app_info()
    data = info.get("data") or {}
    print(f"     -> 应用: {data.get('name')} (appId={data.get('appId')})")

    print("[2/3] 列出工作表 ...")
    sheets = md.list_worksheets()
    for s in sheets:
        print(f"     - {s['name']} | alias={s['alias']} | id={s['worksheet_id']}")

    target = args.worksheet or (sheets[0]["worksheet_id"] if sheets else None)
    if target:
        print(f"[3/3] 字段结构 worksheetId={target}")
        print(f"     视图 viewId = {md.get_view_id(target)}")
        for f in md.get_worksheet_fields(target, refresh=True):
            print(f"     - [{f['type']:>3} {f['type_name']}] "
                  f"{f['name']} | controlId={f['control_id']}")
    print("自检完成。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
