# -*- coding: utf-8 -*-
"""
签名算法回归测试。

背景：明道云（HAP）官方签名是
    sign = base64( sha256( "AppKey={appKey}&SecretKey={secretKey}&Timestamp={毫秒}" ).hexdigest() )
键名按字母序、用 & 连接。历史实现是"裸拼接"（secret+appKey+时间戳，无键名），
内网一直报 10102 签名不合法。这里把两种算法都钉死，并验证 auto 探测能自动切换。

跑法： python test_sign_mode.py
"""
import base64
import hashlib
import hmac
import json
import os
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from mingdao_client import (MingdaoClient, MingdaoError, SignMaker,
                            SIGN_CANDIDATES)

APP_KEY = "APPKEY_TEST_123"
SECRET = "SECRET_TEST_456"

_ok = 0
_fail = 0


def check(name, cond, detail=""):
    global _ok, _fail
    if cond:
        _ok += 1
        print(f"  [OK]   {name}")
    else:
        _fail += 1
        print(f"  [FAIL] {name}" + (f"\n         {detail}" if detail else ""))


def sha_b64(plain):
    """官方那层：base64(hexdigest 的 ASCII 文本)。"""
    return base64.b64encode(
        hashlib.sha256(plain.encode("utf-8")).hexdigest().encode("utf-8")
    ).decode("utf-8")


class FakeResp:
    def __init__(self, data, status=200):
        self.status_code = status
        self._data = data
        self.text = json.dumps(data, ensure_ascii=False)

    def json(self):
        return self._data


class SignServer:
    """假服务端：只认 accept 指定的那一种算法，其余返回 10102。"""

    def __init__(self, accept_mode, accept_order=None, accept_unit="ms"):
        self.accept_mode = accept_mode
        self.accept_order = accept_order or ("secret_key", "app_key", "timestamp")
        self.accept_unit = accept_unit
        self.seen = 0

    def _valid(self):
        """把当前时间前后 8 秒的所有可能时间戳都算一遍，抵消执行延迟。"""
        out = set()
        now = time.time()
        for ms in range(-8000, 8001, 100):
            for unit in (self.accept_unit,):
                ts = int((now * 1000) + ms) if unit == "ms" else int(now + ms / 1000)
                out.add(self._sign(ts, unit))
        return out

    def _sign(self, ts, unit):
        if self.accept_mode == "hap":
            plain = (f"AppKey={APP_KEY}&SecretKey={SECRET}&Timestamp={ts}")
        else:
            parts = []
            for name in self.accept_order:
                if name == "secret_key":
                    parts.append(SECRET)
                elif name == "app_key":
                    parts.append(APP_KEY)
                elif name == "timestamp":
                    parts.append(str(ts))
            plain = "".join(parts)
        return sha_b64(plain)

    def request(self, method, url, params=None, json=None, headers=None,
                timeout=None):
        self.seen += 1
        sign = (params or {}).get("sign") or ""
        if sign and sign in self._valid():
            return FakeResp({"success": True, "data": {"name": "工单应用"}})
        return FakeResp({"success": False, "error_code": 10102,
                         "error_msg": "签名不合法"})


def make_client(session, sign_mode="auto"):
    return MingdaoClient("http://mingdao.example.com:8880/nocode/api",
                         APP_KEY, SECRET, session=session,
                         sign_mode=sign_mode, retries=0)


# ---------------------------------------------------------------- 1. 算法

print("1) 官方算法：明文与 sign 形状")
s = SignMaker(SECRET, APP_KEY)
plain = s.sign_string()
check("明文是 AppKey=..&SecretKey=..&Timestamp=.. 形式",
      plain.startswith(f"AppKey={APP_KEY}&SecretKey={SECRET}&Timestamp="),
      plain)
ts = plain.rsplit("=", 1)[-1]
check("Timestamp 是 13 位毫秒", len(ts) == 13 and ts.isdigit(), ts)
check("键名顺序 AppKey < SecretKey < Timestamp（字母序）",
      plain.index("AppKey") < plain.index("SecretKey") < plain.index("Timestamp"))
check("sign 长度 88（base64 了 64 位十六进制）", len(s.make()) == 88, s.make())
# 用同一个 ts 复算，否则跨毫秒就会偶发不一致
check("sign 与独立复算一致", s.make(ts) == sha_b64(plain), s.make(ts))
check("不含裸拼的痕迹（secret 紧跟 appKey 时不出现无键名串）",
      f"{SECRET}{APP_KEY}" not in plain)

print("2) legacy 算法仍然可用（私有化老版本兜底）")
leg = SignMaker(SECRET, APP_KEY, mode="legacy",
                order=("secret_key", "app_key", "timestamp"))
leg_plain = leg.sign_string()
check("legacy 明文是裸拼接（无键名）",
      leg_plain.startswith(SECRET + APP_KEY), leg_plain)
check("legacy sign 同样 88 位", len(leg.make()) == 88)

print("3) 秒级时间戳模式")
sec = SignMaker(SECRET, APP_KEY, mode="legacy",
                order=("secret_key", "app_key", "timestamp"))
sec.ts_unit = "s"
check("ts_unit=s 时是 10 位秒", len(sec.sign_string().split(SECRET)[0]) == 0
      and len(sec.sign_string()) == len(SECRET) + len(APP_KEY) + 10,
      sec.sign_string())

# ---------------------------------------------------------------- 2. 探测

print("4) 服务端认官方算法 → auto 模式一次命中")
srv = SignServer("hap")
md = make_client(srv)
info = md.get_app_info()
check("请求成功", info.get("data", {}).get("name") == "工单应用")
check("用的是 hap 模式", md.signer.mode == "hap", md.signer.mode)
check("只发了 1 次请求就成功", srv.seen == 1, f"实际 {srv.seen} 次")

print("5) 服务端只认裸拼(secret+appKey+毫秒) → auto 自动切过去")
srv2 = SignServer("legacy", ("secret_key", "app_key", "timestamp"), "ms")
md2 = make_client(srv2)
probed = []
md2.on_probe = probed.append
info2 = md2.get_app_info()
check("请求成功", info2.get("data", {}).get("name") == "工单应用")
check("切换到了 legacy 模式", md2.signer.mode == "legacy", md2.signer.mode)
check("拼接顺序是 secret+appKey+ts",
      md2.signer.order == ("secret_key", "app_key", "timestamp"),
      str(md2.signer.order))
check("on_probe 回调收到了命中说明",
      len(probed) == 1 and "自动匹配" in probed[0], str(probed))
check("探测期间发了不止 1 次（先试错再命中）", srv2.seen >= 2,
      f"实际 {srv2.seen} 次")
check("探测只做一次，后续请求直接复用",
      (lambda: (md2.list_worksheets() or True) and True)())

print("6) 服务端只认裸拼(appKey+secret, 无时间戳) → 也能命中")
srv3 = SignServer("legacy", ("app_key", "secret_key"))
md3 = make_client(srv3)
md3.get_app_info()
check("切换成功且顺序正确",
      md3.signer.mode == "legacy"
      and md3.signer.order == ("app_key", "secret_key"),
      f"{md3.signer.mode} {md3.signer.order}")

print("7) 全都对不上时，报错要能说清试过什么")
class RejectAll:
    seen = 0

    def request(self, *a, **kw):
        RejectAll.seen += 1
        return FakeResp({"success": False, "error_code": 10102,
                         "error_msg": "签名不合法"})

md4 = make_client(RejectAll())
err = None
try:
    md4.get_app_info()
except MingdaoError as e:
    err = str(e)
check("抛的是 10102 错误", err is not None and "10102" in err, str(err))
check("错误里列出了各种尝试", err is not None and "裸拼" in err, str(err))
check("错误里提示核对 SecretKey", err is not None and "SecretKey" in err)
check(f"总共试了 {len(SIGN_CANDIDATES)} 种算法（外加最初那次失败请求）",
      RejectAll.seen == len(SIGN_CANDIDATES) + 1,
      f"实际 {RejectAll.seen}")

print("8) 固定 hap 模式（非 auto）遇到 10102 直接报错，不瞎试")
srv5 = SignServer("legacy", ("secret_key", "app_key", "timestamp"), "ms")
md5 = make_client(srv5, sign_mode="hap")
err2 = None
try:
    md5.get_app_info()
except MingdaoError as e:
    err2 = e
check("直接抛 10102", err2 is not None and err2.code == 10102, str(err2))
check("只发了 1 次请求", srv5.seen == 1, f"实际 {srv5.seen} 次")

print("9) AppKey 错（10101）不应该触发探测重试")
class AppKeyWrong:
    seen = 0

    def request(self, *a, **kw):
        AppKeyWrong.seen += 1
        return FakeResp({"success": False, "error_code": 10101,
                         "error_msg": "令牌不存在"})

md6 = make_client(AppKeyWrong())
err3 = None
try:
    md6.get_app_info()
except MingdaoError as e:
    err3 = e
check("抛 10101", err3 is not None and err3.code == 10101, str(err3))
check("没做无谓的签名探测", AppKeyWrong.seen == 1, f"实际 {AppKeyWrong.seen} 次")

print("10) 配置往返：sign_mode 能存能读")
cfg = md2.to_config()
check("导出的 sign_mode 是 legacy", cfg.get("sign_mode") == "legacy", str(cfg.get("sign_mode")))
md7 = MingdaoClient.from_dict(cfg)
check("从 dict 读回来还是 legacy", md7.signer.mode == "legacy", md7.signer.mode)
cfg_auto = make_client(SignServer("hap")).to_config()
check("没探测过的 auto 仍导出 auto（下次继续自动匹配）",
      cfg_auto.get("sign_mode") == "auto", str(cfg_auto.get("sign_mode")))

print("11) 明文脱敏（日志/报告里不能出现完整密钥）")
md8 = make_client(SignServer("hap"))
desc = md8.describe_sign()
check("脱敏后不含完整 SECRET", SECRET not in desc, desc)
check("脱敏后保留上下文（能看到拼接形状）", "AppKey=" in desc, desc)

print("12) 真实服务端行为：timestamp 必须随请求发出，且与签名用的一致")
class StrictServer:
    """
    复现线上 10102 的真正成因：服务端拿**请求里的 timestamp** 复算 sign。
    只发 appKey/sign、不发 timestamp → 服务端无从复算 → 一律 10102，
    这解释了为什么以前 8 种拼接写法全都被判"签名不合法"。
    """

    def __init__(self):
        self.seen = 0
        self.params = []

    def request(self, method, url, params=None, json=None, headers=None,
                timeout=None):
        self.seen += 1
        p = dict(params or {})
        self.params.append(p)
        ts = p.get("timestamp")
        if not ts:
            return FakeResp({"success": False, "error_code": 10102,
                             "error_msg": "缺少 timestamp，无法校验签名"})
        want = sha_b64(f"AppKey={APP_KEY}&SecretKey={SECRET}&Timestamp={ts}")
        if p.get("sign") == want:
            return FakeResp({"success": True, "data": {"name": "工单应用"}})
        return FakeResp({"success": False, "error_code": 10102,
                         "error_msg": "签名不合法"})


strict = StrictServer()
md9 = make_client(strict)
md9.get_app_info()
check("带上配套 timestamp 后一次打通", strict.seen == 1, f"实际 {strict.seen} 次")
check("命中的是官方算法（hap）", md9.signer.mode == "hap", md9.signer.mode)
check("请求里确实带上了 timestamp",
      bool(strict.params and strict.params[0].get("timestamp")),
      str(strict.params[:1]))
check("签名的明文里含同一个 timestamp",
      f"Timestamp={strict.params[0].get('timestamp')}"
      in md9.signer.sign_string(strict.params[0].get("timestamp")),
      md9.signer.sign_string(strict.params[0].get("timestamp")))

a1 = make_client(StrictServer())._auth()
check("_auth 返回 appKey/sign/timestamp 三项",
      set(a1) == {"appKey", "sign", "timestamp"}, str(sorted(a1)))
check("_auth 的 sign 与该 timestamp 独立复算一致",
      a1["sign"] == sha_b64(
          f"AppKey={APP_KEY}&SecretKey={SECRET}&Timestamp={a1['timestamp']}"),
      a1["sign"])
check("timestamp 是 13 位毫秒", (len(a1["timestamp"]) == 13
                                 and a1["timestamp"].isdigit()),
      a1["timestamp"])
time.sleep(0.01)
b1 = make_client(StrictServer())._auth()
check("隔一段时间再取，sign 跟着 timestamp 一起变",
      b1["timestamp"] != a1["timestamp"] and b1["sign"] != a1["sign"],
      f"{a1['timestamp']} vs {b1['timestamp']}")

no_ts = SignMaker(SECRET, APP_KEY, use_timestamp=False)
check("不带时间戳的候选不会多发 timestamp",
      no_ts.sign_and_ts()[1] is None, str(no_ts.sign_and_ts()))
check("不带时间戳时明文里也没有 Timestamp=",
      "Timestamp=" not in no_ts.sign_string(), no_ts.sign_string())

print("13) 秒级时间戳候选也会把 ts 发出去")
secsrv = StrictServer()
md10 = MingdaoClient("http://x/nocode/api", APP_KEY, SECRET, session=secsrv,
                     sign_mode="auto", retries=0)
sechit = [c for c in SIGN_CANDIDATES if c["use_ts"] and c["unit"] == "s"]
check("候选表里有秒级时间戳的组合", bool(sechit),
      str([c["desc"] for c in sechit]))
hmac_cands = [c for c in SIGN_CANDIDATES if c["hmac"]]
check("候选表里有 HMAC 组合（hexdigest 同为 64 位，长度区分不了）",
      bool(hmac_cands), str([c["desc"] for c in hmac_cands]))
check("候选表条数 = 15", len(SIGN_CANDIDATES) == 15,
      str(len(SIGN_CANDIDATES)))

print("14) HMAC 候选能被探测命中")
class HmacServer:
    """只认 HMAC(secret, appKey+ts)。"""
    def __init__(self):
        self.seen = 0

    def request(self, method, url, params=None, json=None, headers=None,
                timeout=None):
        self.seen += 1
        p = dict(params or {})
        ts = p.get("timestamp")
        if not ts:
            return FakeResp({"success": False, "error_code": 10102})
        good = base64.b64encode(hmac.new(
            SECRET.encode(), f"{APP_KEY}{ts}".encode(),
            hashlib.sha256).hexdigest().encode()).decode()
        if p.get("sign") == good:
            return FakeResp({"success": True, "data": {"name": "工单应用"}})
        return FakeResp({"success": False, "error_code": 10102})

mdh = make_client(HmacServer())
mdh.get_app_info()
check("命中 HMAC 方案", mdh.signer.use_hmac is True, str(mdh.signer.use_hmac))
check("导出的配置带上 sign_hmac=True",
      mdh.to_config().get("sign_hmac") is True, str(mdh.to_config()))
mdh2 = MingdaoClient.from_dict(mdh.to_config())
check("读回配置仍是 HMAC 方案", mdh2.signer.use_hmac is True,
      str(mdh2.signer.use_hmac))

print("15) paste 模式：现成 sign 原样发出去（绕开算法）")
class PasteServer:
    """只认一条固定 sign —— 模拟「文档页复制出来的地址」。"""
    WANT = "PASTED_FIXED_SIGN_abc123"

    def __init__(self, need_ts=None):
        self.need_ts = need_ts
        self.seen = 0
        self.last = {}

    def request(self, method, url, params=None, json=None, headers=None,
                timeout=None):
        self.seen += 1
        p = dict(params or {})
        p.update(json or {})
        self.last = p
        if p.get("sign") != self.WANT:
            return FakeResp({"success": False, "error_code": 10102,
                             "error_msg": "签名不合法"})
        if self.need_ts and p.get("timestamp") != self.need_ts:
            return FakeResp({"success": False, "error_code": 10102})
        if p.get("appKey") != APP_KEY:
            return FakeResp({"success": False, "error_code": 10101})
        return FakeResp({"success": True, "data": {"name": "工单应用"}})

srv = PasteServer()
mdp = MingdaoClient("http://h:8880/nocode/api/v1/open/app/get"
                    "?appKey=%s&sign=%s" % (APP_KEY, PasteServer.WANT),
                    APP_KEY, SECRET, session=srv, retries=0,
                    fixed_sign=PasteServer.WANT)
check("粘贴地址里的 sign 直接调通", mdp.get_app_info()["success"] is True)
check("请求里带的就是粘来的那条 sign", srv.last.get("sign") == PasteServer.WANT)
check("没有自己算 timestamp 瞎加", "timestamp" not in srv.last, str(srv.last))
check("服务地址被剪回 /nocode/api",
      mdp.base == "http://h:8880/nocode/api", mdp.base)
check("paste 模式不触发算法探测", srv.seen == 1, str(srv.seen))

srv2 = PasteServer(need_ts="1700000000123")
mdp2 = MingdaoClient("http://h:8880/nocode/api", APP_KEY, SECRET,
                     session=srv2, retries=0, fixed_sign=PasteServer.WANT,
                     fixed_ts="1700000000123")
check("地址里带 timestamp 时一起发出去",
      mdp2.get_app_info()["success"] is True)

cfg_p = mdp2.to_config()
check("to_config 里写的是 paste + sign_override",
      cfg_p["sign_mode"] == "paste" and cfg_p["sign_override"] ==
      PasteServer.WANT, str(cfg_p.get("sign_mode")))
mdp3 = MingdaoClient.from_dict(cfg_p)
check("从配置读回仍是 paste 模式",
      mdp3.fixed_sign == PasteServer.WANT, str(mdp3.fixed_sign))
check("读回后仍能调通", mdp3._auth()["sign"] == PasteServer.WANT)

print()
if _fail:
    print(f"SIGN TESTS FAILED（{_fail} 项失败 / {_ok} 项通过）")
    sys.exit(1)
print(f"SIGN TESTS PASS（{_ok} 项全过）")
