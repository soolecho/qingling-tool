# -*- coding: utf-8 -*-
"""失败提醒（任务挂了 → 把错误日志发到单独的微信群）。

对应需求：微信群那套「发送清单」只在成功时发成品；任务失败时另外发一条
文字到「提醒群」，内容是 错在哪 + 最近几行日志。

不发任何网络请求：read_token / WechatApi 全部换成假的。
"""
import sys

sys.path.insert(0, ".")
import wxwork_push as wx
from defaults import DEFAULT_WECHAT

PASS, FAIL = [], []


def chk(name, cond, got=""):
    (PASS if cond else FAIL).append(name)
    print(("  OK   " if cond else "  FAIL ") + name + ("" if cond else f"  → {got}"))


print("1) 默认配置：默认关着，不填群就不发")
fa = DEFAULT_WECHAT.get("fail_alert") or {}
chk("默认不启用（老任务不会突然开始发消息）", fa.get("enabled") is False, fa)
chk("有「附几行日志」这个设置", int(fa.get("tail_lines") or 0) > 0, fa)
chk("超时默认也算失败", fa.get("on_timeout") is True, fa)

cfg = {"fail_alert": {"enabled": True, "groups": "值班群", "tail_lines": 3}}

print("2) 正文：说清哪个任务、什么时候、多久、错在哪")
info = {"task": "装机工单反馈", "status": "failed",
        "time": "2026-10-30 21:30:12", "duration": 83,
        "error": "Traceback (most recent call last):\n"
                 "  File \"main.py\", line 1\n"
                 "mingdao_client.MingdaoError: 判重字段「工单编号」写不进明道云"}
lines = [f"[21:30:0{i}] 第 {i} 行日志" for i in range(10)]
text = wx.build_fail_text(cfg, info, lines)
chk("有任务名", "装机工单反馈" in text, text[:60])
chk("有时间", "2026-10-30 21:30:12" in text, text[:80])
chk("耗时说人话（83 秒 → 1 分 23 秒）", "1 分 23 秒" in text, text[:80])
chk("原因只取 traceback 最后一行（真正的异常）",
    "MingdaoError" in text and "Traceback" not in text, text[:160])

print("3) 日志：只附最后 N 行")
chk("第 9 行在（最新的）", "[21:30:09] 第 9 行日志" in text, text[-80:])
chk("第 0 行不在（最早的，被 tail_lines 截掉）",
    "[21:30:00] 第 0 行日志" not in text, text[-200:])
got = [s for s in text.splitlines()
       if "行日志" in s and not s.startswith("——")]
chk("正好附了 3 行", len(got) == 3, got)
chk("日志块有抬头", "—— 最近 3 行日志 ——" in text, text[-120:])

t0 = wx.build_fail_text({"fail_alert": {"tail_lines": 0}}, info, lines)
chk("tail_lines=0 → 不附日志", "行日志" not in t0, t0[-80:])

print("4) 太长时截断，但最新的日志必须留住")
long_lines = [f"[21:30:{i:02d}] " + "很长的日志" * 40 for i in range(60)]
big = wx.build_fail_text({"fail_alert": {"tail_lines": 60}}, info, long_lines)
chk("总长不超过上限", len(big) <= wx.FAIL_ALERT_MAX + 1, len(big))
chk("最后一行还在", "很长的日志" in big.splitlines()[-1], big[-60:])

print("5) 发送：没开/没填群 → 直接跳过，不报错")


class FakeApi:
    def __init__(self, token, base_url=None, robot_id=None, log=print, **kw):
        self.sent = []

    def send_text(self, group, text):
        self.sent.append((group, text))
        return {"success": True}


class FakeApiBoom(FakeApi):
    def send_text(self, group, text):
        raise wx.WechatError("接口 500")


orig_token, orig_api = wx.read_token, wx.WechatApi
wx.read_token = lambda md, w, log=print: "TOKEN"
wx.WechatApi = FakeApi

state, detail = wx.send_fail_alert({"fail_alert": {"enabled": False}}, None,
                                   info, lines, log=lambda *a: None)
chk("没勾启用 → skipped", state == "skipped", (state, detail))

state, detail = wx.send_fail_alert({"fail_alert": {"enabled": True,
                                                   "groups": ""}}, None,
                                   info, lines, log=lambda *a: None)
chk("没填群名 → skipped", state == "skipped", (state, detail))

print("6) 正常发：一个群一条文字，内容就是上面拼的那段")
api_box = []


def make_api(*a, **kw):
    a2 = FakeApi(*a, **kw)
    api_box.append(a2)
    return a2


wx.WechatApi = make_api
state, detail = wx.send_fail_alert(cfg, {"key_control_id": "x"}, info, lines,
                                   log=lambda *a: None)
chk("发送成功", state == "sent" and detail == "值班群", (state, detail))
chk("确实发了一条到「值班群」",
    api_box and api_box[0].sent and api_box[0].sent[0][0] == "值班群",
    api_box[0].sent if api_box else None)
chk("发的是文字正文（不是空串）",
    api_box and "装机工单反馈" in api_box[0].sent[0][1], "")

print("7) 发送本身失败 → 只返回 error，绝不抛（否则会把真正的任务错误盖掉）")
wx.WechatApi = FakeApiBoom
try:
    state, detail = wx.send_fail_alert(cfg, {}, info, lines,
                                       log=lambda *a: None)
    chk("不抛异常", True)
    chk("返回 error + 原因", state == "error" and "500" in detail, (state, detail))
except Exception as e:
    chk("不抛异常", False, e)

wx.read_token, wx.WechatApi = orig_token, orig_api

print("8) 多群：逗号分开，每个群都发一遍")
wx.read_token = lambda md, w, log=print: "TOKEN"
wx.WechatApi = make_api
api_box.clear()
state, detail = wx.send_fail_alert(
    {"fail_alert": {"enabled": True, "groups": "值班群, 备份群"}},
    None, info, lines, log=lambda *a: None)
chk("两个群都发了", state == "sent" and "值班群" in detail and "备份群" in detail,
    (state, detail))
chk("实际发了 2 条", api_box and len(api_box[0].sent) == 2,
    api_box[0].sent if api_box else None)
wx.read_token, wx.WechatApi = orig_token, orig_api

print()
print(f"通过 {len(PASS)} 项，失败 {len(FAIL)} 项")
if FAIL:
    print("失败项：" + "；".join(FAIL))
    sys.exit(1)
