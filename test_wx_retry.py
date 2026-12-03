# -*- coding: utf-8 -*-
"""微信群发送「超时自动重试」逻辑测试（不联网）。

背景：2026-11-04 早高峰 api.iorai.com 20 秒没回话，一次超时直接判死，
整个发送失败。现在超时/连不上会按 send_retries 自动重试；接口明确拒绝
（HTTP 4xx / JSON 拒绝）不重试；发文件永远不重试（防重复）。

跑法：python test_wx_retry.py
"""
import sys
import os

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import wxwork_push
from wxwork_push import WechatApi, WechatError

_ok = _fail = 0


def check(name, cond, detail=""):
    global _ok, _fail
    if cond:
        _ok += 1
        print(f"  [OK]   {name}")
    else:
        _fail += 1
        print(f"  [FAIL] {name}" + (f"\n         {detail}" if detail else ""))


class _Resp:
    def __init__(self, obj):
        self._obj = obj
        self.text = str(obj)
        self.status_code = 200

    def json(self):
        return self._obj


class FakeNet:
    """按脚本逐次抛异常/返回。script 每项：'timeout'/'conn'/dict。"""

    def __init__(self, script):
        self.script = list(script)
        self.calls = 0
        self.sleeps = []

    def get(self, url, params=None, timeout=None):
        self.calls += 1
        act = self.script.pop(0) if self.script else {"success": True}
        if act == "timeout":
            raise wxwork_push.requests.Timeout("read timed out")
        if act == "conn":
            raise wxwork_push.requests.ConnectionError("refused")
        return _Resp(act)


def make_api(retries=2, net=None):
    sleeps = []
    api = WechatApi("TOKEN", "https://api.iorai.com", "robot", log=lambda *a, **k: None,
                    send_retries=retries)
    fake = net or FakeNet([])
    api_sleep = wxwork_push.time.sleep
    wxwork_push.time.sleep = lambda s: sleeps.append(s)
    wxwork_push.requests.get = fake.get
    return api, fake, sleeps


# 恢复真实 sleep 的钩子（每个用例结束调用）
_real_sleep = wxwork_push.time.sleep


print("1) 超时两次、第三次成功 → 发出去，重试 2 次")
net = FakeNet(["timeout", "timeout", {"success": True}])
api, _, sleeps = make_api(retries=2, net=net)
try:
    api.send_text("g1", "hi")
    check("发送成功", True)
except WechatError as e:
    check("发送成功", False, str(e))
check("一共请求 3 次", net.calls == 3, net.calls)
check("重试间隔 3、6 秒", sleeps == [3, 6], sleeps)
_real_sleep(0)

print("2) 一直超时 → 报错文案说清是接口问题不是群号错")
net = FakeNet(["timeout"] * 5)
api, _, _ = make_api(retries=2, net=net)
try:
    api.send_text("g1", "hi")
    check("应当报错", False)
except WechatError as e:
    check("应当报错", True)
    check("说明重试过 2 次", "重试 2 次仍不行" in str(e), str(e))
    check("说明不是群号错", "不是群号写错" in str(e), str(e))
check("一共请求 3 次（1+2 重试）", net.calls == 3, net.calls)
_real_sleep(0)

print("3) 连不上（ConnectionError）也重试")
net = FakeNet(["conn", {"success": True}])
api, _, sleeps = make_api(retries=1, net=net)
try:
    api.send_text("g1", "hi")
    check("第二次连上就成功", True)
except WechatError as e:
    check("第二次连上就成功", False, str(e))
check("请求 2 次", net.calls == 2, net.calls)
check("间隔 3 秒", sleeps == [3], sleeps)
_real_sleep(0)

print("4) 接口明确拒绝 → 不重试（重试也没用）")
net = FakeNet([{"success": False, "message": "群不存在"}])
api, _, sleeps = make_api(retries=2, net=net)
try:
    api.send_text("g1", "hi")
    check("应当报错", False)
except WechatError as e:
    check("应当报错", True)
check("只请求 1 次", net.calls == 1, net.calls)
check("没有 sleep", sleeps == [], sleeps)
_real_sleep(0)

print("5) HTTP 500 → 不重试")
net = FakeNet([{"success": True}])
net2 = net


class _Bad(_Resp):
    status_code = 500


def bad_get(url, params=None, timeout=None):
    net2.calls += 1
    r = _Resp({"x": 1})
    r.status_code = 500
    return r


api, _, sleeps = make_api(retries=2, net=net)
wxwork_push.requests.get = bad_get
try:
    api.send_text("g1", "hi")
    check("应当报错", False)
except WechatError as e:
    check("应当报错", True)
check("只请求 1 次", net2.calls == 1, net2.calls)
_real_sleep(0)

print("6) 发文件不重试（超时可能已在转发，重试会发两遍）")
net = FakeNet(["timeout", "timeout", {"success": True}])
api, _, sleeps = make_api(retries=2, net=net)
try:
    api.send_file("g1", "http://f", "a.xlsx")
    check("应当报错", False)
except WechatError as e:
    check("应当报错", True)
    check("文案提醒文件特殊性", "先把这个文件" in str(e) or "等了" in str(e), str(e))
check("只请求 1 次", net.calls == 1, net.calls)
_real_sleep(0)

print("7) send_retries=0 → 一次超时就报错")
net = FakeNet(["timeout"])
api, _, sleeps = make_api(retries=0, net=net)
try:
    api.send_text("g1", "hi")
    check("应当报错", False)
except WechatError as e:
    check("应当报错", True)
    check("文案不带「重试 N 次」字样", "重试" not in str(e), str(e))
check("只请求 1 次", net.calls == 1, net.calls)
_real_sleep(0)

print("8) norm_cfg 补默认值（老任务文件没有 timeout/send_retries 也正常）")
w = wxwork_push.norm_cfg({})
check("timeout 默认 20", w.get("timeout") == 20, w.get("timeout"))
check("send_retries 默认 2", w.get("send_retries") == 2, w.get("send_retries"))
w2 = wxwork_push.norm_cfg({"timeout": 45, "send_retries": 0})
check("配置值生效", (w2.get("timeout"), w2.get("send_retries")) == (45, 0))

print()
print(f"通过 {_ok} 项，失败 {_fail} 项")
sys.exit(1 if _fail else 0)
