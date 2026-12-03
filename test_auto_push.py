# -*- coding: utf-8 -*-
"""
「跑完自动推送」的回归（不联网、不起线程）
==========================================
以前只有定时任务（run_once.py --push）会自动推，界面点「开始处理」跑完
还得再点「企业微信」「上传明道云」两个按钮 —— 两套行为，容易漏推。
现在统一：任务里勾了「跑完自动推送」就跑完自动串行推一次。

这里钉死三件事：
1. 没勾 → 不推，日志说清（不静默）；
2. 勾了但两个通道都关 → 不推，日志说清；
3. 勾了且有通道 → 起一次 worker，且日志写明推哪些。

跑法： python test_auto_push.py
"""
import os
import sys

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import main as app_main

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


class FakeCheck:
    def __init__(self, on):
        self.on = on

    def isChecked(self):
        return self.on


class FakeWin:
    """只带 _auto_push_after_run 需要的属性，不构造整个窗口。"""

    def __init__(self, push_on, wc_enabled=True, wc_key="k", md_on=True,
                 wx_on=False, wx_groups="测试群"):
        self.ck_sched_push = FakeCheck(push_on)
        self.last_result = {"output_xlsx": "C:/tmp/x.xlsx",
                            "images": ["C:/tmp/a.png"]}
        self.logs = []
        self.workers = []
        self._wc = {"enabled": wc_enabled, "key": wc_key,
                    "send_text": True, "send_images": True, "send_file": True,
                    "push_text": "装机清零通报-{date}"}
        self._md = {"push_enabled": md_on}
        self._wx = {"enabled": wx_on, "groups": wx_groups}

    def _log(self, msg):
        self.logs.append(str(msg))

    def _wx_run_info(self):
        r = self.last_result or {}
        return {"task": "测试任务", "status": "ok",
                "rows": None, "images": r.get("images") or [],
                "output": r.get("output_xlsx") or ""}

    def _collect_config(self):
        return {"wecom": dict(self._wc), "mingdao": dict(self._md),
                "wechat": dict(self._wx)}

    def _run_worker(self, job, title, done=None):
        self.workers.append((title, job, done))


run = app_main.MainWindow._auto_push_after_run

print("1) 没勾「跑完自动推送」→ 不推，但日志说清")
w = FakeWin(push_on=False)
run(w)
t = "\n".join(w.logs)
check("没有起推送任务", not w.workers, str(w.workers))
check("日志点明未勾选", "未勾选" in t and "自动推送" in t, t)

print("2) 勾了，但企业微信/明道云都是关的 → 不推，日志说清")
w2 = FakeWin(push_on=True, wc_enabled=False, md_on=False)
run(w2)
t2 = "\n".join(w2.logs)
check("没有起推送任务", not w2.workers, str(w2.workers))
check("日志点明两个通道都关", "跳过自动推送" in t2, t2)

print("3) 勾了且有通道 → 起一次 worker，日志写明推哪些")
w3 = FakeWin(push_on=True)
run(w3)
check("起了一个 worker", len(w3.workers) == 1,
      str([x[0] for x in w3.workers]))
check("标题是「自动推送」", w3.workers and w3.workers[0][0] == "自动推送",
      str([x[0] for x in w3.workers]))
t3 = "\n".join(w3.logs)
check("日志写明推企业微信", "企业微信" in t3, t3)
check("日志写明推明道云", "明道云" in t3, t3)

print("4) 只开一个通道时只推那一个")
w4 = FakeWin(push_on=True, md_on=False)
run(w4)
t4 = "\n".join(w4.logs)
check("日志只有企业微信", "企业微信" in t4 and "明道云" not in t4, t4)

print("4.5) 微信群通道：启用时会一起发")
import wxwork_push

WX_CALLED = []


def _fake_wx_send(wx, md, info, log=print, book_cfg=None):
    WX_CALLED.append((wx.get("groups"), (info or {}).get("output"), book_cfg))
    return "微信群发送完成：1 个群 × 1 条"


wxwork_push.send_all = _fake_wx_send
w45 = FakeWin(push_on=True, wc_enabled=False, md_on=False, wx_on=True)
run(w45)
check("微信启用时也会起 worker", len(w45.workers) == 1,
      str([x[0] for x in w45.workers]))
t45 = "\n".join(w45.logs)
check("日志写明推微信群", "微信群" in t45, t45)
out45 = w45.workers[0][1](lambda m: None, lambda *_: None) if w45.workers else ""
check("job 调用了微信发送且带群名",
      bool(WX_CALLED) and WX_CALLED[0][0] == "测试群", WX_CALLED)
check("job 传了成品表路径给微信",
      bool(WX_CALLED) and WX_CALLED[0][1] == "C:/tmp/x.xlsx", WX_CALLED)
check("返回值里写明微信群结果", "微信群" in str(out45), str(out45))

print("5) 推送失败不影响其它通道（job 内各自 try，不中断、不抛）")


class _BoomRobot:
    def __init__(self, key, log=print):
        self.log = log

    def push(self, text="", images=None, file_path=None):
        raise RuntimeError("模拟企业微信网络不通")


app_main.WecomRobot = _BoomRobot
import mingdao_push


def _boom_push(cfg, xlsx, log=print):
    raise RuntimeError("模拟 10102 签名被拒")


mingdao_push.push = _boom_push

w5 = FakeWin(push_on=True)
run(w5)
job = w5.workers[0][1]
msgs = []
try:
    out = job(lambda m: msgs.append(str(m)), lambda *_: None)
    check("job 不抛异常（两路都失败也照常返回）", True)
except Exception as e:
    check("job 不抛异常（两路都失败也照常返回）", False,
          f"{type(e).__name__}: {e}")
    out = ""
check("返回值里两路失败都记下了",
      "企业微信失败" in out and "明道云失败" in out, str(out)[:160])
check("失败原因进了日志",
      any("模拟" in m for m in msgs), str(msgs)[:160])

print()
if _fail:
    print(f"AUTO PUSH TESTS FAILED（{_fail} 项失败 / {_ok} 项通过）")
    sys.exit(1)
print(f"AUTO PUSH TESTS PASS（{_ok} 项全过）")
