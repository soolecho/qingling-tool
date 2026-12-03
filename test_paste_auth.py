# -*- coding: utf-8 -*-
"""
「粘贴整条 URL」这条兜底路径的回归（offscreen，不联网）
=====================================================
现场现象：把带 ?appKey=..&sign=.. 的地址粘进「服务地址」后，测试连接能成功
（日志显示 AppKey 有值、sign 用的是粘贴的），但**输入框里 AppKey 是空的**，
接着一保存任务/一开始上传就会掉链子——任务配置里 app_key 存成空串，
后台子进程造客户端时直接抛「appKey 不能为空」。

这里钉死三件事：
1. 解析出来的 AppKey 会回填到输入框；
2. 保存任务时 mingdao.app_key / sign_override 都落进配置；
3. 用这份配置能造出客户端，且签名来源显示 paste。

跑法： python test_paste_auth.py
"""
import os
import sys
import tempfile
import urllib.parse

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from PyQt6.QtWidgets import QApplication, QMessageBox

import app_settings
import main as app_main
import notify
import task_store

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


tmp = tempfile.mkdtemp(prefix="qlpaste_")
task_store.TASKS_DIR = os.path.join(tmp, "tasks")
task_store.BASE_DIR = tmp
notify.LOGS_DIR = os.path.join(tmp, "logs")
app_settings.SETTINGS_PATH = os.path.join(tmp, "app_settings.json")

for fn in ("information", "warning", "critical"):
    setattr(QMessageBox, fn, staticmethod(lambda *a, **k: None))

APP_KEY = "0123456789abcdef"
SIGN = ("NmE1MTc1NDkxZTc4YTBlYzFiYTg1ODljNTI5MWI5MTljNDVlZWU3ZTZmYTZmZDUz"
        "MDMwMDRiZDE5MWU0MTE1MQ==")
URL = (f"http://mingdao.example.com:8880/nocode/api/v1/open/app/get"
       f"?appKey={APP_KEY}&sign={urllib.parse.quote(SIGN, safe='=')}")

name = "粘贴测试"
path = task_store.task_path(name)
cfg = task_store.new_task_data(name)
task_store.write_task(path, cfg)

app = QApplication([])
win = app_main.MainWindow(path)

print("1) 粘整条 URL → AppKey 自动回填到输入框")
win.ed_md_base.setText(URL)
win.ed_md_appkey.setText("")
auth = win._md_client_cfg()
check("cfg 里有 appKey", auth.get("app_key") == APP_KEY, str(auth.get("app_key")))
check("输入框被回填（不用手抄一遍）",
      win.ed_md_appkey.text() == APP_KEY, repr(win.ed_md_appkey.text()))
check("服务地址剪掉了路径和参数",
      auth.get("base_url") == "http://mingdao.example.com:8880/nocode/api",
      str(auth.get("base_url")))
check("sign 原样保留", auth.get("sign_override") == SIGN,
      str(auth.get("sign_override")))
check("无 timestamp 时为 None", auth.get("sign_ts_override") in (None, ""),
      str(auth.get("sign_ts_override")))

print("2) 保存任务：app_key 与 sign_override 都落进配置")
saved = win._collect_config()
md = saved["mingdao"]
check("mingdao.app_key 不是空串", md.get("app_key") == APP_KEY,
      repr(md.get("app_key")))
check("sign_override 落盘（定时任务也能复用）",
      md.get("sign_override") == SIGN, str(md.get("sign_override"))[:20])
check("base_url 是干净的 /nocode/api",
      md.get("base_url") == "http://mingdao.example.com:8880/nocode/api",
      str(md.get("base_url")))

print("3) 用这份配置能造客户端（以前这里会抛 appKey 不能为空）")
from mingdao_client import MingdaoClient
try:
    client = MingdaoClient.from_dict(md)
    check("客户端造得出来", True)
    check("签名来源显示 paste", "paste" in client.describe_sign(),
          client.describe_sign())
except Exception as e:
    check("客户端造得出来", False, f"{type(e).__name__}: {e}")
    client = None

print("4) 手工填了 AppKey 时不覆盖用户的输入")
win.ed_md_appkey.setText("manualkey123")
win._md_client_cfg()
check("保留手填的值", win.ed_md_appkey.text() == "manualkey123",
      win.ed_md_appkey.text())
check("cfg 用界面填的（粘贴只提供 sign）",
      win._md_client_cfg().get("app_key") == "manualkey123",
      win._md_client_cfg().get("app_key"))

print("5) 不粘 URL、没填 sign、也没填密钥时日志明确告警")
win2 = app_main.MainWindow(path)
win2.ed_md_base.setText("http://mingdao.example.com:8880/nocode/api")
win2.ed_md_appkey.setText("0123456789abcdef")
win2.ed_md_secret.setText("")
win2.ed_md_sign.setText("")          # 显式清空：配置里可能存过 sign
logs = []
win2._log = logs.append
win2._md_log_auth_source(win2._md_client_cfg())
text = "\n".join(logs)
check("提示密钥为空会 10102", "10102" in text, text[-200:])
check("给出三条出路（补密钥 / 填 sign / 粘地址）",
      "SecretKey" in text and "sign" in text and "粘" in text, text[-200:])

print("5b) 只填了「签名 sign」框：日志说清来源、不再告警")
win3 = app_main.MainWindow(path)
win3.ed_md_base.setText("http://mingdao.example.com:8880/nocode/api")
win3.ed_md_appkey.setText("0123456789abcdef")
win3.ed_md_secret.setText("")
win3.ed_md_sign.setText(SIGN)        # 纯 sign，不是整条 URL
logs3 = []
win3._log = logs3.append
cfg3 = win3._md_client_cfg()
win3._md_log_auth_source(cfg3)
t3 = "\n".join(logs3)
check("用到了「签名 sign」框里的值", cfg3.get("sign_override") == SIGN,
      str(cfg3.get("sign_override"))[:40])
check("日志标明来源是「签名 sign」框", "签名 sign" in t3, t3[-200:])
check("有 sign 时不再报「一定会 10102」", "一定会被 10102" not in t3, t3[-200:])
check("SecretKey 仍为空也不影响（平台只给 sign）",
      not cfg3.get("secret_key"), str(cfg3.get("secret_key")))

print("5c) 只填 sign 但 AppKey 空：提示 sign 里不含 appKey")
win4 = app_main.MainWindow(path)
win4.ed_md_base.setText("http://mingdao.example.com:8880/nocode/api")
win4.ed_md_appkey.setText("")
win4.ed_md_sign.setText(SIGN)
warned = []
app_main.QMessageBox.warning = staticmethod(
    lambda *a, **k: warned.append(a[2] if len(a) > 2 else ""))
ok4 = win4._check_md_auth()
check("返回 False（拦下这次请求）", ok4 is False, str(ok4))
check("提示里点明 sign 不含 appKey",
      warned and "appKey" in warned[-1], str(warned[-1:])[:160])

print("5d) sign 框里粘整条 URL：sign 和 AppKey 都能取到")
win5 = app_main.MainWindow(path)
win5.ed_md_base.setText("http://mingdao.example.com:8880/nocode/api")
win5.ed_md_appkey.setText("")
win5.ed_md_sign.setText(URL)
cfg5 = win5._md_client_cfg()
check("sign 从 URL 里取到", cfg5.get("sign_override") == SIGN,
      str(cfg5.get("sign_override"))[:40])
check("AppKey 也从 URL 里取到并回填输入框",
      cfg5.get("app_key") == "0123456789abcdef"
      and win5.ed_md_appkey.text() == "0123456789abcdef",
      f"{cfg5.get('app_key')} / {win5.ed_md_appkey.text()}")

print()
if _fail:
    print(f"PASTE AUTH TESTS FAILED（{_fail} 项失败 / {_ok} 项通过）")
    sys.exit(1)
print(f"PASTE AUTH TESTS PASS（{_ok} 项全过）")
