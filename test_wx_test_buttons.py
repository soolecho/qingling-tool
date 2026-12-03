# -*- coding: utf-8 -*-
"""「测试发文字/图片/文件」按钮 + 超时/重试设置 + 推送失败触发失败提醒。

跑法：python test_wx_test_buttons.py   （offscreen，不联网）
"""
import os
import sys
import tempfile
import time
print("Z-START", flush=True)

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from PyQt6.QtWidgets import QApplication, QMessageBox

import app_settings
import main as app_main
import notify
import task_store
import wxwork_push

_ok = _fail = 0


def check(name, cond, detail=""):
    global _ok, _fail
    if cond:
        _ok += 1
        print(f"  [OK]   {name}")
    else:
        _fail += 1
        print(f"  [FAIL] {name}" + (f"\n         {detail}" if detail else ""))


for fn in ("information", "warning", "critical"):
    setattr(QMessageBox, fn, staticmethod(lambda *a, **k: None))

tmp = tempfile.mkdtemp(prefix="qlwxtb_")
task_store.TASKS_DIR = os.path.join(tmp, "tasks")
task_store.BASE_DIR = tmp
notify.LOGS_DIR = os.path.join(tmp, "logs")
app_settings.SETTINGS_PATH = os.path.join(tmp, "app_settings.json")

name = "微信测试按钮"
path = task_store.task_path(name)
cfg = task_store.new_task_data(name)
cfg["template"]["sheets"] = [{"sheet": "通报", "start_col": "A",
                              "columns": [], "formula_cols": [],
                              "formula_template_row": None, "text_cols": [],
                              "full_replace": True, "overwrite_template": False}]
task_store.write_task(path, cfg)

app = QApplication.instance() or QApplication([])
print("Z-PRE-WIN", flush=True)
win = app_main.MainWindow(path)
print("Z-POST-WIN", flush=True)

print("1) 控件都在、默认值对")
check("三个测试按钮", all(hasattr(win, n) for n in
                         ("btn_wx_test_text", "btn_wx_test_img",
                          "btn_wx_test_file")))
check("超时/重试 SpinBox", all(hasattr(win, n) for n in
                              ("sp_wx_timeout", "sp_wx_retry")))
check("超时默认 20 秒", win.sp_wx_timeout.value() == 20)
check("重试默认 2 次", win.sp_wx_retry.value() == 2)

print("2) 超时/重试能存进任务文件、重开能回显")
win.sp_wx_timeout.setValue(45)
win.sp_wx_retry.setValue(3)
win.ed_wx_groups.setText("20951693720@chatroom")
task_store.write_task(path, win._collect_config())
cfg2 = task_store.read_task(path)
check("timeout=45 落盘", (cfg2.get("wechat") or {}).get("timeout") == 45,
      (cfg2.get("wechat") or {}).get("timeout"))
check("send_retries=3 落盘",
      (cfg2.get("wechat") or {}).get("send_retries") == 3)
win2 = app_main.MainWindow(path)
check("重开回显 45/3",
      (win2.sp_wx_timeout.value(), win2.sp_wx_retry.value()) == (45, 3))

print("3) 测试发送：文字/图片/文件全链路（假接口）")
calls = []


class FakeApi:
    def __init__(self, token, base_url=None, robot_id=None, log=print,
                 **kw):
        calls.append(("init", token, kw.get("timeout"),
                      kw.get("send_retries")))

    def send_text(self, g, text):
        calls.append(("text", g, text[:20]))

    def upload(self, p):
        calls.append(("upload", os.path.basename(p)))
        return "http://fake/u"

    def send_image(self, g, url):
        calls.append(("image", g, url))

    def send_file(self, g, url, filename):
        calls.append(("file", g, url, filename))


win3 = win2
win3.ed_wx_groups.setText("测试群")
_real_api = wxwork_push.WechatApi
_real_token = wxwork_push.read_token
wxwork_push.WechatApi = FakeApi
wxwork_push.read_token = lambda md, wx, log=None: "T0K3N"


def _wait_worker():
    for _ in range(400):
        app.processEvents()
        if not win3.workers:
            return True
        w = win3.workers[-1]
        if not w.isRunning() and w.isFinished():
            app.processEvents()
            return True
        time.sleep(0.01)
    return False


for kind, expect in (("text", ("text", "测试群")),
                     ("image", ("image", "测试群")),
                     ("file", ("file", "测试群"))):
    calls.clear()
    win3._wx_test_send(kind)
    check(f"{kind}：worker 跑完", _wait_worker())
    check(f"{kind}：发送动作正确",
          any(c[:2] == expect for c in calls), calls)
    if kind == "file":
        check("文件：先上传后发送",
              [c[0] for c in calls if c[0] in ("upload", "file")]
              == ["upload", "file"], calls)
    if kind == "image":
        check("图片：先上传后发送",
              [c[0] for c in calls if c[0] in ("upload", "image")]
              == ["upload", "image"], calls)
    check(f"{kind}：带上了配置的超时/重试",
          any(c[0] == "init" and c[2] == 45 and c[3] == 3 for c in calls),
          calls)

print("4) 没填群名点测试 → 弹提示、不联网")
wxwork_push.read_token = lambda md, wx, log=None: (_ for _ in ()).throw(
    AssertionError("不应该去读 token"))
win3.ed_wx_groups.setText("  ")
n_calls = len(calls)
win3._wx_test_send("text")
app.processEvents()
check("没有发起任何请求", len(calls) == n_calls)

print("5) 推送按钮失败 → 也触发「失败提醒」到备用群")
alerts = []


def fake_alert(wx_cfg, md_cfg=None, info=None, lines=None, log=print):
    alerts.append(dict(info or {}))
    return "sent", "备用群"


# _on_worker_failed 失败分支末尾会弹 ErrorDialog.exec() 模态框，
# 测试里没人点它 → 换成记录型假件，顺便验证确实弹了
dialogs = []


class FakeDialog:
    def __init__(self, *a, **k):
        dialogs.append(a)

    def exec(self):
        pass


_real_dialog = app_main.ErrorDialog
app_main.ErrorDialog = FakeDialog
win3.ck_wx_fail.setChecked(True)
win3.ed_wx_fail_groups.setText("备用群")
# _send_wx_fail_alert 读的是任务配置（保存过的），不是界面未保存的勾选
win3.cfg.setdefault("wechat", {})["fail_alert"] = {
    "enabled": True, "groups": "备用群"}
_real_alert = wxwork_push.send_fail_alert
wxwork_push.send_fail_alert = fake_alert
win3._on_worker_failed("Traceback ...\nwxwork_push.WechatError: 发文字超时",
                       alert_on_fail=True)
for _ in range(200):
    app.processEvents()
    if alerts:
        break
    time.sleep(0.01)
check("失败提醒被触发", bool(alerts))
if alerts:
    check("任务名带（推送）标记", "（推送）" in str(alerts[0].get("task", "")),
          alerts[0].get("task"))
    check("错误原因带上", "发文字超时" in str(alerts[0].get("error", "")),
          alerts[0].get("error"))
check("提醒群是备用群配置", win3.ed_wx_fail_groups.text() == "备用群")
check("报错弹窗也弹了（人能看到）", bool(dialogs))
app_main.ErrorDialog = _real_dialog

print()
print(f"通过 {_ok} 项，失败 {_fail} 项")
wxwork_push.WechatApi = _real_api
wxwork_push.read_token = _real_token
wxwork_push.send_fail_alert = _real_alert
sys.exit(1 if _fail else 0)
