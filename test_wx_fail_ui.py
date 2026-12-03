# -*- coding: utf-8 -*-
"""「任务失败时发到提醒群」界面接线测试。

只管界面 ↔ 配置这一段：勾了能不能存、存了能不能回显、不勾会不会灰。
发送本身的逻辑在 test_wx_fail_alert.py 里测（不联网）。

跑法：python test_wx_fail_ui.py
"""
import os
import sys
import tempfile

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


tmp = tempfile.mkdtemp(prefix="qlfailui_")
task_store.TASKS_DIR = os.path.join(tmp, "tasks")
task_store.BASE_DIR = tmp
notify.LOGS_DIR = os.path.join(tmp, "logs")
app_settings.SETTINGS_PATH = os.path.join(tmp, "app_settings.json")
for fn in ("information", "warning", "critical"):
    setattr(QMessageBox, fn, staticmethod(lambda *a, **k: None))

name = "失败提醒"
path = task_store.task_path(name)
cfg = task_store.new_task_data(name)
cfg["template"]["sheets"] = [{"sheet": "通报", "start_col": "A",
                              "columns": [], "formula_cols": [],
                              "formula_template_row": None, "text_cols": [],
                              "full_replace": True, "overwrite_template": False}]
task_store.write_task(path, cfg)

app = QApplication.instance() or QApplication([])
win = app_main.MainWindow(path)
win.ck_wx_enabled.setChecked(True)
app.processEvents()

print("1) 默认关着，跟以前的发送清单互不影响")
check("控件都在", hasattr(win, "ck_wx_fail")
      and hasattr(win, "ed_wx_fail_groups")
      and hasattr(win, "sp_wx_fail_tail")
      and hasattr(win, "ck_wx_fail_timeout"))
check("默认不勾", win.ck_wx_fail.isChecked() is False)
check("不勾时群名那块是灰的", win.w_wx_fail_body.isEnabled() is False)
fa = win._wx_cfg().get("fail_alert") or {}
check("采集到位且 enabled=False", fa.get("enabled") is False, fa)
check("老的「发到群」没被带歪", win._wx_cfg().get("groups") == "", fa)

print("2) 勾上 → 可以填群名 / 日志行数")
win.ck_wx_fail.setChecked(True)
app.processEvents()
check("勾了就不再灰", win.w_wx_fail_body.isEnabled() is True)
win.ed_wx_fail_groups.setText("自动化报警群")
win.sp_wx_fail_tail.setValue(25)
win.ck_wx_fail_timeout.setChecked(False)
app.processEvents()
fa = win._collect_config()["wechat"]["fail_alert"]
check("enabled 存上了", fa.get("enabled") is True, fa)
check("群名存上了", fa.get("groups") == "自动化报警群", fa)
check("日志行数存上了", int(fa.get("tail_lines")) == 25, fa)
check("「超时也算失败」存上了", fa.get("on_timeout") is False, fa)

print("3) 存盘 → 重新打开原样回显")
task_store.write_task(path, win._collect_config())
win2 = app_main.MainWindow(path)
app.processEvents()
check("勾选状态回显", win2.ck_wx_fail.isChecked() is True)
check("群名回显", win2.ed_wx_fail_groups.text() == "自动化报警群",
      win2.ed_wx_fail_groups.text())
check("日志行数回显", win2.sp_wx_fail_tail.value() == 25,
      win2.sp_wx_fail_tail.value())
check("超时开关回显", win2.ck_wx_fail_timeout.isChecked() is False)
check("跟「发到群」是两份设置",
      wxwork_push.norm_cfg(win2._collect_config()["wechat"])["groups"] == "")

print("4) 老任务文件（没有 fail_alert 段）照样能开")
old = task_store.new_task_data("老任务")
old["wechat"].pop("fail_alert", None)
p2 = task_store.task_path("老任务")
task_store.write_task(p2, old)
win3 = app_main.MainWindow(p2)
app.processEvents()
check("不报错、默认不勾", win3.ck_wx_fail.isChecked() is False)
check("采集出来是完整默认值",
      wxwork_push.norm_cfg(win3._collect_config()["wechat"])
      ["fail_alert"].get("tail_lines") == 40)

print("5) 微信群发送整个关掉，失败提醒照样能填（2026-11-03 现场 bug）")

def _interactive(w):
    """isEnabled() 只看自己这一层；父容器禁用时子控件照样点不动，
    要沿父链一路查上去才算真的能填。"""
    while w is not None:
        if not w.isEnabled():
            return False
        w = w.parentWidget()
    return True


# win3 是「老任务」：wechat.enabled 默认 False（发送整块是关的）
check("发送开关是关的", win3.ck_wx_enabled.isChecked() is False)
win3.ck_wx_fail.setChecked(True)
app.processEvents()
check("勾了失败提醒 → 群名框整条链路都是亮的",
      _interactive(win3.ed_wx_fail_groups))
# isVisible 会受折叠状态影响（FoldBox 收起时整块不可见，属正常）；
# 这里只关心「没有被显式隐藏」
check("而且没有被藏起来", not win3.w_wx_fail.isHidden())
win3.ed_wx_fail_groups.setText("报警群")
fa3 = win3._collect_config()["wechat"]["fail_alert"]
check("发送关着也能把提醒群存上", fa3.get("groups") == "报警群", fa3)
check("wechat.enabled 仍是 False（两回事）",
      win3._collect_config()["wechat"].get("enabled") is False)
# 再反过来：勾了失败提醒后把发送也打开/关掉，失败提醒不能被带灰
win3.ck_wx_enabled.setChecked(True)
app.processEvents()
win3.ck_wx_enabled.setChecked(False)
app.processEvents()
check("发送开关来回切，失败提醒仍然能填",
      _interactive(win3.ed_wx_fail_groups))

print()
print(f"通过 {_ok} 项，失败 {_fail} 项")
if _fail:
    sys.exit(1)
