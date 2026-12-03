# -*- coding: utf-8 -*-
"""「发送用表格」界面接线测试：开关能不能切、sheet 能不能挑、存盘能不能回显。

生成逻辑本身在 test_send_book.py 里测，这里只管界面到配置的那一段。

跑法：python test_send_book_ui.py
"""
import os
import sys
import tempfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from PyQt6.QtWidgets import QApplication, QDialog, QMessageBox

import app_settings
import main as app_main
import notify
import task_store

_ok = _fail = 0


def check(name, cond, detail=""):
    global _ok, _fail
    if cond:
        _ok += 1
        print(f"  [OK]   {name}")
    else:
        _fail += 1
        print(f"  [FAIL] {name}" + (f"\n         {detail}" if detail else ""))


tmp = tempfile.mkdtemp(prefix="qlsbui_")
task_store.TASKS_DIR = os.path.join(tmp, "tasks")
task_store.BASE_DIR = tmp
notify.LOGS_DIR = os.path.join(tmp, "logs")
app_settings.SETTINGS_PATH = os.path.join(tmp, "app_settings.json")
for fn in ("information", "warning", "critical"):
    setattr(QMessageBox, fn, staticmethod(lambda *a, **k: None))
QMessageBox.question = staticmethod(lambda *a, **k: QMessageBox.StandardButton.Yes)


def sheet(name):
    return {"sheet": name, "start_col": "A", "columns": [], "formula_cols": [],
            "formula_template_row": None, "text_cols": [], "full_replace": True,
            "overwrite_template": False}


name = "发送表"
path = task_store.task_path(name)
cfg = task_store.new_task_data(name)
cfg["template"]["sheets"] = [sheet("全量工单"), sheet("超时台账"), sheet("通报")]
task_store.write_task(path, cfg)

app = QApplication.instance() or QApplication([])
win = app_main.MainWindow(path)
# 微信群不勾启用时整块是灰的（子控件的 isEnabled 也会是 False），
# 这里先勾上再测，才是在测「发送用表格」自己的逻辑
win.ck_wx_enabled.setChecked(True)
app.processEvents()

print("1) 默认「发成品表原表」，行为和以前一样")
check("控件都在", hasattr(win, "cmb_sb_mode") and hasattr(win, "btn_sb_pick"))
check("默认是原表", win.cmb_sb_mode.currentData() == "original",
      win.cmb_sb_mode.currentData())
check("「选择表单」不可点", win.btn_sb_pick.isEnabled() is False)
check("提示写的是发原表", "发原表" in win.lbl_sb_pick.text(),
      win.lbl_sb_pick.text())

print("2) 切到「发精选表」")
win.cmb_sb_mode.setCurrentIndex(
    win.cmb_sb_mode.findData("picked"))
app.processEvents()
check("「选择表单」可点了", win.btn_sb_pick.isEnabled() is True)
check("提示变成「还没选」", "还没选" in win.lbl_sb_pick.text(),
      win.lbl_sb_pick.text())

print("3) 候选 sheet 来自模板配置（成品表还没生成）")
choices = win._send_sheet_choices()
check("列出模板里的 3 张",
      choices == ["全量工单", "超时台账", "通报"], choices)

print("4) 挑 sheet → 写进 cfg，提示跟着变")
_old_dlg = app_main.SheetPickDialog


class FakeDlg:
    last = None

    def __init__(self, parent, names, checked=None, hint=""):
        FakeDlg.last = (list(names), list(checked or []), hint)

    def exec(self):
        return QDialog.DialogCode.Accepted

    def values(self):
        return ["全量工单", "通报"]


app_main.SheetPickDialog = FakeDlg
try:
    win._on_pick_send_sheets()
    app.processEvents()
finally:
    app_main.SheetPickDialog = _old_dlg

check("对话框拿到了候选", FakeDlg.last and FakeDlg.last[0] ==
      ["全量工单", "超时台账", "通报"], FakeDlg.last)
check("存进了 cfg", win.cfg["send_book"]["sheets"] == ["全量工单", "通报"],
      win.cfg.get("send_book"))
check("提示列出挑中的", "全量工单" in win.lbl_sb_pick.text(),
      win.lbl_sb_pick.text())

print("5) 采集到配置里")
c2 = win._collect_config()
sb = c2.get("send_book") or {}
check("mode=picked", sb.get("mode") == "picked", sb)
check("sheets 原样带过去", sb.get("sheets") == ["全量工单", "通报"], sb)
check("后缀有默认值", sb.get("suffix") == "_发送版", sb)

print("6) 存盘重开：状态和勾选都回来")
task_store.write_task(path, c2)
win2 = app_main.MainWindow(path)
app.processEvents()
check("模式回显成精选表", win2.cmb_sb_mode.currentData() == "picked",
      win2.cmb_sb_mode.currentData())
check("sheets 回显", win2.cfg["send_book"]["sheets"] == ["全量工单", "通报"],
      win2.cfg.get("send_book"))
check("按钮可点", win2.btn_sb_pick.isEnabled() is True)
check("提示列出回显的 sheet", "通报" in win2.lbl_sb_pick.text(),
      win2.lbl_sb_pick.text())

print("7) 切回原表：按钮灰掉，但勾选保留（下次切回来不用重选）")
win2.cmb_sb_mode.setCurrentIndex(win2.cmb_sb_mode.findData("original"))
app.processEvents()
check("按钮灰了", win2.btn_sb_pick.isEnabled() is False)
check("提示说发原表", "发原表" in win2.lbl_sb_pick.text(), win2.lbl_sb_pick.text())
c3 = win2._collect_config()
check("mode 存成 original", c3["send_book"]["mode"] == "original", c3["send_book"])
check("sheets 还留着", c3["send_book"]["sheets"] == ["全量工单", "通报"],
      c3["send_book"])

print("8) 没生成过成品表时不炸")
check("last_result 为空也能取候选",
      win2._send_sheet_choices() == ["全量工单", "超时台账", "通报"],
      win2._send_sheet_choices())

print("9) 「有静态表时只发静态表」开关")
check("控件在", hasattr(win2, "ck_sb_static"))
check("默认勾上（有静态表就用静态表）", win2.ck_sb_static.isChecked() is True)
c4 = win2._collect_config()
check("采集到 static_only=True",
      c4["send_book"].get("static_only") is True, c4["send_book"])

win2.ck_sb_static.setChecked(False)
app.processEvents()
c5 = win2._collect_config()
check("取消勾选 → static_only=False",
      c5["send_book"].get("static_only") is False, c5["send_book"])
check("提示里不再说换成静态表",
      "只发静态表" not in win2.lbl_sb_pick.text(), win2.lbl_sb_pick.text())

win2.ck_sb_static.setChecked(True)
app.processEvents()
task_store.write_task(path, win2._collect_config())
win3 = app_main.MainWindow(path)
app.processEvents()
check("存盘重开还是勾着", win3.ck_sb_static.isChecked() is True)
check("配置里也是 True",
      (win3.cfg.get("send_book") or {}).get("static_only") is True,
      win3.cfg.get("send_book"))
win3.ck_sb_static.setChecked(False)
app.processEvents()
check("取消后保存 → False",
      win3._collect_config()["send_book"].get("static_only") is False,
      win3._collect_config()["send_book"])

for w in (win, win2, win3):
    try:
        w.close()
    except Exception:
        pass

print(f"\n{_ok} 过 / {_fail} 失败")
sys.exit(1 if _fail else 0)
