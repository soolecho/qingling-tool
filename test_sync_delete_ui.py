# -*- coding: utf-8 -*-
"""一致模式（比对生成表 → 删明道云多余行）的界面接线测试。

管的是「配置能不能改、能不能存、重开能不能回显、切目标会不会串」。
删除逻辑本身在 test_sync_delete.py 里测。

跑法：python test_sync_delete_ui.py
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

_ok = _fail = 0


def check(name, cond, detail=""):
    global _ok, _fail
    if cond:
        _ok += 1
        print(f"  [OK]   {name}")
    else:
        _fail += 1
        print(f"  [FAIL] {name}" + (f"\n         {detail}" if detail else ""))


tmp = tempfile.mkdtemp(prefix="qlsync_")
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


def detail(sheet_name, cols, **extra):
    d = {"sheet": sheet_name, "start_row": 2, "col_map": cols,
         "auto_create": False, "auto_cols": [], "on_existing": "update"}
    d.update(extra)
    return d


def md_block(ws, wid, cols):
    return {"push_enabled": True, "worksheet_id": wid, "worksheet_name": ws,
            "view_id": "", "mode": "detail", "key_control_id": "fldA",
            "field_map": {}, "summary_cells": {},
            "detail": detail("全量工单", cols),
            "push_filter": {}, "prefilter": {}, "option_value_type": 1}


name = "一致模式"
path = task_store.task_path(name)
cfg = task_store.new_task_data(name)
cfg["template"]["sheets"] = [sheet("全量工单")]
cfg["mingdao"]["uploads"] = [
    {"name": "装机反馈", "enabled": True, "stage": 0, "sheet": "全量工单",
     "mingdao": md_block("装机反馈", "wsA", {"工单号": "fldA"})},
    {"name": "超时清单", "enabled": True, "stage": None, "sheet": "全量工单",
     "mingdao": md_block("超时清单", "wsB", {"号码": "fldA"})},
]
task_store.write_task(path, cfg)

app = QApplication.instance() or QApplication([])
win = app_main.MainWindow(path)
app.processEvents()

print("1) 界面上有这个开关，默认不勾")
check("控件存在", hasattr(win, "ck_sync_delete"))
check("默认不勾（不改老行为）", win.ck_sync_delete.isChecked() is False)
check("没勾时「最多删」置灰", win.sp_sync_ratio.isEnabled() is False,
      win.sp_sync_ratio.isEnabled())
check("没勾时「彻底删除」置灰", win.ck_sync_thorough.isEnabled() is False)
check("默认比例 50%", win.sp_sync_ratio.value() == 50, win.sp_sync_ratio.value())

print("2) 勾上 → 两个参数可以改")
win.ck_sync_delete.setChecked(True)
app.processEvents()
check("「最多删」可点", win.sp_sync_ratio.isEnabled() is True)
check("「彻底删除」可点", win.ck_sync_thorough.isEnabled() is True)

print("3) 改成 80% + 彻底删除，采集进当前目标")
win.sp_sync_ratio.setValue(80)
win.ck_sync_thorough.setChecked(True)
cfg2 = win._collect_config()
d = cfg2["mingdao"]["uploads"][0]["mingdao"]["detail"]
check("sync_delete=True", d.get("sync_delete") is True, d)
check("比例存成 0.8", abs(float(d.get("sync_delete_max_ratio")) - 0.8) < 1e-6, d)
check("彻底删除=True", d.get("sync_delete_thorough") is True, d)

print("4) 第 2 个目标不该被带着改（各自独立）")
d2 = cfg2["mingdao"]["uploads"][1]["mingdao"]["detail"]
check("第 2 个目标仍然没勾", not d2.get("sync_delete"), d2)
check("第 2 个目标比例还是默认", float(d2.get("sync_delete_max_ratio") or 0) != 0.8, d2)

print("5) 存盘重开：勾选和参数原样回来")
task_store.write_task(path, cfg2)
win2 = app_main.MainWindow(path)
app.processEvents()
check("重开后还勾着", win2.ck_sync_delete.isChecked() is True)
check("比例还是 80", win2.sp_sync_ratio.value() == 80, win2.sp_sync_ratio.value())
check("彻底删除还勾着", win2.ck_sync_thorough.isChecked() is True)

print("6) 切到第 2 个目标：显示它自己的（没勾）")
win2.cmb_upload.setCurrentIndex(1)
win2._on_upload_changed(1)
app.processEvents()
check("第 2 个目标显示为未勾", win2.ck_sync_delete.isChecked() is False)
win2.cmb_upload.setCurrentIndex(0)
win2._on_upload_changed(0)
app.processEvents()
check("切回第 1 个：还是勾着", win2.ck_sync_delete.isChecked() is True)
check("第 1 个比例还是 80", win2.sp_sync_ratio.value() == 80,
      win2.sp_sync_ratio.value())

print("7) 取消勾选 → 存盘后是 False，参数留着但置灰")
win2.ck_sync_delete.setChecked(False)
app.processEvents()
check("置灰回来了", win2.sp_sync_ratio.isEnabled() is False)
cfg3 = win2._collect_config()
d = cfg3["mingdao"]["uploads"][0]["mingdao"]["detail"]
check("存成 False", d.get("sync_delete") is False, d)
check("比例仍保留 0.8（下次勾上不用重设）",
      abs(float(d.get("sync_delete_max_ratio")) - 0.8) < 1e-6, d)

for w in (win, win2):
    try:
        w.close()
    except Exception:
        pass

print(f"\n{_ok} 过 / {_fail} 失败")
sys.exit(1 if _fail else 0)
