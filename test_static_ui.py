# -*- coding: utf-8 -*-
"""界面「上传前复制成静态表」回归（offscreen，不联网）。

要保证：
  1. 新任务默认就是「自动识别」，不用配也能转 LET 表；
  2. 取消勾选 = mode=off，上传照旧读原表；
  3. 指定表 / 表名 / 保留原表 都存得进任务文件，重开能原样回显；
  4. 两个上传目标互不串。

跑法：python test_static_ui.py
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
import stages as stages_mod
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


tmp = tempfile.mkdtemp(prefix="qlstaticui_")
task_store.TASKS_DIR = os.path.join(tmp, "tasks")
task_store.BASE_DIR = tmp
notify.LOGS_DIR = os.path.join(tmp, "logs")
app_settings.SETTINGS_PATH = os.path.join(tmp, "app_settings.json")

for fn in ("information", "warning", "critical"):
    setattr(QMessageBox, fn, staticmethod(lambda *a, **k: None))
QMessageBox.question = staticmethod(
    lambda *a, **k: QMessageBox.StandardButton.Yes)

name = "静态化测试"
path = task_store.task_path(name)
cfg = task_store.new_task_data(name)
cfg["mingdao"]["mode"] = "detail"
cfg["mingdao"]["detail"] = {"sheet": "全量工单", "start_row": 3,
                            "col_map": {}, "auto_create": False,
                            "auto_cols": [], "on_existing": "update"}
cfg["mingdao"]["worksheet_id"] = "wsA"
cfg["template"]["sheets"] = [{"sheet": "全量工单", "start_col": "A",
                              "columns": [], "formula_cols": [],
                              "formula_template_row": None, "text_cols": [],
                              "full_replace": True,
                              "overwrite_template": False}]
task_store.write_task(path, cfg)

app = QApplication.instance() or QApplication([])
win = app_main.MainWindow(path)
win.resize(1500, 980)
win.show()
app.processEvents()

print("1) 默认就是「自动识别」，不用配")
check("勾上了", win.ck_static.isChecked())
check("模式=自动识别", win.cmb_static_mode.currentData() == "auto",
      win.cmb_static_mode.currentData())
check("自动模式下「指定表」不可填", not win.cmb_static_src.isEnabled())
check("保留原表默认勾上", win.ck_static_keep.isChecked())
ups = stages_mod.normalize_uploads(win._collect_config())
check("存盘是 auto", ups[0]["static"]["mode"] == "auto", ups[0]["static"])

print("2) 取消勾选 = 传原表")
win.ck_static.setChecked(False)
app.processEvents()
ups = stages_mod.normalize_uploads(win._collect_config())
check("mode=off", ups[0]["static"]["mode"] == "off", ups[0]["static"])
check("其它控件灰掉", not win.cmb_static_mode.isEnabled())

print("3) 指定表 + 自定义名 + 不保留原表")
win.ck_static.setChecked(True)
win.cmb_static_mode.setCurrentIndex(1)          # 指定表 → 静态
app.processEvents()
check("指定模式下「指定表」可填", win.cmb_static_src.isEnabled())
win.cmb_static_src.setCurrentText("区县自动化展示-超五天当月需处理在途工单")
win.ed_static_name.setText("装机静态明细")
win.ck_static_keep.setChecked(False)
app.processEvents()
ups = stages_mod.normalize_uploads(win._collect_config())
st = ups[0]["static"]
check("mode=manual", st["mode"] == "manual", st)
check("源表记住了", st["source"] == "区县自动化展示-超五天当月需处理在途工单", st)
check("自定义名记住了", st["name"] == "装机静态明细", st)
check("keep=False 记住了", st["keep"] is False, st)

print("4) 存盘重开，原样回显")
task_store.write_task(path, win._collect_config())
win2 = app_main.MainWindow(path)
app.processEvents()
check("重开后还勾着", win2.ck_static.isChecked())
check("重开后模式=指定", win2.cmb_static_mode.currentData() == "manual",
      win2.cmb_static_mode.currentData())
check("重开后源表还在",
      win2.cmb_static_src.currentText() == "区县自动化展示-超五天当月需处理在途工单",
      win2.cmb_static_src.currentText())
check("重开后表名还在", win2.ed_static_name.text() == "装机静态明细",
      win2.ed_static_name.text())
check("重开后 keep 还是没勾", not win2.ck_static_keep.isChecked())

print("5) 新增一个目标：复制当前配置，但改它不影响原来那个")
win2._on_upload_add()
app.processEvents()
check("新目标是复制来的（还是指定模式）",
      win2.cmb_static_mode.currentData() == "manual",
      win2.cmb_static_mode.currentData())
win2.cmb_static_mode.setCurrentIndex(0)          # 改成自动识别
win2.ed_static_name.setText("")
win2.cmb_static_src.setCurrentText("")
win2.ck_static_keep.setChecked(True)
app.processEvents()
ups = stages_mod.normalize_uploads(win2._collect_config())
check("第 1 个目标没被改", ups[0]["static"]["mode"] == "manual", ups[0]["static"])
check("第 2 个目标改成自动", ups[1]["static"]["mode"] == "auto", ups[1]["static"])
check("第 2 个目标的表名是空的", ups[1]["static"]["name"] == "", ups[1]["static"])
check("第 2 个目标保留原表", ups[1]["static"]["keep"] is True, ups[1]["static"])

win.close()
win2.close()
print(f"\n{_ok} 过 / {_fail} 失败")
sys.exit(1 if _fail else 0)
