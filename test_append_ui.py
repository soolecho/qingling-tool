# -*- coding: utf-8 -*-
"""界面「写入方式（append）」回归（offscreen，不联网）。

要保证：
  1. 任务文件里 append=True 打开后，写入表那一行显示「追加到上一条之后」；
  2. 界面改回「全量替换」，存下来的配置就是 False（不能永远是 True）；
  3. 保存到任务文件再重开，append 还在（用户的规矩：所有新功能都要能存进配置）。

跑法：python test_append_ui.py
"""
import os
import sys
import tempfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from PyQt6.QtWidgets import QApplication, QComboBox, QMessageBox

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


tmp = tempfile.mkdtemp(prefix="qlappendui_")
task_store.TASKS_DIR = os.path.join(tmp, "tasks")
task_store.BASE_DIR = tmp
notify.LOGS_DIR = os.path.join(tmp, "logs")
app_settings.SETTINGS_PATH = os.path.join(tmp, "app_settings.json")
for fn in ("information", "warning", "critical"):
    setattr(QMessageBox, fn, staticmethod(lambda *a, **k: None))

name = "接龙测试"
path = task_store.task_path(name)
cfg = task_store.new_task_data(name)


def wrow(sheet, append, start="A"):
    return {"sheet": sheet, "start_col": start, "columns": [],
            "formula_cols": ["H"], "formula_template_row": None,
            "text_cols": [], "full_replace": True, "append": append,
            "overwrite_template": False}


cfg["template"]["sheets"] = [wrow("汇总", False), wrow("汇总", True),
                             wrow("明细", False)]
task_store.write_task(path, cfg)

app = QApplication([])
win = app_main.MainWindow(path)

print("1) 打开任务：三行写入配置，第二行是追加")
check("写入表 3 行", win.tbl_write.rowCount() == 3, win.tbl_write.rowCount())
check("表头有「写入方式」列",
      win.tbl_write.horizontalHeaderItem(7).text() == "写入方式",
      win.tbl_write.horizontalHeaderItem(7))
cb = [win.tbl_write.cellWidget(r, 7) for r in range(3)]
check("三格都是下拉框", all(isinstance(c, QComboBox) for c in cb), cb)
check("第 1 行 = 全量替换", cb[0].currentData() == "replace", cb[0].currentData())
check("第 2 行 = 追加", cb[1].currentData() == "append", cb[1].currentData())
check("第 3 行 = 全量替换", cb[2].currentData() == "replace", cb[2].currentData())

print("2) 采集出来的配置对得上")
out = win._collect_config()
sheets = out["template"]["sheets"]
check("append 依次是 False/True/False",
      [s.get("append") for s in sheets] == [False, True, False],
      [s.get("append") for s in sheets])
check("起始列没被串掉", [s["start_col"] for s in sheets] == ["A", "A", "A"],
      [s["start_col"] for s in sheets])

print("3) 界面改回「全量替换」，采集结果要跟着变（不能写死 True）")
cb[1].setCurrentIndex(0)
out2 = win._collect_config()
check("改完是 False", out2["template"]["sheets"][1].get("append") is False,
      out2["template"]["sheets"][1].get("append"))
cb[1].setCurrentIndex(1)

print("4) 保存任务再重开，append 还在")
cfg2 = win._collect_config()
task_store.write_task(path, cfg2)
win2 = app_main.MainWindow(path)
cb2 = [win2.tbl_write.cellWidget(r, 7) for r in range(3)]
check("重开后第 2 行还是追加", cb2[1].currentData() == "append",
      cb2[1].currentData())
check("重开后采集还是 True",
      win2._collect_config()["template"]["sheets"][1].get("append") is True)

print()
if _fail:
    print(f"✘ {_fail} 项失败 / {_ok} 项通过")
    sys.exit(1)
print(f"✔ 全部通过（{_ok} 项）")
