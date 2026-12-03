# -*- coding: utf-8 -*-
"""界面「数据段」回归（offscreen，不联网）。

要保证的三件事：
  1. 老任务（配置里没有 stages）打开后自动当成 1 段，界面照旧能用；
  2. 新增段之后再改来源/筛选/写入/明道云，只影响这一段，第一段不动；
  3. 保存到任务文件后重开，段列表和每段的设置都还在。

跑法：python test_stage_ui.py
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


tmp = tempfile.mkdtemp(prefix="qlstageui_")
task_store.TASKS_DIR = os.path.join(tmp, "tasks")
task_store.BASE_DIR = tmp
notify.LOGS_DIR = os.path.join(tmp, "logs")
app_settings.SETTINGS_PATH = os.path.join(tmp, "app_settings.json")

for fn in ("information", "warning", "critical"):
    setattr(QMessageBox, fn, staticmethod(lambda *a, **k: None))
QMessageBox.question = staticmethod(
    lambda *a, **k: QMessageBox.StandardButton.Yes)

name = "多段测试"
path = task_store.task_path(name)
cfg = task_store.new_task_data(name)
# 老式单段配置：顶层 zip / sheets / 明道云目标
cfg["zip"]["name_contains"] = "第一份"
cfg["template"]["sheets"] = [{"sheet": "段A", "start_col": "A",
                              "columns": [], "formula_cols": [],
                              "formula_template_row": None, "text_cols": [],
                              "full_replace": True,
                              "overwrite_template": False}]
cfg["mingdao"]["mode"] = "detail"
cfg["mingdao"]["worksheet_id"] = "ws_A"
cfg["mingdao"]["detail"] = {"sheet": "段A", "start_row": 2,
                            "col_map": {"区县": "c_a"}, "auto_cols": [],
                            "auto_create": False, "on_existing": "update"}
task_store.write_task(path, cfg)

app = QApplication([])
win = app_main.MainWindow(path)

print("1) 老任务：自动当成 1 段")
check("段条存在", hasattr(win, "cmb_stage"))
check("下拉只有 1 项", win.cmb_stage.count() == 1, win.cmb_stage.count())
check("当前段 = 0", win._stage_idx() == 0, win._stage_idx())
check("段里有老配置的来源",
      win._cur_stage()["zip"].get("name_contains") == "第一份",
      win._cur_stage()["zip"])
check("段里有老的写入 sheet",
      [s["sheet"] for s in win._cur_stage()["sheets"]] == ["段A"],
      win._cur_stage()["sheets"])

print("2) 新增一段（复制当前段），改它的来源和 sheet")
win._on_stage_add()
check("变成 2 段", win.cmb_stage.count() == 2, win.cmb_stage.count())
check("当前切到第 2 段", win._stage_idx() == 1, win._stage_idx())
win.ed_zip_contains.setText("第二份")
win.cmb_src_sheet.setCurrentText("段B")
out = win._collect_config()
st = out.get("stages") or []
check("配置里有 2 段", len(st) == 2, len(st))
check("第 1 段来源没被改", st[0]["zip"].get("name_contains") == "第一份",
      st[0]["zip"].get("name_contains"))
check("第 2 段来源是第二份", st[1]["zip"].get("name_contains") == "第二份",
      st[1]["zip"].get("name_contains"))
check("第 1 段 sheet 还是段A",
      [s["sheet"] for s in st[0]["sheets"]] == ["段A"], st[0]["sheets"])
check("顶层镜像 = 当前段（第2段）",
      out["zip"].get("name_contains") == "第二份",
      out["zip"].get("name_contains"))

print("3) 段的明道云目标互不影响")
# 目标工作表在界面上是「名称（ID）」下拉，可编辑；直接填 ID 即可
win.cmb_ws.setCurrentText("ws_B")
out2 = win._collect_config()
st2 = out2["stages"]
check("第2段目标 = ws_B", st2[1]["mingdao"].get("worksheet_id") == "ws_B",
      st2[1].get("mingdao"))
check("第1段目标还是 ws_A", st2[0]["mingdao"].get("worksheet_id") == "ws_A",
      st2[0].get("mingdao"))

print("4) 切回第 1 段，界面要跟着变")
win._switch_stage(0)
check("当前段 = 0", win._stage_idx() == 0, win._stage_idx())
check("来源控件显示第一份",
      win.ed_zip_contains.text().strip() == "第一份",
      win.ed_zip_contains.text())
check("目标工作表显示 ws_A",
      win._ws_id() == "ws_A" or win.cfg["mingdao"].get("worksheet_id") == "ws_A",
      win.cfg["mingdao"].get("worksheet_id"))

print("5) 重开任务：段列表和内容都在")
win._save_config()
win2 = app_main.MainWindow(path)
check("重开后还是 2 段", win2.cmb_stage.count() == 2, win2.cmb_stage.count())
got = win2.cfg.get("stages") or []
check("第 1 段来源保住", got and got[0]["zip"].get("name_contains") == "第一份",
      got[0].get("zip") if got else None)
check("第 2 段来源保住", len(got) > 1
      and got[1]["zip"].get("name_contains") == "第二份",
      got[1].get("zip") if len(got) > 1 else None)
check("pipeline 读得到 2 段", len(stages_mod.normalize_stages(win2.cfg)) == 2,
      len(stages_mod.normalize_stages(win2.cfg)))

print("6) 删除一段（先切到第 2 段再删）")
win2._switch_stage(1)
check("已切到第 2 段",
      win2._cur_stage()["zip"].get("name_contains") == "第二份",
      win2._cur_stage()["zip"].get("name_contains"))
win2._on_stage_del()
check("删完剩 1 段", win2.cmb_stage.count() == 1, win2.cmb_stage.count())
check("剩下的是第 1 段",
      win2._cur_stage()["zip"].get("name_contains") == "第一份",
      win2._cur_stage()["zip"].get("name_contains"))

print("7) 缺文件行为能存下来")
win2.cmb_stage_miss.setCurrentIndex(1)          # 整个任务失败
win2._on_stage_meta_changed()
out3 = win2._collect_config()
check("on_missing = fail",
      (out3.get("stages") or [{}])[0].get("on_missing") == "fail",
      out3.get("stages"))

print()
print(f"{_ok} 过 / {_fail} 失败")
sys.exit(1 if _fail else 0)
