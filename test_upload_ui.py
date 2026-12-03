# -*- coding: utf-8 -*-
"""界面「上传目标」回归（offscreen，不联网）。

要保证：
  1. 老任务打开后只有 1 个上传目标，界面照旧能用；
  2. 「新增」= 复制当前目标，改它的工作表不影响原来的目标；
  3. 切目标时各自的工作表/映射互不串；
  4. 关掉某个目标、删掉某个目标都能存进任务文件。

跑法：python test_upload_ui.py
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


tmp = tempfile.mkdtemp(prefix="qluploadui_")
task_store.TASKS_DIR = os.path.join(tmp, "tasks")
task_store.BASE_DIR = tmp
notify.LOGS_DIR = os.path.join(tmp, "logs")
app_settings.SETTINGS_PATH = os.path.join(tmp, "app_settings.json")

for fn in ("information", "warning", "critical"):
    setattr(QMessageBox, fn, staticmethod(lambda *a, **k: None))
QMessageBox.question = staticmethod(
    lambda *a, **k: QMessageBox.StandardButton.Yes)

name = "上传目标测试"
path = task_store.task_path(name)
cfg = task_store.new_task_data(name)
cfg["mingdao"]["mode"] = "detail"
cfg["mingdao"]["detail"] = {"sheet": "全量工单", "start_row": 2,
                            "col_map": {}, "auto_create": False,
                            "auto_cols": [], "on_existing": "update"}
cfg["mingdao"]["worksheet_id"] = "wsA"
cfg["mingdao"]["worksheet_name"] = "装机反馈"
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


def pick_ws(win, wid, wname):
    """模拟在「目标工作表」下拉里选中一张表。"""
    win.cmb_ws.blockSignals(True)
    win.cmb_ws.insertItem(0, f"{wname}（{wid}）", userData=wid)
    win.cmb_ws.setCurrentIndex(0)
    win.cmb_ws.blockSignals(False)


print("1) 老任务打开：1 个上传目标，名字沿用段名")
check("只有一个目标", win.cmb_upload.count() == 1, win.cmb_upload.count())
ups = stages_mod.normalize_uploads(win.cfg)
check("目标表是 wsA", ups[0]["mingdao"].get("worksheet_id") == "wsA",
      ups[0]["mingdao"].get("worksheet_id"))
check("提示写了读哪张 sheet 传哪张表",
      "全量工单" in win.lbl_upload_hint.text(), win.lbl_upload_hint.text())

print("2) 新增一个目标（复制当前），改它的工作表")
pick_ws(win, "wsA", "装机反馈")
win._on_upload_add()
app.processEvents()
check("变成 2 个目标", win.cmb_upload.count() == 2, win.cmb_upload.count())
check("当前停在新加的那个（第 2 个）", win._upload_idx == 1, win._upload_idx)
ups = stages_mod.normalize_uploads(win.cfg)
check("新目标是复制来的：还是 wsA",
      ups[1]["mingdao"].get("worksheet_id") == "wsA",
      ups[1]["mingdao"].get("worksheet_id"))
check("两个目标指向同一个数据段", [u["stage"] for u in ups] == [0, 0], ups)

pick_ws(win, "wsB", "超时台账")
cfg2 = win._collect_config()
ups = stages_mod.normalize_uploads(cfg2)
check("第 2 个目标改成 wsB", ups[1]["mingdao"].get("worksheet_id") == "wsB",
      ups[1]["mingdao"].get("worksheet_id"))
check("第 1 个目标还是 wsA", ups[0]["mingdao"].get("worksheet_id") == "wsA",
      ups[0]["mingdao"].get("worksheet_id"))
check("两个目标读的是同一张 sheet",
      ups[0]["sheet"] == ups[1]["sheet"] == "全量工单",
      [u["sheet"] for u in ups])

print("3) 切回第 1 个目标，看到的是它自己的表")
win._on_upload_changed(0)
app.processEvents()
check("切到第 1 个", win._upload_idx == 0, win._upload_idx)
check("界面上是 wsA", win._ws_id() == "wsA", win._ws_id())
win._on_upload_changed(1)
app.processEvents()
check("切到第 2 个", win._upload_idx == 1, win._upload_idx)
check("界面上是 wsB", win._ws_id() == "wsB", win._ws_id())

print("4) 关掉一个目标（不影响本地生成）")
win.ck_upload_on.setChecked(False)
app.processEvents()
cfg3 = win._collect_config()
ups = stages_mod.normalize_uploads(cfg3)
check("第 2 个目标被关掉", ups[1]["enabled"] is False, ups[1].get("enabled"))
check("第 1 个还开着", ups[0]["enabled"] is True, ups[0].get("enabled"))

print("5) 存盘后重开，两个目标都在")
task_store.write_task(path, win._collect_config())
win2 = app_main.MainWindow(path)
app.processEvents()
check("重开后还是 2 个目标", win2.cmb_upload.count() == 2, win2.cmb_upload.count())
ups = stages_mod.normalize_uploads(win2.cfg)
check("工作表都还在",
      [u["mingdao"].get("worksheet_id") for u in ups] == ["wsA", "wsB"],
      [u["mingdao"].get("worksheet_id") for u in ups])
check("关闭状态也记住了", ups[1]["enabled"] is False, ups[1].get("enabled"))

print("6) 删除一个目标")
win2._on_upload_changed(0)          # 先切到第 1 个（界面要点一下才切）
app.processEvents()
win2._on_upload_del()
app.processEvents()
check("只剩 1 个", win2.cmb_upload.count() == 1, win2.cmb_upload.count())
ups = stages_mod.normalize_uploads(win2.cfg)
check("剩下的是 wsB", ups[0]["mingdao"].get("worksheet_id") == "wsB",
      ups[0]["mingdao"].get("worksheet_id"))

print("7) 只剩一个时不允许删")
win2._on_upload_del()
app.processEvents()
check("还是 1 个", win2.cmb_upload.count() == 1, win2.cmb_upload.count())

win.close()
win2.close()
print(f"\n{_ok} 过 / {_fail} 失败")
sys.exit(1 if _fail else 0)
