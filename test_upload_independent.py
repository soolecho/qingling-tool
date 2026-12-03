# -*- coding: utf-8 -*-
"""上传目标必须「独立于数据段」且「彼此独立」——用户报的两个 bug。

1. 两个数据段，但只想配一个明道云目标 → 不能自动变成两个目标；
2. 改第 2 个目标的字段对照/比对，第 1 个目标不能跟着变（以前会串，
   因为界面拿「顶层那份（= 上一个编辑的目标）」当默认值继承）。

跑法：python test_upload_independent.py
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


tmp = tempfile.mkdtemp(prefix="qlupind_")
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


def md_cfg(ws, wid, cols, field_map=None):
    return {"push_enabled": True, "worksheet_id": wid, "worksheet_name": ws,
            "view_id": "", "mode": "detail", "key_control_id": "",
            "field_map": field_map or {}, "summary_cells": {},
            "detail": {"sheet": "", "start_row": 2, "col_map": cols,
                       "auto_create": False, "auto_cols": [],
                       "on_existing": "update"},
            "push_filter": {}, "prefilter": {}, "option_value_type": 1}


name = "两段一目标"
path = task_store.task_path(name)
cfg = task_store.new_task_data(name)
cfg["template"]["sheets"] = [sheet("全量工单"), sheet("超时台账")]
cfg["stages"] = [
    {"name": "工单段", "enabled": True, "on_missing": "skip", "zip": {},
     "filter": {}, "type_convert": {}, "column_map": {}, "source_sheet": "",
     "sheets": [sheet("全量工单")],
     "mingdao": dict(md_cfg("装机反馈", "wsA", {"工单号": "fldA"}),
                     detail={"sheet": "全量工单", "start_row": 2,
                             "col_map": {"工单号": "fldA"}, "auto_create": False,
                             "auto_cols": [], "on_existing": "update"})},
    {"name": "超时段", "enabled": True, "on_missing": "skip", "zip": {},
     "filter": {}, "type_convert": {}, "column_map": {}, "source_sheet": "",
     "sheets": [sheet("超时台账")],
     "mingdao": dict(md_cfg("超时清单", "wsB", {"号码": "fldC"}),
                     detail={"sheet": "超时台账", "start_row": 2,
                             "col_map": {"号码": "fldC"}, "auto_create": False,
                             "auto_cols": [], "on_existing": "update"})},
]
# 用户自己只建了一个目标（读第一段的表）
one = md_cfg("装机反馈", "wsA", {"工单号": "fldA", "处理人": "fldB"},
             field_map={"汇总值": "fldSum"})
one["detail"]["sheet"] = "全量工单"
cfg["mingdao"]["uploads"] = [
    {"name": "装机反馈", "enabled": True, "stage": 0, "sheet": "全量工单",
     "mingdao": one},
]
task_store.write_task(path, cfg)

app = QApplication.instance() or QApplication([])
win = app_main.MainWindow(path)
win.resize(1500, 980)
app.processEvents()

print("1) 两个数据段 + 用户只配了一个目标 → 就只显示一个")
check("只显示 1 个目标", win.cmb_upload.count() == 1, win.cmb_upload.count())
check("这个目标是 wsA", win._ws_id() == "wsA", win._ws_id())
check("明细映射 2 行", win.tbl_detail.rowCount() == 2,
      [win.tbl_detail.item(r, 0).text() for r in range(win.tbl_detail.rowCount())])
check("汇总映射 1 行", win.tbl_fields.rowCount() == 1, win.tbl_fields.rowCount())

print("2) 切到第 2 个数据段：目标不跟着变")
win._collect_config()
win._switch_stage(1)
app.processEvents()
check("目标还是第 1 个", win._upload_idx == 0, win._upload_idx)
check("界面还是 wsA", win._ws_id() == "wsA", win._ws_id())
check("明细映射没变", win.tbl_detail.rowCount() == 2, win.tbl_detail.rowCount())
win._switch_stage(0)
app.processEvents()

print("3) 新增第 2 个目标，改成 wsB 并删掉它的列 —— 第 1 个不能跟着变")
win._on_upload_add()
app.processEvents()
check("变成 2 个目标", win.cmb_upload.count() == 2, win.cmb_upload.count())
check("停在新加的第 2 个", win._upload_idx == 1, win._upload_idx)
win.cmb_ws.insertItem(0, "超时清单（wsB）", userData="wsB")
win.cmb_ws.setCurrentIndex(0)
win.tbl_detail.selectAll()
win._del_detail_rows()
win.tbl_fields.selectAll()
win._del_field_rows()
app.processEvents()
cfg2 = win._collect_config()
ups = stages_mod.normalize_uploads(cfg2)
check("第 2 个目标：工作表 wsB", ups[1]["mingdao"].get("worksheet_id") == "wsB",
      ups[1]["mingdao"].get("worksheet_id"))
check("第 2 个目标：明细列清空了",
      ups[1]["mingdao"]["detail"]["col_map"] == {},
      ups[1]["mingdao"]["detail"]["col_map"])
check("第 2 个目标：汇总也清空了",
      ups[1]["mingdao"].get("field_map") == {}, ups[1]["mingdao"].get("field_map"))
check("第 1 个目标：工作表还是 wsA",
      ups[0]["mingdao"].get("worksheet_id") == "wsA",
      ups[0]["mingdao"].get("worksheet_id"))
check("第 1 个目标：明细 2 列还在",
      ups[0]["mingdao"]["detail"]["col_map"] == {"工单号": "fldA",
                                                 "处理人": "fldB"},
      ups[0]["mingdao"]["detail"]["col_map"])
check("第 1 个目标：汇总字段还在",
      ups[0]["mingdao"].get("field_map") == {"汇总值": "fldSum"},
      ups[0]["mingdao"].get("field_map"))

print("4) 切回第 1 个目标，界面上看到的是它自己的配置")
win._on_upload_changed(0)
app.processEvents()
check("明细 2 行", win.tbl_detail.rowCount() == 2,
      [win.tbl_detail.item(r, 0).text() for r in range(win.tbl_detail.rowCount())])
check("汇总 1 行（没被第 2 个目标的空表带跑）",
      win.tbl_fields.rowCount() == 1, win.tbl_fields.rowCount())
check("工作表是 wsA", win._ws_id() == "wsA", win._ws_id())

print("5) 关掉第 2 个目标，不影响第 1 个")
win._on_upload_changed(1)
app.processEvents()
win.ck_upload_on.setChecked(False)
app.processEvents()
cfg3 = win._collect_config()
ups = stages_mod.normalize_uploads(cfg3)
check("第 2 个关了", ups[1]["enabled"] is False, ups[1]["enabled"])
check("第 1 个还开着", ups[0]["enabled"] is True, ups[0]["enabled"])

print("6) 存盘重开：仍是 2 个目标，各自配置不同")
task_store.write_task(path, win._collect_config())
win2 = app_main.MainWindow(path)
app.processEvents()
ups = stages_mod.normalize_uploads(win2.cfg)
check("2 个目标", len(ups) == 2, len(ups))
check("工作表分别是 wsA / wsB",
      [u["mingdao"].get("worksheet_id") for u in ups] == ["wsA", "wsB"],
      [u["mingdao"].get("worksheet_id") for u in ups])
check("第 1 个的列还在", len(ups[0]["mingdao"]["detail"]["col_map"]) == 2,
      ups[0]["mingdao"]["detail"]["col_map"])
check("第 2 个还是空的", ups[1]["mingdao"]["detail"]["col_map"] == {},
      ups[1]["mingdao"]["detail"]["col_map"])

print("7) 删掉第 2 个目标：第 1 个完好，且不会再「自动长出」第 2 个")
win2._on_upload_changed(1)          # 「删除」删的是当前选中的那个
app.processEvents()
win2._on_upload_del()
app.processEvents()
check("只剩 1 个", win2.cmb_upload.count() == 1, win2.cmb_upload.count())
ups = stages_mod.normalize_uploads(win2.cfg)
check("剩下的是 wsA", ups[0]["mingdao"].get("worksheet_id") == "wsA",
      ups[0]["mingdao"].get("worksheet_id"))
check("列还在", len(ups[0]["mingdao"]["detail"]["col_map"]) == 2,
      ups[0]["mingdao"]["detail"]["col_map"])

task_store.write_task(path, win2._collect_config())
win3 = app_main.MainWindow(path)
app.processEvents()
check("重开后还是 1 个（没按 2 个数据段自动补成 2 个）",
      win3.cmb_upload.count() == 1, win3.cmb_upload.count())

for w in (win, win2, win3):
    try:
        w.close()
    except Exception:
        pass


# --------------------------------------------------------------------- 8)
# 老任务（配置里还没有 uploads 这个键）升级上来时，不能因为「有 2 个数据段」
# 就自动冒出 2 个一模一样的目标 —— 用户原话：「我只需要一段明道云设置就够了」
print("8) 老任务迁移：两段明道云配得一模一样 → 只迁出 1 个目标")
_tgt = {"worksheet_id": "wsX", "worksheet_name": "装机反馈", "mode": "detail",
        "detail": {"sheet": "全量工单", "col_map": {"A": "f1"}}}
legacy_same = {
    "mingdao": {"push_enabled": True, "app_key": "AK", "secret_key": "SK",
                "base_url": "http://x",
                "detail": {"sheet": "全量工单", "col_map": {"A": "f1"}}},
    "stages": [
        {"name": "段1", "sheets": [{"sheet": "全量工单"}],
         "mingdao": dict(_tgt)},
        {"name": "段2", "sheets": [{"sheet": "全量工单"}],
         "mingdao": dict(_tgt)},
    ],
}
ups = stages_mod.normalize_uploads(legacy_same)
check("只迁出 1 个目标", len(ups) == 1, [u["name"] for u in ups])
check("目标保留着工作表", ups[0]["mingdao"].get("worksheet_id") == "wsX",
      ups[0]["mingdao"].get("worksheet_id"))

print("9) 老任务迁移：两段配的是不同工作表 → 还是各迁一个（不合并掉）")
legacy_diff = {
    "mingdao": {"push_enabled": True, "app_key": "AK", "secret_key": "SK",
                "base_url": "http://x"},
    "stages": [
        {"name": "段1", "sheets": [{"sheet": "全量工单"}],
         "mingdao": {"worksheet_id": "ws1", "mode": "detail",
                     "detail": {"sheet": "全量工单"}}},
        {"name": "段2", "sheets": [{"sheet": "通报"}],
         "mingdao": {"worksheet_id": "ws2", "mode": "detail",
                     "detail": {"sheet": "通报"}}},
    ],
}
ups = stages_mod.normalize_uploads(legacy_diff)
check("迁出 2 个目标", len(ups) == 2, [u["name"] for u in ups])
check("工作表分别是 ws1 / ws2",
      [u["mingdao"].get("worksheet_id") for u in ups] == ["ws1", "ws2"],
      [u["mingdao"].get("worksheet_id") for u in ups])

print("10) 迁完之后（存盘写入了 uploads）就再也不从段里推了")
legacy_diff["mingdao"]["uploads"] = [
    {"name": "只留一个", "enabled": True, "stage": 0, "sheet": "全量工单",
     "mingdao": {"worksheet_id": "ws1", "mode": "detail",
                 "detail": {"sheet": "全量工单"}}},
]
ups = stages_mod.normalize_uploads(legacy_diff)
check("严格按 uploads 来，1 个", len(ups) == 1, [u["name"] for u in ups])
check("名字是用户起的", ups[0]["name"] == "只留一个", ups[0]["name"])

print(f"\n{_ok} 过 / {_fail} 失败")
sys.exit(1 if _fail else 0)
