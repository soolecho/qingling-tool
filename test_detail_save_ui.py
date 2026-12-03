# -*- coding: utf-8 -*-
"""
「明细上传」参数保存/回显回归（offscreen，不联网）

针对现场反馈的两个问题：
1. 从 Excel 选列后自动建了字段，但保存配置重开后，只有手工选过的列还在
   —— 留空的 auto_cols 也要还原出来；
2. 新加的「已存在的行：更新/跳过」要能存进任务文件、重开能读回来。

跑法：python test_detail_save_ui.py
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


tmp = tempfile.mkdtemp(prefix="qldet_")
task_store.TASKS_DIR = os.path.join(tmp, "tasks")
task_store.BASE_DIR = tmp
notify.LOGS_DIR = os.path.join(tmp, "logs")
app_settings.SETTINGS_PATH = os.path.join(tmp, "app_settings.json")

name = "明细参数测试"
path = task_store.task_path(name)
cfg = task_store.new_task_data(name)
cfg["mingdao"]["mode"] = "detail"
cfg["mingdao"]["detail"] = {
    "sheet": "通报",
    "start_row": 3,
    # 手工选过的两列
    "col_map": {"区县": "c_qx", "工单量": "c_num"},
    # 靠列名自动新建的三列（之前重开就丢了）
    "auto_cols": ["投诉内容", "处理人", "备注"],
    "auto_create": True,
    "on_existing": "skip",
}
task_store.write_task(path, cfg)

for fn in ("information", "warning", "critical"):
    setattr(QMessageBox, fn, staticmethod(lambda *a, **k: None))

app = QApplication([])
win = app_main.MainWindow(path)

print("1) 打开任务：明细列全部还原")
check("3 个自动列 + 2 个手工列 = 5 行", win.tbl_detail.rowCount() == 5,
      str(win.tbl_detail.rowCount()))
cols = [win._cell_text(win.tbl_detail, r, 0)
        for r in range(win.tbl_detail.rowCount())]
check("留空的自动列还在", all(c in cols for c in ("投诉内容", "处理人", "备注")),
      str(cols))
check("手工列也在", all(c in cols for c in ("区县", "工单量")), str(cols))


def cid_at(r):
    return win._cell_text(win.tbl_detail, r, 1, prefer_data=True)


by_col = {win._cell_text(win.tbl_detail, r, 0): cid_at(r)
          for r in range(win.tbl_detail.rowCount())}
check("手工列保持原映射", by_col.get("区县") == "c_qx", str(by_col))
check("自动列下拉留空（等运行时按列名建）", by_col.get("投诉内容") == "",
      str(by_col.get("投诉内容")))

print("2) 其他参数回显")
check("源Sheet", win.cmb_src_sheet.currentText().strip() == "通报",
      win.cmb_src_sheet.currentText())
check("起始行", win.sp_src_row.value() == 3, str(win.sp_src_row.value()))
check("自动新建勾着", win.ck_auto_create.isChecked())
check("已存在的行 = 跳过", win.cmb_on_existing.currentData() == "skip",
      str(win.cmb_on_existing.currentData()))

print("3) 再保存一次不丢参数")
out = win._collect_config()
det = out["mingdao"]["detail"]
check("mode 还是明细", out["mingdao"]["mode"] == "detail",
      str(out["mingdao"]["mode"]))
check("col_map 两项", det["col_map"] == {"区县": "c_qx", "工单量": "c_num"},
      str(det["col_map"]))
check("auto_cols 三项都在", sorted(det["auto_cols"]) ==
      sorted(["投诉内容", "处理人", "备注"]), str(det["auto_cols"]))
check("auto_create 保留", det["auto_create"] is True, str(det["auto_create"]))
check("on_existing 保留 skip", det["on_existing"] == "skip",
      str(det.get("on_existing")))
check("起始行保留", det["start_row"] == 3, str(det["start_row"]))

print("4) 改成「更新原行」也能存下去")
win.cmb_on_existing.setCurrentIndex(0)          # update
out2 = win._collect_config()
check("存成 update", out2["mingdao"]["detail"]["on_existing"] == "update",
      str(out2["mingdao"]["detail"].get("on_existing")))
# 真的写盘再读回来
task_store.write_task(path, out2)
back = task_store.read_task(path)
check("写盘后读回来还是 update",
      (back["mingdao"].get("detail") or {}).get("on_existing") == "update",
      str((back["mingdao"].get("detail") or {}).get("on_existing")))
check("auto_cols 也落盘了",
      len((back["mingdao"].get("detail") or {}).get("auto_cols") or []) == 3,
      str((back["mingdao"].get("detail") or {}).get("auto_cols")))

print("5) 老任务文件没有 on_existing 时默认 update")
cfg2 = task_store.new_task_data("老任务")
cfg2["mingdao"]["detail"] = {"sheet": "通报", "start_row": 2,
                             "col_map": {"区县": "c_qx"}}   # 没有新字段
p2 = task_store.task_path("老任务")
task_store.write_task(p2, cfg2)
win2 = app_main.MainWindow(p2)
check("默认落在「更新原行」", win2.cmb_on_existing.currentData() == "update",
      str(win2.cmb_on_existing.currentData()))
check("老任务只有 1 行映射", win2.tbl_detail.rowCount() == 1,
      str(win2.tbl_detail.rowCount()))
d2 = win2._collect_config()["mingdao"]["detail"]
check("采集时补上默认值", d2.get("on_existing") == "update", str(d2))

print()
if _fail:
    print(f"DETAIL SAVE UI TESTS FAIL（通过 {_ok}，失败 {_fail}）")
    sys.exit(1)
print(f"DETAIL SAVE UI TESTS PASS（{_ok} 项全过）")
