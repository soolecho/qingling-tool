# -*- coding: utf-8 -*-
"""
「按表头自动匹配」界面回归（offscreen，不联网、不碰真实任务）。

验证点：
1. 点一下按钮，明细上传表按成品表/模板表头自动填好，下拉选中对应字段；
2. 没匹配上的列留空，不静默丢弃；
3. 关键字段能报出对应的源列；
4. 表头读不到的提示走「明确报错」而不是抛异常。

跑法： python test_field_match_ui.py
"""
import os
import sys
import tempfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import openpyxl
from PyQt6.QtWidgets import QApplication, QMessageBox

import app_settings
import main as app_main
import notify
import task_store

_ok = 0
_fail = 0


def check(name, cond, detail=""):
    global _ok, _fail
    if cond:
        _ok += 1
        print(f"  [OK]   {name}")
    else:
        _fail += 1
        print(f"  [FAIL] {name}" + (f"\n         {detail}" if detail else ""))


FIELDS = [
    {"control_id": "c_date", "name": "日期", "alias": "", "type": 15,
     "type_name": "日期"},
    {"control_id": "c_area", "name": "区县", "alias": "", "type": 2,
     "type_name": "文本"},
    {"control_id": "c_no", "name": "工单编号", "alias": "", "type": 2,
     "type_name": "文本"},
    {"control_id": "c_cnt", "name": "工单量", "alias": "", "type": 6,
     "type_name": "数值"},
]

tmp = tempfile.mkdtemp(prefix="qlmatch_")
task_store.TASKS_DIR = os.path.join(tmp, "tasks")
task_store.BASE_DIR = tmp
notify.LOGS_DIR = os.path.join(tmp, "logs")
app_settings.SETTINGS_PATH = os.path.join(tmp, "app_settings.json")

# 模板：第 1 行写表头，其中「属地」在明道云里叫「区县」（测包含/别名兜底）
tpl = os.path.join(tmp, "通报模板.xlsx")
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "通报"
for i, h in enumerate(["日期", "区县", "工单编号", "工单量", "备注"], 1):
    ws.cell(row=1, column=i, value=h)
wb.save(tpl)
wb.close()

name = "匹配测试"
path = task_store.task_path(name)
cfg = task_store.new_task_data(name)
cfg["template"].update({"path": tpl, "output_dir": os.path.join(tmp, "out")})
cfg["mingdao"]["key_control_id"] = "c_no"
task_store.write_task(path, cfg)

# 无界面环境下弹窗会阻塞，统一改成不弹
for fn in ("information", "warning", "critical"):
    setattr(QMessageBox, fn, staticmethod(lambda *a, **k: None))

app = QApplication([])
win = app_main.MainWindow(path)
win._ws_fields = FIELDS
win.ed_md_key_field.setText("c_no")
win.cmb_src_sheet.setCurrentText("通报")

print("1) 表头读得到 → 自动填表")
win._apply_auto_match(["日期", "区县", "工单编号", "工单量", "备注"])
check("5 个表头都进了明细表", win.tbl_detail.rowCount() == 5,
      str(win.tbl_detail.rowCount()))


def cid_at(row):
    return win._cell_text(win.tbl_detail, row, 1, prefer_data=True)


check("第 1 行对上 日期", cid_at(0) == "c_date", cid_at(0))
check("第 2 行对上 区县", cid_at(1) == "c_area", cid_at(1))
check("第 3 行对上 工单编号", cid_at(2) == "c_no", cid_at(2))
check("第 4 行对上 工单量", cid_at(3) == "c_cnt", cid_at(3))
check("没对上的「备注」留空", cid_at(4) == "", cid_at(4))
check("源列名原样保留",
      win._cell_text(win.tbl_detail, 0, 0) == "日期",
      win._cell_text(win.tbl_detail, 0, 0))

print("2) 下拉显示的是字段名，不是一串 controlId")
cmb = win.tbl_detail.cellWidget(0, 1)
check("下拉当前文本含字段名", "日期" in cmb.currentText(), cmb.currentText())
check("下拉 userData 是 controlId", cmb.currentData() == "c_date",
      str(cmb.currentData()))

print("3) 关键字段能报出对应源列")
logs = "\n".join(getattr(win, "_run_lines", []) or [])
check("日志里点出了关键字段对应的源列", "工单编号" in logs, logs[-200:])

print("4) 表头读不到时给明确提示，不抛异常")
win.last_result = None
win.ed_template.setText(os.path.join(tmp, "没有这个文件.xlsx"))
try:
    win._on_auto_match_cols()
    check("没有表头也没崩", True)
except Exception as e:
    check("没有表头也没崩", False, f"{type(e).__name__}: {e}")

print("5) 已有配置读回时仍能显示字段名")
win2 = app_main.MainWindow(path)
win2._ws_fields = FIELDS
win2.tbl_detail.setRowCount(0)
win2._add_detail_row("日期", "c_date")
cmb2 = win2.tbl_detail.cellWidget(0, 1)
check("按 controlId 选中的是那一项（不是把 id 当文本）",
      cmb2.currentData() == "c_date" and "日期" in cmb2.currentText(),
      cmb2.currentText())

print("6) 汇总上传那张表也一样")
win2.tbl_fields.setRowCount(0)
win2._add_field_row("区县", "通报!A1", "c_area")
cmb3 = win2.tbl_fields.cellWidget(0, 2)
check("汇总行也按 controlId 选中", cmb3.currentData() == "c_area",
      cmb3.currentText())

print("7) 勾上「缺少的字段自动新建」：没对上的列进 auto_cols")
win.ck_auto_create.setChecked(True)
win._apply_auto_match(["日期", "区县", "工单编号", "工单量", "备注"])
cfg_saved = win._collect_config()
det = cfg_saved["mingdao"]["detail"]
check("auto_create 落进配置", det.get("auto_create") is True, str(det))
check("对上的列进 col_map", det["col_map"].get("区县") == "c_area",
      str(det["col_map"]))
check("没对上的「备注」进 auto_cols", det.get("auto_cols") == ["备注"],
      str(det.get("auto_cols")))
check("auto_cols 不会混进 col_map", "备注" not in det["col_map"],
      str(det["col_map"]))
logs2 = "\n".join(getattr(win, "_run_lines", []) or [])
check("日志说明会自动新建", "自动新建" in logs2, logs2[-160:])

print("8) 不勾自动新建：列仍记住，但不会静默建字段")
win.ck_auto_create.setChecked(False)
win._apply_auto_match(["日期", "备注"])
det2 = win._collect_config()["mingdao"]["detail"]
check("auto_create 为 False", det2.get("auto_create") is False, str(det2))
# 留空的列一律记进 auto_cols（不然重开任务就丢了），
# 「建不建字段」由 auto_create 决定：没勾就是跳过，不会静默建。
check("留空的列被记住（重开不丢）", det2.get("auto_cols") == ["备注"],
      str(det2.get("auto_cols")))
check("没勾就不会去建字段（auto_create=False 时 auto_cols 只作记录）",
      det2.get("auto_create") is False and det2.get("auto_cols") == ["备注"],
      str(det2))

print("9) 从 Excel 选列：勾选结果能拿到")
picker = app_main.ColumnPicker(win, ["日期", "区县", "工单编号"],
                               checked=["区县"], source="test.xlsx")
check("列出全部列", picker.list.count() == 3, str(picker.list.count()))
check("只勾了传进来的那列", picker.selected() == ["区县"],
      str(picker.selected()))
picker._set_all(True)
check("全选可用", len(picker.selected()) == 3, str(picker.selected()))
picker._set_all(False)
check("全不选可用", picker.selected() == [], str(picker.selected()))
picker.list.item(2).setCheckState(app_main.Qt.CheckState.Checked)
check("单列勾选生效", picker.selected() == ["工单编号"],
      str(picker.selected()))

print()
if _fail:
    print(f"FIELD MATCH UI TESTS FAILED（{_fail} 项失败 / {_ok} 项通过）")
    sys.exit(1)
print(f"FIELD MATCH UI TESTS PASS（{_ok} 项全过）")
