# -*- coding: utf-8 -*-
"""回归：「从 Excel 选列」必须能分清同名的两列。

成品表里「装维人员姓名」在 L 列和 BQ 列各有一个。以前选择框只显示名字，
两项一模一样，用户在代码里勾哪个都变成同一个字符串，上传读表时就取了
最后那一列（BQ，基本是空的）。现在：
  · 列表显示「表头名 ← 列字母」；
  · 重名时勾中的那一列写成「表头名@列字母」，钉死位置；
  · 不同名的列保持纯列名。
"""
import os
import sys

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

from PyQt6.QtWidgets import QApplication

import main as app_mod

app = QApplication.instance() or QApplication([])
bad = 0


def check(name, ok, got=""):
    global bad
    print(("  OK  " if ok else "  FAIL") + f" {name}" + ("" if ok else f"  → {got}"))
    if not ok:
        bad += 1


cells = [("A", "区县"), ("B", "工单编号"),
         ("L", "装维人员姓名"), ("M", "派单部门"),
         ("BQ", "装维人员姓名")]
headers = [n for _l, n in cells]

# 1) 勾最左边那个「装维人员姓名」→ 钉成 @L
dlg = app_mod.ColumnPicker(None, headers, cells=cells)
for i in range(dlg.list.count()):
    it = dlg.list.item(i)
    it.setCheckState(
        __import__("PyQt6.QtCore", fromlist=["Qt"]).Qt.CheckState.Checked
        if "装维人员姓名" in it.text() and "L 列" in it.text()
        else __import__("PyQt6.QtCore", fromlist=["Qt"]).Qt.CheckState.Unchecked)
got = dlg.picked()
check("勾 L 列 → 装维人员姓名@L", got == ["装维人员姓名@L"], str(got))

# 2) 勾 BQ 那个 → @BQ（用户真想取源数据那列时也能明确表达）
dlg2 = app_mod.ColumnPicker(None, headers, cells=cells)
from PyQt6.QtCore import Qt
for i in range(dlg2.list.count()):
    it = dlg2.list.item(i)
    it.setCheckState(Qt.CheckState.Checked if "BQ 列" in it.text()
                     else Qt.CheckState.Unchecked)
got2 = dlg2.picked()
check("勾 BQ 列 → 装维人员姓名@BQ", got2 == ["装维人员姓名@BQ"], str(got2))

# 3) 普通列不带 @
dlg3 = app_mod.ColumnPicker(None, headers, cells=cells)
for i in range(dlg3.list.count()):
    it = dlg3.list.item(i)
    it.setCheckState(Qt.CheckState.Checked if "区县" in it.text()
                     else Qt.CheckState.Unchecked)
got3 = dlg3.picked()
check("唯一列保持纯列名", got3 == ["区县"], str(got3))

# 4) 同名两列都勾 → 只取靠左那个，不会写两次同一个明道云字段
dlg4 = app_mod.ColumnPicker(None, headers, cells=cells)
for i in range(dlg4.list.count()):
    it = dlg4.list.item(i)
    it.setCheckState(Qt.CheckState.Checked if "装维人员姓名" in it.text()
                     else Qt.CheckState.Unchecked)
got4 = dlg4.picked()
check("同名勾两个只留一个", got4 == ["装维人员姓名@L"], str(got4))

# 5) 列表文本带列字母
txt = [dlg4.list.item(i).text() for i in range(dlg4.list.count())]
check("列表显示列字母", all("列" in t for t in txt) and "L 列" in " ".join(txt),
      " | ".join(txt))

# 6) 回显：上次存的是 @BQ，重开时勾的应是 BQ 那项
dlg5 = app_mod.ColumnPicker(None, headers, checked=["装维人员姓名@BQ"], cells=cells)
got5 = dlg5.picked()
check("旧配置 @BQ 能正确回显", got5 == ["装维人员姓名@BQ"], str(got5))

# 7) 没有 cells（老调用方式）不炸
dlg6 = app_mod.ColumnPicker(None, headers)
check("老调用方式仍可用", dlg6.list.count() == len(headers), str(dlg6.list.count()))

print(f"\n{'全部通过' if not bad else str(bad) + ' 项失败'}")
sys.exit(1 if bad else 0)
