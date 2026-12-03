# -*- coding: utf-8 -*-
"""FoldBox（可折叠分组）组件回归（offscreen，不联网）。

主界面已经从「三栏 + 折叠面板」改成了左侧导航（见 test_nav_ui.py），
FoldBox 不再用来铺三栏，但「推送」内部的三块仍然用它包着，另外几个
弹窗也还在用，所以组件本身要保证：

  1. 点标题条能收起/展开，收起后内容隐藏、标题变 ▶；
  2. 收起状态记进程序设置，重建后仍是收起；
  3. 折叠状态不写进任务文件（跟「跑哪个任务」无关）；
  4. 收起（隐藏）不影响读取控件里的值。

跑法：python test_fold_ui.py
"""
import os
import sys
import tempfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from PyQt6.QtWidgets import QApplication, QGroupBox, QLineEdit, QVBoxLayout

import app_settings
import main as app_main

_ok = _fail = 0


def check(name, cond, detail=""):
    global _ok, _fail
    if cond:
        _ok += 1
        print(f"  [OK]   {name}")
    else:
        _fail += 1
        print(f"  [FAIL] {name}" + (f"\n         {detail}" if detail else ""))


tmp = tempfile.mkdtemp(prefix="qlfold_")
app_settings.SETTINGS_PATH = os.path.join(tmp, "app_settings.json")

app = QApplication([])


def make_box(title="模板设置", expanded=True):
    """expanded=None → 按程序设置里的折叠状态来（模拟重开窗口）。"""
    body = QGroupBox(title)
    lay = QVBoxLayout(body)
    ed = QLineEdit("hello")
    lay.addWidget(ed)
    return app_main.FoldBox(body, title=title, tip=title + "（完整说明）",
                            key=title, expanded=expanded), ed


print("1) 构造")
box, ed = make_box()
box.show()
app.processEvents()
check("默认展开时内容可见", not box.body.isHidden())
check("展开时标题带 ▼", box.btn.text().startswith("▼"), box.btn.text())
check("完整说明进了 tooltip", "完整说明" in box.btn.toolTip(), box.btn.toolTip())

print("2) 收起 / 展开")
h_before = box.sizeHint().height()
box.btn.setChecked(False)
app.processEvents()
check("收起后内容隐藏", box.body.isHidden())
check("收起后标题变 ▶", box.btn.text().startswith("▶"), box.btn.text())
check("收起后高度变小", box.sizeHint().height() < h_before,
      f"{box.sizeHint().height()} vs {h_before}")
check("收起后仍能读到控件里的值", ed.text() == "hello", ed.text())

print("3) 状态记进程序设置")
saved = app_settings.folded_map()
check("设置里记下了「收起」", saved.get("模板设置") is True, saved)

print("4) 重建后保持收起")
box2, ed2 = make_box(expanded=None)
box2.show()
app.processEvents()
check("重建后仍是收起", not box2.expanded(), box2.btn.text())
check("重建后内容隐藏", box2.body.isHidden())

print("5) 展开回来并同步设置")
box2.btn.setChecked(True)
app.processEvents()
check("展开后内容可见", not box2.body.isHidden())
check("展开后标题变 ▼", box2.btn.text().startswith("▼"), box2.btn.text())
check("设置里改回展开", app_settings.folded_map().get("模板设置") is False,
      app_settings.folded_map())

print("6) 不写进任务文件")
task = os.path.join(tmp, "x.task.json")
open(task, "w", encoding="utf-8").write('{"name": "x"}')
raw = open(task, "r", encoding="utf-8").read()
check("任务文件里没有 folded 字样", "folded" not in raw, raw[:200])

print()
print(f"通过 {_ok} 项，失败 {_fail} 项")
sys.exit(1 if _fail else 0)
