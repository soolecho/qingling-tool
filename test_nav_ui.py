# -*- coding: utf-8 -*-
"""左侧导航 + 顶部子菜单 + 单块编辑区（offscreen，不联网）。

界面从「左中右三栏 + 折叠面板」改成了「左边导航 / 右边一整块编辑区」，
这个测试守住下面这些事，免得以后改动把布局逻辑弄坏：

  1. 导航项齐全（①~⑧ 共 8 项），点哪一项右边就换哪一页；
  2. 每页只有一个分组，页面能滚动，不出现「一屏塞三栏」的挤压；
  3. 「推送」拆成顶部 3 个子菜单，点一下切一块，切走再回来记得上次的位置；
  4. 换页不影响控件：所有 ed_xxx / ck_xxx 都还在，_collect_config 正常；
  5. 隐藏页面上的控件照样能被采集（这是「不影响原有逻辑」的底线）；
  6. 开始处理 / 重载 在右上角，进度条和日志框在下面，日志框不贪高；
  7. 切换任务重建界面后，仍停在原来那一项。

跑法：python test_nav_ui.py
"""
import os
import sys
import tempfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from PyQt6.QtWidgets import (QApplication, QMessageBox, QScrollArea,
                             QStackedWidget, QWidget)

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


tmp = tempfile.mkdtemp(prefix="qlnav_")
task_store.TASKS_DIR = os.path.join(tmp, "tasks")
task_store.BASE_DIR = tmp
notify.LOGS_DIR = os.path.join(tmp, "logs")
app_settings.SETTINGS_PATH = os.path.join(tmp, "app_settings.json")

for fn in ("information", "warning", "critical"):
    setattr(QMessageBox, fn, staticmethod(lambda *a, **k: None))

p = task_store.task_path("导航测试")
task_store.write_task(p, task_store.new_task_data("导航测试"))

app = QApplication([])
app.setStyleSheet(app_main.COMPACT_QSS)

print("1) 导航项齐全")
win = app_main.MainWindow(p)
win.show()
app.processEvents()
check("共有 10 个导航项", win.nav.count() == 10, win.nav.count())
titles = [win.nav.item(i).text() for i in range(win.nav.count())]
check("按 ①~⑩ 编号",
      [t.split()[0] for t in titles] == list("①②③④⑤⑥⑦⑧⑨⑩"), titles)
check("每项都有说明性 tooltip",
      all(win.nav.item(i).toolTip() for i in range(win.nav.count())))
check("默认停在第一项", win.nav.currentRow() == 0, win.nav.currentRow())

print("2) 点导航换页，一次只显示一页")
check("编辑区是单页容器", isinstance(win.stack, QStackedWidget))
check("页面数 = 导航项数", win.stack.count() == 10, win.stack.count())
seen = []
for i in range(10):
    win.nav.setCurrentRow(i)
    app.processEvents()
    seen.append(win.stack.currentIndex())
    # 单块页 / 推送页
    if i in win._substacks:
        check(f"第 {i + 1} 项是多块页（推送）",
              isinstance(win.stack.currentWidget(), QStackedWidget))
    else:
        check(f"第 {i + 1} 项是单块页且可滚动",
              isinstance(win.stack.currentWidget(), QScrollArea),
              type(win.stack.currentWidget()).__name__)
check("切到第几项就显示第几页", seen == list(range(10)), seen)

print("3) 推送：顶部子菜单")
push_row = next(i for i in range(9) if i in win._substacks)
win.nav.setCurrentRow(push_row)
app.processEvents()
sub, subs_titles = win._substacks[push_row]
check("推送有 3 个子块", len(subs_titles) == 3, subs_titles)
check("子块顺序是 明道云 / 微信群 / 企业微信（明道云打头）",
      subs_titles == ["明道云", "微信群", "企业微信"], subs_titles)
check("默认就是明道云（第一个）",
      subs_titles[sub.currentIndex()] == "明道云", subs_titles)
check("顶部出现 3 个子菜单按钮", win._subbar.count() == 3, win._subbar.count())
btns = [win._subbar.itemAt(i).widget() for i in range(3)]
check("子菜单按钮文字对得上",
      [b.text() for b in btns] == subs_titles, [b.text() for b in btns])
check("第一个按钮默认选中", btns[0].isChecked())
check("默认显示第一个子页", sub.currentIndex() == 0, sub.currentIndex())
btns[2].click()
app.processEvents()
check("点第三个按钮 → 切到企业微信", sub.currentIndex() == 2, sub.currentIndex())
check("切过去后只有它处于选中", [b.isChecked() for b in btns] == [False, False, True],
      [b.isChecked() for b in btns])

win.nav.setCurrentRow(0)
app.processEvents()
check("切到别的页时子菜单收起（不占地方）", win._subbar.count() == 0,
      win._subbar.count())
win.nav.setCurrentRow(push_row)
app.processEvents()
check("切回推送页还记得上次选的企业微信",
      sub.currentIndex() == 2, sub.currentIndex())

print("4) 换页不影响控件与采集")
for i in range(10):
    win.nav.setCurrentRow(i)
    app.processEvents()
out = win._collect_config()
check("采集出 zip 段", isinstance((out.get("zip") or {}).get("pattern"), str),
      (out.get("zip") or {}).get("pattern"))
check("采集出模板段", isinstance((out.get("template") or {}).get("path"), str),
      (out.get("template") or {}).get("path"))
check("采集出推送段", isinstance((out.get("mingdao") or {}).get("mode"), str),
      (out.get("mingdao") or {}).get("mode"))
check("采集出微信段", isinstance((out.get("wechat") or {}).get("items"), list))
check("采集出定时段", isinstance((out.get("schedule") or {}).get("mode"), str),
      (out.get("schedule") or {}).get("mode"))
check("采集出通知段", isinstance(out.get("notify"), dict))
check("隐藏页上的控件仍在（来源路径可读）",
      isinstance(win.ed_zip_dir.text(), str), type(win.ed_zip_dir).__name__)
check("隐藏页上的控件仍在（模板输出目录可读）",
      isinstance(win.ed_tpl_out.text(), str))

print("5) 右上角按钮 / 下面的进度条和日志")
check("有「开始处理」按钮", hasattr(win, "btn_run") and win.btn_run.isVisible())
check("有「重载」按钮", hasattr(win, "btn_reload") and win.btn_reload.isVisible())
check("开始处理是主按钮样式",
      win.btn_run.objectName() == "primary", win.btn_run.objectName())
check("进度条在编辑区下方且很细",
      hasattr(win, "progress") and win.progress.maximumHeight() <= 20,
      win.progress.maximumHeight())
check("日志框不高（≤130px）",
      win.log_view.maximumHeight() <= 130, win.log_view.maximumHeight())
check("日志框只读", win.log_view.isReadOnly())
# 纵向顺序：编辑区 → 进度 → 日志
top_stack = win.stack.mapTo(win, win.stack.rect().topLeft()).y()
top_prog = win.progress.mapTo(win, win.progress.rect().topLeft()).y()
top_log = win.log_view.mapTo(win, win.log_view.rect().topLeft()).y()
check("位置顺序是 编辑区→进度条→日志",
      top_stack < top_prog < top_log, (top_stack, top_prog, top_log))
check("导航栏在编辑区左边",
      win.nav.mapTo(win, win.nav.rect().topLeft()).x()
      < win.stack.mapTo(win, win.stack.rect().topLeft()).x())

print("6) 切换任务后还停在原来那一项")
win.nav.setCurrentRow(3)
app.processEvents()
other = task_store.task_path("另一个任务")
task_store.write_task(other, task_store.new_task_data("另一个任务"))
win._open_task(other)
app.processEvents()
check("切完任务仍停在第 4 项", win.nav.currentRow() == 3, win.nav.currentRow())
check("切完任务导航项还是 10 个", win.nav.count() == 10, win.nav.count())

win._really_quit = True
win.close()
app.processEvents()

# ------------------------------------------------------------------
# 7) 回归：折叠状态是「收起」时，推送的子页不能是空白
#
# 现场故障：旧三栏里企业微信 / 微信群被用户收起了（FoldBox 把 body 藏了），
# 搬进子页后没人再显示它 → 点进去一片空白，只有一直展开着的明道云有内容。
# 子页本身已经决定「现在看哪一块」，折叠状态不该再管可见性。
import json

with open(app_settings.SETTINGS_PATH, "w", encoding="utf-8") as f:
    json.dump({"ui": {"folded": {"企业微信机器人": True,
                                "微信群（内部微信接口）": True,
                                "明道云（无代码平台）": True}}}, f)

win2 = app_main.MainWindow(p)
win2.resize(1400, 880)
win2.show()
for _ in range(4):
    app.processEvents()
win2.nav.setCurrentRow(push_row)
app.processEvents()
sub2, titles2 = win2._substacks[push_row]
for i, t in enumerate(titles2):
    win2._switch_sub(push_row, i)
    for _ in range(3):
        app.processEvents()
    inner = sub2.widget(i).widget()
    shown = [w for w in inner.findChildren(QWidget) if w.isVisible()]
    check(f"三个都收起时「{t}」页仍有内容（不是空白）",
          len(shown) > 3, f"可见控件 {len(shown)} 个")
    check(f"「{t}」页高度正常（>300px）", inner.height() > 300, inner.height())
win2._really_quit = True
win2.close()
app.processEvents()

print()
print(f"通过 {_ok} 项，失败 {_fail} 项")
sys.exit(1 if _fail else 0)
