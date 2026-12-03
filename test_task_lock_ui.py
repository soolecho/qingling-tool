# -*- coding: utf-8 -*-
"""任务配置锁的界面行为（只读 / 解锁 / 合上）。

纯逻辑在 test_task_lock.py 里验过了，这里验的是**界面这一层**：
  · 打开锁定任务：编辑区控件全禁用、保存/改名/删除全灰、标题标「只读」；
  · 滚动区本身不禁用（锁着也能翻页核对自己配了什么）；
  · 切任务时的「顺手保存」不会把锁定任务写坏；
  · 解锁后能改能存，点「回到只读」又把界面合上；
  · 切换任务、重建界面之后依然是只读（新控件默认都是能改的，容易漏）。

运行：python test_task_lock_ui.py
"""
import json
import os
import shutil
import sys
import tempfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

PASS = FAIL = 0


def check(name, ok, extra=""):
    global PASS, FAIL
    if ok:
        PASS += 1
        print(f"  ✔ {name}")
    else:
        FAIL += 1
        print(f"  ✘ {name}   {extra}")


def text(path):
    with open(path, "r", encoding="utf-8") as f:
        return f.read()


def main():
    import task_lock
    import task_store
    from PyQt6.QtWidgets import QApplication, QGroupBox, QLabel
    import main as app_main

    tmp = tempfile.mkdtemp(prefix="qllockui_")
    old_tasks, old_base = task_store.TASKS_DIR, task_store.BASE_DIR
    try:
        task_store.TASKS_DIR = os.path.join(tmp, "tasks")
        task_store.BASE_DIR = tmp
        task_lock.reset_session()

        # 锁定任务
        p_lock = task_store.task_path("锁定任务")
        cfg = task_store.new_task_data("锁定任务")
        cfg["zip"]["dir"] = r"D:\已经调好的"
        cfg["template"]["path"] = r"D:\通报模板.xlsx"
        task_store.write_task(p_lock, cfg)
        cfg = task_store.read_task(p_lock)
        task_lock.set_lock(cfg, "abcd1234", "装机那个")
        task_store.write_task(p_lock, cfg, force=True)
        # 另一个没锁的任务
        p_open = task_store.task_path("可改任务")
        c2 = task_store.new_task_data("可改任务")
        c2["zip"]["dir"] = r"D:\随便改"
        task_store.write_task(p_open, c2)
        before = text(p_lock)

        task_store.set_last_task(p_lock)      # 启动就打开锁定任务
        app = QApplication.instance() or QApplication([])
        win = app_main.MainWindow()
        win.resize(1260, 900)
        win.show()
        for _ in range(3):
            app.processEvents()

        print("1) 打开锁定任务：只能看，不能改")
        check("打开的是锁定任务", os.path.abspath(win.task_path)
              == os.path.abspath(p_lock), win.task_path)
        check("_edit_allowed False", win._edit_allowed() is False)
        check("锁按钮显示「解锁…」", "解锁" in win.btn_lock.text(),
              win.btn_lock.text())
        check("标题标了只读", "只读" in win.windowTitle(), win.windowTitle())
        check("文件路径那行也标了只读", "只读" in win.lbl_task_path.text(),
              win.lbl_task_path.text())
        check("保存按钮变灰", not win._task_btns["保存任务"].isEnabled())
        check("改名按钮变灰", not win._task_btns["重命名"].isEnabled())
        check("删除按钮变灰", not win._task_btns["删除"].isEnabled())
        check("打开配置文件也变灰（否则记事本一改就绕过了）",
              not win._task_btns["打开配置文件"].isEnabled())
        check("新建还能点（换任务不受影响）",
              win._task_btns["新建"].isEnabled())
        check("另存为还能点（复制一份去改）",
              win._task_btns["另存为"].isEnabled())
        check("开始处理还能点（照常跑）", win.btn_run.isEnabled())
        check("数据段按钮变灰", all(not w.isEnabled()
                                    for w in win._stage_edit_widgets))
        check("切段的下来框还能用（只看不改）", win.cmb_stage.isEnabled())

        print("2) 编辑区：输入控件禁用，但还能滚、能读")
        page0 = win.stack.widget(0)
        check("第一页是滚动区", hasattr(page0, "widget"), type(page0))
        check("滚动区还能滚", page0.isEnabled())
        check("输入框变灰", not win.ed_zip_dir.isEnabled())
        pages = win._edit_targets()
        check("要禁用的控件都找到了（%d 个）" % len(pages), len(pages) >= 100,
              len(pages))
        check("全部禁用", all(not w.isEnabled() for w in pages))
        # 只用禁「输入控件」：标签、分组标题保持正常色，锁着也能把自己配的
        # 东西读清楚（全灰一片的只读界面很难核对）
        check("我们没去禁标签（配置照样读得清）",
              not any(isinstance(w, QLabel) for w in pages))
        check("分组框还在（标题没被藏起来）",
              bool(page0.widget().findChildren(QGroupBox)))

        print("3) 保存 / 自动保存都写不进去")
        win._on_task_save()
        app.processEvents()
        check("点保存后文件一个字节没变", text(p_lock) == before)
        check("日志里说明没保存", "已上锁" in win.log_view.toPlainText(),
              win.log_view.toPlainText()[-200:])
        win._save_config(silent=True)          # 切任务前的「顺手保存」
        app.processEvents()
        check("自动保存也写不进去", text(p_lock) == before)

        print("4) 切到另一个任务：锁定那份安然无恙")
        win._open_task(p_open)
        for _ in range(2):
            app.processEvents()
        check("切过去了", os.path.abspath(win.task_path)
              == os.path.abspath(p_open))
        check("切走时没把锁定任务写坏", text(p_lock) == before)
        check("可改任务现在是可编辑的", win._edit_allowed() is True)
        check("锁按钮显示「上锁…」", "上锁" in win.btn_lock.text(),
              win.btn_lock.text())
        check("保存按钮可用", win._task_btns["保存任务"].isEnabled())

        print("5) 切回锁定任务：还是只读（重建界面不会把锁弄丢）")
        win._open_task(p_lock)
        for _ in range(2):
            app.processEvents()
        check("还是只读", win._edit_allowed() is False)
        check("控件又被禁用了",
              all(not w.isEnabled() for w in win._edit_targets()))
        check("保存按钮又变灰", not win._task_btns["保存任务"].isEnabled())

        print("6) 输对密码解锁 → 能改能存")
        task_lock.unlock_session(p_lock)
        win._apply_lock_ui()
        app.processEvents()
        check("解锁后可编辑", win._edit_allowed() is True)
        check("锁按钮变成「回到只读」", "回到只读" in win.btn_lock.text(),
              win.btn_lock.text())
        check("保存按钮恢复", win._task_btns["保存任务"].isEnabled())
        check("数据段按钮恢复", all(w.isEnabled()
                                    for w in win._stage_edit_widgets))
        check("被禁的控件都恢复了",
              win.ed_zip_dir.isEnabled() and not win._locked_widgets)
        # 界面里本来就该灰着的控件（比如没勾防休眠时的「连显示器也不关」）：
        # 锁上再解锁之后必须还是灰的，不能被「解锁」顺手点亮
        win.ck_keep_display.setEnabled(False)
        win.cfg["zip"]["dir"] = r"D:\解锁后改的"
        win.ed_zip_dir.setText(r"D:\解锁后改的")   # 用户是在输入框里改的
        win._save_config()
        app.processEvents()
        reloaded = task_store.read_task(p_lock)
        check("解锁后改动落盘了", reloaded["zip"]["dir"] == r"D:\解锁后改的",
              reloaded["zip"]["dir"])
        check("存完锁还在（不会因为保存把密码弄丢）",
              task_lock.is_locked(reloaded))

        print("7) 点「回到只读」：先把没保存的改动存好，再合上锁")
        win.ed_zip_dir.setText(r"D:\合上锁前改的")   # 界面上改了、还没点保存
        app.processEvents()
        win._relock_now()
        app.processEvents()
        check("又变只读", win._edit_allowed() is False)
        check("控件又禁用", all(not w.isEnabled() for w in win._edit_targets()))
        check("合上锁之前先把界面上的改动存下来了",
              task_store.read_task(p_lock)["zip"]["dir"] == r"D:\合上锁前改的",
              task_store.read_task(p_lock)["zip"]["dir"])
        check("文件里还锁着", task_lock.is_locked_file(p_lock))
        shot = text(p_lock)
        win._save_config()
        app.processEvents()
        check("合上之后再保存也写不进去", text(p_lock) == shot)
        # 锁着的时候再刷一遍界面状态（容易踩的坑：不能把「已禁用」当成
        # 「本来就不能用」记下来，否则解锁后控件就再也亮不回来了）
        win._apply_lock_ui()

        print("8) ⑧ 设置页的锁状态")
        win.nav.setCurrentRow(7)
        for _ in range(3):
            app.processEvents()
        check("状态文案说已上锁", "已上锁" in win.lbl_task_lock.text(),
              win.lbl_task_lock.text())
        check("锁着时「改密码」不可点（先解锁）",
              not win.btn_task_pwd.isEnabled())
        check("锁着时「取消锁」不可点", not win.btn_task_unlock_off.isEnabled())

        task_lock.unlock_session(p_lock)
        win._apply_lock_ui()
        app.processEvents()
        check("解锁后能点「改密码」", win.btn_task_pwd.isEnabled())
        check("锁着时刷过多次，解锁后输入框还能亮回来",
              win.ed_zip_dir.isEnabled())
        check("解锁后文案换成已解锁",
              "解锁" in win.lbl_task_lock.text(), win.lbl_task_lock.text())
        check("本来就该灰的控件，解锁后还是灰的",
              not win.ck_keep_display.isEnabled())

        print("9) 没上锁的任务：⑧ 里那两个按钮不该亮")
        win._open_task(p_open)
        for _ in range(2):
            app.processEvents()
        win.nav.setCurrentRow(7)
        app.processEvents()
        check("未上锁文案", "未上锁" in win.lbl_task_lock.text(),
              win.lbl_task_lock.text())
        check("「改密码」不可点（还没锁）",
              not win.btn_task_pwd.isEnabled())
        check("「取消锁」不可点", not win.btn_task_unlock_off.isEnabled())

        print("10) 三种状态的按钮文案")
        task_lock.lock_session(p_lock)        # 第 8 步解锁过，这里先合上
        win._open_task(p_lock)
        app.processEvents()
        check("锁定未解锁 → 🔓 解锁…", "解锁" in win.btn_lock.text()
              and "回到" not in win.btn_lock.text(), win.btn_lock.text())
        task_lock.unlock_session(p_lock)
        win._apply_lock_ui()
        check("已解锁 → 🔒 回到只读", "回到只读" in win.btn_lock.text(),
              win.btn_lock.text())
        win._open_task(p_open)
        app.processEvents()
        check("没锁 → 🔒 上锁…", "上锁" in win.btn_lock.text(),
              win.btn_lock.text())

        win.close()
        win.deleteLater()
        app.processEvents()
    finally:
        task_store.TASKS_DIR, task_store.BASE_DIR = old_tasks, old_base
        task_lock.reset_session()
        shutil.rmtree(tmp, ignore_errors=True)

    print(f"\n结果：通过 {PASS}，失败 {FAIL}")
    return 1 if FAIL else 0


if __name__ == "__main__":
    sys.exit(main())
