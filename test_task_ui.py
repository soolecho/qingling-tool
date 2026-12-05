# -*- coding: utf-8 -*-
"""界面冒烟测试：任务文件的加载 / 切换 / 保存 / 运行方式落盘。

全程在临时目录里跑（不碰真实的 tasks/），用 offscreen 平台，无需显示器：
    python test_task_ui.py
"""
import os
import shutil
import sys
import tempfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from PyQt6.QtCore import QTime
from PyQt6.QtWidgets import QApplication

import app_paths
import main as app_main
import task_store
import scheduler

PASS, FAIL = 0, 0


def check(name, cond, extra=""):
    global PASS, FAIL
    if cond:
        PASS += 1
        print(f"  [OK] {name}")
    else:
        FAIL += 1
        print(f"  [FAIL] {name} {extra}")


def seed_tasks():
    """在临时 tasks 目录里造两个任务（A 有压缩包目录，B 空）。"""
    for name, zdir, t in (("任务A", r"D:\dir_a", "08:30"),
                          ("任务B", "", "09:00")):
        cfg = task_store.new_task_data(name)
        cfg["zip"]["dir"] = zdir
        cfg["schedule"]["time"] = t
        task_store.write_task(task_store.task_path(name), cfg)
    return task_store.list_task_files()


def main():
    files = seed_tasks()
    print(f"任务数: {len(files)}: {[os.path.basename(f) for f in files]}")

    app = QApplication([])
    w = app_main.MainWindow()
    w.show()
    app.processEvents()

    print("1) 启动加载")
    check("窗口标题带任务名",
          task_store.task_name(w.task_path) in w.windowTitle(), w.windowTitle())
    # 署名是产品的一部分（用户要求「软件名加上 by春风予Lu」），改名只改
    # app_paths.APP_NAME 一处，标题和托盘必须跟着变
    check("窗口标题带软件名（含署名）",
          app_paths.APP_NAME in w.windowTitle(), w.windowTitle())
    check("托盘提示带署名",
          "by春风予Lu" in app_main.MainWindow.TRAY_TIP,
          app_main.MainWindow.TRAY_TIP)
    check("任务下拉已填充", w.cmb_task.count() == len(files), w.cmb_task.count())
    check("当前任务在下拉中选中", w.cmb_task.currentData() == w.task_path,
          w.cmb_task.currentData())
    check("定时控件反映任务配置",
          w.te_sched_time.time().toString("HH:mm")
          == (w.cfg["schedule"].get("time") or "08:30"),
          w.te_sched_time.time().toString("HH:mm"))
    check("压缩包文件夹框有值",
          w.ed_zip_dir.text() == (w.cfg["zip"].get("dir") or ""))

    print("2) 切换任务")
    others = [p for p in files
              if os.path.abspath(p) != os.path.abspath(w.task_path)]
    other = others[0]
    w._open_task(other)
    app.processEvents()
    check("已切到目标任务", w.task_path == other)
    check("配置已换成目标任务的",
          w.ed_zip_dir.text() == (w.cfg["zip"].get("dir") or ""),
          (w.ed_zip_dir.text(), w.cfg["zip"].get("dir")))
    check("下拉跟随切换", w.cmb_task.currentData() == other)
    check("上次任务已记录",
          os.path.abspath(task_store.get_last_task()) == os.path.abspath(other))

    print("3) 改运行方式 → 立即写进任务文件")
    w.ck_sched_on.setChecked(True)
    # 定时页现在是「输入框 + ＋添加」：改完时间要点一下按钮才加进列表
    w.te_sched_time.setTime(QTime(7, 45))
    w._on_add_sched_time()
    w.ck_sched_push.setChecked(False)
    w.sp_runtime.setValue(45)
    app.processEvents()
    disk = task_store.read_task(other)["schedule"]
    check("enabled 落盘", disk.get("enabled") is True, disk.get("enabled"))
    check("time 落盘", disk.get("time") == "07:45", disk.get("time"))
    check("times 落盘（新时间点在前，老时间点还在）",
          disk.get("times") and disk["times"][0] == "07:45"
          and len(disk["times"]) == 2, disk.get("times"))
    check("push 落盘", disk.get("push") is False, disk.get("push"))
    check("看门狗落盘", disk.get("max_runtime_sec") == 2700,
          disk.get("max_runtime_sec"))

    print("4) 保存任务（表格配置一起写回）")
    w.ed_zip_dir.setText(r"D:\smoke_test_dir")
    w._on_task_save()
    app.processEvents()
    disk2 = task_store.read_task(other)
    check("表格配置落盘", disk2["zip"]["dir"] == r"D:\smoke_test_dir",
          disk2["zip"]["dir"])
    check("保存不冲掉运行方式", disk2["schedule"]["time"] == "07:45",
          disk2["schedule"]["time"])
    check("「固化成值」开关默认开着",
          disk2["template"].get("freeze_values") is True,
          disk2["template"].get("freeze_values"))
    w.ck_freeze.setChecked(False)
    w._on_task_save()
    app.processEvents()
    check("取消勾选后落盘是 False",
          task_store.read_task(other)["template"].get("freeze_values") is False,
          task_store.read_task(other)["template"].get("freeze_values"))
    w.ck_freeze.setChecked(True)
    w._on_task_save()
    app.processEvents()
    check("再勾上又回到 True",
          task_store.read_task(other)["template"].get("freeze_values") is True,
          task_store.read_task(other)["template"].get("freeze_values"))

    print("4.5) 来源类型：压缩包 / 表格文件")
    check("默认是压缩包", w._source_type() == "zip", w._source_type())
    check("压缩包模式密码框可用", w.ed_pwd.isEnabled())
    w.cmb_src_type.setCurrentIndex(1)          # 切成「表格文件」
    app.processEvents()
    check("切换后密码/解压目录灰掉",
          not w.ed_pwd.isEnabled() and not w.ed_outdir.isEnabled())
    w._on_task_save()
    app.processEvents()
    disk3 = task_store.read_task(other)
    check("source_type 落盘为 table",
          disk3["zip"].get("source_type") == "table",
          disk3["zip"].get("source_type"))
    check("pattern 跟着换成表格",
          str(disk3["zip"].get("pattern")).endswith((".xlsx", ".xls", ".csv")),
          disk3["zip"].get("pattern"))
    w.ed_zip_contains.setText("家客|装机")      # 模糊文件名也要能存
    w.ck_zip_sub.setChecked(True)               # 连子文件夹一起监控
    w._on_task_save()
    app.processEvents()
    check("模糊关键词落盘",
          task_store.read_task(other)["zip"].get("name_contains") == "家客|装机",
          task_store.read_task(other)["zip"].get("name_contains"))
    check("含子文件夹落盘",
          task_store.read_task(other)["zip"].get("recursive") is True,
          task_store.read_task(other)["zip"].get("recursive"))
    check("表格默认过滤含 csv",
          "*.csv" in str(task_store.read_task(other)["zip"].get("pattern")),
          task_store.read_task(other)["zip"].get("pattern"))
    w.cmb_src_type.setCurrentIndex(0)          # 切回压缩包
    app.processEvents()
    check("切回压缩包后密码框恢复", w.ed_pwd.isEnabled())
    w._on_task_save()
    app.processEvents()
    check("source_type 切回 zip 也落盘",
          task_store.read_task(other)["zip"].get("source_type") == "zip",
          task_store.read_task(other)["zip"].get("source_type"))

    print("5) 任务表与调度")
    # 先关掉定时：否则 tick 会真的去跑整条流水线（解压+写表+截图）
    w.ck_sched_on.setChecked(False)
    app.processEvents()
    w.schedule = scheduler.load_schedule()
    w._refresh_sched_table()
    app.processEvents()
    check("任务表行数对", w.tbl_sched.rowCount() == len(files),
          w.tbl_sched.rowCount())
    check("当前任务行有 ▶ 标记",
          any("▶" in w.tbl_sched.item(r, 1).text()
              for r in range(w.tbl_sched.rowCount())))
    t = scheduler.task_from_file(other)
    check("调度读到新时间", t["time"] == "07:45", t["time"])
    check("调度读到 45 分钟看门狗", t["max_runtime_sec"] == 2700,
          t["max_runtime_sec"])
    w._sched_tick()
    app.processEvents()
    check("tick 不崩且没误触发", not w._sched_busy)

    print("6) 重建界面（切换任务的底层动作）")
    before = w.cmb_task.count()
    w._rebuild_ui()
    app.processEvents()
    check("重建后任务下拉正常", w.cmb_task.count() == before, w.cmb_task.count())
    check("重建后仍指向同一任务", w.task_path == other)

    print("7) 新建 / 删除")
    p_new, _ = task_store.create_task("界面新建的", base_cfg=w.cfg)
    w._open_task(p_new)
    app.processEvents()
    check("新建任务能打开", w.task_path == p_new)
    check("下拉包含新任务", w.cmb_task.count() == before + 1, w.cmb_task.count())
    check("新任务独立启动器", os.path.exists(task_store.launcher_path(p_new)))
    task_store.delete_task(p_new)
    w._open_task(other)
    app.processEvents()
    check("删除后回到原任务", w.task_path == other)
    check("删除的任务文件没有被写回来", not os.path.exists(p_new), p_new)

    print("8) 关闭窗口")
    w.close()
    app.processEvents()
    check("关闭后文件仍完好", os.path.exists(w.task_path))

    print(f"\n结果：通过 {PASS}，失败 {FAIL}")
    return 1 if FAIL else 0


if __name__ == "__main__":
    os.chdir(os.path.dirname(os.path.abspath(__file__)))
    tmp = tempfile.mkdtemp(prefix="qltaskui_")
    old = (task_store.TASKS_DIR, task_store.BASE_DIR)
    task_store.TASKS_DIR = os.path.join(tmp, "tasks")
    task_store.BASE_DIR = tmp
    try:
        rc = main()
    finally:
        task_store.TASKS_DIR, task_store.BASE_DIR = old
        shutil.rmtree(tmp, ignore_errors=True)
    sys.exit(rc)
