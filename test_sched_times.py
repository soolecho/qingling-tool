# -*- coding: utf-8 -*-
"""定时「一个任务多个时间点」测试。

背景：以前一个任务只能有一个每日时间点，想一天跑两次只能「另存为」一个
新任务，两份配置要各改一遍，很容易改漏。现在同一个任务可以挂多个时间点，
存成 schedule.times = ["08:30", "17:30"]（老配置里的单个 time 自动兼容）。

覆盖三块：
  1. scheduler 纯逻辑：times 归一 / 到点判定 / 下次运行 / 文案
  2. task_store 落盘：老配置只有 time 也要认，times 与 time 永远一致
  3. 界面（⑥ 定时页）：＋添加时间 / 删除 / 双击改 / 新建任务

    python test_sched_times.py
"""
import os
import shutil
import sys
import tempfile
from datetime import datetime

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from PyQt6.QtCore import QTime
from PyQt6.QtWidgets import QApplication, QInputDialog, QMessageBox

import main as app_main
import scheduler
import task_store

PASS, FAIL = 0, 0
MSGS = []          # 收集被拦下来时的提示（顺带证明「拦住了」）


def check(name, cond, extra=""):
    global PASS, FAIL
    if cond:
        PASS += 1
        print(f"  [OK] {name}")
    else:
        FAIL += 1
        print(f"  [FAIL] {name} {extra}")


def at(h, m, d=31):
    return datetime(2026, 10, d, h, m, 0)


def t_scheduler():
    print("1) times 归一")
    check("列表去重排序",
          scheduler.normalize_times(["17:30", "08:30", "08:30"])
          == ["08:30", "17:30"],
          scheduler.normalize_times(["17:30", "08:30", "08:30"]))
    check("逗号串（中文逗号也算）",
          scheduler.normalize_times("08:30，17:30") == ["08:30", "17:30"],
          scheduler.normalize_times("08:30，17:30"))
    check("单个字符串", scheduler.normalize_times("9:5") == ["09:05"],
          scheduler.normalize_times("9:5"))
    check("非法值丢掉", scheduler.normalize_times(["08:30", "abc", "25:00"])
          == ["08:30"])
    check("空列表用老 time 兜底",
          scheduler.normalize_times([], "09:15") == ["09:15"])
    check("全非法又没有兜底 → 空", scheduler.normalize_times("x") == [])

    print("2) 到点判定（08:30 和 17:30 各跑一次）")
    two = {"enabled": True, "mode": "daily", "times": ["08:30", "17:30"]}
    check("08:29 还没到 → 不跑", scheduler.is_due(two, at(8, 29)) is False)
    check("08:30 到点 → 跑", scheduler.is_due(two, at(8, 30)) is True)
    check("08:30 跑过，12:00 → 不跑",
          scheduler.is_due(dict(two, last_run="2026-10-31 08:30:20"),
                           at(12, 0)) is False)
    check("12:00 时下一个时间点是 17:30",
          scheduler.next_run_dt(two, at(12, 0)) == at(17, 30),
          scheduler.next_run_dt(two, at(12, 0)))
    check("17:30 到点 → 再跑一次",
          scheduler.is_due(dict(two, last_run="2026-10-31 08:30:20"),
                           at(17, 30)) is True)
    check("17:30 跑过，20:00 → 不跑",
          scheduler.is_due(dict(two, last_run="2026-10-31 17:30:40"),
                           at(20, 0)) is False)
    check("过了 17:30，下次是明天 08:30",
          scheduler.next_run_dt(two, at(20, 0))
          == datetime(2026, 11, 1, 8, 30, 0),
          scheduler.next_run_dt(two, at(20, 0)))
    check("停用就不跑",
          scheduler.is_due(dict(two, enabled=False), at(8, 30)) is False)
    check("没有时间点 → 永远不跑",
          scheduler.is_due({"enabled": True, "times": []}, at(8, 30)) is False)
    check("老配置只有 time 也认",
          scheduler.is_due({"enabled": True, "time": "09:00"}, at(9, 0)) is True)

    print("3) 界面文案")
    check("单个 → 每日 08:30", scheduler.mode_text({"time": "08:30"}) == "每日 08:30",
          scheduler.mode_text({"time": "08:30"}))
    check("多个 → 全列出来",
          scheduler.mode_text(two) == "每日 08:30 / 17:30",
          scheduler.mode_text(two))
    check("四个以上 → 省略",
          scheduler.mode_text({"times": ["08:30", "10:00", "12:00", "17:30"]})
          == "每日 08:30 等 4 个",
          scheduler.mode_text({"times": ["08:30", "10:00", "12:00", "17:30"]}))
    check("空 → 时间不合法", scheduler.mode_text({"times": []}) == "时间不合法")
    check("下次运行文案", scheduler.next_run_text(two, at(12, 0)) == "今天 17:30",
          scheduler.next_run_text(two, at(12, 0)))


def t_store(tmp):
    print("4) 任务文件读写（老配置兼容）")
    tasks = os.path.join(tmp, "tasks")
    os.makedirs(tasks, exist_ok=True)
    import json
    old_path = os.path.join(tasks, "老配置.task.json")
    with open(old_path, "w", encoding="utf-8") as f:
        json.dump({"schedule": {"enabled": True, "time": "09:15"}}, f)
    cfg = task_store.read_task(old_path)
    check("老文件只有 time → 读出 times",
          cfg["schedule"]["times"] == ["09:15"], cfg["schedule"]["times"])
    check("time 还是 09:15", cfg["schedule"]["time"] == "09:15")
    check("默认的 08:30 没把 09:15 顶掉", cfg["schedule"]["times"] != ["08:30"])

    task_store.write_task(old_path, cfg)
    disk = task_store.read_task(old_path)["schedule"]
    check("写回后 times/time 一致",
          disk["times"] == ["09:15"] and disk["time"] == "09:15", disk)

    print("5) 只改一部分字段也不能丢时间点")
    p = task_store.task_path("多时点")
    cfg2 = task_store.new_task_data("多时点")
    cfg2["schedule"]["times"] = ["08:30", "17:30"]
    task_store.write_task(p, cfg2)
    task_store.update_schedule(p, {"enabled": True})       # 定时器跑完的写法
    s = task_store.read_task(p)["schedule"]
    check("只改 enabled 不动 times", s["times"] == ["08:30", "17:30"], s["times"])
    task_store.update_schedule(p, {"time": "06:00"})       # 老调用方只给 time
    s = task_store.read_task(p)["schedule"]
    check("只给 time 时 time 说了算", s["times"] == ["06:00"], s["times"])
    task_store.update_schedule(p, {"times": ["07:00", "19:00"]})
    s = task_store.read_task(p)["schedule"]
    check("给 times 时 time 跟着变第一个", s["time"] == "07:00", s["time"])

    print("6) persist_task 落盘")
    tsk = scheduler.task_from_file(p)
    tsk["times"] = ["05:00", "21:00"]
    scheduler.persist_task(tsk)
    s = task_store.read_task(p)["schedule"]
    check("persist_task 写 times", s["times"] == ["05:00", "21:00"], s["times"])
    check("persist_task 同步 time", s["time"] == "05:00", s["time"])
    check("task_from_file 读回两条",
          scheduler.task_from_file(p)["times"] == ["05:00", "21:00"])
    check("task_from_file 的 time = 第一个",
          scheduler.task_from_file(p)["time"] == "05:00")
    return p


def t_ui(p):
    print("7) 界面：⑥ 定时页的添加/删除")
    app = QApplication([])
    w = app_main.MainWindow()
    w._open_task(p)
    app.processEvents()

    check("有时间点小表", hasattr(w, "tbl_times"))
    check("有「＋ 添加这个时间」按钮", hasattr(w, "btn_add_time"))
    check("有「删除选中时间」按钮", hasattr(w, "btn_del_time"))
    check("有「＋ 新建任务」按钮", hasattr(w, "btn_sched_new"))
    check("表里 2 行（沿用配置）", w.tbl_times.rowCount() == 2,
          w.tbl_times.rowCount())

    w.te_sched_time.setTime(QTime(12, 0))
    w._on_add_sched_time()
    app.processEvents()
    disk = task_store.read_task(w.task_path)["schedule"]
    check("添加后落盘 3 条",
          disk["times"] == ["05:00", "12:00", "21:00"], disk["times"])
    check("表里也变 3 行", w.tbl_times.rowCount() == 3, w.tbl_times.rowCount())

    MSGS.clear()
    w._on_add_sched_time()                  # 12:00 已经有了
    app.processEvents()
    check("重复时间不会加两行", w.tbl_times.rowCount() == 3, w.tbl_times.rowCount())
    check("重复时给了提示", len(MSGS) == 1, MSGS)

    print("8) 双击改时间 / 非法值")
    w.tbl_times.item(1, 0).setText("23:45")     # 双击编辑等价于 setText
    app.processEvents()
    disk = task_store.read_task(w.task_path)["schedule"]
    check("双击改完就落盘",
          disk["times"] == ["05:00", "21:00", "23:45"], disk["times"])

    MSGS.clear()
    w.tbl_times.item(0, 0).setText("25:99")
    app.processEvents()
    disk = task_store.read_task(w.task_path)["schedule"]
    check("非法时间不落盘",
          disk["times"] == ["05:00", "21:00", "23:45"], disk["times"])
    check("非法时间被拦并提示", len(MSGS) == 1, MSGS)
    check("表里的值已恢复", w.tbl_times.item(0, 0).text() == "05:00",
          w.tbl_times.item(0, 0).text())

    print("9) 删除时间点（至少留一个）")
    w.tbl_times.selectRow(0)
    w._on_del_sched_time()
    app.processEvents()
    disk = task_store.read_task(w.task_path)["schedule"]
    check("删除后剩 2 条", disk["times"] == ["21:00", "23:45"], disk["times"])
    w.tbl_times.selectRow(0)
    w._on_del_sched_time()
    app.processEvents()
    MSGS.clear()
    w.tbl_times.selectRow(0)
    w._on_del_sched_time()                  # 只剩一条，应该被拦
    app.processEvents()
    disk = task_store.read_task(w.task_path)["schedule"]
    check("最后一条删不掉", len(disk["times"]) == 1, disk["times"])
    check("删最后一条有提示", len(MSGS) == 1, MSGS)

    print("10) 定时页里的「＋ 新建任务」")
    old_get = QInputDialog.getText
    QInputDialog.getText = staticmethod(
        lambda *a, **k: ("多时点-副本", True))
    try:
        w._on_sched_new_task()
        app.processEvents()
    finally:
        QInputDialog.getText = old_get
    check("已切到新任务", "多时点-副本" in (w.task_path or ""), w.task_path)
    new_s = task_store.read_task(w.task_path)["schedule"]
    check("新任务配置照抄（时间点一样）",
          new_s["times"] == ["23:45"], new_s["times"])
    check("新任务定时默认不启用", new_s["enabled"] is False, new_s["enabled"])
    check("新任务有独立配置文件",
          os.path.basename(w.task_path) == "多时点-副本.task.json",
          w.task_path)

    w.close()
    app.processEvents()


def main():
    t_scheduler()
    tmp = tempfile.mkdtemp(prefix="qlschedtimes_")
    old = (task_store.TASKS_DIR, task_store.BASE_DIR)
    task_store.TASKS_DIR = os.path.join(tmp, "tasks")
    task_store.BASE_DIR = tmp

    def _info(*a, **k):
        MSGS.append(a[2] if len(a) > 2 else "")
        return QMessageBox.StandardButton.Ok

    def _warn(*a, **k):
        MSGS.append(a[2] if len(a) > 2 else "")
        return QMessageBox.StandardButton.Ok

    QMessageBox.information = staticmethod(_info)
    QMessageBox.warning = staticmethod(_warn)
    try:
        p = t_store(tmp)
        t_ui(p)
    finally:
        task_store.TASKS_DIR, task_store.BASE_DIR = old
        shutil.rmtree(tmp, ignore_errors=True)

    print(f"\n结果：通过 {PASS}，失败 {FAIL}")
    return 1 if FAIL else 0


if __name__ == "__main__":
    os.chdir(os.path.dirname(os.path.abspath(__file__)))
    sys.exit(main())
