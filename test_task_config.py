# -*- coding: utf-8 -*-
"""任务配置文件（一个任务一个 .task.json）单元测试。

覆盖：
  1. 旧 config.json → 任务文件 的自动迁移
  2. 读任务补默认值 / 写任务原子落盘
  3. update_schedule 只改 schedule 段，不动其它段（防界面未保存的编辑被冲掉）
  4. write_task 不会把「刚跑完的 last_run」写回成旧值
  5. scheduler.scan_tasks / is_due / persist_task
  6. 新建 / 另存 / 改名 / 删除（含 .cmd 启动器）
运行：python test_task_config.py
"""
import json
import os
import shutil
import sys
import tempfile
from datetime import datetime, timedelta

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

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


def main():
    tmp = tempfile.mkdtemp(prefix="qltask_")
    old_tasks, old_base = task_store.TASKS_DIR, task_store.BASE_DIR
    task_store.TASKS_DIR = os.path.join(tmp, "tasks")
    task_store.BASE_DIR = tmp
    try:
        # ---------- 1. 迁移 ----------
        print("1) 旧配置迁移")
        legacy = {
            "zip": {"mode": "folder", "dir": r"D:\导出", "pattern": "*.zip"},
            "mingdao": {"worksheet_id": "ws001", "field_map": {"日期": "c_date"}},
            "wecom": {"key": "abc"},
        }
        with open(os.path.join(tmp, "config.json"), "w", encoding="utf-8") as f:
            json.dump(legacy, f, ensure_ascii=False)
        with open(os.path.join(tmp, "config.昌乐.json"), "w", encoding="utf-8") as f:
            json.dump({**legacy, "mingdao": {"worksheet_id": "ws002"}}, f,
                      ensure_ascii=False)
        with open(os.path.join(tmp, "config.example.json"), "w", encoding="utf-8") as f:
            json.dump(legacy, f, ensure_ascii=False)
        files = task_store.list_task_files()
        check("tasks 目录初始为空", files == [], files)

        path, migrated = task_store.ensure_default_task()
        files = task_store.list_task_files()
        names = [os.path.basename(p) for p in files]
        check("默认任务已生成", "默认任务.task.json" in names, names)
        check("config.昌乐 也迁成任务", "昌乐.task.json" in names, names)
        check("example 不迁", not any("example" in n for n in names), names)
        cfg = task_store.read_task(path if os.path.exists(path) else files[0])
        check("迁移保留 zip.dir", cfg["zip"]["dir"] == r"D:\导出", cfg["zip"]["dir"])
        check("迁移保留 mingdao", cfg["mingdao"]["worksheet_id"] in ("ws001", "ws002"))
        check("schedule 段补齐", "enabled" in cfg["schedule"] and "time" in cfg["schedule"])
        check("_meta.task_name 正确",
              (cfg.get("_meta") or {}).get("task_name") in ("默认任务", "昌乐"),
              cfg.get("_meta"))

        # ---------- 2. 读写 ----------
        print("2) 读写与默认值")
        p1 = task_store.task_path("测试任务")
        c1 = task_store.new_task_data("测试任务")
        c1["zip"]["dir"] = r"D:\in"
        task_store.write_task(p1, c1)
        r1 = task_store.read_task(p1)
        check("落盘后可读", r1["zip"]["dir"] == r"D:\in")
        check("缺字段补默认", "prefilter" in r1["mingdao"])
        with open(p1, "r", encoding="utf-8") as f:
            raw = json.load(f)
        check("文件里有 _meta/schedule", "_meta" in raw and "schedule" in raw)
        check("启动器 .cmd 已生成", os.path.exists(task_store.launcher_path(p1)),
              task_store.launcher_path(p1))

        # ---------- 3. update_schedule 局部更新 ----------
        print("3) update_schedule 只改 schedule 段")
        task_store.update_schedule(p1, {"enabled": True, "time": "09:15"})
        r2 = task_store.read_task(p1)
        check("enabled 已改", r2["schedule"]["enabled"] is True)
        check("time 已改", r2["schedule"]["time"] == "09:15")
        check("业务段没被动", r2["zip"]["dir"] == r"D:\in")
        # 模拟：界面改了一半但没保存，定时器落 last_run 不应冲掉它
        r2["zip"]["dir"] = r"D:\未保存的改动"
        task_store.update_schedule(p1, {"last_run": "2026-10-26 08:30:00"})
        r3 = task_store.read_task(p1)
        check("定时落状态不会冲掉配置文件里的其它段",
              r3["zip"]["dir"] == r"D:\in", r3["zip"]["dir"])

        # ---------- 4. 运行时状态不被旧值覆盖 ----------
        print("4) last_run 取较新的一份")
        task_store.update_schedule(p1, {"last_status": "ok"})
        stale = task_store.read_task(p1)
        stale["schedule"]["last_run"] = ""     # 内存里是旧状态
        task_store.write_task(p1, stale)       # 整份写回
        r4 = task_store.read_task(p1)
        check("整份写回时保留磁盘上更新的 last_run",
              r4["schedule"]["last_run"] == "2026-10-26 08:30:00",
              r4["schedule"]["last_run"])
        check("last_status 保留 ok", r4["schedule"]["last_status"] == "ok")

        # ---------- 5. scheduler ----------
        print("5) 调度扫描与到点判断")
        tasks = scheduler.scan_tasks()
        check("扫到所有任务", len(tasks) == 3, [t["name"] for t in tasks])
        t1 = [t for t in tasks if t["name"] == "测试任务"][0]
        check("任务带 _path", t1["_path"] == p1)
        check("enabled 读到 True", t1["enabled"] is True)
        check("time 读到 09:15", t1["time"] == "09:15")
        now = datetime.now().replace(hour=23, minute=59, second=0, microsecond=0)
        check("今天没跑过 → due", scheduler.is_due(t1, now) is True)
        scheduler.mark_started(t1, now)
        scheduler.persist_task(t1)
        check("刚跑过 → 不再 due", scheduler.is_due(t1, now) is False)
        check("last_run 落盘",
              task_store.read_task(p1)["schedule"]["last_status"] == "running")
        scheduler.mark_finished(t1, "skipped", "包未更新")
        scheduler.persist_task(t1)
        rs = task_store.read_task(p1)["schedule"]
        check("skipped 落盘", rs["last_status"] == "skipped", rs["last_status"])
        d = scheduler.load_schedule()
        check("load_schedule 返回 tasks", len(d["tasks"]) == 3)
        check("next_run_text 可算",
              isinstance(scheduler.next_run_text(t1, now), str))

        # ---------- 6. 新建/改名/删除 ----------
        print("6) 新建 / 另存 / 改名 / 删除")
        p2, _ = task_store.create_task("另存的", base_cfg=r4)
        check("另存为生成新文件", os.path.exists(p2))
        check("另存复制了业务配置",
              task_store.read_task(p2)["zip"]["dir"] == r"D:\in")
        check("另存不继承运行状态",
              task_store.read_task(p2)["schedule"]["last_run"] == "")
        p3, _ = task_store.create_task("另存的")   # 重名自动加后缀
        check("重名自动改名", os.path.basename(p3) == "另存的(2).task.json",
              os.path.basename(p3))
        p4 = task_store.rename_task(p2, "改过名的")
        check("改名后新文件存在", os.path.exists(p4), p4)
        check("改名后旧文件已删", not os.path.exists(p2))
        check("改名后旧 cmd 已删",
              not os.path.exists(task_store.launcher_path(p2)))
        check("改名后新 cmd 存在", os.path.exists(task_store.launcher_path(p4)))
        task_store.delete_task(p4)
        check("删除任务文件", not os.path.exists(p4))
        check("删除连带 cmd", not os.path.exists(task_store.launcher_path(p4)))

        # ---------- 7. 启动器内容 ----------
        print("7) 双击启动器内容")
        with open(task_store.launcher_path(p1), "r", encoding="gbk") as f:
            bat = f.read()
        check("cmd 带 --task", "--task" in bat)
        check("cmd 指向 main.py", "main.py" in bat)
        check("cmd 用 pythonw 无黑框", "pythonw" in bat)
    finally:
        task_store.TASKS_DIR, task_store.BASE_DIR = old_tasks, old_base
        shutil.rmtree(tmp, ignore_errors=True)

    print(f"\n结果：通过 {PASS}，失败 {FAIL}")
    return 1 if FAIL else 0


if __name__ == "__main__":
    os.chdir(os.path.dirname(os.path.abspath(__file__)))
    sys.exit(main())
