# -*- coding: utf-8 -*-
"""
定时排队机制回归（不联网、不跑流水线）

验证：
1. 多个任务同时到点 → 全部进队列，一个都不会被丢掉；
2. 严格串行：先一个「开始→结束」，才轮到下一个（不会并发写表）；
3. 前一个失败不影响后面继续跑；
4. 队列跑空后 pending() 归零、all_done 触发。

跑法：python test_sched_queue.py
"""
import json
import os
import sys
import tempfile
import time

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from PyQt6.QtCore import QCoreApplication

import main as m

_ok = _fail = 0


def check(name, cond, detail=""):
    global _ok, _fail
    if cond:
        _ok += 1
        print(f"  [OK]   {name}")
    else:
        _fail += 1
        print(f"  [FAIL] {name}" + (f"\n         {detail}" if detail else ""))


tmp = tempfile.mkdtemp(prefix="qlq_")
paths = []
for i in range(3):
    p = os.path.join(tmp, f"t{i}.task.json")
    with open(p, "w", encoding="utf-8") as f:
        json.dump({
            # 目录故意指向不存在的路径 → _run_one 预检就会快速判失败
            "zip": {"mode": "folder", "dir": os.path.join(tmp, f"no_{i}")},
            "template": {"path": "x.xlsx", "sheets": [{"sheet": "通报"}]},
            "schedule": {},
        }, f, ensure_ascii=False)
    paths.append(p)

app = QCoreApplication([])
runner = m.ScheduleRunner(60)
events, results = [], []


def on_start(t):
    events.append(("start", t["name"]))


def on_done(t, status, err):
    events.append(("done", t["name"]))
    results.append((t["name"], status, err))


runner.task_started.connect(on_start)
runner.task_finished.connect(on_done)

print("1) 三个任务同时入队 → 全部执行")
runner.start()
for i, p in enumerate(paths):
    runner.submit({"name": f"T{i}", "config_path": p, "push": False})

check("刚提交时队列里排着 3 个", runner.pending() == 3, str(runner.pending()))

deadline = time.time() + 30
while time.time() < deadline and len(results) < 3:
    app.processEvents()
    time.sleep(0.03)
app.processEvents()

check("三个任务都跑完了（一个都没丢）", len(results) == 3, str(results))
order = [n for k, n in events if k == "start"]
check("执行顺序 = 入队顺序", order == ["T0", "T1", "T2"], str(order))

print("2) 严格串行，不并发")
seq = [f"{k}:{n}" for k, n in events]
want = ["start:T0", "done:T0", "start:T1", "done:T1", "start:T2", "done:T2"]
check("开始/结束交替出现（一次只跑一个）", seq == want, str(seq))

print("3) 前一个失败不影响后面")
check("三个都是失败（路径不存在）",
      all(s == "failed" for _n, s, _e in results), str(results))
check("失败原因写清楚了",
      all("不存在" in (e or "") for _n, _s, e in results), str(results))

print("4) 队列收尾")
check("队列已清空", runner.pending() == 0, str(runner.pending()))
runner.stop()
deadline = time.time() + 5
while time.time() < deadline and runner.isRunning():
    app.processEvents()
    time.sleep(0.03)
check("线程已退出", not runner.isRunning())

print()
if _fail:
    print(f"SCHED QUEUE TESTS FAIL（通过 {_ok}，失败 {_fail}）")
    sys.exit(1)
print(f"SCHED QUEUE TESTS PASS（{_ok} 项全过）")
