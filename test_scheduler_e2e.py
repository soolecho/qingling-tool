# -*- coding: utf-8 -*-
"""定时端到端测试（新模型：一个任务一个任务文件）

阶段1 压缩包已处理过（重复保护开）→ skipped
阶段2 关闭重复保护 → 真正跑流水线 → ok
阶段3 两个任务同时到点 → 排队依次执行 → 两个都 ok（等待机制）

为了不污染桌面，阶段2 把成品输出改到项目内临时目录 `_e2e_out`，并关闭截图。
运行：python test_scheduler_e2e.py   （需要真实压缩包，约 1-3 分钟）
"""
import json
import os
import shutil
import sys
import time

os.chdir(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from PyQt6.QtWidgets import QApplication

import main as m
import pipeline
import task_store
import scheduler

TEST_NAME = "端到端测试A"
TEST_NAME2 = "端到端测试B"
OUT_DIR = os.path.abspath("_e2e_out")

app = QApplication(sys.argv)
win = m.MainWindow()

src = None
for p in task_store.list_task_files():
    if task_store.read_task(p)["zip"].get("dir"):
        src = p
        break
if not src:
    print("跳过：tasks 里没有配置了压缩包目录的任务")
    sys.exit(0)

tpath = task_store.task_path(TEST_NAME)
tpath2 = task_store.task_path(TEST_NAME2)


def write_task(skip_same, images=True, path=None, name=None, time_str="00:01"):
    path = path or tpath
    name = name or TEST_NAME
    cfg = task_store.read_task(src)
    cfg["zip"]["skip_same"] = skip_same
    cfg["template"]["output_dir"] = OUT_DIR
    if not images:
        cfg["images"] = []
    cfg["schedule"].update({"enabled": True, "mode": "daily",
                            "time": time_str, "push": False,
                            "last_run": "", "last_status": "",
                            "last_error": "", "max_runtime_sec": 600})
    cfg["_meta"]["task_name"] = name
    # 源任务可能开着「回拉比对」但没配工作表，流水线会直接判「未配全」失败，
    # 掩盖了本测试要验的调度行为。这里明确关掉回拉。
    cfg.setdefault("mingdao", {}).setdefault("prefilter", {})["pull"] = False
    task_store.write_task(path, cfg)
    # write_task 会保留磁盘上「更新」的 last_run（防旧状态覆盖），
    # 测试要重新触发，所以用 update_schedule 明确清空运行记录
    task_store.update_schedule(path, {"last_run": "", "last_status": "",
                                      "last_error": ""})


def prime_zip_state():
    """阶段1 要验「包没更新就跳过」，前提是状态里已有这个包的指纹。
    不依赖「以前跑过一次」这种历史状态，测试才能重复跑。"""
    c = task_store.read_task(tpath)
    zc = c.get("zip") or {}
    folder = (zc.get("dir") or "").strip()
    if not folder:
        return False
    p, _ = pipeline.find_latest_zip(
        folder, pattern=zc.get("pattern") or "*.zip",
        name_contains=(zc.get("name_contains") or "").strip(),
        min_age_sec=0, log=lambda *_: None)
    if not p:
        return False
    pipeline.mark_zip_done(p)
    return True


def tick():
    win.schedule = scheduler.load_schedule()
    win._refresh_sched_table()
    # 只留测试任务到点，避免误跑真实任务
    for t in win.schedule["tasks"]:
        if t["name"] != TEST_NAME and t["enabled"]:
            print(f"  注意：真实任务 [{t['name']}] 也启用了定时，测试期间它可能被一起执行")
    win._sched_tick()


def status(path=None):
    return scheduler.task_from_file(path or tpath).get("last_status") or ""


def wait_status(timeout, path=None):
    deadline = time.time() + timeout
    last = ""
    while time.time() < deadline:
        app.processEvents()
        last = status(path)
        if last in ("ok", "failed", "timeout", "skipped"):
            return last
        time.sleep(0.4)
    return last


def wait_both(timeout, paths):
    """等两个任务都跑到终态。"""
    deadline = time.time() + timeout
    done = ("ok", "failed", "timeout", "skipped")
    while time.time() < deadline:
        app.processEvents()
        if all(status(p) in done for p in paths):
            return [status(p) for p in paths]
        time.sleep(0.5)
    return [status(p) for p in paths]


def wait_idle(timeout=120):
    deadline = time.time() + timeout
    while time.time() < deadline:
        app.processEvents()
        if not win._sched_busy:
            return True
        time.sleep(0.2)
    return False


def wait_due(path, timeout=15):
    """等任务变成「该跑」。

    上一个任务刚跑完时，last_run 的落盘比队列空闲稍晚一点，
    写完立刻读可能还是旧值 —— 直接断言会时不时假失败（不是功能坏了）。
    这里给它一小段时间。
    """
    deadline = time.time() + timeout
    while time.time() < deadline:
        app.processEvents()
        if scheduler.is_due(scheduler.task_from_file(path)):
            return True
        time.sleep(0.2)
    return scheduler.is_due(scheduler.task_from_file(path))


try:
    # ---------------- 阶段1：包已处理过 → 跳过 ----------------
    print("阶段1：重复保护开启，包未更新应跳过", flush=True)
    write_task(skip_same=True, images=False)
    if not prime_zip_state():
        print("  跳过：拿不到当前压缩包，无法构造「已处理过」的前提")
        raise SystemExit(0)
    assert wait_due(tpath)
    tick()
    st = wait_status(120)
    t = scheduler.task_from_file(tpath)
    print("  状态 =", st, "|", scheduler.last_run_text(t),
          "|", (t.get("last_error") or "")[:90], flush=True)
    assert st == "skipped", f"阶段1 应为 skipped，实际 {st}"
    print("  ✓ 包未更新自动跳过，未重复生成", flush=True)

    # ---------------- 阶段2：关闭重复保护 → 真正跑 ----------------
    print("阶段2：关闭重复保护，应真正跑流水线", flush=True)
    assert wait_idle(), "队列没回到空闲"
    write_task(skip_same=False, images=False)
    assert wait_due(tpath)
    tick()
    st = wait_status(600)
    t = scheduler.task_from_file(tpath)
    print("  状态 =", st, "|", scheduler.last_run_text(t),
          "|", (t.get("last_error") or "")[:120], flush=True)
    assert st == "ok", f"阶段2 应为 ok，实际 {st}"
    assert win._sched_busy is False, "队列应已空闲"
    out = [f for f in os.listdir(OUT_DIR)] if os.path.isdir(OUT_DIR) else []
    print("  产出:", out[:3], flush=True)
    assert out, "没有生成成品文件"
    print("  ✓ 正常生成，队列回到空闲", flush=True)

    # ---------------- 阶段3：两个任务同时到点 → 排队依次执行 ----------------
    print("阶段3：两个任务同时到点，应排队依次跑完（等待机制）", flush=True)
    assert wait_idle(), "队列没回到空闲"
    write_task(skip_same=False, images=False, path=tpath,
               name=TEST_NAME, time_str="00:02")
    write_task(skip_same=False, images=False, path=tpath2,
               name=TEST_NAME2, time_str="00:03")
    # write_task 里的清空偶发被「保留磁盘较新 last_run」的逻辑吃掉
    # （阶段2 刚跑完，last_run 就是刚才那次），这里再明确清一遍，
    # 保证两个任务在阶段3 都是「该跑」状态，否则 is_due 会假失败。
    for _p in (tpath, tpath2):
        task_store.update_schedule(_p, {"last_run": "", "last_status": "",
                                        "last_error": ""})
    for _p in (tpath, tpath2):
        _t = scheduler.task_from_file(_p)
        print(f"  诊断 {_t.get('name')}: enabled={_t.get('enabled')} "
              f"mode={_t.get('mode')} time={_t.get('time')!r} "
              f"last_run={_t.get('last_run')!r} due={scheduler.is_due(_t)}",
              flush=True)
    assert wait_due(tpath)
    assert wait_due(tpath2)
    tick()
    states = wait_both(900, [tpath, tpath2])
    print("  状态 =", states, flush=True)
    assert states == ["ok", "ok"], f"两个任务都应 ok，实际 {states}"
    # 串行验证：日志里「第二个任务开始」必须晚于「第一个任务完成」
    # （last_run 是入队时间，两个任务同刻入队，不能用它判断先后）
    log_text = win.log_view.toPlainText()
    pos = {}
    for n in (TEST_NAME, TEST_NAME2):
        pos[n] = (log_text.rfind(f"定时任务开始: {n}"),
                  log_text.rfind(f"定时任务完成: {n}"))
        print("  ", n, "start@", pos[n][0], "done@", pos[n][1], flush=True)
    first = TEST_NAME if pos[TEST_NAME][0] < pos[TEST_NAME2][0] else TEST_NAME2
    second = TEST_NAME2 if first == TEST_NAME else TEST_NAME
    assert pos[first][1] != -1 and pos[second][0] != -1, "日志里缺少开始/完成记录"
    assert pos[first][1] < pos[second][0], (
        f"[{second}] 抢在 [{first}] 完成前就开始了，说明没排队")
    print("  ✓ 同时到点会排队逐个跑，两个都完成", flush=True)
    print("E2E PASS", flush=True)
finally:
    for p in (tpath, tpath2, task_store.launcher_path(tpath),
              task_store.launcher_path(tpath2)):
        try:
            if os.path.exists(p):
                os.remove(p)
        except OSError:
            pass
    shutil.rmtree(OUT_DIR, ignore_errors=True)

# 走到这里说明三个阶段断言全过。PyQt 在 Windows 解释器退出阶段会崩一下
# （内容全 PASS 但进程返回非 0，会把回归判定污染成 FAIL），这里干净退出。
# 断言失败时会在上面直接抛异常，走不到这行，退出码仍是 1。
sys.stdout.flush()
os._exit(0)
