# -*- coding: utf-8 -*-
"""界面卡死检测（打包前的必跑项）。

做法：在 Qt 事件循环里挂一个 20ms 心跳定时器 —— 如果界面线程被阻塞，
心跳就会漏拍，相邻两次心跳的间隔 = 界面「卡住」了多久。
然后跑一次假的长任务（3 秒）+ 慢通知（1.5 秒），
要求：心跳最大间隔 < 0.35 秒（也就是界面始终能响应）。

    python test_ui_hang.py

全程 offscreen + 临时目录，不碰真实任务、不发真网络请求。
"""
import os
import shutil
import sys
import tempfile
import time
import traceback
from datetime import datetime, timedelta

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from PyQt6.QtCore import Qt, QTime, QTimer
from PyQt6.QtWidgets import QApplication, QMessageBox

import app_settings
import main as app_main
import notify
import scheduler
import task_store

PASS, FAIL = 0, 0
MAX_GAP = 0.35          # 允许的最大卡顿（秒）


def check(name, cond, extra=""):
    global PASS, FAIL
    if cond:
        PASS += 1
        print(f"  [OK] {name}")
    else:
        FAIL += 1
        print(f"  [FAIL] {name} {extra}")


class Beat:
    """20ms 心跳，记录事件循环的最大停顿。"""

    def __init__(self):
        self.last = time.perf_counter()
        self.max_gap = 0.0
        self.count = 0
        self.timer = QTimer()
        self.timer.setInterval(20)
        self.timer.timeout.connect(self._tick)
        self.timer.start()

    def _tick(self):
        now = time.perf_counter()
        gap = now - self.last
        if gap > self.max_gap:
            self.max_gap = gap
        self.last = now
        self.count += 1

    def reset(self):
        self.max_gap = 0.0
        self.last = time.perf_counter()
        self.count = 0


def spin(app, seconds, until=None):
    """转事件循环（模拟用户等待），可选提前结束条件。"""
    end = time.time() + seconds
    while time.time() < end:
        app.processEvents()
        if until is not None and until():
            return True
        time.sleep(0.004)
    return until() if until is not None else False


def seed_tasks(tmp, n=1):
    """造任务：压缩包目录里放一个「旧」的 zip，模板路径随便给个存在的文件。"""
    zdir = os.path.join(tmp, "zips")
    os.makedirs(zdir, exist_ok=True)
    zpath = os.path.join(zdir, "原始表.zip")
    with open(zpath, "wb") as f:
        f.write(b"PK\x05\x06" + b"\x00" * 18)      # 空 zip 头，占位即可
    old = time.time() - 3600
    os.utime(zpath, (old, old))
    tpl = os.path.join(tmp, "模板.xlsx")
    with open(tpl, "wb") as f:
        f.write(b"x")

    paths = []
    for i in range(n):
        name = f"测试任务{i + 1}"
        p = task_store.task_path(name)
        cfg = task_store.new_task_data(name)
        cfg["zip"].update({"mode": "folder", "dir": zdir, "min_age_sec": 0})
        cfg["template"].update({"path": tpl, "output_dir": os.path.join(tmp, "out")})
        cfg["schedule"].update({"enabled": True, "time": "23:59", "push": False})
        cfg["notify"]["wecom"].update({"enabled": True, "key": "fake-key"})
        task_store.write_task(p, cfg)
        # 把 last_run 写成「现在」：保证测试期间任何时刻都不算到点，
        # 免得 tick 真的去起子进程跑流水线
        task_store.update_schedule(
            p, {"last_run": datetime.now().strftime("%Y-%m-%d %H:%M:%S")})
        paths.append(p)
    return paths


def main():
    tmp = tempfile.mkdtemp(prefix="qlhang_")
    task_store.TASKS_DIR = os.path.join(tmp, "tasks")
    task_store.BASE_DIR = tmp
    notify.LOGS_DIR = os.path.join(tmp, "logs")
    app_settings.SETTINGS_PATH = os.path.join(tmp, "app_settings.json")

    # 无界面环境下对话框会阻塞，统一改成不弹
    for fn in ("information", "warning", "critical", "question"):
        setattr(QMessageBox, fn, staticmethod(lambda *a, **k: None))

    paths = seed_tasks(tmp, n=1)
    task_path = paths[0]
    app = QApplication([])
    win = app_main.MainWindow(task_path)
    win.show()
    app.processEvents()
    beat = Beat()

    print("1) 启动状态")
    check("托盘不可用时优雅降级（不崩）", win.tray is None)
    check("防休眠计数初始为 0", win._awake_depth == 0)
    check("单实例服务未占位（测试环境）", isinstance(
        app_main.APP_ID, str) and app_main.APP_ID)

    # ---------- 假的长任务（3 秒），验证界面不卡 ----------
    # 签名必须和真 run_pipeline(cfg, log=print) 一致：
    # 之前写成了 (log, progress)，正好掩盖了 Worker 位置参数错位的 bug
    def fake_pipeline(cfg, log=print, progress=None):
        assert isinstance(cfg, dict) and "zip" in cfg, (
            "run_pipeline 第一个参数必须是配置字典，实际收到 %r" % (cfg,))
        progress = progress or (lambda v: None)
        for i in range(30):
            log(f"模拟处理 {i + 1}/30 行块")
            progress(int((i + 1) / 30 * 100))
            time.sleep(0.1)
        return {"row_count": 10918, "images": ["a.png", "b.png", "c.png"],
                "output_xlsx": os.path.join(tmp, "out", "成品.xlsx")}

    # ---------- 假的慢通知（1.5 秒），验证网络不在界面线程 ----------
    def slow_send(cfg, info, log=print):
        log("[测试] 假装在发企业微信（1.5 秒）")
        time.sleep(1.5)
        return "sent", "ok"

    app_main.run_pipeline = fake_pipeline
    real_send = notify.send_result
    notify.send_result = slow_send

    try:
        print("2) 跑 3 秒假任务，看界面是否一直响应")
        beat.reset()
        t0 = time.perf_counter()
        win._on_run_pipeline()
        click_cost = time.perf_counter() - t0
        check("点「开始处理」立刻返回（不等任务）", click_cost < 0.4,
              f"{click_cost:.3f}s")
        check("任务开始时就阻止了休眠", win._awake_depth == 1, win._awake_depth)
        ok = spin(app, 6.0, until=lambda: win.last_result is not None)
        check("假任务已跑完", ok and win.last_result is not None)
        check("界面线程最大停顿 < %.2fs" % MAX_GAP, beat.max_gap < MAX_GAP,
              f"max_gap={beat.max_gap:.3f}s, beats={beat.count}")
        check("心跳次数够多（说明事件循环没停）", beat.count > 100, beat.count)
        check("结果行数正确", (win.last_result or {}).get("row_count") == 10918)
        check("任务结束后恢复休眠策略", win._awake_depth == 0, win._awake_depth)
        spin(app, 2.2)      # 等后台那条慢通知跑完
        check("慢通知没卡界面（后台线程发完）",
              any("已发送到企业微信" in ln for ln in win.log_view.toPlainText().splitlines()),
              "log 里没有『已发送到企业微信』")
        check("通知结束后心跳仍正常", beat.max_gap < MAX_GAP,
              f"max_gap={beat.max_gap:.3f}s")

        print("3) 失败路径：常驻通知 + 关闭时输出日志")
        def boom(cfg, log=print, progress=None):
            assert isinstance(cfg, dict) and "zip" in cfg, (
                "run_pipeline 第一个参数必须是配置字典，实际收到 %r" % (cfg,))
            log("准备出错…")
            raise RuntimeError("压缩包密码错误")
        app_main.run_pipeline = boom
        beat.reset()
        win.last_result = None
        win._run_lines = []
        win._on_run_pipeline()
        ok = spin(app, 3.0, until=lambda: len(win._popups) > 0)
        check("失败时弹出常驻通知", ok and len(win._popups) == 1,
              len(win._popups))
        check("常驻通知置顶", bool(
            win._popups and (win._popups[0].windowFlags()
                             & Qt.WindowType.WindowStaysOnTopHint)))
        check("失败后恢复休眠策略", win._awake_depth == 0, win._awake_depth)
        check("失败不会弹模态框卡住界面", beat.max_gap < MAX_GAP,
              f"max_gap={beat.max_gap:.3f}s")
        pop = win._popups[0]
        log_text = pop.view.toPlainText()
        check("常驻通知里有运行日志", "准备出错" in log_text, log_text[:80])
        pop.close()
        app.processEvents()
        check("点 ✕ 后窗口已关闭", not pop.isVisible())
        check("点 ✕ 后写出了日志文件",
              bool(pop.log_file) and os.path.exists(pop.log_file), pop.log_file)
        body = open(pop.log_file, encoding="utf-8").read() if pop.log_file else ""
        check("日志文件含异常信息", "压缩包密码错误" in body, body[:120])
        check("日志文件含运行日志", "准备出错" in body)
        check("关闭后从弹窗列表移除", len(win._popups) == 0, len(win._popups))
    finally:
        notify.send_result = real_send

    print("4) 界面操作耗时（不该超过 0.3 秒）")
    t0 = time.perf_counter()
    win._collect_config()
    cost = time.perf_counter() - t0
    check("收集并保存配置 < 0.3s", cost < 0.3, f"{cost:.3f}s")

    for i in range(30):        # 造 30 个任务，测任务表刷新
        cfg = task_store.new_task_data(f"压力任务{i}")
        cfg["schedule"].update({"enabled": True, "time": "23:58"})
        p = task_store.task_path(f"压力任务{i}")
        task_store.write_task(p, cfg)
        task_store.update_schedule(
            p, {"last_run": datetime.now().strftime("%Y-%m-%d %H:%M:%S")})
    win.schedule = scheduler.load_schedule()
    beat.reset()
    t0 = time.perf_counter()
    win._refresh_sched_table()
    cost = time.perf_counter() - t0
    check("31 个任务刷新表格 < 0.3s", cost < 0.3, f"{cost:.3f}s")
    check("刷新表格没卡界面", beat.max_gap < MAX_GAP, f"{beat.max_gap:.3f}s")

    t0 = time.perf_counter()
    win._sched_tick()
    cost = time.perf_counter() - t0
    check("调度 tick < 0.3s", cost < 0.3, f"{cost:.3f}s")
    check("到点判定正确（23:58 未到点则不跑）", win._sched_busy is False)

    print("5) 全部启用 / 全部停用（多任务后台运行）")
    win._on_enable_all(True)
    app.processEvents()
    enabled = [t["name"] for t in scheduler.load_schedule()["tasks"]
               if t["enabled"]]
    check("全部启用后所有任务都在后台跑", len(enabled) == 31, len(enabled))
    check("当前任务的勾选框同步", win.ck_sched_on.isChecked())
    win._on_enable_all(False)
    app.processEvents()
    enabled2 = [t for t in scheduler.load_schedule()["tasks"] if t["enabled"]]
    check("全部停用生效", len(enabled2) == 0, len(enabled2))
    check("当前任务的勾选框也同步关掉", not win.ck_sched_on.isChecked())

    print("6) 单实例")
    first, server = app_main._acquire_single_instance()
    check("第一个实例抢到锁", first is True and server is not None)
    second, server2 = app_main._acquire_single_instance()
    check("第二个实例被挡住", second is False and server2 is None)
    if server is not None:
        server.close()

    print("7) 切换任务不卡")
    beat.reset()
    t0 = time.perf_counter()
    win._open_task(task_store.list_task_files()[-1])
    app.processEvents()
    cost = time.perf_counter() - t0
    check("切换任务 < 0.5s", cost < 0.5, f"{cost:.3f}s")
    check("切换任务没卡界面", beat.max_gap < MAX_GAP, f"{beat.max_gap:.3f}s")

    print("8) 运行方式：每天固定时间 / 时间段内每 N 分钟")
    check("默认是每天固定时间", win.cmb_sched_mode.currentIndex() == 0)
    check("默认显示 daily 行、隐藏 interval 行",
          not win.w_daily.isHidden() and win.w_interval.isHidden())
    win.cmb_sched_mode.setCurrentIndex(1)
    app.processEvents()
    check("切到间隔模式：显示 interval 行、隐藏 daily 行",
          win.w_interval.isHidden() is False and win.w_daily.isHidden() is True)
    win.te_iv_start.setTime(QTime(7, 0))
    win.te_iv_end.setTime(QTime(19, 0))
    win.sp_iv_every.setValue(15)
    win.ck_sched_on.setChecked(True)
    app.processEvents()
    disk = task_store.read_task(win.task_path)["schedule"]
    check("mode 落盘", disk.get("mode") == "interval", disk.get("mode"))
    check("时间段落盘",
          disk.get("interval") == {"start": "07:00", "end": "19:00",
                                   "every_min": 15}, disk.get("interval"))
    t = scheduler.task_from_file(win.task_path)
    check("调度读到间隔模式",
          t["mode"] == "interval" and t["interval"]["every_min"] == 15, t)
    win.schedule = scheduler.load_schedule()   # 现扫一遍（tick 里本来就会扫）
    win._refresh_sched_table()
    app.processEvents()
    row_txt = [win.tbl_sched.item(r, 2).text()
               for r in range(win.tbl_sched.rowCount())
               if win.tbl_sched.item(r, 0) and
               win.tbl_sched.item(r, 0).data(Qt.ItemDataRole.UserRole) is None]
    check("任务表显示运行方式文案",
          any("07:00-19:00 每15分" in (win.tbl_sched.item(r, 2).text() or "")
              for r in range(win.tbl_sched.rowCount())),
          row_txt[:3])
    win.cmb_sched_mode.setCurrentIndex(0)
    app.processEvents()
    check("切回 daily 后落盘",
          task_store.read_task(win.task_path)["schedule"]["mode"] == "daily")

    print("9) 多任务同时到点 → 排队等待，一个都不丢")

    class FakeRunner:
        """假队列：只记录提交了谁，不真的跑子进程。"""

        def __init__(self):
            self.submitted = []
            self.finished = 0

        def submit(self, task):
            self.submitted.append(task)

        def pending(self):
            return max(0, len(self.submitted) - self.finished)

        def isRunning(self):
            return True

        def stop(self):
            pass

        def wait(self, *_):
            return True

        def terminate(self):
            pass

    past = (datetime.now() - timedelta(minutes=10)).strftime("%H:%M")
    for i in range(3):
        cfg = task_store.new_task_data(f"排队任务{i}")
        cfg["schedule"].update({"enabled": True, "mode": "daily",
                                "time": past, "push": False})
        p = task_store.task_path(f"排队任务{i}")
        task_store.write_task(p, cfg)
        task_store.update_schedule(p, {"last_run": ""})
    win.runner = FakeRunner()
    win._ensure_runner = lambda: None
    win._sched_busy = False
    win.schedule = scheduler.load_schedule()
    win._sched_tick()
    app.processEvents()
    names = [t["name"] for t in win.runner.submitted]
    check("3 个同时到点的任务全部入队", len(names) == 3, names)
    check("入队后标记为已开始（不会重复跑）",
          all(scheduler.task_from_file(
              task_store.task_path(n))["last_status"] == "running" for n in names),
          names)
    win._sched_tick()
    app.processEvents()
    check("再 tick 也不会重复入队", len(win.runner.submitted) == 3,
          len(win.runner.submitted))
    check("排队状态显示在界面上",
          "排队" in win.lbl_sched_status.text()
          or "等待" in win.lbl_sched_status.text(),
          win.lbl_sched_status.text())
    # 模拟先跑的那个结束：队列里还有 2 个 → 仍算忙，不置空闲
    win.runner.finished = 1        # 真队列跑完就出队了
    win._on_sched_task_done(win.runner.submitted[0], "ok", "")
    app.processEvents()
    check("队列还有任务时不置空闲", win._sched_busy is True)
    check("状态栏提示还有几个在等",
          "2" in win.lbl_sched_status.text(), win.lbl_sched_status.text())
    win.runner = None
    win._awake_off(force=True)

    win._really_quit = True
    win.close()
    app.processEvents()
    shutil.rmtree(tmp, ignore_errors=True)
    print(f"\n结果：通过 {PASS}，失败 {FAIL}")
    return 1 if FAIL else 0


if __name__ == "__main__":
    os.chdir(os.path.dirname(os.path.abspath(__file__)))
    try:
        sys.exit(main())
    except Exception:
        traceback.print_exc()
        sys.exit(2)
