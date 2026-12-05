# -*- coding: utf-8 -*-
"""界面卡死探针：主线程一旦被卡住，把各线程的调用栈落盘。

为什么需要它：PyQt 窗口「没反应」的时候，进程还活着、日志也停在同一行，
从外面完全看不出卡在哪。这里用一个后台线程盯主线程的心跳（主线程用 QTimer
每秒打一次卡），超过阈值就把 sys._current_frames() 里主线程那一摞栈写成
logs/_界面卡死_时间.txt —— 下次再卡，直接看文件，不用猜。

纯 Python，不 import PyQt，测试里可以直接起一个假线程验证。
"""

import os
import sys
import threading
import time
import traceback

DEFAULT_STALL = 20.0     # 秒：多久没心跳算卡住
DEFAULT_TICK = 5.0       # 秒：后台多久查一次


class UiWatchdog:
    def __init__(self, dump_dir, stall_sec=DEFAULT_STALL, tick=DEFAULT_TICK):
        self.dump_dir = dump_dir
        self.stall_sec = max(3.0, float(stall_sec))
        self.tick = max(0.5, float(tick))
        self._last = time.time()
        self._ui_tid = threading.get_ident()
        self._stop = False
        self._dumped = False
        self._thread = None
        self.last_dump = ""      # 最近一次落盘的文件（界面可以提示）

    # ---- 主线程每秒调一次
    def beat(self):
        self._last = time.time()
        self._dumped = False     # 缓过来了，下次再卡重新留证据

    def start(self):
        if self._thread is not None:
            return
        self._thread = threading.Thread(
            target=self._loop, name="ui-watchdog", daemon=True)
        self._thread.start()

    def stop(self):
        self._stop = True

    def _loop(self):
        while not self._stop:
            time.sleep(self.tick)
            idle = time.time() - self._last
            if idle < self.stall_sec or self._dumped:
                continue
            self._dumped = True
            try:
                self._dump(idle)
            except Exception:
                pass

    def _dump(self, idle):
        frames = sys._current_frames()
        stamp = time.strftime("%Y%m%d-%H%M%S")
        path = os.path.join(self.dump_dir, f"_界面卡死_{stamp}.txt")
        lines = [f"界面无响应 {idle:.0f} 秒（{stamp}）",
                 f"进程 {os.getpid()}｜线程数 {len(frames)}", ""]
        ui = frames.get(self._ui_tid)
        if ui is not None:
            lines.append("=== 界面主线程（卡在这里）===")
            lines.extend(traceback.format_stack(ui))
            lines.append("")
        for tid, fr in frames.items():
            if tid == self._ui_tid:
                continue
            lines.append(f"=== 其它线程 {tid} ===")
            lines.extend(traceback.format_stack(fr))
            lines.append("")
        os.makedirs(self.dump_dir, exist_ok=True)
        with open(path, "w", encoding="utf-8") as f:
            f.write("\n".join(lines))
        self.last_dump = path
        print(f"界面卡住 {idle:.0f} 秒，调用栈已写到 {path}", flush=True)
