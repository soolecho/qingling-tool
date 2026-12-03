# -*- coding: utf-8 -*-
"""定时规则单元测试：每天固定时间 / 时间段内每 N 分钟 / 补跑 / 下次运行时间。

    python test_scheduler_modes.py
"""
import os
import sys
import traceback
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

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


def mk(mode="daily", time="08:30", start="08:00", end="18:00", every=30,
       last="", enabled=True):
    return {"enabled": enabled, "mode": mode, "time": time,
            "interval": {"start": start, "end": end, "every_min": every},
            "last_run": last}


def at(h, m, s=0):
    return datetime(2026, 10, 26, h, m, s)


def main():
    print("1) 每天固定时间（原有逻辑不受影响）")
    t = mk(time="08:30")
    check("没跑过 → 到点就该跑", scheduler.is_due(t, at(8, 30)) is True)
    check("没到点 → 不跑", scheduler.is_due(t, at(8, 29)) is False)
    check("跑过了 → 当天不再跑",
          scheduler.is_due(mk(time="08:30",
                              last="2026-10-26 08:30:05"), at(9, 0)) is False)
    check("昨天跑过、今天到点 → 补跑",
          scheduler.is_due(mk(time="08:30",
                              last="2026-10-25 08:30:05"), at(9, 0)) is True)
    check("没启用 → 不跑", scheduler.is_due(mk(time="08:30", enabled=False),
                                        at(9, 0)) is False)
    check("下次运行 = 明天", scheduler.next_run_text(
        mk(time="08:30", last="2026-10-26 08:30:05"), at(9, 0)).startswith("明天"),
        scheduler.next_run_text(mk(time="08:30",
                                   last="2026-10-26 08:30:05"), at(9, 0)))

    print("2) 时间段内每 N 分钟：08:00-18:00 每 30 分钟")
    t = mk(mode="interval")
    check("07:59 还没到窗口 → 不跑", scheduler.is_due(t, at(7, 59)) is False)
    check("08:00 正好第一个点 → 跑", scheduler.is_due(t, at(8, 0)) is True)
    check("08:07 仍在 08:00 这个点内（没跑过）→ 跑",
          scheduler.is_due(t, at(8, 7)) is True)
    check("08:07 已跑过 08:00 → 不重复跑",
          scheduler.is_due(mk(mode="interval", last="2026-10-26 08:00:10"),
                           at(8, 7)) is False)
    check("08:31 进入下一个点 → 跑",
          scheduler.is_due(mk(mode="interval", last="2026-10-26 08:00:10"),
                           at(8, 31)) is True)
    check("17:59 已跑过 17:30 → 等 18:00",
          scheduler.is_due(mk(mode="interval", last="2026-10-26 17:30:05"),
                           at(17, 59)) is False)
    check("18:00 最后一个点 → 跑",
          scheduler.is_due(mk(mode="interval", last="2026-10-26 17:30:05"),
                           at(18, 0)) is True)
    check("18:05 已跑过 18:00 → 今天结束",
          scheduler.is_due(mk(mode="interval", last="2026-10-26 18:00:05"),
                           at(18, 5)) is False)
    check("18:05 最后一次没跑（程序关着）→ 启动补跑",
          scheduler.is_due(mk(mode="interval", last="2026-10-26 17:30:05"),
                           at(18, 5)) is True)

    print("3) 间隔设置生效")
    t10 = mk(mode="interval", every=10)
    check("每 10 分钟：08:09 命中 08:00 点",
          scheduler.latest_slot(at(8, 9), t10["interval"]) == at(8, 0),
          scheduler.latest_slot(at(8, 9), t10["interval"]))
    check("每 10 分钟：08:11 命中 08:10 点",
          scheduler.latest_slot(at(8, 11), t10["interval"]) == at(8, 10))
    t60 = mk(mode="interval", every=60)
    check("每 60 分钟：09:30 命中 09:00 点",
          scheduler.latest_slot(at(9, 30), t60["interval"]) == at(9, 0))

    print("4) 非法配置兜底")
    bad = mk(mode="interval", start="18:00", end="08:00")
    check("结束早于开始 → 不跑", scheduler.is_due(bad, at(10, 0)) is False)
    check("结束早于开始 → 下次运行空", scheduler.next_run_dt(bad, at(10, 0)) is None)
    bad2 = {"enabled": True, "mode": "interval", "interval": {}}
    check("缺字段按默认补（08:00-18:00/30）",
          scheduler.norm_interval({}) == {"start": "08:00", "end": "18:00",
                                          "every_min": 30})
    check("间隔 0 被兜成默认 30",
          scheduler.norm_interval({"every_min": 0})["every_min"] == 30,
          scheduler.norm_interval({"every_min": 0}))
    check("间隔上限被夹到 1440",
          scheduler.norm_interval({"every_min": 99999})["every_min"] == 1440,
          scheduler.norm_interval({"every_min": 99999}))
    check("间隔字符串也能认", scheduler.norm_interval({"every_min": "15"})["every_min"] == 15)

    print("5) 下次运行时间展示")
    check("窗口前 → 今天开始时间",
          scheduler.next_run_text(mk(mode="interval"), at(7, 0)) == "今天 08:00",
          scheduler.next_run_text(mk(mode="interval"), at(7, 0)))
    check("窗口内 → 下一个点",
          scheduler.next_run_text(mk(mode="interval",
                                     last="2026-10-26 08:00:05"),
                                  at(8, 7)) == "今天 08:30",
          scheduler.next_run_text(mk(mode="interval",
                                     last="2026-10-26 08:00:05"), at(8, 7)))
    check("窗口结束后 → 明天开始",
          scheduler.next_run_text(mk(mode="interval"), at(18, 30)) == "明天 08:00",
          scheduler.next_run_text(mk(mode="interval"), at(18, 30)))
    check("停用 → 显示已停用",
          scheduler.next_run_text(mk(enabled=False)) == "已停用")

    print("6) 运行方式文案")
    check("daily 文案", scheduler.mode_text(mk(time="08:30")) == "每日 08:30",
          scheduler.mode_text(mk(time="08:30")))
    check("interval 文案",
          scheduler.mode_text(mk(mode="interval", start="08:00", end="18:00",
                                 every=30)) == "08:00-18:00 每30分",
          scheduler.mode_text(mk(mode="interval")))

    print("7) 多任务同时到点（等待机制的数据基础）")
    now = at(8, 5)
    tasks = [dict(mk(time="08:00"), name=f"任务{i}") for i in range(3)]
    due = scheduler.due_tasks({"tasks": tasks}, now)
    check("3 个任务同时到点都被选中", len(due) == 3, len(due))
    for t in due:      # 模拟「已入队」标记
        scheduler.mark_started(t, now)
    again = scheduler.due_tasks({"tasks": tasks}, at(8, 6))
    check("入队后不会重复入队（不会跑两遍）", len(again) == 0, len(again))

    print(f"\n结果：通过 {PASS}，失败 {FAIL}")
    return 1 if FAIL else 0


if __name__ == "__main__":
    os.chdir(os.path.dirname(os.path.abspath(__file__)))
    try:
        sys.exit(main())
    except Exception:
        traceback.print_exc()
        sys.exit(2)
