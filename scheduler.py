# -*- coding: utf-8 -*-
"""定时调度逻辑（不依赖界面，可单独测试）。

任务清单不再单独维护：**tasks 目录下有几个 .task.json，就有几个任务**。
每个任务文件里自带 schedule 段（启用/每日时间/自动推送/看门狗），
所以「配置」和「运行方式」永远是同一份文件，不会出现两处不一致。

调度规则（两种运行方式）：
  · daily    每天固定时间，**可以多个时间点**：times=["08:30","17:30"]
             （老任务文件里只有单个 time 也照旧认；times 优先）
  · interval 时间段内每隔 N 分钟：如 08:00-18:00 每 30 分钟
  - 到点且该时间点之后没跑过 → 执行（含补跑：启动时发现时间点已过未跑，立即跑一次）
  - 手动「立即运行」随时可以，不受时间限制
  - 多任务同时到点 → 全部进队列，一个一个跑（等待机制），
    防止同时写同一张通报表；排队中的任务不会因为等待而丢失
  - 单任务超过自己的 max_runtime_sec 看门狗时长 → 强制结束，标记 timeout，队列继续
"""

import os
import re
from datetime import datetime, timedelta

import task_store
from defaults import DEFAULT_TASK_SCHEDULE

BASE_DIR = task_store.BASE_DIR
TASKS_DIR = task_store.TASKS_DIR
# 旧版调度文件：只在迁移时读，不再写（保留常量避免外部引用报错）
SCHEDULE_PATH = os.path.join(BASE_DIR, "schedule.json")

TIME_FMT = "%Y-%m-%d %H:%M:%S"
SCHED_KEYS = ("enabled", "mode", "time", "times", "interval", "push",
              "max_runtime_sec", "last_run", "last_status", "last_error")
DEFAULT_INTERVAL = {"start": "08:00", "end": "18:00", "every_min": 30}


def norm_mode(value):
    """运行方式归一：daily（每天固定时间）/ interval（时间段内每 N 分钟）。"""
    v = str(value or "").strip().lower()
    return "interval" if v in ("interval", "span", "period", "循环", "时段") \
        else "daily"


def norm_interval(value):
    """时间段配置归一（缺字段补默认，数值夹在合理范围）。"""
    iv = dict(DEFAULT_INTERVAL)
    if isinstance(value, dict):
        iv.update(value)
    s = normalize_time(iv.get("start")) or DEFAULT_INTERVAL["start"]
    e = normalize_time(iv.get("end")) or DEFAULT_INTERVAL["end"]
    try:
        every = int(iv.get("every_min") or 30)
    except (TypeError, ValueError):
        every = 30
    return {"start": s, "end": e, "every_min": max(1, min(1440, every))}


def normalize_times(value, fallback=""):
    """每日时间点归一：['17:30','08:30'] → ['08:30','17:30']（排序去重）。

    为什么要支持多个：同一个任务一天要在几个固定时刻各跑一次
    （比如早上 08:30 发一次、下午 17:30 再发一次），以前只能「复制一个任务」，
    结果两份配置要各改一遍，很容易改漏。

    能接受三种写法（方便手工改 JSON）：
      · 列表      ["08:30", "17:30"]
      · 逗号串    "08:30,17:30"（中英文逗号、分号、空格都当分隔）
      · 单个      "08:30"
    非法项直接丢掉；一个都不剩时退回 fallback（老任务文件的 schedule.time）。
    """
    raw = []
    if isinstance(value, (list, tuple, set)):
        raw = list(value)
    elif isinstance(value, str):
        raw = re.split(r"[,，;；\s]+", value)
    elif value is not None:
        raw = [value]
    out = []
    for item in raw:
        t = normalize_time(item)
        if t and t not in out:
            out.append(t)
    if not out:
        t = normalize_time(fallback)
        if t:
            out.append(t)
    return sorted(out)


def task_times(task):
    """任务的所有每日时间点（times 优先，老 time 兜底）。

    对外只暴露「多个时间点」这一种语义：读到老配置时自动把单个 time 包成
    长度为 1 的列表，上层不用再判断有没有 times 字段。
    """
    return normalize_times((task or {}).get("times"),
                           (task or {}).get("time") or "")


# ------------------------------------------------------------------ 任务视图

def task_from_file(path):
    """任务配置文件 → 调度用的任务 dict。"""
    try:
        cfg = task_store.read_task(path)
    except Exception:
        cfg = {}
    s = cfg.get("schedule") or {}
    times = normalize_times(s.get("times"), s.get("time") or "")
    return {
        "name": (cfg.get("_meta") or {}).get("task_name")
        or task_store.task_name(path),
        "config_path": path,
        "_path": path,
        "mode": norm_mode(s.get("mode")),
        "interval": norm_interval(s.get("interval")),
        "times": times,
        # time 保留为「第一个时间点」：老的命令行/脚本/界面还在读它
        "time": times[0] if times else "",
        "push": bool(s.get("push", True)),
        "enabled": bool(s.get("enabled")),
        "max_runtime_sec": int(s.get("max_runtime_sec") or 1800),
        "last_run": s.get("last_run") or "",
        "last_status": s.get("last_status") or "",
        "last_error": s.get("last_error") or "",
    }


def scan_tasks():
    """扫描 tasks 目录，返回任务 dict 列表（每次现扫，杜绝状态不同步）。"""
    out = []
    for p in task_store.list_task_files():
        t = task_from_file(p)
        if t.get("name") and t.get("config_path"):
            out.append(t)
    return out


def load_schedule(path=None):
    """兼容旧接口：返回 {"max_runtime_sec": .., "tasks": [...]}。

    任务列表来自 tasks 目录扫描；path 参数已废弃（保留只为不破坏调用）。
    """
    tasks = scan_tasks()
    mrs = min([t["max_runtime_sec"] for t in tasks], default=1800)
    return {"max_runtime_sec": mrs, "tasks": tasks}


def persist_task(task):
    """把任务的内存状态（启用/时间/推送/上次结果）写回它自己的配置文件。"""
    path = task.get("_path") or task.get("config_path")
    if not path or not os.path.exists(path):
        return False
    data = {}
    for k in SCHED_KEYS:
        if k in task:
            data[k] = task[k]
    times = task_times(data if data else task)
    data["times"] = times
    # time 只当兼容字段写（= 第一个时间点），界面和调度都以 times 为准
    data["time"] = times[0] if times else ""
    data["mode"] = norm_mode(data.get("mode") or task.get("mode"))
    data["interval"] = norm_interval(data.get("interval") or task.get("interval"))
    data["max_runtime_sec"] = max(5, int(data.get("max_runtime_sec") or 1800))
    return task_store.update_schedule(path, data)


def save_schedule(data):
    """兼容旧接口：把 data["tasks"] 里每条任务的运行状态写回各自文件。

    注意：任务清单以目录为准，这里不会新增/删除任务文件。
    """
    for t in (data or {}).get("tasks") or []:
        persist_task(t)


# ------------------------------------------------------------------ 时间工具

def normalize_time(time_str):
    """把 '8:5'/'08:30' 等规范成 'HH:MM'；不合法返回 ''。"""
    s = str(time_str or "").strip()
    parts = s.split(":")
    if len(parts) != 2:
        return ""
    try:
        h, m = int(parts[0]), int(parts[1])
    except ValueError:
        return ""
    if 0 <= h <= 23 and 0 <= m <= 59:
        return f"{h:02d}:{m:02d}"
    return ""


def new_task(name, config_path, time_str, push=True, enabled=True):
    """兼容旧接口：构造一条任务记录（不落盘，落盘用 persist_task）。"""
    return {
        "name": str(name).strip(),
        "config_path": config_path,
        "_path": config_path,
        "mode": "daily",
        "interval": dict(DEFAULT_INTERVAL),
        "time": normalize_time(time_str),
        "times": normalize_times(time_str),
        "push": bool(push),
        "enabled": bool(enabled),
        "max_runtime_sec": DEFAULT_TASK_SCHEDULE["max_runtime_sec"],
        "last_run": "",
        "last_status": "",
        "last_error": "",
    }


def task_config_path(name):
    """任务名 → 配置文件路径。"""
    return task_store.task_path(name)


def _slot_today(now, t):
    """'HH:MM' → 今天的这一时刻（非法返回 None）。"""
    s = normalize_time(t)
    if not s:
        return None
    return now.replace(hour=int(s[:2]), minute=int(s[3:]),
                       second=0, microsecond=0)


def _due_at(task, now):
    """今天最近一个「已经到点」的执行时刻；一个都没到/时间不合法返回 None。

    多时间点的关键就在这儿：取今天 <= now 的最后一个时间点。
    last_run 是单个字段，只要它早于这个时间点就该再跑一次 ——
    08:30 跑过之后 last_run=08:30:x，17:25 时下一个时间点还是 08:30，
    判定「不再跑」；17:30 一到，时间点变成 17:30，又比 last_run 新，于是再跑。
    """
    best = None
    for t in task_times(task):
        slot = _slot_today(now, t)
        if slot is not None and slot <= now and (best is None or slot > best):
            best = slot
    return best


def _last_before(task, when):
    """上次运行是否早于 when（没跑过/格式坏了都算「该跑」）。"""
    last = task.get("last_run") or ""
    if not last:
        return True
    try:
        return datetime.strptime(last, TIME_FMT) < when
    except ValueError:
        return True


def _slots(iv):
    """时间段 → (开始分钟数, 结束分钟数, 间隔分钟)；不合法返回 None。"""
    iv = norm_interval(iv)
    start = iv["start"]
    end = iv["end"]
    sh, sm = int(start[:2]), int(start[3:])
    eh, em = int(end[:2]), int(end[3:])
    start_m, end_m = sh * 60 + sm, eh * 60 + em
    if end_m <= start_m:
        return None
    return start_m, end_m, int(iv["every_min"])


def latest_slot(now, iv):
    """窗口内「<= now 的最近一个时间点」；现在还没到窗口返回 None。

    过了窗口结束时间也返回最后一个时间点 —— 这样程序当时没开着的话，
    启动后会补跑一次（和 daily 模式的补跑一致）。
    """
    got = _slots(iv)
    if got is None:
        return None
    start_m, end_m, every = got
    now_m = now.hour * 60 + now.minute
    if now_m < start_m:
        return None
    if now_m >= end_m:
        slot_m = start_m + ((end_m - start_m) // every) * every
    else:
        slot_m = start_m + ((now_m - start_m) // every) * every
    return now.replace(hour=slot_m // 60, minute=slot_m % 60,
                       second=0, microsecond=0)


def is_due(task, now=None):
    """是否到点该跑（该时间点之后还没跑过才算，含补跑）。"""
    if not task.get("enabled"):
        return False
    now = now or datetime.now()
    if norm_mode(task.get("mode")) == "interval":
        slot = latest_slot(now, task.get("interval") or {})
        if slot is None:
            return False
        return _last_before(task, slot)
    due = _due_at(task, now)
    if due is None:
        return False
    return _last_before(task, due)


def next_run_dt(task, now=None):
    """下次运行时刻（不管启停，用于展示）。"""
    now = now or datetime.now()
    if norm_mode(task.get("mode")) == "interval":
        got = _slots(task.get("interval") or {})
        if got is None:
            return None
        start_m, end_m, every = got
        now_m = now.hour * 60 + now.minute
        if now_m < start_m:
            slot_m = start_m
        else:
            slot_m = start_m + ((now_m - start_m) // every + 1) * every
            if slot_m > end_m:
                nxt = now + timedelta(days=1)
                return nxt.replace(hour=start_m // 60, minute=start_m % 60,
                                   second=0, microsecond=0)
        return now.replace(hour=slot_m // 60, minute=slot_m % 60,
                           second=0, microsecond=0)
    times = task_times(task)
    if not times:
        return None
    for t in times:                       # 今天还没到的第一个时间点
        slot = _slot_today(now, t)
        if slot is not None and slot > now:
            return slot
    # 今天的都过去了 → 明天最早那个
    return _slot_today(now + timedelta(days=1), times[0])


def next_run_text(task, now=None):
    """界面展示用：'今天 08:30' / '明天 08:30' / '—'。"""
    if not task.get("enabled"):
        return "已停用"
    due = next_run_dt(task, now)
    if due is None:
        return "时间不合法"
    now = now or datetime.now()
    if due.date() == now.date():
        return f"今天 {due.strftime('%H:%M')}"
    if due.date() == (now + timedelta(days=1)).date():
        return f"明天 {due.strftime('%H:%M')}"
    return due.strftime("%m-%d %H:%M")


def mode_text(task):
    """界面展示用：'每日 08:30' / '每日 08:30 / 17:30' / '08:00-18:00 每30分'。"""
    if norm_mode(task.get("mode")) == "interval":
        iv = norm_interval(task.get("interval"))
        return f"{iv['start']}-{iv['end']} 每{iv['every_min']}分"
    times = task_times(task)
    if not times:
        return "时间不合法"
    if len(times) == 1:
        return f"每日 {times[0]}"
    if len(times) <= 3:
        return "每日 " + " / ".join(times)
    return f"每日 {times[0]} 等 {len(times)} 个"


def last_run_text(task):
    """界面展示用：'10-26 08:30 ✓'。"""
    last = task.get("last_run") or ""
    status = task.get("last_status") or ""
    if not last:
        return "从未运行"
    try:
        dt = datetime.strptime(last, TIME_FMT)
    except ValueError:
        return last
    mark = {"ok": "✓", "failed": "✗", "timeout": "⏱超时",
            "skipped": "⏭跳过", "running": "…运行中"}.get(status, status)
    return f"{dt.strftime('%m-%d %H:%M')} {mark}"


def mark_started(task, now=None):
    now = now or datetime.now()
    task["last_run"] = now.strftime(TIME_FMT)
    task["last_status"] = "running"
    task["last_error"] = ""


def mark_finished(task, status, error="", now=None):
    now = now or datetime.now()
    if not task.get("last_run"):
        task["last_run"] = now.strftime(TIME_FMT)
    task["last_status"] = status
    task["last_error"] = (error or "")[:500]


def due_tasks(schedule, now=None):
    """当前到点待跑的任务列表（排序按任务名）。"""
    now = now or datetime.now()
    return [t for t in schedule.get("tasks", []) if is_due(t, now)]
