# -*- coding: utf-8 -*-
"""执行结果通知 —— 纯逻辑 + 网络，不依赖 PyQt。

为什么单独一个模块：
  · 界面进程（main.py）用它拼通知文本、发结果企微、把失败日志落盘；
  · 定时子进程（run_once.py）也用它发结果企微，子进程里不能 import PyQt。

任务文件里的 notify 段（全部默认值见 defaults.DEFAULT_NOTIFY）：
  {
    "tray":           {"enabled", "on_ok", "on_failed", "on_skipped",
                       "close_to_tray", "duration_ms"},
    "failure_window": {"enabled", "write_log"},
    "wecom":          {"enabled", "key", "on_ok", "on_failed", "on_skipped",
                       "title", "text"}
  }

模板占位符：{title} {task} {status} {mark} {time} {duration}
            {rows} {images} {output} {error} {detail}
写错占位符不会崩（原样保留）。
"""

import os
from datetime import datetime

import app_paths
from defaults import DEFAULT_NOTIFY, DEFAULT_NOTIFY_TEXT
from wecom_push import WecomRobot, WecomError

BASE_DIR = app_paths.base_dir()
LOGS_DIR = os.path.join(BASE_DIR, "logs")

STATUS_CN = {"ok": "成功", "failed": "失败", "timeout": "超时强制结束",
             "skipped": "跳过", "running": "运行中"}
STATUS_MARK = {"ok": "✅", "failed": "❌", "timeout": "⏱", "skipped": "⏭",
               "running": "…"}
# 状态 → 配置里的开关名（timeout 归到「失败」一起通知）
STATUS_KEY = {"ok": "on_ok", "failed": "on_failed", "timeout": "on_failed",
              "skipped": "on_skipped", "running": "on_failed"}


# ------------------------------------------------------------------ 配置

def norm(cfg):
    """补齐 notify 段默认值（旧任务文件没有这一段也不会报错）。"""
    src = cfg if isinstance(cfg, dict) else {}
    out = {}
    for group, dflt in DEFAULT_NOTIFY.items():
        sub = {}
        val = src.get(group)
        if isinstance(val, dict):
            sub.update(val)
        for k, v in dflt.items():
            sub.setdefault(k, v)
        out[group] = sub
    return out


def enabled_for(sub, status):
    """这个状态要不要通知（按 on_ok / on_failed / on_skipped）。"""
    if not isinstance(sub, dict) or not sub.get("enabled"):
        return False
    return bool(sub.get(STATUS_KEY.get(status or "", "on_failed"), True))


# ------------------------------------------------------------------ 文本

class _Safe(dict):
    """模板里的未知占位符原样保留，不抛 KeyError。"""

    def __missing__(self, key):
        return "{" + key + "}"


def fmt_duration(sec):
    """秒 → '45秒' / '3分12秒' / '1小时02分'。"""
    try:
        sec = max(0, int(float(sec or 0)))
    except (TypeError, ValueError):
        return "—"
    if sec < 60:
        return f"{sec}秒"
    m, s = divmod(sec, 60)
    if m < 60:
        return f"{m}分{s:02d}秒"
    h, m = divmod(m, 60)
    return f"{h}小时{m:02d}分"


def first_line(text, limit=300):
    """错误往往是一整段 traceback：取最后一行（异常本身）当摘要。"""
    lines = [x.strip() for x in str(text or "").splitlines() if x.strip()]
    if not lines:
        return ""
    return lines[-1][:limit]


def count_of(value):
    """行数/截图数：允许传列表，也允许直接传数字。"""
    if isinstance(value, (list, tuple, set)):
        return len(value)
    return value


def build_detail(ncfg, info):
    """正文里的「结果/文件/原因」几行。"""
    st = info.get("status") or ""
    parts = []
    rows = count_of(info.get("rows"))
    imgs = count_of(info.get("images"))
    if st == "ok" and rows is not None:
        s = f"结果：{rows} 行"
        if imgs is not None:
            s += f" / {imgs} 张截图"
        parts.append(s)
    if st == "ok" and info.get("output"):
        parts.append(f"文件：{os.path.basename(str(info['output']))}")
    err = first_line(info.get("error"))
    if err:
        parts.append(f"原因：{err}")
    if not parts:
        parts.append(str(info.get("detail") or "—"))
    return "\n".join(parts)


def build_text(notify_cfg, info):
    """按模板生成通知正文（企业微信 / 托盘气泡共用）。"""
    n = norm(notify_cfg)
    w = n["wecom"]
    st = info.get("status") or ""
    data = {
        "title": (w.get("title") or "装机清零通报").strip(),
        "task": info.get("task") or "当前任务",
        "status": STATUS_CN.get(st, st or "未知"),
        "mark": STATUS_MARK.get(st, "•"),
        "time": info.get("time") or datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "duration": fmt_duration(info.get("duration")),
        "rows": "" if info.get("rows") is None else count_of(info.get("rows")),
        "images": "" if info.get("images") is None else count_of(info.get("images")),
        "output": info.get("output") or "",
        "error": first_line(info.get("error")),
        "detail": build_detail(n, info),
    }
    tpl = w.get("text") or DEFAULT_NOTIFY_TEXT
    try:
        return tpl.format_map(_Safe(data)).strip()
    except Exception:
        return DEFAULT_NOTIFY_TEXT.format_map(_Safe(data)).strip()


def one_line(text, limit=200):
    """多行文本压成一行（托盘气泡只显示一行）。"""
    s = " · ".join(x.strip() for x in str(text or "").splitlines() if x.strip())
    return s if len(s) <= limit else s[: limit - 1] + "…"


# ------------------------------------------------------------------ 发送

def send_result(notify_cfg, info, log=print):
    """发结果通知到「独立的企业微信机器人」。

    返回 (state, detail)：
      state = "sent" 已发送 / "off" 没启用或没配 key /
              "skip" 这个结果不通知 / "error" 发送失败
    发送失败只回报，不抛异常——通知不应该把任务本身的成功变成失败。
    """
    n = norm(notify_cfg)
    w = n["wecom"]
    if not w.get("enabled"):
        return "off", "未启用结果通知"
    key = str(w.get("key") or "").strip()
    if not key:
        return "off", "未填写结果通知机器人 key"
    status = info.get("status")
    if not enabled_for(w, status):
        return "skip", f"该结果（{STATUS_CN.get(status, status)}）按设置不通知"
    text = build_text(n, info)
    try:
        WecomRobot(key, log=log).send_text(text)
        return "sent", text
    except WecomError as e:
        return "error", str(e)
    except Exception as e:
        return "error", f"{type(e).__name__}: {e}"


# ------------------------------------------------------------------ 失败日志

def safe_name(name):
    s = "".join(c for c in str(name or "") if c not in r'<>:"/\|?*').strip().strip(".")
    return s or "任务"


def log_path(task_name, status="failed", when=None):
    os.makedirs(LOGS_DIR, exist_ok=True)
    ts = (when or datetime.now()).strftime("%Y%m%d-%H%M%S")
    return os.path.join(LOGS_DIR, f"{safe_name(task_name)}_{ts}_{status or 'failed'}.log")


def write_log(task_name, status, error, lines, extra=None, path=None):
    """把本次运行的完整日志写成一个文件，返回路径。

    失败常驻通知点 ✕ 关闭时调用，方便事后把日志发给别人排查。
    """
    path = path or log_path(task_name, status)
    head = [f"任务：{task_name}",
            f"结果：{STATUS_CN.get(status, status or '未知')}",
            f"时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"]
    for k, v in (extra or {}).items():
        head.append(f"{k}：{v}")
    if error:
        head.append("")
        head.append("=== 错误 ===")
        head.extend(str(error).splitlines())
    body = list(lines or [])
    try:
        os.makedirs(os.path.dirname(path) or LOGS_DIR, exist_ok=True)
        with open(path, "w", encoding="utf-8", errors="replace") as f:
            f.write("\n".join(head))
            f.write("\n\n=== 运行日志 ===\n")
            f.write("\n".join(body))
            f.write("\n")
    except Exception:
        return ""
    return path
