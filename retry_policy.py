# -*- coding: utf-8 -*-
"""任务失败自动重试 —— 策略与判断（纯逻辑，不依赖 PyQt / openpyxl）。

这里的重试是**任务级**：整个任务（抓取 → 生成 → 推送）再跑一遍。
单表翻页的失败重试在 fetch_json 里已经有了（每页 3 次、跳过坏页），
两者不冲突：翻页重试救「某一页抖了一下」，任务级重试救「整跑没跑成」。

配置写在任务文件的 ``schedule.retry``：
    {"times": 3, "gap_sec": 60}     # 失败后最多再跑 3 次，每次隔 60 秒

为什么有的错误不重试：模板/文件夹路径不见了、配置缺项，重试一百次也是
同样的错，只会让用户多等几分钟才看到那句真正有用的报错。
"""

DEFAULT_RETRY = {"times": 3, "gap_sec": 60}

MAX_TIMES = 10          # 界面/配置的上限，防止填 999 把机器挂住
MIN_GAP, MAX_GAP = 10, 3600

# 明确「重试也没用」的：路径 / 配置 / 密码 / 数据本身不对
# 这些错再跑一百次也是同样结果，只会让人多等几分钟才看到真正的原因。
NO_RETRY_HINTS = (
    "配置文件不存在",
    "配置文件读取失败",
    "文件夹不存在",
    "文件不存在",
    "配置缺少",
    "请先选择",
    "请先配置",
    "未配置",
    "找不到任务配置文件",
    "源表由抓取生成，跳过",
    "密码",
    "解压",
    "损坏",
    "不是有效",
    "没有可处理",
    "没找到数据行",
    "缺少必填",
    "未选择",
)

# 明确「值得再试一次」的：网络/接口/文件占用类
RETRY_HINTS = (
    "抓取失败",
    "接口",
    "请求",
    "超时",
    "timeout",
    "timed out",
    "连接",
    "网络",
    "502", "503", "504", "500",
    "WinError",
    "占用",
    "拒绝",
    "繁忙",
    "暂时",
    "稍后重试",
    "Permission",
    "Excel",           # 被 Excel 占着打不开（用户关掉后重试常能过）
    "WPS",
)


def _int(v, default, low, high):
    try:
        n = int(float(str(v).strip()))
    except Exception:
        return default
    return max(low, min(high, n))


def norm_retry(raw):
    """任意形状的输入 → ``{"times": int, "gap_sec": int}``（永远合法）。"""
    if not isinstance(raw, dict):
        # 兼容写成数字：retry: 3
        if raw not in (None, "", False):
            return {"times": _int(raw, DEFAULT_RETRY["times"], 0, MAX_TIMES),
                    "gap_sec": DEFAULT_RETRY["gap_sec"]}
        return dict(DEFAULT_RETRY)
    times = _int(raw.get("times"), DEFAULT_RETRY["times"], 0, MAX_TIMES)
    gap = _int(raw.get("gap_sec"), DEFAULT_RETRY["gap_sec"], MIN_GAP, MAX_GAP)
    # 界面上是按分钟填的，这里也认 minutes
    if "minutes" in raw and "gap_sec" not in raw:
        gap = _int(raw.get("minutes"), 1, 1, 60) * 60
        gap = max(MIN_GAP, min(MAX_GAP, gap))
    return {"times": times, "gap_sec": gap}


def plan(cfg):
    """从任务配置里取重试策略 → ``{"times": n, "gap_sec": s}``。"""
    sched = (cfg or {}).get("schedule") or {}
    if not isinstance(sched, dict):
        return dict(DEFAULT_RETRY)
    return norm_retry(sched.get("retry"))


def err_text(err):
    """异常或字符串 → 一行能读的摘要（用于日志和判断）。"""
    if isinstance(err, BaseException):
        s = str(err) or err.__class__.__name__
    else:
        s = str(err or "")
    lines = [x.strip() for x in s.splitlines() if x.strip()]
    return (lines[0] if lines else "")[:300]


def is_retryable(err):
    """这个失败值不值得再跑一遍？

    判断顺序：先看「路径/配置」这类明确不重试的，再看网络/接口这类明确
    要重试的，都不是就默认重试（用户要的就是「失败了自动再来一次」）。
    """
    s = err_text(err)
    if not s:
        return True
    low = s.lower()
    for h in NO_RETRY_HINTS:
        if h.lower() in low:
            return False
    for h in RETRY_HINTS:
        if h.lower() in low:
            return True
    return True


def describe(pol):
    """一句人话，日志/界面上用。"""
    pol = norm_retry(pol)
    if pol["times"] <= 0:
        return "失败不自动重试"
    gap = pol["gap_sec"]
    gap_txt = f"{gap} 秒" if gap < 60 else (
        f"{gap // 60} 分钟" if gap % 60 == 0 else f"{gap} 秒")
    return f"失败后最多自动重试 {pol['times']} 次，每次隔 {gap_txt}"


def wait(seconds, should_stop=None, on_tick=None):
    """可中断的等待：每 0.5 秒看一眼要不要停。

    返回 True = 等满了；False = 被要求停下。
    """
    end = 0.0
    left = max(0.0, float(seconds or 0))
    import time
    while left > 0:
        if should_stop is not None and should_stop():
            return False
        step = min(0.5, left)
        time.sleep(step)
        left -= step
        end += step
        if on_tick is not None:
            try:
                on_tick(int(end), int(seconds))
            except Exception:
                pass
    return True
