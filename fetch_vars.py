# -*- coding: utf-8 -*-
"""请求参数里的「时间 / 日期占位符」（纯逻辑，不碰界面，好测）。

报表接口几乎都要时间范围（本月、上月、今天几点），手写每天改太累也容易忘。
所以配置里写占位符，跑的时候自动换成真值：

    {"reportid": "123",
     "beginTime": "{{本月首日}} 00:00:00",
     "endTime":   "{{本月末日}} 23:59:59",
     "updateTime": "{{现在}}"}

常用写法（{{...}} 里是名字，冒号后面是 strftime 格式，可以省略）：

    {{今日}}            → 2026-10-31                今天
    {{本月}}            → 2026-10                    当月
    {{本月首日}}        → 2026-10-01
    {{本月末日}}        → 2026-10-31
    {{上月}}            → 2026-09
    {{上月首日}} / {{上月末日}}
    {{去年本月}}        → 2025-10
    {{昨日}} / {{明日}}
    {{现在}}            → 2026-10-31 10:52:03        现在，精确到秒
    {{现在:%H:%M}}      → 10:52                      换个格式
    {{今日-7}}          → 2026-10-24                 偏移 N 天 / 周
    {{本月+1月}}        → 2026-11                    按月偏移
    {{时间戳}}          → 1772614323                 10 位秒
    {{时间戳ms}}        → 1772614323000              13 位毫秒

不是占位符的文本原样返回；**不认识的占位符原样留着**（不替换成空串）——
跑错了能一眼在日志里看出来，比对错参数更好排查。

「固定某个时间」不用占位符：直接写死 2026-01-01 就行。

EOMS 那种「区间 + 粒度」的写法（2025-09-01 00:00~~2026-10-29 00:00@@ @//minute/）
别整段手改，用 eoms_retime() 或界面上的「EOMS 区间」下拉项：它只换结束时间，
~~ 和 @@ @//minute/ 原样留着。手动写的话是这样：

    "2025-09-01 00:00~~{{现在:%Y-%m-%d %H:%M}}@@ @//minute/"
"""

import calendar
import re
from datetime import datetime, timedelta

_FMT_NOW = "%Y-%m-%d %H:%M:%S"
_TOKEN = re.compile(r"\{\{\s*([^{}:\s]+?)\s*(?::([^{}]*))?\s*\}\}")

_BASE = ("今日", "今天", "昨日", "昨天", "明日", "明天", "本月", "上月",
         "今年", "去年本月", "本月首日", "本月初", "本月末日", "本月末",
         "上月首日", "上月初", "上月末日", "上月末")
_OFFSETABLE = ("今日", "今天", "昨日", "昨天", "明日", "明天", "本月", "上月",
               "今年", "去年本月")
_OFFSET_RE = re.compile(r"^(%s)\s*([+-]\d+)\s*(年|月|天|日|周)?$"
                        % "|".join(_OFFSETABLE))
# 「首日/末日」可以跟在偏移后面：本月+1月首日、上月-1月末日
_TAIL = re.compile(r"^(.+?)(首日|初|末日|末)$")

# 界面上「时间」下拉的预设（标签, 表达式）。表达式照样走 expand，能算成真值。
PRESETS = (
    ("今天", "{{今日}}"),
    ("昨天", "{{昨日}}"),
    ("本月第一天", "{{本月首日}}"),
    ("本月最后一天", "{{本月末日}}"),
    ("本月第一天 00:00:00", "{{本月首日}} 00:00:00"),
    ("本月最后一天 23:59:59", "{{本月末日}} 23:59:59"),
    ("上月第一天", "{{上月首日}}"),
    ("上月最后一天", "{{上月末日}}"),
    ("上月第一天 00:00:00", "{{上月首日}} 00:00:00"),
    ("上月最后一天 23:59:59", "{{上月末日}} 23:59:59"),
    ("下月第一天", "{{本月+1月首日}}"),
    ("下月最后一天", "{{本月+1月末日}}"),
    ("今天 00:00:00", "{{今日}} 00:00:00"),
    ("今天 23:59:59", "{{今日}} 23:59:59"),
    ("自动月区间·起点", "{{区间起}}"),
    ("自动月区间·结尾", "{{区间止}}"),
    # EOMS 后缀带 @@@MINUTE 的报表要「到分」，带秒会被拒（2026-11-02）
    ("自动月区间·起点（到分）", "{{区间起:%Y-%m-%d %H:%M}}"),
    ("自动月区间·结尾（到分）", "{{区间止:%Y-%m-%d %H:%M}}"),
    ("7 天前", "{{今日-7}}"),
    ("30 天前", "{{今日-30}}"),
    ("今年", "{{今年}}"),
    ("现在（到秒）", "{{现在}}"),
    ("现在（纯数字）", "{{现在:%Y%m%d%H%M%S}}"),
)

# 「自定义时间」对话框里的日期基准（只到"哪一天"，时分秒另外选）
DATE_BASES = (
    ("今天", "{{今日}}"),
    ("昨天", "{{昨日}}"),
    ("明天", "{{明日}}"),
    ("本月第一天", "{{本月首日}}"),
    ("本月最后一天", "{{本月末日}}"),
    ("上月第一天", "{{上月首日}}"),
    ("上月最后一天", "{{上月末日}}"),
    ("下月第一天", "{{本月+1月首日}}"),
    ("下月最后一天", "{{本月+1月末日}}"),
    ("7 天前", "{{今日-7}}"),
    ("30 天前", "{{今日-30}}"),
)


# ------------------------------------------- EOMS 的「区间 + 粒度」写法
# EOMS 报表接口的时间参数不是普通 datetime，而是这种串：
#
#     2025-09-01 00:00~~2026-10-29 00:00@@ @//minute/
#     └─── 开始 ───┘  ┘└─── 结束 ───┘ └─ 后缀：~~ 分隔、@@ 后面是统计粒度
#
# 这一串不能整段换成一个 {{今日}}：~~ / @@ / @//minute/ 是接口的语法，
# 丢了就变成「一个普通时间」，接口直接报参数错（或者默默按别的范围查）。
# 所以拆成三段，只换「开始」或「结束」，符号和粒度一个字都不动。
_EOMS = re.compile(r"^\s*(?P<a>[^~]*)~~(?P<b>[^@~]*)(?P<tail>@@.*)?$", re.S)


def eoms_split(value):
    """「A~~B@@ 后缀」→ {'start','end','tail'}；不是这个形状返回 None。

    没有 @@ 后缀的「A~~B」也认（tail 为空串）—— 有的报表就只写两头。
    tail 是带 @@ 的原文（含后面那段 '@//minute/'），原样拼回去。
    """
    if not isinstance(value, str):
        return None
    m = _EOMS.match(value)
    if not m:
        return None
    return {"start": m.group("a").strip(), "end": m.group("b").strip(),
            "tail": m.group("tail") or ""}


def hms_of(text):
    """从写死的时间串里取「 00:00」/「 00:00:00」这段（含前导空格）。

    换占位符时要把它带上，否则 2026-10-01 00:00:00 会变成一个不带时间的日期，
    接口要 datetime 的当场报错。
    """
    m = re.search(r"(\s+\d{1,2}:\d{2}(?::\d{2})?)\s*$", str(text or ""))
    return m.group(1) if m else ""


def time_fmt(text):
    """按原值的精度出格式：原来到分就只到分，多带秒接口会挑。"""
    s = str(text or "")
    if re.search(r"\d{1,2}:\d{2}:\d{2}", s):
        return "%Y-%m-%d %H:%M:%S"
    if re.search(r"\d{1,2}:\d{2}", s):
        return "%Y-%m-%d %H:%M"
    return "%Y-%m-%d"


def eoms_retime(value, mode="now"):
    """EOMS 区间串 → 占位符版本；结构、后缀、精度全不动。

        eoms_retime("2025-09-01 00:00~~2026-10-29 00:00@@ @//minute/")
        → "2025-09-01 00:00~~{{现在:%Y-%m-%d %H:%M}}@@ @//minute/"

        mode="month" → 开始也换掉：{{本月首日}} 00:00~~{{现在:…}}@@ …
        mode="today" / "yesterday" 同理

    已经是占位符的那一段不覆盖（用户手改过的优先）。
    """
    p = eoms_split(value)
    if not p:
        return value
    start = p["start"]
    base = {"month": "{{本月首日}}", "today": "{{今日}}",
            "yesterday": "{{昨日}}"}.get(str(mode or ""))
    if base and "{{" not in start:
        start = base + hms_of(start)
    if "{{" in p["end"]:
        end = p["end"]
    else:
        end = "{{现在:%s}}" % time_fmt(p["end"] or p["start"])
    return "%s~~%s%s" % (start, end, p["tail"])


def _add_months(base, n):
    """月份加减：2026-01-31 + 1 月 → 2026-02-28（超出的日子取当月最后一天）。"""
    m = base.month - 1 + n
    y = base.year + m // 12
    m = m % 12 + 1
    return base.replace(year=y, month=m,
                        day=min(base.day, calendar.monthrange(y, m)[1]))


def _month_end(d):
    return d.replace(day=calendar.monthrange(d.year, d.month)[1])


def resolve(name, now=None, fmt=None, month_prev=False, today_prev=False,
            rollover_day=1):
    """单个占位符名 → 字符串；不认识返回 None。

    两个「月初」开关（都是抓取项级配置，各表互不影响）：
      · month_prev=True 且今天在 rollover_day 号前（含）→
        「本月首日/本月末日/本月」按上月算；
      · today_prev=True 且同样条件下 → 「今日/今天」按上月最后一天算
        （月初跑「今日数据」其实是空表，想看的是昨天=上月最后一天）。
    rollover_day：上月口径用到每月几号（含），1 = 只有 1 号（老行为），
    填 5 = 1~5 号都按上月算（月头几天补报表用）。
    """
    now = now or datetime.now()
    try:
        rd = max(1, int(rollover_day or 1))
    except (TypeError, ValueError):
        rd = 1
    n = str(name or "").strip()
    # 「月底/月末」=「本月末日」的别名（用户手写时别让占位符原样发出去）
    if n in ("月底", "月末"):
        n = "本月末日"
    in_rollover = now.day <= rd
    # 「自动月区间」：只看「上月口径截止」，上面两个勾选框不用勾 ——
    #   {{区间起}}：截止期内 = 上月首日 00:00:00；之后 = 本月首日 00:00:00
    #   {{区间止}}：截止期内 = 上月末日 23:59:59；之后 = 今日 00:00:00
    # 一对占位符就把「月初补上月 / 平时跑当月」的区间全包了。
    if n in ("区间起", "区间止"):
        f = fmt or "%Y-%m-%d %H:%M:%S"
        if in_rollover:
            prev = _add_months(now, -1)
            if n == "区间起":
                d = prev.replace(day=1)
                t = (0, 0, 0)
            else:
                d = _month_end(prev)
                t = (23, 59, 59)
        else:
            d = now.replace(day=1) if n == "区间起" else now
            t = (0, 0, 0)
        return d.replace(hour=t[0], minute=t[1], second=t[2],
                         microsecond=0).strftime(f)
    if today_prev and in_rollover and n in ("今日", "今天"):
        n = "上月末日"
    if month_prev and in_rollover and n in ("本月", "本月首日", "本月初",
                                            "本月末日", "本月末"):
        n = "上月" + n[2:]
    if n == "时间戳":
        return str(int(now.timestamp()))
    if n == "时间戳ms":
        return str(int(now.timestamp() * 1000))
    if n in ("现在", "此刻"):
        return now.strftime(fmt or _FMT_NOW)

    # 「…首日 / …末日」可以叠加在偏移写法后面，先剥出来：
    #   本月+1月首日 → 下个月 1 号；上月-1月末日 → 上上个月最后一天
    tail = None
    mt = _TAIL.match(n)
    if mt:
        cand, t = mt.group(1).strip(), mt.group(2)
        # 只有剥完还能认出来才当真（否则「今天」之类的会误伤）
        if cand in _BASE or _OFFSET_RE.match(cand):
            n, tail = cand, t

    step, unit = 0, None
    m = _OFFSET_RE.match(n)
    if m:
        base, step, unit = m.group(1), int(m.group(2)), m.group(3) or "天"
    else:
        base = n
    if base not in _BASE:
        return None
    if unit == "周":
        step, unit = step * 7, "天"
    elif unit in ("年",):
        step, unit = step * 12, "月"

    # 先按名字定位到那"一个月"
    if base in ("昨日", "昨天"):
        ref = now - timedelta(days=1)
    elif base in ("明日", "明天"):
        ref = now + timedelta(days=1)
    elif base in ("上月", "上月首日", "上月初", "上月末日", "上月末"):
        ref = _add_months(now, -1)
    elif base in ("去年本月",):
        ref = _add_months(now, -12)
    else:
        ref = now

    # 再按偏移平移（日粒度按天，月粒度按整月）
    if step:
        ref = _add_months(ref, step) if unit == "月" else ref + timedelta(days=step)

    # 尾缀优先：带了首日/末日就取那个月的边几天，跟 base 是「本月」还是「上月」无关
    if tail in ("首日", "初"):
        return ref.replace(day=1).strftime(fmt or "%Y-%m-%d")
    if tail in ("末日", "末"):
        return _month_end(ref).strftime(fmt or "%Y-%m-%d")

    # 老写法（_BASE 里那些自带首日/末日的名字），剥尾缀没命中时按下面的分支走
    if base in ("今日", "今天", "昨日", "昨天", "明日", "明天"):
        return ref.strftime(fmt or "%Y-%m-%d")
    if base == "今年":
        return ref.strftime(fmt or "%Y")
    if base in ("本月", "上月", "去年本月"):
        return ref.strftime(fmt or "%Y-%m")
    if base in ("本月首日", "本月初", "上月首日", "上月初"):
        return ref.replace(day=1).strftime(fmt or "%Y-%m-%d")
    if base in ("本月末日", "本月末", "上月末日", "上月末"):
        return _month_end(ref).strftime(fmt or "%Y-%m-%d")
    return None


def with_time(expr, hh=0, mm=0, ss=0):
    """把「哪一天」的表达式和几点几分拼起来：{{本月首日}} + 08:30 → 08:30:00。

    界面上「自定义时间」那个对话框用它，这样「几点到几点」只是改两个数字，
    不用记 {{}} 的写法。
    """
    return "%s %02d:%02d:%02d" % (str(expr or "").strip(),
                                  int(hh), int(mm), int(ss))


def expand(text, now=None, month_prev=False, today_prev=False,
           rollover_day=1):
    """替换字符串里的所有占位符；非字符串原样返回；不认识的原样保留。"""
    if not isinstance(text, str):
        return text
    now = now or datetime.now()

    def rep(m):
        got = resolve(m.group(1), now, (m.group(2) or "").strip() or None,
                      month_prev=month_prev, today_prev=today_prev,
                      rollover_day=rollover_day)
        return m.group(0) if got is None else got

    return _TOKEN.sub(rep, text)


def render(obj, now=None, month_prev=False, today_prev=False,
           rollover_day=1):
    """递归替换：dict / list / str 都照顾到，其它类型原样返回。"""
    now = now or datetime.now()
    if isinstance(obj, str):
        return expand(obj, now, month_prev=month_prev, today_prev=today_prev,
                      rollover_day=rollover_day)
    if isinstance(obj, dict):
        return {k: render(v, now, month_prev=month_prev,
                          today_prev=today_prev, rollover_day=rollover_day)
                for k, v in obj.items()}
    if isinstance(obj, list):
        return [render(v, now, month_prev=month_prev, today_prev=today_prev,
                       rollover_day=rollover_day)
                for v in obj]
    return obj


def describe(obj, now=None):
    """给日志用的预览：替换前后差在哪，出问题好排查。"""
    now = now or datetime.now()
    if isinstance(obj, str):
        after = expand(obj, now)
        return f"{obj} → {after}" if after != obj else obj
    if isinstance(obj, dict):
        return {k: describe(v, now) for k, v in obj.items()}
    if isinstance(obj, list):
        return [describe(v, now) for v in obj]
    return obj
