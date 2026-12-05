# -*- coding: utf-8 -*-
"""写入筛选：决定「成品表里的哪些行才写进明道云」。

和 ② 原始表预筛的区别（这是两件不同的事，别混）：

    ② 原始表预筛  apply_filters()      在**生成之前**筛源数据
                                       → 成品表也会少行
    写入筛选     本模块                在**上传之前**筛成品表的数据行
                                       → 成品表保持完整，只是没通过条件的行不写

配置位置：任务文件 config.mingdao.push_filter

    {
      "enabled": true,
      "logic": "and",                  # and=全部满足 / or=任一满足
      "conditions": [
        {"column": "区县",     "op": "eq",           "value": "长安区"},
        {"column": "处理状态", "op": "not_contains", "value": "已完成"},
        {"column": "工单编号", "op": "not_empty",    "value": ""}
      ]
    }

列名用的是**成品表表头**（也就是「明细上传」映射表左边那一列的写法），
不是明道云字段名 —— 因为筛选发生在读成品表的时候，那时还没到字段映射。

几条刻意做对的细节（以前踩过的坑）：
  · "-" 视同空值：网页导出的空值占位就是 "-"，不处理会出现「不包含已完成」
    把空行也留下来的问题；
  · 数值比较只在不丢前导零时才转数字：工单编号 0138 和 138 不能算相等；
  · Excel 里读出来的日期是 datetime(2026,1,5,0,0)，值写 "2026-01-05" 也要能对上；
  · 条件没填值 / 列名为空 → 这条条件直接跳过并记日志，不会把整表筛空。
"""

import re
from datetime import date, datetime, time as _time

# 空值占位（网页导出/Excel 里见到的都收进来）
_BLANK_TOKENS = {"", "-", "--", "—", "nan", "none", "null", "nat",
                 "#n/a", "n/a", "na"}

# 一个值里写多个候选时的分隔符（"长安区、雁塔区" / "A,B" / "A|B"）
_SEP_RE = re.compile(r"[，,、|;；]")


class FilterError(ValueError):
    """筛选配置本身有问题（未知条件、列名不存在等）。"""


# ------------------------------------------------------------------ 值归一化

def is_blank(v):
    """None / 空串 / '-' / nan 都算空。日期 0 点不算空。"""
    if v is None:
        return True
    if isinstance(v, float) and v != v:        # NaN
        return True
    if isinstance(v, (datetime, date, _time)):
        return False
    if isinstance(v, (int, float)):
        return False
    return str(v).strip().lower() in _BLANK_TOKENS


def cell_text(v):
    """单元格 → 便于比较的文本。

    日期去掉 00:00:00（Excel 读出来带时间，用户值里通常不写）；
    其它按 str 去空白。
    """
    if isinstance(v, datetime):
        if v.time() == _time(0, 0):
            return v.strftime("%Y-%m-%d")
        return v.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v == int(v) and abs(v) < 1e15:
        return str(int(v))                      # 3.0 → "3"
    return str(v).strip()


def as_number(v):
    """能当数字比就返回 float，否则 None。

    前导零（0138、007）一律**不转**：那多半是编号/鉴权码，
    转成数字后 0138 会和 138 判成相等，判重就错了。
    """
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return None if v != v else float(v)
    s = cell_text(v)
    if not s:
        return None
    if re.fullmatch(r"[+-]?\d+", s):
        core = s.lstrip("+-")
        if len(core) > 1 and core.startswith("0"):
            return None
        return float(s)
    if re.fullmatch(r"[+-]?\d*\.\d+", s):
        return float(s)
    if re.fullmatch(r"[+-]?\d{1,3}(,\d{3})+(\.\d+)?", s):
        return float(s.replace(",", ""))        # 千分位
    return None


_DATE_FORMATS = ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d",
                 "%Y/%m/%d %H:%M:%S", "%Y/%m/%d %H:%M", "%Y/%m/%d",
                 "%Y.%m.%d", "%Y%m%d", "%Y年%m月%d日")


def as_datetime(v):
    """解析成 (date, 是否带时间)；不是日期就返回 None。"""
    if isinstance(v, datetime):
        return v, v.time() != _time(0, 0)
    if isinstance(v, date):
        return datetime(v.year, v.month, v.day), False
    s = cell_text(v)
    if not s:
        return None
    for fmt in _DATE_FORMATS:
        try:
            dt = datetime.strptime(s, fmt)
        except ValueError:
            continue
        return dt, "%H" in fmt or ":" in s
    return None


def split_candidates(value):
    """值里写了多个候选（用 , 、 | ; 分隔）→ 拆成列表。"""
    raw = cell_text(value)
    if not raw:
        return []
    parts = [p.strip() for p in _SEP_RE.split(raw)]
    return [p for p in parts if p]


def split_keywords(value):
    """包含类条件的多个关键词（, 、 | ; 分隔）。

    用户的原话：「我选择不包含，我需要是这列不包含这几个字就算」——
    一列里要排除好几类（驳回、归档…）时，写成 ``驳回,归档`` 就该两个都排除。
    用引号包起来（``"驳回,归档"`` / ``“驳回,归档”``）则表示这是**一整串**，
    不再拆开（真想搜带逗号的原文时用）。
    """
    raw = cell_text(value)
    if not raw:
        return []
    quotes = "\"'“”‘’"
    if len(raw) >= 2 and raw[0] in quotes and raw[-1] in quotes:
        inner = raw[1:-1].strip()
        return [inner] if inner else []
    return [p for p in (x.strip() for x in _SEP_RE.split(raw)) if p]


# ------------------------------------------------------------------ 单个条件

def _eq(cell, want, ic=True):
    if is_blank(cell) or is_blank(want):
        return is_blank(cell) and is_blank(want)
    n1, n2 = as_number(cell), as_number(want)
    if n1 is not None and n2 is not None:
        return abs(n1 - n2) < 1e-9
    d1, d2 = as_datetime(cell), as_datetime(want)
    if d1 and d2:
        if not d1[1] or not d2[1]:
            return d1[0].date() == d2[0].date()
        return d1[0] == d2[0]
    a, b = cell_text(cell), cell_text(want)
    return a.casefold() == b.casefold() if ic else a == b


def _ne(cell, want, ic=True):
    return not _eq(cell, want, ic)


def _kw_in(cell_text_value, kw, ic=True):
    return (kw.casefold() in cell_text_value.casefold()) if ic \
        else (kw in cell_text_value)


def _contains(cell, want, ic=True):
    """包含：值里写了多个关键词时，**命中任一个**就算包含。"""
    if is_blank(want):
        return True                       # 没填 = 这条不约束
    if is_blank(cell):
        return False
    a = cell_text(cell)
    return any(_kw_in(a, k, ic) for k in split_keywords(want))


def _not_contains(cell, want, ic=True):
    """不包含：写了多个关键词时，**一个都不出现**才算不包含。

    注意是「全部排除」：不包含 驳回,归档 → 含「驳回」的、含「归档」的都筛掉。
    """
    if is_blank(want):
        return True
    if is_blank(cell):
        return True                       # 空行不算「包含」
    a = cell_text(cell)
    return not any(_kw_in(a, k, ic) for k in split_keywords(want))


def _starts_with(cell, want, ic=True):
    if is_blank(want):
        return True
    if is_blank(cell):
        return False
    a, b = cell_text(cell), cell_text(want)
    return a.casefold().startswith(b.casefold()) if ic else a.startswith(b)


def _ends_with(cell, want, ic=True):
    if is_blank(want):
        return True
    if is_blank(cell):
        return False
    a, b = cell_text(cell), cell_text(want)
    return a.casefold().endswith(b.casefold()) if ic else a.endswith(b)


def _in(cell, want, ic=True):
    cands = split_candidates(want)
    if not cands:
        return True
    return any(_eq(cell, c, ic) for c in cands)


def _not_in(cell, want, ic=True):
    cands = split_candidates(want)
    if not cands:
        return True
    return not any(_eq(cell, c, ic) for c in cands)


def _empty(cell, want=None, ic=True):
    return is_blank(cell)


def _not_empty(cell, want=None, ic=True):
    return not is_blank(cell)


def _cmp(op):
    """大于/小于这类：**只比数字或日期**。

    文本和数字硬比（"abc" > "2"）在 Python 里是成立的，但那不是用户的
    意思 —— 这种行直接判否，别让它悄悄把数据筛没了。
    """
    def fn(cell, want, ic=True):
        if is_blank(cell) or is_blank(want):
            return False
        a, b = as_number(cell), as_number(want)
        if a is None or b is None:
            da, db = as_datetime(cell), as_datetime(want)
            if da and db:
                a, b = (da[0].date(), db[0].date()) if (
                    not da[1] or not db[1]) else (da[0], db[0])
            else:
                return False            # 至少一边不是数字也不是日期 → 不比
        try:
            if op == "gt":
                return a > b
            if op == "gte":
                return a >= b
            if op == "lt":
                return a < b
            return a <= b
        except TypeError:
            return False
    return fn


# 操作符：key → (界面显示名, 实现, 是否需要填值)
OPS = {
    "eq": ("等于", _eq, True),
    "ne": ("不等于", _ne, True),
    # 说明文字保持短（日志里会拼成「列 条件 值」）。多个关键词的语义见
    # split_keywords 和界面上的提示：包含=命中任一，不包含=全部排除。
    "contains": ("包含", _contains, True),
    "not_contains": ("不包含", _not_contains, True),
    "in": ("属于之一", _in, True),
    "not_in": ("不属于任何一个", _not_in, True),
    "starts_with": ("以…开头", _starts_with, True),
    "ends_with": ("以…结尾", _ends_with, True),
    "empty": ("为空", _empty, False),
    "not_empty": ("不为空", _not_empty, False),
    "gt": ("大于", _cmp("gt"), True),
    "gte": ("大于等于", _cmp("gte"), True),
    "lt": ("小于", _cmp("lt"), True),
    "lte": ("小于等于", _cmp("lte"), True),
}

# 界面上常用的一批（按这个顺序显示）
OP_ORDER = ["eq", "ne", "contains", "not_contains", "in", "not_in",
            "empty", "not_empty", "starts_with", "ends_with",
            "gt", "gte", "lt", "lte"]


def op_label(op):
    return OPS.get(op, (op, None, True))[0]


def op_needs_value(op):
    meta = OPS.get(op)
    return True if meta is None else meta[2]


def match(cell, op, want, ignore_case=True):
    """单个条件是否命中。"""
    meta = OPS.get(str(op or "").strip().lower())
    if meta is None:
        raise FilterError(f"未知的筛选条件：{op}（可选：{', '.join(OP_ORDER)}）")
    return bool(meta[1](cell, want, ignore_case))


# ------------------------------------------------------------------ 配置整理

def _truthy(v):
    if isinstance(v, str):
        return v.strip().lower() not in ("", "0", "false", "no", "off", "否")
    return bool(v)


def is_enabled(cfg):
    """开关打开**且**至少有一条有效条件才算启用。"""
    if not cfg or not _truthy(cfg.get("enabled")):
        return False
    return bool(clean_conditions(cfg))


def clean_conditions(cfg):
    """规整成 [{column, op, value, ignore_case}]，跳过空行/无效行。"""
    out = []
    for raw in (cfg or {}).get("conditions") or []:
        if not isinstance(raw, dict):
            continue
        col = str(raw.get("column") or "").strip()
        op = str(raw.get("op") or "eq").strip().lower()
        if not col:
            continue
        if op not in OPS:
            continue
        # 多值分隔符：等于/不等于里写了 "A,B" 时按「属于/不属于」处理，
        # 否则用户得再去换个操作符，容易以为功能不好使
        if op in ("eq", "ne"):
            cands = split_candidates(raw.get("value"))
            if len(cands) > 1:
                op = "in" if op == "eq" else "not_in"
        out.append({
            "column": col,
            "op": op,
            "value": raw.get("value", ""),
            "ignore_case": raw.get("ignore_case", True) is not False,
        })
    return out


def logic_of(cfg):
    return "or" if str((cfg or {}).get("logic") or "and").strip().lower() == "or" \
        else "and"


def required_columns(cfg):
    """这些条件要用到成品表的哪些列（去重、保序）。"""
    cols = []
    for c in clean_conditions(cfg):
        if c["column"] not in cols:
            cols.append(c["column"])
    return cols


def validate(cfg, columns=None, log=None):
    """检查条件是否可用。返回问题列表（空 = 没问题）。

    按**原始配置**逐条查，而不是按 clean_conditions 之后的结果查 ——
    否则操作符写错的那条会被 clean 直接丢掉，用户看不到任何提示，
    却又不生效，最难查。
    """
    problems = []
    for i, raw in enumerate((cfg or {}).get("conditions") or [], 1):
        if not isinstance(raw, dict):
            problems.append(
                f"第 {i} 条：格式不对（每条应该是 "
                f"{{'column': 列名, 'op': 条件, 'value': 值}}）")
            continue
        col = str(raw.get("column") or "").strip()
        op = str(raw.get("op") or "eq").strip().lower()
        if not col:
            problems.append(f"第 {i} 条：没选列名")
            continue
        if columns is not None and col not in columns:
            problems.append(f"第 {i} 条：成品表里没有列 [{col}]")
        if op not in OPS:
            problems.append(f"第 {i} 条：不认识的条件 [{op}]")
        elif op_needs_value(op) and is_blank(raw.get("value")):
            problems.append(
                f"第 {i} 条：条件是「{op_label(op)}」，但没填要比较的值")
    if log:
        for p in problems:
            log(f"写入筛选配置有问题：{p}")
    return problems


def describe(cfg):
    """一句话描述当前条件，给界面/日志用。"""
    conds = clean_conditions(cfg)
    if not conds:
        return "未设置条件"
    joiner = " 或 " if logic_of(cfg) == "or" else " 且 "
    parts = []
    for c in conds:
        if op_needs_value(c["op"]):
            parts.append(f"{c['column']} {op_label(c['op'])} "
                         f"{cell_text(c['value'])}")
        else:
            parts.append(f"{c['column']} {op_label(c['op'])}")
    return joiner.join(parts)


def summary_text(cfg, empty_text="未设置条件（成品表全部行都会写入）",
                 idle_text="全部行都会写入"):
    """界面上的状态文案。

    empty_text / idle_text 让不同开关（② 原始表预筛 / 写入筛选）说自己的话：
    前者管的是源数据，后者管的是写入，措辞不能混。
    """
    conds = clean_conditions(cfg)
    if not conds:
        return empty_text
    if not is_enabled(cfg):
        return f"已配 {len(conds)} 个条件，但**没启用**（{idle_text}）"
    head = "任一满足" if logic_of(cfg) == "or" else "全部满足"
    return f"已启用（{head}，{len(conds)} 个条件）：{describe(cfg)}"


def from_legacy(cfg):
    """把老版 ② 的固定字段（日期列/区县/状态）转成通用条件。

    升级前 ② 只有「日期列 + 范围」「区县列 + 名单」「状态列 + 名单」三组，
    写死在配置里。老任务打开时自动转成等价的条件列表，用户不用重配，
    也能在新界面上继续加/改条件。
    """
    cfg = cfg or {}
    out = []
    date_col = str(cfg.get("date_column") or "").strip()
    start = str(cfg.get("start_date") or "").strip()
    end = str(cfg.get("end_date") or "").strip()
    if date_col:
        # 老代码的 end 是「含当天」（内部 +1 天比较），这里用 lte + 日期比较
        # 天然含当天，语义一致
        if start:
            out.append({"column": date_col, "op": "gte", "value": start})
        if end:
            out.append({"column": date_col, "op": "lte", "value": end})
    for col_key, val_key in (("county_column", "counties"),
                             ("status_column", "statuses")):
        col = str(cfg.get(col_key) or "").strip()
        vals = str(cfg.get(val_key) or "").strip()
        if col and vals:
            out.append({"column": col, "op": "in", "value": vals})
    return out



# ------------------------------------------------------------------ 应用

def mask_records(records, cfg):
    """逐行判定是否保留，返回 (布尔列表, 统计)。

    单独拿出来给 pandas 用：``df[mask]`` 直接取子集，不用把整张表
    转成 dict 再转回来（几十万行时省一半时间）。
    """
    records = list(records or [])
    if not is_enabled(cfg):
        return ([True] * len(records),
                {"total": len(records), "kept": len(records), "dropped": 0,
                 "per_condition": [], "logic": logic_of(cfg), "conditions": []})
    conds = clean_conditions(cfg)
    use_and = logic_of(cfg) == "and"
    per = [0] * len(conds)
    mask = []
    for rec in records:
        hits = []
        for i, c in enumerate(conds):
            ok = match(rec.get(c["column"]), c["op"], c["value"],
                       c.get("ignore_case", True))
            hits.append(ok)
            if ok:
                per[i] += 1
        mask.append(all(hits) if use_and else any(hits))
    kept = sum(1 for m in mask if m)
    return mask, {"total": len(records), "kept": kept,
                  "dropped": len(records) - kept, "per_condition": per,
                  "logic": "and" if use_and else "or", "conditions": conds}


def _column_values(df, name):
    """取一列的值（1D object 数组）。

    同名列（两张表拼一起会有）取**最右边**那个：原来 ``to_dict("records")``
    建字典时右边的会覆盖左边的，这里保持一致，免得优化把行数改了。
    """
    col = df[name]
    if getattr(col, "ndim", 1) != 1:          # 重名 → 拿到的是 DataFrame
        col = col.iloc[:, -1]
    return col.to_numpy(dtype=object, copy=False)


def mask_frame(df, cfg):
    """pandas 版 ``mask_records``：同一套条件、同一套判定，只按「不重复值」算。

    为什么快：这类表里被筛的列（地市 / 是否盘点 / 库存状态 / 生命周期…）
    往往只有几十到几千个不同取值。原来逐行调 match，同一句「地市=青岛」
    在一张 18 万行的表里算了 18 万遍；这里先 factorize 出唯一值，只在
    唯一值上跑 match，再按 codes 映射回每一行。

    **判定逻辑一个字没改**（还是 match 本体），所以结果逐行一致；
    实测 18 万行 × 5 个条件：108 秒 → 0.2 秒。

    返回 ``(布尔数组, 统计)``，统计字段跟 mask_records 完全一样。
    """
    import numpy as np
    import pandas as pd

    n = 0 if df is None else len(df)
    if not is_enabled(cfg):
        return (np.ones(n, dtype=bool),
                {"total": n, "kept": n, "dropped": 0,
                 "per_condition": [], "logic": logic_of(cfg), "conditions": []})
    conds = clean_conditions(cfg)
    use_and = logic_of(cfg) == "and"
    per = [0] * len(conds)
    masks = []
    for i, c in enumerate(conds):
        op, want, ic = c["op"], c["value"], c.get("ignore_case", True)
        try:
            arr = _column_values(df, c["column"])
        except Exception:
            arr = np.full(n, None, dtype=object)
        blank_hit = match(None, op, want, ic)
        try:
            # 注意顺序：factorize 返回 (每行的编号, 唯一值列表)，别写反
            codes, uniq = pd.factorize(arr, use_na_sentinel=True)
            hits = [match(v, op, want, ic) for v in uniq]
            m = np.full(n, blank_hit, dtype=bool)
            ok = codes >= 0
            if ok.any() and hits:
                m[ok] = np.asarray(hits, dtype=bool)[codes[ok]]
        except Exception:
            # 极端情况（值不可哈希等）：退回逐行，慢但一定对
            m = np.fromiter((match(v, op, want, ic) for v in arr),
                            dtype=bool, count=n)
        per[i] = int(m.sum())
        masks.append(m)
    mask = (np.logical_and.reduce(masks) if use_and
            else np.logical_or.reduce(masks))
    kept = int(mask.sum())
    return mask, {"total": n, "kept": kept, "dropped": n - kept,
                  "per_condition": per,
                  "logic": "and" if use_and else "or", "conditions": conds}


def filter_records(records, cfg, log=print, label="写入筛选"):
    """按条件筛记录。返回 (保留的记录, 统计)。

    统计 = {"total", "kept", "dropped", "per_condition": [命中数...]}

    label 只影响日志措辞：同一个引擎既给「写入筛选」用，也给
    ② 「原始表预筛」用，日志里要能分清是哪一处筛的。
    """
    records = list(records or [])
    mask, stat = mask_records(records, cfg)
    if not is_enabled(cfg):
        return records, stat

    out = [r for r, m in zip(records, mask) if m]
    log(f"{label}（{'全部满足' if stat['logic'] == 'and' else '任一满足'}）："
        f"{stat['total']} 行 → 保留 {stat['kept']} 行，"
        f"筛掉 {stat['dropped']} 行")
    for c, n in zip(stat["conditions"], stat["per_condition"]):
        log(f"  · {c['column']} {op_label(c['op'])} "
            f"{'' if not op_needs_value(c['op']) else cell_text(c['value'])}"
            f" → 命中 {n} 行")
    if not out:
        log(f"提示：没有任何一行通过{label}，"
            + ("本次不会往明道云写数据（成品表不受影响）"
               if label == "写入筛选"
               else "原始表被筛空了，检查一下条件是不是写得太严"))
    return out, stat

