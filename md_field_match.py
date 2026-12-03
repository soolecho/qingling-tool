# -*- coding: utf-8 -*-
"""
Excel 表头 → 明道云字段 的自动匹配
==================================
现场配「明细上传」时，一列一列去下拉里挑明道云字段太慢，而且容易挑错。
这里按名称做匹配，规则从严格到宽松依次尝试，命中即停：

1. 完全相同（去掉首尾空格）
2. 规范化后相同：全角括号/冒号、空格、下划线、连字符、末尾「(必填)」这类
   注释、英文大小写差异都不算差异
3. 对上字段别名（alias）
4. 包含关系：``工单编号`` ↔ ``工单编号(唯一)``；只在候选唯一时才认，
   避免「日期」一列对到「上报日期」「归档日期」好几个字段

一个明道云字段只会被分配一次（一对一），先到先得，后面对不上的留给人工补。
"""
import re

_FULL2HALF = {
    ord("（"): "(", ord("）"): ")", ord("："): ":", ord("　"): " ",
    ord("／"): "/", ord("－"): "-", ord("　"): " ", ord("，"): ",",
}


def normalize(name):
    """把字段名压成可比较的形状。"""
    s = str(name or "")
    s = s.translate(_FULL2HALF)
    s = s.replace("\n", "").replace("\r", "").replace("\t", "")
    s = s.replace(" ", "")
    s = s.strip("*")                      # 必填星号
    s = re.sub(r"\(.*?\)$", "", s)        # 末尾括号注释
    s = s.replace("_", "").replace("-", "")
    return s.strip().lower()


def auto_match(src_cols, md_fields, allow_loose=True):
    """
    :param src_cols:  Excel 表头文本列表，如 ["区县", "工单编号"]
    :param md_fields: 明道云字段列表，每项至少含 control_id / name
                      （可含 alias），即 get_worksheet_fields() 的返回
    :return: {
        "map":      {源列名: controlId},          直接喂给 col_map
        "matched":  [(源列名, controlId, 字段名, 方式)],
        "unmatched":[源列名...],                  需要人工挑的
        "unused":   [(controlId, 字段名)...],     没被用到的字段
    }
    """
    fields = []
    for f in md_fields or []:
        cid = str(f.get("control_id") or f.get("controlId") or "").strip()
        if not cid:
            continue
        fields.append({
            "cid": cid,
            "name": str(f.get("name") or "").strip(),
            "alias": str(f.get("alias") or "").strip(),
        })

    used = set()
    mapping, matched, unmatched = {}, [], []

    def take(src, cid, md_name, how):
        mapping[src] = cid
        matched.append((src, cid, md_name, how))
        used.add(cid)

    for src in src_cols or []:
        src = str(src).strip()
        if not src:
            continue
        n = normalize(src)
        hit = None
        # 1) 完全同名
        for f in fields:
            if f["cid"] in used:
                continue
            if src == f["name"]:
                hit = (f, "同名")
                break
        # 2) 规范化后同名
        if hit is None and n:
            for f in fields:
                if f["cid"] in used:
                    continue
                if n == normalize(f["name"]):
                    hit = (f, "规范化")
                    break
        # 3) 别名
        if hit is None and n:
            for f in fields:
                if f["cid"] in used:
                    continue
                if f["alias"] and n == normalize(f["alias"]):
                    hit = (f, "别名")
                    break
        # 4) 包含关系（候选唯一才认）
        if hit is None and n and allow_loose and len(n) >= 2:
            cands = []
            for f in fields:
                if f["cid"] in used:
                    continue
                fn = normalize(f["name"])
                if not fn:
                    continue
                if n in fn or fn in n:
                    cands.append(f)
            if len(cands) == 1:
                hit = (cands[0], "包含")
        if hit:
            take(src, hit[0]["cid"], hit[0]["name"], hit[1])
        else:
            unmatched.append(src)

    unused = [(f["cid"], f["name"]) for f in fields if f["cid"] not in used]
    return {"map": mapping, "matched": matched,
            "unmatched": unmatched, "unused": unused}


# ---------------------------------------------------------------- 字段类型推断

_DATE_RE = re.compile(r"^(\d{4})[-/年.](\d{1,2})[-/月.](\d{1,2})日?$")
_DTIME_RE = re.compile(
    r"^(\d{4})[-/年.](\d{1,2})[-/月.](\d{1,2})日?[ T](\d{1,2}):(\d{2})(?::(\d{2}))?")
_NUM_RE = re.compile(r"^[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?%?$")

MAX_NAME_LEN = 50          # 明道云字段名上限


def _is_num(v):
    if isinstance(v, bool):
        return False
    if isinstance(v, (int, float)):
        return v == v            # 排除 NaN
    s = str(v).strip().replace(",", "")
    if not s or not _NUM_RE.match(s):
        return False
    try:
        float(s.rstrip("%"))
        return True
    except ValueError:
        return False


def _is_dt(v):
    """返回 ('date'|'datetime'|None)。"""
    import datetime as _dt
    if isinstance(v, _dt.datetime):
        return "datetime" if (v.hour or v.minute or v.second) else "date"
    if isinstance(v, _dt.date):
        return "date"
    s = str(v).strip()
    if _DTIME_RE.match(s):
        return "datetime"
    if _DATE_RE.match(s):
        return "date"
    return None


def infer_type(values):
    """
    根据一列的实际值猜字段类型，返回 {"type": ..., "precision": ...}。

    只在「全部非空值都能转成该类型」时才认定，一列里混了文本就按文本处理
    （建错类型比不建更麻烦：数值字段塞进 "无" 会整行写失败）。
    """
    vals = [v for v in (values or []) if v not in (None, "", "-", "—")]
    if not vals:
        return {"type": "Text"}

    # 1) 日期 / 日期时间
    kinds = {_is_dt(v) for v in vals}
    if kinds == {"date"}:
        return {"type": "Date"}
    if kinds == {"datetime"}:
        return {"type": "DateTime"}

    # 2) 数值（算小数位）
    if all(_is_num(v) for v in vals):
        # 带前导 0 的串（编号 00123、手机号 0138…）建成数值会把 0 吃掉，
        # 这类按文本建
        if any(isinstance(v, str) and len(v.strip()) > 1
               and v.strip().startswith("0")
               and not v.strip().startswith("0.") for v in vals):
            return {"type": "Text"}
        prec = 0
        for v in vals:
            s = str(v).strip().replace(",", "").rstrip("%")
            if "." in s:
                frac = s.split(".")[-1]
                if frac.isdigit():
                    prec = max(prec, len(frac))
        return {"type": "Number", "precision": min(prec, 14)}

    # 3) 其余一律文本
    return {"type": "Text"}


def guess_field_spec(name, values=None):
    """
    生成「新建字段」的请求体片段：{"name": 列名, "type": 类型, ...}。
    """
    spec = {"name": str(name or "").strip()[:MAX_NAME_LEN], "type": "Text"}
    if not spec["name"]:
        spec["name"] = "未命名"
    spec.update(infer_type(values))
    spec.setdefault("required", False)
    return spec


def describe_spec(spec):
    """一句话描述要建的字段，日志用。"""
    t = spec.get("type") or "Text"
    desc = {"Text": "文本", "Number": "数值", "Date": "日期",
            "DateTime": "日期时间"}.get(t, t)
    if t == "Number" and spec.get("precision"):
        desc += f"（{spec['precision']} 位小数）"
    return desc


def summarize(result, limit=12):
    """一行中文结论，给日志/界面用。"""
    m = result["matched"]
    u = result["unmatched"]
    parts = [f"自动匹配 {len(m)} 列，未匹配 {len(u)} 列"]
    if m:
        parts.append("；已对上：" + "、".join(
            f"{src}→{name}" for src, _cid, name, _how in m[:limit])
            + ("…" if len(m) > limit else ""))
    if u:
        parts.append("；还要手工选：" + "、".join(u[:limit])
                     + ("…" if len(u) > limit else ""))
    return "".join(parts)
