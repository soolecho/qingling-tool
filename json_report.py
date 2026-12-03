# -*- coding: utf-8 -*-
"""报表类接口的 JSON 响应 → 表格文件（xlsx / csv）。

为什么不手工建个空表让它"写进去"：EOMS 这类接口（eoms.report.platformkpi）
返回的 **本身就是二维表**，只是用 JSON 装着而已：

    {
      "title": {"FLOW_NO": "工单编号", "CITY_NAME": "地市", ...},   # 列名 → 中文表头
      "data":  {"totalCount": 50035,
                "root": [ {"FLOW_NO": "...", ...}, ... ]}           # 本次返回的行
    }

所以正确做法是：程序读响应 → 按 title 出表头、按 data.root 出行 → 存成 xlsx。
拿到 xlsx 之后，现成的①「文件夹自动取最新」就能接上，后面的流程一行都不用改。

对外就三个动作：
    parse(text_or_obj, cfg)   → (表头list, 字段list, 行list)  纯内存，方便测试
    write_table(payload, path, cfg) → {"rows": n, "cols": n}   落盘
    row_count / total_count         → 分页/翻页要用的计数
"""

import csv
import json
import os
import re

DEFAULT_JSON_TABLE = {
    # 表头所在路径（点式）：命中 dict 时取它的 key 当字段、value 当中文列名
    "title_path": "title",
    # 数据行所在路径：必须命中一个 list（每行是一个 dict）
    "rows_path": "data.root",
    # 总条数（接口自己的 totalCount），用来判断要不要继续翻页
    "total_path": "data.totalCount",
    # title 里没写到的列（比如 Oracle 的 ROWNUM_）要不要保留
    "keep_extra": False,
    # 表头用中文字段名（title）还是英文 key
    "header": "title",          # title = 中文，key = 英文原字段名
    "sheet": "Sheet1",
    "max_rows": 0,              # 0 = 不限
}

_INT_RE = re.compile(r"^\d+$")


# ------------------------------------------------------------------ 取路径

def dig(obj, path):
    """点式路径取值：'data.root' / 'root.0'；取不到返回 None。

    不抛异常是有意的 —— 用户改错了路径要让上层提示「取不到行」，
    而不是让整个定时任务炸掉。
    """
    cur = obj
    for part in [p for p in str(path or "").split(".") if p]:
        if isinstance(cur, dict):
            cur = cur.get(part)
        elif isinstance(cur, list):
            if not _INT_RE.match(part):
                return None
            i = int(part)
            cur = cur[i] if 0 <= i < len(cur) else None
        else:
            return None
        if cur is None:
            return None
    return cur


def norm(cfg):
    """配置归一：缺字段补默认，老配置多出来的字段保留。"""
    out = dict(DEFAULT_JSON_TABLE)
    if isinstance(cfg, dict):
        out.update({k: v for k, v in cfg.items() if v is not None})
    return out


def load(payload):
    """字符串/字节/已解析对象 → dict。

    解析失败返回 {} 而不是往外抛：接口偶发返回一句 HTML 错误页时，
    定时任务应该「这次没取到数据」然后继续，而不是整个炸掉。
    """
    if isinstance(payload, (bytes, bytearray)):
        payload = payload.decode("utf-8-sig", errors="replace")
    if isinstance(payload, str):
        s = payload.lstrip("\ufeff").strip()
        if not s:
            return {}
        try:
            got = json.loads(s)
        except ValueError:
            return {}
        return got if isinstance(got, dict) else {}
    if isinstance(payload, dict):
        return payload
    return {}


# ------------------------------------------------------------------ 解析

def columns(obj, cfg):
    """(字段list, 中文表头list)。没有 title 时退化成「行里出现过的所有字段」。"""
    title = dig(obj, cfg["title_path"])
    if isinstance(title, dict) and title:
        keys = [k for k in title.keys() if k]
        if cfg["header"] == "title":
            heads = [str(title.get(k) or "").strip() or k for k in keys]
        else:
            heads = list(keys)
        return keys, heads
    return [], []


def _rows_of(obj, path):
    """取数据行 list；取不到返回 None（rows_path 指到包一层 dict 时兼容一下）。"""
    rows = dig(obj, path)
    if isinstance(rows, dict):
        # 指到了「包着一层」的对象上（比如 data 里有 rows + totalCount）：
        # 里面只有一个 list 就当它是行，多个就别猜了，交给结构识别
        lists = [v for v in rows.values() if isinstance(v, list)]
        rows = lists[0] if len(lists) == 1 else None
    if not isinstance(rows, list):
        return None
    return [r for r in rows if isinstance(r, dict)]


def rows_at(payload, path):
    """按路径取「原始行」（每行是 dict，没做列对齐）；取不到返回 []。

    翻页拼行要用它：把各页的 dict 行接起来再放回第一页的 rows 位置，
    后面的 parse 照旧，不用为「多页」写第二套解析。
    """
    return _rows_of(load(payload), path) or []


def _locate_rows(obj, cfg, info):
    """(可能改过的 cfg, 行 list 或 None)。

    配的路径取不到时才敢猜：4 个表结构不一样是常态，但「猜」有猜错的
    风险，所以只在原路径一条都取不到（而不是取到空数组）时兜底。
    """
    path = cfg["rows_path"]
    rows = _rows_of(obj, path)
    if rows is not None:
        if info is not None:
            info["rows_path_used"] = path
        return cfg, rows

    guess = guess_paths(obj)
    gp = str(guess.get("rows_path") or "")
    if gp and gp != path:
        rows = _rows_of(obj, gp)
        if rows is not None:
            cfg = dict(cfg)
            cfg["rows_path"] = gp
            if info is not None:
                info["rows_path_used"] = gp
                info["auto_rows"] = True
                info["suggest"] = guess
            if not dig(obj, cfg["title_path"]):
                tp = str(guess.get("title_path") or "")
                if tp:
                    cfg["title_path"] = tp
                    if info is not None:
                        info["auto_title"] = tp
            return cfg, rows

    if info is not None:
        info["rows_path_used"] = path
        info["shape"] = shape(obj)
        info.setdefault("suggest", guess)
    return cfg, None


def parse(payload, cfg=None, info=None):
    """JSON → (表头, 字段, 行)。每行都是 list，顺序跟 cols 对齐。

    info 传一个 dict 进来，能拿到「这次实际用的是哪个路径」：
        info["rows_path_used"]  真正取到行的路径（可能和配的不一样）
        info["auto_rows"]       True = 配的路径取不到，靠结构猜出来的
        info["auto_title"]      同上，表头路径被自动改成了什么
        info["shape"]           取不到行时的结构摘要（list[str]，给人看的）

    为什么要自动兜底：一个任务挂 4 个表，接口常常结构各不一样（有的
    data.root、有的 data、有的 data.rows）。配的路径取不到就整表失败，
    用户还得逐个改路径 —— 不如按结构猜一次，猜到了照用，并在日志里说清楚。
    """
    cfg = norm(cfg)
    obj = load(payload)
    if not obj:
        return [], [], []

    cfg, rows_raw = _locate_rows(obj, cfg, info)
    if rows_raw is None:
        return [], [], []

    cols, heads = columns(obj, cfg)
    if not cols:
        # 没有 title：按行里 key 的出现顺序取列（保留出现顺序，不排序）
        for r in rows_raw:
            for k in r.keys():
                if k not in cols:
                    cols.append(k)
        heads = list(cols)

    if cfg["keep_extra"]:
        # title 里没写到的列（如 Oracle 的 ROWNUM_）：默认丢掉，勾了才留
        for r in rows_raw:
            for k in r.keys():
                if k not in cols:
                    cols.append(k)
                    heads.append(k)

    max_rows = int(cfg["max_rows"] or 0)
    if max_rows:
        rows_raw = rows_raw[:max_rows]
    rows = [[_cell(r.get(c)) for c in cols] for r in rows_raw]
    return heads, cols, rows


def _cell(v):
    """单元格取值：容器类型（万一接口多塞了一层对象）转成 JSON 字符串。"""
    if v is None:
        return None
    if isinstance(v, (str, int, float, bool)):
        return v
    try:
        return json.dumps(v, ensure_ascii=False)
    except Exception:
        return str(v)


def row_count(payload, cfg=None):
    heads, cols, rows = parse(payload, cfg)
    return len(rows)


def total_count(payload, cfg=None):
    """接口自己报的总条数（用来判断要不要翻页）；没有返回 None。"""
    cfg = norm(cfg)
    v = dig(load(payload), cfg["total_path"])
    try:
        return int(v)
    except (TypeError, ValueError):
        return None


def load_file(path):
    """从 .json 文件读入（允许 BOM）。界面「导入 JSON」用。"""
    with open(path, "r", encoding="utf-8-sig") as f:
        return json.load(f)


# ------------------------------------------------------------------ 自动识别路径

def _walk(obj, prefix=""):
    """遍历所有节点，产出 (路径, 值)。深度优先、最多 6 层（够用了）。"""
    if prefix.count(".") >= 6:
        return
    if isinstance(obj, dict):
        for k, v in obj.items():
            p = f"{prefix}.{k}" if prefix else str(k)
            yield p, v
            for it in _walk(v, p):
                yield it
    elif isinstance(obj, list):
        for i, v in enumerate(obj[:50]):      # 只探前 50 个，够判结构
            p = f"{prefix}.{i}" if prefix else str(i)
            for it in _walk(v, p):
                yield it


def guess_paths(obj, max_depth=4):
    """导入 JSON 时自动猜 rows/title/total 的路径，省得用户肉眼数层数。

    判据（都是结构上的硬证据，不靠名字瞎猜）：
      rows  : 元素是 dict 的 list，**行数最多**的那条路径
      title : 所有 key 都是字符串的 dict，且与上面 rows 的字段重合度最高
      total : key 里带 count/total/size 的整数
    """
    obj = load(obj)
    out = {"rows_path": "", "title_path": "", "total_path": ""}

    best_rows, best_n = "", -1
    dicts = []
    for p, v in _walk(obj):
        if p.count(".") >= max_depth and p.count(".") > 0:
            continue
        if isinstance(v, list) and v and all(isinstance(x, dict) for x in v[:5]):
            if len(v) > best_n:
                best_rows, best_n = p, len(v)
        if isinstance(v, dict) and v and all(isinstance(x, str)
                                             for x in list(v.values())[:8]):
            dicts.append(p)
        if out["total_path"] == "" and isinstance(v, (int, float)) \
                and re.search(r"(count|total|size|num)", p, re.I):
            out["total_path"] = p
    if not best_rows:
        return out
    out["rows_path"] = best_rows

    fields = set()
    probe = dig(obj, best_rows) or []
    for r in probe[:20]:
        fields.update(r.keys())
    best_match, best_hit = "", 0.0
    for p in dicts:
        d = dig(obj, p) or {}
        ks = set(d.keys())
        if not ks:
            continue
        hit = len(ks & fields) / max(1, len(fields))
        if hit > best_hit:
            best_match, best_hit = p, hit
    if best_hit >= 0.5:
        out["title_path"] = best_match
    return out


# ------------------------------------------------------------------ 结构诊断

_MSG_KEYS = ("msg", "message", "error", "errMsg", "errorMsg", "resultMsg",
             "resultInfo", "resultFlag", "desc", "info")


def api_msg(obj):
    """接口自己那句人话（『参数错误』『时间格式不对』之类）；没有返回 ""。

    取不到数据行时这句往往就是全部答案，所以顶在最前面给人看。
    """
    if not isinstance(obj, dict):
        return ""
    for k in _MSG_KEYS:
        v = obj.get(k)
        if isinstance(v, str) and v.strip():
            return f"{k} = {v.strip()[:200]}"
    return ""


def shape(obj, limit=8):
    """把响应的「长相」讲成人话：行到底在哪、接口说了什么。

    「没找到数据行」这个报错本身毫无信息量，用户只能干瞪眼；
    把结构摊开，他立刻知道该把「数据行路径」改成什么（或者明白是参数被拒了）。
    """
    lines = []
    msg = api_msg(obj)
    if msg:
        lines.append("· 接口自己的话说：" + msg)
    if isinstance(obj, dict) and obj:
        top = [str(k) for k in list(obj.keys())[:12]]
        lines.append("· 顶层字段：" + "、".join(top))
    guess = guess_paths(obj)
    hit = str(guess.get("rows_path") or "")
    n = 0
    for p, v in _walk(obj):
        if n >= limit or p.count(".") > 2:
            continue
        if isinstance(v, list) and not v:
            # 空数组是个重要信息：说明接口认了参数、这次真没数据，
            # 不是路径配错了 —— 用户最需要区分的就是这两种
            lines.append(f"· {p} 是空数组（接口认了参数，但这次没给数据）")
            n += 1
        elif isinstance(v, list) and all(isinstance(x, dict) for x in v[:5]):
            mark = "   ← 拿它当「数据行路径」" if p == hit else ""
            lines.append(f"· {p} 是 {len(v)} 个对象的数组{mark}")
            n += 1
        elif isinstance(v, dict) and p.count(".") <= 1 and v:
            lines.append(f"· {p} 是个对象（{len(v)} 个字段）")
            n += 1
    if hit:
        lines.append(f"· 结构识别建议：表头 {guess.get('title_path') or '（无）'}"
                     f"，数据行 {hit}"
                     + (f"，总条数 {guess['total_path']}"
                        if guess.get("total_path") else ""))
    else:
        lines.append("· 没找到「一堆对象」形状的数组：接口这次可能真没返回数据，"
                     "或者参数被拒了（看上面那句）")
    return lines


# ------------------------------------------------------------------ 落盘

def write_table(payload, path, cfg=None, info=None, serial=False):
    """写到表格文件（按后缀选 xlsx / csv）。

    返回 {"path": 路径, "rows": 行数, "cols": 列数, "total": 接口报的总条数,
          "dup": 去掉的重复行数}。
    一行都没有时不写文件，直接 raise ValueError —— 让上层明确告诉用户
    「这次请求没取到行」，而不是写一个只有表头的空表把流程带偏。

    serial=True：最前面补一列「序号」（1、2、3…）。系统网页导出的表都带这一列，
    后面的流程（模板公式、按列字母定位的写入列）是按「序号 + 数据列」的位置算的
    —— 少了它整体左移一列，公式引用全错位（见 pipeline._norm_write_columns）。
    """
    cfg = norm(cfg)
    heads, cols, rows = parse(payload, cfg, info)
    if not rows:
        used = (info or {}).get("rows_path_used") or cfg["rows_path"]
        raise ValueError("响应里没有数据行（rows_path=%s 取不到 list 或为空）"
                         % used)
    rows, dup = dedupe_rows(rows, heads)

    if serial:
        heads = ["序号"] + list(heads)
        rows = [[i] + list(r) for i, r in enumerate(rows, 1)]

    path = str(path or "")
    os.makedirs(os.path.dirname(os.path.abspath(path)) or ".", exist_ok=True)
    low = path.lower()
    if low.endswith(".csv"):
        _write_csv(path, heads, rows)
    else:
        _write_xlsx(path, heads, rows, str(cfg["sheet"] or "Sheet1"))
    return {"path": path, "rows": len(rows), "cols": len(cols),
            "total": total_count(payload, cfg), "dup": dup}


# 判重优先用这些列（接口分页时同一工单可能落在相邻两页里）
_DEDUP_KEYS = ("工单编号", "工单号", "订单编号", "订单号", "编号", "ID", "id")


def dedupe_rows(rows, heads):
    """去掉重复行，返回 (新行列表, 去掉的行数)。

    为什么需要：接口按页取数，前后两页会**重叠**几行（实测运行工单 10133 行
    里有 99 行是整行重复的同一工单）。不去重直接写表，超时占比会被虚增；
    如果这些重复行落到「全量工单」里，通报数字就再也对不上别人的通报。

    有唯一编号列就按编号判重（同一工单在两页里状态不同也算同一行，取先出现的），
    没有就退化成整行比对。编号为空的行一律走整行比对，免得把空编号全并成一行。
    """
    key = None
    for cand in _DEDUP_KEYS:
        if cand in heads:
            key = heads.index(cand)
            break
    seen, kept = set(), []
    for r in rows:
        k = r[key] if key is not None and key < len(r) else None
        if k in (None, "", "-"):
            k = tuple(r)
        try:
            hash(k)
        except TypeError:
            k = tuple(r)
        if k in seen:
            continue
        seen.add(k)
        kept.append(r)
    return kept, len(rows) - len(kept)

def _sheet_name(name):
    """Excel 表名约束：≤31 字符、去掉非法字符。"""
    s = re.sub(r"[\\/*?:\[\]]", "_", str(name or "Sheet1")).strip() or "Sheet1"
    return s[:31]


def _write_xlsx(path, heads, rows, sheet):
    from openpyxl import Workbook

    wb = Workbook(write_only=True)      # 5 万行 × 89 列也扛得住，内存不会炸
    ws = wb.create_sheet(_sheet_name(sheet))
    ws.append(list(heads))
    for r in rows:
        ws.append(list(r))
    wb.save(path)
    return path


def _write_csv(path, heads, rows):
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(heads)
        for r in rows:
            w.writerow([("" if v is None else v) for v in r])
    return path
