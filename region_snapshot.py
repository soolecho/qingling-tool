# -*- coding: utf-8 -*-
"""
把 Excel 的某个区域「画」成 PNG —— 不启动 Excel、不截屏。

为什么要有这个模块
------------------
原来截图靠 xlwings 开 Excel → CopyPicture → 粘到临时图表 → Export PNG。
它是真像素级，但代价太大：每次都要起一个 Excel 进程（还得把窗口显示出来，
否则 CopyPicture 会抛「发生意外 -2147352567」），用户看到的就是「自动打开了
表格」；机器上装了 2000 多个公式的模板时，那一步还会卡到超时。

现在改成「读样式 + 自己画」：
    openpyxl 读出列宽/行高/合并/填充/字体/边框/数字格式/对齐/条件格式，
    再用 Pillow 按「底色 → 边框 → 文字」三层画出来。

和 Qt(QImage/QPainter) 那套比，效果是同一档的，但选 Pillow 的原因很实在：
    · run_once.py 的定时任务是**无 GUI 子进程**，import PyQt6 会带一堆插件
      依赖，QGuiApplication 没起来时字体度量直接不可用；
    · Nuitka 打包已经带了 Pillow（压缩截图用的），不用再加 Qt 运行时。
两套都要用 openpyxl 拿样式，绘制层换谁都得自己写同样多的代码。

支持范围
--------
    列宽/行高（含隐藏行列跳过）、合并单元格（内部不画线）、
    填充（solid + 主题色/tint）、字体（名称/字号/粗斜/颜色）、
    边框（7 种线型/颜色）、数字格式（百分比/千分位/日期/负数红字）、
    对齐（左中右 + 上下 + 自动换行）、
    条件格式（cellIs / top10 / containsText / expression 里的常量比较）。

画不出来的（会写进日志提醒）：图表、图片、形状、迷你图、数据条、色阶、
图标集、批注。这些在成品表里一般也没有。
"""
import os
import re
import sys
from datetime import date, datetime, time as _dt_time

from PIL import Image, ImageDraw, ImageFont

__all__ = ["render_region", "render_all", "parse_range", "describe"]

# Excel 列宽单位是「字符数」，换算成像素要用 Excel 自己的公式：
#   px = ((256 * width + Int(128 / MDW)) / 256) * MDW
# MDW = 工作簿默认字体里「0」的宽度：Calibri 11 → 7px，宋体/等线 11 → 8px。
# 写死成 7 会每列少 1px，十几列下来整张图就比 Excel 窄一截，和原表对不上。
# 实测：这个模板 Range("A1:J21").Width = 537pt = 716px，合计 89.46 个字符宽
# → 每字符 8px，正是宋体 11 的 MDW。
_DIGIT_W = 7.0          # 兜底值（Calibri 11）
# 行高单位是磅（pt），1pt = 96/72 px（96 DPI 屏）
_PX_PER_PT = 96.0 / 72.0
_DEFAULT_COL_W = 8.43
_DEFAULT_ROW_H = 14.25

_GRID_COLOR = (219, 219, 219)


# ---------------------------------------------------------------- 颜色

def _argb(value):
    """openpyxl 的颜色 → (r,g,b)；认不出返回 None。

    这里的坑：openpyxl 的 Color.rgb 有时给 'FF0000FF'，有时给 6 位 'C6EFCE'，
    条件格式 dxf 里还可能是整数/主题色，直接当字符串用会炸。
    """
    if value is None:
        return None
    if isinstance(value, int):
        value = "%08X" % value
    s = str(value).strip().lstrip("#")
    if not s or s.lower() in ("none", "auto"):
        return None
    if len(s) == 6:
        s = "FF" + s
    if len(s) != 8:
        return None
    try:
        a, r, g, b = (int(s[i:i + 2], 16) for i in (0, 2, 4, 6))
    except ValueError:
        return None
    if a == 0:              # 全透明当成没有
        return None
    return (r, g, b)


def _theme_palette(wb):
    """主题色板：{'lt1': rgb, 'dk1': ..., 'accent1': ..., ...}"""
    out = {}
    theme = getattr(wb, "loaded_theme", None)
    if not theme:
        return out
    try:
        xml = theme.decode("utf-8", "ignore") if isinstance(theme, bytes) \
            else str(theme)
    except Exception:
        return out
    m = re.search(r"<a:clrScheme.*?</a:clrScheme>", xml, re.S)
    if not m:
        return out
    names = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3",
             "accent4", "accent5", "accent6", "hlink", "folHlink"]
    blocks = re.findall(r"<a:(dk1|lt1|dk2|lt2|accent\d|hlink|folHlink)>(.*?)"
                        r"</a:\1>", m.group(0), re.S)
    for name, body in blocks:
        rgb = re.search(r'<a:srgbClr val="([0-9A-Fa-f]{6})"', body)
        if rgb:
            out[name] = _argb(rgb.group(1))
            continue
        sysc = re.search(r'<a:sysClr[^>]*lastClr="([0-9A-Fa-f]{6})"', body)
        if sysc:
            out[name] = _argb(sysc.group(1))
    # xlsx 里 theme 属性的索引顺序（0..11）与 clrScheme 的顺序**不一样**
    order = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3",
             "accent4", "accent5", "accent6", "hlink", "folHlink"]
    out["_order"] = [out.get(n) for n in order]
    return out


def _tint(rgb, tint):
    """按 Excel 的 tint 值调明暗（正数提亮，负数压暗）。"""
    if not rgb or not tint:
        return rgb
    r, g, b = rgb
    if tint > 0:
        f = lambda c: int(round(c + (255 - c) * tint))
    else:
        f = lambda c: int(round(c * (1 + tint)))
    return (max(0, min(255, f(r))), max(0, min(255, f(g))),
            max(0, min(255, f(b))))


def _color_of(color, palette):
    """openpyxl Color 对象 → (r,g,b)，处理 rgb / theme / indexed 三种。"""
    if color is None:
        return None
    if getattr(color, "type", None) == "theme":
        idx = getattr(color, "theme", None)
        order = palette.get("_order") or []
        if idx is not None and 0 <= int(idx) < len(order):
            return _tint(order[int(idx)], getattr(color, "tint", 0) or 0)
        return None
    if getattr(color, "type", None) == "indexed":
        idx = getattr(color, "indexed", None)
        # 最常用的几个索引色，其余不管
        return {0: (0, 0, 0), 1: (255, 255, 255), 2: (255, 0, 0),
                3: (0, 255, 0), 4: (0, 0, 255), 5: (255, 255, 0)}.get(idx)
    try:
        rgb = color.rgb
    except Exception:
        return None
    return _argb(rgb)


# ---------------------------------------------------------------- 字体

_FONT_ALIASES = {
    "微软雅黑": ("msyh.ttc", "msyhbd.ttc"),
    "microsoft yahei": ("msyh.ttc", "msyhbd.ttc"),
    "等线": ("Deng.ttf", "Dengb.ttf"),
    "dengxian": ("Deng.ttf", "Dengb.ttf"),
    "宋体": ("simsun.ttc", "simsun.ttc"),
    "simsun": ("simsun.ttc", "simsun.ttc"),
    "新宋体": ("simsun.ttc", "simsun.ttc"),
    "黑体": ("simhei.ttf", "simhei.ttf"),
    "simhei": ("simhei.ttf", "simhei.ttf"),
    "楷体": ("simkai.ttf", "simkai.ttf"),
    "仿宋": ("simfang.ttf", "simfang.ttf"),
    "arial": ("arial.ttf", "arialbd.ttf"),
    "calibri": ("calibri.ttf", "calibrib.ttf"),
    "times new roman": ("times.ttf", "timesbd.ttf"),
    "verdana": ("verdana.ttf", "verdanab.ttf"),
    "tahoma": ("tahoma.ttf", "tahomabd.ttf"),
}
_FALLBACK = ("msyh.ttc", "msyhbd.ttc")
_font_cache = {}
_font_dir = None


def _fonts_dir():
    global _font_dir
    if _font_dir is None:
        cands = [os.path.join(os.environ.get("WINDIR", r"C:\Windows"),
                              "Fonts"),
                 os.path.expanduser("~/.fonts"),
                 "/usr/share/fonts/truetype"]
        _font_dir = next((d for d in cands if os.path.isdir(d)), "")
    return _font_dir


def _font_file(name, bold=False):
    key = (name or "").strip().lower()
    pair = _FONT_ALIASES.get(key)
    if pair is None:
        for alias, files in _FONT_ALIASES.items():
            if alias in key or key in alias:
                pair = files
                break
    if pair is None:
        pair = _FALLBACK
    fname = pair[1] if bold else pair[0]
    p = os.path.join(_fonts_dir(), fname)
    if not os.path.isfile(p):
        p = os.path.join(_fonts_dir(), _FALLBACK[0])
    return p


def _load_font(name, px, bold=False):
    px = max(6, int(round(px)))
    path = _font_file(name, bold)
    key = (path, px)
    if key not in _font_cache:
        try:
            _font_cache[key] = ImageFont.truetype(path, px)
        except Exception:
            try:
                _font_cache[key] = ImageFont.truetype(_FONT_FALLBACK[0], px)
            except Exception:
                _font_cache[key] = ImageFont.load_default()
    return _font_cache[key]


_FONT_FALLBACK = None
try:                                    # 字体全找不到时用 Pillow 自带位图字体
    _FONT_FALLBACK = (os.path.join(os.path.dirname(ImageFont.__file__),
                                   "DejaVuSans.ttf"),)
except Exception:
    _FONT_FALLBACK = ("",)


# ---------------------------------------------------------------- 数字格式

_NUM_TAG_RE = re.compile(r'"[^"]*"|\[[^\]]*\]')


def _strip_fmt(fmt):
    """去掉格式里的引号文本和 [Red]/[$-409] 这类标记。"""
    return _NUM_TAG_RE.sub("", fmt or "")


def _decimals(fmt):
    """格式里小数位数；没有小数点返回 0。"""
    f = _strip_fmt(fmt)
    m = re.search(r"\.([0#]+)", f)
    return len(m.group(1)) if m else 0


def _fmt_datetime(v, fmt):
    f = (fmt or "").lower()
    if "y" in f or "d" in f:
        d = v if isinstance(v, datetime) else datetime(v.year, v.month, v.day)
        if "yyyy-mm-dd" in f or "yyyy/m/d" in f.replace("yyyy-mm-dd", ""):
            s = d.strftime("%Y-%m-%d")
        elif "yyyy" in f and "m" in f and "d" in f:
            s = d.strftime("%Y/%m/%d") if "/" in f else d.strftime("%Y-%m-%d")
        elif "m" in f and "d" in f:
            s = d.strftime("%m-%d")
        else:
            s = d.strftime("%Y-%m-%d")
        if "h" in f:
            s += " " + d.strftime("%H:%M")
        return s
    if "h" in f:
        t = v if isinstance(v, _dt_time) else (
            v.time() if isinstance(v, datetime) else None)
        if t is not None:
            return t.strftime("%H:%M" if "mm" in f else "%H:%M:%S")
    return str(v)


def format_value(v, fmt):
    """按单元格的数字格式把值变成要画的文本。"""
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, (datetime, date, _dt_time)):
        return _fmt_datetime(v, fmt)
    if isinstance(v, str):
        return v
    if not isinstance(v, (int, float)):
        return str(v)

    f = fmt or "General"
    low = f.lower()
    if low in ("general", "@", ""):
        if isinstance(v, float):
            if v != v or v in (float("inf"), float("-inf")):
                return str(v)
            if abs(v - round(v)) < 1e-9:
                return str(int(round(v)))
            return ("%.10g" % v)
        return str(v)

    # 日期/时间格式（数字也能按日期格式显示）
    if re.search(r"[ymdhs]", low.replace("mm", "m")) and not re.search(
            r"[0#]", _strip_fmt(low)):
        try:
            base = datetime(1899, 12, 30)
            return _fmt_datetime(base + _days(v), f)
        except Exception:
            pass

    neg = v < 0
    a = abs(v)
    if "%" in f:
        s = ("%." + str(_decimals(f)) + "f%%") % (a * 100)
    elif "#,##" in f or ",0" in _strip_fmt(f):
        s = ("{:,.%df}" % _decimals(f)).format(a)
    else:
        s = ("%." + str(_decimals(f)) + "f") % a
    if neg:
        # 格式自带负号段的，颜色/括号交给后面处理；这里只补减号
        s = "-" + s
    return s


def _days(serial):
    from datetime import timedelta
    return timedelta(days=float(serial))


# ---------------------------------------------------------------- 条件格式

class _Rule:
    __slots__ = ("kind", "op", "formulas", "fill", "font", "bold", "italic",
                 "rank", "percent", "bottom", "text", "stop")

    def __init__(self, r, palette):
        self.kind = (r.type or "").lower()
        self.op = (getattr(r, "operator", "") or "").lower()
        self.formulas = [str(x) for x in (getattr(r, "formula", None) or [])]
        self.rank = int(getattr(r, "rank", 10) or 10)
        self.percent = bool(getattr(r, "percent", False))
        self.bottom = bool(getattr(r, "bottom", False))
        self.text = getattr(r, "text", None)
        self.stop = bool(getattr(r, "stopIfTrue", False))
        self.fill = None
        self.font = None
        self.bold = None
        self.italic = None
        d = getattr(r, "dxf", None)
        if d is not None:
            fl = getattr(d, "fill", None)
            if fl is not None and getattr(fl, "patternType", None):
                # dxf 的填充色写在 bgColor 上（这是 xlsx 的历史包袱）
                self.fill = (_color_of(getattr(fl, "bgColor", None), palette)
                             or _color_of(getattr(fl, "fgColor", None),
                                          palette))
            fo = getattr(d, "font", None)
            if fo is not None:
                self.font = _color_of(getattr(fo, "color", None), palette)
                if getattr(fo, "b", None) is not None:
                    self.bold = bool(fo.b)
                if getattr(fo, "i", None) is not None:
                    self.italic = bool(fo.i)

    def hit(self, value, ctx):
        """value: 单元格原始值；ctx: {'values': [...], 区域内所有数值, 'text': 文本}"""
        k = self.kind
        try:
            if k == "cellis":
                return self._cellis(value)
            if k == "top10":
                return self._top(value, ctx)
            if k == "containstext":
                want = self._rule_text()
                return bool(want) and want.casefold() in str(
                    value if value is not None else "").casefold()
            if k == "notcontainstext":
                want = self._rule_text()
                return bool(want) and want.casefold() not in str(
                    value if value is not None else "").casefold()
            if k in ("beginswith", "endswith"):
                want = self._rule_text()
                s = str(value if value is not None else "").casefold()
                return bool(want) and (s.startswith(want.casefold())
                                       if k == "beginswith"
                                       else s.endswith(want.casefold()))
            if k == "expression":
                return self._expr(value, ctx)
        except Exception:
            return False
        return False

    def _rule_text(self):
        t = self.text
        return str(getattr(t, "strip", None) or getattr(t, "value", "")
                   or t or "")

    def _num(self, s):
        try:
            return float(str(s).strip().lstrip("="))
        except Exception:
            return None

    def _cellis(self, value):
        if isinstance(value, str) and value.startswith("#"):
            return False
        v = _as_num(value)
        if v is None:
            return False
        fs = [self._num(x) for x in self.formulas]
        fs = [x for x in fs if x is not None]
        if not fs:
            return False
        a = fs[0]
        b = fs[1] if len(fs) > 1 else None
        op = self.op
        if op == "between" and b is not None:
            return min(a, b) <= v <= max(a, b)
        if op == "notbetween" and b is not None:
            return not (min(a, b) <= v <= max(a, b))
        if op == "greaterthan":
            return v > a
        if op == "greaterthanorequal":
            return v >= a
        if op == "lessthan":
            return v < a
        if op == "lessthanorequal":
            return v <= a
        if op == "equal":
            return abs(v - a) < 1e-9
        if op == "notequal":
            return abs(v - a) >= 1e-9
        return False

    def _top(self, value, ctx):
        v = _as_num(value)
        if v is None:
            return False
        vals = ctx.get("values") or []
        if not vals:
            return False
        n = len(vals)
        k = max(1, int(round(n * self.rank / 100.0))) if self.percent \
            else max(1, self.rank)
        ranked = sorted(vals, reverse=not self.bottom)
        k = min(k, len(ranked))
        cut = ranked[k - 1]
        return v >= cut if not self.bottom else v <= cut

    def _expr(self, value, ctx):
        """公式型规则：只认 =$G3>0、=AND($G3>0,$H3<5) 这类自己跟常量比。

        遇到引用别的单元格、函数套函数的（比如 =MOD(ROW(),2)=0），认不出来
        就当不命中 —— 画错颜色比不画颜色更容易误导人。
        """
        f = (self.formulas or [""])[0].lstrip("=").strip()
        v = _as_num(value)
        if not f or v is None:
            return False
        m = re.match(r"(AND|OR)\((.*)\)$", f, re.I)
        if m:
            got = [_expr_one(v, p) for p in _split_args(m.group(2))]
            return all(got) if m.group(1).upper() == "AND" else any(got)
        return _expr_one(v, f)


_EXPR_CMP = re.compile(r"^\$?[A-Za-z]{1,3}\$?\d+\s*(>=|<=|<>|>|<|=)\s*(-?[\d.]+)$")


def _expr_one(v, expr):
    """单条 "=$G3>0" 形式的判断；引用别的格子的比分认不出，返回 False。"""
    m = _EXPR_CMP.match(str(expr or "").strip())
    if not m:
        return False
    try:
        return _cmp(v, m.group(1), float(m.group(2)))
    except Exception:
        return False


def _split_args(s):
    out, depth, cur = [], 0, ""
    for ch in s:
        if ch == "," and depth == 0:
            out.append(cur)
            cur = ""
            continue
        if ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
        cur += ch
    if cur:
        out.append(cur)
    return out


def _cmp(a, op, b):
    if op == ">":
        return a > b
    if op == ">=":
        return a >= b
    if op == "<":
        return a < b
    if op == "<=":
        return a <= b
    if op in ("=", "=="):
        return abs(a - b) < 1e-9
    if op == "<>":
        return abs(a - b) >= 1e-9
    return False


def _as_num(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        s = v.strip().replace(",", "")
        if not s or s.startswith("#"):
            return None
        try:
            return float(s)
        except ValueError:
            return None
    return None


def _cf_map(ws, palette, log=None):
    """{(row, col): [_Rule, ...]}，按 sqref 展开成逐格规则。"""
    out = {}
    unsupported = set()
    try:
        items = list(ws.conditional_formatting)
    except Exception:
        return out
    for cf in items:
        rules = [_Rule(r, palette) for r in cf.rules]
        for rng in str(cf.sqref).split():
            box = parse_range(rng)
            if not box:
                continue
            for rr in range(box[0], box[2] + 1):
                for cc in range(box[1], box[3] + 1):
                    out.setdefault((rr, cc), []).extend(rules)
    return out, unsupported


# ---------------------------------------------------------------- 区域解析

def parse_range(text, ws=None):
    """'A1:J21' / 'M1' / 'A:J' / ''（空=整张已用区域）→ (r1,c1,r2,c2)。"""
    from openpyxl.utils import column_index_from_string, range_boundaries
    t = str(text or "").strip().upper().replace("$", "")
    if not t:
        if ws is None:
            return None
        return (1, 1, max(1, ws.max_row), max(1, ws.max_column))
    try:
        if ":" not in t:
            t = t + ":" + t
        # range_boundaries 给的是 (min_col, min_row, max_col, max_row)，
        # 本模块统一用 (row1, col1, row2, col2)，这里必须倒过来，
        # 否则行列互换、画出来整片空白（踩过）。
        c1, r1, c2, r2 = range_boundaries(t)
        return (r1, c1, r2, c2)
    except Exception:
        m = re.fullmatch(r"([A-Z]{1,3})(\d+)?(?::([A-Z]{1,3})(\d+)?)?", t)
        if not m:
            return None
        c1 = column_index_from_string(m.group(1))
        r1 = int(m.group(2) or 1)
        c2 = column_index_from_string(m.group(3)) if m.group(3) else c1
        r2 = int(m.group(4) or (ws.max_row if ws is not None else r1))
        return (r1, c1, r2, c2)


def describe(sheet, cell_range):
    return f"{sheet}!{cell_range}"


# ---------------------------------------------------------------- 主绘制

def _col_dims(ws):
    """{列号: ColumnDimension}，把跨列的宽度定义展开。

    xlsx 里连续同宽的列会写成一条 ``<col min="4" max="5" hidden="1"/>``，
    openpyxl 只给区间**第一列**建对象，``column_dimensions['E']`` 取不到东西。
    照它逐列查就会把 E 列当成「没设置过 = 默认宽」，于是把本该隐藏的列
    也画出来，整张表和 Excel 差一列（踩过）。
    """
    out = {}
    try:
        for d in ws.column_dimensions.values():
            lo = getattr(d, "min", None)
            hi = getattr(d, "max", None)
            if not lo:
                continue
            for i in range(int(lo), int(hi or lo) + 1):
                out[i] = d
    except Exception:
        pass
    return out


def _mdw(ws):
    """Excel 换算列宽用的「最大数字宽」（MDW），1:1 像素。

    取决于工作簿默认字体：宋体 11 → 8，Calibri 11 → 7，微软雅黑 10 → 8。
    拿默认字体实测最准 —— 写死一个值，遇到不是 Calibri 的模板整张图会窄/
    宽 1px×列数，看着就是「没对齐」。
    """
    name, size = None, 11.0
    try:
        f = ws.parent._fonts[0]
        name, size = f.name, float(f.sz or 11)
    except Exception:
        pass
    try:
        ft = _load_font(name, size * _PX_PER_PT, False)
        return max(6.0, float(ft.getlength("0")))
    except Exception:
        return _DIGIT_W


def _col_px(ws, idx, scale, dims=None, mdw=None):
    dims = _col_dims(ws) if dims is None else dims
    mdw = _mdw(ws) if mdw is None else mdw
    d = dims.get(idx)
    if d is not None:
        if getattr(d, "hidden", False):
            return 0
        w = d.width if d.width else (
            ws.sheet_format.defaultColWidth or _DEFAULT_COL_W)
    else:
        w = ws.sheet_format.defaultColWidth or _DEFAULT_COL_W
    px = ((256.0 * float(w) + int(128.0 / mdw)) / 256.0) * mdw
    return max(0, int(px * scale))


def _row_px(ws, idx, scale):
    d = ws.row_dimensions.get(idx)
    if d is not None:
        if getattr(d, "hidden", False):
            return 0
        h = d.height if d.height else (
            ws.sheet_format.defaultRowHeight or _DEFAULT_ROW_H)
    else:
        h = ws.sheet_format.defaultRowHeight or _DEFAULT_ROW_H
    return max(0, int(round(h * _PX_PER_PT * scale)))


_BORDER_W = {"hair": 1, "thin": 1, "dotted": 1, "dashed": 1, "medium": 2,
             "double": 3, "thick": 3, "slantDashDot": 1,
             "mediumDashed": 2, "mediumDashDot": 2, "mediumDashDotDot": 2,
             "dashDot": 1, "dashDotDot": 1}


def _draw_border(draw, box, side, color, style, scale):
    if side is None or style in (None, "", "none"):
        return
    w = max(1, int(round(_BORDER_W.get(style, 1) * scale)))
    x0, y0, x1, y1 = box
    if style == "double":
        draw.rectangle([x0, y0, x1, y1], outline=color, width=w)
        return
    if side == "left":
        draw.line([x0, y0, x0, y1], fill=color, width=w)
    elif side == "right":
        draw.line([x1, y0, x1, y1], fill=color, width=w)
    elif side == "top":
        draw.line([x0, y0, x1, y0], fill=color, width=w)
    elif side == "bottom":
        draw.line([x0, y1, x1, y1], fill=color, width=w)


def _wrap_lines(draw, text, font, max_w):
    """按像素宽度折行（中文按字切，英文优先按空格）。"""
    if not text:
        return [""]
    lines, cur = [], ""
    for ch in text:
        if ch == "\n":
            lines.append(cur)
            cur = ""
            continue
        if draw.textlength(cur + ch, font=font) <= max_w or not cur:
            cur += ch
        else:
            lines.append(cur)
            cur = ch
    lines.append(cur)
    return lines


def autofit_heights(ws, styles, widths, heights, merged, scale, log=None):
    """按内容把行高撑开（只增不减），返回撑开过的行数。

    为什么要这个：模板里很多行是手设的固定行高（``customHeight=1``），
    里面塞的是几十上百字的说明文字 + 自动换行。Excel 自己不会给固定行高
    的格子做自适应，我们照着画出来就是「文字压在下一行上、看着缺一半」。
    截图是为了让人看懂，所以这里按实际折行结果把行撑高：

    - 单行格子：这一行不够就加高这一行；
    - 合并区（跨多行）：整块高度不够就把差的那点平摊到块内各行
      （Excel 对合并单元格永远不自适应，光靠它读不出该多高）。

    只在画到的那片区域里算，撑高不会影响别的行。
    """
    if not widths or not heights:
        return 0
    probe = ImageDraw.Draw(Image.new("RGB", (1, 1)))
    need = {}            # (r1,c1,r2,c2) → 该块需要多高（像素）
    for (r, c), st in styles.items():
        cell = ws.cell(r, c)
        text = format_value(cell.value, st["fmt"])
        if not text:
            continue
        blk = merged.get((r, c)) or (r, c, r, c)
        if blk[:2] != (r, c):
            continue                     # 合并区只看左上角那一格
        avail_w = sum(widths.get(cc, 0) for cc in range(blk[1], blk[3] + 1))
        pad = max(2, int(round(3 * scale)))
        avail_w -= pad * 2
        if avail_w <= 1:
            continue
        font = _load_font(st["font"], st["size"] * _PX_PER_PT * scale,
                          st["bold"])
        if st["wrap"]:
            lines = _wrap_lines(probe, text, font, avail_w)
            if len(lines) <= 1 and "\n" not in text:
                continue        # 一行就放得下：行高照原样，别把数据行全撑高
        else:
            if "\n" not in text:
                continue        # 不自动换行的单行文字 Excel 也不撑行高
            lines = text.split("\n")
        ascent, descent = font.getmetrics()
        need[blk] = max(need.get(blk, 0),
                        (ascent + descent) * len(lines) + pad * 2)

    cap = int(round(409.5 * _PX_PER_PT * scale))     # Excel 行高上限 409.5pt
    grown = 0
    for blk, want in need.items():
        r1_, c1_, r2_, c2_ = blk
        rows = [r for r in range(r1_, r2_ + 1) if r in heights]
        if not rows:
            continue
        have = sum(heights[r] for r in rows)
        if want <= have:
            continue
        if len(rows) == 1:
            heights[rows[0]] = min(cap, want)
            grown += 1
            continue
        # 合并区：差额平摊（余数给最后一行，保证总数够）
        diff = want - have
        room = [r for r in rows if heights[r] < cap]
        if not room:
            continue
        per = diff // len(room)
        for i, r in enumerate(room):
            add = per if i < len(room) - 1 else diff - per * (len(room) - 1)
            heights[r] = min(cap, heights[r] + max(0, add))
        grown += 1
    if grown and log:
        log(f"  行高按内容撑开了 {grown} 处（说明文字多的行不再被压扁）")
    return grown


def _need_slice(src):
    """要不要先裁一份只含目标 sheet 的副本再读。

    成品表整本 6~10 MB（受理那张 6 万多行），openpyxl 全量加载 20 多秒；
    裁掉无关 sheet 后只剩几十 KB，秒开。文件本来就小就没必要折腾。
    """
    try:
        import send_book
        names = send_book.list_sheets(src)
    except Exception:
        return False
    try:
        size = os.path.getsize(src)
    except OSError:
        return False
    return len(names) > 1 or size > 1_500_000


def render_region(src, sheet, cell_range, out_path, scale=2.0, log=print,
                  pre_slice=True):
    """把 ``src`` 里 ``sheet!cell_range`` 画成 PNG，返回图片路径。"""
    import openpyxl
    if not os.path.isfile(src):
        raise RuntimeError(f"看不到要画的表：{src}")

    work, tmp_slice = src, None
    if pre_slice and _need_slice(src):
        try:
            import send_book
            tmp_slice = send_book.slice_sheets(src, [sheet], log=log)
            work = tmp_slice
        except Exception as e:      # 裁失败不影响结果，慢一点也要画出来
            if log:
                log(f"（跳过裁剪副本：{e}）")
            work, tmp_slice = src, None

    wb = openpyxl.load_workbook(work, data_only=True)
    try:
        if sheet not in wb.sheetnames:
            raise RuntimeError(f"[{os.path.basename(src)}] 里没有 sheet "
                               f"[{sheet}]，可用: {wb.sheetnames}")
        ws = wb[sheet]
        box = parse_range(cell_range, ws)
        if not box:
            raise RuntimeError(f"区域写法看不懂：{cell_range}（要写成 A1:J21）")
        r1, c1, r2, c2 = box
        r2 = min(r2, max(r1, ws.max_row))
        c2 = min(c2, max(c1, ws.max_column))

        palette = _theme_palette(wb)
        cf_map, _ = _cf_map(ws, palette)

        # 合并区：左上角带值，区域内其余格子不画线
        merged = {}
        for mr in ws.merged_cells.ranges:
            if mr.max_row < r1 or mr.min_row > r2:
                continue
            if mr.max_col < c1 or mr.min_col > c2:
                continue
            for rr in range(mr.min_row, mr.max_row + 1):
                for cc in range(mr.min_col, mr.max_col + 1):
                    merged[(rr, cc)] = (mr.min_row, mr.min_col,
                                        mr.max_row, mr.max_col)

        def anchor(r, c):
            return merged.get((r, c), (r, c, r, c))

        # 尺寸
        dims = _col_dims(ws)
        mdw = _mdw(ws)
        widths = {c: _col_px(ws, c, scale, dims, mdw)
                  for c in range(c1, c2 + 1)}
        heights = {r: _row_px(ws, r, scale) for r in range(r1, r2 + 1)}

        # 条件格式求值需要的「区域内数值」
        area_vals = {}
        for (rr, cc), rules in cf_map.items():
            vals = [v for v in (_as_num(ws.cell(rr, cc).value)
                                for rr2, cc2 in [(rr, cc)]) if v is not None]
            area_vals[(rr, cc)] = vals
        for cf in ws.conditional_formatting:
            b = parse_range(str(cf.sqref).split()[0], ws) if cf.rules else None
            if not b:
                continue
            vals = []
            for rr in range(b[0], min(b[2], ws.max_row) + 1):
                for cc in range(b[1], min(b[3], ws.max_column) + 1):
                    v = _as_num(ws.cell(rr, cc).value)
                    if v is not None:
                        vals.append(v)
            for rr in range(b[0], min(b[2], ws.max_row) + 1):
                for cc in range(b[1], min(b[3], ws.max_column) + 1):
                    area_vals[(rr, cc)] = vals

        # ---- 1. 填充
        styles = {}
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                cell = ws.cell(r, c)
                f = cell.font
                fill = None
                try:
                    if cell.fill is not None and cell.fill.patternType == "solid":
                        fill = _color_of(cell.fill.fgColor, palette)
                except Exception:
                    fill = None
                font_color = _color_of(getattr(f, "color", None), palette)
                st = {
                    "fill": fill,
                    "fg": font_color or (0, 0, 0),
                    "bold": bool(getattr(f, "b", False)),
                    "italic": bool(getattr(f, "i", False)),
                    "font": getattr(f, "name", None) or "微软雅黑",
                    "size": float(getattr(f, "sz", 11) or 11),
                    "fmt": cell.number_format or "General",
                    "halign": (cell.alignment.horizontal or "general"),
                    "valign": (cell.alignment.vertical or "bottom"),
                    "wrap": bool(cell.alignment.wrap_text),
                }
                # 条件格式叠加
                for rule in (cf_map.get((r, c)) or []):
                    if rule.hit(cell.value, {"values": area_vals.get((r, c))}):
                        if rule.fill:
                            st["fill"] = rule.fill
                        if rule.font:
                            st["fg"] = rule.font
                        if rule.bold is not None:
                            st["bold"] = rule.bold
                        if rule.italic is not None:
                            st["italic"] = rule.italic
                        if rule.stop:
                            break
                styles[(r, c)] = st

        # ---- 1.5 行高按内容撑开（说明文字多的表不再被压扁/截断）
        grown = autofit_heights(ws, styles, widths, heights, merged, scale,
                                log=log)

        xs, w_acc = {}, 0
        for c in range(c1, c2 + 1):
            xs[c] = w_acc
            w_acc += widths[c]
        ys, h_acc = {}, 0
        for r in range(r1, r2 + 1):
            ys[r] = h_acc
            h_acc += heights[r]
        W = max(1, w_acc)
        H = max(1, h_acc)

        img = Image.new("RGB", (W, H), (255, 255, 255))
        draw = ImageDraw.Draw(img)

        def cell_box(r, c):
            ar, ac, br, bc = anchor(r, c)
            x0 = xs.get(ac, xs.get(c, 0))
            y0 = ys.get(ar, ys.get(r, 0))
            x1 = xs.get(bc, xs.get(c, 0)) + widths.get(bc, 0)
            y1 = ys.get(br, ys.get(r, 0)) + heights.get(br, 0)
            return x0, y0, x1, y1

        # ---- 1. 填充
        for (r, c), st in styles.items():
            if st["fill"]:
                draw.rectangle(cell_box(r, c), fill=st["fill"])

        # ---- 2. 边框（合并区内部不画）
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                cell = ws.cell(r, c)
                b = cell.border
                x0, y0, x1, y1 = cell_box(r, c)
                a = anchor(r, c)
                # 左边：合并区内部（同一合并块）跳过
                if not (merged.get((r, c)) and merged.get((r, c - 1))
                        == merged.get((r, c))) and not (a[1] < c):
                    _draw_border(draw, (x0, y0, x1, y1), "left",
                                 _color_of(b.left.color, palette) or (0, 0, 0),
                                 b.left.style, scale)
                if not (merged.get((r, c)) and merged.get((r, c + 1))
                        == merged.get((r, c))) and not (a[3] > c):
                    _draw_border(draw, (x0, y0, x1, y1), "right",
                                 _color_of(b.right.color, palette) or (0, 0, 0),
                                 b.right.style, scale)
                if not (merged.get((r, c)) and merged.get((r - 1, c))
                        == merged.get((r, c))) and not (a[0] < r):
                    _draw_border(draw, (x0, y0, x1, y1), "top",
                                 _color_of(b.top.color, palette) or (0, 0, 0),
                                 b.top.style, scale)
                if not (merged.get((r, c)) and merged.get((r + 1, c))
                        == merged.get((r, c))) and not (a[2] > r):
                    _draw_border(draw, (x0, y0, x1, y1), "bottom",
                                 _color_of(b.bottom.color, palette) or (0, 0, 0),
                                 b.bottom.style, scale)

        # ---- 3. 文字（合并区只画左上角那一格的值）
        clipped = 0
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                blk = merged.get((r, c))
                if blk and (blk[0], blk[1]) != (r, c):
                    continue
                st = styles.get((r, c))
                if not st:
                    continue
                cell = ws.cell(r, c)
                text = format_value(cell.value, st["fmt"])
                if not text:
                    continue
                x0, y0, x1, y1 = cell_box(r, c)
                if x1 - x0 <= 0 or y1 - y0 <= 0:
                    continue        # 隐藏列/隐藏行：Excel 里也看不见，不画
                pad = max(2, int(round(3 * scale)))
                font = _load_font(st["font"], st["size"] * _PX_PER_PT * scale,
                                  st["bold"])
                color = st["fg"]
                avail = max(1, (x1 - x0) - pad * 2)
                lines = _wrap_lines(draw, text, font, avail) if st["wrap"] \
                    else [text]
                ascent, descent = font.getmetrics()
                lh = ascent + descent
                total = lh * len(lines)
                va = st["valign"]
                if va == "top":
                    ty = y0 + pad
                elif va in ("center", "middle"):
                    ty = y0 + ((y1 - y0) - total) / 2
                else:                       # bottom / justify
                    ty = y1 - pad - total
                ty = max(y0 + 1, ty)
                ha = st["halign"]
                for line in lines:
                    lw = draw.textlength(line, font=font)
                    if ha == "center":
                        tx = x0 + ((x1 - x0) - lw) / 2
                    elif ha == "right":
                        tx = x1 - pad - lw
                    elif ha in ("left", "justify"):
                        tx = x0 + pad
                    else:                   # general：数字靠右、文本靠左
                        tx = (x1 - pad - lw) if isinstance(cell.value, (int, float)) \
                            else (x0 + pad)
                    tx = max(x0 + 1, tx)
                    # 行高已经按内容撑过了；万一撞上 Excel 的 409pt 上限还是
                    # 装不下，就别把字压到下一行去（那才是「看着缺一块」）
                    if ty + lh > y1 + 1:
                        clipped += 1
                        break
                    draw.text((tx, ty), line, font=font, fill=color)
                    ty += lh

        os.makedirs(os.path.dirname(os.path.abspath(out_path)) or ".",
                    exist_ok=True)
        img.save(out_path, "PNG", optimize=True)
        if clipped and log:
            log(f"  提示：有 {clipped} 行文字没放下（行高已到 Excel 上限 409pt），"
                f"要么把列拉宽、要么把这段话拆成几个格子")
        if log:
            log(f"已绘制 {sheet}!{cell_range} → {os.path.basename(out_path)}"
                f"（{W}×{H}px，纯代码绘制，未启动 Excel）")
        return out_path
    finally:
        try:
            wb.close()
        except Exception:
            pass
        if tmp_slice:
            try:
                os.remove(tmp_slice)
            except OSError:
                pass


def render_all(src, specs, out_dir, scale=2.0, log=print, stamp=""):
    """按界面的 images 配置批量画，返回生成的文件列表（顺序与配置一致）。

    同一张 sheet 上的多个区域只裁一次副本，别每张图都把整本重读一遍。
    """
    os.makedirs(out_dir, exist_ok=True)
    out, errs = [], []
    cut = {}
    try:
        small = not _need_slice(src)
        for spec in specs:
            name = str(spec.get("name") or "截图.png")
            if not name.lower().endswith(".png"):
                name = os.path.splitext(name)[0] + ".png"
            path = os.path.join(out_dir, f"{stamp}{name}")
            sh = str(spec.get("sheet") or "").strip()
            use = src
            if sh and not small:
                if sh not in cut:
                    try:
                        import send_book
                        cut[sh] = send_book.slice_sheets(src, [sh], log=log)
                    except Exception as e:
                        if log:
                            log(f"（裁剪副本没做成，直接读原表：{e}）")
                        cut[sh] = None
                use = cut[sh] or src
            try:
                render_region(use, sh, spec.get("range"), path,
                              scale=scale, log=log, pre_slice=False)
            except Exception as e:
                errs.append(f"{spec.get('name')}: {e}")
                if log:
                    log(f"【绘制失败】{spec.get('name')}: {e}")
                continue
            out.append(path)
    finally:
        for p in cut.values():
            if p:
                try:
                    os.remove(p)
                except OSError:
                    pass
    if errs and not out:
        raise RuntimeError("截图全部失败：" + "；".join(errs))
    if errs and log:
        log(f"有 {len(errs)} 张没画出来，其它 {len(out)} 张正常")
    return out
