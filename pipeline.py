# -*- coding: utf-8 -*-
"""
后台流水线：解压 → 加载 → 筛选 → 类型转换 → 列映射校验 → 写通报表 → 截图
====================================================================
不依赖任何界面代码，可单独跑，也可被 PyQt6 主界面用 QThread 调用。

两种写入引擎（config 的 template.engine，默认 auto）：
- xlwings : 需要本机装有 MS Excel。全保真 + 公式重算 + FillDown，首选。
- xml     : 不需要 Excel。直接置换工作簿内目标 sheet 的 <sheetData>，
            其余部件（样式/图片/WPS单元格图片/其他 sheet）原样字节拷贝，
            公式按行翻译写出，打开时自动重算。适合只有 WPS 的机器。

写入配置（config.json 的 template.sheets，每一项写一个 sheet）：
  sheet                目标 sheet 名（必填，界面下拉选择）
  start_col            数据起始列：列字母("M") / 列号(13) / 表头名称
  columns              写入哪些列、按什么顺序（列名列表）；空 = 数据全部列
  header_row           表头所在行（默认 1）
  write_header         是否把列名写进表头行（默认 True）
  formula_cols         公式列（数据列前面那些带公式的列）：列字母/列号/表头名
                       → 自动从公式模板行向下填充到数据最后一行，
                         并清掉数据区下方残留的旧公式
  formula_template_row 公式模板行（默认 = 表头行 + 1）
  text_cols            需要设文本格式(@)的列：列名 / 块内序号(1起) / 列字母
  full_replace         全量替换这些列（默认 True）：写入前把旧内容清空
  overwrite_template   是否连同模板一起保存（默认 False，只出成品）

数据配置（config.json 的 type_convert，仅对 CSV 等全文本源生效）：
  date_cols   按日期解析的列名（解析失败按原样保留并告警）
  number_cols 按数值转换的列名（前导零数字串保护为文本，如 0138...）
"""

import glob
import json
import os

import path_probe
import re
import shutil
import subprocess
import tempfile
import threading
import time
import uuid
import zipfile
from datetime import datetime, timedelta
from fnmatch import fnmatch
from xml.sax.saxutils import escape

import pandas as pd
import pythoncom
import win32api
import win32event
from openpyxl.utils import column_index_from_string, get_column_letter

from zip_extractor import extract_zip, pick_table_file

from xml.sax.saxutils import unescape as _xml_unescape

try:
    import xlwings as xw
except ImportError:  # 没装 xlwings → 只能走 XML 引擎
    xw = None

CLIP_MUTEX_NAME = "Excel_CopyPicture_Clipboard_Mutex"

# 从 15- 项目消费端反推的制作表列要求（差一个列名就 KeyError，写死校验）
REQUIRED_COLUMNS = {
    "当日应装工单": [
        "区县", "工单编号", "流程分类", "工单标题", "归档时间", "最后一次改约时间",
        "在线预约安装时间", "客户期望安装时间", "业务受理时间", "宽带账号", "网格ID",
        "网格名称", "预约上门时间（在线公司）", "首约安装时间", "小区名称", "派单人",
        "派单部门", "装维人员姓名", "装维人员工号", "挂断原因",
        "当日装维是否使用号码盾联系用户", "最近一次挂断原因",
        "最近一次当日装维是否使用号码盾联系用户", "全球通用户等级",
    ],
    "FTTR、XGPON今日应装工单量": [
        "工单编号", "工单标题", "宽带账号", "归档时间", "业务受理时间",
        "客户期望安装时间", "最后一次改约时间", "当前状态", "区县", "小区",
        "受理部门", "营业员", "营业员联系电话", "装维人员", "装维人员账号",
        "关联PON口类型", "套餐描述", "全球通标识",
    ],
    "装维报备": ["报备账号", "报备原因", "备注", "原因分类"],
}


class PipelineError(Exception):
    pass


class SkipRun(Exception):
    """本次不执行（不是错误）：如定时任务发现压缩包还没更新。"""
    pass


# ---------------------------------------------------------------- 原始表定位

ZIP_STATE_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                              ".zip_state.json")

# 来源类型：zip=压缩包（解压后取表格）；table=直接表格文件（不解压）
SOURCE_ZIP = "zip"
SOURCE_TABLE = "table"
ZIP_EXTS = (".zip",)
# 能直接读的表格格式（网页导出常见 xlsx / xls / csv；xlsm 是带宏的 xlsx）
TABLE_EXTS = (".xlsx", ".xlsm", ".xls", ".csv", ".tsv")
# 文件名过滤里的多值分隔符（空格不拆：中文文件名里常带空格）
_MULTI_SEPS = ("\n", "\r", "\t", "|", ";", "；", ",", "，")


def norm_source_type(value):
    """来源类型归一：只认 zip / table，其它值（老配置没这个键）按 zip。"""
    v = str(value or "").strip().lower()
    return SOURCE_TABLE if v == SOURCE_TABLE else SOURCE_ZIP


def source_exts(source_type):
    """该来源类型允许的扩展名。"""
    return TABLE_EXTS if norm_source_type(source_type) == SOURCE_TABLE else ZIP_EXTS


def source_label(source_type):
    """给人看的叫法（日志 / 提示框里用）。"""
    return "表格文件" if norm_source_type(source_type) == SOURCE_TABLE \
        else "压缩包"


def _split_multi(text):
    """'a|b,c，d;e' → ['a','b','c','d','e']（去空）。"""
    s = str(text or "")
    for sep in _MULTI_SEPS:
        s = s.replace(sep, "|")
    return [t.strip() for t in s.split("|") if t.strip()]


def name_matches(base, name_contains):
    """文件名模糊匹配。

    - 留空 → 全部算匹配
    - 支持通配符 ``*`` ``?``：``家客*.zip`` / ``*通报*``
    - 多个关键词用 ``|`` ``;`` ``,`` 分隔，**任一命中即算匹配**（OR）
    - 不区分大小写；不含通配符时按「包含」匹配
    """
    expr = str(name_contains or "").strip()
    if not expr:
        return True
    name = str(base or "").lower()
    for token in _split_multi(expr):
        t = token.lower()
        if any(ch in t for ch in "*?[]"):
            if fnmatch(name, t) or fnmatch(name, f"*{t}*"):
                return True
        elif t in name:
            return True
    return False


def build_patterns(pattern, source_type):
    """文件名过滤框 → glob 模式列表。

    - 空 → 按来源类型给默认（压缩包 *.zip，表格 *.xlsx/*.xls/*.csv/*.tsv）
    - 写全了扩展名（``*.zip`` / ``家客*.csv``）→ 原样用
    - 只写关键字（``家客工单``）→ 自动当 ``*家客工单*``，即模糊匹配
    - 扩展名不属于当前来源类型（切到表格后还留着 ``*.zip``）→ 丢掉，
      全部丢掉就回落到默认值，不会因为改了一个下拉就找不到文件
    """
    exts = source_exts(source_type)
    out = []
    for token in _split_multi(pattern):
        ext = os.path.splitext(token)[1].lower()
        if ext in exts:
            out.append(token)
        elif not ext:
            out.append(f"*{token}*")
    if not out:
        out = [f"*{e}" for e in exts]
    return out


def _scan_files(folder, recursive=False, log=print):
    """列出 folder 下的候选文件（recursive=True 连子文件夹一起）。

    子文件夹里的临时/缓存目录（``.xxx``、``__pycache__``、``*_extracted``）
    直接跳过：那是我们自己解压出来的中间产物，不该被当成新数据。
    """
    out = []
    if recursive:
        for root, dirs, names in os.walk(folder):
            dirs[:] = [d for d in dirs
                       if not d.startswith(".")
                       and d != "__pycache__"
                       and not d.lower().endswith("_extracted")]
            for n in names:
                out.append(os.path.join(root, n))
    else:
        try:
            with os.scandir(folder) as it:
                for e in it:
                    try:
                        if e.is_file():
                            out.append(e.path)
                    except OSError:
                        continue
        except OSError as e:
            log(f"读取文件夹失败: {e}")
    return out


def find_latest_source(folder, source_type=SOURCE_ZIP, pattern="",
                       name_contains="", min_age_sec=10, log=print,
                       recursive=False):
    """在 folder 里找「最新的」来源文件（按修改时间）。

    定时运行就靠这个，不用手动选文件。返回 (路径, 说明文本)；
    找不到返回 (None, 原因)。

    - source_type   zip=只认压缩包 / table=只认表格文件（xlsx/xls/csv…）
    - pattern       文件名通配，可多段（``家客*.zip|*.csv``）
    - name_contains 文件名模糊匹配（``家客|装机``、``*导出*``）
    - min_age_sec   太新的文件跳过：网页刚下载一半的包 mtime 很新，
                    等它落盘稳定再处理，避免解压一半报「文件损坏」
    - recursive     True = 连子文件夹一起找（下载工具常按日期建子目录）
    """
    label = source_label(source_type)
    where = "文件夹（含子文件夹）" if recursive else "文件夹"
    if not folder:
        return None, f"未指定{label}{where}"
    # 网络盘（Z: / \\服务器\共享）断线时 os.path.isdir 会一直阻塞到 SMB 超时，
    # 跑批会「没反应」好几分钟。path_probe 会给个上限，连不上就说清是连不上。
    hit = path_probe.isdir(folder)
    if hit is None:
        return None, (f"{label}文件夹现在连不上"
                      f"（{path_probe.slow_root_note(folder)}），"
                      f"确认网盘/共享盘已连接再跑: {folder}")
    if not hit:
        return None, f"{label}文件夹不存在: {folder}"

    exts = source_exts(source_type)
    pats = build_patterns(pattern, source_type)
    seen, cands = set(), []

    # 带目录的 pattern（绝对路径 / sub/*.zip）单独 glob，
    # 其余按文件名通配匹配（支持子文件夹扫描）
    def _has_dir(p):
        return os.path.isabs(p) or "/" in p or "\\" in p

    dir_pats = [p for p in pats if _has_dir(p)]
    name_pats = [p for p in pats if not _has_dir(p)]

    files = []
    for pat in dir_pats:
        p = pat if os.path.isabs(pat) else os.path.join(folder, pat)
        files.extend(f for f in glob.glob(p) if os.path.isfile(f))
    files.extend(_scan_files(folder, recursive=recursive, log=log))

    for f in files:
        key = os.path.abspath(f)
        if key in seen:
            continue
        seen.add(key)
        if os.path.splitext(f)[1].lower() not in exts:
            continue
        # 跳过解压目录里的临时文件、Office 锁文件等
        base = os.path.basename(f)
        if base.startswith("~$") or base.startswith("."):
            continue
        if not name_matches(base, name_contains):
            continue
        # 只配了目录型 pattern 时（name_pats 为空），不按文件名再卡一次
        if name_pats and not any(fnmatch(base.lower(), p.lower())
                                 for p in name_pats):
            continue
        try:
            st = os.stat(f)
        except OSError:
            continue
        if st.st_size <= 0:
            log(f"跳过空文件（可能还在下载）: {base}")
            continue
        cands.append((st.st_mtime, st.st_size, f))

    if not cands:
        hint = "、".join(pats[:4])
        extra = f"（文件名还要包含 {name_contains}）" if name_contains else ""
        return None, f"{where}里没有匹配 {hint} 的{label}{extra}"
    cands.sort(reverse=True)
    now = time.time()
    # 从头往后找第一个「落盘已稳定」的文件
    for mtime, size, f in cands:
        age = now - mtime
        if min_age_sec and age < min_age_sec:
            log(f"跳过刚生成 {age:.0f}s 的{label}（可能还在下载）: "
                f"{os.path.basename(f)}")
            continue
        # 子文件夹里的文件把相对路径也带上，日志里能看出是从哪儿取的
        try:
            rel = os.path.relpath(f, folder)
            shown = os.path.basename(f) if os.path.dirname(rel) in ("", ".") \
                else rel
        except Exception:
            shown = os.path.basename(f)
        desc = (f"{shown}（"
                f"{time.strftime('%Y-%m-%d %H:%M:%S', time.localtime(mtime))}，"
                f"{size / 1024 / 1024:.1f} MB）")
        return f, desc
    return None, f"最新的{label}刚生成、还没落盘稳定，稍后再试"


def find_latest_zip(folder, pattern="*.zip", name_contains="",
                    min_age_sec=10, log=print, recursive=False):
    """兼容旧调用：只找压缩包（等价 find_latest_source(..., 'zip')）。"""
    return find_latest_source(folder, SOURCE_ZIP, pattern, name_contains,
                              min_age_sec, log, recursive=recursive)


def _load_zip_state():
    try:
        with open(ZIP_STATE_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def _save_zip_state(state):
    try:
        with open(ZIP_STATE_PATH, "w", encoding="utf-8") as f:
            json.dump(state, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def _zip_signature(path):
    st = os.stat(path)
    return {"path": os.path.abspath(path), "mtime": int(st.st_mtime),
            "size": int(st.st_size)}


def _same_as_last_run(sig):
    """这个文件上次是不是已经成功处理过（多段任务每段一个文件）。

    状态文件里 by_path 记每个源文件各一条；last 是老格式（只有一个），
    没有 by_path 的老状态文件照样能判断。
    """
    state = _load_zip_state()
    by_path = state.get("by_path") or {}
    last = by_path.get(sig["path"]) or state.get("last") or {}
    return (last.get("path") == sig["path"]
            and last.get("mtime") == sig["mtime"]
            and last.get("size") == sig["size"])


def resolve_source(zip_cfg, scheduled=False, log=print):
    """按配置解析出真正要处理的原始表文件。

    zip.mode = "folder"（默认，定时运行用）：扫 zip.dir 取最新的
             = "file"  ：用 zip.path 指定的那一个
    zip.source_type = "zip"  ：压缩包，后面还要解压
                    = "table"：直接表格文件，跳过解压

    scheduled=True 且 zip.skip_same=True 时：如果这个文件（路径+时间+大小）
    和上次成功处理的完全一样，就抛 SkipRun —— 定时任务没必要重复出一份
    一模一样的通报。

    返回 {"path": 绝对路径, "kind": "zip"|"table", "desc": 说明}
    """
    zip_cfg = zip_cfg or {}
    mode = (zip_cfg.get("mode") or "folder").lower()
    # 指定文件模式以**扩展名**为准更准：用户可能把 .xlsx 选进了压缩包任务
    src_type = norm_source_type(zip_cfg.get("source_type"))
    desc = ""
    if mode == "file":
        path = (zip_cfg.get("path") or "").strip()
        if not path:
            raise PipelineError(
                f"未指定{source_label(src_type)}"
                f"（模式为「指定单个文件」时要选一个文件）")
        if not os.path.exists(path):
            raise PipelineError(f"文件不存在: {path}")
        ext = os.path.splitext(path)[1].lower()
        kind = SOURCE_ZIP if ext in ZIP_EXTS else SOURCE_TABLE
        log(f"使用指定文件: {os.path.basename(path)}")
    else:
        folder = (zip_cfg.get("dir") or "").strip()
        recursive = bool(zip_cfg.get("recursive"))
        log(f"扫描来源文件夹: {folder or '(未设置)'}"
            f"（{source_label(src_type)}"
            f"{'，含子文件夹' if recursive else ''}）")
        # 注意：0 是合法值（不等待），不能用 `or 10` 吞掉
        age = zip_cfg.get("min_age_sec")
        age = 10 if age is None or age == "" else int(age)
        path, desc = find_latest_source(
            folder,
            source_type=src_type,
            pattern=zip_cfg.get("pattern") or "",
            name_contains=(zip_cfg.get("name_contains") or "").strip(),
            min_age_sec=age,
            log=log,
            recursive=recursive)
        if not path:
            raise PipelineError(
                f"找不到可处理的{source_label(src_type)}：{desc}")
        log(f"自动选中最新{source_label(src_type)}: {desc}")
        kind = SOURCE_ZIP if \
            os.path.splitext(path)[1].lower() in ZIP_EXTS else SOURCE_TABLE

    # 定时运行：文件没更新就跳过
    if scheduled and zip_cfg.get("skip_same"):
        sig = _zip_signature(path)
        if _same_as_last_run(sig):
            raise SkipRun(
                f"原始表未更新（{os.path.basename(path)} "
                f"{time.strftime('%Y-%m-%d %H:%M:%S', time.localtime(sig['mtime']))}），"
                "本次跳过不重复生成")
    return {"path": path, "kind": kind, "desc": desc}


def resolve_zip_path(zip_cfg, scheduled=False, log=print):
    """兼容旧调用：只返回路径（新代码请用 resolve_source，它还给 kind）。"""
    return resolve_source(zip_cfg, scheduled=scheduled, log=log)["path"]


def mark_zip_done(zip_path):
    """处理成功后记下这个文件的指纹，供 skip_same 判断（压缩包/表格通用）。

    多段任务里每段是不同文件，所以按**路径**各记一条（by_path）；
    last 保留给老版本/单文件场景读。
    """
    if not zip_path:
        return
    sig = _zip_signature(zip_path)
    state = _load_zip_state()
    by_path = state.get("by_path")
    if not isinstance(by_path, dict):
        by_path = {}
    by_path[sig["path"]] = sig
    # 只留最近 50 条，防止状态文件越滚越大
    if len(by_path) > 50:
        items = sorted(by_path.items(),
                       key=lambda kv: (kv[1] or {}).get("mtime") or 0,
                       reverse=True)[:50]
        by_path = dict(items)
    state["by_path"] = by_path
    state["last"] = sig
    state["at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    _save_zip_state(state)


# 语义更清楚的新名字（老名字留着，测试/脚本都在用）
mark_source_done = mark_zip_done


class ClipboardMutex:
    """剪贴板互斥锁，防止多脚本同时抢剪贴板截图。"""

    def __init__(self, timeout_ms=180_000):
        self.timeout_ms = timeout_ms
        self.handle = None

    def __enter__(self):
        self.handle = win32event.CreateMutex(None, False, CLIP_MUTEX_NAME)
        rc = win32event.WaitForSingleObject(self.handle, self.timeout_ms)
        if rc not in (win32event.WAIT_OBJECT_0, win32event.WAIT_ABANDONED):
            win32api.CloseHandle(self.handle)
            raise PipelineError("等待剪贴板锁超时（另一脚本占用过久）")
        return self

    def __exit__(self, exc_type, exc, tb):
        try:
            win32event.ReleaseMutex(self.handle)
        except Exception:
            pass
        win32api.CloseHandle(self.handle)


# ---------------------------------------------------------------- 数据加载与筛选

def _detect_encoding(path, sample=300_000):
    """CSV 编码嗅探：优先 utf-8，其次国标（网页导出常见 GBK/GB18030）。"""
    with open(path, "rb") as f:
        raw = f.read(sample)
    for enc in ("utf-8-sig", "utf-8"):
        try:
            raw.decode(enc)
            return enc
        except UnicodeDecodeError:
            pass
    for enc in ("gb18030", "gbk"):
        try:
            raw.decode(enc)
            return enc
        except UnicodeDecodeError:
            pass
    return "gbk"


_NUMERIC_TEXT_RE = re.compile(
    r"^[-+]?[\d,]+(\.\d+)?%?$|^\d{4}[-/年]\d{1,2}([-/月]\d{1,2}日?)?$")
HEADER_PEEK_ROWS = 25


def _cell_text(v):
    """单元格值 → 用于判断的纯文本（空/NaN 一律空串）。"""
    if v is None:
        return ""
    if isinstance(v, float) and v != v:      # NaN
        return ""
    s = str(v).strip()
    return "" if s.lower() in ("nan", "nat", "none") else s


def _is_name_cell(s):
    """像「列名」而不是「数据值」：短、且不是纯数字/日期。"""
    if not s or len(s) > 40:
        return False
    return not _NUMERIC_TEXT_RE.match(s)


def _row_is_headerish(vals):
    """这一行像不像「列名行」：≥3 个非空、都不长、大多不是数字/日期。"""
    cells = [c for c in (_cell_text(v) for v in (vals or [])) if c]
    if len(cells) < 3:
        return False              # 标题行（就一格）／空行／「查询时间段: xxx」
    if any(len(c) > 40 for c in cells):
        return False              # 长句子是说明，不是列名
    texty = sum(1 for c in cells if _is_name_cell(c))
    return texty >= max(3, int(round(len(cells) * 0.6)))


def detect_header_row(rows):
    """在前几行里找真正的表头行，返回 0-based 下标（找不到就 0）。

    WPS/系统导出的表经常压几行抬头：
        第 1 行「家客工单导出」  第 2 行空  第 3 行「查询时间段: …」
        第 4 行才是「序号 / 工单编号 / 主题 / 所属工单池 …」
    pandas 默认拿第 1 行当表头 → 列名变成「家客工单导出、Unnamed: 1…」，
    于是预筛条件用的列名、明道云匹配列全部失配，整段被判「跳过本段」。

    只在**第 1 行明显不像列名行**时才往后找 —— 正常表（第 1 行就是列名）
    一律原样返回 0，不做任何猜测。
    """
    rows = rows or []
    if not rows:
        return 0
    if _row_is_headerish(rows[0]):
        return 0
    for i, vals in enumerate(rows[1:], start=1):
        if _row_is_headerish(vals):
            return i
    return 0


def peek_source_rows(path, sheet="", limit=HEADER_PEEK_ROWS):
    """只取前 limit 行（不做表头处理），用来判断表头在第几行。

    刻意不复用 pd.read_excel：98 MB 的 .xls 读两遍会白白多花一分钟。
    xls 走 xlrd 的 on_demand（只解析要用的那张表），xlsx 走 read_only。
    """
    ext = os.path.splitext(path)[1].lower()
    try:
        if ext in (".csv", ".tsv", ".txt"):
            enc = _detect_encoding(path)
            kw = {"dtype": str, "keep_default_na": False}
            if ext == ".tsv":
                kw["sep"] = "\t"
            elif ext == ".txt":
                kw["sep"] = None
                kw["engine"] = "python"
            return pd.read_csv(path, header=None, nrows=limit,
                               encoding=enc, **kw).values.tolist()
        with open(path, "rb") as f:
            magic = f.read(4)
        if magic == b"\xd0\xcf\x11\xe0" or ext == ".xls":
            import xlrd
            book = xlrd.open_workbook(path, on_demand=True)
            try:
                names = book.sheet_names()
                sh = (book.sheet_by_name(sheet)
                      if sheet and sheet in names else book.sheet_by_index(0))
                return [sh.row_values(i) for i in range(min(limit, sh.nrows))]
            finally:
                book.release_resources()
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            ws = (wb[sheet] if sheet and sheet in wb.sheetnames
                  else wb.worksheets[0])
            return [list(r) for r in
                    ws.iter_rows(max_row=limit, values_only=True)]
        finally:
            wb.close()
    except Exception:
        return []            # 探不出来就当第 1 行是表头（老行为）


def _header_row_of(path, sheet=""):
    """返回 (表头行下标, 抬头行的前几段文字)。探不到就是 (0, [])。"""
    rows = peek_source_rows(path, sheet)
    hr = detect_header_row(rows)
    prev = []
    if hr:
        for vals in rows[:hr]:
            txt = " ".join(c for c in (_cell_text(v) for v in (vals or [])) if c)
            if txt:
                prev.append(txt)
    return hr, prev


_READ_CACHE = {}             # (路径, 修改时间, 大小, sheet, 表头行) -> DataFrame
_READ_CACHE_LOCK = threading.Lock()
_READ_CACHE_MAX = 3          # 只留最近 3 张大表，别把内存吃光
_READ_CACHE_MIN_MB = 3       # 小于这个的读一遍不到 1 秒，不值得占内存


def _read_cache_key(path, sheet, header):
    try:
        st = os.stat(path)
        return (os.path.abspath(path), st.st_mtime_ns, st.st_size,
                str(sheet or ""), int(header))
    except Exception:
        return None


def clear_read_cache():
    """清空读表缓存（换源文件 / 重跑前调一次都安全）。"""
    with _READ_CACHE_LOCK:
        _READ_CACHE.clear()


def _cache_get(key):
    if not key:
        return None
    with _READ_CACHE_LOCK:
        df = _READ_CACHE.get(key)
    return None if df is None else df.copy()


def _cache_put(key, path, df):
    if not key:
        return
    try:
        if os.path.getsize(path) < _READ_CACHE_MIN_MB * 1024 * 1024:
            return
    except Exception:
        return
    with _READ_CACHE_LOCK:
        _READ_CACHE[key] = df.copy()      # 存副本：调用方随便改，缓存不受影响
        while len(_READ_CACHE) > _READ_CACHE_MAX:
            _READ_CACHE.pop(next(iter(_READ_CACHE)))


def load_table(path, log=print, sheet=""):
    """读表格。CSV 按编码嗅探以文本读入；旧版 .xls（OLE2 魔数）用 xlrd。

    ``sheet``：源文件里的工作表名（空 = 第一个，和以前一致）。多段任务里
    一个压缩包可能带多个 sheet，每段可以各取一个。

    表头不在第 1 行时会自动找（见 detect_header_row）：WPS 导出的表常在
    上面压 3 行抬头（标题 / 空行 / 查询时间段），按第 1 行读会把列名读成
    「家客工单导出、Unnamed: 1…」，后面所有按列名找的配置全失配。
    """
    ext = os.path.splitext(path)[1].lower()
    sheet = str(sheet or "").strip()
    hr, prev = _header_row_of(path, sheet)
    if hr > 0:
        log(f"表头不在第 1 行：前 {hr} 行是导出抬头"
            f"（{' / '.join(t for t in prev if t)[:60]}），"
            f"已按第 {hr + 1} 行读列名")
    if ext in (".csv", ".tsv", ".txt"):
        if sheet:
            log(f"提示：{os.path.basename(path)} 是文本表格，没有工作表之分，"
                f"已忽略指定的 sheet [{sheet}]")
        enc = _detect_encoding(path)
        log(f"加载表格: {os.path.basename(path)} (CSV, 编码 {enc})")
        if ext == ".tsv":
            return pd.read_csv(path, encoding=enc, dtype=str, sep="\t",
                               header=hr, keep_default_na=False)
        if ext == ".txt":
            # 分隔符不明，用 python 引擎嗅探
            return pd.read_csv(path, encoding=enc, dtype=str, sep=None,
                               header=hr, engine="python",
                               keep_default_na=False)
        return pd.read_csv(path, encoding=enc, dtype=str, header=hr,
                           keep_default_na=False)
    with open(path, "rb") as f:
        magic = f.read(8)
    log(f"加载表格: {os.path.basename(path)} "
        f"({'旧版xls' if magic[:4] == b'\xd0\xcf\x11\xe0' else ext})")
    if magic[:4] == b"\xd0\xcf\x11\xe0" or ext == ".xls":
        try:
            import xlrd  # noqa: F401  旧版 .xls 必须靠它
        except ImportError:
            raise PipelineError(
                f"读不了旧版 .xls（缺少 xlrd 组件）：{os.path.basename(path)}\n"
                f"解决办法：用 Excel/WPS 打开另存为 .xlsx 再放进来，"
                f"或者装一下 xlrd（pip install xlrd）")
        df = _read_excel_sheet(path, sheet, engine="xlrd", log=log, header=hr)
        _cache_put(_read_cache_key(path, sheet, hr), path, df)
        return df
    key = _read_cache_key(path, sheet, hr)
    hit = _cache_get(key)
    if hit is not None:
        log(f"   这张表本次已经读过（{os.path.basename(path)} / {sheet}），"
            f"直接用上次的结果，省一遍读表")
        return hit
    t_read = time.time()
    try:
        df = _read_excel_sheet(path, sheet, engine=None, log=log, header=hr)
    except ImportError as e:
        raise PipelineError(
            f"读表格失败（缺少组件 {e}）：{os.path.basename(path)}\n"
            f"建议另存为 .xlsx 或 .csv 再处理")
    log(f"读表完成：{len(df)} 行 × {len(df.columns)} 列，"
        f"耗时 {time.time() - t_read:.1f} 秒")
    _cache_put(key, path, df)
    return df


_CALAMINE_OK = None          # None=没探过；True/False=探过


def calamine_usable(log=None):
    """calamine（python_calamine 的 Rust 引擎）能不能真用。

    能用就优先用它读表：**实测比 openpyxl 快 6～8 倍**
    （18 万行 × 16 列：openpyxl 151 秒 / calamine 约 5 秒；
    4 张源表逐格对比，值、列名、dtype 完全一致）。

    但打包版里它是残缺的：Nuitka 只搬了 `_python_calamine.pyd`，
    `__init__.py` 里的导出名没进去，`from python_calamine import
    CalamineWorkbook` 直接抛
        module 'python_calamine' has no attribute 'CalamineWorkbook'
    所以**不能只看 import 成不成功，要探属性**；探不到就老实回 openpyxl，
    绝不把伪可用的引擎塞给 pandas（上次就是这个坑：pandas 3.1 默认换引擎，
    12 个段一个都读不进来）。
    """
    global _CALAMINE_OK
    if _CALAMINE_OK is None:
        try:
            import python_calamine
            _CALAMINE_OK = hasattr(python_calamine, "CalamineWorkbook")
        except Exception:
            _CALAMINE_OK = False
        if log:
            log("读表引擎: " + ("calamine（快）" if _CALAMINE_OK
                              else "openpyxl（calamine 不可用，读大表会慢）"))
    return _CALAMINE_OK


def _read_engine_chain(path, engine=None):
    """读表用哪些引擎，按顺序试第一个能用的。

    **不能把引擎交给 pandas 的默认值**：pandas 3.1 起 .xlsx 的默认读引擎
    从 openpyxl 换成了 calamine，打包版里那条路是坏的，一读就报
        module 'python_calamine' has no attribute 'CalamineWorkbook'
    所以显式点名：calamine 真能用就先用（快 6～8 倍），否则 openpyxl；
    前者跑不动再退另一个（两边都兜一次）。
    """
    ext = os.path.splitext(str(path))[1].lower()
    if engine:
        first = engine
    else:
        fast = "calamine" if calamine_usable() else "openpyxl"
        if ext == ".xls":
            first = fast if fast == "calamine" else "xlrd"
        else:
            first = fast
    others = ("calamine", "openpyxl") if ext != ".xls" else ("calamine", "xlrd")
    return [first] + [e for e in others if e != first]


def _read_excel_sheet(path, sheet, engine=None, log=print, header=0):
    """读 .xls/.xlsx 的指定工作表；sheet 为空时取第一个。

    指定了但不存在时**直接报错并列出可用的**，不要悄悄读第一个 ——
    多段任务里读错 sheet 会得到一份完全不对的数据，比报错难查得多。
    """
    sheet = str(sheet or "").strip()
    base_kw = {}
    if header:
        base_kw["header"] = int(header)
    chain = _read_engine_chain(path, engine)
    last = None
    for i, eng in enumerate(chain):
        kw = dict(base_kw, engine=eng)
        try:
            if not sheet:
                return pd.read_excel(path, **kw)
            try:
                names = pd.ExcelFile(path, **kw).sheet_names
            except Exception:
                names = []          # 这个引擎开不了文件，换下一个
            if names and sheet not in names:
                raise PipelineError(
                    f"[{os.path.basename(path)}] 里没有工作表 [{sheet}]，"
                    f"可用: {names}")
            log(f"读取源表工作表: {sheet}")
            return pd.read_excel(path, sheet_name=sheet, **kw)
        except PipelineError:
            raise
        except Exception as e:
            last = e
            if i + 1 < len(chain):
                log(f"提示：用 {eng} 读表没成功（{e}），"
                    f"换 {chain[i + 1]} 再试一次")
    raise last


_INT_RE = re.compile(r"^-?\d+$")
_FLOAT_RE = re.compile(r"^-?\d*\.\d+$")


def convert_types(df, type_cfg, log=print):
    """
    按配置把文本列转成 datetime / number（网页导出的 CSV 全是文本，
    不转的话公式列算不出结果：日期比大小、VLOOKUP 匹配数字都会失效）。
    '-' / 空串是导出系统的空值占位，保持原样。
    """
    if not type_cfg:
        return df
    for col in type_cfg.get("date_cols") or []:
        if col not in df.columns:
            log(f"警告: 日期转换列 [{col}] 不在数据中，跳过")
            continue
        s = df[col].astype(str).str.strip()
        mask = (s != "-") & (s != "")
        if not mask.any():
            continue
        parsed = pd.to_datetime(s[mask], errors="coerce", format="mixed")
        bad = s[mask][parsed.isna()]
        if len(bad):
            log(f"警告: [{col}] 有 {len(bad)} 个值无法解析为日期，按原样保留: "
                f"{list(bad.head(3))}")
        df[col] = df[col].astype(object)  # StringDtype 不接受 Timestamp，先转 object
        df.loc[mask, col] = parsed
        log(f"类型转换: [{col}] → 日期（{int(mask.sum())} 个值）")
    for col in type_cfg.get("number_cols") or []:
        if col not in df.columns:
            log(f"警告: 数值转换列 [{col}] 不在数据中，跳过")
            continue
        s = df[col].astype(str).str.strip()
        mask = (s != "-") & (s != "")

        def _num(v):
            if _INT_RE.match(v):
                core = v.lstrip("-")
                # 前导零保护：0138... / 007 这类可能是编号/鉴权码，转数字会丢位
                if len(core) > 1 and core.startswith("0"):
                    return v
                return int(v)
            if _FLOAT_RE.match(v):
                return float(v)
            return v

        df[col] = df[col].astype(object)
        df.loc[mask, col] = s[mask].map(_num)
        log(f"类型转换: [{col}] → 数值（{int(mask.sum())} 个值）")
    return df


def apply_filters(df, filter_cfg, log=print):
    """
    ② 原始表预筛：按界面配的条件筛源数据。

    条件是通用的「列名 + 条件 + 值」，可以加任意多条（等于/包含/不包含/
    属于/为空/大于…），跟「写入筛选」是同一套引擎（row_filter），
    区别只在于生效位置：这里筛的是**源数据**，筛掉的行成品表里也没有。

    默认 **不启用**（filter.enabled = False）：原始表整体下行，
    真正的"哪些要生成"由明道云预过滤（prefilter）比对决定，
    本地不再自作主张筛掉数据。
    """
    import row_filter as rf

    if not filter_cfg.get("enabled"):
        log(f"本地预筛未启用：原始表全量 {len(df)} 行整体参与比对/生成"
            f"（由明道云比对决定取舍）")
        return df

    cfg = filter_cfg
    # 老任务只有 date_column/counties/statuses 那几个固定字段，
    # 没有 conditions：先转成等价条件，保证升级后不用重配
    if not rf.clean_conditions(cfg):
        legacy = rf.from_legacy(cfg)
        if legacy:
            cfg = dict(filter_cfg, conditions=legacy,
                       logic=filter_cfg.get("logic") or "and")
            log(f"② 预筛：把老版固定条件（日期/区县/状态）转成 "
                f"{len(legacy)} 条通用条件")

    if not rf.is_enabled(cfg):
        log("② 预筛勾了启用但没有有效条件 → 本次不筛，原始表全量下行"
            "（去「设置预筛条件…」里加一条：列名 + 条件 + 值）")
        return df

    problems = rf.validate(cfg, columns=[str(c) for c in df.columns])
    if problems:
        raise PipelineError(
            "② 原始表预筛配置有问题（列名要写原始表的表头原文）：\n"
            + "\n".join(problems))

    if df.empty:
        return df

    # 按「不重复值」算一遍再映射回每行（row_filter.mask_frame）：
    # 逐行调 match 的话，18 万行的表一个条件要 20 秒，5 个条件就快两分钟；
    # 这里同一套判定只在唯一值上跑，实测 108 秒 → 0.3 秒，结果逐行一致。
    mask, stat = rf.mask_frame(df, cfg)
    out = df[mask]
    log(f"② 原始表预筛（{'全部满足' if stat.get('logic') == 'and' else '任一满足'}）："
        f"{stat['total']} 行 → 保留 {len(out)} 行，筛掉 {stat['dropped']} 行")
    for c, n in zip(stat.get("conditions") or [], stat.get("per_condition") or []):
        log(f"  · {c['column']} {rf.op_label(c['op'])} "
            f"{'' if not rf.op_needs_value(c['op']) else rf.cell_text(c['value'])}"
            f" → 命中 {n} 行")
    if out.empty:
        log("提示：原始表被预筛筛空了，检查条件是不是太严"
            "（成品表会是空表，明道云也不会写）")
    return out



def _drop_positions(cols, c):
    """一条「删除列」配置 → 要删的列下标。认不出来返回 []。

    写法跟「写入列」的排除项一致（先认列名原文，再认 #N，最后认列字母）：
      · ``备注``      → 删所有叫「备注」的列（同名两列一起删）；
      · ``备注#2``    → 只删同名里的第 2 个；
      · ``B``         → 删源表第 2 列（列名改动/重名时靠它定位）。
    """
    hits = [i for i, x in enumerate(cols) if x == c]
    if hits:
        return hits
    m = re.fullmatch(r"(.+?)\s*[#＃]\s*(\d+)", c)
    if m:
        base, nth = m.group(1).strip(), int(m.group(2))
        same = [i for i, x in enumerate(cols) if x == base]
        return [same[nth - 1]] if 1 <= nth <= len(same) else []
    if re.fullmatch(r"[A-Za-z]{1,3}", c):
        try:
            idx = column_index_from_string(c.upper())
        except Exception:
            idx = 0
        if 1 <= idx <= len(cols):
            return [idx - 1]
    return []


def drop_columns(df, filter_cfg, log=print):
    """② 原始表预筛里的「删除列」：这些列直接不进成品表。

    和「写入列」里的 ``-列名`` 排除的区别：那个只作用于**某一张 sheet**；
    这里配一次，本段所有写入 sheet、截图、明细上传都少这几列 ——
    「源表里这几列根本用不上」时不用每张表各配一遍。

    **跟「启用原始表预筛」是两个独立开关**（那个筛行、这个删列）：
    只有 ``drop_enabled`` 为真才动手，两件事互不牵连。
    删不到的列（源表改版少了一列、列名打错）只警告，不让整次生成失败。
    返回 ``(新 df, 实际删掉的列名列表)``。
    """
    filter_cfg = filter_cfg or {}
    # 开关值可能是字符串（老配置/手改文件），用统一口径判断
    import stages as stages_mod
    if not stages_mod._truthy(filter_cfg.get("drop_enabled"), False):
        return df, []
    raw = [str(c).strip() for c in (filter_cfg.get("drop_cols") or [])
           if str(c).strip()]
    if not raw or df is None or not len(getattr(df, "columns", [])):
        return df, []
    cols = [str(c) for c in df.columns]
    kill, dropped = set(), []
    for c in raw:
        pos = _drop_positions(cols, c)
        if not pos:
            log(f"② 删除列：源表里找不到列「{c}」，已忽略"
                f"（列名要写表头原文；同名两列只删一个写「列名#2」）")
            continue
        for i in pos:
            if i not in kill:
                kill.add(i)
                dropped.append(cols[i])
    if not kill:
        return df, []
    keep = [i for i in range(len(cols)) if i not in kill]
    log(f"② 删除列：源表 {len(cols)} 列 → 去掉 {'、'.join(dropped)}，"
        f"剩 {len(keep)} 列（成品表、截图、明道云都不会有这几列）")
    if not keep:
        log("提示：列被删光了，后面会因为没有可用列直接报错，"
            "检查一下「删除列」配置")
    return df.iloc[:, keep], dropped


def map_and_validate(df, column_map, required, log=print, dropped=None):
    """按 column_map 重命名，然后校验必需列，缺列直接报错列出缺哪些。

    ``dropped``：本段「② 删除列」实际删掉的列名 —— 缺的列要是正好在这里，
    报错里直接点名，省得用户对着「缺少必需列」猜半天。
    """
    if column_map:
        df = df.rename(columns=column_map)
    missing = [c for c in required if c not in df.columns]
    if missing:
        hit = [c for c in missing
               if c in {(column_map or {}).get(x, x) for x in (dropped or [])}]
        hint = ""
        if hit:
            hint = (f"\n其中 {'、'.join(hit)} 是你在「② 原始表预筛 → 删除列」"
                    f"里删掉的 —— 成品表 / 模板还要这一列，"
                    f"把那条删列配置去掉再跑。")
        raise PipelineError(
            f"制作表缺少 {len(missing)} 个必需列: {missing}；"
            f"请在 config 的 column_map 里把原始表列名映射到目标列名"
            + hint)
    return df[required]


def _norm_write_columns(df, cols, sheet_name="", log=print):
    """「写入列」→ 源表里真实存在的列名。

    四种写法都认：
      · 正常写列名 / 纯列字母（``B,AK`` = 源表第 2、37 列）；
      · ``列名#N``：同名列取**第 N 个**（``工单状态#2``）。界面「从模板选」
        碰见重名列时就是这么落盘的 —— 只有重名才带位次，其它列仍是纯列名，
        所以源表列顺序变了也不受影响；
      · ``-列名`` 表示**排除**：``-序号`` 就是「除了序号全写」。导出表比
        模板多一列（常见是首列「序号」）时，整体会右移一列，模板里 A:D
        那些公式的引用就全错位了 —— 用排除写最省事；
      · 只写排除项时，基准是「源表全部列」。
    """
    raw = [str(c).strip() for c in (cols or []) if str(c).strip()]
    keep_raw = [c for c in raw if not c.startswith(("-", "－"))]
    drop_raw = [c[1:].strip() for c in raw if c.startswith(("-", "－"))]

    def _one(c):
        """一项 → 源表真实列名（认列字母 / 重名位次）；认不出来返回 None。"""
        if c in df.columns:
            return c
        # 重名列钉位：``工单状态#2`` = 源表里第 2 个叫「工单状态」的列。
        # 用位次而不是列字母：源表多一列（序号）也不会指错，模板/接口改字段
        # 顺序时最多是「找不到」报错，不会悄悄写错一列数据。
        m = re.fullmatch(r"(.+?)\s*[#＃]\s*(\d+)", c)
        if m:
            base = m.group(1).strip()
            nth = int(m.group(2))
            hits = [x for x in df.columns if str(x) == base]
            if 1 <= nth <= len(hits):
                if nth > 1:
                    log(f"提示：写入列 [{c}] 按重名列处理 → 源表第 {nth} 个"
                        f"「{base}」（sheet {sheet_name or '-'}）")
                return hits[nth - 1]
            return None
        if re.fullmatch(r"[A-Za-z]{1,3}", c):
            try:
                idx = column_index_from_string(c.upper())
            except Exception:
                idx = 0
            if 1 <= idx <= len(df.columns):
                name = df.columns[idx - 1]
                log(f"提示：写入列 [{c}] 不是列名，按源表第 {idx} 列"
                    f"「{name}」处理（sheet {sheet_name or '-'}）")
                return name
        return None

    if keep_raw:
        base = []
        for c in keep_raw:
            name = _one(c)
            base.append(name if name else c)   # 认不出来原样留着，后面校验会报错
    else:
        base = [str(c) for c in df.columns]    # 只有排除项 → 基准是全部列

    drops = set()
    for c in drop_raw:
        name = _one(c)
        if name:
            drops.add(name)
        else:
            log(f"警告：要排除的列 [{c}] 在源表里找不到，忽略"
                f"（sheet {sheet_name or '-'}）")
    if drops:
        left = [c for c in base if c not in drops]
        log(f"提示：写入列按「排除」处理 —— 源表 {len(base)} 列，"
            f"去掉 {'、'.join(sorted(drops))} 后写 {len(left)} 列"
            f"（sheet {sheet_name or '-'}）")
        base = left

    # 同名列只写一次：写入是「按列名取值」的，同名两列在后面按名字取数据时
    # 会取成 DataFrame（不是一列），所以在这里就并掉 —— 重名列靠 #N 挑对
    # 是哪一列，而不是把同名列写两遍。
    out, seen = [], set()
    for c in base:
        if c in seen:
            continue
        out.append(c)
        seen.add(c)
    return out



# 范围连接符：Excel 的 "A:L"、手写习惯的 "A-L"/"A~L"、中文的 "A至L"
_RANGE_SEPS = (":", "-", "~", "—", "至")
# 列表分隔符：英文/中文逗号、顿号、分号、空白、换行都当分隔
_REF_SEPS = ("，", ";", "；", "、", "\n", "\r", "\t", " ", "|")


def _range_pair(token):
    """'A:L' → (1, 12)；不是合法列范围就返回 None（原样当列名/表头用）。"""
    for sep in _RANGE_SEPS:
        if sep in token:
            a, _, b = token.partition(sep)
            try:
                i = column_index_from_string(a.strip().upper())
                j = column_index_from_string(b.strip().upper())
            except (ValueError, Exception):
                return None
            if not i or not j:
                return None
            return (i, j) if i <= j else (j, i)   # 反着写 L:A 也认
    return None


def _expand_range(spec):
    """列引用 → 列名列表。支持混写：

    'A:L'  → A,B,...,L          'A,B,C'  → A,B,C
    'A:L,N,Q:R' → A..L, N, Q..R           'A-L'/'A~L'/'A至L' 也认
    中文逗号、顿号、分号、空格、换行都会被当分隔符；表头名（如 `装维人员`）
    不含范围连接符时原样保留，交给后面的表头解析。
    """
    if isinstance(spec, (list, tuple)):
        out = []
        for x in spec:
            out.extend(_expand_range(x))
        return out
    s = str(spec or "").strip()
    if not s:
        return []
    # 先把范围连接符两侧的空格吃掉："A : L" / "A - L" → "A:L" / "A-L"，
    # 否则空格会被当分隔符切碎成 "A,:,L"
    s = re.sub(r"\s*([:~\u2014\uff5e]|\u81f3|(?<![A-Za-z])-|- (?=\d))\s*",
               r"\1", s)
    for ch in _REF_SEPS:
        s = s.replace(ch, ",")
    out, seen = [], set()
    for token in s.split(","):
        t = token.strip()
        if not t:
            continue
        pair = _range_pair(t)
        if pair:
            items = [get_column_letter(k) for k in range(pair[0], pair[1] + 1)]
        else:
            items = [t]
        for c in items:
            key = c.upper()
            if key in seen:      # 去重（A:L,A 只算一次）
                continue
            seen.add(key)
            out.append(c)
    return out


def _split_refs(spec):
    """把列引用配置统一成列表：支持 'A,B,C' / ['A','B'] / 'A:C' / 'A:L,N'。"""
    if not spec:
        return []
    if isinstance(spec, (list, tuple)):
        out = []
        for x in spec:
            out.extend(_expand_range(x))
        return out
    return _expand_range(spec)


def _header_map(ws, header_row):
    """读表头行 → {表头文本: 列号}，供按表头名称定位列（xlwings 版）。"""
    try:
        last_col = ws.used_range.last_cell.column
    except Exception:
        last_col = 1
    if last_col < 1:
        return {}
    vals = ws.range((header_row, 1), (header_row, last_col)).value
    if vals is None:
        return {}
    if not isinstance(vals, list):
        vals = [[vals]]
    elif vals and not isinstance(vals[0], list):
        vals = [vals]
    out = {}
    for i, v in enumerate(vals[0]):
        if v not in (None, ""):
            out[str(v).strip()] = i + 1
    return out


def _sheet_last_row(ws):
    """sheet 最后一个有内容的行（公式也算内容）。找不到返回 0。"""
    try:
        found = ws.cells.api.Find(What="*", After=ws.cells(1, 1),
                                  LookIn=-4123, LookAt=2,
                                  SearchOrder=1, SearchDirection=2)
        if found is not None:
            return int(found.Row)
    except Exception:
        pass
    try:
        return ws.used_range.last_cell.row
    except Exception:
        return 0


def _resolve_start_col(ref, headers):
    """起始列：列号 > 列字母 > 表头名。"""
    s = str(ref).strip()
    if s.isdigit():
        return int(s)
    if s.isalpha():
        try:
            return column_index_from_string(s.upper())
        except ValueError:
            pass
    if s in headers:
        return headers[s]
    raise PipelineError(
        f"起始列 [{ref}] 无法解析：支持列字母(如 M)、列号(如 13)、"
        f"表头名；当前表头行有: {list(headers)[:12]}")


def _resolve_formula_col(ref, headers):
    """公式列：列号 > 列字母 > 表头名（都在 sheet 内的绝对列）。"""
    s = str(ref).strip()
    if s.isdigit():
        return int(s)
    if s.isalpha():
        try:
            return column_index_from_string(s.upper())
        except ValueError:
            pass
    if s in headers:
        return headers[s]
    raise PipelineError(
        f"公式列 [{ref}] 无法解析：支持列字母(如 A)、列号(如 1)、"
        f"表头名；当前表头行有: {list(headers)[:12]}")


def _resolve_text_col(ref, columns, headers, start_idx):
    """文本格式列：列名 > 块内序号(1起) > 列字母 > 表头名。"""
    s = str(ref).strip()
    if s in columns:
        return start_idx + list(columns).index(s)
    if s.isdigit():
        return start_idx + int(s) - 1
    if s.isalpha():
        try:
            return column_index_from_string(s.upper())
        except ValueError:
            pass
    if s in headers:
        return headers[s]
    raise PipelineError(f"文本格式列 [{ref}] 无法解析（列名/块内序号/列字母）")


# ---------------------------------------------------------------- 公式翻译

_REF_RE = re.compile(r"(?<![A-Z0-9_!])(\$?[A-Z]{1,3})(\$?[0-9]+)")


def _regex_translate(formula, dest_row):
    """把公式里的单元格引用行号改成 dest_row（列不变；$ 绝对行引用不动）。
    已验证与 openpyxl Translator 对本项目 12 个公式 100% 一致。"""

    def _rep(m):
        col_part, row_part = m.group(1), m.group(2)
        if row_part.startswith("$"):
            return col_part + row_part  # 绝对行引用不随行变
        return col_part + str(dest_row)

    return _REF_RE.sub(_rep, formula)


def _make_row_translator(template_formula, col_letter, src_row=2, log=print):
    """
    返回 f(dest_row) -> 翻译后的公式。先用 regex 快路径，
    并用 openpyxl Translator 抽查几行；不一致就整体回退 Translator。
    """
    try:
        from openpyxl.formula.translate import Translator
    except ImportError:
        Translator = None

    def regex_fn(r):
        return _regex_translate(template_formula, r)

    if Translator is None:
        return regex_fn
    try:
        for r in {src_row + 1, src_row + 2, src_row + 16, src_row + 999,
                  max(src_row + 5000, 5000)}:
            if r == src_row:
                continue
            a = regex_fn(r)
            b = Translator(template_formula,
                           origin=f"{col_letter}{src_row}").translate_formula(
                               dest=f"{col_letter}{r}")
            if a != b:
                log(f"公式翻译校验不一致({col_letter} {src_row}→{r})，"
                    f"该列改用 Translator 慢路径")
                return lambda rr: Translator(
                    template_formula,
                    origin=f"{col_letter}{src_row}").translate_formula(
                        dest=f"{col_letter}{rr}")
    except Exception as e:
        log(f"公式翻译校验异常({e})，使用 regex 快路径")
    return regex_fn


# ---------------------------------------------------------------- 本地暂存

# xlwings 全流程上限（秒）。超过就认定 Excel 卡住，杀进程 + 换 XML 引擎。
# 10918 行 × 30 列在普通机器上大约 20-60 秒，240 秒足够宽松。
XL_TIMEOUT = 240


def _work_dir():
    d = os.path.join(tempfile.gettempdir(), "qingling-work")
    os.makedirs(d, exist_ok=True)
    return d


def _stage_local(src, tag="template"):
    """把文件复制到本地临时目录再操作，返回本地副本路径。

    为什么必须先拷贝：模板和输出常放在 Z: 这类网络盘上。Excel 从网络位置
    打开文件时会进「受保护视图」，停下来等用户点「启用编辑」——
    display_alerts=False 拦不住这种提示，现象就是日志停在「准备写入成品」
    之后再无输出、目标目录里也没有文件。

    用 rb/wb 新建文件而不是 shutil.copy2：copy2 会把 NTFS 的
    :Zone.Identifier 备用流一起带过来，带着这个标记 Excel 照样进受保护视图。
    """
    ext = os.path.splitext(src)[1] or ".xlsx"
    dst = os.path.join(_work_dir(), f"{tag}-{uuid.uuid4().hex[:8]}{ext}")
    with open(src, "rb") as f, open(dst, "wb") as g:
        shutil.copyfileobj(f, g, 1024 * 1024)
    return dst


def _publish_local(local_file, target, log=print, quiet=False):
    """把本地写好的文件搬到目标位置：先写 .part 再改名，避免半截文件。"""
    target = os.path.abspath(target)
    parent = os.path.dirname(target)
    if parent:
        os.makedirs(parent, exist_ok=True)
    tmp = target + ".part"
    with open(local_file, "rb") as f, open(tmp, "wb") as g:
        shutil.copyfileobj(f, g, 1024 * 1024)
    os.replace(tmp, target)
    if not quiet:
        log(f"已写入目标：{target}"
            f"（{os.path.getsize(target) / 1024:.1f} KB）")
    return target


def _kill_excel_pid(pid, log=print):
    """只结束我们自己启动的那个 Excel 进程，不动用户开着的 Excel。"""
    if not pid:
        return
    # 三样标准输入输出全给：GUI 进程的标准句柄可能是坏的，靠继承会
    # [WinError 6] 句柄无效（taskkill 起不来 → Excel 锁住文件 → 后面写表失败）
    kw = {"stdin": subprocess.DEVNULL,
          "stdout": subprocess.DEVNULL,
          "stderr": subprocess.DEVNULL,
          "timeout": 20}
    if os.name == "nt":
        kw["creationflags"] = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    try:
        subprocess.run(["taskkill", "/PID", str(pid), "/T", "/F"], **kw)
        log(f"已结束卡住的 Excel 进程（PID={pid}）")
    except Exception as e:
        log(f"结束 Excel 进程失败（PID={pid}）：{e}")


def _cleanup(paths):
    for p in paths:
        try:
            if p and os.path.exists(p):
                os.remove(p)
        except Exception:
            pass


# ---------------------------------------------------------------- 表接龙（追加）

def _flag(v):
    """配置里的布尔值可能存成 "false"/"0"/""，别用 bool("false")。"""
    if isinstance(v, bool):
        return v
    if v is None or v == "":
        return False
    if isinstance(v, (int, float)):
        return v != 0
    return str(v).strip().lower() not in ("0", "false", "no", "off", "关", "否")


def merge_append_items(sheet_items, log=print):
    """把「追加」的写入配置并进它上面那条同 sheet 的配置里。

    为什么在数据层合并、而不是让每个引擎各自处理「从第几行接着写」：
    追加的语义就是「同结构接龙」（表头只写一次，后面的数据直接接在上一段
    最后一行下面），那就是 df 上下拼接。拼完还是一条普通的写入配置，
    xlwings / XML 两个引擎都不用改，公式列自然延长到最后一行，
    「全量替换 / 块外清理 / 空值写法」这些也全都照旧生效。

    约定（不满足就报错，别默默写错）：
      · 同 sheet、同起始列、同表头行；
      · 追加段的列名要覆盖上一条的写入列（列顺序可以不同，按上一条排）。
    """
    out, last = [], {}
    for it in (sheet_items or []):
        sheet = str(it.get("sheet") or "").strip()
        if not _flag(it.get("append")):
            prev = last.get(sheet)
            if prev is not None and prev.get("df") is not None:
                log(f"提示：sheet[{sheet}] 前面已经写过一段，这条又是"
                    f"「全量替换」，会把前面接的内容整块清掉重写")
            out.append(it)
            last[sheet] = it
            continue

        base = last.get(sheet)
        if base is None or base.get("df") is None:
            raise PipelineError(
                f"sheet[{sheet}] 有一条写成了「追加」，但它上面没有同一 sheet 的"
                f"写入配置 —— 追加必须接在一条「全量替换」的后面")
        add = it.get("df")
        if add is None:
            raise PipelineError(f"sheet[{sheet}] 追加段没有数据")

        def _start_col(item):
            return str(item.get("start_col") or "A").strip().upper()

        if _start_col(base) != _start_col(it):
            raise PipelineError(
                f"sheet[{sheet}] 追加段的起始列是 {it.get('start_col') or 'A'}，"
                f"上一条是 {base.get('start_col') or 'A'}；接龙要求两段写在同一批列上")
        if int(base.get("header_row") or 1) != int(it.get("header_row") or 1):
            raise PipelineError(
                f"sheet[{sheet}] 追加段的表头行和上一条不一致"
                f"（{it.get('header_row')}/{base.get('header_row')}）")

        base_cols = list(base.get("columns") or base["df"].columns)
        add_cols = list(it.get("columns") or add.columns)
        missing = [c for c in base_cols if c not in add.columns]
        if missing:
            raise PipelineError(
                f"sheet[{sheet}] 追加段缺少这些列：{missing}；"
                f"接龙要求两张表的列名一致（现有: {list(add.columns)[:12]}）")
        if it.get("columns") and add_cols != base_cols:
            log(f"提示：sheet[{sheet}] 追加段的写入列顺序和上一条不同，"
                f"按上一条的列顺序排：{base_cols}")

        # 只取上一条要写的列，顺序也按上一条来
        piece = add.reindex(columns=base_cols)
        base["df"] = pd.concat([base["df"], piece], ignore_index=True,
                               sort=False)
        log(f"sheet[{sheet}] 接龙：把「{it.get('name') or '追加段'}」的 "
            f"{len(piece)} 行接在下面（表头只写一次，合计 {len(base['df'])} 行）")

        # 这几项是「写的时候」的开关，合并后只能听第一条的，说一声免得白配
        for k, title in (("blank_mode", "空值写法"),
                         ("text_cols", "文本格式列"),
                         ("formula_cols", "公式列"),
                         ("formula_template_row", "公式起始行")):
            if it.get(k) not in (None, "", [], base.get(k)):
                log(f"提示：sheet[{sheet}] 追加段自己配的「{title}」不生效，"
                    f"以第一条为准")
    return out


# ---------------------------------------------------------------- 写通报表（入口）

def write_template(template_path, output_path, sheet_items, log=print,
                   engine="auto", on_progress=None):
    """
    把数据写进通报模板。engine: auto / xlwings / xml。
    sheet_items: [{
        "sheet", "df", "start_col", "columns", "header_row", "write_header",
        "formula_cols", "formula_template_row", "text_cols",
        "full_replace", "overwrite_template",
        "append",   # True = 接在上一条同 sheet 的配置后面（表头不重复写）
    }]

    流程：模板/成品都先落到 %TEMP%/qingling-work 里操作，写完再搬回目标
    路径。这样做有三点好处：
      1) 不会因为网络盘（Z:）慢或断连把写表卡死；
      2) 避开 Excel 对「网络位置文件」的受保护视图提示；
      3) 成品是「全写完再出现」，不会留下半个文件让人误判成功。
    """
    if not os.path.exists(template_path):
        raise PipelineError(f"通报模板不存在: {template_path}")
    if not sheet_items:
        raise PipelineError("没有配置任何写入 sheet（template.sheets 为空）")

    # 「追加」先在数据层并成一条，两个引擎拿到的还是普通的单条写入配置
    sheet_items = merge_append_items(sheet_items, log)

    out_parent = os.path.dirname(os.path.abspath(output_path))
    os.makedirs(out_parent, exist_ok=True)
    need_overwrite = any(it.get("overwrite_template") for it in sheet_items)

    local_tpl = None
    local_out = os.path.join(
        _work_dir(), f"out-{uuid.uuid4().hex[:8]}.xlsx")
    try:
        local_tpl = _stage_local(template_path, "tpl")
        log(f"模板已暂存到本地：{local_tpl}")

        use_xlwings = engine in ("auto", "xlwings") and xw is not None
        if engine == "xlwings" and xw is None:
            raise PipelineError("指定了 xlwings 引擎但未安装 xlwings")

        written = None
        if use_xlwings:
            box = {}
            t0 = time.time()

            def _job():
                try:
                    box["v"] = _write_template_xlwings(
                        local_tpl, local_out, sheet_items, log, info=box,
                        on_progress=on_progress)
                except BaseException as e:      # 线程里抛的异常要带回主线程
                    box["e"] = e

            th = threading.Thread(target=_job, daemon=True,
                                  name="xls-write")
            th.start()
            th.join(XL_TIMEOUT)
            if th.is_alive():
                # COM 调用没法从外面中断，只能把自己的 Excel 结束掉
                log(f"【超时】xlwings 已连续 {XL_TIMEOUT} 秒没有返回，"
                    f"判定 Excel 卡住（多半停在受保护视图/启用编辑/杀毒扫描）")
                _kill_excel_pid(box.get("pid"), log)
            elif "e" in box:
                e = box["e"]
                if isinstance(e, PipelineError):
                    log(f"【引擎切换】xlwings 写入失败（{e}），改用 XML 引擎")
                else:
                    log(f"【引擎切换】xlwings 异常（{type(e).__name__}: {e}），"
                        f"改用 XML 引擎")
            elif os.path.exists(local_out):
                written = local_out
                log(f"xlwings 引擎完成，耗时 {time.time() - t0:.1f} 秒")
            else:
                log("【引擎切换】xlwings 返回成功但没生成文件，改用 XML 引擎")

        if written is None:
            log("改用 XML 引擎写入（不依赖 Excel）…")
            t0 = time.time()
            written = _write_template_xml(local_tpl, local_out, sheet_items,
                                          log, on_progress=on_progress)
            log(f"XML 引擎完成，耗时 {time.time() - t0:.1f} 秒")

        _publish_local(written, output_path, log)
        if need_overwrite:
            _publish_local(local_tpl, template_path, log)
            log("模板已就地更新（overwrite_template=True）")
        return output_path
    finally:
        _cleanup([local_out, local_tpl])
        # 超时后线程可能还攥着文件，删不掉就算了，下次启动会覆盖



# ---------------------------------------------------------------- 引擎一：xlwings

def _write_template_xlwings(template_path, output_path, sheet_items, log,
                            info=None, on_progress=None):
    """xlwings 引擎：需要 MS Excel。保留公式 + FillDown + 重算。

    ``info`` 是可选的 dict，用来把 Excel 的 PID 回传给调用方——用户看到的
    「卡在准备写入成品」多半是 Excel 停在受保护视图上，主线程得靠这个 PID
    才能只结束我们自己启动的那个进程。
    """
    pythoncom.CoInitialize()
    app = None
    log("xlwings：启动 Excel…")
    try:
        app = xw.App(visible=False, add_book=False)
        if info is not None:
            try:
                info["pid"] = app.pid
            except Exception:
                pass
        app.display_alerts = False
        app.screen_updating = False
        log(f"xlwings：打开模板 {os.path.basename(template_path)}…")
        wb = app.books.open(template_path)
        total_sheets = max(1, len(sheet_items))
        for si, item in enumerate(sheet_items):
            name = item.get("sheet")
            # 注意：DataFrame 不能直接做布尔判断（`df or []` 会抛
            # "truth value of a DataFrame is ambiguous"），必须显式判 None
            _df = item.get("df")
            n = 0 if _df is None else len(_df)
            log(f"xlwings：写入 sheet[{name}] {n} 行…")
            _write_one_sheet_xlwings(wb, item, log)
            log(f"xlwings：sheet[{name}] 写完")
            if on_progress:
                try:
                    on_progress(min(0.95, (si + 1) / total_sheets * 0.9))
                except Exception:
                    pass
        try:
            log("xlwings：重算公式…")
            app.calculate()
        except Exception as e:
            log(f"警告: 公式重算失败({e})，公式列可能未刷新")
        if any(it.get("overwrite_template") for it in sheet_items):
            wb.save()
            log("模板已就地更新（overwrite_template=True）")
        log("xlwings：保存成品…")
        wb.save(output_path)
        wb.close()
        log(f"通报表已生成(xlwings引擎): {output_path}")
    except PipelineError:
        raise
    except Exception as e:
        raise PipelineError(f"写通报表失败: {e}")
    finally:
        try:
            if app is not None:
                app.quit()
        except Exception:
            pass
        pythoncom.CoUninitialize()
    return output_path


def _write_one_sheet_xlwings(wb, item, log):
    sheet_name = str(item.get("sheet") or "").strip()
    if not sheet_name:
        raise PipelineError("写入配置缺少 sheet 名（每条写入配置都要选目标 sheet）")
    try:
        ws = wb.sheets[sheet_name]
    except Exception:
        # xlwings 的 Book 用 sheet_names（不是 openpyxl 的 sheetnames）；
        # 这里写错会让真正的「sheet 名不对」被 AttributeError 掩盖。
        try:
            names = list(wb.sheet_names)
        except Exception:
            names = []
        raise PipelineError(
            f"模板中不存在 sheet[{sheet_name}]，可用: {names}")

    df = item["df"]
    header_row = int(item.get("header_row") or 1)
    write_header = bool(item.get("write_header", True))
    data_start_row = header_row + 1

    columns = list(item.get("columns") or df.columns)
    missing = [c for c in columns if c not in df.columns]
    if missing:
        raise PipelineError(
            f"sheet[{sheet_name}] 的写入列在数据里不存在: {missing}；"
            f"数据现有列: {list(df.columns)}")

    headers = _header_map(ws, header_row)
    start_idx = _resolve_start_col(item.get("start_col") or "A", headers)
    block_end = start_idx + len(columns) - 1
    old_last = max(header_row, _sheet_last_row(ws))

    if item.get("full_replace", True):
        r2 = max(old_last, header_row)
        ws.range((header_row, start_idx), (r2, block_end)).clear_contents()
        log(f"sheet[{sheet_name}] 已清空 {get_column_letter(start_idx)}"
            f"{header_row}:{get_column_letter(block_end)}{r2}"
            f"（全量替换，起始列 {get_column_letter(start_idx)}）")
        # 数据区里**块外**的旧数据也要清掉：模板原来列更多/行更多时，
        # 只清块内会留下上一份的残值（受理就是 16 列 63552 行 vs 本次 7 列）。
        try:
            used_last_col = int(ws.used_range.last_cell.column)
            used_last_row = int(ws.used_range.last_cell.row)
            # 公式列不能被当成「块外旧数据」清掉（全量工单的 A:L 就是公式列），
            # 而 formula_cols 里写的是 "A:L" 这种范围，得先展开成列号。
            keep_idx = set()
            for ref in _split_refs(item.get("formula_cols")):
                pair = _range_pair(str(ref))
                if pair:
                    keep_idx.update(range(pair[0], pair[1] + 1))
                else:
                    try:
                        keep_idx.add(_resolve_formula_col(ref, headers))
                    except PipelineError:
                        pass
            for c in range(1, max(1, used_last_col) + 1):
                if start_idx <= c <= block_end or c in keep_idx:
                    continue
                if used_last_row > header_row:
                    ws.range((header_row + 1, c),
                             (used_last_row, c)).clear_contents()
        except Exception as e:
            log(f"提示：清理块外旧数据失败（{e}），可能有上一份的残留")

    if write_header:
        ws.range((header_row, start_idx)).value = [columns]

    # 文本列：这些列强制文本格式，不做数字转换
    text_idx = {_resolve_text_col(ref, columns, headers, start_idx)
                for ref in _split_refs(item.get("text_cols"))}
    date_cols, date_has_time = [], {}

    if len(df):
        data = df[columns].astype(object)
        data = data.where(pd.notna(data), None)
        # 跟 XML 引擎一致：把「数字形态的字符串」转成数字，
        # 否则 COM 赋值后 Excel 里是文本，公式匹配不上
        coerced = n_dates = 0
        for k, c in enumerate(columns):
            if start_idx + k in text_idx:
                continue
            n = _count_coerced(data[c].tolist())
            if n:
                data[c] = data[c].map(coerce_number)
                coerced += n
            nd = sum(1 for v in data[c].tolist() if _needs_date(v))
            if nd:
                data[c] = data[c].map(coerce_datetime)
                n_dates += nd
                ltr = get_column_letter(start_idx + k)
                date_cols.append(ltr)
                date_has_time[ltr] = any(_cell_has_time(v)
                                         for v in data[c].tolist())
        if coerced:
            log(f"sheet[{sheet_name}] 已把 {coerced} 个「文本数字」"
                f"转成数值（否则公式按数字匹配会找不到）")
        if n_dates:
            log(f"sheet[{sheet_name}] 已把 {n_dates} 个「文本时间」转成日期值"
                f"（{'、'.join(date_cols[:10])}"
                f"{'…' if len(date_cols) > 10 else ''} 列）")
        # 空值写 "-"（不是空白）：老模板公式拿 ="-" 判断「有没有值」，
        # 见 blank_dash 的注释；新模板若用 ""/ISBLANK 判空，把
        # blank_mode 设成 "blank" 就留空（每个 sheet 独立配置）。
        n_blank = sum(1 for c in columns for v in data[c].tolist()
                      if is_blank(v))
        if _blank_keep_blank(item):
            data = data.where(pd.notna(data), None)
            data = data.apply(lambda s: s.map(
                lambda v: None if is_blank(v) else v))
        else:
            data = data.apply(lambda s: s.map(blank_dash))
        if n_blank:
            if _blank_keep_blank(item):
                log(f"sheet[{sheet_name}] 有 {n_blank} 个空单元格按设置"
                    f"留空（blank_mode=blank）")
            else:
                log(f"sheet[{sheet_name}] 有 {n_blank} 个空单元格写成 \"-\""
                    f"（和网页导出对齐，否则模板公式会把空值算成超时）")
        ws.range((data_start_row, start_idx)).value = data.values.tolist()
        data_last = data_start_row + len(df) - 1
    else:
        data_last = header_row
        log(f"警告: sheet[{sheet_name}] 筛选后 0 行，只清空不写入")

    for col_idx in sorted(text_idx):
        ws.range((header_row, col_idx),
                 (max(data_last, header_row), col_idx)).number_format = "@"

    # 日期列：模板列是 General 时，日期会显示成 46328.47 这种序列值，
    # 补一个日期格式（列里有时分秒就带时间，纯日期就只显示到天）。
    for ltr in date_cols:
        if data_last < data_start_row:
            continue
        col_idx = column_index_from_string(ltr)
        rng = ws.range((data_start_row, col_idx), (data_last, col_idx))
        try:
            cur = str(rng.number_format or "").strip()
        except Exception:
            cur = ""
        if cur.lower() in ("general", ""):
            rng.number_format = (_DATE_FMT_TIME if date_has_time.get(ltr)
                                 else _DATE_FMT_DAY)
            log(f"sheet[{sheet_name}] 列 {ltr} 模板没设日期格式，"
                f"已补「{rng.number_format}」")

    tpl_row = int(item.get("formula_template_row") or data_start_row)
    for ref in _split_refs(item.get("formula_cols")):
        col_idx = _resolve_formula_col(ref, headers)
        letter = get_column_letter(col_idx)
        if old_last > max(data_last, header_row):
            ws.range((max(data_last + 1, header_row + 1), col_idx),
                     (old_last, col_idx)).clear_contents()
        if data_last < tpl_row:
            log(f"sheet[{sheet_name}] 公式列 {letter}: 无数据行，跳过填充")
            continue
        tpl_val = ws.range((tpl_row, col_idx)).value
        if tpl_val in (None, ""):
            log(f"警告: sheet[{sheet_name}] 公式列 {letter} 第 {tpl_row} 行"
                f"为空，没有可填充的公式，请检查 formula_template_row")
            continue
        ws.range((tpl_row, col_idx), (data_last, col_idx)).api.FillDown()
        log(f"sheet[{sheet_name}] 公式列 {letter} 已填充 "
            f"{tpl_row}→{data_last} 行（{data_last - tpl_row + 1} 行）")

    log(f"已写入 sheet[{sheet_name}] {len(df)} 行，"
        f"数据区 {get_column_letter(start_idx)}{data_start_row}:"
        f"{get_column_letter(block_end)}{max(data_last, data_start_row - 1)}")


# ---------------------------------------------------------------- 引擎二：XML 置换

_EPOCH = datetime(1899, 12, 30)


def _to_serial(value):
    """datetime → Excel 1900 日期系统序列值。"""
    if isinstance(value, pd.Timestamp):
        value = value.to_pydatetime()
    delta = value - _EPOCH
    return delta.days + delta.seconds / 86400.0


def _fmt_num(v):
    if isinstance(v, bool):
        return "1" if v else "0"
    if isinstance(v, int):
        return str(v)
    r = repr(float(v))
    return r[:-2] if r.endswith(".0") else r


# ------------------------------------------------------------ 日期数字格式
#
# 2026-11-15：新模板（数据区是空的、一格日期都没有）写出来日期变成
# 46328.4746643519 这种数字。原因：`_pick_style` 的日期样式是从**模板里
# 已有的日期单元格**学的，模板没有就回落到列样式（General），而 XML 引擎
# 写入的是日期序列值 —— Excel 只能按 General 显示。
#
# 对策：写日期值时检查目标样式是不是日期格式，不是就**克隆原 xf**（字体/
# 边框/对齐/填充全保留，只把 numFmtId 换成日期格式），追加到 cellXfs。
# 这样既不破坏模板外观，又保证日期像日期。
_DATE_FMT_TIME = "yyyy-mm-dd hh:mm:ss"
_DATE_FMT_DAY = "yyyy-mm-dd"

# Excel 内置的日期/时间 numFmtId（14~22、27~36、45~47、50~58 都是日期类）
_BUILTIN_DATE_FMT_IDS = (set(range(14, 23)) | set(range(27, 37))
                         | {45, 46, 47} | set(range(50, 59)))


def _is_date_format_code(code):
    """numFmt 的格式串是不是日期/时间（y/m/d/h/s 出现在引号、[] 之外）。"""
    s = str(code or "")
    s = re.sub(r'"[^"]*"', "", s)      # 去掉引号里的字面文本
    s = re.sub(r"\[[^\]]*\]", "", s)   # 去掉 [$-409]/[Red] 这类前缀
    s = s.replace("\\", "")            # 去掉转义符，剩下的 y/m/d 才算真格式
    return bool(re.search(r"[ymdhs]", s, re.I))


def _cell_has_time(v):
    """日期值里有没有时分秒（都为 0 就按「纯日期」显示）。"""
    if isinstance(v, pd.Timestamp):
        v = v.to_pydatetime()
    return bool(getattr(v, "hour", 0) or getattr(v, "minute", 0)
                or getattr(v, "second", 0))


class _StylePatcher:
    """给「值是日期、模板却没日期格式」的格子补一个日期 numFmt。

    只在真正需要时改 styles.xml：克隆原 xf 追加一条，不动任何已有样式，
    所以别的单元格显示完全不受影响。
    """

    def __init__(self, styles_xml):
        self.xml = styles_xml or ""
        self.changed = False
        self._cache = {}
        self._customs = {}          # numFmtId -> formatCode
        m = re.search(r"<numFmts[^>]*>(.*?)</numFmts>", self.xml, re.S)
        if m:
            for tag in re.findall(r"<numFmt\b[^>]*/>", m.group(1)):
                i = re.search(r'numFmtId="(\d+)"', tag)
                c = re.search(r'formatCode="([^"]*)"', tag)
                if i and c:
                    self._customs[int(i.group(1))] = _xml_unescape(
                        c.group(1))
        m = re.search(r"<cellXfs[^>]*>(.*?)</cellXfs>", self.xml, re.S)
        self._xfs = re.findall(r"<xf\b[^>]*/>|<xf\b[^>]*>.*?</xf>",
                               m.group(1) if m else "", re.S)
        self._added_customs = []    # [(id, code)]

    # ---- 内部

    def _xf_fmt(self, xf_xml):
        m = re.search(r'numFmtId="(\d+)"', xf_xml or "")
        return int(m.group(1)) if m else 0

    def _is_date_style(self, sid):
        if sid is None or sid >= len(self._xfs):
            return False
        fmt = self._xf_fmt(self._xfs[sid])
        if fmt in _BUILTIN_DATE_FMT_IDS:
            return True
        return _is_date_format_code(self._customs.get(fmt))

    def _numfmt_id(self, code):
        for fid, c in list(self._customs.items()) + self._added_customs:
            if c == code:
                return fid
        # 自定义 numFmt 的 id 必须是 164 起**连续**的：openpyxl 按
        # ``numFmtId - 164`` 去索引自定义格式列表，跳号会让它读崩
        # （IndexError: list index out of range）。所以按现有条数往后排。
        nid = 164 + len(self._customs) + len(self._added_customs)
        while nid in self._customs or any(nid == i
                                          for i, _ in self._added_customs):
            nid += 1
        self._added_customs.append((nid, code))
        self.changed = True
        return nid

    # ---- 对外

    def style_for(self, base, with_time):
        """拿到一个「长得跟 base 一样、但带日期格式」的样式号。"""
        key = (base, bool(with_time))
        if key in self._cache:
            return self._cache[key]
        if self._is_date_style(base):
            self._cache[key] = base
            return base
        nf = self._numfmt_id(_DATE_FMT_TIME if with_time else _DATE_FMT_DAY)
        raw = (self._xfs[base] if isinstance(base, int)
               and 0 <= base < len(self._xfs)
               else '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" '
                    'xfId="0"/>')
        if re.search(r'numFmtId="\d+"', raw):
            new = re.sub(r'numFmtId="\d+"', f'numFmtId="{nf}"', raw, count=1)
        else:
            new = raw.replace("<xf ", f'<xf numFmtId="{nf}" ', 1)
        if "applyNumberFormat" in new:
            new = re.sub(r'applyNumberFormat="[^"]*"',
                         'applyNumberFormat="1"', new)
        else:
            new = new.replace("<xf ", '<xf applyNumberFormat="1" ', 1)
        idx = len(self._xfs)
        self._xfs.append(new)
        self._cache[key] = idx
        self.changed = True
        return idx

    def result_xml(self):
        xml = self.xml
        if self._added_customs:
            add = "".join(
                f'<numFmt numFmtId="{i}" formatCode="{escape(code)}"/>'
                for i, code in self._added_customs)
            block = (f'<numFmts count="{len(self._added_customs)}">'
                     f"{add}</numFmts>")
            m = re.search(r"<numFmts([^>]*)>(.*?)</numFmts>", xml, re.S)
            if m:
                total = len(re.findall(r"<numFmt\b", m.group(2))) \
                    + len(self._added_customs)
                xml = xml.replace(
                    m.group(0),
                    f"<numFmts count=\"{total}\">{m.group(2)}{add}</numFmts>",
                    1)
            elif re.search(r"<numFmts[^>]*/>", xml):
                # openpyxl 写的空块是自闭合的 <numFmts count="0"/>：
                # 不替换掉会变成两个 numFmts，openpyxl 读样式直接 IndexError
                xml = re.sub(r"<numFmts[^>]*/>", block, xml, count=1)
            else:
                xml = re.sub(r"(<styleSheet\b[^>]*>)", r"\1" + block,
                             xml, count=1)
        if self._xfs:
            m = re.search(r"<cellXfs[^>]*>.*?</cellXfs>", xml, re.S)
            if m:
                xml = xml.replace(
                    m.group(0),
                    f'<cellXfs count="{len(self._xfs)}">'
                    + "".join(self._xfs) + "</cellXfs>", 1)
        return xml


# 「看起来是时间」的字符串：必须是 年-月-日（4 位年在最前），后面可带时间。
# 故意**只认这一种**：账号、小区 ID、工单号这类数字串一律不碰（它们走
# coerce_number 那条路），避免把 20261012 这种编号误当日期。
_DATE_TEXT_RE = re.compile(
    r"^(\d{4})[-/](\d{1,2})[-/](\d{1,2})"
    r"(?:[ T](\d{1,2}):(\d{2})(?::(\d{2})(?:\.(\d{1,6}))?)?)?$")


def coerce_datetime(v):
    """把「时间形态的字符串」转成真正的日期/时间，其它原样返回。

    为什么需要：家客工单导出里的时间列是**文本**（``2026-10-12 09:00:00.0``），
    而模板里的公式是拿它们当日期比的，例如全量工单 E 列：

        =IF(B2="红黄单","红黄单",
            IF(AJ2="-","无首约",IF(AJ2<DATE(2026,11,1),"当月需处理","")))

    Excel 里「文本 > 数字」恒成立，所以文本时间永远落到 ``""`` ——
    这一列全空，FILTER 命中 0 行，LET 表就只剩 ``#VALUE!``。
    模板「流程」sheet 里那句「涉及时间的列都改为日期格式」就是手工补这一步。

    只认 ``YYYY-MM-DD[ HH:MM[:SS[.fff]]]`` / ``YYYY/MM/DD ...``，
    账号、小区 ID、工单号这种纯数字串不匹配，不会被误转。
    """
    if not isinstance(v, str):
        return v
    s = v.strip()
    m = _DATE_TEXT_RE.match(s)
    if not m:
        return v
    y, mo, d, hh, mi, ss, frac = m.groups()
    try:
        dt = datetime(int(y), int(mo), int(d),
                      int(hh or 0), int(mi or 0), int(ss or 0),
                      int((frac or "0")[:6].ljust(6, "0")))
    except ValueError:
        return v
    # 只有日期没有时间的，按「当天 0 点」写；Excel 里就是一个日期序列值
    return dt


def _needs_date(v):
    return coerce_datetime(v) is not v


def is_blank(v):
    """空值：None / NaN / NaT / 纯空白字符串。"""
    if v is None:
        return True
    try:
        if v != v:                 # NaN、NaT 都是「自己不等于自己」
            return True
    except Exception:
        pass
    return isinstance(v, str) and not v.strip()


def blank_dash(v):
    """空值 → ``"-"``。

    家客工单导出里「没有值」写的就是 ``-``（实测导出 csv：首约安装时间
    1987 个 ``-``、装维预约上门时间 4605 个，没有一个空字符串），模板公式
    全靠这个字面量判断，例如「全量工单」H2：

        =IF(B2="红黄单","红黄单",
            IF(AJ2="-","无首约",IF((AJ2+5)<TODAY(),"超时","及时")))

    我们写的是**空白单元格**，``AJ2="-"`` 判不出来，接着
    ``""+5 < TODAY()`` 恒成立 → 647 个「无首约」的工单被算成超时，
    占比直接翻倍（城阳 212/51、青岛 1241/603）。同理 D2 取 AQ2 拿不到
    ``-``，C2 变成 1900-01-00，F 列「已超预约」也虚高 7 倍。
    """
    return "-" if is_blank(v) else v


def _blank_keep_blank(item):
    """这张表要不要「空值留空」。

    默认 ``dash``：空值写 ``"-"``，和网页导出一致，老模板公式靠它判空。
    ``blank``：留真空单元格 —— 模板公式若是用 ``=""`` / ``ISBLANK()``
    判空（2026-11-15 用户的新模板就是这种），写 ``-`` 会永远匹配不上。
    """
    mode = str((item or {}).get("blank_mode") or "dash").strip().lower()
    return mode in ("blank", "empty", "none", "留空", "空")


# 「看起来是数字的字符串」：可选负号 + 整数部分（不许有前导零，单个 0 除外）
# + 可选小数。故意不认 1,234 / 50% / 1e5 / 0138，这些要么是文本、要么
# 转换会改值（编号丢前导零）。
_NUM_TEXT_RE = re.compile(r"^-?(?:0|[1-9][0-9]*)(?:\.[0-9]+)?$")
# Excel 数字只保证 15 位有效数字：更长的串（身份证、长编号）转数字会丢精度
_NUM_MAX_DIGITS = 15


def coerce_number(v):
    """把「数字形态的字符串」转成真正的数字，其它一律原样返回。

    为什么需要：原始表里某列只要有 ``-``、空值或文字，pandas 就会把整列
    读成 object/字符串，``"123"`` 写进 xlsx 就变成「文本数字」（左上角绿三角）。
    Excel 的 VLOOKUP / SUMIF / COUNTIF / MATCH 按类型匹配，文本 "123"
    永远找不到数字 123 —— 于是续写出来的公式全是 #N/A 或少算。

    不转的情况（宁可留着文本，也不能改值）：
      - 前导零编号 ``0138``、``007``（工单号、区县代码常用）
      - 千分位 ``1,234``、百分号 ``50%``、科学计数 ``1e5``（含义会变）
      - 超过 15 位的长数字（Excel 精度边界，转了会变成 ...000）
      - ``-`` / 空串 / nan（原始表的空值占位，保持空）
    """
    if not isinstance(v, str):
        return v
    s = v.strip()
    if not s or s == "-":
        return v
    if not _NUM_TEXT_RE.match(s):
        return v
    int_part = s.lstrip("-").split(".")[0]
    if len(int_part) > _NUM_MAX_DIGITS:
        return v
    try:
        return float(s) if "." in s else int(s)
    except (TypeError, ValueError):
        return v


def _count_coerced(values):
    """统计一批原始值里有多少个被转成了数字（只用于日志）。"""
    n = 0
    for v in values:
        if isinstance(v, str) and coerce_number(v) is not v:
            n += 1
    return n


def _one_eq(formula):
    """保证公式串**只有一个**开头的 =。

    ``_regex_translate`` / openpyxl 的 ``Translator`` 返回的串本来就带 "="，
    以前调用处又拼了一个，结果写进 <f> 的是 ``=IF(...)``，openpyxl 读回来
    变成 ``==IF(...)``，Excel 里那几列直接是坏的。
    """
    return "=" + str(formula).lstrip("=")


def _emit_cell(ref, value, style=None, ca=False):
    """生成一个 <c> 元素。value 为公式串(以=开头)/数组公式/数字/日期/文本/None。"""
    attrs = f' s="{style}"' if style else ""
    if ca:
        attrs += ' ca="1"'
    if value is None or value == "":
        return f'<c r="{ref}"{attrs}/>'
    if isinstance(value, str) and value.startswith("="):
        return f'<c r="{ref}"{attrs}><f>{escape(value[1:])}</f></c>'
    if hasattr(value, "text"):  # openpyxl ArrayFormula
        arr = f' t="array" ref="{value.ref}"' if getattr(value, "ref", None) \
            else ""
        return f'<c r="{ref}"{attrs}><f{arr}>{escape(value.text.lstrip("="))}</f></c>'
    if isinstance(value, bool):
        return f'<c r="{ref}"{attrs} t="b"><v>{1 if value else 0}</v></c>'
    if isinstance(value, (int, float)):
        return f'<c r="{ref}"{attrs}><v>{_fmt_num(value)}</v></c>'
    if isinstance(value, (datetime, pd.Timestamp)):
        return f'<c r="{ref}"{attrs}><v>{_to_serial(value)!r}</v></c>'
    text = str(value)
    pad = ' xml:space="preserve"' if text != text.strip() else ""
    return (f'<c r="{ref}"{attrs} t="inlineStr">'
            f'<is><t{pad}>{escape(text)}</t></is></c>')


_CELL_RE = re.compile(
    r'<c r="([A-Z]+)(\d+)"([^>/]*)(?:/>|>(.*?)</c>)', re.S)
_ATTR_S_RE = re.compile(r's="(\d+)"')
_ATTR_CA_RE = re.compile(r'\bca="1"')
_F_BODY_RE = re.compile(r"<f[^>]*>(.*?)</f>", re.S)
_F_SELF_RE = re.compile(r'<f[^>]*si="(\d+)"[^>]*/>')


def _build_shared_masters(sheet_xml):
    """扫描全表建立 si → 主公式体 映射（共享公式主单元格带 body）。"""
    masters = {}
    for fm in re.finditer(r'<f[^>]*t="shared"[^>]*si="(\d+)"[^>]*>(.*?)</f>',
                          sheet_xml, re.S):
        masters[fm.group(1)] = fm.group(2)
    return masters


def _parse_template_row(sheet_xml, row_no, shared_masters=None):
    """
    从原始 sheet XML 提取某一行的单元格：{列号: (style, ca, 公式体/None)}。
    兼容共享公式：主单元格（带 body）直接取；跟随单元格（<f t="shared"
    si="N"/> 自闭合）通过 si 映射取主公式体。
    """
    m = re.search(rf'<row r="{row_no}"[^>]*>(.*?)</row>', sheet_xml, re.S)
    if not m:
        return {}
    out = {}
    for cm in _CELL_RE.finditer(m.group(1)):
        col = column_index_from_string(cm.group(1))
        attrs = cm.group(3) or ""
        body = cm.group(4) or ""
        sm = _ATTR_S_RE.search(attrs)
        style = int(sm.group(1)) if sm else None
        ca = bool(_ATTR_CA_RE.search(attrs))
        formula = None
        fm = _F_BODY_RE.search(body)
        if fm:
            formula = fm.group(1)
        else:
            sim = _F_SELF_RE.search(body)
            if sim and shared_masters:
                formula = shared_masters.get(sim.group(1))
        out[col] = (style, ca, formula)
    return out


def _ca_flags(sheet_xml, row_no, cols):
    """提取模板行里各公式列的 ca（calculate always，TODAY 类公式需要）。"""
    m = re.search(rf'<row r="{row_no}"[^>]*>(.*?)</row>', sheet_xml, re.S)
    out = {}
    if not m:
        return out
    for cm in _CELL_RE.finditer(m.group(1)):
        col = column_index_from_string(cm.group(1))
        if col in cols and _ATTR_CA_RE.search(cm.group(3) or ""):
            out[col] = True
    return out


def _style_id(cell):
    """取单元格样式ID：只读模式用 cell._style_id，常规模式用 _style.styleId。"""
    sid = getattr(cell, "_style_id", None)
    if sid is not None:
        return sid
    try:
        return getattr(cell._style, "styleId", None) or None
    except Exception:
        return None


def _is_formula(v):
    if isinstance(v, str):
        return v.startswith("=")
    return hasattr(v, "text")  # openpyxl ArrayFormula


def _value_kind(v):
    """值的类型分类：日期列/文本列同列不同样式，按类型选样式。"""
    if _is_formula(v):
        return "formula"
    if isinstance(v, (datetime, pd.Timestamp)):
        return "date"
    if isinstance(v, (int, float, bool)):
        return "num"
    return "text"


def _pick_style(value, col, type_styles, fallback, global_styles=None):
    """按值类型取该列的样式（日期→日期样式，文本→文本样式）。

    优先本列同类型样式；本列没有（如旧数据全是 '-' 占位，没见过日期），
    用全表同类型样式兜底；再不行才用传入兜底（首个数据行样式）。
    """
    if value is None:
        return fallback
    kind = _value_kind(value)
    st = type_styles.get((col, kind))
    if st is not None:
        return st
    if global_styles:
        st = global_styles.get(kind)
        if st is not None:
            return st
    return fallback


def _warn_unwritten_headers(sheet_name, headers, block_end, formula_cols,
                            log=print):
    """模板表头里排在写入块右边、又不是公式列的列 —— 本次不会有数据。

    典型：受理 表头有 8 列（工单编号…网格），某段只配了 7 列，第 8 列
    「网格」就会空着。这种事不提示的话，用户只会觉得「写出来少一列」。
    """
    holes = [(n, i) for n, i in (headers or {}).items()
             if i > block_end and i not in set(formula_cols or ())]
    if not holes:
        return
    holes.sort(key=lambda kv: kv[1])
    log(f"提示：sheet[{sheet_name}] 表头里这几列本次没有配置写入列，"
        f"会空着："
        + "、".join(f"{get_column_letter(i)}「{n}」" for n, i in holes[:8])
        + ("…" if len(holes) > 8 else "")
        + f"（写入块只覆盖到 {get_column_letter(block_end)} 列）")


def _scan_sheet(xlsx_path, sheet_name, formula_cols, block_cols, header_row,
                log=print):
    """
    一遍 openpyxl 只读扫描（不逐格请求），拿到写 XML 需要的全部信息：
      entries:     {(row, col): (值或公式, style_id)}  公式列、表头行以下
      outside:     {(row, col): (value, style_id)}     表头行以上的行 + 块/公式列以外的列
      hdr_cells:   {col: (value, style_id)}            表头行全部单元格
      data_style:  {col: style_id}                     数据区各列样式（首个数据行）
      type_styles: {(col, kind): style_id}             各列按值类型的样式
                      （日期格 s=65 / '-'文本格 s=64 不同，必须分开取）
      global_styles: {kind: style_id}                  全表按值类型的样式
                      （某列旧数据全是 '-' 占位、没有日期样式时兜底，
                       否则新日期会套文本样式显示成序列值数字）
      old_last / max_col                               最后有内容的行/列
    公式列的现有公式由 openpyxl 自动翻译（共享公式 → 各行公式），可直接套用。
    """
    import openpyxl
    fset, bset = set(formula_cols), set(block_cols)
    entries, outside, hdr_cells, data_style, type_styles = {}, {}, {}, {}, {}
    global_styles = {}
    old_last, max_col = header_row, 1
    wb = openpyxl.load_workbook(xlsx_path, read_only=True)
    try:
        ws = wb[sheet_name]
        for row in ws.iter_rows():
            for cell in row:
                v = cell.value
                if v is None or v == "":
                    continue
                r, c = cell.row, cell.column
                if c > max_col:
                    max_col = c
                if r > old_last:
                    old_last = r
                if r == header_row:
                    hdr_cells[c] = (v, _style_id(cell))
                elif r < header_row:
                    outside[(r, c)] = (v, _style_id(cell))
                elif c in fset:
                    entries[(r, c)] = (v, _style_id(cell))
                elif c in bset:
                    data_style.setdefault(c, _style_id(cell))
                    kind = _value_kind(v)
                    type_styles.setdefault((c, kind), _style_id(cell))
                    global_styles.setdefault(kind, _style_id(cell))
                else:
                    outside[(r, c)] = (v, _style_id(cell))
    finally:
        wb.close()
    return entries, outside, hdr_cells, data_style, type_styles, \
        global_styles, old_last, max_col


def _rels_target_map(rels_xml):
    """relationshipId -> 部件路径（xl/... 开头）。

    不能按固定属性顺序正则：Excel 写的是 ``Id`` 在前，openpyxl 写的是
    ``Id`` 在最后；``Target`` 也可能带前导 ``/xl/``。这里逐个标签取属性，
    两种写法都认。
    """
    out = {}
    for tag in re.findall(r"<Relationship\b[^>]*>", rels_xml):
        m_id = re.search(r'Id="(rId\d+)"', tag)
        m_tgt = re.search(r'Target="([^"]+)"', tag)
        if not (m_id and m_tgt) or not tag.rstrip().endswith("/>"):
            continue
        target = m_tgt.group(1).lstrip("/")
        if not target.startswith("xl/"):
            target = "xl/" + target
        out[m_id.group(1)] = target
    return out


def _sheet_rid_map(wb_xml):
    """sheet 名 -> relationshipId（同样不依赖属性顺序，并还原 XML 转义）。"""
    out = {}
    for tag in re.findall(r"<sheet\b[^>]*>", wb_xml):
        m_name = re.search(r'name="([^"]*)"', tag)
        m_rid = re.search(r'r:id="(rId\d+)"', tag)
        if m_name and m_rid:
            out[_xml_unescape(m_name.group(1))] = m_rid.group(1)
    return out


def _write_template_xml(template_path, output_path, sheet_items, log,
                        on_progress=None):
    """XML 引擎：置换目标 sheet 的 sheetData，其余部件字节级保留。"""
    import openpyxl

    # 1. sheet 名 → 部件路径（xl/worksheets/sheetN.xml）
    wb = openpyxl.load_workbook(template_path, read_only=True)
    sheet_names = list(wb.sheetnames)
    wb.close()

    jobs = []
    for item in sheet_items:
        name = str(item.get("sheet") or "").strip()
        if not name:
            raise PipelineError("写入配置缺少 sheet 名")
        if name not in sheet_names:
            raise PipelineError(
                f"模板中不存在 sheet[{name}]，可用: {sheet_names}")
        df = item["df"]
        header_row = int(item.get("header_row") or 1)
        write_header = bool(item.get("write_header", True))
        data_start_row = header_row + 1
        columns = list(item.get("columns") or df.columns)
        missing = [c for c in columns if c not in df.columns]
        if missing:
            raise PipelineError(
                f"sheet[{name}] 的写入列在数据里不存在: {missing}；"
                f"数据现有列: {list(df.columns)}")

        # 表头映射（openpyxl 读第一行）
        wb2 = openpyxl.load_workbook(template_path, read_only=True)
        ws2 = wb2[name]
        hdr_vals = next(ws2.iter_rows(min_row=header_row, max_row=header_row,
                                      values_only=True), ())
        wb2.close()
        headers = {str(v).strip(): i + 1 for i, v in enumerate(hdr_vals)
                   if v not in (None, "")}

        start_idx = _resolve_start_col(item.get("start_col") or "A", headers)
        block_end = start_idx + len(columns) - 1
        formula_cols = [_resolve_formula_col(r, headers)
                        for r in _split_refs(item.get("formula_cols"))]
        text_cols = [_resolve_text_col(r, columns, headers, start_idx)
                     for r in _split_refs(item.get("text_cols"))]
        tpl_row = int(item.get("formula_template_row") or data_start_row)
        _warn_unwritten_headers(name, headers, block_end, formula_cols, log)
        jobs.append({
            "sheet": name, "df": df, "header_row": header_row,
            "write_header": write_header, "data_start_row": data_start_row,
            "columns": columns, "start_idx": start_idx,
            "block_end": block_end, "formula_cols": formula_cols,
            "text_cols": text_cols, "tpl_row": tpl_row,
            "keep_blank": _blank_keep_blank(item),
            "full_replace": bool(item.get("full_replace", True)),
        })

    # 2. 打开原 zip，定位每个目标 sheet 的部件名
    with zipfile.ZipFile(template_path) as z:
        wb_xml = z.read("xl/workbook.xml").decode("utf-8")
        rels_xml = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
        rid_target = _rels_target_map(rels_xml)
        sheet_rid = _sheet_rid_map(wb_xml)
        part_of = {}
        for name in {j["sheet"] for j in jobs}:
            rid = sheet_rid.get(name)
            if not rid or rid not in rid_target:
                raise PipelineError(
                    f"无法定位 sheet[{name}] 的 XML 部件（rels 解析失败）；"
                    f"workbook 里的 sheet: {sorted(sheet_rid)}，"
                    f"rels 里的目标: {rid_target}")
            part_of[name] = rid_target[rid]

        # 3. 逐 job 生成新 sheetData 并流式写新 zip
        new_parts = {}   # part_name -> bytes
        # 日期格式补丁：模板没有日期格式时给日期值补一条（见 _StylePatcher）
        styler = None
        if "xl/styles.xml" in z.namelist():
            styler = _StylePatcher(z.read("xl/styles.xml").decode("utf-8"))
        date_fixed = 0
        total_sheets = max(1, len(jobs))
        _last_band = [0]
        for si, job in enumerate(jobs):
            part = part_of[job["sheet"]]
            sheet_xml = z.read(part).decode("utf-8")
            i = sheet_xml.index("<sheetData>")
            j = sheet_xml.index("</sheetData>") + len("</sheetData>")
            head, tail = sheet_xml[:i], sheet_xml[j:]
            shared_masters = _build_shared_masters(sheet_xml)

            # 模板行：公式（含共享公式跟随行解析）+ 样式 + ca
            tpl_cells = _parse_template_row(sheet_xml, job["tpl_row"],
                                            shared_masters)
            ca_map = _ca_flags(sheet_xml, job["tpl_row"],
                               set(job["formula_cols"]))

            # 一遍扫描：现有公式/块外内容/表头/样式/数据结束行
            entries, outside, hdr_cells, data_style, type_styles, \
                global_styles, old_last, scan_max = _scan_sheet(
                    template_path, job["sheet"], job["formula_cols"],
                    range(job["start_idx"], job["block_end"] + 1),
                    job["header_row"], log=log)
            outside_by_row = {}
            for (rr, col), (v, st) in outside.items():
                outside_by_row.setdefault(rr, []).append((col, v, st))

            df = job["df"]
            n_rows = len(df)
            data_last = job["data_start_row"] + n_rows - 1 if n_rows \
                else job["header_row"]
            max_col = max([job["block_end"], scan_max] + job["formula_cols"]
                          + job["text_cols"] + [1])

            # 数据块各列样式（取原数据行样式；没有则用模板行样式）
            col_style = {}
            for k in range(len(job["columns"])):
                col = job["start_idx"] + k
                col_style[col] = data_style.get(col) or \
                    tpl_cells.get(col, (None, False, None))[0]

            # 公式列计划：ca / 外推基准公式（数据结束行那行）/ 模板公式
            col_plan = {}
            for col in job["formula_cols"]:
                letter = get_column_letter(col)
                ca = ca_map.get(col, False)
                base = base_style = None
                if old_last >= job["data_start_row"]:
                    e = entries.get((old_last, col))
                    if e and _is_formula(e[0]):
                        base, base_style = e[0], e[1]
                tpl_style, _, tpl = tpl_cells.get(col, (None, False, None))
                translator = (_make_row_translator(base, letter, old_last, log)
                              if base else None)
                col_plan[col] = (ca, base, base_style, tpl, tpl_style,
                                 translator)
                if not base and not tpl:
                    log(f"警告: sheet[{job['sheet']}] 公式列 {letter} "
                        f"找不到公式（数据结束行/模板行均无），该列跳过填充")

            filled = sum(1 for c in job["formula_cols"]
                         if col_plan[c][0] is not None or col_plan[c][3])
            log(f"sheet[{job['sheet']}] 数据区 "
                f"{get_column_letter(job['start_idx'])}{job['data_start_row']}:"
                f"{get_column_letter(job['block_end'])}{max(data_last, job['data_start_row'] - 1)}"
                f"（{n_rows} 行），公式列 {filled}/{len(job['formula_cols'])} 个"
                f"填充 {job['tpl_row']}→{data_last} 行，"
                f"原数据结束于第 {old_last} 行")

            chunks = [head, "<sheetData>"]
            data_values = df[job["columns"]].astype(object)
            data_values = data_values.where(pd.notna(data_values), None)
            # 数字净化：文本形态的数字写进 xlsx 会变「文本数字」（绿三角），
            # 公式按类型匹配就永远对不上。text_cols 指定的列保持原样。
            text_col_set = set(job["text_cols"])
            col_values, coerced, date_cols, n_dates = {}, 0, [], 0
            for k, c in enumerate(job["columns"]):
                vals = data_values[c].tolist()
                if job["start_idx"] + k not in text_col_set:
                    n = _count_coerced(vals)
                    if n:
                        vals = [coerce_number(v) for v in vals]
                        coerced += n
                    # 时间列：文本日期 → 真日期（模板「流程」里那句
                    # 「涉及时间的列都改为日期格式」，以前是手工做的）
                    nd = sum(1 for v in vals if _needs_date(v))
                    if nd:
                        vals = [coerce_datetime(v) for v in vals]
                        n_dates += nd
                        date_cols.append(get_column_letter(job["start_idx"] + k))
                col_values[c] = vals
            if coerced:
                log(f"sheet[{job['sheet']}] 已把 {coerced} 个「文本数字」"
                    f"转成数值（否则公式按数字匹配会找不到）")
            if n_dates:
                log(f"sheet[{job['sheet']}] 已把 {n_dates} 个「文本时间」"
                    f"转成日期值（{'、'.join(date_cols[:10])}"
                    f"{'…' if len(date_cols) > 10 else ''} 列，"
                    f"否则 E/F 列这类日期比较公式会全部算空）")
            n_blank = sum(1 for c in job["columns"]
                          for v in col_values[c] if is_blank(v))
            if n_blank:
                if job.get("keep_blank"):
                    log(f"sheet[{job['sheet']}] 有 {n_blank} 个空单元格按设置"
                        f"留空（空值写法=留空）")
                else:
                    log(f"sheet[{job['sheet']}] 有 {n_blank} 个空单元格写成 "
                        f"\"-\"（和网页导出对齐，否则模板公式会把空值算成超时）")

            n_total = max(data_last, old_last)
            step = max(1, n_total // 50)      # 最多报 50 次，别刷屏
            fset_all = set(job["formula_cols"])
            dropped = set()
            for r in range(1, n_total + 1):
                cells = []
                emitted = set()
                is_data = job["data_start_row"] <= r <= data_last
                letter = get_column_letter
                # a) 公式列（全量管理：范围内填充，范围外清空）
                for col in job["formula_cols"]:
                    ca, base, base_style, tpl, tpl_style, translator = \
                        col_plan[col]
                    L = letter(col)
                    if r <= job["header_row"]:
                        # 表头行及上方：保留原内容（公式列的标题等）
                        if (r, col) in outside:
                            v, st = outside[(r, col)]
                            cells.append((col, _emit_cell(f"{L}{r}", v, st)))
                            emitted.add(col)
                        continue
                    if r > data_last:
                        continue  # 数据行以下的公式列残留清掉
                    e = entries.get((r, col))
                    if job["tpl_row"] <= r <= data_last:
                        if e and _is_formula(e[0]):
                            # 现有行的精确公式（openpyxl 已翻译共享公式）
                            cells.append((col, _emit_cell(
                                f"{L}{r}", e[0], e[1], ca)))
                            emitted.add(col)
                        elif e:
                            cells.append((col, _emit_cell(
                                f"{L}{r}", e[0], e[1])))
                            emitted.add(col)
                        elif r > old_last and translator:
                            # 新增行：从原数据结束行的公式外推
                            cells.append((col, _emit_cell(
                                f"{L}{r}", _one_eq(translator(r)),
                                base_style or tpl_style, ca)))
                            emitted.add(col)
                        elif tpl:
                            # 补洞：该行原来没公式，用模板公式翻译
                            cells.append((col, _emit_cell(
                                f"{L}{r}", _one_eq(_regex_translate(tpl, r)),
                                tpl_style, ca)))
                            emitted.add(col)
                    elif e:
                        # 模板行之上、表头行之下：保留原公式
                        cells.append((col, _emit_cell(f"{L}{r}", e[0], e[1])))
                        emitted.add(col)
                # b) 写入块
                if is_data:
                    for k, c in enumerate(job["columns"]):
                        col = job["start_idx"] + k
                        raw = col_values[c][r - job["data_start_row"]]
                        if is_blank(raw):
                            # 空值：默认写 "-"（老模板公式靠它判空），
                            # blank_mode=blank 时留空（新模板用 "" 判空）
                            v = None if job.get("keep_blank") else "-"
                        else:
                            v = raw
                        st = col_style[col] if is_blank(raw) else _pick_style(
                            raw, col, type_styles, col_style[col],
                            global_styles)
                        # 日期值：目标样式没日期格式就补一条（否则显示 46328.47）
                        if styler is not None and isinstance(
                                raw, (datetime, pd.Timestamp)):
                            st2 = styler.style_for(st, _cell_has_time(raw))
                            if st2 != st:
                                date_fixed += 1
                            st = st2
                        cells.append((col, _emit_cell(
                            f"{letter(col)}{r}", v, st)))
                        emitted.add(col)
                elif r == job["header_row"]:
                    for k, c in enumerate(job["columns"]):
                        col = job["start_idx"] + k
                        if job["write_header"]:
                            hv, hs = c, hdr_cells.get(col, (None, None))[1]
                        else:
                            hv, hs = hdr_cells.get(col, (None, None))
                        emitted.add(col)
                        if hv not in (None, ""):
                            cells.append((col, _emit_cell(
                                f"{letter(col)}{r}", hv, hs)))
                elif r < job["header_row"]:
                    pass  # 表头以上的行：块内原样保留（在 outside 里）
                # 这里原来会给「旧数据行但超出本次数据行数」的那些行补空单元格
                # （说好是"保留样式"）。结果 sheet 的行数永远下不来 ——
                # 受理 模板 63552 行、本次只写 50035 行，输出还是 63552 行。
                # 全量替换就该整段消失，什么都不发即可。
                # c) 保留单元格（表头行走 hdr_cells，其余行走 outside）
                if r == job["header_row"]:
                    for col, (v, st) in hdr_cells.items():
                        if col in emitted:
                            continue
                        cells.append((col, _emit_cell(
                            f"{letter(col)}{r}", v, st)))
                else:
                    for col, v, st in outside_by_row.get(r, []):
                        if col in emitted:
                            continue
                        # 全量替换：数据区里**块外**的旧值也要清掉。
                        # 否则「模板里原来有多余列/多余行」会原样留下来 ——
                        # 典型就是 受理：模板 63552 行 16 列，本次只写 50035
                        # 行 7 列，H~P 列和 50036 行往后全是上一份的旧数据。
                        if (job["full_replace"] and r <= old_last
                                and r >= job["data_start_row"]
                                and col not in fset_all):
                            dropped.add(col)
                            continue
                        cells.append((col, _emit_cell(
                            f"{letter(col)}{r}", v, st)))
                cells.sort(key=lambda x: x[0])
                if cells:
                    chunks.append(f'<row r="{r}">'
                                  + "".join(x[1] for x in cells) + "</row>")
                # 进度：按行汇报（整数百分比，每跨过 20% 打一行日志）
                if on_progress and n_total and (r % step == 0 or r == n_total):
                    frac = (si + r / n_total) / total_sheets
                    try:
                        on_progress(min(0.999, frac))
                    except Exception:
                        pass
                    pct = int(frac * 100)
                    if pct // 20 != _last_band[0] // 20:
                        _last_band[0] = pct
                        log(f"写入进度 {pct}%（sheet[{job['sheet']}] "
                            f"第 {r}/{n_total} 行）")
            chunks.append("</sheetData>")
            chunks.append(tail)
            if dropped:
                log(f"sheet[{job['sheet']}] 全量替换：已清掉数据区里块外的旧数据"
                    f"（{'/'.join(get_column_letter(c) for c in sorted(dropped))} 列）")
            new_xml = "".join(chunks)
            # 全量替换的 sheet 实际只到本次数据行；保留旧内容时才算上 old_last
            final_last = data_last if job["full_replace"] \
                else max(data_last, old_last)
            # 更新 dimension
            new_ref = f"A1:{get_column_letter(max_col)}{final_last}"
            new_xml = re.sub(r'(<dimension ref=")[^"]*(")',
                             rf'\g<1>{new_ref}\g<2>', new_xml, count=1)
            new_parts[part] = new_xml.encode("utf-8")
            log(f"[XML引擎] sheet[{job['sheet']}] 已生成: "
                f"{final_last} 行 x {max_col} 列")

        # 日期格式补丁：只在真补过时才改 styles.xml
        if styler is not None and styler.changed:
            new_parts["xl/styles.xml"] = styler.result_xml().encode("utf-8")
            log(f"提示：模板这几列的日期格没有日期格式，已自动补上"
                f"（{date_fixed} 个格子，否则日期会显示成 46328.47 这种数字）")

        # 4. workbook.xml 打开时全量重算（公式无缓存值，确保刷新）
        calc_pr = re.search(r"<calcPr[^>]*/>", wb_xml)
        if calc_pr:
            tag = calc_pr.group(0)
            if "fullCalcOnLoad" not in tag:
                wb_xml = wb_xml.replace(
                    tag, tag[:-2] + ' fullCalcOnLoad="1"/>', 1)
        else:
            wb_xml = wb_xml.replace(
                "</sheets>", '</sheets><calcPr fullCalcOnLoad="1"/>', 1)
        new_parts["xl/workbook.xml"] = wb_xml.encode("utf-8")

        # 5. 流式拷贝：目标部件替换，其余字节级保留
        os.makedirs(os.path.dirname(os.path.abspath(output_path)),
                    exist_ok=True)
        with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zo:
            for info in z.infolist():
                if info.is_dir():
                    continue
                if info.filename in new_parts:
                    zo.writestr(info.filename, new_parts.pop(info.filename))
                else:
                    with z.open(info) as src:
                        zo.writestr(info, src.read())
            for name, blob in new_parts.items():  # 兜底（部件名不匹配时）
                zo.writestr(name, blob)
    log(f"通报表已生成(XML引擎, 无需Excel): {output_path}")
    return output_path


# ---------------------------------------------------------------- 截图

# 截图全流程上限（秒）。截图要开 Excel、走剪贴板，比写表更容易被卡住
# （杀毒扫描、剪贴板被别的程序占着、受保护视图）。
SHOT_TIMEOUT = 180


def capture_images(xlsx_path, image_specs, out_dir, log=print, timeout=None):
    """
    按界面勾选生成区域截图。
    image_specs: [{"name": "xxx.png", "sheet": "通报", "range": "A1:AJ17"}]

    默认走 region_snapshot：**纯代码绘制**（openpyxl 读样式 → Pillow 画），
    不启动 Excel、不弹窗口、可以在无 GUI 的子进程里跑。
    只有绘制失败（比如老 .xls、文件加密）才回退到老的 xlwings CopyPicture。
    """
    if not image_specs:
        return []  # 没有勾选图片：直接跳过
    os.makedirs(out_dir, exist_ok=True)
    if not os.path.exists(xlsx_path):
        raise PipelineError(f"截图源文件不存在: {xlsx_path}")

    src, tmp_recalc = xlsx_path, None
    try:
        # 图要画的是「算出来的结果」。XML 引擎直写的成品只有公式没有缓存值，
        # 直接画就是一片空白，所以先让 Excel 在后台重算一遍（visible=False，
        # 不会弹窗口）。这一步本来上传明道云也要做，算过就不重复了。
        try:
            import xlsx_recalc
            miss = xlsx_recalc.count_formula_no_cache(xlsx_path)
            if miss:
                log(f"截图前先算一遍公式（{miss} 个格子还只有公式没有结果，"
                    f"不算是空白的）…")
                ok, why, work = xlsx_recalc.prepare_cached(
                    xlsx_path, log=log, rounds=1)
                if ok and work != xlsx_path:
                    src, tmp_recalc = work, work
                elif not ok:
                    log(f"提示：{why} —— 图上公式那一块可能是空的")
        except Exception as e:
            log(f"（重算没做成，按现有值画：{e}）")

        try:
            import region_snapshot
            stamp = f"{int(time.time() * 1000)}_"
            imgs = region_snapshot.render_all(
                src, image_specs, out_dir, log=log, stamp=stamp)
            for one in imgs:
                fit_image_size(one, log=log)    # 企微图片上限 2MB，超了先压
            return imgs
        except Exception as e:
            log(f"【代码绘制失败】{e}")
            log("改用 Excel 截图（会打开表格窗口，慢一些）…")
            return _capture_via_excel(src, image_specs, out_dir, log, timeout)
    finally:
        if tmp_recalc:
            try:
                import xlsx_recalc
                xlsx_recalc.drop_copy(tmp_recalc, xlsx_path)
            except Exception:
                pass


def _capture_via_excel(xlsx_path, image_specs, out_dir, log=print, timeout=None):
    """老的截图法：开 Excel → CopyPicture → 导出 PNG（会弹窗口，仅作兜底）。"""
    if xw is None:
        raise PipelineError("代码绘制失败，且未安装 xlwings，无法用 Excel 兜底截图")
    # 同样先拷到本地再打开：成品在网络盘（Z:）上，直接打开会进受保护视图
    local_src = _stage_local(xlsx_path, "shot")
    box = {}
    try:
        def _job():
            try:
                box["v"] = _capture_images_impl(
                    local_src, image_specs, out_dir, log, info=box)
            except BaseException as e:
                box["e"] = e

        th = threading.Thread(target=_job, daemon=True, name="xls-shot")
        th.start()
        th.join(timeout or SHOT_TIMEOUT)
        if th.is_alive():
            log(f"【超时】截图已连续 {(timeout or SHOT_TIMEOUT)} 秒没返回，"
                f"结束 Excel 进程")
            _kill_excel_pid(box.get("pid"), log)
            raise PipelineError("截图超时（Excel 无响应）")
        if "e" in box:
            raise box["e"]
        return box.get("v") or []
    finally:
        _cleanup([local_src])


def _capture_images_impl(xlsx_path, image_specs, out_dir, log, info=None):
    """真正的截图流程。``info`` 用来把 Excel 的 PID 回传给调用方。"""
    pythoncom.CoInitialize()
    app = None
    log(f"截图：打开工作簿 {os.path.basename(xlsx_path)}…")
    results = []
    try:
        app = xw.App(visible=False, add_book=False)
        if info is not None:
            try:
                info["pid"] = app.pid
            except Exception:
                pass
        app.display_alerts = False
        # 注意：这里**不要**关 screen_updating。关了之后 CopyPicture
        # 会抛「发生意外 (-2147352567)」，截图就一张都出不来。
        wb = app.books.open(xlsx_path)
        tool = _ScreenshotTool(app, wb)
        errs = []
        for spec in image_specs:
            timestamp = str(int(time.time() * 1000))
            out_path = os.path.join(out_dir, f"{timestamp}_{spec['name']}")
            log(f"截图：{spec['name']} ({spec['sheet']}!{spec['range']})…")
            try:
                tool.screenshot(spec["sheet"], spec["range"], out_path)
            except Exception as e:
                errs.append(f"{spec['name']}: {e}")
                log(f"【截图失败】{spec['name']}: {e}")
                continue        # 一张失败不影响其它张
            results.append(out_path)
            size_kb = os.path.getsize(out_path) / 1024
            log(f"已生成截图: {spec['name']} ({spec['sheet']}!{spec['range']})"
                f"，{size_kb:.0f} KB")
            fit_image_size(out_path, log=log)   # 企微图片上限 2MB，超了先压
        if errs and not results:
            raise PipelineError("截图全部失败：" + "；".join(errs))
        if errs:
            log(f"有 {len(errs)} 张截图失败，其它 {len(results)} 张正常")
        wb.close()
    except Exception as e:
        raise PipelineError(f"截图失败: {e}")
    finally:
        try:
            if app is not None:
                app.quit()
        except Exception:
            pass
        pythoncom.CoUninitialize()
    return results


# 单张截图的体积上限：企业微信机器人图片消息的 base64 上限 2MB，
# 原图（2 倍导出）很容易超，超了企微直接拒收，所以生成后统一压一下。
IMAGE_MAX_BYTES = 1_900_000


def fit_image_size(path, max_bytes=IMAGE_MAX_BYTES, log=print):
    """把截图压到 max_bytes 以内（等比缩小，格式仍是 PNG）。

    只在超过时动手；缩到 60% 还不够就再缩，最多试 6 次。
    宁可小一点也不能让企微那边拒收。
    """
    try:
        size = os.path.getsize(path)
    except OSError:
        return path
    if size <= max_bytes:
        return path
    try:
        from PIL import Image
        img = Image.open(path)
        scale = max(0.2, (max_bytes / float(size)) ** 0.5)
        for _ in range(6):
            w = max(1, int(img.width * scale))
            h = max(1, int(img.height * scale))
            img.resize((w, h), Image.LANCZOS).save(path, "PNG", optimize=True)
            size = os.path.getsize(path)
            if size <= max_bytes:
                log(f"截图 {os.path.basename(path)} 压到 {size / 1024:.0f} KB"
                    f"（{w}×{h}，原图超过单张上限）")
                return path
            scale *= 0.85
        log(f"警告：{os.path.basename(path)} 仍有 {size / 1024:.0f} KB，"
            f"可能超过企微图片上限")
    except Exception as e:
        log(f"（压缩截图失败，用原图：{e}）")
    return path


class _ScreenshotTool:
    """CopyPicture → 临时图表粘贴 → 导出 png。

    这是唯一能「连合并单元格、条件格式、单元格底色、字体一起拍下来」的办法
    —— 截的就是屏幕上那一块长什么样，所以不会拍成分离的网格。
    但它很容易被环境搞挂（窗口隐藏、屏幕刷新关着、剪贴板被别人占着），
    报出来就是一句没头没尾的「发生意外 (-2147352567)」，所以三级兜底：
      1) 原样走一遍
      2) 把 Excel 窗口显示出来、激活那张表再走（绝大多数卡在这里）
      3) 复制成位图后直接从剪贴板抓（连图表都不用建）
    三次都失败才算真失败，而且会把三次的原因一起写进日志。
    """

    SCALE = 2.0     # 导出放大倍数：同一块区域按 2 倍画，手机上字不糊

    def __init__(self, app, wb):
        self.app = app
        self.wb = wb
        self._visible = False

    def _show(self):
        """把 Excel 窗口显示出来（CopyPicture 对隐藏窗口很不稳定）。"""
        if self._visible:
            return
        try:
            self.app.visible = True
        except Exception:
            pass
        try:
            self.app.screen_updating = True     # 关着屏幕刷新时 CopyPicture 会抛异常
        except Exception:
            pass
        self._visible = True

    def _activate(self, sheet_name):
        sht = self.wb.sheets[sheet_name]
        try:
            sht.activate()
        except Exception:
            pass
        return sht

    def _copy_export(self, sheet_name, cell_range, out_path):
        sht = self._activate(sheet_name)
        rng = sht.range(cell_range)
        w = max(1.0, float(rng.width) * self.SCALE)
        h = max(1.0, float(rng.height) * self.SCALE)
        with ClipboardMutex():
            # Appearance=1(xlScreen) 保留条件格式/底色；Format=-4147(xlPicture)
            rng.api.CopyPicture(Appearance=1, Format=-4147)
            chart_obj = sht.api.ChartObjects().Add(
                Left=float(rng.left), Top=float(rng.top), Width=w, Height=h)
            try:
                chart = chart_obj.Chart
                chart.Paste()
                try:
                    chart.ChartArea.Format.Line.Visible = False  # 去掉外面那圈边框
                except Exception:
                    pass
                chart.Export(out_path, "PNG")
            finally:
                try:
                    chart_obj.Delete()
                except Exception:
                    pass

    def _copy_clipboard(self, sheet_name, cell_range, out_path):
        from PIL import ImageGrab
        sht = self._activate(sheet_name)
        rng = sht.range(cell_range)
        with ClipboardMutex():
            rng.api.CopyPicture(Appearance=1, Format=2)      # xlBitmap
            time.sleep(0.4)
            img = ImageGrab.grabclipboard()
            if img is None or not hasattr(img, "save"):
                raise PipelineError("剪贴板里没抓到图片")
            img.save(out_path, "PNG")

    def screenshot(self, sheet_name, cell_range, out_path):
        errs = []

        def step_plain():
            self._copy_export(sheet_name, cell_range, out_path)

        def step_visible():
            self._show()
            self._copy_export(sheet_name, cell_range, out_path)

        def step_clip():
            self._show()
            self._copy_clipboard(sheet_name, cell_range, out_path)

        for title, fn in (("直接导出", step_plain),
                          ("显示窗口后导出", step_visible),
                          ("从剪贴板抓图", step_clip)):
            try:
                fn()
                if os.path.isfile(out_path) and os.path.getsize(out_path) > 1024:
                    return out_path
                raise PipelineError("导出的图是空的")
            except Exception as e:
                errs.append(f"{title}：{e}")
                try:
                    if os.path.getsize(out_path) <= 1024:
                        os.remove(out_path)
                except OSError:
                    pass
                time.sleep(0.6)
        raise PipelineError(" | ".join(errs))


# ---------------------------------------------------------------- 模板校验

def list_template_sheets(template_path):
    """不打开 Excel，快速读模板的 sheet 名列表（给界面下拉用）。"""
    if not template_path or not os.path.exists(template_path):
        raise PipelineError(f"模板不存在: {template_path}")
    import openpyxl
    wb = openpyxl.load_workbook(template_path, read_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def validate_sheet_items(template_path, sheet_items):
    """跑 Excel 前先校验 sheet 名，缺sheet直接报错并列出可用的。"""
    names = list_template_sheets(template_path)
    for it in sheet_items:
        s = str(it.get("sheet") or "").strip()
        if not s:
            raise PipelineError(
                "写入配置里有空 sheet 名：每条写入配置都要选目标 sheet")
        if s not in names:
            raise PipelineError(
                f"模板中不存在 sheet[{s}]，可用: {names}")
    return names


# ---------------------------------------------------------------- 总编排

def cleanup_extracted(extracted_files, out_dir=None, log=print,
                      purge_leftovers=False):
    """
    执行完任务后删除解压出来的临时文件，防止下次运行拿到旧文件
    （缓存问题：解压目录里残留上次的 CSV，选表时会选错）。

    ``purge_leftovers=True``（目录是本程序自动建的 `xxx_extracted`）时，
    连上次跑崩/被杀留下的文件一起删掉，再把目录删掉 —— 否则只要目录里
    剩一个旧文件，这个目录就永远删不掉，越攒越多。
    用户自己指定的「解压到」目录不动别人的东西，只把剩下的名字写进日志。
    """
    removed = 0
    for f in extracted_files or []:
        try:
            if os.path.isfile(f):
                os.remove(f)
                removed += 1
                log(f"已清理临时文件: {os.path.basename(f)}")
        except Exception as e:
            log(f"警告: 清理 {f} 失败: {e}")
    if out_dir and os.path.isdir(out_dir):
        try:
            left = os.listdir(out_dir)
        except OSError as e:
            log(f"警告: 打不开清理目录 {out_dir}: {e}")
            return removed
        if left and purge_leftovers:
            for name in left:
                p = os.path.join(out_dir, name)
                try:
                    if os.path.isfile(p):
                        os.remove(p)
                        log(f"已清理上次残留: {name}")
                    elif os.path.isdir(p):
                        shutil.rmtree(p, ignore_errors=True)
                        log(f"已清理上次残留目录: {name}")
                except Exception as e:
                    log(f"警告: 清理残留 {name} 失败: {e}")
            try:
                left = os.listdir(out_dir)
            except OSError:
                left = []
        elif left:
            log(f"提示：{out_dir} 里还有 {len(left)} 个不是本次解压产生的文件，"
                f"没有动它们：{left[:5]}")
        if not left:
            try:
                os.rmdir(out_dir)
                log(f"已清理空目录: {out_dir}")
            except Exception as e:
                log(f"警告: 删除目录 {out_dir} 失败: {e}")
    if removed:
        log(f"临时文件清理完成（{removed} 个）")
    return removed


# 本程序在临时目录里用的文件名前缀（跑崩/被强杀会留下）
_WORK_PREFIXES = ("tpl-", "shot-", "out-", "slim-", "recalc-", "slice-")


def sweep_work_dir(log=print, hours=24):
    """清掉上次没收拾干净的中间文件（模板副本、截图副本、重算副本…）。"""
    work = _work_dir()
    removed = 0
    try:
        now = time.time()
        for name in os.listdir(work):
            if not name.startswith(_WORK_PREFIXES):
                continue
            p = os.path.join(work, name)
            try:
                if now - os.path.getmtime(p) > hours * 3600:
                    os.remove(p)
                    removed += 1
            except OSError:
                pass
    except OSError:
        pass
    if removed:
        log(f"已清理 {removed} 个上次遗留的临时文件（{work}）")
    return removed


def sweep_extracted_dirs(folder, log=print, hours=1):
    """删掉以前跑崩留在下载目录里的 `xxx_extracted` 解压目录。

    只动名字以 `_extracted` 结尾的目录（本程序解压时自动建的），
    压缩包本身、下载目录里别的东西一律不碰。
    """
    if not folder or not os.path.isdir(folder):
        return 0
    removed = 0
    now = time.time()
    try:
        names = os.listdir(folder)
    except OSError:
        return 0
    for name in names:
        p = os.path.join(folder, name)
        if not name.lower().endswith("_extracted") or not os.path.isdir(p):
            continue
        try:
            if now - os.path.getmtime(p) < hours * 3600:
                continue        # 可能是别的一轮正在用，别动
            shutil.rmtree(p, ignore_errors=True)
            removed += 1
            log(f"已清理上次残留的解压目录: {name}")
        except Exception as e:
            log(f"警告: 清理解压目录 {name} 失败: {e}")
    return removed


def cleanup_old_outputs(output_dir, out_name, keep, log=print, current="",
                        extra_prefixes=()):
    """只保留最近 keep 份成品，更旧的删掉。

    成品文件名是 `{out_name}-YYYYmmdd-HHMMSS.xlsx`，这里按**修改时间**排序
    （比解析文件名更稳，手工改名/拷贝也不会乱），只删匹配 `{out_name}-*.xlsx`
    的文件，不碰目录里其它东西。``keep <= 0`` 表示不清理（全部保留）；
    ``current``（本次刚生成的那份）永远不删。

    ``extra_prefixes``：还要一并纳入清理的旧前缀（改名过渡期用）。
    比如成品前缀从「装机清零通报」换成模板名后，老的那批也照样能被轮转掉。

    返回删除的文件数。
    """
    try:
        keep = int(keep)
    except (TypeError, ValueError):
        keep = 0
    if keep <= 0 or not output_dir or not os.path.isdir(output_dir):
        return 0
    prefixes = [f"{out_name or '装机清零通报'}-"]
    for p in extra_prefixes or ():
        p = str(p or "").strip()
        if p and f"{p}-" not in prefixes:
            prefixes.append(f"{p}-")
    cands = []
    for name in os.listdir(output_dir):
        if not (name.lower().endswith(".xlsx")
                and any(name.startswith(p) for p in prefixes)):
            continue
        fp = os.path.join(output_dir, name)
        if not os.path.isfile(fp):
            continue
        try:
            cands.append((os.path.getmtime(fp), fp))
        except OSError:
            continue
    if len(cands) <= keep:
        return 0
    cands.sort(key=lambda x: x[0], reverse=True)     # 新的在前
    ordered = [p for _, p in cands]
    keep_paths = {os.path.abspath(p) for p in ordered[:keep]}
    if current:
        # 本次生成的那份必须在保留名单里；要是它最旧、挤不进去，
        # 就把名单里最旧的一份顶掉，总量仍是 keep 份
        cur_abs = os.path.abspath(current)
        if cur_abs not in keep_paths and os.path.exists(current):
            for p in reversed(ordered[:keep]):
                keep_paths.discard(os.path.abspath(p))
                break
            keep_paths.add(cur_abs)
    removed = 0
    # 遍历全部候选（不能只从第 keep 个往后）：current 挤占时会把靠前的
    # 一份移出保留名单，那份也得删
    for _, fp in cands:
        if os.path.abspath(fp) in keep_paths:
            continue
        try:
            os.remove(fp)
            removed += 1
            log(f"已删除旧产物: {os.path.basename(fp)}")
        except Exception as e:
            log(f"警告: 删除旧产物失败（{os.path.basename(fp)}: {e}）")
    if removed:
        log(f"旧产物清理：保留最近 {keep} 份，删除 {removed} 份")
    return removed


def _merge_extra_fields(df, rows, md, worksheet_id, key_control_id,
                        match_field, log=print):
    """
    把明道云里「CSV 没有的字段」按关键字段并进生成表。

    典型场景：明道云上有些列是别人直接手填的（处理结果/备注/清理人等），
    源数据 CSV 里根本没有这些列。并进来之后，这些值会写进生成表，
    随企业微信发的文件一起出去，不会丢。
    字段按「名字」判断是否多出：明道云字段名不在 CSV 列名里就算多出。
    """
    try:
        fields = md.get_worksheet_fields(worksheet_id)
    except Exception as e:
        log(f"警告: 取不到明道云字段结构（{e}），跳过多出字段并入")
        return df
    name_by_cid = {f["control_id"]: f["name"]
                   for f in fields if f.get("control_id")}
    if not name_by_cid:
        log("警告: 明道云字段结构为空，跳过多出字段并入")
        return df
    csv_cols = {str(c) for c in df.columns}
    extras = [(cid, name) for cid, name in name_by_cid.items()
              if name not in csv_cols and cid != key_control_id]
    if not extras:
        log("明道云没有多出源数据的字段，无需并入")
        return df
    # 键 → {字段名: 值}
    by_key = {}
    for row in rows:
        k = md._row_field(row, key_control_id)
        if k in (None, ""):
            continue
        by_key[str(k).strip()] = {name: md._row_field(row, cid)
                                  for cid, name in extras}
    key_series = df[match_field].astype(str).str.strip()
    added = []
    for cid, name in extras:
        col = key_series.map(lambda k: (by_key.get(k) or {}).get(name))
        if col.notna().any():
            df[name] = col
            added.append(f"{name}({int(col.notna().sum())}行)")
    if added:
        log(f"已并入明道云多出字段: {'、'.join(added)}"
            "（写入生成表，随企微文件发送）")
    else:
        log("明道云多出的字段在保留行里全是空，未并入")
    return df


def prefilter_by_remote(df, pre_cfg, log=print):
    """
    生成表前预过滤（可选）：自动下载明道云（无代码平台）数据做匹配，
    决定哪些源数据行才写进生成表；并把明道云里多出的字段并进生成表。

    两种过滤模式（按有没有配「手填字段」自动切换）：
    1) 只配关键字段：明道云里**没有**这条记录 → 保留；已有 → 剔除。
    2) 另配手填字段（别人直接写进明道云、需要他们填写的字段）：
       - 明道云没有这条记录        → 保留（全新）
       - 有记录但手填字段还是空的   → 保留（建了行还没人填，要继续生成）
       - 有记录且手填字段已有内容   → 剔除（别人已经填了，不需要）

    pre_cfg: {
      "pull": true,                 # 是否回拉明道云数据做比对（总开关）
      "enabled": true,              # 回拉后是否「只生成还没上报的」
      "config_path": "mingdao_config.json",
      "worksheet_id": "目标工作表ID",
      "remote_control_id": "明道云关键字段controlId（如工单编号字段）",
      "match_field": "源数据列名（与关键字段同一业务含义，如 工单编号）",
      "manual_control_id": "别人手填的字段controlId（可选）",
      "extra_fields": true,          # 明道云多出字段并入生成表（显式勾选才算）
      "on_error": "keep_all" | "fail"     # 拉取失败时的策略
    }
    """
    if not pre_cfg:
        return df
    # pull 是总开关：不回拉就完全不碰明道云（不拉数据、不比对、不并入）
    pull = bool(pre_cfg.get("pull", True))
    filter_on = bool(pre_cfg.get("enabled"))
    # extra_fields 必须是**显式勾选**才去并入：没写这个键就当没要求，
    # 否则「没配明道云」的任务会被误判成需要回拉，白连一次内网
    merge_on = bool(pre_cfg.get("extra_fields", False))
    # 比对结果作用在哪：
    #   push（默认）= 只在写入明道云时跳过已上报的行，本地成品表保持全量
    #   generate    = 老行为，生成前就剔除，成品表也少行
    apply_at = str(pre_cfg.get("apply_at") or "push").strip().lower()
    if not pull:
        log("明道云回拉比对：已关闭，直接用源数据生成（不拉明道云）")
        return df
    if not filter_on and not merge_on:
        log("明道云回拉比对：比对剔除和多出字段并入都没开，跳过拉取")
        return df
    if filter_on and apply_at != "generate" and not merge_on:
        # 只做「写之前跳过已上报的」：生成阶段不用拉，本地表保持全量，
        # 也省掉一次整表下载（上传那一步会自己拉）。
        log("明道云比对：设为「只在写入明道云时生效」——"
            f"本地成品表保持全量 {len(df)} 行，写之前再跳过明道云已有的记录")
        return df

    from mingdao_client import _EXISTS
    from mingdao_push import make_client

    worksheet_id = (pre_cfg.get("worksheet_id") or "").strip()
    control_id = (pre_cfg.get("remote_control_id") or "").strip()
    manual_cid = (pre_cfg.get("manual_control_id") or "").strip()
    match_field = (pre_cfg.get("match_field") or "").strip()
    if not worksheet_id or not control_id or not match_field:
        raise PipelineError(
            "已开启「回拉明道云数据比对」，但 worksheet_id / "
            "remote_control_id / match_field 未配全"
            "（要填匹配字段和明道云关键字段才能对上）")
    if match_field not in df.columns:
        raise PipelineError(
            f"预过滤匹配列 [{match_field}] 不在源数据列中；"
            f"现有列: {list(df.columns)[:15]}")

    try:
        # 界面内联授权（base_url/app_key/secret_key）优先，其次接口配置文件
        md = make_client(pre_cfg)
        index, rows = md.fetch_rows_with_index(worksheet_id, control_id,
                                               manual_cid, log=log)
    except Exception as e:
        policy = pre_cfg.get("on_error", "keep_all")
        if policy == "fail":
            raise PipelineError(f"明道云预过滤拉取失败: {e}")
        log(f"警告: 明道云预过滤拉取失败（{e}），按策略 keep_all 全部保留")
        return df

    keys = df[match_field].astype(str).str.strip()
    if not filter_on:
        # 只回拉、不剔除：全部行都进生成表，只是把明道云的字段并进来
        log(f"明道云[{worksheet_id}] 回拉 {len(index)} 条记录，"
            f"按设置不做剔除（全部 {len(df)} 行都生成）")
        keep = pd.Series(True, index=df.index)
        return _finish_prefilter(df, df, keep, rows, md, pre_cfg,
                                worksheet_id, control_id, match_field, log)
    if apply_at != "generate":
        # 只在写入明道云时用这份比对结果：本地一行都不删
        log(f"明道云[{worksheet_id}] 已有 {len(index)} 条记录；"
            f"比对结果只在写入明道云时生效，本地成品表保持全量 {len(df)} 行")
        keep = pd.Series(True, index=df.index)
        return _finish_prefilter(df, df, keep, rows, md, pre_cfg,
                                worksheet_id, control_id, match_field, log)
    if not manual_cid:
        # 模式一：键不在明道云 → 保留
        log(f"明道云[{worksheet_id}] 已有 {len(index)} 条记录"
            f"（按关键字段 {control_id} 匹配，未配手填字段）")
        keep = ~keys.isin(index)
    else:
        # 模式二：键不存在 → 保留；键在但手填字段空 → 保留；有内容 → 剔除
        log(f"明道云[{worksheet_id}] 已有 {len(index)} 条记录"
            f"（关键字段 {control_id} + 手填字段 {manual_cid} 两级匹配）")

        def _keep(k):
            if k not in index:
                return True              # 明道云没这条 → 全新，保留
            v = index[k]
            if v is _EXISTS:
                return False             # 只配了键：有记录就剔除
            return not v                 # 手填字段有内容→剔除；还空着→保留

        keep = keys.map(_keep)
        n_new = int(sum(1 for k in keys if k not in index))
        n_blank = int(sum(1 for k in keys if k in index
                          and index[k] is not _EXISTS and not index[k]))
        n_filled = int(sum(1 for k in keys if k in index
                           and index[k] is not _EXISTS and index[k]))
        log(f"匹配明细: 全新 {n_new} 条保留，已建未填 {n_blank} 条保留，"
            f"别人已填 {n_filled} 条剔除")
    return _finish_prefilter(df, df.loc[keep], keep, rows, md, pre_cfg,
                             worksheet_id, control_id, match_field, log)


def _finish_prefilter(df, result, keep, rows, md, pre_cfg, worksheet_id,
                      control_id, match_field, log=print):
    """预过滤收尾：记录剔除数量 + 把明道云多出字段并入生成表。"""
    dropped = int((~keep).sum()) if keep is not None else 0
    if dropped:
        log(f"预过滤完成: 剔除 {dropped} 行，保留 {len(result)} 行进入生成表")
        if len(result) == 0:
            log("警告: 预过滤后 0 行——明道云已覆盖全部记录，"
                "生成的表会是空表（模板不被改动，只出成品）")
    if pre_cfg.get("extra_fields", True) and len(result):
        try:
            result = _merge_extra_fields(
                result, rows, md, worksheet_id, control_id, match_field,
                log=log)
        except Exception as e:
            log(f"警告: 明道云多出字段并入失败（{e}），"
                "生成表只含源数据列")
    return result


def run_pipeline(cfg, log=print, progress=None):
    """
    一键流水线。cfg 为界面配置（见 config.example.json）。
    ``progress``：可选回调 fn(0-100)，驱动界面进度条；不传就纯日志。
    返回 {"output_xlsx": 路径, "images": [png路径...], "row_count": 行数}
    """
    def _p(pct):
        """上报进度（回调出错不能影响主流程）。"""
        if not progress:
            return
        try:
            progress(int(pct))
        except Exception:
            pass

    clear_read_cache()       # 每次跑都从磁盘重新读，不吃上一次的缓存
    import stages as stages_mod
    stages_all = stages_mod.normalize_stages(cfg)
    active = [s for s in stages_all if s.get("enabled")]
    if not active:
        raise PipelineError(
            "任务里没有启用的数据段。每个任务至少要有一段：\n"
            "选好源文件位置 → 选写入哪个 sheet → 配好明道云目标")

    template_cfg = cfg.get("template", {})
    template_path = template_cfg.get("path", "")
    if not template_path:
        raise PipelineError("请先选择通报表模板")
    for _st in active:
        if not (_st.get("sheets") or []):
            raise PipelineError(
                f"数据段「{_st.get('name')}」没有配置写入 sheet"
                f"（每段至少选一个要写进去的模板 sheet）")
    log(f"本次执行 {len(active)} 个数据段："
        + "、".join(stages_mod.stage_titles(active)))

    _p(2)
    # 开跑前先收拾上次跑崩/被强杀留下的东西，别让它一直堆在下载目录和临时目录
    try:
        sweep_work_dir(log=log)
    except Exception as e:
        log(f"（清理临时目录失败，不影响本次: {e}）")
    cleaned = []            # [(本次解压出来的文件, 解压目录, 是否自动建的)]
    sheet_items = []
    stage_reports = []
    done_sources = []       # 写表成功后才记录，失败不标记，下次还会重跑
    total_rows = 0
    n_seg = len(active)

    try:
        for si, st in enumerate(active):
            name = st.get("name") or f"数据段{si + 1}"
            tag = f"[{name}]"
            log(f"———— 数据段 {si + 1}/{n_seg}：{name} ————")
            _seg_t0 = time.time()
            zip_cfg = st.get("zip") or {}
            on_missing = str(st.get("on_missing") or "skip").lower()

            def _skip(reason):
                """本段没数据：记一笔继续跑下一段。fail 模式下整任务失败。"""
                if on_missing == "fail":
                    raise PipelineError(f"{name}：{reason}")
                log(f"{tag} 跳过本段（{reason}），"
                    f"对应 sheet 保持模板原样，其他段照常生成")
                stage_reports.append({
                    "name": name, "skipped": True, "reason": str(reason),
                    "rows": 0,
                    "sheets": [str(x.get("sheet") or "")
                               for x in (st.get("sheets") or [])],
                })

            try:
                src = resolve_source(zip_cfg,
                                     scheduled=bool(cfg.get("_scheduled")),
                                     log=log)
            except (PipelineError, SkipRun) as e:
                _skip(e)
                _p(2 + 43 * (si + 1) / n_seg)
                continue

            zip_path = src["path"]
            src_kind = src["kind"]
            try:
                if src_kind == SOURCE_TABLE:
                    # 来源就是表格文件：不用解压，直接加载（csv/xls/xlsx 都认）
                    main_file = zip_path
                    log(f"{tag} 来源为表格文件，无需解压："
                        f"{os.path.basename(main_file)}")
                else:
                    out_z = (zip_cfg.get("out_dir") or "").strip() or None
                    auto_dir = out_z is None
                    if out_z is None:
                        base = os.path.splitext(os.path.basename(zip_path))[0]
                        out_z = os.path.join(
                            os.path.dirname(os.path.abspath(zip_path)),
                            base + "_extracted")
                    # 同一目录里以前跑崩留下的解压目录，顺手清掉
                    if auto_dir:
                        try:
                            sweep_extracted_dirs(
                                os.path.dirname(os.path.abspath(out_z)), log=log)
                        except Exception as e:
                            log(f"{tag}（清理解压目录失败，不影响本次: {e}）")
                    files = extract_zip(
                        zip_path, password=zip_cfg.get("password", ""),
                        out_dir=out_z, log=log)
                    cleaned.append((files, out_z, auto_dir))
                    main_file = pick_table_file(files, log=log)

                df = load_table(main_file, log=log,
                                sheet=st.get("source_sheet") or "")
                db_path = main_file

                # 类型转换（CSV 全文本 → 日期/数值，公式列才算得出来）
                df = convert_types(df, st.get("type_convert") or {}, log=log)
                # 本段的筛选条件（各段互不影响）
                df = apply_filters(df, st.get("filter") or {}, log=log)

                # 明道云预过滤（可选）：用**本段自己的**目标表/字段
                md_cfg = stages_mod.merge_mingdao(
                    cfg.get("mingdao") or {}, st.get("mingdao") or {})
                pre_cfg = dict(md_cfg.get("prefilter") or {})
                pre_cfg.setdefault("config_path", md_cfg.get("config_path", ""))
                for _k in ("base_url", "app_key", "secret_key", "sign_mode",
                           "sign_algo", "sign_order", "sign_use_timestamp",
                           "sign_hmac", "sign_ts_unit",
                           "sign_override", "sign_ts_override"):
                    if (cfg.get("mingdao") or {}).get(_k):
                        pre_cfg.setdefault(_k, cfg["mingdao"][_k])
                df = prefilter_by_remote(df, pre_cfg, log=log)

                # ② 删除列：本段用不上的源表列，直接不进成品表/明道云。
                # 位置很关键：必须在预筛之后（筛条件要用到这些列）、
                # 在算 required 之前（否则「全列写入」的 sheet 会拿删列前的
                # 表头去要列，直接 KeyError）。
                # 它和「启用原始表预筛」是两个独立开关：那个筛行、这个删列。
                df, _dropped = drop_columns(df, st.get("filter") or {}, log=log)

                # 列映射 + 校验（以本段第一个写入 sheet 的要求为准）
                first_sheet = str(
                    (st["sheets"][0] or {}).get("sheet") or "").strip()
                required = REQUIRED_COLUMNS.get(first_sheet,
                                                list(df.columns))
                df = map_and_validate(df, st.get("column_map") or {},
                                      required, log=log, dropped=_dropped)

                wrote = []
                for item in st["sheets"]:
                    sheet_items.append({
                        "sheet": item.get("sheet", ""),
                        "df": df,
                        "start_col": item.get("start_col") or "A",
                        "columns": _norm_write_columns(
                            df, item.get("columns"),
                            str(item.get("sheet") or ""), log),
                        "header_row": int(item.get("header_row") or 1),
                        "write_header": bool(item.get("write_header", True)),
                        "formula_cols": _split_refs(
                            item.get("formula_cols")),
                        "formula_template_row":
                            item.get("formula_template_row") or None,
                        "text_cols": _split_refs(item.get("text_cols")),
                        "blank_mode": item.get("blank_mode") or "dash",
                        "full_replace": bool(
                            item.get("full_replace", True)),
                        # 跨数据段接龙：一定要带下去，否则 write_template 里的
                        # merge_append_items 看不到标记，同 sheet 的几段会各写一遍，
                        # 最后一段把前面的整块盖掉（实测：5 段 FTTR 只剩 106 行）
                        "append": stages_mod._truthy(item.get("append"), False),
                        "overwrite_template": bool(
                            item.get("overwrite_template", False)),
                    })
                    wrote.append(str(item.get("sheet") or ""))
                total_rows += len(df)
                done_sources.append(zip_path)
                stage_reports.append({
                    "name": name, "skipped": False, "rows": len(df),
                    "source": zip_path, "kind": src_kind, "sheets": wrote,
                })
                log(f"{tag} 读取 {len(df)} 行（{os.path.basename(db_path)}）"
                    f" → 写入 sheet：{'、'.join(wrote)}"
                    f"（本段耗时 {time.time() - _seg_t0:.1f} 秒）")
                _p(2 + 43 * (si + 1) / n_seg)
            except (PipelineError, SkipRun) as e:
                _skip(e)
                _p(2 + 43 * (si + 1) / n_seg)
                continue

        if not sheet_items:
            # 所有段都没数据：定时任务应当判「跳过」而不是「失败」
            reasons = "；".join(
                f"{r['name']}: {r.get('reason') or '无数据'}"
                for r in stage_reports if r.get("skipped"))
            raise SkipRun(f"本次没有任何数据段有可用的源文件（{reasons}），"
                          f"不生成成品也不上传")

        # 校验模板 sheet 名（把所有段的 sheet 一起验，提前报错）
        validate_sheet_items(template_path,
                             [{"sheet": it["sheet"]} for it in sheet_items])

        # 7. 成品路径
        # 命名规则：{模板名}-{YYYYmmdd-HHMMSS}.xlsx
        #   前缀优先取界面显式填的 output_name，没填就用**模板文件名**（去扩展名）
        today = time.strftime("%Y%m%d-%H%M%S")
        out_name = (template_cfg.get("output_name") or "").strip()
        if not out_name:
            out_name = os.path.splitext(
                os.path.basename(template_path or ""))[0].strip()
        if not out_name:
            out_name = "装机清零通报"
        # 输出目录没填就落到模板旁边：比落到程序安装目录好找，
        # 也不会因为相对路径跟 cwd 走而"看起来没生成"。
        out_dir = (template_cfg.get("output_dir") or "").strip()
        if not out_dir:
            out_dir = (os.path.dirname(os.path.abspath(template_path))
                       or os.getcwd())
        output_path = os.path.abspath(
            os.path.join(out_dir, f"{out_name}-{today}.xlsx"))
        # 提前确认输出目录能写：别等算完才在最后一步报"没权限"
        try:
            os.makedirs(out_dir, exist_ok=True)
            probe = os.path.join(out_dir, ".ql_write_test")
            with open(probe, "w", encoding="utf-8") as f:
                f.write("1")
            os.remove(probe)
        except Exception as e:
            raise PipelineError(
                f"输出目录不可写：{out_dir}\n原因：{e}\n"
                f"（网络盘要先连接/映射，或换成本地目录）")
        log(f"输出目录可写：{out_dir}")
        log(f"准备写入成品：{output_path}")
        image_specs = [img for img in cfg.get("images", []) if img.get("checked")]
        engine = template_cfg.get("engine", "auto")
        if engine == "auto":
            # 以前 auto 是「要截图就走 xlwings，反正都要起 Excel」。实际在
            # 用户机器上这一步经常卡满 240 秒超时（受保护视图/杀软/模板公式多），
            # 白等四分钟才回退，图还得再开一次 Excel。
            # 现在截图改成纯代码绘制（region_snapshot，不启动 Excel），
            # 写入就走 XML：直写十来秒，且完全不依赖 Office。
            engine = "xml"
            log("写入引擎：auto → xml（直写最快；截图用代码绘制，不启动 Excel）")
        else:
            log(f"写入引擎：{engine}")
        write_template(template_path, output_path, sheet_items, log=log,
                       engine=engine,
                       on_progress=lambda f: _p(45 + f * 45))
        _p(91)
        # 写完立刻核实：引擎里有些分支是"静默返回"的，不核实就会出现
        # 「日志说完成了，目录里却没文件」。
        if not os.path.exists(output_path):
            raise PipelineError(
                f"写表流程结束但成品不存在：{output_path}\n"
                f"常见原因：输出目录无写权限，或模板 sheet 名不匹配被跳过。")
        log(f"成品已落盘：{os.path.getsize(output_path) / 1024:.1f} KB")

        # 8. 按界面勾选截图（截图失败不影响已经生成的通报表）
        try:
            images = capture_images(output_path, image_specs,
                                    template_cfg.get("image_dir", "export_pics"),
                                    log=log)
        except Exception as e:
            log(f"【截图失败】{e}")
            log("通报表已生成，截图这一步跳过（不影响成品）")
            images = []

        # 8.2 动态表（LET/FILTER 这种「一格公式溢出一片」的表）就地固化成值。
        # 放在截图之后、发文件/上传之前：
        #   · 截图要的是原表（样式和公式位置都在原表上）；
        #   · 发微信群、上传明道云要的是「读得出每一行」的表，而且不该依赖
        #     「打开它的那台机器会不会重算」。
        # 固化开关打开时，整本的所有动态数组表都会在这里换成一整片值
        # （表名不变，不新增 sheet）；上传那边也会调一次 ensure()，命中缓存不会重算。
        try:
            import sheet_static
            done, failed = sheet_static.ensure(
                cfg, output_path, log=log,
                freeze_all=bool(template_cfg.get("freeze_values", True)))
            if done:
                log("另外还生成了静态表："
                    + "、".join(f"{k}→{v}" for k, v in done.items()))
            if failed:
                log("⚠ 这些表没能固化（发文件/上传会退回读原表）："
                    + "；".join(f"{k}（{v}）" for k, v in failed.items()))
        except Exception as e:
            log(f"（固化动态表这一步失败，不影响成品和发送：{e}）")

        # 8.3 整本固化成值（去掉公式只留结果）。
        # 做完这一步，谁打开都能看到数、明道云读到的就是文件里存的值、
        # 文件也更小；发群时那一步「值化」也就没什么可干的了。
        try:
            if template_cfg.get("freeze_values", True):
                import send_book
                # 先补缓存值：XML 引擎只写公式不写值，直接去公式就整列变空白
                # （以前 send_book.freeze 会因此拒绝固化，日志让用户自己用
                #   Excel 另存一次，等于这个开关白设）。这里补一道重算再固化。
                try:
                    import xlsx_recalc
                    miss = xlsx_recalc.count_formula_no_cache(output_path)
                    if miss:
                        log(f"固化前先重算：{miss} 个公式还没有结果…")
                        ok_rc, why_rc, _w = xlsx_recalc.prepare_cached(
                            output_path, log=log)
                        if not ok_rc:
                            log(f"（重算没成功，固化会跳过：{why_rc}）")
                except Exception as e:
                    log(f"（固化前的重算出错，继续尝试固化：{e}）")
                ok_fz, why_fz = send_book.freeze(output_path, log=log)
                log(f"成品表已固化成值：{why_fz}" if ok_fz
                    else f"（没固化，公式照原样留着：{why_fz}）")
        except Exception as e:
            log(f"（固化成值这一步失败，公式保留：{e}）")

        _n_ok = sum(1 for r in stage_reports if not r.get("skipped"))
        log(f"流水线完成：{_n_ok} 个数据段、共 {total_rows} 行数据，"
            f"{len(images)} 张截图")
        _p(97)

        # 8.5 旧产物清理：只保留最近 N 份（template.keep_outputs，0=全留）
        try:
            cleanup_old_outputs(
                os.path.dirname(os.path.abspath(output_path)), out_name,
                template_cfg.get("keep_outputs"), log=log,
                current=output_path,
                extra_prefixes=("装机清零通报",))
        except Exception as e:
            log(f"（旧产物清理失败，不影响本次结果: {e}）")
        # 记下本次处理的原始表指纹：定时任务下次对比，没更新就跳过
        # （多段任务每段一个文件，逐个记，否则后面的段会覆盖前面的）
        for _pth in done_sources:
            try:
                mark_zip_done(_pth)
            except Exception as e:
                log(f"（记录原始表状态失败，不影响结果: {e}）")
        _p(100)
        _first_src = next((r.get("source") for r in stage_reports
                           if not r.get("skipped")), "")
        return {"output_xlsx": output_path, "images": images,
                "row_count": total_rows,
                # 多段任务的信息：哪段跳过、哪段读了几行、写的哪些 sheet
                "stages": stage_reports,
                "zip_path": _first_src,
                "source_kind": (stage_reports[0].get("kind", "")
                                if stage_reports else "")}
    finally:
        # 9. 执行完删除解压临时文件（防缓存/选错文件）
        if cfg.get("cleanup_after_run", True):
            for _files, _dir, _auto in cleaned:
                cleanup_extracted(_files, out_dir=_dir, log=log,
                                  purge_leftovers=_auto)
        # 不管清不清理解压目录，临时目录里的中间文件都收拾一下
        try:
            sweep_work_dir(log=log, hours=0)
        except Exception:
            pass
