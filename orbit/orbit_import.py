# -*- coding: utf-8 -*-
"""导入串号表格：xlsx / xlsm / csv → 串号列表（去重保序）。

界面里有个预览对话框：选 sheet、选哪一列是串号、勾「首行是表头」，
自动猜的默认值放进去，用户改完点确定。
"""

import csv
import os
import re

import orbit_api

SN_HINTS = ("串号", "串码", "串号/sn", "sn", "imei", "序列号", "条码",
            "终端号", "终端串", "设备号", "设备串", "terminal", "serial",
            "服务号码", "手机号", "号码")

_EXT = ("xlsx", "xlsm", "csv")


def check_file(path):
    ext = os.path.splitext(str(path))[1].lower().lstrip(".")
    if ext == "xls":
        raise ValueError("老格式 .xls 读不了，请在 WPS/Excel 里另存为 .xlsx 再导入")
    if ext not in _EXT:
        raise ValueError(f"只支持 xlsx / xlsm / csv，这个是 .{ext}")
    if not os.path.isfile(path):
        raise ValueError("文件不存在：" + str(path))
    return ext


def list_sheets(path):
    ext = check_file(path)
    if ext == "csv":
        return ["(CSV)"]
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def _cell_text(v):
    if v is None:
        return ""
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, float):
        if v.is_integer():
            return str(int(v))
        return repr(v)
    return str(v).strip()


def _read_csv(path, max_rows=None):
    last_err = None
    for enc in ("utf-8-sig", "gbk", "utf-8", "gb18030"):
        try:
            with open(path, "r", encoding=enc, newline="") as f:
                rows = []
                for i, r in enumerate(csv.reader(f)):
                    if max_rows is not None and i >= max_rows:
                        break
                    rows.append([_cell_text(x) for x in r])
                return rows
        except UnicodeDecodeError as e:
            last_err = e
            continue
    raise ValueError(f"CSV 编码认不出来：{last_err}")


def _trim_row(row):
    r = list(row)
    while r and str(r[-1]).strip() == "":
        r.pop()
    return r


def read_rows(path, sheet=None, max_rows=None):
    """读出一个 sheet 的全部行（list[list[str]]），保留空行，裁掉行尾空列。"""
    ext = check_file(path)
    if ext == "csv":
        rows = _read_csv(path, max_rows=max_rows)
        return [_trim_row(r) for r in rows if any(str(x).strip() for x in r)]
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb[sheet] if (sheet and sheet in wb.sheetnames) \
            else wb.worksheets[0]
        rows = []
        for i, r in enumerate(ws.iter_rows(values_only=True)):
            if max_rows is not None and i >= max_rows:
                break
            tr = _trim_row([_cell_text(x) for x in r])
            if tr:
                rows.append(tr)
        return rows
    finally:
        wb.close()


def looks_like_sn(s):
    t = str(s or "").strip()
    if not (6 <= len(t) <= 32):
        return False
    if re.search(r"[\s\u4e00-\u9fff]", t):
        return False
    if not re.match(r"^[0-9A-Za-z][0-9A-Za-z\-_.]*$", t):
        return False
    return bool(re.search(r"\d", t))


def guess_has_header(rows):
    """首行是不是表头：有列名命中「串号/sn/imei…」→ 是；否则看首行像不像数据。"""
    if not rows:
        return True
    head = [str(x).strip().lower() for x in rows[0]]
    for h in head:
        if h and any(k in h for k in SN_HINTS):
            return True
    # 首行里只要出现「像串号」的值（比如一列全是 FHTTC28CB8B9 这种），
    # 就当没有表头 —— 表头行不会有 6~32 位字母数字混排的串号。
    vals = [x for x in rows[0] if str(x).strip()]
    if vals and any(looks_like_sn(x) for x in vals):
        return False
    return True


def guess_sn_column(rows, has_header=True):
    """返回最像串号的那一列下标。"""
    if not rows:
        return 0
    if has_header:
        head = [str(x).strip().lower() for x in rows[0]]
        for j, h in enumerate(head):
            if not h:
                continue
            # 「sn」必须整词或作为前缀，别让 "ason" 这类误命中
            if any(k in h for k in SN_HINTS):
                return j
    data = rows[1:81] if (has_header and len(rows) > 1) else rows[:80]
    width = max((len(r) for r in rows[:81]), default=0)
    best, best_score = 0, -1.0
    for j in range(width):
        vals = [r[j] for r in data if j < len(r) and str(r[j]).strip()]
        if not vals:
            continue
        hit = sum(1 for v in vals if looks_like_sn(v))
        score = hit / len(vals)
        if score > best_score:
            best, best_score = j, score
    return best


def extract_sns(rows, col, has_header=True):
    """按列提取串号：归一、过滤不像串号的、去重保序。"""
    out, seen = [], set()
    for r in rows[(1 if has_header else 0):]:
        if col is None or col >= len(r):
            continue
        raw = r[col]
        sn = orbit_api.norm_sn(raw)
        if not sn or sn in seen:
            continue
        if not looks_like_sn(sn):
            continue
        seen.add(sn)
        out.append(sn)
    return out


def col_letter(idx):
    """0 → A、1 → B…（给界面显示用）。"""
    n = int(idx) + 1
    s = ""
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def describe_rows(rows, limit=30):
    """预览用：前 limit 行（dict: index, cells）。"""
    return rows[:limit]
