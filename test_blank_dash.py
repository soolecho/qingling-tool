# -*- coding: utf-8 -*-
"""空值写法（"-"）与抓取去重的回归测试。

背景（11 月 1 日对不上通报的真实事故）：我们的「在途装机工单超时占比」
算出 1.09%（青岛 1241 单），别人通报是 603 单。根因是**空单元格**：

  模板「全量工单」H2 = IF(B2="红黄单","红黄单",
                          IF(AJ2="-","无首约",IF((AJ2+5)<TODAY(),"超时","及时")))

家客导出把「没有值」写成 ``-``（实测导出 csv：首约安装时间 1987 个 ``-``），
我们写了空白，``AJ2="-"`` 判不出来 → ``""+5 < TODAY()`` → 647 个「无首约」
的工单全被算成超时，占比翻倍。D2/C2/F 列同理（超预约从 186 虚增到 1333）。

第二个问题是接口分页重叠：运行工单 10133 行里有 99 行是同一工单的重复行。
"""
import datetime
import os
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import pandas as pd

from pipeline import blank_dash, is_blank, write_template
import json_report

FAILS = []


def check(name, cond, extra=""):
    print(("  OK   " if cond else "  FAIL ") + name
          + (f"  {extra}" if extra else ""))
    if not cond:
        FAILS.append(name)


def quiet(*_a, **_k):
    pass


# ---------------------------------------------------------------- 空值判定

def test_blank_detect():
    check("None 算空", is_blank(None))
    check("NaN 算空", is_blank(float("nan")))
    check("NaT 算空", is_blank(pd.NaT))
    check("空串算空", is_blank(""))
    check("纯空格算空", is_blank("   "))
    check("0 不算空", not is_blank(0))
    check("'0' 不算空", not is_blank("0"))
    check("'-' 不算空（本来就是导出里的空值写法）", not is_blank("-"))
    check("日期不算空", not is_blank(datetime.datetime(2026, 11, 1)))
    check("False 不算空", not is_blank(False))


def test_blank_dash():
    check("None → '-'", blank_dash(None) == "-")
    check("NaN → '-'", blank_dash(float("nan")) == "-")
    check("空串 → '-'", blank_dash("") == "-")
    check("数字 0 原样", blank_dash(0) == 0)
    check("字符串 '0' 原样", blank_dash("0") == "0")
    check("已存在的 '-' 不重复处理", blank_dash("-") == "-")
    d = datetime.datetime(2026, 11, 1, 8, 30)
    check("日期原样", blank_dash(d) is d)


# ---------------------------------------------------------------- 写入落盘

def _make_template(path, headers):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "全量工单"
    for i, h in enumerate(headers, 1):
        ws.cell(1, i, h)
    # 逼真的判断列：空 → 「无首约」，否则比日期（和真实模板同一套写法）
    ws.cell(1, 4, "首约时间超5天判断")
    for r in range(2, 6):
        ws.cell(r, 4,
                '=IF(C%d="-","无首约",IF((C%d+5)<TODAY(),"超时","及时"))'
                % (r, r))
    wb.save(path)


def test_write_blank_as_dash():
    """写入时空值必须变成 '-'，公式才判得出「无首约」。"""
    tmp = tempfile.mkdtemp(prefix="wb_dash_")
    tpl = os.path.join(tmp, "t.xlsx")
    out = os.path.join(tmp, "o.xlsx")
    _make_template(tpl, ["工单编号", "主题", "首约安装时间"])

    df = pd.DataFrame({
        "工单编号": ["SD-1", "SD-2", "SD-3"],
        "主题": ["a", "", "c"],
        "首约安装时间": ["2026-10-01 09:00:00", None, ""],
    })
    write_template(tpl, out, [{
        "sheet": "全量工单", "df": df, "columns": list(df.columns),
        "start_col": "A", "header_row": 1, "write_header": False,
        "formula_cols": "D", "formula_template_row": 2,
    }], log=quiet, engine="xml")

    from openpyxl import load_workbook
    wb = load_workbook(out, data_only=False)
    ws = wb["全量工单"]
    check("A2 工单号照常写", ws["A2"].value == "SD-1", ws["A2"].value)
    check("B3 空主题写成 '-'", ws["B3"].value == "-", ws["B3"].value)
    check("C3 空首约写成 '-'", ws["C3"].value == "-", ws["C3"].value)
    check("C4 空串首约写成 '-'", ws["C4"].value == "-", ws["C4"].value)
    check("C2 有值的时间没被动", ws["C2"].value is not None)
    wb.close()

    # 用 WPS/Excel 重算一次，看公式是不是真的判成「无首约」
    try:
        import xlsx_recalc
        xlsx_recalc.prepare_cached(out, log=quiet)
        wb = load_workbook(out, data_only=True)
        ws = wb["全量工单"]
        v3 = ws["D3"].value
        wb.close()
        if v3 is not None:
            check("重算后 C3 为空 → D3 判「无首约」", str(v3) == "无首约", v3)
        else:
            print("  ..   本机没重算出缓存值，跳过公式验证")
    except Exception as e:      # 没装 WPS 就跳过，别让测试红
        print(f"  ..   跳过重算校验（{type(e).__name__}）")


# ---------------------------------------------------------------- 去重

def test_dedupe_by_id():
    payload = {"data": {"list": [
        {"工单编号": "SD-1", "主题": "a"},
        {"工单编号": "SD-2", "主题": "b"},
        {"工单编号": "SD-1", "主题": "a"},     # 翻页重叠
        {"工单编号": "SD-3", "主题": "c"},
        {"工单编号": "SD-2", "主题": "b"},     # 翻页重叠
    ], "total": 5}}
    cfg = {"rows_path": "data.list", "total_path": "data.total"}
    tmp = tempfile.mkdtemp(prefix="wb_dedup_")
    p = os.path.join(tmp, "x.csv")
    info = json_report.write_table(payload, p, cfg)
    check("按工单编号去重：5 行 → 3 行", info["rows"] == 3, info["rows"])
    check("报出去掉了 2 行", info.get("dup") == 2, info.get("dup"))


def test_dedupe_full_row_when_no_key():
    payload = {"data": {"list": [
        {"主题": "a", "区县": "城阳区"},
        {"主题": "a", "区县": "城阳区"},
        {"主题": "b", "区县": "城阳区"},
    ], "total": 3}}
    cfg = {"rows_path": "data.list", "total_path": "data.total"}
    tmp = tempfile.mkdtemp(prefix="wb_dedup2_")
    p = os.path.join(tmp, "x.csv")
    info = json_report.write_table(payload, p, cfg)
    check("没有编号列时整行比对：3 行 → 2 行", info["rows"] == 2, info["rows"])


def test_dedupe_keeps_blank_ids():
    """编号为空的行不能被并成一行。"""
    payload = {"data": {"list": [
        {"工单编号": "", "主题": "a"},
        {"工单编号": "", "主题": "b"},
        {"工单编号": "SD-9", "主题": "c"},
    ], "total": 3}}
    cfg = {"rows_path": "data.list", "total_path": "data.total"}
    tmp = tempfile.mkdtemp(prefix="wb_dedup3_")
    p = os.path.join(tmp, "x.csv")
    info = json_report.write_table(payload, p, cfg)
    check("空编号各算各的：3 行还是 3 行", info["rows"] == 3, info["rows"])


def test_serial_after_dedupe():
    """补序号要在去重之后，否则序号会断号。"""
    payload = {"data": {"list": [
        {"工单编号": "SD-1"}, {"工单编号": "SD-1"}, {"工单编号": "SD-2"},
    ], "total": 3}}
    cfg = {"rows_path": "data.list", "total_path": "data.total"}
    tmp = tempfile.mkdtemp(prefix="wb_dedup4_")
    p = os.path.join(tmp, "x.csv")
    info = json_report.write_table(payload, p, cfg, serial=True)
    import csv
    with open(p, encoding="utf-8-sig") as f:
        rows = list(csv.reader(f))
    check("去重后 2 行", info["rows"] == 2, info["rows"])
    check("序号连续 1,2", [r[0] for r in rows[1:]] == ["1", "2"],
          [r[0] for r in rows[1:]])


if __name__ == "__main__":
    for fn in (test_blank_detect, test_blank_dash, test_write_blank_as_dash,
               test_dedupe_by_id, test_dedupe_full_row_when_no_key,
               test_dedupe_keeps_blank_ids, test_serial_after_dedupe):
        print("--", fn.__name__)
        fn()
    print()
    if FAILS:
        print("FAIL:", len(FAILS), FAILS)
        sys.exit(1)
    print("全部通过")
