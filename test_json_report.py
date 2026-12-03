# -*- coding: utf-8 -*-
"""JSON 响应 → 表格 / 时间占位符 的测试。

样例 `_samples/eoms_platformkpi.json` 是真实接口（eoms.report.platformkpi）
返回搓的一份**脱敏**版：字段名、结构、总数列都原样保留，手机/地址/人名
换成了假数据，所以测试不依赖任何外部文件：

    python test_json_report.py
"""
import os
import sys
import tempfile
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import fetch_vars
import json_report

PASS, FAIL = 0, 0
SAMPLE = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                      "_samples", "eoms_platformkpi.json")


def check(name, cond, extra=""):
    global PASS, FAIL
    if cond:
        PASS += 1
        print(f"  [OK] {name}")
    else:
        FAIL += 1
        print(f"  [FAIL] {name} {extra}")


def t_guess():
    print("1) 导入 JSON 后自动认出路径")
    obj = json_report.load_file(SAMPLE)
    g = json_report.guess_paths(obj)
    check("rows 路径", g["rows_path"] == "data.root", g["rows_path"])
    check("表头路径", g["title_path"] == "title", g["title_path"])
    check("总条数路径", g["total_path"] == "data.totalCount", g["total_path"])
    check("total 计数", json_report.total_count(obj) == 2,
          json_report.total_count(obj))


def t_parse():
    print("2) 解析：中文表头 + 数据行")
    obj = json_report.load_file(SAMPLE)
    heads, cols, rows = json_report.parse(obj)
    check("89 列", len(cols) == 89, len(cols))
    check("表头用中文", heads[0] == "工单编号" and heads[2] == "所属工单池",
          heads[:3])
    check("行里没了 ROWNUM_", "ROWNUM_" not in cols)
    check("2 行数据", len(rows) == 2, len(rows))
    check("每行长度 = 列数", all(len(r) == len(cols) for r in rows))
    i = cols.index("FLOW_NO")
    check("工单编号取到了值", str(rows[0][i]).startswith("SD-000-"), rows[0][i])
    miss = {"title": {"A": "甲", "B": "乙"},
            "data": {"root": [{"A": 1}, {"B": "x", "C": "多出来的"}]}}
    _, mc, mr = json_report.parse(miss)
    check("缺的字段补 None，不写 'None' 字符串",
          mr[0] == [1, None] and mc == ["A", "B"], (mr, mc))
    check("没有值不会变成 'None'", not any(v == "None" for v in mr[0]))
    check("多出来的列默认不要", mr[1] == [None, "x"], mr[1])

    print("3) 换配置的影响")
    h2, c2, r2 = json_report.parse(obj, {"header": "key"})
    check("header=key 时用英文字段名", h2[0] == "FLOW_NO", h2[0])
    h3, c3, r3 = json_report.parse(obj, {"keep_extra": True})
    check("keep_extra 多一列", len(c3) == len(cols) + 1, len(c3))
    h4, c4, r4 = json_report.parse(obj, {"max_rows": 1})
    check("max_rows 截断", len(r4) == 1, len(r4))
    # 路径写错不崩，而且按结构自动纠正（info 里标 auto_rows，日志会说一声）
    _info = {}
    h5, c5, r5 = json_report.parse(obj, {"rows_path": "data.root.x.y"}, _info)
    check("路径写错按结构自动纠正", len(r5) == len(rows) and h5 == heads,
          (len(r5), _info.get("rows_path_used")))
    check("纠正的事记在 info 里", _info.get("auto_rows") is True
          and _info.get("rows_path_used") == "data.root", _info)
    # 真给不出行的响应仍然是空，不抛
    h5b, c5b, r5b = json_report.parse({"code": 1})
    check("没结构可用时返回空而不是崩", r5b == [] and h5b == [])
    h6, c6, r6 = json_report.parse("{}")
    check("空响应返回空", h6 == [] and r6 == [])
    check("坏 JSON 不抛", json_report.parse("{not json}") == ([], [], []))


def t_write(tmp):
    print("4) 落盘 xlsx / csv")
    obj = json_report.load_file(SAMPLE)
    xp = os.path.join(tmp, "接口数据.xlsx")
    got = json_report.write_table(obj, xp)
    check("返回行数列数", got["rows"] == 2 and got["cols"] == 89, got)
    check("文件在", os.path.exists(xp) and os.path.getsize(xp) > 0)

    from openpyxl import load_workbook
    ws = load_workbook(xp).active
    check("第一行是中文表头", ws.cell(1, 1).value == "工单编号",
          ws.cell(1, 1).value)
    check("第二行是数据", str(ws.cell(2, 1).value).startswith("SD-000-"),
          ws.cell(2, 1).value)
    check("总行数 = 表头 + 数据", ws.max_row == 3, ws.max_row)

    cp = os.path.join(tmp, "接口数据.csv")
    json_report.write_table(obj, cp)
    with open(cp, "r", encoding="utf-8-sig") as f:
        lines = f.read().splitlines()
    check("csv 三行", len(lines) == 3, len(lines))
    check("csv 表头中文", lines[0].startswith("工单编号"), lines[0])

    try:
        json_report.write_table({"data": {"root": []}}, os.path.join(tmp, "e.xlsx"))
        check("没有数据行时报错", False, "居然没报错")
    except ValueError:
        check("没有数据行时报错", True)


def t_vars():
    print("5) 时间占位符")
    now = datetime(2026, 10, 31, 10, 52, 3)
    cases = {
        "{{今日}}": "2026-10-31",
        "{{本月}}": "2026-10",
        "{{本月首日}}": "2026-10-01",
        "{{本月末日}}": "2026-10-31",
        "{{上月}}": "2026-09",
        "{{上月首日}}": "2026-09-01",
        "{{上月末日}}": "2026-09-30",
        "{{去年本月}}": "2025-10",
        "{{昨日}}": "2026-10-30",
        "{{明日}}": "2026-11-01",
        "{{今日-7}}": "2026-10-24",
        "{{本月+1月}}": "2026-11",
        "{{现在}}": "2026-10-31 10:52:03",
        "{{现在:%H:%M}}": "10:52",
        "{{今日:%Y%m%d}}": "20261031",
        "{{瞎写的}}": "{{瞎写的}}",
        "2026-01-01": "2026-01-01",
        "开始 {{本月首日}} 00:00:00": "开始 2026-10-01 00:00:00",
    }
    for src, want in cases.items():
        got = fetch_vars.expand(src, now)
        check(f"{src} → {want}", got == want, got)
    ts = fetch_vars.expand("{{时间戳}}", now)
    check("时间戳是 10 位数字", len(ts) == 10 and ts.isdigit(), ts)
    tsm = fetch_vars.expand("{{时间戳ms}}", now)
    check("毫秒时间戳 13 位", len(tsm) == 13 and tsm.isdigit(), tsm)
    # 跨年/跨月的边角
    dec = datetime(2026, 12, 31, 23, 0, 0)
    check("12-31 的明日跨年", fetch_vars.expand("{{明日}}", dec) == "2027-01-01",
          fetch_vars.expand("{{明日}}", dec))
    jan = datetime(2026, 1, 31, 9, 0, 0)
    check("1 月的上月末日", fetch_vars.expand("{{上月末日}}", jan) == "2025-12-31",
          fetch_vars.expand("{{上月末日}}", jan))
    check("2 月末是 28 天", fetch_vars.expand("{{本月末日}}",
                                            datetime(2026, 2, 5, 8, 0))
          == "2026-02-28")
    check("闰年 2028-02", fetch_vars.expand("{{本月末日}}",
                                           datetime(2028, 2, 5, 8, 0))
          == "2028-02-29")

    print("6) 整个请求体一起替换")
    req = {"method": "eoms.report.platformkpi", "v": "2",
           "reportid": "{{今日}}", "beginTime": "{{本月首日}} 00:00:00",
           "endTime": "{{本月末日}} 23:59:59",
           "extra": ["{{上月", "]"], "fixed": "2026-01-01"}
    got = fetch_vars.render(req, now)
    check("字典里的都替换了", got["beginTime"] == "2026-10-01 00:00:00"
          and got["endTime"] == "2026-10-31 23:59:59", got)
    check("reportid 也能带上动态日期", got["reportid"] == "2026-10-31",
          got["reportid"])
    check("固定值不受影响", got["fixed"] == "2026-01-01")
    check("列表里的也替换", got["extra"] == ["{{上月", "]"], got["extra"])
    check("非字符串原样", fetch_vars.render(3, now) == 3)


def main():
    t_guess()
    t_parse()
    tmp = tempfile.mkdtemp(prefix="qljsonrep_")
    try:
        t_write(tmp)
    finally:
        import shutil
        shutil.rmtree(tmp, ignore_errors=True)
    t_vars()
    print(f"\n结果：通过 {PASS}，失败 {FAIL}")
    return 1 if FAIL else 0


if __name__ == "__main__":
    os.chdir(os.path.dirname(os.path.abspath(__file__)))
    sys.exit(main())
