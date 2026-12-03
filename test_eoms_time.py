# -*- coding: utf-8 -*-
"""EOMS 的「区间 + 粒度」时间写法 + 响应结构不对时的诊断。

EOMS 的时间参数长这样（不是普通 datetime）：

    2025-09-01 00:00~~2026-10-29 00:00@@ @//minute/

用户原话是「我要把最后时间改成获取现在的」。整串换成一个 {{今日}} 会把
~~ / @@ / @//minute/ 全丢掉 → 接口报参数错，所以这里专门测「只换一头」。

    python test_eoms_time.py
"""
import os
import sys
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import fetch_json
import fetch_vars
import json_report

PASS, FAIL = 0, 0
NOW = datetime(2026, 10, 31, 17, 53, 24)
RAW = "2025-09-01 00:00~~2026-10-29 00:00@@ @//minute/"


def check(name, cond, extra=""):
    global PASS, FAIL
    if cond:
        PASS += 1
        print(f"  [OK] {name}")
    else:
        FAIL += 1
        print(f"  [FAIL] {name} {extra}")


def t_split():
    print("1) 拆开 EOMS 区间串")
    p = fetch_vars.eoms_split(RAW)
    check("认出来了", bool(p), p)
    check("开始", p and p["start"] == "2025-09-01 00:00", p and p["start"])
    check("结束", p and p["end"] == "2026-10-29 00:00", p and p["end"])
    check("后缀带 @@ 原样", p and p["tail"] == "@@ @//minute/",
          p and p["tail"])
    check("普通 datetime 不误判",
          fetch_vars.eoms_split("2026-10-01 00:00:00") is None)
    check("单个 @@ 不误判",
          fetch_vars.eoms_split("@@ @//minute/") is None)
    check("非字符串返回 None", fetch_vars.eoms_split(None) is None)
    # 有的报表只写两头、不带 @@ 粒度
    p2 = fetch_vars.eoms_split("2025-09-01~~2026-10-29")
    check("没有 @@ 的区间也认", p2 and p2["start"] == "2025-09-01"
          and p2["tail"] == "", p2)
    check("没有 @@ 也能只换结尾",
          fetch_vars.expand(fetch_vars.eoms_retime("2025-09-01~~2026-10-29"),
                            NOW) == "2025-09-01~~2026-10-31", 
          fetch_vars.expand(fetch_vars.eoms_retime("2025-09-01~~2026-10-29"),
                            NOW))


def t_retime():
    print("2) 只换结尾（用户要的就是这个）")
    got = fetch_vars.eoms_retime(RAW)
    check("结尾换成 {{现在}}", got ==
          "2025-09-01 00:00~~{{现在:%Y-%m-%d %H:%M}}@@ @//minute/", got)
    check("开始时原样留着", got.startswith("2025-09-01 00:00~~"))
    check("粒度原样留着", got.endswith("@@ @//minute/"))
    real = fetch_vars.expand(got, NOW)
    check("跑起来结尾就是现在",
          real == "2025-09-01 00:00~~2026-10-31 17:53@@ @//minute/", real)

    m = fetch_vars.eoms_retime(RAW, "month")
    check("起点换本月第一天时带上原来的 00:00",
          m.startswith("{{本月首日}} 00:00~~"), m)
    check("起点算出来是 1 号",
          fetch_vars.expand(m, NOW).startswith("2026-10-01 00:00~~"),
          fetch_vars.expand(m, NOW))

    d = fetch_vars.eoms_retime(RAW, "today")
    check("起点换今日", fetch_vars.expand(d, NOW).startswith("2026-10-31 00:00~~"),
          d)

    # 精度跟着原值走：到秒的就到秒，接口对多余的 :00 也会挑
    sec = fetch_vars.eoms_retime(
        "2025-09-01 00:00:00~~2026-10-29 00:00:00@@ @//minute/")
    check("原来到秒 → 现在也到秒", "{{现在:%Y-%m-%d %H:%M:%S}}" in sec, sec)
    day = fetch_vars.eoms_retime("2025-09-01~~2026-10-29@@ @//minute/")
    check("原来只有日期 → 现在也只到日", "{{现在:%Y-%m-%d}}" in day, day)

    # 用户手改过的（已经是占位符）不动
    hand = "{{上月首日}} 00:00~~{{现在}}@@ @//minute/"
    check("已经手写过的不覆盖", fetch_vars.eoms_retime(hand) == hand,
          fetch_vars.eoms_retime(hand))
    check("不是区间串就原样返回",
          fetch_vars.eoms_retime("2026-10-01") == "2026-10-01")


def t_guess():
    print("3) 提取可变字段时不再把整串改坏")
    body = {"reportId": "20140910021531970", "city_name,=": "青岛",
            "form_state,in": "运行中", "ywsl_time": RAW,
            "end_time": "@@ @//minute/", "send_time": "@@ @//minute/"}
    vs = {v["key"]: v for v in fetch_json.guess_vars(body)}
    check("ywsl_time 被挑出来了", "ywsl_time" in vs, list(vs))
    val = (vs.get("ywsl_time") or {}).get("value", "")
    check("值里结构还在", "~~" in val and val.endswith("@@ @//minute/"), val)
    check("值里结尾是「现在」", "{{现在:%Y-%m-%d %H:%M}}" in val, val)
    check("开始时间没被改", val.startswith("2025-09-01 00:00~~"), val)

    # 单存的 @//minute/ 不是时间，别当成时间字段瞎换
    check("end_time 只是粒度后缀 → 不当时间处理",
          "{{" not in (vs.get("end_time") or {}).get("value", ""),
          (vs.get("end_time") or {}).get("value"))


def t_apply():
    print("4) 走完整链路：模板不动，发出去的是现在的结尾")
    it = {"name": "延伸服务", "url": "http://x/gate",
          "body": '{"reportId": "1", "ywsl_time": "%s"}' % RAW,
          "vars": [{"key": "ywsl_time", "mode": "time",
                    "value": fetch_vars.eoms_retime(RAW)}]}
    got = fetch_json.body_obj(it, NOW)
    check("发出去的结尾=现在",
          got["ywsl_time"] == "2025-09-01 00:00~~2026-10-31 17:53@@ @//minute/",
          got["ywsl_time"])
    check("reportId 没被碰", got["reportId"] == "1", got["reportId"])
    txt = fetch_json.preview(it, NOW)
    check("预览里能看到真值", "2026-10-31 17:53" in txt)


def t_shape():
    print("5) 结构对不上时给得出人话")
    good = {"title": {"A": "甲", "B": "乙"},
            "data": {"totalCount": 2, "root": [{"A": 1, "B": 2}]}}
    g = json_report.guess_paths(good)
    check("正常结构的建议路径", g["rows_path"] == "data.root", g)

    # 第二种结构：行在 data 下（不是 data.root）→ 配的 data.root 取不到
    other = {"title": {"A": "甲"},
             "data": [{"A": 1}, {"A": 2}, {"A": 3}]}
    info = {}
    heads, cols, rows = json_report.parse(other, {"rows_path": "data.root"},
                                          info)
    check("自动识别到 data", info.get("rows_path_used") == "data", info)
    check("标了「自动改的」", info.get("auto_rows") is True, info)
    check("数据真出来了", len(rows) == 3, len(rows))

    # 接口直接报错：一句人话 + 结构摊开
    bad = {"code": -1, "msg": "参数 ywsl_time 格式不正确"}
    info2 = {}
    h2, c2, r2 = json_report.parse(bad, {"rows_path": "data.root"}, info2)
    check("没行就没表头", not c2 and not r2)
    lines = info2.get("shape") or []
    joined = "\n".join(lines)
    check("把接口那句话捞出来了", "参数 ywsl_time 格式不正确" in joined, joined)
    check("列了顶层字段", "顶层字段" in joined and "code" in joined, joined)
    check("明确说了没找到数组", "没找到" in joined, joined)
    # 用户手上真的能照做：报错文案里带上了这些行
    txt = fetch_json.no_rows_text({"table": {"rows_path": "data.root"}}, bad,
                                  info2)
    check("报错消息能落到界面", "没找到数据行" in txt and "顶层字段" in txt, txt)
    check("没数组就别说「改路径」", "改「数据行路径」" not in txt, txt)

    # 空数组：要能一眼看出「接口认了参数、这次真没数据」，别让人白改路径
    empty0 = {"title": {"A": "甲"}, "data": {"totalCount": 0, "root": []}}
    lines0 = "\n".join(json_report.shape(empty0))
    check("空数组标成「真没数据」", "空数组" in lines0 and "没给数据" in lines0,
          lines0)

    # 空数组是「这次真没数据」，不该再去猜别的路径
    empty = {"data": {"root": []}, "title": {"A": "甲"}}
    info3 = {}
    json_report.parse(empty, {"rows_path": "data.root"}, info3)
    check("空数组不瞎猜", not info3.get("auto_rows"), info3)


def main():
    t_split()
    t_retime()
    t_guess()
    t_apply()
    t_shape()
    print(f"\n结果：通过 {PASS}，失败 {FAIL}")
    return 1 if FAIL else 0


if __name__ == "__main__":
    os.chdir(os.path.dirname(os.path.abspath(__file__)))
    sys.exit(main())
