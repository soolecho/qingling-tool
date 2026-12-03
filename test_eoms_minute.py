# -*- coding: utf-8 -*-
"""EOMS「分钟粒度却写到秒」的自动纠正（2026-11-02「当月全量」事故）。

后缀 @@@MINUTE（老写法 @@ @//minute/）= 接口按「分钟」解析起止时间。
{{区间起}}/{{区间止}} 默认精确到秒（00:00:00），配上 MINUTE 后缀后
服务端解析失败 → 回错误结构（title + 两个字的 data、没有数组），
一行都取不到。程序现在自动把秒去掉再发，预览里写一句为什么。

    python test_eoms_minute.py
"""
import os
import sys
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import fetch_json
import fetch_vars

PASS, FAIL = 0, 0
NOW = datetime(2026, 11, 2, 13, 36, 0)   # 月头 2 号，截止 5 号 → 按上月算


def check(name, cond, extra=""):
    global PASS, FAIL
    if cond:
        PASS += 1
        print(f"  [OK] {name}")
    else:
        FAIL += 1
        print(f"  [FAIL] {name} {extra}")


def item(body, **kw):
    it = {"name": "当月全量", "url": "http://x/gate", "body": body}
    it.update(kw)
    return it


def t_trim():
    print("1) 区间串：MINUTE 粒度 + 带秒 → 自动去掉秒")
    raw = '{"ywsl_time": "{{区间起}}~~{{区间止}}@@@MINUTE"}'
    got = fetch_json.body_obj(item(raw, rollover_day=5), NOW)
    check("秒没了", got["ywsl_time"] ==
          "2026-10-01 00:00~~2026-10-31 23:59@@@MINUTE", got["ywsl_time"])
    check("后缀原样", got["ywsl_time"].endswith("@@@" "MINUTE"))

    # 老写法 @//minute/ 也算「分钟」粒度
    raw2 = '{"end_time": "{{区间起}}~~{{区间止}}@@ @//minute/"}'
    got2 = fetch_json.body_obj(item(raw2, rollover_day=5), NOW)
    check("@//minute/ 也去秒", got2["end_time"] ==
          "2026-10-01 00:00~~2026-10-31 23:59@@ @//minute/", got2["end_time"])


def t_no_touch():
    print("2) 不该动的别动")
    # 后缀不是分钟粒度 → 一个字不碰
    raw = '{"t": "{{区间起}}~~{{区间止}}@@@SECOND"}'
    got = fetch_json.body_obj(item(raw, rollover_day=5), NOW)
    check("SECOND 粒度保留秒", got["t"].endswith("23:59:59@@@SECOND"), got["t"])
    # 没有后缀的普通区间 → 不碰
    raw2 = '{"t": "{{区间起}}~~{{区间止}}"}'
    got2 = fetch_json.body_obj(item(raw2, rollover_day=5), NOW)
    check("没后缀不碰", got2["t"].endswith("23:59:59"), got2["t"])
    # 本来就到分 → 不碰
    raw3 = '{"t": "2026-10-01 00:00~~2026-10-31 23:59@@@MINUTE"}'
    got3 = fetch_json.body_obj(item(raw3), NOW)
    check("本来就到分不碰", got3["t"] == "2026-10-01 00:00~~2026-10-31 23:59@@@MINUTE",
          got3["t"])
    # 普通时间值 / 非区间串不碰
    raw4 = '{"a": "2026-10-01 00:00:00", "b": "@@@MINUTE", "c": 123}'
    got4 = fetch_json.body_obj(item(raw4), NOW)
    check("普通时间不碰", got4["a"] == "2026-10-01 00:00:00", got4["a"])
    check("只有后缀的走置空，不当区间修", got4["b"] == "", got4["b"])
    check("数字不碰", got4["c"] == 123)
    # 嵌套也照顾到
    raw5 = '{"inner": {"t": "{{区间起}}~~{{区间止}}@@@MINUTE"}}'
    got5 = fetch_json.body_obj(item(raw5, rollover_day=5), NOW)
    check("嵌套 dict 里也去秒",
          got5["inner"]["t"] == "2026-10-01 00:00~~2026-10-31 23:59@@@MINUTE",
          got5["inner"]["t"])


def t_notes():
    print("3) 自检要说人话：改了哪个字段、改成了什么")
    raw = ('{"reportId": "1", "ywsl_time": "{{区间起}}~~{{区间止}}@@@MINUTE",'
           ' "end_time": "@@@MINUTE"}')
    body, notes = fetch_json.check_body(item(raw, rollover_day=5), NOW)
    joined = "\n".join(notes)
    check("有去秒那句", "自动去掉秒" in joined, joined)
    check("点名 ywsl_time", "ywsl_time" in joined, joined)
    check("给出改后的值", "2026-10-01 00:00~~2026-10-31 23:59@@@MINUTE" in joined,
          joined)
    check("给出配置写法", "{{区间起:%Y-%m-%d %H:%M}}" in joined, joined)
    check("只有后缀的 end_time 照旧置空", body["end_time"] == "", body["end_time"])
    check("置空提示照旧", "已按「不筛这一项」发" in joined, joined)
    check("发出去的 body 是去秒后的", body["ywsl_time"] ==
          "2026-10-01 00:00~~2026-10-31 23:59@@@MINUTE", body["ywsl_time"])

    txt = fetch_json.preview(item(raw, rollover_day=5), NOW)
    check("预览里也看得到", "自动去掉秒" in txt)


def t_regress():
    print("4) 回归：老配置（硬写死、到分）行为完全不变")
    raw = ('{"reportId": "1", '
           '"ywsl_time": "2026-10-01 00:00~~2026-10-31 23:59@@@MINUTE", '
           '"end_time": "@@ @//minute/", "send_time": "@@ @//minute/"}')
    body, notes = fetch_json.check_body(item(raw), NOW)
    check("到分的原值不动", body["ywsl_time"] ==
          "2026-10-01 00:00~~2026-10-31 23:59@@@MINUTE", body["ywsl_time"])
    check("只有后缀的置空", body["end_time"] == "" and body["send_time"] == "")
    joined = "\n".join(notes)
    check("没有去秒那句", "自动去掉秒" not in joined, joined)
    check("有置空那句", "已按「不筛这一项」发" in joined, joined)

    # blank=False（删字段那版）也照旧
    body2 = fetch_json.body_obj(item(raw), NOW, blank=False)
    check("删字段照旧", "end_time" not in body2 and "send_time" not in body2,
          list(body2))

    # 占位符展开本身（render 路径）没被改坏
    got = fetch_vars.expand("{{区间起}}~~{{区间止}}", NOW, rollover_day=5)
    check("expand 还是到秒（纠正在发送层做）",
          got == "2026-10-01 00:00:00~~2026-10-31 23:59:59", got)


def t_presets():
    print("5) 界面预设：有「到分」那两项可选")
    labels = [p[0] for p in fetch_vars.PRESETS]
    check("起点（到分）在", "自动月区间·起点（到分）" in labels, labels)
    check("结尾（到分）在", "自动月区间·结尾（到分）" in labels, labels)
    d = dict(fetch_vars.PRESETS)
    check("展开到分", fetch_vars.expand(
        d["自动月区间·起点（到分）"], NOW, rollover_day=5) == "2026-10-01 00:00")
    check("结尾展开到分", fetch_vars.expand(
        d["自动月区间·结尾（到分）"], NOW, rollover_day=5) == "2026-10-31 23:59")


def main():
    t_trim()
    t_no_touch()
    t_notes()
    t_regress()
    t_presets()
    print(f"\n结果：通过 {PASS}，失败 {FAIL}")
    return 1 if FAIL else 0


if __name__ == "__main__":
    os.chdir(os.path.dirname(os.path.abspath(__file__)))
    sys.exit(main())
