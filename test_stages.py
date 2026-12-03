# -*- coding: utf-8 -*-
"""数据段（多源文件 → 同一成品多个 sheet）测试。

覆盖：
  1. 老配置（没有 stages）仍然当成一段，行为不变
  2. 两段各读各的源文件、各按各的筛选、写进同一个成品的两个 sheet
  3. 某段源文件缺失 → 跳过该段，其余照常，返回里标 skipped
  4. 段字段缺省时向顶层回退
  5. 明道云配置按段合并（授权用全局、目标表用段内）

跑法：python test_stages.py
"""
import copy
import io
import os
import sys
import tempfile

sys.path.insert(0, os.getcwd())

from openpyxl import Workbook, load_workbook

import stages as st_mod
from defaults import DEFAULT_CONFIG
from pipeline import run_pipeline, SkipRun

FAILED = []


def chk(name, cond, extra=""):
    print(("  [OK]   " if cond else "  [FAIL] ") + name
          + ("" if cond else f"   << {extra}"))
    if not cond:
        FAILED.append(name)


def make_template(tmp):
    wb = Workbook()
    a = wb.active
    a.title = "段A"
    a.cell(row=1, column=1, value="占位")
    b = wb.create_sheet("段B")
    b.cell(row=1, column=1, value="占位")
    p = os.path.join(tmp, "模板.xlsx")
    wb.save(p)
    return p


def make_csv(tmp, name, text, enc="gbk"):
    p = os.path.join(tmp, name)
    with io.open(p, "w", encoding=enc, newline="") as f:
        f.write(text)
    return p


def sheet_cfg(name):
    return {"sheet": name, "start_col": "A", "columns": [],
            "formula_cols": [], "formula_template_row": None,
            "text_cols": [], "full_replace": True,
            "overwrite_template": False}


def base_cfg(tmp, tpl):
    cfg = copy.deepcopy(DEFAULT_CONFIG)
    cfg["template"].update({
        "path": tpl, "engine": "xml",
        "output_dir": os.path.join(tmp, "out"),
        "sheets": [sheet_cfg("段A")],
    })
    cfg["images"] = []
    cfg["mingdao"]["prefilter"] = {"pull": False}
    cfg["mingdao"]["push_enabled"] = False
    return cfg


def main():
    tmp = tempfile.mkdtemp(prefix="qlstage_")
    tpl = make_template(tmp)

    csv_a = make_csv(tmp, "第一份.csv",
                     "区县,工单编号\n市南,GD-001\n市北,GD-002\n")
    csv_b = make_csv(tmp, "第二份.csv",
                     "站名,数量\n一号站,3\n二号站,5\n三号站,7\n")
    missing = os.path.join(tmp, "第三份.csv")

    print("1) 配置规范化：老配置 = 一段")
    flat = base_cfg(tmp, tpl)
    flat["zip"].update({"mode": "file", "path": csv_a, "min_age_sec": 0})
    got = st_mod.normalize_stages(flat)
    chk("没有 stages 时合成 1 段", len(got) == 1, len(got))
    chk("段的来源就是顶层 zip", got[0]["zip"].get("path") == csv_a,
        got[0]["zip"].get("path"))
    chk("段的 sheet 就是 template.sheets",
        [s["sheet"] for s in got[0]["sheets"]] == ["段A"],
        got[0]["sheets"])
    chk("默认缺文件行为是跳过", got[0]["on_missing"] == "skip",
        got[0].get("on_missing"))

    print("2) 两段各写各的 sheet（各带各的筛选）")
    cfg = base_cfg(tmp, tpl)
    cfg["stages"] = [
        {"name": "第一段", "zip": {"mode": "file", "path": csv_a,
                                   "min_age_sec": 0},
         "filter": {"enabled": False},
         "sheets": [sheet_cfg("段A")]},
        {"name": "第二段", "zip": {"mode": "file", "path": csv_b,
                                   "min_age_sec": 0},
         # 只留数量 > 3 的行，验证筛选是按段生效的
         "filter": {"enabled": True, "logic": "and",
                    "conditions": [{"column": "数量", "op": "gt",
                                    "value": "3"}]},
         "sheets": [sheet_cfg("段B")]},
    ]
    lines = []
    res = run_pipeline(cfg, log=lines.append)
    chk("成品生成出来了", os.path.exists(res["output_xlsx"]),
        res.get("output_xlsx"))
    reps = res.get("stages") or []
    chk("返回里有两段的报告", len(reps) == 2, reps)
    chk("第一段 2 行", reps and reps[0].get("rows") == 2, reps)
    chk("第二段按筛选只剩 2 行", reps and reps[1].get("rows") == 2, reps)
    chk("总行数是两段之和", res.get("row_count") == 4, res.get("row_count"))

    wb = load_workbook(res["output_xlsx"])
    a, b = wb["段A"], wb["段B"]
    chk("段A 表头是工单编号", a.cell(row=1, column=2).value == "工单编号",
        a.cell(row=1, column=2).value)
    chk("段A 第2行 GD-001", a.cell(row=2, column=2).value == "GD-001",
        a.cell(row=2, column=2).value)
    chk("段B 表头是数量", b.cell(row=1, column=2).value == "数量",
        b.cell(row=1, column=2).value)
    # 数量>3 的两行：一号站不满足，二/三号站满足
    chk("段B 第一行数据是二号站", b.cell(row=2, column=1).value == "二号站",
        b.cell(row=2, column=1).value)

    print("3) 某段源文件缺失 → 跳过该段，其余照常")
    cfg2 = copy.deepcopy(cfg)
    cfg2["stages"][1]["zip"]["path"] = missing
    lines2 = []
    res2 = run_pipeline(cfg2, log=lines2.append)
    reps2 = res2.get("stages") or []
    chk("成品仍然生成", os.path.exists(res2["output_xlsx"]))
    chk("第二段标记为跳过", len(reps2) == 2 and reps2[1].get("skipped") is True,
        reps2)
    chk("跳过原因里有文件名/文件不存在",
        any("不存在" in str(r.get("reason")) or "找不到" in str(r.get("reason"))
            for r in reps2 if r.get("skipped")), reps2)
    chk("日志提示保持模板原样",
        any("保持模板原样" in x for x in lines2),
        [x for x in lines2 if "跳过" in x][:2])
    wb2 = load_workbook(res2["output_xlsx"])
    chk("段A 照常有数据", wb2["段A"].cell(row=2, column=2).value == "GD-001",
        wb2["段A"].cell(row=2, column=2).value)

    print("4) fail 模式下缺文件 → 整个任务失败")
    cfg3 = copy.deepcopy(cfg2)
    cfg3["stages"][1]["on_missing"] = "fail"
    try:
        run_pipeline(cfg3, log=lambda *_: None)
        chk("应当抛异常", False, "没有抛")
    except SkipRun:
        chk("应当抛 PipelineError 而不是 SkipRun", False, "抛了 SkipRun")
    except Exception as e:
        chk("抛出了错误并带上段名", "第二段" in str(e), str(e)[:120])

    print("5) 全部段都缺文件 → 判跳过（定时任务不重复报错）")
    cfg4 = copy.deepcopy(cfg2)
    cfg4["stages"][0]["zip"]["path"] = missing
    try:
        run_pipeline(cfg4, log=lambda *_: None)
        chk("应当抛 SkipRun", False, "没有抛")
    except SkipRun as e:
        chk("抛 SkipRun（不是失败）", True, str(e)[:80])

    print("6) 段字段缺省时向顶层回退")
    cfg5 = base_cfg(tmp, tpl)
    cfg5["zip"].update({"mode": "file", "path": csv_a, "min_age_sec": 0})
    cfg5["stages"] = [{"name": "只写了名字"}]
    got5 = st_mod.normalize_stages(cfg5)
    chk("来源回退到顶层 zip", got5[0]["zip"].get("path") == csv_a,
        got5[0]["zip"].get("path"))
    chk("sheet 回退到 template.sheets",
        [s["sheet"] for s in got5[0]["sheets"]] == ["段A"],
        got5[0]["sheets"])

    print("7) 明道云：授权用全局、目标用段内")
    g = {"app_key": "AK", "secret_key": "SK", "base_url": "http://x",
         "worksheet_id": "global_ws", "mode": "summary",
         "detail": {"sheet": "段A", "col_map": {"a": "c1"}}}
    s = {"worksheet_id": "stage_ws", "mode": "detail",
         "detail": {"sheet": "段B", "col_map": {"b": "c2"}}}
    md = st_mod.merge_mingdao(g, s)
    chk("目标工作表用段内的", md["worksheet_id"] == "stage_ws",
        md["worksheet_id"])
    chk("授权用全局的", md["app_key"] == "AK", md.get("app_key"))
    chk("模式用段内的", md["mode"] == "detail", md.get("mode"))
    chk("detail 以段内为准且不丢全局子项",
        md["detail"].get("sheet") == "段B"
        and md["detail"].get("col_map") == {"b": "c2"}, md["detail"])

    print()
    if FAILED:
        print(f"FAILED {len(FAILED)}: " + "、".join(FAILED))
        return 1
    print("STAGE TESTS PASS")
    return 0


if __name__ == "__main__":
    sys.exit(main())
