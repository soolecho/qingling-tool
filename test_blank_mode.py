# -*- coding: utf-8 -*-
"""空值写法：dash（默认，写 "-"）/ blank（留空）。

背景（2026-11-15）：用户换的新模板里公式用 "" 判空，我们却按老规矩把空格
写成 "-"，永远匹配不上。于是给每张写入 Sheet 加了个 blank_mode：
  dash  = 写 "-"，和网页导出一致，老模板公式靠 AJ2="-" 判「无首约」；
  blank = 留真空单元格，模板公式用 ="" / ISBLANK() 时选。

两条都要保证：值写对、样式不乱、老任务文件（没有这个字段）行为不变。
"""
import datetime
import os
import sys
import tempfile

sys.path.insert(0, os.getcwd())

import openpyxl
import pandas as pd

import pipeline

FAILED = []


def chk(name, cond, extra=""):
    print(("  [OK]   " if cond else "  [FAIL] ") + name
          + ("" if cond else f"   << {extra}"))
    if not cond:
        FAILED.append(name)


TMP = tempfile.mkdtemp(prefix="blankmode_")


def make_tpl(path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "明细"
    ws["A1"] = "首约安装时间"
    ws["B1"] = "工单编号"
    wb.save(path)
    return path


def write(path, mode):
    df = pd.DataFrame({
        "首约安装时间": ["2026-11-04 18:00:00", None, "-", "2026-11-05"],
        "工单编号": ["SD-1", "SD-2", "SD-3", "SD-4"],
    })
    item = {
        "sheet": "明细", "df": df, "header_row": 1, "write_header": True,
        "columns": ["首约安装时间", "工单编号"], "start_col": "A",
        "formula_cols": [], "text_cols": [], "full_replace": True,
        "formula_template_row": 2,
    }
    if mode is not None:
        item["blank_mode"] = mode
    logs = []
    pipeline._write_template_xml(make_tpl(path + ".tpl.xlsx"), path,
                                 [item], logs.append)
    return logs


def main():
    print("1) 默认（没写 blank_mode）→ 空值写 '-'，老任务行为不变")
    out = os.path.join(TMP, "o1.xlsx")
    write(out, None)
    wb = openpyxl.load_workbook(out)
    ws = wb["明细"]
    chk("A2 有值", isinstance(ws["A2"].value, datetime.datetime), ws["A2"].value)
    chk("A3 空 → '-'", ws["A3"].value == "-", ws["A3"].value)
    chk("A4 '-' 原样", ws["A4"].value == "-", ws["A4"].value)
    chk("A5 日期", isinstance(ws["A5"].value, datetime.datetime), ws["A5"].value)
    wb.close()

    print("2) blank_mode=blank → 空值留空（真空白单元格）")
    out2 = os.path.join(TMP, "o2.xlsx")
    logs = write(out2, "blank")
    wb = openpyxl.load_workbook(out2)
    ws = wb["明细"]
    chk("A3 是空（None）", ws["A3"].value is None, ws["A3"].value)
    chk("A2 日期仍在", isinstance(ws["A2"].value, datetime.datetime),
        ws["A2"].value)
    chk("A2 日期格式仍在", "yyyy" in ws["A2"].number_format.lower(),
        ws["A2"].number_format)
    chk("A4 源里写的 '-' 原样保留", ws["A4"].value == "-", ws["A4"].value)
    chk("日志说明留空", any("留空" in x for x in logs),
        [x for x in logs if "空" in x])
    wb.close()

    print("3) mode 写法容错（大小写/中文）")
    for m in ("blank", "BLANK", "  Blank ", "留空"):
        chk(f"{m!r} 认作留空", pipeline._blank_keep_blank(
            {"blank_mode": m}) is True, m)
    for m in ("dash", "", None, "随便"):
        chk(f"{m!r} 认作写 -", pipeline._blank_keep_blank(
            {"blank_mode": m}) is False, m)

    print("4) 配置能落到任务文件并原样回读（stages 归一化不吞字段）")
    import stages
    cfg = {"template": {"sheets": [{"sheet": "明细", "blank_mode": "blank"}]},
           "stages": []}
    norm = stages.normalize_stages(cfg)
    got = None
    for st in norm:
        for s in st.get("sheets") or []:
            if s.get("sheet") == "明细":
                got = s.get("blank_mode")
    chk("normalize 后 blank_mode 还在", got == "blank", got)

    print()
    if FAILED:
        print(f"❌ {len(FAILED)} 项没通过：" + "、".join(FAILED))
        return 1
    print("✅ 全部通过")
    return 0


if __name__ == "__main__":
    sys.exit(main())
