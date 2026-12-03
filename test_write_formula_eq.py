# -*- coding: utf-8 -*-
"""XML 引擎写出来的公式必须只有一个开头的 =。

踩过的坑：``_regex_translate`` / openpyxl 的 ``Translator`` 返回的公式串本来
就带 "="，调用处又拼了一个，于是 <f> 里存成 ``=IF(...)``，openpyxl 读回来
是 ``==IF(...)``，Excel/WPS 打开那几列全是坏的 —— 而且只有在「数据行数 >
模板行数」时才会走到这条分支，小样本试不出来。

顺带覆盖同一批改动里的两件事：
  · 模板旧数据比本次多（行多/列多）时，多出来的必须清掉；
  · 源表带 3 行导出抬头时，按第 4 行取列名。

跑法：python test_write_formula_eq.py
"""
import os
import sys
import tempfile
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import openpyxl
import pandas as pd

import pipeline

_ok = _fail = 0


def check(name, cond, detail=""):
    global _ok, _fail
    if cond:
        _ok += 1
        print(f"  [OK]   {name}")
    else:
        _fail += 1
        print(f"  [FAIL] {name}" + (f"\n         {detail}" if detail else ""))


tmp = tempfile.mkdtemp(prefix="qlf_")


def make_template(path, old_rows=1):
    """表头在第 1 行，A 列公式、B 列数据；预置 old_rows 行旧数据。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "数据"
    ws["A1"] = "算出来的"
    ws["B1"] = "原始值"
    for i in range(old_rows):
        r = 2 + i
        ws.cell(row=r, column=1, value=f"=B{r}*2")
        ws.cell(row=r, column=2, value=i + 1)
    # 旧数据多出来的列：本次不写，必须被清掉
    for i in range(old_rows):
        ws.cell(row=2 + i, column=5, value="旧的残留")
    wb.save(path)
    return path


tpl = make_template(os.path.join(tmp, "tpl.xlsx"), old_rows=1)
out = os.path.join(tmp, "out.xlsx")
df = pd.DataFrame({"原始值": [10, 20, 30, 40]})
pipeline.write_template(
    tpl, out,
    [{"sheet": "数据", "df": df, "start_col": "B", "columns": ["原始值"],
      "header_row": 1, "write_header": True, "formula_cols": ["A"],
      "formula_template_row": 2, "text_cols": [], "full_replace": True,
      "overwrite_template": False}],
    log=lambda *a: None, engine="xml")

print("1) 数据行比模板多时，公式外推不能出现 ==")
with zipfile.ZipFile(out) as z:
    xml = z.read("xl/worksheets/sheet1.xml").decode("utf-8")
check("XML 里没有 <f>= 这种双等号", "<f>=" not in xml,
      [s for s in xml.split("<c ")[:6]])
wb = openpyxl.load_workbook(out, data_only=False)
ws = wb["数据"]
vals = [ws.cell(row=r, column=1).value for r in range(2, 6)]
check("A2..A5 都是单等号公式",
      all(isinstance(v, str) and v.startswith("=") and not v.startswith("==")
          for v in vals), vals)
check("公式的行号跟着走", vals[3] == "=B5*2", vals)
wb.close()

print("2) 旧数据比本次多出来的行/列必须清掉")
check("多余列 E 已被清空",
      openpyxl.load_workbook(out)["数据"]["E2"].value is None,
      openpyxl.load_workbook(out)["数据"]["E2"].value)

# 本次只写 4 行，模板若有 10 行旧数据，输出必须只剩 5 行（含表头）
tpl2 = make_template(os.path.join(tmp, "tpl2.xlsx"), old_rows=10)
out2 = os.path.join(tmp, "out2.xlsx")
pipeline.write_template(
    tpl2, out2,
    [{"sheet": "数据", "df": df, "start_col": "B", "columns": ["原始值"],
      "header_row": 1, "write_header": True, "formula_cols": ["A"],
      "formula_template_row": 2, "text_cols": [], "full_replace": True,
      "overwrite_template": False}],
    log=lambda *a: None, engine="xml")
wb = openpyxl.load_workbook(out2, read_only=True)
ws = wb["数据"]
check("行数缩到 5（1 表头 + 4 数据）", ws.max_row == 5, ws.max_row)
check("第 6 行确实没了",
      all(v is None for v in next(ws.iter_rows(
          min_row=6, max_row=6, values_only=True), ())))
wb.close()

print("3) 源表带导出抬头：自动按第 4 行取列名")
head = [["家客工单导出", None, None],
        [None, None, None],
        ["查询时间段:", "2026-10-01 00:00~~2026-10-29 00:00", None],
        ["序号", "工单编号", "所属工单池"],
        ["1", "SD-001", "池外工单"]]
check("表头行判定为第 4 行（下标 3）",
      pipeline.detect_header_row(head) == 3, pipeline.detect_header_row(head))
check("正常表不动",
      pipeline.detect_header_row([["工单编号", "主题", "池"]]) == 0)
check("只有 2 列的表也不乱动",
      pipeline.detect_header_row([["区县", None], ["城阳", "1"]]) == 0)
check("长句说明行不会被当表头",
      pipeline.detect_header_row([["这是一段很长的说明文字" * 4, "说明", "说明"]]) == 0)

print(f"\n{_ok} 过 / {_fail} 失败")
sys.exit(1 if _fail else 0)
