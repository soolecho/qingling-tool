# -*- coding: utf-8 -*-
"""写入表格时的「文本数字」净化

现场问题：原始表某列只要混了 `-`/空值/文字，pandas 就把整列读成字符串，
`"123"` 写进 xlsx 变成「文本数字」（Excel 左上角绿三角）。续写的公式
（VLOOKUP / SUMIF / COUNTIF / MATCH）按**类型**匹配，文本 "123" 找不到
数字 123，于是全是 #N/A 或少算。

覆盖：
  1. coerce_number 的转换与「绝不该转」的清单
  2. XML 引擎：数字列真写成数值（data_type == 'n'）
  3. 前导零编号、千分位、百分号、超长数字保持文本
  4. text_cols 指定的列强制保持文本
  5. '-' 空值占位仍是文本 '-'（跟原来一致）
  6. 日志提示转了多少个
  7. 表头不会被转成数字

跑法：python test_numeric_cell.py
"""
import os
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import openpyxl
import pandas as pd
from openpyxl import Workbook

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


def eq(name, got, want):
    check(name, got == want, f"得到 {got!r}，期望 {want!r}")


# ---------------------------------------------------------------- 1
print("1) coerce_number：该转的转")
cases = [
    ("123", 123), ("0", 0), ("-5", -5), ("12.5", 12.5), ("0.5", 0.5),
    ("  42  ", 42),                     # 前后空格无意义
    ("2026", 2026),
]
for raw, want in cases:
    got = pipeline.coerce_number(raw)
    check(f"{raw!r} → {want!r}", got == want and type(got) is type(want),
          f"得到 {got!r} ({type(got).__name__})")

print("2) coerce_number：绝不能转的（转了会改值/丢前导零）")
keep = ["0138", "007", "0.50x", "1,234", "50%", "1e5", "+5",
        "1234567890123456",             # 16 位，Excel 精度边界
        "陕西省", "", "-", "nan", "3.5.2", "12 34"]
for raw in keep:
    got = pipeline.coerce_number(raw)
    check(f"{raw!r} 保持原样", got == raw, f"得到 {got!r}")

eq("已是数字的不动", pipeline.coerce_number(12.5), 12.5)
check("None 不动", pipeline.coerce_number(None) is None)
eq("bool 不动", pipeline.coerce_number(True), True)

# ---------------------------------------------------------------- 3
tmp = tempfile.mkdtemp(prefix="qlnum_")


def make_tpl(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "通报"
    for i, c in enumerate(["区县", "工单量", "编号", "备注"], 1):
        ws.cell(row=1, column=i, value=c)
    ws["E1"] = "复算"
    ws["E2"] = "=B2*2"                  # 公式列，靠外推往下填
    wb.save(path)


def items(df, text_cols=None, columns=None):
    return [{
        "sheet": "通报", "df": df, "start_col": "A",
        "columns": columns or list(df.columns),
        "header_row": 1, "write_header": True,
        "formula_cols": ["E:E"], "formula_template_row": 2,
        "text_cols": text_cols or [], "full_replace": True,
        "overwrite_template": False,
    }]


# pandas 读出来的样子：数字列里混了 '-'，整列变 object（真实现场）
df = pd.DataFrame({
    "区县": ["市南", "市北", "李沧"],
    "工单量": ["3", "10", "-"],
    "编号": ["0138", "0139", "0140"],
    "备注": ["正常", "", "待核"],
})

print("3) XML 引擎：数字列真写成数值")
tpl = os.path.join(tmp, "模板.xlsx")
make_tpl(tpl)
out = os.path.join(tmp, "成品.xlsx")
logs = []
pipeline.write_template(tpl, out, items(df), log=logs.append, engine="xml")
check("成品生成", os.path.exists(out), out)

wb = openpyxl.load_workbook(out)
ws = wb["通报"]
eq("第 2 行工单量是数字 3", ws["B2"].value, 3)
eq("B2 的 data_type 是 n", ws["B2"].data_type, "n")
eq("第 3 行工单量是数字 10", ws["B3"].value, 10)
eq("B3 的 data_type 是 n", ws["B3"].data_type, "n")
check("' - ' 那格不转（保持文本占位）", ws["B4"].value == "-",
      f"{ws['B4'].value!r} / {ws['B4'].data_type}")

print("4) 前导零编号保持文本")
eq("C2 仍是 '0138'", ws["C2"].value, "0138")
eq("C2 的 data_type 是 s", ws["C2"].data_type, "s")

print("5) 公式列照常外推，数据列没有被当成公式")
eq("E2 是公式", ws["E2"].data_type, "f")
check("E3 也有公式", ws["E3"].data_type == "f", ws["E3"].value)
eq("A2 文本", ws["A2"].value, "市南")

print("6) 日志说明转了多少个")
check("日志提到转成数值", any("文本数字" in m and "转成数值" in m for m in logs),
      logs)
check("数字是 2 个（3 和 10）",
      any("2 个" in m for m in logs if "文本数字" in m), logs)
wb.close()

# ---------------------------------------------------------------- 7
print("7) text_cols 指定的列强制保持文本")
out2 = os.path.join(tmp, "成品2.xlsx")
logs2 = []
pipeline.write_template(tpl, out2, items(df, text_cols=["B"]),
                        log=logs2.append, engine="xml")
wb2 = openpyxl.load_workbook(out2)
ws2 = wb2["通报"]
eq("B2 保持文本 '3'", ws2["B2"].value, "3")
eq("B2 的 data_type 是 s", ws2["B2"].data_type, "s")
eq("其它列照样转（B 之外的没变）", ws2["A2"].value, "市南")
wb2.close()

# ---------------------------------------------------------------- 8
print("8) 表头不会被转成数字")
df_h = pd.DataFrame({"2026": ["1"], "正常": ["2"]})
out3 = os.path.join(tmp, "成品3.xlsx")
tpl3 = os.path.join(tmp, "模板3.xlsx")
wb3 = Workbook()
ws3 = wb3.active
ws3.title = "通报"
ws3["A1"] = "2026"
ws3["B1"] = "正常"
wb3.save(tpl3)
pipeline.write_template(tpl3, out3, items(df_h), log=lambda *a: None,
                        engine="xml")
wb4 = openpyxl.load_workbook(out3)
ws4 = wb4["通报"]
eq("表头 '2026' 仍是文本", ws4["A1"].value, "2026")
eq("表头 data_type 是 s", ws4["A1"].data_type, "s")
eq("数据格 '1' 转成了数字", ws4["A2"].value, 1)
wb4.close()

# ---------------------------------------------------------------- 9
print("9) 全是数字的列（pandas 自己转成 int）不受影响")
df_n = pd.DataFrame({"区县": ["市南"], "工单量": [7], "编号": [138],
                     "备注": ["x"]})
out4 = os.path.join(tmp, "成品4.xlsx")
pipeline.write_template(tpl, out4, items(df_n), log=lambda *a: None,
                        engine="xml")
wb5 = openpyxl.load_workbook(out4)
ws5 = wb5["通报"]
eq("原本就是 int 的仍是 int", ws5["B2"].value, 7)
eq("data_type n", ws5["B2"].data_type, "n")
wb5.close()

print()
if _fail:
    print(f"✘ {_fail} 项失败，{_ok} 项通过")
    sys.exit(1)
print(f"✔ 全部 {_ok} 项通过")
