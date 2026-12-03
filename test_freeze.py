# -*- coding: utf-8 -*-
"""生成后「整本固化成值」：成品表里不留公式，只留算好的结果。

需求原话：
  「是不是可以在生成表之后所有 sheet 数据都固化成写值，这样明道云也能用，
    发送微信文件也会小」

要验证：
  1. 普通 sheet 的公式被换成值，值本身没变；
  2. 动态数组表（LET/FILTER）保留公式 —— 删了只剩左上角一格，看着像坏表；
  3. sheet 一张不少、样式/合并/条件格式/列宽都还在；
  4. 公式没算出值时不硬固化（否则整本变空白），返回失败原因；
  5. 体积变小（公式 + calcChain 没了）。

跑法：python test_freeze.py
"""
import os
import re
import sys
import tempfile
import zipfile

sys.path.insert(0, os.getcwd())

import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Font, PatternFill

import send_book

FAILED = []
TMP = tempfile.mkdtemp(prefix="qlfz_")


def chk(name, cond, extra=""):
    print(("  [OK]   " if cond else "  [FAIL] ") + name
          + ("" if cond else f"   << {extra}"))
    if not cond:
        FAILED.append(name)


def give_values(path, values):
    """给公式格补上缓存值（模拟 Excel 重算过）：{单元格: 值}"""
    with zipfile.ZipFile(path) as zf:
        items = [(i.filename, zf.read(i.filename)) for i in zf.infolist()]
    out = []
    for name, blob in items:
        if re.match(r"xl/worksheets/sheet\d+\.xml$", name):
            xml = blob.decode("utf-8")
            for cell, val in values.items():
                xml = re.sub(
                    r'(<c r="%s"[^>]*>)(<f[^>]*>.*?</f>)(?:<v\b[^>]*/>|<v>.*?</v>)?(</c>)'
                    % cell,
                    r"\g<1>\g<2><v>%s</v></c>" % val, xml, count=1)
            blob = xml.encode("utf-8")
        out.append((name, blob))
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zo:
        for n, b in out:
            zo.writestr(n, b)


def make_book(path, with_values=True):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "全量工单"
    ws["A1"] = "工单号"
    ws["B1"] = "数量"
    ws["C1"] = "结论"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A1"].fill = PatternFill("solid", fgColor="FFFF00")
    for r in range(2, 6):
        ws[f"A{r}"] = f"WO{r}"
        ws[f"B{r}"] = r
        ws[f"C{r}"] = f"=B{r}+1"          # 公式列
    ws.merge_cells("D1:E1")
    ws["D1"] = "备注"
    ws.conditional_formatting.add(
        "B2:B5", CellIsRule(operator="greaterThan", formula=["3"],
                            fill=PatternFill("solid", fgColor="FF0000")))
    ws.column_dimensions["A"].width = 20

    dyn = wb.create_sheet("动态表")
    dyn["A1"], dyn["B1"] = "区县", "维护站"
    dyn["A2"] = "长安区"
    dyn["A3"] = "=_xlfn.LET(x,1,x)"      # 动态数组公式

    plain = wb.create_sheet("通报")
    plain["A1"] = "通报"
    wb.save(path)
    wb.close()
    if with_values:
        vals = {f"C{r}": str(r + 1) for r in range(2, 6)}
        give_values(path, vals)
    return path


def formula_cells(path, sheet):
    """这张 sheet 的 XML 里还剩几处 <f>（公式）。"""
    with zipfile.ZipFile(path) as zf:
        part = next((s["part"] for s in send_book._sheets(zf)
                     if s["name"] == sheet), "")
        if not part or part not in zf.namelist():
            return -1
        # 只数 <f> / <f ...>，别把条件格式里的 <formula> 也算进来
        return len(re.findall(r"<f\b", zf.read(part).decode("utf-8")))


print("1) 固化：公式没了，值还在，sheet 一张不少")
src = make_book(os.path.join(TMP, "成品.xlsx"))
before_size = os.path.getsize(src)
chk("固化前公式列是公式", formula_cells(src, "全量工单") == 4,
    formula_cells(src, "全量工单"))
ok, msg = send_book.freeze(src, log=lambda *a: None)
chk("固化成功", ok is True, msg)
chk("普通表不剩公式", formula_cells(src, "全量工单") == 0,
    formula_cells(src, "全量工单"))
chk("动态表保留公式（靠溢出拿数据）", formula_cells(src, "动态表") == 1,
    formula_cells(src, "动态表"))
chk("sheet 一张没少", send_book.list_sheets(src) == ["全量工单", "动态表", "通报"],
    send_book.list_sheets(src))

wb = openpyxl.load_workbook(src, data_only=True)
ws = wb["全量工单"]
chk("值还在（C2=3）", ws["C2"].value == 3, ws["C2"].value)
chk("值还在（C5=6）", ws["C5"].value == 6, ws["C5"].value)
chk("文本列没动", ws["A2"].value == "WO2", ws["A2"].value)
wb.close()

wb = openpyxl.load_workbook(src)
ws = wb["全量工单"]
chk("C2 不再是公式串", not str(ws["C2"].value).startswith("="), ws["C2"].value)
chk("样式还在（加粗）", ws["A1"].font.bold is True, ws["A1"].font.bold)
chk("黄底还在", str(ws["A1"].fill.fgColor.rgb).endswith("FFFF00"),
    ws["A1"].fill.fgColor.rgb)
chk("合并还在", "D1:E1" in [str(r) for r in ws.merged_cells.ranges],
    [str(r) for r in ws.merged_cells.ranges])
chk("条件格式还在", len(list(ws.conditional_formatting)) >= 1,
    list(ws.conditional_formatting))
chk("列宽还在", ws.column_dimensions["A"].width == 20,
    ws.column_dimensions["A"].width)
wb.close()

print("2) 体积：calcChain 去掉、公式换成值 → 小一点")
chk("没有 calcChain 了",
    "xl/calcChain.xml" not in zipfile.ZipFile(src).namelist(),
    [n for n in zipfile.ZipFile(src).namelist() if "calc" in n])
chk("比原来小", os.path.getsize(src) <= before_size,
    (before_size, os.path.getsize(src)))
chk("说明里讲了哪些表保留公式", "保留公式" in msg, msg)

print("3) 幂等：再固化一次也不炸（动态表公式还在）")
ok2, msg2 = send_book.freeze(src, log=lambda *a: None)
chk("第二次也成功", ok2 is True, msg2)
chk("动态表公式还是 1 处", formula_cells(src, "动态表") == 1,
    formula_cells(src, "动态表"))
chk("普通表还是没公式", formula_cells(src, "全量工单") == 0,
    formula_cells(src, "全量工单"))

print("4) 公式没算出值 → 不硬固化（否则整本变空白）")
raw = make_book(os.path.join(TMP, "没算过的.xlsx"), with_values=False)
n_before = formula_cells(raw, "全量工单")
ok3, msg3 = send_book.freeze(raw, log=lambda *a: None)
chk("返回失败", ok3 is False, msg3)
chk("说了要先重算", "还没算出值" in msg3, msg3)
chk("文件没被改坏（公式还在）", formula_cells(raw, "全量工单") == n_before,
    formula_cells(raw, "全量工单"))
chk("还能正常打开", send_book.list_sheets(raw) == ["全量工单", "动态表", "通报"],
    send_book.list_sheets(raw))

print("5) skip 指定的 sheet 不固化")
src2 = make_book(os.path.join(TMP, "跳过.xlsx"))
ok4, _ = send_book.freeze(src2, log=lambda *a: None, skip=("全量工单",))
chk("成功", ok4 is True)
chk("被跳过的那张仍有公式", formula_cells(src2, "全量工单") == 4,
    formula_cells(src2, "全量工单"))
chk("别的照常固化", formula_cells(src2, "动态表") == 1)

print()
if FAILED:
    print(f"❌ {len(FAILED)} 项没通过：" + "、".join(FAILED))
    sys.exit(1)
print("✅ 全部通过")
