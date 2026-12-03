# -*- coding: utf-8 -*-
"""sheet_static 的回归测试：把动态数组表复制成静态表，样式不能走样。

要点（都是上传明道云会踩的）：
  · 静态表要能读出**全部行**（动态表只能读到左上角一格）
  · 表头字体/底色/合并、列宽、数字格式要照搬
  · keep=False 时原表要真的被删掉，不能留个空壳
  · 同一个文件重复跑只留一张静态表（定时任务每天都在跑）
  · 公式算不出来（#VALUE!）时必须报错，绝不能生成一张空表去清空明道云
"""
import os
import sys
import tempfile
import zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

import sheet_static

FAILS = []


def check(name, cond, extra=""):
    print(("  OK   " if cond else "  FAIL ") + name + (f"  {extra}" if extra else ""))
    if not cond:
        FAILS.append(name)


def make_book(path):
    """造一张「像模板那样」的表：2 行表头 + A3 是动态数组公式。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "动态表"
    thin = Side(style="thin", color="FF999999")
    # 第 1 行：列序号
    for c, v in enumerate([24, 3, 6, 9], start=1):
        cell = ws.cell(row=1, column=c, value=v)
        cell.font = Font(name="微软雅黑", size=8, bold=True)
        cell.fill = PatternFill("solid", fgColor="FFB5C6EA")
        cell.alignment = Alignment(horizontal="center")
    # 第 2 行：真表头（带边框）
    for c, v in enumerate(["区县", "是否本月需处理", "维护站", "在途运行天数"],
                          start=1):
        cell = ws.cell(row=2, column=c, value=v)
        cell.font = Font(name="微软雅黑", size=10, bold=True)
        cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    # 第 3 行：动态数组公式（真实文件里只有这一格有值）
    ws["A3"] = '=LET(x,1,x)'
    ws["A3"].font = Font(name="宋体", size=11)
    ws["A3"].border = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws["D3"].number_format = "0.00_);[Red]\\(0.00\\)"
    ws.column_dimensions["A"].width = 12.5
    ws.column_dimensions["B"].width = 18
    ws.merge_cells("A1:B1")
    ws.freeze_panes = "A3"

    other = wb.create_sheet("别的表")
    other["A1"] = "不该被动到"
    wb.save(path)
    wb.close()


def values_for(rows=5):
    """模拟算好的结果：2 行表头 + 5 行数据。"""
    out = [[24, 3, 6, 9], ["区县", "是否本月需处理", "维护站", "在途运行天数"]]
    for i in range(rows):
        out.append([f"长安区{i}", "当月需处理", f"站{i}", i * 1.5])
    return out


def read_book(path):
    wb = openpyxl.load_workbook(path)
    return wb


def main():
    tmp = tempfile.mkdtemp(prefix="static-test-")
    path = os.path.join(tmp, "成品.xlsx")
    make_book(path)

    print("① 静态化（保留原表）")
    name = sheet_static.staticize(path, "动态表", values=values_for(),
                                  log=lambda s: None)
    check("静态表名默认 原名+_静态", name == "动态表_静态", name)
    wb = read_book(path)
    check("原表还在", "动态表" in wb.sheetnames)
    check("静态表已生成", name in wb.sheetnames)
    check("别的表没动", wb["别的表"]["A1"].value == "不该被动到")
    ws = wb[name]
    check("读得到全部数据行", ws.max_row == 7, f"max_row={ws.max_row}")
    check("值对得上", ws["A7"].value == "长安区4", str(ws["A7"].value))
    check("数字还是数字", ws["D7"].value == 6.0, str(ws["D7"].value))
    check("表头字体照搬", ws["A2"].font.bold is True
          and ws["A2"].font.name == "微软雅黑")
    check("表头底色照搬", ws["A1"].fill.fgColor.rgb == "FFB5C6EA",
          str(ws["A1"].fill.fgColor.rgb))
    check("合并区照搬", [str(r) for r in ws.merged_cells.ranges] == ["A1:B1"],
          str([str(r) for r in ws.merged_cells.ranges]))
    check("列宽照搬", abs(ws.column_dimensions["A"].width - 12.5) < 0.01,
          str(ws.column_dimensions["A"].width))
    check("数字格式照搬", ws["D7"].number_format.startswith("0.00"),
          ws["D7"].number_format)
    check("边框照搬", ws["A7"].border.left.style == "thin",
          str(ws["A7"].border.left.style))
    check("静态表里没有公式", all(
        not (isinstance(c.value, str) and c.value.startswith("="))
        for row in ws.iter_rows() for c in row))
    wb.close()

    print("② 重复跑：只留一张静态表")
    sheet_static.staticize(path, "动态表", values=values_for(3),
                           log=lambda s: None)
    wb = read_book(path)
    check("没有出现 _静态1/_静态2", wb.sheetnames.count(name) == 1,
          str(wb.sheetnames))
    check("第二次的值生效", wb[name].max_row == 5, str(wb[name].max_row))
    wb.close()

    print("③ keep=False：原表被删掉，静态表顶上")
    sheet_static.staticize(path, "动态表", values=values_for(), keep=False,
                           log=lambda s: None)
    wb = read_book(path)
    check("原动态表已删除", "动态表" not in wb.sheetnames, str(wb.sheetnames))
    check("静态表在", name in wb.sheetnames)
    check("静态表位置没跑偏", wb.sheetnames.index(name) == 0
          or "别的表" in wb.sheetnames)
    wb.close()
    with zipfile.ZipFile(path) as z:
        wbxml = z.read("xl/workbook.xml").decode("utf-8")
    check("workbook.xml 里没有残留关系", wbxml.count("<sheet ") == 2,
          str(wbxml.count("<sheet ")))

    print("④ 算不出来时必须报错（不能生成空表）")
    bad = os.path.join(tmp, "坏的.xlsx")
    make_book(bad)
    bad_vals = [[24, 3, 6, 9], ["区县", "是否本月需处理", "维护站", "在途运行天数"],
                ["#VALUE!", None, None, None]]
    try:
        sheet_static.staticize(bad, "动态表", values=bad_vals, log=lambda s: None)
        check("应报错却成功了", False)
    except ValueError as e:
        check("#VALUE! 被拦住", "#VALUE!" in str(e), str(e))
    wb = read_book(bad)
    check("坏表没被改动", wb.sheetnames == ["动态表", "别的表"], str(wb.sheetnames))
    wb.close()

    empty = os.path.join(tmp, "空的.xlsx")
    make_book(empty)
    try:
        sheet_static.staticize(empty, "动态表",
                               values=[[24, 3, 6, 9], ["区县", "a", "b", "c"]],
                               log=lambda s: None)
        check("空结果应报错", False)
    except ValueError as e:
        check("空结果被拦住", "没有数据行" in str(e), str(e))

    print("⑤ 配置解析 / plan")
    cfg = {"mingdao": {"uploads": [
        {"name": "A", "enabled": True, "sheet": "动态表",
         "mingdao": {"mode": "detail"}},
        {"name": "B", "enabled": True, "sheet": "普通表",
         "mingdao": {"mode": "detail"}, "static": {"mode": "off"}},
        {"name": "C", "enabled": True, "sheet": "普通表",
         "mingdao": {"mode": "detail"},
         "static": {"mode": "manual", "source": "动态表", "name": "自定义"}},
        {"name": "D", "enabled": False, "sheet": "动态表",
         "mingdao": {"mode": "detail"}},
        # 汇总上传读的是单元格，自动模式不该动它
        {"name": "E", "enabled": True, "sheet": "动态表",
         "mingdao": {"mode": "summary"}},
    ]}}
    plan = sheet_static.plan(cfg)
    check("只留启用的目标", [p["sheet"] for p in plan] == ["动态表"], str(plan))
    check("自定义名生效", plan[0]["name"] == "自定义", plan[0]["name"])
    check("目标名记下来了", plan[0]["targets"] == ["A", "C"], str(plan[0]["targets"]))
    check("缺省 = 自动识别",
          sheet_static.static_cfg({})["mode"] == "auto",
          str(sheet_static.static_cfg({})))

    print()
    if FAILS:
        print(f"❌ {len(FAILS)} 项没通过：" + "、".join(FAILS))
        return 1
    print("✅ 全部通过")
    return 0


if __name__ == "__main__":
    sys.exit(main())
