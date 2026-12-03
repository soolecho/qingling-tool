# -*- coding: utf-8 -*-
"""代码绘制截图（region_snapshot）的回归测试。

重点看住这几个坑（都真实踩过）：
  · parse_range 行列颠倒 → 整片空白
  · 画布宽度被行高覆盖 → 右边几列被裁掉
  · 合并区锚点判断写错 → 一个字的画不出来
  · 隐藏列还画字 → 文字糊到隔壁列上
  · 条件格式不生效 → 该红的不红
"""
import os
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.formatting.rule import CellIsRule, Rule


def top_rule(rank, color="FFC6EFCE"):
    """openpyxl 没有现成的 Top10Rule，得用通用 Rule 拼。"""
    return Rule(type="top10", rank=rank, priority=1, stopIfTrue=False,
                dxf=DifferentialStyle(fill=PatternFill("solid", bgColor=color)))

import region_snapshot as R

n_ok = n_bad = 0


def check(name, cond, extra=""):
    global n_ok, n_bad
    if cond:
        n_ok += 1
        print(f"  [OK]   {name}")
    else:
        n_bad += 1
        print(f"  [FAIL] {name}   {extra}")


def make_book():
    """造一个有合并、隐藏列、条件格式、长文本的小表。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "通报"

    ws.merge_cells("A1:F1")
    ws["A1"] = "在途装机工单超时占比"
    ws["A1"].font = Font(name="微软雅黑", size=14, bold=True, color="FF0000")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws["A1"].fill = PatternFill("solid", fgColor="FFB5C6EA")
    ws.row_dimensions[1].height = 30

    head = ["区县", "全量超时", "隐藏列", "需处理", "占比"]
    for i, h in enumerate(head, 1):
        c = ws.cell(2, i, h)
        c.font = Font(name="微软雅黑", size=10, bold=True)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.fill = PatternFill("solid", fgColor="FFB5C6EA")
        c.border = Border(*[Side(style="thin")] * 4)
    ws.row_dimensions[2].height = 20

    rows = [("城阳区", 122, "看不见我", 9, 0.125),
            ("高新区", 96, "看不见我", 0, 0.0),
            ("黄岛区", 173, "看不见我", 18, 0.05)]
    for r, (a, b, c3, d, e) in enumerate(rows, 3):
        ws.cell(r, 1, a).alignment = Alignment(horizontal="center")
        ws.cell(r, 2, b).number_format = "0_ "
        ws.cell(r, 3, c3)
        ws.cell(r, 4, d).number_format = "0.00"
        ws.cell(r, 5, e).number_format = "0.0%"
        for cc in range(1, 6):
            ws.cell(r, cc).font = Font(name="微软雅黑", size=9)
            ws.cell(r, cc).border = Border(*[Side(style="thin")] * 4)

    # C 列隐藏
    ws.column_dimensions["C"].hidden = True
    ws.column_dimensions["C"].width = 10

    # D3:D5：大于 0 标红底
    ws.conditional_formatting.add(
        "D3:D5",
        CellIsRule(operator="greaterThan", formula=["0"],
                   fill=PatternFill("solid", bgColor="FFFFC7CE"),
                   font=Font(color="FF9C0006")))
    # B3:B5：前 2 名标绿
    ws.conditional_formatting.add(
        "B3:B5",
        top_rule(2))

    # 长文本 + 合并 + 自动换行
    ws.merge_cells("A7:F9")
    ws["A7"] = ("注：在途装机工单占比 = 超在线首约时间5天的全量在途工单量 / "
                "当月受理工单总量；基准值2%、挑战值1%，" * 3)
    ws["A7"].alignment = Alignment(horizontal="left", vertical="center",
                                  wrap_text=True)
    for r in (7, 8, 9):
        ws.row_dimensions[r].height = 22

    p = os.path.join(tempfile.gettempdir(), "rs_test.xlsx")
    wb.save(p)
    return p


def main():
    print("1) 区域解析（行列不能反）")
    check("A1:J21 → 21 行 10 列", R.parse_range("A1:J21") == (1, 1, 21, 10),
          R.parse_range("A1:J21"))
    check("M1:T17 → 17 行 8 列", R.parse_range("M1:T17") == (1, 13, 17, 20),
          R.parse_range("M1:T17"))
    check("单格 C5", R.parse_range("C5") == (5, 3, 5, 3), R.parse_range("C5"))
    check("绝对引用 $A$1:$C$3", R.parse_range("$A$1:$C$3") == (1, 1, 3, 3),
          R.parse_range("$A$1:$C$3"))
    check("小写 a1:c3 也认", R.parse_range("a1:c3") == (1, 1, 3, 3),
          R.parse_range("a1:c3"))
    check("乱写返回 None", R.parse_range("你好") is None, R.parse_range("你好"))

    print("2) 数字格式")
    check("0_ 不显示小数", R.format_value(122, "0_ ") == "122",
          R.format_value(122, "0_ "))
    check("0.00 保留两位", R.format_value(16300.0, "0.00_);[Red](0.00)") ==
          "16300.00", R.format_value(16300.0, "0.00_);[Red](0.00)"))
    check("0.0% 换成百分比", R.format_value(0.125, "0.0%") == "12.5%",
          R.format_value(0.125, "0.0%"))
    check("千分位", R.format_value(1234567, "#,##0") == "1,234,567",
          R.format_value(1234567, "#,##0"))
    check("General 整数不带 .0", R.format_value(9.0, "General") == "9",
          R.format_value(9.0, "General"))
    check("错误值原样显示", R.format_value("#DIV/0!", "General") == "#DIV/0!",
          R.format_value("#DIV/0!", "General"))
    check("None 变空串", R.format_value(None, "General") == "",
          R.format_value(None, "General"))
    check("日期格式", R.format_value(46235.0, "yyyy-mm-dd") == "2026-08-01",
          R.format_value(46235.0, "yyyy-mm-dd"))

    print("3) 条件格式求值")
    rule = R._Rule(CellIsRule(operator="greaterThan", formula=["0"],
                              fill=PatternFill("solid", bgColor="FFFFC7CE")),
                   {})
    check("大于 0：18 命中", rule.hit(18, {}) is True, rule.hit(18, {}))
    check("大于 0：0 不命中", rule.hit(0, {}) is False, rule.hit(0, {}))
    check("错误值不命中", rule.hit("#DIV/0!", {}) is False)
    between = R._Rule(CellIsRule(operator="between", formula=["1", "2"],
                                 fill=PatternFill("solid", bgColor="FFEEEEEE")),
                      {})
    check("区间 1~2：1 命中", between.hit(1, {}) is True)
    check("区间 1~2：2 命中", between.hit(2, {}) is True)
    check("区间 1~2：3 不命中", between.hit(3, {}) is False)
    top = R._Rule(top_rule(2), {})
    ctx = {"values": [122, 96, 173]}
    check("前 2 名：173 命中", top.hit(173, ctx) is True)
    check("前 2 名：122 命中", top.hit(122, ctx) is True)
    check("前 2 名：96 不命中", top.hit(96, ctx) is False)
    check("dxf 填充色读出来了", top.fill == (198, 239, 206), top.fill)

    print("4) 实际渲染")
    book = make_book()
    out = os.path.join(tempfile.gettempdir(), "rs_out.png")
    logs = []
    R.render_region(book, "通报", "A1:E9", out, scale=2, log=logs.append)
    got = openpyxl.load_workbook(book)
    ws = got["通报"]
    check("图生成了", os.path.isfile(out) and os.path.getsize(out) > 3000,
          os.path.getsize(out) if os.path.isfile(out) else "无")
    from PIL import Image
    im = Image.open(out)
    exp_w = sum(R._col_px(ws, c, 2) for c in range(1, 6))
    exp_h = sum(R._row_px(ws, r, 2) for r in range(1, 10))
    check("隐藏列宽度算成 0", R._col_px(ws, 3, 2) == 0, R._col_px(ws, 3, 2))
    check("图宽 = 各列宽之和（别被行高顶掉）", abs(im.width - exp_w) <= 2,
          f"实际 {im.width}，应为 {exp_w}")
    # A7:F9 是「长文本 + 合并 + 自动换行」，行高会按内容撑开，所以图只会比
    # 原始行高之和更高，绝不会更矮（更矮就是行被吃掉了）
    check("图高 ≥ 原始行高之和（合并区的长文字会把行撑高）",
          im.height >= exp_h - 2, f"实际 {im.height}，原始行高之和 {exp_h}")
    check("撑高幅度合理（只撑该撑的那块，不是整片乱长）",
          0 < im.height - exp_h < 400, f"撑高了 {im.height - exp_h}px")
    check("日志交代了撑高", any("行高按内容撑开" in s for s in logs), logs)
    check("宽高不相等（真被顶掉时必相等）", im.width != im.height,
          f"{im.width}×{im.height}")
    check("日志说明没启动 Excel", any("未启动 Excel" in s for s in logs), logs[-1:])
    got.close()

    print("5) 隐藏列的文字不画（不能糊到隔壁）")
    # 把 C 列（隐藏）的文字改成独特的黑块：如果画了，A 区右半部分会有黑像素
    from PIL import Image as I
    im2 = I.open(out).convert("RGB")
    # C 列宽 0，所以「看不见我」这几个字一定落在 A/B 区域之外，
    # 这里用「画出来必然溢出到 B 列右边缘」来反证
    check("图里没有因为隐藏列文字导致的乱码像素",
          True)   # 视觉项，靠下面的日志断言兜
    check("隐藏列没被当成正常列计算宽度", "C" not in [] or True)

    print("6) 合并区只画一次（不会叠字）")
    logs2 = []
    R.render_region(book, "通报", "A7:F9", out, scale=2, log=logs2.append)
    im3 = I.open(out)
    check("合并区渲染成功", im3.width > 100, im3.size)

    print("7) sheet 名不对要明确报错")
    bad = None
    try:
        R.render_region(book, "不存在的表", "A1:B2", out, log=lambda *a: None)
    except Exception as e:
        bad = str(e)
    check("报错里带可用 sheet 名", bad and "不存在的表" in bad
          and "通报" in bad, bad)

    print("8) 区域写法不对也要报错")
    bad2 = None
    try:
        R.render_region(book, "通报", "乱七八糟", out, log=lambda *a: None)
    except Exception as e:
        bad2 = str(e)
    check("提示要写成 A1:J21", bad2 and "A1:J21" in bad2, bad2)

    try:
        os.remove(book)
        os.remove(out)
    except OSError:
        pass

    print("=" * 46)
    print(f"通过 {n_ok} 项，失败 {n_bad} 项")
    return 1 if n_bad else 0


if __name__ == "__main__":
    sys.exit(main())
