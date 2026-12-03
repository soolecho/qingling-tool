# -*- coding: utf-8 -*-
"""动态数组表「一格溢出」→「整片数组公式」的单元测试（不需要 Excel）。

背景（真实踩过的坑）：

    模板里 LET(FILTER(…)) 存在 <f t="array" ref="A3">，也就是「结果只准放
    一格」。本机 WPS 不支持动态数组溢出，2845 行 × 28 列塞不进一格，
    于是 A3 = #VALUE!，整张表固化出来是空的。
    参考表能出数据，是因为它 ref="A3:AB2825"（人工选中整片按 Ctrl+Shift+Enter）。

这组测试锁住三件容易改坏的事：
  1. 从 XML 读出来的公式必须把 &quot; 还原成真引号（否则 COM 写不进去）；
  2. 写进 Excel 之前必须去掉 _xlfn./_xlpm. 前缀（否则报「发生意外」）；
  3. 模板里 A3 和 E3 各写了一份时，E3 落在 A3 结果区里，不能单独展开。
"""
import os
import sys
import zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import xlsx_recalc as X

ok_n = fail_n = 0


def check(name, cond, extra=""):
    global ok_n, fail_n
    if cond:
        ok_n += 1
        print(f"  [OK]   {name}")
    else:
        fail_n += 1
        print(f"  [FAIL] {name}  {extra}")


# --------------------------------------------------------------------------
print("1) plain_formula：去掉只属于文件的前缀")
f = ('_xlfn.LET(_xlpm.源数据,全量工单!A2:DF45580,_xlpm.过滤结果,'
     '_xlfn._xlws.FILTER(_xlpm.源数据,A1="x"),_xlfn._xlws.SORT(_xlpm.过滤结果,1,1))')
got = X.plain_formula("=" + f)
check("去掉 _xlfn.", "_xlfn." not in got, got[:60])
check("去掉 _xlpm.", "_xlpm." not in got, got[:60])
check("FILTER 变成界面名", got.startswith("LET(源数据,全量工单!"), got[:40])
check("SORT 也换了", got.endswith("SORT(过滤结果,1,1))"), got[-30:])
check("前导 = 也被去掉", not got.startswith("="), got[:5])

# --------------------------------------------------------------------------
print("2) find_array_anchors：从 zip 里找单格数组公式，并还原 &quot;")
tmp = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_tmp_arr.xlsx")
sheet_xml = """<?xml version="1.0"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData>
<row r="3">
<c r="A3" s="1" t="e"><f ca="1" t="array" ref="A3">_xlfn.LET(_xlpm.x,1,_xlfn._xlws.FILTER(A1:A9,A1:A9=&quot;当月&quot;))</f><v>#VALUE!</v></c>
<c r="B3"><v>普通值</v></c>
<c r="C3"><f>SUM(A1:A9)</f><v>9</v></c>
<c r="D3"><f t="array" ref="D3">SUM(A1:A9*B1:B9)</f><v>9</v></c>
</row>
</sheetData>
</worksheet>"""
with zipfile.ZipFile(tmp, "w") as z:
    z.writestr("xl/workbook.xml",
               '<workbook xmlns:r="r"><sheets>'
               '<sheet name="表一" sheetId="1" r:id="rId1"/>'
               '</sheets></workbook>')
    z.writestr("xl/_rels/workbook.xml.rels",
               '<Relationships><Relationship Id="rId1" '
               'Target="worksheets/sheet1.xml"/></Relationships>')
    z.writestr("xl/worksheets/sheet1.xml", sheet_xml)

anch = X.find_array_anchors(tmp)
check("只认动态数组公式的那一格", list(anch) == ["表一"], anch)
items = anch.get("表一") or []
check("A3 被找到", [c for c, _ in items] == ["A3"], items)
check("&quot; 已还原成真引号", '"当月"' in items[0][1], items[0][1][-30:])
check("不含 &quot; 残留", "&quot;" not in items[0][1], items[0][1][-30:])
os.remove(tmp)

# --------------------------------------------------------------------------
print("3) _num：ROWS/COLUMNS 读回来可能是 float / 错误值")
check("2845.0 -> 2845", X._num(2845.0) == 2845)
check("int 原样", X._num(7) == 7)
check("'#VALUE!' -> 0", X._num("#VALUE!") == 0)
check("None -> 0", X._num(None) == 0)
check("bool 不算数字", X._num(True) == 0)

# --------------------------------------------------------------------------
print("4) trim_tail_rows：裁掉模板留下的空壳行")
data = [["区县", "账号"], ["城阳区", "dw1"], [None, None], ["", ""], ["", None]]
got, cut = X.trim_tail_rows(data)
check("裁掉 3 行空壳", cut == 3, cut)
check("数据行留着", got == [["区县", "账号"], ["城阳区", "dw1"]], got)

# 真实情形：结果 2845 行，尾部 891 行只剩 AC 列一个旧值
real = [["区县", "账号"]] + [["城阳区", "dw1"]] * 3
real += [[None] * 28 + [3]] * 5
got, cut = X.trim_tail_rows(real)
check("第一列空的旧行也裁掉", cut == 5, cut)
check("裁完只剩真数据", len(got) == 4 and got[-1][0] == "城阳区", got[-1])
check("空行照旧裁掉", X.trim_tail_rows([["列"], [None]])[0] == [["列"]],
      X.trim_tail_rows([["列"], [None]]))
keep = [["列"], [None, "x"], [None, "y"]]
check("第一列整列为空时不把表裁空（保留 >2 行）",
      X.trim_tail_rows(keep)[0] == keep, X.trim_tail_rows(keep))
check("全空表裁到 0 行", X.trim_tail_rows([[None], [""]])[0] == [], "")
check("全空表返回裁掉行数", X.trim_tail_rows([[None], [""]])[1] == 2)

# --------------------------------------------------------------------------
print("5) _expand_arrays：按 ROWS/COLUMNS 定 ref，被覆盖的锚点跳过")


class _Range:
    def __init__(self, sh, addr):
        self.sh, self.addr = sh, addr

    @property
    def value(self):
        return self.sh.cells.get(self.addr)

    @value.setter
    def value(self, v):
        self.sh.cells[self.addr] = v

    @property
    def formula(self):
        return self.sh.cells.get(self.addr)

    @formula.setter
    def formula(self, v):
        self.sh.cells[self.addr] = v
        if v.startswith("=ROWS("):
            self.sh.rows_probe = 4
            self.sh.cells[self.addr] = 4
        elif v.startswith("=COLUMNS("):
            self.sh.cols_probe = 8      # A..H，正好把 E3 包在里头
            self.sh.cells[self.addr] = 8

    @property
    def formula_array(self):
        return self.sh.cells.get(self.addr)

    @formula_array.setter
    def formula_array(self, v):
        self.sh.arrays_ok.append((self.addr, v))

    def clear_contents(self):
        for k in list(self.sh.cells):
            if k == self.addr or (":" in self.addr and k.endswith("1") is False):
                pass
        self.sh.cleared.append(self.addr)


class _Used:
    def __init__(self, row, col):
        self.last_cell = type("C", (), {"row": row, "column": col})()


class _Sheet:
    def __init__(self, bottom=9, right=4):
        self.cells = {}
        self.cleared = []
        self.arrays_ok = []
        self.bottom, self.right = bottom, right

    def range(self, addr):
        return _Range(self, addr)

    @property
    def used_range(self):
        return _Used(self.bottom, self.right)


class _Book:
    def __init__(self, sheets):
        self._s = sheets

    @property
    def sheets(self):
        return self._s


class _Api:
    def CalculateFull(self):
        pass


class _App:
    api = _Api()


sh = _Sheet(bottom=9, right=4)
logs = []
X._expand_arrays(_Book({"表一": sh}), _App(),
                 {"表一": [("E3", "LET(a,1,a)"), ("A3", "LET(a,1,a)")]},
                 log=logs.append)
check("A3 按 4 行 × 8 列展开", ("A3:H6" in [a for a, _ in sh.arrays_ok]), sh.arrays_ok)
check("写进去的是界面形式（无前缀）", sh.arrays_ok[0][1] == "=LET(a,1,a)", sh.arrays_ok[0])
check("E3 没单独展开", len(sh.arrays_ok) == 1, sh.arrays_ok)
check("日志说明了跳过原因", any("结果区里" in s for s in logs), logs)
check("不在写值时删格子（改由读值裁剪）", sh.cleared == ["XFD1", "XFD2", "A3:H6"],
      sh.cleared)

# 0000000000000000000000000000000000000000000000000000000000000000000000
print()
if fail_n:
    print(f"❌ 失败 {fail_n} 项，通过 {ok_n} 项")
    sys.exit(1)
print(f"✅ 全部通过（{ok_n} 项）")
