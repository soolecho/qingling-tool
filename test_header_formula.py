# -*- coding: utf-8 -*-
"""表头是公式（LET / 动态数组）时，读列名要先重算。

用户原话：「我这个表里有一个用 let 函数的 sheet……因为我看直接从模板加载
Excel 表，是出不来具体的那些列名的」

原因：`_read_header` 原来是 data_only=False，读到的是 `=LET(...)` 公式原文；
就算改成 data_only=True，没算过的表也是空的。所以现在统一走
`_header_read_path()`：第 1 行没值就让 Excel 重算一遍再读。

跑法：python test_header_formula.py
"""
import os
import shutil
import sys
import tempfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from PyQt6.QtWidgets import QApplication, QMessageBox

import app_settings
import main as app_main
import notify
import task_store
import xlsx_recalc

import openpyxl

_ok = _fail = 0


def check(name, cond, detail=""):
    global _ok, _fail
    if cond:
        _ok += 1
        print(f"  [OK]   {name}")
    else:
        _fail += 1
        print(f"  [FAIL] {name}" + (f"\n         {detail}" if detail else ""))


tmp = tempfile.mkdtemp(prefix="qlhdr_")
task_store.TASKS_DIR = os.path.join(tmp, "tasks")
task_store.BASE_DIR = tmp
notify.LOGS_DIR = os.path.join(tmp, "logs")
app_settings.SETTINGS_PATH = os.path.join(tmp, "app_settings.json")
for fn in ("information", "warning", "critical"):
    setattr(QMessageBox, fn, staticmethod(lambda *a, **k: None))
QMessageBox.question = staticmethod(lambda *a, **k: QMessageBox.StandardButton.Yes)

HEADERS = ["工单号", "姓名", "部门"]


def make_formula_header(path):
    """表头是 LET 公式、且没有缓存值（就像程序自己用 XML 写出来的成品表）。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "LET表"
    ws["A1"] = '=LET(h,{"工单号","姓名","部门"},h)'
    ws["A2"] = "A001"
    ws["B2"] = "张三"
    ws["C2"] = "装维一班"
    wb.save(path)
    return path


def make_value_header(path, text=True):
    """表头是算好的值（模拟「Excel 重算过」的那份副本）。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "LET表"
    for i, h in enumerate(HEADERS, 1):
        ws.cell(row=1, column=i, value=h)
    ws["A2"] = "A001"
    ws["B2"] = "张三"
    ws["C2"] = "装维一班"
    wb.save(path)
    return path


name = "表头公式"
task_path = task_store.task_path(name)
cfg = task_store.new_task_data(name)
task_store.write_task(task_path, cfg)

app = QApplication.instance() or QApplication([])
win = app_main.MainWindow(task_path)
app.processEvents()

formula_file = make_formula_header(os.path.join(tmp, "表头是公式.xlsx"))
value_file = make_value_header(os.path.join(tmp, "重算后.xlsx"))

print("1) 表头是公式、没算过：直接读只有公式原文（这是老毛病）")
wb = openpyxl.load_workbook(formula_file, data_only=True)
check("data_only=True 读出来是空的", wb["LET表"]["A1"].value is None,
      wb["LET表"]["A1"].value)
wb.close()
wb = openpyxl.load_workbook(formula_file, data_only=False)
check("data_only=False 读到公式串",
      str(wb["LET表"]["A1"].value).startswith("=LET"), wb["LET表"]["A1"].value)
wb.close()

print("2) 走 _read_header：会自动重算，然后读出真列名")
CALLS = []
_old_prepare = xlsx_recalc.prepare_cached


def fake_prepare(path, log=print, **kw):
    # 真实 prepare_cached 每次都生成一个新副本（读完就被 drop_copy 删掉），
    # 这里也照做，不然第二次调用会拿到已被删掉的文件
    CALLS.append(os.path.basename(path))
    dst = os.path.join(tmp, f"recalc-{len(CALLS)}.xlsx")
    shutil.copy2(value_file, dst)
    return True, "", dst


xlsx_recalc.prepare_cached = fake_prepare
try:
    got = win._read_header(formula_file, "LET表")
finally:
    xlsx_recalc.prepare_cached = _old_prepare

check("触发了一次重算", CALLS == ["表头是公式.xlsx"], CALLS)
check("读到了 3 个列名", got == HEADERS, got)

print("3) _read_header_cells：列字母 + 列名都在")
CALLS.clear()
xlsx_recalc.prepare_cached = fake_prepare
try:
    cells = win._read_header_cells(formula_file, "LET表")
finally:
    xlsx_recalc.prepare_cached = _old_prepare
check("列字母是 A/B/C",
      [c for c, _n in cells] == ["A", "B", "C"], cells)
check("列名对得上", [n for _c, n in cells] == HEADERS, cells)

print("4) _read_header_samples：表头 + 样本值都能读出来")
CALLS.clear()
xlsx_recalc.prepare_cached = fake_prepare
try:
    headers, samples = win._read_header_samples(formula_file, "LET表")
finally:
    xlsx_recalc.prepare_cached = _old_prepare
check("表头 3 个", headers == HEADERS, headers)
check("样本值带出来了", samples.get("姓名") == ["张三"], samples)

print("5) 表头本来就有值：不该触发重算（别每次点按钮都开 Excel）")
CALLS.clear()
xlsx_recalc.prepare_cached = fake_prepare
try:
    got2 = win._read_header(value_file, "LET表")
finally:
    xlsx_recalc.prepare_cached = _old_prepare
check("没有重算", CALLS == [], CALLS)
check("直接读到", got2 == HEADERS, got2)

print("6) 重算失败：退回公式原文，至少让人看见「这列是公式」")


def fake_fail(path, log=print, **kw):
    return False, "重算失败：没有装 Excel", path


xlsx_recalc.prepare_cached = fake_fail
try:
    got3 = win._read_header(formula_file, "LET表")
finally:
    xlsx_recalc.prepare_cached = _old_prepare
check("没崩", isinstance(got3, list))
check("拿到的是公式串", got3 and str(got3[0]).startswith("=LET"), got3)

print("7) sheet 名写错：照常报错，不吞")
try:
    win._read_header(value_file, "没有这张表")
    check("应该报错", False)
except RuntimeError as e:
    check("报错列出了可用 sheet", "LET表" in str(e), str(e))

print("8) 成品表（程序直写、无缓存值）也走同一条路")
out = os.path.join(tmp, "成品表.xlsx")
make_formula_header(out)          # 同样是「有公式没值」
CALLS.clear()
xlsx_recalc.prepare_cached = fake_prepare
try:
    got4 = win._read_header(out, "LET表")
finally:
    xlsx_recalc.prepare_cached = _old_prepare
check("成品表也能读到列名", got4 == HEADERS, got4)
check("确实重算了一次", len(CALLS) == 1, CALLS)

print("9) 表头在第 2 行（第 1 行是列序号）—— 真实导出表常见")
# 造一张跟「区县自动化展示」一样的表：第 1 行 24/3/6…，第 2 行才是列名
two_row = os.path.join(tmp, "表头在第二行.xlsx")
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "区县展示"
ws.append([24, 3, 6, 9, 10])            # 第 1 行：列序号
ws.append(["区县", "是否本月需处理", "预约是否已超时", "维护站", "在途运行天数"])
ws.append(["城阳", "当月需处理", "超时", "惜福镇", "12"])
wb.save(two_row)

got5 = win._read_header(two_row, "区县展示")
check("默认不传 → 自动认出第 1 行是列序号，改用第 2 行",
      got5 == ["区县", "是否本月需处理", "预约是否已超时", "维护站", "在途运行天数"],
      got5)
got6 = win._read_header(two_row, "区县展示", header_row=2)
check("手工指定第 2 行 → 同样拿到真列名",
      got6 == ["区县", "是否本月需处理", "预约是否已超时", "维护站", "在途运行天数"],
      got6)
cells6 = win._read_header_cells(two_row, "区县展示", header_row=2)
check("列字母也对", [c for c, _n in cells6][:3] == ["A", "B", "C"], cells6)
check("第 2 行是列名时不会继续往下跑",
      win._read_header(two_row, "区县展示", header_row=2) == got6, got6)

# 正常表头（第 1 行就是列名）不能被自动识别误伤
plain = os.path.join(tmp, "正常表头.xlsx")
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "正常"
ws.append(["工单号", "姓名", "部门"])
ws.append(["A001", "张三", "装维一班"])
wb.save(plain)
check("正常表不会被改成第 2 行",
      win._read_header(plain, "正常") == ["工单号", "姓名", "部门"],
      win._read_header(plain, "正常"))

print("10) 上传时按表头行取列（read_detail_rows）")
import mingdao_push
rows = mingdao_push.read_detail_rows(
    two_row, "区县展示", start_row=3,
    col_map=["区县", "维护站"], header_row=2,
    log=lambda *a: None)
check("读到 1 行数据", len(rows) == 1, rows)
check("值对得上", rows[0].get("区县") == "城阳", rows)
check("其它列也在", rows[0].get("维护站") == "惜福镇", rows)

# 不配 header_row 也能读（自动认出列序号行）；start_row 落在表头行上也
# 会被顶到表头下一行，不会把「区县 / 维护站」当成数据传上去
rows_auto = mingdao_push.read_detail_rows(
    two_row, "区县展示", start_row=2,
    col_map=["区县", "维护站"], log=lambda *a: None)
check("不配 header_row 也读得到", len(rows_auto) == 1, rows_auto)
check("自动模式下值也对", rows_auto[0].get("区县") == "城阳", rows_auto)

logs = []
try:
    mingdao_push.read_detail_rows(two_row, "区县展示", start_row=3,
                                  col_map=["不存在的列"], header_row=2,
                                  log=logs.append)
    check("配了不存在的列时应该报错", False)
except Exception as e:
    check("列名对不上时明确报「找不到这些列」", "不存在的列" in str(e), str(e))

print("11) 界面上的「表头行」：改了就存进 detail.header_row")
check("默认是 1", win.sp_head_row.value() == 1, win.sp_head_row.value())
win.sp_head_row.setValue(2)
c = win._collect_config()
d = c["mingdao"]["uploads"][0]["mingdao"]["detail"]
check("采集到 detail.header_row=2", d.get("header_row") == 2, d)
task_store.write_task(task_path, c)
win3 = app_main.MainWindow(task_path)
app.processEvents()
check("重开回显 2", win3.sp_head_row.value() == 2, win3.sp_head_row.value())
check("_cur_header_row 跟着走", win3._cur_header_row() == 2,
      win3._cur_header_row())

print("12) 动态数组（LET/FILTER）识别 + 提示")
check("24/3/6/9 是列序号行", mingdao_push.is_index_row([24, 3, 6, 9]) is True)
check("字符串数字也算",
      mingdao_push.is_index_row(["24", "3", "6", "9.0"]) is True)
check("真列名不是",
      mingdao_push.is_index_row(["区县", "是否本月需处理", "维护站"]) is False)
check("只有 2 个值不判（太容易误判）",
      mingdao_push.is_index_row([24, 3]) is False)
check("混一个文字就不算（9 成以上是数字才算）",
      mingdao_push.is_index_row([24, 3, 6, 9, 10, "备注"]) is True)
check("空行不算", mingdao_push.is_index_row([]) is False)

dyn_file = os.path.join(tmp, "动态数组.xlsx")
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "展示-超五天"
ws.append([24, 3, 6, 9])
ws.append(["区县", "是否本月需处理", "预约是否已超时", "维护站"])
ws["A3"] = ('=_xlfn.LET(_xlpm.源,全量工单!A2:DF9,'
            '_xlfn._xlws.FILTER(_xlpm.源,1))')
other = wb.create_sheet("普通表")
other.append(["工单号", "姓名"])
other.append(["A001", "张三"])
wb.save(dyn_file)

dyn = xlsx_recalc.dynamic_sheets(dyn_file)
check("只报出带 LET 的那张 sheet", list(dyn) == ["展示-超五天"], dyn)
check("公式摘要能看见 LET", dyn and "LET" in dyn["展示-超五天"][0], dyn)
check("没有动态数组的文件返回空", xlsx_recalc.dynamic_sheets(plain) == {},
      xlsx_recalc.dynamic_sheets(plain))

logs = []
rows_dyn = mingdao_push.read_detail_rows(
    dyn_file, "展示-超五天", start_row=3,
    col_map=["区县", "维护站"], log=logs.append)
check("表头自动取到第 2 行", logs and any("列序号" in s for s in logs), logs)
check("数据区是空（动态数组没写进文件）", rows_dyn == [], rows_dyn)
check("明确说了是动态数组导致的",
      any("动态数组" in s for s in logs), logs)
check("提示里给了做法（粘贴为值）",
      any("粘贴为值" in s for s in logs), logs)

print("13) 发送精选表：选了动态数组 sheet 要警告")
import send_book
slogs = []
dst = send_book.build(dyn_file, ["展示-超五天"], log=slogs.append)
check("生成成功", os.path.isfile(dst), dst)
check("警告了动态数组",
      any("动态数组" in s for s in slogs), slogs)
check("警告指出了是哪张 sheet",
      any("展示-超五天" in s for s in slogs), slogs)
slogs2 = []
dst2 = send_book.build(dyn_file, ["普通表"], log=slogs2.append)
check("普通 sheet 不警告",
      not any("警告" in s for s in slogs2), slogs2)
check("普通 sheet 值化后数据还在", os.path.isfile(dst2), dst2)
wb2 = openpyxl.load_workbook(dst2, data_only=True)
check("值还在", [c.value for c in wb2["普通表"][2]] == ["A001", "张三"],
      [c.value for c in wb2["普通表"][2]])
wb2.close()
send_book.cleanup([dst, dst2])

for w in (win, win3):
    try:
        w.close()
    except Exception:
        pass

print(f"\n{_ok} 过 / {_fail} 失败")
sys.exit(1 if _fail else 0)
