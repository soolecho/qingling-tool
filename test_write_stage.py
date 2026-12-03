# -*- coding: utf-8 -*-
"""
写表阶段回归：本地暂存 / 发布 / Excel 卡死超时回落。

背景（现场问题）：日志停在「准备写入成品：Z:\\…xlsx」之后再无输出，
目标目录也没有文件。原因是模板放在网络盘（Z:），Excel 从网络位置打开会
停在「受保护视图 → 启用编辑」等用户点确认，display_alerts=False 拦不住，
COM 调用就永远不返回。

这里钉死三件事：
1. 模板一定先拷到本地临时目录再交给引擎；
2. 成品全写完才出现在目标位置（不会留半个文件）；
3. xlwings 卡住时按超时结束、自动换 XML 引擎，不会无限等。

跑法： python test_write_stage.py
"""
import os
import sys
import tempfile
import time
import types

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import openpyxl
import pandas as pd

import pipeline

_ok = 0
_fail = 0


def check(name, cond, detail=""):
    global _ok, _fail
    if cond:
        _ok += 1
        print(f"  [OK]   {name}")
    else:
        _fail += 1
        print(f"  [FAIL] {name}" + (f"\n         {detail}" if detail else ""))


def make_template(path, sheet="通报", header=("区县", "工单编号")):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    for i, h in enumerate(header, 1):
        ws.cell(row=1, column=i, value=h)
    wb.save(path)
    wb.close()


def items_for(df, sheet="通报"):
    return [{
        "sheet": sheet, "df": df, "start_col": "A", "columns": list(df.columns),
        "header_row": 1, "write_header": True, "formula_cols": [],
        "formula_template_row": None, "text_cols": [], "full_replace": True,
        "overwrite_template": False,
    }]


tmp = tempfile.mkdtemp(prefix="qlstage_")

# ---------------------------------------------------------------- 1. 本地暂存
print("1) 模板先暂存到本地临时目录")
tpl = os.path.join(tmp, "模板.xlsx")
make_template(tpl)
local = pipeline._stage_local(tpl, "tpl")
check("暂存副本路径和原文件不同", os.path.abspath(local) != os.path.abspath(tpl),
      local)
check("暂存副本内容一致",
      os.path.getsize(local) == os.path.getsize(tpl))
check("暂存目录在系统临时目录下",
      os.path.dirname(os.path.abspath(local)).lower().startswith(
          tempfile.gettempdir().lower()), local)
check("扩展名保留", local.endswith(".xlsx"), local)
pipeline._cleanup([local])
check("清理后副本已删除", not os.path.exists(local))

# ---------------------------------------------------------------- 2. 发布原子性
print("2) 成品发布：写完才出现在目标位置")
src = os.path.join(tmp, "src.xlsx")
make_template(src)
target = os.path.join(tmp, "deep", "dir", "成品.xlsx")
pipeline._publish_local(src, target, log=lambda *_: None)
check("目标文件已生成", os.path.exists(target))
check("自动创建了不存在的目标目录", os.path.isdir(os.path.dirname(target)))
check("没有残留 .part 半截文件", not os.path.exists(target + ".part"))
check("内容与源一致", os.path.getsize(target) == os.path.getsize(src))

# ---------------------------------------------------------------- 3. XML 引擎落地
print("3) 正常路径：走引擎写完后成品可读")
df = pd.DataFrame({"区县": ["市南", "市北", "李沧"],
                   "工单编号": ["GD-1", "GD-2", "GD-3"]})
tpl2 = os.path.join(tmp, "模板2.xlsx")
make_template(tpl2)
out2 = os.path.join(tmp, "out2.xlsx")
logs = []
pipeline.write_template(tpl2, out2, items_for(df), log=logs.append,
                        engine="xml")
check("成品存在", os.path.exists(out2))
wb = openpyxl.load_workbook(out2)
ws = wb["通报"]
check("表头正确", ws["A1"].value == "区县", str(ws["A1"].value))
check("数据落到了第 2 行", ws["B2"].value == "GD-1", str(ws["B2"].value))
check("三行数据都在", ws["A4"].value == "李沧", str(ws["A4"].value))
wb.close()
check("日志里没有报错", not any("【引擎切换】" in s for s in logs), str(logs))

# ---------------------------------------------------------------- 4. Excel 卡死
print("4) xlwings 卡死：超时结束，自动换 XML 引擎")
killed = []


class _HangBooks:
    def open(self, path):
        time.sleep(120)          # 模拟「受保护视图」等用户点确认


class _HangApp:
    pid = 424242                 # 假 PID，_kill_excel_pid 已被替换
    def __init__(self):
        self.display_alerts = True
        self.screen_updating = True
        self.books = _HangBooks()
    def calculate(self):
        pass
    def quit(self):
        pass


real_xw, real_timeout = pipeline.xw, pipeline.XL_TIMEOUT
real_kill = pipeline._kill_excel_pid
pipeline.xw = types.SimpleNamespace(App=lambda **kw: _HangApp())
pipeline.XL_TIMEOUT = 2
pipeline._kill_excel_pid = lambda pid, log=print: killed.append(pid)
try:
    tpl3 = os.path.join(tmp, "模板3.xlsx")
    make_template(tpl3)
    out3 = os.path.join(tmp, "out3.xlsx")
    logs3 = []
    t0 = time.time()
    pipeline.write_template(tpl3, out3, items_for(df), log=logs3.append,
                            engine="auto")
    cost = time.time() - t0
    check("没有无限等（2 秒超时 + 回落，总耗时 < 15 秒）", cost < 15,
          f"{cost:.1f}s")
    check("超时被写进日志", any("【超时】" in s for s in logs3), str(logs3))
    check("回落到了 XML 引擎", any("改用 XML 引擎" in s for s in logs3),
          str(logs3))
    check("结束了卡住的 Excel（带了 PID）", killed == [424242], str(killed))
    check("最终还是产出了成品", os.path.exists(out3))
    check("回落后的成品内容可用", os.path.getsize(out3) > 0)
finally:
    pipeline.xw, pipeline.XL_TIMEOUT = real_xw, real_timeout
    pipeline._kill_excel_pid = real_kill

# ---------------------------------------------------------------- 5. 早失败
print("5) 出错时提前报错，且不留半截文件")
out5 = os.path.join(tmp, "out5.xlsx")
try:
    pipeline.write_template(os.path.join(tmp, "根本没有.xlsx"), out5,
                            items_for(df))
    check("模板不存在 → 抛错", False, "没有抛异常")
except pipeline.PipelineError as e:
    check("模板不存在 → PipelineError", "模板不存在" in str(e), str(e))
check("报错后没留下成品", not os.path.exists(out5))

try:
    pipeline.write_template(tpl2, out5, items_for(df, sheet="不存在的表"))
    check("sheet 不存在 → 抛错", False, "没有抛异常")
except pipeline.PipelineError as e:
    check("sheet 不存在 → PipelineError", "不存在" in str(e), str(e))
check("报错后同样没留下成品", not os.path.exists(out5))
check("连 .part 半截文件都没有", not os.path.exists(out5 + ".part"))

# ---------------------------------------------------------------- 收尾
pipeline._cleanup([p for p in (tpl, src, target, tpl2, out2) if p])
print()
if _fail:
    print(f"WRITE STAGE TESTS FAILED（{_fail} 项失败 / {_ok} 项通过）")
    sys.exit(1)
print(f"WRITE STAGE TESTS PASS（{_ok} 项全过）")
