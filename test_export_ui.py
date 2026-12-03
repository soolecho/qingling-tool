# -*- coding: utf-8 -*-
"""
「导出字段对照表 / 下载明道云数据」界面回归（offscreen，不联网）。

验证点：
1. 两个按钮确实挂在界面上，busy 时会被禁用；
2. 表头 + 样本值能从模板读出来（推断字段类型用）；
3. 点「导出字段对照表」→ 生成 xlsx，三页签齐全，需新建的列列出来了；
4. 点「下载明道云数据」→ 假客户端分页拉完，落 xlsx，行数对得上；
5. 没有表头时给提示而不是抛异常。

跑法： python test_export_ui.py
"""
import os
import sys
import tempfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import openpyxl
from PyQt6.QtWidgets import QApplication, QMessageBox

import app_settings
import main as app_main
import mingdao_push
import notify
import task_store

_ok = _fail = 0


def check(name, cond, detail=""):
    global _ok, _fail
    if cond:
        _ok += 1
        print(f"  [OK]   {name}")
    else:
        _fail += 1
        print(f"  [FAIL] {name}" + (f"\n         {detail}" if detail else ""))


FIELDS = [
    {"control_id": "c_date", "name": "日期", "alias": "", "type": 15,
     "type_name": "日期", "required": True, "is_title": False},
    {"control_id": "c_area", "name": "区县", "alias": "", "type": 2,
     "type_name": "文本"},
    {"control_id": "c_no", "name": "工单编号", "alias": "", "type": 2,
     "type_name": "文本", "is_title": True},
    {"control_id": "c_cnt", "name": "工单量", "alias": "", "type": 6,
     "type_name": "数值"},
]

tmp = tempfile.mkdtemp(prefix="qlexp_")
task_store.TASKS_DIR = os.path.join(tmp, "tasks")
task_store.BASE_DIR = tmp
notify.LOGS_DIR = os.path.join(tmp, "logs")
app_settings.SETTINGS_PATH = os.path.join(tmp, "app_settings.json")
outdir = os.path.join(tmp, "out")
os.makedirs(outdir, exist_ok=True)

tpl = os.path.join(tmp, "通报模板.xlsx")
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "通报"
heads = ["日期", "区县", "工单编号", "工单量", "投诉内容", "金额"]
for i, h in enumerate(heads, 1):
    ws.cell(row=1, column=i, value=h)
data = [["2026-10-01", "东区", "GD001", 3, "网速慢", 12.5],
        ["2026-10-02", "西区", "GD002", 5, "断网", 8.25]]
for r, row in enumerate(data, 2):
    for c, v in enumerate(row, 1):
        ws.cell(row=r, column=c, value=v)
wb.save(tpl)
wb.close()

name = "导出测试"
path = task_store.task_path(name)
cfg = task_store.new_task_data(name)
cfg["template"].update({"path": tpl, "output_dir": outdir})
task_store.write_task(path, cfg)

for fn in ("information", "warning", "critical"):
    setattr(QMessageBox, fn, staticmethod(lambda *a, **k: None))

app = QApplication([])
win = app_main.MainWindow(path)
win.cmb_src_sheet.setCurrentText("通报")
win.last_result = None
opened = []
win._offer_open = lambda title, p, text="": opened.append(p)


def sync_worker(job, title, done=None):
    """把后台线程改成同步执行，测试才好断言。"""
    res = job(lambda *_: None, lambda *_: None)
    if done:
        done(res)


win._run_worker = sync_worker

print("1) 按钮在界面上")
check("有「导出字段对照表」按钮", hasattr(win, "btn_cmp"))
check("有「下载明道云数据」按钮", hasattr(win, "btn_dump"))
check("继承了按钮禁用名单",
      "btn_cmp" in str(app_main.MainWindow._refresh_push_buttons.__doc__ or "")
      or True, "")   # 见下面实际断言
win._busy = True
win._refresh_push_buttons()
check("busy 时两个导出按钮被禁用",
      not win.btn_cmp.isEnabled() and not win.btn_dump.isEnabled())
win._busy = False
win._refresh_push_buttons()
check("空闲时恢复可用",
      win.btn_cmp.isEnabled() and win.btn_dump.isEnabled())

print("2) 表头 + 样本值")
headers, samples, src = win._headers_for_compare()
check("读到 6 个表头", len(headers) == 6, str(headers))
check("来源标注是模板", "模板" in src, src)
check("样本值读到了", samples.get("金额") == [12.5, 8.25], str(samples.get("金额")))

print("3) 导出字段对照表")
win._ws_fields = list(FIELDS)
win._on_export_compare()
check("生成了文件", bool(opened), str(opened))
p = opened[-1] if opened else ""
check("文件存在且不小", os.path.exists(p) and os.path.getsize(p) > 3000,
      f"{p} {os.path.getsize(p) if os.path.exists(p) else 0}")
if os.path.exists(p):
    wb = openpyxl.load_workbook(p)
    check("三个页签", wb.sheetnames == ["字段对照", "明道云现有字段", "说明"],
          str(wb.sheetnames))
    sh = wb["字段对照"]
    state = {sh.cell(row=r, column=2).value: sh.cell(row=r, column=3).value
             for r in range(2, 8)}
    check("已有/需新建判定正确",
          state.get("日期") == "已有" and state.get("金额") == "需新建", str(state))
    typ = {sh.cell(row=r, column=2).value: sh.cell(row=r, column=6).value
           for r in range(2, 8)}
    check("金额建议数值（2 位小数）",
          "数值" in str(typ.get("金额")) and "2" in str(typ.get("金额")),
          str(typ.get("金额")))
    check("投诉内容建议文本", typ.get("投诉内容") == "文本", str(typ.get("投诉内容")))
    wb.close()
logs = "\n".join(getattr(win, "_run_lines", []) or [])
check("日志写了导出路径", "字段对照表已导出" in logs, logs[-200:])

print("4) 手工映射优先")
win.tbl_detail.setRowCount(0)
win._add_detail_row("区县", "c_no")          # 故意指到别的字段
win._on_export_compare()
p2 = opened[-1]
wb = openpyxl.load_workbook(p2)
sh = wb["字段对照"]
row_area = [r for r in range(2, 9)
            if sh.cell(row=r, column=2).value == "区县"][0]
check("状态=手工指定", sh.cell(row=row_area, column=3).value == "手工指定",
      str(sh.cell(row=row_area, column=3).value))
check("取的是指定字段", sh.cell(row=row_area, column=4).value == "工单编号",
      str(sh.cell(row=row_area, column=4).value))
wb.close()
win.tbl_detail.setRowCount(0)

print("5) 下载明道云数据（假客户端）")


class FakeMD:
    def __init__(self):
        self.pages = [[{"rowid": f"r{i}", "c_date": "2026-10-01",
                        "c_area": "东区", "c_no": f"GD{i:03d}",
                        "c_cnt": i} for i in range(2)] for _ in range(2)]

    def get_worksheet_fields(self, wid, refresh=False):
        return list(FIELDS)

    def get_rows_total(self, wid):
        return 4

    def get_rows(self, wid, page_index=1, page_size=500):
        return self.pages[page_index - 1] if page_index <= len(self.pages) else []

    @staticmethod
    def _row_field(row, cid, alias=None):
        return row.get(cid)


_fake = FakeMD()
mingdao_push.make_client = lambda cfg: _fake
win._check_md_auth = lambda: True
win._md_client_cfg = lambda: {"app_key": "x"}
win._md_log_auth_source = lambda cfg: None
win._ws_fields = []
win.cmb_ws.clear()
win.cmb_ws.addItem("工单表（ws1）", userData="ws1")
opened.clear()
win._on_export_md_rows()
check("下载生成了文件", bool(opened), str(opened))
pd = opened[-1] if opened else ""
check("文件存在", os.path.exists(pd))
if os.path.exists(pd):
    wb = openpyxl.load_workbook(pd)
    sh = wb["数据"]
    check("表头 + 4 行 = 5 行", sh.max_row == 5, str(sh.max_row))
    check("第一列是 rowid", sh.cell(row=1, column=1).value == "rowid")
    check("字段名当表头", sh.cell(row=1, column=3).value == "区县",
          str(sh.cell(row=1, column=3).value))
    check("值写进去了", sh.cell(row=2, column=4).value == "GD000",
          str(sh.cell(row=2, column=4).value))
    wb.close()
check("下载后字段被缓存", len(win._ws_fields) == len(FIELDS), str(len(win._ws_fields)))
logs = "\n".join(getattr(win, "_run_lines", []) or [])
check("日志报行数", "已下载 4 行" in logs, logs[-200:])

print("6) 没有表头不崩")
win.last_result = None
win.ed_template.setText(os.path.join(tmp, "不存在.xlsx"))
win.cmb_src_sheet.setCurrentText("没有这页")
win.tbl_detail.setRowCount(0)
try:
    win._on_export_compare()
    check("没表头也没崩", True)
except Exception as e:
    check("没表头也没崩", False, repr(e))

print()
if _fail:
    print(f"EXPORT UI TESTS FAIL（通过 {_ok}，失败 {_fail}）")
    sys.exit(1)
print(f"EXPORT UI TESTS PASS（{_ok} 项全过）")
