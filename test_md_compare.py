# -*- coding: utf-8 -*-
"""md_compare 离线测试：字段对照 + 数据导出（假客户端，不碰网络）。"""
import os
import sys
import tempfile
import datetime

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import md_compare as mc

FIELDS = [
    {"control_id": "c1", "name": "区县", "alias": "", "type": 2,
     "type_name": "文本", "required": True, "is_title": False},
    {"control_id": "c2", "name": "工单编号", "alias": "", "type": 2,
     "type_name": "文本", "required": False, "is_title": True},
    {"control_id": "c3", "name": "处理时长（小时）", "alias": "", "type": 6,
     "type_name": "数值", "required": False, "is_title": False},
    {"control_id": "c4", "name": "归档日期", "alias": "", "type": 15,
     "type_name": "日期", "required": False, "is_title": False},
]

fails = []


def check(cond, msg):
    if not cond:
        fails.append(msg)
        print("  ✗", msg)
    else:
        print("  ✓", msg)


print("[1] 逐列结论")
res = mc.compare_rows(
    ["区县", "工单编号", "处理时长(小时)", "投诉内容", "金额"],
    FIELDS,
    samples={"投诉内容": ["网速慢", "断网"], "金额": [12.5, 3.25]})
state = {r["col"]: r["state"] for r in res["rows"]}
print("   ", state)
check(state["区县"] == "已有", "同名 → 已有")
check(state["工单编号"] == "已有", "同名 → 已有")
check(state["处理时长(小时)"] == "已有", "半角括号差异 → 已有")
check(state["投诉内容"] == "需新建", "没有的列 → 需新建")
check(res["counts"] == {"已有": 3, "需新建": 2, "手工指定": 0},
      f"统计正确 {res['counts']}")
types = {r["col"]: r["type"] for r in res["rows"]}
check(types["投诉内容"] == "文本", f"文本列建议类型 {types['投诉内容']}")
check("数值" in types["金额"] and "2" in types["金额"],
      f"金额建议数值+精度 {types['金额']}")
check("需新建" in mc.summarize(res), "小结提到需新建")

print("[2] 手工指定优先于自动匹配")
res2 = mc.compare_rows(["区县"], FIELDS, col_map={"区县": "c4"})
check(res2["rows"][0]["state"] == "手工指定", "col_map 里有 → 手工指定")
check(res2["rows"][0]["md_name"] == "归档日期", "取的是指定的那个字段")
res3 = mc.compare_rows(["区县"], FIELDS, col_map={"区县": "nope"})
check("不存在" in res3["rows"][0]["note"], "controlId 不存在时给提示")

print("[3] 空表头/空字段不炸")
check(mc.compare_rows([], FIELDS)["rows"] == [], "空表头")
check(len(mc.compare_rows(["区县"], [])["rows"]) == 1, "空字段表 → 需新建")

print("[4] 写对照 xlsx")
tmp = tempfile.mkdtemp()
p = os.path.join(tmp, "对照.xlsx")
mc.write_compare_xlsx(p, res, FIELDS,
                      meta={"summary": mc.summarize(res),
                            "task": "测试任务",
                            "worksheet": "工单表",
                            "created": "2026-10-27"})
check(os.path.exists(p) and os.path.getsize(p) > 3000,
      f"文件已生成 {os.path.getsize(p)} 字节")
import openpyxl
wb = openpyxl.load_workbook(p)
check(wb.sheetnames == ["字段对照", "明道云现有字段", "说明"],
      f"三个页签 {wb.sheetnames}")
ws = wb["字段对照"]
check(ws.cell(row=1, column=2).value == "Excel 列名", "表头正确")
check(ws.cell(row=2, column=2).value == "区县", "第一行列名")
check(ws.cell(row=5, column=3).value == "需新建", "第4行状态")
ws2 = wb["明道云现有字段"]
check(ws2.max_row == len(FIELDS) + 1, f"现有字段行数 {ws2.max_row}")
wb.close()


print("[5] 全量导出（假客户端 3 页）")
class FakeClient:
    def __init__(self, pages):
        self.pages = pages
        self.called = []

    def get_worksheet_fields(self, wid, refresh=False):
        return FIELDS + [{"control_id": "c5", "name": "处理人", "alias": "clr",
                          "type": 2, "type_name": "文本"}]

    def get_rows_total(self, wid):
        return sum(len(p) for p in self.pages)

    def get_rows(self, wid, page_index=1, page_size=500):
        self.called.append(page_index)
        return self.pages[page_index - 1] if page_index <= len(self.pages) else []

    @staticmethod
    def _row_field(row, cid, alias=None):
        for k in (cid, alias):
            if k and k in row:
                return row[k]
        return None


rows = [[{"rowid": f"r{i}", "c1": "东区", "c2": f"GD{i}",
          "c3": 1.5, "clr": [{"name": "张三"}],
          "ctime": datetime.datetime(2026, 10, 1, 8, 0)} for i in range(3)]
        for _ in range(3)]
fc = FakeClient(rows)
p2 = os.path.join(tmp, "数据.xlsx")
pcts = []
n, path2 = mc.export_rows_xlsx(fc, "ws1", p2, page_size=3,
                               log=lambda *_: None, progress=pcts.append)
check(n == 9, f"导出 9 行（实际 {n}）")
check(pcts and pcts[-1] == 100, f"进度到 100 {pcts}")
wb = openpyxl.load_workbook(p2)
ws = wb["数据"]
check(ws.max_row == 10, f"表头+9行 = {ws.max_row} 行")
check(ws.cell(row=1, column=2).value == "区县", "列名来自字段名")
check(ws.cell(row=2, column=6).value == "张三", "关联字段取 name")
wb.close()

print("[6] 空表也能导出")
fc2 = FakeClient([[]])
n2, _ = mc.export_rows_xlsx(fc2, "ws1", os.path.join(tmp, "空.xlsx"))
check(n2 == 0, "0 行不报错")

print()
if fails:
    print(f"FAILED {len(fails)} 项")
    for f in fails:
        print("  -", f)
    sys.exit(1)
print("ALL PASS")
