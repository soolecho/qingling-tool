# -*- coding: utf-8 -*-
"""回归：成品表表头重名时，上传必须读「最左边」那列。

背景：成品表 L 列（12）是公式算出来的「装维人员姓名」，BQ 列（69）是
源表原样带过来的同名列。以前 read_detail_rows 按表头名建字典，后出现的
列覆盖前面的，于是读到 BQ —— 那列大多是空的，明道云上整列空白。
用户明明在「从 Excel 选列」里勾的是最前面那个，上传的却是最后一列。
"""
import os
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import openpyxl

import mingdao_push as mp


def _make_book(path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "明细"
    # A~K 随便占位，L(12) 是结论列，M~BP 占位，BQ(69) 是同名的源数据列
    head = {1: "区县", 2: "工单编号"}
    head[12] = "装维人员姓名"
    head[69] = "装维人员姓名"
    head[70] = "备注"
    for col, name in head.items():
        ws.cell(row=1, column=col, value=name)
    rows = [("市北", "GD-001", "张三", None, "A"),
            ("市南", "GD-002", "李四", "王五", "B"),   # 右边那列有值也要读最左
            ("市北", "GD-003", None, None, "C")]
    for i, (area, no, left, right, memo) in enumerate(rows, start=2):
        ws.cell(row=i, column=1, value=area)
        ws.cell(row=i, column=2, value=no)
        if left is not None:
            ws.cell(row=i, column=12, value=left)
        if right is not None:
            ws.cell(row=i, column=69, value=right)
        ws.cell(row=i, column=70, value=memo)
    wb.save(path)


def main():
    tmp = tempfile.mkdtemp(prefix="duphead_")
    path = os.path.join(tmp, "成品表.xlsx")
    _make_book(path)

    logs = []
    recs = mp.read_detail_rows(path, "明细", 2,
                               ["区县", "工单编号", "装维人员姓名", "备注"],
                               log=logs.append)
    by_no = {r["工单编号"]: r for r in recs}
    checks = [
        ("读到 3 行", len(recs) == 3, str(len(recs))),
        ("GD-001 的姓名取自 L 列", by_no["GD-001"].get("装维人员姓名") == "张三",
         str(by_no["GD-001"].get("装维人员姓名"))),
        ("GD-002 不被 BQ 列覆盖", by_no["GD-002"].get("装维人员姓名") == "李四",
         str(by_no["GD-002"].get("装维人员姓名"))),
        ("GD-003 L 列空就不传（不拿 BQ 补）",
         "装维人员姓名" not in by_no["GD-003"],
         str(by_no["GD-003"])),
        ("重名有提示日志", any("重名" in m for m in logs), " / ".join(logs)),
    ]

    # 反过来：用「列名@BQ」精确指定时，必须取右边那列
    recs2 = mp.read_detail_rows(path, "明细", 2, ["工单编号", "装维人员姓名@BQ"],
                                log=lambda *_: None)
    b2 = {r["工单编号"]: r for r in recs2}
    checks.append(("@BQ 钉列取右边那列",
                   b2["GD-002"].get("装维人员姓名@BQ") == "王五",
                   str(b2["GD-002"].get("装维人员姓名@BQ"))))
    checks.append(("@BQ 时 L 列空的行读到右边值",
                   b2["GD-003"].get("装维人员姓名@BQ") is None,
                   str(b2["GD-003"])))

    # ---- 「列名@列字母」不能污染明道云字段名 ----
    class FakeMd:
        def __init__(self, has):
            self.fields = ([{"name": "装维人员姓名", "control_id": "c_name"}]
                           if has else [])
            self.added = []

        def get_worksheet_fields(self, ws, refresh=False):
            return self.fields

        def add_fields(self, ws, specs, log=None):
            self.added.extend(s["name"] for s in specs)
            for i, s in enumerate(specs):
                self.fields.append({"name": s["name"],
                                    "control_id": f"c_new{i}"})

    md1 = FakeMd(has=True)
    mp.ensure_fields(md1, "ws", ["装维人员姓名@L"],
                     [{"装维人员姓名@L": "张三"}], log=lambda *_: None)
    checks.append(("@L 能对上已有字段，不会重复新建",
                   not md1.added, str(md1.added)))

    md2 = FakeMd(has=False)
    mp.ensure_fields(md2, "ws", ["装维人员姓名@L"],
                     [{"装维人员姓名@L": "张三"}], log=lambda *_: None)
    checks.append(("新建字段名不带 @L", md2.added == ["装维人员姓名"],
                   str(md2.added)))

    bad = 0
    for name, ok, got in checks:
        print(("  OK  " if ok else "  FAIL") + f" {name}" + ("" if ok else f"  → {got}"))
        bad += 0 if ok else 1
    print(f"\n{len(checks) - bad}/{len(checks)} 通过")
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
