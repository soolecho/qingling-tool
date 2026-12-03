# -*- coding: utf-8 -*-
"""接龙（append）在**真实流水线**里也要生效。

之前的 test_append_sheet 只测了 merge_append_items 本身，漏了
run_pipeline 构造 sheet_items 时要把 append 传下去 —— 实测 5 段 FTTR
写同一个 sheet 时只剩最后一段的 106 行。这个测试盯的就是那条缝。
"""
import json
import os
import shutil
import sys
import tempfile

import openpyxl

import pipeline
import stages as stages_mod

FAILED = []


def chk(name, ok, extra=""):
    print(("  [OK]   " if ok else "  [FAIL] ") + name + (f"  -> {extra}" if extra else ""))
    if not ok:
        FAILED.append(name)


def make_xlsx(path, header, rows, sheet="数据"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    ws.append(header)
    for r in rows:
        ws.append(r)
    wb.save(path)


def main():
    tmp = tempfile.mkdtemp(prefix="append_pl_")
    src_dir = os.path.join(tmp, "download")
    out_dir = os.path.join(tmp, "out")
    os.makedirs(src_dir)
    os.makedirs(out_dir)

    header = ["地市", "区县", "串号", "设备类型"]
    make_xlsx(os.path.join(src_dir, "A主设备.xlsx"), header,
              [["青岛", "崂山", f"A{i}", "FTTR主设备"] for i in range(3)])
    make_xlsx(os.path.join(src_dir, "B从设备.xlsx"), header,
              [["青岛", "市北", f"B{i}", "FTTR从设备"] for i in range(2)])
    make_xlsx(os.path.join(src_dir, "C组网.xlsx"), header,
              [["青岛", "李沧", f"C{i}", "智能组网"] for i in range(1)])

    tpl = os.path.join(tmp, "模板.xlsx")
    make_xlsx(tpl, header, [["占位", "占位", "占位", "占位"]], sheet="汇总表")

    def stage(name, kw, append):
        return {
            "name": name, "enabled": True, "on_missing": "skip",
            "source_sheet": "数据",
            "zip": {"mode": "folder", "source_type": "table", "dir": src_dir,
                    "pattern": "*.xlsx", "name_contains": kw, "recursive": False,
                    "min_age_sec": 0, "skip_same": False},
            "filter": {"enabled": False, "conditions": []},
            "column_map": {}, "mingdao": {},
            "sheets": [{
                "sheet": "汇总表", "start_col": "A",
                "columns": header, "formula_cols": [],
                "text_cols": ["串号"], "full_replace": True,
                "append": append, "blank_mode": "blank",
            }],
        }

    cfg = {
        "template": {"path": tpl, "output_dir": out_dir, "output_name": "接龙验证",
                     "engine": "xml", "freeze_values": False, "sheets": []},
        "stages": [stage("主设备", "A主设备", False),
                   stage("从设备", "B从设备", True),
                   stage("组网", "C组网", True)],
        "images": [], "fetch": {"enabled": False},
        "wecom": {"enabled": False}, "wechat": {"enabled": False},
        "mingdao": {"enabled": False}, "send_book": {"enabled": False},
        "notify": {"enabled": False},
    }

    print("1) 三段写同一个 sheet，后两段选追加")
    res = pipeline.run_pipeline(cfg, log=lambda *_: None)
    wb = openpyxl.load_workbook(res["output_xlsx"], read_only=True)
    ws = wb["汇总表"]
    ws.reset_dimensions()
    rows = [r for r in ws.iter_rows(min_row=2, values_only=True)
            if any(v is not None for v in r)]
    wb.close()
    chk("行数 3+2+1=6", len(rows) == 6, len(rows))
    chk("表头只写一次（第 2 行是 A 表数据）", rows[0][2] == "A0", rows[0][2])
    chk("顺序：A 段在最前、C 段在最后",
        [r[2] for r in rows] == ["A0", "A1", "A2", "B0", "B1", "C0"],
        [r[2] for r in rows])

    print("2) 把第二段改成「全量替换」：接龙从这一段重新开始（前面被清掉）")
    cfg["stages"][1]["sheets"][0]["append"] = False
    res = pipeline.run_pipeline(cfg, log=lambda *_: None)
    wb = openpyxl.load_workbook(res["output_xlsx"], read_only=True)
    ws = wb["汇总表"]
    ws.reset_dimensions()
    rows = [r for r in ws.iter_rows(min_row=2, values_only=True)
            if any(v is not None for v in r)]
    wb.close()
    chk("只剩第 2 段 + 接在它后面的第 3 段（2+1=3 行）", len(rows) == 3, len(rows))
    chk("A 段被替换清掉", [r[2] for r in rows] == ["B0", "B1", "C0"],
        [r[2] for r in rows])

    shutil.rmtree(tmp, ignore_errors=True)
    print()
    if FAILED:
        print(f"✘ {len(FAILED)} 项失败: {FAILED}")
        return 1
    print("✔ 全部通过")
    return 0


if __name__ == "__main__":
    sys.exit(main())
