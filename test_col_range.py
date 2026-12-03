# -*- coding: utf-8 -*-
"""列范围写法（A:L / A:L,N / A-L / A至L）测试。

覆盖两层：
1) `_split_refs` 纯解析
2) 真跑流水线时 `formula_cols` 写范围，公式确实填到了每一行

跑法：python test_col_range.py
"""
import copy
import io
import os
import shutil
import sys
import tempfile
import zipfile

sys.path.insert(0, os.getcwd())

from openpyxl import Workbook, load_workbook

from defaults import DEFAULT_CONFIG
from pipeline import _split_refs, run_pipeline

FAILED = []


def chk(name, cond, extra=""):
    print(("  [OK]   " if cond else "  [FAIL] ") + name
          + ("" if cond else f"   << {extra}"))
    if not cond:
        FAILED.append(name)


def test_parse():
    print("1) 解析：范围 / 混写 / 各种分隔符")
    cases = [
        ("A:L", ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L"]),
        ("A,L", ["A", "L"]),
        ("A,B,C", ["A", "B", "C"]),
        ("A:L,N", ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J",
                   "K", "L", "N"]),
        ("A-L", list("ABCDEFGHIJKL")),
        ("A~D", ["A", "B", "C", "D"]),
        ("A至D", ["A", "B", "C", "D"]),
        ("Y:AE", ["Y", "Z", "AA", "AB", "AC", "AD", "AE"]),
        ("L:A", ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J",
                 "K", "L"]),      # 反着写也认
        ("A:L,A", list("ABCDEFGHIJKL")),   # 去重
        ("A:L，N", ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J",
                    "K", "L", "N"]),       # 中文逗号
        ("A、B、C", ["A", "B", "C"]),       # 顿号
        ("A;B;C", ["A", "B", "C"]),        # 分号
        ("A : L", ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J",
                   "K", "L"]),             # 带空格
        ("装维人员", ["装维人员"]),          # 表头名原样保留
        ("", []),
    ]
    for spec, want in cases:
        got = _split_refs(spec)
        chk(f"{spec!r} → {len(want)} 列", got == want, got)

    chk("列表里混写范围", _split_refs(["A:B", "D"]) == ["A", "B", "D"],
        _split_refs(["A:B", "D"]))
    chk("小写自动大写展开", _split_refs("a:c") == ["A", "B", "C"],
        _split_refs("a:c"))


def test_pipeline():
    print("2) 真跑流水线：formula_cols 写 'D:D' 能填到每一行")
    tmp = tempfile.mkdtemp(prefix="qlrange_")
    try:
        wb = Workbook()
        ws = wb.active
        ws.title = "测试表"
        for i, c in enumerate(["区县", "工单编号"], 1):
            ws.cell(row=1, column=i, value=c)
        ws["C1"] = "拼接"                 # 公式列
        ws["C2"] = "=A2&B2"               # 模板公式，靠外推填到下面各行
        tpl = os.path.join(tmp, "模板.xlsx")
        wb.save(tpl)

        csv = os.path.join(tmp, "d.csv")
        with io.open(csv, "w", encoding="gbk", newline="") as f:
            f.write("区县,工单编号\n市南,GD-001\n市北,GD-002\n李沧,GD-003\n")
        zp = os.path.join(tmp, "pack.zip")
        with zipfile.ZipFile(zp, "w") as z:
            z.write(csv, "d.csv")

        cfg = copy.deepcopy(DEFAULT_CONFIG)
        cfg["zip"].update({"mode": "file", "path": zp, "min_age_sec": 0})
        cfg["template"].update({
            "path": tpl, "engine": "xml",
            "output_dir": os.path.join(tmp, "out"),
            "sheets": [{"sheet": "测试表", "start_col": "A",
                        "columns": ["区县", "工单编号"],
                        "formula_cols": ["C:C"],      # ← 范围写法
                        "text_cols": ["A:C"],         # ← 范围写文本列
                        "formula_template_row": 2,
                        "full_replace": True,
                        "overwrite_template": False}]})
        cfg["images"] = []
        cfg["filter"] = {"enabled": False}
        cfg["mingdao"]["prefilter"] = {"pull": False}

        lines = []
        res = run_pipeline(cfg, log=lines.append)
        chk("出表成功", os.path.exists(res["output_xlsx"]),
            res.get("output_xlsx"))
        wb2 = load_workbook(res["output_xlsx"])
        ws2 = wb2["测试表"]
        chk("第 3 行有公式且列引用跟着走",
            str(ws2["C3"].value or "").startswith("=")
            and "A3" in str(ws2["C3"].value), ws2["C3"].value)
        chk("第 4 行也有公式（填到数据最后一行）",
            str(ws2["C4"].value or "").startswith("="), ws2["C4"].value)
        chk("数据本身没写歪", ws2["B3"].value == "GD-002", ws2["B3"].value)
        wb2.close()
        chk("没有『无法解析』的告警",
            not any("无法解析" in x for x in lines),
            [x for x in lines if "无法解析" in x])
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def main():
    test_parse()
    test_pipeline()
    print()
    if FAILED:
        print(f"失败 {len(FAILED)} 项：" + "、".join(FAILED))
        return 1
    print("COL RANGE TESTS PASS")
    return 0


if __name__ == "__main__":
    sys.exit(main())
