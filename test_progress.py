# -*- coding: utf-8 -*-
"""
进度回调的回归（真跑一遍流水线，不打桩）
========================================
以前 Worker 是按 fn(log, progress) 调的，但 run_pipeline 只接了 log，
progress 从没 emit 过 —— 界面上进度条从头到尾停在 5%，1 万行写 20 秒
看着像卡死。

这里钉住：
1. progress 会被调用，且值落在 0-100；
2. 单调不减（不会从 60 跳回 10）；
3. 最后一定到 100（不然进度条永远差一截）；
4. 写表阶段真的有中间值（不是一步从 45 跳到 91）；
5. 不传 progress 也照样能跑（定时任务/命令行不传）。

跑法：python test_progress.py
"""
import copy
import io
import os
import sys
import tempfile
import zipfile

sys.path.insert(0, os.getcwd())

from openpyxl import Workbook

from defaults import DEFAULT_CONFIG
from pipeline import run_pipeline

FAILED = []


def chk(name, cond, extra=""):
    print(("  [OK]   " if cond else "  [FAIL] ") + name
          + ("" if cond else f"   << {extra}"))
    if not cond:
        FAILED.append(name)


def make_fixture(tmp, rows=4000):
    wb = Workbook()
    ws = wb.active
    ws.title = "测试表"
    for i, c in enumerate(["区县", "工单编号", "装维人员姓名"], 1):
        ws.cell(row=1, column=i, value=c)
    tpl = os.path.join(tmp, "模板.xlsx")
    wb.save(tpl)

    csv = os.path.join(tmp, "data.csv")
    with io.open(csv, "w", encoding="gbk", newline="") as f:
        f.write("区县,工单编号,装维人员姓名\n")
        for i in range(rows):
            f.write(f"市南,GD-{i:05d},张三\n")
    zdir = os.path.join(tmp, "zips")
    os.makedirs(zdir, exist_ok=True)
    zp = os.path.join(zdir, "pack.zip")
    with zipfile.ZipFile(zp, "w") as z:
        z.write(csv, "data.csv")
    return tpl, zp


def make_cfg(tmp, tpl, zp):
    cfg = copy.deepcopy(DEFAULT_CONFIG)
    cfg["zip"].update({"mode": "file", "path": zp, "min_age_sec": 0})
    cfg["template"].update({
        "path": tpl, "engine": "xml",
        "output_dir": os.path.join(tmp, "out"),
        "sheets": [{"sheet": "测试表", "start_col": "A", "columns": [],
                    "formula_cols": [], "formula_template_row": None,
                    "text_cols": [], "full_replace": True,
                    "overwrite_template": False}],
    })
    cfg["column_map"] = {}
    cfg["target_sheet"] = "测试表"
    cfg["images"] = []
    return cfg


def run_with_progress(cfg, log=None):
    seen = []

    def prog(v):
        seen.append(int(v))

    res = run_pipeline(cfg, log=log or (lambda *_: None), progress=prog)
    return res, seen


print("1) progress 被调用，值在 0-100 且单调不减")
tmp = tempfile.mkdtemp(prefix="qlprog_")
tpl, zp = make_fixture(tmp)
cfg = make_cfg(tmp, tpl, zp)
res, seen = run_with_progress(cfg)
chk("收到了进度回调", bool(seen), str(seen))
chk("全部落在 0-100", all(0 <= v <= 100 for v in seen), str(seen))
chk("单调不减", all(b >= a for a, b in zip(seen, seen[1:])), str(seen))

print("2) 最后一定到 100（否则进度条永远差一截）")
chk("最后一个值是 100", seen and seen[-1] == 100, str(seen[-1:]))

print("3) 写表阶段有中间值（不是 45 直接跳到 91）")
mid = [v for v in seen if 46 <= v <= 90]
chk("45-91 之间有中间进度", len(mid) >= 2, str(seen))

print("4) 日志里能看到人类可读的写入进度")
logs = []
run_with_progress(make_cfg(tmp, tpl, zp), log=logs.append)
chk("日志含「写入进度」", any("写入进度" in str(x) for x in logs),
    str([x for x in logs if "写入" in str(x)][:3]))
chk("日志里带「第 N/M 行」",
    any("行）" in str(x) and "写入进度" in str(x) for x in logs), "")

print("5) 不传 progress 也能跑（定时任务/命令行不传）")
tmp2 = tempfile.mkdtemp(prefix="qlprog2_")
tpl2, zp2 = make_fixture(tmp2, rows=200)
res2 = run_pipeline(make_cfg(tmp2, tpl2, zp2), log=lambda *_: None)
chk("照样出成品", res2 and os.path.exists(res2["output_xlsx"]),
    str(res2.get("output_xlsx")))

print("6) progress 回调自己抛异常时不影响主流程")
tmp3 = tempfile.mkdtemp(prefix="qlprog3_")
tpl3, zp3 = make_fixture(tmp3, rows=200)


def bad_prog(v):
    raise RuntimeError("模拟界面已关闭")


try:
    res3 = run_pipeline(make_cfg(tmp3, tpl3, zp3), log=lambda *_: None,
                        progress=bad_prog)
    chk("进度回调抛错不影响出表",
        res3 and os.path.exists(res3["output_xlsx"]), "")
except Exception as e:
    chk("进度回调抛错不影响出表", False, f"{type(e).__name__}: {e}")

print()
if FAILED:
    print(f"PROGRESS TESTS FAILED（{len(FAILED)} 项失败）")
    sys.exit(1)
print("PROGRESS TESTS PASS")
