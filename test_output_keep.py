# -*- coding: utf-8 -*-
"""成品保留份数（旧产物自动删除）测试。

跑法：python test_output_keep.py
"""
import copy
import io
import os
import shutil
import sys
import tempfile
import time
import zipfile

sys.path.insert(0, os.getcwd())

from openpyxl import Workbook

from defaults import DEFAULT_CONFIG
from pipeline import cleanup_old_outputs, run_pipeline

FAILED = []


def chk(name, cond, extra=""):
    print(("  [OK]   " if cond else "  [FAIL] ") + name
          + ("" if cond else f"   << {extra}"))
    if not cond:
        FAILED.append(name)


def touch(path, mtime):
    with open(path, "wb") as f:
        f.write(b"x")
    os.utime(path, (mtime, mtime))


def case_keep_zero(tmp):
    print("1) keep=0：一份都不删")
    d = os.path.join(tmp, "k0")
    os.makedirs(d, exist_ok=True)
    for i in range(4):
        touch(os.path.join(d, f"通报-2026010{i + 1}-080000.xlsx"), 1000 + i)
    n = cleanup_old_outputs(d, "通报", 0, log=lambda m: None)
    chk("返回 0（没删）", n == 0, n)
    chk("4 份都还在", len(os.listdir(d)) == 4, os.listdir(d))


def case_keep_three(tmp):
    print("2) keep=3：5 份删最旧 2 份")
    d = os.path.join(tmp, "k3")
    os.makedirs(d, exist_ok=True)
    names = [f"通报-2026010{i + 1}-080000.xlsx" for i in range(5)]
    for i, nm in enumerate(names):
        touch(os.path.join(d, nm), 1000 + i)
    n = cleanup_old_outputs(d, "通报", 3, log=lambda m: None)
    left = sorted(os.listdir(d))
    chk("删掉 2 份", n == 2, n)
    chk("留的是最新的 3 份", left == sorted(names[2:]), left)


def case_only_matching(tmp):
    print("3) 只删「同名前缀 + .xlsx」，别的东西不碰")
    d = os.path.join(tmp, "konly")
    os.makedirs(d, exist_ok=True)
    for i in range(3):
        touch(os.path.join(d, f"通报-2026010{i + 1}-080000.xlsx"), 1000 + i)
    other = ["别的表-20260101-080000.xlsx", "通报-说明.txt",
             "通报-20260109-080000.xls", "备注.docx"]
    for nm in other:
        touch(os.path.join(d, nm), 500)
    os.makedirs(os.path.join(d, "通报-子目录"), exist_ok=True)
    n = cleanup_old_outputs(d, "通报", 1, log=lambda m: None)
    left = sorted(os.listdir(d))
    chk("只删了 2 份成品", n == 2, n)
    chk("其它文件都还在", set(other).issubset(set(left)), left)
    chk("子目录没被删", os.path.isdir(os.path.join(d, "通报-子目录")))


def case_current_protected(tmp):
    print("4) 本次刚生成的那份永远不删（哪怕它最旧）")
    d = os.path.join(tmp, "kcur")
    os.makedirs(d, exist_ok=True)
    cur = os.path.join(d, "通报-20260101-080000.xlsx")
    touch(cur, 100)                     # 故意做成最旧
    for i in range(3):
        touch(os.path.join(d, f"通报-2026020{i + 1}-080000.xlsx"), 2000 + i)
    n = cleanup_old_outputs(d, "通报", 1, log=lambda m: None, current=cur)
    left = sorted(os.listdir(d))
    chk("删了 3 份旧的", n == 3, n)
    chk("current 还在", os.path.basename(cur) in left, left)


def case_pipeline(tmp):
    print("5) 真跑流水线：keep=1 时目录里只留最新 1 份")
    wb = Workbook()
    ws = wb.active
    ws.title = "测试表"
    ws.cell(row=1, column=1, value="区县")
    tpl = os.path.join(tmp, "模板.xlsx")
    wb.save(tpl)

    csv = os.path.join(tmp, "d.csv")
    with io.open(csv, "w", encoding="gbk", newline="") as f:
        f.write("区县\n市南\n")
    zp = os.path.join(tmp, "pack.zip")
    with zipfile.ZipFile(zp, "w") as z:
        z.write(csv, "d.csv")

    out = os.path.join(tmp, "out1")
    cfg = copy.deepcopy(DEFAULT_CONFIG)
    cfg["zip"].update({"mode": "file", "path": zp, "min_age_sec": 0})
    cfg["template"].update({
        "path": tpl, "engine": "xml", "output_dir": out,
        "keep_outputs": 1,
        "sheets": [{"sheet": "测试表", "start_col": "A", "columns": [],
                    "formula_cols": [], "full_replace": True,
                    "overwrite_template": False}]})
    cfg["images"] = []
    cfg["filter"] = {"enabled": False}
    cfg["mingdao"]["prefilter"] = {"pull": False}

    logs = []
    r1 = run_pipeline(cfg, log=logs.append)
    time.sleep(1.05)          # 文件名带秒级时间戳，隔开一秒才是两份文件
    r2 = run_pipeline(cfg, log=logs.append)
    files = sorted(os.listdir(out))
    chk("两次生成后只剩 1 份", len(files) == 1, files)
    chk("留的是第二次的", os.path.basename(r2["output_xlsx"]) in files, files)
    chk("第一次的被删了",
        os.path.basename(r1["output_xlsx"]) not in files, files)
    chk("日志说明了删除", any("旧产物清理" in x for x in logs),
        [x for x in logs if "产物" in x])
    chk("成品本身是完好的", os.path.getsize(r2["output_xlsx"]) > 1000,
        os.path.getsize(r2["output_xlsx"]))


def case_default_value():
    print("6) 默认配置里保留份数有值（老任务补默认）")
    import task_store
    v = (DEFAULT_CONFIG.get("template") or {}).get("keep_outputs")
    chk("默认是 10 份", v == 10, v)
    merged = task_store.read_task_from_dict({"template": {"path": "x.xlsx"}}, "t")
    chk("老配置合并后带上默认值",
        merged["template"].get("keep_outputs") == 10,
        merged["template"].get("keep_outputs"))


def main():
    tmp = tempfile.mkdtemp(prefix="qlkeep_")
    try:
        case_keep_zero(tmp)
        case_keep_three(tmp)
        case_only_matching(tmp)
        case_current_protected(tmp)
        case_pipeline(tmp)
        case_default_value()
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    print()
    if FAILED:
        print(f"失败 {len(FAILED)} 项：" + "、".join(FAILED))
        return 1
    print("OUTPUT KEEP TESTS PASS")
    return 0


if __name__ == "__main__":
    sys.exit(main())
