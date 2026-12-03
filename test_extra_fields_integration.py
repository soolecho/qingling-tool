# -*- coding: utf-8 -*-
"""集成验证：明道云多出字段并入生成表后，XML 写入引擎完整跑通。"""
import json
import os
import shutil
import sys
import tempfile
from datetime import datetime

os.chdir(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import openpyxl
import pandas as pd

import pipeline
from pipeline import run_pipeline

TMP = tempfile.mkdtemp(prefix="extra_fields_test_")


def load_cfg():
    """夹具：优先用老的 config.全量工单.json，没有就从 tasks 里挑一个配了
    压缩包的任务（任务文件格式与它兼容）。都没有就返回 None 走跳过。"""
    if os.path.exists("config.全量工单.json"):
        with open("config.全量工单.json", encoding="utf-8") as f:
            return json.load(f)
    import task_store
    for p in task_store.list_task_files():
        c = task_store.read_task(p)
        if (c.get("zip") or {}).get("dir"):
            return c
    return None


cfg = load_cfg()
if cfg is None:
    print("跳过：没有可用配置（config.全量工单.json 不存在，"
          "tasks 里也没有配压缩包目录的任务）")
    sys.exit(0)
cfg["template"]["output_dir"] = TMP
# 本测试的多出字段是 fake_prefilter 造出来的，不需要真去拉明道云。
# 源任务若开着「回拉比对」又没配全工作表，prefilter_by_remote 会先抛
# 「未配全」把测试挂掉，跟被测逻辑无关，这里明确关掉。
cfg.setdefault("mingdao", {}).setdefault("prefilter", {})["pull"] = False
cfg["cleanup_after_run"] = False   # 测试保留解压文件，避免反复解压

orig_prefilter = pipeline.prefilter_by_remote


def fake_prefilter(df, pre_cfg, log=print):
    out = orig_prefilter(df, pre_cfg, log=log)
    # 模拟明道云多出字段：一个文本（别人手填）、一个日期时间
    out["清理结果"] = [None if i % 3 == 0 else f"结果{i}"
                       for i in range(len(out))]
    out["明道云登记时间"] = pd.to_datetime(
        ["2026-10-20 09:30:00"] * len(out))
    log(f"[测试] 已注入 2 个明道云多出字段，共 {len(out.columns)} 列")
    return out


pipeline.prefilter_by_remote = fake_prefilter

logs = []


def log(msg):
    logs.append(str(msg))
    print(msg, flush=True)


result = run_pipeline(cfg, log=log)
out_xlsx = result["output_xlsx"]
print("输出:", out_xlsx)

wb = openpyxl.load_workbook(out_xlsx, read_only=True)
ws = wb["全量工单"]
dim = ws.calculate_dimension()
print("维度:", dim)
assert dim.endswith("DH10919"), f"应扩展到 DH 列，实际 {dim}"

# DF=110 是第98个CSV列；多出字段应落在 DG=111 / DH=112
rows = list(ws.iter_rows(min_row=1, max_row=3, min_col=111, max_col=112,
                         values_only=True))
hdr, r2, r3 = rows
print("表头 DG1:DH1 =", hdr)
assert hdr[0] == "清理结果" and hdr[1] == "明道云登记时间", hdr
print("第2行 =", r2)
print("第3行 =", r3)
# 清理结果：i=0 → None；i=1 → 结果1
assert r2[0] is None and r3[0] == "结果1", (r2, r3)
# 日期列：读出来应是 datetime（样式正确），不是序列值数字
assert hasattr(r2[1], "year") and r2[1].year == 2026, r2
assert r2[1] == datetime(2026, 10, 20, 9, 30), r2
# 原有数据没被挤坏：M2 工单编号仍在
all_r2 = list(ws.iter_rows(min_row=2, max_row=2, min_col=13, max_col=13,
                           values_only=True))[0]
assert all_r2[0] == "SD-851-180323-19540", all_r2
wb.close()
print("集成验证通过 ✓  多出字段写入 DG/DH，日期样式正确，原数据无损")
shutil.rmtree(TMP, ignore_errors=True)
print("TMP cleaned")
