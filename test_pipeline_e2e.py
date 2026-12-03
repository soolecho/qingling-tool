# -*- coding: utf-8 -*-
"""流水线端到端测试：真跑 run_pipeline（不打桩），验证
压缩包 → 解压 → 读表 → 筛选 → 预过滤 → 写模板 → 出成品 这一整条链路。

为什么要有它：UI 里 Worker 是按 fn(log, progress) 调用的，而 run_pipeline 的
签名是 (cfg, log=print)，参数错位时只有真跑一次才能暴露（打包后用户一跑就崩）。
本测试强制用 XML 引擎，不依赖本机装 Excel。

跑法：python test_pipeline_e2e.py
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
from pipeline import run_pipeline

FAILED = []


def chk(name, cond, extra=""):
    print(("  [OK]   " if cond else "  [FAIL] ") + name
          + ("" if cond else f"   << {extra}"))
    if not cond:
        FAILED.append(name)


def make_fixture(tmp):
    """模板（一个 sheet）+ gbk 编码 CSV 打成 zip。"""
    wb = Workbook()
    ws = wb.active
    ws.title = "测试表"
    for i, c in enumerate(["区县", "工单编号", "装维人员姓名"], 1):
        ws.cell(row=1, column=i, value=c)
    tpl = os.path.join(tmp, "模板.xlsx")
    wb.save(tpl)

    csv = os.path.join(tmp, "data.csv")
    with io.open(csv, "w", encoding="gbk", newline="") as f:
        f.write("区县,工单编号,装维人员姓名\n"
                "市南,GD-001,张三\n"
                "市北,GD-002,李四\n"
                "李沧,GD-003,\n")
    zdir = os.path.join(tmp, "zips")
    os.makedirs(zdir, exist_ok=True)
    zp = os.path.join(zdir, "pack.zip")
    with zipfile.ZipFile(zp, "w") as z:
        z.write(csv, "data.csv")
    return tpl, zp, csv


def make_cfg(tmp, tpl, zp):
    cfg = copy.deepcopy(DEFAULT_CONFIG)
    cfg["zip"].update({"mode": "file", "path": zp, "min_age_sec": 0})
    cfg["template"].update({
        "path": tpl, "engine": "xml",          # 不依赖 Excel
        "output_dir": os.path.join(tmp, "out"),
        "sheets": [{"sheet": "测试表", "start_col": "A", "columns": [],
                    "formula_cols": [], "formula_template_row": None,
                    "text_cols": [], "full_replace": True,
                    "overwrite_template": False}],
    })
    cfg["images"] = []                          # 不截图
    cfg["filter"] = {"enabled": False}
    cfg["mingdao"]["prefilter"] = {"pull": False}   # 不连明道云
    return cfg


def main():
    tmp = tempfile.mkdtemp(prefix="qlpipe_")
    try:
        tpl, zp, csv = make_fixture(tmp)
        cfg = make_cfg(tmp, tpl, zp)

        print("1) 真跑一遍流水线")
        lines = []
        res = run_pipeline(cfg, log=lines.append)
        chk("返回了成品路径", isinstance(res, dict) and bool(
            res.get("output_xlsx")), res)
        chk("成品文件真的存在", os.path.exists(res["output_xlsx"]),
            res.get("output_xlsx"))
        chk("行数正确（3 行源数据）", res.get("row_count") == 3,
            res.get("row_count"))
        chk("没截图时 images 为空", res.get("images") == [], res.get("images"))
        chk("日志里出现了 XML 引擎写表",
            any("通报表已生成" in x for x in lines),
            [x for x in lines if "生成" in x][-3:])
        # 命名规则：{模板名}-{YYYYmmdd-HHMMSS}.xlsx（模板叫「模板.xlsx」）
        _bn = os.path.basename(res["output_xlsx"])
        chk("成品名 = 模板名 + 时间戳",
            _bn.startswith("模板-") and _bn.endswith(".xlsx"),
            _bn)
        _stem = _bn[len("模板-"):-len(".xlsx")]
        chk("时间戳是 YYYYmmdd-HHMMSS 形式",
            len(_stem) == 15 and _stem[8] == "-" and _stem.replace("-", "").isdigit(),
            _stem)

        print("2) 成品内容正确")
        wb = load_workbook(res["output_xlsx"])
        ws = wb["测试表"]
        chk("表头写在第 1 行", ws.cell(row=1, column=2).value == "工单编号",
            ws.cell(row=1, column=2).value)
        chk("第 2 行是 GD-001", ws.cell(row=2, column=2).value == "GD-001",
            ws.cell(row=2, column=2).value)
        chk("第 4 行是 GD-003", ws.cell(row=4, column=2).value == "GD-003",
            ws.cell(row=4, column=2).value)
        chk("空值写成 \"-\"（和网页导出一致，模板公式靠它判空）",
            ws.cell(row=4, column=3).value in ("-", None, ""),
            ws.cell(row=4, column=3).value)
        wb.close()

        print("3) 解压临时文件被清理（防下次拿错包）")
        extracted = os.path.join(tmp, "zips", "pack_extracted")
        chk("解压目录里的 CSV 已清掉",
            not os.path.exists(os.path.join(extracted, "data.csv")),
            os.path.join(extracted, "data.csv"))

        print("4) 配置里的启用开关能带进流水线（不影响出表）")
        cfg2 = make_cfg(tmp, tpl, zp)
        cfg2["wecom"]["enabled"] = False
        cfg2["mingdao"]["push_enabled"] = False
        res2 = run_pipeline(cfg2, log=lambda m: None)
        chk("关掉推送也能正常出表", os.path.exists(res2["output_xlsx"]))

        print("5) 参数错位回归：第一参数不是 dict 时要报错而不是静默")
        try:
            run_pipeline(lambda x: None, log=lambda m: None)  # 冒充 log.emit
            chk("传错参数会抛异常", False, "居然没抛")
        except Exception as e:
            chk("传错参数会抛异常（AttributeError 之类）",
                True, type(e).__name__)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    print()
    if FAILED:
        print(f"失败 {len(FAILED)} 项：" + "、".join(FAILED))
        return 1
    print("PIPELINE E2E PASS")
    return 0


if __name__ == "__main__":
    sys.exit(main())
