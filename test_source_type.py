# -*- coding: utf-8 -*-
"""验证：原始表来源可以是压缩包，也可以直接是表格文件；文件名支持模糊匹配。

覆盖：
  1) 表格模式下只挑表格文件（忽略同目录的 zip），取最新
  2) 文件名模糊匹配：包含 / 通配符 / 多关键词 OR
  3) pattern 只写关键字 → 自动当 *关键字*；切到表格后 *.zip 自动忽略
  4) resolve_source 返回 kind（zip / table），指定文件按扩展名判断
  5) 真跑一遍 table 来源的流水线（不解压、直接读表、出成品）
  6) 定时重复保护对表格文件同样生效
  7) 任务配置能存住 source_type / 模糊规则（写盘再读回）

跑法：python test_source_type.py
"""
import copy
import os
import shutil
import sys
import tempfile
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from openpyxl import Workbook, load_workbook

import pipeline
import task_store
from defaults import DEFAULT_CONFIG
from pipeline import (build_patterns, find_latest_source, name_matches,
                      resolve_source, mark_zip_done, SkipRun, ZIP_STATE_PATH,
                      run_pipeline)

FAILED = []


def chk(name, cond, extra=""):
    print(("  [OK]   " if cond else "  [FAIL] ") + name
          + ("" if cond else f"   << {extra}"))
    if not cond:
        FAILED.append(name)


def touch_xlsx(path, rows=(("市南", "GD-001", "张三"),)):
    wb = Workbook()
    ws = wb.active
    ws.title = "测试表"
    for i, c in enumerate(["区县", "工单编号", "装维人员姓名"], 1):
        ws.cell(row=1, column=i, value=c)
    for r, row in enumerate(rows, 2):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    wb.save(path)
    wb.close()
    return path


def set_age(path, seconds):
    t = time.time() - seconds
    os.utime(path, (t, t))


def main():
    tmp = tempfile.mkdtemp(prefix="qlsrc_")
    state_bak = None
    if os.path.exists(ZIP_STATE_PATH):
        state_bak = ZIP_STATE_PATH + ".bak"
        shutil.move(ZIP_STATE_PATH, state_bak)
    logs = []
    try:
        src_dir = os.path.join(tmp, "下载")
        os.makedirs(src_dir)

        # 目录里混放：两个 xlsx、一个 csv、一个 zip（zip 不是合法 zip，只测定位）
        f_old = touch_xlsx(os.path.join(src_dir, "20260101装机清零.xlsx"))
        f_new = touch_xlsx(os.path.join(src_dir, "20261028家客工单导出.xlsx"))
        f_csv = os.path.join(src_dir, "别的报表.csv")
        with open(f_csv, "w", encoding="gbk") as f:
            f.write("区县,工单编号,装维人员姓名\n市北,GD-009,王五\n")
        f_zip = os.path.join(src_dir, "最新压缩包.zip")
        with open(f_zip, "wb") as f:
            f.write(b"PK\x03\x04" + b"0" * 100)
        f_empty = os.path.join(src_dir, "还在下载.xlsx")
        open(f_empty, "wb").close()
        set_age(f_old, 300)
        set_age(f_new, 100)
        set_age(f_csv, 50)
        set_age(f_zip, 10)

        print("1) 表格模式只挑表格文件、取最新的")
        p, desc = find_latest_source(src_dir, "table", "*.xlsx",
                                     min_age_sec=0, log=logs.append)
        chk("选中的是最新 xlsx（没被 csv/zip 抢走）",
            os.path.basename(p) == "20261028家客工单导出.xlsx", (p, desc))
        chk("空文件被跳过", os.path.basename(p) != "还在下载.xlsx", p)

        print("2) 文件名模糊匹配")
        chk("包含匹配", name_matches("20261028家客工单导出.xlsx", "家客"))
        chk("通配符 *", name_matches("20261028家客工单导出.xlsx", "家客*"))
        chk("通配符 ?", name_matches("abc.xlsx", "a?c.xlsx"))
        chk("多关键词 OR（第二个命中）",
            name_matches("20261028家客工单导出.xlsx", "装机|家客"))
        chk("多关键词 OR（都不命中）",
            not name_matches("20261028家客工单导出.xlsx", "联通;移动"))
        chk("不区分大小写", name_matches("ABC.XLSX", "abc"))
        chk("留空 = 全匹配", name_matches("任意.zip", ""))
        p2, _ = find_latest_source(src_dir, "table", "*.xlsx",
                                   name_contains="装机|别的",
                                   min_age_sec=0, log=lambda *a: None)
        chk("按关键词过滤能挑到装机那张",
            os.path.basename(p2) == "20260101装机清零.xlsx", p2)

        print("3) pattern 规则")
        chk("只写关键字 → 自动 *关键字*",
            build_patterns("家客工单", "zip") == ["*家客工单*"],
            build_patterns("家客工单", "zip"))
        chk("空 pattern → 按类型给默认",
            build_patterns("", "table") == ["*.xlsx", "*.xlsm", "*.xls",
                                            "*.csv", "*.tsv"],
            build_patterns("", "table"))
        chk("切到表格后，残留的 *.zip 被忽略",
            "*.zip" not in build_patterns("*.zip", "table"),
            build_patterns("*.zip", "table"))
        chk("多段 pattern 全保留",
            build_patterns("家客*.xlsx|*.csv", "table")
            == ["家客*.xlsx", "*.csv"],
            build_patterns("家客*.xlsx|*.csv", "table"))

        print("4) 子文件夹监控 + csv 也算表格")
        sub = os.path.join(src_dir, "20261028")
        os.makedirs(sub)
        f_sub = os.path.join(sub, "家客工单导出.csv")
        with open(f_sub, "w", encoding="gbk") as f:
            f.write("区县,工单编号,装维人员姓名\n市南,GD-100,赵六\n")
        set_age(f_sub, 5)          # 比顶层任何文件都新
        p_flat, _ = find_latest_source(src_dir, "table", "", min_age_sec=0,
                                       log=lambda *a: None)
        chk("没勾子文件夹时只看顶层",
            os.path.dirname(p_flat) == src_dir, p_flat)
        p_rec, desc_rec = find_latest_source(src_dir, "table", "",
                                             min_age_sec=0,
                                             log=lambda *a: None,
                                             recursive=True)
        chk("勾了子文件夹能找到子目录里的 csv", p_rec == f_sub,
            (p_rec, desc_rec))
        chk("说明里带上相对路径", "20261028" in desc_rec, desc_rec)
        # 自己解压出来的 _extracted 目录不该被当成新数据
        junk = os.path.join(src_dir, "pack_extracted")
        os.makedirs(junk)
        set_age(touch_xlsx(os.path.join(junk, "旧数据.xlsx")), 1)
        p_rec2, _ = find_latest_source(src_dir, "table", "", min_age_sec=0,
                                       log=lambda *a: None, recursive=True)
        chk("跳过 _extracted 子目录", p_rec2 == f_sub, p_rec2)
        # 按 pattern + 关键词也能在子目录里挑（限制文件名才不会被刚造的临时表带跑）
        p_rec3, _ = find_latest_source(src_dir, "table", "*.xlsx",
                                       name_contains="家客", min_age_sec=0,
                                       log=lambda *a: None, recursive=True)
        chk("子目录里也能按文件名过滤",
            os.path.basename(p_rec3) == "20261028家客工单导出.xlsx", p_rec3)

        print("5) resolve_source 判定 kind")
        cfg_folder = {"mode": "folder", "source_type": "table",
                      "dir": src_dir, "pattern": "*.xlsx",
                      "name_contains": "家客", "min_age_sec": 0,
                      "skip_same": False}
        src = resolve_source(cfg_folder, log=lambda *a: None)
        chk("folder 模式 kind=table", src["kind"] == "table", src)
        chk("路径就是那个 xlsx",
            os.path.basename(src["path"]) == "20261028家客工单导出.xlsx",
            src["path"])
        cfg_file = {"mode": "file", "path": f_csv, "skip_same": False}
        chk("file 模式按扩展名判 table",
            resolve_source(cfg_file, log=lambda *a: None)["kind"] == "table")
        cfg_zip = {"mode": "file", "source_type": "table",
                   "path": f_zip, "skip_same": False}
        chk("选了 .zip 仍按扩展名判 zip（不会被表类型骗）",
            resolve_source(cfg_zip, log=lambda *a: None)["kind"] == "zip")

        print("6) 真跑 table 来源的流水线")
        tpl = touch_xlsx(os.path.join(tmp, "模板.xlsx"))
        data_dir = os.path.join(tmp, "投递")
        os.makedirs(data_dir)
        data = touch_xlsx(
            os.path.join(data_dir, "20261028家客工单导出.xlsx"),
            rows=(("市南", "GD-001", "张三"), ("市北", "GD-002", "李四")))
        cfg = copy.deepcopy(DEFAULT_CONFIG)
        cfg["zip"].update({"mode": "folder", "source_type": "table",
                           "dir": data_dir, "pattern": "*.xlsx",
                           "name_contains": "家客", "min_age_sec": 0,
                           "skip_same": True})
        cfg["template"].update({
            "path": tpl, "engine": "xml",
            "output_dir": os.path.join(tmp, "out"),
            "sheets": [{"sheet": "测试表", "start_col": "A", "columns": [],
                        "formula_cols": [], "formula_template_row": None,
                        "text_cols": [], "full_replace": True,
                        "overwrite_template": False}],
        })
        cfg["images"] = []
        cfg["filter"] = {"enabled": False}
        cfg["mingdao"]["prefilter"] = {"pull": False}
        lines = []
        res = run_pipeline(cfg, log=lines.append)
        chk("成品已生成", os.path.exists(res["output_xlsx"]),
            res.get("output_xlsx"))
        chk("行数 = 源表 2 行", res.get("row_count") == 2, res.get("row_count"))
        chk("返回里标明来源是 table", res.get("source_kind") == "table", res)
        chk("日志说明无需解压",
            any("无需解压" in x for x in lines),
            [x for x in lines if "解压" in x])
        chk("没有产生 _extracted 目录",
            not any(n.endswith("_extracted") for n in os.listdir(data_dir)),
            os.listdir(data_dir))
        wb = load_workbook(res["output_xlsx"])
        ws = wb["测试表"]
        chk("成品第 2 行是 GD-001", ws.cell(row=2, column=2).value == "GD-001",
            ws.cell(row=2, column=2).value)
        chk("成品第 3 行是 GD-002", ws.cell(row=3, column=2).value == "GD-002",
            ws.cell(row=3, column=2).value)
        wb.close()

        print("7) csv 来源也能直接跑（编码自动嗅探）")
        csv_dir = os.path.join(tmp, "csv投递")
        os.makedirs(csv_dir)
        with open(os.path.join(csv_dir, "家客工单导出.csv"), "w",
                  encoding="gbk", newline="") as f:
            f.write("区县,工单编号,装维人员姓名\n"
                    "市南,GD-101,张三\n市北,GD-102,李四\n李沧,GD-103,王五\n")
        cfg_csv = copy.deepcopy(cfg)
        cfg_csv["zip"].update({"dir": csv_dir, "pattern": "*.csv",
                               "name_contains": "家客", "recursive": False})
        cfg_csv["template"]["output_dir"] = os.path.join(tmp, "out_csv")
        res_csv = run_pipeline(cfg_csv, log=lambda m: None)
        chk("csv 来源也出了成品", os.path.exists(res_csv["output_xlsx"]),
            res_csv.get("output_xlsx"))
        chk("csv 行数 = 3", res_csv.get("row_count") == 3,
            res_csv.get("row_count"))
        wb = load_workbook(res_csv["output_xlsx"])
        ws = wb["测试表"]
        chk("csv 里的中文没乱码", ws.cell(row=2, column=1).value == "市南",
            ws.cell(row=2, column=1).value)
        wb.close()

        print("8) 定时重复保护对表格文件同样生效")
        # 跑完 run_pipeline 已经记下指纹，定时再跑应该跳过
        mark_zip_done(data)
        try:
            resolve_source(cfg["zip"], scheduled=True, log=lambda *a: None)
        except SkipRun as e:
            chk("同一个表格文件第二次跳过", True, str(e)[:40])
        else:
            chk("同一个表格文件第二次跳过", False, "居然没跳过")
        chk("手动运行（非定时）不跳过",
            os.path.basename(resolve_source(
                cfg["zip"], scheduled=False,
                log=lambda *a: None)["path"]) == os.path.basename(data))

        print("9) 配置能存住来源类型与模糊规则")
        tpath = os.path.join(tmp, "任务文件.task.json")
        saved = copy.deepcopy(cfg)
        saved["zip"]["recursive"] = True
        task_store.write_task(tpath, saved)
        back = task_store.read_task(tpath)
        chk("source_type 落盘并读回",
            back["zip"].get("source_type") == "table",
            back["zip"].get("source_type"))
        chk("name_contains 落盘并读回",
            back["zip"].get("name_contains") == "家客",
            back["zip"].get("name_contains"))
        chk("pattern 落盘并读回",
            back["zip"].get("pattern") == "*.xlsx",
            back["zip"].get("pattern"))
        chk("recursive（含子文件夹）落盘并读回",
            back["zip"].get("recursive") is True,
            back["zip"].get("recursive"))
        # 老任务文件没有 source_type：必须回落成 zip，不能变成 table
        import json
        legacy = os.path.join(tmp, "老任务.task.json")
        old = {k: v for k, v in back.items() if k not in ("_meta", "schedule")}
        old["zip"] = {k: v for k, v in old["zip"].items()
                      if k != "source_type"}
        with open(legacy, "w", encoding="utf-8") as f:
            json.dump(old, f, ensure_ascii=False)
        chk("老配置缺 source_type → 默认 zip",
            task_store.read_task(legacy)["zip"].get("source_type") == "zip",
            task_store.read_task(legacy)["zip"].get("source_type"))
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
        if os.path.exists(ZIP_STATE_PATH):
            os.remove(ZIP_STATE_PATH)
        if state_bak and os.path.exists(state_bak):
            shutil.move(state_bak, ZIP_STATE_PATH)

    print()
    if FAILED:
        print(f"失败 {len(FAILED)} 项：" + "、".join(FAILED))
        return 1
    print("SOURCE-TYPE TESTS PASS")
    return 0


if __name__ == "__main__":
    sys.exit(main())
