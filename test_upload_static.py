# -*- coding: utf-8 -*-
"""上传前静态化：LET 表传上去的必须是「静态表」，而且不影响普通表。

要验证的三件事，正好对应上传明道云的三个条件：
  1. 动态表 → 上传读的是 静态表（有全量行，才能按关键字段更新/新增）；
  2. 普通表 → 照旧传原表，不多生成一张；
  3. 公式没算出来（#VALUE!）→ 这个目标直接不传，避免读到空表去清空明道云。
"""
import os
import shutil
import sys
import tempfile

sys.path.insert(0, os.getcwd())

import openpyxl

import mingdao_push as mp
import sheet_static
import xlsx_recalc

FAILED = []
CALLS = []
GOOD_VALUES = [[24, 3], ["区县", "维护站"],
               ["长安区", "站1"], ["未央区", "站2"], ["碑林区", "站3"]]


def chk(name, cond, extra=""):
    print(("  [OK]   " if cond else "  [FAIL] ") + name
          + ("" if cond else f"   << {extra}"))
    if not cond:
        FAILED.append(name)


def build_book(path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "动态表"
    ws["A1"], ws["B1"] = 24, 3
    ws["A2"], ws["B2"] = "区县", "维护站"
    # 动态数组公式（真实文件里只有这一格有值）
    ws["A3"] = "=_xlfn.LET(x,1,x)"
    ws2 = wb.create_sheet("普通表")
    ws2["A1"], ws2["A2"] = "区县", "长安区"
    wb.save(path)
    wb.close()


def fake_push(md_cfg, output_xlsx, log=print, cached=None):
    CALLS.append({
        "ws": md_cfg.get("worksheet_id"),
        "sheet": (md_cfg.get("detail") or {}).get("sheet"),
        "file": cached or output_xlsx,
    })
    return "ok"


def make_prepare(values_for=None, fail_for=()):
    """假的重算：交出一份本地副本，并按 sheet 给出「算好的值」。"""
    def _prep(path, log=print, read_sheets=None, values_out=None, **kw):
        copy_path = path + ".cached.xlsx"
        shutil.copy2(path, copy_path)
        if values_out is not None:
            for s in (read_sheets or []):
                if s in fail_for:
                    values_out[s] = [["#VALUE!"]]
                else:
                    values_out[s] = list(values_for or GOOD_VALUES)
        return True, "", copy_path
    return _prep


def cfg_for(uploads):
    return {
        "mingdao": {"push_enabled": True, "app_key": "AK",
                    "base_url": "http://x", "uploads": uploads},
        # 固化关掉 = 退回「另存静态表」这条路（默认固化开时是就地固化）
        "template": {"sheets": [{"sheet": "动态表"}], "freeze_values": False},
    }


def main():
    tmp = tempfile.mkdtemp(prefix="up-static-")
    path = os.path.join(tmp, "成品.xlsx")
    build_book(path)

    mp.push = fake_push
    xlsx_recalc.prepare_cached = make_prepare()

    print("1) 动态表自动转静态表，普通表照旧")
    cfg = cfg_for([
        {"name": "装机", "enabled": True, "sheet": "动态表",
         "mingdao": {"worksheet_id": "ws1", "mode": "detail",
                     "detail": {"sheet": "动态表", "col_map": {"区县": "c1"}}}},
        {"name": "通报", "enabled": True, "sheet": "普通表",
         "mingdao": {"worksheet_id": "ws2", "mode": "detail",
                     "detail": {"sheet": "普通表", "col_map": {"区县": "c1"}}}},
    ])
    CALLS.clear()
    out = mp.push_uploads(cfg, path, log=lambda s: None)
    sheets = {c["ws"]: c["sheet"] for c in CALLS}
    chk("动态表传的是静态表", sheets.get("ws1") == "动态表_静态", sheets)
    chk("普通表原样传", sheets.get("ws2") == "普通表", sheets)
    chk("两个目标都传了", len(CALLS) == 2, len(CALLS))
    wb = openpyxl.load_workbook(path)
    chk("成品文件里能看到静态表", "动态表_静态" in wb.sheetnames,
        wb.sheetnames)
    chk("静态表有全量行", wb["动态表_静态"].max_row == 5,
        wb["动态表_静态"].max_row)
    wb.close()
    chk("归到同一批上传", "ok" in out, out)

    print("2) #VALUE! 时这个目标直接不传（避免清空明道云）")
    path2 = os.path.join(tmp, "成品2.xlsx")
    build_book(path2)
    xlsx_recalc.prepare_cached = make_prepare(fail_for=("动态表",))
    CALLS.clear()
    out = mp.push_uploads(cfg, path2, log=lambda s: None)
    chk("动态表目标被跳过", all(c["ws"] != "ws1" for c in CALLS), CALLS)
    chk("普通表照常传", [c["ws"] for c in CALLS] == ["ws2"], CALLS)
    chk("返回里说明了原因", "没能量化" in out or "没能静态化" in out
        or "静态" in out, out)

    print("3) 关掉静态化 → 传原表（老行为）")
    path3 = os.path.join(tmp, "成品3.xlsx")
    build_book(path3)
    xlsx_recalc.prepare_cached = make_prepare()
    cfg3 = cfg_for([
        {"name": "装机", "enabled": True, "sheet": "动态表",
         "static": {"mode": "off"},
         "mingdao": {"worksheet_id": "ws1", "mode": "detail",
                     "detail": {"sheet": "动态表", "col_map": {"区县": "c1"}}}},
    ])
    CALLS.clear()
    mp.push_uploads(cfg3, path3, log=lambda s: None)
    chk("读原表", CALLS and CALLS[0]["sheet"] == "动态表", CALLS)
    wb = openpyxl.load_workbook(path3)
    chk("不生成静态表", "动态表_静态" not in wb.sheetnames, wb.sheetnames)
    wb.close()

    print("4) 指定表 → 静态（上传 A 表，实际传 B 表的计算结果）")
    path4 = os.path.join(tmp, "成品4.xlsx")
    build_book(path4)
    cfg4 = cfg_for([
        {"name": "装机", "enabled": True, "sheet": "普通表",
         "static": {"mode": "manual", "source": "动态表"},
         "mingdao": {"worksheet_id": "ws9", "mode": "detail",
                     "detail": {"sheet": "普通表", "col_map": {"区县": "c1"}}}},
    ])
    CALLS.clear()
    mp.push_uploads(cfg4, path4, log=lambda s: None)
    chk("按指定表生成静态表", CALLS and CALLS[0]["sheet"] == "动态表_静态", CALLS)

    print()
    if FAILED:
        print(f"❌ {len(FAILED)} 项没通过：" + "、".join(FAILED))
        return 1
    print("✅ 全部通过")
    return 0


if __name__ == "__main__":
    sys.exit(main())
