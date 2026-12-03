# -*- coding: utf-8 -*-
"""就地固化：LET/FILTER 表也要变成「一整片值」，但表名不变、不多一张表。

验的是用户要的效果：
  · 「固化公式」开着时，动态数组表**就地**换成一整片值（不生成 _静态）；
  · 上传/发群/比对读到的还是同一张表，所以明道云三条（更新/跳过、
    整表重写、删多余行）都对得上；
  · 固化关掉、或就地固化算不出来时，才退回「另存 _静态 表」兜底；
  · 兜底也失败 → 这个上传目标本次不传（绝不用空表清空明道云）。
"""
import os
import re
import shutil
import sys
import tempfile
import zipfile

sys.path.insert(0, os.getcwd())

import openpyxl

import mingdao_push as mp
import send_book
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
    ws["A3"] = "=_xlfn.LET(x,1,x)"
    ws.merge_cells("A2:B2")            # 合并区要保住
    ws.column_dimensions["A"].width = 20
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import PatternFill
    ws.conditional_formatting.add(
        "A3:A9", CellIsRule(operator="equal", formula=["'长安区'"],
                            fill=PatternFill("solid", fgColor="FFC7CE")))
    ws2 = wb.create_sheet("普通表")
    ws2["A1"], ws2["A2"] = "区县", "长安区"
    wb.save(path)
    wb.close()


def fake_push(md_cfg, output_xlsx, log=print, cached=None):
    CALLS.append({"ws": md_cfg.get("worksheet_id"),
                  "sheet": (md_cfg.get("detail") or {}).get("sheet")})
    return "ok"


def make_prepare(fail_for=(), calls=None):
    def _prep(path, log=print, read_sheets=None, values_out=None, **kw):
        if calls is not None:
            calls.append({"sheets": list(read_sheets or []),
                          "force": kw.get("force")})
        copy_path = path + ".cached.xlsx"
        shutil.copy2(path, copy_path)
        if values_out is not None:
            for s in (read_sheets or []):
                values_out[s] = ([["#VALUE!"]]
                                 if s in fail_for else list(values_for or GOOD_VALUES))
        return True, "", copy_path
    values_for = None
    return _prep


def cfg_for(uploads, **tpl):
    t = {"sheets": [{"sheet": "动态表"}]}
    t.update(tpl)
    return {"mingdao": {"push_enabled": True, "app_key": "AK",
                        "base_url": "http://x", "uploads": uploads},
            "template": t}


def formulas_in(path, sheet):
    with zipfile.ZipFile(path) as zf:
        part = next(s["part"] for s in send_book._sheets(zf) if s["name"] == sheet)
        return len(re.findall(r"<f\b", zf.read(part).decode("utf-8")))


def main():
    tmp = tempfile.mkdtemp(prefix="inplace-")
    real_prep = xlsx_recalc.prepare_cached
    mp.push = fake_push
    sheet_static._ENSURE_CACHE.clear()

    print("1) 固化开着（默认）：就地固化，不多出 _静态 表")
    path = os.path.join(tmp, "成品.xlsx")
    build_book(path)
    xlsx_recalc.prepare_cached = make_prepare()
    cfg = cfg_for([{"name": "装机", "enabled": True, "sheet": "动态表",
                    "mingdao": {"worksheet_id": "ws1", "mode": "detail",
                                "detail": {"sheet": "动态表",
                                           "col_map": {"区县": "c1"}}}}])
    done, failed = sheet_static.ensure(cfg, path, log=lambda s: None)
    chk("没有额外生成静态表", done == {} and failed == {}, (done, failed))
    names = send_book.list_sheets(path)
    chk("sheet 数量没变（没有 _静态）",
        names == ["动态表", "普通表"], names)
    chk("公式已经没了", formulas_in(path, "动态表") == 0,
        formulas_in(path, "动态表"))
    wb = openpyxl.load_workbook(path)
    ws = wb["动态表"]
    chk("数据写进原表（5 行）", ws.max_row == 5, ws.max_row)
    chk("值是对的", (ws["A3"].value, ws["B4"].value) == ("长安区", "站2"),
        (ws["A3"].value, ws["B4"].value))
    chk("合并区保住了", [str(r) for r in ws.merged_cells.ranges] == ["A2:B2"],
        [str(r) for r in ws.merged_cells.ranges])
    chk("条件格式保住了",
        len(list(ws.conditional_formatting)) == 1,
        list(ws.conditional_formatting))
    chk("列宽保住了", abs(ws.column_dimensions["A"].width - 20) < 0.6,
        ws.column_dimensions["A"].width)
    wb.close()
    chk("zip 没坏", zipfile.ZipFile(path).testzip() is None, "")

    print("2) 上传读的是同一张表（表名不变），三条比对条件才对得上")
    CALLS.clear()
    out = mp.push_uploads(cfg, path, log=lambda s: None)
    chk("传的还是 动态表", CALLS and CALLS[0]["sheet"] == "动态表", CALLS)
    chk("上传成功", "ok" in str(out), out)

    print("3) 只开固化、没配上传：整本动态表也会被固化（freeze_all）")
    path3 = os.path.join(tmp, "成品3.xlsx")
    build_book(path3)
    sheet_static._ENSURE_CACHE.clear()
    xlsx_recalc.prepare_cached = make_prepare()
    done3, failed3 = sheet_static.ensure(
        {"template": {"sheets": [{"sheet": "动态表"}], "freeze_values": True}},
        path3, log=lambda s: None, freeze_all=True)
    chk("就地固化、不生成静态表", done3 == {} and failed3 == {}, done3)
    chk("公式清干净了", formulas_in(path3, "动态表") == 0, "")
    wb = openpyxl.load_workbook(path3)
    chk("行数对", wb["动态表"].max_row == 5, wb["动态表"].max_row)
    wb.close()

    print("4) 固化关掉：退回「另存 _静态 表」兜底")
    path4 = os.path.join(tmp, "成品4.xlsx")
    build_book(path4)
    sheet_static._ENSURE_CACHE.clear()
    xlsx_recalc.prepare_cached = make_prepare()
    cfg4 = cfg_for([{"name": "装机", "enabled": True, "sheet": "动态表",
                     "mingdao": {"worksheet_id": "ws1", "mode": "detail",
                                 "detail": {"sheet": "动态表",
                                            "col_map": {"区县": "c1"}}}}],
                   freeze_values=False)
    done4, failed4 = sheet_static.ensure(cfg4, path4, log=lambda s: None)
    chk("生成了 _静态", done4.get("动态表") == "动态表_静态", done4)
    chk("原表公式还在", formulas_in(path4, "动态表") > 0, "")

    print("5) 算不出来：不降级成空表，直接判失败（上传目标跳过）")
    path5 = os.path.join(tmp, "成品5.xlsx")
    build_book(path5)
    sheet_static._ENSURE_CACHE.clear()
    xlsx_recalc.prepare_cached = make_prepare(fail_for=("动态表",))
    done5, failed5 = sheet_static.ensure(cfg, path5, log=lambda s: None)
    chk("failed 里有它", "动态表" in failed5, failed5)
    chk("没生成空表", "动态表_静态" not in send_book.list_sheets(path5),
        send_book.list_sheets(path5))
    CALLS.clear()
    out5 = mp.push_uploads(cfg, path5, log=lambda s: None)
    chk("这个目标没传", all(c["ws"] != "ws1" for c in CALLS), CALLS)
    chk("返回里说明了原因", "没有能上传的目标" in str(out5)
        or "不传" in str(out5) or "没能" in str(out5), out5)

    print("6) 同一次运行只重算一次（流水线做过，上传再来命中缓存）")
    path6 = os.path.join(tmp, "成品6.xlsx")
    build_book(path6)
    sheet_static._ENSURE_CACHE.clear()
    calls = []
    xlsx_recalc.prepare_cached = make_prepare(calls=calls)
    sheet_static.ensure(cfg, path6, log=lambda s: None)
    # 就地固化之后这张表已经没有动态公式了，第二次直接空转、也不会重算
    sheet_static.ensure(cfg, path6, log=lambda s: None)
    chk("只重算一次", len(calls) == 1, calls)
    chk("第二次要求 force", calls and calls[0]["force"] is True, calls)

    xlsx_recalc.prepare_cached = real_prep
    print()
    if FAILED:
        print(f"❌ {len(FAILED)} 项没通过：" + "、".join(FAILED))
        return 1
    print("✅ 全部通过")
    return 0


if __name__ == "__main__":
    sys.exit(main())
