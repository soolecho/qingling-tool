# -*- coding: utf-8 -*-
"""
公式缓存值（recalc）回归。

背景：XML 引擎直写时只写 `<f>公式</f>`、不写 `<v>结果</v>`，Excel 打开能自己算，
但 openpyxl 用 data_only=True 读一律是 None → 上传明道云整列空白。

验证点：
1. 没公式的文件 → count_formula_no_cache = 0（不用重算）；
2. openpyxl 写出来的公式文件（无缓存）→ count > 0；
3. 手工补上 <v> 后 → count 归 0；
4. 缓存齐全时 ensure_cached_values 立刻返回 True，**不启动 Excel**；
5. 重算失败/重算后仍有缺失 → ensure 返回 False + 说明（不抛异常）；
6. read_detail_rows 用 data_only=True：有缓存值的公式列能读到结果，
   没缓存的公式列不会把整行误判成空行（其余列照读）；
7. 混合场景：同一行里既有公式列又有普通列，普通列不受影响。

跑法： python test_recalc.py
"""
import os
import re
import shutil
import sys
import tempfile
import zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import openpyxl

import mingdao_push
import xlsx_recalc

_ok = _fail = 0


def check(name, cond, detail=""):
    global _ok, _fail
    if cond:
        _ok += 1
        print(f"  [OK]   {name}")
    else:
        _fail += 1
        print(f"  [FAIL] {name}" + (f"\n         {detail}" if detail else ""))


TMP = tempfile.mkdtemp(prefix="recalc_test_")


def make_xlsx(name, rows, formulas=None):
    """rows: [(A值, B值, ...)]；formulas: {"A2": "=1+1"} 这类。"""
    path = os.path.join(TMP, name)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "数据"
    for r, row in enumerate(rows, 1):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    for coord, f in (formulas or {}).items():
        ws[coord] = f
    wb.save(path)
    wb.close()
    return path


def inject_cache(path, sheet_index=1, mapping=None):
    """把 <v>结果</v> 塞到指定单元格的 <f> 后面，模拟 Excel 保存过的文件。

    mapping: {"A2": ("2", None)}   value, type(None 表示数字)
    """
    mapping = mapping or {}
    part = f"xl/worksheets/sheet{sheet_index}.xml"
    with zipfile.ZipFile(path) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    out = os.path.join(TMP, "_tmp_" + os.path.basename(path))
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for info, data in items:
            if info.filename == part:
                xml = data.decode("utf-8")
                for ref, (val, typ) in mapping.items():
                    t_attr = f' t="{typ}"' if typ else ""
                    # openpyxl 写的是 <f>..</f><v />（空占位），要先吃掉再补真值
                    pat = re.compile(
                        rf'(<c r="{ref}"[^>]*>)(<f[^>]*>.*?</f>)'
                        rf'(?:<v\s*/>)?(</c>)', re.S)
                    xml = pat.sub(
                        lambda m: f'{m.group(1)}{m.group(2)}'
                                  f'<v{t_attr}>{val}</v>{m.group(3)}', xml)
                data = xml.encode("utf-8")
            z.writestr(info, data)
    shutil.move(out, path)
    return path


print("1) 没公式的文件：不用重算")
plain = make_xlsx("plain.xlsx", [["日期", "区县"], ["2026-10-01", "东区"]])
check("count = 0", xlsx_recalc.count_formula_no_cache(plain) == 0,
      xlsx_recalc.count_formula_no_cache(plain))

print("2) openpyxl 写的公式文件：公式没有缓存值")
fpath = make_xlsx("withf.xlsx",
                  [["日期", "结果"], ["2026-10-01", None],
                   ["2026-10-02", None]],
                  formulas={"B2": "=1+1", "B3": "=2+2"})
n2 = xlsx_recalc.count_formula_no_cache(fpath)
check("count = 2（两个公式都没值）", n2 == 2, n2)

print("3) 手工补上 <v> 后：count 归 0")
inject_cache(fpath, mapping={"B2": ("2", None), "B3": ("4", None)})
n3 = xlsx_recalc.count_formula_no_cache(fpath)
check("count = 0", n3 == 0, n3)

print("4) 缓存齐全时 ensure 直接放行，不启动 Excel")
launched = {"n": 0}
_orig_recalc = xlsx_recalc._recalc_with_excel


def fake_recalc(path, log=print, timeout=600):
    launched["n"] += 1
    return True, "fake"


xlsx_recalc._recalc_with_excel = fake_recalc
ok, msg = xlsx_recalc.ensure_cached_values(fpath, log=lambda *_: None)
check("ok = True", ok is True, f"{ok} {msg}")
check("没有调用重算", launched["n"] == 0, launched["n"])

print("5) 有缺失 + 重算失败 → 返回 False 且不抛异常")
no_cache = make_xlsx("nocache.xlsx", [["日期", "结果"], ["2026-10-01", None]],
                     formulas={"B2": "=1+1"})
xlsx_recalc._recalc_with_excel = lambda p, log=print, timeout=600: (
    False, "模拟：没装 Excel")
ok, msg = xlsx_recalc.ensure_cached_values(no_cache, log=lambda *_: None)
check("ok = False", ok is False, ok)
check("说明了原因", "模拟" in msg, msg)

print("6) 少量残留（易失函数/空结果）→ 仍算成功，写回并提示")
xlsx_recalc._recalc_with_excel = lambda p, log=print, timeout=600: (
    True, "假装成功")
logs = []
ok, msg = xlsx_recalc.ensure_cached_values(no_cache, log=logs.append)
check("ok = True（个别残留不阻断上传）", ok is True, ok)
check("提示了残留数量", any("没算出值" in s for s in logs), logs[-2:])

print("6b) 大面积没算上（60 个公式全无值）→ 判失败，不静默通过")
big = make_xlsx("big.xlsx",
                [["列", "结果"]] + [[i, None] for i in range(2, 62)],
                formulas={f"B{i}": f"=A{i}*2" for i in range(2, 62)})
ok, msg = xlsx_recalc.ensure_cached_values(big, log=lambda *_: None)
check("ok = False", ok is False, ok)
check("说明只补上了一部分", "只补上了一部分" in msg, msg)

print("7) read_detail_rows 读缓存值：公式列的「结果」能读到")
mixin = make_xlsx("mix.xlsx",
                  [["区县", "工单量", "结果", "备注"],
                   ["东区", 3, None, "正常"],
                   ["西区", 5, None, None]],
                  formulas={"C2": "=B2*2", "C3": "=B3*2"})
inject_cache(mixin, mapping={"C2": ("6", None), "C3": ("10", None)})
recs = mingdao_push.read_detail_rows(
    mixin, "数据", 2, ["区县", "工单量", "结果", "备注"], log=lambda *_: None)
check("读到 2 行", len(recs) == 2, len(recs))
check("公式列 C2 结果 = 6", recs[0].get("结果") == 6, recs[0])
check("公式列 C3 结果 = 10", recs[1].get("结果") == 10, recs[1])
check("普通列不受影响", recs[0].get("区县") == "东区", recs[0])

print("8) 公式没缓存时：不把整行判空，其他列照读")
recs2 = mingdao_push.read_detail_rows(
    no_cache, "数据", 2, ["日期", "结果"], log=lambda *_: None)
check("仍读到 1 行（没被当成空行）", len(recs2) == 1, len(recs2))
check("普通列有值", recs2[0].get("日期") == "2026-10-01", recs2[0])
check("公式列缺失（None 或没这个键）",
      recs2[0].get("结果") is None, recs2[0])

print("9) 共享公式（Excel 保存后常见）也要认对，不能被误判成没值")
shared = make_xlsx("shared.xlsx", [["h1", "h2"]])
_custom = (
    '<row r="1"><c r="A1" t="inlineStr"><is><t>h1</t></is></c></row>'
    # ① 普通公式 + 真值 → 有缓存
    '<row r="2"><c r="A2"><f>1+1</f><v>2</v></c></row>'
    # ② 共享公式主体 + 真值 → 有缓存
    '<row r="3"><c r="A3"><f t="shared" ref="A3:A4" si="0">A2*2</f>'
    '<v>4</v></c></row>'
    # ③ 共享公式跟随行（自闭合 <f/>）+ 真值 → 有缓存
    '<row r="4"><c r="A4"><f t="shared" si="0"/><v>6</v></c></row>'
    # ④ openpyxl 的空占位 <v /> → 不算有缓存
    '<row r="5"><c r="A5"><f>9+9</f><v /></c></row>'
    # ⑤ 完全没 <v> → 不算有缓存
    '<row r="6"><c r="A6"><f>8+8</f></c></row>'
)


def set_sheet_xml(path, inner):
    part = "xl/worksheets/sheet1.xml"
    with zipfile.ZipFile(path) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    out = os.path.join(TMP, "_xml_" + os.path.basename(path))
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for info, data in items:
            if info.filename == part:
                xml = data.decode("utf-8")
                i = xml.index("<sheetData>") + len("<sheetData>")
                j = xml.index("</sheetData>")
                xml = xml[:i] + inner + xml[j:]
                data = xml.encode("utf-8")
            z.writestr(info, data)
    shutil.move(out, path)


set_sheet_xml(shared, _custom)
n9 = xlsx_recalc.count_formula_no_cache(shared)
check("5 个公式里只有 2 个没值（④⑤）", n9 == 2, n9)

xlsx_recalc._recalc_with_excel = _orig_recalc
shutil.rmtree(TMP, ignore_errors=True)

print(f"\n{'=' * 46}\n通过 {_ok} 项，失败 {_fail} 项\n{'=' * 46}")
sys.exit(0 if _fail == 0 else 1)
