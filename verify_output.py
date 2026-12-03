# -*- coding: utf-8 -*-
"""验证 XML 引擎生成的通报表：部件保全、数据正确、公式填充。"""
import glob
import os
import re
import zipfile

import openpyxl
import pandas as pd

ORIG = (r"C:\Users\Administrator\Desktop\15-zhuangJiQingLingTongBao\download"
        r"\在途装机工单超时占比、延伸服务清理1025(3).xlsx")
# 自动取 download 里最新的成品（按修改时间），不用每次手改路径
_cands = sorted(glob.glob(
    r"C:\Users\Administrator\Desktop\15-zhuangJiQingLingTongBao\download"
    r"\在途装机工单超时占比、延伸服务清理1025(3)-已更新-*.xlsx"),
    key=os.path.getmtime)
OUT = _cands[-1] if _cands else ""
print("验证目标:", os.path.basename(OUT))

# 源 CSV：没有就从 download 里最新的加密包解出来（用完不删，下次复用）
CSV = (r"C:\Users\Administrator\WorkBuddy\2026-10-26-10-46-37\qingling-tool"
       r"\extracted_test\20261026023509939家客工单导出202610260235099396615"
       r".155260721526.csv")
if not os.path.exists(CSV):
    from zip_extractor import extract_zip, pick_table_file
    _zips = sorted(glob.glob(
        r"C:\Users\Administrator\Desktop\15-zhuangJiQingLingTongBao"
        r"\download\*.zip"), key=os.path.getmtime)
    if not _zips:
        raise SystemExit("找不到源压缩包，无法比对")
    _out = os.path.join(os.path.dirname(os.path.dirname(CSV)), "extracted_test")
    # 源压缩包口令不进仓库：跑之前设环境变量 ZIP_PASSWORD
    _pwd = os.environ.get("ZIP_PASSWORD", "")
    if not _pwd:
        raise SystemExit("请先设置环境变量 ZIP_PASSWORD（源压缩包解压口令）")
    files = extract_zip(_zips[-1], password=_pwd, out_dir=_out,
                        log=lambda *a: None)
    CSV = pick_table_file(files, log=lambda *a: None)
    print("源数据:", os.path.basename(CSV))

ok, fail = 0, 0


def check(name, cond, detail=""):
    global ok, fail
    if cond:
        ok += 1
        print(f"  ✓ {name}" + (f" — {detail}" if detail else ""))
    else:
        fail += 1
        print(f"  ✗ {name}" + (f" — {detail}" if detail else ""))


print("=== 1. zip 部件保全 ===")
za, zb = zipfile.ZipFile(ORIG), zipfile.ZipFile(OUT)
sa, sb = set(za.namelist()), set(zb.namelist())
missing = sa - sb
check("无部件丢失", not [m for m in missing if not m.endswith("/")], f"丢失: {sorted(missing)}" if missing else "")
for part in ("xl/media/image2.png", "xl/cellimages.xml",
             "xl/_rels/cellimages.xml.rels", "xl/metadata.xml",
             "xl/drawings/drawing1.xml", "xl/media/image1.png"):
    check(f"保留 {part}", part in sb)
same_bytes = sum(1 for n in sa & sb if za.read(n) == zb.read(n))
print(f"  · 字节级相同的部件: {same_bytes}/{len(sa & sb)}")
check("仅目标sheet与workbook.xml被替换",
      {n for n in sa & sb if za.read(n) != zb.read(n)} <=
      {"xl/worksheets/sheet4.xml", "xl/workbook.xml"})

print("=== 2. XML 合法性 ===")
from xml.dom.minidom import parseString
for part in ("xl/worksheets/sheet4.xml", "xl/workbook.xml"):
    try:
        parseString(zb.read(part))
        check(f"{part} 格式良好", True)
    except Exception as e:
        check(f"{part} 格式良好", False, str(e))
wbxml = zb.read("xl/workbook.xml").decode()
check("calcPr 含 fullCalcOnLoad", 'fullCalcOnLoad="1"' in wbxml)

print("=== 3. openpyxl 读取 ===")
wb = openpyxl.load_workbook(OUT, read_only=True)
check("10 个 sheet 都在", len(wb.sheetnames) == 10, str(wb.sheetnames))
ws = wb["全量工单"]
check("维度到 DF10919", ws.calculate_dimension() == "A1:DF10919",
      ws.calculate_dimension())

rows = list(ws.iter_rows(min_row=1, max_row=3, min_col=1, max_col=110,
                         values_only=True))
hdr, r2 = rows[0], rows[1]
csv = pd.read_csv(CSV, encoding="gbk", dtype=str, keep_default_na=False)
# 注意：不能用 pandas 默认 NA 规则——导出系统用字面 "null"/"None" 作空值标记，
# 模板旧数据里也保留字面 'null'，流水线应原样写入；只有真空字段才映射空单元格。
check("表头 M1:DF1 与 CSV 一致",
      [str(x) for x in hdr[12:]] == list(csv.columns))
check("M2 工单编号与 CSV 首行一致", r2[12] == csv.iloc[0, 0],
      f"{r2[12]} vs {csv.iloc[0, 0]}")
check("AE2 是 datetime（业务受理时间）",
      hasattr(r2[30], "year") and r2[30].year == 2018,
      str(r2[30]))
check("AJ2 是 datetime 或 '-' 占位（首约安装时间）",
      hasattr(r2[35], "year") or r2[35] == "-", str(r2[35]))
check("BI2 是 int（小区ID）", isinstance(r2[60], int), str(r2[60]))
check("AC2 是 int（宽带账号）", isinstance(r2[28], int), str(r2[28]))
check("T2 是 int（智能组网业务）", isinstance(r2[19], int), str(r2[19]))

# 末行数据
last = list(ws.iter_rows(min_row=10919, max_row=10919, min_col=1, max_col=110,
                         values_only=True))[0]
check("末行 M10919 与 CSV 末行一致",
      last[12] == csv.iloc[-1, 0], f"{last[12]} vs {csv.iloc[-1, 0]}")

# 公式列
f_rows = list(ws.iter_rows(min_row=2, max_row=2, min_col=1, max_col=12,
                           values_only=True))[0]
check("A2 公式存在", str(f_rows[0]).startswith("=IF(COUNTIFS(N2"))
check("J2 公式存在", str(f_rows[9]).startswith("=TODAY()-AE2"))
f_last = list(ws.iter_rows(min_row=10919, max_row=10919, min_col=1, max_col=12,
                           values_only=True))[0]
check("A10919 公式翻译到本行",
      "N10919" in str(f_last[0]) and "N2," not in str(f_last[0]),
      str(f_last[0])[:60])
check("J10919 公式翻译到本行", "AE10919" in str(f_last[9]),
      str(f_last[9]))
check("F10919 公式翻译到本行", "AJ10919" in str(f_last[5]),
      str(f_last[5])[:60])
f_1000 = list(ws.iter_rows(min_row=1000, max_row=1000, min_col=1, max_col=12,
                           values_only=True))[0]
check("A1000 公式翻译到本行", "N1000" in str(f_1000[0]))
wb.close()

print("=== 4. 与 CSV 全量比对（抽 500 行 x 98 列） ===")
import random
random.seed(42)
sample = sorted(random.sample(range(len(csv)), 500))
csv_vals = csv.iloc[sample].values.tolist()   # 预取，避免逐格 .iloc
pos_of = {i + 2: k for k, i in enumerate(sample)}  # Excel行号 -> 抽样序号
mismatch = 0
checked = 0
wb2 = openpyxl.load_workbook(OUT, read_only=True)
ws2 = wb2["全量工单"]
for row in ws2.iter_rows(min_row=2, max_row=10919, min_col=13, max_col=110):
    r = row[0].row
    k = pos_of.get(r)
    if k is None:
        continue
    src_row = csv_vals[k]
    for c in range(98):
        v = row[c].value
        s = src_row[c]
        # '-' 是导出系统的占位符，应原样保留为 '-'；只有真空字段才映射空单元格
        if s is None or (isinstance(s, float)) or s == "":
            exp = None
        else:
            exp = s
        if v is None and exp is None:
            continue
        checked += 1
        sv = "" if v is None else str(v)
        if sv != str(exp):
            try:
                if float(sv) == float(exp):
                    continue
            except (ValueError, TypeError):
                pass
            if v is not None and hasattr(v, "strftime"):
                try:
                    if pd.Timestamp(v) == pd.Timestamp(exp):
                        continue
                except Exception:
                    pass
            mismatch += 1
            if mismatch <= 8:
                print(f"    行{r} 列{csv.columns[c]}: "
                      f"Excel={sv[:30]!r} CSV={str(exp)[:30]!r}")
wb2.close()
check(f"抽样 {checked} 个单元格全部一致", mismatch == 0, f"不一致 {mismatch}")

print("=== 5. 其他 sheet 未被动过 ===")
wb3 = openpyxl.load_workbook(OUT, read_only=True)
for name in ("通报", "维护站", "比对", "受理"):
    ws3 = wb3[name]
    check(f"{name} 可读", ws3.calculate_dimension() is not None,
          ws3.calculate_dimension())
wb3.close()

print(f"\n结果: {ok} 通过, {fail} 失败")
raise SystemExit(1 if fail else 0)
