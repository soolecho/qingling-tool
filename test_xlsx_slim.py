"""xlsx_slim 的回归测试：值化、拆分、上限解析、超限自动瘦身。

不需要 Excel：全部用 openpyxl 造文件 + 直接读 ZIP 里的 XML 校验。
"""
import os
import re
import shutil
import sys
import tempfile
import zipfile

sys.path.insert(0, os.getcwd())

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.formatting.rule import CellIsRule

import xlsx_slim

TMP = tempfile.mkdtemp(prefix="slimtest_")
OK = FAIL = 0


def chk(name, cond, detail=""):
    global OK, FAIL
    if cond:
        OK += 1
        print(f"  OK   {name}")
    else:
        FAIL += 1
        print(f"  FAIL {name}  {detail}")


def make_xlsx(path, rows=300, cols=8):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "明细"
    for c in range(1, cols + 1):
        ws.cell(1, c, f"列{c}").font = Font(bold=True)
        ws.cell(1, c).fill = PatternFill("solid", fgColor="DDDDDD")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
    for r in range(2, rows + 2):
        for c in range(1, cols + 1):
            if c == cols:
                ws.cell(r, c, f"=IF(A{r}=\"\",\"\",A{r}*2)")
            else:
                ws.cell(r, c, f"值{r}-{c}")
    ws.conditional_formatting.add(
        f"A2:A{rows + 1}",
        CellIsRule(operator="equal", formula=['"值2-1"'],
                   fill=PatternFill("solid", fgColor="FFC7CE")))
    # 第二张表：汇总（拆分时不该被切）
    ws2 = wb.create_sheet("通报")
    ws2["A1"] = "通报标题"
    ws2["A2"] = "合计"
    wb.save(path)


def inject_cached_values(path):
    """openpyxl 只写公式不写结果，这里补上 <v>，模拟「Excel 算过一次」。"""
    with zipfile.ZipFile(path) as zf:
        items = [(i.filename, zf.read(i.filename)) for i in zf.infolist()]
    out = []
    for name, blob in items:
        if name == "xl/worksheets/sheet1.xml":
            xml = blob.decode("utf-8")
            def add_v(m):
                ref = m.group(1)
                return f'<c r="{ref}"{m.group(2)}><f>{m.group(3)}</f><v>42</v></c>'
            xml = re.sub(r'<c r="([A-Z]+\d+)"([^>]*)><f>(.*?)</f>\s*(?:<v\s*/>)?</c>',
                         add_v, xml, flags=re.S)
            blob = xml.encode("utf-8")
        out.append((name, blob))
    os.remove(path)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zo:
        for n, b in out:
            zo.writestr(n, b)


def sheet_xml(path, idx=1):
    with zipfile.ZipFile(path) as zf:
        return zf.read(f"xl/worksheets/sheet{idx}.xml").decode("utf-8")


src = os.path.join(TMP, "在途装机工单超时占比、延伸服务清理-20261029-134025.xlsx")
make_xlsx(src)
inject_cached_values(src)
print(f"造好的样本：{xlsx_slim.fmt_mb(os.path.getsize(src))}")

print("1) 服务端上限解析")
chk("从 501 文本里抠出字节数",
    xlsx_slim.limit_from_error(
        "HTTP 501：上传失败：MinIO API responded with message=Your proposed "
        "upload exceeds the maximum allowed object size of 10485760 bytes.") == 10485760,
    xlsx_slim.limit_from_error("x"))
chk("抠不出来返回 None", xlsx_slim.limit_from_error("呃") is None)

print("2) 值化：公式没了、值还在、样式/合并/条件格式都留着")
slim = xlsx_slim.strip_formulas(src, log=lambda *a: None)
x = sheet_xml(slim)
chk("没有 <f> 了", "<f>" not in x and "<f " not in x, x[:200])
chk("值还在", "<v>42</v>" in x, x[:300])
chk("样式 id 还在", bool(re.search(r'<c r="B2" s="\d+"', x)) or ' s="' in x)
chk("合并单元格还在", "<mergeCell" in x, x[-400:])
chk("条件格式还在", "<conditionalFormatting" in x, x[-400:])
chk("calcChain 已移除",
    "calcChain" not in zipfile.ZipFile(slim).namelist())
wb = openpyxl.load_workbook(slim)
chk("瘦身后 openpyxl 能正常打开", wb.sheetnames == ["明细", "通报"], wb.sheetnames)
chk("读得到算好的值", wb["明细"]["H2"].value == 42, wb["明细"]["H2"].value)
chk("合计表没被动", wb["通报"]["A2"].value == "合计", wb["通报"]["A2"].value)
wb.close()

print("3) 拆分：每份都有表头、行号从 2 开始、能打开")
parts = xlsx_slim.split_by_rows(slim, limit=300 * 1024, log=lambda *a: None)
chk("拆成了多份", len(parts) >= 2, parts)
total = 0
for i, p in enumerate(parts, 1):
    w = openpyxl.load_workbook(p)
    ws = w["明细"]
    rows = [r for r in ws.iter_rows(min_row=1, max_row=ws.max_row,
                                    values_only=True) if any(v is not None for v in r)]
    total += len(rows) - 1          # 减去表头
    chk(f"第{i}份文件名带部分号", "部分" in os.path.basename(p), p)
    chk(f"第{i}份表头还是「列1」", rows[0][0] == "列1", rows[0][:2])
    chk(f"第{i}份行号从 2 开始",
        ws.cell(2, 1).row == 2 and ws.max_row == len(rows),
        (ws.max_row, len(rows)))
    chk(f"第{i}份还带着通报表", w.sheetnames == ["明细", "通报"], w.sheetnames)
    w.close()
chk("所有份加起来行数没少", total == 300, total)

print("4) prepare_for_upload：只值化，不拆分")
one = xlsx_slim.prepare_for_upload(src, 100 * 1024 * 1024, log=lambda *a: None)
chk("没超上限时原样返回", one == [src], one)
try:
    xlsx_slim.prepare_for_upload(src, 12 * 1024, log=lambda *a: None)
    chk("值化后还超上限就抛 TooLargeError", False, "没抛异常")
except xlsx_slim.TooLargeError as e:
    chk("报错里说清值化后大小和上限",
        "仍超过" in str(e) and e.limit == 12 * 1024, (str(e), e.limit))
chk("超限时不留瘦身副本",
    not any(f.startswith("slim-") for f in os.listdir(TMP)), os.listdir(TMP))
many = xlsx_slim.prepare_for_upload(src, 12 * 1024, log=lambda *a: None,
                                    allow_split=True)
chk("显式 allow_split 时还能拆（备用口子）", len(many) >= 2, many)
chk("拆分后每份都在上限的 2 倍以内",
    all(os.path.getsize(p) < 24 * 1024 for p in many),
    [os.path.getsize(p) for p in many])

print("5) 清理只删瘦身/分卷，不删原件")
xlsx_slim.cleanup([slim] + parts, keep=(src,))
chk("原成品表还在", os.path.isfile(src))
chk("瘦身副本已删", not os.path.isfile(slim))
chk("分卷已删", not any(os.path.isfile(p) for p in parts))

print("6) 没有可用值时不硬值化（避免把表变成一片空白）")
raw = os.path.join(TMP, "没算过.xlsx")
make_xlsx(raw)
try:
    xlsx_slim.strip_formulas(raw, log=lambda *a: None)
    chk("应该拒绝值化", False, "没抛异常")
except xlsx_slim.SlimError as e:
    chk("拒绝了值化并说明原因", "还没算出值" in str(e), e)

print("7) 非 xlsx 超上限直接给出可操作提示")
big_txt = os.path.join(TMP, "big.csv")
with open(big_txt, "w", encoding="utf-8") as f:
    f.write("a,b\n" * 200)
try:
    xlsx_slim.prepare_for_upload(big_txt, 10, log=lambda *a: None)
    chk("应该报错", False, "没抛异常")
except xlsx_slim.SlimError as e:
    chk("提示里说清了原因", "不能自动瘦身" in str(e), e)

print("8) 发文件时只值化不拆分：超上限就跳过，不硬发")
import wxwork_push
api = wxwork_push.WechatApi("t" * 36, log=lambda *a: None,
                            max_upload_mb=0.012)      # 12 KB 上限
sent = []
logs = []
api.log = lambda m: logs.append(str(m))
api.upload = lambda p, name=None: (sent.append(("upload", name or os.path.basename(p))),
                        f"http://x/{os.path.basename(p)}")[1]
api.send_file = lambda g, u, n: sent.append(("send", n))
n = api.send_file_auto("群A", src)
chk("超上限时一条都不发", n == 0 and not sent, (n, sent))
chk("日志说明「跳过不发」", any("跳过不发" in m for m in logs), logs)
chk("日志里带值化后的大小", any("值化后" in m for m in logs), logs)
chk("原成品表没被删", os.path.isfile(src))
chk("没留下瘦身副本",
    not any(f.startswith("slim-") for f in os.listdir(TMP)), os.listdir(TMP))

api2 = wxwork_push.WechatApi("t" * 36, log=lambda *a: None, max_upload_mb=50)
sent2 = []
api2.upload = lambda p, name=None: (sent2.append(("upload", name or os.path.basename(p))),
                         f"http://x/{os.path.basename(p)}")[1]
api2.send_file = lambda g, u, n: sent2.append(("send", n))
chk("没超上限时原样发 1 份", api2.send_file_auto("群A", src) == 1, sent2)
chk("发的就是原文件（文件名无「部分」）",
    sent2 and sent2[-1][1] == os.path.basename(src), sent2)

shutil.rmtree(TMP, ignore_errors=True)
print(f"\n通过 {OK} 项，失败 {FAIL} 项")
sys.exit(1 if FAIL else 0)
