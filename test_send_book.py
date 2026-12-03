# -*- coding: utf-8 -*-
"""发送用「精选表」测试：只留几张 sheet + 值化。

需求原话：
  「选择某几个 sheet，生成一个新表用于微信发送」「设置开关可以选择发送原表，
   也可以发送这个选择 sheet 的表」「生成的表格肯定是要值化的，否则里面带公式
   的话就没有数据了」

跑法：python test_send_book.py
"""
import os
import re
import shutil
import sys
import tempfile
import zipfile

sys.path.insert(0, os.getcwd())

import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Font, PatternFill

import send_book

FAILED = []
TMP = tempfile.mkdtemp(prefix="qlsb_")


def chk(name, cond, extra=""):
    print(("  [OK]   " if cond else "  [FAIL] ") + name
          + ("" if cond else f"   << {extra}"))
    if not cond:
        FAILED.append(name)


def _give_cached_values(path, values):
    """给公式单元格补上计算结果（模拟「Excel 重算过」）。values: {单元格: 值}

    注意：openpyxl 3.1 写公式格时会自带一个空的 ``<v />``，所以这里要把它
    一并吃掉再写值 —— 否则正则匹配不上，测试就变成「依赖本机装了 WPS 能重算」
    才能过（CPU 一忙就红）。
    """
    items = []
    with zipfile.ZipFile(path) as zf:
        items = [(i.filename, zf.read(i.filename)) for i in zf.infolist()]
    out = []
    for name, blob in items:
        if re.match(r"xl/worksheets/sheet\d+\.xml$", name):
            xml = blob.decode("utf-8")
            for cell, val in values.items():
                xml = re.sub(
                    r'(<c r="%s"[^>]*>)(<f[^>]*>.*?</f>)(?:<v\b[^>]*/>|<v>.*?</v>)?(</c>)'
                    % cell,
                    r"\g<1>\g<2><v>%s</v></c>" % val, xml, count=1)
            blob = xml.encode("utf-8")
        out.append((name, blob))
    tmp = path + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
        for n, b in out:
            zo.writestr(n, b)
    os.replace(tmp, path)


def make_book(path, sheets=("全量工单", "超时台账", "通报"), with_values=True):
    """造一份像成品表的 xlsx：多 sheet + 公式 + 样式 + 合并 + 条件格式。"""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for i, name in enumerate(sheets):
        ws = wb.create_sheet(name)
        ws["A1"] = "工单号"
        ws["B1"] = "数量"
        ws["C1"] = "合计"
        ws["A1"].font = Font(bold=True, size=14)
        ws["A1"].fill = PatternFill("solid", fgColor="FFFF00")
        for r in range(2, 6):
            ws[f"A{r}"] = f"A{i}{r}"
            ws[f"B{r}"] = r
            # 公式：值化前是 =B{r}+1，值化后应该是数字
            ws[f"C{r}"] = f"=B{r}+1"
        ws.merge_cells("D1:E1")
        ws["D1"] = "备注"
        ws.conditional_formatting.add(
            "B2:B5", CellIsRule(operator="greaterThan", formula=["3"],
                                fill=PatternFill("solid", fgColor="FF0000")))
        ws.column_dimensions["A"].width = 20
    wb.save(path)
    if with_values:
        vals = {}
        for r in range(2, 6):
            vals[f"C{r}"] = str(r + 1)
        _give_cached_values(path, vals)
    return path


def names_of(path):
    return openpyxl.load_workbook(path).sheetnames


# ---------------------------------------------------------------- 1) 基本
print("1) 只留 2 张 sheet，其余整张去掉")
src = make_book(os.path.join(TMP, "装机清零通报-1029.xlsx"))
before = names_of(src)
chk("原表有 3 张", len(before) == 3, before)

dst = send_book.build(src, ["全量工单", "通报"], log=lambda *a: None)
chk("生成出来了", os.path.isfile(dst), dst)
chk("文件名带「_发送版」",
    os.path.basename(dst) == "装机清零通报-1029_发送版.xlsx", os.path.basename(dst))
chk("只剩 2 张", names_of(dst) == ["全量工单", "通报"], names_of(dst))

print("2) 原表一个字都没动")
chk("原表还是 3 张", names_of(src) == before, names_of(src))
wb_o = openpyxl.load_workbook(src)
chk("原表的公式还在", wb_o["全量工单"]["C2"].value == "=B2+1",
    wb_o["全量工单"]["C2"].value)

print("3) 值化：公式变成算好的结果")
wb = openpyxl.load_workbook(dst)
ws = wb["全量工单"]
chk("C2 不再是公式串", not str(ws["C2"].value).startswith("="), ws["C2"].value)
chk("C2 是算好的值 3", ws["C2"].value == 3, ws["C2"].value)
chk("C5 是 6", ws["C5"].value == 6, ws["C5"].value)
chk("A 列文本没被动", ws["A2"].value == "A02", ws["A2"].value)

print("4) 样式 / 合并 / 条件格式 / 列宽都还在")
chk("字体加粗还在", ws["A1"].font.bold is True, ws["A1"].font.bold)
chk("黄底还在", ws["A1"].fill.fgColor.rgb.endswith("FFFF00"),
    ws["A1"].fill.fgColor.rgb)
chk("合并单元格还在", "D1:E1" in [str(r) for r in ws.merged_cells.ranges],
    [str(r) for r in ws.merged_cells.ranges])
chk("条件格式还在", len(list(ws.conditional_formatting)) >= 1,
    list(ws.conditional_formatting))
chk("列宽还在", ws.column_dimensions["A"].width == 20,
    ws.column_dimensions["A"].width)

print("5) 顺序按原表来（不按勾选顺序）")
dst2 = send_book.build(src, ["通报", "全量工单"], log=lambda *a: None)
chk("还是 全量工单 在前", names_of(dst2) == ["全量工单", "通报"], names_of(dst2))

print("6) 全选也没问题（这是「值化成一份干净的表」）")
dst3 = send_book.build(src, list(before), log=lambda *a: None)
chk("3 张都在", names_of(dst3) == before, names_of(dst3))
chk("也值化了",
    not str(openpyxl.load_workbook(dst3)["通报"]["C2"].value).startswith("="))

print("7) sheet 名打错：报清楚，别默默少发")
try:
    send_book.build(src, ["全量工单", "不存在的表"], log=lambda *a: None)
    chk("应该报错", False)
except send_book.SendBookError as e:
    msg = str(e)
    chk("说了哪个名字找不到", "不存在的表" in msg, msg)
    chk("列出现有的 sheet", "超时台账" in msg, msg)

print("8) 一张都没勾：报错（上层会退回发原表并记日志）")
try:
    send_book.build(src, [], log=lambda *a: None)
    chk("应该报错", False)
except send_book.SendBookError as e:
    chk("报错说没选 sheet", "没有选择" in str(e), str(e))

print("9) 公式没重算过 → 拒绝值化（否则发出去是一片空白）")
raw = make_book(os.path.join(TMP, "没算过的表.xlsx"), with_values=False)
try:
    send_book.build(raw, ["全量工单"], log=lambda *a: None, cached=raw)
    chk("应该报错", False)
except send_book.SendBookError as e:
    chk("说了要先重算", "还没算出值" in str(e), str(e))

print("10) list_sheets 读得到 sheet 名")
chk("读出 3 张", send_book.list_sheets(src) == before, send_book.list_sheets(src))
chk("坏文件返回空", send_book.list_sheets(os.path.join(TMP, "没有这个.xlsx")) == [])


# ---------------------------------------------------------------- 11) prepare
print("11) prepare：开关为「原表」时原样透传")
p, tmps = send_book.prepare(src, {"mode": "original", "sheets": ["全量工单"]},
                            log=lambda *a: None)
chk("路径就是原表", p == str(src), p)
chk("没有临时文件要清理", tmps == [], tmps)

print("12) prepare：选了精选表但没勾 sheet → 仍然发原表（不炸）")
logs = []
p, tmps = send_book.prepare(src, {"mode": "picked", "sheets": []},
                            log=lambda m: logs.append(m))
chk("还是原表", p == str(src), p)
chk("日志提示了", any("一张 sheet 都没挑" in x for x in logs), logs)

print("13) prepare：picked + 勾了 sheet → 生成发送版")
logs = []
p, tmps = send_book.prepare(src, {"mode": "picked",
                                  "sheets": ["全量工单"]},
                            log=lambda m: logs.append(m))
chk("换成了发送版", os.path.basename(p) == "装机清零通报-1029_发送版.xlsx", p)
chk("算作临时文件（发完要删）", tmps == [p], tmps)
chk("日志说了保留哪几张", any("全量工单" in x for x in logs), logs)
chk("日志说了值化", any("值化" in x for x in logs), logs)

print("14) cleanup 删掉发送版，原表还在")
send_book.cleanup(tmps)
chk("发送版删了", not os.path.exists(p), p)
chk("原表还在", os.path.isfile(src))

print("15) sending 上下文：块内拿到发送版，块退出自动删")
with send_book.sending(src, {"mode": "picked", "sheets": ["通报"]},
                       log=lambda *a: None) as sp:
    chk("块内是发送版", os.path.basename(sp) == "装机清零通报-1029_发送版.xlsx", sp)
    chk("块内文件存在", os.path.isfile(sp))
    chk("只剩通报", names_of(sp) == ["通报"], names_of(sp))
chk("块退出后自动删掉", not os.path.exists(sp), sp)

print("16) sending：异常也要清理干净")
try:
    with send_book.sending(src, {"mode": "picked", "sheets": ["全量工单"]},
                           log=lambda *a: None) as sp2:
        raise RuntimeError("发送失败")
except RuntimeError:
    pass
chk("异常后也没留文件", not os.path.exists(sp2), sp2)

print("17) 自定义后缀")
p3 = send_book.build(src, ["通报"], log=lambda *a: None, suffix="_精简")
chk("文件名用自定义后缀", os.path.basename(p3) == "装机清零通报-1029_精简.xlsx",
    os.path.basename(p3))
os.remove(p3)


# ---------------------------------------------------------------- 18) 微信发送
print("18) 微信群发送：开了精选表，实际上传的就是发送版")
import wxwork_push

SENT = []


class FakeApi:
    def __init__(self, *a, **k):
        pass

    def upload(self, p, name=None):
        SENT.append(("upload", os.path.basename(p)))
        return "http://x/" + (name or os.path.basename(p))

    def send_file(self, g, u, n):
        SENT.append(("send", n))

    def send_text(self, g, t):
        SENT.append(("text", t))

    def send_image(self, g, u):
        SENT.append(("image", u))

    def send_file_auto(self, g, p, as_name=None):
        if not os.path.isfile(p):
            raise AssertionError(f"要发的文件不存在：{p}")
        SENT.append(("upload", os.path.basename(p)))
        SENT.append(("send", as_name or os.path.basename(p)))
        return 1


_old_api = wxwork_push.WechatApi
_old_tok = wxwork_push.read_token
wxwork_push.WechatApi = FakeApi
wxwork_push.read_token = lambda md, w, log=print: "t" * 36
_w = {"enabled": True, "groups": "装机群", "token_mode": "manual",
      "token_text": "x", "group_interval_ms": 0,
      "items": [{"type": "file", "enabled": True, "content": ""}]}
_info = {"output": str(src)}
try:
    SENT.clear()
    wxwork_push.send_all(_w, {}, _info, log=lambda *a: None,
                         book_cfg={"mode": "picked", "sheets": ["通报"]})
    sent_name = [s[1] for s in SENT if s[0] == "send"]
    chk("发出去的是发送版",
        sent_name == ["装机清零通报-1029_发送版.xlsx"], sent_name)
    chk("发完把发送版删了",
        not os.path.exists(os.path.join(TMP, "装机清零通报-1029_发送版.xlsx")),
        os.listdir(TMP))

    SENT.clear()
    wxwork_push.send_all(_w, {}, _info, log=lambda *a: None)   # 不传 book_cfg
    sent_name = [s[1] for s in SENT if s[0] == "send"]
    chk("不传配置时发原表（老行为不变）",
        sent_name == ["装机清零通报-1029.xlsx"], sent_name)

    SENT.clear()
    wxwork_push.send_all(_w, {}, _info, log=lambda *a: None,
                         book_cfg={"mode": "original",
                                   "sheets": ["通报"]})
    sent_name = [s[1] for s in SENT if s[0] == "send"]
    chk("开关是「原表」时也发原表",
        sent_name == ["装机清零通报-1029.xlsx"], sent_name)

    print("19) 发送清单里写了别的文件 → 不替换成发送版")
    other = os.path.join(TMP, "另一个附件.txt")
    open(other, "w").write("x")
    _w2 = dict(_w)
    _w2["items"] = [{"type": "file", "enabled": True, "content": other}]
    SENT.clear()
    wxwork_push.send_all(_w2, {}, _info, log=lambda *a: None,
                         book_cfg={"mode": "picked", "sheets": ["通报"]})
    sent_name = [s[1] for s in SENT if s[0] == "send"]
    chk("发的是用户指定的那个", sent_name == ["另一个附件.txt"], sent_name)
finally:
    wxwork_push.WechatApi = _old_api
    wxwork_push.read_token = _old_tok

shutil.rmtree(TMP, ignore_errors=True)
print(f"\n{'全部通过' if not FAILED else '失败: ' + '、'.join(FAILED)}")
sys.exit(1 if FAILED else 0)
