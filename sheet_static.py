# -*- coding: utf-8 -*-
"""动态数组表「静态化」：把 LET / FILTER 算出来的结果固化成一张普通表。

为什么需要
----------
模板里有几张表是「一个格子写 LET+FILTER，结果溢出成一大片」：

    A3 = LET(源数据, 全量工单!A2:DF45580,
             过滤结果, FILTER(源数据, ...),
             SORT(CHOOSECOLS(过滤结果, 24,5,6,...)))

这种表有三个麻烦：

  1. **文件里只有左上角一个格子的值**，其余溢出格在 XML 里是空的 ——
     openpyxl / 读表工具都只能读到一格，上传明道云就是「0 行」；
  2. 算不算得出来取决于**打开它的那台机器**（WPS 版本、Excel 有没有
     动态数组）。同一份文件，内网 WPS 能算，别的机器就是 #VALUE!；
  3. 上传要的三件事（按关键字段更新/跳过、整表重写、删掉多余行）
     都要求「读到的行 = 表里真实的行」，动态数组表读不全就会误删。

所以上传前先把它变成一张**普通的、只有值的表**（`<表名>_静态`），
之后比对、上传、删多余行全都对着这张静态表做 —— 上传逻辑一行都不用改。

怎么静态化（不动样式）
----------------------
不重新画表格，直接在 xlsx 里复制一份这个 sheet 的部件（zip 层手术）：

  · 表头那几行原样搬过去（字体/底色/合并全保留）；
  · 数据区用「算好的值」重写 <sheetData>；
  · 列宽、合并、条件格式、数字格式整块保留（样式 id 是工作簿级的，
    新 sheet 直接引用同一套，不用复制样式）。

好处：2 秒级完成（不用 openpyxl 读写 9MB 工作簿），样式一点不走样。
"""

import datetime
import os
import re
import shutil
import tempfile
import zipfile
from xml.sax.saxutils import escape

# 这些值出现 = 公式根本没算出来（不是「算出来是空」）
_ERRORS = ("#VALUE!", "#NAME?", "#REF!", "#SPILL!", "#CALC!", "#N/A",
           "#DIV/0!", "#NUM!", "#NULL!")

_MODE_OFF = "off"
_MODE_AUTO = "auto"          # 自动识别：目标 sheet 有动态数组公式才转
_MODE_MANUAL = "manual"      # 手动指定：不管有没有公式，都复制一份静态

_ROW_RE = re.compile(r"<row\b[^>]*?(?:/>|>.*?</row>)", re.S)
_CELL_RE = re.compile(r"<c\b[^>]*?(?:/>|>.*?</c>)", re.S)
_F_RE = re.compile(r"<f\b[^>]*?(?:/>|>.*?</f>)", re.S)
_ATTR_RE = re.compile(r'\b(\w+)="([^"]*)"')
_SHEET_TAG = re.compile(r"<sheet\b[^>]*/>", re.S)
_REL_TAG = re.compile(r"<Relationship\b[^>]*/>", re.S)


# ---------------------------------------------------------------- 配置
def _truthy(v, default=True):
    if v is None:
        return default
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return v != 0
    return str(v).strip().lower() in ("1", "true", "yes", "on", "y", "t")


def static_cfg(up):
    """取某个上传目标的「静态化」设置，缺省一律按自动识别。"""
    st = up.get("static")
    if not isinstance(st, dict):
        st = {}
    mode = str(st.get("mode") or _MODE_AUTO).strip().lower()
    if mode not in (_MODE_OFF, _MODE_AUTO, _MODE_MANUAL):
        mode = _MODE_AUTO
    return {
        "mode": mode,
        # manual 时静态化哪张表；空 = 就用目标那张
        "source": str(st.get("source") or "").strip(),
        # 静态表名；空 = "<源表>_静态"
        "name": str(st.get("name") or "").strip(),
        # 保留原动态表（False = 转完把原表删掉，成品文件里只留静态表）
        "keep": _truthy(st.get("keep"), True),
    }


def default_static():
    return {"mode": _MODE_AUTO, "source": "", "name": "", "keep": True}


def plan(cfg, log=None):
    """列出「本次要静态化哪几张表」。

    :return: [{sheet, name, keep, targets: [目标名, ...]}]（按源表去重）
    """
    try:
        import stages as stages_mod
    except Exception:
        return []
    out = {}
    for i, up in enumerate(stages_mod.normalize_uploads(cfg) or []):
        if not up.get("enabled", True):
            continue
        st = static_cfg(up)
        if st["mode"] == _MODE_OFF:
            continue
        # 汇总上传读的是几个单元格（通报!A1 这种），跟动态数组没关系；
        # 只有用户明确「指定表」时才给他转
        md = up.get("mingdao") if isinstance(up.get("mingdao"), dict) else {}
        if str(md.get("mode") or "summary").lower() != "detail" \
                and st["mode"] != _MODE_MANUAL:
            continue
        sheet = st["source"] or str(up.get("sheet") or "").strip()
        if not sheet:
            continue
        name = st["name"] or f"{sheet}_静态"
        item = out.get(sheet)
        if item is None:
            out[sheet] = {"sheet": sheet, "name": name,
                          "keep": st["keep"], "targets": [],
                          "_named": bool(st["name"]),
                          # auto=True 时才允许「扫一遍发现没有动态公式就跳过」
                          "auto": st["mode"] != _MODE_MANUAL}
            item = out[sheet]
        elif st["name"] and not item["_named"]:
            # 同一张源表挂了两个目标：显式起的名字优先于默认名
            item["name"], item["_named"] = st["name"], True
        if st["mode"] == _MODE_MANUAL:
            item["auto"] = False      # 有目标明确要求「指定表」，就别自动跳过
        item["targets"].append(str(up.get("name") or f"上传目标{i + 1}"))
        if log and st["mode"] == _MODE_MANUAL:
            log(f"上传目标「{item['targets'][-1]}」指定上传前先把 [{sheet}] "
                f"复制成静态表")
    for item in out.values():
        item.pop("_named", None)
    return list(out.values())


# ---------------------------------------------------------------- 读值
def _as_2d(data):
    """xlwings 读回来可能是标量 / 一维 / 二维，统一成 [[...], ...]。"""
    if data is None:
        return []
    if isinstance(data, (str, int, float, bool, datetime.datetime,
                         datetime.date)):
        return [[data]]
    if not isinstance(data, (list, tuple)):
        return []
    if data and not isinstance(data[0], (list, tuple)):
        return [[v] for v in data]          # 单列：一行一个值
    return [list(r) for r in data]


def read_values(path, sheet, log=None):
    """从文件里读某张表的**计算结果**（data_only）。

    这是兜底路径：文件里本来就带缓存值时用它（不用开 Excel）。
    动态数组只算出一格时这里读到的也是残缺的 —— 调用方要靠
    `_looks_computed()` 判断出来并报错。
    """
    import openpyxl
    try:
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    except Exception as e:
        if log:
            log(f"读取 [{sheet}] 的计算结果失败：{e}")
        return []
    try:
        if sheet not in wb.sheetnames:
            return []
        ws = wb[sheet]
        rows = []
        for row in ws.iter_rows(values_only=True):
            rows.append(list(row))
        # 去掉尾部整行空
        while rows and all(v in (None, "") for v in rows[-1]):
            rows.pop()
        return rows
    finally:
        try:
            wb.close()
        except Exception:
            pass


def _looks_computed(values, header_rows, anchor=None, log=None):
    """判断读到的值是不是「真算出来了」。

    三种没算出来的典型形态：
      · 一行数据都没有；
      · 数据区里出现 #VALUE! / #SPILL! 这类错误；
      · 整片都是 None（只存了公式，没存结果）。

    ``anchor`` = 那个「一格公式」的坐标 (行, 列)。给了就额外查它：
    左上角是 #VALUE! / 空的，下面就算有数据也是**上一次留下的旧数据**
    （公式算失败时，WPS/Excel 不会去清上一次的溢出区），绝不能拿来上传。
    """
    if not values or len(values) <= header_rows:
        return False, "表里没有数据行（公式没算出结果）"
    if anchor:
        try:
            r0 = values[anchor[0] - 1][anchor[1] - 1]
        except (IndexError, TypeError):
            r0 = None
        if r0 in (None, ""):
            return False, (f"左上角 {_col_letter(anchor[1])}{anchor[0]} "
                           f"是空的（公式没算出结果）")
        if _is_error_value(r0):
            return False, (
                f"左上角 {_col_letter(anchor[1])}{anchor[0]} 是 {r0} ——"
                f"两种可能：① FILTER 一行都没匹配上，兜底文字又被 "
                f"CHOOSECOLS 套成了错误值；② 这台机器的 Excel/WPS 没算出来。"
                f"表里剩下的行是上一次留下的旧数据，不能拿来上传")
    data = values[header_rows:]
    errs = [(i + header_rows + 1, v) for i, row in enumerate(data)
            for v in row if _is_error_value(v)]
    if errs:
        r, v = errs[0]
        return False, (f"第 {r} 行是 {v} —— 这台机器的 Excel/WPS 没算出这张表"
                       f"（共 {len(errs)} 个错误格）")
    filled = sum(1 for row in data for v in row if v not in (None, ""))
    if filled == 0:
        return False, "数据区一格值都没有（只存了公式，没存结果）"
    return True, ""


def _find_anchor(src_xml):
    """找「一格公式」在哪：优先认带 _xlfn.（动态数组）的那个，返回 (行, 列)。"""
    m = re.search(r"<sheetData\b[^>]*>(.*?)</sheetData>", src_xml, re.S)
    body = m.group(1) if m else ""
    first = None
    for cell in _CELL_RE.findall(body):
        if "<f" not in cell:
            continue
        head = cell.split(">")[0] + ">"
        ref = _attrs(head).get("r") or ""
        if not ref:
            continue
        row = int(re.sub(r"[A-Z]", "", ref) or 0)
        pos = (row, _col_index(ref))
        if not first:
            first = pos
        if "_xlfn." in cell:
            return pos
    return first


# ---------------------------------------------------------------- XML 工具
def _attrs(tag):
    return dict(_ATTR_RE.findall(tag))


def _col_index(ref):
    """A3 → 1 / AA7 → 27。"""
    n = 0
    for ch in ref:
        if not ch.isalpha():
            break
        n = n * 26 + (ord(ch.upper()) - 64)
    return n


def _col_letter(idx):
    s = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        s = chr(65 + rem) + s
    return s


def _row_tag(tag):
    m = re.search(r'<row\b[^>]*>', tag)
    return m.group(0) if m else tag


def _sheet_parts(zf):
    """({部件名: sheet 名}, workbook.xml 文本)"""
    try:
        wb = zf.read("xl/workbook.xml").decode("utf-8", "ignore")
        rels = zf.read("xl/_rels/workbook.xml.rels").decode("utf-8", "ignore")
    except KeyError:
        return {}, ""
    rid2tgt = {}
    for m in _REL_TAG.finditer(rels):
        a = _attrs(m.group(0))
        if a.get("Id") and a.get("Target"):
            rid2tgt[a["Id"]] = a["Target"]
    out = {}
    for m in _SHEET_TAG.finditer(wb):
        a = _attrs(m.group(0))
        name = a.get("name")
        rid = a.get("r:id") or a.get("id")
        tgt = rid2tgt.get(rid, "")
        if not (name and tgt):
            continue
        part = tgt.lstrip("/") if tgt.startswith("/") else "xl/" + tgt.lstrip("./")
        out[part] = name
    return out, wb


def _find_part(zf, sheet):
    parts, _ = _sheet_parts(zf)
    for part, name in parts.items():
        if name == sheet:
            return part
    return ""


def _is_error_value(v):
    """这个值是不是「算错了」。

    COM（xlwings）读错误格读不到 ``#VALUE!`` 字符串，读回来是一个负数
    （#VALUE! = -2146826243，#N/A = -2146826281 …… 都是 0x800A07xx），
    只按字符串判会把错误当成正常数字写进表里。
    """
    if isinstance(v, bool):
        return False
    if isinstance(v, str):
        return v.strip() in _ERRORS
    if isinstance(v, int) and v < -1000000000:
        return True
    return False


def _cell_xml(ref, style, value):
    """一个 <c>。空值返回 ''（不写空格子，静态表更干净）。"""
    s = f' s="{style}"' if style else ""
    if value is None or value == "":
        return ""
    if _is_error_value(value):
        return ""                             # 算错的格子留空，别写成怪数字
    if isinstance(value, bool):
        return f'<c r="{ref}"{s} t="b"><v>{1 if value else 0}</v></c>'
    if isinstance(value, (int, float)):
        if value != value:                    # NaN
            return ""
        txt = repr(float(value))
        if txt.endswith(".0"):
            txt = txt[:-2]
        return f'<c r="{ref}"{s}><v>{txt}</v></c>'
    if isinstance(value, (datetime.datetime, datetime.date)):
        serial = _to_serial(value)
        return f'<c r="{ref}"{s}><v>{serial}</v></c>'
    txt = str(value)
    if txt.strip() in _ERRORS:
        return f'<c r="{ref}"{s} t="e"><v>{escape(txt)}</v></c>'
    return (f'<c r="{ref}"{s} t="inlineStr"><is><t xml:space="preserve">'
            f'{escape(txt)}</t></is></c>')


def _to_serial(dt):
    """日期 → Excel 序列号（1900 日期系统；和 openpyxl 的算法一致）。"""
    if isinstance(dt, datetime.date) and not isinstance(dt, datetime.datetime):
        dt = datetime.datetime(dt.year, dt.month, dt.day)
    delta = dt - datetime.datetime(1899, 12, 30)
    serial = delta.days + delta.seconds / 86400.0
    return f"{serial:.10f}".rstrip("0").rstrip(".")


def _strip_rels_blocks(xml):
    """去掉引用 sheet 私有 rels / 外部部件的块 —— 新 sheet 没搬这些关系，
    留着会让 Excel 报「发现不可读取的内容」。"""
    for tag in ("hyperlinks", "drawing", "legacyDrawing", "legacyDrawingHF",
                "picture", "oleObjects", "controls", "tableParts",
                "extLst"):
        xml = re.sub(rf"<{tag}\b[^>]*?(?:/>|>.*?</{tag}>)", "", xml, flags=re.S)
    return xml


def build_sheet_xml(src_xml, values, header_rows, log=None, strip_rels=True):
    """用「源 sheet 的骨架 + 算好的值」拼一张新 sheet 的 XML。

    src_xml     : 源 sheet 的完整 XML
    values      : 二维值（第 0 行 = 第 1 行）
    header_rows : 表头占几行（这几行原样搬，保证字体/合并/底色不变）
    strip_rels  : 复制成新表时要 True（新表没搬私有 rels）；
                  原地重写自己那张表时传 False —— 图片/图表/超级表的关系都还在。
    """
    m = re.search(r"<sheetData\b[^>]*>(.*?)</sheetData>", src_xml, re.S)
    if not m:
        raise ValueError("源 sheet 没有 <sheetData>")
    body = m.group(1)

    # 表头行原样保留（顺便把动态数组的 cm 属性去掉，新表用不上）
    keep_rows, col_style, last_row = [], {}, header_rows
    for tag in _ROW_RE.findall(body):
        a = _attrs(_row_tag(tag))
        try:
            r = int(a.get("r") or 0)
        except ValueError:
            r = 0
        if r and r <= header_rows:
            keep_rows.append(re.sub(r'\s+cm="\d+"', "", tag))
            continue
        if not col_style:              # 用第一条数据行当「每列该用哪个样式」
            for cell in _CELL_RE.findall(tag):
                ca = _attrs(cell)
                ref = ca.get("r") or ""
                if ref and ca.get("s"):
                    col_style[_col_index(ref)] = ca["s"]

    # 值：表头那几行不用（原样搬了），数据从 header_rows 之后开始
    rows_xml, ncol = [], 0
    for i, row in enumerate(values):
        r = i + 1
        if r <= header_rows:
            continue
        cells = []
        for j, v in enumerate(row or []):
            c = j + 1
            ncol = max(ncol, c)
            cells.append(_cell_xml(f"{_col_letter(c)}{r}",
                                   col_style.get(c, ""), v))
        if not any(cells):
            continue                    # 整行空 → 不写
        rows_xml.append(f'<row r="{r}">' + "".join(cells) + "</row>")
        last_row = r

    new_body = "<sheetData>" + "".join(keep_rows) + "".join(rows_xml) + "</sheetData>"
    out = src_xml[:m.start()] + new_body + src_xml[m.end():]

    # 维度、tabSelected、合并区越界
    out = re.sub(r"<dimension[^>]*/>",
                 f'<dimension ref="A1:{_col_letter(max(ncol, 1))}{max(last_row, 1)}"/>',
                 out, count=1)
    out = out.replace(' tabSelected="1"', "")
    return (_strip_rels_blocks(out) if strip_rels else out), last_row


def _replace_sheet_part(path, sheet, sheet_xml):
    """把 [sheet] 自己的部件内容换掉（表名、位置、rels、样式全不动）。

    原地固化用这个：同一个 part 名写回去，旁边的 `_rels`（图片/图表/批注）
    还连着，workbook 里的顺序也不变，用户看起来就是「同一张表，只是没公式了」。
    """
    tmp = path + ".tmp-inplace"
    with zipfile.ZipFile(path) as zin:
        part = _find_part(zin, sheet)
        if not part:
            raise ValueError(f"成品表里没有 sheet [{sheet}]")
        items = [(i, zin.read(i.filename)) for i in zin.infolist()]
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item, blob in items:
            if item.filename == part:
                blob = sheet_xml.encode("utf-8")
            zout.writestr(item, blob)
    os.replace(tmp, path)


# ---------------------------------------------------------------- 打包
def _add_sheet_to_zip(path, new_name, sheet_xml, after_sheet="", drop_sheet=""):
    """把一张新 sheet 塞进 xlsx（顺带把旧静态表/原表删掉）。"""
    tmp = path + ".tmp-static"
    with zipfile.ZipFile(path) as zin:
        names = zin.namelist()
        wb = zin.read("xl/workbook.xml").decode("utf-8")
        rels = zin.read("xl/_rels/workbook.xml.rels").decode("utf-8")
        ct = zin.read("[Content_Types].xml").decode("utf-8")

        # 新部件号 / sheetId / rId 都往后排
        used = [int(n) for n in
                re.findall(r"xl/worksheets/sheet(\d+)\.xml", " ".join(names))]
        new_no = (max(used) + 1) if used else 1
        part = f"xl/worksheets/sheet{new_no}.xml"
        sheet_ids = [int(x) for x in re.findall(r'sheetId="(\d+)"', wb)] or [0]
        new_sid = max(sheet_ids) + 1
        rids = [int(x) for x in re.findall(r'Id="rId(\d+)"', rels)] or [0]
        new_rid = f"rId{max(rids) + 1}"

        # ---- 删旧（同名静态表，或 keep=False 时的原动态表）+ 插新
        drop_names = {x for x in (drop_sheet, new_name) if x}
        drop_parts, drop_rids = [], set()
        m = re.search(r"<sheets\b[^>]*>(.*?)</sheets>", wb, re.S)
        if not m:
            raise ValueError("workbook.xml 里没有 <sheets>")
        out_tags = []
        entry = (f'<sheet name="{escape(new_name)}" sheetId="{new_sid}" '
                 f'r:id="{new_rid}"/>')
        for tag in re.findall(r"<sheet\b[^>]*/>", m.group(1)):
            a = _attrs(tag)
            name = a.get("name") or ""
            if name in drop_names:
                rid = a.get("r:id") or a.get("id") or ""
                p = _part_of_rel(rid, rels)
                if p:
                    drop_parts.append(p)
                drop_rids.add(rid)
                if name == after_sheet:       # 原表被删了，新表占它的位置
                    out_tags.append(entry)
                continue
            out_tags.append(tag)
            if name == after_sheet:
                out_tags.append(entry)
        if entry not in out_tags:
            out_tags.append(entry)
        wb = wb[:m.start(1)] + "".join(out_tags) + wb[m.end(1):]

        for rid in drop_rids:
            if not rid:
                continue
            rels = re.sub(rf'<Relationship\b[^>]*\bId="{re.escape(rid)}"[^>]*/>',
                          "", rels)
        for p in drop_parts:
            ct = re.sub(rf'<Override\b[^>]*PartName="/{re.escape(p)}"[^>]*/>',
                        "", ct)

        rels = rels.replace(
            "</Relationships>",
            f'<Relationship Id="{new_rid}" Type="http://schemas.openxmlformats.org/'
            f'officeDocument/2006/relationships/worksheet" Target="worksheets/'
            f'sheet{new_no}.xml"/></Relationships>')
        ct = ct.replace(
            "</Types>",
            f'<Override PartName="/{part}" ContentType="application/vnd.'
            f'openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            "</Types>")

        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                n = item.filename
                if n in drop_parts or n == "xl/workbook.xml" \
                        or n == "xl/_rels/workbook.xml.rels" \
                        or n == "[Content_Types].xml" or n == part:
                    continue
                zout.writestr(item, zin.read(n))
            zout.writestr("xl/workbook.xml", wb)
            zout.writestr("xl/_rels/workbook.xml.rels", rels)
            zout.writestr("[Content_Types].xml", ct)
            zout.writestr(part, sheet_xml)
    os.replace(tmp, path)


def _part_of_rel(rid, rels):
    for m in _REL_TAG.finditer(rels):
        a = _attrs(m.group(0))
        if a.get("Id") == rid:
            tgt = a.get("Target") or ""
            return tgt.lstrip("/") if tgt.startswith("/") else "xl/" + tgt.lstrip("./")
    return ""


# ---------------------------------------------------------------- 主流程
def staticize(path, sheet, values=None, name="", keep=True, header_rows=None,
              log=print, inplace=False):
    """把 [sheet] 复制成一张只有值的静态表，返回静态表名。失败抛异常。

    :param values: 已经算好的二维值（传了就省一次读文件）；None = 从文件读
    :param header_rows: 表头占几行；None = 自动按「第一处公式所在行」推断
    :param inplace: True = 就地固化（表名不变、不新增 sheet，直接把这表的
                    数据区换成值）。发群、上传、比对读的都是同一张表。
    """
    if not os.path.exists(path):
        raise FileNotFoundError(path)
    with zipfile.ZipFile(path) as zf:
        part = _find_part(zf, sheet)
        if not part:
            raise ValueError(f"成品表里没有 sheet [{sheet}]")
        src_xml = zf.read(part).decode("utf-8", "ignore")

    # 那一格公式在哪：表头行 = 它上面那几行；顺便用来判断「到底算出来没有」
    anchor = _find_anchor(src_xml)
    if header_rows is None:
        header_rows = max(0, anchor[0] - 1) if anchor else 0
    header_rows = int(header_rows or 0)

    if values is None:
        values = read_values(path, sheet, log=log)
    ok, why = _looks_computed(values, header_rows, anchor=anchor, log=log)
    if not ok:
        raise ValueError(why)

    new_xml, last = build_sheet_xml(src_xml, values, header_rows, log=log,
                                    strip_rels=not inplace)
    data_rows = max(0, last - header_rows)
    if inplace:
        _replace_sheet_part(path, sheet, new_xml)
        if log:
            log(f"[{sheet}] 已就地固化成值：{data_rows} 行"
                f"× {_max_col(values)} 列（表名不变，公式换成算好的结果，"
                f"样式/合并/条件格式照搬）")
            _warn_errors(sheet, src_xml, data_rows, log)
        return sheet

    new_name = name or f"{sheet}_静态"
    _add_sheet_to_zip(path, new_name, new_xml,
                      after_sheet=sheet,
                      drop_sheet="" if keep else sheet)
    if log:
        log(f"[{sheet}] 已生成静态表 [{new_name}]：{data_rows} 行"
            f"× {_max_col(values)} 列（只有值，样式/合并/条件格式照搬）")
        _warn_errors(sheet, src_xml, data_rows, log)
    return new_name


def _warn_errors(sheet, src_xml, data_rows, log):
    # 原表里本来就有的错误格（#N/A 这类，通常是模板里的 VLOOKUP 没匹配上）：
    # Excel 读回来是 None，静态表里就是空白。得说一声，别让人以为数据丢了。
    n_err = len(re.findall(r'<c\b[^>]*\bt="e"[^>]*>', src_xml))
    if n_err:
        log(f"   提示：[{sheet}] 原表这一片里有 {n_err} 个错误格"
            f"（#N/A、#VALUE! 这类），固化后这些格子是空白。"
            f"多半是模板里的 VLOOKUP/INDEX 没匹配上（比如「维护站」对照表没数据）")
    # 源表 dimension 说有好几千行、结果只有一两行 —— 多半是引擎只算了
    # 左上角一格（溢出没展开）。这种表传上去等于清空明道云，必须喊出来。
    # 阈值放宽到「≤1 行」：正常业务里数据变少很常见，别动不动吓人。
    dm = re.search(r'<dimension ref="[A-Z]+\d*:[A-Z]+(\d+)"', src_xml)
    try:
        src_rows = int(dm.group(1)) if dm else 0
    except ValueError:
        src_rows = 0
    if src_rows > 50 and data_rows <= 1:
        log(f"⚠ 固化后只有 {data_rows} 行，但 [{sheet}] 原本有 {src_rows} 行 ——"
            f" 很可能是这台机器的 Excel/WPS 只算了左上角一格（溢出区没展开）。"
            f"请确认这张表在 WPS 里打开是完整的一片数据再上传。")


def _max_col(values):
    return max((len(r) for r in (values or [])), default=0)


def apply(path, cfg, values_map=None, log=print, need=None):
    """按配置把所有该静态化的表都做掉。

    :param values_map: {sheet: 二维值}（Excel 重算时顺手读出来的，最准）
    :param need: 要静态化哪几张；None = 自己按配置算（``plan()``）
    :return: {源表名: 静态表名}，以及没做成的 {源表名: 原因}
    """
    import xlsx_recalc
    done, failed = {}, {}
    try:
        dyn = xlsx_recalc.dynamic_sheets(path)
    except Exception:
        dyn = {}

    for item in (need if need is not None else plan(cfg, log=log)):
        sheet = item["sheet"]
        st = next((static_cfg(u) for u in _uploads(cfg)
                   if (static_cfg(u)["source"] or str(u.get("sheet") or "")) == sheet
                   and static_cfg(u)["mode"] != _MODE_OFF), {})
        auto = st.get("mode", _MODE_AUTO) != _MODE_MANUAL
        if auto and sheet not in dyn:
            if log:
                log(f"[{sheet}] 没有动态数组公式（LET/FILTER），不用静态化")
            continue
        vals = (values_map or {}).get(sheet)
        try:
            done[sheet] = staticize(path, sheet, values=vals,
                                    name=item["name"], keep=item["keep"],
                                    log=log)
        except Exception as e:
            failed[sheet] = str(e)
            if log:
                log(f"⚠ [{sheet}] 没能生成静态表：{e}")
                log("   这张表本次不静态化 —— 如果它是 LET/FILTER 表，"
                    "上传会读到 0 行；请在那台能算出结果的机器上跑，"
                    "或先用 WPS/Excel 打开成品表另存一次再传。")
    return done, failed


def _uploads(cfg):
    try:
        import stages as stages_mod
        return stages_mod.normalize_uploads(cfg) or []
    except Exception:
        return []


def rewrite_after(values_map, path, cfg, log=print):
    """上传前置处理：返回 {源表: 静态表}，并把静态表写进成品文件。

    成品文件（用户会打开、会发群）里也补一张，看着才和传上去的一样。
    """
    return apply(path, cfg, values_map=values_map, log=log)


# 同一次运行里做过的静态化：{key: ({源表: 静态表}, {源表: 原因})}
# 流水线写完就做一次，上传时再调 ensure() 直接命中，不会重算第二遍。
_ENSURE_CACHE = {}


def _send_items(cfg, path, log=None):
    """发群文件里勾了「动态数组表」→ 也给它补一张静态表。

    精选表模式下用户可能只是想在群里看这张表、并不上传它，这种没有上传
    目标「带动」，得由发送配置自己触发。只认精选表（picked）模式 ——
    「发原表」承诺的就是原样发，不去动它。
    """
    sb = cfg.get("send_book") or {}
    if str(sb.get("mode") or "").lower() != "picked":
        return []
    if not _truthy(sb.get("static_only"), True):
        return []
    sheets = [str(s).strip() for s in (sb.get("sheets") or []) if str(s).strip()]
    if not sheets:
        return []
    try:
        import xlsx_recalc
        dyn = xlsx_recalc.dynamic_sheets(path)
    except Exception:
        dyn = {}
    out = []
    for s in sheets:
        # 勾的本来就是静态表 / 普通表，都不用管
        if s in dyn:
            out.append({"sheet": s, "name": f"{s}_静态", "keep": True,
                        "targets": ["微信发送"], "_from_send": True})
    if out and log:
        log("发群文件勾了动态数组表：先就地固化成值（失败才另存一份静态表）："
            + "、".join(i["sheet"] for i in out))
    return out


def _drop_plain(need, path, log=None):
    """把「本来就没有动态数组公式」的表从待办里剔掉（auto 模式才剔）。"""
    if not need:
        return need
    try:
        import xlsx_recalc
        dyn = xlsx_recalc.dynamic_sheets(path)
    except Exception:
        return need
    out = []
    for i in need:
        if i.get("auto", True) and not i.get("_from_send") \
                and i["sheet"] not in dyn:
            if log:
                log(f"[{i['sheet']}] 没有动态数组公式（LET/FILTER），不用固化")
            continue
        out.append(i)
    return out


def _ensure_key(path, need, extra=()):
    return (os.path.abspath(path),
            tuple((i["sheet"], i["name"], bool(i["keep"]),
                   bool(i.get("auto", True))) for i in need),
            tuple(extra))


def freeze_on(cfg):
    """「生成后固化成值」这个开关（template.freeze_values，默认开）。"""
    tpl = cfg.get("template") if isinstance(cfg.get("template"), dict) else {}
    return _truthy(tpl.get("freeze_values"), True)


def _dynamic(path):
    try:
        import xlsx_recalc
        return list(xlsx_recalc.dynamic_sheets(path))
    except Exception:
        return []


def ensure(cfg, path, log=print, freeze_all=False):
    """保证「该固化的表」里已经没有公式了，返回 (done, failed)。

    两件事都在这里做（都只需要开一次 Excel）：

      1. **就地固化**（默认）：动态数组表（LET/FILTER 一格溢出一整片）读不到
         溢出区的值，所以先用 Excel/WPS 重算、把算好的值读出来，再把这张表
         自己的数据区换成值 —— 表名不变、不新增 sheet。发群、上传、比对
         读的都是同一张表，明道云那三条（更新/跳过、整表重写、删多余行）
         也就正常工作。
      2. **另存静态表**（``<表名>_静态``）：只在两种情况下做 ——
         · 用户在上传目标里「指定表 → 静态」；
         · 就地固化没成功（兜底），或「固化」开关关掉了（不然上传会读到空表）。

    要处理的表来自三处：
      · 上传目标里配了静态化（``plan()``）；
      · 微信「精选表」模式勾了动态数组表（由发送配置带动）；
      · ``freeze_all=True`` 时**整本**所有动态数组表（流水线固化那一步传 True）。

    :return: ({源表名: 静态表名}, {源表名: 原因})
    """
    if not path or not os.path.exists(path):
        return {}, {}
    frz = freeze_on(cfg)
    need = plan(cfg, log=log)
    have = {i["sheet"] for i in need}
    for item in _send_items(cfg, path, log=log):
        if item["sheet"] not in have:
            need.append(item)
            have.add(item["sheet"])
    # 自动识别的表先扫一遍：本来就没有 LET/FILTER 的直接剔掉 —— 不剔的话
    # 会为了「静态化一张普通表」白开一次 Excel 重算（12 秒），然后什么都不做。
    need = _drop_plain(need, path)
    if freeze_all and frz:
        for s in _dynamic(path):
            if s not in have:
                need.append({"sheet": s, "name": f"{s}_静态", "keep": True,
                             "targets": ["固化成值"], "auto": True,
                             "_freeze": True})
                have.add(s)
    if not need:
        return {}, {}
    key = _ensure_key(path, need, extra=(frz, bool(freeze_all)))
    if key in _ENSURE_CACHE:
        if log:
            log("这些表本次已经固化过了，直接复用（不再重算）")
        return _ENSURE_CACHE[key]

    import xlsx_recalc
    values_map = {}
    ok, why, cached = xlsx_recalc.prepare_cached(
        path, log=log,
        read_sheets=[i["sheet"] for i in need],
        values_out=values_map,
        # 必须真算一遍：动态数组表左上角那格可能还留着上次的 #VALUE!，
        # 「有值就不重算」会把最新结果漏掉
        force=True)
    if not ok:
        log(f"警告：{why} —— 这些表可能读不到最新结果")

    done, failed = {}, {}
    for item in need:
        sheet = item["sheet"]
        vals = values_map.get(sheet)
        # 默认（auto + 固化开关开）：就地固化，不新增表
        if frz and item.get("auto", True):
            try:
                staticize(path, sheet, values=vals, inplace=True, log=log)
                continue
            except Exception as e:
                log(f"⚠ [{sheet}] 就地固化没成功（{e}）→ 改成另存一张静态表兜底")
        try:
            done[sheet] = staticize(path, sheet, values=vals,
                                    name=item["name"], keep=item["keep"],
                                    log=log)
        except Exception as e:
            failed[sheet] = str(e)
            if log:
                log(f"⚠ [{sheet}] 没能固化：{e}")
                log("   这张表本次不处理 —— 如果它是 LET/FILTER 表，"
                    "上传会读到 0 行；请在那台能算出结果的机器上跑，"
                    "或先用 WPS/Excel 打开成品表另存一次再传。")
    try:
        xlsx_recalc.drop_copy(cached, path)
    except Exception:
        pass
    # 失败的不缓存：下次（上传时）还会再试一遍
    if not failed:
        _ENSURE_CACHE[key] = (done, failed)
    return done, failed


def drop_work_copies(keep_path, path):
    if keep_path and keep_path != path and os.path.exists(keep_path):
        try:
            os.remove(keep_path)
        except OSError:
            pass


def _tmp_copy(path):
    fd, tmp = tempfile.mkstemp(suffix="-static.xlsx")
    os.close(fd)
    shutil.copy2(path, tmp)
    return tmp
