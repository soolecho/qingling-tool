# -*- coding: utf-8 -*-
"""发送用「精选表」：从成品表里挑几张 sheet，值化后另存一份给微信/企微发。

为什么需要
----------
1. 成品表常常有好几张 sheet（全量工单、超时台账、通报…），发到群里别人
   只关心其中一两张，整本发过去又大又乱；
2. 成品表是 XML 引擎写的，公式列**只有公式、没有算好的值**。直接把公式
   抠掉（值化）会得到一片空白 —— 必须先让 Excel 重算一遍再抠。

所以流程是：重算（拿缓存值）→ 只留选中的 sheet → 去掉 <f> 只留 <v>。

实现方式
--------
纯 zip + 正则（和 xlsx_slim 一个路子），不依赖 openpyxl：
样式、合并单元格、条件格式、批注、列宽行高、图片关系全部原样保留，
只是「少了没被选中的 sheet」和「没有公式」。
定时子进程（run_once）里也能直接用，不需要 GUI。
"""

import contextlib
import os
import re
import tempfile
import time
import zipfile

_WB = "xl/workbook.xml"
_WB_RELS = "xl/_rels/workbook.xml.rels"
_CT = "[Content_Types].xml"
_CALC = "xl/calcChain.xml"

_SHEET_TAG = re.compile(r"<sheet\b[^>]*/>", re.S)
_REL_TAG = re.compile(r"<Relationship\b[^>]*/>", re.S)
_OVERRIDE_TAG = re.compile(r"<Override\b[^>]*/>", re.S)
# 和 xlsx_slim._F_RE 同源：<f .../> 或 <f ...>...</f>
_F_RE = re.compile(r"<f\b[^>]*/>|<f\b[^>]*>.*?</f>", re.S)
_CELL_RE = re.compile(r"<c\b[^>]*>(.*?)</c>", re.S)
# 整格（带开始标签）：判断「有没有算出来的值」时要看 t 属性
_CELL_FULL_RE = re.compile(r"<c\b[^>]*?(?:/>|>.*?</c>)", re.S)
# 「这个格子有算出来的值」：<v>/<v></v> 都算空
_HAS_VALUE = re.compile(r"<v>\s*[^<\s][^<]*</v>")
_T_STR = re.compile(r'\bt="str"')


def _cell_has_value(tag):
    """这个公式格子有没有算出来的值。

    WPS 把「算出来是空串」写成 ``t="str"`` + ``<v></v>``。以前一律当成「没值」，
    结果每次发群都误报几千个格子没算、直接把「精选表」拒了（实测 52419 个
    公式里 3505 个是这种空串，占 6.7%，刚好越过 5% 的闸）。空串也是算过了。
    """
    head = tag.split(">")[0] + ">"
    m = re.search(r"<v\b[^>]*>(.*?)</v>", tag, re.S)
    if m:
        return bool(m.group(1).strip()) or bool(_T_STR.search(head))
    if re.search(r"<v\b[^>]*/>", tag):
        return bool(_T_STR.search(head))
    return False
_DEFINED_NAMES = re.compile(r"<definedNames\b.*?</definedNames>", re.S)
_ACTIVE_TAB = re.compile(r'(<workbookView\b[^>]*?\bactiveTab=")\d+(")')
_FULL_CALC = re.compile(r'\s+fullCalcOnLoad="[^"]*"')
_SHEET_PART = re.compile(r"^xl/worksheets/sheet\d+\.xml$")

# 生成的发送版文件统一长这样：<原名>_发送版.xlsx（群里看到的文件名）
DEFAULT_SUFFIX = "_发送版"

# 动态数组表「静态化」后的名字后缀（和 sheet_static 一致）：
# 原名 + _静态 = 只有值、读得出每一行的版本
STATIC_SUFFIX = "_静态"


class SendBookError(Exception):
    pass


# 已经固化成值的文件（绝对路径）。流水线固化完，上传那边就不用再开 Excel
# 重算一遍 —— 文件里存的本来就是算好的值。
_FROZEN = set()


def was_frozen(path):
    """这个文件是不是本次运行里已经固化过（值都在文件里）。"""
    try:
        return os.path.normcase(os.path.abspath(str(path))) in _FROZEN
    except Exception:
        return False


def _truthy(v, default=True):
    if v is None:
        return default
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return v != 0
    return str(v).strip().lower() in ("1", "true", "yes", "on", "y", "t")


def static_pairs(names):
    """{带公式的原表名: 静态表名} —— 两张同时存在才算一对。

    静态表是「LET/FILTER 这种一格公式溢出一片」的表在生成时固化出来的
    副本（``sheet_static``），内容和原表重复，只是能读全。发群文件时
    留静态表、去掉原表就行，别人打开也是完整数据。
    """
    got = set(names or [])
    out = {}
    for n in names or []:
        n = str(n)
        if not n.endswith(STATIC_SUFFIX) or len(n) <= len(STATIC_SUFFIX):
            continue
        src = n[:-len(STATIC_SUFFIX)]
        if src in got:
            out[src] = n
    return out


def pick_static_only(names, pairs, log=None):
    """把「要发的 sheet 列表」里的原表换成静态表（去重、保持原顺序）。"""
    out, seen = [], set()
    for n in names or []:
        t = (pairs or {}).get(str(n), str(n))
        if t in seen:
            continue
        seen.add(t)
        out.append(t)
        if log and t != n:
            log(f"[发送表] {n} 用静态表替代（内容一样，但读得出每一行）")
    return out


def _attr(tag, name):
    """从一段 XML 开始标签里取属性值（取不到返回空串）。"""
    m = re.search(r'\b%s="([^"]*)"' % re.escape(name), tag)
    return m.group(1) if m else ""


def _work_dir():
    d = os.path.join(tempfile.gettempdir(), "qingling-work")
    try:
        os.makedirs(d, exist_ok=True)
    except OSError:
        d = tempfile.gettempdir()
    return d


def _purge_old(work, hours=24):
    """清掉上次没删掉的发送版（崩了/被占用时留下的）。"""
    try:
        now = time.time()
        for name in os.listdir(work):
            if not name.endswith(f"{DEFAULT_SUFFIX}.xlsx"):
                continue
            p = os.path.join(work, name)
            try:
                if now - os.path.getmtime(p) > hours * 3600:
                    os.remove(p)
            except OSError:
                pass
    except OSError:
        pass


def _sheets(zf):
    """按 workbook 里的顺序返回 [{"name","rid","part"}]。"""
    wb = zf.read(_WB).decode("utf-8", "surrogatepass")
    rels = zf.read(_WB_RELS).decode("utf-8", "surrogatepass")
    rid2tgt = {}
    for m in _REL_TAG.finditer(rels):
        rid = _attr(m.group(0), "Id")
        tgt = _attr(m.group(0), "Target")
        if rid and tgt:
            rid2tgt[rid] = tgt
    out = []
    for m in _SHEET_TAG.finditer(wb):
        tag = m.group(0)
        name = _attr(tag, "name")
        rid = _attr(tag, "r:id") or _attr(tag, "id")
        tgt = rid2tgt.get(rid, "")
        if tgt.startswith("/"):
            part = tgt.lstrip("/")
        else:
            part = "xl/" + tgt.lstrip("./")
        out.append({"name": name, "rid": rid, "part": part})
    return out


def list_sheets(path):
    """成品表里有哪些 sheet（顺序同 Excel），给界面做多选用。"""
    try:
        with zipfile.ZipFile(path) as zf:
            return [s["name"] for s in _sheets(zf)]
    except (OSError, zipfile.BadZipFile, KeyError):
        return []


def build(src, sheets, log=print, suffix=DEFAULT_SUFFIX, cached=None,
          out_dir=None, out_path=None, no_freeze=(), compress=6):
    """挑 sheet + 值化，生成一张新的发送用表。返回新文件路径。

    :param src:    成品表
    :param sheets: 要保留的 sheet 名（顺序按成品表里的原顺序来）
    :param cached: 已经重算好的副本（多目标共用时避免重复调 Excel）
    :param out_path: 直接写到这个路径（原地固化用）；None = 按后缀生成
    :param no_freeze: 这些 sheet 只保留、不值化（动态数组表得靠公式溢出）
    :raises SendBookError: sheet 名对不上 / 文件结构看不懂
    """
    want = [str(s).strip() for s in (sheets or []) if str(s).strip()]
    if not want:
        raise SendBookError("没有选择要发送的 sheet")

    # ---- 1) 先确保公式有算好的值（否则值化后全是空白）
    work = cached or src
    tmp_recalc = None
    if not cached and not was_frozen(src):
        # 已经固化过（文件里存的就是值）就不用再开一次 Excel
        try:
            import xlsx_recalc
            ok, why, work = xlsx_recalc.prepare_cached(src, log=log)
            if not ok:
                log(f"[发送表] 警告：{why} —— 公式列值化后会变成空白")
            if work != src:
                tmp_recalc = work
        except Exception as e:          # 重算失败也别把发送整个搞挂
            log(f"[发送表] 重算失败（{e}），直接值化，公式列可能是空的")
            work = src

    before = os.path.getsize(src) if os.path.exists(src) else 0
    try:
        with zipfile.ZipFile(work) as zf:
            entries = [(i.filename, zf.read(i.filename))
                       for i in zf.infolist() if not i.is_dir()]
            infos = _sheets(zf)
    except (OSError, zipfile.BadZipFile) as e:
        raise SendBookError(f"打不开成品表：{e}")

    have = [s["name"] for s in infos]
    if not have:
        raise SendBookError("成品表里读不到任何 sheet（文件可能损坏）")
    missing = [s for s in want if s not in have]
    if missing:
        raise SendBookError(
            f"成品表里没有这些 sheet：{'、'.join(missing)}\n"
            f"现有的：{'、'.join(have)}\n"
            f"（在「发送用表格」里重新勾一下）")

    keep_names = [n for n in have if n in set(want)]
    drop_names = set(n for n in have if n not in set(want))
    drop_parts = {s["part"] for s in infos if s["name"] in drop_names}
    drop_rids = {s["rid"] for s in infos if s["name"] in drop_names}
    keep_parts = {s["part"] for s in infos if s["name"] in set(want)}
    no_freeze = {str(x) for x in (no_freeze or ())}
    skip_parts = {s["part"] for s in infos if s["name"] in no_freeze}

    # 选了「数据由 LET/FILTER 动态数组算出来」的 sheet：Excel 只把溢出区域
    # 左上角那一格写进文件，值化后只剩一个值、其余全空。提前说清楚，
    # 别让人拿到表还以为生成坏了。
    try:
        import xlsx_recalc
        dyn = xlsx_recalc.dynamic_sheets(work)
    except Exception:
        dyn = {}
    dyn_hit = [n for n in keep_names if n in dyn]
    if dyn_hit:
        log(f"[发送表] 警告：{'、'.join(dyn_hit)} 的数据是动态数组"
            f"（LET/FILTER 这类）算出来的，值化后只能留下左上角一格的值，"
            f"其余会是空白。要在群里发完整数据，请在模板里把结果区域"
            f"「复制 → 粘贴为值」。")

    total_f = blank_f = 0
    out_entries = []
    for name, blob in entries:
        if name in drop_parts:
            continue
        if name == _CALC:
            continue        # 公式没了，calcChain 留着 Excel 会提示修复
        if name == _WB:
            xml = blob.decode("utf-8", "surrogatepass")
            xml = _SHEET_TAG.sub(
                lambda m: "" if _attr(m.group(0), "name") in drop_names
                else m.group(0), xml)
            # definedNames 里的 localSheetId 是下标，删 sheet 后会错位；
            # 打印区域之类的对「发给别人看」没意义，整段去掉最省事
            xml = _DEFINED_NAMES.sub("", xml)
            xml = _ACTIVE_TAB.sub(r"\g<1>0\g<2>", xml, count=1)
            xml = _FULL_CALC.sub("", xml)      # 没公式了，不必再让 Excel 重算
            blob = xml.encode("utf-8", "surrogatepass")
        elif name == _WB_RELS:
            xml = blob.decode("utf-8", "surrogatepass")
            xml = _REL_TAG.sub(
                lambda m: "" if (_attr(m.group(0), "Id") in drop_rids
                                 or "calcChain" in m.group(0)) else m.group(0),
                xml)
            blob = xml.encode("utf-8", "surrogatepass")
        elif name == _CT:
            xml = blob.decode("utf-8", "surrogatepass")
            xml = _OVERRIDE_TAG.sub(
                lambda m: "" if (
                    _attr(m.group(0), "PartName").lstrip("/") in drop_parts
                    or "calcChain" in m.group(0)) else m.group(0), xml)
            blob = xml.encode("utf-8", "surrogatepass")
        elif name in keep_parts and name not in skip_parts:
            xml = blob.decode("utf-8", "surrogatepass")
            for m in _CELL_FULL_RE.finditer(xml):
                tag = m.group(0)
                if "<f" in tag:
                    total_f += 1
                    if not _cell_has_value(tag):
                        blank_f += 1
            blob = _F_RE.sub("", xml).encode("utf-8", "surrogatepass")
        out_entries.append((name, blob))

    if total_f and blank_f / total_f > 0.05:
        raise SendBookError(
            f"表里 {total_f} 个公式有 {blank_f} 个还没算出值，"
            f"值化后会变成空白。先用 Excel 打开成品表另存一次再发。")

    stem, ext = os.path.splitext(os.path.basename(src))
    stem = re.sub(r"^slim-", "", stem)
    if suffix and stem.endswith(suffix):
        stem = stem[:-len(suffix)]
    if out_path:
        out_dir = os.path.dirname(os.path.abspath(out_path))
        try:
            os.makedirs(out_dir, exist_ok=True)
        except OSError as e:
            raise SendBookError(f"创建输出目录失败：{e}")
        dst = out_path
    else:
        out_dir = out_dir or _work_dir()
        os.makedirs(out_dir, exist_ok=True)
        _purge_old(out_dir)
        dst = os.path.join(out_dir, f"{stem}{suffix}{ext or '.xlsx'}")
    try:
        tmp = dst + ".part"
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED,
                             compresslevel=int(compress)) as zo:
            for name, blob in out_entries:
                zo.writestr(name, blob)
        os.replace(tmp, dst)
    except OSError as e:
        raise SendBookError(f"写发送版失败：{e}")

    after = os.path.getsize(dst)
    log(f"[发送表] {os.path.basename(src)} → {os.path.basename(dst)}"
        f"（保留 {len(keep_names)}/{len(have)} 张：{'、'.join(keep_names)}；"
        f"{before / 1024 / 1024:.2f} MB → {after / 1024 / 1024:.2f} MB）")
    if tmp_recalc:
        try:
            import xlsx_recalc
            xlsx_recalc.drop_copy(tmp_recalc, src)
        except Exception:
            pass
    return dst


def freeze(path, log=print, skip=(), compress=9):
    """把整本成品表的公式固化成值（原地改），返回 (ok, msg)。

    为什么要做：
      · 发出去/传到明道云的文件不该依赖「别人那台机器会不会重算」；
      · 公式和 calcChain 占体积，去掉后文件更小；
      · 明道云读表工具读到的永远是文件里存的值，固化后不会再出现「这列是空的」。

    动态数组表（LET/FILTER 那种一格溢出一片的）**由 sheet_static.ensure() 先就地
    换成一整片值**（它的溢出区在文件里没有格子，直接删公式只会剩左上角一格）。
    所以这里再扫一遍时它已经没有公式了；万一那一步没成功，这张表就跳过、
    保留公式，避免把表弄成「只有一格」。

    :param skip: 额外不要固化的 sheet 名
    :param compress: zip 压缩级别（9 = 最小体积，实测比 6 小 20%、多花 5 秒）
    :return: (ok, 说明)
    """
    names = list_sheets(path)
    if not names:
        return False, "读不到 sheet 列表"
    try:
        import xlsx_recalc
        dyn = set(xlsx_recalc.dynamic_sheets(path))
    except Exception:
        dyn = set()
    kept_dyn = [n for n in names if n in dyn]
    # skip = 「这张也留着公式，别固化」，不是「把这张删掉」
    no_freeze = list(dict.fromkeys(
        kept_dyn + [str(x) for x in (skip or ()) if str(x)]))
    keep = list(names)
    if not keep:
        return False, "没有可以固化的 sheet"
    try:
        # 动态数组表也留着，只是不删它的公式（删了只剩左上角一格，看着像坏表）
        build(path, keep, log=log, cached=path, out_path=path,
              no_freeze=no_freeze, compress=compress)
    except SendBookError as e:
        return False, str(e)
    _FROZEN.add(os.path.normcase(os.path.abspath(path)))
    msg = f"{len(keep) - len(no_freeze)} 张已换成纯值"
    if kept_dyn:
        msg += (f"；{len(kept_dyn)} 张动态数组表保留公式"
                f"（{'、'.join(kept_dyn)}，就地固化没成功，先留着公式）")
    return True, msg


def slice_sheets(src, sheets, out_dir=None, log=None):
    """只留指定 sheet 的副本，**公式和缓存值原样保留**。

    用途和 build() 不一样：build 是「发给别人看」的值化版，这个是给程序
    「快速读一张表」用的。成品表里受理那张常有 6 万多行、整本 6~10 MB，
    openpyxl 全量加载要 20 多秒；把无关 sheet 裁掉后只剩几十 KB，秒开。

    :return: 副本路径（调用方负责删）
    """
    want = [str(s).strip() for s in (sheets or []) if str(s).strip()]
    if not want:
        raise SendBookError("没有指定要保留的 sheet")
    try:
        with zipfile.ZipFile(src) as zf:
            entries = [(i.filename, zf.read(i.filename))
                       for i in zf.infolist() if not i.is_dir()]
            infos = _sheets(zf)
    except (OSError, zipfile.BadZipFile) as e:
        raise SendBookError(f"打不开成品表：{e}")

    have = [s["name"] for s in infos]
    keep = [n for n in have if n in set(want)]
    if not keep:
        raise SendBookError(
            f"成品表里没有这些 sheet：{'、'.join(want)}（现有：{'、'.join(have)}）")
    drop = set(have) - set(keep)
    drop_parts = {s["part"] for s in infos if s["name"] in drop}
    drop_rids = {s["rid"] for s in infos if s["name"] in drop}

    out_entries = []
    for name, blob in entries:
        if name in drop_parts or name == _CALC:
            continue
        if name == _WB:
            xml = blob.decode("utf-8", "surrogatepass")
            xml = _SHEET_TAG.sub(
                lambda m: "" if _attr(m.group(0), "name") in drop else
                m.group(0), xml)
            # definedNames 的 localSheetId 是下标，删 sheet 后会错位，
            # openpyxl 会刷一屏 "Defined names ... cannot be located"
            xml = _DEFINED_NAMES.sub("", xml)
            xml = _ACTIVE_TAB.sub(r"\g<1>0\g<2>", xml, count=1)
            blob = xml.encode("utf-8", "surrogatepass")
        elif name == _WB_RELS:
            xml = blob.decode("utf-8", "surrogatepass")
            xml = _REL_TAG.sub(
                lambda m: "" if (_attr(m.group(0), "Id") in drop_rids
                                 or "calcChain" in m.group(0)) else m.group(0),
                xml)
            blob = xml.encode("utf-8", "surrogatepass")
        elif name == _CT:
            xml = blob.decode("utf-8", "surrogatepass")
            xml = _OVERRIDE_TAG.sub(
                lambda m: "" if (
                    _attr(m.group(0), "PartName").lstrip("/") in drop_parts
                    or "calcChain" in m.group(0)) else m.group(0), xml)
            blob = xml.encode("utf-8", "surrogatepass")
        out_entries.append((name, blob))

    out_dir = out_dir or _work_dir()
    os.makedirs(out_dir, exist_ok=True)
    dst = os.path.join(out_dir, f"slice-{os.getpid()}-{int(time.time() * 1000)}-"
                                f"{os.path.basename(src)}")
    try:
        with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zo:
            for name, blob in out_entries:
                zo.writestr(name, blob)
    except OSError as e:
        raise SendBookError(f"裁剪副本写不出来：{e}")
    if log:
        log(f"（为快速读取已裁出 {len(keep)} 张 sheet：{'、'.join(keep)}，"
            f"{os.path.getsize(src) / 1024 / 1024:.1f} MB → "
            f"{os.path.getsize(dst) / 1024:.0f} KB）")
    return dst


def prepare(path, book, log=print):
    """按配置决定发什么。返回 (要发的文件路径, 需要事后删的临时文件列表)。

    book 结构：{"mode": "original"|"picked", "sheets": [...], "suffix": "...",
               "static_only": True}
      · mode != picked（默认 original）→ 原样发成品表
      · 没选 sheet                      → 原样发成品表（日志提示一句）
      · static_only（默认开）           → 成品表里同时有「X」和「X_静态」时，
                                         发的那份只留静态表、去掉 X
                                         （两张内容重复，留静态表才读得出全部行）
    """
    book = book if isinstance(book, dict) else {}
    mode = str(book.get("mode") or "original").strip().lower()
    if not path:
        return path, []
    suffix = str(book.get("suffix") or DEFAULT_SUFFIX)
    static_only = _truthy(book.get("static_only"), True)

    names = list_sheets(path)
    pairs = static_pairs(names) if static_only else {}

    if mode != "picked":
        if not pairs:
            return path, []
        # 原表照发，只是把「有静态表的那几张原表」摘掉（内容重复）
        want = [n for n in names if n not in pairs]
        log(f"[发送表] 捡到 {len(pairs)} 张静态表，发送版里用静态表、"
            f"去掉带公式的那张：" + "、".join(f"{s}→{t}" for s, t in pairs.items()))
        try:
            # 文件名保持原样（群里看到的还是那个名字，只是少了一张重复表）
            return _build_and_note(path, want, log, "")
        except SendBookError as e:
            # 「发原表」是保底行为：挑表/值化出错就整本照发，不能因此不发
            log(f"[发送表] 生成「只留静态表」的发送版失败（{e}）→ 这次发整本原表")
            return str(path), []

    sheets = [str(s).strip() for s in (book.get("sheets") or [])
              if str(s).strip()]
    if not sheets:
        log("[发送表] 选了「发送精选表」但一张 sheet 都没挑，这次还是发原表")
        return str(path), []
    if static_only:
        sheets = pick_static_only(sheets, pairs, log=log)
        # 用户勾的是静态表 → 也是这一份，没有原表可换
    log(f"[发送表] 按设置生成发送专用表：只留 "
        f"{'、'.join(sheets)}，并值化（去掉公式只留结果）")
    return _build_and_note(path, sheets, log, suffix)


def _build_and_note(path, sheets, log, suffix):
    dst = build(path, sheets, log=log, suffix=suffix)
    return dst, [dst]


def cleanup(paths):
    """删掉这一次生成的发送版（原成品表不动）。"""
    for p in (paths or []):
        try:
            if p and os.path.isfile(p):
                os.remove(p)
        except OSError:
            pass


@contextlib.contextmanager
def sending(path, book, log=print):
    """用发：``with send_book.sending(out, cfg["send_book"], log) as p:``

    按设置挑好 sheet / 值化，把要发的路径交给 with 块；块退出时把这次
    生成的临时文件删掉（原成品表永远不动）。没开精选表时原样透传。
    """
    new, tmps = prepare(path, book, log=log)
    try:
        yield new
    finally:
        cleanup(tmps)
