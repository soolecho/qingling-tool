# -*- coding: utf-8 -*-
"""
公式缓存值补算（recalc）。

问题背景
--------
成品表由「XML 引擎」直写时速度很快（4000 行约 25 秒，不用开 Excel），
但写出来的公式单元格只有 `<f>公式</f>`，**没有 `<v>计算结果</v>`**。
Excel/WPS 打开时会自己算一遍，所以人看着是正常的；
可 openpyxl 用 `data_only=True` 读这种文件，公式格一律返回 None，
于是「上传明道云」读到的就是空白，那些列整列都不上去。

（用「Excel 引擎」生成时公式是 Excel 算的，缓存值天然存在，没有这个问题。）

解决办法
--------
上传前先扫一遍 sheet XML，数「有公式但没有 <v>」的单元格；
有缺的就把文件复制到 %TEMP% 里，用 Excel/WPS 打开 → 全量重算 → 保存，
再把带缓存值的文件搬回原位。这样 openpyxl 就能读到值了。

复制到 %TEMP% 是为了避开网络盘/下载目录的「受保护视图」——从网络位置
直接打开时 Excel 会停在受保护视图里，宏和 COM 操作都不生效。
"""
import os
import re
import shutil
import tempfile
import threading
import time
import zipfile
from xml.sax.saxutils import unescape as _xml_unescape

# 逐个单元格判断：里面有 <f> 但**没有带内容的 <v>值</v>** 就算「没算过」。
#
# 这里有三种写法必须同时认，否则会误判（都踩过）：
#   1. 普通公式：      <c r="A2"><f>IF(...)</f><v>红黄单</v></c>
#   2. 共享公式主体：  <c r="A2"><f t="shared" ref="A2:A9" si="0">..</f><v>..</v></c>
#   3. 共享公式跟随行：<c r="A3"><f t="shared" si="0"/><v>..</v></c>   ← 自闭合的 <f/>
#   还有 openpyxl 的占位：<c r="B2"><f>1+1</f><v /></c>               ← 空 v，不算结果
# 只按 `</f>\s*<v>` 匹配会把第 3 种全判成「没值」，Excel 重算完仍报 9 万多个缺失。
#
# 性能：15MB 的表用「整篇 cell 正则」要几十秒（回溯爆炸）。改成先按 <row> 切行
# 再按 </c> 切单元格，每片都很小，2 秒内扫完。
_HAS_VALUE_RE = re.compile(r"<v(?:\s[^>]*)?>\s*([^<]*?)\s*</v>")


def count_formula_no_cache(path, log=None):
    """返回「有公式但没有缓存值」的单元格数量。0 表示不用重算。

    直接扫 zip 里的 sheet XML，比用 openpyxl 逐个读快得多（15MB 约 2 秒）。
    """
    total = cached = 0
    try:
        with zipfile.ZipFile(path) as z:
            for name in z.namelist():
                if not (name.startswith("xl/worksheets/sheet")
                        and name.endswith(".xml")):
                    continue
                xml = z.read(name).decode("utf-8", "ignore")
                if "<f" not in xml:          # 整张表没公式，直接跳过
                    continue
                for row in xml.split("<row"):
                    if "<f" not in row:      # 这一行没公式
                        continue
                    for cell in row.split("</c>"):
                        if "<f" not in cell:
                            continue
                        total += 1
                        v = _HAS_VALUE_RE.search(cell)
                        if v and v.group(1):
                            cached += 1
                        elif v and 't="str"' in cell:
                            # 字符串公式算出来是空串（IF(...,"") / VLOOKUP 查不到）。
                            # WPS 会写成 t="str" + <v></v> —— 这是**算过了**，
                            # 值就是空，不能算「没算」。以前这里没认，于是每次
                            # 上传都误判 3500 个格子没值、白重算三轮。
                            cached += 1
    except (zipfile.BadZipFile, OSError) as e:
        if log:
            log(f"扫描公式缓存值时出错（跳过重算）：{e}")
        return 0
    return max(0, total - cached)


def _recalc_with_excel(path, log=print, timeout=600, read_sheets=None,
                       values_out=None, arrays=None):
    """用 Excel（没有就 WPS）打开→重算→保存。返回 (ok, msg)。

    ``read_sheets`` 不为空时，重算完顺手把这些表的结果读出来放进
    ``values_out``（{sheet: 二维值}）—— 一次开会话干两件事，省一次启动。

    ``arrays`` 是 ``find_array_anchors()`` 的结果：这些「一格数组公式」会先
    展开成传统数组公式再重算，否则 WPS 里永远是 #VALUE!。
    """
    try:
        import pythoncom
        import xlwings as xw
    except Exception as e:            # 没装 xlwings/pywin32
        return False, f"缺少 Excel 接口组件：{e}"

    pythoncom.CoInitialize()
    app = None
    wb = None
    killed = {"hit": False}

    def _kill():
        killed["hit"] = True
        try:
            if app is not None:
                app.kill()
        except Exception:
            pass

    timer = threading.Timer(timeout, _kill)
    timer.daemon = True
    timer.start()
    try:
        log("重算：启动 Excel…")
        app = xw.App(visible=False, add_book=False)
        app.display_alerts = False
        app.screen_updating = False
        log(f"重算：打开 {os.path.basename(path)}…")
        wb = app.books.open(path)
        def _full_calc():
            try:
                app.api.CalculateFullRebuild()      # 连依赖一起重算
            except Exception:
                try:
                    app.api.CalculateFull()
                except Exception:
                    pass

        _full_calc()
        if read_sheets:
            # 动态数组表（LET/FILTER）是「一格公式依赖别的公式列」：
            # 第一轮里 FILTER 拿到的可能还是没算完的那一列 → 结果 #VALUE!，
            # 再算两轮就正常了（每轮 1~2 秒，比读出一张空表划算）。
            for _ in range(2):
                try:
                    app.api.CalculateFull()
                except Exception:
                    break
        if arrays:
            # 必须放在读值之前：单格数组公式在这台 WPS 上算出来是 #VALUE!，
            # 展开成 A3:AB2847 这种传统数组公式才算得出来。
            _expand_arrays(wb, app, arrays, log=log)
            _full_calc()
        wb.save()
        if read_sheets:
            _read_sheet_values(wb, read_sheets, values_out, log=log)
        return True, "已重算并写回缓存值"
    except Exception as e:
        if killed["hit"]:
            return False, f"重算超时（{timeout} 秒），已中止"
        return False, f"重算失败：{e}"
    finally:
        timer.cancel()
        for closer in (lambda: wb.close() if wb else None,
                       lambda: app.quit() if app else None):
            try:
                closer()
            except Exception:
                pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def _as_2d(data):
    """xlwings 读回来可能是标量 / 一维 / 二维，统一成 [[...], ...]。"""
    import datetime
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


def trim_tail_rows(data):
    """裁掉尾部的「空壳行」，返回 (新数据, 裁掉的行数)。

    两种都算空壳：

    1. 整行全空 —— 模板里留着上次生成时的几千行格式；
    2. **第一列是空** —— 上一轮的数据被这一轮的结果盖掉后，末尾常剩下一
       两列还有旧值（实测「超五天」表尾部 891 行只在 AC 列剩了个 3），
       整行不算空，但显然不是一行真数据。

    真数据的每一行第一列必有值（区县/工号/单号这类），所以按第一列裁是安全的；
    为防万一把整表裁空，至少保留 2 行（表头）。
    """
    rows = list(data or [])
    cut = len(rows)
    while cut > 0 and all(v in (None, "") for v in rows[cut - 1]):
        cut -= 1
    first = cut
    while first > 0 and (not rows[first - 1]
                         or rows[first - 1][0] in (None, "")):
        first -= 1
    if first >= min(2, cut):
        cut = first
    return rows[:cut], len(rows) - cut


def _read_sheet_values(wb, sheets, values_out, log=None):
    """把指定几张表的**计算结果**读成二维列表。

    动态数组（LET/FILTER）算完以后，值可能只落在左上角那一格、
    也可能整片都算出来了 —— 用 COM 读 UsedRange 拿到的永远是真正
    显示出来的那片，比翻文件里的缓存值可靠。

    尾部全空的行会被裁掉：模板里常留着上次生成的几千行空壳（只有格式没有
    内容），不裁的话整表固化成值后会多出一大片空白行。
    """
    if values_out is None:
        return
    for name in sheets or ():
        try:
            sh = wb.sheets[name]
            try:
                sh.activate()           # 不激活的话 UsedRange 可能只报左上角一格
            except Exception:
                pass
            data = _as_2d(sh.used_range.value)
            data, cut = trim_tail_rows(data)
            if cut and log:
                log(f"  [{name}] 尾部 {cut} 行是空白（模板留下的空壳），已裁掉")
            values_out[name] = data
        except Exception as e:
            if log:
                log(f"读取 [{name}] 的计算结果失败：{e}")


# ---------------------------------------------------------------------------
# 动态数组（LET / FILTER / SORT …）检测
#
# 这类公式是「一个格子带公式，结果溢出到一片区域」。Excel 写 xlsx 时**只把
# 溢出区域左上角那一格的 <v> 值写进文件**，其余格子在 XML 里是空的 <c/>，
# 所以任何按文件读值的工具（openpyxl、值化后发送）都只能拿到一个值。
#
# 遇到「表里明明有数据、读出来却是 0 行」的情况，用它给出明确原因，别让
# 用户以为是程序坏了。
# ---------------------------------------------------------------------------
_DYN_FN = ("_xlfn.LET(", "_xlfn._xlws.FILTER(", "_xlfn.FILTER(",
           "_xlfn._xlws.SORT(", "_xlfn.SORT(", "_xlfn.SORTBY(",
           "_xlfn.UNIQUE(", "_xlfn.SEQUENCE(", "_xlfn.CHOOSECOLS(",
           "_xlfn.CHOOSEROWS(", "_xlfn.TAKE(", "_xlfn.DROP(",
           "_xlfn.XLOOKUP(")
_F_TAG = re.compile(r"<f\b[^>]*>(.*?)</f>", re.S)
_REL_ALL = re.compile(r"<Relationship\b[^>]*/>", re.S)
_SHEET_ALL = re.compile(r"<sheet\b[^>]*/>", re.S)
_CELL_ALL = re.compile(r"<c\b[^>]*?(?:/>|>.*?</c>)", re.S)


def _attr(tag, name):
    m = re.search(r'\b%s="([^"]*)"' % re.escape(name), tag)
    return m.group(1) if m else ""


def _sheet_parts(zf):
    """{zip 里的部件名: sheet 名}，用来把 sheetN.xml 对回人能看懂的名字。"""
    try:
        wb = zf.read("xl/workbook.xml").decode("utf-8", "ignore")
        rels = zf.read("xl/_rels/workbook.xml.rels").decode("utf-8", "ignore")
    except KeyError:
        return {}
    rid2tgt = {}
    for m in _REL_ALL.finditer(rels):
        rid, tgt = _attr(m.group(0), "Id"), _attr(m.group(0), "Target")
        if rid and tgt:
            rid2tgt[rid] = tgt
    out = {}
    for m in _SHEET_ALL.finditer(wb):
        tag = m.group(0)
        name = _attr(tag, "name")
        rid = _attr(tag, "r:id") or _attr(tag, "id")
        tgt = rid2tgt.get(rid, "")
        if not (name and tgt):
            continue
        part = tgt.lstrip("/") if tgt.startswith("/") else "xl/" + tgt.lstrip("./")
        out[part] = name
    return out


def dynamic_sheets(path, log=None):
    """返回 {sheet 名: [公式摘要, ...]}，只列含动态数组公式的 sheet。

    没有动态数组时返回 {}，可以放心当成「有没有问题」的判断依据。
    """
    out = {}
    try:
        with zipfile.ZipFile(path) as zf:
            parts = _sheet_parts(zf)
            for name in zf.namelist():
                if not (name.startswith("xl/worksheets/sheet")
                        and name.endswith(".xml")):
                    continue
                if name not in parts:
                    continue
                xml = zf.read(name).decode("utf-8", "ignore")
                if "_xlfn." not in xml:
                    continue
                hits = []
                for m in _F_TAG.finditer(xml):
                    body = " ".join(m.group(1).split())
                    if any(fn in body for fn in _DYN_FN):
                        hits.append(body[:46] + ("…" if len(body) > 46 else ""))
                if hits:
                    out[parts[name]] = hits
    except (OSError, zipfile.BadZipFile) as e:
        if log:
            log(f"扫描动态数组公式时出错（跳过）：{e}")
        return {}
    return out


def find_array_anchors(path, log=None):
    """找出所有「数组公式」的锚点：{sheet 名: [(单元格, 公式文本), ...]}。

    只挑**动态数组函数**（LET/FILTER/SORT/…）写的那些 —— 普通老式数组公式
    （``{=SUM(A1:A9*B1:B9)}``）本来就是单格一个值，不用管。

    属性长这样（这是关键，两边的差别全在这）：

        <c r="A3" cm="1"><f t="array" ref="A3">_xlfn.LET(…)</f></c>

    ``ref`` 是公式**占用的区域**。单格（``ref="A3"``）意味着「结果只准放一格」，
    动态数组函数要溢出整片就装不下；参考表里是 ``ref="A3:AB2825"``，
    也就是人工选中整片区域按 Ctrl+Shift+Enter 敲成的传统数组公式。
    """
    out = {}
    try:
        with zipfile.ZipFile(path) as zf:
            parts = _sheet_parts(zf)
            for name in zf.namelist():
                if not (name.startswith("xl/worksheets/sheet")
                        and name.endswith(".xml")):
                    continue
                if name not in parts:
                    continue
                xml = zf.read(name).decode("utf-8", "ignore")
                if "_xlfn." not in xml:
                    continue
                hits = []
                for m in _CELL_ALL.finditer(xml):
                    tag = m.group(0)
                    if 't="array"' not in tag or "<f" not in tag:
                        continue
                    ref_cell = _attr(tag, "r")
                    f = _F_TAG.search(tag)
                    if not (ref_cell and f):
                        continue
                    body = f.group(1)
                    if not any(fn in body for fn in _DYN_FN):
                        continue
                    # XML 里引号是 &quot; 实体，要还原成真引号才能当公式用
                    # （saxutils.unescape 默认只认 &amp; &lt; &gt;，引号要自己给）
                    hits.append((ref_cell, _xml_unescape(
                        body, {"&quot;": '"', "&apos;": "'"})))
                if hits:
                    out[parts[name]] = hits
    except (OSError, zipfile.BadZipFile) as e:
        if log:
            log(f"扫描数组公式时出错（跳过）：{e}")
        return {}
    return out


def _num(v):
    """ROWS/COLUMNS 读回来可能是 float，也可能是错误字符串。"""
    if isinstance(v, bool):
        return 0
    if isinstance(v, (int, float)):
        return int(v)
    return 0


def plain_formula(text):
    """把「文件里存的形式」还原成「界面上能输入的形式」。

    xlsx 里存的是 ``_xlfn.LET(_xlpm.源数据,…,_xlfn._xlws.FILTER(…)``：
    ``_xlfn.`` 是「新函数」的标记、``_xlpm.`` 是 LET 的形参名标记。
    这些前缀**只能出现在文件里**，通过 COM 当公式写进去 WPS 会直接报
    「发生意外」（0x800A03EC），一去前缀就正常 —— 实测过。
    """
    t = text[1:] if text.startswith("=") else text
    return (t.replace("_xlfn._xlws.", "")
             .replace("_xlfn.", "")
             .replace("_xlpm.", ""))


def _expand_arrays(wb, app, anchors, log=print, limit=400000):
    """把「单格数组公式」改写成覆盖整片结果的传统数组公式。

    为什么必须这么干
    ----------------
    这台机器上的 WPS **不支持动态数组溢出**：#VALUE! 不是公式写错，而是
    「一格装不下 2845 行 × 28 列」。实测同一个公式：

        ref="A3"        → #VALUE!     （整条公式一次性算，装不下）
        ref="A3:AB2847" → 城阳区/…    （传统数组公式，每格各算各的元素）

    所以先用 ``ROWS(公式)`` / ``COLUMNS(公式)`` 问出结果到底多大（把整条
    公式当参数传进去即可，不用拆解），再按这个尺寸重设 ref。

    参考表能出数据就是因为它 ref 是整片区域；我们生成时只有一格，所以全空。
    """
    import openpyxl.utils as _u
    done = 0

    def _rc(cell):
        row = int("".join(ch for ch in cell if ch.isdigit()) or 0)
        col = _u.column_index_from_string(
            "".join(ch for ch in cell if ch.isalpha()) or "A")
        return row, col

    for sheet, items in (anchors or {}).items():
        try:
            sh = wb.sheets[sheet]
        except Exception:
            continue
        # 左上优先：模板里常见「A3 和 E3 各写了一份」，E3 落在 A3 的结果区里，
        # 先把 A3 展开，E3 自然被覆盖掉；反过来做就是两组数组打架。
        covered = []
        for cell, text in sorted(items, key=lambda it: _rc(it[0])):
            r0, c0 = _rc(cell)
            inside = [c for c in covered
                      if c[0] <= r0 <= c[2] and c[1] <= c0 <= c[3]]
            if inside:
                log(f"  [{sheet}!{cell}] 在 {inside[0][4]} 的结果区里，"
                    f"随它一起算，不用单独展开")
                continue
            # 探测和写入都必须用「界面形式」：带 _xlfn./_xlpm. 前缀 COM 会报错
            body = plain_formula(text)
            try:
                p1 = sh.range("XFD1")
                p2 = sh.range("XFD2")
                p1.formula = "=ROWS(" + body + ")"
                p2.formula = "=COLUMNS(" + body + ")"
                app.api.CalculateFull()
                rows, cols = _num(p1.value), _num(p2.value)
            except Exception as e:
                log(f"⚠ [{sheet}!{cell}] 探测结果尺寸失败（{e}），保持原样")
                continue
            finally:
                for p in ("XFD1", "XFD2"):
                    try:
                        sh.range(p).clear_contents()
                    except Exception:
                        pass
            if rows < 1 or cols < 1:
                log(f"⚠ [{sheet}!{cell}] 公式算不出结果（ROWS/COLUMNS 拿不到数），"
                    f"保持原样")
                continue
            if rows * cols > limit:
                log(f"⚠ [{sheet}!{cell}] 结果有 {rows}×{cols} 格，太大，跳过展开")
                continue
            row0, col0 = _rc(cell)
            ref = "%s:%s%d" % (
                cell,
                _u.get_column_letter(col0 + cols - 1),
                row0 + rows - 1)
            # 结果比原表短时，下面那截上一轮的旧值不在这里清 —— 一张表被
            # 别处引用着时删格子容易出事。改在读值时按「第一列空」裁掉
            # （见 trim_tail_rows），固化成值的时候它自然就不写回去了。
            try:
                try:
                    sh.range(ref).clear_contents()   # 溢出区里有东西会挡住数组
                except Exception:
                    pass
                sh.range(ref).formula_array = "=" + body
                end_row = row0 + rows - 1
                app.api.CalculateFull()
                head = sh.range(cell).value
                done += 1
                covered.append((row0, col0, end_row, col0 + cols - 1, ref))
                log(f"  [{sheet}!{cell}] 按 {rows} 行 × {cols} 列展开成数组公式 → "
                    f"左上角 = {str(head)[:20]}")
            except Exception as e:
                log(f"⚠ [{sheet}!{cell}] 展开成 {ref} 失败（{e}）")
    if done and log:
        log(f"已把 {done} 个动态数组公式展开成传统数组公式"
            f"（本机 WPS 不支持一格溢出，不展开永远是 #VALUE!）")
    return done


def _purge_old(work, hours=24):
    """清掉上次跑崩/被强杀时留下的重算副本，别让临时目录一直堆文件。"""
    try:
        now = time.time()
        for name in os.listdir(work):
            if not name.startswith("recalc-"):
                continue
            p = os.path.join(work, name)
            try:
                if now - os.path.getmtime(p) > hours * 3600:
                    os.remove(p)
            except OSError:
                pass
    except OSError:
        pass


def _work_dir():
    work = os.path.join(tempfile.gettempdir(), "qingling-work")
    try:
        os.makedirs(work, exist_ok=True)
    except OSError:
        work = tempfile.gettempdir()
    return work


def drop_copy(read_path, original_path):
    """读完后清理 prepare_cached() 交出来的临时副本（原文件不删）。"""
    if not read_path or read_path == original_path:
        return
    try:
        if os.path.exists(read_path):
            os.remove(read_path)
    except OSError:
        pass


def prepare_cached(path, log=print, timeout=600, rounds=3, read_sheets=None,
                   values_out=None, force=False):
    """确保 xlsx 里公式都有计算结果，并交出一份「确定带值」的文件路径。

    :param read_sheets: 顺带把这些表的计算结果读进 ``values_out``
                        （只为「动态表静态化」用，省一次开 Excel）
    :param force: 不管有没有缺值都重算一次。动态数组表要靠它 —— 左上角
                  那一格可能存着上一次失败的 #VALUE!，按「有值」判断会
                  直接跳过重算，溢出区永远是空的。
    :return: (ok, msg, read_path)

    read_path 是调用方**应该拿去读数据**的那份文件：

      - 公式本来就有值 → 就是 path 本身
      - 重算成功       → 本地临时副本（**不是** path）
      - 重算失败       → path，同时 ok=False 告诉调用方读出来可能是空

    为什么重算成功后不让调用方直接读 path：

    成品表常常落在 ``Z:\\`` 这类网络盘上，重算是在本地 ``%TEMP%`` 做的，
    ``shutil.copy2`` 搬回去之后**立刻**用 openpyxl 打开，SMB 客户端缓存
    会把旧内容喂回来 —— 于是出现「重算日志说成功、上传上去整列是空」
    的怪现象（L 列 VLOOKUP 尤其明显）。读本地副本可以彻底绕开这一层。

    另一个改动：残留太多时会再算一轮。WPS 偶尔一轮算不干净
    （易失函数、外部引用、计算结果本来就是空串），多轮能把比例压下去。
    """
    missing = count_formula_no_cache(path, log=log)
    if missing == 0 and not force:
        return True, "", path
    if missing:
        log(f"检测到 {missing} 个公式单元格没有计算结果（程序直写 XML 时只写公式、"
            f"不写值），正在用 Excel 重算一次，否则这些列上传明道云会是空的…")
    else:
        log("按要求重算一次（动态数组表要拿到溢出区的最新结果）…")

    work = _work_dir()
    _purge_old(work)
    tmp = os.path.join(
        work, f"recalc-{os.getpid()}-{int(time.time() * 1000)}-"
              f"{os.path.basename(path)}")
    try:
        shutil.copy2(path, tmp)
    except OSError as e:
        return False, f"复制到临时目录失败：{e}", path

    try:
        left = missing
        msg = ""
        # 只有大面积没算上才算失败；实测 13 万个公式正常会剩几百个
        # （TODAY/NOW、外部链接、结果本身是空串），那部分读出来本来就是空。
        limit = max(50, int(missing * 0.3))
        # 只有真要读那几张表时才多传两个参数：老代码/测试里有只认
        # (path, log, timeout) 三个参数的替代实现，别把它们顶掉
        extra_kw = ({"read_sheets": read_sheets, "values_out": values_out}
                    if read_sheets else {})
        anchors = find_array_anchors(tmp)
        if anchors:
            extra_kw["arrays"] = anchors
            log(f"检测到 {sum(len(v) for v in anchors.values())} 个动态数组公式"
                f"（{('、'.join(anchors))[:40]}），重算时会先展开成整片数组公式"
                f"——本机 WPS 不支持一格溢出，不展开会算成 #VALUE!")
        for attempt in range(1, rounds + 1):
            ok, msg = _recalc_with_excel(tmp, log=log, timeout=timeout,
                                         **extra_kw)
            if not ok:
                drop_copy(tmp, path)
                return False, msg, path
            left = count_formula_no_cache(tmp)
            if left <= max(50, int(missing * 0.05)):
                break
            if attempt < rounds:
                log(f"第 {attempt} 轮重算后还有 {left} 个公式没算出值，再算一轮…")

        # 原位置也写一份，用户自己打开成品表时能直接看到值
        try:
            shutil.copy2(tmp, path)
        except OSError as e:
            log(f"提示：重算结果没能写回原文件（{e}），本次上传改用本地副本")

        if left > limit:
            drop_copy(tmp, path)
            return False, (f"重算只补上了一部分（{missing - left}/{missing}），"
                           f"还有 {left} 个公式没值"), path
        if left:
            log(f"提示：还有 {left} 个公式格子没算出值"
                f"（易失函数/外部链接/结果本身为空），这些格子读出来仍是空")
        log(f"重算完成：{missing - left} 个公式结果已写入成品表，现在可以读到值了")
        return True, msg, tmp
    except Exception as e:
        drop_copy(tmp, path)
        raise e


def ensure_cached_values(path, log=print, timeout=600):
    """确保 xlsx 里公式都有计算结果（缓存值）。

    :return: (ok, msg)。ok=False 只表示「没能补上」，调用方仍可继续，
             但要提醒用户这些公式列会读成空。

    注意：这个入口只是给「不需要读数据」的场景用的，它会顺手把临时副本
    删掉。真正要读表内容的调用方请用 prepare_cached()。
    """
    ok, msg, extra = prepare_cached(path, log=log, timeout=timeout)
    drop_copy(extra, path)
    return ok, msg
