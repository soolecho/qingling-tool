"""
把「上传服务器放不下」的成品表瘦身 / 拆分，供微信群发文件用。

背景：内部微信接口的 /File/Upload/wxwork 是一层 MinIO，单对象默认上限
10MB。实测成品表（10919 行 × 119 列）有 14.4MB，直接传会 501：

    MinIO API responded with message=Your proposed upload exceeds
    the maximum allowed object size of 10485760 bytes.

这里按两步逐级降体积：
  1. 原样（没超上限就直接传，什么都不动）
  2. **值化**：Excel 重算一遍后，把公式换成算出来的值（去掉 <f> 只留 <v>）。
     样式、合并单元格、条件格式、批注、图片全都不动 —— 只是不再有公式。
  值化后还超上限就**不发**，只记一行日志（拆成几份看着不方便，用户不要）。
  split_by_rows 留着备用，只有显式 allow_split=True 才走。

纯标准库（zipfile + re），不依赖 Excel / openpyxl，定时子进程也能用。
"""

import math
import os
import re
import shutil
import tempfile
import zipfile

# 单个 xlsx 里最大那张表，行切分时只动它
_ROW_RE = re.compile(r"<row\b[^>]*?(?:/>|>.*?</row>)", re.S)
_F_RE = re.compile(r"<f\b[^>]*/>|<f\b[^>]*>.*?</f>", re.S)
_DIM_RE = re.compile(r'(<dimension ref=")[^"]*(")')
_ROW_TAG_R = re.compile(r'^(<row\b[^>]*?\br=")\d+(")')
_CELL_R = re.compile(r'\br="([A-Z]{1,3})\d+"')
_MERGE_RE = re.compile(r'<mergeCell ref="([A-Z]{1,3})(\d+):([A-Z]{1,3})(\d+)"/>')
_MINIO_MAX_RE = re.compile(r"maximum allowed object size of (\d+) bytes")
# 「这个格子有算出来的值」：<v>非空内容</v>，<v/> 和 <v></v> 都算空
_HAS_VALUE = re.compile(r"<v>\s*[^<\s][^<]*</v>")


class SlimError(Exception):
    pass


class TooLargeError(SlimError):
    """值化完还是超过服务器上限。上层据此决定「跳过不发」，不再拆分。"""

    def __init__(self, message, size=0, limit=0):
        super().__init__(message)
        self.size = size
        self.limit = limit


# ------------------------------------------------------------------ 小工具

def fmt_mb(n):
    return f"{n / 1024 / 1024:.2f} MB"


def limit_from_error(msg):
    """从接口报错里抠出服务端上限（拿不到就返回 None）。"""
    m = _MINIO_MAX_RE.search(str(msg or ""))
    return int(m.group(1)) if m else None


def _sheet_parts(zf):
    return [n for n in zf.namelist()
            if re.match(r"xl/worksheets/sheet\d+\.xml$", n)]


def _read(zf, name):
    with zf.open(name) as f:
        return f.read().decode("utf-8", "surrogatepass")


def _write_zip(dst, entries, log=None):
    """entries: [(name, bytes)]，统一用最高压缩级别写回。"""
    os.makedirs(os.path.dirname(os.path.abspath(dst)), exist_ok=True)
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED,
                         compresslevel=9) as zo:
        for name, blob in entries:
            zo.writestr(name, blob)
    return dst


def _drop_calc_chain(entries):
    """公式换成了值，calcChain 就是多余的，留着 Excel 会提示修复。"""
    out = []
    for name, blob in entries:
        if name == "xl/calcChain.xml":
            continue
        if name == "xl/_rels/workbook.xml.rels":
            blob = re.sub(rb'<Relationship[^>]*calcChain[^>]*/>', b"", blob)
        elif name == "[Content_Types].xml":
            blob = re.sub(rb'<Override[^>]*calcChain[^>]*/>', b"", blob)
        out.append((name, blob))
    return out


# ------------------------------------------------------------------ 1. 值化

def strip_formulas(src, dst=None, log=print):
    """公式 → 值。要求 src 已经有计算结果（先跑 xlsx_recalc）。

    返回 dst 路径；没有缓存值（会被算成一片空白）时抛 SlimError。
    """
    dst = dst or os.path.join(
        tempfile.gettempdir(), "qingling-work",
        f"slim-{os.path.basename(src)}")
    os.makedirs(os.path.dirname(dst), exist_ok=True)
    with zipfile.ZipFile(src) as zf:
        entries = [(i.filename, zf.read(i.filename))
                   for i in zf.infolist() if not i.is_dir()]
        sheets = _sheet_parts(zf)

    total_f = blank_f = 0
    new_entries = []
    for name, blob in entries:
        if name in sheets:
            xml = blob.decode("utf-8", "surrogatepass")
            # 有公式但没算出值的格子：值化后就是空白，先数一下。
            # 注意 Excel 对「结果为空」的公式写的是 <v/> 或 <v></v>，
            # 这种也算没值。
            for m in re.finditer(r"<c\b[^>]*>(.*?)</c>", xml, re.S):
                body = m.group(1)
                if "<f" in body:
                    total_f += 1
                    if not _HAS_VALUE.search(body):
                        blank_f += 1
            xml = _F_RE.sub("", xml)
            blob = xml.encode("utf-8", "surrogatepass")
        new_entries.append((name, blob))

    if total_f and blank_f / total_f > 0.05:
        raise SlimError(
            f"表里 {total_f} 个公式有 {blank_f} 个还没算出值，"
            f"直接值化会变成空白（需要先用 Excel 重算一遍）")

    _write_zip(dst, _drop_calc_chain(new_entries))
    before, after = os.path.getsize(src), os.path.getsize(dst)
    log(f"[瘦身] 值化（公式→结果，样式/合并/条件格式不动）："
        f"{fmt_mb(before)} → {fmt_mb(after)}")
    return dst


# ------------------------------------------------------------------ 2. 按行拆分

def _pick_split_sheet(entries):
    """返回行数最多的那张 sheet 的部件名。"""
    best, best_rows = None, -1
    for name, blob in entries:
        if not re.match(r"xl/worksheets/sheet\d+\.xml$", name):
            continue
        n = blob.count(b"<row ")
        if n > best_rows:
            best, best_rows = name, n
    return best, max(best_rows, 0)


def _renumber(row_xml, new_row):
    x = _ROW_TAG_R.sub(rf'\g<1>{new_row}\g<2>', row_xml, count=1)
    return _CELL_R.sub(lambda m: f'r="{m.group(1)}{new_row}"', x)


def _adjust_dim(xml, last_col, last_row):
    return _DIM_RE.sub(rf'\g<1>A1:{last_col}{last_row}\g<2>', xml, count=1)


def _keep_header_merges(xml, header_rows):
    """行号重排后，只保留表头区的合并单元格（数据区合并已无法对齐）。"""
    def keep(m):
        r1 = int(m.group(2))
        return m.group(0) if r1 <= header_rows else ""
    return _MERGE_RE.sub(keep, xml)


def split_by_rows(src, limit, log=print, max_parts=8):
    """把 src 按行拆成若干份，每份尽量小于 limit。返回文件路径列表。"""
    size = os.path.getsize(src)
    parts = max(2, min(max_parts, math.ceil(size / max(limit, 1) / 0.92)))
    out_dir = os.path.dirname(os.path.abspath(src))
    stem, ext = os.path.splitext(os.path.basename(src))
    # 去掉瘦身副本自带的前缀，别让用户看到 slim-xxx（第1-2部分）.xlsx
    stem = re.sub(r"^slim-", "", stem)

    with zipfile.ZipFile(src) as zf:
        entries = [(i.filename, zf.read(i.filename))
                   for i in zf.infolist() if not i.is_dir()]
    target, _ = _pick_split_sheet(entries)
    if not target:
        raise SlimError("找不到可拆分的工作表")

    idx = [i for i, (n, _) in enumerate(entries) if n == target][0]
    xml = entries[idx][1].decode("utf-8", "surrogatepass")
    m = re.search(r"(<sheetData[^>]*>)(.*?)(</sheetData>)", xml, re.S)
    if not m:
        raise SlimError("工作表结构看不懂（没有 sheetData）")
    head, rows_xml, tail = xml[:m.start()], m.group(2), xml[m.end():]
    open_tag, close_tag = m.group(1), m.group(3)

    rows = _ROW_RE.findall(rows_xml)
    if len(rows) < 3:
        raise SlimError(f"表里只有 {len(rows)} 行，拆不动")

    header_rows = 1
    header = rows[:header_rows]
    data = rows[header_rows:]
    chunk = math.ceil(len(data) / parts)
    # 最后一列：从任意一行取，用于改 dimension
    last_col = "A"
    mcell = _CELL_R.search(data[0]) if data else None
    if mcell:
        last_col = mcell.group(1)

    outs = []
    for i in range(parts):
        seg = data[i * chunk:(i + 1) * chunk]
        if not seg:
            continue
        new_rows = []
        for j, r in enumerate(header):
            new_rows.append(r)                       # 表头原样（第 1 行）
        for j, r in enumerate(seg):
            new_rows.append(_renumber(r, header_rows + j + 1))
        new_xml = head + open_tag + "".join(new_rows) + close_tag + tail
        new_xml = _adjust_dim(new_xml, last_col, header_rows + len(seg))
        new_xml = _keep_header_merges(new_xml, header_rows)

        name = f"{stem}（第{i + 1}-{parts}部分）{ext}"
        dst = os.path.join(out_dir, name)
        ents = list(entries)
        ents[idx] = (target, new_xml.encode("utf-8", "surrogatepass"))
        _write_zip(dst, _drop_calc_chain(ents))
        outs.append(dst)
        log(f"[瘦身] 拆分第 {i + 1}/{parts} 份：{name}"
            f"（{len(seg)} 行，{fmt_mb(os.path.getsize(dst))}）")
    return outs


# ------------------------------------------------------------------ 总入口

def prepare_for_upload(path, limit, log=print, cached=None, allow_split=False):
    """返回「要依次上传的文件列表」。没超上限就原样返回 [path]。

    值化后仍超上限时：allow_split=False（默认）抛 TooLargeError，由上层跳过
    不发；allow_split=True 才拆成几份返回（保留给将来的特殊场景）。
    """
    path = str(path or "")
    if not os.path.isfile(path):
        raise SlimError(f"要上传的文件不存在：{path}")
    size = os.path.getsize(path)
    if not limit or size <= limit:
        return [path]
    log(f"[瘦身] {os.path.basename(path)} 有 {fmt_mb(size)}，"
        f"超过服务器单文件上限 {fmt_mb(limit)}，先瘦身…")
    if not path.lower().endswith((".xlsx", ".xlsm")):
        raise SlimError(
            f"{os.path.basename(path)} 有 {fmt_mb(size)}，超过上限"
            f" {fmt_mb(limit)}，这种格式不能自动瘦身")

    base = cached
    if not base:
        try:
            import xlsx_recalc
            ok, why, c = xlsx_recalc.prepare_cached(path, log=log)
            base = c if ok else None
            if not ok:
                log(f"[瘦身] 重算没成功（{why}），试试直接用现有值")
                base = path
        except Exception as e:
            log(f"[瘦身] 重算不可用（{e}），试试直接用现有值")
            base = path

    try:
        slim = strip_formulas(base, log=log)
    except SlimError as e:
        raise SlimError(
            f"{os.path.basename(path)} 有 {fmt_mb(size)}，超过服务器上限"
            f" {fmt_mb(limit)}；自动瘦身也做不到（{e}）。"
            f"要么让运维把这个 MinIO 的单对象上限调大，"
            f"要么手工拆成小一点的表。")
    finally:
        # 重算出来的本地副本用完就删（原成品表不动）
        if base and base != path:
            try:
                import xlsx_recalc
                xlsx_recalc.drop_copy(base, path)
            except Exception:
                pass
    left = os.path.getsize(slim)
    if left <= limit:
        log(f"[瘦身] 值化后 {fmt_mb(left)}，在上限 {fmt_mb(limit)} 以内，可以发")
        return [slim]
    if not allow_split:
        # 不拆分：拆出来的「第1部分/第2部分」看着不方便，直接不发
        cleanup([slim], keep=(path,))
        raise TooLargeError(
            f"{os.path.basename(path)} 有 {fmt_mb(size)}，值化后 {fmt_mb(left)}，"
            f"仍超过服务器单文件上限 {fmt_mb(limit)}", left, limit)
    parts = split_by_rows(slim, limit, log=log)
    for p in parts:
        if os.path.getsize(p) > limit:
            log(f"[瘦身] 警告：{os.path.basename(p)} 仍有 "
                f"{fmt_mb(os.path.getsize(p))}，可能还是会被服务器拒收")
    return parts


def cleanup(paths, keep=()):
    """删掉瘦身/拆分产生的临时文件（原成品表永远不删）。"""
    keep = {os.path.abspath(p) for p in keep}
    for p in paths or []:
        try:
            ap = os.path.abspath(p)
            if ap in keep:
                continue
            if os.path.basename(ap).startswith(("slim-",)) or "部分" in ap:
                os.remove(ap)
        except OSError:
            pass
