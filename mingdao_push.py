# -*- coding: utf-8 -*-
"""
明道云上传：把生成表里的内容按「选中的字段」增量写到工作表
==========================================================
两种模式（界面「上传内容」两个标签页 / config.mingdao.mode）：

1. summary（汇总上传）
   从成品表读几个汇总单元格（summary_cells），按 field_map 映射成
   controlId，按关键字段 upsert **一行**（每日通报一条记录）。

2. detail（明细上传）
   把成品表某个 sheet 的数据按行读出来，用 col_map（源列名→controlId）
   映射，按关键字段判断「有则改、无则增」，批量写。
   注意：只上传 col_map 里选中的字段，不是全表；公式列若无缓存值会被跳过。

两种模式都只写行里配了的字段，明道云上该行其他字段（包括别人手填的）不受影响。
"""

import os
import re
from datetime import datetime

import row_filter
from mingdao_client import MingdaoClient, MingdaoError, format_value, norm_key


def _truthy(value, default=False):
    """配置里的布尔值可能存成字符串 "0"/"false"/""，别直接用 str(v) 判。

    ``default``：配置里压根没这个键（None）时算真还是算假。
    """
    if isinstance(value, bool):
        return value
    if value is None:
        return default
    if isinstance(value, (int, float)):
        return value != 0
    return str(value).strip().lower() in ("1", "true", "yes", "on", "y", "t")


def make_client(md_cfg):
    """
    按配置造客户端：界面内联的 base_url/app_key/secret_key 优先，
    没有就回落到接口配置文件（mingdao_config.json）。

    任务里的 trigger_workflow（写入触发明道云工作流）是**每个上传目标一份**，
    无论授权来自界面还是配置文件，都以这个目标自己的设置为准。
    """
    md_cfg = md_cfg or {}
    if (md_cfg.get("app_key") or "").strip():
        md = MingdaoClient.from_dict(md_cfg)
    else:
        path = md_cfg.get("config_path") or "mingdao_config.json"
        if not os.path.exists(path):
            raise MingdaoError(
                f"没有可用的明道云授权：界面里填 AppKey 和签名密钥，"
                f"或提供接口配置文件 {path}")
        md = MingdaoClient.from_config(path)
    if "trigger_workflow" in md_cfg:
        md.trigger_workflow = _truthy(md_cfg.get("trigger_workflow"))
    return md


def _pick_key_name(md_cfg, mapping):
    """从映射里挑出「关键字段」对应的源列名。"""
    key_cid = (md_cfg.get("key_control_id") or "").strip()
    if key_cid:
        for src_name, cid in mapping.items():
            if cid == key_cid:
                return src_name
    return next(iter(mapping), None)


def _resolve_key_src(md, md_cfg, worksheet_id, mapping, log=print,
                     extra_sources=()):
    """定下「哪一列当判重列」，定不下来就报错 —— 绝不悄悄换一列。

    为什么不能悄悄换：以前 key_control_id 在映射里找不到时，直接拿「映射第一列」
    顶替。日志里照样打印「判重列 [工单编号]」，看着一点问题没有，可实际发给
    服务端判重的是另一个 controlId（甚至空串）—— 读回来 0 行，于是每次跑都
    当成全新数据整批新增。现场就是这么滚出 2845 → 5690 的。

    顺序：① 映射里有列指向这个 controlId → 用它；② 没有就按「字段名」再对一次
    （关键字段可能是刚自动新建的，controlId 换过了）；③ 还不行 → 报错说清怎么修。

    ``extra_sources``：还没对上 controlId、但会「按列名新建字段」的源列
    （明细表里下拉留空的那批，见 detail.auto_cols）。这种列在上传前还没
    controlId，只能靠字段名认，所以放在第 ② 步一起比。
    """
    key_cid = (md_cfg.get("key_control_id") or "").strip()
    extra = [str(c) for c in (extra_sources or ()) if str(c).strip()
             and c not in mapping]
    if key_cid:
        for src_name, cid in mapping.items():
            if cid == key_cid:
                return src_name
        # ② 按字段名兜一次（重名/重建过字段时 controlId 会变）
        err = ""
        try:
            import md_field_match as mfm
            name = next((f.get("name") for f in
                         md.get_worksheet_fields(worksheet_id)
                         if f.get("control_id") == key_cid), "")
            if name:
                n = mfm.normalize(name)
                for src_name in list(mapping) + extra:
                    if mfm.normalize(_base_name(src_name)) == n:
                        if log:
                            log(f"提示：关键字段「{name}」按名字对上了源列 "
                                f"[{src_name}]")
                        return src_name
        except Exception as e:
            err = str(e)
        raise MingdaoError(
            f"关键字段（判重列）和列映射对不上，先别传。\n"
            f"任务里记的关键字段 controlId = {key_cid}，"
            f"但列映射里没有任何一列指向它，按字段名也没在要传的列里找到。"
            + (f"\n（读工作表字段时出错，字段名没法比：{err}）" if err else "")
            + f"\n\n"
            f"常见原因（按可能性排）：\n"
            f"· 换过工作表、复制过上传目标、重新「按表头自动匹配」之后，"
            f"关键字段还留着上一张表的；\n"
            f"· 关键字段那一列根本没加进「明细上传」的列里（或列名和明道云"
            f"字段名不一致、又没选下拉）。\n\n"
            f"要传的列：{'、'.join(list(mapping) + extra[:15]) or '（一列都没有）'}\n"
            f"回程序 ④ 明道云 → ③ 上传内容 → 明细上传，把「关键字段（判重）」"
            f"下拉重新选一次，确认它对应的那一列在下面的映射表里，保存任务再跑。\n"
            f"不然后面判重全落空，每跑一次就往明道云多灌一整批重复行。")
    first = next(iter(mapping), None) or (extra[0] if extra else None)
    if log and first:
        log(f"⚠ 没设关键字段（判重列），临时按映射第一列 [{first}] 判重。"
            f"一旦这列的值有重复，就会漏判 —— 建议去「关键字段」里选一列。")
    return first


# ---------------------------------------------------------------- 汇总模式

def push_summary(md_cfg, output_xlsx, log=print, cached=None):
    """读汇总单元格 → upsert 一行。返回提示文本。

    ``cached``：已经重算好的本地副本路径（多段上传时由 push_stages 统一
    准备一次，避免每段都把 13 万个公式重算一遍）。
    """
    field_map = md_cfg.get("field_map") or {}
    summary_cells = md_cfg.get("summary_cells") or {}
    worksheet_id = (md_cfg.get("worksheet_id") or "").strip()
    if not worksheet_id:
        raise MingdaoError("未选择目标工作表")
    if not field_map or not summary_cells:
        raise MingdaoError(
            "汇总上传需要「上传字段对照」里至少配一个字段和它对应的单元格")

    import openpyxl
    import xlsx_recalc
    # 拿一份「确定带计算结果」的文件来读：成品表在网络盘上时，
    # 重算完搬回去再打开可能读到旧缓存，公式列整列是空。
    own_copy = not cached
    if cached:
        src, ok, why = cached, True, ""
    else:
        ok, why, src = xlsx_recalc.prepare_cached(output_xlsx, log=log)
    if not ok:
        log(f"警告：{why} —— 公式列读不到值会写成空。"
            f"可以先手动用 Excel 打开成品表另存一次再上传，"
            f"或把写入引擎换成「Excel」（Excel 算过的公式自带结果）")
    wb = None
    try:
        wb = openpyxl.load_workbook(src, data_only=True)
        values = {}
        for name, cell in summary_cells.items():
            if not cell:
                continue
            sheet, _, coord = str(cell).partition("!")
            if not coord:                 # 只写了 A1 没写 sheet → 用第一个
                sheet, coord = wb.sheetnames[0], cell
            try:
                values[name] = wb[sheet][coord.strip()].value
            except KeyError:
                raise MingdaoError(f"成品表里没有 sheet [{sheet}]（字段 {name}）")
    finally:
        if wb is not None:
            wb.close()
        if own_copy:
            xlsx_recalc.drop_copy(src, output_xlsx)

    blank = [n for n, v in values.items() if v in (None, "")]
    if blank:
        log(f"提示：这些字段的单元格读不到值 {blank} —— 若该格是公式，"
            f"成品由 XML 引擎写入时没有缓存值，可用 Excel/WPS 打开另存一次"
            f"再上传，或改指向普通数值格")

    md = make_client(md_cfg)
    controls = [{"controlId": cid, "value": values.get(name)}
                for name, cid in field_map.items() if name in values]
    key_name = _pick_key_name(md_cfg, field_map) or next(iter(summary_cells), None)
    key_value = values.get(key_name)
    key_cid = (md_cfg.get("key_control_id")
               or field_map.get(key_name, "")).strip()
    log(f"汇总上传 → worksheet={worksheet_id} 关键字段={key_cid} "
        f"关键值={key_value} 字段数={len(controls)}")
    if not key_cid:
        raise MingdaoError("未设置关键字段（判重字段）")
    action, _resp = md.upsert_row(worksheet_id, key_cid, key_value, controls)
    return f"汇总上传完成（{action}）：关键值 {key_value}，{len(controls)} 个字段"


# ---------------------------------------------------------------- 明细模式

def ensure_fields(md, worksheet_id, cols, records, log=print):
    """
    确保这些源列在明道云上有对应字段：已有（同名/别名/规范化同名）就直接用，
    没有就按这一列的真实数据推断类型新建一个。

    :return: (mapping, created)
             mapping = {列名: controlId}
             created = [(列名, 类型说明)]
    """
    import md_field_match as mfm

    cols = [str(c).strip() for c in (cols or []) if str(c).strip()]
    if not cols:
        return {}, []

    def by_norm(fields):
        m = {}
        for f in fields:
            for key in (f.get("name"), f.get("alias")):
                n = mfm.normalize(key) if key else ""
                if n and n not in m:
                    m[n] = f["control_id"]
        return m

    fields = md.get_worksheet_fields(worksheet_id, refresh=True)
    index = by_norm(fields)

    mapping, pending = {}, []
    for c in cols:
        # 列名可能是「表头名@列字母」（重名列钉住具体一列）—— 那个 @L
        # 只是给我们读表用的，不能拿去当明道云字段名，否则会新建出一个
        # 叫「装维人员姓名@L」的字段。
        base = _base_name(c)
        cid = index.get(mfm.normalize(base))
        if cid:
            mapping[c] = cid
            continue
        spec = mfm.guess_field_spec(base, [rec.get(c) for rec in records])
        pending.append((c, spec))
        log(f"字段不存在，将新建：[{spec['name']}]"
            f"（{mfm.describe_spec(spec)}）")

    if not pending:
        return mapping, []

    md.add_fields(worksheet_id, [s for _c, s in pending], log=log)
    index = by_norm(md.get_worksheet_fields(worksheet_id, refresh=True))
    created = []
    for col, spec in pending:
        cid = index.get(mfm.normalize(spec["name"]))
        if cid:
            mapping[col] = cid          # 用源列名做键，和 col_map 对得上
            created.append((spec["name"], mfm.describe_spec(spec)))
        else:
            log(f"警告：新建后仍找不到字段 [{spec['name']}]，这一列先跳过")
    if created:
        log("已新建字段：" + "、".join(f"{n}（{t}）" for n, t in created))
    return mapping, created


_PIN_RE = re.compile(r"^[A-Za-z]{1,3}$")


def _base_name(col):
    """去掉「@列字母」后缀，拿到表头原名。"""
    base, at, pin = str(col).rpartition("@")
    if at and base and _PIN_RE.match(pin):
        return base
    return str(col)


def _is_pinned(col):
    """是不是写成了「列名@列字母」钉死某一列。"""
    base, at, pin = str(col).rpartition("@")
    return bool(at and base and _PIN_RE.match(pin))


def _resolve_col(by_name, name):
    """表头名 → 列号；找不到返回 0。

    重名时取**最左边**那列（成品表 A~L 是公式算出来的结论列，右边的同名列
    一般是源数据原样带过来的）。想指定另一列可以写成「列名@列字母」，
    例如 ``装维人员姓名@BQ``。
    """
    from openpyxl.utils import column_index_from_string
    cols = by_name.get(str(name)) or []
    if _is_pinned(name):
        base = _base_name(name)
        cols = by_name.get(base) or []
        want = column_index_from_string(str(name).rpartition("@")[2].upper())
        if want in cols:
            return want
        if cols:
            from openpyxl.utils import get_column_letter
            raise MingdaoError(
                f"成品表里「{base}」不在 {str(name).rpartition('@')[2]} 列"
                f"（实际在 {'/'.join(get_column_letter(c) for c in cols)}）")
    return cols[0] if cols else 0


def is_index_row(values):
    """这一行是不是「列序号行」（24 / 3 / 6 / 9 …）。

    系统导出的展示表常有两层表头：第 1 行是源表里的列序号（也就是
    CHOOSECOLS 的参数），第 2 行才是真正的列名。按第 1 行取列名就会拿到
    「24、3、6」，用户看到的就是「列名出不来」。用它识别出来，自动往下
    走一行；识别错了也可以在「表头行」里手工指定。
    """
    vals = [v for v in (values or ()) if v not in (None, "")]
    if len(vals) < 3:
        return False
    num = 0
    for v in vals:
        if isinstance(v, bool):
            continue
        if isinstance(v, (int, float)):
            num += 1
        elif isinstance(v, str) and \
                v.strip().lstrip("-").replace(".", "", 1).isdigit():
            num += 1
    return num >= max(3, int(round(len(vals) * 0.9)))


def _dyn_hint(output_xlsx, sheet):
    """这张 sheet 的数据是不是由 LET/FILTER 动态数组算出来的？

    是的话返回一句人话，否则返回空串。Excel 只把溢出区域**左上角**那格
    的计算结果写进文件，其余格子是空的 —— 所以任何「按文件读值」的方式
    （openpyxl、值化后发送）都只能拿到一个值，读不到整张数据。
    """
    try:
        import xlsx_recalc
        dyn = xlsx_recalc.dynamic_sheets(output_xlsx)
    except Exception:
        return ""
    hits = dyn.get(sheet) or []
    if not hits:
        return ""
    return (f"成品表 [{sheet}] 里有 {len(hits)} 个动态数组公式"
            f"（LET/FILTER 这类，例：{hits[0]}）。Excel 只把溢出区域左上角"
            f"那一格的结果写进文件，其余格子是空的 —— 所以这张表的数据"
            f"读不全。请在模板里把结果区域「复制 → 粘贴为值」，"
            f"或者改成普通公式/VLOOKUP 取数。")


def read_detail_rows(output_xlsx, sheet, start_row, col_map, log=print,
                     extra_cols=None, header_row=1):
    """
    读成品表数据行，返回 [{列名: 值, ...}]（按 col_map 里选的列）。

    表头默认在第 1 行；数据从 start_row 开始；整行空则跳过。
    第 1 行全是列序号（24/3/6…）时会自动改用第 2 行当表头。

    ``extra_cols``：只为「写入筛选」而要读的列 —— 它们**不参与上传**，
    只是拿来判断这一行要不要写。以前只读映射列，导致筛选条件引用的
    列读不到值，整行都被判成空。

    注意公式列：成品由 XML 引擎写入时只写了公式、没有写计算结果，
    这种文件用 data_only 读会是 None。所以调用前必须先跑
    ``xlsx_recalc.ensure_cached_values()`` 把值算出来并用 Excel 存回，
    否则公式列整列都读不到（上传上去就是空白）。
    """
    import openpyxl
    from openpyxl.utils import get_column_letter
    # col_map 既可能是 {列名: controlId}，也可能是列名列表（push_detail 传的是
    # list(col_map) + auto_cols）—— 两种都收，别在这里假定是 dict
    if isinstance(col_map, dict):
        cols = list(col_map)
    else:
        cols = [c for c in (col_map or []) if str(c).strip()]
    extra = [c for c in (extra_cols or [])
             if str(c).strip() and c not in cols]
    # data_only=True：读公式的「计算结果」，而不是 "=IF(...)" 这种公式串
    wb = openpyxl.load_workbook(output_xlsx, data_only=True, read_only=True)
    try:
        if sheet not in wb.sheetnames:
            raise MingdaoError(f"成品表里没有 sheet [{sheet}]；"
                               f"现有: {wb.sheetnames}")
        ws = wb[sheet]
        # 表头**可能重名**：成品表里 L 列是公式算出来的「装维人员姓名」，
        # BQ 列是源数据原样带过来的「装维人员姓名」，两列同名。以前按名字
        # 建 dict，后面的列会覆盖前面的，于是取到了 BQ —— 那一列在原始表里
        # 大多是空的，传上明道云就成了整列空白。所以这里保留全部位置，
        # 默认取**最左边**那列（即 A~L 那组计算结论列）。
        # 表头不一定在第 1 行：有些导出表第 1 行是列序号（24/3/6…）或标题，
        # 真正的列名在第 2 行。header_row 让这种情况也能对得上。
        hr = max(1, int(header_row or 1))
        # 第 1 行常常是列序号（24/3/6…），表头其实在第 2 行。
        # 只在用户没手工指定（hr==1）时才自动往下找，手工指定永远优先。
        head = next(ws.iter_rows(min_row=hr, max_row=hr), ())
        if hr <= 1 and is_index_row([c.value for c in head]):
            nxt = next(ws.iter_rows(min_row=2, max_row=2), ())
            if nxt and not is_index_row([c.value for c in nxt]):
                idx = "/".join(str(c.value) for c in head[:6] if c.value)
                hr = 2
                head = nxt
                log(f"提示：成品表 [{sheet}] 的第 1 行是列序号（{idx}…），"
                    f"已按**第 2 行**当表头读取。"
                    f"若不对，在「明细上传 → 表头行」里手工指定。")
        by_name = {}
        for cell in head:
            v = cell.value
            if v not in (None, ""):
                by_name.setdefault(str(v).strip(), []).append(cell.column)

        # 数据不可能从表头行本身开始
        start_row = max(int(start_row or 1), hr + 1)

        missing = [c for c in cols if not _resolve_col(by_name, c)]
        if missing:
            raise MingdaoError(
                f"成品表 [{sheet}] 表头里找不到这些列: {missing}；"
                f"表头样例: {list(by_name)[:10]}")
        # 筛选列缺失单独报：用户改的是「写入筛选」，提示要指到那儿去
        miss_filter = [c for c in extra if not _resolve_col(by_name, c)]
        if miss_filter:
            raise MingdaoError(
                f"「写入筛选 / 明道云比对」用到的列在成品表 [{sheet}] "
                f"表头里找不到: {miss_filter}\n"
                f"现有表头: {list(by_name)[:20]}\n"
                f"（列名要写成成品表表头的原文，不是明道云字段名）")

        read_cols = list(dict.fromkeys(cols + extra))
        col_idx = {c: _resolve_col(by_name, c) for c in read_cols}
        dup = [(c, by_name[_base_name(c)]) for c in read_cols
               if _is_pinned(c) is False and len(by_name.get(_base_name(c)) or []) > 1]
        if dup:
            log("提示：成品表表头有重名列 —— " + "；".join(
                f"「{_base_name(c)}」在 "
                f"{'/'.join(get_column_letter(i) for i in cols)}，本次按最左边那列读"
                for c, cols in dup))
        out, formula_cols, tail_blank = [], set(), 0
        hit = {src: 0 for src in cols}
        for row in ws.iter_rows(min_row=max(1, int(start_row))):
            rec, has_value = {}, False
            for src in read_cols:
                v = row[col_idx[src] - 1].value
                if isinstance(v, str) and v.startswith("="):
                    formula_cols.add(src)      # 公式无缓存值，跳过该字段
                    continue
                if v in (None, "", "-"):
                    continue
                rec[src] = v
                if src in hit:
                    hit[src] += 1
                has_value = True
            if not has_value:
                tail_blank += 1
                if tail_blank > 200:           # 连续空行 → 认为是数据结束
                    break
                continue
            tail_blank = 0
            out.append(rec)
        if formula_cols:
            log(f"提示：这些列是公式（无缓存值），已跳过不上传: "
                f"{sorted(formula_cols)}")
        # 整列一个值都没读到 —— 十有八九是公式列还没被 Excel 算过：
        # XML 引擎只写 <f>公式</f>、不写 <v>结果</v>，openpyxl 读到的是 None。
        # 这种情况必须说清楚，否则用户只看到「某几个字段一直是空的」。
        empty_cols = [s for s, n in hit.items() if n == 0]
        if empty_cols:
            log(f"提示：这些映射列一行值都没读到 {empty_cols}。"
                f"如果它们是公式列，说明成品表还没被 Excel 算过"
                f"（程序直写 XML 时不带计算结果），传上去会是空。"
                f"用 Excel 打开成品表另存一次再传，或保持「写入引擎=Excel」生成。")
        # 「有的行有值、有的行没有」也要说出来：现场反馈过「上传后账号那列
        # 一部分是空的」——到底是源表就空、还是读错了列，看这行日志就知道。
        # （值本来就是空/"-" 的行不上传该字段，明道云那边就显示为空）
        partial = [(s, n, len(out)) for s, n in hit.items()
                   if 0 < n < len(out)]
        if partial:
            partial.sort(key=lambda t: t[1] / t[2])
            shown = ["%s %d/%d" % (s, n, t) for s, n, t in partial[:10]]
            log("提示：这些列只有部分行有值（有值行数/总行数），"
                "空的那部分传上去就是空：" + "、".join(shown)
                + ("…" if len(partial) > 10 else ""))
        if not out:
            hint = _dyn_hint(output_xlsx, sheet)
            if hint:
                log("警告：" + hint)
        log(f"明细上传：从 [{sheet}] 第 {start_row} 行起读到 {len(out)} 行")
        return out
    finally:
        wb.close()


def skip_already_reported(md, md_cfg, records, key_src, log=print):
    """明道云比对（写之前）：把「已经上报过」的记录挑出去。

    只在 prefilter.enabled 且 apply_at=push 时走这里 —— 目的是
    「本地成品表全量，但不要重复写到明道云」。

    判定和生成阶段那套完全一致（见 pipeline.prefilter_by_remote）：
      · 只配关键字段       ：明道云已有这个键 → 不写
      · 另配手填字段       ：键在、手填字段还空着 → 照写（建了行还没人填）
                            键在、手填字段已填   → 不写

    返回 (保留的记录, 跳过的条数)。
    """
    from mingdao_client import _EXISTS, norm_key

    pre = md_cfg.get("prefilter") or {}
    worksheet_id = (md_cfg.get("worksheet_id") or "").strip()
    key_cid = (md_cfg.get("key_control_id")
               or pre.get("remote_control_id") or "").strip()
    manual_cid = (pre.get("manual_control_id") or "").strip()
    if not (worksheet_id and key_cid and key_src):
        log("提示：明道云比对的 worksheet/关键字段/匹配列不全，本次跳过比对直接写")
        return records, 0

    try:
        index, _rows = md.fetch_rows_with_index(worksheet_id, key_cid,
                                                manual_cid, log=log)
    except Exception as e:
        policy = (pre.get("on_error") or "keep_all").strip().lower()
        if policy == "fail":
            raise MingdaoError(f"写入前比对明道云失败：{e}")
        log(f"警告：写入前比对明道云失败（{e}），按策略 keep_all 全部照写")
        return records, 0

    # 索引的键没做 .0 归一，这里两边都过一遍 norm_key，避免 123 与 123.0 对不上
    norm_index = {}
    for k, v in index.items():
        nk = norm_key(k)
        if nk not in norm_index or norm_index[nk] is _EXISTS:
            norm_index[nk] = v

    def _keep(k):
        nk = norm_key(k)
        if nk not in norm_index:
            return True                 # 明道云没这条 → 要写（新增）
        v = norm_index[nk]
        if v is _EXISTS:
            return False                # 只配了键：有记录就跳过
        return not v                    # 手填字段有内容 → 跳过；还空着 → 照写

    kept, skipped = [], 0
    for rec in records:
        k = rec.get(key_src)
        if k in (None, ""):
            kept.append(rec)            # 关键值为空的行交给 upsert 自己判
            continue
        if _keep(k):
            kept.append(rec)
        else:
            skipped += 1
    log(f"明道云比对（写之前）：{len(records)} 行里 {skipped} 行已上报过，"
        f"跳过不写；本次实际写 {len(kept)} 行")
    return kept, skipped


def push_detail(md_cfg, output_xlsx, log=print, cached=None):
    """
    明细模式：整表按行增量上传（col_map 选中的字段 + 可选的自动新建字段）。
    关键字段决定「改」还是「增」。

    ``cached``：已重算好的本地副本（多段上传时统一准备一次）。
    """
    det = md_cfg.get("detail") or {}
    # 一致模式（删除生成表里没有的行）。提前取出来，几个「没有数据」的
    # 提前返回也要能带上「所以这次没删任何行」的说明。
    sync_on = _truthy(det.get("sync_delete"))
    col_map = dict(det.get("col_map") or {})
    auto_cols = [c for c in (det.get("auto_cols") or [])
                 if str(c).strip() and c not in col_map]
    worksheet_id = (md_cfg.get("worksheet_id") or "").strip()
    if not worksheet_id:
        raise MingdaoError("未选择目标工作表")
    if not col_map and not (auto_cols and det.get("auto_create")):
        raise MingdaoError(
            "明细上传一列都没配上：\n"
            "去 ④ 明道云 → ③ 上传内容 → 明细上传，把要传的列加进映射表"
            "（「从 Excel 选列…」最快）。\n"
            "「明道云字段」下拉留空 = 按列名自动新建字段，那种情况需要同时"
            "勾上「缺少的字段自动新建」。"
            + ("\n\n注：这个目标勾了「让明道云与生成表保持一致」，还要在"
               "「关键字段（判重）」里选一列（通常是工单编号），"
               "否则没法判断明道云上哪些行该删。" if sync_on else ""))
    sheet = (det.get("sheet") or "").strip()
    if not sheet:
        raise MingdaoError("明细上传需要选择源 Sheet")

    # 公式列在 XML 引擎写出的成品里没有计算结果，先让 Excel 算一遍再读，
    # 否则这些列整列读成空（上传明道云就是空白）。
    # 读的是 src（重算后的本地副本），不是 output_xlsx 本身：成品表常放在
    # Z:/ 这类网络盘上，搬回去再打开会读到 SMB 旧缓存，公式列照样是空。
    import xlsx_recalc
    own_copy = not cached
    if cached:
        src, ok, why = cached, True, ""
    else:
        ok, why, src = xlsx_recalc.prepare_cached(output_xlsx, log=log)
    if not ok:
        log(f"警告：{why} —— 公式列会读成空。"
            f"可以先手动用 Excel 打开成品表另存一次再上传")

    # ---- 写入筛选：只把符合条件的那几行写进明道云（成品表本身不动）
    # 先校验配置再连服务器：条件写错了当场报，别等拉完表才发现
    push_filter = md_cfg.get("push_filter") or {}
    filt_on = row_filter.is_enabled(push_filter)
    if push_filter.get("enabled") and not filt_on:
        problems = row_filter.validate(push_filter)
        raise MingdaoError(
            "「写入筛选」勾了启用，但没有一条能用的条件：\n"
            + "\n".join(problems or ["条件表是空的（至少加一行：列名 + 条件 + 值）"]))
    problems = row_filter.validate(push_filter, log=log) if filt_on else []
    if problems:
        raise MingdaoError(
            "「写入筛选」配置有问题，先改好再上传（否则会全量写入）：\n"
            + "\n".join(problems))
    filter_cols = row_filter.required_columns(push_filter) if filt_on else []

    # ---- 明道云比对（可选，只影响「写不写」，不影响本地成品表）
    # prefilter.apply_at=push 时比对放在这里做：先比对 → 再筛选 → 再写
    pre = md_cfg.get("prefilter") or {}
    compare_on = (bool(pre.get("pull", True)) and bool(pre.get("enabled"))
                  and str(pre.get("apply_at") or "push").strip().lower()
                  != "generate")
    cmp_key_src = ""
    if compare_on:
        cmp_key_src = str(pre.get("match_field") or "").strip()
        if not cmp_key_src:
            _kc = (md_cfg.get("key_control_id") or "").strip()
            cmp_key_src = next((s for s, c in col_map.items() if c == _kc), "")
        if not cmp_key_src:
            log("提示：比对没配「匹配字段(源表列名)」，写之前不做比对，全部照写")
            compare_on = False
        # 比对列可能写成纯列名，而映射键是「列名@列字母」（重名列钉住位置）
        # —— 按原名再对一次，否则这一列取不到值，比对形同没做
        if cmp_key_src and cmp_key_src not in col_map:
            for _s in col_map:
                if _base_name(_s) == _base_name(cmp_key_src):
                    cmp_key_src = _s
                    break
    extra_cols = list(filter_cols)
    if compare_on and cmp_key_src not in col_map and cmp_key_src not in extra_cols:
        extra_cols.append(cmp_key_src)      # 比对列可能没在上传映射里，单独读

    # 数值列保留几位小数：界面上是「明道云」那一块的全局开关
    # （mingdao.round_digits）。老任务文件写在明细段里，仍然优先认它。
    # Excel 算出来的 4.364687499997 传上去就是这么长一串，取 2 存成 4.36。
    rd = det.get("round_digits")
    if rd in (None, ""):
        rd = md_cfg.get("round_digits")
    if rd not in (None, ""):
        md_cfg = dict(md_cfg, round_digits=rd)

    md = make_client(md_cfg)

    records = read_detail_rows(src, sheet,
                                  det.get("start_row") or 2,
                                  list(col_map) + auto_cols, log=log,
                                  extra_cols=extra_cols,
                                  header_row=det.get("header_row") or 1)
    # 数据已经读进内存了，本地副本可以删了（多段时由 push_stages 统一删）
    if own_copy:
        xlsx_recalc.drop_copy(src, output_xlsx)
    if not records:
        return ("明细上传：没有读到数据行（检查起始行/列名）"
                + ("；本次没动明道云，也没删任何行"
                   if sync_on else ""))

    # ---- 一致模式：把「生成表里的全量 key」先记下来。
    # 必须在这两步之前记：预过滤比对和写入筛选只决定「写哪些行」，
    # 不该决定「删哪些行」。要是用筛选后的记录当参照，配一次筛选就会
    # 把明道云上不符合条件的行全删掉，那是灾难。
    sync_keys = None
    sync_key_src = ""
    if sync_on:
        # 这里只拦「真一列都没配」的：明细表里下拉留空、靠「缺少的字段自动
        # 新建」按列名建字段的那批（auto_cols）也算配了 —— 字段要等
        # ensure_fields 之后才有 controlId，所以判重列先按字段名认。
        # （以前这里只要 col_map 空就直接报「没配任何列映射」，把这种
        #  完全正常的配法也拦掉了。）
        if not col_map and not auto_cols:
            raise MingdaoError(
                "勾了「让明道云与生成表保持一致」，但「明细上传」里一列都没配：\n"
                "一致模式要先知道拿哪一列判重（关键字段），才能决定明道云上"
                "哪些行该删。\n"
                "去 ④ 明道云 → ③ 上传内容 → 明细上传：\n"
                "  1) 把要传的列加进映射表（「从 Excel 选列…」最快）；\n"
                "  2) 在「关键字段（判重）」里选一列；\n"
                "  3) 保存任务再跑。")
        sync_key_src = _resolve_key_src(md, md_cfg, worksheet_id, col_map,
                                        log=log, extra_sources=auto_cols)
        if not sync_key_src:
            raise MingdaoError(
                "「与生成表保持一致」需要先设关键字段（判重列）：\n"
                "去 ④ 明道云 → ③ 上传内容 → 明细上传，在「关键字段（判重）」"
                "下拉里选一列（通常是工单编号），保存任务再跑。")
        sync_keys = [r.get(sync_key_src) for r in records]
        if not any(k not in (None, "") for k in sync_keys):
            raise MingdaoError(
                f"「与生成表保持一致」用的关键列 [{sync_key_src}] 读出来全是空的，"
                f"没法比对 —— 检查「起始行」和这一列是不是选错了。")
        log(f"一致模式已开启：以生成表 [{sheet}] 的 {len(sync_keys)} 行为准，"
            f"关键列 [{sync_key_src}]，明道云上多出来的行会删掉"
            f"（同一行里其它字段不动）")

    if compare_on:
        records, n_skip = skip_already_reported(md, md_cfg, records,
                                                cmp_key_src, log=log)
        if not records:
            return (f"明细上传：{n_skip} 行在明道云里都已上报过，"
                    f"本次没有要写的新数据（本地成品表不受影响）"
                    + ("；明道云里这些行本来就在，所以也没删任何行"
                       if sync_on else ""))

    if filt_on:
        records, fstat = row_filter.filter_records(records, push_filter, log=log)
        if not records:
            return (f"明细上传：写入筛选后 {fstat['total']} 行里没有一行符合条件，"
                    f"本次没有写入明道云（成品表不受影响）"
                    + ("；一致模式按生成表全量算，所以也没删任何行"
                       if sync_on else ""))

    # 表头里有、明道云上还没有的字段：按数据推断类型后新建，再重新取 controlId
    if auto_cols:
        if det.get("auto_create"):
            mapping, created = ensure_fields(md, worksheet_id, auto_cols,
                                             records, log=log)
            col_map.update(mapping)
            if created:
                log(f"自动新建字段完成，共 {len(created)} 个")
        else:
            log("提示：这些列没有对应字段，且未勾选「自动新建字段」，已跳过："
                + "、".join(auto_cols[:15]))
    if not col_map:
        return "明细上传：没有可写的字段（列都没对上，也没新建）"

    key_src = _resolve_key_src(md, md_cfg, worksheet_id, col_map, log=log)
    if not key_src:
        raise MingdaoError("明细上传需要设置关键字段（判重字段）")
    if key_src not in col_map:
        raise MingdaoError(
            f"关键字段对应的源列 [{key_src}] 不在列映射里，无法判重")

    rows = []
    for rec in records:
        controls = [{"controlId": cid, "value": rec.get(src)}
                    for src, cid in col_map.items()]
        rows.append({"key": rec.get(key_src), "controls": controls})
    on_existing = (det.get("on_existing") or "update").strip().lower()
    _tw_on = bool(getattr(md, "trigger_workflow", False))
    log(f"明细上传 → worksheet={worksheet_id} 共 {len(rows)} 行，"
        f"判重列 [{key_src}]，已存在的行："
        f"{'跳过不动（只新增）' if on_existing == 'skip' else '更新原行'}，"
        f"工作流触发：{'开（明道云工作流会跑）' if _tw_on else '关'}")
    stat = md.upsert_rows(worksheet_id, md_cfg.get("key_control_id"),
                          rows, log=log, on_existing=on_existing,
                          allow_keyless=_truthy(det.get("allow_keyless")))
    more = f"，已存在跳过 {stat['exists']} 行" if stat.get("exists") else ""

    # ---- 写完再对齐：生成表里没有的行才删。写在删之前，写挂了就一行不删。
    tail = ""
    if sync_on:
        ratio = det.get("sync_delete_max_ratio", 0.5)
        try:
            ratio = float(ratio)
        except (TypeError, ValueError):
            ratio = 0.5
        ds = md.delete_missing_rows(
            worksheet_id, md_cfg.get("key_control_id"), sync_keys, log=log,
            max_ratio=ratio, thorough=_truthy(det.get("sync_delete_thorough")),
            # 没有关键字段值的历史行（以前传空的）也一起清掉，
            # 否则明道云永远比生成表多出那一批，怎么都对不上
            delete_keyless=_truthy(det.get("sync_delete_keyless"), True))
        if ds["aborted"]:
            tail = f"；多余行未删（{ds['reason']}）"
            log(f"⚠ 一致模式中止删除：{ds['reason']}")
        elif ds["deleted"]:
            tail = f"，已删除明道云上多出来的 {ds['deleted']} 行"
        else:
            tail = "，明道云上没有多余的行"
    return (f"明细上传完成：新增 {stat['created']} 行，更新 {stat['updated']} 行"
            f"{more}，无关键值跳过 {stat['skipped']} 行{tail}")


# ---------------------------------------------------------------- 入口

def clear_worksheet(md_cfg, worksheet_id, log=print, thorough=False):
    """清空指定明道云工作表里的所有行（手动按钮用，流水线不会调它）。

    和「一致模式」的区别：不比对、不看关键字段、没有删除量保护 ——
    表里有 nrows 删 nrows。给「新建了表/换了口径，想把旧数据整个清掉
    再重灌」的场景用。

    :param thorough: False = 进明道云回收站（默认，能找回来）
                     True  = 彻底删除，找不回来
    :return: 给日志看的结果一句话。
    """
    worksheet_id = (worksheet_id or "").strip()
    if not worksheet_id:
        raise MingdaoError("未选择目标工作表")
    md = make_client(md_cfg)
    ids = []
    for row in md.fetch_rows(worksheet_id, log=log):
        rid = row.get("rowid") or row.get("rowId")
        if rid:
            ids.append(rid)
    if not ids:
        return "清空完成：这张工作表本来就没有行，一行都没删"
    log(f"开始清空 {worksheet_id}：共 {len(ids)} 行 → "
        + ("彻底删除（找不回来）" if thorough else "删除后进回收站（可恢复）"))
    step = 20
    deleted = 0
    for i in range(0, len(ids), step):
        chunk = ids[i:i + step]
        md.delete_row(worksheet_id, chunk, thorough=thorough)
        deleted += len(chunk)
        log(f"  已删除 {deleted}/{len(ids)} 行")
    tail = "（可在明道云回收站找回）" if not thorough else "（彻底删除）"
    return f"清空完成：共删除 {deleted} 行{tail}"


def push(md_cfg, output_xlsx, log=print, cached=None):
    """按 config.mingdao.mode 分发。"""
    mode = (md_cfg.get("mode") or "summary").lower()
    if mode == "detail":
        return push_detail(md_cfg, output_xlsx, log=log, cached=cached)
    return push_summary(md_cfg, output_xlsx, log=log, cached=cached)


def push_uploads(cfg, output_xlsx, stage_reports=None, log=print):
    """按「上传目标」逐个上传（一份成品 → 多张明道云工作表）。

    上传目标和数据段是两回事：段决定本地怎么写，目标决定这张表往哪传。
    所以同一张本地 sheet 可以挂两个目标（传两张不同的明道云表、各用各的
    比对字段），不用把段复制一遍。

    两处优化（和以前一样）：
      · 公式重算只做一次 —— 13 万个公式要 30 秒，每个目标都算一遍纯属浪费；
      · 某个目标失败不影响其它：先把能传的传完，最后把失败的列出来，
        只有**全部**失败才抛异常。
    """
    import stages as stages_mod
    import xlsx_recalc
    import sheet_static
    import openpyxl

    gmd = dict(cfg.get("mingdao") or {})
    if not gmd.get("push_enabled"):
        return "明道云上传是关闭状态，本次不上传"

    ups = stages_mod.normalize_uploads(cfg)
    if not ups:
        return "任务里没有配置上传目标，不上传"

    reps = list(stage_reports or [])
    sheets_in_book = []
    try:
        wb = openpyxl.load_workbook(output_xlsx, read_only=True)
        sheets_in_book = list(wb.sheetnames)
        wb.close()
    except Exception as e:
        log(f"（读取成品表 sheet 列表失败：{e}）")

    todo = []
    target_src = {}          # 目标名 → 这个目标要静态化的源表
    any_skipped = any(bool((r or {}).get("skipped")) for r in reps)
    for i, up in enumerate(ups):
        name = up.get("name") or f"上传目标{i + 1}"
        if not up.get("enabled", True):
            log(f"[{name}] 目标已关闭 → 不上传")
            continue
        # 目标不再按「段」判断要不要传：它读的是成品表里的某张 sheet，
        # 只要那张 sheet 本次生成了就该传（两个段一个目标、一个段两个目标都成立）。
        # 只有连成品表都读不出来（拿不到 sheet 列表）时，才退回按段判断 ——
        # 那种情况下「段被跳过」是唯一能拿到的信息。
        si = up.get("stage")
        if (not sheets_in_book and isinstance(si, int)
                and 0 <= si < len(reps) and (reps[si] or {}).get("skipped")):
            log(f"[{name}] 它的数据段本次没有生成数据"
                f"（{reps[si].get('reason') or '已跳过'}）→ 不上传")
            continue
        md = stages_mod.merge_mingdao(gmd, up.get("mingdao") or {},
                                      target_only=True)
        md.pop("uploads", None)
        if not str(md.get("worksheet_id") or "").strip():
            log(f"[{name}] 没有配明道云目标工作表 → 不上传")
            continue
        sheet = str(up.get("sheet") or "").strip()
        if sheet and sheets_in_book and sheet not in sheets_in_book:
            if any_skipped:
                log(f"[{name}] 成品表里没有 sheet[{sheet}]（对应的数据段本次"
                    f"没生成数据）→ 不上传")
                continue
            raise MingdaoError(
                f"上传目标「{name}」要读的 sheet[{sheet}] 不在成品表里，"
                f"可用：{sheets_in_book}")
        det = dict(md.get("detail") or {})
        if sheet:
            det["sheet"] = sheet
        md["detail"] = det
        # 记下这个目标「静态化的是哪一张」：手动模式下可能是别的表
        _st = sheet_static.static_cfg(up)
        if _st["mode"] != "off":
            target_src[name] = _st["source"] or sheet
        todo.append((name, md))

    # 记录「为什么没传」，全都没传时一次性说清楚（别只回一句空话）
    why_not = []
    for i, up in enumerate(ups):
        name = up.get("name") or f"上传目标{i + 1}"
        if not up.get("enabled", True):
            why_not.append(f"{name}：目标已关闭")
            continue
        md = stages_mod.merge_mingdao(gmd, up.get("mingdao") or {},
                                      target_only=True)
        sheet = str(up.get("sheet") or "").strip()
        if not str(md.get("worksheet_id") or "").strip():
            why_not.append(f"{name}：没配明道云工作表")
        elif sheet and sheets_in_book and sheet not in sheets_in_book:
            why_not.append(f"{name}：成品里没生成 sheet[{sheet}]"
                           f"（那个数据段本次没出数据）")

    if not todo:
        if any("没配明道云工作表" in w for w in why_not):
            raise MingdaoError(
                "这些上传目标没配明道云工作表："
                + "、".join(w.split("：")[0] for w in why_not
                            if "没配明道云工作表" in w)
                + "\n（在「明道云 → 上传目标」里逐个选目标工作表）")
        return "本次没有需要上传的目标" + (
            "（" + "；".join(why_not) + "）" if why_not else "")

    if len(todo) > 1:
        log(f"本次要上传 {len(todo)} 个目标："
            + "、".join(n for n, _ in todo))

    # ---- 动态表静态化（LET / FILTER 这种「一格公式溢出成一片」的表）
    # 这种表文件里只有左上角一格有值，读出来就是 0 行 —— 上传会变成「没数据」
    # 甚至把明道云整表清空（一致模式）。所以上传前先把它固化成一张只有值的
    # 普通表，后面的比对 / 更新 / 整表重写 / 删多余行全部对着静态表做。
    #
    # 注意：流水线在「生成完、发群文件之前」已经调过一次 ensure() 了
    # （群里那份也要是静态表）。这里的调用通常是命中缓存秒回；
    # 只有单独「重传一次」的场景才真的重算。
    import sheet_static
    rename, failed_static = sheet_static.ensure(cfg, output_xlsx, log=log)

    # ensure() 里为了拿动态表的最新结果已经重算过并把值写回成品表了；
    # 那种情况下直接用原文件，别再白开一次 Excel。
    if rename:
        cached = output_xlsx
    else:
        import send_book
        if send_book.was_frozen(output_xlsx):
            # 流水线已经把整本固化成值了，文件里存的就是结果 —— 不用再重算
            cached = output_xlsx
            log("成品表已固化成值，跳过重算（直接读文件里的值）")
        else:
            ok, why, cached = xlsx_recalc.prepare_cached(output_xlsx, log=log)
            if not ok:
                log(f"警告：{why} —— 公式列会读成空")

    skipped_note = ""
    if rename or failed_static:
        for name, md in todo:
            src = target_src.get(name) or str(md["detail"].get("sheet") or "")
            if src in rename:
                md["detail"]["sheet"] = rename[src]
                log(f"[{name}] 上传读的是静态表 [{rename[src]}]（带公式的原表不动）")
        skip = []
        for name, md in todo:
            src = target_src.get(name) or str(md["detail"].get("sheet") or "")
            if src in failed_static:
                log(f"⚠ [{name}] 的 sheet[{src}] 没能静态化（"
                    f"{failed_static[src]}）→ 这次不传它，避免读到空表")
                skip.append(name)
        if skip:
            todo = [(n, m) for n, m in todo if n not in skip]
            skipped_note = "；没传：" + "、".join(
                f"{n}（{target_src.get(n) or ''} 的静态表没生成）" for n in skip)
            if not todo:
                return "本次没有能上传的目标：" + "；".join(
                    f"{k}（{v}）" for k, v in failed_static.items())

    msgs, errs = [], []
    try:
        for name, md in todo:
            # 先把「这个目标到底配了啥」打一行：报「没配映射」时一眼能看出是
            # 真没配、还是全留空靠按列名新建（那种 col_map 本来就是 0 列）。
            _d0 = md.get("detail") or {}
            log(f"[{name}] 配置：源 sheet {_d0.get('sheet') or '—'}；"
                f"列映射 {len(_d0.get('col_map') or {})} 列、"
                f"下拉留空（按列名新建）{len(_d0.get('auto_cols') or [])} 列；"
                f"关键字段 {md.get('key_control_id') or '（未设）'}；"
                f"一致模式 {'开' if _truthy(_d0.get('sync_delete')) else '关'}")
            log(f"———— 上传目标 [{name}] → 工作表 "
                f"{md.get('worksheet_id')}（读 sheet："
                f"{md['detail'].get('sheet') or '—'}）————")
            try:
                msgs.append(f"{name}：" + str(
                    push(md, output_xlsx, log=log, cached=cached)))
            except Exception as e:
                log(f"[{name}] 上传失败：{e}")
                errs.append(f"{name}：{e}")
    finally:
        xlsx_recalc.drop_copy(cached, output_xlsx)

    if errs and not msgs:
        raise MingdaoError("明道云上传全部失败：" + "；".join(errs))
    text = "；".join(msgs)
    if errs:
        text += "｜失败：" + "；".join(errs)
    return text + skipped_note


def push_stages(cfg, output_xlsx, stage_reports=None, log=print):
    """兼容旧名字：多段上传 = 按上传目标上传。"""
    return push_uploads(cfg, output_xlsx, stage_reports=stage_reports, log=log)
