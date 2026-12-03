# -*- coding: utf-8 -*-
"""
明道云「字段对照」与「数据导出」
================================

现场两个常问的问题，这里各给一个出口：

1. 明道云上到底有哪些字段？我 Excel 这一列对得上吗？要不要手工建？
   → compare_rows()  给出逐列结论（已有 / 需新建 / 手工指定）
   → write_compare_xlsx() 落成 xlsx：一页对照、一页现有字段清单

2. 能不能把明道云里的数据全部下载下来比对？
   → export_rows_xlsx() 分页拉全表（每页 500，最多 50 万行）边拉边写，
     不受网页导出「只能导当前视图/有行数上限」的限制。

注意：这两个都是**只读**操作，不会改明道云上的任何东西。
"""

import os
from datetime import datetime, date

import md_field_match as mfm

ROW_CAP = 500 * 1000          # 分页上限保护：500 页 × 1000 行


def _cell(v):
    """把明道云返回的值压成能写进单元格的东西。"""
    if v is None:
        return ""
    if isinstance(v, (str, int, float, bool, datetime, date)):
        return v
    if isinstance(v, (list, tuple)):
        out = []
        for x in v:
            if isinstance(x, dict):
                for k in ("name", "value", "text", "fullname", "accountId"):
                    if x.get(k) not in (None, ""):
                        out.append(str(x[k]))
                        break
                else:
                    out.append(str(x))
            else:
                out.append(str(x))
        return "、".join(out)
    if isinstance(v, dict):
        for k in ("name", "value", "text"):
            if v.get(k) not in (None, ""):
                return v[k]
        return str(v)
    return str(v)


# ---------------------------------------------------------------- 字段对照

def compare_rows(headers, md_fields, col_map=None, samples=None):
    """
    逐列给出结论。

    :param headers: Excel 表头列表（顺序即上传顺序）
    :param md_fields: get_worksheet_fields() 的返回
    :param col_map:  当前映射表 {Excel列名: controlId}，已手工指定的优先
    :param samples:  {Excel列名: [若干真实值]}，用于推断「需新建」列的类型
    :return: {"rows": [...], "counts": {...}}

    rows 每项：
        col       Excel 列名
        state     已有 / 需新建 / 手工指定
        md_name   对应的明道云字段名（需新建时=Excel 列名）
        cid       controlId（需新建时为空）
        type      字段类型中文名（需新建时=建议类型）
        how       匹配方式（同名/规范化/别名/包含/手工映射）
        note      补充说明
    """
    fields = list(md_fields or [])
    by_cid = {}
    for f in fields:
        cid = str(f.get("control_id") or "").strip()
        if cid:
            by_cid[cid] = f

    res = mfm.auto_match(headers, fields)
    how_of = {src: how for src, _cid, _name, how in res["matched"]}
    samples = samples or {}
    col_map = {k: str(v or "").strip() for k, v in (col_map or {}).items()}

    rows, counts = [], {"已有": 0, "需新建": 0, "手工指定": 0}
    for raw in headers or []:
        col = str(raw or "").strip()
        if not col:
            continue
        cid = col_map.get(col, "")
        if cid:                                     # 界面上已经选好了
            f = by_cid.get(cid) or {}
            rows.append({
                "col": col, "state": "手工指定",
                "md_name": f.get("name") or "", "cid": cid,
                "type": f.get("type_name") or "",
                "how": "手工映射",
                "note": "" if f else "这个 controlId 在当前工作表里不存在",
            })
            counts["手工指定"] += 1
            continue
        auto = res["map"].get(col, "")
        if auto:
            f = by_cid.get(auto) or {}
            rows.append({
                "col": col, "state": "已有",
                "md_name": f.get("name") or "",
                "cid": auto,
                "type": f.get("type_name") or "",
                "how": how_of.get(col, ""),
                "note": "",
            })
            counts["已有"] += 1
            continue
        spec = mfm.guess_field_spec(col, samples.get(col))
        rows.append({
            "col": col, "state": "需新建",
            "md_name": spec["name"], "cid": "",
            "type": mfm.describe_spec(spec),
            "how": "",
            "note": "明道云上没有同名字段；照这个名字建即可",
        })
        counts["需新建"] += 1
    return {"rows": rows, "counts": counts}


def summarize(result, limit=10):
    c = result["counts"]
    parts = [f"共 {len(result['rows'])} 列：已有字段 {c['已有']}、"
             f"需新建 {c['需新建']}、手工指定 {c['手工指定']}"]
    todo = [r["col"] for r in result["rows"] if r["state"] == "需新建"]
    if todo:
        parts.append("；要建：" + "、".join(todo[:limit])
                     + ("…" if len(todo) > limit else ""))
    return "".join(parts)


# ---------------------------------------------------------------- 写 xlsx

_HDR_FILL = "3B6EA5"
_FILL = {
    "已有": "E4F2E4",
    "需新建": "FDE9D9",
    "手工指定": "E8EFF7",
}


def write_compare_xlsx(path, result, md_fields, meta=None):
    """把对照结果落成 xlsx：①字段对照 ②明道云现有字段。返回 path。"""
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "字段对照"

    head_style = dict(font=Font(bold=True, color="FFFFFF"),
                      fill=PatternFill("solid", fgColor=_HDR_FILL),
                      alignment=Alignment(horizontal="center",
                                          vertical="center"))
    cols = [("序号", 6), ("Excel 列名", 30), ("状态", 10), ("明道云字段", 30),
            ("controlId", 24), ("类型", 18), ("匹配方式", 12), ("说明", 46)]
    ws.append([c[0] for c in cols])
    for i, (_n, w) in enumerate(cols, start=1):
        ws.cell(row=1, column=i).font = head_style["font"]
        ws.cell(row=1, column=i).fill = head_style["fill"]
        ws.cell(row=1, column=i).alignment = head_style["alignment"]
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"

    for n, r in enumerate(result["rows"], start=1):
        ws.append([n, r["col"], r["state"], r["md_name"], r["cid"],
                   r["type"], r["how"], r["note"]])
        fill = PatternFill("solid", fgColor=_FILL.get(r["state"], "FFFFFF"))
        for c in range(1, len(cols) + 1):
            ws.cell(row=n + 1, column=c).fill = fill
        if r["state"] == "需新建":
            ws.cell(row=n + 1, column=3).font = Font(bold=True, color="C0504D")

    # 小结写在对照表下面，方便直接截图给别人
    ws.append([])
    ws.append([meta.get("summary", "")] if meta else [""])
    row = ws.max_row
    ws.cell(row=row, column=1).font = Font(bold=True)

    # ② 现有字段
    ws2 = wb.create_sheet("明道云现有字段")
    cols2 = [("序号", 6), ("字段名", 30), ("别名", 20), ("类型", 16),
             ("controlId", 24), ("必填", 8), ("标题字段", 10)]
    ws2.append([c[0] for c in cols2])
    for i, (_n, w) in enumerate(cols2, start=1):
        ws2.cell(row=1, column=i).font = head_style["font"]
        ws2.cell(row=1, column=i).fill = head_style["fill"]
        ws2.cell(row=1, column=i).alignment = head_style["alignment"]
        ws2.column_dimensions[get_column_letter(i)].width = w
    ws2.freeze_panes = "A2"
    used = {r["cid"] for r in result["rows"] if r["cid"]}
    for n, f in enumerate(md_fields or [], start=1):
        cid = f.get("control_id") or ""
        ws2.append([n, f.get("name") or "", f.get("alias") or "",
                    f.get("type_name") or "", cid,
                    "是" if f.get("required") else "",
                    "是" if f.get("is_title") else ""])
        if cid not in used:
            for c in range(1, len(cols2) + 1):
                ws2.cell(row=n + 1, column=c).fill = \
                    PatternFill("solid", fgColor="F2F2F2")

    # ③ 说明
    ws3 = wb.create_sheet("说明")
    lines = [
        "这个文件是只读导出，不会改动明道云上的任何东西。",
        "",
        "① 字段对照：Excel 每一列对应明道云哪个字段；",
        "   橙色「需新建」= 明道云上没有同名字段。",
        "   绿色「已有」= 已经能自动对上，不用管。",
        "   蓝色「手工指定」= 上传内容里手工选过的映射。",
        "",
        "② 明道云现有字段：当前工作表的全部字段（灰色=没被这次上传用到）。",
        "",
        "手工建字段时：在明道云表里点「+ 新增字段」，名字照着「明道云字段」列抄，",
        "类型照着「类型」列选（文本/数值/日期/日期时间），建完点「重新加载字段」。",
    ]
    if meta:
        for k in ("task", "worksheet", "worksheet_id", "source", "created"):
            if meta.get(k):
                lines.append(f"{k}: {meta[k]}")
    for line in lines:
        ws3.append([line])
    ws3.column_dimensions["A"].width = 100

    os.makedirs(os.path.dirname(os.path.abspath(path)) or ".", exist_ok=True)
    wb.save(path)
    return path


# ---------------------------------------------------------------- 数据导出

def export_rows_xlsx(client, worksheet_id, path, fields=None,
                     page_size=500, max_pages=500,
                     log=None, progress=None):
    """
    把工作表的数据全量下载成 xlsx（边拉边写，内存占用恒定）。

    :return: (行数, path)
    """
    import openpyxl

    log = log or (lambda *_a: None)
    fields = fields or client.get_worksheet_fields(worksheet_id, refresh=True)
    cols = [f for f in fields if f.get("control_id")]
    if not cols:
        raise RuntimeError(f"工作表 {worksheet_id} 没读到任何字段，"
                           f"检查 AppKey/签名是否有权访问")

    total = None
    try:
        total = client.get_rows_total(worksheet_id)
    except Exception:
        total = None

    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet("数据")
    ws.append(["rowid"] + [f.get("name") or f["control_id"] for f in cols]
              + ["ctime", "utime"])

    n = 0
    page_cap = None            # 服务端实际给的每页行数（私有部署可能限得比 500 小）
    for page in range(1, max_pages + 1):
        batch = client.get_rows(worksheet_id, page_index=page,
                                page_size=min(page_size, 1000))
        if not batch:
            break
        if page_cap is None:
            page_cap = len(batch)
        for row in batch:
            vals = [_cell(row.get("rowid") or row.get("rowId") or "")]
            for f in cols:
                cid = f["control_id"]
                v = row.get(cid)
                if v is None and f.get("alias"):
                    v = row.get(f["alias"])
                if v is None:
                    v = client._row_field(row, cid, f.get("alias") or None)
                vals.append(_cell(v))
            vals.append(_cell(row.get("ctime")))
            vals.append(_cell(row.get("utime")))
            ws.append(vals)
            n += 1
        log(f"第 {page} 页 {len(batch)} 行，累计 {n} 行"
            + (f" / 共 {total} 行" if total else ""))
        if progress:
            if total:
                progress(int(min(99, n * 100.0 / max(total, 1))))
            else:
                progress(int(min(95, page * 5)))
        # 到底了没有：有总数就按总数判断（最准）；没有就看「这一页比第一页少」
        # ——不能拿 len(batch) < page_size 判，服务端可能把每页限成 100，
        # 那样第一页就会被误判成最后一页，只下载到一百行。
        if total:
            stop = n >= total
        else:
            stop = len(batch) < (page_cap or page_size)
        if stop:
            break
        if n >= ROW_CAP:
            log(f"已到上限 {ROW_CAP} 行，停止继续拉取")
            break

    os.makedirs(os.path.dirname(os.path.abspath(path)) or ".", exist_ok=True)
    wb.save(path)
    if progress:
        progress(100)
    return n, path


def stamp(suffix=""):
    """文件名用的时间戳。"""
    s = datetime.now().strftime("%Y%m%d-%H%M%S")
    return f"{s}{('-' + suffix) if suffix else ''}"
