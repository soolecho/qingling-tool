# -*- coding: utf-8 -*-
"""数据段（stage）：一个任务里「一份源文件 → 一组 sheet → 一次明道云上传」。

为什么要有这一层：现场常见「一次通报要拼三份导出文件，各自写进通报模板
的不同 sheet，再分别传到明道云的三个工作表」。原来一个任务只有一份源、
一套筛选、一个上传目标，只能拆成三个任务跑 —— 但那样会各生成一个成品
文件，拼不回一份通报。

设计要点：

  · **顶层配置不变**：template.path / images / wecom / notify / 明道云授权
    这些「整任务共用」的东西还留在 cfg 顶层，老配置文件原样能读。
  · **段内放「每份数据不一样」的东西**：来源、筛选、列映射、写哪些 sheet、
    上传到哪张明道云表。
  · **老配置自动并成一段**：cfg 里没有 ``stages`` 时，用顶层的 zip/filter/
    column_map/template.sheets/mingdao 合成唯一一段。界面上不做任何操作，
    行为和以前完全一致。
  · 段的字段缺失时向顶层回退，所以手写配置时可以只写变化的部分。
"""

import copy
import json

# 这些键属于「整任务共用」，不进段
GLOBAL_KEYS = (
    "template", "images", "wecom", "wechat", "send_book", "notify", "schedule",
    "cleanup_after_run", "task_name", "output",
)

# 段内保存的明道云字段（授权、签名方式等仍在顶层 mingdao 里）
STAGE_MD_KEYS = (
    "push_enabled", "worksheet_id", "worksheet_name", "view_id",
    "mode", "detail", "field_map", "summary_cells", "key_control_id",
    "push_filter", "prefilter", "option_value_type", "on_existing",
)

DEFAULT_STAGE_NAME = "数据段"

# 默认「源文件里的哪个 sheet」= 空 = 第一个（和以前一样）


def _as_dict(v):
    return dict(v) if isinstance(v, dict) else {}


def _truthy(value, default=True):
    """配置里的布尔值可能存成字符串 "0"/"false"/""/None，别用 str(v) 直接判。"""
    if value is None:
        return default
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return value != 0
    return str(value).strip().lower() in ("1", "true", "yes", "on", "y", "t")


def _as_list(v):
    return [dict(x) for x in v if isinstance(x, dict)] if isinstance(v, list) else []


def stage_from_flat(cfg):
    """把顶层单段配置抽成一段（老配置兼容 + 界面镜像用）。"""
    cfg = cfg or {}
    md = _as_dict(cfg.get("mingdao"))
    tpl = _as_dict(cfg.get("template"))
    return {
        "name": str(cfg.get("_stage_name") or DEFAULT_STAGE_NAME + "1").strip(),
        "enabled": True,
        "on_missing": "skip",
        "source_sheet": str(cfg.get("source_sheet") or "").strip(),
        "zip": _as_dict(cfg.get("zip")),
        "filter": _as_dict(cfg.get("filter")),
        "type_convert": _as_dict(cfg.get("type_convert")),
        "column_map": _as_dict(cfg.get("column_map")),
        "sheets": _as_list(tpl.get("sheets")),
        "mingdao": {k: copy.deepcopy(md.get(k)) for k in STAGE_MD_KEYS if k in md},
    }


def _fill(stage, flat, idx):
    """段字段缺省时向顶层回退，并补齐默认值。"""
    st = _as_dict(stage)
    out = {
        "name": str(st.get("name") or f"{DEFAULT_STAGE_NAME}{idx + 1}").strip(),
        "enabled": bool(st.get("enabled", True)),
        # 源文件找不到时：skip=跳过本段继续 / fail=整个任务失败
        "on_missing": ("fail" if str(st.get("on_missing") or "").lower() == "fail"
                       else "skip"),
        "source_sheet": str(st.get("source_sheet") or "").strip(),
        "zip": _as_dict(st.get("zip")) or copy.deepcopy(flat["zip"]),
        "filter": (copy.deepcopy(_as_dict(st.get("filter")))
                   if "filter" in st else copy.deepcopy(flat["filter"])),
        "type_convert": (copy.deepcopy(_as_dict(st.get("type_convert")))
                         if "type_convert" in st
                         else copy.deepcopy(flat["type_convert"])),
        "column_map": (copy.deepcopy(_as_dict(st.get("column_map")))
                       if "column_map" in st
                       else copy.deepcopy(flat["column_map"])),
        "sheets": _as_list(st.get("sheets")) or copy.deepcopy(flat["sheets"]),
        "mingdao": {},
    }
    md_stage = _as_dict(st.get("mingdao"))
    for k in STAGE_MD_KEYS:
        if k in md_stage:
            out["mingdao"][k] = copy.deepcopy(md_stage[k])
        elif k in flat["mingdao"]:
            out["mingdao"][k] = copy.deepcopy(flat["mingdao"][k])
    return out


def normalize_stages(cfg):
    """返回该任务的段列表。没有 stages 就是「一段」，老配置零改动可用。"""
    cfg = cfg or {}
    flat = stage_from_flat(cfg)
    raw = cfg.get("stages")
    if not isinstance(raw, list) or not raw:
        return [flat]
    out = []
    for i, st in enumerate(raw):
        if not isinstance(st, dict):
            continue
        out.append(_fill(st, flat, i))
    return out or [flat]


def active_stages(cfg):
    """真正要跑的段（跳过 enabled=False 的）。"""
    return [s for s in normalize_stages(cfg) if s.get("enabled")]


def stage_titles(stages):
    """给日志用：数据段1(当日应装工单) 这样一眼看出写哪张表。"""
    out = []
    for i, st in enumerate(stages):
        name = st.get("name") or f"{DEFAULT_STAGE_NAME}{i + 1}"
        sheets = "、".join(str(s.get("sheet") or "").strip()
                           for s in (st.get("sheets") or [])
                           if str(s.get("sheet") or "").strip())
        out.append(f"{name}（{sheets}）" if sheets else name)
    return out


def merge_mingdao(global_md, stage_md, target_only=False):
    """全局授权 + 上传目标配置 → push() 要的完整 md_cfg。

    ``target_only=True``（界面用）：只从全局取**接口授权**，目标相关的键
    （工作表/字段映射/比对/筛选）一律只看 ``stage_md``，绝不从别处继承 ——
    否则两个目标会互相串（改一个另一个跟着变）。
    """
    g = _as_dict(global_md)
    if target_only:
        md = {k: copy.deepcopy(v) for k, v in g.items()
              if k in AUTH_KEYS or k in GLOBAL_BEHAVIOR_KEYS}
    else:
        md = copy.deepcopy(g)
    for k, v in _as_dict(stage_md).items():
        if v is not None and k not in ("uploads",):
            md[k] = copy.deepcopy(v)
    # detail / push_filter / prefilter 里的子项以目标为准，但要能继承全局
    if isinstance(md.get("detail"), dict):
        base = {} if target_only else _as_dict(g.get("detail"))
        d = dict(base)
        d.update(md["detail"])
        md["detail"] = d
    return md


def apply_stage_to_flat(cfg, stage):
    """把某一段铺回顶层字段 —— 界面切换段、以及旧代码读配置时用。"""
    cfg = cfg or {}
    st = stage or {}
    cfg["zip"] = copy.deepcopy(_as_dict(st.get("zip")))
    cfg["filter"] = copy.deepcopy(_as_dict(st.get("filter")))
    cfg["type_convert"] = copy.deepcopy(_as_dict(st.get("type_convert")))
    cfg["column_map"] = copy.deepcopy(_as_dict(st.get("column_map")))
    cfg["source_sheet"] = st.get("source_sheet") or ""
    tpl = _as_dict(cfg.get("template"))
    tpl["sheets"] = copy.deepcopy(_as_list(st.get("sheets")))
    cfg["template"] = tpl
    md = _as_dict(cfg.get("mingdao"))
    for k, v in _as_dict(st.get("mingdao")).items():
        md[k] = copy.deepcopy(v)
    cfg["mingdao"] = md
    return cfg


def flat_with_stage(cfg, idx):
    """复制一份 cfg，把第 idx 段铺到顶层（不改原对象）。"""
    cfg = copy.deepcopy(cfg or {})
    stages = normalize_stages(cfg)
    i = max(0, min(int(idx or 0), len(stages) - 1))
    apply_stage_to_flat(cfg, stages[i])
    cfg["_stage_index"] = i
    return cfg


def update_stage_from_flat(stage, cfg):
    """界面上改完一段后：用顶层字段更新这一段，保留段自身的元信息。

    ``name`` / ``enabled`` / ``on_missing`` 是「段的管理属性」，界面上有独立
    控件管它们；其余的（来源、筛选、列映射、sheet、明道云目标）都从控件来。
    """
    old = _as_dict(stage)
    new = stage_from_flat(cfg)
    new["name"] = str(old.get("name") or new.get("name") or DEFAULT_STAGE_NAME).strip()
    new["enabled"] = bool(old.get("enabled", True))
    new["on_missing"] = ("fail" if str(old.get("on_missing") or "").lower() == "fail"
                         else "skip")
    return new


def summarize(cfg):
    """一行摘要，写日志/界面提示用：共 3 段，启用 2 段。"""
    stages = normalize_stages(cfg)
    on = [s for s in stages if s.get("enabled")]
    return f"共 {len(stages)} 段，启用 {len(on)} 段"


# ---------------------------------------------------------------- 上传目标
#
# 段管的是「本地怎么长出来」：读哪份文件、怎么筛、写进哪张 sheet。
# 上传目标管的是「本地这张表往哪传」：读成品的哪张 sheet、传到哪张明道云
# 工作表、字段怎么对、拿什么比对。
#
# 以前这两件事绑在段里，于是「同一份本地数据要传到两个明道云工作表」时，
# 只能把这个段复制一遍（源文件、筛选、映射全抄一次），改一处要改两处。
# 现在拆开：一份成品可以挂多个上传目标，各自独立开关、独立比对。

UPLOAD_KEYS = ("name", "enabled", "stage", "sheet", "static", "mingdao")

# 只属于「明道云接口授权」的键：不属于任何一个上传目标，切目标时不动。
AUTH_KEYS = (
    "base_url", "app_key", "secret_key", "sign_mode", "sign_algo",
    "sign_order", "sign_use_timestamp", "sign_hmac", "sign_ts_unit",
    "sign_override", "sign_ts_override", "config_path", "push_enabled",
)

# 全局行为键：跟「传哪张表」无关，所有上传目标共用一份，target_only 时也要带上。
# round_digits = 数值列保留几位小数（0=原样）。以前只写在明细段里，于是
# 汇总上传那条路（upsert_row）完全不吃这个设置，只有明细那张表会取整。
#
# trigger_workflow（写入触发明道云工作流）**故意不在这里**：它是每个上传目标
# 各自一份（有的表挂着工作流、有的没挂），跟工作表/字段映射一样属于目标配置。
# 早先放进全局，导致勾一个目标等于全勾（2026-11-04 改回来）。
GLOBAL_BEHAVIOR_KEYS = ("round_digits",)


def _stage_sheet(stage):
    """这一段默认写进哪张 sheet（取第一个）。"""
    sheets = _as_list((stage or {}).get("sheets"))
    return str((sheets[0] if sheets else {}).get("sheet") or "").strip()


def _has_target_cfg(tgt):
    """这段里到底配过明道云没有（配过才值得迁成一个上传目标）。"""
    tgt = _as_dict(tgt)
    if str(tgt.get("worksheet_id") or "").strip():
        return True
    if _as_dict(tgt.get("detail")).get("col_map"):
        return True
    if _as_dict(tgt.get("field_map")):
        return True
    return False


def _one_upload(i, up, stages):
    """把一条 uploads 配置规范化成标准结构。"""
    si = up.get("stage")
    si = si if isinstance(si, int) and 0 <= si < len(stages) else None
    st = stages[si] if si is not None else None
    tgt = copy.deepcopy(_as_dict(up.get("mingdao")))
    # 兼容：目标字段直接写在 upload 上（手写配置时省一层）
    for k in STAGE_MD_KEYS:
        if k in up and k not in tgt:
            tgt[k] = copy.deepcopy(up[k])
    sheet = str(up.get("sheet") or "").strip()
    if not sheet:
        sheet = str(_as_dict(tgt.get("detail")).get("sheet") or "").strip()
    if not sheet and st:
        sheet = _stage_sheet(st)
    return {
        "name": str(up.get("name") or f"上传目标{i + 1}").strip(),
        "enabled": bool(up.get("enabled", True)),
        "stage": si,
        "sheet": sheet,
        # 上传前是否把这张表复制成静态表（LET/FILTER 动态数组表必须转）
        "static": copy.deepcopy(_as_dict(up.get("static"))) or {
            "mode": "auto", "source": "", "name": "", "keep": True},
        "mingdao": tgt,
    }


def normalize_uploads(cfg):
    """返回上传目标列表。上传目标**独立于数据段**，数量由用户自己定。

    新格式：``cfg["mingdao"]["uploads"] = [...]``，每项

        {"name": "装机反馈", "enabled": True, "stage": 0,
         "sheet": "全量工单", "mingdao": {目标工作表/字段映射/比对...}}

    规则（重要）：
      * 存了 ``uploads``（哪怕是空列表）就**只按它来**，一个段也只对应
        一个目标、两个段也可以只用一个目标；
      * 只有配置文件里**根本没有** ``uploads`` 这个键（老版本存的任务），
        才按「每段里配过明道云就迁一个目标」还原一次，之后由用户自己管。
    """
    cfg = cfg or {}
    out = _normalize_uploads_impl(cfg)
    _backfill_trigger_workflow(cfg, out)
    return out


def _backfill_trigger_workflow(cfg, uploads):
    """给老任务补 ``trigger_workflow``（2026-11-04 之后才按目标分开存）。

    以前它是全局一份、写在顶层 ``mingdao`` 里，所有目标共用；现在每个目标
    自己存一份（有的表挂工作流、有的没挂）。老任务的目标里根本没有这个键，
    不补的话用户之前勾的那个就白勾了 —— 只有「所有目标都没这个键」才判定
    是老任务，用顶层那份统一填上；只要有一个目标自己带了，就说明是新格式，
    缺的那个就是真的没勾，不碰。
    """
    md = _as_dict((cfg or {}).get("mingdao"))
    if "trigger_workflow" not in md:
        return
    if any("trigger_workflow" in _as_dict(u.get("mingdao"))
           for u in uploads or []):
        return
    for u in uploads or []:
        if not isinstance(u.get("mingdao"), dict):
            u["mingdao"] = {}
        u["mingdao"].setdefault("trigger_workflow", md.get("trigger_workflow"))


def _normalize_uploads_impl(cfg):
    cfg = cfg or {}
    md = _as_dict(cfg.get("mingdao"))
    stages = normalize_stages(cfg)
    raw = md.get("uploads")
    has_key = isinstance(raw, list)

    if has_key:
        out = [_one_upload(i, up, stages)
               for i, up in enumerate(raw or []) if isinstance(up, dict)]
        if out:
            return out
        # 列表是空的：先看顶层那份（老任务、或刚加上这个功能时还没建过目标），
        # 配过就拿它当一个目标，别把人家配好的东西弄丢；没配过才继续往下走。
        if _has_target_cfg(md):
            return [{
                "name": "上传目标1", "enabled": bool(md.get("push_enabled", True)),
                "stage": 0 if len(stages) == 1 else None,
                "sheet": (str(_as_dict(md.get("detail")).get("sheet") or "").strip()
                          or (_stage_sheet(stages[0]) if len(stages) == 1 else "")),
                "mingdao": {k: copy.deepcopy(md.get(k)) for k in STAGE_MD_KEYS
                            if k in md},
            }]

    # 老任务（那时还没有「上传目标」这个概念）：按段迁移，只做这一次。
    # 迁移时把「配置一模一样」的段合并成一个目标 —— 多段任务的明道云配置
    # 常常都是从顶层抄下来的同一份，不合并的话用户一打开就看到一串重复目标。
    out = []
    seen = {}
    for i, st in enumerate(stages):
        tgt = _as_dict(st.get("mingdao"))
        if not _has_target_cfg(tgt):
            continue
        sheet = (str(_as_dict(tgt.get("detail")).get("sheet") or "").strip()
                 or _stage_sheet(st))
        sig = json.dumps({"sheet": sheet, "md": tgt}, sort_keys=True,
                         ensure_ascii=False, default=str)
        if sig in seen:
            continue
        seen[sig] = i
        out.append({
            "name": str(st.get("name") or f"数据段{i + 1}").strip(),
            "enabled": bool(st.get("enabled", True)),
            "stage": i,
            "sheet": sheet,
            "mingdao": copy.deepcopy(tgt),
        })
    if out:
        return out
    # 老任务但一段都没配过明道云：沿用顶层那份，算一个目标
    return [{
        "name": "上传目标1", "enabled": True,
        "stage": 0 if len(stages) == 1 else None,
        "sheet": (str(_as_dict(md.get("detail")).get("sheet") or "").strip()
                  or (_stage_sheet(stages[0]) if len(stages) == 1 else "")),
        "mingdao": {k: copy.deepcopy(md.get(k)) for k in STAGE_MD_KEYS
                    if k in md},
    }]


def upload_titles(uploads):
    """给日志/下拉用：名称（目标工作表）。"""
    out = []
    for i, up in enumerate(uploads or []):
        name = up.get("name") or f"上传目标{i + 1}"
        ws = str(_as_dict(up.get("mingdao")).get("worksheet_name")
                 or _as_dict(up.get("mingdao")).get("worksheet_id") or "").strip()
        out.append(f"{name}（{ws}）" if ws else name)
    return out


def build_uploads(stages_cfg, targets):
    """把「段 + 目标」合成 uploads 列表（界面保存 / 迁移旧配置时用）。

    ``targets``：每段的目标配置列表，下标与段对齐。
    """
    out = []
    for i, st in enumerate(stages_cfg or []):
        tgt = (targets or [])[i] if i < len(targets or []) else {}
        out.append({
            "name": str(tgt.get("name") or st.get("name") or f"上传目标{i + 1}"),
            "enabled": bool(tgt.get("enabled", True)),
            "stage": i,
            "sheet": str(tgt.get("sheet") or _stage_sheet(st)),
            "mingdao": copy.deepcopy(_as_dict(tgt.get("mingdao"))),
        })
    return out
