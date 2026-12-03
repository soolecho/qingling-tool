# -*- coding: utf-8 -*-
"""任务配置文件管理 —— 一个任务 = 一个 tasks/<任务名>.task.json。

设计原则（这是整个工具的「单一定义源」）：
  一个任务的**全部**设置都只存在这一个文件里，包括
    · 表格怎么跑：压缩包来源（文件夹自动取最新 / 指定文件）、密码、输出目录
    · 怎么筛选对比：筛选开关与条件、列映射、明道云预过滤
    · 写成什么样：通报表模板、写入 sheet/起始列/公式列、要截的图
    · 推到哪：企业微信、明道云（每个任务的工作表/视图/字段对照都不一样）
    · 怎么定时跑：启用、每日时间、跑完是否自动推送、看门狗时长

文件结构（JSON，可以用记事本直接改）：
{
  "_meta":    {"task_name": "...", "version": 2, "created_at": "...", "updated_at": "..."},
  "schedule": {"enabled": true, "time": "08:30", "push": true,
               "max_runtime_sec": 1800, "last_run": "...", "last_status": "...", "last_error": ""},
  "zip": {...}, "filter": {...}, "template": {...}, "column_map": {...},
  "images": [...], "wecom": {...}, "mingdao": {...}
}

双击：每个任务旁边会自动生成同名 .cmd（`tasks/青岛装机清零.cmd`），
双击它 = 用界面打开这个任务文件，改完点保存即写回同一个文件。
"""

import copy
import glob
import json
import os
import sys
import time
from datetime import datetime

import app_paths
import task_lock
from defaults import DEFAULT_CONFIG, DEFAULT_TASK_SCHEDULE

# 打包成 exe 后，任务是放在 exe 旁边（而不是打包目录里）
BASE_DIR = app_paths.base_dir()
TASKS_DIR = os.path.join(BASE_DIR, "tasks")
SUFFIX = ".task.json"
TIME_FMT = "%Y-%m-%d %H:%M:%S"


# ------------------------------------------------------------------ 基础

def _now():
    return datetime.now().strftime(TIME_FMT)


def ensure_dir():
    os.makedirs(TASKS_DIR, exist_ok=True)


def safe_name(name):
    """任务名 → 文件名（去掉 Windows 非法字符）。"""
    s = "".join(ch for ch in str(name or "")
                if ch not in r'<>:"/\|?*').strip().strip(".")
    return s or "未命名任务"


def task_path(name):
    """任务名 → 配置文件绝对路径。"""
    return os.path.join(TASKS_DIR, f"{safe_name(name)}{SUFFIX}")


def launcher_path(path):
    """任务配置文件 → 同名双击启动器（.cmd）。"""
    base = os.path.basename(path)
    if base.endswith(SUFFIX):
        base = base[: -len(SUFFIX)]
    return os.path.join(os.path.dirname(path) or TASKS_DIR, f"{base}.cmd")


def task_name(path):
    """任务显示名：**以文件名为准**。

    为什么不优先 _meta.task_name：复制任务文件换个名字（换电脑、做变体）
    时，_meta 里写的还是旧名字，两个任务就会显示同名，用户分不清哪个是哪个。
    文件名是用户直接看到、直接操作的东西，以它为准不会错位；界面上的
    「重命名」本来也是文件名和 _meta 一起改的，两边不会打架。
    """
    base = os.path.basename(str(path or ""))
    if base.endswith(SUFFIX):
        base = base[: -len(SUFFIX)]
    base = base.strip()
    if base:
        return base
    # 文件名解析不出来（极少见，比如路径为空）再用 _meta 兜底
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        nm = ((data.get("_meta") or {}).get("task_name") or "").strip()
        if nm:
            return nm
    except Exception:
        pass
    return "未命名任务"


def list_task_files():
    """所有任务配置文件（按名字排序）。"""
    ensure_dir()
    files = glob.glob(os.path.join(TASKS_DIR, "*" + SUFFIX))
    return sorted(files, key=lambda p: os.path.basename(p))


def is_task_file(path):
    """判断一个 json 是不是任务文件（后缀匹配或内含 schedule 段）。"""
    if not path or not os.path.isfile(path):
        return False
    if path.endswith(SUFFIX):
        return True
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        return isinstance(data, dict) and isinstance(data.get("schedule"), dict)
    except Exception:
        return False


# ------------------------------------------------------------------ 读写

def _norm_hhmm(value):
    """'8:5' / '08:05' → '08:05'；不合法返回 ''。

    这里自带一份（不去 import scheduler）：scheduler 是 import task_store 的，
    反过来引用会循环导入。
    """
    parts = str(value or "").strip().split(":")
    if len(parts) != 2:
        return ""
    try:
        h, m = int(parts[0]), int(parts[1])
    except ValueError:
        return ""
    if 0 <= h <= 23 and 0 <= m <= 59:
        return f"{h:02d}:{m:02d}"
    return ""


def _norm_sched(sched):
    """schedule 段的 time / times 对齐（times 为准，time 只做兼容）。

    老任务文件里只有一个 "time"，新版本写的是 "times": [...]。
    这里统一归一，保证磁盘上两者永远一致：time 恒等于 times[0]。
    """
    out = dict(sched or {})
    raw = out.get("times")
    if isinstance(raw, str):
        raw = raw.replace("，", ",").replace(";", ",").replace("；", ",").split(",")
    if not isinstance(raw, (list, tuple, set)):
        raw = []
    times = []
    for item in raw:
        t = _norm_hhmm(item)
        if t and t not in times:
            times.append(t)
    if not times:                      # 没有 times 就退回老的单个 time
        t = _norm_hhmm(out.get("time"))
        if t:
            times.append(t)
    out["times"] = sorted(times)
    out["time"] = out["times"][0] if out["times"] else ""
    return out


def _merge(default, value):
    """把默认值合并进读到的配置（缺字段补默认，多余字段保留）。"""
    if isinstance(default, dict):
        out = copy.deepcopy(default)
        if isinstance(value, dict):
            for k, v in value.items():
                out[k] = _merge(default[k], v) if k in default else copy.deepcopy(v)
        return out
    if value is None:
        return copy.deepcopy(default)
    return copy.deepcopy(value)


def read_task(path):
    """读任务文件 → 完整配置 dict（已补齐默认值）。"""
    data = {}
    if path and os.path.exists(path):
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        if not isinstance(data, dict):
            data = {}
    cfg = _merge(DEFAULT_CONFIG, data)      # 只合并业务段
    # 保留默认里没有的自定义键
    for k, v in data.items():
        if k not in cfg and k not in ("_meta", "schedule"):
            cfg[k] = v
    sched = copy.deepcopy(DEFAULT_TASK_SCHEDULE)
    if isinstance(data.get("schedule"), dict):
        sched.update(data["schedule"])
        # 老文件只有 time、没有 times：先把默认的 times 清掉，
        # 否则默认的 ["08:30"] 会把用户设的 time（比如 09:15）顶掉
        if "times" not in data["schedule"]:
            sched["times"] = []
    cfg["schedule"] = _norm_sched(sched)
    meta = {"task_name": task_name(path) if path else "未命名任务",
            "version": 2, "created_at": _now(), "updated_at": _now()}
    if isinstance(data.get("_meta"), dict):
        meta.update(data["_meta"])
        meta["task_name"] = (meta.get("task_name") or "").strip() \
            or (task_name(path) if path else "未命名任务")
    cfg["_meta"] = meta
    return cfg


def _newer_runtime(old_sched, new_sched):
    """运行时状态取「更新的那份」，避免界面旧状态把刚跑完的结果写回去。"""
    if not isinstance(old_sched, dict):
        return new_sched
    out = dict(new_sched)
    ol = str(old_sched.get("last_run") or "")
    nl = str(out.get("last_run") or "")
    if ol > nl:   # "YYYY-MM-DD HH:MM:SS" 字符串比较等价于时间比较
        out["last_run"] = ol
        out["last_status"] = old_sched.get("last_status", "")
        out["last_error"] = old_sched.get("last_error", "")
    return out


def _replace_retry(tmp, path, tries=6, delay=0.05):
    """os.replace 的短重试。

    Windows 上刚写完的临时文件常被 Defender 实时扫描或资源管理器短暂占用，
    os.replace 会抛 WinError 5（拒绝访问）/ 32（正被使用）。这种占用几十毫秒
    就放，重试几次就过去了；真被别的程序长时间打开（比如同时开了两个实例），
    重试完照样抛出来，不会把问题藏掉。
    """
    last = None
    for i in range(tries):
        try:
            os.replace(tmp, path)
            return
        except PermissionError as e:
            last = e
            time.sleep(delay * (i + 1))
    try:
        os.remove(tmp)          # 别把 .tmp 留在任务目录里
    except OSError:
        pass
    raise last


def _read_raw(path):
    """读磁盘上的任务文件原样内容（不存在/坏掉返回 None）。"""
    if not path or not os.path.exists(path):
        return None
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else None
    except Exception:
        return None


def write_task(path, cfg, preserve_runtime=True, force=False):
    """整份写回任务文件（原子写），返回路径。

    **任务上了配置锁就拒绝写**，抛 ``task_lock.TaskLocked`` —— 这是「防误点」
    的最后一道闸：界面上控件已经禁用了，但切换任务时的「顺手保存」、抓取
    导入后的自动落盘、各处 _save_config 都会走到这里，必须在这一层拦住，
    否则总有漏网的路径把锁定任务改掉。

    放行条件（任一）：
      · 文件本身没上锁；
      · 本次运行里输对过密码（``task_lock.unlock_session``）；
      · 明确 ``force=True``（给「上锁」本身这种必要写入留的口子）。
    """
    ensure_dir()
    old = _read_raw(path)
    if not force and task_lock.is_locked(old) \
            and not task_lock.is_unlocked(path):
        raise task_lock.TaskLocked(task_name(path), task_lock.hint_of(old))
    data = {k: v for k, v in cfg.items() if k not in ("_meta", "schedule")}
    meta = dict(cfg.get("_meta") or {})
    meta["task_name"] = (meta.get("task_name") or "").strip() or task_name(path)
    meta["version"] = 2
    meta.setdefault("created_at", _now())
    meta["updated_at"] = _now()
    sched = copy.deepcopy(DEFAULT_TASK_SCHEDULE)
    sched.update(cfg.get("schedule") or {})
    if "times" not in (cfg.get("schedule") or {}):
        sched["times"] = []
    if preserve_runtime and old:
        sched = _newer_runtime(old.get("schedule"), sched)
    sched = _norm_sched(sched)          # times/time 落盘前对齐
    out = {"_meta": meta, "schedule": sched}
    out.update(data)
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, indent=2)
    _replace_retry(tmp, path)
    write_launcher(path)
    return path


# 运行状态（程序自己记的，不属于用户配的东西）—— 任务上锁也照写
RUNTIME_KEYS = ("last_run", "last_status", "last_error")


def update_schedule(path, values):
    """只改 schedule 段，文件其余内容原样保留。

    为什么单独一个函数：定时器跑完要落 last_run/last_status，
    如果走整份写回，会把用户界面上还没保存的编辑一起冲掉。

    **任务上了配置锁也照写运行状态**（`RUNTIME_KEYS`）：这里记的是「跑没跑、
    成功没成功」，不是用户配的东西 —— 锁了以后界面上还得能看出任务跑过没有。
    但 `enabled` / `times` / `push` 这些是**配置**，锁定任务一律不认
    （定时页那个「启用」勾选框可以勾任何任务，包括别人的），要改先解锁。
    """
    if not path or not os.path.exists(path):
        return False
    data = {}
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
    except Exception:
        return False
    if not isinstance(data, dict):
        return False
    sched = dict(data.get("schedule") or {})
    vals = dict(values or {})
    if task_lock.is_locked(data) and not task_lock.is_unlocked(path):
        # 锁定的任务：只认运行状态，配置项一个都不写
        vals = {k: v for k, v in vals.items() if k in RUNTIME_KEYS}
        if not vals:
            return False
    if "times" not in vals and "time" in vals:
        # 只给了老的单个 time（老界面/老脚本）：让 time 说了算，
        # 否则文件里原有的 times 会把新改的时间顶掉
        sched["times"] = []
    for k, v in vals.items():
        if v is not None:
            sched[k] = v
    data["schedule"] = _norm_sched(sched)
    meta = dict(data.get("_meta") or {})
    meta["updated_at"] = _now()
    data["_meta"] = meta
    tmp = path + ".tmp"
    try:
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        _replace_retry(tmp, path)
        return True
    except Exception:
        return False


def write_launcher(path):
    """给任务生成双击启动器（.cmd，GBK 编码以兼容中文文件名）。"""
    cmd_path = launcher_path(path)
    if app_paths.is_frozen():
        # 打包成 exe 后没有 main.py 可调，启动器直接指向 exe，
        # 这样双击 tasks\xxx.cmd 依然能打开对应任务（目标机器不用装 Python）
        exe = os.path.abspath(sys.argv[0] or "") or os.path.abspath(
            sys.executable or "")
        content = (
            "@echo off\r\n"
            "rem 双击本文件 = 用界面打开任务 [%s]\r\n"
            "start \"\" \"%s\" --task \"%%~dp0%s\"\r\n"
        ) % (task_name(path), exe, os.path.basename(path))
        try:
            with open(cmd_path, "w", encoding="gbk", errors="replace",
                      newline="") as f:
                f.write(content)
        except Exception:
            pass
        return cmd_path
    rel = os.path.relpath(path, os.path.dirname(cmd_path) or BASE_DIR)
    content = (
        "@echo off\r\n"
        "rem 双击本文件 = 用界面打开任务 [%s]\r\n"
        "cd /d \"%%~dp0..\"\r\n"
        "set \"QL_TASK=%%~dp0%s\"\r\n"
        "where pythonw >nul 2>nul\r\n"
        "if %%errorlevel%%==0 (\r\n"
        "  start \"\" pythonw \"%%~dp0..\\main.py\" --task \"%%QL_TASK%%\"\r\n"
        ") else (\r\n"
        "  start \"\" python \"%%~dp0..\\main.py\" --task \"%%QL_TASK%%\"\r\n"
        ")\r\n"
    ) % (task_name(path), rel)
    try:
        with open(cmd_path, "w", encoding="gbk", errors="replace",
                  newline="") as f:
            f.write(content)
    except Exception:
        pass
    return cmd_path


def ensure_launchers():
    """启动时给所有任务补齐双击启动器。"""
    for p in list_task_files():
        if not os.path.exists(launcher_path(p)):
            write_launcher(p)


# ------------------------------------------------------------------ 新建 / 改名 / 删除

def new_task_data(name, base_cfg=None):
    """新任务初始内容：可基于某份配置（另存为），否则用默认值。"""
    if base_cfg:
        cfg = copy.deepcopy({k: v for k, v in base_cfg.items()
                             if k not in ("_meta", "schedule")})
        cfg = _merge(DEFAULT_CONFIG, cfg)
        sched = copy.deepcopy(DEFAULT_TASK_SCHEDULE)
        sched.update(copy.deepcopy(base_cfg.get("schedule") or {}))
        # 新任务是「还没跑过」的状态：保留运行方式，清掉上次运行记录
        sched["last_run"] = ""
        sched["last_status"] = ""
        sched["last_error"] = ""
    else:
        cfg = copy.deepcopy(DEFAULT_CONFIG)
        sched = copy.deepcopy(DEFAULT_TASK_SCHEDULE)
    cfg["_meta"] = {"task_name": safe_name(name), "version": 2,
                    "created_at": _now(), "updated_at": _now()}
    cfg["schedule"] = sched
    return cfg


def unique_name(name):
    """任务名去重：重名自动加 (2)(3)…"""
    base = safe_name(name)
    exist = {os.path.basename(p)[: -len(SUFFIX)] for p in list_task_files()}
    if base not in exist:
        return base
    i = 2
    while f"{base}({i})" in exist:
        i += 1
    return f"{base}({i})"


def create_task(name, base_cfg=None):
    """按名字新建任务文件，返回 (路径, 配置)。"""
    nm = unique_name(name)
    path = task_path(nm)
    cfg = new_task_data(nm, base_cfg)
    write_task(path, cfg)
    return path, cfg


def _guard_locked(path, what):
    """锁定任务不许改名/删除（都是「一下就找不回来」的操作）。"""
    raw = _read_raw(path)
    if task_lock.is_locked(raw) and not task_lock.is_unlocked(path):
        raise task_lock.TaskLocked(
            task_name(path), task_lock.hint_of(raw), action=what)


def rename_task(path, new_name):
    """改名（文件跟着改名，启动器重建），返回新路径。"""
    _guard_locked(path, "重命名")
    nm = safe_name(new_name)
    new_path = task_path(nm)
    data = read_task(path)
    data["_meta"]["task_name"] = nm
    old_cmd = launcher_path(path)
    if os.path.abspath(new_path) != os.path.abspath(path) and os.path.exists(new_path):
        raise FileExistsError(f"任务名已存在: {nm}")
    write_task(new_path, data)
    if os.path.abspath(new_path) != os.path.abspath(path):
        try:
            os.remove(path)
        except OSError:
            pass
        try:
            if os.path.exists(old_cmd):
                os.remove(old_cmd)
        except OSError:
            pass
    return new_path


def delete_task(path, remove_launcher=True):
    """删除任务文件（连带双击启动器）。锁定任务要先解锁。"""
    _guard_locked(path, "删除")
    try:
        os.remove(path)
    except OSError as e:
        raise OSError(f"删除失败: {e}")
    if remove_launcher:
        cmd = launcher_path(path)
        try:
            if os.path.exists(cmd):
                os.remove(cmd)
        except OSError:
            pass


# ------------------------------------------------------------------ 上次打开的任务

def _last_file():
    return os.path.join(TASKS_DIR, "_last_task.txt")


def set_last_task(path):
    """记住上次打开的任务，下次不带参数启动时直接打开它。"""
    try:
        ensure_dir()
        with open(_last_file(), "w", encoding="utf-8") as f:
            f.write(os.path.abspath(path))
    except Exception:
        pass


def get_last_task():
    """上次打开的任务路径；不存在或已删除返回 ''。"""
    try:
        with open(_last_file(), "r", encoding="utf-8") as f:
            p = f.read().strip()
        return p if p and os.path.exists(p) else ""
    except Exception:
        return ""


# ------------------------------------------------------------------ 兼容 / 迁移

def ensure_default_task():
    """首次启动：把根目录已有的 config*.json 迁成任务文件（只做一次）。

    返回 (当前应打开的任务路径, 是否有迁移动作)。
    """
    ensure_dir()
    files = list_task_files()
    if files:
        return files[0], False

    migrated = []
    legacy = [p for p in sorted(glob.glob(os.path.join(BASE_DIR, "config*.json")))
              if not os.path.basename(p).startswith("config.example")]
    for p in legacy:
        base = os.path.basename(p)
        nm = "默认任务" if base == "config.json" else \
            os.path.basename(p)[len("config"):-len(".json")].strip(". ") or "默认任务"
        try:
            with open(p, "r", encoding="utf-8") as f:
                cfg = json.load(f)
            if not isinstance(cfg, dict):
                continue
            # 老的 schedule.json 里的定时设置并进默认任务
            sched = copy.deepcopy(DEFAULT_TASK_SCHEDULE)
            if os.path.exists(os.path.join(BASE_DIR, "schedule.json")):
                try:
                    with open(os.path.join(BASE_DIR, "schedule.json"),
                              "r", encoding="utf-8") as f:
                        sch = json.load(f)
                    t = (sch.get("tasks") or [{}])[0]
                    if t.get("time"):
                        sched.update({"enabled": bool(t.get("enabled")),
                                      "time": t.get("time"),
                                      "push": bool(t.get("push", True)),
                                      "last_run": t.get("last_run", ""),
                                      "last_status": t.get("last_status", ""),
                                      "last_error": t.get("last_error", "")})
                    if sch.get("max_runtime_sec"):
                        sched["max_runtime_sec"] = int(sch["max_runtime_sec"])
                except Exception:
                    pass
            cfg["schedule"] = sched
            cfg["_meta"] = {"task_name": safe_name(nm), "version": 2,
                            "created_at": _now(), "updated_at": _now(),
                            "migrated_from": base}
            path = task_path(nm)
            write_task(path, read_task_from_dict(cfg, path))
            migrated.append(path)
        except Exception:
            continue

    if migrated:
        return migrated[0], True
    path, _ = create_task("默认任务")
    return path, True


def read_task_from_dict(cfg, path):
    """把裸 dict 规整成完整任务配置（供迁移用，不读盘）。"""
    data = cfg if isinstance(cfg, dict) else {}
    out = _merge(DEFAULT_CONFIG, data)
    sched = copy.deepcopy(DEFAULT_TASK_SCHEDULE)
    if isinstance(data.get("schedule"), dict):
        sched.update(data["schedule"])
        if "times" not in data["schedule"]:
            sched["times"] = []
    out["schedule"] = _norm_sched(sched)
    meta = {"task_name": task_name_of(data, path), "version": 2,
            "created_at": _now(), "updated_at": _now()}
    if isinstance(data.get("_meta"), dict):
        meta.update(data["_meta"])
    out["_meta"] = meta
    return out


def task_name_of(data, path):
    """同 task_name：以文件名为准，_meta 只兜底（见 task_name 的说明）。"""
    base = os.path.basename(str(path or ""))
    if base.endswith(SUFFIX):
        base = base[: -len(SUFFIX)]
    base = base.strip()
    if base:
        return base
    return ((data.get("_meta") or {}).get("task_name") or "").strip() \
        or "未命名任务"


# ---------------------------------------------------------------- 配置差异（自查用）

def _short(v, n=60):
    """把配置值压成一行短文本，日志里好读。"""
    if v is None:
        return "空"
    if isinstance(v, bool):
        return "是" if v else "否"
    if isinstance(v, (list, tuple)):
        if not v:
            return "[]（空）"
        parts = [_short(x, 18) for x in list(v)[:6]]
        more = f"…共 {len(v)} 项" if len(v) > 6 else ""
        return "[" + ", ".join(parts) + "]" + more
    if isinstance(v, dict):
        if not v:
            return "{}（空）"
        return "{" + "、".join(f"{k}={_short(x, 14)}"
                              for k, x in list(v.items())[:4]) + \
            ("…" if len(v) > 4 else "") + "}"
    s = str(v).strip()
    if s == "":
        return "空字符串"
    return s if len(s) <= n else s[:n] + "…"


def _same(a, b):
    """配置值是不是「实际上一样」。

    ``None`` 和 ``""`` 在很多字段里同义（界面没填 vs 存成空串），报出来只是
    噪音；但 ``False`` 和 ``0``、``"false"`` 和 ``False`` 语义不同，要算改动。
    """
    if a is None and b in ("", None):
        return True
    if b is None and a in ("", None):
        return True
    if type(a) is not type(b):
        return False
    return a == b


def diff_cfg(old, new, prefix="", out=None, max_items=400):
    """比较两份配置，返回 [(路径, 旧值, 新值), ...]。

    只用来「把改动写进日志」，让人能追到「配置是什么时候、变成什么样的」。
    跳过 ``_`` 开头的内部键（_stage_index / _meta 这类，每次都会动）。
    """
    if out is None:
        out = []
    if len(out) >= max_items:
        return out
    if not isinstance(old, dict) or not isinstance(new, dict):
        if not _same(old, new):
            out.append((prefix or "(根)", old, new))
        return out
    for k in sorted(set(old) | set(new), key=str):
        if str(k).startswith("_"):
            continue
        p = f"{prefix}.{k}" if prefix else str(k)
        a, b = old.get(k), new.get(k)
        if isinstance(a, dict) and isinstance(b, dict):
            diff_cfg(a, b, p, out, max_items)
        elif isinstance(a, list) and isinstance(b, list):
            if (len(a) == len(b) and a
                    and all(isinstance(x, dict) for x in list(a) + list(b))):
                # 两边都是「同样长度的对象列表」（抓取项 / 数据段 / 上传目标）：
                # 逐项比，路径带上名字，这样日志能直接说「运行工单.url 变了」
                for i, (x, y) in enumerate(zip(a, b)):
                    nm = (x.get("name") or y.get("name")
                          or x.get("table") or "")
                    diff_cfg(x, y, f"{p}[{nm or i + 1}]", out, max_items)
            elif not _same(a, b):
                out.append((p, a, b))
        elif not _same(a, b):
            out.append((p, a, b))
        if len(out) >= max_items:
            break
    return out


def format_diff(changes, limit=20):
    """diff_cfg 结果 → 一眼能读的几行（超出部分合并成一句）。"""
    lines = []
    for path, a, b in list(changes)[:limit]:
        lines.append(f"  {path}: {_short(a)} → {_short(b)}")
    left = len(changes) - len(lines)
    if left > 0:
        lines.append(f"  …另有 {left} 处改动")
    return lines
