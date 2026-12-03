# -*- coding: utf-8 -*-
"""备份/移植：把任务配置 + 模板等文件打包成一个 .apbk 备份包，
到另一台电脑上双击（或程序里导入）即可还原，路径自动重映射。

打包内容（manifest.json 记账）：
- tasks/<名>.task.json            任务配置（导入时路径重映射后写入）
- files/<序号>                    模板/配置等小文件（导入时按重映射后的路径释放）
- manifest.json                   版本、原始路径清单（files/dirs/roots）

路径重映射规则（auto_mapping）：
- 老电脑的 C:\\Users\\<旧用户>\\... → 新电脑 C:\\Users\\<新用户>\\...（同名子目录保留）
- 非用户目录的绝对路径（如 D:\\数据）默认原样保留，导入界面里可以手动改
- 纯代码模块，不许 import PyQt（run_once / 测试都要能用）
"""
import json
import os
import re
import sys
import time
import zipfile

MANIFEST_NAME = "manifest.json"
APP_TAG = "auto-push-backup"
BACKUP_EXT = ".apbk"
# 打包进去的文件：只收这些扩展名（模板/配置类），且单文件 ≤ 64MB
FILE_EXTS = {".xlsx", ".xlsm", ".xls", ".json", ".csv", ".txt", ".ini", ".cmd"}
MAX_FILE_MB = 64
# 任务 JSON 里这些键下的字符串值按路径对待（绝对路径才会被重映射）
DIR_KEYS = {"dir", "save_dir", "output_dir", "image_dir", "config_path", "path"}


# 这些键下的路径是「目录」性质的（不存在也该在导入时建出来）；
# path/config_path 指向的是文件，不存在就只能等模板做好，不能瞎建
DIR_ONLY_KEYS = {"dir", "save_dir", "output_dir", "image_dir"}


# ---------------------------------------------------------------- 路径收集

def _is_abs_win(s):
    return bool(re.match(r"^[A-Za-z]:[\\/]", s)) or s.startswith("\\\\")


def scan_paths(cfg):
    """递归扫一份任务配置 dict，返回 (files, dirs, missing_files,
    missing_dirs) 四组绝对路径。

    files        = 现在就存在的文件（导出时打包）
    dirs         = 现在就存在的目录（导入时建出来，不搬内容）
    missing_files= 配置里写了但本机不存在的文件路径（只重映射，不建）
    missing_dirs = 目录性质的路径，老电脑上还没有（导入时照样建）
    """
    files, dirs, missing_f, missing_d = [], [], [], []
    seen = set()

    def add(s, key):
        p = s.strip()
        if not p or p in seen or not _is_abs_win(p):
            return
        seen.add(p)
        norm = os.path.normpath(p)
        if os.path.isfile(norm):
            files.append(norm)
        elif os.path.isdir(norm):
            dirs.append(norm)
        elif key in DIR_ONLY_KEYS:
            missing_d.append(norm)
        else:
            missing_f.append(norm)

    def walk(o):
        if isinstance(o, dict):
            for k, v in o.items():
                if isinstance(v, str) and k in DIR_KEYS:
                    add(v, k)
                else:
                    walk(v)
        elif isinstance(o, list):
            for v in o:
                walk(v)

    walk(cfg)
    return files, dirs, missing_f, missing_d


def path_roots(paths):
    """把一组绝对路径归并成「根」清单（映射界面的旧路径列）。

    C:\\Users\\<用户>\\... 的根 = C:\\Users\\<用户>
    其余绝对路径的根 = 盘符:\\ + 第一个目录段
    """
    roots = set()
    for p in paths:
        parts = re.split(r"[\\/]+", p)
        if len(parts) >= 3 and parts[1].lower() == "users":
            roots.add("\\".join(parts[:3]))          # X:\Users\<用户>
        else:
            # 非用户目录：根 = 该路径的上一级（映射粒度落在项目文件夹上）
            parent = os.path.dirname(os.path.normpath(p))
            if parent and len(parent) > 3:
                roots.add(parent)
    return sorted(roots)


def collect_paths_from_tasks(task_paths, log=print):
    """扫多个任务文件，汇总 (files, dirs, missing_f, missing_d, roots)。"""
    all_f, all_d, all_mf, all_md = set(), set(), set(), set()
    for tp in task_paths:
        try:
            with open(tp, encoding="utf-8") as f:
                cfg = json.load(f)
        except Exception as e:
            log(f"⚠ 跳过任务 {os.path.basename(tp)}（读不了：{e}）")
            continue
        fs, ds, mf, md = scan_paths(cfg)
        all_f.update(fs)
        all_d.update(ds)
        all_mf.update(mf)
        all_md.update(md)
    all_paths = sorted(all_f | all_d | all_mf | all_md)
    return (sorted(all_f), sorted(all_d), sorted(all_mf), sorted(all_md),
            path_roots(all_paths))


# ---------------------------------------------------------------- 导出

def collect_backup(out_path, task_paths=None, tasks_dir=None,
                   include_files=True, log=print):
    """把任务配置（+模板等文件）打包成 .apbk。返回 manifest dict。"""
    import task_store
    if tasks_dir is None:
        tasks_dir = task_store.TASKS_DIR
    if task_paths is None:
        task_paths = sorted(
            os.path.join(tasks_dir, n) for n in os.listdir(tasks_dir)
            if n.endswith(".task.json"))
    if not task_paths:
        raise RuntimeError("没有可备份的任务配置文件")

    files, dirs, missing_f, missing_d, roots = \
        collect_paths_from_tasks(task_paths, log)
    os.makedirs(os.path.dirname(os.path.abspath(out_path)) or ".",
                exist_ok=True)
    manifest = {
        "app": APP_TAG,
        "version": 1,
        "created": time.strftime("%Y-%m-%d %H:%M:%S"),
        "tasks": [os.path.basename(p) for p in task_paths],
        "files": {},          # arcname -> 原始绝对路径
        "dirs": dirs,
        "missing_dirs": missing_d,
        "missing_files": missing_f,
        "roots": roots,
    }
    packed = 0
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED,
                         compresslevel=9) as z:
        for tp in task_paths:
            z.write(tp, "tasks/" + os.path.basename(tp))
        # 站点登录会话（账号/密码/Cookie）跟着走：换电脑导出时带上。
        # Cookie 在新电脑上多半要重新登录，但账号密码省得重输。
        import app_paths
        sess_path = os.path.join(app_paths.base_dir(), "site_sessions.json")
        if os.path.exists(sess_path):
            z.write(sess_path, "site_sessions.json")
            manifest["site_sessions"] = True
        if include_files:
            for p in files:
                ext = os.path.splitext(p)[1].lower()
                if ext not in FILE_EXTS:
                    log(f"⚠ 不打包 {p}（{ext or '无扩展名'} 不在清单内）")
                    continue
                if os.path.getsize(p) > MAX_FILE_MB * 1024 * 1024:
                    log(f"⚠ 不打包 {p}（超过 {MAX_FILE_MB}MB）")
                    continue
                arc = "files/%04d%s" % (len(manifest["files"]),
                                        os.path.splitext(p)[1])
                manifest["files"][arc] = p
                z.write(p, arc)
                packed += 1
        z.writestr(MANIFEST_NAME, json.dumps(manifest, ensure_ascii=False,
                                             indent=1))
    log(f"备份完成：{out_path}")
    log(f"  任务 {len(task_paths)} 个；文件 {packed} 个；"
        f"目录 {len(dirs)} 个；旧根 {len(roots)} 个")
    return manifest


# ---------------------------------------------------------------- 映射

def _user_root(p):
    """若是 C:\\Users\\<用户> 形态，返回 (前缀, 用户名)，否则 (None, None)。"""
    m = re.match(r"^([A-Za-z]:[\\/]Users[\\/][^\\/]+)([\\/].*)?$", p,
                 re.IGNORECASE)
    if m:
        return m.group(1), re.split(r"[\\/]+", p)[2]
    return None, None


def auto_mapping(roots, log=print):
    """给每个旧根猜一个新电脑上的落点，返回 {旧根: 新根}。

    规则：
    - 新电脑上这个路径已经存在 → 原样（同盘同目录，常见于重装）
    - 旧根是 C:\\Users\\<旧用户>\\... 且新电脑有 C:\\Users\\<新用户>\\<同名尾段>
      （或同名尾段的父目录存在）→ 换用户名
    - 其余原样保留（导入界面可手动改）
    """
    new_home = os.path.expanduser("~")
    _, new_user = _user_root(new_home + "\\")
    mapping = {}
    for r in roots:
        rn = os.path.normpath(r)
        if os.path.isdir(rn):
            mapping[r] = r
            continue
        prefix, old_user = _user_root(r + "\\")
        if prefix and old_user and new_user and \
                old_user.lower() != new_user.lower():
            tail = r[len(prefix):].lstrip("\\/")
            cand = os.path.join(new_home, tail) if tail else new_home
            if os.path.isdir(os.path.dirname(cand)) or os.path.isdir(cand):
                mapping[r] = os.path.normpath(cand)
                continue
        mapping[r] = r
    return mapping


def remap_string(s, mapping):
    """按映射改一个字符串里的路径前缀（长根优先，分隔符两种都认）。"""
    if not isinstance(s, str) or not _is_abs_win(s):
        return s
    best = None
    for old, new in mapping.items():
        if old == new or not new:
            continue
        no, nn = old.replace("/", "\\"), new.replace("/", "\\")
        sn = s.replace("/", "\\")
        low = sn.lower()
        if low.startswith(no.lower() + "\\") or \
                low.startswith(no.lower() + "/"):
            if best is None or len(no) > len(best[0]):
                best = (no, nn)
    if best is None:
        return s
    no, nn = best
    rest = s.replace("/", "\\")[len(no):]
    return nn.rstrip("\\") + rest


def remap_json(obj, mapping):
    if isinstance(obj, dict):
        return {k: remap_json(v, mapping) for k, v in obj.items()}
    if isinstance(obj, list):
        return [remap_json(v, mapping) for v in obj]
    return remap_string(obj, mapping)


# ---------------------------------------------------------------- 导入

def restore_backup(archive_path, mapping=None, tasks_dir=None, log=print,
                   dry=False):
    """从 .apbk 还原：任务配置重映射落盘、模板文件释放、目录建出来。

    mapping: {旧根: 新根}；None = 全自动。dry=True 只算不写。
    返回 report dict。
    """
    import task_store
    if tasks_dir is None:
        tasks_dir = task_store.TASKS_DIR
    with zipfile.ZipFile(archive_path) as z:
        manifest = json.loads(z.read(MANIFEST_NAME).decode("utf-8"))
        if manifest.get("app") != APP_TAG:
            raise RuntimeError("这不是本程序的备份文件（manifest 不对）")
        names = set(z.namelist())
        if mapping is None:
            mapping = auto_mapping(manifest.get("roots") or [], log)
        if dry:
            report = {"mapping": dict(mapping), "tasks": manifest["tasks"],
                      "files": {}, "dirs": [], "dry": True}
            for arc, orig in (manifest.get("files") or {}).items():
                if arc in names:
                    report["files"][remap_string(orig, mapping)] = arc
            report["dirs"] = [remap_string(d, mapping)
                              for d in (manifest.get("dirs") or []) +
                              (manifest.get("missing_dirs") or [])]
            return report

        # 1. 任务配置：重映射后写入 tasks 目录（同名旧配置先备份成 .bak）
        os.makedirs(tasks_dir, exist_ok=True)
        ts = time.strftime("%Y%m%d-%H%M%S")
        installed = []
        for name in manifest["tasks"]:
            if "tasks/" + name not in names:
                log(f"⚠ 备份里缺 {name}，跳过")
                continue
            raw = z.read("tasks/" + name).decode("utf-8")
            try:
                cfg = json.loads(raw)
                cfg = remap_json(cfg, mapping)
                text = json.dumps(cfg, ensure_ascii=False, indent=2)
            except Exception as e:
                log(f"⚠ {name} 不是合法 JSON（{e}），原样释放")
                text = raw
            dst = os.path.join(tasks_dir, name)
            if os.path.exists(dst):
                bak = dst + ".bak-" + ts
                os.replace(dst, bak)
                log(f"  已有同名任务，旧文件挪到 {os.path.basename(bak)}")
            with open(dst, "w", encoding="utf-8") as f:
                f.write(text)
            installed.append(dst)
            log(f"✓ 任务已导入：{name}")

        # 1.5 站点登录会话：放在程序目录（不放 tasks），不做路径重映射
        #     —— 里面是账号/密码/Cookie，跟电脑目录无关。
        if "site_sessions.json" in names:
            import app_paths
            dst = os.path.join(app_paths.base_dir(), "site_sessions.json")
            if os.path.exists(dst):
                bak = dst + ".bak-" + ts
                os.replace(dst, bak)
                log(f"  已有站点登录记录，旧文件挪到 {os.path.basename(bak)}")
            with open(dst, "wb") as f:
                f.write(z.read("site_sessions.json"))
            log("✓ 站点登录已导入（会话可能要重新登录一次）")

        # 2. 文件（模板/配置）：按重映射后的路径释放
        out_files = []
        for arc, orig in sorted((manifest.get("files") or {}).items()):
            if arc not in names:
                log(f"⚠ 备份里缺文件 {arc}，跳过")
                continue
            dst = remap_string(orig, mapping)
            os.makedirs(os.path.dirname(dst) or ".", exist_ok=True)
            if os.path.exists(dst):
                bak = dst + ".bak-" + ts
                try:
                    os.replace(dst, bak)
                    log(f"  覆盖已有文件，旧的挪到 {os.path.basename(bak)}")
                except OSError:
                    pass
            with open(dst, "wb") as f:
                f.write(z.read(arc))
            out_files.append(dst)
            log(f"✓ 文件已释放：{dst}")

        # 3. 目录建出来（抓取保存目录、输出目录等；老电脑上还没建的也补上）
        made_dirs = []
        for d in (manifest.get("dirs") or []) + \
                (manifest.get("missing_dirs") or []):
            dst = remap_string(d, mapping)
            if not os.path.isdir(dst):
                os.makedirs(dst, exist_ok=True)
                log(f"✓ 目录已创建：{dst}")
            if dst not in made_dirs:
                made_dirs.append(dst)
        report = {"mapping": dict(mapping), "tasks": installed,
                  "files": out_files, "dirs": made_dirs, "dry": False}
        log("导入完成。重启程序后任务列表里就能看到导入的任务。")
        return report


# ---------------------------------------------------------------- 文件关联

_PROGID = "AutoPushBackup.apbk"


def register_association(log=print):
    """把 .apbk 注册成「双击用本程序打开」—— HKCU，不需要管理员。"""
    try:
        import winreg
    except ImportError:
        log("当前系统不是 Windows，跳过注册")
        return False
    exe = os.path.abspath(sys.argv[0])
    cmd = '"%s" --import "%%1"' % exe
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER,
                          "Software\\Classes\\" + _PROGID) as k:
        winreg.SetValueEx(k, None, 0, winreg.REG_SZ, "自动推送备份文件")
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER,
                          "Software\\Classes\\" + _PROGID +
                          "\\shell\\open\\command") as k:
        winreg.SetValueEx(k, None, 0, winreg.REG_SZ, cmd)
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER,
                          "Software\\Classes\\" + BACKUP_EXT) as k:
        winreg.SetValueEx(k, None, 0, winreg.REG_SZ, _PROGID)
    log(f"已注册双击导入：{BACKUP_EXT} → {exe}")
    return True


def association_registered():
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                            "Software\\Classes\\" + BACKUP_EXT) as k:
            return bool(winreg.QueryValueEx(k, None)[0])
    except Exception:
        return False


# ---------------------------------------------------------------- 命令行

def _cli(argv):
    import argparse
    ap = argparse.ArgumentParser(description="备份/移植 .apbk")
    sub = ap.add_subparsers(dest="cmd", required=True)
    pe = sub.add_parser("export", help="打包备份")
    pe.add_argument("out")
    pe.add_argument("--no-files", action="store_true")
    pi = sub.add_parser("import", help="导入备份")
    pi.add_argument("archive")
    pi.add_argument("--dry", action="store_true")
    pi.add_argument("--map", action="append", default=[],
                    help="旧根=新根，可多次")
    a = ap.parse_args(argv)
    if a.cmd == "export":
        collect_backup(a.out, include_files=not a.no_files)
    else:
        mp = {}
        for kv in a.map:
            k, _, v = kv.partition("=")
            mp[k] = v
        restore_backup(a.archive, mapping=mp or None, dry=a.dry)


if __name__ == "__main__":
    _cli(sys.argv[1:])
