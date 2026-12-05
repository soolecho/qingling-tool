# -*- coding: utf-8 -*-
"""目录/文件探测：**别让界面等网络盘**。

背景（真踩过）：界面在打开任务时会回填配置，回填会触发「切换来源类型 /
切换文件夹模式」这两个信号，它们顺手调用了一次目录扫描。扫描本身不慢，
但如果那个目录在 **Z: 这种映射网络盘** 上、而且盘断了或者网段不通，
`os.path.isdir` / `os.listdir` 会一直阻塞到 SMB 超时（30~60 秒），
界面就整块卡住——看起来像「卡死，加载不进去」，其实是每个路径都在等超时，
一个任务里好几个路径，就是好几分钟。

这个模块的做法：
- 本地盘（DRIVE_FIXED / 相对路径）：直接调，跟以前一样快；
- 网络盘 / UNC（\\\\server\\share）/ 光盘、拔掉的盘：**带超时**地调，
  超时就返回 None（＝不知道），并且把这个「根」记住一段时间，
  后面的调用不再排队等超时。
调用方拿到 None 应该「跳过这一步并说一句」，不要当成「文件不存在」。
"""

import os
import threading
import time

DEFAULT_TIMEOUT = 2.5      # 秒：单个网络路径最多等这么久
DEAD_ROOT_TTL = 120.0      # 秒：一个根认定不可达后，多久内不再尝试

_dead = {}                 # root -> 到期时间戳


def _ctype_name(path):
    return os.path.splitdrive(str(path or ""))[0]


def drive_kind(path):
    """这个路径落在哪种盘上：fixed / remote / removable / none / cdrom / unc / local。

    用 GetDriveTypeW 问 Windows，**不发网络包**，所以断网也是秒回。
    """
    p = str(path or "")
    if not p:
        return "local"
    if p.startswith("\\\\"):
        return "unc"
    drive = _ctype_name(p)
    if not drive:
        return "local"          # 相对路径：按当前盘算
    if not drive.endswith(":"):
        return "local"
    try:
        import ctypes
        t = ctypes.windll.kernel32.GetDriveTypeW(ctypes.c_wchar_p(drive + "\\"))
    except Exception:
        return "unknown"
    return {0: "unknown", 1: "none", 2: "removable", 3: "fixed",
            4: "remote", 5: "cdrom", 6: "ram"}.get(int(t), "unknown")


def _slow(kind):
    return kind in ("remote", "unc")


def _root_of(path):
    p = str(path or "")
    if p.startswith("\\\\"):
        parts = [x for x in p.split("\\") if x]
        return "\\\\" + "\\".join(parts[:2]) if len(parts) >= 2 else p
    d = _ctype_name(p)
    return (d + os.sep) if d else p


def _mark_dead(root):
    _dead[root] = time.time() + DEAD_ROOT_TTL


def _is_dead(root):
    exp = _dead.get(root)
    return bool(exp and exp > time.time())


def _with_timeout(fn, timeout):
    """跑 fn，超时返回 (False, None)。线程是 daemon，卡住也不会拖住退出。"""
    box = {}

    def run():
        try:
            box["v"] = fn()
        except Exception as e:          # 权限、路径语法错都算「否」
            box["e"] = e

    t = threading.Thread(target=run, daemon=True, name="path-probe")
    t.start()
    t.join(timeout)
    if "v" in box:
        return True, box["v"]
    if "e" in box:
        return True, False
    return False, None


def _probe(path, fn, timeout=DEFAULT_TIMEOUT):
    """三态：True / False / None（不知道，网络盘没等到）。"""
    if not str(path or "").strip():
        return False
    kind = drive_kind(path)
    if not _slow(kind):
        try:
            return fn(path)
        except Exception:
            return False
    root = _root_of(path)
    if _is_dead(root):
        return None
    ok, val = _with_timeout(lambda: fn(path), timeout)
    if not ok:
        _mark_dead(root)
        return None
    return bool(val)


def exists(path, timeout=DEFAULT_TIMEOUT):
    return _probe(path, os.path.exists, timeout)


def isdir(path, timeout=DEFAULT_TIMEOUT):
    return _probe(path, os.path.isdir, timeout)


def isfile(path, timeout=DEFAULT_TIMEOUT):
    return _probe(path, os.path.isfile, timeout)


def listdir(path, timeout=DEFAULT_TIMEOUT):
    """返回文件名列表；不知道时返回 None（跟「空目录」区分开）。"""
    if not str(path or "").strip():
        return None
    kind = drive_kind(path)
    if not _slow(kind):
        try:
            return os.listdir(path)
        except Exception:
            return None
    root = _root_of(path)
    if _is_dead(root):
        return None
    ok, val = _with_timeout(lambda: os.listdir(path), timeout)
    if not ok:
        _mark_dead(root)
        return None
    return val


def slow_root_note(path):
    """给人看的一句话：这个路径为什么跳过检查。"""
    kind = drive_kind(path)
    if kind == "unc":
        return "网络路径（\\\\服务器\\共享），本次没检查"
    if kind == "remote":
        return f"网络盘 {_ctype_name(path)}，本次没检查"
    if kind == "none":
        return f"盘 {_ctype_name(path)} 现在不可用"
    if kind == "removable":
        return f"可移动盘 {_ctype_name(path)}，本次没检查"
    if kind == "cdrom":
        return f"光驱 {_ctype_name(path)}，本次没检查"
    return "路径太长/无权限，本次没检查"


def reset_cache():
    _dead.clear()
