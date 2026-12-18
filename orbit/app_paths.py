# -*- coding: utf-8 -*-
"""程序目录 / 设置 / 共享会话文件的定位 —— 只依赖标准库，不许 import PyQt。

这个程序（终端流程查询）是「自动推送」的姊妹工具：登录沿用主软件的
CAS 方案，并且**共用主软件的 site_sessions.json**：

  · 主软件（自动推送.exe）装在 %LOCALAPPDATA%\\Programs\\AutoSend 时，
    它已经登录过站点，本程序直接拿来用，不用再登一次；
  · 在本程序里登录（短信验证码），也会写回同一份 site_sessions.json，
    主软件那边的会话也跟着续上。

找不到主软件目录（比如把本程序单独拷到别的电脑/目录）时，退回到
本程序自己的目录存 site_sessions.json，照样能用。
"""

import json
import os
import sys

# 软件显示名 —— 窗口标题 / 安装包 / 程序属性都读这里。
# 安装包里的名字在 installer\orbit.iss 的 MyAppName（编译期常量，改时两处一起改）。
APP_NAME = "终端流程查询 by春风予Lu"
APP_NAME_SHORT = "终端流程查询"
APP_FILENAME = "终端流程查询.exe"       # 安装后 exe 名（iss 的 MyAppExeName 一致）

SETTINGS_NAME = "orbit_settings.json"
DB_NAME = "orbit.db"
SESSIONS_NAME = "site_sessions.json"


def is_frozen():
    if getattr(sys, "frozen", False):
        return True
    if "__compiled__" in globals():
        return True
    return os.path.abspath(sys.argv[0] or "").lower().endswith(".exe")


def base_dir():
    """程序目录：源码运行 = 本文件所在目录；exe 运行 = exe 所在目录。"""
    if not is_frozen():
        return os.path.dirname(os.path.abspath(__file__))
    exe = os.path.abspath(sys.argv[0] or "") if sys.argv else ""
    if not exe.lower().endswith(".exe"):
        exe = os.path.abspath(sys.executable or "")
    return os.path.dirname(exe)


def _asset(name):
    here = os.path.dirname(os.path.abspath(__file__))
    for d in (here, base_dir()):
        p = os.path.join(d, "assets", name)
        if os.path.isfile(p):
            return p
    meipass = getattr(sys, "_MEIPASS", "")
    if meipass:
        p = os.path.join(meipass, "assets", name)
        if os.path.isfile(p):
            return p
    return ""


def icon_png():
    return _asset("orbit.png")


def icon_ico():
    return _asset("orbit.ico")


# ================================================================= 设置

def settings_file():
    return os.path.join(base_dir(), SETTINGS_NAME)


DEFAULT_SETTINGS = {
    "base": "",                 # 站点地址，如 http://10.214.52.71:8999；空=自动取已登录站点
    "session_file": "",         # 指定会话文件（留空=自动探测主软件目录）
    "db_path": "",              # SQLite 路径（留空=程序目录/orbit.db）
    "last_import_dir": "",
    "last_export_dir": "",
    "interval": 0.25,           # 每个串号之间的间隔（秒）
    "retries": 1,               # 单个请求失败重试次数
}


def load_settings():
    out = dict(DEFAULT_SETTINGS)
    try:
        with open(settings_file(), "r", encoding="utf-8") as f:
            d = json.load(f)
        if isinstance(d, dict):
            for k in out:
                if k in d and d[k] is not None:
                    out[k] = d[k]
    except Exception:
        pass
    return out


def save_settings(d):
    try:
        with open(settings_file(), "w", encoding="utf-8") as f:
            json.dump(d, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def db_path(settings=None):
    s = settings if settings is not None else load_settings()
    p = str(s.get("db_path") or "").strip()
    if p:
        return p
    return os.path.join(base_dir(), DB_NAME)


# ================================================= 找主软件（共享登录会话）

def _looks_like_main_dir(d):
    """这个目录像不像主软件（自动推送）的安装目录。"""
    if not d or not os.path.isdir(d):
        return False
    try:
        names = os.listdir(d)
    except Exception:
        return False
    low = {n.lower() for n in names}
    if SESSIONS_NAME in low:
        return True
    if "自动推送.exe".lower() in low or ("tasks" in low and "main.py" in low):
        return True
    return False


def _main_dir_from_registry():
    """从卸载信息里找主软件安装目录（Inno 写入 DisplayName / InstallLocation）。"""
    try:
        import winreg
    except Exception:
        return ""
    roots = [
        (winreg.HKEY_CURRENT_USER,
         r"Software\Microsoft\Windows\CurrentVersion\Uninstall"),
        (winreg.HKEY_LOCAL_MACHINE,
         r"Software\Microsoft\Windows\CurrentVersion\Uninstall"),
        (winreg.HKEY_LOCAL_MACHINE,
         r"Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall"),
    ]
    for root, path in roots:
        try:
            key = winreg.OpenKey(root, path)
        except Exception:
            continue
        try:
            with key:
                n = winreg.QueryInfoKey(key)[0]
                for i in range(n):
                    try:
                        sub_name = winreg.EnumKey(key, i)
                        with winreg.OpenKey(key, sub_name) as sub:
                            disp = ""
                            loc = ""
                            try:
                                disp = str(winreg.QueryValueEx(sub, "DisplayName")[0])
                            except Exception:
                                pass
                            try:
                                loc = str(winreg.QueryValueEx(sub,
                                                              "InstallLocation")[0])
                            except Exception:
                                pass
                            if ("自动推送" in disp) and loc and \
                                    os.path.isdir(loc):
                                return loc
                    except Exception:
                        continue
        except Exception:
            pass
    return ""


def find_main_app_dir(settings=None):
    """主软件（自动推送）的安装目录；找不到返回空串。"""
    s = settings if settings is not None else load_settings()
    sf = str(s.get("session_file") or "").strip()
    if sf:
        d = os.path.dirname(os.path.abspath(sf))
        if os.path.isdir(d):
            return d
    env = str(os.environ.get("AUTOSEND_HOME") or "").strip()
    if env and _looks_like_main_dir(env):
        return env
    cands = []
    la = os.environ.get("LOCALAPPDATA") or ""
    if la:
        cands += [
            os.path.join(la, "Programs", "AutoSend"),
            os.path.join(la, "AutoSend"),
            os.path.join(la, "Programs", "自动推送"),
        ]
    reg = _main_dir_from_registry()
    if reg:
        cands.append(reg)
    here = base_dir()
    cands += [
        os.path.join(here, "AutoSend"),
        os.path.join(os.path.dirname(here), "AutoSend"),
        os.path.join(os.path.dirname(here), "自动推送"),
        os.path.join(os.path.dirname(os.path.dirname(here)), "AutoSend"),
    ]
    for d in cands:
        if _looks_like_main_dir(d):
            return d
    return ""


def sessions_file(settings=None):
    """site_sessions.json 的路径：优先主软件那份（共享登录），否则自己的目录。"""
    s = settings if settings is not None else load_settings()
    sf = str(s.get("session_file") or "").strip()
    if sf:
        return sf
    main_dir = find_main_app_dir(s)
    if main_dir:
        return os.path.join(main_dir, SESSIONS_NAME)
    return os.path.join(base_dir(), SESSIONS_NAME)


def sessions_source_text(settings=None):
    """给界面/日志用的一句话说明「会话从哪来」。"""
    s = settings if settings is not None else load_settings()
    sf = str(s.get("session_file") or "").strip()
    p = sessions_file(s)
    if sf:
        return f"指定会话文件：{p}"
    if find_main_app_dir(s):
        return f"与主软件共享会话：{p}"
    return f"独立会话文件（没找到主软件）：{p}"
