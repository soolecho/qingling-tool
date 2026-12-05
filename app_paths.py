# -*- coding: utf-8 -*-
"""程序根目录 / 是否已打包 的判断。

为什么需要：打包成 exe 后 `__file__` 指向的是打包目录里的模块，
而任务文件、logs、输出这些「用户自己的东西」必须放在 **exe 所在目录**，
否则用户根本找不到，也没法备份。
"""

import os
import sys

# 软件显示名 —— 标题栏 / 系统托盘 / 安装包 / 程序属性都读这一个常量，
# 以后改名只动这里（安装包的 issuer 名字在 iss 的 MyAppName 里，那是
# 编译期常量，Python 读不到，改的时候两处一起改）。
#
# exe 文件名**故意**还叫「自动推送.exe」：安装器升级时的 --quit、start.bat、
# 老版本替换逻辑都指着这个名字，跟着改会平白多出一个 exe。
APP_NAME = "自动推送 by春风予Lu"
APP_NAME_SHORT = "自动推送"


def is_frozen():
    """是否运行在打包后的 exe 里。"""
    if getattr(sys, "frozen", False):        # PyInstaller 风格
        return True
    if "__compiled__" in globals():          # Nuitka 编译后会注入这个全局
        return True
    # 兜底：直接用脚本跑时 argv[0] 是 .py，不会是 .exe
    return os.path.abspath(sys.argv[0] or "").lower().endswith(".exe")


def base_dir():
    """程序目录：源码运行 = 本文件目录；exe 运行 = exe 所在目录。"""
    if not is_frozen():
        return os.path.dirname(os.path.abspath(__file__))
    exe = os.path.abspath(sys.argv[0] or "") if sys.argv else ""
    if not exe.lower().endswith(".exe"):
        exe = os.path.abspath(sys.executable or "")
    return os.path.dirname(exe)


def _find(name):
    """在程序目录 / assets / _MEIPASS 里找资源，找不到返回空串。"""
    cands = [os.path.join(base_dir(), name),
             os.path.join(base_dir(), "assets", name)]
    meipass = getattr(sys, "_MEIPASS", "")
    if meipass:
        cands.append(os.path.join(meipass, "assets", name))
    for p in cands:
        if os.path.isfile(p):
            return p
    return ""


def icon_png():
    """运行时用的图标 PNG（窗口/托盘）。没有就返回空串，调用方自行降级。"""
    return _find("qingling-icon.png")


def icon_ico():
    """Windows 图标文件的路径（exe 图标由打包时写死，这里主要给窗备用）。"""
    return _find("qingling.ico")
