# -*- coding: utf-8 -*-
"""调 Nuitka 打「终端流程查询.exe」—— build.bat / CI 的唯一入口。

跟主程序 ../build_exe.py 同一个思路：中文常量（程序名/版权/说明）走
Python 拼 argv（UTF-16），不写在 GBK 的 bat 里 —— 否则 CI（en-US 控制台
CP437）会把 exe 属性里的中文解成乱码。

版本号只认 installer\\orbit.iss 的 MyAppVersion；程序名读 app_paths.APP_NAME。
"""

import os
import re
import shutil
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

import app_paths            # noqa: E402  （只依赖 os/sys/json，安全）

ISS = os.path.join(HERE, "installer", "orbit.iss")
OUT_NAME = "orbit-tool.exe"          # ASCII 名，打完改成中文 exe 名
TARGET_NAME = app_paths.APP_FILENAME  # 终端流程查询.exe


def app_version(fallback="0.0.0"):
    try:
        with open(ISS, "r", encoding="utf-8-sig") as f:
            m = re.search(r'#define\s+MyAppVersion\s+"([^"]+)"', f.read())
        if m:
            return m.group(1).strip()
    except Exception as e:
        print(f"  [warn] 读不到 iss 里的版本号（{e}），先用 {fallback}")
    return fallback


def build_cmd():
    ver = app_version()
    four = ver if ver.count(".") >= 3 else ver + ".0"
    cache = (os.environ.get("NUITKA_CACHE_FLAG") or "").strip()
    jobs = (os.environ.get("NUITKA_JOBS") or "4").strip() or "4"
    cmd = [
        sys.executable, "-m", "nuitka",
        "--standalone",
        "--enable-plugin=pyqt6",
        "--mingw64",
        "--assume-yes-for-downloads",
        "--windows-console-mode=attach",
        "--windows-icon-from-ico=assets\\orbit.ico",
        "--include-data-files=assets\\orbit.png=assets\\orbit.png",
        "--windows-company-name=ZongDiao",
        f"--copyright={app_paths.APP_NAME}",
        f"--windows-product-name={app_paths.APP_NAME}",
        f"--windows-file-description={app_paths.APP_NAME} - 查询终端设备流程记录",
        f"--windows-file-version={four}",
        f"--windows-product-version={four}",
        f"--jobs={jobs}",
    ]
    if cache:
        cmd.append(cache)
    cmd += [
        "--output-dir=dist",
        f"--output-filename={OUT_NAME}",
        "main.py",
    ]
    return cmd, ver


def copy_qt_plugins(dist_dir):
    """Nuitka+PyQt6：把 Qt 插件拷到产物根（exe 只找同级 platforms/qwindows.dll）。"""
    try:
        import PyQt6
        src = os.path.join(os.path.dirname(PyQt6.__file__), "Qt6", "plugins")
        for sub in ("platforms", "imageformats", "styles", "iconengines",
                    "tls"):
            s = os.path.join(src, sub)
            if os.path.isdir(s):
                shutil.copytree(s, os.path.join(dist_dir, sub),
                                dirs_exist_ok=True)
        print("  Qt 插件已拷贝到产物目录")
    except Exception as e:
        print("  [warn] 拷贝 Qt 插件失败：", e)


def main():
    cmd, ver = build_cmd()
    print(f"版本 {ver} ｜ 程序名 {app_paths.APP_NAME}")
    print("命令行：")
    print("  " + " ".join(c for c in cmd))
    print()
    rc = subprocess.call(cmd, cwd=HERE)
    if rc != 0:
        print(f"Build FAILED（Nuitka 退出码 {rc}）")
        return rc
    dist_dir = os.path.join(HERE, "dist", "main.dist")
    src = os.path.join(dist_dir, OUT_NAME)
    dst = os.path.join(dist_dir, TARGET_NAME)
    if os.path.isfile(src):
        os.replace(src, dst)
        print("  exe ->", dst)
    else:
        print("  [warn] 没找到", src)
    try:
        with open(os.path.join(dist_dir, "version.txt"), "w",
                  encoding="utf-8") as f:
            f.write(ver)
    except Exception as e:
        print("  [warn] 写 version.txt 失败：", e)
    copy_qt_plugins(dist_dir)
    return 0


if __name__ == "__main__":
    sys.exit(main())
