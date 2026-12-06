# -*- coding: utf-8 -*-
"""调 Nuitka 打 exe —— build.bat / CI 的唯一入口。

为什么不让 build.bat 直接写那串命令行（踩过的坑）：
  bat 是 GBK 存的，里面写的中文常量要靠「控制台代码页」解码才能变成
  Unicode。本机是中文 Windows（CP936）所以一直没事；但 GitHub 的
  windows-latest 是 en-US（CP437），同一行中文被解成乱码塞进 exe 属性：
      ProductName     = ?Զ?????? by??????Lu
      FileDescription = ?Զ?????? by??????Lu - ...
      LegalCopyright  = by??????Lu
  （2026-12-06 用 1.0.13 的安装包实测，文件名和开始菜单名是对的，只有
  exe 右键「属性 → 详细信息」里是乱码 —— 因为那两处来自 iss（UTF-8 BOM），
  而这几项来自 bat 的命令行。）
这里用 Python 拼 argv 再调 Nuitka：CreateProcessW 走 UTF-16，和代码页
彻底无关。跟 bat 里那句 `\u81ea\u52a8\u63a8\u9001` 的重命名是同一个思路。

用法：
    python build_exe.py                 # 普通打包（dist\\main.dist\\）
    set NUITKA_CACHE_FLAG=--disable-cache=ccache   # CI 冷缓存时关掉 ccache
    set NUITKA_JOBS=1                   # 排查 ccache 死锁时降并发

版本号**只认 installer\\qingling-tool.iss 里的 MyAppVersion**：那本来就是
决定安装包名的那个数，读它就不用三处手改了。程序名同理读 app_paths.APP_NAME。
"""

import os
import re
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import app_paths            # noqa: E402  （只依赖 os/sys，安全）

ISS = os.path.join(HERE, "installer", "qingling-tool.iss")
OUT_NAME = "qingling-tool.exe"       # ASCII 名，打包完由 build.bat 改成中文名


def app_version(fallback="0.0.0"):
    """从 iss 里读 MyAppVersion（唯一来源，省得三处不同步）。"""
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
    # 四段版本号：Windows 的版本资源只认 x.x.x.x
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
        "--windows-icon-from-ico=assets\\qingling.ico",
        "--include-data-files=assets\\qingling-icon.png=assets\\qingling-icon.png",
        # ---- 这些是「右键属性 → 详细信息」里给人看的，必须真 Unicode
        "--windows-company-name=ZongDiao",
        f"--copyright={app_paths.APP_NAME}",
        f"--windows-product-name={app_paths.APP_NAME}",
        f"--windows-file-description={app_paths.APP_NAME}"
        " - 定时生成通报表并推送企微/明道云",
        f"--windows-file-version={four}",
        f"--windows-product-version={four}",
        f"--jobs={jobs}",
    ]
    if cache:
        cmd.append(cache)
    cmd += [
        "--output-dir=dist",
        f"--output-filename={OUT_NAME}",
        "--include-package=win32com",
        "--include-package=python_calamine",
        "main.py",
    ]
    return cmd, ver


def main():
    cmd, ver = build_cmd()
    print(f"版本 {ver} ｜程序名 {app_paths.APP_NAME}")
    print("命令行：")
    print("  " + " ".join(c for c in cmd))
    print()
    try:
        rc = subprocess.call(cmd, cwd=HERE)
    except KeyboardInterrupt:
        return 130
    if rc != 0:
        print(f"Build FAILED（Nuitka 退出码 {rc}）")
    return rc


if __name__ == "__main__":
    sys.exit(main())
