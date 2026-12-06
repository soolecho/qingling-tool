# -*- coding: utf-8 -*-
"""打包命令行的回归：中文不许再写回 bat（CI 上会变乱码）。

背景（2026-12-06 实测）：build.bat 是 GBK 存的，里面直接写
`--windows-product-name="自动推送 by春风予Lu"` 时，本机（CP936）没事，
但 GitHub 的 en-US runner（CP437）把同一行按错误代码页解码，结果装出来的
exe 右键属性里是：

    ProductName = ?Զ?????? by??????Lu

文件名、开始菜单名都对（那两处来自 iss，UTF-8 BOM），只有 exe 版本资源是
乱码 —— 因为那几项是 bat 命令行带过去的。现在改由 build_exe.py 用 Python
拼 argv（CreateProcessW 走 UTF-16），这个测试就守着别再写回去：

  1. build_exe 生成的参数里，产品名/说明/版权是**完整的**中文串，没被空格
     或引号拆开
  2. 版本号四段、和 installer\\qingling-tool.iss 里的 MyAppVersion 一致
  3. NUITKA_CACHE_FLAG / NUITKA_JOBS 能透传
  4. build.bat 里不能再出现 --windows-product-name / --copyright 这类
     「带中文的 Nuitka 参数」（只能留在 .py 里）

    python test_build_cmd.py
"""
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

PASS, FAIL = 0, 0


def check(name, ok, extra=""):
    global PASS, FAIL
    if ok:
        PASS += 1
        print(f"  [OK] {name}")
    else:
        FAIL += 1
        print(f"  [FAIL] {name}   {extra}")


def main():
    import app_paths
    import build_exe

    print("\n[1] 参数里的中文是整串，没被拆开")
    cmd, ver = build_exe.build_cmd()
    one = {c.split("=", 1)[0]: c.split("=", 1)[1]
           for c in cmd if c.startswith("--") and "=" in c}
    name = app_paths.APP_NAME
    check("产品名 == APP_NAME", one.get("--windows-product-name") == name,
          one.get("--windows-product-name"))
    check("版权 == APP_NAME", one.get("--copyright") == name,
          one.get("--copyright"))
    check("说明以 APP_NAME 开头",
          (one.get("--windows-file-description") or "").startswith(name),
          one.get("--windows-file-description"))
    check("署名完整（没被编码搞坏）", "by春风予Lu" in (one.get(
        "--windows-product-name") or ""), one.get("--windows-product-name"))
    check("参数是独立一项（整体没有外层引号）",
          all('"' not in c for c in cmd), [c for c in cmd if '"' in c])

    print("\n[2] 版本号")
    check("四段式", re.fullmatch(r"\d+\.\d+\.\d+\.\d+",
                              one.get("--windows-file-version") or "") is not None,
          one.get("--windows-file-version"))
    with open(os.path.join(HERE, "installer", "qingling-tool.iss"),
              "r", encoding="utf-8-sig") as f:
        iss_ver = re.search(r'#define\s+MyAppVersion\s+"([^"]+)"', f.read())
    iss_ver = iss_ver.group(1) if iss_ver else ""
    check("和 iss 的 MyAppVersion 一致",
          (one.get("--windows-file-version") or "").startswith(iss_ver)
          and iss_ver, f"{one.get('--windows-file-version')} vs {iss_ver}")
    check("两个版本参数一致",
          one.get("--windows-file-version")
          == one.get("--windows-product-version"))

    print("\n[3] 环境变量透传")
    old = dict(os.environ)
    try:
        os.environ["NUITKA_CACHE_FLAG"] = "--disable-cache=ccache"
        os.environ["NUITKA_JOBS"] = "1"
        c2, _ = build_exe.build_cmd()
        check("能关 ccache", "--disable-cache=ccache" in c2)
        check("能降并发", "--jobs=1" in c2)
        os.environ.pop("NUITKA_CACHE_FLAG")
        os.environ.pop("NUITKA_JOBS", None)
        c3, _ = build_exe.build_cmd()
        check("不带变量时默认 --jobs=4", "--jobs=4" in c3)
        check("不带变量时不加 cache 参数",
              not any(x.startswith("--disable-cache") for x in c3))
    finally:
        os.environ.clear()
        os.environ.update(old)

    print("\n[4] build.bat 里不许再出现带中文的 Nuitka 参数")
    with open(os.path.join(HERE, "build.bat"), "rb") as f:
        bat = f.read().decode("gbk", "replace")
    for flag in ("--windows-product-name", "--windows-file-description",
                 "--copyright", "--windows-company-name"):
        check(f"bat 里没有 {flag}", flag not in bat)
    check("bat 是调 build_exe.py 的",
          re.search(r"^\s*python\s+build_exe\.py\s*$", bat, re.M) is not None)
    check("bat 里没有直接调 nuitka 的长命令",
          "python -m nuitka --standalone" not in bat)

    print()
    print(f"通过 {PASS} / 失败 {FAIL}")
    return 1 if FAIL else 0


if __name__ == "__main__":
    sys.exit(main())
