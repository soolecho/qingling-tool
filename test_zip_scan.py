# -*- coding: utf-8 -*-
"""验证：文件夹自动取最新压缩包 + 定时重复保护（包没更新就跳过）。"""
import os
import shutil
import sys
import tempfile
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import pipeline
from pipeline import (find_latest_zip, resolve_zip_path, mark_zip_done,
                      SkipRun, ZIP_STATE_PATH, PipelineError)

SRC = (r"C:\Users\Administrator\Desktop\15-zhuangJiQingLingTongBao\download"
       r"\20261026023509939家客工单导出202610260235099396615.155260721526(1).zip")
tmp = tempfile.mkdtemp(prefix="zipscan_")
state_bak = None
if os.path.exists(ZIP_STATE_PATH):
    state_bak = ZIP_STATE_PATH + ".bak"
    shutil.move(ZIP_STATE_PATH, state_bak)
try:
    old = os.path.join(tmp, "20260101家客工单导出-旧.zip")
    new = os.path.join(tmp, "20261026家客工单导出-新.zip")
    other = os.path.join(tmp, "别的报表.zip")
    for p in (old, new, other):
        shutil.copy(SRC, p)
        time.sleep(0.05)
    # 造出明确的 mtime 顺序：other 最新，其次 new，最旧 old
    now = time.time()
    os.utime(old, (now - 300, now - 300))
    os.utime(new, (now - 100, now - 100))
    os.utime(other, (now - 10, now - 10))
    os.utime(os.path.join(tmp, "空包.zip"), (now, now)) if False else None
    # 0 字节文件应被跳过
    open(os.path.join(tmp, "下载中的空包.zip"), "wb").close()
    # 非 zip 文件应被忽略
    open(os.path.join(tmp, "说明.txt"), "w").write("x")

    logs = []
    # 1) 取最新（不限名字）→ 应为 别的报表.zip
    p, desc = find_latest_zip(tmp, min_age_sec=0, log=logs.append)
    assert os.path.basename(p) == "别的报表.zip", (p, desc)
    print("✓ 1 取最新:", desc)

    # 2) 名字过滤 → 应为 新.zip（跳过别的报表）
    p2, desc2 = find_latest_zip(tmp, name_contains="家客工单导出",
                                min_age_sec=0, log=lambda *a: None)
    assert os.path.basename(p2) == "20261026家客工单导出-新.zip", p2
    print("✓ 2 名字过滤:", desc2)

    # 3) 落盘等待：所有包都在 N 秒内 → 找不到
    p3, desc3 = find_latest_zip(tmp, min_age_sec=3600, log=lambda *a: None)
    assert p3 is None, p3
    print("✓ 3 落盘等待拦下刚生成的文件:", desc3)

    # 4) 目录不存在 → 明确报错
    p4, desc4 = find_latest_zip(os.path.join(tmp, "不存在"), log=lambda *a: None)
    assert p4 is None
    print("✓ 4 目录不存在:", desc4)

    # 5) resolve_zip_path：folder 模式自动选中
    cfg = {"mode": "folder", "dir": tmp, "pattern": "*.zip",
           "name_contains": "家客工单导出", "min_age_sec": 0,
           "skip_same": True}
    got = resolve_zip_path(cfg, scheduled=True, log=logs.append)
    assert got == p2, got
    print("✓ 5 resolve_zip_path 选中:", os.path.basename(got))

    # 6) 定时重复保护：第一次放行 → 记指纹 → 第二次跳过
    mark_zip_done(got)
    try:
        resolve_zip_path(cfg, scheduled=True, log=lambda *a: None)
    except SkipRun as e:
        print("✓ 6 重复保护生效，第二次跳过:", e)
    else:
        raise AssertionError("包没更新却没跳过")

    # 7) 非定时（手动点开始处理）不该跳过
    again = resolve_zip_path(cfg, scheduled=False, log=lambda *a: None)
    assert again == got
    print("✓ 7 手动运行不跳过（同一包也能重新生成）")

    # 8) 包更新后（mtime 变）应放行
    time.sleep(1.1)
    os.utime(got, None)
    p8 = resolve_zip_path(cfg, scheduled=True, log=lambda *a: None)
    assert p8 == got
    print("✓ 8 包更新后正常放行")

    # 9) file 模式用指定路径
    cfg_file = {"mode": "file", "path": old, "skip_same": False}
    assert resolve_zip_path(cfg_file, log=lambda *a: None) == old
    print("✓ 9 file 模式用指定文件")

    # 10) file 模式路径不存在 → 报错
    try:
        resolve_zip_path({"mode": "file", "path": "X:/nope.zip"},
                         log=lambda *a: None)
    except PipelineError as e:
        print("✓ 10 file 模式缺文件报错:", str(e)[:40])
    else:
        raise AssertionError("应报错")

    print("\nALL ZIP-SCAN TESTS PASSED")
finally:
    shutil.rmtree(tmp, ignore_errors=True)
    if os.path.exists(ZIP_STATE_PATH):
        os.remove(ZIP_STATE_PATH)
    if state_bak and os.path.exists(state_bak):
        shutil.move(state_bak, ZIP_STATE_PATH)
