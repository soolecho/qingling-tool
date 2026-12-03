"""解压目录 / 临时目录清理的回归测试。

现场问题：跑完任务后下载目录里的 `xxx_extracted` 还在。
原因是老逻辑「目录必须空了才删」，只要里面有一个上次残留的文件，
目录就永远删不掉，越攒越多。
"""
import os
import sys
import tempfile
import time

sys.path.insert(0, os.getcwd())

import pipeline

TMP = tempfile.mkdtemp(prefix="cleantest_")
OK = FAIL = 0
LOGS = []


def log(msg):
    LOGS.append(str(msg))


def chk(name, cond, detail=""):
    global OK, FAIL
    if cond:
        OK += 1
        print(f"  OK   {name}")
    else:
        FAIL += 1
        print(f"  FAIL {name}  {detail}")


def touch(path, age_h=0):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        f.write("x")
    if age_h:
        t = time.time() - age_h * 3600
        os.utime(path, (t, t))
    return path


print("1) 本次解压的文件 + 上次残留，一起清掉并把目录删掉")
d = os.path.join(TMP, "a_extracted")
cur = touch(os.path.join(d, "本次.csv"))
old = touch(os.path.join(d, "上次残留.csv"), age_h=3)
pipeline.cleanup_extracted([cur], out_dir=d, log=log, purge_leftovers=True)
chk("目录已删除", not os.path.exists(d), d)
chk("残留文件也被删了", not os.path.exists(old))
chk("日志里写明了删了什么", any("上次残留.csv" in m for m in LOGS), LOGS[-4:])

print("2) 用户自己指定的解压目录：不动别人的文件，但要提示")
d2 = os.path.join(TMP, "mine")
cur2 = touch(os.path.join(d2, "本次.csv"))
other = touch(os.path.join(d2, "别人的文件.txt"))
pipeline.cleanup_extracted([cur2], out_dir=d2, log=log, purge_leftovers=False)
chk("本次文件删了", not os.path.exists(cur2))
chk("别人的文件还在", os.path.exists(other))
chk("提示里说了还剩几个", any("没有动它们" in m for m in LOGS), LOGS[-3:])

print("3) 扫掉以前跑崩留下的解压目录")
root = os.path.join(TMP, "download")
stale = os.path.join(root, "旧的(1)_extracted")
touch(os.path.join(stale, "x.csv"), age_h=5)
t_old = time.time() - 5 * 3600
os.utime(stale, (t_old, t_old))       # 目录本身也要老，才是「上次留下的」
fresh = os.path.join(root, "新的_extracted")
touch(os.path.join(fresh, "y.csv"))
keep_dir = os.path.join(root, "不是解压目录")
touch(os.path.join(keep_dir, "z.csv"), age_h=9)
zipf = touch(os.path.join(root, "数据.zip"), age_h=9)
n = pipeline.sweep_extracted_dirs(root, log=log, hours=1)
chk("清掉了 1 个老目录", n == 1, n)
chk("老目录没了", not os.path.exists(stale))
chk("刚建的目录没动（可能正在跑）", os.path.exists(fresh))
chk("名字不像解压目录的不动", os.path.exists(keep_dir))
chk("压缩包不动", os.path.exists(zipf))

print("4) 临时目录里的中间文件（跑崩留下的）")
work = pipeline._work_dir()
os.makedirs(work, exist_ok=True)
old_tpl = touch(os.path.join(work, "tpl-deadbeef.xlsx"), age_h=30)
old_shot = touch(os.path.join(work, "shot-cafe1234.xlsx"), age_h=30)
new_one = touch(os.path.join(work, "out-aaaa1111.xlsx"))
foreign = touch(os.path.join(work, "用户自己的文件.txt"), age_h=30)
n = pipeline.sweep_work_dir(log=log, hours=24)
chk("老中间文件被清掉", not os.path.exists(old_tpl) and not os.path.exists(old_shot))
chk("刚生成的不动", os.path.exists(new_one))
chk("不是本程序的不动", os.path.exists(foreign))
for p in (new_one, foreign):
    try:
        os.remove(p)
    except OSError:
        pass

print("5) 目录不存在 / 空目录不报错")
pipeline.cleanup_extracted([], out_dir=os.path.join(TMP, "不存在"), log=log)
pipeline.cleanup_extracted([], out_dir=None, log=log)
chk("没有异常抛出", True)

import shutil
shutil.rmtree(TMP, ignore_errors=True)
print(f"\n通过 {OK} 项，失败 {FAIL} 项")
sys.exit(1 if FAIL else 0)
