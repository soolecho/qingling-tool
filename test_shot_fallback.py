"""截图的「三级兜底」逻辑（不真开 Excel，全部打桩）。

现场那次是 CopyPicture 抛「发生意外 (-2147352567)」，一张图都没出来，
所以这里把重试顺序、空文件判定、最终报错信息都钉住。
"""
import os
import sys
import tempfile

sys.path.insert(0, os.getcwd())

import pipeline

TMP = tempfile.mkdtemp(prefix="shottest_")
OK = FAIL = 0


def chk(name, cond, detail=""):
    global OK, FAIL
    if cond:
        OK += 1
        print(f"  OK   {name}")
    else:
        FAIL += 1
        print(f"  FAIL {name}  {detail}")


class FakeTool(pipeline._ScreenshotTool):
    """按脚本决定每次尝试成功还是失败。"""

    def __init__(self, plan, size=4096):
        self.plan = list(plan)      # [是否成功, ...]
        self.sizes = [size] * len(self.plan)
        self.calls = []
        self.visible = []
        self.out = ""

    def _show(self):
        self.visible.append(True)

    def _activate(self, sheet_name):
        return None

    def _do(self, kind, out_path):
        self.calls.append(kind)
        ok = self.plan.pop(0) if self.plan else False
        size = self.sizes.pop(0) if self.sizes else 4096
        if not ok:
            raise RuntimeError("发生意外。(-2147352567)")
        with open(out_path, "wb") as f:
            f.write(b"\x89PNG" + b"0" * size)
        return out_path

    def _copy_export(self, sheet_name, cell_range, out_path):
        return self._do("export", out_path)

    def _copy_clipboard(self, sheet_name, cell_range, out_path):
        return self._do("clip", out_path)


def run(plan, size=4096, sizes=None):
    t = FakeTool(plan, size=size)
    if sizes:
        t.sizes = list(sizes)
    out = os.path.join(TMP, f"x{len(os.listdir(TMP))}.png")
    t.screenshot("通报", "A1:J21", out)
    return t, out


print("1) 一次就成")
t, out = run([True])
chk("只导出了一次", t.calls == ["export"], t.calls)
chk("没有多余的显示窗口", t.visible == [], t.visible)
chk("图生成了", os.path.getsize(out) > 1024)

print("2) 第一次失败 → 显示窗口后再试")
t, out = run([False, True])
chk("重试了第二次", t.calls == ["export", "export"], t.calls)
chk("第二次之前把窗口显示出来了", len(t.visible) == 1, t.visible)

print("3) 前两次都失败 → 从剪贴板抓")
t, out = run([False, False, True])
chk("第三次走剪贴板", t.calls == ["export", "export", "clip"], t.calls)

print("4) 三次都失败 → 抛错，且说清三段原因")
t = FakeTool([False, False, False])
try:
    t.screenshot("通报", "A1:J21", os.path.join(TMP, "bad.png"))
    chk("应该抛错", False, "没抛")
except pipeline.PipelineError as e:
    msg = str(e)
    chk("错误里列了三种尝试", msg.count("：") >= 3, msg)
    chk("保留了原始报错码", "-2147352567" in msg, msg)

print("5) 导出的图太小（空图）算失败，会继续兜底")
t, out = run([True, True], sizes=[10, 4096])   # 第一次「成功」但只有 10 字节
chk("空的图不算成功，继续走第二次", t.calls == ["export", "export"], t.calls)
chk("最终拿到的是正常大小的图", os.path.getsize(out) > 1024,
    os.path.getsize(out))

print("6) 每次重试之间会把坏图删掉")
bad = os.path.join(TMP, "keep.png")
with open(bad, "wb") as f:
    f.write(b"x")
t = FakeTool([False, True])
t.screenshot("通报", "A1:J21", bad)
chk("坏图已被覆盖成正常图", os.path.getsize(bad) > 1024)

print("7) 超过企微图片上限（2MB）的截图要压下来")
from PIL import Image
import random as _rnd
big = os.path.join(TMP, "big.png")
_im = Image.new("RGB", (2400, 1800))
px = _im.load()
for y in range(0, 1800, 2):
    for x in range(0, 2400, 2):
        c = (_rnd.randint(0, 255), _rnd.randint(0, 255), _rnd.randint(0, 255))
        px[x, y] = c
        px[x + 1, y] = c
_im.save(big, "PNG")
before = os.path.getsize(big)
pipeline.fit_image_size(big, log=lambda *a: None)
after = os.path.getsize(big)
chk("原图确实超 2MB", before > 2 * 1024 * 1024, before)
chk("压到 1.9MB 以内", after <= pipeline.IMAGE_MAX_BYTES, after)
im2 = Image.open(big)
chk("压完还是能打开的 PNG", im2.format == "PNG" and im2.width > 0,
    (im2.format, im2.size))
chk("尺寸按比例缩小了", im2.width < 2400, im2.size)

small = os.path.join(TMP, "small.png")
_im.resize((200, 150)).save(small, "PNG")
s_before = os.path.getsize(small)
pipeline.fit_image_size(small, log=lambda *a: None)
chk("本来就不大的不动", os.path.getsize(small) == s_before,
    (s_before, os.path.getsize(small)))

print(f"\n通过 {OK} 项，失败 {FAIL} 项")
sys.exit(1 if FAIL else 0)
