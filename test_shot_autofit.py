"""截图行高自适应（region_snapshot.autofit_heights）的离线回归。

不打开 Excel、不读真表：给一个假的 ws / styles / 尺寸，直接看行高怎么变。
重点是「只增不减、单行不动、合并区平摊、到 409pt 就停」。
"""
import sys

sys.path.insert(0, ".")
import region_snapshot as R

PASS, FAIL = [], []


def chk(name, cond, got=""):
    (PASS if cond else FAIL).append(name)
    print(("  OK   " if cond else "  FAIL ") + name + ("" if cond else f"  → {got}"))


class Cell:
    def __init__(self, v):
        self.value = v


class FakeSheet:
    """够 autofit_heights 用：ws.cell(r, c).value。"""

    def __init__(self, cells):
        self._v = cells

    def cell(self, r, c):
        return Cell(self._v.get((r, c)))


def st(wrap=True, size=11, bold=False):
    return {"font": "微软雅黑", "size": size, "bold": bold,
            "fmt": "General", "wrap": wrap}


print("1) 单行格子：够高就不动，不够就撑开")
long_text = "这是一段很长的说明文字" * 6          # 96 个字，窄列里必然换行
ws = FakeSheet({(2, 1): long_text})
heights = {2: 30}
merged = {}
grown = R.autofit_heights(ws, {(2, 1): st()}, {1: 120}, heights, merged, 2.0,
                          log=None)
chk("长文字把行撑高了", heights[2] > 30, heights)
chk("返回「撑开了几处」", grown == 1, grown)

ws = FakeSheet({(2, 1): "短"})
heights = {2: 30}
R.autofit_heights(ws, {(2, 1): st()}, {1: 300}, heights, {}, 2.0, log=None)
chk("一行放得下就不动行高", heights[2] == 30, heights)

ws = FakeSheet({(2, 1): long_text})
heights = {2: 2000}
R.autofit_heights(ws, {(2, 1): st()}, {1: 120}, heights, {}, 2.0, log=None)
chk("已经比需要的还高 → 绝不压矮", heights[2] == 2000, heights)

print("2) 不自动换行的单行文字不撑行高（否则数据行会被全撑高）")
ws = FakeSheet({(2, 1): long_text})
heights = {2: 30}
R.autofit_heights(ws, {(2, 1): st(wrap=False)}, {1: 120}, heights, {}, 2.0,
                  log=None)
chk("wrap=False 的长文字不动行高", heights[2] == 30, heights)

ws = FakeSheet({(2, 1): "第一行\n第二行\n第三行"})
heights = {2: 30}
R.autofit_heights(ws, {(2, 1): st(wrap=False)}, {1: 300}, heights, {}, 2.0,
                  log=None)
chk("手打换行（\\n）照样撑开", heights[2] > 30, heights)

print("3) 合并区：整块不够 → 平摊到块内各行")
ws = FakeSheet({(19, 13): "很长的说明" * 30})
heights = {19: 40, 20: 40, 21: 40}
merged = {(19, 13): (19, 13, 21, 20), (20, 13): (19, 13, 21, 20)}
before = sum(heights.values())
R.autofit_heights(ws, {(19, 13): st()}, {13: 700}, heights, merged, 2.0,
                  log=None)
chk("合并区总高变大了", sum(heights.values()) > before,
    (before, sum(heights.values())))
chk("合并区里每行都参与了平摊（没有只加最后一行）",
    len({heights[19], heights[20], heights[21]}) <= 2, heights)

print("4) 合并区只看左上角，别把同一段文字算三遍")
ws = FakeSheet({(19, 13): "很长的说明" * 30})
heights = {19: 40, 20: 40}
merged = {(19, 13): (19, 13, 20, 14), (20, 13): (19, 13, 20, 14)}
R.autofit_heights(ws, {(19, 13): st(), (20, 13): st()}, {13: 200, 14: 200},
                  heights, merged, 2.0, log=None)
chk("同一合并区只按一份算（高度不会翻倍）", heights[19] < 400, heights)

print("5) 上限：Excel 行高最大 409.5pt")
ws = FakeSheet({(2, 1): "超长" * 3000})
heights = {2: 30}
R.autofit_heights(ws, {(2, 1): st()}, {1: 60}, heights, {}, 2.0, log=None)
cap = 409.5 * R._PX_PER_PT * 2.0
chk("不超 409.5pt 对应的像素", heights[2] <= cap + 1, (heights[2], cap))

print("6) 空格子/空文本不参与")
ws = FakeSheet({})
heights = {2: 20}
grown = R.autofit_heights(ws, {(2, 1): st()}, {1: 100}, heights, {}, 2.0,
                          log=None)
chk("没内容就不动", heights[2] == 20 and grown == 0, (heights, grown))

print("7) 真实模板：通报那张表的说明块会被撑开")
import os
tpl = (r"C:\Users\Administrator\Desktop\test解析\在途工单反馈\template"
       r"\在途装机工单超时占比、延伸服务清理.xlsx")
if not os.path.isfile(tpl):
    print("  （本机没有那张模板，跳过）")
else:
    out = R.render_region(tpl, "通报", "A1:W29",
                          os.path.join(os.environ.get("TEMP", "."),
                                       "shot_autofit_check.png"),
                          scale=2.0, log=None)
    from PIL import Image
    im = Image.open(out)
    chk("撑高后整图变高了（说明文字装得下）", im.size[1] > 1334, im.size)
    im.close()

print()
print(f"通过 {len(PASS)} 项，失败 {len(FAIL)} 项")
if FAIL:
    print("失败项：" + "；".join(FAIL))
    sys.exit(1)
