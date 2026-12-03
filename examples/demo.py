"""
生成一个演示用 PPT，验证动画可用。

    python examples/demo.py

输出 examples/demo.pptx，用 PowerPoint 打开后按 F5 放映：
点一下出现第 1 个答案，再点出现第 2 个，再点出现第 3 个。
"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt

from pptx_click_animation import add_click_animations, count_click_effects

NAVY = RGBColor(0x1F, 0x4E, 0x79)
ORANGE = RGBColor(0xC5, 0x5A, 0x11)
GREEN = RGBColor(0x2E, 0x6B, 0x3E)
GRAY = RGBColor(0x7F, 0x7F, 0x7F)
BLACK = RGBColor(0x33, 0x33, 0x33)


def text(slide, l, t, w, h, s, size=20, bold=False, color=BLACK, center=False):
    box = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER if center else PP_ALIGN.LEFT
    r = p.add_run()
    r.text = s
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = color
    r.font.name = "Microsoft YaHei"
    return box


prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
blank = prs.slide_layouts[6]

# ---------- 第 1 页：说明 ----------
s = prs.slides.add_slide(blank)
text(s, 0.9, 2.2, 11.5, 1.0, "pptx-click-animation", 44, True, NAVY)
text(s, 0.9, 3.3, 11.5, 0.6, "给 python-pptx 加「单击才出现」动画", 22, False, GRAY)
text(s, 0.9, 4.3, 11.5, 0.5, "按 F5 放映，点一下出现一个答案", 18, False, ORANGE)

# ---------- 第 2 页：三次独立点击 ----------
s = prs.slides.add_slide(blank)
text(s, 0.9, 0.7, 11.5, 0.8, "三个答案，分三次点击", 30, True, NAVY)
questions = [
    "1.  反比例函数的一般式是什么？",
    "2.  比例系数 k 能不能等于 0？",
    "3.  xy = 6 是不是反比例函数？",
]
answers = [
    "答：y = k / x（k ≠ 0）",
    "答：不能，k = 0 时 y 恒为 0",
    "答：是，等价于 y = 6 / x",
]
for i, q in enumerate(questions):
    y = 1.9 + i * 1.6
    text(s, 1.0, y, 10.8, 0.5, q, 20, False, BLACK)

for i, a in enumerate(answers):
    y = 1.9 + i * 1.6
    box = text(s, 1.3, y + 0.55, 10.2, 0.5, a, 18, True, GREEN)
    # 每次调用 = 一个独立的点击步骤
    add_click_animations(s, [box.shape_id])

# ---------- 第 3 页：一次点击出两个元素 ----------
s = prs.slides.add_slide(blank)
text(s, 0.9, 0.7, 11.5, 0.8, "一次点击，两个元素同时出现", 30, True, NAVY)
text(s, 1.0, 2.0, 10.8, 0.5, "已知 y 是 x 的反比例函数，x = 3 时 y = −4。", 20, False, BLACK)
a1 = text(s, 1.3, 3.0, 5.0, 0.6, "设  y = k / x", 22, True, ORANGE)
a2 = text(s, 1.3, 3.8, 5.0, 0.6, "代入：−4 = k / 3", 22, True, ORANGE)
a3 = text(s, 1.3, 4.6, 8.0, 0.6, "所以  k = −12，  y = −12 / x", 22, True, GREEN)
add_click_animations(s, [a1.shape_id, a2.shape_id], duration=500)
add_click_animations(s, [a3.shape_id], duration=500, effect="wipe")

out = os.path.join(os.path.dirname(os.path.abspath(__file__)), "demo.pptx")
prs.save(out)

print("已生成:", out)
print("页数:", len(prs.slides._sldIdLst))
total = 0
for i, slide in enumerate(prs.slides, 1):
    n = count_click_effects(slide)
    total += n
    print("  第 %d 页: %d 个单击动画" % (i, n))
print("合计:", total, "个")
