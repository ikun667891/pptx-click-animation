---
name: pptx-click-animation
description: "Use when a generated .pptx needs click-triggered entrance animations — e.g. answers that stay hidden until the teacher clicks. python-pptx has no animation API; this skill injects valid OOXML timing."
version: 1.0.0
license: MIT
platforms: [windows, macos, linux]
metadata:
  hermes:
    tags: [PPTX, Animation, OOXML, python-pptx, Education]
---

# 给 python-pptx 加单击动画

## 何时用

- 自动生成的课件需要「点一下，答案才出来」
- 分步演算：点一次出现一步
- 任何 python-pptx 生成的 deck 需要入场动画

**不要用**在需要「同时/之后」时序编排、退出动画、路径动画的场景——本库只做
单击触发的入场。

## 核心事实

python-pptx 从 0.6 到 1.0.x **没有动画 API**。必须往 slide XML 写 `<p:timing>`。

两个致命坑：

1. 每加一次动画就 append 一个 `<p:timing>` → 包内重复部件 → 文件打不开
2. `cTn id` 重复 → PowerPoint 报「发现不可读取的内容」

本库都已处理：复用已有 timing 增量追加，自动分配不冲突 id。

## 用法

```python
from pptx_click_animation import add_click_animations, count_click_effects

# 一次点击，一个元素
add_click_animations(slide, [answer.shape_id])

# 一次点击，多个元素同时出现
add_click_animations(slide, [step1.shape_id, step2.shape_id])

# 分步骤：每调用一次 = 一个新的点击
add_click_animations(slide, [a1.shape_id])
add_click_animations(slide, [a2.shape_id])
add_click_animations(slide, [a3.shape_id], duration=600, effect="wipe")

# 自检
assert count_click_effects(slide) == 3
```

参数：

| 参数 | 说明 |
| :--- | :--- |
| `shape_ids` | shape 的 `.shape_id`，顺序即出现顺序 |
| `duration` | 淡入毫秒，默认 400 |
| `effect` | `fade`（默认）/ `wipe` / `fly-in` / `zoom` |

## 答案要落在括号正中

位置靠文本框而不是靠调字号：

```python
# 括号框与答案框：left/top/width/height 完全一致
# 两者都设 align=CENTER + anchor=MIDDLE
tb(slide, 5.05, y, 0.95, 0.52, [("（　）", 19, False, DARK)],
   align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
a = tb(slide, 5.05, y, 0.95, 0.52, [("是", 18, True, GREEN)],
       align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
add_click_animations(slide, [a.shape_id])
```

两个框物理位置完全重合，答案中心 = 括号中心。**不要**分别设不同的 y 或高度，
那会让答案浮在括号上方。

## 验证生成的包

```python
import zipfile
x = zipfile.ZipFile("out.pptx").read("ppt/slides/slide2.xml").decode()
assert x.count("<p:timing") == 1, "重复 timing，文件会损坏"
assert x.count('nodeType="clickEffect"') == 3
```

## 坑

| 现象 | 原因 | 解决 |
| :--- | :--- | :--- |
| PowerPoint 提示修复 | 重复 `<p:timing>` 或重复 `cTn id` | 用本库，别手写 append |
| 动画不出现 | 没有 `<p:set>` 设 visibility | 本库已含 |
| WPS/LibreOffice 不生效 | 用了非标准 preset | 用 `fade` |
| 想改动画顺序 | 只支持调用顺序 | 重新生成，别事后改 XML |
