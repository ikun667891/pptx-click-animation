# pptx-click-animation

[![Python](https://img.shields.io/badge/python-3.8%2B-blue.svg)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)
[![python-pptx](https://img.shields.io/badge/python--pptx-0.6.x%20%7C%201.x-green.svg)](https://python-pptx.readthedocs.io/)

**给 python-pptx 生成的 PPT 加上「单击才出现」动画。**

Add `appear on click` animations to presentations generated with
[python-pptx](https://python-pptx.readthedocs.io/) — the feature it has
never shipped.

---

## 这个库解决什么问题

用 python-pptx 做自动生成的课件、报告、产品演示时，最常见的需求是：

> 老师点一下，答案才出来；再点一下，出现解析。

但 **python-pptx 从 0.6 到 1.0.x 都没有任何动画 API**。官方 issue 里这个问题
被问了六年（[#1004](https://github.com/scanny/python-pptx/issues/1004)），
结论一直是「需要手工编辑 XML」。

手工写 `<p:timing>` 有两个坑，踩过的人都懂：

1. 结构深、命名空间多，写错一个 `<p:cTn>` 层级，PowerPoint 就报
   **「发现不可读取的内容，是否修复」**；
2. 每加一次动画就 append 一个 `<p:timing>`，导致**重复部件**，文件直接打不开。

本库把这两件事都封装掉了：

- 一次函数调用生成合法动画节点
- **增量添加**：多次调用复用同一个 `<p:timing>`，只往 `mainSeq` 追加
- 自动分配不冲突的 `cTn id`（重复 id 也会让 PowerPoint 拒绝打开）

## 安装

```bash
pip install python-pptx lxml
```

本库是**单文件**的，直接拷贝 `pptx_click_animation.py` 到你的项目里即可，
不需要打包发布。也可以：

```bash
git clone https://github.com/<your-name>/pptx-click-animation.git
```

## 快速开始

```python
from pptx import Presentation
from pptx_click_animation import add_click_animations

prs = Presentation()
slide = prs.slides.add_slide(prs.slide_layouts[6])

# 你的题目和答案
answer = slide.shapes.add_textbox(...)
answer.text_frame.text = "答：y = k / x（k ≠ 0）"

# 点一下，答案淡入
add_click_animations(slide, [answer.shape_id])

prs.save("demo.pptx")
```

放映时：题目先显示，**点一下**，答案出现。

### 一次点击，多个元素一起出现

```python
add_click_animations(slide, [step1.shape_id, step2.shape_id])
```

### 分步骤出现

```python
add_click_animations(slide, [a1.shape_id])   # 第 1 次点击
add_click_animations(slide, [a2.shape_id])   # 第 2 次点击
add_click_animations(slide, [a3.shape_id])   # 第 3 次点击
```

### 换效果

```python
add_click_animations(slide, [box.shape_id], duration=600, effect="wipe")
```

支持 `fade`（默认）、`wipe`、`fly-in`、`zoom`。

## 运行示例

```bash
python examples/demo.py
```

生成 `examples/demo.pptx`，按 F5 放映即可看到效果。

自检输出：

```
已生成: examples/demo.pptx
页数: 3
  第 1 页: 0 个单击动画
  第 2 页: 3 个单击动画
  第 3 页: 3 个单击动画
合计: 6 个
```

## 原理

PowerPoint 的动画存在幻灯片 XML 的 `<p:timing>` 里，一个「单击触发 + 淡入」
的最小结构是三层嵌套的 `<p:par>`：

```xml
<p:timing>
  <p:tnLst><p:par>
    <p:cTn id="1" nodeType="tmRoot">
      <p:childTnLst><p:seq>
        <p:cTn id="2" nodeType="mainSeq">
          <p:childTnLst>

            <!-- 一个点击步骤 -->
            <p:par><p:cTn fill="hold">
              <p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>
              <p:childTnLst><p:par><p:cTn fill="hold">
                <p:cTn presetID="10" presetClass="entr" nodeType="clickEffect">
                  <p:childTnLst>
                    <p:set>...style.visibility = visible...</p:set>
                    <p:animEffect transition="in" filter="fade">...</p:animEffect>
                  </p:childTnLst>
                </p:cTn>
              </p:par></p:childTnLst>
            </p:cTn></p:par>

          </p:childTnLst>
        </p:cTn>
      </p:seq></p:childTnLst>
    </p:cTn>
  </p:par></p:tnLst>
</p:timing>
```

关键点：

| 要点 | 说明 |
| :--- | :--- |
| `nodeType="clickEffect"` | 标记这是「单击触发」而不是「随上一项之后」 |
| `delay="indefinite"` | 第一层等待用户点击 |
| `<p:set>` + `style.visibility` | 动画开始前把 shape 设为可见（否则淡入无对象） |
| `presetID` / `filter` | OOXML 标准预设号，跨实现兼容 |
| `cTn id` 唯一 | 重复 id 会让 PowerPoint 判定文件损坏 |

## API

### `add_click_animations(slide, shape_ids, duration=400, effect="fade") -> int`

给一组 shape 添加「单击时出现」。**每次调用 = 一个点击步骤。**

| 参数 | 类型 | 说明 |
| :--- | :--- | :--- |
| `slide` | `pptx.slide.Slide` | 目标幻灯片 |
| `shape_ids` | `Sequence[int]` | shape 的 `.shape_id`，多个表示同时出现 |
| `duration` | `int` | 淡入毫秒数，默认 400 |
| `effect` | `str` | `fade` / `wipe` / `fly-in` / `zoom` |

返回本次写入的动画节点数。

### `count_click_effects(slide) -> int`

统计一张幻灯片上有多少个单击动画节点，方便自检。

## 兼容性

| 软件 | 状态 |
| :--- | :--- |
| Microsoft PowerPoint 2016 / 2019 / 365 | ✅ |
| WPS Office | ✅ |
| LibreOffice Impress | ✅（fade 最稳） |
| Google Slides（导入） | ⚠️ 动画会丢失，属于导入口限制 |
| Keynote（导入） | ⚠️ 同上 |

## 已知限制

- 只做**入场**动画（entrance）。退出、强调、路径动画没有封装。
- 不支持「与上一动画同时」「上一动画之后」的时序编排，只做单击触发。
- 动画顺序即调用顺序，不支持事后调整。
- 生成的 shape 最好**互相不重叠**，否则淡入时会看到下层内容。

## License

MIT © 2026
