"""
pptx_click_animation
====================

给 python-pptx 生成的演示文稿添加「单击时出现」动画。

为什么需要这个库
----------------
python-pptx 官方没有任何动画 API（截至 1.0.x）。想做出「老师点一下，
答案才出来」这种课堂效果，只能自己往 slide 的 XML 里写 `<p:timing>`。

本模块把这段 OOXML 封装成一次函数调用，并且支持**增量添加**——多次
调用不会产生重复的 `<p:timing>` 节点（那会让 PowerPoint 报「需要修复」）。

用法
----
    from pptx import Presentation
    from pptx_click_animation import add_click_animations

    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    answer = slide.shapes.add_textbox(...)
    note   = slide.shapes.add_textbox(...)

    # 点一下，answer 和 note 一起淡入
    add_click_animations(slide, [answer.shape_id, note.shape_id])

    prs.save("demo.pptx")

兼容性
------
PowerPoint 2016+ / Microsoft 365 / WPS Office / LibreOffice Impress
（fade 效果是 OOXML 标准入场动画，跨实现最稳）
"""

from __future__ import annotations

from typing import Iterable, Sequence

from lxml import etree

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"

# 支持的效果：presetID 与 filter 的对应关系（OOXML 标准预设）
EFFECTS = {
    "fade": (10, "fade"),
    "wipe": (22, "wipe(up)"),
    "fly-in": (2, "slide(fromBottom)"),
    "zoom": (23, "fade"),
}


def _qn(tag: str) -> str:
    """把 'p:cTn' 转成 '{namespace}cTn'。"""
    prefix, local = tag.split(":")
    ns = P_NS if prefix == "p" else A_NS
    return "{%s}%s" % (ns, local)


def _main_seq(slide):
    """
    返回 slide 的 <p:cTn nodeType="mainSeq"> 节点。

    - 如果已经有 <p:timing>，直接复用（增量添加）
    - 如果没有，创建完整的 timing 骨架
    """
    sp_tree = slide.shapes._spTree
    slide_el = sp_tree.getparent()

    timing = slide_el.find(_qn("p:timing"))
    if timing is not None:
        seq = timing.find(".//" + _qn("p:cTn"))
        # 找到 nodeType=mainSeq 的那一层
        for ctn in timing.iter(_qn("p:cTn")):
            if ctn.get("nodeType") == "mainSeq":
                return ctn

    # 没有 timing，建骨架
    xml = (
        '<p:timing xmlns:p="%s" xmlns:a="%s"><p:tnLst><p:par>'
        '<p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">'
        "<p:childTnLst>"
        '<p:seq concurrent="1" nextAc="seek">'
        '<p:cTn id="2" dur="indefinite" nodeType="mainSeq">'
        "<p:childTnLst/>"
        "</p:cTn>"
        '<p:prevCondLst><p:cond evt="onPrev" delay="0">'
        "<p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>"
        '<p:nextCondLst><p:cond evt="onNext" delay="0">'
        "<p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>"
        "</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>"
    ) % (P_NS, A_NS)
    slide_el.append(etree.fromstring(xml))
    timing = slide_el.find(_qn("p:timing"))
    for ctn in timing.iter(_qn("p:cTn")):
        if ctn.get("nodeType") == "mainSeq":
            return ctn
    raise RuntimeError("无法创建 timing 骨架")


def _next_id(slide) -> int:
    """扫描已有 animation id，返回下一个可用的（避免 id 冲突）。"""
    max_id = 2
    sp_tree = slide.shapes._spTree
    slide_el = sp_tree.getparent()
    timing = slide_el.find(_qn("p:timing"))
    if timing is not None:
        for el in timing.iter():
            val = el.get("id")
            if val and val.isdigit():
                max_id = max(max_id, int(val))
    return max_id + 1


def _build_par(sid: int, oid: int, duration: int, preset_id: int, filt: str) -> str:
    """构造单个 shape 的「单击触发 + 淡入」动画节点。"""
    i2, e, st, an = oid + 1, oid + 2, oid + 3, oid + 4
    return (
        '<p:par xmlns:p="' + P_NS + '" xmlns:a="' + A_NS + '">'
        '<p:cTn id="%d" fill="hold">'
        '<p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>'
        "<p:childTnLst>"
        '<p:par><p:cTn id="%d" fill="hold">'
        '<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
        "<p:childTnLst>"
        '<p:par><p:cTn id="%d" presetID="%d" presetClass="entr" '
        'presetSubtype="0" fill="hold" grpId="0" nodeType="clickEffect">'
        '<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
        "<p:childTnLst>"
        # 1) 把 shape 从隐藏切换为可见
        '<p:set><p:cBhvr><p:cTn id="%d" dur="1" fill="hold">'
        '<p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
        "<p:tgtEl><p:spTgt spid=\"%d\"/></p:tgtEl>"
        "<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>"
        "</p:cBhvr>"
        '<p:to><p:strVal val="visible"/></p:to></p:set>'
        # 2) 淡入效果
        '<p:animEffect transition="in" filter="%s">'
        '<p:cBhvr><p:cTn id="%d" dur="%d"/>'
        "<p:tgtEl><p:spTgt spid=\"%d\"/></p:tgtEl></p:cBhvr></p:animEffect>"
        "</p:childTnLst></p:cTn></p:par>"
        "</p:childTnLst></p:cTn></p:par>"
        "</p:childTnLst></p:cTn></p:par>"
    ) % (oid, i2, e, preset_id, st, sid, filt, an, duration, sid)


def add_click_animations(
    slide,
    shape_ids: Sequence[int] | Iterable[int],
    duration: int = 400,
    effect: str = "fade",
) -> int:
    """
    给一组 shape 添加「单击时出现」动画。

    参数
    ----
    slide : pptx.slide.Slide
        目标幻灯片。
    shape_ids : sequence of int
        每次单击一起出现的 shape id（同一个 shape 的 shape.shape_id）。
        传多个表示「一次点击，这些一起出现」。
    duration : int
        淡入毫秒数，默认 400。
    effect : str
        'fade' | 'wipe' | 'fly-in' | 'zoom'，默认 fade（兼容性最好）。

    返回
    ----
    int
        本次写入的动画节点数（= shape 个数）。

    说明
    ----
    每调用一次，代表**一个新的点击步骤**。想做成「第 1 题点一次、第 2 题
    再点一次」，就分两次调用。

    多次调用是安全的：会复用已有的 <p:timing>，只往 mainSeq 里追加。
    """
    ids = [int(i) for i in shape_ids]
    if not ids:
        return 0
    if effect not in EFFECTS:
        raise ValueError("effect 必须是 %s 之一" % ", ".join(EFFECTS))

    preset_id, filt = EFFECTS[effect]
    seq = _main_seq(slide)
    child_list = seq.find(_qn("p:childTnLst"))
    if child_list is None:
        child_list = etree.SubElement(seq, _qn("p:childTnLst"))

    oid = _next_id(slide)
    count = 0
    for sid in ids:
        child_list.append(etree.fromstring(_build_par(sid, oid, duration, preset_id, filt)))
        oid += 5
        count += 1
    return count


def count_click_effects(slide) -> int:
    """统计一张幻灯片上有多少个「单击」动画节点（方便自检）。"""
    sp_tree = slide.shapes._spTree
    slide_el = sp_tree.getparent()
    timing = slide_el.find(_qn("p:timing"))
    if timing is None:
        return 0
    return sum(1 for el in timing.iter() if el.get("nodeType") == "clickEffect")


__all__ = ["add_click_animations", "count_click_effects", "EFFECTS"]
