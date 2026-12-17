#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""公共 OOXML / 颜色 / 字体继承 / 动效常量工具。

统一多个脚本间原本重复且漂移的底层逻辑：
- ``normalize_hex`` / ``is_valid_hex`` / ``hex_luma``：严格 6 位十六进制颜色校验（支持 3 位展开）；
- ``set_rpr_ea_ordered``：按 CT_TextCharacterProperties schema 顺序写入 ``<a:ea>``；
- ``font_max``：支持 run / 段落 / 占位符 / 版式 / 母版 / 演示文稿全链继承的最大字号读取；
- ``cleanup_presentation_slide_refs``：删页或换页后同步清理/重写 ``p14:sectionLst`` 与 ``p:custShowLst``；
- ``EFFECT_NAMES`` / ``DIRECTIONAL_EFFECTS`` / ``DIRECTION_INTS``：动效与方向枚举单一事实源。
"""
from __future__ import annotations

import re

from lxml import etree
from pptx.oxml.ns import qn

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"

_HEX6_RE = re.compile(r"^[0-9A-Fa-f]{6}$")
_HEX3_RE = re.compile(r"^[0-9A-Fa-f]{3}$")

# PowerPoint MsoAnimEffect 枚举名映射
EFFECT_NAMES: dict[int, str] = {
    1: "Appear",
    2: "Fly",
    9: "Dissolve",
    10: "Fade",
    12: "Peek",
    16: "Split",
    17: "Stretch",
    22: "Wipe",
    23: "Zoom",
    26: "Ascend",
    30: "Float",
    31: "GrowAndTurn",
    34: "RiseUp",
    37: "RiseUp",
    39: "Expand",
    42: "Float",
    47: "Descend",
}

# 支持 Direction 的入场效果 ID（PowerPoint COM EffectType）
DIRECTIONAL_EFFECTS: frozenset[int] = frozenset({2, 12, 16, 17, 22})

# MsoAnimDirection 完整方向常量表（Wipe / Stretch / Fly / Peek / Split）
# 注意：PowerPoint COM 实测 Wipe 与 Stretch 的 1..4 语义相反，此处以实测值为准。
DIRECTION_INTS: dict[tuple[int, str], int] = {
    # Wipe (22): Up=1(from bottom), Right=2(from left), Down=3(from top), Left=4(from right)
    (22, "left"): 2,
    (22, "right"): 4,
    (22, "bottom"): 1,
    (22, "top"): 3,
    (22, "from_left"): 2,
    (22, "from_right"): 4,
    (22, "from_bottom"): 1,
    (22, "from_top"): 3,
    # Stretch (17): 实测 left=4, right=2, top=1, bottom=3, across/center=16
    (17, "across"): 16,
    (17, "center"): 16,
    (17, "top"): 1,
    (17, "right"): 2,
    (17, "bottom"): 3,
    (17, "left"): 4,
    (17, "from_top"): 1,
    (17, "from_right"): 2,
    (17, "from_bottom"): 3,
    (17, "from_left"): 4,
    # Fly (2): Up=1(from bottom), Right=2(from left), Down=3(from top), Left=4(from right)
    # PowerPoint COM 也接受 11..14，但 1..4 在所有 Office 版本中语义稳定（from_bottom=1..）
    (2, "bottom"): 1,
    (2, "left"): 2,
    (2, "top"): 3,
    (2, "right"): 4,
    (2, "from_bottom"): 1,
    (2, "from_left"): 2,
    (2, "from_top"): 3,
    (2, "from_right"): 4,
    # Peek (12): 同 Wipe（Up=1, Right=2, Down=3, Left=4）
    (12, "bottom"): 1,
    (12, "left"): 2,
    (12, "top"): 3,
    (12, "right"): 4,
    (12, "from_bottom"): 1,
    (12, "from_left"): 2,
    (12, "from_top"): 3,
    (12, "from_right"): 4,
    # Split (16): HorizontalIn=17, HorizontalOut=18, VerticalIn=19, VerticalOut=20
    (16, "horizontal_in"): 17,
    (16, "horizontal_out"): 18,
    (16, "vertical_in"): 19,
    (16, "vertical_out"): 20,
    (16, "in"): 17,
    (16, "out"): 18,
    (16, "horizontal"): 18,
    (16, "vertical"): 20,
}

DIRECTION_INTS_BY_NAME: dict[str, dict[str, int]] = {
    "Wipe": {"left": 2, "right": 4, "top": 3, "bottom": 1},
    "Stretch": {"left": 4, "right": 2, "top": 1, "bottom": 3, "across": 16, "center": 16},
    "Fly": {"left": 2, "right": 4, "top": 3, "bottom": 1},
    "Peek": {"left": 2, "right": 4, "top": 3, "bottom": 1},
    "Split": {"horizontal_in": 17, "horizontal_out": 18, "vertical_in": 19, "vertical_out": 20, "in": 17, "out": 18},
}


def resolve_direction_int(effect_name: str, effect_id: int, from_dir: str | None) -> int | None:
    """将 (effect_name, effect_id, from_dir) 解析为 PowerPoint MsoAnimDirection 整数。"""
    eid = int(effect_id)
    if eid not in DIRECTIONAL_EFFECTS or not from_dir or from_dir == "auto":
        return None
    key = str(from_dir).strip().lower()
    val = DIRECTION_INTS.get((eid, key))
    if val is not None:
        return val
    return DIRECTION_INTS_BY_NAME.get(str(effect_name or ""), {}).get(key)

# CT_TextCharacterProperties 中允许出现在 <a:ea> 之后的元素标签
_RPR_AFTER_EA = {
    qn("a:cs"),
    qn("a:sym"),
    qn("a:hlinkClick"),
    qn("a:hlinkMouseOver"),
    qn("a:rtl"),
    qn("a:extLst"),
}


def is_valid_hex(val) -> bool:
    if not isinstance(val, str):
        return False
    s = val.strip().lstrip("#")
    return bool(_HEX6_RE.match(s) or _HEX3_RE.match(s))


def normalize_hex(val, fallback: str | None = None) -> str:
    """规范化十六进制颜色为 6 位大写（无 #）；支持 3 位缩写展开。"""
    if isinstance(val, str):
        s = val.strip().lstrip("#")
        if _HEX6_RE.match(s):
            return s.upper()
        if _HEX3_RE.match(s):
            return "".join(ch * 2 for ch in s).upper()
    if fallback is not None:
        fb = str(fallback).strip().lstrip("#")
        if _HEX6_RE.match(fb):
            return fb.upper()
        if _HEX3_RE.match(fb):
            return "".join(ch * 2 for ch in fb).upper()
        return "000000"
    raise ValueError(f"非法十六进制颜色：{val!r}")


def hex_luma(val, fallback: float = 255.0) -> float:
    """按 ITU-R BT.601 计算 RGB 亮度（0..255）。"""
    try:
        h = normalize_hex(val)
    except ValueError:
        return fallback
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return 0.299 * r + 0.587 * g + 0.114 * b


def set_rpr_ea_ordered(rpr, cjk_font: str) -> None:
    """按 OOXML CT_TextCharacterProperties 顺序写入或更新 ``<a:ea>``。"""
    if rpr is None or not cjk_font:
        return
    ea = rpr.find(qn("a:ea"))
    if ea is None:
        ea = etree.Element(qn("a:ea"))
        latin = rpr.find(qn("a:latin"))
        if latin is not None:
            rpr.insert(list(rpr).index(latin) + 1, ea)
        else:
            inserted = False
            for idx, child in enumerate(list(rpr)):
                if child.tag in _RPR_AFTER_EA:
                    rpr.insert(idx, ea)
                    inserted = True
                    break
            if not inserted:
                rpr.append(ea)
    ea.set("typeface", str(cjk_font))


def _sz_from_lst_style(lst_style, level: int = 0) -> float:
    if lst_style is None:
        return 0.0
    tag = qn(f"a:lvl{min(max(level, 0), 8) + 1}pPr")
    lvl = lst_style.find(tag)
    if lvl is not None:
        def_rpr = lvl.find(qn("a:defRPr"))
        if def_rpr is not None and def_rpr.get("sz"):
            try:
                return int(def_rpr.get("sz")) / 100.0
            except ValueError:
                pass
    for fallback_tag in (qn("a:defPPr"), qn("a:lvl1pPr")):
        node = lst_style.find(fallback_tag)
        if node is not None:
            def_rpr = node.find(qn("a:defRPr"))
            if def_rpr is not None and def_rpr.get("sz"):
                try:
                    return int(def_rpr.get("sz")) / 100.0
                except ValueError:
                    pass
    return 0.0


def _ph_key(el) -> tuple[str | None, str | None]:
    ph = el.find(f".//{qn('p:nvPr')}/{qn('p:ph')}")
    if ph is None:
        return None, None
    return ph.get("type"), ph.get("idx")


def _find_matching_ph_lst_style(container_el, ph_type: str | None, ph_idx: str | None):
    if container_el is None:
        return None
    for sp in container_el.findall(f".//{qn('p:sp')}"):
        t, i = _ph_key(sp)
        if ph_idx is not None and i == ph_idx:
            return sp.find(f".//{qn('p:txBody')}/{qn('a:lstStyle')}")
        if ph_type is not None and t == ph_type:
            return sp.find(f".//{qn('p:txBody')}/{qn('a:lstStyle')}")
    return None


def font_max(shape, prs=None) -> float:
    """获取形状内最大字号（pt），支持 run/段/占位符/版式/母版/演示文稿完整继承链。"""
    if not getattr(shape, "has_text_frame", False):
        return 0.0
    best = 0.0
    levels: set[int] = set()
    for p in shape.text_frame.paragraphs:
        levels.add(getattr(p, "level", 0) or 0)
        if p.font and p.font.size:
            best = max(best, float(p.font.size.pt))
        for r in p.runs:
            if r.font and r.font.size:
                best = max(best, float(r.font.size.pt))
        # 段落 XML 级 defRPr
        p_el = getattr(p, "_p", None)
        if p_el is not None:
            ppr = p_el.find(qn("a:pPr"))
            if ppr is not None:
                dr = ppr.find(qn("a:defRPr"))
                if dr is not None and dr.get("sz"):
                    try:
                        best = max(best, int(dr.get("sz")) / 100.0)
                    except ValueError:
                        pass
    if best > 0.0:
        return best

    # 从形状自身 lstStyle、版式占位符、母版占位符、母版 txStyles、演示文稿 defaultTextStyle 依次兜底
    el = getattr(shape, "_element", None)
    if el is None:
        return 0.0
    lvl = min(levels) if levels else 0
    best = _sz_from_lst_style(el.find(f".//{qn('p:txBody')}/{qn('a:lstStyle')}"), lvl)
    if best > 0.0:
        return best

    ph_type, ph_idx = _ph_key(el)
    slide = None
    try:
        slide = shape.part.slide
    except Exception:
        slide = None

    layout = getattr(slide, "slide_layout", None) if slide is not None else None
    master = getattr(layout, "slide_master", None) if layout is not None else None

    if layout is not None and (ph_type is not None or ph_idx is not None):
        best = _sz_from_lst_style(_find_matching_ph_lst_style(layout._element, ph_type, ph_idx), lvl)
        if best > 0.0:
            return best

    if master is not None:
        if ph_type is not None or ph_idx is not None:
            best = _sz_from_lst_style(_find_matching_ph_lst_style(master._element, ph_type, ph_idx), lvl)
            if best > 0.0:
                return best
        tx_styles = master._element.find(qn("p:txStyles"))
        if tx_styles is not None:
            if ph_type in ("title", "ctrTitle", "subTitle"):
                style_tag = qn("p:titleStyle")
            elif ph_type in ("body", "obj", "tbl", "chart"):
                style_tag = qn("p:bodyStyle")
            else:
                style_tag = qn("p:otherStyle")
            best = _sz_from_lst_style(tx_styles.find(style_tag), lvl)
            if best > 0.0:
                return best

    if prs is not None:
        def_style = prs._element.find(qn("p:defaultTextStyle"))
        best = _sz_from_lst_style(def_style, lvl)
        if best > 0.0:
            return best
    return 0.0


def cleanup_presentation_slide_refs(
    prs,
    *,
    removed_ids: set[str] | None = None,
    id_remap: dict[str, str] | None = None,
    clear_all: bool = False,
) -> int:
    """同步清理或重写 presentation.xml 中 ``p14:sectionLst`` 与 ``p:custShowLst`` 的旧 slide ID。

    返回处理的引用数量。
    """
    root = prs._element
    changed = 0
    removed_set = {str(x) for x in (removed_ids or set())}
    remap_dict = {str(k): str(v) for k, v in (id_remap or {}).items()}

    # 1) <p:custShowLst>
    cust_lst = root.find(qn("p:custShowLst"))
    if cust_lst is not None:
        if clear_all:
            root.remove(cust_lst)
            changed += 1
        else:
            for show in list(cust_lst.findall(qn("p:custShow"))):
                sld_lst = show.find(qn("p:sldLst"))
                if sld_lst is None:
                    continue
                for sld in list(sld_lst.findall(qn("p:sld"))):
                    # custShow 的 <p:sld r:id="..."/> 依赖 rId；若已被删或失效则清理
                    rid = sld.get(qn("r:id"))
                    if rid and rid in removed_set:
                        sld_lst.remove(sld)
                        changed += 1
                    elif rid and rid in remap_dict:
                        sld.set(qn("r:id"), remap_dict[rid])
                        changed += 1
                if len(list(sld_lst)) == 0:
                    cust_lst.remove(show)
                    changed += 1
            if len(list(cust_lst)) == 0:
                root.remove(cust_lst)
                changed += 1

    # 2) <p:extLst>/<p:ext>/<p14:sectionLst>
    ext_lst = root.find(qn("p:extLst"))
    if ext_lst is not None:
        sec_lst_tag = f"{{{P14_NS}}}sectionLst"
        sec_tag = f"{{{P14_NS}}}section"
        sld_id_lst_tag = f"{{{P14_NS}}}sldIdLst"
        sld_id_tag = f"{{{P14_NS}}}sldId"
        for ext in list(ext_lst.findall(qn("p:ext"))):
            sec_lst = ext.find(sec_lst_tag)
            if sec_lst is None:
                continue
            if clear_all:
                ext_lst.remove(ext)
                changed += 1
                continue
            for sec in list(sec_lst.findall(sec_tag)):
                id_lst = sec.find(sld_id_lst_tag)
                if id_lst is None:
                    continue
                for sid_el in list(id_lst.findall(sld_id_tag)):
                    sid = sid_el.get("id")
                    if sid is None:
                        continue
                    if sid in remap_dict:
                        sid_el.set("id", remap_dict[sid])
                        changed += 1
                    elif sid in removed_set:
                        id_lst.remove(sid_el)
                        changed += 1
                if len(list(id_lst)) == 0:
                    sec_lst.remove(sec)
                    changed += 1
            if len(list(sec_lst)) == 0:
                ext_lst.remove(ext)
                changed += 1
        if len(list(ext_lst)) == 0:
            root.remove(ext_lst)
            changed += 1

    return changed
