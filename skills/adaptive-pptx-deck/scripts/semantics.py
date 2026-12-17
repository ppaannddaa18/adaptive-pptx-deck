"""形状名 → 组件语义。

motion_spec 与 build_deck 共用这一层：把 `r_card0`、`b_row1_2` 这样的名字拆成
「组件 comp + 逻辑单元 unit」，再归入组件类 class。规则用显式表，不用“去掉末尾
数字”的通用正则 —— `b_row{c}_{j}` 是两级索引，`c_fig_ph_t` 是占位变体，通用
正则都会拆错。
"""
from __future__ import annotations

import re

# (role, comp) → class。role 是名字里第一个下划线前的字母。
CLASS_BY_ROLE_COMP = {
    ("a", "bg"): "canvas",
    ("a", "block"): "canvas",
    ("a", "band"): "canvas",
    ("a", "frame"): "canvas",
    ("a", "wm"): "canvas",
    ("a", "scrim"): "canvas",
    ("k", "kicker"): "header",
    ("k", "rule"): "header",
    ("k", "subrule"): "header",
    ("k", "pill"): "header",
    ("k", "accent"): "header",
    ("k", "sep"): "header",
    ("k", "vsep"): "header",
    ("k", "ruler"): "header",
    ("k", "bar"): "header",
    ("t", "title"): "title",
    ("s", "sub"): "subtitle",
    ("s", "meta"): "subtitle",
    ("s", "toc"): "subtitle",
    ("s", "note"): "subtitle",
    ("s", "cap"): "subtitle",
    ("s", "adv"): "subtitle",
    ("s", "attr"): "subtitle",
    ("b", "lead"): "subtitle",
    ("b", "axis"): "subtitle",
    ("n", "num"): "emphasis",
    ("n", "toc"): "emphasis",
    ("n", "val"): "emphasis",
    ("n", "step"): "emphasis",
    ("n", "idx"): "emphasis",
    ("b", "toc"): "body",
    ("b", "lab"): "body",
    ("b", "row"): "body",
    ("b", "head"): "body",
    ("b", "h"): "body",
    ("b", "t"): "body",
    ("b", "call"): "body",
    ("b", "quote"): "body",
    ("b", "take"): "takeaway",
    ("k", "take"): "takeaway",
    ("s", "take"): "takeaway",
    ("q", "take"): "takeaway",
    ("b", "c"): "body",
    ("b", "tag"): "body",
    ("b", "ph"): "subtitle",
    ("b", "tl"): "subtitle",
    ("r", "card"): "container",
    ("r", "panel"): "container",
    ("r", "col"): "container",
    ("r", "callout"): "container",
    ("r", "figbox"): "container",
    ("r", "take"): "takeaway",
    ("q", "dot"): "marker",
    ("q", "ring"): "marker",
    ("q", "tl"): "marker",
    ("q", "vs"): "marker",
    ("q", "node"): "marker",
    ("q", "icon"): "marker",
    ("q", "pill"): "marker",
    ("d", "art"): "marker",
    ("l", "link"): "connector",
    ("l", "tl"): "connector",
    ("l", "tick"): "connector",
    ("l", "axis"): "connector",
    ("l", "prog"): "connector",
    ("c", "fig"): "media",
    ("c", "chart"): "media",
    ("c", "table"): "media",
    ("c", "svg"): "media",
    ("c", "tbl"): "media",
    ("p", "page"): "furniture",
    ("f", "note"): "furniture",
    ("f", "nav"): "furniture",
}

# 名字没命中上面的表时，按角色给出保守分类。
CLASS_BY_ROLE = {
    "a": "canvas", "k": "header", "t": "title", "s": "subtitle",
    "r": "container", "n": "emphasis", "b": "body", "c": "media",
    "q": "marker", "l": "connector", "d": "marker",
    "p": "furniture", "f": "furniture",
}

COMPARE_ROW_COMPS = ("lab", "row", "ruler")
COMPARE_COL_COMPS = ("col", "head", "accent")


def _strip_morph_prefix(name: str) -> str:
    return name.lstrip("!") if isinstance(name, str) else ""


def role_of(name):
    stem = _strip_morph_prefix(name)
    return stem.split("_")[0] if "_" in stem else stem


def split_name(name):
    """返回 (comp, index, col)。col 在 compare 的 b_row{c}_{j} / k_ruler{c}_{j} 上有值。"""
    stem = _strip_morph_prefix(name)
    m = re.fullmatch(r"b_row(\d+)_(\d+)", stem)
    if m:
        return "row", int(m.group(2)), int(m.group(1))
    m = re.fullmatch(r"k_ruler(\d+)_(\d+)", stem)
    if m:
        return "ruler", int(m.group(2)), int(m.group(1))
    m_bg_ph = re.fullmatch(r"a_bg(\d+)?_ph\d*(?:_t)?", stem)
    if m_bg_ph:
        idx = int(m_bg_ph.group(1)) if m_bg_ph.group(1) else None
        return "bg", idx, None
    m_ph = re.fullmatch(r"c_(fig|svg|tbl)(\d+)?_ph\d*(?:_t)?", stem)
    if m_ph:
        idx = int(m_ph.group(2)) if m_ph.group(2) else None
        return m_ph.group(1), idx, None
    m = re.fullmatch(r"([a-z])_([a-z]+)(\d+)?", stem)
    if m:
        index = int(m.group(3)) if m.group(3) else None
        return m.group(2), index, None
    return (stem.split("_", 1)[1] if "_" in stem else stem), None, None


def class_of(role, comp):
    return CLASS_BY_ROLE_COMP.get((role, comp)) or CLASS_BY_ROLE.get(role, role)


def unit_of(archetype, comp, index):
    """同一逻辑单元共用一个 unit key；返回 None 表示独立单例。"""
    # 只有无序号的媒体占位态（c_fig / c_fig_ph / c_fig_ph_t）是同一个单元；
    # 带序号的插图（c_fig0、c_fig1…）按序号归入各自逻辑单元，不能共用一个 key，
    # 否则所有插图会被当成同一个单元同步入场（F75）。
    if comp in ("fig", "svg", "tbl") and index is None:
        return comp
    if index is None:
        return None
    # 连接线单独成单元：process 版式要把所有连接线放在“连线拍”统一入场，
    # 不能和同序号的步骤内容共用一个 unit（否则 min(beat) 会把整步拖进连线拍）。
    if comp == "link":
        return f"conn{index}"
    if comp == "axis":
        return f"axis{index}"
    if archetype == "compare":
        if comp in COMPARE_ROW_COMPS:
            return f"row{index}"
        if comp in COMPARE_COL_COMPS:
            return f"col{index}"
    return f"i{index}"


def parse_shape(name, archetype=None):
    """把形状名解析成组件语义。未知名字退回角色分类，不抛错。"""
    role = role_of(name)
    comp, index, col = split_name(name)
    return {
        "name": name,
        "role": role,
        "comp": comp,
        "class": class_of(role, comp),
        "unit": unit_of(archetype, comp, index),
        "index": index,
        "col": col,
        "known": (role, comp) in CLASS_BY_ROLE_COMP,
    }
