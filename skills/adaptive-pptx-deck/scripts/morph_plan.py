#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""morph_plan.py —— 从一份 deck 生成「三条平滑线索」的 morph.json。

三条线：
1. 报头：页标题 / 眉标 / 页码 / 短横线，改名成 !!t_title / !!k_chapter / !!p_page /
   !!rule，转场里原地换字。先按约定名字认，认不到再按几何兜底；取最长的连续页段，
   不足 2 页不建轨（缺页写进警告）。
2. 进度轨：左边缘 1pt 浅轨 + 2.5pt 主色进度条，高度按页号线性生长（可 --no-rail 关）。
3. 主块：每页选一块贯穿变形（可 --no-hero 关）。优先“没有文字叠在上面”的块（照片、
   图表、纯色块），没有才退回容器卡并标注；整幅照片页（按图片内容判定）与无候选页
   显式断档，拆成 !!hero / !!hero2 / …；不足 2 页的段不建链。

只做两件写操作：补进度轨（幂等，已有则跳过），以及写出 morph.json。
两者一起成组提交（REPAIR_CONTRACT §3.2）：deck 与计划同组，备份后缀
``.pre-plan``；只写计划时同样用 ``safeio.atomic_write_json`` 原子写。
其余形状的改名与切换由 morph_apply.py 执行。

写入前先做路径身份检查（§2.2）：``--out`` 与 ``--deck`` / ``--spec`` /
``<out>.rejected.json`` 任一指向同一文件即拒绝，且检查发生在读 deck 与任何
落盘之前（F35）。

降级记录（例如主题色解析不了、图片身份读不出、形状缺几何）统一进
``[warn]`` 与计划的 ``warnings`` 数组，不静默吞掉（§5）。

用法：
  python scripts/morph_plan.py --deck out/deck.pptx --spec out/build/anim_spec.json \
      --out out/build/morph.json
"""
from __future__ import annotations

import argparse
import json
import os
import re
import subprocess
import sys
import xml.etree.ElementTree as ET

# 契约 §0.1：脚本可直接执行，也必须能在「自身目录不在 sys.path 上」的启动方式
# （runpy / 从其他 cwd 加载）下找到同目录的 safeio。
_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_COLOR_TYPE, MSO_FILL, MSO_THEME_COLOR
from pptx.enum.shapes import MSO_CONNECTOR
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.util import Inches, Pt

import safeio  # noqa: E402  （需要先把自己所在目录加入 sys.path）

EMU = 914400
SLIDE_AREA = None          # 运行时填
TITLE_TOP = 2.6            # 标题搜索范围（英寸）
KICKER_TOP = 2.4
PAGE_NUM_TOP = 0.7
MIN_BLOCK_AREA = 2.0       # in²
MIN_BLOCK_H = 0.35         # in
TEXT_OVERLAP_MAX = 0.15    # 块面积里被文字覆盖的比例
PHOTO_COVER = 0.90         # 铺满判定
FALLBACK_COLOR = (0xB1, 0x87, 0x4D)
PAGE_NUM_BOTTOM = 0.85     # 底部 15% 也算页码区（页脚页码）
RULE_MAX_H = 0.04          # 短横线最大高度（英寸）
RULE_MIN_W = 0.2           # 短横线最小宽度，用来排除进度轨（轨的宽度是 0）
PAGE_NUM_RE = re.compile(r"^\d+\s*/\s*\d+$")

DRAWINGML_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"

# 主题色槽位：MSO_THEME_COLOR → 主题 XML <a:clrScheme> 的子元素名
SCHEME_SLOTS = {
    MSO_THEME_COLOR.ACCENT_1: "accent1",
    MSO_THEME_COLOR.ACCENT_2: "accent2",
    MSO_THEME_COLOR.ACCENT_3: "accent3",
    MSO_THEME_COLOR.ACCENT_4: "accent4",
    MSO_THEME_COLOR.ACCENT_5: "accent5",
    MSO_THEME_COLOR.ACCENT_6: "accent6",
    MSO_THEME_COLOR.TEXT_1: "dk1",
    MSO_THEME_COLOR.DARK_1: "dk1",
    MSO_THEME_COLOR.TEXT_2: "dk2",
    MSO_THEME_COLOR.DARK_2: "dk2",
    MSO_THEME_COLOR.BACKGROUND_1: "lt1",
    MSO_THEME_COLOR.LIGHT_1: "lt1",
    MSO_THEME_COLOR.BACKGROUND_2: "lt2",
    MSO_THEME_COLOR.LIGHT_2: "lt2",
    MSO_THEME_COLOR.HYPERLINK: "hlink",
    MSO_THEME_COLOR.FOLLOWED_HYPERLINK: "folHlink",
}

# 本次运行的降级记录（机器可读地写进计划的 warnings 数组）
WARNINGS: list[str] = []


def _warn(message):
    """记录一条降级并打印 ``[warn]``；同样的消息只记一次，避免逐页刷屏。"""
    if message in WARNINGS:
        return
    WARNINGS.append(message)
    print(f"[warn] {message}")


def _missing_geometry(sh):
    """缺 <a:xfrm> 等几何信息的形状：跳过并留下警告（F39）。"""
    _warn(f"形状 {sh.name!r} 缺少几何信息（无 <a:xfrm>），已跳过")
    return None


# 约定名 → 轨道 slug；允许带 !! / ! 前缀
NAME_MAP = {
    "t_title": "t_title",
    "k_kicker": "k_chapter",
    "k_chapter": "k_chapter",
    "p_page": "p_page",
    "rule": "rule",
    "k_rule": "rule",
}

# inventory 给重复角色加页号后缀（p_page2、k_chapter2、rule3…）。先精确匹配，
# 再按后缀归到同一 slug；t_title2 是标题第二行，不并进 t_title（同页两个目标）。
SUFFIX_RULES = (
    (re.compile(r"^p_page\d+$"), "p_page"),
    (re.compile(r"^k_chapter\d+$"), "k_chapter"),
    (re.compile(r"^k_kicker\d+$"), "k_chapter"),
    (re.compile(r"^k_rule\d+$"), "rule"),
    (re.compile(r"^rule\d+$"), "rule"),
)


def slug_of(name):
    """形状名 → 报头 slug；认不出返回 None。"""
    bare = name.lstrip("!")
    slug = NAME_MAP.get(bare)
    if slug:
        return slug
    for pattern, slug in SUFFIX_RULES:
        if pattern.match(bare):
            return slug
    return None


# ---------- 几何 ----------

def box(sh):
    """形状的 (x, y, w, h)，单位英寸；取不到几何时返回 None。

    python-pptx 在形状缺少 <a:xfrm>（或 group/sp 里几何不完整）时，
    ``left/top/width/height`` 都是 None，直接相除会抛裸 TypeError。
    这里统一返回 None，由调用方跳过并记录警告（F39）。
    """
    try:
        left, top, width, height = sh.left, sh.top, sh.width, sh.height
    except (AttributeError, TypeError):
        return None
    if left is None or top is None or width is None or height is None:
        return None
    return (left / EMU, top / EMU, width / EMU, height / EMU)


def area(b):
    return b[2] * b[3]


def overlap(a, b):
    w = min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0])
    h = min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1])
    return max(0.0, w) * max(0.0, h)


def font_max(sh):
    best = 0.0
    if not sh.has_text_frame:
        return best
    for par in sh.text_frame.paragraphs:
        for run in par.runs:
            if run.font.size:
                best = max(best, run.font.size.pt)
    return best


def text_of(sh):
    return sh.text_frame.text.strip() if sh.has_text_frame else ""


def is_line(sh):
    b = box(sh)
    return b is not None and (b[2] < 0.02 or b[3] < 0.02)


def is_full_bleed(sh):
    """铺满整页的形状：图片、蒙版、纯色底都算；缺几何时不算。"""
    b = box(sh)
    if b is None:
        return False
    return area(b) >= PHOTO_COVER * (SLIDE_AREA[0] * SLIDE_AREA[1])


def runs(pages, min_len=2):
    """把页号切成连续段，只返回长度达标的段。"""
    out, cur = [], []
    for p in sorted(set(pages)):
        if cur and p == cur[-1] + 1:
            cur.append(p)
        else:
            if len(cur) >= min_len:
                out.append(cur)
            cur = [p]
    if len(cur) >= min_len:
        out.append(cur)
    return out


def _theme_palette(sh):
    """从形状所属母版的主题里读出 {槽位: (r, g, b)}；读不出返回 None 并记警告。"""
    try:
        master_part = sh.part.slide_layout.slide_master.part
        theme_blob = master_part.part_related_by(RT.THEME).blob
        root = ET.fromstring(theme_blob)
    except (AttributeError, KeyError, TypeError, ValueError, OSError,
            ET.ParseError) as exc:
        _warn(f"短横线颜色：读不到母版主题色板（{type(exc).__name__}: {exc}）")
        return None
    ns = {"a": DRAWINGML_NS}
    scheme = root.find("a:themeElements/a:clrScheme", ns)
    if scheme is None:
        _warn("短横线颜色：母版主题里没有 <a:clrScheme>")
        return None
    palette = {}
    for slot in ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3",
                 "accent4", "accent5", "accent6", "hlink", "folHlink"):
        node = scheme.find("a:" + slot, ns)
        if node is None:
            continue
        raw = None
        srgb = node.find("a:srgbClr", ns)
        sysclr = node.find("a:sysClr", ns)
        if srgb is not None:
            raw = srgb.get("val")
        elif sysclr is not None:
            raw = sysclr.get("lastClr")
        if raw and re.fullmatch(r"[0-9A-Fa-f]{6}", raw):
            palette[slot] = (int(raw[0:2], 16), int(raw[2:4], 16), int(raw[4:6], 16))
    if not palette:
        _warn("短横线颜色：母版主题色板为空，无法解析主题色")
        return None
    return palette


def _apply_brightness(color, ratio):
    """按 python-pptx 的 brightness 语义近似提亮/压暗一个 RGB。"""
    ratio = max(-1.0, min(1.0, float(ratio)))
    if ratio >= 0:
        return tuple(int(round(v + (255 - v) * ratio)) for v in color)
    return tuple(int(round(v * (1 + ratio))) for v in color)


def _color_from_format(fmt, sh):
    """ColorFormat → (r, g, b)。

    显式 RGB 直接取；主题色（MSO_COLOR_TYPE.SCHEME）按形状所在母版的主题
    色板解析——旧实现用 ``rgb`` 取主题色会得到 None，随即被 ``except: pass``
    吞成「没有颜色」，进度轨退回米色（F38）。确实解析不了时返回 None 并记
    一条 ``[warn]``，由调用方退回兜底色，降级记录写进计划的 warnings。
    """
    try:
        color_type = fmt.type
    except (AttributeError, TypeError, ValueError) as exc:
        _warn(f"短横线颜色：读取颜色类型失败（{type(exc).__name__}: {exc}）")
        return None
    if color_type is None:
        return None
    if color_type == MSO_COLOR_TYPE.RGB:
        try:
            rgb = fmt.rgb
        except (AttributeError, TypeError, ValueError) as exc:
            _warn(f"短横线颜色：读取 RGB 失败（{type(exc).__name__}: {exc}）")
            return None
        return None if rgb is None else (rgb[0], rgb[1], rgb[2])
    if color_type == MSO_COLOR_TYPE.SCHEME:
        try:
            theme_color = fmt.theme_color
            brightness = float(fmt.brightness or 0.0)
        except (AttributeError, TypeError, ValueError) as exc:
            _warn(f"短横线颜色：读取主题色失败（{type(exc).__name__}: {exc}）")
            return None
        slot = SCHEME_SLOTS.get(theme_color)
        palette = _theme_palette(sh)
        if not slot or not palette:
            _warn(f"短横线主题色 {theme_color} 无法解析，进度轨退回兜底色")
            return None
        base = palette.get(slot)
        if base is None:
            _warn(f"短横线主题色 {slot} 不在母版色板里，进度轨退回兜底色")
            return None
        return _apply_brightness(base, brightness)
    _warn(f"短横线颜色类型 {color_type} 暂不支持（只认 RGB/主题色），"
          "进度轨退回兜底色")
    return None


def rule_color(sh):
    """短横线的颜色：优先线条色，其次填充色（通栏细矩形常用填充）。

    只读 ``fill.type`` 再取 ``fore_color``：直接访问 ``line.color`` 会把 <a:noFill/>
    改写成空的 <a:solidFill/>（python-pptx 的 fore_color 会强制转实色），
    细线因此多渲染 1px，静态回归能测出来。
    """
    saw_solid = False
    try:
        if sh.line.fill.type == MSO_FILL.SOLID:
            saw_solid = True
            c = _color_from_format(sh.line.fill.fore_color, sh)
            if c:
                return c
    except (AttributeError, TypeError, ValueError) as exc:
        _warn(f"短横线线条色读取失败（{type(exc).__name__}: {exc}）")
    try:
        if sh.fill.type == MSO_FILL.SOLID:
            saw_solid = True
            c = _color_from_format(sh.fill.fore_color, sh)
            if c:
                return c
    except (AttributeError, TypeError, ValueError) as exc:
        _warn(f"短横线填充色读取失败（{type(exc).__name__}: {exc}）")
    if not saw_solid:
        _warn("短横线没有实心线条或填充色，进度轨退回兜底色")
    return None


def blend(c, ratio):
    """ratio=0 → 原色，ratio=1 → 白。"""
    return RGBColor(*[int(v + (255 - v) * ratio) for v in c])


def rel_path(path):
    """相对当前目录；跨盘符退绝对路径。"""
    full = os.path.abspath(path)
    try:
        return os.path.relpath(full, os.getcwd()).replace("\\", "/")
    except ValueError:
        return full.replace("\\", "/")


# ---------- 识别 ----------

def _picture_identity(sh):
    """整幅图片的身份键：优先内容 sha1，读不到 blob 时退回图片部件名。

    读不出 ``blob`` 时**不能**用 ``id(sh)`` 兜底：每页的形状对象都不同，
    ``id()`` 会把同一张模板底图的每一页都当成「全篇只出现一次」，于是每页都
    被判成整幅照片页，主块链消失（F37）。图片部件名对同一张图的所有副本相同，
    仍然能识别「模板底图重复出现」；连部件都定位不到时返回 None，调用方跳过。
    """
    try:
        return ("sha1", sh.image.sha1)
    except (AttributeError, KeyError, TypeError, ValueError, OSError):
        pass
    try:
        r_id = sh._element.blipFill.blip.rEmbed
        part = sh.part.related_part(r_id)
        return ("part", str(part.partname))
    except (AttributeError, KeyError, TypeError, ValueError, OSError):
        return None


def photo_pages(prs):
    """整幅照片页：铺满整页、且这张图全篇只出现一两次（模板底图会出现很多次）。"""
    seen = {}
    for slide in prs.slides:
        for sh in slide.shapes:
            if sh.shape_type != 13:
                continue
            b = box(sh)
            if b is None:
                _missing_geometry(sh)
                continue
            if area(b) < PHOTO_COVER * (SLIDE_AREA[0] * SLIDE_AREA[1]):
                continue
            key = _picture_identity(sh)
            if key is None:
                _warn(f"图片 {sh.name!r} 读不出内容也定位不到图片部件，"
                      "已跳过整幅照片判定")
                continue
            seen.setdefault(key, []).append(slide)
    pages = set()
    for key, slides in seen.items():
        if len(slides) <= 2:
            for s in slides:
                pages.add(prs.slides.index(s) + 1)
    return pages


def detect_header(prs):
    """返回 {slug: {页码: 形状名}}：先按约定名字，认不到再按几何。

    报头角色互斥（F36）：一个形状在某一页只能属于一条报头轨道。先按约定名
    登记，再按几何兜底；几何兜底里先认页码（``12 / 24`` 这种写法最确定），
    已被占用的形状不再进眉标 / 标题 / 短横线，也不会出现「页码同时进眉标与
    页码轨」这种同一形状跨两条轨道的情况。
    """
    found = {"t_title": {}, "k_chapter": {}, "p_page": {}, "rule": {}}
    width, height = SLIDE_AREA
    for i, slide in enumerate(prs.slides, 1):
        shapes = list(slide.shapes)
        measured, boxes = [], {}
        for sh in shapes:
            b = box(sh)
            if b is None:
                _missing_geometry(sh)
                continue
            measured.append((sh, b))
            boxes[id(sh._element)] = b
        bgs = {id(sh._element) for sh in shapes if is_full_bleed(sh)}
        texts = [(sh, b) for sh, b in measured if text_of(sh)]
        claims = {}

        def claim(slug, sh):
            """把形状登记给 slug；已被别的 slug 占用则放弃（角色互斥）。"""
            if sh is None:
                return None
            key = id(sh._element)
            owner = claims.get(key)
            if owner is not None and owner != slug:
                return None
            claims[key] = slug
            return sh

        named = {}
        for sh, _ in measured:
            slug = slug_of(sh.name)
            if slug and slug not in named:
                claimed = claim(slug, sh)
                if claimed is not None:
                    named[slug] = claimed

        title = named.get("t_title")
        if title is None:
            cands = [sh for sh, b in texts
                     if id(sh._element) not in claims
                     and not PAGE_NUM_RE.match(text_of(sh))
                     and b[1] < TITLE_TOP and font_max(sh) >= 18]
            if cands:
                title = claim("t_title", max(
                    cands, key=lambda s: (font_max(s), -boxes[id(s._element)][1])))

        pnum = named.get("p_page")
        if pnum is None:
            for sh, b in texts:
                if id(sh._element) in claims:
                    continue
                if not PAGE_NUM_RE.match(text_of(sh)):
                    continue
                in_header = b[1] < PAGE_NUM_TOP
                in_footer = b[1] > PAGE_NUM_BOTTOM * height
                if (in_header or in_footer) and b[0] > 0.75 * width:
                    pnum = claim("p_page", sh)
                    break

        kicker = named.get("k_chapter")
        if kicker is None and title is not None:
            title_top = boxes[id(title._element)][1]
            above = [(sh, b) for sh, b in texts
                     if id(sh._element) not in claims
                     and not PAGE_NUM_RE.match(text_of(sh))
                     and b[1] < KICKER_TOP and b[1] < title_top
                     and font_max(sh) < 14]
            if above:
                kicker = claim("k_chapter",
                               max(above, key=lambda item: item[1][1])[0])

        rule = named.get("rule")
        if rule is None:
            cands = []
            for sh, b in measured:
                if id(sh._element) in claims:
                    continue
                if id(sh._element) in bgs or sh.name.startswith("!"):
                    continue
                if b[3] > RULE_MAX_H or b[2] < RULE_MIN_W:
                    continue
                if 0.2 < b[1] < TITLE_TOP:
                    cands.append((sh, b))
            if cands:
                rule = claim("rule", max(
                    cands, key=lambda item: (item[1][2], -item[1][1]))[0])

        if title is not None:
            found["t_title"][i] = title.name
        if kicker is not None:
            found["k_chapter"][i] = kicker.name
        if pnum is not None:
            found["p_page"][i] = pnum.name
        if rule is not None:
            found["rule"][i] = rule.name
    return found


def hero_candidates(prs, page):
    slide = prs.slides[page - 1]
    shapes = list(slide.shapes)
    bgs = {id(sh._element) for sh in shapes if is_full_bleed(sh)}
    # 更上层的满版形状会挡住下面的块。被挡住的块不能当选主视觉：Morph
    # 期间移动中的形状会临时画在静态形状之上，交付后会闪一下再消失。
    last_bg = max((i for i, sh in enumerate(shapes)
                   if id(sh._element) in bgs), default=-1)
    texts = []
    for sh in shapes:
        if not text_of(sh):
            continue
        b = box(sh)
        if b is None:
            _missing_geometry(sh)
            continue
        texts.append((sh, b))
    tiers = {1: [], 2: []}
    for index, sh in enumerate(shapes):
        if index < last_bg:
            continue
        if id(sh._element) in bgs or is_line(sh) or text_of(sh):
            continue
        # 原生图表(3)/原生表格(19)/组合形状(6) 与 p:graphicFrame/p:grpSp 不能跨页
        # 与普通 p:sp 形状做 Morph 插值，必须从主视觉块候选中排除（见 pitfalls.md）。
        if sh.shape_type in (3, 6, 19) or sh._element.tag.endswith(("}graphicFrame", "}grpSp")):
            continue
        b = box(sh)
        if b is None:
            _missing_geometry(sh)
            continue
        if b[2] * b[3] < MIN_BLOCK_AREA or b[3] < MIN_BLOCK_H:
            continue
        covered = sum(overlap(b, tb) for _, tb in texts)
        tier = 1 if covered / max(area(b), 1e-6) <= TEXT_OVERLAP_MAX else 2
        distance = ((b[0] + b[2] / 2 - SLIDE_AREA[0] / 2) ** 2
                    + (b[1] + b[3] / 2 - SLIDE_AREA[1] / 2) ** 2) ** 0.5
        tiers[tier].append((area(b), -distance, sh.name, b))
    for tier in (1, 2):
        if tiers[tier]:
            tiers[tier].sort(reverse=True)
            # 若存在 >= 3 个等面积并列卡片（如三栏 SVG/网格卡片），不强选居中那张作为 !!hero，
            # 避免中间栏在 t=0 抢先入场破坏从左到右阅读顺序。
            top_area = tiers[tier][0][0]
            eq_peers = [
                cand for cand in tiers[tier]
                if abs(cand[0] - top_area) / max(top_area, 1e-6) <= 0.08
                and str(cand[2]).startswith("r_card")
            ]
            if len(eq_peers) >= 3:
                continue
            return tiers[tier][0], tier
    return None, None


# ---------- 进度轨 ----------

def add_rail(prs, color):
    """补进度轨；已有 !!rail 的页跳过。返回是否改动。

    单页（或空）deck 没有跨页进度可言，直接返回，避免留下无法入画的
    !!rail / !rail_track。
    """
    total = len(prs.slides)
    if total < 2:
        return False
    changed = False
    track_color = blend(color, 0.8)
    for i, slide in enumerate(prs.slides, 1):
        names = {sh.name for sh in slide.shapes}
        if "!!rail" in names:
            continue
        height = 0.25 + (SLIDE_AREA[1] - 0.25) * (i - 1) / max(total - 1, 1)
        for name, h, weight, col in (("!rail_track", SLIDE_AREA[1], 1.0, track_color),
                                     ("!!rail", height, 2.5, color)):
            line = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(0.02), Inches(0),
                                              Inches(0.02), Inches(h))
            line.line.color.rgb = col
            line.line.width = Pt(weight)
            line.name = name
        changed = True
    return changed


def preflight(plan, prs):
    """生成阶段的计划自检：不需要改名/写切换就能判的那几条。"""
    total = len(prs.slides)
    problems = []
    photo = photo_pages(prs)

    for track in plan["tracks"]:
        pages = sorted(int(k) for k in track["members"])
        gaps = [(a, b) for a, b in zip(pages, pages[1:]) if b - a > 1]
        if gaps:
            problems.append(f"{track['name']} 断档 {gaps}")
        out = [p for p in pages if not 1 <= p <= total]
        if out:
            problems.append(f"{track['name']} 超范围 {out}")

    per_page = {}
    for track in plan["tracks"]:
        if not track["name"].startswith("!!hero"):
            continue
        for key in track["members"]:
            per_page.setdefault(int(key), []).append(track["name"])
    dup = {p: n for p, n in per_page.items() if len(n) > 1}
    if dup:
        problems.append(f"同一页多条主块轨道 {dup}")
    on_photo = sorted(p for p in per_page if p in photo)
    if on_photo:
        problems.append(f"整幅照片页上有主块 {on_photo}")

    # 同一页的同一个形状只能进一条轨道（F36 的兜底检查）：报头角色必须互斥，
    # 不能出现「页码同时进眉标与页码轨」这类静默重复。
    owners = {}
    for track in plan["tracks"]:
        for key, member in (track.get("members") or {}).items():
            slot = (str(int(key)), str(member))
            previous = owners.get(slot)
            if previous is not None and previous != track["name"]:
                problems.append(
                    f"p{slot[0]} 的形状 {slot[1]} 同时进了 {previous} 与 "
                    f"{track['name']} 两条轨道")
            else:
                owners[slot] = track["name"]

    rail = next((t for t in plan["tracks"] if t["name"] == "!!rail"), None)
    if rail:
        heights = []
        for key in sorted(rail["members"], key=int):
            for sh in prs.slides[int(key) - 1].shapes:
                if sh.name == "!!rail" and sh.height is not None:
                    heights.append(sh.height / EMU)
                    break
        if len(heights) != len(rail["members"]):
            problems.append("!!rail 并非每页都有")
        elif any(b < a - 1e-6 for a, b in zip(heights, heights[1:])):
            problems.append("!!rail 高度不是随页递增")
        elif len({round(h, 3) for h in heights}) < min(3, len(heights)):
            problems.append(f"!!rail 高度档位不足（{len(heights)} 页至少需要 "
                            f"{min(3, len(heights))} 档）")

    print("[plan] 自检：" + ("PASS" if not problems else "FAIL"))
    for item in problems:
        print(f"  [fail] {item}")
    return problems


# ---------- 计划 ----------

def _remove_quietly(path):
    """清理本轮生成的临时文件；删不掉不影响已完成的提交结果。"""
    try:
        os.remove(path)
    except OSError:
        pass


def main(argv: list[str] | None = None) -> int:
    """CLI 入口：argparse 用法错误仍由 argparse 以退出码 2 结束；

    参数解析之后的业务处理全部由 :func:`_run` 承担，运行异常在这里转成
    ``[fail]`` + 退出码 1，不把 traceback 抛给命令行用户（契约 §0.2/§5）。
    """
    ap = argparse.ArgumentParser(description="生成三条平滑线索的 morph.json")
    ap.add_argument("--deck", required=True)
    ap.add_argument("--spec", help="anim_spec.json，用来取链起点入场的延迟")
    ap.add_argument("--out", required=True)
    ap.add_argument("--duration", type=float, default=0.75)
    ap.add_argument("--no-rail", action="store_true", help="不加进度轨，也不生成 !!rail 轨道")
    ap.add_argument("--no-hero", action="store_true", help="不生成主块链")
    ap.add_argument("--rail-color", help="进度条颜色 #RRGGBB，默认取稿子短横线的主色")
    ap.add_argument("--min-block-area", type=float, default=MIN_BLOCK_AREA)
    ap.add_argument("--min-block-h", type=float, default=MIN_BLOCK_H)
    ap.add_argument("--no-auto-audit", action="store_true")
    args = ap.parse_args(argv)
    try:
        return _run(args)
    except Exception as exc:  # noqa: BLE001 - CLI 错误边界：转 [fail]，不留 traceback
        print(f"[fail] {type(exc).__name__}: {exc}")
        return 1


def _run(args) -> int:
    global SLIDE_AREA, MIN_BLOCK_AREA, MIN_BLOCK_H
    MIN_BLOCK_AREA = args.min_block_area
    MIN_BLOCK_H = args.min_block_h
    WARNINGS.clear()

    deck = os.path.abspath(args.deck)
    out = os.path.abspath(args.out)
    spec_path = os.path.abspath(args.spec) if args.spec else None
    rejected = out + ".rejected.json"

    # F35：路径身份检查必须排在最前面——旧实现先 prs.save(deck)、再用 JSON
    # 覆盖同名的 --out，等于把原稿写成 JSON。契约 §2.2 要求一次检查全部路径对，
    # 且发生在读 deck 与任何落盘（含 makedirs）之前。
    pairs = [(deck, out), (deck, rejected), (out, rejected)]
    if spec_path is not None:
        pairs += [(deck, spec_path), (out, spec_path), (spec_path, rejected)]
    try:
        safeio.require_distinct(pairs, context="morph_plan")
    except safeio.SafeIOError as exc:
        print(f"[fail] {exc}")
        return 1

    if not os.path.isfile(deck):
        print(f"[fail] deck 不存在：{deck}")
        return 1
    # 显式传入的 --spec 缺失按 FAIL 处理，不能当成「没传」（契约 §5.5）
    if spec_path is not None and not os.path.isfile(spec_path):
        print(f"[fail] --spec 文件不存在：{spec_path}")
        return 1

    try:
        prs = Presentation(deck)
    except Exception as exc:  # python-pptx 读取边界：转成 [fail]，不留 traceback
        print(f"[fail] 读不了 deck：{type(exc).__name__}: {exc}")
        return 1
    SLIDE_AREA = (prs.slide_width / EMU, prs.slide_height / EMU)
    total = len(prs.slides)

    if total < 2:
        # 单页（或空）deck 没有跨页可变形：不补进度轨、不保存 deck、不改任何形状。
        # 但仍写一份显式的 no-op 计划——调用方（com_chain）要求 --out 文件存在，
        # morph_apply 也会据此明确地按 no-op 成功返回。
        spec_rel = None if spec_path is None else rel_path(spec_path)
        plan = {
            "deck": rel_path(deck),
            "duration": args.duration,
            "slides": [],
            "tracks": [],
            "exclude": [],
            "remove_entrances": True,
            "add_entrances": [],
            "static_shapes": [],
            "spec": spec_rel,
            "backup": os.path.splitext(rel_path(deck))[0] + ".pre-morph.pptx",
            "noop": True,
            "warnings": list(WARNINGS),
        }
        try:
            safeio.atomic_write_json(out, plan, backup_suffix=".pre-plan")
        except safeio.SafeIOError as exc:
            print(f"[fail] 写计划失败：{exc}")
            return 1
        print("[skip] 单页 deck：跳过 Morph 与进度轨")
        print(f"[ok] {out}")
        return 0

    header = detect_header(prs)
    colors = []
    for page, name in header["rule"].items():
        for sh in prs.slides[page - 1].shapes:
            if sh.name == name:
                c = rule_color(sh)
                if c:
                    colors.append(c)
    if args.rail_color:
        try:
            rail_color = RGBColor.from_string(args.rail_color.lstrip("#"))
        except (AttributeError, TypeError, ValueError) as exc:
            print(f"[fail] --rail-color 不是合法的 #RRGGBB：{args.rail_color}（{exc}）")
            return 1
    elif colors:
        rail_color = max(set(colors), key=colors.count)
        rail_color = RGBColor(*rail_color)
    else:
        rail_color = RGBColor(*FALLBACK_COLOR)

    # 报头：每类按连续页拆段，不足 2 页的段不建轨
    tracks = []
    missing_report = []
    for slug, members in header.items():
        if not members:
            missing_report.append(f"{slug}: 全篇未识别")
            continue
        segs = runs(members)
        if not segs:
            missing_report.append(f"{slug}: 连续页不足 2（{sorted(members)}）")
            continue
        for idx, seg in enumerate(segs, 1):
            name = "!!" + slug if idx == 1 else f"!!{slug}{idx}"
            tracks.append({"name": name, "members": {str(p): members[p] for p in seg}})
        skipped = [p for p in range(1, total + 1) if p not in members]
        if skipped:
            missing_report.append(f"{slug}: 跳过没有该元素的页 {skipped}")

    # 进度轨：只改内存里的 prs，自检通过后才存盘
    rail_added = False
    if not args.no_rail:
        rail_added = bool(add_rail(prs, rail_color))
        tracks.append({"name": "!!rail", "members": {str(p): "!!rail" for p in range(1, total + 1)},
                       "convert_pictures": False})

    # 主块
    segments = []
    if not args.no_hero:
        photo = photo_pages(prs)
        current = []
        for page in range(1, total + 1):
            pick, tier = (None, None) if page in photo else hero_candidates(prs, page)
            if pick is None:
                if current:
                    segments.append(current)
                current = []
                continue
            current.append((page, pick[2], tier))
        if current:
            segments.append(current)
        segments = [s for s in segments if len(s) >= 2]
        for idx, seg in enumerate(segments, 1):
            name = "!!hero" if idx == 1 else f"!!hero{idx}"
            tracks.append({"name": name, "members": {str(p): n for p, n, _ in seg}})
            empties = [p for p, _, t in seg if t == 2]
            span = f"{seg[0][0]}–{seg[-1][0]}"
            note = f"（{len(seg)} 页" + (f"，第 {empties} 页是空容器" if empties else "") + "）"
            print(f"[ok] {name}: {span} {note}")

    # 链起点入场：轨道从第 2 页以后开始的，起点页必须有入场，否则会以终态突然出现
    adds = []
    spec = None
    if spec_path is not None:
        try:
            with open(spec_path, encoding="utf-8") as fh:
                spec = json.load(fh)
        except (OSError, ValueError) as exc:
            print(f"[fail] --spec 读取失败：{exc}")
            return 1
    for track in tracks:
        first = int(sorted(track["members"], key=int)[0])
        if first <= 1:
            continue
        entry = None
        if spec:
            for s in spec.get("slides", []):
                if int(s["slide"]) != first:
                    continue
                for e in s.get("effects", []):
                    if e["shape"] == track["members"][str(first)]:
                        entry = e
                        break
                if entry:
                    break
        # 链起点入场沿用该形状在 spec 里的效果；位移/旋转类换成同类但无位移的
        # 效果，避免 Morph 页又把大面积元素从边角甩进来。
        # v2 spec 带 family：rise→Wipe(从下)，rotate→Zoom；v1 条目仍降级 Fade。
        motion_ids = {2, 30, 31, 34}
        family = (entry or {}).get("family")
        if entry and family == "rise":
            effect_id = 22
            duration = int(entry.get("durationMs", 300))
            direction = 1
        elif entry and family == "rotate":
            effect_id = 23
            duration = int(entry.get("durationMs", 300))
            direction = None
        elif entry and entry.get("effect") != "RiseSmall" and int(entry.get("effectId", 10)) not in motion_ids:
            effect_id = int(entry.get("effectId", 10))
            duration = int(entry.get("durationMs", 300))
            direction = entry.get("direction")
        else:
            effect_id, duration, direction = 10, 300, None
        adds.append({"slide": first, "shape": track["name"],
                     "effectId": effect_id, "durationMs": duration,
                     "delayMs": int(entry.get("delayMs", 0)) if entry else 0,
                     "direction": direction})

    spec_rel = None if spec_path is None else rel_path(spec_path)

    plan = {
        "deck": rel_path(deck),
        "duration": args.duration,
        "slides": list(range(2, total + 1)),
        "tracks": tracks,
        "exclude": [],
        "remove_entrances": True,
        "add_entrances": adds,
        "static_shapes": [] if args.no_rail else ["!rail_track"],
        "spec": spec_rel,
        "backup": os.path.splitext(rel_path(deck))[0] + ".pre-morph.pptx",
        "warnings": [],
    }
    print(f"[plan] {len(tracks)} 条轨道 / {sum(len(t['members']) for t in tracks)} 个成员")
    for line in missing_report:
        _warn(f"报头 —— {line}")
    for track in tracks:
        print(f"  {track['name']:12s} {len(track['members']):2d} 页  "
              f"{min(int(k) for k in track['members'])}–{max(int(k) for k in track['members'])}")

    # 自检必须在写计划、存 deck 之前：失败时不能留下半成品
    if not args.no_auto_audit:
        problems = preflight(plan, prs)
        if problems:
            plan["warnings"] = list(WARNINGS)
            try:
                safeio.atomic_write_json(rejected, plan)
            except safeio.SafeIOError as exc:
                print(f"[fail] 写排查稿失败：{exc}")
                return 1
            print(f"[plan] 自检未通过：未修改 deck、未写正式计划；排查稿 {rejected}")
            return 1
    plan["warnings"] = list(WARNINGS)

    if rail_added:
        # prs.save 先落到同目录暂存文件，读回字节后交给 commit_files：
        # deck 与计划同组提交（契约 §3.2），失败时不会留下「deck 已换、计划还是旧的」。
        stage = deck + ".stage.pptx"
        try:
            prs.save(stage)
            with open(stage, "rb") as fh:
                deck_bytes = fh.read()
        except OSError as exc:
            print(f"[fail] deck 写回失败：{exc}")
            return 1
        except Exception as exc:  # python-pptx 打包边界：转成 [fail]，不留 traceback
            print(f"[fail] deck 写回失败：{type(exc).__name__}: {exc}")
            return 1
        finally:
            _remove_quietly(stage)
        try:
            safeio.commit_files({deck: deck_bytes, out: plan},
                                backup_suffix=".pre-plan")
        except safeio.SafeIOError as exc:
            print(f"[fail] deck 与计划成组提交失败：{exc}")
            return 1
        print(f"[ok] 已补进度轨（备份 {os.path.basename(deck)}.pre-plan）")
    else:
        try:
            safeio.atomic_write_json(out, plan, backup_suffix=".pre-plan")
        except safeio.SafeIOError as exc:
            print(f"[fail] 写计划失败：{exc}")
            return 1

    print(f"[ok] {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
