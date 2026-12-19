#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""template_index.py —— 模板解析、缩略图渲染与持久化页级/槽位打标索引器。

对全局库（或任意单套模板目录）中的 ``template.pptx`` 执行一次解析，产出：
- ``theme.json``：经 ``template_probe.derive`` 提取并自动通过 WCAG 对比度与本机中文字体校验的 v2 主题；
- ``thumbs/slide-NN.png`` 与 ``contact.jpg``：全页缩略图及带标注的总览联系表；
- ``template_index.json``：每页类型（15 种原型）、是否附属页（图标库/说明页/致谢页/整页位图）、
  可替换文本槽位（含 ``shapePath`` 唯一索引、成对 ``item_i_head``/``item_i_body`` 识别与容量估算）
  及图片槽位（严格区分 ``photo_slot`` 内容照片槽与 ``decor_art`` 抽象装饰图）。

每个模板只需索引一次；主智能体审阅 ``contact.jpg`` 后，可通过本脚本的
``--set-slide`` / ``--mark-reviewed`` 持久化人工视觉复核结果；再次运行 ``index`` 时
默认保留已复核的页级修正（除非传入 ``--force``）。
"""
from __future__ import annotations

import argparse
import io
import json
import math
import os
import re
import sys
import time
from typing import Any

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        _stream.reconfigure(encoding="utf-8", errors="replace")

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

import render_qa  # noqa: E402
import safeio  # noqa: E402
import template_probe  # noqa: E402
import theme_lint  # noqa: E402
from template_providers.base import (  # noqa: E402
    MIN_EDITABLE_SLIDE_RATIO,
    MIN_TEMPLATE_SLIDES,
    NonEditableTemplateError,
    assert_editable_pptx,
    file_sha256,
    load_ui_font,
)

PT_EMU = 12700.0

# 附属页（图标素材库、使用说明、字体/色板参考、版权页等）关键词
_AUX_RE = re.compile(
    r"(instructions?\s+for\s+(?:use|premium)|editable\s+(?:icons?|graphics?)|free\s+icons?|icon\s+pack|"
    r"^\s*credits\b|this\s+presentation\s+template\s+is\s+free|resources?\s+page|"
    r"fonts?\s*(&|and)\s*colors?|accent\s+colors?|font\s+used|color\s+palette|"
    r"background\s*\+\s*text\s+colors?|abcdefghijklmnopqrstuvwxyz|"
    r"slidescarnival|slidesgo|presentation\s+template\s+by|"
    r"24slides\.com|try\s+us\s+out\s+for\s+just|our\s+designers\s+can\s+transform|"
    r"ready\s+to\s+boost\s+the\s+impact|empowering\s+talent\s+in\s+emerging\s+markets|"
    r"our\s+presentations\s+are\s+trusted\s+by|"
    r"alternative\s+resources?|premium\s+resources?|illustrations?\s+library|"
    r"storyset|flaticon|freepik|as\s+a\s+premium\s+user|"
    r"you\s+are\s+(?:not\s+)?allowed\s+to|infographic\s+elements|"
    r"delete\s+or\s+hide\s+this\s+page|design\s+elements\s*/\s*icons|"
    r"(?<!更多)使用说明(?!.*(?:请参阅|模板末尾|使用手册))|图标库|素材库|字体说明|版权声明|"
    r"更多精品\s*PPT\s*资源|ypppt\.com/moban|—\s*使用字体\s*—|字体名称[\s\S]{0,60}下载地址)",
    re.I | re.M,
)
_ICON_SHEET_HINT_RE = re.compile(
    r"(icons?|resources?|illustrations?|elements?|stickers?|avatars?|vectors?|assets?|"
    r"图标库|素材库|图标集|矢量图标|常用图标|可编辑图标)",
    re.I,
)
_CLOSING_RE = re.compile(
    r"(thank\s*you|thanks|q\s*&\s*a|questions\??|contact\s+us|get\s+in\s+touch|"
    r"谢谢|感谢聆听|感谢观看|敬请指正|欢迎提问|联系我们)",
    re.I,
)
_AGENDA_RE = re.compile(
    r"(agenda|table\s+of\s+contents|outline|目录|议程|提纲|汇报内容)",
    re.I,
)
_STEPS_RE = re.compile(r"(\bstep\s*1\b.*\bstep\s*2\b|implementation\s+plan|阶段\s*1|步骤\s*1)", re.I | re.S)
_TIMELINE_RE = re.compile(
    r"(timeline|roadmap|milestone|history|chronolog|时间线|路线图|里程碑|发展历程|\b20\d{2}\b)",
    re.I,
)
_QUOTE_RE = re.compile(r"([“\"「『].{8,}[”\"」』]|closing\s+statement\s+or\s+quote|\bquote\b|名言|引言)", re.I | re.S)
_COMPARE_RE = re.compile(r"(\bvs\.?\b|versus|compare|comparison|pros\s*(&|and)\s*cons|对比|比较)", re.I)
_KPI_NUM_RE = re.compile(r"^\s*[\+\-±~约]?\s*[$¥€£]?\d+(?:[.,]\d+)?\s*(?:[%‰万亿KMBkx×倍+]|USD|RMB)?\s*$", re.I)
_PAGE_NUM_RE = re.compile(r"^\s*(?:第?\s*\d{1,3}(?:\s*/\s*\d{1,3})?\s*页?|P\.?\s*\d{1,3})\s*$", re.I)
_SECTION_NUM_RE = re.compile(r"^\s*(?:0?\d|part\s*\d+|section\s*\d+|chapter\s*\d+|第[一二三四五六七八九十\d]+[章节部分])\s*$", re.I)


# ---------------------------------------------------------------- 形状与 GroupShape 递归解析

def _shape_box_pt(shape) -> tuple[float, float, float, float]:
    try:
        l, t, w, h = shape.left, shape.top, shape.width, shape.height
        if None in (l, t, w, h):
            return (0.0, 0.0, 0.0, 0.0)
        return (l / PT_EMU, t / PT_EMU, w / PT_EMU, h / PT_EMU)
    except Exception:
        return (0.0, 0.0, 0.0, 0.0)


def _group_transform(group_shape) -> tuple[float, float, float, float, float, float]:
    """返回 GroupShape 的 (gx, gy, ch_x, ch_y, sx, sy)（pt），用于把子形状映射到画布绝对坐标。"""
    gx, gy, gw, gh = _shape_box_pt(group_shape)
    grp_sp_pr = group_shape._element.find(qn("p:grpSpPr"))
    if grp_sp_pr is None:
        return (gx, gy, 0.0, 0.0, 1.0, 1.0)
    xfrm = grp_sp_pr.find(qn("a:xfrm"))
    if xfrm is None:
        return (gx, gy, 0.0, 0.0, 1.0, 1.0)
    ch_off = xfrm.find(qn("a:chOff"))
    ch_ext = xfrm.find(qn("a:chExt"))
    ch_x = int(ch_off.get("x", "0")) / PT_EMU if ch_off is not None else 0.0
    ch_y = int(ch_off.get("y", "0")) / PT_EMU if ch_off is not None else 0.0
    ch_w = int(ch_ext.get("cx", "0")) / PT_EMU if ch_ext is not None else gw
    ch_h = int(ch_ext.get("cy", "0")) / PT_EMU if ch_ext is not None else gh
    sx = (gw / ch_w) if ch_w > 0.1 else 1.0
    sy = (gh / ch_h) if ch_h > 0.1 else 1.0
    return (gx, gy, ch_x, ch_y, sx, sy)


def iter_shapes_recursive(shapes, prefix: tuple[int, ...] = (), transform=None):
    """递归遍历顶层与 GroupShape 内的全部叶子形状，产出 ``(path_tuple, shape, abs_box_pt)``。"""
    for idx, sh in enumerate(shapes):
        path = prefix + (idx,)
        bx, by, bw, bh = _shape_box_pt(sh)
        if transform is not None:
            gx, gy, ch_x, ch_y, sx, sy = transform
            abs_box = (gx + (bx - ch_x) * sx, gy + (by - ch_y) * sy, bw * sx, bh * sy)
        else:
            abs_box = (bx, by, bw, bh)

        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            try:
                gx, gy, ch_x, ch_y, sx, sy = _group_transform(sh)
                if transform is not None:
                    pgx, pgy, pch_x, pch_y, psx, psy = transform
                    gx = pgx + (gx - pch_x) * psx
                    gy = pgy + (gy - pch_y) * psy
                    sx *= psx
                    sy *= psy
                yield from iter_shapes_recursive(sh.shapes, path, (gx, gy, ch_x, ch_y, sx, sy))
                continue
            except Exception:
                pass
        yield path, sh, abs_box


def _max_font_pt(shape) -> float:
    """估算文本框内的主字号（pt），取所有 run/段落中最大有效字号。"""
    if not shape.has_text_frame:
        return 0.0
    best = 0.0
    for para in shape.text_frame.paragraphs:
        if para.font and para.font.size:
            best = max(best, para.font.size.pt)
        for run in para.runs:
            if run.font and run.font.size:
                best = max(best, run.font.size.pt)
    if best > 0:
        return round(best, 1)
    el = shape._element
    for rpr in el.iter(qn("a:rPr")):
        sz = rpr.get("sz")
        if sz and sz.isdigit():
            best = max(best, int(sz) / 100.0)
    if best > 0:
        return round(best, 1)
    if getattr(shape, "is_placeholder", False):
        try:
            ptype = int(shape.placeholder_format.type)
            if ptype in (1, 3):
                return 34.0
            if ptype == 4:
                return 18.0
        except Exception:
            pass
    return 14.0


def _placeholder_type_id(shape) -> int | None:
    if not getattr(shape, "is_placeholder", False):
        return None
    try:
        return int(shape.placeholder_format.type)
    except Exception:
        return None


def _shape_has_blip(shape) -> tuple[bool, str | None]:
    """判断形状是否为图片、图片填充形状或空图片占位符（PICTURE=18），返回 (是否含图槽, rId)。"""
    el = shape._element
    if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
        blip = el.find(".//" + qn("a:blip"))
        if blip is not None:
            return True, blip.get(qn("r:embed"))
        return True, None
    sp_pr = el.find(qn("p:spPr"))
    if sp_pr is not None:
        bf = sp_pr.find(qn("a:blipFill"))
        if bf is not None:
            blip = bf.find(qn("a:blip"))
            return True, (blip.get(qn("r:embed")) if blip is not None else None)
    # 识别空图片占位符（如 ThePopp / 企业 .potx 中的 Picture Placeholder，无内嵌 blip）
    if _placeholder_type_id(shape) == 18:
        return True, None
    return False, None


def _classify_image_slot(
    slide,
    path: tuple[int, ...],
    shape,
    r_id: str | None,
    box: tuple[float, float, float, float],
    W: float,
    H: float,
    text_boxes: list[tuple[float, float, float, float]],
) -> dict[str, Any]:
    """区分 ``photo_slot``（内容照片槽）与 ``decor_art``（抽象底纹/装饰插画/小图标）。"""
    x, y, w, h = box
    slide_area = max(1.0, W * H)
    area_ratio = (w * h) / slide_area
    aspect = round(w / max(1.0, h), 3)

    ext = ""
    has_alpha = False
    is_low_variance = False
    px_w, px_h = 0, 0
    if r_id and r_id in slide.part.rels:
        try:
            rel = slide.part.rels[r_id]
            blob = rel.target_part.blob
            ext = os.path.splitext(str(rel.target_part.partname))[1].lower().lstrip(".")
            if ext in ("svg", "emf", "wmf"):
                is_low_variance = True
                has_alpha = True
            else:
                with Image.open(io.BytesIO(blob)) as im:
                    px_w, px_h = im.size
                    if im.mode in ("RGBA", "LA") or "transparency" in im.info:
                        alpha = im.convert("RGBA").getchannel("A")
                        extrema = alpha.getextrema()
                        if extrema and extrema[0] < 240:
                            has_alpha = True
                    rgb_im = im.convert("RGBA").convert("RGB") if im.mode == "P" else im.convert("RGB")
                    small = rgb_im.resize((24, 24))
                    pixels = small.get_flattened_data() if hasattr(small, "get_flattened_data") else small.getdata()
                    uniq = len(set(pixels))
                    if uniq < 24:
                        is_low_variance = True
        except Exception:
            pass

    text_overlap_cnt = 0
    for tx, ty, tw, th in text_boxes:
        ix = max(0.0, min(x + w, tx + tw) - max(x, tx))
        iy = max(0.0, min(y + h, ty + th) - max(y, ty))
        if (ix * iy) > 0.35 * max(1.0, tw * th):
            text_overlap_cnt += 1

    kind = "photo_slot"
    reason = "picture placeholder" if (_placeholder_type_id(shape) == 18 and r_id is None) else "medium/large opaque visual"
    if area_ratio < 0.025 or min(w, h) < 42.0:
        kind = "decor_art"
        reason = "small icon/logo"
    elif aspect > 5.5 or aspect < 0.18:
        kind = "decor_art"
        reason = "thin strip/border"
    elif ext in ("svg", "emf", "wmf") or is_low_variance:
        kind = "decor_art"
        reason = "flat vector/abstract graphic"
    elif has_alpha and area_ratio < 0.25:
        kind = "decor_art"
        reason = "transparent graphic/sticker"
    elif area_ratio >= 0.85 and text_overlap_cnt >= 2 and (is_low_variance or ext == "png"):
        kind = "decor_art"
        reason = "full-slide abstract backdrop"

    return {
        "shape": shape.name or "",
        "shapePath": list(path),
        "kind": kind,
        "reason": reason,
        "xPt": round(x, 1),
        "yPt": round(y, 1),
        "wPt": round(w, 1),
        "hPt": round(h, 1),
        "areaRatio": round(area_ratio, 4),
        "aspect": aspect,
        "ext": ext,
        "pixelSize": [px_w, px_h] if px_w else None,
    }


_VERTICAL_TEXT_MODES = frozenset({
    "eaVert", "vert", "vert270", "mongolianVert", "wordArtVert", "wordArtVertRtl",
})


def _is_vertical_text(shape) -> bool:
    """判断文本框是否为竖排文字（常见于国风/古风中文模板的 eaVert / vert）。"""
    try:
        el = shape._element
        for bp in el.iter(qn("a:bodyPr")):
            if bp.get("vert") in _VERTICAL_TEXT_MODES:
                return True
    except Exception:
        pass
    return False


def _estimate_capacity(w_pt: float, h_pt: float, font_pt: float, *, vertical: bool = False) -> int:
    f = max(8.0, float(font_pt or 14.0))
    line_span = h_pt if vertical else w_pt
    stack_span = w_pt if vertical else h_pt
    usable_line = max(20.0, line_span - 12.0)
    usable_stack = max(f, stack_span - 8.0)
    chars_per_line = max(1, int(usable_line / (f * 1.05)))
    lines = max(1, int(usable_stack / (f * 1.32)))
    return max(6, chars_per_line * lines)


def _pair_head_body_items(text_slots: list[dict[str, Any]], W: float, H: float) -> None:
    """将同列上下成对出现的 item 文本框识别为 ``item_i_head`` 与 ``item_i_body``。

    典型场景：4 列步骤/议程/要点（上排短小标题 ``Step 1`` + 下排较长说明），配对后
    ``template_bind.py`` 可将 ``{h, t}`` 结构精准分填至双层文本框，还原设计师原貌。
    """
    items = [s for s in text_slots if s["role"].startswith("item_")]
    if len(items) < 4 or len(items) % 2 != 0:
        return

    # 寻找同列（x 坐标相近）且垂直紧邻的一对一配对
    used: set[int] = set()
    pairs: list[tuple[dict[str, Any], dict[str, Any]]] = []
    # 按 y 从上到下、x 从左到右尝试给每个上方槽位找最近的正下方搭档
    by_yx = sorted(range(len(items)), key=lambda i: (items[i]["yPt"], items[i]["xPt"]))
    x_tol = max(32.0, W * 0.06)
    y_gap_max = H * 0.16

    for i in by_yx:
        if i in used:
            continue
        top = items[i]
        top_bottom = top["yPt"] + top["hPt"]
        best_j = None
        best_dist = 1e9
        for j in by_yx:
            if j == i or j in used:
                continue
            bot = items[j]
            if bot["yPt"] <= top["yPt"] + 2.0:
                continue
            # 检查 x 对齐（左边缘或中心对齐）
            top_cx = top["xPt"] + top["wPt"] * 0.5
            bot_cx = bot["xPt"] + bot["wPt"] * 0.5
            if abs(top["xPt"] - bot["xPt"]) > x_tol and abs(top_cx - bot_cx) > x_tol:
                continue
            vgap = bot["yPt"] - top_bottom
            if vgap < -top["hPt"] * 0.45 or vgap > y_gap_max:
                continue
            # 上方应是较短标题（字符数不大于下方，或字号不小于下方）
            if len(top.get("sampleText") or "") > max(28, len(bot.get("sampleText") or "") * 1.4):
                continue
            dist = abs(vgap) + abs(top["xPt"] - bot["xPt"]) * 0.5
            if dist < best_dist:
                best_dist = dist
                best_j = j
        if best_j is not None:
            used.add(i)
            used.add(best_j)
            pairs.append((top, items[best_j]))

    # 至少形成 2 对且覆盖了全部 item 槽才启用成对模式，避免误伤不规则页面
    if len(pairs) >= 2 and len(used) == len(items):
        pairs.sort(key=lambda pair: (round(pair[0]["yPt"] / 36.0), pair[0]["xPt"]))
        for idx, (head_slot, body_slot) in enumerate(pairs):
            head_slot["role"] = f"item_{idx}_head"
            body_slot["role"] = f"item_{idx}_body"


def _analyze_slide(slide, slide_no: int, total_slides: int, W: float, H: float) -> dict[str, Any]:
    text_items: list[dict[str, Any]] = []
    text_boxes: list[tuple[float, float, float, float]] = []
    img_candidates: list[tuple[tuple[int, ...], Any, str | None, tuple[float, float, float, float]]] = []
    small_shape_count = 0
    total_shapes = 0

    for path, sh, box in iter_shapes_recursive(slide.shapes):
        total_shapes += 1
        x, y, w, h = box
        area_ratio = (w * h) / max(1.0, W * H)

        has_img, r_id = _shape_has_blip(sh)
        if has_img:
            img_candidates.append((path, sh, r_id, box))

        if sh.has_text_frame:
            txt = " ".join(sh.text_frame.text.split()).strip()
            ptype = _placeholder_type_id(sh)
            is_text_ph = bool(getattr(sh, "is_placeholder", False)) and ptype in (1, 2, 3, 4, 7)
            if txt or (is_text_ph and not has_img):
                fpt = _max_font_pt(sh)
                is_vert = _is_vertical_text(sh)
                text_boxes.append(box)
                text_items.append({
                    "shape": sh.name or "",
                    "shapePath": list(path),
                    "text": txt or "(placeholder)",
                    "isEmptyPlaceholder": (not bool(txt)),
                    "xPt": round(x, 1),
                    "yPt": round(y, 1),
                    "wPt": round(w, 1),
                    "hPt": round(h, 1),
                    "fontPt": fpt,
                    "maxChars": _estimate_capacity(w, h, fpt, vertical=is_vert),
                    "isVertical": is_vert,
                    "areaRatio": round(area_ratio, 4),
                    "isPlaceholder": bool(getattr(sh, "is_placeholder", False)),
                    "placeholderType": ptype,
                })
                continue
        elif getattr(sh, "has_table", False):
            tbl_txt = " ".join(
                cell.text.strip()
                for row in sh.table.rows
                for cell in row.cells
                if cell.text and cell.text.strip()
            ).strip()
            if tbl_txt:
                text_boxes.append(box)
                text_items.append({
                    "shape": sh.name or "",
                    "shapePath": list(path),
                    "text": tbl_txt[:200],
                    "isTable": True,
                    "xPt": round(x, 1),
                    "yPt": round(y, 1),
                    "wPt": round(w, 1),
                    "hPt": round(h, 1),
                    "fontPt": 12.0,
                    "maxChars": max(20, len(tbl_txt)),
                    "isVertical": False,
                    "areaRatio": round(area_ratio, 4),
                    "isPlaceholder": False,
                    "placeholderType": None,
                })
                continue

        if has_img:
            continue

        if area_ratio < 0.015 and w > 0 and h > 0:
            small_shape_count += 1

    image_slots = [
        _classify_image_slot(slide, path, sh, r_id, box, W, H, text_boxes)
        for path, sh, r_id, box in img_candidates
    ]
    photo_slots = [s for s in image_slots if s["kind"] == "photo_slot"]
    # 分离页码/页脚占位符后再做 _AUX_RE 匹配，避免页脚含 "SlidesCarnival"/"Slidesgo" 署名误杀整套模板
    aux_check_texts = [
        it["text"]
        for it in text_items
        if it.get("placeholderType") not in (13, 15, 16)
        and not (it["yPt"] > H * 0.88 and it["fontPt"] <= 11.0 and len(it["text"]) <= 80)
    ]
    all_text = "\n".join(aux_check_texts)

    # 1) 整页栅格图判定
    is_flattened_raster = (
        len(text_items) == 0
        and len(img_candidates) == 1
        and img_candidates[0][3][2] >= W * 0.88
        and img_candidates[0][3][3] >= H * 0.88
    )

    # 2) 附属页判定
    is_aux = False
    aux_reason = ""
    max_font_pt = max((it["fontPt"] for it in text_items), default=0.0)
    has_icon_hint = bool(_ICON_SHEET_HINT_RE.search(all_text))
    # 保护带清晰主标题的高密度矢量封面（如 Slidesgo 植物/科普矢量封面）与矢量信息图页不被误判成图标素材页
    is_rich_vector_cover = (
        slide_no == 1
        and len(text_items) >= 1
        and max_font_pt >= 18.0
        and not has_icon_hint
    )
    is_rich_vector_content = (
        slide_no > 1
        and len(text_items) >= 2
        and max_font_pt >= 20.0
        and not has_icon_hint
        and small_shape_count < 45
        and total_shapes < 75
    )

    if is_flattened_raster:
        is_aux = True
        aux_reason = "flattened raster slide (no editable text)"
    elif _AUX_RE.search(all_text):
        if slide_no > 1 or re.search(r"instructions?\s+for\s+(?:use|premium)|editable\s+icons", all_text, re.I):
            is_aux = True
            aux_reason = "auxiliary keywords"
    if not is_aux and not is_rich_vector_cover and not is_rich_vector_content:
        if small_shape_count >= 18 and len(text_items) <= 4:
            is_aux = True
            aux_reason = f"icon library ({small_shape_count} small shapes)"
        elif total_shapes >= 30 and len(text_items) <= 2:
            is_aux = True
            aux_reason = f"vector asset sheet ({total_shapes} shapes)"

    # 3) 文本槽位角色标注（原生页码 SLIDE_NUMBER=13 与页脚/日期 FOOTER=15/DATE=16 单独剥离，不污染正文槽）
    text_slots: list[dict[str, Any]] = []
    content_texts: list[dict[str, Any]] = []
    for it in text_items:
        ptype = it.get("placeholderType")
        if ptype == 13 or (_PAGE_NUM_RE.match(it["text"]) and (it["yPt"] > H * 0.80 or it["yPt"] < H * 0.14)):
            slot = dict(it)
            slot["role"] = "page_num"
            slot["sampleText"] = slot.pop("text")[:80]
            text_slots.append(slot)
        elif ptype in (15, 16):
            slot = dict(it)
            slot["role"] = "footer"
            slot["sampleText"] = slot.pop("text")[:80]
            text_slots.append(slot)
        else:
            content_texts.append(it)

    title_idx = None
    best_title_score = -1.0
    for i, it in enumerate(content_texts):
        if _KPI_NUM_RE.match(it["text"]) and len(it["text"]) <= 8:
            continue
        if _SECTION_NUM_RE.match(it["text"]) and len(content_texts) > 1:
            continue
        pos_bonus = 8.0 if it["yPt"] < H * 0.52 else 0.0
        sc = it["fontPt"] * 1.4 + pos_bonus - (len(it["text"]) * 0.03)
        if sc > best_title_score:
            best_title_score = sc
            title_idx = i

    num_count = 0
    item_idx = 0
    has_subtitle = False
    ordered = sorted(
        enumerate(content_texts),
        key=lambda p: (round(p[1]["yPt"] / 24.0), p[1]["xPt"]),
    )
    for orig_i, it in ordered:
        slot = dict(it)
        sample = slot.pop("text")
        slot["sampleText"] = sample[:80]
        if orig_i == title_idx:
            role = "title"
        elif _KPI_NUM_RE.match(sample) or _SECTION_NUM_RE.match(sample):
            role = f"number_{num_count}"
            num_count += 1
        elif (
            title_idx is not None
            and it["yPt"] < content_texts[title_idx]["yPt"]
            and it["fontPt"] <= content_texts[title_idx]["fontPt"] * 0.72
            and len(sample) <= 40
        ):
            role = "kicker"
        elif (
            not has_subtitle
            and title_idx is not None
            and it["yPt"] >= content_texts[title_idx]["yPt"]
            and (
                len(content_texts) <= 3
                or (
                    it["yPt"] <= content_texts[title_idx]["yPt"] + content_texts[title_idx]["hPt"] + H * 0.14
                    and it["wPt"] >= W * 0.28
                    and abs(it["xPt"] - content_texts[title_idx]["xPt"]) <= W * 0.12
                )
            )
            and len(sample) <= 120
        ):
            role = "subtitle"
            has_subtitle = True
        else:
            role = f"item_{item_idx}"
            item_idx += 1
        slot["role"] = role
        text_slots.append(slot)

    # 识别上下成对的 (item_i_head, item_i_body) 双层槽位
    _pair_head_body_items(text_slots, W, H)

    # 4) 推断页面原型 kind
    non_page = [s for s in text_slots if s["role"] not in ("page_num", "footer")]
    body_slots = [s for s in non_page if s["role"].startswith("item_")]
    paired_count = sum(1 for s in body_slots if s["role"].endswith("_head"))
    logical_item_count = paired_count if paired_count > 0 else len(body_slots)
    num_slots = [s for s in non_page if s["role"].startswith("number_")]

    if is_aux:
        kind = "auxiliary"
    elif slide_no == 1:
        kind = "cover"
    elif _CLOSING_RE.search(all_text) and len(non_page) <= 5 and slide_no >= max(2, total_slides - 4):
        kind = "closing"
    elif _STEPS_RE.search(all_text) and logical_item_count >= 3:
        kind = "steps"
    elif _AGENDA_RE.search(all_text) and len(non_page) >= 3:
        kind = "agenda"
    elif _QUOTE_RE.search(all_text) and len(non_page) <= 4:
        kind = "quote"
    elif len(non_page) <= 2 and not photo_slots:
        kind = "section"
    elif len(non_page) <= 3 and len(num_slots) == 1 and any(s["fontPt"] >= 38 for s in num_slots):
        kind = "bignumber"
    elif len(num_slots) >= 3:
        kind = "kpis"
    elif _TIMELINE_RE.search(all_text) and logical_item_count >= 3:
        kind = "timeline"
    elif _COMPARE_RE.search(all_text) and logical_item_count >= 2:
        kind = "compare"
    elif len(photo_slots) >= 1 and len(non_page) >= 2:
        kind = "split"
    elif logical_item_count >= 4:
        xs = sorted(s["xPt"] for s in body_slots)
        spread_x = xs[-1] - xs[0] if len(xs) >= 2 else 0.0
        kind = "steps" if spread_x > W * 0.45 else "bullets"
    elif logical_item_count == 3:
        kind = "process"
    elif logical_item_count == 2:
        kind = "compare"
    elif len(non_page) <= 3:
        kind = "section"
    else:
        kind = "bullets"

    title_slot = next((s for s in text_slots if s["role"] == "title"), None)
    return {
        "slide": slide_no,
        "kind": kind,
        "isAuxiliary": is_aux,
        "isFlattenedRaster": is_flattened_raster,
        "auxReason": aux_reason,
        "hasPhotoSlot": len(photo_slots) > 0,
        "photoSlotCount": len(photo_slots),
        "decorImageCount": len(image_slots) - len(photo_slots),
        "hasPairedItems": paired_count > 0,
        "shapeCount": total_shapes,
        "capacity": {
            "titleChars": title_slot["maxChars"] if title_slot else 0,
            "bodySlotCount": logical_item_count,
            "totalBodyChars": sum(s["maxChars"] for s in body_slots),
        },
        "textSlots": text_slots,
        "imageSlots": image_slots,
    }


def _find_blank_layout_index(prs: Presentation) -> int:
    """选择最干净的空白版式（占位符与非占位图形都最少，供方案 B 引擎页使用）。"""
    ranked = []
    for idx, layout in enumerate(prs.slide_layouts):
        name_bonus = 0 if "blank" in (layout.name or "").lower() else 1
        ranked.append((len(layout.placeholders), len(layout.shapes), name_bonus, idx))
    ranked.sort()
    return ranked[0][3] if ranked else 0


# ---------------------------------------------------------------- 缩略图与总览联系表

def _render_thumbs(pptx_path: str, thumbs_dir: str, engine: str = "auto") -> tuple[list[str], str]:
    os.makedirs(thumbs_dir, exist_ok=True)
    engines = ("powerpoint", "libreoffice") if engine == "auto" else (engine,)
    last_err = None
    for eng in engines:
        try:
            pngs, used = render_qa.render(pptx_path, thumbs_dir, dpi=96, engine=eng)
            return pngs, used
        except Exception as exc:  # noqa: BLE001
            last_err = exc
            if engine != "auto":
                raise
    print(f"[warn] 模板缩略图渲染失败（{last_err}），索引仍会写入但无预览图")
    return [], "none"


def _build_template_contact(
    thumbs_dir: str,
    slides_meta: list[dict[str, Any]],
    contact_out: str,
    template_id: str,
) -> str | None:
    pngs = [os.path.join(thumbs_dir, f"slide-{s['slide']:02d}.png") for s in slides_meta]
    existing = [(s, p) for s, p in zip(slides_meta, pngs) if os.path.isfile(p)]
    if not existing:
        return None

    cols = 4 if len(existing) >= 4 else len(existing)
    rows = max(1, math.ceil(len(existing) / cols))
    tw, th = 360, 202
    cap_h = 42
    gap, pad, hdr = 14, 18, 44

    W = pad * 2 + cols * tw + (cols - 1) * gap
    H = pad * 2 + hdr + rows * (th + cap_h) + (rows - 1) * gap
    sheet = Image.new("RGB", (W, H), (244, 246, 249))
    draw = ImageDraw.Draw(sheet)
    f_hdr = load_ui_font(20)
    f_cap = load_ui_font(14)
    f_badge = load_ui_font(13)

    draw.text((pad, pad + 6), f"Template Index: {template_id} ({len(existing)} slides)", fill=(24, 28, 36), font=f_hdr)

    for i, (meta, png_path) in enumerate(existing):
        r, c = i // cols, i % cols
        x = pad + c * (tw + gap)
        y = pad + hdr + r * (th + cap_h + gap)
        draw.rectangle((x - 1, y - 1, x + tw + 1, y + th + cap_h + 1), fill=(255, 255, 255), outline=(205, 212, 222), width=2)
        with Image.open(png_path) as im:
            thumb = im.convert("RGB").resize((tw, th), Image.LANCZOS)
        sheet.paste(thumb, (x, y))

        is_aux = bool(meta.get("isAuxiliary"))
        badge_bg = (165, 42, 42) if is_aux else (24, 34, 52)
        badge_txt = f" p{meta['slide']:02d} {meta['kind']} "
        bw = max(84, len(badge_txt) * 8 + 10)
        draw.rectangle((x + 6, y + 6, x + 6 + bw, y + 28), fill=badge_bg)
        draw.text((x + 10, y + 8), badge_txt, fill=(255, 255, 255), font=f_badge)

        if meta.get("hasPhotoSlot"):
            draw.rectangle((x + tw - 66, y + 6, x + tw - 6, y + 28), fill=(36, 118, 86))
            draw.text((x + tw - 60, y + 8), "PHOTO", fill=(255, 255, 255), font=f_badge)

        pair_tag = " [PAIR]" if meta.get("hasPairedItems") else ""
        cap = f"T:{len(meta.get('textSlots') or [])}  Img:{meta.get('photoSlotCount', 0)}p/{meta.get('decorImageCount', 0)}d{pair_tag}"
        if is_aux:
            cap += f"  [AUX: {meta.get('auxReason', '')[:16]}]"
        draw.text((x + 8, y + th + 10), cap, fill=(70, 78, 92), font=f_cap)

    buf = io.BytesIO()
    sheet.save(buf, format="JPEG", quality=88)
    safeio.commit_files({os.path.abspath(contact_out): buf.getvalue()}, backup_suffix=".pre-index")
    return os.path.abspath(contact_out)


# ---------------------------------------------------------------- 主索引入口

def _merge_prior_review(old_idx: dict[str, Any], new_slides: list[dict[str, Any]]) -> bool:
    """若同 sha256 模板已有人工复核记录，保留手工覆写的 kind/isAuxiliary/hasPhotoSlot。"""
    if not old_idx.get("reviewed"):
        return False
    old_by_no = {int(s["slide"]): s for s in (old_idx.get("slides") or [])}
    for s in new_slides:
        prev = old_by_no.get(int(s["slide"]))
        if not prev:
            continue
        if prev.get("manualOverride"):
            s["kind"] = prev["kind"]
            s["isAuxiliary"] = prev["isAuxiliary"]
            s["auxReason"] = prev.get("auxReason", "")
            s["hasPhotoSlot"] = prev.get("hasPhotoSlot", s["hasPhotoSlot"])
            prev_imgs = {tuple(im.get("shapePath") or ()): im.get("kind") for im in (prev.get("imageSlots") or [])}
            if not s["hasPhotoSlot"]:
                for im in s.get("imageSlots") or []:
                    im["kind"] = "decor_art"
                s["photoSlotCount"] = 0
                s["decorImageCount"] = len(s.get("imageSlots") or [])
            else:
                for im in s.get("imageSlots") or []:
                    k_path = tuple(im.get("shapePath") or ())
                    if k_path in prev_imgs and prev_imgs[k_path] in ("photo_slot", "decor_art"):
                        im["kind"] = prev_imgs[k_path]
                photo_cnt = sum(1 for im in (s.get("imageSlots") or []) if im.get("kind") == "photo_slot")
                if photo_cnt == 0 and (s.get("imageSlots") or []):
                    best_im = max(s["imageSlots"], key=lambda x: float(x.get("areaRatio") or 0.0))
                    best_im["kind"] = "photo_slot"
                    photo_cnt = 1
                s["photoSlotCount"] = photo_cnt
                s["decorImageCount"] = len(s.get("imageSlots") or []) - photo_cnt
            s["manualOverride"] = True
    return True


def index_template_dir(
    tdir: str,
    *,
    template_id: str | None = None,
    render_engine: str = "auto",
    skip_render: bool = False,
    force: bool = False,
) -> dict[str, Any]:
    tdir = os.path.abspath(tdir)
    pptx_path = os.path.join(tdir, "template.pptx")
    if not os.path.isfile(pptx_path):
        raise FileNotFoundError(f"找不到模板文件：{pptx_path}")
    tid = template_id or os.path.basename(tdir)
    cur_sha = file_sha256(pptx_path)

    # 0. 硬拦截门禁：先验证为原生可编辑模板，整页位图/死图模板直接拒绝
    edit_rep = assert_editable_pptx(pptx_path, label=tid)

    idx_path = os.path.join(tdir, "template_index.json")
    old_idx: dict[str, Any] = {}
    if not force and os.path.isfile(idx_path):
        try:
            with open(idx_path, "r", encoding="utf-8") as fh:
                old_idx = json.load(fh)
        except Exception:
            old_idx = {}

    # 1. 解析全部幻灯片与槽位（先识别附属页，避免视觉色板采样混入版权/说明深色页）
    prs = Presentation(pptx_path)
    W = prs.slide_width / PT_EMU
    H = prs.slide_height / PT_EMU
    total = len(prs.slides)
    slides_meta = [
        _analyze_slide(slide, i, total, W, H)
        for i, slide in enumerate(prs.slides, 1)
    ]
    blank_idx = _find_blank_layout_index(prs)

    # 若同文件且未 --force，保留此前人工复核覆盖
    kept_review = False
    if old_idx and old_idx.get("sha256") == cur_sha:
        kept_review = _merge_prior_review(old_idx, slides_meta)

    # 2. 渲染缩略图与联系表（即使 skip_render，只要已有 thumbs 仍可参与像素采样并重绘 contact.jpg）
    thumbs_dir = os.path.join(tdir, "thumbs")
    contact_path = os.path.join(tdir, "contact.jpg")
    render_used = "skipped"
    if not skip_render:
        _, render_used = _render_thumbs(pptx_path, thumbs_dir, engine=render_engine)
        p1 = os.path.join(thumbs_dir, "slide-01.png")
        if os.path.isfile(p1) and not os.path.isfile(os.path.join(tdir, "cover.jpg")):
            with Image.open(p1) as im:
                im.convert("RGB").save(os.path.join(tdir, "cover.jpg"), "JPEG", quality=88)
    _build_template_contact(thumbs_dir, slides_meta, contact_path, tid)

    # 3. 提取主题色板：传入非附属页缩略图进行像素级真实底色+主色采样，并校验 WCAG 对比度与本机中文字体
    usable_thumbs = [
        os.path.join(thumbs_dir, f"slide-{s['slide']:02d}.png")
        for s in slides_meta
        if not s.get("isAuxiliary") and os.path.isfile(os.path.join(thumbs_dir, f"slide-{s['slide']:02d}.png"))
    ]
    theme = template_probe.derive(pptx_path, thumbs=usable_thumbs or None)
    theme_path = os.path.join(tdir, "theme.json")
    safeio.atomic_write_json(theme_path, theme)
    lint_ok, lint_msgs = theme_lint.lint_theme(theme_path)
    print(
        f"[index] theme.json 已提取（source={theme.get('palette_source')}, "
        f"bg=#{theme['colors']['bg']}, accent=#{theme['colors']['accent']}, "
        f"dialect={theme.get('dialect')}, cjk={theme.get('fonts', {}).get('cjk')}, "
        f"WCAG={'PASS' if lint_ok else 'WARN'}）"
    )
    if not lint_ok:
        for m in lint_msgs:
            if "[fail]" in m:
                print(m)

    usable = sum(1 for s in slides_meta if not s["isAuxiliary"])
    aux = len(slides_meta) - usable
    flattened_cnt = sum(1 for s in slides_meta if s.get("isFlattenedRaster"))
    if usable == 0 or (total > 0 and flattened_cnt == total):
        raise NonEditableTemplateError(
            f"拒绝非原生可编辑模板（{tid}）：共 {total} 页，可用可编辑页 {usable}，整页位图 {flattened_cnt} 页。"
            "本技能禁止使用整页位图/位图色板模板。"
        )

    index_data = {
        "formatVersion": 2,
        "templateId": tid,
        "sha256": cur_sha,
        "indexedAt": time.strftime("%Y-%m-%dT%H:%M:%S"),
        "renderEngine": render_used,
        "slideSizePt": [round(W, 1), round(H, 1)],
        "blankLayoutIndex": blank_idx,
        "blankLayoutName": prs.slide_layouts[blank_idx].name if blank_idx < len(prs.slide_layouts) else "",
        "themeWcagPass": lint_ok,
        "editableSlideCount": usable,
        "editableRatio": edit_rep["editableRatio"],
        "flattenedRasterCount": flattened_cnt,
        "isFlattenedTemplate": False,
        "hasUnauthorizedNotice": bool(edit_rep.get("hasUnauthorizedNotice")),
        "reviewed": kept_review,
        "contactSheet": contact_path if os.path.isfile(contact_path) else None,
        "slides": slides_meta,
    }
    safeio.atomic_write_json(idx_path, index_data)

    print(
        f"[ok] template_index.json ({total} 页：可用 {usable}，附属排除 {aux}，"
        f"可编辑占比 {edit_rep['editableRatio']:.0%}) -> {idx_path}"
    )
    if os.path.isfile(contact_path):
        print(f"[ok] 全页缩略图联系表：{contact_path}")
    return index_data


def patch_index_review(
    idx_path: str,
    *,
    slide_overrides: list[str] | None = None,
    mark_reviewed: bool = False,
) -> dict[str, Any]:
    """供主智能体在视觉审阅 contact.jpg 后修正个别页的 kind/isAuxiliary 并标记 reviewed=true。"""
    with open(idx_path, "r", encoding="utf-8") as fh:
        data = json.load(fh)
    by_no = {int(s["slide"]): s for s in (data.get("slides") or [])}
    for spec in slide_overrides or []:
        if "=" not in spec:
            raise ValueError(f"非法 --set-slide 格式（需为 页码=类型）：{spec!r}")
        left, right = spec.split("=", 1)
        sno = int(left.strip())
        if sno not in by_no:
            raise ValueError(f"模板中没有第 {sno} 页")
        entry = by_no[sno]
        parts = [p.strip().lower() for p in right.split(":") if p.strip()]
        if not parts:
            raise ValueError(f"非法 --set-slide 格式（缺少类型）：{spec!r}")
        kind = parts[0]
        if kind in ("aux", "auxiliary"):
            entry["kind"] = "auxiliary"
            entry["isAuxiliary"] = True
            entry["auxReason"] = "manual review"
        else:
            entry["kind"] = kind
            entry["isAuxiliary"] = False
            entry["auxReason"] = ""
        if "nophoto" in parts[1:]:
            entry["hasPhotoSlot"] = False
            for im in entry.get("imageSlots") or []:
                im["kind"] = "decor_art"
            entry["photoSlotCount"] = 0
            entry["decorImageCount"] = len(entry.get("imageSlots") or [])
        elif "photo" in parts[1:]:
            entry["hasPhotoSlot"] = True
            img_slots = entry.get("imageSlots") or []
            photo_cnt = sum(1 for im in img_slots if im.get("kind") == "photo_slot")
            if photo_cnt == 0 and img_slots:
                best_im = max(img_slots, key=lambda x: float(x.get("areaRatio") or 0.0))
                best_im["kind"] = "photo_slot"
                photo_cnt = 1
            entry["photoSlotCount"] = photo_cnt if img_slots else 1
            entry["decorImageCount"] = max(0, len(img_slots) - photo_cnt)
        entry["manualOverride"] = True

    if mark_reviewed:
        data["reviewed"] = True
        data["reviewedAt"] = time.strftime("%Y-%m-%dT%H:%M:%S")
    slides_meta = data.get("slides") or []
    data["editableSlideCount"] = sum(1 for s in slides_meta if not s.get("isAuxiliary"))
    safeio.atomic_write_json(idx_path, data)

    # 同步更新同目录 meta.json 与上层 catalog.json 的 reviewed/slideCount，保证 template_hub list/search 状态一致
    tdir = os.path.dirname(os.path.abspath(idx_path))
    now_iso = time.strftime("%Y-%m-%dT%H:%M:%S")
    meta_path = os.path.join(tdir, "meta.json")
    if os.path.isfile(meta_path):
        try:
            with open(meta_path, "r", encoding="utf-8") as fh:
                meta_obj = json.load(fh)
            if mark_reviewed:
                meta_obj["reviewed"] = True
            meta_obj["indexed"] = True
            meta_obj["slideCount"] = len(slides_meta)
            meta_obj["updatedAt"] = now_iso
            safeio.atomic_write_json(meta_path, meta_obj)
        except Exception:
            pass
    catalog_path = os.path.join(os.path.dirname(os.path.dirname(tdir)), "catalog.json")
    tid = str(data.get("templateId") or os.path.basename(tdir))
    if os.path.isfile(catalog_path):
        try:
            with open(catalog_path, "r", encoding="utf-8") as fh:
                cat_obj = json.load(fh)
            templates = cat_obj.get("templates")
            if isinstance(templates, dict) and tid in templates and isinstance(templates[tid], dict):
                if mark_reviewed:
                    templates[tid]["reviewed"] = True
                templates[tid]["indexed"] = True
                templates[tid]["slideCount"] = len(slides_meta)
                templates[tid]["updatedAt"] = now_iso
                cat_obj["updatedAt"] = now_iso
                safeio.atomic_write_json(catalog_path, cat_obj)
        except Exception:
            pass

    # 同步刷新 contact.jpg 上的复核徽章
    _build_template_contact(os.path.join(tdir, "thumbs"), slides_meta, os.path.join(tdir, "contact.jpg"), data.get("templateId") or "template")
    return data


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="解析模板页类型/槽位并持久化 template_index.json")
    ap.add_argument("--dir", required=True, help="模板库目录（内含 template.pptx）")
    ap.add_argument("--id", help="模板 ID（默认取目录名）")
    ap.add_argument("--render-engine", default="auto", choices=("auto", "powerpoint", "libreoffice"))
    ap.add_argument("--skip-render", action="store_true")
    ap.add_argument("--force", action="store_true", help="强制重建索引，不保留旧复核覆写")
    ap.add_argument("--set-slide", action="append", default=[],
                    help="视觉复核修正页标注，如 --set-slide 3=agenda --set-slide 15=aux")
    ap.add_argument("--mark-reviewed", action="store_true", help="将 template_index.json 标记为 reviewed=true")
    args = ap.parse_args(argv)
    try:
        idx_path = os.path.join(os.path.abspath(args.dir), "template_index.json")
        if (args.set_slide or args.mark_reviewed) and os.path.isfile(idx_path) and not args.force:
            data = patch_index_review(idx_path, slide_overrides=args.set_slide, mark_reviewed=args.mark_reviewed)
            print(f"[ok] 已更新复核标注（reviewed={data.get('reviewed')}）：{idx_path}")
            return 0
        index_template_dir(
            args.dir,
            template_id=args.id,
            render_engine=args.render_engine,
            skip_render=args.skip_render,
            force=args.force,
        )
        if args.set_slide or args.mark_reviewed:
            patch_index_review(idx_path, slide_overrides=args.set_slide, mark_reviewed=args.mark_reviewed)
        return 0
    except Exception as exc:  # noqa: BLE001
        print(f"[fail] {type(exc).__name__}: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
