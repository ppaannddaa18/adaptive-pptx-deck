#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""template_bind.py —— 方案 B 智能混合编排引擎（模板原页克隆 + 引擎数据页绘制）。

核心行为：
1. 读取全局库中的 ``template.pptx``、``theme.json``、``meta.json`` 与 ``template_index.json``；
2. 对 ``brief.json`` 逐页路由：
   - 叙事/氛围页（cover/section/agenda/bullets/split/timeline/quote/closing/steps/process）
     优先克隆模板原页并原地替换文字与配图；
   - 高密度数据/图表页（kpis/matrix/compare 或含 charts 字段）由引擎 ``archetypes.py``
     套用模板色板精准绘制；
   - 支持单页显式 ``source: "template" | "engine"`` 与 ``templateSlide`` 覆盖；
3. 同文档 OOXML 克隆（默认，保持根组 ``cNvPr id=1`` 规范与离线快速可测），预留 ``--clone-engine com`` 兜底；
4. 使用 ``shapePath``（支持递归 ``GroupShape``）精准定位槽位，杜绝同名形状覆盖；
5. 自动识别并分填成对 ``(item_i_head, item_i_body)`` 双层槽位，彻底剥离原页 ``p:timing``/``p:transition``，
   自动补齐本机可用中文字体，超框先缩字拟合、仍溢出则记录 ``OVERFLOW_FALLBACK`` 自动回退引擎重绘；
6. 配图原地替换保留异形遮罩（``prstGeom``/``custGeom``）；无图避开必需照片槽、多照片槽页不留未替换人物照；
7. 克隆页经 ``retrofit/inventory.py`` 补齐角色名，与引擎页合并写出统一 ``deck_shapes.json``，
   并输出清晰的路由诊断摘要表。
"""
from __future__ import annotations

import copy
import math
import os
import re
import shutil
import sys
from collections import Counter
from typing import Any

from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

import archetypes  # noqa: E402
import deckkit  # noqa: E402
import photo_kit  # noqa: E402
import safeio  # noqa: E402
import semantics  # noqa: E402
import template_index  # noqa: E402
import theme_lint  # noqa: E402
import units  # noqa: E402
from retrofit import inventory as retrofit_inv  # noqa: E402
from template_providers import (  # noqa: E402
    MIN_EDITABLE_SLIDE_RATIO,
    MIN_TEMPLATE_SLIDES,
    NonEditableTemplateError,
    assert_editable_pptx,
    default_template_home,
)

PT_EMU = 12700.0

ENGINE_DEFAULT_ARCHETYPES = frozenset({"kpis", "matrix", "compare", "table"})
KIND_FALLBACKS: dict[str, tuple[str, ...]] = {
    "cover": ("cover", "section"),
    "section": ("section", "quote", "bignumber"),
    "closing": ("closing", "section", "cover"),
    "agenda": ("agenda", "steps", "bullets", "process"),
    "bullets": ("bullets", "steps", "process", "split", "grid"),
    "split": ("split", "bullets", "compare"),
    "timeline": ("timeline", "steps", "process", "bullets"),
    "steps": ("steps", "process", "timeline", "bullets"),
    "process": ("process", "steps", "timeline", "bullets"),
    "quote": ("quote", "section", "bullets"),
    "bignumber": ("bignumber", "section", "kpis", "bullets"),
    "grid": ("grid", "steps", "bullets", "compare"),
    "kpis": ("kpis", "grid", "steps", "bullets"),
    "compare": ("compare", "split", "bullets"),
    "matrix": ("matrix", "grid", "bullets"),
    "table": ("table", "compare", "bullets"),
    "svg": ("svg",),
}

_SKIP_REL_TYPES = (
    "/slideLayout",
    "/notesSlide",
    "/comments",
    "/slideMaster",
    "/slide",
)
_UNCLONABLE_MUTABLE_REL_TYPES = (
    "/chart",
    "/diagramData",
    "/diagramDrawing",
)


# ---------------------------------------------------------------- 模板加载与路由

def resolve_template_dir(template_id: str, template_home: str | None = None) -> str:
    home = os.path.abspath(os.path.expanduser(template_home or default_template_home()))
    if os.path.isdir(template_id) and os.path.isfile(os.path.join(template_id, "template.pptx")):
        return os.path.abspath(template_id)
    if (
        not isinstance(template_id, str)
        or not template_id.strip()
        or "/" in template_id
        or "\\" in template_id
        or ":" in template_id
        or ".." in template_id
        or os.path.isabs(template_id)
    ):
        raise ValueError(f"非法的 template_id：{template_id!r}")
    lib_root = os.path.realpath(os.path.join(home, "library"))
    tdir = os.path.realpath(os.path.join(lib_root, template_id))
    try:
        if os.path.commonpath([lib_root, tdir]) != lib_root or tdir == lib_root:
            raise ValueError(f"template_id 路径越界：{template_id!r}")
    except ValueError as exc:
        raise ValueError(f"template_id 路径越界：{template_id!r}") from exc
    if os.path.isfile(os.path.join(tdir, "template.pptx")):
        return tdir
    raise FileNotFoundError(
        f"全局模板库中找不到模板 {template_id!r}（查找路径：{tdir}）；"
        "请先运行 template_hub.py search + fetch 或 import。"
    )


def _page_has_chart(page: dict[str, Any]) -> bool:
    if page.get("chart") or page.get("charts"):
        return True
    for key in ("left", "right", "figure", "visual"):
        val = page.get(key)
        if isinstance(val, dict) and val.get("chart"):
            return True
    for key in ("items", "cards", "blocks"):
        arr = page.get(key)
        if isinstance(arr, list):
            for it in arr:
                if isinstance(it, dict) and it.get("chart"):
                    return True
    return False


def _page_image_specs(page: dict[str, Any]) -> list[dict[str, Any]]:
    """提取简报页中声明的全部配图对象（按出现顺序，归一化为含 path 的 dict 列表）。"""
    out: list[dict[str, Any]] = []
    seen: set[str] = set()

    def _add(val: Any) -> None:
        if isinstance(val, dict) and val.get("path"):
            p = str(val["path"]).strip()
            if p and p not in seen:
                seen.add(p)
                out.append(val)
        elif isinstance(val, str) and val.strip():
            p = val.strip()
            if p not in seen:
                seen.add(p)
                out.append({"path": p})

    for key in ("image", "photo", "bg_image"):
        _add(page.get(key))
    if isinstance(page.get("images"), list):
        for img in page["images"]:
            _add(img)
    for key in ("right", "left", "visual", "figure"):
        val = page.get(key)
        if isinstance(val, dict):
            _add(val.get("image") or val.get("photo") or (val if val.get("path") else None))
    for key in ("items", "cards"):
        arr = page.get(key)
        if isinstance(arr, list):
            for it in arr:
                if isinstance(it, dict):
                    _add(it.get("image") or it.get("photo"))
    return out


def _route_page_source(page: dict[str, Any]) -> str:
    explicit = str(page.get("source") or "").strip().lower()
    if explicit in ("template", "engine", "svg"):
        return explicit
    kind = str(page.get("archetype") or "bullets").strip().lower()
    if kind == "svg" or page.get("svg_file") or page.get("svg"):
        return "svg"
    if _page_has_chart(page) or kind in ENGINE_DEFAULT_ARCHETYPES:
        return "engine"
    return "template"


def _extract_structured_items(page: dict[str, Any]) -> list[dict[str, str]]:
    """从任意 15 种 brief 原型中提取结构化条目 ``[{"head": ..., "body": ...}]``。"""

    def _parse_one(item: Any) -> dict[str, str] | None:
        if isinstance(item, str):
            s = item.strip()
            if not s:
                return None
            # 支持 "标题：说明" 简写自动拆成 head/body
            for sep in ("：", ": "):
                if sep in s:
                    h, b = s.split(sep, 1)
                    if 1 <= len(h.strip()) <= 20 and b.strip():
                        return {"head": h.strip(), "body": b.strip()}
            return {"head": "", "body": s}
        if not isinstance(item, dict):
            s = str(item or "").strip()
            return {"head": "", "body": s} if s else None
        head = ""
        for k in ("h", "head", "heading", "title", "label", "phase", "year", "date", "name", "step"):
            if item.get(k):
                head = str(item[k]).strip()
                break
        body = ""
        for k in ("t", "sub", "body", "text", "desc", "detail", "summary", "content", "value"):
            if item.get(k):
                v = str(item[k]).strip()
                if v != head:
                    body = v
                    break
        if not body and isinstance(item.get("points"), list):
            body = "；".join(str(p).strip() for p in item["points"] if str(p).strip())
        if not head and not body:
            return None
        return {"head": head, "body": body}

    items: list[dict[str, str]] = []
    for key in ("items", "bullets", "points", "steps", "stages", "events", "milestones", "cards", "blocks", "rows"):
        val = page.get(key)
        if isinstance(val, list) and val:
            for it in val:
                parsed = _parse_one(it)
                if parsed:
                    items.append(parsed)
            if items:
                return items

    for key in ("left", "right"):
        val = page.get(key)
        if isinstance(val, dict):
            if isinstance(val.get("bullets"), list):
                for b in val["bullets"]:
                    parsed = _parse_one(b)
                    if parsed:
                        items.append(parsed)
            elif val.get("body") or val.get("text"):
                parsed = _parse_one(val)
                if parsed:
                    items.append(parsed)
    if page.get("quote"):
        items.append({"head": "", "body": str(page["quote"]).strip()})
    if page.get("body"):
        if isinstance(page["body"], list):
            for x in page["body"]:
                parsed = _parse_one(x)
                if parsed:
                    items.append(parsed)
        elif str(page["body"]).strip():
            items.append({"head": str(page.get("body_heading") or "").strip(), "body": str(page["body"]).strip()})
    if isinstance(page.get("lines"), list):
        for ln in page["lines"]:
            parsed = _parse_one(ln)
            if parsed:
                items.append(parsed)
    if page.get("takeaway"):
        items.append({"head": "核心结论", "body": str(page["takeaway"]).strip()})
    if page.get("contact"):
        c = page["contact"]
        txt = " · ".join(str(x) for x in c) if isinstance(c, list) else str(c).strip()
        if txt:
            items.append({"head": "联系方式", "body": txt})
    return items


def _format_flat_item(item: dict[str, str]) -> str:
    h, b = item.get("head") or "", item.get("body") or ""
    if h and b:
        return f"{h}：{b}" if len(h) <= 18 else f"{h}\n{b}"
    return h or b


def _pick_template_slide(
    page: dict[str, Any],
    idx_data: dict[str, Any],
    used_counts: Counter,
    last_slide_no: int | None,
) -> tuple[dict[str, Any] | None, str]:
    """根据页面类型、配图数量与条目数量，为当前页挑选最匹配的模板原页。"""
    slides = [s for s in (idx_data.get("slides") or []) if not s.get("isAuxiliary")]
    by_no = {int(s["slide"]): s for s in (idx_data.get("slides") or [])}

    explicit_no = page.get("templateSlide")
    if explicit_no is not None:
        sno = int(explicit_no)
        if sno in by_no:
            return by_no[sno], "explicit"
        return None, f"explicit slide {sno} not found"

    if not slides:
        return None, "empty_template"

    kind = str(page.get("archetype") or "bullets").strip().lower()
    img_specs = _page_image_specs(page)
    n_imgs = len(img_specs)
    fallback_order = KIND_FALLBACKS.get(kind, (kind, "bullets"))
    struct_items = _extract_structured_items(page)
    body_count = len(struct_items)
    all_structured_pairs = bool(struct_items) and all(it["head"] and it["body"] for it in struct_items)

    def _score_candidate(s: dict[str, Any], rank_idx: int) -> float:
        score = 100.0 - rank_idx * 18.0
        photo_cnt = int(s.get("photoSlotCount") or (1 if s.get("hasPhotoSlot") else 0))
        if n_imgs == 0:
            if photo_cnt > 0:
                return -999.0
            score += 12.0
        else:
            if photo_cnt == n_imgs:
                score += 24.0
            elif photo_cnt > 0:
                score += 14.0 - abs(photo_cnt - n_imgs) * 6.0
            else:
                score -= 8.0

        cap_slots = int((s.get("capacity") or {}).get("bodySlotCount") or 0)
        if body_count > 0:
            score -= abs(cap_slots - body_count) * 4.5
            if cap_slots == 0 and kind not in ("cover", "section", "closing", "quote", "bignumber"):
                score -= 25.0
        if all_structured_pairs and s.get("hasPairedItems"):
            score += 4.0

        sno = int(s["slide"])
        score -= used_counts[sno] * 7.0
        if last_slide_no == sno:
            score -= 12.0
        return score

    best_slide = None
    best_score = -500.0
    for rank_idx, target_kind in enumerate(fallback_order):
        for s in slides:
            if s.get("kind") != target_kind:
                continue
            sc = _score_candidate(s, rank_idx)
            if sc > best_score:
                best_score = sc
                best_slide = s
        if best_slide is not None and rank_idx == 0 and best_score >= 60.0:
            break

    if best_slide is None:
        reason = "no_nophoto_slide" if n_imgs == 0 else "no_matching_slide"
        return None, reason
    return best_slide, "matched"


# ---------------------------------------------------------------- 文本回填与溢出检测

def _estimate_lines(text: str, font_pt: float, box_w_pt: float) -> int:
    usable_w = max(24.0, box_w_pt - 10.0)
    total = 0
    for para in str(text or "").split("\n"):
        units_w = deckkit.text_units(para, font_pt)
        total += max(1, math.ceil(units_w / usable_w))
    return max(1, total)


def _title_vertical_headroom_pt(
    title_shape,
    all_leaves: list[tuple[tuple[int, ...], Any, tuple[float, float, float, float]]],
    slide_w_pt: float,
    slide_h_pt: float,
) -> float:
    """计算标题文本框正下方在不碰撞任何非背景元素前提下可安全下扩的高度（pt）。"""
    # 仅允许对顶层 spTree 形状扩展高度，避免 GroupShape 内子形状受组缩放矩阵影响而变形
    parent_el = title_shape._element.getparent()
    if parent_el is None or not str(parent_el.tag).endswith("}spTree"):
        return 0.0
    tx, ty, tw, th = template_index._shape_box_pt(title_shape)
    if tw <= 10.0 or th <= 5.0:
        return 0.0
    t_bottom = ty + th
    slide_area = max(1.0, slide_w_pt * slide_h_pt)
    # 兼顾顶部标题（≤42% 页高）与封面/章节居中标题（底边下方仍可安全扩展）
    min_below_y = min(slide_h_pt - 24.0, max(slide_h_pt * 0.42, t_bottom + 64.0))
    for _path, sh, box in all_leaves:
        if sh is title_shape:
            continue
        bx, by, bw, bh = box
        if bw <= 2.0 or bh <= 2.0:
            continue
        # 跳过占画布 >= 65% 的背景底板/全屏遮罩
        if (bw * bh) / slide_area >= 0.65:
            continue
        # 水平有重叠且位于标题底边下方
        if bx < (tx + tw - 2.0) and (bx + bw) > (tx + 2.0) and by >= (t_bottom - 2.0):
            if by < min_below_y:
                min_below_y = by
    return max(0.0, min_below_y - t_bottom - 6.0)


def _fill_text_shape(
    shape,
    text: str,
    theme: dict[str, Any],
    *,
    is_title: bool = False,
    min_pt: float | None = None,
    max_expand_pt: float = 0.0,
) -> bool:
    """向模板文本框回填内容；返回 True 表示溢出（即便缩到最小字号也装不下）。"""
    tf = shape.text_frame
    tf.word_wrap = True
    box_w = (shape.width or 0) / PT_EMU
    box_h = (shape.height or 0) / PT_EMU

    base_pt = template_index._max_font_pt(shape) or (28.0 if is_title else 14.0)
    floor_pt = float(min_pt if min_pt is not None else (14.0 if is_title else 9.5))
    cjk_font = (theme.get("fonts") or {}).get("head_cjk" if is_title else "cjk") or "Noto Sans SC"

    is_vert = template_index._is_vertical_text(shape)
    line_span = box_h if is_vert else box_w
    stack_span = box_w if is_vert else box_h

    chosen_pt = base_pt
    overflow = False
    if line_span > 10 and stack_span > 10:
        line_h_factor = 1.24 if is_title else 1.32
        usable_stack = max(chosen_pt, stack_span - 4.0)
        while chosen_pt > floor_pt:
            lines = _estimate_lines(text, chosen_pt, line_span)
            if lines * chosen_pt * line_h_factor <= usable_stack * 1.12:
                break
            chosen_pt = round(max(floor_pt, chosen_pt - 1.5), 1)
        final_lines = _estimate_lines(text, chosen_pt, line_span)
        needed_h = final_lines * chosen_pt * line_h_factor
        if needed_h > usable_stack * 1.22:
            # 针对中文双行 Action Title：若正下方有安全净空，温和下扩标题框避免被迫砍结论或整页回退
            if is_title and not is_vert and max_expand_pt > 4.0:
                cap_h = min(box_h + max_expand_pt, max(box_h * 2.15, box_h + 44.0))
                req_h = needed_h + 6.0
                if req_h <= cap_h * 1.05:
                    new_h = min(cap_h, req_h)
                    try:
                        shape.height = int(round(new_h * PT_EMU))
                        overflow = False
                    except Exception:
                        overflow = True
                else:
                    overflow = True
            else:
                overflow = True

    template_pPr = None
    template_rPr = None
    if tf.paragraphs:
        p0 = tf.paragraphs[0]
        ppr = p0._p.find(qn("a:pPr"))
        if ppr is not None:
            template_pPr = copy.deepcopy(ppr)
        for r in p0.runs:
            rpr = r._r.find(qn("a:rPr"))
            if rpr is not None:
                template_rPr = copy.deepcopy(rpr)
                break

    lines_out = [ln for ln in str(text or "").split("\n")] or [""]
    tx_body = tf._txBody
    for p_el in list(tx_body.findall(qn("a:p"))):
        tx_body.remove(p_el)

    for line in lines_out:
        p_el = tx_body.makeelement(qn("a:p"))
        if template_pPr is not None:
            p_el.append(copy.deepcopy(template_pPr))
        r_el = p_el.makeelement(qn("a:r"))
        rpr = copy.deepcopy(template_rPr) if template_rPr is not None else r_el.makeelement(qn("a:rPr"))
        rpr.set("sz", str(int(round(chosen_pt * 100))))
        rpr.set("lang", "zh-CN")
        ea = rpr.find(qn("a:ea"))
        if ea is None:
            ea = rpr.makeelement(qn("a:ea"))
            latin_el = rpr.find(qn("a:latin"))
            if latin_el is not None:
                latin_el.addnext(ea)
            else:
                after_tags = {qn(t) for t in ("a:cs", "a:sym", "a:hlinkClick", "a:hlinkMouseOver", "a:rtl", "a:extLst")}
                placed = False
                for idx_c, ch_c in enumerate(rpr):
                    if ch_c.tag in after_tags:
                        rpr.insert(idx_c, ea)
                        placed = True
                        break
                if not placed:
                    rpr.append(ea)
        ea.set("typeface", cjk_font)
        r_el.append(rpr)
        t_el = r_el.makeelement(qn("a:t"))
        t_el.text = line
        r_el.append(t_el)
        p_el.append(r_el)
        tx_body.append(p_el)

    return overflow


def _remove_shape(shape) -> None:
    el = shape._element
    parent = el.getparent()
    if parent is not None:
        parent.remove(el)


# ---------------------------------------------------------------- 配图原地替换（保遮罩）

def _replace_image_in_shape(
    slide,
    shape,
    img_spec: dict[str, Any],
    brief_dir: str,
    build_dir: str,
    theme: dict[str, Any],
    warning_log,
    page_no: int,
    brief_page: int,
    *,
    canvas_box: tuple[float, float, float, float] | None = None,
) -> bool:
    """保留模板图片形状的异形裁剪遮罩与坐标，原地替换底层图片 blob。"""
    src = img_spec.get("path")
    if not isinstance(src, str) or not src.strip():
        return False
    if not os.path.isabs(src):
        src = os.path.join(brief_dir, src)
    if canvas_box is not None:
        bx, by, bw, bh = canvas_box
        w_pt = max(24.0, float(bw))
        h_pt = max(24.0, float(bh))
        abs_box = (float(bx), float(by), w_pt, h_pt)
    else:
        raw_box = template_index._shape_box_pt(shape)
        w_pt = max(24.0, float(raw_box[2] or 0.0))
        h_pt = max(24.0, float(raw_box[3] or 0.0))
        abs_box = (float(raw_box[0] or 0.0), float(raw_box[1] or 0.0), w_pt, h_pt)

    def _on_warn(code, reason, material, action):
        warning_log.add(code, page=page_no, brief_page=brief_page,
                        slot=shape.name or "photo_slot", material=material,
                        reason=reason, action=action)

    prepared = photo_kit.prepare(
        src, w_pt, h_pt, img_spec, theme,
        os.path.join(build_dir, "photos"),
        warn=_on_warn,
    )
    if not prepared or not os.path.isfile(prepared):
        # 明确替换成规范占位形状，触发 inspect_deck 的 no_placeholder_shapes 拦截，避免残留旧人物照
        box = abs_box
        _remove_shape(shape)
        used_names = {sh.name for sh in slide.shapes if sh.name}
        ph_name = "c_fig_ph"
        ph_txt = "c_fig_ph_t"
        if ph_name in used_names:
            k = 2
            while f"c_fig{k}_ph" in used_names:
                k += 1
            ph_name = f"c_fig{k}_ph"
            ph_txt = f"c_fig{k}_ph_t"
        deckkit.add_rect(slide, box, theme, fill=theme["colors"]["panel_hi"],
                         line=theme["colors"]["warn"], width=1.2, name=ph_name)
        deckkit.add_text(slide, box, f"[图片缺失: {os.path.basename(src)}]", theme,
                         name=ph_txt, size=11, color=theme["colors"]["warn"],
                         align="center", anchor="middle", fit=True)
        return False

    el = shape._element
    blip = el.find(".//" + qn("a:blip"))
    if blip is None:
        # 空图片占位符（如 ThePopp / 企业 .potx 的 PICTURE placeholder）：使用绝对画布坐标原位插入并移除空框
        parent = el.getparent()
        z_idx = list(parent).index(el) if parent is not None else None
        pic = slide.shapes.add_picture(
            prepared,
            deckkit.pt(abs_box[0]),
            deckkit.pt(abs_box[1]),
            deckkit.pt(abs_box[2]),
            deckkit.pt(abs_box[3]),
        )
        pic.name = shape.name or "c_fig"
        if parent is not None and z_idx is not None:
            pic_el = pic._element
            if pic_el.getparent() is parent:
                parent.remove(pic_el)
                parent.insert(z_idx, pic_el)
        _remove_shape(shape)
        return True

    _, new_rid = slide.part.get_or_add_image_part(prepared)
    blip.set(qn("r:embed"), new_rid)
    blip.attrib.pop(qn("r:link"), None)
    bf = blip.getparent()
    if bf is not None and bf.tag in (qn("p:blipFill"), qn("a:blipFill")):
        sr = bf.find(qn("a:srcRect"))
        if sr is not None:
            for attr in ("l", "t", "r", "b"):
                if attr in sr.attrib:
                    del sr.attrib[attr]
    return True


# ---------------------------------------------------------------- 同文档 OOXML 克隆与 COM 兜底

def _copy_bg_element_with_rels(src_part, src_bg_el, dst_slide) -> bytes | None:
    """把源页/源版式的 ``<p:bg>`` 深拷贝到 ``dst_slide``，并同步内部图片关系。

    返回 ``<a:blipFill>`` 的图片字节（用于底部脚注自动反色采样），非图片背景返回 ``None``。
    """
    dst_csld = dst_slide._element.find(qn("p:cSld"))
    if dst_csld is None or src_bg_el is None:
        return None
    old_bg = dst_csld.find(qn("p:bg"))
    if old_bg is not None:
        dst_csld.remove(old_bg)
    bg_copy = copy.deepcopy(src_bg_el)
    rid_map: dict[str, str] = {}
    img_blob: bytes | None = None
    rel_attrs = (qn("r:embed"), qn("r:link"), qn("r:id"))
    for node in bg_copy.iter():
        for attr in rel_attrs:
            old_rid = node.get(attr)
            if not old_rid:
                continue
            if old_rid not in rid_map:
                rel = src_part.rels.get(old_rid)
                if rel is None:
                    continue
                try:
                    if rel.is_external:
                        rid_map[old_rid] = dst_slide.part.relate_to(
                            rel.target_ref, rel.reltype, is_external=True
                        )
                    else:
                        same_pkg = (
                            getattr(src_part, "package", None)
                            is getattr(dst_slide.part, "package", None)
                        )
                        if not same_pkg and "image" in (rel.reltype or ""):
                            import io as _io
                            blob_data = getattr(rel.target_part, "blob", None)
                            if blob_data:
                                _, rid_map[old_rid] = dst_slide.part.get_or_add_image_part(_io.BytesIO(blob_data))
                                if img_blob is None:
                                    img_blob = blob_data
                        elif same_pkg:
                            rid_map[old_rid] = dst_slide.part.relate_to(
                                rel.target_part, rel.reltype
                            )
                            if img_blob is None and "image" in (rel.reltype or ""):
                                img_blob = getattr(rel.target_part, "blob", None)
                except Exception:
                    continue
            if old_rid in rid_map:
                node.set(attr, rid_map[old_rid])
            else:
                # 跨包未复制成功的关系必须摘除，避免遗留悬空/串号的旧 rId
                node.attrib.pop(attr, None)
    dst_csld.insert(0, bg_copy)
    return img_blob


def _bg_element_luma(part, bg_el) -> float | None:
    """估算 <p:bg> 的感知亮度（0–255），防止把深色强调页底色误拷给浅色引擎页（反之亦然）。"""
    if bg_el is None:
        return None
    srgb = bg_el.find(".//" + qn("a:solidFill") + "/" + qn("a:srgbClr"))
    if srgb is not None and srgb.get("val"):
        return deckkit.hex_luma(srgb.get("val"))
    grad_stops = bg_el.findall(".//" + qn("a:gradFill") + "//" + qn("a:srgbClr"))
    if grad_stops:
        lumas = [deckkit.hex_luma(el.get("val")) for el in grad_stops if el.get("val")]
        if lumas:
            return sum(lumas) / len(lumas)
    blip = bg_el.find(".//" + qn("a:blipFill") + "/" + qn("a:blip"))
    if blip is not None:
        rid = blip.get(qn("r:embed"))
        rel = part.rels.get(rid) if rid else None
        blob = getattr(getattr(rel, "target_part", None), "blob", None)
        if blob:
            return deckkit.sample_region_luma(blob, (0.1, 0.1, 0.8, 0.8))
    return None


def _pick_template_content_bg_source(prs: Presentation, idx_data: dict[str, Any], theme: dict[str, Any] | None = None):
    """从原模板中挑选最干净的内容页（或其版式）作为引擎页的底纹来源。

    返回 ``(src_part, bg_el)``；仅复用与 ``theme.colors.bg`` 明暗极性一致的纹理/渐变底图，
    绝不把模板中偶发的深色强调页纯色底误拷给浅色主题引擎页（反之亦然）。
    """
    target_bg_luma = deckkit.hex_luma(((theme or {}).get("colors") or {}).get("bg", "FFFFFF")) if theme else None
    target_is_dark = (target_bg_luma < 128.0) if target_bg_luma is not None else None

    slides_meta = list(idx_data.get("slides") or [])
    preferred_kinds = ("bullets", "content", "split", "process", "steps", "kpis", "agenda")
    ordered_snos: list[int] = []
    for k in preferred_kinds:
        for sm in slides_meta:
            if sm.get("kind") == k and not sm.get("isAuxiliary"):
                ordered_snos.append(int(sm["slide"]))
    for sm in slides_meta:
        sno = int(sm.get("slide") or 0)
        if sno and sno not in ordered_snos and sm.get("kind") not in ("cover", "closing", "aux") and not sm.get("isAuxiliary"):
            ordered_snos.append(sno)

    # 第一轮：优先找与主题明暗极性一致的图片/渐变底纹 <p:bg>
    fallback_solid = None
    for sno in ordered_snos:
        if sno < 1 or sno > len(prs.slides):
            continue
        sl = prs.slides[sno - 1]
        for part, root in (
            (sl.part, sl._element.find(qn("p:cSld"))),
            (sl.slide_layout.part, sl.slide_layout._element.find(qn("p:cSld"))),
        ):
            if root is None:
                continue
            bg = root.find(qn("p:bg"))
            if bg is None:
                continue
            if bg.find(".//" + qn("a:blipFill")) is not None or bg.find(".//" + qn("a:gradFill")) is not None:
                return part, bg
            cand_luma = _bg_element_luma(part, bg)
            if target_is_dark is not None and cand_luma is not None:
                if (cand_luma < 128.0) != target_is_dark:
                    continue
            if fallback_solid is None and (target_bg_luma is None or (cand_luma is not None and abs(cand_luma - target_bg_luma) <= 45.0)):
                fallback_solid = (part, bg)
    return fallback_solid or (None, None)


def _strip_slide_timing_and_transition(slide_el) -> None:
    mc_ac = "{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent"
    for tag in (qn("p:timing"), qn("p:transition")):
        for node in list(slide_el.findall(tag)):
            slide_el.remove(node)
    # 同步剥离包裹 <p:transition>/<p:timing> 的 <mc:AlternateContent>（如 Morph/PowerPoint 2013+ 切换）
    for ac in list(slide_el.findall(mc_ac)):
        if ac.find(".//" + qn("p:transition")) is not None or ac.find(".//" + qn("p:timing")) is not None:
            slide_el.remove(ac)


def _clone_slide_ooxml(prs: Presentation, src_slide):
    """在同一个 Presentation 内安全克隆 src_slide（保留版式/背景/图形/媒体关系，清除动画与切换）。"""
    new_slide = prs.slides.add_slide(src_slide.slide_layout)
    for ph in list(new_slide.placeholders):
        ph._element.getparent().remove(ph._element)

    show_master = src_slide._element.get("showMasterSp")
    if show_master is not None:
        new_slide._element.set("showMasterSp", show_master)

    src_clr_ovr = src_slide._element.find(qn("p:clrMapOvr"))
    if src_clr_ovr is not None:
        dst_clr_ovr = new_slide._element.find(qn("p:clrMapOvr"))
        if dst_clr_ovr is not None:
            new_slide._element.remove(dst_clr_ovr)
        dst_csld_ref = new_slide._element.find(qn("p:cSld"))
        if dst_csld_ref is not None:
            dst_csld_ref.addnext(copy.deepcopy(src_clr_ovr))
        else:
            new_slide._element.append(copy.deepcopy(src_clr_ovr))

    src_csld = src_slide._element.find(qn("p:cSld"))
    dst_csld = new_slide._element.find(qn("p:cSld"))
    if src_csld is not None and dst_csld is not None:
        old_bg = dst_csld.find(qn("p:bg"))
        if old_bg is not None:
            dst_csld.remove(old_bg)
        src_bg = src_csld.find(qn("p:bg"))
        if src_bg is not None:
            dst_csld.insert(0, copy.deepcopy(src_bg))

    dst_tree = new_slide.shapes._spTree
    for child in src_slide.shapes._spTree:
        local = child.tag.rsplit("}", 1)[-1]
        if local in ("nvGrpSpPr", "grpSpPr"):
            continue
        dst_tree.append(copy.deepcopy(child))

    rid_map: dict[str, str] = {}
    skipped_rids: set[str] = set()
    for rel_id, rel in src_slide.part.rels.items():
        if any(rel.reltype.endswith(skip) for skip in _SKIP_REL_TYPES):
            skipped_rids.add(rel_id)
            continue
        try:
            if rel.is_external:
                rid_map[rel_id] = new_slide.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
            else:
                rid_map[rel_id] = new_slide.part.relate_to(rel.target_part, rel.reltype)
        except Exception:
            skipped_rids.add(rel_id)
            continue

    rel_attrs = (qn("r:embed"), qn("r:link"), qn("r:id"), qn("r:dm"), qn("r:lo"), qn("r:qs"), qn("r:cs"))
    hlink_tags = {qn("a:hlinkClick"), qn("a:hlinkMouseOver")}
    to_remove: list[Any] = []
    for node in new_slide._element.iter():
        for attr in rel_attrs:
            old_val = node.get(attr)
            if not old_val:
                continue
            if old_val in rid_map:
                node.set(attr, rid_map[old_val])
            elif old_val in skipped_rids or old_val in src_slide.part.rels:
                if node.tag in hlink_tags:
                    to_remove.append(node)
                else:
                    node.attrib.pop(attr, None)
    for bad_node in to_remove:
        parent_n = bad_node.getparent()
        if parent_n is not None:
            parent_n.remove(bad_node)

    # 保持 spTree 根组 <p:nvGrpSpPr>/<p:cNvPr id="1"/> 规范，其余形状从 2 起连续编号，
    # 同时同步重映射连接线 <a:stCxn id> / <a:endCxn id> 防止流程图/时间线断连。
    root_cnv = dst_tree.find(qn("p:nvGrpSpPr") + "/" + qn("p:cNvPr"))
    if root_cnv is not None:
        root_cnv.set("id", "1")
    id_map: dict[str, str] = {}
    next_id = 2
    for cnv in dst_tree.iter(qn("p:cNvPr")):
        if cnv is root_cnv:
            continue
        old_id = cnv.get("id")
        new_id = str(next_id)
        if old_id:
            id_map[old_id] = new_id
        cnv.set("id", new_id)
        next_id += 1
    if id_map:
        for cxn_tag in (qn("a:stCxn"), qn("a:endCxn")):
            for cxn in dst_tree.iter(cxn_tag):
                old_ref = cxn.get("id")
                if old_ref and old_ref in id_map:
                    cxn.set("id", id_map[old_ref])
                elif old_ref:
                    parent_c = cxn.getparent()
                    if parent_c is not None:
                        parent_c.remove(cxn)

    _strip_slide_timing_and_transition(new_slide._element)
    return new_slide


def _remove_slide_by_index(prs: Presentation, idx0: int) -> None:
    sld_ids = prs.slides._sldIdLst
    sld_id = sld_ids[idx0]
    removed_id = sld_id.get("id")
    r_id = sld_id.get(qn("r:id"))
    try:
        part = prs.part.related_part(r_id)
        _strip_slide_timing_and_transition(part._element)
    except Exception:
        pass
    prs.part.drop_rel(r_id)
    sld_ids.remove(sld_id)
    # 同步清理演示文稿 <p14:sectionLst> 中的悬空 sldId 引用
    if removed_id:
        ext_lst = prs.element.find(qn("p:extLst"))
        if ext_lst is not None:
            for sld_ref in list(ext_lst.iter()):
                if sld_ref.tag.rsplit("}", 1)[-1] == "sldId" and sld_ref.get("id") == removed_id:
                    par = sld_ref.getparent()
                    if par is not None:
                        par.remove(sld_ref)


def _prepare_com_cloned_deck(template_pptx: str, slide_numbers: list[int], work_path: str) -> str:
    """可选 ``--clone-engine com`` 兜底：用 PowerPoint COM 复制并重排所需模板页，清空动画。"""
    import com_utils

    src = os.path.abspath(template_pptx)
    dst = os.path.abspath(work_path)
    shutil.copy2(src, dst)
    app, had_open = com_utils.acquire_powerpoint()
    pres = None
    try:
        pres = app.Presentations.Open(dst, WithWindow=False)
        orig_count = pres.Slides.Count
        for sno in slide_numbers:
            dup = pres.Slides(int(sno)).Duplicate()
            dup.MoveTo(pres.Slides.Count)
        for i in range(orig_count, 0, -1):
            s = pres.Slides(i)
            for k in range(s.TimeLine.MainSequence.Count, 0, -1):
                s.TimeLine.MainSequence(k).Delete()
            s.Delete()
        for i in range(1, pres.Slides.Count + 1):
            s = pres.Slides(i)
            for k in range(s.TimeLine.MainSequence.Count, 0, -1):
                s.TimeLine.MainSequence(k).Delete()
            s.SlideShowTransition.EntryEffect = 0
        pres.Save()
    finally:
        if pres is not None:
            try:
                pres.Close()
            except Exception:
                pass
        try:
            com_utils.safe_quit_powerpoint(app, had_open)
        except Exception:
            pass
    return dst


# ---------------------------------------------------------------- 槽位精准查找与填充

def _build_shape_lookup(slide):
    """按 ``shapePath``（防重名 + 支持 GroupShape）建立精准查找表，并保留坐标兜底。"""
    by_path: dict[tuple[int, ...], Any] = {}
    all_leaves: list[tuple[tuple[int, ...], Any, tuple[float, float, float, float]]] = []
    for path, sh, box in template_index.iter_shapes_recursive(slide.shapes):
        by_path[path] = sh
        all_leaves.append((path, sh, box))
    return by_path, all_leaves


def _locate_slot_shape(slot: dict[str, Any], by_path: dict[tuple[int, ...], Any], all_leaves, used_paths: set[tuple[int, ...]]):
    sp = slot.get("shapePath")
    if isinstance(sp, list) and sp:
        key = tuple(int(i) for i in sp)
        sh = by_path.get(key)
        if sh is not None and key not in used_paths:
            used_paths.add(key)
            return sh
    # 兼容旧版未写 shapePath 的索引：按名称 + 最近几何坐标匹配
    want_name = slot.get("shape") or ""
    wx, wy = float(slot.get("xPt") or 0.0), float(slot.get("yPt") or 0.0)
    best = None
    best_dist = 1e9
    for path, sh, box in all_leaves:
        if path in used_paths:
            continue
        if want_name and (sh.name or "") != want_name:
            continue
        dist = abs(box[0] - wx) + abs(box[1] - wy)
        if dist < best_dist:
            best_dist = dist
            best = (path, sh)
    if best is not None:
        used_paths.add(best[0])
        return best[1]
    return None


def _bind_cloned_slide(
    slide,
    slide_meta: dict[str, Any],
    page: dict[str, Any],
    theme: dict[str, Any],
    brief_dir: str,
    build_dir: str,
    warning_log,
    page_no: int,
    brief_page: int,
    total_pages: int,
    slide_w_pt: float = 960.0,
    slide_h_pt: float = 540.0,
) -> tuple[bool, str]:
    """把 brief 的一页内容填进克隆出的模板页；返回 (overflow_fallback, reason)。"""
    by_path, all_leaves = _build_shape_lookup(slide)
    used_paths: set[tuple[int, ...]] = set()
    text_slots = list(slide_meta.get("textSlots") or [])
    image_slots = list(slide_meta.get("imageSlots") or [])

    title_txt = str(page.get("title") or "").strip()
    sub_txt = str(page.get("subtitle") or page.get("lead") or page.get("author") or page.get("attribution") or "").strip()
    kicker_txt = str(page.get("kicker") or page.get("section") or page.get("tag") or "").strip()
    num_txt = str(page.get("number") or page.get("value") or "").strip()
    struct_items = _extract_structured_items(page)

    overflow_hit = False
    overflow_detail = ""
    head_slots = [s for s in text_slots if s["role"].endswith("_head")]
    flat_item_slots = [s for s in text_slots if s["role"].startswith("item_") and not s["role"].endswith(("_head", "_body"))]
    is_paired = len(head_slots) >= 2

    # 1) 成对 (item_i_head, item_i_body) 预处理：若条目超过对数，把多余项合并到最后一对的 body
    paired_data: list[dict[str, str]] = []
    if is_paired:
        n_pairs = len(head_slots)
        if len(struct_items) <= n_pairs:
            paired_data = list(struct_items)
        else:
            paired_data = list(struct_items[: n_pairs - 1])
            tail_first = dict(struct_items[n_pairs - 1])
            extra = "\n".join(_format_flat_item(x) for x in struct_items[n_pairs:])
            tail_first["body"] = f"{tail_first['body']}\n{extra}".strip() if tail_first.get("body") else extra
            paired_data.append(tail_first)

    # 2) 单层 item_i 预处理
    flat_texts: list[str] = []
    if not is_paired:
        all_flat = [_format_flat_item(x) for x in struct_items]
        if flat_item_slots:
            n_slots = len(flat_item_slots)
            if len(all_flat) <= n_slots:
                flat_texts = all_flat
            else:
                flat_texts = all_flat[: n_slots - 1] + ["\n".join(all_flat[n_slots - 1 :])]
        elif all_flat and not sub_txt:
            sub_txt = "\n".join(all_flat)

    used_flat_idx = 0
    for slot in text_slots:
        sh = _locate_slot_shape(slot, by_path, all_leaves, used_paths)
        if sh is None or not sh.has_text_frame:
            continue
        role = slot.get("role") or ""
        if role == "page_num":
            # 与引擎页保持一致：使用 brief_page（原简报页码），适配 --pages 局部预览
            _fill_text_shape(sh, f"{brief_page} / {total_pages}", theme, min_pt=7.5)
            continue
        if role == "footer":
            # 清理模板作者自带页脚水印；若简报声明了 footnote 则回填用户脚注
            if page.get("footnote"):
                _fill_text_shape(sh, str(page["footnote"]), theme, min_pt=7.5)
            else:
                _remove_shape(sh)
            continue
        if role == "title":
            if title_txt:
                headroom = _title_vertical_headroom_pt(sh, all_leaves, slide_w_pt, slide_h_pt)
                if _fill_text_shape(sh, title_txt, theme, is_title=True, min_pt=14.0, max_expand_pt=headroom):
                    overflow_hit = True
                    overflow_detail = f"title({slot.get('shape')})"
            else:
                _remove_shape(sh)
        elif role == "kicker":
            if kicker_txt:
                _fill_text_shape(sh, kicker_txt, theme, min_pt=8.5)
            else:
                _remove_shape(sh)
        elif role == "subtitle":
            if sub_txt:
                if _fill_text_shape(sh, sub_txt, theme, min_pt=10.0):
                    overflow_hit = True
                    overflow_detail = f"subtitle({slot.get('shape')})"
            else:
                _remove_shape(sh)
        elif role.startswith("number_"):
            idx_n = int(role.split("_")[1]) if "_" in role and role.split("_")[1].isdigit() else 0
            if idx_n == 0 and num_txt:
                _fill_text_shape(sh, num_txt, theme, is_title=True, min_pt=18.0)
            elif page.get("archetype") in ("section", "agenda", "steps", "process", "timeline", "bullets"):
                item_cnt = len(paired_data) if is_paired else (len(flat_texts) or len(struct_items))
                if item_cnt > 0 and idx_n >= item_cnt and page.get("archetype") != "section":
                    _remove_shape(sh)
                else:
                    _fill_text_shape(sh, f"{idx_n + 1:02d}", theme, is_title=True, min_pt=14.0)
            else:
                _remove_shape(sh)
        elif role.endswith("_head") and is_paired:
            parts = role.split("_")
            idx_p = int(parts[1]) if len(parts) >= 2 and parts[1].isdigit() else -1
            if 0 <= idx_p < len(paired_data):
                it = paired_data[idx_p]
                head_val = it["head"] or it["body"]
                if _fill_text_shape(sh, head_val, theme, is_title=False, min_pt=10.5):
                    overflow_hit = True
                    overflow_detail = f"item_head({slot.get('shape')})"
            else:
                _remove_shape(sh)
        elif role.endswith("_body") and is_paired:
            parts = role.split("_")
            idx_p = int(parts[1]) if len(parts) >= 2 and parts[1].isdigit() else -1
            if 0 <= idx_p < len(paired_data):
                it = paired_data[idx_p]
                body_val = it["body"] if it["head"] else ""
                if body_val:
                    if _fill_text_shape(sh, body_val, theme, is_title=False, min_pt=9.5):
                        overflow_hit = True
                        overflow_detail = f"item_body({slot.get('shape')})"
                else:
                    _remove_shape(sh)
            else:
                _remove_shape(sh)
        elif role.startswith("item_"):
            if used_flat_idx < len(flat_texts):
                txt = flat_texts[used_flat_idx]
                used_flat_idx += 1
                if _fill_text_shape(sh, txt, theme, min_pt=9.5):
                    overflow_hit = True
                    overflow_detail = f"item({slot.get('shape')})"
            else:
                _remove_shape(sh)

    if overflow_hit:
        return True, overflow_detail

    has_any_body_slot = is_paired or bool(flat_item_slots) or any(s.get("role") == "subtitle" for s in text_slots)
    if struct_items and not has_any_body_slot:
        return True, "no_body_slot"

    # 替换内容照片槽（photo_slot）；保留 decor_art；多余未替换的照片槽直接移除避免残留模板人物照
    img_specs = _page_image_specs(page)
    photo_slots = sorted(
        [s for s in image_slots if s.get("kind") == "photo_slot"],
        key=lambda s: float(s.get("areaRatio") or 0.0),
        reverse=True,
    )
    if photo_slots:
        for idx_img, pslot in enumerate(photo_slots):
            sh = _locate_slot_shape(pslot, by_path, all_leaves, used_paths)
            if sh is None:
                continue
            if idx_img < len(img_specs):
                cbox = (
                    float(pslot.get("xPt") or 0.0),
                    float(pslot.get("yPt") or 0.0),
                    float(pslot.get("wPt") or 0.0),
                    float(pslot.get("hPt") or 0.0),
                ) if (pslot.get("wPt") and pslot.get("hPt")) else None
                _replace_image_in_shape(
                    slide, sh, img_specs[idx_img], brief_dir, build_dir,
                    theme, warning_log, page_no, brief_page,
                    canvas_box=cbox,
                )
            else:
                _remove_shape(sh)

    return False, ""


def _name_cloned_slide_shapes(slide, page_no: int, brief_page: int, W_pt: float, H_pt: float, kind: str) -> list[dict[str, Any]]:
    """使用 retrofit/inventory.py 的分类逻辑给克隆页形状赋予标准角色名，返回 pt 单位清单项。"""
    W_in, H_in = W_pt / 72.0, H_pt / 72.0
    page_area = units.page_area_in2(W_pt, H_pt)
    shapes, boxes, roles = retrofit_inv.classify_all(slide, W_in, H_in)

    containers = [i for i, (r, _, _) in enumerate(roles) if r == "r"]
    unit_names: dict[int, str] = {}
    for i, (role, _, rkind) in enumerate(roles):
        b = boxes[i]
        cx, cy = b[0] + b[2] / 2.0, b[1] + b[3] / 2.0
        owner = None
        for ci in containers:
            if ci == i:
                continue
            X, Y, Wd, Ht = boxes[ci]
            if role == "r" and (Wd * Ht <= b[2] * b[3]):
                continue
            if ci > i and role != "r":
                continue
            if X - 0.02 <= cx <= X + Wd + 0.02 and Y - 0.02 <= cy <= Y + Ht + 0.02:
                if owner is None or Wd * Ht < owner[0]:
                    owner = (Wd * Ht, ci)
        if role == "r":
            unit_names[i] = f"card{owner[1]}" if owner is not None else f"card{i}"
        elif owner is not None:
            unit_names[i] = f"card{owner[1]}"
        elif rkind == "title":
            unit_names[i] = "title"

    counters: Counter = Counter()
    seq = 0
    used: set[str] = set()
    entries: list[dict[str, Any]] = []
    for i, sh in enumerate(shapes):
        role, comp, _ = roles[i]
        counters[f"{role}_{comp}"] += 1
        n = counters[f"{role}_{comp}"]
        seq += 1
        orig_name = sh.name or ""
        if re.match(r"^(?:a_bg|c_(?:fig|svg|tbl)\d*)_ph\d*(?:_t)?$", orig_name) and orig_name not in used:
            name = orig_name
        elif comp == "page":
            name = "p_page" if page_no == 1 else f"p_page{brief_page}"
        elif comp in retrofit_inv.CANON and n == 1:
            name = f"{role}_{comp}"
        else:
            name = f"{role}_{comp}{seq}"
        while name in used:
            name += "x"
        used.add(name)
        sh.name = name

        x_in, y_in, w_in, h_in = boxes[i]
        x_pt, y_pt, w_pt, h_pt = x_in * 72.0, y_in * 72.0, w_in * 72.0, h_in * 72.0
        parsed = semantics.parse_shape(name, kind)
        item = {
            "name": name,
            "role": role,
            "type": str(sh.shape_type),
            "x": round(x_pt, 1),
            "y": round(y_pt, 1),
            "w": round(w_pt, 1),
            "h": round(h_pt, 1),
            "comp": parsed["comp"],
            "unit": unit_names.get(i) or parsed["unit"],
        }
        ratio = units.area_ratio(w_in, h_in, page_area)
        if ratio <= units.AREA_SANITY_MAX:
            item["area"] = round(ratio, 4)
        if sh.has_text_frame and sh.text_frame.text.strip():
            item["text"] = sh.text_frame.text.strip()[:60]
        entries.append(item)
    return entries


# ---------------------------------------------------------------- 主构建入口

def _print_routing_summary(rendered_records: list[dict[str, Any]], fallbacks: list[dict[str, Any]]) -> None:
    fb_by_page = {int(f.get("briefPage") or 0): f for f in fallbacks}
    print("\n--- 方案 B 三路混合页面路由摘要 ---")
    for rec in rendered_records:
        bp = rec["briefPage"]
        kind = rec["kind"]
        if rec["mode"] == "template":
            print(f"  p{bp:02d} [{kind:<9}] → 模板原页 #{rec['templateSlide']}")
        elif rec["mode"] == "svg":
            print(f"  p{bp:02d} [{kind:<9}] → SVG 原生矢量编译（DrawingML）")
        else:
            fb = fb_by_page.get(bp)
            if fb:
                hint = "（补配图即可启用模板含图版式）" if fb.get("reason") == "no_nophoto_slide" else ""
                print(f"  p{bp:02d} [{kind:<9}] → 引擎回退（{fb.get('code')}: {fb.get('reason')}）{hint}")
            else:
                print(f"  p{bp:02d} [{kind:<9}] → 引擎绘制（数据/图表/表格页或显式 engine）")


def _rgb_dist(h1: str, h2: str) -> float:
    a = str(h1 or "").lstrip("#").upper()
    b = str(h2 or "").lstrip("#").upper()
    if len(a) != 6 or len(b) != 6:
        return 999.0
    try:
        r1, g1, b1 = int(a[0:2], 16), int(a[2:4], 16), int(a[4:6], 16)
        r2, g2, b2 = int(b[0:2], 16), int(b[2:4], 16), int(b[4:6], 16)
    except ValueError:
        return 999.0
    return math.sqrt((r1 - r2) ** 2 + (g1 - g2) ** 2 + (b1 - b2) ** 2)


def _apply_brand_to_presentation_theme(prs: Presentation, brand_theme: dict[str, Any]) -> int:
    """Brand/Layout 解耦：改写母版主题包中的 <a:clrScheme> 与 <a:fontScheme>。"""
    c = brand_theme.get("colors") or {}
    f = brand_theme.get("fonts") or {}
    color_slots = {
        "dk1": str(c.get("text", "1E293B")).lstrip("#").upper(),
        "lt1": str(c.get("bg", "FFFFFF")).lstrip("#").upper(),
        "dk2": str(c.get("block", c.get("text", "1E293B"))).lstrip("#").upper(),
        "lt2": str(c.get("panel", "F4F5F7")).lstrip("#").upper(),
        "accent1": str(c.get("accent", "2563EB")).lstrip("#").upper(),
        "accent2": str(c.get("accent2", c.get("accent", "1D4ED8"))).lstrip("#").upper(),
        "accent3": str(c.get("accent3", c.get("accent2", "0EA5E9"))).lstrip("#").upper(),
        "accent4": str(c.get("warn", "D97706")).lstrip("#").upper(),
        "accent5": str(c.get("muted", "64748B")).lstrip("#").upper(),
        "accent6": str(c.get("hair") or c.get("line") or "CBD5E1").lstrip("#").upper(),
        "hlink": str(c.get("accent", "2563EB")).lstrip("#").upper(),
        "folHlink": str(c.get("muted", "64748B")).lstrip("#").upper(),
    }
    head_latin = str(f.get("head_latin") or f.get("latin") or "Segoe UI")
    body_latin = str(f.get("latin") or "Segoe UI")
    head_cjk = str(f.get("head_cjk") or f.get("cjk") or "Noto Sans SC")
    body_cjk = str(f.get("cjk") or "Noto Sans SC")

    updated = 0
    seen_parts = set()
    for master in prs.slide_masters:
        # 规范化母版 <p:clrMap> 为标准 bg1=lt1 / tx1=dk1 / bg2=lt2 / tx2=dk2，
        # 防止深色母版（原 bg1=dk1, tx1=lt1）套品牌主题后背景与文字反相。
        clr_map = master._element.find(qn("p:clrMap"))
        if clr_map is not None:
            clr_map.set("bg1", "lt1")
            clr_map.set("tx1", "dk1")
            clr_map.set("bg2", "lt2")
            clr_map.set("tx2", "dk2")
        for rel in master.part.rels.values():
            if not (rel.reltype or "").endswith("/theme"):
                continue
            part = rel.target_part
            if part in seen_parts:
                continue
            seen_parts.add(part)
            try:
                root = etree.fromstring(part.blob)
            except Exception:
                continue
            clr_scheme = root.find(".//" + qn("a:clrScheme"))
            if clr_scheme is not None:
                for slot_name, hex_val in color_slots.items():
                    slot_el = clr_scheme.find(qn(f"a:{slot_name}"))
                    if slot_el is None:
                        continue
                    for ch in list(slot_el):
                        slot_el.remove(ch)
                    srgb = etree.SubElement(slot_el, qn("a:srgbClr"))
                    srgb.set("val", hex_val)
            font_scheme = root.find(".//" + qn("a:fontScheme"))
            if font_scheme is not None:
                for sec_tag, lat_tf, cjk_tf in (
                    ("a:majorFont", head_latin, head_cjk),
                    ("a:minorFont", body_latin, body_cjk),
                ):
                    sec_el = font_scheme.find(qn(sec_tag))
                    if sec_el is None:
                        continue
                    lat_el = sec_el.find(qn("a:latin"))
                    if lat_el is not None:
                        lat_el.set("typeface", lat_tf)
                    ea_el = sec_el.find(qn("a:ea"))
                    if ea_el is None:
                        ea_el = etree.Element(qn("a:ea"))
                        deckkit.insert_ooxml_ordered(
                            sec_el,
                            ea_el,
                            ("a:latin", "a:ea", "a:cs", "a:font", "a:extLst"),
                        )
                    ea_el.set("typeface", cjk_tf)
                    # PowerPoint 对中文优先读取 <a:font script="Hans"/"Hant">，同步刷新
                    for font_el in sec_el.findall(qn("a:font")):
                        if font_el.get("script") in ("Hans", "Hant"):
                            font_el.set("typeface", cjk_tf)
            part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            updated += 1
    return updated


def _remap_cloned_slide_brand_colors(slide, src_theme: dict[str, Any], brand_theme: dict[str, Any]) -> None:
    """将克隆模板页上的显式 sRGB 强调/面板/文字色分区重映射到品牌主题色，并保留标题字体层级。"""
    sc = src_theme.get("colors") or {}
    bc = brand_theme.get("colors") or {}
    bf = brand_theme.get("fonts") or {}

    def _pair(k_src: str, k_dst: str, fallback: str = "") -> tuple[str, str] | None:
        a = str(sc.get(k_src, "")).lstrip("#").upper()
        b = str(bc.get(k_dst, bc.get(fallback, ""))).lstrip("#").upper()
        if len(a) == 6 and len(b) == 6 and a != b:
            return (a, b)
        return None

    fill_anchors = [p for p in (
        _pair("accent", "accent"),
        _pair("accent2", "accent2", "accent"),
        _pair("panel", "panel"),
        _pair("bg", "bg"),
    ) if p is not None]

    text_anchors = [p for p in (
        _pair("accent", "accent"),
        _pair("accent2", "accent2", "accent"),
        _pair("text", "text"),
        _pair("muted", "muted", "text"),
    ) if p is not None]

    def _is_inside_text_rpr(el) -> bool:
        cur = el.getparent()
        while cur is not None:
            local = cur.tag.rsplit("}", 1)[-1]
            if local in ("rPr", "defRPr", "endParaRPr"):
                return True
            if local in ("spPr", "bgPr", "tcPr"):
                return False
            cur = cur.getparent()
        return False

    def _remap_hex(val: str, anchors: list[tuple[str, str]]) -> str | None:
        best_pair = None
        best_dist = 46.0
        for src_hex, dst_hex in anchors:
            d = _rgb_dist(val, src_hex)
            if d < best_dist:
                best_dist = d
                best_pair = dst_hex
        return best_pair

    brand_bg = str(bc.get("bg", "FFFFFF")).lstrip("#").upper()
    brand_text = str(bc.get("text", "1E293B")).lstrip("#").upper()
    brand_muted = str(bc.get("muted", brand_text)).lstrip("#").upper()
    src_dark = deckkit.hex_luma(str(sc.get("bg", "FFFFFF"))) < 128.0
    dst_dark = deckkit.hex_luma(brand_bg) < 128.0
    polarity_flipped = (src_dark != dst_dark)

    for srgb in slide._element.iter(qn("a:srgbClr")):
        val = (srgb.get("val") or "").lstrip("#").upper()
        if len(val) != 6:
            continue
        in_text = _is_inside_text_rpr(srgb)
        if in_text:
            # 保护深色按钮/底板上的纯白文字，绝不用 bg 覆盖文字颜色
            mapped = _remap_hex(val, text_anchors)
            if mapped:
                srgb.set("val", mapped)
            elif polarity_flipped:
                # 浅模配深品牌或深模配浅品牌时，兜底处理 RGB 距离 >46 但同极性的中性灰文字
                luma = deckkit.hex_luma(val)
                r, g, b = int(val[0:2], 16), int(val[2:4], 16), int(val[4:6], 16)
                is_neutral = (max(r, g, b) - min(r, g, b)) <= 36
                if is_neutral:
                    if dst_dark and luma < 120.0:
                        srgb.set("val", brand_text if luma < 70.0 else brand_muted)
                    elif (not dst_dark) and luma > 165.0:
                        srgb.set("val", brand_text if luma > 210.0 else brand_muted)
        else:
            mapped = _remap_hex(val, fill_anchors)
            if mapped:
                srgb.set("val", mapped)

    body_cjk = str(bf.get("cjk") or "Noto Sans SC")
    body_latin = str(bf.get("latin") or "Segoe UI")
    head_cjk = str(bf.get("head_cjk") or body_cjk)
    head_latin = str(bf.get("head_latin") or body_latin)
    for rpr in slide._element.iter(qn("a:rPr")):
        try:
            sz_val = int(rpr.get("sz") or 0)
        except ValueError:
            sz_val = 0
        is_heading = sz_val >= 2000  # >= 20pt 视为标题层级，保留 head_* 字体
        cjk_tf = head_cjk if is_heading else body_cjk
        lat_tf = head_latin if is_heading else body_latin
        ea = rpr.find(qn("a:ea"))
        if ea is not None:
            ea.set("typeface", cjk_tf)
        lat = rpr.find(qn("a:latin"))
        if lat is not None:
            lat.set("typeface", lat_tf)


def build_hybrid(
    brief_path: str,
    out_path: str,
    template_id: str,
    *,
    template_home: str | None = None,
    theme_override: str | None = None,
    brand_theme: str | None = None,
    pages_filter: list[str] | None = None,
    clone_engine: str = "ooxml",
    content_lint: dict[str, Any] | None = None,
) -> str:
    """方案 B 混合编排构建入口，供 ``build_deck.py --template-id`` 调用。"""
    import build_deck

    warning_log = build_deck.WarningLog()
    if not os.path.isfile(brief_path):
        raise SystemExit(f"简报不存在：{os.path.abspath(brief_path)}")
    brief = build_deck.load_json(brief_path)
    brief_dir = os.path.dirname(os.path.abspath(brief_path))
    out_abs = os.path.abspath(out_path)
    build_dir = os.path.join(os.path.dirname(out_abs), "build")
    inventory_path = os.path.join(build_dir, "deck_shapes.json")

    tdir = resolve_template_dir(template_id, template_home)
    tpl_pptx = os.path.join(tdir, "template.pptx")
    idx_path = os.path.join(tdir, "template_index.json")
    theme_path = os.path.join(tdir, "theme.json")
    meta_path = os.path.join(tdir, "meta.json")

    safeio.require_distinct([
        (brief_path, out_abs),
        (tpl_pptx, out_abs),
        (inventory_path, out_abs),
        (inventory_path, brief_path),
    ], context="template_bind 路径冲突")

    # 建页前硬拦截：拒绝整页位图 / 非原生可编辑模板（已建索引且 sha256 一致时走快速路径跳过二次全量扫描）
    meta_pre = build_deck.load_json(meta_path) if os.path.isfile(meta_path) else {}
    idx_pre = build_deck.load_json(idx_path) if os.path.isfile(idx_path) else None
    skip_rescan = False
    if idx_pre and isinstance(meta_pre, dict) and meta_pre.get("sha256"):
        try:
            import hashlib
            h = hashlib.sha256()
            with open(tpl_pptx, "rb") as fh_sha:
                for chunk in iter(lambda: fh_sha.read(65536), b""):
                    h.update(chunk)
            if (
                h.hexdigest() == str(meta_pre.get("sha256"))
                and not idx_pre.get("isFlattenedTemplate")
                and idx_pre.get("hasUnauthorizedNotice") is False
                and len(idx_pre.get("slides") or []) >= MIN_TEMPLATE_SLIDES
                and int(idx_pre.get("editableSlideCount") or 0) > 0
                and float(idx_pre.get("editableRatio") or 0.0) >= MIN_EDITABLE_SLIDE_RATIO
            ):
                skip_rescan = True
        except OSError:
            skip_rescan = False
    if not skip_rescan:
        assert_editable_pptx(tpl_pptx, label=template_id)

    if not os.path.isfile(idx_path) or not os.path.isfile(theme_path):
        print(f"[bind] 模板 {template_id} 缺少索引，自动执行一次 template_index …")
        template_index.index_template_dir(tdir, template_id=template_id, skip_render=True)

    idx_data = build_deck.load_json(idx_path)
    if (
        idx_data.get("isFlattenedTemplate")
        or idx_data.get("hasUnauthorizedNotice")
        or len(idx_data.get("slides") or []) < MIN_TEMPLATE_SLIDES
        or int(idx_data.get("editableSlideCount") or 0) == 0
        or (idx_data.get("editableRatio") is not None and float(idx_data["editableRatio"]) < MIN_EDITABLE_SLIDE_RATIO)
    ):
        raise NonEditableTemplateError(
            f"拒绝使用非原生可编辑或无效模板 {template_id!r}（slides={len(idx_data.get('slides') or [])}，"
            f"editableSlideCount={idx_data.get('editableSlideCount')}，"
            f"editableRatio={idx_data.get('editableRatio')}）。本技能禁止使用位图色板、单页或受限提示模板。"
        )
    meta = build_deck.load_json(meta_path) if os.path.isfile(meta_path) else {}
    src_theme = build_deck.normalize_theme(build_deck.load_json(theme_path))
    eff_brand = brand_theme or brief.get("brandTheme")
    brand_wcag_ok = None
    if eff_brand:
        theme, _ = build_deck.resolve_theme(eff_brand, brief_dir, warning_log=warning_log)
        brand_wcag_ok, _wcag_msgs = theme_lint.lint_theme_dict(theme)
        print(f"[brand] Brand/Layout 解耦：template={template_id} + brand={eff_brand} (WCAG={'PASS' if brand_wcag_ok else 'WARN'})")
    elif theme_override:
        theme, _ = build_deck.resolve_theme(theme_override, brief_dir, warning_log=warning_log)
    else:
        theme = src_theme

    os.makedirs(build_dir, exist_ok=True)
    all_pages = list(enumerate(brief.get("pages", []), 1))
    if not all_pages:
        raise SystemExit("简报的 pages 为空：至少需要一页。")
    sections = build_deck.collect_sections(all_pages)
    total_pages = len(all_pages)
    numbered_pages = all_pages
    if pages_filter:
        wanted = {int(x) for x in pages_filter if str(x).strip()}
        numbered_pages = [(i, p) for i, p in all_pages if i in wanted]
        if not numbered_pages:
            raise SystemExit(f"--pages 没有匹配到任何页：{sorted(wanted)}")

    attribution = str(meta.get("attribution") or "").strip()
    if attribution and brief.get("attribution", "footer") != "none":
        last_idx, last_page = numbered_pages[-1]
        if last_idx == total_pages:
            last_copy = dict(last_page)
            prev_fn = str(last_copy.get("footnote") or "").strip()
            if attribution not in prev_fn:
                last_copy["footnote"] = f"{prev_fn}  |  {attribution}" if prev_fn else attribution
            numbered_pages[-1] = (last_idx, last_copy)

    plan_items: list[dict[str, Any]] = []
    used_counts: Counter = Counter()
    last_sno: int | None = None
    fallbacks: list[dict[str, Any]] = []

    for brief_page_no, page in numbered_pages:
        src_mode = _route_page_source(page)
        kind = "svg" if src_mode == "svg" else str(page.get("archetype") or "bullets")
        if kind not in archetypes.REGISTRY:
            raise SystemExit(f"未知版式 {kind!r}；可用：{', '.join(sorted(archetypes.REGISTRY))}")
        chosen_meta = None
        if src_mode == "template":
            chosen_meta, reason = _pick_template_slide(page, idx_data, used_counts, last_sno)
            if chosen_meta is None:
                src_mode = "engine"
                fallbacks.append({
                    "briefPage": brief_page_no,
                    "archetype": kind,
                    "code": "TEMPLATE_FALLBACK",
                    "reason": reason,
                    "action": "engine",
                })
            else:
                sno = int(chosen_meta["slide"])
                used_counts[sno] += 1
                last_sno = sno
        plan_items.append({
            "briefPage": brief_page_no,
            "page": page,
            "kind": kind,
            "mode": src_mode,
            "slideMeta": chosen_meta,
        })

    com_temp = None
    if clone_engine == "com":
        tpl_snos = [int(it["slideMeta"]["slide"]) for it in plan_items if it["mode"] == "template"]
        if tpl_snos:
            com_temp = os.path.join(build_dir, "_com_cloned_base.pptx")
            _prepare_com_cloned_deck(tpl_pptx, tpl_snos, com_temp)
            prs = Presentation(com_temp)
            orig_count = 0
        else:
            prs = Presentation(tpl_pptx)
            orig_count = len(prs.slides)
    else:
        prs = Presentation(tpl_pptx)
        orig_count = len(prs.slides)

    W = prs.slide_width / PT_EMU
    H = prs.slide_height / PT_EMU
    ref = theme.get("reference_size", [960, 540])
    canvas_scale = min(W / float(ref[0]), H / float(ref[1]))
    margin = round(float(theme.get("geometry", {}).get("margin_pt", 48)) * canvas_scale, 1)

    blank_idx = int(idx_data.get("blankLayoutIndex") or 0)
    eng_layout = prs.slide_layouts[blank_idx] if 0 <= blank_idx < len(prs.slide_layouts) else build_deck.blank_layout(prs)

    bmeta = brief.get("meta") or {}
    if bmeta.get("title"):
        prs.core_properties.title = bmeta["title"]
    if bmeta.get("subject"):
        prs.core_properties.subject = bmeta["subject"]
    if bmeta.get("author"):
        prs.core_properties.author = bmeta["author"]

    # 从模板内容页提取可复用的原生 <p:bg> 底纹，避免引擎页与模板页风格割裂
    if eff_brand:
        _apply_brand_to_presentation_theme(prs, theme)
    brand_polarity_flipped = bool(
        eff_brand
        and (
            (deckkit.hex_luma((src_theme.get("colors") or {}).get("bg", "FFFFFF")) < 128.0)
            != (deckkit.hex_luma((theme.get("colors") or {}).get("bg", "FFFFFF")) < 128.0)
        )
    )
    if clone_engine == "com" and com_temp:
        tpl_bg_prs = Presentation(tpl_pptx)
        tpl_bg_part, tpl_bg_el = _pick_template_content_bg_source(tpl_bg_prs, idx_data, theme=theme)
    else:
        tpl_bg_part, tpl_bg_el = _pick_template_content_bg_source(prs, idx_data, theme=theme)

    def _draw_engine_slide(page: dict[str, Any], kind: str, out_page: int, brief_page_no: int):
        slide = prs.slides.add_slide(eng_layout)
        build_deck.strip_placeholders(slide)
        slide._element.set("showMasterSp", "0")
        deckkit.set_slide_bg(slide, theme["colors"]["bg"])
        inherited_blob = None
        is_svg_none = (kind == "svg" and str(page.get("chrome", "furniture")).strip().lower() == "none")
        default_inherit = False if (is_svg_none or brand_polarity_flipped) else brief.get("inherit_template_bg", True)
        inherit_bg = (
            page.get("inherit_template_bg", default_inherit) is not False
            and "bg_image" not in page
            and tpl_bg_part is not None
            and tpl_bg_el is not None
        )
        if inherit_bg:
            inherited_blob = _copy_bg_element_with_rels(tpl_bg_part, tpl_bg_el, slide)
        ctx = build_deck.Ctx(
            slide, theme, brief, brief_dir, build_dir, W, H, margin,
            warning_log=warning_log, page_no=out_page, brief_page=brief_page_no,
        )
        if inherited_blob is not None:
            ctx.set_native_bg_source(inherited_blob)
        archetypes.REGISTRY[kind](ctx, page)
        build_deck.add_furniture(ctx, page, brief_page_no, total_pages, sections=sections)
        if page.get("notes"):
            deckkit.set_slide_notes(slide, page["notes"])
        return slide, ctx

    rendered_records: list[dict[str, Any]] = []
    com_cursor = 0
    for out_page, item in enumerate(plan_items, 1):
        page = item["page"]
        kind = item["kind"]
        brief_page_no = item["briefPage"]
        mode = item["mode"]
        ctx_meta = None

        if mode == "template":
            smeta = item["slideMeta"]
            if clone_engine == "com" and com_temp:
                slide = prs.slides[com_cursor]
                com_cursor += 1
            else:
                src_slide = prs.slides[int(smeta["slide"]) - 1]
                # 含内嵌图表/SmartArt 的源页在 OOXML 浅克隆时会多页共享可变 OPC part，改走引擎绘制
                has_mutable_part = any(
                    any((rel.reltype or "").endswith(bad_rt) for bad_rt in _UNCLONABLE_MUTABLE_REL_TYPES)
                    for rel in src_slide.part.rels.values()
                )
                if has_mutable_part:
                    slide, ctx_meta = _draw_engine_slide(page, kind, out_page, brief_page_no)
                    mode = "engine"
                    fallbacks.append({
                        "page": out_page,
                        "briefPage": brief_page_no,
                        "archetype": kind,
                        "code": "MUTABLE_PART_FALLBACK",
                        "reason": "模板原页含内嵌图表/SmartArt 不可安全多页共享",
                        "action": "engine",
                    })
                    rendered_records.append({
                        "outPage": out_page,
                        "briefPage": brief_page_no,
                        "kind": kind,
                        "mode": mode,
                        "templateSlide": None,
                        "slide": slide,
                        "unitOverrides": dict(ctx_meta.shape_unit_overrides) if ctx_meta else {},
                        "chartModes": dict(ctx_meta.chart_modes) if ctx_meta else {},
                    })
                    continue
                slide = _clone_slide_ooxml(prs, src_slide)

            overflow, detail = _bind_cloned_slide(
                slide, smeta, page, theme, brief_dir, build_dir,
                warning_log, out_page, brief_page_no, total_pages,
                slide_w_pt=W, slide_h_pt=H,
            )
            if overflow:
                cur_idx0 = (com_cursor - 1) if (clone_engine == "com" and com_temp) else (len(prs.slides) - 1)
                _remove_slide_by_index(prs, cur_idx0)
                if clone_engine == "com" and com_temp:
                    com_cursor -= 1
                slide, ctx_meta = _draw_engine_slide(page, kind, out_page, brief_page_no)
                mode = "engine"
                fallbacks.append({
                    "page": out_page,
                    "briefPage": brief_page_no,
                    "archetype": kind,
                    "code": "OVERFLOW_FALLBACK",
                    "reason": f"模板槽位溢出({detail})",
                    "action": "engine",
                })
            else:
                if page.get("footnote"):
                    fn_txt = str(page["footnote"]).strip()
                    has_fn = any(
                        sh.has_text_frame and fn_txt[:12] in sh.text_frame.text
                        for _, sh, _ in template_index.iter_shapes_recursive(slide.shapes)
                    )
                    if fn_txt and not has_fn:
                        bg_hex = str((theme.get("colors") or {}).get("bg", "FFFFFF")).lstrip("#")
                        fn_col = (theme.get("colors") or {}).get("dim") or (theme.get("colors") or {}).get("muted") or "666666"
                        if abs(deckkit.hex_luma(fn_col) - deckkit.hex_luma(bg_hex)) < 45.0:
                            fn_col = deckkit.contrast_fg(bg_hex, theme)
                        deckkit.add_text(
                            slide, (0.04 * W, 0.945 * H, 0.84 * W, 0.035 * H),
                            fn_txt, theme,
                            name="f_note", size=max(6.0, round(7.5 * canvas_scale, 1)),
                            color=fn_col, fit=False,
                        )
                if page.get("notes"):
                    deckkit.set_slide_notes(slide, page["notes"])
                if eff_brand:
                    _remap_cloned_slide_brand_colors(slide, src_theme, theme)
        elif mode == "svg":
            slide, ctx_meta = _draw_engine_slide(page, "svg", out_page, brief_page_no)
            kind = "svg"
        else:
            slide, ctx_meta = _draw_engine_slide(page, kind, out_page, brief_page_no)

        rendered_records.append({
            "outPage": out_page,
            "briefPage": brief_page_no,
            "kind": kind,
            "mode": mode,
            "templateSlide": int(item["slideMeta"]["slide"]) if (mode == "template" and item["slideMeta"]) else None,
            "slide": slide,
            "unitOverrides": dict(ctx_meta.shape_unit_overrides) if ctx_meta else {},
            "chartModes": dict(ctx_meta.chart_modes) if ctx_meta else {},
        })

    for _ in range(orig_count):
        _remove_slide_by_index(prs, 0)

    if clone_engine == "com" and com_temp:
        rid_by_part = {rel.target_part: rid for rid, rel in prs.part.rels.items()}
        target_rids = [rid_by_part[rec["slide"].part] for rec in rendered_records if rec["slide"].part in rid_by_part]
        sld_ids = prs.slides._sldIdLst
        by_rid = {el.get(qn("r:id")): el for el in list(sld_ids)}
        if len(target_rids) != len(by_rid) or set(target_rids) != set(by_rid):
            raise RuntimeError(
                f"COM 克隆页序重排失败：期望 {len(rendered_records)} 页，实际 sldIdLst={len(by_rid)}"
            )
        for el in list(sld_ids):
            sld_ids.remove(el)
        for rid in target_rids:
            sld_ids.append(by_rid[rid])

    page_area = units.page_area_in2(W, H)
    inventory: dict[str, Any] = {
        "formatVersion": 2,
        "geometryUnit": "pt",
        "producer": "build_deck",
        "file": out_abs,
        "widthPt": round(W, 1),
        "heightPt": round(H, 1),
        "templateId": template_id,
        "hybridSummary": {
            "templatePages": sum(1 for r in rendered_records if r["mode"] == "template"),
            "enginePages": sum(1 for r in rendered_records if r["mode"] == "engine"),
            "svgPages": sum(1 for r in rendered_records if r["mode"] == "svg"),
            "cloneEngine": clone_engine,
            "attribution": attribution,
            "brandTheme": eff_brand,
            "brandWcagOk": brand_wcag_ok,
        },
        "fallbacks": fallbacks,
        "warnings": list(warning_log.records),
        "degraded": warning_log.degraded,
        "slides": [],
    }
    if content_lint is not None:
        inventory["contentLint"] = content_lint

    for rec in rendered_records:
        out_page = rec["outPage"]
        kind = rec["kind"]
        slide = rec["slide"]
        if rec["mode"] == "template":
            shapes_list = _name_cloned_slide_shapes(slide, out_page, rec["briefPage"], W, H, kind)
        else:
            shapes_list = []
            u_over = rec.get("unitOverrides") or {}
            c_modes = rec.get("chartModes") or {}
            for sh in slide.shapes:
                name = sh.name or ""
                role = name.split("_")[0] if "_" in name else name
                item = {
                    "name": name,
                    "role": role,
                    "type": str(sh.shape_type),
                    "x": round((sh.left or 0) / PT_EMU, 1),
                    "y": round((sh.top or 0) / PT_EMU, 1),
                    "w": round((sh.width or 0) / PT_EMU, 1),
                    "h": round((sh.height or 0) / PT_EMU, 1),
                }
                parsed = semantics.parse_shape(name, kind)
                item["comp"] = parsed["comp"]
                item["unit"] = u_over.get(name) if name in u_over else parsed["unit"]
                if name in c_modes:
                    item["chartRender"] = c_modes[name]
                item["area"] = round(units.area_ratio(
                    units.to_inches(item["w"], "pt"),
                    units.to_inches(item["h"], "pt"),
                    page_area,
                ), 4)
                if sh.has_text_frame and sh.text_frame.text.strip():
                    item["text"] = sh.text_frame.text.strip()[:60]
                shapes_list.append(item)

        inventory["slides"].append({
            "index": out_page,
            "archetype": kind,
            "briefPage": rec["briefPage"],
            "source": rec["mode"],
            "templateSlide": rec["templateSlide"],
            "shapes": shapes_list,
        })

    stage_path = out_abs + ".stage.pptx"
    deck_bytes = None
    try:
        prs.save(stage_path)
        with open(stage_path, "rb") as fh:
            deck_bytes = fh.read()
    finally:
        for p in (stage_path, com_temp):
            if p and os.path.exists(p):
                try:
                    os.remove(p)
                except OSError:
                    pass
    if not deck_bytes:
        raise RuntimeError(f"混合构建暂存文件为空：{stage_path}")

    safeio.commit_files({out_abs: deck_bytes, inventory_path: inventory}, backup_suffix=".pre-build")
    _print_routing_summary(rendered_records, fallbacks)
    summary = inventory["hybridSummary"]
    print(
        f"\n[ok] 混合构建完成：{out_abs} ({len(rendered_records)} 页："
        f"模板原页 {summary['templatePages']} + 引擎页 {summary['enginePages']} + SVG 矢量页 {summary['svgPages']}，"
        f"回退 {len(fallbacks)}，{W:.0f}x{H:.0f}pt)"
    )
    print(f"[ok] 形状清单：{inventory_path}")
    return out_abs
