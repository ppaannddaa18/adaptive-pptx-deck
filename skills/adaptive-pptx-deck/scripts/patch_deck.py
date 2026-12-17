#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""存量 PPTX 局部外科保真修改（Preserve-Edit：patch_deck.py）。

面向用户自带的既有 .pptx（如公司年报/客户定稿）：
- 仅修改 --pages 或 ops.patches[] 指定的目标页，支持：
  1) replace_text：原地文本/关键词替换（保留原有段落样式、字体大小、颜色与 <a:ea>）；
  2) replace_table：原地修改原生表格单元格文本（保留边框/填充/对齐）；
  3) replace_image：原地替换图片 blob（保留异形裁剪遮罩与坐标）；
  4) delete_shapes：删除指定形状前自动清理 <p:timing> 中对应的 <p:spTgt> 与空动画节点（红线 2）；
  5) notes：原地更新演讲者备注；
  6) replace_slide（或 --brief 模式）：用引擎/SVG 重绘该页并在 <p:sldIdLst> 原位替换。
- 未指定页面在 OOXML 级别保持原样（完整保留 SmartArt、母版、未改页动画与备注）；
- 遵循红线 1（暂存读回 + safeio 原子提交与 .pre-patch 备份）与红线 2（零悬空 <p:spTgt>）。

用法：
  python scripts/patch_deck.py --deck corp.pptx --out patched.pptx --pages 3,7 --ops patch_ops.json
  python scripts/patch_deck.py --deck corp.pptx --out patched.pptx --pages 2 --brief brief.json
"""
from __future__ import annotations

import argparse
import copy
import json
import os
import sys
import tempfile
from typing import Any

from pptx import Presentation
from pptx.oxml.ns import qn

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        _stream.reconfigure(encoding="utf-8", errors="replace")

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

import archetypes  # noqa: E402
import build_deck  # noqa: E402
import deckkit  # noqa: E402
import ooxml_utils  # noqa: E402
import safeio  # noqa: E402

PT_EMU = 12700.0


def _collect_shape_spids(shape_el) -> set[int]:
    spids: set[int] = set()
    for node in shape_el.iter(qn("p:cNvPr")):
        raw = node.get("id")
        try:
            spids.add(int(raw))
        except (TypeError, ValueError):
            continue
    return spids


def _prune_empty_timing_containers(node) -> None:
    """自底向上清理空 <p:childTnLst>/<p:tnLst>/<p:cTn>/<p:par>/<p:bldLst> 容器，最后移除空 <p:timing>。"""
    cur = node
    while cur is not None:
        parent = cur.getparent()
        tag = cur.tag.rsplit("}", 1)[-1]
        if tag == "timing":
            # 清理可能残留的空 <p:tnLst> / <p:bldLst>
            for child in list(cur):
                ctag = child.tag.rsplit("}", 1)[-1]
                if ctag in ("tnLst", "bldLst") and len(child) == 0:
                    cur.remove(child)
            # 若 timing 下完全没有行为/时间节点则整块删掉
            if cur.find(".//" + qn("p:spTgt")) is None and cur.find(".//" + qn("p:par")) is None:
                if parent is not None:
                    parent.remove(cur)
            break
        if tag in ("childTnLst", "subTnLst", "tnLst", "bldLst", "stCondLst", "endCondLst") and len(cur) == 0:
            if parent is not None:
                parent.remove(cur)
            cur = parent
            continue
        if tag == "cTn":
            # 若 cTn 下只剩空状态（既无 childTnLst 也无 subTnLst）则上推清理父 par/seq/excl
            children_tags = {c.tag.rsplit("}", 1)[-1] for c in cur}
            if not (children_tags & {"childTnLst", "subTnLst"}):
                if parent is not None and parent.tag.rsplit("}", 1)[-1] in ("par", "seq", "excl"):
                    grand = parent.getparent()
                    if grand is not None:
                        grand.remove(parent)
                    cur = grand
                    continue
        if tag in ("par", "seq", "excl", "cond") and len(cur) == 0:
            if parent is not None:
                parent.remove(cur)
            cur = parent
            continue
        break


def _remove_timing_for_spids(slide_el, spids: set[int]) -> int:
    """在删除形状前清理 slide XML 中指向 spids 的 <p:spTgt>、<p:bldLst> 及外层动画节点（红线 2）。"""
    if not spids:
        return 0
    timing = slide_el.find(qn("p:timing"))
    if timing is None:
        return 0

    removed = 0
    # 1) 清理 <p:bldLst> 中指向 spids 的构建条目（bldP / bldDgm / bldOleChart 等）
    bld_lst = timing.find(qn("p:bldLst"))
    if bld_lst is not None:
        for bld_node in list(bld_lst):
            try:
                bsid = int(bld_node.get("spid"))
            except (TypeError, ValueError):
                continue
            if bsid in spids:
                bld_lst.remove(bld_node)
                removed += 1
        if len(bld_lst) == 0:
            timing.remove(bld_lst)

    # 2) 收集所有命中目标的 <p:spTgt>
    hits = []
    for node in list(timing.iter(qn("p:spTgt"))):
        try:
            sid = int(node.get("spid"))
        except (TypeError, ValueError):
            continue
        if sid in spids:
            hits.append(node)

    for sptgt in hits:
        if sptgt.getparent() is None:
            continue
        # 向上寻找最近的行为节点、条件触发节点、媒体节点或效果包装 <p:par>
        cur = sptgt
        victim = None
        while cur is not None and cur is not timing:
            local = cur.tag.rsplit("}", 1)[-1]
            parent = cur.getparent()
            if local in ("anim", "animEffect", "animMotion", "animScale", "animRot", "animClr", "set", "cmd", "audio", "video", "cond"):
                victim = cur
                if local in ("audio", "video", "cond"):
                    break
            elif local == "par":
                # 若当前 par 里只有本 spTgt（无其他未命中的 spTgt 且无 sldTgt 等非形状目标），直接移除整颗动画效果 par 节点
                if cur.find(".//" + qn("p:sldTgt")) is not None:
                    cur = parent
                    continue
                other_spids = set()
                for t in cur.iter(qn("p:spTgt")):
                    try:
                        other_spids.add(int(t.get("spid")))
                    except (TypeError, ValueError):
                        pass
                if other_spids and other_spids <= spids:
                    victim = cur
                    if parent is not None and parent.tag.rsplit("}", 1)[-1] == "childTnLst":
                        break
            cur = parent
        if victim is not None and victim.getparent() is not None:
            v_parent = victim.getparent()
            v_parent.remove(victim)
            _prune_empty_timing_containers(v_parent)
            removed += 1
        elif sptgt.getparent() is not None:
            tgt_el = sptgt.getparent()
            t_parent = tgt_el.getparent()
            if t_parent is not None and tgt_el.tag.rsplit("}", 1)[-1] == "tgtEl":
                t_parent.remove(tgt_el)
                _prune_empty_timing_containers(t_parent)
            else:
                tgt_el.remove(sptgt)
                _prune_empty_timing_containers(tgt_el)
            removed += 1
    if timing.getparent() is not None:
        _prune_empty_timing_containers(timing)
    return removed


def _set_rpr_ea_ordered(rpr, cjk_font: str) -> None:
    """按 OOXML CT_TextCharacterProperties 顺序写入 <a:ea>（委托 ooxml_utils）。"""
    ooxml_utils.set_rpr_ea_ordered(rpr, cjk_font)


def _append_text_with_breaks(p_el, text: str, tpl_rpr, cjk_font: str | None, end_rpr) -> None:
    parts = str(text).split("\n")
    for idx, part in enumerate(parts):
        if idx > 0:
            br_el = p_el.makeelement(qn("a:br"))
            if tpl_rpr is not None:
                br_rpr = copy.deepcopy(tpl_rpr)
            else:
                br_rpr = br_el.makeelement(qn("a:rPr"))
                br_rpr.set("lang", "zh-CN")
            if cjk_font:
                _set_rpr_ea_ordered(br_rpr, cjk_font)
            br_el.append(br_rpr)
            if end_rpr is not None:
                end_rpr.addprevious(br_el)
            else:
                p_el.append(br_el)
        r_el = p_el.makeelement(qn("a:r"))
        if tpl_rpr is not None:
            rpr = copy.deepcopy(tpl_rpr)
        else:
            rpr = r_el.makeelement(qn("a:rPr"))
            rpr.set("lang", "zh-CN")
        if cjk_font:
            _set_rpr_ea_ordered(rpr, cjk_font)
        r_el.append(rpr)
        t_el = r_el.makeelement(qn("a:t"))
        t_el.text = part
        r_el.append(t_el)
        if end_rpr is not None:
            end_rpr.addprevious(r_el)
        else:
            p_el.append(r_el)


def _replace_paragraph_text_preserve(p, new_text: str, cjk_font: str | None = None) -> None:
    """原地重写单个段落的 runs，保留该段落 pPr 与首个 run 的 rPr，换行转为 <a:br/>。"""
    p_el = p._p
    tpl_rpr = None
    for r in p.runs:
        rpr = r._r.find(qn("a:rPr"))
        if rpr is not None:
            tpl_rpr = copy.deepcopy(rpr)
            break
    for tag in ("a:r", "a:fld", "a:br"):
        for child in list(p_el.findall(qn(tag))):
            p_el.remove(child)
    end_rpr = p_el.find(qn("a:endParaRPr"))
    _append_text_with_breaks(p_el, new_text, tpl_rpr, cjk_font, end_rpr)


def _iter_shapes_flat(shapes):
    for sh in shapes:
        yield sh
        if sh.shape_type == 6:  # GROUP
            try:
                yield from _iter_shapes_flat(sh.shapes)
            except Exception:
                pass


def _replace_shape_text_preserve(shape, new_text: str, cjk_font: str | None = None) -> None:
    """原地替换文本框或表格单元格文字，完整保留首段 pPr/rPr 样式与东亚字体。"""
    if hasattr(shape, "has_text_frame"):
        if not shape.has_text_frame:
            return
    elif not hasattr(shape, "text_frame"):
        return
    tf = shape.text_frame
    tx_body = tf._txBody
    tpl_ppr = None
    tpl_rpr = None
    if tf.paragraphs:
        p0 = tf.paragraphs[0]
        ppr = p0._p.find(qn("a:pPr"))
        if ppr is not None:
            tpl_ppr = copy.deepcopy(ppr)
        for r in p0.runs:
            rpr = r._r.find(qn("a:rPr"))
            if rpr is not None:
                tpl_rpr = copy.deepcopy(rpr)
                break
    for p_el in list(tx_body.findall(qn("a:p"))):
        tx_body.remove(p_el)

    lines = str(new_text).split("\n") or [""]
    for ln in lines:
        p_el = tx_body.makeelement(qn("a:p"))
        if tpl_ppr is not None:
            p_el.append(copy.deepcopy(tpl_ppr))
        r_el = p_el.makeelement(qn("a:r"))
        if tpl_rpr is not None:
            rpr = copy.deepcopy(tpl_rpr)
        else:
            rpr = r_el.makeelement(qn("a:rPr"))
            rpr.set("lang", "zh-CN")
        if cjk_font:
            _set_rpr_ea_ordered(rpr, cjk_font)
        r_el.append(rpr)
        t_el = r_el.makeelement(qn("a:t"))
        t_el.text = ln
        r_el.append(t_el)
        p_el.append(r_el)
        tx_body.append(p_el)


def _apply_inplace_ops(
    slide,
    patch: dict[str, Any],
    base_dir: str,
) -> dict[str, int]:
    """对单页执行原地修补（文本/表格/图片/删形状/备注），返回操作计数。"""
    stats = {"text": 0, "table": 0, "image": 0, "deleted": 0, "danglingRemoved": 0}
    shapes = list(_iter_shapes_flat(slide.shapes))
    by_name: dict[str, list[Any]] = {}
    for sh in shapes:
        by_name.setdefault(sh.name or "", []).append(sh)

    # 1) replace_text
    for item in patch.get("replace_text") or []:
        if not isinstance(item, dict):
            continue
        target_name = item.get("shape")
        match = item.get("match")
        new_txt = item.get("text") if "text" in item else item.get("to")
        if new_txt is None:
            continue
        new_txt = str(new_txt)
        cjk_font = item.get("font_cjk")
        candidates = by_name.get(target_name, []) if target_name else [sh for sh in shapes if sh.has_text_frame]
        for sh in candidates:
            if not sh.has_text_frame:
                continue
            if match is not None:
                match_str = str(match)
                if not match_str:
                    continue
                shape_hit = False
                for p in list(sh.text_frame.paragraphs):
                    orig_full = p.text
                    if match_str not in orig_full:
                        continue
                    orig_runs = list(p.runs)
                    per_run_hits = sum(r.text.count(match_str) for r in orig_runs)
                    total_hits = orig_full.count(match_str)
                    if per_run_hits == total_hits and "\n" not in new_txt:
                        # 全部匹配均位于单个 run 内部：原地替换，完好保留多 run 样式且不二次替换
                        for r in orig_runs:
                            if match_str in r.text:
                                r.text = r.text.replace(match_str, new_txt)
                                if cjk_font:
                                    _set_rpr_ea_ordered(r._r.get_or_add_rPr(), cjk_font)
                        shape_hit = True
                    else:
                        # 存在跨 run 匹配或含换行符：基于原始整段文本一次性替换（避免 new_txt 含 match 时二次翻倍）
                        replaced = orig_full.replace(match_str, new_txt)
                        _replace_paragraph_text_preserve(p, replaced, cjk_font=cjk_font)
                        shape_hit = True
                if shape_hit:
                    stats["text"] += 1
            elif target_name:
                _replace_shape_text_preserve(sh, new_txt, cjk_font=cjk_font)
                stats["text"] += 1

    # 2) replace_table
    for item in patch.get("replace_table") or []:
        if not isinstance(item, dict):
            continue
        t_name = item.get("shape")
        cells = item.get("cells") or []
        tbl_shapes = [sh for sh in (by_name.get(t_name, []) if t_name else shapes) if getattr(sh, "has_table", False)]
        for sh in tbl_shapes:
            tbl = sh.table
            for entry in cells:
                if not isinstance(entry, (list, tuple)) or len(entry) < 3:
                    continue
                r_idx, c_idx, val = int(entry[0]), int(entry[1]), str(entry[2])
                if 0 <= r_idx < len(tbl.rows) and 0 <= c_idx < len(tbl.columns):
                    cell = tbl.cell(r_idx, c_idx)
                    if cell.text_frame.paragraphs:
                        if "\n" in val:
                            _replace_shape_text_preserve(cell, val)
                        else:
                            # 删除多余的旧段落，避免多段单元格替换后残留旧文本
                            tx_body = cell.text_frame._txBody
                            p_nodes = list(tx_body.findall(qn("a:p")))
                            for extra_p in p_nodes[1:]:
                                tx_body.remove(extra_p)
                            _replace_paragraph_text_preserve(cell.text_frame.paragraphs[0], val)
                    else:
                        cell.text = val
                    stats["table"] += 1

    # 3) replace_image
    for item in patch.get("replace_image") or []:
        if not isinstance(item, dict):
            continue
        s_name = item.get("shape")
        img_path = str(item.get("path") or "").strip()
        if not s_name or not img_path:
            continue
        if not os.path.isabs(img_path):
            img_path = os.path.join(base_dir, img_path)
        if not os.path.isfile(img_path):
            raise FileNotFoundError(f"replace_image 找不到图片：{img_path}")
        img_ratio = None
        try:
            from PIL import Image as _PILImage, ImageOps as _PILImageOps
            with _PILImage.open(img_path) as _raw_im:
                _im = _PILImageOps.exif_transpose(_raw_im)
                try:
                    if _im.width > 0 and _im.height > 0:
                        img_ratio = _im.width / float(_im.height)
                finally:
                    if _im is not _raw_im:
                        _im.close()
        except Exception:
            img_ratio = None
        for sh in by_name.get(s_name, []):
            if sh.shape_type == 6:  # 跳过组合容器本身，避免误改组内兄弟图片
                continue
            el = sh._element
            blip = el.find(".//" + qn("a:blip"))
            if blip is None:
                continue
            _, new_rid = slide.part.get_or_add_image_part(img_path)
            blip.set(qn("r:embed"), new_rid)
            blip.attrib.pop(qn("r:link"), None)
            # 按新图宽高比与原框宽高比计算等比 cover 裁切，避免删掉 srcRect 造成画面拉伸变形
            crop_l = crop_t = crop_r = crop_b = 0
            try:
                if img_ratio and sh.width and sh.height and sh.height > 0:
                    box_ratio = float(sh.width) / float(sh.height)
                    if img_ratio > box_ratio * 1.005:
                        keep = box_ratio / img_ratio
                        trim = int(round(((1.0 - keep) * 0.5) * 100000))
                        crop_l = crop_r = max(0, min(45000, trim))
                    elif box_ratio > img_ratio * 1.005:
                        keep = img_ratio / box_ratio
                        trim = int(round(((1.0 - keep) * 0.5) * 100000))
                        crop_t = crop_b = max(0, min(45000, trim))
            except Exception:
                crop_l = crop_t = crop_r = crop_b = 0
            bf = blip.getparent()
            if bf is not None and bf.tag in (qn("p:blipFill"), qn("a:blipFill")):
                sr = bf.find(qn("a:srcRect"))
                if crop_l or crop_t or crop_r or crop_b:
                    if sr is None:
                        sr = bf.makeelement(qn("a:srcRect"))
                        blip.addnext(sr)
                    for attr, val_c in (("l", crop_l), ("t", crop_t), ("r", crop_r), ("b", crop_b)):
                        if val_c > 0:
                            sr.set(attr, str(val_c))
                        elif attr in sr.attrib:
                            del sr.attrib[attr]
                elif sr is not None:
                    for attr in ("l", "t", "r", "b"):
                        if attr in sr.attrib:
                            del sr.attrib[attr]
            stats["image"] += 1

    # 4) delete_shapes（必须先清悬空 p:spTgt 再删节点）
    for s_name in patch.get("delete_shapes") or []:
        for sh in list(by_name.get(str(s_name), [])):
            el = sh._element
            spids = _collect_shape_spids(el)
            stats["danglingRemoved"] += _remove_timing_for_spids(slide._element, spids)
            parent = el.getparent()
            if parent is not None:
                parent.remove(el)
                stats["deleted"] += 1

    # 5) notes
    if "notes" in patch and patch["notes"] is not None:
        deckkit.set_slide_notes(slide, str(patch["notes"]))

    return stats


def _replace_slide_with_page_spec(
    prs: Presentation,
    page_no_1based: int,
    page_spec: dict[str, Any],
    brief: dict[str, Any],
    theme: dict[str, Any],
    base_dir: str,
    build_dir: str,
    total_pages: int,
) -> None:
    """用引擎/SVG 重绘一页并在 <p:sldIdLst> 原位替换目标页，其余页面 XML 完全不触碰。"""
    W = prs.slide_width / PT_EMU
    H = prs.slide_height / PT_EMU
    ref = theme.get("reference_size", [960, 540])
    scale = min(W / float(ref[0]), H / float(ref[1]))
    margin = round(float(theme.get("geometry", {}).get("margin_pt", 48)) * scale, 1)

    if (
        str(page_spec.get("source") or "").strip().lower() == "svg"
        or page_spec.get("svg")
        or page_spec.get("svg_file")
    ):
        kind = "svg"
    else:
        kind = str(page_spec.get("archetype") or "bullets")
    fn = archetypes.REGISTRY.get(kind)
    if fn is None:
        raise ValueError(f"未知版式 {kind!r}；可用：{', '.join(sorted(archetypes.REGISTRY))}")

    layout = build_deck.blank_layout(prs)
    new_slide = prs.slides.add_slide(layout)
    build_deck.strip_placeholders(new_slide)
    new_slide._element.set("showMasterSp", "0")
    deckkit.set_slide_bg(new_slide, theme["colors"]["bg"])

    wlog = build_deck.WarningLog()
    ctx = build_deck.Ctx(
        new_slide, theme, brief, base_dir, build_dir, W, H, margin,
        warning_log=wlog, page_no=page_no_1based, brief_page=page_no_1based,
    )
    fn(ctx, page_spec)
    if page_spec.get("furniture", True):
        sections = build_deck.collect_sections(list(enumerate(brief.get("pages", []), 1)))
        build_deck.add_furniture(ctx, page_spec, page_no_1based, total_pages, sections=sections)
    if page_spec.get("notes"):
        deckkit.set_slide_notes(new_slide, page_spec["notes"])
    if wlog.degraded:
        raise RuntimeError(f"第 {page_no_1based} 页替换重绘触发降级：{'; '.join(wlog.records)}")

    # 原位拼接：把新增的 sldId 移到目标索引 idx0，再卸载并删除旧页，并同步更新 sectionLst/custShowLst
    sld_ids = prs.slides._sldIdLst
    idx0 = page_no_1based - 1
    old_sld_id = sld_ids[idx0]
    new_sld_id = sld_ids[-1]
    old_rid = old_sld_id.get(qn("r:id"))
    old_id_val = old_sld_id.get("id")
    new_rid = new_sld_id.get(qn("r:id"))
    new_id_val = new_sld_id.get("id")

    sld_ids.remove(new_sld_id)
    old_sld_id.addprevious(new_sld_id)
    sld_ids.remove(old_sld_id)
    remap = {}
    if old_id_val and new_id_val:
        remap[old_id_val] = new_id_val
    if old_rid and new_rid:
        remap[old_rid] = new_rid
    if remap:
        ooxml_utils.cleanup_presentation_slide_refs(prs, id_remap=remap)
    try:
        old_part = prs.part.related_part(old_rid)
        for node in list(old_part._element.findall(qn("p:timing"))) + list(old_part._element.findall(qn("p:transition"))):
            old_part._element.remove(node)
    except Exception:
        pass
    prs.part.drop_rel(old_rid)


def patch_deck(
    deck_path: str,
    out_path: str,
    *,
    pages: list[int] | None = None,
    ops_path: str | None = None,
    ops_data: dict[str, Any] | None = None,
    brief_path: str | None = None,
    theme_name: str | None = None,
) -> dict[str, Any]:
    """对存量 PPTX 执行外科保真修改；未指定页面 OOXML 完全原样保留。"""
    deck_abs = os.path.abspath(deck_path)
    out_abs = os.path.abspath(out_path)
    if not os.path.isfile(deck_abs):
        raise FileNotFoundError(f"输入 PPTX 不存在：{deck_abs}")

    pairs: list[tuple[str, str]] = []
    if ops_path:
        pairs.append((os.path.abspath(ops_path), out_abs))
    if brief_path:
        pairs.append((os.path.abspath(brief_path), out_abs))
    if pairs:
        safeio.require_distinct(pairs, context="patch_deck 路径冲突")

    if ops_data is None and ops_path:
        with open(ops_path, "r", encoding="utf-8-sig") as fh:
            ops_data = json.load(fh)
    brief: dict[str, Any] = {}
    if brief_path:
        brief = build_deck.load_json(brief_path)

    base_dir = (
        os.path.dirname(os.path.abspath(ops_path))
        if ops_path else (os.path.dirname(os.path.abspath(brief_path)) if brief_path else os.path.dirname(deck_abs))
    )
    build_dir = os.path.join(os.path.dirname(out_abs), "build")
    os.makedirs(build_dir, exist_ok=True)

    prs = Presentation(deck_abs)
    total_slides = len(prs.slides)
    filter_set = {int(p) for p in pages} if pages else None

    eff_theme_name = (
        theme_name
        or (ops_data or {}).get("theme")
        or brief.get("brandTheme")
        or brief.get("theme")
    )
    if eff_theme_name == "from-template":
        import template_probe
        theme = build_deck.normalize_theme(template_probe.extract_theme_from_pptx(deck_abs, render_sample=False))
    elif eff_theme_name:
        theme, _ = build_deck.resolve_theme(eff_theme_name, base_dir)
    else:
        theme, _ = build_deck.resolve_theme(build_deck.DEFAULT_THEME, base_dir)

    patched_pages: list[int] = []
    dangling_removed = 0
    inplace_summary = {"text": 0, "table": 0, "image": 0, "deleted": 0}

    # A) 基于 ops.patches[]
    patches = list((ops_data or {}).get("patches") or [])
    if patches:
        for patch in patches:
            if not isinstance(patch, dict):
                continue
            pno = int(patch.get("page") or 0)
            if pno < 1 or pno > total_slides:
                raise ValueError(f"补丁页码越界：{pno}（总页数 {total_slides}）")
            if filter_set is not None and pno not in filter_set:
                continue
            if patch.get("replace_slide"):
                eff_brief = brief if brief else {
                    "pages": [patch["replace_slide"]],
                    "charts": (ops_data or {}).get("charts") or {},
                }
                _replace_slide_with_page_spec(
                    prs, pno, patch["replace_slide"],
                    eff_brief,
                    theme, base_dir, build_dir, total_slides,
                )
            else:
                slide = prs.slides[pno - 1]
                st = _apply_inplace_ops(slide, patch, base_dir)
                for k in ("text", "table", "image", "deleted"):
                    inplace_summary[k] += st[k]
                dangling_removed += st["danglingRemoved"]
            if pno not in patched_pages:
                patched_pages.append(pno)
    elif brief_path:
        # B) 仅传 --brief + --pages：把指定页替换为 brief.pages[p-1]
        brief_pages = brief.get("pages") or []
        targets = sorted(filter_set) if filter_set is not None else list(range(1, min(total_slides, len(brief_pages)) + 1))
        if not targets:
            raise ValueError("未指定要替换的页码（--pages）且 brief.pages 为空")
        for pno in targets:
            if pno < 1 or pno > total_slides or pno > len(brief_pages):
                raise ValueError(f"页码越界：p{pno}（deck={total_slides}, brief={len(brief_pages)}）")
            _replace_slide_with_page_spec(
                prs, pno, brief_pages[pno - 1], brief, theme, base_dir, build_dir, total_slides
            )
            patched_pages.append(pno)
    else:
        raise ValueError("请提供 --ops <patch_ops.json> 或 --brief <brief.json> 指定修改操作")

    # 暂存读回 + safeio 原子提交（红线 1）
    out_dir = os.path.dirname(out_abs)
    os.makedirs(out_dir, exist_ok=True)
    fd, stage = tempfile.mkstemp(prefix=os.path.basename(out_abs) + ".", suffix=".stage.pptx", dir=out_dir)
    os.close(fd)
    deck_bytes = None
    try:
        prs.save(stage)
        with open(stage, "rb") as fh:
            deck_bytes = fh.read()
    finally:
        if os.path.exists(stage):
            try:
                os.remove(stage)
            except OSError:
                pass
    if not deck_bytes:
        raise RuntimeError(f"补丁暂存文件为空：{stage}")

    backups = safeio.commit_files({out_abs: deck_bytes}, backup_suffix=".pre-patch")
    untouched = [i for i in range(1, total_slides + 1) if i not in set(patched_pages)]
    print(
        f"[ok] Preserve-Edit 完成：{out_abs}（总 {total_slides} 页；已改 {patched_pages}，"
        f"原样保留 {untouched}；清理动画目标 {dangling_removed} 处）"
    )
    if backups:
        print("[ok] 已备份：" + ", ".join(backups))
    return {
        "out": out_abs,
        "totalSlides": total_slides,
        "patchedPages": sorted(patched_pages),
        "untouchedPages": untouched,
        "danglingRemoved": dangling_removed,
        "inplace": inplace_summary,
        "backups": backups,
    }


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="存量 PPTX 局部外科保真修改（Preserve-Edit）")
    ap.add_argument("--deck", required=True, help="输入存量 .pptx 路径")
    ap.add_argument("--out", required=True, help="输出 .pptx 路径（支持与 --deck 同路径，自动备份）")
    ap.add_argument("--pages", help="仅处理指定页（逗号分隔，如 3,7）")
    ap.add_argument("--ops", help="局部修改指令 JSON（patches[]）")
    ap.add_argument("--brief", help="可选：配合 --pages 用简报对应页整页替换")
    ap.add_argument("--theme", help="可选：整页替换时使用的主题名或主题 JSON")
    args = ap.parse_args(argv)

    pages: list[int] | None = None
    if args.pages is not None:
        pages = [int(x.strip()) for x in args.pages.split(",") if x.strip()]
        if not pages:
            print("[fail] --pages 不能为空", file=sys.stderr)
            return 1

    try:
        patch_deck(
            args.deck,
            args.out,
            pages=pages,
            ops_path=args.ops,
            brief_path=args.brief,
            theme_name=args.theme,
        )
        return 0
    except Exception as exc:  # noqa: BLE001
        print(f"[fail] {type(exc).__name__}: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
