#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Step 0 多格式源文档接入与策略蓝图生成器（ingest_source.py）。

零重型新增依赖：
- PDF  ：复用 PyMuPDF（fitz）抽章节正文、表格与高分辨率有效配图（过滤小图/横条/重复页眉 logo）；
- DOCX ：纯 Python zipfile + lxml 按文档自然顺序解析标题大纲、正文、表格与 word/media/*；
- PPTX ：复用 python-pptx 提取各页文字、表格、嵌入式图表数据、演讲者备注与图片；
- HTML / URL / MD / TXT / CSV / JSON：清洗为规范 Markdown 与结构化数据表。

统一产物（写入 ``<out>/source/``）：
  source_bundle.md      结构化源文档全文（含表格与配图索引）
  data_facts.json       可溯源数据台账（表格 + 带量纲指标 F001..）
  assets_manifest.json  清洗后的有效配图清单与过滤统计
  images/               提取并校验通过的源图片
  design_spec.md        （由 outline 生成）逐页策略蓝图与三路路由建议（template / engine / svg）
"""
from __future__ import annotations

import argparse
import codecs
import csv
import hashlib
import html
import io
import json
import math
import os
import re
import shutil
import sys
import time
import urllib.parse
import urllib.request
import zipfile
from collections import Counter
from html.parser import HTMLParser
from typing import Any

from lxml import etree, html as lxml_html
from PIL import Image

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        _stream.reconfigure(encoding="utf-8", errors="replace")

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

import net_utils  # noqa: E402
import safeio  # noqa: E402

UA = "AdaptiveDeck/2.0 (source-ingest; local use)"

# 指标提取正则：捕捉带常见业务/金融/工程量纲的数字，排除纯年份或孤立序号
_METRIC_RE = re.compile(
    r"(?<![A-Za-z0-9_.])"
    r"([+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?|[+-]?\d+(?:\.\d+)?)"
    r"\s*"
    r"(%|‰|个百分点|百分点|pp|bps|倍|亿元|万元|千元|亿美元|万美元|元|美元|USD|RMB|CNY|"
    r"万人|亿人|人|家|个|项|套|页|次|台|座|条|年|个月|天|小时|分钟|秒|ms|s|"
    r"GB|TB|PB|MB|KB|Mbps|Gbps|QPS|TPS|GW|MW|kW|kWh|吨|万吨|亿吨|公里|km|㎡|万㎡)"
    r"(?![A-Za-z0-9_])",
    re.IGNORECASE,
)

# 章节标题中的流程/对比/架构/时间/数据线索词（用于 design_spec 推荐版式与三路选路）
_SVG_HINTS = re.compile(
    r"(架构|拓扑|生态|飞轮|漏斗|蓝图|全景|引擎|系统图|技术栈|平台结构|链路|工作原理|"
    r"architecture|topology|ecosystem|flywheel|funnel|pipeline|framework|blueprint)",
    re.I,
)
_TIMELINE_HINTS = re.compile(
    r"(路线图|里程碑|演进|历程|阶段规划|时间线|计划|排期|roadmap|milestone|timeline|history|202\d)",
    re.I,
)
_PROCESS_HINTS = re.compile(
    r"(流程|步骤|方法论|机制|路径|实施|落地|工作流|process|workflow|steps|methodology)",
    re.I,
)
_COMPARE_HINTS = re.compile(
    r"(对比|比较|竞品|优劣|差异|前后|方案选型|vs\.?|versus|comparison|benchmark)",
    re.I,
)
_KPI_HINTS = re.compile(
    r"(核心指标|关键数字|业绩|财务|营收|增长|规模|概览|绩效|kpi|metrics|financial|highlight|revenue)",
    re.I,
)


# ---------------------------------------------------------------- 通用工具

def _is_url(raw: str) -> bool:
    parsed = urllib.parse.urlparse(raw.strip())
    return parsed.scheme in ("http", "https") and bool(parsed.netloc)


def _clean_text(text: str) -> str:
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"[ \t]+\n", "\n", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def _safe_stem(name: str, max_len: int = 32) -> str:
    s = re.sub(r"[^A-Za-z0-9_\-\u4e00-\u9fff]+", "_", name).strip("_")
    return (s[:max_len] or "src")


def _table_to_markdown(headers: list[str], rows: list[list[str]]) -> str:
    cols = max(len(headers), max((len(r) for r in rows), default=0))
    if cols == 0:
        return ""
    hdr = [str(headers[i]).replace("|", "\\|").replace("\n", " ").strip() if i < len(headers) else "" for i in range(cols)]
    lines = [
        "| " + " | ".join(hdr) + " |",
        "| " + " | ".join(["---"] * cols) + " |",
    ]
    for row in rows:
        cells = [str(row[i]).replace("|", "\\|").replace("\n", " ").strip() if i < len(row) else "" for i in range(cols)]
        lines.append("| " + " | ".join(cells) + " |")
    return "\n".join(lines)


def _extract_metrics_from_text(
    text: str,
    source_name: str,
    location: str,
    seen_keys: set[tuple[str, str, str]],
) -> list[dict[str, Any]]:
    """从正文段落抽取带量纲数字及上下文片段。"""
    facts: list[dict[str, Any]] = []
    if not text:
        return facts
    # 按句拆分，保留精炼上下文
    sentences = re.split(r"(?<=[。！？；\n])|(?<=\.)\s+", text)
    for sent in sentences:
        s = " ".join(sent.split()).strip()
        if len(s) < 3:
            continue
        for m in _METRIC_RE.finditer(s):
            val, unit = m.group(1), m.group(2)
            # 过滤明显纯年份（如 "2026年" 单独且无其它语义）
            if unit == "年" and re.fullmatch(r"(19|20)\d{2}", val):
                continue
            key = (source_name, location, val, unit.lower())
            if key in seen_keys:
                continue
            seen_keys.add(key)
            facts.append({
                "value": val,
                "unit": unit,
                "raw": f"{val}{unit}",
                "context": s[:160],
                "source": source_name,
                "location": location,
            })
    return facts


def _validate_image_blob(
    blob: bytes,
    *,
    min_px: int = 150,
    max_aspect: float = 6.5,
) -> tuple[dict[str, Any] | None, str | None]:
    """校验图片字节：检查可解码性、最小分辨率、长宽比与是否为单色色块。"""
    if not blob or len(blob) < 256:
        return None, "too_small_bytes"
    try:
        with Image.open(io.BytesIO(blob)) as im:
            im.load()
            w, h = im.size
            fmt = (im.format or "PNG").upper()
            if w < min_px or h < min_px:
                return None, f"small_dim({w}x{h}<{min_px})"
            ratio = w / float(max(1, h))
            if ratio > max_aspect or ratio < (1.0 / max_aspect):
                return None, f"extreme_aspect({ratio:.2f})"
            rgb = im.convert("RGB")
            extrema = rgb.getextrema()
            spread = max(hi - lo for lo, hi in extrema)
            if spread < 10:
                return None, "solid_color_block"
            ext = "jpg" if fmt in ("JPEG", "JPG") else "png"
            out_buf = io.BytesIO()
            if ext == "jpg":
                rgb.save(out_buf, format="JPEG", quality=90)
            else:
                has_alpha = im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info)
                png_im = im.convert("RGBA") if has_alpha else rgb
                try:
                    png_im.save(out_buf, format="PNG")
                finally:
                    if png_im is not im and png_im is not rgb:
                        png_im.close()
            rgb.close()
            clean_blob = out_buf.getvalue()
            sha = hashlib.sha256(blob).hexdigest()
            return {
                "width": w,
                "height": h,
                "aspectRatio": round(ratio, 3),
                "ext": ext,
                "sha256": sha,
                "bytes": clean_blob,
            }, None
    except Exception as exc:
        return None, f"decode_error({type(exc).__name__})"


# ---------------------------------------------------------------- PDF 解析（PyMuPDF）

def _ingest_pdf(path: str, *, min_px: int) -> dict[str, Any]:
    import pymupdf

    doc = pymupdf.open(path)
    src_name = os.path.basename(path)
    sections: list[dict[str, Any]] = []
    tables: list[dict[str, Any]] = []
    raw_images: list[dict[str, Any]] = []
    filtered_reasons: Counter = Counter()

    try:
        page_count = doc.page_count
        toc = doc.get_toc() or []
        toc_by_page: dict[int, list[tuple[int, str]]] = {}
        for lvl, title, pno in toc:
            toc_by_page.setdefault(int(pno), []).append((int(lvl), str(title).strip()))

        # 第一遍扫描图片 xref 出现频次（同时缓存每页 get_images，避免主循环重复提取）
        xref_pages: dict[int, set[int]] = {}
        cached_page_images: list[list[Any]] = []
        for p_idx in range(page_count):
            page = doc[p_idx]
            imgs_here = page.get_images(full=True)
            cached_page_images.append(imgs_here)
            for img_info in imgs_here:
                xref = int(img_info[0])
                xref_pages.setdefault(xref, set()).add(p_idx + 1)

        repeated_xrefs = {
            xref for xref, pset in xref_pages.items()
            if page_count >= 3 and (len(pset) >= 3 or len(pset) / float(page_count) >= 0.4)
        }

        # 采样全文字号中位数，同时缓存前 20 页的 get_text("dict") 避免主循环二次解析
        font_sizes: list[float] = []
        cached_text_dicts: dict[int, dict[str, Any]] = {}
        for p_idx in range(min(page_count, 20)):
            d = doc[p_idx].get_text("dict")
            cached_text_dicts[p_idx] = d
            for blk in d.get("blocks", []):
                for line in blk.get("lines", []):
                    for sp in line.get("spans", []):
                        txt = (sp.get("text") or "").strip()
                        if txt:
                            font_sizes.append(float(sp.get("size", 10.0)))
        font_sizes.sort()
        median_sz = font_sizes[len(font_sizes) // 2] if font_sizes else 11.0

        for p_idx in range(page_count):
            pno = p_idx + 1
            page = doc[p_idx]
            loc = f"p.{pno}"

            # 段落与标题提取（复用缓存的前 20 页 dict）
            d = cached_text_dicts.pop(p_idx, None)
            if d is None:
                d = page.get_text("dict")
            blocks = sorted(
                d.get("blocks", []),
                key=lambda b: (round(b.get("bbox", [0, 0, 0, 0])[1], 1), round(b.get("bbox", [0, 0, 0, 0])[0], 1)),
            )
            page_heading = ""
            if pno in toc_by_page:
                page_heading = toc_by_page[pno][0][1]

            md_lines: list[str] = []
            for lvl, t in toc_by_page.get(pno, []):
                prefix = "#" * min(4, max(2, lvl + 1))
                md_lines.append(f"{prefix} {t}")

            for blk in blocks:
                if blk.get("type") != 0:
                    continue
                blk_texts: list[str] = []
                max_sz = 0.0
                for line in blk.get("lines", []):
                    spans = line.get("spans", [])
                    line_txt = "".join(sp.get("text", "") for sp in spans).strip()
                    if not line_txt:
                        continue
                    for sp in spans:
                        if (sp.get("text") or "").strip():
                            max_sz = max(max_sz, float(sp.get("size", 0.0)))
                    blk_texts.append(line_txt)
                para = " ".join(blk_texts).strip()
                if not para:
                    continue
                # 检测大字号标题（且尚未在 TOC 出现）
                if max_sz >= median_sz * 1.28 and len(para) <= 60:
                    if not page_heading:
                        page_heading = para
                    if not any(para in ln for ln in md_lines):
                        md_lines.append(f"### {para}")
                else:
                    md_lines.append(para)

            # 表格提取
            page_tables_md: list[str] = []
            try:
                tf = page.find_tables()
                for t_idx, tbl in enumerate(tf.tables if tf else [], 1):
                    extracted = tbl.extract() or []
                    cleaned_rows = [
                        [(" ".join(str(c or "").split())).strip() for c in row]
                        for row in extracted
                        if any(str(c or "").strip() for c in row)
                    ]
                    if len(cleaned_rows) >= 2 and max(len(r) for r in cleaned_rows) >= 2:
                        hdr = cleaned_rows[0]
                        body = cleaned_rows[1:]
                        tables.append({
                            "source": src_name,
                            "location": f"{loc} table#{t_idx}",
                            "headers": hdr,
                            "rows": body,
                        })
                        page_tables_md.append(_table_to_markdown(hdr, body))
            except Exception:
                pass

            # 图片提取（复用首遍缓存）
            seen_xref_on_page: set[int] = set()
            for img_info in cached_page_images[p_idx]:
                xref = int(img_info[0])
                if xref in seen_xref_on_page:
                    continue
                seen_xref_on_page.add(xref)
                if xref in repeated_xrefs:
                    filtered_reasons["repeated_header_footer_logo"] += 1
                    continue
                try:
                    base = doc.extract_image(xref)
                    blob = base.get("image")
                except Exception:
                    filtered_reasons["extract_failed"] += 1
                    continue
                meta, err = _validate_image_blob(blob, min_px=min_px)
                if err:
                    filtered_reasons[err] += 1
                    continue
                raw_images.append({
                    **meta,
                    "source": src_name,
                    "location": loc,
                    "caption": page_heading or f"PDF 第 {pno} 页配图",
                })

            body_md = _clean_text("\n\n".join(md_lines + page_tables_md))
            sections.append({
                "title": page_heading or f"第 {pno} 页",
                "level": 2,
                "location": loc,
                "text": body_md,
            })
    finally:
        doc.close()

    return {
        "source": src_name,
        "format": "pdf",
        "path": os.path.abspath(path),
        "sections": sections,
        "tables": tables,
        "images": raw_images,
        "filteredReasons": dict(filtered_reasons),
    }


# ---------------------------------------------------------------- DOCX 解析（zipfile + lxml）

_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
_W = f"{{{_W_NS}}}"
_R = f"{{{_R_NS}}}"
_A = f"{{{_A_NS}}}"
_WP = f"{{{_WP_NS}}}"


def _docx_heading_level(p_el) -> int | None:
    ppr = p_el.find(f"{_W}pPr")
    if ppr is None:
        return None
    pstyle = ppr.find(f"{_W}pStyle")
    if pstyle is not None:
        val = (pstyle.get(f"{_W}val") or "").strip()
        m = re.match(r"^(?:Heading|标题|Title)\s*([1-6])?$", val, re.I)
        if m:
            if val.lower().startswith("title"):
                return 1
            return int(m.group(1) or 1)
        m2 = re.match(r"^[1-6]$", val)
        if m2:
            return int(val)
    outline = ppr.find(f"{_W}outlineLvl")
    if outline is not None:
        try:
            lvl = int(outline.get(f"{_W}val"))
            if 0 <= lvl <= 5:
                return lvl + 1
        except (TypeError, ValueError):
            pass
    return None


_MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"


def _docx_para_text(p_el) -> str:
    """递归提取段落文本，跳过 <mc:Fallback> 防止文本框/SmartArt 文字双份重复。"""
    parts: list[str] = []

    def _walk_p(node):
        if node.tag == f"{_MC}Fallback":
            return
        if node.tag == f"{_W}t" and node.text:
            parts.append(node.text)
        elif node.tag == f"{_W}tab":
            parts.append(" ")
        elif node.tag == f"{_W}br":
            parts.append("\n")
        for ch in node:
            _walk_p(ch)

    _walk_p(p_el)
    return "".join(parts).strip()


def _iter_docx_body_blocks(container):
    """递归展开 <w:sdt>/<w:sdtContent> 内容控件，顺序产出 <w:p> 与 <w:tbl>。"""
    for child in container:
        if child.tag in (f"{_W}p", f"{_W}tbl"):
            yield child
        elif child.tag == f"{_W}sdt":
            sdt_content = child.find(f"{_W}sdtContent")
            if sdt_content is not None:
                yield from _iter_docx_body_blocks(sdt_content)
        elif child.tag == f"{_W}sdtContent":
            yield from _iter_docx_body_blocks(child)


def _ingest_docx(path: str, *, min_px: int) -> dict[str, Any]:
    src_name = os.path.basename(path)
    sections: list[dict[str, Any]] = []
    tables: list[dict[str, Any]] = []
    raw_images: list[dict[str, Any]] = []
    filtered_reasons: Counter = Counter()

    with zipfile.ZipFile(path, "r") as zf:
        net_utils.safe_zip_check_total(zf)
        namelist_set = set(zf.namelist())
        if "word/document.xml" not in namelist_set:
            raise ValueError(f"无效的 DOCX 文件（缺少 word/document.xml）：{path}")
        xml_parser = etree.XMLParser(resolve_entities=False, no_network=True)
        doc_xml = etree.fromstring(net_utils.safe_zip_read(zf, "word/document.xml"), parser=xml_parser)
        rels_map: dict[str, str] = {}
        if "word/_rels/document.xml.rels" in namelist_set:
            rels_xml = etree.fromstring(net_utils.safe_zip_read(zf, "word/_rels/document.xml.rels"), parser=xml_parser)
            for rel in rels_xml:
                rid = rel.get("Id")
                target = urllib.parse.unquote(rel.get("Target") or "")
                if rid and target:
                    rels_map[rid] = target

        body = doc_xml.find(f"{_W}body")
        if body is None:
            raise ValueError(f"DOCX 缺少 w:body：{path}")

        cur_sec: dict[str, Any] = {
            "title": os.path.splitext(src_name)[0],
            "level": 1,
            "location": "sec.1",
            "lines": [],
            "has_heading": False,
            "has_images": False,
        }
        sec_idx = 1
        tbl_idx = 0
        extracted_media: set[str] = set()

        def _flush_sec():
            txt = _clean_text("\n\n".join(cur_sec["lines"]))
            if txt or cur_sec["has_heading"] or cur_sec["has_images"] or (not sections and cur_sec["title"]):
                sections.append({
                    "title": cur_sec["title"],
                    "level": cur_sec["level"],
                    "location": cur_sec["location"],
                    "text": txt,
                })

        for child in _iter_docx_body_blocks(body):
            if child.tag == f"{_W}p":
                txt = _docx_para_text(child)
                lvl = _docx_heading_level(child)
                # 检查段落内嵌图片
                for drawing in child.findall(f".//{_W}drawing"):
                    docpr = drawing.find(f".//{_WP}docPr")
                    alt = ""
                    if docpr is not None:
                        alt = (docpr.get("descr") or docpr.get("title") or docpr.get("name") or "").strip()
                    for blip in drawing.findall(f".//{_A}blip"):
                        rid = blip.get(f"{_R}embed")
                        target = rels_map.get(rid or "")
                        if not target:
                            continue
                        if target.startswith("/"):
                            media_path = target.lstrip("/")
                        elif target.startswith("word/"):
                            media_path = target
                        else:
                            media_path = "word/" + target
                        media_path = os.path.normpath(media_path).replace("\\", "/")
                        if media_path in extracted_media or media_path not in namelist_set:
                            continue
                        extracted_media.add(media_path)
                        meta, err = _validate_image_blob(net_utils.safe_zip_read(zf, media_path), min_px=min_px)
                        if err:
                            filtered_reasons[err] += 1
                        else:
                            cur_sec["has_images"] = True
                            raw_images.append({
                                **meta,
                                "source": src_name,
                                "location": cur_sec["location"],
                                "caption": alt or cur_sec["title"],
                            })
                if lvl is not None and txt:
                    if cur_sec["lines"] or cur_sec["has_heading"] or cur_sec["has_images"]:
                        _flush_sec()
                        sec_idx += 1
                    cur_sec = {
                        "title": txt,
                        "level": lvl,
                        "location": f"sec.{sec_idx}",
                        "lines": [],
                        "has_heading": True,
                        "has_images": False,
                    }
                elif txt:
                    cur_sec["lines"].append(txt)

            elif child.tag == f"{_W}tbl":
                rows_out: list[list[str]] = []
                for tr in child.findall(f"{_W}tr"):
                    row_cells: list[str] = []
                    for tc in tr.findall(f"{_W}tc"):
                        cell_parts = [_docx_para_text(p) for p in tc.findall(f"{_W}p")]
                        row_cells.append(" ".join(p for p in cell_parts if p).strip())
                    if any(row_cells):
                        rows_out.append(row_cells)
                if len(rows_out) >= 2:
                    tbl_idx += 1
                    hdr, body_rows = rows_out[0], rows_out[1:]
                    tables.append({
                        "source": src_name,
                        "location": f"{cur_sec['location']} table#{tbl_idx}",
                        "headers": hdr,
                        "rows": body_rows,
                    })
                    cur_sec["lines"].append(_table_to_markdown(hdr, body_rows))

        _flush_sec()

        # 补扫未被 drawing 显式引用的 word/media/*
        for name in sorted(zf.namelist()):
            if not name.startswith("word/media/") or name in extracted_media:
                continue
            meta, err = _validate_image_blob(zf.read(name), min_px=min_px)
            if err:
                filtered_reasons[err] += 1
            else:
                raw_images.append({
                    **meta,
                    "source": src_name,
                    "location": name,
                    "caption": os.path.basename(name),
                })

    return {
        "source": src_name,
        "format": "docx",
        "path": os.path.abspath(path),
        "sections": sections,
        "tables": tables,
        "images": raw_images,
        "filteredReasons": dict(filtered_reasons),
    }


# ---------------------------------------------------------------- PPTX 解析（python-pptx）

def _iter_pptx_shapes(shapes):
    for sh in shapes:
        yield sh
        if sh.shape_type == 6:  # GROUP
            try:
                yield from _iter_pptx_shapes(sh.shapes)
            except Exception:
                pass


def _ingest_pptx(path: str, *, min_px: int) -> dict[str, Any]:
    from pptx import Presentation

    src_name = os.path.basename(path)
    prs = Presentation(path)
    sections: list[dict[str, Any]] = []
    tables: list[dict[str, Any]] = []
    raw_images: list[dict[str, Any]] = []
    filtered_reasons: Counter = Counter()

    for s_idx, slide in enumerate(prs.slides, 1):
        loc = f"slide.{s_idx}"
        title = ""
        lines: list[str] = []
        t_idx = 0

        for sh in _iter_pptx_shapes(slide.shapes):
            if sh.has_text_frame:
                txt = _clean_text(sh.text_frame.text or "")
                if txt:
                    if not title and len(txt) <= 60:
                        title = txt.splitlines()[0].strip()
                    lines.append(txt)
            if sh.has_table:
                tbl = sh.table
                rows_out = [
                    [" ".join(cell.text.split()).strip() for cell in row.cells]
                    for row in tbl.rows
                ]
                rows_out = [r for r in rows_out if any(r)]
                if len(rows_out) >= 2:
                    t_idx += 1
                    hdr, body_rows = rows_out[0], rows_out[1:]
                    tables.append({
                        "source": src_name,
                        "location": f"{loc} table#{t_idx}",
                        "headers": hdr,
                        "rows": body_rows,
                    })
                    lines.append(_table_to_markdown(hdr, body_rows))
            if sh.has_chart:
                try:
                    chart = sh.chart
                    cats = [str(c) for c in chart.plots[0].categories] if chart.plots else []
                    ser_rows = []
                    for ser in chart.series:
                        vals = [str(v) if v is not None else "" for v in ser.values]
                        ser_rows.append([str(ser.name or "系列"), *vals])
                    if cats and ser_rows:
                        t_idx += 1
                        hdr = ["系列", *cats]
                        tables.append({
                            "source": src_name,
                            "location": f"{loc} chart#{t_idx}",
                            "headers": hdr,
                            "rows": ser_rows,
                        })
                        lines.append(_table_to_markdown(hdr, ser_rows))
                except Exception:
                    pass
            if sh.shape_type == 13:  # PICTURE
                try:
                    blob = sh.image.blob
                except Exception:
                    continue
                meta, err = _validate_image_blob(blob, min_px=min_px)
                if err:
                    filtered_reasons[err] += 1
                else:
                    raw_images.append({
                        **meta,
                        "source": src_name,
                        "location": loc,
                        "caption": title or f"Slide {s_idx} 配图",
                    })

        # 提取演讲者备注
        try:
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                note_txt = _clean_text(slide.notes_slide.notes_text_frame.text or "")
                if note_txt:
                    lines.append(f"> 演讲者备注：{note_txt}")
        except Exception:
            pass

        sections.append({
            "title": title or f"第 {s_idx} 页",
            "level": 2,
            "location": loc,
            "text": _clean_text("\n\n".join(lines)),
        })

    return {
        "source": src_name,
        "format": "pptx",
        "path": os.path.abspath(path),
        "sections": sections,
        "tables": tables,
        "images": raw_images,
        "filteredReasons": dict(filtered_reasons),
    }


# ---------------------------------------------------------------- HTML / URL 解析

class _CleanHTMLParser(HTMLParser):
    _SKIP_TAGS = frozenset({"script", "style", "noscript", "nav", "footer", "svg", "iframe"})

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.skip_depth = 0
        self.title = ""
        self._in_title = False
        self.blocks: list[tuple[str, Any]] = []  # ("heading", (lvl, txt)) | ("para", txt) | ("table", rows) | ("img", (src, alt))
        self._cur_heading: int | None = None
        self._buf: list[str] = []
        self._in_table = False
        self._cur_table: list[list[str]] = []
        self._cur_row: list[str] = []
        self._in_cell = False
        self._cell_buf: list[str] = []

    def _flush_buf(self, kind: str = "para") -> None:
        txt = " ".join("".join(self._buf).split()).strip()
        self._buf = []
        if not txt:
            return
        if kind == "heading" and self._cur_heading:
            self.blocks.append(("heading", (self._cur_heading, txt)))
        else:
            self.blocks.append(("para", txt))

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        t = tag.lower()
        attr_map = {k.lower(): (v or "") for k, v in attrs}
        if t in self._SKIP_TAGS:
            self.skip_depth += 1
            return
        if self.skip_depth > 0:
            return
        if t == "title":
            self._in_title = True
        elif t in ("h1", "h2", "h3", "h4", "h5", "h6"):
            self._flush_buf()
            self._cur_heading = int(t[1])
        elif t in ("p", "li", "blockquote", "div", "article", "section"):
            self._flush_buf()
            if t == "li":
                self._buf.append("- ")
        elif t == "br":
            if self._in_cell:
                self._cell_buf.append(" ")
            else:
                self._buf.append("\n")
        elif t == "table":
            self._flush_buf()
            self._in_table = True
            self._cur_table = []
        elif t == "tr" and self._in_table:
            self._cur_row = []
        elif t in ("td", "th") and self._in_table:
            self._in_cell = True
            self._cell_buf = []
        elif t == "img":
            src = (attr_map.get("src") or attr_map.get("data-src") or "").strip()
            alt = (attr_map.get("alt") or "").strip()
            if src:
                self.blocks.append(("img", (src, alt)))

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        if t in self._SKIP_TAGS:
            self.skip_depth = max(0, self.skip_depth - 1)
            return
        if self.skip_depth > 0:
            return
        if t == "title":
            self._in_title = False
        elif t in ("h1", "h2", "h3", "h4", "h5", "h6"):
            self._flush_buf("heading")
            self._cur_heading = None
        elif t in ("p", "li", "blockquote"):
            self._flush_buf()
        elif t in ("td", "th") and self._in_table:
            self._in_cell = False
            self._cur_row.append(" ".join("".join(self._cell_buf).split()).strip())
            self._cell_buf = []
        elif t == "tr" and self._in_table:
            if any(self._cur_row):
                self._cur_table.append(self._cur_row)
            self._cur_row = []
        elif t == "table" and self._in_table:
            self._in_table = False
            if len(self._cur_table) >= 2:
                self.blocks.append(("table", self._cur_table))
            self._cur_table = []

    def handle_data(self, data: str) -> None:
        if self.skip_depth > 0:
            return
        if self._in_title:
            self.title += data
        elif self._in_cell:
            self._cell_buf.append(data)
        else:
            self._buf.append(data)


def _assert_safe_public_url(url: str) -> None:
    """阻断非 HTTP(S) 协议以及指向环回/私网/链路本地/云元数据/非公网地址的 SSRF 请求。"""
    net_utils.assert_safe_public_url(url)


def _decode_html_bytes(raw_bytes: bytes, header_charset: str | None) -> str:
    """安全解码 HTML 字节流：优先合法 HTTP charset，其次 <meta charset>，兜底 utf-8。"""
    candidates: list[str] = []
    if header_charset:
        candidates.append(header_charset.strip().strip('"').strip("'"))
    head_snip = raw_bytes[:4096].decode("ascii", errors="ignore")
    m_meta = re.search(r'<meta[^>]+charset\s*=\s*["\']?([A-Za-z0-9._-]+)', head_snip, re.I)
    if m_meta:
        candidates.append(m_meta.group(1))
    candidates.extend(["utf-8", "gb18030"])
    for enc in candidates:
        try:
            codecs.lookup(enc)
            return raw_bytes.decode(enc, errors="replace")
        except LookupError:
            continue
    return raw_bytes.decode("utf-8", errors="replace")


def _extract_html_blocks_lxml(html_text: str) -> tuple[str, list[tuple[str, Any]]]:
    """使用 lxml.html 解析真实畸形网页（抗未闭合标签、嵌套表格与可选 </td>/</tr> 省略）。"""
    title_str = ""
    blocks: list[tuple[str, Any]] = []
    if not html_text or not html_text.strip():
        return title_str, blocks
    try:
        doc = lxml_html.fromstring(html_text)
    except Exception:
        p = _CleanHTMLParser()
        p.feed(html_text)
        p._flush_buf()
        return p.title.strip(), p.blocks

    title_el = doc.find(".//title")
    if title_el is not None:
        title_str = " ".join("".join(title_el.itertext()).split()).strip()

    skip_tags = {"script", "style", "nav", "footer", "header", "aside", "noscript", "svg", "iframe"}
    heading_tags = {"h1", "h2", "h3", "h4", "h5", "h6"}

    def _extract_table(tbl_el) -> list[list[str]]:
        rows: list[list[str]] = []
        for tr in tbl_el.xpath("./tr | ./thead/tr | ./tbody/tr | ./tfoot/tr"):
            cells: list[str] = []
            for cell in tr.xpath("./th | ./td"):
                txt = " ".join("".join(cell.itertext()).split()).strip()
                cells.append(txt)
            if any(cells):
                rows.append(cells)
        return rows

    def _walk_html(el) -> None:
        tag = el.tag.lower() if isinstance(el.tag, str) else ""
        if tag in skip_tags or not tag:
            return
        if tag in heading_tags:
            txt = " ".join("".join(el.itertext()).split()).strip()
            if txt:
                blocks.append(("heading", (int(tag[1]), txt)))
            return
        if tag == "table":
            rows = _extract_table(el)
            if len(rows) >= 2:
                blocks.append(("table", rows))
            return
        if tag == "img":
            src = (el.get("src") or "").strip()
            alt = (el.get("alt") or "").strip()
            if src:
                blocks.append(("img", (src, alt)))
            return
        if tag in ("p", "li", "blockquote", "pre", "dt", "dd"):
            for img in el.findall(".//img"):
                src = (img.get("src") or "").strip()
                alt = (img.get("alt") or "").strip()
                if src:
                    blocks.append(("img", (src, alt)))
            txt = " ".join("".join(el.itertext()).split()).strip()
            if txt:
                if tag == "li" and not txt.startswith("- "):
                    txt = "- " + txt
                blocks.append(("para", txt))
            return
        for ch in el:
            _walk_html(ch)

    body = doc.find(".//body")
    _walk_html(body if body is not None else doc)
    if not blocks:
        plain = " ".join("".join((body if body is not None else doc).itertext()).split()).strip()
        if plain:
            blocks.append(("para", plain))
    return title_str, blocks


def _ingest_html_or_url(target: str, *, min_px: int, timeout: int = 25) -> dict[str, Any]:
    is_remote = _is_url(target)
    if is_remote:
        raw_bytes, final_url, resp_headers = net_utils.safe_http_get(
            target,
            headers={"User-Agent": UA},
            timeout=timeout,
            tries=2,
            max_bytes=20 * 1024 * 1024,
        )
        ct_hdr = resp_headers.get("content-type") or ""
        m_cs = re.search(r"charset=([^\s;]+)", ct_hdr, re.I)
        text = _decode_html_bytes(raw_bytes, m_cs.group(1) if m_cs else None)
        parsed_u = urllib.parse.urlparse(final_url)
        src_name = parsed_u.netloc + parsed_u.path
        base_dir = None
    else:
        with open(target, "rb") as fh:
            raw_bytes = fh.read()
        text = _decode_html_bytes(raw_bytes, None)
        src_name = os.path.basename(target)
        base_dir = os.path.dirname(os.path.abspath(target))

    doc_title, blocks = _extract_html_blocks_lxml(text)

    sections: list[dict[str, Any]] = []
    tables: list[dict[str, Any]] = []
    raw_images: list[dict[str, Any]] = []
    filtered_reasons: Counter = Counter()

    cur_sec: dict[str, Any] = {
        "title": doc_title or src_name,
        "level": 1,
        "location": "sec.1",
        "lines": [],
        "has_heading": False,
        "has_images": False,
    }
    sec_idx = 1
    tbl_idx = 0

    def _flush():
        t = _clean_text("\n\n".join(cur_sec["lines"]))
        if t or cur_sec["has_heading"] or cur_sec["has_images"] or (not sections and cur_sec["title"]):
            sections.append({
                "title": cur_sec["title"],
                "level": cur_sec["level"],
                "location": cur_sec["location"],
                "text": t,
            })

    for kind, val in blocks:
        if kind == "heading":
            lvl, htxt = val
            if cur_sec["lines"] or cur_sec["has_heading"] or cur_sec["has_images"]:
                _flush()
                sec_idx += 1
            cur_sec = {
                "title": htxt,
                "level": lvl,
                "location": f"sec.{sec_idx}",
                "lines": [],
                "has_heading": True,
                "has_images": False,
            }
        elif kind == "para":
            cur_sec["lines"].append(val)
        elif kind == "table":
            tbl_idx += 1
            hdr, body_rows = val[0], val[1:]
            tables.append({
                "source": src_name,
                "location": f"{cur_sec['location']} table#{tbl_idx}",
                "headers": hdr,
                "rows": body_rows,
            })
            cur_sec["lines"].append(_table_to_markdown(hdr, body_rows))
        elif kind == "img" and base_dir:
            src_img, alt = val
            if not _is_url(src_img) and not src_img.startswith("data:"):
                img_path = src_img if os.path.isabs(src_img) else os.path.normpath(os.path.join(base_dir, src_img))
                real_base = os.path.realpath(base_dir)
                real_img = os.path.realpath(img_path)
                try:
                    in_base = os.path.commonpath([real_base, real_img]) == real_base
                except ValueError:
                    in_base = False
                if in_base and os.path.isfile(real_img):
                    with open(real_img, "rb") as ifh:
                        meta, err = _validate_image_blob(ifh.read(), min_px=min_px)
                    if not err:
                        cur_sec["has_images"] = True
                    if err:
                        filtered_reasons[err] += 1
                    else:
                        raw_images.append({
                            **meta,
                            "source": src_name,
                            "location": cur_sec["location"],
                            "caption": alt or os.path.basename(img_path),
                        })

    _flush()
    return {
        "source": src_name,
        "format": "url" if is_remote else "html",
        "path": target if is_remote else os.path.abspath(target),
        "sections": sections,
        "tables": tables,
        "images": raw_images,
        "filteredReasons": dict(filtered_reasons),
    }


# ---------------------------------------------------------------- Markdown / TXT / CSV / JSON 解析

def _parse_md_tables(lines: list[str], source_name: str, location: str) -> list[dict[str, Any]]:
    tables: list[dict[str, Any]] = []
    i = 0
    t_idx = 0
    while i + 1 < len(lines):
        ln = lines[i].strip()
        nxt = lines[i + 1].strip()
        if "|" in ln and re.fullmatch(r"\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)+\|?", nxt):
            hdr = [c.strip() for c in ln.strip("|").split("|")]
            body_rows: list[list[str]] = []
            j = i + 2
            while j < len(lines) and "|" in lines[j].strip():
                row = [c.strip() for c in lines[j].strip().strip("|").split("|")]
                if any(row):
                    body_rows.append(row)
                j += 1
            if body_rows:
                t_idx += 1
                tables.append({
                    "source": source_name,
                    "location": f"{location} table#{t_idx}",
                    "headers": hdr,
                    "rows": body_rows,
                })
            i = j
        else:
            i += 1
    return tables


def _ingest_markdown_or_text(path: str, *, min_px: int) -> dict[str, Any]:
    src_name = os.path.basename(path)
    base_dir = os.path.dirname(os.path.abspath(path))
    ext = os.path.splitext(path)[1].lower()

    if ext == ".csv":
        with open(path, "r", encoding="utf-8-sig", errors="replace", newline="") as fh:
            rows = list(csv.reader(fh))
        rows = [[c.strip() for c in r] for r in rows if any(c.strip() for c in r)]
        tables = []
        md = ""
        if len(rows) >= 2:
            hdr, body = rows[0], rows[1:]
            tables.append({"source": src_name, "location": "csv.1", "headers": hdr, "rows": body})
            md = _table_to_markdown(hdr, body)
        return {
            "source": src_name,
            "format": "csv",
            "path": os.path.abspath(path),
            "sections": [{"title": os.path.splitext(src_name)[0], "level": 1, "location": "csv.1", "text": md}],
            "tables": tables,
            "images": [],
            "filteredReasons": {},
        }

    with open(path, "r", encoding="utf-8-sig", errors="replace") as fh:
        raw_text = fh.read()

    sections: list[dict[str, Any]] = []
    tables: list[dict[str, Any]] = []
    raw_images: list[dict[str, Any]] = []
    filtered_reasons: Counter = Counter()

    cur = {
        "title": os.path.splitext(src_name)[0],
        "level": 1,
        "location": "sec.1",
        "lines": [],
        "has_heading": False,
        "has_images": False,
    }
    sec_idx = 1

    def _flush():
        tables.extend(_parse_md_tables(cur["lines"], src_name, cur["location"]))
        txt = _clean_text("\n".join(cur["lines"]))
        if txt or cur["has_heading"] or cur["has_images"] or (not sections and cur["title"]):
            sections.append({
                "title": cur["title"],
                "level": cur["level"],
                "location": cur["location"],
                "text": txt,
            })

    img_re = re.compile(r"!\[([^\]]*)\]\(([^)]+)\)")
    in_fence = False
    for raw_ln in raw_text.splitlines():
        if re.match(r"^\s*(?:```|~~~)", raw_ln):
            in_fence = not in_fence
            cur["lines"].append(raw_ln)
            continue
        if not in_fence:
            m_h = re.match(r"^(#{1,6})\s+(.+?)\s*#*$", raw_ln)
            if m_h:
                if cur["lines"] or cur["has_heading"] or cur["has_images"]:
                    _flush()
                    sec_idx += 1
                cur = {
                    "title": m_h.group(2).strip(),
                    "level": len(m_h.group(1)),
                    "location": f"sec.{sec_idx}",
                    "lines": [],
                    "has_heading": True,
                    "has_images": False,
                }
                continue
        for alt, target in img_re.findall(raw_ln):
            target = target.strip().strip('"').strip("'")
            if not _is_url(target) and not target.startswith("data:"):
                img_path = target if os.path.isabs(target) else os.path.normpath(os.path.join(base_dir, target))
                real_base = os.path.realpath(base_dir)
                real_img = os.path.realpath(img_path)
                try:
                    in_base = os.path.commonpath([real_base, real_img]) == real_base
                except ValueError:
                    in_base = False
                if in_base and os.path.isfile(real_img):
                    with open(real_img, "rb") as ifh:
                        meta, err = _validate_image_blob(ifh.read(), min_px=min_px)
                    if err:
                        filtered_reasons[err] += 1
                    else:
                        cur["has_images"] = True
                        raw_images.append({
                            **meta,
                            "source": src_name,
                            "location": cur["location"],
                            "caption": alt or os.path.basename(img_path),
                        })
        cur["lines"].append(raw_ln)

    _flush()
    return {
        "source": src_name,
        "format": ext.lstrip(".") or "txt",
        "path": os.path.abspath(path),
        "sections": sections,
        "tables": tables,
        "images": raw_images,
        "filteredReasons": dict(filtered_reasons),
    }


# ---------------------------------------------------------------- 统一接入主函数

def ingest(
    inputs: list[str],
    out_dir: str,
    *,
    min_image_px: int = 150,
    max_images: int = 60,
    timeout: int = 25,
) -> dict[str, Any]:
    """解析一份或多份源文档，统一写入 ``<out_dir>/source/`` 产物包。"""
    if not inputs:
        raise ValueError("至少需要提供一个 --input 源文件路径或 URL")

    out_abs = os.path.abspath(out_dir)
    src_dir = os.path.join(out_abs, "source")
    img_dir = os.path.join(src_dir, "images")
    os.makedirs(img_dir, exist_ok=True)

    parsed_sources: list[dict[str, Any]] = []
    for raw_in in inputs:
        raw_in = raw_in.strip()
        if not raw_in:
            continue
        if _is_url(raw_in):
            parsed = _ingest_html_or_url(raw_in, min_px=min_image_px, timeout=timeout)
        else:
            if not os.path.isfile(raw_in):
                raise FileNotFoundError(f"源文档不存在：{raw_in}")
            ext = os.path.splitext(raw_in)[1].lower()
            if ext == ".pdf":
                parsed = _ingest_pdf(raw_in, min_px=min_image_px)
            elif ext == ".docx":
                parsed = _ingest_docx(raw_in, min_px=min_image_px)
            elif ext in (".pptx", ".potx"):
                parsed = _ingest_pptx(raw_in, min_px=min_image_px)
            elif ext in (".html", ".htm"):
                parsed = _ingest_html_or_url(raw_in, min_px=min_image_px, timeout=timeout)
            else:
                parsed = _ingest_markdown_or_text(raw_in, min_px=min_image_px)
        parsed_sources.append(parsed)

    # 跨源去重图片 + 写入 images/
    seen_sha: set[str] = set()
    manifest_images: list[dict[str, Any]] = []
    filtered_summary: Counter = Counter()
    file_payloads: dict[str, Any] = {}

    for s_idx, src in enumerate(parsed_sources, 1):
        for k, v in (src.get("filteredReasons") or {}).items():
            filtered_summary[k] += int(v)
        stem = _safe_stem(os.path.splitext(src["source"])[0], 18)
        for img in src.get("images") or []:
            if len(manifest_images) >= max_images:
                filtered_summary["max_images_cap"] += 1
                continue
            sha = img["sha256"]
            if sha in seen_sha:
                filtered_summary["duplicate_image"] += 1
                continue
            seen_sha.add(sha)
            img_id = f"IMG{len(manifest_images) + 1:02d}"
            fname = f"{img_id.lower()}_{stem}.{img['ext']}"
            abs_img = os.path.join(img_dir, fname)
            rel_img = f"images/{fname}"
            file_payloads[abs_img] = img["bytes"]
            manifest_images.append({
                "id": img_id,
                "file": abs_img,
                "relPath": rel_img,
                "source": img["source"],
                "location": img["location"],
                "width": img["width"],
                "height": img["height"],
                "aspectRatio": img["aspectRatio"],
                "sha256": sha,
                "caption": img.get("caption") or "",
            })

    # 汇总数据台账（tables + metrics）与 source_bundle.md
    all_tables: list[dict[str, Any]] = []
    all_metrics: list[dict[str, Any]] = []
    seen_metric_keys: set[tuple[str, str, str, str]] = set()
    md_parts: list[str] = [
        "# 源文档汇总（source_bundle）\n",
        f"- 生成时间：{time.strftime('%Y-%m-%d %H:%M:%S')}",
        f"- 源数量：{len(parsed_sources)}",
        f"- 提取有效配图：{len(manifest_images)} 张\n",
    ]

    imgs_by_src_loc: dict[tuple[str, str], list[dict[str, Any]]] = {}
    for im in manifest_images:
        imgs_by_src_loc.setdefault((im["source"], im["location"]), []).append(im)

    for src in parsed_sources:
        md_parts.append(f"---\n\n# 来源：{src['source']} (`{src['format']}`)\n")
        for tbl in src.get("tables") or []:
            tid = f"T{len(all_tables) + 1:02d}"
            all_tables.append({"id": tid, **tbl})
        for sec in src.get("sections") or []:
            lvl = min(4, max(2, int(sec.get("level") or 2)))
            md_parts.append(f"{'#' * lvl} [{sec['location']}] {sec['title']}\n")
            if sec.get("text"):
                md_parts.append(sec["text"] + "\n")
                extracted = _extract_metrics_from_text(
                    sec["text"], src["source"], sec["location"], seen_metric_keys
                )
                for m in extracted:
                    m["id"] = f"F{len(all_metrics) + 1:03d}"
                    all_metrics.append(m)
            for im in imgs_by_src_loc.get((src["source"], sec["location"]), []):
                md_parts.append(
                    f"![{im['id']} {im['caption']}]({im['relPath']}) "
                    f"<!-- {im['width']}x{im['height']} -->\n"
                )

    bundle_path = os.path.join(src_dir, "source_bundle.md")
    facts_path = os.path.join(src_dir, "data_facts.json")
    manifest_path = os.path.join(src_dir, "assets_manifest.json")

    facts_payload = {
        "formatVersion": 1,
        "generatedAt": time.strftime("%Y-%m-%dT%H:%M:%S"),
        "sources": [
            {
                "source": s["source"],
                "format": s["format"],
                "path": s["path"],
                "sectionCount": len(s.get("sections") or []),
                "tableCount": len(s.get("tables") or []),
            }
            for s in parsed_sources
        ],
        "sections": [
            {
                "source": s["source"],
                "location": sec["location"],
                "title": sec["title"],
                "level": sec["level"],
                "charCount": len(sec.get("text") or ""),
                "snippet": _clean_text(sec.get("text") or "")[:220],
            }
            for s in parsed_sources
            for sec in (s.get("sections") or [])
        ],
        "tables": all_tables,
        "metrics": all_metrics,
    }
    manifest_payload = {
        "formatVersion": 1,
        "generatedAt": time.strftime("%Y-%m-%dT%H:%M:%S"),
        "minImagePx": min_image_px,
        "totalExtracted": len(manifest_images),
        "filteredOut": dict(filtered_summary),
        "images": manifest_images,
    }

    file_payloads[bundle_path] = ("\n".join(md_parts)).encode("utf-8")
    file_payloads[facts_path] = facts_payload
    file_payloads[manifest_path] = manifest_payload
    safeio.commit_files(file_payloads, backup_suffix=".pre-ingest")

    print(f"[ok] 源文档汇总：{bundle_path}")
    print(f"[ok] 数据台账  ：{facts_path}（表格 {len(all_tables)} 张，量化指标 {len(all_metrics)} 条）")
    print(f"[ok] 配图清单  ：{manifest_path}（保留 {len(manifest_images)} 张，过滤 {sum(filtered_summary.values())} 张）")
    return {
        "bundle": bundle_path,
        "facts": facts_path,
        "manifest": manifest_path,
        "tableCount": len(all_tables),
        "metricCount": len(all_metrics),
        "imageCount": len(manifest_images),
    }


# ---------------------------------------------------------------- 策略蓝图生成（design_spec.md）

def _recommend_slide_plan(sec: dict[str, Any], has_table: bool, metric_cnt: int, has_img: bool) -> tuple[str, str, str]:
    """根据章节内容特征推荐 (archetype, channel, reason)。"""
    blob = f"{sec.get('title', '')} {sec.get('snippet', '')}"
    if _SVG_HINTS.search(blob):
        return "svg", "svg", "涉及系统架构/拓扑/流程全景，适合受控 SVG → 原生 DrawingML"
    if has_table:
        return "table", "engine", "包含结构化源表格，推荐引擎原生可编辑表格原型"
    if _COMPARE_HINTS.search(blob):
        return "compare", "engine", "包含方案/维度对比，适合 compare（支持 native_table）"
    if _KPI_HINTS.search(blob) or metric_cnt >= 3:
        return "kpis", "engine", f"含 {metric_cnt} 条量化指标，适合 kpis/原生图表页"
    if _TIMELINE_HINTS.search(blob):
        return "timeline", "template", "包含时间演进或里程碑，优先模板原页克隆"
    if _PROCESS_HINTS.search(blob):
        return "process", "template", "包含步骤/方法论，优先模板原页克隆（或引擎 icon 卡片）"
    if has_img:
        return "split", "template", "已有源文档配图，适合图文分栏模板原页"
    return "bullets", "template", "叙事论证类内容，优先模板原页克隆"


def generate_outline(
    out_dir: str,
    *,
    title: str | None = None,
    target_pages: int | None = None,
) -> dict[str, Any]:
    """读取 ``<out_dir>/source/`` 产物，生成可读的策略蓝图 ``design_spec.md`` 与机读 ``design_spec.json``。"""
    out_abs = os.path.abspath(out_dir)
    src_dir = os.path.join(out_abs, "source")
    facts_path = os.path.join(src_dir, "data_facts.json")
    manifest_path = os.path.join(src_dir, "assets_manifest.json")
    if not os.path.isfile(facts_path):
        raise FileNotFoundError(
            f"找不到源文档台账：{facts_path}；请先运行 `guide.py ingest --input <源文档> --out {out_abs}`"
        )

    with open(facts_path, "r", encoding="utf-8") as fh:
        facts = json.load(fh)
    manifest = {"images": []}
    if os.path.isfile(manifest_path):
        with open(manifest_path, "r", encoding="utf-8") as fh:
            manifest = json.load(fh)

    sections = [s for s in (facts.get("sections") or []) if (s.get("charCount") or 0) > 10 or s.get("title")]
    tables = facts.get("tables") or []
    metrics = facts.get("metrics") or []
    images = manifest.get("images") or []

    tables_by_loc: dict[tuple[str, str], list[dict[str, Any]]] = {}
    for t in tables:
        src_k = str(t.get("source") or "")
        loc_base = str(t.get("location") or "").split(" ")[0]
        tables_by_loc.setdefault((src_k, loc_base), []).append(t)

    metrics_by_loc: dict[tuple[str, str], list[dict[str, Any]]] = {}
    for m in metrics:
        metrics_by_loc.setdefault((str(m.get("source") or ""), str(m.get("location") or "")), []).append(m)

    imgs_by_loc: dict[tuple[str, str], list[dict[str, Any]]] = {}
    for im in images:
        imgs_by_loc.setdefault((str(im.get("source") or ""), str(im.get("location") or "")), []).append(im)

    deck_title = title or (sections[0]["title"] if sections else "演示文稿策略蓝图")
    # 合并过碎章节以贴近目标页数（按连续桶合并而非丢弃中间章节，避免静默丢失事实/表格/配图）
    body_budget = max(3, (int(target_pages) - 3) if target_pages else min(16, max(5, len(sections))))
    if len(sections) <= body_budget:
        grouped_secs = [
            {**s, "_members": [(str(s.get("source") or ""), str(s.get("location") or ""))]}
            for s in sections
        ]
    else:
        grouped_secs = []
        n_sec = len(sections)
        for bi in range(body_budget):
            lo = int(bi * n_sec / body_budget)
            hi = int((bi + 1) * n_sec / body_budget)
            bucket = sections[lo:max(lo + 1, hi)]
            lead = bucket[0]
            merged_titles = " / ".join(dict.fromkeys(str(s.get("title") or "").strip() for s in bucket if str(s.get("title") or "").strip()))
            merged_snippet = " ".join(str(s.get("snippet") or "").strip() for s in bucket if str(s.get("snippet") or "").strip())
            grouped_secs.append({
                "source": lead.get("source") or "",
                "location": lead.get("location") or "",
                "title": (merged_titles[:48] + "…") if len(merged_titles) > 48 else (merged_titles or str(lead.get("title") or "")),
                "level": lead.get("level", 1),
                "snippet": merged_snippet[:480],
                "_members": [(str(s.get("source") or ""), str(s.get("location") or "")) for s in bucket],
            })

    slides_plan: list[dict[str, Any]] = [
        {
            "page": 1,
            "title": deck_title,
            "archetype": "cover",
            "channel": "template",
            "factIds": [],
            "imageIds": [images[0]["id"]] if images else [],
            "needPhoto": not bool(images),
            "reason": "封面定调，优先克隆模板封面原页",
        },
        {
            "page": 2,
            "title": "议程与核心结构",
            "archetype": "agenda",
            "channel": "template",
            "factIds": [],
            "imageIds": [],
            "needPhoto": False,
            "reason": "全局导航目录页",
        },
    ]

    svg_count = 0
    svg_cap = max(1, int(math.floor((len(grouped_secs) + 3) * 0.30)))
    for sec in grouped_secs:
        loc = str(sec.get("location") or "")
        members = sec.get("_members") or [(str(sec.get("source") or ""), loc)]
        loc_tables: list[dict[str, Any]] = []
        loc_metrics: list[dict[str, Any]] = []
        loc_imgs: list[dict[str, Any]] = []
        for mk in members:
            loc_tables.extend(tables_by_loc.get(mk, []))
            loc_metrics.extend(metrics_by_loc.get(mk, []))
            loc_imgs.extend(imgs_by_loc.get(mk, []))
        arch, channel, reason = _recommend_slide_plan(sec, bool(loc_tables), len(loc_metrics), bool(loc_imgs))
        # 守住 SVG 比例护栏（≤30%），防全稿滥用 SVG
        if channel == "svg":
            if svg_count >= svg_cap:
                arch, channel, reason = "process", "engine", "达到 SVG 占比上限（≤30%），改为引擎原型保持风格统一"
            else:
                svg_count += 1
        slides_plan.append({
            "page": len(slides_plan) + 1,
            "title": sec.get("title") or f"章节 {loc}",
            "archetype": arch,
            "channel": channel,
            "sourceLoc": f"{sec.get('source')} {loc}",
            "factIds": [m["id"] for m in loc_metrics[:5]] + [t["id"] for t in loc_tables[:2]],
            "imageIds": [im["id"] for im in loc_imgs[:2]],
            "needPhoto": (arch in ("split", "cover") and not loc_imgs),
            "reason": reason,
        })

    slides_plan.append({
        "page": len(slides_plan) + 1,
        "title": "核心结论与下一步行动",
        "archetype": "closing",
        "channel": "template",
        "factIds": [],
        "imageIds": [],
        "needPhoto": False,
        "reason": "收尾回扣主题与行动清单",
    })

    ch_counts = Counter(s["channel"] for s in slides_plan)
    total_p = len(slides_plan)
    missing_photos = [s for s in slides_plan if s.get("needPhoto")]

    md: list[str] = [
        f"# 演示文稿策略蓝图（design_spec）：{deck_title}\n",
        "## 1. 源材料盘点与三路路由预算\n",
        f"- 接入源文件：{', '.join(s['source'] for s in facts.get('sources') or [])}",
        f"- 规划总页数：**{total_p} 页**",
        f"- 三路通道分布：`template` {ch_counts['template']} 页（{ch_counts['template']/total_p:.0%}）"
        f" · `engine` {ch_counts['engine']} 页（{ch_counts['engine']/total_p:.0%}）"
        f" · `svg` {ch_counts['svg']} 页（{ch_counts['svg']/total_p:.0%}，护栏 ≤30%）",
        f"- 可直接复用的源配图：{len(images)} 张；需补配图页：{len(missing_photos)} 页",
        f"- 量化事实台账：{len(metrics)} 条数字指标 + {len(tables)} 张结构化表格\n",
        "## 2. 逐页编排蓝图\n",
        "> **写作红线提醒**：下表「源章节主题」仅用于定位源材料，写入 `brief.json` 时**严禁直接照搬为标签式标题**；除封面/目录/尾页外，每页须在右侧改写为回答 *So What* 的整句 **Action Title**（详见 `references/content-craft.md`）。\n",
        "| 页码 | 源章节主题（仅索引） | 待撰 Action Title（须改写为结论句） | 建议原型 | 三路通道 | 溯源事实/表格 | 复用源图 / 配图建议 | 选路理由 |",
        "| --- | --- | --- | --- | --- | --- | --- | --- |",
    ]
    for s in slides_plan:
        f_str = ", ".join(s.get("factIds") or []) or "-"
        img_str = ", ".join(s.get("imageIds") or []) or ("**需补配图**" if s.get("needPhoto") else "-")
        exempt_arch = s["archetype"] in ("cover", "agenda", "section", "closing", "quote")
        action_hint = "（门面/导航页，保留简洁主题）" if exempt_arch else "[待改写：主语 + 动作/因果/量化结论]"
        md.append(
            f"| p{s['page']:02d} | {str(s['title']).replace('|', '/')} | {action_hint} | `{s['archetype']}` "
            f"| `{s['channel']}` | {f_str} | {img_str} | {s['reason']} |"
        )

    if missing_photos:
        md.append("\n## 3. 需补配图清单（可用 `retrofit/photo_hunt.py` 多源检索）\n")
        for s in missing_photos:
            md.append(f"- **p{s['page']:02d} ({s['title']})**：建议补充 1 张横向高分辨率实景配图（≥1200px）")

    if metrics:
        md.append("\n## 4. 关键数字溯源表（前 25 条）\n")
        md.append("| ID | 数值 | 来源位置 | 原文上下文 |")
        md.append("| --- | --- | --- | --- |")
        for m in metrics[:25]:
            ctx = str(m["context"]).replace("|", "/")
            md.append(f"| {m['id']} | `{m['raw']}` | {m['source']} {m['location']} | {ctx} |")

    md.append("\n## 5. 下一步操作\n")
    md.append("1. 审阅本蓝图并为每一正文页拟定结论式标题（Action Title，参考 `references/content-craft.md`）；")
    md.append("2. 据此编写 `$OUT/brief.json`（及需要时的 `svg_slides/*.svg`），量化数字须对应上表 `F001..` / `T01..`；")
    md.append("3. 运行 `guide.py lint --out $OUT` 清零内容与溯源 FAIL 后，再执行 `template_hub.py search` 选模建页。\n")

    spec_md_path = os.path.join(src_dir, "design_spec.md")
    spec_json_path = os.path.join(src_dir, "design_spec.json")
    spec_data = {
        "formatVersion": 1,
        "generatedAt": time.strftime("%Y-%m-%dT%H:%M:%S"),
        "title": deck_title,
        "totalPages": total_p,
        "channelSummary": dict(ch_counts),
        "slides": slides_plan,
        "missingPhotoPages": [s["page"] for s in missing_photos],
    }
    safeio.commit_files(
        {
            spec_md_path: ("\n".join(md)).encode("utf-8"),
            spec_json_path: spec_data,
        },
        backup_suffix=".pre-outline",
    )
    print(f"[ok] 策略蓝图：{spec_md_path}（{total_p} 页：template={ch_counts['template']} engine={ch_counts['engine']} svg={ch_counts['svg']}）")
    return {"markdown": spec_md_path, "json": spec_json_path, "totalPages": total_p}


# ---------------------------------------------------------------- CLI

def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="多格式源文档解析与策略蓝图生成")
    sub = ap.add_subparsers(dest="cmd")

    # 兼容直接不带子命令调用（等同 ingest）：`ingest_source.py --input a.pdf --out out`
    ap.add_argument("--input", "-i", action="append", help="源文档路径或 URL（可多次传入）")
    ap.add_argument("--out", help="输出根目录（产物落盘至 <out>/source/）")
    ap.add_argument("--min-image-px", type=int, default=150)
    ap.add_argument("--max-images", type=int, default=60)
    ap.add_argument("--outline", action="store_true", help="解析后立即生成 design_spec.md")
    ap.add_argument("--title", help="策略蓝图标题（可选）")
    ap.add_argument("--target-pages", type=int, help="目标页数建议（可选）")

    p_ing = sub.add_parser("ingest", help="解析 PDF/DOCX/PPTX/HTML/URL/MD/CSV 为统一源包")
    p_ing.add_argument("--input", "-i", action="append", required=True)
    p_ing.add_argument("--out", required=True)
    p_ing.add_argument("--min-image-px", type=int, default=150)
    p_ing.add_argument("--max-images", type=int, default=60)
    p_ing.add_argument("--outline", action="store_true")
    p_ing.add_argument("--title")
    p_ing.add_argument("--target-pages", type=int)

    p_out = sub.add_parser("outline", help="基于 source/ 生成 design_spec.md 策略蓝图")
    p_out.add_argument("--out", required=True)
    p_out.add_argument("--title")
    p_out.add_argument("--target-pages", type=int)

    args = ap.parse_args(argv)
    try:
        if args.cmd == "outline":
            generate_outline(args.out, title=args.title, target_pages=args.target_pages)
            return 0
        if not args.input or not args.out:
            ap.print_help(sys.stderr)
            return 2
        ingest(args.input, args.out, min_image_px=args.min_image_px, max_images=args.max_images)
        if args.outline:
            generate_outline(args.out, title=args.title, target_pages=args.target_pages)
        return 0
    except Exception as exc:  # noqa: BLE001
        print(f"[fail] {type(exc).__name__}: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
