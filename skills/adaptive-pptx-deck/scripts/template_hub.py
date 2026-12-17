#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""可插拔在线/本地模板库统一入口（search / fetch / import / index / list / inspect / remove）。

核心约束：
- 所有在线模板均须先经 ``search`` 生成带封面缩略图的联系表（``candidates_contact.jpg``）
  与元数据（``candidates.json``），由用户确认编号/ID 后再用 ``fetch --pick`` 下载入库；
  不提供静默自动盲选模式。
- 缓存与本地模板库默认位于用户级全局目录 ``~/.adaptive-pptx/templates/``（可用
  ``--template-home`` 或环境变量 ``ADAPTIVE_PPTX_TEMPLATE_HOME`` 覆盖），绝不写入技能目录。
- 支持通过 ``--local-dir`` 临时挂载项目本地目录，或通过 ``import`` 永久导入本地 ``.pptx``。
"""
from __future__ import annotations

import argparse
import concurrent.futures
import threading
import io
import json
import math
import os
import re
import shutil
import sys
import time
from typing import Any

from PIL import Image, ImageDraw

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        _stream.reconfigure(encoding="utf-8", errors="replace")

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

import safeio  # noqa: E402
from template_providers import (  # noqa: E402
    NonEditableTemplateError,
    PROVIDER_REGISTRY,
    TemplateCandidate,
    assert_editable_pptx,
    default_template_home,
    get_providers,
)
from template_providers.base import (  # noqa: E402
    english_search_phrase,
    expand_query_tokens,
    extract_pptx_thumbnail,
    file_sha256,
    http_get,
    load_ui_font,
    prepare_pptx_bytes,
    sanitize_id,
)

# 100 分制综合质量排序：来源设计基线分（满分 45，基于实测矢量质量与排版水准）
SOURCE_QUALITY_BASE: dict[str, float] = {
    "local": 40.0,              # 本地未复核 40；已人工复核（reviewed=true）升至 45
    "thepopp": 44.0,            # 日本极简设计工作室，80–114p 纯矢量
    "slidescarnival": 42.0,     # 现代插画与矢量母版，CC BY 4.0
    "googleslidesthemes": 41.0, # 259+ 原创 25p 现代编辑风，100% 可编辑
    "slidesmania": 39.0,        # 创意/教育矢量母版
    "presentationgo": 38.0,     # 清晰商务与结构图母版
    "showeet": 36.0,            # 几何矢量信息图（因 CC BY-NC-SA 非商用略扣）
    "allppt": 30.0,             # 全行业高页数补充源，视觉参差
}


def _is_local_reviewed(cand: TemplateCandidate) -> bool:
    if not cand.local_path:
        return False
    idx_path = os.path.join(os.path.dirname(os.path.abspath(cand.local_path)), "template_index.json")
    if not os.path.isfile(idx_path):
        return False
    try:
        with open(idx_path, "r", encoding="utf-8") as fh:
            return bool(json.load(fh).get("reviewed", False))
    except Exception:
        return False


def score_candidate_quality(
    cand: TemplateCandidate,
    query: str,
    *,
    rank_idx: int = 0,
) -> dict[str, float]:
    """对候选模板执行 100 分制综合质量评分（来源基线 45 + 主题相关 35 + 结构可用性 15 + 站内排位 5）。"""
    prov = (cand.provider or "").lower()
    # 1) 来源质量分（0–45）
    if cand.local_path and _is_local_reviewed(cand):
        src_pts = 45.0
    else:
        src_pts = SOURCE_QUALITY_BASE.get(prov, 32.0)

    # 2) 主题相关性分（0–35）：未命中任何查询词的兜底结果得 0 分，自动沉底
    tokens = expand_query_tokens(query)
    if not tokens:
        rel_pts = 20.0
    else:
        title_low = (cand.title or "").lower()
        tag_cat_low = " ".join([cand.category or "", *(cand.tags or [])]).lower()
        desc_slug_low = " ".join([cand.description or "", cand.slug or "", cand.template_id or ""]).lower()

        title_hits = 0
        tag_hits = 0
        desc_hits = 0
        def _tok_match(tok: str, hay: str) -> bool:
            if tok.isascii():
                return re.search(rf"(?<![a-z0-9]){re.escape(tok)}(?![a-z0-9])", hay) is not None
            return tok in hay

        for tok in tokens:
            if len(tok) < 2 and tok.isascii():
                continue
            if _tok_match(tok, title_low):
                title_hits += 1
            elif _tok_match(tok, tag_cat_low):
                tag_hits += 1
            elif _tok_match(tok, desc_slug_low):
                desc_hits += 1

        rel_pts = 0.0
        if title_hits:
            rel_pts += 15.0 + min(title_hits - 1, 2) * 7.0
        if tag_hits:
            rel_pts += 9.0 + min(tag_hits - 1, 2) * 4.5
        if desc_hits:
            rel_pts += 5.0 + min(desc_hits - 1, 2) * 3.0
        rel_pts = min(35.0, rel_pts)

    # 3) 结构与可用性分（0–15）：页数丰富度(6) + 真实封面(4) + 商用许可友好度(5)
    sc = cand.slide_count
    if prov == "thepopp" or (sc is not None and sc >= 50):
        slide_pts = 6.0
    elif sc is not None and sc >= 20:
        slide_pts = 5.0
    elif sc is not None and sc >= 10:
        slide_pts = 3.0
    elif sc is None:
        slide_pts = 2.0
    else:
        slide_pts = 1.0

    cover_pts = 4.0 if (cand.cover_url or cand.cover_path or cand.local_path) else 0.0

    lic_low = (cand.license or "").lower()
    if "by-nc" in lic_low or "non-commercial" in lic_low:
        lic_pts = 1.0
    elif any(k in lic_low for k in ("free", "cc by", "local", "mit")):
        lic_pts = 5.0
    else:
        lic_pts = 3.0
    struct_pts = min(15.0, slide_pts + cover_pts + lic_pts)

    # 4) 站内原始排位衰减（0–5）：鼓励各源头名胜出
    rank_pts = max(0.0, 5.0 - rank_idx * 1.25)

    total = round(min(100.0, src_pts + rel_pts + struct_pts + rank_pts), 1)
    return {
        "source": round(src_pts, 1),
        "relevance": round(rel_pts, 1),
        "structure": round(struct_pts, 1),
        "rank": round(rank_pts, 1),
        "total": total,
    }


def merge_and_rank_candidates(
    grouped: list[list[TemplateCandidate]],
    query: str,
    *,
    limit: int = 20,
    sort_mode: str = "quality",
) -> tuple[list[TemplateCandidate], dict[str, dict[str, float]]]:
    """合并多源检索结果：支持 ``quality``（100 分综合质量排序 + 单源防刷屏上限）与 ``roundrobin``。"""
    breakdowns: dict[str, dict[str, float]] = {}

    if sort_mode == "roundrobin":
        merged: list[TemplateCandidate] = []
        seen: set[str] = set()
        idx = 0
        while len(merged) < limit and any(idx < len(g) for g in grouped):
            for g in grouped:
                if idx < len(g):
                    cand = g[idx]
                    if cand.template_id not in seen:
                        seen.add(cand.template_id)
                        bd = score_candidate_quality(cand, query, rank_idx=idx)
                        cand.score = bd["total"]
                        breakdowns[cand.template_id] = bd
                        merged.append(cand)
                        if len(merged) >= limit:
                            break
            idx += 1
        return merged, breakdowns

    # quality 模式：全量打分 -> 按综合分降序 -> 单源上限防刷屏 -> 不足时按分回填
    scored_pool: list[tuple[float, float, float, int, TemplateCandidate]] = []
    seen_ids: set[str] = set()
    seq = 0
    for group in grouped:
        for r_idx, cand in enumerate(group):
            if cand.template_id in seen_ids:
                continue
            seen_ids.add(cand.template_id)
            bd = score_candidate_quality(cand, query, rank_idx=r_idx)
            cand.score = bd["total"]
            breakdowns[cand.template_id] = bd
            scored_pool.append((bd["total"], bd["relevance"], bd["source"], -seq, cand))
            seq += 1

    scored_pool.sort(key=lambda t: (t[0], t[1], t[2], t[3]), reverse=True)

    # 单个源最多占总格数的约 1/4（如 20 格最多 5 套、16 格最多 4 套、12 格最多 3 套），避免单源垄断
    active_sources = len({c.provider for _, _, _, _, c in scored_pool})
    max_per_source = limit if active_sources <= 1 else max(2, math.ceil(limit / 4))

    chosen: list[TemplateCandidate] = []
    skipped: list[TemplateCandidate] = []
    counts: dict[str, int] = {}
    for _, _, _, _, cand in scored_pool:
        if len(chosen) >= limit:
            break
        if counts.get(cand.provider, 0) < max_per_source:
            chosen.append(cand)
            counts[cand.provider] = counts.get(cand.provider, 0) + 1
        else:
            skipped.append(cand)

    if len(chosen) < limit and skipped:
        for cand in skipped:
            chosen.append(cand)
            if len(chosen) >= limit:
                break
        # 回填后按综合分重新排定展示顺序
        chosen.sort(key=lambda c: breakdowns[c.template_id]["total"], reverse=True)

    return chosen, breakdowns


# ---------------------------------------------------------------- 路径与目录管理

def _library_dir(home: str) -> str:
    return os.path.join(home, "library")


def _cache_dir(home: str) -> str:
    return os.path.join(home, "providers_cache")


def _catalog_path(home: str) -> str:
    return os.path.join(home, "catalog.json")


_WIN_RESERVED_NAMES = frozenset(
    {"con", "prn", "aux", "nul"}
    | {f"com{i}" for i in range(1, 10)}
    | {f"lpt{i}" for i in range(1, 10)}
)


def _run_daemon_tasks(task_map: dict[Any, Any], *, timeout: float) -> tuple[dict[Any, Any], dict[Any, Exception], list[Any]]:
    """以 daemon 线程并发执行任务并施加总超时；超时后不阻塞进程退出（避免 ThreadPoolExecutor atexit 卡死）。"""
    results: dict[Any, Any] = {}
    errors: dict[Any, Exception] = {}
    done_ev = threading.Event()
    remaining = [len(task_map)]
    lock = threading.Lock()

    if not task_map:
        return results, errors, []

    def _runner(key, fn):
        try:
            val = fn()
            with lock:
                results[key] = val
        except Exception as exc:  # noqa: BLE001
            with lock:
                errors[key] = exc
        finally:
            with lock:
                remaining[0] -= 1
                if remaining[0] <= 0:
                    done_ev.set()

    for key, fn in task_map.items():
        t = threading.Thread(target=_runner, args=(key, fn), daemon=True)
        t.start()

    done_ev.wait(timeout=max(0.1, float(timeout)))
    with lock:
        res_copy = dict(results)
        err_copy = dict(errors)
    timed_out = [k for k in task_map if k not in res_copy and k not in err_copy]
    return res_copy, err_copy, timed_out


def _template_dir(home: str, template_id: str) -> str:
    if (
        not isinstance(template_id, str)
        or not template_id.strip()
        or "/" in template_id
        or "\\" in template_id
        or ":" in template_id
        or ".." in template_id
        or os.path.isabs(template_id)
        or template_id.strip().rstrip(".").lower() in _WIN_RESERVED_NAMES
    ):
        raise ValueError(f"非法的 template_id：{template_id!r}")
    lib_root = os.path.realpath(_library_dir(home))
    target = os.path.realpath(os.path.join(lib_root, template_id))
    try:
        if os.path.commonpath([lib_root, target]) != lib_root or target == lib_root:
            raise ValueError(f"template_id 路径越界：{template_id!r}")
    except ValueError as exc:
        raise ValueError(f"template_id 路径越界：{template_id!r}") from exc
    return target


def _load_catalog(home: str) -> dict[str, Any]:
    path = _catalog_path(home)
    if not os.path.isfile(path):
        return {"formatVersion": 1, "templates": {}}
    with open(path, "r", encoding="utf-8") as fh:
        data = json.load(fh)
    if not isinstance(data, dict) or not isinstance(data.get("templates"), dict):
        return {"formatVersion": 1, "templates": {}}
    return data


def _save_catalog(home: str, catalog: dict[str, Any]) -> None:
    os.makedirs(home, exist_ok=True)
    catalog["updatedAt"] = time.strftime("%Y-%m-%dT%H:%M:%S")
    safeio.atomic_write_json(_catalog_path(home), catalog)


def _register_in_catalog(home: str, template_id: str, meta: dict[str, Any]) -> None:
    cat = _load_catalog(home)
    cat["templates"][template_id] = {
        "templateId": template_id,
        "provider": meta.get("provider", "local"),
        "title": meta.get("title", template_id),
        "category": meta.get("category", ""),
        "tags": meta.get("tags", []),
        "slideCount": meta.get("slideCount"),
        "license": meta.get("license", ""),
        "attribution": meta.get("attribution", ""),
        "sha256": meta.get("sha256", ""),
        "indexed": bool(meta.get("indexed", False)),
        "reviewed": bool(meta.get("reviewed", False)),
        "updatedAt": meta.get("updatedAt", time.strftime("%Y-%m-%dT%H:%M:%S")),
    }
    _save_catalog(home, cat)


# ---------------------------------------------------------------- 联系表预览渲染

def _placeholder_cover(cand: TemplateCandidate, width: int = 640, height: int = 360) -> Image.Image:
    """无封面图时生成一张清晰的信息卡片，绝不静默留空。"""
    img = Image.new("RGB", (width, height), (34, 42, 56))
    draw = ImageDraw.Draw(img)
    draw.rectangle((0, 0, width, 10), fill=(217, 154, 43))
    f_big = load_ui_font(26)
    f_small = load_ui_font(16)
    draw.text((28, 48), f"[{cand.provider}]", fill=(217, 154, 43), font=f_small)
    title = cand.title[:34] + ("…" if len(cand.title) > 34 else "")
    draw.text((28, 92), title, fill=(245, 247, 250), font=f_big)
    info = f"ID: {cand.template_id}"
    if cand.slide_count is not None:
        info += f"   |   {cand.slide_count} slides"
    draw.text((28, 154), info, fill=(180, 192, 210), font=f_small)
    if cand.local_path:
        draw.text((28, 196), os.path.basename(cand.local_path)[:48], fill=(140, 156, 178), font=f_small)
    return img


def _fetch_cover_image(cand: TemplateCandidate, thumb_dest: str) -> Image.Image:
    """下载或加载候选封面图并缓存到 thumb_dest；本地 .pptx 优先零成本读取内置缩略图。"""
    if cand.cover_path and os.path.isfile(cand.cover_path):
        try:
            with Image.open(cand.cover_path) as im:
                rgb = im.convert("RGB")
                rgb.save(thumb_dest, "JPEG", quality=88)
                return rgb
        except Exception:
            pass
    if cand.local_path and os.path.isfile(cand.local_path):
        thumb_blob = extract_pptx_thumbnail(cand.local_path)
        if thumb_blob:
            try:
                with Image.open(io.BytesIO(thumb_blob)) as im:
                    rgb = im.convert("RGB")
                    rgb.save(thumb_dest, "JPEG", quality=88)
                    return rgb
            except Exception:
                pass
    if cand.cover_url:
        try:
            blob, _ = http_get(cand.cover_url, timeout=15, tries=2)
            with Image.open(io.BytesIO(blob)) as im:
                rgb = im.convert("RGB")
                rgb.save(thumb_dest, "JPEG", quality=88)
                return rgb
        except Exception as exc:
            print(f"[warn] 封面图拉取失败（{cand.template_id}）：{exc}")
    card = _placeholder_cover(cand)
    card.save(thumb_dest, "JPEG", quality=88)
    return card


def _fit_cover(img: Image.Image, tw: int, th: int) -> Image.Image:
    ir = img.width / max(1, img.height)
    tr = tw / max(1, th)
    if ir > tr:
        nw = int(round(img.height * tr))
        left = (img.width - nw) // 2
        cropped = img.crop((left, 0, left + nw, img.height))
    else:
        nh = int(round(img.width / tr))
        top = (img.height - nh) // 2
        cropped = img.crop((0, top, img.width, top + nh))
    return cropped.resize((tw, th), Image.LANCZOS)


def _short_license(lic: str) -> str:
    txt = (lic or "-").strip()
    if len(txt) <= 22:
        return txt
    txt = txt.replace("GoogleSlidesThemes", "GST").replace("PresentationGO", "PresGO")
    return txt[:22]


def _render_contact_page(
    page_items: list[tuple[int, TemplateCandidate]],
    out_path: str,
    thumbs_dir: str,
    query: str,
    total_all: int,
    *,
    sort_mode: str = "quality",
    page_no: int = 1,
    total_pages: int = 1,
) -> tuple[str, list[str]]:
    n = len(page_items)
    cols = 4 if n >= 13 else (3 if n >= 3 else max(1, n))
    rows = max(1, math.ceil(n / cols))
    if cols >= 4:
        tile_w, tile_h = 420, 236
        gap = 18
    else:
        tile_w, tile_h = 480, 270
        gap = 20
    caption_h = 74
    pad = 24
    header_h = 56

    sheet_w = pad * 2 + cols * tile_w + (cols - 1) * gap
    sheet_h = pad * 2 + header_h + rows * (tile_h + caption_h) + (rows - 1) * gap
    sheet = Image.new("RGB", (sheet_w, sheet_h), (246, 247, 249))
    draw = ImageDraw.Draw(sheet)

    f_hdr = load_ui_font(22)
    f_badge = load_ui_font(16)
    f_title = load_ui_font(15 if cols >= 4 else 16)
    f_sub = load_ui_font(12 if cols >= 4 else 13)

    page_suffix = f"  |  page {page_no}/{total_pages}" if total_pages > 1 else ""
    draw.text(
        (pad, pad + 8),
        f"Template Candidates  |  query: {query or '(all)'}  |  sort: {sort_mode}  |  total: {total_all}{page_suffix}",
        fill=(24, 30, 40),
        font=f_hdr,
    )
    draw.line((pad, pad + header_h - 8, sheet_w - pad, pad + header_h - 8), fill=(212, 218, 226), width=2)

    # 并行预取本页全部模板封面（8 并发，比串行抓取提速 5–10×），再按顺序合成联系表
    prepared_items: list[tuple[int, int, TemplateCandidate, str]] = []
    for pos, (global_idx, cand) in enumerate(page_items):
        safe_tid = sanitize_id(cand.template_id, 36)
        thumb_file = os.path.join(thumbs_dir, f"{global_idx:02d}_{safe_tid}.jpg")
        prepared_items.append((pos, global_idx, cand, thumb_file))

    fetched_covers: dict[int, Image.Image] = {}
    fetched_ok: set[int] = set()
    if len(prepared_items) > 1:
        tasks = {pos: (lambda c=cand, tf=tfile: _fetch_cover_image(c, tf)) for pos, _, cand, tfile in prepared_items}
        res_map, _, _ = _run_daemon_tasks(tasks, timeout=25)
        for pos, _, _, _ in prepared_items:
            if pos in res_map:
                fetched_covers[pos] = res_map[pos]
                fetched_ok.add(pos)
            else:
                fetched_covers[pos] = Image.new("RGB", (tile_w, tile_h), (236, 240, 246))
    elif prepared_items:
        pos, _, cand, tfile = prepared_items[0]
        fetched_covers[pos] = _fetch_cover_image(cand, tfile)
        fetched_ok.add(pos)

    cover_files: list[str] = []
    for pos, global_idx, cand, thumb_file in prepared_items:
        r = pos // cols
        c = pos % cols
        x = pad + c * (tile_w + gap)
        y = pad + header_h + r * (tile_h + caption_h + gap)

        # 卡片白底与描边
        draw.rectangle(
            (x - 2, y - 2, x + tile_w + 2, y + tile_h + caption_h + 2),
            fill=(255, 255, 255),
            outline=(210, 215, 222),
            width=2,
        )

        cover_img = fetched_covers.get(pos) or Image.new("RGB", (tile_w, tile_h), (236, 240, 246))
        cover_files.append(thumb_file if (pos in fetched_ok and os.path.isfile(thumb_file)) else "")
        fitted = _fit_cover(cover_img, tile_w, tile_h)
        sheet.paste(fitted, (x, y))

        # 左上角序号徽章 + 质量评分徽章
        badge_text = f" #{global_idx:02d} "
        draw.rectangle((x + 10, y + 10, x + 64, y + 36), fill=(20, 26, 36))
        draw.text((x + 13, y + 12), badge_text, fill=(255, 210, 96), font=f_badge)

        if cand.score and cand.score > 0:
            q_val = int(round(cand.score))
            q_bg = (28, 126, 78) if q_val >= 80 else ((42, 108, 152) if q_val >= 65 else (112, 118, 128))
            q_txt = f"Q{q_val}"
            draw.rectangle((x + 70, y + 10, x + 122, y + 36), fill=q_bg)
            draw.text((x + 77, y + 13), q_txt, fill=(255, 255, 255), font=f_sub)

        # 右上角来源标签
        prov_label = cand.provider
        pw = max(78, len(prov_label) * 8 + 18)
        draw.rectangle((x + tile_w - pw - 10, y + 10, x + tile_w - 10, y + 36), fill=(36, 92, 168))
        draw.text((x + tile_w - pw - 2, y + 14), prov_label, fill=(255, 255, 255), font=f_sub)

        # 底部标题与元信息（完整展示许可信息，含 CC BY / CC BY-NC-SA 提示）
        cy = y + tile_h + 8
        title_max = 30 if cols >= 4 else 34
        title = cand.title[:title_max] + ("…" if len(cand.title) > title_max else "")
        draw.text((x + 10, cy), title, fill=(20, 24, 32), font=f_title)
        slides_txt = f"{cand.slide_count}p" if cand.slide_count is not None else "?p"
        lic_txt = _short_license(cand.license)
        id_max = 22 if cols >= 4 else 26
        meta_line = f"{cand.template_id[:id_max]} | {slides_txt} | {lic_txt}"
        draw.text((x + 10, cy + 28), meta_line, fill=(96, 106, 120), font=f_sub)
        if cand.tags:
            tags_line = " · ".join(cand.tags[:4])[:44]
            draw.text((x + 10, cy + 48), tags_line, fill=(125, 134, 146), font=f_sub)

    abs_out = os.path.abspath(out_path)
    buf = io.BytesIO()
    sheet.save(buf, format="JPEG", quality=90)
    safeio.commit_files({abs_out: buf.getvalue()}, backup_suffix=".pre-search")
    return abs_out, cover_files


def build_contact_sheet(
    candidates: list[TemplateCandidate],
    out_dir: str,
    query: str,
    *,
    sort_mode: str = "quality",
    page_size: int = 24,
) -> tuple[str, list[str]]:
    """为全部候选模板生成高可读联系表预览图（默认 4×5=20 格；超 24 格自动分页）。"""
    os.makedirs(out_dir, exist_ok=True)
    thumbs_dir = os.path.join(out_dir, "covers")
    os.makedirs(thumbs_dir, exist_ok=True)

    indexed = list(enumerate(candidates, 1))
    chunks = [indexed[i : i + page_size] for i in range(0, len(indexed), page_size)] or [[]]
    total_pages = len(chunks)
    all_covers: list[str] = []
    first_contact = ""
    for pno, chunk in enumerate(chunks, 1):
        fname = "candidates_contact.jpg" if pno == 1 else f"candidates_contact_p{pno}.jpg"
        cpath, covers = _render_contact_page(
            chunk,
            os.path.join(out_dir, fname),
            thumbs_dir,
            query,
            len(candidates),
            sort_mode=sort_mode,
            page_no=pno,
            total_pages=total_pages,
        )
        if pno == 1:
            first_contact = cpath
        all_covers.extend(covers)
    return first_contact, all_covers


# ---------------------------------------------------------------- 子命令实现

def cmd_search(args: argparse.Namespace) -> int:
    home = os.path.abspath(os.path.expanduser(args.template_home))
    cache_dir = _cache_dir(home)
    out_dir = os.path.abspath(args.out)
    providers = get_providers(args.source)
    sort_mode = getattr(args, "sort", "quality") or "quality"
    online_est = max(1, len(providers) - (1 if any(p.name == "local" for p in providers) and len(providers) > 1 else 0))
    if sort_mode == "quality":
        per_source = max(4, math.ceil(args.limit * 1.4 / online_est))
    else:
        per_source = max(2, math.ceil(args.limit / online_est))

    if (args.q or "").strip() and not english_search_phrase(args.q):
        print(
            f"[hint] 关键词 {args.q!r} 未命中内置中英扩展词表，将展示各在线源默认最新/热门模板；"
            "如需精准检索，建议补充英文关键词。"
        )

    def _query_one(prov):
        return prov.search(
            args.q,
            limit=per_source,
            cache_dir=cache_dir,
            refresh=args.refresh,
            template_home=home,
            local_dir=args.local_dir,
        )

    results_by_name: dict[str, list[TemplateCandidate]] = {}
    warnings: list[str] = []
    prov_tasks = {prov: (lambda pr=prov: _query_one(pr)) for prov in providers}
    res_map, err_map, timed_out_provs = _run_daemon_tasks(prov_tasks, timeout=35)
    for prov in providers:
        if prov in res_map:
            results_by_name[prov.name] = res_map[prov] or []
        elif prov in err_map:
            msg = f"{prov.name} 检索失败：{err_map[prov]}"
            warnings.append(msg)
            results_by_name[prov.name] = []
            print(f"[warn] {msg}", file=sys.stderr)
        elif prov in timed_out_provs:
            msg = f"{prov.name} 检索超时（>35s）"
            warnings.append(msg)
            results_by_name[prov.name] = []
            print(f"[warn] {msg}", file=sys.stderr)

    grouped: list[list[TemplateCandidate]] = []
    for prov in providers:
        items = results_by_name.get(prov.name) or []
        print(f"[search] {prov.name}: 命中 {len(items)} 个候选")
        if items:
            grouped.append(items)

    merged, breakdowns = merge_and_rank_candidates(
        grouped,
        args.q,
        limit=args.limit,
        sort_mode=sort_mode,
    )

    if not merged:
        print("[fail] 未找到任何候选模板；请更换关键词或检查网络/本地目录。", file=sys.stderr)
        return 1

    contact_path, cover_files = build_contact_sheet(merged, out_dir, args.q, sort_mode=sort_mode)
    for cand, cfile in zip(merged, cover_files):
        cand.cover_path = os.path.abspath(cfile)

    candidates_path = os.path.abspath(os.path.join(out_dir, "candidates.json"))
    payload = {
        "formatVersion": 2,
        "query": args.q,
        "source": args.source,
        "sort": sort_mode,
        "generatedAt": time.strftime("%Y-%m-%dT%H:%M:%S"),
        "templateHome": home,
        "contactSheet": contact_path,
        "warnings": warnings,
        "candidates": [
            {"pick": i, "qualityBreakdown": breakdowns.get(c.template_id, {}), **c.to_dict()}
            for i, c in enumerate(merged, 1)
        ],
    }
    safeio.atomic_write_json(candidates_path, payload)

    print(f"\n[ok] 候选预览联系表：{contact_path}")
    print(f"[ok] 候选清单 JSON ：{candidates_path}")
    print(f"\n编号 | 评分  | 来源               | ID                                   | 标题")
    print("-" * 102)
    for i, c in enumerate(merged, 1):
        print(f" #{i:02d} | Q{c.score:4.1f} | {c.provider:<18} | {c.template_id:<36} | {c.title[:34]}")
    print(
        "\n下一步：查看上面的联系表预览图，确认后执行：\n"
        f"  python \"{os.path.abspath(__file__)}\" fetch --from-search \"{candidates_path}\" --pick <编号或ID>"
    )
    return 0


def _run_indexer(
    home: str,
    template_id: str,
    *,
    render_engine: str = "auto",
    skip_render: bool = False,
    force: bool = False,
) -> bool:
    import template_index

    tdir = _template_dir(home, template_id)
    idx_data = template_index.index_template_dir(
        tdir,
        template_id=template_id,
        render_engine=render_engine,
        skip_render=skip_render,
        force=force,
    )
    meta_path = os.path.join(tdir, "meta.json")
    meta = {}
    if os.path.isfile(meta_path):
        with open(meta_path, "r", encoding="utf-8") as fh:
            meta = json.load(fh)
    meta["indexed"] = True
    meta["reviewed"] = bool(idx_data.get("reviewed", False))
    meta["slideCount"] = len(idx_data.get("slides") or [])
    meta["updatedAt"] = time.strftime("%Y-%m-%dT%H:%M:%S")
    safeio.atomic_write_json(meta_path, meta)
    _register_in_catalog(home, template_id, meta)
    return True


def cmd_fetch(args: argparse.Namespace) -> int:
    home = os.path.abspath(os.path.expanduser(args.template_home))
    if not args.from_search:
        print("[fail] 请提供 --from-search <candidates.json> 并用 --pick 指定用户确认后的候选。", file=sys.stderr)
        return 1
    search_path = os.path.abspath(args.from_search)
    if not os.path.isfile(search_path):
        print(f"[fail] 找不到候选清单：{search_path}", file=sys.stderr)
        return 1
    with open(search_path, "r", encoding="utf-8") as fh:
        data = json.load(fh)
    raw_list = data.get("candidates") or []
    pick = str(args.pick or "").strip()
    if not pick:
        print("[fail] 必须显式指定 --pick <编号或template_id>（不支持自动盲选）。", file=sys.stderr)
        return 1

    chosen: dict[str, Any] | None = None
    pick_clean = pick.lstrip("#")
    if pick_clean.isdigit():
        num = int(pick_clean)
        for item in raw_list:
            if int(item.get("pick") or -1) == num:
                chosen = item
                break
    if chosen is None:
        for item in raw_list:
            if str(item.get("template_id") or "") == pick:
                chosen = item
                break
    if chosen is None:
        print(f"[fail] 在 {search_path} 中找不到候选：{pick!r}", file=sys.stderr)
        return 1

    cand = TemplateCandidate.from_dict(chosen)
    prov_cls = PROVIDER_REGISTRY.get(cand.provider)
    if prov_cls is None:
        print(f"[fail] 未知 Provider：{cand.provider!r}", file=sys.stderr)
        return 1
    prov = prov_cls()

    tid = sanitize_id(args.name, 56) if args.name else sanitize_id(cand.template_id, 56)
    tdir = _template_dir(home, tid)
    existed_before = os.path.isdir(tdir)
    os.makedirs(tdir, exist_ok=True)
    dest_pptx = os.path.join(tdir, "template.pptx")
    tmp_pptx = os.path.join(tdir, f".template.{os.getpid()}.fetch.tmp.pptx")

    print(f"[fetch] 正在从 {cand.provider} 拉取模板 {cand.title!r} → {tdir}")
    try:
        dl_info = prov.fetch(cand, tmp_pptx, cache_dir=_cache_dir(home))
        # 硬性门禁：在覆盖任何旧模板前，先检验下载临时文件的原生可编辑性
        edit_rep = assert_editable_pptx(tmp_pptx, label=tid)
        print(
            f"[check] 原生可编辑校验通过：{edit_rep['textSlides']}/{edit_rep['totalSlides']} 页含可编辑文本"
            f"（占比 {edit_rep['editableRatio']:.0%}）"
        )
        with open(tmp_pptx, "rb") as fh_tmp:
            safeio.commit_files({dest_pptx: fh_tmp.read()}, backup_suffix=".pre-fetch")
    except Exception as exc:  # noqa: BLE001
        if not existed_before and os.path.isdir(tdir):
            shutil.rmtree(tdir, ignore_errors=True)
            cat = _load_catalog(home)
            if tid in cat["templates"]:
                cat["templates"].pop(tid, None)
                _save_catalog(home, cat)
        print(f"[fail] {exc}", file=sys.stderr)
        return 1
    finally:
        if os.path.isfile(tmp_pptx):
            try:
                os.remove(tmp_pptx)
            except OSError:
                pass

    # 同步保存一张 cover.jpg（校验封面在搜索目录或全局模板库内且为有效图片，防止任意文件拷贝）
    if cand.cover_path and os.path.isfile(cand.cover_path):
        cov_real = os.path.realpath(cand.cover_path)
        allowed_roots = [os.path.realpath(home)]
        if getattr(args, "from_search", None):
            allowed_roots.append(os.path.realpath(os.path.dirname(os.path.abspath(args.from_search))))
        in_allowed = False
        for root_d in allowed_roots:
            try:
                if os.path.commonpath([root_d, cov_real]) == root_d:
                    in_allowed = True
                    break
            except ValueError:
                continue
        if in_allowed:
            try:
                with Image.open(cov_real) as _cov_im:
                    _cov_im.verify()
                shutil.copy2(cov_real, os.path.join(tdir, "cover.jpg"))
            except Exception:
                pass

    meta = {
        "templateId": tid,
        "provider": cand.provider,
        "slug": cand.slug,
        "title": cand.title,
        "description": cand.description,
        "category": cand.category,
        "tags": cand.tags,
        "colors": cand.colors,
        "sourceUrl": cand.source_url,
        "pptxUrl": cand.pptx_url,
        "license": cand.license,
        "attribution": cand.attribution,
        "bytes": dl_info.get("bytes"),
        "sha256": dl_info.get("sha256"),
        "fetchedAt": time.strftime("%Y-%m-%dT%H:%M:%S"),
        "updatedAt": time.strftime("%Y-%m-%dT%H:%M:%S"),
        "indexed": False,
        "reviewed": False,
    }
    safeio.atomic_write_json(os.path.join(tdir, "meta.json"), meta)
    _register_in_catalog(home, tid, meta)
    print(f"[ok] 已下载：{dest_pptx} ({dl_info.get('bytes', 0):,} bytes)")

    if not args.no_index:
        try:
            _run_indexer(home, tid, render_engine=args.render_engine, skip_render=args.skip_render)
        except NonEditableTemplateError as exc:
            if not existed_before:
                if os.path.isdir(tdir):
                    shutil.rmtree(tdir, ignore_errors=True)
                cat = _load_catalog(home)
                if tid in cat["templates"]:
                    cat["templates"].pop(tid, None)
                    _save_catalog(home, cat)
            print(f"[fail] {exc}", file=sys.stderr)
            return 1
    print(f"[ok] 模板就绪：templateId={tid}")
    return 0


def _detect_local_brand_meta(src_path: str, pptx_blob: bytes) -> dict[str, Any]:
    """自动识别本地导入模板的已知精品来源（Slidesgo / 24Slides / 优品PPT），补全许可与署名。"""
    stem_low = os.path.splitext(os.path.basename(src_path))[0].lower()
    joined = ""
    if "slidesgo" not in stem_low and "24slides" not in stem_low and "ypppt" not in stem_low:
        try:
            from pptx import Presentation

            prs = Presentation(io.BytesIO(pptx_blob))
            slides = list(prs.slides)
            sample = slides[:2] + slides[-5:] if len(slides) > 7 else slides
            joined = " ".join(
                sh.text_frame.text
                for sl in sample
                for sh in sl.shapes
                if sh.has_text_frame and sh.text_frame.text
            ).lower()
        except Exception:
            joined = ""

    if "slidesgo" in stem_low or "slidesgo" in joined or ("freepik" in joined and "flaticon" in joined):
        return {
            "brand": "Slidesgo",
            "license": "Free (Slidesgo)",
            "attribution": "Template design by Slidesgo",
            "tag": "Slidesgo",
        }
    if "24slides" in stem_low or "24slides.com" in joined:
        return {
            "brand": "24Slides",
            "license": "Free (24Slides)",
            "attribution": "",
            "tag": "24Slides",
        }
    if "ypppt" in stem_low or "ypppt.com" in joined or "优品ppt" in joined:
        return {
            "brand": "优品PPT",
            "license": "Free (优品PPT)",
            "attribution": "模板来源：优品PPT (ypppt.com)",
            "tag": "优品PPT",
        }
    return {}


def cmd_import(args: argparse.Namespace) -> int:
    home = os.path.abspath(os.path.expanduser(args.template_home))
    src = os.path.abspath(args.file)
    if not os.path.isfile(src):
        print(f"[fail] 本地模板不存在：{src}", file=sys.stderr)
        return 1
    stem = os.path.splitext(os.path.basename(src))[0]
    tid = sanitize_id(args.name, 56) if args.name else f"local_{sanitize_id(stem, 48)}"
    tdir = _template_dir(home, tid)
    dest_pptx = os.path.join(tdir, "template.pptx")

    with open(src, "rb") as fh:
        raw_blob = fh.read()
    try:
        blob, extracted_from = prepare_pptx_bytes(raw_blob)
    except Exception as exc:  # noqa: BLE001
        print(f"[fail] 不是有效的 .pptx/.potx/.zip 模板文件：{src}（{exc}）", file=sys.stderr)
        return 1
    if extracted_from:
        print(f"[import] 已从 ZIP 自动提取：{extracted_from}")

    # 写入全局库之前先执行原生可编辑性硬拦截，拒绝整页位图模板
    try:
        edit_rep = assert_editable_pptx(blob, label=os.path.basename(src))
        print(
            f"[check] 原生可编辑校验通过：{edit_rep['textSlides']}/{edit_rep['totalSlides']} 页含可编辑文本"
            f"（占比 {edit_rep['editableRatio']:.0%}）"
        )
    except NonEditableTemplateError as exc:
        print(f"[fail] {exc}", file=sys.stderr)
        return 1

    existed_before = os.path.isdir(tdir)
    os.makedirs(tdir, exist_ok=True)
    if not (os.path.exists(dest_pptx) and safeio.same_path(src, dest_pptx)):
        safeio.commit_files({dest_pptx: blob}, backup_suffix=".pre-import")

    brand_meta = _detect_local_brand_meta(src, blob)
    tags = [t.strip() for t in (args.tags or "").split(",") if t.strip()]
    if brand_meta:
        if brand_meta["tag"] not in tags:
            tags.append(brand_meta["tag"])
        print(
            f"[import] 检测到 {brand_meta['brand']} 模板，已自动补全许可与署名"
            f"（license={args.license or brand_meta['license']}）"
        )
    meta = {
        "templateId": tid,
        "provider": "local",
        "slug": sanitize_id(stem, 48),
        "title": args.title or stem,
        "description": args.description or f"本地导入模板（原路径：{src}）",
        "category": args.category or (brand_meta.get("brand") or "Local"),
        "tags": tags,
        "sourceUrl": src,
        "license": args.license or brand_meta.get("license") or "Local",
        "attribution": args.attribution or brand_meta.get("attribution") or "",
        "bytes": len(blob),
        "sha256": file_sha256(dest_pptx),
        "fetchedAt": time.strftime("%Y-%m-%dT%H:%M:%S"),
        "updatedAt": time.strftime("%Y-%m-%dT%H:%M:%S"),
        "indexed": False,
        "reviewed": False,
    }
    safeio.atomic_write_json(os.path.join(tdir, "meta.json"), meta)
    _register_in_catalog(home, tid, meta)
    print(f"[ok] 已导入本地模板：{tid} → {dest_pptx}")

    if not args.no_index:
        try:
            _run_indexer(home, tid, render_engine=args.render_engine, skip_render=args.skip_render)
        except NonEditableTemplateError as exc:
            if not existed_before:
                if os.path.isdir(tdir):
                    shutil.rmtree(tdir, ignore_errors=True)
                cat = _load_catalog(home)
                if tid in cat["templates"]:
                    cat["templates"].pop(tid, None)
                    _save_catalog(home, cat)
            print(f"[fail] {exc}", file=sys.stderr)
            return 1
    return 0


def cmd_index(args: argparse.Namespace) -> int:
    home = os.path.abspath(os.path.expanduser(args.template_home))
    tid = args.id
    tdir = _template_dir(home, tid)
    if not os.path.isfile(os.path.join(tdir, "template.pptx")):
        print(f"[fail] 全局模板库中不存在模板：{tid}（目录 {tdir}）", file=sys.stderr)
        return 1
    _run_indexer(home, tid, render_engine=args.render_engine, skip_render=args.skip_render, force=args.force)
    return 0


def cmd_list(args: argparse.Namespace) -> int:
    home = os.path.abspath(os.path.expanduser(args.template_home))
    lib = _library_dir(home)
    entries = sorted(os.listdir(lib)) if os.path.isdir(lib) else []
    rows = []
    for entry in entries:
        tdir = os.path.join(lib, entry)
        if not os.path.isfile(os.path.join(tdir, "template.pptx")):
            continue
        meta_path = os.path.join(tdir, "meta.json")
        meta = {}
        if os.path.isfile(meta_path):
            with open(meta_path, "r", encoding="utf-8") as fh:
                meta = json.load(fh)
        idx_path = os.path.join(tdir, "template_index.json")
        reviewed = False
        slides_n = meta.get("slideCount")
        if os.path.isfile(idx_path):
            with open(idx_path, "r", encoding="utf-8") as fh:
                idx_d = json.load(fh)
            reviewed = bool(idx_d.get("reviewed", False))
            slides_n = len(idx_d.get("slides") or [])
        rows.append((
            entry,
            str(meta.get("provider") or "local"),
            str(slides_n if slides_n is not None else "?"),
            "yes" if os.path.isfile(idx_path) else "no",
            "yes" if reviewed else "no",
            str(meta.get("title") or entry),
        ))
    print(f"全局模板库：{home}（共 {len(rows)} 套）")
    if not rows:
        print("  (空) —— 使用 search + fetch 或 import 添加模板。")
        return 0
    print(f"{'ID':<36} | {'来源':<15} | {'页数':>4} | {'索引':<4} | {'复核':<4} | 标题")
    print("-" * 100)
    for r in rows:
        print(f"{r[0]:<36} | {r[1]:<15} | {r[2]:>4} | {r[3]:<4} | {r[4]:<4} | {r[5][:36]}")
    return 0


def cmd_inspect(args: argparse.Namespace) -> int:
    home = os.path.abspath(os.path.expanduser(args.template_home))
    tdir = _template_dir(home, args.id)
    if not os.path.isdir(tdir):
        print(f"[fail] 找不到模板：{args.id}", file=sys.stderr)
        return 1
    for fn in ("meta.json", "template_index.json"):
        p = os.path.join(tdir, fn)
        if os.path.isfile(p):
            print(f"=== {fn} ({p}) ===")
            with open(p, "r", encoding="utf-8") as fh:
                d = json.load(fh)
            if fn == "template_index.json":
                print(f"reviewed={d.get('reviewed')}  size={d.get('slideSizePt')}  blankLayout={d.get('blankLayoutIndex')}")
                for s in d.get("slides") or []:
                    aux = " [AUX]" if s.get("isAuxiliary") else ""
                    photo = " [PHOTO]" if s.get("hasPhotoSlot") else ""
                    print(
                        f"  p{s['slide']:02d}  kind={s['kind']:<10}"
                        f"  textSlots={len(s.get('textSlots') or [])}"
                        f"  imgSlots={len(s.get('imageSlots') or [])}{photo}{aux}"
                    )
            else:
                print(json.dumps(d, ensure_ascii=False, indent=2))
    contact = os.path.join(tdir, "contact.jpg")
    if os.path.isfile(contact):
        print(f"[preview] {contact}")
    return 0


def cmd_brand_check(args: argparse.Namespace) -> int:
    import build_deck
    import theme_lint

    theme_obj, resolved_path = build_deck.resolve_theme(args.brand_theme, os.getcwd())
    ok, msgs = theme_lint.lint_theme_dict(theme_obj)
    print(f"[brand-check] 品牌主题：{args.brand_theme} ({resolved_path}) -> {'PASS' if ok else 'WARN/FAIL'}")
    for ln in msgs:
        print(ln)
    if args.template_id:
        print(
            "\n推荐 Brand/Layout 混搭命令：\n"
            f"  python scripts/build_deck.py --brief brief.json --template-id \"{args.template_id}\" "
            f"--brand-theme \"{args.brand_theme}\" --out out/deck.pptx"
        )
    return 0 if ok else 1


def cmd_remove(args: argparse.Namespace) -> int:
    home = os.path.abspath(os.path.expanduser(args.template_home))
    tdir = _template_dir(home, args.id)
    if not os.path.isdir(tdir):
        print(f"[fail] 找不到模板：{args.id}", file=sys.stderr)
        return 1
    shutil.rmtree(tdir)
    cat = _load_catalog(home)
    cat["templates"].pop(args.id, None)
    _save_catalog(home, cat)
    print(f"[ok] 已从全局模板库移除：{args.id}")
    return 0


# ---------------------------------------------------------------- CLI 装配

def build_parser() -> argparse.ArgumentParser:
    ap = argparse.ArgumentParser(description="自适应 PPTX 模板库管理器（在线检索 / 本地导入 / 索引）")
    ap.add_argument("--template-home", default=default_template_home(),
                    help="全局模板库路径（默认 ~/.adaptive-pptx/templates）")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p_search = sub.add_parser("search", help="多线程并发检索 7 大在线原生可编辑源与本地库并生成预览联系表")
    p_search.add_argument("--q", default="", help="搜索关键词（支持中英文，如 '自然 科普 动物' 或 'annual report'）")
    p_search.add_argument("--source", default="all",
                          help="来源过滤：all 或逗号分隔的 slidescarnival,presentationgo,thepopp,googleslidesthemes,slidesmania,allppt,showeet,local")
    p_search.add_argument("--local-dir", help="临时挂载的本地模板目录")
    p_search.add_argument("--limit", type=int, default=20, help="返回候选总数（默认 20，4×5 联系表；超过 24 自动分页）")
    p_search.add_argument("--sort", default="quality", choices=("quality", "roundrobin"),
                          help="排序模式：quality（默认，100 分综合质量+相关性排序与单源防刷屏）或 roundrobin（多源轮询）")
    p_search.add_argument("--out", required=True, help="候选联系表与 candidates.json 输出目录（绝对路径）")
    p_search.add_argument("--refresh", action="store_true", help="忽略本地索引缓存，强制刷新在线目录")
    p_search.set_defaults(func=cmd_search)

    p_fetch = sub.add_parser("fetch", help="根据用户确认后的编号/ID 下载候选模板入全局库并建索引")
    p_fetch.add_argument("--from-search", required=True, help="search 生成的 candidates.json 路径")
    p_fetch.add_argument("--pick", required=True, help="用户确认选定的候选编号（如 1）或 template_id")
    p_fetch.add_argument("--name", help="自定义入库 template_id")
    p_fetch.add_argument("--no-index", action="store_true", help="只下载，暂不运行 template_index")
    p_fetch.add_argument("--render-engine", default="auto", choices=("auto", "powerpoint", "libreoffice"))
    p_fetch.add_argument("--skip-render", action="store_true", help="建索引时跳过缩略图渲染")
    p_fetch.set_defaults(func=cmd_fetch)

    p_imp = sub.add_parser("import", help="导入本地 .pptx/.potx/.zip 到全局模板库并建索引（自动拒收整页位图模板）")
    p_imp.add_argument("--file", required=True, help="本地 .pptx / .potx / .zip 路径")
    p_imp.add_argument("--name", help="自定义入库 template_id")
    p_imp.add_argument("--title", help="模板显示标题")
    p_imp.add_argument("--description", help="模板说明")
    p_imp.add_argument("--category", help="分类名")
    p_imp.add_argument("--tags", help="逗号分隔的标签")
    p_imp.add_argument("--license", help="授权说明")
    p_imp.add_argument("--attribution", help="尾页署名致谢文本（可选）")
    p_imp.add_argument("--no-index", action="store_true")
    p_imp.add_argument("--render-engine", default="auto", choices=("auto", "powerpoint", "libreoffice"))
    p_imp.add_argument("--skip-render", action="store_true")
    p_imp.set_defaults(func=cmd_import)

    p_idx = sub.add_parser("index", help="对已入库模板重新生成/刷新 template_index.json 与主题色板")
    p_idx.add_argument("--id", required=True, help="template_id")
    p_idx.add_argument("--render-engine", default="auto", choices=("auto", "powerpoint", "libreoffice"))
    p_idx.add_argument("--skip-render", action="store_true")
    p_idx.add_argument("--force", action="store_true", help="忽略并覆盖此前保存的人工复核标注")
    p_idx.set_defaults(func=cmd_index)

    p_ls = sub.add_parser("list", help="列出全局模板库中所有模板")
    p_ls.set_defaults(func=cmd_list)

    p_ins = sub.add_parser("inspect", help="查看某套模板的元信息与页级索引")
    p_ins.add_argument("--id", required=True)
    p_ins.set_defaults(func=cmd_inspect)

    p_rm = sub.add_parser("remove", help="从全局模板库删除某套模板")
    p_rm.add_argument("--id", required=True)
    p_rm.set_defaults(func=cmd_remove)

    p_bc = sub.add_parser("brand-check", help="校验品牌主题 WCAG 对比度并生成 Brand/Layout 混搭命令")
    p_bc.add_argument("--brand-theme", required=True, help="内置主题名或品牌 theme.json 路径")
    p_bc.add_argument("--template-id", help="可选：要绑定的版式模板 ID")
    p_bc.set_defaults(func=cmd_brand_check)

    return ap


def main(argv: list[str] | None = None) -> int:
    ap = build_parser()
    args = ap.parse_args(argv)
    try:
        return int(args.func(args))
    except SystemExit as exc:
        if isinstance(exc.code, str) and exc.code.strip():
            print(exc.code, file=sys.stderr)
        return int(exc.code) if isinstance(exc.code, int) else 1
    except Exception as exc:  # noqa: BLE001
        print(f"[fail] {type(exc).__name__}: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
