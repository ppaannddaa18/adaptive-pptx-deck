#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""retrofit/inventory.py —— 给没有角色名的旧稿补语义名，产出 motion_spec 能吃的 inventory。

和具体稿子无关：尺寸、字号层级、卡片门槛、页码/脚注位置全部按当前页面相对计算；
页版式（archetype）可自动推断，也可用 --archetypes 覆盖。
字号按 run → 段落默认字号 → 占位符/版式/母版 → presentation 默认样式的顺序解析，
标题、第二行标题、副标题、页脚都按页高/正文字号等相对量判定。

用法：
  python scripts/retrofit/inventory.py --deck old.pptx \
      --out build/shapes.json --brief-out build/brief_arch.json --deck-out build/named.pptx
  python scripts/retrofit/inventory.py --deck old.pptx ... --archetypes my_pages.json

--archetypes 是 {"2": "agenda", "3": "section"} 这种「页码 → 版式」映射，
只覆盖自动推断的结果；可用键：cover/agenda/section/kpis/split/process/compare/timeline/bullets/closing。
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
import tempfile
import unicodedata
from collections import Counter

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.exc import PythonPptxError
from pptx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
# 契约 §0.1：retrofit/*.py 先把 scripts 目录加入 sys.path，再复用共享库。
sys.path.insert(0, os.path.dirname(HERE))
import safeio  # noqa: E402
import units  # noqa: E402

EMU = 914400
NUM_RE = re.compile(r"^[\d\s.,%+\-—~万亿万元户笔倍/]*$")
PAGE_RE = re.compile(
    r"^(?:(?:第\s*)?\d{1,4}(?:\s*/\s*\d{1,4})?\s*页?|P\.?\s*\d{1,4})$", re.I)
CANON = {"bg", "title", "title2", "kicker", "num", "rule", "note", "sub",
         "link", "dot", "page"}


def box(sh, warnings=None):
    try:
        left, top, width, height = sh.left, sh.top, sh.width, sh.height
    except (AttributeError, TypeError):
        if warnings is not None:
            warnings.append(f"形状 {getattr(sh, 'name', '?')!r} 缺少几何信息（无 <a:xfrm>），按 0×0 处理")
        return (0.0, 0.0, 0.0, 0.0)
    if left is None or top is None or width is None or height is None:
        if warnings is not None:
            warnings.append(f"形状 {getattr(sh, 'name', '?')!r} 几何字段为空，按 0×0 处理")
        return (0.0, 0.0, 0.0, 0.0)
    return left / EMU, top / EMU, width / EMU, height / EMU


def text_of(sh):
    return sh.text_frame.text.strip() if sh.has_text_frame else ""


def _text_lines(text):
    return [ln.strip() for ln in re.split(r"[\n\r\v]", text or "") if ln.strip()]


def _has_digit(text):
    return any(ch.isdigit() for ch in text or "")


def is_number_text(text):
    """纯数字/数字+标签的多行框：任一行 strip 后是数字串且含数字。"""
    return any(NUM_RE.match(ln) and _has_digit(ln) for ln in _text_lines(text))


def _ax_size(el):
    if el is None:
        return 0.0
    sz = el.get("sz")
    if not sz:
        return 0.0
    try:
        return float(sz) / 100.0
    except (TypeError, ValueError):
        return 0.0


def _para_default_size(p_el):
    if p_el is None:
        return 0.0
    p_pr = p_el.find(qn("a:pPr"))
    size = _ax_size(p_pr.find(qn("a:defRPr")) if p_pr is not None else None)
    if not size:
        size = _ax_size(p_el.find(qn("a:endParaRPr")))
    return size


def _txbody_default_sizes(tx_body):
    if tx_body is None:
        return []
    out = []
    for p_el in tx_body.findall(qn("a:p")):
        size = _para_default_size(p_el)
        if not size:
            for run in p_el.findall(qn("a:r")):
                size = max(size, _ax_size(run.find(qn("a:rPr"))))
        if size > 0:
            out.append(size)
    return out


def _style_tag(ph_type):
    """占位符类型 → 母版 txStyles 的样式容器名。

    SUBTITLE 必须排在 TITLE 之前：pptx 的枚举字符串是 ``"SUBTITLE (4)"``，
    本身也含 ``"TITLE"`` 子串；先匹配 TITLE 会把副标题误判成标题样式，
    继承到标题字号（F63）。副标题、正文、对象占位符都走 bodyStyle。
    """
    name = str(ph_type).upper()
    if "SUBTITLE" in name:
        return "p:bodyStyle"
    if "TITLE" in name:
        return "p:titleStyle"
    if any(k in name for k in ("BODY", "OBJECT")):
        return "p:bodyStyle"
    return "p:otherStyle"


def _placeholder_sizes(sh):
    """版式/母版占位符与母版 txStyles 上的字号（标题/正文继承链）。"""
    try:
        if not getattr(sh, "is_placeholder", False):
            return []
    except Exception:
        return []
    try:
        slide = sh.part.slide
        idx = sh.placeholder_format.idx
        ph_type = sh.placeholder_format.type
    except Exception:
        return []
    sizes = []
    try:
        layout = slide.slide_layout
    except Exception:
        layout = None
    if layout is not None:
        try:
            for ph in layout.placeholders:
                if ph.placeholder_format.idx == idx:
                    sizes.extend(_txbody_default_sizes(
                        ph._element.find(qn("p:txBody"))))
                    break
        except Exception:
            pass
    master = None
    if layout is not None:
        try:
            master = layout.slide_master
        except Exception:
            master = None
    if master is not None:
        try:
            for ph in master.placeholders:
                if ph.placeholder_format.idx == idx:
                    sizes.extend(_txbody_default_sizes(
                        ph._element.find(qn("p:txBody"))))
                    break
        except Exception:
            pass
        try:
            tx_styles = master.element.find(qn("p:txStyles"))
            style = tx_styles.find(qn(_style_tag(ph_type))) if tx_styles is not None else None
            if style is not None:
                for lvl in style.findall(qn("a:lvl1pPr")):
                    size = _ax_size(lvl.find(qn("a:defRPr")))
                    if size > 0:
                        sizes.append(size)
        except Exception:
            pass
    return sizes


def _presentation_default_size(sh):
    try:
        presentation = sh.part.package.presentation_part.presentation
        root = presentation.part._element
    except Exception:
        return 0.0
    default = root.find(qn("p:defaultTextStyle"))
    if default is None:
        return 0.0
    for lvl in default.findall(qn("a:lvl1pPr")):
        size = _ax_size(lvl.find(qn("a:defRPr")))
        if size > 0:
            return size
    return 0.0


def font_max(sh):
    """形状内可见文字的最大字号（pt）：run → 段落 → 占位符继承 → 默认样式。"""
    if not sh.has_text_frame:
        return 0.0
    inherited = _placeholder_sizes(sh)
    inherited_max = max(inherited) if inherited else 0.0
    default = _presentation_default_size(sh)
    best = 0.0
    for par in sh.text_frame.paragraphs:
        if not par.text.strip():
            continue
        run_sizes = []
        unsized = 0
        for run in par.runs:
            try:
                size = run.font.size
            except Exception:
                size = None
            if size:
                run_sizes.append(size.pt)
            else:
                unsized += 1
        par_size = _para_default_size(par._p)
        pbest = max(run_sizes) if run_sizes else 0.0
        if par_size:
            pbest = max(pbest, par_size)
        if unsized or (not run_sizes and not par_size):
            pbest = max(pbest, inherited_max, default)
        best = max(best, pbest)
    return best


def _fill_alpha(sh):
    try:
        sp_pr = sh._element.spPr
    except Exception:
        return 100000
    if sp_pr is None:
        return 100000
    solid_fill = sp_pr.find(qn("a:solidFill"))
    if solid_fill is None:
        return 100000
    alpha = solid_fill.find(".//" + qn("a:alpha"))
    if alpha is None:
        return 100000
    try:
        return int(alpha.get("val"))
    except (TypeError, ValueError):
        return 100000


def solid(sh):
    """是否有可读的纯色填充（不看透明度）。"""
    try:
        fill = sh.fill
    except Exception:
        return False
    try:
        return fill.type == 1
    except Exception:
        return False


def opaque(sh):
    """纯色且不透明度 100%，才可用于遮挡判定。"""
    return solid(sh) and _fill_alpha(sh) >= 100000


def is_oval(sh):
    try:
        return sh.auto_shape_type is not None and "OVAL" in str(sh.auto_shape_type)
    except Exception:
        return False


def is_picture_placeholder(sh):
    if sh.shape_type != MSO_SHAPE_TYPE.PLACEHOLDER:
        return False
    try:
        if "PICTURE" in str(sh.placeholder_format.type):
            return True
    except Exception:
        pass
    try:
        return sh._element.find(".//" + qn("p:pic")) is not None
    except Exception:
        return False


def is_card_shape(sh, shape_area, slide_area):
    """纯色容器（AUTO_SHAPE/FREEFORM），非整幅背景，面积过门槛。"""
    if sh.shape_type not in (MSO_SHAPE_TYPE.AUTO_SHAPE, MSO_SHAPE_TYPE.FREEFORM):
        return False
    if shape_area >= 0.9 * slide_area:
        return False
    return solid(sh) and shape_area >= 0.0015 * slide_area


def est_text_width(text, fs):
    """按字符类型估算文字实际宽度（in）；CJK/全角约 1em，ASCII 约 0.55em。"""
    em = fs / 72.0
    best = 0.0
    for line in _text_lines(text):
        width = 0.0
        for ch in line:
            if unicodedata.east_asian_width(ch) in ("W", "F") or ord(ch) >= 0x2E80:
                width += em
            else:
                width += 0.55 * em
        best = max(best, width)
    return best


def overlap(a, b):
    w = min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0])
    h = min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1])
    return max(0.0, w) * max(0.0, h)


def _v_gap(a, b):
    """两个框的垂直间距；重叠按 0 处理。"""
    if a[1] <= b[1]:
        return max(0.0, b[1] - (a[1] + a[3]))
    return max(0.0, a[1] - (b[1] + b[3]))


def covered_by_opaque(shapes, boxes, slide_area):
    """被上方不透明整幅色块完全盖住的形状（半透明遮罩不算）。"""
    hidden = set()
    full = [(i, boxes[i]) for i, sh in enumerate(shapes)
            if boxes[i][2] * boxes[i][3] >= 0.9 * slide_area and opaque(sh)]
    for i, b in enumerate(boxes):
        for j, fb in full:
            if j <= i:
                continue
            if (b[0] >= fb[0] - 0.02 and b[1] >= fb[1] - 0.02
                    and b[0] + b[2] <= fb[0] + fb[2] + 0.02
                    and b[1] + b[3] <= fb[1] + fb[3] + 0.02):
                hidden.add(i)
                break
    return hidden


def _title_block(cands, boxes, fss, texts, W, H):
    """把同字号、同左边界、上下相邻的候选连成标题块；返回 (块, 最高分)。"""
    parent = {i: i for i in cands}

    def find(i):
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    def union(a, b):
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[rb] = ra

    for pos, a in enumerate(cands):
        for b in cands[pos + 1:]:
            if abs(fss[a] - fss[b]) > 2.0:
                continue
            if abs(boxes[a][0] - boxes[b][0]) > 0.05 * W:
                continue
            limit = min(1.8 * fss[a] / 72.0, 0.15 * H)
            if _v_gap(boxes[a], boxes[b]) <= limit + 1e-9:
                union(a, b)
    groups = {}
    for i in cands:
        groups.setdefault(find(i), []).append(i)
    best, best_score = None, -1.0
    for members in groups.values():
        score = max(fss[i] * min(boxes[i][2], est_text_width(texts[i], fss[i]))
                    for i in members)
        if score > best_score:
            best, best_score = members, score
    return best or [], max(best_score, 0.0)


def _subtitle_set(cands, boxes, fss, shapes, title_bottom, H, W):
    """副标题组：首行靠近标题底边，同排或同列相邻行都算组。"""
    if not cands:
        return set()
    parent = {i: i for i in cands}

    def find(i):
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    def union(a, b):
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[rb] = ra

    for pos, a in enumerate(cands):
        for b in cands[pos + 1:]:
            same_row = abs(boxes[a][1] - boxes[b][1]) <= 0.03 * H
            same_col = abs(boxes[a][0] - boxes[b][0]) <= 0.05 * W
            if same_row or (same_col and _v_gap(boxes[a], boxes[b]) <= 0.18 * H + 1e-9):
                union(a, b)
    groups = {}
    for i in cands:
        groups.setdefault(find(i), []).append(i)
    out = set()
    for members in groups.values():
        seed = any(title_bottom - 0.02 * H <= boxes[i][1] <= title_bottom + 0.18 * H
                   for i in members)
        if seed:
            out.update(members)
    return out


def classify_all(slide, W, H, warnings=None):
    shapes = list(slide.shapes)
    boxes = [box(s, warnings=warnings) for s in shapes]
    area = W * H
    hidden = covered_by_opaque(shapes, boxes, area)
    texts = [text_of(s) for s in shapes]
    fss = [font_max(s) for s in shapes]
    text_idxs = [i for i in range(len(shapes)) if texts[i] and fss[i] > 0]
    height_pt = H * 72.0

    def is_furniture(i):
        y = boxes[i][1]
        return y <= 0.06 * H or y >= 0.90 * H

    number_idxs = {i for i in text_idxs if is_number_text(texts[i])}
    # 标题只可能在上半页，KPI 大数字/大字标签通常在下半页；它们不得抬高标题门槛。
    content = [fss[i] for i in text_idxs
               if i not in hidden and i not in number_idxs and not is_furniture(i)
               and boxes[i][1] <= 0.5 * H]
    content_max = max(content) if content else 0.0
    title_threshold = max(0.022 * height_pt, 0.9 * content_max)

    # 标题候选：非数字、上半页、字号达到相对门槛；短标题放宽宽度。
    cands = []
    for i in text_idxs:
        if i in hidden or i in number_idxs:
            continue
        b = boxes[i]
        fs = fss[i]
        if b[1] > 0.5 * H or fs < title_threshold:
            continue
        effective_w = min(b[2], est_text_width(texts[i], fs))
        short = len(re.sub(r"\s+", "", texts[i])) <= 4
        if short:
            if fs < 0.9 * content_max:
                continue
        elif effective_w < 0.12 * W:
            continue
        cands.append(i)

    block, _ = _title_block(cands, boxes, fss, texts, W, H)
    block.sort(key=lambda i: (boxes[i][1], boxes[i][0]))
    title_idx = block[0] if block else None
    title2_idx = block[1] if len(block) > 1 else None
    title_size = fss[title_idx] if title_idx is not None else 0.0
    title_y = boxes[title_idx][1] if title_idx is not None else 0.0
    title_bottom = max((boxes[i][1] + boxes[i][3] for i in block), default=0.0)

    remain = [fss[i] for i in text_idxs
               if i not in hidden and i not in block and i not in number_idxs
               and not is_furniture(i)]
    remain.sort()
    if remain:
        median = remain[(len(remain) - 1) // 2]
    else:
        median = 0.02 * height_pt
    if median <= 0:
        median = 0.02 * height_pt

    # 副标题候选：单段落、短框、窄框、字号在标题的 45%–85%。
    sub_cands = []
    if title_idx is not None and title_size > 0:
        for i in text_idxs:
            if i in hidden or i in block or i in number_idxs:
                continue
            b = boxes[i]
            fs = fss[i]
            if not (0.45 * title_size <= fs < 0.85 * title_size):
                continue
            if b[1] >= 0.75 * H or b[3] > 1.5 * fs / 72.0 + 1e-9:
                continue
            if b[2] > 0.60 * W:
                continue
            paras = [p for p in shapes[i].text_frame.paragraphs if p.text.strip()]
            if len(paras) != 1:
                continue
            sub_cands.append(i)
    sub_idxs = _subtitle_set(sub_cands, boxes, fss, shapes, title_bottom, H, W)

    roles = []
    for i, sh in enumerate(shapes):
        b = boxes[i]
        x, y, w, h = b
        t = texts[i]
        fs = fss[i]
        a = w * h

        if i in hidden:
            roles.append(("b", "t", "hidden"))
            continue
        if a >= 0.9 * area and solid(sh):
            roles.append(("f", "bg", "static"))
            continue
        if t and PAGE_RE.match(t) and (
                x + w >= 0.9 * W and (y >= 0.88 * H or y <= 0.06 * H)):
            roles.append(("p", "page", "static"))
            continue
        if t and y >= 0.90 * H and (fs <= 0.60 * median or fs <= 9.0):
            roles.append(("f", "note", "static"))
            continue
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            roles.append(("c", "fig", "fig"))
            continue
        if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
            roles.append(("c", "fig", "fig") if a < 0.9 * area
                         else ("a", "bg", "static"))
            continue
        if sh.shape_type in (MSO_SHAPE_TYPE.CHART, MSO_SHAPE_TYPE.TABLE) \
                or is_picture_placeholder(sh):
            roles.append(("c", "fig", "fig"))
            continue
        if not t and (w < 0.04 or h < 0.04):
            if y < 0.3 * H and w >= 0.06 * W:
                roles.append(("k", "rule", "rule"))
            elif w >= 0.25 * W and h < 0.03:
                roles.append(("l", "rule", "line"))
            elif h >= 0.1 * H and w < 0.03:
                roles.append(("l", "link", "line"))
            else:
                roles.append(("l", "tick", "line"))
            continue
        if is_oval(sh) and max(w, h) <= 0.08 * min(W, H):
            roles.append(("q", "dot", "dot"))
            continue
        if is_card_shape(sh, a, area):
            roles.append(("r", "card", "card"))
            continue
        if t:
            if i == title_idx:
                roles.append(("t", "title", "title"))
                continue
            if i == title2_idx:
                roles.append(("t", "title2", "title"))
                continue
            if i in sub_idxs:
                roles.append(("s", "sub", "sub"))
                continue
            if is_number_text(t) and _has_digit(t) \
                    and fs >= max(20.0, 1.3 * median):
                roles.append(("n", "num", "num"))
                continue
            if title_idx is not None and y < title_y - 0.04 \
                    and fs <= 0.72 * title_size:
                roles.append(("k", "kicker", "kicker"))
                continue
            if fs >= 1.15 * median:
                roles.append(("b", "t", "body"))
            elif fs >= 0.9 * median:
                roles.append(("b", "s", "body"))
            else:
                roles.append(("b", "xs", "body"))
            continue

        roles.append(("b", "dec", "body"))
    return shapes, boxes, roles


def infer_archetype(page, roles, shape_count, total):
    kinds = Counter(kind for _, _, kind in roles)
    nums = sum(1 for r, c, _ in roles if r == "n")
    cards = sum(1 for r, c, _ in roles if r == "r")
    pics = sum(1 for r, c, _ in roles if r == "c")
    if page == 1:
        return "cover"
    if page == total and cards <= 2:
        return "closing"
    if kinds.get("dot", 0) >= 3 and cards <= 2 and nums <= 1:
        return "timeline"
    if shape_count <= 16 and kinds.get("title") and cards <= 2:
        return "section"
    if nums >= 3:
        return "kpis"
    if pics and (cards >= 2 or kinds.get("body", 0) >= 4):
        return "split"
    if cards >= 4 and nums == 0:
        return "compare"
    return "bullets"


def _keep_picture_name(sh, role, old, used):
    if sh.shape_type != MSO_SHAPE_TYPE.PICTURE:
        return False
    if old in used or not re.fullmatch(r"[ac]_[a-z]+\d*", old or ""):
        return False
    want = "a_" if role == "a" else ("c_" if role == "c" else "")
    return bool(want) and old.startswith(want)


def _save_deck_bytes(prs, deck_out):
    """把改名后的 deck 存到同目录临时文件并读回字节；不直接写 deck_out。

    ``prs.save()`` 先落到 ``deck_out`` 同目录的暂存文件（保证同卷、可 ``os.replace``），
    读回校验是 pptx（ZIP）后删除暂存文件；最终字节交给 ``safeio.commit_files``
    与 inventory/brief 成组提交（契约 §3.2），避免出现 deck 已换、清单还是旧的。
    """
    parent = os.path.dirname(os.path.abspath(deck_out))
    os.makedirs(parent, exist_ok=True)
    fd, stage = tempfile.mkstemp(
        prefix=os.path.basename(deck_out) + ".", suffix=".stage.pptx", dir=parent)
    os.close(fd)
    try:
        prs.save(stage)
        with open(stage, "rb") as handle:
            data = handle.read()
    finally:
        try:
            os.remove(stage)
        except OSError:
            pass          # 暂存文件清理失败不影响已读回的字节，提交层另有校验
    if not data.startswith(b"PK"):
        raise safeio.CommitError(f"deck 暂存文件不是有效 pptx：{stage}")
    return data


def _run(args):
    """执行一次 retrofit：先查路径身份，再分类形状，最后成组提交三份产物。"""
    # 契约 §2.2：写文件之前一次检查全部「读 × 写」「写 × 写」关键路径对。
    safeio.require_distinct([
        (args.deck, args.out),
        (args.deck, args.brief_out),
        (args.deck, args.deck_out),
        (args.out, args.brief_out),
        (args.out, args.deck_out),
        (args.brief_out, args.deck_out),
    ], context="retrofit/inventory")

    prs = Presentation(args.deck)
    if not prs.slide_width or not prs.slide_height:
        raise ValueError("deck 缺少页面尺寸（slide_width / slide_height）")
    W, H = prs.slide_width / EMU, prs.slide_height / EMU
    # 页面尺寸恒用点；形状几何是英寸。两者的换算只经 units，避免跨单位相除（F64）。
    width_pt = round(W * 72, 2)
    height_pt = round(H * 72, 2)
    page_area = units.page_area_in2(width_pt, height_pt)

    overrides = {}
    if args.archetypes:
        with open(args.archetypes, encoding="utf-8-sig") as fh:
            overrides = {int(k): v for k, v in json.load(fh).items()}

    slides_out, brief_pages, inv_warnings = [], [], []
    total = len(prs.slides)
    for page, slide in enumerate(prs.slides, 1):
        shapes, boxes, roles = classify_all(slide, W, H, warnings=inv_warnings)
        containers = [i for i, (r, _, _) in enumerate(roles) if r == "r"]
        unit_names = {}
        for i, (role, comp, kind) in enumerate(roles):
            b = boxes[i]
            cx, cy = b[0] + b[2] / 2, b[1] + b[3] / 2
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
            elif kind == "title":
                unit_names[i] = "title"

        counters, seq, used = Counter(), 0, set()
        entries = []
        for i, sh in enumerate(shapes):
            role, comp, kind = roles[i]
            if role == "b" and comp == "dec" and args.static_decor:
                role, kind = "f", "static"
            counters[f"{role}_{comp}"] += 1
            n = counters[f"{role}_{comp}"]
            seq += 1
            old = sh.name or ""
            keep_morph = bool(old.startswith("!") and old not in used)
            keep_pic = (not keep_morph) and _keep_picture_name(sh, role, old, used)
            if keep_morph or keep_pic:
                name = old
            elif comp == "page":
                name = "p_page" if page == 1 else f"p_page{page}"
            elif comp in CANON and n == 1:
                name = f"{role}_{comp}"
            else:
                name = f"{role}_{comp}{seq}"
            if not (keep_morph or keep_pic):
                bump = seq
                while name in used:
                    bump += 1
                    name = f"{role}_{comp}{bump}"
            used.add(name)
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE and not (keep_morph or keep_pic) \
                    and re.fullmatch(r"[ac]_[a-z]+\d*", old or ""):
                print(f"[warn] 图片名与角色不一致：{old} → {name}")
            sh.name = name
            x, y, w, h = boxes[i]
            entry = {"name": name, "role": role, "unit": unit_names.get(i),
                     "x": round(x, 3), "y": round(y, 3),
                     "w": round(w, 3), "h": round(h, 3)}
            # area 是无量纲比例（契约 §1.1）；超过上限说明形状确实比两页还大，
            # 这种情况不写 area（字段可选），让消费方按几何重算，避免被当成带量纲面积。
            ratio = units.area_ratio(w, h, page_area)
            if ratio <= units.AREA_SANITY_MAX:
                entry["area"] = round(ratio, 4)
            else:
                print(f"[warn] {name} 面积是页面的 {ratio:.2f} 倍，超过比例上限 "
                      f"{units.AREA_SANITY_MAX}，不写 area 交由消费方按几何重算")
            entries.append(entry)

        arch = overrides.get(page) or infer_archetype(page, roles, len(shapes), total)
        slides_out.append({"index": page, "archetype": arch, "shapes": entries})
        brief_pages.append({"archetype": arch})

    # 契约 §1.1：几何是英寸、页面尺寸是点、area 是无量纲比例，必须如实声明（F64）。
    # 显式输出 warnings / degraded（扫描器本身不代表构建降级，degraded=False）。
    inv = {
        "formatVersion": units.FORMAT_VERSION,
        "geometryUnit": "in",
        "producer": "retrofit/inventory",
        "widthPt": width_pt,
        "heightPt": height_pt,
        "warnings": inv_warnings,
        "degraded": False,
        "slides": slides_out,
    }
    brief = {"pages": brief_pages}

    deck_bytes = _save_deck_bytes(prs, args.deck_out)
    backups = safeio.commit_files({
        args.out: inv,
        args.brief_out: brief,
        args.deck_out: deck_bytes,
    }, backup_suffix=".pre-retrofit")

    c = Counter(s["role"] for sl in slides_out for s in sl["shapes"])
    print(f"[ok] {sum(len(s['shapes']) for s in slides_out)} 形状 · {total} 页 → {args.deck_out}")
    print(f"     画布 {W:.2f}x{H:.2f}in · 角色 {dict(sorted(c.items()))}")
    print("     版式 " + ", ".join(f"{s['index']}:{s['archetype']}" for s in slides_out))
    if backups:
        print("     备份 " + ", ".join(backups))
    return 0


def main(argv: list[str] | None = None) -> int:
    """CLI 入口；返回进程退出码（契约 §0.2/§0.3：库异常 → [fail] + 1）。"""
    ap = argparse.ArgumentParser()
    ap.add_argument("--deck", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--brief-out", required=True)
    ap.add_argument("--deck-out", required=True)
    ap.add_argument("--archetypes", help='JSON：{"3": "section", ...}')
    ap.add_argument("--static-decor", action="store_true",
                    help="把装饰保持在静态（默认让装饰参与入场）")
    args = ap.parse_args(argv)

    try:
        return _run(args)
    except (safeio.SafeIOError, units.UnitsError, PythonPptxError,
            OSError, ValueError, TypeError, KeyError) as exc:
        print(f"[fail] {type(exc).__name__}: {exc}")
        return 1
    except Exception as exc:  # CLI 边界兜底：不得以裸 traceback 结束（契约 §0.2）
        print(f"[fail] {type(exc).__name__}: {exc}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
