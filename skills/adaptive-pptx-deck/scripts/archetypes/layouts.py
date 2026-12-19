"""Archetypes sub-module (auto-split from monolithic archetypes.py)."""
from __future__ import annotations

from .common import *  # noqa: F401,F403
from .common import (
    _bg_image, _block, _c, _card, _col, _cover_watermark, _dialect,
    _draw_takeaway_strip, _eff, _est_lines, _figure, _format_unit,
    _header, _is_dark, _item_body, _item_head, _scrim_overlay,
    _side_image_card, _try_item_icon, _ts, _watermark,
)

def agenda(ctx, page):
    """杂志级目录页：左栏具设计感锚点 + 右栏开放呼吸目录。"""
    dialect = _dialect(ctx)
    items = page.get("items") or page.get("kpis") or []
    n = len(items)
    lx, lw = _col(ctx, 1, 4)

    top = _header(ctx, page, top=0.0, cols=(1, 4))

    # 左栏背景锚定（有 side_image 时放精致配图卡替代重复大号水印，否则回退原水印）
    img_y = max(top + 0.04, 0.44)
    has_side_img = _side_image_card(ctx, page, (lx, img_y, lw, max(0.24, 0.85 - img_y)))
    if dialect == "morandi":
        if not has_side_img:
            by = max(top + 0.038, 0.245)
            add_rect(ctx.slide, ctx.box(lx, by, lw, 0.86 - by), ctx.theme,
                     gradient={"angle": 135, "stops": [(0.0, _c(ctx, "grad_from"), 0.28),
                                                       (1.0, _c(ctx, "grad_to"), 0.28)]},
                     radius=12, name="a_band")
            _watermark(ctx, ctx.box(lx + 0.02, by + 0.04, lw - 0.052, 0.805 - by),
                       f"{n:02d}", name="a_wm", color=_c(ctx, "accent"), alpha=0.14,
                       align="right", anchor="bottom", size=122 * ctx.scale)
    elif dialect == "swiss":
        if not has_side_img:
            _watermark(ctx, ctx.box(lx, 0.46, lw, 0.40), f"{n:02d}", name="a_wm",
                       color=_c(ctx, "text"), alpha=0.065, align="left", anchor="bottom",
                       size=164 * ctx.scale)
    elif dialect == "navy":
        add_rect(ctx.slide, ctx.box(lx + lw + 0.018, 0.04, 0.0018, 0.82), ctx.theme,
                 gradient={"angle": 90, "stops": [(0.0, _c(ctx, "accent"), 0.55),
                                                  (1.0, _c(ctx, "hair"), 0.08)]},
                 name="a_band")
        if not has_side_img:
            _watermark(ctx, ctx.box(lx, 0.48, lw, 0.38), f"{n:02d}", name="a_wm",
                       color=_c(ctx, "accent"), alpha=0.09, align="left", anchor="bottom",
                       size=148 * ctx.scale)
    else:
        add_rect(ctx.slide, ctx.box(lx + lw + 0.018, 0.04, 0.0015, 0.82), ctx.theme,
                 fill=_c(ctx, "hair"), name="a_band")
        if not has_side_img:
            _watermark(ctx, ctx.box(lx, 0.48, lw, 0.38), f"{n:02d}", name="a_wm",
                       color=_c(ctx, "accent"), alpha=0.07, align="left", anchor="bottom",
                       size=148 * ctx.scale)

    if n == 0:
        return

    rx0, rw0 = _col(ctx, 5, 8)
    extra_pad = 0.024 if dialect in ("navy", "academic") else 0.006
    rx, rw = rx0 + extra_pad, rw0 - extra_pad
    cols = 1 if n <= 5 else 2
    rows = math.ceil(n / cols)
    avail = 0.82
    row_h = min(0.185, avail / rows) if cols == 1 else min(0.165, avail / rows)
    total_h = row_h * rows
    y0 = max(0.04, 0.04 + (avail - total_h) * 0.38)
    hair_h = 0.0016

    if cols == 1:
        for i, item in enumerate(items):
            y = y0 + i * row_h
            if i > 0:
                add_rect(ctx.slide, ctx.box(rx, y - 0.014, rw, hair_h), ctx.theme,
                         fill=_c(ctx, "hair"), name=f"k_sep{i}")
            add_text(ctx.slide, ctx.box(rx, y + 0.004, 0.068, 0.064), f"{i + 1:02d}",
                     ctx.theme, name=f"n_toc{i}", size=_ts(ctx, "index") * 1.05,
                     color=_c(ctx, "accent"), bold=True, anchor="top",
                     fit=False, font="num")
            ih = _item_head(item)
            ib = _item_body(item)
            title_h = 0.052 if ib else row_h * 0.68
            add_text(ctx.slide, ctx.box(rx + 0.074, y + 0.008, rw - 0.074, title_h),
                     ih or ib, ctx.theme, name=f"b_toc{i}",
                     size=_ts(ctx, "h") * 1.08, bold=True, anchor="top", fit=True)
            if ih and ib:
                add_text(ctx.slide, ctx.box(rx + 0.074, y + title_h + 0.006,
                                            rw - 0.074, max(0.045, row_h - title_h - 0.025)),
                         ib, ctx.theme, name=f"s_toc{i}",
                         size=max(_ts(ctx, "caption") * 1.12, 10.0), color=_c(ctx, "muted"),
                         line_spacing=1.28, fit=True)
    else:
        cgap = 0.03
        cw = (rw - cgap) / 2
        for i, item in enumerate(items):
            col = i // rows
            row = i % rows
            x = rx + col * (cw + cgap)
            y = y0 + row * row_h
            if row > 0:
                add_rect(ctx.slide, ctx.box(x, y - 0.008, cw, hair_h), ctx.theme,
                         fill=_c(ctx, "hair"), name=f"k_sep{i}")
            add_text(ctx.slide, ctx.box(x, y + 0.004, 0.054, 0.058), f"{i + 1:02d}",
                     ctx.theme, name=f"n_toc{i}", size=_ts(ctx, "index") * 0.85,
                     color=_c(ctx, "accent"), bold=True, anchor="top",
                     fit=False, font="num")
            ih = _item_head(item)
            ib = _item_body(item)
            title_h = row_h * (0.44 if (ih and ib) else 0.72)
            add_text(ctx.slide, ctx.box(x + 0.058, y + 0.006, cw - 0.058, title_h),
                     ih or ib, ctx.theme, name=f"b_toc{i}",
                     size=_ts(ctx, "h"), bold=True, anchor="top", fit=True)
            if ih and ib:
                add_text(ctx.slide, ctx.box(x + 0.058, y + title_h + 0.004,
                                            cw - 0.058, row_h * 0.42),
                         ib, ctx.theme, name=f"s_toc{i}",
                         size=_ts(ctx, "caption"), color=_c(ctx, "muted"),
                         line_spacing=1.25, fit=True)


def kpis(ctx, page):
    """关键指标（彻底去方框化）：左侧 4.5 栏主角视觉块 + 右侧 7.2 栏开放式无框数字矩阵。"""
    top = _header(ctx, page, cols=(1, 7))
    lead = page.get("lead")
    if lead:
        lx, lw = _col(ctx, 8, 5)
        lead_y = 0.048
        lead_h = max(0.095, top - 0.064)
        add_rect(ctx.slide, ctx.box(lx - 0.014, lead_y + 0.006, 0.0018, lead_h - 0.012),
                 ctx.theme, fill=_c(ctx, "hair"), name="a_band")
        add_text(ctx.slide, ctx.box(lx, lead_y, lw, lead_h), lead,
                 ctx.theme, name="b_lead", size=_ts(ctx, "body"),
                 color=_c(ctx, "muted"), anchor="middle", line_spacing=1.32, fit=True)

    items = page.get("items") or page.get("kpis") or []
    if len(items) > 5:
        raise SystemExit(f"kpis 一页最多 5 项，收到 {len(items)} 项；请拆页或合并指标。")
    n = len(items)
    if n == 0:
        return

    h = min(0.47, 0.84 - top - 0.03)
    y = top + max(0.048, (0.87 - top - h) * 0.42)

    def _resolve_item_accent(val):
        if not val or not isinstance(val, str):
            return None
        s = val.strip()
        if s in (ctx.theme.get("colors") or {}):
            return _c(ctx, s)
        hx = s.lstrip("#").upper()
        if len(hx) == 6 and all(ch in "0123456789ABCDEF" for ch in hx):
            return hx
        return None

    def _draw_metric(i, item, bx, by, bw, bh, *, is_hero=False, top_rule=True):
        if not isinstance(item, dict):
            item = {"label": "", "value": str(item)}
        custom_acc = _resolve_item_accent(item.get("accent"))
        if is_hero:
            if custom_acc:
                _card(ctx, ctx.box(bx, by, bw, bh), name=f"r_card{i}", fill=custom_acc)
            else:
                _card(ctx, ctx.box(bx, by, bw, bh), name=f"r_card{i}", highlight=True)
        elif top_rule:
            # 开放式无外框：仅顶部一条精致结构线（优先采用 item.accent）
            rule_col = custom_acc or (_c(ctx, "text") if _dialect(ctx) == "swiss" else _c(ctx, "hair"))
            rule_h = 0.0045 if (_dialect(ctx) == "swiss" or custom_acc) else 0.0025
            add_rect(ctx.slide, ctx.box(bx, by, bw, rule_h), ctx.theme,
                     fill=rule_col, name=f"k_accent{i}")

        pad_x = 0.028 if is_hero else 0.004
        if is_hero and custom_acc:
            hero_fg = contrast_fg(custom_acc, ctx.theme)
            fg_main = fg_sub = fg_unit = hero_fg
        else:
            fg_main = _c(ctx, "on_accent") if is_hero else (custom_acc or _c(ctx, "text"))
            fg_sub = _c(ctx, "on_accent") if is_hero else _c(ctx, "muted")
            fg_unit = _c(ctx, "on_accent") if is_hero else (
                _c(ctx, "muted") if _is_dark(ctx) else _c(ctx, "dim")
            )

        compact = (not is_hero) and bh < 0.28
        note = item.get("note")
        if compact:
            # 5 项 2×2 紧凑子指标：按 bh 比例切分 label / value / note 三区，严禁纵向重叠
            lab_y = by + 0.016
            lab_h = max(0.036, bh * 0.21)
            note_h = (max(0.044, bh * 0.26) if note else 0.010)
            note_y = by + bh - note_h - 0.004
            value_y = lab_y + lab_h + 0.006
            value_h = max(0.048, note_y - value_y - 0.006)
        else:
            lab_y = by + (0.046 if is_hero else 0.030)
            lab_h = 0.060
            note_h = (0.084 if is_hero else 0.070) if note else 0.015
            note_y = by + bh - (0.090 if is_hero else 0.076)
            value_y = lab_y + 0.058
            value_h = max(0.07, (note_y if note else (by + bh - 0.014)) - value_y - 0.008)

        lab_para = [Para(item.get("label") or "", opacity=0.90 if is_hero else 1.0, bold=True)]
        add_text(ctx.slide, ctx.box(bx + pad_x, lab_y, bw - 2 * pad_x, lab_h),
                 lab_para, ctx.theme, name=f"b_lab{i}",
                 size=max(_ts(ctx, "caption") * (1.08 if compact else 1.18), 9.6 if compact else 10.6),
                 color=fg_sub, bold=True, fit=True)

        raw_value = item.get("value")
        if raw_value is None:
            ctx.warn("KPI_VALUE", slot=f"n_val{i}", material=item.get("label") or "",
                     reason="缺少数值 value", action="使用「—」占位")
        value = "—" if raw_value is None else str(raw_value)
        unit_txt = _format_unit(item.get("unit") or "")

        box_w_pt = (bw - 2 * pad_x) * ctx.iw
        box_h_pt = value_h * ctx.ih
        base_kpi = _ts(ctx, "kpi") * (1.36 if is_hero else (0.94 if compact else 1.08))
        value_size = fit_size([value], box_w_pt, box_h_pt, base_kpi,
                              min_size=14, line_spacing=1.0, space_after=0)
        unit_size = max(9.5, round(value_size * 0.29, 1))
        if unit_txt:
            while value_size > 14 and (
                text_units(value, value_size) + text_units(unit_txt, unit_size)
            ) > box_w_pt:
                value_size -= 1
                unit_size = max(9.5, round(value_size * 0.29, 1))

        runs = [{"text": value, "size": value_size, "color": fg_main, "bold": True}]
        if unit_txt:
            runs.append({"text": unit_txt, "size": unit_size,
                         "color": fg_unit, "bold": False,
                         "opacity": 0.88 if is_hero else 1.0})
        add_text(ctx.slide, ctx.box(bx + pad_x, value_y, bw - 2 * pad_x, value_h),
                 [{"text": f"{value}{unit_txt}", "runs": runs, "size": value_size}],
                 ctx.theme, name=f"n_val{i}", size=value_size, bold=True,
                 anchor="middle", fit=False, font="num")
        if note:
            note_para = [Para(note, opacity=0.88 if is_hero else 1.0)]
            add_text(ctx.slide, ctx.box(bx + pad_x, note_y, bw - 2 * pad_x, note_h),
                     note_para, ctx.theme, name=f"s_note{i}",
                     size=max(_ts(ctx, "caption") * (1.00 if compact else 1.08), 9.0 if compact else 9.8),
                     color=fg_sub, line_spacing=1.22 if compact else 1.26, fit=True)

    if n == 1:
        hx, hw = _col(ctx, 2, 10)
        _draw_metric(0, items[0], hx, y, hw, h, is_hero=True)
        return

    # 首项占左 4.5 栏主角视觉块
    hx, hw = _col(ctx, 1, 4.5)
    _draw_metric(0, items[0], hx, y, hw, h, is_hero=True)

    # 其余 1~4 项放右侧 7.2 栏开放式排版（彻底去方框）
    rx, rw = _col(ctx, 5.8, 7.2)
    rest = items[1:]
    m = len(rest)
    if m <= 3:
        cgap = 0.036
        cw = (rw - cgap * (m - 1)) / m
        for j, item in enumerate(rest):
            cx = rx + j * (cw + cgap)
            if j > 0:
                add_rect(ctx.slide, ctx.box(cx - cgap / 2, y + 0.04, 0.0014, h - 0.08),
                         ctx.theme, fill=_c(ctx, "hair"), name=f"k_vsep{j + 1}")
            _draw_metric(j + 1, item, cx, y, cw, h, is_hero=False)
    else:
        # 4 个次级指标（共 5 项）：右侧 2×2 开放数字矩阵
        cgap, rgap = 0.04, 0.04
        cw = (rw - cgap) / 2
        ch = (h - rgap) / 2
        for j, item in enumerate(rest):
            col, row = j % 2, j // 2
            cx = rx + col * (cw + cgap)
            cy = y + row * (ch + rgap)
            _draw_metric(j + 1, item, cx, cy, cw, ch, is_hero=False)


def bignumber(ctx, page):
    """画报级焦点大数字页：告别死板大灰块，4 套主题各自配专属舞台。"""
    dialect = _dialect(ctx)
    flip = bool(page.get("flip", False))
    num_cols = (6.5, 6.5) if flip else (1, 6.5)
    txt_cols = (1, 5.0) if flip else (8, 5.0)
    nx, nw = _col(ctx, *num_cols)

    # 按方言构造左侧数字舞台
    if dialect == "swiss":
        # 瑞士海报：开放纸面 + 顶底 2.5pt 粗黑夹线（零灰方框）
        add_rect(ctx.slide, ctx.box(nx, 0.10, nw, 0.0055), ctx.theme,
                 fill=_c(ctx, "text"), name="r_panel0")
        add_rect(ctx.slide, ctx.box(nx, 0.835, nw, 0.0055), ctx.theme,
                 fill=_c(ctx, "text"), name="a_band")
    elif dialect == "academic":
        # 学术专著：极纯净纸面留白 + 右侧精致纵线分隔，无沉重色块
        div_x = nx - 0.022 if flip else (nx + nw + 0.022)
        add_rect(ctx.slide, ctx.box(div_x, 0.12, 0.0018, 0.70), ctx.theme,
                 fill=_c(ctx, "hair"), name="a_band")
        add_rect(ctx.slide, ctx.box(nx, 0.10, nw, 0.003), ctx.theme,
                 fill=_c(ctx, "accent"), name="r_panel0")
    elif dialect == "navy":
        # 深蓝鎏金：微透渐变建筑展台 + 精致金线顶沿
        add_rect(ctx.slide, ctx.box(nx, 0.10, nw, 0.74), ctx.theme,
                 gradient={"angle": 135, "stops": [(0.0, _c(ctx, "panel_hi"), 0.95),
                                                   (1.0, _c(ctx, "panel"), 0.85)]},
                 line=_c(ctx, "hair"), width=0.75, radius=4,
                 shadow=_eff(ctx, "shadow"), name="r_card0")
    else:
        # 莫兰迪：柔和粉蓝错位底衬 + 大圆角温润燕麦画卡
        add_rect(ctx.slide, ctx.box(nx + 0.018, 0.13, nw, 0.72), ctx.theme,
                 gradient={"angle": 35, "stops": [(0.0, _c(ctx, "grad_from"), 0.42),
                                                  (1.0, _c(ctx, "grad_to"), 0.42)]},
                 radius=14, name="a_band")
        _card(ctx, ctx.box(nx, 0.10, nw, 0.72), name="r_card0",
              fill=_c(ctx, "panel"), radius=14)

    raw_val = page.get("value", page.get("number"))
    if raw_val is None:
        ctx.warn("KPI_VALUE", slot="n_val0", material=page.get("label", page.get("title", "")),
                 reason="bignumber 缺少 value", action="使用「—」占位")
    value = "—" if raw_val is None else str(raw_val)
    unit_txt = _format_unit(page.get("unit") or "")
    box_w_pt = (nw - 0.05) * ctx.iw
    box_h_pt = 0.60 * ctx.ih
    val_sz = fit_size([value], box_w_pt, box_h_pt, _ts(ctx, "hero"),
                      min_size=32, line_spacing=1.0, space_after=0)
    unit_sz = max(16.0, round(val_sz * 0.24, 1))
    if unit_txt:
        while val_sz > 32 and (
            text_units(value, val_sz) + text_units(unit_txt, unit_sz)
        ) > box_w_pt:
            val_sz -= 2
            unit_sz = max(16.0, round(val_sz * 0.24, 1))

    runs = [{"text": value, "size": val_sz, "color": _c(ctx, "accent"), "bold": True}]
    if unit_txt:
        runs.append({"text": unit_txt, "size": unit_sz,
                     "color": _c(ctx, "muted"), "bold": False})
    add_text(ctx.slide, ctx.box(nx + 0.025, 0.14, nw - 0.05, 0.66),
             [{"text": f"{value}{unit_txt}", "runs": runs, "size": val_sz}],
             ctx.theme, name="n_val0", size=val_sz, bold=True,
             align="center", anchor="middle", fit=False, font="num")

    top = _header(ctx, page, top=0.16, cols=txt_cols)
    rx, rw = _col(ctx, *txt_cols)
    y = top + 0.026
    label = page.get("label")
    if label:
        add_text(ctx.slide, ctx.box(rx, y, rw, 0.068), label, ctx.theme,
                 name="b_lab0", size=_ts(ctx, "h") * 1.16, bold=True, fit=True)
        y += 0.078
    body = page.get("text") or page.get("body")
    if body:
        body_h = max(0.08, 0.74 - y)
        add_text(ctx.slide, ctx.box(rx, y, rw, body_h), body, ctx.theme,
                 name="b_t0", size=_ts(ctx, "body") * 1.04, color=_c(ctx, "muted"),
                 line_spacing=1.42, fit=True)
    if page.get("note"):
        add_text(ctx.slide, ctx.box(rx, 0.75, rw, 0.07), page["note"], ctx.theme,
                 name="s_note0", size=_ts(ctx, "caption") * 1.02, color=_c(ctx, "dim"),
                 anchor="bottom", fit=True)


def split(ctx, page):
    """图文/图数分栏：纸面主题直接融纸通透展示图表，暗色/画册主题用精致面板承托。"""
    dialect = _dialect(ctx)
    top = _header(ctx, page)
    try:
        ratio = float(page.get("ratio", 0.52))
    except (TypeError, ValueError):
        ratio = 0.52
    ratio = max(0.25, min(0.72, ratio))
    side = page.get("image_side", "left")
    is_chart = bool(page.get("chart"))
    has_cap = bool(page.get("caption"))

    if is_chart:
        if side == "left":
            fig_x, txt_x = 0.0, ratio + 0.020
            txt_w = 1.0 - txt_x
        else:
            fig_x, txt_x = 1.0 - ratio + 0.016, 0.0
            txt_w = 1.0 - ratio - 0.020
        fig_w = ratio - 0.012
        fig_y = top + 0.010
        fig_h = min(0.60, (0.835 if has_cap else 0.89) - fig_y)
        if dialect in ("navy", "morandi"):
            _card(ctx, ctx.box(fig_x, fig_y, fig_w, fig_h), name="r_figbox")
            pad_x, pad_y = 0.010, 0.012
        else:
            # swiss / academic：图表直接通透融入纸面，仅画细腻分隔线
            pad_x, pad_y = 0.002, 0.006
            div_x = (fig_x + fig_w + 0.012) if side == "left" else (fig_x - 0.012)
            add_rect(ctx.slide, ctx.box(div_x, fig_y, 0.0015, fig_h + (0.04 if has_cap else 0.0)),
                     ctx.theme, fill=_c(ctx, "hair"), name="r_figbox")
        _figure(ctx, page, (fig_x + pad_x, fig_y + pad_y, fig_w - 2 * pad_x, fig_h - 2 * pad_y))
        if has_cap:
            add_text(ctx.slide, ctx.box(fig_x, fig_y + fig_h + 0.016, fig_w, 0.045),
                     page["caption"], ctx.theme, name="s_cap", size=_ts(ctx, "caption"),
                     color=_c(ctx, "muted"), fit=True)
    else:
        if side == "left":
            fx, fw = 0.010, ratio - 0.010
            # 将满幅图片右边缘换算回 ctx.box 归一化坐标并留出净空，彻底消除图文重叠
            img_right_in_box = (ratio * ctx.W - ctx.m) / max(1.0, ctx.iw)
            txt_x = max(0.0, min(0.78, img_right_in_box + 0.028))
            txt_w = max(0.18, 1.0 - txt_x)
        else:
            fw = ratio
            fx = 1.0 - fw
            img_left_in_box = (fx * ctx.W - ctx.m) / max(1.0, ctx.iw)
            txt_x = 0.0
            txt_w = max(0.18, min(0.78, img_left_in_box - 0.028))
        top_full = (ctx.m + top * ctx.ih) / ctx.H
        fy = max(0.19, top_full + 0.015)
        cap_floor = 0.84 if has_cap else 0.91
        fh = max(0.32, cap_floor - fy)
        _figure(ctx, page, (fx, fy, fw, fh), full_coord=True)
        if has_cap:
            cap_x = 0.0 if side == "left" else (1.0 - ratio + 0.02)
            cap_w = ratio - 0.03
            add_text(ctx.slide, ctx.box(cap_x, 0.85, cap_w, 0.045),
                     page["caption"], ctx.theme, name="s_cap", size=_ts(ctx, "caption"),
                     color=_c(ctx, "muted"), fit=True)

    raw_blocks = list(page.get("blocks") or [])
    blocks = []
    for blk in raw_blocks:
        if isinstance(blk, dict):
            blocks.append(blk)
        elif isinstance(blk, str):
            blocks.append({"h": _item_head(blk), "t": _item_body(blk)})
        elif blk is not None:
            blocks.append({"h": "", "t": str(blk)})
    if page.get("body"):
        blocks = [{"h": page.get("body_heading", ""), "t": page["body"]}] + blocks
    callout = page.get("callout")
    cy = (0.765 if len(blocks) <= 2 else 0.795) if callout else None
    text_bottom = (cy - 0.028) if callout else 0.90

    y = top + 0.018
    if blocks:
        avail = text_bottom - y
        natural = 0.20 if len(blocks) <= 2 else 0.17
        if natural * len(blocks) <= avail:
            gap = min(0.042, (avail - natural * len(blocks)) / (len(blocks) + 1))
            y += gap * 0.75
            step = natural + gap
            head_h, body_h = 0.048, natural - 0.056
        else:
            step = avail / len(blocks)
            head_h = min(0.046, step * 0.36)
            body_h = step - head_h - 0.008
            if body_h < 0.038:
                raise SystemExit(
                    f"split 页内容过多：{len(blocks)} 个块在剩余高度里放不下；请拆页或减少块。")
        idx_w = 0.038
        for i, block in enumerate(blocks):
            if i > 0:
                add_rect(ctx.slide, ctx.box(txt_x, y - 0.016, txt_w, 0.0014), ctx.theme,
                         fill=_c(ctx, "hair"), name=f"k_sep{i}")
            add_text(ctx.slide, ctx.box(txt_x, y, idx_w, head_h), f"{i + 1:02d}",
                     ctx.theme, name=f"n_idx{i}", size=_ts(ctx, "h") * 1.08,
                     color=_c(ctx, "accent"), bold=True, anchor="middle",
                     fit=False, font="num")
            if block.get("h"):
                add_text(ctx.slide, ctx.box(txt_x + idx_w, y, txt_w - idx_w, head_h),
                         block["h"], ctx.theme, name=f"b_h{i}", size=_ts(ctx, "h") * 1.02,
                         bold=True, anchor="middle", fit=True)
            if block.get("t"):
                add_text(ctx.slide, ctx.box(txt_x + idx_w, y + head_h + 0.006, txt_w - idx_w, body_h),
                         block["t"], ctx.theme, name=f"b_t{i}", size=_ts(ctx, "body") * 0.93,
                         color=_c(ctx, "muted"), line_spacing=1.36, fit=True)
            y += step

    if callout:
        call_h = 0.074
        add_rect(ctx.slide, ctx.box(txt_x, cy, 0.006, call_h), ctx.theme,
                 fill=_c(ctx, "accent"), name="r_callout")
        add_text(ctx.slide, ctx.box(txt_x + 0.020, cy, txt_w - 0.020, call_h),
                 callout, ctx.theme, name="b_call", size=_ts(ctx, "body") * 1.06,
                 color=_c(ctx, "text"), bold=True, anchor="middle",
                 line_spacing=1.26, fit=True)


def process(ctx, page):
    """流程推进（去盒子化）：水平贯通轨道 + 方言步骤徽章 + 开放式分栏文字 + 轻量结论带。"""
    dialect = _dialect(ctx)
    top = _header(ctx, page)
    steps_data = page.get("steps") or page.get("items") or []
    if len(steps_data) > 4:
        raise SystemExit(f"process 一页最多 4 步，收到 {len(steps_data)} 步；请拆页或合并步骤。")
    n = max(1, len(steps_data))
    gap = 0.026
    cw = (1.0 - gap * (n - 1)) / n
    take = page.get("takeaway")

    track_y = top + (0.112 if take else 0.150)
    badge_pt = 38 * ctx.scale
    bw, bh = badge_pt / ctx.iw, badge_pt / ctx.ih

    # 水平贯通主轴线（连接第一步徽章中心到最后一步徽章中心）
    x_first = bw / 2
    x_last = (n - 1) * (cw + gap) + bw / 2
    if n > 1:
        p1 = (ctx.box(x_first, 0, 0, 0)[0], ctx.box(0, track_y, 0, 0)[1])
        p2 = (ctx.box(x_last, 0, 0, 0)[0], ctx.box(0, track_y, 0, 0)[1])
        track_col = _c(ctx, "muted") if dialect == "swiss" else _c(ctx, "hair")
        add_line(ctx.slide, p1, p2, ctx.theme, color=track_col,
                 width=1.8, name="l_tl")

    content_top = track_y + bh / 2 + 0.048
    content_bottom = 0.725 if take else 0.855
    rem_h = max(0.20, content_bottom - content_top)

    for i, step in enumerate(steps_data):
        x = i * (cw + gap)
        # 方言差异化步骤徽章
        if dialect == "swiss":
            # 瑞士朱红实心方章
            add_rect(ctx.slide, ctx.box(x, track_y - bh / 2, bw, bh), ctx.theme,
                     fill=_c(ctx, "accent"), radius=0, name=f"q_dot{i}")
            badge_fg = _c(ctx, "on_accent")
        elif dialect == "navy":
            # 深蓝鎏金：深底金边圆环
            add_circle(ctx.slide, ctx.box(x, track_y - bh / 2, bw, bh), ctx.theme,
                       fill=_c(ctx, "panel_hi"), line=_c(ctx, "accent"), width=1.8,
                       name=f"q_dot{i}")
            badge_fg = _c(ctx, "accent")
        elif dialect == "academic":
            # 学术专著：纯棉纸底 + 墨绿细框圆徽
            add_circle(ctx.slide, ctx.box(x, track_y - bh / 2, bw, bh), ctx.theme,
                       fill=_c(ctx, "bg"), line=_c(ctx, "accent"), width=1.6,
                       name=f"q_dot{i}")
            badge_fg = _c(ctx, "accent")
        else:
            # 莫兰迪：温润陶红圆徽
            add_circle(ctx.slide, ctx.box(x, track_y - bh / 2, bw, bh), ctx.theme,
                       fill=_c(ctx, "accent"), name=f"q_dot{i}")
            badge_fg = _c(ctx, "on_accent")

        badge_box = ctx.box(x, track_y - bh / 2, bw, bh)
        if not _try_item_icon(ctx, step, badge_box, name=f"q_icon{i}", color=badge_fg):
            add_text(ctx.slide, badge_box, f"{i + 1:02d}",
                     ctx.theme, name=f"n_step{i}", size=_ts(ctx, "h") * 1.02,
                     color=badge_fg, bold=True, align="center", anchor="middle",
                     fit=False, font="num")

        # 栏间极细纵分隔线（建立开放网格秩序，无需套封闭方框）
        if i > 0:
            add_rect(ctx.slide, ctx.box(x - gap / 2, content_top, 0.0014, rem_h * 0.66),
                     ctx.theme, fill=_c(ctx, "hair"), name=f"k_vsep{i}")

        is_emph = isinstance(step, dict) and bool(step.get("emphasis"))
        pad_e = 0.012 if is_emph else 0.0
        if is_emph:
            add_rect(ctx.slide, ctx.box(x, content_top - 0.014, cw, rem_h + 0.014), ctx.theme,
                     fill=_c(ctx, "panel_hi"), opacity=0.72 if not _is_dark(ctx) else 0.85,
                     radius=float(ctx.geo("radius") or 0), name=f"r_card{i}")
            add_rect(ctx.slide, ctx.box(x, content_top - 0.014, cw, 0.0046), ctx.theme,
                     fill=_c(ctx, "accent"), name=f"k_accent{i}")

        add_text(ctx.slide, ctx.box(x + pad_e, content_top, cw - 2 * pad_e, 0.068),
                 _item_head(step), ctx.theme, name=f"b_h{i}",
                 size=_ts(ctx, "h") * 1.24,
                 color=_c(ctx, "accent") if is_emph else _c(ctx, "text"),
                 bold=True, anchor="top", font="head", fit=True)
        add_text(ctx.slide, ctx.box(x + pad_e, content_top + 0.082, cw - 2 * pad_e, rem_h - 0.082),
                 _item_body(step), ctx.theme, name=f"b_t{i}",
                 size=_ts(ctx, "body") * 0.92,
                 color=_c(ctx, "text") if is_emph else _c(ctx, "muted"),
                 line_spacing=1.44, fit=True)

    if take:
        _draw_takeaway_strip(ctx, take, y=0.755, h=0.084)


def steps(ctx, page):
    """落地保障/清单（高定执行台账 Editorial Ledger，去厚重堆叠卡片）。"""
    dialect = _dialect(ctx)
    top = _header(ctx, page, cols=(1, 4))
    items = page.get("steps") or page.get("items") or []
    if len(items) > 4:
        raise SystemExit(f"steps 一页最多 4 条，收到 {len(items)} 条；请拆页或合并。")

    lx, lw = _col(ctx, 1, 4)
    n = max(1, len(items))
    take = page.get("takeaway")
    take_bottom = top + 0.02
    if take:
        take_sz = _ts(ctx, "h") * 1.22
        est_l = _est_lines(take, take_sz, (lw - 0.024) * ctx.iw)
        bar_h = min(0.20, max(0.088, est_l * 0.052))
        take_h = min(0.32, max(bar_h + 0.03, 0.16))
        add_rect(ctx.slide, ctx.box(lx, top + 0.036, 0.006, bar_h), ctx.theme,
                 fill=_c(ctx, "accent"), name="r_take")
        add_text(ctx.slide, ctx.box(lx + 0.024, top + 0.032, lw - 0.024, take_h),
                 take, ctx.theme, name="b_take", size=take_sz,
                 bold=True, color=_c(ctx, "text"), anchor="top",
                 line_spacing=1.36, fit=True, font="head")
        take_bottom = top + 0.032 + take_h
    # 左下角：根据 take_bottom 动态避让，防止长标题时与 side_image / 水印碰撞
    card_y = max(0.55, take_bottom + 0.025)
    card_h = 0.87 - card_y
    if card_h >= 0.18:
        if not _side_image_card(ctx, page, (lx, card_y, lw, card_h)):
            _watermark(ctx, ctx.box(lx, card_y + 0.01, lw, card_h), f"{n:02d}", name="a_wm",
                       color=_c(ctx, "accent") if dialect != "swiss" else _c(ctx, "text"),
                       alpha=0.075 if dialect != "navy" else 0.10,
                       align="left", anchor="bottom", size=144 * ctx.scale)

    rx, rw = _col(ctx, 5, 8)
    y0, bottom = 0.04, 0.89
    row_h = (bottom - y0) / n
    dot_pt = 30 * ctx.scale
    dw, dh = dot_pt / ctx.iw, dot_pt / ctx.ih

    for i, item in enumerate(items):
        y = y0 + i * row_h
        is_emph = isinstance(item, dict) and bool(item.get("emphasis"))
        # 顶边/行间极细台账线
        add_rect(ctx.slide, ctx.box(rx, y, rw, 0.0028 if (i == 0 or is_emph) else 0.0014), ctx.theme,
                 fill=_c(ctx, "accent") if is_emph else (
                     _c(ctx, "text") if (i == 0 and dialect == "swiss") else _c(ctx, "hair")
                 ),
                 name=f"k_sep{i}")
        # 主重点条目（emphasis=true）给强调浅底+左竖条，否则仅偶数行轻底纹
        if is_emph:
            add_rect(ctx.slide, ctx.box(rx, y + 0.003, rw, row_h - 0.006), ctx.theme,
                     fill=_c(ctx, "panel_hi"), opacity=0.82 if not _is_dark(ctx) else 0.90,
                     name=f"r_card{i}")
            add_rect(ctx.slide, ctx.box(rx, y + 0.003, 0.0055, row_h - 0.006), ctx.theme,
                     fill=_c(ctx, "accent"), name=f"k_accent{i}")
        elif i % 2 == 1:
            add_rect(ctx.slide, ctx.box(rx, y + 0.002, rw, row_h - 0.004), ctx.theme,
                     fill=_c(ctx, "panel_hi"), opacity=0.45 if not _is_dark(ctx) else 0.55,
                     name=f"r_card{i}")
        cy = y + row_h / 2
        dx = rx + 0.014
        if dialect == "swiss":
            add_rect(ctx.slide, ctx.box(dx, cy - dh / 2, dw, dh), ctx.theme,
                     fill=_c(ctx, "accent"), radius=0, name=f"q_dot{i}")
        else:
            add_circle(ctx.slide, ctx.box(dx, cy - dh / 2, dw, dh), ctx.theme,
                       fill=_c(ctx, "accent"), name=f"q_dot{i}")
        step_box = ctx.box(dx, cy - dh / 2, dw, dh)
        if not _try_item_icon(ctx, item, step_box, name=f"q_icon{i}", color=_c(ctx, "on_accent")):
            add_text(ctx.slide, step_box, f"{i + 1:02d}", ctx.theme,
                     name=f"n_step{i}", size=max(_ts(ctx, "body") * 0.96, 11.0),
                     color=_c(ctx, "on_accent"), bold=True, align="center",
                     anchor="middle", fit=False, font="num")
        hx = dx + dw + 0.018
        hw = rw * 0.24
        bx = hx + hw + 0.016
        bw = (rx + rw - 0.014) - bx
        add_text(ctx.slide, ctx.box(hx, y + 0.012, hw, row_h - 0.024),
                 _item_head(item), ctx.theme, name=f"b_h{i}",
                 size=_ts(ctx, "h") * (1.08 if is_emph else 1.04),
                 color=_c(ctx, "accent") if is_emph else _c(ctx, "text"),
                 bold=True, anchor="middle", fit=True)
        add_text(ctx.slide, ctx.box(bx, y + 0.012, bw, row_h - 0.024),
                 _item_body(item), ctx.theme, name=f"b_t{i}",
                 size=_ts(ctx, "body"), color=_c(ctx, "text") if is_emph else _c(ctx, "muted"),
                 anchor="middle", line_spacing=1.30, fit=True)


def compare(ctx, page):
    """决策对决：四套方言分化（瑞士粗顶线 / 学术三线表 / 深蓝鎏金卡 / 莫兰迪柔圆卡）+ 醒目维标。"""
    dialect = _dialect(ctx)
    top = _header(ctx, page)
    rows = page.get("rows") or []
    raw_heads = page.get("heads")
    if isinstance(raw_heads, (list, tuple)):
        heads = [
            str(raw_heads[0]) if len(raw_heads) >= 1 else "A",
            str(raw_heads[1]) if len(raw_heads) >= 2 else "B",
        ]
    elif raw_heads:
        heads = [str(raw_heads), "B"]
    else:
        heads = ["A", "B"]
    hl_raw = str(page.get("highlight", "b")).lower()
    hl_col = 0 if hl_raw == "a" else (1 if hl_raw == "b" else -1)

    has_label = any("label" in r for r in rows)
    if page.get("native_table"):
        take = page.get("takeaway")
        limit = 0.785 if take else 0.885
        y0 = top + 0.020
        if has_label:
            tbl_headers = [str(page.get("label_header") or "维度"), str(heads[0]), str(heads[1])]
            tbl_rows = [[str(r.get("label", "")), str(r.get("a", "")), str(r.get("b", ""))] for r in rows]
            col_w = [0.22, 0.39, 0.39]
            hl_c = (1 + hl_col) if hl_col in (0, 1) else None
        else:
            tbl_headers = [str(heads[0]), str(heads[1])]
            tbl_rows = [[str(r.get("a", "")), str(r.get("b", ""))] for r in rows]
            col_w = [0.5, 0.5]
            hl_c = hl_col if hl_col in (0, 1) else None
        add_table(
            ctx.slide,
            ctx.box(0.0, y0, 1.0, max(0.18, limit - y0)),
            tbl_headers,
            tbl_rows,
            ctx.theme,
            name="c_table",
            col_widths=col_w,
            highlight_col=hl_c,
            zebra=bool(page.get("zebra", True)),
            bordered=bool(page.get("bordered", False)),
            scale=ctx.scale,
        )
        if take:
            _draw_takeaway_strip(ctx, take)
        return

    if has_label:
        lab_x, lab_w = _col(ctx, 1, 2)
        c0_x, c0_w = _col(ctx, 3, 4.65)
        c1_x, c1_w = _col(ctx, 8.35, 4.65)
    else:
        lab_x, lab_w = 0.0, 0.0
        c0_x, c0_w = _col(ctx, 1, 5.65)
        c1_x, c1_w = _col(ctx, 7.35, 5.65)
    col_x = [c0_x, c1_x]
    col_w = [c0_w, c1_w]

    take = page.get("takeaway")
    limit = 0.785 if take else 0.89
    card_y = top + 0.016
    card_h = limit - card_y
    band_h = 0.084
    rad = float(ctx.geo("radius") or 0)

    for c in range(2):
        is_hl = (c == hl_col)
        if dialect == "swiss":
            if is_hl:
                add_rect(ctx.slide, ctx.box(col_x[c], card_y, col_w[c], card_h), ctx.theme,
                         fill=_c(ctx, "panel_hi"), line=_c(ctx, "accent"), width=1.6,
                         radius=0, name=f"r_col{c}")
            else:
                # 瑞士基线栏：无封闭外框，仅粗黑结构顶线
                add_rect(ctx.slide, ctx.box(col_x[c], card_y, col_w[c], 0.005), ctx.theme,
                         fill=_c(ctx, "text"), name=f"k_accent{c}")
        elif dialect == "academic":
            # 学术三线表：基线无竖边，推荐栏轻米纸底+墨绿顶底线
            if is_hl:
                add_rect(ctx.slide, ctx.box(col_x[c], card_y, col_w[c], card_h), ctx.theme,
                         fill=_c(ctx, "panel_hi"), line=None, radius=0, name=f"r_col{c}")
                add_rect(ctx.slide, ctx.box(col_x[c], card_y, col_w[c], 0.0045), ctx.theme,
                         fill=_c(ctx, "accent"), name=f"k_accent{c}")
            else:
                add_rect(ctx.slide, ctx.box(col_x[c], card_y, col_w[c], 0.003), ctx.theme,
                         fill=_c(ctx, "hair"), name=f"k_accent{c}")
        elif dialect == "navy":
            if is_hl:
                _card(ctx, ctx.box(col_x[c], card_y, col_w[c], card_h), name=f"r_col{c}",
                      fill=_c(ctx, "panel_hi"), line=_c(ctx, "accent"), width=1.2, line_opacity=0.72)
            else:
                add_rect(ctx.slide, ctx.box(col_x[c], card_y, col_w[c], card_h), ctx.theme,
                         fill=_c(ctx, "panel"), line=_c(ctx, "hair"), width=0.65,
                         line_opacity=0.65, radius=rad, name=f"r_col{c}")
        else:
            # morandi：柔色圆角卡
            if is_hl:
                _card(ctx, ctx.box(col_x[c], card_y, col_w[c], card_h), name=f"r_col{c}",
                      fill=_c(ctx, "panel"), line=_c(ctx, "accent"), width=1.1,
                      line_opacity=0.65, radius=12)
            else:
                add_rect(ctx.slide, ctx.box(col_x[c], card_y, col_w[c], card_h), ctx.theme,
                         fill=_c(ctx, "panel_hi"), opacity=0.45, line=_c(ctx, "hair"),
                         width=0.6, line_opacity=0.55, radius=12, name=f"r_col{c}")

        add_text(ctx.slide, ctx.box(col_x[c] + 0.022, card_y + 0.008, col_w[c] - 0.044, band_h - 0.008),
                 heads[c], ctx.theme, name=f"b_head{c}", size=_ts(ctx, "h") * 1.16,
                 bold=True, color=_c(ctx, "accent") if is_hl else _c(ctx, "muted"),
                 align="center", anchor="middle", fit=True, font="head")

    # 中间 VS 圆形徽标
    vs_pt = 30 * ctx.scale
    vw, vh = vs_pt / ctx.iw, vs_pt / ctx.ih
    mid_x = (col_x[0] + col_w[0] + col_x[1]) / 2
    mid_y = card_y + band_h / 2
    vs_shp = add_circle(ctx.slide, ctx.box(mid_x - vw / 2, mid_y - vh / 2, vw, vh),
                        ctx.theme, fill=_c(ctx, "accent"), name="q_vs")
    vtf = vs_shp.text_frame
    vtf.word_wrap = False
    vtf.margin_left = vtf.margin_right = vtf.margin_top = vtf.margin_bottom = 0
    vtf.vertical_anchor = MSO_ANCHOR.MIDDLE
    vp = vtf.paragraphs[0]
    vp.alignment = PP_ALIGN.CENTER
    vrun = vp.add_run()
    vrun.text = "VS"
    set_run_font(vrun, latin=ctx.theme["fonts"].get("num_latin") or ctx.theme["fonts"]["latin"],
                 cjk=ctx.theme["fonts"]["cjk"], size=9.0 * ctx.scale,
                 color=_c(ctx, "on_accent"), bold=True)

    n = max(1, len(rows))
    row_top = card_y + band_h + 0.004
    row_h = min(0.145, (card_y + card_h - row_top - 0.012) / n)
    for j, row in enumerate(rows):
        y = row_top + j * row_h
        for c in range(2):
            is_hl = (c == hl_col)
            rule_col = _c(ctx, "accent") if (j == 0 and is_hl) else _c(ctx, "hair")
            add_rect(ctx.slide, ctx.box(col_x[c] + 0.022, y, col_w[c] - 0.044,
                                        0.0028 if (j == 0 and is_hl) else 0.0014),
                     ctx.theme, fill=rule_col, opacity=0.80 if j == 0 else 0.65,
                     name=f"k_ruler{c}_{j}")
        if has_label:
            add_text(ctx.slide, ctx.box(lab_x, y, lab_w - 0.014, row_h),
                     str(row.get("label", "")), ctx.theme,
                     name=f"b_lab{j}", size=_ts(ctx, "body") * 1.02,
                     color=_c(ctx, "text"), bold=True,
                     align="right", anchor="middle", fit=True)
        for c, key in enumerate(("a", "b")):
            add_text(ctx.slide, ctx.box(col_x[c] + 0.024, y, col_w[c] - 0.048, row_h),
                     str(row.get(key, "")), ctx.theme, name=f"b_row{c}_{j}",
                     size=_ts(ctx, "body") * (1.06 if c == hl_col else 1.0),
                     color=_c(ctx, "text") if c == hl_col else _c(ctx, "muted"),
                     bold=(c == hl_col), align="center", anchor="middle",
                     line_spacing=1.26, fit=True)

    if take:
        _draw_takeaway_strip(ctx, take)


def timeline(ctx, page):
    """季度路线图（彻底去大空箱）：视觉居中大节点 + 无缝竖向引线 + 饱满里程碑文案。"""
    top = _header(ctx, page)
    items = page.get("items") or page.get("kpis") or []
    if len(items) > 5:
        raise SystemExit(f"timeline 一页最多 5 个节点，收到 {len(items)} 个；请拆页或合并节点。")
    n = max(1, len(items))

    raw_cur = page.get("current")
    cur = 0
    if isinstance(raw_cur, int) and not isinstance(raw_cur, bool):
        cur = max(0, min(n - 1, raw_cur))
    elif isinstance(raw_cur, str):
        for idx, it in enumerate(items):
            if isinstance(it, dict) and str(it.get("phase") or "").strip() == raw_cur.strip():
                cur = idx
                break

    card_gap = 0.026
    cw = (1.0 - card_gap * (n - 1)) / n
    centers = [i * (cw + card_gap) + cw / 2 for i in range(n)]
    base_y = max(top + 0.20, 0.43)

    # 主轨与进度段（仅 >= 2 个节点时绘制水平贯通轨，避免单节点画出 0 长度线段）
    p_start = (ctx.box(centers[0], 0, 0, 0)[0], ctx.box(0, base_y, 0, 0)[1])
    if n > 1:
        p_end = (ctx.box(centers[-1], 0, 0, 0)[0], ctx.box(0, base_y, 0, 0)[1])
        add_line(ctx.slide, p_start, p_end, ctx.theme, color=_c(ctx, "hair"),
                 width=2.2, name="l_tl")
    if cur > 0 and n > 1:
        p_prog_end = (ctx.box(centers[cur], 0, 0, 0)[0], ctx.box(0, base_y, 0, 0)[1])
        add_line(ctx.slide, p_start, p_prog_end, ctx.theme,
                 color=_c(ctx, "accent"), width=3.2, name="l_prog")

    node_pt = 22 * ctx.scale
    nw, nh = node_pt / ctx.iw, node_pt / ctx.ih
    ring_pt = 36 * ctx.scale
    rw_n, rh_n = ring_pt / ctx.iw, ring_pt / ctx.ih

    stem_top = base_y + nh / 2 + 0.010
    text_y = base_y + 0.095
    text_h = 0.205

    for i, item in enumerate(items):
        if not isinstance(item, dict):
            item = {"phase": f"阶段 {i + 1}", "text": str(item)}
        cx = centers[i]
        done = (i <= cur)
        is_cur = (i == cur)
        if is_cur:
            # 当前焦点阶段外光环
            add_circle(ctx.slide, ctx.box(cx - rw_n / 2, base_y - rh_n / 2, rw_n, rh_n),
                       ctx.theme, fill=_c(ctx, "accent"), opacity=0.18, name=f"q_ring{i}")
        add_circle(ctx.slide, ctx.box(cx - nw / 2, base_y - nh / 2, nw, nh),
                   ctx.theme, fill=_c(ctx, "accent") if done else _c(ctx, "bg"),
                   line=None if done else _c(ctx, "accent"), width=2.2,
                   name=f"q_node{i}")
        add_text(ctx.slide, ctx.box(cx - cw / 2, base_y - 0.132, cw, 0.072),
                 item.get("phase") or "", ctx.theme, name=f"b_ph{i}",
                 size=_ts(ctx, "h") * (1.38 if is_cur else 1.18),
                 color=_c(ctx, "accent") if done else _c(ctx, "muted"),
                 bold=True, align="center", anchor="bottom", fit=True, font="num")
        # 竖向引线停在卡片顶沿/文字正上方，不侵入正文框
        stem_bot = (text_y - 0.004) if is_cur else (text_y + 0.006)
        p_t1 = (ctx.box(cx, 0, 0, 0)[0], ctx.box(0, stem_top, 0, 0)[1])
        p_t2 = (ctx.box(cx, 0, 0, 0)[0], ctx.box(0, stem_bot, 0, 0)[1])
        add_line(ctx.slide, p_t1, p_t2, ctx.theme,
                 color=_c(ctx, "accent") if is_cur else _c(ctx, "hair"),
                 width=1.6 if is_cur else 1.0, name=f"l_tick{i}")

        kx = i * (cw + card_gap)
        if is_cur:
            # 唯独当前阶段给轻盈焦点托底，其余阶段通透开放排版
            _card(ctx, ctx.box(kx, text_y, cw, text_h), name=f"r_card{i}",
                  fill=_c(ctx, "panel_hi") if _dialect(ctx) == "swiss" else _c(ctx, "panel"),
                  line=_c(ctx, "accent"), width=1.1, line_opacity=0.70)
        add_text(ctx.slide, ctx.box(kx + 0.012, text_y + 0.016, cw - 0.024, text_h - 0.032),
                 item.get("text") or "", ctx.theme, name=f"b_tl{i}",
                 size=_ts(ctx, "body") * (1.12 if is_cur else 1.06),
                 color=_c(ctx, "text") if done else _c(ctx, "muted"),
                 bold=is_cur, align="center", anchor="middle",
                 line_spacing=1.36, fit=True)


def bullets(ctx, page):
    """观点/风险页：去生硬黑方框，左栏大号视觉引语+底角锚点 + 右栏开放式呼吸编号列表。"""
    dialect = _dialect(ctx)
    # 保留原始字符串条目，使 _item_head/_item_body 正常支持「标题：正文」冒号自动拆分
    items = list(page.get("items") or [])
    takeaway = page.get("takeaway")

    if takeaway:
        top = _header(ctx, page, cols=(1, 5))
        lx, lw = _col(ctx, 1, 5)
        # 左侧结论锚点：按主题方言呈现饱满引语块
        ty = top + 0.044
        th = 0.255
        if dialect == "swiss":
            add_rect(ctx.slide, ctx.box(lx, ty, 0.010, th), ctx.theme,
                     fill=_c(ctx, "accent"), name="r_take")
            add_text(ctx.slide, ctx.box(lx + 0.026, ty, lw - 0.026, th),
                     takeaway, ctx.theme, name="b_take", size=_ts(ctx, "h") * 1.15,
                     color=_c(ctx, "text"), bold=True, anchor="middle",
                     line_spacing=1.36, fit=True, font="head")
        elif dialect == "academic":
            add_rect(ctx.slide, ctx.box(lx, ty, lw, th), ctx.theme,
                     fill=_c(ctx, "panel_hi"), name="r_take")
            add_rect(ctx.slide, ctx.box(lx, ty, lw, 0.004), ctx.theme,
                     fill=_c(ctx, "accent"), name="k_take")
            add_text(ctx.slide, ctx.box(lx + 0.018, ty + 0.022, lw - 0.036, th - 0.044),
                     takeaway, ctx.theme, name="b_take", size=_ts(ctx, "h") * 1.03,
                     color=_c(ctx, "accent"), bold=True, anchor="middle",
                     line_spacing=1.38, fit=True, font="head")
        elif dialect == "navy":
            add_rect(ctx.slide, ctx.box(lx, ty, lw, th), ctx.theme,
                     fill=_c(ctx, "panel_hi"), line=_c(ctx, "accent"), width=0.9,
                     line_opacity=0.60, radius=4, name="r_take")
            add_text(ctx.slide, ctx.box(lx + 0.018, ty + 0.022, lw - 0.036, th - 0.044),
                     takeaway, ctx.theme, name="b_take", size=_ts(ctx, "h") * 1.03,
                     color=_c(ctx, "text"), bold=True, anchor="middle",
                     line_spacing=1.38, fit=True, font="head")
        else:
            add_rect(ctx.slide, ctx.box(lx, ty, lw, th), ctx.theme,
                     fill=_c(ctx, "panel_hi"), radius=12, name="r_take")
            add_text(ctx.slide, ctx.box(lx + 0.018, ty + 0.022, lw - 0.036, th - 0.044),
                     takeaway, ctx.theme, name="b_take", size=_ts(ctx, "h") * 1.03,
                     color=_c(ctx, "accent"), bold=True, anchor="middle",
                     line_spacing=1.38, fit=True, font="head")

        if not items:
            return
        # 左下角：优先用 side_image 编辑级照片卡，否则回退条数水印
        if ty + th < 0.60:
            if not _side_image_card(ctx, page, (lx, 0.58, lw, 0.29)):
                _watermark(ctx, ctx.box(lx, 0.60, lw, 0.28), f"{len(items):02d}", name="a_wm",
                           color=_c(ctx, "accent") if dialect != "swiss" else _c(ctx, "text"),
                           alpha=0.07 if dialect != "navy" else 0.10,
                           align="left", anchor="bottom", size=138 * ctx.scale)

        rx, rw = _col(ctx, 6.5, 6.5)
        avail = 0.80
        step = min(0.24, avail / len(items))
        if step < 0.065:
            raise SystemExit(f"bullets 页放不下 {len(items)} 条内容；请拆页或精简条目。")
        total_h = step * len(items)
        y = max(0.06, 0.06 + (avail - total_h) * 0.42)
        for i, item in enumerate(items):
            is_emph = isinstance(item, dict) and bool(item.get("emphasis"))
            if i > 0:
                add_rect(ctx.slide, ctx.box(rx, y - 0.018, rw, 0.0014), ctx.theme,
                         fill=_c(ctx, "hair"), name=f"k_sep{i}")
            pad_e = 0.014 if is_emph else 0.0
            if is_emph:
                add_rect(ctx.slide, ctx.box(rx, y - 0.010, rw, step - 0.014), ctx.theme,
                         fill=_c(ctx, "panel_hi"), opacity=0.72 if not _is_dark(ctx) else 0.85,
                         radius=float(ctx.geo("radius") or 0), name=f"r_card{i}")
                add_rect(ctx.slide, ctx.box(rx, y - 0.010, 0.006, step - 0.014), ctx.theme,
                         fill=_c(ctx, "accent"), name=f"k_accent{i}")
            add_text(ctx.slide, ctx.box(rx + pad_e, y, 0.056, 0.062), f"{i + 1:02d}",
                     ctx.theme, name=f"n_idx{i}", size=_ts(ctx, "index") * 1.12,
                     color=_c(ctx, "accent"), bold=True, anchor="top", fit=False, font="num")
            ih = _item_head(item)
            ib = _item_body(item)
            head_h = min(0.050, step * 0.36) if ih else 0.0
            body_h = step - head_h - 0.024
            if ih:
                add_text(ctx.slide, ctx.box(rx + pad_e + 0.062, y + 0.004, rw - pad_e * 2 - 0.062, head_h),
                         ih, ctx.theme, name=f"b_h{i}", size=_ts(ctx, "h") * (1.16 if is_emph else 1.14),
                         color=_c(ctx, "accent") if is_emph else _c(ctx, "text"),
                         bold=True, anchor="top", fit=True)
            add_text(ctx.slide, ctx.box(rx + pad_e + 0.062, y + head_h + 0.006, rw - pad_e * 2 - 0.062, body_h),
                     ib, ctx.theme, name=f"b_t{i}", size=_ts(ctx, "body") * 1.06,
                     color=_c(ctx, "text") if is_emph else _c(ctx, "muted"),
                     line_spacing=1.38, fit=True)
            y += step
        return

    # 无 takeaway：条目 >= 4 改为开放式 2 列顶线排版（去封闭卡片框），否则单列编号行
    top = _header(ctx, page)
    if not items:
        return
    y0, bottom = top + 0.026, 0.89
    if len(items) >= 4:
        rows = math.ceil(len(items) / 2)
        cgap, rgap = 0.048, 0.032
        cw = (1.0 - cgap) / 2
        ch = (bottom - y0 - rgap * (rows - 1)) / rows
        if ch < 0.12:
            raise SystemExit(f"bullets 页放不下 {len(items)} 条内容；请拆页或精简条目。")
        for i, item in enumerate(items):
            col, row = i % 2, i // 2
            x = col * (cw + cgap)
            y = y0 + row * (ch + rgap)
            is_emph = isinstance(item, dict) and bool(item.get("emphasis"))
            pad_e = 0.012 if is_emph else 0.0
            if is_emph:
                add_rect(ctx.slide, ctx.box(x, y, cw, ch), ctx.theme,
                         fill=_c(ctx, "panel_hi"), opacity=0.68 if not _is_dark(ctx) else 0.85,
                         radius=float(ctx.geo("radius") or 0), name=f"r_card{i}")
            add_rect(ctx.slide, ctx.box(x, y, cw, 0.0046 if is_emph else (0.0028 if dialect == "swiss" else 0.0018)),
                     ctx.theme, fill=_c(ctx, "accent") if is_emph else (
                         _c(ctx, "text") if dialect == "swiss" else _c(ctx, "hair")
                     ),
                     name=f"k_accent{i}")
            add_text(ctx.slide, ctx.box(x + pad_e, y + 0.016, 0.048, 0.052),
                     f"{i + 1:02d}", ctx.theme, name=f"n_idx{i}",
                     size=_ts(ctx, "index") * 0.90, color=_c(ctx, "accent"),
                     bold=True, anchor="top", fit=False, font="num")
            ih = _item_head(item)
            ib = _item_body(item)
            if ih:
                add_text(ctx.slide, ctx.box(x + pad_e + 0.054, y + 0.018, cw - pad_e * 2 - 0.054, 0.048),
                         ih, ctx.theme, name=f"b_h{i}", size=_ts(ctx, "h") * 1.06,
                         color=_c(ctx, "accent") if is_emph else _c(ctx, "text"),
                         bold=True, anchor="top", fit=True)
            body_y = y + (0.072 if ih else 0.020)
            add_text(ctx.slide, ctx.box(x + pad_e + 0.054, body_y, cw - pad_e * 2 - 0.054, y + ch - body_y - 0.010),
                     ib, ctx.theme, name=f"b_t{i}", size=_ts(ctx, "body"),
                     color=_c(ctx, "text") if is_emph else _c(ctx, "muted"),
                     line_spacing=1.32, fit=True)
    else:
        step = min(0.205, (bottom - y0) / len(items))
        if step < 0.07:
            raise SystemExit(f"bullets 页放不下 {len(items)} 条内容；请拆页或精简条目。")
        y = y0 + max(0.0, ((bottom - y0) - step * len(items)) * 0.25)
        for i, item in enumerate(items):
            is_emph = isinstance(item, dict) and bool(item.get("emphasis"))
            if i > 0:
                add_rect(ctx.slide, ctx.box(0.0, y - 0.012, 1.0, 0.0014), ctx.theme,
                         fill=_c(ctx, "hair"), name=f"k_sep{i}")
            pad_e = 0.016 if is_emph else 0.0
            if is_emph:
                add_rect(ctx.slide, ctx.box(0.0, y - 0.008, 1.0, step - 0.010), ctx.theme,
                         fill=_c(ctx, "panel_hi"), opacity=0.68 if not _is_dark(ctx) else 0.85,
                         radius=float(ctx.geo("radius") or 0), name=f"r_card{i}")
                add_rect(ctx.slide, ctx.box(0.0, y - 0.008, 0.006, step - 0.010), ctx.theme,
                         fill=_c(ctx, "accent"), name=f"k_accent{i}")
            add_text(ctx.slide, ctx.box(pad_e, y, 0.056, 0.06), f"{i + 1:02d}",
                     ctx.theme, name=f"n_idx{i}", size=_ts(ctx, "index"),
                     color=_c(ctx, "accent"), bold=True, anchor="top", fit=False, font="num")
            ih = _item_head(item)
            ib = _item_body(item)
            head_h = min(0.048, step * 0.36) if ih else 0.0
            body_h = step - head_h - 0.018
            if ih:
                add_text(ctx.slide, ctx.box(pad_e + 0.064, y + 0.003, 0.936 - pad_e * 2, head_h), ih,
                         ctx.theme, name=f"b_h{i}", size=_ts(ctx, "h"),
                         color=_c(ctx, "accent") if is_emph else _c(ctx, "text"),
                         bold=True, anchor="top", fit=True)
            add_text(ctx.slide, ctx.box(pad_e + 0.064, y + head_h + 0.004, 0.936 - pad_e * 2, body_h),
                     ib, ctx.theme, name=f"b_t{i}", size=_ts(ctx, "body"),
                     color=_c(ctx, "text") if is_emph else _c(ctx, "muted"),
                     line_spacing=1.34, fit=True)
            y += step


def grid(ctx, page):
    """多维网格（彻底取消顶边小色条，按 4 套主题方言切换开放栏 vs 画册卡，放大图表占比）。"""
    dialect = _dialect(ctx)
    items = page.get("items") or page.get("kpis") or []
    if len(items) > 6:
        raise SystemExit(f"grid 一页最多 6 张卡片，收到 {len(items)} 张；请拆页或合并。")
    top = _header(ctx, page)
    n = len(items)
    if n == 0:
        return
    cols = 2 if n in (2, 4) else (1 if n == 1 else 3)
    rows = math.ceil(n / cols)
    cgap = 0.032 if dialect in ("swiss", "academic") else 0.022
    rgap = 0.026
    y0 = top + 0.020
    bottom = 0.855 if (rows == 1 and dialect in ("navy", "morandi")) else 0.885
    cw = (1.0 - cgap * (cols - 1)) / cols
    ch = (bottom - y0 - rgap * (rows - 1)) / rows

    for i, item in enumerate(items):
        col = i % cols
        row = i // cols
        x = col * (cw + cgap)
        y = y0 + row * (ch + rgap)
        is_emph = isinstance(item, dict) and bool(item.get("emphasis"))

        # 按方言决定容器形态（主重点卡 emphasis=true 获得明确视觉权重）
        if dialect == "swiss":
            if col > 0:
                add_rect(ctx.slide, ctx.box(x - cgap / 2, y + 0.01, 0.0014, ch - 0.04),
                         ctx.theme, fill=_c(ctx, "hair"), name=f"k_vsep{i}")
            if is_emph:
                add_rect(ctx.slide, ctx.box(x, y, cw, ch), ctx.theme,
                         fill=_c(ctx, "panel_hi"), opacity=0.72, name=f"r_card{i}")
                add_rect(ctx.slide, ctx.box(x, y, cw, 0.0048), ctx.theme,
                         fill=_c(ctx, "accent"), name=f"k_accent{i}")
                pad_x = 0.012
            else:
                pad_x = 0.004
        elif dialect == "academic":
            if col > 0:
                add_rect(ctx.slide, ctx.box(x - cgap / 2, y + 0.01, 0.0014, ch - 0.04),
                         ctx.theme, fill=_c(ctx, "hair"), name=f"k_vsep{i}")
            if is_emph:
                add_rect(ctx.slide, ctx.box(x, y, cw, ch), ctx.theme,
                         fill=_c(ctx, "panel_hi"), opacity=0.75, name=f"r_card{i}")
                add_rect(ctx.slide, ctx.box(x, y, cw, 0.0042), ctx.theme,
                         fill=_c(ctx, "accent"), name=f"k_accent{i}")
                pad_x = 0.012
            else:
                pad_x = 0.006
        else:
            if is_emph:
                _card(ctx, ctx.box(x, y, cw, ch), name=f"r_card{i}",
                      fill=_c(ctx, "panel_hi"), line=_c(ctx, "accent"),
                      width=1.4, line_opacity=0.85)
            else:
                _card(ctx, ctx.box(x, y, cw, ch), name=f"r_card{i}")
            pad_x = 0.012

        has_fig = isinstance(item, dict) and bool(item.get("chart") or ("image" in item))
        inner_y = y + (0.010 if (dialect in ("swiss", "academic") and not is_emph) else 0.016)
        if has_fig:
            fig_h = ch * (0.63 if rows == 1 else 0.48)
            _figure(ctx, item, (x + pad_x, inner_y, cw - 2 * pad_x, fig_h), name=f"c_fig{i}")
            inner_y += fig_h + 0.016
        else:
            icon_box = ctx.box(x + pad_x, inner_y, 0.056, 0.052)
            if not _try_item_icon(ctx, item, icon_box, name=f"q_icon{i}", color=_c(ctx, "accent"), pad_ratio=0.06):
                add_text(ctx.slide, icon_box,
                         f"{i + 1:02d}", ctx.theme, name=f"n_idx{i}",
                         size=_ts(ctx, "index") * 0.90, color=_c(ctx, "accent"),
                         bold=True, anchor="top", fit=False, font="num")
            inner_y += 0.060

        head_txt = _item_head(item)
        body_txt = _item_body(item)
        if head_txt:
            add_text(ctx.slide, ctx.box(x + pad_x, inner_y, cw - 2 * pad_x, 0.050),
                     head_txt, ctx.theme, name=f"b_h{i}", size=_ts(ctx, "h") * 1.06,
                     color=_c(ctx, "accent") if is_emph else _c(ctx, "text"),
                     bold=True, anchor="top", font="head", fit=True)
            inner_y += 0.052
        if body_txt:
            rem_h = max(0.04, y + ch - inner_y - 0.012)
            add_text(ctx.slide, ctx.box(x + pad_x, inner_y, cw - 2 * pad_x, rem_h),
                     body_txt, ctx.theme, name=f"b_t{i}", size=_ts(ctx, "body") * 0.98,
                     color=_c(ctx, "text") if is_emph else _c(ctx, "muted"),
                     line_spacing=1.34, fit=True)


def matrix(ctx, page):
    """2×2 象限图谱：饱满居中象限文案 + 清晰竖排/横排坐标轴标识 + 主色实块焦点象限。"""
    quads = page.get("quadrants") or page.get("items") or []
    if len(quads) != 4:
        raise SystemExit(f"matrix 一页必须恰好 4 个象限，收到 {len(quads)} 个。")
    top = _header(ctx, page)

    hl_raw = page.get("highlight")
    hl = int(hl_raw) if isinstance(hl_raw, int) and not isinstance(hl_raw, bool) else -1

    axes = page.get("axes") or []
    x_label = str(page.get("x_label") or (axes[0] if len(axes) > 0 else "X 维度 →"))
    y_label_raw = str(page.get("y_label") or (axes[1] if len(axes) > 1 else "Y 维度 ↑"))
    # 短中文 Y 轴标签自动竖排，利落省宽且极具出版物气质
    is_short_cjk = (2 <= len(y_label_raw) <= 6 and " " not in y_label_raw
                    and all(ord(ch) >= 0x2E80 for ch in y_label_raw))
    y_label = "\n".join(y_label_raw) if is_short_cjk else y_label_raw

    mx0, my0 = (0.054 if is_short_cjk else 0.078), top + 0.018
    mw, mh = 1.0 - mx0, 0.830 - my0
    mid_x = mx0 + mw / 2
    mid_y = my0 + mh / 2

    # 坐标轴线（宽裕中缝，清晰箭头）
    add_line(
        ctx.slide,
        (ctx.box(mx0, 0, 0, 0)[0], ctx.box(0, mid_y, 0, 0)[1]),
        (ctx.box(1.0, 0, 0, 0)[0], ctx.box(0, mid_y, 0, 0)[1]),
        ctx.theme, color=_c(ctx, "muted"), width=1.5, arrow=True, name="l_axis0",
    )
    add_line(
        ctx.slide,
        (ctx.box(mid_x, 0, 0, 0)[0], ctx.box(0, my0 + mh, 0, 0)[1]),
        (ctx.box(mid_x, 0, 0, 0)[0], ctx.box(0, my0, 0, 0)[1]),
        ctx.theme, color=_c(ctx, "muted"), width=1.5, arrow=True, name="l_axis1",
    )

    axis_sz = max(_ts(ctx, "body") * 0.96, 11.2)
    add_text(ctx.slide, ctx.box(mx0, 0.842, mw, 0.048), x_label, ctx.theme,
             name="b_axis0", size=axis_sz, color=_c(ctx, "text"),
             bold=True, align="center", anchor="middle", fit=True)
    add_text(ctx.slide, ctx.box(0.0, my0, mx0 - 0.010, mh), y_label, ctx.theme,
             name="b_axis1", size=axis_sz, color=_c(ctx, "text"),
             bold=True, align="center", anchor="middle",
             line_spacing=1.22 if is_short_cjk else 1.15, fit=True)

    gap = 0.030
    qw = (mw - gap) / 2
    qh = (mh - gap) / 2
    rad = float(ctx.geo("radius") or 0)
    positions = [
        (mx0, my0),
        (mid_x + gap / 2, my0),
        (mx0, mid_y + gap / 2),
        (mid_x + gap / 2, mid_y + gap / 2),
    ]
    for i, quad in enumerate(quads):
        qx, qy = positions[i]
        is_hl = (i == hl)
        if is_hl:
            _card(ctx, ctx.box(qx, qy, qw, qh), name=f"r_card{i}", highlight=True)
        else:
            # 非高亮象限：极轻通透底面（不抢焦点）
            add_rect(ctx.slide, ctx.box(qx, qy, qw, qh), ctx.theme,
                     fill=_c(ctx, "panel") if _is_dark(ctx) else _c(ctx, "panel_hi"),
                     opacity=0.45 if not _is_dark(ctx) else 0.72,
                     line=_c(ctx, "hair"), width=0.5, line_opacity=0.55,
                     radius=rad, name=f"r_card{i}")

        fg_main = _c(ctx, "on_accent") if is_hl else _c(ctx, "text")
        fg_sub = _c(ctx, "on_accent") if is_hl else _c(ctx, "muted")
        fg_idx = _c(ctx, "on_accent") if is_hl else _c(ctx, "accent")

        # 象限内部垂直居中配重（摆脱左上角局促挤压）
        pad_x = 0.030
        head_y = qy + qh * 0.21
        body_y = qy + qh * 0.45
        add_text(ctx.slide, ctx.box(qx + pad_x, head_y, 0.042, 0.056),
                 f"{i + 1:02d}", ctx.theme, name=f"n_idx{i}",
                 size=_ts(ctx, "h") * 1.20, color=fg_idx, bold=True,
                 anchor="middle", fit=False, font="num")
        head_txt = _item_head(quad)
        body_txt = _item_body(quad)
        add_text(ctx.slide, ctx.box(qx + pad_x + 0.044, head_y, qw - 2 * pad_x - 0.044, 0.056),
                 head_txt, ctx.theme, name=f"b_h{i}", size=_ts(ctx, "h") * 1.18,
                 color=fg_main, bold=True, anchor="middle", font="head", fit=True)
        body_para = [Para(body_txt, opacity=0.92 if is_hl else 1.0)]
        add_text(ctx.slide, ctx.box(qx + pad_x, body_y, qw - 2 * pad_x, qh * 0.44),
                 body_para, ctx.theme, name=f"b_t{i}", size=_ts(ctx, "body") * 1.08,
                 color=fg_sub, line_spacing=1.38, fit=True)


