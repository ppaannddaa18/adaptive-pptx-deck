"""Archetypes sub-module (auto-split from monolithic archetypes.py)."""
from __future__ import annotations

from .common import *  # noqa: F401,F403
from .common import (
    _bg_image, _block, _c, _card, _col, _cover_watermark, _dialect,
    _draw_takeaway_strip, _eff, _est_lines, _figure, _format_unit,
    _header, _is_dark, _item_body, _item_head, _scrim_overlay,
    _side_image_card, _try_item_icon, _ts, _watermark,
)

def table(ctx, page):
    """原生可编辑数据表：自动应用主题色板、数字右对齐、表头高亮与底部结论带。"""
    top = _header(ctx, page)
    headers = list(page.get("headers") or page.get("columns") or [])
    raw_rows = list(page.get("rows") or [])
    rows = []
    for r in raw_rows:
        if isinstance(r, (list, tuple)):
            rows.append(list(r))
        elif isinstance(r, dict):
            if headers:
                rows.append([r.get(h, "") for h in headers])
            else:
                rows.append(list(r.values()))
        else:
            rows.append([r])
    take = page.get("takeaway")
    caption = page.get("caption")
    y0 = top + 0.022
    if take and caption:
        bottom = 0.742
    elif take:
        bottom = 0.785
    elif caption:
        bottom = 0.835
    else:
        bottom = 0.885
    tbl_h = max(0.18, bottom - y0)

    n_cols = len(headers) if headers else max((len(r) for r in rows), default=0)
    if (not headers and not rows) or n_cols <= 0:
        ctx.warn("TABLE_EMPTY", slot="c_table", material="-",
                 reason="table 页缺少有效的 headers 与 rows", action="placeholder")
        add_rect(ctx.slide, ctx.box(0.0, y0, 1.0, tbl_h), ctx.theme,
                 fill=_c(ctx, "panel"), line=_c(ctx, "hair"), name="c_tbl_ph")
        add_text(ctx.slide, ctx.box(0.0, y0 + tbl_h / 2 - 0.025, 1.0, 0.05),
                 "表格占位（缺少数据）", ctx.theme, name="c_tbl_ph_t",
                 size=_ts(ctx, "caption"), color=_c(ctx, "dim"), align="center", fit=False)
        return

    try:
        add_table(
            ctx.slide,
            ctx.box(0.0, y0, 1.0, tbl_h),
            headers,
            rows,
            ctx.theme,
            name="c_table",
            col_widths=page.get("col_widths"),
            alignments=page.get("alignments"),
            highlight_col=page.get("highlight_col"),
            highlight_row=page.get("highlight_row"),
            font_size=page.get("font_size"),
            header_fill=page.get("header_fill"),
            zebra=bool(page.get("zebra", True)),
            bordered=bool(page.get("bordered", False)),
            scale=ctx.scale,
        )
    except ValueError as exc:
        ctx.warn("TABLE_EMPTY", slot="c_table", material="-",
                 reason=str(exc), action="placeholder")
        add_rect(ctx.slide, ctx.box(0.0, y0, 1.0, tbl_h), ctx.theme,
                 fill=_c(ctx, "panel"), line=_c(ctx, "hair"), name="c_tbl_ph")
        add_text(ctx.slide, ctx.box(0.0, y0 + tbl_h / 2 - 0.025, 1.0, 0.05),
                 f"表格占位（{exc}）", ctx.theme, name="c_tbl_ph_t",
                 size=_ts(ctx, "caption"), color=_c(ctx, "dim"), align="center", fit=False)
        return
    if caption:
        cap_h = 0.036 if take else 0.042
        add_text(ctx.slide, ctx.box(0.0, bottom + 0.008, 1.0, cap_h),
                 str(caption), ctx.theme, name="s_cap",
                 size=_ts(ctx, "caption"), color=_c(ctx, "muted"), fit=True)
    if take:
        _draw_takeaway_strip(ctx, take)


def svg(ctx, page):
    """受控 SVG → 原生 DrawingML 第三编译通道（高自由度定制架构/信息图页）。"""
    chrome = str(page.get("chrome", "furniture")).strip().lower()
    target_box = None
    if chrome == "full" and (page.get("title") or page.get("kicker")):
        top = _header(ctx, page)
        y0 = top + 0.015
        target_box = ctx.box(0.0, y0, 1.0, max(0.20, 0.90 - y0))

    svg_file = page.get("svg_file")
    raw_svg = page.get("svg")
    base_dir = ctx.brief_dir
    material_label = "-"

    if svg_file:
        path = svg_file if os.path.isabs(svg_file) else os.path.normpath(os.path.join(ctx.brief_dir, str(svg_file)))
        material_label = str(svg_file)
        if not os.path.isfile(path):
            ctx.warn("SVG_MISSING", slot="c_svg", material=path,
                     reason="SVG 源文件不存在", action="placeholder")
            _draw_svg_placeholder(ctx, f"SVG 文件缺失：{os.path.basename(path)}")
            return
        try:
            with open(path, "r", encoding="utf-8-sig") as fh:
                raw_svg = fh.read()
        except (OSError, UnicodeDecodeError) as exc:
            ctx.warn("SVG_INVALID", slot="c_svg", material=path,
                     reason=f"读取 SVG 失败：{exc}", action="placeholder")
            _draw_svg_placeholder(ctx, f"SVG 读取失败：{os.path.basename(path)}")
            return
        base_dir = os.path.dirname(os.path.abspath(path))

    if not isinstance(raw_svg, str) or not raw_svg.strip():
        ctx.warn("SVG_MISSING", slot="c_svg", material=material_label,
                 reason="svg 页缺少 svg_file 或内联 svg 内容", action="placeholder")
        _draw_svg_placeholder(ctx, "SVG 内容为空")
        return

    report = svg_lint.lint_svg(raw_svg, theme=ctx.theme, base_dir=base_dir)
    for w_msg in report.get("warnings") or []:
        print(f"[svg-lint] p{ctx.page_no}: {w_msg}")
    if not report.get("ok"):
        reason = "; ".join(report["errors"][:3])
        ctx.warn("SVG_INVALID", slot="c_svg", material=material_label,
                 reason=reason, action="placeholder")
        _draw_svg_placeholder(ctx, f"SVG 校验未通过：{reason[:60]}")
        return

    try:
        res = svg_to_dml.compile_svg_to_slide(
            ctx.slide,
            raw_svg,
            ctx.theme,
            slide_w_pt=ctx.W,
            slide_h_pt=ctx.H,
            base_dir=base_dir,
            target_box=target_box,
        )
    except (ValueError, OSError) as exc:
        ctx.warn("SVG_INVALID", slot="c_svg", material=material_label,
                 reason=str(exc), action="placeholder")
        _draw_svg_placeholder(ctx, f"SVG 编译失败：{exc}")
        return

    for warn_txt in res.get("warnings") or []:
        ctx.warn("SVG_ASSET", slot="c_svg", material=material_label,
                 reason=warn_txt, action="skip-element")

    if int(res.get("count") or 0) == 0:
        ctx.warn("SVG_INVALID", slot="c_svg", material=material_label,
                 reason="SVG 未编译出任何可见形状", action="placeholder")
        _draw_svg_placeholder(ctx, "SVG 无可见形状")
        return

    ctx.shape_unit_overrides.update(res.get("shape_units") or {})


def _draw_svg_placeholder(ctx, msg):
    rect = ctx.box(0.05, 0.22, 0.90, 0.62)
    add_rect(ctx.slide, rect, ctx.theme, fill=_c(ctx, "panel"),
             line=_c(ctx, "warn"), width=1.2, name="c_svg_ph")
    add_text(ctx.slide, ctx.box(0.08, 0.48, 0.84, 0.10), str(msg), ctx.theme,
             name="c_svg_ph_t", size=_ts(ctx, "body"), color=_c(ctx, "warn"),
             align="center", anchor="middle", fit=True)


