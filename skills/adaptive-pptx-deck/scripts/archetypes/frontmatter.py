"""Archetypes sub-module (auto-split from monolithic archetypes.py)."""
from __future__ import annotations

from .common import *  # noqa: F401,F403
from .common import (
    _bg_image, _block, _c, _card, _col, _cover_watermark, _dialect,
    _draw_takeaway_strip, _eff, _est_lines, _figure, _format_unit,
    _header, _is_dark, _item_body, _item_head, _scrim_overlay,
    _side_image_card, _try_item_icon, _ts, _watermark,
)

def cover(ctx, page):
    flip = bool(page.get("flip", False))
    dialect = _dialect(ctx)
    has_bg = _bg_image(ctx, page, overlay_mode="side", flip=flip)
    meta = page.get("meta") or []
    if len(meta) > 5:
        raise SystemExit(
            f"cover 的 meta 最多 5 项，收到 {len(meta)} 项；请精简或改用正文页。")
    kicker = str(page.get("kicker", "")).strip().upper()
    title = page.get("title", "")
    subtitle = page.get("subtitle")
    wm_text, wm_factor = _cover_watermark(page)

    if has_bg:
        if not getattr(ctx, "_bg_baked", False):
            _scrim_overlay(ctx, flip=flip)
        tx = 0.44 if flip else 0.0
        tw = 0.56
        if kicker:
            add_text(ctx.slide, ctx.box(tx, 0.14, tw, 0.04), kicker, ctx.theme,
                     name="k_kicker", size=_ts(ctx, "kicker"), color=_c(ctx, "accent"),
                     bold=True, tracking=2.2, fit=False)
        add_text(ctx.slide, ctx.box(tx, 0.21, tw, 0.30), title, ctx.theme,
                 name="t_title", size=_ts(ctx, "display"), bold=True,
                 font="head", line_spacing=1.14)
        if subtitle:
            add_text(ctx.slide, ctx.box(tx, 0.54, tw - 0.04, 0.10), subtitle,
                     ctx.theme, name="s_sub", size=_ts(ctx, "h"), color=_c(ctx, "muted"),
                     line_spacing=1.30)
        add_rect(ctx.slide, ctx.box(tx, 0.70, 0.12, 0.004), ctx.theme,
                 fill=_c(ctx, "accent"), name="k_rule")
        if meta:
            mw = (tw - 0.02 * (len(meta) - 1)) / len(meta)
            for i, line in enumerate(meta):
                add_text(ctx.slide, ctx.box(tx + i * (mw + 0.02), 0.745, mw, 0.085),
                         "" if line is None else str(line), ctx.theme,
                         name=f"s_meta{i}", size=max(_ts(ctx, "caption"), 9.5),
                         color=_c(ctx, "muted"), fit=True)
        return

    if dialect == "swiss":
        # 瑞士国际主义海报：上半满幅朱红大海报（白字超大主标题）+ 下半纯白纸面（副标题+三栏元数据+右下炭黑年份）
        _block(ctx, ctx.full(0.005, 0.0, 0.995, 0.56), name="a_block", angle=18)
        if kicker:
            add_text(ctx.slide, ctx.box(0.0, 0.04, 0.70, 0.04), kicker, ctx.theme,
                     name="k_kicker", size=_ts(ctx, "kicker"), color=_c(ctx, "on_accent"),
                     bold=True, tracking=2.4, fit=False)
        add_text(ctx.slide, ctx.box(0.0, 0.12, 0.88, 0.36), title, ctx.theme,
                 name="t_title", size=_ts(ctx, "display"), color=_c(ctx, "on_accent"),
                 bold=True, font="head", line_spacing=1.12)
        # 粗黑结构分界线
        add_rect(ctx.slide, ctx.full(0.005, 0.56, 0.995, 0.006), ctx.theme,
                 fill=_c(ctx, "text"), name="k_rule")
        # 右下巨型炭黑年份装饰（与左下元信息基线齐平）
        _watermark(ctx, ctx.full(0.64, 0.60, 0.32, 0.30), wm_text, name="a_wm",
                   color=_c(ctx, "text"), alpha=0.075, align="right", anchor="bottom",
                   size=_ts(ctx, "watermark") * wm_factor * 0.92)
        if subtitle:
            add_text(ctx.slide, ctx.box(0.0, 0.605, 0.62, 0.10), subtitle, ctx.theme,
                     name="s_sub", size=_ts(ctx, "h") * 1.12, color=_c(ctx, "text"),
                     bold=True, line_spacing=1.30)
        if meta:
            mw = (0.66 - 0.02 * (len(meta) - 1)) / len(meta)
            for i, line in enumerate(meta):
                add_text(ctx.slide, ctx.box(i * (mw + 0.02), 0.77, mw, 0.085),
                         "" if line is None else str(line), ctx.theme,
                         name=f"s_meta{i}", size=max(_ts(ctx, "caption"), 9.5),
                         color=_c(ctx, "muted"), fit=True)
        return

    if dialect == "navy":
        # 深蓝鎏金：居中建筑纪念碑画廊 + 无缝底部微光渐变 + 精致金线画框
        add_rect(ctx.slide, ctx.full(0.005, 0.0, 0.995, 1.0), ctx.theme,
                 gradient={"angle": 270, "stops": [(0.0, _c(ctx, "bg"), 1.0),
                                                   (0.55, _c(ctx, "bg"), 1.0),
                                                   (1.0, _c(ctx, "grad_from"), 1.0)]},
                 name="a_band")
        # 外层精致单金线建筑框
        add_rect(ctx.slide, ctx.full(0.07, 0.09, 0.86, 0.78), ctx.theme,
                 fill=None, line=_c(ctx, "accent"), width=0.9, line_opacity=0.42,
                 radius=2, name="a_frame")
        _watermark(ctx, ctx.full(0.70, 0.115, 0.20, 0.10), wm_text, name="a_wm",
                   color=_c(ctx, "accent"), alpha=0.18, align="right", anchor="top",
                   size=26 * ctx.scale)
        if kicker:
            add_text(ctx.slide, ctx.box(0.10, 0.13, 0.80, 0.04), kicker, ctx.theme,
                     name="k_kicker", size=_ts(ctx, "kicker"), color=_c(ctx, "accent"),
                     bold=True, tracking=3.2, align="center", fit=False)
        add_text(ctx.slide, ctx.box(0.08, 0.22, 0.84, 0.30), title, ctx.theme,
                 name="t_title", size=_ts(ctx, "display"), color=_c(ctx, "text"),
                 bold=True, align="center", anchor="middle", font="head", line_spacing=1.18)
        # 居中鎏金细线
        add_rect(ctx.slide, ctx.box(0.36, 0.555, 0.28, 0.0030), ctx.theme,
                 fill=_c(ctx, "accent"), name="k_rule")
        if subtitle:
            add_text(ctx.slide, ctx.box(0.14, 0.59, 0.72, 0.09), subtitle, ctx.theme,
                     name="s_sub", size=_ts(ctx, "h"), color=_c(ctx, "muted"),
                     align="center", line_spacing=1.30)
        if meta:
            tw = 0.78
            mw = (tw - 0.02 * (len(meta) - 1)) / len(meta)
            for i, line in enumerate(meta):
                add_text(ctx.slide, ctx.box(0.11 + i * (mw + 0.02), 0.75, mw, 0.07),
                         "" if line is None else str(line), ctx.theme,
                         name=f"s_meta{i}", size=max(_ts(ctx, "caption"), 9.5),
                         color=_c(ctx, "muted"), align="center", fit=True)
        return

    if dialect == "academic":
        # 牛津学术专著：左侧 11.5% 深墨绿精装书脊 + 右侧宽阔棉纸扉页与经典双线
        sx = 0.885 if flip else 0.006
        _block(ctx, ctx.full(sx, 0.0, 0.115, 1.0), name="a_block", angle=90)
        # 书脊底端优雅年份标识（对齐数字）
        _watermark(ctx, ctx.full(sx + 0.005, 0.78, 0.105, 0.14), wm_text, name="a_wm",
                   color=_c(ctx, "on_block"), alpha=0.52, align="center", anchor="middle",
                   size=24 * ctx.scale)
        # 书脊内侧细古铜金装饰线
        gold_x = sx - 0.005 if flip else sx + 0.120
        add_rect(ctx.slide, ctx.full(gold_x, 0.0, 0.003, 1.0), ctx.theme,
                 fill=_c(ctx, "accent2"), name="a_band")
        tx = 0.0 if flip else 0.13
        tw = 0.84
        # 扉页顶部学术双线
        add_rect(ctx.slide, ctx.box(tx, 0.06, tw, 0.0036), ctx.theme,
                 fill=_c(ctx, "accent"), name="k_rule")
        add_rect(ctx.slide, ctx.box(tx, 0.068, tw, 0.0014), ctx.theme,
                 fill=_c(ctx, "accent"), opacity=0.55, name="k_subrule")
        if kicker:
            add_text(ctx.slide, ctx.box(tx, 0.11, tw, 0.036), kicker, ctx.theme,
                     name="k_kicker", size=_ts(ctx, "kicker"), color=_c(ctx, "accent"),
                     bold=True, tracking=2.6, fit=False)
        add_text(ctx.slide, ctx.box(tx, 0.215, tw, 0.31), title, ctx.theme,
                 name="t_title", size=_ts(ctx, "display") * 1.06, color=_c(ctx, "text"),
                 bold=True, font="head", line_spacing=1.18)
        if subtitle:
            add_text(ctx.slide, ctx.box(tx, 0.555, tw - 0.04, 0.105), subtitle, ctx.theme,
                     name="s_sub", size=_ts(ctx, "h") * 1.12, color=_c(ctx, "muted"),
                     line_spacing=1.35)
        # 底部出版信息栏上方细线
        add_rect(ctx.slide, ctx.box(tx, 0.715, tw, 0.0016), ctx.theme,
                 fill=_c(ctx, "hair"), name="a_frame")
        if meta:
            mw = (tw - 0.02 * (len(meta) - 1)) / len(meta)
            for i, line in enumerate(meta):
                add_text(ctx.slide, ctx.box(tx + i * (mw + 0.02), 0.755, mw, 0.08),
                         "" if line is None else str(line), ctx.theme,
                         name=f"s_meta{i}", size=max(_ts(ctx, "caption"), 9.5),
                         color=_c(ctx, "muted"), fit=True)
        return

    # morandi：Kinfolk 艺术画册纯净悬浮白卡（去多余米色假影层，留干净柔影与淡雅水印）
    bx = 0.008 if flip else 0.48
    _block(ctx, ctx.full(bx, 0.0, 0.52 if not flip else 0.512, 1.0), name="a_block", flip=flip)
    _watermark(ctx, ctx.full(bx + (0.04 if flip else 0.08), 0.11, 0.38, 0.28), wm_text,
               name="a_wm", color=_c(ctx, "on_block"), alpha=0.08,
               align="right" if not flip else "left", anchor="top",
               size=_ts(ctx, "watermark") * wm_factor * 0.80)
    # 主画册悬浮白卡（跨界覆盖渐变色块与底纸边界，单层柔影更克制高级）
    cx = 0.34 if flip else 0.048
    add_rect(ctx.slide, ctx.full(cx, 0.135, 0.615, 0.72), ctx.theme,
             fill=_c(ctx, "panel"), line=_c(ctx, "hair"), width=0.6, line_opacity=0.55,
             radius=14, shadow=_eff(ctx, "shadow"), name="a_frame")
    tx = 0.385 if flip else 0.045
    tw = 0.565
    if kicker:
        k_sz = _ts(ctx, "kicker")
        pw = min(tw * 0.75, max(0.14, (text_units(kicker, k_sz) * 1.2 + 22) / ctx.iw))
        add_rect(ctx.slide, ctx.box(tx, 0.16, pw, 0.040), ctx.theme,
                 fill=_c(ctx, "panel_hi"), radius=10, name="k_pill")
        add_text(ctx.slide, ctx.box(tx, 0.16, pw, 0.040), kicker, ctx.theme,
                 name="k_kicker", size=k_sz, color=_c(ctx, "accent"),
                 bold=True, tracking=1.5, align="center", anchor="middle", fit=False)
    add_text(ctx.slide, ctx.box(tx, 0.245, tw, 0.28), title, ctx.theme,
             name="t_title", size=_ts(ctx, "display") * 0.96, color=_c(ctx, "text"),
             bold=True, font="head", line_spacing=1.18)
    if subtitle:
        add_text(ctx.slide, ctx.box(tx, 0.545, tw - 0.04, 0.095), subtitle, ctx.theme,
                 name="s_sub", size=_ts(ctx, "h") * 1.04, color=_c(ctx, "muted"),
                 line_spacing=1.32)
    add_rect(ctx.slide, ctx.box(tx, 0.68, tw - 0.04, 0.0018), ctx.theme,
             fill=_c(ctx, "hair"), name="k_rule")
    if meta:
        mw = (tw - 0.04 - 0.016 * (len(meta) - 1)) / len(meta)
        for i, line in enumerate(meta):
            add_text(ctx.slide, ctx.box(tx + i * (mw + 0.016), 0.715, mw, 0.085),
                     "" if line is None else str(line), ctx.theme,
                     name=f"s_meta{i}", size=max(_ts(ctx, "caption"), 9.2),
                     color=_c(ctx, "muted"), fit=True)


def section(ctx, page):
    flip = bool(page.get("flip", False))
    dialect = _dialect(ctx)
    has_bg = _bg_image(ctx, page, overlay_mode="side", flip=flip)
    number = str(page.get("number", "")).strip() or "01"
    title = page.get("title", "")
    subtitle = page.get("subtitle")

    if has_bg:
        if not getattr(ctx, "_bg_baked", False):
            _scrim_overlay(ctx, flip=flip)
        tx, tw = (0.44, 0.56) if flip else (0.0, 0.56)
        add_text(ctx.slide, ctx.box(0.62 if not flip else 0.0, 0.22, 0.36, 0.42),
                 number, ctx.theme, name="n_num", size=_ts(ctx, "hero") * 0.92,
                 color=_c(ctx, "accent"), bold=True, align="center",
                 anchor="middle", fit=True, font="num")
        add_text(ctx.slide, ctx.box(tx, 0.24, tw, 0.22), title, ctx.theme,
                 name="t_title", size=_ts(ctx, "section"), bold=True, font="head",
                 line_spacing=1.14)
        add_rect(ctx.slide, ctx.box(tx, 0.48, 0.12, 0.004), ctx.theme,
                 fill=_c(ctx, "accent"), name="k_rule")
        if subtitle:
            add_text(ctx.slide, ctx.box(tx, 0.52, tw - 0.04, 0.14), subtitle,
                     ctx.theme, name="s_sub", size=_ts(ctx, "h"), color=_c(ctx, "muted"))
        return

    if dialect == "swiss":
        # 瑞士全幅朱红冲击海报：左巨型纯白编号 + 粗白竖结构线 + 右大号白字主副标题
        _block(ctx, ctx.full(0.005, 0.0, 0.995, 1.0), name="a_block", angle=25)
        add_text(ctx.slide, ctx.box(0.0, 0.18, 0.34, 0.62), number, ctx.theme,
                 name="n_num", size=_ts(ctx, "hero") * 1.06, color=_c(ctx, "on_accent"),
                 bold=True, align="left", anchor="middle", fit=True, font="num")
        # 醒目纯白竖结构分割柱
        add_rect(ctx.slide, ctx.box(0.365, 0.22, 0.004, 0.54), ctx.theme,
                 fill=_c(ctx, "on_accent"), opacity=0.85, name="k_rule")
        add_text(ctx.slide, ctx.box(0.42, 0.26, 0.56, 0.26), title, ctx.theme,
                 name="t_title", size=_ts(ctx, "section"), color=_c(ctx, "on_accent"),
                 bold=True, font="head", line_spacing=1.14)
        if subtitle:
            add_text(ctx.slide, ctx.box(0.42, 0.55, 0.54, 0.16),
                     [Para(subtitle, opacity=0.86)], ctx.theme,
                     name="s_sub", size=_ts(ctx, "h") * 1.08, color=_c(ctx, "on_accent"),
                     line_spacing=1.32)
        return

    if dialect == "navy":
        # 深蓝鎏金中轴仪式感暗幕：满幅柔光深蓝幕布 + 横贯鎏金中轴线，线上巨型金字编号，线下居中衬线标题
        add_rect(ctx.slide, ctx.full(0.005, 0.0, 0.995, 1.0), ctx.theme,
                 gradient={"angle": 90, "stops": [(0.0, _c(ctx, "bg"), 1.0),
                                                  (0.48, _c(ctx, "grad_from"), 1.0),
                                                  (1.0, _c(ctx, "bg"), 1.0)]},
                 name="a_band")
        add_text(ctx.slide, ctx.box(0.20, 0.11, 0.60, 0.34),
                 [Para(number, opacity=0.90, bold=True)], ctx.theme,
                 name="n_num", size=_ts(ctx, "hero") * 0.86, color=_c(ctx, "accent"),
                 bold=True, align="center", anchor="bottom", fit=True, font="num")
        add_rect(ctx.slide, ctx.box(0.14, 0.485, 0.72, 0.0026), ctx.theme,
                 fill=_c(ctx, "accent"), opacity=0.88, name="k_rule")
        add_text(ctx.slide, ctx.box(0.10, 0.53, 0.80, 0.18), title, ctx.theme,
                 name="t_title", size=_ts(ctx, "section"), color=_c(ctx, "text"),
                 bold=True, align="center", font="head", line_spacing=1.15)
        if subtitle:
            add_text(ctx.slide, ctx.box(0.18, 0.72, 0.64, 0.10), subtitle, ctx.theme,
                     name="s_sub", size=_ts(ctx, "h"), color=_c(ctx, "muted"),
                     align="center", line_spacing=1.30)
        return

    if dialect == "academic":
        # 牛津学术书刊卷首扉页：大留白棉纸居中书牌，墨绿衬线对齐编号 + 上下双细线 + 居中主副标题
        add_rect(ctx.slide, ctx.full(0.08, 0.08, 0.84, 0.84), ctx.theme,
                 fill=None, line=_c(ctx, "hair"), width=0.75, name="a_frame")
        add_text(ctx.slide, ctx.box(0.30, 0.16, 0.40, 0.20), number, ctx.theme,
                 name="n_num", size=78 * ctx.scale, color=_c(ctx, "accent"),
                 bold=True, align="center", anchor="middle", fit=False, font="num")
        add_rect(ctx.slide, ctx.box(0.40, 0.385, 0.20, 0.0035), ctx.theme,
                 fill=_c(ctx, "accent"), name="k_rule")
        add_rect(ctx.slide, ctx.box(0.43, 0.395, 0.14, 0.0014), ctx.theme,
                 fill=_c(ctx, "accent2"), name="k_subrule")
        add_text(ctx.slide, ctx.box(0.10, 0.44, 0.80, 0.18), title, ctx.theme,
                 name="t_title", size=_ts(ctx, "section"), color=_c(ctx, "text"),
                 bold=True, align="center", font="head", line_spacing=1.16)
        if subtitle:
            add_text(ctx.slide, ctx.box(0.18, 0.64, 0.64, 0.12), subtitle, ctx.theme,
                     name="s_sub", size=_ts(ctx, "h"), color=_c(ctx, "muted"),
                     align="center", line_spacing=1.35)
        return

    # morandi：底部 40% 莫兰迪柔色渐宽色带 + 上半纯纸面主标题 + 跨界大号柔和编号
    _block(ctx, ctx.full(0.005, 0.60, 0.995, 0.40), name="a_block", angle=12)
    add_text(ctx.slide, ctx.box(0.64, 0.24, 0.36, 0.46),
             [Para(number, opacity=0.24, bold=True)], ctx.theme,
             name="n_num", size=_ts(ctx, "hero") * 1.04, color=_c(ctx, "accent"),
             bold=True, align="right", anchor="middle", fit=False, font="num")
    add_text(ctx.slide, ctx.box(0.0, 0.22, 0.68, 0.22), title, ctx.theme,
             name="t_title", size=_ts(ctx, "section"), color=_c(ctx, "text"),
             bold=True, font="head", line_spacing=1.16)
    add_rect(ctx.slide, ctx.box(0.0, 0.48, 0.14, 0.0032), ctx.theme,
             fill=_c(ctx, "accent"), name="k_rule")
    if subtitle:
        add_text(ctx.slide, ctx.box(0.0, 0.66, 0.66, 0.16), subtitle, ctx.theme,
                 name="s_sub", size=_ts(ctx, "h") * 1.14, color=_c(ctx, "on_block"),
                 bold=False, anchor="middle", line_spacing=1.34)


def closing(ctx, page):
    flip = bool(page.get("flip", False))
    dialect = _dialect(ctx)
    has_bg = _bg_image(ctx, page, overlay_mode="full", flip=flip)
    kicker = str(page.get("kicker") or "").strip().upper()
    title = page.get("title", "")
    lines = page.get("lines") or []
    raw_adv = page.get("advice") or page.get("subtitle") or page.get("contact")
    if isinstance(raw_adv, list):
        advice = " · ".join(str(x).strip() for x in raw_adv if str(x).strip()) or None
    else:
        advice = str(raw_adv).strip() if raw_adv else None

    if has_bg:
        if not getattr(ctx, "_bg_baked", False):
            _scrim_overlay(ctx, mode="full")
        tx, tw = (0.0, 0.44) if flip else (0.56, 0.44)
        lx, lw = (0.48, 0.52) if flip else (0.0, 0.50)
        if kicker:
            add_text(ctx.slide, ctx.box(tx, 0.20, tw, 0.04), kicker, ctx.theme,
                     name="k_kicker", size=_ts(ctx, "kicker"), color=_c(ctx, "accent"),
                     bold=True, tracking=2.0, fit=False)
        add_text(ctx.slide, ctx.box(tx, 0.26, tw, 0.34), title, ctx.theme,
                 name="t_title", size=_ts(ctx, "section"), color=_c(ctx, "text"),
                 bold=True, font="head", line_spacing=1.16)
        add_rect(ctx.slide, ctx.box(tx, 0.63, 0.08, 0.004), ctx.theme,
                 fill=_c(ctx, "accent"), name="k_rule")
        if lines:
            step = min(0.145, (0.51 if advice else 0.64) / len(lines))
            if step < 0.055:
                raise SystemExit(f"closing 的 lines 过多（{len(lines)} 行），当前版面放不下；请精简。")
            for i, line in enumerate(lines):
                y = 0.22 + i * step
                add_text(ctx.slide, ctx.box(lx, y, 0.048, step * 0.82), f"{i + 1:02d}",
                         ctx.theme, name=f"n_idx{i}", size=_ts(ctx, "index"),
                         color=_c(ctx, "accent"), bold=True, anchor="middle",
                         fit=False, font="num")
                add_text(ctx.slide, ctx.box(lx + 0.054, y, lw - 0.054, step * 0.82),
                         "" if line is None else str(line), ctx.theme,
                         name=f"b_c{i}", size=_ts(ctx, "h"), color=_c(ctx, "text"),
                         anchor="middle", fit=True)
        if advice:
            add_text(ctx.slide, ctx.box(lx, 0.78, lw, 0.06), advice, ctx.theme,
                     name="s_adv", size=_ts(ctx, "body"), color=_c(ctx, "muted"),
                     anchor="middle", fit=True)
        return

    if dialect == "swiss":
        # 瑞士双色撞色海报：左 54% 炭黑底白字结论 + 右 46% 朱红满幅行动号召
        add_rect(ctx.slide, ctx.full(0.005, 0.0, 0.535, 1.0), ctx.theme,
                 fill=_c(ctx, "block"), name="a_block")
        _block(ctx, ctx.full(0.54, 0.0, 0.46, 1.0), name="a_band", angle=30)
        _watermark(ctx, ctx.full(0.56, 0.64, 0.40, 0.26), "END", name="a_wm",
                   color=_c(ctx, "on_accent"), alpha=0.12, align="right", anchor="bottom",
                   size=_ts(ctx, "watermark") * 0.52)
        if kicker:
            add_text(ctx.slide, ctx.box(0.56, 0.20, 0.42, 0.04), kicker, ctx.theme,
                     name="k_kicker", size=_ts(ctx, "kicker"), color=_c(ctx, "on_accent"),
                     bold=True, tracking=2.2, fit=False)
        add_text(ctx.slide, ctx.box(0.56, 0.27, 0.43, 0.34), title, ctx.theme,
                 name="t_title", size=_ts(ctx, "section") * 0.94, color=_c(ctx, "on_accent"),
                 bold=True, font="head", line_spacing=1.16)
        add_rect(ctx.slide, ctx.box(0.56, 0.64, 0.10, 0.005), ctx.theme,
                 fill=_c(ctx, "on_accent"), name="k_rule")
        if lines:
            step = min(0.138, (0.46 if advice else 0.58) / len(lines))
            if step < 0.055:
                raise SystemExit(f"closing 的 lines 过多（{len(lines)} 行）；请精简。")
            y0 = 0.255 + max(0.0, (0.46 - step * len(lines)) * 0.35)
            for i, line in enumerate(lines):
                y = y0 + i * step
                add_text(ctx.slide, ctx.box(0.0, y, 0.05, step * 0.82), f"{i + 1:02d}",
                         ctx.theme, name=f"n_idx{i}", size=_ts(ctx, "index"),
                         color=_c(ctx, "accent"), bold=True, anchor="middle",
                         fit=False, font="num")
                add_text(ctx.slide, ctx.box(0.056, y, 0.44, step * 0.82),
                         "" if line is None else str(line), ctx.theme,
                         name=f"b_c{i}", size=_ts(ctx, "h"), color=_c(ctx, "on_block"),
                         anchor="middle", line_spacing=1.25, fit=True)
        if advice:
            add_text(ctx.slide, ctx.box(0.0, 0.76, 0.49, 0.06), advice, ctx.theme,
                     name="s_adv", size=_ts(ctx, "body"), color=_c(ctx, "on_block_muted"),
                     anchor="middle", fit=True)
        return

    if dialect == "navy":
        # 深蓝鎏金：居中收官仪仗，无缝底部柔光渐变 + 上部大号衬线核心结语 + 底部 3 列开放式金线要点横排
        add_rect(ctx.slide, ctx.full(0.005, 0.0, 0.995, 1.0), ctx.theme,
                 gradient={"angle": 270, "stops": [(0.0, _c(ctx, "bg"), 1.0),
                                                   (0.55, _c(ctx, "bg"), 1.0),
                                                   (1.0, _c(ctx, "grad_from"), 1.0)]},
                 name="a_block")
        if kicker:
            add_text(ctx.slide, ctx.box(0.10, 0.08, 0.80, 0.04), kicker, ctx.theme,
                     name="k_kicker", size=_ts(ctx, "kicker"), color=_c(ctx, "accent"),
                     bold=True, tracking=3.0, align="center", fit=False)
        add_text(ctx.slide, ctx.box(0.08, 0.14, 0.84, 0.28), title, ctx.theme,
                 name="t_title", size=_ts(ctx, "section"), color=_c(ctx, "text"),
                 bold=True, align="center", anchor="middle", font="head", line_spacing=1.18)
        add_rect(ctx.slide, ctx.box(0.18, 0.455, 0.64, 0.0024), ctx.theme,
                 fill=_c(ctx, "accent"), opacity=0.85, name="k_rule")
        if lines:
            n = len(lines)
            if n <= 4:
                gap = 0.024
                cw = (0.98 - gap * (n - 1)) / n
                sx = 0.01
                for i, line in enumerate(lines):
                    cx = sx + i * (cw + gap)
                    add_text(ctx.slide, ctx.box(cx, 0.51, cw, 0.06), f"{i + 1:02d}",
                             ctx.theme, name=f"n_idx{i}", size=_ts(ctx, "index"),
                             color=_c(ctx, "accent"), bold=True, align="center",
                             fit=False, font="num")
                    add_text(ctx.slide, ctx.box(cx, 0.585, cw, 0.16),
                             "" if line is None else str(line), ctx.theme,
                             name=f"b_c{i}", size=_ts(ctx, "body") * 0.96,
                             color=_c(ctx, "text"), align="center", anchor="top",
                             line_spacing=1.35, fit=True)
            else:
                step = min(0.09, 0.30 / n)
                for i, line in enumerate(lines):
                    y = 0.49 + i * step
                    add_text(ctx.slide, ctx.box(0.14, y, 0.05, step), f"{i + 1:02d}",
                             ctx.theme, name=f"n_idx{i}", size=_ts(ctx, "h"),
                             color=_c(ctx, "accent"), bold=True, fit=False, font="num")
                    add_text(ctx.slide, ctx.box(0.20, y, 0.66, step),
                             "" if line is None else str(line), ctx.theme,
                             name=f"b_c{i}", size=_ts(ctx, "body"), color=_c(ctx, "text"), fit=True)
        if advice:
            add_text(ctx.slide, ctx.box(0.10, 0.79, 0.80, 0.06), advice, ctx.theme,
                     name="s_adv", size=_ts(ctx, "body"), color=_c(ctx, "muted"),
                     align="center", anchor="middle", fit=True)
        return

    if dialect == "academic":
        # 牛津学术专著跋文：墨绿书脊呼应封面（默认在左，flip=True 时镜像到右侧，与 build_deck 脚注避让一致）
        if flip:
            _block(ctx, ctx.full(0.885, 0.0, 0.115, 1.0), name="a_block", angle=90)
            add_rect(ctx.slide, ctx.full(0.882, 0.0, 0.003, 1.0), ctx.theme,
                     fill=_c(ctx, "accent2"), name="a_band")
            _watermark(ctx, ctx.full(0.89, 0.78, 0.105, 0.14), "END", name="a_wm",
                       color=_c(ctx, "on_block"), alpha=0.50, align="center", anchor="middle",
                       size=22 * ctx.scale)
            tx, tw = 0.0, 0.85
        else:
            _block(ctx, ctx.full(0.006, 0.0, 0.115, 1.0), name="a_block", angle=90)
            add_rect(ctx.slide, ctx.full(0.121, 0.0, 0.003, 1.0), ctx.theme,
                     fill=_c(ctx, "accent2"), name="a_band")
            _watermark(ctx, ctx.full(0.01, 0.78, 0.105, 0.14), "END", name="a_wm",
                       color=_c(ctx, "on_block"), alpha=0.50, align="center", anchor="middle",
                       size=22 * ctx.scale)
            tx, tw = 0.13, 0.87
        if kicker:
            add_text(ctx.slide, ctx.box(tx, 0.07, tw, 0.036), kicker, ctx.theme,
                     name="k_kicker", size=_ts(ctx, "kicker"), color=_c(ctx, "accent"),
                     bold=True, tracking=2.6, fit=False)
        add_text(ctx.slide, ctx.box(tx, 0.13, tw, 0.26), title, ctx.theme,
                 name="t_title", size=_ts(ctx, "section") * 0.96, color=_c(ctx, "text"),
                 bold=True, font="head", line_spacing=1.18)
        add_rect(ctx.slide, ctx.box(tx, 0.425, tw, 0.0035), ctx.theme,
                 fill=_c(ctx, "accent"), name="k_rule")
        add_rect(ctx.slide, ctx.box(tx, 0.435, tw, 0.0014), ctx.theme,
                 fill=_c(ctx, "accent"), opacity=0.55, name="k_subrule")
        if lines:
            n = len(lines)
            if n <= 4:
                gap = 0.020
                cw = (tw - gap * (n - 1)) / n
                for i, line in enumerate(lines):
                    cx = tx + i * (cw + gap)
                    if i > 0:
                        add_rect(ctx.slide, ctx.box(cx - gap / 2, 0.49, 0.0014, 0.20),
                                 ctx.theme, fill=_c(ctx, "hair"), name=f"k_vsep{i}")
                    add_text(ctx.slide, ctx.box(cx, 0.49, cw, 0.055), f"{i + 1:02d}",
                             ctx.theme, name=f"n_idx{i}", size=_ts(ctx, "index"),
                             color=_c(ctx, "accent"), bold=True, fit=False, font="num")
                    add_text(ctx.slide, ctx.box(cx, 0.56, cw, 0.16),
                             "" if line is None else str(line), ctx.theme,
                             name=f"b_c{i}", size=_ts(ctx, "body") * 0.90,
                             color=_c(ctx, "text"), line_spacing=1.35, fit=True)
            else:
                step = min(0.085, 0.30 / n)
                for i, line in enumerate(lines):
                    y = 0.47 + i * step
                    add_text(ctx.slide, ctx.box(tx, y, 0.048, step), f"{i + 1:02d}",
                             ctx.theme, name=f"n_idx{i}", size=_ts(ctx, "h"),
                             color=_c(ctx, "accent"), bold=True, fit=False, font="num")
                    add_text(ctx.slide, ctx.box(tx + 0.052, y, tw - 0.052, step),
                             "" if line is None else str(line), ctx.theme,
                             name=f"b_c{i}", size=_ts(ctx, "body"), color=_c(ctx, "text"), fit=True)
        if advice:
            add_text(ctx.slide, ctx.box(tx, 0.78, tw, 0.06), advice, ctx.theme,
                     name="s_adv", size=_ts(ctx, "body"), color=_c(ctx, "muted"),
                     anchor="middle", fit=True)
        return

    # morandi：整幅粉蓝柔和渐变铺底 + 居中浮起大奶白画册纸卡
    _block(ctx, ctx.full(0.005, 0.0, 0.995, 1.0), name="a_block", angle=25)
    add_rect(ctx.slide, ctx.full(0.065, 0.10, 0.87, 0.78), ctx.theme,
             fill=_c(ctx, "panel"), line=_c(ctx, "hair"), width=0.6, line_opacity=0.55,
             radius=14, shadow=_eff(ctx, "shadow"), name="a_frame")
    if kicker:
        k_sz = _ts(ctx, "kicker")
        pw = min(0.24, max(0.11, (text_units(kicker, k_sz) * 1.2 + 22) / ctx.iw))
        add_rect(ctx.slide, ctx.box(0.05, 0.14, pw, 0.040), ctx.theme,
                 fill=_c(ctx, "panel_hi"), radius=10, name="k_pill")
        add_text(ctx.slide, ctx.box(0.05, 0.14, pw, 0.040), kicker, ctx.theme,
                 name="k_kicker", size=k_sz, color=_c(ctx, "accent"),
                 bold=True, tracking=1.6, align="center", anchor="middle", fit=False)
    add_text(ctx.slide, ctx.box(0.05, 0.22, 0.40, 0.30), title, ctx.theme,
             name="t_title", size=_ts(ctx, "section") * 0.90, color=_c(ctx, "text"),
             bold=True, font="head", line_spacing=1.20)
    add_rect(ctx.slide, ctx.box(0.05, 0.56, 0.10, 0.003), ctx.theme,
             fill=_c(ctx, "accent"), name="k_rule")
    if advice:
        add_text(ctx.slide, ctx.box(0.05, 0.62, 0.40, 0.10), advice, ctx.theme,
                 name="s_adv", size=_ts(ctx, "body"), color=_c(ctx, "muted"),
                 anchor="middle", line_spacing=1.30, fit=True)
    # 卡片内部细竖分隔线
    add_rect(ctx.slide, ctx.box(0.475, 0.15, 0.0014, 0.66), ctx.theme,
             fill=_c(ctx, "hair"), name="a_band")
    if lines:
        step = min(0.165, 0.62 / len(lines))
        if step < 0.055:
            raise SystemExit(f"closing 的 lines 过多（{len(lines)} 行）；请精简。")
        y0 = 0.16 + max(0.0, (0.62 - step * len(lines)) * 0.4)
        for i, line in enumerate(lines):
            y = y0 + i * step
            add_text(ctx.slide, ctx.box(0.51, y, 0.048, step * 0.80), f"{i + 1:02d}",
                     ctx.theme, name=f"n_idx{i}", size=_ts(ctx, "index"),
                     color=_c(ctx, "accent"), bold=True, anchor="middle",
                     fit=False, font="num")
            add_text(ctx.slide, ctx.box(0.565, y, 0.38, step * 0.80),
                     "" if line is None else str(line), ctx.theme,
                     name=f"b_c{i}", size=_ts(ctx, "h") * 0.98, color=_c(ctx, "text"),
                     anchor="middle", line_spacing=1.28, fit=True)


def quote(ctx, page):
    """金句页：四套主题截然不同的画廊级视觉语言。"""
    dialect = _dialect(ctx)
    has_bg = _bg_image(ctx, page, overlay_mode="full")
    if has_bg and not getattr(ctx, "_bg_baked", False):
        _scrim_overlay(ctx, mode="full")
    text = page.get("quote") or page.get("text") or page.get("title", "")
    attr = page.get("attribution") or page.get("author") or page.get("subtitle")

    if dialect == "swiss":
        # 瑞士：左侧醒目 10pt 朱红竖柱 + 超大粗黑无衬线左对齐金句
        add_rect(ctx.slide, ctx.box(0.05, 0.22, 0.011, 0.44), ctx.theme,
                 fill=_c(ctx, "accent"), name="a_block")
        add_text(ctx.slide, ctx.box(0.095, 0.22, 0.84, 0.42), text, ctx.theme,
                 name="b_quote", size=_ts(ctx, "quote") * 1.12, color=_c(ctx, "text"),
                 bold=True, anchor="middle", fit=True, font="head", line_spacing=1.36)
        add_rect(ctx.slide, ctx.box(0.095, 0.70, 0.06, 0.005), ctx.theme,
                 fill=_c(ctx, "text"), name="k_rule")
        if attr:
            add_text(ctx.slide, ctx.box(0.17, 0.672, 0.75, 0.06), attr, ctx.theme,
                     name="s_attr", size=_ts(ctx, "h"), color=_c(ctx, "muted"),
                     anchor="middle", fit=True)
        return

    if dialect == "navy":
        # 深蓝鎏金：居中暗黑画廊，上下渐隐鎏金细线夹护衬线金句
        add_rect(ctx.slide, ctx.box(0.32, 0.19, 0.36, 0.0022), ctx.theme,
                 fill=_c(ctx, "accent"), opacity=0.75, name="k_subrule")
        add_text(ctx.slide, ctx.box(0.10, 0.24, 0.80, 0.40), text, ctx.theme,
                 name="b_quote", size=_ts(ctx, "quote") * 1.08, color=_c(ctx, "text"),
                 bold=True, align="center", anchor="middle", fit=True, font="head",
                 line_spacing=1.44)
        add_rect(ctx.slide, ctx.box(0.32, 0.675, 0.36, 0.0022), ctx.theme,
                 fill=_c(ctx, "accent"), opacity=0.75, name="k_rule")
        if attr:
            add_text(ctx.slide, ctx.box(0.16, 0.72, 0.68, 0.06), attr, ctx.theme,
                     name="s_attr", size=_ts(ctx, "h"), color=_c(ctx, "accent"),
                     align="center", anchor="middle", fit=True)
        return

    if dialect == "academic":
        # 学术专著：居中典雅衬线弯钩引号 + 居中书刊排版
        _watermark(ctx, ctx.box(0.42, 0.05, 0.16, 0.24), "“", name="a_wm",
                   color=_c(ctx, "accent"), alpha=0.18, align="center", anchor="top",
                   size=160 * ctx.scale, latin="Georgia")
        add_text(ctx.slide, ctx.box(0.12, 0.24, 0.76, 0.40), text, ctx.theme,
                 name="b_quote", size=_ts(ctx, "quote") * 1.04, color=_c(ctx, "text"),
                 bold=True, align="center", anchor="middle", fit=True, font="head",
                 line_spacing=1.46)
        add_rect(ctx.slide, ctx.box(0.45, 0.68, 0.10, 0.003), ctx.theme,
                 fill=_c(ctx, "accent"), name="k_rule")
        if attr:
            add_text(ctx.slide, ctx.box(0.18, 0.71, 0.64, 0.06), attr, ctx.theme,
                     name="s_attr", size=_ts(ctx, "h"), color=_c(ctx, "muted"),
                     align="center", anchor="middle", fit=True)
        return

    # morandi：柔和留白大圆角画布底衬 + 无碰撞引语排布（引号独立置于左上净空）
    if not has_bg:
        add_rect(ctx.slide, ctx.box(0.06, 0.15, 0.88, 0.68), ctx.theme,
                 fill=_c(ctx, "panel"), line=_c(ctx, "hair"), width=0.6, line_opacity=0.55,
                 radius=14, shadow=_eff(ctx, "shadow"), name="a_band")
    _watermark(ctx, ctx.box(0.115, 0.155, 0.12, 0.15), "“", name="a_wm",
               color=_c(ctx, "accent"), alpha=0.22, align="left", anchor="top",
               size=108 * ctx.scale, latin="Georgia", font="head")
    add_text(ctx.slide, ctx.box(0.135, 0.30, 0.73, 0.31), text, ctx.theme,
             name="b_quote", size=_ts(ctx, "quote") * 1.04, color=_c(ctx, "text"),
             bold=True, anchor="middle", fit=True, font="head", line_spacing=1.44)
    add_rect(ctx.slide, ctx.box(0.135, 0.678, 0.055, 0.0035), ctx.theme,
             fill=_c(ctx, "accent"), name="k_rule")
    if attr:
        add_text(ctx.slide, ctx.box(0.205, 0.652, 0.65, 0.058), attr, ctx.theme,
                 name="s_attr", size=_ts(ctx, "h"), color=_c(ctx, "muted"),
                 anchor="middle", fit=True)


