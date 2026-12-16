"""版式原型库（v3：4 套主题专属版式方言 + 15 套去方框化高定原型）。

设计理念：
- 第一层「主题方言（dialect）」：swiss / navy / academic / morandi 四套主题各自拥有
  完全独立的报头、封面、章节、尾页、金句与容器语言，彻底摆脱“一套模子换四套色”。
- 第二层「去卡片化原型」：kpis / bignumber / process / timeline / steps / bullets /
  split / grid / compare / matrix 打破“排排坐方框 + 顶边细条 + 底部黑块”的旧轮廓，
  用开放网格、主次体量差、结构线与留白建立出版物/画册级视觉节奏。
- 严格遵守形状命名契约（t_title / k_kicker / k_rule / a_block / r_card{i} / ...），
  保证动效编舞、Morph 轨道与 inspect_deck 全链 100% 兼容。
"""
from __future__ import annotations

import math
import os
import re
import sys

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN  # noqa: E402
from pptx.util import Pt  # noqa: E402
from deckkit import (  # noqa: E402
    Para,
    add_circle,
    add_line,
    add_picture_cover,
    add_rect,
    add_table,
    add_text,
    contrast_fg,
    fit_size,
    rgb,
    set_run_font,
    set_slide_bg_image,
    text_units,
)
import icon_kit  # noqa: E402
import svg_lint  # noqa: E402
import svg_to_dml  # noqa: E402


# ---------------------------------------------------------------- helpers

def _c(ctx, key):
    return ctx.theme["colors"][key]


def _ts(ctx, key):
    return ctx.ts(key)


def _eff(ctx, key, default=None):
    return ctx.theme.get("effects", {}).get(key, default)


def _dialect(ctx):
    return ctx.theme.get("dialect") or (ctx.theme.get("decor") or {}).get("style") or "academic"


def _is_dark(ctx):
    bg = str(_c(ctx, "bg")).lstrip("#")
    r, g, b = int(bg[0:2], 16), int(bg[2:4], 16), int(bg[4:6], 16)
    return (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255.0 < 0.35


def _est_lines(text, size, box_w_pt):
    total = 0
    for part in str(text or "").split("\n"):
        u = text_units(part, size)
        total += max(1, math.ceil(u / max(1.0, box_w_pt * 1.02)))
    return max(1, total)


def _item_head(item):
    """兼容 {h, t} / {head, body} / {title, sub} / {title, text} 与字符串简写。"""
    if isinstance(item, str):
        s = item.strip()
        for sep in ("：", ": "):
            if sep in s:
                h, b = s.split(sep, 1)
                if 1 <= len(h.strip()) <= 24 and b.strip():
                    return h.strip()
        return ""
    if not isinstance(item, dict):
        return ""
    for k in ("h", "head", "heading", "title", "label", "name"):
        val = item.get(k)
        if val:
            return str(val).strip()
    return ""


def _item_body(item):
    """兼容 {h, t} / {head, body} / {title, sub} / {title, text} 与字符串简写。"""
    if isinstance(item, str):
        s = item.strip()
        for sep in ("：", ": "):
            if sep in s:
                h, b = s.split(sep, 1)
                if 1 <= len(h.strip()) <= 24 and b.strip():
                    return b.strip()
        return s
    if not isinstance(item, dict):
        return "" if item is None else str(item).strip()
    head = _item_head(item)
    for k in ("t", "body", "text", "sub", "desc", "detail", "summary", "content"):
        val = item.get(k)
        if val and str(val).strip() != head:
            return str(val).strip()
    return ""


def _format_unit(unit):
    u = str(unit).strip()
    if not u:
        return ""
    if u in ("%", "‰", "°", "x", "×", "+"):
        return "\u2009" + u
    return " " + u


def _cover_watermark(page):
    """智能派生封面装饰年份/字母：显式声明 > 4位年份 > 英文首字母 > 01。"""
    if page.get("watermark"):
        wm = str(page["watermark"]).strip()
        factor = 0.48 if len(wm) >= 4 else (0.64 if len(wm) == 3 else 1.0)
        return wm, factor
    pool = [str(page.get("kicker") or ""), str(page.get("title") or "")]
    pool.extend(str(m or "") for m in (page.get("meta") or []))
    for src in pool:
        m = re.search(r"\b(20\d{2}|19\d{2})\b", src)
        if m:
            return m.group(1), 0.50
    words = re.findall(r"[A-Za-z]{2,}", str(page.get("kicker") or ""))
    if len(words) >= 2:
        return (words[0][0] + words[1][0]).upper(), 0.90
    if len(words) == 1:
        return words[0][:2].upper(), 0.90
    return "01", 1.0


def _col(ctx, start, span):
    """12 栏网格坐标：start 为 1-based 起始栏，span 为跨栏数，返回归一化 (x, w)。"""
    n_cols = int(ctx.geo("grid_cols") or 12)
    gutter_pt = float(ctx.geo("gutter_pt") or 16) * ctx.scale
    g = gutter_pt / max(1.0, ctx.iw)
    cw = (1.0 - (n_cols - 1) * g) / n_cols
    x = (float(start) - 1.0) * (cw + g)
    w = float(span) * cw + max(0.0, float(span) - 1.0) * g
    return x, w


def _card(ctx, box, *, name, highlight=False, fill=None, line=None,
          radius=None, shadow=None, line_opacity=None, width=None):
    """按主题材质绘制面板/卡片（不再强行给所有元素加厚重边框或阴影）。"""
    mode = _eff(ctx, "card", "outline")
    rad = float(ctx.geo("radius") or 0) if radius is None else float(radius)
    hair_w = float(ctx.geo("hairline") or 0.75) if width is None else float(width)
    shdw = (_eff(ctx, "shadow") if mode == "shadow" else None) if shadow is None else shadow

    if highlight:
        return add_rect(
            ctx.slide, box, ctx.theme,
            fill=_c(ctx, "accent"), line=None, radius=rad,
            shadow=shdw, name=name,
        )
    bg_fill = fill or _c(ctx, "panel")
    if mode == "outline":
        return add_rect(
            ctx.slide, box, ctx.theme,
            fill=bg_fill, line=line or _c(ctx, "hair"), width=hair_w,
            line_opacity=1.0 if line_opacity is None else line_opacity,
            radius=rad, name=name,
        )
    if mode == "shadow":
        rim_col = line if line is not None else _c(ctx, "hair")
        rim_op = (0.78 if _is_dark(ctx) else 0.55) if line_opacity is None else line_opacity
        return add_rect(
            ctx.slide, box, ctx.theme,
            fill=bg_fill, line=rim_col, width=0.65 if width is None else hair_w,
            line_opacity=rim_op, radius=rad, shadow=shdw, name=name,
        )
    return add_rect(
        ctx.slide, box, ctx.theme,
        fill=bg_fill, line=line, width=hair_w,
        line_opacity=1.0 if line_opacity is None else line_opacity,
        radius=rad, name=name,
    )


def _block(ctx, box, *, name="a_block", flip=False, use_gradient=True,
           fill=None, angle=None, radius=0):
    """整幅或半幅色块：支持渐变与纯色。"""
    if fill is not None:
        return add_rect(ctx.slide, box, ctx.theme, fill=fill, radius=radius, name=name)
    grad_on = bool(_eff(ctx, "gradient_blocks", True)) and use_gradient
    if grad_on:
        ang = angle if angle is not None else (215 if flip else 35)
        grad = {
            "angle": ang,
            "stops": [
                (0.0, _c(ctx, "grad_from"), 1.0),
                (1.0, _c(ctx, "grad_to"), 1.0),
            ],
        }
        return add_rect(ctx.slide, box, ctx.theme, gradient=grad, radius=radius, name=name)
    return add_rect(ctx.slide, box, ctx.theme, fill=_c(ctx, "block"), radius=radius, name=name)


def _watermark(ctx, box, text, *, name="a_wm", color=None, alpha=None,
               align="right", anchor="middle", size=None, latin=None, font="num"):
    """低透明度大字水印（fit=False，不抢前景可读性；默认对齐数字字体）。"""
    op = float(_eff(ctx, "watermark_alpha", 0.07)) if alpha is None else float(alpha)
    col = color or _c(ctx, "accent")
    sz = size or _ts(ctx, "watermark")
    para_kw = {"opacity": op, "bold": True}
    if latin:
        para_kw["latin"] = latin
    return add_text(
        ctx.slide, box, [Para(str(text), **para_kw)], ctx.theme,
        name=name, size=sz, color=col, bold=True,
        align=align, anchor=anchor, fit=False, font=font,
    )


def _scrim_overlay(ctx, *, flip=False, mode=None):
    """在整幅背景图上叠半透明渐变遮罩，保证前景文字清晰。"""
    bg_hex = _c(ctx, "bg")
    if mode == "full":
        grad = {
            "angle": 90,
            "stops": [(0.0, bg_hex, 0.74), (1.0, bg_hex, 0.82)],
        }
    elif flip:
        grad = {
            "angle": 180,
            "stops": [(0.0, bg_hex, 0.94), (0.55, bg_hex, 0.78), (1.0, bg_hex, 0.14)],
        }
    else:
        grad = {
            "angle": 0,
            "stops": [(0.0, bg_hex, 0.94), (0.55, bg_hex, 0.78), (1.0, bg_hex, 0.14)],
        }
    return add_rect(ctx.slide, ctx.full(0, 0, 1, 1), ctx.theme,
                    gradient=grad, name="a_scrim")


def _header(ctx, page, *, top=0.0, cols=None):
    """四套主题各自独立的报头方言（彻底告别 v1 红杠+短横线套路）。

    - swiss:    朱红实底方章眉题 + 大号黑体标题 + 通栏 1.8pt 粗黑结构线
    - navy:     宽字距金色眉题 + 衬线大标题 + 通栏极细渐隐金线
    - academic: 期刊小体眉题 + 典雅衬线标题 + 牛津“粗+细”双通栏线
    - morandi:  柔色圆角胶囊眉题 + 温润衬线标题 + 极淡浅石通栏细线
    """
    dialect = _dialect(ctx)
    if cols is not None:
        hx, hw = _col(ctx, cols[0], cols[1])
    else:
        hx, hw = _col(ctx, 1, 12)
    kicker = str(page.get("kicker") or "").strip()
    title = str(page.get("title") or "").strip()
    y = top

    # 1) 眉题形态：按方言差异化
    if kicker:
        ku = kicker.upper()
        k_sz = _ts(ctx, "kicker")
        k_w_pt = text_units(ku, k_sz) * 1.18 + 18.0
        pill_w = min(hw * 0.88, max(0.08, k_w_pt / max(1.0, ctx.iw)))
        if dialect == "swiss":
            # 瑞士红底反白方章
            add_rect(ctx.slide, ctx.box(hx, y, pill_w, 0.036), ctx.theme,
                     fill=_c(ctx, "accent"), radius=0, name="k_pill")
            add_text(ctx.slide, ctx.box(hx, y, pill_w, 0.036), ku, ctx.theme,
                     name="k_kicker", size=k_sz, color=_c(ctx, "on_accent"),
                     bold=True, tracking=1.6, align="center", anchor="middle", fit=False)
            y += 0.050
        elif dialect == "morandi":
            # 莫兰迪柔色大圆角胶囊标签
            add_rect(ctx.slide, ctx.box(hx, y, pill_w + 0.012, 0.038), ctx.theme,
                     fill=_c(ctx, "panel_hi"), radius=9, name="k_pill")
            add_text(ctx.slide, ctx.box(hx, y, pill_w + 0.012, 0.038), ku, ctx.theme,
                     name="k_kicker", size=k_sz, color=_c(ctx, "accent"),
                     bold=True, tracking=1.4, align="center", anchor="middle", fit=False)
            y += 0.050
        elif dialect == "academic":
            # 学术期刊纯排版小体眉题（无生硬横杠）
            add_text(ctx.slide, ctx.box(hx, y, hw, 0.034), ku, ctx.theme,
                     name="k_kicker", size=k_sz, color=_c(ctx, "accent"),
                     bold=True, tracking=2.4, anchor="middle", fit=False)
            y += 0.038
        else:
            # 深蓝鎏金：精致小圆点感宽字距金字眉题
            add_text(ctx.slide, ctx.box(hx, y, hw, 0.034), ku, ctx.theme,
                     name="k_kicker", size=k_sz, color=_c(ctx, "accent"),
                     bold=True, tracking=2.6, anchor="middle", fit=False)
            y += 0.040

    # 2) 标题：按实际估算行数紧贴自适应高度
    if title:
        title_w = hw if cols is not None else min(hw, 0.84)
        title_sz = _ts(ctx, "title") * (0.86 if (cols is not None and cols[1] <= 4) else 1.0)
        lines = _est_lines(title, title_sz, title_w * ctx.iw)
        if lines <= 1:
            title_h, step_h = 0.094, 0.100
        elif lines == 2:
            title_h, step_h = 0.180, 0.188
        else:
            title_h, step_h = 0.252, 0.260
        add_text(ctx.slide, ctx.box(hx, y, title_w, title_h), title, ctx.theme,
                 name="t_title", size=title_sz, bold=True,
                 anchor="top", font="head", line_spacing=1.14)
        y += step_h

    # 3) 报头收口结构线（保留 k_rule 命名以维持 Morph 轨道，但视觉彻底差异化）
    if dialect == "swiss":
        # 瑞士通栏 1.8pt 粗黑结构线
        add_rect(ctx.slide, ctx.box(hx, y, hw, 0.0042), ctx.theme,
                 fill=_c(ctx, "text"), name="k_rule")
        return y + 0.034
    if dialect == "academic":
        # 牛津专著“粗+细”双线通栏
        add_rect(ctx.slide, ctx.box(hx, y, hw, 0.0036), ctx.theme,
                 fill=_c(ctx, "accent"), name="k_rule")
        add_rect(ctx.slide, ctx.box(hx, y + 0.0075, hw, 0.0014), ctx.theme,
                 fill=_c(ctx, "accent"), opacity=0.55, name="k_subrule")
        return y + 0.038
    if dialect == "navy":
        # 鎏金全宽微光细线（实心色保证 morph_plan 自动读取金轨色）
        add_rect(ctx.slide, ctx.box(hx, y, hw, 0.0022), ctx.theme,
                 fill=_c(ctx, "accent"), opacity=0.72, name="k_rule")
        return y + 0.034
    # morandi：极淡通栏石色细线
    add_rect(ctx.slide, ctx.box(hx, y, hw, 0.0018), ctx.theme,
             fill=_c(ctx, "hair"), name="k_rule")
    return y + 0.034


def _draw_takeaway_strip(ctx, text, y=0.815, h=0.078):
    """轻量化现代底部结论带（彻底告别笨重纯黑通栏块）。"""
    dialect = _dialect(ctx)
    if dialect == "swiss":
        # 瑞士：粗红左竖柱 + 浅石底带 + 醒目黑字
        add_rect(ctx.slide, ctx.box(0.0, y, 1.0, h), ctx.theme,
                 fill=_c(ctx, "panel_hi"), name="r_take")
        add_rect(ctx.slide, ctx.box(0.0, y, 0.008, h), ctx.theme,
                 fill=_c(ctx, "accent"), name="k_take")
        add_text(ctx.slide, ctx.box(0.026, y, 0.95, h), text, ctx.theme,
                 name="b_take", size=_ts(ctx, "h"), color=_c(ctx, "text"),
                 bold=True, anchor="middle", fit=True)
    elif dialect == "academic":
        # 学术：上细绿线 + 浅米纸底带 + 深墨绿衬线结论
        add_rect(ctx.slide, ctx.box(0.0, y, 1.0, h), ctx.theme,
                 fill=_c(ctx, "panel_hi"), name="r_take")
        add_rect(ctx.slide, ctx.box(0.0, y, 1.0, 0.003), ctx.theme,
                 fill=_c(ctx, "accent"), name="k_take")
        add_text(ctx.slide, ctx.box(0.024, y, 0.952, h), text, ctx.theme,
                 name="b_take", size=_ts(ctx, "h"), color=_c(ctx, "accent"),
                 bold=True, anchor="middle", font="head", fit=True)
    elif dialect == "navy":
        # 深蓝鎏金：微亮深蓝玻璃带 + 左端鎏金竖标
        add_rect(ctx.slide, ctx.box(0.0, y, 1.0, h), ctx.theme,
                 fill=_c(ctx, "panel_hi"), line=_c(ctx, "hair"), width=0.6,
                 radius=4, name="r_take")
        add_rect(ctx.slide, ctx.box(0.0, y + 0.012, 0.006, h - 0.024), ctx.theme,
                 fill=_c(ctx, "accent"), radius=2, name="k_take")
        add_text(ctx.slide, ctx.box(0.026, y, 0.95, h), text, ctx.theme,
                 name="b_take", size=_ts(ctx, "h"), color=_c(ctx, "text"),
                 bold=True, anchor="middle", fit=True)
    else:
        # 莫兰迪：温润燕麦柔圆角底带 + 深陶红衬线强调句
        add_rect(ctx.slide, ctx.box(0.0, y, 1.0, h), ctx.theme,
                 fill=_c(ctx, "panel_hi"), radius=10, name="r_take")
        add_text(ctx.slide, ctx.box(0.028, y, 0.944, h), text, ctx.theme,
                 name="b_take", size=_ts(ctx, "h"), color=_c(ctx, "accent"),
                 bold=True, anchor="middle", font="head", fit=True)


def _bg_image(ctx, page, *, overlay_mode="side", flip=False):
    """画 cover/section/closing/quote 的整幅背景图；缺字段不报错，无效声明画占位。

    默认走 ``bg_mode="native"``：把照片与渐变遮罩烘焙后写入原生 ``<p:bg><a:blipFill>``，
    彻底消除前景 ``a_bg``/``a_scrim`` 在翻页与 Morph 期间的闪白和溶解噪点。
    显式传 ``bg_mode="shape"`` 可回退旧版前景形状模式。
    """
    if "bg_image" not in page:
        return False
    mode = str(page.get("bg_mode") or ctx.brief.get("bg_mode") or "native").lower()
    if mode != "shape" and hasattr(ctx, "native_bg"):
        path = ctx.native_bg(page["bg_image"], overlay_mode=overlay_mode, flip=flip, slot="a_bg")
        if path:
            set_slide_bg_image(ctx.slide, path)
            ctx._bg_baked = True
            ctx.set_native_bg_source(path)
            return True
    else:
        path = ctx.photo(page["bg_image"], ctx.W, ctx.H, slot="a_bg")
        if path:
            add_picture_cover(ctx.slide, path, ctx.full(0, 0, 1, 1), name="a_bg")
            ctx._bg_baked = False
            return True

    add_rect(ctx.slide, ctx.full(0, 0, 1, 1), ctx.theme, fill=_c(ctx, "panel"),
             line=_c(ctx, "hair"), name="a_bg_ph")
    add_text(ctx.slide, ctx.full(0.38, 0.48, 0.24, 0.04), "背景图占位", ctx.theme,
             name="a_bg_ph_t", size=_ts(ctx, "caption"), color=_c(ctx, "dim"),
             align="center", fit=False)
    return False


def _side_image_card(ctx, page, box, *, name="c_fig"):
    """在留白区绘制带细主题边框的编辑级配图卡（替代重复大号水印 a_wm）。

    未声明 ``side_image`` 时返回 ``False``，调用方按原样回退水印；
    声明了但图片无效/缺失时画规范 ``c_fig_ph`` 占位并返回 ``True``。
    """
    if "side_image" not in page:
        return False
    spec = page["side_image"]
    x, y, w, h = box
    w_pt, h_pt = w * ctx.iw, h * ctx.ih
    rect = ctx.box(x, y, w, h)
    path = ctx.photo(spec, w_pt, h_pt, slot=name)
    if path:
        focus = spec.get("focus", (0.5, 0.5)) if isinstance(spec, dict) else (0.5, 0.5)
        pic = add_picture_cover(ctx.slide, path, rect, name=name, focus=focus)
        try:
            border_col = (spec.get("border_color") if isinstance(spec, dict) else None) or _c(ctx, "accent")
            border_w = float(spec.get("border_width", 0.9)) if isinstance(spec, dict) else 0.9
            if border_w > 0:
                pic.line.color.rgb = rgb(border_col)
                pic.line.width = Pt(border_w)
        except Exception:
            pass
        return True
    add_rect(ctx.slide, rect, ctx.theme, fill=_c(ctx, "panel"),
             line=_c(ctx, "hair"), name=name + "_ph")
    add_text(ctx.slide, ctx.box(x, y + h / 2 - 0.02, w, 0.04), "配图占位", ctx.theme,
             name=name + "_ph_t", size=_ts(ctx, "caption"), color=_c(ctx, "dim"),
             align="center", fit=False)
    return True


def _try_item_icon(ctx, item, box_pt, *, name, color, pad_ratio=0.22):
    """若条目声明 ``icon`` 字段，在 ``box_pt`` 内绘制原生矢量图标；成功返回 True。"""
    if not isinstance(item, dict) or not item.get("icon"):
        return False
    bx, by, bw, bh = box_pt
    side = min(bw, bh) * (1.0 - 2.0 * pad_ratio)
    if side < 6.0:
        return False
    ix = bx + (bw - side) / 2.0
    iy = by + (bh - side) / 2.0
    shp = icon_kit.add_icon(
        ctx.slide,
        (ix, iy, side, side),
        str(item["icon"]),
        ctx.theme,
        color=color,
        stroke_width=max(1.3, round(1.8 * ctx.scale, 1)),
        name=name,
    )
    return shp is not None


def _figure(ctx, page, box, name="c_fig", *, full_coord=False):
    """按 page.chart / page.image 放置图形；图表默认原生可编辑，缺素材时画占位块。"""
    x, y, w, h = box
    w_pt = w * ctx.W if full_coord else w * ctx.iw
    h_pt = h * ctx.H if full_coord else h * ctx.ih
    rect = ctx.full(x, y, w, h) if full_coord else ctx.box(x, y, w, h)
    if page.get("chart"):
        ok, _mode = ctx.draw_chart(page["chart"], rect, name=name, slot=name)
        if ok:
            return True
    elif "image" in page:
        path = ctx.photo(page["image"], w_pt, h_pt, slot=name)
        if path:
            image_spec = page.get("image")
            focus = image_spec.get("focus", (0.5, 0.5)) if isinstance(image_spec, dict) else (0.5, 0.5)
            add_picture_cover(ctx.slide, path, rect, name=name, focus=focus)
            return True
    add_rect(ctx.slide, rect, ctx.theme, fill=_c(ctx, "panel"),
             line=_c(ctx, "hair"), name=name + "_ph")
    lbl_rect = ctx.full(x, y + h / 2 - 0.02, w, 0.04) if full_coord else ctx.box(x, y + h / 2 - 0.02, w, 0.04)
    add_text(ctx.slide, lbl_rect, "图片占位", ctx.theme,
             name=name + "_ph_t", size=_ts(ctx, "caption"), color=_c(ctx, "dim"),
             align="center", fit=False)
    return False


# ---------------------------------------------------------------- 4 门面原型（按方言彻底分化）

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


# ---------------------------------------------------------------- 11 内容原型（去方框化）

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

        lab_y = by + (0.046 if is_hero else 0.030)
        lab_para = [Para(item.get("label", ""), opacity=0.90 if is_hero else 1.0, bold=True)]
        add_text(ctx.slide, ctx.box(bx + pad_x, lab_y, bw - 2 * pad_x, 0.060),
                 lab_para, ctx.theme, name=f"b_lab{i}",
                 size=max(_ts(ctx, "caption") * 1.18, 10.6), color=fg_sub,
                 bold=True, fit=True)

        raw_value = item.get("value")
        if raw_value is None:
            ctx.warn("KPI_VALUE", slot=f"n_val{i}", material=item.get("label", ""),
                     reason="缺少数值 value", action="使用「—」占位")
        value = "—" if raw_value is None else str(raw_value)
        unit_txt = _format_unit(item.get("unit") or "")
        note = item.get("note")
        note_h = 0.084 if note else 0.015
        value_y = lab_y + 0.058
        value_h = max(0.07, (by + bh) - value_y - note_h - 0.014)

        box_w_pt = (bw - 2 * pad_x) * ctx.iw
        box_h_pt = value_h * ctx.ih
        base_kpi = _ts(ctx, "kpi") * (1.36 if is_hero else (0.98 if bh < 0.28 else 1.08))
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
            note_y = by + bh - (0.090 if is_hero else 0.076)
            note_para = [Para(note, opacity=0.88 if is_hero else 1.0)]
            add_text(ctx.slide, ctx.box(bx + pad_x, note_y, bw - 2 * pad_x, 0.070),
                     note_para, ctx.theme, name=f"s_note{i}",
                     size=max(_ts(ctx, "caption") * 1.08, 9.8),
                     color=fg_sub, line_spacing=1.26, fit=True)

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
        add_text(ctx.slide, ctx.box(rx, y, rw, 0.74 - y), body, ctx.theme,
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
    ratio = float(page.get("ratio", 0.52))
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
            txt_x = ratio - 0.005
            txt_w = 1.0 - txt_x
        else:
            fw = ratio
            fx = 1.0 - fw
            txt_x = 0.0
            txt_w = 1.0 - ratio - 0.03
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

        add_text(ctx.slide, ctx.box(x, content_top, cw, 0.068),
                 _item_head(step), ctx.theme, name=f"b_h{i}",
                 size=_ts(ctx, "h") * 1.24, bold=True, anchor="top",
                 font="head", fit=True)
        add_text(ctx.slide, ctx.box(x, content_top + 0.082, cw, rem_h - 0.082),
                 _item_body(step), ctx.theme, name=f"b_t{i}",
                 size=_ts(ctx, "body") * 0.92, color=_c(ctx, "muted"),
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
    if take:
        take_sz = _ts(ctx, "h") * 1.22
        est_l = _est_lines(take, take_sz, (lw - 0.024) * ctx.iw)
        bar_h = min(0.20, max(0.088, est_l * 0.052))
        add_rect(ctx.slide, ctx.box(lx, top + 0.036, 0.006, bar_h), ctx.theme,
                 fill=_c(ctx, "accent"), name="r_take")
        add_text(ctx.slide, ctx.box(lx + 0.024, top + 0.032, lw - 0.024, max(bar_h + 0.04, 0.25)),
                 take, ctx.theme, name="b_take", size=take_sz,
                 bold=True, color=_c(ctx, "text"), anchor="top",
                 line_spacing=1.36, fit=True, font="head")
    # 左下角：优先用 side_image 编辑级照片卡，否则回退克制项数水印
    if not _side_image_card(ctx, page, (lx, 0.55, lw, 0.32)):
        _watermark(ctx, ctx.box(lx, 0.56, lw, 0.32), f"{n:02d}", name="a_wm",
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
        # 顶边/行间极细台账线
        add_rect(ctx.slide, ctx.box(rx, y, rw, 0.0028 if i == 0 else 0.0014), ctx.theme,
                 fill=_c(ctx, "text") if (i == 0 and dialect == "swiss") else _c(ctx, "hair"),
                 name=f"k_sep{i}")
        # 仅偶数行给极轻底纹（零阴影、零外框）
        if i % 2 == 1:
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
                 size=_ts(ctx, "h") * 1.04, bold=True, anchor="middle", fit=True)
        add_text(ctx.slide, ctx.box(bx, y + 0.012, bw, row_h - 0.024),
                 _item_body(item), ctx.theme, name=f"b_t{i}",
                 size=_ts(ctx, "body"), color=_c(ctx, "muted"),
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
            if str(it.get("phase", "")).strip() == raw_cur.strip():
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
                 item.get("phase", ""), ctx.theme, name=f"b_ph{i}",
                 size=_ts(ctx, "h") * (1.38 if is_cur else 1.18),
                 color=_c(ctx, "accent") if done else _c(ctx, "muted"),
                 bold=True, align="center", anchor="bottom", fit=True, font="num")
        # 竖向引线直抵卡片顶沿或文字正上方（消除悬空脱节）
        stem_bot = (text_y - 0.004) if is_cur else (text_y + 0.042)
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
                 item.get("text", ""), ctx.theme, name=f"b_tl{i}",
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
            if i > 0:
                add_rect(ctx.slide, ctx.box(rx, y - 0.018, rw, 0.0014), ctx.theme,
                         fill=_c(ctx, "hair"), name=f"k_sep{i}")
            add_text(ctx.slide, ctx.box(rx, y, 0.056, 0.062), f"{i + 1:02d}",
                     ctx.theme, name=f"n_idx{i}", size=_ts(ctx, "index") * 1.12,
                     color=_c(ctx, "accent"), bold=True, anchor="top", fit=False, font="num")
            ih = _item_head(item)
            ib = _item_body(item)
            head_h = min(0.050, step * 0.36) if ih else 0.0
            body_h = step - head_h - 0.024
            if ih:
                add_text(ctx.slide, ctx.box(rx + 0.062, y + 0.004, rw - 0.062, head_h),
                         ih, ctx.theme, name=f"b_h{i}", size=_ts(ctx, "h") * 1.14,
                         bold=True, anchor="top", fit=True)
            add_text(ctx.slide, ctx.box(rx + 0.062, y + head_h + 0.006, rw - 0.062, body_h),
                     ib, ctx.theme, name=f"b_t{i}", size=_ts(ctx, "body") * 1.06,
                     color=_c(ctx, "muted"), line_spacing=1.38, fit=True)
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
            add_rect(ctx.slide, ctx.box(x, y, cw, 0.0028 if dialect == "swiss" else 0.0018),
                     ctx.theme, fill=_c(ctx, "text") if dialect == "swiss" else _c(ctx, "hair"),
                     name=f"k_accent{i}")
            add_text(ctx.slide, ctx.box(x, y + 0.016, 0.048, 0.052),
                     f"{i + 1:02d}", ctx.theme, name=f"n_idx{i}",
                     size=_ts(ctx, "index") * 0.90, color=_c(ctx, "accent"),
                     bold=True, anchor="top", fit=False, font="num")
            ih = _item_head(item)
            ib = _item_body(item)
            if ih:
                add_text(ctx.slide, ctx.box(x + 0.054, y + 0.018, cw - 0.054, 0.048),
                         ih, ctx.theme, name=f"b_h{i}", size=_ts(ctx, "h") * 1.06,
                         bold=True, anchor="top", fit=True)
            body_y = y + (0.072 if ih else 0.020)
            add_text(ctx.slide, ctx.box(x + 0.054, body_y, cw - 0.054, y + ch - body_y - 0.010),
                     ib, ctx.theme, name=f"b_t{i}", size=_ts(ctx, "body"),
                     color=_c(ctx, "muted"), line_spacing=1.32, fit=True)
    else:
        step = min(0.205, (bottom - y0) / len(items))
        if step < 0.07:
            raise SystemExit(f"bullets 页放不下 {len(items)} 条内容；请拆页或精简条目。")
        y = y0 + max(0.0, ((bottom - y0) - step * len(items)) * 0.25)
        for i, item in enumerate(items):
            if i > 0:
                add_rect(ctx.slide, ctx.box(0.0, y - 0.012, 1.0, 0.0014), ctx.theme,
                         fill=_c(ctx, "hair"), name=f"k_sep{i}")
            add_text(ctx.slide, ctx.box(0.0, y, 0.056, 0.06), f"{i + 1:02d}",
                     ctx.theme, name=f"n_idx{i}", size=_ts(ctx, "index"),
                     color=_c(ctx, "accent"), bold=True, anchor="top", fit=False, font="num")
            ih = _item_head(item)
            ib = _item_body(item)
            head_h = min(0.048, step * 0.36) if ih else 0.0
            body_h = step - head_h - 0.018
            if ih:
                add_text(ctx.slide, ctx.box(0.064, y + 0.003, 0.936, head_h), ih,
                         ctx.theme, name=f"b_h{i}", size=_ts(ctx, "h"), bold=True,
                         anchor="top", fit=True)
            add_text(ctx.slide, ctx.box(0.064, y + head_h + 0.004, 0.936, body_h),
                     ib, ctx.theme, name=f"b_t{i}", size=_ts(ctx, "body"),
                     color=_c(ctx, "muted"), line_spacing=1.34, fit=True)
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

        # 按方言决定容器形态（零顶边小眉毛！）
        if dialect == "swiss":
            # 瑞士开放分栏：无封闭框，仅栏间细纵线
            if col > 0:
                add_rect(ctx.slide, ctx.box(x - cgap / 2, y + 0.01, 0.0014, ch - 0.04),
                         ctx.theme, fill=_c(ctx, "hair"), name=f"k_vsep{i}")
            pad_x = 0.004
        elif dialect == "academic":
            # 学术期刊：纯纸面细线分栏
            if col > 0:
                add_rect(ctx.slide, ctx.box(x - cgap / 2, y + 0.01, 0.0014, ch - 0.04),
                         ctx.theme, fill=_c(ctx, "hair"), name=f"k_vsep{i}")
            pad_x = 0.006
        else:
            # navy & morandi：精致纯净画卡（紧凑内边距，放大图表占比）
            _card(ctx, ctx.box(x, y, cw, ch), name=f"r_card{i}")
            pad_x = 0.012

        has_fig = bool(item.get("chart") or ("image" in item))
        inner_y = y + (0.010 if dialect in ("swiss", "academic") else 0.016)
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
                     bold=True, anchor="top", font="head", fit=True)
            inner_y += 0.052
        if body_txt:
            rem_h = max(0.04, y + ch - inner_y - 0.012)
            add_text(ctx.slide, ctx.box(x + pad_x, inner_y, cw - 2 * pad_x, rem_h),
                     body_txt, ctx.theme, name=f"b_t{i}", size=_ts(ctx, "body") * 0.98,
                     color=_c(ctx, "muted"), line_spacing=1.34, fit=True)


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


REGISTRY = {
    "cover": cover,
    "section": section,
    "agenda": agenda,
    "kpis": kpis,
    "split": split,
    "process": process,
    "steps": steps,
    "compare": compare,
    "timeline": timeline,
    "bullets": bullets,
    "closing": closing,
    "quote": quote,
    "bignumber": bignumber,
    "grid": grid,
    "matrix": matrix,
    "table": table,
    "svg": svg,
}
