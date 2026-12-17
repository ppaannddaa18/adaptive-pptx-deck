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

_HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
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
    hex_luma,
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
    return hex_luma(_c(ctx, "bg")) < 89.25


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
    """12 栏虚拟网格坐标：start 为 1-based 起始栏，span 为跨栏数，返回归一化 (x, w)。"""
    n_cols = 12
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
