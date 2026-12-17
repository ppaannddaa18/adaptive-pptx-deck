"""PPT 引擎原语：几何、字体、形状、图片、文本自适应。

所有坐标单位为 pt；归一化坐标由 build_deck 的 Ctx 负责换算。
本模块不读数据、不做版式决策，只保证同样的调用在任何主题下都产出合法 OOXML。
"""
from __future__ import annotations

import math
import os
import sys
from lxml import etree
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

_DECKKIT_DIR = os.path.dirname(os.path.abspath(__file__))
if _DECKKIT_DIR not in sys.path:
    sys.path.insert(0, _DECKKIT_DIR)
import ooxml_utils  # noqa: E402


# ---------------------------------------------------------------- basics

def pt(value):
    """pt -> EMU (int)."""
    return Emu(int(round(float(value) * 12700)))


def rgb(value, fallback="000000"):
    """'2FD8C4' / '#2fd8c4' / '#FFF' -> RGBColor（支持 3 位展开与安全校验）。"""
    return RGBColor.from_string(ooxml_utils.normalize_hex(value, fallback=fallback))


ALIGN = {
    "left": PP_ALIGN.LEFT,
    "center": PP_ALIGN.CENTER,
    "right": PP_ALIGN.RIGHT,
    "justify": PP_ALIGN.JUSTIFY,
}
ANCHOR = {
    "top": MSO_ANCHOR.TOP,
    "middle": MSO_ANCHOR.MIDDLE,
    "bottom": MSO_ANCHOR.BOTTOM,
}


def _strip_style(shape):
    """删掉继承的主题样式（阴影/描边/填充），避免主题切换时出现幽灵效果。"""
    el = shape._element
    style = el.find(qn("p:style"))
    if style is not None:
        el.remove(style)
    try:
        shape.shadow.inherit = False
    except Exception:
        pass


def _alpha(color_el, opacity):
    if opacity is None or opacity >= 0.999:
        return
    alpha = etree.SubElement(color_el, qn("a:alpha"))
    alpha.set("val", str(int(max(0.0, min(1.0, opacity)) * 100000)))


# ---------------------------------------------------------------- type

def _has_cjk(text):
    return any(0x2E80 <= ord(ch) <= 0x9FFF or 0xF900 <= ord(ch) <= 0xFAFF
               or 0x3000 <= ord(ch) <= 0x303F or 0xFF00 <= ord(ch) <= 0xFFEF
               for ch in str(text))


def set_run_font(run, *, latin, cjk, size, color, bold=False, italic=False, tracking=None):
    """设置一个 run 的中英文字体。a:ea 必须显式写入，否则中文会退回主题字体。"""
    font = run.font
    font.name = latin
    font.size = Pt(size)
    font.bold = bold
    font.italic = italic
    font.color.rgb = rgb(color)

    rpr = run._r.get_or_add_rPr()
    if _has_cjk(run.text):
        rpr.set("lang", "zh-CN")
    if tracking:
        rpr.set("spc", str(int(round(float(tracking) * 100))))

    ooxml_utils.set_rpr_ea_ordered(rpr, cjk)


def text_units(text, size):
    """粗略估算一行文字占多少 pt 宽：CJK 按 1em，西文按 0.55em。"""
    units = 0.0
    for ch in str(text):
        if ch == "\n":
            continue
        units += 1.0 if ord(ch) >= 0x2E80 else 0.55
    return units * size


def _para_plain_text(item):
    if isinstance(item, Para):
        if item.text:
            return item.text
        if item.runs:
            return "".join(str(r.get("text", "")) for r in item.runs)
        return ""
    return str(item)


def estimate_height(paras, size, box_w, line_spacing=1.2, space_after=4, *, base_bold=False, base_tracking=0.0):
    total = 0.0
    for item in paras:
        text = _para_plain_text(item)
        indent = 11.0 if (isinstance(item, Para) and item.bullet) else 0.0
        eff_w = max(1.0, box_w - indent)
        eff_ls = (item.line_spacing if (isinstance(item, Para) and item.line_spacing) else line_spacing)
        eff_sa = (item.space_after if (isinstance(item, Para) and item.space_after is not None) else space_after)
        eff_sz = float(size)
        is_bold = bool(base_bold)
        eff_trk = float(base_tracking or 0.0)
        if isinstance(item, Para):
            if item.size is not None:
                eff_sz = max(eff_sz, float(item.size))
            if item.bold is not None:
                is_bold = bool(item.bold)
            if item.tracking is not None:
                eff_trk = float(item.tracking)
            if item.runs:
                for seg in item.runs:
                    if isinstance(seg, dict):
                        if seg.get("size") is not None:
                            eff_sz = max(eff_sz, float(seg["size"]))
                        if seg.get("bold"):
                            is_bold = True
                        if seg.get("tracking") is not None:
                            eff_trk = max(eff_trk, float(seg["tracking"]))
        bold_factor = 1.08 if is_bold else 1.0
        parts = (text or " ").split("\n")
        lines = 0
        for part in parts:
            part_w = text_units(part, eff_sz) * bold_factor + max(0, len(part) - 1) * max(0.0, eff_trk)
            lines += max(1, math.ceil(part_w / eff_w))
        # PowerPoint 的中文行高约是字号的 1.35–1.45 倍，这里留 15% 余量避免溢出
        total += lines * eff_sz * eff_ls * 1.15 + eff_sa
    return total


def fit_size(paras, box_w, box_h, size, min_size=6.0, line_spacing=1.2, space_after=4, *, base_bold=False, base_tracking=0.0):
    """按框大小回退字号，保证长短内容都能放下。"""
    orig = float(size)
    size = orig
    while size > min_size:
        ratio = (size / orig) if orig > 0 else 1.0
        scaled_paras = []
        for item in paras:
            if isinstance(item, Para) and (item.size is not None or item.runs):
                cloned = Para(
                    item.text,
                    runs=[
                        {**r, "size": max(min_size, float(r["size"]) * ratio)} if isinstance(r, dict) and r.get("size") is not None else r
                        for r in item.runs
                    ] if item.runs else None,
                    size=(max(min_size, float(item.size) * ratio) if item.size is not None else None),
                    bold=item.bold,
                    line_spacing=item.line_spacing,
                    space_after=item.space_after,
                    bullet=item.bullet,
                    tracking=item.tracking,
                )
                scaled_paras.append(cloned)
            else:
                scaled_paras.append(item)
        if estimate_height(scaled_paras, size, box_w, line_spacing, space_after,
                           base_bold=base_bold, base_tracking=base_tracking) <= box_h:
            return round(size, 1)
        size -= 0.5
    return round(min_size, 1)


def _overflowing_token(paras, size, box_w):
    """找一个无法断行、且比框还宽的纯西文 token（URL、编号等）。"""
    for item in paras:
        text = _para_plain_text(item)
        for token in str(text).replace("\n", " ").split(" "):
            if not token:
                continue
            if any(ord(ch) >= 0x2E80 for ch in token):
                continue
            if text_units(token, size) > box_w:
                return token
    return None


class Para:
    """一个段落的描述。runs 为空时用 text 单 run。"""

    def __init__(self, text="", **kw):
        self.text = text
        self.runs = kw.pop("runs", None)
        self.size = kw.pop("size", None)
        self.color = kw.pop("color", None)
        self.bold = kw.pop("bold", None)
        self.latin = kw.pop("latin", None)
        self.cjk = kw.pop("cjk", None)
        self.align = kw.pop("align", None)
        self.line_spacing = kw.pop("line_spacing", None)
        self.space_after = kw.pop("space_after", None)
        self.bullet = kw.pop("bullet", None)
        self.tracking = kw.pop("tracking", None)
        self.opacity = kw.pop("opacity", None)


def _as_paras(paras):
    if paras is None:
        return [Para("")]
    if isinstance(paras, (str, Para)):
        paras = [paras]
    elif isinstance(paras, dict):
        paras = [paras]
    elif not isinstance(paras, (list, tuple)):
        paras = [str(paras)]
    out = []
    for item in paras:
        if item is None:
            out.append(Para(""))
        elif isinstance(item, Para):
            out.append(item)
        elif isinstance(item, dict):
            out.append(Para(**item))
        else:
            out.append(Para(str(item)))
    return out or [Para("")]


def _set_bullet(paragraph, char="·", indent_pt=11):
    ppr = paragraph._p.get_or_add_pPr()
    ppr.set("marL", str(int(pt(indent_pt))))
    ppr.set("indent", str(int(-pt(indent_pt))))
    bu_font = etree.SubElement(ppr, qn("a:buFont"))
    bu_font.set("typeface", "Arial")
    bu_char = etree.SubElement(ppr, qn("a:buChar"))
    bu_char.set("char", char)


def add_text(
    slide,
    box,
    paras,
    theme,
    *,
    name=None,
    size=None,
    color=None,
    bold=False,
    align="left",
    anchor="top",
    fit=True,
    line_spacing=1.2,
    space_after=4,
    margin=(0, 0, 0, 0),
    tracking=None,
    font="body",
):
    """在 box 内写入一段或多段文字。fit=True 时按框自动回退字号。"""
    x, y, w, h = box
    para_list = _as_paras(paras)
    orig_size = float(size if size is not None else theme["type_scale"]["body"])
    base_size = orig_size
    base_color = color or theme["colors"]["text"]
    fonts = theme["fonts"]
    if font == "head":
        latin = fonts.get("head_latin") or fonts["latin"]
        cjk = fonts.get("head_cjk") or fonts["cjk"]
    elif font == "num":
        latin = fonts.get("num_latin") or fonts.get("head_latin") or fonts["latin"]
        cjk = fonts.get("head_cjk") or fonts["cjk"]
    else:
        latin = fonts["latin"]
        cjk = fonts["cjk"]

    ml, mt, mr, mb = (float(v) for v in margin)
    inner_w = max(1.0, w - ml - mr)
    inner_h = max(1.0, h - mt - mb)
    min_sz = float(theme["type_scale"].get("min", 6.0))
    if fit:
        base_size = fit_size(para_list, inner_w, inner_h, base_size, min_sz,
                             line_spacing, space_after,
                             base_bold=bool(bold), base_tracking=float(tracking or 0.0))
    shrink_ratio = (base_size / orig_size) if (fit and orig_size > 0 and base_size < orig_size) else 1.0

    token = _overflowing_token(para_list, base_size, inner_w)
    if token:
        print(f"[warn] {name or 'text'} 含超长西文 token，可能横向溢出：{token[:28]}")

    tb = slide.shapes.add_textbox(pt(x), pt(y), pt(w), pt(h))
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left, tf.margin_top, tf.margin_right, tf.margin_bottom = [pt(v) for v in margin]
    tf.vertical_anchor = ANCHOR.get(str(anchor or "top").strip().lower(), ANCHOR["top"])

    for i, para in enumerate(para_list):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = ALIGN.get(str(para.align or align or "left").strip().lower(), ALIGN["left"])
        p.line_spacing = para.line_spacing or line_spacing
        p.space_before = Pt(0)
        p.space_after = Pt(para.space_after if para.space_after is not None else space_after)
        # 启用 PowerPoint 原生东亚避头尾禁则与标点悬挂，防止中文标点掉到行首。
        ppr = p._p.get_or_add_pPr()
        ppr.set("eaLnBrk", "1")
        ppr.set("hangingPunct", "1")
        if para.bullet:
            _set_bullet(p, para.bullet if isinstance(para.bullet, str) else "·")

        runs = para.runs
        if runs is None:
            runs = [{
                "text": para.text,
                "size": para.size,
                "color": para.color,
                "bold": para.bold,
                "latin": para.latin,
                "cjk": para.cjk,
                "tracking": para.tracking,
                "opacity": para.opacity,
            }]
        for seg in runs:
            run = p.add_run()
            raw_t = seg.get("text", "")
            run.text = "" if raw_t is None else str(raw_t)
            seg_raw_sz = seg.get("size")
            if seg_raw_sz is not None:
                eff_sz = max(min_sz, round(float(seg_raw_sz) * shrink_ratio, 1))
            else:
                eff_sz = base_size
            set_run_font(
                run,
                latin=seg.get("latin") or latin,
                cjk=seg.get("cjk") or cjk,
                size=eff_sz,
                color=seg.get("color") or base_color,
                bold=bool(bold if seg.get("bold") is None else seg["bold"]),
                italic=bool(seg.get("italic", False)),
                tracking=tracking if seg.get("tracking") is None else seg["tracking"],
            )
            if seg.get("opacity") is not None:
                srgb = run.font.color._xFill.find(qn("a:srgbClr"))
                if srgb is not None:
                    _alpha(srgb, seg["opacity"])
    return tb


# ---------------------------------------------------------------- shapes

def _apply_gradient(shp, gradient, *, opacity=1.0):
    """给形状填充线性渐变（顺时针 OOXML 角度约定：0°=左→右，90°=上→下）：
    gradient={"angle": deg, "stops": [(pos, color[, alpha]), ...]}。
    """
    shp.fill.gradient()
    grad_fill = shp.fill._xPr.find(qn("a:gradFill"))
    if grad_fill is None:
        return
    ang_deg = float(gradient.get("angle", 0.0)) % 360.0
    lin = grad_fill.find(qn("a:lin"))
    if lin is None:
        lin = etree.SubElement(grad_fill, qn("a:lin"))
    lin.set("ang", str(int(round(ang_deg * 60000))))
    lin.set("scaled", "1")
    stops = gradient.get("stops") or []
    if not stops:
        return
    gs_lst = grad_fill.find(qn("a:gsLst"))
    if gs_lst is None:
        return
    for child in list(gs_lst):
        gs_lst.remove(child)
    eff_op = max(0.0, min(1.0, float(opacity if opacity is not None else 1.0)))
    for stop in stops:
        if len(stop) == 2:
            pos, col = stop
            alpha = 1.0
        else:
            pos, col, alpha = stop[0], stop[1], stop[2]
        gs = etree.SubElement(gs_lst, qn("a:gs"))
        gs.set("pos", str(int(round(max(0.0, min(1.0, float(pos))) * 100000))))
        srgb = etree.SubElement(gs, qn("a:srgbClr"))
        srgb.set("val", ooxml_utils.normalize_hex(col, fallback="000000"))
        _alpha(srgb, float(alpha) * eff_op)


def _apply_shadow(shp, shadow, theme):
    """在 _strip_style 生成的 a:effectLst 内追加 a:outerShdw（不重复建 effectLst）。"""
    sp_pr = shp._element.find(qn("p:spPr"))
    if sp_pr is None:
        return
    eff = sp_pr.find(qn("a:effectLst"))
    if eff is None:
        eff = etree.SubElement(sp_pr, qn("a:effectLst"))
    for old in list(eff.findall(qn("a:outerShdw"))):
        eff.remove(old)
    blur_pt = float(shadow.get("blur_pt", 14))
    dist_pt = float(shadow.get("dist_pt", 4))
    dir_deg = float(shadow.get("dir_deg", 90))
    alpha = float(shadow.get("alpha", 0.14))
    col = ooxml_utils.normalize_hex(shadow.get("color") or theme.get("colors", {}).get("shadow", "000000"), fallback="000000")
    shdw = etree.SubElement(eff, qn("a:outerShdw"))
    shdw.set("blurRad", str(int(round(blur_pt * 12700))))
    shdw.set("dist", str(int(round(dist_pt * 12700))))
    shdw.set("dir", str(int(round(dir_deg * 60000))))
    shdw.set("algn", "tl")
    shdw.set("rotWithShape", "0")
    srgb = etree.SubElement(shdw, qn("a:srgbClr"))
    srgb.set("val", col)
    _alpha(srgb, alpha)


def add_rect(
    slide,
    box,
    theme,
    *,
    fill=None,
    line=None,
    width=0.8,
    radius=0,
    name=None,
    opacity=1.0,
    line_dash=None,
    line_opacity=1.0,
    shape=None,
    gradient=None,
    shadow=None,
):
    x, y, w, h = box
    if shape is None:
        shape = MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(shape, pt(x), pt(y), pt(w), pt(h))
    if name:
        shp.name = name
    _strip_style(shp)
    if radius and shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        try:
            shp.adjustments[0] = min(0.5, float(radius) / max(1.0, min(w, h)))
        except Exception:
            pass

    if gradient:
        _apply_gradient(shp, gradient, opacity=opacity)
    elif fill:
        shp.fill.solid()
        shp.fill.fore_color.rgb = rgb(fill)
        if opacity < 0.999:
            srgb = shp.fill._xPr.find(qn("a:solidFill")).find(qn("a:srgbClr"))
            if srgb is not None:
                _alpha(srgb, opacity)
    else:
        shp.fill.background()

    if line:
        shp.line.color.rgb = rgb(line)
        shp.line.width = Pt(width)
        if line_dash:
            shp.line.dash_style = line_dash
        if line_opacity < 0.999:
            srgb = shp.line.color._xFill.find(qn("a:srgbClr"))
            if srgb is not None:
                _alpha(srgb, line_opacity)
    else:
        shp.line.fill.background()

    if shadow:
        _apply_shadow(shp, shadow, theme)
    return shp


def add_line(slide, p1, p2, theme, *, color=None, width=1.0, dash=None, arrow=False, name=None):
    conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, pt(p1[0]), pt(p1[1]), pt(p2[0]), pt(p2[1]))
    if name:
        conn.name = name
    _strip_style(conn)
    conn.line.color.rgb = rgb(color or theme["colors"]["hair"])
    conn.line.width = Pt(width)
    if dash:
        conn.line.dash_style = dash
    if arrow:
        ln = conn.line._get_or_add_ln()
        tail = etree.SubElement(ln, qn("a:tailEnd"))
        tail.set("type", "triangle")
        tail.set("w", "med")
        tail.set("len", "med")
    return conn


def add_picture_cover(slide, path, box, *, name=None, focus=(0.5, 0.5)):
    """等比裁切填满 box。focus=(0,0) 保留左上，(1,1) 保留右下。"""
    x, y, w, h = box
    pic = slide.shapes.add_picture(path, pt(x), pt(y), pt(w), pt(h))
    if name:
        pic.name = name
    try:
        iw, ih = pic.image.size
    except Exception:
        return pic
    if not iw or not ih or not w or not h:
        return pic
    img_ratio = iw / ih
    box_ratio = w / h
    if isinstance(focus, (list, tuple)) and len(focus) == 2:
        raw_fx, raw_fy = focus
    else:
        raw_fx, raw_fy = 0.5, 0.5
    try:
        fx, fy = float(raw_fx), float(raw_fy)
    except (TypeError, ValueError):
        fx, fy = 0.5, 0.5
    if not math.isfinite(fx):
        fx = 0.5
    if not math.isfinite(fy):
        fy = 0.5
    fx = min(1.0, max(0.0, fx))
    fy = min(1.0, max(0.0, fy))
    if img_ratio > box_ratio:
        excess = 1.0 - box_ratio / img_ratio
        pic.crop_left = excess * fx
        pic.crop_right = excess * (1.0 - fx)
    elif img_ratio < box_ratio:
        excess = 1.0 - img_ratio / box_ratio
        pic.crop_top = excess * fy
        pic.crop_bottom = excess * (1.0 - fy)
    return pic


def add_circle(slide, box, theme, *, fill, line=None, width=0.8, name=None, opacity=1.0):
    return add_rect(slide, box, theme, fill=fill, line=line, width=width,
                    shape=MSO_SHAPE.OVAL, name=name, opacity=opacity)


def set_slide_bg(slide, color):
    bg = slide.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = rgb(color)


def set_slide_bg_image(slide, img_path):
    """把本地图片写入原生 OOXML ``<p:bg><p:bgPr><a:blipFill>``，消除前景底图入场闪烁。"""
    _, r_id = slide.part.get_or_add_image_part(img_path)
    csld = slide._element.find(qn("p:cSld"))
    if csld is None:
        return
    old_bg = csld.find(qn("p:bg"))
    if old_bg is not None:
        csld.remove(old_bg)
    bg_el = etree.Element(qn("p:bg"))
    bg_pr = etree.SubElement(bg_el, qn("p:bgPr"))
    blip_fill = etree.SubElement(bg_pr, qn("a:blipFill"))
    blip_fill.set("dpi", "0")
    blip_fill.set("rotWithShape", "1")
    blip = etree.SubElement(blip_fill, qn("a:blip"))
    blip.set(qn("r:embed"), r_id)
    stretch = etree.SubElement(blip_fill, qn("a:stretch"))
    etree.SubElement(stretch, qn("a:fillRect"))
    etree.SubElement(bg_pr, qn("a:effectLst"))
    csld.insert(0, bg_el)


def set_slide_notes(slide, notes_text):
    """向幻灯片演讲者备注页写入纯文本（空值跳过）。"""
    if notes_text is None:
        return
    text = str(notes_text).strip()
    if not text:
        return
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.text = text


def sample_region_luma(img_source, rel_box=(0.04, 0.92, 0.45, 0.07)):
    """采样图片指定相对区域的平均感知亮度（0–255）；失败返回 None。

    ``img_source`` 可为本地路径或 bytes；用于底部脚注/页码按底色深浅自动反色。
    """
    try:
        import io
        from PIL import Image
        if isinstance(img_source, (bytes, bytearray)):
            raw = Image.open(io.BytesIO(img_source))
        else:
            raw = Image.open(img_source)
        with raw as im:
            im_rgb = im.convert("RGB")
            w, h = im_rgb.size
            if w <= 0 or h <= 0:
                return None
            rx, ry, rw, rh = rel_box
            x0 = max(0, min(w - 1, int(round(rx * w))))
            y0 = max(0, min(h - 1, int(round(ry * h))))
            x1 = max(x0 + 1, min(w, int(round((rx + rw) * w))))
            y1 = max(y0 + 1, min(h, int(round((ry + rh) * h))))
            crop = im_rgb.crop((x0, y0, x1, y1)).resize((24, 8), Image.BILINEAR)
            pixels = list(crop.get_flattened_data() if hasattr(crop, "get_flattened_data") else crop.getdata())
            if not pixels:
                return None
            return sum(0.299 * r + 0.587 * g + 0.114 * b for r, g, b in pixels) / len(pixels)
    except Exception:
        return None


def hex_luma(color_hex):
    """计算 6 位十六进制颜色的感知亮度（0–255）。"""
    h = str(color_hex or "000000").lstrip("#")
    if len(h) != 6:
        return 128.0
    try:
        r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
        return 0.299 * r + 0.587 * g + 0.114 * b
    except ValueError:
        return 128.0


def contrast_fg(bg_hex, theme=None, *, light_fallback="FFFFFF", dark_fallback="141414"):
    """按背景感知亮度返回高对比度前景色（6 位 HEX，无 #），兼容深色与浅色主题。"""
    c = (theme or {}).get("colors") or {}
    if hex_luma(bg_hex) < 145.0:
        for key in ("on_block", "on_accent", "text", "bg"):
            cand = str(c.get(key) or "").lstrip("#").upper()
            if len(cand) == 6 and hex_luma(cand) >= 180.0:
                return cand
        return str(light_fallback).lstrip("#").upper()
    for key in ("text", "on_accent", "on_block", "block"):
        cand = str(c.get(key) or "").lstrip("#").upper()
        if len(cand) == 6 and hex_luma(cand) <= 85.0:
            return cand
    return str(dark_fallback).lstrip("#").upper()


def insert_ooxml_ordered(parent, child, tag_seq):
    """按 ECMA-376 ``<xsd:sequence>`` 规定的顺序把 ``child`` 插入 ``parent``。"""
    if child.getparent() is parent:
        parent.remove(child)
    ranks = {qn(t) if ":" in t and not t.startswith("{") else t: idx for idx, t in enumerate(tag_seq)}
    my_rank = ranks.get(child.tag)
    if my_rank is None:
        parent.append(child)
        return child
    for idx, existing in enumerate(parent):
        ex_rank = ranks.get(existing.tag)
        if ex_rank is not None and ex_rank > my_rank:
            parent.insert(idx, child)
            return child
    parent.append(child)
    return child


# ---------------------------------------------------------------- native table

def _is_numeric_cell(text):
    """判断单元格文本是否为数值/百分比/金额（自动右对齐）。"""
    s = str(text or "").strip()
    if not s or s in ("-", "—", "N/A", "n/a"):
        return False
    cleaned = s.replace(",", "").replace(" ", "").replace("\u2009", "")
    # 迭代剥除常见前缀货币/比较/正负符号（如 "≈¥100"、"+$12.5"）
    prefixes = ("+", "-", "¥", "$", "€", "£", "~", "≈", ">", "<", "≥", "≤")
    while cleaned and cleaned[0] in prefixes:
        cleaned = cleaned[1:]
    # 后缀按长度降序，避免 "元" 提前截断 "亿元"/"万元"
    suffixes = (
        "亿元", "万元", "bps", "ms", "pt", "bp",
        "%", "‰", "×", "倍", "亿", "万", "元",
        "x", "M", "B", "K", "k", "m", "b", "s",
    )
    for suf in suffixes:
        if cleaned.endswith(suf) and len(cleaned) > len(suf):
            cleaned = cleaned[:-len(suf)]
            break
    try:
        return math.isfinite(float(cleaned))
    except ValueError:
        return False


def _set_cell_border(cell, side, color_hex=None, width_pt=0.6):
    """给表格单元格设置或清除单边边框（side in L/R/T/B）。"""
    tc_pr = cell._tc.get_or_add_tcPr()
    tag = qn(f"a:ln{side}")
    old = tc_pr.find(tag)
    if old is not None:
        tc_pr.remove(old)
    ln = etree.SubElement(tc_pr, tag)
    if not color_hex:
        ln.set("w", "0")
        etree.SubElement(ln, qn("a:noFill"))
        return
    ln.set("w", str(int(round(max(0.25, float(width_pt)) * 12700))))
    ln.set("cap", "flat")
    ln.set("cmpd", "sng")
    sf = etree.SubElement(ln, qn("a:solidFill"))
    clr = etree.SubElement(sf, qn("a:srgbClr"))
    clr.set("val", ooxml_utils.normalize_hex(color_hex, fallback="DDD7CD"))


def _set_cell_fill(cell, color_hex=None):
    tc_pr = cell._tc.get_or_add_tcPr()
    for tag in ("a:noFill", "a:solidFill", "a:gradFill"):
        old = tc_pr.find(qn(tag))
        if old is not None:
            tc_pr.remove(old)
    if not color_hex:
        etree.SubElement(tc_pr, qn("a:noFill"))
        return
    sf = etree.SubElement(tc_pr, qn("a:solidFill"))
    clr = etree.SubElement(sf, qn("a:srgbClr"))
    clr.set("val", ooxml_utils.normalize_hex(color_hex, fallback="FFFFFF"))


def add_table(
    slide,
    box,
    headers,
    rows,
    theme,
    *,
    name="c_table",
    col_widths=None,
    alignments=None,
    highlight_col=None,
    highlight_row=None,
    font_size=None,
    header_fill=None,
    zebra=True,
    bordered=False,
    scale=1.0,
):
    """创建编辑出版级的 PowerPoint 原生可编辑表格（GraphicFrame），支持 ``a:ea`` 中文字体。"""
    x, y, w, h = box
    n_cols = len(headers) if headers else (max((len(r) for r in rows), default=0))
    if n_cols <= 0:
        raise ValueError("表格列数不能为 0")
    has_header = bool(headers)
    total_rows = len(rows) + (1 if has_header else 0)
    if total_rows <= 0:
        raise ValueError("表格至少需要一行数据或表头")

    gf = slide.shapes.add_table(total_rows, n_cols, pt(x), pt(y), pt(w), pt(h))
    gf.name = name
    tbl = gf.table

    # 剥离 PowerPoint 默认蓝底表格样式，交由主题精确控制
    tbl_pr = tbl._tbl.find(qn("a:tblPr"))
    if tbl_pr is not None:
        tbl_pr.set("firstRow", "1" if has_header else "0")
        tbl_pr.set("bandRow", "0")
        style_id = tbl_pr.find(qn("a:tableStyleId"))
        if style_id is not None:
            tbl_pr.remove(style_id)

    # 列宽分配（容错非数值 col_widths）
    norm_w = None
    if isinstance(col_widths, (list, tuple)) and len(col_widths) == n_cols:
        try:
            vals = [max(0.01, float(v)) for v in col_widths]
            if all(math.isfinite(v) for v in vals):
                total_w = sum(vals)
                norm_w = [v / total_w for v in vals]
        except (TypeError, ValueError):
            norm_w = None
    if norm_w is None:
        norm_w = [1.0 / n_cols] * n_cols
    for c_idx, frac in enumerate(norm_w):
        tbl.columns[c_idx].width = pt(w * frac)

    c = theme["colors"]
    fonts = theme["fonts"]
    latin = fonts.get("latin", "Arial")
    cjk = fonts.get("cjk", "Noto Sans SC")
    head_latin = fonts.get("head_latin") or latin
    head_cjk = fonts.get("head_cjk") or cjk

    raw_hdr_bg = header_fill if header_fill else (c.get("block") or c.get("accent") or "141414")
    if isinstance(raw_hdr_bg, str) and raw_hdr_bg in c:
        raw_hdr_bg = c[raw_hdr_bg]
    hdr_bg = ooxml_utils.normalize_hex(raw_hdr_bg, fallback=ooxml_utils.normalize_hex(c.get("block") or "141414", fallback="141414"))
    hdr_fg = contrast_fg(hdr_bg, theme)
    panel_bg = c.get("panel", "FFFFFF")
    zebra_bg = c.get("panel_hi", panel_bg)
    hl_bg = c.get("panel_hi", panel_bg)
    hair_col = c.get("hair", "DDD7CD")
    accent_col = c.get("accent", "E63B2E")
    text_col = c.get("text", "141414")
    muted_col = c.get("muted", "55524D")

    def _parse_idx(raw):
        if raw is None or isinstance(raw, bool):
            return None
        try:
            return int(raw)
        except (TypeError, ValueError):
            return None

    hl_col_idx = _parse_idx(highlight_col)
    hl_row_idx = _parse_idx(highlight_row)

    # 推断列对齐（数字列默认右对齐，首列默认左对齐）
    col_aligns = []
    for c_idx in range(n_cols):
        if alignments and c_idx < len(alignments) and alignments[c_idx]:
            col_aligns.append(str(alignments[c_idx]).lower())
        else:
            col_vals = [r[c_idx] for r in rows if c_idx < len(r) and str(r[c_idx]).strip()]
            num_hits = sum(1 for v in col_vals if _is_numeric_cell(v))
            if col_vals and num_hits >= max(1, math.ceil(len(col_vals) * 0.6)):
                col_aligns.append("right")
            else:
                col_aligns.append("left")

    row_h_est = (h / max(1, total_rows))
    min_fs = float(theme["type_scale"].get("min", 7.5))
    base_fs = float(font_size if font_size is not None else theme["type_scale"].get("body", 12.0) * scale)
    if row_h_est < base_fs * 2.1:
        base_fs = max(min_fs, round(row_h_est / 2.2, 1))

    pad_x = max(5.0, round(8.0 * scale, 1))
    pad_y = max(3.0, round(4.5 * scale, 1))

    all_grid = ([headers] if has_header else []) + list(rows)
    col_inner_ws = [max(24.0, w * frac - 2.0 * pad_x) for frac in norm_w]

    def _row_est_heights(fs_pt: float) -> list[float]:
        out_hs = []
        for r_vals in all_grid:
            max_lines = 1
            for c_idx in range(n_cols):
                cell_txt = "" if c_idx >= len(r_vals) or r_vals[c_idx] is None else str(r_vals[c_idx])
                parts = (cell_txt or " ").split("\n")
                ln_cnt = sum(max(1, math.ceil(text_units(p_str, fs_pt) / col_inner_ws[c_idx])) for p_str in parts)
                if ln_cnt > max_lines:
                    max_lines = ln_cnt
            out_hs.append(max_lines * fs_pt * 1.32 + 2.0 * pad_y)
        return out_hs

    # 基于真实列宽估算中文折行总高度，防止长单元格在 PowerPoint 中撑高溢出底部结论带
    if font_size is None:
        while base_fs > min_fs:
            if sum(_row_est_heights(base_fs)) <= h * 1.02:
                break
            base_fs = round(max(min_fs, base_fs - 0.5), 1)
    hdr_fs = round(min(base_fs * 1.04, theme["type_scale"].get("h", 14.0) * scale), 1)

    # 按各行估算折行高度加权分配行高，避免 1 行窄行和 4 行高行均分导致底部溢出
    est_rows = _row_est_heights(base_fs)
    if has_header and len(rows) > 0:
        hdr_est = max(24.0 * scale, est_rows[0])
        hdr_h = min(max(hdr_est, h * 0.14), h * 0.30)
        rem_h = max(12.0, h - hdr_h)
        body_ests = est_rows[1:]
        sum_b = sum(body_ests) or float(len(body_ests))
        tbl.rows[0].height = pt(hdr_h)
        for r_i, b_est in enumerate(body_ests):
            tbl.rows[r_i + 1].height = pt(rem_h * (b_est / sum_b))
    else:
        sum_all = sum(est_rows) or float(total_rows)
        for r_i, r_est in enumerate(est_rows):
            tbl.rows[r_i].height = pt(h * (r_est / sum_all))

    def _fill_cell(cell, text_val, *, bg_hex, fg_hex, size_pt, bold, align_key, is_head, top_b=None, bot_b=None, bot_w=0.6):
        # 严格遵守 OOXML <a:tcPr> 子元素顺序：lnL → lnR → lnT → lnB → fill，
        # 否则 PowerPoint 会忽略乱序边框并退回默认深色网格线。
        tc_pr = cell._tc.get_or_add_tcPr()
        for old_tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB", "a:noFill", "a:solidFill", "a:gradFill"):
            old_el = tc_pr.find(qn(old_tag))
            if old_el is not None:
                tc_pr.remove(old_el)
        _set_cell_border(cell, "L", hair_col if bordered else None, 0.5)
        _set_cell_border(cell, "R", hair_col if bordered else None, 0.5)
        _set_cell_border(cell, "T", top_b, 1.2 if is_head else 0.5)
        _set_cell_border(cell, "B", bot_b, bot_w)
        _set_cell_fill(cell, bg_hex)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = pt(pad_x)
        cell.margin_right = pt(pad_x)
        cell.margin_top = pt(pad_y)
        cell.margin_bottom = pt(pad_y)

        tf = cell.text_frame
        tf.word_wrap = True
        tf.clear()
        txt = "" if text_val is None else str(text_val)
        lines = txt.split("\n")
        for li, line in enumerate(lines):
            p = tf.paragraphs[0] if li == 0 else tf.add_paragraph()
            p.alignment = ALIGN.get(align_key, PP_ALIGN.LEFT)
            p.space_before = Pt(0)
            p.space_after = Pt(0)
            p.line_spacing = 1.15
            ppr = p._p.get_or_add_pPr()
            ppr.set("eaLnBrk", "1")
            ppr.set("hangingPunct", "1")
            run = p.add_run()
            run.text = line
            set_run_font(
                run,
                latin=head_latin if is_head else latin,
                cjk=head_cjk if is_head else cjk,
                size=size_pt,
                color=fg_hex,
                bold=bold,
            )

    if has_header:
        for c_idx in range(n_cols):
            cell = tbl.cell(0, c_idx)
            is_hl_c = (hl_col_idx is not None and hl_col_idx == c_idx)
            bg = accent_col if is_hl_c else hdr_bg
            fg = contrast_fg(bg, theme) if is_hl_c else hdr_fg
            _fill_cell(
                cell,
                headers[c_idx] if c_idx < len(headers) else "",
                bg_hex=bg,
                fg_hex=fg,
                size_pt=hdr_fs,
                bold=True,
                align_key=col_aligns[c_idx],
                is_head=True,
                top_b=bg,
                bot_b=accent_col if is_hl_c else hdr_bg,
                bot_w=1.4,
            )

    for r_idx, row in enumerate(rows):
        tbl_r = r_idx + (1 if has_header else 0)
        is_last = (r_idx == len(rows) - 1)
        is_hl_r = (hl_row_idx is not None and hl_row_idx == r_idx)
        for c_idx in range(n_cols):
            cell = tbl.cell(tbl_r, c_idx)
            is_hl_c = (hl_col_idx is not None and hl_col_idx == c_idx)
            if is_hl_r or is_hl_c:
                bg = hl_bg
            elif zebra and (r_idx % 2 == 1):
                bg = zebra_bg
            else:
                bg = panel_bg
            val = row[c_idx] if c_idx < len(row) else ""
            is_first_col = (c_idx == 0)
            fg = accent_col if is_hl_c else (text_col if (is_first_col or is_hl_r) else muted_col)
            _fill_cell(
                cell,
                val,
                bg_hex=bg,
                fg_hex=fg,
                size_pt=base_fs,
                bold=(is_first_col or is_hl_r or is_hl_c),
                align_key=col_aligns[c_idx],
                is_head=False,
                top_b=None,
                bot_b=c.get("text", hair_col) if is_last else hair_col,
                bot_w=1.1 if is_last else 0.55,
            )
    return gf
