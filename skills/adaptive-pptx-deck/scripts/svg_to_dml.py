"""受控 SVG → PowerPoint 原生 DrawingML（OOXML）纯 Python 编译器。

零 CairoSVG / GTK 依赖，直接把合法 SVG（见 ``references/svg-contract.md``）编译为
PowerPoint 原生可编辑矢量对象：
- ``<rect>``（含圆角）/ ``<circle>`` / ``<ellipse>`` → 原生 ``p:sp``（``prstGeom``）；
- ``<line>`` → 原生连接线 ``p:cxnSp``（支持虚线与 ``marker-end``/``marker-start`` 箭头）；
- ``<polyline>`` / ``<polygon>`` / ``<path>``（支持 M/L/H/V/C/S/Q/T/A/Z 全指令）→
  原生 ``<p:sp><a:custGeom>`` 矢量路径；
- ``<text>`` / ``<tspan>`` → 原生文本框（经 ``deckkit.set_run_font`` 强制写入 ``<a:ea>`` 中文字体）；
- ``<image>`` → 原生图片（支持 ``<clipPath>`` 圆形/圆角裁切）；
- ``<use href="#icon:...">`` → 直接调用 ``icon_kit.add_icon`` 生成单形状原生矢量图标；
- ``<g transform="..." data-unit="...">`` → 自动完成 2D 仿射矩阵折叠并**扁平化**为顶层
  ``p:sp``（杜绝 ``p:grpSp`` 破坏 Morph），同时保留逻辑分组 ``unit`` 到 ``deck_shapes.json``。
"""
from __future__ import annotations

import math
import os
import re
from typing import Any
from xml.etree import ElementTree as ET

from lxml import etree
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.util import Pt

import deckkit

SVG_NS = "http://www.w3.org/2000/svg"
XLINK_NS = "http://www.w3.org/1999/xlink"

NAMED_COLORS: dict[str, str] = {
    "white": "FFFFFF",
    "black": "000000",
    "red": "E53935",
    "green": "2E7D32",
    "blue": "1E88E5",
    "gray": "808080",
    "grey": "808080",
    "lightgray": "D3D3D3",
    "lightgrey": "D3D3D3",
    "darkgray": "555555",
    "darkgrey": "555555",
    "silver": "C0C0C0",
    "orange": "FB8C00",
    "yellow": "FDD835",
    "gold": "D99A2B",
    "navy": "1B2A4A",
    "teal": "00897B",
    "cyan": "00ACC1",
    "purple": "8E24AA",
    "indigo": "3949AB",
    "coral": "FF7043",
    "crimson": "DC143C",
    "pink": "EC407A",
    "brown": "6D4C41",
    "ivory": "FFFFF0",
    "beige": "F5F5DC",
}

VALID_ROLE_NAME_RE = re.compile(r"^(a|k|t|s|r|n|b|c|q|l|d|p|f)_[a-zA-Z0-9_]+$")

_TOKEN_RE = re.compile(r"\{\{\s*([a-zA-Z0-9_]+)\s*\}\}")
_CSS_VAR_RE = re.compile(r"var\(\s*--([a-zA-Z0-9_-]+)\s*\)")

# 2D 仿射矩阵 (a, b, c, d, e, f): x' = a*x + c*y + e, y' = b*x + d*y + f
IDENTITY = (1.0, 0.0, 0.0, 1.0, 0.0, 0.0)


# ---------------------------------------------------------------- 主题令牌与基础解析

def expand_theme_tokens(svg_text: str, theme: dict[str, Any] | None) -> str:
    """用 ``theme.json`` 展开 SVG 里的 ``{{token}}`` 与 ``var(--token)``。"""
    if not theme or not svg_text:
        return svg_text
    colors = theme.get("colors") or {}
    fonts = theme.get("fonts") or {}
    mapping: dict[str, str] = {}
    for k, v in colors.items():
        if isinstance(v, str) and v.strip():
            hx = v.strip().lstrip("#").upper()
            if re.fullmatch(r"[0-9A-F]{6}", hx):
                mapping[k] = "#" + hx
    for fk, key in (
        ("font_latin", "latin"),
        ("font_cjk", "cjk"),
        ("font_head_latin", "head_latin"),
        ("font_head_cjk", "head_cjk"),
    ):
        val = fonts.get(key) or fonts.get("latin" if "latin" in fk else "cjk")
        if val:
            mapping[fk] = str(val)

    def _sub_brace(m: re.Match) -> str:
        k = m.group(1)
        return mapping.get(k, m.group(0))

    def _sub_var(m: re.Match) -> str:
        k = m.group(1).replace("-", "_")
        return mapping.get(k, m.group(0))

    out = _TOKEN_RE.sub(_sub_brace, svg_text)
    out = _CSS_VAR_RE.sub(_sub_var, out)
    return out


def strip_ns(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def parse_length(val: Any, default: float = 0.0, ref: float = 100.0, em_base: float = 12.0) -> float:
    if val is None:
        return default
    s = str(val).strip()
    if not s:
        return default
    if s.endswith("%"):
        try:
            return float(s[:-1]) / 100.0 * ref
        except ValueError:
            return default
    m = re.match(r"^([+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)(px|pt|em|rem|in|cm|mm)?$", s)
    if not m:
        return default
    num = float(m.group(1))
    unit = m.group(2) or "px"
    if unit == "pt":
        return num
    if unit == "in":
        return num * 72.0
    if unit == "cm":
        return num * 72.0 / 2.54
    if unit == "mm":
        return num * 72.0 / 25.4
    if unit == "em":
        return num * float(em_base)
    if unit == "rem":
        return num * 12.0
    return num


def parse_style(style_str: str | None) -> dict[str, str]:
    out: dict[str, str] = {}
    if not style_str:
        return out
    for part in str(style_str).split(";"):
        if ":" not in part:
            continue
        k, v = part.split(":", 1)
        k, v = k.strip().lower(), v.strip()
        if k and v:
            out[k] = v
    return out


def parse_color(val: str | None) -> tuple[str | None, float, str | None]:
    """解析 SVG 颜色，返回 ``(hex6_or_none, alpha, url_ref_id_or_none)``。"""
    if val is None:
        return None, 1.0, None
    s = str(val).strip()
    if not s or s.lower() in ("none", "transparent"):
        return None, 0.0, None
    m_url = re.match(r"^url\(\s*#([^)\s]+)\s*\)$", s, re.I)
    if m_url:
        return None, 1.0, m_url.group(1)
    if s.startswith("#"):
        hx = s[1:].strip()
        if len(hx) == 3 and re.fullmatch(r"[0-9a-fA-F]{3}", hx):
            return "".join(ch * 2 for ch in hx).upper(), 1.0, None
        if len(hx) == 6 and re.fullmatch(r"[0-9a-fA-F]{6}", hx):
            return hx.upper(), 1.0, None
        if len(hx) == 8 and re.fullmatch(r"[0-9a-fA-F]{8}", hx):
            return hx[:6].upper(), int(hx[6:8], 16) / 255.0, None
    m_rgb = re.match(
        r"^rgba?\(\s*([0-9.]+%?)\s*,\s*([0-9.]+%?)\s*,\s*([0-9.]+%?)(?:\s*,\s*([0-9.]+))?\s*\)$",
        s,
        re.I,
    )
    if m_rgb:
        comps = []
        for idx in (1, 2, 3):
            tok = m_rgb.group(idx)
            v = float(tok[:-1]) * 2.55 if tok.endswith("%") else float(tok)
            comps.append(max(0, min(255, int(round(v)))))
        alpha = float(m_rgb.group(4)) if m_rgb.group(4) is not None else 1.0
        return f"{comps[0]:02X}{comps[1]:02X}{comps[2]:02X}", max(0.0, min(1.0, alpha)), None
    low = s.lower()
    if low in NAMED_COLORS:
        return NAMED_COLORS[low], 1.0, None
    return None, 1.0, None


# ---------------------------------------------------------------- 2D 仿射矩阵

def mat_mul(m1: tuple[float, ...], m2: tuple[float, ...]) -> tuple[float, ...]:
    a1, b1, c1, d1, e1, f1 = m1
    a2, b2, c2, d2, e2, f2 = m2
    return (
        a1 * a2 + c1 * b2,
        b1 * a2 + d1 * b2,
        a1 * c2 + c1 * d2,
        b1 * c2 + d1 * d2,
        a1 * e2 + c1 * f2 + e1,
        b1 * e2 + d1 * f2 + f1,
    )


def apply_mat(m: tuple[float, ...], x: float, y: float) -> tuple[float, float]:
    a, b, c, d, e, f = m
    return a * x + c * y + e, b * x + d * y + f


def mat_scale_factor(m: tuple[float, ...]) -> float:
    a, b, c, d, _, _ = m
    sx = math.hypot(a, b)
    sy = math.hypot(c, d)
    return max(1e-4, (sx + sy) * 0.5)


def mat_is_axis_aligned(m: tuple[float, ...], tol: float = 1e-4) -> bool:
    a, b, c, d, _, _ = m
    return abs(b) <= tol and abs(c) <= tol and a > 0 and d > 0


def parse_transform(attr: str | None) -> tuple[float, ...]:
    if not attr:
        return IDENTITY
    mat = IDENTITY
    for m in re.finditer(r"([a-zA-Z]+)\s*\(([^)]*)\)", str(attr)):
        fn = m.group(1).strip().lower()
        nums = [float(x) for x in re.findall(r"[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?", m.group(2))]
        if fn == "translate" and nums:
            tx = nums[0]
            ty = nums[1] if len(nums) > 1 else 0.0
            mat = mat_mul(mat, (1.0, 0.0, 0.0, 1.0, tx, ty))
        elif fn == "scale" and nums:
            sx = nums[0]
            sy = nums[1] if len(nums) > 1 else sx
            mat = mat_mul(mat, (sx, 0.0, 0.0, sy, 0.0, 0.0))
        elif fn == "rotate" and nums:
            rad = math.radians(nums[0])
            co, si = math.cos(rad), math.sin(rad)
            if len(nums) >= 3:
                cx, cy = nums[1], nums[2]
                mat = mat_mul(mat, (1.0, 0.0, 0.0, 1.0, cx, cy))
                mat = mat_mul(mat, (co, si, -si, co, 0.0, 0.0))
                mat = mat_mul(mat, (1.0, 0.0, 0.0, 1.0, -cx, -cy))
            else:
                mat = mat_mul(mat, (co, si, -si, co, 0.0, 0.0))
        elif fn == "skewx" and nums:
            mat = mat_mul(mat, (1.0, 0.0, math.tan(math.radians(nums[0])), 1.0, 0.0, 0.0))
        elif fn == "skewy" and nums:
            mat = mat_mul(mat, (1.0, math.tan(math.radians(nums[0])), 0.0, 1.0, 0.0, 0.0))
        elif fn == "matrix" and len(nums) >= 6:
            mat = mat_mul(mat, tuple(nums[:6]))
    return mat


# ---------------------------------------------------------------- SVG 路径解析器（全指令）

_NUM_RE = re.compile(r"[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?")
_CMD_RE = re.compile(r"[MmLlHhVvCcSsQqTtAaZz]")


def _arc_to_cubics(
    x1: float,
    y1: float,
    rx: float,
    ry: float,
    phi_deg: float,
    large_arc: int,
    sweep: int,
    x2: float,
    y2: float,
) -> list[tuple[tuple[float, float], tuple[float, float], tuple[float, float]]]:
    """W3C SVG F.6.5/F.6.6 椭圆弧 → 精确三次贝塞尔段列表。"""
    if abs(x1 - x2) < 1e-9 and abs(y1 - y2) < 1e-9:
        return []
    rx, ry = abs(rx), abs(ry)
    if rx < 1e-9 or ry < 1e-9:
        return [((x1, y1), (x2, y2), (x2, y2))]

    phi = math.radians(phi_deg % 360.0)
    cos_p, sin_p = math.cos(phi), math.sin(phi)

    dx2 = (x1 - x2) / 2.0
    dy2 = (y1 - y2) / 2.0
    x1p = cos_p * dx2 + sin_p * dy2
    y1p = -sin_p * dx2 + cos_p * dy2

    lam = (x1p * x1p) / (rx * rx) + (y1p * y1p) / (ry * ry)
    if lam > 1.0:
        s = math.sqrt(lam)
        rx *= s
        ry *= s

    rx2, ry2 = rx * rx, ry * ry
    x1p2, y1p2 = x1p * x1p, y1p * y1p
    num = max(0.0, rx2 * ry2 - rx2 * y1p2 - ry2 * x1p2)
    den = rx2 * y1p2 + ry2 * x1p2
    factor = math.sqrt(num / den) if den > 1e-12 else 0.0
    if large_arc == sweep:
        factor = -factor

    cxp = factor * (rx * y1p / ry)
    cyp = factor * (-ry * x1p / rx)
    cx = cos_p * cxp - sin_p * cyp + (x1 + x2) / 2.0
    cy = sin_p * cxp + cos_p * cyp + (y1 + y2) / 2.0

    def _vec_angle(ux: float, uy: float, vx: float, vy: float) -> float:
        dot = ux * vx + uy * vy
        mag = math.hypot(ux, uy) * math.hypot(vx, vy)
        cos_v = max(-1.0, min(1.0, dot / max(1e-12, mag)))
        ang = math.acos(cos_v)
        return -ang if (ux * vy - uy * vx) < 0 else ang

    vx1, vy1 = (x1p - cxp) / rx, (y1p - cyp) / ry
    vx2, vy2 = (-x1p - cxp) / rx, (-y1p - cyp) / ry
    theta1 = _vec_angle(1.0, 0.0, vx1, vy1)
    dtheta = _vec_angle(vx1, vy1, vx2, vy2)
    if sweep == 0 and dtheta > 0:
        dtheta -= 2.0 * math.pi
    elif sweep == 1 and dtheta < 0:
        dtheta += 2.0 * math.pi

    n_segs = max(1, int(math.ceil(abs(dtheta) / (math.pi / 2.0))))
    step = dtheta / n_segs
    t = (4.0 / 3.0) * math.tan(step / 4.0)

    def _pt(ang: float) -> tuple[float, float]:
        ex, ey = rx * math.cos(ang), ry * math.sin(ang)
        return cos_p * ex - sin_p * ey + cx, sin_p * ex + cos_p * ey + cy

    def _deriv(ang: float) -> tuple[float, float]:
        dx, dy = -rx * math.sin(ang), ry * math.cos(ang)
        return cos_p * dx - sin_p * dy, sin_p * dx + cos_p * dy

    cubics = []
    for k in range(n_segs):
        a0 = theta1 + k * step
        a1 = a0 + step
        p0 = _pt(a0)
        p3 = _pt(a1)
        d0 = _deriv(a0)
        d1 = _deriv(a1)
        p1 = (p0[0] + t * d0[0], p0[1] + t * d0[1])
        p2 = (p3[0] - t * d1[0], p3[1] - t * d1[1])
        cubics.append((p1, p2, p3))
    return cubics


def parse_svg_path(d: str) -> list[list[tuple]]:
    """把 SVG ``d`` 字符串解析为归一化子路径列表（仅含 ``M / L / C / Z``）。

    语法非法时抛 ``ValueError``，供 ``svg_lint.py`` 与编译器共用。
    """
    if not isinstance(d, str) or not d.strip():
        raise ValueError("空路径 d")

    s = d.strip()
    pos = 0
    n = len(s)

    def _skip_sep() -> None:
        nonlocal pos
        while pos < n and s[pos] in " \t\r\n,":
            pos += 1

    def _read_num() -> float:
        nonlocal pos
        _skip_sep()
        m = _NUM_RE.match(s, pos)
        if not m:
            raise ValueError(f"路径第 {pos} 字符处缺少数字：{s[max(0, pos - 8):pos + 16]!r}")
        pos = m.end()
        return float(m.group(0))

    def _read_flag() -> int:
        nonlocal pos
        _skip_sep()
        if pos >= n or s[pos] not in ("0", "1"):
            raise ValueError(f"弧指令第 {pos} 字符处缺少 0/1 标志位")
        val = int(s[pos])
        pos += 1
        return val

    def _has_number() -> bool:
        _skip_sep()
        return pos < n and bool(_NUM_RE.match(s, pos))

    subpaths: list[list[tuple]] = []
    cur_sub: list[tuple] = []
    cx = cy = 0.0
    sx = sy = 0.0
    last_ctrl_c: tuple[float, float] | None = None
    last_ctrl_q: tuple[float, float] | None = None
    cmd = ""

    while True:
        _skip_sep()
        if pos >= n:
            break
        if _CMD_RE.match(s, pos):
            cmd = s[pos]
            pos += 1
        elif not cmd:
            raise ValueError(f"路径必须以指令字母开头：{s[:20]!r}")

        if cmd in ("M", "m"):
            rel = cmd == "m"
            x, y = _read_num(), _read_num()
            if rel:
                x += cx
                y += cy
            if cur_sub:
                subpaths.append(cur_sub)
            cur_sub = [("M", (x, y))]
            cx, cy = x, y
            sx, sy = x, y
            last_ctrl_c = last_ctrl_q = None
            # M 后的隐式坐标对按 L/l 处理
            cmd = "l" if rel else "L"
            while _has_number():
                x, y = _read_num(), _read_num()
                if rel:
                    x += cx
                    y += cy
                cur_sub.append(("L", (x, y)))
                cx, cy = x, y

        elif cmd in ("L", "l"):
            rel = cmd == "l"
            if not cur_sub:
                cur_sub = [("M", (cx, cy))]
            x, y = _read_num(), _read_num()
            if rel:
                x += cx
                y += cy
            cur_sub.append(("L", (x, y)))
            cx, cy = x, y
            last_ctrl_c = last_ctrl_q = None

        elif cmd in ("H", "h"):
            rel = cmd == "h"
            if not cur_sub:
                cur_sub = [("M", (cx, cy))]
            x = _read_num()
            if rel:
                x += cx
            cur_sub.append(("L", (x, cy)))
            cx = x
            last_ctrl_c = last_ctrl_q = None

        elif cmd in ("V", "v"):
            rel = cmd == "v"
            if not cur_sub:
                cur_sub = [("M", (cx, cy))]
            y = _read_num()
            if rel:
                y += cy
            cur_sub.append(("L", (cx, y)))
            cy = y
            last_ctrl_c = last_ctrl_q = None

        elif cmd in ("C", "c"):
            rel = cmd == "c"
            if not cur_sub:
                cur_sub = [("M", (cx, cy))]
            x1, y1 = _read_num(), _read_num()
            x2, y2 = _read_num(), _read_num()
            x, y = _read_num(), _read_num()
            if rel:
                x1 += cx
                y1 += cy
                x2 += cx
                y2 += cy
                x += cx
                y += cy
            cur_sub.append(("C", (x1, y1), (x2, y2), (x, y)))
            last_ctrl_c = (x2, y2)
            last_ctrl_q = None
            cx, cy = x, y

        elif cmd in ("S", "s"):
            rel = cmd == "s"
            if not cur_sub:
                cur_sub = [("M", (cx, cy))]
            if last_ctrl_c is not None:
                x1, y1 = 2 * cx - last_ctrl_c[0], 2 * cy - last_ctrl_c[1]
            else:
                x1, y1 = cx, cy
            x2, y2 = _read_num(), _read_num()
            x, y = _read_num(), _read_num()
            if rel:
                x2 += cx
                y2 += cy
                x += cx
                y += cy
            cur_sub.append(("C", (x1, y1), (x2, y2), (x, y)))
            last_ctrl_c = (x2, y2)
            last_ctrl_q = None
            cx, cy = x, y

        elif cmd in ("Q", "q"):
            rel = cmd == "q"
            if not cur_sub:
                cur_sub = [("M", (cx, cy))]
            qx, qy = _read_num(), _read_num()
            x, y = _read_num(), _read_num()
            if rel:
                qx += cx
                qy += cy
                x += cx
                y += cy
            c1 = (cx + 2.0 / 3.0 * (qx - cx), cy + 2.0 / 3.0 * (qy - cy))
            c2 = (x + 2.0 / 3.0 * (qx - x), y + 2.0 / 3.0 * (qy - y))
            cur_sub.append(("C", c1, c2, (x, y)))
            last_ctrl_q = (qx, qy)
            last_ctrl_c = None
            cx, cy = x, y

        elif cmd in ("T", "t"):
            rel = cmd == "t"
            if not cur_sub:
                cur_sub = [("M", (cx, cy))]
            if last_ctrl_q is not None:
                qx, qy = 2 * cx - last_ctrl_q[0], 2 * cy - last_ctrl_q[1]
            else:
                qx, qy = cx, cy
            x, y = _read_num(), _read_num()
            if rel:
                x += cx
                y += cy
            c1 = (cx + 2.0 / 3.0 * (qx - cx), cy + 2.0 / 3.0 * (qy - cy))
            c2 = (x + 2.0 / 3.0 * (qx - x), y + 2.0 / 3.0 * (qy - y))
            cur_sub.append(("C", c1, c2, (x, y)))
            last_ctrl_q = (qx, qy)
            last_ctrl_c = None
            cx, cy = x, y

        elif cmd in ("A", "a"):
            rel = cmd == "a"
            if not cur_sub:
                cur_sub = [("M", (cx, cy))]
            rx = _read_num()
            ry = _read_num()
            rot = _read_num()
            la = _read_flag()
            sw = _read_flag()
            x, y = _read_num(), _read_num()
            if rel:
                x += cx
                y += cy
            for c1, c2, p3 in _arc_to_cubics(cx, cy, rx, ry, rot, la, sw, x, y):
                cur_sub.append(("C", c1, c2, p3))
            cx, cy = x, y
            last_ctrl_c = last_ctrl_q = None

        elif cmd in ("Z", "z"):
            if cur_sub:
                cur_sub.append(("Z",))
                subpaths.append(cur_sub)
                cur_sub = []
            cx, cy = sx, sy
            last_ctrl_c = last_ctrl_q = None
            cmd = ""

        else:
            raise ValueError(f"不支持的路径指令：{cmd!r}")

    if cur_sub:
        subpaths.append(cur_sub)
    if not subpaths:
        raise ValueError("路径解析结果为空")
    return subpaths


# ---------------------------------------------------------------- 原生 <a:custGeom> 构造器

def _apply_alpha(clr_el, opacity: float) -> None:
    if opacity is None or opacity >= 0.999:
        return
    al = etree.SubElement(clr_el, qn("a:alpha"))
    al.set("val", str(int(round(max(0.0, min(1.0, opacity)) * 100000))))


def _build_fill_el(fill_hex: str | None, fill_opacity: float, gradient: dict[str, Any] | None):
    if gradient and gradient.get("stops"):
        gf = etree.Element(qn("a:gradFill"))
        gf.set("flip", "none")
        gf.set("rotWithShape", "1")
        gs_lst = etree.SubElement(gf, qn("a:gsLst"))
        for stop in gradient["stops"]:
            pos, col, alpha = (stop[0], stop[1], stop[2]) if len(stop) >= 3 else (stop[0], stop[1], 1.0)
            gs = etree.SubElement(gs_lst, qn("a:gs"))
            gs.set("pos", str(int(round(max(0.0, min(1.0, float(pos))) * 100000))))
            srgb = etree.SubElement(gs, qn("a:srgbClr"))
            srgb.set("val", str(col).lstrip("#").upper())
            _apply_alpha(srgb, float(alpha) * fill_opacity)
        lin = etree.SubElement(gf, qn("a:lin"))
        ang = float(gradient.get("angle", 0.0)) % 360.0
        lin.set("ang", str(int(round(ang * 60000))))
        lin.set("scaled", "1")
        return gf
    if fill_hex:
        sf = etree.Element(qn("a:solidFill"))
        srgb = etree.SubElement(sf, qn("a:srgbClr"))
        srgb.set("val", fill_hex.lstrip("#").upper())
        _apply_alpha(srgb, fill_opacity)
        return sf
    return etree.Element(qn("a:noFill"))


def _build_ln_el(
    stroke_hex: str | None,
    stroke_width: float,
    stroke_opacity: float,
    *,
    dash: str | None = None,
    line_cap: str | None = None,
    line_join: str | None = None,
    head_arrow: bool = False,
    tail_arrow: bool = False,
):
    ln = etree.Element(qn("a:ln"))
    if not stroke_hex or stroke_width <= 0:
        etree.SubElement(ln, qn("a:noFill"))
        return ln
    ln.set("w", str(int(round(max(0.25, stroke_width) * 12700))))
    if line_cap in ("rnd", "sq", "flat"):
        ln.set("cap", line_cap)
    sf = etree.SubElement(ln, qn("a:solidFill"))
    srgb = etree.SubElement(sf, qn("a:srgbClr"))
    srgb.set("val", stroke_hex.lstrip("#").upper())
    _apply_alpha(srgb, stroke_opacity)
    if dash:
        prst = etree.SubElement(ln, qn("a:prstDash"))
        prst.set("val", dash)
    if line_join == "round":
        etree.SubElement(ln, qn("a:round"))
    elif line_join == "bevel":
        etree.SubElement(ln, qn("a:bevel"))
    if head_arrow:
        he = etree.SubElement(ln, qn("a:headEnd"))
        he.set("type", "triangle")
        he.set("w", "med")
        he.set("len", "med")
    if tail_arrow:
        te = etree.SubElement(ln, qn("a:tailEnd"))
        te.set("type", "triangle")
        te.set("w", "med")
        te.set("len", "med")
    return ln


def _dash_from_svg(dasharray: str | None) -> tuple[str | None, Any]:
    """把 SVG ``stroke-dasharray`` 转为 (OOXML prstDash 值, python-pptx dash_style)。"""
    if not dasharray or str(dasharray).strip().lower() in ("none", "0"):
        return None, None
    nums = [float(x) for x in re.findall(r"\d+\.?\d*", str(dasharray))]
    if not nums:
        return None, None
    if nums[0] <= 2.5:
        return "sysDot", MSO_LINE_DASH_STYLE.ROUND_DOT
    return "dash", MSO_LINE_DASH_STYLE.DASH


def add_custom_paths_shape(
    slide,
    box: tuple[float, float, float, float],
    paths_or_subpaths: list[Any],
    *,
    viewbox: tuple[float, float, float, float] | None = None,
    name: str = "d_art",
    fill: str | None = None,
    fill_opacity: float = 1.0,
    gradient: dict[str, Any] | None = None,
    stroke: str | None = None,
    stroke_width: float = 1.2,
    stroke_opacity: float = 1.0,
    dash: str | None = None,
    line_cap: str | None = None,
    line_join: str | None = None,
    head_arrow: bool = False,
    tail_arrow: bool = False,
    shadow: dict[str, Any] | None = None,
    theme: dict[str, Any] | None = None,
):
    """把一条或多条 SVG 路径编译为单个原生 ``<p:sp><a:custGeom>``。

    若提供 ``viewbox=(vx, vy, vw, vh)``，路径坐标从 ``viewbox`` 等比映射到 ``box``；
    否则假设子路径已经是幻灯片 pt 绝对坐标，自动按 ``box=(x, y, w, h)`` 归一化。
    """
    all_subpaths: list[list[tuple]] = []
    for item in paths_or_subpaths:
        if isinstance(item, str):
            all_subpaths.extend(parse_svg_path(item))
        elif isinstance(item, list):
            all_subpaths.append(item)
    if not all_subpaths:
        return None

    x, y, w, h = box
    w = max(0.5, float(w))
    h = max(0.5, float(h))

    if viewbox is not None:
        ox, oy, sw, sh = viewbox
        sw = max(1e-4, float(sw))
        sh = max(1e-4, float(sh))
    else:
        ox, oy, sw, sh = x, y, w, h

    # 使用整数缩放网格（精度 1000）避免整数取整锯齿
    SCALE = 1000.0
    gw = max(1, int(round(sw * SCALE)))
    gh = max(1, int(round(sh * SCALE)))

    def _to_grid(pt_xy: tuple[float, float]) -> tuple[str, str]:
        gx = int(round((pt_xy[0] - ox) * SCALE))
        gy = int(round((pt_xy[1] - oy) * SCALE))
        return str(gx), str(gy)

    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, deckkit.pt(x), deckkit.pt(y), deckkit.pt(w), deckkit.pt(h))
    shp.name = name
    deckkit._strip_style(shp)

    sp_pr = shp._element.find(qn("p:spPr"))
    xfrm = sp_pr.find(qn("a:xfrm"))
    for child in list(sp_pr):
        if child is not xfrm:
            sp_pr.remove(child)

    cust = etree.Element(qn("a:custGeom"))
    etree.SubElement(cust, qn("a:avLst"))
    etree.SubElement(cust, qn("a:gdLst"))
    etree.SubElement(cust, qn("a:ahLst"))
    etree.SubElement(cust, qn("a:cxnLst"))
    rect_el = etree.SubElement(cust, qn("a:rect"))
    rect_el.set("l", "l")
    rect_el.set("t", "t")
    rect_el.set("r", "r")
    rect_el.set("b", "b")
    path_lst = etree.SubElement(cust, qn("a:pathLst"))

    has_fill = bool(fill or (gradient and gradient.get("stops")))
    has_stroke = bool(stroke and stroke_width > 0)

    def _emit_ops(p_el, sub_ops) -> None:
        for op in sub_ops:
            kind = op[0]
            if kind == "M":
                mv = etree.SubElement(p_el, qn("a:moveTo"))
                pt_el = etree.SubElement(mv, qn("a:pt"))
                pt_el.set("x", _to_grid(op[1])[0])
                pt_el.set("y", _to_grid(op[1])[1])
            elif kind == "L":
                ln_to = etree.SubElement(p_el, qn("a:lnTo"))
                pt_el = etree.SubElement(ln_to, qn("a:pt"))
                pt_el.set("x", _to_grid(op[1])[0])
                pt_el.set("y", _to_grid(op[1])[1])
            elif kind == "C":
                cb = etree.SubElement(p_el, qn("a:cubicBezTo"))
                for cp in op[1:4]:
                    pt_el = etree.SubElement(cb, qn("a:pt"))
                    pt_el.set("x", _to_grid(cp)[0])
                    pt_el.set("y", _to_grid(cp)[1])
            elif kind == "Z":
                etree.SubElement(p_el, qn("a:close"))

    # 复合填充路径（如环形/镂空）：把所有闭合子路径写入同一个 <a:path> 以触发 DrawingML 绕数镂空
    if has_fill and len(all_subpaths) > 1:
        closed_subs = [sub for sub in all_subpaths if any(op[0] == "Z" for op in sub)]
        open_subs = [sub for sub in all_subpaths if not any(op[0] == "Z" for op in sub)]
        if closed_subs:
            p_el = etree.SubElement(path_lst, qn("a:path"))
            p_el.set("w", str(gw))
            p_el.set("h", str(gh))
            if not has_stroke:
                p_el.set("stroke", "0")
            for sub in closed_subs:
                _emit_ops(p_el, sub)
        for sub in open_subs:
            p_el = etree.SubElement(path_lst, qn("a:path"))
            p_el.set("w", str(gw))
            p_el.set("h", str(gh))
            p_el.set("fill", "none")
            if not has_stroke:
                p_el.set("stroke", "0")
            _emit_ops(p_el, sub)
    else:
        for sub in all_subpaths:
            p_el = etree.SubElement(path_lst, qn("a:path"))
            p_el.set("w", str(gw))
            p_el.set("h", str(gh))
            is_closed = any(op[0] == "Z" for op in sub)
            if not has_fill or (not is_closed and fill is None and gradient is None):
                p_el.set("fill", "none")
            if not has_stroke:
                p_el.set("stroke", "0")
            _emit_ops(p_el, sub)

    # 严格按 OOXML <p:spPr> 顺序装配：xfrm → custGeom → fill → ln → effectLst
    sp_pr.append(cust)
    sp_pr.append(_build_fill_el(fill, fill_opacity, gradient))
    sp_pr.append(
        _build_ln_el(
            stroke,
            stroke_width,
            stroke_opacity,
            dash=dash,
            line_cap=line_cap,
            line_join=line_join,
            head_arrow=head_arrow,
            tail_arrow=tail_arrow,
        )
    )
    if shadow:
        deckkit._apply_shadow(shp, shadow, theme or {})
    return shp


# ---------------------------------------------------------------- 完整 SVG 页面编译器

def _parse_viewbox(root: ET.Element) -> tuple[float, float, float, float]:
    vb = root.get("viewBox") or root.get("viewbox")
    if vb:
        nums = [float(x) for x in re.findall(r"[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?", vb)]
        if len(nums) == 4 and nums[2] > 0 and nums[3] > 0:
            return nums[0], nums[1], nums[2], nums[3]
    w = parse_length(root.get("width"), 960.0)
    h = parse_length(root.get("height"), 540.0)
    if w <= 0 or h <= 0:
        raise ValueError(f"SVG 缺少合法 viewBox 或宽高：width={root.get('width')!r}, height={root.get('height')!r}")
    return 0.0, 0.0, w, h


def _parse_opacity_val(val: Any, default: float = 1.0) -> float:
    """安全解析 SVG 透明度值（支持小数 0.5 与百分比 50%），非法值回退 default。"""
    if val is None:
        return default
    s = str(val).strip()
    if not s:
        return default
    try:
        if s.endswith("%"):
            v = float(s[:-1].strip()) / 100.0
        else:
            v = float(s)
        if not math.isfinite(v):
            return default
        return max(0.0, min(1.0, v))
    except ValueError:
        return default


def _parse_grad_coord(val: Any, default: float) -> float:
    """把 linearGradient 坐标统一归一化到 objectBoundingBox 语义 [0..1]（同时支持 % 与裸小数）。"""
    if val is None:
        return default
    s = str(val).strip()
    if not s:
        return default
    try:
        if s.endswith("%"):
            return float(s[:-1].strip()) / 100.0
        v = float(s)
        return v
    except ValueError:
        return default


def _collect_defs(root: ET.Element) -> tuple[dict[str, dict[str, Any]], dict[str, dict[str, Any]], dict[str, ET.Element]]:
    gradients: dict[str, dict[str, Any]] = {}
    clip_paths: dict[str, dict[str, Any]] = {}
    symbols: dict[str, ET.Element] = {}

    for el in root.iter():
        tag = strip_ns(el.tag)
        el_id = el.get("id")
        if tag == "linearGradient" and el_id:
            x1 = _parse_grad_coord(el.get("x1"), 0.0)
            y1 = _parse_grad_coord(el.get("y1"), 0.0)
            x2 = _parse_grad_coord(el.get("x2"), 1.0)
            y2 = _parse_grad_coord(el.get("y2"), 0.0)
            angle = math.degrees(math.atan2(y2 - y1, x2 - x1)) % 360.0
            stops = []
            for st in el:
                if strip_ns(st.tag) != "stop":
                    continue
                st_style = parse_style(st.get("style"))
                offset = parse_length(st.get("offset"), 0.0, 1.0)
                if offset > 1.0:
                    offset = min(1.0, offset / 100.0)
                raw_col = st.get("stop-color") or st_style.get("stop-color") or "#000000"
                hx, col_a, _ = parse_color(raw_col)
                raw_op = st.get("stop-opacity") if st.get("stop-opacity") is not None else st_style.get("stop-opacity")
                op = _parse_opacity_val(raw_op, 1.0) * col_a
                if hx:
                    stops.append((max(0.0, min(1.0, offset)), hx, max(0.0, min(1.0, op))))
            if stops:
                gradients[el_id] = {"angle": angle, "stops": stops}
        elif tag == "clipPath" and el_id:
            for ch in el:
                ctag = strip_ns(ch.tag)
                if ctag in ("circle", "ellipse"):
                    clip_paths[el_id] = {"shape": "ellipse"}
                    break
                if ctag == "rect":
                    rx = parse_length(ch.get("rx") or ch.get("ry"), 0.0)
                    rw = parse_length(ch.get("width"), 100.0)
                    rh = parse_length(ch.get("height"), 100.0)
                    clip_paths[el_id] = {"shape": "roundRect" if rx > 0 else "rect", "rx": rx, "min_dim": max(1.0, min(rw, rh))}
                    break
        elif el_id and tag in ("g", "rect", "circle", "ellipse", "path", "polygon", "line", "symbol"):
            symbols[el_id] = el
    return gradients, clip_paths, symbols


def _merged_attrs(el: ET.Element, inherited: dict[str, Any]) -> dict[str, Any]:
    style = parse_style(el.get("style"))
    cur = dict(inherited)
    for key in (
        "fill",
        "fill-opacity",
        "stroke",
        "stroke-width",
        "stroke-opacity",
        "stroke-dasharray",
        "stroke-linecap",
        "stroke-linejoin",
        "font-size",
        "font-family",
        "font-weight",
        "font-style",
        "text-anchor",
        "dominant-baseline",
        "letter-spacing",
        "marker-end",
        "marker-start",
    ):
        val = style.get(key) if key in style else el.get(key)
        if val is not None and val != "inherit":
            cur[key] = val

    # opacity 向下叠乘（统一使用 _parse_opacity_val 支持小数与百分比）
    op_raw = style.get("opacity") if "opacity" in style else el.get("opacity")
    if op_raw is not None:
        cur["opacity"] = _parse_opacity_val(cur.get("opacity", 1.0), 1.0) * _parse_opacity_val(op_raw, 1.0)
    if el.get("data-unit"):
        cur["data-unit"] = el.get("data-unit").strip()
    return cur


def _shadow_from_el(el: ET.Element, theme: dict[str, Any]) -> dict[str, Any] | None:
    ds = (el.get("data-shadow") or "").strip().lower()
    if ds in ("1", "true", "card", "soft", "yes"):
        return dict((theme.get("effects") or {}).get("shadow") or {
            "blur_pt": 12, "dist_pt": 3, "dir_deg": 90, "alpha": 0.14
        })
    return None


def _resolve_paint(
    raw_val: str | None,
    opacity_mult: float,
    gradients: dict[str, dict[str, Any]],
) -> tuple[str | None, float, dict[str, Any] | None]:
    hx, col_a, url_id = parse_color(raw_val)
    if url_id and url_id in gradients:
        return None, max(0.0, min(1.0, opacity_mult)), gradients[url_id]
    if hx:
        return hx, max(0.0, min(1.0, col_a * opacity_mult)), None
    return None, 0.0, None


def _clip_picture(pic, clip_info: dict[str, Any] | None) -> None:
    if not clip_info:
        return
    sp_pr = pic._element.find(qn("p:spPr"))
    if sp_pr is None:
        return
    prst = sp_pr.find(qn("a:prstGeom"))
    if prst is None:
        return
    shape_kind = clip_info.get("shape")
    if shape_kind == "ellipse":
        prst.set("prst", "ellipse")
    elif shape_kind == "roundRect":
        prst.set("prst", "roundRect")
        av = prst.find(qn("a:avLst"))
        if av is None:
            av = etree.SubElement(prst, qn("a:avLst"))
        for ch in list(av):
            av.remove(ch)
        ratio = min(0.5, float(clip_info.get("rx", 8.0)) / max(1.0, float(clip_info.get("min_dim", 100.0))))
        gd = etree.SubElement(av, qn("a:gd"))
        gd.set("name", "adj")
        gd.set("fmla", f"val {int(round(ratio * 100000))}")


def _transform_subpaths(subpaths: list[list[tuple]], mat: tuple[float, ...]) -> tuple[list[list[tuple]], tuple[float, float, float, float]]:
    out = []
    xs: list[float] = []
    ys: list[float] = []
    for sub in subpaths:
        ns = []
        for op in sub:
            if op[0] in ("M", "L"):
                p = apply_mat(mat, op[1][0], op[1][1])
                xs.append(p[0])
                ys.append(p[1])
                ns.append((op[0], p))
            elif op[0] == "C":
                p1 = apply_mat(mat, op[1][0], op[1][1])
                p2 = apply_mat(mat, op[2][0], op[2][1])
                p3 = apply_mat(mat, op[3][0], op[3][1])
                xs.extend((p1[0], p2[0], p3[0]))
                ys.extend((p1[1], p2[1], p3[1]))
                ns.append(("C", p1, p2, p3))
            else:
                ns.append(op)
        out.append(ns)
    if not xs:
        return out, (0.0, 0.0, 1.0, 1.0)
    min_x, max_x = min(xs), max(xs)
    min_y, max_y = min(ys), max(ys)
    return out, (min_x, min_y, max(0.5, max_x - min_x), max(0.5, max_y - min_y))


def _poly_to_subpaths(points_str: str, closed: bool) -> list[list[tuple]]:
    nums = [float(x) for x in re.findall(r"[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?", points_str or "")]
    if len(nums) < 4:
        return []
    sub: list[tuple] = [("M", (nums[0], nums[1]))]
    for i in range(2, len(nums) - 1, 2):
        sub.append(("L", (nums[i], nums[i + 1])))
    if closed:
        sub.append(("Z",))
    return [sub]


def _extract_text_lines(
    el: ET.Element,
    attrs: dict[str, Any],
    base_x: float,
    base_y: float,
    scale_f: float,
    theme: dict[str, Any],
) -> tuple[list[dict[str, Any]], float]:
    """把 ``<text>`` 及嵌套 ``<tspan>`` 解析为 ``deckkit.Para`` 兼容段落数组与主字号。"""
    base_size = max(6.0, parse_length(attrs.get("font-size"), 12.0) * scale_f)
    base_hex, base_a, _ = parse_color(attrs.get("fill") or (theme.get("colors") or {}).get("text", "141414"))
    base_col = base_hex or (theme.get("colors") or {}).get("text", "141414")
    base_bold = str(attrs.get("font-weight") or "").lower() in ("bold", "700", "800", "900", "600")
    base_italic = str(attrs.get("font-style") or "").lower() == "italic"

    lines: list[list[dict[str, Any]]] = []
    cur_runs: list[dict[str, Any]] = []

    def _push_run(text: str, run_attrs: dict[str, Any]) -> None:
        if not text:
            return
        sz = max(6.0, parse_length(run_attrs.get("font-size"), base_size / max(1e-4, scale_f)) * scale_f)
        hx, ca, _ = parse_color(run_attrs.get("fill"))
        col = hx or base_col
        op = _parse_opacity_val(run_attrs.get("opacity"), 1.0) * _parse_opacity_val(run_attrs.get("fill-opacity"), 1.0) * ca
        bold = str(run_attrs.get("font-weight") or "").lower() in ("bold", "700", "800", "900", "600")
        italic = str(run_attrs.get("font-style") or "").lower() == "italic"
        seg: dict[str, Any] = {
            "text": text,
            "size": round(sz, 1),
            "color": col,
            "bold": bold,
            "italic": italic,
        }
        if op < 0.99:
            seg["opacity"] = max(0.05, min(1.0, op))
        cur_runs.append(seg)

    def _norm_ws(s: str) -> str:
        return re.sub(r"\s+", " ", s)

    if el.text and el.text.strip():
        txt0 = _norm_ws(el.text)
        txt0 = txt0.lstrip()
        if not list(el):
            txt0 = txt0.rstrip()
        if txt0:
            _push_run(txt0, attrs)

    cur_y = base_y
    raw_base_fs = parse_length(attrs.get("font-size"), 12.0, ref=12.0, em_base=12.0)

    def _walk_tspan(ts_node: ET.Element, parent_attrs: dict[str, Any], idx_hint: int) -> None:
        nonlocal cur_runs, cur_y
        c_attrs = _merged_attrs(ts_node, parent_attrs)
        c_fs = parse_length(c_attrs.get("font-size"), raw_base_fs, ref=raw_base_fs, em_base=raw_base_fs)
        has_newline = False
        dy_val = parse_length(ts_node.get("dy"), 0.0, ref=c_fs, em_base=c_fs)
        y_attr = ts_node.get("y")
        next_y = parse_length(y_attr, cur_y, ref=c_fs, em_base=c_fs) if y_attr is not None else (cur_y + dy_val)
        if cur_runs and (dy_val > 0.5 or (y_attr is not None and abs(next_y - cur_y) > 0.5)):
            has_newline = True
        elif cur_runs and ts_node.get("x") is not None and idx_hint > 0 and y_attr is None and abs(dy_val) <= 0.5:
            has_newline = True
        if has_newline:
            if cur_runs:
                cur_runs[-1]["text"] = cur_runs[-1]["text"].rstrip()
            lines.append(cur_runs)
            cur_runs = []
        if y_attr is not None or abs(dy_val) > 1e-6:
            cur_y = next_y
        if ts_node.text:
            txt = _norm_ws(ts_node.text)
            if not cur_runs:
                txt = txt.lstrip()
            if txt:
                _push_run(txt, c_attrs)
        for sub_idx, sub_ch in enumerate(ts_node):
            if strip_ns(sub_ch.tag) == "tspan":
                _walk_tspan(sub_ch, c_attrs, sub_idx + 1)
                if sub_ch.tail and sub_ch.tail.strip():
                    _push_run(_norm_ws(sub_ch.tail), c_attrs)
            elif sub_ch.text:
                _push_run(_norm_ws(sub_ch.text), c_attrs)

    for idx, child in enumerate(el):
        if strip_ns(child.tag) != "tspan":
            continue
        _walk_tspan(child, attrs, idx)
        if child.tail and child.tail.strip():
            tail_txt = _norm_ws(child.tail)
            _push_run(tail_txt, attrs)

    if cur_runs:
        cur_runs[-1]["text"] = cur_runs[-1]["text"].rstrip()
        lines.append(cur_runs)

    paras = []
    for run_list in lines:
        plain = "".join(r["text"] for r in run_list)
        paras.append({"text": plain, "runs": run_list})
    return paras, base_size


def _estimate_min_content_y(root: ET.Element, vw: float, vh: float) -> float | None:
    """估算 SVG 可见内容在 viewBox 坐标系下的最小顶边 y（用于判断整页 SVG 是否已自行留出顶部标题区）。"""
    min_y: float | None = None

    def _upd(y_val: float) -> None:
        nonlocal min_y
        if math.isfinite(y_val):
            min_y = y_val if min_y is None else min(min_y, y_val)

    def _walk(node: ET.Element, mat: tuple[float, float, float, float, float, float]) -> None:
        tag = strip_ns(node.tag)
        if tag in ("defs", "clipPath", "marker", "symbol", "linearGradient", "radialGradient", "title", "desc", "metadata"):
            return
        st = parse_style(node.get("style"))
        disp = (st.get("display") or node.get("display") or "").strip().lower()
        vis = (st.get("visibility") or node.get("visibility") or "").strip().lower()
        if disp == "none" or vis == "hidden":
            return
        tr = node.get("transform")
        cur_mat = mat_mul(mat, parse_transform(tr)) if tr else mat
        if tag == "g" or tag == "svg":
            for ch in node:
                _walk(ch, cur_mat)
            return
        pts: list[tuple[float, float]] = []
        if tag in ("rect", "image", "use"):
            x = parse_length(node.get("x"), 0.0, vw)
            y = parse_length(node.get("y"), 0.0, vh)
            w = parse_length(node.get("width"), 0.0, vw)
            h = parse_length(node.get("height"), 0.0, vh)
            if w > 0 or h > 0:
                pts = [(x, y), (x + w, y), (x, y + h), (x + w, y + h)]
        elif tag == "circle":
            cx = parse_length(node.get("cx"), 0.0, vw)
            cy = parse_length(node.get("cy"), 0.0, vh)
            r = parse_length(node.get("r"), 0.0, min(vw, vh))
            if r > 0:
                pts = [(cx - r, cy - r), (cx + r, cy - r), (cx - r, cy + r), (cx + r, cy + r)]
        elif tag == "ellipse":
            cx = parse_length(node.get("cx"), 0.0, vw)
            cy = parse_length(node.get("cy"), 0.0, vh)
            rx = parse_length(node.get("rx"), 0.0, vw)
            ry = parse_length(node.get("ry"), 0.0, vh)
            if rx > 0 and ry > 0:
                pts = [(cx - rx, cy - ry), (cx + rx, cy - ry), (cx - rx, cy + ry), (cx + rx, cy + ry)]
        elif tag == "line":
            x1 = parse_length(node.get("x1"), 0.0, vw)
            y1 = parse_length(node.get("y1"), 0.0, vh)
            x2 = parse_length(node.get("x2"), 0.0, vw)
            y2 = parse_length(node.get("y2"), 0.0, vh)
            pts = [(x1, y1), (x2, y2)]
        elif tag == "text":
            x = parse_length(node.get("x"), 0.0, vw)
            y = parse_length(node.get("y"), 0.0, vh)
            fs = parse_length(node.get("font-size"), 14.0, vh)
            pts = [(x, y - fs), (x, y)]
        elif tag in ("polygon", "polyline"):
            nums = [float(v) for v in re.findall(r"[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?", node.get("points") or "")]
            pts = [(nums[i], nums[i + 1]) for i in range(0, len(nums) - 1, 2)]
        elif tag == "path":
            d_str = (node.get("d") or "").strip()
            if d_str:
                try:
                    for sub in parse_svg_path(d_str):
                        for op in sub:
                            for coord in op[1:]:
                                if isinstance(coord, tuple) and len(coord) == 2:
                                    pts.append(coord)
                except ValueError:
                    pass
        for px, py in pts:
            _, ty = apply_mat(cur_mat, px, py)
            _upd(ty)

    for ch in root:
        _walk(ch, IDENTITY)
    return min_y


def compile_svg_to_slide(
    slide,
    svg_text: str,
    theme: dict[str, Any],
    *,
    slide_w_pt: float,
    slide_h_pt: float,
    base_dir: str = ".",
    existing_names: set[str] | None = None,
    target_box: tuple[float, float, float, float] | None = None,
) -> dict[str, Any]:
    """把受控 SVG 编译成目标幻灯片上的扁平原生 DrawingML 形状集合。

    返回 ``{"shape_units": {name: unit_or_none}, "count": int, "warnings": list[str]}``。
    """
    import icon_kit  # 局部导入，避免模块顶层循环依赖

    expanded = expand_theme_tokens(svg_text, theme)
    if re.search(r"<!\s*(?:DOCTYPE|ENTITY)\b", expanded, re.I):
        raise ValueError("安全拦截：禁止在 SVG 中包含 <!DOCTYPE> 或 <!ENTITY> 声明")
    try:
        root = ET.fromstring(expanded)
    except ET.ParseError as exc:
        raise ValueError(f"SVG XML 解析失败：{exc}") from exc
    if strip_ns(root.tag) != "svg":
        raise ValueError(f"SVG 根节点应为 <svg>，实际是 <{strip_ns(root.tag)}>")

    vx, vy, vw, vh = _parse_viewbox(root)
    if target_box is not None:
        tx0, ty0, tw0, th0 = target_box
        slide_ar = float(slide_w_pt) / max(1.0, float(slide_h_pt))
        vb_ar = float(vw) / max(1.0, float(vh))
        min_cy = _estimate_min_content_y(root, vw, vh)
        header_floor_vb = vy + (float(ty0) / max(1.0, float(slide_h_pt))) * vh
        # 若 SVG 采用全页 viewBox（与幻灯片同比例，如 960x540）且内容本身已避开顶部标题区
        # （见 references/svg-contract.md），保持全页等比 1:1 映射，避免双倍留白与压扁圆/图标。
        if abs(vb_ar - slide_ar) <= 0.08 and min_cy is not None and min_cy >= header_floor_vb * 0.72:
            sc = min(float(slide_w_pt) / vw, float(slide_h_pt) / vh)
            ox = (float(slide_w_pt) - vw * sc) * 0.5
            oy = (float(slide_h_pt) - vh * sc) * 0.5
            base_mat = (sc, 0.0, 0.0, sc, ox - vx * sc, oy - vy * sc)
        else:
            # 内容局部图元 SVG：在 target_box 内按等比缩放居中，杜绝非等比拉伸压扁圆与图标。
            sc = min(float(tw0) / vw, float(th0) / vh)
            ox = float(tx0) + (float(tw0) - vw * sc) * 0.5
            oy = float(ty0) + (float(th0) - vh * sc) * 0.5
            base_mat = (sc, 0.0, 0.0, sc, ox - vx * sc, oy - vy * sc)
    else:
        sc = min(float(slide_w_pt) / vw, float(slide_h_pt) / vh)
        ox = (float(slide_w_pt) - vw * sc) * 0.5
        oy = (float(slide_h_pt) - vh * sc) * 0.5
        base_mat = (sc, 0.0, 0.0, sc, ox - vx * sc, oy - vy * sc)
    slide_area = max(1.0, float(slide_w_pt) * float(slide_h_pt))

    gradients, clip_paths, symbols = _collect_defs(root)
    used_names: set[str] = set(existing_names or set())
    used_names.update(sh.name for sh in slide.shapes if sh.name)
    counters: dict[str, int] = {}
    shape_units: dict[str, str | None] = {}
    warnings: list[str] = []
    card_boxes: list[tuple[str, tuple[float, float, float, float]]] = []
    title_assigned = any(n.startswith("t_title") for n in used_names)

    def _alloc_name(el: ET.Element, kind_hint: str, box_pt: tuple[float, float, float, float], font_sz: float = 0.0, text: str = "") -> str:
        nonlocal title_assigned
        explicit = (el.get("data-role") or "").strip()
        if not explicit:
            eid = (el.get("id") or "").strip()
            if VALID_ROLE_NAME_RE.fullmatch(eid):
                explicit = eid
        if explicit and VALID_ROLE_NAME_RE.fullmatch(explicit):
            cand = explicit
            if cand not in used_names:
                used_names.add(cand)
                return cand
            k = 2
            while f"{cand}{k}" in used_names:
                k += 1
            final = f"{cand}{k}"
            used_names.add(final)
            return final

        bx, by, bw, bh = box_pt
        area_ratio = (bw * bh) / slide_area
        if kind_hint == "text":
            if not title_assigned and font_sz >= 22.0 and by < slide_h_pt * 0.25:
                prefix = "t_title"
                title_assigned = True
            elif font_sz <= 11.0 and by < slide_h_pt * 0.14 and bw < slide_w_pt * 0.6:
                prefix = "k_kicker"
            elif font_sz >= 26.0 and re.fullmatch(r"[\s+\-¥$€£0-9.,%x×亿万]+", text.strip()):
                prefix = "n_val"
            elif len(text.strip()) <= 18 and font_sz >= 13.0:
                prefix = "b_h"
            else:
                prefix = "b_t"
        elif kind_hint == "line":
            prefix = "l_link"
        elif kind_hint == "image":
            prefix = "a_bg" if area_ratio >= 0.85 else "c_fig"
        elif kind_hint == "icon":
            prefix = "q_icon"
        elif kind_hint == "marker":
            prefix = "q_dot"
        elif kind_hint == "rect":
            if area_ratio >= 0.85:
                prefix = "a_bg"
            elif bh <= 4.0 or bw <= 4.0:
                prefix = "k_rule"
            elif area_ratio >= 0.015:
                prefix = "r_card"
            else:
                prefix = "q_dot"
        else:
            prefix = "r_card" if area_ratio >= 0.03 else "d_art"

        idx = counters.get(prefix, 0)
        counters[prefix] = idx + 1
        cand = prefix if (prefix in ("t_title", "k_kicker", "a_bg") and idx == 0) else f"{prefix}{idx}"
        while cand in used_names:
            idx += 1
            cand = f"{prefix}{idx}"
        counters[prefix] = max(counters.get(prefix, 0), idx + 1)
        used_names.add(cand)
        return cand

    def _register(name: str, box_pt: tuple[float, float, float, float], attrs: dict[str, Any]) -> None:
        unit = attrs.get("data-unit")
        if name.startswith("r_"):
            u = unit or f"svg_{name}"
            shape_units[name] = u
            card_boxes.append((u, box_pt))
            return
        if unit:
            shape_units[name] = unit
            return
        # 若未显式写 data-unit，按几何中心落点自动归入最内层卡片单元
        cx, cy = box_pt[0] + box_pt[2] / 2.0, box_pt[1] + box_pt[3] / 2.0
        owner: tuple[float, str] | None = None
        for u_id, (rx, ry, rw, rh) in card_boxes:
            if rx - 2.0 <= cx <= rx + rw + 2.0 and ry - 2.0 <= cy <= ry + rh + 2.0:
                area = rw * rh
                if owner is None or area < owner[0]:
                    owner = (area, u_id)
        shape_units[name] = owner[1] if owner else None

    emitted = 0
    MAX_EMITTED_SHAPES = 2000

    def _transformed_bbox(mat: tuple[float, ...], x0: float, y0: float, w0: float, h0: float) -> tuple[float, float, float, float]:
        pts = [
            apply_mat(mat, x0, y0),
            apply_mat(mat, x0 + w0, y0),
            apply_mat(mat, x0 + w0, y0 + h0),
            apply_mat(mat, x0, y0 + h0),
        ]
        xs = [p[0] for p in pts]
        ys = [p[1] for p in pts]
        return (min(xs), min(ys), max(0.5, max(xs) - min(xs)), max(0.5, max(ys) - min(ys)))

    def _walk(node: ET.Element, inherited: dict[str, Any], mat: tuple[float, ...], use_stack: frozenset[str] = frozenset()) -> None:
        nonlocal emitted
        if emitted >= MAX_EMITTED_SHAPES:
            if not any("形状总数超过上限" in w for w in warnings):
                warnings.append(f"SVG 编译形状总数超过上限 ({MAX_EMITTED_SHAPES})，已截断后续节点")
            return
        tag = strip_ns(node.tag)
        if tag in ("defs", "title", "desc", "metadata", "marker", "clipPath", "linearGradient", "radialGradient", "symbol"):
            return
        node_style = parse_style(node.get("style"))
        disp = (node_style.get("display") or node.get("display") or "").strip().lower()
        vis = (node_style.get("visibility") or node.get("visibility") or "").strip().lower()
        if disp == "none" or vis == "hidden":
            return

        cur_attrs = _merged_attrs(node, inherited)
        cur_mat = mat_mul(mat, parse_transform(node.get("transform")))

        if tag in ("svg", "g"):
            for child in node:
                _walk(child, cur_attrs, cur_mat, use_stack)
            return

        scale_f = mat_scale_factor(cur_mat)
        cur_em = parse_length(cur_attrs.get("font-size"), 12.0, ref=12.0, em_base=12.0)
        op_all = _parse_opacity_val(cur_attrs.get("opacity", 1.0), 1.0)
        fill_op = op_all * _parse_opacity_val(cur_attrs.get("fill-opacity", 1.0), 1.0)
        stroke_op = op_all * _parse_opacity_val(cur_attrs.get("stroke-opacity", 1.0), 1.0)

        fill_raw = cur_attrs.get("fill", "#000000" if tag not in ("line", "polyline", "use") else "none")
        stroke_raw = cur_attrs.get("stroke", "none")
        fill_hex, fill_a, fill_grad = _resolve_paint(fill_raw, fill_op, gradients)
        stroke_hex, stroke_a, _ = _resolve_paint(stroke_raw, stroke_op, gradients)
        stroke_w = parse_length(cur_attrs.get("stroke-width"), 1.0 if stroke_hex else 0.0, ref=min(vw, vh), em_base=cur_em) * scale_f
        eff_stroke_hex = stroke_hex if (stroke_hex and stroke_w > 0) else None
        dash_xml, dash_enum = _dash_from_svg(cur_attrs.get("stroke-dasharray"))
        shadow = _shadow_from_el(node, theme)
        has_tail_arrow = bool(cur_attrs.get("marker-end") and "url(" in str(cur_attrs.get("marker-end")))
        has_head_arrow = bool(cur_attrs.get("marker-start") and "url(" in str(cur_attrs.get("marker-start")))

        if tag == "rect":
            rx0 = parse_length(node.get("x"), 0.0, ref=vw, em_base=cur_em)
            ry0 = parse_length(node.get("y"), 0.0, ref=vh, em_base=cur_em)
            rw0 = parse_length(node.get("width"), 0.0, ref=vw, em_base=cur_em)
            rh0 = parse_length(node.get("height"), 0.0, ref=vh, em_base=cur_em)
            if rw0 <= 0 or rh0 <= 0:
                return
            rad0 = parse_length(node.get("rx") or node.get("ry"), 0.0, ref=min(rw0, rh0), em_base=cur_em)
            if mat_is_axis_aligned(cur_mat):
                p0 = apply_mat(cur_mat, rx0, ry0)
                p1 = apply_mat(cur_mat, rx0 + rw0, ry0 + rh0)
                box_pt = (min(p0[0], p1[0]), min(p0[1], p1[1]), abs(p1[0] - p0[0]), abs(p1[1] - p0[1]))
                name = _alloc_name(node, "rect", box_pt)
                deckkit.add_rect(
                    slide,
                    box_pt,
                    theme,
                    fill=fill_hex if not fill_grad else None,
                    gradient=fill_grad,
                    line=eff_stroke_hex,
                    width=max(0.4, stroke_w) if eff_stroke_hex else 0.0,
                    radius=rad0 * scale_f,
                    name=name,
                    opacity=fill_a,
                    line_dash=dash_enum,
                    line_opacity=stroke_a,
                    shadow=shadow,
                )
            else:
                pts = [
                    apply_mat(cur_mat, rx0, ry0),
                    apply_mat(cur_mat, rx0 + rw0, ry0),
                    apply_mat(cur_mat, rx0 + rw0, ry0 + rh0),
                    apply_mat(cur_mat, rx0, ry0 + rh0),
                ]
                sub = [[("M", pts[0]), ("L", pts[1]), ("L", pts[2]), ("L", pts[3]), ("Z",)]]
                xs, ys = [p[0] for p in pts], [p[1] for p in pts]
                box_pt = (min(xs), min(ys), max(0.5, max(xs) - min(xs)), max(0.5, max(ys) - min(ys)))
                name = _alloc_name(node, "rect", box_pt)
                add_custom_paths_shape(
                    slide, box_pt, sub, name=name, fill=fill_hex, fill_opacity=fill_a,
                    gradient=fill_grad, stroke=eff_stroke_hex, stroke_width=stroke_w,
                    stroke_opacity=stroke_a, dash=dash_xml, shadow=shadow, theme=theme,
                )
            _register(name, box_pt, cur_attrs)
            emitted += 1
            return

        if tag in ("circle", "ellipse"):
            cx0 = parse_length(node.get("cx"), 0.0, ref=vw, em_base=cur_em)
            cy0 = parse_length(node.get("cy"), 0.0, ref=vh, em_base=cur_em)
            if tag == "circle":
                rx0 = ry0 = parse_length(node.get("r"), 0.0, ref=min(vw, vh), em_base=cur_em)
            else:
                rx0 = parse_length(node.get("rx"), 0.0, ref=vw, em_base=cur_em)
                ry0 = parse_length(node.get("ry"), 0.0, ref=vh, em_base=cur_em)
            if rx0 <= 0 or ry0 <= 0:
                return
            if mat_is_axis_aligned(cur_mat):
                p0 = apply_mat(cur_mat, cx0 - rx0, cy0 - ry0)
                p1 = apply_mat(cur_mat, cx0 + rx0, cy0 + ry0)
                box_pt = (min(p0[0], p1[0]), min(p0[1], p1[1]), abs(p1[0] - p0[0]), abs(p1[1] - p0[1]))
                area_r = (box_pt[2] * box_pt[3]) / slide_area
                name = _alloc_name(node, "marker" if area_r < 0.02 else "rect", box_pt)
                deckkit.add_rect(
                    slide,
                    box_pt,
                    theme,
                    fill=fill_hex if not fill_grad else None,
                    gradient=fill_grad,
                    line=eff_stroke_hex,
                    width=max(0.4, stroke_w) if eff_stroke_hex else 0.0,
                    shape=MSO_SHAPE.OVAL,
                    name=name,
                    opacity=fill_a,
                    line_dash=dash_enum,
                    line_opacity=stroke_a,
                    shadow=shadow,
                )
            else:
                # 非轴对齐变换（旋转/斜切）：用 4 段三次贝塞尔近似椭圆，避免两点包围盒坍缩
                k = 0.552284749831
                kx, ky = rx0 * k, ry0 * k
                local_sub = [[
                    ("M", (cx0 + rx0, cy0)),
                    ("C", (cx0 + rx0, cy0 + ky), (cx0 + kx, cy0 + ry0), (cx0, cy0 + ry0)),
                    ("C", (cx0 - kx, cy0 + ry0), (cx0 - rx0, cy0 + ky), (cx0 - rx0, cy0)),
                    ("C", (cx0 - rx0, cy0 - ky), (cx0 - kx, cy0 - ry0), (cx0, cy0 - ry0)),
                    ("C", (cx0 + kx, cy0 - ry0), (cx0 + rx0, cy0 - ky), (cx0 + rx0, cy0)),
                    ("Z",),
                ]]
                t_subs, box_pt = _transform_subpaths(local_sub, cur_mat)
                area_r = (box_pt[2] * box_pt[3]) / slide_area
                name = _alloc_name(node, "marker" if area_r < 0.02 else "rect", box_pt)
                add_custom_paths_shape(
                    slide, box_pt, t_subs, name=name, fill=fill_hex, fill_opacity=fill_a,
                    gradient=fill_grad, stroke=eff_stroke_hex, stroke_width=stroke_w,
                    stroke_opacity=stroke_a, dash=dash_xml, shadow=shadow, theme=theme,
                )
            _register(name, box_pt, cur_attrs)
            emitted += 1
            return

        if tag == "line":
            if eff_stroke_hex is None:
                return
            x1 = parse_length(node.get("x1"), 0.0, ref=vw, em_base=cur_em)
            y1 = parse_length(node.get("y1"), 0.0, ref=vh, em_base=cur_em)
            x2 = parse_length(node.get("x2"), 0.0, ref=vw, em_base=cur_em)
            y2 = parse_length(node.get("y2"), 0.0, ref=vh, em_base=cur_em)
            p1 = apply_mat(cur_mat, x1, y1)
            p2 = apply_mat(cur_mat, x2, y2)
            box_pt = (min(p1[0], p2[0]), min(p1[1], p2[1]), max(1.0, abs(p2[0] - p1[0])), max(1.0, abs(p2[1] - p1[1])))
            name = _alloc_name(node, "line", box_pt)
            conn = deckkit.add_line(
                slide,
                p1,
                p2,
                theme,
                color=eff_stroke_hex,
                width=max(0.5, stroke_w or 1.2),
                dash=dash_enum,
                arrow=has_tail_arrow,
                name=name,
            )
            if has_head_arrow:
                ln_el = conn.line._get_or_add_ln()
                he = etree.Element(qn("a:headEnd"))
                he.set("type", "triangle")
                he.set("w", "med")
                he.set("len", "med")
                # ECMA-376 CT_LineProperties 要求 a:headEnd 必须位于 a:tailEnd 之前
                tail_el = ln_el.find(qn("a:tailEnd"))
                if tail_el is not None:
                    tail_el.addprevious(he)
                else:
                    ln_el.append(he)
            if stroke_a < 0.99:
                srgb = conn.line.color._xFill.find(qn("a:srgbClr"))
                if srgb is not None:
                    _apply_alpha(srgb, stroke_a)
            _register(name, box_pt, cur_attrs)
            emitted += 1
            return

        if tag in ("path", "polygon", "polyline"):
            if tag == "path":
                d = node.get("d") or ""
                if not d.strip():
                    return
                raw_subs = parse_svg_path(d)
            else:
                raw_subs = _poly_to_subpaths(node.get("points") or "", closed=(tag == "polygon"))
                if not raw_subs:
                    return
            t_subs, box_pt = _transform_subpaths(raw_subs, cur_mat)
            is_open = not any(op[0] == "Z" for sub in t_subs for op in sub)
            kind_hint = "line" if (tag == "polyline" or (is_open and not fill_hex and not fill_grad)) else "path"
            name = _alloc_name(node, kind_hint, box_pt)
            lcap_map = {"round": "rnd", "square": "sq", "butt": "flat"}
            lcap = lcap_map.get(str(cur_attrs.get("stroke-linecap") or "").lower())
            ljoin = str(cur_attrs.get("stroke-linejoin") or "").lower() or None
            add_custom_paths_shape(
                slide,
                box_pt,
                t_subs,
                name=name,
                fill=fill_hex if not fill_grad else None,
                fill_opacity=fill_a,
                gradient=fill_grad,
                stroke=stroke_hex,
                stroke_width=stroke_w,
                stroke_opacity=stroke_a,
                dash=dash_xml,
                line_cap=lcap,
                line_join=ljoin,
                head_arrow=has_head_arrow,
                tail_arrow=has_tail_arrow,
                shadow=shadow,
                theme=theme,
            )
            _register(name, box_pt, cur_attrs)
            emitted += 1
            return

        if tag == "text":
            first_ts = next((ch for ch in node if strip_ns(ch.tag) == "tspan"), None)
            raw_tx = node.get("x") if node.get("x") is not None else (first_ts.get("x") if first_ts is not None else None)
            raw_ty = node.get("y") if node.get("y") is not None else (first_ts.get("y") if first_ts is not None else None)
            tx0 = parse_length(raw_tx, 0.0, ref=vw, em_base=cur_em)
            ty0 = parse_length(raw_ty, 0.0, ref=vh, em_base=cur_em)
            px, py = apply_mat(cur_mat, tx0, ty0)
            paras, main_sz = _extract_text_lines(node, cur_attrs, tx0, ty0, scale_f, theme)
            if not paras:
                return
            plain_all = "\n".join(p["text"] for p in paras)
            max_line_w = max(
                (deckkit.text_units(p["text"], max(r["size"] for r in p["runs"])) for p in paras),
                default=main_sz * 2.0,
            )
            box_w = max(main_sz * 1.8, min(slide_w_pt - 16.0, max_line_w * 1.18 + 10.0))

            anchor_svg = str(cur_attrs.get("text-anchor") or "start").strip().lower()
            if anchor_svg == "middle":
                align = "center"
                bx = max(2.0, min(slide_w_pt - box_w - 2.0, px - box_w / 2.0))
            elif anchor_svg == "end":
                align = "right"
                box_w = min(box_w, max(main_sz * 1.8, px - 4.0))
                bx = max(2.0, px - box_w)
            else:
                align = "left"
                bx = max(2.0, px)
                box_w = min(box_w, max(main_sz * 1.8, slide_w_pt - bx - 4.0))

            # 在最终 box_w 确定后按各段真实最大字号与折行重算高度，避免大字 run 或窄框换行裁切
            est_h = deckkit.estimate_height(
                deckkit._as_paras(paras), main_sz, max(10.0, box_w), line_spacing=1.18, space_after=2
            )
            max_run_sz = max((r["size"] for p in paras for r in p["runs"]), default=main_sz)
            box_h = max(max_run_sz * 1.38 + 4.0, est_h + 4.0)

            baseline = str(cur_attrs.get("dominant-baseline") or "auto").strip().lower()
            if baseline in ("middle", "central"):
                by = py - box_h / 2.0
                v_anchor = "middle"
            elif baseline in ("hanging", "text-before-edge", "top"):
                by = py
                v_anchor = "top"
            else:
                # 标准 SVG alphabetic 基线：文字顶部约在基线上方 0.92 * font_size
                by = py - max_run_sz * 0.92
                v_anchor = "top"

            by = max(2.0, min(slide_h_pt - box_h - 2.0, by))
            box_pt = (bx, by, box_w, box_h)
            name = _alloc_name(node, "text", box_pt, font_sz=main_sz, text=plain_all)
            font_role = "head" if (main_sz >= 18.0 or name.startswith("t_")) else "body"
            deckkit.add_text(
                slide,
                box_pt,
                paras,
                theme,
                name=name,
                size=main_sz,
                align=align,
                anchor=v_anchor,
                fit=False,
                line_spacing=1.18,
                space_after=2,
                font=font_role,
            )
            _register(name, box_pt, cur_attrs)
            emitted += 1
            return

        if tag == "image":
            href = node.get(f"{{{XLINK_NS}}}href") or node.get("href") or ""
            href = href.strip()
            if not href or href.lower().startswith(("http://", "https://", "file://", "ftp://", "data:")):
                warnings.append(f"SVG <image> 不支持外链或 data URI：{href[:48]}")
                return
            img_path = href if os.path.isabs(href) else os.path.normpath(os.path.join(base_dir, href))
            if not os.path.isfile(img_path):
                warnings.append(f"SVG <image> 本地文件不存在：{img_path}")
                return
            ix0 = parse_length(node.get("x"), 0.0, ref=vw, em_base=cur_em)
            iy0 = parse_length(node.get("y"), 0.0, ref=vh, em_base=cur_em)
            iw0 = parse_length(node.get("width"), 0.0, ref=vw, em_base=cur_em)
            ih0 = parse_length(node.get("height"), 0.0, ref=vh, em_base=cur_em)
            if iw0 <= 0 or ih0 <= 0:
                return
            box_pt = _transformed_bbox(cur_mat, ix0, iy0, iw0, ih0)
            name = _alloc_name(node, "image", box_pt)
            pic = deckkit.add_picture_cover(slide, img_path, box_pt, name=name)
            clip_attr = node.get("clip-path") or parse_style(node.get("style")).get("clip-path")
            if clip_attr:
                mc = re.match(r"url\(\s*#([^)\s]+)\s*\)", clip_attr.strip(), re.I)
                if mc and mc.group(1) in clip_paths:
                    _clip_picture(pic, clip_paths[mc.group(1)])
            _register(name, box_pt, cur_attrs)
            emitted += 1
            return

        if tag == "use":
            href = (node.get(f"{{{XLINK_NS}}}href") or node.get("href") or "").strip()
            ux = parse_length(node.get("x"), 0.0, ref=vw, em_base=cur_em)
            uy = parse_length(node.get("y"), 0.0, ref=vh, em_base=cur_em)
            raw_uw = node.get("width")
            raw_uh = node.get("height")
            uw = parse_length(raw_uw, 24.0, ref=vw, em_base=cur_em)
            uh = parse_length(raw_uh, 24.0, ref=vh, em_base=cur_em)
            if href.startswith("#icon:"):
                icon_key = href[len("#icon:"):].strip()
                box_pt = _transformed_bbox(cur_mat, ux, uy, uw, uh)
                name = _alloc_name(node, "icon", box_pt)
                col = stroke_hex or fill_hex or (theme.get("colors") or {}).get("accent", "1F1F1F")
                sw_icon = max(1.0, parse_length(cur_attrs.get("stroke-width"), 1.8, ref=min(vw, vh), em_base=cur_em) * scale_f)
                shp = icon_kit.add_icon(slide, box_pt, icon_key, theme, color=col, stroke_width=sw_icon, name=name, opacity=op_all)
                if shp is None:
                    warnings.append(f"SVG <use> 未知图标：{icon_key!r}")
                else:
                    _register(name, box_pt, cur_attrs)
                    emitted += 1
                return
            if href.startswith("#") and href[1:] in symbols:
                ref_id = href[1:]
                if ref_id in use_stack:
                    warnings.append(f"SVG <use> 存在循环引用：#{ref_id}")
                    return
                ref_el = symbols[ref_id]
                use_mat = mat_mul(cur_mat, (1.0, 0.0, 0.0, 1.0, ux, uy))
                next_stack = use_stack | {ref_id}
                if strip_ns(ref_el.tag) == "symbol":
                    vb_attr = ref_el.get("viewBox")
                    if vb_attr and (raw_uw is not None or raw_uh is not None):
                        try:
                            svx, svy, svw, svh = _parse_viewbox(ref_el)
                            eff_uw = parse_length(raw_uw, svw, ref=vw, em_base=cur_em) if raw_uw is not None else None
                            eff_uh = parse_length(raw_uh, svh, ref=vh, em_base=cur_em) if raw_uh is not None else None
                            if eff_uw is not None and eff_uh is None:
                                eff_uh = eff_uw * (svh / svw)
                            elif eff_uh is not None and eff_uw is None:
                                eff_uw = eff_uh * (svw / svh)
                            if eff_uw and eff_uh and svw > 0 and svh > 0:
                                use_mat = mat_mul(
                                    use_mat,
                                    (eff_uw / svw, 0.0, 0.0, eff_uh / svh, -svx * (eff_uw / svw), -svy * (eff_uh / svh)),
                                )
                        except ValueError:
                            pass
                    sym_attrs = _merged_attrs(ref_el, cur_attrs)
                    for child in ref_el:
                        _walk(child, sym_attrs, use_mat, next_stack)
                else:
                    _walk(ref_el, cur_attrs, use_mat, next_stack)
                return

    _walk(root, {"opacity": 1.0}, base_mat)
    return {
        "shape_units": shape_units,
        "count": emitted,
        "warnings": warnings,
    }
