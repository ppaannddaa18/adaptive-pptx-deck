"""PowerPoint 原生可编辑图表工厂（python-pptx + OOXML 精细美化）。

与 ``chart_kit.py`` 共用同一套 ``brief.json`` 图表 spec 与严格数据校验规则，
但输出的是 PowerPoint 原生 ``GraphicFrame`` 数据图表（内嵌工作表，支持在
PowerPoint 中右键「编辑数据」直接修改数值、系列与样式）。

回退策略：
- 默认所有支持的图表类型走原生渲染；
- 当 spec 声明 ``"render": "png"``、顶层 brief 声明 ``"chart_render": "png"``，
  或使用原生图表难以优雅表达的高级统计修饰（如 ``band`` 区间阴影带）且未显式
  强制 ``"render": "native"`` 时，自动交回 ``chart_kit.py`` 渲染 200dpi 透明 PNG。
"""
from __future__ import annotations

import math
import re
from typing import Any

from lxml import etree
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import (
    XL_AXIS_CROSSES,
    XL_CHART_TYPE,
    XL_LABEL_POSITION,
    XL_LEGEND_POSITION,
    XL_MARKER_STYLE,
    XL_TICK_LABEL_POSITION,
    XL_TICK_MARK,
)
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

import chart_kit
import deckkit
import ooxml_utils

NATIVE_CHART_TYPES: dict[str, XL_CHART_TYPE] = {
    "line": XL_CHART_TYPE.LINE_MARKERS,
    "bar": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "grouped": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "stacked": XL_CHART_TYPE.COLUMN_STACKED,
    "hbar": XL_CHART_TYPE.BAR_CLUSTERED,
    "hbar_stacked": XL_CHART_TYPE.BAR_STACKED,
    "area": XL_CHART_TYPE.AREA,
    "pie": XL_CHART_TYPE.PIE,
    "doughnut": XL_CHART_TYPE.DOUGHNUT,
}

PIE_LIKE_TYPES = frozenset({"pie", "doughnut"})


def should_use_native(spec: dict[str, Any], brief: dict[str, Any] | None = None) -> tuple[bool, str]:
    """判定某张图表是否走原生可编辑图表，返回 ``(use_native, reason)``。"""
    if not isinstance(spec, dict):
        return True, "default"
    kind = str(spec.get("type", "line")).strip().lower()
    if kind in PIE_LIKE_TYPES or kind in ("area", "hbar_stacked"):
        # 仅原生图表引擎支持的扩展类型；若用户同时传了 band 或显式 png，打印明确提示而非静默忽略
        if spec.get("band"):
            print(f"[warn] 原生专属图表类型 {kind!r} 不支持参考区间带 band，已忽略 band 参数")
        if str(spec.get("render") or "").strip().lower() == "png":
            print(f"[warn] 图表类型 {kind!r} 仅支持原生渲染，已忽略 render='png'")
        return True, "native_only_type"

    explicit = spec.get("render")
    if explicit is not None:
        mode = str(explicit).strip().lower()
        if mode == "png":
            return False, "explicit_png"
        if mode == "native":
            return True, "explicit_native"

    top_mode = str((brief or {}).get("chart_render") or "native").strip().lower()
    if top_mode == "png":
        return False, "brief_png"

    # band（参考区间带）目前仅 matplotlib 渲染器原生支持；未强制 native 时优雅回退 PNG
    if spec.get("band"):
        return False, "band_fallback_png"

    if kind not in NATIVE_CHART_TYPES:
        return False, "unsupported_native_type"
    return True, "default_native"


def _hex(value: str, fallback: str = "1F1F1F") -> str:
    return ooxml_utils.normalize_hex(value, fallback=fallback)


def _blend_hex(hex_a: str, hex_b: str, t: float) -> str:
    a, b = _hex(hex_a), _hex(hex_b)
    ra, ga, ba = int(a[0:2], 16), int(a[2:4], 16), int(a[4:6], 16)
    rb, gb, bb = int(b[0:2], 16), int(b[2:4], 16), int(b[4:6], 16)
    r = int(round(ra + (rb - ra) * t))
    g = int(round(ga + (gb - ga) * t))
    bl = int(round(ba + (bb - ba) * t))
    return f"{max(0, min(255, r)):02X}{max(0, min(255, g)):02X}{max(0, min(255, bl)):02X}"


def _palette(theme: dict[str, Any]) -> list[str]:
    c = theme.get("colors") or {}
    bg = _hex(c.get("panel") or c.get("bg") or "FFFFFF")
    base = [
        _hex(c.get("accent"), "E63B2E"),
        _hex(c.get("accent2"), "1F1F1F"),
        _hex(c.get("accent3"), "F2A93B"),
        _hex(c.get("muted"), "55524D"),
        _hex(c.get("warn"), "B92B1F"),
    ]
    # 扩展柔和色阶以适配 6–10 切片的饼图/环形图
    extra = [
        _blend_hex(base[0], bg, 0.35),
        _blend_hex(base[1], bg, 0.35),
        _blend_hex(base[2], bg, 0.35),
        _blend_hex(base[0], base[2], 0.5),
        _blend_hex(base[1], base[0], 0.5),
    ]
    out: list[str] = []
    for col in base + extra:
        if col not in out:
            out.append(col)
    return out


def _fonts(theme: dict[str, Any]) -> tuple[str, str]:
    f = theme.get("fonts") or {}
    latin = f.get("latin") or "Arial"
    cjk = f.get("cjk") or "Noto Sans SC"
    return latin, cjk


# ECMA-376 dml-chart.xsd 子元素合法顺序表
_CHART_SPACE_SEQ = (
    "c:date1904", "c:lang", "c:roundedCorners",
    "{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent",
    "c:style", "c:clrMapOvr", "c:pivotSource", "c:protection",
    "c:chart", "c:spPr", "c:txPr", "c:externalData",
    "c:printSettings", "c:userShapes", "c:extLst",
)
_PLOT_AREA_SEQ = (
    "c:layout",
    "c:areaChart", "c:area3DChart", "c:lineChart", "c:line3DChart",
    "c:stockChart", "c:radarChart", "c:scatterChart", "c:pieChart",
    "c:pie3DChart", "c:doughnutChart", "c:barChart", "c:bar3DChart",
    "c:ofPieChart", "c:surfaceChart", "c:surface3DChart", "c:bubbleChart",
    "c:valAx", "c:catAx", "c:dateAx", "c:serAx", "c:dTable", "c:spPr", "c:extLst",
)
_AXIS_SEQ = (
    "c:axId", "c:scaling", "c:delete", "c:axPos",
    "c:majorGridlines", "c:minorGridlines", "c:title", "c:numFmt",
    "c:majorTickMark", "c:minorTickMark", "c:tickLblPos",
    "c:spPr", "c:txPr", "c:crossAx", "c:crosses", "c:crossesAt",
    "c:auto", "c:lblAlgn", "c:lblOffset", "c:tickLblSkip", "c:tickMarkSkip",
    "c:noMultiLvlLbl", "c:crossBetween", "c:majorUnit", "c:minorUnit",
    "c:dispUnits", "c:extLst",
)
_DLBLS_SEQ = (
    "c:dLbl", "c:delete", "c:numFmt", "c:spPr", "c:txPr", "c:dLblPos",
    "c:showLegendKey", "c:showVal", "c:showCatName", "c:showSerName",
    "c:showPercent", "c:showBubbleSize", "c:separator",
    "c:showLeaderLines", "c:leaderLines", "c:extLst",
)
_DLBL_SEQ = (
    "c:idx", "c:layout", "c:tx", "c:numFmt", "c:spPr", "c:txPr", "c:dLblPos",
    "c:showLegendKey", "c:showVal", "c:showCatName", "c:showSerName",
    "c:showPercent", "c:showBubbleSize", "c:separator", "c:extLst",
)
_LEGEND_SEQ = (
    "c:legendPos", "c:legendEntry", "c:layout", "c:overlay",
    "c:spPr", "c:txPr", "c:extLst",
)
_DOUGHNUT_SEQ = (
    "c:varyColors", "c:ser", "c:dLbls", "c:firstSliceAng", "c:holeSize", "c:extLst",
)


def _seq_for_parent(parent_el) -> tuple[str, ...] | None:
    local = parent_el.tag.rsplit("}", 1)[-1]
    if local == "chartSpace":
        return _CHART_SPACE_SEQ
    if local == "plotArea":
        return _PLOT_AREA_SEQ
    if local in ("catAx", "valAx", "dateAx", "serAx"):
        return _AXIS_SEQ
    if local == "dLbls":
        return _DLBLS_SEQ
    if local == "dLbl":
        return _DLBL_SEQ
    if local == "legend":
        return _LEGEND_SEQ
    if local == "doughnutChart":
        return _DOUGHNUT_SEQ
    return None


def _place_child(parent_el, child_el) -> None:
    seq = _seq_for_parent(parent_el)
    if seq is not None:
        deckkit.insert_ooxml_ordered(parent_el, child_el, seq)
    elif child_el.getparent() is not parent_el:
        parent_el.append(child_el)


def _excel_num_format(value_format: str | None, unit: str, values: list[Any]) -> str:
    """把 Python ``value_format`` + ``unit`` 映射为 Excel 数字格式串。

    注意：Excel 中裸 ``%`` 会把数值乘以 100，因此 ``unit`` 与字面量后缀必须加双引号
    （例如 ``0.0"%"``），保证 18.6 显示为 ``18.6%`` 而非 ``1860.0%``。
    """
    fmt = str(value_format or "").strip()
    unit_esc = str(unit or "").replace('"', '""')
    unit_suffix = f'"{unit_esc}"' if unit_esc else ""

    if fmt:
        m_pct = re.fullmatch(r"([^{}]*)\{(?:0)?:([+])?(,)?(?:\.(\d+))?%\}([^{}]*)", fmt)
        if m_pct:
            pre, plus, comma, dec_s, suf = m_pct.groups()
            dec = int(dec_s) if dec_s is not None else 0
            int_part = "#,##0" if comma else "0"
            base = (int_part if dec == 0 else f"{int_part}.{'0' * dec}") + "%"
            pre_q = f'"{pre.replace(chr(34), chr(34)*2)}"' if pre else ""
            suf_q = f'"{suf.replace(chr(34), chr(34)*2)}"' if suf else ""
            tail = suf_q + unit_suffix
            if plus:
                return f"{pre_q}+{base}{tail};{pre_q}-{base}{tail};{pre_q}{base}{tail}"
            return f"{pre_q}{base}{tail}"
        m_num = re.fullmatch(r"([^{}]*)\{(?:0)?:([+])?(0)?(\d+)?(,)?(?:\.(\d+))?([fFgGd])\}([^{}]*)", fmt)
        if m_num:
            pre, plus, zero_pad, width_s, comma, dec_s, spec_ch, suf = m_num.groups()
            spec_low = spec_ch.lower()
            pre_q = f'"{pre.replace(chr(34), chr(34)*2)}"' if pre else ""
            suf_q = f'"{suf.replace(chr(34), chr(34)*2)}"' if suf else ""
            tail = suf_q + unit_suffix
            if spec_low == "g":
                base = "#,##0.##" if comma else "General"
            elif spec_low == "f" and dec_s is None:
                base = "#,##0.00" if comma else "0.00"
            elif spec_low == "d" and zero_pad and width_s and not comma:
                base = "0" * max(1, int(width_s))
            else:
                dec = int(dec_s) if dec_s is not None else 0
                int_part = "#,##0" if comma else "0"
                base = int_part if dec == 0 else f"{int_part}.{'0' * dec}"
            if plus:
                zero_base = "0" if base == "General" else base
                return f"{pre_q}+{base}{tail};{pre_q}-{base}{tail};{pre_q}{zero_base}{tail}"
            return f"{pre_q}{base}{tail}"

    nums = [float(v) for v in values if isinstance(v, (int, float)) and not isinstance(v, bool) and math.isfinite(float(v))]
    all_int = bool(nums) and all(abs(v - round(v)) < 1e-6 for v in nums)
    if unit_suffix:
        return ("#,##0" if all_int else "0.#") + unit_suffix
    return "#,##0" if all_int else "General"


def _set_no_fill_no_line(parent_el) -> None:
    sp_pr = parent_el.find(qn("c:spPr"))
    if sp_pr is None:
        sp_pr = etree.Element(qn("c:spPr"))
    for child in list(sp_pr):
        sp_pr.remove(child)
    etree.SubElement(sp_pr, qn("a:noFill"))
    ln = etree.SubElement(sp_pr, qn("a:ln"))
    etree.SubElement(ln, qn("a:noFill"))
    _place_child(parent_el, sp_pr)


def _set_line_sppr(parent_el, color_hex: str, width_pt: float = 0.65, alpha: float = 1.0) -> None:
    sp_pr = parent_el.find(qn("c:spPr"))
    if sp_pr is None:
        sp_pr = etree.Element(qn("c:spPr"))
    for child in list(sp_pr):
        sp_pr.remove(child)
    ln = etree.SubElement(sp_pr, qn("a:ln"))
    ln.set("w", str(int(round(width_pt * 12700))))
    sf = etree.SubElement(ln, qn("a:solidFill"))
    clr = etree.SubElement(sf, qn("a:srgbClr"))
    clr.set("val", _hex(color_hex))
    if alpha < 0.999:
        al = etree.SubElement(clr, qn("a:alpha"))
        al.set("val", str(int(round(max(0.0, min(1.0, alpha)) * 100000))))
    _place_child(parent_el, sp_pr)


def _set_txpr(parent_el, latin: str, cjk: str, size_pt: float, color_hex: str,
              *, bold: bool = False, rot_deg: float = 0.0) -> None:
    """在图表元素上写入带显式 ``<a:ea>`` 东亚字体的 ``<c:txPr>``，并严格按 Schema 顺序插入。"""
    old = parent_el.find(qn("c:txPr"))
    if old is not None:
        parent_el.remove(old)
    tx_pr = etree.Element(qn("c:txPr"))
    body_pr = etree.SubElement(tx_pr, qn("a:bodyPr"))
    if abs(rot_deg) > 1e-3:
        # SVG/matplotlib 逆时针为正；OOXML 顺时针为正
        body_pr.set("rot", str(int(round(-rot_deg * 60000))))
    etree.SubElement(tx_pr, qn("a:lstStyle"))
    p = etree.SubElement(tx_pr, qn("a:p"))
    p_pr = etree.SubElement(p, qn("a:pPr"))
    def_rpr = etree.SubElement(p_pr, qn("a:defRPr"))
    def_rpr.set("sz", str(int(round(size_pt * 100))))
    def_rpr.set("b", "1" if bold else "0")
    sf = etree.SubElement(def_rpr, qn("a:solidFill"))
    clr = etree.SubElement(sf, qn("a:srgbClr"))
    clr.set("val", _hex(color_hex))
    lat_el = etree.SubElement(def_rpr, qn("a:latin"))
    lat_el.set("typeface", latin)
    ea_el = etree.SubElement(def_rpr, qn("a:ea"))
    ea_el.set("typeface", cjk)
    end_rpr = etree.SubElement(p, qn("a:endParaRPr"))
    end_rpr.set("lang", "zh-CN")
    _place_child(parent_el, tx_pr)


def _style_axis_title(axis, text: str, latin: str, cjk: str, size_pt: float, color_hex: str) -> None:
    axis.has_title = True
    tf = axis.axis_title.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = str(text)
    deckkit.set_run_font(run, latin=latin, cjk=cjk, size=size_pt, color=color_hex, bold=False)


def _style_chart_space(chart, latin: str, cjk: str, muted_hex: str) -> None:
    cs = chart._chartSpace
    # 严格按 CT_ChartSpace 顺序（date1904 -> lang -> roundedCorners -> chart -> spPr -> txPr -> externalData）
    lang = cs.find(qn("c:lang"))
    if lang is None:
        lang = etree.Element(qn("c:lang"))
    lang.set("val", "zh-CN")
    _place_child(cs, lang)

    rc = cs.find(qn("c:roundedCorners"))
    if rc is None:
        rc = etree.Element(qn("c:roundedCorners"))
    rc.set("val", "0")
    _place_child(cs, rc)

    _set_no_fill_no_line(cs)
    plot_area = cs.find(qn("c:chart")).find(qn("c:plotArea"))
    if plot_area is not None:
        _set_no_fill_no_line(plot_area)
    _set_txpr(cs, latin, cjk, 8.5, muted_hex)


def add_native_chart(
    slide,
    box: tuple[float, float, float, float],
    spec: dict[str, Any],
    theme: dict[str, Any],
    *,
    name: str = "c_fig",
    scale: float = 1.0,
):
    """在幻灯片上插入原生可编辑数据图表，返回 ``GraphicFrame`` 形状对象。

    数据非法（类型不支持、空 series、长度不等、全 null、饼图无正值）抛 ``ValueError``，
    与 ``chart_kit.render`` 保持一致的降级契约。
    """
    if not isinstance(spec, dict):
        raise ValueError(f"图表 spec 应为对象，实际是 {type(spec).__name__}")
    kind = str(spec.get("type", "line")).strip().lower()
    if kind not in NATIVE_CHART_TYPES:
        raise ValueError(f"原生图表不支持的类型：{kind}（可用 {sorted(NATIVE_CHART_TYPES)}）")

    raw_cats = spec.get("categories")
    if raw_cats is None:
        raw_cats = []
    if not isinstance(raw_cats, (list, tuple)):
        raise ValueError(f"图表 spec.categories 应为列表，实际是 {type(raw_cats).__name__}")
    cats = [str(item) for item in raw_cats]
    series_list = chart_kit._validate_series(spec, len(cats))

    all_vals = [v for s in series_list for v in s["values"]]
    if kind in PIE_LIKE_TYPES:
        pos_vals = [float(v) for v in series_list[0]["values"] if v is not None and float(v) > 0]
        if not pos_vals:
            raise ValueError(f"图表 {kind} 首个 series 必须包含正数值")
        series_to_plot = [series_list[0]]
    else:
        series_to_plot = series_list

    # 在 add_chart 落盘前预校验 hole_size 与 x_rotation，避免报错后在幻灯片留下孤儿图表和嵌入 xlsx
    hole_val = 58
    if kind == "doughnut":
        raw_hole = spec.get("hole_size", 58)
        if raw_hole is None:
            raw_hole = 58
        if isinstance(raw_hole, bool):
            raise ValueError(f"doughnut hole_size 不能为布尔值：{raw_hole!r}")
        try:
            hole_val = max(10, min(90, int(raw_hole)))
        except (TypeError, ValueError) as exc:
            raise ValueError(f"doughnut hole_size 非法：{raw_hole!r}") from exc

    x_rot = 0.0
    if kind not in PIE_LIKE_TYPES and kind not in ("hbar", "hbar_stacked"):
        raw_rot = spec.get("x_rotation")
        if raw_rot is not None:
            if isinstance(raw_rot, bool):
                raise ValueError(f"x_rotation 不能为布尔值：{raw_rot!r}")
            try:
                x_rot = float(raw_rot)
            except (TypeError, ValueError) as exc:
                raise ValueError(f"x_rotation 非法：{raw_rot!r}") from exc
            if not math.isfinite(x_rot):
                raise ValueError(f"x_rotation 必须是有限数值：{raw_rot!r}")
            x_rot = max(-90.0, min(90.0, x_rot))

    chart_data = CategoryChartData()
    chart_data.categories = cats
    for idx, s in enumerate(series_to_plot):
        s_name = str(s.get("name") or f"系列{idx + 1}")
        cleaned = [None if v is None else float(v) for v in s["values"]]
        chart_data.add_series(s_name, cleaned)

    x, y, w, h = box
    xl_type = NATIVE_CHART_TYPES[kind]
    gf = slide.shapes.add_chart(
        xl_type,
        deckkit.pt(x),
        deckkit.pt(y),
        deckkit.pt(w),
        deckkit.pt(h),
        chart_data,
    )
    gf.name = name

    chart = gf.chart
    chart.has_title = False
    c = theme.get("colors") or {}
    colors = _palette(theme)
    latin, cjk = _fonts(theme)
    text_hex = _hex(c.get("text"), "141414")
    muted_hex = _hex(c.get("muted"), "55524D")
    hair_hex = _hex(c.get("hair"), "DDD7CD")
    panel_hex = _hex(c.get("panel") or c.get("bg"), "FFFFFF")
    eff_scale = max(0.75, min(1.5, float(scale or 1.0)))
    tick_sz = round(8.5 * eff_scale, 1)
    lbl_sz = round(8.2 * eff_scale, 1)
    leg_sz = round(8.5 * eff_scale, 1)

    _style_chart_space(chart, latin, cjk, muted_hex)

    unit = "" if spec.get("unit") in (None, "") else str(spec["unit"])
    num_fmt = _excel_num_format(spec.get("value_format"), unit, all_vals)
    show_labels = bool(spec.get("labels", False))

    plot = chart.plots[0]
    plot.vary_by_categories = kind in PIE_LIKE_TYPES

    if kind in ("bar", "grouped", "stacked", "hbar", "hbar_stacked"):
        plot.gap_width = 75 if len(series_to_plot) == 1 else 85
        if kind in ("grouped", "bar", "hbar") and len(series_to_plot) > 1:
            plot.overlap = -15
        elif kind in ("stacked", "hbar_stacked"):
            plot.overlap = 100

    if kind == "doughnut":
        plot_el = plot._element
        hole = plot_el.find(qn("c:holeSize"))
        if hole is None:
            hole = etree.Element(qn("c:holeSize"))
        hole.set("val", str(hole_val))
        _place_child(plot_el, hole)

    # 系列着色与线条/标记样式
    for i, ser in enumerate(plot.series):
        col_hex = colors[i % len(colors)]
        if kind == "line":
            ser.smooth = bool(spec.get("smooth", False))
            ser.format.line.color.rgb = RGBColor.from_string(col_hex)
            ser.format.line.width = Pt((2.2 if i == 0 else 1.7) * eff_scale)
            ser.marker.style = XL_MARKER_STYLE.CIRCLE
            ser.marker.size = max(5, int(round(6 * eff_scale)))
            ser.marker.format.fill.solid()
            ser.marker.format.fill.fore_color.rgb = RGBColor.from_string(col_hex)
            ser.marker.format.line.color.rgb = RGBColor.from_string(panel_hex)
            ser.marker.format.line.width = Pt(1.0)
        elif kind == "area":
            ser.format.fill.solid()
            ser.format.fill.fore_color.rgb = RGBColor.from_string(col_hex)
            # 面积图加适度透明以防多系列遮挡
            srgb = ser._element.find(".//" + qn("a:solidFill") + "/" + qn("a:srgbClr"))
            if srgb is not None:
                al = etree.SubElement(srgb, qn("a:alpha"))
                al.set("val", "78000" if i == 0 else "60000")
            ser.format.line.color.rgb = RGBColor.from_string(col_hex)
            ser.format.line.width = Pt(1.6 * eff_scale)
        elif kind in PIE_LIKE_TYPES:
            for pt_idx in range(len(cats)):
                pt_col = colors[pt_idx % len(colors)]
                point = ser.points[pt_idx]
                point.format.fill.solid()
                point.format.fill.fore_color.rgb = RGBColor.from_string(pt_col)
                point.format.line.color.rgb = RGBColor.from_string(panel_hex)
                point.format.line.width = Pt(1.2)
        else:
            ser.format.fill.solid()
            ser.format.fill.fore_color.rgb = RGBColor.from_string(col_hex)
            ser.format.line.fill.background()

    # 坐标轴（非饼图/环形图）
    if kind not in PIE_LIKE_TYPES:
        has_neg = any(
            isinstance(v, (int, float)) and not isinstance(v, bool) and float(v) < 0
            for v in all_vals
        )
        cat_ax = chart.category_axis
        val_ax = chart.value_axis

        cat_ax.has_major_gridlines = False
        cat_ax.major_tick_mark = XL_TICK_MARK.NONE
        cat_ax.tick_label_position = XL_TICK_LABEL_POSITION.LOW if has_neg else XL_TICK_LABEL_POSITION.NEXT_TO_AXIS
        if kind in ("hbar", "hbar_stacked"):
            scaling = cat_ax._element.find(qn("c:scaling"))
            if scaling is None:
                scaling = etree.Element(qn("c:scaling"))
                _place_child(cat_ax._element, scaling)
            orient = scaling.find(qn("c:orientation"))
            if orient is None:
                orient = etree.SubElement(scaling, qn("c:orientation"))
            orient.set("val", "maxMin")
            # 反转条形图分类轴时必须把 catAx 的 <c:crosses> 设为 max，避免数值轴跑到顶部与图例碰撞
            crosses_el = cat_ax._element.find(qn("c:crosses"))
            if crosses_el is None:
                crosses_el = etree.Element(qn("c:crosses"))
            crosses_el.set("val", "max")
            _place_child(cat_ax._element, crosses_el)
        _set_line_sppr(cat_ax._element, hair_hex, width_pt=0.75, alpha=0.9)
        _set_txpr(cat_ax._element, latin, cjk, tick_sz, muted_hex, rot_deg=x_rot)

        val_ax.has_major_gridlines = True
        val_ax.major_tick_mark = XL_TICK_MARK.NONE
        val_ax.tick_labels.number_format = num_fmt
        val_ax.tick_labels.number_format_is_linked = False
        # 隐藏数值轴竖线，只给真实的 <c:majorGridlines> 写柔和网格线
        _set_no_fill_no_line(val_ax._element)
        mg_el = val_ax._element.find(qn("c:majorGridlines"))
        if mg_el is not None:
            _set_line_sppr(mg_el, hair_hex, width_pt=0.65, alpha=0.65)
        _set_txpr(val_ax._element, latin, cjk, tick_sz, muted_hex)

        # 横向条形图（hbar / hbar_stacked）的分类轴是纵轴 (Y)、数值轴是横轴 (X)
        if kind in ("hbar", "hbar_stacked"):
            if spec.get("y_label"):
                _style_axis_title(cat_ax, spec["y_label"], latin, cjk, tick_sz, muted_hex)
            if spec.get("x_label"):
                _style_axis_title(val_ax, spec["x_label"], latin, cjk, tick_sz, muted_hex)
        else:
            if spec.get("x_label"):
                _style_axis_title(cat_ax, spec["x_label"], latin, cjk, tick_sz, muted_hex)
            if spec.get("y_label"):
                _style_axis_title(val_ax, spec["y_label"], latin, cjk, tick_sz, muted_hex)

    # 数据标签
    if show_labels:
        plot.has_data_labels = True
        dl = plot.data_labels
        dl.show_value = True
        dl.show_category_name = kind in PIE_LIKE_TYPES and bool(spec.get("show_category_labels", False))
        dl.show_percentage = kind in PIE_LIKE_TYPES and bool(spec.get("show_percent", False))
        dl.show_series_name = False
        dl.number_format = num_fmt
        dl.number_format_is_linked = False
        if kind == "line":
            dl.position = XL_LABEL_POSITION.ABOVE
        elif kind in ("bar", "grouped", "hbar"):
            dl.position = XL_LABEL_POSITION.OUTSIDE_END
        elif kind in ("stacked", "hbar_stacked"):
            dl.position = XL_LABEL_POSITION.CENTER
        elif kind == "pie":
            dl.position = XL_LABEL_POSITION.OUTSIDE_END
        lbl_col = text_hex
        if kind in ("stacked", "hbar_stacked"):
            lbl_col = deckkit.contrast_fg(colors[0], theme)
        _set_txpr(dl._element, latin, cjk, lbl_sz, lbl_col, bold=(kind in PIE_LIKE_TYPES))
        if kind in ("stacked", "hbar_stacked") and len(plot.series) > 1:
            # 堆叠图各系列颜色深浅不同：逐系列写入高对比反色 <c:dLbls>
            for s_idx, ser in enumerate(plot.series):
                s_col = colors[s_idx % len(colors)]
                s_fg = deckkit.contrast_fg(s_col, theme)
                ser.has_data_labels = True
                sdl = ser.data_labels
                sdl.show_value = True
                sdl.show_category_name = False
                sdl.show_series_name = False
                sdl.show_percentage = False
                sdl.number_format = num_fmt
                sdl.number_format_is_linked = False
                sdl.position = XL_LABEL_POSITION.CENTER
                _set_txpr(sdl._element, latin, cjk, lbl_sz, s_fg, bold=False)
        if kind == "doughnut":
            # 环形图数据标签落在色环内部：逐切片按亮度反色，并显式写入各 show* 标志
            # （OOXML 中 <c:dLbl> 缺省 show* 时 PowerPoint 会回显系列名/类别名/图例键）。
            dlbls_el = dl._element
            show_cat = "1" if bool(spec.get("show_category_labels", False)) else "0"
            show_pct = "1" if bool(spec.get("show_percent", False)) else "0"
            for pt_idx in range(len(cats)):
                pt_col = colors[pt_idx % len(colors)]
                pt_fg = deckkit.contrast_fg(pt_col, theme)
                dlbl = etree.Element(qn("c:dLbl"))
                idx_el = etree.SubElement(dlbl, qn("c:idx"))
                idx_el.set("val", str(pt_idx))
                nf_el = etree.SubElement(dlbl, qn("c:numFmt"))
                nf_el.set("formatCode", num_fmt)
                nf_el.set("sourceLinked", "0")
                _set_txpr(dlbl, latin, cjk, lbl_sz, pt_fg, bold=True)
                for tag_name, val in (
                    ("c:showLegendKey", "0"),
                    ("c:showVal", "1"),
                    ("c:showCatName", show_cat),
                    ("c:showSerName", "0"),
                    ("c:showPercent", show_pct),
                    ("c:showBubbleSize", "0"),
                ):
                    flag = etree.SubElement(dlbl, qn(tag_name))
                    flag.set("val", val)
                dlbls_el.insert(pt_idx, dlbl)

    # 图例
    has_legend = (len(series_to_plot) > 1 or kind in PIE_LIKE_TYPES) and bool(spec.get("legend", True))
    chart.has_legend = has_legend
    if has_legend:
        chart.legend.position = XL_LEGEND_POSITION.RIGHT if kind in PIE_LIKE_TYPES else XL_LEGEND_POSITION.TOP
        # include_in_layout=True 对应 OOXML <c:overlay val="0"/>，为绘图区留出独立空间避免重叠
        chart.legend.include_in_layout = True
        leg_el = chart.legend._element
        ov = leg_el.find(qn("c:overlay"))
        if ov is None:
            ov = etree.Element(qn("c:overlay"))
        ov.set("val", "0")
        _place_child(leg_el, ov)
        _set_no_fill_no_line(leg_el)
        _set_txpr(leg_el, latin, cjk, leg_sz, muted_hex)

    return gf
