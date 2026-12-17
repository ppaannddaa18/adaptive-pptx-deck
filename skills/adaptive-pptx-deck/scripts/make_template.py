"""根据主题 v2 JSON 生成真实 .pptx 母版（960x540pt）。

母版包含：
- 写入主题 XML 的 a:clrScheme 与 a:fontScheme（major=标题字体，minor=正文字体）
- 母版背景色 = theme.colors.bg
- 4 个干净版式：AG Cover / AG Section / AG Content / AG Closing
- 按 theme.decor 在版式层绘制不随页变化的几何装饰（不含图片）

用法：
  python -B scripts/make_template.py --theme swiss-modern
  python -B scripts/make_template.py --all
"""
from __future__ import annotations

import argparse
import copy
import glob
import io
import json
import os
import sys

from lxml import etree
from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Pt

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
THEME_DIR = os.path.join(ROOT, "assets", "themes")
TEMPLATE_DIR = os.path.join(ROOT, "assets", "templates")
if HERE not in sys.path:
    sys.path.insert(0, HERE)

import deckkit  # noqa: E402
import safeio  # noqa: E402

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS = {"a": A_NS}
LAYOUT_NAMES = ("AG Cover", "AG Section", "AG Content", "AG Closing")
W_PT = 960.0
H_PT = 540.0


def _load_theme(name_or_path: str) -> tuple[dict, str]:
    if name_or_path.endswith(".json") or os.sep in name_or_path or (os.altsep and os.altsep in name_or_path):
        path = os.path.abspath(name_or_path)
    else:
        path = os.path.join(THEME_DIR, f"{name_or_path}.json")
    if not os.path.exists(path):
        raise SystemExit(f"主题不存在：{path}")
    with open(path, "r", encoding="utf-8-sig") as fh:
        return json.load(fh), path


def _set_scheme_color(clr_scheme, tag: str, hex_color: str) -> None:
    node = clr_scheme.find(f"a:{tag}", NS)
    if node is None:
        node = etree.SubElement(clr_scheme, f"{{{A_NS}}}{tag}")
    for child in list(node):
        node.remove(child)
    srgb = etree.SubElement(node, f"{{{A_NS}}}srgbClr")
    srgb.set("val", str(hex_color).lstrip("#").upper())


def _set_font_pair(font_node, latin: str, cjk: str) -> None:
    latin_el = font_node.find("a:latin", NS)
    if latin_el is None:
        latin_el = etree.SubElement(font_node, f"{{{A_NS}}}latin")
    latin_el.set("typeface", latin)

    ea_el = font_node.find("a:ea", NS)
    if ea_el is None:
        ea_el = etree.SubElement(font_node, f"{{{A_NS}}}ea")
    ea_el.set("typeface", cjk)

    for script_node in font_node.findall("a:font", NS):
        if script_node.get("script") in ("Hans", "Hant"):
            script_node.set("typeface", cjk)


def _patch_theme_part(prs: Presentation, theme: dict) -> None:
    theme_part = prs.slide_master.part.part_related_by(RT.THEME)
    root = etree.fromstring(theme_part.blob)

    colors = theme["colors"]
    clr_scheme = root.find(".//a:clrScheme", NS)
    if clr_scheme is None:
        raise RuntimeError("模板主题 XML 缺少 a:clrScheme")
    clr_scheme.set("name", theme.get("name", "AG Theme"))

    mapping = {
        "dk1": colors["text"],
        "lt1": colors["bg"],
        "dk2": colors.get("block", colors["accent"]),
        "lt2": colors["panel_hi"],
        "accent1": colors["accent"],
        "accent2": colors["accent2"],
        "accent3": colors.get("accent3", colors["accent2"]),
        "accent4": colors["warn"],
        "accent5": colors["muted"],
        "accent6": colors["dim"],
        "hlink": colors["accent"],
        "folHlink": colors["muted"],
    }
    for slot, hex_val in mapping.items():
        _set_scheme_color(clr_scheme, slot, hex_val)

    fonts = theme["fonts"]
    font_scheme = root.find(".//a:fontScheme", NS)
    if font_scheme is None:
        raise RuntimeError("模板主题 XML 缺少 a:fontScheme")
    font_scheme.set("name", theme.get("name", "AG Fonts"))
    major = font_scheme.find("a:majorFont", NS)
    minor = font_scheme.find("a:minorFont", NS)
    if major is not None:
        _set_font_pair(
            major,
            fonts.get("head_latin") or fonts["latin"],
            fonts.get("head_cjk") or fonts["cjk"],
        )
    if minor is not None:
        _set_font_pair(minor, fonts["latin"], fonts["cjk"])

    theme_part._blob = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True
    )


def _clear_placeholders(layout) -> None:
    for shape in list(layout.placeholders):
        el = shape._element
        parent = el.getparent()
        if parent is not None:
            parent.remove(el)


def _drop_slide(prs: Presentation, slide) -> None:
    sld_ids = prs.slides._sldIdLst
    idx = prs.slides.index(slide)
    sld_id = sld_ids[idx]
    r_id = sld_id.get(qn("r:id"))
    prs.part.drop_rel(r_id)
    sld_ids.remove(sld_id)


def _draw_layout_decor(tmp_slide, layout_name: str, theme: dict) -> None:
    """按 4 套主题方言（swiss/navy/academic/morandi）绘制差异化母版边饰。"""
    c = theme["colors"]
    decor = theme.get("decor") or {}
    dialect = theme.get("dialect") or decor.get("style", "swiss")
    hair = float(theme.get("geometry", {}).get("hairline", 0.75))

    # 门面页（Cover / Section / Closing）保留纯净画布，由各主题方言自主构图，避免模板边框味
    if layout_name != "AG Content":
        return

    if dialect == "swiss":
        # 瑞士国际主义：极简 4pt 朱红通栏顶条（紧贴左侧 0-2.7pt 进度轨），零外框、零折角
        deckkit.add_rect(
            tmp_slide, (3, 0, W_PT - 3, 4.0), theme,
            fill=c["accent"], name="decor_topbar",
        )
        deckkit.add_line(
            tmp_slide, (48, 502), (W_PT - 48, 502), theme,
            color=c["hair"], width=hair, name="decor_footline",
        )
    elif dialect == "navy":
        # 深蓝鎏金：顶边 2pt 鎏金渐变光带 + 四角微缩金色 L 标尺（取消笨重封闭外框）
        deckkit.add_rect(
            tmp_slide, (3, 0, W_PT - 3, 2.0), theme,
            gradient={"angle": 0, "stops": [(0.0, c["accent"], 0.95), (0.65, c["accent"], 0.45), (1.0, c["accent2"], 0.15)]},
            name="decor_topbar",
        )
        tlen = 14
        deckkit.add_line(tmp_slide, (W_PT - 24 - tlen, 18), (W_PT - 24, 18), theme,
                         color=c["accent"], width=1.1, name="decor_tick_tr_h")
        deckkit.add_line(tmp_slide, (W_PT - 24, 18), (W_PT - 24, 18 + tlen), theme,
                         color=c["accent"], width=1.1, name="decor_tick_tr_v")
        deckkit.add_line(tmp_slide, (24, H_PT - 18), (24 + tlen, H_PT - 18), theme,
                         color=c["accent"], width=1.1, name="decor_tick_bl_h")
        deckkit.add_line(tmp_slide, (24, H_PT - 18 - tlen), (24, H_PT - 18), theme,
                         color=c["accent"], width=1.1, name="decor_tick_bl_v")
        deckkit.add_line(
            tmp_slide, (48, 502), (W_PT - 48, 502), theme,
            color=c["hair"], width=hair, name="decor_footline",
        )
    elif dialect == "academic":
        # 牛津学术专著：经典书刊“粗+细”双页眉线 + 底部页脚细线，纯纸面无套框
        deckkit.add_rect(
            tmp_slide, (48, 14, W_PT - 96, 1.8), theme,
            fill=c["accent"], name="decor_topbar",
        )
        deckkit.add_line(
            tmp_slide, (48, 18.5), (W_PT - 48, 18.5), theme,
            color=c["accent"], width=0.5, name="decor_topbar2",
        )
        deckkit.add_line(
            tmp_slide, (48, 502), (W_PT - 48, 502), theme,
            color=c["hair"], width=hair, name="decor_footline",
        )
    else:
        # 莫兰迪艺术杂志：无顶条、无边框，仅右上角一点柔和粉蓝渐变小色韵 + 极淡页脚线
        deckkit.add_rect(
            tmp_slide, (W_PT - 110, 18, 62, 5.5), theme,
            gradient={"angle": 0, "stops": [(0.0, c["grad_from"], 0.78), (1.0, c["grad_to"], 0.78)]},
            radius=2.75, name="decor_accent_wash",
        )
        deckkit.add_line(
            tmp_slide, (48, 502), (W_PT - 48, 502), theme,
            color=c["hair"], width=0.6, name="decor_footline",
        )


def _copy_shapes_to_layout(tmp_slide, layout) -> None:
    sp_tree = layout.shapes._spTree
    next_id = 100
    for shape in tmp_slide.shapes:
        el = copy.deepcopy(shape._element)
        for cnv in el.iter(qn("p:cNvPr")):
            cnv.set("id", str(next_id))
            next_id += 1
        sp_tree.append(el)


def build_template(theme_name: str, out_path: str | None = None) -> str:
    theme, theme_path = _load_theme(theme_name)
    if out_path is None:
        rel_tpl = theme.get("template") or f"../templates/{theme['name']}.pptx"
        out_path = os.path.normpath(os.path.join(os.path.dirname(theme_path), rel_tpl))
    out_abs = os.path.abspath(out_path)
    os.makedirs(os.path.dirname(out_abs), exist_ok=True)

    ref_size = theme.get("reference_size")
    if isinstance(ref_size, (list, tuple)) and len(ref_size) == 2:
        w_pt, h_pt = float(ref_size[0]), float(ref_size[1])
    else:
        w_pt, h_pt = W_PT, H_PT

    prs = Presentation()
    prs.slide_width = Pt(w_pt)
    prs.slide_height = Pt(h_pt)

    _patch_theme_part(prs, theme)
    deckkit.set_slide_bg(prs.slide_master, theme["colors"]["bg"])

    # 保留 4 个版式并改名、清空占位符，其余移除
    for layout in list(prs.slide_layouts)[4:]:
        prs.slide_layouts.remove(layout)
    for layout, name in zip(prs.slide_layouts, LAYOUT_NAMES):
        layout.name = name
        _clear_placeholders(layout)
        tmp_slide = prs.slides.add_slide(layout)
        _clear_placeholders(tmp_slide)
        _draw_layout_decor(tmp_slide, name, theme)
        _copy_shapes_to_layout(tmp_slide, layout)
        _drop_slide(prs, tmp_slide)

    buf = io.BytesIO()
    prs.save(buf)
    data = buf.getvalue()

    # 先内存自检通过，再原子覆盖目标文件（遵守红线 1）
    verify_template(io.BytesIO(data), theme)
    safeio.commit_files({out_abs: data}, backup_suffix=None)
    return out_abs


def verify_template(pptx_source, theme: dict) -> None:
    prs = Presentation(pptx_source)
    names = [l.name for l in prs.slide_layouts]
    if names != list(LAYOUT_NAMES):
        raise RuntimeError(f"母版版式名不匹配：期望 {list(LAYOUT_NAMES)}，实际 {names}")
    if len(prs.slides) != 0:
        raise RuntimeError(f"母版不应保留临时 slide，实际 {len(prs.slides)} 页")

    theme_part = prs.slide_master.part.part_related_by(RT.THEME)
    root = etree.fromstring(theme_part.blob)
    acc1 = root.find(".//a:clrScheme/a:accent1/a:srgbClr", NS)
    expected_acc1 = theme["colors"]["accent"].lstrip("#").upper()
    if acc1 is None or acc1.get("val") != expected_acc1:
        raise RuntimeError(f"accent1 不匹配：期望 {expected_acc1}，实际 {acc1.get('val') if acc1 is not None else None}")

    major_ea = root.find(".//a:fontScheme/a:majorFont/a:ea", NS)
    expected_ea = theme["fonts"].get("head_cjk") or theme["fonts"]["cjk"]
    if major_ea is None or major_ea.get("typeface") != expected_ea:
        raise RuntimeError(f"majorFont/ea 不匹配：期望 {expected_ea}，实际 {major_ea.get('typeface') if major_ea is not None else None}")


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="生成主题 v2 的 .pptx 母版")
    ap.add_argument("--theme", help="主题名或 JSON 路径")
    ap.add_argument("--all", action="store_true", help="生成 assets/themes 下全部主题的母版")
    ap.add_argument("--out", help="单主题输出路径（可选）")
    args = ap.parse_args(argv)

    if not args.all and not args.theme:
        ap.print_help(sys.stderr)
        return 2
    if args.all and args.out:
        print("[fail] --all 不能与 --out 同用", file=sys.stderr)
        return 2

    targets = (
        sorted(os.path.splitext(os.path.basename(p))[0] for p in glob.glob(os.path.join(THEME_DIR, "*.json")))
        if args.all else [args.theme]
    )
    for t in targets:
        try:
            out = build_template(t, args.out)
            print(f"[ok] {t} -> {out}")
        except Exception as exc:
            print(f"[fail] {t}: {type(exc).__name__}: {exc}", file=sys.stderr)
            return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
