"""从现有 .pptx 提取主题：页面尺寸、主题色、字体，转成本技能的 theme.json。

这是「套用公司模板」的入口：模板的版式千差万别，但配色和字体是稳定的，
先提取成 token，再用本技能的版式原型绘制，避免和模板占位符搏斗。

颜色解析按 DrawingML 的真实引用方式处理：``a:srgbClr`` 直接取值，
``a:sysClr`` 取 ``lastClr``，``a:schemeClr``（含 ``p:bgRef`` 里的引用）
回查主题 ``a:clrScheme``，并叠加 ``tint/shade/lumMod/lumOff`` 变换（F77）。

中文字体先看 ``<a:font script="Hans">`` 这类按脚本声明的字体，再看 ``<a:ea>``，
最后才退回其他 CJK 脚本与 ``Microsoft YaHei``（F76）。
"""
from __future__ import annotations

import argparse
import json
import os
import sys
import zipfile
from collections import Counter

from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

import safeio  # noqa: E402

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS = {"a": A, "p": P}
_SAFE_XML_PARSER = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False)

#: 字体集合里 CJK 脚本标签的取值顺序（简体中文优先，<a:ea> 之后才用其他脚本）。
_CJK_SCRIPTS = ("Hans", "Hant", "Jpan", "Hang")
#: DrawingML 颜色别名 → 主题 clrScheme 名称。
_SCHEME_ALIASES = {"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"}
#: 能直接解析出具体颜色的 DrawingML 元素。
_COLOR_TAGS = ("srgbClr", "sysClr", "schemeClr")


def _hex(value):
    return value.lstrip("#").upper()


def _localname(el):
    """返回元素本地名；注释/处理指令等非元素节点返回空串。"""
    tag = el.tag
    if not isinstance(tag, str):
        return ""
    return tag.rsplit("}", 1)[-1]


def _channel(v):
    v = v / 255.0
    return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4


def luminance(hex_color):
    h = _hex(hex_color)
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return 0.2126 * _channel(r) + 0.7152 * _channel(g) + 0.0722 * _channel(b)


def mix(a, b, t):
    """a、b 为 hex，t=0 返回 a，t=1 返回 b。"""
    a, b = _hex(a), _hex(b)
    out = []
    for i in (0, 2, 4):
        av, bv = int(a[i:i + 2], 16), int(b[i:i + 2], 16)
        out.append(int(round(av + (bv - av) * t)))
    return "".join(f"{v:02X}" for v in out)


def _apply_transforms(el, value):
    """按子元素顺序叠加 tint/shade/lumMod/lumOff（逐通道近似，够用于取主题色）。"""
    channels = [float(int(value[i:i + 2], 16)) for i in (0, 2, 4)]
    for child in el:
        tag = _localname(child)
        if tag not in ("tint", "shade", "lumMod", "lumOff"):
            continue
        try:
            ratio = int(child.get("val", "")) / 100000.0
        except (TypeError, ValueError):
            continue
        if tag == "tint":
            # ECMA-376 DrawingML: tint val=ratio 表示 ratio 原色 + (1 - ratio) 白色
            channels = [c * ratio + 255.0 * (1.0 - ratio) for c in channels]
        elif tag in ("shade", "lumMod"):
            channels = [c * ratio for c in channels]
        else:  # lumOff
            channels = [c + 255.0 * ratio for c in channels]
        channels = [min(255.0, max(0.0, c)) for c in channels]
    return "".join(f"{int(round(c)):02X}" for c in channels)


def _resolve_color(el, scheme=None):
    """把单个颜色元素解析成 ``RRGGBB``；无法解析时返回 ``None``。

    ``scheme`` 是主题 clrScheme 的 ``{名称: RRGGBB}`` 映射；``schemeClr`` 必须
    回查它，``bg1``/``tx1`` 这类别名先换成 ``lt1``/``dk1``（F77）。
    """
    tag = _localname(el)
    scheme = scheme or {}
    if tag == "srgbClr":
        value = el.get("val")
    elif tag == "sysClr":
        value = el.get("lastClr") or "000000"
    elif tag == "schemeClr":
        name = el.get("val") or ""
        value = scheme.get(name) or scheme.get(_SCHEME_ALIASES.get(name, name))
    else:
        return None
    if not value:
        return None
    value = _hex(value)
    if len(value) != 6 or any(ch not in "0123456789ABCDEF" for ch in value):
        return None
    return _apply_transforms(el, value)


def _iter_color_elements(el):
    if el is None:
        return
    for node in el.iter():
        if _localname(node) in _COLOR_TAGS:
            yield node


def _first_color(el, scheme=None):
    """返回元素里第一个可解析的颜色（文档顺序）；没有则返回 ``None``。"""
    for node in _iter_color_elements(el):
        value = _resolve_color(node, scheme)
        if value:
            return value
    return None


def _scheme_color(el, scheme=None):
    """元素内第一个可解析颜色（兼容旧调用名）。"""
    return _first_color(el, scheme)


def _typeface(node, tag):
    el = node.find(f"a:{tag}", NS)
    if el is None:
        return ""
    return (el.get("typeface") or "").strip()


def _cjk_typeface(node):
    """取字体集合里的中文字体：``script="Hans"`` → ``a:ea`` → 其他 CJK 脚本（F76）。"""
    scripts = {}
    for font in node.findall("a:font", NS):
        script = font.get("script") or ""
        face = (font.get("typeface") or "").strip()
        if face and script not in scripts:
            scripts[script] = face
    if scripts.get("Hans"):
        return scripts["Hans"]
    ea = _typeface(node, "ea")
    if ea:
        return ea
    for script in _CJK_SCRIPTS:
        if scripts.get(script):
            return scripts[script]
    return ""


def _read_theme(pptx, prs=None):
    colors = {}
    fonts = {}
    root = None
    # 优先通过 slideMaster 的 RT.THEME 关系定位主母版实际引用的 theme XML，避免多主题模板误取字母序首个文件
    if prs is not None:
        try:
            from pptx.opc.constants import RELATIONSHIP_TYPE as RT
            for master in getattr(prs, "slide_masters", ()) or ():
                for rel in master.part.rels.values():
                    if rel.reltype == RT.THEME:
                        root = etree.fromstring(rel.target_part.blob, parser=_SAFE_XML_PARSER)
                        break
                if root is not None:
                    break
        except Exception:
            root = None
    if root is None:
        with zipfile.ZipFile(pptx) as zf:
            target_name = None
            rels_name = "ppt/slideMasters/_rels/slideMaster1.xml.rels"
            if rels_name in zf.namelist():
                try:
                    rels_root = etree.fromstring(zf.read(rels_name), parser=_SAFE_XML_PARSER)
                    for rel in rels_root:
                        rtype = rel.get("Type") or ""
                        if rtype.endswith("/theme"):
                            tgt = (rel.get("Target") or "").replace("\\", "/")
                            norm = os.path.normpath(os.path.join("ppt/slideMasters", tgt)).replace("\\", "/").lstrip("/")
                            if norm in zf.namelist():
                                target_name = norm
                                break
                except Exception:
                    target_name = None
            if target_name is None:
                names = [n for n in zf.namelist() if n.startswith("ppt/theme/theme") and n.endswith(".xml")]
                if not names:
                    return colors, fonts
                target_name = sorted(names)[0]
            root = etree.fromstring(zf.read(target_name), parser=_SAFE_XML_PARSER)
    scheme = root.find(".//a:clrScheme", NS)
    if scheme is not None:
        for child in scheme:
            tag = etree.QName(child).localname
            value = _scheme_color(child)
            if value:
                colors[tag] = value
    # 读取主母版 <p:clrMap> 以支持深色模板的 bg1/tx1 实际映射
    clr_map_el = None
    if prs is not None:
        for master in getattr(prs, "slide_masters", ()) or ():
            clr_map_el = master._element.find(f"{{{P}}}clrMap")
            if clr_map_el is not None:
                break
    if clr_map_el is None:
        try:
            with zipfile.ZipFile(pptx) as zf:
                mnames = sorted(
                    n for n in zf.namelist()
                    if n.startswith("ppt/slideMasters/slideMaster") and n.endswith(".xml")
                )
                if mnames:
                    mroot = etree.fromstring(zf.read(mnames[0]), parser=_SAFE_XML_PARSER)
                    clr_map_el = mroot.find(f"{{{P}}}clrMap")
        except Exception:
            clr_map_el = None
    if clr_map_el is not None:
        for alias in ("bg1", "tx1", "bg2", "tx2"):
            mapped_slot = clr_map_el.get(alias)
            if mapped_slot and mapped_slot in colors:
                colors[alias] = colors[mapped_slot]
    font_scheme = root.find(".//a:fontScheme", NS)
    if font_scheme is not None:
        minor = font_scheme.find("a:minorFont", NS)
        major = font_scheme.find("a:majorFont", NS)
        for key, node in (("minor", minor), ("major", major)):
            if node is None:
                continue
            fonts[key] = {
                "latin": _typeface(node, "latin"),
                "cjk": _cjk_typeface(node),
            }
    return colors, fonts


def _master_bg(pptx, scheme=None):
    with zipfile.ZipFile(pptx) as zf:
        names = sorted(n for n in zf.namelist()
                       if n.startswith("ppt/slideMasters/slideMaster") and n.endswith(".xml"))
        for name in names:
            root = etree.fromstring(zf.read(name), parser=_SAFE_XML_PARSER)
            bg = root.find(".//p:bg", NS)
            if bg is None:
                continue
            color = _first_color(bg, scheme)
            if color:
                return color
    return None


def _slide_size(pptx, prs=None):
    if prs is None:
        prs = Presentation(pptx)
    return prs.slide_width / 12700.0, prs.slide_height / 12700.0


def _saturation(hex_color):
    h = _hex(hex_color)
    values = [int(h[i:i + 2], 16) for i in (0, 2, 4)]
    return max(values) - min(values)


def _shape_extent(shape):
    """返回形状 ``p:spPr/a:xfrm/a:ext`` 的 (cx, cy)（EMU）；缺 xfrm 时返回 None。"""
    sp_pr = shape._element.find(qn("p:spPr"))
    if sp_pr is None:
        return None
    xfrm = sp_pr.find(qn("a:xfrm"))
    if xfrm is None:
        return None
    ext = xfrm.find(qn("a:ext"))
    if ext is None:
        return None
    try:
        return int(ext.get("cx", "0")), int(ext.get("cy", "0"))
    except (TypeError, ValueError):
        return None


def _shape_solid_fill(shape):
    """返回形状 ``p:spPr`` 下的 ``a:solidFill``；没有纯色填充时返回 None。"""
    sp_pr = shape._element.find(qn("p:spPr"))
    if sp_pr is None:
        return None
    return sp_pr.find(qn("a:solidFill"))


def _iter_shapes_flat(shapes):
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    for sh in shapes:
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            try:
                yield from _iter_shapes_flat(sh.shapes)
                continue
            except Exception:
                pass
        yield sh


def _color_dist(c1, c2):
    a, b = _hex(c1), _hex(c2)
    return (
        (int(a[0:2], 16) - int(b[0:2], 16)) ** 2
        + (int(a[2:4], 16) - int(b[2:4], 16)) ** 2
        + (int(a[4:6], 16) - int(b[4:6], 16)) ** 2
    ) ** 0.5


def _sample_slides(pptx, scheme=None, limit=8, prs=None):
    """抽样前几页及其版式/母版的真实背景色、矢量图形填充色、文字色与字体。"""
    if prs is None:
        prs = Presentation(pptx)
    bgs, fills, texts, latin, ea = Counter(), Counter(), Counter(), Counter(), Counter()
    area_full = max(1, prs.slide_width * prs.slide_height)
    seen_layouts = set()

    for i, slide in enumerate(prs.slides):
        if i >= limit:
            break
        el = slide._element
        # 1. 页面背景：p:bgPr 的 solidFill 或 p:bgRef 里的 schemeClr 都要解析（F77）
        bg = el.find(".//" + qn("p:bg"))
        if bg is not None:
            for node in _iter_color_elements(bg):
                value = _resolve_color(node, scheme)
                if value:
                    bgs[value] += 2

        # 2. 所属 SlideLayout 背景与满幅底板矩形（Slidesgo/PresentationGO 常把底色写在版式层）
        layout = getattr(slide, "slide_layout", None)
        if layout is not None and id(layout) not in seen_layouts:
            seen_layouts.add(id(layout))
            lbg = layout._element.find(".//" + qn("p:bg"))
            if lbg is not None:
                for node in _iter_color_elements(lbg):
                    value = _resolve_color(node, scheme)
                    if value:
                        bgs[value] += 2
            for lsh in _iter_shapes_flat(layout.shapes):
                ext = _shape_extent(lsh)
                if ext and ext[0] * ext[1] >= 0.8 * area_full:
                    val = _first_color(_shape_solid_fill(lsh), scheme)
                    if val:
                        bgs[val] += 2

        # 3. 幻灯片自身形状：满幅纯色矩形计入背景，其余图形填充计入矢量主色 fills
        for shape in _iter_shapes_flat(slide.shapes):
            extent = _shape_extent(shape)
            val = _first_color(_shape_solid_fill(shape), scheme)
            if not val:
                continue
            if extent is not None and extent[0] * extent[1] >= 0.8 * area_full:
                bgs[val] += 2
            else:
                fills[val] += 1

        # 4. 文本颜色与字体
        for rpr in el.iter(qn("a:rPr")):
            solid = rpr.find(qn("a:solidFill"))
            if solid is not None:
                value = _first_color(solid, scheme)
                if value:
                    texts[value] += 1
            node = rpr.find(qn("a:latin"))
            if node is not None and node.get("typeface"):
                latin[node.get("typeface")] += 1
            node = rpr.find(qn("a:ea"))
            if node is not None and node.get("typeface"):
                ea[node.get("typeface")] += 1

    return bgs, fills, texts, latin, ea


def sample_rendered_palette(thumb_paths, *, max_slides=8):
    """从非附属渲染缩略图直接采样像素级真实底色与高频视觉强调色（弥补 theme1.xml 失真）。"""
    from PIL import Image

    valid = [p for p in (thumb_paths or []) if p and os.path.isfile(p)][:max(1, int(max_slides))]
    if not valid:
        return {"bg": None, "bgCoverage": 0.0, "accents": []}

    bg_votes = Counter()
    bg_exact_samples = {}
    accent_bins = Counter()
    accent_samples = {}
    coverages = []

    for path in valid:
        try:
            with Image.open(path) as im:
                rgb_im = im.convert("RGBA").convert("RGB") if im.mode == "P" else im.convert("RGB")
                small = rgb_im.resize((160, 90), Image.BILINEAR)
                pixels = list(small.get_flattened_data() if hasattr(small, "get_flattened_data") else small.getdata())
        except Exception:
            continue
        if not pixels:
            continue
        total_px = len(pixels)
        w, h = small.size

        # 边缘像素与全图联合判断纯色画布底色（8 级量化合并压缩噪声）
        edge_bins = Counter()
        all_bins = Counter()
        for idx, (r, g, b) in enumerate(pixels):
            bkey = (r >> 3, g >> 3, b >> 3)
            all_bins[bkey] += 1
            y, x = divmod(idx, w)
            if x < 6 or x >= w - 6 or y < 6 or y >= h - 6:
                edge_bins[bkey] += 1

        top_bin, top_cnt = all_bins.most_common(1)[0]
        cov = top_cnt / float(total_px)
        edge_top = edge_bins.most_common(1)[0][0] if edge_bins else top_bin
        # 如果边缘主色与全图主色接近或全图主色覆盖率高，视为真实画布底色
        chosen_bg_bin = top_bin
        if cov < 0.25 and edge_bins:
            eb_cov = all_bins[edge_top] / float(total_px)
            if eb_cov >= 0.20:
                chosen_bg_bin = edge_top
                cov = eb_cov

        if cov >= 0.22:
            # 用该桶附近真实像素的中位数还原无量化偏移的精确 hex（如 #F8FFE0）
            cr, cg, cb = chosen_bg_bin[0] * 8 + 4, chosen_bg_bin[1] * 8 + 4, chosen_bg_bin[2] * 8 + 4
            near = [(r, g, b) for (r, g, b) in pixels if abs(r - cr) <= 10 and abs(g - cg) <= 10 and abs(b - cb) <= 10]
            if near:
                rs = sorted(p[0] for p in near)
                gs = sorted(p[1] for p in near)
                bs = sorted(p[2] for p in near)
                mid = len(near) // 2
                exact_hex = f"{rs[mid]:02X}{gs[mid]:02X}{bs[mid]:02X}"
                bg_votes[chosen_bg_bin] += max(1, int(cov * 100))
                bg_exact_samples.setdefault(chosen_bg_bin, []).append(exact_hex)
                coverages.append(cov)

        # 统计非背景的高频彩色视觉主色（16 级量化聚簇）
        bg_ref_hex = None
        if chosen_bg_bin in bg_exact_samples:
            bg_ref_hex = bg_exact_samples[chosen_bg_bin][-1]
        for r, g, b in pixels[::2]:
            sat = max(r, g, b) - min(r, g, b)
            if sat < 24:
                continue
            hx = f"{r:02X}{g:02X}{b:02X}"
            lum = luminance(hx)
            if lum < 0.05 or lum > 0.78:
                continue
            if bg_ref_hex and _color_dist(hx, bg_ref_hex) < 38.0:
                continue
            akey = (r >> 4, g >> 4, b >> 4)
            accent_bins[akey] += 1
            bucket = accent_samples.setdefault(akey, [])
            if len(bucket) < 80:
                bucket.append((r, g, b))

    visual_bg = None
    avg_cov = sum(coverages) / len(coverages) if coverages else 0.0
    if bg_votes:
        win_bin = bg_votes.most_common(1)[0][0]
        cands = bg_exact_samples.get(win_bin) or []
        if cands:
            visual_bg = Counter(cands).most_common(1)[0][0]

    # 按频次 × 色度排序并去重相似色相，提取最多 4 个代表性视觉强调色
    ranked_accents = []
    for akey, cnt in accent_bins.most_common(40):
        pts = accent_samples.get(akey) or []
        if not pts:
            continue
        rs = sorted(p[0] for p in pts)
        gs = sorted(p[1] for p in pts)
        bs = sorted(p[2] for p in pts)
        mid = len(pts) // 2
        hx = f"{rs[mid]:02X}{gs[mid]:02X}{bs[mid]:02X}"
        if visual_bg and _color_dist(hx, visual_bg) < 42.0:
            continue
        if any(_color_dist(hx, prev) < 48.0 for prev in ranked_accents):
            continue
        ranked_accents.append(hx)
        if len(ranked_accents) >= 4:
            break

    return {
        "bg": visual_bg,
        "bgCoverage": round(avg_cov, 3),
        "accents": ranked_accents,
    }


def _contrast_ratio(c1, c2):
    l1, l2 = luminance(c1), luminance(c2)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def _ensure_contrast(fg, bg, minimum):
    """若 fg/bg 对比度低于 minimum，沿黑或白方向渐进调整 fg 直到达标。"""
    fg = _hex(fg)
    bg = _hex(bg)
    if _contrast_ratio(fg, bg) >= minimum:
        return fg
    target = "000000" if luminance(bg) > 0.35 else "FFFFFF"
    best = fg
    for step in range(1, 21):
        cand = mix(fg, target, step / 20.0)
        best = cand
        if _contrast_ratio(cand, bg) >= minimum:
            return cand
    # 极端灰底：尝试另一端
    alt = "FFFFFF" if target == "000000" else "000000"
    if _contrast_ratio(alt, bg) > _contrast_ratio(best, bg):
        return alt
    return best


_CJK_FONT_ALIASES = {
    "宋体": "SimSun",
    "新宋体": "NSimSun",
    "黑体": "SimHei",
    "微软雅黑": "Microsoft YaHei",
    "微软雅黑 light": "Microsoft YaHei",
    "楷体": "KaiTi",
    "仿宋": "FangSong",
    "思源黑体": "Noto Sans SC",
    "思源宋体": "Noto Serif SC",
    "苹方": "Noto Sans SC",
    "pingfang sc": "Noto Sans SC",
    "hiragino sans gb": "Noto Sans SC",
    "dengxian": "DengXian",
    "等线": "DengXian",
}

_KNOWN_CJK_FAMILIES = (
    "Noto Sans SC",
    "Noto Serif SC",
    "Noto Sans CJK",
    "Noto Serif CJK",
    "WenQuanYi Zen Hei",
    "WenQuanYi Micro Hei",
    "Microsoft YaHei",
    "SimHei",
    "SimSun",
    "NSimSun",
    "KaiTi",
    "FangSong",
    "DengXian",
    "Source Han Sans",
    "Source Han Serif",
    "STHeiti",
    "STSong",
    "PingFang",
    "Heiti",
    "Songti",
    "YaHei",
    "Meiryo",
    "Yu Gothic",
    "Malgun Gothic",
)


def _matplotlib_has_font(family):
    """确认 matplotlib 能真实定位到该字体（避免 chart_kit 回退 DejaVu Sans 变方框）。"""
    try:
        import logging
        logging.getLogger("matplotlib.font_manager").setLevel(logging.ERROR)
        from matplotlib import font_manager
        font_manager.findfont(font_manager.FontProperties(family=family), fallback_to_default=False)
        return True
    except Exception:
        return False


def _is_cjk_family(name):
    low = (name or "").strip().lower()
    if not low:
        return False
    if any("\u4e00" <= ch <= "\u9fff" for ch in low):
        return True
    return any(k.lower() in low for k in _KNOWN_CJK_FAMILIES)


_OS_FONT_FILES_CACHE: set[str] | None = None


def _os_font_files() -> set[str]:
    global _OS_FONT_FILES_CACHE
    if _OS_FONT_FILES_CACHE is not None:
        return _OS_FONT_FILES_CACHE
    found: set[str] = set()
    dirs = [
        os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts"),
        os.path.join(os.path.expanduser("~"), "AppData", "Local", "Microsoft", "Windows", "Fonts"),
        "/usr/share/fonts",
        "/usr/local/share/fonts",
        os.path.expanduser("~/.local/share/fonts"),
        "/Library/Fonts",
        "/System/Library/Fonts",
    ]
    for d in dirs:
        if not os.path.isdir(d):
            continue
        try:
            for root_d, _, fnames in os.walk(d):
                for fn in fnames:
                    if fn.lower().endswith((".ttf", ".otf", ".ttc")):
                        found.add(fn.lower())
        except OSError:
            continue
    _OS_FONT_FILES_CACHE = found
    return found


_FAST_CJK_MAP = (
    ("Noto Sans SC", ("notosanssc", "notosanscjk")),
    ("Microsoft YaHei", ("msyh.ttc", "msyh.ttf")),
    ("SimHei", ("simhei.ttf",)),
    ("DengXian", ("deng.ttf",)),
    ("SimSun", ("simsun.ttc", "simsun.ttf")),
    ("WenQuanYi Zen Hei", ("wqy-zenhei",)),
    ("WenQuanYi Micro Hei", ("wqy-microhei",)),
)


def _fast_has_cjk_font(family: str) -> bool:
    files = _os_font_files()
    if not files:
        return False
    for fam, needles in _FAST_CJK_MAP:
        if fam.lower() == family.lower():
            return any(any(n in fn for n in needles) for fn in files)
    return False


def _pick_installed_cjk(preferred=None):
    """校验并返回本机可用且真正支持中文的字体，优先扫描系统字体目录避免冷导入 matplotlib。"""
    cand = (preferred or "").strip()
    if cand:
        mapped = _CJK_FONT_ALIASES.get(cand.lower()) or _CJK_FONT_ALIASES.get(cand) or cand
        if _is_cjk_family(mapped):
            if _fast_has_cjk_font(mapped) or _matplotlib_has_font(mapped):
                return mapped

    for fallback, _ in _FAST_CJK_MAP:
        if _fast_has_cjk_font(fallback):
            return fallback

    for fallback in (
        "Noto Sans SC",
        "Microsoft YaHei",
        "SimHei",
        "DengXian",
        "SimSun",
        "Noto Sans CJK SC",
        "Noto Sans CJK JP",
        "WenQuanYi Zen Hei",
        "WenQuanYi Micro Hei",
    ):
        if _matplotlib_has_font(fallback):
            return fallback

    font_dirs = [
        os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts"),
        os.path.join(os.path.expanduser("~"), "AppData", "Local", "Microsoft", "Windows", "Fonts"),
    ]
    checks = (
        ("Noto Sans SC", ("NotoSansSC", "NotoSansCJK")),
        ("Microsoft YaHei", ("msyh.ttc", "msyh.ttf")),
        ("SimHei", ("simhei.ttf",)),
    )
    existing = set()
    for d in font_dirs:
        if os.path.isdir(d):
            for fn in os.listdir(d):
                existing.add(fn.lower())
    for face, prefixes in checks:
        for pref in prefixes:
            if any(fn.startswith(pref.lower()) for fn in existing):
                return face
    return "Microsoft YaHei"


def _infer_dialect(bg, accent, head_latin):
    """根据模板底色明度、强调色暖度与字体风格推断最接近的引擎方言。"""
    lum = luminance(bg)
    if lum < 0.28:
        return "navy"
    hl = (head_latin or "").lower()
    if any(s in hl for s in ("georgia", "garamond", "times", "playfair", "merriweather", "serif", "baskerville")):
        # 暖浅纸色配衬线体：区分 academic 与 morandi
        h = _hex(accent)
        r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
        if g >= r and g >= b:
            return "academic"
        return "morandi"
    return "swiss"


def _pick_distinct_accents(bg, visual_accents, fills, texts, scheme):
    """融合视觉采样、XML 矢量填充与文本色，挑出 3 个互不雷同且贴合模板真实观感的强调色。"""
    pool = []

    def _push(hx, weight):
        if not hx:
            return
        hx = _hex(hx)
        if _saturation(hx) < 24:
            return
        lum = luminance(hx)
        if lum < 0.04 or lum > 0.86:
            return
        if _color_dist(hx, bg) < 38.0:
            return
        pool.append((hx, weight))

    # 视觉采样权重最高（所见即所得），其次 XML 矢量填充色、文本彩色，最后 theme1.xml 兜底
    for idx, c in enumerate(visual_accents or ()):
        _push(c, 120.0 - idx * 18.0)
    for c, cnt in (fills or Counter()).most_common(12):
        _push(c, min(75.0, 25.0 + cnt * 1.5))
    for c, cnt in (texts or Counter()).most_common(10):
        _push(c, min(60.0, 18.0 + cnt * 2.0))
    for k, w in (("accent1", 32.0), ("accent2", 26.0), ("accent3", 20.0), ("accent4", 16.0)):
        if scheme.get(k):
            _push(scheme[k], w)

    # 优先选在当前底色上清晰且饱和度适中的主色
    scored = []
    bg_lum = luminance(bg)
    for hx, base_w in pool:
        cr = _contrast_ratio(hx, bg)
        # 在浅底上优先选有一定深度的强调色（避免过浅的嫩绿/浅黄抢当主色）
        depth_bonus = 18.0 if cr >= 3.0 else (-12.0 if bg_lum > 0.5 and luminance(hx) > 0.55 else 0.0)
        scored.append((base_w + depth_bonus + min(cr * 3.0, 18.0), hx))
    scored.sort(key=lambda t: t[0], reverse=True)

    picked = []
    for _, hx in scored:
        if any(_color_dist(hx, prev) < 46.0 for prev in picked):
            continue
        picked.append(hx)
        if len(picked) >= 3:
            break
    return picked


def derive(pptx, *, thumbs=None):
    prs = Presentation(pptx)
    W, H = _slide_size(pptx, prs=prs)
    scheme, fonts = _read_theme(pptx, prs=prs)
    bgs, fills, texts, latin, ea = _sample_slides(pptx, scheme, prs=prs)
    vis = sample_rendered_palette(thumbs) if thumbs else {"bg": None, "bgCoverage": 0.0, "accents": []}

    palette_source = "xml"
    if vis.get("bg") and float(vis.get("bgCoverage") or 0.0) >= 0.24:
        bg = vis["bg"]
        palette_source = "visual+xml"
    elif bgs:
        bg = bgs.most_common(1)[0][0]
    else:
        bg = _master_bg(pptx, scheme) or scheme.get("lt1") or "FFFFFF"

    # 若采样底色处于中灰/中亮死区（黑白文字都无法达到 WCAG AAA 7.2:1），沿同色相微调底色深度
    if max(_contrast_ratio("FFFFFF", bg), _contrast_ratio("000000", bg)) < 7.5:
        target_fg = "000000" if luminance(bg) >= 0.35 else "FFFFFF"
        bg = _ensure_contrast(bg, target_fg, 7.6)

    text = None
    for threshold in (0.55, 0.35):
        for candidate, _ in texts.most_common():
            if abs(luminance(candidate) - luminance(bg)) > threshold:
                text = candidate
                break
        if text is not None:
            break
    if text is None:
        text = scheme.get("dk1") or "141414" if luminance(bg) > 0.45 else scheme.get("lt1") or "FFFFFF"

    picked_accents = _pick_distinct_accents(bg, vis.get("accents"), fills, texts, scheme)
    if vis.get("accents"):
        palette_source = "visual+xml"
    accent = picked_accents[0] if len(picked_accents) >= 1 else (scheme.get("accent1") or "2F6FED")
    accent2 = picked_accents[1] if len(picked_accents) >= 2 else (scheme.get("accent2") or mix(accent, text, 0.35))
    accent3 = picked_accents[2] if len(picked_accents) >= 3 else (scheme.get("accent3") or accent2)
    warn = scheme.get("accent3") or "B83227"

    # WCAG 自动修正，确保派生主题始终通过 theme_lint.py，同时尽量保留模板原有色相
    text = _ensure_contrast(text, bg, 7.2)
    accent = _ensure_contrast(accent, bg, 3.2)
    muted = _ensure_contrast(mix(text, bg, 0.40), bg, 4.6)
    dim = mix(text, bg, 0.58)
    on_accent = "FFFFFF" if _contrast_ratio("FFFFFF", accent) >= _contrast_ratio("101010", accent) else "101010"
    on_accent = _ensure_contrast(on_accent, accent, 4.6)

    block = _ensure_contrast(accent if luminance(bg) > 0.45 else mix(bg, "FFFFFF", 0.14), bg, 3.0)
    if _contrast_ratio("FFFFFF", block) < 4.5 and _contrast_ratio("101010", block) < 4.5:
        # 沿模板主色自身色相深化/提亮直到满足文字对比度，不再粗暴丢弃色相退回冷灰蓝
        block = _ensure_contrast(block, "FFFFFF" if luminance(bg) > 0.45 else "101010", 4.6)
    on_block = "FFFFFF" if _contrast_ratio("FFFFFF", block) >= _contrast_ratio("101010", block) else "101010"
    on_block = _ensure_contrast(on_block, block, 4.6)
    on_block_muted = _ensure_contrast(mix(on_block, block, 0.25), block, 3.2)
    grad_to = accent2
    if _contrast_ratio(on_block, grad_to) < 4.5:
        grad_to = _ensure_contrast(grad_to, on_block, 4.6)
    if _contrast_ratio(on_accent, grad_to) < 4.5:
        grad_to = block
    on_warn = "FFFFFF" if _contrast_ratio("FFFFFF", warn) >= _contrast_ratio("101010", warn) else "101010"
    if _contrast_ratio(on_warn, warn) < 4.5:
        warn = _ensure_contrast(warn, on_warn, 4.6)

    theme_cjk = (fonts.get("minor") or {}).get("cjk") or (fonts.get("major") or {}).get("cjk")
    raw_cjk = ea.most_common(1)[0][0] if ea else theme_cjk
    cjk_font = _pick_installed_cjk(raw_cjk)

    latin_candidates = [name for name, _ in latin.most_common() if name != cjk_font]
    if latin_candidates:
        latin_font = latin_candidates[0]
    elif latin:
        latin_font = latin.most_common(1)[0][0]
    else:
        latin_font = (fonts.get("minor") or {}).get("latin") or "Segoe UI"
    head_latin = (fonts.get("major") or {}).get("latin") or latin_font
    dialect = _infer_dialect(bg, accent, head_latin)

    factor = min(W / 960.0, H / 540.0)
    scale = lambda v: round(v * factor, 1)  # noqa: E731

    return {
        "schema": 2,
        "name": "from-template",
        "dialect": dialect,
        "palette_source": palette_source,
        "derived_from": str(pptx),
        "reference_size": [round(W), round(H)],
        "colors": {
            "bg": bg,
            "panel": mix(bg, text, 0.06),
            "panel_hi": mix(bg, text, 0.12),
            "accent": accent,
            "accent2": accent2,
            "accent3": accent3,
            "warn": warn,
            "text": text,
            "muted": muted,
            "dim": dim,
            "hair": mix(bg, text, 0.18),
            "on_accent": on_accent,
            "on_warn": on_warn,
            "block": block,
            "on_block": on_block,
            "on_block_muted": on_block_muted,
            "grad_from": block,
            "grad_to": grad_to,
            "shadow": "000000",
        },
        "fonts": {
            "latin": latin_font,
            "cjk": cjk_font,
            "head_latin": head_latin,
            "head_cjk": cjk_font,
            "num_latin": head_latin,
        },
        "type_scale": {
            "kicker": scale(9.5),
            "title": scale(31),
            "section": scale(46),
            "kpi": scale(44),
            "h": scale(14),
            "body": scale(12),
            "caption": scale(9),
            "foot": scale(7.5),
            "page": scale(8),
            "min": scale(6),
            "display": scale(54),
            "hero": scale(132),
            "quote": scale(26),
            "watermark": scale(200),
            "index": scale(22),
        },
        "geometry": {
            "radius": 4 if dialect in ("navy", "morandi") else 0,
            "hairline": 0.8,
            "card_gap": 14,
            "margin_pt": round(scale(52), 1),
            "grid_cols": 12,
            "gutter_pt": 16,
        },
        "effects": {
            "card": "shadow" if dialect in ("navy", "morandi") else "outline",
            "shadow": {"blur_pt": 12, "dist_pt": 3, "dir_deg": 90, "alpha": 0.12},
            "gradient_blocks": True,
            "watermark_alpha": 0.07,
        },
        "scrim": {"mode": "bottom", "strength": 0.88},
    }


def main(argv: list[str] | None = None) -> int:
    """CLI 入口，返回进程退出码（契约 §0.2/§0.3）。"""
    ap = argparse.ArgumentParser(description="从现有 .pptx 提取主题配色、字体与页面尺寸")
    ap.add_argument("template", nargs="?", help="输入模板 .pptx 路径")
    ap.add_argument("out", nargs="?", help="可选输出 theme.json 路径（不传则打印到 stdout）")
    ap.add_argument("--thumbs-dir", help="可选渲染缩略图目录（启用像素级真实底色与主色采样）")
    ns = ap.parse_args(argv)
    if not ns.template:
        ap.print_help(sys.stderr)
        return 1
    try:
        thumb_list = None
        if ns.thumbs_dir and os.path.isdir(ns.thumbs_dir):
            thumb_list = sorted(
                os.path.join(ns.thumbs_dir, fn)
                for fn in os.listdir(ns.thumbs_dir)
                if fn.lower().endswith((".png", ".jpg", ".jpeg"))
            )
        theme = derive(ns.template, thumbs=thumb_list)
    except Exception as exc:  # noqa: BLE001 - 读外部模板是边界，转成失败退出而非 traceback
        print(f"[fail] 无法从模板提取主题 {ns.template}：{exc}", file=sys.stderr)
        return 1
    if ns.out:
        try:
            safeio.atomic_write_json(ns.out, theme)
        except (OSError, safeio.SafeIOError) as exc:
            print(f"[fail] 写入 {ns.out} 失败：{exc}", file=sys.stderr)
            return 1
        print(f"[ok] {ns.out}")
    else:
        print(json.dumps(theme, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
