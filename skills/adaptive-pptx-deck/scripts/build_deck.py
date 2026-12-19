"""把一份 deck.json 简报编译成静态 PPTX，并输出形状清单供动效使用。

用法：
  python build_deck.py --brief deck.json --out deck.pptx
  python build_deck.py --brief deck.json --out deck.pptx --template corp.pptx
  python build_deck.py --brief deck.json --out deck.pptx --theme navy-gold
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Pt

import archetypes
import chart_kit
import native_chart_kit
import ooxml_utils
import photo_kit
import safeio
import semantics
import template_probe
import units
from deckkit import (
    Para,
    add_picture_cover,
    add_text,
    hex_luma,
    sample_region_luma,
    set_slide_bg,
    set_slide_bg_image,
    set_slide_notes,
)

SKILL_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
THEME_DIR = os.path.join(SKILL_ROOT, "assets", "themes")
DEFAULT_THEME = "swiss-modern"
THEME_ALIAS = {
    "dark-industrial": "navy-gold",
    "light-editorial": "academic-green",
}


def _warning_value(value):
    """把告警字段压成单行；空值统一写 ``-``，便于机器解析与人工定位。"""
    if value is None:
        return "-"
    text = " ".join(str(value).split())
    return text or "-"


def format_warning(code, *, page=None, brief_page=None, slot=None, material=None,
                   reason=None, action=None):
    """拼一条稳定格式的降级记录（FIX_PLAN_V2 §R3）。

    格式：``CODE page=<输出页> briefPage=<原简报页> slot=<槽位>
    material=<素材> reason=<原因> action=<处置>``。
    """
    return (
        f"{_warning_value(code)}"
        f" page={_warning_value(page)}"
        f" briefPage={_warning_value(brief_page)}"
        f" slot={_warning_value(slot)}"
        f" material={_warning_value(material)}"
        f" reason={_warning_value(reason)}"
        f" action={_warning_value(action)}"
    )


class WarningLog:
    """一次 build 的降级记录：打印 + 去重 + 供 inventory 落盘。

    去重键严格遵守「页号 + 槽位 + 代码 + 素材」：同一页同一槽位同一种降级只留
    一条；不同页或不同素材不合并。``degraded`` 与 ``records`` 同步维护。
    """

    def __init__(self):
        self.records: list[str] = []
        self.degraded = False
        self._seen: set[tuple] = set()

    def add(self, code, *, page=None, brief_page=None, slot=None, material=None,
            reason=None, action=None):
        # 素材可能是任意 JSON 值（例如写错的 chart 对象），去重键统一转成字符串，
        # 避免未哈希对象让 build 崩在记录告警这一步。
        key = (page, slot or "", code, "" if material is None else str(material))
        if key in self._seen:
            return None
        self._seen.add(key)
        record = format_warning(code, page=page, brief_page=brief_page, slot=slot,
                                material=material, reason=reason, action=action)
        self.degraded = True
        self.records.append(record)
        print(f"[warn] {record}")
        return record


class Ctx:
    """一页的绘制上下文：归一化坐标 + 主题缩放 + 素材缓存。"""

    def __init__(self, slide, theme, brief, brief_dir, build_dir, W, H, margin,
                 warning_log=None, page_no=None, brief_page=None):
        self.slide = slide
        self.theme = theme
        self.brief = brief
        self.brief_dir = brief_dir
        self.build_dir = build_dir
        self.W = W
        self.H = H
        self.m = margin
        self.iw = W - 2 * margin
        self.ih = H - 2 * margin
        # 降级警告同时打印并汇总进 inventory.warnings（契约 §5.1.3 的机器可读记录）
        self.warning_log = warning_log if warning_log is not None else WarningLog()
        self.page_no = page_no
        self.brief_page = brief_page
        ref = theme.get("reference_size", [960, 540])
        self.scale = min(W / float(ref[0]), H / float(ref[1]))
        raw_charts = brief.get("charts")
        self._chart_specs = raw_charts if isinstance(raw_charts, dict) else {}
        self._bg_baked = False
        self._native_bg_source = None
        self.shape_unit_overrides: dict[str, str | None] = {}
        self.chart_modes: dict[str, str] = {}

    def set_native_bg_source(self, source):
        """记录本页原生 <p:bg> 的底图路径或字节流，供脚注/页码自动反色采样。"""
        self._native_bg_source = source

    def native_bg(self, spec, *, overlay_mode=None, flip=False, slot="a_bg"):
        """生成原生 <p:bg> 背景图（按需烘焙渐变遮罩）；失败返回 None。"""
        if not isinstance(spec, dict):
            self.warn("PHOTO_SPEC", slot=slot, material=repr(spec),
                      reason=f"图片声明应为对象（含 path），实际是 {type(spec).__name__}",
                      action="placeholder")
            return None
        src = spec.get("path")
        if not isinstance(src, str) or not src.strip():
            self.warn("PHOTO_SPEC", slot=slot, material=repr(spec),
                      reason="图片声明缺少合法的 path", action="placeholder")
            return None
        if not os.path.isabs(src):
            src = os.path.join(self.brief_dir, src)

        def on_warning(code, reason, material, action):
            self.warn(code, slot=slot, material=material, reason=reason,
                      action=action)

        return photo_kit.prepare_native_bg(
            src, self.W, self.H, spec, self.theme,
            os.path.join(self.build_dir, "photos"),
            overlay_mode=overlay_mode, flip=flip, warn=on_warning,
        )

    def warn(self, code, *, slot=None, material=None, reason=None, action=None):
        """记录一条降级：自动带上本页的输出页号与原简报页号。"""
        self.warning_log.add(code, page=self.page_no, brief_page=self.brief_page,
                             slot=slot, material=material, reason=reason,
                             action=action)

    def box(self, x, y, w, h):
        return (self.m + x * self.iw, self.m + y * self.ih, w * self.iw, h * self.ih)

    def full(self, x, y, w, h):
        return (x * self.W, y * self.H, w * self.W, h * self.H)

    def ts(self, key):
        return round(self.theme["type_scale"][key] * self.scale, 1)

    def geo(self, key):
        return self.theme.get("geometry", {}).get(key)

    def chart(self, key, width_pt, height_pt, *, slot=None):
        """渲染图表；只有数据校验 ``ValueError`` 降级为占位，I/O 异常上抛。"""
        try:
            spec = self._chart_specs.get(key)
        except TypeError:
            spec = None
        if not spec:
            self.warn("CHART_MISSING", slot=slot, material=key,
                      reason=f"简报里没有图表定义：{key!r}", action="placeholder")
            return None
        eff_scale = self.scale if self.scale > 0.1 else 1.0
        chart_dpi = int(round(200 * max(1.0, eff_scale)))
        digest = hashlib.md5(
            json.dumps({
                "spec": spec,
                "colors": self.theme["colors"],
                "fonts": self.theme["fonts"],
                "scale": round(eff_scale, 3),
                "dpi": chart_dpi,
            }, sort_keys=True, ensure_ascii=False).encode("utf-8")
        ).hexdigest()[:8]
        safe_key = re.sub(r"[^A-Za-z0-9_-]+", "_", str(key)).strip("_")[:40] or "chart"
        out = os.path.join(self.build_dir, "charts",
                           f"{safe_key}_{int(round(width_pt))}x{int(round(height_pt))}_{digest}.png")
        if not os.path.exists(out):
            try:
                chart_kit.render(
                    spec,
                    self.theme,
                    out,
                    width_pt / eff_scale,
                    height_pt / eff_scale,
                    dpi=chart_dpi,
                )
            except ValueError as exc:  # 数据校验失败：按既有规则降级为图表占位
                self.warn("CHART_DATA", slot=slot, material=key,
                          reason=f"图表数据非法：{exc}", action="placeholder")
                return None
            # OSError/RuntimeError 等渲染或写盘失败不在这里降级：交给 CLI 转 rc=1。
        return out

    def draw_chart(self, key, box_pt, *, name="c_fig", slot=None):
        """按策略绘制图表：默认 PowerPoint 原生可编辑图表，必要时回退 PNG。

        返回 ``(ok, mode)``；仅数据缺失或校验 ``ValueError`` 返回 ``(False, None)`` 触发占位。
        """
        try:
            spec = self._chart_specs.get(key)
        except TypeError:
            spec = None
        if not spec:
            self.warn("CHART_MISSING", slot=slot or name, material=key,
                      reason=f"简报里没有图表定义：{key!r}", action="placeholder")
            return False, None
        use_native, reason = native_chart_kit.should_use_native(spec, self.brief)
        if use_native:
            try:
                native_chart_kit.add_native_chart(
                    self.slide,
                    box_pt,
                    spec,
                    self.theme,
                    name=name,
                    scale=self.scale,
                )
            except ValueError as exc:
                self.warn("CHART_DATA", slot=slot or name, material=key,
                          reason=f"原生图表数据非法：{exc}", action="placeholder")
                return False, None
            self.chart_modes[name] = f"native:{reason}"
            return True, "native"

        path = self.chart(key, box_pt[2], box_pt[3], slot=slot or name)
        if not path:
            return False, None
        add_picture_cover(self.slide, path, box_pt, name=name)
        self.chart_modes[name] = f"png:{reason}"
        return True, "png"

    def photo(self, spec, width_pt, height_pt, *, slot=None):
        """解析图片槽位并生成素材；失败时记一条告警并返回 None（调用方画占位）。

        素材解析层只负责「报告原因」：声明不合法、文件缺失、解码失败都经过
        ``WarningLog``；写盘/读取等 I/O 异常由 ``photo_kit.prepare`` 上抛。
        """
        if not isinstance(spec, dict):
            self.warn("PHOTO_SPEC", slot=slot, material=repr(spec),
                      reason=f"图片声明应为对象（含 path），实际是 {type(spec).__name__}",
                      action="placeholder")
            return None
        src = spec.get("path")
        if not isinstance(src, str) or not src.strip():
            self.warn("PHOTO_SPEC", slot=slot, material=repr(spec),
                      reason="图片声明缺少合法的 path", action="placeholder")
            return None
        if not os.path.isabs(src):
            src = os.path.join(self.brief_dir, src)

        def on_warning(code, reason, material, action):
            self.warn(code, slot=slot, material=material, reason=reason,
                      action=action)

        return photo_kit.prepare(src, width_pt, height_pt, spec, self.theme,
                                 os.path.join(self.build_dir, "photos"),
                                 warn=on_warning)


def load_json(path):
    with open(path, "r", encoding="utf-8-sig") as fh:
        return json.load(fh)


def normalize_theme(theme):
    """为缺少 v2 字段的旧主题、极简自定义主题或 derive 主题补全默认值。"""
    t = dict(theme or {})
    colors = dict(t.get("colors") or {})
    colors.setdefault("bg", "F5F2EC")
    colors.setdefault("text", "141414")
    colors.setdefault("muted", "524F4A")
    colors.setdefault("dim", "7A756D")
    colors.setdefault("panel", "FFFFFF")
    colors.setdefault("panel_hi", "ECE7DF")
    colors.setdefault("hair", "DDD7CD")
    colors.setdefault("accent", "D0281E")
    colors.setdefault("accent2", colors.get("accent", "1F1F1F"))
    colors.setdefault("accent3", colors["accent2"])
    colors.setdefault("on_accent", "FFFFFF")
    colors.setdefault("warn", colors.get("accent2", "B23A2E"))
    colors.setdefault("on_warn", "FFFFFF")
    colors.setdefault("block", colors.get("accent", "141414"))
    colors.setdefault("on_block", colors["on_accent"])
    colors.setdefault("on_block_muted", colors.get("muted", colors["on_block"]))
    colors.setdefault("grad_from", colors["block"])
    colors.setdefault("grad_to", colors["accent2"])
    colors.setdefault("shadow", "000000")
    t["colors"] = colors

    fonts = dict(t.get("fonts") or {})
    fonts.setdefault("latin", "Segoe UI")
    fonts.setdefault("cjk", "Noto Sans SC")
    fonts.setdefault("head_latin", fonts["latin"])
    fonts.setdefault("head_cjk", fonts["cjk"])
    t["fonts"] = fonts

    ts = dict(t.get("type_scale") or {})
    ts.setdefault("title", 28)
    ts.setdefault("kicker", 10)
    ts.setdefault("body", 12)
    ts.setdefault("caption", 9.5)
    ts.setdefault("page", 9.5)
    ts.setdefault("foot", 8.5)
    ts.setdefault("h", 14)
    ts.setdefault("kpi", 44)
    ts.setdefault("section", 46)
    ts.setdefault("min", 6.5)
    sec = float(ts.get("section", 46))
    kpi = float(ts.get("kpi", 44))
    h = float(ts.get("h", 14))
    ts.setdefault("display", round(sec * 1.22, 1))
    ts.setdefault("hero", round(kpi * 3.0, 1))
    ts.setdefault("quote", round(sec * 0.56, 1))
    ts.setdefault("watermark", round(sec * 4.8, 1))
    ts.setdefault("index", round(h * 1.55, 1))
    t["type_scale"] = ts

    geo = dict(t.get("geometry") or {})
    geo.setdefault("radius", 2)
    geo.setdefault("hairline", 0.75)
    geo.setdefault("card_gap", 14)
    geo.setdefault("margin_pt", 48)
    geo.setdefault("grid_cols", 12)
    geo.setdefault("gutter_pt", 16)
    t["geometry"] = geo

    effects = dict(t.get("effects") or {})
    effects.setdefault("card", "outline")
    shadow = dict(effects.get("shadow") or {})
    shadow.setdefault("blur_pt", 14)
    shadow.setdefault("dist_pt", 4)
    shadow.setdefault("dir_deg", 90)
    shadow.setdefault("alpha", 0.14)
    effects["shadow"] = shadow
    effects.setdefault("gradient_blocks", True)
    effects.setdefault("watermark_alpha", 0.07)
    t["effects"] = effects

    t.setdefault("dialect", (t.get("decor") or {}).get("style") or "academic")
    t.setdefault("layouts", {
        "cover": "AG Cover",
        "section": "AG Section",
        "closing": "AG Closing",
        "quote": "AG Section",
        "*": "AG Content",
    })
    return t


def resolve_theme(name_or_path, brief_dir, warning_log=None):
    if not name_or_path:
        name_or_path = DEFAULT_THEME
    text = str(name_or_path)
    if text in THEME_ALIAS:
        mapped = THEME_ALIAS[text]
        if warning_log is not None:
            warning_log.add("THEME_ALIAS", material=text,
                            reason=f"旧主题名 {text!r} 已废弃", action=mapped)
        else:
            print(f"[warn] 旧主题名 {text!r} 已映射为 {mapped!r}")
        text = mapped
    separators = [os.sep] + ([os.altsep] if os.altsep else [])
    if any(sep and sep in text for sep in separators) or text.endswith(".json"):
        path = text if os.path.isabs(text) else os.path.join(brief_dir, text)
        if not os.path.exists(path) and not text.lower().endswith(".json") and os.path.exists(path + ".json"):
            path = path + ".json"
        if not os.path.exists(path):
            raise SystemExit(f"主题文件不存在：{path}")
        return normalize_theme(load_json(path)), os.path.abspath(path)
    path = os.path.join(THEME_DIR, str(text) + ".json")
    if not os.path.exists(path):
        available = ", ".join(sorted(os.path.splitext(os.path.basename(p))[0]
                                     for p in os.listdir(THEME_DIR) if p.endswith(".json")))
        raise SystemExit(f"没有主题 {name_or_path!r}；可用：{available}，或传一个 .json 路径")
    return normalize_theme(load_json(path)), os.path.abspath(path)


def blank_layout(prs):
    for layout in prs.slide_layouts:
        if "blank" in (layout.name or "").lower():
            return layout
    for layout in prs.slide_layouts:
        if len(layout.placeholders) == 0:
            return layout
    return prs.slide_layouts[-1]


def layout_for(prs, theme, kind, warning_log=None, page_no=None, brief_page=None):
    layouts = theme.get("layouts") or {}
    target = layouts.get(kind) or layouts.get("*")
    if target:
        for layout in prs.slide_layouts:
            if (layout.name or "") == target:
                return layout
        if warning_log is not None:
            warning_log.add("LAYOUT_MISSING", page=page_no, brief_page=brief_page,
                            material=target, reason=f"母版缺少版式 {target!r}",
                            action="blank_layout")
    return blank_layout(prs)


def clear_slides(prs):
    sld_ids = prs.slides._sldIdLst
    for sld_id in list(sld_ids):
        r_id = sld_id.get(qn("r:id"))
        prs.part.drop_rel(r_id)
        sld_ids.remove(sld_id)
    # 同步清理旧模板残留的 <p14:sectionLst> 与 <p:custShowLst>，防止悬空 slide ID 触发修复提示
    ooxml_utils.cleanup_presentation_slide_refs(prs, clear_all=True)


def strip_placeholders(slide):
    for shape in list(slide.placeholders):
        shape._element.getparent().remove(shape._element)


def _pick_light_on_dark(c):
    """为深色底边选一个高对比浅色文字（优先主题 on_block_muted/on_block，保底浅香槟色）。"""
    for key in ("footnote_on_band", "on_block_muted", "on_block", "on_accent"):
        cand = c.get(key)
        if cand and hex_luma(cand) >= 165:
            return cand
    return "F2ECE1"


def _pick_dark_on_light(c):
    """为浅色底边选一个可读深/中灰文字。"""
    for key in ("dim", "muted", "text"):
        cand = c.get(key)
        if cand and hex_luma(cand) <= 155:
            return cand
    return "4A5568"


def collect_sections(all_pages):
    """提取全篇章节列表：优先使用显式 nav_label / short_title，避免顶栏导航硬截断。"""
    out = []
    for i, p in all_pages:
        if p.get("archetype") != "section":
            continue
        explicit = p.get("nav_label") or p.get("short_title")
        if explicit and str(explicit).strip():
            out.append((i, str(explicit).strip(), True))
        else:
            raw = str(p.get("title") or p.get("number") or f"Section {i}")
            out.append((i, raw, False))
    return out


def _active_section_idx(sections, brief_index):
    active = None
    for entry in sections:
        sec_idx = entry[0]
        if sec_idx < brief_index:
            active = sec_idx
    return active


def add_furniture(ctx, page, index, total, sections=None):
    c = ctx.theme["colors"]
    kind = page.get("archetype", "bullets")
    if kind == "svg" and str(page.get("chrome", "furniture")).strip().lower() == "none":
        return
    dialect = ctx.theme.get("dialect") or (ctx.theme.get("decor") or {}).get("style") or "academic"
    bg_src = getattr(ctx, "_native_bg_source", None)
    has_bg = bool(bg_src) or any(s.name == "a_bg" for s in ctx.slide.shapes)
    flip = bool(page.get("flip", False))

    if ctx.brief.get("page_numbers", True) and index > 1:
        # 根据各主题方言门面页及原生背景图右下角亮度自动选用高对比度页码颜色
        if not has_bg and dialect == "swiss" and kind == "section":
            pg_num_col, pg_den_col = c["on_accent"], c.get("on_block_muted", c["on_accent"])
        elif not has_bg and dialect == "swiss" and kind == "closing":
            pg_num_col, pg_den_col = c["on_block"], c.get("on_block_muted", c["on_block"])
        elif not has_bg and dialect == "morandi" and kind in ("section", "closing"):
            pg_num_col, pg_den_col = c["on_block"], c.get("on_block_muted", c["on_block"])
        else:
            pg_num_col, pg_den_col = c["accent"], c["dim"]
            if bg_src is not None:
                br_luma = sample_region_luma(bg_src, (0.87, 0.92, 0.11, 0.07))
                if br_luma is not None and br_luma < 115 and hex_luma(pg_den_col) < 150:
                    pg_den_col = _pick_light_on_dark(c)
                    if hex_luma(pg_num_col) < 120:
                        pg_num_col = _pick_light_on_dark(c)
        runs = [
            {"text": str(index), "color": pg_num_col, "bold": True},
            {"text": f" / {total}", "color": pg_den_col, "bold": False},
        ]
        add_text(ctx.slide, ctx.full(0.89, 0.94, 0.08, 0.035),
                 [{"text": f"{index} / {total}", "runs": runs}], ctx.theme,
                 name="p_page", size=ctx.ts("page"), color=pg_den_col,
                 align="right", fit=False)

    if page.get("footnote"):
        fn_x = 0.14 if (not has_bg and dialect == "academic" and kind in ("cover", "closing") and not flip) else 0.05
        if page.get("footnote_color"):
            fn_col = str(page["footnote_color"]).lstrip("#")
        elif c.get("footnote_on_band") and bg_src is not None:
            fn_col = c["footnote_on_band"]
        elif not has_bg and dialect == "swiss" and kind in ("section", "closing"):
            fn_col = c.get("on_block_muted", c["on_block"])
        elif not has_bg and dialect == "morandi" and kind in ("section", "closing"):
            fn_col = c.get("on_block_muted", c["on_block"])
        else:
            fn_col = c["dim"]
            if bg_src is not None:
                bl_luma = sample_region_luma(bg_src, (fn_x, 0.92, 0.45, 0.07))
                if bl_luma is not None:
                    if bl_luma < 115 and hex_luma(fn_col) < 155:
                        fn_col = _pick_light_on_dark(c)
                    elif bl_luma > 185 and hex_luma(fn_col) > 180:
                        fn_col = _pick_dark_on_light(c)
        add_text(ctx.slide, ctx.full(fn_x, 0.94, 0.82 - fn_x, 0.035), page["footnote"], ctx.theme,
                 name="f_note", size=ctx.ts("foot"), color=fn_col,
                 fit=False)

    if (sections and len(sections) >= 2
            and ctx.brief.get("nav", True) is not False
            and kind not in ("cover", "section", "closing", "quote")):
        active = _active_section_idx(sections, index)
        n_sec = len(sections)
        # 兼容旧 2-tuple (sec_idx, sec_title) 与新 3-tuple (sec_idx, label, is_explicit)
        norm_secs = [
            (s[0], s[1], s[2] if len(s) >= 3 else False)
            for s in sections
        ]
        max_len = 12 if n_sec <= 3 else (10 if n_sec == 4 else 8)
        sep_txt = "  ·  " if n_sec <= 3 else " · "
        runs = []
        plain_labels = []
        for si, (sec_idx, sec_title, is_explicit) in enumerate(norm_secs):
            label = sec_title.replace("\n", " ").strip()
            if not is_explicit and len(label) > max_len:
                label = label[: max_len - 1] + "…"
            plain_labels.append(label)
            if si > 0:
                runs.append({"text": sep_txt, "color": c["dim"], "bold": False})
            is_cur = (sec_idx == active)
            runs.append({
                "text": label,
                "color": c["accent"] if is_cur else c["dim"],
                "bold": is_cur,
            })
        nav_x, nav_w = (0.45, 0.50) if n_sec <= 3 else (0.30, 0.65)
        add_text(ctx.slide, ctx.full(nav_x, 0.022, nav_w, 0.032),
                 [{"text": sep_txt.join(plain_labels), "runs": runs}],
                 ctx.theme, name="f_nav", size=ctx.ts("foot"), color=c["dim"],
                 align="right", fit=True)


def _run_content_lint(brief, brief_path, *, strict=False, facts_path=None, allow_terms=None):
    """运行内容与逻辑体检；默认只输出摘要，--strict-content 时有 FAIL 直接阻断建页。"""
    import brief_lint

    brief_dir = os.path.dirname(os.path.abspath(brief_path))
    report = brief_lint.lint_brief(
        brief,
        facts_path=facts_path,
        allow_terms=allow_terms,
        strict=False,
        brief_dir=brief_dir,
    )
    if report["failed"] > 0 or report["warned"] > 0:
        for line in brief_lint.format_report_lines(report, max_items=12):
            print(line)
        if strict and report["failed"] > 0:
            raise SystemExit(
                f"内容质量门禁未通过（--strict-content）：fail={report['failed']} "
                f"warn={report['warned']}；请修复 brief.json 后重跑（详见 scripts/brief_lint.py）。"
            )
    elif strict:
        print(f"[brief-lint] PASS: fail=0 warn=0 pages={report['pageCount']}")
    return {
        "ok": report["ok"],
        "failed": report["failed"],
        "warned": report["warned"],
        "summaryByCode": report["summaryByCode"],
    }


def build(brief_path, out_path, template=None, theme_override=None, pages_filter=None,
          template_id=None, template_home=None, clone_engine="ooxml", brand_theme=None,
          strict_content=False, skip_content_lint=False, facts_path=None, allow_terms=None):
    # 本次 build 独占一份记录：二次 build 不会带出上一次的旧告警。
    warning_log = WarningLog()
    if not os.path.exists(brief_path):
        raise SystemExit(f"简报不存在：{os.path.abspath(brief_path)}")
    brief = load_json(brief_path)
    content_lint_summary = None
    if not skip_content_lint and (strict_content or not pages_filter):
        content_lint_summary = _run_content_lint(
            brief,
            brief_path,
            strict=strict_content,
            facts_path=facts_path,
            allow_terms=allow_terms,
        )
    effective_tid = template_id or brief.get("templateId")
    effective_brand = brand_theme or brief.get("brandTheme")
    if effective_tid and not template:
        import template_bind
        return template_bind.build_hybrid(
            brief_path,
            out_path,
            effective_tid,
            template_home=template_home,
            theme_override=theme_override,
            brand_theme=effective_brand,
            pages_filter=pages_filter,
            clone_engine=clone_engine,
            content_lint=content_lint_summary,
        )
    if effective_brand:
        theme_override = effective_brand
    brief_dir = os.path.dirname(os.path.abspath(brief_path))
    out_abs = os.path.abspath(out_path)
    build_dir = os.path.join(os.path.dirname(out_abs), "build")

    if not template and brief.get("template"):
        candidate = brief["template"]
        if not os.path.isabs(candidate):
            candidate = os.path.join(brief_dir, candidate)
        if os.path.exists(candidate):
            template = candidate
        else:
            warning_log.add("TEMPLATE_MISSING", material=candidate,
                            reason="简报里记录的模板不存在", action="theme-fallback")
    if template and not os.path.exists(template):
        raise SystemExit(f"模板不存在：{os.path.abspath(template)}")

    derived_theme_path = (os.path.join(build_dir, "theme_from_template.json")
                          if template and not theme_override else None)
    inventory_path = os.path.join(build_dir, "deck_shapes.json")

    # 契约 §2.2：先确认关键路径互不相同，再做任何落盘（F08：不得覆盖母版）。
    pairs = [(brief_path, out_path),
             (inventory_path, out_path),
             (inventory_path, brief_path)]
    if template:
        pairs.append((template, out_path))
        pairs.append((brief_path, template))
    if derived_theme_path:
        pairs.append((derived_theme_path, out_path))
    safeio.require_distinct(pairs, context="build_deck 路径冲突")

    os.makedirs(build_dir, exist_ok=True)

    user_template = template
    derived_theme = None
    theme_name = theme_override or brief.get("theme")
    if theme_name == "from-template" and not user_template:
        warning_log.add("THEME_FALLBACK", material="from-template",
                        reason="简报声明了 from-template，但没有传 --template",
                        action=DEFAULT_THEME)
        theme_name = DEFAULT_THEME

    theme_path = None
    if user_template:
        prs = Presentation(user_template)
        clear_slides(prs)
        if not theme_override:
            derived_theme = normalize_theme(template_probe.derive(user_template))
            theme = derived_theme
        else:
            theme, theme_path = resolve_theme(theme_name, brief_dir, warning_log=warning_log)
        W = prs.slide_width / 12700.0
        H = prs.slide_height / 12700.0
        using_theme_template = False
    else:
        theme, theme_path = resolve_theme(theme_name, brief_dir, warning_log=warning_log)
        theme_tpl = theme.get("template")
        if theme_tpl:
            tpl_abs = theme_tpl if os.path.isabs(theme_tpl) else os.path.normpath(
                os.path.join(os.path.dirname(theme_path), theme_tpl)
            )
            if os.path.exists(tpl_abs):
                prs = Presentation(tpl_abs)
                clear_slides(prs)
                W = prs.slide_width / 12700.0
                H = prs.slide_height / 12700.0
                using_theme_template = True
            else:
                warning_log.add("TEMPLATE_MISSING", material=tpl_abs,
                                reason="主题配置的母版文件不存在", action="blank-presentation")
                prs = Presentation()
                slide_cfg = brief.get("slide") or {}
                W = float(slide_cfg.get("width_pt", 960))
                H = float(slide_cfg.get("height_pt", 540))
                prs.slide_width = Pt(W)
                prs.slide_height = Pt(H)
                using_theme_template = False
        else:
            prs = Presentation()
            slide_cfg = brief.get("slide") or {}
            W = float(slide_cfg.get("width_pt", 960))
            H = float(slide_cfg.get("height_pt", 540))
            prs.slide_width = Pt(W)
            prs.slide_height = Pt(H)
            using_theme_template = False

    ref = theme.get("reference_size", [960, 540])
    canvas_scale = min(W / float(ref[0]), H / float(ref[1]))
    margin = round(float(theme.get("geometry", {}).get("margin_pt", 48)) * canvas_scale, 1)

    meta = brief.get("meta") if isinstance(brief.get("meta"), dict) else {}
    if meta.get("title"):
        prs.core_properties.title = str(meta["title"])
    if meta.get("subject"):
        prs.core_properties.subject = str(meta["subject"])
    if meta.get("author"):
        prs.core_properties.author = str(meta["author"])

    raw_pages = brief.get("pages")
    if not isinstance(raw_pages, list) or not raw_pages:
        raise SystemExit("简报的 pages 为空：至少需要一页（封面或正文）。")
    for idx_p, item_p in enumerate(raw_pages, 1):
        if not isinstance(item_p, dict):
            raise SystemExit(f"简报第 {idx_p} 页应为对象（dict），实际是 {type(item_p).__name__}")
    all_pages = list(enumerate(raw_pages, 1))
    sections = collect_sections(all_pages)
    total_pages = len(all_pages)
    numbered_pages = all_pages
    if pages_filter:
        wanted = {int(x) for x in pages_filter if str(x).strip()}
        numbered_pages = [(i, p) for i, p in all_pages if i in wanted]
        if not numbered_pages:
            raise SystemExit(f"--pages 没有匹配到任何页：{sorted(wanted)}")

    kinds = {}
    brief_pages = {}
    unit_overrides_by_page = {}
    chart_modes_by_page = {}
    default_layout = blank_layout(prs)
    for index, page in numbered_pages:
        if (
            str(page.get("source") or "").strip().lower() == "svg"
            or page.get("svg_file")
            or page.get("svg")
        ):
            kind = "svg"
        else:
            kind = page.get("archetype") or "bullets"
        fn = archetypes.REGISTRY.get(kind)
        if fn is None:
            raise SystemExit(f"未知版式 {kind!r}；可用：{', '.join(sorted(archetypes.REGISTRY))}")
        out_page = len(prs.slides) + 1
        layout = (
            layout_for(prs, theme, kind, warning_log=warning_log,
                       page_no=out_page, brief_page=index)
            if using_theme_template else default_layout
        )
        slide = prs.slides.add_slide(layout)
        kinds[out_page] = kind
        brief_pages[out_page] = index
        strip_placeholders(slide)
        set_slide_bg(slide, theme["colors"]["bg"])
        ctx = Ctx(slide, theme, brief, brief_dir, build_dir, W, H, margin,
                  warning_log=warning_log, page_no=out_page, brief_page=index)
        fn(ctx, page)
        add_furniture(ctx, page, index, total_pages, sections=sections)
        if page.get("notes"):
            set_slide_notes(slide, page["notes"])
        if ctx.shape_unit_overrides:
            unit_overrides_by_page[out_page] = dict(ctx.shape_unit_overrides)
        if ctx.chart_modes:
            chart_modes_by_page[out_page] = dict(ctx.chart_modes)

    # 先存到同目录唯一暂存文件并读回字节，再与清单/派生主题一起成组提交（避免并发冲突）
    out_dir = os.path.dirname(out_abs)
    os.makedirs(out_dir, exist_ok=True)
    fd, stage_path = tempfile.mkstemp(
        prefix=os.path.basename(out_abs) + ".", suffix=".stage.pptx", dir=out_dir
    )
    os.close(fd)
    deck_bytes = None
    try:
        prs.save(stage_path)
        with open(stage_path, "rb") as fh:
            deck_bytes = fh.read()
    finally:
        if os.path.exists(stage_path):
            try:
                os.remove(stage_path)
            except OSError as exc:
                warning_log.add("STAGE_CLEANUP", material=stage_path,
                                reason=f"暂存文件未能删除：{exc}",
                                action="keep-stage")
    if not deck_bytes:
        raise RuntimeError(f"deck 暂存文件读回为空：{stage_path}")

    inventory = {
        "formatVersion": 2,
        "geometryUnit": "pt",  # 现有 x/y/w/h 由 shape.left/12700 得到，单位是点
        "producer": "build_deck",
        "file": out_abs,
        "widthPt": round(W, 1),
        "heightPt": round(H, 1),
        # 降级必须可被验收消费：稳定代码 + 页号 + 槽位 + 素材 + 原因 + 处置。
        "warnings": list(warning_log.records),
        "degraded": warning_log.degraded,
        "slides": [],
    }
    if content_lint_summary is not None:
        inventory["contentLint"] = content_lint_summary
    page_area = units.page_area_in2(W, H)
    for index, slide in enumerate(prs.slides, 1):
        shapes = []
        kind = kinds.get(index, "bullets")
        for shape in slide.shapes:
            name = shape.name or ""
            role = name.split("_")[0] if "_" in name else name
            item = {
                "name": name,
                "role": role,
                "type": str(shape.shape_type),
                "x": round((shape.left or 0) / 12700.0, 1),
                "y": round((shape.top or 0) / 12700.0, 1),
                "w": round((shape.width or 0) / 12700.0, 1),
                "h": round((shape.height or 0) / 12700.0, 1),
            }
            parsed = semantics.parse_shape(name, kind)
            item["comp"] = parsed["comp"]
            page_units = unit_overrides_by_page.get(index) or {}
            item["unit"] = page_units.get(name) if name in page_units else parsed["unit"]
            page_cmodes = chart_modes_by_page.get(index) or {}
            if name in page_cmodes:
                item["chartRender"] = page_cmodes[name]
            item["area"] = round(units.area_ratio(
                units.to_inches(item["w"], "pt"),
                units.to_inches(item["h"], "pt"),
                page_area), 4)
            if shape.has_text_frame and shape.text_frame.text.strip():
                item["text"] = shape.text_frame.text.strip()[:60]
            shapes.append(item)
        inventory["slides"].append({
            "index": index,
            "archetype": kind,
            "briefPage": brief_pages.get(index, index),
            "shapes": shapes,
        })

    payloads = {out_abs: deck_bytes, inventory_path: inventory}
    if derived_theme is not None and derived_theme_path:
        payloads[derived_theme_path] = derived_theme
    backups = safeio.commit_files(payloads, backup_suffix=".pre-build")
    if backups:
        print("[ok] 已备份旧文件：" + ", ".join(backups))
    if derived_theme is not None and derived_theme_path:
        print(f"[theme] 从模板提取：{derived_theme_path}")
    print(f"[ok] {out_path}  ({len(numbered_pages)} 页, {W:.0f}x{H:.0f}pt)")
    print(f"[ok] 形状清单 {inventory_path}")
    return out_path


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="deck.json -> 静态 PPTX")
    ap.add_argument("--brief", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--template", help="以现有 .pptx 为母版（旧模式：清空原页，沿用尺寸与主题色/字体）")
    ap.add_argument("--template-id", help="方案 B 混合模式：绑定全局模板库中的 template_id（也可在 brief.json 写 templateId）")
    ap.add_argument("--template-home", help="全局模板库路径（默认 ~/.adaptive-pptx/templates）")
    ap.add_argument("--clone-engine", default="ooxml", choices=("ooxml", "com"),
                    help="方案 B 模板页克隆引擎（默认 ooxml；遇复杂 SmartArt 可切 com）")
    ap.add_argument("--theme", help="主题名（assets/themes 下）或主题 JSON 路径")
    ap.add_argument("--brand-theme", help="Brand/Layout 解耦：在绑定 --template-id 的同时覆写为指定品牌主题名或 JSON")
    ap.add_argument("--pages", help="只生成指定页，如 1,2,5（调试用）")
    ap.add_argument("--strict-content", action="store_true",
                    help="建页前强制通过 brief_lint 内容质量门禁（存在 FAIL 直接阻断建页）")
    ap.add_argument("--skip-content-lint", action="store_true",
                    help="跳过建页时的内容质量提示（仅调试/单页快速预览时使用）")
    ap.add_argument("--facts", help="可选：传给 brief_lint 的 source/data_facts.json 路径")
    ap.add_argument("--allow-terms", help="可选：逗号分隔的放行行业术语，透传给 brief_lint")
    args = ap.parse_args(argv)
    if args.pages is not None:
        pages = [x.strip() for x in args.pages.split(",") if x.strip()]
        if not pages:
            print("[fail] --pages 不能为空", file=sys.stderr)
            return 1
    else:
        pages = None
    allow_terms = [t.strip() for t in (args.allow_terms or "").split(",") if t.strip()]
    try:
        build(
            args.brief,
            args.out,
            args.template,
            args.theme,
            pages,
            template_id=args.template_id,
            template_home=args.template_home,
            clone_engine=args.clone_engine,
            brand_theme=args.brand_theme,
            strict_content=args.strict_content,
            skip_content_lint=args.skip_content_lint,
            facts_path=args.facts,
            allow_terms=allow_terms,
        )
    except SystemExit as exc:  # build 用 SystemExit 报告显式输入/主题错误
        message = exc.code if isinstance(exc.code, str) else str(exc.code or "")
        if message:
            print(f"[fail] {message}", file=sys.stderr)
        return 1
    except (safeio.SafeIOError, units.UnitsError, OSError, ValueError) as exc:
        print(f"[fail] {exc}", file=sys.stderr)
        return 1
    except Exception as exc:  # noqa: BLE001 —— CLI 不允许以 traceback 结束（契约 §0.2）
        print(f"[fail] {type(exc).__name__}: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
