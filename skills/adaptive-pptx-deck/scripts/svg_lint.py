"""受控 SVG 静态门禁（对标 ppt-master 的 svg_quality_checker）。

在进入 ``svg_to_dml.py`` 编译前对受控 SVG 做确定性检查：
1. XML 合法性、根节点 ``<svg>``、合法正数 ``viewBox``；
2. 禁止标签硬拦截（``foreignObject`` / ``script`` / ``mask`` / ``filter`` / ``fe*`` / ``animate*`` / ``style`` / ``iframe``）；
3. 主题令牌未展开拦截（残留 ``{{...}}`` 或 ``var(--...)``）；
4. 禁止外链图片 URL 与无文本整页位图伪装（≥85% 面积且 0 文本）；
5. 路径 ``d`` 语法校验、极小字号拦截（<6pt 报错、<8pt 告警）；
6. 显式 ``data-role`` 角色前缀合法性与唯一性校验；
7. 越界元素拦截、左侧 Morph 进度轨净空告警、``#icon:`` 图标名校验。

用法：
  python scripts/svg_lint.py --svg page.svg [--theme swiss-modern] [--json report.json]
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
from typing import Any
from xml.etree import ElementTree as ET

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

import icon_kit  # noqa: E402
import svg_to_dml  # noqa: E402

FORBIDDEN_TAGS = frozenset({
    "foreignObject",
    "script",
    "style",
    "mask",
    "filter",
    "animate",
    "animateTransform",
    "animateMotion",
    "set",
    "iframe",
    "video",
    "audio",
    "embed",
    "object",
})

UNRESOLVED_BRACE_RE = re.compile(r"\{\{\s*[a-zA-Z0-9_]+\s*\}\}")
UNRESOLVED_VAR_RE = re.compile(r"var\(\s*--[a-zA-Z0-9_-]+\s*\)")


def lint_svg(
    svg_text: str,
    theme: dict[str, Any] | None = None,
    *,
    base_dir: str | None = None,
) -> dict[str, Any]:
    """校验受控 SVG 字符串，返回 ``{ok, errors, warnings, stats}``。"""
    errors: list[str] = []
    warnings: list[str] = []
    stats = {"elements": 0, "texts": 0, "images": 0, "paths": 0, "icons": 0}

    if not isinstance(svg_text, str) or not svg_text.strip():
        return {"ok": False, "errors": ["SVG 内容为空"], "warnings": [], "stats": stats}

    expanded = svg_to_dml.expand_theme_tokens(svg_text, theme) if theme else svg_text
    leftover_b = UNRESOLVED_BRACE_RE.findall(expanded)
    leftover_v = UNRESOLVED_VAR_RE.findall(expanded)
    if leftover_b or leftover_v:
        msg = f"存在未解析的主题令牌：{sorted(set(leftover_b + leftover_v))[:6]}"
        if theme:
            errors.append(msg)
        else:
            warnings.append(msg + "（未传 --theme，无法校验令牌是否合法）")

    if re.search(r"<!\s*(?:DOCTYPE|ENTITY)\b", expanded, re.I):
        return {"ok": False, "errors": ["安全拦截：禁止在 SVG 中包含 <!DOCTYPE> 或 <!ENTITY> 声明"], "warnings": [], "stats": stats}

    try:
        root = ET.fromstring(expanded)
    except ET.ParseError as exc:
        return {"ok": False, "errors": [f"SVG XML 语法错误：{exc}"], "warnings": [], "stats": stats}

    if svg_to_dml.strip_ns(root.tag) != "svg":
        errors.append(f"根节点必须是 <svg>，实际是 <{svg_to_dml.strip_ns(root.tag)}>")
        return {"ok": False, "errors": errors, "warnings": warnings, "stats": stats}

    try:
        vx, vy, vw, vh = svg_to_dml._parse_viewbox(root)
    except ValueError as exc:
        errors.append(str(exc))
        vx, vy, vw, vh = 0.0, 0.0, 960.0, 540.0

    vb_area = max(1.0, vw * vh)
    seen_roles: set[str] = set()
    large_image_area = 0.0
    total_image_area = 0.0
    defs_symbols: dict[str, ET.Element] = {}
    for el in root.iter():
        eid = (el.get("id") or "").strip()
        if eid and svg_to_dml.strip_ns(el.tag) not in ("linearGradient", "radialGradient", "clipPath", "marker", "stop"):
            defs_symbols[eid] = el
    use_expansions = 0
    MAX_USE_EXPANSIONS = 500
    MAX_LINT_ELEMENTS = 2000

    def _check_bbox(tag_label: str, x_min: float, y_min: float, x_max: float, y_max: float,
                    role_name: str, *, check_rail: bool = True) -> None:
        if x_max <= vx or y_max <= vy or x_min >= vx + vw or y_min >= vy + vh:
            errors.append(f"<{tag_label}> 完全落在画布之外：({x_min:.1f},{y_min:.1f},{x_max - x_min:.1f},{y_max - y_min:.1f})")
            return
        if check_rail:
            area_r = ((x_max - x_min) * (y_max - y_min)) / vb_area
            if area_r < 0.85 and x_min < vx + 10.0 and not role_name.startswith("a_"):
                warnings.append(f"前景 <{tag_label}> 左边缘 x={x_min:.1f} 侵入左侧 Morph 进度轨净空（建议 >= 10）")

    def _walk(
        node: ET.Element,
        mat: tuple[float, ...],
        inherited_fs: float,
        *,
        in_defs: bool = False,
        use_stack: frozenset[str] = frozenset(),
    ) -> None:
        nonlocal large_image_area, total_image_area, use_expansions
        if stats["elements"] >= MAX_LINT_ELEMENTS:
            if not any("元素总数超过上限" in e for e in errors):
                errors.append(f"SVG 展开后元素总数超过上限（>{MAX_LINT_ELEMENTS}），疑似 <use> 指数爆炸或过度复杂")
            return
        tag = svg_to_dml.strip_ns(node.tag)
        if tag in FORBIDDEN_TAGS or tag.startswith("fe"):
            errors.append(f"禁止使用的 SVG 标签：<{tag}>（见 references/svg-contract.md）")
            return
        if tag in ("defs", "symbol", "clipPath", "marker"):
            # 必须穿透检查 <defs> 等容器的子节点，防止 <filter>/<fe*>/<mask>/<style>/<script> 绕过门禁
            for ch in node:
                _walk(ch, mat, inherited_fs, in_defs=True, use_stack=use_stack)
            return
        if tag in ("title", "desc", "metadata", "linearGradient", "radialGradient", "stop"):
            return
        if in_defs:
            for ch in node:
                _walk(ch, mat, inherited_fs, in_defs=True, use_stack=use_stack)
            return

        cur_mat = svg_to_dml.mat_mul(mat, svg_to_dml.parse_transform(node.get("transform")))
        style = svg_to_dml.parse_style(node.get("style"))
        disp = (style.get("display") or node.get("display") or "").strip().lower()
        vis = (style.get("visibility") or node.get("visibility") or "").strip().lower()
        if disp == "none" or vis == "hidden":
            return
        raw_fs = style.get("font-size") or node.get("font-size")
        cur_fs = svg_to_dml.parse_length(raw_fs, inherited_fs, ref=inherited_fs, em_base=inherited_fs) if raw_fs is not None else inherited_fs

        explicit_role = (node.get("data-role") or "").strip()
        if explicit_role:
            if not svg_to_dml.VALID_ROLE_NAME_RE.fullmatch(explicit_role):
                errors.append(f"非法 data-role 命名：{explicit_role!r}（须满足 角色前缀_语义，如 r_card0）")
            elif not use_stack:
                if explicit_role in seen_roles:
                    errors.append(f"重复的 data-role：{explicit_role!r}（全页形状名必须唯一）")
                else:
                    seen_roles.add(explicit_role)
        else:
            eid = (node.get("id") or "").strip()
            if eid and svg_to_dml.VALID_ROLE_NAME_RE.fullmatch(eid):
                if not use_stack:
                    if eid in seen_roles:
                        errors.append(f"重复的角色 id：{eid!r}（全页形状名必须唯一）")
                    else:
                        seen_roles.add(eid)
                explicit_role = eid

        if tag in ("svg", "g"):
            for ch in node:
                _walk(ch, cur_mat, cur_fs, in_defs=False, use_stack=use_stack)
            return

        stats["elements"] += 1
        scale_f = svg_to_dml.mat_scale_factor(cur_mat)

        if tag == "path":
            stats["paths"] += 1
            d = node.get("d") or ""
            try:
                subs = svg_to_dml.parse_svg_path(d)
                _, (bx, by, bw, bh) = svg_to_dml._transform_subpaths(subs, cur_mat)
                _check_bbox("path", bx, by, bx + bw, by + bh, explicit_role, check_rail=False)
            except ValueError as exc:
                errors.append(f"<path> d 属性语法错误：{exc}")

        elif tag == "rect":
            x0 = svg_to_dml.parse_length(node.get("x"), 0.0, ref=vw, em_base=cur_fs)
            y0 = svg_to_dml.parse_length(node.get("y"), 0.0, ref=vh, em_base=cur_fs)
            rw = svg_to_dml.parse_length(node.get("width"), 0.0, ref=vw, em_base=cur_fs)
            rh = svg_to_dml.parse_length(node.get("height"), 0.0, ref=vh, em_base=cur_fs)
            if rw <= 0 or rh <= 0:
                warnings.append(f"<rect> 宽高非正：w={rw}, h={rh}")
                return
            corners = [
                svg_to_dml.apply_mat(cur_mat, x0, y0),
                svg_to_dml.apply_mat(cur_mat, x0 + rw, y0),
                svg_to_dml.apply_mat(cur_mat, x0 + rw, y0 + rh),
                svg_to_dml.apply_mat(cur_mat, x0, y0 + rh),
            ]
            xs = [pt[0] for pt in corners]
            ys = [pt[1] for pt in corners]
            _check_bbox("rect", min(xs), min(ys), max(xs), max(ys), explicit_role, check_rail=True)

        elif tag in ("circle", "ellipse"):
            cx0 = svg_to_dml.parse_length(node.get("cx"), 0.0, ref=vw, em_base=cur_fs)
            cy0 = svg_to_dml.parse_length(node.get("cy"), 0.0, ref=vh, em_base=cur_fs)
            if tag == "circle":
                rx0 = ry0 = svg_to_dml.parse_length(node.get("r"), 0.0, ref=min(vw, vh), em_base=cur_fs)
            else:
                rx0 = svg_to_dml.parse_length(node.get("rx"), 0.0, ref=vw, em_base=cur_fs)
                ry0 = svg_to_dml.parse_length(node.get("ry"), 0.0, ref=vh, em_base=cur_fs)
            if rx0 <= 0 or ry0 <= 0:
                warnings.append(f"<{tag}> 半径非正：rx={rx0}, ry={ry0}")
                return
            corners = [
                svg_to_dml.apply_mat(cur_mat, cx0 - rx0, cy0 - ry0),
                svg_to_dml.apply_mat(cur_mat, cx0 + rx0, cy0 - ry0),
                svg_to_dml.apply_mat(cur_mat, cx0 + rx0, cy0 + ry0),
                svg_to_dml.apply_mat(cur_mat, cx0 - rx0, cy0 + ry0),
            ]
            xs = [pt[0] for pt in corners]
            ys = [pt[1] for pt in corners]
            _check_bbox(tag, min(xs), min(ys), max(xs), max(ys), explicit_role, check_rail=True)

        elif tag == "line":
            p1 = svg_to_dml.apply_mat(cur_mat, svg_to_dml.parse_length(node.get("x1"), 0.0, ref=vw, em_base=cur_fs),
                                      svg_to_dml.parse_length(node.get("y1"), 0.0, ref=vh, em_base=cur_fs))
            p2 = svg_to_dml.apply_mat(cur_mat, svg_to_dml.parse_length(node.get("x2"), 0.0, ref=vw, em_base=cur_fs),
                                      svg_to_dml.parse_length(node.get("y2"), 0.0, ref=vh, em_base=cur_fs))
            _check_bbox("line", min(p1[0], p2[0]), min(p1[1], p2[1]),
                        max(p1[0], p2[0]), max(p1[1], p2[1]), explicit_role, check_rail=False)

        elif tag in ("polygon", "polyline"):
            nums = [float(v) for v in re.findall(r"[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?", node.get("points") or "")]
            if len(nums) >= 4:
                pts = [svg_to_dml.apply_mat(cur_mat, nums[i], nums[i + 1]) for i in range(0, len(nums) - 1, 2)]
                xs = [pt[0] for pt in pts]
                ys = [pt[1] for pt in pts]
                _check_bbox(tag, min(xs), min(ys), max(xs), max(ys), explicit_role, check_rail=True)

        elif tag == "text":
            stats["texts"] += 1
            eff_fs = cur_fs * scale_f
            if eff_fs < 6.0:
                errors.append(f"<text> 字号过小（{eff_fs:.1f}pt < 6pt）")
            elif eff_fs < 8.0:
                warnings.append(f"<text> 字号偏小（{eff_fs:.1f}pt < 8pt）")
            # 递归校验嵌套 <tspan> 中的非法标签与极小字号
            for desc in node.iter():
                if desc is node:
                    continue
                dtag = svg_to_dml.strip_ns(desc.tag)
                if dtag in FORBIDDEN_TAGS or dtag.startswith("fe"):
                    errors.append(f"<text> 内禁止使用标签：<{dtag}>")
                    continue
                if dtag == "tspan":
                    dstyle = svg_to_dml.parse_style(desc.get("style"))
                    dfs_raw = dstyle.get("font-size") or desc.get("font-size")
                    if dfs_raw is not None:
                        dfs = svg_to_dml.parse_length(dfs_raw, cur_fs, ref=cur_fs, em_base=cur_fs) * scale_f
                        if dfs < 6.0:
                            errors.append(f"<tspan> 字号过小（{dfs:.1f}pt < 6pt）")
                        elif dfs < 8.0:
                            warnings.append(f"<tspan> 字号偏小（{dfs:.1f}pt < 8pt）")
            tx0 = svg_to_dml.parse_length(node.get("x"), 0.0, ref=vw, em_base=cur_fs)
            ty0 = svg_to_dml.parse_length(node.get("y"), 0.0, ref=vh, em_base=cur_fs)
            px, py = svg_to_dml.apply_mat(cur_mat, tx0, ty0)
            if px < vx - vw * 0.2 or px > vx + vw * 1.2 or py < vy - vh * 0.2 or py > vy + vh * 1.2:
                errors.append(f"<text> 坐标严重越界：({px:.1f},{py:.1f})")
            elif px < vx + 10.0 and str(node.get("text-anchor") or "start").lower() == "start":
                warnings.append(f"<text> 左边缘 x={px:.1f} 侵入左侧 Morph 进度轨净空（建议 >= 10）")

        elif tag == "image":
            stats["images"] += 1
            href = (node.get(f"{{{svg_to_dml.XLINK_NS}}}href") or node.get("href") or "").strip()
            if not href:
                errors.append("<image> 缺少 href")
            elif href.lower().startswith(("http://", "https://", "file://", "ftp://")):
                errors.append(f"<image> 禁止外链或非本地路径 URL：{href[:60]}")
            elif href.lower().startswith("data:"):
                errors.append("<image> 禁止内联 data URI 位图（请使用本地素材或矢量图形）")
            elif base_dir:
                full = href if os.path.isabs(href) else os.path.normpath(os.path.join(base_dir, href))
                if not os.path.isfile(full):
                    errors.append(f"<image> 本地图片文件不存在：{full}")
            iw = svg_to_dml.parse_length(node.get("width"), 0.0, ref=vw, em_base=cur_fs) * scale_f
            ih = svg_to_dml.parse_length(node.get("height"), 0.0, ref=vh, em_base=cur_fs) * scale_f
            img_ratio = max(0.0, (iw * ih) / vb_area)
            large_image_area = max(large_image_area, img_ratio)
            total_image_area += min(1.0, img_ratio)

        elif tag == "use":
            href = (node.get(f"{{{svg_to_dml.XLINK_NS}}}href") or node.get("href") or "").strip()
            if href.startswith("#icon:"):
                stats["icons"] += 1
                icon_key = href[len("#icon:"):].strip()
                if icon_kit.resolve_icon_name(icon_key) is None:
                    errors.append(f"<use> 引用了未知内置图标：{icon_key!r}")
            elif href.startswith("#") and href[1:] in defs_symbols:
                ref_id = href[1:]
                if ref_id in use_stack:
                    errors.append(f"<use> 存在循环引用：#{ref_id}")
                    return
                use_expansions += 1
                if use_expansions > MAX_USE_EXPANSIONS:
                    if not any("<use> 展开次数超过上限" in e for e in errors):
                        errors.append(f"<use> 展开次数超过上限（>{MAX_USE_EXPANSIONS}），疑似 DAG 指数爆炸")
                    return
                ref_el = defs_symbols[ref_id]
                ux = svg_to_dml.parse_length(node.get("x"), 0.0, ref=vw, em_base=cur_fs)
                uy = svg_to_dml.parse_length(node.get("y"), 0.0, ref=vh, em_base=cur_fs)
                use_mat = svg_to_dml.mat_mul(cur_mat, (1.0, 0.0, 0.0, 1.0, ux, uy))
                next_stack = use_stack | {ref_id}
                if svg_to_dml.strip_ns(ref_el.tag) == "symbol":
                    vb_attr = ref_el.get("viewBox")
                    if vb_attr and (node.get("width") is not None or node.get("height") is not None):
                        try:
                            svx, svy, svw, svh = svg_to_dml._parse_viewbox(ref_el)
                            raw_uw = node.get("width")
                            raw_uh = node.get("height")
                            uw = svg_to_dml.parse_length(raw_uw, svw, ref=vw, em_base=cur_fs) if raw_uw is not None else None
                            uh = svg_to_dml.parse_length(raw_uh, svh, ref=vh, em_base=cur_fs) if raw_uh is not None else None
                            if uw is not None and uh is None:
                                uh = uw * (svh / svw)
                            elif uh is not None and uw is None:
                                uw = uh * (svw / svh)
                            if uw and uh and svw > 0 and svh > 0:
                                use_mat = svg_to_dml.mat_mul(
                                    use_mat,
                                    (uw / svw, 0.0, 0.0, uh / svh, -svx * (uw / svw), -svy * (uh / svh)),
                                )
                        except ValueError:
                            pass
                    for ch in ref_el:
                        _walk(ch, use_mat, cur_fs, in_defs=False, use_stack=next_stack)
                else:
                    _walk(ref_el, use_mat, cur_fs, in_defs=False, use_stack=next_stack)

    _walk(root, svg_to_dml.IDENTITY, 12.0)

    if max(large_image_area, total_image_area) >= 0.85 and stats["texts"] == 0:
        errors.append("疑似整页位图伪装（位图面积占比 >= 85% 且无任何 <text> 节点），违反原生可编辑红线")
    if stats["elements"] == 0:
        errors.append("SVG 不包含任何可见图形元素")

    return {
        "ok": len(errors) == 0,
        "errors": errors,
        "warnings": warnings,
        "stats": stats,
    }


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="受控 SVG 静态门禁（svg_lint）")
    ap.add_argument("--svg", required=True, help="SVG 文件路径")
    ap.add_argument("--theme", help="可选主题名或 theme.json 路径（用于展开主题令牌校验）")
    ap.add_argument("--json", help="可选输出 JSON 报告路径")
    args = ap.parse_args(argv)

    if not os.path.isfile(args.svg):
        print(f"[fail] SVG 文件不存在：{args.svg}", file=sys.stderr)
        return 1

    theme = None
    if args.theme:
        import build_deck
        theme, _ = build_deck.resolve_theme(args.theme, os.path.dirname(os.path.abspath(args.svg)))

    with open(args.svg, "r", encoding="utf-8-sig") as fh:
        raw = fh.read()

    report = lint_svg(raw, theme=theme, base_dir=os.path.dirname(os.path.abspath(args.svg)))
    if args.json:
        os.makedirs(os.path.dirname(os.path.abspath(args.json)), exist_ok=True)
        with open(args.json, "w", encoding="utf-8") as fh:
            json.dump(report, fh, ensure_ascii=False, indent=2)

    for w in report["warnings"]:
        print(f"[warn] {w}")
    for e in report["errors"]:
        print(f"[fail] {e}", file=sys.stderr)
    if report["ok"]:
        st = report["stats"]
        print(
            f"[ok] svg_lint PASS: {args.svg} "
            f"(elements={st['elements']}, texts={st['texts']}, paths={st['paths']}, icons={st['icons']})"
        )
        return 0
    return 1


if __name__ == "__main__":
    sys.exit(main())
