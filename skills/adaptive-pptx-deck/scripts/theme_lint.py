"""主题 WCAG 对比度与 v2 schema 校验。

用法：
  python scripts/theme_lint.py --all
  python scripts/theme_lint.py --theme swiss-modern
  python scripts/theme_lint.py path/to/theme.json
"""
from __future__ import annotations

import argparse
import glob
import json
import os
import re
import sys

_HEX6_RE = re.compile(r"^[0-9A-Fa-f]{6}$")
REQUIRED_V2_SECTIONS = ("colors", "fonts")

SKILL_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
THEME_DIR = os.path.join(SKILL_ROOT, "assets", "themes")

CHECKS = (
    ("text", "bg", 7.0),
    ("muted", "bg", 4.5),
    ("on_block", "block", 4.5),
    ("on_accent", "accent", 4.5),
    ("accent", "bg", 3.0),
)

OPTIONAL_CHECKS = (
    ("on_warn", "warn", 4.5),
    ("on_block_muted", "block", 3.0),
)


def _channel(v: int) -> float:
    c = v / 255.0
    return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4


def luminance(hex_color: str) -> float:
    if not isinstance(hex_color, str):
        raise ValueError(f"非法颜色值：{hex_color!r}")
    h = hex_color.strip().lstrip("#")
    if not _HEX6_RE.match(h):
        raise ValueError(f"非法颜色值：{hex_color!r}")
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return 0.2126 * _channel(r) + 0.7152 * _channel(g) + 0.0722 * _channel(b)


def contrast_ratio(c1: str, c2: str) -> float:
    l1, l2 = luminance(c1), luminance(c2)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def lint_theme_dict(data: dict) -> tuple[bool, list[str]]:
    if not isinstance(data, dict):
        return False, [f"  [fail] 主题 JSON 顶层必须是对象（dict），得到 {type(data).__name__}"]
    msgs: list[str] = []
    ok = True
    for key in REQUIRED_V2_SECTIONS:
        if key in data and not isinstance(data.get(key), dict):
            ok = False
            msgs.append(f"  [fail] 主题字段 {key} 必须是对象（dict）")
    colors = data.get("colors")
    if not isinstance(colors, dict):
        return False, msgs + ["  [fail] 缺少或非法的 colors 对象"]

    for fg, bg, minimum in CHECKS:
        if fg not in colors or bg not in colors:
            ok = False
            msgs.append(f"  [fail] 缺少颜色键：{fg} / {bg}")
            continue
        try:
            ratio = contrast_ratio(colors[fg], colors[bg])
        except (ValueError, TypeError) as exc:
            ok = False
            msgs.append(f"  [fail] {fg}/{bg} 颜色格式非法：{exc}")
            continue
        status = "ok" if ratio >= minimum else "fail"
        if ratio < minimum:
            ok = False
        msgs.append(f"  [{status:4s}] {fg}/{bg} ({colors[fg]}/{colors[bg]}): {ratio:.2f} >= {minimum:.1f}")

    for fg, bg, minimum in OPTIONAL_CHECKS:
        if fg in colors and bg in colors:
            try:
                ratio = contrast_ratio(colors[fg], colors[bg])
            except (ValueError, TypeError) as exc:
                ok = False
                msgs.append(f"  [fail] {fg}/{bg} 颜色格式非法：{exc}")
                continue
            status = "ok" if ratio >= minimum else "fail"
            if ratio < minimum:
                ok = False
            msgs.append(f"  [{status:4s}] {fg}/{bg} ({colors[fg]}/{colors[bg]}): {ratio:.2f} >= {minimum:.1f}")

    return ok, msgs


def lint_theme(path: str) -> tuple[bool, list[str]]:
    with open(path, "r", encoding="utf-8-sig") as fh:
        data = json.load(fh)
    return lint_theme_dict(data)


def _resolve_targets(args) -> list[str]:
    targets: list[str] = []
    if args.all:
        targets.extend(sorted(glob.glob(os.path.join(THEME_DIR, "*.json"))))
    if args.theme:
        raw = args.theme
        if raw.endswith(".json") or os.sep in raw or (os.altsep and os.altsep in raw):
            p = raw
        else:
            p = os.path.join(THEME_DIR, f"{raw}.json")
        targets.append(p)
    for item in args.paths:
        targets.append(item)
    dedup: list[str] = []
    seen: set[str] = set()
    for p in targets:
        k = os.path.normcase(os.path.abspath(p))
        if k not in seen:
            seen.add(k)
            dedup.append(p)
    return dedup


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="检查主题 WCAG 对比度")
    ap.add_argument("paths", nargs="*", help="主题 JSON 路径")
    ap.add_argument("--theme", help="内置主题名")
    ap.add_argument("--all", action="store_true", help="检查 assets/themes/*.json 全部主题")
    args = ap.parse_args(argv)

    targets = _resolve_targets(args)
    if not targets:
        ap.print_help(sys.stderr)
        return 2

    all_ok = True
    for path in targets:
        if not os.path.exists(path):
            print(f"[fail] 文件不存在：{path}", file=sys.stderr)
            all_ok = False
            continue
        name = os.path.splitext(os.path.basename(path))[0]
        try:
            ok, msgs = lint_theme(path)
        except Exception as exc:
            print(f"[fail] {name}: {exc}", file=sys.stderr)
            all_ok = False
            continue
        tag = "PASS" if ok else "FAIL"
        print(f"[{tag}] {name} ({path})")
        for line in msgs:
            print(line)
        if not ok:
            all_ok = False
    return 0 if all_ok else 1


if __name__ == "__main__":
    sys.exit(main())
