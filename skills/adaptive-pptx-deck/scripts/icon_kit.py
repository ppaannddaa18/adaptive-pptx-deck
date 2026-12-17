"""离线原生矢量图标引擎：把 24×24 SVG 路径编译为单个原生 ``<p:sp><a:custGeom>``。

特性：
- 零外部依赖、零位图缩放锯齿、零 ``p:grpSp`` 嵌套（单个形状承载多条子路径，天然兼容 Morph 与动效）；
- 内置 80+ 商务/科技/教育/流程高频图标与中英文别名表（``assets/icons/tabler_paths.json``）；
- 自动按 ``theme.json`` 着色，在 PowerPoint 中可直接改线色与大小。
"""
from __future__ import annotations

import json
import os
from functools import lru_cache
from typing import Any

import svg_to_dml

_SKILL_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
_ICON_DB_PATH = os.path.join(_SKILL_ROOT, "assets", "icons", "tabler_paths.json")


@lru_cache(maxsize=1)
def _load_icon_db() -> dict[str, Any]:
    with open(_ICON_DB_PATH, "r", encoding="utf-8") as fh:
        db = json.load(fh)
    icons = db.get("icons") or {}
    raw_aliases = db.get("aliases") or {}
    aliases_low: dict[str, str] = {}
    cjk_aliases: list[tuple[str, str]] = []
    for k, target in raw_aliases.items():
        if target not in icons:
            continue
        aliases_low[str(k).strip().lower()] = target
        if len(k) >= 2 and any(ord(ch) >= 0x2E80 for ch in k):
            cjk_aliases.append((k, target))
    db["_aliases_low"] = aliases_low
    db["_cjk_aliases"] = cjk_aliases
    return db


def list_icons() -> list[str]:
    """返回全部可用规范图标名列表。"""
    return sorted((_load_icon_db().get("icons") or {}).keys())


def resolve_icon_name(name: str) -> str | None:
    """把中英文图标名或别名解析为规范图标键；找不到返回 None。"""
    if not name:
        return None
    db = _load_icon_db()
    icons = db.get("icons") or {}
    aliases_low = db.get("_aliases_low") or {}
    cjk_aliases = db.get("_cjk_aliases") or []
    raw = str(name).strip()
    if raw in icons:
        return raw
    low = raw.lower().replace("_", "-").replace(" ", "-")
    if low in icons:
        return low
    raw_low = raw.lower()
    if raw_low in aliases_low:
        return aliases_low[raw_low]
    if low in aliases_low:
        return aliases_low[low]
    # 子串模糊匹配：仅限 CJK 中文别名（避免 "AI" 等短英文误命中 "EMAIL"/"BRAIN"）
    for k, target in cjk_aliases:
        if k in raw:
            return target
    if len(low) >= 3:
        # 按连字符词边界匹配，防止 "block"→"lock"、"startup"→"star" 等短键子串误命中
        low_tokens = set(t for t in low.split("-") if t)
        for k in icons:
            k_tokens = set(t for t in k.split("-") if t)
            if low in k_tokens or k in low_tokens:
                return k
    return None


def add_icon(
    slide,
    box: tuple[float, float, float, float],
    icon_name: str,
    theme: dict[str, Any],
    *,
    color: str | None = None,
    stroke_width: float = 1.8,
    fill: str | None = None,
    name: str = "q_icon0",
    opacity: float = 1.0,
):
    """在 ``box=(x, y, w, h)``（单位 pt）内绘制原生矢量图标，返回 ``Shape`` 对象。

    找不到对应图标时返回 ``None``（调用方可优雅退回数字徽章或记录告警）。
    """
    canon = resolve_icon_name(icon_name)
    if canon is None:
        return None
    db = _load_icon_db()
    paths = (db.get("icons") or {}).get(canon) or []
    if not paths:
        return None
    vb = float(db.get("viewBox", 24))
    stroke_col = str(color or ((theme or {}).get("colors") or {}).get("accent") or "1F1F1F").lstrip("#")
    return svg_to_dml.add_custom_paths_shape(
        slide,
        box,
        paths,
        viewbox=(0.0, 0.0, vb, vb),
        name=name,
        fill=fill,
        stroke=stroke_col,
        stroke_width=stroke_width,
        stroke_opacity=opacity,
        line_cap="rnd",
        line_join="round",
    )
