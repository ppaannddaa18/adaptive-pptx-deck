"""版式原型包：从单体 archetypes.py 拆分为 common / frontmatter / layouts / data_pages。

对外保持 100% 兼容：``import archetypes`` 后 ``REGISTRY`` 与全部 17 个版式函数及辅助原语均可直接访问。
"""
from __future__ import annotations

from .common import *  # noqa: F401,F403
from .common import (  # noqa: F401
    _bg_image, _block, _c, _card, _col, _cover_watermark, _dialect,
    _draw_takeaway_strip, _eff, _est_lines, _figure, _format_unit,
    _header, _is_dark, _item_body, _item_head, _scrim_overlay,
    _side_image_card, _try_item_icon, _ts, _watermark,
)
from .frontmatter import closing, cover, quote, section
from .layouts import (
    agenda,
    bignumber,
    bullets,
    compare,
    grid,
    kpis,
    matrix,
    process,
    split,
    steps,
    timeline,
)
from .data_pages import _draw_svg_placeholder, svg, table

REGISTRY = {
    "cover": cover,
    "section": section,
    "agenda": agenda,
    "kpis": kpis,
    "split": split,
    "process": process,
    "steps": steps,
    "compare": compare,
    "timeline": timeline,
    "bullets": bullets,
    "closing": closing,
    "quote": quote,
    "bignumber": bignumber,
    "grid": grid,
    "matrix": matrix,
    "table": table,
    "svg": svg,
}
