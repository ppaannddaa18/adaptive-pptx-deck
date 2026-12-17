"""inventory 单位规范化：pt / in 几何统一为英寸，并给出无量纲面积比例。

契约（详见 ``references/schemas.md``）：

- inventory 顶层必须声明 ``geometryUnit``（``"pt"`` / ``"in"``）与 ``formatVersion``；
- 页面积恒由 ``widthPt × heightPt``（点）换算为英寸²：
  ``(widthPt / 72) × (heightPt / 72)``；
- 每个形状的 ``area`` 是无量纲比例：
  ``宽(in) × 高(in) / 页面积(in²)``；
- 禁止跨单位相除：本模块先把几何换算成英寸，再做除法；
- 缺 ``geometryUnit`` 时只接受已知 ``producer`` 的显式声明
  （``build_deck`` → ``pt``，``retrofit/inventory`` → ``in``），否则抛
  ``UnitsError``，绝不按猜测处理。

本模块只依赖标准库；``normalize_inventory`` 不修改输入，返回规范化副本。
"""

from __future__ import annotations

import math
from collections.abc import Mapping

__all__ = [
    "UnitsError",
    "POINTS_PER_INCH",
    "FORMAT_VERSION",
    "GEOMETRY_UNITS",
    "AREA_SANITY_MAX",
    "resolve_geometry_unit",
    "to_inches",
    "page_area_in2",
    "area_ratio",
    "normalize_inventory",
]

POINTS_PER_INCH = 72.0
FORMAT_VERSION = 2
GEOMETRY_UNITS = ("pt", "in")
#: 无量纲面积比例的合理上限；超过它通常意味着把 in² 或 pt² 的面积直接写了进来。
AREA_SANITY_MAX = 2.0

#: 旧产物的 producer → 几何单位。只覆盖本技能自己的两个生产者；
#: 其余来源一律要求显式声明 geometryUnit。
_PRODUCER_UNITS = {
    "build_deck": "pt",
    "retrofit/inventory": "in",
}


class UnitsError(ValueError):
    """inventory 单位契约不满足：缺声明、未知单位、跨单位或数值非法。"""


# ---------------------------------------------------------------- 基础换算


def _normalize_unit(unit, where: str = "geometryUnit") -> str:
    """把单位名规范成 ``"pt"`` / ``"in"``；大小写和首尾空白不敏感。"""
    if not isinstance(unit, str):
        raise UnitsError(f"{where} 必须是字符串 'pt' 或 'in'，得到 {type(unit).__name__}")
    text = unit.strip().lower()
    if text not in GEOMETRY_UNITS:
        raise UnitsError(f"{where} 只支持 'pt' 或 'in'，得到 {unit!r}")
    return text


def _number(value, where: str) -> float:
    """校验有限数字；bool 不算数字，NaN/Infinity 一律拒绝。"""
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise UnitsError(f"{where} 必须是数字，得到 {type(value).__name__}: {value!r}")
    number = float(value)
    if not math.isfinite(number):
        raise UnitsError(f"{where} 必须是有限数字：{value!r}")
    return number


def _producer_unit(producer) -> str | None:
    """按 producer 声明推断几何单位；只认已知生产者，其余返回 ``None``。"""
    if not isinstance(producer, str):
        return None
    text = producer.strip().replace("\\", "/").lower()
    if text.endswith(".py"):
        text = text[:-3]
    for key, unit in _PRODUCER_UNITS.items():
        if text == key or text.endswith("/" + key):
            return unit
    return None


def resolve_geometry_unit(inventory: Mapping) -> tuple[str, str]:
    """返回 ``(unit, source)``。

    ``source`` 取值：

    - ``"declared"``：inventory 自己声明了 ``geometryUnit``；
    - ``"producer"``：缺声明，但 ``producer`` 是已知生产者，按其声明推断；
    - 其余情况抛 ``UnitsError``（``formatVersion=2`` 缺 ``geometryUnit`` 时直接拒绝，
      不再回退到 producer）。
    """
    if not isinstance(inventory, Mapping):
        raise UnitsError("inventory 必须是 JSON 对象（dict）")
    declared = inventory.get("geometryUnit")
    if declared is not None:
        return _normalize_unit(declared), "declared"
    version = inventory.get("formatVersion")
    if version is not None:
        if isinstance(version, bool) or not isinstance(version, int):
            raise UnitsError(f"formatVersion 必须是整数，得到 {type(version).__name__}: {version!r}")
        if version > FORMAT_VERSION:
            raise UnitsError(
                f"不支持的 formatVersion={version}（本模块最高支持 {FORMAT_VERSION}）；"
                "请升级消费方，不要按旧规则解释新格式")
        if version >= FORMAT_VERSION:
            raise UnitsError(
                f"formatVersion={version} 的 inventory 必须显式声明 geometryUnit（'pt' 或 'in'）")
    inferred = _producer_unit(inventory.get("producer"))
    if inferred is not None:
        return inferred, "producer"
    raise UnitsError(
        "inventory 缺少 geometryUnit，且无法从 producer 推断；"
        "已知 producer：build_deck→pt、retrofit/inventory→in。"
        "请显式声明 geometryUnit 后重试，拒绝按猜测处理")


def to_inches(value, unit) -> float:
    """把 ``unit``（pt/in）表示的几何值换算成英寸。"""
    unit = _normalize_unit(unit)
    number = _number(value, "几何值")
    return number / POINTS_PER_INCH if unit == "pt" else number


def page_area_in2(width_pt, height_pt) -> float:
    """由页面宽高（点）计算页面积（英寸²）：``(w/72) × (h/72)``。"""
    width = _number(width_pt, "widthPt") / POINTS_PER_INCH
    height = _number(height_pt, "heightPt") / POINTS_PER_INCH
    if width <= 0 or height <= 0:
        raise UnitsError(f"页面尺寸必须为正：widthPt={width_pt!r}, heightPt={height_pt!r}")
    return width * height


def area_ratio(width_in, height_in, page_area) -> float:
    """计算无量纲面积比例；三个参数都必须已是英寸 / 英寸²，因此不存在跨单位相除。"""
    width = _number(width_in, "宽(in)")
    height = _number(height_in, "高(in)")
    area = _number(page_area, "页面积(in²)")
    if width < 0 or height < 0:
        raise UnitsError(f"形状宽高不能为负：w={width_in!r}, h={height_in!r}")
    if area <= 0:
        raise UnitsError(f"页面积必须为正：{page_area!r}")
    return (width * height) / area


# ---------------------------------------------------------------- inventory 规范化


def _check_format_version(inventory: Mapping) -> int:
    """读取并校验 ``formatVersion``；缺省视为旧格式 0，未来版本直接拒绝。"""
    raw = inventory.get("formatVersion")
    if raw is None:
        return 0
    if isinstance(raw, bool) or not isinstance(raw, int):
        raise UnitsError(f"formatVersion 必须是整数，得到 {type(raw).__name__}: {raw!r}")
    if raw < 0:
        raise UnitsError(f"formatVersion 不能为负：{raw!r}")
    if raw > FORMAT_VERSION:
        raise UnitsError(
            f"不支持的 formatVersion={raw}（本模块最高支持 {FORMAT_VERSION}）；"
            "请升级消费方，不要按旧规则解释新格式")
    return raw


def _resolve_page_size(
    inventory: Mapping,
    geometry_unit: str,
    slides: list,
    allow_page_infer: bool,
) -> tuple[float, float, float]:
    """返回 ``(width_in, height_in, page_area_in2)``。

    页面尺寸来源优先级：

    1. ``widthPt`` + ``heightPt``（点，两个都必须给出）；
    2. ``widthIn`` + ``heightIn``（英寸，两个都必须给出）；
    3. ``allow_page_infer=True`` 时，用全部形状的最大右边缘 / 下边缘（英寸）兜底，
       与 motion_spec 旧的「手工 inventory 无页面尺寸」路径一致；
    4. 否则抛 ``UnitsError``。

    只给 ``widthPt`` 或只给 ``heightPt`` 视为畸形输入，不会与 ``widthIn`` 混用。
    """
    width_pt = inventory.get("widthPt")
    height_pt = inventory.get("heightPt")
    if width_pt is not None or height_pt is not None:
        if width_pt is None or height_pt is None:
            raise UnitsError(
                "页面尺寸不完整：widthPt 与 heightPt 必须同时给出（单位：点）")
        return (to_inches(width_pt, "pt"), to_inches(height_pt, "pt"),
                page_area_in2(width_pt, height_pt))

    width_in = inventory.get("widthIn")
    height_in = inventory.get("heightIn")
    if width_in is not None or height_in is not None:
        if width_in is None or height_in is None:
            raise UnitsError("页面尺寸不完整：widthIn 与 heightIn 必须同时给出（单位：英寸）")
        width = _number(width_in, "widthIn")
        height = _number(height_in, "heightIn")
        if width <= 0 or height <= 0:
            raise UnitsError(f"页面尺寸必须为正：widthIn={width_in!r}, heightIn={height_in!r}")
        return width, height, width * height

    if not allow_page_infer:
        raise UnitsError(
            "inventory 缺少页面尺寸：需要 widthPt/heightPt（点）或 widthIn/heightIn（英寸）；"
            "手工 inventory 可显式传 allow_page_infer=True 用形状外接范围兜底")

    right = bottom = 0.0
    found = False
    for slide_index, slide in enumerate(slides):
        if not isinstance(slide, Mapping):
            raise UnitsError(f"slides[{slide_index}] 必须是 JSON 对象")
        raw_shapes = slide.get("shapes")
        if raw_shapes is None:
            raw_shapes = []
        if not isinstance(raw_shapes, list):
            raise UnitsError(f"slides[{slide_index}].shapes 必须是列表")
        for shape_index, shape in enumerate(raw_shapes):
            where = f"slides[{slide_index}].shapes[{shape_index}]"
            _require_geometry(shape, where)
            x = to_inches(shape["x"], geometry_unit)
            y = to_inches(shape["y"], geometry_unit)
            width = to_inches(shape["w"], geometry_unit)
            height = to_inches(shape["h"], geometry_unit)
            if width < 0 or height < 0:
                raise UnitsError(f"{where} 宽高不能为负：w={shape['w']!r}, h={shape['h']!r}")
            right = max(right, x + width)
            bottom = max(bottom, y + height)
            found = True
    if not found:
        raise UnitsError("无法推断页面尺寸：inventory 里没有任何形状")
    if right <= 0 or bottom <= 0:
        raise UnitsError(
            f"无法推断页面尺寸：形状外接范围 {right!r}×{bottom!r} 不为正")
    return right, bottom, right * bottom


def _require_geometry(shape, where: str) -> None:
    """确认形状具备 x/y/w/h 四个几何字段（缺失即报错，不默认 0）。"""
    if not isinstance(shape, Mapping):
        raise UnitsError(f"{where} 必须是 JSON 对象")
    missing = [key for key in ("x", "y", "w", "h") if key not in shape]
    if missing:
        raise UnitsError(f"{where} 缺少几何字段：{', '.join(missing)}")


def normalize_inventory(inventory: Mapping, *, allow_page_infer: bool = False) -> dict:
    """把 inventory 规范化为统一英寸几何 + 无量纲面积比例。

    参数
    ----
    inventory:
        原始 inventory（dict）。不会被修改。
    allow_page_infer:
        页面尺寸缺失时，是否允许用形状外接范围推断。默认 ``False``：
        页面尺寸是面积比例的分母，缺省就拒绝，避免静默得到错误的 area。

    返回
    ----
    新的 dict，包含：

    - ``formatVersion``（固定 2）、``geometryUnit``（固定 ``"in"``）；
    - ``sourceGeometryUnit`` / ``geometryUnitSource`` / ``sourceFormatVersion``；
    - ``widthIn`` / ``heightIn`` / ``pageAreaIn2``；
    - ``slides[].shapes[]``：``x/y/w/h`` 已换算成英寸，``area`` 为无量纲比例，
      并附 ``areaSource``（``"declared"`` / ``"computed"``）。

    规则：

    - 形状缺 ``x/y/w/h`` → ``UnitsError``（不再默认 0）；
    - ``area`` 缺失或为 0 → 用规范化后的英寸几何重算；
    - 显式 ``area`` 必须是 ``0 <= area <= AREA_SANITY_MAX`` 的有限数字，
      超出视为「疑似带量纲」并拒绝；
    - 数值统一保留 6 位小数，便于跨平台比较。
    """
    if not isinstance(inventory, Mapping):
        raise UnitsError("inventory 必须是 JSON 对象（dict）")
    source_version = _check_format_version(inventory)
    geometry_unit, unit_source = resolve_geometry_unit(inventory)

    slides = inventory.get("slides")
    if not isinstance(slides, list):
        raise UnitsError("inventory.slides 必须是列表")

    width_in, height_in, page_area = _resolve_page_size(
        inventory, geometry_unit, slides, allow_page_infer)

    normalized: dict = {
        "formatVersion": FORMAT_VERSION,
        "geometryUnit": "in",
        "sourceGeometryUnit": geometry_unit,
        "geometryUnitSource": unit_source,
        "sourceFormatVersion": source_version,
        "widthIn": round(width_in, 6),
        "heightIn": round(height_in, 6),
        "pageAreaIn2": round(page_area, 6),
        "slides": [],
    }
    for passthrough in ("producer", "file", "widthPt", "heightPt", "warnings", "degraded", "hybridSummary"):
        if passthrough in inventory:
            normalized[passthrough] = inventory[passthrough]

    for slide_index, slide in enumerate(slides):
        if not isinstance(slide, Mapping):
            raise UnitsError(f"slides[{slide_index}] 必须是 JSON 对象")
        page = {key: value for key, value in slide.items() if key != "shapes"}
        raw_shapes = slide.get("shapes")
        if raw_shapes is None:
            raw_shapes = []
        if not isinstance(raw_shapes, list):
            raise UnitsError(f"slides[{slide_index}].shapes 必须是列表")

        normalized_shapes = []
        for shape_index, shape in enumerate(raw_shapes):
            where = f"slides[{slide_index}].shapes[{shape_index}]"
            _require_geometry(shape, where)
            declared_unit = shape.get("geometryUnit")
            if declared_unit is not None and _normalize_unit(
                    declared_unit, f"{where}.geometryUnit") != geometry_unit:
                raise UnitsError(
                    f"{where}.geometryUnit={declared_unit!r} 与顶层 "
                    f"geometryUnit={geometry_unit!r} 不一致；不支持逐形状混用单位")

            x_in = to_inches(shape["x"], geometry_unit)
            y_in = to_inches(shape["y"], geometry_unit)
            w_in = to_inches(shape["w"], geometry_unit)
            h_in = to_inches(shape["h"], geometry_unit)
            if w_in < 0 or h_in < 0:
                raise UnitsError(f"{where} 宽高不能为负：w={shape['w']!r}, h={shape['h']!r}")

            raw_area = shape.get("area")
            if raw_area is None or (
                    isinstance(raw_area, (int, float)) and not isinstance(raw_area, bool)
                    and float(raw_area) == 0.0):
                ratio = area_ratio(w_in, h_in, page_area)
                area_source = "computed"
            else:
                ratio = _number(raw_area, f"{where}.area")
                if ratio < 0:
                    raise UnitsError(f"{where}.area 不能为负：{raw_area!r}")
                if ratio > AREA_SANITY_MAX:
                    raise UnitsError(
                        f"{where}.area={raw_area!r} 超出无量纲比例合理上限 "
                        f"{AREA_SANITY_MAX}；area 必须是宽×高/页面积的比例，"
                        "不是 in²/pt² 面积。请删除该字段让本模块重算")
                area_source = "declared"

            item = dict(shape)
            if "geometryUnit" in item:
                item["geometryUnit"] = "in"
            item.update({
                "x": round(x_in, 6),
                "y": round(y_in, 6),
                "w": round(w_in, 6),
                "h": round(h_in, 6),
                "area": round(ratio, 6),
                "areaSource": area_source,
            })
            normalized_shapes.append(item)

        page["shapes"] = normalized_shapes
        normalized["slides"].append(page)

    return normalized
