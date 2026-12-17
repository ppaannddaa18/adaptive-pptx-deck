"""图表工厂：尺寸以 pt 传入，dpi=200，保证 1 图表 pt = 1 幻灯片 pt。

spec 里的数据是唯一数据源；主题只决定颜色和字体，换主题不改图。
"""
from __future__ import annotations

from functools import lru_cache
import logging
import math
import os
import tempfile

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager
from matplotlib.ticker import FuncFormatter
import safeio

logging.getLogger("matplotlib.font_manager").setLevel(logging.ERROR)

DEFAULT_FORMATS = ["line", "bar", "hbar", "stacked", "grouped"]


def _validate_series(spec, n_categories):
    """校验并归一化 spec.series，返回 `[{"name", "values"}]`。

    缺 series、空 series、缺 values、values 与 categories 数量不一致、
    出现非有限数值、或所有值都是 null 时抛 ValueError：这些输入只会产出
    空坐标框，不能当作渲染成功。
    """
    series = spec.get("series")
    if not isinstance(series, list) or not series:
        raise ValueError("图表 spec.series 缺失或为空：至少需要一个非空 series")
    result = []
    has_number = False
    for index, item in enumerate(series):
        if not isinstance(item, dict):
            raise ValueError(f"图表 spec.series[{index}] 应为对象，实际是 {type(item).__name__}")
        values = item.get("values")
        if not isinstance(values, (list, tuple)) or not values:
            raise ValueError(f"图表 spec.series[{index}].values 缺失或为空")
        if len(values) != n_categories:
            raise ValueError(
                f"图表 spec.series[{index}].values 有 {len(values)} 个值，"
                f"与 categories 的 {n_categories} 个不一致"
            )
        for pos, value in enumerate(values):
            if value is None:
                continue
            if isinstance(value, bool) or not isinstance(value, (int, float)):
                raise ValueError(
                    f"图表 spec.series[{index}].values[{pos}] 不是数值：{value!r}"
                )
            if not math.isfinite(float(value)):
                raise ValueError(
                    f"图表 spec.series[{index}].values[{pos}] 不是有限数值：{value!r}"
                )
            has_number = True
        result.append({"name": item.get("name", ""), "values": list(values)})
    if not has_number:
        raise ValueError("图表 spec.series 没有任何数值（全部为 null），不能产出空坐标框")
    return result


_CJK_FALLBACK_FONTS = (
    "Microsoft YaHei",
    "Noto Sans SC",
    "Source Han Sans SC",
    "SimHei",
    "PingFang SC",
    "SimSun",
    "WenQuanYi Micro Hei",
)


@lru_cache(maxsize=32)
def _resolve_font_family(latin_name: str | None, cjk_name: str | None) -> tuple[tuple[str, ...], bool]:
    found = []
    cjk_ok = False
    for name in (latin_name, cjk_name):
        if not name or name in found:
            continue
        try:
            font_manager.findfont(font_manager.FontProperties(family=name), fallback_to_default=False)
            found.append(name)
            if name == cjk_name:
                cjk_ok = True
        except Exception:
            continue
    if not cjk_ok:
        for fb in _CJK_FALLBACK_FONTS:
            if fb in found:
                cjk_ok = True
                break
            try:
                font_manager.findfont(font_manager.FontProperties(family=fb), fallback_to_default=False)
                found.append(fb)
                cjk_ok = True
                break
            except Exception:
                continue
    return tuple(found or ["DejaVu Sans"]), cjk_ok


def _font_family(theme):
    fonts_cfg = theme.get("fonts") or {}
    fam, cjk_ok = _resolve_font_family(fonts_cfg.get("latin"), fonts_cfg.get("cjk"))
    return list(fam), cjk_ok


def _has_cjk(value):
    if isinstance(value, str):
        return any(ord(ch) >= 0x2E80 for ch in value)
    if isinstance(value, list):
        return any(_has_cjk(item) for item in value)
    if isinstance(value, dict):
        return any(_has_cjk(item) for item in value.values())
    return False


def _palette(theme):
    c = theme["colors"]
    keys = ("accent", "accent2", "accent3", "muted", "warn")
    return ["#" + str(c.get(k, c["muted"])).lstrip("#") for k in keys]


def _style(ax, theme, grid_axis="y"):
    c = theme["colors"]
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    for side in ("left", "bottom"):
        ax.spines[side].set_color("#" + c["hair"].lstrip("#"))
        ax.spines[side].set_linewidth(0.7)
    ax.tick_params(colors="#" + c["muted"].lstrip("#"), labelsize=8.4, length=2.5, width=0.6)
    ax.set_axisbelow(True)
    if grid_axis:
        ax.grid(True, axis=grid_axis, color="#" + c["hair"].lstrip("#"), linewidth=0.6, alpha=0.55)
    ax.set_facecolor("none")


def render(spec, theme, out_path, width_pt, height_pt, dpi=200):
    """把 spec 渲染成透明 PNG。返回 out_path。

    spec 非法（类型不支持、缺 series、空 series、空值列表、非有限数值）时抛 ValueError，
    不返回「空坐标框」的成功结果；null 数据点按缺失处理（跳过），不当作 0。
    """
    if not isinstance(spec, dict):
        raise ValueError(f"图表 spec 应为对象，实际是 {type(spec).__name__}")
    kind = str(spec.get("type", "line")).strip().lower()
    if kind not in DEFAULT_FORMATS:
        raise ValueError(f"不支持的图表类型：{kind}（可用 {DEFAULT_FORMATS}）")
    raw_cats = spec.get("categories")
    if raw_cats is None:
        raw_cats = []
    if not isinstance(raw_cats, (list, tuple)):
        raise ValueError(f"图表 spec.categories 应为列表，实际是 {type(raw_cats).__name__}")
    cats = [str(item) for item in raw_cats]
    series = _validate_series(spec, len(cats))

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    c = theme["colors"]
    family, cjk_ok = _font_family(theme)
    if _has_cjk(spec) and not cjk_ok:
        print(f"[warn] 未找到中文字体 {theme['fonts'].get('cjk')!r}，图表里的中文可能显示为方框")
    colors = _palette(theme)

    rc_overrides = {
        "font.family": family,
        "font.size": 8,
        "axes.unicode_minus": False,
        "figure.facecolor": "none",
        "savefig.facecolor": "none",
    }

    import deckkit

    with plt.rc_context(rc_overrides):
        fig, ax = plt.subplots(figsize=(width_pt / 72.0, height_pt / 72.0), dpi=dpi)
        try:
            fig.patch.set_alpha(0)

            _style(ax, theme, "x" if kind == "hbar" else "y")
            labels = bool(spec.get("labels", False))
            fmt = spec.get("value_format")
            if fmt is not None:
                try:
                    str(fmt).format(1.0)
                except (ValueError, KeyError, IndexError) as exc:
                    raise ValueError(f"图表 value_format 非法：{fmt!r} ({exc})") from exc
            unit = "" if spec.get("unit") in (None, "") else str(spec["unit"])
            missing = sum(1 for item in series for value in item["values"] if value is None)
            if missing and kind in ("bar", "grouped", "hbar", "stacked"):
                print(f"[warn] 图表 {kind} 有 {missing} 个空值（null）：按缺失点跳过，不按 0 绘制")

            def _tick(v):
                text = str(fmt).format(v) if fmt else f"{v:g}"
                return text + unit

            def _label(v):
                if v is None:
                    return ""
                if not math.isfinite(float(v)):
                    return ""
                return _tick(v)

            x = list(range(len(cats)))
            if kind == "line":
                panel_hex = "#" + c.get("panel", c["bg"]).lstrip("#")
                for i, s in enumerate(series):
                    raw = s["values"]
                    ys = [float("nan") if v is None else float(v) for v in raw]
                    ax.plot(x, ys, color=colors[i % len(colors)], linewidth=2.2 if i == 0 else 1.7,
                            marker="o", markersize=4.4, markeredgecolor=panel_hex,
                            markeredgewidth=1.0, label=s["name"])
                    if labels:
                        for xi, value, yi in zip(x, raw, ys):
                            if value is not None:
                                ax.annotate(_label(value), (xi, yi), textcoords="offset points",
                                            xytext=(0, 7), ha="center", fontsize=7.8,
                                            color="#" + c["text"].lstrip("#"))
            elif kind == "hbar":
                import numpy as np
                n = len(series)
                height = 0.8 / max(1, n)
                for i, s in enumerate(series):
                    raw = s["values"]
                    vals = [float("nan") if v is None else float(v) for v in raw]
                    pos = np.arange(len(cats)) + (i - (n - 1) / 2) * height
                    bars = ax.barh(pos, vals, height=height, color=colors[i % len(colors)],
                                   label=s["name"])
                    if labels:
                        ax.bar_label(bars, labels=[_label(v) for v in raw], padding=3, fontsize=7.8,
                                     color="#" + c["text"].lstrip("#"))
                ax.set_yticks(range(len(cats)))
                ax.set_yticklabels(cats)
                ax.invert_yaxis()
            elif kind == "stacked":
                import numpy as np
                # 正负值分开堆叠：负值段从 0 向下累加，避免正段画进负区或各段重叠
                positive = np.zeros(len(cats))
                negative = np.zeros(len(cats))
                for i, s in enumerate(series):
                    raw = s["values"]
                    vals = np.array([0.0 if v is None else float(v) for v in raw], dtype=float)
                    bottom = np.where(vals >= 0, positive, negative)
                    bar_col = colors[i % len(colors)]
                    bars = ax.bar(x, vals, bottom=bottom, color=bar_col,
                                  width=0.55, label=s["name"])
                    positive = positive + np.where(vals > 0, vals, 0.0)
                    negative = negative + np.where(vals < 0, vals, 0.0)
                    if labels:
                        lbl_fg = "#" + deckkit.contrast_fg(bar_col, theme)
                        ax.bar_label(bars, labels=[_label(v) for v in raw], label_type="center",
                                     fontsize=7.6, color=lbl_fg)
            else:  # bar / grouped
                import numpy as np
                n = len(series)
                width = 0.62 / max(1, n)
                for i, s in enumerate(series):
                    raw = s["values"]
                    vals = [float("nan") if v is None else float(v) for v in raw]
                    pos = np.arange(len(cats)) + (i - (n - 1) / 2) * width
                    bars = ax.bar(pos, vals, width=width, color=colors[i % len(colors)],
                                  label=s["name"])
                    if labels:
                        ax.bar_label(bars, labels=[_label(v) for v in raw], padding=3, fontsize=7.6,
                                     color="#" + c["text"].lstrip("#"))
            if kind != "hbar":
                ax.set_xticks(x)
                ax.set_xticklabels(cats, rotation=spec.get("x_rotation", 0),
                                   ha="center" if not spec.get("x_rotation") else "right")

            is_hbar = kind == "hbar"
            band = spec.get("band")
            if band:
                if not isinstance(band, dict) or "lo" not in band or "hi" not in band:
                    raise ValueError("图表 spec.band 必须为包含 lo 与 hi 的对象")
                raw_lo, raw_hi = band["lo"], band["hi"]
                if isinstance(raw_lo, bool) or isinstance(raw_hi, bool):
                    raise ValueError(f"图表 spec.band lo/hi 不能为布尔值：{band!r}")
                try:
                    b_lo = float(raw_lo)
                    b_hi = float(raw_hi)
                except (TypeError, ValueError) as exc:
                    raise ValueError(f"图表 spec.band lo/hi 非数值：{band!r}") from exc
                if not (math.isfinite(b_lo) and math.isfinite(b_hi)):
                    raise ValueError(f"图表 spec.band lo/hi 必须为有限数值：{band!r}")
                if is_hbar:
                    ax.axvspan(b_lo, b_hi, color="#" + c["accent"].lstrip("#"),
                               alpha=0.08, linewidth=0)
                    if band.get("label"):
                        ax.annotate(band["label"], (b_lo, 0.02),
                                    xycoords=("data", "axes fraction"), va="bottom", fontsize=7,
                                    color="#" + c["muted"].lstrip("#"))
                else:
                    ax.axhspan(b_lo, b_hi, color="#" + c["accent"].lstrip("#"),
                               alpha=0.08, linewidth=0)
                    if band.get("label"):
                        ax.annotate(band["label"], (0.025, b_hi),
                                    xycoords=("axes fraction", "data"),
                                    textcoords="offset points", xytext=(0, 3),
                                    va="bottom", fontsize=7.6,
                                    color="#" + c["muted"].lstrip("#"))

            zero = spec.get("zero_line", False)
            if zero:
                if is_hbar:
                    ax.axvline(0, color="#" + c["hair"].lstrip("#"), linewidth=0.7)
                else:
                    ax.axhline(0, color="#" + c["hair"].lstrip("#"), linewidth=0.7)

            if spec.get("y_label"):
                ax.set_ylabel(spec["y_label"], color="#" + c["muted"].lstrip("#"), fontsize=8.0,
                              labelpad=4)
            if spec.get("x_label"):
                ax.set_xlabel(spec["x_label"], color="#" + c["muted"].lstrip("#"), fontsize=8.0,
                              labelpad=4)

            has_legend = len(series) > 1 and spec.get("legend", True)
            if has_legend:
                leg = ax.legend(frameon=False, fontsize=8.5, ncol=min(len(series), 4),
                                loc="lower center", bbox_to_anchor=(0.5, 1.03))
                for text in leg.get_texts():
                    text.set_color("#" + c["muted"].lstrip("#"))

            value_axis = ax.xaxis if is_hbar else ax.yaxis
            if fmt or unit:
                # value_format 与 unit 同时给出时两者都要生效，不能丢掉 unit
                value_axis.set_major_formatter(FuncFormatter(lambda v, _: _tick(v)))

            if labels:
                if is_hbar:
                    ax.margins(x=0.14)
                elif kind == "line":
                    ax.margins(x=0.06, y=0.15)
                elif kind in ("bar", "grouped", "stacked"):
                    ax.margins(y=0.14)
            elif kind in ("bar", "grouped"):
                ax.margins(y=0.12)
            elif kind == "line":
                ax.margins(x=0.05, y=0.10)

            if is_hbar:
                left_default = 0.18
            elif spec.get("y_label"):
                left_default = 0.16
            elif width_pt < 300:
                left_default = 0.165
            else:
                left_default = 0.105
            left = spec.get("left", left_default)
            bottom = spec.get("bottom", 0.2 if spec.get("x_rotation") else 0.13)
            top_default = 0.80 if has_legend else (0.84 if labels else 0.94)
            fig.subplots_adjust(left=left, right=spec.get("right", 0.965),
                                top=spec.get("top", top_default),
                                bottom=bottom)

            # set_xticklabels 会新建 Text，颜色需要再刷一遍
            for label in list(ax.get_xticklabels()) + list(ax.get_yticklabels()):
                label.set_color("#" + c["muted"].lstrip("#"))

            out_abs = os.path.abspath(out_path)
            fd, tmp_out = tempfile.mkstemp(
                prefix=os.path.basename(out_abs) + ".", suffix=".tmp.png",
                dir=os.path.dirname(out_abs),
            )
            os.close(fd)
            try:
                fig.savefig(tmp_out, transparent=True, dpi=dpi)
                safeio._replace_with_retry(tmp_out, out_abs)
            finally:
                safeio._remove_quietly(tmp_out)
        finally:
            plt.close(fig)
    return out_path
