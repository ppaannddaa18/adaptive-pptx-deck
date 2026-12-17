"""图片处理：等比裁切、调色、渐变蒙版、暗角。

所有输出按目标物理尺寸以 200dpi 重采样，避免把 4K 原图塞进 PPT。

错误边界（FIX_PLAN_V2 §R3）：

- 源文件缺失 → 返回 ``None``，由调用方画占位；
- 源文件 ``stat/open/read`` 的 I/O 错误（EACCES/EIO/ENOSPC 等）一律上抛，
  不得伪装成「素材缺失」；
- 只有解码阶段的 ``UnidentifiedImageError``、``DecompressionBombError``
  和无 ``winerror`` 的 ``OSError`` 降级为占位；``MemoryError``、
  ``PermissionError``、带 ``winerror`` 的 ``OSError`` 与其他异常上抛；
- 输出先编码到内存，再经 ``safeio.commit_files`` 原子提交，失败不留半截缓存。
"""
from __future__ import annotations

import hashlib
import io
import json
import os
import sys
import warnings

import numpy as np
from PIL import Image, ImageEnhance, ImageOps, UnidentifiedImageError

_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

import ooxml_utils  # noqa: E402
import safeio  # noqa: E402  （本目录已在 sys.path 内）

DPI = 200

# 缓存算法版本：处理语义变化（例如 R4 恢复「只有图片声明 scrim 才压暗」）时递增，
# 避免命中旧版本生成的缓存（旧缓存可能带着主题默认 scrim 的暗边）。
_CACHE_VERSION = "v2"


def _report(warn, code, reason, material="-", action="placeholder"):
    """报告一条图片降级：有回调交给构建层落盘，否则发 ``RuntimeWarning``。

    回调签名：``warn(code, reason, material, action)``。
    """
    if warn is not None:
        warn(code, reason, material, action)
        return
    warnings.warn(f"[photo_kit] {reason}：{material}", RuntimeWarning)


# scrim 支持的蒙版模式；模式名即被压暗的那条边（soft 为四角渐暗，none 为显式不压暗）。
SCRIM_MODES = ("bottom", "top", "left", "right", "soft", "none")


def _cache_path(src, width_px, height_px, spec, theme, outdir):
    """缓存文件名：主题（底色/蒙版默认值）与算法版本都参与摘要。

    换主题必须重新渲染；算法版本递增后不得命中旧版本生成的缓存（例如旧版
    主题 scrim 造成的暗图）。源文件的可读性由 prepare 的 stat/open 负责。
    """
    stat = os.stat(src)
    mtime_ns = int(getattr(stat, "st_mtime_ns", int(stat.st_mtime) * 1_000_000_000))
    stamp = [mtime_ns, int(stat.st_size)]
    theme_key = json.dumps(theme or {}, sort_keys=True, ensure_ascii=False, default=str)
    key = hashlib.md5(
        json.dumps([_CACHE_VERSION, os.path.abspath(src), width_px, height_px, stamp,
                    spec, theme_key],
                   sort_keys=True, ensure_ascii=False).encode("utf-8")
    ).hexdigest()[:12]
    base = os.path.splitext(os.path.basename(src))[0][:24] or "img"
    return os.path.join(outdir, f"{base}_{key}.jpg")


def cover(img, tw, th, focus=(0.5, 0.5)):
    """等比裁切到目标比例，再缩放。focus 控制保留哪一侧，越界值夹到 [0,1]。"""
    ir = img.width / img.height
    tr = tw / th
    if isinstance(focus, (list, tuple)) and len(focus) == 2:
        fx, fy = focus
    else:
        fx, fy = 0.5, 0.5
    try:
        fx, fy = float(fx), float(fy)
    except (TypeError, ValueError):
        fx, fy = 0.5, 0.5
    if not np.isfinite(fx):
        fx = 0.5
    if not np.isfinite(fy):
        fy = 0.5
    # 越界 focus 会让裁切框伸出图片边界，PIL 用黑边补齐；先夹到 [0,1]。
    fx = min(1.0, max(0.0, fx))
    fy = min(1.0, max(0.0, fy))
    if ir > tr:
        new_w = max(1, min(img.width, int(round(img.height * tr))))
        left = max(0, min(img.width - new_w, int(round((img.width - new_w) * fx))))
        cropped = img.crop((left, 0, left + new_w, img.height))
        resized = cropped.resize((tw, th), Image.LANCZOS)
        cropped.close()
        return resized
    elif ir < tr:
        new_h = max(1, min(img.height, int(round(img.width / tr))))
        top = max(0, min(img.height - new_h, int(round((img.height - new_h) * fy))))
        cropped = img.crop((0, top, img.width, top + new_h))
        resized = cropped.resize((tw, th), Image.LANCZOS)
        cropped.close()
        return resized
    return img.resize((tw, th), Image.LANCZOS)


def _safe_float(val, default):
    if val is None or isinstance(val, bool):
        return default
    try:
        num = float(val)
    except (TypeError, ValueError):
        return default
    return num if np.isfinite(num) else default


def grade(img, spec):
    """调色：亮度、饱和、对比，再叠一层主题色，用于统一不同来源的照片。"""
    if not isinstance(spec, dict) or not spec:
        return img
    b = _safe_float(spec.get("brightness"), 1.0)
    s = _safe_float(spec.get("saturation"), 1.0)
    c = _safe_float(spec.get("contrast"), 1.0)
    cur = img
    if b != 1.0:
        nxt = ImageEnhance.Brightness(cur).enhance(b)
        if cur is not img:
            cur.close()
        cur = nxt
    if s != 1.0:
        nxt = ImageEnhance.Color(cur).enhance(s)
        if cur is not img:
            cur.close()
        cur = nxt
    if c != 1.0:
        nxt = ImageEnhance.Contrast(cur).enhance(c)
        if cur is not img:
            cur.close()
        cur = nxt
    tint = spec.get("tint")
    strength = _safe_float(spec.get("tint_strength"), 0.0)
    if tint and strength > 0:
        tint_hex = "#" + ooxml_utils.normalize_hex(tint, fallback="000000")
        overlay = Image.new("RGB", cur.size, tint_hex)
        try:
            nxt = Image.blend(cur, overlay, max(0.0, min(1.0, strength)))
        finally:
            overlay.close()
        if cur is not img:
            cur.close()
        cur = nxt
    return cur


def _alpha_mask(width, height, mode, strength):
    strength = max(0.0, min(1.0, float(strength)))
    if mode in ("bottom", "top"):
        ramp = np.linspace(0.0, 1.0, height) ** 1.7
        if mode == "top":
            ramp = ramp[::-1]
        data = (ramp[:, None] * 255.0 * strength).astype(np.uint8)
        data = np.repeat(data, width, axis=1)
    elif mode in ("left", "right"):
        ramp = np.linspace(0.0, 1.0, width) ** 1.7
        # 与 top/bottom 同一语义：模式名就是被压暗的边。
        # "left" 需要 alpha 在左列最大，因此反转；"right" 保持左小右大。
        if mode == "left":
            ramp = ramp[::-1]
        data = (ramp[None, :] * 255.0 * strength).astype(np.uint8)
        data = np.repeat(data, height, axis=0)
    elif mode == "soft":
        yy, xx = np.mgrid[0:height, 0:width]
        dx = (xx - width / 2.0) / (width / 2.0)
        dy = (yy - height / 2.0) / (height / 2.0)
        dist = np.sqrt(dx * dx + dy * dy) / np.sqrt(2.0)
        ramp = np.clip((dist - 0.35) / 0.65, 0.0, 1.0) ** 1.5
        data = (ramp * 255.0 * strength).astype(np.uint8)
    else:
        return None
    return Image.fromarray(data, mode="L")


def scrim(img, spec, theme, *, warn=None, material="-"):
    """用主题底色压暗边缘/底部，保证文字可读。未知模式告警并回退主题默认值。

    ``warn`` 与 :func:`prepare` 使用同一回调；直接调用时仍发 ``RuntimeWarning``。
    """
    if not isinstance(spec, dict) or not spec:
        return img
    theme_scrim = theme.get("scrim") or {}
    mode = spec.get("mode") or theme_scrim.get("mode", "bottom")
    if mode not in SCRIM_MODES:
        fallback = theme_scrim.get("mode", "bottom")
        if fallback in SCRIM_MODES:
            action = f"已回退为 {fallback!r}"
            disposition = "theme-default"
        else:
            action = "主题默认值也不可用，已跳过蒙版"
            disposition = "no-scrim"
        _report(
            warn,
            "PHOTO_SCRIM",
            f"未知 scrim 蒙版模式 {mode!r}，{action}；"
            f"可用模式：{', '.join(SCRIM_MODES)}",
            material,
            disposition,
        )
        if fallback not in SCRIM_MODES:
            return img
        mode = fallback
    if mode == "none":
        return img
    strength = _safe_float(spec.get("strength", theme_scrim.get("strength", 0.9)), 0.9)
    mask = _alpha_mask(img.width, img.height, mode, strength)
    if mask is None:
        return img
    bg_fb = ooxml_utils.normalize_hex((theme.get("colors") or {}).get("bg", "000000"), fallback="000000")
    color_hex = "#" + ooxml_utils.normalize_hex(spec.get("color") or bg_fb, fallback=bg_fb)
    overlay = Image.new("RGB", img.size, color_hex)
    try:
        return Image.composite(overlay, img, mask)
    finally:
        overlay.close()
        mask.close()


def _overlay_stops(mode, flip=False):
    """返回原本由 _scrim_overlay 绘制的渐变停点，供原生 <p:bg> 烘焙复用。"""
    if mode == "full":
        return "v", [(0.0, 0.74), (1.0, 0.82)]
    if mode == "side":
        if flip:
            # 右侧高不透明、向左渐透（对应 angle=180）
            return "h", [(0.0, 0.14), (0.45, 0.78), (1.0, 0.94)]
        # 左侧高不透明、向右渐透（对应 angle=0）
        return "h", [(0.0, 0.94), (0.55, 0.78), (1.0, 0.14)]
    return None, None


def _apply_baked_overlay(img, bg_hex, overlay_mode, flip=False):
    axis, stops = _overlay_stops(overlay_mode, flip=flip)
    if not axis or not stops:
        return img
    w, h = img.size
    length = h if axis == "v" else w
    xs = np.linspace(0.0, 1.0, length)
    pos = np.array([s[0] for s in stops], dtype=np.float32)
    alphas = np.array([s[1] for s in stops], dtype=np.float32)
    ramp = np.interp(xs, pos, alphas).astype(np.float32)
    if axis == "v":
        alpha_2d = np.repeat((ramp[:, None] * 255.0).astype(np.uint8), w, axis=1)
    else:
        alpha_2d = np.repeat((ramp[None, :] * 255.0).astype(np.uint8), h, axis=0)
    mask = Image.fromarray(alpha_2d, mode="L")
    overlay = Image.new("RGB", img.size, "#" + ooxml_utils.normalize_hex(bg_hex, fallback="000000"))
    try:
        return Image.composite(overlay, img, mask)
    finally:
        overlay.close()
        mask.close()


def prepare_native_bg(src, width_pt, height_pt, spec, theme, outdir, *,
                      overlay_mode=None, flip=False, warn=None):
    """生成写入原生 ``<p:bg>`` 的 16:9 背景图（可选烘焙渐变遮罩，避免前景 a_scrim 闪烁）。

    若 ``spec`` 已显式声明 ``scrim`` 或 ``overlay=False`` / ``baked=True``，则不再叠加额外
    overlay 遮罩，尊重用户预合成底图。错误边界与 :func:`prepare` 完全一致。
    """
    photo_spec = dict(spec or {})
    explicit_scrim = "scrim" in photo_spec and photo_spec.get("scrim") is not None
    skip_overlay = (
        not overlay_mode
        or explicit_scrim
        or photo_spec.get("baked") is True
        or photo_spec.get("overlay") is False
    )
    if skip_overlay:
        return prepare(src, width_pt, height_pt, photo_spec, theme, outdir, warn=warn)

    bg_hex = str(photo_spec.get("overlay_color") or theme["colors"]["bg"]).lstrip("#")
    cache_spec = {
        **photo_spec,
        "_native_overlay": {"mode": overlay_mode, "flip": bool(flip), "bg": bg_hex},
    }
    return _prepare_impl(
        src,
        width_pt,
        height_pt,
        photo_spec,
        theme,
        outdir,
        warn=warn,
        cache_spec=cache_spec,
        post_fn=lambda img: _apply_baked_overlay(img, bg_hex, overlay_mode, flip=flip),
    )


def prepare(src, width_pt, height_pt, spec, theme, outdir, *, warn=None):
    """按目标 pt 尺寸生成处理后的图片；返回路径。

    ``warn`` 是可选回调 ``warn(code, reason, material, action)``，构建侧用它把
    降级写进 ``build/deck_shapes.json`` 的 ``warnings[]``；不传时仍发
    ``RuntimeWarning``（既有直接调用方保持兼容）。

    压暗语义（C2）：只有 ``spec["scrim"]`` 显式给出非空对象时才压暗；未声明、
    ``null``、``{}`` 都不自动套用主题 scrim，``{"mode": "none"}`` 明确关闭。

    文件缺失时返回 ``None``（占位）；源文件 ``stat/open/read`` 的其他 I/O 错误、
    内存不足、带 ``winerror`` 的 ``OSError`` 与未知异常一律上抛，由 CLI 转
    rc=1，绝不把写盘/读取失败伪装成「素材缺失」。
    """
    return _prepare_impl(src, width_pt, height_pt, spec, theme, outdir, warn=warn)


def _prepare_impl(src, width_pt, height_pt, spec, theme, outdir, *,
                  warn=None, cache_spec=None, post_fn=None):
    if not src:
        return None
    try:
        os.stat(src)
    except FileNotFoundError:
        _report(warn, "PHOTO_MISSING", "源文件不存在", src, "placeholder")
        return None
    width_px = max(8, int(round(width_pt / 72.0 * DPI)))
    height_px = max(8, int(round(height_pt / 72.0 * DPI)))
    os.makedirs(outdir, exist_ok=True)
    out = _cache_path(src, width_px, height_px, cache_spec if cache_spec is not None else (spec or {}), theme, outdir)
    if os.path.exists(out):
        return out

    # 源文件的打开/读取在解码捕获区之外：EACCES/EIO 等 I/O 错误直接上抛。
    try:
        with open(src, "rb") as handle:
            payload = handle.read()
    except FileNotFoundError:
        _report(warn, "PHOTO_MISSING", "源文件在读取前消失", src, "placeholder")
        return None

    try:
        # 先完整读进内存，再交给 PIL：解码失败只可能是素材本身的问题。
        with Image.open(io.BytesIO(payload)) as raw:
            raw.load()
            img = ImageOps.exif_transpose(raw)
            img.load()
            img = img.copy()  # 脱离解码器后再做后续处理
    except UnidentifiedImageError as exc:
        _report(warn, "PHOTO_DECODE", f"图片无法识别（解码失败）：{exc}", src, "placeholder")
        return None
    except Image.DecompressionBombError as exc:
        _report(warn, "PHOTO_DECODE", f"图片像素超限（解码拒绝）：{exc}", src, "placeholder")
        return None
    except PermissionError:
        # 权限问题属于 I/O 边界，不是坏素材；即使没有 winerror 也不得降级。
        raise
    except OSError as exc:
        # 带 winerror 的 OSError 是文件/系统层错误（如文件被占用），不是坏素材。
        if getattr(exc, "winerror", None) is not None:
            raise
        _report(warn, "PHOTO_DECODE", f"图片解码失败：{exc}", src, "placeholder")
        return None

    photo_spec = spec if isinstance(spec, dict) else {}

    def _step(cur_img, nxt_img):
        if nxt_img is not cur_img:
            cur_img.close()
        return nxt_img

    try:
        if img.mode in ("RGBA", "LA", "P"):
            img = _step(img, img.convert("RGBA"))
            bg_hex = "#" + ooxml_utils.normalize_hex((theme.get("colors") or {}).get("bg", "FFFFFF"), fallback="FFFFFF")
            background = Image.new("RGBA", img.size, bg_hex)
            try:
                comp = Image.alpha_composite(background, img)
                try:
                    rgb_img = comp.convert("RGB")
                finally:
                    comp.close()
                img = _step(img, rgb_img)
            finally:
                background.close()
        else:
            img = _step(img, img.convert("RGB"))
        img = _step(img, cover(img, width_px, height_px, photo_spec.get("focus", (0.5, 0.5))))
        img = _step(img, grade(img, photo_spec.get("grade")))
        # C2：只有图片自己声明的 scrim 才决定是否压暗；未声明 / null / 空对象都不
        # 自动套用主题默认 scrim。显式 {"mode": "none"} 同样关闭；一旦启用，省略的
        # mode/strength/color 参数继续取主题默认值（见 scrim()）。
        scrim_spec = photo_spec.get("scrim") if "scrim" in photo_spec else None
        img = _step(img, scrim(img, scrim_spec, theme, warn=warn, material=src))
        if post_fn is not None:
            img = _step(img, post_fn(img))
        # 先在内存里完成单次 JPEG 编码，再交给提交层原子落盘：避免二次 JPEG 压缩劣化与半截缓存。
        buffer = io.BytesIO()
        img.save(buffer, "JPEG", quality=92, optimize=True)
    finally:
        img.close()
    safeio.commit_files({out: buffer.getvalue()}, backup_suffix=".pre-photo")
    return out
