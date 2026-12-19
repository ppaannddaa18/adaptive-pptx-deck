#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""retrofit/photo_hunt.py —— 按槽位在 Wikimedia Commons 检索配图候选，生成两张联系表。

槽位文件只需要 id / rect / search_en / fallback_en / concept，与具体稿子无关：
  {"slots": [{"id": "p03", "rect": [7.8, 0, 5.53, 7.5], "concept": "…",
              "search_en": "electrical substation", "fallback_en": "power substation"}]}

产物（assets/photos/raw/<slot>/）：
  NN.jpg           候选原图（默认 1920 长边）
  contact.jpg      原图联系表
  crop_contact.jpg 按 rect 比例裁切后的联系表 —— 选图时看到的就是上版构图
  candidates.json  标题/作者/许可/来源页/尺寸，以及本轮检索参数 params 与 complete 标记

缓存：candidates.json 的 params（query/fallback/ratio/top/min_w/licenses）与本次调用逐项相等、
complete=true、候选图与两张联系表都存在时才算命中；换 query、比例、top、min-width、许可正则
或文件缺失都会重新检索下载。上一轮有下载失败（complete=false）时，重跑会复用已成功的图、
只补下失败候选。零候选、下载失败、联系表单图读不出都算未完成：complete=false，并写
warnings[] 记录原因。

重跑只看本轮成功数：上一轮多出来的 NN.jpg 与旧联系表会被清理，编号始终连续。
删除失败（文件已不存在除外）不会被吞掉：旧产物没清掉时 complete=false、退出码 1，
失败原因写进 warnings[]；清理错误不会覆盖原始下载错误。

退出码：0 = 所有槽位完成；1 = 有槽位失败或未完成（含零候选、下载失败、联系表异常），
参数非法与槽位文件读不了也返回 1；2 保留给 argparse 用法错误。

用法：
  python scripts/retrofit/photo_hunt.py --slots slots.json --slot p03
  python scripts/retrofit/photo_hunt.py --slots slots.json --all --min-width 1600
  python scripts/retrofit/photo_hunt.py --slots slots.json --all --provider local,wikimedia --manifest source/assets_manifest.json
"""
from __future__ import annotations

import argparse
import base64
import html
import json
import math
import os
import re
import shutil
import sys
import time
import urllib.error
import urllib.parse
import urllib.request

from PIL import Image, ImageDraw

# 与其它 scripts/*.py 共用 safeio（成组/原子写）；直接运行时 scripts 不在 sys.path 上。
_SCRIPTS_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _SCRIPTS_DIR not in sys.path:
    sys.path.insert(0, _SCRIPTS_DIR)

import net_utils  # noqa: E402
import safeio  # noqa: E402

API = "https://commons.wikimedia.org/w/api.php"
UA = "AdaptiveDeck/1.0 (slide deck; local use)"
# CC0 / Public domain / CC BY / CC BY-SA（含 CC-BY-4.0 这类连字符版本号）。
# 许可证名后紧跟的 -NC / -ND（含 "CC BY -NC 4.0" 这种带空格的写法）一律拒绝。
DEFAULT_LICENSES = r"(cc0|public domain|cc[- ]by(?:-sa)?(?![-\s]*[a-z]))"
BAD_TITLE = re.compile(r"(logo|icon|map|diagram|chart|flag|coat of arms)", re.I)
SAFE_SEGMENT_RE = re.compile(r"^[A-Za-z0-9._-]+$")
MAX_GSR = 50  # 单次检索请求最多取多少条，超出用 gsroffset 分页
MAX_API_BYTES = 8 * 1024 * 1024
MAX_IMAGE_BYTES = 40 * 1024 * 1024


def api(params, tries=3):
    url = API + "?" + urllib.parse.urlencode(params)
    raw, _, _ = net_utils.safe_http_get(
        url,
        headers={"User-Agent": UA},
        timeout=40,
        max_bytes=MAX_API_BYTES,
        tries=max(1, int(tries)),
    )
    return json.loads(raw.decode("utf-8", "replace"))


def strip_tags(text):
    return html.unescape(re.sub(r"<[^>]+>", "", text or "")).strip()


def search(query, limit=12, min_width=1920):
    """检索候选页；limit 控制实际返回数量，超过单次上限时用 gsroffset 分页取够。

    ``min_width`` 大于 1920 时必须把请求的缩略图宽度一起放大，否则拿到的仍是
    1920px 缩略图，``--min-width`` 形同虚设。
    """
    limit = max(1, int(limit))
    thumb_width = max(1920, int(min_width))
    pages = {}
    offset = 0
    for _ in range(20):
        params = {
            "action": "query", "format": "json", "generator": "search",
            "gsrsearch": f"{query} filetype:bitmap", "gsrnamespace": 6,
            "gsrlimit": max(1, min(limit - len(pages), MAX_GSR)),
            "prop": "imageinfo", "iiprop": "url|size|mime|extmetadata",
            "iiurlwidth": thumb_width,
        }
        if offset:
            params["gsroffset"] = offset
        data = api(params)
        got = (data.get("query") or {}).get("pages", {}) or {}
        for pid, page in got.items():
            pages.setdefault(pid, page)
        cont = data.get("continue") or {}
        offset = cont.get("gsroffset")
        if len(pages) >= limit or not got or not offset:
            break
    return list(pages.values())[:limit]


def download(url, dest, tries=4):
    """下载到 dest（带 SSRF / 体积上限 / 429 与 5xx 退避重试）。"""
    net_utils.safe_http_download(
        url,
        dest,
        headers={"User-Agent": UA},
        timeout=90,
        max_bytes=MAX_IMAGE_BYTES,
        tries=max(1, int(tries)),
    )
    time.sleep(0.4)


def _save_as_jpeg(src_path: str, dest_path: str) -> None:
    """确认 src_path 为有效图片；非 JPEG（如 WebP/PNG）转码为 RGB JPEG 再原子落盘。"""
    with Image.open(src_path) as im:
        fmt = (im.format or "").upper()
        if fmt == "JPEG" and im.mode == "RGB":
            im.load()
            is_ready_jpg = True
        else:
            rgb = im.convert("RGB")
            tmp_jpg = dest_path + ".enc.jpg"
            try:
                rgb.save(tmp_jpg, "JPEG", quality=92, optimize=True)
                os.replace(tmp_jpg, dest_path)
            finally:
                if os.path.exists(tmp_jpg):
                    _safe_remove(tmp_jpg)
            rgb.close()
            is_ready_jpg = False
    if is_ready_jpg:
        os.replace(src_path, dest_path)
    elif os.path.exists(src_path) and os.path.abspath(src_path) != os.path.abspath(dest_path):
        _safe_remove(src_path)


def _image_ok(path):
    try:
        with Image.open(path) as im:
            im.verify()
        return True
    except Exception:
        return False


def _safe_remove(path):
    """删除临时/过期文件；只忽略「文件已不存在」。

    其他删除错误不能吞掉：返回错误说明字符串，由调用方汇入 problems/warnings
    （旧产物没清掉要反映到 complete=false / rc=1）。清理发生在原始错误之后时，
    调用方把这里的说明附加到原错误上，不能覆盖原始错误。
    """
    if not path:
        return None
    try:
        os.remove(path)
    except FileNotFoundError:
        return None
    except OSError as exc:
        return f"{path}：{type(exc).__name__}: {exc}"
    return None


def _sheet(items, out, cols, cell, crop_ratio=None):
    """把候选缩略图拼成联系表，返回 ``(out, failures)``。

    单张图读不出或解码失败不再静默跳过：该格画红色叉号占位，失败说明记进
    ``failures``，由调用方写入 candidates.json 的 warnings[] 并把 complete 置 False。
    PIL 解码属于外部边界，这里捕获后降级为占位，不吞掉整个联系表。
    """
    if crop_ratio is not None:
        try:
            ratio = float(crop_ratio)
        except (TypeError, ValueError):
            raise ValueError(f"crop_ratio 无效：{crop_ratio!r}")
        if not math.isfinite(ratio) or ratio <= 0:
            raise ValueError(f"crop_ratio 必须为正数：{crop_ratio!r}")
        crop_ratio = ratio
    rows = (len(items) + cols - 1) // cols
    sheet = Image.new("RGB", (cols * cell[0], rows * (cell[1] + 26)), "white")
    draw = ImageDraw.Draw(sheet)
    failures = []
    for i, it in enumerate(items):
        cx, cy = (i % cols) * cell[0], (i // cols) * (cell[1] + 26)
        path = it.get("file") or ""
        try:
            with Image.open(path) as raw_im:
                im = raw_im.convert("RGB")
            if crop_ratio:
                ir = im.width / im.height
                if ir > crop_ratio:
                    nw = int(round(im.height * crop_ratio))
                    left = int((im.width - nw) * 0.5)
                    cropped = im.crop((left, 0, left + nw, im.height))
                    im.close()
                    im = cropped
                else:
                    nh = int(round(im.width / crop_ratio))
                    top = int((im.height - nh) * 0.5)
                    cropped = im.crop((0, top, im.width, top + nh))
                    im.close()
                    im = cropped
            im.thumbnail((cell[0] - 8, cell[1] - 8), Image.LANCZOS)
            sheet.paste(im, (cx + (cell[0] - im.width) // 2, cy + (cell[1] - im.height) // 2))
            im.close()
        except Exception as exc:  # PIL / 文件系统边界：记录后降级为错误占位
            failures.append(f"第 {i + 1} 张 {path or '(无路径)'}：{type(exc).__name__}: {exc}")
            draw.line([(cx + 4, cy + 4), (cx + cell[0] - 4, cy + cell[1] - 4)],
                      fill="red", width=3)
            draw.line([(cx + 4, cy + cell[1] - 4), (cx + cell[0] - 4, cy + 4)],
                      fill="red", width=3)
        draw.rectangle([cx, cy, cx + cell[0] - 1, cy + cell[1] + 25], outline="black")
        draw.text((cx + 8, cy + cell[1] + 5), f"[{i + 1}]", fill="black")
    tmp_out = f"{out}.{os.getpid()}.tmp.jpg"
    try:
        sheet.save(tmp_out, "JPEG", quality=88)
        os.replace(tmp_out, out)
    finally:
        if os.path.exists(tmp_out):
            _safe_remove(tmp_out)
    return out, failures


def _valid_rect(slot):
    """rect 必须是长度 4 的数值序列且宽高 > 0；返回 (rect_float_list, "") 或 (None, 错误说明)。"""
    rect = slot.get("rect")
    if not isinstance(rect, (list, tuple)) or len(rect) != 4:
        return None, f"rect 必须是长度 4 的序列，当前为 {rect!r}"
    vals = []
    for value in rect:
        if isinstance(value, bool) or not isinstance(value, (int, float)):
            return None, f"rect 含有非数值：{rect!r}"
        number = float(value)
        if not math.isfinite(number):
            return None, f"rect 含有非有限值：{rect!r}"
        vals.append(number)
    if vals[2] <= 0 or vals[3] <= 0:
        return None, f"rect 宽高必须 > 0，当前为 {rect!r}"
    return vals, ""


def _cache_params(slot, top, lic_re, min_w, rect, provider="wikimedia", local_dir=None, manifest=None):
    """本次检索的完整参数；缓存命中要求与这些值逐项相等。"""
    params = {
        "query": [slot.get("search_en") or "", slot.get("fallback_en") or "", slot.get("concept") or ""],
        "fallback": slot.get("fallback_en") or "",
        "ratio": round(rect[2] / rect[3], 4),
        "top": int(top),
        "min_w": int(min_w),
        "licenses": lic_re.pattern,
    }
    if provider != "wikimedia" or local_dir or manifest:
        params["provider"] = provider
        if local_dir:
            params["local_dir"] = os.path.abspath(local_dir)
        if manifest:
            params["manifest"] = os.path.abspath(manifest)
    return params


def _load_cache(path):
    try:
        with open(path, encoding="utf-8") as fh:
            data = json.load(fh)
        return data if isinstance(data, dict) else None
    except Exception:
        return None


def _cache_hit(data, params):
    """params 逐项相等 + complete=true + 候选图与两张联系表都存在，才算缓存命中。"""
    if not data or data.get("params") != params or data.get("complete") is not True:
        return False
    items = data.get("candidates") or []
    if not items:
        return False
    for it in items:
        if not os.path.exists(it.get("file") or ""):
            return False
    for key in ("contact", "crop_contact"):
        path = data.get(key)
        if not path or not os.path.exists(path):
            return False
    return True


def _stage_previous(prev, picked, out_dir, problems):
    """把上一轮已成功的候选复制到本轮临时文件，避免重跑时重复下载。

    所有复制在改名之前完成，候选顺序变化时不会互相覆盖。
    返回 {picked 下标: 临时文件路径}。复制失败或临时文件清理失败的说明写进
    ``problems``：复用失败时仍会退回下载，但结果不再标 complete。
    """
    if not prev:
        return {}
    url_map = {}
    for it in prev.get("candidates") or []:
        url, path = it.get("url"), it.get("file")
        if url and path and os.path.exists(path) and _image_ok(path):
            url_map.setdefault(url, path)
    staged = {}
    for order, it in enumerate(picked):
        src = url_map.get(it.get("url"))
        if not src:
            continue
        tmp = os.path.join(out_dir, f".reuse-{order:03d}.part.jpg")
        try:
            shutil.copyfile(src, tmp)
            if _image_ok(tmp):
                staged[order] = tmp
            else:
                error = _safe_remove(tmp)
                problems.append(f"复用上一轮候选失败（内容不可用）：{src}")
                if error:
                    problems.append(f"临时文件清理失败：{error}")
        except Exception as exc:
            error = _safe_remove(tmp)
            message = f"复用上一轮候选失败：{src}：{type(exc).__name__}: {exc}"
            if error:
                message += f"（临时文件未清掉：{error}）"
            problems.append(message)
    return staged


class SlotCandidates(list):
    """run_slot 的候选列表：仍是 list（可解包、可比较、可 JSON 序列化）。

    额外字段：
      complete  本轮检索、下载与两张联系表是否全部成功；
      problems  未完成的原因（人类可读），main 据此把槽位算作失败并返回非零。
    """

    def __init__(self, items=(), *, complete=False, problems=()):
        super().__init__(items)
        self.complete = bool(complete)
        self.problems = [str(p) for p in problems]


def _prune_stale(out_dir, keep):
    """清掉上一轮留下、编号超出本轮成功候选数的 NN.jpg 与过期联系表。

    ``keep`` 为本轮成功候选数；为 0 时连旧联系表一起删，避免旧图冒充本轮结果。
    只匹配 ``数字.jpg``，不会碰 ``.reuse-*.part.jpg`` / ``.cand-*.part.jpg`` 临时文件。
    删除失败（除文件已不存在外）不能静默吞掉：返回错误说明列表，调用方据此把
    complete 置 False 并让进程非零退出。
    """
    problems = []
    for name in os.listdir(out_dir):
        match = re.fullmatch(r"(\d+)\.jpg", name)
        if match and int(match.group(1)) > keep:
            error = _safe_remove(os.path.join(out_dir, name))
            if error:
                problems.append(f"旧产物未清掉：{error}")
    if keep == 0:
        for name in ("contact.jpg", "crop_contact.jpg"):
            error = _safe_remove(os.path.join(out_dir, name))
            if error:
                problems.append(f"旧产物未清掉：{error}")
    return problems


# ---------------------------------------------------------------- 多源配图 Provider

def _provider_local(queries, top, min_w, *, local_dir=None, manifest=None, **_kw):
    """从 Step 0 源文档配图清单（assets_manifest.json）与本地目录检索适配配图。"""
    tokens = []
    for q in queries:
        tokens.extend(t.lower() for t in re.split(r"[\s,，、/]+", str(q or "")) if len(t.strip()) >= 2)
    pool = []
    seen_paths = set()

    if manifest and os.path.isfile(manifest):
        try:
            with open(manifest, "r", encoding="utf-8") as fh:
                mf = json.load(fh)
            for im in mf.get("images") or []:
                fpath = im.get("file") or im.get("relPath") or ""
                if fpath and not os.path.isabs(fpath):
                    fpath = os.path.join(os.path.dirname(os.path.abspath(manifest)), fpath)
                if not fpath or not os.path.isfile(fpath) or fpath in seen_paths:
                    continue
                w, h = int(im.get("width") or 0), int(im.get("height") or 0)
                if w < min_w or h < min_w * 0.55:
                    continue
                seen_paths.add(fpath)
                hay = f"{os.path.basename(fpath)} {im.get('caption', '')} {im.get('source', '')}".lower()
                score = sum(1 for tok in tokens if tok in hay)
                pool.append((score, w, {
                    "title": im.get("caption") or os.path.basename(fpath),
                    "w": w, "h": h,
                    "license": "Source Asset",
                    "author": im.get("source") or "local",
                    "page": fpath,
                    "desc": im.get("caption") or "",
                    "url": "file://" + os.path.abspath(fpath),
                    "local_src": os.path.abspath(fpath),
                    "provider": "local",
                }))
        except Exception:
            pass

    if local_dir and os.path.isdir(local_dir):
        for rdir, _, files in os.walk(local_dir):
            for fn in files:
                if not fn.lower().endswith((".jpg", ".jpeg", ".png", ".webp")):
                    continue
                fpath = os.path.abspath(os.path.join(rdir, fn))
                if fpath in seen_paths:
                    continue
                try:
                    with Image.open(fpath) as im:
                        w, h = im.size
                except Exception:
                    continue
                if w < min_w or h < min_w * 0.55:
                    continue
                seen_paths.add(fpath)
                hay = fn.lower()
                score = sum(1 for tok in tokens if tok in hay)
                pool.append((score, w, {
                    "title": fn,
                    "w": w, "h": h,
                    "license": "Local Asset",
                    "author": "local",
                    "page": fpath,
                    "desc": fn,
                    "url": "file://" + fpath,
                    "local_src": fpath,
                    "provider": "local",
                }))

    pool.sort(key=lambda t: (t[0], t[1]), reverse=True)
    return [item for _, _, item in pool[:top]]


def _provider_wikimedia(queries, top, min_w, *, lic_re, ratio=None, **_kw):
    picked, seen = [], set()
    # 过滤（许可/标题/分辨率/非位图）会淘汰大量结果，按 4× 预拉取避免候选饥饿
    fetch_limit = max(top * 4, 24)
    min_h = min(min_w * 0.6, max(480.0, min_w / max(1.6, float(ratio)))) if (ratio and ratio > 1.7) else (min_w * 0.6)
    for q in queries:
        for page in search(q, limit=fetch_limit, min_width=min_w):
            info = (page.get("imageinfo") or [{}])[0]
            meta = info.get("extmetadata") or {}
            lic = strip_tags((meta.get("LicenseShortName") or {}).get("value", ""))
            title = page.get("title", "")
            if info.get("mime") not in ("image/jpeg", "image/png", "image/webp"):
                continue
            if info.get("width", 0) < min_w or info.get("height", 0) < min_h:
                continue
            if not lic_re.search(lic) or BAD_TITLE.search(title):
                continue
            if page.get("pageid") in seen:
                continue
            thumb_url = info.get("thumburl")
            thumb_w = info.get("thumbwidth")
            if thumb_url and isinstance(thumb_w, int) and thumb_w < min_w:
                url = info.get("url")
            else:
                url = thumb_url or info.get("url")
            if not url:
                continue
            seen.add(page.get("pageid"))
            picked.append({
                "title": title.replace("File:", ""),
                "w": info.get("width"), "h": info.get("height"),
                "license": lic,
                "author": strip_tags((meta.get("Artist") or {}).get("value", ""))[:60],
                "page": info.get("descriptionurl"),
                "desc": strip_tags((meta.get("ImageDescription") or {}).get("value", ""))[:180],
                "url": url,
                "provider": "wikimedia",
            })
            if len(picked) >= top:
                break
        if len(picked) >= top:
            break
    return picked


def _orientation_for_ratio(ratio):
    if ratio is None:
        return "landscape"
    if ratio < 0.85:
        return "portrait"
    if ratio <= 1.18:
        return "squarish"
    return "landscape"


def _min_h_for_ratio(min_w, ratio):
    return min(min_w * 0.6, max(480.0, min_w / max(1.6, float(ratio)))) if (ratio and ratio > 1.7) else (min_w * 0.6)


def _provider_unsplash(queries, top, min_w, *, ratio=None, **_kw):
    key = os.environ.get("UNSPLASH_ACCESS_KEY", "").strip()
    if not key:
        print("  [warn] unsplash provider 需要环境变量 UNSPLASH_ACCESS_KEY，已跳过", file=sys.stderr)
        return []
    orient = _orientation_for_ratio(ratio)
    min_h = _min_h_for_ratio(min_w, ratio)
    picked, seen_ids = [], set()
    for q in queries:
        url = "https://api.unsplash.com/search/photos?" + urllib.parse.urlencode({
            "query": q, "per_page": min(30, max(top * 2, top)), "orientation": orient,
        })
        try:
            raw, _, _ = net_utils.safe_http_get(
                url,
                headers={"Authorization": f"Client-ID {key}", "User-Agent": UA},
                timeout=25,
                max_bytes=MAX_API_BYTES,
                tries=3,
            )
            data = json.loads(raw.decode("utf-8", "replace"))
        except Exception as exc:
            print(f"  [warn] unsplash 检索失败：{exc}", file=sys.stderr)
            continue
        for item in data.get("results") or []:
            pid = str(item.get("id") or "")
            if pid and pid in seen_ids:
                continue
            w, h = int(item.get("width") or 0), int(item.get("height") or 0)
            if w < min_w or h < min_h:
                continue
            urls = item.get("urls") or {}
            raw_u = urls.get("raw")
            if raw_u:
                sep = "&" if "?" in raw_u else "?"
                img_url = f"{raw_u}{sep}w={max(1600, int(min_w))}&q=85&fm=jpg"
            else:
                img_url = urls.get("full") or urls.get("regular")
            if not img_url:
                continue
            if pid:
                seen_ids.add(pid)
            user = item.get("user") or {}
            picked.append({
                "title": (item.get("alt_description") or item.get("description") or item.get("id") or "Unsplash")[:80],
                "w": w, "h": h,
                "license": "Unsplash License",
                "author": str(user.get("name") or user.get("username") or "Unsplash")[:60],
                "page": (item.get("links") or {}).get("html") or "",
                "desc": str(item.get("description") or item.get("alt_description") or "")[:180],
                "url": img_url,
                "provider": "unsplash",
            })
            if len(picked) >= top:
                break
        if len(picked) >= top:
            break
    return picked


def _provider_pexels(queries, top, min_w, *, ratio=None, **_kw):
    key = os.environ.get("PEXELS_API_KEY", "").strip()
    if not key:
        print("  [warn] pexels provider 需要环境变量 PEXELS_API_KEY，已跳过", file=sys.stderr)
        return []
    orient = "square" if _orientation_for_ratio(ratio) == "squarish" else _orientation_for_ratio(ratio)
    min_h = _min_h_for_ratio(min_w, ratio)
    picked, seen_ids = [], set()
    for q in queries:
        url = "https://api.pexels.com/v1/search?" + urllib.parse.urlencode({
            "query": q, "per_page": min(30, max(top * 2, top)), "orientation": orient,
        })
        try:
            raw, _, _ = net_utils.safe_http_get(
                url,
                headers={"Authorization": key, "User-Agent": UA},
                timeout=25,
                max_bytes=MAX_API_BYTES,
                tries=3,
            )
            data = json.loads(raw.decode("utf-8", "replace"))
        except Exception as exc:
            print(f"  [warn] pexels 检索失败：{exc}", file=sys.stderr)
            continue
        for item in data.get("photos") or []:
            pid = str(item.get("id") or "")
            if pid and pid in seen_ids:
                continue
            w, h = int(item.get("width") or 0), int(item.get("height") or 0)
            if w < min_w or h < min_h:
                continue
            src = item.get("src") or {}
            img_url = src.get("original") if min_w > 1800 else (src.get("large2x") or src.get("original") or src.get("large"))
            if not img_url:
                continue
            if pid:
                seen_ids.add(pid)
            picked.append({
                "title": (item.get("alt") or f"Pexels {item.get('id')}")[:80],
                "w": w, "h": h,
                "license": "Pexels License",
                "author": str(item.get("photographer") or "Pexels")[:60],
                "page": item.get("url") or "",
                "desc": str(item.get("alt") or "")[:180],
                "url": img_url,
                "provider": "pexels",
            })
            if len(picked) >= top:
                break
        if len(picked) >= top:
            break
    return picked


def _provider_ai_image(queries, top, min_w, *, out_dir, ratio=None, **_kw):
    key = os.environ.get("GEMINI_API_KEY", "").strip()
    if not key:
        print("  [warn] ai_image provider 需要环境变量 GEMINI_API_KEY，已跳过", file=sys.stderr)
        return []
    prompt = ", ".join(q for q in queries if q) or "clean editorial photography"
    ar = "16:9"
    if ratio is not None:
        choices = [("16:9", 16 / 9), ("4:3", 4 / 3), ("1:1", 1.0), ("3:4", 3 / 4), ("9:16", 9 / 16)]
        ar = min(choices, key=lambda pair: abs(pair[1] - ratio))[0]
    endpoint = "https://generativelanguage.googleapis.com/v1beta/models/imagen-3.0-generate-002:predict"
    payload = json.dumps({
        "instances": [{"prompt": f"{prompt}, high resolution editorial photography, no text, no watermark"}],
        "parameters": {"sampleCount": 1, "aspectRatio": ar},
    }).encode("utf-8")
    req = urllib.request.Request(
        endpoint,
        data=payload,
        headers={"Content-Type": "application/json", "User-Agent": UA, "x-goog-api-key": key},
    )
    try:
        with urllib.request.urlopen(req, timeout=60) as resp:
            data = json.load(resp)
        preds = data.get("predictions") or []
        if not preds:
            return []
        b64 = preds[0].get("bytesBase64Encoded")
        if not b64:
            return []
        gen_path = os.path.join(out_dir, ".ai_gen_01.jpg")
        with open(gen_path, "wb") as fh:
            fh.write(base64.b64decode(b64))
        with Image.open(gen_path) as im:
            w, h = im.size
        return [{
            "title": f"AI Generated: {prompt[:48]}",
            "w": w, "h": h,
            "license": "AI Generated (Gemini Imagen)",
            "author": "Gemini Imagen",
            "page": "",
            "desc": prompt[:180],
            "url": "file://" + os.path.abspath(gen_path),
            "local_src": os.path.abspath(gen_path),
            "cleanup_src": True,
            "provider": "ai_image",
        }]
    except Exception as exc:
        print(f"  [warn] ai_image 生成失败：{exc}", file=sys.stderr)
        return []


PHOTO_PROVIDERS = {
    "wikimedia": _provider_wikimedia,
    "local": _provider_local,
    "unsplash": _provider_unsplash,
    "pexels": _provider_pexels,
    "ai_image": _provider_ai_image,
}


def _collect_candidates(queries, top, lic_re, min_w, provider_spec, out_dir, local_dir=None, manifest=None, ratio=None):
    raw_names = [p.strip().lower() for p in str(provider_spec or "wikimedia").split(",") if p.strip()]
    if "auto" in raw_names:
        names = ["local", "unsplash", "pexels", "wikimedia"]
    else:
        names = raw_names or ["wikimedia"]
    picked, seen_urls = [], set()
    for pname in names:
        fn = PHOTO_PROVIDERS.get(pname)
        if fn is None:
            raise ValueError(f"未知配图 Provider：{pname!r}（可选：{', '.join(PHOTO_PROVIDERS)} 或 auto）")
        need = max(1, top - len(picked))
        items = fn(queries, need, min_w, lic_re=lic_re, out_dir=out_dir, local_dir=local_dir, manifest=manifest, ratio=ratio)
        for it in items:
            u = it.get("url") or ""
            if u in seen_urls:
                continue
            seen_urls.add(u)
            picked.append(it)
            if len(picked) >= top:
                return picked
    return picked


def write_credits(credits_path, records):
    merged_by_slot = {}
    if os.path.isfile(credits_path):
        try:
            with open(credits_path, "r", encoding="utf-8") as fh:
                old = json.load(fh)
            for rec in (old.get("slots") if isinstance(old, dict) else []) or []:
                if isinstance(rec, dict) and rec.get("slot"):
                    merged_by_slot[str(rec["slot"])] = rec
        except Exception:
            pass
    for rec in records:
        if isinstance(rec, dict) and rec.get("slot"):
            merged_by_slot[str(rec["slot"])] = rec
    payload = {
        "formatVersion": 1,
        "generatedAt": time.strftime("%Y-%m-%dT%H:%M:%S"),
        "slots": list(merged_by_slot.values()),
    }
    safeio.atomic_write_json(credits_path, payload, backup_suffix=".pre-credits")
    return credits_path


def run_slot(slot, raw_root, top, lic_re, min_w, tag, force,
             provider="wikimedia", local_dir=None, manifest=None):
    sid = str(slot.get("id") or "").strip()
    if not sid or sid in (".", "..") or not SAFE_SEGMENT_RE.fullmatch(sid):
        reason = f"slot id 非法（仅允许 A-Za-z0-9._-）：{slot.get('id')!r}"
        print(f"[fail] {reason}", file=sys.stderr)
        return SlotCandidates(complete=False, problems=[reason]), "", ""
    tag_clean = str(tag or "").strip()
    if tag_clean and (tag_clean in (".", "..") or not SAFE_SEGMENT_RE.fullmatch(tag_clean)):
        reason = f"--tag 非法（仅允许 A-Za-z0-9._-）：{tag!r}"
        print(f"[fail] {reason}", file=sys.stderr)
        return SlotCandidates(complete=False, problems=[reason]), "", ""
    rect, rect_err = _valid_rect(slot)
    if rect_err:
        reason = f"slot {sid} rect 无效：{rect_err}"
        print(f"[fail] {reason}", file=sys.stderr)
        return SlotCandidates(complete=False, problems=[reason]), "", ""
    if int(top) < 1:
        reason = f"slot {sid} top 无效：--top 必须 >= 1（当前 {top}）"
        print(f"[fail] {reason}", file=sys.stderr)
        return SlotCandidates(complete=False, problems=[reason]), "", ""

    abs_raw_root = os.path.abspath(raw_root)
    out_dir = os.path.abspath(
        os.path.join(abs_raw_root, sid, tag_clean) if tag_clean else os.path.join(abs_raw_root, sid)
    )
    if os.path.commonpath([abs_raw_root, out_dir]) != abs_raw_root:
        reason = f"输出目录越界：{out_dir}"
        print(f"[fail] {reason}", file=sys.stderr)
        return SlotCandidates(complete=False, problems=[reason]), "", ""
    os.makedirs(out_dir, exist_ok=True)
    cache = os.path.join(out_dir, "candidates.json")
    params = _cache_params(slot, top, lic_re, min_w, rect,
                           provider=provider, local_dir=local_dir, manifest=manifest)
    prev = _load_cache(cache) if os.path.exists(cache) else None
    if prev and not force and _cache_hit(prev, params):
        cached = prev.get("candidates") or []
        return (SlotCandidates(cached, complete=True),
                prev.get("contact", ""), prev.get("crop_contact", ""))

    queries = [q for q in (slot.get("search_en"), slot.get("fallback_en"), slot.get("concept")) if q]
    picked = _collect_candidates(queries, top, lic_re, min_w, provider, out_dir,
                                 local_dir=local_dir, manifest=manifest, ratio=params["ratio"])

    problems = []
    if not picked:
        problems.append("检索没有返回可用候选")
        print(f"  [warn] slot {sid}：检索没有返回可用候选", file=sys.stderr)

    # 只有“上一轮参数相同但没下全”时才复用旧图；换 query/比例/参数一律重新下载。
    reuse_prev = prev if prev and not force and prev.get("params") == params else None
    staged = _stage_previous(reuse_prev, picked, out_dir, problems)

    # 成功项按顺序重新连续编号 01.jpg..NN.jpg；失败候选不占号、不留半成品。
    items = []
    try:
        for order, it in enumerate(picked):
            idx = len(items) + 1
            dest = os.path.join(out_dir, f"{idx:02d}.jpg")
            tmp = os.path.join(out_dir, f".cand-{idx:02d}.part.jpg")
            staged_path = staged.get(order)
            try:
                if staged_path and _image_ok(staged_path):
                    os.replace(staged_path, dest)
                else:
                    cleanup = _safe_remove(staged_path)
                    if cleanup:
                        problems.append(f"临时文件清理失败：{cleanup}")
                    if it.get("local_src") and os.path.isfile(it["local_src"]):
                        shutil.copyfile(it["local_src"], tmp)
                    else:
                        download(it["url"], tmp)
                    if not _image_ok(tmp):
                        raise ValueError("下载内容不是有效图片")
                    _save_as_jpeg(tmp, dest)
                entry = dict(it)
                entry["file"] = dest
                items.append(entry)
            except Exception as exc:
                cleanup = _safe_remove(tmp)
                message = f"{it['title']}: {type(exc).__name__}: {exc}"
                if cleanup:
                    message += f"（临时文件未清掉：{cleanup}）"
                problems.append(f"下载失败 {message}")
                print(f"  [skip] {message}")
    finally:
        for path in staged.values():
            error = _safe_remove(path)
            if error:
                problems.append(f"临时文件清理失败：{error}")
        for it in picked:
            if it.get("cleanup_src") and it.get("local_src"):
                _safe_remove(it["local_src"])

    # 上一轮多出来的编号图与旧联系表必须清掉，否则重跑结果里混着旧候选。
    problems.extend(_prune_stale(out_dir, len(items)))

    ratio = params["ratio"]
    if items:
        contact, contact_failures = _sheet(
            items, os.path.join(out_dir, "contact.jpg"), 3, (520, 340))
        crops, crop_failures = _sheet(
            items, os.path.join(out_dir, "crop_contact.jpg"), 3, (360, 460), ratio)
    else:
        contact, crops, contact_failures, crop_failures = "", "", [], []
    for failure in contact_failures + crop_failures:
        problems.append(f"联系表：{failure}")
        print(f"  [warn] 联系表：{failure}", file=sys.stderr)

    complete = bool(picked) and len(items) == len(picked) and not problems
    payload = {
        "slot": slot["id"], "ratio": round(ratio, 4), "query": queries,
        "contact": contact, "crop_contact": crops, "candidates": list(items),
        "params": params, "complete": complete, "warnings": problems,
    }
    safeio.atomic_write_json(cache, payload)
    return SlotCandidates(items, complete=complete, problems=problems), contact, crops


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--slots", required=True)
    ap.add_argument("--slot", action="append", help="可重复；不给则配合 --all")
    ap.add_argument("--all", action="store_true")
    ap.add_argument("--raw", default="assets/photos/raw")
    ap.add_argument("--top", type=int, default=6)
    ap.add_argument("--min-width", type=int, default=1200)
    ap.add_argument("--licenses", default=DEFAULT_LICENSES, help="许可白名单正则")
    ap.add_argument("--query", help="覆盖槽位检索词")
    ap.add_argument("--fallback", help="覆盖第二组检索词")
    ap.add_argument("--tag", default="", help="候选放到 raw/<slot>/<tag>/")
    ap.add_argument("--provider", default="wikimedia",
                    help="配图源：wikimedia（默认）, local, unsplash, pexels, ai_image 或逗号组合 / auto")
    ap.add_argument("--local-dir", help="local provider 检索的本地图片目录")
    ap.add_argument("--manifest", help="Step 0 source/assets_manifest.json 路径")
    ap.add_argument("--credits-out", help="输出署名台账 credits.json 路径（默认 <raw>/credits.json）")
    ap.add_argument("--force", action="store_true")
    args = ap.parse_args(argv)

    if args.top < 1:
        print(f"[fail] --top 必须 >= 1（当前 {args.top}），未检索/未下载", file=sys.stderr)
        return 1
    if args.min_width < 1:
        print(f"[fail] --min-width 必须 >= 1（当前 {args.min_width}），未检索/未下载",
              file=sys.stderr)
        return 1
    if args.manifest and not os.path.isfile(args.manifest):
        print(f"[fail] --manifest 文件不存在：{args.manifest}", file=sys.stderr)
        return 1
    if args.local_dir and not os.path.isdir(args.local_dir):
        print(f"[fail] --local-dir 目录不存在：{args.local_dir}", file=sys.stderr)
        return 1

    try:
        with open(args.slots, encoding="utf-8-sig") as fh:
            raw = json.load(fh)
        slots = raw.get("slots") if isinstance(raw, dict) else None
    except Exception as exc:
        print(f"[fail] 读取槽位文件失败：{args.slots}：{type(exc).__name__}: {exc}",
              file=sys.stderr)
        return 1
    if not isinstance(slots, list):
        print(f"[fail] 槽位文件格式错误：{args.slots} 缺少 slots 列表", file=sys.stderr)
        return 1

    todo = slots if args.all else [
        s for s in slots
        if isinstance(s, dict) and args.slot and s.get("id") in args.slot]
    if not todo:
        print("[fail] 没有匹配的槽位：用 --slot <id> 或 --all", file=sys.stderr)
        return 1
    try:
        lic_re = re.compile(args.licenses, re.I)
    except re.error as exc:
        print(f"[fail] --licenses 正则无效：{exc}", file=sys.stderr)
        return 1

    failed = []
    credit_slots = []
    for slot in todo:
        if not isinstance(slot, dict):
            print(f"[fail] 槽位条目不是对象：{slot!r}", file=sys.stderr)
            failed.append(repr(slot))
            continue
        slot = dict(slot)
        if args.query:
            slot["search_en"] = args.query
        if args.fallback:
            slot["fallback_en"] = args.fallback
        print(f"== {slot.get('id')} · [{args.provider}] {slot.get('search_en')} / {slot.get('fallback_en')}")
        try:
            items, contact, crops = run_slot(
                slot, args.raw, args.top, lic_re, args.min_width, args.tag, args.force,
                provider=args.provider, local_dir=args.local_dir, manifest=args.manifest,
            )
        except Exception as exc:
            print(f"[fail] slot {slot.get('id')}：{type(exc).__name__}: {exc}", file=sys.stderr)
            failed.append(str(slot.get("id")))
            continue
        print(f"   {len(items)} 张候选 · 原图表 {contact} · 裁切表 {crops}")
        if items:
            credit_slots.append({
                "slot": slot.get("id"),
                "candidates": [
                    {
                        "title": c.get("title"),
                        "author": c.get("author"),
                        "license": c.get("license"),
                        "provider": c.get("provider", args.provider),
                        "page": c.get("page"),
                        "file": c.get("file"),
                    }
                    for c in items
                ],
            })
        problems = list(getattr(items, "problems", []))
        if not getattr(items, "complete", True):
            failed.append(str(slot.get("id")))
            detail = "；".join(problems) if problems else "候选未全部下载或联系表生成失败"
            print(f"[fail] slot {slot.get('id')} 未完成：{detail}", file=sys.stderr)

    if credit_slots:
        cpath = args.credits_out or os.path.join(args.raw, "credits.json")
        write_credits(cpath, credit_slots)
        print(f"[ok] 署名记录：{cpath}")

    if failed:
        print(f"[fail] {len(failed)} 个槽位失败或未完成：{', '.join(failed)}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
