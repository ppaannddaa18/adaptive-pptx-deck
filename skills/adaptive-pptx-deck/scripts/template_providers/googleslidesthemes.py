"""Provider: GoogleSlidesThemes（259+ 原创 100% 可编辑 25 页现代演示母版直链）。

通过站点 ``/sitemap.xml`` 缓存全部英文原创模板 URL（24h 有效，支持 ``--refresh``），
检索时按中英扩展词对模板 slug 做本地打分，再并发抓取 Top 候选详情页获取封面图、
分类、标签与下载页入口；``fetch`` 时解析下载页提取直链 ``.pptx``（并支持回退到
Google Slides ``/export/pptx``）。
"""
from __future__ import annotations

import concurrent.futures
import html as html_lib
import json
import os
import re
import tempfile
import time
from typing import Any

from .base import (
    TemplateCandidate,
    TemplateProvider,
    download_pptx,
    expand_query_tokens,
    http_get,
    register_provider,
    safe_url,
    sanitize_id,
)

BASE_URL = "https://www.googleslidesthemes.com"
SITEMAP_URL = f"{BASE_URL}/sitemap.xml"
CACHE_TTL_SEC = 24 * 3600

_LOC_RE = re.compile(
    r"<loc>(https://www\.googleslidesthemes\.com/([a-z0-9-]+)-download-template)</loc>",
    re.I,
)
_TITLE_RE = re.compile(r"<title[^>]*>(.*?)</title>", re.S | re.I)
_OG_IMG_RE = re.compile(r'property=["\']og:image["\']\s+content=["\']([^"\']+)["\']', re.I)
_OG_DESC_RE = re.compile(r'property=["\']og:description["\']\s+content=["\']([^"\']+)["\']', re.I)
_CAT_RE = re.compile(r"/category:([a-z0-9-]+)", re.I)
_TAG_RE = re.compile(r"/tag:([a-z0-9-]+)", re.I)
_DL_PAGE_RE = re.compile(
    r'href=["\'](https://www\.googleslidesthemes\.com/download/[^"\']+)["\']',
    re.I,
)
_DIRECT_PPTX_RE = re.compile(
    r'href=["\']((?:https?://www\.googleslidesthemes\.com)?/[^"\']+\.(?:pptx|potx))["\']',
    re.I,
)
_GSLIDES_ID_RE = re.compile(
    r"https?://docs\.google\.com/presentation/(?:u/\d+/)?d/([A-Za-z0-9_-]{20,})",
    re.I,
)


def _strip_html(text: str) -> str:
    return html_lib.unescape(re.sub(r"<[^>]+>", " ", text or "")).strip()


def _parse_sitemap_xml(xml_text: str) -> list[dict[str, str]]:
    items: list[dict[str, str]] = []
    seen: set[str] = set()
    for url, slug in _LOC_RE.findall(xml_text or ""):
        low = slug.lower()
        if low in seen:
            continue
        seen.add(low)
        items.append({"slug": low, "url": url})
    return items


def _parse_detail_html(page_html: str, *, slug: str, source_url: str) -> dict[str, Any]:
    m_title = _TITLE_RE.search(page_html or "")
    raw_title = _strip_html(m_title.group(1)) if m_title else slug.replace("-", " ").title()
    title = re.sub(r"\s*\|\s*Google\s+Slides\s+Themes.*$", "", raw_title, flags=re.I).strip()
    title = re.sub(r"\s+Presentation\s+Template$", "", title, flags=re.I).strip() or raw_title

    m_img = _OG_IMG_RE.search(page_html or "")
    cover_url = m_img.group(1).strip() if m_img else ""

    m_desc = _OG_DESC_RE.search(page_html or "")
    desc = _strip_html(m_desc.group(1))[:160] if m_desc else ""

    cats = list(dict.fromkeys(c.lower() for c in _CAT_RE.findall(page_html or "")))
    tags = list(dict.fromkeys(t.lower() for t in _TAG_RE.findall(page_html or "") if len(t) >= 3))
    m_dl = _DL_PAGE_RE.search(page_html or "")
    dl_page = m_dl.group(1).strip() if m_dl else ""

    return {
        "title": title,
        "cover_url": cover_url,
        "description": desc,
        "category": cats[0].title() if cats else "Presentation",
        "tags": tags[:4],
        "dl_page": dl_page,
        "source_url": source_url,
    }


def _extract_download_pptx_url(dl_html: str) -> str:
    m_pptx = _DIRECT_PPTX_RE.search(dl_html or "")
    if m_pptx:
        u = m_pptx.group(1).strip()
        if u.startswith("/"):
            u = BASE_URL + u
        return safe_url(u)
    m_gs = _GSLIDES_ID_RE.search(dl_html or "")
    if m_gs:
        return f"https://docs.google.com/presentation/d/{m_gs.group(1)}/export/pptx"
    return ""


@register_provider
class GoogleSlidesThemesProvider(TemplateProvider):
    name = "googleslidesthemes"
    display_name = "GoogleSlidesThemes"

    def _load_sitemap(self, cache_dir: str, *, refresh: bool = False) -> list[dict[str, str]]:
        os.makedirs(cache_dir, exist_ok=True)
        cache_path = os.path.join(cache_dir, "googleslidesthemes_sitemap.json")
        if not refresh and os.path.isfile(cache_path):
            try:
                if (time.time() - os.path.getmtime(cache_path)) < CACHE_TTL_SEC:
                    with open(cache_path, "r", encoding="utf-8") as fh:
                        cached = json.load(fh)
                    if isinstance(cached, list) and cached:
                        return cached
            except Exception:
                pass

        blob, _ = http_get(SITEMAP_URL, timeout=25, tries=2)
        items = _parse_sitemap_xml(blob.decode("utf-8", errors="replace"))
        if items:
            tmp_path = None
            try:
                os.makedirs(cache_dir, exist_ok=True)
                fd, tmp_path = tempfile.mkstemp(prefix=".gst_", suffix=".tmp", dir=cache_dir)
                with os.fdopen(fd, "w", encoding="utf-8") as fh:
                    json.dump(items, fh, ensure_ascii=False)
                os.replace(tmp_path, cache_path)
            except OSError:
                if tmp_path and os.path.exists(tmp_path):
                    try:
                        os.remove(tmp_path)
                    except OSError:
                        pass
        return items

    def _fetch_detail(self, entry: dict[str, str], score: float) -> TemplateCandidate | None:
        slug = entry["slug"]
        url = entry["url"]
        try:
            blob, _ = http_get(url, timeout=18, tries=2, max_bytes=200000)
        except Exception:
            return None
        info = _parse_detail_html(blob.decode("utf-8", errors="replace"), slug=slug, source_url=url)
        if not info["dl_page"]:
            return None
        tags = ["GST", info["category"], *info["tags"]]
        return TemplateCandidate(
            template_id=f"gst_{sanitize_id(slug, 38)}",
            provider=self.name,
            slug=slug,
            title=info["title"],
            description=info["description"] or "GoogleSlidesThemes 原创 25 页可编辑现代演示模板",
            category=info["category"],
            tags=list(dict.fromkeys(tags))[:5],
            slide_count=25,
            source_url=url,
            pptx_url=info["dl_page"],  # 保存下载中转页 URL，fetch() 时再解出真实 .pptx 直链
            cover_url=info["cover_url"],
            license="Free (GoogleSlidesThemes)",
            attribution="",
            score=round(4.4 + min(score * 0.1, 0.5), 2),
        )

    def search(
        self,
        query: str,
        *,
        limit: int = 8,
        cache_dir: str,
        refresh: bool = False,
        **kwargs: Any,
    ) -> list[TemplateCandidate]:
        entries = self._load_sitemap(cache_dir, refresh=refresh)
        if not entries:
            return []

        tokens = [t for t in expand_query_tokens(query) if t.isascii() and len(t) >= 2]
        scored: list[tuple[float, str, dict[str, str]]] = []
        for ent in entries:
            slug = ent["slug"]
            words = set(slug.split("-"))
            sc = 0.0
            for tok in tokens:
                if tok in words:
                    sc += 4.0
                elif tok in slug:
                    sc += 2.0
            scored.append((sc, slug, ent))

        if tokens:
            scored.sort(key=lambda t: (t[0], t[1]), reverse=True)
            # 若最高分为 0，仍返回靠前的优质现代模板作为备选
            if scored[0][0] == 0.0:
                preferred = [x for x in scored if any(k in x[1] for k in ("modern", "minimal", "simple", "nature", "creative"))]
                if preferred:
                    scored = preferred + [x for x in scored if x not in preferred]
        else:
            preferred = [x for x in scored if any(k in x[1] for k in ("modern", "minimal", "simple", "creative", "nature"))]
            scored = preferred + [x for x in scored if x not in preferred]

        top_entries = scored[: max(limit + 2, 5)]
        out: list[TemplateCandidate] = []
        if not top_entries:
            return out
        pool = concurrent.futures.ThreadPoolExecutor(max_workers=max(1, min(6, len(top_entries))))
        try:
            futs = [pool.submit(self._fetch_detail, ent, sc) for sc, _, ent in top_entries]
            done, pending = concurrent.futures.wait(futs, timeout=22)
            for fut in futs:
                if fut not in done:
                    fut.cancel()
                    continue
                try:
                    cand = fut.result()
                    if cand is not None:
                        out.append(cand)
                        if len(out) >= limit:
                            break
                except Exception:
                    continue
            for fut in pending:
                fut.cancel()
        finally:
            pool.shutdown(wait=False, cancel_futures=True)
        return out[:limit]

    def fetch(
        self,
        candidate: TemplateCandidate,
        dest_pptx: str,
        *,
        cache_dir: str,
    ) -> dict[str, Any]:
        target = candidate.pptx_url
        if not target and candidate.source_url:
            blob, _ = http_get(candidate.source_url, timeout=20, tries=2, max_bytes=200000)
            info = _parse_detail_html(blob.decode("utf-8", errors="replace"), slug=candidate.slug, source_url=candidate.source_url)
            target = info["dl_page"]
        if not target:
            raise RuntimeError(f"GoogleSlidesThemes 候选缺少下载页链接：{candidate.template_id}")

        # 若已是直接 .pptx 或 Google Slides export，直接下载；否则解析下载页提取直链
        if not re.search(r"(\.(?:pptx|potx)(?:\?|$)|/export/pptx)", target, re.I):
            blob, _ = http_get(target, timeout=25, tries=2, max_bytes=250000)
            direct_url = _extract_download_pptx_url(blob.decode("utf-8", errors="replace"))
            if not direct_url:
                raise RuntimeError(f"未在 GoogleSlidesThemes 下载页找到 .pptx 直链：{target}")
            candidate.pptx_url = direct_url
            target = direct_url

        return download_pptx(target, dest_pptx, timeout=120)
