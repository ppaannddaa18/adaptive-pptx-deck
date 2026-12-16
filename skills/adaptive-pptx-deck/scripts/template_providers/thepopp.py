"""Provider: ThePopp / The Power of PowerPoint（极简杂志风高页数纯矢量母版直链）。

全站约 18–20 套精品超级母版（每套 80–114+ 页，99% 原生纯矢量可编辑），列表仅 2 页。
首次检索后将轻量目录缓存在 ``cache_dir/thepopp_catalog.json``（24h 有效，支持 ``--refresh``），
检索时基于标题、分类（simple/stylish/elegant/colorful/pop）与配色标签打分，
下载时解析详情页 ``https://thepopp.com/download/<id>/`` 直链落盘。
"""
from __future__ import annotations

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
    sanitize_id,
)

BASE_URL = "https://thepopp.com"
LIST_URLS = (
    f"{BASE_URL}/templates/",
    f"{BASE_URL}/templates/page/2/",
)
CACHE_TTL_SEC = 24 * 3600

_ARTICLE_RE = re.compile(r'<article[^>]*class="([^"]*)"[^>]*>(.*?)</article>', re.S | re.I)
_HREF_RE = re.compile(r'href="(https://thepopp\.com/templates/([a-z0-9-]+)/)"', re.I)
_TITLE_RE = re.compile(r"<h[23][^>]*>(.*?)</h[23]>", re.S | re.I)
_IMG_RE = re.compile(r'src="(https://thepopp\.com/wp-content/uploads/[^"]+\.(?:jpg|jpeg|png|webp))"', re.I)
_CAT_RE = re.compile(r"template_category-([a-z0-9-]+)", re.I)
_TAG_RE = re.compile(r"template_tag-([a-z0-9-]+)", re.I)
_DL_RE = re.compile(r'href="(https://thepopp\.com/download/\d+/?)"', re.I)
_OG_IMG_RE = re.compile(r'property="og:image"\s+content="([^"]+)"', re.I)
_SLIDE_HINT_RE = re.compile(r"(\d{2,3})\s*\+?\s*(?:[a-z]+\s+){0,4}slides", re.I)

# ThePopp 精品极简母版属于高度通用的演示母版；把风格/色调词与常见场景词建立弱匹配映射，
# 让中文/英文搜“商务/极简/科技/汇报/自然/创意”都能合理召回最贴合风格的超级母版。
_STYLE_SYNONYMS: dict[str, tuple[str, ...]] = {
    "simple": ("minimal", "minimalist", "clean", "modern", "business", "corporate", "academic", "report", "white"),
    "stylish": ("modern", "design", "portfolio", "creative", "startup", "pitch", "tech", "editorial", "magazine"),
    "elegant": ("formal", "executive", "luxury", "classic", "corporate", "report", "editorial"),
    "colorful": ("creative", "education", "science", "kids", "playful", "marketing", "infographic"),
    "pop": ("creative", "playful", "cute", "education", "nature", "kids", "marketing"),
    "green": ("nature", "eco", "environment", "forest", "botanical", "biology", "science", "health", "animal"),
    "blue": ("tech", "technology", "business", "corporate", "data", "finance", "medical", "ocean"),
    "based-on-white": ("light", "white", "clean", "minimal", "academic", "science"),
    "based-on-black": ("dark", "black", "tech", "futuristic", "keynote", "pitch"),
}


def _strip_html(text: str) -> str:
    return html_lib.unescape(re.sub(r"<[^>]+>", " ", text or "")).strip()


def _parse_listing_html(page_html: str) -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []
    seen: set[str] = set()
    for cls_str, body in _ARTICLE_RE.findall(page_html or ""):
        m_href = _HREF_RE.search(body)
        if not m_href:
            continue
        url, slug = m_href.group(1), m_href.group(2).lower()
        if slug in seen or slug == "feed":
            continue
        seen.add(slug)
        m_title = _TITLE_RE.search(body)
        title = _strip_html(m_title.group(1)) if m_title else slug.title()
        m_img = _IMG_RE.search(body)
        cover_url = m_img.group(1) if m_img else ""
        cats = list(dict.fromkeys(c.lower() for c in _CAT_RE.findall(cls_str)))
        tags = list(dict.fromkeys(t.lower() for t in _TAG_RE.findall(cls_str)))
        items.append({
            "slug": slug,
            "title": title,
            "source_url": url,
            "cover_url": cover_url,
            "categories": cats,
            "tags": tags,
        })
    return items


def _extract_download_url(detail_html: str) -> tuple[str, int | None, str]:
    m_dl = _DL_RE.search(detail_html or "")
    dl_url = m_dl.group(1) if m_dl else ""
    m_sc = _SLIDE_HINT_RE.search(detail_html or "")
    slide_count = int(m_sc.group(1)) if m_sc else None
    m_og = _OG_IMG_RE.search(detail_html or "")
    og_img = m_og.group(1) if m_og else ""
    return dl_url, slide_count, og_img


@register_provider
class ThePoppProvider(TemplateProvider):
    name = "thepopp"
    display_name = "ThePopp"

    def _load_catalog(self, cache_dir: str, *, refresh: bool = False) -> list[dict[str, Any]]:
        os.makedirs(cache_dir, exist_ok=True)
        cache_path = os.path.join(cache_dir, "thepopp_catalog.json")
        if not refresh and os.path.isfile(cache_path):
            try:
                if (time.time() - os.path.getmtime(cache_path)) < CACHE_TTL_SEC:
                    with open(cache_path, "r", encoding="utf-8") as fh:
                        cached = json.load(fh)
                    if isinstance(cached, list) and cached:
                        return cached
            except Exception:
                pass

        items: list[dict[str, Any]] = []
        seen: set[str] = set()
        for url in LIST_URLS:
            try:
                blob, _ = http_get(url, timeout=20, tries=2)
            except Exception:
                continue
            for it in _parse_listing_html(blob.decode("utf-8", errors="replace")):
                if it["slug"] not in seen:
                    seen.add(it["slug"])
                    items.append(it)

        if items:
            tmp_path = None
            try:
                os.makedirs(cache_dir, exist_ok=True)
                fd, tmp_path = tempfile.mkstemp(prefix=".popp_", suffix=".tmp", dir=cache_dir)
                with os.fdopen(fd, "w", encoding="utf-8") as fh:
                    json.dump(items, fh, ensure_ascii=False, indent=2)
                os.replace(tmp_path, cache_path)
            except OSError:
                if tmp_path and os.path.exists(tmp_path):
                    try:
                        os.remove(tmp_path)
                    except OSError:
                        pass
        return items

    def search(
        self,
        query: str,
        *,
        limit: int = 8,
        cache_dir: str,
        refresh: bool = False,
        **kwargs: Any,
    ) -> list[TemplateCandidate]:
        catalog = self._load_catalog(cache_dir, refresh=refresh)
        if not catalog:
            return []

        tokens = expand_query_tokens(query)
        scored: list[tuple[float, int, dict[str, Any]]] = []
        for idx, it in enumerate(catalog):
            cats = it.get("categories") or []
            tags = it.get("tags") or []
            title_low = str(it.get("title") or "").lower()
            slug_low = str(it.get("slug") or "").lower()

            syn_bag: set[str] = set()
            for key in (*cats, *tags):
                syn_bag.add(key)
                for s in _STYLE_SYNONYMS.get(key, ()):
                    syn_bag.add(s)

            score = 0.0
            for tok in tokens:
                if tok in title_low or tok in slug_low:
                    score += 5.0
                elif tok in cats or tok in tags:
                    score += 3.0
                elif tok in syn_bag:
                    score += 1.5
            # 轻度偏好较新/页面靠前的精品大套，并保持稳定排序
            scored.append((score, -idx, it))

        scored.sort(key=lambda t: (t[0], t[1]), reverse=True)
        out: list[TemplateCandidate] = []
        for sc, _, it in scored[:limit]:
            slug = it["slug"]
            cats = it.get("categories") or []
            tags = it.get("tags") or []
            display_tags = ["ThePopp", "Vector", *(c.title() for c in cats[:2]), *(t for t in tags[:2] if t != "based-on-white")]
            out.append(TemplateCandidate(
                template_id=f"thepopp_{sanitize_id(slug, 36)}",
                provider=self.name,
                slug=slug,
                title=f"{it['title']} (ThePopp Minimal)",
                description=f"ThePopp 极简纯矢量超级母版（分类：{', '.join(cats) or 'Minimal'}；80–110+ 页全矢量版式）",
                category=", ".join(c.title() for c in cats) or "Minimal",
                tags=display_tags[:5],
                slide_count=None,
                source_url=it["source_url"],
                pptx_url="",  # 延迟至 fetch 解析 /download/<id>/，避免搜索期多发详情请求
                cover_url=it.get("cover_url") or "",
                license="Free (ThePopp)",
                attribution="",
                score=round(4.6 + min(score_bonus := sc * 0.1, 0.4), 2),
            ))
        return out

    def fetch(
        self,
        candidate: TemplateCandidate,
        dest_pptx: str,
        *,
        cache_dir: str,
    ) -> dict[str, Any]:
        dl_url = candidate.pptx_url
        if not dl_url:
            if not candidate.source_url:
                raise RuntimeError(f"ThePopp 候选缺少详情页地址：{candidate.template_id}")
            blob, _ = http_get(candidate.source_url, timeout=25, tries=2)
            dl_url, slide_count, _ = _extract_download_url(blob.decode("utf-8", errors="replace"))
            if slide_count and candidate.slide_count is None:
                candidate.slide_count = slide_count
        if not dl_url:
            raise RuntimeError(f"未在 ThePopp 详情页找到下载链接：{candidate.source_url}")
        candidate.pptx_url = dl_url
        return download_pptx(dl_url, dest_pptx, timeout=120)
