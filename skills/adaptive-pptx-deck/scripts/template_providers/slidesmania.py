"""Provider: SlidesMania（WP REST API 检索 + Google Slides 直链导出原生可编辑 .pptx）。

主查 ``categories=494``（Presentation Templates，约 300 套完整演示模板），
不足时补充 ``categories=34``（Education 教育与科普类）；严格过滤出正文包含
``docs.google.com/presentation/d/<ID>`` 可直链导出 ``/export/pptx`` 的模板。
"""
from __future__ import annotations

import html as html_lib
import json
import re
import urllib.parse
from typing import Any

from .base import (
    TemplateCandidate,
    TemplateProvider,
    english_search_phrase,
    http_get,
    register_provider,
    sanitize_id,
)

API_POSTS = "https://slidesmania.com/wp-json/wp/v2/posts"
CAT_PRESENTATION = 494
CAT_EDUCATION = 34

_EXPORT_PPTX_RE = re.compile(
    r"https://docs\.google\.com/presentation/d/([A-Za-z0-9_-]+)/export/pptx",
    re.I,
)
_GSLIDES_ID_RE = re.compile(
    r"https://docs\.google\.com/presentation/d/([A-Za-z0-9_-]+)",
    re.I,
)
_DIRECT_PPTX_RE = re.compile(r'href=["\'](https?://[^"\']+\.pptx(?:\?[^"\']*)?)["\']', re.I)
_UPLOAD_IMG_RE = re.compile(
    r"https://slidesmania\.com/wp-content/uploads/[^\"'\s<>]+\.(?:png|jpg|jpeg|webp)",
    re.I,
)


def _strip_html(text: str) -> str:
    return html_lib.unescape(re.sub(r"<[^>]+>", " ", text or "")).strip()


def _extract_pptx_url(content_html: str) -> str:
    m = _EXPORT_PPTX_RE.search(content_html or "")
    if m:
        return f"https://docs.google.com/presentation/d/{m.group(1)}/export/pptx"
    m2 = _DIRECT_PPTX_RE.search(content_html or "")
    if m2:
        return html_lib.unescape(m2.group(1))
    m3 = _GSLIDES_ID_RE.search(content_html or "")
    if m3:
        return f"https://docs.google.com/presentation/d/{m3.group(1)}/export/pptx"
    return ""


@register_provider
class SlidesManiaProvider(TemplateProvider):
    name = "slidesmania"
    display_name = "SlidesMania"

    def _query_api(self, category_id: int, phrase: str, per_page: int) -> list[dict[str, Any]]:
        params = {
            "categories": str(category_id),
            "per_page": str(max(1, min(per_page, 16))),
            "_embed": "wp:featuredmedia",
        }
        if phrase:
            params["search"] = phrase
        url = API_POSTS + "?" + urllib.parse.urlencode(params)
        blob, _ = http_get(url, timeout=20, tries=2)
        data = json.loads(blob.decode("utf-8", errors="replace"))
        return data if isinstance(data, list) else []

    def _parse_posts(
        self,
        posts: list[dict[str, Any]],
        seen: set[int],
        collected: list[TemplateCandidate],
        limit: int,
    ) -> None:
        for post in posts:
            pid = int(post.get("id") or 0)
            if pid in seen:
                continue
            content_html = ((post.get("content") or {}).get("rendered")) or ""
            pptx_url = _extract_pptx_url(content_html)
            if not pptx_url:
                continue
            seen.add(pid)
            slug = str(post.get("slug") or f"sm-{pid}")
            title = _strip_html(((post.get("title") or {}).get("rendered")) or slug).rstrip(".")
            excerpt = _strip_html(((post.get("excerpt") or {}).get("rendered")) or "")[:160]
            link = str(post.get("link") or "")

            cover_url = ""
            embedded = post.get("_embedded") or {}
            media = embedded.get("wp:featuredmedia") or []
            if media and isinstance(media[0], dict):
                cover_url = str(media[0].get("source_url") or "")
            if not cover_url:
                m_img = _UPLOAD_IMG_RE.search(content_html)
                if m_img:
                    cover_url = m_img.group(0)

            tid = f"sm_{pid}_{sanitize_id(slug, 32)}"
            collected.append(TemplateCandidate(
                template_id=tid,
                provider=self.name,
                slug=slug,
                title=title,
                description=excerpt or "SlidesMania 免费可编辑创意演示模板",
                category="Creative & Education",
                tags=["SlidesMania", "Editable", "16:9"],
                slide_count=None,
                source_url=link,
                pptx_url=pptx_url,
                cover_url=cover_url,
                license="Free (SlidesMania)",
                attribution="Template design by SlidesMania",
                score=4.3,
            ))
            if len(collected) >= limit:
                return

    def search(
        self,
        query: str,
        *,
        limit: int = 8,
        cache_dir: str,
        refresh: bool = False,
        **kwargs: Any,
    ) -> list[TemplateCandidate]:
        phrase = english_search_phrase(query) if query else ""
        phrases = [phrase] if phrase else [""]
        words = [w for w in phrase.split() if len(w) >= 2]
        if len(words) > 1:
            phrases.extend(words)

        collected: list[TemplateCandidate] = []
        seen: set[int] = set()
        last_err: Exception | None = None
        for cat_id in (CAT_PRESENTATION, CAT_EDUCATION):
            for p in phrases:
                try:
                    posts = self._query_api(cat_id, p, per_page=max(limit * 2, 8))
                except Exception as exc:  # noqa: BLE001
                    last_err = exc
                    continue
                self._parse_posts(posts, seen, collected, limit)
                if len(collected) >= limit:
                    return collected[:limit]
        if not collected and last_err is not None:
            raise last_err
        return collected[:limit]
