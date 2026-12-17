"""Provider: ALLPPT（WP REST API 检索 840+ 套原生可编辑 .pptx 直链下载）。

限定在 ``categories=160``（``ppt-templates``，840+ 套全行业完整演示模板）内检索，
正文直接包含 ``.pptx`` / ``.potx`` 下载链接（路径空格由 ``base.safe_url`` 自动编码），
免费可用于个人与商业演示且无需尾页署名。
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
    safe_url,
    sanitize_id,
)

API_POSTS = "https://www.free-powerpoint-templates-design.com/wp-json/wp/v2/posts"
CAT_PPT_TEMPLATES = 160

_DL_FILE_RE = re.compile(
    r'href=["\'](https?://[^"\']+\.(?:pptx|potx|zip))["\']',
    re.I,
)
_UPLOAD_IMG_RE = re.compile(
    r"https://www\.free-powerpoint-templates-design\.com/wp-content/uploads/[^\"'\s<>]+\.(?:png|jpg|jpeg|webp)",
    re.I,
)


def _strip_html(text: str) -> str:
    return html_lib.unescape(re.sub(r"<[^>]+>", " ", text or "")).strip()


def _pick_direct_download(content_html: str) -> str:
    links = list(dict.fromkeys(html_lib.unescape(u) for u in _DL_FILE_RE.findall(content_html or "")))
    if not links:
        return ""
    for ext in (".pptx", ".potx", ".zip"):
        for u in links:
            if u.lower().endswith(ext):
                return safe_url(u)
    return safe_url(links[0])


@register_provider
class AllPptProvider(TemplateProvider):
    name = "allppt"
    display_name = "ALLPPT"

    def _query_api(self, phrase: str, per_page: int) -> list[dict[str, Any]]:
        params = {
            "categories": str(CAT_PPT_TEMPLATES),
            "per_page": str(max(1, min(per_page, 16))),
            "_embed": "wp:featuredmedia",
        }
        if phrase:
            params["search"] = phrase
        url = API_POSTS + "?" + urllib.parse.urlencode(params)
        blob, _ = http_get(url, timeout=20, tries=2)
        data = json.loads(blob.decode("utf-8", errors="replace"))
        return data if isinstance(data, list) else []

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
        for p in phrases:
            try:
                posts = self._query_api(p, per_page=max(limit * 2, 8))
            except Exception as exc:  # noqa: BLE001
                last_err = exc
                continue
            for post in posts:
                pid = int(post.get("id") or 0)
                if pid in seen:
                    continue
                content_html = ((post.get("content") or {}).get("rendered")) or ""
                pptx_url = _pick_direct_download(content_html)
                if not pptx_url:
                    continue
                seen.add(pid)
                slug = str(post.get("slug") or f"ap-{pid}")
                title = _strip_html(((post.get("title") or {}).get("rendered")) or slug)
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

                tid = f"ap_{pid}_{sanitize_id(slug, 32)}"
                collected.append(TemplateCandidate(
                    template_id=tid,
                    provider=self.name,
                    slug=slug,
                    title=title,
                    description=excerpt or "ALLPPT 免费原生可编辑完整模板",
                    category="Editable PPTX",
                    tags=["ALLPPT", "Editable", "16:9"],
                    slide_count=None,
                    source_url=link,
                    pptx_url=pptx_url,
                    cover_url=safe_url(cover_url) if cover_url else "",
                    license="Free (ALLPPT)",
                    attribution="",
                    score=4.2,
                ))
                if len(collected) >= limit:
                    return collected[:limit]
        if not collected and last_err is not None:
            raise last_err
        return collected[:limit]
