"""Provider: PresentationGO（WP REST API 检索 + 原生可编辑 .pptx 直链下载）。

限定在 ``categories=3``（Templates 分类，700+ 套完整演示模板）内检索，
按需抓取详情页解析 PowerPoint 下载按钮（跳过 ``-google-slides`` 链接），
支持原生矢量与可编辑文本框的方案 B 混合编排。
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
    download_pptx,
    english_search_phrase,
    http_get,
    register_provider,
    sanitize_id,
)

API_POSTS = "https://www.presentationgo.com/wp-json/wp/v2/posts"
TEMPLATES_CATEGORY_ID = 3
_DL_RE = re.compile(r'href=["\'](https?://www\.presentationgo\.com/download/[^"\']+)["\']', re.I)


def _strip_html(text: str) -> str:
    return html_lib.unescape(re.sub(r"<[^>]+>", " ", text or "")).strip()


@register_provider
class PresentationGoProvider(TemplateProvider):
    name = "presentationgo"
    display_name = "PresentationGO"

    def _query_api(self, phrase: str, per_page: int) -> list[dict[str, Any]]:
        params = {
            "categories": str(TEMPLATES_CATEGORY_ID),
            "per_page": str(max(1, min(per_page, 20))),
            "_embed": "1",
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
                posts = self._query_api(p, per_page=max(limit, 8))
            except Exception as exc:  # noqa: BLE001
                last_err = exc
                continue
            for post in posts:
                pid = int(post.get("id") or 0)
                if pid in seen:
                    continue
                seen.add(pid)
                slug = str(post.get("slug") or f"pg-{pid}")
                title = _strip_html(((post.get("title") or {}).get("rendered")) or slug)
                excerpt = _strip_html(((post.get("excerpt") or {}).get("rendered")) or "")[:160]
                link = str(post.get("link") or "")

                cover_url = ""
                embedded = post.get("_embedded") or {}
                media = embedded.get("wp:featuredmedia") or []
                if media and isinstance(media[0], dict):
                    cover_url = str(media[0].get("source_url") or "")
                if not cover_url:
                    content = ((post.get("content") or {}).get("rendered")) or ""
                    m = re.search(
                        r'https://www\.presentationgo\.com/wp-content/uploads/[^"\'\s<>]+\.(?:png|jpg|jpeg|webp)',
                        content,
                    )
                    if m:
                        cover_url = m.group(0)

                tid = f"pg_{pid}_{sanitize_id(slug, 32)}"
                collected.append(TemplateCandidate(
                    template_id=tid,
                    provider=self.name,
                    slug=slug,
                    title=title,
                    description=excerpt or "PresentationGO 免费可编辑演示模板",
                    category="Editable PPTX",
                    tags=["PresentationGO", "Editable", "16:9"],
                    slide_count=None,
                    source_url=link,
                    pptx_url="",  # 下载时再按需解析带时效签名的 /download/ 按钮
                    cover_url=cover_url,
                    license="Free (PresentationGO)",
                    attribution="",
                    score=4.2,
                ))
                if len(collected) >= limit:
                    return collected
        if not collected and last_err is not None:
            raise last_err
        return collected[:limit]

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
                raise RuntimeError(f"PresentationGO 候选缺少详情页 URL：{candidate.template_id}")
            blob, _ = http_get(candidate.source_url, timeout=20, tries=2)
            page_html = blob.decode("utf-8", errors="replace")
            links = list(dict.fromkeys(html_lib.unescape(u) for u in _DL_RE.findall(page_html)))
            # 优先选非 google-slides 的 PowerPoint 下载链接
            ppt_links = [u for u in links if "google-slides" not in u.lower()]
            if not ppt_links:
                raise RuntimeError(f"未在 {candidate.source_url} 找到 PowerPoint 下载链接")
            dl_url = ppt_links[0]
        return download_pptx(dl_url, dest_pptx, timeout=90)
