"""Provider: SlidesCarnival（实时检索 /search/<query> + 直链 /download/.../pptx）。

SlidesCarnival 近期部分条目为 Canva-only 或 Word/Excel，本 Provider 严格过滤出
带有真实 ``/download/<sc_id>/<slug>/pptx`` 直链且为 16:9 演示文稿的卡片，
并自动记录 CC BY 4.0 署名要求供尾页脚注使用。
"""
from __future__ import annotations

import html as html_lib
import re
import urllib.error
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

BASE_URL = "https://www.slidescarnival.com"
_ARTICLE_RE = re.compile(r"<article\b[^>]*class=\"[^\"]*card-template[^\"]*\"[^>]*>.*?</article>", re.S)
_PPTX_DL_RE = re.compile(r"https://www\.slidescarnival\.com/download/([^/\"']+)/([^/\"']+)/pptx")
_DATA_URL_RE = re.compile(r'data-url="(https://www\.slidescarnival\.com/[^"]+)"')
_TITLE_RE = re.compile(r"<h[23][^>]*>(.*?)</h[23]>", re.S)
_IMG_RE = re.compile(r'<img[^>]+src="(https://www\.slidescarnival\.com/wp-content/uploads/[^"]+)"')
_TAG_RE = re.compile(r'<p[^>]*class="[^"]*card-tags-wrapper[^"]*"[^>]*>(.*?)</p>', re.S)
_LINK_TEXT_RE = re.compile(r"<a[^>]*>(.*?)</a>", re.S)


def _strip_html(text: str) -> str:
    return html_lib.unescape(re.sub(r"<[^>]+>", " ", text or "")).strip()


@register_provider
class SlidesCarnivalProvider(TemplateProvider):
    name = "slidescarnival"
    display_name = "SlidesCarnival"

    def _parse_articles(self, page_html: str) -> list[TemplateCandidate]:
        results: list[TemplateCandidate] = []
        for card in _ARTICLE_RE.findall(page_html):
            dl_match = _PPTX_DL_RE.search(card)
            if not dl_match:
                continue  # 跳过 Canva-only / Word / Excel 条目
            sc_code, slug = dl_match.group(1), dl_match.group(2)
            pptx_url = dl_match.group(0)

            url_m = _DATA_URL_RE.search(card)
            source_url = url_m.group(1) if url_m else f"{BASE_URL}/{slug}/"

            title_m = _TITLE_RE.search(card)
            title = _strip_html(title_m.group(1)) if title_m else slug.replace("-", " ").title()

            imgs = list(dict.fromkeys(_IMG_RE.findall(card)))
            cover_url = imgs[0] if imgs else ""

            tags: list[str] = []
            tag_m = _TAG_RE.search(card)
            if tag_m:
                tags = [
                    _strip_html(t)
                    for t in _LINK_TEXT_RE.findall(tag_m.group(1))
                    if _strip_html(t)
                ]

            is_16_9 = "_16_9-landscape" in card
            score = 4.0 if is_16_9 else 2.5

            tid = f"sc_{sanitize_id(sc_code, 20)}_{sanitize_id(slug, 32)}"
            results.append(TemplateCandidate(
                template_id=tid,
                provider=self.name,
                slug=slug,
                title=title,
                description=f"SlidesCarnival 免费演示模板（{sc_code}）",
                category="16:9 Presentation" if is_16_9 else "Presentation",
                tags=tags[:8],
                colors=[],
                slide_count=len(imgs) if len(imgs) >= 4 else None,
                source_url=source_url,
                pptx_url=pptx_url,
                cover_url=cover_url,
                preview_urls=imgs[:6],
                license="CC BY 4.0",
                attribution="Template design by SlidesCarnival (CC BY 4.0)",
                score=score,
            ))
        return results

    def _search_phrase(
        self,
        phrase: str,
        limit: int,
        max_pages: int,
        seen_ids: set[str],
        collected: list[TemplateCandidate],
    ) -> None:
        encoded = urllib.parse.quote(phrase) if phrase else ""
        for page_no in range(1, max(1, int(max_pages)) + 1):
            if encoded:
                url = f"{BASE_URL}/search/{encoded}" if page_no == 1 else f"{BASE_URL}/search/{encoded}/page/{page_no}"
            else:
                url = (
                    f"{BASE_URL}/category/free-presentation-templates"
                    if page_no == 1
                    else f"{BASE_URL}/category/free-presentation-templates/page/{page_no}"
                )
            try:
                blob, _ = http_get(url, timeout=20, tries=2)
            except urllib.error.HTTPError as exc:
                if exc.code == 404:
                    break
                raise
            page_html = blob.decode("utf-8", errors="replace")
            found = self._parse_articles(page_html)
            for cand in found:
                if cand.template_id in seen_ids:
                    continue
                seen_ids.add(cand.template_id)
                collected.append(cand)
                if len(collected) >= limit:
                    return
            if not _ARTICLE_RE.search(page_html):
                break

    def search(
        self,
        query: str,
        *,
        limit: int = 8,
        cache_dir: str,
        refresh: bool = False,
        max_pages: int = 3,
        **kwargs: Any,
    ) -> list[TemplateCandidate]:
        phrase = english_search_phrase(query)
        collected: list[TemplateCandidate] = []
        seen_ids: set[str] = set()

        # 先按完整短语查，不足再逐个拆成单词回退；空短语直接拉取免费演示模板最新列表
        phrases = [phrase] if phrase else [""]
        words = [w for w in phrase.split() if len(w) >= 2]
        if len(words) > 1:
            phrases.extend(words)

        for p in phrases:
            self._search_phrase(p, limit, max_pages, seen_ids, collected)
            if len(collected) >= limit:
                break
        return collected[:limit]
