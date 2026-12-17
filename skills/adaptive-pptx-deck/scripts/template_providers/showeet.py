"""Provider: Showeet（WP REST API 检索 + S3 ZIP 自动解包原生可编辑 .pptx）。

限定在 ``categories=5``（Templates 完整演示模板，约 97 套高质感几何/商务/信息图模板）内检索，
下载时解析详情页 ``/download/<slug>/`` 按钮（跳过 Google Slides / Keynote 链接），
并通过 ``base.download_pptx`` 自动解包 ZIP 提取其中的原生 16:9 ``.pptx``。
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

API_POSTS = "https://www.showeet.com/wp-json/wp/v2/posts"
CAT_TEMPLATES = 5

_DL_RE = re.compile(r'href=["\'](https?://www\.showeet\.com/download/[^"\']+)["\']', re.I)
_IMG_RE = re.compile(
    r"https?://(?:images\.showeet\.com|www\.showeet\.com/wp-content/uploads)/[^\"'\s<>]+\.(?:png|jpg|jpeg|webp)",
    re.I,
)


def _strip_html(text: str) -> str:
    return html_lib.unescape(re.sub(r"<[^>]+>", " ", text or "")).strip()


def _pick_showeet_ppt_link(links: list[str]) -> str:
    """从详情页所有 /download/ 链接中优先挑出 16:9 PowerPoint 包（跳过 google-slides/keynote/impress，避开 4:3）。"""
    uniq = list(dict.fromkeys(links))
    ppt_links = [
        u for u in uniq
        if not any(bad in u.lower() for bad in ("google-slides", "googleslides", "keynote", "impress"))
    ]
    if not ppt_links:
        return ""

    def _rank(u: str) -> int:
        low = u.lower()
        if any(k in low for k in ("16x9", "16-9", "16_9", "widescreen", "wide")):
            return 2
        if any(k in low for k in ("4x3", "4-3", "4_3", "standard")):
            return 0
        return 1

    ppt_links.sort(key=_rank, reverse=True)
    return ppt_links[0]


@register_provider
class ShoweetProvider(TemplateProvider):
    name = "showeet"
    display_name = "Showeet"

    def _query_api(self, phrase: str, per_page: int) -> list[dict[str, Any]]:
        params = {
            "categories": str(CAT_TEMPLATES),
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
                seen.add(pid)
                slug = str(post.get("slug") or f"sh-{pid}")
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
                    m_img = _IMG_RE.search(content)
                    if m_img:
                        cover_url = m_img.group(0)

                tid = f"sh_{pid}_{sanitize_id(slug, 32)}"
                collected.append(TemplateCandidate(
                    template_id=tid,
                    provider=self.name,
                    slug=slug,
                    title=title,
                    description=excerpt or "Showeet 免费可编辑现代演示模板（CC BY-NC-SA 4.0）",
                    category="Editable PPTX",
                    tags=["Showeet", "Editable", "16:9"],
                    slide_count=None,
                    source_url=link,
                    pptx_url="",  # 下载时解析带时效参数的 /download/ 按钮
                    cover_url=cover_url,
                    license="CC BY-NC-SA 4.0",
                    attribution="Template design by Showeet (CC BY-NC-SA 4.0)",
                    score=4.1,
                ))
                if len(collected) >= limit:
                    return collected[:limit]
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
                raise RuntimeError(f"Showeet 候选缺少详情页 URL：{candidate.template_id}")
            blob, _ = http_get(candidate.source_url, timeout=20, tries=2)
            page_html = blob.decode("utf-8", errors="replace")
            dl_url = _pick_showeet_ppt_link([html_lib.unescape(u) for u in _DL_RE.findall(page_html)])
            if not dl_url:
                raise RuntimeError(f"未在 {candidate.source_url} 找到 PowerPoint 下载链接")
        return download_pptx(dl_url, dest_pptx, timeout=90)
