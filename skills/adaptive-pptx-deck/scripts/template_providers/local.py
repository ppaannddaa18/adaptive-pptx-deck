"""Provider: 本地模板库（全局 ~/.adaptive-pptx/templates/library + 可选 --local-dir）。

同时支持：
1. 已通过 ``template_hub.py import`` 或 ``fetch`` 入库到全局库的原生可编辑模板；
2. 通过 ``--local-dir <目录>`` 临时挂载的项目/企业本地模板目录里的 ``.pptx`` / ``.potx`` 文件。

自动过滤整页位图 / 不可编辑模板，确保绝不进入候选联系表。
"""
from __future__ import annotations

import glob
import hashlib
import json
import os
from typing import Any

from .base import (
    MIN_EDITABLE_SLIDE_RATIO,
    MIN_TEMPLATE_SLIDES,
    TemplateCandidate,
    TemplateProvider,
    default_template_home,
    expand_query_tokens,
    file_sha256,
    prepare_pptx_bytes,
    quick_check_editable_pptx,
    register_provider,
    safeio,
    sanitize_id,
)


def _inspect_local_file(path: str) -> tuple[bool, int | None, str]:
    """轻量校验本地 .pptx/.potx 是否原生可编辑，并返回 (是否可编辑, 页数, 拒绝原因)。"""
    try:
        with open(path, "rb") as fh:
            raw = fh.read()
        pptx_bytes, _ = prepare_pptx_bytes(raw)
        rep = quick_check_editable_pptx(pptx_bytes)
        return bool(rep["isEditable"]), int(rep["totalSlides"]), str(rep.get("reason") or "")
    except Exception as exc:  # noqa: BLE001
        return False, None, str(exc)


def _index_marks_non_editable(idx_path: str) -> tuple[bool | None, int | None]:
    """读取已有 template_index.json，判断其是否已被标记为不可编辑位图、单页或未授权模板。"""
    if not os.path.isfile(idx_path):
        return None, None
    try:
        with open(idx_path, "r", encoding="utf-8") as fh:
            idx = json.load(fh)
        slides = idx.get("slides") or []
        total = len(slides)
        if idx.get("isFlattenedTemplate") or idx.get("hasUnauthorizedNotice") or total < MIN_TEMPLATE_SLIDES:
            return True, total
        usable = int(idx.get("editableSlideCount") or 0)
        if usable == 0:
            return True, total
        ratio = idx.get("editableRatio")
        if ratio is not None and float(ratio) < MIN_EDITABLE_SLIDE_RATIO:
            return True, total
        if "hasUnauthorizedNotice" not in idx:
            return None, total
        return False, total
    except Exception:
        return None, None


@register_provider
class LocalTemplateProvider(TemplateProvider):
    name = "local"
    display_name = "Local Library"

    @staticmethod
    def _score(cand: TemplateCandidate, tokens: list[str]) -> float:
        if not tokens:
            return 3.0
        hay = " ".join([
            cand.template_id,
            cand.title,
            cand.description,
            cand.category,
            " ".join(cand.tags),
        ]).lower()
        score = 0.0
        for tok in tokens:
            if tok in cand.title.lower() or tok in cand.template_id.lower():
                score += 4.5
            elif tok in hay:
                score += 2.5
        return score

    def _scan_global_library(self, template_home: str) -> list[TemplateCandidate]:
        lib_dir = os.path.join(template_home, "library")
        if not os.path.isdir(lib_dir):
            return []
        out: list[TemplateCandidate] = []
        for entry in sorted(os.listdir(lib_dir)):
            folder = os.path.join(lib_dir, entry)
            pptx_path = os.path.join(folder, "template.pptx")
            if not os.path.isfile(pptx_path):
                continue
            meta_path = os.path.join(folder, "meta.json")
            meta: dict[str, Any] = {}
            if os.path.isfile(meta_path):
                try:
                    with open(meta_path, "r", encoding="utf-8") as fh:
                        meta = json.load(fh)
                except Exception:
                    meta = {}

            # 过滤历史残留的位图色板来源
            if str(meta.get("provider") or "").lower() == "ai_ppt_template" or "palette only" in str(meta.get("license") or "").lower():
                print(f"[skip] local 跳过历史位图色板模板：{entry}")
                continue

            idx_non_edit, idx_slides = _index_marks_non_editable(os.path.join(folder, "template_index.json"))
            if idx_non_edit is True:
                print(f"[skip] local 跳过不可编辑位图模板：{entry}")
                continue
            if idx_non_edit is None:
                ok_edit, slide_cnt, reason = _inspect_local_file(pptx_path)
                if not ok_edit:
                    print(f"[skip] local 跳过不可编辑模板 {entry}：{reason}")
                    continue
            else:
                slide_cnt = idx_slides

            thumb1 = os.path.join(folder, "thumbs", "slide-01.png")
            cover_path = thumb1 if os.path.isfile(thumb1) else ""
            if not cover_path:
                alt = os.path.join(folder, "cover.jpg")
                if os.path.isfile(alt):
                    cover_path = alt
            orig_prov = str(meta.get("provider") or "local").strip()
            tags = [str(t) for t in (meta.get("tags") or [])]
            if orig_prov and orig_prov.lower() != "local" and orig_prov not in tags:
                tags.append(orig_prov)
            out.append(TemplateCandidate(
                template_id=entry,
                provider=self.name,
                slug=str(meta.get("slug") or entry),
                title=str(meta.get("title") or entry),
                description=str(meta.get("description") or "全局本地模板库"),
                category=str(meta.get("category") or "Local"),
                tags=tags,
                colors=[str(c) for c in (meta.get("colors") or [])],
                slide_count=slide_cnt if slide_cnt is not None else meta.get("slideCount"),
                source_url=str(meta.get("sourceUrl") or meta.get("source_url") or ""),
                local_path=os.path.abspath(pptx_path),
                cover_path=cover_path,
                license=str(meta.get("license") or "Local"),
                attribution=str(meta.get("attribution") or ""),
            ))
        return out

    def _scan_local_dir(self, local_dir: str) -> list[TemplateCandidate]:
        if not local_dir or not os.path.isdir(local_dir):
            return []
        out: list[TemplateCandidate] = []
        files = (
            glob.glob(os.path.join(local_dir, "**", "*.pptx"), recursive=True)
            + glob.glob(os.path.join(local_dir, "**", "*.potx"), recursive=True)
        )
        for path in sorted(files):
            base = os.path.basename(path)
            if base.startswith("~$") or ".bak" in base or ".pre-" in base or ".work." in base:
                continue
            ok_edit, slide_cnt, reason = _inspect_local_file(path)
            if not ok_edit:
                print(f"[skip] local-dir 跳过不可编辑模板 {base}：{reason}")
                continue
            stem = os.path.splitext(base)[0]
            rel_path = os.path.relpath(path, local_dir).replace("\\", "/")
            rel_dir = os.path.relpath(os.path.dirname(path), local_dir)
            tags = [p for p in rel_dir.replace("\\", "/").split("/") if p and p != "."]
            if rel_dir and rel_dir != ".":
                short_h = hashlib.sha1(rel_path.encode("utf-8")).hexdigest()[:6]
                tid = f"local_{sanitize_id(stem, 40)}_{short_h}"
            else:
                tid = f"local_{sanitize_id(stem, 48)}"
            out.append(TemplateCandidate(
                template_id=tid,
                provider=self.name,
                slug=sanitize_id(stem, 48),
                title=stem,
                description=f"挂载目录模板：{path}",
                category="Mounted Local",
                tags=tags,
                slide_count=slide_cnt,
                local_path=os.path.abspath(path),
                license="Local",
            ))
        return out

    def search(
        self,
        query: str,
        *,
        limit: int = 8,
        cache_dir: str,
        refresh: bool = False,
        template_home: str | None = None,
        local_dir: str | None = None,
        **kwargs: Any,
    ) -> list[TemplateCandidate]:
        home = template_home or default_template_home()
        tokens = expand_query_tokens(query)
        candidates: list[TemplateCandidate] = []
        seen_paths: set[str] = set()

        for cand in self._scan_global_library(home) + (self._scan_local_dir(local_dir) if local_dir else []):
            norm = os.path.normcase(os.path.abspath(cand.local_path))
            if norm in seen_paths:
                continue
            seen_paths.add(norm)
            sc = self._score(cand, tokens)
            if tokens and sc <= 0:
                continue
            cand.score = round(sc, 2)
            candidates.append(cand)

        candidates.sort(key=lambda c: c.score, reverse=True)
        return candidates[: max(1, int(limit))]

    def fetch(
        self,
        candidate: TemplateCandidate,
        dest_pptx: str,
        *,
        cache_dir: str,
    ) -> dict[str, Any]:
        src = candidate.local_path
        if not src or not os.path.isfile(src):
            raise RuntimeError(f"本地模板文件不存在：{src}")
        dest_abs = os.path.abspath(dest_pptx)
        src_abs = os.path.abspath(src)
        if not safeio.same_path(src_abs, dest_abs):
            with open(src_abs, "rb") as fh:
                blob = fh.read()
            pptx_bytes, _ = prepare_pptx_bytes(blob)
            os.makedirs(os.path.dirname(dest_abs), exist_ok=True)
            safeio.commit_files({dest_abs: pptx_bytes}, backup_suffix=".pre-fetch")
        return {
            "bytes": os.path.getsize(dest_abs),
            "sha256": file_sha256(dest_abs),
            "finalUrl": src_abs,
        }
