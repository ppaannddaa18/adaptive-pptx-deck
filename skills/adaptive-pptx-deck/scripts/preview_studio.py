#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""零依赖本地交互式预览与微调工作台（preview_studio.py）。

基于 Python 标准库 http.server，无需 Node/npm：
- 左侧缩略图导航 + 中间 16:9 画布（svg 页支持实时 SVG 矢量渲染，其余页显示 render_qa PNG，
  并可叠加 deck_shapes.json 形状包围盒与角色/unit 标签）；
- 右侧面板直接编辑当前页 brief.json 字段（title/kicker/takeaway/items/chart/flip/source/templateSlide），
  点击「重建本页」后台调用 build_deck.py --pages N + 单页局部渲染实时刷新；
- 画布点击打点添加批注，持久化到 <out>/build/review_annotations.json 供 Agent 定点修复；
- 所有修改严格回写源码层（brief.json / svg_slides/*.svg），绝不绕过构建链私改 PPTX XML。

用法：
  python scripts/preview_studio.py --brief "$OUT/brief.json" --out "$OUT" --port 8765
"""
from __future__ import annotations

import argparse
import hmac
import json
import math
import os
import re
import secrets
import shutil
import sys
import tempfile
import threading
import time
import urllib.parse
import uuid
import webbrowser
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from typing import Any

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        _stream.reconfigure(encoding="utf-8", errors="replace")

_HERE = os.path.dirname(os.path.abspath(__file__))
_ROOT = os.path.dirname(_HERE)
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

import build_deck  # noqa: E402
import render_qa  # noqa: E402
import safeio  # noqa: E402
import svg_lint  # noqa: E402
import svg_to_dml  # noqa: E402


class StudioContext:
    """封装预览工作台的状态、文件读写与单页/全稿重建锁。"""

    def __init__(
        self,
        brief_path: str,
        out_dir: str,
        *,
        template: str | None = None,
        template_id: str | None = None,
        template_home: str | None = None,
        theme: str | None = None,
        brand_theme: str | None = None,
        render_engine: str = "powerpoint",
    ) -> None:
        self.brief_path = os.path.abspath(brief_path)
        self.brief_dir = os.path.dirname(self.brief_path)
        self.out_dir = os.path.abspath(out_dir)
        self.build_dir = os.path.join(self.out_dir, "build")
        self.qa_dir = os.path.join(self.out_dir, "qa")
        self.cache_dir = os.path.join(self.build_dir, "studio_cache")
        self.deck_path = os.path.join(self.out_dir, "deck.pptx")
        self.inventory_path = os.path.join(self.build_dir, "deck_shapes.json")
        self.annotations_path = os.path.join(self.build_dir, "review_annotations.json")
        self.html_path = os.path.join(_ROOT, "assets", "studio", "index.html")

        self.template = os.path.abspath(template) if template else None
        self.template_id = template_id
        self.template_home = template_home
        self.theme = theme
        self.brand_theme = brand_theme
        self.render_engine = render_engine
        self._lock = threading.RLock()
        self._rebuild_lock = threading.Lock()
        self.auth_token = secrets.token_urlsafe(24)

        os.makedirs(self.build_dir, exist_ok=True)
        os.makedirs(self.qa_dir, exist_ok=True)
        os.makedirs(self.cache_dir, exist_ok=True)

    def _validate_asset_paths_in_page(self, page_data: dict[str, Any]) -> None:
        """限制通过 Studio HTTP API 写入的图片/SVG 路径必须在 brief_dir 或 out_dir 内（防任意本地文件读取）。"""
        allowed_roots = [os.path.realpath(self.brief_dir), os.path.realpath(self.out_dir)]

        def _check_path(raw: Any, field: str) -> None:
            if not isinstance(raw, str) or not raw.strip():
                return
            p = raw.strip()
            if p.lower().startswith(("http://", "https://", "file://", "ftp://", "data:")):
                raise ValueError(f"字段 {field} 不允许外部或特殊协议 URL：{p[:48]}")
            full = p if os.path.isabs(p) else os.path.normpath(os.path.join(self.brief_dir, p))
            real_p = os.path.realpath(full)
            ok = False
            for r in allowed_roots:
                try:
                    if os.path.commonpath([r, real_p]) == r:
                        ok = True
                        break
                except ValueError:
                    continue
            if not ok:
                raise ValueError(f"安全拦截：{field} 路径越界，必须位于项目目录内：{raw!r}")

        def _walk_val(obj: Any, prefix: str) -> None:
            if isinstance(obj, dict):
                for k, v in obj.items():
                    if k == "svg_file":
                        _check_path(v, f"{prefix}.{k}")
                    elif k in ("image", "photo", "bg_image", "side_image"):
                        if isinstance(v, str):
                            _check_path(v, f"{prefix}.{k}")
                        elif isinstance(v, dict) and "path" in v:
                            _check_path(v.get("path"), f"{prefix}.{k}.path")
                    elif k == "images" and isinstance(v, list):
                        for idx_i, it in enumerate(v):
                            if isinstance(it, str):
                                _check_path(it, f"{prefix}.images[{idx_i}]")
                            elif isinstance(it, dict) and "path" in it:
                                _check_path(it.get("path"), f"{prefix}.images[{idx_i}].path")
                    else:
                        _walk_val(v, f"{prefix}.{k}")
            elif isinstance(obj, list):
                for idx_i, it in enumerate(obj):
                    _walk_val(it, f"{prefix}[{idx_i}]")

        _walk_val(page_data, "page")

    def load_brief(self) -> dict[str, Any]:
        with self._lock:
            return build_deck.load_json(self.brief_path)

    def save_brief(self, brief: dict[str, Any]) -> None:
        with self._lock:
            safeio.atomic_write_json(self.brief_path, brief, backup_suffix=".pre-studio")

    def load_inventory(self) -> dict[str, Any] | None:
        if not os.path.isfile(self.inventory_path):
            return None
        try:
            with open(self.inventory_path, "r", encoding="utf-8") as fh:
                return json.load(fh)
        except Exception:
            return None

    def load_annotations(self) -> list[dict[str, Any]]:
        if not os.path.isfile(self.annotations_path):
            return []
        try:
            with open(self.annotations_path, "r", encoding="utf-8") as fh:
                data = json.load(fh)
            raw_list = data.get("annotations") if isinstance(data, dict) else (data if isinstance(data, list) else [])
            clean: list[dict[str, Any]] = []
            for item in raw_list:
                if not isinstance(item, dict):
                    continue
                try:
                    page_n = max(1, int(item.get("page") or 1))
                    x_pct = float(item.get("xPct") if item.get("xPct") is not None else 50.0)
                    y_pct = float(item.get("yPct") if item.get("yPct") is not None else 50.0)
                    if not (math.isfinite(x_pct) and math.isfinite(y_pct)):
                        continue
                except (TypeError, ValueError):
                    continue
                clean.append({
                    "id": str(item.get("id") or f"ann_{uuid.uuid4().hex[:8]}"),
                    "page": page_n,
                    "xPct": round(max(0.0, min(100.0, x_pct)), 2),
                    "yPct": round(max(0.0, min(100.0, y_pct)), 2),
                    "text": str(item.get("text") or ""),
                    "resolved": bool(item.get("resolved", False)),
                    "createdAt": str(item.get("createdAt") or ""),
                })
            return clean
        except Exception:
            pass
        return []

    def save_annotations(self, items: list[dict[str, Any]]) -> None:
        with self._lock:
            payload = {
                "formatVersion": 1,
                "brief": self.brief_path,
                "updatedAt": time.strftime("%Y-%m-%dT%H:%M:%S"),
                "annotations": items,
            }
            safeio.atomic_write_json(self.annotations_path, payload, backup_suffix=".pre-ann")

    def resolve_active_theme(self, brief: dict[str, Any]) -> dict[str, Any]:
        eff_tid = self.template_id or brief.get("templateId")
        explicit_tname = self.brand_theme or self.theme or brief.get("brandTheme")
        tname = explicit_tname or brief.get("theme") or build_deck.DEFAULT_THEME
        try:
            if not explicit_tname and eff_tid:
                try:
                    import template_bind
                    tdir = template_bind.resolve_template_dir(str(eff_tid), self.template_home)
                    tpl_theme = os.path.join(tdir, "theme.json")
                    if os.path.isfile(tpl_theme):
                        return build_deck.normalize_theme(build_deck.load_json(tpl_theme))
                except Exception:
                    pass
            if tname == "from-template":
                derived = os.path.join(self.build_dir, "theme_from_template.json")
                if os.path.isfile(derived):
                    return build_deck.normalize_theme(build_deck.load_json(derived))
                tname = build_deck.DEFAULT_THEME
            theme_obj, _ = build_deck.resolve_theme(tname, self.brief_dir)
            return theme_obj
        except (Exception, SystemExit):
            theme_obj, _ = build_deck.resolve_theme(build_deck.DEFAULT_THEME, self.brief_dir)
            return theme_obj

    def slide_png_path(self, page_no: int) -> str:
        return os.path.join(self.qa_dir, f"slide-{page_no:02d}.png")

    def _resolve_svg_file(self, page: dict[str, Any], *, for_write: bool = False) -> str | None:
        sf = page.get("svg_file")
        if not isinstance(sf, str) or not sf.strip():
            return None
        cand = sf if os.path.isabs(sf) else os.path.normpath(os.path.join(self.brief_dir, sf))
        real_target = os.path.realpath(cand)
        allowed_roots = [os.path.realpath(self.brief_dir), os.path.realpath(self.out_dir)]
        if not for_write:
            allowed_roots.append(os.path.realpath(os.path.join(_ROOT, "assets")))
        in_allowed = False
        for root in allowed_roots:
            try:
                if os.path.commonpath([root, real_target]) == root:
                    in_allowed = True
                    break
            except ValueError:
                continue
        if not in_allowed or not real_target.lower().endswith(".svg"):
            raise ValueError(f"svg_file 路径越界或非 .svg 文件：{sf!r}")
        return real_target

    def get_slide_svg(self, page_no: int, *, raw: bool = False) -> tuple[str | None, dict[str, Any] | None]:
        brief = self.load_brief()
        pages = brief.get("pages") or []
        if not (1 <= page_no <= len(pages)):
            return None, None
        page = pages[page_no - 1]
        svg_text = None
        if isinstance(page.get("svg"), str) and page["svg"].strip():
            svg_text = page["svg"]
        else:
            sf_path = self._resolve_svg_file(page, for_write=False)
            if sf_path and os.path.isfile(sf_path):
                with open(sf_path, "r", encoding="utf-8-sig") as fh:
                    svg_text = fh.read()
        if not svg_text:
            return None, None
        theme = self.resolve_active_theme(brief)
        lint_res = svg_lint.lint_svg(svg_text, theme=theme, base_dir=self.brief_dir)
        if raw:
            return svg_text, lint_res
        resolved = svg_to_dml.expand_theme_tokens(svg_text, theme)
        return resolved, lint_res

    def save_slide_svg(self, page_no: int, svg_text: str) -> dict[str, Any]:
        with self._lock:
            brief = self.load_brief()
            pages = brief.get("pages") or []
            if not (1 <= page_no <= len(pages)):
                raise ValueError(f"页码越界：{page_no}")
            page = pages[page_no - 1]
            theme = self.resolve_active_theme(brief)
            lint_res = svg_lint.lint_svg(svg_text, theme=theme, base_dir=self.brief_dir)
            sf_path = self._resolve_svg_file(page, for_write=True)
            if sf_path:
                safeio.commit_files({sf_path: svg_text.encode("utf-8")}, backup_suffix=".pre-studio")
            else:
                page["svg"] = svg_text
                self.save_brief(brief)
            return lint_res

    def get_state(self) -> dict[str, Any]:
        brief = self.load_brief()
        inv = self.load_inventory()
        anns = self.load_annotations()
        pages = brief.get("pages") or []

        inv_by_brief_page: dict[int, dict[str, Any]] = {}
        if inv and isinstance(inv.get("slides"), list):
            for sl in inv["slides"]:
                bp = int(sl.get("briefPage") or sl.get("index") or 0)
                if bp > 0:
                    inv_by_brief_page[bp] = sl

        slides_info: list[dict[str, Any]] = []
        for idx, p in enumerate(pages, 1):
            png_p = self.slide_png_path(idx)
            has_png = os.path.isfile(png_p)
            png_mtime = int(os.path.getmtime(png_p) * 1000) if has_png else 0
            has_svg = bool(
                (p.get("archetype") in ("svg", "svg_canvas"))
                or str(p.get("source") or "").strip().lower() == "svg"
                or p.get("svg")
                or p.get("svg_file")
            )
            inv_sl = inv_by_brief_page.get(idx) or {}
            slides_info.append({
                "page": idx,
                "archetype": p.get("archetype") or "bullets",
                "title": p.get("title") or (p.get("quote") or "")[:24] or f"Slide {idx}",
                "source": inv_sl.get("source") or p.get("source") or ("svg" if has_svg else "auto"),
                "templateSlide": inv_sl.get("templateSlide") or p.get("templateSlide"),
                "hasPng": has_png,
                "pngUrl": f"/api/slide/{idx}/image?t={png_mtime}" if has_png else None,
                "hasSvg": has_svg,
                "svgUrl": f"/api/slide/{idx}/svg?t={int(time.time() * 1000)}" if has_svg else None,
                "shapes": inv_sl.get("shapes") or [],
            })

        return {
            "briefPath": self.brief_path,
            "outDir": self.out_dir,
            "widthPt": float((inv or {}).get("widthPt") or (brief.get("slide") or {}).get("width_pt") or 960.0),
            "heightPt": float((inv or {}).get("heightPt") or (brief.get("slide") or {}).get("height_pt") or 540.0),
            "warnings": (inv or {}).get("warnings") or [],
            "degraded": bool((inv or {}).get("degraded", False)),
            "config": {
                "templateId": self.template_id or brief.get("templateId"),
                "brandTheme": self.brand_theme or brief.get("brandTheme"),
                "theme": self.theme or brief.get("theme"),
                "renderEngine": self.render_engine,
            },
            "brief": brief,
            "slides": slides_info,
            "annotations": anns,
        }

    def update_slide(self, page_no: int, page_data: dict[str, Any], charts_patch: dict[str, Any] | None = None) -> None:
        if not isinstance(page_data, dict):
            raise ValueError("页面数据必须是 JSON 对象")
        self._validate_asset_paths_in_page(page_data)
        with self._lock:
            brief = self.load_brief()
            pages = brief.get("pages") or []
            if not (1 <= page_no <= len(pages)):
                raise ValueError(f"页码越界：{page_no}（总页数 {len(pages)}）")
            pages[page_no - 1] = page_data
            brief["pages"] = pages
            if isinstance(charts_patch, dict):
                charts = dict(brief.get("charts") or {})
                charts.update(charts_patch)
                brief["charts"] = charts
            self.save_brief(brief)

    def rebuild(self, *, page_no: int | None = None, full: bool = False, skip_render: bool = False) -> dict[str, Any]:
        """执行单页热重建（--pages N）或全稿重建；使用独立构建锁避免阻塞 /api/state 读取。"""
        if not self._rebuild_lock.acquire(blocking=False):
            raise RuntimeError("REBUILD_IN_PROGRESS")
        try:
            t0 = time.time()
            brief = self.load_brief()
            total_pages = len(brief.get("pages") or [])
            if page_no is not None and not full:
                if not (1 <= int(page_no) <= max(1, total_pages)):
                    raise ValueError(f"页码越界：{page_no}（总页数 {total_pages}）")
            eff_tid = self.template_id or brief.get("templateId")
            eff_brand = self.brand_theme or brief.get("brandTheme")
            build_kwargs: dict[str, Any] = {
                "template": self.template,
                "theme_override": self.theme,
                "template_id": eff_tid,
                "template_home": self.template_home,
            }
            if "brand_theme" in build_deck.build.__code__.co_varnames:
                build_kwargs["brand_theme"] = eff_brand
            elif eff_brand and not self.theme:
                build_kwargs["theme_override"] = eff_brand

            if page_no is not None and not full:
                p_dir = os.path.join(self.cache_dir, f"page_{page_no:02d}")
                os.makedirs(p_dir, exist_ok=True)
                p_deck = os.path.join(p_dir, "deck.pptx")
                build_deck.build(
                    self.brief_path,
                    p_deck,
                    pages_filter=[str(page_no)],
                    **build_kwargs,
                )
                p_inv_path = os.path.join(p_dir, "build", "deck_shapes.json")
                p_inv = build_deck.load_json(p_inv_path) if os.path.isfile(p_inv_path) else {}
                with self._lock:
                    main_inv = self.load_inventory()
                    if p_inv and p_inv.get("slides"):
                        new_sl = dict(p_inv["slides"][0])
                        new_sl["index"] = page_no
                        new_sl["briefPage"] = page_no
                        page_warnings = list(p_inv.get("warnings") or [])
                        if main_inv and isinstance(main_inv.get("slides"), list):
                            replaced = False
                            for i, sl in enumerate(main_inv["slides"]):
                                if int(sl.get("briefPage") or sl.get("index") or 0) == page_no:
                                    main_inv["slides"][i] = new_sl
                                    replaced = True
                                    break
                            if not replaced:
                                main_inv["slides"].append(new_sl)
                            def _is_target_page_warn(w: Any) -> bool:
                                if isinstance(w, dict):
                                    return str(w.get("briefPage", "-")) == str(page_no)
                                return f" briefPage={page_no} " in f" {w} "

                            kept_warnings = [
                                w for w in (main_inv.get("warnings") or [])
                                if not _is_target_page_warn(w)
                            ]
                            merged_warnings = kept_warnings + page_warnings
                            main_inv["warnings"] = merged_warnings
                            main_inv["degraded"] = bool(merged_warnings)
                            safeio.atomic_write_json(self.inventory_path, main_inv)
                        else:
                            norm_inv = dict(p_inv)
                            norm_inv["file"] = self.deck_path
                            norm_inv["slides"] = [new_sl]
                            norm_inv["warnings"] = page_warnings
                            norm_inv["degraded"] = bool(page_warnings)
                            safeio.atomic_write_json(self.inventory_path, norm_inv)

                render_warn = None
                if not skip_render:
                    p_qa = os.path.join(p_dir, "qa")
                    try:
                        paths, _ = render_qa.render(p_deck, p_qa, dpi=150, engine=self.render_engine)
                        if paths and os.path.isfile(paths[0]):
                            dst_png = self.slide_png_path(page_no)
                            fd, tmp_png = tempfile.mkstemp(
                                prefix=os.path.basename(dst_png) + ".",
                                suffix=".tmp.png",
                                dir=os.path.dirname(dst_png),
                            )
                            os.close(fd)
                            try:
                                shutil.copyfile(paths[0], tmp_png)
                                safeio._replace_with_retry(tmp_png, dst_png)
                            finally:
                                safeio._remove_quietly(tmp_png)
                    except Exception as exc:
                        render_warn = f"单页渲染未完成（{self.render_engine}）：{exc}"

                return {
                    "ok": True,
                    "mode": "single",
                    "page": page_no,
                    "elapsedMs": int((time.time() - t0) * 1000),
                    "warnings": p_inv.get("warnings") or [],
                    "degraded": bool(p_inv.get("degraded", False)),
                    "renderWarning": render_warn,
                }

            build_deck.build(self.brief_path, self.deck_path, **build_kwargs)
            inv = self.load_inventory() or {}
            render_warn = None
            if not skip_render:
                try:
                    render_qa.render(self.deck_path, self.qa_dir, dpi=150, engine=self.render_engine)
                except Exception as exc:
                    render_warn = f"全稿渲染未完成（{self.render_engine}）：{exc}"
            return {
                "ok": True,
                "mode": "full",
                "elapsedMs": int((time.time() - t0) * 1000),
                "warnings": inv.get("warnings") or [],
                "degraded": bool(inv.get("degraded", False)),
                "renderWarning": render_warn,
            }
        finally:
            self._rebuild_lock.release()


def _make_handler(ctx: StudioContext):
    class StudioHandler(BaseHTTPRequestHandler):
        def log_message(self, fmt: str, *args: Any) -> None:
            pass

        def _send_bytes(
            self,
            status: int,
            content_type: str,
            blob: bytes,
            *,
            extra_headers: dict[str, str] | None = None,
        ) -> None:
            self.send_response(status)
            self.send_header("Content-Type", content_type)
            self.send_header("Content-Length", str(len(blob)))
            self.send_header("Cache-Control", "no-store")
            self.send_header("X-Content-Type-Options", "nosniff")
            if extra_headers:
                for hk, hv in extra_headers.items():
                    self.send_header(hk, hv)
            self.end_headers()
            self.wfile.write(blob)

        def _send_json(self, status: int, data: Any) -> None:
            blob = json.dumps(data, ensure_ascii=False).encode("utf-8")
            self._send_bytes(status, "application/json; charset=utf-8", blob)

        def _drain_body(self) -> None:
            try:
                length = int(self.headers.get("Content-Length") or "0")
                if 0 < length <= 8 * 1024 * 1024:
                    self.rfile.read(length)
            except Exception:
                pass

        def _check_origin_and_host(self, *, is_post: bool = False) -> str | None:
            try:
                bound_host = str(getattr(self.server, "server_address", ("127.0.0.1", 0))[0] or "").lower()
                allowed_hosts = {"127.0.0.1", "localhost", "::1"}
                if bound_host and bound_host not in ("0.0.0.0", "::"):
                    allowed_hosts.add(bound_host)
                allow_any_host = bound_host in ("0.0.0.0", "::")
                srv_port = getattr(self.server, "server_port", None)
                host_hdr = (self.headers.get("Host") or "").strip()
                if host_hdr and not allow_any_host:
                    parsed_h = urllib.parse.urlparse(f"http://{host_hdr}")
                    _ = parsed_h.port  # 触发畸形端口 ValueError 捕获
                    if (parsed_h.hostname or "").lower() not in allowed_hosts:
                        return f"禁止非本机 Host 访问：{host_hdr}"
                origin_hdr = (self.headers.get("Origin") or "").strip()
                if origin_hdr:
                    parsed_o = urllib.parse.urlparse(origin_hdr)
                    o_host = (parsed_o.hostname or "").lower()
                    if not allow_any_host and o_host not in allowed_hosts:
                        return f"禁止跨源请求：{origin_hdr}"
                    # 显式解析默认端口（http=80, https=443），防止 localhost:80 借 port=None 绕过
                    eff_port = parsed_o.port or (443 if parsed_o.scheme == "https" else 80)
                    if srv_port is not None and eff_port != srv_port:
                        return f"禁止跨端口来源请求：{origin_hdr}"
                if is_post:
                    ct = (self.headers.get("Content-Type") or "").split(";")[0].strip().lower()
                    if ct != "application/json":
                        return f"POST 必须携带 Content-Type: application/json，收到：{ct or '<empty>'}"
                    tok = (self.headers.get("X-Studio-Token") or "").strip().encode(
                        "utf-8", "surrogateescape")
                    if not tok or not hmac.compare_digest(tok, ctx.auth_token.encode("utf-8")):
                        return "写接口必须携带有效 X-Studio-Token"
                return None
            except ValueError as exc:
                return f"请求头 Host/Origin 格式非法：{exc}"

        def _read_json(self) -> dict[str, Any]:
            raw_len = self.headers.get("Content-Length") or "0"
            try:
                length = int(raw_len)
            except ValueError as exc:
                raise ValueError("非法的 Content-Length") from exc
            if length < 0 or length > 8 * 1024 * 1024:
                raise ValueError(f"请求体过大或非法：{length}")
            raw = self.rfile.read(length) if length > 0 else b"{}"
            parsed = json.loads(raw.decode("utf-8"))
            if not isinstance(parsed, dict):
                raise ValueError("请求 JSON 顶层必须是对象")
            return parsed

        def do_GET(self) -> None:
            err_msg = self._check_origin_and_host(is_post=False)
            if err_msg:
                self._send_json(HTTPStatus.FORBIDDEN, {"error": err_msg})
                return
            parsed = urllib.parse.urlparse(self.path)
            path = parsed.path
            qs = urllib.parse.parse_qs(parsed.query)
            try:
                if path in ("/", "/index.html"):
                    with open(ctx.html_path, "r", encoding="utf-8") as fh:
                        html_txt = fh.read()
                    token_script = f"<script>window.__STUDIO_TOKEN__={json.dumps(ctx.auth_token)};</script>"
                    if "</head>" in html_txt:
                        html_txt = html_txt.replace("</head>", token_script + "\n</head>", 1)
                    else:
                        html_txt = token_script + html_txt
                    self._send_bytes(HTTPStatus.OK, "text/html; charset=utf-8", html_txt.encode("utf-8"))
                    return
                if path == "/api/health":
                    self._send_json(HTTPStatus.OK, {"ok": True, "pid": os.getpid(), "version": 1})
                    return
                if path == "/api/state":
                    self._send_json(HTTPStatus.OK, ctx.get_state())
                    return

                m_img = re.fullmatch(r"/api/slide/(\d+)/image", path)
                if m_img:
                    pno = int(m_img.group(1))
                    png_p = ctx.slide_png_path(pno)
                    if not os.path.isfile(png_p):
                        self._send_json(HTTPStatus.NOT_FOUND, {"error": f"尚未渲染第 {pno} 页预览图"})
                        return
                    with open(png_p, "rb") as fh:
                        self._send_bytes(HTTPStatus.OK, "image/png", fh.read())
                    return

                m_svg = re.fullmatch(r"/api/slide/(\d+)/svg", path)
                if m_svg:
                    pno = int(m_svg.group(1))
                    raw_flag = (qs.get("raw", ["0"])[0] == "1")
                    svg_txt, lint_res = ctx.get_slide_svg(pno, raw=raw_flag)
                    if svg_txt is None:
                        self._send_json(HTTPStatus.NOT_FOUND, {"error": f"第 {pno} 页没有 SVG 源码"})
                        return
                    if raw_flag:
                        self._send_json(HTTPStatus.OK, {"svg": svg_txt, "lint": lint_res})
                    else:
                        # 强制沙箱 CSP，阻断直接打开 /api/slide/N/svg 时的同源脚本 XSS
                        self._send_bytes(
                            HTTPStatus.OK,
                            "image/svg+xml; charset=utf-8",
                            svg_txt.encode("utf-8"),
                            extra_headers={"Content-Security-Policy": "sandbox; default-src 'none'; style-src 'unsafe-inline'"},
                        )
                    return

                self._send_json(HTTPStatus.NOT_FOUND, {"error": f"未知路径：{path}"})
            except (Exception, SystemExit) as exc:
                self._send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"error": f"{type(exc).__name__}: {exc}"})

        def do_POST(self) -> None:
            err_msg = self._check_origin_and_host(is_post=True)
            if err_msg:
                self._drain_body()
                self._send_json(HTTPStatus.FORBIDDEN, {"error": err_msg})
                return
            parsed = urllib.parse.urlparse(self.path)
            path = parsed.path
            try:
                body = self._read_json()

                m_sl = re.fullmatch(r"/api/slide/(\d+)", path)
                if m_sl:
                    pno = int(m_sl.group(1))
                    page_data = body.get("page") if "page" in body else body
                    charts_patch = body.get("charts") if isinstance(body, dict) else None
                    ctx.update_slide(pno, page_data, charts_patch=charts_patch)
                    self._send_json(HTTPStatus.OK, {"ok": True, "page": pno})
                    return

                m_svg = re.fullmatch(r"/api/slide/(\d+)/svg", path)
                if m_svg:
                    pno = int(m_svg.group(1))
                    svg_txt = str(body.get("svg") or "")
                    lint_res = ctx.save_slide_svg(pno, svg_txt)
                    self._send_json(HTTPStatus.OK, {"ok": True, "page": pno, "lint": lint_res})
                    return

                if path == "/api/rebuild":
                    pno = body.get("page")
                    full = bool(body.get("full", False))
                    skip_render = bool(body.get("skipRender", False))
                    try:
                        res = ctx.rebuild(
                            page_no=int(pno) if pno is not None else None,
                            full=full,
                            skip_render=skip_render,
                        )
                    except RuntimeError as exc:
                        if str(exc) == "REBUILD_IN_PROGRESS":
                            self._send_json(HTTPStatus.CONFLICT, {"error": "已有重建任务正在执行，请稍后重试"})
                            return
                        raise
                    self._send_json(HTTPStatus.OK, res)
                    return

                if path == "/api/annotations":
                    action = str(body.get("action") or "add").lower()
                    with ctx._lock:
                        items = ctx.load_annotations()
                        if action == "add":
                            x_pct = float(body.get("xPct") if body.get("xPct") is not None else 50.0)
                            y_pct = float(body.get("yPct") if body.get("yPct") is not None else 50.0)
                            if not (math.isfinite(x_pct) and math.isfinite(y_pct)):
                                self._send_json(HTTPStatus.BAD_REQUEST, {"error": "批注坐标非法"})
                                return
                            item = {
                                "id": f"ann_{uuid.uuid4().hex[:8]}",
                                "page": max(1, int(body.get("page") or 1)),
                                "xPct": round(max(0.0, min(100.0, x_pct)), 2),
                                "yPct": round(max(0.0, min(100.0, y_pct)), 2),
                                "text": str(body.get("text") or "").strip(),
                                "resolved": False,
                                "createdAt": time.strftime("%Y-%m-%dT%H:%M:%S"),
                            }
                            if not item["text"]:
                                self._send_json(HTTPStatus.BAD_REQUEST, {"error": "批注内容不能为空"})
                                return
                            items.append(item)
                            ctx.save_annotations(items)
                            self._send_json(HTTPStatus.OK, {"ok": True, "item": item, "annotations": items})
                            return
                        if action == "toggle":
                            aid = str(body.get("id") or "")
                            for it in items:
                                if it.get("id") == aid:
                                    it["resolved"] = not bool(it.get("resolved"))
                            ctx.save_annotations(items)
                            self._send_json(HTTPStatus.OK, {"ok": True, "annotations": items})
                            return
                        if action == "delete":
                            aid = str(body.get("id") or "")
                            items = [it for it in items if it.get("id") != aid]
                            ctx.save_annotations(items)
                            self._send_json(HTTPStatus.OK, {"ok": True, "annotations": items})
                            return
                    self._send_json(HTTPStatus.BAD_REQUEST, {"error": f"不支持的批注动作：{action}"})
                    return

                self._send_json(HTTPStatus.NOT_FOUND, {"error": f"未知路径：{path}"})
            except (Exception, SystemExit) as exc:
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": f"{type(exc).__name__}: {exc}"})

    return StudioHandler


def create_server(ctx: StudioContext, host: str = "127.0.0.1", port: int = 8765) -> ThreadingHTTPServer:
    return ThreadingHTTPServer((host, port), _make_handler(ctx))


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="adaptive-pptx-deck 本地零依赖预览与微调工作台")
    ap.add_argument("--brief", required=True, help="brief.json 绝对路径")
    ap.add_argument("--out", required=True, help="输出根目录（含 deck.pptx / build/ / qa/）")
    ap.add_argument("--host", default="127.0.0.1")
    ap.add_argument("--port", type=int, default=8765)
    ap.add_argument("--template", help="可选：旧模式母版 .pptx")
    ap.add_argument("--template-id", help="可选：方案 B 模板 ID")
    ap.add_argument("--template-home", help="可选：全局模板库目录")
    ap.add_argument("--theme", help="可选：覆盖主题名或主题 JSON")
    ap.add_argument("--brand-theme", help="可选：Brand/Layout 解耦品牌主题 JSON 或主题名")
    ap.add_argument("--render-engine", default="powerpoint", choices=("powerpoint", "libreoffice"))
    ap.add_argument("--no-browser", action="store_true", help="启动后不自动打开系统浏览器")
    args = ap.parse_args(argv)

    if not os.path.isfile(args.brief):
        print(f"[fail] 找不到简报：{args.brief}", file=sys.stderr)
        return 1

    ctx = StudioContext(
        args.brief,
        args.out,
        template=args.template,
        template_id=args.template_id,
        template_home=args.template_home,
        theme=args.theme,
        brand_theme=args.brand_theme,
        render_engine=args.render_engine,
    )
    server = create_server(ctx, host=args.host, port=args.port)
    actual_port = server.server_address[1]
    if args.host == "0.0.0.0":
        url = f"http://127.0.0.1:{actual_port}/"
    elif args.host == "::":
        url = f"http://[::1]:{actual_port}/"
    elif ":" in args.host and not args.host.startswith("["):
        url = f"http://[{args.host}]:{actual_port}/"
    else:
        url = f"http://{args.host}:{actual_port}/"
    print(f"[ok] Preview Studio 已启动：{url}")
    print(f"     简报：{ctx.brief_path}")
    print(f"     批注：{ctx.annotations_path}")
    print("     按 Ctrl+C 停止服务。")
    if not args.no_browser:
        try:
            webbrowser.open(url)
        except Exception:
            pass
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n[ok] Preview Studio 已停止。")
    finally:
        server.server_close()
    return 0


if __name__ == "__main__":
    sys.exit(main())
