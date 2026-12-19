"""可插拔模板源（Provider）基类、数据模型与公共路径/网络/可编辑性校验工具。

所有在线或本地模板源统一实现 ``TemplateProvider`` 接口，便于按需增删源而不改上层
``template_hub.py`` 与 ``template_bind.py``。本模块同时提供：
- 安全 URL 编码与带重试的 HTTP 下载；
- 外层 ``.zip`` 自动解包与 ``.potx`` 无损归一化为 ``.pptx``；
- 全链路原生可编辑性检测（拒绝整页位图 / 死图模板）；
- 90+ 高频中英文主题扩展词表。
"""
from __future__ import annotations

import dataclasses
import hashlib
import io
import os
import re
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
import zipfile
from typing import Any

_SCRIPTS_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _SCRIPTS_DIR not in sys.path:
    sys.path.insert(0, _SCRIPTS_DIR)

import safeio  # noqa: E402
import net_utils  # noqa: E402

UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) AdaptiveDeck/2.1"
ZIP_MAGIC = b"PK\x03\x04"
PT_EMU = 12700.0
MIN_EDITABLE_SLIDE_RATIO = 0.30
MIN_TEMPLATE_SLIDES = 2

_PAGE_NUM_RE = re.compile(r"^\s*(?:第?\s*\d{1,3}(?:\s*/\s*\d{1,3})?\s*页?|P\.?\s*\d{1,3})\s*$", re.I)
_UNAUTHORIZED_COPY_RE = re.compile(
    r"\b(?:unauthorized\s+copy|this\s+file\s+was\s+copied\s+without\s+permission)\b",
    re.I,
)


class NonEditableTemplateError(RuntimeError):
    """模板为整页位图或可编辑页占比低于门槛时抛出的硬拦截异常。"""


# 常见中文检索词 → 英文扩展词，用于命中全部英文原生可编辑模板库
ZH_EN_EXPANSION: dict[str, tuple[str, ...]] = {
    # 商务与管理
    "商务": ("business", "corporate", "company", "executive"),
    "商业": ("business", "pitch", "startup", "strategy"),
    "企业": ("corporate", "company", "business", "enterprise"),
    "汇报": ("report", "business", "review", "annual", "quarterly"),
    "工作": ("work", "report", "business", "corporate", "summary"),
    "年终": ("annual", "yearly", "summary", "review", "report"),
    "述职": ("report", "review", "summary", "career", "business"),
    "报告": ("report", "business", "analysis", "review"),
    "年度": ("annual", "yearly", "report", "review"),
    "季度": ("quarterly", "report", "review"),
    "总结": ("summary", "review", "report", "recap"),
    "复盘": ("review", "retrospective", "summary", "report"),
    "项目": ("project", "proposal", "plan", "timeline", "roadmap"),
    "方案": ("proposal", "plan", "strategy", "business"),
    "策划": ("proposal", "plan", "marketing", "strategy"),
    "战略": ("strategy", "consulting", "roadmap", "framework"),
    "咨询": ("consulting", "strategy", "corporate", "minimal"),
    "管理": ("management", "corporate", "business", "team"),
    "职场": ("career", "office", "business", "professional"),
    "团队": ("team", "company", "meeting", "corporate"),
    "会议": ("meeting", "conference", "business", "agenda"),
    "招聘": ("hr", "hiring", "onboarding", "team"),
    "培训": ("training", "workshop", "onboarding", "course"),
    "简历": ("resume", "cv", "portfolio", "profile"),
    "求职": ("resume", "career", "portfolio", "interview"),
    # 科技、数据与产品
    "科技": ("technology", "tech", "ai", "digital", "modern", "futuristic"),
    "技术": ("technology", "tech", "engineering", "digital"),
    "人工智能": ("ai", "artificial", "technology", "data", "modern"),
    "数据": ("data", "analytics", "dashboard", "chart", "metrics"),
    "互联网": ("digital", "technology", "startup", "modern"),
    "软件": ("software", "tech", "app", "digital"),
    "产品": ("product", "launch", "roadmap", "pitch"),
    "路演": ("pitch", "startup", "investor", "deck"),
    "创业": ("startup", "pitch", "business", "innovation"),
    "创新": ("innovation", "modern", "technology", "creative"),
    "金融": ("finance", "financial", "banking", "investment"),
    "投资": ("investment", "finance", "pitch", "business"),
    "营销": ("marketing", "brand", "campaign", "social"),
    "品牌": ("brand", "marketing", "agency", "creative"),
    "电商": ("ecommerce", "retail", "shopping", "marketing"),
    "零售": ("retail", "shop", "commerce", "marketing"),
    "物流": ("logistics", "supply", "transport", "business"),
    "制造": ("manufacturing", "industrial", "industry", "engineering"),
    "工业": ("industrial", "industry", "engineering", "technology"),
    "能源": ("energy", "green", "sustainability", "clean"),
    "汽车": ("automotive", "car", "transport", "technology"),
    # 自然、生态、动物与科普
    "自然": ("nature", "forest", "green", "landscape", "eco"),
    "生态": ("ecology", "nature", "environment", "sustainability", "green"),
    "环境": ("environment", "nature", "eco", "green", "earth"),
    "环保": ("green", "sustainability", "eco", "nature", "environment"),
    "动物": ("animal", "animals", "wildlife", "nature", "zoo"),
    "熊猫": ("panda", "animal", "wildlife", "nature", "bamboo"),
    "野生": ("wildlife", "animal", "nature", "ecology"),
    "宠物": ("pet", "animal", "cute", "playful"),
    "生物": ("biology", "science", "nature", "life", "ecology"),
    "科普": ("science", "education", "nature", "discovery", "kids"),
    "科学": ("science", "research", "stem", "lab", "education"),
    "植物": ("plant", "botanical", "floral", "nature", "green"),
    "森林": ("forest", "nature", "green", "tree", "eco"),
    "竹": ("bamboo", "nature", "green", "botanical"),
    "花": ("floral", "flower", "botanical", "nature"),
    "海洋": ("ocean", "sea", "water", "marine", "blue"),
    "气候": ("climate", "weather", "earth", "environment"),
    "地球": ("earth", "planet", "environment", "nature"),
    "太空": ("space", "astronomy", "galaxy", "science", "universe"),
    "宇宙": ("universe", "space", "galaxy", "astronomy", "science"),
    "天文": ("astronomy", "space", "science", "stars"),
    "地理": ("geography", "earth", "map", "nature"),
    "农业": ("agriculture", "farm", "nature", "organic", "green"),
    "乡村": ("rural", "farm", "nature", "agriculture"),
    # 教育、学术与人文
    "教育": ("education", "school", "academic", "lesson", "course"),
    "教学": ("lesson", "education", "classroom", "school", "teacher"),
    "课件": ("lesson", "education", "classroom", "school"),
    "学术": ("academic", "research", "thesis", "science", "university"),
    "研究": ("research", "academic", "science", "analysis"),
    "答辩": ("thesis", "defense", "academic", "research", "university"),
    "论文": ("thesis", "paper", "academic", "research", "defense"),
    "开题": ("proposal", "thesis", "academic", "research", "defense"),
    "毕业": ("graduation", "thesis", "academic", "school"),
    "历史": ("history", "vintage", "classic", "museum", "culture"),
    "文化": ("culture", "art", "heritage", "classic"),
    "文学": ("literature", "book", "reading", "editorial"),
    "读书": ("book", "reading", "education", "library"),
    "心理": ("psychology", "mental", "wellness", "health"),
    "法律": ("law", "legal", "justice", "corporate"),
    "政务": ("government", "public", "formal", "corporate"),
    "公益": ("charity", "nonprofit", "community", "green"),
    "医疗": ("medical", "healthcare", "health", "clinical"),
    "健康": ("health", "wellness", "medical", "fitness"),
    # 生活、艺术与娱乐
    "艺术": ("art", "creative", "gallery", "aesthetic", "watercolor"),
    "设计": ("design", "creative", "portfolio", "modern", "minimal"),
    "摄影": ("photography", "photo", "portfolio", "visual"),
    "音乐": ("music", "concert", "audio", "creative"),
    "电影": ("cinema", "film", "movie", "media"),
    "美食": ("food", "culinary", "restaurant", "cooking"),
    "餐饮": ("restaurant", "food", "coffee", "menu"),
    "咖啡": ("coffee", "cafe", "warm", "lifestyle"),
    "旅游": ("travel", "tourism", "vacation", "adventure", "nature"),
    "旅行": ("travel", "journey", "adventure", "nature"),
    "建筑": ("architecture", "building", "real estate", "minimal"),
    "房产": ("real estate", "architecture", "property", "business"),
    "体育": ("sports", "fitness", "athletic", "energy"),
    "运动": ("sports", "fitness", "health", "dynamic"),
    "游戏": ("gaming", "game", "playful", "neon", "tech"),
    "节日": ("holiday", "festival", "celebration", "seasonal"),
    "圣诞": ("christmas", "winter", "holiday", "festive"),
    "春节": ("new year", "festival", "red", "celebration"),
    # 风格与色彩
    "极简": ("minimal", "minimalist", "clean", "modern", "simple"),
    "简约": ("simple", "minimal", "clean", "modern"),
    "现代": ("modern", "clean", "minimal", "contemporary"),
    "创意": ("creative", "colorful", "art", "bold", "playful"),
    "可爱": ("cute", "playful", "pastel", "kawaii", "illustrated"),
    "卡通": ("cartoon", "cute", "illustrated", "kids", "playful"),
    "手绘": ("doodle", "illustrated", "watercolor", "sketch", "creative"),
    "水彩": ("watercolor", "art", "floral", "pastel", "aesthetic"),
    "杂志": ("editorial", "magazine", "aesthetic", "portfolio"),
    "复古": ("vintage", "retro", "classic", "aesthetic"),
    "国风": ("traditional", "oriental", "chinese", "elegant", "classic"),
    "中国风": ("国风", "traditional", "oriental", "chinese", "elegant"),
    "新中式": ("国风", "中国风", "traditional", "oriental", "minimal"),
    "水墨": ("ink", "watercolor", "chinese", "国风", "traditional"),
    "深色": ("dark", "black", "navy", "night"),
    "浅色": ("light", "white", "pastel", "clean"),
    "绿色": ("green", "eco", "nature", "sustainability"),
    "蓝色": ("blue", "navy", "corporate", "tech"),
    "红色": ("red", "bold", "swiss"),
    "金色": ("gold", "luxury", "elegant"),
    "粉色": ("pink", "pastel", "cute", "aesthetic"),
    "时间线": ("timeline", "roadmap", "milestone", "history"),
}


def default_template_home() -> str:
    """返回用户级全局模板库根目录（默认 ~/.adaptive-pptx/templates）。"""
    env = os.environ.get("ADAPTIVE_PPTX_TEMPLATE_HOME", "").strip()
    if env:
        return os.path.abspath(os.path.expanduser(env))
    return os.path.abspath(os.path.join(os.path.expanduser("~"), ".adaptive-pptx", "templates"))


_WIN_RESERVED_NAMES = frozenset({
    "con", "prn", "aux", "nul",
    *(f"com{i}" for i in range(1, 10)),
    *(f"lpt{i}" for i in range(1, 10)),
})


def sanitize_id(raw: str, max_len: int = 64) -> str:
    """把任意字符串规范化成安全的目录/模板 ID（规避 Windows 保留设备名）。"""
    text = re.sub(r"[^a-zA-Z0-9._-]+", "-", str(raw or "").strip().lower()).strip("-._")
    if not text:
        text = "tpl"
    stem = text.split(".", 1)[0]
    if stem in _WIN_RESERVED_NAMES:
        text = f"tpl_{text}"
    return text[:max_len]


def safe_url(url: str) -> str:
    """对 URL 路径中的空格与非 ASCII 字符做安全 percent-encoding，保留已编码序列。"""
    raw = str(url or "").strip()
    if not raw:
        return raw
    parts = urllib.parse.urlsplit(raw)
    encoded_path = urllib.parse.quote(parts.path, safe="/:@!$&'()*+,;=-._~%")
    return urllib.parse.urlunsplit((parts.scheme, parts.netloc, encoded_path, parts.query, parts.fragment))


def expand_query_tokens(query: str) -> list[str]:
    """把中英文混合查询拆分成小写词项，并为常见中文词补充英文同义词。"""
    raw = str(query or "").strip()
    if not raw:
        return []
    tokens: list[str] = []
    seen: set[str] = set()

    def _add(tok: str) -> None:
        t = tok.strip().lower()
        if t and t not in seen:
            seen.add(t)
            tokens.append(t)

    for part in re.split(r"[\s,，、;/|+]+", raw):
        if not part:
            continue
        _add(part)
        for zh, en_list in ZH_EN_EXPANSION.items():
            if zh in part:
                # 同时保留命中的中文子词（如“年终工作总结”→“年终”“工作”“总结”），确保中文原生本地库精准命中
                _add(zh)
                for en in en_list:
                    _add(en)
    return tokens


def english_search_phrase(query: str) -> str:
    """为英文模板站构造英文查询短语；纯中文且未命中词表时返回空串（不硬塞 business）。"""
    raw = str(query or "").strip()
    if not raw:
        return ""
    ascii_words = re.findall(r"[A-Za-z0-9][A-Za-z0-9_-]*", raw)
    expanded: list[str] = []
    seen: set[str] = set()
    for w in ascii_words:
        lw = w.lower()
        if len(lw) >= 2 and lw not in seen:
            seen.add(lw)
            expanded.append(lw)
    for zh, en_list in ZH_EN_EXPANSION.items():
        if zh in raw:
            first = next((w for w in en_list if isinstance(w, str) and w.isascii() and w.strip()), None)
            if first and first not in seen:
                seen.add(first)
                expanded.append(first)
    if not expanded:
        return ""
    return " ".join(expanded[:3])


def http_get(
    url: str,
    *,
    timeout: int = 25,
    tries: int = 3,
    max_bytes: int | None = net_utils.DEFAULT_MAX_HTML_BYTES,
) -> tuple[bytes, str]:
    """带 SSRF/重定向校验、gzip、字节上限与退避重试的 HTTP GET；返回 (bytes, final_url)。"""
    data, final_url, _ = net_utils.safe_http_get(
        url,
        headers={"User-Agent": UA},
        timeout=timeout,
        tries=tries,
        max_bytes=max_bytes,
    )
    return data, final_url


_POTX_CT = b"application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
_PPTX_CT = b"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"


def normalize_potx_bytes(blob: bytes) -> bytes:
    """若输入是 .potx 模板包，将其 [Content_Types].xml 主类型无损转为 .pptx（含防 Zip 炸弹校验）。"""
    if not blob.startswith(ZIP_MAGIC):
        return blob
    try:
        with zipfile.ZipFile(io.BytesIO(blob), "r") as zin:
            net_utils.safe_zip_check_total(zin)
            if "[Content_Types].xml" not in zin.namelist():
                return blob
            ct_xml = net_utils.safe_zip_read(zin, "[Content_Types].xml", max_entry_bytes=5 * 1024 * 1024)
            if _POTX_CT not in ct_xml:
                return blob
            buf = io.BytesIO()
            with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zout:
                for info in zin.infolist():
                    data = net_utils.safe_zip_read(zin, info)
                    if info.filename == "[Content_Types].xml":
                        data = data.replace(_POTX_CT, _PPTX_CT)
                    fresh = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                    fresh.compress_type = zipfile.ZIP_DEFLATED
                    zout.writestr(fresh, data)
            return buf.getvalue()
    except net_utils.ZipSecurityError:
        raise
    except Exception:
        return blob


def extract_pptx_from_zip_bytes(blob: bytes) -> tuple[bytes, str]:
    """若字节流为包含 .pptx/.potx 的外层 .zip 压缩包，自动防炸弹校验并解包挑选最佳 16:9 演示文件。"""
    if not blob.startswith(ZIP_MAGIC):
        raise RuntimeError("输入字节流不是有效的 ZIP/PPTX/POTX 容器")
    with zipfile.ZipFile(io.BytesIO(blob), "r") as zf:
        net_utils.safe_zip_check_total(zf)
        names = zf.namelist()
        if "[Content_Types].xml" in names:
            return blob, ""
        candidates: list[zipfile.ZipInfo] = []
        for info in zf.infolist():
            if info.is_dir():
                continue
            fn = info.filename
            low = fn.lower()
            base = os.path.basename(fn)
            if "__macosx" in low or base.startswith("._") or base.startswith("~$"):
                continue
            if low.endswith((".pptx", ".potx")):
                candidates.append(info)
        if not candidates:
            raise RuntimeError("ZIP 压缩包内未找到有效的 .pptx 或 .potx 演示文稿文件")

        def _rank(info: zipfile.ZipInfo) -> tuple[int, int, int]:
            low = info.filename.lower()
            is_pptx = 1 if low.endswith(".pptx") else 0
            ratio_pref = 2 if any(k in low for k in ("16-9", "16_9", "16x9", "wide", "widescreen")) else (
                0 if any(k in low for k in ("4-3", "4_3", "4x3", "standard")) else 1
            )
            return (ratio_pref, is_pptx, info.file_size)

        candidates.sort(key=_rank, reverse=True)
        chosen = candidates[0]
        inner = net_utils.safe_zip_read(zf, chosen)
        if len(inner) < 1024 or not inner.startswith(ZIP_MAGIC):
            raise RuntimeError(f"ZIP 内文件 {chosen.filename!r} 不是有效的 PPTX/POTX")
        return inner, chosen.filename


def prepare_pptx_bytes(blob: bytes) -> tuple[bytes, str]:
    """统一解包（.zip → .pptx/.potx）并将 .potx 无损归一化为 .pptx 字节流。"""
    if len(blob) < 1024 or not blob.startswith(ZIP_MAGIC):
        raise RuntimeError(f"文件不是有效的 PPTX/POTX/ZIP（长度={len(blob)}）")
    inner, extracted_from = extract_pptx_from_zip_bytes(blob)
    normalized = normalize_potx_bytes(inner)
    return normalized, extracted_from


def download_pptx(url: str, dest_path: str, *, timeout: int = 90) -> dict[str, Any]:
    """下载 .pptx/.potx/.zip，自动解包并归一化 .potx 后原子落盘到 dest_path（上限 150 MB）。"""
    blob, final_url = http_get(url, timeout=timeout, tries=3, max_bytes=net_utils.DEFAULT_MAX_BINARY_BYTES)
    if len(blob) < 1024 or not blob.startswith(ZIP_MAGIC):
        raise RuntimeError(f"下载内容不是有效的 PPTX/POTX/ZIP（长度={len(blob)}，来源={final_url}）")
    pptx_bytes, extracted_from = prepare_pptx_bytes(blob)
    os.makedirs(os.path.dirname(os.path.abspath(dest_path)), exist_ok=True)
    safeio.commit_files({os.path.abspath(dest_path): pptx_bytes}, backup_suffix=".pre-fetch")
    return {
        "bytes": len(pptx_bytes),
        "sha256": hashlib.sha256(pptx_bytes).hexdigest(),
        "finalUrl": final_url,
        "extractedFromZip": extracted_from,
    }


def _iter_leaf_shapes_light(shapes):
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    for sh in shapes:
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            try:
                yield from _iter_leaf_shapes_light(sh.shapes)
                continue
            except Exception:
                pass
        yield sh


def _slide_plain_text(slide) -> str:
    """提取幻灯片内全部段落文本（覆盖文本框、编组、表格等），归一化空白用于安全规则检测。"""
    from pptx.oxml.ns import qn

    paras: list[str] = []
    for p_el in slide._element.iter(qn("a:p")):
        ptxt = "".join(t.text or "" for t in p_el.iter(qn("a:t"))).strip()
        if ptxt:
            paras.append(ptxt)
    return re.sub(r"\s+", " ", " ".join(paras)).strip()


def quick_check_editable_pptx(
    source: str | bytes,
    *,
    min_ratio: float = MIN_EDITABLE_SLIDE_RATIO,
    min_slides: int = MIN_TEMPLATE_SLIDES,
) -> dict[str, Any]:
    """轻量检测 PPTX 是否为有效可用的原生可编辑模板，拒收整页位图、1 页模板及未授权复制提示页。"""
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    from pptx.oxml.ns import qn

    prs = Presentation(io.BytesIO(source)) if isinstance(source, (bytes, bytearray)) else Presentation(source)
    W = max(1.0, (prs.slide_width or 0) / PT_EMU)
    H = max(1.0, (prs.slide_height or 0) / PT_EMU)
    slide_area = W * H
    total = len(prs.slides)

    text_slides = 0
    flattened_slides = 0
    unauthorized_slides: list[int] = []
    for slide_idx, slide in enumerate(prs.slides, 1):
        if _UNAUTHORIZED_COPY_RE.search(_slide_plain_text(slide)):
            unauthorized_slides.append(slide_idx)
        editable_tb = 0
        has_full_raster = False
        for sh in _iter_leaf_shapes_light(slide.shapes):
            if sh.has_text_frame:
                txt = (sh.text_frame.text or "").strip()
                is_text_ph = False
                if getattr(sh, "is_placeholder", False):
                    try:
                        ptype = int(sh.placeholder_format.type)
                        is_text_ph = ptype in (1, 2, 3, 4, 7)
                    except Exception:
                        is_text_ph = False
                if (txt and not _PAGE_NUM_RE.match(txt)) or is_text_ph:
                    editable_tb += 1
            elif getattr(sh, "has_table", False):
                editable_tb += 1
            elif sh.shape_type == MSO_SHAPE_TYPE.PICTURE or sh._element.find(".//" + qn("a:blip")) is not None:
                try:
                    w = (sh.width or 0) / PT_EMU
                    h = (sh.height or 0) / PT_EMU
                    if (w * h) / slide_area >= 0.70:
                        has_full_raster = True
                except Exception:
                    pass
        if editable_tb > 0:
            text_slides += 1
        elif has_full_raster:
            flattened_slides += 1

    ratio = round(text_slides / total, 4) if total > 0 else 0.0
    reason = ""
    if total == 0:
        reason = "模板不含任何幻灯片页（0 页）"
    elif unauthorized_slides:
        pages_str = ", ".join(str(n) for n in unauthorized_slides)
        reason = (
            f"模板第 {pages_str} 页包含未授权复制提示"
            "（UNAUTHORIZED COPY / This file was copied without permission）"
        )
    elif total < min_slides:
        reason = f"模板仅含 {total} 页（最低要求 {min_slides} 页，拒收单页模板或异常导出页）"
    elif text_slides == 0:
        reason = f"模板全部 {total} 页均无有效可编辑文本框（其中 {flattened_slides} 页为整页位图）"
    elif flattened_slides == total:
        reason = f"模板全部 {total} 页均为整页位图（无独立可编辑文本框）"
    elif ratio < min_ratio:
        reason = (
            f"原生可编辑文本页占比仅 {ratio:.0%}（{text_slides}/{total}，整页位图 {flattened_slides} 页），"
            f"低于最低门槛 {min_ratio:.0%}"
        )

    return {
        "isEditable": not bool(reason),
        "totalSlides": total,
        "textSlides": text_slides,
        "flattenedSlides": flattened_slides,
        "editableRatio": ratio,
        "minRatio": min_ratio,
        "minSlides": min_slides,
        "unauthorizedNoticeSlides": unauthorized_slides,
        "hasUnauthorizedNotice": bool(unauthorized_slides),
        "reason": reason,
    }


def assert_editable_pptx(
    source: str | bytes,
    *,
    label: str = "",
    min_ratio: float = MIN_EDITABLE_SLIDE_RATIO,
    min_slides: int = MIN_TEMPLATE_SLIDES,
) -> dict[str, Any]:
    """校验失败直接抛出 ``NonEditableTemplateError``，用于 fetch/import/index/build 硬门禁。"""
    rep = quick_check_editable_pptx(source, min_ratio=min_ratio, min_slides=min_slides)
    if not rep["isEditable"]:
        if rep.get("hasUnauthorizedNotice") or rep["totalSlides"] < min_slides:
            prefix = f"拒绝无效或受限模板（{label}）：" if label else "拒绝无效或受限模板："
            raise NonEditableTemplateError(
                f"{prefix}{rep['reason']}。请改选其他完整可用的原生可编辑 PPTX/POTX 模板。"
            )
        prefix = f"拒绝非原生可编辑模板（{label}）：" if label else "拒绝非原生可编辑模板："
        raise NonEditableTemplateError(
            f"{prefix}{rep['reason']}。本技能禁止使用整页位图/死图模板，请改选原生可编辑 PPTX/POTX 模板。"
        )
    return rep


def file_sha256(path: str) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def load_ui_font(size: int):
    """为联系表与卡片徽章加载本机可读字体（Windows 中文优先，自动回退）。"""
    from PIL import ImageFont

    candidates = (
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\msyhbd.ttc",
        r"C:\Windows\Fonts\NotoSansSC-Regular.otf",
        r"C:\Windows\Fonts\segoeui.ttf",
        r"C:\Windows\Fonts\arial.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    )
    for path in candidates:
        if os.path.isfile(path):
            try:
                return ImageFont.truetype(path, size)
            except Exception:
                continue
    return ImageFont.load_default()


def extract_pptx_thumbnail(pptx_path: str) -> bytes | None:
    """零成本读取 .pptx 内置缩略图（docProps/thumbnail.jpeg），并过滤空白纯色占位缩略图。"""
    from PIL import Image

    if not pptx_path or not os.path.isfile(pptx_path):
        return None
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            for name in ("docProps/thumbnail.jpeg", "docProps/thumbnail.jpg", "docProps/thumbnail.png"):
                if name in zf.namelist():
                    blob = zf.read(name)
                    if len(blob) > 512:
                        with Image.open(io.BytesIO(blob)) as im:
                            small = im.convert("RGB").resize((16, 16))
                            pixels = small.get_flattened_data() if hasattr(small, "get_flattened_data") else small.getdata()
                            if len(set(pixels)) <= 4:
                                return None  # 过滤纯白/纯黑无效缩略图
                        return blob
    except Exception:
        return None
    return None


@dataclasses.dataclass
class TemplateCandidate:
    """跨 Provider 统一的候选模板元数据。"""

    template_id: str
    provider: str
    slug: str
    title: str
    description: str = ""
    category: str = ""
    tags: list[str] = dataclasses.field(default_factory=list)
    colors: list[str] = dataclasses.field(default_factory=list)
    slide_count: int | None = None
    source_url: str = ""
    pptx_url: str = ""
    local_path: str = ""
    cover_url: str = ""
    cover_path: str = ""
    preview_urls: list[str] = dataclasses.field(default_factory=list)
    license: str = ""
    attribution: str = ""
    score: float = 0.0

    def to_dict(self) -> dict[str, Any]:
        return dataclasses.asdict(self)

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "TemplateCandidate":
        fields = {f.name for f in dataclasses.fields(cls)}
        cleaned = {k: v for k, v in (data or {}).items() if k in fields}
        return cls(**cleaned)


class TemplateProvider:
    """可插拔模板源基类。"""

    name: str = ""
    display_name: str = ""

    def search(
        self,
        query: str,
        *,
        limit: int = 8,
        cache_dir: str,
        refresh: bool = False,
        **kwargs: Any,
    ) -> list[TemplateCandidate]:
        raise NotImplementedError

    def fetch(
        self,
        candidate: TemplateCandidate,
        dest_pptx: str,
        *,
        cache_dir: str,
    ) -> dict[str, Any]:
        """将候选模板落盘到 dest_pptx，返回下载/复制摘要字典。"""
        if candidate.pptx_url:
            return download_pptx(candidate.pptx_url, dest_pptx)
        raise RuntimeError(f"Provider {self.name!r} 未提供下载链接：{candidate.template_id}")


PROVIDER_REGISTRY: dict[str, type[TemplateProvider]] = {}


def register_provider(cls: type[TemplateProvider]) -> type[TemplateProvider]:
    if not cls.name:
        raise ValueError("TemplateProvider 子类必须定义 name")
    PROVIDER_REGISTRY[cls.name] = cls
    return cls
