#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""brief_lint.py —— 简报内容与逻辑质量门禁（Action Title / 反黑话排比 / 反均质 / 数据溯源）。

用法：
  python scripts/brief_lint.py --brief out/brief.json
  python scripts/brief_lint.py --brief out/brief.json --facts out/source/data_facts.json --json out/build/brief_lint.json
  python scripts/brief_lint.py --brief out/brief.json --strict --allow-terms "闭环控制,赋能中心"

规则分级：
  FAIL（阻断级，默认退出码 1）：
    - PLACEHOLDER_TEXT   残留 init 骨架占位文案或假数字
    - TOPIC_TITLE_ONLY   正文页标题为纯标签/空疑问/纯数量包装，缺少 So What 结论
    - BUZZWORD_HIT       命中高频 AI 黑话词表（支持 --allow-terms 或源文档原文自动放行）
    - CLICHE_CONTRAST    命中「不是 X，而是 Y」「不仅是 X，更是 Y」等 AI 套路句式
    - UNVERIFIED_NUMBER  存在 data_facts.json 且非 illustrative 口径时，量化数字未命中源台账

  WARN（提示级，--strict 时升级阻断）：
    - HOMOGENEOUS_LENGTH 同页 >=3 条目全为等长「短标题 + 齐平解释」，缺乏主次详略
    - PARALLEL_HEADS     同页 >=3 条短标题字数完全相同（典型四字/五字机械排比）
    - UNSOURCED_DATA_SLIDE 无 data_facts.json 且非 illustrative 口径时，数值页缺少来源脚注
"""
from __future__ import annotations

import argparse
import json
import math
import os
import re
import sys
from collections import Counter
from typing import Any

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        _stream.reconfigure(encoding="utf-8", errors="replace")

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

import safeio  # noqa: E402

# ---------------------------------------------------------------- 规则词表与正则

ACTION_TITLE_EXEMPT_ARCHETYPES = frozenset({
    "cover", "section", "agenda", "closing", "quote",
})

HOMOGENEOUS_EXEMPT_ARCHETYPES = frozenset({
    "cover", "section", "agenda", "closing", "quote", "timeline", "kpis",
})

# 高频 AI / 职场空洞黑话词表（按长度降序匹配，避免子串重复报）
DEFAULT_BUZZWORDS: tuple[str, ...] = (
    "高质量发展新格局",
    "深度融合新生态",
    "全链路赋能",
    "全方位提升",
    "对齐颗粒度",
    "沉淀方法论",
    "生态化反",
    "协同增效",
    "底层逻辑",
    "多维赋能",
    "深度赋能",
    "全面赋能",
    "价值闭环",
    "顶层设计",
    "生态协同",
    "双向奔赴",
    "组合拳",
    "颗粒度",
    "赋能",
    "抓手",
    "闭环",
    "拉通",
)

# AI 高频反转套路句式
_CLICHE_PATTERNS: tuple[tuple[str, re.Pattern[str]], ...] = (
    ("不是…而是…", re.compile(r"不是[^，,。；;！？!?\n]{1,28}[，,]?\s*而是")),
    ("并非…而是…", re.compile(r"并非[^，,。；;！？!?\n]{1,28}[，,]?\s*而是")),
    ("不仅是…更是…", re.compile(r"不仅是[^，,。；;！？!?\n]{1,28}[，,]?\s*更是")),
    ("与其说是…不如说是…", re.compile(r"与其说是[^，,。；;！？!?\n]{1,28}[，,]?\s*不如说是")),
    ("It's not X, it's Y", re.compile(r"\bit(?:'s|\s+is)\s+not\b[^.!?\n]{1,45}\b(?:it(?:'s|\s+is)|but)\b", re.I)),
    ("not just X, but Y", re.compile(r"\bnot\s+(?:just|merely|only)\b[^.!?\n]{1,45}\bbut\b", re.I)),
)

# 骨架占位符残留检测
_PLACEHOLDER_PATTERNS: tuple[re.Pattern[str], ...] = (
    re.compile(r"\[待填[^\]]*\]"),
    re.compile(r"\[待改写[^\]]*\]"),
    re.compile(r"\[TODO[^\]]*\]", re.I),
    re.compile(r"\b(?:TBD|Lorem\s+ipsum)\b", re.I),
    re.compile(r"(?:^|[^\d.])00\.0(?:[^\d]|$)"),
    re.compile(r"一句话说明它意味着什么"),
    re.compile(r"把这句话换成你的判断"),
    re.compile(r"把占位数字换成"),
    re.compile(r"把示例行列替换为"),
    re.compile(r"简明结论放在这里"),
    re.compile(r"一句完整的话，不要只写名词"),
    re.compile(r"把这一页的结论写成一句话"),
    re.compile(r"汇报人：＿+|日期：＿+"),
)
_GENERIC_SLOT_HEAD_RE = re.compile(
    r"^(?:指标|动作|要点|维度|步骤|第[一二三四五])(?:[一二三四五1-5]|步)$"
)

# 空疑问式标题 / 纯数量元话语标题
_META_QUESTION_TITLE_RE = re.compile(
    r"(?:怎么选|怎么走|怎么做|如何选|如何走|如何落地|如何破局|如何推进|怎么办|是什么|有哪些|要说明什么)[？?]?$"
)
_COUNT_META_TITLE_RE = re.compile(
    r"^(?:需要提前对冲的|接下来|核心|关键|主要|我们的|以下|聚焦)?"
    r"[一二三四五六七八九十两\d]+(?:个|条|项|大|步|维|种)?"
    r"(?:数字|指标|动作|措施|风险|路径|方案|步骤|要点|维度|结论|原则|策略|季度|阶段|问题|亮点)"
    r"(?:[，,、：:]?(?:先看结论|按优先级推进|概览|一览|盘点|拆解|对比|汇总|怎么选|怎么走|梳理))?$"
)

# 中文标签式名词后缀（缺少谓词/因果/量化结论时判 Topic Title）
_TOPIC_SUFFIX_RE = re.compile(
    r"(?:分析|概览|概况|现状|诊断|扫描|指标|数据|矩阵|策略|方案|对比|比较|路径|机制|"
    r"保障|分工|规划|路线图|里程碑|计划|总结|复盘|回顾|展望|介绍|背景|架构|全景|体系|"
    r"模式|框架|蓝图|模型|清单|要点|问题|挑战|风险|机遇|趋势|洞察|拆解|展示|对照表|"
    r"结构|布局|闭环|流程|卡片|方法论|定位|取舍|治理)$"
)

# 结论句 / 谓词 / 因果 / 比较 / 动作判断信号（避免单字「占/达/比」误放行「市场占比分析」「品牌触达策略」）
_ACTION_SIGNAL_RE = re.compile(
    r"(?:"
    r"主导|贡献|驱动|拖累|拉低|拉升|抬升|突破|超过|高于|低于|优于|劣于|快于|慢于|"
    r"下降|下滑|回落|回升|增长|提升|压缩|收窄|扩大|释放|锁死|锁定|聚焦|转向|"
    r"清退|退出|停止|优先|必须|应先|需先|需要先|决定|源于|来自|导致|带来|避免|"
    r"消除|实现|节省|缩短|提速|降本|砍掉|替代|取代|改用|支持|兼顾|证明|推动|"
    r"成为|达到|达\s*\d|占比(?:升至|降至|达|超|突破|提高|扩大|缩小|高达|过半|超过)|"
    r"占(?:比)?[一二三四五六七八九十\d]|降至|升至|增至|压回|压降|守住|对冲|直改|编译|回退|规避|"
    r"比[^，,。；;]{1,10}(?:高|低|快|慢|多|少|优|强|弱|贵|省)|"
    r"而非|先.{1,10}再|用.{1,16}(?:把|锁|压|降|替|保)|通过.{1,16}(?:实现|解决|降|提|避)|"
    r"将.{1,14}(?:降至|升至|压回|切向|集中)|把.{1,14}(?:压回|切向|集中|锁|转)|让.{1,14}|使.{1,14}|"
    r"\d+(?:\.\d+)?\s*(?:%|‰|倍|x|×|pp|pct|亿|万|天|年|个月|小时|元|美元)|"
    r"[一二三四五六七八九十]+成"
    r")",
    re.I,
)

# 英文标签式短标题检测
_EN_TOPIC_WORDS = frozenset({
    "analysis", "overview", "summary", "metrics", "kpis", "indicators",
    "roadmap", "timeline", "plan", "strategy", "strategies", "governance",
    "comparison", "matrix", "architecture", "framework", "workflow", "process",
    "steps", "actions", "risks", "challenges", "opportunities", "conclusion",
    "takeaways", "background", "introduction", "agenda", "status", "diagnosis",
    "breakdown", "highlights", "next", "implementation", "execution", "review",
})
_EN_ACTION_VERBS_RE = re.compile(
    r"\b(?:drives?|drove|cuts?|cut|reduces?|reduced|increases?|increased|lifts?|lifted|"
    r"boosts?|boosted|saves?|saved|beats?|outperforms?|requires?|needs?|delivers?|"
    r"unlocks?|eliminates?|replaces?|prevents?|causes?|caused|accounts?|contributes?|"
    r"exceeds?|drops?|dropped|falls?|fell|rises?|rose|grows?|grew|shifts?|focuses?|"
    r"prioritizes?|achieves?|enables?|supports?|must|should|will|is|are|was|were)\b",
    re.I,
)

# 带量纲量化指标正则（与 ingest_source.py 保持一致）
_METRIC_RE = re.compile(
    r"(?<![A-Za-z0-9_.])"
    r"([+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?|[+-]?\d+(?:\.\d+)?)"
    r"\s*"
    r"(%|‰|pct|个百分点|百分点|pp|bps|倍|x|×|亿元|万元|千元|亿美元|万美元|元|美元|USD|RMB|CNY|"
    r"万人|亿人|人|家|台|座|个月|天|小时|分钟|秒|ms|"
    r"GB|TB|PB|MB|KB|Mbps|Gbps|QPS|TPS|GW|MW|kW|kWh|吨|万吨|亿吨|公里|km|㎡|万㎡)"
    r"(?![A-Za-z0-9_])",
    re.IGNORECASE,
)

_RAW_NUM_RE = re.compile(r"(?<![A-Za-z0-9_.])([+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?|[+-]?\d+(?:\.\d+)?)(?![A-Za-z0-9_.])")
_PURE_NUM_CELL_RE = re.compile(
    r"^\s*[¥$€£+-]?\s*(\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?)\s*(?:%|‰|pct|pp|bps|倍|x|×|亿元|万元|元|亿美元|万美元|美元|天|个月|年|次|人|家)?\s*$",
    re.I,
)
_SOURCE_HINT_RE = re.compile(
    r"(?:来源|出处|统计口径|口径[：:]|财报|年报|季报|研报|台账|测算|假设|演示|示例|虚构|模拟|估算|illustrative|source\s*:|data\s+source)",
    re.I,
)
_ILLUSTRATIVE_DISCLOSURE_RE = re.compile(
    r"(?:演示|示例|虚构|模拟|假设|测算|估算|illustrative|mock|sample)",
    re.I,
)
_PAREN_NOTE_RE = re.compile(r"[（(][^）)]{1,32}[）)]")


# ---------------------------------------------------------------- 辅助函数

def _parse_float(raw: Any) -> float | None:
    if isinstance(raw, bool) or raw is None:
        return None
    if isinstance(raw, (int, float)):
        v = float(raw)
        return v if math.isfinite(v) else None
    s = str(raw).strip().replace(",", "").replace(" ", "")
    m = re.match(r"^([+-]?\d+(?:\.\d+)?)", s)
    if not m:
        return None
    try:
        v = float(m.group(1))
        return v if math.isfinite(v) else None
    except ValueError:
        return None


def _item_head_body(item: Any) -> tuple[str, str]:
    if isinstance(item, str):
        s = item.strip()
        for sep in ("：", ": "):
            if sep in s:
                h, b = s.split(sep, 1)
                if 1 <= len(h.strip()) <= 24 and b.strip():
                    return h.strip(), b.strip()
        return "", s
    if not isinstance(item, dict):
        return "", ("" if item is None else str(item).strip())
    head = ""
    for k in ("h", "head", "heading", "title", "label", "name"):
        if item.get(k):
            head = str(item[k]).strip()
            break
    body = ""
    for k in ("t", "body", "text", "sub", "desc", "detail", "summary", "content"):
        if item.get(k):
            v = str(item[k]).strip()
            if v != head:
                body = v
                break
    return head, body


def _iter_page_text_fields(page: dict[str, Any]) -> list[tuple[str, str]]:
    """提取一页全部可读文本字段 (field_name, text)。"""
    out: list[tuple[str, str]] = []
    for k in ("kicker", "title", "subtitle", "lead", "body", "body_heading",
              "takeaway", "callout", "quote", "attribution", "author",
              "label", "text", "note", "caption", "advice", "footnote", "x_label", "y_label"):
        val = page.get(k)
        if isinstance(val, str) and val.strip():
            out.append((k, val.strip()))
    for k in ("meta", "lines", "heads", "headers", "columns"):
        arr = page.get(k)
        if isinstance(arr, list):
            for idx, v in enumerate(arr):
                if isinstance(v, str) and v.strip():
                    out.append((f"{k}[{idx}]", v.strip()))
    for k in ("items", "kpis", "steps", "blocks", "quadrants"):
        arr = page.get(k)
        if isinstance(arr, list):
            for idx, it in enumerate(arr):
                if isinstance(it, str) and it.strip():
                    out.append((f"{k}[{idx}]", it.strip()))
                elif isinstance(it, dict):
                    for sk in ("h", "head", "heading", "title", "label", "phase",
                               "t", "body", "text", "sub", "note", "value"):
                        sv = it.get(sk)
                        if sv is not None and str(sv).strip():
                            out.append((f"{k}[{idx}].{sk}", str(sv).strip()))
    rows = page.get("rows")
    if isinstance(rows, list):
        for r_idx, row in enumerate(rows):
            if isinstance(row, dict):
                for rk in ("label", "a", "b"):
                    rv = row.get(rk)
                    if rv is not None and str(rv).strip():
                        out.append((f"rows[{r_idx}].{rk}", str(rv).strip()))
            elif isinstance(row, list):
                for c_idx, cell in enumerate(row):
                    if cell is not None and str(cell).strip():
                        out.append((f"rows[{r_idx}][{c_idx}]", str(cell).strip()))
    return out


def _is_topic_title_only(title: str) -> tuple[bool, str]:
    """判断正文页标题是否属于无结论的标签式标题 / 空疑问 / 纯数量元标题。"""
    raw = " ".join(str(title or "").replace("\n", " ").split()).strip()
    if not raw:
        return False, ""
    # 剥离尾随括号技术注记（如 "（PowerPoint 原生可编辑表格）"）再看核心标题
    core = _PAREN_NOTE_RE.sub("", raw).strip(" ：:·-—")
    if not core:
        core = raw

    # 1) 空疑问式标签（如 "两条修复路径怎么选"、"接下来四个季度怎么走"）
    if _META_QUESTION_TITLE_RE.search(core) and not re.search(r"[，,：:；;]", core):
        return True, "疑问式空标题未给出结论（请直接写出选择结果或判断）"

    # 2) 纯数量/元话语标题（如 "四个数字先看结论"、"三条动作，按优先级推进"）
    if _COUNT_META_TITLE_RE.match(core):
        return True, "纯数量/元话语标题未说明实质结论（So What）"

    # 3) 英文短标题检测
    has_cjk = bool(re.search(r"[\u4e00-\u9fff]", core))
    if not has_cjk:
        words = re.findall(r"[A-Za-z0-9%$]+", core)
        has_num = any(re.search(r"\d", w) for w in words)
        if 1 <= len(words) <= 6 and not has_num and not _EN_ACTION_VERBS_RE.search(core):
            low_words = [w.lower() for w in words]
            if low_words[-1] in _EN_TOPIC_WORDS or sum(1 for w in low_words if w in _EN_TOPIC_WORDS) >= 2:
                return True, "英文短名词标签标题缺少结论动词或量化判断"
        return False, ""

    # 4) 中文纯标签名词短语检测
    cjk_len = len(re.findall(r"[\u4e00-\u9fff]", core))
    has_signal = bool(_ACTION_SIGNAL_RE.search(core))
    if not has_signal:
        if _TOPIC_SUFFIX_RE.search(core) and cjk_len <= 18:
            return True, "标签式名词标题缺少结论/因果/量化判断（So What）"
        if cjk_len <= 7 and not re.search(r"[，,。；;！？!?：:]", core):
            return True, "标题过短且无谓词/判断，疑似标签式标题"
    return False, ""


def _build_facts_pool(facts_path: str) -> tuple[set[float], set[str], str]:
    """从 data_facts.json 提取可溯源数值集合与事实 ID 集合；同时读取同级 source_bundle.md 用于术语豁免。"""
    with open(facts_path, "r", encoding="utf-8-sig") as fh:
        data = json.load(fh)
    nums: set[float] = set()
    fact_ids: set[str] = set()

    def _add_val(v: float | None) -> None:
        if v is None:
            return
        nums.add(abs(v))
        nums.add(v)

    def _scan_metrics_in_str(s: str) -> None:
        for m in _METRIC_RE.finditer(str(s or "")):
            _add_val(_parse_float(m.group(1)))

    for m in (data.get("metrics") or []):
        if isinstance(m, dict):
            if m.get("id"):
                fact_ids.add(str(m["id"]).strip())
            _add_val(_parse_float(m.get("value")))
            _scan_metrics_in_str(str(m.get("raw") or ""))
            _scan_metrics_in_str(str(m.get("context") or ""))
    for tbl in (data.get("tables") or []):
        if isinstance(tbl, dict):
            if tbl.get("id"):
                fact_ids.add(str(tbl["id"]).strip())
            for row in (tbl.get("rows") or []):
                if isinstance(row, list):
                    for cell in row:
                        cs = str(cell or "").strip()
                        if not cs:
                            continue
                        pm = _PURE_NUM_CELL_RE.match(cs)
                        if pm:
                            _add_val(_parse_float(pm.group(1)))
                        else:
                            _scan_metrics_in_str(cs)

    source_text = ""
    bundle_path = os.path.join(os.path.dirname(os.path.abspath(facts_path)), "source_bundle.md")
    if os.path.isfile(bundle_path):
        try:
            with open(bundle_path, "r", encoding="utf-8-sig", errors="replace") as bfh:
                source_text = bfh.read()
        except OSError:
            source_text = ""
    return nums, fact_ids, source_text


def _number_in_facts(val: float, facts_nums: set[float]) -> bool:
    """检查数字是否命中源台账（严防 0/小数缩放误放行，支持合理四舍五入与精确万/亿/百分比换算）。"""
    av = abs(val)
    if not facts_nums:
        return False
    if av == 0.0:
        return 0.0 in facts_nums
    scaled_candidates = (av * 100.0, av / 100.0, av * 10000.0, av / 10000.0)
    for fv in facts_nums:
        af = abs(fv)
        if af == 0.0:
            continue
        # 1) 直接比对：精确/1.5% 容差，或整数/一位小数合理四舍五入
        if abs(af - av) / max(af, av) <= 0.015:
            return True
        if af >= 10.0 and abs(round(af) - av) <= 1e-6:
            return True
        if af >= 1.0 and abs(round(af, 1) - av) <= 1e-6 and (abs(af - av) / af) <= 0.05:
            return True
        # 2) 量纲换算比对（比例↔百分数、万↔亿）：仅允许 1.5% 严格相对容差，禁用 round(cand, 1)
        for cand in scaled_candidates:
            if abs(af - cand) / max(af, cand) <= 0.015:
                return True
    return False


def _is_trivial_year_or_ordinal(val: float, unit: str = "") -> bool:
    """过滤显而易见的年份（1990–2035）与极小序号。"""
    u = unit.strip().lower()
    if u in ("年", "") and float(int(val)) == val and 1990 <= int(val) <= 2035:
        return True
    return False


def _discover_facts_path(brief_path: str | None, brief_dir: str | None) -> str | None:
    base = brief_dir or (os.path.dirname(os.path.abspath(brief_path)) if brief_path else None)
    if not base:
        return None
    cand = os.path.join(base, "source", "data_facts.json")
    return cand if os.path.isfile(cand) else None


# ---------------------------------------------------------------- 主校验函数

def lint_brief(
    brief_or_path: str | dict[str, Any],
    *,
    facts_path: str | None = None,
    allow_terms: list[str] | set[str] | tuple[str, ...] | None = None,
    strict: bool = False,
    brief_dir: str | None = None,
) -> dict[str, Any]:
    """对简报执行内容与逻辑门禁检查，返回机读报告字典。"""
    brief_path: str | None = None
    if isinstance(brief_or_path, str):
        brief_path = os.path.abspath(brief_or_path)
        with open(brief_path, "r", encoding="utf-8-sig") as fh:
            brief = json.load(fh)
    elif isinstance(brief_or_path, dict):
        brief = brief_or_path
    else:
        raise ValueError(f"brief 应为路径或 JSON 对象，得到 {type(brief_or_path).__name__}")

    if not isinstance(brief, dict):
        raise ValueError("brief.json 顶层必须是 JSON 对象")

    resolved_facts = os.path.abspath(facts_path) if facts_path else _discover_facts_path(brief_path, brief_dir)
    facts_nums: set[float] = set()
    fact_ids: set[str] = set()
    source_text = ""
    if resolved_facts and os.path.isfile(resolved_facts):
        facts_nums, fact_ids, source_text = _build_facts_pool(resolved_facts)
    else:
        resolved_facts = None

    allowed_set = {str(t).strip() for t in (allow_terms or ()) if str(t).strip()}
    # 顶层 brief 也可声明 allow_terms 放行源行业专有名词
    if isinstance(brief.get("allow_terms"), list):
        allowed_set.update(str(t).strip() for t in brief["allow_terms"] if str(t).strip())

    top_data_mode = str(brief.get("data_mode") or "").strip().lower()
    if brief.get("mock_data") is True:
        top_data_mode = "illustrative"
    if not top_data_mode:
        top_data_mode = "sourced"

    charts = brief.get("charts") if isinstance(brief.get("charts"), dict) else {}
    pages = brief.get("pages") if isinstance(brief.get("pages"), list) else []
    cover_disclosure_blob = ""
    if pages and isinstance(pages[0], dict):
        cover_disclosure_blob = " ".join(
            str(pages[0].get(k) or "") for k in ("footnote", "subtitle")
        ) + " " + " ".join(str(x) for x in (pages[0].get("meta") or []) if x)
    deck_illustrative_disclosed = bool(_ILLUSTRATIVE_DISCLOSURE_RE.search(cover_disclosure_blob))

    issues: list[dict[str, Any]] = []

    def _add(severity: str, code: str, page_no: int | None, arch: str, field: str, message: str, excerpt: str = "") -> None:
        issues.append({
            "severity": severity,
            "code": code,
            "page": page_no,
            "archetype": arch,
            "field": field,
            "message": message,
            "excerpt": str(excerpt or "")[:100],
        })

    # 检查 meta 中的占位符与黑话
    if isinstance(brief.get("meta"), dict):
        for mk, mv in brief["meta"].items():
            if not isinstance(mv, str) or not mv.strip():
                continue
            for pat in _PLACEHOLDER_PATTERNS:
                if pat.search(mv):
                    _add("FAIL", "PLACEHOLDER_TEXT", None, "meta", f"meta.{mk}",
                         "元数据中残留占位文案，请替换为真实信息", mv)
                    break

    for p_idx, page in enumerate(pages, 1):
        if not isinstance(page, dict):
            continue
        arch = str(page.get("archetype") or "bullets").strip().lower()
        page_mode = str(page.get("data_mode") or "").strip().lower()
        if page.get("mock_data") is True:
            page_mode = "illustrative"
        eff_mode = page_mode or top_data_mode

        text_fields = _iter_page_text_fields(page)

        # 1) 占位符检测
        for fname, txt in text_fields:
            hit_ph = False
            for pat in _PLACEHOLDER_PATTERNS:
                if pat.search(txt):
                    _add("FAIL", "PLACEHOLDER_TEXT", p_idx, arch, fname,
                         "残留骨架占位符或示例提示语，请替换为真实内容", txt)
                    hit_ph = True
                    break
            if not hit_ph and (fname.endswith((".h", ".head", ".title", ".label")) or ".h" in fname):
                if _GENERIC_SLOT_HEAD_RE.match(txt.strip()):
                    _add("FAIL", "PLACEHOLDER_TEXT", p_idx, arch, fname,
                         "残留泛化占位小标题（如「指标一」「动作一」），请改写为具体内容", txt)

        # 2) Action Title 检测（豁免封面/章节/目录/尾页/金句）
        if arch not in ACTION_TITLE_EXEMPT_ARCHETYPES:
            title_txt = str(page.get("title") or "").strip()
            chrome = str(page.get("chrome") or "furniture").strip().lower()
            if not title_txt and not (arch == "svg" and chrome == "none"):
                _add("WARN", "EMPTY_TITLE", p_idx, arch, "title",
                     "正文页缺少标题，建议补充一句结论式标题（Action Title）", "")
            elif title_txt:
                is_topic, why = _is_topic_title_only(title_txt)
                if is_topic:
                    _add("FAIL", "TOPIC_TITLE_ONLY", p_idx, arch, "title", why, title_txt)

        # 3) 黑话与 AI 套路对比句式检测
        for fname, txt in text_fields:
            if fname in ("kicker", "footnote"):
                continue
            matched_spans: list[tuple[int, int]] = []
            for bw in DEFAULT_BUZZWORDS:
                if bw in allowed_set or (source_text and bw in source_text):
                    continue
                pos = txt.find(bw)
                if pos == -1:
                    continue
                # 避免长黑话命中后再报其内部短子串（如 "价值闭环" 已报就不再报 "闭环"）
                if any(s <= pos and pos + len(bw) <= e for s, e in matched_spans):
                    continue
                # 允许通过 allow_terms 放行含该词的复合词（如 allow_terms=["闭环控制"]）
                if any(bw in term and term in txt for term in allowed_set):
                    continue
                if source_text and any(
                    bw in m.group(0) and m.group(0) in source_text
                    for m in re.finditer(rf"[\u4e00-\u9fff]{{0,2}}{re.escape(bw)}[\u4e00-\u9fff]{{0,2}}", txt)
                ):
                    continue
                matched_spans.append((pos, pos + len(bw)))
                _add("FAIL", "BUZZWORD_HIT", p_idx, arch, fname,
                     f"命中高频 AI 黑话「{bw}」，请改用具体动作、对象或量化结果表述", txt)

            for label, pat in _CLICHE_PATTERNS:
                m_cl = pat.search(txt)
                if m_cl:
                    _add("FAIL", "CLICHE_CONTRAST", p_idx, arch, fname,
                         f"命中 AI 套路对比句式（{label}），请直接陈述判断与依据", m_cl.group(0))
                    break

        # 4) 均质化填充 & 机械排比检测（WARN）
        if arch not in HOMOGENEOUS_EXEMPT_ARCHETYPES:
            seq_key = next((k for k in ("items", "steps", "quadrants", "blocks")
                            if isinstance(page.get(k), list) and len(page.get(k)) >= 3), None)
            if seq_key:
                arr = page[seq_key]
                pairs = [_item_head_body(it) for it in arr]
                has_emphasis = any(isinstance(it, dict) and bool(it.get("emphasis")) for it in arr)
                bodies = [b for h, b in pairs if h and len(b) >= 15]
                if len(bodies) >= 3 and len(bodies) == len(arr) and not has_emphasis:
                    lens = [len(b) for b in bodies]
                    mean_l = sum(lens) / float(len(lens))
                    var_l = sum((x - mean_l) ** 2 for x in lens) / float(len(lens))
                    cv = math.sqrt(var_l) / mean_l if mean_l > 0 else 1.0
                    if mean_l >= 18.0 and cv < 0.12:
                        _add("WARN", "HOMOGENEOUS_LENGTH", p_idx, arch, seq_key,
                             f"同页 {len(arr)} 条全为齐平「短标题 + 等长解释」（字数 {lens}，CV={cv:.2f}），"
                             "建议拉开主次详略或给核心条加 emphasis: true",
                             " / ".join(h for h, _ in pairs[:4]))

                cjk_heads = [h for h, _ in pairs if h and re.fullmatch(r"[\u4e00-\u9fff]{3,6}", h)]
                if len(cjk_heads) >= 3 and len(cjk_heads) == len(arr) and len({len(h) for h in cjk_heads}) == 1:
                    _add("WARN", "PARALLEL_HEADS", p_idx, arch, seq_key,
                         f"同页 {len(cjk_heads)} 条小标题均为工整 {len(cjk_heads[0])} 字排比，建议按自然语义打破机械对偶",
                         " / ".join(cjk_heads))

        # 5) 数据溯源、fact_refs 与防幻觉检测
        has_data_visual = (
            arch in ("kpis", "bignumber")
            or bool(page.get("chart"))
            or any(isinstance(it, dict) and bool(it.get("chart")) for it in (page.get("items") or []))
        )
        # 5.0) 校验显式声明的 fact_refs ID 是否真实存在
        raw_refs = page.get("fact_refs")
        if resolved_facts is not None and isinstance(raw_refs, list) and raw_refs:
            bad_refs = [str(r).strip() for r in raw_refs if str(r).strip() and str(r).strip() not in fact_ids]
            if bad_refs:
                _add("FAIL", "INVALID_FACT_REF", p_idx, arch, "fact_refs",
                     f"fact_refs 引用了 data_facts.json 中不存在的编号：{', '.join(bad_refs[:6])}",
                     ", ".join(bad_refs[:6]))

        if eff_mode == "illustrative":
            if has_data_visual:
                page_disc = " ".join(str(page.get(k) or "") for k in ("footnote", "note", "caption"))
                if not _ILLUSTRATIVE_DISCLOSURE_RE.search(page_disc) and not deck_illustrative_disclosed:
                    _add("WARN", "ILLUSTRATIVE_UNDISCLOSED", p_idx, arch, "footnote",
                         "已声明 data_mode=illustrative，但封面与本页脚注均未向读者披露“演示/假设/测算”口径",
                         str(page.get("title") or ""))
        else:
            if resolved_facts is not None:
                # 5a) 存在 data_facts.json：核对关键数字是否命中台账
                if arch == "kpis":
                    for i, it in enumerate(page.get("items") or page.get("kpis") or []):
                        if isinstance(it, dict):
                            v = _parse_float(it.get("value"))
                            if v is not None and not _is_trivial_year_or_ordinal(v, str(it.get("unit") or "")):
                                if not _number_in_facts(v, facts_nums):
                                    _add("FAIL", "UNVERIFIED_NUMBER", p_idx, arch, f"items[{i}].value",
                                         f"KPI 数值 {it.get('value')}{it.get('unit') or ''} 未在 data_facts.json 中找到溯源",
                                         f"{it.get('label', '')}: {it.get('value')}{it.get('unit') or ''}")
                if arch == "bignumber":
                    raw_v = page.get("value", page.get("number"))
                    v = _parse_float(raw_v)
                    if v is not None and not _is_trivial_year_or_ordinal(v, str(page.get("unit") or "")):
                        if not _number_in_facts(v, facts_nums):
                            _add("FAIL", "UNVERIFIED_NUMBER", p_idx, arch, "value",
                                 f"大数字 {raw_v}{page.get('unit') or ''} 未在 data_facts.json 中找到溯源",
                                 f"{page.get('label', '')}: {raw_v}{page.get('unit') or ''}")
                # 图表数据核验
                chart_keys: list[str] = []
                if isinstance(page.get("chart"), str):
                    chart_keys.append(page["chart"])
                for it in (page.get("items") or []):
                    if isinstance(it, dict) and isinstance(it.get("chart"), str):
                        chart_keys.append(it["chart"])
                for ck in chart_keys:
                    cspec = charts.get(ck)
                    if not isinstance(cspec, dict):
                        continue
                    c_unit = str(cspec.get("unit") or "")
                    for s_idx, ser in enumerate(cspec.get("series") or []):
                        if not isinstance(ser, dict):
                            continue
                        missing_vals: list[str] = []
                        for val_item in (ser.get("values") or []):
                            v = _parse_float(val_item)
                            if v is None or _is_trivial_year_or_ordinal(v, c_unit):
                                continue
                            if not _number_in_facts(v, facts_nums):
                                missing_vals.append(str(val_item))
                        if missing_vals:
                            _add("FAIL", "UNVERIFIED_NUMBER", p_idx, arch, f"charts.{ck}.series[{s_idx}]",
                                 f"图表 {ck!r} 系列 {ser.get('name', s_idx)!r} 含未溯源数值：{', '.join(missing_vals[:5])}",
                                 f"{ck}: {missing_vals[:5]}")
                # 表格单元格数值核验
                if arch == "table":
                    unverified_cells: list[str] = []
                    for row in (page.get("rows") or []):
                        cells = row if isinstance(row, list) else (list(row.values()) if isinstance(row, dict) else [])
                        for cell in cells:
                            cs = str(cell or "").strip()
                            for m in _METRIC_RE.finditer(cs):
                                v = _parse_float(m.group(1))
                                if v is not None and not _is_trivial_year_or_ordinal(v, m.group(2)):
                                    if not _number_in_facts(v, facts_nums):
                                        unverified_cells.append(m.group(0))
                    if unverified_cells:
                        _add("FAIL", "UNVERIFIED_NUMBER", p_idx, arch, "rows",
                             f"表格含未溯源量化数值：{', '.join(unverified_cells[:5])}",
                             ", ".join(unverified_cells[:5]))
                # 正文带量纲指标抽查（检查同段落所有未溯源指标，不提前 break 吞掉后续数字）
                for fname, txt in text_fields:
                    if fname in ("kicker", "footnote", "caption") or fname.endswith(".value"):
                        continue
                    seen_bad: set[str] = set()
                    for m in _METRIC_RE.finditer(txt):
                        v = _parse_float(m.group(1))
                        if v is None or _is_trivial_year_or_ordinal(v, m.group(2)):
                            continue
                        tok = m.group(0)
                        if tok in seen_bad:
                            continue
                        if not _number_in_facts(v, facts_nums):
                            seen_bad.add(tok)
                            _add("FAIL", "UNVERIFIED_NUMBER", p_idx, arch, fname,
                                 f"正文量化指标「{tok}」未在 data_facts.json 中找到溯源（如为假设测算请先征得用户同意并标 data_mode: illustrative）",
                                 txt)
            elif has_data_visual:
                # 5b) 无 data_facts.json：按本页脚注/说明检查（不再被 meta.subject 泛词静默豁免）
                page_foot = " ".join(str(page.get(k) or "") for k in ("footnote", "note", "caption"))
                has_refs = isinstance(raw_refs, list) and len(raw_refs) > 0
                if not has_refs and not _SOURCE_HINT_RE.search(page_foot):
                    _add("WARN", "UNSOURCED_DATA_SLIDE", p_idx, arch, "footnote",
                         "数值/图表页缺少数据来源脚注且未绑定 data_facts.json；若无真实数据请先询问用户改定性页或授权 data_mode: \"illustrative\"",
                         str(page.get("title") or ""))

    failed = sum(1 for it in issues if it["severity"] == "FAIL")
    warned = sum(1 for it in issues if it["severity"] == "WARN")
    ok = (failed == 0) and (not strict or warned == 0)
    by_code = dict(Counter(it["code"] for it in issues))
    return {
        "formatVersion": 1,
        "brief": brief_path or "-",
        "facts": resolved_facts,
        "strict": bool(strict),
        "dataMode": top_data_mode,
        "ok": ok,
        "failed": failed,
        "warned": warned,
        "pageCount": len(pages),
        "issues": issues,
        "summaryByCode": by_code,
    }


def format_report_lines(report: dict[str, Any], max_items: int = 30) -> list[str]:
    lines: list[str] = []
    for it in (report.get("issues") or [])[:max_items]:
        loc = f"p{it['page']:02d}" if isinstance(it.get("page"), int) else "meta"
        tag = "[FAIL]" if it["severity"] == "FAIL" else "[WARN]"
        ex = f" | {it['excerpt']}" if it.get("excerpt") else ""
        lines.append(f"  {tag} {loc} ({it['archetype']}.{it['field']}) {it['code']}: {it['message']}{ex}")
    total_issues = len(report.get("issues") or [])
    if total_issues > max_items:
        lines.append(f"  ... 其余 {total_issues - max_items} 条详见 JSON 报告")
    status = "PASS" if report.get("ok") else "FAIL"
    facts_note = f", facts={os.path.basename(report['facts'])}" if report.get("facts") else ""
    lines.append(
        f"[brief-lint] {status}: fail={report.get('failed', 0)} warn={report.get('warned', 0)} "
        f"pages={report.get('pageCount', 0)}{facts_note}"
    )
    return lines


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="简报内容与逻辑质量体检（Action Title / 反黑话 / 反均质 / 数据溯源）")
    ap.add_argument("--brief", required=True, help="brief.json 路径")
    ap.add_argument("--facts", help="可选：Step 0 生成的 source/data_facts.json（默认自动查找同级目录）")
    ap.add_argument("--allow-terms", help="可选：逗号分隔的放行行业术语（如 '闭环控制,赋能中心'）")
    ap.add_argument("--strict", action="store_true", help="严格模式：WARN 也视为不通过（rc=1）")
    ap.add_argument("--json", help="可选：将完整机读报告写入 JSON 文件")
    args = ap.parse_args(argv)

    if not os.path.isfile(args.brief):
        print(f"[fail] 简报不存在：{os.path.abspath(args.brief)}", file=sys.stderr)
        return 1
    if args.facts and not os.path.isfile(args.facts):
        print(f"[fail] 事实台账不存在：{os.path.abspath(args.facts)}", file=sys.stderr)
        return 1

    allow = [t.strip() for t in (args.allow_terms or "").split(",") if t.strip()]
    try:
        report = lint_brief(
            args.brief,
            facts_path=args.facts,
            allow_terms=allow,
            strict=args.strict,
        )
    except (OSError, ValueError) as exc:
        print(f"[fail] brief_lint 解析失败：{exc}", file=sys.stderr)
        return 1

    for line in format_report_lines(report):
        print(line)

    if args.json:
        try:
            safeio.atomic_write_json(os.path.abspath(args.json), report, backup_suffix=".pre-lint")
        except (safeio.SafeIOError, OSError) as exc:
            print(f"[fail] 报告写入失败：{exc}", file=sys.stderr)
            return 1

    return 0 if report["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())
