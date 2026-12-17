"""严格校验：目标集合、触发方式、时长、多样性、悬空引用、文件可打开性。

没有通过这里的文件不要交付。任何 FAIL 退出码为 1。

验收结果按 REPAIR_CONTRACT.md §4 的四态登记：
``PASS`` / ``FAIL`` / ``INCOMPLETE``（应该查但缺证据）/ ``EXEMPT``（显式有理由不适用）。
``ok`` 字段保留给旧消费方：``ok = status in {PASS, EXEMPT}``；``deliverable`` 才是
「能否交付」的判据。
"""
from __future__ import annotations

import argparse
import hashlib
import json
import math
import os
import re
import sys
from collections import Counter

_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

import qa_common  # noqa: E402
import safeio  # noqa: E402  （本目录已在 sys.path 内）

from pptx import Presentation  # noqa: E402
from pptx.oxml.ns import qn  # noqa: E402

PASS = qa_common.PASS
FAIL = qa_common.FAIL
INCOMPLETE = qa_common.INCOMPLETE
EXEMPT = qa_common.EXEMPT
STATUSES = qa_common.VALID_STATUSES

# 依赖 spec 的非 COM 检查：未传 --spec（或 spec 不可用）时登记 INCOMPLETE，
# 不得静默跳过（REPAIR_CONTRACT.md §4.1 规则 6，F20）。
_SPEC_GATE_CHECKS = (
    "slide_count",
    "spec_pages",
    "entrance_coverage_declared",
    "entrance_coverage",
    "no_unknown_roles",
    "static_ratio",
    "choreo_checks_skipped",
    "rise_small_travel",
    "unit_sync",
    "title_signature",
    "component_no_entrance",
    "component_chain_start_sync",
    "component_anchor_valid",
    "component_record_complete",
)

# 依赖 PowerPoint COM 的检查：COM 未执行时同样登记 INCOMPLETE（§4.1 规则 4）。
_COM_CHECKS = (
    "effect_count",
    "trigger_with_previous",
    "effect_types_match",
    "timing_match",
    "target_set_match",
    "page_duration",
    "effect_duration",
    "type_diversity_total",
    "type_diversity_per_page",
)

# 构建阶段明确画出的占位形状（archetypes._bg_image / _figure / table / svg）。
# 出现任一即说明素材缺失或解码/SVG 校验降级，成品不可交付（FIX_PLAN_V2 §R3）。
PLACEHOLDER_SHAPES = frozenset({
    "a_bg_ph", "a_bg_ph_t",
    "c_fig_ph", "c_fig_ph_t",
    "c_svg_ph", "c_svg_ph_t",
    "c_tbl_ph", "c_tbl_ph_t",
})
_PLACEHOLDER_RE = re.compile(r"^(?:a_bg|c_(?:fig|svg|tbl)\d*)_ph\d*(?:_t)?$")


def summarize(checks):
    """计算四态汇总：failed/incomplete/exempt/requiredMissing/deliverable。"""
    return qa_common.summarize_checks(checks)


def _file_sha256(path: str) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 18), b""):
            h.update(chunk)
    return h.hexdigest()


def load_json(path):
    with open(path, "r", encoding="utf-8") as fh:
        return json.load(fh)


def _spec_problem(spec):
    """结构自检：坏 spec 只报 FAIL，不能让校验器自己抛 traceback。"""
    if not isinstance(spec, dict):
        return "spec 顶层必须是 JSON 对象"
    slides = spec.get("slides")
    if not isinstance(slides, list):
        return "spec.slides 必须是数组"
    for i, page in enumerate(slides):
        if not isinstance(page, dict):
            return f"slides[{i}] 必须是对象"
        try:
            int(page.get("slide"))
        except (TypeError, ValueError):
            return f"slides[{i}].slide 必须是整数"
        effects = page.get("effects")
        if not isinstance(effects, list):
            return f"slides[{i}].effects 必须是数组"
        for j, eff in enumerate(effects):
            if not isinstance(eff, dict):
                return f"slides[{i}].effects[{j}] 必须是对象"
            if not isinstance(eff.get("shape"), str) or not eff["shape"]:
                return f"slides[{i}].effects[{j}].shape 必须是非空字符串"
            for key in ("effectId", "durationMs", "delayMs"):
                try:
                    int(eff.get(key))
                except (TypeError, ValueError):
                    return f"slides[{i}].effects[{j}].{key} 必须是整数"
        static = page.get("allowedStatic")
        if static is not None:
            if not isinstance(static, list):
                return f"slides[{i}].allowedStatic 必须是数组"
            for j, entry in enumerate(static):
                if not isinstance(entry, dict) or not isinstance(entry.get("shape"), str):
                    return f"slides[{i}].allowedStatic[{j}] 缺少 shape"
    for key in ("pageCapMs", "maxEffectMs", "minDistinctEffects", "minDistinctPerPage",
                "motionBudgetPerPage", "unitSpreadMax", "gestureBudgetPerPage",
                "followWindowMs"):
        if key in spec:
            if isinstance(spec[key], bool):
                return f"{key} 必须是整数"
            try:
                int(spec[key])
            except (TypeError, ValueError):
                return f"{key} 必须是整数"
    for key in ("noMotionClasses", "fadeOnlyClasses", "titleSignatureExclude"):
        value = spec.get(key)
        if value is not None and not isinstance(value, list):
            return f"{key} 必须是数组"
    # 这些字段在验收里直接 float()/比较，坏值必须在这里判 FAIL，
    # 不能让 inspect() 自己抛 traceback（F23：staticRatioMax 等）。
    for key in ("riseTravelDefault", "staticRatioMax", "familyShareMax"):
        if key in spec:
            if isinstance(spec[key], bool):
                return f"{key} 必须是数字"
            try:
                value = float(spec[key])
            except (TypeError, ValueError):
                return f"{key} 必须是数字"
            if not math.isfinite(value):
                return f"{key} 必须是有限数字"
    return None


def _xml_checks(slide):
    el = slide._element
    clicks = 0
    for node in el.iter():
        if node.get("nodeType") in ("clickEffect", "clickPar"):
            clicks += 1
        if node.get("evt") == "onClick":
            clicks += 1
    ids = set()
    for node in el.iter(qn("p:cNvPr")):
        try:
            ids.add(int(node.get("id")))
        except (TypeError, ValueError):
            continue
    dangling = 0
    invalid = []
    for node in el.iter(qn("p:spTgt")):
        raw = node.get("spid")
        try:
            spid = int(raw)
        except (TypeError, ValueError):
            # 缺 spid 或写成非整数时目标一定解析不到，必须计入失败而不是跳过
            invalid.append(raw)
            continue
        if spid not in ids:
            dangling += 1
    return clicks, dangling, invalid


def _com_snapshot(deck):
    """单次 PowerPoint COM 只读快照：同时读取每页入场动画、翻页切换与顶层形状名。

    供 inspect_deck 与 morph_audit 复用，避免同一份 deck 在流水线中重复冷启动 PowerPoint。
    """
    import com_utils

    deck_abs = os.path.abspath(deck)
    effects_all = []
    slides_snap = []
    with com_utils.PowerPointSession() as session:
        pres = session.open_presentation(deck_abs, read_only=True, with_window=False)
        for i in range(1, pres.Slides.Count + 1):
            slide = pres.Slides(i)
            seq = slide.TimeLine.MainSequence
            items = []
            for k in range(1, seq.Count + 1):
                eff = seq.Item(k)
                items.append({
                    "shape": str(eff.Shape.Name),
                    "type": int(eff.EffectType),
                    "trigger": int(eff.Timing.TriggerType),
                    "durationMs": int(round(eff.Timing.Duration * 1000)),
                    "delayMs": int(round(eff.Timing.TriggerDelayTime * 1000)),
                })
            effects_all.append(items)
            tr = slide.SlideShowTransition
            try:
                entry_eff = int(tr.EntryEffect)
            except Exception:
                entry_eff = None
            try:
                tr_dur = float(tr.Duration)
            except Exception:
                tr_dur = None
            shape_names = []
            try:
                shs = slide.Shapes
                for pos in range(1, shs.Count + 1):
                    shape_names.append(str(shs.Item(pos).Name))
            except Exception:
                shape_names = []
            slides_snap.append({
                "slide": i,
                "entryEffect": entry_eff,
                "duration": tr_dur,
                "shapes": shape_names,
                "effects": items,
            })
        session.close_presentation(pres)
    return effects_all, {
        "deckSha256": _file_sha256(deck_abs),
        "slides": slides_snap,
    }


def _com_effects(deck):
    effects_all, _ = _com_snapshot(deck)
    return effects_all


def _is_full_slide_picture(shape, slide_area):
    """整幅照片背景：图片形状且面积占满约 90% 以上页面。

    static_ratio 的 furniture 判定要用它：只有真正铺满整页的照片才算“家具”，
    普通配图仍然计入静态比例，避免把该动的内容一起漏掉。
    """
    if shape is None or slide_area <= 0:
        return False
    try:
        if shape.shape_type != 13:  # MSO_SHAPE_TYPE.PICTURE
            return False
        box_area = (shape.width / 914400.0) * (shape.height / 914400.0)
    except Exception:
        return False
    return box_area >= 0.90 * slide_area


def _static_ratio_page(slide, prs, entries, allow_intentional=False):
    """按统一口径计算一页的静态比例。

    furniture 是“本来就不该计入静态比例”的形状：
    - allowedStatic 中 role 为 f/p（背景、页码、页脚等家具）；
    - role 为 a 且 reason 为 skip/static 的整幅照片背景；
    - reason/role 为 morph 的平滑接管名字；
    - 进度轨名 !!rail / !rail_track。

    分母是页面真实形状名减去 furniture；分子是同一集合里仍真实存在、
    非 furniture 的静态条目。分子分母口径一致，morph 前后同一页不会因为
    新增进度轨而稀释。

    ``allow_intentional`` 只给 spec.animMode=='morph-only' 的显式授权用：
    role/reason 为 morph-only 且真实存在的形状从“意外未入场”里扣除，同时单独
    返回 raw 比例与 intentional 计数；它们不算 furniture，普通模式不享受。
    返回 (ratio, numerator, denominator, furniture, raw_ratio, intentional)。
    """
    slide_area = (prs.slide_width / 914400.0) * (prs.slide_height / 914400.0)
    shape_by_name = {}
    for shape in slide.shapes:
        shape_by_name.setdefault(shape.name, shape)
    names = set(shape_by_name)
    furniture = set()
    for entry in entries:
        name = entry.get("shape")
        role = entry.get("role")
        reason = entry.get("reason")
        if role in ("f", "p"):
            furniture.add(name)
        elif role == "a" and reason in ("skip", "static") \
                and _is_full_slide_picture(shape_by_name.get(name), slide_area):
            furniture.add(name)
        elif role == "morph" or reason == "morph":
            furniture.add(name)
    furniture.update(name for name in names if name in ("!!rail", "!rail_track"))
    denominator = names - furniture
    static_names = {entry.get("shape") for entry in entries
                    if entry.get("shape") not in furniture
                    and entry.get("shape") in names}
    numerator = len(static_names)
    raw_ratio = numerator / len(denominator) if denominator else 0.0
    intentional = set()
    if allow_intentional:
        intentional = {entry.get("shape") for entry in entries
                       if (entry.get("role") == "morph-only"
                           or entry.get("reason") == "morph-only")
                       and entry.get("shape") in denominator}
    adj_den = denominator - intentional
    adj_num = len(static_names - intentional)
    ratio = adj_num / len(adj_den) if adj_den else 0.0
    return ratio, adj_num, len(adj_den), furniture, raw_ratio, len(intentional)


def _ppt_y_values(anim):
    """提取单个 <p:anim>（属性为 ppt_y）中所有 #ppt_y 锚点数值列表。"""
    attr = anim.find(".//" + qn("p:attrName"))
    if attr is None or attr.text != "ppt_y":
        return []
    vals = []
    for val in anim.findall(".//" + qn("p:strVal")):
        raw = val.get("val") or ""
        m = re.match(r"^#ppt_y([+-]\d*\.?\d+)?$", raw)
        if not m:
            continue
        vals.append(float(m.group(1)) if m.group(1) else 0.0)
    return vals


def _ppt_y_start(anim):
    vals = _ppt_y_values(anim)
    return vals[0] if vals else None


def _choreo_v2_checks(pages, spec, add, tolerance_ms=20):
    """v2 选择模型的专项验收。族表全部从 spec 读，不依赖 choreography.json。"""
    family_ids = spec.get("familyIds") or {}
    rules = spec.get("classRules") or {}
    gesture_families = set(spec.get("gestureFamilies") or [])
    budget = int(spec.get("gestureBudgetPerPage", spec.get("motionBudgetPerPage", 4)))
    follow_window = int(spec.get("followWindowMs", 80))
    share_max = float(spec.get("familyShareMax", 0.55))
    tier_travel = spec.get("tierTravel") or {}

    if not family_ids or not rules:
        add("class_family_whitelist", False, "v2 spec 缺少 familyIds/classRules")
    else:
        bad = []
        for page in pages:
            for eff in page.get("effects", []):
                if eff.get("override"):
                    continue
                cls = eff.get("class")
                rule = rules.get(cls) or {}
                key = "bar" if eff.get("bar") else eff.get("tier", "M")
                allowed = rule.get(key) or rule.get("any") or []
                family = eff.get("family")
                eid = int(eff.get("effectId", 10))
                if family not in allowed:
                    bad.append(f"p{page['slide']}:{eff['shape']}({cls})族={family} 不在 {allowed}")
                    continue
                if eid not in family_ids.get(family, []):
                    bad.append(f"p{page['slide']}:{eff['shape']} id={eid} 不属于族 {family}")
                if eid in (2, 30):
                    bad.append(f"p{page['slide']}:{eff['shape']} 使用禁用效果 {eid}")
        add("class_family_whitelist", not bad, "; ".join(bad[:6]) or "clean")

    over = []
    for page in pages:
        count = sum(
            1 for eff in page.get("effects", [])
            if eff.get("class") != "title"
            and (eff.get("family") in gesture_families
                 or eff.get("effect") == "RiseSmall"
                 or int(eff.get("effectId", 10)) in (31, 34)))
        if count > budget:
            over.append(f"p{page['slide']}:{count}/{budget}")
    detail = ", ".join(over) or f"budget={budget}/page"
    add("gesture_budget_per_page", not over, detail)
    # 旧名字保留，语义与手势预算一致；标题不计入
    add("motion_budget_per_page", not over, detail)

    bad_travel = []
    for page in pages:
        for eff in page.get("effects", []):
            if eff.get("class") == "title":
                continue
            if eff.get("effect") != "RiseSmall" and eff.get("family") != "rise":
                continue
            cap_travel = float(tier_travel.get(eff.get("tier", "M"), 0.035))
            travel = float(eff.get("travel", spec.get("riseTravelDefault", 0.035)))
            if not 0 < travel <= cap_travel + 1e-6:
                bad_travel.append(
                    f"p{page['slide']}:{eff['shape']} travel={travel:g} cap={cap_travel:g}")
    add("travel_cap", not bad_travel, "; ".join(bad_travel[:6]) or "clean")

    follow_bad = []
    for page in pages:
        units = {}
        for eff in page.get("effects", []):
            unit = eff.get("unit")
            if unit is None or isinstance(unit, (list, dict)):
                continue
            units.setdefault(str(unit), []).append(eff)
        for unit, members in units.items():
            if len(members) < 2:
                continue
            if not any(m.get("family") in gesture_families for m in members):
                continue
            delays = [int(m.get("delayMs", 0)) for m in members]
            spread = max(delays) - min(delays)
            if spread > follow_window + tolerance_ms:
                follow_bad.append(f"p{page['slide']}:{unit} 延迟散开={spread}ms")
            classes = {m.get("class") for m in members
                       if m.get("family") in gesture_families}
            if len(classes) > 1:
                follow_bad.append(f"p{page['slide']}:{unit} 多个类同时做手势")
    add("follow_coherence", not follow_bad, "; ".join(follow_bad[:6]) or "clean")

    counts = {}
    total = 0
    for page in pages:
        for eff in page.get("effects", []):
            family = eff.get("family")
            if not family:
                continue
            counts[family] = counts.get(family, 0) + 1
            total += 1
    if total >= 30 and counts:
        worst_family, worst_count = max(counts.items(), key=lambda kv: kv[1])
        share = worst_count / float(total)
        # 判定允许 2 个百分点容差（抖动/取整），detail 必须写出有效上限，
        # 不能只写配置值 55% 而实际放过 57%。
        add("family_share", share <= share_max + 0.02,
            f"{worst_family}={share:.0%} max={share_max:.0%} "
            f"limit={share_max + 0.02:.0%} total={total}")
    else:
        add("family_share", True, f"skipped total={total}<30")

    thin = []
    morph_pages = {int(x) for x in (spec.get("morphSlides") or [])}
    for page in pages:
        if int(page.get("slide", 0)) in morph_pages:
            continue
        effects = page.get("effects", [])
        if len(effects) < 5:
            continue
        families = {e.get("family") for e in effects if e.get("family")}
        if len(families) < 2:
            thin.append(f"p{page['slide']}:{sorted(families)}")
    add("page_family_variety", not thin, ", ".join(thin) or "clean")

    signatures = {}
    for page in pages:
        archetype = page.get("archetype")
        if not archetype:
            continue
        key = tuple(sorted((str(e.get("class")), str(e.get("family")))
                           for e in page.get("effects", [])))
        signatures.setdefault(archetype, []).append((page["slide"], key))
    duplicates = []
    for archetype, items in signatures.items():
        if len(items) < 2:
            continue
        if len({key for _, key in items}) < len(items):
            duplicates.append(f"{archetype}:p{','.join(str(p) for p, _ in items)}")
    if duplicates:
        print(f"[warn] 同版式页面族签名重复：{'; '.join(duplicates)}")
    add("variant_diversity", True,
        "clean" if not duplicates else "warn:" + "; ".join(duplicates))


def _component_checks(spec, deck_names, add):
    """组件级保护的四项检查。

    deck_names 是 {页号: 该页真实形状名集合}；传 None 时只查 spec 自洽
    （纯数据单测用），不做“锚点在本页存在”的 deck 侧比对。
    spec 没有 components 时四项都判 PASS，保持旧 spec 兼容；但出现
    reason 为 component 的登记却没有记录，说明是伪保护，要 FAIL。

    no_entrance 按当前规则（v4）：continuous 记录里未列入 `kept` 的成员必须无入场；
    `kept`（reason=foreign_counterpart / covered_anchor）与 `ambiguous` 保留第一版入场，
    不要求消失，但必须在 spec 里仍有该形状的效果，且不得写成 reason=component 的
    allowedStatic。旧记录没有 `kept` 字段时等价于全部成员要求无入场；
    reason=no_counterpart 是 v3 旧记录，仍按 kept 读。
    """
    groups = spec.get("components")
    static_by_page = {}
    for page_spec in spec.get("slides") or []:
        page = int(page_spec.get("slide", 0))
        for entry in page_spec.get("allowedStatic") or []:
            if not isinstance(entry, dict):
                continue
            reason = entry.get("reason")
            if reason in ("component", "component-ambiguous"):
                static_by_page.setdefault(page, {})[entry.get("shape")] = reason
    stale = [f"p{p}:{n}" for p, names in static_by_page.items() for n in names]

    if not groups:
        detail = "spec 无 components（旧 spec，跳过）"
        if not stale:
            for name in ("component_no_entrance", "component_chain_start_sync",
                         "component_anchor_valid", "component_record_complete"):
                add(name, True, detail)
            return
        add("component_no_entrance", True, detail)
        add("component_chain_start_sync", True, detail)
        add("component_anchor_valid", False,
            "reason=component 但没有 components 记录（伪保护）：" + ", ".join(stale[:6]))
        add("component_record_complete", False,
            "reason=component 但没有 components 记录：" + ", ".join(stale[:6]))
        return

    if not isinstance(groups, list):
        for name in ("component_no_entrance", "component_chain_start_sync",
                     "component_anchor_valid", "component_record_complete"):
            add(name, False, "spec.components 必须是数组")
        return

    records = [g for g in groups if isinstance(g, dict)]
    effects_by_page = {int(s.get("slide", 0)): list(s.get("effects") or [])
                       for s in spec.get("slides") or []}
    static_names = {}
    for page_spec in spec.get("slides") or []:
        page = int(page_spec.get("slide", 0))
        static_names[page] = {e.get("shape")
                              for e in (page_spec.get("allowedStatic") or [])
                              if isinstance(e, dict)}
    member_index = set()
    for rec in records:
        page = int(rec.get("page") or 0)
        for item in (rec.get("members") or []) + (rec.get("ambiguous") or []):
            if isinstance(item, dict):
                member_index.add((page, item.get("shape")))

    # 1) 删入场的组件成员不得有入场。kept / ambiguous 保留原效果，不在此列。
    required_absent = set()
    for rec in records:
        if rec.get("state") != "continuous":
            continue
        page = int(rec.get("page") or 0)
        kept = {m.get("shape") for m in (rec.get("kept") or []) if isinstance(m, dict)}
        for item in rec.get("members") or []:
            if isinstance(item, dict) and item.get("shape") not in kept:
                required_absent.add((page, item.get("shape")))
    for page, names in static_by_page.items():
        for name, reason in names.items():
            if reason == "component":
                required_absent.add((page, name))
    entrance_bad = []
    for page, name in sorted(required_absent):
        present = {e.get("shape") for e in effects_by_page.get(page, [])}
        if name in present:
            entrance_bad.append(f"p{page}:{name}")
    add("component_no_entrance", not entrance_bad,
        f"应无入场 {len(required_absent)} 个，异常 {len(entrance_bad)} 条"
        + ("：" + ", ".join(entrance_bad[:6]) if entrance_bad else ""))

    # 1b) kept / ambiguous 保留的效果必须在 spec 里仍在，且 reason 合法。
    # spec 层只能查到“没被删、没被写成 component 静态”这部分；结果并入记录完整性。
    kept_reasons = {"foreign_counterpart", "covered_anchor", "no_counterpart"}
    retained_bad = []
    for rec in records:
        page = int(rec.get("page") or 0)
        present = {e.get("shape") for e in effects_by_page.get(page, [])}
        for item in rec.get("kept") or []:
            if not isinstance(item, dict):
                continue
            name, reason = item.get("shape"), item.get("reason")
            if reason not in kept_reasons:
                retained_bad.append(f"p{page}:{name}(reason={reason})")
            elif name not in present:
                retained_bad.append(f"p{page}:{name}(效果已删)")
            elif static_by_page.get(page, {}).get(name) == "component":
                retained_bad.append(f"p{page}:{name}(写成 component 静态)")
        if rec.get("over_cap"):
            continue
        for item in rec.get("ambiguous") or []:
            name = item.get("shape") if isinstance(item, dict) else None
            if name and name not in present:
                retained_bad.append(f"p{page}:{name}(ambiguous 效果已删)")
            elif name and static_by_page.get(page, {}).get(name) == "component":
                retained_bad.append(f"p{page}:{name}(ambiguous 写成 component 静态)")

    # 2) 链起点整组同拍（over_cap 不扩展，不参与）
    sync_bad = []
    for rec in records:
        if rec.get("over_cap") or rec.get("state") != "chain_start":
            continue
        page = int(rec.get("page") or 0)
        by_name = {}
        for eff in effects_by_page.get(page, []):
            by_name.setdefault(eff.get("shape"), eff)
        anchor = by_name.get(rec.get("anchor")) or by_name.get(rec.get("track"))
        # 锚点判空放在 members 循环外（F22）：members 为空时也必须查锚点，
        # 否则「链起点没有锚点入场」会因没有成员而被漏掉。
        if anchor is None:
            sync_bad.append(f"p{page}:{rec.get('anchor')} 锚点无入场")
            continue
        for item in rec.get("members") or []:
            name = item.get("shape") if isinstance(item, dict) else None
            eff = by_name.get(name)
            if eff is None:
                sync_bad.append(f"p{page}:{name} 缺入场")
            elif (int(eff.get("effectId", -1)), int(eff.get("durationMs", -1)),
                  int(eff.get("delayMs", -1))) != \
                    (int(anchor.get("effectId", -2)), int(anchor.get("durationMs", -2)),
                     int(anchor.get("delayMs", -2))):
                sync_bad.append(f"p{page}:{name} 与锚点不同拍")
    add("component_chain_start_sync", not sync_bad,
        f"异常 {len(sync_bad)} 条" + ("：" + ", ".join(sync_bad[:6]) if sync_bad else ""))

    # 3) 锚点有效：记录完整、本页存在（sync 后名 !!<track>）、component 登记有记录
    anchor_bad = []
    pseudo_bad = [f"p{p}:{n}" for p, names in static_by_page.items()
                  for n, reason in names.items()
                  if reason == "component" and (p, n) not in member_index]
    for rec in records:
        page = int(rec.get("page") or 0)
        track, anchor = rec.get("track"), rec.get("anchor")
        if not (page and track and anchor):
            anchor_bad.append(f"记录不完整 p{page}:{anchor}")
            continue
        allowed = static_names.get(page, set())
        present = {e.get("shape") for e in effects_by_page.get(page, [])}
        if track not in allowed and track not in present \
                and anchor not in allowed and anchor not in present:
            anchor_bad.append(f"p{page}:{anchor}（{track}）不在本页 spec")
        if deck_names is not None:
            names = deck_names.get(page) or set()
            if track not in names and anchor not in names:
                anchor_bad.append(f"p{page}:{anchor}（{track}）不在本页 deck")
    problems = anchor_bad + pseudo_bad
    add("component_anchor_valid", not problems,
        "clean" if not problems else
        f"异常 {len(problems)} 条：" + ", ".join(problems[:6]))

    # 4) 记录完整：component / component-ambiguous 登记都能在记录里找到；
    #    kept / ambiguous 的保留效果与 reason 也在这里一起查（见 1b）。
    complete_bad = [f"p{p}:{n}({reason})" for p, names in static_by_page.items()
                    for n, reason in names.items() if (p, n) not in member_index]
    complete_bad += retained_bad
    add("component_record_complete", not complete_bad,
        f"异常 {len(complete_bad)} 条" + ("：" + ", ".join(complete_bad[:6])
                                       if complete_bad else ""))


def _choreo_shared_checks(prs, spec, add, add_status, tolerance_ms=20):
    """不依赖 class 的检查：unit_sync 与 XML 级 rise_small_travel。

    这部分在缺 class 字段的旧 spec 上也必须执行（F19）：否则残留的
    ``#ppt_y+1`` 整页位移（RiseUp 未清理）会被当成通过。
    """
    pages = spec.get("slides", [])
    spread_max = int(spec.get("unitSpreadMax", 160)) + tolerance_ms
    drift = []
    for page in pages:
        units = {}
        for eff in page.get("effects", []):
            if eff.get("unit") is None:
                continue
            units.setdefault(eff["unit"], []).append(int(eff.get("delayMs", 0)))
        for unit, delays in units.items():
            if len(delays) < 2:
                continue
            spread = max(delays) - min(delays)
            if spread > spread_max:
                drift.append(f"p{page['slide']}:{unit}={spread}ms")
    add("unit_sync", not drift, ", ".join(drift[:6]) or f"spread<={spread_max}ms")

    explicit_rise = {int(page["slide"]) for page in pages
                     if any(eff.get("effect") == "RiseUp"
                            for eff in page.get("effects", []))}
    problems = []
    for page_no, slide in enumerate(prs.slides, 1):
        anim_vals = [vals for vals in (_ppt_y_values(a) for a in slide._element.iter(qn("p:anim"))) if vals]
        starts = [vals[0] for vals in anim_vals if vals[0] > 0]
        negatives = [v for vals in anim_vals for v in vals if v < 0]
        if page_no not in explicit_rise and any(abs(v - 1.0) < 1e-6 for v in starts):
            problems.append(f"p{page_no}:仍有整页位移")
            continue
        wants = []
        for page in pages:
            if int(page["slide"]) != page_no:
                continue
            for eff in page.get("effects", []):
                if eff.get("effect") == "RiseSmall":
                    wants.append(float(eff.get("travel", spec.get("riseTravelDefault", 0.035))))
        # 1-to-1 消费校验，避免多个 RiseSmall 中仅修补一个却漏检
        remaining = list(starts)
        for want in wants:
            hit_idx = next((i for i, v in enumerate(remaining) if abs(v - want) < 0.001), None)
            if hit_idx is None:
                problems.append(f"p{page_no}:缺 #ppt_y+{want:g}")
            else:
                remaining.pop(hit_idx)
        # 同步校验负回弹锚点：若页面无显式 RiseUp 且全部 RiseSmall travel < 1，不得残留未缩放的大幅回弹
        if wants and page_no not in explicit_rise and negatives and all(w < 1.0 for w in wants):
            expected_bounces = [max(0.002, w / 4.0) for w in wants]
            for neg in negatives:
                if not any(abs(abs(neg) - exp_b) < 0.003 for exp_b in expected_bounces):
                    problems.append(f"p{page_no}:回弹锚点未同步缩放（#ppt_y{neg:g}）")
                    break
    add("rise_small_travel", not problems, "; ".join(problems[:6]) or "clean")


def _choreo_class_checks(pages, spec, add, add_status, tolerance_ms=20,
                         *, morph_only=False, declared_morph_only=False):
    """依赖 class 字段的语义检查（v2/v1 族规则 + title_signature）。

    旧 spec 没有 class 字段时这些检查没有证据：登记 INCOMPLETE，不能写成 PASS
    （REPAIR_CONTRACT.md §4.1 规则 1）；在已获显式 animMode=morph-only 授权的
    ``--morph-only`` 模式下，全篇仅含平滑轨道与链起点补入场，类语义与标题签名
    检查按 EXEMPT 豁免，避免合法的 --no-anim 产物永远 deliverable=False。
    """
    if not any(e.get("class") for page in pages for e in page.get("effects", [])):
        if morph_only and declared_morph_only:
            add_status("choreo_checks_skipped", EXEMPT,
                       "morph-only 模式无常规页内入场，类语义检查豁免",
                       exempt_reason="spec.animMode=morph-only")
            add_status("title_signature", EXEMPT,
                       "morph-only 模式无标题入场签名，标题签名检查豁免",
                       exempt_reason="spec.animMode=morph-only")
            return
        add_status("choreo_checks_skipped", INCOMPLETE,
                   "spec 没有 class 字段（旧版 spec）：类语义检查未执行；"
                   "unit_sync 与 XML 级检查照跑")
        add_status("title_signature", INCOMPLETE,
                   "spec 没有 class 字段（旧版 spec）：无法识别标题效果")
        return

    is_v2 = str(spec.get("selectionModel", "")).lower() == "v2"
    if is_v2:
        _choreo_v2_checks(pages, spec, add, tolerance_ms)
    else:
        no_motion = set(spec["noMotionClasses"]) if "noMotionClasses" in spec \
            else {"container", "canvas", "media", "takeaway", "furniture"}
        fade_only = set(spec["fadeOnlyClasses"]) if "fadeOnlyClasses" in spec \
            else {"container", "canvas", "media"}
        displacement = {2, 30, 31, 34}

        def motion(eff):
            return eff.get("effect") == "RiseSmall" or int(eff.get("effectId", 10)) in displacement

        bad_fade = []
        for page in pages:
            for eff in page.get("effects", []):
                if eff.get("class") in fade_only and int(eff.get("effectId", 10)) not in (9, 10):
                    bad_fade.append(
                        f"p{page['slide']}:{eff['shape']}({eff['class']})={eff.get('effect')}")
        add("fade_only_motion", not bad_fade, "; ".join(bad_fade[:6]) or "clean")

        bad_container = []
        for page in pages:
            for eff in page.get("effects", []):
                if eff.get("class") in no_motion and motion(eff):
                    bad_container.append(
                        f"p{page['slide']}:{eff['shape']}({eff['class']})={eff.get('effect')}")
        add("container_motion", not bad_container,
            "; ".join(bad_container[:6]) or "clean")

        budget = int(spec.get("motionBudgetPerPage", 2))
        over = []
        for page in pages:
            count = sum(1 for eff in page.get("effects", []) if motion(eff))
            if count > budget:
                over.append(f"p{page['slide']}:{count}/{budget}")
        add("motion_budget_per_page", not over, ", ".join(over) or f"budget={budget}/page")

    if spec.get("titleSignature", True) is False:
        add("title_signature", True, "disabled by spec")
    else:
        excluded = set(spec["titleSignatureExclude"]) if "titleSignatureExclude" in spec \
            else {"cover", "section", "closing", "quote"}
        signatures = {}
        for page in pages:
            if page.get("archetype") in excluded:
                continue
            for eff in page.get("effects", []):
                if eff.get("class") == "title":
                    signatures.setdefault(
                        (int(eff["effectId"]), int(eff["durationMs"])), []).append(
                        int(page["slide"]))
        conflict = [f"{k[0]}/{k[1]}ms:p{','.join(map(str, v[:4]))}"
                    for k, v in signatures.items()] if len(signatures) > 1 else []
        add("title_signature", not conflict,
            "; ".join(conflict) or (f"{list(signatures)[0]}" if signatures else "no titles"))


def _choreo_checks(prs, spec, add, add_status, tolerance_ms=20,
                   *, morph_only=False, declared_morph_only=False):
    """组件语义编排的额外验收：类语义（可能缺证据）+ 不依赖 class 的检查。"""
    _choreo_class_checks(
        spec.get("slides", []), spec, add, add_status, tolerance_ms,
        morph_only=morph_only, declared_morph_only=declared_morph_only,
    )
    _choreo_shared_checks(prs, spec, add, add_status, tolerance_ms)


def inspect(deck, spec_path=None, use_com=True, tolerance_ms=20, morph_only=False,
            meta=None, static_only=False, inventory_override=None):
    checks = []
    meta = {} if meta is None else meta
    meta.setdefault("morphOnly", bool(morph_only))
    meta.setdefault("staticOnly", bool(static_only))
    meta.setdefault("raw_static_ratio", 0.0)
    meta.setdefault("intentional_static_count", 0)
    meta.setdefault("static_ratio_page", None)
    requested_morph_only = bool(morph_only)

    def add_status(name, status, detail="", *, required=True, exempt_reason=None):
        """登记一条检查（四态之一）；status 非法 → ValueError。"""
        entry = qa_common.make_check(
            name, status, detail, required=required, exempt_reason=exempt_reason
        )
        checks.append(entry)
        label = {PASS: "ok  ", FAIL: "FAIL", INCOMPLETE: "INCOMPLETE", EXEMPT: "EXEMPT"}[status]
        print(f"CHECK {label} {name} {detail}")
        return entry

    def add(name, ok, detail="", *, required=True):
        """兼容旧调用：ok=True → PASS，ok=False → FAIL。"""
        return add_status(name, PASS if ok else FAIL, detail, required=required)

    try:
        prs = Presentation(deck)
        add("open_pptx", True, f"slides={len(prs.slides)}")
    except Exception as exc:
        add("open_pptx", False, exc)
        return checks

    # 占位形状与构建降级告警都是交付阻断项（F01/F07/F55）。
    # 占位形状直接扫 deck；告警来自构建产物 build/deck_shapes.json（同目录约定）。
    placeholders = []
    for page_no, slide in enumerate(prs.slides, start=1):
        for shape in slide.shapes:
            if shape.name in PLACEHOLDER_SHAPES or _PLACEHOLDER_RE.fullmatch(shape.name or ""):
                placeholders.append(f"p{page_no}:{shape.name}")
    add("no_placeholder_shapes", not placeholders,
        "clean" if not placeholders else
        "存在占位形状（成品不可交付）：" + ", ".join(placeholders[:8]))

    inventory_path = (
        os.path.abspath(inventory_override)
        if inventory_override
        else os.path.join(os.path.dirname(os.path.abspath(deck)), "build", "deck_shapes.json")
    )
    try:
        os.stat(inventory_path)
    except FileNotFoundError:
        if inventory_override:
            add("build_inventory", False, f"显式指定的 --inventory 不存在：{inventory_path}")
        # 否则没有构建清单（非 build_deck 产物）：不新增检查，保持既有验收口径
    except OSError as exc:
        # 清单存在但读不了是 I/O 问题，不能当作「没有清单」静默跳过。
        add("build_inventory", False,
            f"无法确认构建清单 {inventory_path}：{exc}")
    else:
        try:
            with open(inventory_path, "r", encoding="utf-8") as handle:
                build_inventory = json.load(handle)
        except (OSError, UnicodeDecodeError, json.JSONDecodeError) as exc:
            add("build_inventory", False,
                f"无法读取构建清单 {inventory_path}：{exc}")
        else:
            if not isinstance(build_inventory, dict):
                add("build_inventory", False,
                    "build/deck_shapes.json 顶层必须是对象")
            else:
                declared = build_inventory.get("warnings")
                degraded = build_inventory.get("degraded")
                producer = str(build_inventory.get("producer") or "")
                if declared is None:
                    if producer == "retrofit/inventory":
                        add_status("build_warnings", EXEMPT,
                                   "retrofit/inventory 扫描清单无构建阶段降级记录",
                                   exempt_reason="producer=retrofit/inventory")
                    else:
                        # 旧格式清单没有降级记录：缺证据 = INCOMPLETE，不得当 PASS。
                        add_status("build_warnings", INCOMPLETE,
                                   "inventory 缺少 warnings 字段（旧格式），"
                                   "无法确认构建是否发生降级")
                elif not isinstance(declared, list):
                    add("build_warnings", False, "inventory.warnings 必须是数组")
                elif declared or degraded is True:
                    detail = ("；".join(str(item) for item in declared[:4])
                              or "degraded=true 但没有 warnings 明细")
                    add("build_warnings", False,
                        "构建存在降级（成品不可交付）：" + detail)
                else:
                    add("build_warnings", True, "no degradation")

    # --static-only 优先分支：跳过 spec 加载与动效/COM 检查，仅严审文件结构/占位/构建告警/悬空引用
    if static_only:
        reason = "static-only delivery mode (--static-only)"
        add_status("spec_load", EXEMPT, "静态交付模式：跳过动效 spec", exempt_reason=reason)
        for name in _SPEC_GATE_CHECKS:
            add_status(name, EXEMPT, "静态交付模式：动效覆盖检查豁免", exempt_reason=reason)

        clicks = 0
        dangling = 0
        invalid = []
        for page_no, slide in enumerate(prs.slides, start=1):
            c, d, bad = _xml_checks(slide)
            clicks += c
            dangling += d
            invalid.extend(f"p{page_no}:{raw!r}" for raw in bad)
        add("no_click_triggers", clicks == 0, f"click_nodes={clicks}")
        add("sptgt_resolvable", dangling == 0 and not invalid,
            f"dangling={dangling} invalid={len(invalid)}"
            + (f" {'; '.join(invalid[:4])}" if invalid else ""))

        add_status("com_checks", EXEMPT, "静态交付模式：跳过 COM 动效读回", exempt_reason=reason)
        for name in _COM_CHECKS:
            add_status(name, EXEMPT, "静态交付模式：COM 动效检查豁免", exempt_reason=reason)
        return checks

    spec = None
    spec_reason = "未传 --spec"
    if spec_path:
        try:
            spec = load_json(spec_path)
        except Exception as exc:
            spec_reason = "spec 无法读取"
            add("spec_load", False, f"无法读取 spec：{exc}")
        else:
            problem = _spec_problem(spec)
            if problem:
                spec_reason = "spec 结构非法"
                add("spec_structure", False, problem)
                spec = None
    cap = int((spec or {}).get("pageCapMs", 2800))
    max_effect = int((spec or {}).get("maxEffectMs", 800))
    min_distinct = int((spec or {}).get("minDistinctEffects", 5))
    min_per_page = int((spec or {}).get("minDistinctPerPage", 3))
    declared_morph_only = bool(
        spec and str(spec.get("animMode", "")).lower() == "morph-only")
    if not morph_only and declared_morph_only:
        morph_only = True
    if morph_only:
        meta["morphOnly"] = True
        print("[info] morph-only 验收：跳过多样性，其余打开/点击/目标/覆盖率/static_ratio/COM 照查")

    if spec is None:
        # spec 侧硬门槛没有执行：缺证据 = INCOMPLETE，不得静默跳过、更不得当 PASS
        # （REPAIR_CONTRACT.md §4.1 规则 6，F20）。
        if not spec_path:
            add_status("spec_load", INCOMPLETE,
                       "未传 --spec：spec 侧硬门槛未执行")
        for name in _SPEC_GATE_CHECKS:
            add_status(name, INCOMPLETE, f"{spec_reason}：spec 侧检查未执行")
        if requested_morph_only:
            add_status("morph_only_authorization", FAIL,
                       "--morph-only 要求 spec.animMode=morph-only，但没有可用的 spec")

    if spec:
        spec_slides = spec.get("slides") or []
        add("slide_count", len(prs.slides) == len(spec_slides),
            f"deck={len(prs.slides)} spec={len(spec_slides)}")
        pages = [int(s.get("slide", 0)) for s in spec_slides]
        expected = list(range(1, len(prs.slides) + 1))
        dup = sorted({p for p in pages if pages.count(p) > 1})
        missing = sorted(set(expected) - set(pages))
        extra = sorted({p for p in pages if p not in expected})
        add("spec_pages", not (dup or missing or extra),
            f"dup={dup} missing={missing} extra={extra}")

        # 覆盖率：spec 与 deck 自洽，不代表“该动的都动了”。这里拿真实形状集合做差，
        # 凡既没有入场、也没有在 allowedStatic 里声明的形状，一律判失败。
        uncovered = []
        unknown_role = []
        ratios = []
        undeclared = []
        limit = float(spec.get("staticRatioMax", 0.35))
        for page_spec in spec_slides:
            page = int(page_spec["slide"])
            if not 1 <= page <= len(prs.slides):
                continue
            slide = prs.slides[page - 1]
            # 重名形状不能折叠：同页两个同名形状只覆盖一个时必须暴露出来（F21）。
            name_counts = Counter(sh.name for sh in slide.shapes)
            page_effects = page_spec.get("effects") or []
            entries = page_spec.get("allowedStatic")
            if entries is None:
                undeclared.append(f"p{page}")
                entries = []
            eff_counts = Counter(e["shape"] for e in page_effects)
            static_counts = Counter(e["shape"] for e in entries)
            # 若同一形状同时出现在 effects 与 allowedStatic（如 Morph 链首），不得叠加计数掩盖同名副本
            covered_counts = Counter({
                nm: max(eff_counts.get(nm, 0), static_counts.get(nm, 0))
                for nm in (set(eff_counts) | set(static_counts))
            })
            missing_counts = name_counts - covered_counts
            unknown_role.extend(f"p{page}:{e['shape']}({e.get('role')})"
                                for e in entries if e.get("reason") == "unknown")
            if missing_counts:
                items = sorted(missing_counts.items())
                parts = []
                for name, count in items:
                    total = name_counts.get(name, count)
                    # 重名时写出「未覆盖数/同名总数」，否则看不出是折叠导致的漏覆盖。
                    parts.append(f"{name}×{count}/{total}" if total > 1 else name)
                total_missing = sum(missing_counts.values())
                uncovered.append(f"p{page}: " + ", ".join(parts[:4])
                                 + (f" …(共 {total_missing})" if total_missing > 4 else ""))
            if name_counts:
                ratio, numerator, denominator, _, raw_ratio, intentional = _static_ratio_page(
                    slide, prs, entries, allow_intentional=declared_morph_only)
                ratios.append((page, ratio, numerator, denominator,
                               raw_ratio, intentional))

        add("entrance_coverage_declared", not undeclared,
            "clean" if not undeclared else
            f"spec 缺少 allowedStatic：{', '.join(undeclared[:6])}；请用当前版本的 motion_spec 重新生成")
        add("entrance_coverage", not uncovered,
            "clean" if not uncovered else
            "可见但未入画：" + "；".join(uncovered[:5]) + "（补效果，或写进 allowedStatic）")
        add("no_unknown_roles", not unknown_role,
            "clean" if not unknown_role else
            "角色没有对应配置：" + ", ".join(unknown_role[:6]))
        if ratios:
            worst_page, worst, num, den, raw, intentional = max(
                ratios, key=lambda r: r[1])
            meta.update({
                "raw_static_ratio": round(raw, 6),
                "intentional_static_count": int(intentional),
                "static_ratio_page": int(worst_page),
            })
            add("static_ratio", worst <= limit,
                f"p{worst_page}={worst:.0%} limit={limit:.0%} ({num}/{den})"
                f" raw_static_ratio={raw:.0%} intentional_static={intentional}")
        else:
            add("static_ratio", True, "no shapes")

        if morph_only:
            # morph-only 授权必须显式且自洽：只有 spec.animMode=='morph-only' 才能
            # 扣减 role/reason=morph-only 的登记形状；普通稿误写 morph-only 要报错。
            problems = []
            leaked = [f"p{int(s.get('slide'))}:{e.get('shape')}"
                      for s in spec_slides for e in (s.get("allowedStatic") or [])
                      if e.get("role") == "morph-only" or e.get("reason") == "morph-only"]
            if leaked and not declared_morph_only:
                problems.append("存在 morph-only 授权但 spec.animMode != morph-only："
                                + ", ".join(leaked[:6]))
            if requested_morph_only and not declared_morph_only:
                problems.append("--morph-only 要求 spec.animMode=morph-only（显式授权）")
            if declared_morph_only or requested_morph_only:
                ordinary = [f"p{int(s.get('slide'))}:{e.get('shape')}"
                            for s in spec_slides for e in (s.get("effects") or [])
                            if e.get("role") != "morph-entry"]
                if ordinary:
                    problems.append("morph-only 模式但有普通入场："
                                    + ", ".join(ordinary[:6]))
            if declared_morph_only:
                stray = []
                for page_spec in spec_slides:
                    page = int(page_spec["slide"])
                    if not 1 <= page <= len(prs.slides):
                        continue
                    names = {sh.name for sh in prs.slides[page - 1].shapes}
                    stray.extend(f"p{page}:{e.get('shape')}"
                                 for e in (page_spec.get("allowedStatic") or [])
                                 if (e.get("role") == "morph-only"
                                     or e.get("reason") == "morph-only")
                                 and e.get("shape") not in names)
                if stray:
                    problems.append("morph-only 授权指向不存在的形状："
                                    + ", ".join(stray[:6]))
            add("morph_only_authorization", not problems,
                "; ".join(problems) or "explicit animMode=morph-only")

    clicks = 0
    dangling = 0
    invalid = []
    for page_no, slide in enumerate(prs.slides, start=1):
        c, d, bad = _xml_checks(slide)
        clicks += c
        dangling += d
        invalid.extend(f"p{page_no}:{raw!r}" for raw in bad)
    add("no_click_triggers", clicks == 0, f"click_nodes={clicks}")
    add("sptgt_resolvable", dangling == 0 and not invalid,
        f"dangling={dangling} invalid={len(invalid)}"
        + (f" {'; '.join(invalid[:4])}" if invalid else ""))

    if spec:
        try:
            _choreo_checks(
                prs, spec, add, add_status, tolerance_ms,
                morph_only=morph_only, declared_morph_only=declared_morph_only,
            )
        except (KeyError, ValueError, TypeError) as exc:
            add("choreo_checks", False, f"spec 字段畸形：{exc!r}")
        deck_names = {page_no: {sh.name for sh in slide.shapes}
                      for page_no, slide in enumerate(prs.slides, start=1)}
        try:
            _component_checks(spec, deck_names, add)
        except (KeyError, ValueError, TypeError, IndexError) as exc:
            add("component_checks", False, f"spec 字段畸形：{exc!r}")

    def add_unverified(detail):
        """COM 未执行时，把依赖它的检查登记为 INCOMPLETE（§4.1 规则 4）。"""
        for name in _COM_CHECKS:
            if name.startswith("type_diversity") and morph_only:
                if declared_morph_only:
                    add_status(name, EXEMPT, detail,
                               exempt_reason="spec.animMode=morph-only")
                else:
                    add_status(name, FAIL,
                               "缺少 spec.animMode=morph-only 授权，不能跳过多样性")
            else:
                add_status(name, INCOMPLETE, detail)

    if not use_com:
        add_status("com_checks_skipped", INCOMPLETE,
                   "未验证触发方式/时长/效果类型（--no-com）")
        print("[warn] 已跳过 COM 检查：本次结果不完整，不能作为交付验收")
        add_unverified("COM 检查未执行（--no-com）")
        return checks

    try:
        actual, com_snap = _com_snapshot(deck)
        meta["comSnapshot"] = com_snap
    except Exception as exc:
        add_status("com_checks", FAIL, f"PowerPoint COM 不可用：{exc}")
        add_unverified("COM 不可用，无法验证")
        return checks

    add("com_checks", True, f"slides={len(actual)}")

    if spec:
        actual_total = sum(len(x) for x in actual)
        spec_total = sum(len(s.get("effects") or []) for s in spec_slides)
        add("effect_count", actual_total == spec_total,
            f"actual={actual_total} spec={spec_total}")
    else:
        add_status("effect_count", INCOMPLETE,
                   f"{spec_reason}：无法核对效果数量（actual={sum(len(x) for x in actual)}）")
        for name in ("effect_types_match", "timing_match", "target_set_match"):
            add_status(name, INCOMPLETE, f"{spec_reason}：无法与 spec 比对（F20）")

    trigger_bad = []
    type_bad = []
    timing_bad = []
    target_bad = []

    for page_no, effects in enumerate(actual, 1):
        for eff in effects:
            if eff["trigger"] != 2:
                trigger_bad.append(f"{page_no}:{eff['shape']}={eff['trigger']}")
        if spec:
            page_spec = next((s for s in spec_slides
                              if int(s.get("slide", 0)) == page_no), None)
            if page_spec is None:
                continue
            wanted = Counter(e["shape"] for e in (page_spec.get("effects") or []))
            got = Counter(e["shape"] for e in effects)
            if wanted != got:
                missing = list((wanted - got).elements())
                extra = list((got - wanted).elements())
                target_bad.append(f"p{page_no} 缺={missing} 多={extra}")
                continue
            by_name = {}
            for eff in effects:
                by_name.setdefault(eff["shape"], []).append(eff)
            for want in (page_spec.get("effects") or []):
                matches = by_name.get(want["shape"])
                if not matches:
                    continue
                got_eff = matches.pop(0)
                if got_eff["type"] != int(want["effectId"]):
                    type_bad.append(f"p{page_no}:{want['shape']} {got_eff['type']}!={want['effectId']}")
                if abs(got_eff["durationMs"] - int(want["durationMs"])) > tolerance_ms:
                    timing_bad.append(f"p{page_no}:{want['shape']} dur {got_eff['durationMs']}!={want['durationMs']}")
                if abs(got_eff["delayMs"] - int(want["delayMs"])) > tolerance_ms:
                    timing_bad.append(f"p{page_no}:{want['shape']} delay {got_eff['delayMs']}!={want['delayMs']}")

    add("trigger_with_previous", not trigger_bad, "; ".join(trigger_bad[:6]) or "all=2")
    if spec:
        add("effect_types_match", not type_bad, "; ".join(type_bad[:6]) or "clean")
        add("timing_match", not timing_bad, "; ".join(timing_bad[:6]) or f"tolerance={tolerance_ms}ms")
        add("target_set_match", not target_bad, "; ".join(target_bad[:4]) or "clean")

    longest = 0
    effect_longest = 0
    for effects in actual:
        for eff in effects:
            effect_longest = max(effect_longest, eff["durationMs"])
        if effects:
            longest = max(longest, max(e["delayMs"] + e["durationMs"] for e in effects))
    add("page_duration", longest <= cap, f"longest={longest}ms cap={cap}ms")
    add("effect_duration", effect_longest <= max_effect, f"longest={effect_longest}ms cap={max_effect}ms")

    if not morph_only:
        all_types = {e["type"] for effects in actual for e in effects}
        total_effects = sum(len(effects) for effects in actual)
        if len(actual) <= 2:
            effective_min = min(min_distinct, 2)
        elif total_effects < 20:
            effective_min = min(min_distinct, 3)
        else:
            effective_min = min_distinct
        add("type_diversity_total", len(all_types) >= effective_min,
            f"{len(all_types)} types {sorted(all_types)} expect>={effective_min} (effects={total_effects})")
        morph_pages = {int(x) for x in ((spec or {}).get("morphSlides") or [])}
        page_bad = []
        page_skipped = []
        for i, effects in enumerate(actual, 1):
            if i in morph_pages:
                # 平滑接管会移走部分入场，剩余效果本来就稀疏；由 morph_audit 负责
                page_skipped.append(i)
                continue
            types = {e["type"] for e in effects}
            if len(effects) >= 8 and len(types) < min_per_page:
                page_bad.append(f"p{i}:{len(types)}")
        detail = ",".join(page_bad) or "clean"
        if page_skipped:
            detail += f" (skipped morph p{','.join(map(str, page_skipped))})"
        add("type_diversity_per_page", not page_bad, detail)
    else:
        # 跳过多样性必须有 spec.animMode=morph-only 的显式授权（契约 §4.1 规则 5、§6）。
        for name, what in (("type_diversity_total", "全篇多样性"),
                           ("type_diversity_per_page", "页级多样性")):
            if declared_morph_only:
                add_status(name, EXEMPT, f"跳过{what}",
                           exempt_reason="spec.animMode=morph-only")
            else:
                add_status(name, FAIL,
                           f"缺少 spec.animMode=morph-only 授权，不能跳过{what}")

    return checks


def main(argv: list[str] | None = None) -> int:
    """CLI 入口：返回进程退出码（0 无 FAIL；1 有 FAIL 或运行错误；2 argparse 用法错误）。"""
    ap = argparse.ArgumentParser(description="严格校验 PPTX 动画")
    ap.add_argument("--deck", required=True)
    ap.add_argument("--spec")
    ap.add_argument("--inventory", help="可选：显式指定 build/deck_shapes.json，避免 morph_first 阶段绕过降级门禁")
    ap.add_argument("--json", help="把结果写成 JSON")
    ap.add_argument("--no-com", action="store_true",
                    help="跳过 COM 检查（只做结构校验，结果不完整）")
    ap.add_argument("--morph-only", action="store_true",
                    help="只做 Morph 的验收：跳过全篇/页级多样性；覆盖率、点击、target、COM 照查")
    ap.add_argument("--static-only", action="store_true",
                    help="跨平台静态交付模式：严格检查文件结构/占位/构建告警/悬空引用，动效与 COM 登记为 EXEMPT")
    ap.add_argument("--tolerance", type=int, default=20)
    args = ap.parse_args(argv)

    if args.static_only and args.morph_only:
        print("[fail] --static-only 与 --morph-only 不能同时指定", file=sys.stderr)
        return 1

    meta = {}
    try:
        checks = inspect(args.deck, args.spec, not args.no_com, args.tolerance,
                         morph_only=args.morph_only, meta=meta, static_only=args.static_only,
                         inventory_override=args.inventory)
    except (KeyError, TypeError, ValueError) as exc:
        print(f"[fail] 校验中断：输入数据畸形：{exc!r}")
        return 1

    summary = summarize(checks)
    if args.json:
        report = {
            "deck": args.deck,
            "checks": checks,
            "failed": summary["failed"],
            "incomplete": summary["incomplete"],
            "exempt": summary["exempt"],
            "requiredMissing": summary["requiredMissing"],
            "deliverable": summary["deliverable"],
            "skipped": [] if args.static_only else (["com"] if args.no_com else []),
            "morphOnly": bool(meta.get("morphOnly")),
            "staticOnly": bool(meta.get("staticOnly")),
            "raw_static_ratio": float(meta.get("raw_static_ratio", 0.0)),
            "intentional_static_count": int(meta.get("intentional_static_count", 0)),
            "static_ratio_page": meta.get("static_ratio_page"),
        }
        if meta.get("comSnapshot"):
            report["comSnapshot"] = meta["comSnapshot"]
        try:
            # inspect 报告是单文件产物：原子写 + 读回校验（REPAIR_CONTRACT.md §3.1）。
            safeio.atomic_write_json(args.json, report, backup_suffix=".pre-inspect")
        except (safeio.SafeIOError, OSError) as exc:
            print(f"[fail] 报告写入失败：{exc}")
            return 1

    note = "（不完整：未验证 COM）" if (args.no_com and not args.static_only) else ""
    print(f"SUMMARY fail={summary['failed']} incomplete={summary['incomplete']}"
          f" exempt={summary['exempt']}{note}")
    if summary["requiredMissing"]:
        print("[warn] 缺证据的必需检查："
              + ", ".join(str(name) for name in summary["requiredMissing"][:8]))
    return 1 if summary["failed"] else 0


if __name__ == "__main__":
    sys.exit(main())
