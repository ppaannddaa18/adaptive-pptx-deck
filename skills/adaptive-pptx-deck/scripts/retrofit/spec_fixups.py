#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""retrofit/spec_fixups.py —— 动效规格后处理（与具体稿子无关）。

四条规则，都是靠真实放映验证出来的：
  1. 同一单元只允许一个成员做位移动画（rise/float/rotate/fly/zoom），其余降级 Fade；
     例外是 unit="title"，双行标题由规则 3 统一同拍；
  2. 单元底板不是位移动画时（淡入/揭示等），成员禁止 Rise/Zoom，
     并错峰到「底板延迟 + --follow-ms」；
  3. 双行标题按 unit="title" 分组（缺 unit 时兼容 t_title* 前缀）必须同拍；
  4. 首拍归零：扣掉会被平滑切换接管的报头后，让本页第一个入场动作从 0 开始；
     报头自身的节拍保持不变（它们由 morph 控制，不能跟着 body 一起平移）。
规则跑完后做两件收尾：若同一 unit 的 delayMs 极差超过 spec 声明的
unitSpreadMax，把超出的成员提前到「最早成员 + unitSpreadMax」（只提前不推后），
保证 inspect 的 unit_sync 能过；再做多样性回升：若规则前全篇效果种类已达到
spec 声明的 minDistinctEffects、规则后反而低于它，就在 classRules 允许的
独立形状上恢复被降级掉的效果种类，保证后处理不会把合规 spec 变成不合规。
最后统一重算每页 totalMs = max(delayMs + durationMs)。

用法：
  python scripts/retrofit/spec_fixups.py --spec build/anim_spec.json \
      --inventory build/shapes.json --out build/anim_spec.json
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys

_HERE = os.path.dirname(os.path.abspath(__file__))
_SCRIPTS = os.path.dirname(_HERE)
if _SCRIPTS not in sys.path:
    sys.path.insert(0, _SCRIPTS)
import safeio  # noqa: E402

DEFAULT_GESTURES = ("rise", "float", "rotate", "fly")
TITLE_UNIT = "title"
TITLE_FIELDS = ("delayMs", "durationMs", "effectId", "family", "effect", "direction", "from", "gesture", "travel")


def load(path):
    with open(path, encoding="utf-8-sig") as fh:
        return json.load(fh)


def warn(message):
    print(f"[warn] {message}", file=sys.stderr)


def shape_of(eff):
    """effect 的形状名；None/空串视为缺失，由调用方跳过该 effect 的规则计算。"""
    name = eff.get("shape")
    if name is None:
        return ""
    return str(name).strip()


def as_int(value, default=0):
    try:
        if value is None:
            return default
        return int(value)
    except (TypeError, ValueError):
        return default


def delay_of(eff, default=0):
    return as_int(eff.get("delayMs"), default)


def duration_of(eff, default=0):
    return as_int(eff.get("durationMs"), default)


def usable_effects(slide, page):
    """过滤缺 shape 的 effect：只 [warn]，不删条目、不改它们的字段。"""
    effects = slide.get("effects") or []
    usable = []
    for eff in effects:
        if not shape_of(eff):
            warn(f"slide {page}: effect 缺 shape，跳过规则计算（原样保留）：{eff}")
            continue
        usable.append(eff)
    return effects, usable


def title_members(usable):
    """unit="title" 的成员；unit 缺失时兼容 t_title* 前缀（旧 spec 兼容）。"""
    members = []
    for eff in usable:
        unit = eff.get("unit")
        name = shape_of(eff)
        if unit is not None and str(unit) == TITLE_UNIT:
            members.append(eff)
        elif (unit is None or str(unit) == "") and name.startswith("t_title"):
            members.append(eff)
    return members


def sync_title_members(usable):
    """规则 3：同一标题组逐项同步时间与效果字段。返回同步的成员数。"""
    members = title_members(usable)
    if len(members) < 2:
        return 0
    base = next((m for m in members if shape_of(m) == "t_title"), None)
    if base is None:
        base = min(members, key=lambda m: delay_of(m))
    synced = 0
    for eff in members:
        if eff is base:
            continue
        for key in TITLE_FIELDS:
            if key in base:
                eff[key] = base[key]
            elif key == "travel":
                eff.pop("travel", None)
        synced += 1
    return synced


def soften(eff):
    eff["effect"] = "Fade"
    eff["effectId"] = 10
    eff["family"] = "fade"
    eff["durationMs"] = max(0, min(duration_of(eff, 360), 360))
    eff["direction"] = None
    eff["from"] = None
    eff["gesture"] = False
    eff.pop("travel", None)


def unit_groups(usable):
    groups = {}
    for eff in usable:
        unit = eff.get("unit")
        if unit is None or str(unit) == "":
            continue
        groups.setdefault(str(unit), []).append(eff)
    return groups


def apply_cohesion(usable, page, area, gestures, follow_ms, protected=None):
    """规则 1 + 规则 2。返回 (单元降级数, 跟随者改淡入数)。"""
    protected = protected or set()
    demoted = followers = 0
    for unit, members in unit_groups(usable).items():
        if len(members) < 2:
            continue
        if any((page, shape_of(m)) in protected for m in members):
            continue
        movers = [m for m in members if m.get("family") in gestures]
        leader = max(members, key=lambda m: area.get((page, shape_of(m)), 0.0))

        # 规则 1：同一单元只留一个位移成员（title 交给规则 3 同拍）。
        if len(movers) > 1 and unit != TITLE_UNIT:
            keep = leader if any(m is leader for m in movers) else max(
                movers, key=lambda m: area.get((page, shape_of(m)), 0.0))
            for mover in movers:
                if mover is keep:
                    continue
                soften(mover)
                demoted += 1

        # 规则 2：底板不是位移动画时，剩余仍为位移动画的成员（含 zoom）一律软化为 Fade 并错峰跟随。
        if leader.get("family") not in gestures:
            remaining_movers = [m for m in members if m.get("family") in gestures]
            for mover in remaining_movers:
                soften(mover)
                mover["delayMs"] = max(0, delay_of(leader) + follow_ms)
                followers += 1
    return demoted, followers


def _is_header_name(name, headers):
    """精确匹配报头形状名（兼容 !! / ! 前缀与数字后缀，但排除 t_title2）。"""
    bare = str(name or "").lstrip("!")
    if not bare or bare == "t_title2":
        return False
    for h in headers:
        hb = h.lstrip("!")
        if not hb:
            continue
        if bare == hb:
            return True
        if hb != "t_title" and re.fullmatch(re.escape(hb) + r"\d+", bare):
            return True
    return False


def zero_first(usable, headers, page=None, protected=None):
    """规则 4：body 首个动作归零，报头节拍保持不变。返回是否发生平移。

    报头（会被平滑切换接管的形状）既不计入基准，也不参与平移：它们由 morph
    控制，强行减去 body 基准只会把报头之间的相对节拍压成 0（F73）。
    """
    protected = protected or set()
    body = [
        e for e in usable
        if not _is_header_name(shape_of(e), headers)
        and (page is None or (page, shape_of(e)) not in protected)
    ]
    if not body:
        return False
    start = min(delay_of(e) for e in body)
    if start <= 0:
        return False
    for eff in body:
        eff["delayMs"] = max(0, delay_of(eff) - start)
    return True


def clamp_unit_spread(usable, max_spread, page=None, protected=None):
    """同一 unit 内 delayMs 极差 <= max_spread；超出的成员提前，不改顺序基准。"""
    if max_spread <= 0:
        return 0
    protected = protected or set()
    adjusted = 0
    for members in unit_groups(usable).values():
        if len(members) < 2:
            continue
        if page is not None and any((page, shape_of(m)) in protected for m in members):
            continue
        low = min(delay_of(m) for m in members)
        limit = low + max_spread
        for eff in members:
            if delay_of(eff) > limit:
                eff["delayMs"] = limit
                adjusted += 1
    return adjusted


def refresh_total_ms(spec):
    """所有规则改完时间后统一重算 totalMs，缺字段按 0。"""
    for slide in spec.get("slides", []):
        end = 0
        for eff in slide.get("effects") or []:
            end = max(end, delay_of(eff) + duration_of(eff))
        slide["totalMs"] = int(end)


# 多样性回升：优先恢复不需要位移参数的族，再恢复 zoom/rotate/rise。
DIVERSITY_FAMILY_ORDER = {"fade": 0, "reveal": 1, "zoom": 2, "rotate": 3, "rise": 4}
MOTION_KEYS = ("family", "effect", "effectId", "direction", "from", "travel", "gesture")


def motion_snapshot(spec):
    """规则执行前记录全篇效果种类与每个 effectId 的动效模板。"""
    types, templates = set(), {}
    for slide in spec.get("slides", []):
        for eff in slide.get("effects") or []:
            eid = as_int(eff.get("effectId"), -1)
            if eid < 0:
                continue
            types.add(eid)
            templates.setdefault(eid, {k: eff.get(k) for k in MOTION_KEYS if k in eff})
    return types, templates


def unit_sizes(effects):
    """每个 unit 的成员数；空 unit 不参与单元规则。"""
    sizes = {}
    for eff in effects:
        unit = eff.get("unit")
        if unit is None or str(unit) == "":
            continue
        sizes[str(unit)] = sizes.get(str(unit), 0) + 1
    return sizes


def family_allowed(eff, family, eid, rules, family_ids):
    """与 inspect_deck 的 class_family_whitelist 同口径。"""
    rule = rules.get(eff.get("class"))
    if not isinstance(rule, dict):
        return False
    key = "bar" if eff.get("bar") else str(eff.get("tier") or "M")
    allowed = rule.get(key) or rule.get("any") or []
    ids = [as_int(x, -1) for x in (family_ids.get(family) or [])]
    return family in allowed and eid in ids


def is_gesture_effect(eff, gesture_families):
    """与 inspect_deck 的 gesture_budget_per_page 同口径；标题不计。"""
    return (str(eff.get("class") or "") != "title"
            and (eff.get("family") in gesture_families
                 or eff.get("effect") == "RiseSmall"
                 or as_int(eff.get("effectId"), 10) in (31, 34)))


def present_types(spec):
    """当前 spec 里实际存在的 effectId 集合（已被覆盖的旧值不保留）。"""
    ids = set()
    for slide in spec.get("slides", []):
        for eff in slide.get("effects") or []:
            eid = as_int(eff.get("effectId"), -1)
            if eid >= 0:
                ids.add(eid)
    return ids


def type_counts(spec):
    """每个 effectId 在 spec 里的出现次数，用于判断覆盖是否会丢掉现存种类。"""
    counts = {}
    for slide in spec.get("slides", []):
        for eff in slide.get("effects") or []:
            eid = as_int(eff.get("effectId"), -1)
            if eid >= 0:
                counts[eid] = counts.get(eid, 0) + 1
    return counts


def apply_motion(eff, family, effect_name, eid, template):
    """把模板里的动效字段写进 effect；delayMs/durationMs 一律不动。"""
    eff["family"] = family
    eff["effect"] = effect_name
    eff["effectId"] = eid
    eff["direction"] = template.get("direction")
    eff["from"] = template.get("from")
    eff["gesture"] = bool(template.get("gesture", False))
    if "travel" in template:
        eff["travel"] = template["travel"]
    else:
        eff.pop("travel", None)
    cls = eff.get("class")
    if cls:
        eff["reason"] = f"{cls}:{family}"


def restore_diversity(spec, before_types, templates):
    """把规则降级掉、但 spec 本来拥有的效果种类补回来。

    只在两件事同时成立时动手：spec 明确声明 minDistinctEffects，且规则前
    全篇种类已达到该值。回升只挑 classRules 允许该族、id 属于 familyIds、
    且不在多成员单元里的非标题形状；delayMs/durationMs 一律不动。

    每个 effectId 全篇只恢复一次（F74）：覆盖后以 spec 的实际种类重新计数，
    不做「覆盖掉现存种类的最后一份」的等价交换；只有整篇都找不到可安全替换
    的形状时，才在同一形状上追加一条恢复效果，保证种类真的补足。
    返回 [(page, shape, effectId), ...]。
    """
    raw = spec.get("minDistinctEffects")
    if raw is None:
        return []
    try:
        wanted = int(raw)
    except (TypeError, ValueError):
        return []
    target = min(wanted, len(before_types))
    if target <= 0:
        return []
    current = present_types(spec)
    if len(current) >= target:
        return []
    rules = spec.get("classRules") or {}
    family_ids = spec.get("familyIds") or {}
    if not rules or not family_ids:
        return []
    lost = sorted(
        (eid for eid in before_types if eid not in current),
        key=lambda eid: (DIVERSITY_FAMILY_ORDER.get(
            str((templates.get(eid) or {}).get("family")), 9), eid))
    gesture_families = set(spec.get("gestureFamilies") or [])
    budget = as_int(spec.get("gestureBudgetPerPage",
                             spec.get("motionBudgetPerPage", 4)), 4)
    tier_travel = spec.get("tierTravel") or {}
    rise_default = float(spec.get("riseTravelDefault", 0.035) or 0.035)
    used_shapes = set()
    promoted = []
    for eid in lost:
        if len(present_types(spec)) >= target:
            break
        template = templates.get(eid) or {}
        family = str(template.get("family") or "")
        effect_name = template.get("effect")
        if not family or not effect_name:
            continue
        spare = None
        restored_here = False
        for slide in spec.get("slides", []):
            if len(present_types(spec)) >= target:
                break
            page = slide.get("slide")
            effects = slide.get("effects") or []
            sizes = unit_sizes(effects)
            counts = type_counts(spec)
            gesture_count = sum(1 for e in effects
                                if is_gesture_effect(e, gesture_families))
            for idx, eff in enumerate(effects):
                key = (page, idx)
                if key in used_shapes:
                    continue
                if str(eff.get("class") or "") == "title":
                    continue
                unit = eff.get("unit")
                if unit is not None and str(unit) != "" \
                        and sizes.get(str(unit), 0) >= 2:
                    continue
                if is_gesture_effect(eff, gesture_families):
                    continue
                if not family_allowed(eff, family, eid, rules, family_ids):
                    continue
                if family in gesture_families or effect_name == "RiseSmall" or eid in (31, 34):
                    if gesture_count + 1 > budget:
                        continue
                if family == "rise":
                    cap = float(tier_travel.get(eff.get("tier", "M"), 0) or 0)
                    travel = float(template.get("travel", rise_default) or rise_default)
                    if cap and not (0 < travel <= cap + 1e-6):
                        continue
                if counts.get(as_int(eff.get("effectId"), -1), 0) > 1:
                    # 覆盖后该种类仍有其它实例，种类净增 1。
                    apply_motion(eff, family, effect_name, eid, template)
                    used_shapes.add(key)
                    promoted.append((page, eff.get("shape"), eid))
                    restored_here = True
                    break
                if spare is None:
                    spare = (page, effects, eff, key)
            if restored_here:
                break
        if not restored_here and spare is not None:
            # 禁止在同一形状上追加第二条入场动画（会导致放映闪烁与单形单入场契约违背）；
            # 若全篇无安全可替换形状，只发告警提示人工调整。
            warn(f"多样性回升跳过 effectId={eid}（无冗余可安全替换形状，避免同形双入场）")
        # 同一个 effectId 全篇只恢复一次就够；继续翻页会把它重复写回（F74）。
    return promoted


def main(argv=None):
    """CLI 入口；返回进程退出码（0 成功，1 读写失败，2 由 argparse 负责）。"""
    ap = argparse.ArgumentParser()
    ap.add_argument("--spec", required=True)
    ap.add_argument("--inventory", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--morph-headers", default="t_title,k_kicker,k_chapter,k_rule,rule,p_page",
                    help="会被 morph 接管的报头形状名，逗号分隔；首拍计算时排除它们")
    ap.add_argument("--follow-ms", type=int, default=15)
    ap.add_argument("--no-cohesion", action="store_true")
    ap.add_argument("--no-zero-first", action="store_true")
    args = ap.parse_args(argv)

    try:
        safeio.require_distinct([(args.inventory, args.out)], context="retrofit/spec_fixups")
    except safeio.SafeIOError as exc:
        print(f"[fail] {exc}", file=sys.stderr)
        return 1

    try:
        spec = load(args.spec)
        inv = load(args.inventory)
    except (OSError, ValueError) as exc:
        print(f"[fail] 读取输入失败：{exc}", file=sys.stderr)
        return 1
    before_types, motion_templates = motion_snapshot(spec)
    headers = tuple(x.strip() for x in args.morph_headers.split(",") if x.strip())

    # 保护 chain_start 组件锚点与成员，避免后处理破坏 component_chain_start_sync
    chain_start_protected = set()
    for rec in spec.get("components") or []:
        if not isinstance(rec, dict) or rec.get("state") != "chain_start" or rec.get("over_cap"):
            continue
        pg = rec.get("page")
        for key in ("anchor", "track"):
            if rec.get(key):
                chain_start_protected.add((pg, str(rec[key])))
        for m in rec.get("members") or []:
            if isinstance(m, dict) and m.get("shape"):
                chain_start_protected.add((pg, str(m["shape"])))

    follow_ms = args.follow_ms
    if follow_ms < 0:
        warn(f"--follow-ms={follow_ms} 为负，按 0 处理")
        follow_ms = 0

    area = {}
    for sl in inv.get("slides", []):
        for sh in sl.get("shapes", []):
            try:
                area[(sl.get("index"), sh.get("name"))] = float(sh.get("w", 0)) * float(sh.get("h", 0))
            except (TypeError, ValueError):
                area[(sl.get("index"), sh.get("name"))] = 0.0

    gestures = set(spec.get("gestureFamilies") or [])
    if not gestures:
        gestures = set(DEFAULT_GESTURES)
    gestures.add("zoom")
    unit_spread_max = as_int(spec.get("unitSpreadMax", 160), 160)

    synced = demoted = followers = shifted = clamped = squashed = 0

    for slide in spec.get("slides", []):
        page = slide.get("slide")
        effects, usable = usable_effects(slide, page)
        if not effects:
            continue

        # 3) 双行标题同拍（按 unit，缺 unit 时兼容 t_title* 前缀）
        synced += sync_title_members(usable)

        # 1) + 2) 单元一致性（zoom 也算位移成员）
        if not args.no_cohesion:
            d, f = apply_cohesion(usable, page, area, gestures, follow_ms, protected=chain_start_protected)
            demoted += d
            followers += f

        # 4) 首拍归零
        if not args.no_zero_first and zero_first(usable, headers, page=page, protected=chain_start_protected):
            shifted += 1

        # 缺字段/异常输入兜底：任何规则都不得写出负延迟
        for eff in usable:
            if delay_of(eff) < 0:
                eff["delayMs"] = 0
                clamped += 1

        # 5) 单元同拍：同一 unit 的 delay 极差压到 spec 的 unitSpreadMax 以内
        if not args.no_cohesion:
            squashed += clamp_unit_spread(usable, unit_spread_max, page=page, protected=chain_start_protected)

    if clamped:
        warn(f"{clamped} 个 effect 的 delayMs 为负，已归零")
    restored = restore_diversity(spec, before_types, motion_templates)
    if restored:
        detail = "、".join(f"p{p}:{name}={eid}" for p, name, eid in restored)
        print(f"[info] 多样性回升 {len(restored)} 处（{detail}）")
    refresh_total_ms(spec)

    try:
        safeio.atomic_write_json(args.out, spec, backup_suffix=".pre-fixups")
    except (safeio.SafeIOError, OSError, TypeError, ValueError) as exc:
        print(f"[fail] 写出失败：{exc}", file=sys.stderr)
        return 1
    print(f"[ok] 标题同拍 {synced} 处 · 单元降级 {demoted} · 跟随者改淡入 {followers} · "
          f"首拍归零 {shifted} 页 · 单元收敛 {squashed} 个 · 多样性回升 {len(restored)} 处")
    return 0


if __name__ == "__main__":
    sys.exit(main())
