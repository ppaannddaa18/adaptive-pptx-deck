"""按组件语义与版式节拍生成逐形状动效规格。

输入 build/deck_shapes.json（build_deck 产出）+ motion profile + choreography；
输出 anim_spec.json，交给 motion_apply 写入。全部效果 With Previous，无点击。

两种模式：
  --choreo auto（默认）：组件分类 → 逻辑单元 → 版式节拍 → 选效果 → 全局平衡；
  --choreo off：旧的按角色映射，保留作为回滚与回归基线。
"""
from __future__ import annotations

import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import safeio
import semantics
import units

SKILL_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
MOTION_DIR = os.path.join(SKILL_ROOT, "assets", "motion")
CHOREO_PATH = os.path.join(MOTION_DIR, "choreography.json")

VALID_IDS = {1, 2, 9, 10, 12, 16, 17, 22, 23, 30, 31, 34}
DIRECTIONAL = {2, 12, 16, 17, 22}
DISPLACEMENT = {2, 30, 31, 34}

EFFECT_NAMES = {
    1: "Appear", 2: "Fly", 9: "Dissolve", 10: "Fade", 12: "Peek", 16: "Split",
    17: "Stretch", 22: "Wipe", 23: "Zoom", 30: "Float", 31: "GrowAndTurn", 34: "RiseUp",
}
EFFECT_IDS = {name: eid for eid, name in EFFECT_NAMES.items()}
EFFECT_IDS["RiseSmall"] = 34


def load_json(path):
    with open(path, "r", encoding="utf-8") as fh:
        return json.load(fh)


def load_profile(name_or_path):
    if not name_or_path:
        name_or_path = "restrained"
    separators = [os.sep] + ([os.altsep] if os.altsep else [])
    text = str(name_or_path)
    if any(sep and sep in text for sep in separators) or text.endswith(".json"):
        path = text
        if not os.path.exists(path) and not text.lower().endswith(".json") and os.path.exists(path + ".json"):
            path = path + ".json"
        return load_json(path)
    return load_json(os.path.join(MOTION_DIR, text + ".json"))


def load_choreography(path=None):
    return load_json(path or CHOREO_PATH)


def _normalized_inventory(inventory):
    """契约 §1.2：拿到 inventory 的第一件事就是单位规范化。

    ``units.normalize_inventory`` 把几何统一成英寸、area 统一成无量纲比例，
    后续所有分档、组件判定、排序都只用它的返回值，杜绝 pt/in 混算（F49/F50）。

    ``allow_page_infer`` 只对「手工 inventory」开放：没有 ``producer`` 声明的
    输入才允许用形状外接范围兜底页面积；生产入口（build_deck / retrofit/inventory）
    缺页面尺寸直接 ``UnitsError``（契约 §1.2 第 6 条）。
    已经规范化的结果直接返回，避免二次舍入。
    """
    if not isinstance(inventory, dict):
        raise units.UnitsError("inventory 必须是 JSON 对象（dict）")
    if inventory.get("geometryUnit") == "in" and "pageAreaIn2" in inventory:
        return inventory
    return units.normalize_inventory(
        inventory, allow_page_infer=not inventory.get("producer"))


# ---------------------------------------------------------------- legacy

def _build_legacy(inventory, profile, overrides=None, cap_override=None, order=None,
                  cfg=None):
    """旧的按角色映射，保留作为回滚与回归基线。

    排序只用到坐标大小关系：统一换成英寸后，pt/in 等价编码给出同一顺序
    （0.1 精度下的并列可能合并）。两处差异都是契约要求的：
      - 坐标先经 ``units.normalize_inventory`` 换成英寸（§1.2，F49/F50）；
      - overrides（F52）改到排序/压缩之后才应用，与 auto 同口径：
        改 effect 必须同步 effectId，delayMs 不再被节拍覆盖。
    """
    cfg = cfg or {}
    roles = profile.get("roles", {})
    skip = set(profile.get("skip", []))
    stagger = int(profile.get("stagger_ms", 55))
    cap = int(cap_override or profile.get("page_cap_ms", 2600))
    max_effect = int(profile.get("max_effect_ms", 800))
    overrides = overrides or {}
    order = order or profile.get("order", "page")
    if order not in ("page", "role"):
        raise SystemExit(f"未知的 --order：{order}（只能是 page 或 role）")
    static_limit = float(profile.get("static_ratio_max", 0.35))

    slides_out = []
    for slide in inventory.get("slides", []):
        index = int(slide["index"])
        groups = {}
        unknown = {}
        static = []
        seen = set()
        for shape in slide.get("shapes", []):
            name = shape.get("name", "")
            if name in seen:
                print(f"[warn] 第 {index} 页有重名形状：{name}；只会动画其中一个")
            seen.add(name)
            role = shape.get("role")
            if role in skip:
                static.append({"shape": name, "role": role, "reason": "skip"})
                continue
            if role not in roles:
                unknown.setdefault(role, []).append(name)
                static.append({"shape": name, "role": role, "reason": "unknown"})
                continue
            groups.setdefault(role, []).append(shape)
        if unknown:
            summary = ", ".join(f"{role}×{len(names)}" for role, names in unknown.items())
            print(f"[warn] 第 {index} 页有未参与动画的角色：{summary}")

        total_shapes = len(slide.get("shapes", []))
        if total_shapes and len(static) / total_shapes > static_limit:
            print(f"[warn] 第 {index} 页有 {len(static)}/{total_shapes} 个形状不参与动画"
                  f"（上限 {static_limit:.0%}）：{'、'.join(s['shape'] for s in static[:6])}")

        effects = []
        for role, role_spec in roles.items():
            items = groups.get(role, [])
            items.sort(key=lambda s: (round(float(s.get("y", 0)), 1), round(float(s.get("x", 0)), 1)))
            for i, shape in enumerate(items):
                duration = min(int(role_spec.get("duration", 400)), max_effect)
                item = {
                    "shape": shape["name"],
                    "role": role,
                    "effect": role_spec.get("effect", "Fade"),
                    "effectId": int(role_spec.get("id", 10)),
                    "durationMs": duration,
                    "delayMs": int(role_spec.get("delay", 0)) + i * stagger,
                    "direction": role_spec.get("direction"),
                }
                key = f"{index}:{shape['name']}"
                if item["effectId"] not in VALID_IDS:
                    raise SystemExit(f"非法效果 id {item['effectId']}（{key}）")
                effects.append(item)

        if order == "page" and effects:
            pos = {}
            for shape in slide.get("shapes", []):
                pos.setdefault(shape.get("name", ""),
                               (float(shape.get("y", 0)), float(shape.get("x", 0))))
            effects.sort(key=lambda e: pos.get(e["shape"], (9e9, 9e9)))
            for i, eff in enumerate(effects):
                eff["delayMs"] = i * stagger

        effects.sort(key=lambda e: (e["delayMs"], e["shape"]))
        max_end = max((e["delayMs"] + e["durationMs"] for e in effects), default=0)
        if max_end > cap and effects:
            max_dur = max(e["durationMs"] for e in effects)
            limit = max(0, cap - max_dur)
            max_delay = max(e["delayMs"] for e in effects)
            if max_delay > limit and max_delay > 0:
                factor = limit / float(max_delay)
                for e in effects:
                    e["delayMs"] = int(round(e["delayMs"] * factor / 10.0) * 10)
            max_end = max(e["delayMs"] + e["durationMs"] for e in effects)
            if max_end > cap:
                overflow = max_end - cap
                for e in effects:
                    e["durationMs"] = max(120, e["durationMs"] - overflow)

        # F52：override 放在排序与压缩之后，与 auto 的 _apply_overrides 完全同一口径。
        # 这样 effect 改动会同步 effectId，delayMs 也不会再被整页排序覆盖。
        _apply_overrides(effects, index, overrides, max_effect, cfg)
        max_end = max((e["delayMs"] + e["durationMs"] for e in effects), default=0)
        if max_end > cap and effects:
            print(f"[warn] 第 {index} 页 override 后总时长 {max_end}ms 超过上限 {cap}ms")
        effects.sort(key=lambda e: (e["delayMs"], e["shape"]))

        slides_out.append({
            "slide": index,
            "totalMs": max((e["delayMs"] + e["durationMs"] for e in effects), default=0),
            "shapeCount": total_shapes,
            "allowedStatic": static,
            "effects": effects,
        })

    return {
        "profile": profile.get("name", "custom"),
        "order": order,
        "staticRatioMax": static_limit,
        "pageCapMs": cap,
        "maxEffectMs": max_effect,
        "minDistinctEffects": int(profile.get("min_distinct_effects", 5)),
        "minDistinctPerPage": int(profile.get("min_distinct_per_page", 3)),
        "slides": slides_out,
    }


# ---------------------------------------------------------------- choreography

def _beat_index(shape, beats):
    """先按名字/组件精确匹配，再按组件类兜底；都不中则落在最后一拍。"""
    for i, beat in enumerate(beats):
        if shape["name"] in beat.get("names", []):
            return i
        if shape["comp"] in beat.get("comps", []):
            return i
    for i, beat in enumerate(beats):
        if shape["class"] in beat.get("classes", []):
            return i
    return max(0, len(beats) - 1)


def _intra_rank(shape, order):
    for i, key in enumerate(order):
        if key in (shape["comp"], shape["class"]):
            return i
    return len(order)


def _unit_number(unit):
    if isinstance(unit, tuple):
        return 0
    digits = "".join(ch for ch in str(unit) if ch.isdigit())
    return int(digits) if digits else 0


def _sort_units(units, unit_keys, mode, positions):
    def anchor(unit_key):
        members = units[unit_key]
        xs = [positions[s["name"]][0] for s in members if s["name"] in positions]
        ys = [positions[s["name"]][1] for s in members if s["name"] in positions]
        return (min(ys) if ys else 0.0, min(xs) if xs else 0.0)

    if mode == "idx":
        return sorted(unit_keys, key=lambda u: (_unit_number(u), anchor(u)))
    if mode == "lr":
        return sorted(unit_keys, key=lambda u: (anchor(u)[1], anchor(u)[0]))
    return sorted(unit_keys, key=lambda u: anchor(u))


def _pick_candidate(candidates, shape, cfg, used_motion, budget, page_promote, variant):
    cls = shape["class"]
    banned = set(cfg.get("banned_effects", []))
    no_motion = set(cfg.get("no_motion_classes", []))
    displacement = set(cfg.get("displacement_effects", list(DISPLACEMENT)))
    start = (variant + page_promote) if cls in set(cfg.get("variant_classes", [])) else 0
    for k in range(len(candidates)):
        cand = candidates[(start + k) % len(candidates)]
        eid = int(cand.get("id", 10))
        if eid in banned:
            continue
        is_motion = cand.get("effect") == "RiseSmall" or eid in displacement
        if cls in no_motion and is_motion:
            continue
        if is_motion and used_motion >= budget:
            continue
        return cand, is_motion
    fallback = {"effect": "Fade", "id": 10, "duration": 300}
    return fallback, False


def _resolve_from(shape, effect, cfg):
    if int(effect.get("id", 10)) not in DIRECTIONAL:
        return None
    direction = effect.get("from")
    if direction in (None, "auto"):
        direction = cfg.get("direction_defaults", {}).get(shape["class"], "left")
        if direction == "auto":
            direction = "left" if float(shape.get("w", 0)) >= float(shape.get("h", 0)) else "top"
    # compare 的左右两列镜像：左列从左进，右列从右进
    col = shape.get("col")
    if shape["class"] == "body" and col is not None:
        direction = "left" if int(col) == 0 else "right"
    return direction


def _direction_int(effect_name, from_dir, cfg):
    table = cfg.get("direction_ints", {}).get(effect_name, {})
    return table.get(from_dir)


# ---------------------------------------------------------------- v2 selection

CONTENT_CLASSES = {"container", "takeaway", "body", "emphasis", "marker", "media"}


def _page_area(inventory):
    """页面积（英寸²）。

    契约 §1.3：只认 ``units.normalize_inventory`` 给出的 ``pageAreaIn2``，
    不再用 ``widthPt × heightPt``（pt²）当分母（F49/F50）。
    """
    area = inventory.get("pageAreaIn2")
    if area is None:
        raise units.UnitsError(
            "inventory 未按契约 §1.2 规范化（缺少 pageAreaIn2）："
            "请先调用 units.normalize_inventory")
    area = float(area)
    if not area > 0:
        raise units.UnitsError(f"inventory.pageAreaIn2 必须为正：{area!r}")
    return area


def _shape_features(shape, page_area, cfg):
    """面积分档 + 条形判定。面积按页面积比例，缺 area 时按英寸几何重算。"""
    width = float(shape.get("w") or 0)
    height = float(shape.get("h") or 0)
    area = float(shape.get("area") or 0)
    if not area and width and height:
        # 只在规范化结果上执行：几何是英寸、page_area 是英寸²，比例为无量纲（F50）。
        area = units.area_ratio(width, height, page_area)
    shape["area"] = area
    shape["aspect"] = (width / height) if height else 0.0
    bands = cfg.get("tier_bands", {})
    small_max = float(bands.get("small_max", 0.03))
    large_min = float(bands.get("large_min", 0.12))
    shape["tier"] = "S" if area < small_max else ("M" if area < large_min else "L")
    shape["bar"] = bool(
        shape["class"] in set(bands.get("bar_classes", []))
        and shape["comp"] not in set(bands.get("decorative_comps", []))
        and shape["aspect"] >= float(bands.get("bar_min_aspect", 6.0))
        and area >= float(bands.get("bar_min_area", 0.02))
    )
    return shape


def _family_ids(cfg):
    return {name: [int(c.get("id", 10)) for c in cands]
            for name, cands in (cfg.get("families") or {}).items()}


def _family_for_id(cfg, effect_id):
    for name, ids in _family_ids(cfg).items():
        if int(effect_id) in ids:
            return name
    return None


def _allowed_families(shape, cfg, profile_cfg):
    rules = (cfg.get("class_rules") or {}).get(shape["class"]) or {}
    key = "bar" if shape.get("bar") else shape.get("tier", "M")
    families = rules.get(key) or rules.get("any") or ["fade"]
    enabled = set(profile_cfg.get("families") or cfg.get("families") or [])
    picked = [f for f in families if f in enabled]
    return picked or ["fade"]


def _family_candidate(cfg, family, variant_index):
    variants = (cfg.get("families") or {}).get(family) \
        or [{"effect": "Fade", "id": 10, "duration": 300}]
    return dict(variants[variant_index % len(variants)])


def _common_allowed_families(members, cfg, profile_cfg):
    """组内成员共同允许的效果族。

    同一 (class, comp) 组可能混有不同尺寸档位的成员：大卡只允许 fade，
    小卡允许 fade/reveal。族是按组分配的，必须取交集，否则大卡会跟着
    小卡变成 reveal，违反 class_family_whitelist。
    """
    first = _allowed_families(members[0], cfg, profile_cfg)
    common = set(first)
    for member in members[1:]:
        common &= set(_allowed_families(member, cfg, profile_cfg))
    picked = [family for family in first if family in common]
    return picked or first


def _decide_page_v2(shapes, archetype, page_index, variant, state, cfg, profile_cfg,
                    budget, page_area, round_index, max_effect):
    """v2 选效果：先给单元领头定族，再给其余兄弟组定族。

    返回 (decisions, unit_intra)。decisions: 形状名 -> 候选/族/档位。
    只做确定性打分，没有随机数；round_index 用于多样性重排时改变同分轮换。
    """
    gesture_families = set(cfg.get("gesture_families", []))
    gesture_free = set(cfg.get("gesture_free_classes", []))
    for shape in shapes:
        _shape_features(shape, page_area, cfg)

    units = {}
    for shape in shapes:
        key = shape["unit"] if shape["unit"] is not None else ("solo", shape["name"])
        units.setdefault(key, []).append(shape)

    groups = {}
    for shape in shapes:
        groups.setdefault((shape["class"], shape["comp"]), []).append(shape)

    unit_leader = {}
    for unit_key, members in units.items():
        leader = max(members, key=lambda s: (s["area"], -s.get("seq", 0)))
        unit_leader[unit_key] = (leader["class"], leader["comp"])

    order = []
    for unit_key in units:
        key = unit_leader[unit_key]
        if key not in order:
            order.append(key)
    for key in groups:
        if key not in order:
            order.append(key)

    decisions = {}
    unit_intra = {}
    chosen = {}
    page_families = set()
    gestures_used = 0
    target = profile_cfg.get("share_target") or {}
    rise_travel = float(cfg.get("rise_travel", 0.035))

    for group_order, key in enumerate(order):
        members = groups[key]
        cls = members[0]["class"]

        if cls == "title":
            cand = {"effect": "RiseSmall", "id": 34, "duration": 440,
                    "travel": rise_travel}
            for shape in members:
                decisions[shape["name"]] = {
                    "candidate": dict(cand), "family": "rise", "gesture": False,
                    "tier": shape["tier"], "bar": shape["bar"],
                }
            chosen[key] = "rise"
            state["counts"]["rise"] = state["counts"].get("rise", 0) + len(members)
            state["total"] = state.get("total", 0) + len(members)
            continue

        unit_keys = {s["unit"] if s["unit"] is not None else ("solo", s["name"])
                     for s in members}
        follower = any(
            unit_leader.get(unit_key) in chosen
            and chosen[unit_leader[unit_key]] in gesture_families
            for unit_key in unit_keys
        )

        allowed = _common_allowed_families(members, cfg, profile_cfg)
        if follower and cls not in gesture_free:
            narrowed = [f for f in allowed if f in {"fade", "zoom", "reveal"}]
            allowed = narrowed or ["fade"]
        # 硬预算守卫：若剩余手势配额不足且存在非手势合法族，直接排除手势族，避免软罚分被兜底放行
        if cls not in gesture_free and len(members) + gestures_used > budget:
            non_gesture = [f for f in allowed if f not in gesture_families]
            if non_gesture:
                allowed = non_gesture

        total_so_far = max(1, state.get("total", 0))
        # 首选族优先；同版式重复出现时按 variant 轮换，重排轮次再加偏移
        start = (variant + round_index) % len(allowed)
        best = None
        best_score = None
        scores = []
        for k in range(len(allowed)):
            family = allowed[(start + k) % len(allowed)]
            score = 0
            if state["history"].get((archetype, key)) == family:
                score -= 3
            if family in gesture_families:
                if len(members) + gestures_used > budget:
                    score -= 10
            if family in page_families and cls in CONTENT_CLASSES:
                score -= 2
            if state.get("total"):
                share = state["counts"].get(family, 0) / float(total_so_far)
                if share < float(target.get(family, 1.0)):
                    score += 2 + round_index
            if family == "rotate" and cls != "container":
                score -= 20
            scores.append((family, score))
            if best_score is None or score > best_score:
                best, best_score = family, score
        if os.environ.get("MOTION_DEBUG"):
            print(f"[dbg] p{page_index} r{round_index} {key} "
                  f"allowed={allowed} pick={best} score={best_score} "
                  f"scores={scores} total={state.get('total')} "
                  f"counts={state.get('counts')} target={target} "
                  f"page_fam={sorted(page_families)}")

        # 族内变体按组序错开：同页两组 fade 时一组 Fade、一组 Dissolve，
        # 保证页内 effectId 种类，同时不改变“首选族优先”的选择结果。
        cand = _family_candidate(cfg, best, group_order)
        cand["duration"] = min(int(cand.get("duration", 300)), max_effect)
        if best in gesture_families:
            gestures_used += len(members)
            for unit_key in unit_keys:
                unit_intra[unit_key] = int(cfg.get("follow_intra_ms", 15))

        if cls in CONTENT_CLASSES:
            # 只有内容组件参与“本页已用族”惩罚；页眉/标题的固定族不该压住卡片
            page_families.add(best)
        chosen[key] = best
        state["history"][(archetype, key)] = best
        state["counts"][best] = state["counts"].get(best, 0) + len(members)
        state["total"] = state.get("total", 0) + len(members)
        tier_travel_map = cfg.get("tier_travel") or {}
        for shape in members:
            scand = dict(cand)
            if best == "rise":
                scand["travel"] = float(tier_travel_map.get(shape["tier"], rise_travel))
            decisions[shape["name"]] = {
                "candidate": scand, "family": best,
                "gesture": best in gesture_families,
                "tier": shape["tier"], "bar": shape["bar"],
            }

    return decisions, unit_intra


def _collect_shapes(slide, archetype, roles, skip, static_limit, morph_names=None):
    index = int(slide["index"])
    morph_names = morph_names or set()
    static = []
    seen = set()
    unknown = {}
    shapes = []
    for raw in slide.get("shapes", []):
        name = raw.get("name", "")
        if name in seen:
            print(f"[warn] 第 {index} 页有重名形状：{name}；只会动画其中一个")
            continue
        seen.add(name)
        if name in morph_names:
            # 轨道形状交给 Morph 贯穿，不参与本页节拍：从单元/预算里真正拿掉，
            # 不能只标 static，否则剩余形状的节拍仍按它们占位。
            static.append({"shape": name, "role": "morph", "reason": "morph"})
            continue
        role = raw.get("role")
        if role in skip:
            static.append({"shape": name, "role": role, "reason": "skip"})
            continue
        parsed = semantics.parse_shape(name, archetype)
        # inventory 显式声明的 role/comp 优先于名字推断：手工 inventory 常用
        # 非规范形状名（如 hero_title），只按名字推 class 会落到族白名单外（F51）。
        declared_role = str(role) if role else None
        declared_comp = str(raw["comp"]) if raw.get("comp") else None
        if declared_role or declared_comp:
            role_key = declared_role or parsed["role"]
            comp_key = declared_comp or parsed["comp"]
            parsed["role"] = role_key
            parsed["comp"] = comp_key
            parsed["class"] = semantics.class_of(role_key, comp_key)
            parsed["known"] = (
                parsed["known"]
                or declared_comp is not None
                or (role_key, comp_key) in semantics.CLASS_BY_ROLE_COMP)
        if "unit" in raw and raw.get("unit") is not None:
            parsed["unit"] = raw["unit"]
        parsed["w"] = raw.get("w", 0)
        parsed["h"] = raw.get("h", 0)
        parsed["x"] = raw.get("x", 0)
        parsed["y"] = raw.get("y", 0)
        parsed["area"] = float(raw.get("area") or 0)
        parsed["seq"] = len(shapes)
        if not parsed["known"] and float(raw.get("area") or 0) >= 0.08:
            # 名字解析不了的形状，面积足够大时按容器保护，绝不做位移
            parsed["class"] = "container"
            parsed["known"] = True
        if not parsed["known"] and role not in roles:
            unknown.setdefault(role, []).append(name)
            static.append({"shape": name, "role": role, "reason": "unknown"})
            continue
        shapes.append(parsed)
    if unknown:
        summary = ", ".join(f"{role}×{len(names)}" for role, names in unknown.items())
        print(f"[warn] 第 {index} 页有未参与动画的角色：{summary}")

    total_shapes = len(slide.get("shapes", []))
    if total_shapes and len(static) / total_shapes > static_limit:
        print(f"[warn] 第 {index} 页有 {len(static)}/{total_shapes} 个形状不参与动画"
              f"（上限 {static_limit:.0%}）：{'、'.join(s['shape'] for s in static[:6])}")
    return shapes, static, total_shapes


def _plan_page(slide, archetype, roles, skip, palettes, comp_palettes, cfg, static_limit,
               variant, page_promote, max_effect, decisions=None, unit_intra=None,
               prepared=None, morph_names=None):
    index = int(slide["index"])
    if prepared is None:
        shapes, static, total_shapes = _collect_shapes(
            slide, archetype, roles, skip, static_limit, morph_names=morph_names)
    else:
        shapes, static, total_shapes = prepared

    plan = cfg.get("archetypes", {}).get(archetype) or cfg["archetypes"]["bullets"]
    beats = plan.get("beats", [])
    if not beats:
        raise SystemExit(f"版式 {archetype} 的 beats 为空：请检查 choreography.json")
    intra_order = cfg.get("intra_overrides", {}).get(archetype, cfg.get("intra_order", []))
    default_gap = int(cfg.get("beat_gap_default", 100))
    default_unit_gap = int(cfg.get("unit_gap_default", 90))
    default_intra = int(cfg.get("intra_unit_ms", 30))
    budget = _budget_for(cfg, palettes)

    positions = {s["name"]: (float(s["x"]), float(s["y"])) for s in shapes}
    beat_of = {s["name"]: _beat_index(s, beats) for s in shapes}

    units = {}
    for shape in shapes:
        key = shape["unit"] if shape["unit"] is not None else ("solo", shape["name"])
        units.setdefault(key, []).append(shape)

    unit_beat = {key: min(beat_of[s["name"]] for s in members) for key, members in units.items()}

    used_motion = 0
    effects = []
    cursor = 0
    for bi, beat in enumerate(beats):
        start = cursor + int(beat.get("gap", default_gap))
        beat_units = [k for k in units if unit_beat[k] == bi]
        mode = beat.get("order", "tb")
        ordered = _sort_units(units, beat_units, mode, positions)
        unit_gap = int(beat.get("unit_gap", default_unit_gap))
        intra = int(beat.get("intra", default_intra))
        end_offset = 0
        for pos, unit_key in enumerate(ordered):
            members = units[unit_key]
            # v2 跟随：领头做手势时同单元压到 follow_intra，避免组员散开
            if unit_intra and unit_key in unit_intra:
                intra = int(unit_intra[unit_key])
            else:
                intra = int(beat.get("intra", default_intra))
            ranks = {s["name"]: _intra_rank(s, intra_order) for s in members}
            base_rank = min(ranks.values()) if ranks else 0
            for shape in members:
                if decisions is not None:
                    decision = decisions[shape["name"]]
                    pick, motion = decision["candidate"], decision["gesture"]
                    used_motion += int(motion)
                    reason = f"{shape['class']}:{decision['family']}"
                else:
                    candidates = comp_palettes.get(shape["comp"]) \
                        or palettes.get(shape["class"]) \
                        or [{"effect": "Fade", "id": 10, "duration": 300}]
                    is_title = shape["class"] in set(cfg.get("title_signature_classes", [])) and \
                        archetype not in set(cfg.get("title_signature_exclude_archetypes", []))
                    if is_title:
                        pick, motion = _pick_candidate(candidates, shape, cfg,
                                                       0, 10 ** 6, 0, 0)
                        used_motion += int(motion)
                        reason = "title-signature"
                    else:
                        pick, motion = _pick_candidate(candidates, shape, cfg,
                                                       used_motion, budget, page_promote, variant)
                        used_motion += int(motion)
                        reason = f"{shape['class']}:{pick.get('effect')}"
                        if page_promote:
                            reason += f"+v{page_promote}"
                effect_id = int(pick.get("id", 10))
                if effect_id not in VALID_IDS:
                    raise SystemExit(f"非法效果 id {effect_id}（第 {index} 页 {shape['name']}）")
                duration = min(int(pick.get("duration", 300)), max_effect)
                from_dir = _resolve_from(shape, pick, cfg)
                offset = pos * unit_gap + (ranks[shape["name"]] - base_rank) * intra
                item = {
                    "shape": shape["name"],
                    "role": shape["role"],
                    "class": shape["class"],
                    "unit": shape["unit"],
                    "beat": bi,
                    "effect": pick.get("effect", "Fade"),
                    "effectId": effect_id,
                    "durationMs": duration,
                    "delayMs": start + offset,
                    "direction": _direction_int(pick.get("effect", ""), from_dir, cfg)
                    if from_dir else None,
                    "from": from_dir,
                    "reason": reason,
                }
                if pick.get("effect") == "RiseSmall":
                    item["travel"] = float(pick.get("travel", cfg.get("rise_travel", 0.035)))
                if decisions is not None:
                    decision = decisions[shape["name"]]
                    item["family"] = decision["family"]
                    item["tier"] = decision["tier"]
                    item["bar"] = bool(decision["bar"])
                    item["gesture"] = bool(decision["gesture"])
                effects.append(item)
                end_offset = max(end_offset, offset)
        cursor = start + end_offset

    return shapes, static, effects, total_shapes


def _budget_for(cfg, palettes):
    profiles_cfg = cfg.get("profiles") or {}
    for name in palettes.get("__names__", []):
        pcfg = profiles_cfg.get(name)
        if isinstance(pcfg, dict) and pcfg.get("gesture_budget") is not None:
            return int(pcfg["gesture_budget"])
    budgets = cfg.get("motion_budget_per_page", {})
    if isinstance(budgets, dict):
        for name in palettes.get("__names__", []):
            if name in budgets:
                return int(budgets[name])
        return int(budgets.get("restrained", 2))
    return int(budgets)


def _compress(effects, cap, min_effect):
    if cap <= 0:
        raise SystemExit("page_cap_ms 必须为正数")
    for _ in range(6):
        if not effects:
            return effects
        max_dur = max(e["durationMs"] for e in effects)
        max_end = max(e["delayMs"] + e["durationMs"] for e in effects)
        if max_end <= cap:
            return effects
        limit = max(0, cap - max_dur)
        max_delay = max(e["delayMs"] for e in effects)
        if max_delay > limit and max_delay > 0:
            factor = limit / float(max_delay)
            for e in effects:
                e["delayMs"] = max(0, int(e["delayMs"] * factor / 10.0) * 10)
            continue
        overflow = max_end - cap
        for e in effects:
            e["durationMs"] = max(min_effect, e["durationMs"] - overflow)

    # 兜底硬保证：延迟和时长仍超上限时按同一比例整体缩放
    max_end = max(e["delayMs"] + e["durationMs"] for e in effects)
    if max_end > cap:
        factor = cap / float(max_end)
        for e in effects:
            e["delayMs"] = max(0, int(e["delayMs"] * factor))
            e["durationMs"] = max(1, int(e["durationMs"] * factor))
    return effects


def _apply_overrides(effects, index, overrides, max_effect, cfg):
    if not overrides:
        return
    for item in effects:
        key = f"{index}:{item['shape']}"
        patch = overrides.get(key) or overrides.get(item["shape"])
        if not patch:
            continue
        if "effect" in patch:
            name = patch["effect"]
            if name not in EFFECT_IDS:
                raise SystemExit(f"未知效果名 {name!r}（{key}）；可用：{', '.join(sorted(EFFECT_IDS))}")
            item["effect"] = name
            if "effectId" not in patch:
                item["effectId"] = EFFECT_IDS[name]
        if "effectId" in patch:
            eid = int(patch["effectId"])
            if "effect" in patch and EFFECT_IDS[item["effect"]] != eid:
                raise SystemExit(f"{key} 的 effect={item['effect']} 与 effectId={eid} 不一致")
            if "effect" not in patch and not (eid == 34 and item.get("effect") == "RiseSmall"):
                item["effect"] = EFFECT_NAMES.get(eid, item["effect"])
            item["effectId"] = eid
        if "durationMs" in patch:
            item["durationMs"] = min(max(0, int(patch["durationMs"])), max_effect)
        if "delayMs" in patch:
            item["delayMs"] = max(0, int(patch["delayMs"]))
        if "from" in patch:
            item["from"] = patch["from"]
        if "travel" in patch:
            item["travel"] = float(patch["travel"])
        if "from" in patch or "effect" in patch or "effectId" in patch:
            item["direction"] = (_direction_int(item["effect"], item.get("from"), cfg)
                                 if item.get("from") else None)
        if "direction" in patch:
            item["direction"] = int(patch["direction"])
        if item["effect"] != "RiseSmall":
            item.pop("travel", None)
        if "family" in item:
            # v2：override 改写了效果，族与手势标记必须跟着改，否则校验会看到不一致
            item["override"] = True
            family = _family_for_id(cfg, item["effectId"])
            if family:
                item["family"] = family
                item["gesture"] = family in set(cfg.get("gesture_families", []))
        if item["effectId"] not in VALID_IDS:
            raise SystemExit(f"非法效果 id {item['effectId']}（{key}）")


def _morph_targets(plan):
    """{(slide, 成员原名)} 与 {轨道名: {slide: 成员原名}}。

    C-lite 只按 (slide, name) 精确排除：同页的 t_title2 不是 t_title 的成员，
    仍然正常参与动画。
    """
    targets = set()
    by_track = {}
    for track in plan.get("tracks", []):
        name = track.get("name")
        for page, member in (track.get("members") or {}).items():
            targets.add((int(page), str(member)))
            by_track.setdefault(name, {})[int(page)] = str(member)
    return targets, by_track


def _morph_static_entries(plan, page_no, all_names, morph_only):
    """一页的 Morph 静态授权：轨道成员、静态形状与（可选的）整页静态。

    page_no 是页号，all_names 是该页 inventory 里的全部形状名；两者分开传，
    避免把 spec 的 slide 字典误当页号查 track.members。
    """
    entries = []
    declared = set()
    for track in plan.get("tracks", []):
        member = (track.get("members") or {}).get(str(page_no))
        if member and member not in declared:
            entries.append({"shape": str(member), "role": "morph", "reason": "morph"})
            declared.add(str(member))
    for name in plan.get("static_shapes", []):
        if name not in declared:
            entries.append({"shape": str(name), "role": "morph", "reason": "morph"})
            declared.add(str(name))
    if morph_only:
        # --no-anim：没有入场动画，所有非轨道形状都必须在 spec 里显式登记为
        # “本模式不排动画”，用独立 reason 与 Morph 接管区分开，便于审计。
        for name in all_names:
            if name not in declared:
                entries.append({"shape": name, "role": "morph-only",
                                "reason": "morph-only"})
                declared.add(name)
    return entries


def _morph_chain_entries(plan, page, cfg, model):
    """把 add_entrances 的轨道名映射回本页成员原名，生成唯一的链起点入场。"""
    by_track = {}
    for track in plan.get("tracks", []):
        member = (track.get("members") or {}).get(str(page))
        if member:
            by_track[track.get("name")] = str(member)
    effects = []
    seen = set()
    for item in plan.get("add_entrances", []):
        if int(item["slide"]) != page:
            continue
        key = (int(item["slide"]), str(item["shape"]))
        if key in seen:
            print(f"[warn] 重复的链起点计划已忽略：p{page} {item['shape']}")
            continue
        seen.add(key)
        member = by_track.get(str(item["shape"]))
        if not member:
            print(f"[warn] 第 {page} 页链起点轨道 {item['shape']} 找不到成员")
            continue
        eid = int(item["effectId"])
        entry = {
            "shape": member,
            "role": "morph-entry",
            "class": "morph",
            "unit": None,
            "beat": 0,
            "effect": EFFECT_NAMES.get(eid, f"Effect{eid}"),
            "effectId": eid,
            "durationMs": int(item["durationMs"]),
            "delayMs": int(item["delayMs"]),
            "direction": item.get("direction"),
            "reason": "morph:chain-entry（链起点只补一次）",
        }
        if model == "v2":
            family = _family_for_id(cfg, eid)
            if family:
                entry["family"] = family
            entry["gesture"] = False
            entry["override"] = True
        effects.append(entry)
    return effects


def _compact_gesture_units(slides_out, cfg):
    """C-lite 排除轨道成员后，把仍有手势的单元重新压回同拍窗口。

    轨道班长被拿走后，原本的「底板 + 跟随者」面积/节拍关系会变：
    剩余成员可能仍在同一 unit，但延迟差超过 followWindowMs。这里只对
    含手势成员的 unit 做压缩，保持成员相对顺序，不动无手势单元。
    """
    gestures = set(cfg.get("gesture_families", []))
    window = int(cfg.get("follow_window_ms", 80))
    intra = int(cfg.get("follow_intra_ms", 15))
    changed = 0
    for out in slides_out:
        effects = out.get("effects") or []
        units = {}
        for eff in effects:
            unit = eff.get("unit")
            if unit is None or isinstance(unit, (list, dict)):
                continue
            units.setdefault(str(unit), []).append(eff)
        for members in units.values():
            if len(members) < 2:
                continue
            has_gesture = any(
                m.get("family") in gestures
                or m.get("effect") == "RiseSmall"
                or int(m.get("effectId", 10)) in (31, 34)
                for m in members)
            if not has_gesture:
                continue
            delays = [int(m.get("delayMs", 0)) for m in members]
            if max(delays) - min(delays) <= window:
                continue
            ordered = sorted(members, key=lambda m: (
                int(m.get("delayMs", 0)), str(m.get("shape"))))
            base = min(delays)
            for i, member in enumerate(ordered):
                new_delay = base + min(i * intra, window)
                if int(member.get("delayMs", 0)) != new_delay:
                    member["delayMs"] = new_delay
                    changed += 1
        effects.sort(key=lambda e: (int(e.get("delayMs", 0)), str(e.get("shape"))))
        out["totalMs"] = max(
            (int(e.get("delayMs", 0)) + int(e.get("durationMs", 0))
             for e in effects), default=0)
    if changed:
        print(f"[ok] 手势单元同拍压缩 {changed} 个成员")


def _apply_morph_plan(slides_out, plan, cfg, model, inventory, morph_only=False):
    """把 Morph 轨道语义写进 spec：morphSlides、allowedStatic、链起点。

    effects 只保留非轨道形状；轨道形状不进节拍，唯一例外是链起点入场。
    """
    if plan.get("noop") or not plan.get("slides"):
        if morph_only:
            # 单页/空计划也要给 --no-anim 一个可验收的零效果 spec：
            # 没有 morphSlides，但每个真实形状都显式登记为 morph-only，
            # 覆盖率与 static_ratio 才能按同一口径检查。
            by_index = {int(slide["slide"]): slide for slide in slides_out}
            all_names = {int(page["index"]): [str(sh.get("name"))
                                              for sh in page.get("shapes", [])]
                         for page in inventory.get("slides", [])}
            for page, out in by_index.items():
                out["effects"] = []
                out["allowedStatic"] = [
                    {"shape": name, "role": "morph-only", "reason": "morph-only"}
                    for name in all_names.get(page, [])
                ]
                out["totalMs"] = 0
        return
    by_index = {int(slide["slide"]): slide for slide in slides_out}
    all_names = {int(page["index"]): [str(sh.get("name")) for sh in page.get("shapes", [])]
                 for page in inventory.get("slides", [])}
    for page, out in by_index.items():
        static = out.get("allowedStatic")
        if not isinstance(static, list):
            static = []
            out["allowedStatic"] = static
        declared = {e.get("shape") for e in static}
        for entry in _morph_static_entries(plan, page, all_names.get(page, []),
                                           morph_only):
            if entry["shape"] not in declared:
                static.append(entry)
                declared.add(entry["shape"])
        if not morph_only:
            chain = _morph_chain_entries(plan, page, cfg, model)
            if chain:
                chain_shapes = {c["shape"] for c in chain}
                out["effects"] = [e for e in out["effects"]
                                  if e.get("shape") not in chain_shapes]
                out["effects"].extend(chain)
                out["effects"].sort(key=lambda e: (e["delayMs"], e["shape"]))
        out["totalMs"] = max((e["delayMs"] + e["durationMs"] for e in out["effects"]),
                             default=0)


# ---------------------------------------------------------------- components
# 组件级 Morph 保护（计划 §4）：在 _build_auto 最后一步执行，默认开启，
# --no-component-protect 关闭时输出与改动前逐字节相同。

COMPONENT_TOL_IN = 0.02      # R2 四边容差（英寸），与 retrofit/inventory.py 一致
COMPONENT_AREA_CAP = 0.35    # 容器/锚点面积上限（页面面积占比）
COMPONENT_LAYER_RATIO = 0.90  # 同层条件：z 序之间面积 >= 页面 90% 的形状视为盖板
COMPONENT_GAP_MS = 400       # 组件筛选后的空档上限


def _require_normalized(inventory):
    """确认 inventory 已按契约 §1.2 规范化（英寸几何 + 英寸² 页面积）。"""
    if inventory.get("geometryUnit") != "in" or "pageAreaIn2" not in inventory:
        raise units.UnitsError(
            "组件判定只接受 units.normalize_inventory 的规范化结果"
            "（geometryUnit='in' 且含 pageAreaIn2）；拒绝在 pt 几何上直接算面积")


def _bbox_of(shape):
    """inventory 形状 -> (x0, y0, x1, y1)，单位英寸。

    只接受 ``units.normalize_inventory`` 的规范化结果（契约 §1.3、F49）：
    pt 编码的几何必须先换算成英寸，否则 bbox 面积会放大 5184 倍。
    """
    x = float(shape.get("x", 0.0))
    y = float(shape.get("y", 0.0))
    return (x, y, x + float(shape.get("w", 0.0)), y + float(shape.get("h", 0.0)))


def _bbox_area(box):
    return max(0.0, box[2] - box[0]) * max(0.0, box[3] - box[1])


def _bbox_contains(inner, outer, tol):
    return (inner[0] >= outer[0] - tol and inner[1] >= outer[1] - tol
            and inner[2] <= outer[2] + tol and inner[3] <= outer[3] + tol)


def _bbox_intersects(a, b):
    return (min(a[2], b[2]) - max(a[0], b[0]) > 0
            and min(a[3], b[3]) - max(a[1], b[1]) > 0)


def _unit_bbox(indexed, unit):
    """同页同 unit 的容器 bbox（所有成员的并集）。"""
    boxes = [s["bbox"] for s in indexed if s.get("unit") == unit]
    if not boxes:
        return None
    return (min(b[0] for b in boxes), min(b[1] for b in boxes),
            max(b[2] for b in boxes), max(b[3] for b in boxes))


def _same_layer(indexed, a_z, b_z, page_area, ratio=COMPONENT_LAYER_RATIO):
    """a_z 与 b_z 之间是否隔着面积 >= 页面 90% 的盖板（计划 §4.2 同层条件）。

    隔着盖板说明两者不在同一层：盖板之上看到的是另一张卡/另一块内容，
    R1/R2/R3 都不成立，二者不算同一组件。
    """
    lo, hi = (a_z, b_z) if a_z < b_z else (b_z, a_z)
    for shape in indexed:
        if lo < shape["z"] < hi and \
                _bbox_area(shape["bbox"]) / page_area >= ratio:
            return False
    return True


def _index_page(shapes):
    """inventory 页 -> [{"name", "role", "unit", "bbox", "z"}]，z = slide.shapes 下标。"""
    return [{"name": str(s.get("name")), "role": s.get("role"), "unit": s.get("unit"),
             "bbox": _bbox_of(s), "z": z}
            for z, s in enumerate(shapes)]


def _cover_above(indexed, anchor, page_area, ratio=COMPONENT_LAYER_RATIO):
    """锚点之上（z 序更高）是否压着面积 >= 页面 90% 的盖板（v4 规则 3）。

    返回最靠近锚点的那个盖板 {"shape", "areaRatio"}；没有则 None。
    """
    cover = None
    for shape in indexed:
        if shape["z"] <= anchor["z"]:
            continue
        area = _bbox_area(shape["bbox"]) / page_area
        if area < ratio:
            continue
        if cover is None or shape["z"] < cover["z"]:
            cover = {"shape": shape["name"], "areaRatio": round(area, 4),
                     "z": shape["z"]}
    if cover is not None:
        cover.pop("z", None)
    return cover


def _raw_group(indexed, anchor, page_area, tol):
    """锚点 + R1∪R2 成员的原始集合（不做本页 kept 过滤、不看面积上限）。

    只用于跨页同名对应判定（新规则 1 的“上一页该轨道组件”，避免循环依赖）。
    """
    names = {anchor["name"]}
    for shape in indexed:
        if shape["z"] == anchor["z"]:
            continue
        if not _same_layer(indexed, anchor["z"], shape["z"], page_area):
            continue
        r1 = anchor["unit"] is not None and shape["unit"] == anchor["unit"]
        r2 = (shape["z"] > anchor["z"]
              and _bbox_contains(shape["bbox"], anchor["bbox"], tol))
        if r1 or r2:
            names.add(shape["name"])
    return names


def _component_groups(inventory, plan, tol=COMPONENT_TOL_IN,
                      area_cap=COMPONENT_AREA_CAP):
    """按计划 §4.1–4.3 输出每页组件记录（纯函数，不读也不写 spec）。

    锚点只取 plan["slides"] 里的页（第 1 页不扩展），且必须是本页 inventory 里
    真实存在的形状；static_shapes 不作锚点。z 序 = slide.shapes 列表下标。
    R1 同 unit；R2 几何包含且 z 在锚点之后；R3 互不包含的相交 -> ambiguous。
    锚点与候选之间隔着面积 >= 页面 90% 的盖板时二者不同层，R1/R2/R3 都不成立。

    v4 口径（continuous）：成员默认删普通入场，只保留三种第一版效果并登记：
      1. ambiguous（部分重叠）保留，只记 `ambiguous`；
      2. 上一页同名形状不属于该轨上一页的组件（锚点或 R1∪R2 原始成员）-> `kept`
         reason=foreign_counterpart；
      3. 锚点被盖板压住（锚点之上存在面积 >= 页面 90% 的形状）-> 不扩展，成员
         全部 `kept` reason=covered_anchor，记录 `covered_anchor`。
    chain_start 仍整组同拍（不受上述三条影响）。
    """
    groups = []
    if not plan or plan.get("noop") or not plan.get("slides"):
        return groups
    _require_normalized(inventory)
    skipped = set()
    # 页面积来自规范化结果（英寸²），几何也已是英寸，不存在跨单位相除（F49/F50）。
    page_area = _page_area(inventory)
    pages = {int(p["index"]): list(p.get("shapes") or [])
             for p in inventory.get("slides", [])}
    indexed_pages = {pno: _index_page(shapes) for pno, shapes in pages.items()}
    track_pages = {track.get("name"): {int(x) for x in (track.get("members") or {})}
                   for track in plan.get("tracks", [])}
    for page_no in sorted({int(x) for x in plan.get("slides", [])}):
        if page_no <= 1:
            continue
        shapes = pages.get(page_no)
        if shapes is None:
            print(f"[warn] 第 {page_no} 页不在 inventory 里，组件判定跳过")
            continue
        indexed = indexed_pages[page_no]
        by_name = {s["name"]: s for s in indexed}
        for track in plan.get("tracks", []):
            track_name = str(track.get("name"))
            member = (track.get("members") or {}).get(str(page_no))
            if not member:
                continue
            anchor = by_name.get(str(member))
            if anchor is None:
                skipped.add(track_name)
                continue
            state = ("continuous" if (page_no - 1) in track_pages.get(track_name, set())
                     else "chain_start")
            # v4 规则 2：上一页同轨锚点 + 其 R1∪R2 原始成员，作为同名对应白名单
            prev_group = None
            prev_names = set()
            if state == "continuous":
                prev_indexed = indexed_pages.get(page_no - 1)
                prev_names = {s["name"] for s in (prev_indexed or [])}
                prev_member = (track.get("members") or {}).get(str(page_no - 1))
                if prev_indexed and prev_member:
                    prev_anchor = next((s for s in prev_indexed
                                        if s["name"] == str(prev_member)), None)
                    if prev_anchor is not None:
                        prev_group = _raw_group(prev_indexed, prev_anchor,
                                               page_area, tol)
            unit_ratio = 0.0
            if anchor["unit"] is not None:
                unit_box = _unit_bbox(indexed, anchor["unit"])
                if unit_box:
                    unit_ratio = _bbox_area(unit_box) / page_area
            anchor_ratio = _bbox_area(anchor["bbox"]) / page_area
            record = {
                "page": page_no,
                "anchor": anchor["name"],
                "track": track_name,
                "state": state,
                "unit": anchor["unit"],
                "anchorBbox": list(anchor["bbox"]),
                "areaRatio": round(max(unit_ratio, anchor_ratio), 4),
                "over_cap": max(unit_ratio, anchor_ratio) > area_cap,
                "covered_anchor": _cover_above(indexed, anchor, page_area),
                "members": [],
                "ambiguous": [],
                "kept": [],
            }
            if record["over_cap"]:
                # §4.3：容器或锚点吞掉太多页面就不扩展，兄弟保留当前动画
                groups.append(record)
                continue
            for shape in indexed:
                if shape["z"] == anchor["z"]:
                    continue
                # 同层条件：隔着整页盖板就不是同一组件，也不算部分重叠
                if not _same_layer(indexed, anchor["z"], shape["z"], page_area):
                    continue
                r1 = anchor["unit"] is not None and shape["unit"] == anchor["unit"]
                r2 = (shape["z"] > anchor["z"]
                      and _bbox_contains(shape["bbox"], anchor["bbox"], tol))
                if r1 or r2:
                    rule = "R1+R2" if (r1 and r2) else ("R1" if r1 else "R2")
                    record["members"].append({"shape": shape["name"], "rule": rule,
                                              "unit": shape["unit"],
                                              "bbox": list(shape["bbox"])})
                elif (_bbox_intersects(shape["bbox"], anchor["bbox"])
                      and not _bbox_contains(shape["bbox"], anchor["bbox"], tol)
                      and not _bbox_contains(anchor["bbox"], shape["bbox"], tol)):
                    # “部分重叠”按互不包含实现：整页底板包含锚点，不算 ambiguous
                    record["ambiguous"].append({
                        "shape": shape["name"], "rule": "R3",
                        "unit": shape["unit"], "bbox": list(shape["bbox"]),
                        "areaRatio": round(_bbox_area(shape["bbox"]) / page_area, 4),
                    })
            if state == "continuous":
                # v4：默认删普通入场，只有两种例外保留第一版效果并登记 reason。
                covered = record["covered_anchor"]
                for m in record["members"]:
                    if covered:
                        # 规则 3：锚点被盖板压住，不扩展，成员全部保留
                        reason = "covered_anchor"
                    elif m["shape"] in prev_names and \
                            (prev_group is None or m["shape"] not in prev_group):
                        # 规则 2：上一页同名形状不属于该轨上一页组件（同名异用）；
                        # 上一页有同名但该轨上一页无可判锚点时同样无从认领
                        reason = "foreign_counterpart"
                    else:
                        continue
                    record["kept"].append({
                        "shape": m["shape"], "rule": m["rule"], "unit": m["unit"],
                        "bbox": m["bbox"], "reason": reason,
                    })
            groups.append(record)
    if skipped:
        # 进度轨 !!rail 这类形状由 morph_apply 现建，inventory 里没有，不作锚点。
        print("[warn] 组件判定跳过轨道（成员不在 inventory，不作锚点）："
              + ", ".join(sorted(skipped)))

    # 同页多轨共存去冲突：
    # 1) 任一活跃 Morph 轨的锚点本身不得被另一条轨收编为普通成员；
    # 2) 若形状已归属同页某条 continuous（非 over_cap / 非 covered_anchor / 非 kept）组件，
    #    它本就不应有入场，同页的 chain_start 轨不得再把该形状收编为链起点同步成员，
    #    避免 _protect_components 先加后删造成 component_chain_start_sync 冲突。
    page_anchors = {
        (int(rec["page"]), str(rec["anchor"]))
        for rec in groups
        if rec.get("anchor")
    }
    continuous_owned = set()
    for rec in groups:
        if rec.get("state") != "continuous" or rec.get("over_cap") or rec.get("covered_anchor"):
            continue
        pg = int(rec["page"])
        kept_s = {m.get("shape") for m in (rec.get("kept") or [])}
        for m in rec.get("members") or []:
            sh = m.get("shape")
            if sh and sh not in kept_s:
                continuous_owned.add((pg, sh))

    for rec in groups:
        pg = int(rec["page"])
        anchor = str(rec.get("anchor") or "")
        is_cs = (rec.get("state") == "chain_start")
        def _keep_member(m):
            sh = m.get("shape")
            if not sh:
                return False
            if (pg, sh) in page_anchors and sh != anchor:
                return False
            if is_cs and (pg, sh) in continuous_owned:
                return False
            return True
        rec["members"] = [m for m in (rec.get("members") or []) if _keep_member(m)]
        rec["ambiguous"] = [m for m in (rec.get("ambiguous") or []) if _keep_member(m)]
        if rec.get("kept"):
            valid_m = {m.get("shape") for m in rec["members"]}
            rec["kept"] = [k for k in rec["kept"] if k.get("shape") in valid_m]
    return groups


CARD_COMPONENT_MIN_H = 0.5     # 卡片容器的最小高度（英寸），细条不算卡片
CARD_COMPONENT_PAGE_FROM = 2   # 第 1 页不参与


def _bbox_iou(a, b):
    ix = max(0.0, min(a[2], b[2]) - max(a[0], b[0]))
    iy = max(0.0, min(a[3], b[3]) - max(a[1], b[1]))
    inter = ix * iy
    union = _bbox_area(a) + _bbox_area(b) - inter
    return inter / union if union > 0 else 0.0


def _bbox_center_dist(a, b):
    ax, ay = (a[0] + a[2]) / 2, (a[1] + a[3]) / 2
    bx, by = (b[0] + b[2]) / 2, (b[1] + b[3]) / 2
    return ((ax - bx) ** 2 + (ay - by) ** 2) ** 0.5


def _is_card_shape(shape):
    return (shape.get("role") == "r"
            and (shape["bbox"][3] - shape["bbox"][1]) >= CARD_COMPONENT_MIN_H
            and not shape["name"].startswith("!!"))


def _card_component_groups(inventory, groups, tol=COMPONENT_TOL_IN,
                           area_cap=COMPONENT_AREA_CAP):
    """跨页卡片组件（F3）：卡片 + 卡内全部内容，作为一条 continuous 记录。

    与轨道组件的区别：
      - 不要求 unit / z 序 / 同层条件；卡片是 role=="r"、高度 >= 0.5in 的形状。
      - 只要上一页存在任意卡片（不设面积比门槛），本页卡片即成立；对应卡片取
        max IoU、并列取中心距最近，只用于记录取证。
      - 卡内内容 = bbox 完全落在卡片内（容差 tol）的其它形状；嵌套归面积最小的卡片。
      - chain_start 组件的锚点/成员、`!!` 开头、第 1 页不参与。
      - 面积超过 area_cap 的卡片跳过（避免整页底板吞掉全页动画）。

    返回的记录直接交给 _protect_components：删成员入场 + allowedStatic
    (reason=component)，因此现有 component_* 检查无需改动。
    """
    pages = {int(p["index"]): list(p.get("shapes") or [])
             for p in inventory.get("slides", [])}
    if not pages:
        return []
    _require_normalized(inventory)
    # 页面积来自规范化结果的英寸²；几何已是英寸（F49）。
    page_area = _page_area(inventory)
    indexed_pages = {pno: _index_page(shapes) for pno, shapes in pages.items()}

    chain_excl = {}
    track_of = {}
    for rec in groups:
        page = int(rec["page"])
        if rec.get("track") and rec.get("anchor"):
            track_of[(page, rec["anchor"])] = rec["track"]
        if rec.get("state") != "chain_start":
            continue
        names = chain_excl.setdefault(page, set())
        if rec.get("anchor"):
            names.add(rec["anchor"])
        for member in rec.get("members") or []:
            names.add(member.get("shape"))

    out = []
    for page_no in sorted(indexed_pages):
        if page_no < CARD_COMPONENT_PAGE_FROM:
            continue
        indexed = indexed_pages[page_no]
        prev = indexed_pages.get(page_no - 1) or []
        prev_cards = [s for s in prev if _is_card_shape(s)]
        if not prev_cards:
            continue
        excluded = chain_excl.get(page_no, set())
        cards = [s for s in indexed if _is_card_shape(s)
                 and s["name"] not in excluded]
        if not cards:
            continue
        card_names = {s["name"] for s in cards}
        assigned = {}
        for shape in indexed:
            if shape["name"] in card_names or shape["name"] in excluded:
                continue
            if shape["name"].startswith("!!"):
                continue
            hosts = [c for c in cards
                     if _bbox_area(c["bbox"]) / page_area <= area_cap
                     and _bbox_contains(shape["bbox"], c["bbox"], tol)]
            if hosts:
                assigned[shape["name"]] = min(
                    hosts, key=lambda c: _bbox_area(c["bbox"]))["name"]

        for card in cards:
            area = _bbox_area(card["bbox"]) / page_area
            if area > area_cap:
                continue
            track_name = track_of.get((page_no, card["name"]))
            best = max(prev_cards, key=lambda p: (
                _bbox_iou(card["bbox"], p["bbox"]),
                -_bbox_center_dist(card["bbox"], p["bbox"])))
            ratio = (_bbox_area(card["bbox"]) / _bbox_area(best["bbox"])
                     if _bbox_area(best["bbox"]) > 0 else None)
            # 轨道成员卡在 deck 里会被改名为 !!heroN，轨道入场由链起点规则管理，
            # 不作为卡内内容删除；只收编它的内容。
            members = []
            if track_name is None:
                members.append({"shape": card["name"], "rule": "self",
                                "unit": card.get("unit"),
                                "bbox": list(card["bbox"])})
            for name, owner in assigned.items():
                if owner != card["name"]:
                    continue
                shape = next(s for s in indexed if s["name"] == name)
                members.append({"shape": name, "rule": "R2",
                                "unit": shape.get("unit"),
                                "bbox": list(shape["bbox"])})
            out.append({
                "page": page_no,
                "kind": "card",
                "anchor": card["name"],
                "track": track_name or card["name"],
                "trackMember": bool(track_name),
                "state": "continuous",
                "unit": card.get("unit"),
                "anchorBbox": list(card["bbox"]),
                "areaRatio": round(area, 4),
                "over_cap": False,
                "covered_anchor": None,
                "members": members,
                "ambiguous": [],
                "kept": [],
                "counterpart": best["name"],
                "counterpartBbox": list(best["bbox"]),
                "ratio": round(ratio, 4) if ratio is not None else None,
            })
    return out


def _declare_component_static(static, declared, name, reason):
    """写入 allowedStatic：已登记的形状保持原条目，只补缺，不覆盖既有口径。"""
    if name in declared:
        return False
    static.append({"shape": name, "role": "morph", "reason": reason})
    declared.add(name)
    return True


def _protect_components(slides_out, groups, plan, cfg=None, model="v1", spec=None):
    """把处理写进 spec；返回处理统计。

    continuous（v4）：成员默认删普通入场 + allowedStatic(role morph,
    reason component)；例外保留第一版入场并记 components[].kept：
    reason=foreign_counterpart（上一页同名形状不在该轨上一页组件里）或
    reason=covered_anchor（锚点被 >= 页面 90% 的盖板压住，不扩展）。
    chain_start：删原入场，按该轨 add_entrances 补同拍入场；
    ambiguous：一律保留当前效果（只登记，不删入场）；over_cap / 无关不动。
    """
    if cfg is None:
        cfg_all = load_choreography()
        cfg = dict(cfg_all.get("global", {}))
        cfg["families"] = cfg_all.get("families", {})
    by_page = {int(slide["slide"]): slide for slide in slides_out}
    templates = {}
    for page in by_page:
        for entry in _morph_chain_entries(plan, page, cfg, model):
            templates[(page, str(entry["shape"]))] = entry
    stats = {"deleted": 0, "chain_start": 0, "ambiguous": 0, "kept": 0,
             "kept_foreign": 0, "kept_covered": 0,
             "over_cap": 0, "covered_anchor": 0, "skipped": 0,
             "card_groups": 0, "card_deleted": 0}
    for record in groups:
        page = int(record["page"])
        slide = by_page.get(page)
        if slide is None:
            continue
        if record.get("kind") == "card":
            stats["card_groups"] += 1
        if record["over_cap"]:
            stats["over_cap"] += 1
            continue
        effects = slide.get("effects") or []
        static = slide.get("allowedStatic")
        if not isinstance(static, list):
            static = []
            slide["allowedStatic"] = static
        declared = {e.get("shape") for e in static if isinstance(e, dict)}
        present = {e.get("shape") for e in effects}
        # 本就无入场的静态/轨道成员（如另一条 Morph 轨或 skip 脚注）不记入 ambiguous/kept，
        # 避免 inspect_deck 的 component_record_complete 误报“效果已删”。
        if record.get("ambiguous"):
            record["ambiguous"] = [m for m in record["ambiguous"]
                                   if m.get("shape") in present]
        if record.get("kept"):
            record["kept"] = [m for m in record["kept"]
                              if m.get("shape") in present]
        kept_names = {m.get("shape") for m in (record.get("kept") or [])}
        if record["state"] == "chain_start":
            # 该轨的 add_entrances 条目：字段与 _morph_chain_entries 完全同源
            tpl = templates.get((page, record["anchor"]))
            if tpl is None:
                print(f"[warn] 第 {page} 页链起点 {record['track']} 缺 add_entrances，"
                      "整组不处理")
                stats["skipped"] += 1
                continue
            mix = [m["shape"] for m in record["ambiguous"]]
            drop = {m["shape"] for m in record["members"]}
            kept = [e for e in effects if e.get("shape") not in drop]
            for member in record["members"]:
                entry = dict(tpl)
                entry["shape"] = member["shape"]
                kept.append(entry)
            slide["effects"] = kept
            stats["chain_start"] += len([m for m in record["members"]
                                         if m["shape"] in present])
            # ambiguous 与状态无关，一律保留当前效果，只计数
            stats["ambiguous"] += len([n for n in mix if n in present])
        elif record.get("covered_anchor"):
            # 规则 3：锚点被盖板压住 -> 不扩展，成员全部保留第一版入场
            stats["covered_anchor"] += len([m["shape"] for m in record["members"]
                                            if m["shape"] in present])
            stats["kept"] += len([n for n in kept_names if n in present])
            stats["kept_covered"] += len([m["shape"] for m in record["members"]
                                          if m["shape"] in present])
            mix = [m["shape"] for m in record["ambiguous"]]
            stats["ambiguous"] += len([n for n in mix if n in present])
        else:
            names = [m["shape"] for m in record["members"]
                     if m["shape"] not in kept_names]
            mix = [m["shape"] for m in record["ambiguous"]]
            hit = set(names)
            slide["effects"] = [e for e in effects if e.get("shape") not in hit]
            hit_present = len([n for n in names if n in present])
            stats["deleted"] += hit_present
            if record.get("kind") == "card":
                stats["card_deleted"] += hit_present
            stats["kept"] += len([n for n in kept_names if n in present])
            stats["kept_foreign"] += len([m["shape"] for m in record["kept"]
                                          if m.get("reason") == "foreign_counterpart"
                                          and m["shape"] in present])
            stats["kept_covered"] += len([m["shape"] for m in record["kept"]
                                          if m.get("reason") == "covered_anchor"
                                          and m["shape"] in present])
            for name in names:
                _declare_component_static(static, declared, name, "component")
            # ambiguous 保留当前效果：只登记在 components[].ambiguous
            stats["ambiguous"] += len([n for n in mix if n in present])
        slide["effects"].sort(key=lambda e: (int(e.get("delayMs", 0)),
                                            str(e.get("shape"))))
        slide["totalMs"] = max((int(e.get("delayMs", 0)) + int(e.get("durationMs", 0))
                                for e in slide["effects"]), default=0)
    if spec is not None:
        spec["components"] = groups
    return stats


def _shift_component_gaps(slides_out, gap_ms=COMPONENT_GAP_MS):
    """组件筛选后收拢空档：页首/相邻空档 > gap_ms 时把后段整体前移。

    只改 delayMs；返回登记表 [{"page", "position", "gapMs", "shiftMs",
    "before", "after"}]，由 _build_auto 写到 spec 顶层 componentShifts。
    """
    shifts = []
    for out in slides_out:
        effects = [e for e in (out.get("effects") or []) if isinstance(e, dict)]
        if not effects:
            continue
        ordered = sorted(effects, key=lambda e: (int(e.get("delayMs", 0)),
                                                 str(e.get("shape"))))
        shift = 0
        page_shifts = 0
        prev_delay = None
        prev_shape = None
        for eff in ordered:
            delay = int(eff.get("delayMs", 0))
            if prev_delay is None:
                gap, position = delay, "page_start"
            else:
                gap, position = delay - prev_delay, "between"
            if gap > gap_ms:
                delta = gap - gap_ms
                shift += delta
                record = {"page": int(out["slide"]), "position": position,
                          "gapMs": gap, "shiftMs": delta}
                if prev_shape is not None:
                    record["after"] = prev_shape
                record["before"] = str(eff.get("shape"))
                shifts.append(record)
                page_shifts += 1
            eff["delayMs"] = max(0, delay - shift)
            prev_delay = delay
            prev_shape = str(eff.get("shape"))
        if page_shifts:
            out["effects"].sort(key=lambda e: (int(e.get("delayMs", 0)),
                                               str(e.get("shape"))))
            out["totalMs"] = max(
                (int(e.get("delayMs", 0)) + int(e.get("durationMs", 0))
                 for e in out["effects"]), default=0)
    return shifts


def _build_auto(inventory, profile, overrides=None, cap_override=None, brief=None,
                choreo_path=None, morph_plan=None, morph_only=False,
                component_protect=True):
    inventory = _normalized_inventory(inventory)
    cfg_all = load_choreography(choreo_path)
    cfg = dict(cfg_all.get("global", {}))
    cfg["archetypes"] = cfg_all.get("archetypes", {})
    cfg["intra_order"] = cfg_all.get("intra_order", [])
    cfg["intra_overrides"] = cfg_all.get("intra_overrides", {})
    cfg["families"] = cfg_all.get("families", {})
    cfg["class_rules"] = cfg_all.get("class_rules", {})
    cfg["tier_bands"] = cfg_all.get("tier_bands", {})
    cfg["tier_travel"] = cfg_all.get("tier_travel", {})
    cfg["gesture_families"] = cfg_all.get("gesture_families", [])
    cfg["gesture_free_classes"] = cfg_all.get("gesture_free_classes", [])
    cfg["follow_intra_ms"] = cfg_all.get("follow_intra_ms", 15)
    cfg["follow_window_ms"] = cfg_all.get("follow_window_ms", 80)
    cfg["reveal_direction"] = cfg_all.get("reveal_direction", {})
    cfg["profiles"] = cfg_all.get("profiles", {})
    model = str(cfg_all.get("selection_model", "v1")).lower()

    profile_name = profile.get("name", "restrained")
    profile_cfg = {}
    if model == "v2":
        profiles = cfg_all.get("profiles", {})
        profile_cfg = dict(profiles.get(profile_name)
                           or profiles.get("restrained") or {})
        palettes = {"__names__": [profile_name]}
        comp_palettes = {}
    else:
        palettes = dict(cfg_all.get("palettes", {}).get(profile_name)
                        or cfg_all.get("palettes", {}).get("restrained", {}))
        palettes["__names__"] = [profile_name]
        comp_palettes = dict(cfg_all.get("component_palettes", {}).get(profile_name)
                             or cfg_all.get("component_palettes", {}).get("restrained", {}))

    roles = profile.get("roles", {})
    skip = set(profile.get("skip", []))
    cap = int(cap_override or profile.get("page_cap_ms", 2600))
    max_effect = int(profile.get("max_effect_ms", 800))
    min_effect = int(cfg.get("min_effect_ms", 120))
    static_limit = float(profile.get("static_ratio_max", 0.35))
    overrides = overrides or {}

    brief_arch = {}
    if brief:
        pages = brief.get("pages", [])
        for i, page in enumerate(pages, 1):
            brief_arch[i] = page.get("archetype", "bullets")
        if len(pages) != len(inventory.get("slides", [])):
            print("[warn] --brief 页数与 inventory 不一致；缺 archetype 的页可能套错版式")

    # 同版式出现次序：用于候选轮换。先固定下来，避免多样性重排时变体漂移。
    # 版式名先解析成真实存在的表：未知版式按 bullets 编排，产物里也记 bullets，
    # 否则 inspect 的按版式规则（标题签名排除等）会认错页。
    arch_map = {}
    variant_map = {}
    occurrence = {}
    for slide in inventory.get("slides", []):
        idx = int(slide["index"])
        archetype = slide.get("archetype") or brief_arch.get(idx) or "bullets"
        if archetype not in cfg["archetypes"]:
            print(f"[warn] 第 {idx} 页版式 {archetype!r} 未定义，按 bullets 编排")
            archetype = "bullets"
        arch_map[idx] = archetype
        variant_map[idx] = occurrence.get(archetype, 0)
        occurrence[archetype] = occurrence.get(archetype, 0) + 1
    slides_out = []
    component_groups = []
    component_shifts = []
    page_promote = {}
    morph_targets = set()
    static_targets = set()
    if morph_plan:
        morph_targets, _ = _morph_targets(morph_plan)
        static_targets = {str(name) for name in (morph_plan.get("static_shapes") or [])}

    def morph_names_for(idx):
        # 轨道成员按页排除；static_shapes（如 !rail_track）是全局静态形状，
        # 即使 inventory 里误给了 body 角色，也不能进入任何一页的节拍。
        names = {name for page, name in morph_targets if page == idx}
        names.update(static_targets)
        return names

    def plan_one(slide):
        idx = int(slide["index"])
        archetype = arch_map.get(idx, "bullets")
        variant = variant_map.get(idx, 0)
        shapes, static, effects, total = _plan_page(
            slide, archetype, roles, skip, palettes, comp_palettes, cfg, static_limit,
            variant, page_promote.get(idx, 0), max_effect,
            morph_names=morph_names_for(idx))
        _compress(effects, cap, min_effect)
        _apply_overrides(effects, idx, overrides, max_effect, cfg)
        max_end = max((e["delayMs"] + e["durationMs"] for e in effects), default=0)
        if max_end > cap:
            print(f"[warn] 第 {idx} 页 override 后总时长 {max_end}ms 超过上限 {cap}ms")
        effects.sort(key=lambda e: (e["delayMs"], e["shape"]))
        return archetype, variant, static, effects, total

    min_per_page = int(profile.get("min_distinct_per_page", 3))
    min_total = int(profile.get("min_distinct_effects", 5))
    budget = _budget_for(cfg, palettes)
    page_area = _page_area(inventory)

    def plan_one_v2(slide, round_index, state):
        idx = int(slide["index"])
        archetype = arch_map.get(idx, "bullets")
        variant = variant_map.get(idx, 0)
        prepared = _collect_shapes(slide, archetype, roles, skip, static_limit,
                                   morph_names=morph_names_for(idx))
        shapes, static, total = prepared
        decisions, unit_intra = _decide_page_v2(
            shapes, archetype, idx, variant, state, cfg, profile_cfg,
            budget, page_area, round_index, max_effect)
        _, _, effects, _ = _plan_page(
            slide, archetype, roles, skip, palettes, comp_palettes, cfg, static_limit,
            variant, 0, max_effect, decisions=decisions, unit_intra=unit_intra,
            prepared=prepared)
        _compress(effects, cap, min_effect)
        _apply_overrides(effects, idx, overrides, max_effect, cfg)
        max_end = max((e["delayMs"] + e["durationMs"] for e in effects), default=0)
        if max_end > cap:
            print(f"[warn] 第 {idx} 页 override 后总时长 {max_end}ms 超过上限 {cap}ms")
        effects.sort(key=lambda e: (e["delayMs"], e["shape"]))
        return archetype, variant, static, effects, total

    def run_rounds():
        """最多 3 轮整篇重排：轮次只改同分轮换与占比加分，结果仍然确定。"""
        best_round, best_bad = None, None
        for round_index in range(3):
            state = {"counts": {}, "total": 0, "history": {}}
            planned_round = [plan_one_v2(slide, round_index, state)
                             for slide in inventory.get("slides", [])]
            bad = 0
            for page in planned_round:
                effects = page[3]
                if len(effects) >= 8 and \
                        len({e["effectId"] for e in effects}) < min_per_page:
                    bad += 1
            if len({e["effectId"] for p in planned_round for e in p[3]}) < min_total:
                bad += 1
            if best_bad is None or bad < best_bad:
                best_round, best_bad = planned_round, bad
            if bad == 0:
                break
        if best_bad:
            print(f"[warn] 动效多样性未完全达标（{best_bad} 处），保留最优一轮")
        return best_round

    if morph_only:
        # --no-anim：完全不排入场，只保留 Morph 语义与静态授权。
        planned = [(arch_map.get(int(slide["index"]), "bullets"),
                    variant_map.get(int(slide["index"]), 0), [], [],
                    len(slide.get("shapes", [])))
                   for slide in inventory.get("slides", [])]
    elif model == "v2":
        planned = run_rounds()
    else:
        planned = [plan_one(slide) for slide in inventory.get("slides", [])]

        # 页面级多样性：效果多但种类不足时，把次要类提升到下一个候选
        for _ in range(3):
            changed = False
            for i, slide in enumerate(inventory.get("slides", [])):
                idx = int(slide["index"])
                effects = planned[i][3]
                if len(effects) >= 8 and len({e["effectId"] for e in effects}) < min_per_page:
                    page_promote[idx] = page_promote.get(idx, 0) + 1
                    planned[i] = plan_one(slide)
                    changed = True
            if not changed:
                break

        # 全篇多样性：整篇种类不足时逐页轮换次要类
        for _ in range(6):
            total_types = {e["effectId"] for p in planned for e in p[3]}
            if len(total_types) >= min_total:
                break
            for i, slide in enumerate(inventory.get("slides", [])):
                idx = int(slide["index"])
                page_promote[idx] = page_promote.get(idx, 0) + 1
                planned[i] = plan_one(slide)
                if len({e["effectId"] for p in planned for e in p[3]}) >= min_total:
                    break

    for i, slide in enumerate(inventory.get("slides", [])):
        archetype, variant, static, effects, total = planned[i]
        slides_out.append({
            "slide": int(slide["index"]),
            "archetype": archetype,
            "totalMs": max((e["delayMs"] + e["durationMs"] for e in effects), default=0),
            "shapeCount": total,
            "allowedStatic": static,
            "effects": effects,
        })

    if morph_plan:
        _apply_morph_plan(slides_out, morph_plan, cfg, model, inventory,
                          morph_only=morph_only)
        _compact_gesture_units(slides_out, cfg)
        # 组件保护放在最后一步：先让领头/跟随打分与效果选择看到完整页面，
        # 再删组件成员的普通入场，无关效果的 effectId/时长/方向/顺序保持逐字段不变。
        # morph-only（--no-effects）本来就不排入场，不参与，保持既有语义。
        if component_protect and not morph_only and morph_plan.get("slides"):
            component_groups = _component_groups(inventory, morph_plan)
            card_groups = _card_component_groups(inventory, component_groups)
            if card_groups:
                # 卡片规则会覆盖轨道组件的 kept/ambiguous 例外：被删效果的形状
                # 不能再留在 kept/ambiguous 里，否则 inspect 会判“效果已删”。
                card_shapes = {(int(r["page"]), m["shape"])
                               for r in card_groups for m in r["members"]}
                card_shapes |= {(int(r["page"]), r["anchor"]) for r in card_groups}
                for rec in component_groups:
                    if rec.get("kind") == "card":
                        continue
                    page = int(rec["page"])
                    rec["kept"] = [k for k in (rec.get("kept") or [])
                                   if (page, k.get("shape")) not in card_shapes]
                    rec["ambiguous"] = [a for a in (rec.get("ambiguous") or [])
                                        if (page, a.get("shape")) not in card_shapes]
            component_groups += card_groups
            if component_groups:
                stats = _protect_components(slides_out, component_groups,
                                            morph_plan, cfg=cfg, model=model)
                component_shifts = _shift_component_gaps(slides_out)
                print(f"[ok] 组件保护：锚点 {len(component_groups)} 个"
                      f" / 删入场 {stats['deleted']}"
                      f" / kept(foreign_counterpart) {stats['kept_foreign']}"
                      f" / kept(covered_anchor) {stats['kept_covered']}"
                      f" / ambiguous 保留 {stats['ambiguous']}"
                      f" / 链起点同拍 {stats['chain_start']}"
                      f" / over_cap {stats['over_cap']}"
                      f" / 卡片组件 {stats['card_groups']} 个（删入场 {stats['card_deleted']}）"
                      f" / 空档前移 {len(component_shifts)} 处")

    common = {
        "profile": profile_name,
        "order": "beat",
        "choreo": "auto",
        "staticRatioMax": static_limit,
        "pageCapMs": cap,
        "maxEffectMs": max_effect,
        "minDistinctEffects": int(profile.get("min_distinct_effects", 5)),
        "minDistinctPerPage": int(profile.get("min_distinct_per_page", 3)),
        "motionBudgetPerPage": budget,
        "unitSpreadMax": int(cfg.get("unit_spread_max", 160)),
        "noMotionClasses": list(cfg.get("no_motion_classes", [])),
        "fadeOnlyClasses": list(cfg.get("fade_only_classes", [])),
        "titleSignature": bool(cfg.get("title_signature_classes")),
        "titleSignatureExclude": list(cfg.get("title_signature_exclude_archetypes", [])),
        "riseTravelDefault": float(cfg.get("rise_travel", 0.035)),
    }
    if model == "v2":
        spec = {"profile": profile_name, "order": "beat", "choreo": "auto",
                "selectionModel": "v2"}
        spec.update({k: v for k, v in common.items()
                     if k not in ("profile", "order", "choreo")})
        spec.update({
            "familyIds": _family_ids(cfg),
            "classRules": cfg_all.get("class_rules", {}),
            "gestureFamilies": list(cfg.get("gesture_families", [])),
            "gestureBudgetPerPage": budget,
            "followWindowMs": int(cfg.get("follow_window_ms", 80)),
            "familyShareMax": float(profile_cfg.get("family_share_max", 0.55)),
            "tierBands": cfg_all.get("tier_bands", {}),
            "tierTravel": cfg_all.get("tier_travel", {}),
            "slides": slides_out,
        })
    else:
        spec = dict(common, slides=slides_out)
    if morph_plan:
        morph_pages = sorted({int(x) for x in morph_plan.get("slides", [])})
        # 单页/空计划是 no-op：不写空的 morphSlides，按普通 spec / morph-only 处理。
        if morph_pages:
            spec["morphSlides"] = morph_pages
        if morph_only:
            spec["animMode"] = "morph-only"
    if component_groups:
        spec["components"] = component_groups
        spec["componentShifts"] = component_shifts
    return spec


def build(inventory, profile, overrides=None, cap_override=None, order=None,
          choreo="auto", brief=None, choreo_path=None, morph_plan=None, morph_only=False,
          component_protect=True):
    # 契约 §1.2：读 inventory 的第一件事就是单位规范化，auto / off 两条路径共用。
    inventory = _normalized_inventory(inventory)
    if str(choreo).lower() == "off":
        if morph_plan:
            raise SystemExit("--morph-plan 需要 --choreo auto；旧 off 编排不支持 Morph 排除")
        # override 与 auto 同口径：方向和 duration 表来自 choreography（F52）。
        # 没有 overrides 时不读 choreography，保持旧 off 路径零新增依赖。
        cfg = {}
        if overrides:
            cfg = load_choreography(choreo_path).get("global", {})
        return _build_legacy(inventory, profile, overrides, cap_override, order,
                             cfg=cfg)
    if order and str(choreo).lower() != "off":
        print("[warn] --order 只在 --choreo off 下生效；auto 模式按版式节拍排延迟")
    return _build_auto(inventory, profile, overrides, cap_override, brief, choreo_path,
                       morph_plan=morph_plan, morph_only=morph_only,
                       component_protect=component_protect)


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="deck_shapes.json -> anim_spec.json")
    ap.add_argument("--inventory", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--profile", default="restrained", help="assets/motion 下的名称或 JSON 路径")
    ap.add_argument("--overrides", help="逐形状覆盖：{'3:t_title': {...}}")
    ap.add_argument("--cap", type=int, help="覆盖单页总时长上限（ms）")
    ap.add_argument("--order", choices=["page", "role"],
                    help="仅 --choreo off 生效：page=整页按 (y,x) 排序；role=按角色基准延迟")
    ap.add_argument("--choreo", choices=["auto", "off"], default="auto",
                    help="auto=按组件语义与版式节拍编排（默认）；off=旧的按角色映射")
    ap.add_argument("--brief", help="inventory 缺少 archetype 时，从简报补页面版式")
    ap.add_argument("--choreography", help="覆盖 choreography.json 路径")
    ap.add_argument("--morph-plan",
                    help="morph_plan 产出的 morph.json：轨道形状不进节拍，只补链起点")
    ap.add_argument("--no-effects", action="store_true",
                    help="配合 --morph-plan：不排入场，生成 morph-only 静态授权 spec")
    ap.add_argument("--no-component-protect", action="store_true",
                    help="关闭组件级保护（默认开启）：不认组件、不删成员入场、不写 components")
    args = ap.parse_args(argv)

    try:
        # 契约 §1.2：拿到 inventory 的第一件事就是规范化（main 与 build 都幂等）。
        inventory = _normalized_inventory(load_json(args.inventory))
        profile = load_profile(args.profile)
        overrides = load_json(args.overrides) if args.overrides else None
        brief = load_json(args.brief) if args.brief else None
        morph_plan = load_json(args.morph_plan) if args.morph_plan else None
        if args.no_effects and not morph_plan:
            raise SystemExit("--no-effects 必须和 --morph-plan 一起用")
        spec = build(inventory, profile, overrides, args.cap, args.order,
                     choreo=args.choreo, brief=brief, choreo_path=args.choreography,
                     morph_plan=morph_plan,
                     morph_only=bool(args.no_effects and morph_plan),
                     component_protect=not args.no_component_protect)
        # 契约 §3.1：单文件产物用原子写（临时文件 → fsync → 读回校验 → os.replace）。
        safeio.atomic_write_json(args.out, spec)
    except SystemExit as exc:  # build 用 SystemExit 报告显式输入/参数错误
        message = exc.code if isinstance(exc.code, str) else str(exc.code or "")
        if message:
            print(f"[fail] {message}", file=sys.stderr)
        return 1
    except (safeio.SafeIOError, units.UnitsError, OSError,
            ValueError, TypeError) as exc:
        # 契约 §0.2/§5：库异常与非用法运行错误一律 [fail] + 退出码 1，不留 traceback。
        print(f"[fail] {exc}", file=sys.stderr)
        return 1
    except Exception as exc:  # noqa: BLE001 —— CLI 不允许以 traceback 结束（契约 §0.2）
        print(f"[fail] {type(exc).__name__}: {exc}", file=sys.stderr)
        return 1

    total = sum(len(s["effects"]) for s in spec["slides"])
    longest = max((s["totalMs"] for s in spec["slides"]), default=0)
    static = sum(len(s["allowedStatic"]) for s in spec["slides"])
    shapes = sum(s["shapeCount"] for s in spec["slides"])
    types = sorted({e["effectId"] for s in spec["slides"] for e in s["effects"]})
    if shapes:
        print(f"[ok] {args.out}  {len(spec['slides'])} 页 / {total} 个效果 / 单页最长 {longest}ms"
              f" / 静态 {static}/{shapes}（{static / shapes:.0%}）"
              f" / 种类 {types}")
    else:
        print(f"[ok] {args.out}  {len(spec['slides'])} 页 / {total} 个效果")
    return 0


if __name__ == "__main__":
    sys.exit(main())
