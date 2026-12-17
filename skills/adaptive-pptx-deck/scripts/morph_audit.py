#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""morph_audit.py —— 平滑（Morph）专项验收。

它只回答一个问题：这条贯穿元素的平滑链是否真的成立。
结构检查用 python-pptx，运行时检查用 PowerPoint COM。

硬门槛：
- 每个目标页的切换是 p159:morph（不是 p14），且 fallback 是 p:fade；
- COM 读回 EntryEffect=3954，Duration 与计划一致；
- 轨道成员在每页都存在、同名、且不是 <p:pic>（图片已换壳）；
- 轨道逐页连续，中间没有断档；
- 目标页的轨道成员没有入场动画（计划里补的除外）；
- 跨页重名的危险形状已经加 `!` 前缀；
- 无点击触发、无悬空 spTgt。

验收四态（REPAIR_CONTRACT.md §4）：
- PASS：检查已执行且通过；
- FAIL：检查已执行且失败，或显式传入的必需输入缺失/非法；
- INCOMPLETE：应该检查但缺证据（自动查找的产物不存在、--no-com 跳过 COM）；
- EXEMPT：显式、有理由的不适用。

退出码：有 FAIL → 1，否则 0（即使存在 INCOMPLETE）；能否交付看 JSON 里的
``deliverable`` / ``requiredMissing``，不能只看退出码。
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import sys

from pptx import Presentation
from pptx.oxml.ns import qn

_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

import qa_common  # noqa: E402
import safeio  # noqa: E402  （需要先把自己所在目录加入 sys.path）

P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
P14 = "{http://schemas.microsoft.com/office/powerpoint/2010/main}"
P159 = "{http://schemas.microsoft.com/office/powerpoint/2015/09/main}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
MORPH_EFFECT = 3954

PASS = qa_common.PASS
FAIL = qa_common.FAIL
INCOMPLETE = qa_common.INCOMPLETE
EXEMPT = qa_common.EXEMPT
_STATUSES = qa_common.VALID_STATUSES


def load_json(path):
    with open(path, "r", encoding="utf-8") as fh:
        return json.load(fh)


def _check(name, status, detail="", *, required=True, exempt_reason=None):
    """构造一条四态检查项；``ok`` 保留给旧消费方。"""
    return qa_common.make_check(
        name, status, detail, required=required, exempt_reason=exempt_reason
    )


def summarize(checks):
    """计算 failed/incomplete/exempt/requiredMissing/deliverable。"""
    return qa_common.summarize_checks(checks)


def _file_sha256(path: str) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 18), b""):
            h.update(chunk)
    return h.hexdigest()


def _plan_roots(plan_path):
    """与 morph_apply 相同：当前目录 + 计划文件所在目录向上最多 3 级。"""
    roots = [os.getcwd()]
    if not plan_path:
        return roots
    base = os.path.dirname(os.path.abspath(plan_path))
    while len(roots) < 4:
        if base not in roots:
            roots.append(base)
        parent = os.path.dirname(base)
        if parent == base:
            break
        base = parent
    return roots


def _resolve(value, roots):
    """按候选基准解析相对路径；返回 (根, 绝对路径)。"""
    if not value:
        return roots[0], None
    if os.path.isabs(value):
        return roots[0], os.path.abspath(value)
    for root in roots:
        candidate = os.path.abspath(os.path.join(root, value))
        if os.path.exists(candidate):
            if root != roots[0]:
                print(f"[info] 相对路径 {value!r} 按 {root} 解析")
            return root, candidate
    return roots[0], os.path.abspath(os.path.join(roots[0], value))


def iter_shapes(shapes):
    for shape in shapes:
        yield shape
        if hasattr(shape, "shapes"):
            yield from iter_shapes(shape.shapes)


def _shapes_on(slide, name):
    return [shape for shape in iter_shapes(slide.shapes) if shape.name == name]


def _shape_on(slide, name):
    matches = _shapes_on(slide, name)
    return matches[0] if matches else None


def _transition_checks(slide):
    el = slide._element
    ac = None
    for cand in el.findall(MC + "AlternateContent"):
        if cand.find(".//" + P + "transition") is not None:
            ac = cand
            break
    if ac is None:
        return False, "no AlternateContent"
    if el.find(P + "transition") is not None:
        return False, "duplicate direct p:transition alongside mc:AlternateContent"
    choice = ac.find(MC + "Choice")
    if choice is None:
        return False, "no mc:Choice"
    if choice.get("Requires") != "p159":
        return False, f"Requires={choice.get('Requires')!r}"
    transition = choice.find(P + "transition")
    if transition is None:
        return False, "no p:transition in Choice"
    morph = transition.find(P159 + "morph")
    if morph is None:
        return False, "no p159:morph"
    if morph.get("option", "byObject") != "byObject":
        return False, f"option={morph.get('option')!r}"
    if next(el.iter(P14 + "morph"), None) is not None:
        return False, "p14:morph present"
    fallback = ac.find(MC + "Fallback")
    if fallback is None:
        return False, "no fade fallback"
    fallback_transition = fallback.find(P + "transition")
    if fallback_transition is None:
        return False, "no p:transition in Fallback"
    # F30：fallback 必须是 p:fade；p:cut / p:wipe 之类不是降级淡入。
    if fallback_transition.find(P + "fade") is None:
        got = [child.tag.rsplit("}", 1)[-1] for child in fallback_transition]
        return False, f"fallback 不是 p:fade（got={got or 'empty'}）"
    return True, "p159:morph + p:fade fallback"


def _photo_pages(prs):
    """整幅照片页：铺满整页、且这张图全篇只出现一两次（模板底图会出现很多次）。

    返回 ``(pages, failures)``。读不出图片内容时**不能**用 ``id(sh)`` 伪造身份：
    每页的形状对象都不同，``id()`` 会把同一张模板底图的每一页都当成独立图片，
    于是每页都被误判成整幅照片页。身份读取失败改为登记一条带页号/形状名的
    FAIL 检查（由 :func:`audit` 完成），不再猜。
    """
    slide_area = (prs.slide_width / 914400) * (prs.slide_height / 914400)
    seen = {}
    failures = []
    for index, slide in enumerate(prs.slides, 1):
        for sh in slide.shapes:
            if sh.shape_type != 13:
                continue
            if sh.width is None or sh.height is None:
                continue
            box_area = (sh.width / 914400) * (sh.height / 914400)
            if box_area < 0.90 * slide_area:
                continue
            try:
                key = hash(sh.image.blob)
            except Exception as exc:  # 图片内容边界：记录上下文后登记 FAIL
                failures.append({
                    "page": index,
                    "shape": str(sh.name),
                    "reason": f"{type(exc).__name__}: {exc}",
                })
                continue
            seen.setdefault(key, []).append(index)
    pages = set()
    for key, pages_using in seen.items():
        if len(pages_using) <= 2:
            pages.update(pages_using)
    return pages, failures


def _inspect_entrance(path, *, explicit):
    """复用 inspect_deck 的 entrance_coverage 结论，返回 (status, detail)。

    - ``explicit=True``：路径来自 ``--inspect``，不存在/无法解析/不是报告 → FAIL
      （契约 §4.1 规则 2：显式传入的缺失输入不能当“没传”）；
    - ``explicit=False``：自动查找的产物，不存在或缺 entrance_coverage → INCOMPLETE
      （契约 §4.1 规则 3：缺证据不得当 PASS）。
    """
    if not path:
        return (INCOMPLETE,
                "未找到 inspect_after_morph.json（自动查找）；entrance_coverage 未验证")
    if not os.path.exists(path):
        if explicit:
            return FAIL, f"--inspect 指定的文件不存在：{path}"
        return INCOMPLETE, f"自动查找的 inspect 报告不存在：{path}"
    try:
        data = load_json(path)
    except Exception as exc:
        if explicit:
            return FAIL, f"--inspect 指定的文件无法读取：{exc}"
        return INCOMPLETE, f"自动查找到的 inspect 报告无法读取：{exc}"
    checks = data.get("checks") if isinstance(data, dict) else None
    if not isinstance(checks, list):
        if explicit:
            return FAIL, f"--inspect 不是 inspect_deck 报告（缺 checks 列表）：{path}"
        return (INCOMPLETE,
                f"自动查找到的 {path} 不是 inspect_deck 报告（缺 checks 列表）")
    entry = next((c for c in checks
                  if isinstance(c, dict) and c.get("name") == "entrance_coverage"), None)
    if entry is None:
        where = "--inspect" if explicit else "自动查找到的 inspect 报告"
        return (INCOMPLETE,
                f"{where}（{path}）没有 entrance_coverage 检查：inspect_deck 未运行"
                "或版本过旧，入口覆盖未验证")
    detail = str(entry.get("detail") or "")[:300] or "clean"
    status = entry.get("status")
    if status in _STATUSES:
        return status, detail
    return (PASS if entry.get("ok") else FAIL), detail


def _find_inspect_path(explicit, json_path, plan_path):
    """--inspect 优先；否则在 --json 输出目录、计划文件目录找 inspect_after_morph.json。

    返回 ``(path, source)``，source ∈ {"explicit", "auto"}；自动查找未命中时 path 为 None。
    """
    if explicit:
        path = os.path.abspath(explicit)
        if not os.path.exists(path):
            print(f"[fail] --inspect 指定的文件不存在：{path}")
        return path, "explicit"
    roots = []
    for value in (json_path, plan_path):
        if not value:
            continue
        root = os.path.dirname(os.path.abspath(value))
        if root not in roots:
            roots.append(root)
    for root in roots:
        for fname in ("inspect_after_morph.json", "inspect.json", "audit.json"):
            candidate = os.path.join(root, fname)
            if os.path.exists(candidate):
                return candidate, "auto"
    return None, "auto"


def audit(plan, deck=None, plan_path=None, use_com=True, inspect_path=None,
          inspect_source=None):
    """执行结构 + COM 验收，返回四态检查项列表（契约 §4.3）。"""
    checks = []

    def add_status(name, status, detail="", *, required=True, exempt_reason=None):
        item = _check(name, status, detail, required=required,
                      exempt_reason=exempt_reason)
        checks.append(item)
        label = {PASS: "ok  ", FAIL: "FAIL", INCOMPLETE: "skip", EXEMPT: "exem"}[status]
        print(f"CHECK {label} {name} {detail}")
        return item["ok"]

    def add(name, ok, detail="", *, required=True):
        """兼容旧调用：ok=True → PASS，ok=False → FAIL。"""
        return add_status(name, PASS if ok else FAIL, detail, required=required)

    if deck:
        deck = os.path.abspath(deck)
    else:
        _, deck = _resolve(plan.get("deck"), _plan_roots(plan_path))
    if not deck:
        add("open_pptx", False, "plan.deck 为空，且未用 --deck 指定")
        return checks
    try:
        prs = Presentation(deck)
        add("open_pptx", True, f"slides={len(prs.slides)}")
    except Exception as exc:
        add("open_pptx", False, exc)
        return checks

    morph_slides = [int(x) for x in (plan.get("slides") or [])]
    tracks = plan.get("tracks") or []
    added = {(int(i["slide"]), str(i["shape"]))
             for i in (plan.get("add_entrances") or [])}

    count = len(prs.slides)
    asked = set(morph_slides)
    for track in tracks:
        asked.update(int(k) for k in track["members"])
    bad_pages = sorted(index for index in asked if not 1 <= index <= count)
    add("plan_pages_in_range", not bad_pages,
        f"out={bad_pages} deck={count}" if bad_pages
        else f"max={max(asked) if asked else 0} deck={count}")
    if bad_pages:
        return checks

    for index in morph_slides:
        ok, detail = _transition_checks(prs.slides[index - 1])
        add(f"p{index:02d}_p159_morph", ok, detail)

    for track in tracks:
        name = track["name"]
        members = {int(k): v for k, v in track["members"].items()}
        slides = sorted(members)
        gaps = [(a, b) for a, b in zip(slides, slides[1:]) if b - a > 1]
        add(f"track_{name}_continuous", not gaps,
            "clean" if not gaps else f"gaps={gaps}")

        for index in slides:
            matched_shapes = _shapes_on(prs.slides[index - 1], name)
            add(f"track_{name}_p{index:02d}_exists", bool(matched_shapes),
                f"found={len(matched_shapes)}" if matched_shapes else f"missing (was {members[index]})")
            if matched_shapes:
                in_group = any(
                    any(parent.tag == qn("p:grpSp") for parent in sh._element.iterancestors())
                    for sh in matched_shapes
                )
                add(f"track_{name}_p{index:02d}_not_grouped", not in_group,
                    "top-level" if not in_group
                    else "在组合内，Morph 不会单独匹配组内子元素；请先取消组合")
                is_gf = any(sh._element.tag == qn("p:graphicFrame") for sh in matched_shapes)
                add(f"track_{name}_p{index:02d}_not_graphic_frame", not is_gf,
                    "ok" if not is_gf else "p:graphicFrame（原生图表/表格）不能参与 Morph 插值")
            if matched_shapes and track.get("convert_pictures", True):
                is_pic = any(sh._element.tag == qn("p:pic") for sh in matched_shapes)
                tags = sorted({sh._element.tag.rsplit("}", 1)[-1] for sh in matched_shapes})
                add(f"track_{name}_p{index:02d}_not_pic", not is_pic,
                    ",".join(f"p:{t}" for t in tags) if not is_pic else "still p:pic — Morph 不会插值几何")

        for index in slides[1:]:
            add(f"track_{name}_p{index:02d}_is_morph_destination",
                index in morph_slides,
                "ok" if index in morph_slides else "slide 不在 plan.slides，切换不是平滑")

    exclude_raw = plan.get("exclude", [])
    exclude_remaining = 0
    for index, slide in enumerate(prs.slides, start=1):
        if isinstance(exclude_raw, dict):
            names = [k for k, v in exclude_raw.items() if index in [int(x) for x in v]]
        else:
            names = list(exclude_raw)
        for name in names:
            if _shape_on(slide, name) is not None:
                exclude_remaining += 1
                add(f"p{index:02d}_excluded_{name}", False,
                    "原始名字还在，平滑可能把它误配成飞行动画")
    add("exclude_names_prefixed", exclude_remaining == 0,
        f"remaining={exclude_remaining}")

    hero_tracks = [t for t in tracks if t["name"].startswith("!!hero")]
    if hero_tracks:
        per_page = {}
        allow_photo = set()
        for track in hero_tracks:
            for key in track["members"]:
                page = int(key)
                per_page.setdefault(page, []).append(track["name"])
                if track.get("allow_photo"):
                    allow_photo.add(page)
        dup = {p: names for p, names in per_page.items() if len(names) > 1}
        add("hero_unique_per_page", not dup, "clean" if not dup else f"同一页有多条主块轨道：{dup}")
        photos, photo_failures = _photo_pages(prs)
        for failure in photo_failures:
            # 身份读不出就不猜：显式 FAIL，并带上页号与形状名，便于定位到具体图片。
            add(f"photo_identity_p{failure['page']:02d}_{failure['shape']}", False,
                f"p{failure['page']} 形状 {failure['shape']!r} 读不出图片内容"
                f"（{failure['reason']}），无法判断是否整幅照片页")
        on_photo = sorted(p for p in per_page if p in photos and p not in allow_photo)
        add("hero_not_on_photo_pages", not on_photo,
            "clean" if not on_photo
            else f"整幅照片页上有主块：{on_photo}（确需让照片变形时给轨道加 allow_photo）")

    rail_track = next((t for t in tracks if t["name"] == "!!rail"), None)
    if rail_track:
        heights = []
        for key in sorted(rail_track["members"], key=int):
            shape = _shape_on(prs.slides[int(key) - 1], rail_track["name"])
            if shape is not None and shape.height is not None:
                heights.append((int(key), round(shape.height / 914400, 3)))
        rises = all(b[1] >= a[1] - 1e-6 for a, b in zip(heights, heights[1:]))
        distinct = len({h for _, h in heights})
        complete = len(heights) == len(rail_track["members"])
        add("rail_monotonic", complete and rises and distinct >= min(3, len(heights)),
            (f"missing={len(rail_track['members']) - len(heights)} " if not complete else "")
            + f"{'nondecreasing' if rises else 'not monotonic'} distinct={distinct} "
            f"h={heights[0][1] if heights else '-'}→{heights[-1][1] if heights else '-'}in")

    clicks = 0
    dangling = 0
    invalid = []
    for index, slide in enumerate(prs.slides, start=1):
        el = slide._element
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
        for node in el.iter(qn("p:spTgt")):
            raw = node.get("spid")
            try:
                spid = int(raw)
            except (TypeError, ValueError):
                invalid.append(f"p{index}:{raw!r}")
                continue
            if spid not in ids:
                dangling += 1
    add("no_click_triggers", clicks == 0, f"click_nodes={clicks}")
    add("sptgt_resolvable", dangling == 0 and not invalid,
        f"dangling={dangling} invalid={len(invalid)}"
        + (f" {'; '.join(invalid[:4])}" if invalid else ""))

    # F28/F31：入口覆盖证据。自动查找不到 → INCOMPLETE；显式 --inspect 缺失 → FAIL。
    status, detail = _inspect_entrance(
        inspect_path, explicit=(inspect_source == "explicit"))
    add_status("inspect_entrance_coverage", status, detail)

    # F29：no-op 只对「单页 deck + 没有任何多页链」成立。空 slides 里只要有一条
    # 跨页轨道（≥2 成员）就仍有 Morph 工作；多页 deck 的空 plan 判 FAIL。
    has_chain = any(len(track.get("members") or {}) >= 2 for track in tracks)
    if not morph_slides and not has_chain:
        if count > 1:
            add("noop", False,
                f"空 plan 但 deck 有 {count} 页：没有多页 Morph 链，Morph 被整段跳过，"
                "不能判为完整通过")
            return checks
        add("noop", True, "plan 没有 morph 页/跨页轨道，单页 deck 无 COM 可验")
        return checks

    if not use_com:
        add_status("com_checks_skipped", INCOMPLETE,
                   "未验证 EntryEffect / Duration / 入场（--no-com），本次审核不完整",
                   required=True)
        print("[warn] 已跳过 COM 检查：本次只做了结构验收，结论不完整")
        return checks

    # 优先复用 inspect.json 中带 sha256 校验的 COM 快照，避免重复冷启动 PowerPoint COM
    snap_slides = None
    if inspect_path and os.path.isfile(inspect_path):
        try:
            insp_data = load_json(inspect_path)
            snap = insp_data.get("comSnapshot") if isinstance(insp_data, dict) else None
            if (isinstance(snap, dict)
                    and snap.get("deckSha256")
                    and snap.get("deckSha256") == _file_sha256(deck)
                    and isinstance(snap.get("slides"), list)
                    and len(snap["slides"]) == count):
                snap_slides = {int(s["slide"]): s for s in snap["slides"] if isinstance(s, dict)}
        except Exception:
            snap_slides = None

    if snap_slides is not None:
        duration = float(plan.get("duration", 1.0))
        for index in morph_slides:
            sdata = snap_slides.get(index) or {}
            entry = sdata.get("entryEffect")
            got_duration = sdata.get("duration")
            add(f"com_p{index:02d}_morph_entry", entry == MORPH_EFFECT,
                f"EntryEffect={entry} expect={MORPH_EFFECT} (cached)")
            add(f"com_p{index:02d}_duration",
                got_duration is not None and abs(float(got_duration) - duration) <= 0.06,
                f"{float(got_duration):.2f}s expect={duration:.2f}s (cached)" if got_duration is not None
                else f"missing expect={duration:.2f}s")

        for track in tracks:
            name = track["name"]
            members = sorted(int(k) for k in track["members"])
            if not members:
                add(f"track_{name}_members", False, "members 为空")
                continue
            first = members[0]
            has_source = False
            if first > 1:
                prev_shapes = (snap_slides.get(first - 1) or {}).get("shapes") or []
                has_source = name in prev_shapes
            for index in members:
                if index not in morph_slides:
                    continue
                effs = (snap_slides.get(index) or {}).get("effects") or []
                names = [str(e.get("shape", "")) for e in effs]
                has_effect = name in names
                if index == first and not has_source:
                    add(f"com_p{index:02d}_{name}_chain_start_entrance", has_effect,
                        "有入场" if has_effect
                        else "链起点没有入场，会以终态突然出现；用 add_entrances 补一个")
                elif index == first and has_source:
                    add(f"com_p{index:02d}_{name}_no_entrance", not has_effect,
                        "clean" if not has_effect else "首成员上一页已有源，不应再补入场")
                elif has_effect and (index, name) not in added:
                    add(f"com_p{index:02d}_{name}_no_entrance", False,
                        "目标端仍有入场动画，会让平滑接不住")
                else:
                    add(f"com_p{index:02d}_{name}_no_entrance", True, "clean")

        trigger_bad = []
        for index in morph_slides:
            for e in (snap_slides.get(index) or {}).get("effects") or []:
                if int(e.get("trigger", 0)) != 2:
                    trigger_bad.append(f"p{index}:{e.get('shape')}")
        add("com_triggers_with_previous", not trigger_bad,
            "clean" if not trigger_bad else "; ".join(trigger_bad[:6]))
        return checks

    try:
        import com_utils
        with com_utils.PowerPointSession() as session:
            pres = session.open_presentation(deck, read_only=True, with_window=False)
            duration = float(plan.get("duration", 1.0))

            for index in morph_slides:
                transition = pres.Slides(index).SlideShowTransition
                entry = int(transition.EntryEffect)
                got_duration = float(transition.Duration)
                add(f"com_p{index:02d}_morph_entry", entry == MORPH_EFFECT,
                    f"EntryEffect={entry} expect={MORPH_EFFECT}")
                add(f"com_p{index:02d}_duration",
                    abs(got_duration - duration) <= 0.06,
                    f"{got_duration:.2f}s expect={duration:.2f}s")

            for track in tracks:
                name = track["name"]
                members = sorted(int(k) for k in track["members"])
                if not members:
                    add(f"track_{name}_members", False, "members 为空")
                    continue
                first = members[0]
                has_source = False
                if first > 1:
                    prev_shapes = pres.Slides(first - 1).Shapes
                    has_source = any(
                        str(prev_shapes.Item(pos).Name) == name
                        for pos in range(1, prev_shapes.Count + 1)
                    )
                for index in members:
                    if index not in morph_slides:
                        continue
                    seq = pres.Slides(index).TimeLine.MainSequence
                    names = [str(seq.Item(position).Shape.Name)
                             for position in range(1, seq.Count + 1)]
                    has_effect = name in names
                    if index == first and not has_source:
                        add(f"com_p{index:02d}_{name}_chain_start_entrance", has_effect,
                            "有入场" if has_effect
                            else "链起点没有入场，会以终态突然出现；用 add_entrances 补一个")
                    elif index == first and has_source:
                        add(f"com_p{index:02d}_{name}_no_entrance", not has_effect,
                            "clean" if not has_effect else "首成员上一页已有源，不应再补入场")
                    elif has_effect and (index, name) not in added:
                        add(f"com_p{index:02d}_{name}_no_entrance", False,
                            "目标端仍有入场动画，会让平滑接不住")
                    else:
                        add(f"com_p{index:02d}_{name}_no_entrance", True, "clean")

            trigger_bad = []
            for index in morph_slides:
                seq = pres.Slides(index).TimeLine.MainSequence
                for position in range(1, seq.Count + 1):
                    effect = seq.Item(position)
                    if int(effect.Timing.TriggerType) != 2:
                        trigger_bad.append(f"p{index}:{effect.Shape.Name}")
            add("com_triggers_with_previous", not trigger_bad,
                "clean" if not trigger_bad else "; ".join(trigger_bad[:6]))
            session.close_presentation(pres)
    except Exception as exc:
        add("com_checks", False, f"PowerPoint COM 不可用：{exc}")

    return checks


def _emit_report(args, checks, deck):
    """写 JSON、打印摘要、返回退出码（契约 §4.2/§4.3）。"""
    summary = summarize(checks)
    skipped = (["com"] if any(c.get("name") == "com_checks_skipped" for c in checks)
               else [])
    report = {
        "plan": args.plan,
        "deck": deck,
        "checks": checks,
        "failed": summary["failed"],
        "incomplete": summary["incomplete"],
        "exempt": summary["exempt"],
        "requiredMissing": summary["requiredMissing"],
        "deliverable": summary["deliverable"],
        "skipped": skipped,
    }
    if args.json:
        try:
            os.makedirs(os.path.dirname(os.path.abspath(args.json)), exist_ok=True)
            safeio.atomic_write_json(args.json, report,
                                     backup_suffix=".pre-audit")
        except Exception as exc:
            print(f"[fail] 写入 {args.json} 失败：{exc}")
            return 1
    print(f"SUMMARY fail={summary['failed']} incomplete={summary['incomplete']} "
          f"exempt={summary['exempt']} skipped={len(skipped)} "
          f"deliverable={'true' if summary['deliverable'] else 'false'}")
    return 1 if summary["failed"] else 0


def main(argv=None):
    ap = argparse.ArgumentParser(description="平滑（Morph）专项验收")
    ap.add_argument("--plan", required=True)
    ap.add_argument("--deck", help="覆盖 plan.deck")
    ap.add_argument("--json", help="把结果写成 JSON")
    ap.add_argument("--no-com", action="store_true", help="只做结构验收，跳过 PowerPoint COM")
    ap.add_argument("--inspect", help="inspect_deck 的 inspect_after_morph.json；默认在同目录查找")
    args = ap.parse_args(argv)

    try:
        plan = load_json(args.plan)
        if not isinstance(plan, dict):
            raise ValueError(f"plan 顶层应为 JSON 对象，实际是 {type(plan).__name__}")
    except Exception as exc:
        print(f"[fail] 无法读取 plan {args.plan}：{exc}")
        checks = [_check("load_plan", FAIL, f"{type(exc).__name__}: {exc}")]
        return _emit_report(args, checks, args.deck)

    if args.deck:
        report_deck = os.path.abspath(args.deck)
    else:
        _, report_deck = _resolve(plan.get("deck"), _plan_roots(args.plan))

    inspect_path, inspect_source = _find_inspect_path(
        args.inspect, args.json, args.plan)
    try:
        checks = audit(plan, args.deck, args.plan, not args.no_com,
                       inspect_path, inspect_source)
    except Exception as exc:
        # 契约 §0.2：库/运行异常转成 [fail] + 退出码 1，不让 traceback 结束进程。
        print(f"[fail] 审核过程出错：{type(exc).__name__}: {exc}")
        checks = [_check("audit_error", FAIL, f"{type(exc).__name__}: {exc}")]

    return _emit_report(args, checks, report_deck)


if __name__ == "__main__":
    sys.exit(main())
