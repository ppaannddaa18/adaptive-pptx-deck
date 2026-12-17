#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""morph_apply.py —— 把“贯穿式平滑（Morph）”写进 PPTX。

做什么：
1. 备份；在副本上工作，deck 与 spec 成组原子提交，成功后替换交付文件。
2. 按计划把每页的成员形状改成统一的 `!!track` 名字；跨页重名的危险形状加 `!` 前缀。
3. 把轨道里的图片（`<p:pic>`）换成同尺寸、同图片填充的 `<p:sp>`——PowerPoint 不会在
   pic 与 sp 之间插值几何，换壳后才会真正移动（渲染不变）。
4. 用 PowerPoint COM 删除目标页上这些形状的入场动画；按计划补回链起点的入场。
5. 用 COM 写切换：`SlideShowTransition.EntryEffect = 3954`（Morph）、`Duration`。
   PowerPoint 会自己写 canonical 的 p159 XML 与 fade fallback，不要手拼 p14。
6. 在内存里同步 anim_spec.json（删掉被删的效果、改名、补回新增入场、重算 totalMs），
   再与 deck 字节一起成组提交；不在 deck 替换前单独改写 spec。

计划文件（morph.json）字段见 references/morph.md。
"""
from __future__ import annotations

import argparse
import copy
import json
import os
import shutil
import sys

from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

import ooxml_utils  # noqa: E402
import safeio  # noqa: E402  —— scripts 目录下的写入安全库（契约 §2/§3）

MORPH_EFFECT = 3954
DIRECTIONAL = ooxml_utils.DIRECTIONAL_EFFECTS
EFFECT_NAMES = ooxml_utils.EFFECT_NAMES


def load_json(path):
    with open(path, "r", encoding="utf-8") as fh:
        return json.load(fh)


def _plan_roots(plan_path):
    """相对路径的候选基准：当前目录，以及计划文件所在目录向上最多 3 级。

    文档的布局是计划在 out/build/、deck 在 out/，所以真正的基准通常是项目根目录，
    而不是计划目录本身；逐级向上既覆盖这种布局，也不会凭空造路径。
    """
    roots = [os.getcwd()]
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
    """按候选基准解析相对路径；返回 (根, 绝对路径)。绝对路径原样使用。"""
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


def _assert_writable(path):
    try:
        with open(path, "r+b"):
            pass
    except OSError as exc:
        raise RuntimeError(
            f"无法写入 {path}：文件可能正在 PowerPoint 中打开。请先关闭 PowerPoint 再重试。"
        ) from exc


def _iter_shapes(shapes):
    """递归遍历形状，包含组合内的子形状。"""
    for shape in shapes:
        yield shape
        if hasattr(shape, "shapes"):
            yield from _iter_shapes(shape.shapes)


def _pic_to_sp(pic, *, fallback_box=None):
    """把 <p:pic> 变成同尺寸、同图片填充的 <p:sp>；不改关系 ID，不改渲染。

    除 xfrm/blipFill 外，图片自带的描边与阴影/发光（a:ln、a:effectLst）、3D 也一并搬过去。
    只搬 xfrm + blipFill 会丢效果，而且差异面积小，render_qa 的 0.1% 阈值未必能发现。
    若原图片为继承版式几何的占位符（缺少显式 a:xfrm），用 ``fallback_box`` 显式物化
    ``<a:xfrm>``，避免脱去占位符身份后退化为 0×0。
    """
    nv = pic.find(qn("p:nvPicPr"))
    cnv = nv.find(qn("p:cNvPr"))
    sp_pr = pic.find(qn("p:spPr"))
    blip_fill = pic.find(qn("p:blipFill"))
    if blip_fill is None:
        raise RuntimeError("图片缺少 p:blipFill，无法换壳")

    sp = etree.Element(qn("p:sp"))
    nv_sp = etree.SubElement(sp, qn("p:nvSpPr"))
    cnv_new = etree.SubElement(nv_sp, qn("p:cNvPr"))
    for attr in ("id", "name", "descr", "title", "hidden"):
        if cnv.get(attr) is not None:
            cnv_new.set(attr, cnv.get(attr))
    etree.SubElement(nv_sp, qn("p:cNvSpPr"))
    etree.SubElement(nv_sp, qn("p:nvPr"))

    # a:spPr 子元素顺序：xfrm → 几何 → 填充 → ln → effectLst → effectDag → scene3d → sp3d → extLst
    sp_pr_new = etree.Element(qn("p:spPr"))
    sp.append(sp_pr_new)
    xfrm = sp_pr.find(qn("a:xfrm")) if sp_pr is not None else None
    if xfrm is not None:
        sp_pr_new.append(copy.deepcopy(xfrm))
    elif fallback_box is not None:
        left_emu, top_emu, width_emu, height_emu = fallback_box
        xfrm_el = etree.SubElement(sp_pr_new, qn("a:xfrm"))
        off = etree.SubElement(xfrm_el, qn("a:off"))
        off.set("x", str(int(left_emu)))
        off.set("y", str(int(top_emu)))
        ext = etree.SubElement(xfrm_el, qn("a:ext"))
        ext.set("cx", str(max(1, int(width_emu))))
        ext.set("cy", str(max(1, int(height_emu))))
    # 完整继承原 <p:pic> 的裁剪遮罩几何（ellipse / roundRect / custGeom），避免异形图变尖角矩形
    orig_geom = None
    if sp_pr is not None:
        orig_geom = sp_pr.find(qn("a:custGeom"))
        if orig_geom is None:
            orig_geom = sp_pr.find(qn("a:prstGeom"))
    if orig_geom is not None:
        sp_pr_new.append(copy.deepcopy(orig_geom))
    else:
        prst = etree.SubElement(sp_pr_new, qn("a:prstGeom"))
        prst.set("prst", "rect")
        etree.SubElement(prst, qn("a:avLst"))

    fill = etree.Element(qn("a:blipFill"))
    for key, value in blip_fill.attrib.items():
        fill.set(key, value)
    for child in blip_fill:
        fill.append(copy.deepcopy(child))
    sp_pr_new.append(fill)

    line = sp_pr.find(qn("a:ln")) if sp_pr is not None else None
    if line is not None:
        sp_pr_new.append(copy.deepcopy(line))
    else:
        ln = etree.SubElement(sp_pr_new, qn("a:ln"))
        etree.SubElement(ln, qn("a:noFill"))
    if sp_pr is not None:
        for tag in ("a:effectLst", "a:effectDag", "a:scene3d", "a:sp3d", "a:extLst"):
            node = sp_pr.find(qn(tag))
            if node is not None:
                sp_pr_new.append(copy.deepcopy(node))

    tx = etree.SubElement(sp, qn("p:txBody"))
    etree.SubElement(tx, qn("a:bodyPr"))
    etree.SubElement(tx, qn("a:lstStyle"))
    etree.SubElement(tx, qn("a:p"))
    return sp


def _excludes_for(plan, slide_index):
    raw = plan.get("exclude", [])
    if isinstance(raw, dict):
        names = set()
        for key, slides in raw.items():
            if slide_index in [int(s) for s in slides]:
                names.add(key)
        return names
    return set(raw)


def _rename_and_convert(deck, plan):
    prs = Presentation(deck)
    slide_count = len(prs.slides)
    bad_pages = sorted({
        int(page)
        for track in plan["tracks"]
        for page in track["members"]
        if not 1 <= int(page) <= slide_count
    })
    if bad_pages:
        raise RuntimeError(
            f"track.members 里的页超出范围：{bad_pages}（文件共 {slide_count} 页）")
    renamed = 0
    converted = 0
    exclude_seen = set()

    for index, slide in enumerate(prs.slides, start=1):
        by_name = {}
        for shape in slide.shapes:
            by_name.setdefault(shape.name, []).append(shape)

        excluded = _excludes_for(plan, index)
        members_here = {
            track["members"].get(str(index))
            for track in plan["tracks"]
            if track["members"].get(str(index))
        }
        overlap = excluded & members_here
        if overlap:
            raise RuntimeError(f"第 {index} 页同一形状既在轨道里又被排除：{sorted(overlap)}")

        for old in sorted(excluded):
            shapes = [shape for shape in slide.shapes if shape.name == old]
            if not shapes:
                nested = {shape.name for shape in _iter_shapes(slide.shapes)}
                if "!" + old in nested:
                    exclude_seen.add(old)
                elif old in nested:
                    raise RuntimeError(
                        f"第 {index} 页的排除形状 {old} 在组合内，无法加 ! 前缀；请先取消组合")
                continue  # 这个形状不一定每页都有
            exclude_seen.add(old)
            renamed_here = set()
            for shape in shapes:
                new = "!" + old
                conflict = [
                    other for other in slide.shapes
                    if other.name == new and id(other._element) not in renamed_here
                ]
                if conflict:
                    raise RuntimeError(f"第 {index} 页已有名为 {new} 的形状，无法排除 {old}")
                shape.name = new
                renamed_here.add(id(shape._element))
                renamed += 1

        for track in plan["tracks"]:
            old = track["members"].get(str(index), track["members"].get(index))
            if not old:
                continue
            target = track["name"]
            shapes = list(by_name.get(old) or [])
            if not shapes:
                nested = [shape for shape in _iter_shapes(slide.shapes) if shape.name == old]
                if nested:
                    raise RuntimeError(
                        f"第 {index} 页的轨道成员 {old} 在组合内；"
                        "PowerPoint 不会对组内子元素做 Morph，请先取消组合")
                # 幂等：上一次已经改过名
                shapes = list(by_name.get(target) or [])
                if not shapes:
                    raise RuntimeError(
                        f"第 {index} 页找不到轨道 {target} 的成员：{old}"
                    )
            else:
                # F27：同一页可能有多个同名成员（复制页、手工改稿都常见）。
                # 只改名/换壳 shapes[0] 会让其余同名形状留在旧名字上，deck 与 spec
                # 对不上（inspect 的 target_set_match 会报缺口，其余形状也不会跟着
                # 平滑）。轨道成员按名字认领，因此同名成员全部纳入同一条轨道。
                if old != target and (by_name.get(target) or []):
                    raise RuntimeError(f"第 {index} 页轨道名冲突：{target}")
                changed = 0
                for shape in shapes:
                    if shape.name != target:
                        shape.name = target
                        changed += 1
                renamed += changed
                if old != target:
                    if len(shapes) > 1:
                        print(f"[info] 第 {index} 页有 {len(shapes)} 个同名成员 {old}，"
                              f"已全部纳入轨道 {target}")
                    by_name[old] = []
                    existing = by_name.setdefault(target, [])
                    known = {id(shape._element) for shape in existing}
                    existing.extend(shape for shape in shapes
                                    if id(shape._element) not in known)
            for shape in shapes:
                if shape._element.tag == qn("p:graphicFrame"):
                    raise RuntimeError(
                        f"第 {index} 页的轨道 {target} 成员 {shape.name} 是 p:graphicFrame（原生图表/表格）；"
                        "PowerPoint 不能对 GraphicFrame 与 p:sp 做 Morph 几何插值，请移出轨道"
                    )
                if (track.get("convert_pictures", True)
                        and shape._element.tag == qn("p:pic")):
                    fallback_box = None
                    try:
                        if all(v is not None for v in (shape.left, shape.top, shape.width, shape.height)):
                            fallback_box = (shape.left, shape.top, shape.width, shape.height)
                    except Exception:
                        fallback_box = None
                    sp = _pic_to_sp(shape._element, fallback_box=fallback_box)
                    shape._element.getparent().replace(shape._element, sp)
                    converted += 1

    raw = plan.get("exclude", [])
    missing = [old for old in (raw.keys() if isinstance(raw, dict) else raw)
               if old not in exclude_seen]
    if missing:
        # F26：全篇都不存在的排除名通常是拼错或计划过期。照常成功会让这些形状
        # 留在原轨道里被平滑误配，必须显式失败。
        raise RuntimeError(
            f"exclude 里的形状全篇都没找到：{missing}；"
            "排除名单拼错或形状已被删除时不能静默继续")
    prs.save(deck)
    return renamed, converted


def _apply_com_on_pres(
    pres,
    plan,
    *,
    skip_add_entrances: bool = False,
    clear_other_entrances: bool = False,
    delay_overrides: dict[tuple[int, str], int] | None = None,
):
    """在已打开的 PowerPoint 演示文稿对象上写入 Morph 切换与轨道入场调整。"""
    track_names = {track["name"] for track in plan["tracks"]}
    morph_slides = [int(x) for x in plan["slides"]]
    duration = float(plan.get("duration", 1.0))
    added = set()
    warnings = []
    delay_overrides = delay_overrides or {}

    slide_count = pres.Slides.Count
    bad = [index for index in morph_slides if not 1 <= index <= slide_count]
    if bad:
        raise RuntimeError(f"plan.slides 超出范围：{bad}（文件共 {slide_count} 页）")

    if clear_other_entrances:
        for index in range(1, slide_count + 1):
            seq = pres.Slides(index).TimeLine.MainSequence
            while seq.Count:
                seq.Item(seq.Count).Delete()
    elif plan.get("remove_entrances", True):
        for index in morph_slides:
            seq = pres.Slides(index).TimeLine.MainSequence
            for position in range(seq.Count, 0, -1):
                effect = seq.Item(position)
                if str(effect.Shape.Name) in track_names:
                    effect.Delete()

    if not skip_add_entrances:
        for item in plan.get("add_entrances", []):
            index = int(item["slide"])
            name = str(item["shape"])
            if not 1 <= index <= slide_count:
                raise RuntimeError(f"add_entrances 指向不存在的页：{index}（共 {slide_count} 页）")
            slide = pres.Slides(index)
            shape = None
            for candidate in slide.Shapes:
                if str(candidate.Name) == name:
                    shape = candidate
                    break
            if shape is None:
                raise RuntimeError(f"第 {index} 页找不到补入场的形状：{name}")
            seq = slide.TimeLine.MainSequence
            for position in range(seq.Count, 0, -1):
                effect = seq.Item(position)
                if str(effect.Shape.Name) == name:
                    effect.Delete()
            effect = seq.AddEffect(shape, int(item["effectId"]), 0, 2, -1)
            direction = item.get("direction")
            if direction and int(item["effectId"]) in DIRECTIONAL:
                # F25：PowerPoint 可能静默忽略 Direction 写入，写后必须读回验证。
                expected = int(direction)
                try:
                    effect.EffectParameters.Direction = expected
                except Exception as exc:
                    raise RuntimeError(
                        f"{index}:{name} 方向写入失败（expect={expected}）：{exc}"
                    ) from exc
                try:
                    got_direction = int(effect.EffectParameters.Direction)
                except Exception as exc:
                    raise RuntimeError(
                        f"{index}:{name} 方向读回失败（expect={expected}）：{exc}"
                    ) from exc
                if got_direction != expected:
                    raise RuntimeError(
                        f"{index}:{name} 方向写入未生效：expect={expected} "
                        f"got={got_direction}")
            eff_delay_ms = int(delay_overrides.get((index, name), item["delayMs"]))
            eff_dur_ms = int(item["durationMs"])
            effect.Timing.Duration = float(eff_dur_ms) / 1000.0
            effect.Timing.TriggerDelayTime = float(eff_delay_ms) / 1000.0
            got_type = int(effect.EffectType)
            got_dur = int(round(effect.Timing.Duration * 1000))
            got_delay = int(round(effect.Timing.TriggerDelayTime * 1000))
            if got_type != int(item["effectId"]):
                raise RuntimeError(f"{index}:{name} 效果类型被改成 {got_type}")
            if abs(got_dur - eff_dur_ms) > 20 or abs(got_delay - eff_delay_ms) > 20:
                raise RuntimeError(
                    f"{index}:{name} 时长/延迟未生效：{got_dur}/{got_delay}"
                )
            added.add((index, name))

    for index in morph_slides:
        transition = pres.Slides(index).SlideShowTransition
        transition.EntryEffect = MORPH_EFFECT
        transition.Duration = duration
        if int(transition.EntryEffect) != MORPH_EFFECT:
            raise RuntimeError(f"第 {index} 页平滑切换写入失败")
        if abs(float(transition.Duration) - duration) > 0.05:
            raise RuntimeError(f"第 {index} 页切换时长写入失败")

    return added, warnings


def _apply_com(
    deck,
    plan,
    *,
    skip_add_entrances: bool = False,
    clear_other_entrances: bool = False,
    delay_overrides: dict[tuple[int, str], int] | None = None,
):
    import com_utils

    with com_utils.PowerPointSession() as session:
        pres = session.open_presentation(os.path.abspath(deck), read_only=False, with_window=False)
        added, warnings = _apply_com_on_pres(
            pres,
            plan,
            skip_add_entrances=skip_add_entrances,
            clear_other_entrances=clear_other_entrances,
            delay_overrides=delay_overrides,
        )
        pres.Save()
        session.close_presentation(pres)
    return added, warnings


def _sync_spec(plan, spec_path):
    """在内存里把 spec 同步成 deck 改后的样子；返回同步后的 dict。

    不写盘：deck 与 spec 必须由 ``main`` 一起交给 ``safeio.commit_files``
    成组提交（契约 §3.1/§3.2），否则会出现「spec 已改、deck 还没换」的半提交。
    ``spec_path`` 为 None 表示计划没有 spec；给了路径但文件不存在是显式输入缺失，
    按契约 §5.1.5 直接失败，不当成「没传」。
    """
    if not spec_path:
        return None
    path = spec_path
    if not os.path.isfile(path):
        raise RuntimeError(f"spec 不存在，无法同步：{path}")

    data = load_json(path)
    if not isinstance(data, dict) or not isinstance(data.get("slides"), list):
        raise RuntimeError(
            f"spec 结构异常，无法同步：{path}（顶层需为对象且含 slides 数组）")
    morph_slides = {int(x) for x in plan["slides"]}
    # 改名必须按页建表：同一个原形状名可能被拆成多段轨道（如 !!k_chapter 与
    # !!k_chapter2 的成员都叫 k_kicker），全局表会让后段覆盖前段。
    track_rename = {}
    for track in plan["tracks"]:
        for page, old in track["members"].items():
            track_rename[(int(page), old)] = track["name"]

    # exclude 支持全局列表与按页字典；按页排除只能改那一页，不能全篇一起改，
    # 否则其他页的 spec 会指向并不存在的 "!name"（inspect_deck 会报 target_set_match）。
    exclude_all = set()
    exclude_by_slide = {}
    raw_exclude = plan.get("exclude", [])
    if isinstance(raw_exclude, dict):
        for name, slides in raw_exclude.items():
            for page in slides:
                exclude_by_slide.setdefault(int(page), set()).add(name)
    else:
        exclude_all = set(raw_exclude)

    def mapped(index, old):
        if old in exclude_all or old in exclude_by_slide.get(index, set()):
            return "!" + old
        return track_rename.get((index, old), old)

    track_names = {track["name"] for track in plan["tracks"]}
    added = {(int(i["slide"]), str(i["shape"])) for i in plan.get("add_entrances", [])}
    remove = bool(plan.get("remove_entrances", True))

    # v2 spec 的补入场也要带族信息：它不是选效果的结果，但校验器会读
    model_v2 = str(data.get("selectionModel", "")).lower() == "v2"
    gestures = set(data.get("gestureFamilies") or [])

    def family_of(effect_id):
        for family, ids in (data.get("familyIds") or {}).items():
            if int(effect_id) in [int(x) for x in ids]:
                return family
        return None

    for slide in data["slides"]:
        if not isinstance(slide, dict):
            raise RuntimeError(f"spec.slides 里混入非对象条目：{path}")
        index = int(slide.get("slide", slide.get("index")))
        kept = []
        removed = []
        effects = slide.get("effects", slide.get("shapes", []))
        if not isinstance(effects, list):
            raise RuntimeError(f"spec 第 {index} 页 effects 不是数组：{path}")
        for entry in effects:
            if not isinstance(entry, dict):
                raise RuntimeError(f"spec 第 {index} 页 effects 里混入非对象条目：{path}")
            old = entry.get("shape", entry.get("name"))
            if old is None:
                kept.append(entry)
                continue
            new = mapped(index, old)
            if remove and index in morph_slides and new in track_names and (index, new) not in added:
                removed.append(new)
                continue
            if "shape" in entry:
                entry["shape"] = new
            if "name" in entry:
                entry["name"] = new
            kept.append(entry)

        for item in plan.get("add_entrances", []):
            if int(item["slide"]) != index:
                continue
            name = str(item["shape"])
            prev = next((e for e in kept
                         if e.get("shape", e.get("name")) == name), None)
            kept = [e for e in kept if e.get("shape", e.get("name")) != name]
            effect_id = int(item["effectId"])
            # 若 motion_spec --morph-plan 已生成该链起点 morph-entry 并经 _shift_component_gaps
            # 与组件成员同步前移，保留其已同步的 delayMs，避免破坏 component_chain_start_sync。
            eff_delay = (
                int(prev["delayMs"])
                if (prev and prev.get("role") == "morph-entry" and prev.get("delayMs") is not None)
                else int(item["delayMs"])
            )
            entry = {
                "shape": name,
                "effect": EFFECT_NAMES.get(effect_id, f"Effect{effect_id}"),
                "effectId": effect_id,
                "durationMs": int(item["durationMs"]),
                "delayMs": eff_delay,
                "direction": item.get("direction"),
                "role": "morph-entry",
                "reason": "链起点补入场，避免以终态直接出现",
            }
            if prev:
                for key in ("class", "unit", "beat", "from"):
                    if key in prev:
                        entry[key] = prev[key]
            if model_v2:
                family = family_of(effect_id)
                if family:
                    entry["family"] = family
                entry["gesture"] = bool(family and family in gestures)
                # 补入场由平滑决定（例如 rise 被换成 Wipe），不是族白名单选出来的
                entry["override"] = True
                if prev:
                    for key in ("tier", "bar"):
                        if key in prev:
                            entry[key] = prev[key]
                elif "class" not in entry and str(data.get("animMode") or "").lower() != "morph-only":
                    # 仅在常规动效模式下为缺失 prev 的补入场推断默认 class
                    low_name = name.lstrip("!").lower()
                    if low_name.startswith("t_title"):
                        entry["class"] = "title"
                    elif low_name.startswith(("k_", "rule")):
                        entry["class"] = "header"
                    elif low_name.startswith(("p_page", "rail")):
                        entry["class"] = "furniture"
                    else:
                        entry["class"] = "container"
            kept.append(entry)

        slide["effects"] = kept

        # 被平滑接管的形状不再有入场，但它们并不是“漏动画”。写进 allowedStatic，
        # 否则 inspect_deck 的 entrance_coverage 会把它们当成覆盖缺口。
        # 只要形状在该页的轨道里就算接管，不管它原本有没有入场（进度轨就是后者）。
        static = slide.get("allowedStatic")
        if not isinstance(static, list):
            static = []
            slide["allowedStatic"] = static
        for entry in static:
            if not isinstance(entry, dict):
                continue
            name = entry.get("shape")
            if name:
                entry["shape"] = mapped(index, name)
        static[:] = [e for e in static if isinstance(e, dict)]
        declared = {e.get("shape"): e for e in static}
        has_effect = {e.get("shape", e.get("name")) for e in kept}
        covered = list(removed)
        for track in plan["tracks"]:
            if str(index) in track["members"]:
                covered.append(track["name"])
        covered.extend(str(n) for n in plan.get("static_shapes", []))
        for name in covered:
            entry = declared.get(name)
            if entry is not None:
                # 被 Morph 接管的形状即使原来登记成 skip，也要改成 morph：
                # 这样 inspect 与 morph_audit 对“目标端无入场、由平滑接管”的口径一致。
                # 链起点仍可同时有 morph-entry 入场，但 allowedStatic 的语义仍是 morph。
                entry["role"] = "morph"
                entry["reason"] = "morph"
                continue
            if name in has_effect:
                continue
            entry = {"shape": name, "role": "morph", "reason": "morph"}
            static.append(entry)
            declared[name] = entry

        slide["totalMs"] = max(
            (int(e.get("delayMs", 0)) + int(e.get("durationMs", 0)) for e in kept),
            default=0,
        )

    # 同步组件保护记录（components / componentShifts）：当 exclude 将组件锚点或成员
    # 改名为 "!shape" 或轨道成员改名为 "!!track" 时，保持 spec 顶层记录与 deck/effects 一致，
    # 避免 inspect_deck 报 component_anchor_valid / component_chain_start_sync 假失败。
    components = data.get("components")
    if isinstance(components, list):
        for rec in components:
            if not isinstance(rec, dict):
                continue
            try:
                page = int(rec.get("page") or 0)
            except (TypeError, ValueError):
                continue
            if not page:
                continue
            if isinstance(rec.get("anchor"), str) and rec["anchor"]:
                rec["anchor"] = mapped(page, rec["anchor"])
            if isinstance(rec.get("track"), str) and rec["track"] and not rec["track"].startswith("!!"):
                rec["track"] = mapped(page, rec["track"])
            for field in ("members", "kept", "ambiguous"):
                items = rec.get(field)
                if not isinstance(items, list):
                    continue
                for item in items:
                    if isinstance(item, dict) and isinstance(item.get("shape"), str) and item["shape"]:
                        item["shape"] = mapped(page, item["shape"])
    shifts = data.get("componentShifts")
    if isinstance(shifts, list):
        for sh in shifts:
            if not isinstance(sh, dict):
                continue
            try:
                page = int(sh.get("page") or sh.get("slide") or 0)
            except (TypeError, ValueError):
                continue
            if not page:
                continue
            for key_name in ("before", "after", "shape"):
                if isinstance(sh.get(key_name), str) and sh[key_name]:
                    sh[key_name] = mapped(page, sh[key_name])
            if isinstance(sh.get("shapes"), list):
                sh["shapes"] = [
                    mapped(page, s) if isinstance(s, str) and s else s
                    for s in sh["shapes"]
                ]

    # 让 inspect 知道哪些页被平滑接管：这些页的入场本来就会变少，
    # 页内类型多样性/族多样性由 morph_audit 负责，不再按普通页判定。
    # 合并而不是覆盖：C-lite 的 motion_spec 已先写 morphSlides，二次同步要保持幂等。
    existing_morph = {int(x) for x in (data.get("morphSlides") or [])}
    data["morphSlides"] = sorted(existing_morph | morph_slides)

    return data


def _resolve_spec(plan, roots):
    """解析 plan.spec；返回绝对路径或 None（计划没写 spec 时）。"""
    _, path = _resolve(plan.get("spec"), roots)
    return path


def validate_plan(plan):
    # slides 为空是合法的 no-op（单页 deck）：具体跳过在 main 里处理。
    names = set()
    for track in plan.get("tracks", []):
        name = track.get("name")
        if not name:
            raise RuntimeError("track.name 不能为空")
        if name in names:
            raise RuntimeError(f"track 名重复：{name}")
        names.add(name)
        if not track.get("members"):
            raise RuntimeError(f"{name} 没有 members")
    for track in plan.get("tracks", []):
        slides = sorted(int(x) for x in track["members"])
        for a, b in zip(slides, slides[1:]):
            if b - a > 1:
                print(f"[warn] {track['name']} 在第 {a}→{b} 页之间断档，平滑不会跨过去")


def main(argv=None):
    """CLI 入口；返回进程退出码（0 成功，1 失败，argparse 用法错误仍由 argparse 退出 2）。"""
    ap = argparse.ArgumentParser(description="写入贯穿式平滑（Morph）")
    ap.add_argument("--plan", required=True)
    ap.add_argument("--deck", help="覆盖 plan.deck")
    ap.add_argument("--backup", help="默认 <deck>.pre-morph.pptx")
    ap.add_argument("--sync-spec", action="store_true",
                    help="--deck 覆盖计划里的 deck 时，仍同步 plan.spec")
    ap.add_argument("--keep-work", action="store_true", help="保留 .morph-work.pptx")
    args = ap.parse_args(argv)
    try:
        return _run(args)
    except Exception as exc:  # 契约 §0.2：库/运行异常在 main 里转成 [fail] + 1
        print(f"[fail] {exc}")
        return 1


def _run(args):
    plan_path = os.path.abspath(args.plan)
    plan = load_json(plan_path)
    validate_plan(plan)
    roots = _plan_roots(plan_path)
    deck_root, plan_deck = _resolve(plan.get("deck"), roots)
    if not (args.deck or plan_deck):
        raise RuntimeError("plan.deck 为空；请用 --deck 指定文件")
    deck = os.path.abspath(args.deck) if args.deck else plan_deck
    if not os.path.isfile(deck):
        raise RuntimeError(f"deck 不存在：{deck}")
    if not plan.get("slides"):
        # 单页/空 deck 的显式 no-op 计划：必须在写权限检查、备份、复制 work
        # 和 import win32com 之前返回，保证不碰 deck、不创建 .pre-morph.pptx /
        # .morph-work.pptx，也保证无 PowerPoint 的环境能验证这条路径。
        # 但 no-op 只对单页 deck 成立：多页 deck 的空计划通常是计划被截断，
        # 不能静默跳过整段 Morph（否则审核会把“没做事”当成“全绿”）。
        try:
            pages = len(Presentation(deck).slides)
        except Exception as exc:
            raise RuntimeError(f"无法读取 deck 页数：{deck}：{exc}")
        if pages > 1:
            raise RuntimeError(
                f"plan.slides 为空，但 deck 有 {pages} 页；"
                "多页稿的空计划通常是生成失败/被截断，拒绝按单页 no-op 跳过 Morph")
        print("[ok] plan.slides 为空，单页 deck 无需 Morph（no-op）")
        return 0
    if plan_deck and deck_root != roots[0]:
        # spec / backup 通常和 deck 在同一个项目下，跟随 deck 解析到的根
        roots = [deck_root] + [root for root in roots if root != deck_root]

    # plan.deck 与实际 deck 是否同一份文件：大小写差异、8.3 短名、junction 都算同一份，
    # 否则 --deck 只是换了写法就会被当成「覆盖 deck」，连带丢到 plan.backup/spec。
    same_as_plan = bool(plan_deck) and safeio.same_path(plan_deck, deck)
    if same_as_plan:
        _, plan_backup = _resolve(plan.get("backup"), roots)
    else:
        plan_backup = None
        if plan.get("backup"):
            print(f"[warn] --deck 覆盖了计划里的 deck，忽略 plan.backup：{plan['backup']}")
    spec_path = _resolve_spec(plan, roots)
    backup = os.path.abspath(args.backup or plan_backup or
                             os.path.splitext(deck)[0] + ".pre-morph.pptx")
    work = deck + ".morph-work.pptx"

    # 契约 §2.2：写入前确认本次读写的路径互不相同（含尚未创建的 backup/work）。
    pairs = [(deck, plan_path), (deck, backup)]
    if spec_path:
        pairs += [(deck, spec_path), (plan_path, spec_path), (spec_path, backup)]
        # spec 与工作副本也不能撞：work 是 deck 复制品，撞上会把 spec 覆盖成 pptx。
        pairs.append((work, spec_path))
    pairs.append((plan_path, backup))
    safeio.require_distinct(pairs, context="morph_apply 路径冲突")

    # spec 的同步只依赖 plan 与 spec 文件，先在内存里做完：显式输入缺失或结构
    # 异常要在碰 deck / 备份 / PowerPoint 之前失败（契约 §5.1.5）。
    spec_data = None
    if same_as_plan or args.sync_spec:
        spec_data = _sync_spec(plan, spec_path)
    elif spec_path:
        # spec 描述的是 plan.deck；写了别的文件还去改它，原项目的 spec 就对不上原文件了
        print(f"[warn] --deck 覆盖了计划里的 deck，跳过 spec 同步：{spec_path}"
              "（要同步请加 --sync-spec）")

    _assert_writable(deck)

    if not os.path.exists(backup):
        # 显式 --backup / plan.backup：原子写 + 读回校验（契约 §3.1）
        with open(deck, "rb") as fh:
            original_bytes = fh.read()
        safeio.commit_files({backup: original_bytes}, backup_suffix=".pre-morph")
        print(f"[ok] 备份 -> {backup}")

    shutil.copy2(deck, work)
    try:
        renamed, converted = _rename_and_convert(work, plan)
        delay_overrides = {}
        if spec_data is not None:
            for sl in spec_data.get("slides", []):
                pno = int(sl.get("slide", sl.get("index", 0)))
                for eff in sl.get("effects", []):
                    if eff.get("role") == "morph-entry" and eff.get("delayMs") is not None:
                        nm = eff.get("shape", eff.get("name"))
                        if nm:
                            delay_overrides[(pno, str(nm))] = int(eff["delayMs"])
        added, warnings = _apply_com(work, plan, delay_overrides=delay_overrides)
        print(f"[ok] 改名 {renamed} 个，图片换壳 {converted} 个，切换 {len(plan['slides'])} 页")
        for warning in warnings:
            print(f"[warn] {warning}")

        with open(work, "rb") as fh:
            deck_bytes = fh.read()
        # F24：最终 deck 字节 + 同步后的 spec 在同一组里提交，且 spec 先提交以保持 mtime(spec) <= mtime(deck)
        mapping = {}
        if spec_data is not None:
            mapping[spec_path] = spec_data
        mapping[deck] = deck_bytes
        for path in safeio.commit_files(mapping, backup_suffix=".pre-morph"):
            print(f"[ok] 成组提交备份 -> {path}")
    finally:
        if args.keep_work:
            print(f"[info] 临时文件已保留：{work}")
        elif os.path.exists(work):
            try:
                os.remove(work)
            except OSError:
                print(f"[warn] 临时文件未删除（不影响已提交结果）：{work}")

    here = os.path.dirname(os.path.abspath(__file__))
    audit = os.path.join(here, "morph_audit.py")
    if spec_path:
        inspect_script = os.path.join(here, "inspect_deck.py")
        inspect_path = os.path.join(
            os.path.dirname(os.path.abspath(plan_path)), "inspect_after_morph.json"
        )
        print(f"[next] python \"{inspect_script}\" --deck \"{deck}\" --spec \"{spec_path}\" --json \"{inspect_path}\"")
        print(f"[next] python \"{audit}\" --plan \"{plan_path}\" --inspect \"{inspect_path}\"")
    else:
        print(f"[next] python \"{audit}\" --plan \"{plan_path}\"")
    return 0


if __name__ == "__main__":
    sys.exit(main())
