#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Morph 优先入口（C-lite）：定轨 → 排剩余动画 → 写 Morph → 写动画 → 验收。

所有子步骤都调用现有脚本，不在这里重写动画、Morph 或校验引擎。
"""
from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        _stream.reconfigure(encoding="utf-8", errors="replace")

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

import safeio  # noqa: E402  —— scripts 目录下的写入安全库

INVENTORY = os.path.join(HERE, "retrofit", "inventory.py")
MORPH_PLAN = os.path.join(HERE, "morph_plan.py")
MOTION_SPEC = os.path.join(HERE, "motion_spec.py")
MORPH_APPLY = os.path.join(HERE, "morph_apply.py")
MOTION_APPLY = os.path.join(HERE, "motion_apply.py")
INSPECT = os.path.join(HERE, "inspect_deck.py")
MORPH_AUDIT = os.path.join(HERE, "morph_audit.py")

EMU = 914400


class StepError(RuntimeError):
    def __init__(self, step, rc, text=""):
        self.step = step
        self.rc = rc
        self.text = text or ""
        super().__init__(f"{step} 失败（rc={rc}）")


def _abs(path):
    return os.path.abspath(os.path.expanduser(str(path)))


def _load_json(path):
    with open(path, encoding="utf-8") as fh:
        return json.load(fh)


def _write_json(path, data):
    """中间产物（plan / spec）用 safeio 原子写，避免半截 JSON。"""
    safeio.atomic_write_json(path, data)


def _run(cmd, work, step):
    """跑一个子进程，日志落盘并回显；非 0 立即抛 StepError。"""
    cmd = [str(x) for x in cmd]
    log_dir = os.path.join(work, "logs")
    os.makedirs(log_dir, exist_ok=True)
    log_path = os.path.join(log_dir, step + ".log")
    print(f"[{step}] " + " ".join(cmd), flush=True)
    child_env = {**os.environ, "PYTHONUTF8": "1", "PYTHONIOENCODING": "utf-8"}
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8",
                          errors="replace", cwd=work, env=child_env)
    stdout = proc.stdout or ""
    stderr = proc.stderr or ""
    with open(log_path, "w", encoding="utf-8") as fh:
        fh.write("$ " + " ".join(cmd) + "\n")
        fh.write(f"[rc={proc.returncode}]\n")
        fh.write(stdout)
        fh.write(stderr)
    if stdout.strip():
        print(stdout.rstrip(), flush=True)
    if stderr.strip():
        print(stderr.rstrip(), flush=True)
    print(f"[{step}] rc={proc.returncode}", flush=True)
    if proc.returncode != 0:
        raise StepError(step, proc.returncode, stdout + stderr)
    return stdout + stderr


def _run_py(script, args, work, step):
    return _run([sys.executable, script] + list(args), work, step)


def apply_simple_transitions(deck_path, kind="fade", duration_ms=450):
    """给第 2..N 页写入轻量原生切换（默认 450ms ``<p:fade/>``），用于 ``--pure-anim``。

    采用规范的 ``<mc:AlternateContent>``（Choice Requires="p14" 带 ``p14:dur``，
    Fallback 兼容旧版），同时移除旧的 ``<p:transition>`` 与 ``mc:AlternateContent``
    （避免残留 Morph 节点）。严格按 CT_Slide 顺序插入到 ``p:timing`` / ``p:extLst`` 之前。
    """
    prs = Presentation(deck_path)
    p14_ns = "http://schemas.microsoft.com/office/powerpoint/2010/main"
    mc_ns = "http://schemas.openxmlformats.org/markup-compatibility/2006"
    mc_ac = f"{{{mc_ns}}}AlternateContent"
    mc_choice = f"{{{mc_ns}}}Choice"
    mc_fallback = f"{{{mc_ns}}}Fallback"
    p_trans = qn("p:transition")
    p_timing = qn("p:timing")
    p_ext = qn("p:extLst")
    dur_ms = max(100, int(duration_ms))
    spd = "fast" if dur_ms <= 350 else ("med" if dur_ms <= 750 else "slow")

    applied = 0
    for idx, slide in enumerate(prs.slides, 1):
        root = slide._element
        for node in list(root.findall(p_trans)):
            root.remove(node)
        for node in list(root.findall(mc_ac)):
            if node.find(".//" + p_trans) is not None:
                root.remove(node)
        if idx == 1 or kind == "none":
            continue
        ac = etree.Element(mc_ac, nsmap={"mc": mc_ns})
        choice = etree.SubElement(ac, mc_choice, nsmap={"p14": p14_ns})
        choice.set("Requires", "p14")
        tr_choice = etree.SubElement(choice, p_trans, nsmap={"p14": p14_ns})
        tr_choice.set("spd", spd)
        tr_choice.set(f"{{{p14_ns}}}dur", str(dur_ms))
        if kind == "fade":
            etree.SubElement(tr_choice, qn("p:fade"))
        fb = etree.SubElement(ac, mc_fallback)
        tr_fb = etree.SubElement(fb, p_trans)
        tr_fb.set("spd", spd)
        if kind == "fade":
            etree.SubElement(tr_fb, qn("p:fade"))
        insert_at = len(root)
        for pos, child in enumerate(list(root)):
            if child.tag in (p_timing, p_ext):
                insert_at = pos
                break
        root.insert(insert_at, ac)
        applied += 1

    stage = deck_path + ".trans.stage.pptx"
    prs.save(stage)
    try:
        with open(stage, "rb") as fh:
            payload = fh.read()
    finally:
        if os.path.exists(stage):
            os.remove(stage)
    safeio.commit_files({deck_path: payload}, backup_suffix=".pre-trans")
    print(f"[ok] 纯动画翻页切换：{kind} ({dur_ms}ms) x {applied} 页 -> {deck_path}")
    return applied


def _clean_stale_work_inventory(work):
    """清理 --work 下遗留的 build/deck_shapes.json，避免旧构建告警污染新一次 inspect_deck。"""
    stale = os.path.join(work, "build", "deck_shapes.json")
    if os.path.isfile(stale):
        try:
            os.remove(stale)
            print(f"[info] 已清理旧中间清单：{stale}")
        except OSError as exc:
            print(f"[warn] 清理旧中间清单失败（忽略继续）：{stale} ({exc})")


def _shape_fill_alpha(shape):
    """返回纯色填充的 alpha（0..100000，默认 100000 不透明）。"""
    try:
        sp_pr = shape._element.spPr
        if sp_pr is None:
            return 100000
        solid_fill = sp_pr.find(qn("a:solidFill"))
        if solid_fill is None:
            return 100000
        alpha = solid_fill.find(".//" + qn("a:alpha"))
        if alpha is None or alpha.get("val") is None:
            return 100000
        return int(alpha.get("val"))
    except Exception:
        return 100000


def prepare_backgrounds(src, dst):
    """把铺满页面的不透明纯色底块拉满，并给幻灯片写入同色 <p:bg>。

    只动不透明（alpha >= 100000）且无文字的底色块和页面背景，跳过半透明照片压暗蒙版
    （scrim）与含文字容器，不碰文字、图片或其他版式元素。
    """
    prs = Presentation(src)
    width = prs.slide_width / EMU
    height = prs.slide_height / EMU
    changes = []
    for index, slide in enumerate(prs.slides, 1):
        color = None
        # 取最上层的近满版不透明纯色底块：同尺寸底板叠放时，观众看到的是上层。
        # 容差 0.15in 覆盖手放偏约 1% 页宽的底板；偏差再大就不像“铺满”，不猜。
        bg_shape = None
        for shape in slide.shapes:
            try:
                if shape.fill.type != 1:  # MSO_FILL.SOLID
                    continue
                if _shape_fill_alpha(shape) < 100000:
                    continue
                if shape.has_text_frame and shape.text_frame.text.strip():
                    continue
                x = shape.left / EMU
                y = shape.top / EMU
                w = shape.width / EMU
                h = shape.height / EMU
            except Exception:
                continue
            if x > 0.15 or y > 0.15 or w < width - 0.9 or h < height - 0.55:
                continue
            bg_shape = shape
        if bg_shape is None:
            continue
        x = bg_shape.left / EMU
        y = bg_shape.top / EMU
        w = bg_shape.width / EMU
        h = bg_shape.height / EMU
        if abs(x) > 1e-6 or abs(y) > 1e-6 or \
                abs(w - width) > 1e-6 or abs(h - height) > 1e-6:
            bg_shape.left, bg_shape.top = 0, 0
            bg_shape.width, bg_shape.height = prs.slide_width, prs.slide_height
            changes.append(f"p{index} snap")
        try:
            color = RGBColor.from_string(str(bg_shape.fill.fore_color.rgb))
        except Exception:
            color = None
        if color is not None:
            try:
                bg = slide.background
                bg.fill.solid()
                bg.fill.fore_color.rgb = color
                changes.append(f"p{index} bg #{color}")
            except Exception as exc:
                print(f"[warn] p{index} 背景写入失败：{exc}")
    prs.save(dst)
    print(f"[ok] 背景修正 {len(changes)} 处 -> {dst}")
    return changes


def _plan_cmd(deck, out, args):
    cmd = ["--deck", deck, "--out", out, "--duration", str(args.duration)]
    if args.no_rail:
        cmd.append("--no-rail")
    if args.rail_color:
        cmd += ["--rail-color", args.rail_color]
    return cmd


def _rewrite_plan_paths(plan_path, deck, spec, backup):
    plan = _load_json(plan_path)
    plan["deck"] = _abs(deck)
    plan["spec"] = _abs(spec)
    plan["backup"] = _abs(backup)
    _write_json(plan_path, plan)
    return plan


def _resolve_profile(profile):
    """把 --profile 归一成「名字」或「绝对路径」（F34）。

    ``motion_spec.load_profile`` 把含路径分隔符或 ``.json`` 结尾的值当文件路径，
    而本脚本的子进程 ``cwd`` 被设成 ``work``；若原样转发相对路径，就会按 ``work``
    解析而不是按用户调用时的当前目录解析。这里在启动流水线前把路径型档位解析成
    绝对路径（相对用户 cwd），名字型档位（如 ``restrained``）保持不变。
    """
    text = str(profile)
    separators = [os.sep] + ([os.altsep] if os.altsep else [])
    path_like = any(sep and sep in text for sep in separators) or text.endswith(".json")
    if not path_like:
        return text
    resolved = _abs(text)
    if not os.path.isfile(resolved):
        raise StepError("motion_spec", 1, f"--profile 文件不存在：{resolved}")
    return resolved


def _validate_plan(plan, deck):
    """校验 morph_plan 产出的计划完整覆盖 deck（F33）。

    morph_plan 的 ``slides`` 是「有 Morph 切换的页」= 第 2 页到最后一页；
    截断或手改的计划漏页时必须拒绝，不能当成功继续。单页/空 deck 只允许显式
    ``noop`` 的空计划（契约 §5.6）。
    """
    if not isinstance(plan, dict):
        raise StepError("morph_plan", 1,
                        f"morph_plan 产出的计划不是 JSON 对象：{type(plan).__name__}")
    pages = len(Presentation(deck).slides)
    declared_raw = plan.get("slides")
    if declared_raw is None:
        declared_raw = []
    if not isinstance(declared_raw, list):
        raise StepError("morph_plan", 1,
                        f"计划的 slides 必须是列表，实际是 {type(declared_raw).__name__}")
    declared = []
    for value in declared_raw:
        if isinstance(value, bool) or not isinstance(value, int):
            raise StepError("morph_plan", 1, f"计划的 slides 含非法页码：{value!r}")
        declared.append(value)

    if pages > 1:
        expected = set(range(2, pages + 1))
        actual = set(declared)
        missing = sorted(expected - actual)
        extra = sorted(actual - expected)
        if missing:
            raise StepError(
                "morph_plan", 1,
                f"计划缺页：deck 有 {pages} 页，计划只覆盖 "
                f"{len(actual & expected)} 页，缺第 {', '.join(map(str, missing))} 页；"
                "拒绝把截断的计划当成功")
        if extra:
            raise StepError(
                "morph_plan", 1,
                f"计划引用了不存在的页码 {', '.join(map(str, extra))}；"
                f"deck 只有 {pages} 页（Morph 覆盖范围应为 2–{pages}）")
        return

    # 单页（或空）deck：没有跨页可变形，只接受显式的 no-op 计划。
    if declared:
        raise StepError("morph_plan", 1,
                        f"单页 deck 的计划不应声明 Morph 页码：{declared}")
    if not plan.get("noop"):
        raise StepError("morph_plan", 1, "单页 deck 的空计划缺少 noop 标记")


def _apply_morph_and_motion_merged(pipeline_deck, plan_path, spec_path, *, no_anim=False):
    """合并 Morph 写入 + 动效写入到单次 PowerPointSession，减少 COM 冷启动次数。"""
    import com_utils
    import morph_apply
    import motion_apply

    plan = _load_json(plan_path)
    morph_apply.validate_plan(plan)
    has_morph = bool(plan.get("slides"))

    spec_data = morph_apply._sync_spec(plan, spec_path) if has_morph else _load_json(spec_path)
    work_copy = pipeline_deck + ".merged-work.pptx"
    shutil.copy2(pipeline_deck, work_copy)
    warnings = []
    applied = 0
    rise_targets = []
    try:
        if has_morph:
            renamed, converted = morph_apply._rename_and_convert(work_copy, plan)
        else:
            renamed, converted = 0, 0

        delay_overrides = {}
        for sl in (spec_data.get("slides") or []):
            pno = int(sl.get("slide", sl.get("index", 0)))
            for eff in (sl.get("effects") or []):
                if eff.get("role") == "morph-entry" and eff.get("delayMs") is not None:
                    nm = eff.get("shape", eff.get("name"))
                    if nm:
                        delay_overrides[(pno, str(nm))] = int(eff["delayMs"])

        with com_utils.PowerPointSession() as session:
            pres = session.open_presentation(work_copy, read_only=False, with_window=False)
            if has_morph:
                if no_anim:
                    _, m_warns = morph_apply._apply_com_on_pres(
                        pres,
                        plan,
                        skip_add_entrances=False,
                        clear_other_entrances=True,
                        delay_overrides=delay_overrides,
                    )
                else:
                    # 非 no-anim 模式：全部入场（含已同步的链起点 morph-entry）由 write_effects_on_pres 一次写入
                    _, m_warns = morph_apply._apply_com_on_pres(
                        pres,
                        plan,
                        skip_add_entrances=True,
                        clear_other_entrances=False,
                    )
                warnings.extend(m_warns)

            if not no_anim:
                applied, rise_targets = motion_apply.write_effects_on_pres(pres, spec_data, warnings)
            pres.Save()
            session.close_presentation(pres)

        if rise_targets:
            motion_apply._patch_rise_small(work_copy, rise_targets, spec_data, warnings)

        with open(work_copy, "rb") as fh:
            deck_bytes = fh.read()

        # spec 先提交再提交 deck，保证 mtime(spec) <= mtime(deck)
        safeio.commit_files(
            {spec_path: spec_data, pipeline_deck: deck_bytes},
            backup_suffix=".pre-morph",
        )
        print(
            f"[ok] 合并 COM 写入：改名 {renamed} 个，图片换壳 {converted} 个，"
            f"Morph 切换 {len(plan.get('slides') or [])} 页，入场效果 {applied} 个"
        )
        for msg in warnings:
            print(f"[warn] {msg}")
    finally:
        if os.path.exists(work_copy):
            try:
                os.remove(work_copy)
            except OSError:
                pass


def _check_deliverable_gate(reports, *, allow_incomplete=False):
    """检查验收报告的 deliverable 字段；非 True 时按门禁要求拦截或告警。"""
    blocked = []
    for label, rpath in reports:
        if not os.path.isfile(rpath):
            blocked.append(f"{label} 报告缺失（{rpath}）")
            continue
        try:
            with open(rpath, "r", encoding="utf-8") as _fh:
                rep = json.load(_fh)
        except Exception as exc:
            blocked.append(f"{label} 报告无法读取：{exc}")
            continue
        if rep.get("deliverable") is False:
            miss = rep.get("requiredMissing") or []
            failed = int(rep.get("failed") or 0)
            blocked.append(
                f"{label} deliverable=false（failed={failed}, requiredMissing={miss[:6]}）"
            )
    if blocked:
        detail = "；".join(blocked)
        if allow_incomplete:
            print(f"[warn] 验收未达可交付标准（已按 --allow-incomplete 放行）：{detail}")
            return True
        print(f"[fail] 交付门禁拦截：{detail}（排查修复后重跑，或调试时显式加 --allow-incomplete）")
        return False
    return True


def main(argv=None):
    parser = argparse.ArgumentParser(
        description="Morph 优先入口（C-lite）：定轨 → 剩余动画 → Morph → 动画 → 验收")
    parser.add_argument("--deck", required=True, help="输入 PPTX")
    parser.add_argument("--out", required=True, help="成品 PPTX（原文件不动）")
    parser.add_argument("--inventory", help="已有 shapes.json；给出时不再 inventory 重命名")
    parser.add_argument("--profile", default="restrained", help="动效档位（默认 restrained）")
    parser.add_argument("--duration", type=float, default=0.6, help="Morph 切换秒数（默认 0.6）")
    parser.add_argument("--rail-color", help="进度条颜色，如 D99A2B")
    parser.add_argument("--no-rail", action="store_true", help="不加进度轨")
    parser.add_argument("--no-bg", action="store_true", help="关闭背景修正")
    parser.add_argument("--no-anim", action="store_true", help="只做 Morph；验收用 inspect --morph-only")
    parser.add_argument("--pure-anim", action="store_true",
                        help="纯动画无 Morph 模式：仅写整页入场动画 + 轻量翻页切换（默认 450ms fade）并验收")
    parser.add_argument("--transition", choices=("fade", "none"), default="fade",
                        help="仅 --pure-anim 生效：翻页切换类型（默认 fade）")
    parser.add_argument("--transition-ms", type=int, default=450,
                        help="仅 --pure-anim 生效：翻页切换毫秒数（默认 450）")
    parser.add_argument("--no-component-protect", action="store_true",
                        help="关闭组件级保护：保留组件成员入场，不让 Morph 整组接管")
    parser.add_argument("--anim-first", action="store_true", help="旧顺序：动画先、Morph 后（仅兼容）")
    parser.add_argument("--skip-verify", action="store_true", help="跳过自动验收（只用于排错）")
    parser.add_argument("--allow-incomplete", action="store_true",
                        help="调试开关：验收报告 deliverable=false 时仅告警而不返回非零")
    parser.add_argument("--work", help="构建目录（默认 out 同级 build/morph_first）")
    args = parser.parse_args(argv)

    if args.anim_first and args.no_anim:
        parser.error("--anim-first 与 --no-anim 互斥")
    if args.pure_anim and (args.no_anim or args.anim_first):
        parser.error("--pure-anim 与 --no-anim / --anim-first 互斥")

    deck = _abs(args.deck)
    out = _abs(args.out)
    if not os.path.isfile(deck):
        print(f"[fail] deck 不存在：{deck}")
        return 1
    inventory = _abs(args.inventory) if args.inventory else None
    if inventory and not os.path.isfile(inventory):
        print(f"[fail] --inventory 文件不存在：{inventory}")
        return 1

    work = _abs(args.work) if args.work else os.path.join(
        os.path.dirname(out), "build", "morph_first")
    plan_path = os.path.join(work, "morph.json")
    spec_path = os.path.join(work, "anim_spec.json")
    input_copy = os.path.join(work, "input.pptx")
    prepared_path = input_copy if args.no_bg else os.path.join(work, "prepared.pptx")
    shapes_path = inventory if inventory else os.path.join(work, "shapes.json")
    inspect_json = os.path.join(work, "inspect.json")
    morph_audit_json = os.path.join(work, "morph_audit.json")
    if inventory:
        pipeline_deck = prepared_path
    else:
        pipeline_deck = os.path.join(work, "named.pptx")
    backup_pre_morph = pipeline_deck + ".pre-morph.pptx"
    backup_pre_anim = pipeline_deck + ".pre-anim.pptx"

    # F32：路径身份用 safeio.same_path 判定（大小写、8.3 短名、junction 都识别），
    # 且必须在创建 work、复制 deck、启动任何子进程之前完成。
    pairs = [
        (deck, out),
        (deck, input_copy),
        (deck, prepared_path),
        (deck, pipeline_deck),
        (deck, plan_path),
        (deck, spec_path),
        (deck, shapes_path),
        (deck, inspect_json),
        (deck, morph_audit_json),
        (deck, backup_pre_morph),
        (deck, backup_pre_anim),
        (out, input_copy),
        (out, prepared_path),
        (out, pipeline_deck),
        (out, plan_path),
        (out, spec_path),
        (out, shapes_path),
        (out, inspect_json),
        (out, morph_audit_json),
        (out, backup_pre_morph),
        (out, backup_pre_anim),
    ]
    if inventory:
        pairs.insert(1, (deck, inventory))
        pairs.append((out, inventory))
    try:
        safeio.require_distinct(pairs, context="morph_first 路径冲突")
    except safeio.SafeIOError as exc:
        print(f"[fail] {exc}")
        return 1

    try:
        profile = _resolve_profile(args.profile)
        os.makedirs(work, exist_ok=True)
        _clean_stale_work_inventory(work)

        shutil.copy2(deck, input_copy)
        prepared = input_copy
        if not args.no_bg:
            prepared = prepared_path
            prepare_backgrounds(input_copy, prepared)

        if inventory:
            shapes = inventory
            pipeline_deck = prepared
            print("[ok] 使用显式 --inventory；不做 inventory 重命名")
        else:
            shapes = shapes_path
            brief = os.path.join(work, "brief.json")
            named = os.path.join(work, "named.pptx")
            _run_py(INVENTORY, ["--deck", prepared, "--out", shapes,
                                "--brief-out", brief, "--deck-out", named],
                    work, "inventory")
            pipeline_deck = named
            print("[ok] 未传 --inventory：自动 inventory（所有模式，含 --no-anim / --pure-anim）")

        if args.pure_anim:
            _run_py(MOTION_SPEC, ["--inventory", shapes, "--out", spec_path,
                                  "--profile", profile],
                    work, "motion_spec")
            _run_py(MOTION_APPLY, ["--deck", pipeline_deck, "--spec", spec_path,
                                   "--backup", pipeline_deck + ".pre-anim.pptx"],
                    work, "motion_apply")
            apply_simple_transitions(pipeline_deck, kind=args.transition,
                                     duration_ms=args.transition_ms)
            if not args.skip_verify:
                insp_cmd = ["--deck", pipeline_deck, "--spec", spec_path,
                            "--json", inspect_json]
                if inventory:
                    insp_cmd.extend(["--inventory", inventory])
                _run_py(INSPECT, insp_cmd, work, "inspect")
                if not _check_deliverable_gate([("inspect", inspect_json)],
                                               allow_incomplete=args.allow_incomplete):
                    return 1
            else:
                print("[warn] 已跳过自动验收（--skip-verify），不能当交付")
            with open(pipeline_deck, "rb") as fh:
                deck_bytes = fh.read()
            safeio.commit_files({out: deck_bytes}, backup_suffix=".pre-anim")
            print(f"[ok] 纯动画成品 -> {out}")
            print(f"[info] 中间产物与日志保留在 {work}")
            return 0

        if args.anim_first:
            _run_py(MOTION_SPEC, ["--inventory", shapes, "--out", spec_path,
                                  "--profile", profile]
                    + (["--no-component-protect"]
                       if args.no_component_protect else []),
                    work, "motion_spec")
            _run_py(MOTION_APPLY, ["--deck", pipeline_deck, "--spec", spec_path,
                                   "--backup", pipeline_deck + ".pre-anim.pptx"],
                    work, "motion_apply")
            _run_py(MORPH_PLAN, _plan_cmd(pipeline_deck, plan_path, args) +
                    ["--spec", spec_path], work, "morph_plan")
            plan = _rewrite_plan_paths(plan_path, pipeline_deck, spec_path,
                                       pipeline_deck + ".pre-morph.pptx")
            _validate_plan(plan, pipeline_deck)
            _run_py(MORPH_APPLY, ["--plan", plan_path], work, "morph_apply")
        else:
            _run_py(MORPH_PLAN, _plan_cmd(pipeline_deck, plan_path, args),
                    work, "morph_plan")
            plan = _rewrite_plan_paths(plan_path, pipeline_deck, spec_path,
                                       pipeline_deck + ".pre-morph.pptx")
            _validate_plan(plan, pipeline_deck)
            spec_args = ["--inventory", shapes, "--morph-plan", plan_path,
                         "--out", spec_path, "--profile", profile]
            if args.no_anim:
                spec_args.append("--no-effects")
            if args.no_component_protect:
                spec_args.append("--no-component-protect")
            _run_py(MOTION_SPEC, spec_args, work, "motion_spec")
            _apply_morph_and_motion_merged(
                pipeline_deck, plan_path, spec_path, no_anim=bool(args.no_anim)
            )

        if not args.skip_verify:
            inspect_args = ["--deck", pipeline_deck, "--spec", spec_path,
                            "--json", inspect_json]
            if inventory:
                inspect_args.extend(["--inventory", inventory])
            if args.no_anim:
                inspect_args.append("--morph-only")
            _run_py(INSPECT, inspect_args, work, "inspect")
            _run_py(MORPH_AUDIT, ["--plan", plan_path,
                                  "--inspect", inspect_json,
                                  "--json", morph_audit_json],
                    work, "morph_audit")
            if not _check_deliverable_gate(
                [("inspect", inspect_json), ("morph_audit", morph_audit_json)],
                allow_incomplete=args.allow_incomplete,
            ):
                return 1
        else:
            print("[warn] 已跳过自动验收（--skip-verify），不能当交付")

        # 最终成品走 safeio 成组提交：读回校验 + .pre-morph 备份 + 原子替换
        with open(pipeline_deck, "rb") as fh:
            deck_bytes = fh.read()
        safeio.commit_files({out: deck_bytes}, backup_suffix=".pre-morph")
        print(f"[ok] 成品 -> {out}")
        print(f"[info] 中间产物与日志保留在 {work}")
        return 0
    except StepError as exc:
        print(f"[fail] {exc.step} 失败（rc={exc.rc}）")
        if exc.text.strip():
            print(exc.text.rstrip())
        return 1
    except Exception as exc:
        print(f"[fail] {exc}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
