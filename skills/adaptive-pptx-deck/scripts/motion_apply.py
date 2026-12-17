"""把 anim_spec.json 写入 PPTX（PowerPoint COM）。

安全约定：
- 先复制工作副本，用 COM 写入并读回复验；
- 修补后的 deck 字节与（降级同步后的）spec 通过 safeio.commit_files 成组提交
  （REPAIR_CONTRACT §3.2，backup_suffix=``.pre-anim``）：验证未通过时交付文件
  与 spec 都不动，绝不出现「spec 已改、deck 未换」的半提交；
- 删除效果时只删效果，绝不删形状（删形状会留下悬空 spTgt，PowerPoint 会拒绝打开）；
- 全部 Trigger=2（With Previous），整页一次性播放。

RiseSmall：以 RiseUp(34) 为基底写入，再把它默认的整页位移（``#ppt_y+1`` 与
负值回弹）按 travel 缩小。主位移与回弹位移必须**同时**命中、同时改写；任一锚点
写法不符合预期时，整块降级为 Fade 并同步 spec，绝不只改一半。
"""
from __future__ import annotations

import argparse
import hashlib
import json
import math
import os
import re
import shutil
import sys
import time
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

import ooxml_utils  # noqa: E402
import safeio  # noqa: E402  —— scripts 目录下的写入安全库

DIRECTIONAL = ooxml_utils.DIRECTIONAL_EFFECTS
DIRECTION_INTS = ooxml_utils.DIRECTION_INTS_BY_NAME

# Slide XML 里的 ppt_y 位移锚点（如 #ppt_y+1、#ppt_y-.03、#ppt_y-0.03）。
_PPT_Y_ANCHOR = re.compile(r'val="#ppt_y([+-][^"]*)"')


def load_json(path):
    with open(path, "r", encoding="utf-8") as fh:
        return json.load(fh)


def _assert_writable(path):
    if not os.path.exists(path):
        raise RuntimeError(f"找不到 deck：{path}")
    try:
        with open(path, "r+b"):
            pass
    except OSError as exc:
        raise RuntimeError(
            f"无法写入 {path}：文件可能正在 PowerPoint 中打开。请先关闭 PowerPoint 再重试。"
        ) from exc


# ---------------------------------------------------------------- 备份

def _sha256(path, chunk=1 << 20):
    digest = hashlib.sha256()
    with open(path, "rb") as fh:
        for block in iter(lambda: fh.read(chunk), b""):
            digest.update(block)
    return digest.hexdigest()


def _copy_backup(src, dst):
    try:
        shutil.copy2(src, dst)
    except OSError as exc:
        raise RuntimeError(
            f"无法写入备份 {dst}：{exc}。请检查备份目录是否可写，"
            "或用 --backup 指定其它路径。") from exc


def _unique_backup_path(backup, digest):
    """<base>.pre-anim.<YYYYmmdd-HHMMSS>-<hash8>.pptx。

    同一秒内连续运行会撞名，此时追加 -2、-3…；若已存在的同名文件内容
    恰好就是当前 deck，则直接复用（第二个返回值 True）。
    """
    stem, ext = os.path.splitext(backup)
    stamp = time.strftime("%Y%m%d-%H%M%S")
    seq = 1
    while True:
        suffix = "" if seq == 1 else f"-{seq}"
        candidate = f"{stem}.{stamp}-{digest[:8]}{suffix}{ext}"
        if not os.path.exists(candidate):
            return candidate, False
        if _sha256(candidate) == digest:
            return candidate, True
        seq += 1


def resolve_backup(deck, backup, explicit=False):
    """决定本轮实际使用的备份路径（不涉及 COM，可离线单测）。

    返回 (path, action, message)：
      action="created"：备份本来不存在，已把当前 deck 复制过去；
      action="reused" ：备份文件已存在且与当前 deck 逐字节相同（sha256），可安全回滚；
      action="unique" ：备份文件已存在但内容不同，旧备份保留，另存唯一备份名。

    与 deck 是否同一文件用 ``safeio.same_path`` 判定（Windows 大小写、8.3 短名、
    ``..``、junction 都能识别）；无法确认时直接阻断。
    """
    deck = os.path.abspath(deck)
    backup = os.path.abspath(backup)
    if not os.path.exists(deck):
        raise RuntimeError(f"找不到 deck：{deck}")
    try:
        same = safeio.same_path(backup, deck)
    except OSError as exc:
        raise RuntimeError(
            f"无法确认备份路径与 deck 是否同一文件：{exc}；已中止") from exc
    if same:
        raise RuntimeError(f"备份路径不能与 deck 相同：{backup}")
    if os.path.isdir(backup):
        raise RuntimeError(f"备份路径是一个目录：{backup}")

    # 首跑（备份不存在）不计算 sha256，避免大 deck 的无谓开销。
    if not os.path.exists(backup):
        _copy_backup(deck, backup)
        return backup, "created", f"[ok] 原文件备份在 {backup}"

    deck_sha = _sha256(deck)
    try:
        old_sha = _sha256(backup)
    except OSError as exc:
        raise RuntimeError(f"无法读取已有备份 {backup}：{exc}") from exc
    if old_sha == deck_sha:
        return backup, "reused", (
            f"[ok] 备份与当前 deck 一致（sha256 {deck_sha[:8]}），沿用：{backup}")

    target, already = _unique_backup_path(backup, deck_sha)
    if already:
        lead = (f"[info] 旧备份 {backup}（sha256 {old_sha[:8]}）与本轮 deck"
                f"（sha256 {deck_sha[:8]}）不一致，旧备份保留；本轮备份早已存在：")
    else:
        _copy_backup(deck, target)
        level = "warn" if explicit else "info"
        lead = (f"[{level}] 旧备份 {backup}（sha256 {old_sha[:8]}）与本轮 deck"
                f"（sha256 {deck_sha[:8]}）不一致，旧备份保留未覆盖；本轮备份另存：")
    return target, "unique", f"{lead}{target}\n[ok] 原文件备份在 {target}"


def _resolve_direction(effect_name, effect_id, item):
    if int(effect_id) not in DIRECTIONAL:
        return None
    if item.get("direction") is not None:
        return int(item["direction"])
    from_dir = item.get("from")
    return ooxml_utils.resolve_direction_int(effect_name, int(effect_id), from_dir)


def _fmt(value):
    text = f"{float(value):.4f}".rstrip("0").rstrip(".")
    return text or "0"


# ---------------------------------------------------------------- RiseSmall

class _SpanBlock:
    """兼容 re.Match 接口的平衡 XML 块切片（供 _rise_blocks 与 _patch_rise_small 使用）。"""

    __slots__ = ("_start", "_end", "_text")

    def __init__(self, start: int, end: int, text: str):
        self._start = start
        self._end = end
        self._text = text

    def start(self) -> int:
        return self._start

    def end(self) -> int:
        return self._end

    def group(self, idx: int = 0) -> str:
        if idx != 0:
            raise IndexError(idx)
        return self._text


def _spid_names(xml):
    """从 slide XML 解析顶层形状的 <p:cNvPr id="..." name="..."/>，避免组内子形状遮蔽顶层同名形状。"""
    import html
    from lxml import etree

    if not xml:
        return {}
    raw = xml.encode("utf-8") if isinstance(xml, str) else xml
    try:
        root = etree.fromstring(raw)
    except etree.XMLSyntaxError:
        # 兼容单元测试传入的局部 XML 片段（缺少 xmlns:p 声明）
        wrapped = (
            b'<root xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
            b'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            b'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            + raw
            + b"</root>"
        )
        try:
            root = etree.fromstring(wrapped)
        except etree.XMLSyntaxError:
            out = {}
            for m in re.finditer(r"<p:cNvPr\b([^>]*)/?>", xml if isinstance(xml, str) else xml.decode("utf-8", "replace")):
                attrs = dict(re.findall(r'([\w:]+)="([^"]*)"', m.group(1)))
                sid, nm = attrs.get("id"), attrs.get("name")
                if sid and sid.isdigit() and nm is not None:
                    out[sid] = html.unescape(nm)
            return out

    # 优先仅采集 <p:spTree> 直接子形状的 cNvPr，防止组合内子形状的 name 覆盖顶层形状 spid
    sp_tree = root.find(".//{http://schemas.openxmlformats.org/presentationml/2006/main}spTree")
    out = {}
    if sp_tree is not None:
        nv_tags = ("nvSpPr", "nvPicPr", "nvCxnSpPr", "nvGraphicFramePr", "nvGrpSpPr")
        for child in sp_tree:
            if not isinstance(child.tag, str):
                continue
            for nv in child:
                if isinstance(nv.tag, str) and nv.tag.rsplit("}", 1)[-1] in nv_tags:
                    for sub in nv:
                        if isinstance(sub.tag, str) and sub.tag.rsplit("}", 1)[-1] == "cNvPr":
                            sid = sub.get("id")
                            nm = sub.get("name")
                            if sid and sid.isdigit() and nm is not None:
                                out[sid] = nm
                    break
        if out:
            return out

    for el in root.iter():
        if isinstance(el.tag, str) and el.tag.rsplit("}", 1)[-1] == "cNvPr":
            sid = el.get("id")
            nm = el.get("name")
            if sid and sid.isdigit() and nm is not None:
                out[sid] = nm
    return out


_PAR_TAG_RE = re.compile(r"<(/?)p:par\b([^>]*)>")


def _rise_blocks(xml):
    """定位所有入场 presetID="37"（排除退场 SinkDown）的 RiseUp 动画块，按 <p:par> 嵌套深度平衡匹配。"""
    blocks = []
    for m in re.finditer(r'<p:cTn\b[^>]*\bpresetID="37"[^>]*>', xml):
        tag_text = m.group(0)
        cls_m = re.search(r'\bpresetClass="([^"]+)"', tag_text)
        if cls_m and cls_m.group(1) != "entr":
            continue
        start = m.start()
        depth = 1  # 当前 <p:cTn> 位于外层 <p:par> 之内，需找到与外层对应的 </p:par>
        pos = m.end()
        end = None
        for tag in _PAR_TAG_RE.finditer(xml, pos):
            is_close = bool(tag.group(1))
            is_self_closing = (not is_close) and tag.group(2).rstrip().endswith("/")
            if is_self_closing:
                continue
            if is_close:
                depth -= 1
                if depth == 0:
                    end = tag.end()
                    break
            else:
                depth += 1
        if end is not None:
            blocks.append(_SpanBlock(start, end, xml[start:end]))
    return blocks


def _slide_part_names(entries):
    """页序 → 幻灯片部件名（使用 lxml 解析，兼容绝对路径 /ppt/slides/ 与相对路径 slides/）。"""
    import posixpath
    from lxml import etree

    pres = entries.get("ppt/presentation.xml")
    rels = entries.get("ppt/_rels/presentation.xml.rels")
    if not pres or not rels:
        return {}
    try:
        rels_root = etree.fromstring(rels)
        pres_root = etree.fromstring(pres)
    except etree.XMLSyntaxError:
        return {}

    rid_to_target = {}
    for el in rels_root.iter():
        if not isinstance(el.tag, str) or el.tag.rsplit("}", 1)[-1] != "Relationship":
            continue
        rid = el.get("Id")
        target = (el.get("Target") or "").strip().replace("\\", "/")
        if not rid or not target:
            continue
        if target.startswith("/"):
            norm = posixpath.normpath(target.lstrip("/"))
        else:
            norm = posixpath.normpath(posixpath.join("ppt", target))
        if norm.startswith("ppt/slides/"):
            rid_to_target[rid] = norm

    r_id_attr = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    order = []
    for el in pres_root.iter():
        if isinstance(el.tag, str) and el.tag.rsplit("}", 1)[-1] == "sldId":
            rid = el.get(r_id_attr) or el.get("r:id")
            if rid:
                order.append(rid)
    return {i + 1: rid_to_target[rid] for i, rid in enumerate(order) if rid in rid_to_target}


def _parse_rise_anchors(block):
    """解析 RiseUp 块里的 ppt_y 位移锚点。

    PowerPoint 的规范 XML 会把回弹值写两次（主段终点、回弹段起点），所以
    锚点序列是 ``[+主位移, -回弹, -回弹]``；只写一次的两锚点结构也接受。
    第一锚点必须是正数，其余锚点必须是同一个负数。锚点数量不足、符号不对、
    重复的回弹值不一致、数值不可解析或非有限时返回 ``None``。
    """
    matches = list(_PPT_Y_ANCHOR.finditer(block))
    if len(matches) < 2:
        return None
    try:
        values = [float(match.group(1)) for match in matches]
    except ValueError:
        return None
    if not all(math.isfinite(value) for value in values):
        return None
    primary, bounces = values[0], values[1:]
    if not primary > 0 or any(value >= 0 for value in bounces):
        return None
    if any(abs(value - bounces[0]) > 1e-9 for value in bounces):
        return None
    return matches, primary, bounces[0]


def _rewrite_rise_block(block, travel):
    """按 travel 缩小 RiseUp 的主位移与回弹位移。

    返回 ``(new_block, reason)``：两个锚点都命中并改写时 ``reason is None``；
    否则 ``new_block is None``、``reason`` 说明为什么不能安全改写，调用方必须
    整块降级，不得保留「只改了一半」的动画。

    ``travel == 1.0`` 时位移本来就是整页（PowerPoint 的默认值），deck 不做
    任何改写；不能用「替换前后文本相同」判断锚点未命中（F47）。
    """
    if travel >= 1.0:
        return block, None
    parsed = _parse_rise_anchors(block)
    if parsed is None:
        return None, "RiseUp 块的 ppt_y 位移锚点结构不符合预期"
    matches, primary, bounce = parsed
    if not primary > 0:
        return None, f"主位移不是正向整页位移（{primary:g}）"
    if not bounce < 0:
        return None, f"回弹位移不是负值（{bounce:g}）"

    travel_text = f"+{_fmt(travel)}"
    bounce_text = f"-{_fmt(max(0.002, travel / 4.0))}"
    pieces = []
    last = 0
    replacements = [(matches[0], travel_text)]
    # 规范 XML 里回弹值在相邻两段动画的端点各出现一次，必须一起改写，
    # 否则会留下「只改了一半」的位移。
    replacements.extend((match, bounce_text) for match in matches[1:])
    for match, text in replacements:
        pieces.append(block[last:match.start()])
        pieces.append(f'val="#ppt_y{text}"')
        last = match.end()
    pieces.append(block[last:])
    return "".join(pieces), None


def _downgrade_rise_block(block):
    """把 RiseUp 块整体改为 Fade(10)，并移除它的位移动画。"""
    text = block.replace('presetID="37"', 'presetID="10"', 1)
    text = re.sub(r"<p:anim\b.*?</p:anim>", "", text, flags=re.S)
    if text == block or "#ppt_y" in text:
        raise RuntimeError(
            "RiseSmall 块无法安全降级为 Fade（结构不符合预期）；已中止，deck 未被替换")
    return text


def _sync_downgraded_spec(spec, downgraded):
    """把 deck 里已整体降级的效果同步到内存中的 spec（不写盘）。

    返回被改写的效果数。任何一个已降级的目标在 spec 里找不到，都视为 spec 与
    deck 无法保持一致，直接中止。
    """
    if not downgraded:
        return 0
    by_slide = {}
    for slide, name in downgraded:
        by_slide.setdefault(int(slide), set()).add(name)

    changed = 0
    for page in spec.get("slides", []):
        if not isinstance(page, dict):
            continue
        try:
            index = int(page.get("slide", 0))
        except (TypeError, ValueError):
            continue
        names = by_slide.get(index)
        if not names:
            continue
        for eff in page.get("effects", []):
            if not isinstance(eff, dict) or eff.get("shape") not in names:
                continue
            names.discard(eff.get("shape"))
            eff["effect"] = "Fade"
            eff["effectId"] = 10
            eff.pop("travel", None)
            eff["direction"] = None
            eff["from"] = None
            if "family" in eff:
                eff["family"] = "fade"
                eff["gesture"] = False
            changed += 1

    missing = [f"p{slide}:{name}"
               for slide in sorted(by_slide) for name in sorted(by_slide[slide])]
    if missing:
        raise RuntimeError(
            "已降级的效果在 spec 里找不到对应项：" + ", ".join(missing)
            + "；为避免 spec 与 deck 不一致，已中止")
    return changed


def _pair_rise_blocks(slide, items, blocks, spid_by_name):
    """把本页的 RiseSmall 目标配到 RiseUp 块。

    优先按 ``p:spTgt`` 的 spid 配对；没有 spTgt 的块（动画主体已被改写掉）
    按出现顺序与剩余目标一一对应。块数量对不上就中止，不做猜测。
    """
    assigned = []
    used = set()
    for target in items:
        name = target["shape"]
        spid = spid_by_name.get(name)
        chosen = None
        if spid:
            for index, block in enumerate(blocks):
                if index in used:
                    continue
                found = re.search(r'<p:spTgt spid="(\d+)"', block.group(0))
                if found and found.group(1) == spid:
                    chosen = index
                    break
        if chosen is None:
            for index, block in enumerate(blocks):
                if index in used:
                    continue
                if not re.search(r'<p:spTgt spid="\d+"', block.group(0)):
                    chosen = index
                    break
        if chosen is None:
            raise RuntimeError(
                f"p{slide}:{name} 找不到 RiseUp 动画块（spid={spid}）；"
                "已中止，deck 未被替换")
        used.add(chosen)
        assigned.append((target, blocks[chosen]))
    return assigned


def _patch_rise_small(work, targets, spec, warnings):
    """targets: [{slide, shape, travel}]；用 lxml XML 定位并缩小 RiseUp 入场块的位移。

    任何“找不到块/无法定位”的情况都直接中止：宁可保留旧 deck，也不交付
    spec 与文件不一致的结果。位移锚点不全时整块降级为 Fade（而不是只改一半）；
    降级只改内存里的 spec，由 apply_spec 与 deck 字节同组提交（F45/F46）。
    """
    from lxml import etree

    downgraded = []
    if not targets:
        return downgraded
    by_slide = {}
    for target in targets:
        by_slide.setdefault(int(target["slide"]), []).append(target)

    p_ns = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
    tag_ctn = p_ns + "cTn"
    tag_sptgt = p_ns + "spTgt"
    tag_strval = p_ns + "strVal"
    tag_anim = p_ns + "anim"

    with zipfile.ZipFile(work) as zf:
        entries = {name: zf.read(name) for name in zf.namelist()}
        infos = {name: zf.getinfo(name) for name in zf.namelist()}

    parts = _slide_part_names(entries)
    touched = False
    for slide, items in by_slide.items():
        path = parts.get(slide) or f"ppt/slides/slide{slide}.xml"
        if path not in entries:
            raise RuntimeError(f"p{slide}: 找不到幻灯片部件 {path}，RiseSmall 无法修补")
        raw_bytes = entries[path]
        spid_by_name = {name: spid for spid, name in _spid_names(raw_bytes).items()}
        try:
            root = etree.fromstring(raw_bytes)
        except etree.XMLSyntaxError as exc:
            raise RuntimeError(f"p{slide}: 幻灯片 XML 解析失败：{exc}") from exc

        # 查找所有入场 RiseUp 块（presetID="37" 且 presetClass 不为退场）
        ctn_nodes = [
            el for el in root.iter(tag_ctn)
            if el.get("presetID") == "37" and el.get("presetClass") in (None, "entr")
        ]

        # 按 spid 优先配对，无 spTgt 块按顺序兜底
        assigned = []
        used = set()
        for target in items:
            name = target["shape"]
            spid = spid_by_name.get(name)
            chosen = None
            if spid:
                for idx, node in enumerate(ctn_nodes):
                    if idx in used:
                        continue
                    sp_tgt = node.find(".//" + tag_sptgt)
                    if sp_tgt is not None and sp_tgt.get("spid") == spid:
                        chosen = idx
                        break
            if chosen is None:
                for idx, node in enumerate(ctn_nodes):
                    if idx in used:
                        continue
                    if node.find(".//" + tag_sptgt) is None:
                        chosen = idx
                        break
            if chosen is None:
                raise RuntimeError(
                    f"p{slide}:{name} 找不到 RiseUp 动画块（spid={spid}）；"
                    "已中止，deck 未被替换")
            used.add(chosen)
            assigned.append((target, ctn_nodes[chosen]))

        slide_touched = False
        for target, ctn in assigned:
            name = target["shape"]
            travel = float(target.get("travel", spec.get("riseTravelDefault", 0.035)))
            if not 0 < travel <= 1:
                raise RuntimeError(f"p{slide}:{name} 的 travel={travel} 非法（应在 0–1）")
            if travel >= 1.0:
                continue

            # 收集该 cTn 子树内全部 #ppt_y±... 偏移锚点（bare "#ppt_y" 为归位终点帧，跳过不改写）
            anchor_nodes = []
            anchor_vals = []
            bad_anchor = False
            for sv in ctn.iter(tag_strval):
                val = sv.get("val") or ""
                if not val.startswith("#ppt_y"):
                    continue
                suffix = val[6:]
                if not suffix:
                    continue
                if suffix[0] not in "+-":
                    bad_anchor = True
                    break
                try:
                    num = float(suffix)
                except ValueError:
                    bad_anchor = True
                    break
                if not math.isfinite(num):
                    bad_anchor = True
                    break
                anchor_nodes.append(sv)
                anchor_vals.append(num)

            reason = None
            if bad_anchor or len(anchor_nodes) < 2:
                reason = "RiseUp 块的 ppt_y 位移锚点结构不符合预期"
            else:
                primary, bounces = anchor_vals[0], anchor_vals[1:]
                if not primary > 0:
                    reason = f"主位移不是正向整页位移（{primary:g}）"
                elif any(v >= 0 for v in bounces):
                    reason = "回弹位移不是负值"
                elif any(abs(v - bounces[0]) > 1e-9 for v in bounces):
                    reason = "重复回弹位移锚点数值不一致"

            if reason is not None:
                # 整块降级为 Fade(10) 并移除全部 <p:anim> 位移动画
                ctn.set("presetID", "10")
                for anim_el in list(ctn.iter(tag_anim)):
                    parent = anim_el.getparent()
                    if parent is not None:
                        parent.remove(anim_el)
                leftover_y = any(
                    (sv.get("val") or "").startswith("#ppt_y")
                    for sv in ctn.iter(tag_strval)
                )
                if leftover_y:
                    raise RuntimeError(
                        "RiseSmall 块无法安全降级为 Fade（仍残留 #ppt_y）；已中止，deck 未被替换")
                downgraded.append((slide, name))
                warnings.append(
                    f"p{slide}:{name} RiseSmall 位移锚点未命中（{reason}），"
                    "已整体降级为 Fade（spec 将随 deck 同组提交）")
                slide_touched = True
                continue

            travel_val = f"#ppt_y+{_fmt(travel)}"
            bounce_val = f"#ppt_y-{_fmt(max(0.002, travel / 4.0))}"
            if anchor_nodes[0].get("val") != travel_val:
                anchor_nodes[0].set("val", travel_val)
                slide_touched = True
            for sv in anchor_nodes[1:]:
                if sv.get("val") != bounce_val:
                    sv.set("val", bounce_val)
                    slide_touched = True

        if slide_touched:
            entries[path] = etree.tostring(
                root, xml_declaration=True, encoding="UTF-8", standalone=True
            )
            touched = True

    if downgraded:
        _sync_downgraded_spec(spec, downgraded)

    if not touched:
        return downgraded

    tmp = work + ".patch"
    try:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as out:
            for name, data in entries.items():
                out.writestr(infos[name], data)
        safeio._replace_with_retry(tmp, work)
    finally:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
    return downgraded


def _verify_work(work, spec):
    """修补后、替换交付文件前，用 COM 只读复验效果与 spec 一致。

    spec 页与 deck 页按 ``slide`` 页号配对，不再依赖数组位置（F48）：
    页号缺失、重复、越界或 spec 少页都会中止。
    """
    import time
    from collections import Counter
    import inspect_deck

    last = None
    actual = None
    for _ in range(3):
        try:
            actual = inspect_deck._com_effects(work)
            break
        except Exception as exc:  # PowerPoint 可能还在退出，稍等重试
            last = exc
            time.sleep(0.8)
    if actual is None:
        raise RuntimeError(f"修补后无法用 COM 打开工作副本：{last}")

    actual_by_slide = {index: effects for index, effects in enumerate(actual, 1)}
    spec_slides = spec.get("slides", [])
    if len(actual) != len(spec_slides):
        raise RuntimeError(
            f"修补后页数不一致：deck={len(actual)} spec={len(spec_slides)}")

    seen = set()
    for page_spec in spec_slides:
        if not isinstance(page_spec, dict):
            raise RuntimeError("spec.slides 的页项必须是对象；已中止，deck 未被替换")
        try:
            index = int(page_spec.get("slide"))
        except (TypeError, ValueError):
            raise RuntimeError(
                f"spec 页号非法：{page_spec.get('slide')!r}；已中止，deck 未被替换")
        if index in seen:
            raise RuntimeError(f"spec 页号重复：p{index}；已中止，deck 未被替换")
        seen.add(index)
        effects = actual_by_slide.get(index)
        if effects is None:
            raise RuntimeError(
                f"p{index}：deck 只有 {len(actual)} 页，spec 指向不存在的页；"
                "已中止，deck 未被替换")
        want = Counter((e["shape"], int(e["effectId"]))
                       for e in page_spec.get("effects", []))
        got = Counter((e["shape"], e["type"]) for e in effects)
        if want != got:
            missing = list((want - got).elements())[:4]
            extra = list((got - want).elements())[:4]
            raise RuntimeError(
                f"p{index} 修补后效果不一致：缺={missing} 多={extra}；"
                "已中止，deck 未被替换")

    leftover = sorted(set(actual_by_slide) - seen)
    if leftover:
        raise RuntimeError(
            f"spec 缺少这些页：{leftover}；已中止，deck 未被替换")


# ---------------------------------------------------------------- apply

def _read_bytes(path):
    with open(path, "rb") as fh:
        return fh.read()


def write_effects_on_pres(pres, spec, warnings):
    """在已打开的 PowerPoint 演示文稿对象上写入 spec 全部入场动画。

    返回 ``(applied, rise_targets)``，供 ``apply_spec`` 与 ``morph_first`` 合并 COM 会话共用。
    """
    risen_default = float(spec.get("riseTravelDefault", 0.035))
    pages = sorted(int(s["slide"]) for s in spec["slides"])
    expected = list(range(1, pres.Slides.Count + 1))
    if pages != expected:
        raise RuntimeError(
            f"spec 页集合 {pages} 与文件页集合 {expected} 不一致；"
            "请用当前版本的 motion_spec 重新生成")

    rise_targets = []
    applied = 0
    for slide_spec in spec["slides"]:
        index = int(slide_spec["slide"])
        if index < 1 or index > pres.Slides.Count:
            raise RuntimeError(f"spec 指向第 {index} 页，但文件只有 {pres.Slides.Count} 页")
        slide = pres.Slides(index)
        shapes = {shape.Name: shape for shape in slide.Shapes}

        missing = [e["shape"] for e in slide_spec["effects"] if e["shape"] not in shapes]
        if missing:
            raise RuntimeError(f"第 {index} 页缺少形状：{', '.join(missing)}")

        seq = slide.TimeLine.MainSequence
        while seq.Count:
            seq.Item(seq.Count).Delete()

        for item in slide_spec["effects"]:
            shape = shapes[item["shape"]]
            effect = seq.AddEffect(shape, int(item["effectId"]), 0, 2, -1)
            direction = _resolve_direction(item.get("effect", ""), item["effectId"], item)
            if direction is not None:
                expected_dir = int(direction)
                try:
                    # 方向必须在时长之前设置：部分效果设置方向会把时长重置为默认值
                    effect.EffectParameters.Direction = expected_dir
                except Exception as exc:
                    warnings.append(f"{index}:{item['shape']} 方向设置失败（expect={expected_dir}）：{exc}")
                else:
                    try:
                        got_dir = int(effect.EffectParameters.Direction)
                        if got_dir != expected_dir:
                            warnings.append(
                                f"{index}:{item['shape']} 方向读回不一致：expect={expected_dir} got={got_dir}"
                            )
                    except Exception as exc:
                        warnings.append(f"{index}:{item['shape']} 方向读回失败：{exc}")
            effect.Timing.Duration = float(item["durationMs"]) / 1000.0
            effect.Timing.TriggerDelayTime = float(item["delayMs"]) / 1000.0
            got_dur = int(round(effect.Timing.Duration * 1000))
            got_delay = int(round(effect.Timing.TriggerDelayTime * 1000))
            if abs(got_dur - int(item["durationMs"])) > 20 or abs(got_delay - int(item["delayMs"])) > 20:
                raise RuntimeError(
                    f"{index}:{item['shape']} 时长/延迟未生效：{got_dur}/{got_delay} "
                    f"期望 {item['durationMs']}/{item['delayMs']}")
            if int(effect.EffectType) != int(item["effectId"]):
                raise RuntimeError(
                    f"{index}:{item['shape']} 效果类型被改成 {effect.EffectType}，期望 {item['effectId']}")
            if item.get("effect") == "RiseSmall":
                rise_targets.append({
                    "slide": index,
                    "shape": item["shape"],
                    "travel": float(item.get("travel", risen_default)),
                })
            applied += 1
    return applied, rise_targets


def apply_spec(deck, spec, backup=None, keep_work=False, spec_path=None, skip_verify=False):
    import com_utils

    deck = os.path.abspath(deck)
    work = deck + ".work.pptx"
    _assert_writable(deck)
    if spec_path is not None:
        spec_path = os.path.abspath(spec_path)
        # deck 与 spec 必须同组提交，两者指向同一文件时直接阻断。
        safeio.require_distinct(
            [(deck, spec_path)], context="motion_apply --deck/--spec")
    shutil.copy2(deck, work)

    warnings = []
    if backup:
        # 直接调用 apply_spec（如 guide.py）时也要保证备份对应本轮 deck：
        # 相同则复用，不同则另存唯一名，绝不沿用旧备份还声称已备份。
        resolved, action, _message = resolve_backup(deck, backup)
        if action == "unique":
            warnings.append(
                f"旧备份与当前 deck 内容不一致，本轮备份另存：{resolved}"
                f"（旧备份保留：{os.path.abspath(backup)}）")
        backup = resolved

    downgraded = []
    try:
        with com_utils.PowerPointSession() as session:
            pres = session.open_presentation(work, read_only=False, with_window=False)
            applied, rise_targets = write_effects_on_pres(pres, spec, warnings)
            pres.Save()
            session.close_presentation(pres)

        if rise_targets:
            downgraded = _patch_rise_small(work, rise_targets, spec, warnings)
            if not skip_verify:
                _verify_work(work, spec)
        if downgraded and not spec_path:
            raise RuntimeError(
                "RiseSmall 需要降级，但未提供 spec_path；"
                "为避免 spec 与 deck 不一致，已中止")

        if keep_work:
            # 交付文件不替换：spec 也不能单方面落盘，否则会描述一份还没交付的 deck。
            if downgraded:
                warnings.append(
                    "已降级 RiseSmall，但 --keep-work 保留工作副本、交付文件未替换，"
                    "spec 未同步；确认工作副本后再重跑才能交付")
            return applied, warnings

        # 降级同步后的 spec 排在 deck 之前同组提交，保证 mtime(spec) <= mtime(deck)（避免 guide 误判过期）。
        payload = {}
        if downgraded:
            payload[spec_path] = spec
        payload[deck] = _read_bytes(work)
        safeio.commit_files(payload, backup_suffix=".pre-anim")
        if downgraded:
            warnings.append(f"spec 已随 deck 同组提交降级项：{spec_path}")
        return applied, warnings
    finally:
        if not keep_work and os.path.exists(work):
            try:
                os.remove(work)
            except OSError as cleanup_exc:
                warnings.append(f"临时文件未能删除，可手动删除：{work}（{cleanup_exc}）")


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="写入动画")
    ap.add_argument("--deck", required=True)
    ap.add_argument("--spec", required=True)
    ap.add_argument("--backup", help="默认 <deck>.pre-anim.pptx")
    ap.add_argument("--keep-work", action="store_true")
    args = ap.parse_args(argv)  # 用法错误保持 argparse 的退出码 2

    try:
        deck = os.path.abspath(args.deck)
        spec_path = os.path.abspath(args.spec)
        backup = (os.path.abspath(args.backup) if args.backup
                  else os.path.splitext(deck)[0] + ".pre-anim.pptx")
        _assert_writable(deck)
        # 写入任何文件之前先确认关键路径互不相同（REPAIR_CONTRACT §2.2）；
        # 先查冲突再读 spec，否则 spec 与 deck 同一文件时会得到误导性的解码错误。
        safeio.require_distinct(
            [(deck, spec_path), (deck, backup), (spec_path, backup)],
            context="motion_apply")
        if not os.path.exists(spec_path):
            raise RuntimeError(f"找不到 spec：{spec_path}")
        spec = load_json(spec_path)
        # 先定下本轮真正的备份路径，再把该路径交给 apply_spec（保持 2 元组返回）。
        backup, _action, backup_message = resolve_backup(
            deck, backup, explicit=bool(args.backup))
        applied, warnings = apply_spec(deck, spec, backup, args.keep_work,
                                       spec_path=spec_path)
    except Exception as exc:
        print(f"[fail] {exc}")
        return 1

    for warning in warnings:
        print(f"[warn] {warning}")
    for line in backup_message.splitlines():
        print(line)
    target = deck
    if args.keep_work:
        target = target + ".work.pptx"
        print(f"[info] 保留工作副本，交付文件未替换：{target}")
    print(f"[ok] 写入 {applied} 个效果；本轮备份：{backup}")
    inspect = os.path.join(HERE, "inspect_deck.py")
    print(f"[next] python \"{inspect}\" --deck \"{target}\" --spec \"{spec_path}\"")
    return 0


if __name__ == "__main__":
    sys.exit(main())
