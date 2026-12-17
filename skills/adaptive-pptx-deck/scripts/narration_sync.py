#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Opt-in 演讲备注配音与句级字幕时间轴同步器（narration_sync.py）。

严格 Opt-in 设计：仅在显式传入 ``--with-narration`` 时执行，绝不影响默认零点击演示工作流。
支持读取 ``brief.json`` 的 ``pages[i].notes`` 或 ``deck.pptx`` 的演讲者备注页：
- 生成逐页 ``slide-NN.srt`` 与全稿 ``deck.srt`` 字幕时间轴 + ``narration_spec.json``；
- 音频合成引擎支持：``edge-tts``（在线神经语音）、``gemini-tts``（配环境变量 `GEMINI_API_KEY`）、
  ``sapi``（Windows 离线系统语音）、``dry-run``（离线确定性时长估算），`auto` 自动探测降级；
- 可选 ``--embed-audio`` 生成独立 ``<stem>_narrated.pptx``（写入 ``<p:transition advClick="0" advTm="...">``
  实现按配音时长自动翻页，并通过 safeio 原子提交，不改动原稿）。

用法：
  python scripts/narration_sync.py --deck out/deck.pptx --brief out/brief.json --out out --with-narration --embed-audio
"""
from __future__ import annotations

import argparse
import asyncio
import base64
import concurrent.futures
import hashlib
import io
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import tempfile
import time
import urllib.parse
import urllib.request
import wave
from typing import Any

from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        _stream.reconfigure(encoding="utf-8", errors="replace")

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

import safeio  # noqa: E402


def _split_sentences(text: str) -> list[str]:
    parts = [s.strip() for s in re.split(r"(?<=[。！？!?;；\n])", str(text or "")) if s.strip()]
    return parts or ([str(text).strip()] if str(text or "").strip() else [])


def _estimate_duration_ms(sentence: str) -> int:
    cjk = sum(1 for ch in sentence if 0x2E80 <= ord(ch) <= 0x9FFF)
    latin_words = len(re.findall(r"[A-Za-z0-9_.\-%]+", sentence))
    sec = cjk / 4.2 + latin_words / 2.8 + 0.35
    return max(1500, int(round(sec * 1000)))


def _fmt_srt_time(ms: int) -> str:
    ms = max(0, int(ms))
    h, rem = divmod(ms, 3600000)
    m, rem = divmod(rem, 60000)
    s, milli = divmod(rem, 1000)
    return f"{h:02d}:{m:02d}:{s:02d},{milli:03d}"


def _build_srt(entries: list[dict[str, Any]]) -> str:
    lines: list[str] = []
    for idx, ent in enumerate(entries, 1):
        lines.append(str(idx))
        lines.append(f"{_fmt_srt_time(ent['startMs'])} --> {_fmt_srt_time(ent['endMs'])}")
        lines.append(ent["text"])
        lines.append("")
    return "\n".join(lines)


def _detect_engine(requested: str) -> str:
    req = (requested or "auto").lower()
    if req != "auto":
        return req
    try:
        __import__("edge_tts")
        return "edge-tts"
    except Exception:
        pass
    if os.environ.get("GEMINI_API_KEY", "").strip():
        return "gemini-tts"
    if platform.system() == "Windows":
        return "sapi"
    return "dry-run"


def _mp3_duration_ms(mp3_path: str) -> int | None:
    """纯 Python 解析 MPEG 帧头估算真实 MP3 时长（兜底 edge-tts 无边界事件时避免提前截断）。"""
    try:
        with open(mp3_path, "rb") as fh:
            data = fh.read()
    except OSError:
        return None
    n = len(data)
    if n < 16:
        return None
    pos = 0
    if data[:3] == b"ID3" and n >= 10:
        tag_sz = (
            ((data[6] & 0x7F) << 21)
            | ((data[7] & 0x7F) << 14)
            | ((data[8] & 0x7F) << 7)
            | (data[9] & 0x7F)
        )
        pos = 10 + tag_sz

    br_v1_l3 = [0, 32, 40, 48, 56, 64, 80, 96, 112, 128, 160, 192, 224, 256, 320, 0]
    br_v2_l3 = [0, 8, 16, 24, 32, 40, 48, 56, 64, 80, 96, 112, 128, 144, 160, 0]
    sr_map = {
        3: [44100, 48000, 32000],
        2: [22050, 24000, 16000],
        0: [11025, 12000, 8000],
    }
    total_sec = 0.0
    frames = 0
    while pos + 4 <= n:
        b0, b1, b2 = data[pos], data[pos + 1], data[pos + 2]
        if b0 != 0xFF or (b1 & 0xE0) != 0xE0:
            pos += 1
            continue
        ver = (b1 >> 3) & 0x03
        layer = (b1 >> 1) & 0x03
        br_idx = (b2 >> 4) & 0x0F
        sr_idx = (b2 >> 2) & 0x03
        pad = (b2 >> 1) & 0x01
        if ver == 1 or layer != 1 or br_idx in (0, 15) or sr_idx == 3:
            pos += 1
            continue
        bitrate = (br_v1_l3[br_idx] if ver == 3 else br_v2_l3[br_idx]) * 1000
        sample_rate = sr_map[ver][sr_idx]
        spf = 1152 if ver == 3 else 576
        frame_len = int((spf * bitrate) // (8 * sample_rate)) + pad
        if frame_len < 4 or pos + frame_len > n:
            break
        total_sec += spf / float(sample_rate)
        frames += 1
        pos += frame_len
    return int(round(total_sec * 1000)) if frames > 0 else None


def _synth_sapi_batch(tasks: list[tuple[int, str, str]]) -> dict[int, int | None]:
    """单次 PowerShell 会话批量合成所有 SAPI 音频，并自动优选中文语音（避免每页冷启动 CLR）。"""
    results: dict[int, int | None] = {sno: None for sno, _, _ in tasks}
    if platform.system() != "Windows" or not tasks:
        return results
    manifest_items = [{"slide": sno, "text": str(txt), "wav": os.path.abspath(wp)} for sno, txt, wp in tasks]
    fd, manifest_path = tempfile.mkstemp(prefix="nar_sapi_", suffix=".json")
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as mf:
            json.dump(manifest_items, mf, ensure_ascii=False)
        ps_script = (
            "Add-Type -AssemblyName System.Speech; "
            "$s = New-Object System.Speech.Synthesis.SpeechSynthesizer; "
            "$zh = $s.GetInstalledVoices() | Where-Object { $_.Enabled -and $_.VoiceInfo.Culture.Name -like 'zh*' } | Select-Object -First 1; "
            "if ($zh) { $s.SelectVoice($zh.VoiceInfo.Name) }; "
            "$items = Get-Content -Raw -Encoding UTF8 $env:NAR_MANIFEST | ConvertFrom-Json; "
            "foreach ($it in @($items)) { "
            "  $s.SetOutputToWaveFile($it.wav); "
            "  $s.Speak([string]$it.text); "
            "}; "
            "$s.Dispose()"
        )
        encoded = base64.b64encode(ps_script.encode("utf-16-le")).decode("ascii")
        env = dict(os.environ)
        env["NAR_MANIFEST"] = manifest_path
        res = subprocess.run(
            ["powershell", "-NoProfile", "-EncodedCommand", encoded],
            check=False, capture_output=True, timeout=max(60, 25 * len(tasks)), env=env,
        )
        if res.returncode != 0:
            err_msg = (res.stderr or b"").decode("utf-8", errors="replace").strip()
            if err_msg:
                print(f"[warn] SAPI 批量合成异常（rc={res.returncode}）：{err_msg[:180]}", file=sys.stderr)
        for sno, _, wp in tasks:
            if os.path.isfile(wp) and os.path.getsize(wp) > 44:
                try:
                    with wave.open(wp, "rb") as wf:
                        frames = wf.getnframes()
                        rate_hz = wf.getframerate() or 22050
                        results[sno] = int(round((frames / float(rate_hz)) * 1000))
                except Exception:
                    results[sno] = None
    except Exception as exc:
        print(f"[warn] SAPI 批量合成异常：{exc}", file=sys.stderr)
    finally:
        safeio._remove_quietly(manifest_path)
    return results


def _synth_sapi(text: str, wav_path: str) -> int | None:
    res = _synth_sapi_batch([(1, text, wav_path)])
    return res.get(1)


def _synth_edge_tts(text: str, mp3_path: str, voice: str, rate: str) -> int | None:
    import edge_tts

    tmp_path = mp3_path + ".part"

    async def _run():
        comm = edge_tts.Communicate(text, voice=voice, rate=rate)
        last_end_ms = 0
        with open(tmp_path, "wb") as out_fh:
            async for chunk in comm.stream():
                ctype = chunk.get("type")
                if ctype == "audio":
                    out_fh.write(chunk["data"])
                elif ctype in ("WordBoundary", "SentenceBoundary"):
                    end_ms = int((chunk.get("offset", 0) + chunk.get("duration", 0)) / 10000)
                    last_end_ms = max(last_end_ms, end_ms)
        return last_end_ms

    async def _run_bounded():
        return await asyncio.wait_for(_run(), timeout=60.0)

    try:
        try:
            asyncio.get_running_loop()
            with concurrent.futures.ThreadPoolExecutor(max_workers=1) as ex:
                dur = ex.submit(lambda: asyncio.run(_run_bounded())).result(timeout=65.0)
        except RuntimeError:
            dur = asyncio.run(_run_bounded())
        if not os.path.isfile(tmp_path) or os.path.getsize(tmp_path) == 0:
            raise RuntimeError("edge-tts 返回空音频文件")
        safeio._replace_with_retry(tmp_path, mp3_path)
        if dur and dur > 0:
            return dur
        return _mp3_duration_ms(mp3_path)
    except Exception:
        safeio._remove_quietly(tmp_path)
        raise


def _synth_gemini_tts(text: str, wav_path: str, voice: str = "Kore") -> int | None:
    key = os.environ.get("GEMINI_API_KEY", "").strip()
    if not key:
        return None
    endpoint = (
        "https://generativelanguage.googleapis.com/v1beta/models/"
        "gemini-2.5-flash-preview-tts:generateContent"
    )
    payload = json.dumps({
        "contents": [{"parts": [{"text": text}]}],
        "generationConfig": {
            "responseModalities": ["AUDIO"],
            "speechConfig": {
                "voiceConfig": {"prebuiltVoiceConfig": {"voiceName": voice if voice.isalpha() else "Kore"}}
            },
        },
    }).encode("utf-8")
    req = urllib.request.Request(
        endpoint,
        data=payload,
        headers={"Content-Type": "application/json", "x-goog-api-key": key},
    )
    with urllib.request.urlopen(req, timeout=60) as resp:
        data = json.load(resp)
    parts = (((data.get("candidates") or [{}])[0].get("content") or {}).get("parts") or [])
    for part in parts:
        inline = part.get("inlineData") or {}
        b64 = inline.get("data")
        if not b64:
            continue
        mime = str(inline.get("mimeType") or "audio/L16;rate=24000").lower()
        raw_audio = base64.b64decode(b64)
        tmp_wav = f"{wav_path}.{os.getpid()}.tmp.wav"
        try:
            if "wav" in mime and raw_audio[:4] == b"RIFF":
                with open(tmp_wav, "wb") as wf_raw:
                    wf_raw.write(raw_audio)
                safeio._replace_with_retry(tmp_wav, wav_path)
                with wave.open(wav_path, "rb") as wf:
                    return int(round((wf.getnframes() / float(wf.getframerate() or 24000)) * 1000))
            m_rate = re.search(r"rate=(\d+)", mime)
            sample_rate = int(m_rate.group(1)) if m_rate else 24000
            with wave.open(tmp_wav, "wb") as wf:
                wf.setnchannels(1)
                wf.setsampwidth(2)
                wf.setframerate(sample_rate)
                wf.writeframes(raw_audio)
            safeio._replace_with_retry(tmp_wav, wav_path)
            return int(round((len(raw_audio) / float(sample_rate * 2)) * 1000))
        finally:
            safeio._remove_quietly(tmp_wav)
    return None


def _extract_scripts(deck_path: str, brief_path: str | None) -> list[tuple[int, str]]:
    prs = Presentation(deck_path)
    slide_cnt = len(prs.slides)
    notes_by_slide: dict[int, str] = {}
    if brief_path and os.path.isfile(brief_path):
        with open(brief_path, "r", encoding="utf-8-sig") as fh:
            brief = json.load(fh)
        brief_pages = brief.get("pages") or []
        if len(brief_pages) != slide_cnt:
            print(
                f"[warn] brief 页数（{len(brief_pages)}）与 deck 页数（{slide_cnt}）不一致，"
                "已改为仅从幻灯片内置演讲者备注读取讲稿以避免配音错页",
                file=sys.stderr,
            )
        else:
            for idx, p in enumerate(brief_pages, 1):
                if isinstance(p, dict) and p.get("notes"):
                    notes_by_slide[idx] = str(p["notes"]).strip()

    out: list[tuple[int, str]] = []
    for idx, slide in enumerate(prs.slides, 1):
        txt = notes_by_slide.get(idx, "")
        if not txt:
            try:
                if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                    txt = (slide.notes_slide.notes_text_frame.text or "").strip()
            except Exception:
                txt = ""
        out.append((idx, txt))
    return out


_MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"
_REL_AUDIO = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio"
_REL_MEDIA = "http://schemas.microsoft.com/office/2007/relationships/media"
# 1×1 透明 PNG（用于不可见的隐藏音频图标占位图）
_TINY_PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII="
)


def _strip_existing_narration_audio(slide) -> None:
    """重跑配音前清理已存在的 nar_audio_* 形状及其 <p:audio>/<p:cmd> 节点，防止叠音。"""
    old_spids: set[str] = set()
    for sh in list(slide.shapes):
        if (sh.name or "").startswith("nar_audio_"):
            el = sh._element
            for cnv in el.iter(qn("p:cNvPr")):
                if cnv.get("id"):
                    old_spids.add(str(cnv.get("id")))
            parent = el.getparent()
            if parent is not None:
                parent.remove(el)
    if not old_spids:
        return
    timing = slide._element.find(qn("p:timing"))
    if timing is None:
        return
    for node_tag in (qn("p:audio"), qn("p:cmd")):
        for node in list(timing.iter(node_tag)):
            sp_tgts = [t.get("spid") for t in node.iter(qn("p:spTgt"))]
            if any(s in old_spids for s in sp_tgts):
                victim = node
                if node_tag == qn("p:cmd"):
                    p1 = node.getparent()
                    if p1 is not None and p1.tag == qn("p:childTnLst"):
                        p2 = p1.getparent()
                        if p2 is not None and p2.tag == qn("p:cTn") and p2.getparent() is not None and p2.getparent().tag == qn("p:par"):
                            victim = p2.getparent()
                vp = victim.getparent()
                if vp is not None:
                    vp.remove(victim)


def _embed_slide_audio_ooxml(slide, audio_path: str, slide_no: int) -> int:
    """把音频文件嵌入幻灯片包并挂载标准 PowerPoint 自动播放时间树（<p:audio> + mainSeq <p:cmd playFrom>）。"""
    from pptx.opc.package import Part
    from pptx.opc.packuri import PackURI

    _strip_existing_narration_audio(slide)

    ext = os.path.splitext(audio_path)[1].lower().lstrip(".") or "wav"
    ctype = "audio/mpeg" if ext == "mp3" else "audio/wav"
    with open(audio_path, "rb") as fh:
        audio_blob = fh.read()

    pkg = slide.part.package
    existing_uris = {str(p.partname) for p in pkg.iter_parts()}
    cand_uri = f"/ppt/media/narration_p{slide_no:02d}.{ext}"
    seq_n = 2
    while cand_uri in existing_uris:
        cand_uri = f"/ppt/media/narration_p{slide_no:02d}_{seq_n}.{ext}"
        seq_n += 1
    partname = PackURI(cand_uri)
    media_part = Part(partname, ctype, pkg, audio_blob)
    r_audio = slide.part.relate_to(media_part, _REL_AUDIO)
    r_media = slide.part.relate_to(media_part, _REL_MEDIA)

    from pptx.util import Pt
    pic = slide.shapes.add_picture(io.BytesIO(_TINY_PNG), Pt(-36), Pt(-36), Pt(24), Pt(24))
    pic.name = f"nar_audio_{slide_no:02d}"
    pic_el = pic._element
    cnv_pr = pic_el.find(".//" + qn("p:cNvPr"))
    spid = int(cnv_pr.get("id")) if cnv_pr is not None else 0

    nv_pr = pic_el.find(qn("p:nvPicPr") + "/" + qn("p:nvPr"))
    if nv_pr is not None:
        audio_file = etree.SubElement(nv_pr, qn("a:audioFile"))
        audio_file.set(qn("r:link"), r_audio)
        ext_lst = etree.SubElement(nv_pr, qn("p:extLst"))
        ext_el = etree.SubElement(ext_lst, qn("p:ext"))
        ext_el.set("uri", "{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}")
        p14_media = etree.SubElement(ext_el, f"{{{_P14_NS}}}media")
        p14_media.set(qn("r:embed"), r_media)

    sld_el = slide._element
    timing = sld_el.find(qn("p:timing"))
    if timing is None:
        timing = etree.Element(qn("p:timing"))
        ext_root = sld_el.find(qn("p:extLst"))
        if ext_root is not None:
            ext_root.addprevious(timing)
        else:
            sld_el.append(timing)
    tn_lst = timing.find(qn("p:tnLst"))
    if tn_lst is None:
        tn_lst = etree.SubElement(timing, qn("p:tnLst"))
    root_par = tn_lst.find(qn("p:par"))
    if root_par is None:
        root_par = etree.SubElement(tn_lst, qn("p:par"))
        root_ctn = etree.SubElement(root_par, qn("p:cTn"))
        root_ctn.set("id", "1")
        root_ctn.set("dur", "indefinite")
        root_ctn.set("restart", "never")
        root_ctn.set("nodeType", "tmRoot")
    else:
        root_ctn = root_par.find(qn("p:cTn"))
        if root_ctn is None:
            root_ctn = etree.SubElement(root_par, qn("p:cTn"))
            root_ctn.set("id", "1")
            root_ctn.set("dur", "indefinite")
            root_ctn.set("restart", "never")
            root_ctn.set("nodeType", "tmRoot")
    child_tn = root_ctn.find(qn("p:childTnLst"))
    if child_tn is None:
        child_tn = etree.SubElement(root_ctn, qn("p:childTnLst"))

    max_id = 1
    for ctn in timing.iter(qn("p:cTn")):
        try:
            max_id = max(max_id, int(ctn.get("id") or 1))
        except ValueError:
            pass

    def _next_id() -> str:
        nonlocal max_id
        max_id += 1
        return str(max_id)

    main_seq_child = None
    for seq in child_tn.findall(qn("p:seq")):
        s_ctn = seq.find(qn("p:cTn"))
        if s_ctn is not None and s_ctn.get("nodeType") == "mainSeq":
            main_seq_child = s_ctn.find(qn("p:childTnLst"))
            if main_seq_child is None:
                main_seq_child = etree.SubElement(s_ctn, qn("p:childTnLst"))
            break
    if main_seq_child is None:
        seq = etree.SubElement(child_tn, qn("p:seq"))
        seq.set("concurrent", "1")
        seq.set("nextAc", "seek")
        s_ctn = etree.SubElement(seq, qn("p:cTn"))
        s_ctn.set("id", _next_id())
        s_ctn.set("dur", "indefinite")
        s_ctn.set("nodeType", "mainSeq")
        main_seq_child = etree.SubElement(s_ctn, qn("p:childTnLst"))

    click_par = etree.SubElement(main_seq_child, qn("p:par"))
    c1 = etree.SubElement(click_par, qn("p:cTn"))
    c1.set("id", _next_id())
    c1.set("fill", "hold")
    c1_st = etree.SubElement(c1, qn("p:stCondLst"))
    etree.SubElement(c1_st, qn("p:cond")).set("delay", "0")
    c1_ch = etree.SubElement(c1, qn("p:childTnLst"))

    grp_par = etree.SubElement(c1_ch, qn("p:par"))
    c2 = etree.SubElement(grp_par, qn("p:cTn"))
    c2.set("id", _next_id())
    c2.set("fill", "hold")
    c2_st = etree.SubElement(c2, qn("p:stCondLst"))
    etree.SubElement(c2_st, qn("p:cond")).set("delay", "0")
    c2_ch = etree.SubElement(c2, qn("p:childTnLst"))

    eff_par = etree.SubElement(c2_ch, qn("p:par"))
    c3 = etree.SubElement(eff_par, qn("p:cTn"))
    c3.set("id", _next_id())
    c3.set("presetID", "1")
    c3.set("presetClass", "mediacall")
    c3.set("presetSubtype", "0")
    c3.set("fill", "hold")
    c3.set("nodeType", "withEffect")
    c3_st = etree.SubElement(c3, qn("p:stCondLst"))
    etree.SubElement(c3_st, qn("p:cond")).set("delay", "0")
    c3_ch = etree.SubElement(c3, qn("p:childTnLst"))

    cmd_el = etree.SubElement(c3_ch, qn("p:cmd"))
    cmd_el.set("type", "call")
    cmd_el.set("cmd", "playFrom(0.0)")
    c_bhvr = etree.SubElement(cmd_el, qn("p:cBhvr"))
    cb_ctn = etree.SubElement(c_bhvr, qn("p:cTn"))
    cb_ctn.set("id", _next_id())
    cb_ctn.set("dur", "1")
    cb_ctn.set("fill", "hold")
    cb_tgt = etree.SubElement(c_bhvr, qn("p:tgtEl"))
    etree.SubElement(cb_tgt, qn("p:spTgt")).set("spid", str(spid))

    audio_el = etree.SubElement(child_tn, qn("p:audio"))
    c_media = etree.SubElement(audio_el, qn("p:cMediaNode"))
    c_media.set("vol", "80000")
    c_media.set("showWhenStopped", "0")
    m_ctn = etree.SubElement(c_media, qn("p:cTn"))
    m_ctn.set("id", _next_id())
    m_ctn.set("fill", "hold")
    m_ctn.set("display", "0")
    st_lst = etree.SubElement(m_ctn, qn("p:stCondLst"))
    etree.SubElement(st_lst, qn("p:cond")).set("delay", "indefinite")
    end_lst = etree.SubElement(m_ctn, qn("p:endCondLst"))
    end_cond = etree.SubElement(end_lst, qn("p:cond"))
    end_cond.set("evt", "onStopAudio")
    end_cond.set("delay", "0")
    etree.SubElement(end_cond, qn("p:tgtEl")).append(etree.Element(qn("p:sldTgt")))
    tgt_el = etree.SubElement(c_media, qn("p:tgtEl"))
    sp_tgt = etree.SubElement(tgt_el, qn("p:spTgt"))
    sp_tgt.set("spid", str(spid))
    return spid


def _apply_auto_advance_transitions(
    src_pptx: str,
    dst_pptx: str,
    dur_by_slide: dict[int, int],
    audio_by_slide: dict[int, str] | None = None,
) -> int:
    """写入自动翻页时间并嵌入已合成的每页音频（兼容 Morph <mc:AlternateContent> 与 CT_Slide 顺序）。"""
    prs = Presentation(src_pptx)
    embedded_count = 0
    for idx, slide in enumerate(prs.slides, 1):
        dur_ms = dur_by_slide.get(idx)
        audio_p = (audio_by_slide or {}).get(idx)
        if audio_p and os.path.isfile(audio_p) and os.path.getsize(audio_p) > 0:
            _embed_slide_audio_ooxml(slide, audio_p, idx)
            embedded_count += 1
        if not dur_ms or dur_ms <= 0:
            continue
        el = slide._element
        # 优先更新 Morph 页 <mc:AlternateContent> 内的 Choice/Fallback <p:transition>，禁止产生重复节点
        ac_updated = False
        for ac in el.findall(f"{{{_MC_NS}}}AlternateContent"):
            trans_nodes = ac.findall(".//" + qn("p:transition"))
            if trans_nodes:
                for tn in trans_nodes:
                    tn.set("advClick", "0")
                    tn.set("advTm", str(int(dur_ms)))
                ac_updated = True
                break
        if not ac_updated:
            trans = el.find(qn("p:transition"))
            if trans is None:
                trans = etree.Element(qn("p:transition"))
                # CT_Slide 顺序：cSld -> clrMapOvr -> transition -> timing -> extLst
                anchor = el.find(qn("p:timing"))
                if anchor is None:
                    anchor = el.find(qn("p:extLst"))
                if anchor is not None:
                    anchor.addprevious(trans)
                else:
                    el.append(trans)
            trans.set("advClick", "0")
            trans.set("advTm", str(int(dur_ms)))

    dst_dir = os.path.dirname(os.path.abspath(dst_pptx))
    os.makedirs(dst_dir, exist_ok=True)
    fd, stage = tempfile.mkstemp(prefix=os.path.basename(dst_pptx) + ".", suffix=".stage.pptx", dir=dst_dir)
    os.close(fd)
    blob = None
    try:
        prs.save(stage)
        with open(stage, "rb") as fh:
            blob = fh.read()
    finally:
        if os.path.exists(stage):
            try:
                os.remove(stage)
            except OSError:
                pass
    if not blob:
        raise RuntimeError(f"配音版暂存文件为空：{stage}")
    safeio.commit_files({dst_pptx: blob}, backup_suffix=".pre-narrated")
    return embedded_count


def sync_narration(
    deck_path: str,
    out_dir: str,
    *,
    brief_path: str | None = None,
    engine: str = "auto",
    voice: str = "zh-CN-XiaoxiaoNeural",
    rate: str = "+0%",
    embed_audio: bool = False,
) -> dict[str, Any]:
    deck_abs = os.path.abspath(deck_path)
    out_abs = os.path.abspath(out_dir)
    if not os.path.isfile(deck_abs):
        raise FileNotFoundError(f"输入 PPTX 不存在：{deck_abs}")

    nar_dir = os.path.join(out_abs, "narration")
    cache_dir = os.path.join(nar_dir, ".cache")
    os.makedirs(cache_dir, exist_ok=True)
    eff_engine = _detect_engine(engine)
    scripts = _extract_scripts(deck_abs, brief_path)

    slides_spec: list[dict[str, Any]] = []
    deck_srt_entries: list[dict[str, Any]] = []
    file_payloads: dict[str, Any] = {}
    global_cursor_ms = 0
    dur_by_slide: dict[int, int] = {}
    audio_by_slide: dict[int, str] = {}
    eff_voice = (
        (voice if voice.isalpha() else "Kore")
        if eff_engine == "gemini-tts"
        else ("system-default" if eff_engine in ("sapi", "dry-run") else voice)
    )

    ext_for_engine = "mp3" if eff_engine == "edge-tts" else "wav"
    synth_results: dict[int, tuple[str | None, int | None]] = {}
    pending_sapi: list[tuple[int, str, str, str]] = []
    pending_remote: list[tuple[int, str, str, str]] = []

    for slide_no, text in scripts:
        sentences = _split_sentences(text)
        if not sentences or eff_engine == "dry-run":
            synth_results[slide_no] = (None, None)
            continue
        cache_key = hashlib.sha256(
            f"{eff_engine}|{eff_voice}|{rate}|{text}".encode("utf-8")
        ).hexdigest()[:20]
        cached_audio = os.path.join(cache_dir, f"{cache_key}.{ext_for_engine}")
        cached_meta = os.path.join(cache_dir, f"{cache_key}.json")
        dst_audio = os.path.join(nar_dir, f"slide-{slide_no:02d}.{ext_for_engine}")
        if os.path.isfile(cached_audio) and os.path.getsize(cached_audio) > 44:
            shutil.copyfile(cached_audio, dst_audio)
            cached_dur = None
            if os.path.isfile(cached_meta):
                try:
                    with open(cached_meta, "r", encoding="utf-8") as mf:
                        cached_dur = json.load(mf).get("durationMs")
                except Exception:
                    cached_dur = None
            if not cached_dur:
                cached_dur = _mp3_duration_ms(dst_audio) if ext_for_engine == "mp3" else None
            synth_results[slide_no] = (dst_audio, cached_dur)
            continue
        if eff_engine == "sapi":
            pending_sapi.append((slide_no, text, dst_audio, cached_audio))
        elif eff_engine in ("edge-tts", "gemini-tts"):
            pending_remote.append((slide_no, text, dst_audio, cached_audio))
        else:
            synth_results[slide_no] = (None, None)

    if pending_sapi:
        batch_durs = _synth_sapi_batch([(s, t, dst) for s, t, dst, _ in pending_sapi])
        for sno, _, dst, c_audio in pending_sapi:
            dur_val = batch_durs.get(sno)
            if dur_val and os.path.isfile(dst) and os.path.getsize(dst) > 44:
                shutil.copyfile(dst, c_audio)
                safeio.atomic_write_json(os.path.splitext(c_audio)[0] + ".json", {"durationMs": dur_val})
                synth_results[sno] = (dst, dur_val)
            else:
                synth_results[sno] = (None, None)

    if pending_remote:
        def _run_one_remote(item):
            sno, txt, dst, c_audio = item
            try:
                if eff_engine == "edge-tts":
                    dur_v = _synth_edge_tts(txt, dst, voice, rate)
                else:
                    dur_v = _synth_gemini_tts(txt, dst, voice)
                if os.path.isfile(dst) and os.path.getsize(dst) > 44:
                    shutil.copyfile(dst, c_audio)
                    if dur_v:
                        safeio.atomic_write_json(os.path.splitext(c_audio)[0] + ".json", {"durationMs": dur_v})
                    return sno, dst, dur_v
            except Exception as exc:
                print(f"[warn] p{sno:02d} {eff_engine} 失败，回退时长估算：{exc}")
            return sno, None, None

        with concurrent.futures.ThreadPoolExecutor(max_workers=min(4, len(pending_remote))) as ex:
            for sno, af, dur_v in ex.map(_run_one_remote, pending_remote):
                synth_results[sno] = (af, dur_v)

    for slide_no, text in scripts:
        sentences = _split_sentences(text)
        if not sentences:
            slides_spec.append({
                "slide": slide_no,
                "text": "",
                "durationMs": 0,
                "audioFile": None,
                "srtFile": None,
                "sentences": [],
            })
            continue

        est_list = [_estimate_duration_ms(s) for s in sentences]
        audio_file, actual_ms = synth_results.get(slide_no, (None, None))

        total_est = sum(est_list) or 1
        slide_dur_ms = actual_ms if (actual_ms and actual_ms > 0) else total_est
        if audio_file:
            audio_by_slide[slide_no] = audio_file

        sent_records: list[dict[str, Any]] = []
        local_cursor = 0
        for i, (sent, est) in enumerate(zip(sentences, est_list)):
            if i == len(sentences) - 1:
                dur_i = max(300, slide_dur_ms - local_cursor)
            else:
                dur_i = max(300, int(round(slide_dur_ms * (est / float(total_est)))))
            sent_records.append({
                "text": sent,
                "startMs": local_cursor,
                "endMs": local_cursor + dur_i,
            })
            deck_srt_entries.append({
                "text": f"[P{slide_no}] {sent}",
                "startMs": global_cursor_ms + local_cursor,
                "endMs": global_cursor_ms + local_cursor + dur_i,
            })
            local_cursor += dur_i

        effective_slide_ms = max(slide_dur_ms, local_cursor)
        dur_by_slide[slide_no] = effective_slide_ms + (400 if audio_file else 0)
        srt_p = os.path.join(nar_dir, f"slide-{slide_no:02d}.srt")
        file_payloads[srt_p] = _build_srt(sent_records).encode("utf-8")
        slides_spec.append({
            "slide": slide_no,
            "text": text,
            "durationMs": effective_slide_ms,
            "audioFile": audio_file,
            "srtFile": srt_p,
            "sentences": sent_records,
        })
        global_cursor_ms += effective_slide_ms

    deck_srt_path = os.path.join(nar_dir, "deck.srt")
    spec_path = os.path.join(nar_dir, "narration_spec.json")
    spec_data = {
        "formatVersion": 1,
        "generatedAt": time.strftime("%Y-%m-%dT%H:%M:%S"),
        "deck": deck_abs,
        "engine": eff_engine,
        "voice": eff_voice,
        "totalDurationMs": global_cursor_ms,
        "deckSrt": deck_srt_path,
        "slides": slides_spec,
    }
    file_payloads[deck_srt_path] = _build_srt(deck_srt_entries).encode("utf-8")
    file_payloads[spec_path] = spec_data
    safeio.commit_files(file_payloads, backup_suffix=".pre-narration")

    narrated_pptx = None
    embedded_audio_count = 0
    if embed_audio:
        stem = os.path.splitext(os.path.basename(deck_abs))[0]
        narrated_pptx = os.path.join(out_abs, f"{stem}_narrated.pptx")
        embedded_audio_count = _apply_auto_advance_transitions(
            deck_abs, narrated_pptx, dur_by_slide, audio_by_slide=audio_by_slide
        )
        print(f"[ok] 配音自动切页版：{narrated_pptx}（已内嵌 {embedded_audio_count} 页音频）")

    print(
        f"[ok] 字幕与配音同步完成（engine={eff_engine}）：{spec_path}"
        f"（有配音 {sum(1 for s in slides_spec if s['durationMs'] > 0)}/{len(slides_spec)} 页，"
        f"总时长 {global_cursor_ms / 1000.0:.1f}s）"
    )
    return {
        "specPath": spec_path,
        "deckSrt": deck_srt_path,
        "engine": eff_engine,
        "totalDurationMs": global_cursor_ms,
        "narratedPptx": narrated_pptx,
    }


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="Opt-in 演讲备注配音与 SRT 字幕同步器")
    ap.add_argument("--deck", required=True, help="输入 .pptx 路径")
    ap.add_argument("--brief", help="可选：brief.json（优先读取 pages[].notes）")
    ap.add_argument("--out", required=True, help="输出根目录（写入 <out>/narration/）")
    ap.add_argument("--with-narration", action="store_true",
                    help="显式启用配音/字幕同步（Opt-in；不传则无副作用直接退出）")
    ap.add_argument("--engine", default="auto", choices=("auto", "edge-tts", "gemini-tts", "sapi", "dry-run"))
    ap.add_argument("--voice", default="zh-CN-XiaoxiaoNeural")
    ap.add_argument("--rate", default="+0%")
    ap.add_argument("--embed-audio", action="store_true", help="输出带按配音时长自动翻页的 <stem>_narrated.pptx")
    args = ap.parse_args(argv)

    if not args.with_narration:
        print("[skip] 配音与字幕同步属于按需能力（Opt-in）：未传 --with-narration，已保持原稿与默认零点击流程不变。")
        return 0

    try:
        sync_narration(
            args.deck,
            args.out,
            brief_path=args.brief,
            engine=args.engine,
            voice=args.voice,
            rate=args.rate,
            embed_audio=args.embed_audio,
        )
        return 0
    except Exception as exc:  # noqa: BLE001
        print(f"[fail] {type(exc).__name__}: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
