#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""全量审计修复与优化回归测试套件（完全离线、Windows/Linux 通用）。

覆盖 Phase 1–5 所有核心 P0/P1/P2 修复点：
- 网络 SSRF / 重定向 / Zip 炸弹防护（net_utils）
- OOXML / QA 四态公共工具（ooxml_utils / qa_common）
- 单位规范化幂等、语义前缀、安全写入、主题校验（units / semantics / safeio / theme_lint）
- 模块化 archetypes 包兼容、版式几何边界、原生图表预校验、图标分词、梯度方向
- SVG XXE 防护、<use> 递归与环检测、复合路径镂空、形态上限
- patch_deck 双重替换与 <p:sldTgt/> 保护、r:link 清理
- 模板 tint 公式、搜索词解析、ID 安全校验、template_bind body_lines 回归
- Preview Studio 路径隔离与 XSS 安全防护
- Morph/Motion/QA/Retrofit：占位符换壳 xfrm、lxml RiseSmall、半透明 scrim 保护、
  卡片组件不覆盖 v4 规则、inspect/morph_audit COM 快照复用、photo_hunt/spec_fixups/guide.next
"""
from __future__ import annotations

import hashlib
import io
import json
import os
import sys
import tempfile
import unittest
import zipfile

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

SCRIPTS_DIR = os.path.dirname(os.path.abspath(__file__))
SKILL_DIR = os.path.dirname(SCRIPTS_DIR)
if SCRIPTS_DIR not in sys.path:
    sys.path.insert(0, SCRIPTS_DIR)
RETROFIT_DIR = os.path.join(SCRIPTS_DIR, "retrofit")
if RETROFIT_DIR not in sys.path:
    sys.path.insert(0, RETROFIT_DIR)


class AuditRegressionTests(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory(prefix="audit-reg-")
        self.root = self._tmp.name

    def tearDown(self):
        self._tmp.cleanup()

    # ------------------------------------------------------------ 1. net_utils
    def test_01_net_utils_ssrf_and_zip_bomb(self):
        import net_utils

        for bad_url in (
            "file:///etc/passwd",
            "ftp://example.com/a.pptx",
            "http://127.0.0.1/secret",
            "http://[::1]/secret",
            "http://169.254.169.254/latest/meta-data/",
            "http://10.0.0.1/internal",
            "http://192.168.1.1/admin",
            "http://[::ffff:127.0.0.1]/loop",
        ):
            with self.assertRaises(net_utils.NetworkSecurityError, msg=f"should block {bad_url}"):
                net_utils.assert_safe_public_url(bad_url)

        # Zip bomb check
        zpath = os.path.join(self.root, "bomb.zip")
        with zipfile.ZipFile(zpath, "w", zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("big.txt", b"A" * (512 * 1024))
        with zipfile.ZipFile(zpath, "r") as zf:
            with self.assertRaises(net_utils.ZipSecurityError):
                net_utils.safe_zip_check_total(zf, max_total_bytes=64 * 1024)
            with self.assertRaises(net_utils.ZipSecurityError):
                net_utils.safe_zip_read(zf, "big.txt", max_entry_bytes=64 * 1024)
            data = net_utils.safe_zip_read(zf, "big.txt", max_entry_bytes=1024 * 1024, max_ratio=10000.0)
            self.assertEqual(len(data), 512 * 1024)

    # ------------------------------------------------------------ 2. ooxml_utils & qa_common
    def test_02_ooxml_utils_and_qa_common(self):
        import ooxml_utils
        import qa_common

        self.assertEqual(ooxml_utils.normalize_hex("#abc"), "AABBCC")
        self.assertEqual(ooxml_utils.normalize_hex("1a2b3c"), "1A2B3C")
        with self.assertRaises(ValueError):
            ooxml_utils.normalize_hex("ZZZZZZ")
        self.assertLess(ooxml_utils.hex_luma("111111"), 50)
        self.assertGreater(ooxml_utils.hex_luma("FAFAFA"), 240)

        # <a:ea> schema ordering before <a:cs>/<a:hlinkClick>/<a:extLst>
        rpr = etree.Element(qn("a:rPr"))
        etree.SubElement(rpr, qn("a:cs")).set("typeface", "Arial")
        etree.SubElement(rpr, qn("a:extLst"))
        ooxml_utils.set_rpr_ea_ordered(rpr, "Noto Sans SC")
        tags = [el.tag for el in rpr]
        self.assertLess(tags.index(qn("a:ea")), tags.index(qn("a:cs")))
        self.assertLess(tags.index(qn("a:ea")), tags.index(qn("a:extLst")))

        # cleanup_presentation_slide_refs
        prs = Presentation()
        p14_ns = ooxml_utils.P14_NS
        ext_lst = etree.SubElement(prs._element, qn("p:extLst"))
        ext = etree.SubElement(ext_lst, qn("p:ext"), uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}")
        sec_lst = etree.SubElement(ext, f"{{{p14_ns}}}sectionLst")
        sec = etree.SubElement(sec_lst, f"{{{p14_ns}}}section", name="S1")
        id_lst = etree.SubElement(sec, f"{{{p14_ns}}}sldIdLst")
        etree.SubElement(id_lst, f"{{{p14_ns}}}sldId", id="256")
        etree.SubElement(id_lst, f"{{{p14_ns}}}sldId", id="257")
        changed = ooxml_utils.cleanup_presentation_slide_refs(
            prs, removed_ids={"256"}, id_remap={"257": "300"}
        )
        self.assertGreaterEqual(changed, 2)
        remaining_ids = [el.get("id") for el in prs._element.iter(f"{{{p14_ns}}}sldId")]
        self.assertEqual(remaining_ids, ["300"])

        # qa_common
        with self.assertRaises(ValueError):
            qa_common.make_check("x", qa_common.EXEMPT, "no reason")
        c_pass = qa_common.make_check("a", qa_common.PASS, "ok")
        c_ex = qa_common.make_check("b", qa_common.EXEMPT, "ok", exempt_reason="static")
        c_inc = qa_common.make_check("c", qa_common.INCOMPLETE, "missing", required=True)
        self.assertTrue(c_pass["ok"] and c_ex["ok"] and not c_inc["ok"])
        s1 = qa_common.summarize_checks([c_pass, c_ex])
        self.assertTrue(s1["deliverable"] and s1["failed"] == 0 and s1["incomplete"] == 0)
        s2 = qa_common.summarize_checks([c_pass, c_inc])
        self.assertFalse(s2["deliverable"])
        self.assertEqual(s2["requiredMissing"], ["c"])

    # ------------------------------------------------------------ 3. units / semantics / safeio / theme_lint
    def test_03_units_semantics_safeio_theme_lint(self):
        import safeio
        import semantics
        import theme_lint
        import units

        raw_inv = {
            "formatVersion": 2,
            "geometryUnit": "pt",
            "producer": "build_deck",
            "widthPt": 960,
            "heightPt": 540,
            "warnings": [],
            "degraded": False,
            "hybridSummary": {"template": 1},
            "slides": [{
                "index": 1,
                "archetype": "cover",
                "shapes": [{
                    "name": "t_title", "role": "t", "geometryUnit": "pt",
                    "x": 72, "y": 72, "w": 360, "h": 72,
                }],
            }],
        }
        norm1 = units.normalize_inventory(raw_inv)
        norm2 = units.normalize_inventory(norm1)  # idempotency!
        self.assertEqual(norm1["slides"][0]["shapes"][0]["w"], norm2["slides"][0]["shapes"][0]["w"])
        self.assertEqual(norm1["slides"][0]["shapes"][0]["geometryUnit"], "in")
        self.assertEqual(norm1.get("hybridSummary"), {"template": 1})
        self.assertEqual(norm1.get("warnings"), [])

        bad_ver = dict(raw_inv, formatVersion=99)
        with self.assertRaises(units.UnitsError):
            units.normalize_inventory(bad_ver)

        # semantics
        self.assertEqual(semantics.parse_shape("!!t_title")["role"], "t")
        self.assertEqual(semantics.parse_shape("!!t_title")["comp"], "title")
        self.assertTrue(semantics.parse_shape("!b_tag0")["known"])
        self.assertTrue(semantics.parse_shape("q_pill1")["known"])
        self.assertEqual(semantics.parse_shape("a_bg_ph_t")["comp"], "bg")

        # safeio backup_suffix=None
        dst = os.path.join(self.root, "out.json")
        safeio.commit_files({dst: {"a": 1}}, backup_suffix=None)
        safeio.commit_files({dst: {"a": 2}}, backup_suffix=None)
        self.assertEqual(os.listdir(self.root), ["out.json"])

        # theme_lint rejects bad hex
        bad_theme = os.path.join(self.root, "bad_theme.json")
        with open(bad_theme, "w", encoding="utf-8") as fh:
            json.dump({"colors": {"bg": "NOTHEX", "text": "000000"}}, fh)
        ok, _ = theme_lint.lint_theme(bad_theme)
        self.assertFalse(ok)

    # ------------------------------------------------------------ 4. archetypes / deckkit / icon_kit / native_chart_kit
    def test_04_archetypes_modular_and_geometry_fixes(self):
        import archetypes
        import build_deck
        import deckkit
        import icon_kit
        import native_chart_kit

        self.assertGreaterEqual(len(archetypes.REGISTRY), 17)
        # icon_kit hyphen word-boundary matching
        self.assertNotEqual(icon_kit.resolve_icon_name("block"), "lock")
        self.assertEqual(icon_kit.resolve_icon_name("lock"), "lock")

        # clockwise gradient angle + alpha
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        shp = slide.shapes.add_shape(1, Inches(1), Inches(1), Inches(2), Inches(1))
        deckkit._apply_gradient(
            shp,
            {"angle": 90, "stops": [(0.0, "FF0000"), (1.0, "0000FF")]},
            opacity=0.5,
        )
        lin = shp._element.spPr.find(".//" + qn("a:lin"))
        self.assertIsNotNone(lin)
        self.assertEqual(lin.get("ang"), "5400000")
        alphas = shp._element.spPr.findall(".//" + qn("a:alpha"))
        self.assertTrue(any(a.get("val") == "50000" for a in alphas))

        # native_chart_kit pre-validation leaves no orphan chart shape
        before_cnt = len(slide.shapes)
        with self.assertRaises(ValueError):
            native_chart_kit.add_native_chart(
                slide,
                {"type": "bar", "categories": ["A", "B"], "series": [{"name": "S", "values": [1, 2]}], "x_rotation": 120},
                (Inches(1), Inches(1), Inches(4), Inches(3)),
                theme=None,
            )
        self.assertEqual(len(slide.shapes), before_cnt)

        # build_deck edge cases: 5 KPIs, steps takeaway, string timeline/grid items, null meta
        brief = {
            "meta": None,
            "theme": "swiss-modern",
            "pages": [
                {"archetype": "kpis", "title": "五项指标", "items": [
                    {"label": f"指标{i}", "value": str(10 + i), "unit": "%", "note": "说明文字"}
                    for i in range(5)
                ]},
                {"archetype": "timeline", "title": "时间线", "items": ["Q1 启动", "Q2 验证", "Q3 上线"]},
                {"archetype": "grid", "title": "网格", "items": ["卡片一", "卡片二", "卡片三"]},
                {"archetype": "steps", "title": "步骤", "steps": [
                    {"h": "一步", "t": "内容"}, {"h": "二步", "t": "内容"}, {"h": "三步", "t": "内容"}
                ], "takeaway": "底栏结论"},
            ],
        }
        bp = os.path.join(self.root, "edge_brief.json")
        out_pptx = os.path.join(self.root, "edge.pptx")
        with open(bp, "w", encoding="utf-8") as fh:
            json.dump(brief, fh, ensure_ascii=False)
        build_deck.build(bp, out_pptx)
        self.assertEqual(len(Presentation(out_pptx).slides), 4)

    # ------------------------------------------------------------ 5. SVG security & compound path
    def test_05_svg_xxe_use_and_compound_holes(self):
        import svg_lint
        import svg_to_dml

        dummy_theme = {"colors": {"accent": "D0281E", "text": "141414", "bg": "FFFFFF"}, "fonts": {"latin": "Arial", "cjk": "Noto Sans SC"}}
        xxe_svg = '<!DOCTYPE svg [<!ENTITY xxe SYSTEM "file:///etc/passwd">]><svg viewBox="0 0 960 540"><text>&xxe;</text></svg>'
        rep = svg_lint.lint_svg(xxe_svg)
        self.assertFalse(rep["ok"])
        self.assertTrue(any("DOCTYPE" in e or "ENTITY" in e for e in rep["errors"]))
        with self.assertRaises(ValueError):
            svg_to_dml.compile_svg_to_slide(
                Presentation().slides.add_slide(Presentation().slide_layouts[6]),
                xxe_svg, dummy_theme, slide_w_pt=960.0, slide_h_pt=540.0,
            )

        # <use href="#bad"> pointing to disallowed data-URI <image> hidden inside <defs>
        use_bad = (
            '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 960 540">'
            '<defs><g id="bad"><image href="data:image/png;base64,AAAA" width="10" height="10"/></g></defs>'
            '<use href="#bad" x="50" y="50"/></svg>'
        )
        rep_u = svg_lint.lint_svg(use_bad)
        self.assertFalse(rep_u["ok"])

        # <use> self-cycle does not infinite loop
        use_cycle = (
            '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 960 540">'
            '<defs><g id="c1"><use href="#c2"/></g><g id="c2"><use href="#c1"/></g></defs>'
            '<use href="#c1"/></svg>'
        )
        rep_c = svg_lint.lint_svg(use_cycle)
        self.assertFalse(rep_c["ok"])

        # line with stroke="none" is skipped
        prs = Presentation()
        prs.slide_width = Pt(960)
        prs.slide_height = Pt(540)
        sl = prs.slides.add_slide(prs.slide_layouts[6])
        svg_line_none = (
            '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 960 540">'
            '<line x1="20" y1="20" x2="200" y2="20" stroke="none"/></svg>'
        )
        svg_to_dml.compile_svg_to_slide(sl, svg_line_none, dummy_theme, slide_w_pt=960.0, slide_h_pt=540.0)
        self.assertEqual(len(sl.shapes), 0)

    # ------------------------------------------------------------ 6. patch_deck
    def test_06_patch_deck_double_replace_and_sldtgt(self):
        import patch_deck

        prs = Presentation()
        sl = prs.slides.add_slide(prs.slide_layouts[6])
        tb = sl.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1))
        tb.name = "t_title"
        tb.text_frame.text = "A"
        extra = sl.shapes.add_textbox(Inches(1), Inches(2.5), Inches(2), Inches(1))
        extra.name = "b_del"
        extra.text_frame.text = "delete me"
        del_id = str(extra._element.nvSpPr.cNvPr.get("id"))

        # Inject <p:timing> containing both <p:sldTgt/> and <p:spTgt spid=del_id/>
        timing_xml = f"""
        <p:timing xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
          <p:tnLst><p:par><p:cTn id="1" dur="indefinite" nodeType="tmRoot">
            <p:childTnLst>
              <p:seq><p:cTn id="2"><p:childTnLst>
                <p:par><p:cTn id="3"><p:childTnLst>
                  <p:set><p:cBhvr><p:cTn id="4"/><p:tgtEl><p:sldTgt/></p:tgtEl></p:cBhvr></p:set>
                </p:childTnLst></p:cTn></p:par>
                <p:par><p:cTn id="5"><p:childTnLst>
                  <p:set><p:cBhvr><p:cTn id="6"/><p:tgtEl><p:spTgt spid="{del_id}"/></p:tgtEl></p:cBhvr></p:set>
                </p:childTnLst></p:cTn></p:par>
              </p:childTnLst></p:cTn></p:seq>
            </p:childTnLst>
          </p:cTn></p:par></p:tnLst>
        </p:timing>
        """
        sl._element.append(etree.fromstring(timing_xml.encode("utf-8")))

        src = os.path.join(self.root, "src.pptx")
        dst = os.path.join(self.root, "patched.pptx")
        ops_p = os.path.join(self.root, "ops.json")
        prs.save(src)
        with open(ops_p, "w", encoding="utf-8") as fh:
            json.dump({
                "patches": [{
                    "page": 1,
                    "replace_text": [{"shape": "t_title", "match": "A", "text": "AB\nC"}],
                    "delete_shapes": ["b_del"],
                }]
            }, fh)

        patch_deck.patch_deck(src, dst, pages=[1], ops_path=ops_p)
        prs2 = Presentation(dst)
        sl2 = prs2.slides[0]
        # Must be "AB\nC", NOT "ABB\nC" (no double-replace)
        t_el = next(s for s in sl2.shapes if s.name == "t_title")
        self.assertEqual(t_el.text_frame.text.replace("\x0b", "\n"), "AB\nC")
        # <p:sldTgt/> preserved, deleted shape's <p:spTgt> removed
        self.assertIsNotNone(sl2._element.find(".//" + qn("p:sldTgt")))
        self.assertEqual(len(sl2._element.findall(".//" + qn("p:spTgt"))), 0)

    # ------------------------------------------------------------ 7. template_probe / base / hub
    def test_07_template_probe_tint_and_hub_id_guard(self):
        import template_hub
        import template_probe
        from template_providers import base as tp_base

        # ECMA-376 tint: tint=50000 on #000000 -> ~#808080 (50% toward white)
        el50 = etree.fromstring(
            '<a:srgbClr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" val="000000">'
            '<a:tint val="50000"/></a:srgbClr>'
        )
        el20 = etree.fromstring(
            '<a:srgbClr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" val="000000">'
            '<a:tint val="20000"/></a:srgbClr>'
        )
        el80 = etree.fromstring(
            '<a:srgbClr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" val="000000">'
            '<a:tint val="80000"/></a:srgbClr>'
        )
        c50 = template_probe._resolve_color(el50)
        self.assertAlmostEqual(int(c50[0:2], 16), 128, delta=2)
        c20 = template_probe._resolve_color(el20)
        c80 = template_probe._resolve_color(el80)
        self.assertGreater(int(c20[0:2], 16), int(c80[0:2], 16))

        # english_search_phrase ASCII-first
        phrase = tp_base.english_search_phrase("中国风 汇报")
        self.assertTrue(phrase and all(ord(ch) < 128 for ch in phrase))

        # template_hub sanitize_id rejects/strips : and Windows reserved names
        self.assertNotIn(":", template_hub.sanitize_id("a:b"))
        self.assertNotEqual(template_hub.sanitize_id("CON").upper(), "CON")
        self.assertNotIn("..", template_hub.sanitize_id("../x"))

    # ------------------------------------------------------------ 8. preview_studio security
    def test_08_preview_studio_xss_and_path_confinement(self):
        import preview_studio

        html_path = os.path.join(SKILL_DIR, "assets", "studio", "index.html")
        with open(html_path, "r", encoding="utf-8") as fh:
            html = fh.read()
        self.assertIn("X-Studio-Token", html)
        self.assertNotIn("item.innerHTML", html)

        # Path confinement check in StudioContext._validate_asset_paths_in_page
        work = os.path.join(self.root, "studio_proj")
        os.makedirs(work, exist_ok=True)
        bp = os.path.join(work, "brief.json")
        with open(bp, "w", encoding="utf-8") as fh:
            json.dump({"pages": [{"archetype": "cover", "title": "T"}]}, fh)
        ctx = preview_studio.StudioContext(bp, work)
        outside = os.path.abspath(os.path.join(self.root, "outside.png"))
        with self.assertRaises(ValueError):
            ctx._validate_asset_paths_in_page({"archetype": "split", "image": {"path": outside}})

        # Auth: missing / wrong X-Studio-Token POST -> 403 with readable JSON; valid token -> 200
        import http.client
        import threading

        server = preview_studio.create_server(ctx, host="127.0.0.1", port=0)
        port = server.server_address[1]
        th = threading.Thread(target=server.serve_forever, daemon=True)
        th.start()
        try:
            def _post(payload, token=None):
                conn = http.client.HTTPConnection("127.0.0.1", port, timeout=5)
                headers = {"Content-Type": "application/json"}
                if token is not None:
                    headers["X-Studio-Token"] = token
                conn.request("POST", "/api/annotations", body=json.dumps(payload), headers=headers)
                resp = conn.getresponse()
                body = resp.read().decode("utf-8")
                status = resp.status
                conn.close()
                return status, body

            st_no, body_no = _post({"action": "add", "page": 1, "text": "x"})
            self.assertEqual(st_no, 403)
            self.assertIn("X-Studio-Token", body_no)
            st_bad, _ = _post({"action": "add", "page": 1, "text": "x"}, token="wrong-token")
            self.assertEqual(st_bad, 403)
            # 非 ASCII Token 必须安全返回 403，不能触发 compare_digest TypeError 断连
            st_na, body_na = _post({"action": "add", "page": 1, "text": "x"}, token="\xe9")
            self.assertEqual(st_na, 403)
            self.assertIn("X-Studio-Token", body_na)
            st_ok, body_ok = _post({"action": "add", "page": 1, "text": "x"}, token=ctx.auth_token)
            self.assertEqual(st_ok, 200)
            self.assertTrue(json.loads(body_ok).get("ok"))
        finally:
            server.shutdown()
            server.server_close()
            th.join(timeout=3)

    # ------------------------------------------------------------ 9. motion / morph / QA / retrofit / guide
    def test_09_motion_morph_qa_retrofit_and_guide(self):
        import guide
        import inspect_deck
        import morph_apply
        import morph_audit
        import morph_first
        import motion_apply
        import motion_spec
        import photo_hunt
        import spec_fixups

        # 9a) morph_apply._pic_to_sp materializes fallback_box when a:xfrm absent
        pic_xml = (
            '<p:pic xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
            'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<p:nvPicPr><p:cNvPr id="5" name="Picture 1"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'
            '<p:blipFill><a:blip r:embed="rId2"/></p:blipFill>'
            '<p:spPr/></p:pic>'
        )
        sp_el = morph_apply._pic_to_sp(etree.fromstring(pic_xml.encode()), fallback_box=(100, 200, 3000, 2000))
        xfrm = sp_el.find(qn("p:spPr") + "/" + qn("a:xfrm"))
        self.assertIsNotNone(xfrm)
        self.assertEqual(xfrm.find(qn("a:ext")).get("cx"), "3000")

        # 9b) motion_apply._spid_names ignores group child shadowing & _rise_blocks ignores exit SinkDown
        slide_xml = (
            '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            '<p:cSld><p:spTree>'
            '<p:sp><p:nvSpPr><p:cNvPr id="10" name="t_title"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr></p:sp>'
            '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="11" name="g1"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:sp><p:nvSpPr><p:cNvPr id="12" name="t_title"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr></p:sp>'
            '</p:grpSp></p:spTree></p:cSld>'
            '<p:timing><p:par><p:cTn presetID="37" presetClass="exit"/></p:par>'
            '<p:par><p:cTn presetID="37" presetClass="entr"/></p:par></p:timing></p:sld>'
        )
        spid_map = motion_apply._spid_names(slide_xml)
        self.assertEqual({v: k for k, v in spid_map.items()}["t_title"], "10")
        self.assertEqual(len(motion_apply._rise_blocks(slide_xml)), 1)

        # 9b2) motion_apply._patch_rise_small handles canonical PowerPoint RiseUp with bare "#ppt_y" final keyframe
        rise_pptx = os.path.join(self.root, "rise_test.pptx")
        prs_r = Presentation()
        sl_r = prs_r.slides.add_slide(prs_r.slide_layouts[6])
        tb_r = sl_r.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1))
        tb_r.name = "t_title"
        rid = str(tb_r._element.nvSpPr.cNvPr.get("id"))
        rise_timing = f"""
        <p:timing xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
          <p:tnLst><p:par><p:cTn id="1" nodeType="tmRoot"><p:childTnLst>
            <p:par><p:cTn id="2" presetID="37" presetClass="entr"><p:childTnLst>
              <p:anim calcmode="lin" valueType="num">
                <p:cBhvr><p:cTn id="3"/><p:tgtEl><p:spTgt spid="{rid}"/></p:tgtEl>
                  <p:attrNameLst><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr>
                <p:tavLst>
                  <p:tav tm="0"><p:val><p:strVal val="#ppt_y+1"/></p:val></p:tav>
                  <p:tav tm="75000"><p:val><p:strVal val="#ppt_y-.03"/></p:val></p:tav>
                  <p:tav tm="75000"><p:val><p:strVal val="#ppt_y-.03"/></p:val></p:tav>
                  <p:tav tm="100000"><p:val><p:strVal val="#ppt_y"/></p:val></p:tav>
                </p:tavLst>
              </p:anim>
            </p:childTnLst></p:cTn></p:par>
          </p:childTnLst></p:cTn></p:par></p:tnLst>
        </p:timing>
        """
        sl_r._element.append(etree.fromstring(rise_timing.encode("utf-8")))
        prs_r.save(rise_pptx)
        rise_spec = {"riseTravelDefault": 0.035, "slides": [{"slide": 1, "effects": [{"shape": "t_title", "effect": "RiseSmall", "effectId": 34, "travel": 0.02}]}]}
        warns_r = []
        downgraded_r = motion_apply._patch_rise_small(
            rise_pptx, [{"slide": 1, "shape": "t_title", "travel": 0.02}], rise_spec, warns_r
        )
        self.assertEqual(downgraded_r, [])
        prs_r2 = Presentation(rise_pptx)
        vals_r = [sv.get("val") for sv in prs_r2.slides[0]._element.iter(qn("p:strVal"))]
        self.assertEqual(vals_r, ["#ppt_y+0.02", "#ppt_y-0.005", "#ppt_y-0.005", "#ppt_y"])

        # 9c) morph_first.prepare_backgrounds skips semi-transparent scrim & text shapes
        prs_bg = Presentation()
        prs_bg.slide_width = Inches(13.333)
        prs_bg.slide_height = Inches(7.5)
        s_bg = prs_bg.slides.add_slide(prs_bg.slide_layouts[6])
        scrim = s_bg.shapes.add_shape(1, 0, 0, prs_bg.slide_width, prs_bg.slide_height)
        scrim.fill.solid()
        scrim.fill.fore_color.rgb = RGBColor(0, 0, 0)
        srgb = scrim._element.spPr.find(".//" + qn("a:srgbClr"))
        etree.SubElement(srgb, qn("a:alpha")).set("val", "50000")
        p_in = os.path.join(self.root, "scrim_in.pptx")
        p_out = os.path.join(self.root, "scrim_out.pptx")
        prs_bg.save(p_in)
        changes = morph_first.prepare_backgrounds(p_in, p_out)
        self.assertEqual(changes, [])

        # 9d) morph_audit rejects duplicate direct p:transition alongside mc:AlternateContent
        prs_tr = Presentation()
        sl_tr = prs_tr.slides.add_slide(prs_tr.slide_layouts[6])
        ac_xml = (
            '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
            'xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main">'
            '<mc:Choice Requires="p159"><p:transition><p159:morph/></p:transition></mc:Choice>'
            '<mc:Fallback><p:transition><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>'
        )
        sl_tr._element.append(etree.fromstring(ac_xml.encode()))
        # Default omitted option -> byObject passes
        ok_tr, _ = morph_audit._transition_checks(sl_tr)
        self.assertTrue(ok_tr)
        # Adding duplicate direct p:transition fails
        sl_tr._element.append(etree.Element(qn("p:transition")))
        ok_dup, msg_dup = morph_audit._transition_checks(sl_tr)
        self.assertFalse(ok_dup)
        self.assertIn("duplicate", msg_dup)

        # 9e) morph_audit reuses comSnapshot from inspect.json (no COM needed)
        snap_deck = os.path.join(self.root, "snap.pptx")
        prs_sn = Presentation()
        s1 = prs_sn.slides.add_slide(prs_sn.slide_layouts[6])
        s2 = prs_sn.slides.add_slide(prs_sn.slide_layouts[6])
        s1.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1)).name = "!!t_title"
        s2.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1)).name = "!!t_title"
        s2._element.append(etree.fromstring(ac_xml.encode()))
        prs_sn.save(snap_deck)
        with open(snap_deck, "rb") as fh:
            sha = hashlib.sha256(fh.read()).hexdigest()
        insp_p = os.path.join(self.root, "insp_snap.json")
        with open(insp_p, "w", encoding="utf-8") as fh:
            json.dump({
                "checks": [{"name": "entrance_coverage", "status": "PASS", "ok": True, "detail": "clean"}],
                "comSnapshot": {
                    "deckSha256": sha,
                    "slides": [
                        {"slide": 1, "entryEffect": 0, "duration": 0.0, "shapes": ["!!t_title"], "effects": []},
                        {"slide": 2, "entryEffect": 3954, "duration": 0.6, "shapes": ["!!t_title"], "effects": []},
                    ],
                },
            }, fh)
        plan_sn = {
            "deck": snap_deck, "duration": 0.6, "slides": [2],
            "tracks": [{"name": "!!t_title", "members": {"1": "t_title", "2": "t_title"}}],
        }
        audit_checks = morph_audit.audit(
            plan_sn, deck=snap_deck, use_com=True, inspect_path=insp_p, inspect_source="explicit"
        )
        summary = morph_audit.summarize(audit_checks)
        self.assertTrue(summary["deliverable"], f"audit failed: {audit_checks}")
        self.assertTrue(any("(cached)" in c["detail"] for c in audit_checks))

        # 9f) photo_hunt rejects traversal in sid and tag
        res_sid, _, _ = photo_hunt.run_slot(
            {"id": "../evil", "rect": [0, 0, 4, 3]}, self.root, 3, photo_hunt.re.compile(".*"), 800, "", False
        )
        self.assertFalse(res_sid.complete)
        res_tag, _, _ = photo_hunt.run_slot(
            {"id": "p01", "rect": [0, 0, 4, 3]}, self.root, 3, photo_hunt.re.compile(".*"), 800, "../../evil", False
        )
        self.assertFalse(res_tag.complete)

        # 9g) spec_fixups exact header matching excludes t_title2 & syncs travel
        self.assertFalse(spec_fixups._is_header_name("t_title2", ("t_title", "k_kicker")))
        self.assertTrue(spec_fixups._is_header_name("!!t_title", ("t_title",)))
        self.assertTrue(spec_fixups._is_header_name("k_chapter2", ("k_chapter",)))
        m1 = {"shape": "t_title", "unit": "title", "effect": "Fade", "effectId": 10, "family": "fade", "delayMs": 0, "durationMs": 300}
        m2 = {"shape": "t_title2", "unit": "title", "effect": "RiseSmall", "effectId": 34, "family": "rise", "travel": 0.03, "delayMs": 100, "durationMs": 360}
        spec_fixups.sync_title_members([m1, m2])
        self.assertEqual(m2["effect"], "Fade")
        self.assertNotIn("travel", m2)

        # 9h) guide.next detects morph_only & stale animated deck
        proj = os.path.join(self.root, "gproj")
        os.makedirs(os.path.join(proj, "build", "morph_only"), exist_ok=True)
        with open(os.path.join(proj, "brief.json"), "w", encoding="utf-8") as fh:
            json.dump({"meta": {"title": "T"}, "pages": []}, fh)
        with open(os.path.join(proj, "build", "deck_shapes.json"), "w", encoding="utf-8") as fh:
            json.dump({"slides": []}, fh)
        prs_sn.save(os.path.join(proj, "deck.pptx"))
        prs_sn.save(os.path.join(proj, "deck_morph.pptx"))
        with open(os.path.join(proj, "build", "morph_only", "anim_spec.json"), "w", encoding="utf-8") as fh:
            json.dump({"animMode": "morph-only", "slides": []}, fh)
        # Ensure deck_morph is >= deck.pptx mtime
        os.utime(os.path.join(proj, "deck_morph.pptx"), None)
        buf = io.StringIO()
        old_stdout = sys.stdout
        try:
            sys.stdout = buf
            rc = guide.main(["next", "--out", proj])
        finally:
            sys.stdout = old_stdout
        self.assertEqual(rc, 0)
        self.assertIn("--morph-only", buf.getvalue())

    # ------------------------------------------------------------ 10. motion_spec unit_sync
    def test_10_motion_spec_unit_dense_rank_and_spread_cap(self):
        import motion_spec

        choreo = motion_spec.load_choreography()
        cfg = dict(choreo.get("global", {}))
        cfg["archetypes"] = choreo["archetypes"]
        cfg["intra_order"] = choreo["intra_order"]
        cfg["intra_overrides"] = choreo["intra_overrides"]
        cfg["families"] = choreo["families"]
        cfg["profiles"] = choreo["profiles"]
        profile = motion_spec.load_profile("restrained")
        roles = profile["roles"]
        skip = set(profile["skip"])
        unit_spread_max = int(cfg.get("unit_spread_max", 160))
        follow_window = int(cfg.get("follow_window_ms", 80))

        def plan_spread(shape_names, unit):
            slide = {
                "index": 1, "archetype": "closing",
                "shapes": [
                    {"name": nm, "role": nm.split("_")[0], "unit": unit,
                     "x": 1.0 + i * 0.1, "y": 1.0, "w": 2.0, "h": 0.5, "area": 0.02}
                    for i, nm in enumerate(shape_names)
                ],
            }
            _, _, effects, _ = motion_spec._plan_page(
                slide, "closing", roles, skip, {}, {}, cfg, 0.35,
                0, 0, 800)
            delays = [e["delayMs"] for e in effects if e["unit"] == unit]
            self.assertGreaterEqual(len(delays), 2)
            return max(delays) - min(delays)

        # 10a) closing 未配置 intra_overrides，稀疏 intra_order 中
        # container(0)/body(6)/emphasis(7) 稠密压缩为 0/1/2 步阶：2*30=60ms
        spread_closing = plan_spread(["r_card0", "b_s0", "n_num0"], "card0")
        self.assertLessEqual(spread_closing, unit_spread_max)
        self.assertEqual(spread_closing, 60)

        # 10b) 单单元 7+ 独立类：硬上限钳制到 unitSpreadMax
        nine_classes = ["r_card0", "c_fig0", "q_dot0", "l_link0", "k_rule0",
                        "b_t0", "n_num0", "s_sub0", "b_take0"]
        spread_many = plan_spread(nine_classes, "g1")
        self.assertGreater(len(nine_classes), 7)
        self.assertLessEqual(spread_many, unit_spread_max)
        self.assertEqual(spread_many, unit_spread_max)

        # 10c) 手势跟随单元：有效上限收紧到 min(unitSpreadMax, followWindowMs)
        slide_g2 = {
            "index": 1, "archetype": "closing",
            "shapes": [
                {"name": nm, "role": nm.split("_")[0], "unit": "g2",
                 "x": 1.0 + i * 0.1, "y": 1.0, "w": 2.0, "h": 0.5, "area": 0.02}
                for i, nm in enumerate(nine_classes)
            ],
        }
        _, _, effects_g2, _ = motion_spec._plan_page(
            slide_g2, "closing", roles, skip, {}, {}, cfg, 0.35,
            0, 0, 800, unit_intra={"g2": 30})
        delays_g2 = [e["delayMs"] for e in effects_g2 if e["unit"] == "g2"]
        self.assertGreaterEqual(len(delays_g2), 2)
        spread_follow = max(delays_g2) - min(delays_g2)
        self.assertLessEqual(spread_follow, min(unit_spread_max, follow_window))
        self.assertEqual(spread_follow, min(unit_spread_max, follow_window))


if __name__ == "__main__":
    unittest.main(verbosity=2)
