#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""方案 B 离线回归单测（零外网、零 PowerPoint COM，随时秒级自检）。

覆盖全部已修复 Bug 与核心边界：
1. 中文字体校验（拒收西文字体 Fira Sans、归一化中文别名宋体，chart_kit 零缺字告警）；
2. 同名形状不覆盖 + GroupShape 递归解析与回填；
3. 成对 (item_i_head, item_i_body) 双层槽位识别与分填；
4. OOXML 克隆保留根组 cNvPr id=1、彻底清除 p:timing/p:transition；
5. 多照片槽页移除未替换残留照 + 缺失图片生成 c_fig_ph 并触发 degraded=true；
6. --pages 局部预览时克隆页页码保持原简报页号；
7. 重复 index 保留已复核人工覆写，--force 才重置；
8. 0 页母版显示 0p（非 ?p）+ ZIP 内置 docProps/thumbnail.jpeg 零成本提取。
"""
from __future__ import annotations

import io
import json
import os
import sys
import tempfile
import unittest
import warnings
import zipfile

from PIL import Image
from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Pt

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

import build_deck  # noqa: E402
import chart_kit  # noqa: E402
import template_bind  # noqa: E402
import template_hub  # noqa: E402
import template_index  # noqa: E402
import template_probe  # noqa: E402
from template_providers import (  # noqa: E402
    NonEditableTemplateError,
    PROVIDER_REGISTRY,
)
from template_providers import allppt, googleslidesthemes, showeet, slidesmania, thepopp  # noqa: E402
from template_providers.base import (  # noqa: E402
    TemplateCandidate,
    english_search_phrase,
    expand_query_tokens,
    extract_pptx_thumbnail,
    prepare_pptx_bytes,
    quick_check_editable_pptx,
    safe_url,
)
from template_providers.local import LocalTemplateProvider  # noqa: E402


def _make_photo_file(path: str, color_seed: int = 0) -> str:
    """生成高颜色方差的模拟照片 JPEG，确保被判为 photo_slot 而非纯色装饰图。"""
    img = Image.new("RGB", (320, 240))
    px = img.load()
    for y in range(240):
        for x in range(320):
            px[x, y] = ((x * 3 + color_seed) % 256, (y * 2 + x) % 256, (x + y * 3 + 40) % 256)
    img.save(path, "JPEG", quality=90)
    return path


def _build_synthetic_template(pptx_path: str, photo1: str, photo2: str) -> None:
    prs = Presentation()
    prs.slide_width = Pt(960)
    prs.slide_height = Pt(540)
    blank = prs.slide_layouts[6]

    # Slide 1: 封面（含同名文本框 + 1 张照片）
    s1 = prs.slides.add_slide(blank)
    tb1 = s1.shapes.add_textbox(Pt(50), Pt(80), Pt(420), Pt(120))
    tb1.name = "DupBox"
    tb1.text_frame.text = "Template Cover Title"
    tb1.text_frame.paragraphs[0].runs[0].font.size = Pt(34)

    tb2 = s1.shapes.add_textbox(Pt(50), Pt(220), Pt(420), Pt(80))
    tb2.name = "DupBox"  # 故意重名！
    tb2.text_frame.text = "Template Cover Subtitle"
    tb2.text_frame.paragraphs[0].runs[0].font.size = Pt(16)
    s1.shapes.add_picture(photo1, Pt(520), Pt(60), Pt(380), Pt(400))

    # Slide 2: 成对 (head, body) 4 列步骤页 + 页码 + 故意插入的 p:timing
    s2 = prs.slides.add_slide(blank)
    t2 = s2.shapes.add_textbox(Pt(48), Pt(36), Pt(600), Pt(60))
    t2.name = "HeaderTitle"
    t2.text_frame.text = "Implementation plan"
    t2.text_frame.paragraphs[0].runs[0].font.size = Pt(30)

    for i in range(4):
        x = 48 + i * 220
        h_box = s2.shapes.add_textbox(Pt(x), Pt(200), Pt(190), Pt(36))
        h_box.name = "DupStep"  # 4 个全部重名！
        h_box.text_frame.text = f"Step {i + 1}"
        h_box.text_frame.paragraphs[0].runs[0].font.size = Pt(16)

        b_box = s2.shapes.add_textbox(Pt(x), Pt(244), Pt(190), Pt(140))
        b_box.name = "DupDesc"  # 4 个全部重名！
        b_box.text_frame.text = f"Give a clear description of stage {i + 1} with key details."
        b_box.text_frame.paragraphs[0].runs[0].font.size = Pt(12)

    pg = s2.shapes.add_textbox(Pt(860), Pt(500), Pt(70), Pt(24))
    pg.name = "PageNum"
    pg.text_frame.text = "2 / 10"
    pg.text_frame.paragraphs[0].runs[0].font.size = Pt(10)

    # 人工注入 p:timing 与 p:transition 验证克隆后被剥离
    s2._element.append(s2._element.makeelement(qn("p:transition")))
    s2._element.append(s2._element.makeelement(qn("p:timing")))

    # Slide 3: 含 GroupShape 的图文双照页（测试 GroupShape 递归与多照片清理）
    s3 = prs.slides.add_slide(blank)
    grp = s3.shapes.add_group_shape()
    gt = grp.shapes.add_textbox(Pt(48), Pt(40), Pt(400), Pt(60))
    gt.name = "GrpTitle"
    gt.text_frame.text = "Group Slide Heading"
    gt.text_frame.paragraphs[0].runs[0].font.size = Pt(28)
    gb = grp.shapes.add_textbox(Pt(48), Pt(120), Pt(400), Pt(260))
    gb.name = "GrpBody"
    gb.text_frame.text = "Group placeholder paragraph text to replace."
    gb.text_frame.paragraphs[0].runs[0].font.size = Pt(14)
    s3.shapes.add_picture(photo1, Pt(500), Pt(60), Pt(200), Pt(360))
    s3.shapes.add_picture(photo2, Pt(720), Pt(60), Pt(200), Pt(360))

    prs.save(pptx_path)


class PlanBOfflineTests(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory(prefix="planb-test-")
        self.root = self._tmp.name
        self.home = os.path.join(self.root, "tpl_home")
        self.photo1 = _make_photo_file(os.path.join(self.root, "p1.jpg"), 10)
        self.photo2 = _make_photo_file(os.path.join(self.root, "p2.jpg"), 90)
        self.tdir = os.path.join(self.home, "library", "syn_tpl")
        os.makedirs(self.tdir, exist_ok=True)
        self.tpl_pptx = os.path.join(self.tdir, "template.pptx")
        _build_synthetic_template(self.tpl_pptx, self.photo1, self.photo2)

    def tearDown(self):
        self._tmp.cleanup()

    def test_1_cjk_font_validation_and_chart_rendering(self):
        # 英文西文字体 Fira Sans 与中文别名 "宋体" 必须被安全解析成 matplotlib 可用中文字体
        cjk1 = template_probe._pick_installed_cjk("Fira Sans")
        cjk2 = template_probe._pick_installed_cjk("宋体")
        self.assertNotEqual(cjk1, "Fira Sans")
        self.assertTrue(template_probe._is_cjk_family(cjk1))
        self.assertTrue(template_probe._matplotlib_has_font(cjk1))
        self.assertTrue(template_probe._matplotlib_has_font(cjk2))

        theme = template_probe.derive(self.tpl_pptx)
        out_png = os.path.join(self.root, "chart.png")
        spec = {
            "type": "bar",
            "categories": ["华东", "华南", "华北"],
            "series": [{"name": "净利率", "values": [12.5, 14.2, 11.8]}],
            "unit": "%",
        }
        with warnings.catch_warnings(record=True) as caught:
            warnings.simplefilter("always")
            chart_kit.render(spec, theme, out_png, 400, 240)
        missing_glyph = [w for w in caught if "missing from font" in str(w.message)]
        self.assertEqual(missing_glyph, [], f"图表渲染仍出现中文缺字告警：{missing_glyph}")
        self.assertTrue(os.path.isfile(out_png))

    def test_2_index_shape_path_pairs_and_review_preservation(self):
        idx = template_index.index_template_dir(self.tdir, template_id="syn_tpl", skip_render=True)
        self.assertEqual(len(idx["slides"]), 3)

        # Slide 2: 应识别出 4 对 (item_i_head, item_i_body) 且各自拥有唯一 shapePath
        s2 = idx["slides"][1]
        self.assertTrue(s2["hasPairedItems"])
        roles2 = [slot["role"] for slot in s2["textSlots"]]
        for i in range(4):
            self.assertIn(f"item_{i}_head", roles2)
            self.assertIn(f"item_{i}_body", roles2)
        paths2 = [tuple(slot["shapePath"]) for slot in s2["textSlots"]]
        self.assertEqual(len(paths2), len(set(paths2)))

        # Slide 3: GroupShape 内子文本应被递归索引（shapePath 长度 >= 2）
        s3 = idx["slides"][2]
        self.assertTrue(any(len(slot["shapePath"]) >= 2 for slot in s3["textSlots"]))

        # 人工复核保存后，再次非 --force 索引必须保留覆写；--force 才清空
        idx_path = os.path.join(self.tdir, "template_index.json")
        template_index.patch_index_review(idx_path, slide_overrides=["3=split"], mark_reviewed=True)
        idx_re = template_index.index_template_dir(self.tdir, template_id="syn_tpl", skip_render=True, force=False)
        self.assertTrue(idx_re["reviewed"])
        self.assertEqual(idx_re["slides"][2]["kind"], "split")

        idx_forced = template_index.index_template_dir(self.tdir, template_id="syn_tpl", skip_render=True, force=True)
        self.assertFalse(idx_forced["reviewed"])

    def test_3_hybrid_bind_duplicate_names_pairs_groups_images_and_pages(self):
        template_index.index_template_dir(self.tdir, template_id="syn_tpl", skip_render=True)
        brief = {
            "meta": {"title": "测试演示"},
            "pages": [
                {
                    "archetype": "cover",
                    "source": "template",
                    "templateSlide": 1,
                    "title": "封面中文主标题",
                    "subtitle": "封面副标题验证同名框不覆盖",
                    "image": {"path": self.photo2},
                },
                {
                    "archetype": "steps",
                    "source": "template",
                    "templateSlide": 2,
                    "title": "四步落地计划",
                    "steps": [
                        {"h": "第一步", "t": "梳理核心业务指标"},
                        {"h": "第二步", "t": "搭建数据采集管道"},
                        {"h": "第三步", "t": "上线实时预警看板"},
                        {"h": "第四步", "t": "季度复盘持续迭代"},
                    ],
                },
                {
                    "archetype": "split",
                    "source": "template",
                    "templateSlide": 3,
                    "title": "成组文本与多图清理",
                    "body": "原模板有两张照片，这里只传一张，第二张应被清除。",
                    "image": {"path": self.photo1},
                },
            ],
        }
        brief_path = os.path.join(self.root, "brief.json")
        out_pptx = os.path.join(self.root, "out", "deck.pptx")
        with open(brief_path, "w", encoding="utf-8") as fh:
            json.dump(brief, fh, ensure_ascii=False, indent=2)

        build_deck.build(brief_path, out_pptx, template_id="syn_tpl", template_home=self.home)
        prs = Presentation(out_pptx)
        self.assertEqual(len(prs.slides), 3)

        # 检查 Slide 1：两个同名 DupBox 都应独立填入，不残留英文
        s1_texts = " ".join(sh.text_frame.text for sh in prs.slides[0].shapes if sh.has_text_frame)
        self.assertIn("封面中文主标题", s1_texts)
        self.assertIn("封面副标题验证同名框不覆盖", s1_texts)
        self.assertNotIn("Template Cover", s1_texts)

        # 检查 Slide 2：4 对 head/body 全部分填，p:timing/p:transition 已清除，根组 cNvPr id=1
        s2_el = prs.slides[1]._element
        self.assertIsNone(s2_el.find(qn("p:timing")))
        self.assertIsNone(s2_el.find(qn("p:transition")))
        root_cnv = prs.slides[1].shapes._spTree.find(qn("p:nvGrpSpPr") + "/" + qn("p:cNvPr"))
        self.assertEqual(root_cnv.get("id"), "1")
        s2_texts = " ".join(sh.text_frame.text for sh in prs.slides[1].shapes if sh.has_text_frame)
        for k in ("第一步", "第二步", "第三步", "第四步", "梳理核心业务指标", "季度复盘持续迭代", "2 / 3"):
            self.assertIn(k, s2_texts)
        self.assertNotIn("Give a clear", s2_texts)

        # 检查 Slide 3：GroupShape 内文本被替换且只剩 1 张图片（第 2 张未替换照已清除）
        s3_all_texts = " ".join(
            sh.text_frame.text
            for _, sh, _ in template_index.iter_shapes_recursive(prs.slides[2].shapes)
            if sh.has_text_frame
        )
        self.assertIn("成组文本与多图清理", s3_all_texts)
        self.assertNotIn("Group placeholder", s3_all_texts)
        s3_pics = [sh for _, sh, _ in template_index.iter_shapes_recursive(prs.slides[2].shapes) if template_index._shape_has_blip(sh)[0]]
        self.assertEqual(len(s3_pics), 1)

        # 检查 --pages 2 局部预览时页码仍为 "2 / 3" 而非 "1 / 3"
        out_p2 = os.path.join(self.root, "out_p2", "deck.pptx")
        build_deck.build(brief_path, out_p2, template_id="syn_tpl", template_home=self.home, pages_filter=["2"])
        p2_prs = Presentation(out_p2)
        p2_texts = " ".join(sh.text_frame.text for sh in p2_prs.slides[0].shapes if sh.has_text_frame)
        self.assertIn("2 / 3", p2_texts)

    def test_4_missing_image_draws_placeholder_and_degrades(self):
        template_index.index_template_dir(self.tdir, template_id="syn_tpl", skip_render=True)
        brief = {
            "pages": [{
                "archetype": "cover",
                "source": "template",
                "templateSlide": 1,
                "title": "缺图测试",
                "image": {"path": os.path.join(self.root, "does_not_exist.jpg")},
            }]
        }
        brief_path = os.path.join(self.root, "brief_miss.json")
        out_pptx = os.path.join(self.root, "out_miss", "deck.pptx")
        with open(brief_path, "w", encoding="utf-8") as fh:
            json.dump(brief, fh, ensure_ascii=False)
        build_deck.build(brief_path, out_pptx, template_id="syn_tpl", template_home=self.home)
        inv_path = os.path.join(self.root, "out_miss", "build", "deck_shapes.json")
        with open(inv_path, "r", encoding="utf-8") as fh:
            inv = json.load(fh)
        self.assertTrue(inv["degraded"])
        self.assertTrue(len(inv["warnings"]) >= 1)
        prs = Presentation(out_pptx)
        shape_names = {sh.name for sh in prs.slides[0].shapes}
        self.assertIn("c_fig_ph", shape_names)
        self.assertIn("c_fig_ph_t", shape_names)
        all_texts = " ".join(sh.text_frame.text for sh in prs.slides[0].shapes if sh.has_text_frame)
        self.assertIn("图片缺失", all_texts)

    def test_5_zero_slide_count_and_zip_thumbnail_extraction(self):
        # 往合成 pptx 的全新 ZIP 副本写入 docProps/thumbnail.jpeg（避免重复条目告警）并测试零成本读取
        thumb_src = _make_photo_file(os.path.join(self.root, "thumb.jpg"), 33)
        with open(thumb_src, "rb") as fh:
            thumb_bytes = fh.read()
        thumb_pptx = os.path.join(self.root, "with_thumb.pptx")
        with zipfile.ZipFile(self.tpl_pptx, "r") as zin, zipfile.ZipFile(thumb_pptx, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                if info.filename == "docProps/thumbnail.jpeg":
                    continue
                zout.writestr(info, zin.read(info.filename))
            zout.writestr("docProps/thumbnail.jpeg", thumb_bytes)
        got = extract_pptx_thumbnail(thumb_pptx)
        self.assertEqual(got, thumb_bytes)

        # 验证 slide_count=0 的候选不会报错且能渲染出联系表
        cand = TemplateCandidate(
            template_id="local_zero",
            provider="local",
            slug="zero",
            title="Zero Slide Master",
            slide_count=0,
            local_path=thumb_pptx,
        )
        contact_path, _ = template_hub.build_contact_sheet([cand], os.path.join(self.root, "search_out"), "test")
        self.assertTrue(os.path.isfile(contact_path))
        self.assertIn("technology", expand_query_tokens("科技 汇报"))

    def test_6_zip_unpack_potx_normalize_and_url_encoding(self):
        # 把合成 pptx 改成 .potx Content_Types，再和 4-3 假文件、__MACOSX 一起打进外层 .zip
        with open(self.tpl_pptx, "rb") as fh:
            orig_bytes = fh.read()
        potx_buf = io.BytesIO()
        pptx_ct = b"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
        potx_ct = b"application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
        with zipfile.ZipFile(io.BytesIO(orig_bytes), "r") as zin, zipfile.ZipFile(potx_buf, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                data = zin.read(info.filename)
                if info.filename == "[Content_Types].xml":
                    data = data.replace(pptx_ct, potx_ct)
                zout.writestr(info, data)
        potx_bytes = potx_buf.getvalue()

        outer_buf = io.BytesIO()
        with zipfile.ZipFile(outer_buf, "w", zipfile.ZIP_DEFLATED) as zout:
            zout.writestr("__MACOSX/._Deck-16-9.pptx", b"not-a-zip")
            zout.writestr("Deck-4-3.pptx", orig_bytes)
            zout.writestr("Deck-16-9.potx", potx_bytes)

        out_bytes, extracted = prepare_pptx_bytes(outer_buf.getvalue())
        self.assertEqual(extracted, "Deck-16-9.potx")
        prs = Presentation(io.BytesIO(out_bytes))
        self.assertEqual(len(prs.slides), 3)

        encoded = safe_url("https://example.com/2025/Happy Thanks Giving PowerPoint Templates.pptx")
        self.assertEqual(encoded, "https://example.com/2025/Happy%20Thanks%20Giving%20PowerPoint%20Templates.pptx")

    def test_7_anti_raster_hard_gate_across_all_stages(self):
        # 构造一个 3 页整页位图（0 文本框）的死图 PPTX
        raster_pptx = os.path.join(self.root, "flattened_raster.pptx")
        prs = Presentation()
        prs.slide_width = Pt(960)
        prs.slide_height = Pt(540)
        blank = prs.slide_layouts[6]
        for _ in range(3):
            sl = prs.slides.add_slide(blank)
            sl.shapes.add_picture(self.photo1, Pt(0), Pt(0), Pt(960), Pt(540))
        prs.save(raster_pptx)

        # 1) 快速校验应直接判不可编辑
        rep = quick_check_editable_pptx(raster_pptx)
        self.assertFalse(rep["isEditable"])
        self.assertEqual(rep["textSlides"], 0)
        self.assertEqual(rep["flattenedSlides"], 3)

        # 2) template_hub import 硬拦截且不在 library 留残余目录
        rc = template_hub.main([
            "--template-home", self.home,
            "import", "--file", raster_pptx, "--name", "bad_raster", "--skip-render",
        ])
        self.assertEqual(rc, 1)
        self.assertFalse(os.path.exists(os.path.join(self.home, "library", "bad_raster")))

        # 3) local Provider 扫描 --local-dir 时自动跳过死图模板
        mount_dir = os.path.join(self.root, "mount_local")
        os.makedirs(mount_dir, exist_ok=True)
        with open(raster_pptx, "rb") as rf, open(os.path.join(mount_dir, "raster_only.pptx"), "wb") as wf:
            wf.write(rf.read())
        with open(self.tpl_pptx, "rb") as rf, open(os.path.join(mount_dir, "editable_good.pptx"), "wb") as wf:
            wf.write(rf.read())
        local_hits = LocalTemplateProvider().search(
            "", limit=10, cache_dir=os.path.join(self.root, "cache"),
            template_home=os.path.join(self.root, "empty_home"), local_dir=mount_dir,
        )
        hit_ids = [c.template_id for c in local_hits]
        self.assertIn("local_editable_good", hit_ids)
        self.assertNotIn("local_raster_only", hit_ids)

        # 4) 即便手动塞进 library，template_index 与 template_bind 均应抛 NonEditableTemplateError
        bad_dir = os.path.join(self.home, "library", "manual_bad")
        os.makedirs(bad_dir, exist_ok=True)
        with open(raster_pptx, "rb") as rf, open(os.path.join(bad_dir, "template.pptx"), "wb") as wf:
            wf.write(rf.read())
        with self.assertRaises(NonEditableTemplateError):
            template_index.index_template_dir(bad_dir, template_id="manual_bad", skip_render=True)
        brief_path = os.path.join(self.root, "brief_bad.json")
        with open(brief_path, "w", encoding="utf-8") as fh:
            json.dump({"pages": [{"archetype": "cover", "title": "测试"}]}, fh)
        with self.assertRaises(NonEditableTemplateError):
            template_bind.build_hybrid(
                brief_path, os.path.join(self.root, "out_bad", "deck.pptx"),
                template_id="manual_bad", template_home=self.home,
            )

    def test_8_expanded_zh_en_and_new_provider_parsers(self):
        # 注册表：7 在线源 + local，彻底不含 ai_ppt_template
        expected = {
            "slidescarnival", "presentationgo", "thepopp", "googleslidesthemes",
            "slidesmania", "allppt", "showeet", "local",
        }
        self.assertEqual(set(PROVIDER_REGISTRY.keys()), expected)
        self.assertNotIn("ai_ppt_template", PROVIDER_REGISTRY)

        # 扩充中文词表验证 + 未知中文词不再硬回退 business
        phrase_nat = english_search_phrase("自然 科普 动物")
        self.assertIn("nature", phrase_nat)
        self.assertIn("science", phrase_nat)
        self.assertIn("animal", phrase_nat)
        self.assertNotIn("business", phrase_nat)
        self.assertEqual(english_search_phrase("冷门未知词组"), "")

        # 新源链接解析器离线单测
        sm_url = slidesmania._extract_pptx_url(
            '<a href="https://docs.google.com/presentation/d/AbC_123-xyz/template/preview">Preview</a>'
        )
        self.assertEqual(sm_url, "https://docs.google.com/presentation/d/AbC_123-xyz/export/pptx")

        ap_url = allppt._pick_direct_download(
            '<a href="https://www.free-powerpoint-templates-design.com/wp-content/uploads/2025/My Deck.pptx">DL</a>'
        )
        self.assertEqual(
            ap_url,
            "https://www.free-powerpoint-templates-design.com/wp-content/uploads/2025/My%20Deck.pptx",
        )

        sh_url = showeet._pick_showeet_ppt_link([
            "https://www.showeet.com/download/foo-google-slides/?tmstv=1",
            "https://www.showeet.com/download/foo-4x3/?tmstv=2",
            "https://www.showeet.com/download/foo-16x9/?tmstv=3",
        ])
        self.assertEqual(sh_url, "https://www.showeet.com/download/foo-16x9/?tmstv=3")

        # ThePopp 列表与详情解析器单测
        popp_items = thepopp._parse_listing_html(
            '<article class="post-4273 templates template_category-simple template_tag-based-on-white">'
            '<a href="https://thepopp.com/templates/polaris/">'
            '<img src="https://thepopp.com/wp-content/uploads/2016/11/Polaris.jpg" />'
            '<h2>Polaris</h2></a></article>'
        )
        self.assertEqual(len(popp_items), 1)
        self.assertEqual(popp_items[0]["slug"], "polaris")
        self.assertEqual(popp_items[0]["categories"], ["simple"])
        popp_dl, popp_sc, _ = thepopp._extract_download_url(
            '<div>100+ unique and full animated slides</div><a href="https://thepopp.com/download/4270/">Download</a>'
        )
        self.assertEqual(popp_dl, "https://thepopp.com/download/4270/")
        self.assertEqual(popp_sc, 100)

        # GoogleSlidesThemes sitemap 与下载页解析器单测
        gst_entries = googleslidesthemes._parse_sitemap_xml(
            "<urlset><url><loc>https://www.googleslidesthemes.com/tropical-jungle-download-template</loc></url></urlset>"
        )
        self.assertEqual(len(gst_entries), 1)
        self.assertEqual(gst_entries[0]["slug"], "tropical-jungle")
        gst_dl = googleslidesthemes._extract_download_pptx_url(
            '<a href="/user/pages/02.ppt/nature-tropical-jungle/jungle theme.pptx">PPTX</a>'
        )
        self.assertEqual(
            gst_dl,
            "https://www.googleslidesthemes.com/user/pages/02.ppt/nature-tropical-jungle/jungle%20theme.pptx",
        )

    def test_9_visual_palette_sampling_overrides_stale_xml_theme(self):
        import theme_lint
        from PIL import ImageDraw

        # 构造模拟渲染缩略图：浅嫩绿底 #F8FFE0 + 森林绿主块 #516D5D + 橄榄绿次块 #828F51
        thumb_png = os.path.join(self.root, "sim_slide.png")
        im = Image.new("RGB", (320, 180), (0xF8, 0xFF, 0xE0))
        dr = ImageDraw.Draw(im)
        dr.rectangle((20, 30, 120, 150), fill=(0x51, 0x6D, 0x5D))
        dr.rectangle((140, 60, 220, 140), fill=(0x82, 0x8F, 0x51))
        im.save(thumb_png, "PNG")

        # self.tpl_pptx 的 XML 主题是默认白底 #FFFFFF，传入渲染图后应自动对齐真实像素底色与绿色系主色
        theme = template_probe.derive(self.tpl_pptx, thumbs=[thumb_png])
        self.assertEqual(theme.get("palette_source"), "visual+xml")
        self.assertEqual(theme["colors"]["bg"], "F8FFE0")
        acc = theme["colors"]["accent"]
        r, g, b = int(acc[0:2], 16), int(acc[2:4], 16), int(acc[4:6], 16)
        self.assertGreater(g, r, f"应采出绿色系主色而非 #{acc}")
        self.assertGreater(g, b, f"应采出绿色系主色而非 #{acc}")
        self.assertNotEqual(theme["colors"]["block"], "1C2434")

        theme_path = os.path.join(self.root, "sampled_theme.json")
        with open(theme_path, "w", encoding="utf-8") as fh:
            json.dump(theme, fh, ensure_ascii=False, indent=2)
        ok, msgs = theme_lint.lint_theme(theme_path)
        self.assertTrue(ok, f"视觉采样主题未通过 WCAG 校验：{msgs}")

    def test_10_slidesgo_dense_vector_cover_aux_meta_and_1440pt_canvas(self):
        from pptx.enum.shapes import MSO_SHAPE

        # 1) 构造 1440x810pt（类似 ThePopp 大画布）+ Slidesgo 风格高密度矢量封面与附属页
        sg_src = os.path.join(self.root, "Botanical Trees Infographics by Slidesgo.pptx")
        prs = Presentation()
        prs.slide_width = Pt(1440)
        prs.slide_height = Pt(810)
        blank = prs.slide_layouts[6]

        # Slide 1: 封面带 33 个小装饰矢量块 + 大标题（不能被误判成 icon library）
        s1 = prs.slides.add_slide(blank)
        for i in range(33):
            s1.shapes.add_shape(MSO_SHAPE.OVAL, Pt(20 + (i % 11) * 28), Pt(560 + (i // 11) * 28), Pt(18), Pt(18))
        tb_t = s1.shapes.add_textbox(Pt(80), Pt(140), Pt(820), Pt(120))
        tb_t.text_frame.text = "Parts & Types of Trees"
        tb_t.text_frame.paragraphs[0].runs[0].font.size = Pt(48)
        tb_sub = s1.shapes.add_textbox(Pt(80), Pt(280), Pt(700), Pt(80))
        tb_sub.text_frame.text = "Education Infographics"
        tb_sub.text_frame.paragraphs[0].runs[0].font.size = Pt(24)

        # Slide 2: Slidesgo 典型附属页（Storyset / Instructions for premium users）
        s2 = prs.slides.add_slide(blank)
        tb_a = s2.shapes.add_textbox(Pt(80), Pt(80), Pt(700), Pt(80))
        tb_a.text_frame.text = "Instructions for premium users - Storyset & Flaticon"
        tb_a.text_frame.paragraphs[0].runs[0].font.size = Pt(32)

        # Slide 3: 纯图标库页（无大标题，25 个小矢量）应继续判为 auxiliary
        s3 = prs.slides.add_slide(blank)
        for i in range(25):
            s3.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(40 + (i % 5) * 40), Pt(120 + (i // 5) * 40), Pt(24), Pt(24))
        tb_ic = s3.shapes.add_textbox(Pt(80), Pt(30), Pt(400), Pt(50))
        tb_ic.text_frame.text = "Icons"
        tb_ic.text_frame.paragraphs[0].runs[0].font.size = Pt(24)

        prs.save(sg_src)

        # 2) 通过 template_hub import 导入，应自动识别 Slidesgo 许可与署名，且 p01 不被误判 AUX
        rc = template_hub.main([
            "--template-home", self.home,
            "import", "--file", sg_src, "--name", "sg_botanical", "--skip-render",
        ])
        self.assertEqual(rc, 0)
        meta_path = os.path.join(self.home, "library", "sg_botanical", "meta.json")
        with open(meta_path, "r", encoding="utf-8") as fh:
            meta = json.load(fh)
        self.assertEqual(meta["license"], "Free (Slidesgo)")
        self.assertEqual(meta["attribution"], "Template design by Slidesgo")
        self.assertIn("Slidesgo", meta["tags"])

        idx_path = os.path.join(self.home, "library", "sg_botanical", "template_index.json")
        with open(idx_path, "r", encoding="utf-8") as fh:
            idx = json.load(fh)
        self.assertFalse(idx["slides"][0]["isAuxiliary"], "高密度矢量封面 p01 不应误判为 icon library")
        self.assertEqual(idx["slides"][0]["kind"], "cover")
        self.assertTrue(idx["slides"][1]["isAuxiliary"], "Slidesgo Storyset/Instructions 页应判为 auxiliary")
        self.assertTrue(idx["slides"][2]["isAuxiliary"], "纯图标库页应判为 auxiliary")

        # 3) 1440x810pt 大画布混合建页（1 模板封面 + 1 引擎图表页）应正常按 1.5x 缩放渲染
        brief_path = os.path.join(self.root, "brief_1440.json")
        out_pptx = os.path.join(self.root, "out_1440", "deck.pptx")
        with open(brief_path, "w", encoding="utf-8") as fh:
            json.dump({
                "meta": {"title": "大画布测试"},
                "charts": {
                    "c1": {"type": "bar", "categories": ["一月", "二月"], "series": [{"name": "值", "values": [10, 20]}]}
                },
                "pages": [
                    {"archetype": "cover", "source": "template", "templateSlide": 1, "title": "矢量封面测试", "subtitle": "1440pt 大画布"},
                    {"archetype": "split", "source": "engine", "title": "大画布图表缩放", "chart": "c1", "body": "图表字体随画布比例缩放。"},
                ],
            }, fh, ensure_ascii=False)
        build_deck.build(brief_path, out_pptx, template_id="sg_botanical", template_home=self.home)
        out_prs = Presentation(out_pptx)
        self.assertEqual(len(out_prs.slides), 2)
        self.assertAlmostEqual(out_prs.slide_width / 12700.0, 1440.0, delta=1.0)

    def test_11_quality_ranking_diversity_cap_and_20tile_contact_sheet(self):
        # 1) 验证高质量相关候选必然排在无关兜底候选之前，且受单源上限（limit=20 时最多 5 套）约束
        off_topic_allppt = TemplateCandidate(
            template_id="ap_thanksgiving",
            provider="allppt",
            slug="happy-thanksgiving",
            title="Happy Thanks Giving PowerPoint Template",
            description="Holiday template",
            slide_count=48,
            cover_url="https://example.com/a.jpg",
            license="Free (ALLPPT)",
        )
        relevant_sc = TemplateCandidate(
            template_id="sc_nature_forest",
            provider="slidescarnival",
            slug="nature-forest",
            title="Nature Forest Science Lesson",
            category="Nature",
            tags=["nature", "science"],
            slide_count=24,
            cover_url="https://example.com/b.jpg",
            license="CC BY 4.0",
        )
        relevant_popp = TemplateCandidate(
            template_id="thepopp_green",
            provider="thepopp",
            slug="arcturus",
            title="Arcturus Green Minimal",
            tags=["green", "colorful"],
            cover_url="https://example.com/c.jpg",
            license="Free (ThePopp)",
        )
        # 构造 8 个来自同一源的候选，验证单源上限防刷屏（limit=16 -> 最多 4 套；limit=20 -> 最多 5 套）
        gst_many = [
            TemplateCandidate(
                template_id=f"gst_nat_{i}",
                provider="googleslidesthemes",
                slug=f"nature-deck-{i}",
                title=f"Nature Wildlife Deck {i}",
                category="Nature",
                tags=["nature", "wildlife"],
                slide_count=25,
                cover_url=f"https://example.com/g{i}.jpg",
                license="Free (GoogleSlidesThemes)",
            )
            for i in range(8)
        ]
        other_many = [
            TemplateCandidate(
                template_id=f"pg_nat_{i}",
                provider="presentationgo",
                slug=f"nature-pg-{i}",
                title=f"Nature Leaves {i}",
                tags=["nature"],
                cover_url=f"https://example.com/p{i}.jpg",
                license="Free (PresentationGO)",
            )
            for i in range(6)
        ]
        sm_many = [
            TemplateCandidate(
                template_id=f"sm_nat_{i}",
                provider="slidesmania",
                slug=f"science-sm-{i}",
                title=f"Science Discovery {i}",
                tags=["science"],
                cover_url=f"https://example.com/s{i}.jpg",
                license="Free (SlidesMania)",
            )
            for i in range(6)
        ]

        sh_many = [
            TemplateCandidate(
                template_id=f"sh_nat_{i}",
                provider="showeet",
                slug=f"nature-sh-{i}",
                title=f"Nature Infographic {i}",
                tags=["nature"],
                cover_url=f"https://example.com/sh{i}.jpg",
                license="CC BY-NC-SA 4.0",
            )
            for i in range(4)
        ]

        merged, bds = template_hub.merge_and_rank_candidates(
            [[off_topic_allppt], [relevant_sc], [relevant_popp], gst_many, other_many, sm_many, sh_many],
            "自然 科普 动物",
            limit=20,
            sort_mode="quality",
        )
        self.assertEqual(len(merged), 20)
        ids = [c.template_id for c in merged]
        # 相关高质量模板必须排在前列，无关感恩节模板沉底或被淘汰
        self.assertIn("sc_nature_forest", ids[:6])
        self.assertGreater(bds["sc_nature_forest"]["total"], bds["ap_thanksgiving"]["total"] + 20.0)
        self.assertEqual(bds["ap_thanksgiving"]["relevance"], 0.0)
        # 单源上限：20 格中 googleslidesthemes 最多占 5 套
        gst_cnt = sum(1 for c in merged if c.provider == "googleslidesthemes")
        self.assertLessEqual(gst_cnt, 5)
        # 按总分降序排列
        scores = [c.score for c in merged]
        self.assertEqual(scores, sorted(scores, reverse=True))

        # 2) 验证 20 格 4×5 联系表渲染尺寸与可读性（使用本地占位封面，离线零网络）
        offline_20 = [
            TemplateCandidate(
                template_id=f"cand_{i:02d}",
                provider="thepopp" if i % 2 == 0 else "googleslidesthemes",
                slug=f"slug-{i}",
                title=f"Sample Deck #{i}",
                tags=["Nature", "Minimal"],
                slide_count=25,
                license="Free (GoogleSlidesThemes)",
                score=95.0 - i,
            )
            for i in range(1, 21)
        ]
        contact_path, covers = template_hub.build_contact_sheet(
            offline_20,
            os.path.join(self.root, "contact_20"),
            "自然 科普 动物",
            sort_mode="quality",
        )
        self.assertTrue(os.path.isfile(contact_path))
        self.assertEqual(len(covers), 20)
        with Image.open(contact_path) as im:
            # 4 列 × 5 行（tile_w=420, tile_h=236）：宽 1782px，高 1726px
            self.assertEqual(im.width, 1782)
            self.assertEqual(im.height, 1726)

    def test_12_audit_bugfixes_picture_placeholder_footer_and_local_provider(self):
        from pptx.enum.shapes import PP_PLACEHOLDER

        # 1) 验证 LocalTemplateProvider 扫描全局库时，即使原 meta.json 记录了在线 provider，
        #    返回候选的 provider 也必须是 "local"，避免 fetch 误走外网重下
        lib_entry = os.path.join(self.home, "library", "pg_cached_demo")
        os.makedirs(lib_entry, exist_ok=True)
        with open(self.tpl_pptx, "rb") as rf, open(os.path.join(lib_entry, "template.pptx"), "wb") as wf:
            wf.write(rf.read())
        with open(os.path.join(lib_entry, "meta.json"), "w", encoding="utf-8") as fh:
            json.dump({"templateId": "pg_cached_demo", "provider": "presentationgo", "title": "Cached Nature Deck"}, fh)
        hits = LocalTemplateProvider().search(
            "nature", limit=5, cache_dir=os.path.join(self.root, "c"), template_home=self.home
        )
        cached_hit = next((h for h in hits if h.template_id == "pg_cached_demo"), None)
        self.assertIsNotNone(cached_hit)
        self.assertEqual(cached_hit.provider, "local")
        self.assertIn("presentationgo", cached_hit.tags)

        # 2) 构造含空 PICTURE 占位符（layout 8: Picture with Caption）和 FOOTER 占位符的母版，
        #    验证 template_index 正确识别 photo_slot 与 footer，且无图移除空框、有图原位填充、页脚水印自动清除
        ph_dir = os.path.join(self.home, "library", "ph_tpl")
        os.makedirs(ph_dir, exist_ok=True)
        ph_pptx = os.path.join(ph_dir, "template.pptx")
        prs = Presentation()
        prs.slide_width = Pt(960)
        prs.slide_height = Pt(540)
        pic_layout = next(
            (ly for ly in prs.slide_layouts if any(int(p.placeholder_format.type) == int(PP_PLACEHOLDER.PICTURE) for p in ly.placeholders)),
            None,
        )
        self.assertIsNotNone(pic_layout, "默认 python-pptx 母版应包含 Picture Placeholder 版式")
        s1 = prs.slides.add_slide(pic_layout)
        for ph in s1.placeholders:
            pt = int(ph.placeholder_format.type)
            if pt == int(PP_PLACEHOLDER.TITLE):
                ph.text = "Placeholder Title"
            elif pt == int(PP_PLACEHOLDER.BODY):
                ph.text = "Placeholder body text."
        # 额外在底层 XML 注入一个标准 FOOTER 占位符（type="ftr"）模拟 ThePopp 品牌页脚
        ft_tb = s1.shapes.add_textbox(Pt(40), Pt(505), Pt(360), Pt(24))
        ft_tb.text_frame.text = "Template Author Brand Footer"
        nvpr = ft_tb._element.find(qn("p:nvSpPr") + "/" + qn("p:nvPr"))
        ph_el = nvpr.makeelement(qn("p:ph"))
        ph_el.set("type", "ftr")
        nvpr.append(ph_el)
        # 合法模板至少包含 2 页；补充第 2 页使模板符合多页准入规则
        s2_ph = prs.slides.add_slide(prs.slide_layouts[6])
        tb_s2 = s2_ph.shapes.add_textbox(Pt(60), Pt(80), Pt(600), Pt(80))
        tb_s2.text_frame.text = "Second Slide Title"
        prs.save(ph_pptx)

        idx = template_index.index_template_dir(ph_dir, template_id="ph_tpl", skip_render=True)
        sl_meta = idx["slides"][0]
        self.assertTrue(sl_meta["hasPhotoSlot"], "空 Picture Placeholder 必须识别为 photo_slot")
        self.assertEqual(sl_meta["photoSlotCount"], 1)
        roles = [s["role"] for s in sl_meta["textSlots"]]
        self.assertIn("footer", roles)

        # 2a) 有图绑定：空 Picture Placeholder 应被替换成真实图片，品牌页脚应被清除
        brief_img = os.path.join(self.root, "brief_ph_img.json")
        out_img = os.path.join(self.root, "out_ph_img", "deck.pptx")
        with open(brief_img, "w", encoding="utf-8") as fh:
            json.dump({"pages": [{
                "archetype": "split", "source": "template", "templateSlide": 1,
                "title": "有图回填测试", "body": "正文内容", "image": {"path": self.photo1},
            }]}, fh, ensure_ascii=False)
        build_deck.build(brief_img, out_img, template_id="ph_tpl", template_home=self.home)
        prs_img = Presentation(out_img)
        pics = [sh for sh in prs_img.slides[0].shapes if sh.shape_type == 13]
        self.assertEqual(len(pics), 1, "空 Picture Placeholder 有图时应原位插入图片")
        all_txt = " ".join(sh.text_frame.text for sh in prs_img.slides[0].shapes if sh.has_text_frame)
        self.assertNotIn("Template Author Brand Footer", all_txt)

        # 2b) 无图显式绑定同页：空 Picture Placeholder 应被移除，不留空白灰框
        brief_noimg = os.path.join(self.root, "brief_ph_noimg.json")
        out_noimg = os.path.join(self.root, "out_ph_noimg", "deck.pptx")
        with open(brief_noimg, "w", encoding="utf-8") as fh:
            json.dump({"pages": [{
                "archetype": "split", "source": "template", "templateSlide": 1,
                "title": "无图清理测试", "body": "正文内容",
            }]}, fh, ensure_ascii=False)
        build_deck.build(brief_noimg, out_noimg, template_id="ph_tpl", template_home=self.home)
        prs_noimg = Presentation(out_noimg)
        rem_pic_ph = [
            sh for sh in prs_noimg.slides[0].shapes
            if template_index._placeholder_type_id(sh) == int(PP_PLACEHOLDER.PICTURE)
        ]
        self.assertEqual(len(rem_pic_ph), 0, "无图时必须移除空 Picture Placeholder")

    def test_13_audit_v2_component_conflict_bom_zh_tokens_vertical_and_archetypes(self):
        import motion_spec
        import units

        # 1) 同页 chain_start 与 continuous 在同 unit 共存时自动去冲突，不再引发 component_chain_start_sync 失败
        raw_inv = {
            "formatVersion": 2,
            "geometryUnit": "pt",
            "widthPt": 960.0,
            "heightPt": 540.0,
            "slides": [
                {"index": 1, "archetype": "cover", "shapes": [
                    {"name": "r_card2", "role": "r", "unit": "card1", "x": 180, "y": 140, "w": 600, "h": 260},
                ]},
                {"index": 2, "archetype": "section", "shapes": [
                    {"name": "r_card2", "role": "r", "unit": "card1", "x": 180, "y": 140, "w": 600, "h": 260},
                    {"name": "t_title", "role": "t", "unit": "card1", "x": 360, "y": 210, "w": 360, "h": 60},
                    {"name": "n_num", "role": "n", "unit": "card1", "x": 220, "y": 190, "w": 110, "h": 140},
                    {"name": "b_dec3", "role": "b", "unit": "card1", "x": 200, "y": 160, "w": 560, "h": 220},
                ]},
                {"index": 3, "archetype": "bullets", "shapes": [
                    {"name": "t_title", "role": "t", "unit": "title", "x": 60, "y": 40, "w": 400, "h": 48},
                ]},
            ],
        }
        norm_inv = units.normalize_inventory(raw_inv)
        plan = {
            "slides": [2, 3],
            "tracks": [
                {"name": "!!t_title", "members": {"2": "t_title", "3": "t_title"}},
                {"name": "!!hero", "members": {"1": "r_card2", "2": "r_card2"}},
            ],
        }
        groups = motion_spec._component_groups(norm_inv, plan)
        p2_cs = next(g for g in groups if g["page"] == 2 and g["track"] == "!!t_title")
        p2_cont = next(g for g in groups if g["page"] == 2 and g["track"] == "!!hero")
        self.assertEqual(p2_cs["state"], "chain_start")
        self.assertEqual(p2_cont["state"], "continuous")
        self.assertEqual([m["shape"] for m in p2_cs["members"]], [], "chain_start 不应抢占 continuous 已接管成员或锚点")
        self.assertNotIn("t_title", [m["shape"] for m in p2_cont["members"]], "continuous 不应抢占 chain_start 锚点")

        # 2) Windows UTF-8 BOM JSON 加载兼容
        bom_path = os.path.join(self.root, "bom_brief.json")
        with open(bom_path, "w", encoding="utf-8-sig") as fh:
            json.dump({"pages": [{"archetype": "bullets", "title": "BOM测试", "items": [{"head": "要点一", "body": "正文内容"}]}]}, fh, ensure_ascii=False)
        loaded = build_deck.load_json(bom_path)
        self.assertEqual(loaded["pages"][0]["title"], "BOM测试")

        # 3) 中文复合查询词自动拆出中文子词，确保中文原生模板排序领先
        toks_annual = expand_query_tokens("年终工作总结")
        for sub in ("年终", "工作", "总结"):
            self.assertIn(sub, toks_annual)
        toks_thesis = expand_query_tokens("毕业论文答辩")
        for sub in ("毕业", "论文", "答辩"):
            self.assertIn(sub, toks_thesis)
        self.assertIn("国风", expand_query_tokens("中国风 水墨"))

        # 4) archetypes 引擎页兼容 {head, body}、kpis 字段与 closing.subtitle，避免回退时出现空白项
        eng_brief = os.path.join(self.root, "eng_compat.json")
        eng_out = os.path.join(self.root, "eng_compat", "deck.pptx")
        with open(eng_brief, "w", encoding="utf-8-sig") as fh:
            json.dump({
                "pages": [
                    {"archetype": "bullets", "source": "engine", "title": "三层原则",
                     "items": [{"head": "留白呼吸", "body": "保留负空间"}, {"head": "墨韵层次", "body": "低饱和灰墨"}]},
                    {"archetype": "kpis", "source": "engine", "title": "核心数据",
                     "kpis": [{"value": "3,280亿", "label": "市场规模"}, {"value": "64.2%", "label": "偏好占比"}]},
                    {"archetype": "closing", "source": "engine", "title": "感谢聆听", "subtitle": "研究组 · 2026"},
                ]
            }, fh, ensure_ascii=False)
        build_deck.build(eng_brief, eng_out, template_id="syn_tpl", template_home=self.home)
        prs_eng = Presentation(eng_out)
        p1_txt = " ".join(sh.text_frame.text for sh in prs_eng.slides[0].shapes if sh.has_text_frame)
        p2_txt = " ".join(sh.text_frame.text for sh in prs_eng.slides[1].shapes if sh.has_text_frame)
        p3_txt = " ".join(sh.text_frame.text for sh in prs_eng.slides[2].shapes if sh.has_text_frame)
        self.assertIn("留白呼吸", p1_txt)
        self.assertIn("保留负空间", p1_txt)
        self.assertIn("3,280亿", p2_txt)
        self.assertIn("研究组 · 2026", p3_txt)

        # 5) 竖排文本框（eaVert）容量估算与回填不再误判溢出
        prs_v = Presentation()
        prs_v.slide_width = Pt(960)
        prs_v.slide_height = Pt(540)
        sv = prs_v.slides.add_slide(prs_v.slide_layouts[6])
        vtb = sv.shapes.add_textbox(Pt(100), Pt(80), Pt(44), Pt(240))
        vtb.text_frame.text = "竖排原字"
        vtb.text_frame.paragraphs[0].runs[0].font.size = Pt(14)
        body_pr = vtb._element.find(".//" + qn("a:bodyPr"))
        body_pr.set("vert", "eaVert")
        self.assertTrue(template_index._is_vertical_text(vtb))
        self.assertGreaterEqual(template_index._estimate_capacity(44.0, 240.0, 14.0, vertical=True), 12)
        theme_stub = {"fonts": {"cjk": "Microsoft YaHei", "head_cjk": "Microsoft YaHei"}}
        ov = template_bind._fill_text_shape(vtb, "宋代点茶雅集与当代东方极简空间", theme_stub, is_title=False)
        self.assertFalse(ov, "竖排长框回填 15 字不应误判溢出")

    def test_14_v3_feedback_upgrades(self):
        """覆盖实战反哺的 8 项升级：原生 <p:bg>、components 同步、模板底纹继承、
        脚注亮度反色、f_nav nav_label、notes 备注、side_image 卡、东亚禁则与 --pure-anim 过渡。
        """
        import deckkit
        import morph_apply
        import morph_first

        # 1) 原生 <p:bg>（无前景 a_bg / a_scrim）、notes、nav_label、side_image、东亚禁则、脚注反色
        dark_photo = os.path.join(self.root, "dark_bg.jpg")
        Image.new("RGB", (640, 360), (11, 46, 78)).save(dark_photo, "JPEG", quality=92)
        brief_path = os.path.join(self.root, "v3_brief.json")
        out_pptx = os.path.join(self.root, "v3_out", "deck.pptx")
        with open(brief_path, "w", encoding="utf-8") as fh:
            json.dump({
                "theme": "academic-green",
                "pages": [
                    {
                        "archetype": "cover",
                        "title": "研发支出会计处理分析，验证中文禁则。",
                        "subtitle": "原生背景零闪烁测试",
                        "bg_image": {"path": dark_photo, "baked": True},
                        "footnote": "数据来源：巨潮资讯网 2016–2025 年报",
                        "notes": "封面演讲备注：先介绍研究样本选择逻辑。",
                    },
                    {
                        "archetype": "agenda",
                        "title": "汇报结构",
                        "side_image": {"path": self.photo1},
                        "items": [{"title": "第一章", "sub": "现状"}, {"title": "第二章", "sub": "影响"}],
                        "notes": "目录页备注",
                    },
                    {"archetype": "section", "number": "01", "title": "十年研发投入与资本化率全景变化", "nav_label": "01 现状全景"},
                    {"archetype": "section", "number": "02", "title": "资本化对资产负债与利润表后果", "nav_label": "02 经济后果"},
                    {"archetype": "section", "number": "03", "title": "加计扣除与递延所得税财税协同", "nav_label": "03 财税协同"},
                    {"archetype": "section", "number": "04", "title": "稳健披露与战略权衡建议", "nav_label": "04 战略权衡"},
                    {
                        "archetype": "bullets",
                        "title": "第四章结论要点",
                        "takeaway": "稳健的资本化起点保护了盈利质量。",
                        "side_image": {"path": self.photo2},
                        "items": [
                            {"h": "阶段门槛清晰", "t": "以三期临床为资本化时点，显著低于行业激进水平。"},
                            {"h": "财税协同显著", "t": "加计扣除不确认递延所得税资产，符合 CAS 18 豁免条款。"},
                        ],
                    },
                ],
            }, fh, ensure_ascii=False)
        build_deck.build(brief_path, out_pptx)
        prs = Presentation(out_pptx)

        # 1a) 封面：背景写入原生 <p:bg><a:blipFill>，无前景 a_bg / a_scrim
        s1 = prs.slides[0]
        s1_names = [sh.name for sh in s1.shapes]
        self.assertNotIn("a_bg", s1_names)
        self.assertNotIn("a_scrim", s1_names)
        s1_bg = s1._element.find(qn("p:cSld") + "/" + qn("p:bg"))
        self.assertIsNotNone(s1_bg)
        self.assertIsNotNone(s1_bg.find(".//" + qn("a:blipFill")))
        # 深底自动反色脚注（亮度应明显高于深蓝底）
        fn_sh = next(sh for sh in s1.shapes if sh.name == "f_note")
        fn_hex = str(fn_sh.text_frame.paragraphs[0].runs[0].font.color.rgb)
        self.assertGreaterEqual(deckkit.hex_luma(fn_hex), 165, f"深底脚注应自动反色提亮，实际 #{fn_hex}")
        # 演讲者备注已写入
        self.assertIn("封面演讲备注", s1.notes_slide.notes_text_frame.text)
        # 东亚避头尾禁则 + zh-CN 语言标记
        title_sh = next(sh for sh in s1.shapes if sh.name == "t_title")
        ppr = title_sh.text_frame.paragraphs[0]._p.find(qn("a:pPr"))
        self.assertEqual(ppr.get("eaLnBrk"), "1")
        self.assertEqual(ppr.get("hangingPunct"), "1")
        rpr = title_sh.text_frame.paragraphs[0].runs[0]._r.find(qn("a:rPr"))
        self.assertEqual(rpr.get("lang"), "zh-CN")

        # 1b) agenda 与 bullets 的 side_image 替换了 a_wm
        s2_names = [sh.name for sh in prs.slides[1].shapes]
        self.assertIn("c_fig", s2_names)
        self.assertNotIn("a_wm", s2_names)
        s7_names = [sh.name for sh in prs.slides[6].shapes]
        self.assertIn("c_fig", s7_names)
        self.assertNotIn("a_wm", s7_names)

        # 1c) 4 章顶栏导航使用 nav_label 且完整展示 4 章不截断
        nav_sh = next(sh for sh in prs.slides[6].shapes if sh.name == "f_nav")
        nav_text = nav_sh.text_frame.text
        for lbl in ("01 现状全景", "02 经济后果", "03 财税协同", "04 战略权衡"):
            self.assertIn(lbl, nav_text)
        # 第 7 页位于第 4 章之后，第 4 章 run 应加粗高亮
        last_run = nav_sh.text_frame.paragraphs[0].runs[-1]
        self.assertEqual(last_run.text, "04 战略权衡")
        self.assertTrue(last_run.font.bold)

        # 2) 方案 B 引擎页自动继承原模板内容页的 <p:bg> 图片底纹
        tpl_with_bg = os.path.join(self.home, "library", "bg_tpl", "template.pptx")
        os.makedirs(os.path.dirname(tpl_with_bg), exist_ok=True)
        _build_synthetic_template(tpl_with_bg, self.photo1, self.photo2)
        prs_bg_tpl = Presentation(tpl_with_bg)
        deckkit.set_slide_bg_image(prs_bg_tpl.slides[1], dark_photo)
        prs_bg_tpl.save(tpl_with_bg)

        hyb_brief = os.path.join(self.root, "hyb_bg_brief.json")
        hyb_out = os.path.join(self.root, "hyb_bg_out", "deck.pptx")
        with open(hyb_brief, "w", encoding="utf-8") as fh:
            json.dump({
                "pages": [
                    {
                        "archetype": "kpis",
                        "source": "engine",
                        "title": "引擎页继承模板底纹",
                        "items": [{"label": "研发费用率", "value": "24.6", "unit": "%"}],
                        "footnote": "引擎页底部脚注",
                        "notes": "混合页备注验证",
                    }
                ]
            }, fh, ensure_ascii=False)
        build_deck.build(hyb_brief, hyb_out, template_id="bg_tpl", template_home=self.home)
        prs_hyb = Presentation(hyb_out)
        hyb_bg = prs_hyb.slides[0]._element.find(qn("p:cSld") + "/" + qn("p:bg"))
        self.assertIsNotNone(hyb_bg.find(".//" + qn("a:blipFill")), "引擎页应继承模板内容页的 <p:bg> 底纹")
        self.assertIn("混合页备注验证", prs_hyb.slides[0].notes_slide.notes_text_frame.text)

        # 3) morph_apply._sync_spec 同步 components 与 componentShifts 中的 exclude/track 改名
        sync_spec_path = os.path.join(self.root, "sync_spec.json")
        with open(sync_spec_path, "w", encoding="utf-8") as fh:
            json.dump({
                "slides": [
                    {
                        "slide": 2,
                        "effects": [{"shape": "c_fig", "effectId": 10, "durationMs": 400, "delayMs": 100}],
                        "allowedStatic": [{"shape": "r_card1", "role": "r", "reason": "component"}],
                    }
                ],
                "components": [
                    {
                        "page": 2,
                        "track": "r_card1",
                        "anchor": "r_card1",
                        "state": "continuous",
                        "members": [{"shape": "c_fig"}],
                        "kept": [{"shape": "c_fig", "reason": "no_counterpart"}],
                        "ambiguous": [],
                    }
                ],
                "componentShifts": [{"page": 2, "shape": "c_fig", "shapes": ["c_fig", "r_card1"]}],
            }, fh, ensure_ascii=False)
        sync_plan = {
            "slides": [2],
            "tracks": [],
            "exclude": {"r_card1": [2], "c_fig": [2]},
            "add_entrances": [],
        }
        synced = morph_apply._sync_spec(sync_plan, sync_spec_path)
        comp0 = synced["components"][0]
        self.assertEqual(comp0["anchor"], "!r_card1")
        self.assertEqual(comp0["track"], "!r_card1")
        self.assertEqual(comp0["members"][0]["shape"], "!c_fig")
        self.assertEqual(comp0["kept"][0]["shape"], "!c_fig")
        self.assertEqual(synced["componentShifts"][0]["shape"], "!c_fig")
        self.assertEqual(synced["componentShifts"][0]["shapes"], ["!c_fig", "!r_card1"])

        # 4) morph_first.apply_simple_transitions 写入规范 <mc:AlternateContent> + <p:fade/> 且不破坏 CT_Slide 顺序
        fade_deck = os.path.join(self.root, "fade_test.pptx")
        prs.save(fade_deck)
        cnt = morph_first.apply_simple_transitions(fade_deck, kind="fade", duration_ms=450)
        self.assertEqual(cnt, len(prs.slides) - 1)
        prs_f = Presentation(fade_deck)
        self.assertIsNone(prs_f.slides[0]._element.find(".//" + qn("p:transition")))
        mc_ac = "{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent"
        mc_choice = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Choice"
        mc_fb = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"
        ac2 = prs_f.slides[1]._element.find(mc_ac)
        self.assertIsNotNone(ac2)
        choice2 = ac2.find(mc_choice)
        fb2 = ac2.find(mc_fb)
        self.assertIsNotNone(choice2)
        self.assertEqual(choice2.get("Requires"), "p14")
        tr2 = choice2.find(qn("p:transition"))
        self.assertIsNotNone(tr2)
        self.assertIsNotNone(tr2.find(qn("p:fade")))
        self.assertIsNotNone(fb2)
        self.assertIsNotNone(fb2.find(qn("p:transition") + "/" + qn("p:fade")))

        # 5) morph_first._clean_stale_work_inventory 自动清理陈旧中间清单
        stale_work = os.path.join(self.root, "stale_work")
        stale_inv = os.path.join(stale_work, "build", "deck_shapes.json")
        os.makedirs(os.path.dirname(stale_inv), exist_ok=True)
        with open(stale_inv, "w", encoding="utf-8") as fh:
            fh.write("{}")
        morph_first._clean_stale_work_inventory(stale_work)
        self.assertFalse(os.path.exists(stale_inv))

    def test_15_p0_native_charts_tables_icons_and_morph_guard(self):
        """P0 回归：原生可编辑图表、band 自动回退 PNG、原生表格、矢量图标与 Morph GraphicFrame 排除。"""
        import icon_kit
        import morph_plan
        import motion_spec
        import native_chart_kit

        # 1) 图表路由判定：默认 native，含 band 自动回退 png，显式 png/native 生效，doughnut 强制 native
        self.assertEqual(native_chart_kit.should_use_native({"type": "line"})[0], True)
        self.assertEqual(
            native_chart_kit.should_use_native({"type": "line", "band": {"lo": 1, "hi": 2}})[0],
            False,
        )
        self.assertEqual(
            native_chart_kit.should_use_native({"type": "bar", "render": "png"})[0],
            False,
        )
        self.assertEqual(
            native_chart_kit.should_use_native({"type": "bar"}, {"chart_render": "png"})[0],
            False,
        )
        self.assertEqual(native_chart_kit.should_use_native({"type": "doughnut"})[0], True)

        # 2) Excel 数字格式串：百分比 unit 加引号，绝不放大 100 倍
        self.assertEqual(native_chart_kit._excel_num_format("{:.1f}", "%", [18.6]), '0.0"%"')
        self.assertEqual(native_chart_kit._excel_num_format("{:,.0f}", "亿", [1200]), '#,##0"亿"')

        # 3) 矢量图标中英文别名解析
        self.assertEqual(icon_kit.resolve_icon_name("火箭"), "rocket")
        self.assertEqual(icon_kit.resolve_icon_name("shield-check"), "shield-check")
        self.assertIsNone(icon_kit.resolve_icon_name("nonexistent_xyz_icon_999"))

        # 4) 端到端构建含原生图表 + band PNG 回退 + 原生 table + compare(native_table) + icon 卡片
        brief = {
            "theme": "swiss-modern",
            "charts": {
                "c_nat": {
                    "type": "grouped",
                    "categories": ["Q1", "Q2", "Q3"],
                    "series": [
                        {"name": "实际", "values": [10.5, 14.2, 18.8]},
                        {"name": "目标", "values": [12.0, 15.0, 20.0]},
                    ],
                    "unit": "%",
                    "value_format": "{:.1f}",
                    "labels": True,
                },
                "c_donut": {
                    "type": "doughnut",
                    "categories": ["A", "B", "C"],
                    "series": [{"name": "占比", "values": [50, 30, 20]}],
                    "unit": "%",
                    "labels": True,
                },
                "c_band": {
                    "type": "line",
                    "categories": ["2023", "2024", "2025"],
                    "series": [{"name": "毛利", "values": [52, 56, 61]}],
                    "band": {"lo": 54, "hi": 58, "label": "区间"},
                },
            },
            "pages": [
                {"archetype": "cover", "title": "P0 回归验证", "subtitle": "原生图表与表格"},
                {
                    "archetype": "split",
                    "title": "原生柱状图",
                    "chart": "c_nat",
                    "blocks": [{"h": "要点", "t": "支持右键编辑数据"}],
                },
                {
                    "archetype": "grid",
                    "title": "环形图与回退图与图标",
                    "items": [
                        {"chart": "c_donut", "h": "原生环形图", "t": "原生数据"},
                        {"chart": "c_band", "h": "区间回退 PNG", "t": "matplotlib"},
                        {"icon": "rocket", "h": "矢量图标", "t": "custGeom"},
                    ],
                },
                {
                    "archetype": "table",
                    "title": "原生数据表",
                    "headers": ["指标", "2025", "2026E"],
                    "rows": [["营收(亿)", "71.0", "92.7"], ["毛利率", "58.0%", "64.5%"]],
                    "highlight_col": 2,
                    "takeaway": "全表原生可编辑",
                },
                {
                    "archetype": "compare",
                    "title": "对比页原生表格模式",
                    "native_table": True,
                    "heads": ["旧版", "新版"],
                    "rows": [{"label": "图表", "a": "PNG", "b": "原生图表"}],
                },
                {
                    "archetype": "process",
                    "title": "图标步骤页",
                    "steps": [
                        {"icon": "搜索", "h": "检索", "t": "多源检索"},
                        {"icon": "安全", "h": "校验", "t": "严格验收"},
                    ],
                },
            ],
        }
        brief_path = os.path.join(self.root, "p0_brief.json")
        out_pptx = os.path.join(self.root, "p0_out", "deck.pptx")
        with open(brief_path, "w", encoding="utf-8") as fh:
            json.dump(brief, fh, ensure_ascii=False, indent=2)

        build_deck.build(brief_path, out_pptx)
        prs = Presentation(out_pptx)
        with open(os.path.join(self.root, "p0_out", "build", "deck_shapes.json"), encoding="utf-8") as fh:
            inv = json.load(fh)
        self.assertFalse(inv["degraded"], f"P0 构建不应降级：{inv['warnings']}")

        # p2: 原生图表（shape_type == 3 / CHART）且含嵌入式 <c:chart>
        s2_charts = [sh for sh in prs.slides[1].shapes if sh.has_chart]
        self.assertEqual(len(s2_charts), 1)
        self.assertEqual(s2_charts[0].name, "c_fig")
        self.assertEqual(len(s2_charts[0].chart.series), 2)

        # p3: 第1个是原生环形图，第2个因 band 回退 PNG 图片，第3个是 custGeom 矢量图标 q_icon2
        s3_by_name = {sh.name: sh for sh in prs.slides[2].shapes}
        self.assertTrue(s3_by_name["c_fig0"].has_chart)
        self.assertEqual(s3_by_name["c_fig1"].shape_type, 13)  # PICTURE
        self.assertIn("q_icon2", s3_by_name)
        self.assertIsNotNone(s3_by_name["q_icon2"]._element.find(".//" + qn("a:custGeom")))

        # p4 & p5: 原生 Table（has_table=True）
        s4_tbls = [sh for sh in prs.slides[3].shapes if sh.has_table]
        self.assertEqual(len(s4_tbls), 1)
        self.assertEqual(s4_tbls[0].name, "c_table")
        self.assertEqual(s4_tbls[0].table.cell(1, 2).text, "92.7")
        self.assertTrue(any(sh.has_table for sh in prs.slides[4].shapes))

        # p6: process 步骤图标 q_icon0/q_icon1
        s6_names = {sh.name for sh in prs.slides[5].shapes}
        self.assertIn("q_icon0", s6_names)
        self.assertIn("q_icon1", s6_names)

        # 5) morph_plan.hero_candidates 绝不把原生图表/表格选为 !!hero
        old_area = morph_plan.SLIDE_AREA
        morph_plan.SLIDE_AREA = (prs.slide_width / 914400.0, prs.slide_height / 914400.0)
        try:
            for pno in (2, 4, 5):
                cand, _tier = morph_plan.hero_candidates(prs, pno)
                if cand is not None:
                    self.assertNotIn(cand[2], ("c_fig", "c_table"))
        finally:
            morph_plan.SLIDE_AREA = old_area

        # 6) motion_spec 生成合法 spec：原生图表/表格仅分配 fade，绝不分配 RiseSmall
        spec_out = os.path.join(self.root, "p0_out", "build", "anim_spec.json")
        rc = motion_spec.main([
            "--inventory", os.path.join(self.root, "p0_out", "build", "deck_shapes.json"),
            "--out", spec_out,
            "--profile", "restrained",
        ])
        self.assertEqual(rc, 0)
        with open(spec_out, encoding="utf-8") as fh:
            spec_data = json.load(fh)
        for sl in spec_data["slides"]:
            for eff in sl["effects"]:
                if eff["shape"] in ("c_fig", "c_fig0", "c_table"):
                    self.assertNotEqual(eff["effect"], "RiseSmall")
                    self.assertEqual(eff["family"], "fade")

    def test_16_p1_svg_lint_dml_flattening_and_threeway_routing(self):
        """P1 回归：svg_lint 拦截非法标签/位图伪装、svg_to_dml 扁平化 <g> 与三路混合路由。"""
        import svg_lint
        import svg_to_dml

        theme, _ = build_deck.resolve_theme("swiss-modern", self.root)

        # 1) svg_lint 拦截禁用标签 foreignObject、外链图片、整页位图伪装、重复 data-role
        bad_fo = '<svg viewBox="0 0 960 540"><foreignObject width="100" height="50"/></svg>'
        r_fo = svg_lint.lint_svg(bad_fo, theme=theme)
        self.assertFalse(r_fo["ok"])
        self.assertTrue(any("foreignObject" in e for e in r_fo["errors"]))

        bad_raster = '<svg viewBox="0 0 960 540"><image href="a.png" x="0" y="0" width="960" height="540"/></svg>'
        r_ras = svg_lint.lint_svg(bad_raster, theme=theme)
        self.assertFalse(r_ras["ok"])
        self.assertTrue(any("整页位图" in e for e in r_ras["errors"]))

        bad_dup = (
            '<svg viewBox="0 0 960 540">'
            '<rect x="20" y="20" width="100" height="50" fill="{{panel}}" data-role="r_card0"/>'
            '<rect x="140" y="20" width="100" height="50" fill="{{panel}}" data-role="r_card0"/>'
            '</svg>'
        )
        r_dup = svg_lint.lint_svg(bad_dup, theme=theme)
        self.assertFalse(r_dup["ok"])
        self.assertTrue(any("重复" in e for e in r_dup["errors"]))

        # 2) 内置样板 sample_arch.svg 0 错误通过 svg_lint
        sample_svg_path = os.path.join(os.path.dirname(_HERE), "assets", "sample_arch.svg")
        with open(sample_svg_path, "r", encoding="utf-8") as fh:
            sample_svg = fh.read()
        r_ok = svg_lint.lint_svg(sample_svg, theme=theme)
        self.assertTrue(r_ok["ok"], f"sample_arch.svg 应零错误通过：{r_ok['errors']}")

        # 3) 三路混合路由（模板页 + 引擎 table/chart 页 + SVG 页）+ 扁平化 <g> 零 p:grpSp
        photo1 = _make_photo_file(os.path.join(self.root, "p16_1.jpg"), 15)
        photo2 = _make_photo_file(os.path.join(self.root, "p16_2.jpg"), 75)
        tpl_home = os.path.join(self.root, "tpl_home_p16")
        tdir = os.path.join(tpl_home, "library", "tri_tpl")
        os.makedirs(tdir, exist_ok=True)
        _build_synthetic_template(os.path.join(tdir, "template.pptx"), photo1, photo2)
        template_index.index_template_dir(tdir, template_id="tri_tpl", skip_render=True)

        brief = {
            "meta": {"title": "三路混合路由测试"},
            "pages": [
                {"archetype": "cover", "title": "模板封面", "subtitle": "通道 A", "image": {"path": photo1}},
                {
                    "archetype": "table",
                    "title": "引擎表格",
                    "headers": ["项", "值"],
                    "rows": [["延迟", "12ms"], ["吞吐", "4800"]],
                },
                {
                    "archetype": "svg",
                    "source": "svg",
                    "kicker": "ARCH",
                    "title": "三路架构图",
                    "chrome": "full",
                    "svg_file": sample_svg_path,
                },
            ],
        }
        brief_path = os.path.join(self.root, "tri_brief.json")
        out_pptx = os.path.join(self.root, "tri_out", "deck.pptx")
        with open(brief_path, "w", encoding="utf-8") as fh:
            json.dump(brief, fh, ensure_ascii=False, indent=2)

        build_deck.build(brief_path, out_pptx, template_id="tri_tpl", template_home=tpl_home)
        prs = Presentation(out_pptx)
        with open(os.path.join(self.root, "tri_out", "build", "deck_shapes.json"), encoding="utf-8") as fh:
            inv = json.load(fh)
        self.assertFalse(inv["degraded"], f"三路混合构建不应降级：{inv['warnings']}")
        self.assertEqual(inv["hybridSummary"]["templatePages"], 1)
        self.assertEqual(inv["hybridSummary"]["enginePages"], 1)
        self.assertEqual(inv["hybridSummary"]["svgPages"], 1)
        self.assertEqual([s["source"] for s in inv["slides"]], ["template", "engine", "svg"])

        # 验证 SVG 页无任何嵌套 p:grpSp（彻底扁平化，Morph 安全），且保留了 data-unit="ch0"
        svg_slide = prs.slides[2]
        self.assertFalse(any(sh.shape_type == 6 for sh in svg_slide.shapes), "SVG 页不得产生 p:grpSp")
        svg_inv_by_name = {sh["name"]: sh for sh in inv["slides"][2]["shapes"]}
        self.assertEqual(svg_inv_by_name["r_card0"]["unit"], "ch0")
        self.assertEqual(svg_inv_by_name["b_h0"]["unit"], "ch0")
        self.assertEqual(svg_inv_by_name["q_icon0"]["unit"], "ch0")
        # 确认包含编译出的箭头连线与 custGeom 矢量图标
        self.assertIn("l_link0", svg_inv_by_name)
        s3_by_name = {sh.name: sh for sh in svg_slide.shapes}
        self.assertIsNotNone(s3_by_name["q_icon0"]._element.find(".//" + qn("a:custGeom")))

        # 4) 非法 SVG 必须产生 c_svg_ph 占位并置 degraded=true（可被 inspect_deck 拦截）
        bad_brief = {
            "theme": "swiss-modern",
            "pages": [{"archetype": "svg", "title": "非法页", "svg": bad_fo}],
        }
        bad_brief_path = os.path.join(self.root, "bad_svg_brief.json")
        bad_out = os.path.join(self.root, "bad_svg_out", "deck.pptx")
        with open(bad_brief_path, "w", encoding="utf-8") as fh:
            json.dump(bad_brief, fh, ensure_ascii=False)
        build_deck.build(bad_brief_path, bad_out)
        with open(os.path.join(self.root, "bad_svg_out", "build", "deck_shapes.json"), encoding="utf-8") as fh:
            bad_inv = json.load(fh)
        self.assertTrue(bad_inv["degraded"])
        self.assertTrue(any("SVG_INVALID" in w for w in bad_inv["warnings"]))
        bad_names = {sh.name for sh in Presentation(bad_out).slides[0].shapes}
        self.assertIn("c_svg_ph", bad_names)

    def test_17_p2_ingest_source_pdf_docx_pptx_html_and_outline(self):
        """P2 回归：多格式源文档解析（PDF/DOCX/HTML/PPTX）、垃圾小图与重复 logo 过滤、指标台账与策略蓝图。"""
        import contextlib
        import pymupdf
        import guide
        import ingest_source

        src_work = os.path.join(self.root, "p2_src")
        os.makedirs(src_work, exist_ok=True)

        # 准备有效大图 (320x240)、垃圾小图 (60x60 彩色渐变确保>256B触发small_dim)、重复页眉 logo (200x200)
        valid_photo = _make_photo_file(os.path.join(src_work, "valid_320.jpg"), 33)
        tiny_img = os.path.join(src_work, "tiny_60.jpg")
        tiny_im = Image.new("RGB", (60, 60))
        tpx = tiny_im.load()
        for ty in range(60):
            for tx in range(60):
                tpx[tx, ty] = ((tx * 4) % 256, (ty * 4) % 256, ((tx + ty) * 3) % 256)
        tiny_im.save(tiny_img, "JPEG", quality=95)
        logo_img = _make_photo_file(os.path.join(src_work, "repeat_logo.jpg"), 99)

        # 1) 构造 3 页 PDF：含指标、重复页眉 logo、1 张垃圾小图、1 张有效大图
        pdf_path = os.path.join(src_work, "report.pdf")
        doc = pymupdf.open()
        for pno in range(1, 4):
            pg = doc.new_page(width=595, height=842)
            pg.insert_text((50, 70), f"Section {pno}: System Architecture and Growth", fontsize=18)
            pg.insert_text((50, 120), f"Annual revenue reached 71.0亿元 with 24.6% YoY growth in Phase {pno}.", fontsize=11)
            pg.insert_image(pymupdf.Rect(460, 20, 560, 120), filename=logo_img)  # 3页全部出现 -> 重复页眉图
            if pno == 1:
                pg.insert_image(pymupdf.Rect(50, 200, 110, 260), filename=tiny_img)  # 小图 (<150px) -> 过滤
            if pno == 2:
                pg.insert_image(pymupdf.Rect(50, 200, 370, 440), filename=valid_photo)  # 有效图 -> 保留
        doc.save(pdf_path)
        doc.close()

        # 2) 构造合成 DOCX（zipfile + w:tbl + w:drawing + media）
        docx_path = os.path.join(src_work, "notes.docx")
        docx_photo = _make_photo_file(os.path.join(src_work, "docx_320.jpg"), 120)
        with open(docx_photo, "rb") as fh:
            docx_photo_bytes = fh.read()
        with zipfile.ZipFile(docx_path, "w") as zf:
            zf.writestr("[Content_Types].xml", (
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Default Extension="xml" ContentType="application/xml"/>'
                '<Default Extension="jpg" ContentType="image/jpeg"/>'
                '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
                '</Types>'
            ))
            zf.writestr("_rels/.rels", (
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
                '</Relationships>'
            ))
            zf.writestr("word/_rels/document.xml.rels", (
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/photo1.jpg"/>'
                '</Relationships>'
            ))
            zf.writestr("word/media/photo1.jpg", docx_photo_bytes)
            zf.writestr("word/document.xml", (
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
                'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                '<w:body>'
                '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>核心财务数据汇总</w:t></w:r></w:p>'
                '<w:p><w:r><w:t>毛利率提升至 58.2%，交付周期压缩 35%。</w:t></w:r></w:p>'
                '<w:tbl>'
                '<w:tr><w:tc><w:p><w:r><w:t>季度</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>营收(亿元)</w:t></w:r></w:p></w:tc></w:tr>'
                '<w:tr><w:tc><w:p><w:r><w:t>Q1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>18.5</w:t></w:r></w:p></w:tc></w:tr>'
                '</w:tbl>'
                '</w:body></w:document>'
            ))

        # 3) 构造本地 HTML
        html_path = os.path.join(src_work, "roadmap.html")
        with open(html_path, "w", encoding="utf-8") as fh:
            fh.write(
                "<html><head><title>Roadmap</title></head><body>"
                "<h2>2026 实施路线图</h2><p>Q2 完成交付，ROI 提升 3.2倍。</p>"
                "<table><tr><th>阶段</th><th>目标</th></tr><tr><td>Q1</td><td>试点上线</td></tr></table>"
                "</body></html>"
            )

        out_dir = os.path.join(self.root, "p2_out")
        res = ingest_source.ingest([pdf_path, docx_path, html_path], out_dir, min_image_px=150)
        self.assertTrue(os.path.isfile(res["bundle"]))
        self.assertGreaterEqual(res["tableCount"], 2)
        self.assertGreaterEqual(res["metricCount"], 4)
        self.assertEqual(res["imageCount"], 2, "重复 3 页的 header logo 与 60px 小图必须全部过滤，只保留 2 张有效大图")

        with open(res["manifest"], "r", encoding="utf-8") as fh:
            man = json.load(fh)
        self.assertIn("repeated_header_footer_logo", man["filteredOut"])
        self.assertTrue(any("small_dim" in k for k in man["filteredOut"]))

        # guide.py next 在仅有 source_bundle.md 时应引导执行 outline
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            rc = guide.main(["next", "--out", out_dir])
        self.assertEqual(rc, 0)
        self.assertIn("outline", buf.getvalue())

        # 生成 design_spec.md 策略蓝图
        rc_out = guide.main(["outline", "--out", out_dir, "--title", "经营与架构汇报"])
        self.assertEqual(rc_out, 0)
        spec_md = os.path.join(out_dir, "source", "design_spec.md")
        spec_json = os.path.join(out_dir, "source", "design_spec.json")
        self.assertTrue(os.path.isfile(spec_md))
        with open(spec_json, "r", encoding="utf-8") as fh:
            sd = json.load(fh)
        total_p = sd["totalPages"]
        self.assertLessEqual(sd["channelSummary"].get("svg", 0), max(1, int(total_p * 0.3)))

    def test_18_p3_preview_studio_http_api_and_annotations(self):
        """P3 回归：preview_studio HTTP 服务状态读取、SVG 实时输出、brief 更新、单页重绘与批注持久化。"""
        import threading
        import urllib.request
        import preview_studio

        st_dir = os.path.join(self.root, "p3_studio")
        os.makedirs(st_dir, exist_ok=True)
        brief_path = os.path.join(st_dir, "brief.json")
        sample_svg_path = os.path.join(os.path.dirname(_HERE), "assets", "sample_arch.svg")
        with open(brief_path, "w", encoding="utf-8") as fh:
            json.dump({
                "theme": "swiss-modern",
                "pages": [
                    {"archetype": "cover", "title": "工作台首页", "subtitle": "V1"},
                    {"archetype": "svg", "title": "系统拓扑", "svg_file": sample_svg_path},
                ],
            }, fh, ensure_ascii=False, indent=2)

        ctx = preview_studio.StudioContext(brief_path, st_dir)
        server = preview_studio.create_server(ctx, host="127.0.0.1", port=0)
        port = server.server_address[1]
        th = threading.Thread(target=server.serve_forever, daemon=True)
        th.start()
        try:
            base = f"http://127.0.0.1:{port}"
            with urllib.request.urlopen(f"{base}/", timeout=5) as r:
                self.assertEqual(r.status, 200)
                self.assertIn(b"Adaptive PPTX Studio", r.read())
            with urllib.request.urlopen(f"{base}/api/health", timeout=5) as r:
                self.assertTrue(json.loads(r.read().decode("utf-8"))["ok"])
            with urllib.request.urlopen(f"{base}/api/state", timeout=5) as r:
                st = json.loads(r.read().decode("utf-8"))
                self.assertEqual(len(st["slides"]), 2)
                self.assertTrue(st["slides"][1]["hasSvg"])
            with urllib.request.urlopen(f"{base}/api/slide/2/svg", timeout=5) as r:
                svg_xml = r.read().decode("utf-8")
                self.assertIn("<svg", svg_xml)
                self.assertNotIn("{{accent}}", svg_xml, "预览接口应自动替换主题令牌")

            # 更新第 1 页标题并触发单页重绘（skipRender=True）
            req_upd = urllib.request.Request(
                f"{base}/api/slide/1",
                data=json.dumps({"page": {"archetype": "cover", "title": "工作台改版标题", "subtitle": "V2"}}).encode("utf-8"),
                headers={"Content-Type": "application/json", "X-Studio-Token": ctx.auth_token},
                method="POST",
            )
            with urllib.request.urlopen(req_upd, timeout=5) as r:
                self.assertTrue(json.loads(r.read().decode("utf-8"))["ok"])

            req_reb = urllib.request.Request(
                f"{base}/api/rebuild",
                data=json.dumps({"page": 1, "full": False, "skipRender": True}).encode("utf-8"),
                headers={"Content-Type": "application/json", "X-Studio-Token": ctx.auth_token},
                method="POST",
            )
            with urllib.request.urlopen(req_reb, timeout=15) as r:
                rb = json.loads(r.read().decode("utf-8"))
                self.assertTrue(rb["ok"])
                self.assertEqual(rb["mode"], "single")

            # 添加 & 切换批注
            req_ann = urllib.request.Request(
                f"{base}/api/annotations",
                data=json.dumps({"action": "add", "page": 2, "xPct": 42.5, "yPct": 31.0, "text": "对齐右边界"}).encode("utf-8"),
                headers={"Content-Type": "application/json", "X-Studio-Token": ctx.auth_token},
                method="POST",
            )
            with urllib.request.urlopen(req_ann, timeout=5) as r:
                ann_res = json.loads(r.read().decode("utf-8"))
                self.assertEqual(len(ann_res["annotations"]), 1)

            with open(ctx.annotations_path, "r", encoding="utf-8") as fh:
                saved_anns = json.load(fh)
            self.assertEqual(saved_anns["annotations"][0]["text"], "对齐右边界")
        finally:
            server.shutdown()
            server.server_close()

    def test_19_p3_patch_deck_preserve_edit_and_brand_decoupling(self):
        """P3 回归：patch_deck 局部保真修改（删形状清理 p:spTgt + 整页替换 + 未改页零触碰）与 Brand/Layout 解耦。"""
        from lxml import etree
        import inspect_deck
        import patch_deck

        # 1) 构造 4 页演示文稿：第 2 页注入引用要删除形状 spid 的 p:timing；第 3 页含备注
        work_dir = os.path.join(self.root, "p3_patch")
        os.makedirs(work_dir, exist_ok=True)
        brief_path = os.path.join(work_dir, "base_brief.json")
        base_pptx = os.path.join(work_dir, "base.pptx")
        with open(brief_path, "w", encoding="utf-8") as fh:
            json.dump({
                "theme": "swiss-modern",
                "pages": [
                    {"archetype": "cover", "title": "第1页封面", "subtitle": "原封不动"},
                    {"archetype": "bullets", "title": "旧标题P2", "items": [{"h": "旧要点", "t": "旧说明"}]},
                    {"archetype": "quote", "quote": "第3页原汁原味金句", "attribution": "保留作者", "notes": "第3页原备注"},
                    {"archetype": "bullets", "title": "第4页待替换", "items": [{"h": "A", "t": "B"}]},
                ],
            }, fh, ensure_ascii=False)
        build_deck.build(brief_path, base_pptx)

        # 给第 2 页的 t_sub（或 b_h0）手动注入一条指向它的 <p:timing><p:spTgt spid="...">
        prs_pre = Presentation(base_pptx)
        s2 = prs_pre.slides[1]
        victim_sh = next(sh for sh in s2.shapes if sh.name == "b_h0")
        victim_spid = victim_sh.shape_id
        timing_xml = etree.fromstring(f'''
            <p:timing xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
              <p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
                <p:childTnLst><p:seq concurrent="1" nextAc="seek">
                  <p:cTn id="2" dur="indefinite" nodeType="mainSeq">
                    <p:childTnLst><p:par><p:cTn id="3" fill="hold">
                      <p:childTnLst><p:par><p:cTn id="4" presetID="10" nodeType="withEffect">
                        <p:childTnLst><p:set><p:cBhvr>
                          <p:cTn id="5" dur="1" fill="hold"/>
                          <p:tgtEl><p:spTgt spid="{victim_spid}"/></p:tgtEl>
                        </p:cBhvr></p:set></p:childTnLst>
                      </p:cTn></p:par></p:childTnLst>
                    </p:cTn></p:par></p:childTnLst>
                  </p:cTn>
                </p:seq></p:childTnLst>
              </p:cTn></p:par></p:tnLst>
            </p:timing>
        ''')
        s2._element.append(timing_xml)
        prs_pre.save(base_pptx)

        # 读取第 1 页和第 3 页原始 XML 字节快照
        s1_before = etree.tostring(prs_pre.slides[0]._element)
        s3_before = etree.tostring(prs_pre.slides[2]._element)

        ops = {
            "theme": "swiss-modern",
            "patches": [
                {
                    "page": 2,
                    "replace_text": [{"shape": "t_title", "text": "P2原地修改后标题"}],
                    "delete_shapes": ["b_h0"],
                },
                {
                    "page": 4,
                    "replace_slide": {
                        "archetype": "table",
                        "title": "第4页已替换成原生表格",
                        "headers": ["列1", "列2"],
                        "rows": [["行1", "99.9"]],
                    },
                },
            ],
        }
        ops_path = os.path.join(work_dir, "ops.json")
        with open(ops_path, "w", encoding="utf-8") as fh:
            json.dump(ops, fh, ensure_ascii=False)

        patched_pptx = os.path.join(work_dir, "patched.pptx")
        res = patch_deck.patch_deck(base_pptx, patched_pptx, ops_path=ops_path)
        self.assertEqual(res["patchedPages"], [2, 4])
        self.assertEqual(res["untouchedPages"], [1, 3])
        self.assertGreaterEqual(res["danglingRemoved"], 1)

        prs_after = Presentation(patched_pptx)
        self.assertEqual(len(prs_after.slides), 4)
        # 未改动页第 1/3 页 XML 完全保持原样
        self.assertEqual(etree.tostring(prs_after.slides[0]._element), s1_before)
        self.assertEqual(etree.tostring(prs_after.slides[2]._element), s3_before)
        self.assertEqual(prs_after.slides[2].notes_slide.notes_text_frame.text.strip(), "第3页原备注")

        # 第 2 页：标题已更新、b_h0 已删除、零悬空 p:spTgt
        s2_after = prs_after.slides[1]
        s2_names = {sh.name for sh in s2_after.shapes}
        self.assertNotIn("b_h0", s2_names)
        t2 = next(sh for sh in s2_after.shapes if sh.name == "t_title")
        self.assertIn("P2原地修改后标题", t2.text_frame.text)
        _clicks, dangling, invalid = inspect_deck._xml_checks(s2_after)
        self.assertEqual(dangling, 0, "删除形状后绝不能残留悬空 p:spTgt")
        self.assertEqual(invalid, [])

        # 第 4 页：已替换成原生表格
        self.assertTrue(any(sh.has_table for sh in prs_after.slides[3].shapes))

        # 2) Brand/Layout 解耦：syn_tpl 版式 + navy-gold 品牌主题混搭
        brand_brief = os.path.join(work_dir, "brand_brief.json")
        brand_out = os.path.join(work_dir, "brand_out", "deck.pptx")
        with open(brand_brief, "w", encoding="utf-8") as fh:
            json.dump({
                "pages": [
                    {"archetype": "cover", "title": "Brand/Layout 混搭", "subtitle": "企业蓝金品牌", "image": {"path": self.photo1}},
                    {"archetype": "kpis", "title": "核心指标", "items": [{"label": "留存", "value": "91.5", "unit": "%"}]},
                ]
            }, fh, ensure_ascii=False)
        build_deck.build(brand_brief, brand_out, template_id="syn_tpl", template_home=self.home, brand_theme="navy-gold")
        with open(os.path.join(work_dir, "brand_out", "build", "deck_shapes.json"), encoding="utf-8") as fh:
            binv = json.load(fh)
        self.assertEqual(binv["hybridSummary"]["brandTheme"], "navy-gold")
        self.assertTrue(binv["hybridSummary"]["brandWcagOk"])
        prs_b = Presentation(brand_out)
        # 检查主题 clrScheme accent1 已被重写为 navy-gold 主色
        navy_theme, _ = build_deck.resolve_theme("navy-gold", work_dir)
        want_accent = navy_theme["colors"]["accent"].lstrip("#").upper()
        theme_xml = None
        for rel in prs_b.slide_masters[0].part.rels.values():
            if (rel.reltype or "").endswith("/theme"):
                theme_xml = etree.fromstring(rel.target_part.blob)
                break
        if theme_xml is not None:
            acc1 = theme_xml.find(".//" + qn("a:accent1") + "/" + qn("a:srgbClr"))
            self.assertIsNotNone(acc1)
            self.assertEqual(acc1.get("val"), want_accent)

    def test_20_p4_photo_providers_narration_sync_and_static_only(self):
        """P4 回归：local 多源配图 provider、narration_sync Opt-in 与 SRT/自动切页、--static-only 四态 EXEMPT。"""
        import inspect_deck
        import narration_sync
        from retrofit import photo_hunt

        p4_dir = os.path.join(self.root, "p4_work")
        os.makedirs(p4_dir, exist_ok=True)

        # 1) photo_hunt local provider（消费 Step 0 assets_manifest.json，零外网）
        hi_photo = os.path.join(p4_dir, "server_room_hero.jpg")
        Image.new("RGB", (1400, 900), (28, 72, 128)).save(hi_photo, "JPEG", quality=90)
        manifest_path = os.path.join(p4_dir, "assets_manifest.json")
        with open(manifest_path, "w", encoding="utf-8") as fh:
            json.dump({
                "images": [{
                    "id": "IMG01",
                    "file": hi_photo,
                    "source": "arch.pdf",
                    "location": "p.1",
                    "width": 1400,
                    "height": 900,
                    "caption": "cloud server datacenter infrastructure",
                }]
            }, fh)
        slots_path = os.path.join(p4_dir, "slots.json")
        with open(slots_path, "w", encoding="utf-8") as fh:
            json.dump({
                "slots": [{
                    "id": "s01", "rect": [0, 0, 8, 5],
                    "concept": "datacenter", "search_en": "server datacenter", "fallback_en": "cloud",
                }]
            }, fh)
        raw_out = os.path.join(p4_dir, "raw")
        rc_ph = photo_hunt.main([
            "--slots", slots_path, "--all",
            "--provider", "local", "--manifest", manifest_path,
            "--raw", raw_out, "--min-width", "800", "--top", "2",
        ])
        self.assertEqual(rc_ph, 0)
        self.assertTrue(os.path.isfile(os.path.join(raw_out, "s01", "contact.jpg")))
        self.assertTrue(os.path.isfile(os.path.join(raw_out, "s01", "crop_contact.jpg")))
        self.assertTrue(os.path.isfile(os.path.join(raw_out, "credits.json")))

        # 2) narration_sync：未传 --with-narration 零副作用跳过；显式启用生成 SRT 与 _narrated.pptx
        brief_path = os.path.join(p4_dir, "brief.json")
        deck_path = os.path.join(p4_dir, "deck.pptx")
        with open(brief_path, "w", encoding="utf-8") as fh:
            json.dump({
                "theme": "swiss-modern",
                "pages": [
                    {"archetype": "cover", "title": "配音封面", "subtitle": "测试", "notes": "各位好，这是开场介绍。今天汇报三个核心数字。"},
                    {"archetype": "bullets", "title": "正文页", "items": [{"h": "要点", "t": "内容"}], "notes": "第一项指标同比提升百分之二十五。"},
                ],
            }, fh, ensure_ascii=False)
        build_deck.build(brief_path, deck_path)

        rc_skip = narration_sync.main(["--deck", deck_path, "--brief", brief_path, "--out", p4_dir])
        self.assertEqual(rc_skip, 0)
        self.assertFalse(os.path.exists(os.path.join(p4_dir, "narration", "narration_spec.json")))

        rc_nar = narration_sync.main([
            "--deck", deck_path, "--brief", brief_path, "--out", p4_dir,
            "--with-narration", "--engine", "dry-run", "--embed-audio",
        ])
        self.assertEqual(rc_nar, 0)
        self.assertTrue(os.path.isfile(os.path.join(p4_dir, "narration", "deck.srt")))
        self.assertTrue(os.path.isfile(os.path.join(p4_dir, "narration", "narration_spec.json")))
        narrated_pptx = os.path.join(p4_dir, "deck_narrated.pptx")
        self.assertTrue(os.path.isfile(narrated_pptx))
        prs_nar = Presentation(narrated_pptx)
        tr = prs_nar.slides[0]._element.find(qn("p:transition"))
        self.assertIsNotNone(tr)
        self.assertEqual(tr.get("advClick"), "0")
        self.assertTrue(int(tr.get("advTm")) >= 1500)

        # 3) --static-only 交付口径：干净稿 deliverable=True 且 incomplete=0, exempt>0；带占位仍阻断
        audit_ok = os.path.join(p4_dir, "audit_static.json")
        rc_st = inspect_deck.main(["--deck", deck_path, "--static-only", "--json", audit_ok])
        self.assertEqual(rc_st, 0)
        with open(audit_ok, "r", encoding="utf-8") as fh:
            rep = json.load(fh)
        self.assertTrue(rep["deliverable"])
        self.assertTrue(rep["staticOnly"])
        self.assertEqual(rep["failed"], 0)
        self.assertEqual(rep["incomplete"], 0)
        self.assertGreater(rep["exempt"], 0)

        # 带占位符时，即使 --static-only 也必须判 FAIL
        ph_deck = os.path.join(p4_dir, "ph_static.pptx")
        prs_bad = Presentation()
        s_bad = prs_bad.slides.add_slide(prs_bad.slide_layouts[6])
        tb_bad = s_bad.shapes.add_textbox(Pt(40), Pt(40), Pt(200), Pt(80))
        tb_bad.name = "c_fig_ph"
        tb_bad.text_frame.text = "[missing]"
        prs_bad.save(ph_deck)
        audit_bad = os.path.join(p4_dir, "audit_static_bad.json")
        rc_bad = inspect_deck.main(["--deck", ph_deck, "--static-only", "--json", audit_bad])
        self.assertEqual(rc_bad, 1)
        with open(audit_bad, "r", encoding="utf-8") as fh:
            rep_bad = json.load(fh)
        self.assertFalse(rep_bad["deliverable"])

    def test_21_audit_fixes_ooxml_contrast_icons_and_svg_defs(self):
        """审计回归 1：add_text bold/tracking、原生图表 OOXML 顺序、反色对比度、图标别名与 SVG <defs> 门禁。"""
        import deckkit
        import icon_kit
        import native_chart_kit
        import svg_lint
        import svg_to_dml

        skill_root = os.path.dirname(_HERE)
        with open(os.path.join(skill_root, "assets", "themes", "navy-gold.json"), "r", encoding="utf-8") as fh:
            navy = json.load(fh)
        with open(os.path.join(skill_root, "assets", "themes", "morandi-magazine.json"), "r", encoding="utf-8") as fh:
            morandi = json.load(fh)

        # 1) deckkit.add_text 对纯字符串保留 bold=True 与 tracking
        prs = Presentation()
        sl = prs.slides.add_slide(prs.slide_layouts[6])
        tb = deckkit.add_text(sl, (40, 40, 300, 50), "KICKER", navy, bold=True, tracking=2.6, size=10)
        rpr = tb.text_frame.paragraphs[0].runs[0]._r.find(qn("a:rPr"))
        self.assertEqual(rpr.get("b"), "1")
        self.assertEqual(rpr.get("spc"), "260")

        # 2) 深色/浅色主题反色对比度 + 数值单元格判定
        self.assertLess(deckkit.hex_luma(deckkit.contrast_fg("D1AC6A", navy)), 90.0)
        self.assertGreater(deckkit.hex_luma(deckkit.contrast_fg("86524E", morandi)), 180.0)
        self.assertTrue(deckkit._is_numeric_cell("100亿元"))
        self.assertTrue(deckkit._is_numeric_cell("50万元"))
        self.assertTrue(deckkit._is_numeric_cell("≈¥100"))
        self.assertFalse(deckkit._is_numeric_cell("NaN"))
        self.assertFalse(deckkit._is_numeric_cell("inf"))

        # 3) 原生图表 OOXML 元素顺序 + hbar crosses=max + hole_size=None + Excel 数字格式
        gf_bar = native_chart_kit.add_native_chart(
            sl, (40, 100, 400, 220),
            {
                "type": "hbar",
                "categories": ["A", "B"],
                "series": [{"name": "S1", "values": [12.3, 18.6]}],
                "labels": True,
                "value_format": "{:.1f}%",
            },
            navy,
        )
        cs = gf_bar.chart._chartSpace
        cs_tags = [c.tag.rsplit("}", 1)[-1] for c in cs]
        if "date1904" in cs_tags and "lang" in cs_tags:
            self.assertLess(cs_tags.index("date1904"), cs_tags.index("lang"))
        if "externalData" in cs_tags:
            self.assertLess(cs_tags.index("spPr"), cs_tags.index("externalData"))
            self.assertLess(cs_tags.index("txPr"), cs_tags.index("externalData"))
        cat_ax = gf_bar.chart.category_axis._element
        cat_tags = [c.tag.rsplit("}", 1)[-1] for c in cat_ax]
        self.assertLess(cat_tags.index("spPr"), cat_tags.index("crossAx"))
        self.assertLess(cat_tags.index("txPr"), cat_tags.index("crossAx"))
        crosses_el = cat_ax.find(qn("c:crosses"))
        self.assertIsNotNone(crosses_el)
        self.assertEqual(crosses_el.get("val"), "max")
        dlbls_el = gf_bar.chart.plots[0].data_labels._element
        dl_tags = [c.tag.rsplit("}", 1)[-1] for c in dlbls_el]
        self.assertLess(dl_tags.index("txPr"), dl_tags.index("showVal"))

        gf_dn = native_chart_kit.add_native_chart(
            sl, (460, 100, 260, 220),
            {"type": "doughnut", "categories": ["X", "Y"], "series": [{"name": "占比", "values": [60, 40]}], "hole_size": None, "labels": True},
            navy,
        )
        self.assertIsNotNone(gf_dn)
        self.assertEqual(native_chart_kit._excel_num_format("{:g}", "", [1.5]), "General")
        self.assertEqual(native_chart_kit._excel_num_format("{:.1f}%", "", [12.3]), '0.0"%"')

        # 4) svg_lint 穿透 <defs> 拦禁令标签 + svg_to_dml <use>/symbol/headEnd/tspan 空格
        bad_defs_svg = (
            '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 960 540">'
            '<defs><filter id="f"><feGaussianBlur stdDeviation="2"/></filter><script>alert(1)</script></defs>'
            '<rect x="40" y="40" width="200" height="100" fill="#111111"/></svg>'
        )
        lint_bad = svg_lint.lint_svg(bad_defs_svg, theme=navy)
        self.assertFalse(lint_bad["ok"])
        self.assertTrue(any("filter" in e or "script" in e for e in lint_bad["errors"]))

        sl2 = prs.slides.add_slide(prs.slide_layouts[6])
        good_svg = (
            '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 960 540">'
            '<defs><symbol id="dot" viewBox="0 0 20 20"><circle cx="10" cy="10" r="8" fill="{{accent}}"/></symbol>'
            '<marker id="arr"><path d="M0 0 L6 3 L0 6 Z"/></marker></defs>'
            '<use href="#icon:rocket" x="80" y="80" width="32" height="32" data-role="q_icon0"/>'
            '<use href="#dot" x="140" y="80" width="20" height="20"/>'
            '<line x1="80" y1="160" x2="320" y2="160" stroke="{{accent}}" stroke-width="2" marker-start="url(#arr)" marker-end="url(#arr)" data-role="l_link0"/>'
            '<text x="80" y="220" font-size="16" fill="{{text}}">Revenue <tspan font-weight="bold">grew</tspan> fast</text>'
            '</svg>'
        )
        res_svg = svg_to_dml.compile_svg_to_slide(sl2, good_svg, navy, slide_w_pt=960, slide_h_pt=540)
        self.assertGreaterEqual(res_svg["count"], 4)
        icon_sh = next(sh for sh in sl2.shapes if sh.name == "q_icon0")
        icon_srgb = icon_sh._element.find(".//" + qn("a:ln") + "//" + qn("a:srgbClr"))
        self.assertEqual(icon_srgb.get("val").upper(), navy["colors"]["accent"].lstrip("#").upper())
        line_sh = next(sh for sh in sl2.shapes if sh.name == "l_link0")
        ln_children = [c.tag.rsplit("}", 1)[-1] for c in line_sh._element.find(".//" + qn("a:ln"))]
        self.assertLess(ln_children.index("headEnd"), ln_children.index("tailEnd"))
        txt_sh = next(sh for sh in sl2.shapes if sh.has_text_frame and "Revenue" in sh.text_frame.text)
        self.assertEqual(txt_sh.text_frame.text, "Revenue grew fast")

        # 5) icon_kit 大小写与英文防劫持
        self.assertEqual(icon_kit.resolve_icon_name("ai"), "sparkles")
        self.assertNotEqual(icon_kit.resolve_icon_name("EMAIL"), "sparkles")

    def test_22_audit_fixes_patch_safeio_studio_and_template_security(self):
        """审计回归 2：patch_deck 跨 run 保留多段与 tnLst/bldLst 清理、safeio NaN 阻断、Studio 安全与红线 12、模板库路径防穿越。"""
        import threading
        import urllib.error
        import urllib.request
        import build_deck
        import patch_deck
        import preview_studio
        import safeio
        import template_bind
        import template_hub
        from lxml import etree

        tmp = os.path.join(self.root, "audit22")
        os.makedirs(tmp, exist_ok=True)
        # 1) patch_deck 跨 run 替换保留其余段落 + 彻底清理 <p:bldLst>/<p:tnLst>/<p:timing>
        pptx_in = os.path.join(tmp, "in.pptx")
        pptx_out = os.path.join(tmp, "out.pptx")
        prs = Presentation()
        sl = prs.slides.add_slide(prs.slide_layouts[6])
        tb = sl.shapes.add_textbox(Pt(40), Pt(40), Pt(400), Pt(120))
        tb.name = "b_body"
        p0 = tb.text_frame.paragraphs[0]
        p0.text = "Keep Para 0"
        p1 = tb.text_frame.add_paragraph()
        r1 = p1.add_run()
        r1.text = "Hello "
        r2 = p1.add_run()
        r2.text = "World"
        p2 = tb.text_frame.add_paragraph()
        p2.text = "Keep Para 2"

        victim = sl.shapes.add_textbox(Pt(40), Pt(200), Pt(200), Pt(60))
        victim.name = "b_del"
        victim.text_frame.text = "To Delete"
        v_spid = int(victim._element.find(".//" + qn("p:cNvPr")).get("id"))
        timing_xml = f"""
        <p:timing xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
          <p:tnLst>
            <p:par><p:cTn id="1" dur="indefinite" nodeType="tmRoot"><p:childTnLst>
              <p:par><p:cTn id="2"><p:childTnLst>
                <p:set><p:cBhvr><p:cTn id="3"/><p:tgtEl><p:spTgt spid="{v_spid}"/></p:tgtEl></p:cBhvr></p:set>
              </p:childTnLst></p:cTn></p:par>
            </p:childTnLst></p:cTn></p:par>
          </p:tnLst>
          <p:bldLst><p:bldP spid="{v_spid}" grpId="0"/></p:bldLst>
        </p:timing>
        """
        sl._element.append(etree.fromstring(timing_xml))
        prs.save(pptx_in)

        ops_path = os.path.join(tmp, "ops.json")
        with open(ops_path, "w", encoding="utf-8") as fh:
            json.dump({
                "patches": [{
                    "page": 1,
                    "replace_text": [{"shape": "b_body", "match": "Hello World", "text": "Hi Team"}],
                    "delete_shapes": ["b_del"],
                }]
            }, fh, ensure_ascii=False)
        patch_deck.patch_deck(pptx_in, pptx_out, ops_path=ops_path)

        prs2 = Presentation(pptx_out)
        tb2 = next(sh for sh in prs2.slides[0].shapes if sh.name == "b_body")
        paras = [p.text for p in tb2.text_frame.paragraphs]
        self.assertEqual(paras, ["Keep Para 0", "Hi Team", "Keep Para 2"])
        self.assertIsNone(prs2.slides[0]._element.find(qn("p:timing")))

        # 2) safeio 拒绝 NaN JSON
        with self.assertRaises(safeio.CommitError):
            safeio.atomic_write_json(os.path.join(tmp, "bad.json"), {"x": float("nan")})

        # 3) template_hub / template_bind 路径穿越阻断
        with self.assertRaises(ValueError):
            template_hub._template_dir(tmp, "../../escape")
        with self.assertRaises(ValueError):
            template_bind.resolve_template_dir("../../escape", tmp)

        # 4) preview_studio：svg_file 越界阻断、跨源 403、单页重建不抹掉其他页 warnings（红线 12）
        st_dir = os.path.join(tmp, "studio")
        os.makedirs(st_dir, exist_ok=True)
        brief_p = os.path.join(st_dir, "brief.json")
        with open(brief_p, "w", encoding="utf-8") as fh:
            json.dump({
                "theme": "swiss-modern",
                "pages": [
                    {"archetype": "cover", "title": "首页"},
                    {"archetype": "split", "title": "缺图页", "image": {"path": "missing_pic.jpg"}, "items": [{"h": "A", "t": "B"}]},
                ],
            }, fh, ensure_ascii=False)
        build_deck.build(brief_p, os.path.join(st_dir, "deck.pptx"))
        ctx = preview_studio.StudioContext(brief_p, st_dir)
        with self.assertRaises(ValueError):
            ctx._resolve_svg_file({"svg_file": "../../outside.ps1"})
        ctx.rebuild(page_no=1, full=False, skip_render=True)
        inv_after = ctx.load_inventory()
        self.assertTrue(inv_after["degraded"])
        self.assertTrue(any("MISSING" in str(w) for w in inv_after["warnings"]))

        srv = preview_studio.create_server(ctx, host="127.0.0.1", port=0)
        port = srv.server_address[1]
        t = threading.Thread(target=srv.serve_forever, daemon=True)
        t.start()
        try:
            req = urllib.request.Request(
                f"http://127.0.0.1:{port}/api/slide/1",
                data=b'{"page":{"archetype":"cover","title":"CSRF"}}',
                headers={"Content-Type": "application/json", "Origin": "https://evil.example"},
                method="POST",
            )
            with self.assertRaises(urllib.error.HTTPError) as cm:
                urllib.request.urlopen(req, timeout=5)
            self.assertEqual(cm.exception.code, 403)
        finally:
            srv.shutdown()
            srv.server_close()

    def test_23_audit_fixes_narration_photo_inspect_morph_and_guide(self):
        """审计回归 3：配音真嵌音频与 Morph 保护、photo_hunt 返回维度、inspect --inventory/--static-only、morph_apply/audit 与 guide。"""
        import re
        import wave
        import guide
        import inspect_deck
        import morph_apply
        import morph_audit
        import narration_sync
        from lxml import etree
        from retrofit import photo_hunt

        tmp = os.path.join(self.root, "audit23")
        os.makedirs(tmp, exist_ok=True)
        # 1) narration_sync 在 Morph 页上不写重复 <p:transition> 且真嵌 WAV 音频
        src_p = os.path.join(tmp, "morph.pptx")
        dst_p = os.path.join(tmp, "morph_narrated.pptx")
        wav_p = os.path.join(tmp, "p1.wav")
        with wave.open(wav_p, "wb") as wf:
            wf.setnchannels(1)
            wf.setsampwidth(2)
            wf.setframerate(8000)
            wf.writeframes(b"\x00\x00" * 8000)
        prs = Presentation()
        sl = prs.slides.add_slide(prs.slide_layouts[6])
        mc_xml = (
            '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
            'xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main">'
            '<mc:Choice Requires="p159"><p:transition spd="med"><p159:morph option="byObject"/></p:transition></mc:Choice>'
            '<mc:Fallback><p:transition spd="med"><p:fade/></p:transition></mc:Fallback>'
            '</mc:AlternateContent>'
        )
        sl._element.append(etree.fromstring(mc_xml))
        prs.save(src_p)
        embedded = narration_sync._apply_auto_advance_transitions(src_p, dst_p, {1: 2500}, audio_by_slide={1: wav_p})
        self.assertEqual(embedded, 1)
        prs_nar = Presentation(dst_p)
        sl_el = prs_nar.slides[0]._element
        self.assertIsNone(sl_el.find(qn("p:transition")))  # 不能在 mc:AlternateContent 外另加重复 transition
        all_tr = sl_el.findall(".//" + qn("p:transition"))
        self.assertEqual(len(all_tr), 2)
        self.assertTrue(all(t.get("advTm") == "2500" and t.get("advClick") == "0" for t in all_tr))
        self.assertIsNotNone(sl_el.find(".//" + qn("p:audio")))

        # 2) photo_hunt.run_slot 校验失败返回 3 元组
        res_slot = photo_hunt.run_slot({"id": "p01", "rect": [0, 0, -1, 1]}, tmp, 3, re.compile("CC"), 1200, "", True)
        self.assertEqual(len(res_slot), 3)
        self.assertFalse(res_slot[0].complete)

        # 3) inspect_deck: --static-only --spec 顺序 + --inventory 显式降级拦截
        deg_inv = os.path.join(tmp, "deg_inv.json")
        with open(deg_inv, "w", encoding="utf-8") as fh:
            json.dump({"warnings": [{"code": "KPI_VALUE", "reason": "bad"}], "degraded": True}, fh)
        rc_deg = inspect_deck.main(["--deck", src_p, "--static-only", "--inventory", deg_inv])
        self.assertEqual(rc_deg, 1)
        rep_st_p = os.path.join(tmp, "st.json")
        rc_st = inspect_deck.main(["--deck", src_p, "--static-only", "--spec", os.path.join(tmp, "no_spec.json"), "--json", rep_st_p])
        self.assertEqual(rc_st, 0)
        with open(rep_st_p, "r", encoding="utf-8") as fh:
            rep_st = json.load(fh)
        self.assertTrue(rep_st["deliverable"])
        self.assertFalse(rep_st["morphOnly"])
        self.assertEqual(sum(1 for c in rep_st["checks"] if c["name"] == "spec_load"), 1)

        # 4) morph_apply._sync_spec 同步 componentShifts.before/after + guide steps 原型
        spec_sync_p = os.path.join(tmp, "sync_spec.json")
        with open(spec_sync_p, "w", encoding="utf-8") as fh:
            json.dump({
                "slides": [],
                "componentShifts": [{"page": 1, "before": "r_card0", "after": "b_t0"}],
            }, fh)
        synced = morph_apply._sync_spec(
            {"tracks": [{"name": "!!hero", "members": {"1": "r_card0"}}], "exclude": {"b_t0": [1]}, "slides": []},
            spec_sync_p,
        )
        self.assertEqual(synced["componentShifts"][0]["before"], "!!hero")
        self.assertEqual(synced["componentShifts"][0]["after"], "!b_t0")
        self.assertEqual(guide._content_page("steps", 1)["archetype"], "steps")

        # 5) morph_audit 拒绝 p:graphicFrame 进 Morph 轨道
        gf_deck = os.path.join(tmp, "gf.pptx")
        prs_gf = Presentation()
        sg1 = prs_gf.slides.add_slide(prs_gf.slide_layouts[6])
        tbl_sh = sg1.shapes.add_table(2, 2, Pt(40), Pt(40), Pt(200), Pt(100))
        tbl_sh.name = "!!hero"
        prs_gf.save(gf_deck)
        checks_ma = morph_audit.audit(
            {"deck": gf_deck, "slides": [], "tracks": [{"name": "!!hero", "members": {"1": "c_table"}}]},
            deck=gf_deck, use_com=False,
        )
        gf_chk = next(c for c in checks_ma if c["name"] == "track_!!hero_p01_not_graphic_frame")
        self.assertFalse(gf_chk["ok"])

    def test_24_audit_p0_com_utils_svg_morph_guide_and_motion(self):
        """审计回归 4（P0）：COM 安全退出、morph-only 豁免、SVG 等比映射/多子路径/梯度、svg_lint、morph 遮罩与延迟、guide/motion_apply。"""
        import contextlib
        import com_utils
        import guide
        import inspect_deck
        import morph_apply
        import motion_apply
        import svg_lint
        import svg_to_dml
        from lxml import etree

        tmp = os.path.join(self.root, "audit24")
        os.makedirs(tmp, exist_ok=True)
        skill_root = os.path.dirname(_HERE)
        theme, _ = build_deck.resolve_theme("swiss-modern", skill_root)

        # 1) com_utils.safe_quit_powerpoint 保护已有 PowerPoint 实例
        class _FakePres:
            def __init__(self, count):
                self.Count = count

        class _FakeApp:
            def __init__(self, count):
                self.Presentations = _FakePres(count)
                self.quit_called = False

            def Quit(self):
                self.quit_called = True

        app_open = _FakeApp(0)
        com_utils.safe_quit_powerpoint(app_open, had_open=True)
        self.assertFalse(app_open.quit_called)
        app_busy = _FakeApp(1)
        com_utils.safe_quit_powerpoint(app_busy, had_open=False)
        self.assertFalse(app_busy.quit_called)
        app_idle = _FakeApp(0)
        com_utils.safe_quit_powerpoint(app_idle, had_open=False)
        self.assertTrue(app_idle.quit_called)

        # 2) inspect_deck: morph-only + declared animMode="morph-only" 应 EXEMPT 而非 INCOMPLETE
        checks_mo = []

        def _add_status(name, status, detail, required=False, **kw):
            checks_mo.append({"name": name, "status": status, "detail": detail, "required": required})

        mo_spec = {"animMode": "morph-only", "slides": [{"slide": 1, "effects": []}]}
        inspect_deck._choreo_class_checks(
            mo_spec["slides"],
            mo_spec,
            lambda n, ok, d: _add_status(n, inspect_deck.PASS if ok else inspect_deck.FAIL, d),
            _add_status,
            morph_only=True,
            declared_morph_only=True,
        )
        by_n = {c["name"]: c for c in checks_mo}
        self.assertEqual(by_n["choreo_checks_skipped"]["status"], inspect_deck.EXEMPT)
        self.assertEqual(by_n["title_signature"]["status"], inspect_deck.EXEMPT)

        # 3) svg_to_dml: sample_arch.svg 等比映射不压扁圆点、Z 多子路径、百分比 stop-opacity 与对角渐变
        with open(os.path.join(skill_root, "assets", "sample_arch.svg"), "r", encoding="utf-8") as fh:
            sample_svg = fh.read()
        prs_svg = Presentation()
        prs_svg.slide_width = Pt(960)
        prs_svg.slide_height = Pt(540)
        sl_svg = prs_svg.slides.add_slide(prs_svg.slide_layouts[6])
        svg_to_dml.compile_svg_to_slide(sl_svg, sample_svg, theme, target_box=(48, 128, 864, 376), slide_w_pt=960.0, slide_h_pt=540.0)
        sh_map = {sh.name: sh for sh in sl_svg.shapes}
        self.assertIn("q_dot0", sh_map)
        self.assertAlmostEqual(sh_map["q_dot0"].width.pt, sh_map["q_dot0"].height.pt, places=1)
        self.assertGreaterEqual(sh_map["r_card0"].top.pt, 128.0)

        sl_grad = prs_svg.slides.add_slide(prs_svg.slide_layouts[6])
        grad_svg = (
            '<svg viewBox="0 0 200 100">'
            '<defs><linearGradient id="g1" x1="0" y1="0" x2="1" y2="1">'
            '<stop offset="0%" stop-color="#1E40AF" stop-opacity="50%"/>'
            '<stop offset="100%" stop-color="#0EA5E9" stop-opacity="100%"/>'
            '</linearGradient></defs>'
            '<rect x="10" y="10" width="80" height="40" fill="url(#g1)" data-role="r_g"/>'
            '<path d="M 10 60 L 40 60 L 40 80 Z L 80 80 L 80 90 Z" fill="#1E40AF" data-role="q_p"/>'
            '</svg>'
        )
        svg_to_dml.compile_svg_to_slide(sl_grad, grad_svg, theme, target_box=(48, 128, 864, 376), slide_w_pt=960.0, slide_h_pt=540.0)
        g_map = {sh.name: sh for sh in sl_grad.shapes}
        self.assertIn("r_g", g_map)
        self.assertIn("q_p", g_map)
        # 复合填充路径合并入单 <a:path>（含 2 组 moveTo/close）以保留 DrawingML 镂空语义
        self.assertEqual(len(g_map["q_p"]._element.findall(".//" + qn("a:path"))), 1)
        self.assertEqual(len(g_map["q_p"]._element.findall(".//" + qn("a:moveTo"))), 2)
        self.assertEqual(len(g_map["q_p"]._element.findall(".//" + qn("a:close"))), 2)

        # 4) svg_lint: 无 theme 告警未解析令牌、重复 id、circle 越界、tspan 小字号、双 image 累加拦截
        r_tok = svg_lint.lint_svg('<svg viewBox="0 0 960 540"><rect x="40" y="40" width="80" height="40" fill="{{missing_tok}}"/></svg>')
        self.assertTrue(any("missing_tok" in w for w in r_tok["warnings"]))
        r_dup_id = svg_lint.lint_svg(
            '<svg viewBox="0 0 960 540">'
            '<rect id="r_a" x="40" y="40" width="60" height="30" fill="#111111"/>'
            '<rect id="r_a" x="120" y="40" width="60" height="30" fill="#222222"/>'
            '</svg>'
        )
        self.assertFalse(r_dup_id["ok"])
        r_oob = svg_lint.lint_svg('<svg viewBox="0 0 960 540"><circle cx="1020" cy="100" r="30" fill="#111111"/></svg>')
        self.assertFalse(r_oob["ok"])
        self.assertTrue(any("画布之外" in e for e in r_oob["errors"]))
        r_ts = svg_lint.lint_svg('<svg viewBox="0 0 960 540"><text x="40" y="40" font-size="14"><tspan font-size="4">tiny</tspan></text></svg>')
        self.assertFalse(r_ts["ok"])
        r_2img = svg_lint.lint_svg(
            '<svg viewBox="0 0 960 540">'
            '<image href="a.png" x="0" y="0" width="480" height="540"/>'
            '<image href="b.png" x="480" y="0" width="480" height="540"/>'
            '</svg>'
        )
        self.assertFalse(r_2img["ok"])

        # 5) morph_apply: _pic_to_sp 保留椭圆裁切遮罩 + _sync_spec 保留 morph-entry 同步延迟
        prs_m = Presentation()
        sl_m = prs_m.slides.add_slide(prs_m.slide_layouts[6])
        pic_p = _make_photo_file(os.path.join(tmp, "m.jpg"), 45)
        pic_sh = sl_m.shapes.add_picture(pic_p, Pt(40), Pt(40), Pt(200), Pt(200))
        sp_pr = pic_sh._element.find(qn("p:spPr"))
        for old_g in list(sp_pr.findall(qn("a:prstGeom"))):
            sp_pr.remove(old_g)
        ell = etree.SubElement(sp_pr, qn("a:prstGeom"), prst="ellipse")
        etree.SubElement(ell, qn("a:avLst"))
        converted = morph_apply._pic_to_sp(pic_sh._element)
        self.assertEqual(converted.tag, qn("p:sp"))
        prst_g = converted.find(".//" + qn("a:prstGeom"))
        self.assertIsNotNone(prst_g)
        self.assertEqual(prst_g.get("prst"), "ellipse")

        sync_p = os.path.join(tmp, "mspec.json")
        with open(sync_p, "w", encoding="utf-8") as fh:
            json.dump({
                "slides": [{
                    "slide": 2,
                    "effects": [{
                        "shape": "r_card0", "role": "morph-entry", "effectId": 10,
                        "durationMs": 320, "delayMs": 120, "family": "fade", "class": "container",
                    }],
                }]
            }, fh)
        synced = morph_apply._sync_spec({
            "tracks": [{"name": "!!hero", "members": {"2": "r_card0"}}],
            "slides": [2],
            "add_entrances": [{"slide": 2, "shape": "!!hero", "effectId": 10, "durationMs": 320, "delayMs": 900}],
        }, sync_p)
        self.assertEqual(synced["slides"][0]["effects"][0]["delayMs"], 120)

        # 6) guide: table/kpis/compare 轮转、init 保留空副标题、next 识别 morph_first
        b12 = guide._make_brief("测试", "副标", 12, "swiss-modern", None)
        archs = [p["archetype"] for p in b12["pages"]]
        for need in ("kpis", "compare", "table"):
            self.assertIn(need, archs)
        init_dir = os.path.join(tmp, "init_empty")
        self.assertEqual(guide.main(["init", "--out", init_dir, "--title", "T", "--subtitle", "", "--pages", "3", "--yes"]), 0)
        with open(os.path.join(init_dir, "brief.json"), "r", encoding="utf-8") as fh:
            b_init = json.load(fh)
        self.assertEqual(b_init["pages"][0]["subtitle"], "")

        nxt_dir = os.path.join(tmp, "next_mf")
        os.makedirs(os.path.join(nxt_dir, "build", "morph_first"), exist_ok=True)
        with open(os.path.join(nxt_dir, "brief.json"), "w", encoding="utf-8") as fh:
            json.dump({"theme": "swiss-modern", "pages": [{"archetype": "cover", "title": "A"}]}, fh)
        with open(os.path.join(nxt_dir, "build", "deck_shapes.json"), "w", encoding="utf-8") as fh:
            json.dump({"slides": []}, fh)
        with open(os.path.join(nxt_dir, "deck.pptx"), "wb") as fh:
            fh.write(b"PK")
        with open(os.path.join(nxt_dir, "deck_morph_anim.pptx"), "wb") as fh:
            fh.write(b"PK")
        with open(os.path.join(nxt_dir, "build", "morph_first", "anim_spec.json"), "w", encoding="utf-8") as fh:
            json.dump({"slides": []}, fh)
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            rc_n = guide.main(["next", "--out", nxt_dir])
        self.assertEqual(rc_n, 0)
        self.assertIn("inspect_deck.py", buf.getvalue())
        self.assertIn("deck_morph_anim.pptx", buf.getvalue())

        # 7) motion_apply: lxml 解析属性乱序/descr/绝对路径 slide / 嵌套 p:par
        xml_sample = (
            '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            '<p:cSld><p:spTree><p:sp><p:nvSpPr>'
            '<p:cNvPr descr="alt" name="t_title" id="42"/>'
            '</p:nvSpPr></p:sp></p:spTree></p:cSld>'
            '<p:timing><p:tnLst><p:par><p:cTn id="1" presetID="37">'
            '<p:childTnLst><p:par><p:cTn id="2"/></p:par>'
            '<p:spTgt spid="42"/></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing></p:sld>'
        )
        self.assertEqual(motion_apply._spid_names(xml_sample), {"42": "t_title"})
        r_blocks = motion_apply._rise_blocks(xml_sample)
        self.assertEqual(len(r_blocks), 1)
        self.assertIn('spid="42"', r_blocks[0].group(0))

    def test_25_audit_p1_charts_archetypes_template_patch_motion_studio(self):
        """审计回归 5（P1）：原生横条轴标与数值格式、原型边界、模板修补、动效预算/fixups 与 Studio 安全头。"""
        import threading
        import urllib.error
        import urllib.request
        import archetypes
        import motion_spec
        import native_chart_kit
        import patch_deck
        import preview_studio
        import template_bind
        from lxml import etree
        from retrofit import spec_fixups

        tmp = os.path.join(self.root, "audit25")
        os.makedirs(tmp, exist_ok=True)
        skill_root = os.path.dirname(_HERE)
        theme, _ = build_deck.resolve_theme("swiss-modern", skill_root)

        # 1) native_chart_kit: hbar 轴标不颠倒 + "+" 数值格式零值保留前缀后缀
        self.assertEqual(
            native_chart_kit._excel_num_format("${:+.1f}%", "", [1.2, -0.5, 0.0]),
            '"$"+0.0"%";"$"-0.0"%";"$"0.0"%"',
        )
        prs_ch = Presentation()
        prs_ch.slide_width = Pt(960)
        prs_ch.slide_height = Pt(540)
        sl_ch = prs_ch.slides.add_slide(prs_ch.slide_layouts[6])
        ch_sh = native_chart_kit.add_native_chart(
            sl_ch, (48, 128, 600, 320),
            {"type": "hbar", "categories": ["A", "B"], "series": [{"name": "S", "values": [10, 20]}],
             "x_label": "收入(亿元)", "y_label": "区域"},
            theme,
        )
        self.assertEqual(ch_sh.chart.category_axis.axis_title.text_frame.text, "区域")
        self.assertEqual(ch_sh.chart.value_axis.axis_title.text_frame.text, "收入(亿元)")

        # 2) archetypes: kpis 自定义 accent / closing flip / compare <2 heads / timeline 1 项 / bullets 冒号拆分 / table 双注
        brief_arch = {
            "theme": "academic-green",
            "pages": [
                {"archetype": "kpis", "title": "KPI", "items": [{"value": "99%", "label": "达标", "accent": "#D97706"}]},
                {"archetype": "compare", "title": "单列对比", "heads": ["仅一列"], "rows": [{"label": "指标", "a": "1", "b": "2"}]},
                {"archetype": "timeline", "title": "单节点", "items": [{"when": "2026", "what": "上线"}]},
                {"archetype": "bullets", "title": "自动拆标题", "items": ["核心结论：必须保留冒号前作为标题"]},
                {"archetype": "table", "title": "双注释表格", "headers": ["项", "值"], "rows": [["A", "1"]], "caption": "注：表底说明", "takeaway": "关键洞察结论"},
                {"archetype": "closing", "title": "致谢", "flip": True},
            ],
        }
        bp = os.path.join(tmp, "arch.json")
        op = os.path.join(tmp, "arch.pptx")
        with open(bp, "w", encoding="utf-8") as fh:
            json.dump(brief_arch, fh, ensure_ascii=False)
        build_deck.build(bp, op)
        prs_a = Presentation(op)
        # table 页同时包含 caption 与 takeaway
        tbl_texts = " ".join(sh.text_frame.text for sh in prs_a.slides[4].shapes if sh.has_text_frame)
        self.assertIn("表底说明", tbl_texts)
        self.assertIn("关键洞察结论", tbl_texts)
        # closing(flip=True) 左侧书脊应翻转至右侧 (> 480pt)
        spine = next(sh for sh in prs_a.slides[5].shapes if sh.name == "a_block")
        self.assertGreater(spine.left.pt, 480.0)

        # 3) template_bind: 清除 mc:AlternateContent 内 p:transition + 多缺失图片唯一 c_fig2_ph
        prs_tb = Presentation()
        sl_tb = prs_tb.slides.add_slide(prs_tb.slide_layouts[6])
        sl_tb._element.append(etree.fromstring(
            '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            '<mc:Choice Requires="p159"><p:transition><p:fade/></p:transition></mc:Choice>'
            '</mc:AlternateContent>'
        ))
        template_bind._strip_slide_timing_and_transition(sl_tb._element)
        self.assertIsNone(sl_tb._element.find(".//" + qn("p:transition")))

        # 4) patch_deck: 同段二次跨 run 替换 + replace_table 换行 + replace_image 裁切 srcRect
        prs_pd = Presentation()
        prs_pd.slide_width = Pt(960)
        prs_pd.slide_height = Pt(540)
        sl_pd = prs_pd.slides.add_slide(prs_pd.slide_layouts[6])
        tb = sl_pd.shapes.add_textbox(Pt(40), Pt(40), Pt(400), Pt(60))
        tb.name = "b_multi"
        p0 = tb.text_frame.paragraphs[0]
        r1 = p0.add_run(); r1.text = "foo "
        r2 = p0.add_run(); r2.text = "bar and foo "
        r3 = p0.add_run(); r3.text = "bar"
        tbl = sl_pd.shapes.add_table(2, 1, Pt(40), Pt(120), Pt(300), Pt(100))
        tbl.name = "c_tbl"
        tall_img = os.path.join(tmp, "tall.jpg")
        Image.new("RGB", (200, 600), (40, 120, 200)).save(tall_img)
        pic = sl_pd.shapes.add_picture(tall_img, Pt(400), Pt(120), Pt(300), Pt(100))
        pic.name = "c_pic"
        pd_in = os.path.join(tmp, "pd_in.pptx")
        pd_out = os.path.join(tmp, "pd_out.pptx")
        prs_pd.save(pd_in)
        ops_p = os.path.join(tmp, "pd_ops.json")
        with open(ops_p, "w", encoding="utf-8") as fh:
            json.dump({"patches": [{
                "page": 1,
                "replace_text": [{"shape": "b_multi", "match": "foo bar", "text": "OK"}],
                "replace_table": [{"shape": "c_tbl", "cells": [[0, 0, "Header"], [1, 0, "Line1\nLine2"]]}],
                "replace_image": [{"shape": "c_pic", "path": tall_img}],
            }]}, fh)
        patch_deck.patch_deck(pd_in, pd_out, ops_path=ops_p)
        prs_pd2 = Presentation(pd_out)
        s_pd2 = prs_pd2.slides[0]
        tb2 = next(sh for sh in s_pd2.shapes if sh.name == "b_multi")
        self.assertEqual(tb2.text_frame.paragraphs[0].text, "OK and OK")
        tbl2 = next(sh for sh in s_pd2.shapes if sh.name == "c_tbl").table
        self.assertEqual(len(tbl2.cell(1, 0).text_frame.paragraphs), 2)
        pic2 = next(sh for sh in s_pd2.shapes if sh.name == "c_pic")
        sr = pic2._element.find(".//" + qn("a:srcRect"))
        self.assertIsNotNone(sr)
        self.assertGreater(int(sr.get("t", "0")) + int(sr.get("b", "0")), 0)

        # 5) motion_spec gesture_budget 优先级 + spec_fixups.soften 清空 gesture/from
        ch_cfg = {
            "profiles": {"restrained": {"gesture_budget": 2}},
            "motion_budget_per_page": {"restrained": 6},
        }
        self.assertEqual(motion_spec._budget_for(ch_cfg, {"__names__": ["restrained"]}), 2)
        eff_s = {"shape": "r_c0", "family": "rise", "effect": "RiseSmall", "effectId": 34, "gesture": True, "from": "bottom"}
        spec_fixups.soften(eff_s)
        self.assertEqual(eff_s["family"], "fade")
        self.assertFalse(eff_s["gesture"])
        self.assertIsNone(eff_s["from"])

        # 6) preview_studio: SVG CSP 沙箱头、nosniff、默认端口跨端口 Origin 403 与非 dict JSON 400
        st_dir = os.path.join(tmp, "st25")
        os.makedirs(st_dir, exist_ok=True)
        bp_st = os.path.join(st_dir, "brief.json")
        with open(bp_st, "w", encoding="utf-8") as fh:
            json.dump({"theme": "swiss-modern", "pages": [
                {"archetype": "svg", "title": "SVG", "svg_file": os.path.join(skill_root, "assets", "sample_arch.svg")},
            ]}, fh)
        ctx = preview_studio.StudioContext(bp_st, st_dir)
        srv = preview_studio.create_server(ctx, host="127.0.0.1", port=0)
        port = srv.server_address[1]
        th = threading.Thread(target=srv.serve_forever, daemon=True)
        th.start()
        try:
            with urllib.request.urlopen(f"http://127.0.0.1:{port}/api/slide/1/svg", timeout=5) as r:
                self.assertIn("sandbox", r.headers.get("Content-Security-Policy", ""))
                self.assertEqual(r.headers.get("X-Content-Type-Options"), "nosniff")
            req_port = urllib.request.Request(
                f"http://127.0.0.1:{port}/api/slide/1",
                data=b'{"page":{"archetype":"cover","title":"X"}}',
                headers={"Content-Type": "application/json", "Origin": "http://127.0.0.1"},
                method="POST",
            )
            with self.assertRaises(urllib.error.HTTPError) as cm_p:
                urllib.request.urlopen(req_port, timeout=5)
            self.assertEqual(cm_p.exception.code, 403)
            req_arr = urllib.request.Request(
                f"http://127.0.0.1:{port}/api/slide/1",
                data=b'[1, 2, 3]',
                headers={"Content-Type": "application/json", "X-Studio-Token": ctx.auth_token},
                method="POST",
            )
            with self.assertRaises(urllib.error.HTTPError) as cm_a:
                urllib.request.urlopen(req_arr, timeout=5)
            self.assertEqual(cm_a.exception.code, 400)
        finally:
            srv.shutdown()
            srv.server_close()

    def test_26_audit_security_p2_and_docs_consistency(self):
        """审计回归 6（安全/P2/文档）：SSRF/路径穿越、大纲桶合并、deckkit runs 缩放、音频唯一 URI、单次烘焙、自然排序、索引同步与文档去硬编码。"""
        import wave
        import deckkit
        import ingest_source
        import narration_sync
        import photo_kit
        import render_qa
        import template_probe

        tmp = os.path.join(self.root, "audit26")
        os.makedirs(tmp, exist_ok=True)
        skill_root = os.path.dirname(_HERE)
        theme, _ = build_deck.resolve_theme("swiss-modern", skill_root)

        # 1) ingest_source SSRF + Markdown 路径穿越 + generate_outline 连续桶合并保留表格
        for bad_url in ("http://127.0.0.1/x", "http://169.254.169.254/latest/meta-data/", "file:///etc/passwd"):
            with self.assertRaises((ValueError, RuntimeError)):
                ingest_source._assert_safe_public_url(bad_url)
        secret_img = os.path.join(tmp, "secret.png")
        im_s = Image.new("RGB", (260, 260), (200, 10, 10))
        for k in range(0, 260, 2):
            im_s.putpixel((k, k), (10, 220, 40))
        im_s.save(secret_img)
        sub = os.path.join(tmp, "sub")
        os.makedirs(sub, exist_ok=True)
        md_leak = os.path.join(sub, "leak.md")
        with open(md_leak, "w", encoding="utf-8") as fh:
            fh.write("# Leak\n\n![x](../secret.png)\n")
        self.assertEqual(ingest_source._ingest_markdown_or_text(md_leak, min_px=50)["images"], [])
        md_multi = os.path.join(sub, "multi.md")
        lines = ["# Report\n"]
        for i in range(1, 10):
            lines.append(f"\n## Sec {i}\n- 指标 {i}: {i*10}%\n")
            if i == 4:
                lines.append("\n| A | B |\n|---|---|\n| X | 42 |\n")
        with open(md_multi, "w", encoding="utf-8") as fh:
            fh.write("\n".join(lines))
        ing_out = os.path.join(tmp, "ing_out")
        self.assertEqual(ingest_source.main(["--input", md_multi, "--out", ing_out, "--outline", "--target-pages", "5"]), 0)
        with open(os.path.join(ing_out, "source", "design_spec.md"), "r", encoding="utf-8") as fh:
            spec_txt = fh.read()
        self.assertIn("Sec 4", spec_txt)

        # 2) deckkit Para(runs=...) 高度估算、大写 align/anchor、显式 run 字号跟随 fit 缩小
        prs_d = Presentation()
        prs_d.slide_width = deckkit.pt(960)
        prs_d.slide_height = deckkit.pt(540)
        sl_d = prs_d.slides.add_slide(prs_d.slide_layouts[6])
        p_runs = [deckkit.Para(runs=[{"text": "显式大字号长文本缩放测试" * 8, "size": 24}])]
        self.assertGreater(deckkit.estimate_height(p_runs, 200, 14), 40)
        tb = deckkit.add_text(sl_d, (20, 20, 180, 60), p_runs, theme, size=18, align="CENTER", anchor="MIDDLE", margin=(8, 8, 8, 8), fit=True)
        self.assertLess(tb.text_frame.paragraphs[0].runs[0].font.size.pt, 24.0)

        # 3) narration_sync 同页多次嵌入分配唯一 media PackURI
        wav1 = os.path.join(tmp, "p1.wav")
        with wave.open(wav1, "wb") as wf:
            wf.setnchannels(1); wf.setsampwidth(2); wf.setframerate(8000); wf.writeframes(b"\x00\x00" * 1600)
        prs_n = Presentation()
        sl_n = prs_n.slides.add_slide(prs_n.slide_layouts[6])
        narration_sync._embed_slide_audio_ooxml(sl_n, wav1, 1)
        narration_sync._embed_slide_audio_ooxml(sl_n, wav1, 1)
        uris = {str(r.target_part.partname) for r in sl_n.part.rels.values() if "narration_p01" in str(r.target_part.partname)}
        self.assertEqual(len(uris), 2)

        # 4) photo_kit prepare_native_bg 单次编码无冗余缓存
        bg_src = os.path.join(tmp, "bg.png")
        Image.new("RGB", (320, 180), (40, 120, 200)).save(bg_src)
        pcache = os.path.join(tmp, "pcache")
        out_bg = photo_kit.prepare_native_bg(bg_src, 960, 540, {}, theme, pcache, overlay_mode="full")
        self.assertTrue(out_bg and os.path.isfile(out_bg))
        self.assertEqual(len([f for f in os.listdir(pcache) if f.endswith(".jpg")]), 1)

        # 5) render_qa 自然数字排序（slide-99 < slide-100）
        bdir, adir = os.path.join(tmp, "qb"), os.path.join(tmp, "qa")
        os.makedirs(bdir); os.makedirs(adir)
        for n in (1, 2, 10, 99, 100):
            Image.new("RGB", (24, 14), (n, 50, 100)).save(os.path.join(bdir, f"slide-{n:02d}.png"))
            Image.new("RGB", (24, 14), (n, 50, 100)).save(os.path.join(adir, f"slide-{n:02d}.png"))
        res_qa, ok_qa = render_qa.compare(bdir, adir)
        self.assertTrue(ok_qa)
        self.assertEqual([r["page"] for r in res_qa], ["slide-01.png", "slide-02.png", "slide-10.png", "slide-99.png", "slide-100.png"])

        # 6) template_index 空 --set-slide 抛 ValueError + 同步 catalog.json
        thome = os.path.join(tmp, "thome")
        tdir = os.path.join(thome, "library", "demo_tpl")
        os.makedirs(tdir)
        idx_p = os.path.join(tdir, "template_index.json")
        cat_p = os.path.join(thome, "catalog.json")
        with open(idx_p, "w", encoding="utf-8") as fh:
            json.dump({"templateId": "demo_tpl", "slides": [{"slide": 1, "kind": "cover", "isAuxiliary": False}]}, fh)
        with open(cat_p, "w", encoding="utf-8") as fh:
            json.dump({"formatVersion": 1, "templates": {"demo_tpl": {"reviewed": False}}}, fh)
        with self.assertRaises(ValueError):
            template_index.patch_index_review(idx_p, slide_overrides=["1="])
        template_index.patch_index_review(idx_p, slide_overrides=["1=cover"], mark_reviewed=True)
        with open(cat_p, "r", encoding="utf-8") as fh:
            self.assertTrue(json.load(fh)["templates"]["demo_tpl"]["reviewed"])

        # 7) template_probe 单次打开派生主题 + 文档无硬编码用户路径 + 动效预设无禁用 Float(30)
        tp_pptx = os.path.join(tmp, "tp.pptx")
        prs_tp = Presentation()
        prs_tp.slides.add_slide(prs_tp.slide_layouts[6])
        prs_tp.save(tp_pptx)
        self.assertEqual(template_probe.derive(tp_pptx)["schema"], 2)
        for doc_rel in (
            "SKILL.md",
            os.path.join("references", "morph.md"),
            os.path.join("references", "template-planb.md"),
            os.path.join("references", "motion-and-qa.md"),
            os.path.join("scripts", "retrofit", "README.md"),
        ):
            with open(os.path.join(skill_root, doc_rel), "r", encoding="utf-8") as fh:
                doc_txt = fh.read()
            self.assertNotRegex(doc_txt, r"(?i)[A-Z]:\\Users\\[^\\\s\"'`<>]+")
        for prof_name in ("restrained.json", "energetic.json"):
            with open(os.path.join(skill_root, "assets", "motion", prof_name), "r", encoding="utf-8") as fh:
                prof = json.load(fh)
            self.assertFalse(any(r.get("id") == 30 for r in prof["roles"].values()))

    def test_27_reject_single_slide_and_unauthorized_copy_templates(self):
        """模板准入硬拦截：1 页模板或含 UNAUTHORIZED COPY / This file was copied without permission 提示页一律拒收。"""
        from template_providers.base import assert_editable_pptx, file_sha256

        # 1) 构造 1 页可编辑 PPTX（即使含有效文本框也必须拒收）
        one_slide_pptx = os.path.join(self.root, "one_slide.pptx")
        prs1 = Presentation()
        prs1.slide_width = Pt(960)
        prs1.slide_height = Pt(540)
        s1 = prs1.slides.add_slide(prs1.slide_layouts[6])
        tb1 = s1.shapes.add_textbox(Pt(60), Pt(80), Pt(600), Pt(120))
        tb1.text_frame.text = "Single Slide Cover"
        prs1.save(one_slide_pptx)

        rep1 = quick_check_editable_pptx(one_slide_pptx)
        self.assertFalse(rep1["isEditable"])
        self.assertEqual(rep1["totalSlides"], 1)
        self.assertFalse(rep1["hasUnauthorizedNotice"])
        self.assertIn("1 页", rep1["reason"])
        with self.assertRaises(NonEditableTemplateError):
            assert_editable_pptx(one_slide_pptx, label="one_slide")

        # 2) 构造 2 页模板，第 2 页含跨 run 拆分的 UNAUTHORIZED COPY 提示
        unauth_pptx = os.path.join(self.root, "unauth_copy.pptx")
        prs2 = Presentation()
        prs2.slide_width = Pt(960)
        prs2.slide_height = Pt(540)
        sa = prs2.slides.add_slide(prs2.slide_layouts[6])
        sa.shapes.add_textbox(Pt(60), Pt(80), Pt(600), Pt(80)).text_frame.text = "Normal Cover Slide"
        sb = prs2.slides.add_slide(prs2.slide_layouts[6])
        tbu = sb.shapes.add_textbox(Pt(60), Pt(80), Pt(700), Pt(160))
        p_u = tbu.text_frame.paragraphs[0]
        r_a = p_u.add_run()
        r_a.text = "Unauth"
        r_b = p_u.add_run()
        r_b.text = "orized   Copy"
        prs2.save(unauth_pptx)

        rep2 = quick_check_editable_pptx(unauth_pptx)
        self.assertFalse(rep2["isEditable"])
        self.assertTrue(rep2["hasUnauthorizedNotice"])
        self.assertEqual(rep2["unauthorizedNoticeSlides"], [2])

        # 3) 构造 2 页模板，第 1 页 GroupShape 内含 "This file was copied without permission"
        perm_pptx = os.path.join(self.root, "copied_without_permission.pptx")
        prs3 = Presentation()
        prs3.slide_width = Pt(960)
        prs3.slide_height = Pt(540)
        sc = prs3.slides.add_slide(prs3.slide_layouts[6])
        grp = sc.shapes.add_group_shape()
        grp.shapes.add_textbox(Pt(40), Pt(60), Pt(700), Pt(120)).text_frame.text = (
            "Notice:\nThis file was copied   without permission."
        )
        sd = prs3.slides.add_slide(prs3.slide_layouts[6])
        sd.shapes.add_textbox(Pt(60), Pt(80), Pt(600), Pt(80)).text_frame.text = "Second Slide"
        prs3.save(perm_pptx)

        rep3 = quick_check_editable_pptx(perm_pptx)
        self.assertFalse(rep3["isEditable"])
        self.assertTrue(rep3["hasUnauthorizedNotice"])
        self.assertEqual(rep3["unauthorizedNoticeSlides"], [1])

        # 4) 验证 import 与 fetch 均拒收且干净回滚，不在 library/ 或 catalog.json 留残留
        cand_json = os.path.join(self.root, "bad_candidates.json")
        with open(cand_json, "w", encoding="utf-8") as fh:
            json.dump({
                "candidates": [
                    {
                        "pick": 1,
                        "template_id": "bad_fetch_one",
                        "provider": "local",
                        "slug": "bad-one",
                        "title": "One Slide Bad",
                        "local_path": one_slide_pptx,
                    },
                    {
                        "pick": 2,
                        "template_id": "bad_fetch_unauth",
                        "provider": "local",
                        "slug": "bad-unauth",
                        "title": "Unauthorized Copy Bad",
                        "local_path": unauth_pptx,
                    },
                    {
                        "pick": 3,
                        "template_id": "bad_fetch_perm",
                        "provider": "local",
                        "slug": "bad-perm",
                        "title": "Copied Without Permission Bad",
                        "local_path": perm_pptx,
                    },
                ]
            }, fh, ensure_ascii=False)

        for idx_pick, tid in ((1, "bad_fetch_one"), (2, "bad_fetch_unauth"), (3, "bad_fetch_perm")):
            rc_f = template_hub.main([
                "--template-home", self.home,
                "fetch", "--from-search", cand_json, "--pick", str(idx_pick), "--skip-render",
            ])
            self.assertEqual(rc_f, 1)
            self.assertFalse(os.path.exists(os.path.join(self.home, "library", tid)))

        for bad_file, imp_name in (
            (one_slide_pptx, "bad_imp_one"),
            (unauth_pptx, "bad_imp_unauth"),
            (perm_pptx, "bad_imp_perm"),
        ):
            rc_i = template_hub.main([
                "--template-home", self.home,
                "import", "--file", bad_file, "--name", imp_name, "--skip-render",
            ])
            self.assertEqual(rc_i, 1)
            self.assertFalse(os.path.exists(os.path.join(self.home, "library", imp_name)))

        # 5) local Provider 扫描 --local-dir 与历史库时自动跳过 1 页与未授权提示模板
        mount_dir = os.path.join(self.root, "mount_bad_rules")
        os.makedirs(mount_dir, exist_ok=True)
        for src_f, dst_name in (
            (one_slide_pptx, "one_slide.pptx"),
            (unauth_pptx, "unauth.pptx"),
            (perm_pptx, "perm.pptx"),
            (self.tpl_pptx, "good_multi.pptx"),
        ):
            with open(src_f, "rb") as rf, open(os.path.join(mount_dir, dst_name), "wb") as wf:
                wf.write(rf.read())
        hits = LocalTemplateProvider().search(
            "", limit=10, cache_dir=os.path.join(self.root, "c27"),
            template_home=os.path.join(self.root, "empty_h27"), local_dir=mount_dir,
        )
        self.assertEqual([c.template_id for c in hits], ["local_good_multi"])

        # 6) 即便手动写入 library 且附带旧版缺失 hasUnauthorizedNotice 字段的索引，template_bind 仍强制复检并拒收
        stale_dir = os.path.join(self.home, "library", "stale_unauth")
        os.makedirs(stale_dir, exist_ok=True)
        stale_pptx = os.path.join(stale_dir, "template.pptx")
        with open(unauth_pptx, "rb") as rf, open(stale_pptx, "wb") as wf:
            wf.write(rf.read())
        with open(os.path.join(stale_dir, "meta.json"), "w", encoding="utf-8") as fh:
            json.dump({"templateId": "stale_unauth", "sha256": file_sha256(stale_pptx)}, fh)
        with open(os.path.join(stale_dir, "template_index.json"), "w", encoding="utf-8") as fh:
            json.dump({
                "formatVersion": 2,
                "isFlattenedTemplate": False,
                "editableSlideCount": 2,
                "editableRatio": 1.0,
                "slides": [{"slide": 1}, {"slide": 2}],
            }, fh)
        with open(os.path.join(stale_dir, "theme.json"), "w", encoding="utf-8") as fh:
            json.dump(template_probe.derive(stale_pptx), fh)

        brief27 = os.path.join(self.root, "brief27.json")
        with open(brief27, "w", encoding="utf-8") as fh:
            json.dump({"pages": [{"archetype": "cover", "title": "测试"}]}, fh, ensure_ascii=False)
        with self.assertRaises(NonEditableTemplateError):
            template_index.index_template_dir(stale_dir, template_id="stale_unauth", skip_render=True)
        with self.assertRaises(NonEditableTemplateError):
            template_bind.build_hybrid(
                brief27, os.path.join(self.root, "out27", "deck.pptx"),
                template_id="stale_unauth", template_home=self.home,
            )


if __name__ == "__main__":
    unittest.main(verbosity=2)
