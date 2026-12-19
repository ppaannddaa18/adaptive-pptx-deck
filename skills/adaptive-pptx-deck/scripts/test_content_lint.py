#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""内容与逻辑质量门禁（brief_lint / 样稿 / 标题自适应 / emphasis 版式）离线回归测试。"""
from __future__ import annotations

import contextlib
import io
import json
import os
import sys
import tempfile
import unittest

from pptx import Presentation

_HERE = os.path.dirname(os.path.abspath(__file__))
_SKILL_ROOT = os.path.dirname(_HERE)
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

import brief_lint  # noqa: E402
import build_deck  # noqa: E402
import deckkit  # noqa: E402
import guide  # noqa: E402
import ingest_source  # noqa: E402
import inspect_deck  # noqa: E402
import template_bind  # noqa: E402
import template_index  # noqa: E402


class TestContentLintAndCraft(unittest.TestCase):
    def setUp(self):
        self._td = tempfile.TemporaryDirectory(prefix="test-content-lint-")
        self.root = self._td.name

    def tearDown(self):
        self._td.cleanup()

    def test_01_action_vs_topic_title(self):
        bad_brief = {
            "data_mode": "illustrative",
            "pages": [
                {"archetype": "cover", "title": "季度复盘"},
                {"archetype": "section", "number": "01", "title": "市场分析"},
                {"archetype": "agenda", "title": "议程概览", "items": [{"title": "现状", "sub": "背景"}]},
                {"archetype": "bullets", "title": "市场分析", "items": [{"h": "需求疲软", "t": "华东区订单下滑 12%。"}]},
                {"archetype": "steps", "title": "落地保障与分工机制", "steps": [{"h": "每周复盘", "t": "周三锁单。"}]},
                {"archetype": "kpis", "title": "四个数字先看结论", "items": [{"label": "ROE", "value": "9.6", "unit": "%"}]},
                {"archetype": "compare", "title": "两条修复路径怎么选", "heads": ["A", "B"], "rows": [{"label": "成本", "a": "低", "b": "高"}]},
                {"archetype": "bullets", "title": "Market Analysis", "items": ["Revenue slowed in Q3."]},
                {"archetype": "bullets", "title": "市场占比分析", "items": ["华东份额平稳。"]},
                {"archetype": "bullets", "title": "品牌触达策略", "items": ["线下门店为主。"]},
                {"archetype": "compare", "title": "竞品对比", "heads": ["A", "B"], "rows": [{"label": "价格", "a": "高", "b": "低"}]},
                {"archetype": "closing", "title": "总结回顾", "lines": ["下季度用现金流验收"]},
            ],
        }
        rep = brief_lint.lint_brief(bad_brief)
        topic_pages = sorted(it["page"] for it in rep["issues"] if it["code"] == "TOPIC_TITLE_ONLY")
        # 封面/章节/目录/尾页豁免；p4..p11 全中（含曾误逃逸的 市场占比分析 / 品牌触达策略 / 竞品对比）
        self.assertEqual(topic_pages, [4, 5, 6, 7, 8, 9, 10, 11])

        good_brief = {
            "data_mode": "illustrative",
            "pages": [
                {"archetype": "bullets", "title": "净利率回落贡献了七成 ROE 降幅，需先控盘提毛利", "items": [{"h": "价差承压", "t": "上游涨价未传导。"}]},
                {"archetype": "bignumber", "title": "原料价差收窄贡献了 72% 的毛利降幅", "value": "72", "unit": "%", "label": "占比"},
                {"archetype": "bullets", "title": "Direct enterprise sales drive 74% of annual revenue", "items": ["Partner tier grew 18%."]},
            ],
        }
        rep_ok = brief_lint.lint_brief(good_brief)
        self.assertEqual(rep_ok["failed"], 0, rep_ok["issues"])

    def test_02_buzzwords_cliches_and_allow_terms(self):
        brief = {
            "data_mode": "illustrative",
            "pages": [
                {
                    "archetype": "bullets",
                    "title": "用周度毛利红线锁死执行偏差",
                    "items": [
                        {"h": "多维赋能一线团队", "t": "通过抓手形成价值闭环，实现全方位提升与协同增效。"},
                        {"h": "不是降本，而是重构底层逻辑", "t": "It's not a cost issue, it's a growth shift."},
                    ],
                }
            ],
        }
        rep = brief_lint.lint_brief(brief)
        codes = {it["code"] for it in rep["issues"]}
        self.assertIn("BUZZWORD_HIT", codes)
        self.assertIn("CLICHE_CONTRAST", codes)

        # allow_terms 放行真实行业术语（如 "闭环控制"）
        domain_brief = {
            "data_mode": "illustrative",
            "pages": [
                {
                    "archetype": "bullets",
                    "title": "PID 闭环控制将产线温漂压回 0.2℃ 以内",
                    "items": [{"h": "传感器采样", "t": "闭环控制回路每 50ms 校准一次加热功率。"}],
                }
            ],
        }
        rep_blocked = brief_lint.lint_brief(domain_brief)
        self.assertGreater(rep_blocked["failed"], 0)
        rep_allowed = brief_lint.lint_brief(domain_brief, allow_terms=["闭环控制"])
        self.assertEqual(rep_allowed["failed"], 0, rep_allowed["issues"])

    def test_03_homogeneous_length_and_parallel_heads(self):
        uniform_brief = {
            "data_mode": "illustrative",
            "pages": [
                {
                    "archetype": "process",
                    "title": "先锁原料价差和清库回款，再把产线切向高毛利型号",
                    "steps": [
                        {"h": "阶段锁价", "t": "对核心原料做九十天滚动锁价，收敛单季价差波动幅度。"},
                        {"h": "库存出清", "t": "把华北与华南仓周转天数压回四十五天内，释放占用现金。"},
                        {"h": "结构上移", "t": "产线排程向高毛利型号倾斜，目标占比突破四成八以上。"},
                    ],
                }
            ],
        }
        rep = brief_lint.lint_brief(uniform_brief)
        warn_codes = {it["code"] for it in rep["issues"] if it["severity"] == "WARN"}
        self.assertIn("HOMOGENEOUS_LENGTH", warn_codes)
        self.assertIn("PARALLEL_HEADS", warn_codes)
        self.assertTrue(rep["ok"])  # 非 strict 模式 WARN 不阻断

        rep_strict = brief_lint.lint_brief(uniform_brief, strict=True)
        self.assertFalse(rep_strict["ok"])

        # 打破齐平并加 emphasis 后清空 WARN
        varied_brief = {
            "data_mode": "illustrative",
            "pages": [
                {
                    "archetype": "process",
                    "title": "先锁原料价差和清库回款，再把产线切向高毛利型号",
                    "steps": [
                        {"h": "90 天原料滚动锁价", "t": "对前三类核心原料锁定单季成本上限，先止住终端毛利继续被上游吃掉，是利润止血的前提。", "emphasis": True},
                        {"h": "华北仓压库至 45 天内", "t": "超 60 天库龄批次启动调拨与折价出清。"},
                        {"h": "高毛利排程扩产", "t": "目标占比冲至 48%。"},
                    ],
                }
            ],
        }
        rep_varied = brief_lint.lint_brief(varied_brief, strict=True)
        self.assertTrue(rep_varied["ok"], rep_varied["issues"])

    def test_04_data_provenance_and_placeholders(self):
        src_dir = os.path.join(self.root, "proj", "source")
        os.makedirs(src_dir, exist_ok=True)
        facts_path = os.path.join(src_dir, "data_facts.json")
        with open(facts_path, "w", encoding="utf-8") as fh:
            json.dump({
                "formatVersion": 1,
                "metrics": [
                    {"id": "F001", "value": "9.6", "unit": "%", "raw": "9.6%", "context": "2026 年 ROE 降至 9.6%"},
                    {"id": "F002", "value": "71.8", "unit": "%", "raw": "71.8%", "context": "价差贡献 71.8% 降幅"},
                ],
                "tables": [
                    {"id": "T01", "headers": ["季度", "营收"], "rows": [["Q1", "12.4"], ["Q2", "15.8"]]},
                ],
                "sections": [],
            }, fh, ensure_ascii=False)

        brief_path = os.path.join(self.root, "proj", "brief.json")
        sourced_ok = {
            "charts": {
                "rev": {"type": "bar", "categories": ["Q1", "Q2"], "series": [{"name": "营收", "values": [12.4, 15.8]}]}
            },
            "pages": [
                {"archetype": "kpis", "title": "ROE 降至 9.6%，盈利能力明显承压",
                 "items": [{"label": "ROE", "value": "9.6", "unit": "%"}]},
                {"archetype": "bignumber", "title": "价差收窄贡献了 72% 的毛利降幅",
                 "value": "72", "unit": "%", "label": "价差贡献"},
                {"archetype": "split", "title": "前两季营收从 12.4 亿增至 15.8 亿",
                 "chart": "rev", "body": "Q2 单季环比提升明显。"},
            ],
        }
        with open(brief_path, "w", encoding="utf-8") as fh:
            json.dump(sourced_ok, fh, ensure_ascii=False)
        rep_ok = brief_lint.lint_brief(brief_path)
        self.assertEqual(rep_ok["failed"], 0, rep_ok["issues"])

        # 回归：0/1 在台账里绝不能误放行任意幻觉数字
        self.assertFalse(brief_lint._number_in_facts(50.0, {0.0}))
        self.assertFalse(brief_lint._number_in_facts(96.0, {1.0}))
        self.assertTrue(brief_lint._number_in_facts(72.0, {71.8}))
        self.assertTrue(brief_lint._number_in_facts(72.0, {0.72}))
        self.assertTrue(brief_lint._number_in_facts(1.45, {14500.0}))

        # 编造数字 88.5% 及同段两个虚构数字、以及非法 fact_refs 必须全部拦截
        hallucinated = {
            "pages": [
                {"archetype": "kpis", "title": "ROE 降至 9.6%，但毛利飙升至 88.5%",
                 "fact_refs": ["F001", "F999"],
                 "items": [
                     {"label": "ROE", "value": "9.6", "unit": "%"},
                     {"label": "虚构毛利", "value": "88.5", "unit": "%"},
                 ]},
                {"archetype": "bullets", "title": "区域扩产带来额外 66 亿元收入与 44% 净利提升",
                 "items": [{"h": "双指标虚构", "t": "预计明年增收 66亿元 且净利率飙升至 44%。"}]},
            ],
        }
        rep_bad = brief_lint.lint_brief(hallucinated, facts_path=facts_path)
        self.assertTrue(any(it["code"] == "UNVERIFIED_NUMBER" for it in rep_bad["issues"]), rep_bad["issues"])
        self.assertTrue(any(it["code"] == "INVALID_FACT_REF" for it in rep_bad["issues"]), rep_bad["issues"])
        p2_unv = [it for it in rep_bad["issues"] if it["page"] == 2 and it["field"] == "items[0].t" and it["code"] == "UNVERIFIED_NUMBER"]
        self.assertEqual(len(p2_unv), 2, f"同段两个未溯源数字必须全部报出: {p2_unv}")

        # 声明 data_mode=illustrative 豁免 UNVERIFIED_NUMBER，但未在脚注披露时给 ILLUSTRATIVE_UNDISCLOSED 告警
        ill_nodisc = {
            "data_mode": "illustrative",
            "pages": [
                {"archetype": "kpis", "title": "ROE 降至 9.6%，盈利能力承压",
                 "items": [{"label": "虚构毛利", "value": "88.5", "unit": "%"}]},
            ],
        }
        rep_ill_nd = brief_lint.lint_brief(ill_nodisc, facts_path=facts_path)
        self.assertEqual(rep_ill_nd["failed"], 0, rep_ill_nd["issues"])
        self.assertTrue(any(it["code"] == "ILLUSTRATIVE_UNDISCLOSED" for it in rep_ill_nd["issues"]))

        ill_nodisc["pages"][0]["footnote"] = "口径：演示假设测算"
        rep_ill_ok = brief_lint.lint_brief(ill_nodisc, facts_path=facts_path)
        self.assertEqual(rep_ill_ok["failed"], 0)
        self.assertEqual(rep_ill_ok["warned"], 0, rep_ill_ok["issues"])

        # 无 facts 且 meta.subject 含"数据分析"也不应静默豁免 UNSOURCED_DATA_SLIDE
        no_src = {
            "meta": {"subject": "季度数据分析报告"},
            "pages": [
                {"archetype": "kpis", "title": "核心转化率提升至 35%",
                 "items": [{"label": "转化率", "value": "35", "unit": "%"}]},
            ],
        }
        rep_nosrc = brief_lint.lint_brief(no_src)
        self.assertTrue(any(it["code"] == "UNSOURCED_DATA_SLIDE" for it in rep_nosrc["issues"]), rep_nosrc["issues"])

        # guide.py init 骨架必须被 PLACEHOLDER_TEXT 拦住；--no-data 不含数值页
        init_dir = os.path.join(self.root, "init_nodata")
        self.assertEqual(guide.main(["init", "--out", init_dir, "--pages", "6", "--no-data", "--yes"]), 0)
        with open(os.path.join(init_dir, "brief.json"), "r", encoding="utf-8") as fh:
            b_nd = json.load(fh)
        archs = {p["archetype"] for p in b_nd["pages"]}
        self.assertTrue(archs.isdisjoint({"kpis", "bignumber", "table"}))
        rep_init = brief_lint.lint_brief(os.path.join(init_dir, "brief.json"))
        self.assertTrue(any(it["code"] == "PLACEHOLDER_TEXT" for it in rep_init["issues"]))

    def test_05_official_samples_pass_strict_and_skill_size(self):
        for fname in ("brief.sample.json", "brief.hybrid_v2.sample.json"):
            path = os.path.join(_SKILL_ROOT, "assets", fname)
            rep = brief_lint.lint_brief(path, strict=True)
            self.assertTrue(rep["ok"], f"{fname} 未通过 strict lint: {rep['issues']}")
            self.assertEqual(rep["failed"], 0)
            self.assertEqual(rep["warned"], 0)

        skill_md = os.path.join(_SKILL_ROOT, "SKILL.md")
        self.assertLess(os.path.getsize(skill_md), 24576, "SKILL.md 不得超过 24KB 完整加载上限")

    def test_06_build_deck_strict_content_and_guide_next(self):
        proj = os.path.join(self.root, "strict_proj")
        os.makedirs(proj, exist_ok=True)
        brief_path = os.path.join(proj, "brief.json")
        deck_path = os.path.join(proj, "deck.pptx")

        # 含标签式标题与黑话 -> --strict-content 阻断
        with open(brief_path, "w", encoding="utf-8") as fh:
            json.dump({
                "theme": "swiss-modern",
                "data_mode": "illustrative",
                "pages": [
                    {"archetype": "cover", "title": "测试封面"},
                    {"archetype": "bullets", "title": "市场分析", "items": [{"h": "全面赋能", "t": "以抓手打造闭环。"}]},
                ],
            }, fh, ensure_ascii=False)
        self.assertEqual(build_deck.main(["--brief", brief_path, "--out", deck_path, "--strict-content"]), 1)
        self.assertFalse(os.path.exists(deck_path))

        # guide.py next 尚未跑 lint 时先引导执行 lint
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            rc_n1 = guide.main(["next", "--out", proj])
        self.assertEqual(rc_n1, 0)
        self.assertIn("lint", buf.getvalue())

        # 跑 guide.py lint 失败 -> next 拦截返回 1
        with contextlib.redirect_stdout(io.StringIO()):
            rc_l1 = guide.main(["lint", "--out", proj])
        self.assertEqual(rc_l1, 1)
        with contextlib.redirect_stdout(io.StringIO()):
            rc_n2 = guide.main(["next", "--out", proj])
        self.assertEqual(rc_n2, 1)

        # 修复 brief 后 lint + strict-content build 均通过，并写入 contentLint
        with open(brief_path, "w", encoding="utf-8") as fh:
            json.dump({
                "theme": "swiss-modern",
                "data_mode": "illustrative",
                "pages": [
                    {"archetype": "cover", "title": "测试封面"},
                    {"archetype": "bullets", "title": "华东订单回落 12%，需优先守住现款大客户",
                     "items": [{"h": "先保回款", "t": "逾期超 15 天暂停新增授信。", "emphasis": True}]},
                ],
            }, fh, ensure_ascii=False)
        with contextlib.redirect_stdout(io.StringIO()):
            self.assertEqual(guide.main(["lint", "--out", proj]), 0)
        self.assertEqual(build_deck.main(["--brief", brief_path, "--out", deck_path, "--strict-content"]), 0)
        with open(os.path.join(proj, "build", "deck_shapes.json"), "r", encoding="utf-8") as fh:
            inv = json.load(fh)
        self.assertTrue(inv.get("contentLint", {}).get("ok"))

    def test_07_template_title_headroom_expansion_and_emphasis_layouts(self):
        # 1) 模板窄单行标题框在下方有安全净空时自动微扩适配 26 字中文 Action Title
        prs = Presentation()
        prs.slide_width = deckkit.pt(960)
        prs.slide_height = deckkit.pt(540)
        sl = prs.slides.add_slide(prs.slide_layouts[6])
        theme = build_deck.normalize_theme({})
        title_sh = deckkit.add_text(sl, (48, 30, 420, 30), "Short Title", theme, size=24, bold=True, name="Title 1")
        body_sh = deckkit.add_text(sl, (48, 120, 420, 200), "Body text", theme, size=14, name="Body 1")
        _, all_leaves = template_bind._build_shape_lookup(sl)
        headroom = template_bind._title_vertical_headroom_pt(title_sh, all_leaves, 960.0, 540.0)
        self.assertGreater(headroom, 40.0)
        long_action_title = "净利率回落贡献了七成 ROE 降幅，四季度必须先控盘提毛利再扩量"
        overflow = template_bind._fill_text_shape(
            title_sh, long_action_title, theme, is_title=True, min_pt=14.0, max_expand_pt=headroom
        )
        self.assertFalse(overflow, "有净空时中文双行 Action Title 不应触发溢出回退")
        new_bottom_pt = (title_sh.top + title_sh.height) / template_bind.PT_EMU
        body_top_pt = body_sh.top / template_bind.PT_EMU
        self.assertLess(new_bottom_pt, body_top_pt - 4.0, "扩展后的标题底边不得压到下方正文")

        # 2) 下方紧挨着正文框（无净空）时不得越界碰撞，应诚实报 overflow=True
        sl2 = prs.slides.add_slide(prs.slide_layouts[6])
        t2 = deckkit.add_text(sl2, (48, 30, 320, 26), "Short", theme, size=24, bold=True, name="Title 2")
        deckkit.add_text(sl2, (48, 60, 320, 200), "Body tight", theme, size=14, name="Body 2")
        _, leaves2 = template_bind._build_shape_lookup(sl2)
        hr2 = template_bind._title_vertical_headroom_pt(t2, leaves2, 960.0, 540.0)
        self.assertLessEqual(hr2, 2.0)
        ov2 = template_bind._fill_text_shape(
            t2, long_action_title * 2, theme, is_title=True, min_pt=14.0, max_expand_pt=hr2
        )
        self.assertTrue(ov2)

        # 2b) 居中大标题（cover/section，ty=220pt）下方空白时同样能获得下扩净空；组内子标题返回 0 防缩放变形
        sl3 = prs.slides.add_slide(prs.slide_layouts[6])
        t3 = deckkit.add_text(sl3, (80, 220, 420, 32), "Center Title", theme, size=24, bold=True, name="Center Title")
        _, leaves3 = template_bind._build_shape_lookup(sl3)
        hr3 = template_bind._title_vertical_headroom_pt(t3, leaves3, 960.0, 540.0)
        self.assertGreater(hr3, 40.0, "封面/章节居中标题下方全空时应允许扩展")
        grp = sl3.shapes.add_group_shape()
        gt = grp.shapes.add_textbox(deckkit.pt(80), deckkit.pt(40), deckkit.pt(300), deckkit.pt(30))
        gt.text_frame.text = "Grouped"
        self.assertEqual(template_bind._title_vertical_headroom_pt(gt, leaves3, 960.0, 540.0), 0.0)

        # 3) emphasis=True 在 process / bullets / steps / grid 上正常渲染且静态验收可交付
        for th_name in ("swiss-modern", "navy-gold"):
            bp = os.path.join(self.root, f"emph_{th_name}.json")
            dp = os.path.join(self.root, f"emph_{th_name}.pptx")
            with open(bp, "w", encoding="utf-8") as fh:
                json.dump({
                    "theme": th_name,
                    "data_mode": "illustrative",
                    "pages": [
                        {"archetype": "process", "title": "先锁原料价差止血，再压降周转与切换高毛利排程",
                         "steps": [
                             {"h": "90 天原料锁价", "t": "锁定核心原料成本上限止住毛利失血。", "emphasis": True},
                             {"h": "分仓压库至 45 天", "t": "折价出清超期批次。"},
                         ]},
                        {"archetype": "bullets", "title": "三项风控以原料替代配方为最高优先级",
                         "takeaway": "先守住现金流安全垫。",
                         "items": [
                             {"h": "原料涨幅超 10% 切换备选配方", "t": "触发阶梯调价防止毛利击穿。", "emphasis": True},
                             {"h": "允许销量回落 8%", "t": "考核转向毛利额。"},
                         ]},
                        {"archetype": "steps", "title": "用周度毛利红线锁死执行偏差",
                         "steps": [
                             {"h": "跌破红线自动停单", "t": "必须经经营委员会特批放行。", "emphasis": True},
                             {"h": "超 60 天库龄调拨", "t": "按周触发审批。"},
                         ]},
                        {"archetype": "grid", "title": "华北仓积压最重，是四季度去库主战场",
                         "items": [
                             {"h": "华北仓 71 天周转", "t": "比标杆慢 29 天，优先压降。", "emphasis": True},
                             {"h": "华南仓 58 天", "t": "跟进清理滞销批次。"},
                             {"h": "华东仓 42 天", "t": "维持标杆节奏。"},
                         ]},
                    ],
                }, fh, ensure_ascii=False)
            self.assertEqual(build_deck.main(["--brief", bp, "--out", dp, "--strict-content"]), 0)
            checks = inspect_deck.inspect(dp, static_only=True)
            summary = inspect_deck.summarize(checks)
            self.assertTrue(summary["deliverable"], f"{th_name} emphasis 渲染未通过静态验收: {checks}")

    def test_08_ingest_outline_splits_source_topic_and_action_title(self):
        md = os.path.join(self.root, "src.md")
        with open(md, "w", encoding="utf-8") as fh:
            fh.write("# 经营分析\n\n## 华北库存\n华北仓周转天数达 71 天，比华东慢 29 天。\n")
        out_dir = os.path.join(self.root, "ing")
        self.assertEqual(ingest_source.main(["--input", md, "--out", out_dir, "--outline"]), 0)
        with open(os.path.join(out_dir, "source", "design_spec.md"), "r", encoding="utf-8") as fh:
            txt = fh.read()
        self.assertIn("源章节主题（仅索引）", txt)
        self.assertIn("待撰 Action Title", txt)


if __name__ == "__main__":
    unittest.main(verbosity=2)
