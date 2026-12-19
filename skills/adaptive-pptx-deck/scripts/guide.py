"""新手引导：体检、源材料解析与蓝图、生成起点简报、内容门禁、跑通示例、告诉你下一步做什么。

七条命令：
  python scripts/guide.py doctor                             检查环境和依赖
  python scripts/guide.py ingest --input a.pdf --out out     解析 PDF/DOCX/PPTX/URL 为结构化源包（Step 0）
  python scripts/guide.py outline --out out                  生成逐页策略蓝图 design_spec.md
  python scripts/guide.py lint --out out                     建页前内容与逻辑体检（Action Title/反黑话/溯源）
  python scripts/guide.py demo                               用内置示例跑通全链路
  python scripts/guide.py init --yes                         生成一份可编辑的起点简报
  python scripts/guide.py next --out out                     根据已有产物提示下一步
"""
from __future__ import annotations

import argparse
import glob
import json
import os
import platform
import shutil
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)

import safeio

THEMES = ("swiss-modern", "navy-gold", "academic-green", "morandi-magazine")
MOTIONS = ("restrained", "energetic")
FORCE_DEFAULTS = False


# ---------------------------------------------------------------- helpers

def _ok(text):
    print(f"  [ok]   {text}")


def _warn(text):
    print(f"  [warn] {text}")


def _fail(text):
    print(f"  [fail] {text}")


def _ask(prompt, default, cast=str, choices=None):
    if FORCE_DEFAULTS or not sys.stdin.isatty():
        return default
    suffix = f" [{default}]"
    if choices:
        suffix = f" ({'/'.join(choices)})" + suffix
    for _ in range(3):
        try:
            raw = input(f"{prompt}{suffix}: ").strip()
        except EOFError:
            print()
            return default
        if not raw:
            return default
        try:
            value = cast(raw)
        except (TypeError, ValueError):
            print("  输入格式不对，再试一次。")
            continue
        if choices and str(value) not in choices:
            print(f"  只能是：{', '.join(choices)}")
            continue
        return value
    return default


def _quote(path):
    return f'"{path}"'


def _sibling(name):
    return os.path.join(HERE, name)


# ------------------------------------------------------- 验收结果（四态）读取
PASS, FAIL, INCOMPLETE, EXEMPT = "PASS", "FAIL", "INCOMPLETE", "EXEMPT"


def _check_status(check):
    """返回检查项状态；旧报告没有 status 字段时按 ok 兼容成 PASS/FAIL。"""
    status = check.get("status") if isinstance(check, dict) else None
    if isinstance(status, str) and status.strip():
        return status.strip().upper()
    if isinstance(check, dict) and check.get("ok") is not None:
        return PASS if check.get("ok") else FAIL
    return INCOMPLETE  # 既无 status 也无 ok：缺证据，不能当通过


def _check_totals(checks):
    """统计 (failed, incomplete, requiredMissing) 三个检查列表。"""
    failed, incomplete, required_missing = [], [], []
    for check in checks or []:
        if not isinstance(check, dict):
            continue
        status = _check_status(check)
        if status == FAIL:
            failed.append(check)
        elif status == INCOMPLETE:
            incomplete.append(check)
            if check.get("required", True):
                required_missing.append(check)
    return failed, incomplete, required_missing


def _report_count(report, key):
    """读取报告里的整数计数；bool 按 0/1 处理，其余类型视为报告畸形。"""
    value = report.get(key, 0)
    if isinstance(value, bool):
        return int(value)
    if isinstance(value, int):
        if value < 0:
            raise ValueError(f"{key} 不能为负：{value}")
        return value
    raise ValueError(f"{key} 不是整数：{value!r}")


# ---------------------------------------------------------------- doctor

def cmd_doctor(args):
    critical = 0
    com_ok = False
    print("1) Python")
    print(f"  版本 {platform.python_version()}，平台 {platform.platform()}")
    if sys.version_info < (3, 9):
        _fail("需要 Python 3.9 或更高")
        critical += 1
    else:
        _ok("版本满足要求")

    print("2) 依赖")
    missing = []
    for module, label in (("pptx", "python-pptx"), ("PIL", "Pillow"),
                          ("matplotlib", "matplotlib"), ("pymupdf", "PyMuPDF"),
                          ("lxml", "lxml")):
        try:
            __import__(module)
            _ok(label)
        except Exception:
            _fail(f"{label} 未安装")
            missing.append(label)
    critical += len(missing)
    try:
        __import__("win32com.client")
        _ok("pywin32（动画写入与 COM 校验）")
        com_import = True
    except Exception:
        _warn("pywin32 未安装：可以建页和渲染，但不能写动画")
        com_import = False

    print("3) PowerPoint（动画与高保真渲染）")
    if platform.system() != "Windows":
        _warn("非 Windows：动画写入与 COM 校验不可用，改用 LibreOffice 渲染")
    elif not com_import:
        _warn("跳过：pywin32 未安装")
    else:
        app = None
        had_open = False
        try:
            import com_utils
            app, had_open = com_utils.acquire_powerpoint()
        except Exception as exc:
            _fail(f"PowerPoint COM 打不开：{exc}")
            _warn("动画会被跳过；静态建页仍可用")
        else:
            try:
                com_utils.safe_quit_powerpoint(app, had_open)
            except Exception as exc:
                # Quit 失败不能静默 pass：记录诊断并计入 doctor 失败（rc=1），
                # 但不强制结束其他 PowerPoint 进程，避免误杀用户正在编辑的窗口。
                _fail(f"PowerPoint COM 已打开但无法正常退出：{type(exc).__name__}: {exc}")
                _warn("请手动关闭该 PowerPoint 实例；本检查不会结束其他 PowerPoint 进程")
                critical += 1
            else:
                _ok("PowerPoint COM 可用" + ("（检测到已有打开的演示文稿，已保留实例）" if had_open else ""))
                com_ok = True

    print("4) 字体")
    try:
        import logging
        logging.getLogger("matplotlib.font_manager").setLevel(logging.ERROR)
        from matplotlib import font_manager
        families = ["Noto Sans SC", "Bahnschrift", "Noto Serif SC", "Georgia",
                    "Microsoft YaHei", "Calibri"]
        for name in families:
            try:
                font_manager.findfont(font_manager.FontProperties(family=name),
                                      fallback_to_default=False)
                _ok(name)
            except Exception:
                _warn(f"{name} 未找到（主题或图表会自动回退）")
    except Exception as exc:
        _warn(f"字体检查跳过：{exc}")

    print("5) 技能自带素材与母版")
    assets_to_check = [
        *(f"assets/themes/{t}.json" for t in THEMES),
        *(f"assets/templates/{t}.pptx" for t in THEMES),
        "assets/motion/choreography.json",
        "assets/motion/restrained.json",
        "assets/motion/energetic.json",
        "assets/icons/tabler_paths.json",
        "assets/brief.sample.json",
    ]
    for rel in assets_to_check:
        path = os.path.join(ROOT, rel)
        if os.path.exists(path):
            _ok(rel)
        else:
            _fail(f"缺失 {rel}（技能目录不完整）")
            critical += 1

    try:
        import theme_lint
        for t in THEMES:
            t_path = os.path.join(ROOT, "assets", "themes", f"{t}.json")
            if os.path.exists(t_path):
                ok_lint, msgs_lint = theme_lint.lint_theme(t_path)
                if ok_lint:
                    _ok(f"theme_lint: {t}")
                else:
                    _fail(f"theme_lint 对比度未达标：{t}")
                    for line in msgs_lint:
                        if "[fail]" in line:
                            print("   ", line.strip())
                    critical += 1
    except Exception as exc:
        _warn(f"theme_lint 检查跳过：{exc}")

    print("6) 可选：LibreOffice 兜底渲染")
    soffice = (
        (shutil.which("soffice.com") if os.name == "nt" else None)
        or shutil.which("soffice")
        or next(
            (p for p in (
                r"C:\Program Files\LibreOffice\program\soffice.com",
                r"C:\Program Files\LibreOffice\program\soffice.exe",
                r"C:\Program Files (x86)\LibreOffice\program\soffice.com",
                r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
                "/usr/bin/soffice",
                "/Applications/LibreOffice.app/Contents/MacOS/soffice",
            ) if os.path.exists(p)),
            None,
        )
    )
    if soffice:
        _ok(soffice)
    else:
        _warn("未找到 LibreOffice；没有 PowerPoint 时无法渲染")

    print("7) 可插拔模板库（方案 B）")
    try:
        from template_providers import PROVIDER_REGISTRY, default_template_home
        home_dir = default_template_home()
        _ok("已注册 Provider：" + ", ".join(sorted(PROVIDER_REGISTRY)))
        lib_dir = os.path.join(home_dir, "library")
        count = (
            sum(1 for d in os.listdir(lib_dir) if os.path.isfile(os.path.join(lib_dir, d, "template.pptx")))
            if os.path.isdir(lib_dir) else 0
        )
        _ok(f"全局模板库：{home_dir}（已入库 {count} 套）")
    except Exception as exc:
        _warn(f"模板库检查异常：{exc}")

    print()
    if missing:
        print(f"先补齐依赖：pip install {' '.join(missing)}")
    if critical:
        print(f"有 {critical} 项关键检查未通过，先按上面的提示修复。")
        return 1
    if com_ok:
        print("环境完整：建页、动画、校验、渲染都可用。")
    else:
        print("环境可用（静态）：建页与渲染可以跑，动画暂不可用。")
    print(f"下一步：python \"{_sibling('guide.py')}\" demo")
    return 0


# ---------------------------------------------------------------- demo

def cmd_demo(args):
    outdir = os.path.abspath(args.out)
    os.makedirs(outdir, exist_ok=True)
    brief = os.path.join(ROOT, "assets", "brief.sample.json")
    deck = os.path.join(outdir, "demo.pptx")
    inventory = os.path.join(outdir, "build", "deck_shapes.json")
    pure_anim = bool(getattr(args, "pure_anim", False))
    final_deck = os.path.join(outdir, "demo_anim.pptx" if pure_anim else "demo_morph_anim.pptx")
    work_dir = os.path.join(outdir, "build", "pure_anim" if pure_anim else "morph_first")

    # 示例简报是只读输入，不能与本次任何一个输出指向同一文件
    safeio.require_distinct(
        [(brief, deck), (brief, inventory), (brief, final_deck)],
        context="guide demo")

    import build_deck
    import inspect_deck
    import render_qa

    print(f"[1/4] 建页 -> {deck}")
    build_deck.build(brief, deck)

    if getattr(args, "static_only", False):
        print("[2/3] 静态严格校验（--static-only：动效与 COM 登记为 EXEMPT）")
        checks = inspect_deck.inspect(deck, static_only=True)
        failed, incomplete, required_missing = _check_totals(checks)
        if failed or incomplete:
            _fail(f"静态校验未通过：failed={len(failed)} incomplete={len(incomplete)}")
            return 1
        _ok("静态结构/占位/告警校验通过")
        print("[3/3] 渲染")
        engine = "powerpoint" if platform.system() == "Windows" else "libreoffice"
        try:
            render_qa.render(deck, os.path.join(outdir, "qa"), engine=engine)
        except Exception as exc:
            if engine == "powerpoint":
                try:
                    render_qa.render(deck, os.path.join(outdir, "qa"), engine="libreoffice")
                except Exception as exc2:
                    _fail(f"渲染失败：{type(exc2).__name__}: {exc2}")
                    return 1
            else:
                _fail(f"渲染失败：{type(exc).__name__}: {exc}")
                return 1
        print(f"完成（静态交付模式）。打开：{deck}")
        return 0

    mode_label = "纯动画（--pure-anim）" if pure_anim else "Morph 优先（C-lite）"
    print(f"[2/4] 动效编排与自动验收（{mode_label}） -> {final_deck}")
    import morph_first
    mf_argv = [
        "--deck", deck,
        "--inventory", inventory,
        "--out", final_deck,
        "--work", work_dir,
        "--profile", "restrained",
    ]
    if pure_anim:
        mf_argv.append("--pure-anim")
    rc = morph_first.main(mf_argv)
    if rc != 0:
        _fail(f"morph_first.py 失败（rc={rc}）；在装有 PowerPoint 的 Windows 上排查后重跑")
        return 1

    print("[3/4] 核对验收报告")
    reports_to_check = [("inspect", os.path.join(work_dir, "inspect.json"))]
    if not pure_anim:
        reports_to_check.append(("morph_audit", os.path.join(work_dir, "morph_audit.json")))
    for label, rpath in reports_to_check:
        if not os.path.isfile(rpath):
            _fail(f"缺少验收报告：{rpath}")
            return 1
        with open(rpath, "r", encoding="utf-8-sig") as fh:
            rep = json.load(fh)
        if rep.get("failed") or rep.get("incomplete") or rep.get("deliverable") is not True:
            _fail(
                f"{label} 未达交付标准：failed={rep.get('failed')} "
                f"incomplete={rep.get('incomplete')} deliverable={rep.get('deliverable')}"
            )
            return 1
        _ok(f"{label} 验收通过（deliverable=true）")

    print("[4/4] 渲染")
    try:
        render_qa.render(final_deck, os.path.join(outdir, "qa"))
    except Exception as exc:
        _fail(f"渲染失败：{type(exc).__name__}: {exc}")
        return 1

    print()
    print(f"完成。打开：{final_deck}")
    print(f"页面预览：{os.path.join(outdir, 'qa')}")
    print(f"看懂结构后，用 init 生成你自己的简报：python \"{_sibling('guide.py')}\" init")
    return 0


# ---------------------------------------------------------------- init

def _agenda_items():
    return [
        {"title": "结论先行", "sub": "先给判断，再给证据"},
        {"title": "关键数字", "sub": "三到五个指标足够"},
        {"title": "原因拆解", "sub": "一条主因，两条辅因"},
        {"title": "下一步", "sub": "可执行、可验证"},
    ]


def _content_page(kind, index):
    tag = f"第 {index} 页"
    if kind == "kpis":
        return {
            "archetype": "kpis", "kicker": "Key Numbers",
            "title": "[待改写为结论句：写出核心指标指向的业务判断，勿写'核心指标']",
            "items": [
                {"label": "[待填主角指标]", "value": "[待填真实值]", "unit": "%", "note": "[待填同比或业务含义]"},
                {"label": "[待填支撑指标]", "value": "[待填真实值]", "unit": "次", "note": "[待填关键变化]"},
                {"label": "[待填边界指标]", "value": "[待填真实值]", "unit": "%", "note": "[待填风险或口径]"},
            ],
            "footnote": f"{tag}：[待填数据来源与统计口径]",
        }
    if kind == "split":
        return {
            "archetype": "split", "kicker": "Evidence",
            "title": "[待改写为结论句：一句话给出本页读图判断，回答 So What]",
            "body_heading": "[待填核心观察]",
            "body": "[待填主论据：用源文档事实或图表趋势支撑标题结论]",
            "blocks": [
                {"h": "[待填核心驱动因素]", "t": "[待填展开说明：写明原因、量化贡献或边界条件]"},
                {"h": "[待填次要补充]", "t": "[待填一句短结论，不必与上一条凑齐字数]"},
            ],
            "callout": "[待填底线结论或下一步判断]",
            "footnote": f"{tag}：在页面里加 chart 或 image 就会自动排图",
        }
    if kind == "process":
        return {
            "archetype": "process", "kicker": "Actions",
            "title": "[待改写为结论句：先做什么止血、再做什么见效，勿写'推进路径']",
            "steps": [
                {"h": "[待填第一步具体动作]", "t": "[待填展开：写清楚谁来做、截止时间与量化目标]"},
                {"h": "[待填第二步动作]", "t": "[待填验收口径]"},
                {"h": "[待填第三步回退条件]", "t": "[待填未达阈值时的止损动作]"},
            ],
            "footnote": f"{tag}：只有 2 步就删掉第 3 步，不要凑格",
        }
    if kind == "compare":
        return {
            "archetype": "compare", "kicker": "Comparison",
            "title": "[待改写为结论句：直接写推荐哪个方案及关键优势，勿写'怎么选']",
            "heads": ["[待填备选方案 A]", "[待填推荐方案 B]"],
            "rows": [
                {"label": "[待填维度1]", "a": "[待填 A 表现]", "b": "[待填 B 优势]"},
                {"label": "[待填维度2]", "a": "[待填 A 表现]", "b": "[待填 B 优势]"},
                {"label": "[待填取舍代价]", "a": "[待填 A 风险]", "b": "[待填 B 短期代价]"},
            ],
            "footnote": f"{tag}：对比页聚焦 2–4 个决定性维度",
        }
    if kind == "timeline":
        return {
            "archetype": "timeline", "kicker": "Roadmap",
            "title": "[待改写为结论句：写明关键节点与里程碑交付物，勿写'怎么走']",
            "items": [
                {"phase": "Q1", "text": "[待填阶段可验收交付物]"},
                {"phase": "Q2", "text": "[待填验证指标或切换动作]"},
                {"phase": "Q3", "text": "[待填扩面条件与目标]"},
                {"phase": "Q4", "text": "[待填复盘口径]"},
            ],
            "footnote": f"{tag}：每个节点都要有明确可交付物",
        }
    if kind == "section":
        return {
            "archetype": "section", "number": "02", "title": "[待填章节主题]",
            "subtitle": "[待填本节核心判断或要回答的问题]",
        }
    if kind == "quote":
        return {
            "archetype": "quote",
            "quote": "[待填最有力量的一句核心判断或原文引语]",
            "attribution": "[待填发言人 / 来源纪要]",
        }
    if kind == "bignumber":
        return {
            "archetype": "bignumber", "kicker": "Focus",
            "title": "[待改写为结论句：用这个关键数字给出定调判断]",
            "value": "[待填真实值]", "unit": "%", "label": "[待填指标名称]",
            "text": "[待填解释这个数字背后的决定性原因与业务含义]",
            "note": f"{tag}：[待填统计口径与来源]",
        }
    if kind == "grid":
        return {
            "archetype": "grid", "kicker": "Breakdown",
            "title": "[待改写为结论句：点出各维度里最突出的分化或主战场]",
            "items": [
                {"h": "[待填核心主战场]", "t": "[待填重点展开：可设 emphasis=true 拉开主次]", "emphasis": True},
                {"h": "[待填次要维度]", "t": "[待填简短判断]"},
                {"h": "[待填趋势亮点]", "t": "[待填一句话证据]"},
            ],
            "footnote": f"{tag}：无真实数据时勿硬填图表，删去多余卡片",
        }
    if kind == "matrix":
        return {
            "archetype": "matrix", "kicker": "Matrix",
            "title": "[待改写为结论句：写明优先加码哪一象限、清退哪一象限]",
            "x_label": "[待填横轴（低 → 高）]", "y_label": "[待填纵轴]", "highlight": 1,
            "quadrants": [
                {"h": "[待填左上象限]", "t": "[待填边界策略]"},
                {"h": "[待填右上重点象限]", "t": "[待填核心资源倾斜举措，可展开说明]"},
                {"h": "[待填左下清退象限]", "t": "[待填退出节奏]"},
                {"h": "[待填右下标准化象限]", "t": "[待填限额规则]"},
            ],
            "footnote": f"{tag}：没有正交二维逻辑时请改用 compare 或 bullets",
        }
    if kind == "steps":
        return {
            "archetype": "steps", "kicker": "Governance",
            "title": "[待改写为结论句：写明用什么硬机制或红线锁住执行]",
            "steps": [
                {"h": "[待填首要熔断机制]", "t": "[待填具体触发阈值、责任岗位与自动动作]", "emphasis": True},
                {"h": "[待填协同检查点]", "t": "[待填频次与验收口径]"},
                {"h": "[待填兜底措施]", "t": "[待填短句说明]"},
            ],
            "takeaway": "[待填执行总原则：一句话落地标准]",
            "footnote": f"{tag}：不凑步数，2–4 条有主有次即可",
        }
    if kind == "table":
        return {
            "archetype": "table", "kicker": "Table",
            "title": "[待改写为结论句：总结表格最核心的对比差距或胜出项]",
            "headers": ["[待填维度]", "[待填现状基线]", "[待填目标方案]", "[待填量化差异]"],
            "rows": [
                ["[待填项 1]", "[待填真实值]", "[待填真实值]", "[待填差值]"],
                ["[待填项 2]", "[待填真实值]", "[待填真实值]", "[待填差值]"],
                ["[待填项 3]", "[待填真实值]", "[待填真实值]", "[待填差值]"],
            ],
            "highlight_col": 3,
            "takeaway": "[待填表格结论：一行点破读表重点]",
            "footnote": f"{tag}：[待填明细数据来源]",
        }
    return {
        "archetype": "bullets", "kicker": "Points",
        "title": "[待改写为结论句：用一句话总结本页核心观点]",
        "takeaway": "[待填核心判断锚点]",
        "items": [
            {"h": "[待填最关键论点]", "t": "[待填重点展开：含具体对象、动作或阈值]", "emphasis": True},
            {"h": "[待填次要论点]", "t": "[待填短句说明，不必凑字数]"},
            {"h": "[待填边界约束]", "t": "[待填简短补充]"},
        ],
        "footnote": f"{tag}：写完后运行 guide.py lint 清零全部占位符与内容告警",
    }


CONTENT_CYCLE = ("kpis", "bullets", "process", "compare", "timeline", "split",
                 "table", "bignumber", "grid", "matrix", "quote", "steps")
QUALITATIVE_CYCLE = ("bullets", "split", "compare", "process", "timeline",
                     "steps", "grid", "quote")


def _section_slots(content):
    """返回插入章节页的正文索引：避开第一条议程页和最后一个正文位（F18）。

    章节页占掉一个正文位；若它正好落在最后一个正文位（如 pages=10 时的 i=7），
    收尾页前就没有任何正文内容，读起来像断章。这里把这种章节页提前一格。
    """
    if content <= 4:
        return ()
    slots = []
    for slot in (3, 7):
        if slot >= content:
            continue
        if slot == content - 1:  # 最后一个正文位不能是章节页
            slot = content - 2
        if slot < 1 or slot == content - 1 or slot in slots:
            continue
        slots.append(slot)
    return tuple(sorted(slots))


def _make_brief(title, subtitle, pages, theme, template, *, no_data=False):
    content = max(1, pages - 2)  # 封面 + 收尾各占一页
    body = []
    section_no = 0
    cycle_idx = 0
    numerals = "一二三四五六七八九十"
    section_slots = _section_slots(content)
    cycle = QUALITATIVE_CYCLE if no_data else CONTENT_CYCLE
    for i in range(content):
        if i == 0:
            body.append({
                "archetype": "agenda", "kicker": "Agenda", "title": "今天讲四件事",
                "items": _agenda_items(),
            })
            continue
        if i in section_slots:
            section_no += 1
            page = _content_page("section", i + 2)
            page["number"] = f"{section_no:02d}"
            page["title"] = f"第{numerals[min(section_no, len(numerals)) - 1]}部分"
            body.append(page)
            continue
        kind = cycle[cycle_idx % len(cycle)]
        cycle_idx += 1
        body.append(_content_page(kind, i + 2))
    brief = {
        "meta": {"title": title, "subject": subtitle, "author": ""},
        "slide": {"width_pt": 960, "height_pt": 540},
        "theme": "from-template" if template else theme,
        "page_numbers": True,
        "pages": [
            {
                "archetype": "cover", "kicker": "Report", "title": title,
                "subtitle": subtitle,
                "meta": ["汇报人：＿＿＿＿", "日期：＿＿＿＿"],
            },
            *body,
            {
                "archetype": "closing", "title": "结论回扣主题",
                "lines": ["把最重要的判断再说一遍", "给出一个明确的下一步"],
                "advice": "谢谢，欢迎提问",
            },
        ],
    }
    if template:
        brief["template"] = os.path.abspath(template)
    return brief


def cmd_init(args):
    global FORCE_DEFAULTS
    FORCE_DEFAULTS = bool(args.yes)

    # 先校验互斥选项，避免先问完主题再说“不能用”（F17）
    template = args.template
    if template and not os.path.exists(template):
        _fail(f"模板不存在：{template}")
        return 1
    # F17：模板模式下主题由母版决定；既不再询问，也不接受随后被丢弃的 --theme
    if template and args.theme:
        _fail(f"--template 已指定（{template}），主题由模板决定；"
              "请去掉 --theme，或不用 --template")
        return 1

    title = args.title if (args.title is not None and str(args.title).strip()) else _ask("标题", "示例：季度经营复盘", str)
    subtitle = args.subtitle if args.subtitle is not None else _ask("副标题（可留空）", "副标题：一句话说明这份材料回答什么问题", str)
    raw_pages = args.pages if args.pages is not None else _ask("目标页数（3–40）", 8, int)
    pages = max(3, min(40, int(raw_pages)))
    if int(raw_pages) != pages:
        _warn(f"--pages={raw_pages} 超出 [3, 40]，已自动夹紧到 {pages} 页")

    theme = args.theme or "swiss-modern"

    outdir = os.path.abspath(args.out)
    brief_path = os.path.join(outdir, "brief.json")
    # 契约 §2.2：模板是只读输入，不能与本次写出的简报指向同一文件
    if template:
        try:
            safeio.require_distinct(
                [(template, brief_path)], context="guide init")
        except safeio.PathConflictError as exc:
            _fail(str(exc))
            return 1
    os.makedirs(outdir, exist_ok=True)
    if os.path.exists(brief_path) and not args.force:
        _fail(f"{brief_path} 已存在；加 --force 覆盖，或换一个 --out")
        return 1

    brief = _make_brief(title, subtitle, pages, theme, template, no_data=bool(getattr(args, "no_data", False)))
    # 契约 §3.2：单份生成产物原子写，覆盖旧简报前先备份
    backup = safeio.atomic_write_json(
        brief_path, brief, backup_suffix=".pre-guide")
    if backup:
        print(f"[ok] 旧简报已备份：{backup}")

    deck = os.path.join(outdir, "deck.pptx")
    search_dir = os.path.join(outdir, "build", "tpl_search")
    print(f"[ok] 简报已写入 {brief_path}  （{len(brief['pages'])} 页）")
    print()
    print("这份简报是占位内容，请先逐页替换成真实材料（pages 数组里的 title / body / items / steps）。")
    print()
    print("替换完成后先执行内容与逻辑体检（清零全部 FAIL 再建页）：")
    print(f"  python {_quote(_sibling('guide.py'))} lint --out {_quote(outdir)}")
    print()
    if template:
        print("下一步（已绑定本地母版，体检通过后建页与加动效）：")
        print(f"  python {_quote(_sibling('build_deck.py'))} --brief {_quote(brief_path)} --template {_quote(os.path.abspath(template))} --strict-content --out {_quote(deck)}")
        print(f"  python {_quote(_sibling('morph_first.py'))} --deck {_quote(deck)} --inventory {_quote(os.path.join(outdir, 'build', 'deck_shapes.json'))} --out {_quote(os.path.join(outdir, 'deck_morph_anim.pptx'))} --work {_quote(os.path.join(outdir, 'build', 'morph_first'))}")
    else:
        print("下一步（第 2 步：检索候选模板并交由人工看图确认选定）：")
        print(f"  python {_quote(_sibling('template_hub.py'))} search --q {_quote(title)} --source all --limit 20 --out {_quote(search_dir)}")
        print(f"  # 查看 {os.path.join(search_dir, 'candidates_contact.jpg')}，由用户确认编号后再拉取：")
        print(f"  python {_quote(_sibling('template_hub.py'))} fetch --from-search {_quote(os.path.join(search_dir, 'candidates.json'))} --pick <用户确认编号>")
        print()
        print("确认模板后建页与加动效：")
        print(f"  python {_quote(_sibling('build_deck.py'))} --brief {_quote(brief_path)} --template-id <template_id> --strict-content --out {_quote(deck)}")
        print(f"  python {_quote(_sibling('morph_first.py'))} --deck {_quote(deck)} --inventory {_quote(os.path.join(outdir, 'build', 'deck_shapes.json'))} --out {_quote(os.path.join(outdir, 'deck_morph_anim.pptx'))} --work {_quote(os.path.join(outdir, 'build', 'morph_first'))}")
    return 0


# ---------------------------------------------------------------- ingest / outline (Step 0)

def cmd_ingest(args):
    import ingest_source

    outdir = os.path.abspath(args.out)
    res = ingest_source.ingest(
        args.input,
        outdir,
        min_image_px=args.min_image_px,
        max_images=args.max_images,
    )
    if args.outline:
        ingest_source.generate_outline(outdir, title=args.title, target_pages=args.target_pages)
    else:
        print()
        print("下一步（生成逐页策略蓝图 design_spec.md）：")
        print(f"  python {_quote(_sibling('guide.py'))} outline --out {_quote(outdir)}")
    return 0


def cmd_outline(args):
    import ingest_source

    outdir = os.path.abspath(args.out)
    res = ingest_source.generate_outline(
        outdir,
        title=args.title,
        target_pages=args.target_pages,
    )
    print()
    print(f"请审阅策略蓝图：{res['markdown']}")
    print("确认结构后，编写或初始化简报 brief.json：")
    print(f"  python {_quote(_sibling('guide.py'))} init --out {_quote(outdir)}")
    return 0


def cmd_lint(args):
    import brief_lint

    outdir = os.path.abspath(args.out)
    brief_path = os.path.abspath(args.brief) if getattr(args, "brief", None) else os.path.join(outdir, "brief.json")
    if not os.path.isfile(brief_path):
        _fail(f"找不到简报：{brief_path}")
        return 1
    out_json = os.path.join(outdir, "build", "brief_lint.json")
    argv = ["--brief", brief_path, "--json", out_json]
    if getattr(args, "facts", None):
        argv += ["--facts", os.path.abspath(args.facts)]
    if getattr(args, "allow_terms", None):
        argv += ["--allow-terms", args.allow_terms]
    if getattr(args, "strict", False):
        argv.append("--strict")
    rc = brief_lint.main(argv)
    if rc == 0:
        print(f"[ok] 内容体检报告：{out_json}")
    else:
        print(f"请先修正上述内容问题后重跑：python {_quote(_sibling('guide.py'))} lint --out {_quote(outdir)}")
    return rc


# ---------------------------------------------------------------- next

_SKIP_PPTX_TOKENS = (
    ".pre-anim", ".pre-morph", ".pre-plan", ".pre-trans",
    ".work", ".stage.pptx", ".merged-work", "_narrated.pptx",
)


def _find_deck(outdir):
    preferred = os.path.join(outdir, "deck.pptx")
    anim_outputs = [
        os.path.join(outdir, "deck_morph_anim.pptx"),
        os.path.join(outdir, "deck_morph.pptx"),
        os.path.join(outdir, "deck_anim.pptx"),
    ]
    existing_anim = [p for p in anim_outputs if os.path.exists(p)]
    if existing_anim:
        newest_anim = max(existing_anim, key=_mtime)
        if not os.path.exists(preferred) or _mtime(newest_anim) >= _mtime(preferred):
            return newest_anim
    if os.path.exists(preferred):
        return preferred
    candidates = []
    for path in glob.glob(os.path.join(outdir, "*.pptx")):
        name = os.path.basename(path)
        if any(tok in name for tok in _SKIP_PPTX_TOKENS):
            continue
        candidates.append(path)
    candidates.sort(key=os.path.getmtime, reverse=True)
    return candidates[0] if candidates else None


def _mtime(path):
    try:
        return os.path.getmtime(path)
    except OSError:
        return 0.0


def _has_animations(deck):
    try:
        from pptx import Presentation
        from pptx.oxml.ns import qn
        prs = Presentation(deck)
        return any(True for slide in prs.slides for _ in slide._element.iter(qn("p:spTgt")))
    except Exception:
        return False


def _template_info_of(brief_path):
    """读取 brief.json 的模板与标题信息；文件损坏时抛 ValueError/OSError 快速失败。"""
    with open(brief_path, "r", encoding="utf-8-sig") as fh:
        data = json.load(fh)
    if not isinstance(data, dict):
        raise ValueError(f"brief.json 顶层应为 JSON 对象，得到 {type(data).__name__}")
    template_id = (data.get("templateId") or "").strip() or None
    template = data.get("template")
    if template and not os.path.isabs(template):
        template = os.path.join(os.path.dirname(os.path.abspath(brief_path)), template)
    template = template if template and os.path.exists(template) else None
    title = ((data.get("meta") or {}).get("title") or "").strip()
    return template_id, template, title


def _spec_is_morph_only(spec_path):
    try:
        with open(spec_path, "r", encoding="utf-8-sig") as fh:
            data = json.load(fh)
        return isinstance(data, dict) and str(data.get("animMode") or "").lower() == "morph-only"
    except Exception:
        return False


def _validate_report_file(report_path, label, rerun_cmd, *, static_only=False):
    """校验一份四态 JSON 报告（inspect.json / morph_audit.json / audit.json）。

    返回 (state, rc)：state ∈ {"ok", "incomplete", "static_only_mismatch", "fail"}。
    """
    try:
        with open(report_path, "r", encoding="utf-8-sig") as fh:
            report = json.load(fh)
    except (OSError, ValueError) as exc:
        _fail(f"{label} 报告读不了：{report_path}：{exc}")
        print(f"下一步：重新跑 {label}，覆盖这份报告")
        print(f"  {rerun_cmd}")
        return "fail", 1
    if not isinstance(report, dict):
        _fail(f"{label} 报告格式不对：顶层应为 JSON 对象，得到 {type(report).__name__}")
        print(f"下一步：重新跑 {label}，覆盖这份报告")
        print(f"  {rerun_cmd}")
        return "fail", 1
    try:
        failed = _report_count(report, "failed")
        incomplete = _report_count(report, "incomplete")
    except ValueError as exc:
        _fail(f"{label} 报告字段畸形：{exc}")
        print(f"下一步：重新跑 {label}，覆盖这份报告")
        print(f"  {rerun_cmd}")
        return "fail", 1
    deliverable = report.get("deliverable")
    if deliverable is not None and not isinstance(deliverable, bool):
        _fail(f"{label} 报告字段畸形：deliverable 应为布尔值，得到 {deliverable!r}")
        print(f"下一步：重新跑 {label}，覆盖这份报告")
        print(f"  {rerun_cmd}")
        return "fail", 1
    skipped = report.get("skipped") or []
    if not isinstance(skipped, list):
        _fail(f"{label} 报告字段畸形：skipped 应为列表，得到 {skipped!r}")
        print(f"下一步：重新跑 {label}，覆盖这份报告")
        print(f"  {rerun_cmd}")
        return "fail", 1

    if failed > 0:
        failed_names = [str(c.get("name", "?"))
                        for c in report.get("checks", [])
                        if isinstance(c, dict) and _check_status(c) == FAIL]
        print(f"{label} 还有 {failed} 项失败：{', '.join(failed_names) or '见报告'}")
        print("修好后重跑：")
        print(f"  {rerun_cmd}")
        return "fail", 1

    if not static_only and report.get("staticOnly") is True:
        print("校验报告来自 --static-only 静态交付模式，未覆盖动效与 COM 校验。")
        print("若需完整动效交付，请补跑全量校验（或显式传 --static-only 继续静态流程）：")
        print(f"  {rerun_cmd}")
        return "static_only_mismatch", 0

    complete = (incomplete == 0 and not skipped)
    if deliverable is not None:
        complete = complete and deliverable
    if not complete:
        missing_names = [str(c.get("name", "?"))
                         for c in report.get("checks", [])
                         if isinstance(c, dict)
                         and _check_status(c) == INCOMPLETE]
        parts = []
        if incomplete:
            parts.append(f"{incomplete} 项未完成（INCOMPLETE）")
        if skipped:
            parts.append("跳过 " + ", ".join(str(item) for item in skipped))
        if deliverable is False:
            parts.append("deliverable=false")
        print(f"{label} 还没完成：{'；'.join(parts) or '报告没有给出可交付结论'}")
        if missing_names:
            print(f"  缺证据的检查：{', '.join(missing_names[:6])}")
        print("先补齐这些检查（例如装好 PowerPoint、补上 --spec），再重跑：")
        print(f"  {rerun_cmd}")
        return "incomplete", 0
    return "ok", 0


def cmd_next(args):
    outdir = os.path.abspath(args.out)
    brief = os.path.join(outdir, "brief.json")
    deck = _find_deck(outdir)
    inventory = os.path.join(outdir, "build", "deck_shapes.json")
    spec = os.path.join(outdir, "build", "anim_spec.json")
    audit = os.path.join(outdir, "build", "audit.json")
    qa = os.path.join(outdir, "qa")
    search_dir = os.path.join(outdir, "build", "tpl_search")
    candidates_json = os.path.join(search_dir, "candidates.json")
    contact_jpg = os.path.join(search_dir, "candidates_contact.jpg")

    source_bundle = os.path.join(outdir, "source", "source_bundle.md")
    design_spec = os.path.join(outdir, "source", "design_spec.md")

    if not os.path.exists(brief):
        if os.path.exists(source_bundle) and not os.path.exists(design_spec):
            print("下一步（Step 0 · 生成策略蓝图）：源文档已解析，先生成逐页策略蓝图 design_spec.md")
            print(f"  python {_quote(_sibling('guide.py'))} outline --out {_quote(outdir)}")
            return 0
        if os.path.exists(design_spec):
            print("下一步（Step 1 · 编写简报）：已生成策略蓝图，请审阅后编写 brief.json")
            print(f"  蓝图：{design_spec}")
            print(f"  或生成骨架：python {_quote(_sibling('guide.py'))} init --out {_quote(outdir)}")
            return 0
        print("还没有简报。如果有 PDF/DOCX/PPTX/网页源材料，可先执行 Step 0 解析：")
        print(f"  python {_quote(_sibling('guide.py'))} ingest --input <源文档路径或URL> --out {_quote(outdir)} --outline")
        print("或者直接生成一份起点简报：")
        print(f"  python {_quote(_sibling('guide.py'))} init --out {_quote(outdir)}")
        return 0

    try:
        template_id, template, brief_title = _template_info_of(brief)
    except (OSError, ValueError) as exc:
        _fail(f"brief.json 无法读取或格式错误：{brief}：{exc}")
        return 1

    # Step 1.5 内容与逻辑体检门禁：建页前（或 brief 更新后）先过 brief_lint
    lint_report = os.path.join(outdir, "build", "brief_lint.json")
    if not deck or _mtime(brief) > _mtime(deck):
        lint_cmd = f"python {_quote(_sibling('guide.py'))} lint --out {_quote(outdir)}"
        if not os.path.exists(lint_report) or _mtime(brief) > _mtime(lint_report):
            print("下一步（Step 1.5 · 内容与逻辑体检）：建页前先跑 brief_lint 检查标题、黑话与数据溯源")
            print(f"  {lint_cmd}")
            return 0
        try:
            with open(lint_report, "r", encoding="utf-8-sig") as lfh:
                lrep = json.load(lfh)
            l_failed = int(lrep.get("failed", 0))
        except (OSError, ValueError, TypeError):
            l_failed = 1
            lrep = {}
        if l_failed > 0:
            codes = ", ".join((lrep.get("summaryByCode") or {}).keys()) or "见报告"
            print(f"内容体检未通过（fail={l_failed}：{codes}），请先修正 brief.json 后重跑：")
            print(f"  {lint_cmd}")
            return 1
    if not deck and not template_id and not template:
        if not os.path.exists(candidates_json):
            query = brief_title or "商务 汇报"
            print("下一步（第 2 步 · 选模）：先检索候选模板并生成预览联系表，再交由人工确认")
            print(
                f"  python {_quote(_sibling('template_hub.py'))} search --q {_quote(query)} "
                f"--source all --limit 20 --out {_quote(search_dir)}"
            )
            return 0
        print("下一步（第 2 步 · 人工确认选模）：请查看候选联系表并选定模板编号，再执行拉取")
        print(f"  联系表：{contact_jpg}")
        print(
            f"  python {_quote(_sibling('template_hub.py'))} fetch "
            f"--from-search {_quote(candidates_json)} --pick <用户确认的编号或ID>"
        )
        print("拉取后把得到的 templateId 写入 brief.json 或通过 --template-id 传给 build_deck.py。")
        return 0

    build_cmd = f"python {_quote(_sibling('build_deck.py'))} --brief {_quote(brief)} --strict-content --out {_quote(os.path.join(outdir, 'deck.pptx'))}"
    if template_id:
        build_cmd += f" --template-id {_quote(template_id)}"
    elif template:
        build_cmd += f" --template {_quote(template)}"

    if not deck or not os.path.exists(inventory) or _mtime(brief) > _mtime(deck):
        print("下一步：建页")
        print(f"  {build_cmd}")
        return 0

    static_only = bool(getattr(args, "static_only", False))
    base_deck_path = os.path.join(outdir, "deck.pptx")

    # 识别全部 3 条 morph_first.py 产物链路（默认 C-lite / --no-anim / --pure-anim）
    workflow_modes = (
        ("morph_first", os.path.join(outdir, "deck_morph_anim.pptx"),
         os.path.join(outdir, "build", "morph_first"), "", True),
        ("morph_only", os.path.join(outdir, "deck_morph.pptx"),
         os.path.join(outdir, "build", "morph_only"), " --no-anim", True),
        ("pure_anim", os.path.join(outdir, "deck_anim.pptx"),
         os.path.join(outdir, "build", "pure_anim"), " --pure-anim", False),
    )

    # 先检查是否“原稿 deck.pptx 已更新、但已有动效产物过期”（修复旧版不可达死代码）
    if not static_only and os.path.exists(base_deck_path):
        for mode_name, out_pptx, work_dir, extra_flag, _ in workflow_modes:
            if os.path.exists(out_pptx) and _mtime(base_deck_path) > _mtime(out_pptx):
                morph_cmd = (
                    f"python {_quote(_sibling('morph_first.py'))} "
                    f"--deck {_quote(base_deck_path)} --inventory {_quote(inventory)} "
                    f"--out {_quote(out_pptx)} --work {_quote(work_dir)}{extra_flag}"
                )
                print(f"下一步：原稿 deck.pptx 已更新，重新执行 {mode_name} 编排与验收")
                print(f"  {morph_cmd}")
                return 0

    matched_mode = None
    deck_norm = os.path.normcase(os.path.abspath(deck))
    for mode_info in workflow_modes:
        mode_name, out_pptx, work_dir, extra_flag, needs_morph_audit = mode_info
        if deck_norm == os.path.normcase(os.path.abspath(out_pptx)):
            if any(os.path.exists(os.path.join(work_dir, f))
                   for f in ("anim_spec.json", "inspect.json", "morph.json")):
                matched_mode = mode_info
                break

    morph_audit_path = None
    morph_audit_cmd = None
    if static_only:
        audit_cmd = (
            f"python {_quote(_sibling('inspect_deck.py'))} "
            f"--deck {_quote(deck)} --static-only --json {_quote(audit)}"
        )
        if not os.path.exists(audit) or _mtime(deck) > _mtime(audit):
            print("下一步（静态交付模式）：严格校验")
            print(f"  {audit_cmd}")
            return 0
    elif matched_mode is not None:
        mode_name, out_pptx, work_dir, extra_flag, needs_morph_audit = matched_mode
        spec = os.path.join(work_dir, "anim_spec.json")
        audit = os.path.join(work_dir, "inspect.json")
        morph_plan_path = os.path.join(work_dir, "morph.json")
        morph_cmd = (
            f"python {_quote(_sibling('morph_first.py'))} "
            f"--deck {_quote(base_deck_path if os.path.exists(base_deck_path) else deck)} "
            f"--inventory {_quote(inventory)} --out {_quote(out_pptx)} "
            f"--work {_quote(work_dir)}{extra_flag}"
        )
        if not os.path.exists(spec):
            print(f"下一步：缺少 {mode_name} 动效规格，重新执行编排")
            print(f"  {morph_cmd}")
            return 0
        mo_flag = " --morph-only" if (mode_name == "morph_only" or _spec_is_morph_only(spec)) else ""
        audit_cmd = (
            f"python {_quote(_sibling('inspect_deck.py'))} "
            f"--deck {_quote(deck)} --spec {_quote(spec)}{mo_flag} --json {_quote(audit)}"
        )
        if not os.path.exists(audit) or _mtime(deck) > _mtime(audit):
            print(f"下一步：严格校验（{mode_name} 成品）")
            print(f"  {audit_cmd}")
            return 0
        if needs_morph_audit:
            morph_audit_path = os.path.join(work_dir, "morph_audit.json")
            morph_audit_cmd = (
                f"python {_quote(_sibling('morph_audit.py'))} "
                f"--plan {_quote(morph_plan_path)} --inspect {_quote(audit)} "
                f"--json {_quote(morph_audit_path)}"
            )
            if not os.path.exists(morph_audit_path) or _mtime(deck) > _mtime(morph_audit_path):
                print("下一步：Morph 专项验收")
                print(f"  {morph_audit_cmd}")
                return 0
    else:
        morph_work = os.path.join(outdir, "build", "morph_first")
        morph_deck_path = os.path.join(outdir, "deck_morph_anim.pptx")
        if not os.path.exists(spec) and not _has_animations(deck):
            print("下一步（默认推荐 · Morph 优先动效与验收；先向用户确认模式）：")
            print(
                f"  python {_quote(_sibling('morph_first.py'))} "
                f"--deck {_quote(deck)} --inventory {_quote(inventory)} "
                f"--out {_quote(morph_deck_path)} --work {_quote(morph_work)}"
            )
            return 0

        if not os.path.exists(spec) or _mtime(inventory) > _mtime(spec):
            print("下一步：生成动效规格")
            print(f"  python {_quote(_sibling('motion_spec.py'))} --inventory {_quote(inventory)} --out {_quote(spec)}")
            return 0

        if not _has_animations(deck) or _mtime(spec) > _mtime(deck):
            print("下一步：写入动画（会先备份原文件）")
            print(f"  python {_quote(_sibling('motion_apply.py'))} --deck {_quote(deck)} --spec {_quote(spec)}")
            return 0

        mo_flag = " --morph-only" if _spec_is_morph_only(spec) else ""
        audit_cmd = (
            f"python {_quote(_sibling('inspect_deck.py'))} "
            f"--deck {_quote(deck)} --spec {_quote(spec)}{mo_flag} --json {_quote(audit)}"
        )
        if not os.path.exists(audit) or _mtime(deck) > _mtime(audit):
            print("下一步：严格校验")
            print(f"  {audit_cmd}")
            return 0

    state, rc = _validate_report_file(audit, "校验报告", audit_cmd, static_only=static_only)
    if state != "ok":
        return rc

    if morph_audit_path and morph_audit_cmd:
        m_state, m_rc = _validate_report_file(
            morph_audit_path, "Morph 验收报告", morph_audit_cmd, static_only=False
        )
        if m_state != "ok":
            return m_rc

    shots = glob.glob(os.path.join(qa, "slide-*.png"))
    if not shots or _mtime(deck) > max(_mtime(p) for p in shots):
        print("下一步：渲染并逐页检查")
        eng_flag = " --engine libreoffice" if (static_only and platform.system() != "Windows") else ""
        print(f"  python {_quote(_sibling('render_qa.py'))} --deck {_quote(deck)} --out {_quote(qa)}{eng_flag}")
        return 0

    print("流程已经跑完：")
    print(f"  成稿  {deck}")
    print(f"  预览  {qa}")
    print("交付前过一遍 references/qa-checklist.md；改内容后从 build 重新开始。")
    return 0


# ---------------------------------------------------------------- main

def main(argv=None):
    ap = argparse.ArgumentParser(description="adaptive-pptx-deck 新手引导")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("doctor", help="检查环境与依赖")
    p.set_defaults(func=cmd_doctor)

    p = sub.add_parser("ingest", help="Step 0：解析 PDF/DOCX/PPTX/HTML/URL/MD 为统一源包与数据台账")
    p.add_argument("--input", "-i", action="append", required=True, help="源文件路径或 URL（可多次传入）")
    p.add_argument("--out", default="out", help="输出根目录（产物写入 <out>/source/）")
    p.add_argument("--min-image-px", type=int, default=150, help="过滤小图的最小边长像素（默认 150）")
    p.add_argument("--max-images", type=int, default=60, help="最多提取的源图片数量（默认 60）")
    p.add_argument("--outline", action="store_true", help="解析完成后直接生成 design_spec.md")
    p.add_argument("--title", help="策略蓝图标题（配合 --outline 使用）")
    p.add_argument("--target-pages", type=int, help="目标页数建议（配合 --outline 使用）")
    p.set_defaults(func=cmd_ingest)

    p = sub.add_parser("outline", help="Step 0：基于 source/ 生成逐页策略蓝图 design_spec.md")
    p.add_argument("--out", default="out", help="输出根目录（读取 <out>/source/）")
    p.add_argument("--title", help="演示文稿标题（可选）")
    p.add_argument("--target-pages", type=int, help="目标页数建议（可选）")
    p.set_defaults(func=cmd_outline)

    p = sub.add_parser("lint", help="Step 1.5：建页前内容与逻辑体检（Action Title / 反黑话 / 反均质 / 数据溯源）")
    p.add_argument("--out", default="out", help="输出根目录（读取 <out>/brief.json，写入 <out>/build/brief_lint.json）")
    p.add_argument("--brief", help="可选：显式指定 brief.json 路径")
    p.add_argument("--facts", help="可选：显式指定 source/data_facts.json 路径")
    p.add_argument("--allow-terms", help="可选：逗号分隔的放行行业术语")
    p.add_argument("--strict", action="store_true", help="严格模式：WARN 也视为不通过")
    p.set_defaults(func=cmd_lint)

    p = sub.add_parser("demo", help="用内置示例跑通全链路")
    p.add_argument("--out", default="out/demo")
    p.add_argument("--static-only", action="store_true", help="跨平台静态交付模式（跳过动画写入，COM 记 EXEMPT）")
    p.add_argument("--pure-anim", action="store_true", help="纯动画无 Morph 演示模式（默认跑 Morph 优先 C-lite）")
    p.set_defaults(func=cmd_demo)

    p = sub.add_parser("init", help="生成一份起点简报")
    p.add_argument("--out", default="out")
    p.add_argument("--title")
    p.add_argument("--subtitle")
    p.add_argument("--pages", type=int)
    p.add_argument("--theme", choices=THEMES)
    p.add_argument("--template", help="用现有 .pptx 作为母版")
    p.add_argument("--no-data", action="store_true", help="无源数据场景：只生成定性版式骨架（不放 kpis/bignumber/table）")
    p.add_argument("--force", action="store_true")
    p.add_argument("-y", "--yes", action="store_true", help="全部用默认值，不交互")
    p.set_defaults(func=cmd_init)

    p = sub.add_parser("next", help="根据已有产物提示下一步")
    p.add_argument("--out", default="out")
    p.add_argument("--static-only", action="store_true", help="跨平台静态交付模式")
    p.set_defaults(func=cmd_next)

    args = ap.parse_args(argv)
    try:
        result = args.func(args)
    except Exception as exc:
        # 契约 §0.2：库异常在这里转成 [fail] + 退出码 1，不把 traceback 抛给新手
        _fail(f"{type(exc).__name__}: {exc}")
        return 1
    return 0 if result is None else int(result)


if __name__ == "__main__":
    sys.exit(main())
