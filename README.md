# Adaptive PPTX Deck (`adaptive-pptx-deck`)

[![Offline Regression Tests](https://github.com/ppaannddaa18/adaptive-pptx-deck/actions/workflows/ci.yml/badge.svg)](https://github.com/ppaannddaa18/adaptive-pptx-deck/actions/workflows/ci.yml)
[![Release](https://img.shields.io/github/v/release/ppaannddaa18/adaptive-pptx-deck)](https://github.com/ppaannddaa18/adaptive-pptx-deck/releases)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](./LICENSE)

> **中文简介**：一套面向 AI Agent 与工程化交付的**自适应 PowerPoint 演示文稿生产插件（Antigravity Plugin / Agent Skill）**。采用「引擎（Engine）× 主题/模板（Theme / Template）× 简报（Brief）」三层解耦架构，支持从零生成、在线/本地可编辑模板三路混合编排（`template` / `engine` / `svg`）、任意页数自适应、原生可编辑图表与表格、受控 SVG → DrawingML 编译、Morph 贯穿式平滑转场 + 零点击整页同步入场动效，以及四态严格交付校验。
>
> **English Summary**: An engineering-grade **Antigravity Plugin & Agent Skill** for generating, retrofitting, and verifying **PowerPoint (`.pptx`)** presentations. Built on a decoupled **Engine / Theme / Brief** architecture with role-named shapes, it supports arbitrary slide counts, hybrid 3-way routing (`template` cloning, `engine` native editable charts/tables, and controlled `svg` → flat DrawingML compilation), **Morph-first (`p159:morph`)** transitions with zero-click `With Previous` choreography, a zero-dependency local Preview Studio, and strict 4-state (`PASS`/`FAIL`/`INCOMPLETE`/`EXEMPT`) quality auditing.
>
> **Keywords**: `PowerPoint` · `PPTX` · `Antigravity Plugin` · `Agent Skill` · `python-pptx` · `Morph Transition` · `DrawingML` · `Native Charts` · `SVG-to-PPTX` · `Presentation Automation`

---

## 核心特性 / Key Features

- **三层解耦与角色名契约**：内容（`brief.json`）、视觉（`theme.json` / 模板库）、引擎（`scripts/`）完全分离；每个可见形状统一使用语义角色名（如 `t_title`、`k_kicker`、`p_page`、`b_p0`、`c_fig`、`r_card`），版式、动效、Morph 与校验全链路据此对齐。
- **Step 0 源材料接入（`ingest_source.py`）**：支持解析 `PDF / DOCX / PPTX / HTML / URL / MD / CSV`，提取正文、表格、带量纲数据台账（`data_facts.json`）与有效配图（`assets_manifest.json`），并生成逐页原型与路由建议蓝图（`design_spec.md`）。
- **17 种版式原型 + 三路混合编排**：
  - 标准原型：`cover`、`section`、`agenda`、`kpis`、`split`、`process`、`steps`、`compare`、`timeline`、`bullets`、`closing`、`quote`、`bignumber`、`grid`、`matrix`、`table`、`svg`。
  - **Template 通道**：可插拔模板中心 `template_hub.py` 并发检索 7 大在线原生可编辑源（`slidescarnival`、`presentationgo`、`thepopp`、`googleslidesthemes`、`slidesmania`、`allppt`、`showeet`）及本地模板库（`local`），生成 `candidates_contact.jpg` 供人工选模，全链路硬拦截整页位图模板（可编辑文本页占比 `<30%` 拒绝入库）。
  - **Engine 通道**：输出 PowerPoint 原生可编辑图表（`native_chart_kit.py`，含参考区间阴影带 `band` 或显式指定时自动回退 200dpi `matplotlib` PNG）与原生表格，并支持离线 Tabler 矢量图标（`assets/icons/tabler_paths.json`）。
  - **SVG 通道**：受控 SVG 经 `svg_lint.py` 静态门禁后，由 `svg_to_dml.py` 扁平化编译为原生 DrawingML（无嵌套组、保留 `data-unit` 编组与主题令牌替换），适合复杂架构图与信息图。
- **Morph 优先动效链路（`morph_first.py`）**：
  - 默认顺序：**定轨（`morph_plan.py`）→ 排剩余动画（`motion_spec.py --morph-plan`）→ 写 Morph（`morph_apply.py`）→ 写动画（`motion_apply.py`）→ 自动验收**。
  - 通过 Windows PowerPoint COM 写入规范 `EntryEffect=3954`（`p159:morph`），自动处理图片换壳（`<p:pic>` → `<p:sp>` + `<a:blipFill>`）、链起点补入场、组件保护与左侧进度轨（`!!rail`）。
  - 所有页内动效均为 `With Previous`，整页一次性编排播放、**零点击触发**，内置 `restrained` / `energetic` 两套风格档位；亦支持 `--pure-anim` 与 `--no-anim`。
- **局部预览工作台与外科手术式局部修改**：
  - `preview_studio.py`：基于 Python 标准库 `http.server` 的零前端依赖交互工作台，支持缩略图导航、SVG 实时预览、包围盒叠加、表单编辑 `brief.json`、单页重建与画布批注。
  - `patch_deck.py`：针对已有定稿 `.pptx` 执行 Preserve-Edit 局部改字/改表/换图/删形状/换页，未修改页面保持 OOXML 字节级原样保留。
- **旧稿改造工具组（`scripts/retrofit/`）**：`inventory.py`（形状补角色名）、`spec_fixups.py`（动效一致性修复）、`probe_motion.py`（Windows 全屏放映真实抓帧校验）、`photo_hunt.py`（多源配图检索与裁切联系表）。
- **四态严格质量门禁**：`inspect_deck.py`、`morph_audit.py`、`render_qa.py` 统一输出 `PASS / FAIL / INCOMPLETE / EXEMPT` 四态与 `deliverable` 判定；非 Windows 或纯静态交付场景支持 `--static-only`。

---

## 安装与使用 / Installation

> 自 `v1.0.0` 起，本仓库升级为标准 **Antigravity 插件目录结构**（`plugin.json` + `skills/adaptive-pptx-deck/`）。如需旧版平铺 Skill 目录结构，可检出历史标签 `v0.9-flat-skill`。

### 方式 1：作为 Antigravity 插件安装（推荐）

直接克隆到全局插件目录即可自动发现并启用：

```powershell
# Windows (PowerShell)
git clone https://github.com/ppaannddaa18/adaptive-pptx-deck.git "$HOME\.gemini\config\plugins\adaptive-pptx-deck"
```

```bash
# macOS / Linux
git clone https://github.com/ppaannddaa18/adaptive-pptx-deck.git ~/.gemini/config/plugins/adaptive-pptx-deck
```

也可以先克隆到任意本地目录，再通过 CLI 安装与校验：

```bash
agy plugin validate https://github.com/ppaannddaa18/adaptive-pptx-deck --strict
agy plugin install <本地克隆目录路径>
```

### 方式 2：作为独立 Agent Skill 使用

若你的客户端只加载单个 Skill 目录（例如工作区 `.agents/skills/adaptive-pptx-deck`），复制本仓库下的 `skills/adaptive-pptx-deck/` 子目录即可。Agent 会自动读取 [`SKILL.md`](./skills/adaptive-pptx-deck/SKILL.md) 并按五步工作流协作。

---

## 环境要求 / Prerequisites

- **Python**: `3.9+`
- **Python 依赖**:
  ```bash
  pip install python-pptx Pillow matplotlib pymupdf lxml
  ```
  > 注：Windows 环境下如需写入/校验 PowerPoint COM 动效与 Morph，还需安装 `pywin32` 与桌面版 **Microsoft PowerPoint**；非 Windows 或纯静态交付可使用 `--static-only` 豁免动效与 COM 项。
- **字体建议**：推荐安装 `Noto Sans SC`（思源黑体）；引擎图表与模板回填会自动匹配/回退至系统可用中文字体。

---

## 快速开始 / Quick Start

> 以下以 PowerShell 为例，建议将技能目录设为 `$SK`（只读），输出目录 `$OUT` 使用绝对路径：

```powershell
$SK = "$HOME\.gemini\config\plugins\adaptive-pptx-deck\skills\adaptive-pptx-deck"
$OUT = "<absolute-workspace-path>\out"

# 1. 环境体检（检查 Python 依赖、PowerPoint COM、字体与内置主题/母版）
python "$SK\scripts\guide.py" doctor

# 2. 用内置 15 页示例跑通完整链路
python "$SK\scripts\guide.py" demo --out "$OUT\demo"

# 3. 生成自己的起点 brief.json（非交互环境可加 --yes）
python "$SK\scripts\guide.py" init --out "$OUT" --yes

# 4. 任何步骤卡住时，查看下一步建议命令
python "$SK\scripts\guide.py" next --out "$OUT"
```

### 典型端到端命令链（方案 B 模板混合编排）

```powershell
# Step 0（可选）：解析 PDF / DOCX / PPTX / URL 源材料并生成策略蓝图
python "$SK\scripts\guide.py" ingest --input "<source.pdf>" --out "$OUT" --outline --title "汇报标题"

# Step 2.1：并发检索在线/本地可编辑模板并生成 candidates_contact.jpg（供人工选模）
python "$SK\scripts\template_hub.py" search --q "商务 战略 汇报" --source all --limit 20 --out "$OUT\build\tpl_search"

# Step 2.2：确认编号后拉取模板入全局库 (~/.adaptive-pptx/templates/) 并建索引
python "$SK\scripts\template_hub.py" fetch --from-search "$OUT\build\tpl_search\candidates.json" --pick 1

# Step 3：按 brief.json + 绑定模板混合建页
python "$SK\scripts\build_deck.py" --brief "$OUT\brief.json" --template-id "<template_id>" --out "$OUT\deck.pptx"

# Step 4：Morph 主转场 + 剩余形状整页入场动效（含自动验收）
python "$SK\scripts\morph_first.py" --deck "$OUT\deck.pptx" `
    --inventory "$OUT\build\deck_shapes.json" `
    --out "$OUT\deck_morph_anim.pptx" --work "$OUT\build\morph_first" `
    --profile restrained --duration 0.6

# Step 5：复验与逐页视觉渲染 QA
python "$SK\scripts\inspect_deck.py" --deck "$OUT\deck_morph_anim.pptx" `
    --spec "$OUT\build\morph_first\anim_spec.json" --json "$OUT\build\morph_first\inspect.json"
python "$SK\scripts\morph_audit.py" --plan "$OUT\build\morph_first\morph.json" `
    --inspect "$OUT\build\morph_first\inspect.json" --json "$OUT\build\morph_first\morph_audit.json"
python "$SK\scripts\render_qa.py" --deck "$OUT\deck_morph_anim.pptx" --out "$OUT\qa"
```

### 离线回归自检

```powershell
python "$SK\scripts\test_planb_offline.py"
```

---

## 目录结构 / Repository Structure

```text
adaptive-pptx-deck/
├── plugin.json                               # Antigravity 插件元数据清单
├── README.md                                 # 项目说明文档
├── LICENSE                                   # MIT 开源许可
├── assets/
│   └── logo.svg                              # 插件图标
├── .github/workflows/ci.yml                  # 离线回归测试 CI
└── skills/
    └── adaptive-pptx-deck/
        ├── SKILL.md                          # Agent Skill 核心操作总纲（< 24KB 完整加载）
        ├── assets/                           # 示例简报、内置主题/母版、动效配置、图标与工作台前端
        │   ├── brief.sample.json             # 15 页经典示例简报
        │   ├── brief.hybrid_v2.sample.json   # 原生图表/表格 + 矢量图标 + 受控 SVG 混合样稿
        │   ├── morph.sample.json             # 手写 Morph 计划模板
        │   ├── sample_arch.svg               # 受控 SVG 架构图示例
        │   ├── icons/tabler_paths.json       # 离线 Tabler 矢量图标库
        │   ├── motion/                       # choreography*.json / restrained.json / energetic.json
        │   ├── retrofit/                     # pages.sample.json / slots.sample.json
        │   ├── studio/index.html             # Preview Studio 前端界面
        │   ├── templates/                    # 4 套内置母版 (.pptx)
        │   └── themes/                       # 4 套内置主题色板与字体定义 (.json)
        ├── references/                       # 详细契约、细则与排错文档
        │   ├── template-planb.md             # 方案 B 模板中心、三路编排与建页细则
        │   ├── motion-and-qa.md              # 动效开关表、拆步排错、四态退出码与旧稿清单
        │   ├── schemas.md                    # brief / theme / profile / spec / morph 数据契约
        │   ├── svg-contract.md               # 受控 SVG → 原生 DrawingML 编译契约
        │   ├── morph.md                      # Morph 贯穿式平滑原理与排错表
        │   ├── qa-checklist.md               # 交付前逐条检查清单
        │   └── pitfalls.md                   # 常见工程踩坑记录
        └── scripts/                          # 核心引擎、编译、动效、模板库与验收脚本
            ├── guide.py                      # 新手引导与工作流状态机 (doctor/ingest/outline/demo/init/next)
            ├── ingest_source.py              # Step 0 多格式源材料解析
            ├── template_hub.py               # 模板库统一入口 (search/fetch/import/index/brand-check...)
            ├── template_index.py             # 模板槽位自动识别与可编辑性校验
            ├── template_bind.py              # 模板克隆与三路混合绑定
            ├── template_probe.py             # 模板结构探测
            ├── template_providers/           # 7 大在线可编辑源 + local 本地源适配器
            ├── build_deck.py                 # 简报编译主入口
            ├── archetypes/                   # 17 种版式原型模块化包（common/frontmatter/layouts/data_pages）
            ├── deckkit.py / units.py / safeio.py / semantics.py / theme_lint.py / com_utils.py
            ├── net_utils.py / qa_common.py / ooxml_utils.py  # 网络 SSRF/体积安全、四态 QA 汇总、OOXML 公共工具
            ├── native_chart_kit.py           # PowerPoint 原生可编辑图表生成
            ├── chart_kit.py                  # matplotlib 高清 PNG 图表回退
            ├── icon_kit.py                   # 离线 SVG 矢量图标渲染
            ├── photo_kit.py                  # 200dpi 配图裁切、调色与 scrim 蒙版
            ├── svg_lint.py / svg_to_dml.py   # 受控 SVG 静态门禁与 DrawingML 编译器
            ├── preview_studio.py             # 本地交互式预览工作台服务
            ├── patch_deck.py                 # 存量 PPTX 局部保真修改 (Preserve-Edit)
            ├── narration_sync.py             # 演讲备注配音与自动翻页 (Opt-in)
            ├── morph_first.py                # Morph 优先总控流水线（合并 COM 会话）
            ├── morph_plan.py / morph_apply.py / morph_audit.py / morph_probe.py
            ├── motion_spec.py / motion_apply.py
            ├── inspect_deck.py / render_qa.py / make_template.py
            ├── test_planb_offline.py         # 方案 B 离线回归测试（26 项）
            ├── test_audit_regressions.py     # 全量修复与安全/边界回归测试套件
            └── retrofit/                     # 旧稿改造工具组 (inventory / spec_fixups / probe_motion / photo_hunt)
```

---

## 延伸阅读 / References

- [操作总纲 (`SKILL.md`)](./skills/adaptive-pptx-deck/SKILL.md)
- [方案 B 模板中心与建页细则 (`references/template-planb.md`)](./skills/adaptive-pptx-deck/references/template-planb.md)
- [动效编排、四态验收与旧稿清单 (`references/motion-and-qa.md`)](./skills/adaptive-pptx-deck/references/motion-and-qa.md)
- [输入契约 (`references/schemas.md`)](./skills/adaptive-pptx-deck/references/schemas.md)
- [受控 SVG 契约 (`references/svg-contract.md`)](./skills/adaptive-pptx-deck/references/svg-contract.md)
- [贯穿式 Morph 指南 (`references/morph.md`)](./skills/adaptive-pptx-deck/references/morph.md)
- [旧稿改造说明 (`scripts/retrofit/README.md`)](./skills/adaptive-pptx-deck/scripts/retrofit/README.md)
- [交付验收清单 (`references/qa-checklist.md`)](./skills/adaptive-pptx-deck/references/qa-checklist.md)
- [工程踩坑记录 (`references/pitfalls.md`)](./skills/adaptive-pptx-deck/references/pitfalls.md)

## License

[MIT](./LICENSE)
