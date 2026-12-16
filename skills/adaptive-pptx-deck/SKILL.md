---
name: adaptive-pptx-deck
description: 制作、改造或重排版 PPT/PPTX 幻灯片（换模板、主题配色、动效、图表）时使用。
---

# 自适应 PPTX 生产线

这套技能把「做一份能交付的演示文稿」拆成三层：**引擎**（不随主题变）、**主题/模板**（换风格只换模板或 JSON）、**简报**（换内容只换 JSON）。页数由简报的 `pages` 数组决定，没有固定模板页数。

核心约定只有一条：**每个可见形状都有角色名**（`t_title`、`b_p0`、`c_fig`…）。版式、动效、校验、改主题都靠它对齐。

## 快速体检与起点

```powershell
$SK = "$HOME\.gemini\config\plugins\adaptive-pptx-deck\skills\adaptive-pptx-deck"   # 技能目录，只读
$OUT = "<工作区绝对路径>\out"   # 产物目录，必须是绝对路径；无活跃工作区时用 $HOME\.gemini\antigravity\scratch\<project>\out

python "$SK\scripts\guide.py" doctor                  # 检查依赖、PowerPoint、字体与 4 套主题/母版
python "$SK\scripts\guide.py" demo --out "$OUT\demo"  # 用内置 15 页示例跑通全链路
python "$SK\scripts\guide.py" init --out "$OUT" --yes # 生成起点 brief.json（可传 --title/--pages/--theme）
python "$SK\scripts\guide.py" next --out "$OUT"       # 任何一步不确定做什么时先跑这条
```

- **先决条件**：Python 3.9+（`python-pptx`、`Pillow`、`matplotlib`、`pymupdf`、`lxml`）；中文字体建议装 `Noto Sans SC`（缺失会自动回退）。
- **Windows + PowerPoint COM**：动效写入（`motion_apply.py`）与 COM 校验需要桌面版 Microsoft PowerPoint。无 PowerPoint 或纯静态交付时用 `--static-only`（严审结构/占位/告警/悬空引用，仅将动效与 COM 登记为 `EXEMPT`）；普通动效模式缺 PowerPoint 时 COM 检查会失败，必须如实告知用户。
- **路径约定**：不要 `cd` 进技能目录运行，产物不得写进 `$SK`；COM 只认绝对路径（红线 5），`$OUT` 必须为绝对路径。

## 执行与验收分工

在 Antigravity 中由当前主智能体直接通过 `run_command` 执行全部步骤（非交互调用，`init` 加 `--yes` 或传参数）：

1. **第 2 步选模门禁（强制人工确认）**：默认必须用 `template_hub.py search` 检索候选模板、生成 `candidates_contact.jpg` 并用 `read_file` 挑选 3–6 个高质量原生可编辑候选呈现给用户，**等待用户明确确认编号后**，才可执行 `fetch --pick` 进入建页；严禁跳过选模盲选，也不要主动推荐或擅自退回内置主题。
2. **依赖处理**：`doctor` 报缺包时先向用户列出并征得同意，不擅自安装。
3. **交付校验**：交付前复跑 `inspect_deck.py`，退出码 0 且 `deliverable=true`（无 `requiredMissing`）才算通过（红线 6）；用 `read_file` 逐页检查 `render_qa.py` 输出的 `slide-*.png`；交付时说明动效节奏未经人工观看（红线 7）。

---

## 五步流程（含 Step 0 源材料接入）

### 第 0 步：源材料解析与策略蓝图（有 PDF/DOCX/PPTX/网页时推荐先跑）

```powershell
python "$SK\scripts\guide.py" ingest --input "<源文档.pdf>" --input "<补充.docx>" --out "$OUT" --outline --title "演示文稿标题"
python "$SK\scripts\guide.py" outline --out "$OUT"   # 单独重生成 $OUT\source\design_spec.md
```

- `ingest_source.py` 提取正文（`source_bundle.md`）、表格、带量纲量化台账（`data_facts.json`，`F001..`）及高分辨率有效配图（`assets_manifest.json`，自动剔除 `<150px` 垃圾图、纯色块与页眉 logo）。
- `design_spec.md` 给出逐页原型、三路路由建议（硬性把关 `svg` 比例 ≤ 30%）及需补配图清单。

### 第 1 步：写简报（`brief.json`）

详细字段见 `references/schemas.md`。动代码前先定三件事：

1. **页数与分节**：一个论点一页，页数完全由 `pages` 决定。
2. **17 种版式原型与三路混合编排**：`cover / section / agenda / kpis / split / process / steps / compare / timeline / bullets / closing / quote / bignumber / grid / matrix / table / svg`。
   - **三路路由**：封面/章节/叙事页（65–85%）走 `template` 克隆原页或标准 `engine`；数据密集页（`kpis`/`matrix`/`compare`/`table`/含 `charts`）走 `engine`（默认输出 **PowerPoint 原生可编辑图表与表格**，含 `band` 阴影带或 `render: "png"` 时自动回退 `matplotlib` PNG；`process`/`steps`/`grid` 支持 `icon` 离线矢量图标）；复杂架构/拓扑/非对称信息图（15–35%）走 `archetype: "svg"`（经 `svg_lint.py` → `svg_to_dml.py` 扁平编译为原生 DrawingML，规范见 `references/svg-contract.md`）。
   - **页面控制参数**：`flip`（左右翻转焦点色块，默认在右避开左侧 Morph 进度轨）、`highlight`（`compare` 推荐列 `a|b`；`matrix` 高亮象限 `0..3`）、`current`（`timeline` 当前节点）、`lead`（`kpis` 右侧导语）、顶层 `nav`（`section` ≥ 2 自动右上角章节导航，`section` 可配 `nav_label`）、`notes`（演讲者备注）、`side_image`（`agenda`/`steps`/`bullets` 左下角照片卡）、`bg_mode`（默认 `"native"` 烘焙至 `<p:bg>` 消闪烁）、`chrome`（`svg` 页 `"full"|"furniture"|"none"`）、顶层 `chart_render`（默认 `"native"`）。
3. **数据边界**：所有数字必须可溯源；图表数据写进 `charts`（每组 `series[].values` 必须与 `categories` 等长），不留给模型即兴发挥。

### 第 2 步：挑选并绑定在线/本地模板（默认方案 B，人工确认门禁）

```powershell
# 2.1 七大在线原生可编辑源（slidescarnival/presentationgo/thepopp/googleslidesthemes/slidesmania/allppt/showeet）+ local 并发检索
python "$SK\scripts\template_hub.py" search --q "自然 科普 动物" --source all `
    --local-dir "<可选项目本地模板目录>" --limit 20 --out "$OUT\build\tpl_search"
```

**停下等待用户确认**：用 `read_file` 查看 `$OUT\build\tpl_search\candidates_contact.jpg`，挑 3–6 个最契合调性的原生可编辑候选，附编号、来源、许可（`CC BY 4.0` / `CC BY-NC-SA 4.0` / `Free`）、风格特点与联系表路径呈现给用户，**等用户选定后再执行下一步**：

```powershell
# 2.2 拉取选定模板入全局库 (~/.adaptive-pptx/templates/) 并自动校验可编辑性 + 建索引与 WCAG 主题
python "$SK\scripts\template_hub.py" fetch --from-search "$OUT\build\tpl_search\candidates.json" --pick <用户确认编号或ID>

# 或：导入用户提供的本地 .pptx / .potx / .zip 模板（整页位图自动拒收）
python "$SK\scripts\template_hub.py" import --file "<本地模板绝对路径>" --name "local_custom" --tags "商务,汇报"

# （可选）查看 contact.jpg 微调页标注并标记 reviewed=true
python "$SK\scripts\template_index.py" --dir "$HOME\.adaptive-pptx\templates\library\<template_id>" `
    --set-slide 3=agenda --set-slide 14=aux --mark-reviewed
```

- **全链路禁位图模板**：`fetch`/`import`/`template_index`/`build_deck`/`local` 五道关口检测原生可编辑文本页占比，`<30%` 或为 0 直接拒收并回滚；入库后由 `template_index.py` 生成索引与 WCAG 达标 `theme.json`，建页时由 `template_bind.py` 执行三路混合绑定。
- 各 Provider 评分规则、槽位匹配（`shapePath` / `photo_slot` / `decor_art`）、中文防溢出回退及 `<p:bg>` 继承细则见 `references/template-planb.md`。

### 第 3 步：建页

```powershell
# 绑定确认的 template_id 执行三路混合建页（也可写进 brief.json 顶层 "templateId"）
python "$SK\scripts\build_deck.py" --brief "$OUT\brief.json" --template-id "<template_id>" --out "$OUT\deck.pptx"

# Brand / Layout 解耦混搭：借用版式，重映射品牌色与字体（先校验 WCAG）
python "$SK\scripts\template_hub.py" brand-check --brand-theme navy-gold --template-id "<template_id>"
python "$SK\scripts\build_deck.py" --brief "$OUT\brief.json" --template-id "<template_id>" --brand-theme navy-gold --out "$OUT\deck.pptx"
```

- 产物：`out/deck.pptx` 与 `out/build/deck_shapes.json`（`formatVersion: 2`，`geometryUnit: "pt"`，不要手改单位或删声明）。
- 任何缺图/坏图/非法数据/表格或 SVG 失败都会记录 `warnings[]`、置 `degraded=true` 并画占位形状（`a_bg_ph`/`c_fig*_ph`/`c_tbl_ph`/`c_svg_ph`），**占位或降级稿不可交付**。
- `--pages 2,5` 仅局部预览，交付前必须全量重建。可选交互预览工作台（`preview_studio.py`）、`--static-only` 跨平台静态交付与 `--with-narration` 配音细则见 `references/template-planb.md`。
- **门槛**：建完先渲染审图（第 5 步），确认无溢出、无遮挡、无空版式再加动效。

### 第 4 步：动效（默认 Morph 优先，动画后补）

```powershell
python "$SK\scripts\morph_first.py" `
    --deck "$OUT\deck.pptx" `
    --inventory "$OUT\build\deck_shapes.json" `
    --out "$OUT\deck_morph_anim.pptx" `
    --work "$OUT\build\morph_first" `
    --profile restrained --duration 0.6 --rail-color D99A2B
```

内部按固定 C-lite 顺序执行：**1. `morph_plan.py` 定轨**（报头/左边缘进度轨/主视觉块）→ **2. `motion_spec.py --morph-plan` 基于原名排剩余动画** → **3. `morph_apply.py` 改 `!!` 名、图片换壳、COM 写 `p159` 切换并同步 spec** → **4. `motion_apply.py` 写剩余动画并读回校验** → **5. 自动跑 `inspect_deck.py` + `morph_audit.py`**。

- 档位：`restrained`（严肃汇报）/ `energetic`（发布路演）；全部 `With Previous`，零点击播放。
- 常用开关：`--inventory`（技能建页产物务必传入，避免自动 inventory 重命名）、`--no-rail`、`--no-bg`、`--no-anim`（只做 Morph，验收用 `--morph-only`）、`--pure-anim`（纯动画无 Morph，默认 450ms `<p:fade>`）、`--anim-first`（旧顺序兼容）、`--skip-verify`（仅排错，不可交付）。
- 默认 `--choreo auto` 按逻辑单元归组编排，同单元只留一个位移手势，Fly/Float 恒禁用，全篇族占比均衡。
- 完整开关表、拆步排错命令、组件保护规则与卡片组细节见 `references/motion-and-qa.md` 与 `references/morph.md`。

### 第 5 步：验收与视觉渲染 QA

`morph_first.py` 已默认运行前两条；手工拆步或交付前复验请单独执行：

```powershell
python "$SK\scripts\inspect_deck.py" --deck "$OUT\deck_morph_anim.pptx" `
    --spec "$OUT\build\morph_first\anim_spec.json" --json "$OUT\build\morph_first\inspect.json"
python "$SK\scripts\morph_audit.py" --plan "$OUT\build\morph_first\morph.json" `
    --inspect "$OUT\build\morph_first\inspect.json" --json "$OUT\build\morph_first\morph_audit.json"
python "$SK\scripts\render_qa.py" --deck "$OUT\deck_morph_anim.pptx" --out "$OUT\qa" --baseline "$OUT\qa_before"
```

- **四态口径**：每项输出 `PASS / FAIL / INCOMPLETE / EXEMPT`；顶层 `deliverable = (failed == 0 且 requiredMissing 为空)`。退出码 `0` 只代表无 FAIL，**必须同时确认 `deliverable=true`**（`--no-com` 会记 `INCOMPLETE` 且 `deliverable=false`，不可交付；仅跨平台纯静态交付可用 `--static-only` 记 `EXEMPT`）。
- 用 `read_file` 逐页检查 `$OUT\qa\slide-*.png`，并对照 `references/qa-checklist.md`。
- 如需真实放映抓帧验 Morph 位移，在未锁屏交互式 Windows 桌面运行 `scripts/retrofit/probe_motion.py --strict-motion`。完整退出码与指标阈值见 `references/motion-and-qa.md`。

---

## 改造现有 Deck 与局部保真修改

- **存量 PPTX 补角色与加动效**：无需走第 1–3 步，直接运行 `morph_first.py`（不传 `--inventory` 会自动调用 `retrofit/inventory.py` 补角色名并走 C-lite 链路）。
- **retrofit 工具组（`scripts/retrofit/`）**：`inventory.py`（按相对几何补角色与单元）、`spec_fixups.py`（动效一致性修复）、`probe_motion.py`（真放映抓帧验证）、`photo_hunt.py`（多源配图检索，`--provider wikimedia,local,unsplash,pexels,ai_image` 或 `auto`，支持 `--manifest` 复用 Step 0 源图，输出裁切联系表与 `credits.json`，显式传 `--raw "$OUT\photos_raw"`）。详见 `scripts/retrofit/README.md` 与 `references/motion-and-qa.md`。
- **局部外科保真修改（Preserve-Edit）**：用户要求“只改几页、其余页面/母版/SmartArt/动画字节级原封不动”时使用 `patch_deck.py`：

```powershell
# 局部指令 JSON（replace_text / replace_table / replace_image / 删形状并清 p:spTgt / notes / replace_slide）
python "$SK\scripts\patch_deck.py" --deck "$OUT\corp.pptx" --out "$OUT\corp_patched.pptx" --pages 2,5 --ops "$OUT\patch_ops.json"
# 或用 brief.json 指定页替换，其余页 OOXML 原样保留
python "$SK\scripts\patch_deck.py" --deck "$OUT\corp.pptx" --out "$OUT\corp_patched.pptx" --pages 3,7 --brief "$OUT\brief.json"
```

修改后配合 `render_qa.py --baseline ... --threshold 0` 确认未改页像素差异严格 `0.000%`。

---

## 换什么，改哪里

| 需求 | 改什么 | 不改什么 |
|---|---|---|
| 换内容 / 增减页数 | `brief.json` 的 `pages`（动效自动适配） | 引擎、主题、版式脚本 |
| 换配色/风格/模板 | 重跑 `template_hub.py search` 确认后换 `--template-id`（或 `--brand-theme`） | 简报结构、动效 |
| 换公司本地模板 | `template_hub.py import --file <corp.pptx>` 入库并绑定 `--template-id` | 简报结构 |
| 换动效风格/节奏 | `--profile` 或 `--choreo auto/off`（`--order`/`stagger_ms` 仅 off 生效） | 主题、版式、角色 |
| 加贯穿式平滑 | 默认 `morph_first.py`；手写时改 `morph.json` + `morph_apply.py` | 简报、版式、主题 |
| 加新页面/图表类型 | `archetypes.py` 注册函数；`native_chart_kit.py` / `chart_kit.py` 扩分支 | 其他版式、动效 |

---

## 红线（全部必须遵守）

1. **先副本、后覆盖**：所有写入先在 `.work.pptx` 上做，校验通过再替换；原文件留 `.pre-anim.pptx` 备份。
2. **删形状前先删它的动画**：悬空 `p:spTgt` 会让 PowerPoint 拒绝打开文件。
3. **方向先于时长**：设置 `EffectParameters.Direction` 会把时长重置，顺序反了时长就错。
4. **判类型只信 COM**：OOXML `presetID` 与 `EffectType` 不是一套编号（Rise Up 是 37/34）。
5. **路径一律绝对**：COM 的 `Open`/`SaveAs` 收到相对路径会失败。
6. **不采信执行者自述**：交付前自己跑 `inspect_deck.py`，退出码 0 只表示无 FAIL，必须同时核对 `deliverable=true` 与 `incomplete=0`。
7. **不用静态截图判断动效**：静态渲染只查版式；动效靠 `inspect_deck.py` 含 COM 校验，交付时须写明「动效节奏未经人工观看」，需要时由用户放映确认。
8. **平滑只认 p159**：`p14:morph` 会被 PowerPoint 静默丢弃；用 COM `EntryEffect=3954` 写 canonical XML。
9. **图片与形状之间不会 Morph**：贯穿元素统一成 `p:sp`；图片用同尺寸 `a:blipFill` 换壳，渲染不变。
10. **目标端不能有入场**：入场让形状在 t=0 隐藏，平滑接不住；链的起点补一个同拍入场。
11. **自洽不等于覆盖**：交付前 `entrance_coverage` 必须 clean，未入画的可见形状要么补效果，要么写进 `allowedStatic`。
12. **占位与降级不可交付**：存在 `a_bg_ph` / `a_bg_ph_t` / `c_fig*_ph` / `c_svg_ph` / `c_tbl_ph` 占位、`deck_shapes.json` 的 `warnings[]` 非空或 `degraded=true` 一律判 FAIL，`deliverable=false` 不得交付，`--no-com` 也不豁免。
13. **选模必经人工确认，且严禁位图模板**：第 2 步生成 `candidates_contact.jpg` 后必须呈现给用户明确选定才可 `fetch --pick` 建页，禁止静默盲选或擅自跳过；全链路严禁整页位图/位图色板模板（可编辑页占比 `<30%` 或为 0 一律硬拦截）。

---

## 需要更细时（按需查阅）

- `references/template-planb.md`：7 大在线源与本地库规则、槽位绑定、建页降级契约、Preview Studio、`--static-only` 与配音。
- `references/motion-and-qa.md`：`morph_first.py` 完整开关表、组件编排细则、拆步命令、四态退出码、`probe_motion.py` 指标与手工 `shapes.json` 脚本。
- `references/schemas.md`：brief / theme / profile / spec / morph 完整字段与版式槽位。
- `references/svg-contract.md`：受控 SVG → 原生 DrawingML 编译契约、主题令牌与动效语义标注。
- `references/morph.md`：贯穿式平滑原理、组件规则、排错表与真放映抓帧。
- `references/qa-checklist.md`：交付前逐条检查清单。
- `references/pitfalls.md`：工程事故记忆，改脚本前先读。
- `assets/brief.sample.json` / `assets/brief.hybrid_v2.sample.json` / `assets/sample_arch.svg` / `assets/morph.sample.json`：官方样稿与模板。

---

## 最短可用命令链

```powershell
# 1) 并发检索在线原生可编辑源与本地库（展示 candidates_contact.jpg 给用户，等待确认编号）
python "$SK\scripts\template_hub.py" search --q "自然 科普 动物" --source all --limit 20 --out "$OUT\build\tpl_search"

# 2) 用户确认后拉取模板入库并自动建索引
python "$SK\scripts\template_hub.py" fetch --from-search "$OUT\build\tpl_search\candidates.json" --pick <用户确认编号>

# 3) 方案 B 混合建页
python "$SK\scripts\build_deck.py" --brief "$OUT\brief.json" --template-id "<template_id>" --out "$OUT\sample.pptx"

# 4) 默认：Morph 主转场 + 剩余形状动画（含自动验收）
python "$SK\scripts\morph_first.py" --deck "$OUT\sample.pptx" `
    --inventory "$OUT\build\deck_shapes.json" `
    --out "$OUT\sample_morph_anim.pptx" --work "$OUT\build\morph_first" `
    --profile restrained --duration 0.6

# 5) 复验与逐页渲染审图
python "$SK\scripts\inspect_deck.py" --deck "$OUT\sample_morph_anim.pptx" `
    --spec "$OUT\build\morph_first\anim_spec.json" --json "$OUT\build\morph_first\inspect.json"
python "$SK\scripts\morph_audit.py" --plan "$OUT\build\morph_first\morph.json" `
    --inspect "$OUT\build\morph_first\inspect.json" --json "$OUT\build\morph_first\morph_audit.json"
python "$SK\scripts\render_qa.py" --deck "$OUT\sample_morph_anim.pptx" --out "$OUT\qa"
```
