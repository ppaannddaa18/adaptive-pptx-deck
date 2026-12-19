---
name: adaptive-pptx-deck
description: 制作、改造或重排版 PPT/PPTX 幻灯片（换模板、主题配色、动效、图表）时使用。
---

# 自适应 PPTX 生产线

这套技能把「做一份能交付的演示文稿」拆成三层：**引擎**（不随主题变）、**主题/模板**（换风格只换模板或 JSON）、**简报**（换内容只换 JSON）。页数由简报的 `pages` 数组决定，没有固定模板页数。

核心约定只有一条：**每个可见形状都有角色名**（`t_title`、`b_p0`、`c_fig`…）。版式、动效、校验、改主题都靠它对齐。

## 快速体检与起点

```powershell
# PowerShell（Windows）；macOS/Linux 用 bash/zsh 改写为 SK="$HOME/.gemini/config/plugins/adaptive-pptx-deck/skills/adaptive-pptx-deck"
$SK = "$HOME\.gemini\config\plugins\adaptive-pptx-deck\skills\adaptive-pptx-deck"   # 技能目录，只读
$OUT = "<工作区绝对路径>\out"   # 产物目录，必须是绝对路径；无活跃工作区时用 $HOME\.gemini\antigravity\scratch\<project>\out

python "$SK\scripts\guide.py" doctor                  # 检查依赖、PowerPoint、字体与 4 套主题/母版
python "$SK\scripts\guide.py" demo --out "$OUT\demo"  # 用内置 15 页示例跑通全链路（默认 C-lite；可选 --pure-anim / --static-only）
python "$SK\scripts\guide.py" init --out "$OUT" --yes # 生成起点 brief.json（可传 --title/--pages/--theme/--template/--no-data）
python "$SK\scripts\guide.py" lint --out "$OUT"       # 建页前内容体检（Action Title / 反黑话 / 反均质 / 数据溯源）
python "$SK\scripts\guide.py" next --out "$OUT"       # 任何一步不确定做什么时先跑这条
```

- **先决条件**：Python 3.9+（`python-pptx`、`Pillow`、`matplotlib`、`pymupdf`、`lxml`）；中文字体建议装 `Noto Sans SC`（缺失会自动回退）。
- **Windows + PowerPoint COM**：动效写入与 COM 校验需要桌面版 Microsoft PowerPoint。无 PowerPoint 或纯静态交付时用 `--static-only`（严审结构/占位/告警/悬空引用，仅将动效与 COM 登记为 `EXEMPT`）。
- **路径约定**：不要 `cd` 进技能目录运行，产物不得写进 `$SK`；COM 只认绝对路径（红线 5），`$OUT` 必须为绝对路径。

## 四道质量确认门禁（执行与验收分工）

在 Antigravity 中由当前主智能体通过 `run_command` 非交互执行全部步骤（`init` 加 `--yes` 或传参数），并在以下**四道可能改变成品质量的关键门禁**停下向用户确认。**免重复原则**：若用户在首轮提示中已明确指定某项选择，直接执行对应项，不再重复追问。

1. **门禁 1 · 开工前需求与路径确认**：开工前与用户确认未明确的项——
   - **执行路径**：新建全套（是否先跑第 0 步 `ingest` 解析源文档，或直接写 `brief.json`）、存量 PPTX 改造补动效（`retrofit` 直入第 4 步），还是局部外科保真修改（`patch_deck.py` 仅改指定页）。
   - **视觉与建页预期**：模板调性、是否用 `--brand-theme` 重映射品牌色、图表形态（默认 `native` 原生可编辑 vs `png`）、是否需配音（`narration_sync.py --with-narration --embed-audio`）；文案超模板容量时默认优先「保结论完整（微扩标题/回退引擎）」，**严禁为迁就窄槽位把结论句砍成标签词**。
   - **动效初步意向**：四选一——① Morph + 页内动画（默认）、② 仅保留平滑 Morph（`--no-anim`）、③ 纯动画无 Morph（`--pure-anim`）、④ 纯静态交付（跳过第 4 步，`--static-only`）；若含动效，顺带确认档位（`restrained` / `energetic`）与左边缘进度轨（默认开启 vs `--no-rail`）。
2. **门禁 2 · 内容论证链 + 选模看图确认（强制）**：完成 `brief.json` 且通过 `brief_lint.py`、并用 `template_hub.py search` 生成 `candidates_contact.jpg` 后，**必须在同一轮停下向用户呈现并等待明确答复**：① 逐页 **Action Title 论证链 + 原型 + 数据口径** 摘要（确认结论立场与页序无偏，避免建完页整套返工）；② 经 `read_file` 筛选的 3–6 个原生可编辑模板候选（附编号、来源、许可与风格）。**待用户确认大纲与模板编号后**再执行 `fetch --pick` 与建页（若使用内置主题/本地母版跳过选模，也须在建页前单独确认逐页 Action Title 论证链）；严禁静默盲选或擅自退回内置主题。
3. **门禁 3 · 建页后静态审图 + 第 4 步动效终确认**：第 3 步建完后先跑 `render_qa.py` 并用 `read_file` 逐页检查 `slide-*.png`，向用户汇报页面布局、模板回退情况与关键视觉效果，**最终确认第 4 步动效模式、档位与 `--no-rail`** 后再执行 `morph_first.py`（存量 `retrofit` 直入第 4 步前同样须确认此项）。
4. **门禁 4 · 质量与数据降级止损门禁**：运行中若触发可能降低成品质量或可信度的降级事件——缺包需安装、缺 PowerPoint COM 需降级 `--static-only`、模板回退率过高、配图检索无果需改 `ai_image`/无图降级、**无真实源数据或 `UNVERIFIED_NUMBER` 需改定性页/补数/授权 `illustrative` 假设测算、或需 `--allow-terms` 放行源词**——必须立即停下如实说明影响并征得用户同意，**严禁擅自加 `data_mode: "illustrative"` 编造数字、擅自放行黑话或静默降级交付**。

- **交付校验**：交付前复跑 `inspect_deck.py`（及 Morph 模式的 `morph_audit.py`），退出码 `0` 且 `deliverable=true`、`incomplete=0` 才算通过（红线 6）；用 `read_file` 逐页检查 `slide-*.png`；交付时写明「动效节奏未经人工观看」（红线 7）。

---

## 五步流程（含 Step 0 源材料接入）

### 第 0 步：源材料解析与策略蓝图（有 PDF/DOCX/PPTX/网页时推荐先跑）

```powershell
python "$SK\scripts\guide.py" ingest --input "<源文档.pdf>" --input "<补充.docx>" --out "$OUT" --outline --title "演示文稿标题"
python "$SK\scripts\guide.py" outline --out "$OUT"   # 单独重生成 $OUT\source\design_spec.md
```

- `ingest_source.py` 提取正文（`source_bundle.md`）、表格、带量纲量化台账（`data_facts.json`，`F001..`）及有效配图（`assets_manifest.json`，自动剔除 `<150px` 垃圾图、纯色块与页眉 logo）。
- `design_spec.md` 给出逐页原型、三路路由建议（硬性把关 `svg` 比例 ≤ 30%）及需补配图清单。

### 第 1 步：写简报（`brief.json`）并过内容体检（`brief_lint.py`）

详细字段见 `references/schemas.md`，写作铁律见 `references/content-craft.md`。动代码前守住四件事：

1. **结论式标题（Action Title）**：除 `cover`/`section`/`agenda`/`closing`/`quote` 外，每页 `title` 必须是完整判断句（回答 So What，14–34 字，可两行），严禁满屏《市场分析》《落地保障》《核心指标》类标签或《怎么选》类空疑问。
2. **去 AI 腔与反均质**：禁用「赋能/抓手/闭环/底层逻辑/协同增效/全方位提升」等黑话与「不是 X，而是 Y」套路；打破每条都写 30 字的齐平排比，善用条目级 `"emphasis": true` 拉开主次详略，绝不为凑齐格子硬编要点。
3. **17 种版式原型与三路混合编排**：`cover / section / agenda / kpis / split / process / steps / compare / timeline / bullets / closing / quote / bignumber / grid / matrix / table / svg`。
   - **三路路由**：封面/章节/叙事页（65–85%）走 `template` 克隆原页或标准 `engine`；数据密集页（`kpis`/`matrix`/`compare`/`table`/含 `charts`）走 `engine`（默认输出 **PowerPoint 原生可编辑图表与表格**，含 `band` 阴影带或 `render: "png"` 时自动回退 `matplotlib` PNG；`process`/`steps`/`grid` 支持 `icon` 离线矢量图标）；复杂架构/拓扑/信息图（15–35%）走 `archetype: "svg"`（经 `svg_lint.py` → `svg_to_dml.py` 扁平编译为原生 DrawingML，见 `references/svg-contract.md`）。
   - **页面控制参数**：`flip`、`highlight`、`current`、`lead`、`emphasis`（`process`/`bullets`/`steps`/`grid` 主重点高亮）、`data_mode`（`"sourced"|"illustrative"`）、`fact_refs[]`、顶层 `nav`、`notes`、`side_image`、`bg_mode`（默认 `"native"`）、`chrome`、顶层 `chart_render`（默认 `"native"`）。
4. **数据边界与建页前体检**：有 Step 0 `data_facts.json` 时数字必须可溯源；无源数据时禁编趋势曲线或大数字（改用定性版式，仅演示测算可显式标 `"data_mode": "illustrative"` 并在脚注披露）。写完立即运行内容体检，清零全部 `FAIL` 后再建页：

```powershell
python "$SK\scripts\brief_lint.py" --brief "$OUT\brief.json" --json "$OUT\build\brief_lint.json"
```

### 第 2 步：挑选并绑定在线/本地模板（方案 B · 门禁 2）

```powershell
# 2.1 七大在线原生可编辑源（slidescarnival/presentationgo/thepopp/googleslidesthemes/slidesmania/allppt/showeet）+ local 并发检索
python "$SK\scripts\template_hub.py" search --q "自然 科普 动物" --source all `
    --local-dir "<可选项目本地模板目录>" --limit 20 --out "$OUT\build\tpl_search"
```

用 `read_file` 查看 `$OUT\build\tpl_search\candidates_contact.jpg`，按**门禁 2** 呈现 3–6 个原生可编辑候选并等待用户确认编号后再拉取：

```powershell
# 2.2 拉取选定模板入全局库 (~/.adaptive-pptx/templates/) 并自动校验可编辑性 + 建索引与 WCAG 主题
python "$SK\scripts\template_hub.py" fetch --from-search "$OUT\build\tpl_search\candidates.json" --pick <用户确认编号或ID>

# 或：导入用户提供的本地 .pptx / .potx / .zip 模板（整页位图自动拒收）
python "$SK\scripts\template_hub.py" import --file "<本地模板绝对路径>" --name "local_custom" --tags "商务,汇报"

# （可选）查看 contact.jpg 微调页标注并标记 reviewed=true
python "$SK\scripts\template_index.py" --dir "$HOME\.adaptive-pptx\templates\library\<template_id>" `
    --set-slide 3=agenda --set-slide 14=aux --mark-reviewed
```

- **全链路模板准入硬校验**：`fetch`/`import`/`template_index`/`build_deck`/`local` 五道关口检测原生可编辑文本页占比（`<30%` 或为 0），并拦截 1 页模板及含 `UNAUTHORIZED COPY` / `This file was copied without permission` 提示页，直接拒收并回滚。
- 评分规则、槽位匹配、中文防溢出回退及 `<p:bg>` 继承细则见 `references/template-planb.md`。

### 第 3 步：建页（建完过门禁 3）

```powershell
# 绑定确认的 template_id 执行三路混合建页（也可写进 brief.json 顶层 "templateId"；加 --strict-content 强制阻断内容 FAIL）
python "$SK\scripts\build_deck.py" --brief "$OUT\brief.json" --template-id "<template_id>" --strict-content --out "$OUT\deck.pptx"

# Brand / Layout 解耦混搭：借用版式，重映射品牌色与字体（先校验 WCAG）
python "$SK\scripts\template_hub.py" brand-check --brand-theme navy-gold --template-id "<template_id>"
python "$SK\scripts\build_deck.py" --brief "$OUT\brief.json" --template-id "<template_id>" --brand-theme navy-gold --out "$OUT\deck.pptx"
```

- 产物：`out/deck.pptx` 与 `out/build/deck_shapes.json`（`formatVersion: 2`，`geometryUnit: "pt"`）。
- 任何缺图/坏图/非法数据/表格或 SVG 失败都会记录 `warnings[]`、置 `degraded=true` 并画占位形状（`a_bg_ph`/`c_fig*_ph`/`c_tbl_ph`/`c_svg_ph`），**占位或降级稿不可交付**。
- `--pages 2,5` 仅局部预览，交付前必须全量重建。预览工作台（`preview_studio.py`）、`--static-only` 与配音（`narration_sync.py --with-narration --embed-audio`）细则见 `references/template-planb.md`。
- 建完后先执行 `render_qa.py` 静态审图并走**门禁 3** 确认第 4 步动效方案。

### 第 4 步：动效（按门禁 3 确认的模式执行）

```powershell
# 模式 ① Morph 平滑 + 页内动画（默认）
python "$SK\scripts\morph_first.py" `
    --deck "$OUT\deck.pptx" --inventory "$OUT\build\deck_shapes.json" `
    --out "$OUT\deck_morph_anim.pptx" --work "$OUT\build\morph_first" `
    --profile restrained --duration 0.6 --rail-color D99A2B

# 模式 ② 仅保留平滑 Morph（--no-anim，验收自动走 --morph-only）
# python "$SK\scripts\morph_first.py" --deck "$OUT\deck.pptx" --inventory "$OUT\build\deck_shapes.json" --out "$OUT\deck_morph.pptx" --work "$OUT\build\morph_only" --no-anim --duration 0.6

# 模式 ③ 纯动画无平滑（--pure-anim，默认 450ms <p:fade> 翻页 + 逐元素入场）
# python "$SK\scripts\morph_first.py" --deck "$OUT\deck.pptx" --inventory "$OUT\build\deck_shapes.json" --out "$OUT\deck_anim.pptx" --work "$OUT\build\pure_anim" --pure-anim --profile restrained

# 模式 ④ 纯静态交付：跳过第 4 步，第 5 步直接对 deck.pptx 跑 inspect_deck.py --static-only
```

- `morph_first.py` 内部按固定 C-lite 顺序执行：**`morph_plan.py` 定轨 → `motion_spec.py --morph-plan` 排剩余动画 → 合并单次 PowerPoint COM 会话写入 Morph + 动画并同步 spec → 自动跑 `inspect_deck.py` + `morph_audit.py`（复用 COM 快照）**，且若报告 `deliverable=false` 默认直接以 `rc=1` 拦截交付。
- 常用开关：`--inventory`（技能建页务必传入）、`--profile restrained|energetic`、`--no-rail`、`--no-bg`、`--no-anim`、`--pure-anim`、`--anim-first`（旧顺序兼容）、`--skip-verify`（仅排错，不可交付）。
- 完整开关表、拆步排错、组件保护规则见 `references/motion-and-qa.md` 与 `references/morph.md`。

### 第 5 步：验收与视觉渲染 QA

`morph_first.py` 已默认运行前两条；手工拆步或交付前复验请单独执行：

```powershell
python "$SK\scripts\inspect_deck.py" --deck "$OUT\deck_morph_anim.pptx" `
    --spec "$OUT\build\morph_first\anim_spec.json" --json "$OUT\build\morph_first\inspect.json"
python "$SK\scripts\morph_audit.py" --plan "$OUT\build\morph_first\morph.json" `
    --inspect "$OUT\build\morph_first\inspect.json" --json "$OUT\build\morph_first\morph_audit.json"
python "$SK\scripts\render_qa.py" --deck "$OUT\deck_morph_anim.pptx" --out "$OUT\qa" --baseline "$OUT\qa_before"
```

- **四态口径**：每项输出 `PASS / FAIL / INCOMPLETE / EXEMPT`；顶层 `deliverable = (failed == 0 且 requiredMissing 为空)`。退出码 `0` 只代表无 FAIL，**必须同时确认 `deliverable=true` 且 `incomplete=0`**。
- 用 `read_file` 逐页检查 `$OUT\qa\slide-*.png`，对照 `references/qa-checklist.md`。
- 如需真放映抓帧验 Morph 位移，在未锁屏交互式 Windows 桌面运行 `scripts/retrofit/probe_motion.py --strict-motion`（详参 `references/motion-and-qa.md`）。

---

## 改造现有 Deck 与局部保真修改

- **存量 PPTX 补角色与加动效**：无需走第 1–3 步，走**门禁 3** 确认动效模式后直接运行 `morph_first.py`（不传 `--inventory` 会自动调用 `retrofit/inventory.py` 补角色名）。
- **retrofit 工具组（`scripts/retrofit/`）**：`inventory.py`（补角色与单元）、`spec_fixups.py`（动效一致性修复）、`probe_motion.py`（真放映抓帧）、`photo_hunt.py`（多源配图检索 `--provider wikimedia,local,unsplash,pexels,ai_image|auto`，支持 `--manifest` 复用 Step 0 源图，输出联系表与 `credits.json`，显式传 `--raw "$OUT\photos_raw"`）。详见 `scripts/retrofit/README.md`。
- **局部外科保真修改（Preserve-Edit）**：用户要求“只改几页、其余页面/母版/SmartArt/动画原封不动”时使用 `patch_deck.py`：

```powershell
python "$SK\scripts\patch_deck.py" --deck "$OUT\corp.pptx" --out "$OUT\corp_patched.pptx" --pages 2,5 --ops "$OUT\patch_ops.json"
python "$SK\scripts\patch_deck.py" --deck "$OUT\corp.pptx" --out "$OUT\corp_patched.pptx" --pages 3,7 --brief "$OUT\brief.json"
```

修改后配合 `render_qa.py --baseline ... --threshold 0` 确认未改页差异严格 `0.000%`。

---

## 换什么，改哪里

| 需求 | 改什么 | 不改什么 |
|---|---|---|
| 换内容 / 增减页数 | `brief.json` 的 `pages`（动效自动适配） | 引擎、主题、版式脚本 |
| 换配色/风格/模板 | 重跑 `template_hub.py search` 确认后换 `--template-id`（或 `--brand-theme`） | 简报结构、动效 |
| 换公司本地模板 | `template_hub.py import --file <corp.pptx>` 入库并绑定 `--template-id` | 简报结构 |
| 换动效风格/节奏 | `--profile` 或 `--choreo auto/off`（`--order`/`stagger_ms` 仅 off 生效） | 主题、版式、角色 |
| 加贯穿式平滑 | 默认 `morph_first.py`；手写时改 `morph.json` + `morph_apply.py` | 简报、版式、主题 |
| 加新页面/图表类型 | `scripts/archetypes/` 注册函数；`native_chart_kit.py` / `chart_kit.py` 扩分支 | 其他版式、动效 |

---

## 红线（全部必须遵守）

1. **先副本、后覆盖**：所有写入先在工作副本上做，校验通过再原子替换；原文件留 `.pre-anim.pptx` / `.pre-morph.pptx` 备份。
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
13. **选模必经人工确认，且严禁位图/异常模板**：第 2 步生成 `candidates_contact.jpg` 后必须呈现给用户明确选定才可 `fetch --pick` 建页，禁止静默盲选或擅自跳过；全链路严禁整页位图模板（可编辑页占比 `<30%` 或为 0）、1 页模板及含 `UNAUTHORIZED COPY` / `This file was copied without permission` 提示页的文件，一律硬拦截拒收。
14. **四道质量门禁必经用户确认**：凡可能改变成品质量或数据可信度的关键节点——需求/风格/路径（门禁 1）、逐页 Action Title 论证链与模板选定（门禁 2）、建页审图与动效终确认（门禁 3）、依赖安装/工程降级/数据缺口与 `illustrative` 或 `--allow-terms` 豁免（门禁 4）——均须停下征得用户同意再执行（首轮已明示的项免重复追问）。
15. **内容与逻辑底线（建页前过 `brief_lint.py`）**：正文页严禁标签式标题、AI 黑话套话（「赋能/抓手/闭环/底层逻辑/不是X而是Y」）、均质凑格与无溯源编造数据；建页前必须运行 `brief_lint.py` 并清零所有 `FAIL`，且不得未经用户同意擅自标 `data_mode: "illustrative"` 或 `--allow-terms` 绕过门禁。

---

## 需要更细时（按需查阅）

- `references/content-craft.md`：Action Title 结论式标题、去 AI 腔禁词表、反均质化详略与数据溯源写作契约。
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
# 0) 写完 brief.json 后先过内容质量体检（清零 FAIL；遇数据缺口/需 illustrative/allow-terms 须走门禁 4 询问用户）
python "$SK\scripts\brief_lint.py" --brief "$OUT\brief.json" --json "$OUT\build\brief_lint.json"

# 1) 并发检索在线原生可编辑源与本地库，生成联系表
python "$SK\scripts\template_hub.py" search --q "自然 科普 动物" --source all --limit 20 --out "$OUT\build\tpl_search"
# ⏸ [门禁 2 强制暂停] 呈现「逐页 Action Title 论证链 + 3–6 个模板候选（查看 candidates_contact.jpg）」，等待用户明确确认后再继续！

# 2) 用户确认大纲与模板编号后拉取入库并自动建索引
python "$SK\scripts\template_hub.py" fetch --from-search "$OUT\build\tpl_search\candidates.json" --pick <用户确认编号>

# 3) 方案 B 混合建页（带 --strict-content 内容硬门禁）+ 静态审图
python "$SK\scripts\build_deck.py" --brief "$OUT\brief.json" --template-id "<template_id>" --strict-content --out "$OUT\deck.pptx"
python "$SK\scripts\render_qa.py" --deck "$OUT\deck.pptx" --out "$OUT\qa_before"
# ⏸ [门禁 3 强制暂停] 用 read_file 逐页审图并向用户汇报，最终确认动效模式、档位与 --no-rail 后再继续！

# 4) 按门禁 3 用户确认的动效模式执行（默认 Morph+动画；若选仅平滑加 --no-anim，纯动画加 --pure-anim，纯静态则跳过本步）
python "$SK\scripts\morph_first.py" --deck "$OUT\deck.pptx" `
    --inventory "$OUT\build\deck_shapes.json" `
    --out "$OUT\deck_morph_anim.pptx" --work "$OUT\build\morph_first" `
    --profile restrained --duration 0.6

# 5) 复验与逐页渲染审图（纯静态模式改用 inspect_deck.py --deck "$OUT\deck.pptx" --static-only）
python "$SK\scripts\inspect_deck.py" --deck "$OUT\deck_morph_anim.pptx" `
    --spec "$OUT\build\morph_first\anim_spec.json" --json "$OUT\build\morph_first\inspect.json"
python "$SK\scripts\morph_audit.py" --plan "$OUT\build\morph_first\morph.json" `
    --inspect "$OUT\build\morph_first\inspect.json" --json "$OUT\build\morph_first\morph_audit.json"
python "$SK\scripts\render_qa.py" --deck "$OUT\deck_morph_anim.pptx" --out "$OUT\qa" --baseline "$OUT\qa_before"
```
