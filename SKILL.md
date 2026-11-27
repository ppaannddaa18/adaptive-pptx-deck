---
name: adaptive-pptx-deck
description: 制作、重做或改造 PowerPoint 演示文稿时使用。只要用户提到 PPT、PPTX、幻灯片、演示文稿、汇报材料、deck、slides，或要求换模板、换主题、换配色、改页数、加动画、放图表、配照片、统一排版、批量改版，都应使用本技能。它把建页、素材、动效、校验拆成可复用的引擎与主题包，支持从零生成、套用现有模板、任意页数，以及「整页一次性播放、无点击」的入场动效，并带有可自动执行的严格校验。
---

# 自适应 PPTX 生产线

这套技能把「做一份能交付的演示文稿」拆成三层：**引擎**（不随主题变）、**主题包**（换风格只换 JSON）、**简报**（换内容只换 JSON）。页数由简报的页数组决定，没有固定模板页数。

核心约定只有一条：**每个可见形状都有角色名**（`t_title`、`b_p0`、`c_fig`…）。版式、动效、校验、改主题都靠它对齐。

## 第一次用：先跑通，再动内容

```powershell
$SK = "$HOME\.gemini\config\plugins\zcode-migrated\skills\adaptive-pptx-deck"
$OUT = "<工作区绝对路径>\out"   # 无活跃工作区时用 $HOME\.gemini\antigravity\scratch\<project>\out

python "$SK\scripts\guide.py" doctor                 # 检查依赖、PowerPoint、字体与 4 套主题/母版
python "$SK\scripts\guide.py" demo --out "$OUT\demo"  # 用内置 15 页示例跑通全链路
```

`doctor` 会把缺什么、怎么补直接打出来；`demo` 会依次建页、写动画、严格校验、渲染，最后告诉你成品在哪。

看完 demo，生成自己的起点（占位内容，直接能跑）：

```powershell
python "$SK\scripts\guide.py" init --out "$OUT"
```

它会问标题、副标题、页数，写出 `$OUT\brief.json`（主题可用 `--theme` 指定，默认推荐走方案 B 模板库）。把每页的标题和正文换成真实材料，再按下面的步骤走。非交互环境（脚本、子智能体）加 `--yes`，或用 `--title/--pages/--theme` 直接给值。

任何一步不确定当前该做什么：

```powershell
python "$SK\scripts\guide.py" next --out "$OUT"
```

它根据已有产物告诉你下一条命令；卡住时先跑这一条，不要凭记忆猜。

## 先决条件

- Python 3.9+，依赖：`python-pptx`、`Pillow`、`matplotlib`、`pymupdf`。
- Windows + Microsoft PowerPoint（动效写入 `motion_apply.py` 与 COM 校验需要）。没有 PowerPoint 时，建页和静态交付可用：运行 `inspect_deck.py --static-only` 会严审结构/占位/构建告警/悬空引用并将动效与 COM 登记为 `EXEMPT`（跨平台静态交付口径）；普通动效模式缺少 PowerPoint 时 COM 检查会失败——要如实告诉用户。
- 中文字体建议装 `Noto Sans SC`；主题里可换成机器上已有的字体。图表会自动回退到可用字体。

```powershell
$SK = "$HOME\.gemini\config\plugins\zcode-migrated\skills\adaptive-pptx-deck"   # 技能目录，只读
$OUT = "<工作区绝对路径>\out"   # 产物目录，必须是绝对路径；无活跃工作区时用 $HOME\.gemini\antigravity\scratch\<project>\out
```

路径约定：下文命令里的 `scripts\...`、`assets\...` 都指 `$SK\scripts\...`、`$SK\assets\...`；`out\...` 都指 `$OUT\...`。不要 `cd` 进技能目录运行，产物不得写进技能目录。COM 只认绝对路径（见红线 5），所以 `$OUT` 必须是绝对路径；当没有活跃工作区时，使用 `$HOME\.gemini\antigravity\scratch\<project>\out`。

## 执行与验收分工

在 Antigravity 中由当前主智能体直接执行全部步骤：
- 通过 `run_command` 直接调用 `guide.py doctor/init/next`、`template_hub.py`、`template_index.py`、`build_deck.py`、`motion_spec.py`/`motion_apply.py`、`morph_*.py`、`inspect_deck.py`、`render_qa.py`。非交互运行，`init` 加 `--yes` 或用 `--title/--pages` 给值。
- **第 2 步选模门禁（强制人工确认）**：默认必须通过 `template_hub.py search` 检索并挑选数个高质量在线/本地候选模板，生成带封面缩略图的 `candidates_contact.jpg` 与候选清单呈现给用户，**必须等待用户明确确认选定具体模板后**，才可执行 `fetch --pick` 并进入第 3 步建页；严禁跳过选模盲选，也不要主动推荐或擅自退回内置主题。
- `doctor` 报缺依赖时，向用户列出缺失的包，先征得用户同意再安装，不擅自安装。
- 交付前复跑 `inspect_deck.py`，退出码 0 且报告 `deliverable=true`（无 `requiredMissing`）才算通过（红线 6）；用 `read_file` 直接逐页检查 `render_qa.py` 输出的 `slide-*.png` 完成版面验收；交付时说明动效未经人工观看（红线 7）。

## 五步流程（含 Step 0 源材料接入）

### 第 0 步：源材料解析与策略蓝图（可选，手头有 PDF/DOCX/PPTX/网页时推荐先跑）

```powershell
# 解析 PDF / DOCX / PPTX / HTML / URL / MD / CSV → $OUT\source\source_bundle.md + data_facts.json + assets_manifest.json
python "$SK\scripts\guide.py" ingest --input "<源文档.pdf>" --input "<补充.docx>" --out "$OUT" --outline --title "演示文稿标题"

# 若已先跑 ingest，也可单独生成或重生成策略蓝图 $OUT\source\design_spec.md
python "$SK\scripts\guide.py" outline --out "$OUT"
```

- `ingest_source.py` 复用 PyMuPDF 与纯 Python `zipfile+lxml` 提取正文、表格、带量纲量化台账（`F001..`）及高分辨率有效配图（自动剔除 `<150px` 垃圾小图、纯色块与跨页重复页眉 logo）。
- `design_spec.md` 按内容信号给出逐页原型与三路路由建议（且硬性把关 `svg` 比例 ≤ 30%），以及需补配图清单。

### 第 1 步：写简报（判断层）

把用户材料整理成 `brief.json`。详细字段见 `references/schemas.md`。

先决定三件事，再动代码：

1. **页数与分节**：一个论点一页。页数不需要提前固定，`pages` 有几个就是几页。
2. **每页版式（17 种原型，支持三路混合编排）**：从 `cover / section / agenda / kpis / split / process / steps / compare / timeline / bullets / closing / quote / bignumber / grid / matrix / table / svg` 里选。选不出就说明这一页还没想清楚。
   - **三路路由建议**：封面/章节/叙事页（占全篇 65–85%）走 `template` 克隆原页或标准 `engine` 原型；数据密集页（`kpis` / `matrix` / `compare` / `table` / 含 `charts`）走 `engine`（默认输出 **PowerPoint 原生可编辑图表与表格**，含 `band` 区间阴影带或显式 `render: "png"` 时自动回退 `matplotlib` PNG；`process`/`steps`/`grid` 支持 `icon` 离线矢量图标）；复杂架构图、拓扑图、非对称信息图（建议占全篇 15–35%）走第 3 通道 **`archetype: "svg"`**（受控 SVG 经 `svg_lint.py` 零错放行后由 `svg_to_dml.py` 纯 Python 编译为扁平原生 DrawingML，规范见 `references/svg-contract.md`）。
   - **页面视觉控制参数**：`flip`（左右翻转整幅色块/焦点栏位，默认色块在右以避让左侧 Morph 进度轨）、`highlight`（`compare` 推荐列 `a|b`，默认 `b`；`matrix` 高亮象限 `0..3`）、`current`（`timeline` 当前进度节点索引或阶段名）、`lead`（`kpis` 右侧 5 栏导语）、顶层 `nav`（`section` ≥ 2 页时自动在右上角生成章节导航，设 `false` 关闭；`section` 页可配 `nav_label` 防多章截断）、`notes`（演讲者备注，原生写入备注页）、`side_image`（`agenda`/`steps`/`bullets` 左下角编辑级照片卡，替代重复大号水印）、`bg_mode`（默认 `"native"` 将 `bg_image` + 遮罩烘焙进原生 `<p:bg>` 消除翻页闪烁）、`chrome`（`svg` 页控制 `"full"|"furniture"|"none"`）、顶层 `chart_render`（默认 `"native"`）。
3. **数据边界**：所有数字必须能追到源材料；图表数据写进 `charts`，不要留给模型即兴发挥。

### 第 2 步：挑选并绑定在线/本地模板（默认：方案 B 混合编排，人工确认门禁）

本步是**默认且必需的选模环节**：先从可插拔模板库检索候选并生成带封面缩略图的联系表，向用户展示候选模板，**等待用户人工选择确认后**再下载入库并进入第 3 步。

```powershell
# 2.1 七大在线原生可编辑源 + 本地库并发检索（默认 --limit 20 生成 4×5 联系表，并按 100 分综合质量排序）
python "$SK\scripts\template_hub.py" search --q "自然 科普 动物" --source all `
    --local-dir "<可选项目本地模板目录>" --limit 20 --out "$OUT\build\tpl_search"
```

**停下等待用户确认**：
- 用 `read_file` 查看 `$OUT\build\tpl_search\candidates_contact.jpg`，挑选 3–6 个最契合内容调性的**原生可编辑**候选，连同编号、来源、许可说明（如 `CC BY 4.0` / `CC BY-NC-SA 4.0` / `Free`）、风格特点与联系表路径展示给用户（可通过 `ask_question` 或直接询问），**等用户明确选定后再执行下一步**。
- 如果用户直接提供了自己的本地 `.pptx` / `.potx` / `.zip` 模板，直接导入全局库并确认：

```powershell
# 2.2 拉取用户确认选定的候选模板入全局库（~/.adaptive-pptx/templates/）并自动校验可编辑性 + 建索引与 WCAG 达标主题
python "$SK\scripts\template_hub.py" fetch --from-search "$OUT\build\tpl_search\candidates.json" --pick <用户确认的编号或ID>

# 或：导入用户指定的本地 .pptx / .potx / .zip 模板到全局库（整页位图模板会被自动拒收）
python "$SK\scripts\template_hub.py" import --file "<本地模板绝对路径>" --name "local_custom" --tags "商务,汇报"

# （可选）用 read_file 审阅模板库中的 contact.jpg，按需微调页标注并持久化 reviewed=true
python "$SK\scripts\template_index.py" --dir "$HOME\.adaptive-pptx\templates\library\<template_id>" `
    --set-slide 3=agenda --set-slide 14=aux --mark-reviewed
```

**方案 B 混合编排核心规则（`template_hub.py` + `template_index.py` + `template_bind.py`）**：
- **可插拔原生可编辑 Provider**（`scripts/template_providers/`）：默认内置 **7 大在线原生可编辑源 + 本地库**，并发检索默认返回 **20 格（4×5）** 联系表（超过 24 格自动分页），默认按 **100 分制综合质量排序（`--sort quality`）**（来源设计质量分 45 + 主题相关性 35 + 结构/页数/许可 15 + 站内排位 5，并设单源上限防刷屏；如需轮询可传 `--sort roundrobin`），内置 90+ 高频中英主题扩展词表：
  - `slidescarnival`：实时检索且过滤直链 `/pptx`，尾页脚注自动附加 CC BY 4.0 署名；
  - `presentationgo`：WP REST API 检索 700+ 原生可编辑模板并自动将 `.potx` 无损归一化为 `.pptx`；
  - `thepopp`：日本极简设计工作室（The Power of PowerPoint）约 18–20 套超级母版，单套 80–114+ 页、99% 纯矢量无图可编辑，免费商用免署名；
  - `googleslidesthemes`：259+ 原创 25 页现代编辑风母版（100% 可编辑），sitemap 缓存检索 + 直链 `.pptx`（支持 Google Slides 导出回退）；
  - `slidesmania`：WP REST API 检索创意/教育/科普模板（~300+ 套），通过 Google Slides 直链导出原生 `.pptx`，尾页脚注附加 SlidesMania 署名；
  - `allppt`：WP REST API 检索全行业 840+ 套高页数原生 `.pptx` 直链模板，免费免署名；
  - `showeet`：WP REST API 检索高质感几何商务/信息图模板，自动解包 S3 `.zip` 提取 16:9 `.pptx`，联系表标明 `CC BY-NC-SA 4.0` 并在尾页脚注附加署名；
  - `local`：全局库 `~/.adaptive-pptx/templates/` + `--local-dir` 临时挂载，支持 `.pptx`/`.potx`（`import` 另支持 `.zip`）及零成本内置缩略图预览；导入 Slidesgo 等本地精品母版时自动识别署名/许可与固定辅助页（`Instructions for use` / `Storyset` / `Alternative resources`），并保护高密度矢量封面不被误判为图标素材库。
- **严禁位图模板（全链路硬拦截）**：彻底禁止整页位图/「位图色板」模板；`fetch`、`import`、`template_index.py`、`build_deck.py` 与 `local` 扫描五道关口均自动检测原生可编辑文本页占比（低于 30% 或为 0 直接报错拒绝并自动回滚清理）。
- **人工看图选模门禁**：`search` 必出 `candidates_contact.jpg` 预览图，`fetch` 必须显式传 `--pick`，禁止静默盲选，也不要擅自跳过选模改用其他默认主题。
- **精准槽位与配图保护**：`template_index.py` 使用 `shapePath`（支持递归 `GroupShape`）杜绝同名形状碰撞，自动识别成对 `(item_i_head, item_i_body)` 双层槽位，区分 `photo_slot`（内容照片槽）与 `decor_art`（抽象装饰图）；有图时保留原图异形遮罩原地替换 blob，无图时避开含必需照片槽的模板页（优先改选无图版式或回退引擎），多余未替换照片槽自动移除、缺失配图画规范 `c_fig_ph` 占位以触发门禁。中文回填经本机 `matplotlib` 校验补齐真实中文字体并缩字拟合，仍溢出时记录 `OVERFLOW_FALLBACK` 并自动切回引擎版式重绘。
- **智能三路混合分工与全链路兼容**：叙事/氛围页（封面、章节、目录、要点、图文、步骤、时间线、金句、尾页）优先克隆模板原页（`source="template"`）；高密度数据/图表/表格页（`kpis`、`matrix`、`compare`、`table` 及含 `charts` 的页面）由引擎 `archetypes.py` 按模板色板绘制原生可编辑图表/表格并**自动继承模板内容页的原生 `<p:bg>` 底纹**（`source="engine"`，可设 `inherit_template_bg: false` 关闭）；高自由度架构图/复杂信息图走 `source="svg"`，经 `svg_lint.py` 静态门禁后由 `svg_to_dml.py` 扁平化编译为原生 DrawingML（无 `p:grpSp` 嵌套，保留 `<g data-unit>` 分组元数据）。脚注/页码自动按底边亮度反色（支持单页 `source: "template" | "engine" | "svg"` 覆写）。默认同文档 OOXML 克隆（保持根组 `cNvPr id=1` 规范，预留 `--clone-engine com` 兜底），彻底清除原页旧动画与旧切换，经 `retrofit/inventory.py` 补全角色名写入统一 `deck_shapes.json`，无缝衔接 `morph_first.py`、`inspect_deck.py` 与 `render_qa.py`。离线回归自检可随时运行 `python "$SK\scripts\test_planb_offline.py"`。

### 第 3 步：建页

```powershell
# 绑定第 2 步用户确认选定的 template_id 执行方案 B 混合建页（也可在 brief.json 顶层写 "templateId"）
python "$SK\scripts\build_deck.py" --brief "$OUT\brief.json" `
    --template-id "<template_id>" --out "$OUT\deck.pptx"

# Brand / Layout 解耦混搭：借用上述 template_id 的版式结构，自动重映射为指定品牌主题色与字体（并校验 WCAG）
python "$SK\scripts\template_hub.py" brand-check --brand-theme navy-gold --template-id "<template_id>"
python "$SK\scripts\build_deck.py" --brief "$OUT\brief.json" `
    --template-id "<template_id>" --brand-theme navy-gold --out "$OUT\deck.pptx"
```

#### 本地交互式预览工作台（Preview Studio，可选）

```powershell
python "$SK\scripts\preview_studio.py" --brief "$OUT\brief.json" --out "$OUT" --template-id "<template_id>" --port 8765
```

- 零 Node/npm 依赖（Python 标准库 `http.server`），浏览器内支持：缩略图导航、`svg` 实时矢量预览、`deck_shapes.json` 包围盒叠加、表单编辑 `brief.json`、点击「重建本页」后台执行 `--pages N` 局部重绘，以及画布打点批注（持久化至 `build/review_annotations.json`）。所有修改严格回写源码层，绝不绕过构建链私改 PPTX XML。

#### 跨平台静态交付模式与按需配音（Opt-in）

- **纯静态/非 Windows 交付（`--static-only`）**：macOS/Linux 或客户明确要求无动效时，跑 `guide.py next --out "$OUT" --static-only` 或 `inspect_deck.py --deck "$OUT\deck.pptx" --static-only --json "$OUT\build\audit.json"`，严格校验结构/占位/告警/悬空引用（任一失败仍阻断交付），仅将动效与 COM 登记为 `EXEMPT`（显式豁免而非 `INCOMPLETE`），默认动效模式红线 6 毫不松动。
- **演讲备注配音与自动翻页（Opt-in）**：显式传入 `--with-narration` 时运行 `narration_sync.py` 读取 `notes`，生成逐页 `.srt`、`narration_spec.json` 与可选 `<stem>_narrated.pptx`（不传该开关无任何副作用）。

产物：`out/deck.pptx` 与 `out/build/deck_shapes.json`（逐形状角色与几何）。清单的
`x/y/w/h` 是**点**，顶层显式声明 `formatVersion: 2`、`geometryUnit: "pt"` 与页面尺寸
`widthPt`/`heightPt`；`motion_spec.py` 会先经 `units.normalize_inventory` 换算成英寸再判定，
不要手改成英寸，也不要删掉单位声明。
图表按图框尺寸现场渲染（1pt=1pt），照片按目标尺寸以 200dpi 裁切调色。
图表每组 `series[].values` 必须与 `categories` 等长（不截断、不补零、不广播）；长度不一致会在构建时记 `CHART_DATA` 告警并画占位，原始 `chart_kit.render` 抛 `ValueError`。

构建降级（缺图、坏图/无法识别、未知 scrim 模式、KPI 缺值等）会写进
`out/build/deck_shapes.json` 顶层的 `warnings[]`（格式
`CODE page=… briefPage=… slot=… material=… reason=… action=…`）并把 `degraded` 置 `true`；
图片/表格/SVG 缺失、非法或解码失败还会画出占位形状 `a_bg_ph` / `a_bg_ph_t` / `c_fig*_ph` / `c_tbl_ph` / `c_svg_ph`。
占位或降级稿**不可交付**：`inspect_deck.py` 的 `no_placeholder_shapes` / `build_warnings`
会判 FAIL，`deliverable=false`。源文件读失败、输出写满、缓存提交失败等 I/O 错误会以
rc=1 结束，不会把本次构建当成成功；提交层失败按 `safeio` 的备份回滚处理。

图片 `scrim` 只有显式给出非空对象时才压暗；未声明、`null`、`{}` 都不自动套用主题默认
蒙版，`{"mode": "none"}` 明确关闭。输出缓存包含主题与算法版本，换主题或算法升级不会
复用旧图。

`--pages 2,5` 只用于预览局部：页脚保留简报里的原始页码（如 “2 / 7”），inventory 的
`index` 是输出页序、`briefPage` 是简报原页号。交付前用不带 `--pages` 的命令重建一次。

**门槛**：打开渲染一遍（第 5 步），确认无溢出、无遮挡、无空版式。

### 第 4 步：动效（默认 Morph 优先，动画后补）

默认用一条命令完成「Morph 主转场 + 剩余形状入场动画」：

```powershell
python "$SK\scripts\morph_first.py" `
    --deck "$OUT\deck.pptx" `
    --out "$OUT\deck_morph_anim.pptx" `
    --work "$OUT\build\morph_first" `
    --profile restrained `
    --duration 0.6 `
    --rail-color D99A2B
```

它按固定顺序调现有脚本，视觉上是 **Morph 先、动画后**：

| 顺序 | 做什么 | 关键约束 |
|---|---|---|
| 1. 定轨 | `morph_plan.py` 认报头、补进度轨、挑主视觉块，写 `morph.json` | 轨道逐页连续；默认加 rail |
| 2. 排剩余动画 | `motion_spec.py --morph-plan` 排除轨道形状，只给剩余形状排节拍 | **基于原名**生成；此时还没改名 |
| 3. 写 Morph | `morph_apply.py` 把成员改名成 `!!…`、写 `p159` 切换、同步 spec | 目标端删入场；链起点补 `morph-entry` |
| 4. 写动画 | `motion_apply.py` 把剩余动画写到平滑后的 deck | 不再重跑普通 `motion_spec` |
| 5. 验收 | `inspect_deck.py` + `morph_audit.py`，有 FAIL 退出非 0；INCOMPLETE 不改退出码，交付看 `deliverable` | 默认自动跑 |

主要开关：

| 参数 | 作用 |
|---|---|
| `--deck` / `--out` | 输入稿 / 成品，必须绝对路径；原稿不动 |
| `--inventory` | 可选，已有 `shapes.json` 时传入，避免自动 inventory 重命名 |
| `--profile` / `--duration` | 动效档位 / Morph 切换秒数（默认 `restrained` / `0.6`） |
| `--rail-color` | 进度条颜色，如 `D99A2B`；不传则取短横线主色 |
| `--no-rail` | 不加 `!rail_track` / `!!rail` |
| `--no-bg` | 关闭背景修正（默认把铺满纯色底拉满并写 `<p:bg>`） |
| `--no-anim` | 只做 Morph；验收用 `inspect_deck --morph-only` |
| `--no-component-protect` | 关闭组件保护（调试用；默认开启，防止子元素在 Morph 期间重复入场） |
| `--pure-anim` | 纯动画无 Morph 版：仅写整页入场动画 + 轻量翻页切换（默认 450ms `<p:fade>`）并跑 `inspect_deck` 验收；与 `--no-anim`/`--anim-first` 互斥 |
| `--transition` / `--transition-ms` | 仅 `--pure-anim` 生效：翻页切换类型（`fade|none`，默认 `fade`）与时长毫秒数（默认 `450`） |
| `--anim-first` | 显式走旧顺序「动画先、Morph 后」；与 `--no-anim`/`--pure-anim` 互斥 |
| `--skip-verify` | 跳过自动验收，只用于排错，**不能当交付** |
| `--work` | 构建目录：中间 deck、`morph.json`、同步后的 spec、日志 |

- 未传 `--inventory` 时（所有模式，含 `--no-anim`），入口自动跑 `retrofit/inventory.py`
  给旧稿补角色名；已经是技能建页产物、形状已有角色名时显式传 `--inventory`，不要让
  inventory 再改名。
- `--no-anim` 只跳过动画与多样性检查：`inspect_deck --morph-only` 仍查打开、页数、spec 页集合、
  `entrance_coverage`、点击、target 和 COM。静态比例只有在 spec 顶层显式
  `animMode="morph-only"` 时才允许扣除 `role/reason="morph-only"` 的登记项，并同时输出
  `raw_static_ratio` 与 `intentional_static_count`；普通模式不扣除，正文也不会被叫作家具。
  计划里的链起点入场可以保留，普通入场不允许。它不是放宽验收，也不是「只做 Morph 就免检」。
- `--anim-first` 只用于兼容旧流水线；新稿不要用。旧顺序下 `motion_apply` 会先写动画，
  `morph_apply` 再同步 spec，与默认的 C-lite 不是同一条链路。

- `restrained`：严肃汇报；`energetic`：发布/路演。
- 全部效果 `With Previous`，整页一次性播放，永不产生点击。
- 默认 `--choreo auto`：先按形状名解析组件（卡片、标题、数字、连接线、占位图…），
  把同一逻辑单元（一张 KPI 卡、一行对比、一个步骤）归组，再按页面版式的节拍表
  逐拍入场。规则在 `assets/motion/choreography.json`，profile 只负责风格与预算。
- 效果按「面积分档 + 组件类」自动分配：背景与大图只淡入，页眉擦入，标题全篇统一
  「轻微上浮」签名（`RiseSmall`，约 3.5% 页高）；中小面积卡片可上浮或擦入，
  通栏结论条擦入或上浮，条形正文擦入，数字与标记 Zoom、连接线按流向 Wipe。
  位移/旋转每页有预算（restrained 4 / energetic 5，标题不计），Fly/Float 恒禁用。
- 同页按兄弟组（class+comp）共用一族，并按组序错开族内变体（Fade/Dissolve、Wipe），
  保证效果数 ≥8 的页至少 3 种 effectId；全篇按族占比均衡，配置上限 `familyShareMax`
  为 55%，`family_share` 验收含 2 个百分点的容差（有效上限 57%，detail 写 `limit=`），
  同版式多页的族签名不重复。`rotate`（GrowAndTurn）只在 energetic 的比例均衡触发。
- 同一单元只留一个位移手势：单元内有多个位移成员（`rise/float/rotate/fly/zoom`）时只保留领头，
  其余降级 `fade`；单元底板只淡入时成员禁止 `Rise/Zoom`。`title` 单元例外（双行标题同拍）。
  跟随成员压到 15ms 间距，避免「卡片飞入、文字另起一拍」。
- 延迟不再是一条平铺的 (y, x) 递增：同一单元的成员一起出现（组内约 30ms 偏移），
  单元之间按节拍拉开。页面总长仍受 `page_cap_ms` 约束，超限时先按比例压缩延迟。
- 需要回到旧的按角色映射：加 `--choreo off`，输出与旧版逐字节一致；要复现 v1 的
  组件编排（容器只淡入），用 `--choreography assets/motion/choreography_v1.json`。
  两者都是回滚基线。
- `inventory` 缺 `archetype` 时（例如改造别人已生成的清单），加 `--brief brief.json` 补页面版式。
- 每一页除 `skip` 角色（页码、脚注这类）外，所有形状都会入画；背景图走 canvas 的慢淡入；`motion_spec.py`
  会把跳过的形状写进 spec 的 `allowedStatic`，并提示跳过比例。
- 需要个别形状特殊处理时用 `--overrides`；auto 模式下 overrides 最后应用，`delayMs` 不会被节拍重排覆盖。

**门槛**：`motion_apply.py` 会读回校验效果类型、时长、延迟；Direction 不参与读回，
写入失败只记 `[warn]`（`morph_apply.py` 补入场的 Direction 才写后读回、不一致即失败）。
读回不一致会中止，工作副本被丢弃、交付文件不替换。
`inspect_deck.py` 还会查覆盖率：可见既没入场、也没写进 `allowedStatic` 的形状一律 FAIL。

#### 拆开跑（排错 / 手写计划）

默认不要手工拼顺序；排错或版式特殊时，按下面的 C-lite 顺序逐步跑。**`motion_spec
--morph-plan` 必须在 `morph_apply` 之前、基于原名生成**，否则 `!!` 前缀会让普通
`motion_spec` 找不到形状。

```powershell
# 1) 定轨：自动认报头、补左边缘进度轨、挑主视觉块并拆段
python "$SK\scripts\morph_plan.py" --deck "$OUT\deck.pptx" `
    --out "$OUT\build\morph.json"

# 2) 排剩余形状的动画（轨道成员被排除，基于原名；写 morphSlides/allowedStatic/链起点）
python "$SK\scripts\motion_spec.py" --inventory "$OUT\build\deck_shapes.json" `
    --morph-plan "$OUT\build\morph.json" `
    --out "$OUT\build\anim_spec.json" --profile restrained

# 3) 写 Morph：改名、图片换壳、删目标端入场、COM 写 p159 切换、同步 spec
python "$SK\scripts\morph_apply.py" --plan "$OUT\build\morph.json"

# 4) 写剩余动画（用同步后的 spec）
python "$SK\scripts\motion_apply.py" --deck "$OUT\deck.pptx" --spec "$OUT\build\anim_spec.json"

# 5) 验收：结构 + 专项
python "$SK\scripts\inspect_deck.py" --deck "$OUT\deck.pptx" `
    --spec "$OUT\build\anim_spec.json" --json "$OUT\build\audit.json"
python "$SK\scripts\morph_audit.py" --plan "$OUT\build\morph.json" `
    --inspect "$OUT\build\audit.json" --json "$OUT\build\morph_audit.json"
```

只做 Morph（`--no-anim`）时，第 2 步的 `motion_spec` 加 `--no-effects` 生成零效果
spec（顶层 `animMode="morph-only"`），跳过第 4 步 `motion_apply`；第 5 步的
`inspect_deck` 换成 `--morph-only`。覆盖率、`static_ratio`、点击/target、COM 仍按
原口径检查。

旧顺序 `motion_spec → motion_apply → morph_plan → morph_apply` 只在显式
`--anim-first` 时使用；它由 `morph_apply` 事后同步 spec，不是默认链路。

`morph_plan.py` 做三条线：

- **报头**：按约定名认 `t_title` / `k_kicker`（或 `k_chapter`）/ `p_page` / `k_rule`，
  后缀名同样认（`p_page2`…、`k_chapter2`…、`rule2`… 归到对应 slug）；`t_title2`
  是第二行标题，**不并进 `t_title` 轨道**，但它可能作为 `t_title` 组件的几何成员
  （`build_deck` 的 inventory 里它是 `i2`，R1 不生效，只有 bbox 包含且 z 在后才并入）。
  第 2 页起，轨道成员所在**组件**的成员默认删掉普通入场、随组件交给 Morph（上一页
  没有同名形状也删）；只有三种例外保留第一版入场：`ambiguous`、同名形状属于别的组件
  （`foreign_counterpart`）、锚点被 ≥ 页面 90% 的盖板压住（`covered_anchor`），
  详见下文「四条不能省」的组件规则。名字认不到再按几何兜底（页码允许顶部或页脚、
  短横线允许通栏细矩形）。每类按连续页拆段，不足 2 页不建轨，缺页打印警告；
  封面没有页码不会连累整条轨。
- **进度轨**：页面最左边缘 1pt 浅轨 + 2.5pt 主色进度条，高度按页号线性增长。
  颜色自动取短横线的线条色或填充色，取不到用金色兜底。
- **主视觉块**：每页最大的非文字块，统一命名 `!!hero`；整幅照片页（按图片内容判定）
  强制断档，长段拆成 `!!hero` / `!!hero2`。

开关：`--no-rail` / `--no-hero` 关掉对应的线，`--min-block-area` / `--min-block-h`
调主块门槛，`--rail-color` 指定进度条颜色。自检 FAIL 时**退出码为 1**：不修改 deck、
不写正式计划，只写 `<out>.rejected.json` 排查稿。

版式特殊、自动识别不合用时，回到手写计划：

```powershell
New-Item -ItemType Directory -Force "$OUT\build" | Out-Null
Copy-Item "$SK\assets\morph.sample.json" "$OUT\build\morph.json"
# 改其中的 deck / slides / tracks / exclude / spec，再执行上面第 2、3 条
```

计划里的 `deck` / `spec` / `backup` 用相对路径时，先按当前目录解析，找不到再沿计划文件的
上级目录逐级找，终端会打印实际用的基准。两条命令都支持 `--deck` 覆盖计划里的文件；
但用 `--deck` 写别的文件时默认**不同步** `plan.spec`（那份 spec 描述的是计划里的 deck），
确实要同步再加 `--sync-spec`，`plan.backup` 也一并忽略。

四条不能省：

- 切换必须由 COM 写 `EntryEffect=3954`；手写 `p14:morph` 会被 PowerPoint 静默丢弃。
- 贯穿元素里的图片要换成同尺寸 `p:sp` + `a:blipFill`，否则图片与形状之间不会插值。
- 目标页上这些元素不能留入场动画；链的起点用 `add_entrances` 补一个同拍入场。
- 轨道必须逐页连续；断档的地方平滑接不到。
- 轨道成员从第 1 页起就排除：p1 的报头/进度轨静态呈现，同页非轨道形状（如 `t_title2`、
  正文）仍入场（第 1 页不做组件扩展）。从第 2 页起，轨道成员所在**组件**的成员默认删掉
  普通入场（上一页没有同名形状也删），只保留三种第一版效果并在 `components[].kept` /
  `components[].ambiguous` 登记：
  1. `ambiguous`（与锚点部分重叠、互不包含）一律保留原入场；
  2. 上一页有同名形状，但该形状不属于同一轨道在上一页的组件（锚点或 R1∪R2 原始成员，
     即同名异用）→ 保留，reason `foreign_counterpart`；
  3. 锚点被盖板压住（锚点之上存在面积 ≥ 页面 90% 的形状）→ 不扩展，成员全部保留，
     reason `covered_anchor`，记录里带 `covered_anchor` 字段。
  链起点（首次出现的整组）仍与轨道同拍，不受这三条例外影响。
  **卡片组件（`_card_component_groups`）**：第 2 页起，`role=r`、高度 ≥0.5in、非 `!!` 的
  卡片，只要上一页存在任意卡片，就把「卡片 + 卡内完全包含（容差 0.02in）的内容」作为一条
  continuous 记录，默认删掉全部入场，让整卡随 Morph 滑入。它不要求 unit / z 序 / 同层条件，
  也不设面积比门槛；面积超过页面 35% 的卡片跳过；chain_start 锚点/成员，以及本身是
  `!!heroN` 轨道成员的卡片（deck 里会被改名）不删卡片自身，只收编卡内内容。卡片规则命中时，
  轨道记录里对应的 `kept` / `ambiguous` 条目会被清掉（效果已删），否则 inspect 会判“效果已删”。
  理由：Morph 过渡期会把这些形状按名字插值，上一页没有真对应时会淡入或与同名无关形状
  错配；只有“确实有同名对应”的成员才该跟着锚点一起平滑。但 Morph 自己也会按形状类型
  等启发式配对，规则不能保证没有错配，交付前必须导出视频逐过渡检查。
  组件与盖板同层条件、面积上限、空档前移见 `references/morph.md`。
  计划 `static_shapes`（如 `!rail_track`）全局排除，不排动画。

顺序与复查：

- **Morph 先、动画后。** 先 `morph_plan` 定轨，再 `motion_spec --morph-plan` 基于原名
  排剩余形状；`morph_apply` 改名并写切换，最后 `motion_apply` 写剩余动画。
- `motion_spec --morph-plan` 必须把轨道成员从节拍里排除，并写三样东西：顶层
  `morphSlides`、每页 `allowedStatic(reason=morph)`、从第 2 页以后开始的链起点
  `morph-entry` 入场（成员原名）。`morph_apply._sync_spec` 再把它们映射成 `!!` 名。
  默认还会写组件记录（顶层 `components`，以及空档前移登记 `componentShifts`）；
  `--no-component-protect` 关闭后输出与旧版逐字节相同。
- 链起点入场全篇有且只有一份：spec 里生成、`morph_apply` 映射，`motion_apply` 最后写。
- 平滑页的页内类型/族多样性由 `morph_audit` 负责，`inspect_deck` 会跳过
  `morphSlides` 里的页（否则“入场被移走”会被误判成种类不足）。
- 用同步过的 spec 重跑 `motion_apply` 是安全的；但重跑普通 `motion_spec` 会按原名生成
  新 spec，而平滑已把形状改成 `!!` 前缀，`motion_apply` 会以“缺少形状”中止且不改文件。
  这就是顺序保护，不要绕开。
- `--anim-first` 保留旧顺序，仅用于兼容；`--no-anim` 与它互斥。

细节、排错表和“怎么验证真的在动”见 `references/morph.md`。

### 第 5 步：验收

`morph_first.py` 默认已经跑了下面两条；手工拆开跑或复验时单独执行：

```powershell
# 严格校验：目标集合 / 触发方式 / 时长 / 多样性 / 悬空引用 / 可打开
python "$SK\scripts\inspect_deck.py" --deck "$OUT\deck_morph_anim.pptx" `
    --spec "$OUT\build\morph_first\anim_spec.json" --json "$OUT\build\morph_first\audit.json"

# 专项验收：p159 / EntryEffect=3954 / 时长 / 连续性 / 链起点入场
python "$SK\scripts\morph_audit.py" --plan "$OUT\build\morph_first\morph.json" `
    --inspect "$OUT\build\morph_first\audit.json" --json "$OUT\build\morph_first\morph_audit.json"

# 渲染；有旧版时做像素回归
python "$SK\scripts\render_qa.py" --deck "$OUT\deck_morph_anim.pptx" --out "$OUT\qa" `
    --baseline "$OUT\qa_before"
```

工作目录里的实际文件名以 `morph_first.py` 打印为准；上面是默认命名。
手工拆开跑时，把 `--deck` 换成被 `morph_apply` 改写的中间 deck。

只做 Morph（`--no-anim`）时，`inspect_deck.py` 加 `--morph-only`：它只跳过
全篇/页级/族多样性；打开、页数、spec 页集合、`entrance_coverage`、点击/target 和 COM
照查。静态比例仅在 spec 显式 `animMode="morph-only"` 时扣除 `role/reason="morph-only"`
登记项，并输出 `raw_static_ratio` / `intentional_static_count`；普通模式不放宽。计划链起点
入场允许，普通入场不允许，覆盖遗漏或伪授权仍判失败。`--no-com` 只做结构检查：
COM 检查登记为 `INCOMPLETE`（`incomplete > 0`、`deliverable=false`、`skipped` 含
`"com"`），但退出码仍可能为 0，只能在排错时用，不能当交付验收；`--morph-only` 也不是“免检”。
用 `read_file` 逐页检查渲染出的 `slide-*.png`，再对照
`references/qa-checklist.md` 过判断项。

交付前还要看构建降级：`inspect_deck.py` 的 `no_placeholder_shapes` 必须通过（deck 里
没有 `a_bg_ph` / `a_bg_ph_t` / `c_fig_ph` / `c_fig_ph_t`）；有 `build/deck_shapes.json` 时
`build_warnings` 必须通过（`warnings=[]` 且 `degraded=false`；旧清单缺 `warnings` 字段
记 `INCOMPLETE`，不能当 PASS）。带占位或降级的稿 `deliverable=false`，`--no-com` 也不能放行。

验收报告与退出码（`inspect_deck.py` / `morph_audit.py` / `render_qa.py` 同一口径）：

- 每个检查项带 `status`：`PASS` / `FAIL` / `INCOMPLETE` / `EXEMPT`；`ok` 只为兼容旧消费方，
  等于 `status in {PASS, EXEMPT}`。
- 顶层字段：`failed`、`incomplete`、`exempt`、`requiredMissing`、`deliverable`、`skipped`；
  `deliverable = (failed == 0 且 requiredMissing 为空)`。
- 退出码：0 = 没有 FAIL（可能仍有 `INCOMPLETE`/`EXEMPT`）；1 = 有 FAIL，或运行/写入/读回失败；
  2 = argparse 用法错误。
- 缺证据不得当 PASS：显式传入但不存在的 `--spec` / `--inspect` 是 `FAIL`；自动查找不到的产物、
  `--no-com` 的 COM 检查是 `INCOMPLETE`。退出码 0 不等于可交付，必须同时看 `deliverable`。
- `morph_plan.py` 的自检不走四态：FAIL 直接返回 1（见上文）。
- `guide.py next` 读 audit：明确 `failed > 0` → 1；只有 `INCOMPLETE`/`skipped`、没有 FAIL
  → 0，但只打印「校验还没完成」，不宣告流程跑完或可交付；audit 读取/解析失败 → 1。
  `guide.py doctor` 的 PowerPoint `Quit` 失败记诊断并返回 1，不结束其他 PowerPoint 进程。
- `render_qa.py` 的 `--dpi <= 0`、`--threshold` 不在 `[0,1]` 由 argparse 报错，退出码 2；
  渲染或写报告失败 → 1。

动效本身要靠放映验证，静态渲染不算：

```powershell
python "$SK\scripts\retrofit\probe_motion.py" --deck "$OUT\deck.pptx" --out "$OUT\probe" `
    --slides all --static "$OUT\qa" `
    --spec "$OUT\build\morph_first\anim_spec.json" --strict-motion
```

`--morph-ms` 只作回退：目标页确为 Morph 切换时，以 deck 的实际切换时长（`Duration`）为准；
显式值与实际不符会打印 `[warn]` 并采用实际值。
注意：`probe_motion.py` 与 `morph_probe.py` 需要交互式、未锁屏的 Windows 桌面，且 PowerPoint 放映窗口必须处于前台，无头/锁屏会话会失败。

看 `metrics.json`：`entrance_ms ≤ 2800`、`morph_intermediate ≥ 2`、`final_vs_static_mean < 6`、
`white_frames ≤ 2`。`morph_intermediate` 只是粗指标，不能单独证明平滑；Morph 位移看
`morph_motion_ok`（True/False/null）与 `morph_phase_peak_median`、`morph_motion_frames`。
`--strict-motion` 需要同时给 `--spec`，用每页最早入场收窄 Morph 窗口；窗口内已有入场、
采不到帧或没看到运动时，`morph_motion_ok` 为 null/False，按缺证据失败，不静默放过。
生产稿入场开始得早时，用同一份稿的 `--no-anim` 副本再跑一次，专门验 Morph 位移；
生产稿负责入场与终态，morph-only 副本负责位移，不要调低阈值把 null 变成 True。
抓到的帧序列也能当评审证据（第几毫秒哪一帧）。

## 改造现有 deck（形状没有角色名）

别人排好的稿子里，形状叫 `TextBox 5`、`Rounded Rectangle 7`，动效引擎没法直接吃。
这时不走第 1–3 步，改成先给形状补角色，再进入第 4 步。**推荐直接跑
`scripts/morph_first.py`：不传 `--inventory` 时它会自动跑 `retrofit/inventory.py`，
再按 Morph 优先的 C-lite 链路继续。** 下面工具组用于手工拆开跑或单步排错。

### 用 retrofit 工具组（推荐）

手写清单只适合一次性小改。技能自带 `scripts/retrofit/`，四个脚本都不假设画布尺寸、
页数、字号体系或版式：

- `inventory.py`：按页面相对量判角色，卡片 + 卡内文字/顶条/图标编成同一单元，
  满幅纯色底静态化；产出 `$OUT\build\shapes.json` 与命名后的 deck。
- `spec_fixups.py`：单元内只留一个位移手势、双行标题同拍、首拍从 0 开始。
- `probe_motion.py`：全屏放映抓帧，验收入场与平滑；`morph_motion_ok` 判别 Morph 是否真的
  在位移（需要交互式未锁屏桌面，窗口不在前台会拒绝抓取，不抓桌面）。
- `photo_hunt.py`：可插拔多源配图 Provider（`--provider wikimedia,local,unsplash,pexels,ai_image` 或 `auto`，默认 `wikimedia`），支持用 `--manifest "$OUT\source\assets_manifest.json"` 复用 Step 0 源图，输出原图与「按目标比例裁切后」联系表及 `credits.json`（`--raw` 默认相对当前目录的 `assets/photos/raw`，请显式传 `--raw "$OUT\photos_raw"`）。

### 存量 PPTX 局部外科保真修改（Preserve-Edit）

当用户提供既有定稿 `.pptx` 且明确要求**“只改其中几页、其余页面及母版/SmartArt/动画原封不动”**时，使用 `scripts/patch_deck.py`：

```powershell
# 方式 A：传入局部指令 JSON（支持原地改字 replace_text / 改表 replace_table / 换图 replace_image / 删形状并自动清 p:spTgt / notes / 整页替换 replace_slide）
python "$SK\scripts\patch_deck.py" --deck "$OUT\corp.pptx" --out "$OUT\corp_patched.pptx" --pages 2,5 --ops "$OUT\patch_ops.json"

# 方式 B：用 brief.json 中对应页替换指定页，其余页 OOXML 字节级原样保留
python "$SK\scripts\patch_deck.py" --deck "$OUT\corp.pptx" --out "$OUT\corp_patched.pptx" --pages 3,7 --brief "$OUT\brief.json"
```

修改后建议配合 `render_qa.py --baseline ... --threshold 0` 确认未改动页像素差异严格为 `0.000%`。

```powershell
python "$SK\scripts\retrofit\inventory.py" --deck "$OUT\old.pptx" `
    --out "$OUT\build\shapes.json" --brief-out "$OUT\build\brief_arch.json" `
    --deck-out "$OUT\build\named.pptx" --archetypes "$OUT\pages.json"
```

版式推断是启发式，复杂稿用 `--archetypes`（`{"3": "section"}`）覆盖。
它写出的 `shapes.json` 声明 `formatVersion: 2`、`geometryUnit: "in"`（形状几何是英寸）、
`producer: "retrofit/inventory"`，页面尺寸 `widthPt`/`heightPt` 仍是点，`area` 是无量纲比例；
`motion_spec.py` 读取时会统一规范化，不要手工混用两套单位。
细节、参数与已验证范围见 `scripts/retrofit/README.md`。

1. **建清单**：`slides[].shapes[]` 逐项写 `{name, role, x, y, w, h}`，并在顶层声明
   `formatVersion: 2`、`geometryUnit`；带上页面尺寸 `widthPt`/`heightPt`——`motion_spec.py`
   的 `--inventory` 只认这个结构。下面的例子用英寸，所以写 `geometryUnit: "in"`；页面尺寸
   永远用点。只给几何、不声明单位的清单会被 `UnitsError` 拒绝，不再按英寸猜测；手工清单
   确实没有页面尺寸时，才用形状外接范围推断页面积。

   ```python
   import json
   import os
   from pptx import Presentation

   ROLE = {("3", "TextBox 5"): "t", ("3", "TextBox 6"): "s"}   # 按页号 + 形状名查表
   prs = Presentation("old.pptx")
   W_pt, H_pt = prs.slide_width / 12700.0, prs.slide_height / 12700.0
   slides = []
   for i, slide in enumerate(prs.slides, 1):
       shapes = []
       for sh in slide.shapes:
           shapes.append({
               "name": sh.name,
               "role": ROLE.get((str(i), sh.name), "b"),   # 查不到就按正文处理
               "x": sh.left / 914400, "y": sh.top / 914400,   # 英寸
               "w": sh.width / 914400, "h": sh.height / 914400,
           })
       slides.append({"index": i, "shapes": shapes})
   os.makedirs("build", exist_ok=True)
   with open("build/shapes.json", "w", encoding="utf-8") as fh:
       json.dump({
           "formatVersion": 2,
           "geometryUnit": "in",        # 与上面的 /914400 一致；用 pt 就写 "pt" 并除以 12700
           "widthPt": round(W_pt, 2),   # 页面尺寸恒为点
           "heightPt": round(H_pt, 2),
           "slides": slides,
       }, fh, ensure_ascii=False, indent=2)
   ```

   `area` 可以不写，`motion_spec.py` 会按「宽(in) × 高(in) ÷ 页面积(in²)」重算；
   要写就必须是这个无量纲比例（0–2.0），不能写 in²/pt² 面积。

2. **角色只用它认识的那几个键**：`a/k/t/s/r/n/b/c/q/l/d`（含义见 `references/schemas.md`）。
   拿不准就给最接近的正文角色 `b`，宁可效果普通，也不要让元素掉队。

3. **`skip` 只留给真正不该入场的元素**：页码、脚注、竖向装饰线。背景图由 canvas 慢淡入。
   **不要**用它压噪声——把小字注脚、分隔线设成 skip，它们会在翻页瞬间直接出现，
   观众看到的就是「这一页动画不全」。`motion_spec.py` 会打印跳过比例，超过
   `static_ratio_max`（默认 35%）在验收时判 FAIL。

4. **形状名要全篇唯一**：同名形状只会动画其中一个，重名的先改名。

验收时多看两条：`entrance_coverage`（有没有可见但没入画的形状）和 `static_ratio`
（哪一页的静态比例最高）。

## 换什么，改哪里

| 需求 | 改什么 | 不改什么 |
|---|---|---|
| 换内容 | `brief.json` 的 `pages` | 引擎、主题、动效 |
| 换页数 | `pages` 增减；动效自动适配 | 版式函数、脚本 |
| 换配色/风格/模板 | 重跑 `template_hub.py search` 挑新模板确认后换 `--template-id`，或改该模板库下的 `theme.json` | 简报结构、动效 |
| 换公司本地模板 | `template_hub.py import --file <corp.pptx>` 入库并绑定 `--template-id` | 简报结构 |
| 换动效风格 | `--profile` 换 profile 或新建 profile | 主题、版式 |
| 换节奏 | 默认 `--choreo auto`（按版式节拍）；`--choreo off` 时用 `--order page` 或 `role`；`stagger_ms` 只在 off 生效 | 角色、版式 |
| 加贯穿式平滑 | 默认 `morph_first.py`；手写时改 `morph.json`（tracks/exclude）+ `morph_apply.py` | 简报、版式、主题 |
| 加一种页面 | 在 `archetypes.py` 写函数并注册 | 其他版式 |
| 加图表类型 | 在 `native_chart_kit.py`（原生优先）与 `chart_kit.py`（PNG 回退）扩分支 | 版式、动效 |

## 红线

1. **先副本、后覆盖**：所有写入先在 `.work.pptx` 上做，校验通过再替换；原文件留 `.pre-anim.pptx` 备份。
2. **删形状前先删它的动画**：悬空 `p:spTgt` 会让 PowerPoint 拒绝打开文件。
3. **方向先于时长**：设置 `EffectParameters.Direction` 会把时长重置，顺序反了时长就错。
4. **判类型只信 COM**：OOXML `presetID` 与 `EffectType` 不是一套编号（Rise Up 是 37/34）。
5. **路径一律绝对**：COM 的 `Open`/`SaveAs` 收到相对路径会失败。
6. **不采信执行者自述**：交付前自己跑 `inspect_deck.py`，不要只看「已完成」；退出码 0 只表示没有 FAIL，还必须看 `deliverable` 与 `incomplete`。
7. **不用静态截图判断动效**：静态渲染只能查版式。动效只做结构检查（`inspect_deck.py` 含 COM 校验），交付时写明「动效节奏未经人工观看」，需要时由用户自己放映确认。
8. **平滑只认 p159**：`p14:morph` 会被 PowerPoint 静默丢弃；用 COM `EntryEffect=3954` 写，PowerPoint 会生成 canonical XML。
9. **图片与形状之间不会 Morph**：贯穿元素统一成 `p:sp`；图片用同尺寸 `a:blipFill` 换壳，渲染不变。
10. **目标端不能有入场**：入场让形状在 t=0 隐藏，平滑接不住；链的起点补一个同拍入场。
11. **自洽不等于覆盖**：spec 与 deck 对得上，只说明“写入的都生效了”，不说明“该动的都动了”。
    交付前 `entrance_coverage` 必须是 clean，未入画的形状要么补效果，要么写进 `allowedStatic`。
12. **占位与降级不可交付**：`a_bg_ph` / `a_bg_ph_t` / `c_fig*_ph` / `c_svg_ph` / `c_tbl_ph` 任一占位
    形状、`build/deck_shapes.json` 的 `warnings[]` 非空或 `degraded=true`，都按 FAIL 处理；
    `deliverable=false` 时不得交付，`--no-com` 也不豁免。
13. **选模必经人工确认，且严禁位图模板**：第 2 步检索出候选模板并生成 `candidates_contact.jpg` 后，必须呈现给用户明确选定后才可 `fetch --pick` 进入建页，禁止静默盲选或擅自跳过选模步骤；全链路严禁使用整页位图/位图色板模板（可编辑页占比 `<30%` 或为 0 一律硬拦截）。

## 需要更细时

- `references/schemas.md`：brief / theme / profile / spec / morph 的完整字段与版式槽位。
- `references/svg-contract.md`：受控 SVG → 原生 DrawingML 第三编译通道的契约、主题令牌与动效语义标注。
- `references/pitfalls.md`：事故记忆，改脚本前先读。
- `references/qa-checklist.md`：交付前逐条过。
- `references/morph.md`：贯穿式平滑的完整方法、计划字段、排错表与真实放映抓帧。
- `assets/brief.sample.json`：15 页经典示例；`assets/brief.hybrid_v2.sample.json` + `assets/sample_arch.svg`：融合原生图表/表格、矢量图标与受控 SVG 架构图的完整样稿。
- `assets/morph.sample.json`：平滑计划模板，改形状名即可用。

## 最短可用命令链

```powershell
# 1) 并发检索 7 大在线原生可编辑源与本地库并生成 20 格（4×5）质量排序联系表（展示给用户，等待确认编号）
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

# 5) 复验（morph_first 已自动跑过；交付前自己再跑一次。实际文件名以入口打印为准）
python "$SK\scripts\inspect_deck.py" --deck "$OUT\sample_morph_anim.pptx" `
    --spec "$OUT\build\morph_first\anim_spec.json" --json "$OUT\build\morph_first\audit.json"
python "$SK\scripts\morph_audit.py" --plan "$OUT\build\morph_first\morph.json" `
    --inspect "$OUT\build\morph_first\audit.json" --json "$OUT\build\morph_first\morph_audit.json"
python "$SK\scripts\render_qa.py" --deck "$OUT\sample_morph_anim.pptx" --out "$OUT\qa"

# 只做 Morph / 旧顺序兼容
python "$SK\scripts\morph_first.py" --deck "$OUT\sample.pptx" --inventory "$OUT\build\deck_shapes.json" --out "$OUT\morph_only.pptx" --no-anim
python "$SK\scripts\morph_first.py" --deck "$OUT\sample.pptx" --inventory "$OUT\build\deck_shapes.json" --out "$OUT\legacy_order.pptx" --anim-first
```

拆开跑（`morph_plan` → `motion_spec --morph-plan` → `morph_apply` → `motion_apply`）见
第 4 步的「拆开跑」；版式特殊时再改 `"$SK\assets\morph.sample.json"`。`morph_probe.py`
只做单页排障（PrintWindow 可能读到未完成缓冲），全稿验收用 `probe_motion.py`。
