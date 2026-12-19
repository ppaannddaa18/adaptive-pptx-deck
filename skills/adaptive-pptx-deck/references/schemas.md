# 输入契约

三份 JSON 决定成品：`brief.json`（内容与版式）、`theme.json`（视觉）、`motion profile`（动效）。
三者解耦，换哪一层都不用改代码。

## 1. brief.json

```json
{
  "meta": { "title": "…", "subject": "…", "author": "…" },
  "slide": { "width_pt": 960, "height_pt": 540 },
  "theme": "swiss-modern",
  "page_numbers": true,
  "nav": true,
  "charts": { "roe": { "type": "line", "categories": ["2017"], "series": [{ "name": "ROE", "values": [18.6] }] } },
  "pages": [ { "archetype": "cover", "…": "…" } ]
}
```

- `theme` 可以是 `assets/themes/` 下的名称（`swiss-modern` / `navy-gold` / `academic-green` / `morandi-magazine`；旧名 `dark-industrial` / `light-editorial` 自动映射并记录 `THEME_ALIAS` 告警），也可以是相对 brief 的 JSON 路径。
- `template`（可选）是母版 `.pptx` 的路径（旧模式：清空原页重绘）；`guide.py init --template` 会自动写入，`build_deck.py` 会自动使用，不需要再传 `--template`。
- `templateId`（可选，方案 B 混合模式）：绑定全局模板库 `~/.adaptive-pptx/templates/library/<templateId>/` 中的模板（等效命令行 `--template-id`）。
- `attribution`（可选，方案 B）：CC BY 模板署名模式，默认 `"footer"`（自动追加至尾页左下角脚注），设为 `"none"` 可关闭。
- `slide` 只在「从零生成」时生效；用模板时以模板尺寸为准。
- `pages` 的长度就是页数，没有固定 12 页。
- `page_numbers` 默认 true；封面不显示页码。`nav` 默认 true；当全篇 `section` 页 ≥ 2 时，在内容页右上角自动生成 `f_nav` 章节导航。
- `data_mode`（可选，顶层或单页）：`"sourced"`（默认，要求所有量化数字可溯源至 `source/data_facts.json` 或脚注）或 `"illustrative"`（显式声明为演示/假设测算数字，须在脚注注明口径，配合 `brief_lint.py` 豁免 `UNVERIFIED_NUMBER`）。

### 页面通用字段

| 字段 | 作用 |
|---|---|
| `archetype` | 版式名，见下表（17 种：原 15 种 + 原生表格 `table` + 受控矢量 `svg`） |
| `source` | （可选，方案 B 三路混合）显式指定本页走 `"template"`（克隆模板原页）、`"engine"`（引擎按模板色板绘制）或 `"svg"`（受控 SVG→DrawingML 编译）；省略时自动智能路由 |
| `templateSlide` | （可选，方案 B）当 `source="template"` 时，强制指定克隆模板的第几页（1-based 页码） |
| `chrome` | （可选，仅 `svg` 页）`"full"`（引擎绘主题报头+页码/脚注）、`"furniture"`（默认，仅补页码/脚注/导航）、`"none"`（完全由 SVG 自主控制） |
| `svg_file` / `svg` | （仅 `svg` 页）受控 SVG 路径（相对 `brief.json`）或内联 SVG 字符串；编译前强制过 `svg_lint.py`（契约见 `references/svg-contract.md`） |
| `kicker` | 眉题，自动大写、加字距 |
| `title` | 标题（正文页须采用 **Action Title 结论句**，回答 So What，详见 `references/content-craft.md`；`cover`/`section`/`agenda`/`closing`/`quote` 除外） |
| `fact_refs` | （可选）本页引用的 Step 0 事实编号数组（如 `["F001", "T01"]`），用于内容溯源审计 |
| `data_mode` | （可选）覆盖顶层口径：`"sourced"` 或 `"illustrative"` |
| `footnote` | 左下角脚注（不参与动画；遇到原生图片背景时自动按左下角亮度反色，也可用 `footnote_color` 显式指定） |
| `notes` | （可选）演讲者备注纯文本，自动写入该页 `notes_slide` |
| `nav_label` | （可选，仅 `section` 页）顶栏章节导航 `f_nav` 的简短展示名（如 `"01 现状全景"`），避免多章长标题截断 |
| `bg_mode` | （可选，顶层或单页）`"native"`（默认，把 `bg_image` + 遮罩烘焙写入原生 `<p:bg><a:blipFill>` 消除闪烁）或 `"shape"`（旧版前景形状） |
| `inherit_template_bg` | （可选，顶层或单页，方案 B）默认 `true`；引擎页在未声明 `bg_image` 时自动继承原模板内容页的 `<p:bg>` 底纹 |
| `side_image` | （可选，`agenda`/`steps`/`bullets`）在左栏留白区绘制带细边框的编辑级配图卡，替代默认重复大号水印 `a_wm` |
| `flip` | 布尔值，左右翻转色块/非对称栏位（默认 `false`，色块在右避让左侧 Morph 进度轨） |
| `chart` | 引用顶层 `charts` 的键，按图框尺寸现场渲染 |
| `image` | `{path, focus:[x,y], grade:{...}, scrim:{...}}` |
| `caption` | 图片/图表下方说明 |

### 版式与槽位（17 个原型）

| archetype | 槽位与新增参数 |
|---|---|
| `cover` | `title` `subtitle` `kicker` `meta[]`（≤5 项横排）`watermark` `bg_image` `flip` |
| `section` | `number` `title` `subtitle` `bg_image` `flip` |
| `agenda` | `items[{title, sub}]`（左 4 栏竖排报头；≤5 单列，>5 双列） |
| `kpis` | `lead`（右 5 栏可选导语）`items[{label, value, unit, note, accent?}]`（1–5 张卡，首卡 hero 1.4 倍宽） |
| `split` | `chart`/`image` `caption` `image_side` `ratio` `body` `body_heading` `blocks[{h,t}]` `callout` |
| `process` | `steps[{h,t,icon?,emphasis?}]`（1–4 步，支持离线矢量图标替换步骤序号与主重点 `emphasis: true`）`takeaway` |
| `steps` | `steps[{h,t,icon?,emphasis?}]`（1–4 条，右 8 栏条纹卡片，支持 `icon` 与主重点 `emphasis: true`）`takeaway`（左 4 栏强调结论） |
| `compare` | `heads[2]` `highlight`（`a|b`，默认 `b`）`rows[{label?, a, b}]` `native_table?`（设为 `true` 改用原生表格）`takeaway` |
| `timeline` | `current`（当前进度节点索引 `0..n-1` 或阶段名）`items[{phase, text}]`（≤5，线上阶段名+线下卡片） |
| `bullets` | `takeaway`（有则左 5 栏结论+右 7 栏；无且 ≥4 条则 2 列卡片）`items[{h?,t,emphasis?}]`（允许无 `h` 短句与主重点 `emphasis: true` 拉开详略） |
| `closing` | `kicker` `title` `lines[]` `advice` `bg_image` `flip` |
| `quote` | `quote`（或 `text`/`title`）`attribution`（或 `author`/`subtitle`）`bg_image` |
| `bignumber` | `title` `kicker` `value` `unit` `label` `text`（或 `body`）`note` `flip` |
| `grid` | `items[{h/title, t/text, chart?, image?, icon?, emphasis?}]`（1–6 张卡片，无图时支持 `icon` 离线矢量图标与主重点 `emphasis: true`） |
| `matrix` | `quadrants`（恰好 4 项 `[{h/title, t/text}]`）`x_label` `y_label` `highlight`（`0..3`） |
| `table` | `headers[]`（或 `columns[]`）`rows[][]` `col_widths[]?` `alignments[]?` `highlight_col?` `highlight_row?` `zebra?` `bordered?` `caption?` `takeaway?`（原生可编辑表格） |
| `svg` | `svg_file` 或内联 `svg`、`chrome`（`"full"\|"furniture"\|"none"`）；支持 `{{accent}}` 等主题令牌、`<g data-unit="...">` 扁平化与 `<use href="#icon:...">` 矢量图标 |

新增版式：在 `scripts/archetypes.py` 写一个 `def mypage(ctx, page)`，注册进 `REGISTRY`，
形状用 `ctx.box()`（安全区内归一化）和 `ctx.full()`（整页归一化）。

### 图片规格

```json
{ "path": "assets/photo.jpg", "focus": [0.5, 0.4],
  "grade": { "brightness": 0.78, "saturation": 0.8, "contrast": 1.08,
             "tint": "0B1418", "tint_strength": 0.18 },
  "scrim": { "mode": "bottom", "strength": 0.92 } }
```

`scrim.mode`：`bottom` / `top` / `left` / `right` / `soft` / `none`。
只有图片显式声明非空 `scrim` 对象时才压暗；未声明、`null`、`{}` 都不自动套用
`theme.scrim`，`{"mode": "none"}` 明确关闭。启用后省略的 `mode`/`strength`/`color`
继续取主题默认值。输出按目标 pt 尺寸以 200dpi 重采样，按参数哈希缓存；缓存键包含
主题与算法版本（当前 `v2`），换主题或算法语义变化不会命中旧图。

### 图表规格

```json
{ "type": "line|bar|grouped|stacked|hbar|hbar_stacked|area|pie|doughnut",
  "render": "native|png",
  "categories": ["…", "…", "…"],
  "series": [{ "name": "…", "values": [1, 2, null] }],
  "unit": "%", "value_format": "{:.1f}", "labels": true,
  "band": { "lo": 12, "hi": 16, "label": "行业区间" },
  "legend": true, "x_rotation": 0, "zero_line": false }
```

- **默认原生可编辑渲染**：所有支持的图表默认走 `native_chart_kit.py` 生成 PowerPoint 原生数据图表（右键「编辑数据」直改 Excel 数值，自动套用主题色板与 `<a:ea>` 中文字体）。顶层 `brief.json` 可设 `"chart_render": "native" | "png"`，单图可设 `"render": "native" | "png"` 覆盖。含 `band` 参考区间阴影带且未强制 `"render": "native"` 时，自动平滑回退到 `chart_kit.py` 200dpi 透明 PNG 渲染。
- 每组 `series[].values` 必须与 `categories` 等长（示例为 3 个类别对应 3 个值，其中 `null` 表示缺失点）；不截断、不补零、不广播，长度不一致按图表数据非法处理：`chart_kit.render` / `native_chart_kit.add_native_chart` 抛 `ValueError`；经 `build_deck` 渲染时记 `CHART_DATA` 告警并改画占位，I/O 失败仍以 rc=1 结束。

## 2. theme.json（v2 schema）

```json
{
  "schema": 2,
  "name": "swiss-modern",
  "dialect": "swiss",
  "reference_size": [960, 540],
  "colors": {
    "bg": "F5F2EC", "panel": "FFFFFF", "panel_hi": "EAE5DC",
    "accent": "D0281E", "accent2": "1A1A1A", "accent3": "C48B3B",
    "warn": "A81E17", "text": "141414", "muted": "524F4A", "dim": "8E8981",
    "hair": "D8D2C8", "on_accent": "FFFFFF", "on_warn": "FFFFFF",
    "block": "141414", "on_block": "F6F3EE", "on_block_muted": "E6D4CF",
    "grad_from": "D0281E", "grad_to": "A31B13", "shadow": "000000"
  },
  "fonts": {
    "latin": "Arial", "cjk": "Noto Sans SC",
    "head_latin": "Bahnschrift", "head_cjk": "Noto Sans SC",
    "num_latin": "Bahnschrift"
  },
  "type_scale": {
    "kicker": 9.0, "title": 32, "section": 48, "kpi": 46,
    "h": 14, "body": 12, "caption": 9, "foot": 7.5, "page": 8, "min": 6,
    "display": 56, "hero": 148, "quote": 28, "watermark": 220, "index": 22
  },
  "geometry": {
    "radius": 0, "hairline": 0.75, "card_gap": 14,
    "margin_pt": 48, "grid_cols": 12, "gutter_pt": 16
  },
  "effects": {
    "card": "flat",
    "shadow": { "blur_pt": 12, "dist_pt": 3, "dir_deg": 90, "alpha": 0.10 },
    "gradient_blocks": true, "watermark_alpha": 0.08
  },
  "decor": { "style": "swiss", "top_bar_pt": 4.0, "corner_tick": false, "frame": false },
  "scrim": { "mode": "left", "strength": 0.88 },
  "template": "../templates/swiss-modern.pptx",
  "layouts": { "cover": "AG Cover", "section": "AG Section", "closing": "AG Closing", "quote": "AG Section", "*": "AG Content" }
}
```

字号以 `reference_size` 为基准，builder 按 `min(W/refW, H/refH)` 等比缩放。
旧主题或 `template_probe.py` 提取的模板主题在 `build_deck.py` 中会经过 `normalize_theme()` 自动补全缺失的 v2 字段。
修改主题后用 `python scripts/theme_lint.py --all` 检查 WCAG 对比度，用 `python scripts/make_template.py --all` 重建母版。

## 3. motion profile

`roles` 只在 `--choreo off` 下作为效果来源；默认的 `--choreo auto` 用
`assets/motion/choreography.json` 按组件类选效果，profile 仍决定 `skip`、时长上限与风格名。

```json
{
  "name": "restrained",
  "skip": ["p", "f"],
  "roles": {
    "t": { "effect": "RiseUp", "id": 34, "duration": 500, "delay": 40, "direction": null }
  },
  "stagger_ms": 55,
  "page_cap_ms": 2600,
  "max_effect_ms": 800
}
```

角色来自形状名前缀：

| 前缀 | 含义 | 默认参与动画 |
|---|---|---|
| `a` | 整页图 | 是 |
| `k` | 眉题/分隔线 | 是 |
| `t` | 标题 | 是 |
| `s` | 副标题/说明 | 是 |
| `n` | 数字/编号 | 是 |
| `r` | 卡片底块 | 是 |
| `b` | 正文 | 是 |
| `c` | 图片/图表 | 是 |
| `q` | 圆点/徽标 | 是 |
| `l` | 连接线/箭头 | 是 |
| `d` | 装饰图形 | 是 |
| `p` | 页码 | 否 |
| `f` | 脚注 | 否 |

形状清单（`build/deck_shapes.json` 或 retrofit 产出的 `shapes.json`）的字段、单位与
`area` 定义见 §3.6；`motion_spec.py` 优先用清单里的 `comp`、`unit`、`area`，缺失时才从名字
重新解析（可用 `--brief` 补版式）。

可用动效 id：Appear 1、Fly 2、Dissolve 9、Fade 10、Peek 12、Split 16、Stretch 17、
Wipe 22、Zoom 23、Float 30、GrowAndTurn 31、RiseUp 34。
`RiseSmall` 是 spec 层的效果名，写入时用 RiseUp(34)，再把默认的整页位移缩到
`travel`（默认 0.035 页高）；只有它允许用在标题这类大面积元素上。

## 3.5 choreography.json（组件语义与节拍）

`assets/motion/choreography.json` 是纯数据，`motion_spec.py --choreo auto` 读取：

- `intra_order` / `intra_overrides`：同一逻辑单元内的入场先后。默认顺序是
  `container → media → canvas → marker → connector → header → body → emphasis → subtitle → takeaway → title`；
  单成员单元不产生组内偏移。
- `archetypes.<版式>.beats`：每一拍匹配哪些 `names` / `comps` / `classes`，以及 `gap`、
  `unit_gap`、`order`（`tb` / `lr` / `idx`）、`intra`。
- `families`：效果族 → 候选变体。`fade`（Fade/Dissolve）、`reveal`（Wipe）、`zoom`、
  `rise`（RiseSmall）、`rotate`（GrowAndTurn，仅 energetic）。
- `profiles.<profile>`：`gesture_budget`（每页位移/旋转预算）、`family_share_max`、
  `share_target`（族占比目标）、`families`（该档允许的族）。
- `class_rules.<class>`：按 `bar` / 面积档（`S`/`M`/`L`）/ `any` 给出允许族，首选写在最前。
- `tier_bands`：`small_max`、`large_min`、`bar_min_aspect`、`bar_min_area`、
  `decorative_comps`、`bar_classes`；`tier_travel` 是 rise 的位移上限
  （S 4%、M 2.5%、L 1.5% 页高）。
- `gesture_families`、`gesture_free_classes`、`follow_window_ms`、`follow_intra_ms`：
  手势与「跟随」规则（领头做手势时，同单元其余成员只用 fade/zoom 并压到 15ms 间距）。
- `global`：`motion_budget_per_page`（与档位预算一致）、`banned_effects`、
  `no_motion_classes`、`fade_only_classes`、`direction_defaults`、`title_signature_*`、
  `direction_ints`、`rise_travel`。

`selection_model: "v2"` 决定走新选法；`assets/motion/choreography_v1.json` 是改动前的
逐字节副本（没有该字段），用于复现 v1 输出与回滚。

组件的类由 `scripts/semantics.py` 从形状名解析：`(role, comp)` → class，并生成 `unit`。
`b_row{c}_{j}` 是两级索引（列 c、行 j）；`c_fig_ph` / `c_fig_ph_t` 与 `c_fig` 同属 media 单元。

## 3.6 inventory（形状清单：单位、area 与来源字段）

清单是 `motion_spec.py --inventory` 的输入。**几何单位必须如实声明**，两个生产者的声明不同：

| 生产者 | 文件 | `formatVersion` | `geometryUnit` | 形状 `x/y/w/h` | 页面尺寸 |
|---|---|---|---|---|---|
| `build_deck` | `build/deck_shapes.json` | `2` | `"pt"` | 点 | `widthPt`/`heightPt`（点） |
| `retrofit/inventory` | `--out` 的 `shapes.json` | `2` | `"in"` | 英寸 | `widthPt`/`heightPt`（点） |

页面尺寸**永远是点**；`widthPt` 与 `heightPt` 必须同时给出（也可改用 `widthIn`/`heightIn`，
同样必须成对）。清单共用字段：

| 字段 | 必填 | 说明 |
|---|---|---|
| `formatVersion` | 必须 | 整数 `2`。缺省按旧格式 0 处理（此时只能靠已知 `producer` 推断单位）；大于 2 直接拒绝 |
| `geometryUnit` | 必须 | `"pt"` 或 `"in"`，与形状 `x/y/w/h` 的实际单位一致 |
| `producer` | 建议 | `"build_deck"` / `"retrofit/inventory"`；只在旧产物缺 `geometryUnit` 时用于推断 |
| `widthPt` / `heightPt` | 必须 | 页面宽高（点），成对出现且为正 |
| `slides[].shapes[].x/y/w/h` | 必须 | 单位由 `geometryUnit` 声明；缺任一字段直接拒绝（不默认 0） |
| `slides[].shapes[].area` | 可选 | 见下面的定义；省略或写 0 时由消费方按几何重算 |
| `slides[].shapes[].role` | 必备 | 角色键（`a/k/t/s/r/n/b/c/q/l/d`）；缺失时只能从名字推断，推不出会写成 `allowedStatic(reason=unknown)` 并在验收判 FAIL |
| `slides[].shapes[].name` | 必备 | spec 按名字匹配形状；缺省成空串会让动效目标对不上 |
| `slides[].shapes[].comp` / `unit` | 按生产者 | `build_deck` 两者都写字段（值可能为 `null`）；retrofit 写 `unit`（不适用时为 `null`）；`motion_spec` 缺失时才从名字解析 |

`build/deck_shapes.json` 另带顶层 `file`、`warnings[]`、`degraded`，slide 带 `archetype` 与
`briefPage`（`--pages` 过滤时记录简报原页号），shape 另带 `type`，有文字时带 `text`
（截断 60 字）。

#### `warnings[]` 与 `degraded`

`warnings` 是 `list[str]`，每次 build 从空开始，记录构建降级；`degraded` 是布尔值，
有任一告警即为 `true`。每条形如：

```
CODE page=<输出页> briefPage=<原简报页> slot=<槽位> material=<素材> reason=<原因> action=<处置>
```

- `CODE` 是稳定代码，例如 `PHOTO_MISSING`、`PHOTO_DECODE`、`PHOTO_SCRIM`、
  `PHOTO_SPEC`、`CHART_MISSING`、`CHART_DATA`、`KPI_VALUE`、`TEMPLATE_MISSING`、
  `THEME_FALLBACK`、`THEME_ALIAS`、`TABLE_EMPTY`、`SVG_MISSING`、`SVG_INVALID`、
  `SVG_ASSET`、`STAGE_CLEANUP`；
- 空字段写 `-`，空白压成单行；
- 去重键是「页号 + 槽位 + 代码 + 素材」；同页同槽位同代码同素材只留一条，跨页或
  不同素材不合并；
- `warnings`/`degraded` 与 deck 同组提交；`inspect_deck.py` 在有该清单时据此判
  `build_warnings`：非空或 `degraded=true` → FAIL，旧清单缺字段 → INCOMPLETE。

#### 占位形状

构建降级时画出的占位形状（`inspect_deck.py` 按名单与正则识别，出现即 FAIL、不可交付）：

| 形状名 | 来源 |
|---|---|
| `a_bg_ph` / `a_bg_ph_t` | `cover` / `closing` 的 `bg_image` 值非法或文件不可用 |
| `c_fig_ph` / `c_fig_ph_t` / `c_fig\d+_ph(_t)?` | `split` / `grid` 的 `chart` / `image` 缺失、非法或解码失败 |
| `c_tbl_ph` / `c_tbl_ph_t` | `table` 页缺少有效 `headers`/`rows` 或表格构建失败 |
| `c_svg_ph` / `c_svg_ph_t` | `svg` 页源文件缺失或未通过 `svg_lint.py` 静态门禁 |

`bg_image` 字段缺失时不报警、也不画占位；显式 `null`、`[]`、`{}`、`""`、`false`、`0`
或空白 `path` 走统一校验，记一条带槽位的告警并画占位。`image` 的非对象/空 `path`
等非法声明同理记 `PHOTO_SPEC`，文件不存在记 `PHOTO_MISSING`；`split` 没有可用的
`chart`/`image` 时也会画 `c_fig_ph`，验收会因此判 `no_placeholder_shapes` FAIL，
不能交付。

### area 的唯一定义

```
area = (w 换算成英寸) × (h 换算成英寸) ÷ (widthPt/72 × heightPt/72)
```

即 `area` **无量纲**，是「形状面积 / 页面积」的比例。禁止写 `areaPt2`/`areaIn2`，也禁止把
`w_pt × h_pt` 或 `w_in × h_in` 直接写进 `area`。合理范围 `0 <= area <= 2.0`；超过 2.0 视为
疑似带量纲，消费方抛 `UnitsError`。`retrofit/inventory` 对超过上限的形状不写 `area`
（只打印 `[warn]`），交给消费方按几何重算。

### 手工 / 测试清单

必须显式写 `formatVersion: 2` 与 `geometryUnit`；页面尺寸缺失时，只有**没有 `producer`**
的清单（即手工清单）才允许用形状外接范围推断页面积。以下输入一律 `UnitsError`：

- `formatVersion: 2` 但缺 `geometryUnit`；
- 缺 `geometryUnit` 且 `producer` 不在已知表（只认 `build_deck→pt`、`retrofit/inventory→in`）；
- 单位不是 `pt`/`in`，或逐形状单位与顶层不一致；
- 缺页面尺寸（非手工清单）、只给一半、非正、非有限；
- 形状缺 `x/y/w/h`、宽高为负、数值为 bool/NaN/Infinity；
- 显式 `area` 为负或 > 2.0。

### 规范化结果与状态字段

`motion_spec.py` 拿到清单后第一件事是 `units.normalize_inventory(raw)`，后续只用返回值；
它不修改输入，数值保留 6 位小数。返回的 `dict` 里：

| 字段 | 含义 |
|---|---|
| `formatVersion` | 固定 `2` |
| `geometryUnit` | 固定 `"in"`（规范化后的几何统一是英寸） |
| `sourceGeometryUnit` | 输入声明的原始单位 |
| `geometryUnitSource` | `"declared"`（清单自己写了单位）或 `"producer"`（按已知 `producer` 推断） |
| `sourceFormatVersion` | 输入的 `formatVersion`（缺省为 0） |
| `widthIn` / `heightIn` / `pageAreaIn2` | 页面宽高与面积（英寸、英寸²） |
| `producer` / `file` / `widthPt` / `heightPt` | 原样透传（输入有才保留） |
| `slides[].shapes[].x/y/w/h` | **英寸**（同名字段覆盖旧值，避免误读） |
| `slides[].shapes[].area` | 无量纲比例 |
| `slides[].shapes[].areaSource` | `"declared"`（用了输入里的 `area`）或 `"computed"`（按几何重算） |

规范化之后不要再做 `widthPt × heightPt` 或 `w × h ÷ page_area` 的跨单位运算：页面积只用
`pageAreaIn2`，形状几何只用英寸值。组件判定只接受规范化结果（`geometryUnit="in"` 且含
`pageAreaIn2`）；绕过规范化在 pt 几何上直接算面积会抛 `UnitsError`。

## 4. anim_spec.json（生成物，不用手写）

```json
{ "profile": "restrained", "order": "beat", "choreo": "auto", "selectionModel": "v2",
  "staticRatioMax": 0.35, "pageCapMs": 2600, "maxEffectMs": 800,
  "minDistinctEffects": 5, "minDistinctPerPage": 3,
  "motionBudgetPerPage": 4, "gestureBudgetPerPage": 4, "unitSpreadMax": 160,
  "noMotionClasses": ["canvas", "furniture"], "fadeOnlyClasses": ["canvas"],
  "familyIds": { "fade": [10, 9], "reveal": [22], "zoom": [23], "rise": [34] },
  "classRules": { "container": { "M": ["rise", "reveal", "fade", "rotate"] } },
  "gestureFamilies": ["rise", "rotate"], "followWindowMs": 80, "familyShareMax": 0.55,
  "tierBands": { "small_max": 0.03, "large_min": 0.12 },
  "tierTravel": { "S": 0.04, "M": 0.025, "L": 0.015 },
  "titleSignature": true, "titleSignatureExclude": ["cover", "section", "closing", "quote"],
  "slides": [ { "slide": 2, "archetype": "kpis", "totalMs": 1140, "shapeCount": 25,
    "allowedStatic": [ { "shape": "p_page", "role": "p", "reason": "skip" } ],
    "effects": [ { "shape": "r_card0", "role": "r", "class": "container",
                   "unit": "i0", "beat": 2, "effect": "RiseSmall", "effectId": 34,
                   "durationMs": 360, "delayMs": 290, "direction": null, "from": null,
                   "family": "rise", "tier": "M", "bar": false, "gesture": true,
                   "travel": 0.025, "reason": "container:rise" } ] } ] }
```

`class` / `unit` / `beat` / `reason` 是编排审计用的附加字段，`inspect_deck.py` 会读；
旧版 spec 没有这些字段时，新校验自动跳过。v2 追加：

- `selectionModel: "v2"`：走族白名单、手势预算、跟随、占比等新校验；没有该字段的
  旧 spec 仍走 `fade_only_motion` / `container_motion` / `motion_budget_per_page`。
- 每条 effect 的 `family`（fade/reveal/zoom/rise/rotate）、`tier`（S/M/L）、`bar`、
  `gesture`；`rise` 另带 `travel`。`--overrides` 改过效果的条目会带 `override: true`，
  白名单校验跳过它（族字段已同步改写）。
- `gestureBudgetPerPage` 与 `motionBudgetPerPage` 同值，都排除 `class == "title"`。
- `classRules` / `familyIds` / `tierBands` / `tierTravel` 是 spec 自带的判定表，
  校验器不读 `choreography.json`，所以单份 spec 可以独立复验。

- `order`：`page`（默认）按整页 (y, x) 铺一条单调延迟；`role` 是旧行为，按角色基准延迟叠加。
- `allowedStatic`：本页**有意不入场**的形状，`reason` 为 `skip`（profile 的 skip 角色）、
  `unknown`（角色没有对应配置，验收会判 FAIL）、`morph`（由平滑转场接管），
  或组件保护的 `component`（成员上一页同组件有同名对应，已删入场，见下面的 `components`）。
  组件记录里的 `kept`（`foreign_counterpart` / `covered_anchor`）与 `ambiguous` 形状
  **保留**第一版入场，不写入 `allowedStatic`；旧 spec 的 `component-ambiguous` 条目与
  v3 记录的 `no_counterpart` 仍可读，但不再生成。
  `morph` 条目有两个来源：`motion_spec.py --morph-plan` 在排动画时直接写入（轨道成员原名、
  `!rail_track`），`morph_apply.py._sync_spec` 再把它们映射成 `!!` 名。`--no-anim` 的
  `morph-only` 条目来自 `motion_spec --morph-plan --no-effects`，只用于显式
  `animMode="morph-only"` 下的静态比例说明；不要手写冒充。
- `components`（可选，顶层，`motion_spec --morph-plan` 默认写入）：组件保护的可追溯记录，
  每条对应一个锚点：

  ```json
  { "page": 8, "anchor": "r_card7", "track": "!!hero3", "state": "chain_start",
    "unit": "card6", "anchorBbox": [0.78, 2.36, 6.33, 5.70],
    "areaRatio": 0.2236, "over_cap": false, "covered_anchor": null,
    "members": [ { "shape": "r_card8", "rule": "R1+R2", "unit": "card6",
                   "bbox": [0.78, 2.36, 6.33, 2.42] } ],
    "kept": [ { "shape": "b_s12", "rule": "R1", "unit": "card6",
                "bbox": [0.80, 2.50, 2.10, 2.78],
                "reason": "foreign_counterpart" } ],
    "ambiguous": [ { "shape": "r_card9", "rule": "R3", "unit": "card9",
                     "bbox": [1.94, 2.45, 3.45, 5.47], "areaRatio": 0.045 } ] }
  ```

  `state` 为 `continuous`（上一页同轨有成员）或 `chain_start`；`over_cap` 为真时
  不扩展（成员保留原动画）。`covered_anchor` 只在锚点之上压着面积 ≥ 页面 90% 的形状时
  非 null（`{ "shape": 盖板名, "areaRatio": 1.0 }`），此时该锚点不扩展，成员全部保留。
  `rule` 为 `R1` / `R2` / `R1+R2` / `R3`。
  `kept` 只在 `continuous` 出现，两种 reason：`foreign_counterpart`（上一页有同名形状，
  但不在该轨上一页的组件里）与 `covered_anchor`（锚点被盖板压住）。
  其余成员删普通入场，`reason=component` 的 `allowedStatic` 只登记删掉的那些。
  `members` 仍是 R1∪R2 原始集合，删入场的成员 = `members` 减去 `kept`；
  `ambiguous` 一律保留原入场、只登记。
  名称初建时为 inventory 原名；`morph_apply._sync_spec` 会把 `allowedStatic`、`effects`、
  `components`（`anchor`/`track`/`members`/`kept`/`ambiguous`）与 `componentShifts`（`before`/`after`）
  全部同步映射为重命名后的 `!!` / `!` 名字，保证 `inspect_deck` 校验一致。
  卡片组件（`_card_component_groups`）的记录额外带 `kind: "card"`、`trackMember`、
  `counterpart`、`counterpartBbox`、`ratio`：

  ```json
  { "page": 14, "kind": "card", "anchor": "r_card5", "track": "r_card5",
    "trackMember": false, "state": "continuous", "unit": "card5",
    "anchorBbox": [0.78, 2.44, 3.75, 3.06], "areaRatio": 0.1148,
    "over_cap": false, "covered_anchor": null,
    "members": [ { "shape": "r_card5", "rule": "self", "unit": "card5",
                   "bbox": [0.78, 2.44, 3.75, 3.06] },
                 { "shape": "r_card6", "rule": "R2", "unit": "card5",
                   "bbox": [0.80, 2.50, 2.10, 2.78] } ],
    "kept": [], "ambiguous": [],
    "counterpart": "r_card21", "counterpartBbox": [1.92, 4.17, 0.89, 1.21],
    "ratio": 10.671 }
  ```

  卡片记录恒为 `continuous`；`rule` 增加 `self`（卡片自身）。`counterpart` / `ratio`
  只作取证（上一页卡片按 max IoU、并列取中心距最近），不作删除门槛。卡片本身是
  `!!heroN` 轨道成员时 `track` 为该轨道名、`trackMember=true`，`members` 不含卡片
  自身（轨道入场由链起点规则管理）。卡片规则命中的形状会从轨道记录的 `kept` /
  `ambiguous` 中移除。`members` 里 `!` / `!!` 开头与 chain_start 成员不参与。
- `componentShifts`（可选，顶层）：组件筛选后的空档前移登记，只在 `components` 存在时写出。
  每项 `page`、`position`（`page_start` / `between`）、`gapMs`（原空档）、`shiftMs`（前移量），
  `after` / `before` 是空档两侧的形状名。只调 `delayMs`，不改 effectId / 时长 / 方向。
- `morphSlides`（可选，顶层）：被 Morph 接管的页码数组，由 `motion_spec --morph-plan`
  生成、`morph_apply._sync_spec` 合并。`inspect_deck.py` 据此跳过页级多样性；
  带该字段的 spec 必须仍能通过 `entrance_coverage` 与 `static_ratio`。
- `animMode`（可选，顶层）：只有 `"morph-only"` 是显式授权。此时 `allowedStatic` 里
  `role/reason="morph-only"` 的登记项才可从「意外静态比例」中扣除；`inspect_deck
  --morph-only` 会同时输出 `raw_static_ratio`（扣除前）与 `intentional_static_count`
  （显式登记数）。普通模式、缺少 `animMode`、或把普通形状伪标成 morph/morph-only
  都不扣除，覆盖遗漏仍判 FAIL。链起点 `morph-entry` 允许，普通入场不允许。
- `morph-entry`（effect 的 `role`）：链起点补入场。`motion_spec --morph-plan` 用成员原名
  生成，`morph_apply._sync_spec` 映射成 `!!` 名并补 `family`/标 `override`；
  全篇每条轨道起点只能有一份，不能由普通效果或手写计划重复补。
- `staticRatioMax`：单页静态形状占比上限，超过判 `static_ratio` FAIL；由 profile 的
  `static_ratio_max` 决定，默认 0.35。
- 可见形状 = `effects` ∪ `allowedStatic`。两边都没有的形状由 `inspect_deck.py` 的
  `entrance_coverage` 报出来，避免「只动画了一半」的稿子通过验收。

需要逐形状微调时给 `motion_spec.py --overrides`：

```json
{ "4:c_fig": { "effect": "Wipe", "effectId": 22, "durationMs": 600, "direction": 1 } }
```

键是 `页号:形状名`（或全局 `形状名`）。

## 5. morph.json（贯穿式平滑计划）

```json
{
  "deck": "out/deck.pptx",
  "duration": 1.0,
  "slides": [2, 3, 4, 5],
  "tracks": [
    {
      "name": "!!hero",
      "members": {"2": "c_fig", "3": "c_fig", "4": "r_card", "5": "r_panel0"},
      "convert_pictures": true
    },
    {
      "name": "!!t_title",
      "members": {"1": "t_title", "2": "t_title", "3": "t_title", "4": "t_title", "5": "t_title"}
    }
  ],
  "exclude": ["b_h1", "b_t1"],
  "remove_entrances": true,
  "add_entrances": [
    {"slide": 2, "shape": "!!hero", "effectId": 10, "durationMs": 500, "delayMs": 805, "direction": null}
  ],
  "spec": "out/build/anim_spec.json",
  "backup": "out/deck.pre-morph.pptx"
}
```

- `slides`：进入切换使用 Morph 的页（通常 2..N；第 1 页没有进入切换）。
  默认由 `scripts/morph_first.py` 自动生成；单页/空 deck 写 `"noop": true` 与 `slides: []`，
  `morph_apply.py` 按 no-op 成功返回且不碰 COM。
- `deck` / `spec` / `backup`：相对路径先按当前目录解析，找不到再沿计划文件的上层目录逐级找。
- `tracks[].members`：页码 → 该页现有形状名；脚本会把它们改成 `tracks[].name`。
  报头可按 inventory 后缀名生成：`p_page2`…归到 `!!p_page`，`k_chapter2`…归到
  `!!k_chapter`，`rule2`…归到 `!!rule`；`t_title2` 不并入 `!!t_title`。
- `tracks[].convert_pictures`：默认 true；图片换 `p:sp` + `a:blipFill`。
- `tracks[].allow_photo`：默认 false；手写计划确实要让整幅照片跨页变形时置 true，
  否则 `morph_audit` 的 `hero_not_on_photo_pages` 判 FAIL。`morph_plan.py` 不产出该字段。
- `static_shapes`：生成器补的、不参与 morph 但也不入场的形状（如 `!rail_track`）；
  `morph_apply.py` 把它们写进 spec 的 `allowedStatic`，避免被 `entrance_coverage` 误报。
- `exclude`：全局列表，或 `{"b_h1": [6, 7]}` 按页排除；脚本加 `!` 前缀。
  按页排除只改这些页，`anim_spec.json` 也按页同步，不会影响其他页的同名形状。
- `remove_entrances`：删 `slides` 页上轨道成员的入场（默认 true）。
- `add_entrances`：补回链起点/特例的入场；`direction` 可选。`shape` 写**轨道名**
  （`!!hero`），不是成员原名；`motion_spec --morph-plan` 会在该页轨道 members 里找到
  成员原名生成 `morph-entry`，`morph_apply` 再映射成 `!!`。`morph_audit` 会检查
  链起点（上一页没有同源成员）确实有入场。`morph_plan.py` 会为从第 2 页以后开始的
  每条轨道自动生成一项：沿用该形状在 spec 里的效果与时长，位移/旋转类降级为 Fade 300ms。
- `spec` / `backup`：可选；spec 会同步删条目、改名、补条目、重算 totalMs。

`effectId` 与 anim_spec 相同：Fade 10、Stretch 17、Wipe 22、Zoom 23、Float 30、
GrowAndTurn 31、RiseUp 34。完整方法与排错见 `references/morph.md`。

---

## 6. P2–P4 扩展产物契约（Step 0 / Preview Studio / Preserve-Edit / Narration / Static-Only）

### 6.1 `source/data_facts.json` 与 `source/assets_manifest.json`（`ingest_source.py`）
- `data_facts.json`：`{ formatVersion: 1, sources[], sections[], tables[{id, source, location, headers, rows}], metrics[{id:"F001", value, unit, raw, context, source, location}] }`。
- `assets_manifest.json`：`{ formatVersion: 1, minImagePx, totalExtracted, filteredOut:{reason:count}, images[{id:"IMG01", file, relPath, source, location, width, height, aspectRatio, sha256, caption}] }`。

### 6.2 `build/review_annotations.json`（`preview_studio.py`）
- `{ formatVersion: 1, brief, updatedAt, annotations[{id, page, xPct, yPct, text, resolved, createdAt}] }`。

### 6.3 `patch_ops.json`（`patch_deck.py`）
```json
{
  "theme": "swiss-modern",
  "patches": [
    {
      "page": 2,
      "replace_text": [{ "shape": "t_title", "text": "新标题" }, { "match": "2025", "to": "2026" }],
      "replace_table": [{ "shape": "c_table", "cells": [[1, 2, "99.9"]] }],
      "replace_image": [{ "shape": "c_fig", "path": "photos/new.jpg" }],
      "delete_shapes": ["b_old_card"],
      "notes": "更新后演讲者备注"
    },
    {
      "page": 5,
      "replace_slide": { "archetype": "table", "title": "替换表格页", "headers": ["A","B"], "rows": [["1","2"]] }
    }
  ]
}
```

### 6.4 `narration/narration_spec.json`（`narration_sync.py --with-narration`）
- `{ formatVersion: 1, deck, engine, voice, totalDurationMs, deckSrt, slides[{slide, text, durationMs, audioFile, srtFile, sentences[{text, startMs, endMs}]}] }`。

### 6.5 Brand/Layout 解耦与 `--static-only` 报告字段
- `brief.json` 顶层可选 `"brandTheme": "<theme_name_or_path>"`；`deck_shapes.json` 的 `hybridSummary` 记录 `brandTheme` 与 `brandWcagOk`。
- `inspect_deck.py --static-only` 产出的 JSON 顶层带 `"staticOnly": true`，`spec_load`、`_SPEC_GATE_CHECKS` 与 `_COM_CHECKS` 均登记 `status="EXEMPT"` 且 `exemptReason="static-only delivery mode (--static-only)"`；结构/占位/告警/悬空引用失败仍判 `FAIL` 且 `deliverable=false`。

