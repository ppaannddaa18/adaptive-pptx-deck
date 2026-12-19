# 方案 B 模板中心、三路混合编排与建页细则

本文档承接 `SKILL.md` 第 2 步与第 3 步的详细机制与配置说明，供排查模板检索、绑定、建页降级、Preview Studio、跨平台静态交付与配音时查阅。

---

## 1. 可插拔原生可编辑 Provider（`scripts/template_providers/`）

默认内置 **7 大在线原生可编辑源 + 本地库**，并发检索默认返回 **20 格（4×5）** 联系表（超过 24 格自动分页），默认按 **100 分制综合质量排序（`--sort quality`）**（来源设计质量分 45 + 主题相关性 35 + 结构/页数/许可 15 + 站内排位 5，并设单源上限防刷屏；如需轮询可传 `--sort roundrobin`），内置 90+ 高频中英主题扩展词表：

| Provider | 说明 | 许可与署名处理 |
|---|---|---|
| `slidescarnival` | 实时检索且过滤直链 `/pptx` | 尾页脚注自动附加 CC BY 4.0 署名 |
| `presentationgo` | WP REST API 检索 700+ 原生可编辑模板，自动将 `.potx` 无损归一化为 `.pptx` | Free |
| `thepopp` | 日本极简设计工作室（The Power of PowerPoint）约 18–20 套超级母版，单套 80–114+ 页、99% 纯矢量无图可编辑 | 免费商用免署名 |
| `googleslidesthemes` | 259+ 原创 25 页现代编辑风母版（100% 可编辑），sitemap 缓存检索 + 直链 `.pptx`（支持 Google Slides 导出回退） | Free |
| `slidesmania` | WP REST API 检索创意/教育/科普模板（~300+ 套），通过 Google Slides 直链导出原生 `.pptx` | 尾页脚注附加 SlidesMania 署名 |
| `allppt` | WP REST API 检索全行业 840+ 套高页数原生 `.pptx` 直链模板 | 免费免署名 |
| `showeet` | WP REST API 检索高质感几何商务/信息图模板，自动解包 S3 `.zip` 提取 16:9 `.pptx` | 联系表标明 `CC BY-NC-SA 4.0`，尾页脚注附加署名 |
| `local` | 全局库 `~/.adaptive-pptx/templates/` + `--local-dir` 临时挂载，支持 `.pptx`/`.potx`（`import` 另支持 `.zip`）及零成本内置缩略图预览 | 导入 Slidesgo 等本地精品母版时自动识别署名/许可与固定辅助页（`Instructions for use` / `Storyset` / `Alternative resources`），并保护高密度矢量封面不被误判为图标素材库 |

---

## 2. 方案 B 核心防线与三路混合编排机制（`template_hub.py` + `template_index.py` + `template_bind.py`）

- **自动派生主题**：模板入库建索引时自动从 XML/渲染色板提取 WCAG 达标的 `theme.json`，供引擎页与品牌重映射复用。

- **严禁位图与无效/受限模板（全链路五道硬拦截）**：彻底禁止整页位图/「位图色板」模板、1 页模板及含 `UNAUTHORIZED COPY` / `This file was copied without permission` 提示页的文件；`fetch`、`import`、`template_index.py`、`build_deck.py` 与 `local` 扫描五道关口均自动检测（页数 `< 2`、含未授权复制提示页、或原生可编辑文本页占比 `< 30%` / 为 `0` 直接报错拒收并自动回滚清理）。
- **人工看图选模门禁**：`search` 必出 `candidates_contact.jpg` 预览图，`fetch` 必须显式传 `--pick`，禁止静默盲选，也不要擅自跳过选模改用其他默认主题。
- **精准槽位与配图保护**：
  - `template_index.py` 使用 `shapePath`（支持递归 `GroupShape`）杜绝同名形状碰撞，自动识别成对 `(item_i_head, item_i_body)` 双层槽位，区分 `photo_slot`（内容照片槽）与 `decor_art`（抽象装饰图）。
  - 有图时保留原图异形遮罩原地替换 blob；无图时避开含必需照片槽的模板页（优先改选无图版式或回退引擎）；多余未替换照片槽自动移除、缺失配图画规范 `c_fig_ph` 占位以触发门禁。
  - 中文回填经本机 `matplotlib` 校验补齐真实中文字体并缩字拟合，仍溢出时记录 `OVERFLOW_FALLBACK` 并自动切回引擎版式重绘。
- **智能三路混合分工与全链路兼容**：
  - **Template 通道（`source="template"`）**：叙事/氛围页（封面、章节、目录、要点、图文、步骤、时间线、金句、尾页）优先克隆模板原页。
  - **Engine 通道（`source="engine"`）**：高密度数据/图表/表格页（`kpis`、`matrix`、`compare`、`table` 及含 `charts` 的页面）由 `archetypes.py` 按模板色板绘制原生可编辑图表/表格，并**自动继承模板内容页的原生 `<p:bg>` 底纹**（可设 `inherit_template_bg: false` 关闭）。
  - **SVG 通道（`source="svg"`）**：高自由度架构图/复杂信息图经 `svg_lint.py` 静态门禁后，由 `svg_to_dml.py` 扁平化编译为原生 DrawingML（无 `p:grpSp` 嵌套，保留 `<g data-unit>` 分组元数据）。
  - 脚注/页码自动按底边亮度反色（支持单页 `source: "template" | "engine" | "svg"` 覆写）。
  - 默认同文档 OOXML 克隆（保持根组 `cNvPr id=1` 规范，预留 `--clone-engine com` 兜底），彻底清除原页旧动画与旧切换，经 `retrofit/inventory.py` 补全角色名写入统一 `deck_shapes.json`，无缝衔接 `morph_first.py`、`inspect_deck.py` 与 `render_qa.py`。
  - 离线回归自检：`python "$SK\scripts\test_planb_offline.py"`。

---

## 3. 建页产物契约、降级门禁与局部预览

### 清单单位与渲染规则
- 产物：`out/deck.pptx` 与 `out/build/deck_shapes.json`（逐形状角色与几何）。
- 清单的 `x/y/w/h` 是**点（pt）**，顶层显式声明 `formatVersion: 2`、`geometryUnit: "pt"` 与页面尺寸 `widthPt`/`heightPt`；`motion_spec.py` 会先经 `units.normalize_inventory` 换算成英寸再判定，不要手改成英寸，也不要删掉单位声明。
- 图表按图框尺寸现场渲染（1pt=1pt），照片按目标尺寸以 200dpi 裁切调色。
- 图表每组 `series[].values` 必须与 `categories` 等长（不截断、不补零、不广播）；长度不一致会在构建时记 `CHART_DATA` 告警并画占位，原始 `chart_kit.render` 抛 `ValueError`。

### 构建降级与占位门禁
- 构建降级（缺图、坏图/无法识别、未知 scrim 模式、KPI 缺值等）会写进 `out/build/deck_shapes.json` 顶层的 `warnings[]`（格式 `CODE page=… briefPage=… slot=… material=… reason=… action=…`）并把 `degraded` 置 `true`。
- 图片/表格/SVG 缺失、非法或解码失败还会画出占位形状 `a_bg_ph` / `a_bg_ph_t` / `c_fig*_ph` / `c_tbl_ph` / `c_svg_ph`。
- **占位或降级稿不可交付**：`inspect_deck.py` 的 `no_placeholder_shapes` / `build_warnings` 会判 FAIL，`deliverable=false`。
- 源文件读失败、输出写满、缓存提交失败等 I/O 错误会以 rc=1 结束，不会把本次构建当成成功；提交层失败按 `safeio` 的备份回滚处理。

### 图片蒙版、缓存与局部预览
- 图片 `scrim` 只有显式给出非空对象时才压暗；未声明、`null`、`{}` 都不自动套用主题默认蒙版，`{"mode": "none"}` 明确关闭。
- 输出缓存包含主题与算法版本，换主题或算法升级不会复用旧图。
- `--pages 2,5` 只用于预览局部：页脚保留简报里的原始页码（如“2 / 7”），inventory 的 `index` 是输出页序、`briefPage` 是简报原页号。**交付前用不带 `--pages` 的命令重建一次。**

---

## 4. 本地交互式预览工作台（Preview Studio）

```powershell
python "$SK\scripts\preview_studio.py" --brief "$OUT\brief.json" --out "$OUT" --template-id "<template_id>" --port 8765
```

- 零 Node/npm 依赖（Python 标准库 `http.server`）。
- 浏览器内支持：缩略图导航、`svg` 实时矢量预览、`deck_shapes.json` 包围盒叠加、表单编辑 `brief.json`、点击「重建本页」后台执行 `--pages N` 局部重绘，以及画布打点批注（持久化至 `build/review_annotations.json`）。
- 所有修改严格回写源码层，绝不绕过构建链私改 PPTX XML。

---

## 5. 跨平台静态交付模式与按需配音（Opt-in）

- **纯静态/非 Windows 交付（`--static-only`）**：macOS/Linux 或客户明确要求无动效时，运行 `guide.py next --out "$OUT" --static-only` 或 `inspect_deck.py --deck "$OUT\deck.pptx" --static-only --json "$OUT\build\audit.json"`，严格校验结构/占位/告警/悬空引用（任一失败仍阻断交付），仅将动效与 COM 登记为 `EXEMPT`（显式豁免而非 `INCOMPLETE`），默认动效模式红线 6 毫不松动。
- **演讲备注配音与自动翻页（Opt-in）**：显式传入 `--with-narration` 时运行 `narration_sync.py` 读取 `notes`，生成逐页 `.srt`、`narration_spec.json` 与可选 `<stem>_narrated.pptx`（不传该开关无任何副作用）。
