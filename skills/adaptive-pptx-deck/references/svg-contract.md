# 受控 SVG → 原生 DrawingML 契约（`svg-contract`）

本规范定义 `adaptive-pptx-deck` 第三编译通道（`source: "svg"` / `archetype: "svg"`）的合法 SVG 子集。
目标：**让大模型在复杂架构图、非对称信息图、咨询框架、流程拓扑等高自由度页面上彻底摆脱 16 个标准原型（含 `table`）的束缚，同时保证编译产物 100% 为 PowerPoint 原生可编辑矢量形状，且无缝通过 `morph_first.py`、`inspect_deck.py` 与四态验收门禁。**

---

## 1. 何时使用 `svg` 通道（选路护栏）

- **推荐用 `svg`（全篇建议占 15–35%）**：系统/技术架构图、分层/环形/飞轮/漏斗等定制信息图、非对称咨询版式、带多连线与节点的拓扑/价值链/因果图。
- **仍优先用 `template` / `engine`（全篇占 65–85%）**：封面、章节、目录、常规要点、KPI 卡片、标准对比、标准时间轴、原生数据图表（`split`/`grid`）与原生数据表（`table`）。

---

## 2. 画布与主题令牌

1. **根节点**：必须声明 `viewBox="0 0 960 540"`（或其他正数 16:9 比例 `viewBox`）；编译时自动等比映射到目标母版的 `W × H`（pt）。
2. **安全净空**：
   - 当页面 `chrome="furniture"`（默认）或 `"full"` 时，顶部预留报头/导航区、底部 `y > 502` 预留页码与脚注区；
   - 左侧 `x < 10` 预留给 Morph 进度轨（`!!rail`），前景卡片与文字不得压在 `x < 10`（整幅底色块 `data-role="a_bg"` 除外）。
3. **主题令牌自动替换**（编译与 lint 前按当前 `theme.json` 展开，换主题自动变色变字）：
   - 颜色：`{{bg}}`、`{{panel}}`、`{{panel_hi}}`、`{{accent}}`、`{{accent2}}`、`{{accent3}}`、`{{warn}}`、`{{on_warn}}`、`{{text}}`、`{{muted}}`、`{{dim}}`、`{{hair}}`、`{{on_accent}}`、`{{block}}`、`{{on_block}}`、`{{on_block_muted}}`、`{{grad_from}}`、`{{grad_to}}`（自动展开为 `#RRGGBB`；同样兼容 `var(--accent)` 写法）。
   - 字体：`{{font_latin}}`、`{{font_cjk}}`、`{{font_head_latin}}`、`{{font_head_cjk}}`。

---

## 3. 元素白名单与禁区

| 类别 | 允许 | 禁止（`svg_lint.py` 硬报错） |
| :--- | :--- | :--- |
| **基本图元** | `<rect>`（含 `rx`/`ry` 圆角）、`<circle>`、`<ellipse>`、`<line>`、`<polyline>`、`<polygon>`、`<path>`（全指令 `M/L/H/V/C/S/Q/T/A/Z`） | `<foreignObject>`、`<iframe>`、`<video>`、`<audio>` |
| **文字** | `<text>`、`<tspan>`（支持 `x`/`y`/`dx`/`dy`、`font-size`、`font-weight`、`font-style`、`fill`、`text-anchor`、`dominant-baseline`） | 极小字号（`< 6pt` 报错，`< 8pt` 告警） |
| **样式与特效** | 内联属性与 `style="..."`、`<linearGradient>` / `<stop>`、`opacity` / `fill-opacity` / `stroke-opacity`、`stroke-dasharray`、`<marker>` 箭头、`data-shadow="card"`（映射原生 `<a:outerShdw>`） | `<script>`、`<animate*>`、`<mask>`、`<filter>`/`<fe*>`（含 `<defs>` 内嵌套）、所有 `<style>` 标签 |
| **图片与图标** | 本地路径 `<image href="assets/..." />` + 简单 `<clipPath>`（圆形/圆角矩形）；内置矢量图标 `<use href="#icon:rocket" x="..." y="..." width="..." height="..." stroke="{{accent}}"/>` | 外链 URL（`http://`/`https://`）、内联 `data:` URI 位图、无文本的整页位图伪装（面积 ≥ 85% 且无 `<text>`） |
| **分组与变换** | `<g transform="..." data-unit="card0">`（支持 `translate`/`scale`/`rotate`/`skewX`/`skewY`/`matrix`） | 无（编译器会**自动矩阵折叠并扁平化**为顶层 `p:sp`，避免 `p:grpSp` 破坏 Morph） |

---

## 4. 动效与 Morph 语义标注（可选，推荐）

编译器严格遵守 `adaptive-pptx-deck` 的角色命名契约：

- **`data-role`（或合法角色前缀的 `id`）**：如 `data-role="r_card0"`、`data-role="b_h0"`、`data-role="b_t0"`、`data-role="l_link0"`、`data-role="q_icon0"`、`data-role="t_title"`。全页唯一，不得重复。
- **`data-unit`**：逻辑入场单元名（如 `<g data-unit="u0">...</g>`）。扁平化后同组所有形状继承同一 `unit` 写入 `deck_shapes.json`，实现「卡片底板 + 标题 + 图标 + 正文」同拍入场。
- **自动兜底**：未显式写 `data-role` 的元素，由编译器按几何与图元类型自动分配合法角色前缀名与空间包含 `unit`，保证 100% 满足 `motion_spec.py` 与 `inspect_deck.py` 覆盖率检查。

---

## 5. `brief.json` 接入写法

```json
{
  "archetype": "svg",
  "source": "svg",
  "kicker": "SYSTEM ARCHITECTURE",
  "title": "三层智能编排架构全景",
  "chrome": "full",
  "svg_file": "svg_slides/p04_arch.svg",
  "footnote": "数据来源：内部架构评审 2026",
  "notes": "这一页用原生矢量架构图展示三路混合编排的数据流。"
}
```

- `chrome` 取值：
  - `"full"`：由引擎统一绘制主题方言报头（`k_kicker` + `t_title` + `k_rule`）+ 页码/脚注/章节导航；SVG 只需画内容区（推荐 `y: 115..495`）；
  - `"furniture"`（默认）：SVG 自画完整页面，引擎仅补页码/脚注/章节导航；
  - `"none"`：完全由 SVG 自主控制（如定制全出血封面/信息图）。
- 支持 `svg_file`（相对 `brief.json` 的路径）或内联 `svg` 字符串；若两者皆缺或 `svg_lint.py` 报错，构建记录 `SVG_INVALID` / `SVG_MISSING` 告警并画占位阻断交付。
