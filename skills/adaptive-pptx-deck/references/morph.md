# 贯穿式平滑（Morph）

这是一条可复用的“大元素跨页连续”生产线。它解决的不是“给一页加个切换”，
而是：**某几个元素从第一页到最后一页始终在场，翻页时移动、缩放、变形，
其余内容交叉淡化。**

## 1. 先判断值不值得做

适合：

- 报头（标题 / 眉题 / 页码）跨所有内容页，位置稳定。
- 一条进度轨、一个章节标记，随页推进。
- 一个“主视觉块”：每页的图表 / 照片 / 大卡片，按页改名后连续变形。
- 用户明确要求“平滑贯穿始终”“大块跟着内容走”。

不适合：

- 相邻页没有同名对象，也没有可补的视觉锚点。
- 需要逐字/逐词变形（`option="byWord"` / `byChar"` 会把全篇文字都卷进来）。
- 目标机器不是 PowerPoint 2019/365；旧版会走 fallback 的 fade。

## 2. 结果是什么样

- 第 2–N 页全部是 Morph（1 秒左右）。
- 匹配元素连续移动/缩放；未匹配元素交叉淡化。
- 匹配元素在目标页**不能有入场动画**，否则它一开始是隐藏的，Morph 接不住。
- 其余元素的入场动画照旧，在切换结束后播放。
- 静态渲染与改前逐像素一致——平滑只改切换，不改版式。
- **默认由 `morph_first.py` 编排**：先定 Morph 轨道，再只给剩余形状排动画，最后写切换
  与动画。动画是第二层；`--anim-first` 才回到“先动画、后补 Morph”的旧顺序。

## 3. 六条硬规则

1. **命名空间是 p159，不是 p14。**
   正确结构：
   ```xml
   <mc:AlternateContent>
     <mc:Choice Requires="p159">
       <p:transition spd="slow"><p159:morph option="byObject"/></p:transition>
     </mc:Choice>
     <mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback>
   </mc:AlternateContent>
   ```
   `p159` 的 URI 是 `http://schemas.microsoft.com/office/powerpoint/2015/09/main`。
   `p14:morph` 会被 PowerPoint 静默丢弃，表现是“设置成了平滑，放映只是淡入”。

2. **让 COM 写切换，不要手拼 XML。**
   ```python
   tr = pres.Slides(i).SlideShowTransition
   tr.EntryEffect = 3954      # ppEffectMorph
   tr.Duration = 1.0          # 秒
   ```
   PowerPoint 会自己写 canonical 的 `mc:AlternateContent` + p159 + fade fallback。
   写完读回 `EntryEffect == 3954` 和 `Duration`。

3. **元素级匹配靠名字。**
   同一元素在相邻页必须同名。`!!name` 强制匹配，`!name` 禁止匹配。
   非相邻页同名不会互相影响（Morph 只比较前后两页）。
   一组等大的卡片里选一张当主块时，另外几张如果跨页重名，必须加 `!`，否则会乱飞。

4. **图片必须换成形状。**
   PowerPoint **不会在 `<p:pic>` 与 `<p:sp>` 之间插值几何**，即使同名、带 `!!`。
   把图片换成同尺寸的 `<p:sp>`，填充改成 `<a:blipFill>` 引用同一张图、同一个 `r:embed`。
   渲染不变，但 Morph 会把位置和尺寸一路插值。图片自带的描边与阴影/发光
   （`a:ln`、`a:effectLst`）也必须一起搬过去，只搬 xfrm/blipFill 会丢效果。
   `morph_apply.py` 默认对轨道成员做这个换壳（`convert_pictures` 可关）。
   透明图片（例如透明底图表）自带阴影时，换壳后的阴影按矩形轮廓投影，与原图的像素轮廓
   不同；要求逐像素一致时，先去掉这类图片的阴影，或不要把它放进轨道。
   组内的子元素不做换壳——PowerPoint 不匹配组内元素，先取消组合。

5. **目标端不能有入场动画。**
   入场效果让形状在 t=0 隐藏，Morph 把它当成“目标页不存在”，于是只做淡入。
   删除目标页上该形状的入场；**起点页可以保留**，因为翻页时它已经可见。
   链的第一页没有上一页源，若删掉入场会“直接以终态出现”，显得突兀——用
   `add_entrances` 补一个与同组元素同拍的入场：沿用 spec 的效果；位移类降级为 Fade。

6. **逐页连续，不要断档。**
   轨道在 2、3、4 页有成员，但第 5 页没有，则 4→5 的平滑接不到它。
   要么每页都有成员，要么接受一次淡出/淡入并把断档写进计划。
   `morph_audit.py` 会把断档报成 FAIL。

## 4. 规划：先画一张轨迹表

| 页 | 轨道 | 现有形状 | 类型 | 位置尺寸 | 备注 |
|---|---|---|---|---|---|
| 2 | `!!hero` | `r_card1` | 卡片 | 528,248 · 376×92 | 链起点，沿用 spec（位移类降级 Fade） |
| 3 | `!!hero` | `c_plant` | 照片 | 528,128 · 344×235 | 换壳 |
| 4 | `!!hero` | `d_root` | 树根 | 380,116 · 200×56 | |
| 5 | `!!hero` | `c_roe` | 图表 | 44,122 · 462×302 | 换壳 |

选“主视觉块”的默认规则：

1. 每页面积最大的**非文字块**（卡片 / 图片 / 图表 / 图形，不含 text box）。
2. 面积相同取离页面中心最近的一张。
3. 没有大图的页：用现有卡片 / 图示，或补一张裁切图；不要为了放图挤掉正文。
4. 封面 / 结语是全幅照片时，主块可以隐藏（第 1、12 页不放）。

## 4.5 自动生成计划（morph_plan.py）

轨迹表不用每次手画。`morph_plan.py` 从一份现成 deck 直接产出 `morph.json`：

```powershell
python "$SK\scripts\morph_plan.py" --deck "$OUT\deck.pptx" --spec "$OUT\build\anim_spec.json" `
    --out "$OUT\build\morph.json"
```

它固化的是三条同时工作的线：

| 线 | 怎么找 | 产出 |
|---|---|---|
| 报头 | 先按名字 `t_title` / `k_kicker` / `k_chapter` / `p_page` / `k_rule`（可带 `!!` 前缀），并接受 inventory 的后缀名：`p_page\d+` → `p_page`、`k_chapter\d+`/`k_kicker\d+` → `k_chapter`、`rule\d+`/`k_rule\d+` → `rule`；`t_title2` 不并入 `t_title`。认不到再按几何：标题取页眉区最大字号，眉标取标题上方的小字，页码允许顶部 0.7in 或页脚 15%，短横线允许高 ≤ 0.04in 的填充矩形 | `!!t_title` `!!k_chapter` `!!p_page` `!!rule` |
| 进度轨 | 页面最左边缘，1pt 浅轨 + 2.5pt 主色条，高度 `0.25 + (H-0.25)·(i-1)/(N-1)` | `!!rail`（另加静态的 `!rail_track`） |
| 主块 | 每页面积最大的非文字块；被文字压住面积超过 15% 的降为第二档；整幅标题图、照片页、细线都排除 | `!!hero`、`!!hero2`… |

四条生成规则：

1. **报头按连续页拆段**。`t_title` 缺封面、`p_page` 缺封面和照片页都正常；只要求每段
   连续且 ≥ 2 页。奇正稿 13 页的页码在 3–9 和 11–13 两段（第 10 页是整幅照片，没有页码），
   于是生成 `!!p_page` 与 `!!p_page2`。
2. **照片页显式断档**。整幅图片页（同一张图全篇出现 ≤ 2 次）不进主块链，也不会因为
   页面上有铺满的蒙版/纯色底而被误选——判定看面积，不看形状类型。
3. **不足 2 页的段不建链**。8 页上 0.28in 高的数据条低于 `--min-block-h 0.35`，
   链会在这里断开，而不是硬拉一条长宽比离谱的变形。
4. **链起点自动补入场**。任何从第 2 页以后开始的轨道（`!!hero`、`!!p_page`…）都会在起点页
   补一个入场：沿用该形状在 spec 里的效果与时长；位移/旋转类（Float、RiseUp、RiseSmall 等）
   一律降级为 Fade 300ms，延迟取该形状在 spec 里的 delay。没有这一步，起点元素会以终态
   突然出现，`morph_audit` 会报 `chain_start_entrance`。

只写两处：补进度轨（幂等，已有 `!!rail` 的页跳过；写盘走提交层，原 deck 会先备份为
`<deck>.pre-plan`——同名备份内容一致时复用，内容不同则顺延 `.1`、`.2`……，绝不覆盖旧备份），
以及写 `morph.json`。改名、换壳、切换仍由 `morph_apply.py` 执行。

`<deck>.pre-plan` 是提交层的恢复备份（`commit_files` 失败时用它回滚），它与
`morph_apply.py` 按 `plan.backup` 另建的显式备份（默认 `<deck 去掉扩展名>.pre-morph.pptx`）
并存：两份都要保留，不要互相覆盖或提前删除。

C-lite 从**第 1 页起**就排除所有轨道成员：p1 的 `!!t_title` / `!!k_chapter` / `!!rule` /
`!!hero` / `!!rail` 静态呈现，不进入场节拍；p1 的非轨道形状（如 `t_title2`、正文、卡片）
仍正常入场（第 1 页不做组件扩展）。从**第 2 页起**，轨道成员所在组件的成员默认删普通入场
（上一页没有同名形状也删）；只有三种情况保留第一版效果并登记（见下面的组件规则）。
链起点整组与轨道同拍。计划里的 `static_shapes`（如 `!rail_track`）也是全局排除项，即使
inventory 误给它 `role=b`，`motion_spec` 也不得为它生成入场。

为什么默认要删：Morph 是按名字插值的。过渡期间目标形状已经可见，上一页没有真对应时
PowerPoint 会把它淡入，或者把同名但无关的形状当成同一个对象插值，出现色块扫过、
竖条错位。把组件整体交给 Morph，卡片内容才会随卡片一起平移。

为什么还留三条例外：删得太狠会误伤“本来有真对应”或“根本看不见”的形状——
部分重叠的形状（`ambiguous`）无法判断归属，删了会让局部内容消失；上一页的同名形状
其实属于别的组件（同名异用）时，删掉它会让 Morph 把两个无关对象强行配对；锚点被整页盖板
压住时（下一页开场的全页底板之类的结构），组件本来就不该扩展，压住的内容按第一版播完
即可。

**局限（必须知道）**：PowerPoint 的 Morph 还会按形状类型、位置等启发式配对，本规则只按
名字与几何判断，不能保证过渡期没有错配。交付前必须对成品导出视频，逐过渡核对
（尤其组件成员多、同名形状多、有整页盖板的页）。

组件规则（`motion_spec.py` 的 `_component_groups` / `_protect_components`）：

- **锚点**：`plan.slides` 里的页（第 1 页除外）上的轨道成员；`static_shapes` 与
  inventory 里不存在的轨道名（如 `!!rail`）不作锚点。
- **成员**：R1 同 unit；R2 bbox 完全在锚点 bbox 内且 z 序在锚点之后（四边容差 0.02in）。
  R3 与锚点相交但互不包含 → `ambiguous`。
- **同层条件**：锚点与候选之间隔着面积 ≥ 页面 90% 的盖板时，二者不在同一层，
  R1/R2/R3 都不成立（整页盖板之上的内容不算组件成员，也不判 ambiguous）。
- **面积上限**：R1 的 unit 容器或 R2 的锚点 bbox 超过页面面积 35% 时不扩展，
  记为 `over_cap`，兄弟保留原动画。
- **continuous 默认删入场**：成员删普通入场并写
  `allowedStatic(role=morph, reason=component)`。
- **例外 1 `ambiguous`**：一律保留第一版效果，只记在 `components[].ambiguous`，
  不删入场、不写 `allowedStatic`。
- **例外 2 `foreign_counterpart`**：上一页存在同名形状，但它不属于同一轨道在上一页的
  组件（锚点本身，或它在上一页按 R1∪R2 判出的原始成员；该原始集合不做本条过滤，避免
  循环依赖）→ 保留第一版效果，记进 `components[].kept`，reason `foreign_counterpart`。
  上一页有同名、但该轨上一页没有可判锚点时同样按外部对应保留。
- **例外 3 `covered_anchor`**：锚点之上（z 序更高）存在面积 ≥ 页面 90% 的形状时，
  该锚点不扩展，成员全部保留第一版效果，reason `covered_anchor`，记录里另带
  `covered_anchor: {shape, areaRatio}`。优先于 `over_cap` 以外的判据（`over_cap` 仍先短路）。
- **chain_start**：成员删原入场、按该轨 `add_entrances` 补同拍（`role=morph-entry`），
  三条例外不影响链起点。
- **卡片组件（F3，`_card_component_groups`）**：第 2 页起，`role=r`、高度 ≥0.5in、非
  `!!`、未超页面 35% 面积上限、未被整页盖板压住、且不在轨道组件记录中的非轨道卡片，
  只要上一页存在任意卡片即视为跨页卡片组件。记录 `kind=card`、`track=anchor=卡片名`。
  成员 = 卡片自身 + 同层且 `z > card.z` 且 bbox 完全包含（容差 0.02in）的内容，嵌套归面积最小的卡片；
  默认删掉成员的全部入场，写 `allowedStatic(reason=component)`。所有已由轨道组件管理的锚点及其
  `members`/`kept`/`ambiguous` 均被排除，不覆盖 v4 规则 2/3 与 `over_cap`。
- **空档**：筛选后页首/相邻效果空档 > 400ms 时，把空档之后的效果整体前移
  (空档−400)ms，只改 delay；登记在顶层 `componentShifts`。
- **开关**：默认开启；`--no-component-protect` 关闭后输出与旧版逐字节相同。
  `--no-effects`（morph-only）不参与组件保护。

`inspect_deck.py` 的四项组件检查：`component_no_entrance`（continuous 记录里未列入
`kept` 的成员、以及 `reason=component` 的登记不得有入场；`kept` 与 `ambiguous` 不要求）、
`component_chain_start_sync`（链起点整组与锚点同拍）、`component_anchor_valid`
（记录锚点经 sync 后以 `!!<track>` 存在于本页；`reason=component` 却没有记录判伪保护）、
`component_record_complete`（component / component-ambiguous 登记都能追溯到记录；
kept 的 reason 必须是 `foreign_counterpart` / `covered_anchor`（v3 旧记录的
`no_counterpart` 仍可读），kept 与 `ambiguous` 在 spec 里必须仍有该形状效果、
且没被写成 `reason=component` 的 `allowedStatic`）。
spec 没有 `components` 时四项自动跳过，旧 spec 不受影响。

自检（`preflight`）覆盖：轨道断档、页码越界、单页多条主块、主块落在照片页、轨道高度
非递增/档位不足。**FAIL 时退出码为 1**：不修改 deck、不写正式计划，只写
`<out>.rejected.json` 排查稿。

`--no-rail` / `--no-hero` 关掉对应的线；`--min-block-area` / `--min-block-h` 调主块门槛；
`--rail-color #RRGGBB` 指定进度条颜色（默认取短横线的主色，取不到用 `B1874D`）。

计划里还会写一个 `static_shapes`：`!rail_track` 这种“由生成器补上、但不参与 morph 的形状”
必须声明，否则 `inspect_deck.py` 的 `entrance_coverage` 会把它算成漏动画。

## 5. 计划文件（morph.json）

```json
{
  "deck": "out/deck.pptx",
  "duration": 1.0,
  "slides": [2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12],
  "tracks": [
    {
      "name": "!!hero",
      "members": {
        "2": "r_card1", "3": "c_plant", "4": "d_root",
        "5": "c_roe", "6": "c_nm", "7": "c_em",
        "8": "d_p0", "9": "c_inv", "10": "c_ar", "11": "r_c1"
      }
    },
    {
      "name": "!!t_title",
      "members": {"1": "t_title", "2": "t_title", "3": "t_title", "4": "t_title"}
    },
    {
      "name": "!!p_page",
      "members": {"2": "p_page", "3": "p_page", "4": "p_page"}
    }
  ],
  "exclude": ["b_h0", "b_t0", "b_h1", "b_t1", "b_h2", "b_t2"],
  "remove_entrances": true,
  "add_entrances": [
    {"slide": 2, "shape": "!!hero", "effectId": 10, "durationMs": 500, "delayMs": 805}
  ],
  "spec": "out/build/anim_spec.json",
  "backup": "out/deck.pre-morph.pptx"
}
```

字段：

- `slides`：哪些页的**进入切换**用 Morph（通常 2..N；第 1 页没有进入切换）。
- `tracks[].members`：页码 → 该页现有形状名。脚本会把它们改名成 `tracks[].name`。
- `tracks[].convert_pictures`：默认 true；图片换 `p:sp` + blipFill。
- `tracks[].allow_photo`：默认 false；手写计划确实要让整幅照片跨页变形时置 true，
  否则 `morph_audit` 的 `hero_not_on_photo_pages` 会判 FAIL。生成器不会产出这个字段。
- `static_shapes`：生成器补的、不参与 morph 但也不入场的形状（`!rail_track`），
  会写进 spec 的 `allowedStatic`；手写计划一般不需要。
- `exclude`：跨页重名、位置差异大、不该参与匹配的形状名；脚本加 `!` 前缀。
  也支持 `{"b_h1": [6, 7], "b_t1": [6, 7]}` 按页排除；按页排除只改这些页，
  `anim_spec.json` 的同步也按页进行，不会波及其他页的同名形状。
- `remove_entrances`：删除 `slides` 页上所有轨道成员的入场（默认 true）。
- `add_entrances`：补回链起点/特例的入场；`direction` 可选。`morph_plan.py` 会为所有
  从第 2 页以后开始的轨道自动生成这一项。
- `spec`：可选，同步 `anim_spec.json`（删条目、改名、补条目、重算 totalMs）。
- `backup`：默认 `<deck>.pre-morph.pptx`。

路径规则：`deck` / `spec` / `backup` 写相对路径时，先按**当前工作目录**解析；
找不到再沿**计划文件所在目录向上逐级**找（最多 3 级），并打印实际用的基准。
文档的布局是计划在 `out/build/`、成品在 `out/`，所以真正的基准通常是项目根目录。
`spec` / `backup` 会跟随 `deck` 解析到的根，避免成品和 spec 分处两个目录。
绝对路径原样使用。

`--deck` 用来把 Morph 写到计划之外的文件（副本、变体）时，`plan.spec` **默认不同步**，
并打印跳过的路径——那份 spec 描述的是计划里的 deck，改了它就会和原文件对不上；
确实要同步就加 `--sync-spec`。`plan.backup` 在覆盖时同样被忽略。

单页/空 deck 的计划带 `"noop": true`、`slides: []`；`morph_apply.py` 必须在碰文件和
COM 之前按 no-op 成功返回。多页 deck 的空计划是错误，不要当 no-op 放过。

## 5.5 一键入口 `morph_first.py`（默认）

新流程的默认入口，按 C-lite 顺序调现有脚本：

```powershell
python "$SK\scripts\morph_first.py" `
    --deck "$OUT\input.pptx" `
    --out "$OUT\deck_morph_anim.pptx" `
    --work "$OUT\build\morph_first" `
    --profile restrained `
    --duration 0.6 `
    --rail-color D99A2B
```

| 参数 | 说明 |
|---|---|
| `--deck` / `--out` | 输入 / 成品，绝对路径；原文件不动 |
| `--inventory` | 可选 `shapes.json`；不传则自动跑 `retrofit/inventory.py` |
| `--profile` / `--duration` | 动效档位 / Morph 切换秒数（`morph_first.py` 默认 `0.6s`，单跑 `morph_plan.py` 默认 `0.75s`） |
| `--rail-color` | 进度条颜色，如 `D99A2B` |
| `--no-rail` | 不加 `!rail_track` / `!!rail` |
| `--no-bg` | 关闭背景修正（默认把铺满纯色底拉满并写 `<p:bg>`） |
| `--no-anim` | 只做 Morph；`inspect_deck` 进入 `--morph-only` |
| `--pure-anim` | 关闭 Morph，仅运行纯页面入场动画 + 简单切换（`--transition` / `--transition-ms`） |
| `--no-component-protect` | 关闭组件保护（调试用；默认开启，防止子元素在 Morph 期间重复入场） |
| `--anim-first` | 旧顺序兼容；与 `--no-anim` 互斥 |
| `--skip-verify` | 跳过自动验收，只用于排错，不能当交付 |
| `--work` | 中间 deck、`morph.json`、同步后的 spec、日志 |

固定顺序（不要交换 3 和 4）：

1. 复制 `--deck` 到 `--work`；默认做背景修正（`--no-bg` 关闭）。
2. 没有 `--inventory` 时（所有模式，含 `--no-anim`），自动 inventory 出 `shapes.json` / `named.pptx`。
3. `morph_plan.py` 定轨（默认加 rail）。
4. `motion_spec.py --morph-plan plan.json`：排除轨道成员，基于**原名**给剩余形状排动画，
   写顶层 `morphSlides`、`allowedStatic(reason=morph)`、链起点 `morph-entry`。
5. **合并 COM 写入**：在单次 `PowerPointSession` 中依次完成 `morph_apply`（改 `!!` 名、图片换壳、写 `p159`、同步 spec）与 `motion_apply`（写入全部剩余入场并修补 `RiseSmall`），将原 5 次 COM 冷启动压缩为 2 次（1 写 + 1 读）。
6. `inspect_deck.py` + `morph_audit.py`（`morph_audit` 优先复用 `inspect.json` 带 sha256 校验的 `comSnapshot`）；任一有 FAIL 或 `deliverable=false` 默认退出非 0（调试可加 `--allow-incomplete`），`--work` 保留用于排错。

`--no-anim`：第 4 步改用 `motion_spec --morph-plan --no-effects` 生成零效果 spec
（顶层显式 `animMode="morph-only"`），跳过第 6 步 `motion_apply`。此时验收用
`inspect_deck --morph-only`；它只跳过全篇/页级/族多样性，打开、页数、spec 页集合、
`entrance_coverage`、点击/target、COM 都不放松。
spec 顶层必须显式 `animMode="morph-only"`，静态比例才允许扣除 `role/reason="morph-only"`
的登记项，并同时给出 `raw_static_ratio` 与 `intentional_static_count`；普通模式不扣除，
非轨道正文也不会被当成家具。链起点 `morph-entry` 允许，普通入场不允许；覆盖遗漏或
把普通形状伪标成 morph/morph-only 仍判失败。`--skip-verify` 不是交付模式。`--anim-first`：走
`motion_spec → motion_apply → morph_plan → morph_apply`，由 `morph_apply` 事后同步 spec；
新稿不要用。

## 6. 执行

默认直接用 5.5 的 `morph_first.py`。手工拆开时，顺序必须是 C-lite：

```powershell
$SK = "$HOME\.gemini\config\plugins\adaptive-pptx-deck\skills\adaptive-pptx-deck"
$OUT = "<工作区绝对路径>\out"   # 无活跃工作区时用 $HOME\.gemini\antigravity\scratch\<project>\out

python "$SK\scripts\morph_plan.py" --deck "$OUT\named.pptx" --out "$OUT\build\morph.json"
python "$SK\scripts\motion_spec.py" --inventory "$OUT\build\shapes.json" `
    --morph-plan "$OUT\build\morph.json" --out "$OUT\build\anim_spec.json" --profile restrained
python "$SK\scripts\morph_apply.py" --plan "$OUT\build\morph.json"
python "$SK\scripts\motion_apply.py" --deck "$OUT\named.pptx" --spec "$OUT\build\anim_spec.json"
python "$SK\scripts\inspect_deck.py" --deck "$OUT\named.pptx" `
    --spec "$OUT\build\anim_spec.json" --json "$OUT\build\audit.json"
python "$SK\scripts\morph_audit.py" --plan "$OUT\build\morph.json" `
    --inspect "$OUT\build\audit.json" --json "$OUT\build\morph_audit.json"
python "$SK\scripts\render_qa.py" --deck "$OUT\named.pptx" --out "$OUT\qa" --baseline "$OUT\qa_before"
```

`motion_spec --morph-plan` 必须在 `morph_apply` 之前跑：它按轨道成员的原名排除形状、
生成链起点入场；`morph_apply` 之后形状都带 `!!` 前缀，普通 `motion_spec` 会找不到。
只做 Morph 时，`motion_spec` 加 `--no-effects` 生成零效果 spec，跳过
`motion_apply`，用 `inspect_deck --morph-only` 验收；spec 必须带
`animMode="morph-only"` 才有静态比例扣除，且只扣 `role/reason="morph-only"`。

`morph_apply.py` 的顺序是固定的：

1. 备份；
2. python-pptx 改名 + 图片换壳；
3. COM 删目标端入场、补 `add_entrances`、写 `EntryEffect=3954` 与 `Duration`；
4. 同步 spec；
5. 校验通过才替换交付文件。

`morph_audit.py` 检查 p159、`EntryEffect=3954`、Duration、成员存在/类型/是否在组合内、
目标端入场、链起点入场、排除前缀、断档、点击、悬空或畸形的 `spTgt`。任何 FAIL 退出码 1，不得交付；
`INCOMPLETE` 不改变退出码（0 仍可能表示缺证据），交付要同时看 `deliverable` 与
`requiredMissing`。

静态渲染必须与改前一致。`render_qa.py` 默认阈值是 0.1%；要严格逐像素就加
`--threshold 0`，否则小面积的换壳缺陷（例如丢阴影）可能被放过。

## 7. 验证“真的在动”

COM 的 `EntryEffect=3954` 只证明“设置正确”，不证明“视觉上在移动”。
全稿验收用真实放映抓帧：

```powershell
python "$SK\scripts\retrofit\probe_motion.py" --deck "$OUT\deck_morph_anim.pptx" --out "$OUT\probe" `
    --slides all --static "$OUT\qa" `
    --spec "$OUT\build\morph_first\anim_spec.json" --strict-motion
```

它逐页翻页抓帧，`morph_motion_ok` 用“相位相关 + 残差”判断窗口内是否存在真实位移：

- `morph_motion_expected`：COM 读相邻页同名形状几何，位移/缩放超过 1% 才预期有运动；
- `morph_window_frames` / `morph_motion_frames`：只统计入场开始前的 Morph 窗口；
- `morph_window_end_ms = min(start + transition_ms + 100ms, start + transition_ms + delayMs - 30ms)`：
  `delayMs` 是相对**切换结束**的动画时间，不是相对翻页开始；600ms Morph 配 60ms 延迟
  仍覆盖整段切换；
- `morph_phase_peak_median`：整页平移/淡化的相关峰高，多个元素各自移动时峰低；
- `morph_window_contaminated=true`：窗口内已有页内入场，证据不足，strict 下按失败处理。

`--strict-motion` 需要同时给 `--spec`；没有 spec 时新指标只报告，不参与退出码。
纯颜色/纯缩放的 Morph 会得到 `morph_motion_ok=null`（豁免），不误判。

生产稿的页内入场与切换结束几乎同拍（`transition_ms + delayMs` 不足 80ms）时，
`morph_window_contaminated=true`、`morph_motion_ok=null`。
这时不要调低阈值，也不要把它当失败去改动画；用同一份稿的 `--no-anim` 副本再跑一次
`probe_motion.py`（副本没有页内入场，窗口干净），专门验 Morph 位移。生产稿的抓帧负责
入场与终态，morph-only 副本负责 Morph 位移，两类证据不要互相冒充。

单页看细节时再用：

```powershell
python "$SK\scripts\morph_probe.py" --deck "$OUT\deck.pptx" --slide 4 --out "$OUT\probe"
```

它启动窗口放映后直接跳到目标页，按下“下一页”，用 `PrintWindow` 抓**客户区**并拼
contact sheet。`--slide` 必须小于总页数——要观察“进入末页”，传倒数第二页。
抓到的帧若全为空白，脚本会报错。它是单页排障工具，不承担全稿验收；
PrintWindow 可能读到未完成的 GPU 缓冲，看到整页纯白/雪花先怀疑抓帧。

**不要用 `Presentation.CreateVideo` 判断 Morph。** 实测它会把 Morph 渲染成淡入，
看起来像“平滑失效”，会误导排查；它只能看入场顺序，不能证明大块连续位移。

## 8. 排错表

| 现象 | 原因 | 修复 |
|---|---|---|
| 切换面板是“平滑”，放映只是淡入 | 写成了 `p14:morph` | 用 COM `EntryEffect=3954` 重写 |
| 文字在动，大块不动 | 大块一端是 `p:pic`，另一端是 `p:sp` | 图片换 `p:sp` + `blipFill` |
| 目标元素完全不动/只淡入 | 目标端还有入场动画 | 删除该页该形状的入场 |
| 链的第一页元素突然出现 | 上一页没有源 | 用 `add_entrances` 补同拍入场 |
| 无关文字乱飞 | 跨页重名 | 给这些名字加 `!` |
| 某一段完全没反应 | 轨道断档 | 补成员或接受断档 |
| 报“轨道成员在组合内”/组内元素不动 | Morph 不匹配组内子元素 | 先取消组合，或把整个组设为轨道成员 |
| 抓帧全是黑的 | `--slide` 指到了最后一页 | 用倒数第二页观察“进入末页” |
| 旧版/WPS 没有平滑 | 不支持 p159 | 用 PowerPoint 2019/365；fallback 是 fade |
| 平滑后 `inspect_deck` 报 `type_diversity_per_page` 某页只有 2 种 | spec 不是 `morph_apply` 同步过的那份，缺 `morphSlides` | 用同步后的 spec；平滑页的多样性由 `morph_audit` 负责 |
| 平滑后补入场被判 `class_family_whitelist` FAIL | 旧版 `morph_apply` 没给补入场写 `family` | 用当前版本重跑 `morph_apply`；补入场会带 `family` 并标 `override` |
| 页码叫 `p_page2`…时没有 `!!p_page` 轨道 | 旧版 `NAME_MAP` 只认精确 `p_page` | 更新 `morph_plan.py`：`p_page\d+` 归到 `p_page`，不要手工改名 |
| `t_title2` 被并进 `!!t_title` 或单独成轨 | 后缀正则误吞了第二行标题 | `t_title2` 不参与轨道；标题轨只认 `t_title`。它仍可能作为 `t_title` 组件的几何成员（R2：bbox 包含且 z 在后；`build_deck` 的 inventory 里它是 `i2`，R1 不生效）。命中组件时默认删普通入场、随 Morph 同拍（上一页没有 `t_title2` 也删）；只有 `ambiguous`、`foreign_counterpart`、`covered_anchor` 例外保留 |
| 卡片底条/数字/文字仍在动，只有主块平滑 | 旧版只按轨道成员名排除，没扩展到组件；或该卡是“上一页有卡片、本页仍有入场”的跨页卡片 | 用当前 `motion_spec`（组件保护默认开启）；先看 `components[].kind=="card"`（pitfalls §27），再看该成员是否在轨道记录的 `components[].kept`（上一页无同名对应，按规则保留入场）或该页锚点是否 `over_cap` |
| 卡片记录报 `component_anchor_valid` 不在本页 deck | 卡片本身是 `!!heroN` 轨道成员，deck 里已被改名 | 记录里 `track` 用轨道名（`!!heroN`）、`trackMember=true`；不要用旧卡片名 |
| 卡片记录报 `component_record_complete`“效果已删” | 卡片规则删了轨道 `kept` / `ambiguous` 里的形状 | 生成 spec 时把命中形状从轨道记录的 `kept` / `ambiguous` 中移除 |
| `component_no_entrance` / `component_chain_start_sync` FAIL | 应删入场的组件成员仍有入场，或链起点没同拍 | 用当前 `motion_spec --morph-plan` 重新生成 spec，不要手工改效果；`kept` / `ambiguous` 保留入场是正常的 |
| `component_anchor_valid` 报伪保护 | `reason=component` 的登记在 `components` 里找不到记录 | 说明 spec 被手改或来自 `--no-component-protect` 的对照，重新生成 |
| 组件成员被误删，副标题跟着不动 | 锚点与候选之间只有整页盖板，不是同一组件 | 同层条件已处理：隔着面积 ≥ 90% 页面的形状即不同层；确认 inventory 的 z 序（`slide.shapes` 顺序）与真实叠放一致 |
| 默认流程报“缺少形状” | `motion_spec` 在 `morph_apply` 之后才跑，形状已改成 `!!` | 按 C-lite：`morph_plan` → `motion_spec --morph-plan`（原名）→ `morph_apply` → `motion_apply` |
| `--no-anim` 下 `type_diversity_total` FAIL | 只做 Morph 没有足够效果种类 | 用 `inspect_deck --morph-only`；它只跳过多样性，coverage/static_ratio/COM 不放松 |
| 链起点入场出现两份 | 手写 `add_entrances` 与 `motion_spec --morph-plan` 的链起点重复 | 只保留 spec 里的一份，`morph_apply._sync_spec` 会映射；不要重复补 |
| 反过来“设置成功但没动” | 用了 CreateVideo 验收 | 改用 `probe_motion.py` 的 `morph_motion_ok`；单页细节用 `morph_probe.py` |

## 9. 代码事实（改脚本前必读）

- `PpEntryEffect` 的 Morph 值是 **3954**；写入用 `SlideShowTransition.EntryEffect`。
- p159 URI：`http://schemas.microsoft.com/office/powerpoint/2015/09/main`。
- 切换的 canonical 结构：`mc:AlternateContent > mc:Choice Requires="p159" > p:transition > p159:morph`，
  `mc:Fallback` 里放 `p:fade`。
- 图片换壳：复制 `p:pic/p:spPr/a:xfrm`；把 `p:blipFill` 的子元素放进 `a:blipFill`
  （`a:blip r:embed`、`a:stretch/a:fillRect` 原样保留）；照片自带的 `a:ln` 与
  `a:effectLst`（阴影/发光）也要搬；保留原图 `a:custGeom` / `a:prstGeom` 裁切遮罩，缺失时补 `a:prstGeom prst="rect"`（没有 `a:ln` 时补
  `a:ln/a:noFill`）；加空的 `p:txBody`；保持 `p:cNvPr` 的 id/name/descr 不变，原位替换。
  只搬几何和填充会丢效果，而且面积小，0.1% 的默认回归阈值未必能发现。
- `morph_plan.NAME_MAP` 先精确匹配，再用正则接受 inventory 后缀：`p_page\d+` → `p_page`、
  `k_chapter\d+`/`k_kicker\d+` → `k_chapter`、`rule\d+`/`k_rule\d+` → `rule`；
  `t_title2` 明确不匹配，避免同页两个目标。
- `motion_spec --morph-plan` 用 `(slide, 成员原名)` 集合在 `_collect_shapes` 里跳过轨道形状，
  再补 `morphSlides`、`allowedStatic(reason=morph)` 和链起点 `morph-entry`；它必须在
  `morph_apply` 改名之前跑。
- `Effect.Timing.TriggerType=2`（With Previous）不变；Morph 是切换，不产生点击。
- 删除效果只删效果，不删形状；否则会留下悬空 `p:spTgt`，PowerPoint 拒绝打开。
- 切换时长用 `SlideShowTransition.Duration`（秒），不是 `spd` 字符串。
- 写完后必须做一次 PowerPoint 另存往返，确认 `p159:morph` 还在——这是“真被识别”的强证据。
