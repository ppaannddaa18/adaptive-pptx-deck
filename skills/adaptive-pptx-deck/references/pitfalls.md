# 事故记忆与硬规则

这些都是实际付出代价换来的，不是理论风险。

## 1. 删形状前必须先删指向它的动画

PowerPoint 的 `p:timing` 里，效果通过 `<p:spTgt spid="…"/>` 引用形状。
形状被删而效果还在，就留下悬空引用，PowerPoint 会直接报「无法打开文件」，而不是忽略。

规则：
- 删除形状前，先用 COM 删除引用它的效果（`Effect.Delete()`），再删形状。
- 改版后用 `inspect_deck.py` 检查 `sptgt_resolvable`。
- 不要用「删掉整页 timing 再重建」的方式绕开，先备份。

## 2. 设置方向会把时长重置

`Effect.EffectParameters.Direction = …` 在部分效果上会把 `Timing.Duration` 重置为默认 500ms。
顺序必须是：**先设方向，再设时长和延迟**。

读回范围要分清，不要以为「写了就有人验」：

- `morph_apply.py` 写 `add_entrances` 时对 Direction 写后读回；写入抛错或读回不一致直接失败，
  不会让 spec 记录一个没生效的方向。
- `motion_apply.py` 只读回效果类型、时长、延迟；Direction 不读回，写入抛错只记一条 `[warn]`，
  spec 里的方向也不会被改写。所以 Wipe/Stretch 的方向是版面关键时，必须看运行输出的
  `[warn]` 并放映确认。
- RiseSmall 修补后的 `_verify_work` 只比对「形状 + effectId」集合，不覆盖方向/时长/延迟；
  这些值靠写入时那一次读回保证。

## 3. OOXML 的 presetID 与 COM 的 EffectType 不是一套编号

例如 Rise Up：XML 里是 `presetID="37"`，COM 读回来是 `EffectType=34`。
判断动效类型只能信 COM 的 `EffectType`，不要用 XML 的 `presetID` 做白名单。

## 4. 「整页一次性播放」的可观测定义

- 所有效果 `Timing.TriggerType == 2`（With Previous）；
- slide XML 中 `nodeType="clickEffect"`、`nodeType="clickPar"`、`evt="onClick"` 均为 0；
- 主序列根节点可以保留 `delay="indefinite"` + `evt="onBegin"` 的自动开始结构，那不是点击。
- 页面总时长 = `max(delay + duration)`，由 `page_cap_ms` 约束。

## 5. PowerPoint COM 要绝对路径

`Presentations.Open` 和 `SaveAs` 收到相对路径会报 `0x80070003`（找不到路径）。
脚本里一律 `os.path.abspath`。

## 6. 形状必须有稳定的角色名

动画按名字前缀分角色，审计按名字对目标集合。名字变了，动画和校验都会错位。
版式函数里所有可见形状都要 `name=`，并遵守 `角色_语义+序号` 的约定。
auto 编排还会从名字里解析组件（comp）和逻辑单元（unit）：`b_row{c}_{j}` 是列 c、行 j，
`c_fig_ph` / `c_fig_ph_t` 与 `c_fig` 是同一个媒体单元。新增版式时沿用这套命名，
否则只能退回角色级动效。

## 6.5 方向整数不是全局语义

实测同一整数在 Wipe 和 Stretch 上含义相反：

| 效果 | 1 | 2 | 3 | 4 |
|---|---|---|---|---|
| Wipe | 从下 | 从左 | 从上 | 从右 |
| Stretch | 从上 | 从右 | 从下 | 从左 |

所以 `from: "left"` 必须按效果查表转成整数，不能共用一个 `mapping[dir]`。
`motion_apply.DIRECTION_INTS` 是唯一来源。

## 6.6 RiseSmall 依赖 XML 定点修补

`RiseSmall` 先用 COM 写入 RiseUp(34)，PowerPoint 会生成 `presetID="37"` 的整页位移
（`#ppt_y+1`）。随后 `motion_apply` 在保存关闭后按 spid 找到该动画块，把起点改成
`#ppt_y+{travel}`，回弹按 travel/4 等比缩小。

- 依赖 PowerPoint 生成的固定写法；换版本或换效果基底后必须先重跑校准。
- 锚点写法不匹配时降级为 Fade，并同步改写 spec（需要传 `spec_path`）。
- 按 spid 找不到整个 RiseUp 动画块时直接中止，deck 不会被替换——宁可失败，也不交付
  spec 与文件不一致的结果。
- `inspect_deck.py` 的 `rise_small_travel` 会检查 XML 里不再有 `#ppt_y+1`。

## 7. 模板模式不要盲填任意占位符

任意模板的版式、占位符层级、autofit 行为差异极大，直接往未知占位符硬塞正文容易串行或失控。可靠做法按场景分流：
- **方案 B 混合编排（默认）**：用 `template_index.py` 建立 `shapePath`（递归组内路径）与文本/图片槽位索引，由 `template_bind.py` 对叙事/氛围页执行原页 OOXML 克隆与槽位原地回填（保留原版式视觉与异形图框遮罩，回填溢出自动触发 `OVERFLOW_FALLBACK` 回退引擎重绘）；
- **高密度数据/图表/表格页或纯配色复用**：提取模板的页面尺寸、主题色与字体（`template_probe.py`），在空白版式上用本技能引擎原型直接绘制原生图表/表格，并自动继承模板内容页底纹（`<p:bg>`），视觉统一且结构完全可控。

## 8. 反模式清单

- 用 `python-pptx` 手写 `<p:timing>`：容易破坏命名空间顺序，交给 COM。
- 给文字做逐字/逐词动画：中文演示里非常吵。
- 一页里同时用 5 种以上动效：读者会先注意动效而不是内容。
- 把大图放在正文之前出现：视线会被拉走。
- 连接线早于两端卡片出现：逻辑读起来是反的。

## 9. 渲染验收用同一条链

基线和新版必须都用同一条链（默认 PowerPoint → PDF → 150dpi PNG）。
`render_qa.py` 不再自动切换引擎：`--engine` 默认 `powerpoint`，导出失败直接报错、退出码 1；
要用 LibreOffice 必须显式 `--engine libreoffice`。两种引擎的字体/字距不同，混用会产生大面积
假差异——同一组基线与结果必须同引擎、同 `--dpi`。

`--threshold` 是「允许出现差异的像素比例」（默认 0.1%），不是逐像素容差；`--threshold 0`
才是任一像素不同即失败。两侧都缺 PNG、页数不一致、文件名错位都按失败处理，不会返回
「空结果 + 通过」。

## 10. `p14:morph` 会被静默丢弃

把切换写成 `<p14:morph>` 时，PowerPoint 能打开文件，切换面板也可能显示“平滑”，
但放映时只是淡入——保存往返后 morph 直接消失。
正确命名空间是 **p159**（`http://schemas.microsoft.com/office/powerpoint/2015/09/main`）。
最稳的写法是让 COM 写：

```python
tr = pres.Slides(i).SlideShowTransition
tr.EntryEffect = 3954   # ppEffectMorph
tr.Duration = 1.0
```

PowerPoint 会生成 `mc:AlternateContent > mc:Choice Requires="p159" > p:transition >
p159:morph`，并带 `mc:Fallback` 的 fade。写完必须做一次另存往返，确认 `p159:morph` 还在。

## 11. 图片与形状之间不会 Morph

实测：同名绿矩形 `<p:sp>` → 同名图片 `<p:pic>`，矩形原地淡出、图片在终点淡入，
中间还有空帧；把图片换成同尺寸 `<p:sp>` + `<a:blipFill>` 后，包围盒逐帧移动，完全平滑。

所以贯穿元素必须统一类型。图片换壳的要点：

- 复制 `p:pic/p:spPr/a:xfrm`；
- 把 `p:blipFill` 的子元素放进 `a:blipFill`，`a:blip r:embed` 不变；
- 照片自带的 `a:ln` 与 `a:effectLst`（阴影/发光）一并复制；没有 `a:ln` 时补
  `a:ln/a:noFill`；
- 保留原图 `a:custGeom` / `a:prstGeom` 裁切遮罩，缺失时补 `a:prstGeom prst="rect"`；
- 加空的 `p:txBody`；
- 保持 `p:cNvPr` 的 id/name/descr 不变，原位替换。
- 换壳后静态渲染应与改前一致。`render_qa.py` 默认允许 0.1% 的像素有差异，严格比对要加
  `--threshold 0`；小面积的丢阴影差异可能低于这个比例。
- 透明图片（透明底图表）带阴影时，换壳后阴影按矩形轮廓投影，与原图的像素轮廓不同；
  要逐像素一致就先去掉阴影，或不要在轨道里使用带阴影的透明图。

## 12. 目标端的入场动画会让平滑接不住

入场效果让形状在 t=0 处于隐藏状态；Morph 只会匹配“目标页一开始就可见”的对象。
所以目标页上贯穿元素的入场必须删掉。起点页可以保留——翻页时它已经可见。

如果链的第一页没有上一页源（例如封面没有主视觉块），删掉入场后它会以终态直接淡入，
看起来突兀。给它补一个与同组元素同拍的入场（`add_entrances`，沿用 spec 效果；位移类降级 Fade）。

## 13. 不要用 CreateVideo 判断平滑

`Presentation.CreateVideo` 实测会把 Morph 渲染成淡入。用它验收会得到“平滑失效”的假结论，
进而去改本来正确的文件。它只能看入场顺序，不能证明大块连续位移。

全稿验收用 `scripts/retrofit/probe_motion.py` 的 `morph_motion_ok`：它只取入场开始前的
Morph 窗口，用相位相关峰与残差区分“真实位移”和“整页淡化/溶解”。`morph_intermediate`
只是粗指标，不能单独证明平滑。单页排障再用 `scripts/morph_probe.py`（PrintWindow，
可能读到未完成的 GPU 缓冲，看到纯白/雪花先怀疑抓帧）。

## 14. `!!` 与 `!` 的边界

- `!!name`：强制匹配；同一元素在相邻页必须同名。
- `!name`：禁止匹配；跨页重名但位置差异大的正文/图注必须加，否则会乱飞。
- 非相邻页同名不冲突——Morph 只比较前后两页。
- 一组等大的卡片里只让一张当主块时，其余几张要加 `!`，否则匹配可能落到任意一张。

## 15. 平滑链必须逐页连续

轨道在第 2、3、4 页有成员、第 5 页没有，4→5 的平滑就接不到它。
要么每页补成员，要么接受一次淡出/淡入并把断档写进计划。
`morph_audit.py` 会把断档报成 FAIL。

## 16. 组内子元素不参与 Morph

组合（`p:grpSp`）在 Morph 里是一个整体，组内子元素不会单独匹配，也不该单独换壳。
`morph_apply.py` 遇到组内成员会直接报错；`morph_audit.py` 会把组内成员报成 FAIL。
先把组合取消，或把整个组当作一个轨道成员。

## 17. 抓帧工具只抓客户区，且不观察末页

`PrintWindow` 画的是整个窗口；按客户区尺寸建位图会把标题栏画进去、把右侧和下缘裁掉。
`morph_probe.py` 现在按窗口矩形抓、再裁到客户区。另外 `--slide` 必须小于总页数：
在最后一页按“下一页”会得到全黑帧，脚本会改为直接报错。

## 18. 校验器里的 `continue` 就是假通过

两个验收脚本都曾在 `p:spTgt` 的 `spid` 缺失或非整数时直接 `continue`：这种目标一定解析不到，
却既不记悬空也不报错。同类问题还有 spec 缺页——`next()` 找不到该页就跳过整页比对，
`effect_count` 又只看总数，于是整页可以完全不校验还报 `fail=0`。
规矩：校验器的异常分支只能往「失败」走，不能往「忽略」走；
`inspect_deck.py` 的 `spec_pages` 与 `sptgt_resolvable` 现在都会因此 FAIL。
静态回归也一样：页数相同但 `slide-NN.png` 错位时，按排序成对比较会拿 A 页比 B 页，
`render_qa.py` 现在先比文件名集合。

## 19. 只查自洽、不查覆盖，等于放行“只动了一半”

`inspect_deck.py` 原先比的是 spec 与 PowerPoint 实际效果是否一一对应——那是自洽性。
一份只动画了六成元素、其余元素在翻页瞬间直接出现的稿子，照样 `fail=0`。
真实事故：某份 11 页改版把 9pt 以下小字、所有分隔线、页码统一设成 `skip`，
442 个形状里 156 个（36%）没有入场，观众看到第 8 页「半边页面是静止的」，
而全量校验一条没红。

根因有两层：
1. profile 把 `p`（页码）和 `f`（脚注）写进 `skip` 是合理的，但 `skip` 是个没有刻度的开关，
   没有机制区分「跳过两个脚注」和「跳过整页三分之二」；
2. 校验器只看 spec ↔ deck，不看 deck ↔ 可见内容。

现在 spec 必须为每个跳过项写明 `allowedStatic`（`reason` 为 `skip` / `unknown` / `morph`），
`inspect_deck.py` 用真实形状集合做差：既没入场、也没声明的形状直接 FAIL；
单页静态占比超过 `static_ratio_max`（默认 35%）同样 FAIL；
`reason=unknown` 说明角色没有对应配置，也 FAIL。

配套的规矩：**不要用 `skip` 压噪声**。小字注脚、分隔线不参与入场，观众看到的是
「这段文字没动画」，而不是「这段文字不重要」。

## 20. 按角色给延迟 ≠ 按阅读顺序

`motion_spec.py` 原先的延迟是「角色固定基准 + 组内 y/x 序号 × 步长」。同一角色内部有序，
**角色之间没有**。对 `build_deck.py` 生成的稿子几乎看不出来（角色和位置大体对应），
但拿来改一份现成 deck 就会散：底部小结比中部正文早一秒出现，五个年份标签按 x 反而
从右往左出，卡片容器比它里面的文字还晚出现。

现在默认 `--choreo auto`：按组件单元和版式节拍排延迟。`--order page|role` 与
`stagger_ms` 只在 `--choreo off` 下生效，用于回滚旧行为。



## 21. `fade_only_classes` 不是选效果的开关

`motion_spec.py` 只在写 spec 时输出 `fade_only_classes`，选效果根本不读它；
真正锁住容器的是 `banned_effects`、`no_motion_classes` 和候选表（v2 是
`class_rules` + `families`）。只改 `fade_only_classes` 会出现「配置改了、产物没变」。
反过来，v2 把容器放开后，`fade_only_classes` 只剩 `canvas`，`inspect_deck.py`
的 v1 检查（硬编码只许 `(9,10)`）不再适用于 v2，必须走 `selectionModel` 分流。

## 22. Morph 的补入场不能一律降级 Fade

`morph_plan.py` 给链起点补入场时，v2 spec 的 `family=="rise"` 要换成
Wipe(22)+方向 1（从下），`rotate` 换成 Zoom(23)；只有 v1 条目（没有 `family`）
才降级 Fade。一刀切降级会让 Morph 页与相邻页的效果族不一致，看起来像「平滑接不上」。

## 23. 同分轮换不要把页码算进去

族的选择是「首选族优先 + 同分轮换」。如果轮换起点混入页码，页眉这种固定族会在
奇偶页之间翻转（本该 Wipe 的眉题变成 Dissolve）。v2 的起点只用「同版式第几次出现」
加重排轮次；页内多样性靠「同族不同组按组序换变体」实现，两者不要混。

## 24. `rotate` 是比例均衡触发的，不是默认效果

`GrowAndTurn(31)` 只出现在 energetic 的 `class_rules` 里，且因占比目标低（6%），
只有在其他族已经用得多时才会被选中。restrained 完全没有这个族；
需要固定旋转时用 `--overrides` 指定，不要指望自动编排每次都选它。

## 25. 平滑会改写 spec，v2 校验必须读同步后的那份

`morph_apply` 会删掉被接管形状的入场，并在 spec 里补 `allowedStatic(reason=morph)`、
重写链起点的补入场、顶层写 `morphSlides`。v2 的 `class_family_whitelist` 与
`page_family_variety` 都读 spec：如果拿平滑前的 spec 校验平滑后的 deck，会同时出现
「补入场族=None」和「该页只剩 2 种」两类假失败。

规矩：默认走 **C-lite（`morph_first.py`：`morph_plan → motion_spec --morph-plan → 合并写入 Morph + 动画 → 用同步后的 spec 跑 inspect`）**；若使用兼容模式 `--anim-first`，则必须 **动效 → 平滑 → 用同步后的 spec 跑 inspect**。补入场由平滑决定，不是选效果的
结果，所以 `morph_apply` 会给它 `family` 并标 `override`；`morphSlides` 里的页，
页内类型/族多样性交给 `morph_audit`，inspect 跳过。重跑 `motion_spec` 会按原名生成
新 spec，而形状已经改成 `!!` 前缀，`motion_apply` 会以「缺少形状」中止——这是顺序保护。

## 26. 只排除轨道成员，组件里其余形状仍在动

`motion_spec` 早期只按「本页轨道成员名」排除入场。一张卡片平滑过去了，同一张卡里的
底条、数字、文字、装饰还各自入场，卡片看起来像被拆开重放。

现在默认开启组件保护（`motion_spec.py` 的 `_component_groups` / `_protect_components`，
在 `_build_auto` 最后一步执行，`--no-component-protect` 可关）：

- 锚点 = 第 2 页以后的轨道成员（`static_shapes` 与 inventory 里没有的轨道名不作锚点）。
- 成员 = R1 同 unit ∪ R2 bbox 在锚点内且 z 序在后（四边容差 0.02in）；相交但互不包含
  记 `ambiguous`。
- **同层条件**：锚点与候选之间隔着面积 ≥ 页面 90% 的盖板时，二者不在同一层，
  R1/R2/R3 都不成立。之前把盖板之上的副标题误判成 ambiguous 就是这个原因。
- **面积上限 35%**：unit 容器或锚点 bbox 超过页面面积 35% 时不扩展，记 `over_cap`；
  否则大底板会把整页吞掉，变成「一页只有一次淡入」。
- continuous 成员默认删入场（上一页没有同名形状也删），删掉的写 `reason=component`。
  只留三种例外，保留第一版入场并登记：
  1. `ambiguous`（与锚点部分重叠、互不包含）只记 `components[].ambiguous`；
  2. 上一页有同名形状，但不属于该轨上一页组件（锚点 + R1∪R2 原始成员）→
     `kept`，reason `foreign_counterpart`；
  3. 锚点之上压着面积 ≥ 页面 90% 的盖板 → 不扩展，成员全留，reason `covered_anchor`
     （记录里带 `covered_anchor`）。
  链起点整组按该轨 `add_entrances` 同拍，不受三条例外影响。
- 理由：Morph 按名字插值，过渡期目标形状已可见。删得太少，上一页没有真对应的成员
  会淡入、或与同名无关形状错配（环形图弧段与卡片细条同名，过渡中出现绿色竖条、
  红色色块扫过）；删得太狠，部分重叠、同名异用、被盖板压住的形状会被误伤。
- **局限**：Morph 还会按形状类型等启发式配对，本规则只按名字与几何判断，不能保证
  过渡期没有错配。交付前必须导出视频逐过渡检查，不要只看 `inspect_deck` 全绿。
- **空档 400ms**：筛选后页首/相邻空档超过 400ms 时，把空档之后的效果整体前移
  (空档−400)ms，只改 `delayMs`，登记到顶层 `componentShifts`。除登记过的前移，
  无关效果的 effectId / 时长 / 方向 / 顺序逐字段不变。

边界：`build_deck` 产出的 inventory 用 `semantics.unit_of`，第二行标题 `t_title2` 的
unit 是 `i2`，与 `t_title` 不同，R1 对它不生效（只有几何包含且 z 在后才并入）；
retrofit 导出的 inventory 里它是 `title` unit，R1 才生效。`--anim-first` 旧顺序下
是否有组件保护以实测为准，不要按默认链路推断。

排查：`component_no_entrance` / `component_chain_start_sync` FAIL 说明 spec 不是当前
`motion_spec` 生成的（`kept` / `ambiguous` 有入场是正常的，不要按旧口径判 FAIL）；
`component_anchor_valid` 报伪保护说明 `reason=component` 的登记在 `components` 里
找不到记录，多半是手改或用了 `--no-component-protect` 的对照 spec。

## 27. 卡片被入场吞掉：轨道组件之外还有“跨页卡片”

轨道组件只覆盖轨道成员所在的那张卡。p4 只有一张卡、p5 有三张时，后两张卡片自己带
入场，Morph 期间卡片不可见，延迟后才弹出，卡内文字再各自晚到；p9/p14 的放大/收缩
卡片同理。根因是轨道组件按 unit / z 序判定，按数量一一对应的规则在“上一页 1 张、
本页 4 张”时直接跳过。

现行 `motion_spec` 在轨道组件之后追加 `_card_component_groups`（第 2 页起、
`role=r`、高度 ≥0.5in、非 `!!`、非轨道锚点、未超 35% 面积上限且未被整页盖板压住；只要上一页存在任意卡片即成立）：
把「卡片 + 同层且 z 序在卡片之上的 bbox 完全包含（容差 0.02in）内容」作为一条 `kind=card` 记录，默认删掉
全部入场，写 `allowedStatic(reason=component)`。凡已由 `_component_groups` 接管的轨道锚点及其成员/`kept`/`ambiguous`
一律排除在卡片规则之外，确保 v4 规则 2/3（`foreign_counterpart` / `covered_anchor`）与 `over_cap` 保护不被覆盖。

排查：
- 卡片仍弹出 → 看该卡是否在 `components[].kind=="card"` 里；没有则检查上一页是否
  真有 `role=r` 卡片、卡片高度是否 ≥0.5in、是否被 chain_start 排除。
- `component_anchor_valid` 报卡片“不在本页 deck” → 卡片是轨道成员，记录里的 `track`
  必须是 `!!heroN`，不能用旧名。
- `component_record_complete` 报“效果已删” → 卡片规则删了轨道 kept/ambiguous 里的
  形状，记录没清干净。

## 28. 给 Morph 目标形状加 hidden，过渡效果会消失

p19 底部深色条 → p20 全页深色背景，靠的是 Morph 把 `!!hero5` 从细条插值成整页。
为了消除过渡期透出，把 p20 的 39 个形状（含 `!!hero5`）全部加 `hidden="1"` 后，
`!!hero5` 被排除在 Morph 配对之外，扩散消失，只剩背景淡入。

正确做法：只隐藏盖板下不参与 Morph 的形状，保留配对目标端可见（本例只留 `!!hero5`），
它的入场仍然删除。`hidden` 是静态属性，改完必须重新导出该段过渡视频核对，不能只看
`inspect_deck`。

## 29. 成组提交是「同一进程内的尽力事务」，不是数据库事务

`deck` 与 spec/清单现在走同一个 `safeio.commit_files` 调用：先在各目标同目录写临时文件、
`fsync`、读回字节（JSON 还要能 `json.loads`），再做备份，最后逐个 `os.replace`；任一步失败
按备份恢复已替换的目标（原本不存在的删除），抛出 `CommitError`。单文件报告走
`atomic_write_json`（顶层只接受 `dict`/`list`）。

它能防的是「deck 已换、spec 还是旧的」这类半提交，但边界必须知道：

1. **只管本次调用列出的文件**。`--work` 里的中间 deck、日志、上一轮的旧 spec 不在同一组，
   不会被回滚；「成组」不等于「全流程一致」。
2. **不是跨进程锁**。两个进程同时写同一目标仍可能互相覆盖；同一路径被两个入口各写一次时，
   后写者覆盖先写者。运行前用 `require_distinct` 排掉「读写同一文件」的路径对，才是第一道防线。
3. **回滚依赖备份**。备份写不出来，提交会在替换前失败；回滚本身失败时，错误列出未恢复路径，
   不会声称成功——这时必须人工按错误里的路径恢复。
4. **备份只增不减**。`commit_files` 的同名备份内容不同会顺延 `.1`、`.2`…；`motion_apply`
   另外会在旧备份内容与当前 deck 不同时另存 `<base>.<时间戳>-<hash8>.pptx`（旧备份保留），
   而 `morph_apply` 的显式备份只要已存在就直接沿用。多次重跑后要定期清理，或在交付说明里
   写清备份位置。
5. **临时文件与目标必须同目录**（同卷），`os.replace` 才是原子的；跨卷、只读目录、权限受限
   目录都会失败。写之前各入口用 `require_distinct` 检查路径身份；无法确认两个路径是否同一
   文件时按冲突阻断，不猜。
6. **不 fsync 目录**，掉电/崩溃后的持久性不保证。Windows 上目标被 PowerPoint 占用时
   `os.replace` 可能抛 `OSError`；`safeio` 只在单次替换上重试（总 3 次，退避 0.3s、0.6s，
   仅 `winerror ∈ {5,32,33}`），`motion_apply` 不再整组重试（避免 3×3 与重复备份）。
   重试耗尽或非白名单错误 → 非零退出，并按 §30 回滚。
7. **`motion_apply --keep-work` 是显式的例外**：交付文件不替换，spec 也不同步落盘；即使发生
   RiseSmall 降级，也只在 `[warn]` 里提示。确认工作副本无误后重跑，才会有「deck + spec」
   一起提交。

## 30. 替换重试与回滚的边界

`os.replace` 的瞬时占用（Windows 常见）现在在 `safeio._replace_with_retry` 统一处理：

- 总尝试 3 次，退避 0.3s、0.6s；只认 `OSError.winerror ∈ {5,32,33}`。
  `PermissionError` 类名、`errno=EACCES`、错误文字都不是重试依据；`winerror` 缺失或
  不匹配时立即上抛。
- 重试沿用同一临时文件与目标，不重写临时文件、不重复备份；备份只建一次。
- 只有替换成功后才把目标标记为已提交；`_copy_verified` 的 `os.replace` 也走同一助手。
- 失败回滚按已提交目标逐个恢复/删除；每个目标单独捕获 `OSError`/`CommitError`，
  一个失败不中断其余目标；清理失败列出残留路径；错误信息区分「已回滚」与
  「回滚不完整」。
- **禁止**在回滚不完整后自动重启整组提交；`motion_apply` 已删除外层整组重试，
  不要在调用方再套一层。

## 31. 图片解码失败 ≠ 文件 I/O 失败

`photo_kit.prepare` 把源文件的 `stat/open/read` 放在解码捕获区之外：

- 源文件不存在 → 返回 `None`，由调用方画占位；
- 源文件 `stat/open/read` 的 EACCES/EIO 等 I/O 错误一律上抛（构建 rc=1），不能当成
  「素材缺失」；输出写满（ENOSPC）等提交错误同样上抛；
- 只有解码阶段的 `UnidentifiedImageError`、`DecompressionBombError`、以及无 `winerror`
  的 `OSError` 降级为占位；`MemoryError`、`PermissionError`、带 `winerror` 的 `OSError`
  与其他异常上抛；
- 解码降级通过 `warn` 回调写进 `build/deck_shapes.json` 的 `warnings[]`（`PHOTO_DECODE`
  等），调用方据此画 `a_bg_ph`/`c_fig_ph` 占位；占位稿 `deliverable=false`；
- JPEG 先在内存编码，再 `safeio.commit_files` 原子提交；失败不留半截缓存，重跑不会
  命中残缺文件。

## 32. 放映窗口未就绪是暂时状态

`morph_probe._find_show_window` 把「还没有匹配窗口 / 窗口暂不可见 / 已最小化」抛成
`ShowWindowNotReady(ProbeError)`；窗口状态读取失败、枚举失败等其他错误仍是
`ProbeError`。`retrofit/probe_motion._poll_show_window` 只捕获 `ShowWindowNotReady`
继续轮询，普通 `ProbeError` 立即失败；前台不匹配继续轮询，`SetForegroundWindow`
只在该调用边界吞掉已知前台锁错误（`winerror` 0/5），不捕获任意异常。时钟统一用
`time.monotonic()`，休眠不超过剩余时间；不要用 `time.time()` 或固定 `sleep` 重试。

## 33. PowerShell `$ErrorActionPreference = "Stop"` 不会拦截原生命令非 0 退出码

在 Windows PowerShell 5.1 中，设置 `$ErrorActionPreference = "Stop"` 只对 PowerShell cmdlet 的终止/非终止错误生效，**不会**因 `python.exe` 返回非 0 退出码而中止后续命令。串联执行 `build_deck.py` / `morph_first.py` / `inspect_deck.py` 时，若前一步失败被吞掉，后续命令会继续读取陈旧文件并给出假成功。

规矩：
- 每条关键 `python` 命令之后显式判断 `if ($LASTEXITCODE -ne 0) { throw "step failed" }`（或在 PowerShell 7+ 使用 `&&`）；
- 交付前必须核验落盘的 `inspect.json`（与 `morph_audit.json`）中的 `deliverable: true` 与 `failed: 0`，切勿仅凭脚本没有抛 PowerShell 异常就判定成功。

## 34. 背景大图与遮罩走原生 `<p:bg>`，避免前景 `a_bg` / `a_scrim` 翻页闪烁

把整页底图和渐变蒙版作为前景形状 `a_bg`（Fade）与 `a_scrim`（可能分配到 Dissolve）放在纯色 `<p:bg>` 上，会在 Morph 或翻页瞬间先露出底色再出现像素噪点溶解，肉眼表现为前几页明显闪烁。

现在 `build_deck.py` / `archetypes.py` 默认使用 `bg_mode="native"`：把 `bg_image` 与渐变遮罩预先用 Pillow 合成后写入原生 `<p:bg><a:blipFill>`；只有在简报显式写 `bg_mode: "shape"` 时才回退旧版前景形状模式。方案 B 混合编排的引擎兜底页也会自动继承模板内容页的原生 `<p:bg>` 底纹，并按底部区域亮度对脚注与页码自动反色。

## 35. 重跑 `morph_first.py` 与 `exclude` 组件同步边界

- `inspect_deck.py` 会读取输出目录同级的 `build/deck_shapes.json` 检查 `build_warnings`；若 `--work/build/deck_shapes.json` 残留了上一次失败/降级的旧清单，重跑可能误报旧告警。`morph_first.py` 现已在启动时自动清理 `--work/build/deck_shapes.json`。
- `morph_apply._sync_spec()` 现已同步改写 `anim_spec["components"]` 与 `componentShifts` 中的 `exclude` / 轨道改名，避免排除受组件保护的形状时出现 `component_anchor_valid` / `component_chain_start_sync` 假失败。

## 36. 原生图表/表格（`p:graphicFrame`）与受控 SVG 扁平化规则

1. **原生图表/表格禁止参与 `!!hero` Morph 与 `RiseSmall`**：
   - `native_chart_kit.py` 生成的原生数据图表（`shape_type=3`）与 `deckkit.add_table` 生成的原生表格（`shape_type=19`）均属于 `p:graphicFrame`，无法跨页与普通 `p:sp` 形状做 Morph 插值。
   - `morph_plan.py` 的 `hero_candidates()` 已显式排除 `shape_type in (3, 6, 19)` 与 `p:graphicFrame`/`p:grpSp`；
   - `semantics.py` 将 `c_fig` / `c_chart` / `c_table` 归入 `media` 类，在 `choreography.json` 中锁定 `fade` 族，不分配 `RiseSmall`（避免 `#ppt_y+1` XML 位移锚点在 `GraphicFrame` 上不生效）。
2. **受控 SVG 必须经 `svg_lint.py` 放行并扁平化 `<g>`**：
   - `svg_to_dml.py` 在编译 `<g transform="..." data-unit="...">` 时强制完成 2D 仿射矩阵折叠，把所有叶子图形直接输出为顶层 `p:sp`（绝不生成 `p:grpSp`，守住第 16 条规则），同时把逻辑成组 `unit` 写入 `deck_shapes.json` 供同拍入场。
   - 严禁在 `svg` 页用整页 `<image>` 伪装矢量页；`svg_lint.py` 对面积 ≥85% 且无 `<text>` 的大图直接判错并阻断交付。

## 37. Preserve-Edit 删形状必须先清 `<p:spTgt>`，且整页替换严禁触碰未改动页

对存量 `.pptx` 做局部修补（`patch_deck.py`）时：
- 若目标页原本带 `<p:timing>` 动画，直接从 `spTree` 移除形状节点而留下 `<p:spTgt spid="...">`（或留下空 `<p:tgtEl/>`）会导致 PowerPoint 报错修复；必须在删形状前向上裁剪掉对应的效果 `<p:par>` 节点并自底向上修剪空容器。
- 使用 `replace_slide` 整页替换时，只允许新增替代页后在 `<p:sldIdLst>` 原位拼接并 `drop_rel` 卸载被替换页；**绝不**重写或重序列化其他未指定页的 XML，从而保证 `render_qa.py --threshold 0` 比对未改动页像素差异严格为 `0.000%`。

## 38. `--static-only`（`EXEMPT`）与 `--no-com`（`INCOMPLETE`）的交付红线边界

- `--no-com` 用于 Windows 排错：依赖 COM 的检查登记为 `INCOMPLETE`，`deliverable=false`，绝不可用于交付；
- `--static-only` 仅用于非 Windows 或客户明确放弃动效的纯静态交付：将动效规则与 COM 检查显式登记为 `EXEMPT`（有理由不适用），而 `open_pptx`、`no_placeholder_shapes`、`build_warnings`、`no_click_triggers`、`sptgt_resolvable` 依然执行红线阻断，有任一 FAIL 同样 `deliverable=false` 且返回退出码 1。
