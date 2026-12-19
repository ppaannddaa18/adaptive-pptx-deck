# 验收清单

交付前逐条过。前四组是硬门槛，最后两组是判断。

## A. 文件与结构

- [ ] `python scripts/inspect_deck.py --deck … --spec …` 退出码 0，且报告 `deliverable=true`
      （`failed == 0` 且 `requiredMissing` 为空）
- [ ] spec 页码恰为 1..N（无重复、无缺页、无越界；`spec_pages` 通过）
- [ ] 页数与简报一致，页数变化后重新生成 spec
- [ ] 每页目标形状集合与 spec 完全一致（不缺、不多、不重名）
- [ ] `entrance_coverage` 通过：除 `allowedStatic` 里写明理由的形状外，页面上没有「可见但没入场」的元素
- [ ] `static_ratio` 通过：单页静态形状不超过 `static_ratio_max`（默认 35%）
- [ ] `no_unknown_roles` 通过：没有角色在 profile 里找不到对应配置
- [ ] 所有 `p:spTgt` 都能解析到 `p:cNvPr`（无悬空，`spid` 缺失或非整数也算失败）
- [ ] python-pptx 与 PowerPoint COM 都能打开，无修复提示
- [ ] 形状清单顶层声明 `formatVersion: 2` 与 `geometryUnit`（`build_deck` 为 `pt`、retrofit 为 `in`），
      页面尺寸 `widthPt`/`heightPt` 成对给出；`area` 是无量纲比例（0–2.0），不是 in²/pt² 面积
- [ ] 没有用 `--no-com` 的结果当交付验收（COM 检查为 `INCOMPLETE`，`deliverable=false`，
      但退出码仍可能为 0）
- [ ] `no_placeholder_shapes` 通过：deck 中没有 `a_bg_ph` / `a_bg_ph_t` / `c_fig_ph` /
      `c_fig_ph_t` / `c_figN_ph` / `c_tbl_ph` / `c_svg_ph` 占位形状
- [ ] 有 `build/deck_shapes.json` 时 `build_warnings` 通过：`warnings` 为空且
      `degraded=false`；清单存在但不可读或顶层不是对象判 FAIL；旧清单缺 `warnings`
      字段判 `INCOMPLETE`，不能当 PASS
- [ ] 带占位或构建降级的 deck 不交付：`deliverable=false`，`--no-com` 也不能放行

## B. 动效

> 多样性两条（全篇 ≥5 种、每页 ≥3 种）只对普通动画稿要求。`--no-anim` 的
> `inspect_deck --morph-only` 明确豁免多样性；打开、页数、`entrance_coverage`、
> 点击/target、COM 不豁免。静态比例只在 spec 显式 `animMode="morph-only"` 时扣除
> `role/reason="morph-only"` 登记项，并同时看 `raw_static_ratio` 与
> `intentional_static_count`；普通模式不扣除，正文不当家具。

- [ ] 所有效果 `TriggerType == 2`
- [ ] XML 中无 `clickEffect` / `clickPar` / `onClick`
- [ ] 每页 `max(delay+duration) ≤ page_cap_ms`
- [ ] 单效果时长 ≤ `max_effect_ms`
- [ ] 全篇动效种类 ≥ 5；效果数 ≥ 8 的页至少 3 种
- [ ] 同一兄弟组（class+comp）在一页内共用一族；数字类全篇统一 Zoom
- [ ] 标题全篇同一种签名效果；背景与大图只淡入；卡片、结论条允许上浮或擦入
- [ ] 每页（≥5 效果）至少 2 族；全篇单族占比 ≤ 55%（`family_share` 含 2pp 容差，有效上限 57%）
- [ ] 位移/旋转（rise/rotate）每页不超过预算：restrained 4、energetic 5，标题不计
- [ ] 同版式多页的族签名不重复（`variant_diversity` 只告警，不判失败）
- [ ] 同一逻辑单元（一张卡、一行对比、一个步骤）的成员同时入场，延迟差 ≤ 160ms；
      单元领头做位移时，其余成员压到 80ms 以内（`follow_coherence`）

## C. 排版

- [ ] 所有文字在框内，无溢出、无遮挡（渲染后看，不靠猜）
- [ ] 标题与副标题、图片与说明之间留白一致
- [ ] 数字与单位在同一视觉基线上
- [ ] 时间轴/流程图的连接线不穿过文字
- [ ] 脚注与页码不压内容
- [ ] **12 栏网格与视觉焦点**：卡片边缘沿 12 栏网格齐平，每页有明确第一焦点（大色块 / hero 卡 / 超大数字 / 居中引语）
- [ ] **母版与特效保真**：PowerPoint 与 LibreOffice 渲染下，版式层装饰、渐变色块、卡片阴影/圆角、低透明水印均正常显示且不遮挡前景文字
- [ ] **左侧进度轨净空**：色块默认位于右侧；左边缘 `0–6pt` Morph 进度轨可见且不与正文或装饰条碰撞
- [ ] **章节导航与对比度**：多章节稿右上角 `f_nav` 不压标题；`theme_lint.py --all` 全绿通过

## D. 素材

- [ ] 图片有效分辨率 ≥ 150dpi（按实际显示尺寸算）
- [ ] 图片署名/授权已记录
- [ ] 图表数据与源数据一致，单位、量纲、正负号正确
- [ ] 图片没有第三方品牌/水印残留
- [ ] 坏图/截断图/无法识别格式 → 对应位置是占位 + `warnings[]` 有准确代码、页号与槽位；
      不是「悄悄少一张图」
- [ ] 源文件 EACCES/EIO、输出 ENOSPC、JPEG 缓存提交失败、未知异常 → 构建 rc=1，
      失败后重跑不命中残缺缓存
- [ ] 图表每组 `values` 与 `categories` 等长；长度不一致 → `CHART_DATA` 告警 + 占位，
      不接受截断/补零/广播后的图
- [ ] 图片 `scrim` 未声明/`null`/`{}` 时不压暗；显式 scrim 才压暗，`mode:none` 关闭；
      换主题后不复用旧缓存

## E. 主题一致性（判断）

- [ ] 主色只用于强调，不用于大面积正文
- [ ] 对比度足够：正文与背景、弱化文字与背景
- [ ] 字体回退正常：中文没有掉成默认宋体，数字没有掉成中文全角
- [ ] 换主题后版式不塌（至少用一个浅色主题重跑一次）

## F. 放映观感（判断）

- [ ] 从第 1 页连续放映一遍，每页动效是一次性播完，不需要点击
- [ ] 单页动效不超过 3 秒，且最后出现的元素是脚注/结论而不是标题
- [ ] 大图/大数字没有抢在论点之前
- [ ] 低配机器或投影仪上不卡顿

## G. 贯穿式平滑（Morph，默认 morph_first 流程必查）

- [ ] `morph_first.py` 退出码 0；`--work` 内计划、同步后的 spec 与日志齐全（失败也保留）。
      退出码 0 只表示没有 FAIL，还要看 `inspect.json` / `morph_audit.json` 的 `deliverable` 与
      `incomplete`（`INCOMPLETE` 不会让入口返回非 0）
- [ ] spec 顶层 `morphSlides` 与计划 `slides` 一致；轨道成员在目标页没有 effect，
      且在 `allowedStatic` 里带 `reason=morph`
- [ ] 链起点 `morph-entry` 每条轨道恰好一份，带 `family`/`override`，没有被普通效果重复补
- [ ] 报头后缀名被正确归并（`p_page2`…→`!!p_page`）；`t_title2` 不单独建轨、不并入 `!!t_title`
- [ ] `--no-anim` 的 spec 带 `animMode="morph-only"`；`inspect_deck --morph-only` 的 JSON
      标 `morphOnly` 且 `incomplete == 0`、`deliverable=true`，并给出
      `raw_static_ratio` / `intentional_static_count`
- [ ] morph-only 只扣 `role/reason="morph-only"` 的显式登记；普通模式、缺 `animMode`、
      伪标 morph/morph-only 都不放宽，覆盖遗漏仍 FAIL
- [ ] morph-only 允许计划链起点 `morph-entry`，但普通形状不得有入场
- [ ] `--anim-first` 只在显式兼容旧流水线时使用，且 inspect/morph_audit 仍全绿
- [ ] 每个 Morph 页 COM 读回 `EntryEffect=3954`，`Duration` 与计划一致
- [ ] XML 是 `p159:morph`，没有 `p14:morph`
- [ ] 轨道成员每页都存在、同名；图片已换成 `p:sp` + `a:blipFill`，且不在组合内
- [ ] 目标页的轨道成员没有入场动画（计划里补的除外）
- [ ] 轨道成员所在组件按 v4 规则处理：顶层 `components` 有记录；成员默认删普通入场并写
      `allowedStatic(reason=component)`；例外只留三处——`ambiguous`（只记录）、
      `kept/foreign_counterpart`（上一页同名形状不属该轨上一页组件）、
      `kept/covered_anchor`（锚点被 ≥ 页面 90% 的盖板压住，不扩展）
- [ ] `component_no_entrance` / `component_chain_start_sync` / `component_anchor_valid` /
      `component_record_complete` 四项通过；spec 没有 `components` 时这四项自动跳过，
      但出现 `reason=component` 却无记录的伪保护判 FAIL
- [ ] 组件判定口径：R1 同 unit、R2 bbox 包含且 z 在后（容差 0.02in）、R3 部分重叠 →
      `ambiguous`；锚点与候选之间隔着面积 ≥ 页面 90% 的盖板时不算同一组件；
      容器/锚点面积超过页面 35% 记 `over_cap`（不扩展，兄弟保留原动画）；
      锚点之上压着 ≥ 页面 90% 的盖板时记 `covered_anchor`（不扩展，成员全留）
- [ ] `kept` 只收两种：上一页同名形状不在该轨上一页组件（锚点 + R1∪R2 原始成员）里的成员、
      被盖板压住的锚点的成员；`members` 减 `kept` 就是删入场的集合
- [ ] 组件筛选后的空档 ≤ 400ms；前移只改 `delayMs` 并登记在顶层 `componentShifts`
- [ ] 卡片组件（`_card_component_groups`）：第 2 页起 `role=r`、高度 ≥0.5in 的卡片，
      只要上一页有卡片，卡片 + 卡内完全包含的内容不得有入场；`components[].kind=="card"`
      有记录；卡片本身是轨道成员时 `track=!!heroN`、`members` 不含卡片自身；卡片规则
      命中的形状不得留在轨道记录的 `kept` / `ambiguous` 里
- [ ] 关闭页/盖板页：被 Morph 当作配对目标的形状不要加 `hidden="1"`（p19 底条 → p20
      背景的 `!!hero5` 被隐藏会让扩散消失）；只隐藏盖板下不参与 Morph 的形状，并重新
      导出该段过渡视频核对
- [ ] **过渡视频逐条看过**：组件规则只按名字与几何判断，PowerPoint 的 Morph 还会按形状类型
      启发式配对，不能保证无错配；重点看卡片成员多、同名形状多、有整页盖板的过渡页
- [ ] 边界：`build_deck` 产出的 inventory 用 `semantics.unit_of`，`t_title2` 的 unit 是
      `i2`，与 `t_title` 不同 unit，R1 对它不生效（只有几何包含且 z 在后才并入）；
      retrofit 导出的 inventory 里第二行标题同为 `title` unit，R1 才生效
- [ ] `--no-component-protect` 只用于对照，产出的 spec 不带 `components` / `componentShifts`，
      不能当交付物；`--anim-first` 旧顺序下是否有组件保护以实测为准
- [ ] 轨道逐页连续，没有断档
- [ ] `hero_unique_per_page` 通过：同一页没有两条主块轨道（PowerPoint 不知道该跟谁插值）
- [ ] `hero_not_on_photo_pages` 通过：整幅照片页上没有 `!!hero`；确需让照片变形时轨道写 `allow_photo: true`
- [ ] `rail_monotonic` 通过：进度轨逐页非递减、档位数足够（不足 3 页的稿按实际页数放宽）
- [ ] `morph_plan.py` 自检 PASS；FAIL 时退出码为 1（不修改 deck、不写正式计划，只写
      `<out>.rejected.json`），不要继续 apply
- [ ] 链的第一页元素有入场（`morph_audit` 的 `chain_start_entrance` 通过）
- [ ] 跨页重名的危险形状已加 `!` 前缀
- [ ] 真实放映抓帧 `morph_motion_ok` 通过；`morph_window_contaminated` 的页已用
      morph-only 副本或 contact sheet 复核；没有用 CreateVideo 判断 Morph
- [ ] 静态渲染与改前一致；严格比对用 `render_qa.py --threshold 0`
- [ ] 基线目录与结果目录的 `slide-*.png` 文件名集合一致（缺页/错位会直接报错）

## H. 负例与回归（本轮新增）

- [ ] 替换重试：模拟第一个/第二个目标前两次 `WinError 5`、第三次成功；断言替换次数、
      备份数量、目标字节，且无 `.tmp` 残留；持续失败 → `CommitError`/非零退出
- [ ] 非白名单错误（无 `winerror`、`winerror=2`、`errno=EACCES` 但无 `winerror`）不被重试；
      备份失败 → 非零退出
- [ ] 回滚：恢复中抛 `CommitError` 不中断其余目标；清理失败列出残留路径；错误区分
      「已回滚」/「回滚不完整」，不自动重启整组
- [ ] 窗口未就绪：假时钟下「暂缺→出现→前台成功」、一直缺失超时、一直抢不到前台、
      句柄消失后重现；普通 `ProbeError` 立即失败
- [ ] `guide.py doctor` 的 `Quit` 失败 → rc=1 且不打印「环境完整」；
      `guide.py next` 仅 `INCOMPLETE` → rc=0 且不打印「流程已经跑完」，audit FAIL → rc=1
- [ ] Step 0 事实溯源（若使用 `ingest_source.py`）：`brief.json` 核心数字可对应 `source/data_facts.json` 台账，无垃圾小图/重复页眉 logo 污染
- [ ] Preserve-Edit 保真性（若使用 `patch_deck.py`）：`render_qa.py --threshold 0` 核对未指定页差异严格为 `0.000%`，删除形状无悬空 `p:spTgt`
- [ ] `--static-only` 仅用于明确无动效/跨平台静态交付：报告 `staticOnly=true`、`incomplete=0`、`deliverable=true` 且结构/占位/告警全绿；默认动效交付不得使用 `--static-only` 逃避 COM 验收
- [ ] `render_qa.py --dpi 0` / `--threshold 1.5` → rc=2（argparse）；渲染或比对失败 → rc=1
- [ ] `morph_audit` 读不出图片 blob → `photo_identity_*` FAIL；不得用 `id(sh)` 伪造身份
- [ ] `photo_hunt` 旧产物删除失败 → `complete=false`、rc=1；清理错误不覆盖原始下载错误
- [ ] `morph_plan.py` 从其他 cwd 运行不 traceback；运行异常 → `[fail]` + rc=1，
      argparse 用法错误 → 2
- [ ] 坏图与 I/O 失败分开：坏 JPEG → 占位 + 告警；源文件 EACCES/EIO、输出 ENOSPC、
      未知 `RuntimeError` → rc=1

## I. 内容与逻辑（建页前 `brief_lint.py` 必查）

- [ ] `python scripts/brief_lint.py --brief … --json build/brief_lint.json` 退出码 0（`failed == 0`），且审阅全部 `WARN`
- [ ] **Action Title 结论式标题**：所有正文页（非 `cover`/`section`/`agenda`/`closing`/`quote`）`title` 给出明确判断或结论，无《市场分析》《落地保障》《核心指标》《怎么选》类标签或空疑问
- [ ] **去 AI 腔与反排比**：无「赋能/抓手/闭环/底层逻辑/协同增效/全方位提升」等黑话（源文档原文术语除外），无「不是 X，而是 Y」与机械三段/四段排比
- [ ] **反均质化与主次取舍**：无清一色「短标题：30 字解释」齐平填充，重点条目有展开或 `emphasis: true`，无为凑满格子硬编的废话要点
- [ ] **数据溯源与反幻觉**：所有 KPI、大数字、图表与表格数据均有源文档 `data_facts.json` 台账对应或脚注来源（演示/测算数字已显式标 `"data_mode": "illustrative"` 并在脚注注明），无残留 `[待填]` / `00.0` 占位符

## 交付物

- [ ] 最终 `.pptx`
- [ ] `build/anim_spec.json`（可复现动效）
- [ ] `build/deck_shapes.json`（形状清单）
- [ ] `<成稿>.pre-anim.pptx` 或 `<成稿>.pre-morph.pptx`（按所选动效模式保留改动前备份）
- [ ] 默认 Morph 流程：`build/morph_first/morph.json`、同步后的 `anim_spec.json` 与 `morph_audit.json`
- [ ] 若用了照片：`credits.json`
