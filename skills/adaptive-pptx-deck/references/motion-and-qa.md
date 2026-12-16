# 动效编排、Morph 拆步排错、四态验收与旧稿清单细则

本文档承接 `SKILL.md` 第 4 步、第 5 步及旧稿改造章节的完整参数表、拆步命令、四态退出码与手工清单规范。

---

## 1. `morph_first.py` 完整开关表与模式说明

| 参数 | 作用 |
|---|---|
| `--deck` / `--out` | 输入稿 / 成品，必须绝对路径；原稿不动 |
| `--inventory` | 可选，已有 `shapes.json` 时传入，避免自动 inventory 重命名 |
| `--profile` / `--duration` | 动效档位（`restrained` / `energetic`） / Morph 切换秒数（默认 `0.6`） |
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

### 关键行为说明
- 未传 `--inventory` 时（所有模式，含 `--no-anim`），入口自动跑 `retrofit/inventory.py` 给旧稿补角色名；已经是技能建页产物、形状已有角色名时显式传 `--inventory`，不要让 inventory 再改名。
- `--no-anim` 只跳过动画与多样性检查：`inspect_deck --morph-only` 仍查打开、页数、spec 页集合、`entrance_coverage`、点击、target 和 COM。静态比例只有在 spec 顶层显式 `animMode="morph-only"` 时才允许扣除 `role/reason="morph-only"` 的登记项，并同时输出 `raw_static_ratio` 与 `intentional_static_count`；普通模式不扣除，正文也不会被叫作家具。计划里的链起点入场可以保留，普通入场不允许。它不是放宽验收，也不是「只做 Morph 就免检」。
- `--anim-first` 只用于兼容旧流水线；新稿不要用。旧顺序下 `motion_apply` 会先写动画，`morph_apply` 再同步 spec，与默认的 C-lite 不是同一条链路。

---

## 2. 组件编排规则（`--choreo auto`）

- `restrained`：严肃汇报；`energetic`：发布/路演。全部效果 `With Previous`，整页一次性播放，永不产生点击。
- 默认 `--choreo auto`：先按形状名解析组件（卡片、标题、数字、连接线、占位图…），把同一逻辑单元（一张 KPI 卡、一行对比、一个步骤）归组，再按页面版式的节拍表逐拍入场。规则在 `assets/motion/choreography.json`，profile 只负责风格与预算。
- 效果按「面积分档 + 组件类」自动分配：背景与大图只淡入，页眉擦入，标题全篇统一「轻微上浮」签名（`RiseSmall`，约 3.5% 页高）；中小面积卡片可上浮或擦入，通栏结论条擦入或上浮，条形正文擦入，数字与标记 Zoom、连接线按流向 Wipe。位移/旋转每页有预算（restrained 4 / energetic 5，标题不计），Fly/Float 恒禁用。
- 同页按兄弟组（class+comp）共用一族，并按组序错开族内变体（Fade/Dissolve、Wipe），保证效果数 ≥8 的页至少 3 种 effectId；全篇按族占比均衡，配置上限 `familyShareMax` 为 55%，`family_share` 验收含 2 个百分点的容差（有效上限 57%，detail 写 `limit=`），同版式多页的族签名不重复。`rotate`（GrowAndTurn）只在 energetic 的比例均衡触发。
- 同一单元只留一个位移手势：单元内有多个位移成员（`rise/float/rotate/fly/zoom`）时只保留领头，其余降级 `fade`；单元底板只淡入时成员禁止 `Rise/Zoom`。`title` 单元例外（双行标题同拍）。跟随成员压到 15ms 间距，避免「卡片飞入、文字另起一拍」。
- 延迟不再是一条平铺的 (y, x) 递增：同一单元的成员一起出现（组内约 30ms 偏移），单元之间按节拍拉开。页面总长仍受 `page_cap_ms` 约束，超限时先按比例压缩延迟。
- 回滚基线：回到旧的按角色映射加 `--choreo off`（与旧版逐字节一致）；复现 v1 组件编排（容器只淡入）用 `--choreography assets/motion/choreography_v1.json`。
- `inventory` 缺 `archetype` 时加 `--brief brief.json` 补页面版式；个别形状特殊处理用 `--overrides`（auto 模式下 overrides 最后应用，`delayMs` 不会被节拍重排覆盖）。
- 每一页除 `skip` 角色（页码、脚注这类）外，所有形状都会入画；背景图走 canvas 的慢淡入；`motion_spec.py` 会把跳过的形状写进 spec 的 `allowedStatic`，并提示跳过比例。
- **写入门槛**：`motion_apply.py` 会读回校验效果类型、时长、延迟；Direction 不参与读回，写入失败只记 `[warn]`（`morph_apply.py` 补入场的 Direction 才写后读回、不一致即失败）。读回不一致会中止，工作副本被丢弃、交付文件不替换。`inspect_deck.py` 还会查覆盖率：可见既没入场、也没写进 `allowedStatic` 的形状一律 FAIL。

---

## 3. 拆开跑（排错 / 手写 Morph 计划）

默认不要手工拼顺序；排错或版式特殊时，按下面的 C-lite 顺序逐步跑。**`motion_spec --morph-plan` 必须在 `morph_apply` 之前、基于原名生成**，否则 `!!` 前缀会让普通 `motion_spec` 找不到形状。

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

- 只做 Morph（`--no-anim`）时，第 2 步的 `motion_spec` 加 `--no-effects` 生成零效果 spec（顶层 `animMode="morph-only"`），跳过第 4 步 `motion_apply`；第 5 步的 `inspect_deck` 换成 `--morph-only`。
- 旧顺序 `motion_spec → motion_apply → morph_plan → morph_apply` 只在显式 `--anim-first` 时使用。

### `morph_plan.py` 三条轨道与开关
- **报头**：按约定名认 `t_title` / `k_kicker`（或 `k_chapter`）/ `p_page` / `k_rule`，后缀名同样认（`p_page2`…、`k_chapter2`…、`rule2`…）；`t_title2` 是第二行标题，**不并进 `t_title` 轨道**（`build_deck` inventory 里它是 `i2`，仅在 bbox 包含且 z 在后才并入）。名字认不到按几何兜底，每类按连续页拆段，不足 2 页不建轨；封面没有页码不会连累整条轨。
- **进度轨**：页面最左边缘 1pt 浅轨 + 2.5pt 主色进度条，高度按页号线性增长。颜色自动取短横线色，取不到用金色兜底。
- **主视觉块**：每页最大的非文字块，统一命名 `!!hero`；整幅照片页（按图片内容判定）强制断档，长段拆成 `!!hero` / `!!hero2`。
- **开关**：`--no-rail` / `--no-hero` 关掉对应的线，`--min-block-area` / `--min-block-h` 调主块门槛，`--rail-color` 指定进度条颜色。自检 FAIL 时**退出码为 1**：不修改 deck、不写正式计划，只写 `<out>.rejected.json` 排查稿。
- **手写计划**：复制 `"$SK\assets\morph.sample.json"` 到 `"$OUT\build\morph.json"`，改 `deck / slides / tracks / exclude / spec` 后执行第 2、3 步。计划里的相对路径先按当前目录解析，找不到再沿计划文件上级目录逐级找。用 `--deck` 覆盖计划里的文件时默认不同步 `plan.spec`（需同步加 `--sync-spec`，`plan.backup` 一并忽略）。

### 组件保护与顺序保护细则
- 轨道成员从第 1 页起就排除：p1 的报头/进度轨静态呈现，同页非轨道形状（如 `t_title2`、正文）仍入场（第 1 页不做组件扩展）。
- 从第 2 页起，轨道成员所在**组件**的成员默认删掉普通入场（上一页没有同名形状也删），仅三种例外保留第一版入场并在 `components[].kept` / `components[].ambiguous` 登记：
  1. `ambiguous`（与锚点部分重叠、互不包含）一律保留原入场；
  2. `foreign_counterpart`（上一页有同名形状，但属于其他组件，即同名异用）→ 保留；
  3. `covered_anchor`（锚点之上存在面积 ≥ 页面 90% 的盖板）→ 不扩展，成员全部保留。
  链起点（首次出现的整组）仍与轨道同拍，不受这三条例外影响。
- **卡片组件（`_card_component_groups`）**：第 2 页起，`role=r`、高度 ≥0.5in、非 `!!` 的卡片，只要上一页存在任意卡片，就把「卡片 + 卡内完全包含（容差 0.02in）的内容」作为一条 continuous 记录，默认删掉全部入场，让整卡随 Morph 滑入。面积超过页面 35% 的卡片跳过；chain_start 锚点/成员以及本身是 `!!heroN` 轨道成员的卡片不删卡片自身，只收编卡内内容。卡片规则命中时，轨道记录里对应的 `kept` / `ambiguous` 条目会被清掉。计划 `static_shapes`（如 `!rail_track`）全局排除，不排动画。
- **顺序保护**：`motion_spec --morph-plan` 写入顶层 `morphSlides`、每页 `allowedStatic(reason=morph)`、链起点 `morph-entry`（原名）、`components` 与 `componentShifts`；`morph_apply._sync_spec` 将其映射为 `!!` 名；`motion_apply` 写入剩余动画。平滑页的页内类型/族多样性由 `morph_audit` 负责，`inspect_deck` 跳过 `morphSlides`。用同步过的 spec 重跑 `motion_apply` 安全；但重跑普通 `motion_spec` 会因形状已改 `!!` 前缀而中止不改文件（这是顺序保护，不要绕开）。
- 更多原理与排错表见 `references/morph.md`。

---

## 4. 四态验收口径、退出码与真放映探针

### 四态报告与退出码（`inspect_deck.py` / `morph_audit.py` / `render_qa.py`）
- 每个检查项带 `status`：`PASS` / `FAIL` / `INCOMPLETE` / `EXEMPT`；`ok` 仅兼容旧消费方，等于 `status in {PASS, EXEMPT}`。
- 顶层字段：`failed`、`incomplete`、`exempt`、`requiredMissing`、`deliverable`、`skipped`；`deliverable = (failed == 0 且 requiredMissing 为空)`。
- 退出码：`0` = 没有 FAIL（可能仍有 `INCOMPLETE`/`EXEMPT`）；`1` = 有 FAIL，或运行/写入/读回失败；`2` = argparse 用法错误。
- **缺证据不得当 PASS**：显式传入但不存在的 `--spec` / `--inspect` 是 `FAIL`；自动查找不到的产物、`--no-com` 的 COM 检查是 `INCOMPLETE`（`deliverable=false`、`skipped` 含 `"com"`，仅排错用，不可交付）。退出码 0 不等于可交付，必须同时看 `deliverable`。
- `morph_plan.py` 自检不走四态：FAIL 直接返回 1。
- `guide.py next` 读 audit：明确 `failed > 0` → 1；只有 `INCOMPLETE`/`skipped` 无 FAIL → 0，但只打印「校验还没完成」，不宣告流程跑完或可交付；audit 读取/解析失败 → 1。`guide.py doctor` 的 PowerPoint `Quit` 失败记诊断并返回 1，不结束其他 PowerPoint 进程。
- `render_qa.py` 的 `--dpi <= 0`、`--threshold` 不在 `[0,1]` 由 argparse 报错（退出码 2）；渲染或写报告失败 → 1。
- 交付前 `no_placeholder_shapes`（无 `a_bg_ph` / `a_bg_ph_t` / `c_fig*_ph` / `c_svg_ph` / `c_tbl_ph`）与 `build_warnings`（`warnings=[]` 且 `degraded=false`；旧清单缺 `warnings` 记 `INCOMPLETE`）必须通过；`--no-com` 也不放行占位或降级稿。

### 真实放映抓帧验收（`probe_motion.py`）
```powershell
python "$SK\scripts\retrofit\probe_motion.py" --deck "$OUT\deck_morph_anim.pptx" --out "$OUT\probe" `
    --slides all --static "$OUT\qa" `
    --spec "$OUT\build\morph_first\anim_spec.json" --strict-motion
```

- `--morph-ms` 只作回退：目标页确为 Morph 切换时以 deck 实际 `Duration` 为准，显式值不符会打印 `[warn]` 并采用实际值。
- 需要交互式、未锁屏的 Windows 桌面，且 PowerPoint 放映窗口处于前台；无头/锁屏会话会失败。
- `metrics.json` 指标：`entrance_ms ≤ 2800`、`morph_intermediate ≥ 2`、`final_vs_static_mean < 6`、`white_frames ≤ 2`。`morph_intermediate` 只是粗指标；Morph 位移看 `morph_motion_ok`（True/False/null）与 `morph_phase_peak_median`、`morph_motion_frames`。
- `--strict-motion` 需同时给 `--spec` 收窄 Morph 窗口；窗口内已有入场、采不到帧或无运动时 `morph_motion_ok` 为 null/False，按缺证据失败。生产稿入场早时，用同稿的 `--no-anim` 副本单独验 Morph 位移，不要调低阈值把 null 变 True。
- `morph_probe.py` 仅做单页排障（PrintWindow 可能读到未完成缓冲），全稿验收用 `probe_motion.py`。

---

## 5. 旧稿手工建立形状清单（`shapes.json`）

首选 `morph_first.py`（未传 `--inventory` 时自动调用 `retrofit/inventory.py`）或显式运行 `retrofit/inventory.py`：

```powershell
python "$SK\scripts\retrofit\inventory.py" --deck "$OUT\old.pptx" `
    --out "$OUT\build\shapes.json" --brief-out "$OUT\build\brief_arch.json" `
    --deck-out "$OUT\build\named.pptx" --archetypes "$OUT\pages.json"
```

- 版式推断为启发式，复杂稿用 `--archetypes`（`{"3": "section"}`）覆盖。`inventory.py` 写出的 `shapes.json` 声明 `formatVersion: 2`、`geometryUnit: "in"`、`producer: "retrofit/inventory"`，页面尺寸 `widthPt`/`heightPt` 恒为点，`area` 为无量纲比例；不要手工混用两套单位。
- 细节与已验证范围见 `scripts/retrofit/README.md`。

### 一次性小改手工构造示例

1. **建清单**：`slides[].shapes[]` 逐项写 `{name, role, x, y, w, h}`，顶层声明 `formatVersion: 2`、`geometryUnit` 与页面尺寸 `widthPt`/`heightPt`（恒为点）。不声明单位会被 `UnitsError` 拒绝。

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

- `area` 可不写（`motion_spec.py` 自动重算）；要写必须是无量纲比例（0–2.0），不能写 in²/pt²。
2. **角色只用约定键**：`a/k/t/s/r/n/b/c/q/l/d`（见 `references/schemas.md`），拿不准给 `b`。
3. **`skip` 只留给真正不该入场的元素**（页码、脚注、竖向装饰线；背景图由 canvas 慢淡入）。不要用 `skip` 压噪声；超过 `static_ratio_max`（默认 35%）验收判 FAIL。
4. **形状名全篇唯一**：同名形状只会动画其中一个，重名的先改名。验收时重点看 `entrance_coverage` 与 `static_ratio`。
