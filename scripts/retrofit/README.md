# retrofit —— 改造别人已排好的 PPT

这套工具不假设稿子的尺寸、页数、字号体系或版式，用于把「形状叫 TextBox 5」的旧稿
接到本技能的动效、平滑与验收链路上。全部是新增文件，不改动 `scripts/` 下原有脚本。

## 四件工具

| 脚本 | 作用 | 输入 | 输出 |
|---|---|---|---|
| `inventory.py` | 补角色名、生成 motion_spec 要的清单 | `--deck old.pptx` | `shapes.json`、`brief_arch.json`、命名后的 deck |
| `spec_fixups.py` | 动效规格后处理（四条一致性规则） | `anim_spec.json` + `shapes.json` | 修好的 spec |
| `probe_motion.py` | 真实放映抓帧验收 | 已写入动效的 deck | 每页帧序列 + `metrics.json` |
| `photo_hunt.py` | 按槽位检索配图候选 | `slots.json` | 候选图、原图/裁切联系表、`candidates.json` |

## 最短链路（手工拆解，不含 Morph）

默认成品请直接用下面的「Morph 优先入口」。这一段保留用于排错和动画-only 的旧链路：

```powershell
$SK = "$HOME\.gemini\config\plugins\adaptive-pptx-deck\skills\adaptive-pptx-deck"
$OUT = "<工作区绝对路径>\out"   # 无活跃工作区时用 $HOME\.gemini\antigravity\scratch\<project>\out

python "$SK\scripts\retrofit\inventory.py" --deck "$OUT\old.pptx" `
    --out "$OUT\build\shapes.json" --brief-out "$OUT\build\brief_arch.json" `
    --deck-out "$OUT\build\named.pptx"

python "$SK\scripts\motion_spec.py" --inventory "$OUT\build\shapes.json" `
    --out "$OUT\build\anim_spec.json" --brief "$OUT\build\brief_arch.json"

python "$SK\scripts\retrofit\spec_fixups.py" --spec "$OUT\build\anim_spec.json" `
    --inventory "$OUT\build\shapes.json" --out "$OUT\build\anim_spec.json"

python "$SK\scripts\motion_apply.py" --deck "$OUT\build\named.pptx" --spec "$OUT\build\anim_spec.json"
python "$SK\scripts\render_qa.py" --deck "$OUT\build\named.pptx" --out "$OUT\qa"
python "$SK\scripts\retrofit\probe_motion.py" --deck "$OUT\build\named.pptx" `
    --out "$OUT\probe" --slides all --static "$OUT\qa"
```

第 1 页从放映启动开始抓：窗口一出现就 burst；窗口出现得较晚时先 `GotoSlide(1)`
重放入场，`before.png` 是起始帧。Morph 时长从 deck 的
`SlideShowTransition.EntryEffect/Duration` 读取，不要手写 `--morph-ms`。

## Morph 优先入口（默认，推荐）

旧稿不用手工串 inventory；默认入口会自动 inventory，然后再走 C-lite：

```powershell
python "$SK\scripts\morph_first.py" --deck "$OUT\old.pptx" `
    --out "$OUT\deck_morph_anim.pptx" --work "$OUT\build\morph_first" `
    --profile restrained --duration 0.6 --rail-color D99A2B
```

- 不传 `--inventory`：所有模式（含 `--no-anim`）都自动跑 `retrofit/inventory.py`，
  用命名后的 deck 继续。
- 已给形状补过角色名 / 已有 `shapes.json`：显式传 `--inventory "$OUT\build\shapes.json"`，
  不要让它再 inventory 改名。
- 默认顺序：定轨 → `motion_spec --morph-plan`（排除轨道、基于原名）→
  `morph_apply`（改名 + 写切换 + 同步 spec）→ `motion_apply`（剩余动画）→
  `inspect_deck` + `morph_audit`。任一步失败退出非 0，`--work` 保留排错。
- `--no-anim`：只做 Morph；`motion_spec --no-effects` 生成零效果 spec，验收用
  `inspect_deck --morph-only`；覆盖率和 COM 不放松。
- `--anim-first`：旧顺序（动画先、Morph 后），仅兼容；与 `--no-anim` 互斥。
- 手工拆开时，`motion_spec.py` 必须加 `--morph-plan` 且在 `morph_apply.py` 之前跑；
  否则改名后的 `!!` 前缀会让普通 spec 找不到形状。详见 `references/morph.md` 第 5.5 节。

## inventory.py 的判定方式（全部按页面相对量）

- **画布**：读 `slide_width/height`，不假设 16:9。
- **字号**：run → 段落默认字号 → 版式/母版占位符与 `txStyles` → `defaultTextStyle`
  逐级回退，取可见文字的最大值；不会因为 run 缺 `sz` 就当成 0。
- **标题**：非纯数字、位于上半页的文字，字号 ≥ max(0.022×页高pt, 0.9×内容最大字号)；
  内容最大字号会剔除数字/KPI、页码页脚等家具。宽度按文字估算（CJK/全角约 1em，
  ASCII 约 0.55em），≥12% 页宽；去空白 ≤4 字的短标题可豁免宽度，但字号仍需达到
  内容最大字号的 0.9×。
- **标题块 / 第二行标题**：同字号（±2pt）、左边界差 ≤0.05 页宽、垂直间距
  ≤ min(1.8×fs/72, 0.15H) 的候选连成标题块；块首行为 `t_title`，紧随其下的下一行为
  `t_title2`，同属 `title` 单元。
- **眉标 / 副标题**：标题上方、字号 ≤0.72×标题 → 眉标；副标题组首行距标题底边
  ≤0.18H，同排或同列相邻行间距 ≤0.18H，且每个候选为单段落、文本框高 ≤1.5×fs/72、
  宽 ≤0.60W、字号 0.45–0.85×标题。
- **页码**：纯数字、`n/N`、`P.12` 或 `第12页`，且落在右边缘 10%、上下 6% 的角区。
- **页脚**：底部 10% 且字号 ≤0.60×正文 median 或 ≤9pt → 静态 `f_note`
  （正文 median 不计标题、页码和上下家具）。
- **卡片**：AUTO_SHAPE/FREEFORM 等容器、纯色填充、面积 ≥0.15% 页面积（细顶条也够），
  带文字的纯色卡片同样判 `r_card`；卡内文字、小容器、图标按几何包含关系编成同一单元。
- **图元**：GROUP、PICTURE、CHART、TABLE 与含图片的占位符统一按 `c_fig` 处理，
  不会被卡片分支抢走。
- **装饰**：默认参与入场（静态装饰会在翻页瞬间先露出来）。要保留静态用 `--static-decor`。
- **被盖住的形状**：只有被上方整幅、纯色且 100% 不透明的色块完全覆盖时才标 hidden；
  半透明遮罩下仍可见的内容照常分类。
- **图片命名**：已有 `a_/c_` 名称与本次角色一致且不重名时保留；否则重命名并打印
  `[warn]`，最终清单无重名。
- **输出单位**：`shapes.json` 顶层声明 `formatVersion: 2`、`geometryUnit: "in"`、
  `producer: "retrofit/inventory"`；形状 `x/y/w/h` 是英寸，页面尺寸 `widthPt`/`heightPt`
  是点，`area = 宽(in) × 高(in) ÷ 页面积(in²)` 是无量纲比例（超过 2.0 时不写，交给
  `motion_spec` 重算）。消费方会先经 `units.normalize_inventory` 统一换算，别手工混用单位。

## 版式（archetype）

默认自动推断：`cover / closing / timeline / section / kpis / split / compare / bullets`。
推断只是起点，**建议给覆盖表**：

```json
{"1": "cover", "2": "agenda", "3": "section", "15": "split"}
```

传 `--archetypes pages.json`。错一个版式只影响节拍，不影响正确性。

## spec_fixups.py 的四条规则

1. 同一单元只允许一个成员做位移动画（`rise/float/rotate/fly/zoom`），其余降级 `Fade`；
   `unit="title"` 留给规则 3 同拍，不做降级。
2. 单元底板不是位移动画时（淡入/揭示等），成员禁止 `Rise/Zoom`（否则空版式上先蹦出一个数字），
   统一降级 `Fade` 并错峰到「底板 delay + `--follow-ms`」（默认 15ms，负数按 0 并打印 `[warn]`）。
3. 双行标题必须同拍：按 `unit="title"` 分组（缺 unit 时兼容 `t_title*` 前缀），
   逐项同步 `delayMs / durationMs / effectId / family / effect / direction`。
4. 首拍归零：扣掉会被 morph 接管的报头（默认 `t_title,k_kicker,k_rule`）后，
   让本页第一个入场动作从 0 开始。用 `--morph-headers` 适配别的命名或关闭。

四条规则跑完后统一重算每页 `totalMs = max(delayMs + durationMs)`（无动效页写 0）；
缺 `shape` 的 effect 只打印 `[warn]` 并跳过规则计算，原样保留在输出里。

同一 `unit` 的 `delayMs` 极差若超过 spec 的 `unitSpreadMax`（默认 160ms），
脚本以该单元最早成员为基准，把超出的成员提前到 `low + unitSpreadMax`
（只提前、不推后，总时长不会变长），保证 `inspect_deck` 的 `unit_sync` 能过；
`--no-cohesion` 时与其他单元规则一起跳过。

规则 1/2 的降级可能把全篇效果种类压到 spec 声明的 `minDistinctEffects` 以下。
此时若规则前本来达标，脚本会做**多样性回升**：在 `classRules` 允许该族、id 属于
`familyIds`、且不属于多成员单元的非标题形状上，恢复被降级掉的效果种类
（`family/effect/effectId/direction/from/travel`），不改 `delayMs/durationMs`；
stdout 行尾的「多样性回升 N 处」记录实际改动。

## probe_motion.py 的指标

| 字段 | 含义 | 通过线 |
|---|---|---|
| `changed_frames` | 画面持续变化的帧数 | ≥3 |
| `entrance_ms` | 入场时长；Morph 页先扣 deck 实际 `Duration`，`--morph-ms` 只作校验/兜底 | ≤2800 |
| `morph_intermediate` | 切页过渡中「既非上页也非本页」的帧数（粗指标，含入场帧） | ≥2 |
| `morph_ok` | 目标页确为 Morph（`transition_entry=3954`）且中间帧足够 | True |
| `entrance_changed_frames` | 只统计 Morph 窗口结束后的变化帧 | 报告字段 |
| `morph_window_frames` / `morph_motion_frames` | Morph 窗口内帧数 / 被判为真实位移的相邻帧对数 | ≥2 / ≥1 |
| `morph_motion_expected` | COM 同名形状位移/缩放超过 1% 页尺寸 | True/False |
| `morph_motion_ok` | 预期有位移时是否看到真实运动；`null` = 豁免或证据不足 | True（expected=True 时） |
| `morph_phase_peak_median` | 窗口内相邻帧相位相关峰中位数；整页淡化/溶解更高 | 诊断 |
| `morph_window_contaminated` | 窗口内已有页内入场，清洁窗口不足 | 需 morph-only 复验 |
| `final_vs_static_mean` | 末帧与静态渲染等比缩放/letterbox 对齐后的平均差（0–255） | <6 |
| `final_vs_static_pct` | 内容区强差异（单像素通道差 >60）面积占比 | >5 判失败 |
| 内容区缺失 | 去边缘后最大连通差异块占画面面积 | ≥1% 判失败 |
| `white_frames` / `blank_frames` | 整帧近白/近黑且该页设计底色不是白/黑（≥99.5% 均匀） | ≤2 / 0 |
| `transition_entry` / `transition_ms` | 该页 `EntryEffect` 与 `Duration`（Morph=3954） | Morph 页需 3954 |

`--morph-ms` 以 deck 实际切换时长为准：显式值与实际相差 >50ms 打印 `[warn]` 并用实际值；
非 Morph 页忽略该参数，`entrance_ms` 直接用末次变化时刻。

任一页失败都会汇总进 `metrics.json` 的 `failures` / `failed`，进程以退出码 1 结束：包括
`--slides` 越界/倒序/为空、翻页后没停在目标页、传了 `--static` 但该页静态图缺失导致末帧
无法比对。不会出现「采 0 页也 `[ok]`」。README 表格里的通过线只是单页指标，不等于整份
deck 通过。

**抓帧安全**：放映窗口所在显示器全屏 + 前台窗口校验 + 只取窗口矩形；burst 每 2 帧
复查前台与窗口矩形。任一不满足直接报错，不会退化成整屏抓取。用户在用电脑时脚本会
拒绝运行，属预期行为。

**为什么不用 PrintWindow**：PowerPoint 放映是 GPU 合成，PrintWindow 常读到未完成缓冲，
表现为整页纯白、照片区雪花、旧页残影。看到这些先怀疑抓帧，不要改动画。
`morph_probe.py` 仍保留为单页排障工具（客户区 PrintWindow），不承担全稿验收。

**Morph 位移口径**：`--strict-motion` 需要同时给 `--spec anim_spec.json`。脚本用该页最早
页内入场（忽略 `role=morph-entry` 的链起点同拍入场）把 Morph 窗口收窄到入场开始前；
`delayMs` 按相对**切换结束**计时，窗口终点取 `min(start + Duration + 100ms,
start + Duration + delayMs - 30ms)`，不是 `delayMs - 30ms`。窗口内用相位相关峰 + 线性混合残差判断是否存在真实位移。窗口不足、
窗口内已有入场（`morph_window_contaminated=true`）或没看到运动时，`morph_motion_ok` 为
null/False，strict 下记失败。纯颜色/纯缩放的 Morph 由 COM 几何判为 `expected=false`，不误判。
`--morph-burst-s` 控制窗口内不 sleep 的秒数（默认 0.8）；`--motion-calibrate` 只用于
非 Morph 反例的阈值校准。

生产稿的页内入场开始得早时，`morph_window_contaminated=true`、`morph_motion_ok=null`。
这时用同一份稿的 `--no-anim` 副本（无页内入场）跑 `probe_motion.py` 专门验 Morph；
生产稿抓帧负责入场与终态，morph-only 副本负责位移，不要用生产稿的 null 去改动画，
也不要调低阈值把 null 变成 True。

## photo_hunt.py

槽位文件与稿子无关：

```json
{"slots": [{"id": "p03", "rect": [7.8, 0, 5.53, 7.5],
            "concept": "第 3 章封面右侧图版",
            "search_en": "electrical substation", "fallback_en": "power substation"}]}
```

`rect` 只用来算宽高比，生成「裁切后」联系表；实际落地由 `photo_kit.prepare` 完成。
许可白名单用 `--licenses` 改（默认 CC0 / PD / CC BY / CC BY-SA）。
选好的图写进 `picks/<slot>.json`（`file / credit / license / author / source / why / focus`）。
`picks` 只是人工记录，**不进入工具链**：`photo_kit.prepare` 与 `build_deck` 都不读取它；
图片文件需按 `references/schemas.md` 的 image 字段（`path / focus`）手动写进简报或 spec，
`credit / license / author / source` 需按 `picks` 人工带入成品或交付说明，不会自动写进 deck。

**完成度**：`candidates.json` 的 `complete` 只有在本槽位有候选、全部下载成功、两张联系表
都生成且无 `warnings[]` 时才为 `true`；零候选、下载失败、联系表读不出都记 `complete=false`。
任一槽位未完成，脚本汇总后以退出码 1 结束，不会「零候选也算成功」。

## 已验证范围

- 13.33×7.5in、20 页、手排版式：inventory → spec → fixups → motion_apply → inspect 全绿；
  旧口径 `static_ratio` 最高 20%；新口径下 `f_bg` / `p_page` / `f_note` 等家具不计入分子分母，
  重跑以 `inspect_deck` 的实际输出为准；
- 10×7.5in、4 页、脚本生成：同一链路 `inspect --no-com` fail=0；旧口径 `static_ratio` 最高 33%，
  新口径同样排除家具后重算，以实际输出为准；
- 3 页 16:9 封面（7 个形状）：旧口径 `f_bg` + `p_page` + `f_note` = 3/7=43%，超过 35% 上限而 FAIL；
  新口径把这 3 个家具排除在分子分母外，封面为 0/4=0%，不再误报；
- 真实放映抓帧在 16:9 稿上跑通（含空白/白帧/末帧对齐指标）。

## 已知边界

- `static_ratio` 上限来自 spec 的 `staticRatioMax`（默认 35%）：`f` / `p` 角色的背景、页码、页脚，
  `role a` 的整幅照片背景，以及 `reason=morph` 的平滑轨道，都不计入分子分母。封面整幅背景/照片
  属于封面例外，不会因家具堆积被判 FAIL；正文页把非家具形状设为静态时，仍受 35% 上限约束。
- 版式推断是启发式，复杂稿请给 `--archetypes`；
- `probe_motion.py` 需要 Windows + PowerPoint，且抓帧期间窗口必须在最前；
- `photo_hunt.py` 支持多源配图 Provider（`wikimedia` / `local` / `unsplash` / `pexels` / `ai_image` / `auto`）与 Step 0 `--manifest` 复用，并输出 `credits.json`；许可与署名仍需人工确认一次，`picks` 不参与自动建页工具链。
