#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""retrofit/probe_motion.py —— 真实放映抓帧，验收入场动效与平滑切换。

为什么不用 PrintWindow：PowerPoint 放映是 GPU 合成的，PrintWindow 常读到未完成的
缓冲，表现为整页纯白、照片区雪花、旧页残影——会把动画误判成缺陷。

安全约定（不抓桌面）：
  1. 放映必须在该窗口所在显示器上全屏；2. 放映窗口必须在前台；3. 只按窗口矩形取屏幕像素；
  4. 任一条不满足立即报错退出，绝不回退到整屏抓取。

每页流程：停在前一页 → 点“下一页” → 连续抓帧 → 等 1 秒抓末帧。
第 1 页从放映启动开始抓：窗口出现后立即 burst；窗口出现得较晚时先 GotoSlide(1)
重放入场再抓，保证 before.png 是起始帧。指标见 README；末帧会与 --static 目录里的
静态渲染按等比缩放 + letterbox/pillarbox 对齐后比较，确认动效停回设计版式。

失败口径（REPAIR_CONTRACT §4/§5）：
  - 放映窗口未就绪（尚未出现 / 暂不可见 / 已最小化）时短轮询等待；普通
    ProbeError、win32gui 依赖缺失、窗口枚举失败立即失败，不把确定性错误
    当成“还没准备好”；轮询与首帧重放判断统一用 time.monotonic()（R2）；
  - --slides 越界 / 倒序 / 解析后为空 → 直接失败（F72），不会“采 0 页也 [ok]”；
  - “下一页”后必须停在目标页，多跳或没翻页都算失败（F71）；
  - 传了 --static 但该页静态图缺失 → 末帧比对属缺证据，按失败记入 metrics 并把
    entrance_ok 置 False（F70），不会只留一条 [warn]；
  - 任一失败都会汇总进 metrics.json 的 failures/failed，并以退出码 1 结束。

用法：
  python scripts/retrofit/probe_motion.py --deck out/deck.pptx --out out/probe --slides all
"""
from __future__ import annotations

import argparse
import json
import os
import sys
import time

import numpy as np
from PIL import Image, ImageGrab

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
import morph_probe as mp  # noqa: E402
import safeio  # noqa: E402

MORPH_EFFECT = 3954          # 与 morph_audit.py / morph_apply.py 的 Morph 常量一致
WHITE_LEVEL = 245            # 近白：所有通道 > 245
BLACK_LEVEL = 10             # 近黑：所有通道 < 10
UNIFORM_FRAC = 99.5          # 整帧近白/近黑必须几乎完全均匀（百分比）
DESIGN_BG_FRAC = 85.0        # 设计底色判据：settled 帧里近白/近黑占比
CHANGE_PCT = 0.25            # 相邻帧变化超过该百分比才算“变化”
STATIC_MEAN_LIMIT = 6.0      # 末帧/静态平均差上限（0-255）
STATIC_PCT_LIMIT = 5.0       # 内容区强差异面积上限（%）
MISSING_REGION_LIMIT = 1.0   # 最大连通差异块占画面面积上限（%）
STRONG_DIFF = 60.0           # 强差异：单像素任一通道差 > 60
FIRST_REPLAY_AFTER_S = 0.1   # Run 后超过该时长才需要 GotoSlide(1) 重放第 1 页
SHOW_WINDOW_WAIT_S = 2.0     # 轮询放映窗口的总上限
# Morph 位移判别（R9）：只取入场开始前的窗口，避免把入场当成平滑。
MORPH_WINDOW_PAD_MS = 100     # Morph 窗口在 transition_ms 后多留 100ms
MORPH_TIGHT_S = 0.8           # 窗口内不 sleep，之后恢复 --interval
MORPH_MIN_WINDOW_FRAMES = 2   # 预期有位移时至少采到的窗口帧数
MORPH_RESIDUAL_MIN = 0.08     # 低于此残差视为纯淡化，不记运动帧
MORPH_SHIFT_RATIO = 0.01      # 同名形状位移/尺寸变化超过页宽/页高的 1% 才算预期位移
MORPH_ENTRANCE_GUARD_MS = 30  # 首个入场前留 30ms，避免把入场变化算进 Morph 窗口
MORPH_PHASE_PEAK_MAX = 0.75   # 相邻帧全局相关峰值低于此值：画面不是整页平移/淡化
MORPH_SHIFT_PX_MIN = 2.0      # 相关峰对应的全局位移达到该像素数（480 宽基准）也算运动
# SetForegroundWindow 已知的前台锁/权限限制错误（pywintypes.error.winerror）：
# 0 = 前台锁生效（No error message is available），5 = 拒绝访问。
FOREGROUND_LOCK_WINERRORS = (0, 5)


class ProbeError(RuntimeError):
    """抓帧探针的可预期失败；由 main 转成 [fail] + 退出码 1。"""

    def __init__(self, message, slide=None):
        super().__init__(message)
        self.slide = slide


def parse_slides(text, total):
    """解析 --slides，任何会静默丢页的写法都直接报错（F72）。

    基线用 `sorted({s for s in out if 1 <= s <= total})` 过滤：越界页、倒序范围
    和空结果都会被无声抹掉，最后「采了 0 页」仍打印 [ok]。这里改为：
    - 倒序范围（如 ``5-2``）、越界页号（如共 3 页却写 ``4,5``）→ ProbeError；
    - 空项、非整数、最终一个合法页都没有 → ProbeError。
    """
    if total < 1:
        raise ProbeError(f"deck 没有可放映的页（Slides.Count={total}）")
    if text in ("all", "*"):
        return list(range(1, total + 1))
    if text is None or not str(text).strip():
        raise ProbeError("--slides 为空，至少要选一页")

    out = []
    for part in str(text).split(","):
        part = part.strip()
        if not part:
            raise ProbeError(f"--slides {text!r} 含空项")
        if "-" in part:
            first, second = part.split("-", 1)
            try:
                start, stop = int(first), int(second)
            except ValueError:
                raise ProbeError(
                    f"--slides 范围 {part!r} 不是整数页号") from None
            if start > stop:
                raise ProbeError(
                    f"--slides 范围 {part!r} 是倒序，不会采到任何页")
            if start < 1 or stop > total:
                raise ProbeError(
                    f"--slides 范围 {part!r} 越界（deck 共 {total} 页）")
            out.extend(range(start, stop + 1))
        else:
            try:
                value = int(part)
            except ValueError:
                raise ProbeError(f"--slides 项 {part!r} 不是整数页号") from None
            if value < 1 or value > total:
                raise ProbeError(
                    f"--slides 页号 {value} 越界（deck 共 {total} 页）")
            out.append(value)

    if not out:
        raise ProbeError(f"--slides {text!r} 没选到任何页")
    return sorted(set(out))


def _as_rect(value):
    """把 pywin32 各种版本的 GetMonitorInfo 返回值归一成 (l, t, r, b)。"""
    if value is None:
        return None
    if isinstance(value, dict):
        for key in ("Monitor", "monitor", "RcMonitor", "rcMonitor", "rect"):
            if key in value:
                return _as_rect(value[key])
        return None
    if hasattr(value, "Monitor") and not isinstance(value, (tuple, list)):
        return _as_rect(getattr(value, "Monitor"))
    try:
        seq = list(value)
    except TypeError:
        return None
    if len(seq) == 4 and all(isinstance(v, (int, float)) for v in seq):
        return tuple(int(v) for v in seq)
    if seq:
        return _as_rect(seq[0])
    return None


def screen_rect(hwnd):
    """窗口矩形 + 窗口所在显示器的全屏校验。

    不能用 GetSystemMetrics 的主屏尺寸：放映可以跑在副屏/投影仪上。优先用
    MonitorFromWindow + GetMonitorInfo 的 rcMonitor 比较；Monitor API 不可用时
    只能跳过尺寸门槛并 [warn]，绝不按主屏尺寸误杀。
    """
    import win32api
    import win32gui

    if win32gui.GetForegroundWindow() != hwnd:
        raise RuntimeError("放映窗口不在前台，拒绝抓取（避免抓到桌面）")
    rect = tuple(int(v) for v in win32gui.GetWindowRect(hwnd))
    left, top, right, bottom = rect

    mon_from = getattr(win32api, "MonitorFromWindow", None)
    mon_info = getattr(win32api, "GetMonitorInfo", None)
    if mon_from is None or mon_info is None:
        print("[warn] win32api 缺少 MonitorFromWindow/GetMonitorInfo，"
              "无法校验窗口所在显示器，跳过全屏尺寸门槛")
        return rect
    try:
        try:
            import win32con
            default_nearest = win32con.MONITOR_DEFAULTTONEAREST
        except Exception:
            default_nearest = 2
        monitor = mon_from(hwnd, default_nearest)
        monitor_rect = _as_rect(mon_info(monitor))
    except Exception as exc:  # noqa: BLE001
        print(f"[warn] 读取窗口所在显示器失败（{type(exc).__name__}: {exc}），"
              "跳过全屏尺寸门槛")
        return rect
    if monitor_rect is None:
        print("[warn] 显示器信息无法解析，跳过全屏尺寸门槛")
        return rect

    ml, mt, mr, mb = monitor_rect
    mw, mh = mr - ml, mb - mt
    ww, wh = right - left, bottom - top
    if mw <= 0 or mh <= 0:
        print(f"[warn] 显示器矩形无效 {monitor_rect}，跳过全屏尺寸门槛")
        return rect
    if ww < mw * 0.95 or wh < mh * 0.95:
        raise RuntimeError(
            f"放映窗口 {ww}x{wh} 未铺满所在显示器 {mw}x{mh}（{ml},{mt}），拒绝抓取")
    if left < ml - 2 or top < mt - 2 or right > mr + 2 or bottom > mb + 2:
        raise RuntimeError(
            f"放映窗口 {rect} 超出所在显示器 {monitor_rect}，拒绝抓取")
    return rect


def grab(rect):
    return ImageGrab.grab(bbox=rect, all_screens=True).convert("RGB")


def gray(image):
    return np.asarray(image.convert("L").resize((480, 270), Image.BILINEAR), dtype=np.float32)


def white_ratio(image):
    a = np.asarray(image.convert("RGB").resize((160, 90), Image.BILINEAR))
    return float((a.min(axis=2) > 245).mean() * 100)


def _frame_fracs(image):
    a = np.asarray(image.convert("RGB").resize((160, 90), Image.BILINEAR))
    white = float((a.min(axis=2) > WHITE_LEVEL).mean() * 100)
    black = float((a.max(axis=2) < BLACK_LEVEL).mean() * 100)
    return white, black


def design_background(ref):
    """该页设计底色（白底/黑底）。ref 用稳定后的末帧，不用启动瞬间的帧。"""
    if ref is None:
        return False, False
    white, black = _frame_fracs(ref)
    return white >= DESIGN_BG_FRAC, black >= DESIGN_BG_FRAC


def frame_flags(image, ref=None):
    """(white, blank)：只有整帧几乎纯白/纯黑且该页设计底色不是白/黑时才计。

    纯白底稿的稀疏页、纯黑底稿的分隔页本来每一帧都近白/近黑；和设计底色比较后
    不再被误计成“白屏/黑屏”。ref 传该页稳定后的帧（final）或静态渲染。
    """
    white, black = _frame_fracs(image)
    bg_white, bg_black = design_background(ref)
    is_white = white >= UNIFORM_FRAC and not bg_white
    is_blank = black >= UNIFORM_FRAC and not bg_black
    return is_white, is_blank


def alignment_offsets(width, height, static_size, margin=40):
    """等比缩放 + letterbox/pillarbox 的候选 (x, y) 偏移。

    先按 min(width/sw, height/sh) 缩放，再在居中位置附近 ±margin 搜索。
    窗口与静态图比例不同时，候选不再只剩 (0, 0)。
    """
    sw, sh = static_size
    scale = min(width / float(sw), height / float(sh))
    rw = max(1, int(round(sw * scale)))
    rh = max(1, int(round(sh * scale)))
    max_x, max_y = max(0, width - rw), max(0, height - rh)
    base_x, base_y = max_x // 2, max_y // 2
    xs = sorted({min(max(base_x + d, 0), max_x) for d in range(-margin, margin + 1, 2)})
    ys = sorted({min(max(base_y + d, 0), max_y) for d in range(-margin, margin + 1, 2)})
    return xs, ys


def _largest_component_pct(mask):
    """布尔差异掩码里最大 4 连通块占掩码面积的百分比（下采样后算）。"""
    if mask.size == 0:
        return 0.0
    h, w = mask.shape
    cols = min(480, w)
    rows = max(1, int(round(cols * h / float(w))))
    small = np.asarray(
        Image.fromarray((mask.astype(np.uint8) * 255)).resize((cols, rows), Image.BOX)
    ) > 127
    visited = np.zeros_like(small, dtype=bool)
    best = 0
    for y in range(rows):
        for x in range(cols):
            if not small[y, x] or visited[y, x]:
                continue
            stack = [(y, x)]
            visited[y, x] = True
            size = 0
            while stack:
                cy, cx = stack.pop()
                size += 1
                for ny, nx in ((cy - 1, cx), (cy + 1, cx), (cy, cx - 1), (cy, cx + 1)):
                    if (0 <= ny < rows and 0 <= nx < cols
                            and small[ny, nx] and not visited[ny, nx]):
                        visited[ny, nx] = True
                        stack.append((ny, nx))
            best = max(best, size)
    return best / float(rows * cols) * 100


def _compare_details(frame, static_path):
    """末帧与静态图对齐比较。返回 (details, reason)。

    details = {"mean", "pct", "missing_pct"}；静态图不存在/宽高比极端时 details=None。
    """
    if not os.path.exists(static_path):
        return None, "missing"
    with Image.open(static_path) as raw_static:
        static = raw_static.convert("RGB")
    sw, sh = static.size
    if sh <= 0 or not (0.25 <= sw / float(sh) <= 4.0):
        return None, "bad_ratio"
    width, height = frame.size
    xs, ys = alignment_offsets(width, height, (sw, sh))
    scale = min(width / float(sw), height / float(sh))
    rw = max(1, int(round(sw * scale)))
    rh = max(1, int(round(sh * scale)))

    ref = np.asarray(static.resize((320, 180), Image.BILINEAR), dtype=np.float32)
    # 粗到细两阶段搜索：先按步长 8 定位最优区，再在 ±8 范围内步长 2 精搜（速度提升约 8×）
    coarse_xs = xs[::4] or xs
    if xs and coarse_xs[-1] != xs[-1]:
        coarse_xs = list(coarse_xs) + [xs[-1]]
    coarse_ys = ys[::4] or ys
    if ys and coarse_ys[-1] != ys[-1]:
        coarse_ys = list(coarse_ys) + [ys[-1]]

    best = None
    best_xy = (xs[0] if xs else 0, ys[0] if ys else 0)
    for y in coarse_ys:
        for x in coarse_xs:
            crop = frame.crop((x, y, x + rw, y + rh)).convert("RGB")
            thumb = np.asarray(crop.resize((320, 180), Image.BILINEAR), dtype=np.float32)
            mean = float(np.abs(thumb - ref).mean())
            if best is None or mean < best[0]:
                best = (mean, crop)
                best_xy = (x, y)

    bx, by = best_xy
    fine_xs = [x for x in xs if abs(x - bx) <= 8]
    fine_ys = [y for y in ys if abs(y - by) <= 8]
    for y in fine_ys:
        for x in fine_xs:
            if (x, y) == best_xy:
                continue
            crop = frame.crop((x, y, x + rw, y + rh)).convert("RGB")
            thumb = np.asarray(crop.resize((320, 180), Image.BILINEAR), dtype=np.float32)
            mean = float(np.abs(thumb - ref).mean())
            if best is None or mean < best[0]:
                best = (mean, crop)
                best_xy = (x, y)
    crop = best[1] if best is not None else frame.resize(static.size, Image.BILINEAR)

    big = crop.resize(static.size, Image.BILINEAR)
    diff = np.abs(np.asarray(big, dtype=np.float32)
                  - np.asarray(static, dtype=np.float32)).max(axis=2)
    h, w = diff.shape
    mean = float(diff.mean())
    # 去边缘：裁掉四周 2%，避免窗口边框/抗锯齿把面积指标污染。
    mx, my = max(1, int(round(w * 0.02))), max(1, int(round(h * 0.02)))
    core = diff[my:h - my, mx:w - mx] if h > 2 * my and w > 2 * mx else diff
    strong = core > STRONG_DIFF
    pct = float(strong.mean() * 100)
    missing = _largest_component_pct(strong)
    return {"mean": round(mean, 2), "pct": round(pct, 2),
            "missing_pct": round(missing, 2)}, None


def compare_to_static(frame, static_path):
    details, _ = _compare_details(frame, static_path)
    if details is None:
        return None, None
    return details["mean"], details["pct"]


def judge_entrance(item, missing_pct=None, static_bad=False):
    """entrance_ok 的统一口径；accept/probe.py 也用它回归真实 metrics。"""
    ok = (int(item.get("blank_frames", 0)) == 0
          and int(item.get("white_frames", 0)) <= 2
          and int(item.get("changed_frames", 0)) >= 3
          and float(item.get("entrance_ms", 0)) <= 2800)
    mean = item.get("final_vs_static_mean")
    if mean is not None:
        if float(mean) >= STATIC_MEAN_LIMIT:
            ok = False
        pct = item.get("final_vs_static_pct")
        if pct is not None and float(pct) > STATIC_PCT_LIMIT:
            ok = False
        if missing_pct is not None and float(missing_pct) >= MISSING_REGION_LIMIT:
            ok = False
    if static_bad:
        ok = False
    return ok


def read_transition(pres, target):
    """读 target 页的切换类型/时长。返回 (entry, duration_ms, error)。"""
    try:
        slides = pres.Slides
        slide = slides(target) if callable(slides) else slides[target]
        transition = getattr(slide, "SlideShowTransition", None)
        if transition is None:
            return None, None, "没有 SlideShowTransition"
        entry = int(transition.EntryEffect)
        try:
            duration_ms = int(round(float(transition.Duration) * 1000))
        except Exception:  # noqa: BLE001
            duration_ms = None
        return entry, duration_ms, None
    except Exception as exc:  # noqa: BLE001
        return None, None, f"{type(exc).__name__}: {exc}"


def entrance_duration(last_change_ms, entry, duration_ms, explicit_ms):
    """entrance 不再无条件扣 --morph-ms；只有确认是 Morph 才扣实际 Duration。"""
    notes = []
    if entry != MORPH_EFFECT:
        if explicit_ms:
            notes.append(f"该页不是 Morph（EntryEffect={entry}），忽略 --morph-ms {explicit_ms}")
        return last_change_ms, None, notes
    morph_ms = duration_ms
    if morph_ms is None:
        morph_ms = explicit_ms or 0
        if morph_ms:
            notes.append(f"读不到 Morph Duration，使用 --morph-ms {morph_ms}")
    elif explicit_ms and abs(explicit_ms - morph_ms) > 50:
        notes.append(f"--morph-ms {explicit_ms} 与 deck 实际 {morph_ms}ms 不符，以实际为准")
    if last_change_ms < morph_ms:
        notes.append(f"last_change_ms {last_change_ms} < Morph {morph_ms}ms，入场按原值计")
        return last_change_ms, morph_ms, notes
    return max(0, last_change_ms - morph_ms), morph_ms, notes


def judge_morph(target, entry, mid, blank, white):
    """Morph 必须是 deck 里真的 Morph（EntryEffect=3954），不能只看中间帧。"""
    if target == 1:
        return True
    if entry is None:
        return False
    return entry == MORPH_EFFECT and mid >= 2 and blank == 0 and white <= 2


def load_spec_delays(path):
    """读取 anim_spec.json 每页最早的入场 delayMs。返回 {slide: ms|None}。"""
    try:
        with open(path, encoding="utf-8") as handle:
            spec = json.load(handle)
    except (OSError, ValueError) as exc:
        raise ProbeError(f"读取 --spec 失败：{type(exc).__name__}: {exc}")
    delays = {}
    for index, page in enumerate(spec.get("slides") or [], 1):
        if not isinstance(page, dict):
            continue
        try:
            slide = int(page.get("slide", index))
        except (TypeError, ValueError):
            continue
        values = []
        for effect in page.get("effects") or []:
            if not isinstance(effect, dict):
                continue
            # 链起点补入场与 Morph 同拍，不是独立的页内入场；把它当污染源会
            # 让每个轨道起点页都永远“证据不足”。
            if effect.get("role") == "morph-entry":
                continue
            try:
                values.append(int(effect.get("delayMs", 0)))
            except (TypeError, ValueError):
                continue
        delays[slide] = min(values) if values else None
    return delays


def slide_shape_boxes(pres, target):
    """读取一页顶层形状的几何（pt）。读取失败抛 ProbeError，不能当作没有位移。"""
    try:
        slide = pres.Slides(target)
        boxes = {}
        for shape in slide.Shapes:
            name = str(shape.Name)
            try:
                boxes[name] = (float(shape.Left), float(shape.Top),
                               float(shape.Width), float(shape.Height))
            except Exception:  # noqa: BLE001 - 个别形状没有几何
                continue
        if not boxes:
            raise ProbeError(f"第 {target} 页没有可读几何的形状")
        return boxes
    except ProbeError:
        raise
    except Exception as exc:  # noqa: BLE001 - COM 边界
        raise ProbeError(
            f"读取第 {target} 页形状几何失败：{type(exc).__name__}: {exc}")


def morph_motion_expected(prev_boxes, cur_boxes, slide_w, slide_h):
    """同名形状的位移/尺寸变化是否超过阈值。返回 (expected, pairs, max_shift)。"""
    pairs = 0
    max_shift = 0.0
    width = max(float(slide_w), 1e-6)
    height = max(float(slide_h), 1e-6)
    for name, cur in cur_boxes.items():
        prev = prev_boxes.get(name)
        if prev is None:
            continue
        pairs += 1
        dx = abs(cur[0] - prev[0]) / width
        dy = abs(cur[1] - prev[1]) / height
        dw = abs(cur[2] - prev[2]) / width
        dh = abs(cur[3] - prev[3]) / height
        max_shift = max(max_shift, dx, dy, dw, dh)
    return max_shift > MORPH_SHIFT_RATIO, pairs, max_shift


def motion_window(stamps, changed, duration_ms, first_delay_ms):
    """切出 Morph 窗口。

    ``stamps`` 是 burst 相对 Next() 的毫秒时间戳；``changed[i-1]`` 是
    ``stamps[i]`` 帧与前一帧的变化比例。窗口从第一次变化开始，默认到
    transition+100ms；若给了 spec 的最早入场时间，则收窄到入场前 30ms。

    ``delayMs`` 是相对**切换结束**的动画时间，不是相对翻页开始：页内入场
    从 ``start + duration + delay`` 才开始。窗口终点必须以这个基准计算，否则
    delay < duration 时会把整段 Morph 裁掉。
    返回 (start, end, contaminated)；contaminated 为 None 表示没给 spec。
    """
    if not stamps:
        return 0, 0, None
    start = stamps[0]
    for index in range(1, len(stamps)):
        if changed[index - 1] > CHANGE_PCT:
            start = stamps[index]
            break
    duration = max(0, int(duration_ms or 0))
    end = start + duration + MORPH_WINDOW_PAD_MS
    if first_delay_ms is None:
        return start, end, None
    clean_end = start + duration + int(first_delay_ms) - MORPH_ENTRANCE_GUARD_MS
    if clean_end <= start + 50:
        return start, max(start + 50, clean_end), True
    return start, min(end, clean_end), False


def blend_residuals(before, end_frame, window_frames):
    """线性混合残差：纯淡化接近 0，真实位移会留下边缘残差。

    返回逐帧残差列表；``||E-B||`` 太小或没有窗口帧时返回空列表。
    """
    base = gray(before).astype(np.float64)
    end = gray(end_frame).astype(np.float64)
    delta = end - base
    denom = float((delta * delta).sum())
    if denom <= 1e-9 or not window_frames:
        return []
    values = []
    for frame in window_frames:
        diff = frame.astype(np.float64) - base
        alpha = float((diff * delta).sum() / denom)
        residual = diff - alpha * delta
        values.append(float(np.sqrt((residual * residual).sum() / denom)))
    return values


def phase_shift(first, second):
    """相邻帧的相位相关峰与全局位移（像素，480 宽基准）。

    整页平移/淡化的相关峰很高且位移为 0；Morph 的多个元素各自移动时，
    没有单一全局位移能解释整帧，相关峰明显降低。
    """
    a = first.astype(np.float64)
    b = second.astype(np.float64)
    a = a - a.mean()
    b = b - b.mean()
    fa = np.fft.fft2(a)
    fb = np.fft.fft2(b)
    cross = fa * np.conj(fb)
    cross /= np.abs(cross) + 1e-9
    corr = np.fft.ifft2(cross).real
    corr = np.fft.fftshift(corr)
    cy, cx = corr.shape[0] // 2, corr.shape[1] // 2
    iy, ix = np.unravel_index(np.argmax(corr), corr.shape)
    return ix - cx, iy - cy, float(corr[iy, ix])


def morph_phase_motion(frames, indices, skip, residual_by_index=None):
    """窗口内的相位相关运动证据。

    返回 (peak_median, peak_max, motion_pairs, pairs)。整帧近黑/近白
    （Fade 经黑场）不参与。只有该帧相对 B/E 仍有明显残差（不是纯淡化），
    且相关峰低或存在全局位移时，才记为运动帧。
    """
    peaks = []
    motion = 0
    for prev, cur in zip(indices, indices[1:]):
        if skip[prev] or skip[cur]:
            continue
        dx, dy, peak = phase_shift(frames[prev], frames[cur])
        peaks.append(peak)
        residual = 1.0
        if residual_by_index is not None:
            residual = float(residual_by_index.get(cur, 0.0))
        if residual > MORPH_RESIDUAL_MIN and (
                peak < MORPH_PHASE_PEAK_MAX
                or abs(dx) >= MORPH_SHIFT_PX_MIN
                or abs(dy) >= MORPH_SHIFT_PX_MIN):
            motion += 1
    if not peaks:
        return None, None, 0, 0
    return float(np.median(peaks)), float(max(peaks)), motion, len(peaks)


def judge_morph_motion_ok(expected, window_frames, motion_frames, contaminated):
    """morph_motion_ok 的口径。None = 豁免/证据不足，False = 预期位移但没看到。"""
    if expected is False:
        return None
    if expected is not True:
        return None
    if contaminated:
        return None
    if motion_frames is None:
        return None
    if window_frames < MORPH_MIN_WINDOW_FRAMES:
        return False
    if motion_frames < 1:
        return False
    return True


def _landing_error(show, target):
    """确认 Next() 后停在目标页；多跳/没翻页/读不到位置都返回错误文本（F71）。

    基线点完“下一页”就直接抓帧，从不读 CurrentShowPosition：一次跳两页或动画
    没结束导致没翻页时，抓到的其实是错页，指标仍可能全绿。这里在 burst 之后
    复核（不挡抓帧：Morph 只有约 1 秒，位置读取放到 burst 之前会丢起始帧）。
    """
    try:
        landed = int(show.View.CurrentShowPosition)
    except Exception as exc:  # noqa: BLE001 - COM 边界
        return f"读取翻页后的放映位置失败：{type(exc).__name__}: {exc}"
    if landed != target:
        return (f"点“下一页”后停在第 {landed} 页，预期第 {target} 页；"
                "多跳一页或没有翻页都不能按成功处理")
    return None


def burst(rect, seconds, interval, hwnd=None, tight_s=0.0):
    """连续抓帧；每 2 帧复查前台窗口与窗口矩形，失焦立即报错退出。

    ``tight_s`` 内的 sleep 为 0（抓屏本身约 40ms），用于 600ms Morph 窗口；
    之后恢复 ``interval``。默认 0，旧行为不变。
    """
    frames, started, index = [], time.monotonic(), 0
    while time.monotonic() - started < seconds:
        if hwnd is not None and index % 2 == 0:
            import win32gui
            if win32gui.GetForegroundWindow() != hwnd:
                raise RuntimeError("抓帧期间放映窗口失去前台，立即停止（避免抓到其他窗口）")
            cur = tuple(int(v) for v in win32gui.GetWindowRect(hwnd))
            if any(abs(cur[i] - int(rect[i])) > 2 for i in range(4)):
                raise RuntimeError(f"抓帧期间放映窗口位置变化 {cur} != {rect}，立即停止")
        frames.append((int((time.monotonic() - started) * 1000), grab(rect)))
        index += 1
        time.sleep(0.0 if time.monotonic() - started < tight_s else interval)
    return frames


def _write_metrics(path, metrics):
    """原子写 metrics.json（暂存 + 读回校验），失败向上抛，不吞异常。"""
    safeio.atomic_write_json(path, metrics)


def _record_failure(metrics, slide, message):
    """把失败登记进 metrics，供机器读取；返回登记项。"""
    entry = {"slide": slide, "message": message}
    metrics.setdefault("failures", []).append(entry)
    metrics["failed"] = len(metrics["failures"])
    return entry


def _foreground_lock_error(exc):
    """SetForegroundWindow 的错误是否属于已知的前台锁/权限限制。

    pywintypes.error 的 winerror：0 = 前台锁生效（No error message is
    available），5 = 拒绝访问。只有这两种可以在该调用边界吞掉并继续轮询；
    其他错误码或异常类型说明不是“窗口暂未就绪”，必须原样上抛。
    """
    winerror = getattr(exc, "winerror", None)
    if winerror is None:
        args = getattr(exc, "args", ())
        winerror = args[0] if args else None
    try:
        return int(winerror) in FOREGROUND_LOCK_WINERRORS
    except (TypeError, ValueError):
        return False


def _poll_show_window(started):
    """短轮询（50ms 步进）找放映窗口并确认前台；最多 SHOW_WINDOW_WAIT_S 秒。

    started 与 deadline 都走 time.monotonic()，不受系统壁钟调整影响；每次休眠
    不超过剩余时间。只有 mp.ShowWindowNotReady（尚无窗口/暂不可见/已最小化）
    继续轮询；普通 mp.ProbeError、win32gui 依赖缺失、窗口枚举失败立即上抛。
    SetForegroundWindow 只在该调用边界处理已知的前台锁错误，不捕获任意异常。
    """
    import pywintypes
    import win32gui

    hwnd = None
    last_error = None
    last_not_ready = None
    deadline = started + SHOW_WINDOW_WAIT_S
    while True:
        remaining = deadline - time.monotonic()
        if remaining <= 0:
            break
        try:
            hwnd = mp._find_show_window()
        except mp.ShowWindowNotReady as exc:
            last_not_ready = exc
            hwnd = None
        if hwnd is not None:
            try:
                win32gui.SetForegroundWindow(hwnd)
            except pywintypes.error as exc:
                if not _foreground_lock_error(exc):
                    raise
                last_error = exc
            if win32gui.GetForegroundWindow() == hwnd:
                return hwnd
        time.sleep(min(0.05, remaining))
    if hwnd is None:
        detail = f"（最后一次：{last_not_ready}）" if last_not_ready else ""
        raise RuntimeError(f"找不到放映窗口{detail}")
    detail = f"（SetForegroundWindow: {last_error!r}）" if last_error else ""
    raise RuntimeError(f"放映窗口 {hwnd} 始终不在前台{detail}")


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="真实放映抓帧，验收入场动效与平滑切换")
    ap.add_argument("--deck", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--slides", default="all")
    ap.add_argument("--static", default="", help="静态渲染目录（slide-NN.png），不给就跳过末帧比对")
    ap.add_argument("--interval", type=float, default=0.09)
    ap.add_argument("--capture", type=float, default=3.0)
    ap.add_argument("--settle", type=float, default=3.2)
    ap.add_argument("--morph-ms", type=int, default=0,
                    help="兜底用的切页平滑时长；deck 里确为 Morph 时以实际 Duration 为准")
    ap.add_argument("--spec", help="anim_spec.json；按最早入场时间收窄 Morph 窗口")
    ap.add_argument("--strict-motion", action="store_true",
                    help="Morph 预期有位移但没看到运动时失败；需要同时给 --spec")
    ap.add_argument("--motion-calibrate", action="store_true",
                    help="非 Morph 页也计算位移残差，仅用于阈值校准")
    ap.add_argument("--morph-burst-s", type=float, default=MORPH_TIGHT_S,
                    help="Morph 窗口内不 sleep 的秒数（默认 %.1f）" % MORPH_TIGHT_S)
    ap.add_argument("--warn-only", action="store_true",
                    help="仅告警模式：entrance_ok/morph_ok 为 False 时不计入 failures 与非零退出码")
    args = ap.parse_args(argv)

    deck, out = os.path.abspath(args.deck), os.path.abspath(args.out)
    path = os.path.join(out, "metrics.json")
    metrics = {"deck": deck, "morph_ms": args.morph_ms, "captured_slides": [],
               "failed": 0, "failures": []}
    status = 0

    spec_delays = None
    strict_motion = bool(args.strict_motion)
    if strict_motion and not args.spec:
        print("[warn] --strict-motion 需要 --spec；本轮新指标只报告，不参与退出码")
        strict_motion = False
    if args.spec:
        try:
            spec_delays = load_spec_delays(os.path.abspath(args.spec))
        except ProbeError as exc:
            _record_failure(metrics, None, str(exc))
            try:
                os.makedirs(out, exist_ok=True)
                _write_metrics(path, metrics)
            except Exception:
                pass
            print(f"[fail] {exc}")
            return 1

    try:
        import com_utils
        import win32com.client as _win32_check  # noqa: F401
    except ImportError as exc:
        print(f"[fail] 需要 pywin32（win32com）才能抓帧：{exc!r}")
        return 1

    show = None
    try:
        os.makedirs(out, exist_ok=True)
        mp._enable_dpi_awareness()
        with com_utils.PowerPointSession() as session:
            session.app.Visible = True
            pres = session.open_presentation(deck, read_only=True, with_window=True)
            total = int(pres.Slides.Count)
            # 先校验 --slides 再 Run()：越界/倒序/空结果不能等到“采了 0 页”才暴露（F72）。
            targets = parse_slides(args.slides, total)
            settings = pres.SlideShowSettings
            settings.ShowType = 1
            try:
                settings.ShowPresenterView = 0
            except Exception:
                pass
            show = settings.Run()
            show_started = time.monotonic()
            hwnd = _poll_show_window(show_started)
            rect = screen_rect(hwnd)

            for target in targets:
                notes = []
                entry = duration = None
                transition_error = None
                if target == 1:
                    # Run() 后立即开始抓帧；只有窗口出现得较晚、入场可能已播完时才
                    # GotoSlide(1) 重放（COM 1-based），保证 before.png 是起始帧。
                    if time.monotonic() - show_started >= FIRST_REPLAY_AFTER_S:
                        show.View.GotoSlide(1)
                        rect = screen_rect(hwnd)
                        notes.append("窗口出现较晚，GotoSlide(1) 后重放第 1 页入场")
                    frames = burst(rect, args.capture, args.interval, hwnd=hwnd)
                    before = frames[0][1] if frames else grab(rect)
                else:
                    entry, duration, transition_error = read_transition(pres, target)
                    cur_pos = None
                    try:
                        cur_pos = int(show.View.CurrentShowPosition)
                    except Exception:
                        cur_pos = None
                    if cur_pos != target - 1:
                        show.View.GotoSlide(target - 1)
                        if not mp._wait_position(show.View, target - 1):
                            raise ProbeError(f"无法定位到第 {target - 1} 页", slide=target)
                        time.sleep(args.settle)
                    rect = screen_rect(hwnd)
                    before = grab(rect)
                    show.View.Next()
                    tight = args.morph_burst_s if (
                        entry == MORPH_EFFECT or args.motion_calibrate) else 0.0
                    frames = burst(rect, args.capture, args.interval, hwnd=hwnd,
                                   tight_s=tight)
                    # 复核“下一页”是否真的停在目标页（F71）：多跳/没翻页时抓的是错页。
                    landing = _landing_error(show, target)
                    if landing is not None:
                        raise ProbeError(f"p{target:02d} {landing}", slide=target)
                time.sleep(0.9)
                rect = screen_rect(hwnd)
                final = grab(rect)

                folder = os.path.join(out, f"slide-{target:02d}")
                os.makedirs(folder, exist_ok=True)
                before.save(os.path.join(folder, "before.png"))
                final.save(os.path.join(folder, "final.png"))
                arrays = []
                for i, (_, im) in enumerate(frames, 1):
                    im.save(os.path.join(folder, f"frame-{i:02d}.png"))
                    arrays.append(gray(im))
                mp._contact([("before", before)] + [(f"{s}ms", im) for s, im in frames]
                            + [("final", final)], os.path.join(folder, "contact.png"), columns=5)

                stamps = [s for s, _ in frames]
                flag_pairs = [frame_flags(im, final) for _, im in frames]
                white = sum(1 for is_white, _ in flag_pairs if is_white)
                blank = sum(1 for _, is_blank in flag_pairs if is_blank)
                skip_phase = [bool(is_white or is_blank)
                              for is_white, is_blank in flag_pairs]
                changed, last = [], 0
                for i in range(1, len(arrays)):
                    pct = float((np.abs(arrays[i] - arrays[i - 1]) > 12).mean() * 100)
                    changed.append(pct)
                    if pct > CHANGE_PCT:
                        last = stamps[i]
                bg, fg = gray(before), (arrays[-1] if arrays else gray(final))
                mid = 0
                for a in arrays:
                    if (float((np.abs(a - bg) > 12).mean() * 100) > 2.0
                            and float((np.abs(a - fg) > 12).mean() * 100) > 2.0):
                        mid += 1

                nchanged = sum(1 for c in changed if c > CHANGE_PCT)
                first_delay = spec_delays.get(target) if spec_delays is not None else None
                motion_scope = entry == MORPH_EFFECT or args.motion_calibrate
                window_start = window_end = None
                window_frames = 0
                motion_frames = residual_max = residual_mean = None
                phase_peak_median = phase_peak_max = None
                phase_pairs = 0
                motion_expected = motion_ok = contaminated = None
                entrance_changed = nchanged
                motion_error = False
                if motion_scope:
                    window_start, window_end, contaminated = motion_window(
                        stamps, changed, duration, first_delay)
                    if spec_delays is not None and first_delay is None:
                        contaminated = False
                    indices = [i for i, stamp in enumerate(stamps)
                               if window_start <= stamp <= window_end]
                    window_frames = len(indices)
                    end_index = next((i for i, stamp in enumerate(stamps)
                                      if stamp >= window_end), None)
                    end_frame = frames[end_index][1] if end_index is not None else final
                    residuals = blend_residuals(
                        before, end_frame, [arrays[i] for i in indices])
                    if residuals:
                        residual_max = max(residuals)
                        residual_mean = sum(residuals) / len(residuals)
                    residual_map = {index: value
                                    for index, value in zip(indices, residuals)}
                    phase_peak_median, phase_peak_max, motion_frames, phase_pairs = \
                        morph_phase_motion(arrays, indices, skip_phase, residual_map)
                    if target > 1:
                        try:
                            prev_boxes = slide_shape_boxes(pres, target - 1)
                            cur_boxes = slide_shape_boxes(pres, target)
                            slide_w = float(pres.PageSetup.SlideWidth)
                            slide_h = float(pres.PageSetup.SlideHeight)
                            motion_expected, pairs, max_shift = morph_motion_expected(
                                prev_boxes, cur_boxes, slide_w, slide_h)
                            notes.append(
                                f"Morph 同名形状 {pairs} 对，最大位移/缩放 {max_shift:.4f}")
                        except ProbeError as exc:
                            notes.append(str(exc))
                            _record_failure(metrics, target, str(exc))
                            motion_expected = None
                            motion_ok = False
                            motion_error = True
                    else:
                        notes.append("第 1 页无前页，跳过 Morph 形状位移比对")
                    if motion_ok is None:
                        motion_ok = judge_morph_motion_ok(
                            motion_expected, window_frames, motion_frames, contaminated)
                    entrance_changed = sum(
                        1 for i in range(1, len(stamps))
                        if changed[i - 1] > CHANGE_PCT and stamps[i] > window_end)

                smean = spct = missing = None
                static_bad = False
                static_missing = False
                if args.static:
                    static_path = os.path.join(args.static, f"slide-{target:02d}.png")
                    if not os.path.exists(static_path):
                        static_missing = True
                        message = f"缺少静态图 {static_path}，末帧比对无法执行"
                        notes.append(message)
                        _record_failure(metrics, target, message)
                        print(f"[fail] p{target:02d} {message}")
                    else:
                        details, reason = _compare_details(final, static_path)
                        if details is None:
                            static_bad = True
                            message = f"静态图不可用（{reason}），按失败处理"
                            notes.append(message)
                            _record_failure(metrics, target, message)
                            print(f"[fail] p{target:02d} {message}")
                        else:
                            smean, spct = details["mean"], details["pct"]
                            missing = details["missing_pct"]
                            if missing >= MISSING_REGION_LIMIT:
                                notes.append(f"末帧与静态图有 {missing:.2f}% 的整块缺失区域")
                if transition_error:
                    notes.append(f"切换类型读取失败：{transition_error}（按非 Morph 处理）")

                entrance, _morph_ms, enotes = entrance_duration(
                    last, entry, duration, args.morph_ms)
                notes.extend(enotes)
                item = {
                    "slide": target, "frames": len(arrays), "blank_frames": blank,
                    "white_frames": white, "changed_frames": nchanged,
                    "last_change_ms": last, "entrance_ms": entrance,
                    "entrance_changed_frames": entrance_changed,
                    "morph_intermediate": mid,
                    "morph_window_start_ms": window_start,
                    "morph_window_end_ms": window_end,
                    "morph_window_frames": window_frames,
                    "morph_motion_expected": motion_expected,
                    "morph_motion_frames": motion_frames,
                    "morph_phase_peak_median": phase_peak_median,
                    "morph_phase_peak_max": phase_peak_max,
                    "morph_phase_pairs": phase_pairs,
                    "morph_blend_residual_max": residual_max,
                    "morph_blend_residual_mean": residual_mean,
                    "morph_motion_ok": motion_ok,
                    "morph_window_contaminated": contaminated,
                    "final_vs_static_mean": smean, "final_vs_static_pct": spct,
                    "static_missing": static_missing,
                    "transition_entry": entry, "transition_ms": duration,
                    "notes": notes,
                }
                item["entrance_ok"] = judge_entrance(
                    item, missing_pct=missing, static_bad=static_bad)
                if static_missing:
                    item["entrance_ok"] = False
                item["morph_ok"] = judge_morph(target, entry, mid, blank, white)

                if not args.warn_only:
                    if not item["entrance_ok"] and not static_missing and not static_bad:
                        _record_failure(
                            metrics, target,
                            f"entrance_ok=False（blank={blank} white={white} changed={nchanged} "
                            f"entrance={entrance}ms static_mean={smean} static_pct={spct} missing={missing}）",
                        )
                    if not item["morph_ok"]:
                        _record_failure(
                            metrics, target,
                            f"morph_ok=False（entry={entry} mid={mid} blank={blank} white={white}）",
                        )

                strict_gate = strict_motion and entry == MORPH_EFFECT
                if strict_gate and not motion_error:
                    if motion_ok is False:
                        _record_failure(
                            metrics, target,
                            f"morph_motion_ok=False（窗口 {window_frames} 帧，"
                            f"运动帧 {motion_frames}）")
                    elif motion_ok is None and motion_expected is True:
                        _record_failure(
                            metrics, target,
                            f"morph_motion_ok=null（窗口 {window_frames} 帧，"
                            f"运动帧 {motion_frames}，contaminated={contaminated}）")

                metrics["captured_slides"].append(item)
                _write_metrics(path, metrics)
                tag_ok = item["entrance_ok"] and item["morph_ok"]
                if strict_gate and motion_ok is not True:
                    tag_ok = False
                tag = "[ok]" if tag_ok else "[warn]"
                print(f"{tag} p{target:02d} 变化 {nchanged:2d}/{len(arrays)} · 入场 {entrance:4d}ms · "
                      f"中间帧 {mid:2d} · 末帧/静态 {smean} · 白帧 {white} · 空白 {blank} · "
                      f"切换 {entry} · ok={item['entrance_ok']}/{item['morph_ok']}")
                if motion_scope:
                    print(f"[motion] p{target:02d} 窗口 {window_start}-{window_end}ms "
                          f"{window_frames}帧 · 位相帧 {motion_frames}/{phase_pairs} · "
                          f"位相峰 {phase_peak_median} · 残差 {residual_max} · "
                          f"expected={motion_expected} contaminated={contaminated} "
                          f"ok={motion_ok}")
                for note in notes:
                    print(f"[warn] p{target:02d} {note}")

            show.View.Exit()
            show = None
            session.close_presentation(pres)
    except ProbeError as exc:
        _record_failure(metrics, exc.slide, str(exc))
        print(f"[fail] {exc}")
        status = 1
    except Exception as exc:  # noqa: BLE001 - COM / win32 / PIL 边界
        _record_failure(metrics, None, f"{type(exc).__name__}: {exc}")
        print(f"[fail] {type(exc).__name__}: {exc}")
        status = 1
    finally:
        if show is not None:
            try:
                show.View.Exit()
            except Exception as exc:  # noqa: BLE001
                print(f"[warn] 退出放映失败：{type(exc).__name__}: {exc}")
                status = 1

    if metrics.get("failed"):
        status = 1
    try:
        _write_metrics(path, metrics)
    except Exception as exc:  # noqa: BLE001 - 写入失败必须非零退出
        print(f"[fail] 写入 {path} 失败：{type(exc).__name__}: {exc}")
        status = 1

    if status == 0:
        print(f"[ok] {path}")
    else:
        print(f"[fail] 采集未通过（{metrics.get('failed', 0)} 项失败），详见 {path}")
    return status


if __name__ == "__main__":
    import sys

    sys.exit(main())
