#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""morph_probe.py —— 用真实放映抓帧，判断“平滑是不是真的在动”。

为什么要这个：COM 的 EntryEffect=3954 只证明设置正确；CreateVideo 又会把 Morph
渲染成淡入。唯一可靠的证据是窗口模式放映 + PrintWindow 连续抓帧。

用法：
    python scripts/morph_probe.py --deck out/deck.pptx --slide 4 --out out/probe

产物：before.png、frame-01..NN.png、after.png、contact.png。
看 contact sheet：大块是否从上一页的位置/尺寸连续过渡到本页，中间有没有空帧。

退出码（见 REPAIR_CONTRACT.md §0.3）：
    0  抓帧完成且翻页、空白检查通过；
    1  运行失败（页号非法、找不到放映窗口、没有翻到下一页、抓到空白帧等）；
    2  argparse 用法错误。
失败时也会把已经抓到的帧落盘，便于排查。
"""
from __future__ import annotations

import argparse
import ctypes
import os
import time

from PIL import Image, ImageDraw

WINDOW_TITLES = ("幻灯片放映", "Slide Show")
# PowerPoint 放映窗口的类名；只用于排序，不当作硬门槛（旧版本/本地化可能不同）。
SHOW_WINDOW_CLASS_HINT = "screen"


class ProbeError(RuntimeError):
    """抓帧流程的可诊断失败：message 直接面向命令行用户。"""


class ShowWindowNotReady(ProbeError):
    """放映窗口尚未就绪：还没有匹配窗口、暂不可见或已最小化。

    这类失败是暂时状态，调用方（retrofit/probe_motion.py 的窗口轮询）可以稍后
    重试；枚举失败、窗口状态读取失败导致没有可用窗口等其他错误抛 ProbeError，
    不应重试。
    """


def _enable_dpi_awareness():
    """不声明 DPI 感知时，GetWindowRect 返回逻辑像素而 PrintWindow 画物理像素，
    抓出来的图会整体偏移并被裁掉一截。

    两级 API 都不可用时只打印 [warn]：抓到的帧可能有偏移，但翻页与空白判定仍有效，
    所以不把它升级成失败。
    """
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)  # PER_MONITOR_DPI_AWARE
        return
    except Exception as first_error:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
            return
        except Exception as second_error:
            print("[warn] DPI 感知设置失败，抓帧可能有偏移："
                  f"{first_error!r} / {second_error!r}")


def _find_show_window():
    """按标题找到放映窗口，优先“可见 + 前台 + PowerPoint 放映窗口类”。

    只按标题取第一个匹配会把隐藏的旧放映窗口、后台窗口或别的程序窗口当成放映窗口，
    PrintWindow 抓到的就是黑帧或无关内容。这里要求窗口可见且未最小化，再按
    「前台」「放映窗口类名」排序。

    尚无匹配窗口、窗口暂不可见、已最小化都是“窗口未就绪”，抛
    ShowWindowNotReady 供调用方轮询重试。窗口状态读取失败的窗口不进入候选；
    若因此没有可用窗口，或枚举失败，抛 ProbeError，调用方应立即失败而不是继续等。
    """
    import win32gui

    found = []

    def callback(hwnd, _):
        title = win32gui.GetWindowText(hwnd) or ""
        if any(token in title for token in WINDOW_TITLES):
            found.append(hwnd)

    try:
        win32gui.EnumWindows(callback, None)
    except Exception as exc:
        raise ProbeError(f"枚举放映窗口失败：{exc!r}") from exc
    if not found:
        raise ShowWindowNotReady("找不到标题包含“幻灯片放映/Slide Show”的窗口")

    not_ready = []
    other_errors = []
    visible = []
    for hwnd in found:
        try:
            if not win32gui.IsWindowVisible(hwnd):
                not_ready.append(f"hwnd={hwnd} 不可见")
                continue
        except Exception as exc:
            other_errors.append(f"hwnd={hwnd} 可见性读取失败：{exc!r}")
            continue
        try:
            if win32gui.IsIconic(hwnd):
                not_ready.append(f"hwnd={hwnd} 已最小化")
                continue
        except Exception as exc:
            other_errors.append(f"hwnd={hwnd} 最小化状态读取失败：{exc!r}")
            continue
        visible.append(hwnd)

    if not visible:
        detail = "；".join(not_ready + other_errors)
        if other_errors:
            raise ProbeError("没有可用的放映窗口：" + detail)
        raise ShowWindowNotReady("没有可用的放映窗口：" + detail)

    def score(hwnd):
        """前台与放映窗口类名更可信；排序信息读不到时退化为 0 分（不影响候选集合）。"""
        try:
            foreground = win32gui.GetForegroundWindow()
            class_name = win32gui.GetClassName(hwnd) or ""
        except Exception as exc:
            print(f"[warn] hwnd={hwnd} 排序信息读取失败，按最低优先级处理：{exc!r}")
            return 0
        return (4 if foreground == hwnd else 0) + (
            2 if SHOW_WINDOW_CLASS_HINT in class_name.lower() else 0)

    return sorted(visible, key=score, reverse=True)[0]


def _geometry(hwnd):
    """窗口矩形 + 客户区相对窗口的偏移与尺寸。

    PrintWindow 画的是整个窗口（含标题栏与边框），而我们要的是客户区；只按客户区
    建位图会让内容整体偏移，右侧和下缘被裁掉。
    """
    import win32gui

    wl, wt, wr, wb = win32gui.GetWindowRect(hwnd)
    cl, ct = win32gui.ClientToScreen(hwnd, (0, 0))
    cw, ch = win32gui.GetClientRect(hwnd)[2:]
    return (wl, wt, wr - wl, wb - wt), (cl - wl, ct - wt, cw, ch)


def _grab(hwnd, geometry):
    import win32gui
    import win32ui

    win, client = geometry
    ox, oy, cw, ch = client
    win_w, win_h = win[2], win[3]
    if win_w <= 0 or win_h <= 0 or cw <= 0 or ch <= 0:
        raise ProbeError(f"放映窗口尺寸无效：window={win_w}x{win_h} client={cw}x{ch}")
    hdc = src = mem = bmp = old_bmp = None
    try:
        hdc = win32gui.GetWindowDC(hwnd)
        src = win32ui.CreateDCFromHandle(hdc)
        mem = src.CreateCompatibleDC()
        bmp = win32ui.CreateBitmap()
        bmp.CreateCompatibleBitmap(src, win_w, win_h)
        old_bmp = mem.SelectObject(bmp)
        if not ctypes.windll.user32.PrintWindow(hwnd, mem.GetSafeHdc(), 2):
            raise RuntimeError("PrintWindow 失败，抓不到放映窗口")
        bits = bmp.GetBitmapBits(True)
        full = Image.frombuffer("RGB", (win_w, win_h), bits, "raw", "BGRX", 0, 1)
        return full.crop((ox, oy, ox + cw, oy + ch))
    finally:
        if mem is not None and old_bmp is not None:
            try:
                mem.SelectObject(old_bmp)
            except Exception:
                pass
        if bmp is not None:
            try:
                win32gui.DeleteObject(bmp.GetHandle())
            except Exception:
                pass
        if mem is not None:
            try:
                mem.DeleteDC()
            except Exception:
                pass
        if src is not None:
            try:
                src.DeleteDC()
            except Exception:
                pass
        if hdc:
            try:
                win32gui.ReleaseDC(hwnd, hdc)
            except Exception:
                pass


def _is_blank(image):
    gray = image.convert("L").resize((64, 36))
    low, high = gray.getextrema()
    return high - low < 8


def _wait_position(view, target, timeout=8.0):
    """GotoSlide 之后 CurrentShowPosition 会短暂返回 0，不能只等固定秒数。

    返回 True/False；若整个等待期间一次都没能读到位置（COM 异常），抛 RuntimeError
    并带上最后一次异常，避免把“读不到”静默当成“没到位”。
    """
    deadline = time.time() + timeout
    ok_reads = 0
    last_error = None
    while time.time() < deadline:
        try:
            position = int(view.CurrentShowPosition)
        except Exception as exc:
            last_error = exc
        else:
            ok_reads += 1
            if position == target:
                return True
        time.sleep(0.25)
    if ok_reads == 0 and last_error is not None:
        raise RuntimeError(f"读取当前放映页失败：{last_error!r}")
    return False


def _contact(images, out_path, columns=3, thumb=(480, 270)):
    if not images:
        return
    width, height = thumb
    rows = (len(images) + columns - 1) // columns
    sheet = Image.new("RGB", (width * columns, (height + 20) * rows), (20, 20, 20))
    draw = ImageDraw.Draw(sheet)
    for index, (label, image) in enumerate(images):
        image = image.copy()
        image.thumbnail(thumb)
        x = (index % columns) * width
        y = (index // columns) * (height + 20)
        sheet.paste(image, (x, y + 20))
        draw.text((x + 4, y + 3), label, fill=(255, 255, 255))
    sheet.save(out_path)


def _persist(frames, out):
    """把已抓到的帧写盘（失败路径也必须调用，见 F41）。"""
    for label, image in frames:
        image.save(os.path.join(out, f"{label}.png"))
    if len(frames) > 1:
        _contact(frames, os.path.join(out, "contact.png"))


def _check_flip(show, slide):
    """确认“下一页”只前进一页；多跳、原地不动、读不到位置都算失败（F43）。"""
    expected = slide + 1
    try:
        landed = int(show.View.CurrentShowPosition)
    except Exception as exc:
        return [f"读取翻页后的放映位置失败：{exc!r}"]
    if landed != expected:
        return [
            f"调用“下一页”后停在第 {landed} 页，预期第 {expected} 页"
            f"（--slide {slide} 的下一页）；多跳一页或没有翻页都不能算成功"]
    return []


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="真实放映抓帧，检查 Morph 是否在移动")
    ap.add_argument("--deck", required=True)
    ap.add_argument("--slide", type=int, required=True,
                    help="观察从第 N 页翻到第 N+1 页的起始页号（1 起；要看进入第 4 页请传 --slide 3）")
    ap.add_argument("--out", required=True)
    ap.add_argument("--frames", type=int, default=10)
    ap.add_argument("--interval", type=float, default=0.08)
    ap.add_argument("--wait", type=float, default=2.0, help="启动后等待秒数")
    ap.add_argument("--settle", type=float, default=3.5,
                    help="到达目标页后等待本页入场动画播完的秒数")
    args = ap.parse_args(argv)

    if args.slide < 1:
        print(f"[fail] --slide 必须是 1 起的页号，收到 {args.slide}")
        return 1
    if args.frames < 1:
        print(f"[fail] --frames 至少为 1，收到 {args.frames}")
        return 1

    out = os.path.abspath(args.out)
    deck = os.path.abspath(args.deck)
    show = None
    status = 0
    try:
        import sys as _sys
        _here = os.path.dirname(os.path.abspath(__file__))
        if _here not in _sys.path:
            _sys.path.insert(0, _here)
        import com_utils
        import win32com.client as _win32_check  # noqa: F401
    except ImportError as exc:
        print(f"[fail] 需要 pywin32（win32com）才能抓帧：{exc!r}")
        return 1

    try:
        _enable_dpi_awareness()
        os.makedirs(out, exist_ok=True)

        with com_utils.PowerPointSession() as session:
            session.app.Visible = True
            pres = session.open_presentation(deck, read_only=True, with_window=True)
            if args.slide >= pres.Slides.Count:
                raise ProbeError(
                    f"--slide {args.slide} 是最后一页（共 {pres.Slides.Count} 页），"
                    f"没有下一页可观察；要观察进入末页，请用 "
                    f"--slide {pres.Slides.Count - 1}")
            settings = pres.SlideShowSettings
            settings.ShowType = 2
            # 不要用 StartingSlide：实测它会让窗口放映起不来（SlideShowWindows.Count=0）。
            show = settings.Run()
            time.sleep(args.wait)
            try:
                current = int(show.View.CurrentShowPosition)
            except Exception as exc:
                print(f"[warn] 启动后读取放映位置失败，直接定位到第 {args.slide} 页：{exc!r}")
                current = None
            if current != args.slide:
                show.View.GotoSlide(args.slide)
                if not _wait_position(show.View, args.slide):
                    raise ProbeError(
                        f"未能定位到第 {args.slide} 页，当前 "
                        f"{show.View.CurrentShowPosition}")

            # 本页入场动画可能还在跑；此时点“下一页”只会结束动画，不一定翻页。
            time.sleep(args.settle)
            hwnd = _find_show_window()
            geometry = _geometry(hwnd)

            frames = [("before", _grab(hwnd, geometry))]
            try:
                # 立即抓帧，不要先等位置检查——Morph 只有 1 秒，晚了就只剩终态。
                show.View.Next()
                for index in range(1, args.frames + 1):
                    frames.append((f"frame-{index:02d}", _grab(hwnd, geometry)))
                    time.sleep(args.interval)
                time.sleep(0.5)
                problems = _check_flip(show, args.slide)
                # 空白判定只看翻页后抓到的帧；before 是上一页的终态，必然有内容，
                # 把它算进 all() 会让守卫几乎永不触发（F40）。
                captured = [image for label, image in frames if label != "before"]
                if not captured or all(_is_blank(image) for image in captured):
                    problems.append(
                        "抓到的帧全是空白：放映可能已结束、窗口被遮挡或抓错了窗口")
                if problems:
                    raise ProbeError("；".join(problems))
                time.sleep(1.2)
                frames.append(("after", _grab(hwnd, geometry)))
            except Exception:
                # 失败路径也保留已抓到的 before + N 帧，方便看现场（F41）。
                try:
                    _persist(frames, out)
                    print(f"[note] 失败前已保留 {len(frames)} 帧 -> {out}")
                except Exception as save_error:
                    print(f"[fail] 保存已抓到的帧失败：{save_error}")
                raise
            _persist(frames, out)
            show.View.Exit()
            show = None
            session.close_presentation(pres)
            print(f"[ok] {len(frames)} 帧 -> {out}")
            print(f"[next] 看 {os.path.join(out, 'contact.png')}：大块应连续移动，而不是先消失再出现")
    except ProbeError as exc:
        print(f"[fail] {exc}")
        status = 1
    except Exception as exc:
        # 外部边界（COM / win32 / PIL）的异常统一转成带上下文的失败，不吐 traceback。
        print(f"[fail] {type(exc).__name__}: {exc}")
        status = 1
    finally:
        if show is not None:
            try:
                show.View.Exit()
            except Exception as exc:
                print(f"[warn] 退出放映失败：{exc!r}")
                status = 1
    return status


if __name__ == "__main__":
    import sys

    sys.exit(main())
