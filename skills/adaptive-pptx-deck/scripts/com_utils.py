#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""PowerPoint COM 安全会话辅助工具（防止无条件 Quit 误杀用户已打开的演示文稿）。

Windows 上 PowerPoint 是单实例 COM 服务：即便调用 ``win32.DispatchEx("PowerPoint.Application")``，
若用户当前已经打开了 PowerPoint 窗口，COM 仍会连接到同一 ``POWERPNT.EXE`` 进程。
直接调用 ``app.Quit()`` 会把用户正在编辑的其他 PPT 一并关闭。

本模块统一提供：
- ``acquire_powerpoint()``：连接 COM 并记录调用前是否已有用户打开的演示文稿（fail-closed）；
- ``safe_quit_powerpoint(app, had_open)``：仅在调用前无用户演示文稿、且当前明确确认
  ``app.Presentations.Count == 0`` 时才退出 PowerPoint；
- ``PowerPointSession``：带 ``DisplayAlerts`` 抑制、异常安全关闭、引用释放与
  ``CoInitialize``/``CoUninitialize`` 配对的上下文管理器。
"""
from __future__ import annotations

import gc
import os
from typing import Any

PP_ALERTS_NONE = 1


def count_presentations(app: Any) -> int | None:
    """读取当前 PowerPoint 实例已打开的演示文稿数量；读取失败返回 None。"""
    if app is None:
        return 0
    try:
        return int(app.Presentations.Count)
    except Exception:
        return None


def _co_initialize() -> bool:
    """初始化当前线程 COM 套间；返回是否需要在结束时配对 CoUninitialize。"""
    try:
        import pythoncom
        pythoncom.CoInitialize()
        return True
    except Exception:
        return False


def _co_uninitialize(initialized: bool) -> None:
    if not initialized:
        return
    try:
        import pythoncom
        pythoncom.CoUninitialize()
    except Exception:
        pass


def acquire_powerpoint() -> tuple[Any, bool]:
    """获取 PowerPoint COM 实例并返回 ``(app, had_open_presentations)``。

    采用 fail-closed 策略：
    - 若系统已存在活动 PowerPoint 实例（含仅停在启动页），视为 ``had_open=True``，绝不误杀；
    - 若 ``count_presentations(app)`` 读取失败返回 ``None``，同样视为 ``had_open=True``。
    """
    _co_initialize()
    import win32com.client as win32

    already_running = False
    app = None
    try:
        app = win32.GetActiveObject("PowerPoint.Application")
        already_running = True
    except Exception:
        app = None

    if app is None:
        app = win32.DispatchEx("PowerPoint.Application")
    cnt = count_presentations(app)
    had_open = already_running or (cnt is None) or (cnt > 0)
    return app, had_open


def safe_quit_powerpoint(app: Any, had_open: bool) -> bool:
    """按 fail-closed 安全条件退出 PowerPoint。

    返回 ``True`` 表示已调用 ``app.Quit()``；返回 ``False`` 表示因存在用户演示文稿或
    无法确认当前演示文稿数量为 0 而保留进程。
    """
    if app is None:
        return False
    if had_open:
        return False
    cnt = count_presentations(app)
    if cnt is None or cnt > 0:
        return False
    app.Quit()
    return True


class PowerPointSession:
    """安全的 PowerPoint COM 会话上下文管理器。

    特性：
    - 正确配对 ``pythoncom.CoInitialize()`` 与 ``CoUninitialize()``；
    - 进入时设置 ``DisplayAlerts = 1``（无弹窗阻塞），退出时恢复；
    - 无论正常退出、异常、``KeyboardInterrupt`` 或 ``SystemExit``，均关闭通过本会话打开的演示文稿
      （异常路径先置 ``pres.Saved = True`` 防止保存弹窗死锁），并释放 COM 代理后按 fail-closed 退出。
    """

    def __init__(self, *, suppress_alerts: bool = True) -> None:
        self.suppress_alerts = suppress_alerts
        self.app: Any = None
        self.had_open: bool = True
        self._coinit: bool = False
        self._prev_alerts: Any = None
        self._opened: list[Any] = []

    def __enter__(self) -> "PowerPointSession":
        self._coinit = _co_initialize()
        try:
            import win32com.client as win32

            already_running = False
            app = None
            try:
                app = win32.GetActiveObject("PowerPoint.Application")
                already_running = True
            except Exception:
                app = None

            if app is None:
                app = win32.DispatchEx("PowerPoint.Application")
            cnt = count_presentations(app)
            self.app = app
            self.had_open = already_running or (cnt is None) or (cnt > 0)

            if self.suppress_alerts:
                try:
                    self._prev_alerts = app.DisplayAlerts
                    app.DisplayAlerts = PP_ALERTS_NONE
                except Exception:
                    self._prev_alerts = None
            return self
        except BaseException:
            self._cleanup(had_error=True)
            raise

    def open_presentation(
        self,
        path: str,
        *,
        read_only: bool = False,
        untitled: bool = False,
        with_window: bool = False,
    ) -> Any:
        abs_path = os.path.abspath(path)
        pres = self.app.Presentations.Open(
            abs_path,
            ReadOnly=bool(read_only),
            Untitled=bool(untitled),
            WithWindow=bool(with_window),
        )
        self._opened.append(pres)
        return pres

    def close_presentation(self, pres: Any, *, discard_changes: bool = False) -> None:
        if pres is None:
            return
        try:
            if discard_changes:
                try:
                    pres.Saved = True
                except Exception:
                    pass
            pres.Close()
        finally:
            self._opened = [p for p in self._opened if p is not pres]

    def _cleanup(self, *, had_error: bool) -> list[str]:
        warnings: list[str] = []
        for pres in list(self._opened):
            try:
                if had_error:
                    try:
                        pres.Saved = True
                    except Exception:
                        pass
                pres.Close()
            except Exception as exc:
                warnings.append(f"关闭 PowerPoint 演示文稿失败：{exc}")
        self._opened.clear()

        app = self.app
        self.app = None
        if app is not None:
            if self.suppress_alerts and self._prev_alerts is not None:
                try:
                    app.DisplayAlerts = self._prev_alerts
                except Exception:
                    pass
            try:
                safe_quit_powerpoint(app, self.had_open)
            except Exception as exc:
                warnings.append(f"退出 PowerPoint 失败：{exc}")
            del app
        gc.collect()
        _co_uninitialize(self._coinit)
        self._coinit = False
        return warnings

    def __exit__(self, exc_type, exc, tb) -> bool:
        warnings = self._cleanup(had_error=(exc_type is not None))
        for msg in warnings:
            print(f"[warn] {msg}")
        return False
