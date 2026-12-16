#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""PowerPoint COM 安全会话辅助工具（防止无条件 Quit 误杀用户已打开的演示文稿）。

Windows 上 PowerPoint 是单实例 COM 服务：即便调用 ``win32.DispatchEx("PowerPoint.Application")``，
若用户当前已经打开了 PowerPoint 窗口，COM 仍会连接到同一 ``POWERPNT.EXE`` 进程。
直接调用 ``app.Quit()`` 会把用户正在编辑的其他 PPT 一并关闭。

本模块统一提供：
- ``acquire_powerpoint()``：连接 COM 并记录调用前是否已有用户打开的演示文稿；
- ``safe_quit_powerpoint(app, had_open)``：仅在调用前无用户演示文稿、且当前
  ``app.Presentations.Count == 0`` 时才退出 PowerPoint。
"""
from __future__ import annotations

from typing import Any


def count_presentations(app: Any) -> int | None:
    """读取当前 PowerPoint 实例已打开的演示文稿数量；读取失败返回 None。"""
    if app is None:
        return 0
    try:
        return int(app.Presentations.Count)
    except Exception:
        return None


def acquire_powerpoint() -> tuple[Any, bool]:
    """获取 PowerPoint COM 实例并返回 ``(app, had_open_presentations)``。"""
    try:
        import pythoncom
        pythoncom.CoInitialize()
    except Exception:
        pass
    import win32com.client as win32

    app = win32.DispatchEx("PowerPoint.Application")
    cnt = count_presentations(app)
    had_open = bool(cnt and cnt > 0)
    return app, had_open


def safe_quit_powerpoint(app: Any, had_open: bool) -> bool:
    """按安全条件退出 PowerPoint。

    返回 ``True`` 表示已调用 ``app.Quit()``；返回 ``False`` 表示因存在用户演示文稿而保留进程。
    若在允许退出的情况下 ``app.Quit()`` 抛出异常，异常照常向上抛出以便调用方记录清理错误。
    """
    if app is None:
        return False
    if had_open:
        return False
    cnt = count_presentations(app)
    if cnt is not None and cnt > 0:
        return False
    app.Quit()
    return True
