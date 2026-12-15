"""처음 뜨는 창을 실행한 모니터에 두기.

탐색기에서 exe 를 두 번 누르면 마우스는 그 모니터에 있으므로, 처음 창을 '마우스가 있는 모니터'의
작업 영역(작업 표시줄 제외) 가운데에 둔다. 최대화(zoomed)로 여는 창도 위치를 먼저 그 모니터로 옮긴 뒤
최대화해야 그 모니터에서 최대화된다(Tk 는 창이 있는 모니터에서 최대화함).
Windows 가 아니거나 모니터 정보를 못 읽으면 예전처럼 크기만 정함 (OS 가 위치를 정함).
"""
from __future__ import annotations

import sys
from typing import Optional, Tuple

Rect = Tuple[int, int, int, int]   # left, top, right, bottom


def cursor_work_area() -> Optional[Rect]:
    """마우스가 있는 모니터의 작업 영역 (Windows). 못 읽으면 None."""
    if sys.platform != "win32":
        return None
    try:
        import ctypes
        from ctypes import wintypes

        class MONITORINFO(ctypes.Structure):
            _fields_ = [("cbSize", wintypes.DWORD), ("rcMonitor", wintypes.RECT),
                        ("rcWork", wintypes.RECT), ("dwFlags", wintypes.DWORD)]

        user32 = ctypes.windll.user32
        user32.MonitorFromPoint.restype = wintypes.HMONITOR
        user32.MonitorFromPoint.argtypes = [wintypes.POINT, wintypes.DWORD]
        user32.GetMonitorInfoW.argtypes = [wintypes.HMONITOR, ctypes.POINTER(MONITORINFO)]
        pt = wintypes.POINT()
        if not user32.GetCursorPos(ctypes.byref(pt)):
            return None
        mon = user32.MonitorFromPoint(pt, 2)          # MONITOR_DEFAULTTONEAREST
        info = MONITORINFO()
        info.cbSize = ctypes.sizeof(MONITORINFO)
        if not mon or not user32.GetMonitorInfoW(mon, ctypes.byref(info)):
            return None
        r = info.rcWork
        return r.left, r.top, r.right, r.bottom
    except Exception:  # noqa: BLE001 - 위치는 편의 기능, 실패해도 창은 떠야 함
        return None


def centered_in(area: Rect, width: int, height: int) -> Tuple[int, int, int, int]:
    """작업 영역 가운데에 둘 (width, height, x, y). 영역보다 크면 영역 크기로 줄여 왼쪽 위에 맞춤."""
    left, top, right, bottom = area
    w = min(width, right - left)
    h = min(height, bottom - top)
    return w, h, left + (right - left - w) // 2, top + (bottom - top - h) // 2


def place_on_launch_monitor(win, width: int, height: int, zoom: bool = False,
                            area: Optional[Rect] = None) -> Optional[Rect]:
    """처음 창(win: tk.Tk)을 실행한 모니터(마우스가 있는 모니터) 가운데에 둠. zoom 이면 그 모니터에서 최대화.
    고른 작업 영역을 돌려줌 (없으면 None)."""
    if area is None:
        area = cursor_work_area()
    if area is None:
        win.geometry(f"{width}x{height}")
    else:
        w, h, x, y = centered_in(area, width, height)
        win.geometry(f"{w}x{h}+{x}+{y}")
    if zoom:
        try:
            win.state("zoomed")
        except Exception:  # noqa: BLE001 - zoomed 가 없는 환경(리눅스 일부)
            pass
    return area
