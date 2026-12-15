"""처음 창을 실행한 모니터(마우스가 있는 모니터)에 두기 - motor_monitor/screen.py"""
import os
import sys

import pytest

from motor_monitor import screen

LEFT_MON = (-1920, 0, 0, 1040)          # 주 모니터 왼쪽의 보조 모니터 (작업 표시줄 40 제외)
MAIN_MON = (0, 0, 2560, 1400)
RIGHT_MON = (2560, 200, 4480, 1280)     # 주 모니터 오른쪽, 아래로 200 내려간 보조 모니터


class FakeWin:
    def __init__(self):
        self.geo = []
        self.states = []

    def geometry(self, g):
        self.geo.append(g)

    def state(self, s):
        self.states.append(s)


@pytest.mark.parametrize("area,expect", [
    (MAIN_MON, (1600, 900, 480, 250)),
    (LEFT_MON, (1600, 900, -1760, 70)),
    (RIGHT_MON, (1600, 900, 2720, 290)),
])
def test_centered_on_each_monitor(area, expect):
    assert screen.centered_in(area, 1600, 900) == expect


def test_window_bigger_than_monitor_is_shrunk():
    assert screen.centered_in((0, 0, 1366, 728), 1600, 900) == (1366, 728, 0, 0)


def test_place_moves_before_zoom():
    w = FakeWin()
    screen.place_on_launch_monitor(w, 1600, 900, zoom=True, area=RIGHT_MON)
    assert w.geo == ["1600x900+2720+290"] and w.states == ["zoomed"]    # 그 모니터로 옮긴 뒤 최대화


def test_place_without_monitor_info_keeps_size_only(monkeypatch):
    monkeypatch.setattr(screen, "cursor_work_area", lambda: None)
    w = FakeWin()
    assert screen.place_on_launch_monitor(w, 980, 620) is None
    assert w.geo == ["980x620"] and w.states == []


def test_negative_position_text():
    w = FakeWin()
    screen.place_on_launch_monitor(w, 856, 545, area=LEFT_MON)
    assert w.geo == ["856x545+-1388+247"]                                  # Tk 형식: 왼쪽 모니터는 +-x


@pytest.mark.skipif(sys.platform != "win32", reason="Windows 모니터 정보")
def test_cursor_work_area_on_windows():
    area = screen.cursor_work_area()
    assert area is not None and area[2] > area[0] and area[3] > area[1]


@pytest.mark.skipif(sys.platform != "win32" and not os.environ.get("DISPLAY"), reason="화면 없음")
def test_real_tk_window_lands_on_area():
    import tkinter as tk
    root = tk.Tk()
    try:
        area = screen.cursor_work_area() or (0, 0, root.winfo_screenwidth(), root.winfo_screenheight())
        screen.place_on_launch_monitor(root, 400, 300, area=area)
        root.update()
        x, y = root.winfo_x(), root.winfo_y()
        assert area[0] <= x < area[2] and area[1] <= y < area[3]
    finally:
        root.destroy()
