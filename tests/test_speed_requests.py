"""운영 프로그램 요청 시험 (2.5.0, 2.5.1):
1 목록은 ID 순서가 기본 (test_core 의 정렬 시험), 2 확인 창 키보드(Y/Enter/Space = 예, N/Esc = 아니오),
3 문제 상태 행 음영, 7 팬 속도는 30초에 한 번 점검 (설정을 바꾸면 바로), 모터 최고속도(h8) 대비 % 표시,
속도 보낼 때 아이콘 깜빡임.
2.5.1: 속도 보정(4·5·6 - 실제 속도로 지정값 조절, 무반응 알림, 보정값 기억)은 삭제 -> 목표 속도를 그대로 보냄."""
import os
import sys
import time
from types import SimpleNamespace

import pytest

from motor_monitor import constants as C
from motor_monitor import modbus
from motor_monitor.constants import CTRL_MODE_MANUAL, MotorStatus, MotorType
from motor_monitor.house import Motor
from motor_monitor.plant import Plant
from motor_monitor.simulator import FakeGateway


@pytest.fixture
def fast(monkeypatch):
    for name, val in [("SEND_INTERVAL", 0.01), ("CYCLE_INTERVAL", 0.05), ("RECONNECT_DELAY", 0.2),
                      ("ERROR_RETRY_DELAY", 0.05), ("CHECK_INTERVAL", 0.15)]:
        monkeypatch.setattr(C, name, val)


def _wait(cond, timeout=8.0):
    end = time.time() + timeout
    while time.time() < end:
        if cond():
            return True
        time.sleep(0.02)
    return False


def _plant(path, monitoring=False):
    p = Plant(str(path / "Config.dll"), monitoring=monitoring)
    p.load()
    return p


def _rpm_writes(gw, uid):
    return [v for u, reg, v in list(gw.writes) if u == uid and reg == modbus.NEW_REG_RPM]


# ---------------------------------------------------------------- 2.5.1 속도 보정 삭제: 목표 속도를 그대로 보냄
def test_speed_within_is_display_only():
    assert C.speed_within(792, 800) and C.speed_within(808, 800)          # 화면의 '오차 1% 이내' 표시용
    assert not C.speed_within(791, 800) and not C.speed_within(809, 800)
    assert not hasattr(C, "SPEED_STEP_MIN_PCT") and not hasattr(C, "SPEED_MEMORY_FILE")
    with pytest.raises(ImportError):
        import motor_monitor.speedtrim  # noqa: F401                    # 보정 모듈 없음


def _zone(p, gw):
    p.configs["H1R1"] = p.configs["H1R1"].copy(source_ip=gw.host, source_port=gw.port, target_ip=gw.host,
                                               target_port=gw.port)


def test_new_motor_gets_target_as_is_without_correction(tmp_path, fast):
    """실제 속도가 설정보다 10% 느린 신규모터(배율 0.9)라도 지정값을 올리지 않고 설정 800 만 보냄. 속도 미달 알림·기억 파일 없음."""
    gw = FakeGateway().start()
    gw.add_new(5)
    gw.new_gain[5] = 0.9
    try:
        p = _plant(tmp_path)
        _zone(p, gw)
        h = p.houses["H1R1"]
        h.add_motor(5, MotorType.NEW_MOTOR, True, set_rpm=800)
        p.start_line("H1R1")
        assert _wait(lambda: h.get_motor("1_5").rpm == 720)               # 실제 = 800 x 0.9
        time.sleep(0.8)                                                    # 점검 여러 번
        assert _rpm_writes(gw, 5) == [800]                                 # 보정 없음: 처음 한 번만
        m = h.get_motor("1_5")
        assert (m.target_rpm, m.cmd_rpm, m.speed_note) == (800, 800, "") and not m.has_problem
        p.shutdown()
        assert not os.path.exists(tmp_path / "speed_memory.json")         # 기억 파일 없음
    finally:
        gw.stop()


def test_target_change_is_sent_as_is(tmp_path, fast):
    """설정 속도가 바뀌면 (1% 이내 변화도) 그 값을 그대로 보냄. 같으면 다시 보내지 않음."""
    gw = FakeGateway().start()
    gw.add_new(5)
    try:
        p = _plant(tmp_path)
        _zone(p, gw)
        h = p.houses["H1R1"]
        h.add_motor(5, MotorType.NEW_MOTOR, True, set_rpm=800)
        p.start_line("H1R1")
        assert _wait(lambda: _rpm_writes(gw, 5) == [800])
        time.sleep(0.4)
        assert _rpm_writes(gw, 5) == [800]                                 # 같으면 다시 보내지 않음
        h.mod_motor("1_5", True, set_rpm=805)
        assert _wait(lambda: _rpm_writes(gw, 5) == [800, 805])
        h.service_stop(join=True)
    finally:
        gw.stop()


def test_new_motor_limit_is_sent(tmp_path, fast):
    gw = FakeGateway().start()
    gw.add_new(7)
    gw.new_gain[7] = 0.95
    try:
        p = _plant(tmp_path)
        _zone(p, gw)
        h = p.houses["H1R1"]
        h.add_motor(7, MotorType.NEW_MOTOR, True, True, 500, set_rpm=800)  # 속도제한 500
        p.start_line("H1R1")
        assert _wait(lambda: _rpm_writes(gw, 7) == [500])
        time.sleep(0.5)
        assert _rpm_writes(gw, 7) == [500] and h.get_motor("1_7").speed_note == ""
        h.service_stop(join=True)
    finally:
        gw.stop()


def test_ctrl_motor_gets_target_as_is_without_correction(tmp_path, fast):
    """기존모터제어 수동 700, 실제 = h2 x 0.9 이어도 h2 는 700 그대로."""
    gw = FakeGateway().start()
    gw.add_ecblue(2, analog_rpm=0, h4=0x0101)
    gw.ecb[2]["gain"] = 0.9
    try:
        p = _plant(tmp_path)
        h = p.houses["H1R1"]
        h.add_motor(2, MotorType.OLD_CTRL, True, ip=gw.host, port=gw.port, set_rpm=700, ctrl_mode=CTRL_MODE_MANUAL)
        key = f"2_2@{gw.host}:{gw.port}"
        p.start_line("H1R1")
        assert _wait(lambda: gw.ecb[2]["h"][2] == 700 and h.get_motor(key).rpm == 630)
        time.sleep(0.8)
        h2s = [v for u, reg, v in gw_writes(gw) if u == 2 and reg == modbus.ECB_H_SPEED]
        assert h2s == [700] and h.get_motor(key).speed_note == ""
        h.service_stop(join=True)
    finally:
        gw.stop()


def gw_writes(gw):
    """시뮬레이터가 받은 ECblue 쓰기 (FC06) 목록 (uid, reg, value)."""
    out = []
    for req in list(gw.requests):
        if len(req) >= 12 and req[7] == modbus.FC_WRITE_SINGLE:
            out.append((req[6], req[8] * 256 + req[9], req[10] * 256 + req[11]))
    return out


# ---------------------------------------------------------------- 7 30초에 한 번 점검, 설정을 바꾸면 바로
def test_speed_is_checked_once_per_interval(tmp_path, fast, monkeypatch):
    monkeypatch.setattr(C, "CHECK_INTERVAL", 1.0)
    gw = FakeGateway().start()
    gw.add_old(2, 770)
    gw.add_old(4, 760)
    try:
        p = _plant(tmp_path, monitoring=True)
        _zone(p, gw)
        h = p.houses["H1R1"]
        h.add_motor(2, MotorType.OLD_MOTOR, True)
        h.add_motor(4, MotorType.OLD_MOTOR, True)
        p.start_line("H1R1")
        time.sleep(2.5)                                             # 0초, 1초, 2초 = 점검 3번
        reads = [r for r in list(gw.requests) if r[7] == modbus.FC_READ_INPUT and r[6] in (2, 4)]
        assert 4 <= len(reads) <= 8                                 # 모터 2대 x 점검 2~4번 (예전: 0.3초마다)
        assert h.get_motor("0_2").status == MotorStatus.OK
        h.service_stop(join=True)
    finally:
        gw.stop()


def test_setting_change_is_applied_without_waiting(tmp_path, fast, monkeypatch):
    monkeypatch.setattr(C, "CHECK_INTERVAL", 30)                    # 실제 주기
    gw = FakeGateway().start()
    gw.add_new(5)
    try:
        p = _plant(tmp_path)
        _zone(p, gw)
        h = p.houses["H1R1"]
        h.add_motor(5, MotorType.NEW_MOTOR, True, set_rpm=800)
        p.start_line("H1R1")
        assert _wait(lambda: _rpm_writes(gw, 5) == [800], timeout=3)      # 시작하면 바로 첫 점검
        t0 = time.time()
        h.mod_motor("1_5", True, set_rpm=900)
        assert _wait(lambda: _rpm_writes(gw, 5) == [800, 900], timeout=3)  # 30초를 기다리지 않음
        assert time.time() - t0 < 3
        h.service_stop(join=True)
    finally:
        gw.stop()


def test_switching_to_control_mode_sends_at_once(tmp_path, fast, monkeypatch):
    monkeypatch.setattr(C, "CHECK_INTERVAL", 30)
    gw = FakeGateway().start()
    gw.add_new(5)
    try:
        p = _plant(tmp_path, monitoring=True)
        _zone(p, gw)
        h = p.houses["H1R1"]
        h.add_motor(5, MotorType.NEW_MOTOR, True, set_rpm=800)
        p.start_line("H1R1")
        assert _wait(lambda: h.get_motor("1_5").status == MotorStatus.OK, timeout=3)
        assert _rpm_writes(gw, 5) == []                             # 모니터링 모드: 쓰지 않음
        p.set_monitoring(False)
        assert _wait(lambda: _rpm_writes(gw, 5) == [800], timeout=3)
        h.service_stop(join=True)
    finally:
        gw.stop()


# ---------------------------------------------------------------- 2 확인 창 키보드, 3 행 음영 (화면)
@pytest.fixture
def shown_root():
    tk = pytest.importorskip("tkinter")
    try:
        r = tk.Tk()
    except tk.TclError:
        pytest.skip("디스플레이 없음")
    r.geometry("1000x560+300+200")
    r.update()
    yield r
    r.destroy()


@pytest.mark.parametrize("key,expected", [
    ("y", True), ("Y", True), ("space", True), ("Return", True),
    # 숫자패드 Enter: Windows 의 Tk 는 Return 으로 전달하므로(위 Return 으로 확인) X11 에서만 따로 확인
    pytest.param("KP_Enter", True, marks=pytest.mark.skipif(sys.platform.startswith("win"),
                                                            reason="Windows 는 숫자패드 Enter 도 Return")),
    ("n", False), ("Escape", False)])
def test_yes_no_keys(shown_root, key, expected):
    from motor_monitor.ui import dialogs, msgbox
    seen = {}

    def press():
        m = [w for w in shown_root.winfo_children() if isinstance(w, dialogs.MessageDialog)][-1]
        seen["hint"] = m.lbl_keys.cget("text")
        m.focus_force()
        m.update()
        m.event_generate(f"<KeyPress-{key}>")

        def give_up():                       # 키가 먹지 않으면 시험이 멈추지 않고 실패하도록 닫음
            if m.winfo_exists():
                seen["timeout"] = True
                m.destroy()
        shown_root.after(2000, give_up)
    shown_root.after(300, press)
    answer = msgbox.ask_yes_no("확인", "진행할까요?", parent=shown_root)
    assert not seen.get("timeout") and answer is expected
    assert seen["hint"] == "Enter·Space·Y = 예   Esc·N = 아니오"


def test_yes_no_korean_keys_and_ok_dialog(shown_root):
    from motor_monitor.ui import dialogs
    d = dialogs.MessageDialog(shown_root, "확인", "진행할까요?", "question", ("예", "아니오"))
    d._on_key(SimpleNamespace(char="ㅛ", keysym="Hangul_YO"))          # 한글 입력 상태의 Y
    assert d.result == 0
    d = dialogs.MessageDialog(shown_root, "확인", "진행할까요?", "question", ("예", "아니오"))
    d._on_key(SimpleNamespace(char="ㅜ", keysym="Hangul_U"))           # 한글 입력 상태의 N
    assert d.result == 1
    d = dialogs.MessageDialog(shown_root, "오류", "알림", "error", ("확인",))
    assert d.lbl_keys.cget("text") == "Enter·Space·Y = 확인"
    d._on_key(SimpleNamespace(char="n", keysym="n"))                  # 확인 창에서 N 은 무시
    assert d.result is None and d.winfo_exists()
    d._key_default()
    assert d.result == 0


def test_problem_rows_are_shaded(shown_root):
    import tkinter as tk
    from motor_monitor.ui import theme as T
    from motor_monitor.ui.widgets import MotorListView
    ok = Motor(1, MotorType.NEW_MOTOR, True, status=MotorStatus.OK, rpm=800)
    comm = Motor(2, MotorType.NEW_MOTOR, True, status=MotorStatus.OK, had_err=True, err_note="192.168.0.4 접속 실패")
    old = Motor(3, MotorType.OLD_MOTOR, True, status=MotorStatus.ERR)
    slow = Motor(4, MotorType.NEW_MOTOR, True, status=MotorStatus.OK, rpm=700, target_rpm=800, cmd_rpm=824,
                 speed_note="설정 800 RPM 보다 느림")
    off = Motor(5, MotorType.NEW_MOTOR, False, status=MotorStatus.NOTUSE)
    frame = tk.Frame(shown_root)
    frame.pack(fill="both", expand=True)
    lv = MotorListView(frame, T.Images(shown_root), on_header_click=lambda k: None, on_double_click=lambda k: None)
    lv.pack(fill="both", expand=True)
    shown_root.update()
    lv.set_rows([ok, comm, old, slow, off])
    fills = {lv.canvas.gettags(i)[1]: lv.canvas.itemcget(i, "fill") for i in lv.canvas.find_withtag("rowbg")}
    # 2.7.0: 작동 안 하는 팬(통신 에러·오래 응답 없음)은 붉게, 속도 미달은 붉은 음영
    assert fills == {"row1": T.LIST_DEAD_BG, "row2": T.LIST_DEAD_BG, "row3": T.LIST_PROBLEM_BG}
    assert MotorListView.row_fill(comm, True, False) == T.LIST_DEAD_SELECTED
    assert MotorListView.row_fill(comm, False, True) == T.LIST_DEAD_HOVER
    assert MotorListView.row_fill(slow, True, False) == T.LIST_PROBLEM_SELECTED
    assert MotorListView.row_fill(ok, True, False) == T.LIST_SELECTED and MotorListView.row_fill(ok, False, False) is None
    icon, tip = MotorListView.status_icon(slow)
    assert icon == "bad_haderr" and tip.startswith("속도 미달\n설정 800 RPM 보다 느림")
    assert "설정 800 · 지정 824 · 실제 700 RPM" in tip
    assert MotorListView.status_icon(ok) == ("good", "정상")
    ok.target_rpm, ok.cmd_rpm = 800, 800
    assert MotorListView.status_icon(ok)[1] == "정상\n설정 800 · 지정 800 · 실제 800 RPM (오차 1% 이내)"


# ---------------------------------------------------------------- 추가: 모터 최고속도(h8) 기준 %, 속도 보낼 때 붉은 표시
def test_ctrl_motor_reads_max_speed_and_shows_percent(tmp_path, fast):
    """ECblue 최고속도(h8) 600 인데 설정 700: 설정 700 을 그대로 보내고(모터가 600 으로 제한) 알림.
    최고속도 대비 % 를 보여줌."""
    gw = FakeGateway().start()
    gw.add_ecblue(2, analog_rpm=0, h4=0x0101)
    gw.ecb[2]["h"][8] = 600
    try:
        p = _plant(tmp_path)
        h = p.houses["H1R1"]
        h.add_motor(2, MotorType.OLD_CTRL, True, ip=gw.host, port=gw.port, set_rpm=700)
        key = f"2_2@{gw.host}:{gw.port}"
        p.start_line("H1R1")
        # 알림과 h2 쓰기는 같은 점검 안에서 차례로 일어나므로 둘 다 될 때까지 기다림 (통신이 느린 PC 에서도)
        assert _wait(lambda: gw.ecb[2]["h"][2] == 700 and "최고속도(h8) 600" in h.get_motor(key).speed_note)
        m = h.get_motor(key)
        assert m.max_rpm == 600 and gw.ecb_speed(2) == 600 and m.has_problem
        assert any("최고속도(h8) 600" in e.message for e in p.errors.recent())
        from motor_monitor.ui.widgets import MotorListView
        assert "모터 최고속도(h8) 600 RPM: 설정 700 RPM = 최고속도의 116.7%" in MotorListView.type_icon(m)[1]
        h.mod_motor(key, True, set_rpm=450)                         # 최고속도 안: 알림 해제
        assert _wait(lambda: gw.ecb[2]["h"][2] == 450 and h.get_motor(key).speed_note == "")
        assert "설정 450 RPM = 최고속도의 75%" in MotorListView.type_icon(h.get_motor(key))[1]
        h.service_stop(join=True)
    finally:
        gw.stop()


def test_max_speed_alert_only_in_control_mode(tmp_path, fast):
    """모니터링 모드: h8 을 읽어 % 는 보여 주지만, 속도를 보내지 않으므로 '최고속도로 운전' 알림은 판단하지 않음.
    제어 모드로 바꾸면 700 을 그대로 보내고 알림 (2.5.0 과 같음)."""
    gw = FakeGateway().start()
    gw.add_ecblue(2, analog_rpm=0, h4=0x0101)
    gw.ecb[2]["h"][8] = 600
    try:
        p = _plant(tmp_path, monitoring=True)
        h = p.houses["H1R1"]
        h.add_motor(2, MotorType.OLD_CTRL, True, ip=gw.host, port=gw.port, set_rpm=700)
        key = f"2_2@{gw.host}:{gw.port}"
        gw.ecb[2]["h"][5], gw.ecb[2]["h"][17] = 700, (240 << 8) | 2      # 자동 운전은 이미 켜져 있음 (쓰기 없음)
        p.start_line("H1R1")
        assert _wait(lambda: h.get_motor(key).max_rpm == 600 and h.get_motor(key).target_rpm == 700)
        time.sleep(0.5)                                             # 점검 여러 번
        assert h.get_motor(key).speed_note == ""
        assert not any("최고속도(h8)" in e.message for e in p.errors.recent())
        assert gw_writes(gw) == []                                  # 모니터링 모드: 쓰지 않음
        p.set_monitoring(False)
        assert _wait(lambda: gw.ecb[2]["h"][2] == 700 and "최고속도(h8) 600" in h.get_motor(key).speed_note)
        h.service_stop(join=True)
    finally:
        gw.stop()


def test_speed_send_marks_motor(tmp_path, fast):
    gw = FakeGateway().start()
    gw.add_new(5)
    try:
        p = _plant(tmp_path)
        _zone(p, gw)
        h = p.houses["H1R1"]
        h.add_motor(5, MotorType.NEW_MOTOR, True, set_rpm=800)
        assert h.get_motor("1_5").sent_at is None
        p.start_line("H1R1")
        assert _wait(lambda: h.get_motor("1_5").sent_at is not None)      # 속도(0x16)를 보냄
        first = h.get_motor("1_5").sent_at
        time.sleep(0.5)
        assert h.get_motor("1_5").sent_at == first                       # 같은 값 -> 다시 보내지 않음, 붉은 표시 없음
        h.service_stop(join=True)
    finally:
        gw.stop()


def _row_fills(lv):
    return {lv.canvas.gettags(i)[1]: lv.canvas.itemcget(i, "fill") for i in lv.canvas.find_withtag("rowbg")}


def test_sent_motor_icon_and_row_turn_red_for_one_second(shown_root):
    """2.6.0: 속도 변경을 보내면 깜빡이지 않고 1초 동안 붉은 팬 그림 + 붉은 행 바탕, 그 뒤 원래대로."""
    import tkinter as tk
    from motor_monitor.ui import theme as T
    from motor_monitor.ui.widgets import MotorListView
    frame = tk.Frame(shown_root)
    frame.pack(fill="both", expand=True)
    lv = MotorListView(frame, T.Images(shown_root), on_header_click=lambda k: None, on_double_click=lambda k: None)
    lv.pack(fill="both", expand=True)
    shown_root.update()
    now = [100.0]
    lv._clock = lambda: now[0]
    m = Motor(5, MotorType.NEW_MOTOR, True, status=MotorStatus.OK, rpm=800, sent_at=time.monotonic())
    other = Motor(6, MotorType.NEW_MOTOR, True, status=MotorStatus.OK, rpm=800)
    lv.set_rows([m, other])                                           # 속도를 보낸 모터: 붉게 시작
    for t in (0.0, 0.3, 0.6, 0.95):                                   # 1초 동안 계속 붉게 (깜빡임 없음)
        now[0] = 100.0 + t
        lv._redraw()
        assert lv.drawn_icons == ["newmotor_red", "newmotor"]         # 다른 모터는 그대로
        assert _row_fills(lv) == {"row0": T.LIST_SENT_BG}
    now[0] = 101.05                                                   # 1초 뒤 원래대로
    lv._redraw()
    assert lv.drawn_icons == ["newmotor", "newmotor"] and _row_fills(lv) == {}
    lv.set_rows([m, other])                                           # 같은 송신은 다시 붉게 하지 않음
    assert lv.drawn_icons[0] == "newmotor"
    for name in ("oldmotor_red", "newmotor_red", "newmotor_limit_red", "oldmotor_ctrl_red"):
        assert lv.images.get(name, 20) is not None                  # 붉은 그림 파일
    # 문제 행(음영)이어도 보낸 1초 동안은 붉은 행, 그 뒤 문제 음영으로 돌아옴
    bad = Motor(8, MotorType.OLD_CTRL, True, status=MotorStatus.OK, rpm=500, had_err=True, err_note="제어 문제",
                ctrl_note="제어 문제", sent_at=time.monotonic())
    now[0] = 200.0
    lv.set_rows([bad])
    assert lv.drawn_icons == ["oldmotor_ctrl_red"] and _row_fills(lv) == {"row0": T.LIST_SENT_BG}
    now[0] = 201.2
    lv._redraw()
    assert lv.drawn_icons == ["oldmotor_ctrl"] and _row_fills(lv) == {"row0": T.LIST_PROBLEM_BG}
    # 시작 시각이 지금보다 뒤인 표시(시계가 바뀜)는 붉게 그리지 않고 바로 지움 -> 다시 그리기 예약이 남지 않음.
    # (Windows 의 time.monotonic 은 부팅 후 경과 시간이라, 막 켠 PC 에서는 위의 가짜 시각 200 보다 작을 수 있음)
    lv.set_rows([bad, Motor(9, MotorType.NEW_MOTOR, True, status=MotorStatus.OK, sent_at=time.monotonic())])
    assert lv._sent_job is not None                                   # 새로 보낸 9번: 1초 뒤 다시 그리기 예약
    now[0] = 150.0
    lv._schedule_sent()
    assert not lv._sent_start and lv._sent_job is None
    lv._redraw()
    assert lv.drawn_icons == ["oldmotor_ctrl", "newmotor"]
    # 실제 시계로 1초 동안 붉었다가 저절로 원래대로 돌아옴
    lv._clock = time.monotonic
    m2 = Motor(7, MotorType.NEW_MOTOR, True, status=MotorStatus.OK, rpm=800, sent_at=time.monotonic())
    lv.set_rows([m2])
    shown_root.update()
    assert lv.drawn_icons == ["newmotor_red"] and _row_fills(lv) == {"row0": T.LIST_SENT_BG}
    end = time.time() + 1.5
    while time.time() < end:
        shown_root.update()
        time.sleep(0.02)
    assert lv.drawn_icons == ["newmotor"] and _row_fills(lv) == {} and lv._sent_job is None


# ---------------------------------------------------------------- 2.7.1 지정값을 따르지 않는 신규모터에 0x16 다시 쓰기
def test_new_speed_off_rule():
    from motor_monitor.house import new_speed_off
    assert new_speed_off(448, 770)                       # 현장: 770 인데 450 근처
    assert not new_speed_off(676, 770)                   # 모터가 낼 수 있는 만큼 (12% 차이)
    assert not new_speed_off(720, 800)                   # 10% 느린 팬
    assert new_speed_off(442, 0)                         # 지정 0 인데 돎
    assert not new_speed_off(40, 0) and not new_speed_off(130, 100)   # 50 RPM 이하 차이는 무시


def test_stuck_new_motor_gets_setting_again(tmp_path, fast):
    """0x16 에 이미 770 이 있는데 450 으로 도는 모터: 점검 3번 이어지면 0x16 만 다시 씀(0x13/0x14 는 안 씀)."""
    gw = FakeGateway().start()
    gw.add_new(5, automanual=1, startstop=1, rpm=770)
    gw.new_stuck[5] = 450
    try:
        p = _plant(tmp_path)
        _zone(p, gw)
        h = p.houses["H1R1"]
        h.add_motor(5, MotorType.NEW_MOTOR, True, set_rpm=770)
        p.start_line("H1R1")
        assert _wait(lambda: _rpm_writes(gw, 5) == [770])
        assert _wait(lambda: h.get_motor("1_5").rpm == 770)
        time.sleep(0.8)                                                    # 따라가면 더 보내지 않음
        assert _rpm_writes(gw, 5) == [770]
        assert [w for w in gw.writes if w[1] != modbus.NEW_REG_RPM] == []   # 수동·동작은 다시 쓰지 않음
        assert h.get_motor("1_5").resends == 0
        h.service_stop(join=True)
    finally:
        gw.stop()


def test_stuck_new_motor_waits_rounds_and_not_in_monitoring(tmp_path, fast, monkeypatch):
    monkeypatch.setattr(C, "CHECK_INTERVAL", 0.5)
    gw = FakeGateway().start()
    gw.add_new(5, automanual=1, startstop=1, rpm=770)
    gw.new_stuck[5] = 450
    try:
        p = _plant(tmp_path, monitoring=True)
        _zone(p, gw)
        h = p.houses["H1R1"]
        h.add_motor(5, MotorType.NEW_MOTOR, True, set_rpm=770)
        p.start_line("H1R1")
        time.sleep(2.2)
        assert _rpm_writes(gw, 5) == []                                    # 모니터링: 쓰지 않음
        h.service_stop(join=True)
        p2 = _plant(tmp_path)
        _zone(p2, gw)
        h2 = p2.houses["H1R1"]
        h2.add_motor(5, MotorType.NEW_MOTOR, True, set_rpm=770)
        t0 = time.time()
        p2.start_line("H1R1")
        assert _wait(lambda: _rpm_writes(gw, 5) == [770])
        assert time.time() - t0 >= 0.9                                     # 첫 점검 + 0.5초 x 2 뒤 (3번째 점검)
        h2.service_stop(join=True)
    finally:
        gw.stop()
