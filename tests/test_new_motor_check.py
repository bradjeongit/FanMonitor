"""tools/new_motor_check.py (신규모터 점검): 읽기만 / 쓰기 시험 판정 3가지."""
import os
import sys
import threading

sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools"))
import new_motor_check as tool  # noqa: E402

from motor_monitor import modbus  # noqa: E402
from motor_monitor.simulator import FakeGateway  # noqa: E402


def test_read_only_writes_nothing(capsys):
    gw = FakeGateway().start()
    gw.add_new(5, automanual=1, startstop=1, rpm=440)
    try:
        assert tool.main(["--ip", gw.host, "--port", str(gw.port), "--ids", "5", "--no-log"]) == 0
        out = capsys.readouterr().out
        assert "  5 |" in out and "440" in out and "쓰기 없음" in out
        assert gw.writes == []
    finally:
        gw.stop()


def test_write_verdicts(capsys):
    gw = FakeGateway().start()
    gw.add_new(1, automanual=1, startstop=1, rpm=440)      # 따라감
    gw.add_new(5, automanual=1, startstop=1, rpm=440)      # 다른 프로그램이 440 으로 되돌림
    gw.add_new(7, automanual=1, startstop=1, rpm=440)      # 모터가 440 에서 막힘
    gw.new_max[7] = 440
    stop = threading.Event()

    def other():
        while not stop.wait(0.3):
            with gw._lock:
                gw.new_regs[5][modbus.NEW_REG_RPM] = 440
    threading.Thread(target=other, daemon=True).start()
    try:
        tool.GAP = 0.01
        assert tool.main(["--ip", gw.host, "--port", str(gw.port), "--ids", "1,5,7", "--write", "--rpm", "770",
                          "--seconds", "1", "--interval", "0.5", "--no-log"]) == 0
        out = capsys.readouterr().out
        assert "ID 1: 정상: 설정 770 유지, 실제 770 RPM 으로 따라감" in out
        assert "ID 5: 설정(0x16)이 770 에서 [440] 로 바뀜 -> 다른 장치·프로그램이 같은 모터에 쓰고 있음" in out
        assert "ID 7: 설정 770 유지되는데 실제 440 RPM 에 머묾" in out
    finally:
        stop.set()
        gw.stop()


def test_connect_failure_returns_1(capsys):
    assert tool.main(["--ip", "127.0.0.1", "--port", "1", "--ids", "1", "--no-log"]) == 1
    assert "TCP 접속 실패" in capsys.readouterr().out


def test_write_skips_manual_and_run_when_already_1(capsys):
    """수동·동작이 이미 1 이면 다시 쓰지 않음 (같은 값을 다시 쓰면 모터가 기동을 처음부터 다시 함)."""
    gw = FakeGateway().start()
    gw.add_new(1, automanual=1, startstop=1, rpm=440)
    gw.add_new(2, automanual=0, startstop=0, rpm=0)
    try:
        tool.GAP = 0.01
        tool.main(["--ip", gw.host, "--port", str(gw.port), "--ids", "1,2", "--write", "--rpm", "770",
                   "--seconds", "0", "--no-log"])
        assert sorted(gw.writes) == [(1, modbus.NEW_REG_RPM, 770), (2, modbus.NEW_REG_AUTOMANUAL, 1),
                                     (2, modbus.NEW_REG_STARTSTOP, 1), (2, modbus.NEW_REG_RPM, 770)]
        assert "0x13 이미 1 (안 씀)" in capsys.readouterr().out
    finally:
        gw.stop()


def test_watch_records_all_registers_without_writing(tmp_path, monkeypatch, capsys):
    gw = FakeGateway().start()
    gw.add_new(1, automanual=1, startstop=1, rpm=700)
    gw.add_new(5, automanual=1, startstop=1, rpm=600)
    stop = threading.Event()

    def change():                      # 시험 중 ID5 가 멈추고(0x14=0) 경보 레지스터 0x02 가 바뀜
        if not stop.wait(0.35):
            with gw._lock:
                gw.new_regs[5][modbus.NEW_REG_STARTSTOP] = 0
                gw.new_regs[5][0x02] = 8
    threading.Thread(target=change, daemon=True).start()
    monkeypatch.setattr(tool, "BASE", str(tmp_path))
    try:
        tool.GAP = 0.01
        assert tool.main(["--ip", gw.host, "--port", str(gw.port), "--ids", "1,5", "--watch", "0.015",
                          "--interval", "0.2"]) == 0
        out = capsys.readouterr().out
        assert gw.writes == []                                              # 쓰기 없음
        assert "ID5 0x02: 0 -> 8" in out and "ID5 0x14: 1 -> 0" in out
        assert "ID5 실제 RPM 600 -> 0 (멈춤)" in out
        csvs = list((tmp_path / "logs").glob("new_motor_watch_*.csv"))
        assert len(csvs) == 1
        rows = csvs[0].read_text(encoding="utf-8-sig").splitlines()
        assert rows[0].startswith("시각,경과초,ID,0x00,") and rows[0].endswith(",0x19,오류")
        assert len(rows) >= 5 and any(r.split(",")[2] == "5" and r.split(",")[8] == "0" for r in rows[1:])
        assert "ID 5 |" in out and "0x14 1번" in out
    finally:
        stop.set()
        gw.stop()


def test_watch_and_write_together_refused(capsys):
    assert tool.main(["--ip", "127.0.0.1", "--ids", "1", "--watch", "1", "--write"]) == 2
