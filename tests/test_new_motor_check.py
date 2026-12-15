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
