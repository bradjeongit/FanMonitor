"""신규모터 점검 도구 - 신규모터가 보낸 속도를 따르는지 현장에서 확인.

1단계 (읽기만, 기본):  python tools\\new_motor_check.py --ip 172.27.0.115 --ids 1-11
   모터마다 자동/수동(0x13), 동작/정지(0x14), 설정 RPM(0x16), 실제 RPM(0x05) 을 읽어 표로 보여 줌. 쓰기 없음.
2단계 (쓰기 시험):     python tools\\new_motor_check.py --ip 172.27.0.115 --ids 5 --rpm 770 --write --seconds 90
   수동(0x13=1)·동작(0x14=1)·설정 RPM(0x16) 을 한 번 쓰고, 응답(정상 / 예외)을 보여 준 뒤
   5초마다 0x16·0x05 를 다시 읽어
     - 0x16 이 쓴 값에서 바뀌면  -> 다른 장치·프로그램이 같은 모터에 쓰고 있음
     - 0x16 은 그대로인데 실제가 따라가지 않으면 -> 모터 쪽(자동 운전·최고속도 등) 문제
   를 판정. 운영 프로그램(BLDC_MOTOR_MONITOR)은 꺼 두고 실행하세요 (같이 쓰면 판정이 흐려짐).
3단계 (읽기 기록):     python tools\\new_motor_check.py --ip 172.27.0.115 --ids 1-11 --watch 20
   쓰기 없이 20분 동안 --interval(기본 5초)마다 레지스터 전체(1페이지 0x00~0x08, 2페이지 0x13~0x19)를 읽어
   logs\\new_motor_watch_날짜_시각.csv 에 한 줄씩 기록. 0x05(실제 RPM) 말고 다른 레지스터 값이 바뀌거나,
   실제 RPM 이 0 이 되거나 직전보다 30% 넘게 떨어지면 화면에 바로 보여 줌. 끝나면 모터별 요약.
   운영 프로그램과 함께 켜 두어도 됨 (읽기만 하므로 제어에 영향 없음, 통신장치 접속이 하나 늘어남).
결과는 화면과 logs\\new_motor_check_날짜_시각.txt 에 남김. PORT 는 502.
쓰기 시험은 수동(0x13)·동작(0x14)이 이미 1 이면 다시 쓰지 않음 (운영 프로그램과 같음 - 같은 값을 다시 쓰면
모터가 기동을 처음부터 다시 함, 2026-12-15 현장 시험에서 확인).
"""
from __future__ import annotations

import argparse
import csv
import datetime
import os
import socket
import sys
import time
from typing import List, Optional, Tuple

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, BASE)
from motor_monitor import modbus  # noqa: E402

PORT = 502
TIMEOUT = 2.0
GAP = 0.1


class Link:
    def __init__(self, ip: str, port: int) -> None:
        self.sock = socket.create_connection((ip, port), timeout=3.0)
        self.sock.settimeout(TIMEOUT)
        self.tid = 0

    def request(self, build, *args) -> Tuple[Optional[modbus.Response], str]:
        self.tid = (self.tid + 1) % 10000
        self.sock.sendall(build(self.tid, *args))
        splitter = modbus.FrameSplitter()
        end = time.monotonic() + TIMEOUT
        while time.monotonic() < end:
            try:
                data = self.sock.recv(513)
            except socket.timeout:
                break
            if not data:
                raise OSError("통신장치가 연결을 끊음")
            for f in splitter.feed(data):
                r = modbus.parse_response(f)
                if r is not None and r.tid == self.tid:
                    time.sleep(GAP)
                    if r.exception is not None:
                        return r, f"예외 응답 {r.exception}"
                    return r, "정상"
        time.sleep(GAP)
        return None, "응답 없음"


def parse_ids(text: str) -> List[int]:
    out: List[int] = []
    for part in text.replace(",", " ").split():
        if "-" in part:
            a, b = part.split("-", 1)
            out.extend(range(int(a), int(b) + 1))
        else:
            out.append(int(part))
    return out


def read_state(link: Link, uid: int) -> dict:
    """{'am': 0x13, 'ss': 0x14, 'set': 0x16, 'act': 0x05, 'err': 문구}"""
    d = {"am": None, "ss": None, "set": None, "act": None, "err": ""}
    r, st = link.request(modbus.build_read_holding, uid, modbus.NEW_READ_START, modbus.NEW_READ_COUNT)
    if r is not None and r.exception is None and len(r.values) >= 4:
        d["am"], d["ss"], d["set"] = r.values[0], r.values[1], r.values[3]
    else:
        d["err"] = f"2페이지 {st}"
    r, st = link.request(modbus.build_read_holding, uid, modbus.NEW_PAGE1_START, modbus.NEW_PAGE1_COUNT)
    if r is not None and r.exception is None and len(r.values) > modbus.NEW_REG_ACTUAL_RPM:
        d["act"] = r.values[modbus.NEW_REG_ACTUAL_RPM]
    else:
        d["err"] = (d["err"] + " / " if d["err"] else "") + f"1페이지 {st}"
    return d


def fmt(v) -> str:
    return "-" if v is None else str(v)


PAGE1 = [f"0x{a:02X}" for a in range(modbus.NEW_PAGE1_START, modbus.NEW_PAGE1_START + modbus.NEW_PAGE1_COUNT)]
PAGE2 = [f"0x{a:02X}" for a in range(modbus.NEW_READ_START, modbus.NEW_READ_START + modbus.NEW_READ_COUNT)]
ACT = f"0x{modbus.NEW_REG_ACTUAL_RPM:02X}"
DROP_PCT = 30          # 실제 RPM 이 직전보다 이만큼(%) 넘게 떨어지면 표시


def read_all_regs(link: Link, uid: int) -> Tuple[dict, str]:
    """레지스터 전체 {'0x00': 값, ...} (못 읽은 묶음은 None), 오류 문구."""
    regs: dict = {k: None for k in PAGE1 + PAGE2}
    err = []
    for start, count, names, label in ((modbus.NEW_PAGE1_START, modbus.NEW_PAGE1_COUNT, PAGE1, "1페이지"),
                                       (modbus.NEW_READ_START, modbus.NEW_READ_COUNT, PAGE2, "2페이지")):
        r, st = link.request(modbus.build_read_holding, uid, start, count)
        if r is not None and r.exception is None and len(r.values) == count:
            regs.update(dict(zip(names, r.values)))
        else:
            err.append(f"{label} {st}")
    return regs, " / ".join(err)


def watch(link: Link, ids: List[int], minutes: float, interval: float, say, csv_path: Optional[str]) -> None:
    """쓰기 없이 레지스터 전체를 주기적으로 읽어 CSV 기록 + 변화 표시 + 요약."""
    say(f"읽기 기록: {minutes:g}분 동안 {interval:g}초마다 ID {ids} 의 레지스터 전체 (쓰기 없음)")
    f = open(csv_path, "w", newline="", encoding="utf-8-sig") if csv_path else None  # noqa: SIM115
    w = csv.writer(f) if f else None
    if w:
        w.writerow(["시각", "경과초", "ID"] + PAGE1 + PAGE2 + ["오류"])
        say(f"CSV: {csv_path}")
    prev: dict = {}
    stats = {u: {"n": 0, "err": 0, "acts": [], "zero": 0, "drops": 0, "changes": {}} for u in ids}
    t0 = time.monotonic()
    end = t0 + minutes * 60
    try:
        while True:
            tick = time.monotonic()
            now = datetime.datetime.now()
            el = tick - t0
            line = []
            for uid in ids:
                regs, err = read_all_regs(link, uid)
                st = stats[uid]
                st["n"] += 1
                if w:
                    w.writerow([f"{now:%Y-%m-%d %H:%M:%S}", f"{el:.0f}", uid]
                               + [fmt(regs[k]) for k in PAGE1 + PAGE2] + [err])
                if err:
                    st["err"] += 1
                    say(f"  {now:%H:%M:%S} ID{uid}: 읽기 실패 ({err})")
                act = regs[ACT]
                line.append(f"{uid}:{fmt(act)}")
                if act is not None:
                    st["acts"].append(act)
                p = prev.get(uid)
                if p is not None:
                    for k in PAGE1 + PAGE2:
                        if k == ACT or regs[k] is None or p[k] is None or regs[k] == p[k]:
                            continue
                        st["changes"][k] = st["changes"].get(k, 0) + 1
                        say(f"  {now:%H:%M:%S} ID{uid} {k}: {p[k]} -> {regs[k]}  (실제 {fmt(act)} RPM)")
                    pa = p[ACT]
                    if act is not None and pa is not None:
                        if act == 0 and pa > 0:
                            st["zero"] += 1
                            say(f"  {now:%H:%M:%S} ID{uid} 실제 RPM {pa} -> 0 (멈춤)")
                        elif pa > 50 and act < pa * (100 - DROP_PCT) / 100:
                            st["drops"] += 1
                            say(f"  {now:%H:%M:%S} ID{uid} 실제 RPM {pa} -> {act} (급감)")
                prev[uid] = regs
            say(f"  {now:%H:%M:%S} 실제 RPM  " + "  ".join(line))
            if f:
                f.flush()
            if time.monotonic() >= end:
                break
            time.sleep(max(0.0, interval - (time.monotonic() - tick)))
    except KeyboardInterrupt:
        say("  (Ctrl+C 로 멈춤)")
    finally:
        if f:
            f.close()
    say("")
    say("요약 (ID | 읽은 횟수 | 실제 RPM 최소~최대, 평균 | 0 으로 멈춤 | 급감 | 바뀐 레지스터)")
    for uid in ids:
        st = stats[uid]
        a = st["acts"]
        rng = f"{min(a)}~{max(a)}, 평균 {sum(a) / len(a):.0f}" if a else "-"
        ch = ", ".join(f"{k} {n}번" for k, n in sorted(st["changes"].items())) or "없음"
        fail = f" (실패 {st['err']})" if st["err"] else ""
        say(f"  ID {uid} | {st['n']}{fail} | {rng} | {st['zero']} | {st['drops']} | {ch}")


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="신규모터 점검 (읽기 / 쓰기 시험)")
    ap.add_argument("--ip", required=True)
    ap.add_argument("--ids", required=True, help="예: 1-11 또는 5 또는 1,3,5")
    ap.add_argument("--port", type=int, default=PORT)
    ap.add_argument("--rpm", type=int, default=770, help="쓰기 시험에서 보낼 설정 RPM (0~1100)")
    ap.add_argument("--write", action="store_true", help="수동·동작·설정 RPM 을 한 번 써 봄")
    ap.add_argument("--seconds", type=int, default=90, help="쓰기 뒤 지켜볼 시간 (초)")
    ap.add_argument("--interval", type=float, default=5.0, help="지켜볼 때 읽기 간격 (초)")
    ap.add_argument("--watch", type=float, default=0, metavar="분",
                    help="쓰기 없이 이 시간(분) 동안 레지스터 전체를 읽어 CSV 로 기록")
    ap.add_argument("--no-log", action="store_true")
    args = ap.parse_args(argv)
    if args.watch and args.write:
        print("--watch 와 --write 는 함께 쓸 수 없습니다")
        return 2
    if not 0 <= args.rpm <= 1100:
        print("--rpm 은 0~1100")
        return 2
    ids = parse_ids(args.ids)
    lines: List[str] = []

    def say(s: str = "") -> None:
        print(s)
        lines.append(s)

    say(f"신규모터 점검 {datetime.datetime.now():%Y-%m-%d %H:%M:%S}  {args.ip}:{args.port}  ID {ids}")
    try:
        link = Link(args.ip, args.port)
    except OSError as e:
        say(f"TCP 접속 실패: {e}")
        return 1
    say("TCP 접속 성공")
    say("")
    say(" ID | 자동/수동 0x13 | 동작 0x14 | 설정 0x16 | 실제 0x05 | 비고")
    before = {}
    for uid in ids:
        d = read_state(link, uid)
        before[uid] = d
        am = {0: "0 자동", 1: "1 수동"}.get(d["am"], fmt(d["am"]))
        ss = {0: "0 정지", 1: "1 동작"}.get(d["ss"], fmt(d["ss"]))
        say(f"{uid:>3} | {am:>13} | {ss:>9} | {fmt(d['set']):>9} | {fmt(d['act']):>9} | {d['err']}")

    if args.watch > 0:
        say("")
        csv_path = None if args.no_log else _log_path("new_motor_watch", "csv")
        watch(link, ids, args.watch, args.interval, say, csv_path)
        _save(lines, args.no_log)
        return 0

    if not args.write:
        say("")
        say("읽기만 했습니다 (쓰기 없음). 쓰기 시험: --write --rpm 770 --seconds 90 를 붙여 다시 실행")
        _save(lines, args.no_log)
        return 0

    say("")
    say(f"쓰기 시험: 수동(0x13=1) · 동작(0x14=1) (이미 1 이면 쓰지 않음) · 설정 RPM(0x16={args.rpm})")
    wrote = {}
    for uid in ids:
        res = []
        ok_all = True
        b = before[uid]
        for reg, val in ((modbus.NEW_REG_AUTOMANUAL, 1), (modbus.NEW_REG_STARTSTOP, 1), (modbus.NEW_REG_RPM, args.rpm)):
            if (reg == modbus.NEW_REG_AUTOMANUAL and b["am"] == 1) or (reg == modbus.NEW_REG_STARTSTOP and b["ss"] == 1):
                res.append(f"0x{reg:02X} 이미 1 (안 씀)")
                continue
            r, st = link.request(modbus.build_new_write_single, uid, reg, val)
            echo_ok = r is not None and r.exception is None and r.values == [reg, val]
            ok_all = ok_all and echo_ok
            res.append(f"0x{reg:02X}={val} {'정상' if echo_ok else st}")
        wrote[uid] = ok_all
        say(f"  ID {uid}: " + ", ".join(res))

    say("")
    say(f"{args.seconds}초 동안 {args.interval:g}초마다 설정(0x16)·실제(0x05) 확인")
    hist = {uid: [] for uid in ids}
    t0 = time.monotonic()
    while True:
        el = time.monotonic() - t0
        row = []
        for uid in ids:
            d = read_state(link, uid)
            hist[uid].append(d)
            row.append(f"ID{uid} 설정 {fmt(d['set'])} 실제 {fmt(d['act'])}" + (f" 수동{fmt(d['am'])}" if d["am"] != 1 else ""))
        say(f"  {el:5.0f}초 | " + " | ".join(row))
        if el >= args.seconds:
            break
        time.sleep(max(0.0, args.interval - (time.monotonic() - t0 - el)))

    say("")
    say("판정")
    for uid in ids:
        h = [d for d in hist[uid] if d["set"] is not None]
        acts = [d["act"] for d in hist[uid] if d["act"] is not None]
        last_act = acts[-1] if acts else None
        changed = [d["set"] for d in h if d["set"] != args.rpm]
        am_back = any(d["am"] not in (None, 1) for d in hist[uid])
        if not wrote[uid]:
            verdict = "쓰기 응답이 정상이 아님 -> 통신장치·모터가 쓰기를 받지 않음 (위 쓰기 결과 확인)"
        elif not h:
            verdict = "읽기 응답 없음"
        elif changed or am_back:
            vals = sorted(set(changed))
            verdict = (f"설정(0x16)이 {args.rpm} 에서 {vals} 로 바뀜" if changed else "수동(0x13)이 자동으로 바뀜")
            verdict += " -> 다른 장치·프로그램이 같은 모터에 쓰고 있음"
        elif last_act is not None and abs(last_act - args.rpm) <= max(15, args.rpm * 0.03):
            verdict = f"정상: 설정 {args.rpm} 유지, 실제 {last_act} RPM 으로 따라감"
        elif len(acts) >= 2 and abs(acts[-1] - acts[0]) > 10:
            verdict = f"설정 {args.rpm} 유지, 실제 {acts[0]} -> {last_act} RPM 으로 바뀌는 중 (시간을 늘려 다시 확인)"
        else:
            verdict = (f"설정 {args.rpm} 유지되는데 실제 {fmt(last_act)} RPM 에 머묾 "
                       "-> 모터 쪽 (최고속도 제한·자동 운전·인버터 설정) 확인 필요")
        say(f"  ID {uid}: {verdict}")
    say("")
    say("시험 전 설정 RPM: " + ", ".join(f"ID{u}={fmt(before[u]['set'])}" for u in ids)
        + "  (운영 프로그램을 다시 켜면 그 설정대로 맞춥니다)")
    _save(lines, args.no_log)
    return 0


def _log_path(prefix: str, ext: str) -> str:
    folder = os.path.join(BASE, "logs")
    os.makedirs(folder, exist_ok=True)
    return os.path.join(folder, f"{prefix}_{datetime.datetime.now():%Y%m%d_%H%M%S}.{ext}")


def _save(lines: List[str], no_log: bool) -> None:
    if no_log:
        return
    try:
        path = _log_path("new_motor_check", "txt")
        with open(path, "w", encoding="utf-8") as f:
            f.write("\n".join(lines) + "\n")
        print(f"\n결과 파일: {path}")
    except OSError as e:
        print(f"결과 파일 저장 실패: {e}")


if __name__ == "__main__":
    sys.exit(main())
