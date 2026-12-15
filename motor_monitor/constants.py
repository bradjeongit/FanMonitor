"""프로그램 전역 상수.

기준: 운영 실행파일 BLDC_MOTOR_MONITOR.exe (M_Variables, C_HOUSE)
스펙시트(docs/SPEC_SHEET.md) '5. 동작 파라미터' 항목과 1:1 대응합니다.
"""
from enum import IntEnum

APP_TITLE = "BLDC MOTOR MONITOR"
CONFIG_FILE_NAME = "Config.dll"        # 3DES 로 암호화된 INI (운영 프로그램과 같은 파일)

# 구역 코드 목록: H1R1 = 1구역 ... H1R8 = 8구역 (구역마다 라인 1개)
HOUSE_LINES = ["H1R1", "H1R2", "H1R3", "H1R4", "H1R5", "H1R6", "H1R7", "H1R8"]

# 수동 RPM / 속도제한 RPM 최대값
MAX_RPM = 1100

# 모터 ID 허용 범위 (모터 추가 창) - 종류별
MOTOR_ID_MIN = 1
MOTOR_ID_MAX = 249              # 기존모터
NEW_MOTOR_ID_MAX = 30           # 신규모터

# ---- 타이밍(초) ----
STATUS_UPDATE_INTERVAL = 5      # 모터 상태 갱신 주기 (구역 제어 중일 때만)
NETWORK_UPDATE_INTERVAL = 5     # 통신상태 점 갱신 주기
NO_RESPONSE_WARN_SEC = 60       # 명령 전송 후 이 시간 동안 응답이 없으면 '이상기록'(빨간 !) 표시
MOTOR_TIMEOUT_SEC = 3600        # 마지막 응답 후 이 시간 이상 지나면 '이상' (운영 프로그램 값: 1시간)
CONNECT_CHECK_TIMEOUT = 1       # 접속 제한시간
RECONNECT_DELAY = 10            # 접속 실패 시 재시도 대기
SEND_INTERVAL = 0.3             # 명령 1건 전송 후 대기 (운영 프로그램 SEND_DELAY=300ms)
CYCLE_INTERVAL = 0.3            # 읽기 명령 적재 후 대기
ERROR_RETRY_DELAY = 1.0         # 송신 중 예외 발생 후 대기
RESTART_DELAY = 1.0             # 재시작 시 중지~시작 사이 대기
CMD_IDX_MAX = 9999              # 트랜잭션 번호 최대값(초과 시 0)

# ---- 팬 속도 점검 ----
CHECK_INTERVAL = 30             # 팬 속도 점검 주기(초): 모터마다 30초에 한 번 읽고, 목표와 다르면 목표를 보냄.
                                #   설정을 바꾸거나 제어 모드로 바꾸면 기다리지 않고 바로 한 번 점검
SPEED_RESEND_PCT = 20           # 신규모터: 모터가 가진 지정값(0x16)이 목표와 같은데 실제 속도가 목표와 이 % 넘게
SPEED_RESEND_MIN = 50           #   (그리고 이 RPM 넘게) 차이 나는 점검이 SPEED_RESEND_ROUNDS 번 이어지면 0x16 을 다시 씀.
SPEED_RESEND_ROUNDS = 3         #   현장(2026-12-15): 0x16=770 이 들어 있어도 약 450 으로 돌던 모터가 0x16 을 다시 쓰자
                                #   따라감. 지정값이 같으면 보내지 않던 방식으로는 풀리지 않음. 3번(약 90초)은 기동 중 가속 대기
SPEED_TOLERANCE_PCT = 1.0      # 화면 표시용: 실제 속도가 설정 속도의 이 % 이내면 '오차 1% 이내' 로 표시
                                #   (2.5.0 의 속도 보정·기억은 2.5.1 에서 삭제 - 목표 속도를 그대로 보냄)

# ---- 네트워크 ----
# Modbus TCP 포트. 모든 통신장치(게이트웨이)와 ECblue 모터가 502 를 쓰므로 고정합니다.
# 화면에서 입력하거나 보여주지 않으며, 설정 파일에 다른 값이 있어도 502 로 접속합니다.
MODBUS_PORT = 502
DEFAULT_PORT = MODBUS_PORT      # 예전 이름
DEFAULT_IP_PREFIX = "192.168.0."


class MotorType(IntEnum):
    OLD_MOTOR = 0   # 기존 모터 (RPM 을 읽어오는 모터)
    NEW_MOTOR = 1   # 신규 모터 (RPM 을 써넣는 모터)
    OLD_CTRL = 2    # 기존모터제어 (ECblue 기존 모터를 Modbus 로 직접 속도 지정, 모터마다 IP/ID)


class MotorStatus(IntEnum):
    OK = 0          # 정상
    ERR = 1         # 이상
    NOTUSE = 2      # 중지(사용안함)
    READY = 9       # 대기(제어 시작 후 아직 응답 없음)


MOTOR_TYPE_NAME = {MotorType.OLD_MOTOR: "기존모터", MotorType.NEW_MOTOR: "신규모터",
                   MotorType.OLD_CTRL: "기존모터제어"}

# 기존모터제어 모터 ID 범위 (기존모터와 같음)
CTRL_ID_MIN = 1
CTRL_ID_MAX = 249
# 제어모드(h4, 영구저장 NV - 쓰기 수명 1만 회) 설정 재시도 한도 (프로그램 실행 1회, 모터 1대당)
CTRL_MODE_WRITE_MAX_TRIES = 3

# ---- 통신 끊김 시 자동 운전 (기존모터·기존모터제어 ECblue, h17 통신 워치독 + h5 Set Intern1) ----
# 연결되면 한 번 확인해 꺼져 있으면 강제로 켬 (전체 모니터링 모드·모터별 모니터링만이어도).
# h17 = 시간(초, 상위 바이트, 최대 255) << 8 | 동작(2 = 통신 끊김 시 정속 운전 Set Intern1). 요청 5분은 255초를
# 넘어 설정할 수 없어 240초(4분)로 정함. 영구저장(NV) 레지스터라 꺼져 있을 때만 씀
WD_SECONDS = 240                # 이 시간 동안 통신(제어 신호)이 없으면
WD_MODE = 2                     # 정속 운전 (Set Intern1 = h5)
WD_SPEED = 700                  # 그 속도 (RPM)
WD_VALUE = (WD_SECONDS << 8) | WD_MODE
WD_MAX_TRIES = 3                # 확인·설정 시도 한도 (프로그램 실행 1회, 모터 1대당 - 30초마다 1번)

# 기존모터제어 속도 지정 방법
CTRL_MODE_MANUAL = "manual"     # 수동 지정: 운전속도(set_rpm)로 계속 운전
CTRL_MODE_REF = "ref"           # 구역 참조: 이 구역 신규모터가 따르는 값(구역설정의 RPM 제어 소스)을
                                #   최고속도 MAX_RPM 대비 % 로 바꿔 같은 비율로 운전 (100% = MAX_RPM)


def rpm_to_pct(rpm: float) -> float:
    """RPM -> 최고속도(MAX_RPM) 대비 % (0~100). 표시할 때는 pct_text 로 소수 1자리."""
    return max(0.0, min(float(rpm), float(MAX_RPM))) * 100.0 / MAX_RPM


def pct_to_rpm(pct: float) -> int:
    """% -> RPM (100% = MAX_RPM, 0~MAX_RPM). 미니 제어기와 같은 계산."""
    return max(0, min(MAX_RPM, round(MAX_RPM * pct / 100)))


def pct_text(pct: float) -> str:
    """70.0 -> '70%', 63.636 -> '63.6%'"""
    return f"{round(pct, 1):g}%"


# ---- 새 팬 기본 속도 (2.6.0: 신규모터는 수동 770 RPM, 기존모터제어는 수동 지정 70%) ----
DEFAULT_MANUAL_RPM = 770                          # 구역 RPM 제어 소스 기본값: 수동 770 RPM
                                                  #   (설정 파일에 값이 없는 구역, 구역설정 창의 수동 칸)
DEFAULT_CTRL_PCT = 70                             # 기존모터제어 추가 창 기본 운전속도: 수동 지정 70%
DEFAULT_CTRL_RPM = pct_to_rpm(DEFAULT_CTRL_PCT)   #   = 770 RPM (100% = MAX_RPM)


def speed_within(actual: int, target: int) -> bool:
    """실제 속도가 설정 속도의 SPEED_TOLERANCE_PCT(1%) 이내인지 (화면 표시용)."""
    return abs(actual - target) <= abs(target) * SPEED_TOLERANCE_PCT / 100.0


def id_range(mtype: "MotorType") -> tuple:
    """모터 종류별 ID 허용 범위 (최소, 최대)."""
    if MotorType(mtype) == MotorType.NEW_MOTOR:
        return MOTOR_ID_MIN, NEW_MOTOR_ID_MAX
    if MotorType(mtype) == MotorType.OLD_CTRL:
        return CTRL_ID_MIN, CTRL_ID_MAX
    return MOTOR_ID_MIN, MOTOR_ID_MAX
