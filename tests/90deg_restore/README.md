# 90도 외란 복원 시험

> ⚠️ **실제 모터 미검증.** 가짜 모터(간단한 계산식)로만 점검했습니다. 실제 모터로는 USB 위치 읽기와 보정만 해봤고, 복원 시험은 아직 하지 않았습니다.

GIM6010-8(24V형, 감속비 8:1)에 막대를 달고 90도로 세운 뒤, 손으로 밀었다 놓았을 때 되돌아오는 성능을 잽니다.

| 파일 | 용도 |
| --- | --- |
| `restore_usb.ps1` | 시험 본체. 모터 USB-C로 연결. 끝나면 CSV, JSON, 엑셀 저장 |
| `restore_test.ps1` | 결과 계산 함수. 본체와 같은 폴더에 있어야 함. CAN으로 하는 시험 기능은 위치 값이 0으로 나와서 쓰지 않음 |
| `calibrate.ps1` | 모터와 센서 보정. CANable(slcan) 사용 |
| `make_excel.py` | 시험 기록을 엑셀 하나로 모음 |
| `test_restore.ps1` | 가짜 모터로 계산과 자동 정지 점검 |

## 준비

Windows PowerShell 5.1에서 이 폴더로 이동해 실행합니다. 엑셀을 만들려면 Python이 필요합니다.

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

## 실행

포트 번호는 PC마다 다릅니다. 장치 관리자에서 `VID_1209`가 모터, `VID_16D0`이 CANable입니다.

```powershell
.\restore_usb.ps1 -Mode Simulate -Seconds 14          # 가짜 모터
.\restore_usb.ps1 -Mode Read -Port COM5               # 상태만 읽기
.\calibrate.ps1 -MoveMotor -Port COM4                 # 모터가 움직임. 엔코더 준비가 0일 때만
.\restore_usb.ps1 -Mode Run -EnableMotor -Port COM5   # 모터가 켜짐. 시작 자세가 목표
```

## 안전

- 보정 중에는 막대가 한 바퀴 돌 수 있습니다. 키로 멈출 수 없으니 전원 스위치 옆에서 하세요.
- 복원 시험은 아무 키나 누르면 멈추고, 멈추면 힘이 빠져 막대가 넘어질 수 있습니다.
- 기본 제한은 전류 2A, 속도 초당 180도, 이탈 45도, 30초입니다. 바꾼 모터 설정은 끝나면 되돌리고 저장하지 않습니다.
- 통신이 끊기면 모터가 멈추도록 하는 기능(워치독)도 실제 모터로는 확인하지 않았습니다.
