# Auto Portfolio (신한i indi → Wealthfolio 자동 동기화)

신한투자증권 **신한i indi** ActiveX(OCX)에서 보유 전 계좌(위탁, 중개형 ISA, 연금저축 등)의 국내주식·해외주식 잔고 및 예수금을 수집하여, 로컬 **Wealthfolio** SQLite DB에 자동으로 동기화하는 Windows 전용 도구입니다.

---

## 목차

1. [동작 구조](#1-동작-구조)
2. [다른 PC로 옮기는 방법 (GitHub 권장)](#2-다른-pc로-옮기는-방법-github-권장)
3. [새 PC 초기 세팅 가이드](#3-새-pc-초기-세팅-가이드)
4. [`.env` 설정 항목](#4-env-설정-항목)
5. [실행 방법](#5-실행-방법)
6. [트러블슈팅](#6-트러블슈팅)
7. [데이터 안전성 및 백업](#7-데이터-안전성-및-백업)

---

## 1. 동작 구조

```text
[1단계] fetch_shinhan.py (.venv32 / 32-bit Python)
   └─ 신한i indi OCX 로그인 → 전 계좌 국내/해외 잔고 & 예수금 수집
   └─ shinhan_snapshot.json 생성

[2단계] sync_wealthfolio.py (.venv / 64-bit Python)
   └─ Wealthfolio.exe 실행 중이면 안전 종료
   └─ Wealthfolio SQLite DB 자동 백업 (backups/wealthfolio_YYYYMMDD_HHMMSS.db)
   └─ 계좌/종목/매수(BUY)/예수금(DEPOSIT)/시세(quotes) 멱등 동기화
```

> **왜 가상환경이 2개인가요?**
> 신한i indi의 `giexpertcontrol.ocx`는 **32-bit COM/ActiveX** 전용이므로 수집 스크립트(`fetch_shinhan.py`)는 반드시 32-bit Python(`.venv32`)으로 실행해야 합니다. 반면 DB 동기화 및 데이터 처리(`sync_wealthfolio.py`)는 64-bit Python(`.venv`)을 사용합니다.

---

## 2. 다른 PC로 옮기는 방법 (GitHub 권장)

**GitHub(Private 저장소 권장)**에 코드를 올려두고 다른 PC에서 `git clone` / `git pull`해서 쓰는 것이 가장 깔끔합니다.

- `.gitignore`에 아래 항목이 이미 제외되어 있어 민감 정보와 PC별 가상환경은 올라가지 않습니다.
  - `.env` (로그인/인증서/계좌 비밀번호)
  - `shinhan_snapshot.json`, `krx_market_cache.json`, `backups/`
  - `.venv/`, `.venv32/` (가상환경은 PC마다 새로 만들어야 함)

### 현재 PC에서 GitHub에 올리기 (최초 1회)

```powershell
cd C:\Users\Yechan\Desktop\Projects\shinhan-wealthfolio-sync
git init
git status   # .env, .venv, .venv32가 목록에 없는지 반드시 확인
git add .
git commit -m "Initial commit: Shinhan i indi to Wealthfolio sync"
git branch -M main
git remote add origin https://github.com/AVCT433/shinhan-wealthfolio-sync.git
git push -u origin main
```

### 새 PC에서 받아오기

```powershell
git clone https://github.com/AVCT433/shinhan-wealthfolio-sync.git
cd shinhan-wealthfolio-sync
```

> **GitHub 외에 직접 옮겨야 하는 것 (보안상 수동 처리)**
> 1. **`.env` 파일**: 새 PC에서 `.env.example`을 복사해 직접 작성
> 2. **공동인증서(`NPKI` 폴더)**: 기존 PC의 `C:\Users\<사용자>\AppData\LocalLow\NPKI`를 새 PC로 복사하거나 은행/증권사에서 재발급

---

## 3. 새 PC 초기 세팅 가이드

### 3-1. 필수 프로그램 설치 (Windows)
1. **신한i indi** 설치 (기본 경로: `C:\SHINHAN-i\indi`)
   - 설치 후 `C:\SHINHAN-i\indi\giexpertstarter.exe`를 **직접 1회 실행**하여 최신 업데이트와 공동인증서 로그인을 확인해 두세요.
2. **Wealthfolio** 설치 및 **최소 1회 실행** (초기 SQLite DB 및 `profiles.json` 생성)
3. **Git** 설치 (GitHub에서 코드를 받을 경우)

### 3-2. 신한i indi ActiveX(OCX) 32-bit 등록
신한 폴더 안의 `등록.bat`은 상대 경로로 작성되어 있어 우클릭 관리자 실행 시 실패하는 경우가 많습니다. PowerShell에서 아래 명령어로 **관리자 권한(UAC)** 등록을 진행하세요.

```powershell
Start-Process "C:\Windows\SysWOW64\regsvr32.exe" -ArgumentList "C:\SHINHAN-i\indi\giexpertcontrol.ocx" -Verb RunAs
Start-Process "C:\Windows\SysWOW64\regsvr32.exe" -ArgumentList "C:\SHINHAN-i\indi\sheng.dll" -Verb RunAs
```

각각 **`DllRegisterServer이(가) 성공했습니다`** 팝업이 뜨면 완료입니다.

### 3-3. Python 가상환경 2개 생성 및 패키지 설치

#### 방법 A: `uv` 사용 (권장 — 32-bit / 64-bit Python 자동 다운로드)

```powershell
# uv가 없다면 먼저 설치
powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"

# 1) 32-bit 가상환경 (.venv32) 생성 및 패키지 설치
uv venv .venv32 --python 3.11-x86
uv pip install --python .venv32\Scripts\python.exe pywin32 python-dotenv

# 2) 64-bit 가상환경 (.venv) 생성 및 패키지 설치
uv venv .venv --python 3.13-x64
uv pip install --python .venv\Scripts\python.exe python-dotenv finance-datareader requests psutil tabulate
```

#### 방법 B: 공식 Python 설치기 사용
[python.org](https://www.python.org/downloads/windows/)에서 **Python 3.11 (32-bit)**과 **Python 3.13 (64-bit)**를 각각 설치한 뒤 실행합니다.

```powershell
# 1) 32-bit 가상환경 (.venv32)
py -3.11-32 -m venv .venv32
.\.venv32\Scripts\pip.exe install pywin32 python-dotenv

# 2) 64-bit 가상환경 (.venv)
py -3.13-64 -m venv .venv
.\.venv\Scripts\pip.exe install python-dotenv finance-datareader requests psutil tabulate
```

### 3-4. 환경 확인
```powershell
.\.venv32\Scripts\python.exe fetch_shinhan.py --check-only
```
`32-bit Python=('32bit', 'WindowsPE'), pywin32/pythoncom 로드 정상`이 출력되면 파이썬 환경 준비 완료입니다.

---

## 4. `.env` 설정 항목

`.env.example`을 복사해 `.env` 파일을 만들고 아래 값을 입력합니다.

```powershell
Copy-Item .env.example .env
```

### 필수 항목 (4개)
| 키 | 설명 | 형식 / 비고 |
|---|---|---|
| `SHINHAN_ID` | 신한투자증권 로그인 ID | 문자열 |
| `SHINHAN_PW` | 신한투자증권 로그인 비밀번호 | 문자열 |
| `CERT_PW` | 공동인증서(구 공인인증서) 비밀번호 | 영문+숫자+특수문자 10자리 이상 (`#` 포함 시 `'...'`로 감싸기) |
| `ACCOUNT_PW` | 기본 계좌 비밀번호 | 숫자 4자리 |

### 선택 항목 (기본값 그대로 사용 가능)
| 키 | 설명 | 기본값 |
|---|---|---|
| `ACCOUNT_PW_MAP` | 계좌별 비밀번호가 다를 때 지정<br>예: `12345678901:1234,98765432101:5678` | 비어 있음 (`ACCOUNT_PW` 일괄 적용) |
| `SHINHAN_INDI_PATH` | 신한i indi 실행파일 경로 | `C:\SHINHAN-i\indi\giexpertstarter.exe` |
| `SHINHAN_CLOSE_ON_EXIT` | 수집 완료 후 신한i indi 자동 종료 (`true`/`false`) | `false` |
| `WEALTHFOLIO_DB_PATH` | Wealthfolio DB 경로 수동 지정 | 비어 있음 (`profiles.json` 자동 탐지) |
| `WEALTHFOLIO_AUTO_KILL` | 동기화 전 실행 중인 `Wealthfolio.exe` 자동 종료 (`true`/`false`) | `true` |

---

## 5. 실행 방법

### 원클릭 실행 (권장)
`run_sync.bat`을 **우클릭 → 관리자 권한으로 실행**합니다.
(또는 관리자 권한 PowerShell에서 `.\run_sync.bat` 실행)

### 단계별 테스트 실행 (처음 세팅 시 권장)

```powershell
# 1단계: 신한i indi 잔고 수집만 테스트 (Wealthfolio DB 수정 없음)
.\.venv32\Scripts\python.exe fetch_shinhan.py

# 2단계: Wealthfolio DB 반영 미리보기 (실제 커밋 없이 시뮬레이션)
.\.venv\Scripts\python.exe sync_wealthfolio.py --dry-run

# 3단계: 실제 Wealthfolio DB에 반영 (자동 백업 후 커밋)
.\.venv\Scripts\python.exe sync_wealthfolio.py
```

### 주요 CLI 옵션
- `fetch_shinhan.py`:
  - `--check-only`: 32-bit Python 및 `pywin32` 로드 상태만 점검
  - `--close-indi`: 수집 완료 후 신한i indi 자동 종료
  - `--output <경로>`: 스냅샷 JSON 출력 경로 변경 (기본: `shinhan_snapshot.json`)
- `sync_wealthfolio.py`:
  - `--dry-run`: DB를 수정하지 않고 반영될 요약표와 통계만 출력
  - `--no-kill`: `Wealthfolio.exe` 자동 종료 비활성화
  - `--include-empty-accounts`: 잔고와 예수금이 모두 0인 계좌도 생성
  - `--db-path <경로>`: 특정 Wealthfolio SQLite DB 파일 직접 지정

---

## 6. 트러블슈팅

### 1) `신한i indi ActiveX(giexpertcontrol.ocx)가 Windows에 등록되어 있지 않습니다`
- `C:\SHINHAN-i\indi\등록.bat`을 우클릭 관리자 실행하면 작업 폴더가 `System32`로 바뀌어 등록이 무시됩니다.
- [3-2. ActiveX 등록](#3-2-신한i-indi-activexocx-32-bit-등록)의 `Start-Process ... regsvr32.exe ... -Verb RunAs` 명령으로 직접 등록하세요.

### 2) `regsvr32` 실행 시 `오류 코드 0x80040200`
- 관리자 권한 없이 `regsvr32`를 실행할 때 발생합니다. 반드시 `-Verb RunAs` 또는 관리자 권한 터미널에서 실행하세요.

### 3) `StartIndi 호출이 False를 반환했습니다`
- **관리자 권한 부족**: `giexpertstarter.exe`는 관리자 권한을 요구하는 경우가 많습니다. PowerShell이나 `run_sync.bat`을 **관리자 권한으로 실행**하세요.
- **최초 실행 / 업데이트 필요**: `C:\SHINHAN-i\indi\giexpertstarter.exe`를 직접 실행해 업데이트 및 로그인 상태를 확인하세요. 직접 로그인해 둔 상태에서 `fetch_shinhan.py`를 실행하면 `StartIndi`를 건너뛰고 바로 잔고를 조회합니다.

### 4) `Wealthfolio SQLite DB를 찾을 수 없습니다`
- Wealthfolio 앱을 최소 1회 실행해 초기 프로필 DB를 생성하거나, `.env`의 `WEALTHFOLIO_DB_PATH`에 `app.db` 절대 경로를 직접 지정하세요.

---

## 7. 데이터 안전성 및 백업

- **자동 백업**: `sync_wealthfolio.py`는 실제 DB 수정 직전에 SQLite Online Backup API로 `backups/wealthfolio_YYYYMMDD_HHMMSS.db` 백업을 생성합니다.
- **멱등성 보장**: 여러 번 실행해도 보유 종목이 중복 누적되지 않으며, 변경된 종목만 갱신되고 전량 매도된 종목은 정리됩니다.
- **수동 내역 보호**: Wealthfolio에서 직접 입력한(`source_system != 'shinhan_indi'`) 거래 내역은 수정하거나 삭제하지 않습니다.
