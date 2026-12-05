# Shinhan i indi ↔ Wealthfolio Integration Specification Notes

> All TR codes, field indices, COM signatures, and SQLite schemas documented below were extracted directly from local installation files (`C:\SHINHAN-i\indi` and Wealthfolio 3.13.1) without guessing.

---

## 1. Local Environment & Verified Paths

| Component | Verified Local Path / Detail |
|---|---|
| 32-bit Python (OCX collector) | `.venv32` — CPython 3.11.18 (`32bit`, `WindowsPE`), `pywin32`, `python-dotenv` |
| 64-bit Python (DB syncer) | `.venv` — CPython 3.13.1 (`64bit`, `WindowsPE`), `python-dotenv`, `finance-datareader`, `requests`, `psutil`, `tabulate` |
| Shinhan i indi installation | `C:\SHINHAN-i\indi` (`giexpertstarter.exe`, `giexpertcontrol.ocx`, `등록.bat`) |
| Wealthfolio application | `C:\Users\Yechan\AppData\Local\Wealthfolio\Wealthfolio.exe` (v3.13.1) |
| Wealthfolio Profile config | `%APPDATA%\com.teymz.wealthfolio\profiles.json` (`defaultProfileId`: `ef8d1616-dd34-44a6-9950-27a9d23693ee`) |
| Wealthfolio SQLite DB (v3.x) | `%APPDATA%\com.teymz.wealthfolio\profiles\<defaultProfileId>\app.db` (fallback: `%APPDATA%\com.teymz.wealthfolio\wealthfolio.db`) |
| Wealthfolio Base Currency / TZ | `base_currency = 'KRW'`, `timezone = 'Asia/Seoul'`, `language = 'ko'` |

---

## 2. Shinhan i indi COM / ActiveX Interface

Extracted directly from `C:\SHINHAN-i\indi\giexpertcontrol.ocx` TypeLib:

- **Coclass**: `GiExpertControl`
- **CLSID**: `{961DB208-0F2F-41F0-95C8-723633857844}`
- **ProgID**: `GIEXPERTCONTROL.GiExpertControlCtrl.1`
- **Registration note**: Requires 32-bit COM registration (`C:\Windows\SysWOW64\regsvr32.exe C:\SHINHAN-i\indi\giexpertcontrol.ocx` or running `C:\SHINHAN-i\indi\등록.bat` as Administrator).
- **Event loop**: Hosted in a hidden Win32 ActiveX container via 32-bit `atl.dll` (`AtlAxWinInit` + `AtlAxWin` + `AtlAxGetControl`) with `pywin32` event sink (`_DGiExpertControlEvents`) pumped by `pythoncom.PumpWaitingMessages()`.

### `_DGiExpertControl` Methods
- `StartIndi(id, pswd, authpswd, path) -> bool` (path = `r"C:\SHINHAN-i\indi\giexpertstarter.exe"`)
- `CloseIndi() -> bool`
- `SetQueryName(name) -> bool`
- `SetSingleData(index, data) -> bool` / `SetSingleEncData(index, data) -> bool`
- `RequestData() -> int` (returns `rqid`; `<= 0` indicates request failure)
- `GetSingleRowCount() -> int`, `GetMultiRowCount() -> int`
- `GetSingleData(index) -> str`, `GetMultiData(row, index) -> str`
- `GetErrorState() -> int`, `GetErrorCode() -> str`, `GetErrorMessage() -> str`, `GetCommState() -> int`
- `ClearReceiveBuffer()`

### `_DGiExpertControlEvents` Events
- `ReceiveData(rqid)` — fired when TR response arrives (including continuation pages if `GetCommState()` indicates more data)
- `ReceiveRTData(rttype)` — real-time subscription callback
- `ReceiveSysMsg(nMsgID)` — system status / reconnect callback

### Rate-Limit Intervals (`config\exptrinfo.ini` `[INTERVAL]`)
- `saba609q1`: 500 ms
- `saba231q1`: 500 ms
- Default inter-TR throttle in collector: 600 ms minimum between server TR requests.

---

## 3. Shinhan i indi Verified TR Specifications

Sources: `C:\SHINHAN-i\indi\config\helpertrinfo.dat`, `config\exptrinfo.ini`, `config\goods.dat`, and binary `qry\*.xtr` records.

### 3.1. 전 계좌 목록 및 계좌별 상품코드 조회

#### `AccountList` (Local Query — `exptrinfo.ini [LOC]`)
- **Input**: None
- **Multi Output (`MO`)**:
  - `MO[0]`: 계좌번호 (11자리)
  - `MO[1]`: 계좌명 (예: 위탁, 중개형ISA, 연금저축 등 구분 가능)

#### `SAAA182QE` — 계좌상품리스트조회_모자구분포함 (`qry\saaa182qe.xtr`)
- **Single Input (`SI`)**:
  - `SI[0]`: 계좌번호 (11자리)
  - `SI[1]`: 조회형태 (`"1"` 또는 `""`)
- **Multi Output (`MO`)**:
  - `MO[0]`: 계좌상품코드 (2자리, 예: `01` 현물위탁, `21`~`29` 저축/연금 등)
  - `MO[1]`: 상품명
  - `MO[2]`: 모자구분코드

#### `SACA111Q1` — 전환가능예수금조회 (`helpertrinfo.dat`)
- **Single Input (`SI`)**:
  - `SI[0]`: 계좌번호 (11자리)
  - `SI[1]`: 상품구분 (`"00"`: 전체, `"01"`: 종합계좌, `"10"`: 코스피선물옵션, `"11"`: 코스닥선물옵션, `"21"`: 증권저축잔고)
  - `SI[2]`: 비밀번호 (4자리)
  - `SI[3]`: 구분 (`"1"` 고정)
- **Multi Output (`MO`)**:
  - `MO[0]`: 상품 (2자리 상품코드)
  - `MO[1]`: 상품명
  - `MO[2]`: 총예수금
  - `MO[3]`: 증거금사용액
  - `MO[4]`: 출금가능액

### 3.2. 국내주식 종목 마스터 (`stock_mst`, Local Query)
- **Input**: None
- **Multi Output (`MO`)**:
  - `MO[0]`: 표준코드 (ISIN)
  - `MO[1]`: 단축코드 (6자리)
  - `MO[2]`: 장구분 (`"0"`: KOSPI → `.KS`/`XKRX`, `"1"`: KOSDAQ → `.KQ`/`XKOS`)
  - `MO[3]`: 종목명
  - `MO[13]`: ETF구분자 (`0`: 일반형, `1`: 투자회사형, `2`: 수익증권형)
  - `MO[14]`: 소속구분 (`ST`: 주식, `EF`: ETF, `EN`: ETN, `RT`: 리츠 등)

### 3.3. 계좌별 국내주식 잔고 조회

#### Primary: `SABA609Q1` — 현물잔고조회 (`helpertrinfo.dat` & `qry\saba609q1.xtr`)
- **Single Input (`SI`)**:
  - `SI[0]`: 계좌번호 (11자리)
  - `SI[1]`: 상품구분 (기본 `"01"`, 계좌 상품코드가 다를 경우 해당 코드 시도)
  - `SI[2]`: 비밀번호 (4자리)
  - `SI[3]`: 구분1 (`"1"`: 매매기준, `"2"`: 결제기준, `"3"`: 신용잔고, `"4"`: 채권, `"5"`: 보통잔고) → `"1"` 사용
  - `SI[4]`: 단가구분 (`"1"`: 평균단가, `"2"`: 제비용단가, `"3"`: 매수비용단가, `"4"`: 매도비용단가) → `"1"` 사용
  - `SI[5]`: 종목구분코드 (`"0"`: 전체, `"1"`: ELW제외, `"2"`: ELW만) → `"0"` 사용
  - `SI[6]`: 작업구분 (`"0"`: 전체OUTPUT, `"1"`: MultiData제외, `"2"`: MultiData만) → `"0"` 사용
- **Single Output (`SO`) — 계좌 요약**:
  - `SO[2]`: 예수금(D), `SO[5]`: 예수금(D+1), `SO[8]`: 예수금(D+2), `SO[9]`: 인출가능금액(D)
  - `SO[15]`: 주식매입금액, `SO[18]`: 주식평가금액, `SO[19]`: 미실현손익, `SO[21]`: 위탁순자산평가
- **Multi Output (`MO`) — 보유 종목별 (39 cols)**:
  - `MO[0]`: 종목코드 (`A005930` 형태 또는 6자리), `MO[1]`: 종목명
  - `MO[2]`: 구분코드, `MO[3]`: 구분 (`보통`, `유통융자` 등)
  - `MO[4]`: 잔고수량, `MO[9]`: 결제일수량, `MO[10]`: 주문가능수량
  - `MO[12]`: 평균단가, `MO[13]`: 현재가
  - `MO[18]`: 평가금액, `MO[19]`: 미실현손익금액, `MO[20]`: 손익률
  - `MO[28]`: 단축코드 (6자리), `MO[29]`: 전일종가

#### Fallback 1: `SABA200QB` — 잔고및주문체결조회 (`helpertrinfo.dat`)
- **Single Input (`SI`)**: `SI[0]` 계좌번호, `SI[1]` 상품구분 (`"01"`), `SI[2]` 비밀번호
- **Multi Output (`MO`)**: `MO[0]` 종목코드, `MO[1]` 종목명, `MO[2]` 결제일잔고수량, `MO[5]` 현재가, `MO[6]` 평균단가, `MO[7]` 신용잔고수량

#### Fallback 2: `SABA835Q1` — 현물상품 예수금 및 잔고현황 조회 (`qry\saba835q1.xtr`)
- **Single Input (`SI`)**: `SI[0]` 계좌번호, `SI[1]` 계좌상품코드, `SI[2]` 계좌비밀번호, `SI[3]` 단가구분코드 (`"1"`)
- **Single Output (`SO`)**: `SO[0]` 총예수금O, `SO[3]` 매입금액O, `SO[4]` 평가금액O, `SO[13]` 현물상품추정총예수금
- **Multi Output (`MO`)**: `MO[0]` 종목코드, `MO[1]` 종목명, `MO[3]` 잔고수량, `MO[7]` 매입가, `MO[8]` 현재가, `MO[10]` 매입금액, `MO[12]` 평가금액

### 3.4. 계좌별 국내주식 체결내역 조회

#### `SABA231Q1` — 현물체결/미체결조회 (`helpertrinfo.dat`)
- **Single Input (`SI`)**: `SI[0]` 매매일자(`YYYYMMDD`), `SI[1]` 계좌번호, `SI[2]` 비밀번호, `SI[3]` 장구분(`"00"` 전체), `SI[4]` 체결구분(`"1"` 체결), `SI[5]` 건별구분(`"0"` 합산 / `"1"` 건별), `SI[6]` 입력종목코드(`"*"`), `SI[7]` 계좌상품코드(`"01"`), `SI[8]` 작업구분(`"Y"`)
- **Multi Output (`MO`)**: `MO[0]` 주문번호, `MO[4]` 매수매도구분(`1:매도, 2:매수`), `MO[13]` 출력종목코드, `MO[14]` 종목명, `MO[22]` 체결시간, `MO[24]` 체결수량, `MO[25]` 체결단가

#### `SABA233Q1` — 계좌별 종목별 매매내역 조회 / `SACA132Q1` — 거래원장조회 (`helpertrinfo.dat`)
- `SACA132Q1` supports period range (`SI[4]` 시작일, `SI[5]` 종료일), `SI[6]` 거래구분 (`"0"` 전체, `"8"` 매도/매수, `"D"` 배당금), `SI[7]` 시장구분 (`"0"` 전체, `"1"` 국내, `"2"` 해외).

### 3.5. 계좌별 해외주식 잔고 · 외화예수금 · 체결내역 조회

#### `SABB318Q1` — 해외주식잔고 통화기준금액잔고 (`qry\sabb318q1.xtr`)
- **Single Input (`SI`)**:
  - `SI[0]`: 계좌번호 (11자리)
  - `SI[1]`: 계좌상품 (`"01"` 고정)
  - `SI[2]`: 비밀번호 (4자리)
  - `SI[3]`: 통화기준 (FX구분코드: `"0"` 외화 기준, `"1"` 원화 기준) → `"0"` 사용 (현지 통화 평단가/현재가 확보)
  - `SI[4]`: 국가구분코드 (`"0"` 전체)
  - `SI[5]`: 해외시장구분코드 (`"*"` 전체)
  - `SI[6]`: 조회구분코드 (`"1"`: 동일종목 합산, `"0"`: 동일종목 일자별구분) → `"1"` 사용
- **Multi Output (`MO`, 26 cols)**:
  - `MO[0]`: 국가명, `MO[1]`: 단축코드 (Ticker, 예: `AAPL`), `MO[2]`: GIC코드, `MO[3]`: ISIN코드
  - `MO[4]`: 종목명(영문), `MO[5]`: 종목명(국문)
  - `MO[6]`: 결제잔고, `MO[7]`: 매도미결제수량, `MO[8]`: 매수미결제수량, `MO[9]`: 잔고수량
  - `MO[10]`: 미체결, `MO[11]`: 주문가능
  - `MO[12]`: 평균가, `MO[13]`: 현재가, `MO[14]`: 평가금액, `MO[15]`: 미실현손익, `MO[16]`: 손익률
  - `MO[18]`: 환율, `MO[19]`: 통화 (ISO 3-letter, 예: `USD`, `JPY`, `HKD`), `MO[20]`: 시장명 (예: `NASDAQ`, `NYSE`, `AMEX`), `MO[21]`: 전일종가

#### `SABB319Q1` — 해외주식잔고 통화별예수금 (`qry\sabb319q1.xtr`)
- **Single Input (`SI`)**: `SI[0]` 계좌번호, `SI[1]` 비밀번호, `SI[2]` 계좌상품 (`"01"` 고정)
- **Multi Output (`MO`, 14 cols)**:
  - `MO[0]`: 통화구분 (예: `USD`), `MO[1]`: 당일예수금, `MO[2]`: 추정예수금, `MO[3]`: 인출가능금액
  - `MO[9]`: 평균환율가, `MO[10]`: 현재환율

#### `SABB301Q1` (당일 해외주식 주문체결) & `SABB446Q1` (기간별 해외주식 주문체결)
- `SABB301Q1`: `SI[0]` 매매일자, `SI[1]` 계좌번호, `SI[2]` 비밀번호, `SI[3]` 체결구분(`"1"`), `SI[4]` 국가(`"0"` 전체), `SI[5]` 거래소(`"*"`), `SI[6]` GIC코드(`"*"`), `SI[7]` 건별구분(`"0"`), `SI[8]` 계좌상품코드(`"01"`), `SI[9]` FX분류코드(`"0"` 외화).
- `SABB446Q1`: `SI[0]` 매매시작일자, `SI[1]` 매매종료일자, `SI[2]` 계좌번호, `SI[3]` 비밀번호, `SI[4]` 체결구분, `SI[5]` 국가, `SI[6]` 거래소, `SI[7]` In_GIC코드, `SI[8]` 체결건별구분, `SI[9]` 매도매수구분, `SI[10]` 계좌상품코드.

---

## 4. Wealthfolio 3.13.1 SQLite Schema & Sync Contract

Extracted from `%APPDATA%\com.teymz.wealthfolio\profiles\ef8d1616-dd34-44a6-9950-27a9d23693ee\app.db` (61 tables, Diesel migrations v59) and verified against `Wealthfolio.exe`.

### 4.1. Core Conventions
- **Primary Key IDs**: UUID v4 lowercase strings (`xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx`).
- **Timestamps (`created_at`, `updated_at`, `activity_date`, `timestamp`)**: RFC 3339 UTC strings (`YYYY-MM-DDTHH:MM:SS.fffZ`, e.g., `2026-12-01T00:00:00.000Z`).
- **Dates (`quotes.day`, `holdings_snapshots.snapshot_date`)**: `YYYY-MM-DD` (exact length 10, enforced by `CHECK (length(day) = 10)`).
- **Numeric / Money fields**: Stored as **TEXT** (Rust `rust_decimal::Decimal` string representation, e.g., `"72500"`, `"123.45"`). Never store NaN, commas, or scientific notation.
- **Projection Engine**: SQLite triggers on `accounts`, `assets`, `activities`, `quotes`, `holdings_snapshots`, and `snapshot_positions` automatically write dirty markers to `projection_state`. Wealthfolio recalculates `daily_account_valuation`, `holdings_snapshots` (`source='CALCULATED'`), and `lots` automatically on next startup.

### 4.2. Core Table Schemas

#### `platforms`
- Required: `id` (TEXT PK), `name` (TEXT), `url` (TEXT NOT NULL), `kind` (TEXT NOT NULL DEFAULT `'BROKERAGE'`)
- Optional: `external_id`, `website_url`, `logo_url`
- Sync row: `id = deterministic UUID`, `name = '신한투자증권'`, `url = 'https://www.shinhansec.com'`, `external_id = 'shinhan_indi'`, `kind = 'BROKERAGE'`.

#### `accounts`
- Required:
  - `id` (TEXT PK, UUID v4)
  - `name` (TEXT NOT NULL)
  - `account_type` (TEXT NOT NULL DEFAULT `'SECURITIES'`)
  - `currency` (TEXT NOT NULL — `'KRW'`)
  - `is_default` (BOOLEAN NOT NULL DEFAULT `false`), `is_active` (BOOLEAN NOT NULL DEFAULT `true`)
  - `tracking_mode` (TEXT NOT NULL DEFAULT `'NOT_SET'` → set to `'TRANSACTIONS'`)
  - `is_archived` (INTEGER NOT NULL DEFAULT `0`)
  - `created_at`, `updated_at`
- Linking columns:
  - `platform_id` (FK → `platforms.id`)
  - `account_number` (11-digit Shinhan account number)
  - `group` (e.g., `'위탁'`, `'ISA'`, `'연금'`, `'신한투자증권'`)
  - `provider = 'shinhan_indi'`, `provider_account_id = '<11-digit-account-number>'` (indexed by `ix_accounts_provider`)

#### `assets`
- Required:
  - `id` (TEXT PK, UUID v4)
  - `kind` (TEXT NOT NULL, CHECK IN `'INVESTMENT'`, `'FX'`, `'PROPERTY'`, `'VEHICLE'`, `'COLLECTIBLE'`, `'PRECIOUS_METAL'`, `'PRIVATE_EQUITY'`, `'LIABILITY'`, `'OTHER'`)
  - `is_active` (INTEGER NOT NULL DEFAULT `1`, CHECK IN `(0,1)`)
  - `quote_mode` (TEXT NOT NULL, CHECK IN `('MARKET', 'MANUAL')`)
  - `quote_ccy` (TEXT NOT NULL — `'KRW'`, `'USD'`, etc.)
  - `created_at`, `updated_at` (RFC 3339 UTC)
- Instrument identity & `STORED` generated key:
  - `name`: Display name (e.g. `'삼성전자'`, `'Apple Inc.'`)
  - `display_code`: Base ticker without exchange suffix (e.g. `'005930'`, `'AAPL'`, `'USD/KRW'`)
  - `instrument_type`: `'EQUITY'` (or `'FX'`)
  - `instrument_symbol`: Canonical symbol WITHOUT `.KS`/`.KQ` suffix (`'005930'`, `'AAPL'`, `'USD'`)
  - `instrument_exchange_mic`: ISO 10383 MIC (`'XKRX'` for KOSPI `.KS`, `'XKOS'` for KOSDAQ `.KQ`, `'XNAS'` for NASDAQ, `'XNYS'` for NYSE, `'ARCX'` for AMEX/ARCA, `'XTKS'` for Tokyo `.T`, `'XHKG'` for HK `.HK`, `'XSHG'` for `.SS`, `'XSHE'` for `.SZ`, `NULL` for FX)
  - `instrument_key`: **GENERATED ALWAYS AS ... STORED** (`UNIQUE INDEX idx_assets_instrument_key`). NEVER pass in `INSERT`! Resolves to:
    - Equity: `EQUITY:005930@XKRX`, `EQUITY:247540@XKOS`, `EQUITY:AAPL@XNAS`
    - FX: `FX:USD/KRW`
  - `provider_config`: Valid JSON (CHECK `json_valid(provider_config)`):
    - Domestic KOSPI: `{"preferred_provider":"YAHOO","overrides":{"YAHOO":{"type":"equity_symbol","symbol":"005930.KS"}}}`
    - Domestic KOSDAQ: `{"preferred_provider":"YAHOO","overrides":{"YAHOO":{"type":"equity_symbol","symbol":"247540.KQ"}}}`
    - Overseas US: `{"preferred_provider":"YAHOO","overrides":{"YAHOO":{"type":"equity_symbol","symbol":"AAPL"}}}`
    - FX pair: `{"preferred_provider":"YAHOO","overrides":{"YAHOO":{"type":"fx_symbol","symbol":"USDKRW=X"}}}`

#### `activities`
- Required:
  - `id` (TEXT PK, UUID v4)
  - `account_id` (TEXT NOT NULL, FK → `accounts.id` ON DELETE CASCADE)
  - `asset_id` (TEXT NULL — `assets.id` for `BUY`/`SELL`, `NULL` for cash `DEPOSIT`/`WITHDRAWAL`)
  - `activity_type` (TEXT NOT NULL, CHECK IN `'BUY'`, `'SELL'`, `'SPLIT'`, `'DIVIDEND'`, `'INTEREST'`, `'DEPOSIT'`, `'WITHDRAWAL'`, `'TRANSFER_IN'`, `'TRANSFER_OUT'`, `'FEE'`, `'TAX'`, `'CREDIT'`, `'ADJUSTMENT'`, `'UNKNOWN'`)
  - `status` (TEXT NOT NULL DEFAULT `'POSTED'`)
  - `activity_date` (TEXT NOT NULL — RFC 3339 UTC)
  - `currency` (TEXT NOT NULL)
  - `created_at`, `updated_at` (TEXT NOT NULL — RFC 3339 UTC)
- Numeric TEXT fields: `quantity`, `unit_price`, `amount`, `fee`, `fx_rate`, `tax`
- Idempotency & provenance fields:
  - `source_system = 'shinhan_indi'`
  - `source_record_id` (deterministic per account + holding/cash key)
  - `idempotency_key` (`UNIQUE INDEX ux_activities_idempotency_key WHERE idempotency_key IS NOT NULL`)

#### `quotes` & `quote_sync_state`
- `quotes`:
  - `id` (TEXT PK), `asset_id` (FK → `assets.id`), `day` (`YYYY-MM-DD`, `CHECK(length(day)=10)`), `source` (`'MANUAL'` or `'YAHOO'`), `close` (TEXT NOT NULL), `currency` (TEXT NOT NULL), `created_at` (RFC 3339 UTC), `timestamp` (RFC 3339 UTC).
  - Unique constraint: `uq_quotes_asset_day_source ON quotes(asset_id, day, source)`.
- `quote_sync_state`:
  - `asset_id` (PK), `data_source = 'YAHOO'`, `sync_priority = 1`.

### 4.3. Idempotency & Snapshot Reconciliation Strategy
1. Every synced account is matched by `(provider='shinhan_indi', provider_account_id=account_no)`.
2. Every synced holding in an account is represented by a single managed `BUY` activity with:
   - `source_system = 'shinhan_indi'`
   - `idempotency_key = f"shinhan_indi:{account_no}:holding:{instrument_key}"`
   - `quantity = <holding_qty>`, `unit_price = <avg_price>`, `amount = <qty * avg_price>`, `fee = "0"`, `currency = <ccy>`
3. To keep cash balances exact (without artificial negative cash from `BUY` rows), each currency with holdings or cash in an account has a single managed `DEPOSIT` activity (`asset_id = NULL`) with:
   - `idempotency_key = f"shinhan_indi:{account_no}:cash:{ccy}"`
   - `amount = sum(holding cost_basis in ccy) + cash_balance(ccy)`
4. On re-runs:
   - Existing managed rows with identical `(quantity, unit_price, amount, currency)` are left untouched (**no-op**).
   - Changed holdings are updated **in place** (`UPDATE activities ...`).
   - Sold-out holdings (no longer in Shinhan snapshot) have their managed `shinhan_indi` row **deleted**.
   - Non-`shinhan_indi` manual user activities are never modified or deleted.
5. Current prices & FX rates from Shinhan are upserted into `quotes` (`source = 'MANUAL'`, `day = snapshot_date`) so Wealthfolio displays accurate valuations immediately even before Yahoo Finance refreshes, while `quote_sync_state` enables live Yahoo Finance updates.
