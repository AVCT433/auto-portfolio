"""
fetch_shinhan.py (32-bit Python / .venv32)

신한i indi ActiveX(GiExpertControl)를 pywin32 + atl.dll(AtlAxWin) + pythoncom 이벤트 루프로
제어하여 보유 전 계좌(위탁, 중개형 ISA, 연금저축 등)의 국내주식·해외주식 잔고 및 예수금을
수집하고 shinhan_snapshot.json에 저장합니다.

실행 예:
    .venv32\\Scripts\\python.exe fetch_shinhan.py
"""

from __future__ import annotations

import argparse
import ctypes
import datetime as dt
import json
import logging
import os
import platform
import re
import sys
import time
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from dotenv import load_dotenv

# ---------------------------------------------------------------------------
# 32-bit guard
# ---------------------------------------------------------------------------
if platform.architecture()[0] != "32bit":
    print(
        f"[오류] fetch_shinhan.py는 32비트 Python(.venv32)으로 실행해야 합니다. "
        f"(현재: {platform.architecture()})",
        file=sys.stderr,
    )
    sys.exit(1)

import pythoncom  # noqa: E402
import pywintypes  # noqa: E402
import win32com.client  # noqa: E402
import win32gui  # noqa: E402

# ---------------------------------------------------------------------------
# Constants (verified from C:\SHINHAN-i\indi\giexpertcontrol.ocx & config)
# ---------------------------------------------------------------------------
PROGID = "GIEXPERTCONTROL.GiExpertControlCtrl.1"
CLSID = "{961DB208-0F2F-41F0-95C8-723633857844}"
TYPELIB_GUID = "{7ADA4C2A-AC85-491A-9679-B97AA793BD5A}"
EVENT_IID = "{F52E833F-1D17-4184-BE0D-6B9F59DE7DAC}"
DEFAULT_INDI_PATH = r"C:\SHINHAN-i\indi\giexpertstarter.exe"

# Rate-limit interval between server TR calls (exptrinfo.ini: saba609q1=500ms)
TR_MIN_INTERVAL_SEC = 0.65
TR_TIMEOUT_SEC = 20.0
LOGIN_TIMEOUT_SEC = 60.0

# Pure derivative product codes to skip when querying equity balances
SKIP_EQUITY_PRODUCT_CODES = {"10", "11"}

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("fetch_shinhan")


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def parse_decimal_str(raw: Any, default: str = "0") -> str:
    """Clean Shinhan numeric string into normalized decimal string."""
    if raw is None:
        return default
    s = str(raw).strip().replace(",", "")
    if not s:
        return default
    try:
        d = Decimal(s)
        # Normalize without scientific notation
        normalized = format(d.normalize(), "f")
        if "." in normalized:
            normalized = normalized.rstrip("0").rstrip(".")
        return normalized or "0"
    except InvalidOperation:
        return default


def clean_str(raw: Any) -> str:
    if raw is None:
        return ""
    return str(raw).strip()


def clean_kr_code(raw: str) -> str:
    """Strip leading 'A' prefix from Shinhan domestic stock code (e.g. A005930 -> 005930)."""
    s = clean_str(raw).upper()
    if len(s) == 7 and s.startswith("A") and s[1:].isdigit():
        return s[1:]
    if len(s) == 12 and s.startswith("KR") and len(s) >= 9:
        # Standard ISIN fallback (KR7005930003 -> 005930)
        return s[3:9]
    return s


def classify_account_group(account_name: str, products: List[Dict[str, str]]) -> str:
    """Classify Shinhan account into 위탁 / ISA / 연금 / CMA / 기타."""
    combined = (account_name + " " + " ".join(p.get("name", "") for p in products)).upper()
    if "ISA" in combined or "개인종합" in combined:
        return "ISA"
    if any(k in combined for k in ("연금", "IRP", "퇴직")):
        return "연금"
    if "CMA" in combined:
        return "CMA"
    if any(k in combined for k in ("위탁", "종합", "주식", "해외", "현물")):
        return "위탁"
    return "신한투자증권"


def parse_account_pw_map(raw_map: str) -> Dict[str, str]:
    """Parse ACCOUNT_PW_MAP='acct1:pw1,acct2:pw2'."""
    result: Dict[str, str] = {}
    if not raw_map:
        return result
    for entry in raw_map.split(","):
        entry = entry.strip()
        if ":" in entry:
            acct, pw = entry.split(":", 1)
            acct = re.sub(r"[^0-9]", "", acct)
            if acct and pw.strip():
                result[acct] = pw.strip()
    return result


# ---------------------------------------------------------------------------
# ActiveX Host + pywin32 Event Loop Client
# ---------------------------------------------------------------------------
class _IndiEventSink:
    """COM event sink for _DGiExpertControlEvents."""

    # Attached dynamically onto the sink instance by ShinhanIndiClient
    _owner: Optional["ShinhanIndiClient"] = None

    def OnReceiveData(self, rqid: int) -> None:
        if self._owner is not None:
            self._owner._on_receive_data(int(rqid))

    # Some pywin32 early/late bindings invoke ReceiveData directly without 'On' prefix
    def ReceiveData(self, rqid: int) -> None:
        if self._owner is not None:
            self._owner._on_receive_data(int(rqid))

    def OnReceiveRTData(self, rttype: str) -> None:
        pass

    def ReceiveRTData(self, rttype: str) -> None:
        pass

    def OnReceiveSysMsg(self, nMsgID: int) -> None:
        if self._owner is not None:
            self._owner._on_sys_msg(int(nMsgID))

    def ReceiveSysMsg(self, nMsgID: int) -> None:
        if self._owner is not None:
            self._owner._on_sys_msg(int(nMsgID))


class ShinhanIndiClient:
    """
    Hosts GIEXPERTCONTROL.GiExpertControlCtrl.1 inside a hidden 32-bit AtlAxWin
    ActiveX container and pumps Win32/COM messages via pythoncom.PumpWaitingMessages().
    """

    def __init__(self) -> None:
        self._hwnd: Optional[int] = None
        self._ctrl: Any = None
        self._events: Any = None
        self._received_rqids: Dict[int, bool] = {}
        self._sys_msgs: List[int] = []
        self._last_server_tr_ts: float = 0.0
        self._started_indi: bool = False
        self._com_initialized: bool = False

    def connect_ocx(self) -> None:
        pythoncom.CoInitialize()
        self._com_initialized = True

        # Ensure COM registration exists before creating host window
        try:
            pythoncom.ProgIDFromCLSID(CLSID)
        except pywintypes.com_error as exc:
            raise RuntimeError(
                "신한i indi ActiveX(giexpertcontrol.ocx)가 Windows에 등록되어 있지 않습니다.\n"
                "해결 방법: C:\\SHINHAN-i\\indi\\등록.bat 파일을 우클릭하여 [관리자 권한으로 실행] 하거나,\n"
                "관리자 명령 프롬프트에서 아래 명령을 실행하세요:\n"
                "    C:\\Windows\\SysWOW64\\regsvr32.exe C:\\SHINHAN-i\\indi\\giexpertcontrol.ocx"
            ) from exc

        # Ensure early-bound wrapper for exact event signatures
        try:
            win32com.client.gencache.EnsureModule(TYPELIB_GUID, 0, 1, 0)
        except Exception as exc:
            log.debug("gencache.EnsureModule skipped: %s", exc)

        # Primary: Host ActiveX in a hidden Win32 AtlAxWin container so COleControl has a valid HWND
        ctrl = self._create_via_atl_host()
        if ctrl is None:
            log.warning("AtlAxWin 호스팅 실패 -> DispatchWithEvents 폴백 시도")
            ctrl = win32com.client.DispatchWithEvents(PROGID, _IndiEventSink)
            ctrl._owner = self
            self._ctrl = ctrl
            self._events = ctrl
            return

        self._ctrl = ctrl
        self._events = win32com.client.WithEvents(self._ctrl, _IndiEventSink)
        self._events._owner = self
        log.info("GiExpertControl ActiveX 컨트롤 초기화 완료 (AtlAxWin + pywin32)")

    def _create_via_atl_host(self) -> Any:
        try:
            atl = ctypes.windll.LoadLibrary("atl.dll")
            user32 = ctypes.windll.user32

            atl.AtlAxWinInit.restype = ctypes.c_int
            if not atl.AtlAxWinInit():
                log.warning("AtlAxWinInit returned 0")
                return None

            WS_POPUP = 0x80000000
            user32.CreateWindowExW.argtypes = [
                ctypes.c_uint32,
                ctypes.c_wchar_p,
                ctypes.c_wchar_p,
                ctypes.c_uint32,
                ctypes.c_int,
                ctypes.c_int,
                ctypes.c_int,
                ctypes.c_int,
                ctypes.c_void_p,
                ctypes.c_void_p,
                ctypes.c_void_p,
                ctypes.c_void_p,
            ]
            user32.CreateWindowExW.restype = ctypes.c_void_p

            hwnd = user32.CreateWindowExW(
                0,
                "AtlAxWin",
                PROGID,
                WS_POPUP,
                0,
                0,
                100,
                100,
                None,
                None,
                None,
                None,
            )
            if not hwnd:
                log.warning("CreateWindowExW(AtlAxWin, %s) failed", PROGID)
                return None
            self._hwnd = hwnd

            p_unk = ctypes.c_void_p()
            atl.AtlAxGetControl.argtypes = [ctypes.c_void_p, ctypes.POINTER(ctypes.c_void_p)]
            atl.AtlAxGetControl.restype = ctypes.c_long
            hr = atl.AtlAxGetControl(hwnd, ctypes.byref(p_unk))
            if hr != 0 or not p_unk.value:
                log.warning("AtlAxGetControl failed: hr=0x%08x", hr & 0xFFFFFFFF)
                return None

            unk = pythoncom.ObjectFromAddress(p_unk.value, pythoncom.IID_IUnknown)
            disp = unk.QueryInterface(pythoncom.IID_IDispatch)
            return win32com.client.Dispatch(disp)
        except Exception as exc:
            log.warning("AtlAxWin 생성 예외: %s", exc)
            return None

    def _pump(self, duration: float = 0.02) -> None:
        pythoncom.PumpWaitingMessages()
        try:
            win32gui.PumpWaitingMessages()
        except Exception:
            pass
        if duration > 0:
            time.sleep(duration)

    def _on_receive_data(self, rqid: int) -> None:
        self._received_rqids[rqid] = True

    def _on_sys_msg(self, msg_id: int) -> None:
        self._sys_msgs.append(msg_id)
        log.info("ReceiveSysMsg: nMsgID=%d", msg_id)

    def login(self, user_id: str, user_pw: str, cert_pw: str, indi_path: str) -> None:
        """StartIndi 자동 로그인 및 통신 정상 상태(GetCommState == 0) 대기."""
        if not Path(indi_path).exists():
            raise FileNotFoundError(f"신한i indi 실행파일을 찾을 수 없습니다: {indi_path}")

        comm_state = self._ctrl.GetCommState()
        log.info("초기 GetCommState=%s (0=정상, 1=미접속)", comm_state)

        if comm_state != 0:
            log.info("신한i indi 로그인 시작 (StartIndi)...")
            ok = self._ctrl.StartIndi(user_id, user_pw, cert_pw, indi_path)
            if not ok:
                raise RuntimeError(
                    "StartIndi 호출이 False를 반환했습니다. "
                    "SHINHAN_ID, SHINHAN_PW, CERT_PW 및 공동인증서 상태를 확인하세요."
                )
            self._started_indi = True

            deadline = time.time() + LOGIN_TIMEOUT_SEC
            while time.time() < deadline:
                self._pump(0.25)
                if self._ctrl.GetCommState() == 0:
                    break
            else:
                raise TimeoutError(
                    f"신한i indi 로그인 대기 시간 초과 ({LOGIN_TIMEOUT_SEC:.0f}초). "
                    "공동인증서 팝업 또는 로그인 오류 메시지를 확인하세요."
                )
            # Small settle delay after comm becomes ready
            for _ in range(8):
                self._pump(0.1)

        log.info("신한i indi 로그인 및 통신 연결 완료 (GetCommState=0)")

    def request_tr(
        self,
        tr_name: str,
        inputs: Optional[List[Tuple[int, str]]] = None,
        single_cols: int = 0,
        multi_cols: int = 0,
        is_local: bool = False,
        timeout: float = TR_TIMEOUT_SEC,
        max_pages: int = 20,
    ) -> Dict[str, Any]:
        """
        Execute a Shinhan i indi TR and return parsed single/multi data.
        Supports rate-limiting (exptrinfo.ini) and defensive multi-page polling if ever needed.
        """
        if not is_local:
            elapsed = time.time() - self._last_server_tr_ts
            if elapsed < TR_MIN_INTERVAL_SEC:
                sleep_left = TR_MIN_INTERVAL_SEC - elapsed
                end_t = time.time() + sleep_left
                while time.time() < end_t:
                    self._pump(0.05)

        if not self._ctrl.SetQueryName(tr_name):
            raise RuntimeError(f"SetQueryName('{tr_name}') 실패")

        if inputs:
            for idx, val in inputs:
                if not self._ctrl.SetSingleData(idx, str(val)):
                    raise RuntimeError(f"SetSingleData({idx}, ...) 실패 (TR={tr_name})")

        self._ctrl.ClearReceiveBuffer()
        rqid = int(self._ctrl.RequestData())
        if not is_local:
            self._last_server_tr_ts = time.time()

        if rqid <= 0:
            err_code = clean_str(self._ctrl.GetErrorCode())
            err_msg = clean_str(self._ctrl.GetErrorMessage())
            return {
                "ok": False,
                "tr": tr_name,
                "error_state": -1,
                "error_code": err_code,
                "error_message": err_msg or f"RequestData failed (rqid={rqid})",
                "single": [],
                "multi": [],
            }

        self._received_rqids.pop(rqid, None)
        deadline = time.time() + timeout
        while time.time() < deadline:
            self._pump(0.02)
            if self._received_rqids.get(rqid):
                break
        else:
            return {
                "ok": False,
                "tr": tr_name,
                "error_state": -2,
                "error_code": "TIMEOUT",
                "error_message": f"TR {tr_name} 응답 시간 초과 ({timeout:.0f}s)",
                "single": [],
                "multi": [],
            }

        err_state = int(self._ctrl.GetErrorState())
        err_code = clean_str(self._ctrl.GetErrorCode())
        err_msg = clean_str(self._ctrl.GetErrorMessage())

        single_data: List[str] = []
        if single_cols > 0:
            s_rows = int(self._ctrl.GetSingleRowCount())
            if s_rows > 0:
                single_data = [clean_str(self._ctrl.GetSingleData(i)) for i in range(single_cols)]

        multi_rows: List[List[str]] = []
        if multi_cols > 0:
            m_rows = int(self._ctrl.GetMultiRowCount())
            for r in range(m_rows):
                row_vals = [clean_str(self._ctrl.GetMultiData(r, c)) for c in range(multi_cols)]
                multi_rows.append(row_vals)

        self._ctrl.ClearReceiveBuffer()

        return {
            "ok": err_state == 0,
            "tr": tr_name,
            "error_state": err_state,
            "error_code": err_code,
            "error_message": err_msg,
            "single": single_data,
            "multi": multi_rows,
        }

    def close(self, close_indi: bool = False) -> None:
        if close_indi and self._ctrl is not None and self._started_indi:
            try:
                log.info("신한i indi 종료 중 (CloseIndi)...")
                self._ctrl.CloseIndi()
            except Exception as exc:
                log.debug("CloseIndi exception: %s", exc)

        self._events = None
        self._ctrl = None
        if self._hwnd:
            try:
                ctypes.windll.user32.DestroyWindow(self._hwnd)
            except Exception:
                pass
            self._hwnd = None
        if self._com_initialized:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass
            self._com_initialized = False


# ---------------------------------------------------------------------------
# High-level Shinhan Data Collectors (based on verified TR specs)
# ---------------------------------------------------------------------------
def fetch_stock_master(client: ShinhanIndiClient) -> Dict[str, Dict[str, str]]:
    """Query local `stock_mst` to map 6-digit domestic code -> KOSPI/KOSDAQ & sec_type."""
    log.info("로컬 종목 마스터(stock_mst) 조회 중...")
    res = client.request_tr("stock_mst", multi_cols=15, is_local=True)
    master: Dict[str, Dict[str, str]] = {}
    if not res["ok"]:
        log.warning("stock_mst 조회 실패: %s (%s)", res["error_message"], res["error_code"])
        return master

    for row in res["multi"]:
        code6 = clean_kr_code(row[1])
        if not code6:
            continue
        mkt_code = row[2]
        market = "KOSPI" if mkt_code == "0" else ("KOSDAQ" if mkt_code == "1" else "UNKNOWN")
        master[code6] = {
            "isin": row[0],
            "code": code6,
            "market": market,
            "name": row[3],
            "etf_flag": row[13],
            "sec_type": row[14],  # ST, EF, EN, RT ...
        }
    log.info("stock_mst 로드 완료: %d 종목", len(master))
    return master


def fetch_account_list(client: ShinhanIndiClient) -> List[Dict[str, str]]:
    """Query local `AccountList` to retrieve all accounts owned by the logged-in user."""
    log.info("보유 전 계좌 목록(AccountList) 조회 중...")
    res = client.request_tr("AccountList", multi_cols=2, is_local=True)
    if not res["ok"]:
        raise RuntimeError(f"AccountList 조회 실패: {res['error_message']} ({res['error_code']})")

    accounts: List[Dict[str, str]] = []
    seen = set()
    for row in res["multi"]:
        acct_no = re.sub(r"[^0-9]", "", row[0])
        acct_name = row[1]
        if not acct_no or acct_no in seen:
            continue
        seen.add(acct_no)
        accounts.append({"account_no": acct_no, "account_name": acct_name})

    log.info("조회된 계좌 수: %d개", len(accounts))
    for a in accounts:
        log.info("  - %s (%s)", a["account_no"], a["account_name"])
    return accounts


def fetch_account_products(client: ShinhanIndiClient, account_no: str) -> List[Dict[str, str]]:
    """Query `SAAA182QE` to discover product codes (e.g., 01, 21, ...) for an account."""
    res = client.request_tr(
        "SAAA182QE",
        inputs=[(0, account_no), (1, "1")],
        multi_cols=3,
    )
    products: List[Dict[str, str]] = []
    if not res["ok"]:
        log.debug("SAAA182QE(%s) skipped: %s", account_no, res["error_message"])
        return products
    for row in res["multi"]:
        if row[0]:
            products.append(
                {"product_code": row[0], "name": row[1], "parent_child": row[2]}
            )
    return products


def fetch_domestic_balance_saba609q1(
    client: ShinhanIndiClient,
    account_no: str,
    product_code: str,
    account_pw: str,
    stock_master: Dict[str, Dict[str, str]],
) -> Dict[str, Any]:
    """Query `SABA609Q1` (현물잔고조회) for domestic stocks + KRW cash."""
    res = client.request_tr(
        "SABA609Q1",
        inputs=[
            (0, account_no),
            (1, product_code),
            (2, account_pw),
            (3, "1"),  # 1: 매매기준
            (4, "1"),  # 1: 평균단가
            (5, "0"),  # 0: 전체
            (6, "0"),  # 0: 전체 OUTPUT
        ],
        single_cols=30,
        multi_cols=30,
    )
    if not res["ok"]:
        return {"ok": False, "error": f"{res['error_code']}: {res['error_message']}", "holdings": [], "cash_krw": "0"}

    so = res["single"]
    # Prefer D+2 estimated deposit if available, fallback to D+0 deposit
    cash_d0 = parse_decimal_str(so[2] if len(so) > 2 else "0")
    cash_d1 = parse_decimal_str(so[5] if len(so) > 5 else "0")
    cash_d2 = parse_decimal_str(so[8] if len(so) > 8 else "0")
    cash_krw = cash_d2 if Decimal(cash_d2) != 0 else (cash_d1 if Decimal(cash_d1) != 0 else cash_d0)

    holdings: List[Dict[str, Any]] = []
    for row in res["multi"]:
        raw_code = row[28] or row[0]  # MO[28] 단축코드, MO[0] 종목코드
        code6 = clean_kr_code(raw_code)
        if not code6:
            continue
        qty = parse_decimal_str(row[4])  # MO[4] 잔고수량
        if Decimal(qty) <= 0:
            # Check 결제일수량 MO[9] if 매매기준 잔고수량 is 0
            qty = parse_decimal_str(row[9])
        if Decimal(qty) <= 0:
            continue

        avg_price = parse_decimal_str(row[12])  # MO[12] 평균단가
        cur_price = parse_decimal_str(row[13])  # MO[13] 현재가
        eval_amt = parse_decimal_str(row[18])   # MO[18] 평가금액
        pnl_amt = parse_decimal_str(row[19])    # MO[19] 미실현손익금액
        pnl_rate = parse_decimal_str(row[20])   # MO[20] 손익률

        mst = stock_master.get(code6, {})
        holdings.append(
            {
                "scope": "DOMESTIC",
                "code": code6,
                "name": row[1] or mst.get("name", code6),
                "market": mst.get("market", "UNKNOWN"),  # KOSPI / KOSDAQ / UNKNOWN
                "sec_type": mst.get("sec_type", "ST"),
                "currency": "KRW",
                "quantity": qty,
                "average_price": avg_price,
                "current_price": cur_price,
                "eval_amount": eval_amt,
                "unrealized_pnl": pnl_amt,
                "unrealized_pnl_rate": pnl_rate,
                "product_code": product_code,
                "source_tr": "SABA609Q1",
            }
        )

    return {
        "ok": True,
        "cash_krw": cash_krw,
        "cash_d0": cash_d0,
        "cash_d2": cash_d2,
        "holdings": holdings,
    }


def fetch_domestic_balance_saba835q1(
    client: ShinhanIndiClient,
    account_no: str,
    product_code: str,
    account_pw: str,
    stock_master: Dict[str, Dict[str, str]],
) -> Dict[str, Any]:
    """Fallback `SABA835Q1` (현물상품 예수금 및 잔고현황 조회) for non-standard product codes."""
    res = client.request_tr(
        "SABA835Q1",
        inputs=[
            (0, account_no),
            (1, product_code),
            (2, account_pw),
            (3, "1"),  # 단가구분코드
        ],
        single_cols=14,
        multi_cols=17,
    )
    if not res["ok"]:
        return {"ok": False, "error": f"{res['error_code']}: {res['error_message']}", "holdings": [], "cash_krw": "0"}

    so = res["single"]
    cash_krw = parse_decimal_str(so[13] if len(so) > 13 and so[13] else (so[0] if so else "0"))
    holdings: List[Dict[str, Any]] = []
    for row in res["multi"]:
        code6 = clean_kr_code(row[0])
        if not code6:
            continue
        qty = parse_decimal_str(row[3])
        if Decimal(qty) <= 0:
            continue
        mst = stock_master.get(code6, {})
        holdings.append(
            {
                "scope": "DOMESTIC",
                "code": code6,
                "name": row[1] or mst.get("name", code6),
                "market": mst.get("market", "UNKNOWN"),
                "sec_type": mst.get("sec_type", "ST"),
                "currency": "KRW",
                "quantity": qty,
                "average_price": parse_decimal_str(row[7]),
                "current_price": parse_decimal_str(row[8]),
                "eval_amount": parse_decimal_str(row[12]),
                "unrealized_pnl": parse_decimal_str(row[13]),
                "unrealized_pnl_rate": parse_decimal_str(row[14]),
                "product_code": product_code,
                "source_tr": "SABA835Q1",
            }
        )
    return {"ok": True, "cash_krw": cash_krw, "holdings": holdings}


def fetch_overseas_balance(
    client: ShinhanIndiClient,
    account_no: str,
    account_pw: str,
    product_code: str = "01",
) -> Dict[str, Any]:
    """Query `SABB318Q1` (해외주식잔고) and `SABB319Q1` (통화별예수금)."""
    res = client.request_tr(
        "SABB318Q1",
        inputs=[
            (0, account_no),
            (1, product_code),
            (2, account_pw),
            (3, "0"),  # 0: 외화기준
            (4, "0"),  # 0: 전체 국가
            (5, "*"),  # *: 전체 해외시장
            (6, "1"),  # 1: 동일종목 합산
        ],
        multi_cols=26,
    )

    holdings: List[Dict[str, Any]] = []
    fx_rates: Dict[str, str] = {}
    err_msg: Optional[str] = None

    if not res["ok"]:
        err_msg = f"{res['error_code']}: {res['error_message']}"
    else:
        for row in res["multi"]:
            ticker = clean_str(row[1]).upper()  # MO[1] 단축코드
            if not ticker:
                continue
            qty = parse_decimal_str(row[9])  # MO[9] 잔고수량
            if Decimal(qty) <= 0:
                qty = parse_decimal_str(row[6])  # MO[6] 결제잔고
            if Decimal(qty) <= 0:
                continue

            ccy = clean_str(row[19]).upper() or "USD"
            fx_rate = parse_decimal_str(row[18])
            if Decimal(fx_rate) > 0 and ccy != "KRW":
                fx_rates[ccy] = fx_rate

            holdings.append(
                {
                    "scope": "OVERSEAS",
                    "code": ticker,
                    "gic_code": row[2],
                    "isin": row[3],
                    "name": row[5] or row[4] or ticker,
                    "name_en": row[4],
                    "country": row[0],
                    "market": row[20],  # NASDAQ, NYSE, AMEX, etc.
                    "currency": ccy,
                    "quantity": qty,
                    "average_price": parse_decimal_str(row[12]),
                    "current_price": parse_decimal_str(row[13]),
                    "eval_amount": parse_decimal_str(row[14]),
                    "unrealized_pnl": parse_decimal_str(row[15]),
                    "unrealized_pnl_rate": parse_decimal_str(row[16]),
                    "fx_rate": fx_rate,
                    "product_code": product_code,
                    "source_tr": "SABB318Q1",
                }
            )

    # Overseas per-currency cash balances (SABB319Q1)
    cash_by_ccy: Dict[str, str] = {}
    res_cash = client.request_tr(
        "SABB319Q1",
        inputs=[
            (0, account_no),
            (1, account_pw),
            (2, product_code),
        ],
        multi_cols=14,
    )
    if res_cash["ok"]:
        for row in res_cash["multi"]:
            ccy = clean_str(row[0]).upper()
            if not ccy or len(ccy) != 3:
                continue
            est_cash = parse_decimal_str(row[2])  # 추정예수금
            day_cash = parse_decimal_str(row[1])  # 당일예수금
            val = est_cash if Decimal(est_cash) != 0 else day_cash
            if Decimal(val) != 0:
                cash_by_ccy[ccy] = val
            fx = parse_decimal_str(row[10])  # 현재환율
            if Decimal(fx) > 0 and ccy != "KRW":
                fx_rates[ccy] = fx

    return {
        "ok": res["ok"],
        "error": err_msg,
        "holdings": holdings,
        "cash_by_ccy": cash_by_ccy,
        "fx_rates": fx_rates,
    }


def merge_holdings(items: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """
    Deduplicate / merge identical holdings across product codes or credit/cash buckets
    within the same account (weighted average cost).
    """
    merged: Dict[Tuple[str, str, str], Dict[str, Any]] = {}
    for h in items:
        key = (h["scope"], h["code"], h["currency"])
        qty = Decimal(h["quantity"])
        avg = Decimal(h["average_price"])
        if key not in merged:
            merged[key] = dict(h)
        else:
            prev = merged[key]
            prev_qty = Decimal(prev["quantity"])
            prev_avg = Decimal(prev["average_price"])
            new_qty = prev_qty + qty
            if new_qty > 0:
                new_avg = (prev_qty * prev_avg + qty * avg) / new_qty
            else:
                new_avg = Decimal("0")
            prev["quantity"] = parse_decimal_str(new_qty)
            prev["average_price"] = parse_decimal_str(new_avg)
            prev["eval_amount"] = parse_decimal_str(
                Decimal(prev.get("eval_amount", "0")) + Decimal(h.get("eval_amount", "0"))
            )
    return list(merged.values())


# ---------------------------------------------------------------------------
# Main Entrypoint
# ---------------------------------------------------------------------------
def main() -> int:
    parser = argparse.ArgumentParser(description="신한i indi 계좌 잔고 스냅샷 수집기 (32-bit)")
    parser.add_argument(
        "--output",
        default="shinhan_snapshot.json",
        help="출력 JSON 파일 경로 (기본값: shinhan_snapshot.json)",
    )
    parser.add_argument(
        "--close-indi",
        action="store_true",
        help="수집 완료 후 신한i indi 종료",
    )
    parser.add_argument(
        "--check-only",
        action="store_true",
        help="모듈 임포트 및 환경 설정만 점검하고 로그인/조회는 생략",
    )
    args = parser.parse_args()

    load_dotenv()

    if args.check_only:
        log.info("체크 모드: 32-bit Python=%s, pywin32/pythoncom 로드 정상", platform.architecture())
        return 0

    shinhan_id = clean_str(os.getenv("SHINHAN_ID"))
    shinhan_pw = clean_str(os.getenv("SHINHAN_PW"))
    cert_pw = clean_str(os.getenv("CERT_PW"))
    default_acct_pw = clean_str(os.getenv("ACCOUNT_PW"))
    acct_pw_map = parse_account_pw_map(os.getenv("ACCOUNT_PW_MAP", ""))
    indi_path = clean_str(os.getenv("SHINHAN_INDI_PATH")) or DEFAULT_INDI_PATH
    close_on_exit = args.close_indi or (clean_str(os.getenv("SHINHAN_CLOSE_ON_EXIT")).lower() == "true")

    missing = [
        k
        for k, v in [
            ("SHINHAN_ID", shinhan_id),
            ("SHINHAN_PW", shinhan_pw),
            ("CERT_PW", cert_pw),
            ("ACCOUNT_PW", default_acct_pw),
        ]
        if not v
    ]
    if missing:
        log.error(".env 파일에 필수 인증 정보가 누락되었습니다: %s", ", ".join(missing))
        return 1

    client = ShinhanIndiClient()
    try:
        client.connect_ocx()
        client.login(shinhan_id, shinhan_pw, cert_pw, indi_path)

        stock_master = fetch_stock_master(client)
        raw_accounts = fetch_account_list(client)

        all_fx_rates: Dict[str, str] = {}
        account_snapshots: List[Dict[str, Any]] = []

        for acct in raw_accounts:
            acct_no = acct["account_no"]
            acct_name = acct["account_name"] or f"신한계좌 {acct_no}"
            acct_pw = acct_pw_map.get(acct_no, default_acct_pw)

            log.info("계좌 조회 중: %s (%s)", acct_no, acct_name)
            products = fetch_account_products(client, acct_no)
            acct_group = classify_account_group(acct_name, products)

            # Determine candidate equity product codes
            candidate_codes: List[str] = []
            for p in products:
                code = p["product_code"]
                if code and code not in SKIP_EQUITY_PRODUCT_CODES and code not in candidate_codes:
                    candidate_codes.append(code)
            if "01" not in candidate_codes:
                candidate_codes.insert(0, "01")

            dom_holdings: List[Dict[str, Any]] = []
            cash_balances: Dict[str, str] = {}
            warnings: List[str] = []

            for pcode in candidate_codes:
                dom = fetch_domestic_balance_saba609q1(client, acct_no, pcode, acct_pw, stock_master)
                if dom["ok"]:
                    dom_holdings.extend(dom["holdings"])
                    if Decimal(dom["cash_krw"]) != 0:
                        prev_krw = Decimal(cash_balances.get("KRW", "0"))
                        cash_balances["KRW"] = parse_decimal_str(prev_krw + Decimal(dom["cash_krw"]))
                else:
                    # Try SABA835Q1 fallback for ISA / pension / spot-product codes
                    alt = fetch_domestic_balance_saba835q1(client, acct_no, pcode, acct_pw, stock_master)
                    if alt["ok"]:
                        dom_holdings.extend(alt["holdings"])
                        if Decimal(alt["cash_krw"]) != 0:
                            prev_krw = Decimal(cash_balances.get("KRW", "0"))
                            cash_balances["KRW"] = parse_decimal_str(prev_krw + Decimal(alt["cash_krw"]))
                    else:
                        warnings.append(f"국내잔고({pcode}): {dom['error']}")

            # Query overseas holdings & cash
            ovs = fetch_overseas_balance(client, acct_no, acct_pw, product_code="01")
            if not ovs["ok"] and ovs["error"]:
                warnings.append(f"해외잔고: {ovs['error']}")
            for ccy, amt in ovs["cash_by_ccy"].items():
                prev_amt = Decimal(cash_balances.get(ccy, "0"))
                cash_balances[ccy] = parse_decimal_str(prev_amt + Decimal(amt))
            all_fx_rates.update(ovs["fx_rates"])

            merged_dom = merge_holdings(dom_holdings)
            merged_ovs = merge_holdings(ovs["holdings"])

            log.info(
                "  -> %s [%s] 국내 %d종목, 해외 %d종목, 예수금=%s",
                acct_no,
                acct_group,
                len(merged_dom),
                len(merged_ovs),
                cash_balances,
            )

            account_snapshots.append(
                {
                    "account_no": acct_no,
                    "account_name": acct_name,
                    "account_group": acct_group,
                    "products": products,
                    "cash_balances": cash_balances,
                    "domestic_holdings": merged_dom,
                    "overseas_holdings": merged_ovs,
                    "warnings": warnings,
                }
            )

        now_utc = dt.datetime.now(dt.timezone.utc)
        now_local = dt.datetime.now()
        snapshot = {
            "schema_version": 1,
            "source": "shinhan_indi",
            "fetched_at_utc": now_utc.strftime("%Y-%m-%dT%H:%M:%S.000Z"),
            "snapshot_date": now_local.strftime("%Y-%m-%d"),
            "stock_master_count": len(stock_master),
            "fx_rates": all_fx_rates,
            "accounts": account_snapshots,
        }

        out_path = Path(args.output).resolve()
        out_path.write_text(json.dumps(snapshot, ensure_ascii=False, indent=2), encoding="utf-8")
        log.info("스냅샷 저장 완료: %s (계좌 %d개)", out_path, len(account_snapshots))
        return 0
    except Exception as exc:
        log.error("수집 중 오류 발생: %s", exc)
        return 1
    finally:
        client.close(close_indi=close_on_exit)


if __name__ == "__main__":
    sys.exit(main())
