"""
sync_wealthfolio.py (64-bit Python / .venv)

fetch_shinhan.py가 생성한 shinhan_snapshot.json을 읽어
로컬 Wealthfolio SQLite DB에 안전하고 멱등하게 동기화합니다.

주요 기능:
1. Wealthfolio 3.x profiles.json 기반 DB 경로 자동 탐지 (legacy wealthfolio.db 폴백 지원)
2. DB 쓰기 전 Wealthfolio.exe 실행 여부 확인 및 안전 종료 (또는 경고 중단)
3. SQLite Online Backup API를 이용한 타임스탬프 자동 백업 (backups/wealthfolio_YYYYMMDD_HHMMSS.db)
4. 국내 6자리 종목코드 코스피(.KS/XKRX) · 코스닥(.KQ/XKOS) 자동 판별 및 해외 거래소 MIC 매핑
5. accounts / assets / activities / quotes 테이블 멱등 동기화 (중복 누적 방지)

실행 예:
    .venv\\Scripts\\python.exe sync_wealthfolio.py
    .venv\\Scripts\\python.exe sync_wealthfolio.py --dry-run
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import logging
import os
import re
import sqlite3
import sys
import time
import uuid
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import psutil
import requests
from dotenv import load_dotenv
from tabulate import tabulate

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("sync_wealthfolio")

SOURCE_SYSTEM = "shinhan_indi"
PLATFORM_NAME = "신한투자증권"
PLATFORM_URL = "https://www.shinhansec.com"
KRX_CACHE_FILE = Path("krx_market_cache.json")
KRX_CACHE_TTL_DAYS = 7


# ---------------------------------------------------------------------------
# Numeric & Timestamp Utilities
# ---------------------------------------------------------------------------
def utc_now_rfc3339() -> str:
    return dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%S.000Z")


def to_decimal(val: Any, default: str = "0") -> Decimal:
    if val is None:
        return Decimal(default)
    s = str(val).strip().replace(",", "")
    if not s:
        return Decimal(default)
    try:
        return Decimal(s)
    except InvalidOperation:
        return Decimal(default)


def dec_str(d: Decimal, places: Optional[int] = None) -> str:
    if places is not None:
        q = Decimal("1") if places == 0 else Decimal("1." + "0" * places)
        d = d.quantize(q, rounding=ROUND_HALF_UP)
    s = format(d.normalize(), "f")
    if "." in s:
        s = s.rstrip("0").rstrip(".")
    return s or "0"


def new_uuid() -> str:
    return str(uuid.uuid4())


# ---------------------------------------------------------------------------
# Wealthfolio DB Path Discovery, Process Guard & Backup
# ---------------------------------------------------------------------------
def resolve_wealthfolio_db_path(cli_path: Optional[str] = None) -> Path:
    if cli_path:
        p = Path(os.path.expandvars(cli_path)).expanduser().resolve()
        if not p.exists():
            raise FileNotFoundError(f"지정한 Wealthfolio DB를 찾을 수 없습니다: {p}")
        return p

    env_path = (os.getenv("WEALTHFOLIO_DB_PATH") or "").strip()
    if env_path:
        p = Path(os.path.expandvars(env_path)).expanduser().resolve()
        if not p.exists():
            raise FileNotFoundError(f".env의 WEALTHFOLIO_DB_PATH 파일을 찾을 수 없습니다: {p}")
        return p

    appdata = os.environ.get("APPDATA", "")
    wf_root = Path(appdata) / "com.teymz.wealthfolio"

    # Wealthfolio 3.x profile layout
    profiles_json = wf_root / "profiles.json"
    if profiles_json.exists():
        try:
            pdata = json.loads(profiles_json.read_text(encoding="utf-8"))
            default_id = pdata.get("defaultProfileId")
            if default_id:
                candidate = wf_root / "profiles" / default_id / "app.db"
                if candidate.exists():
                    return candidate
            for prof in pdata.get("profiles", []):
                pid = prof.get("id")
                if pid:
                    candidate = wf_root / "profiles" / pid / "app.db"
                    if candidate.exists():
                        return candidate
        except Exception as exc:
            log.warning("profiles.json 파싱 실패: %s", exc)

    # Legacy Wealthfolio layout
    legacy = wf_root / "wealthfolio.db"
    if legacy.exists():
        return legacy

    raise FileNotFoundError(
        f"Wealthfolio SQLite DB를 찾을 수 없습니다.\n"
        f"확인한 경로:\n"
        f"  - {wf_root / 'profiles.json'}\n"
        f"  - {legacy}\n"
        f"Wealthfolio 앱을 최소 1회 실행해 초기 DB를 생성한 뒤 다시 시도하세요."
    )


def ensure_wealthfolio_closed(auto_kill: bool = True) -> None:
    """Detect running Wealthfolio.exe and either gracefully terminate it or abort."""
    running = []
    for proc in psutil.process_iter(["pid", "name"]):
        try:
            name = (proc.info.get("name") or "").lower()
            if name == "wealthfolio.exe":
                running.append(proc)
        except (psutil.NoSuchProcess, psutil.AccessDenied):
            continue

    if not running:
        log.info("Wealthfolio 프로세스 미실행 확인 완료.")
        return

    pids = [p.pid for p in running]
    if not auto_kill:
        raise RuntimeError(
            f"Wealthfolio.exe가 현재 실행 중입니다 (PID={pids}). "
            f"DB 손상을 방지하기 위해 Wealthfolio를 종료한 뒤 다시 실행하거나 "
            f".env에서 WEALTHFOLIO_AUTO_KILL=true로 설정하세요."
        )

    log.info("실행 중인 Wealthfolio.exe (PID=%s) 안전 종료 시도 중...", pids)
    for p in running:
        try:
            p.terminate()
        except (psutil.NoSuchProcess, psutil.AccessDenied):
            pass

    _, alive = psutil.wait_procs(running, timeout=10)
    if alive:
        log.warning("일부 Wealthfolio 프로세스가 종료되지 않아 강제 종료합니다: %s", [p.pid for p in alive])
        for p in alive:
            try:
                p.kill()
            except (psutil.NoSuchProcess, psutil.AccessDenied):
                pass
        psutil.wait_procs(alive, timeout=5)

    # Brief wait so Windows/SQLite releases file handles & WAL locks
    time.sleep(1.0)
    log.info("Wealthfolio.exe 종료 완료.")


def backup_database(db_path: Path, backup_dir: Path) -> Path:
    """Create a self-contained SQLite backup in backups/wealthfolio_YYYYMMDD_HHMMSS.db."""
    backup_dir.mkdir(parents=True, exist_ok=True)
    ts = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    dst_path = backup_dir / f"wealthfolio_{ts}.db"

    src_con = sqlite3.connect(f"file:{db_path}?mode=ro", uri=True)
    dst_con = sqlite3.connect(str(dst_path))
    try:
        src_con.backup(dst_con)
    finally:
        dst_con.close()
        src_con.close()

    log.info("DB 자동 백업 완료: %s (%.1f KB)", dst_path, dst_path.stat().st_size / 1024)
    return dst_path


# ---------------------------------------------------------------------------
# Domestic KOSPI/KOSDAQ & Overseas Exchange Symbol Resolution
# ---------------------------------------------------------------------------
class KRXMarketResolver:
    """Resolves 6-digit Korean stock/ETF codes to KOSPI (.KS/XKRX) or KOSDAQ (.KQ/XKOS)."""

    def __init__(self, cache_path: Path = KRX_CACHE_FILE) -> None:
        self.cache_path = cache_path
        self._cache: Dict[str, str] = {}
        self._loaded_fdr = False
        self._load_cache()

    def _load_cache(self) -> None:
        if not self.cache_path.exists():
            return
        try:
            data = json.loads(self.cache_path.read_text(encoding="utf-8"))
            saved_at = dt.datetime.fromisoformat(data.get("updated_at", "2000-01-01"))
            if (dt.datetime.now() - saved_at).days <= KRX_CACHE_TTL_DAYS:
                self._cache = data.get("markets", {})
        except Exception:
            self._cache = {}

    def _save_cache(self) -> None:
        try:
            payload = {
                "updated_at": dt.datetime.now().isoformat(),
                "markets": self._cache,
            }
            self.cache_path.write_text(
                json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8"
            )
        except Exception as exc:
            log.debug("KRX 캐시 저장 실패: %s", exc)

    def _load_fdr_listings(self) -> None:
        if self._loaded_fdr:
            return
        self._loaded_fdr = True
        try:
            import FinanceDataReader as fdr  # type: ignore

            log.info("FinanceDataReader로 KRX 상장종목 시장구분(KOSPI/KOSDAQ) 조회 중...")
            for listing_key, default_mkt in [("KRX", None), ("ETF/KR", "KOSPI")]:
                try:
                    df = fdr.StockListing(listing_key)
                    if df is None or df.empty:
                        continue
                    code_col = next((c for c in ("Code", "Symbol") if c in df.columns), None)
                    mkt_col = "Market" if "Market" in df.columns else None
                    if not code_col:
                        continue
                    for _, row in df.iterrows():
                        code = str(row[code_col]).strip().zfill(6)
                        mkt = str(row[mkt_col]).upper() if mkt_col else (default_mkt or "KOSPI")
                        if "KOSDAQ" in mkt:
                            self._cache[code] = "KOSDAQ"
                        elif "KOSPI" in mkt or listing_key == "ETF/KR":
                            self._cache[code] = "KOSPI"
                except Exception as exc:
                    log.debug("fdr.StockListing(%s) 스킵: %s", listing_key, exc)
            self._save_cache()
        except Exception as exc:
            log.warning("FinanceDataReader 로드 실패 (폴백 사용): %s", exc)

    def _lookup_naver(self, code6: str) -> Optional[str]:
        try:
            resp = requests.get(
                f"https://finance.naver.com/item/main.naver?code={code6}",
                headers={"User-Agent": "Mozilla/5.0"},
                timeout=5,
            )
            if resp.status_code == 200:
                html = resp.text
                if 'class="kosdaq"' in html or "alt=\"코스닥\"" in html:
                    return "KOSDAQ"
                if 'class="kospi"' in html or "alt=\"코스피\"" in html:
                    return "KOSPI"
        except Exception:
            pass
        return None

    def resolve(self, code6: str, hint_market: str = "") -> Tuple[str, str, str]:
        """Returns (market_name, yahoo_symbol, exchange_mic)."""
        code6 = code6.strip().zfill(6) if code6.strip().isdigit() else code6.strip().upper()
        hint = (hint_market or "").upper()

        market: Optional[str] = None
        if hint in ("KOSPI", "KOSDAQ"):
            market = hint
            if self._cache.get(code6) != market:
                self._cache[code6] = market
                self._save_cache()
        elif code6 in self._cache:
            market = self._cache[code6]
        else:
            self._load_fdr_listings()
            market = self._cache.get(code6)
            if not market:
                market = self._lookup_naver(code6)
                if market:
                    self._cache[code6] = market
                    self._save_cache()

        if market == "KOSDAQ":
            return "KOSDAQ", f"{code6}.KQ", "XKOS"
        if market != "KOSPI":
            log.warning("국내 종목 %s의 시장구분을 판별할 수 없어 기본값 KOSPI(.KS)로 매핑합니다.", code6)
        return "KOSPI", f"{code6}.KS", "XKRX"


def resolve_overseas_symbol(
    ticker: str, market_name: str, country: str, currency: str
) -> Tuple[str, str, str]:
    """
    Resolve overseas ticker to (canonical_symbol, yahoo_symbol, exchange_mic)
    following Wealthfolio 3.13.1 conventions.
    """
    raw = ticker.strip().upper()
    mkt = (market_name or "").upper()
    ctry = (country or "").upper()
    ccy = (currency or "USD").upper()

    # Japan
    if ccy == "JPY" or "TOKYO" in mkt or "TSE" in mkt or "일본" in ctry or "JP" in mkt:
        base = raw.removesuffix(".T")
        return base, f"{base}.T", "XTKS"

    # Hong Kong
    if ccy == "HKD" or "HK" in mkt or "홍콩" in ctry:
        base = raw.removesuffix(".HK").lstrip("0").zfill(4) if raw.removesuffix(".HK").isdigit() else raw.removesuffix(".HK")
        return base, f"{base}.HK", "XHKG"

    # China (Shanghai / Shenzhen)
    if ccy in ("CNY", "CNH") or "중국" in ctry:
        if "SHEN" in mkt or "SZ" in mkt or "심천" in mkt:
            base = raw.removesuffix(".SZ")
            return base, f"{base}.SZ", "XSHE"
        base = raw.removesuffix(".SS")
        return base, f"{base}.SS", "XSHG"

    # UK
    if ccy == "GBP" or "LSE" in mkt or "LONDON" in mkt or "영국" in ctry:
        base = raw.removesuffix(".L")
        return base, f"{base}.L", "XLON"

    # US (NASDAQ / NYSE / AMEX / ARCA)
    # Yahoo Finance uses hyphens for US share classes (e.g. BRK.B -> BRK-B)
    yahoo_sym = raw.replace(".", "-")
    if any(k in mkt for k in ("NYSE", "NYS", "뉴욕")):
        mic = "XNYS"
    elif any(k in mkt for k in ("AMEX", "AMS", "ARCA", "아멕스")):
        mic = "ARCX"
    else:
        mic = "XNAS"
    return yahoo_sym, yahoo_sym, mic


# ---------------------------------------------------------------------------
# Wealthfolio SQLite Synchronization Engine
# ---------------------------------------------------------------------------
class WealthfolioSyncer:
    def __init__(self, db_path: Path, dry_run: bool = False) -> None:
        self.db_path = db_path
        self.dry_run = dry_run
        self.krx = KRXMarketResolver()
        self.stats = {
            "accounts_created": 0,
            "accounts_updated": 0,
            "assets_created": 0,
            "activities_inserted": 0,
            "activities_updated": 0,
            "activities_unchanged": 0,
            "activities_deleted": 0,
            "quotes_upserted": 0,
        }

    def sync(self, snapshot: Dict[str, Any], include_empty_accounts: bool = False) -> List[List[str]]:
        snapshot_date = snapshot.get("snapshot_date") or dt.datetime.now().strftime("%Y-%m-%d")
        activity_date_iso = f"{snapshot_date}T00:00:00.000Z"
        now_iso = utc_now_rfc3339()

        con = sqlite3.connect(str(self.db_path))
        con.row_factory = sqlite3.Row
        con.execute("PRAGMA foreign_keys = ON;")

        summary_rows: List[List[str]] = []

        try:
            cur = con.cursor()
            cur.execute("BEGIN IMMEDIATE;")

            platform_id = self._ensure_platform(cur)

            # Upsert FX rates (e.g. USD/KRW)
            fx_rates: Dict[str, str] = snapshot.get("fx_rates", {})
            for ccy, rate_str in fx_rates.items():
                ccy = ccy.upper()
                rate_dec = to_decimal(rate_str)
                if ccy == "KRW" or rate_dec <= 0:
                    continue
                fx_asset_id = self._ensure_fx_asset(cur, ccy, now_iso)
                self._upsert_quote(
                    cur,
                    asset_id=fx_asset_id,
                    day=snapshot_date,
                    close_price=dec_str(rate_dec, 4),
                    currency="KRW",
                    now_iso=now_iso,
                )

            for acct in snapshot.get("accounts", []):
                acct_no = str(acct["account_no"]).strip()
                acct_name = (acct.get("account_name") or f"신한 {acct_no}").strip()
                acct_group = (acct.get("account_group") or "신한투자증권").strip()
                dom_holdings = acct.get("domestic_holdings", [])
                ovs_holdings = acct.get("overseas_holdings", [])
                cash_balances: Dict[str, str] = acct.get("cash_balances", {})

                has_cash = any(to_decimal(v) > 0 for v in cash_balances.values())
                has_holdings = bool(dom_holdings or ovs_holdings)
                if not has_holdings and not has_cash and not include_empty_accounts:
                    log.info("빈 계좌 스킵 (잔고/예수금 없음): %s (%s)", acct_no, acct_name)
                    continue

                account_id = self._ensure_account(
                    cur,
                    platform_id=platform_id,
                    account_no=acct_no,
                    account_name=acct_name,
                    account_group=acct_group,
                    now_iso=now_iso,
                )

                desired_activities: Dict[str, Dict[str, Any]] = {}
                cost_basis_by_ccy: Dict[str, Decimal] = {}

                # 1) Domestic holdings
                for h in dom_holdings:
                    qty = to_decimal(h.get("quantity"))
                    if qty <= 0:
                        continue
                    avg_price = to_decimal(h.get("average_price"))
                    cur_price = to_decimal(h.get("current_price"))
                    code6 = str(h.get("code", "")).strip()
                    name = (h.get("name") or code6).strip()
                    sec_type = (h.get("sec_type") or "ST").upper()

                    mkt_name, yahoo_sym, mic = self.krx.resolve(code6, h.get("market", ""))
                    asset_id, inst_key = self._ensure_equity_asset(
                        cur,
                        symbol=code6,
                        name=name,
                        quote_ccy="KRW",
                        mic=mic,
                        yahoo_symbol=yahoo_sym,
                        is_etf=(sec_type in ("EF", "EN", "FE")),
                        now_iso=now_iso,
                    )

                    if cur_price > 0:
                        self._upsert_quote(
                            cur,
                            asset_id=asset_id,
                            day=snapshot_date,
                            close_price=dec_str(cur_price, 2),
                            currency="KRW",
                            now_iso=now_iso,
                        )

                    amount = (qty * avg_price).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
                    cost_basis_by_ccy["KRW"] = cost_basis_by_ccy.get("KRW", Decimal("0")) + amount

                    idem_key = f"{SOURCE_SYSTEM}:{acct_no}:holding:{inst_key}"
                    desired_activities[idem_key] = {
                        "asset_id": asset_id,
                        "activity_type": "BUY",
                        "quantity": dec_str(qty),
                        "unit_price": dec_str(avg_price, 4),
                        "amount": dec_str(amount, 2),
                        "fee": "0",
                        "currency": "KRW",
                        "fx_rate": None,
                        "notes": f"[신한i indi 자동동기화] {name} ({yahoo_sym})",
                        "source_record_id": f"holding:{inst_key}",
                    }

                    summary_rows.append(
                        [
                            f"{acct_name} ({acct_no[-4:]})",
                            mkt_name,
                            yahoo_sym,
                            name,
                            dec_str(qty),
                            f"{dec_str(avg_price, 0)} KRW",
                            f"{dec_str(cur_price, 0)} KRW" if cur_price > 0 else "-",
                        ]
                    )

                # 2) Overseas holdings
                for h in ovs_holdings:
                    qty = to_decimal(h.get("quantity"))
                    if qty <= 0:
                        continue
                    avg_price = to_decimal(h.get("average_price"))
                    cur_price = to_decimal(h.get("current_price"))
                    ccy = (h.get("currency") or "USD").upper()
                    ticker = str(h.get("code", "")).strip().upper()
                    name = (h.get("name") or h.get("name_en") or ticker).strip()
                    fx_rate_dec = to_decimal(h.get("fx_rate"))

                    canon_sym, yahoo_sym, mic = resolve_overseas_symbol(
                        ticker=ticker,
                        market_name=h.get("market", ""),
                        country=h.get("country", ""),
                        currency=ccy,
                    )
                    asset_id, inst_key = self._ensure_equity_asset(
                        cur,
                        symbol=canon_sym,
                        name=name,
                        quote_ccy=ccy,
                        mic=mic,
                        yahoo_symbol=yahoo_sym,
                        is_etf=False,
                        now_iso=now_iso,
                    )

                    if cur_price > 0:
                        self._upsert_quote(
                            cur,
                            asset_id=asset_id,
                            day=snapshot_date,
                            close_price=dec_str(cur_price, 4),
                            currency=ccy,
                            now_iso=now_iso,
                        )

                    if ccy != "KRW" and fx_rate_dec > 0:
                        fx_asset_id = self._ensure_fx_asset(cur, ccy, now_iso)
                        self._upsert_quote(
                            cur,
                            asset_id=fx_asset_id,
                            day=snapshot_date,
                            close_price=dec_str(fx_rate_dec, 4),
                            currency="KRW",
                            now_iso=now_iso,
                        )

                    amount = (qty * avg_price).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
                    cost_basis_by_ccy[ccy] = cost_basis_by_ccy.get(ccy, Decimal("0")) + amount

                    idem_key = f"{SOURCE_SYSTEM}:{acct_no}:holding:{inst_key}"
                    desired_activities[idem_key] = {
                        "asset_id": asset_id,
                        "activity_type": "BUY",
                        "quantity": dec_str(qty),
                        "unit_price": dec_str(avg_price, 4),
                        "amount": dec_str(amount, 4),
                        "fee": "0",
                        "currency": ccy,
                        "fx_rate": dec_str(fx_rate_dec, 4) if fx_rate_dec > 0 else None,
                        "notes": f"[신한i indi 자동동기화] {name} ({yahoo_sym})",
                        "source_record_id": f"holding:{inst_key}",
                    }

                    summary_rows.append(
                        [
                            f"{acct_name} ({acct_no[-4:]})",
                            h.get("market") or mic,
                            yahoo_sym,
                            name,
                            dec_str(qty),
                            f"{dec_str(avg_price, 2)} {ccy}",
                            f"{dec_str(cur_price, 2)} {ccy}" if cur_price > 0 else "-",
                        ]
                    )

                # 3) Funding DEPOSIT per currency so cash balances match Shinhan 예수금
                all_ccys = set(cost_basis_by_ccy.keys()) | {
                    k.upper() for k in cash_balances.keys()
                }
                for ccy in sorted(all_ccys):
                    cost_sum = cost_basis_by_ccy.get(ccy, Decimal("0"))
                    cash_val = to_decimal(cash_balances.get(ccy, "0"))
                    deposit_amt = cost_sum + cash_val
                    if deposit_amt <= 0:
                        continue
                    places = 2 if ccy == "KRW" else 4
                    idem_key = f"{SOURCE_SYSTEM}:{acct_no}:cash:{ccy}"
                    desired_activities[idem_key] = {
                        "asset_id": None,
                        "activity_type": "DEPOSIT",
                        "quantity": None,
                        "unit_price": None,
                        "amount": dec_str(deposit_amt, places),
                        "fee": "0",
                        "currency": ccy,
                        "fx_rate": None,
                        "notes": (
                            f"[신한i indi 자동동기화] {ccy} 매입원금({dec_str(cost_sum, places)}) + "
                            f"예수금({dec_str(cash_val, places)})"
                        ),
                        "source_record_id": f"cash:{ccy}",
                    }
                    if cash_val != 0:
                        summary_rows.append(
                            [
                                f"{acct_name} ({acct_no[-4:]})",
                                "CASH",
                                ccy,
                                f"예수금 ({ccy})",
                                "-",
                                "-",
                                f"{dec_str(cash_val, 0 if ccy == 'KRW' else 2)} {ccy}",
                            ]
                        )

                # 4) Reconcile desired vs existing shinhan_indi activities in this account
                self._reconcile_account_activities(
                    cur,
                    account_id=account_id,
                    desired=desired_activities,
                    activity_date_iso=activity_date_iso,
                    now_iso=now_iso,
                )

            if self.dry_run:
                con.rollback()
                log.info("[DRY-RUN] 변경사항을 롤백했습니다 (실제 DB 수정 없음).")
            else:
                con.commit()
                log.info("Wealthfolio DB 커밋 완료.")
        except Exception:
            con.rollback()
            raise
        finally:
            con.close()

        return summary_rows

    def _ensure_platform(self, cur: sqlite3.Cursor) -> str:
        row = cur.execute(
            "SELECT id FROM platforms WHERE external_id = ? OR name = ?",
            (SOURCE_SYSTEM, PLATFORM_NAME),
        ).fetchone()
        if row:
            return row["id"]

        pid = new_uuid()
        cur.execute(
            """
            INSERT INTO platforms (id, name, url, external_id, kind, website_url)
            VALUES (?, ?, ?, ?, 'BROKERAGE', ?)
            """,
            (pid, PLATFORM_NAME, PLATFORM_URL, SOURCE_SYSTEM, PLATFORM_URL),
        )
        return pid

    def _ensure_account(
        self,
        cur: sqlite3.Cursor,
        platform_id: str,
        account_no: str,
        account_name: str,
        account_group: str,
        now_iso: str,
    ) -> str:
        row = cur.execute(
            """
            SELECT id, name, "group", tracking_mode, platform_id
            FROM accounts
            WHERE (provider = ? AND provider_account_id = ?)
               OR account_number = ?
            """,
            (SOURCE_SYSTEM, account_no, account_no),
        ).fetchone()

        display_name = f"신한 {account_name} ({account_no[-4:]})" if "신한" not in account_name else f"{account_name} ({account_no[-4:]})"

        if row:
            aid = row["id"]
            if (
                row["tracking_mode"] != "TRANSACTIONS"
                or row["platform_id"] != platform_id
                or row["group"] != account_group
            ):
                cur.execute(
                    """
                    UPDATE accounts
                    SET tracking_mode = 'TRANSACTIONS',
                        platform_id = ?,
                        "group" = ?,
                        provider = ?,
                        provider_account_id = ?,
                        account_number = ?,
                        updated_at = ?
                    WHERE id = ?
                    """,
                    (platform_id, account_group, SOURCE_SYSTEM, account_no, account_no, now_iso, aid),
                )
                self.stats["accounts_updated"] += 1
            return aid

        aid = new_uuid()
        cur.execute(
            """
            INSERT INTO accounts (
                id, name, account_type, "group", currency,
                is_default, is_active, created_at, updated_at,
                platform_id, account_number, provider, provider_account_id,
                tracking_mode, is_archived
            ) VALUES (?, ?, 'SECURITIES', ?, 'KRW', 0, 1, ?, ?, ?, ?, ?, ?, 'TRANSACTIONS', 0)
            """,
            (
                aid,
                display_name,
                account_group,
                now_iso,
                now_iso,
                platform_id,
                account_no,
                SOURCE_SYSTEM,
                account_no,
            ),
        )
        self.stats["accounts_created"] += 1
        return aid

    def _ensure_equity_asset(
        self,
        cur: sqlite3.Cursor,
        symbol: str,
        name: str,
        quote_ccy: str,
        mic: str,
        yahoo_symbol: str,
        is_etf: bool,
        now_iso: str,
    ) -> Tuple[str, str]:
        inst_key = f"EQUITY:{symbol}@{mic}"
        row = cur.execute(
            "SELECT id, name FROM assets WHERE instrument_key = ?",
            (inst_key,),
        ).fetchone()
        if row:
            aid = row["id"]
            if not row["name"] and name:
                cur.execute(
                    "UPDATE assets SET name = ?, updated_at = ? WHERE id = ?",
                    (name, now_iso, aid),
                )
            return aid, inst_key

        provider_config = json.dumps(
            {
                "preferred_provider": "YAHOO",
                "overrides": {
                    "YAHOO": {
                        "type": "equity_symbol",
                        "symbol": yahoo_symbol,
                    }
                },
            },
            ensure_ascii=False,
        )

        aid = new_uuid()
        cur.execute(
            """
            INSERT INTO assets (
                id, kind, name, display_code, is_active,
                quote_mode, quote_ccy,
                instrument_type, instrument_symbol, instrument_exchange_mic,
                provider_config, created_at, updated_at
            ) VALUES (?, 'INVESTMENT', ?, ?, 1, 'MARKET', ?, 'EQUITY', ?, ?, ?, ?, ?)
            """,
            (aid, name, symbol, quote_ccy, symbol, mic, provider_config, now_iso, now_iso),
        )
        cur.execute(
            """
            INSERT OR IGNORE INTO quote_sync_state (
                asset_id, data_source, sync_priority, created_at, updated_at
            ) VALUES (?, 'YAHOO', 1, ?, ?)
            """,
            (aid, now_iso, now_iso),
        )

        # Optionally assign Wealthfolio system instrument_type taxonomy if present
        cat_id = "ETP" if is_etf else "EQUITY_SECURITY"
        cat_exists = cur.execute(
            "SELECT 1 FROM taxonomy_categories WHERE taxonomy_id = 'instrument_type' AND id = ?",
            (cat_id,),
        ).fetchone()
        if cat_exists:
            cur.execute(
                """
                INSERT OR IGNORE INTO asset_taxonomy_assignments (
                    id, asset_id, taxonomy_id, category_id, weight, source, created_at, updated_at
                ) VALUES (?, ?, 'instrument_type', ?, 10000, 'auto', ?, ?)
                """,
                (new_uuid(), aid, cat_id, now_iso, now_iso),
            )

        self.stats["assets_created"] += 1
        return aid, inst_key

    def _ensure_fx_asset(self, cur: sqlite3.Cursor, base_ccy: str, now_iso: str) -> str:
        inst_key = f"FX:{base_ccy}/KRW"
        row = cur.execute(
            "SELECT id FROM assets WHERE instrument_key = ?",
            (inst_key,),
        ).fetchone()
        if row:
            return row["id"]

        provider_config = json.dumps(
            {
                "preferred_provider": "YAHOO",
                "overrides": {
                    "YAHOO": {
                        "type": "fx_symbol",
                        "symbol": f"{base_ccy}KRW=X",
                    }
                },
            },
            ensure_ascii=False,
        )
        aid = new_uuid()
        cur.execute(
            """
            INSERT INTO assets (
                id, kind, name, display_code, is_active,
                quote_mode, quote_ccy,
                instrument_type, instrument_symbol, instrument_exchange_mic,
                provider_config, created_at, updated_at
            ) VALUES (?, 'FX', ?, ?, 1, 'MARKET', 'KRW', 'FX', ?, NULL, ?, ?, ?)
            """,
            (aid, f"{base_ccy}/KRW", f"{base_ccy}/KRW", base_ccy, provider_config, now_iso, now_iso),
        )
        cur.execute(
            """
            INSERT OR IGNORE INTO quote_sync_state (
                asset_id, data_source, sync_priority, created_at, updated_at
            ) VALUES (?, 'YAHOO', 1, ?, ?)
            """,
            (aid, now_iso, now_iso),
        )
        self.stats["assets_created"] += 1
        return aid

    def _upsert_quote(
        self,
        cur: sqlite3.Cursor,
        asset_id: str,
        day: str,
        close_price: str,
        currency: str,
        now_iso: str,
    ) -> None:
        cur.execute(
            """
            INSERT INTO quotes (
                id, asset_id, day, source, close, adjclose, currency, notes, created_at, timestamp
            ) VALUES (?, ?, ?, 'MANUAL', ?, ?, ?, 'Shinhan i indi snapshot', ?, ?)
            ON CONFLICT(asset_id, day, source) DO UPDATE SET
                close = excluded.close,
                adjclose = excluded.adjclose,
                currency = excluded.currency,
                timestamp = excluded.timestamp
            """,
            (new_uuid(), asset_id, day, close_price, close_price, currency, now_iso, now_iso),
        )
        self.stats["quotes_upserted"] += 1

    def _reconcile_account_activities(
        self,
        cur: sqlite3.Cursor,
        account_id: str,
        desired: Dict[str, Dict[str, Any]],
        activity_date_iso: str,
        now_iso: str,
    ) -> None:
        existing_rows = cur.execute(
            """
            SELECT id, idempotency_key, asset_id, activity_type,
                   quantity, unit_price, amount, fee, currency, fx_rate, notes
            FROM activities
            WHERE account_id = ? AND source_system = ?
            """,
            (account_id, SOURCE_SYSTEM),
        ).fetchall()

        existing_by_key = {
            r["idempotency_key"]: r for r in existing_rows if r["idempotency_key"]
        }

        # Delete stale shinhan_indi rows no longer present in snapshot
        for key, row in existing_by_key.items():
            if key not in desired:
                cur.execute("DELETE FROM activities WHERE id = ?", (row["id"],))
                self.stats["activities_deleted"] += 1

        # Insert or update desired rows
        for idem_key, spec in desired.items():
            prev = existing_by_key.get(idem_key)
            if prev is not None:
                same = (
                    prev["asset_id"] == spec["asset_id"]
                    and prev["activity_type"] == spec["activity_type"]
                    and prev["quantity"] == spec["quantity"]
                    and prev["unit_price"] == spec["unit_price"]
                    and prev["amount"] == spec["amount"]
                    and prev["fee"] == spec["fee"]
                    and prev["currency"] == spec["currency"]
                    and prev["fx_rate"] == spec["fx_rate"]
                )
                if same:
                    self.stats["activities_unchanged"] += 1
                    continue

                cur.execute(
                    """
                    UPDATE activities
                    SET asset_id = ?,
                        activity_type = ?,
                        quantity = ?,
                        unit_price = ?,
                        amount = ?,
                        fee = ?,
                        currency = ?,
                        fx_rate = ?,
                        notes = ?,
                        updated_at = ?
                    WHERE id = ?
                    """,
                    (
                        spec["asset_id"],
                        spec["activity_type"],
                        spec["quantity"],
                        spec["unit_price"],
                        spec["amount"],
                        spec["fee"],
                        spec["currency"],
                        spec["fx_rate"],
                        spec["notes"],
                        now_iso,
                        prev["id"],
                    ),
                )
                self.stats["activities_updated"] += 1
            else:
                # DEPOSIT dated 1 second earlier than BUY so cash exists before BUY on same day
                act_date = activity_date_iso
                if spec["activity_type"] == "BUY" and act_date.endswith("T00:00:00.000Z"):
                    act_date = act_date.replace("T00:00:00.000Z", "T00:00:01.000Z")

                cur.execute(
                    """
                    INSERT INTO activities (
                        id, account_id, asset_id, activity_type, status,
                        activity_date, quantity, unit_price, amount, fee,
                        currency, fx_rate, notes,
                        source_system, source_record_id, idempotency_key,
                        is_user_modified, needs_review, created_at, updated_at
                    ) VALUES (?, ?, ?, ?, 'POSTED', ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0, 0, ?, ?)
                    """,
                    (
                        new_uuid(),
                        account_id,
                        spec["asset_id"],
                        spec["activity_type"],
                        act_date,
                        spec["quantity"],
                        spec["unit_price"],
                        spec["amount"],
                        spec["fee"],
                        spec["currency"],
                        spec["fx_rate"],
                        spec["notes"],
                        SOURCE_SYSTEM,
                        spec["source_record_id"],
                        idem_key,
                        now_iso,
                        now_iso,
                    ),
                )
                self.stats["activities_inserted"] += 1


# ---------------------------------------------------------------------------
# CLI Entrypoint
# ---------------------------------------------------------------------------
def main() -> int:
    parser = argparse.ArgumentParser(description="신한 스냅샷 -> Wealthfolio SQLite DB 멱등 동기화기 (64-bit)")
    parser.add_argument(
        "--snapshot",
        default="shinhan_snapshot.json",
        help="입력 스냅샷 JSON 경로 (기본값: shinhan_snapshot.json)",
    )
    parser.add_argument(
        "--db-path",
        default=None,
        help="Wealthfolio SQLite DB 경로 (생략 시 profiles.json 자동 탐지)",
    )
    parser.add_argument(
        "--backup-dir",
        default="backups",
        help="자동 백업 폴더 경로 (기본값: backups)",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="실제 DB에 커밋하지 않고 시뮬레이션만 수행",
    )
    parser.add_argument(
        "--no-kill",
        action="store_true",
        help="Wealthfolio.exe 자동 종료 비활성화 (테스트용 임시 DB 등에서 사용)",
    )
    parser.add_argument(
        "--include-empty-accounts",
        action="store_true",
        help="보유종목과 예수금이 모두 0인 계좌도 Wealthfolio에 생성",
    )
    args = parser.parse_args()

    load_dotenv()

    snap_path = Path(args.snapshot).resolve()
    if not snap_path.exists():
        log.error("스냅샷 파일을 찾을 수 없습니다: %s (먼저 fetch_shinhan.py를 실행하세요)", snap_path)
        return 1

    snapshot = json.loads(snap_path.read_text(encoding="utf-8"))
    db_path = resolve_wealthfolio_db_path(args.db_path)
    log.info("대상 Wealthfolio DB: %s", db_path)

    # Process guard & backup when operating on live DB (not dry-run)
    if not args.dry_run:
        if not args.no_kill:
            auto_kill = (os.getenv("WEALTHFOLIO_AUTO_KILL") or "true").strip().lower() == "true"
            ensure_wealthfolio_closed(auto_kill=auto_kill)
        backup_database(db_path, Path(args.backup_dir).resolve())

    syncer = WealthfolioSyncer(db_path=db_path, dry_run=args.dry_run)
    summary_rows = syncer.sync(snapshot, include_empty_accounts=args.include_empty_accounts)

    print("\n=== 동기화 결과 요약 ===")
    if summary_rows:
        print(
            tabulate(
                summary_rows,
                headers=["계좌", "시장", "티커(Yahoo)", "종목명", "수량", "평단가", "현재가/예수금"],
                tablefmt="github",
            )
        )
    else:
        print("(동기화된 보유 종목 또는 예수금이 없습니다.)")

    print("\n=== DB 반영 통계 ===")
    for k, v in syncer.stats.items():
        print(f"  - {k}: {v}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
