# -*- coding: utf-8 -*-
"""
TSETMC LIVE FAST + MARKET INDEX + INTRADAY FIX + MULTI-MIN MOMENTUM
================
Lightweight intraday updater for Pydroid 3 / Android.

NORMAL USE
----------
1) Keep this script in the same folder as your latest:
       TSETMC_FINAL_V4_DATA_*.xlsx
2) Run this script once.
   On the first run it imports the historical DAILY data from V4 into a small
   local SQLite database. This is ONE-TIME work.
3) From the second run onward it DOES NOT download the full price history.
   It only downloads today's changing data.
4) Upload only the newly generated:
       TSETMC_LIVE_YYYYMMDD_HHMM.xlsx

Install once:
    pip install requests openpyxl

Persistent local files - DO NOT DELETE:
    TSETMC_LOCAL_HISTORY.db

The light Excel contains:
    SUMMARY          = current market snapshot + comparison with history
    PV_5M_TODAY      = today's real TSETMC trade-price path in 5-minute buckets
    PV_QUALITY       = intraday data-quality check
    CLIENT_CURRENT   = current حقیقی/حقوقی
    BEST_LIMITS      = current order book
    HOLDERS          = cached/current major holders
    CODAL            = cached/recent Codal metadata
    MESSAGES         = cached/recent TSETMC messages
    API_STATUS       = request status

Set TSETMC_EXPORT_HISTORY=1 for an occasional export with DAILY_260D,
MONTHLY_ALL and INDEX_HISTORY_260D. Price history remains in the database
and feeds the indicators in SUMMARY even when those sheets are omitted.

Alert volume and published daily volume use one matched ClientType side
(real + legal buys = real + legal sells). Their receipt times describe feed
updates, not individual execution times. Official volume remains archived
for diagnostics and order-cancellation estimates. Fast alert baselines are
isolated from Heavy collection; the existing local database upgrades in place.

Revision 2026-11-11.1:
  - Real flow: 200-500m toman = notable; over 500m = heavy, per side.
    Below 200m purchases require at least 150m estimated value per new buyer.
  - Significant sell-order additions outside existing queue states.
  - Persistent shares/event timeline normalizes prior positive-volume sessions
    to current capital; actual traded volume is never rescaled in messages.
  - Preopening book alerts are labeled; trading alerts start at 09:00.
  - Channel close reports are sent separately for each symbol, in watchlist order.

Revision 2026-11-11.2:
  - Persist successful per-recipient deliveries and subtract their exact ClientType
    intervals from later windows; averages use only the remaining intervals.
  - Combine simultaneous price reasons; later momentum starts after reported moves.
  - Phase crossings need both 1% of comparable prior-20-session volume and 50m toman.
  - Retry failed deliveries without consuming channel coverage. First activation
    starts at current counters; restarts retain that boundary and delivery history.

Revision 2026-11-14.1:
  - Concise queue growth/shrink alerts: before/after shares and toman value,
    estimated average toman VALUE per visible order; no order-count display.
  - Estimate a conservative lower bound of queue removal unrelated to trades,
    but only with fresh, monotonic official-volume samples on both book timestamps.
    Never equate queue shrinkage with confirmed buying or exact cancellations.
  - Do not announce a queue change when the newest book equals the prior book.
  - Include Thamid as the eighth watchlist symbol; use Jalali dates in
    channel closing messages without adding an external package dependency.

Revision 2026-11-14.2:
  - Add Khzamia (Zamyad ordinary share) as the ninth tracked symbol to
    Fast, Heavy, order-book alerts and per-symbol close summaries.

Revision 2026-11-15.1-history-backfill:
  - Auto-download official raw daily histories for newly added or partially seeded symbols
    when the existing DB already contains other symbols. Preserve all prior data.
  - Explicitly report per-symbol historical coverage and failed fetches.

Revision 2026-11-15.2-alert-validation:
  - Visible order-book price absence is unknown unless it remains inside the
    displayed depth. Confirm large disappearances in a second fast observation.
  - Apply a minimum 500K shares and 5% relative drop plus historical threshold,
    and require aligned official volume to avoid interpreting trades as removal.
  - Use neutral order-reduction wording (never assert proven cancellation).
  - Reject low-value volume-only alerts unless a complete previous 20-session
    baseline and at least 1% of current daily volume support them; recheck after
    subtracting already-reported client-flow intervals.

Revision 2026-11-17.1-selective-alerts:
  - No routine preopening alerts; only exceptionally large or rapidly changing
    displayed orders, with complete previous-20-session volume context.
    Preopening order imbalance is NOT executed-buyer power.
  - Suppress price-only opening, upward jump/momentum, green-crossing and
    positive-strengthening alerts; preserve genuine flow and queue alerts.
  - Space and decorate channel messages with clear sections and separators.
  - Remove startup/test notifications from Telegram; log locally instead.

Revision 2026-11-18.1-confirmed-bearish-flow:
  - A bearish price headline now requires a new official trade (monotonic volume
    and newer market trade time), time-aligned ClientType flow, a meaningful
    interval volume and cash value, weak interval buyer power, and material
    net retail selling. Missing evidence suppresses the price-only headline.
  - The same checks apply to sudden falls, downward momentum, and red crossing.
    Independent queue / large buyer-seller alerts are unchanged.
  - Include verified interval evidence in a bearish price alert even when its
    ClientType interval was already reported in a separate alert.
"""

import csv
import html
import hashlib
import json
import math
import os
import random
import re
import sqlite3
import time
import threading
import signal
import zipfile
import zlib
from collections import defaultdict
from datetime import datetime, timedelta
from pathlib import Path

import requests
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from zoneinfo import ZoneInfo


TSETMC_PROXY = os.getenv("TSETMC_PROXY", "").strip()
TSETMC_PROXIES = [x.strip() for x in os.getenv("TSETMC_PROXIES", "").replace(",", ";").split(";") if x.strip()]
if TSETMC_PROXY and TSETMC_PROXY not in TSETMC_PROXIES:
    TSETMC_PROXIES.insert(0, TSETMC_PROXY)
TELEGRAM_BOT_TOKEN = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
TELEGRAM_CHAT_ID = os.getenv("TELEGRAM_CHAT_ID", "").strip()
TELEGRAM_CHANNEL_ID = os.getenv("TELEGRAM_CHANNEL_ID", "").strip()
COLLECTOR_MODE = os.getenv("COLLECTOR_MODE", "0") == "1"
# Optional for persistent servers only; leave disabled for scheduled GitHub/short-lived jobs.
COLLECTOR_CONTINUOUS = os.getenv("COLLECTOR_CONTINUOUS", "0") == "1"
# Optional public channel URL for private alerts. Does not affect channel publication.
TELEGRAM_CHANNEL_USERNAME = os.getenv("TELEGRAM_CHANNEL_USERNAME", "NabzTablo").lstrip("@").strip()
PERSONAL_SEND_GAP_SECONDS = max(0.35, float(os.getenv("PERSONAL_SEND_GAP_SECONDS", "0.6")))
PERSONAL_ALERT_MAX_AGE_SECONDS = max(60, int(os.getenv("PERSONAL_ALERT_MAX_AGE_SECONDS", "900")))
SNAPSHOT_SECONDS = max(15, int(os.getenv("SNAPSHOT_SECONDS", "30")))
HEAVY_REFRESH_SECONDS = max(60, int(os.getenv("HEAVY_REFRESH_SECONDS", "300")))
EXPORT_HISTORY_SHEETS = os.getenv("TSETMC_EXPORT_HISTORY", "0") == "1"
COLLECTOR_VERSION = "2026-11-30.4-v4-chart-branding"
ADMIN_INBOX_ID = os.getenv("TELEGRAM_ADMIN_INBOX_ID", "").strip()
REPORT_DIR_OVERRIDE = os.getenv("NABZ_DATA_DIR", "").strip()
REQUIRE_EXISTING_DB = os.getenv("NABZ_REQUIRE_EXISTING_DB", "0") == "1"
SERVICE_STOP = threading.Event()
PHASE_MIN_VOLUME_FRACTION = 0.01
PHASE_MIN_VALUE_TOMAN = 50_000_000

# Require actual, material SELL pressure before sending a bearish price headline.
# Interval BP uses new buyer/seller *count deltas*, so it is only an estimate;
# if it cannot be estimated, do not assert that a price fall is seller-driven.
BEARISH_MIN_VOLUME_AVG20_FRACTION = max(0.001, float(os.getenv("BEARISH_MIN_VOLUME_AVG20_FRACTION", "0.01")))
BEARISH_MIN_VOLUME_DAY_FRACTION = max(0.001, float(os.getenv("BEARISH_MIN_VOLUME_DAY_FRACTION", "0.01")))
BEARISH_MIN_INTERVAL_SHARES = max(1, int(os.getenv("BEARISH_MIN_INTERVAL_SHARES", "50000")))
BEARISH_MIN_INTERVAL_TOMAN = max(1.0, float(os.getenv("BEARISH_MIN_INTERVAL_TOMAN", "50000000")))
BEARISH_MAX_INTERVAL_BP = min(1.0, max(0.01, float(os.getenv("BEARISH_MAX_INTERVAL_BP", "0.95"))))
BEARISH_MIN_REAL_OUTFLOW_FRACTION = max(0.001, float(os.getenv("BEARISH_MIN_REAL_OUTFLOW_FRACTION", "0.05")))
BEARISH_CLIENT_MAX_LAG_SECONDS = max(5, int(os.getenv("BEARISH_CLIENT_MAX_LAG_SECONDS", "45")))

# Fast alerts: intentionally conservative to avoid Telegram spam.
ALERT_COOLDOWN_SECONDS = max(30, int(os.getenv("ALERT_COOLDOWN_SECONDS", "180")))
ALERT_MIN_SHARES = max(1, int(os.getenv("ALERT_MIN_SHARES", "200000")))
ALERT_DAILY_VOLUME_FRACTION = max(0.001, float(os.getenv("ALERT_DAILY_VOLUME_FRACTION", "0.03")))
ORDER_ALERT_DAILY_VOLUME_FRACTION = max(0.001, float(os.getenv("ORDER_ALERT_DAILY_VOLUME_FRACTION", "0.05")))
CONCENTRATED_MAX_NEW_PEOPLE = max(1, int(os.getenv("CONCENTRATED_MAX_NEW_PEOPLE", "4")))
REAL_FLOW_NOTICE_TOMAN = 200_000_000
REAL_FLOW_HEAVY_TOMAN = 500_000_000
SMALL_BUY_MIN_AVERAGE_TOMAN = 150_000_000
SUDDEN_PRICE_PCT_30S = max(0.1, float(os.getenv("SUDDEN_PRICE_PCT_30S", "0.60")))
# Multi-minute momentum alert: catches step-by-step aggressive buying/selling that a
# single 30-second jump can miss (e.g. a 2% rise spread over ~4 minutes).
MOMENTUM_MIN_SECONDS = max(60, int(os.getenv("MOMENTUM_MIN_SECONDS", "180")))
MOMENTUM_MAX_SECONDS = max(MOMENTUM_MIN_SECONDS + 30, int(os.getenv("MOMENTUM_MAX_SECONDS", "300")))
MOMENTUM_PRICE_PCT = max(0.2, float(os.getenv("MOMENTUM_PRICE_PCT", "1.20")))
MOMENTUM_DAILY_VOLUME_FRACTION = max(0.001, float(os.getenv("MOMENTUM_DAILY_VOLUME_FRACTION", "0.03")))
MOMENTUM_ALERT_COOLDOWN_SECONDS = max(60, int(os.getenv("MOMENTUM_ALERT_COOLDOWN_SECONDS", "300")))
# Positive-to-stronger-positive alert: catches acceleration that is meaningful but
# smaller than the main 3-5 minute momentum trigger.
POSITIVE_STRENGTHEN_PCT = max(0.2, float(os.getenv("POSITIVE_STRENGTHEN_PCT", "0.80")))
POSITIVE_STRENGTHEN_VOLUME_FRACTION = max(0.001, float(os.getenv("POSITIVE_STRENGTHEN_VOLUME_FRACTION", "0.02")))
POSITIVE_STRENGTHEN_COOLDOWN_SECONDS = max(60, int(os.getenv("POSITIVE_STRENGTHEN_COOLDOWN_SECONDS", "300")))
QUEUE_MIN_DAILY_VOLUME_FRACTION = max(0.001, float(os.getenv("QUEUE_MIN_DAILY_VOLUME_FRACTION", "0.03")))
# Queue growth/shrink alert: compare the visible queue with a 3-5 minute reference,
# so gradual queue changes are not missed by 30-second comparisons.
QUEUE_CHANGE_MIN_SECONDS = max(60, int(os.getenv("QUEUE_CHANGE_MIN_SECONDS", "180")))
QUEUE_CHANGE_MAX_SECONDS = max(QUEUE_CHANGE_MIN_SECONDS + 30, int(os.getenv("QUEUE_CHANGE_MAX_SECONDS", "300")))
QUEUE_CHANGE_PCT = max(5.0, float(os.getenv("QUEUE_CHANGE_PCT", "20.0")))
QUEUE_CHANGE_MIN_DAILY_VOLUME_FRACTION = max(0.001, float(os.getenv("QUEUE_CHANGE_MIN_DAILY_VOLUME_FRACTION", "0.01")))
QUEUE_CHANGE_COOLDOWN_SECONDS = max(60, int(os.getenv("QUEUE_CHANGE_COOLDOWN_SECONDS", "180")))
# Require receipt-time alignment between archived official cumulative volumes and
# both order-book timestamps. Otherwise, do NOT infer deleted vs executed queue.
QUEUE_TRADE_MATCH_MAX_LAG_SECONDS = max(15, int(os.getenv("QUEUE_TRADE_MATCH_MAX_LAG_SECONDS", "90")))
# Institutional/legal flow alert. Triggered from ClientType cumulative deltas;
# never infer order ownership from the visible order book.
LEGAL_FLOW_DAILY_VOLUME_FRACTION = max(0.001, float(os.getenv("LEGAL_FLOW_DAILY_VOLUME_FRACTION", "0.03")))
LEGAL_FLOW_COOLDOWN_SECONDS = max(60, int(os.getenv("LEGAL_FLOW_COOLDOWN_SECONDS", "180")))
VOLUME_RATIO_ALERT = max(1.0, float(os.getenv("VOLUME_RATIO_ALERT", "2.0")))
VOLUME_BURST_SAMPLE_FRACTION = max(0.001, float(os.getenv("VOLUME_BURST_SAMPLE_FRACTION", "0.05")))
VOLUME_BURST_WINDOW_FRACTION = max(0.001, float(os.getenv("VOLUME_BURST_WINDOW_FRACTION", "0.20")))
VOLUME_BURST_WINDOW_SECONDS = 300
VOLUME_BURST_COOLDOWN_SECONDS = max(30, int(os.getenv("VOLUME_BURST_COOLDOWN_SECONDS", "60")))
# A volume-only headline must be meaningful relative to the session and a complete
# previous 20-session baseline. Non-volume alerts keep their own thresholds.
VOLUME_BURST_MIN_DAY_FRACTION = max(0.001, float(os.getenv("VOLUME_BURST_MIN_DAY_FRACTION", "0.01")))
VOLUME_BURST_MIN_AVG20_FRACTION = max(0.001, float(os.getenv("VOLUME_BURST_MIN_AVG20_FRACTION", "0.01")))
# A missing order-book level is not an observed zero. Guard even observable drops
# against tiny relative/absolute moves and verify disappearing levels twice.
ORDER_REDUCTION_MIN_SHARES = max(1, int(os.getenv("ORDER_REDUCTION_MIN_SHARES", "500000")))
ORDER_REDUCTION_MIN_PCT = max(1.0, float(os.getenv("ORDER_REDUCTION_MIN_PCT", "5.0")))
ORDER_REDUCTION_MAX_BOOK_GAP_SEC = max(15, int(os.getenv("ORDER_REDUCTION_MAX_BOOK_GAP_SEC", "120")))
ORDER_REDUCTION_CONFIRM_MAX_SEC = max(30, int(os.getenv("ORDER_REDUCTION_CONFIRM_MAX_SEC", "180")))
# Preopening uses *displayed orders* only: no ClientType trading power is inferred.
# Conservative defaults; unusual book changes must be large in BOTH shares and value.
PREOPEN_MIN_SHARES = max(1, int(os.getenv("PREOPEN_MIN_SHARES", "1000000")))
PREOPEN_MIN_VALUE_TOMAN = max(1, int(os.getenv("PREOPEN_MIN_VALUE_TOMAN", "500000000")))
PREOPEN_MIN_AVG20_FRACTION = max(0.01, float(os.getenv("PREOPEN_MIN_AVG20_FRACTION", "0.10")))
PREOPEN_CHANGE_AVG20_FRACTION = max(0.005, float(os.getenv("PREOPEN_CHANGE_AVG20_FRACTION", "0.05")))
PREOPEN_CHANGE_PCT = max(10.0, float(os.getenv("PREOPEN_CHANGE_PCT", "40.0")))
PREOPEN_IMBALANCE_RATIO = max(2.0, float(os.getenv("PREOPEN_IMBALANCE_RATIO", "5.0")))
PREOPEN_ALERT_COOLDOWN_SECONDS = max(60, int(os.getenv("PREOPEN_ALERT_COOLDOWN_SECONDS", "600")))

CLIENT_FIELDS = {
    "real_buy_volume": ("buy_I_Volume",),
    "real_sell_volume": ("sell_I_Volume",),
    "legal_buy_volume": ("buy_N_Volume",),
    "legal_sell_volume": ("sell_N_Volume",),
    "real_buy_count": ("buy_I_Count", "buy_CountI"),
    "real_sell_count": ("sell_I_Count", "sell_CountI"),
    "legal_buy_count": ("buy_N_Count", "buy_CountN"),
    "legal_sell_count": ("sell_N_Count", "sell_CountN"),
}
TEHRAN_TZ = ZoneInfo("Asia/Tehran")
# ============================================================
# SETTINGS
# ============================================================

SYMBOLS = [
    "لابسا",
    "فاراک",
    "پتایر",
    "دروز",
    "وسدید",
    "غشان",
    "کاوه",
    "ثامید",
    "خزامیا",
    "آباد",
    "مایکت",
    "کاما",
    "ثباغ",
]

# Market indices are collected separately from stocks on every run.
# Codes are discovered dynamically from TSETMC; fallbacks are only used if
# the live index list is temporarily unavailable.
INDEX_TARGETS = {
    "شاخص کل": {
        "match": ("شاخصکل",),
        "fallback_codes": ("32097828799138957", "32097828820363860"),
    },
    "شاخص کل هم‌وزن": {
        "match": ("هموزن", "شاخص"),
        "fallback_codes": ("67130298613737946",),
    },
}
# Verified ordinary-equity codes, from the saved official InstrumentInfo JSON.
FIXED_INSCODES = {'فاراک': '20865316761157979', 'لابسا': '63363116407864462', 'پتایر': '41935584690956944', 'وسدید': '41713045190742691', 'دروز': '40262275031537922', 'غشان': '31791737198597563', 'کاوه': '60350996279289099', 'ثامید': '18568733593280948', 'آباد': '59612098290740355', 'مایکت': '23163370927660164', 'خزامیا': '2589887561569709', 'کاما': '4942127026063388', 'ثباغ': '68909035712962732'}
# Ordinary-share instrumentID (not cIsin, which can end in a different digit).
# Resolve numeric InsCode via TSETMC and verify the exact ordinary-share ID before use.
STRICT_INSTRUMENT_IDS = {"کاما": "IRO1BAMA0001", "ثباغ": "IRO3BGHZ0001"}
# Short-history exception only for a known recent listing, not missing old data.
SHORT_HISTORY_SYMBOLS = {"مایکت"}
SHORT_HISTORY_MIN_SESSIONS = 10

INDEX_HISTORY_CACHE_MINUTES = 30
INDEX_CONTEXT_DAYS = 260

BASE_URL = "https://cdn.tsetmc.com/api"

# Leave blank. The program searches for the newest V4 workbook beside itself.
# Or enter an absolute path manually.
BASELINE_XLSX = ""

DB_FILE = "TSETMC_LOCAL_HISTORY.db"

REQUEST_TIMEOUT = 18
MAX_RETRIES = 3
REQUEST_DELAY = (0.04, 0.12)

# Output historical context.
DAILY_CONTEXT_DAYS = 260

# Intraday aggregation.
INTRADAY_BUCKET_MINUTES = 5
MARKET_START_HHMMSS = 84500
TRADING_START_HHMMSS = 90000
MARKET_END_HHMMSS = 123000

# Slow-changing/current extras are cached to make repeated intraday runs fast.
HOLDERS_CACHE_MINUTES = 45
CODAL_CACHE_MINUTES = 30
MESSAGES_CACHE_MINUTES = 15

# Number of recent Codal items requested when cache expires.
CODAL_TOP = 12

# Core live endpoints.
FETCH_INTRADAY = True
FETCH_BEST_LIMITS = True
FETCH_CLIENT_TYPE = True

# Optional but useful. Cache prevents repeated downloading.
FETCH_HOLDERS = True
FETCH_CODAL = True
FETCH_MESSAGES = True

# Intraday source: real TSETMC trade history. This is the authoritative source
# for PRICE x TIME. Volume coverage may be lower than official cumulative volume,
# so current ClosingPriceInfo remains authoritative for total daily volume/value.
TRY_HEAVY_TRADE_FALLBACK = True

# If there is no V4 file on first run, allow a one-time history download.
# After bootstrap it is never used again unless DB is deleted.
ALLOW_ONE_TIME_API_BOOTSTRAP = True


# ============================================================
# PATHS
# ============================================================

try:
    APP_DIR = Path(__file__).resolve().parent
except Exception:
    APP_DIR = Path.cwd()

if REPORT_DIR_OVERRIDE:
    APP_DIR = Path(REPORT_DIR_OVERRIDE).expanduser().resolve()
DB_PATH = APP_DIR / DB_FILE


# ============================================================
# HTTP
# ============================================================

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Linux; Android 16) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/140.0 Mobile Safari/537.36"
    ),
    "Accept": "application/json,text/plain,*/*",
    "Accept-Language": "fa-IR,fa;q=0.9,en-US;q=0.8,en;q=0.7",
    "Referer": "https://www.tsetmc.com/",
}

# Each worker owns its own requests.Session and proxy selection. Rotating a Heavy
# proxy cannot alter an in-flight Fast request, or vice versa.
_http_local = threading.local()

def tsetmc_session():
    current = getattr(_http_local, "session", None)
    if current is None:
        current = requests.Session()
        current.headers.update(HEADERS)
        _http_local.session = current
        _http_local.proxy_index = 0
        if TSETMC_PROXIES:
            first = TSETMC_PROXIES[0]
            current.proxies.update({"http": first, "https": first})
    return current

def _proxy_label(proxy):
    if not proxy:
        return "DIRECT"
    # Avoid exposing credentials in logs.
    return proxy.rsplit("@", 1)[-1]

def activate_proxy(index=0):
    http = tsetmc_session()
    http.proxies.clear()
    if not TSETMC_PROXIES:
        return None
    _http_local.proxy_index = index % len(TSETMC_PROXIES)
    proxy = TSETMC_PROXIES[_http_local.proxy_index]
    http.proxies.update({"http": proxy, "https": proxy})
    return proxy

def rotate_proxy():
    if len(TSETMC_PROXIES) <= 1:
        return TSETMC_PROXIES[0] if TSETMC_PROXIES else None
    return activate_proxy(getattr(_http_local, "proxy_index", 0) + 1)

# Only TSETMC traffic goes through an Iran proxy. Telegram bypasses it.
_api_status_local = threading.local()

def api_status_list():
    if not hasattr(_api_status_local, "items"):
        _api_status_local.items = []
    return _api_status_local.items

def reset_api_status():
    _api_status_local.items = []


def blocked_response(text):
    if not text:
        return False
    t = text.lower()
    markers = [
        "<html",
        "<!doctype html",
        "general error detected",
        "دسترسی شما",
        "مسدود",
    ]
    return any(x in t for x in markers)


def api_get(path, symbol="", endpoint="", allow_fail=True):
    url = path if path.startswith("http") else f"{BASE_URL}/{path.lstrip('/')}"
    last_error = None
    started = time.time()

    for attempt in range(1, MAX_RETRIES + 1):
        if COLLECTOR_MODE and SERVICE_STOP.is_set():
            if allow_fail: return None
            raise RuntimeError("Service stopping")
        try:
            r = tsetmc_session().get(url, timeout=REQUEST_TIMEOUT)
            if r.status_code in (429, 500, 502, 503, 504):
                raise RuntimeError(f"HTTP {r.status_code}")
            r.raise_for_status()

            if blocked_response(r.text):
                raise RuntimeError("Blocked/non-JSON TSETMC response")

            data = r.json()

            api_status_list().append({
                "Symbol": symbol,
                "Endpoint": endpoint or path,
                "Status": "OK",
                "HTTP": r.status_code,
                "Attempts": attempt,
                "Seconds": round(time.time() - started, 2),
                "Error": "",
            })

            time.sleep(random.uniform(*REQUEST_DELAY))
            return data

        except Exception as e:
            last_error = e
            if attempt < MAX_RETRIES:
                old_proxy = TSETMC_PROXIES[getattr(_http_local, "proxy_index", 0)] if TSETMC_PROXIES else None
                new_proxy = rotate_proxy()
                if new_proxy and new_proxy != old_proxy:
                    print(f"  Proxy retry: {_proxy_label(old_proxy)} -> {_proxy_label(new_proxy)}")
                time.sleep(0.5 * attempt + random.random() * 0.3)

    api_status_list().append({
        "Symbol": symbol,
        "Endpoint": endpoint or path,
        "Status": "FAILED",
        "HTTP": "",
        "Attempts": MAX_RETRIES,
        "Seconds": round(time.time() - started, 2),
        "Error": str(last_error),
    })

    if allow_fail:
        return None

    raise RuntimeError(f"{endpoint or path}: {last_error}")


# ============================================================
# GENERIC HELPERS
# ============================================================

def fa_normalize(text):
    if text is None:
        return ""
    return (
        str(text).strip()
        .replace("ي", "ی")
        .replace("ك", "ک")
        .replace("\u200c", "")
        .replace(" ", "")
    )


def to_float(v, default=0.0):
    try:
        if v in (None, ""):
            return default
        return float(v)
    except Exception:
        return default


def to_int(v, default=0):
    try:
        if v in (None, ""):
            return default
        return int(float(v))
    except Exception:
        return default


def safe_div(a, b):
    try:
        if b in (None, 0, 0.0):
            return None
        return a / b
    except Exception:
        return None


def pct_change(new, old):
    if old in (None, 0, 0.0) or new is None:
        return None
    return (new / old - 1.0) * 100.0


def unwrap_list(payload, preferred=()):
    if payload is None:
        return []
    if isinstance(payload, list):
        return payload
    if not isinstance(payload, dict):
        return []

    for k in preferred:
        x = payload.get(k)
        if isinstance(x, list):
            return x

    for x in payload.values():
        if isinstance(x, list):
            return x

    return []


def unwrap_dict(payload, preferred=()):
    if payload is None:
        return {}
    if not isinstance(payload, dict):
        return {}

    for k in preferred:
        x = payload.get(k)
        if isinstance(x, dict):
            return x

    return payload


def jalali_date(value):
    """Convert a Gregorian datetime/date to YYYY/MM/DD Solar Hijri (Jalali)."""
    gy, gm, gd = value.year, value.month, value.day
    month_days = (0,31,59,90,120,151,181,212,243,273,304,334)
    gy2 = gy + (1 if gm > 2 else 0)
    days = (355666 + 365*gy + (gy2+3)//4 - (gy2+99)//100
            + (gy2+399)//400 + gd + month_days[gm-1])
    jy = -1595 + 33*(days//12053)
    days %= 12053
    jy += 4*(days//1461)
    days %= 1461
    if days > 365:
        jy += (days-1)//365
        days = (days-1)%365
    if days < 186:
        jm, jd = 1+days//31, 1+days%31
    else:
        jm, jd = 7+(days-186)//30, 1+(days-186)%30
    return f"{jy:04d}/{jm:02d}/{jd:02d}"


def format_time(v):
    n = to_int(v, 0)
    h = n // 10000
    m = (n // 100) % 100
    s = n % 100

    if not (0 <= h <= 23 and 0 <= m <= 59 and 0 <= s <= 59):
        return ""

    return f"{h:02d}:{m:02d}:{s:02d}"


def minute_of_day(v):
    n = to_int(v, 0)
    return (n // 10000) * 60 + ((n // 100) % 100)


def bucket_time(v):
    mins = minute_of_day(v)
    b = (mins // INTRADAY_BUCKET_MINUTES) * INTRADAY_BUCKET_MINUTES
    return f"{b // 60:02d}:{b % 60:02d}"


def excel_safe(v):
    if v is None:
        return None
    if isinstance(v, (dict, list, tuple)):
        return json.dumps(v, ensure_ascii=False, separators=(",", ":"))
    return v


# ============================================================
# DATABASE
# ============================================================

def connect_db():
    if REQUIRE_EXISTING_DB and not DB_PATH.is_file():
        raise RuntimeError("Existing database is required; restore the encrypted backup first")
    conn = sqlite3.connect(DB_PATH, timeout=30)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA busy_timeout=30000")

    conn.execute("""
        CREATE TABLE IF NOT EXISTS meta (
            key TEXT PRIMARY KEY,
            value TEXT
        )
    """)

    conn.execute("""
        CREATE TABLE IF NOT EXISTS daily (
            symbol TEXT NOT NULL,
            date INTEGER NOT NULL,
            inscode TEXT,
            heven INTEGER,
            price_min REAL,
            price_max REAL,
            price_yesterday REAL,
            price_first REAL,
            pclosing REAL,
            last_price REAL,
            trades REAL,
            volume REAL,
            value_rial REAL,
            finalized INTEGER DEFAULT 1,
            PRIMARY KEY(symbol, date)
        )
    """)

    conn.execute("""
        CREATE TABLE IF NOT EXISTS intraday_snapshots (
            symbol TEXT NOT NULL,
            date INTEGER NOT NULL,
            heven INTEGER NOT NULL,
            last_price REAL,
            pclosing REAL,
            price_yesterday REAL,
            cum_volume REAL,
            cum_value REAL,
            cum_trades REAL,
            PRIMARY KEY(symbol, date, heven)
        )
    """)

    conn.execute("""
        CREATE TABLE IF NOT EXISTS client_intraday (
            symbol TEXT NOT NULL,
            date INTEGER NOT NULL,
            captured_at TEXT NOT NULL,
            market_time TEXT,
            last_price REAL,
            closing_price REAL,
            volume REAL,
            real_buy_count REAL,
            real_sell_count REAL,
            legal_buy_count REAL,
            legal_sell_count REAL,
            real_buy_volume REAL,
            real_sell_volume REAL,
            legal_buy_volume REAL,
            legal_sell_volume REAL,
            avg_real_buy_volume REAL,
            avg_real_sell_volume REAL,
            buyer_power REAL,
            real_net_volume REAL,
            legal_net_volume REAL,
            PRIMARY KEY(symbol, date, captured_at)
        )
    """)


    conn.execute("""
        CREATE TABLE IF NOT EXISTS best_limits_intraday (
            symbol TEXT NOT NULL,
            date INTEGER NOT NULL,
            captured_at TEXT NOT NULL,
            level_no INTEGER NOT NULL,
            buy_price REAL,
            buy_volume REAL,
            buy_count REAL,
            sell_price REAL,
            sell_volume REAL,
            sell_count REAL,
            PRIMARY KEY(symbol, date, captured_at, level_no)
        )
    """)

    conn.execute("""
        CREATE TABLE IF NOT EXISTS cache (
            cache_key TEXT PRIMARY KEY,
            updated_ts REAL NOT NULL,
            payload TEXT NOT NULL
        )
    """)

    # Additive migration: retain official volumes and existing raw history.
    for table, columns in {
        "client_intraday": {
            "capture_source": "TEXT DEFAULT 'legacy'",
            "price_received_at": "TEXT",
            "client_received_at": "TEXT",
            "classified_volume": "REAL",
            "client_status": "TEXT",
        },
        "best_limits_intraday": {"capture_source": "TEXT DEFAULT 'legacy'"},
    }.items():
        existing = {r["name"] for r in conn.execute(f"PRAGMA table_info({table})")}
        for name, declaration in columns.items():
            if name not in existing:
                try:
                    conn.execute(f"ALTER TABLE {table} ADD COLUMN {name} {declaration}")
                except sqlite3.OperationalError:
                    # The Fast/Heavy connections may migrate concurrently.
                    if name not in {r["name"] for r in conn.execute(f"PRAGMA table_info({table})")}:
                        raise
    conn.execute("""
        CREATE TABLE IF NOT EXISTS alert_samples (
            symbol TEXT NOT NULL, date INTEGER NOT NULL, kind TEXT NOT NULL,
            captured_at TEXT NOT NULL, payload TEXT NOT NULL,
            PRIMARY KEY(symbol,date,kind,captured_at)
        )
    """)
    conn.execute("""CREATE INDEX IF NOT EXISTS alert_samples_lookup
                    ON alert_samples(symbol,date,kind,captured_at)""")
    conn.execute("""CREATE TABLE IF NOT EXISTS instrument_shares (
        inscode TEXT NOT NULL, date INTEGER NOT NULL, shares REAL NOT NULL,
        PRIMARY KEY(inscode,date))""")
    conn.execute("""CREATE TABLE IF NOT EXISTS instrument_share_changes (
        inscode TEXT NOT NULL, date INTEGER NOT NULL,
        old_shares REAL NOT NULL, new_shares REAL NOT NULL,
        PRIMARY KEY(inscode,date,old_shares,new_shares))""")
    for table in ("market_alert_receipts", "market_alert_outbox"):
        conn.execute(f"""CREATE TABLE IF NOT EXISTS {table} (
            target TEXT NOT NULL, report_id TEXT NOT NULL, symbol TEXT NOT NULL,
            date INTEGER NOT NULL, text TEXT NOT NULL, payload TEXT NOT NULL,
            created REAL NOT NULL, PRIMARY KEY(target,report_id))""")
    conn.execute("""CREATE INDEX IF NOT EXISTS market_receipts_lookup
                    ON market_alert_receipts(target,symbol,date,created)""")
    # Private-bot feature: separate logical tables; old market/history tables are untouched.
    conn.execute("""CREATE TABLE IF NOT EXISTS bot_users (
        user_id INTEGER PRIMARY KEY, username TEXT, first_name TEXT,
        created_at REAL NOT NULL, last_seen REAL NOT NULL,
        enabled INTEGER NOT NULL DEFAULT 1, blocked INTEGER NOT NULL DEFAULT 0,
        contact_mode INTEGER NOT NULL DEFAULT 0,
        tier TEXT NOT NULL DEFAULT 'free', daily_limit INTEGER NOT NULL DEFAULT -1,
        sent_day TEXT NOT NULL DEFAULT '', sent_today INTEGER NOT NULL DEFAULT 0,
        member_checked REAL NOT NULL DEFAULT 0, member_state INTEGER NOT NULL DEFAULT -1,
        last_contact REAL NOT NULL DEFAULT 0
    )""")
    conn.execute("""CREATE TABLE IF NOT EXISTS bot_user_symbols (
        user_id INTEGER NOT NULL, symbol TEXT NOT NULL,
        PRIMARY KEY(user_id,symbol))""")
    conn.execute("""CREATE TABLE IF NOT EXISTS bot_user_categories (
        user_id INTEGER NOT NULL, category TEXT NOT NULL,
        PRIMARY KEY(user_id,category))""")
    conn.execute("""CREATE TABLE IF NOT EXISTS bot_personal_outbox (
        id INTEGER PRIMARY KEY AUTOINCREMENT, user_id INTEGER NOT NULL,
        report_id TEXT NOT NULL, symbol TEXT NOT NULL, category TEXT NOT NULL,
        text TEXT NOT NULL, created_at REAL NOT NULL,
        attempts INTEGER NOT NULL DEFAULT 0, retry_after REAL NOT NULL DEFAULT 0,
        UNIQUE(user_id,report_id))""")
    conn.execute("""CREATE INDEX IF NOT EXISTS personal_pending_by_time
        ON bot_personal_outbox(retry_after,id)""")
    conn.execute("""CREATE TABLE IF NOT EXISTS bot_admin_replies (
        admin_message_id INTEGER PRIMARY KEY, user_id INTEGER NOT NULL,
        created_at REAL NOT NULL)""")
    conn.execute("""CREATE TABLE IF NOT EXISTS bot_contact_log (
        id INTEGER PRIMARY KEY AUTOINCREMENT, user_id INTEGER NOT NULL,
        created_at REAL NOT NULL, content_type TEXT NOT NULL,
        success INTEGER NOT NULL)""")
    conn.execute("""CREATE TABLE IF NOT EXISTS bot_tickets_v4 (
        id INTEGER PRIMARY KEY AUTOINCREMENT, user_id INTEGER NOT NULL,
        source_message_id INTEGER NOT NULL, created REAL NOT NULL, kind TEXT NOT NULL,
        body TEXT NOT NULL, status TEXT NOT NULL DEFAULT 'pending',
        header_id INTEGER, media_id INTEGER, next_retry REAL NOT NULL DEFAULT 0,
        UNIQUE(user_id,source_message_id))""")
    conn.execute("""CREATE TABLE IF NOT EXISTS bot_admin_reply_state_v4 (
        admin_id INTEGER PRIMARY KEY, ticket_id INTEGER NOT NULL, prompt_id INTEGER NOT NULL)""")
    conn.execute("""CREATE TABLE IF NOT EXISTS bot_admin_events_v4 (
        event_key TEXT PRIMARY KEY, body TEXT NOT NULL, sent INTEGER NOT NULL DEFAULT 0,
        next_retry REAL NOT NULL DEFAULT 0)""")
    conn.execute("""CREATE TABLE IF NOT EXISTS bot_personal_sent_v4 (
        user_id INTEGER NOT NULL, report_id TEXT NOT NULL, symbol TEXT NOT NULL,
        category TEXT NOT NULL, sent_at REAL NOT NULL, PRIMARY KEY(user_id,report_id))""")
    conn.execute("""CREATE TABLE IF NOT EXISTS bot_report_requests_v4 (
        user_id INTEGER NOT NULL, message_id INTEGER NOT NULL, created REAL NOT NULL,
        PRIMARY KEY(user_id,message_id))""")
    conn.execute("""CREATE TABLE IF NOT EXISTS bot_ticket_replies_v4 (
        ticket_id INTEGER NOT NULL, admin_id INTEGER NOT NULL, message_id INTEGER NOT NULL,
        created REAL NOT NULL, kind TEXT NOT NULL, body TEXT NOT NULL,
        PRIMARY KEY(admin_id,message_id))""")
    conn.execute("""CREATE TABLE IF NOT EXISTS bot_callbacks_v4 (
        callback_id TEXT PRIMARY KEY, created REAL NOT NULL)""")
    conn.commit()
    history_schema(conn)
    chart_schema(conn)
    return conn


def meta_get(conn, key, default=None):
    row = conn.execute(
        "SELECT value FROM meta WHERE key=?", (key,)
    ).fetchone()
    return row["value"] if row else default


def meta_set(conn, key, value):
    conn.execute(
        """
        INSERT INTO meta(key,value) VALUES(?,?)
        ON CONFLICT(key) DO UPDATE SET value=excluded.value
        """,
        (key, str(value))
    )
    conn.commit()


def daily_count(conn):
    return conn.execute("SELECT COUNT(*) AS n FROM daily").fetchone()["n"]


def upsert_daily(conn, symbol, inscode, row, finalized):
    d = to_int(row.get("dEven") or row.get("Date"), 0)
    if not d:
        return

    conn.execute("""
        INSERT INTO daily(
            symbol,date,inscode,heven,
            price_min,price_max,price_yesterday,price_first,
            pclosing,last_price,trades,volume,value_rial,finalized
        )
        VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)
        ON CONFLICT(symbol,date) DO UPDATE SET
            inscode=excluded.inscode,
            heven=excluded.heven,
            price_min=excluded.price_min,
            price_max=excluded.price_max,
            price_yesterday=excluded.price_yesterday,
            price_first=excluded.price_first,
            pclosing=excluded.pclosing,
            last_price=excluded.last_price,
            trades=excluded.trades,
            volume=excluded.volume,
            value_rial=excluded.value_rial,
            finalized=excluded.finalized
    """, (
        symbol,
        d,
        str(inscode),
        to_int(row.get("hEven"), 0),
        to_float(row.get("priceMin"), 0),
        to_float(row.get("priceMax"), 0),
        to_float(row.get("priceYesterday"), 0),
        to_float(row.get("priceFirst"), 0),
        to_float(row.get("pClosing"), 0),
        to_float(row.get("pDrCotVal"), 0),
        to_float(row.get("zTotTran"), 0),
        to_float(row.get("qTotTran5J"), 0),
        to_float(row.get("qTotCap"), 0),
        int(bool(finalized)),
    ))
    conn.commit()


def get_daily_rows(conn, symbol):
    rows = conn.execute("""
        SELECT * FROM daily
        WHERE symbol=?
        ORDER BY date
    """, (symbol,)).fetchall()

    fixed = FIXED_INSCODES.get(symbol)
    if symbol in STRICT_INSTRUMENT_IDS:
        fixed = FIXED_INSCODES.get(symbol) or meta_get(conn, f"inscode:{symbol}")
        if not fixed or meta_get(conn, f"verified_ordinary:{symbol}") != f"{STRICT_INSTRUMENT_IDS[symbol]}:{fixed}":
            return []
    return [dict(r) for r in rows if not fixed or str(r["inscode"]) == fixed]


def get_last_daily_row(conn, symbol):
    row = conn.execute("""
        SELECT * FROM daily
        WHERE symbol=? AND volume>0
        ORDER BY date DESC
        LIMIT 1
    """, (symbol,)).fetchone()
    return dict(row) if row else {}


def cache_get(conn, key, ttl_minutes):
    row = conn.execute("""
        SELECT updated_ts,payload FROM cache WHERE cache_key=?
    """, (key,)).fetchone()

    if not row:
        return None

    age_sec = time.time() - float(row["updated_ts"])
    if age_sec > ttl_minutes * 60:
        return None

    try:
        return json.loads(row["payload"])
    except Exception:
        return None


def cache_get_any(conn, key):
    row = conn.execute("""
        SELECT payload FROM cache WHERE cache_key=?
    """, (key,)).fetchone()

    if not row:
        return None

    try:
        return json.loads(row["payload"])
    except Exception:
        return None


def cache_set(conn, key, payload):
    conn.execute("""
        INSERT INTO cache(cache_key,updated_ts,payload)
        VALUES(?,?,?)
        ON CONFLICT(cache_key) DO UPDATE SET
            updated_ts=excluded.updated_ts,
            payload=excluded.payload
    """, (
        key,
        time.time(),
        json.dumps(payload, ensure_ascii=False),
    ))
    conn.commit()


def received_clock():
    """Actual endpoint receipt time, rather than the start of a multi-symbol cycle."""
    return tehran_now().strftime("%H:%M:%S.%f")


def symbol_tag(symbol):
    return "#" + str(symbol or "?").lstrip("#").replace(" ", "_")


def client_snapshot(live, captured_at=None):
    """Validate both complete ClientType sides; missing packets are never zero trades."""
    client = live.get("client") or {}
    current = live.get("current") or {}
    result = {
        "captured_at": live.get("client_received_at") or captured_at or received_clock(),
        "last_price": to_float(current.get("pDrCotVal"), 0),
        "volume": to_float(current.get("qTotTran5J"), 0),  # official diagnostic only
        "ready": False, "status": "MISSING",
    }
    for field, keys in CLIENT_FIELDS.items():
        value = next((client[k] for k in keys if client.get(k) not in (None, "")), None)
        result[field] = to_float(value, float("nan")) if value is not None else None
    if not all(v is not None and math.isfinite(v) and v >= 0 and v == int(v)
               for v in (result[k] for k in CLIENT_FIELDS)):
        return result
    # Unknown participant categories cannot silently disappear from total volume.
    other = [to_float(v, float("nan")) for k, v in client.items()
             if k.endswith("_Volume") and k not in
             ("buy_I_Volume", "sell_I_Volume", "buy_N_Volume", "sell_N_Volume")]
    if any(not math.isfinite(v) or v != 0 for v in other):
        result["status"] = "OTHER_CATEGORY"
        return result
    buy = result["real_buy_volume"] + result["legal_buy_volume"]
    sell = result["real_sell_volume"] + result["legal_sell_volume"]
    if buy != sell:
        result["status"] = "SIDE_MISMATCH"
        return result
    for group in ("real", "legal"):
        for side in ("buy", "sell"):
            if result[f"{group}_{side}_volume"] > 0 and result[f"{group}_{side}_count"] <= 0:
                result["status"] = "COUNT_MISSING"
                return result
    result.update(classified_volume=buy, ready=buy > 0, status="READY" if buy > 0 else "EMPTY")
    return result


def client_interval(now, previous):
    """Only matched, monotonic client counters in the same correction epoch."""
    if not now or not previous or not now.get("ready") or not previous.get("ready"):
        return None
    if now.get("epoch", 0) != previous.get("epoch", 0):
        return None
    values = {key: now[key] - previous[key] for key in CLIENT_FIELDS}
    if any(v < 0 for v in values.values()):
        return None
    values["classified_volume"] = now["classified_volume"] - previous["classified_volume"]
    return values if values["classified_volume"] >= 0 else None


def save_alert_sample(conn, symbol, day, kind, sample):
    conn.execute("""INSERT OR REPLACE INTO alert_samples
                    (symbol,date,kind,captured_at,payload) VALUES(?,?,?,?,?)""",
                 (symbol, day, kind, sample["captured_at"],
                  json.dumps(sample, ensure_ascii=False, allow_nan=False)))
    conn.commit()


def alert_sample(conn, symbol, day, kind, before=None, lower=None, upper=None, oldest=False):
    sql = "SELECT payload FROM alert_samples WHERE symbol=? AND date=? AND kind=?"
    args = [symbol, day, kind]
    for operator, value in (("<", before), (">=", lower), ("<=", upper)):
        if value is not None:
            sql += f" AND captured_at{operator}?"
            args.append(value)
    sql += " ORDER BY captured_at " + ("ASC" if oldest else "DESC") + " LIMIT 1"
    row = conn.execute(sql, args).fetchone()
    return json.loads(row["payload"]) if row else None


def accept_client_snapshot(conn, live, captured_at):
    """Fast alone advances alert baselines. Reject old totals without lowering the baseline."""
    symbol = live.get("symbol") or "?"
    day = to_int((live.get("current") or {}).get("dEven"), 0)
    sample = client_snapshot(live, captured_at)
    previous = alert_sample(conn, symbol, day, "client")
    live["_flow_reference"] = previous
    live["_client_sample"] = None
    live["_client_status"] = sample["status"]
    if not sample["ready"]:
        return None
    if previous:
        if sample["captured_at"] <= previous["captured_at"] or sample["classified_volume"] < previous["classified_volume"]:
            live["_client_status"] = "ROLLBACK"
            return None
        # A redistribution/count correction is a new baseline, never a trade.
        correction = any(sample[k] < previous[k] for k in CLIENT_FIELDS)
        sample["epoch"] = previous.get("epoch", 0) + int(correction)
        if correction:
            live["_client_status"] = "REBASED"
    else:
        sample["epoch"] = 0
    live["_client_sample"] = sample
    save_alert_sample(conn, symbol, day, "client", sample)
    return sample


def published_client_snapshot(conn, live):
    """Coherent daily data; fall back to the accepted Fast reading on stale Heavy packets."""
    if not current_has_trades(live.get("current") or {}):
        return None
    if "_client_sample" in live:
        return live["_client_sample"]
    sample = client_snapshot(live)
    day = to_int((live.get("current") or {}).get("dEven"), 0)
    accepted = alert_sample(conn, live.get("symbol") or "?", day, "client")
    if accepted and (not sample["ready"] or sample["classified_volume"] < accepted["classified_volume"]
                     or sample["captured_at"] < accepted["captured_at"]):
        return accepted
    return sample if sample["ready"] else None


def store_share_changes(conn, inscode, changes):
    """Persist the dated share timeline; duplicate API events cannot compound it."""
    for row in changes:
        if not isinstance(row, dict):
            continue
        day = to_int(row.get("dEven"), 0)
        old = to_float(row.get("numberOfShareOld"), 0)
        new = to_float(row.get("numberOfShareNew"), 0)
        if 19000101 <= day <= 29991231 and all(math.isfinite(x) and x > 0 for x in (old, new)):
            conn.execute("INSERT OR IGNORE INTO instrument_share_changes VALUES(?,?,?,?)",
                         (str(inscode), day, old, new))
    conn.commit()


def extract_static_threshold(payload, day):
    """Validated session price limits from TSETMC's nested/static endpoint shapes.

    GetInstrumentInfo: {"instrumentInfo": {"staticThreshold": {...}}}
    GetStaticThreshold: {"staticThreshold": [{...}, ...]}
    A record explicitly dated for a different trading day is never used.
    """
    if not isinstance(payload, (dict, list)):
        return None
    if isinstance(payload, dict) and isinstance(payload.get("instrumentInfo"), dict):
        payload = payload["instrumentInfo"]
    if isinstance(payload, dict) and "staticThreshold" in payload:
        records = payload["staticThreshold"]
    else:
        records = payload
    if isinstance(records, dict):
        records = [records]
    if not isinstance(records, list):
        return None
    valid = []
    for row in records:
        if not isinstance(row, dict):
            continue
        row_day = to_int(row.get("dEven"), 0)
        if row_day not in (0, day):
            continue
        low = to_float(row.get("psGelStaMin", row.get("PSGelStaMin")), 0)
        high = to_float(row.get("psGelStaMax", row.get("PSGelStaMax")), 0)
        if not (math.isfinite(low) and math.isfinite(high) and 0 < low <= high):
            continue
        # Prefer explicitly dated entries, then the latest time within the session.
        valid.append((int(row_day == day), to_int(row.get("hEven"), 0), low, high))
    if not valid:
        return None
    _, _, low, high = max(valid, key=lambda x: (x[0], x[1]))
    return low, high


def refresh_share_context(conn, symbol, inscode, current):
    """Check each session and the first traded packet; recheck on Heavy refreshes.

    Only actual share-count changes affect volume. Dividend/price factors never do.
    Failed requests retain the saved timeline and retry after a short cache delay.
    """
    day = int(tehran_now().strftime("%Y%m%d"))
    phase = "traded" if current_has_trades(current) else "before_trade"
    key = f"share_check:{inscode}:{day}:{phase}"
    limit_key = f"allowed_prices:{inscode}:{day}"
    if cache_get(conn, key, 15) is not None and cache_get(conn, limit_key, 15) is not None:
        return
    if cache_get(conn, f"share_retry:{inscode}", 1) is not None:
        return
    cache_set(conn, f"share_retry:{inscode}", True)
    payload = api_get(f"Instrument/GetInstrumentInfo/{inscode}", symbol, "InstrumentShares")
    info = unwrap_dict(payload, ("instrumentInfo",))
    bounds = extract_static_threshold(info, day)
    limits_payload = None
    if bounds is None:
        # The date-specific endpoint is a fallback when InstrumentInfo omits
        # staticThreshold or returns a malformed/stale record.
        limits_payload = api_get(
            f"MarketData/GetStaticThreshold/{inscode}/{day}",
            symbol, "StaticThreshold",
        )
        bounds = extract_static_threshold(limits_payload, day)
    if bounds is not None:
        cache_set(conn, limit_key, {"low": bounds[0], "high": bounds[1]})
    elif payload is not None or limits_payload is not None:
        # Unknown is NOT an inferred limit. Suppress queue-state alerts until a
        # subsequent refresh can verify the actual trading-day limits.
        cache_set(conn, limit_key, {"unavailable": True})
    shares = to_float(info.get("zTitad"), 0)
    previous = conn.execute("SELECT shares FROM instrument_shares WHERE inscode=? ORDER BY date DESC LIMIT 1",
                            (str(inscode),)).fetchone()
    changed = shares > 0 and previous is not None and shares != previous["shares"]
    history_key = f"share_events:{inscode}:{day}"
    events_ok = cache_get(conn, history_key, 24 * 60) is not None
    if changed or not events_ok:
        events_ok = False
        if changed:
            conn.execute("DELETE FROM cache WHERE cache_key=?", (history_key,))
            conn.commit()
        events_payload = api_get(f"Instrument/GetInstrumentShareChange/{inscode}", symbol, "ShareChangeHistory")
        # An empty successful list is valid; a failed request is not a valid empty history.
        if isinstance(events_payload, list) or (isinstance(events_payload, dict)
                                               and isinstance(events_payload.get("instrumentShareChange"), list)):
            store_share_changes(conn, inscode, unwrap_list(events_payload, ("instrumentShareChange",)))
            cache_set(conn, history_key, True)
            events_ok = True
    if math.isfinite(shares) and shares > 0:
        conn.execute("INSERT OR REPLACE INTO instrument_shares VALUES(?,?,?)", (str(inscode), day, shares))
        conn.commit()
        if events_ok:
            cache_set(conn, key, True)


def allowed_price_bounds(conn, inscode, day):
    """Return verified allowed low/high for this symbol and local session only."""
    if not inscode or not day:
        return None
    limits = cache_get(conn, f"allowed_prices:{inscode}:{day}", 15)
    if not isinstance(limits, dict):
        return None
    low, high = to_float(limits.get("low"), 0), to_float(limits.get("high"), 0)
    return (low, high) if low > 0 and high >= low else None


def share_count_on_date(conn, inscode, day):
    """Dated step function, including old capital before the first known event."""
    if not inscode:
        return None
    events = conn.execute("SELECT date,old_shares,new_shares FROM instrument_share_changes WHERE inscode=? ORDER BY date,old_shares",
                          (str(inscode),)).fetchall()
    anchors = [(r["date"], r["new_shares"]) for r in events if r["date"] <= day]
    observed = conn.execute("SELECT date,shares FROM instrument_shares WHERE inscode=? AND date<=? ORDER BY date DESC LIMIT 1",
                            (str(inscode), day)).fetchone()
    if observed:
        anchors.append((observed["date"], observed["shares"]))
    if anchors:
        return max(anchors, key=lambda r: r[0])[1]
    if events:
        return events[0]["old_shares"]
    first = conn.execute("SELECT shares FROM instrument_shares WHERE inscode=? ORDER BY date LIMIT 1",
                         (str(inscode),)).fetchone()
    return first["shares"] if first else None


def comparable_volume(conn, symbol, row, day):
    volume = to_float(row.get("volume"), 0)
    inscode = row.get("inscode") or meta_get(conn, f"inscode:{symbol}")
    shares_then = share_count_on_date(conn, inscode, to_int(row.get("date"), 0))
    shares_now = share_count_on_date(conn, inscode, day)
    return volume * shares_now / shares_then if shares_then and shares_now else volume


def previous_volume_average(conn, symbol, day, sessions=20):
    # Today and suspended/zero-volume sessions are never part of the denominator.
    rows = [r for r in get_daily_rows(conn, symbol)
            if to_int(r.get("date"), 0) < day and to_float(r.get("volume"), 0) > 0][-sessions:]
    return (sum(comparable_volume(conn, symbol, r, day) for r in rows)/len(rows), len(rows)) if rows else (None, 0)


def save_client_intraday(conn, live, captured_at=None):
    """Archive raw endpoint data, including its quality and origin; not an alert baseline."""
    current = live.get("current") or {}
    symbol = live.get("symbol") or ""
    day = to_int(current.get("dEven"), 0)
    if not symbol or not day:
        return
    sample = client_snapshot(live, captured_at)
    def clean(value):
        return value if value is None or math.isfinite(value) else None
    fields = {key: clean(sample[key]) for key in CLIENT_FIELDS}
    rbv, rsv = fields["real_buy_volume"], fields["real_sell_volume"]
    lbv, lsv = fields["legal_buy_volume"], fields["legal_sell_volume"]
    rbc, rsc = fields["real_buy_count"], fields["real_sell_count"]
    avg_buy = safe_div(rbv, rbc)
    avg_sell = safe_div(rsv, rsc)
    ready = sample["ready"]
    bp = real_buyer_power(rbv, rsv, rbc, rsc) if ready else None
    record = dict(
        symbol=symbol, date=day, captured_at=sample["captured_at"],
        market_time=format_time(current.get("hEven") or current.get("lastHEven")),
        last_price=to_float(current.get("pDrCotVal"), 0),
        closing_price=to_float(current.get("pClosing"), 0),
        volume=to_float(current.get("qTotTran5J"), 0),
        **fields, avg_real_buy_volume=avg_buy if ready else None,
        avg_real_sell_volume=avg_sell if ready else None, buyer_power=bp,
        real_net_volume=rbv-rsv if ready else None,
        legal_net_volume=lbv-lsv if ready else None,
        capture_source=live.get("capture_source", "manual"),
        price_received_at=live.get("price_received_at"),
        client_received_at=sample["captured_at"],
        classified_volume=sample.get("classified_volume") if sample["status"] in ("READY", "EMPTY") else None,
        client_status=live.get("_client_status", sample["status"]),
    )
    columns = ",".join(record)
    conn.execute(f"INSERT OR REPLACE INTO client_intraday ({columns}) VALUES ({','.join('?' for _ in record)})",
                 list(record.values()))
    conn.commit()


def get_client_intraday_rows(conn, date_value=None):
    if date_value:
        rows = conn.execute("""
            SELECT * FROM client_intraday WHERE date=?
            ORDER BY captured_at, symbol
        """, (date_value,)).fetchall()
    else:
        rows = conn.execute("""
            SELECT * FROM client_intraday ORDER BY date, captured_at, symbol
        """).fetchall()
    return [dict(r) for r in rows]



def save_best_limits_intraday(conn, live, captured_at=None):
    """Persist the visible order book every fast snapshot."""
    current = live.get("current") or {}
    symbol = live.get("symbol") or ""
    date_value = to_int(current.get("dEven"), 0)
    if not symbol or not date_value:
        return

    captured_at = live.get("book_received_at") or captured_at or received_clock()
    rows = live.get("best") or []
    for i, r in enumerate(rows, 1):
        if not isinstance(r, dict):
            continue
        level_no = to_int(r.get("number"), i) or i
        conn.execute("""
            INSERT OR REPLACE INTO best_limits_intraday(
                symbol,date,captured_at,level_no,
                buy_price,buy_volume,buy_count,
                sell_price,sell_volume,sell_count,capture_source
            ) VALUES(?,?,?,?,?,?,?,?,?,?,?)
        """, (
            symbol, date_value, captured_at, level_no,
            to_float(r.get("pMeDem"), 0),
            to_float(r.get("qTitMeDem"), 0),
            to_float(r.get("zOrdMeDem"), 0),
            to_float(r.get("pMeOf"), 0),
            to_float(r.get("qTitMeOf"), 0),
            to_float(r.get("zOrdMeOf"), 0),
            live.get("capture_source", "manual"),
        ))
    conn.commit()


def get_best_limits_intraday_rows(conn, date_value=None):
    if date_value:
        rows = conn.execute("""
            SELECT * FROM best_limits_intraday
            WHERE date=?
            ORDER BY captured_at, symbol, level_no
        """, (date_value,)).fetchall()
    else:
        rows = conn.execute("""
            SELECT * FROM best_limits_intraday
            ORDER BY date, captured_at, symbol, level_no
        """).fetchall()
    return [dict(r) for r in rows]


def previous_client_snapshot(conn, symbol, date_value, captured_at):
    return alert_sample(conn, symbol, date_value, "client", before=captured_at)


def _hms_to_seconds(value):
    try:
        hh, mm, ss = str(value).split(":")[:3]
        return int(hh)*3600 + int(mm)*60 + float(ss)
    except (ValueError, TypeError):
        return None


def _seconds_to_hms(value):
    value = max(0, min(86399, int(value)))
    hh, rem = divmod(value, 3600)
    mm, ss = divmod(rem, 60)
    return f"{hh:02d}:{mm:02d}:{ss:02d}"


def momentum_reference_snapshot(conn, symbol, date_value, captured_at, kind="client"):
    """Fast-only references; Heavy timestamps never enter alert windows."""
    seconds = _hms_to_seconds(captured_at)
    if seconds is None:
        return None
    return alert_sample(conn, symbol, date_value, kind,
                        lower=_seconds_to_hms(seconds-MOMENTUM_MAX_SECONDS),
                        upper=_seconds_to_hms(seconds-MOMENTUM_MIN_SECONDS), oldest=True)


def latest_30s_delta(conn, symbol, date_value):
    rows = conn.execute("""SELECT payload FROM alert_samples
        WHERE symbol=? AND date=? AND kind='client'
        ORDER BY captured_at DESC LIMIT 2""", (symbol, date_value)).fetchall()
    if len(rows) < 2:
        return None
    cur, prev = [json.loads(row["payload"]) for row in rows]
    change = client_interval(cur, prev)
    if change is None:
        return None
    return {"captured_at": cur["captured_at"],
            "d_buy_v": change["real_buy_volume"], "d_sell_v": change["real_sell_volume"],
            "d_buy_c": change["real_buy_count"], "d_sell_c": change["real_sell_count"],
            "net": change["real_buy_volume"]-change["real_sell_volume"]}


def previous_book_snapshot(conn, symbol, date_value, captured_at):
    row = conn.execute("""
        SELECT captured_at FROM best_limits_intraday
        WHERE symbol=? AND date=? AND captured_at<? AND capture_source='fast'
        ORDER BY captured_at DESC LIMIT 1
    """, (symbol, date_value, captured_at)).fetchone()
    if not row:
        return []
    return [dict(r) for r in conn.execute("""
        SELECT * FROM best_limits_intraday
        WHERE symbol=? AND date=? AND captured_at=? AND capture_source='fast'
        ORDER BY level_no
    """, (symbol, date_value, row["captured_at"]))]


def queue_reference_snapshot(conn, symbol, date_value, captured_at):
    """Return a visible order-book snapshot roughly 3-5 minutes earlier."""
    cur_sec = _hms_to_seconds(captured_at)
    if cur_sec is None or cur_sec < QUEUE_CHANGE_MIN_SECONDS:
        return []

    lower_hms = _seconds_to_hms(max(0, cur_sec - QUEUE_CHANGE_MAX_SECONDS))
    upper_hms = _seconds_to_hms(max(0, cur_sec - QUEUE_CHANGE_MIN_SECONDS))
    row = conn.execute("""
        SELECT captured_at FROM best_limits_intraday
        WHERE symbol=? AND date=? AND capture_source='fast'
          AND captured_at>=? AND captured_at<=?
        ORDER BY captured_at ASC
        LIMIT 1
    """, (symbol, date_value, lower_hms, upper_hms)).fetchone()
    if not row:
        return []
    ts = row["captured_at"]
    rows = conn.execute("""
        SELECT * FROM best_limits_intraday
        WHERE symbol=? AND date=? AND capture_source='fast' AND captured_at=?
        ORDER BY level_no
    """, (symbol, date_value, ts)).fetchall()
    return [dict(r) for r in rows]


def fmt_compact_num(x):
    x = to_float(x, 0)
    ax = abs(x)
    if ax >= 1_000_000_000:
        return f"{x/1_000_000_000:.2f}B"
    if ax >= 1_000_000:
        return f"{x/1_000_000:.2f}M"
    if ax >= 1_000:
        return f"{x/1_000:.0f}K"
    return f"{x:,.0f}"


def fmt_toman(x):
    x = to_float(x, 0)
    ax = abs(x)
    sign = "-" if x < 0 else ""
    if ax >= 1_000_000_000:
        return f"{sign}{ax/1_000_000_000:.2f} میلیارد"
    if ax >= 1_000_000:
        return f"{sign}{ax/1_000_000:.1f} میلیون"
    if ax >= 1_000:
        return f"{sign}{ax/1_000:.0f} هزار"
    return f"{x:,.0f}"


def fmt_price_pct(price, yesterday=None, pct=None):
    """Format every displayed price with its day change in parentheses.

    Example: 2,328 (+2.96%).  If pct is supplied it is used directly;
    otherwise it is calculated versus yesterday's price.
    """
    price = to_float(price, 0)
    if price <= 0:
        return "-"
    if pct is None:
        yesterday = to_float(yesterday, 0)
        pct = pct_change(price, yesterday) if yesterday > 0 else 0.0
    else:
        pct = to_float(pct, 0)
    return f"{price:,.0f} ({pct:+.2f}%)"


def estimate_trade_value_toman(shares, price_rial):
    return to_float(shares, 0) * to_float(price_rial, 0) / 10.0


def real_buyer_power(buy_volume, sell_volume, buy_count, sell_count):
    """Buyer/seller mean-volume ratio; use cumulative day counts for daily BP.

    With count deltas this is only a proxy: traders already counted earlier
    may also trade in the interval, so the deltas are not active-trader counts.
    Missing/zero inputs must not turn into zero or infinite buyer power.
    """
    values = [to_float(x, 0) for x in (buy_volume, sell_volume, buy_count, sell_count)]
    if any(not math.isfinite(x) or x <= 0 for x in values):
        return None
    buy_volume, sell_volume, buy_count, sell_count = values
    return (buy_volume / buy_count) / (sell_volume / sell_count)


def format_real_buyer_power(buy_volume, sell_volume, buy_count, sell_count, previous):
    bp = real_buyer_power(buy_volume, sell_volume, buy_count, sell_count)
    old_bp = real_buyer_power(
        previous.get("real_buy_volume"), previous.get("real_sell_volume"),
        previous.get("real_buy_count"), previous.get("real_sell_count"),
    )
    if bp is None:
        return "قدرت خریدار امروز: نامشخص"
    display = alert_rtl_change(f"{old_bp:.2f}", f"{bp:.2f}") if old_bp is not None else alert_ltr(f"{bp:.2f}")
    return f"قدرت خریدار امروز: {display}"


def format_interval_buyer_power(buy, sell, buyers, sellers):
    label = "قدرت خریدار بازه (تخمینی): "
    if buyers == 0 and sellers == 0:
        return label + "نامشخص؛ خریدار و فروشنده جدید اضافه نشدند"
    if buyers == 0:
        return label + "نامشخص؛ خریدار جدید اضافه نشد"
    if sellers == 0:
        return label + "نامشخص؛ فروشنده جدید اضافه نشد"
    proxy = real_buyer_power(buy, sell, buyers, sellers)
    if proxy is None:
        return label + "نامشخص؛ حجم خرید یا فروش بازه صفر است"
    return label + alert_ltr(f"{proxy:.2f}")


def alert_ltr(value):
    """Keep numeric fragments in their written order inside Persian Telegram text."""
    return "\u2066" + str(value) + "\u2069"


def alert_rtl_change(before, now):
    """RTL reading: previous at right, current at left; isolate numeric fragments."""
    return "\u2067" + alert_ltr(before) + " ← " + alert_ltr(now) + "\u2069"


def alert_shares(value):
    return alert_ltr(fmt_compact_num(value)) + " سهم"


def book_shares(value):
    amount = fmt_compact_num(value)
    unit = {"K": "هزار", "M": "میلیون", "B": "میلیارد"}.get(amount[-1])
    return f"{amount[:-1]} {unit} سهم" if unit else amount + " سهم"


def alert_money(value):
    value = to_float(value, 0)
    if abs(value) >= 1_000_000_000:
        return alert_ltr(f"{value/1_000_000_000:.2f}") + " میلیارد تومان"
    if abs(value) >= 1_000_000:
        return alert_ltr(f"{value/1_000_000:.1f}") + " میلیون تومان"
    if abs(value) >= 1_000:
        return alert_ltr(f"{value/1_000:.1f}") + " هزار تومان"
    return alert_ltr(f"{value:,.0f}") + " تومان"


def format_estimated_side_average(side, volume, new_people, price, group="حقیقی"):
    """Show total and estimated per-new-person flow together, for either group."""
    line = f"{side} {group}: {alert_shares(volume)}"
    if price > 0:
        line += " ≈ " + alert_money(estimate_trade_value_toman(volume, price))
    if new_people > 0:
        average = volume/new_people
        line += f"\nسرانه تخمینی ({alert_ltr(f'{new_people:,.0f}')} نفر جدید): {alert_shares(average)}"
        if price > 0:
            line += " ≈ " + alert_money(estimate_trade_value_toman(average, price))
    elif group != "حقیقی":
        person = "خریدار" if side == "خرید" else "فروشنده"
        line += f"\n{person} جدید اضافه نشد"
    return line


def _decorate_alert_line(line):
    """HTML-safe, understated Telegram emphasis; preserve every source number."""
    raw = str(line).strip()
    if not raw:
        return ""
    prefixes = (
        ("قیمت", "💰"), ("آخرین", "💰"), ("پایانی", "💰"),
        ("حجم", "📦"), ("ارزش", "💵"), ("میانگین ارزش", "💵"),
        ("معامله بازه", "📦"), ("زمان دریافت", "⏱️"),
        ("خرید", "🟢"), ("فروش", "🔴"),
        ("خالص ورود", "🟢"), ("خالص خروج", "🔴"),
        ("خالص خرید", "🟢"), ("خالص فروش", "🔴"),
        ("قدرت", "⚡"), ("سرانه", "👥"),
        ("نسبت", "⚖️"), ("تغییر", "🔄"),
        ("حداقل", "🔍"), ("سهم بازه", "📊"),
    )
    marker = next((emoji for prefix, emoji in prefixes if raw.startswith(prefix)), "▪️")
    left, colon, right = raw.partition(":")
    if colon and len(left) <= 55:
        formatted = f"<b>{html.escape(left)}:</b>{html.escape(right)}"
    else:
        formatted = html.escape(raw)
    return marker + " " + formatted


def _alert_icon(title):
    """Leading icon only when the title does not already start with an emoji."""
    first = str(title).lstrip()[:1]
    return "" if (first and not first.isalnum()) else "📢 "


def format_market_alert(title, symbol, captured_at, sections, minutes=None):
    """Decorated intraday alert; returned HTML must use Telegram HTML parse mode.

    Channel layout: headline + symbol hashtag + time -> key facts (always visible)
    -> details inside a collapsible quote -> brand footer.  Every source number is kept."""
    clock = alert_ltr(str(captured_at).split(".")[0])
    if minutes is not None:
        if minutes < 1:
            clock += " · " + alert_ltr(f"{minutes*60:.0f}") + " ثانیه"
        else:
            clock += " · " + alert_ltr(f"{minutes:.1f}") + " دقیقه"
    heading = (f"{_alert_icon(title)}<b>{html.escape(title)}</b>\n"
               f"🏷 <b>{html.escape(symbol_tag(symbol))}</b>  ·  🕒 {clock}")
    usable = [str(section).strip() for section in sections if section and str(section).strip()]
    if not usable:
        return heading
    # The detailed report may contain seven subparagraphs; a queue alert has just one.
    first_group = usable[:2] if len(usable) > 2 else usable
    second_group = usable[2:] if len(usable) > 2 else []
    def group_text(items):
        return "\n\n".join("\n".join(_decorate_alert_line(line)
                            for line in block.splitlines() if line.strip()) for block in items)
    blocks = [heading, "📊 <b>اطلاعات مهم تابلو</b>\n" + group_text(first_group)]
    if second_group:
        # Collapsed by default in the channel feed: short message, details one tap away.
        blocks.append("<blockquote expandable>🔍 <b>جزئیات و جریان معاملات</b>\n\n"
                      + group_text(second_group) + "</blockquote>")
    blocks.append("┈┈┈┈┈┈┈┈┈┈┈┈┈┈\n📡 <b>نبض تابلو | هشدار بورس</b>\n@NabzTablo")
    return "\n\n".join(blocks)


def format_trade_window_alert(conn, live, reference, captured_at, title, extra="", flow_reference=None,
                              flow_segments=None, residual=False, duration_override=None):
    """Price window and received ClientType updates are deliberately labelled separately."""
    current = live.get("current") or {}
    reference = reference or {}
    sample = published_client_snapshot(conn, live)
    flow_reference = flow_reference if flow_reference is not None else reference
    change = client_interval(sample, flow_reference)
    if flow_segments is not None:
        change = sum_flow_segments(flow_segments)
        flow_reference = flow_segments[0][0] if flow_segments else {}
    price = to_float(current.get("pDrCotVal"), 0)
    old_price = to_float(reference.get("last_price"), 0)
    yesterday = to_float(current.get("priceYesterday"), 0)
    price_at = live.get("price_received_at") or captured_at
    cur_sec, ref_sec = _hms_to_seconds(price_at), _hms_to_seconds(reference.get("captured_at"))
    minutes = (cur_sec-ref_sec)/60 if cur_sec is not None and ref_sec is not None and cur_sec >= ref_sec else None
    if duration_override is not None:
        minutes = duration_override
    current_display = fmt_price_pct(price, yesterday)
    display = (alert_rtl_change(fmt_price_pct(old_price, yesterday), current_display)
               if old_price > 0 and old_price != price else alert_ltr(current_display))
    sections = [f"قیمت: {display}"]
    if change and change["classified_volume"] > 0:
        total = change["classified_volume"]
        flow_end = flow_segments[-1][1] if flow_segments else sample
        clock = alert_rtl_change(str(flow_reference["captured_at"]).split(".")[0],
                                 str(flow_end["captured_at"]).split(".")[0])
        note = "جمع بخش‌های گزارش‌نشده در پنجرهٔ ۵ دقیقه\n" if flow_segments and len(flow_segments) > 1 else ""
        volume_label = "حجم گزارش‌نشده" if residual else "حجم بازه"
        sections.append(f"زمان دریافت آمار: {clock}\n"
                        + note + f"{volume_label}: {alert_shares(total)} ≈ {alert_money(estimate_trade_value_toman(total, price))}")
        real_lines = [format_estimated_side_average(side, change[f"real_{key}_volume"],
                       change[f"real_{key}_count"], price)
                      for side, key in (("خرید", "buy"), ("فروش", "sell"))
                      if change[f"real_{key}_volume"] > 0]
        sections.append("\n\n".join(real_lines))
        legal = format_legal_flow(change["legal_buy_volume"], change["legal_sell_volume"],
                                  price, change["legal_buy_count"], change["legal_sell_count"])
        if legal:
            sections.append(legal)
        net = change["real_buy_volume"]-change["real_sell_volume"]
        if net:
            label = "خالص ورود حقیقی" if net > 0 else "خالص خروج حقیقی"
            sections.append(f"{label}: {alert_shares(abs(net))} ≈ {alert_money(estimate_trade_value_toman(abs(net), price))}")
        sections.append(format_interval_buyer_power(change["real_buy_volume"], change["real_sell_volume"],
                                                    change["real_buy_count"], change["real_sell_count"]))
    if sample:
        daily = [format_real_buyer_power(sample["real_buy_volume"], sample["real_sell_volume"],
                                        sample["real_buy_count"], sample["real_sell_count"],
                                        flow_reference)]
        day_volume = sample["classified_volume"]
        if change and change["classified_volume"] > 0:
            daily.append("سهم بازه از حجم کل: " + alert_ltr(f'{100*change["classified_volume"]/day_volume:.2f}%'))
        line = "حجم کل: " + alert_shares(day_volume)
        average, sessions = previous_volume_average(conn, live.get("symbol") or "?",
                                                     to_int(current.get("dEven"), 0))
        if average:
            digits = str(sessions).translate(str.maketrans("0123456789", "۰۱۲۳۴۵۶۷۸۹"))
            line += f"؛ {alert_ltr(f'{day_volume/average:.2f}')} برابر میانگین {digits} جلسه"
            if sessions < 20:
                line += " (سابقه محدود)"
        daily.append(line)
        sections.append("\n".join(daily))
    if extra:
        sections.append(extra)
    return format_market_alert(title, live.get("symbol") or "?", price_at, sections, minutes=minutes)


def format_legal_flow(buy_v, sell_v, price_rial, buy_count_delta=0, sell_count_delta=0, label="حقوقی"):
    return "\n\n".join(format_estimated_side_average(side, volume, count, price_rial, label)
                          for side, volume, count in (("خرید", buy_v, buy_count_delta),
                                                       ("فروش", sell_v, sell_count_delta))
                          if volume > 0)


def format_book_alert(title, symbol, captured_at, yesterday, label="صف",
                      before=None, now=None, before_price=0, now_price=0, traded=None):
    preopen = is_preopen(captured_at)
    price_label = "قیمت سفارش" if preopen else "قیمت"
    if preopen:
        title += " — پیش‌گشایش"
    lines = []
    if before_price > 0 and now_price > 0 and before_price != now_price:
        lines.append(price_label + ": " + alert_rtl_change(fmt_price_pct(before_price, yesterday), fmt_price_pct(now_price, yesterday)))
    elif max(before_price, now_price) > 0:
        lines.append(price_label + ": " + alert_ltr(fmt_price_pct(now_price or before_price, yesterday)))
    if before is not None and now is not None:
        # Keep Persian units on both operands even if the client strips direction isolates.
        lines.append(f"حجم {label}: " + alert_rtl_change(book_shares(before), book_shares(now)))
        if before > 0:
            lines.append("تغییر: " + alert_ltr(f"{pct_change(now, before):+.1f}%"))
    elif now is not None:
        lines.append(f"حجم {label}: {alert_shares(now)}")
    elif before is not None:
        lines.append(f"حجم {label} قبلی: {alert_shares(before)}")
    if before is not None and now is not None and before_price > 0 and now_price > 0:
        lines.append("ارزش: " + alert_rtl_change(
            fmt_toman(estimate_trade_value_toman(before, before_price)),
            fmt_toman(estimate_trade_value_toman(now, now_price))) + " تومان")
    elif now is not None and now_price > 0:
        lines.append("ارزش: " + alert_money(estimate_trade_value_toman(now, now_price)))
    elif before is not None and before_price > 0:
        lines.append("ارزش قبلی: " + alert_money(estimate_trade_value_toman(before, before_price)))
    if not preopen and traded is not None and traded > 0:
        lines.append(f"معامله بازه: {alert_shares(traded)}")
    return format_market_alert(title, symbol, captured_at, ["\n".join(lines)])


def book_state(book, allowed_bounds=None):
    rows = [r for r in (book or []) if isinstance(r, dict)]
    total_buy = sum(max(0.0, to_float(r.get("qTitMeDem", r.get("buy_volume", 0))) ) for r in rows)
    total_sell = sum(max(0.0, to_float(r.get("qTitMeOf", r.get("sell_volume", 0))) ) for r in rows)
    best_buy = max([to_float(r.get("pMeDem", r.get("buy_price", 0))) for r in rows] + [0.0])
    sell_prices = [to_float(r.get("pMeOf", r.get("sell_price", 0))) for r in rows]
    sell_prices = [p for p in sell_prices if p > 0]
    best_sell = min(sell_prices) if sell_prices else 0.0
    # priceMin/priceMax from ClosingPriceInfo are *traded* bounds, not allowed limits.
    if allowed_bounds:
        allowed_low, allowed_high = allowed_bounds
        if total_buy > 0 and total_sell <= 0 and abs(best_buy - allowed_high) < 0.5:
            queue_volume = sum(max(0.0, to_float(r.get("qTitMeDem", r.get("buy_volume", 0))))
                               for r in rows if abs(to_float(r.get("pMeDem", r.get("buy_price", 0))) - allowed_high) < 0.5)
            return "buy_queue", queue_volume, best_buy
        if total_sell > 0 and total_buy <= 0 and abs(best_sell - allowed_low) < 0.5:
            queue_volume = sum(max(0.0, to_float(r.get("qTitMeOf", r.get("sell_volume", 0))))
                               for r in rows if abs(to_float(r.get("pMeOf", r.get("sell_price", 0))) - allowed_low) < 0.5)
            return "sell_queue", queue_volume, best_sell
    return "normal", max(total_buy, total_sell), 0.0


def visible_queue_order_count(book, queue_kind):
    """Active order counts as reported by visible levels, not unique people.

    A count is usable only if every level with positive queue-side volume has
    a positive, finite order count. Missing depth/count means omit the average.
    """
    if queue_kind not in ("buy_queue", "sell_queue"):
        return None
    volume_key, count_key = (("qTitMeDem", "zOrdMeDem") if queue_kind == "buy_queue"
                             else ("qTitMeOf", "zOrdMeOf"))
    fallback_volume, fallback_count = (("buy_volume", "buy_count") if queue_kind == "buy_queue"
                                       else ("sell_volume", "sell_count"))
    total = 0
    present = False
    for row in book or []:
        if not isinstance(row, dict):
            continue
        volume = to_float(row.get(volume_key, row.get(fallback_volume)), 0)
        if volume <= 0:
            continue
        value = row.get(count_key, row.get(fallback_count))
        count = to_float(value, float("nan"))
        if not math.isfinite(count) or count <= 0 or int(count) != count:
            return None
        present = True
        total += int(count)
    return total if present and total > 0 else None


def average_queue_order_value_toman(volume, price, order_count):
    if not order_count or volume <= 0 or price <= 0:
        return None
    return estimate_trade_value_toman(volume, price)/order_count


def official_volume_between_books(conn, symbol, date_value, from_book_at, to_book_at):
    """Conservative executed-volume ceiling for a queue-change interval.

    Only same-day, fresh reception timestamps are compared; if either official
    observation is stale, missing, non-monotonic or temporally reversed, return
    None rather than inferring cancellations from an unreliable time window.
    Total trades are NOT necessarily trades at the queue price.
    """
    t0, t1 = _hms_to_seconds(from_book_at), _hms_to_seconds(to_book_at)
    if t0 is None or t1 is None or t1 <= t0:
        return None
    before = alert_sample(conn, symbol, date_value, "observation", upper=from_book_at)
    after = alert_sample(conn, symbol, date_value, "observation", upper=to_book_at)
    if not before or not after:
        return None
    b0, b1 = _hms_to_seconds(before.get("captured_at")), _hms_to_seconds(after.get("captured_at"))
    if b0 is None or b1 is None or b1 <= b0:
        return None
    if (t0-b0 > QUEUE_TRADE_MATCH_MAX_LAG_SECONDS
            or t1-b1 > QUEUE_TRADE_MATCH_MAX_LAG_SECONDS
            or b0 > t0 or b1 > t1):
        return None
    v0 = to_float(before.get("volume"), float("nan"))
    v1 = to_float(after.get("volume"), float("nan"))
    if not (math.isfinite(v0) and math.isfinite(v1) and v1 >= v0 >= 0):
        return None
    m0 = to_int(before.get("market_time"), 0)
    m1 = to_int(after.get("market_time"), 0)
    if m0 and m1 and m1 < m0:
        return None
    return v1-v0


def format_queue_change_alert(title, symbol, clock, yesterday,
                              before_volume, after_volume, before_price, after_price,
                              before_book, after_book, queue_kind, traded=None):
    """Compact, evidence-calibrated Telegram queue change alert."""
    lines = []
    price = after_price or before_price
    if price > 0:
        lines.append("قیمت: " + alert_ltr(fmt_price_pct(price, yesterday)))
    change = pct_change(after_volume, before_volume)
    volume_text = alert_rtl_change(book_shares(before_volume), book_shares(after_volume))
    if change is not None:
        volume_text += " (" + alert_ltr(f"{change:+.1f}%") + ")"
    lines.append("حجم صف: " + volume_text)
    if before_price > 0 and after_price > 0:
        lines.append("ارزش صف: " + alert_rtl_change(
            fmt_toman(estimate_trade_value_toman(before_volume, before_price)),
            fmt_toman(estimate_trade_value_toman(after_volume, after_price))) + " تومان")
    old_average = average_queue_order_value_toman(
        before_volume, before_price, visible_queue_order_count(before_book, queue_kind))
    new_average = average_queue_order_value_toman(
        after_volume, after_price, visible_queue_order_count(after_book, queue_kind))
    if old_average is not None and new_average is not None:
        lines.append("میانگین ارزش هر سفارش: " + alert_rtl_change(
            fmt_toman(old_average), fmt_toman(new_average)) + " تومان")
    elif new_average is not None:
        lines.append("میانگین ارزش هر سفارش: " + alert_money(new_average))
    if after_volume < before_volume and traded is not None:
        # A trade on another price cannot remove more than 'traded' shares from
        # this queue. New orders may obscure *additional* cancellations.
        nontrade_lower_bound = max(0, before_volume-after_volume-traded)
        if nontrade_lower_bound >= max(10_000, 0.10*(before_volume-after_volume)):
            lines.append("حداقل کاهش غیرمعامله‌ای: " + book_shares(nontrade_lower_bound))
    return format_market_alert(title, symbol, clock, ["\n".join(lines)])


def pct_emoji(x):
    x = to_float(x, 0)
    if x > 0:
        return "🟢"
    if x < 0:
        return "🔴"
    return "⚪️"



def alert_threshold_shares(conn, symbol, fraction=None, date_value=None):
    fraction = ALERT_DAILY_VOLUME_FRACTION if fraction is None else fraction
    day = date_value or int(tehran_now().strftime("%Y%m%d"))
    average, _ = previous_volume_average(conn, symbol, day)
    return max(float(ALERT_MIN_SHARES), (average or 0)*fraction)


def alert_history_sufficient(symbol, sessions):
    return sessions >= (SHORT_HISTORY_MIN_SESSIONS if symbol in SHORT_HISTORY_SYMBOLS else 20)


def material_volume_burst(conn, symbol, day, volume, daily_volume):
    """Validate volume headlines; explicitly allow verified recent listings with >=10 sessions."""
    avg, sessions = previous_volume_average(conn, symbol, day, sessions=20)
    if not alert_history_sufficient(symbol, sessions) or not avg or avg <= 0 or daily_volume <= 0:
        return False
    if not math.isfinite(volume) or volume <= 0:
        return False
    return volume >= max(float(ALERT_MIN_SHARES),
                         daily_volume * VOLUME_BURST_MIN_DAY_FRACTION,
                         avg * VOLUME_BURST_MIN_AVG20_FRACTION)


def alert_allowed(conn, key, cooldown_seconds=None):
    now = time.time()
    cooldown = ALERT_COOLDOWN_SECONDS if cooldown_seconds is None else max(1, int(cooldown_seconds))
    last = to_float(meta_get(conn, f"alert_ts:{key}", "0"), 0)
    if now - last < cooldown:
        return False
    meta_set(conn, f"alert_ts:{key}", str(now))
    return True


def current_has_trades(current):
    market_time = to_int(current.get("hEven") or current.get("lastHEven"), 0)
    return (to_float(current.get("qTotTran5J"), 0) > 0
            and to_float(current.get("pDrCotVal"), 0) > 0 and market_time >= TRADING_START_HHMMSS)


def is_preopen(captured_at):
    seconds = _hms_to_seconds(captured_at)
    return seconds is not None and 8 * 3600 + 45 * 60 <= seconds < 9 * 3600


def real_flow_signal(change, price, threshold):
    """Per-side money bands after the existing volume/concentration conditions.

    The 150m estimated average exception is only for purchases below 200m.
    A side with no new people still has a valid volume/value but no invented average.
    """
    candidates = []
    for key, side in (("buy", "خرید"), ("sell", "فروش")):
        volume = change[f"real_{key}_volume"]
        count = change[f"real_{key}_count"]
        if volume <= 0 or count > CONCENTRATED_MAX_NEW_PEOPLE or price <= 0:
            continue
        value = estimate_trade_value_toman(volume, price)
        # A genuinely high cash amount must not be suppressed by a share-count floor.
        # Keep the original concentration and ClientType validation requirements.
        if volume < threshold and value <= REAL_FLOW_HEAVY_TOMAN:
            continue
        if value > REAL_FLOW_HEAVY_TOMAN:
            candidates.append((2, side, "سنگین"))
        elif value >= REAL_FLOW_NOTICE_TOMAN:
            candidates.append((1, side, "قابل‌توجه"))
        elif key == "buy" and count > 0 and value / count >= SMALL_BUY_MIN_AVERAGE_TOMAN:
            candidates.append((0, side, "با سرانه قابل‌توجه"))
    if not candidates:
        return None
    rank = max(c[0] for c in candidates)
    selected = [c for c in candidates if c[0] == rank]
    side = " و ".join(c[1] for c in selected)
    emoji = "🚨" if rank == 2 else "🔎"
    if rank == 0:
        return "🔎 خرید حقیقی با سرانه قابل‌توجه"
    return f"{emoji} {side} {selected[0][2]} حقیقی"


class MarketAlert(str):
    """A normal Telegram string with durable delivery/coverage metadata."""
    def __new__(cls, text, report):
        value = super().__new__(cls, text)
        value.report = report
        value.report_id = hashlib.sha256((text + json.dumps(report, sort_keys=True,
                                         ensure_ascii=False)).encode()).hexdigest()
        return value


def market_targets():
    """Important market alerts go to the CHANNEL only.  The private chat keeps the Excel file,
    /status and error notices; it receives market alerts only when no channel is configured."""
    channel = str(TELEGRAM_CHANNEL_ID or "").strip()
    if channel:
        return [channel]
    private = str(TELEGRAM_CHAT_ID or "").strip()
    return [private] if private else []


def coverage_reports(conn, symbol, day, include_pending=False):
    targets = market_targets()
    target = targets[0] if targets else "preview"
    rows = []
    tables = ("market_alert_receipts", "market_alert_outbox") if include_pending else ("market_alert_receipts",)
    for table in tables:
        rows.extend(conn.execute(f"""SELECT payload,created,rowid FROM {table}
            WHERE target=? AND symbol=? AND date=?""", (target, symbol, day)).fetchall())
    return [json.loads(row["payload"]) for row in sorted(rows, key=lambda r:(r["created"], r["rowid"]))]


def sum_flow_segments(segments):
    total = dict.fromkeys(list(CLIENT_FIELDS) + ["classified_volume"], 0)
    for before, after in segments:
        delta = client_interval(after, before)
        if delta is None:
            return None
        for key in total:
            total[key] += delta[key]
    return total if segments else None


def unreported_flow(conn, symbol, day, before, after, planned=(), reserve_pending=False):
    """Subtract the union of actually delivered intervals, preserving exact counters."""
    if client_interval(after, before) is None:
        return []
    floor = meta_get(conn, f"coverage_client_floor:{day}:{symbol}")
    if floor:
        floor = json.loads(floor)
        if floor.get("epoch", 0) != after.get("epoch", 0):
            return []
        if floor["captured_at"] > before["captured_at"]:
            before = floor
    if client_interval(after, before) is None:
        return []
    remaining = [(before, after)]
    # Pending ranges remain in the durable retry queue, rather than being enqueued
    # a second time. They are never recorded as successfully delivered coverage.
    reports = coverage_reports(conn, symbol, day, include_pending=reserve_pending) + list(planned)
    for report in reports:
        for start, end in report.get("flow", []):
            if start.get("epoch", 0) != after.get("epoch", 0):
                continue
            updated = []
            for left, right in remaining:
                if end["captured_at"] <= left["captured_at"] or start["captured_at"] >= right["captured_at"]:
                    updated.append((left, right))
                    continue
                if left["captured_at"] < start["captured_at"] and client_interval(start, left) is not None:
                    updated.append((left, start))
                if end["captured_at"] < right["captured_at"] and client_interval(right, end) is not None:
                    updated.append((end, right))
            remaining = updated
    return [(a, b) for a, b in remaining if (client_interval(b, a) or {}).get("classified_volume", 0) > 0]


def fresh_price_reference(conn, symbol, day, reference, current):
    anchors = [reference]
    floor = meta_get(conn, f"coverage_price_floor:{day}:{symbol}")
    if floor:
        anchors.append(json.loads(floor))
    for report in coverage_reports(conn, symbol, day, include_pending=True):
        if report.get("price"):
            anchors.append(report["price"][1])
    return max((r for r in anchors if r and r["captured_at"] <= current["captured_at"]),
               key=lambda r: r["captured_at"])


def client_reference_for_price(conn, symbol, day, reference, sample):
    if not sample or not reference:
        return None
    row = alert_sample(conn, symbol, day, "client", lower=reference["captured_at"],
                       upper=sample["captured_at"], oldest=True)
    return row if client_interval(sample, row) is not None else None


def validated_bearish_price_move(conn, symbol, day, reference, observation,
                                 sample, current_price):
    """Validate that a falling trade price coincides with material sell flow.

    Receipt times are NOT transaction timestamps. We need two independently
    increasing sources: official volume / trade time and ClientType counters.
    Neither a price update by itself nor today's cumulative BP proves a sale.
    A missing or stale source is a reason not to send a bearish PRICE headline.
    """
    if not reference or not sample or not current_price or current_price <= 0:
        return None
    before_at = _hms_to_seconds(reference.get("captured_at"))
    after_at = _hms_to_seconds(observation.get("captured_at"))
    sample_at = _hms_to_seconds(sample.get("captured_at"))
    if any(t is None for t in (before_at, after_at, sample_at)) or after_at <= before_at:
        return None
    # ClientType was fetched immediately after the current price; missing or
    # substantially delayed receipts cannot corroborate the same price move.
    if not 0 <= sample_at - after_at <= BEARISH_CLIENT_MAX_LAG_SECONDS:
        return None
    old_market_time = to_int(reference.get("market_time"), 0)
    new_market_time = to_int(observation.get("market_time"), 0)
    old_official = to_float(reference.get("volume"), float("nan"))
    new_official = to_float(observation.get("volume"), float("nan"))
    if not (old_market_time > 0 and new_market_time > old_market_time
            and math.isfinite(old_official) and math.isfinite(new_official)
            and new_official > old_official >= 0):
        return None
    official_traded = new_official - old_official

    # ClientType is cumulative; compare snapshots from the SAME interval, not
    # a daily count to a 30-second price move.  Do not substitute zeros.
    client_ref = client_reference_for_price(conn, symbol, day, reference, sample)
    if not client_ref:
        return None
    client_ref_at = _hms_to_seconds(client_ref.get("captured_at"))
    if (client_ref_at is None or client_ref_at < before_at
            or client_ref_at - before_at > BEARISH_CLIENT_MAX_LAG_SECONDS):
        return None
    delta = client_interval(sample, client_ref)
    if not delta or delta["classified_volume"] <= 0:
        return None

    # A complete previous-20-session volume history prevents missing-data
    # baselines from classifying tiny transactions as exceptional.
    avg20, sessions = previous_volume_average(conn, symbol, day, sessions=20)
    if not alert_history_sufficient(symbol, sessions) or not avg20 or avg20 <= 0:
        return None
    min_shares = max(BEARISH_MIN_INTERVAL_SHARES,
                     avg20 * BEARISH_MIN_VOLUME_AVG20_FRACTION,
                     new_official * BEARISH_MIN_VOLUME_DAY_FRACTION)
    classified = delta["classified_volume"]
    if (classified < min_shares or official_traded < min_shares
            or estimate_trade_value_toman(classified, current_price) < BEARISH_MIN_INTERVAL_TOMAN):
        return None
    # A ClientType update arriving after the official price read must not
    # describe a much larger, later window than the price comparison.
    if classified > max(official_traded * 1.5, official_traded + 50_000):
        return None

    interval_bp = real_buyer_power(delta["real_buy_volume"], delta["real_sell_volume"],
                                   delta["real_buy_count"], delta["real_sell_count"])
    if interval_bp is None or interval_bp >= BEARISH_MAX_INTERVAL_BP:
        return None
    net_real = delta["real_buy_volume"] - delta["real_sell_volume"]
    if net_real >= -classified * BEARISH_MIN_REAL_OUTFLOW_FRACTION:
        return None
    return dict(official_traded=official_traded, classified_traded=classified,
                interval_bp=interval_bp, real_net_volume=net_real,
                reference_at=reference["captured_at"], last_at=observation["captured_at"])


def format_verified_bearish_evidence(evidence):
    """Compact proof of trading/interval sell pressure for a price alert."""
    if not evidence:
        return ""
    return ("معامله جدید تأییدشده: " + alert_shares(evidence["official_traded"])
            + "\nحجم حقیقی/حقوقی بازه: " + alert_shares(evidence["classified_traded"])
            + "\nقدرت خریدار بازه (تخمینی): " + alert_ltr(f'{evidence["interval_bp"]:.2f}')
            + "\nخالص فروش حقیقی بازه: " + alert_shares(abs(evidence["real_net_volume"])))


def phase_volume_allowed(conn, symbol, day, reference, sample, price):
    client_ref = client_reference_for_price(conn, symbol, day, reference, sample)
    change = client_interval(sample, client_ref)
    average, _ = previous_volume_average(conn, symbol, day)
    return bool(change and average and change["classified_volume"] >= average * PHASE_MIN_VOLUME_FRACTION
                and estimate_trade_value_toman(change["classified_volume"], price) >= PHASE_MIN_VALUE_TOMAN)


def compose_market_reports(conn, live, flow_candidates, price_candidates, observation, sample):
    """One body per reported interval, with all coincident reasons in that body."""
    symbol = live["symbol"]
    day = to_int(live["current"].get("dEven"), 0)
    price = observation["last_price"]
    prepared = []
    # The short interval is handled first. Longer windows then see only the remainder.
    for candidate in sorted(flow_candidates, key=lambda r: r["reference"]["captured_at"], reverse=True):
        ref = candidate["reference"]
        segments = unreported_flow(conn, symbol, day, ref, sample, [p["report"] for p in prepared], reserve_pending=True)
        delta = sum_flow_segments(segments)
        kind, title = candidate["kind"], candidate["title"]
        if delta is None:
            # Only the exact same interval can contribute another reason to its message.
            for old in prepared:
                if old["reference"]["captured_at"] == ref["captured_at"] and kind != "volume":
                    old_delta = sum_flow_segments(old["segments"])
                    if kind == "real":
                        title = real_flow_signal(old_delta, price, candidate["threshold"])
                    elif kind == "legal":
                        net = old_delta["legal_buy_volume"] - old_delta["legal_sell_volume"]
                        title = (("🏢 خرید خالص سنگین حقوقی" if net > 0 else "🏢 فروش خالص سنگین حقوقی")
                                 if abs(net) >= candidate["threshold"] else None)
                    if title and title not in old["extras"] and title != old["title"]:
                        old["extras"].append(title)
            continue
        if kind == "real":
            title = real_flow_signal(delta, price, candidate["threshold"])
            valid = title is not None
        elif kind == "legal":
            net = delta["legal_buy_volume"] - delta["legal_sell_volume"]
            valid = abs(net) >= candidate["threshold"]
            title = "🏢 خرید خالص سنگین حقوقی" if net > 0 else "🏢 فروش خالص سنگین حقوقی"
        else:
            valid = delta["classified_volume"] >= candidate["threshold"]
            if kind == "volume":
                valid = valid and material_volume_burst(conn, symbol, day,
                               delta["classified_volume"], observation["volume"])
        if not valid:
            continue
        residual = delta["classified_volume"] != client_interval(sample, ref)["classified_volume"]
        reference = dict(ref)
        reference["captured_at"] = segments[0][0]["captured_at"]
        reference["last_price"] = segments[0][0].get("last_price", price)
        report = dict(symbol=symbol, date=day, flow=segments)
        if reference.get("last_price", price) != price and segments[-1][1]["captured_at"] == sample["captured_at"]:
            report["price"] = [reference, observation]
        prior_volume = next((r for r in prepared if r.get("kind") == "volume"), None) if kind == "volume" else None
        if prior_volume:
            pieces = sorted(prior_volume["segments"] + segments, key=lambda r:r[0]["captured_at"])
            merged = []
            for a, b in pieces:
                if merged and merged[-1][1]["captured_at"] == a["captured_at"]:
                    merged[-1] = (merged[-1][0], b)
                else:
                    merged.append((a,b))
            prior_volume["segments"] = merged
            prior_volume["report"]["flow"] = merged
            prior_volume["reference"] = merged[0][0]
            prior_volume["residual"] = True
            if merged[0][0].get("last_price", price) != price:
                prior_volume["report"]["price"] = [merged[0][0], observation]
        else:
            prepared.append(dict(title=title, reference=reference, segments=segments, residual=residual,
                                 report=report, extras=[], kind=kind))

    groups = defaultdict(list)
    for candidate in price_candidates:
        groups[candidate["direction"]].append(candidate)
    for choices in groups.values():
        selected = max(choices, key=lambda r: r["priority"])
        ref = selected["reference"]
        # Reuse a simultaneous flow message rather than reproducing its numbers.
        combined = next((r for r in prepared if r["segments"] and not r.get("price_signal")
                         and r["segments"][-1][1]["captured_at"] == sample["captured_at"]), None) if sample else None
        if combined is None:
            client_ref = client_reference_for_price(conn, symbol, day, ref, sample)
            segments = unreported_flow(conn, symbol, day, client_ref, sample,
                                       [p["report"] for p in prepared], reserve_pending=True) if client_ref else []
            combined = dict(title=selected["title"], reference=ref, segments=segments,
                            residual=False, report=dict(symbol=symbol, date=day, flow=segments), extras=[])
            prepared.append(combined)
        else:
            combined["extras"].append(combined["title"])
            combined["title"] = selected["title"]
            combined["reference"] = ref
        combined["report"]["price"] = [ref, observation]
        combined["price_signal"] = True
        combined["bearish_evidence"] = selected.get("bearish_evidence")
        for item in choices:
            if item is not selected:
                combined["extras"].append(item["title"])

    messages = []
    for item in prepared:
        extras = list(dict.fromkeys(s.split(" ", 1)[-1] for s in item["extras"]))
        verified = item.get("bearish_evidence")
        flow_shown = sum_flow_segments(item["segments"]) if item["segments"] else None
        if verified and flow_shown and flow_shown["classified_volume"] == verified["classified_traded"]:
            # The standard flow section already prints interval volume/BP/net:
            # show only the independent official trade-volume confirmation.
            evidence = "حجم معامله جدید در آمار رسمی: " + alert_shares(verified["official_traded"])
        else:
            # ClientType may have been reported earlier; keep the price alert
            # self-explanatory even with no unreported flow segments remaining.
            evidence = format_verified_bearish_evidence(verified)
        extra = "\n".join(x for x in (evidence, " · ".join(extras)) if x)
        text = format_trade_window_alert(conn, live, item["reference"], observation["captured_at"],
                    item["title"], extra=extra, flow_segments=item["segments"], residual=item["residual"],
                    duration_override=(sum(_hms_to_seconds(b["captured_at"])-_hms_to_seconds(a["captured_at"])
                                           for a,b in item["segments"])/60
                                       if item["segments"] and not item.get("price_signal") else None))
        item["report"]["categories"] = sorted(set(bot_receipt_categories(text, {}) +
            [c for title in item["extras"] for c in bot_receipt_categories(title, {})]))
        messages.append(MarketAlert(text, item["report"]))
    return messages


def acknowledge_market_alert(conn, message, target):
    r = message.report
    conn.execute("INSERT OR IGNORE INTO market_alert_receipts VALUES(?,?,?,?,?,?,?)",
                 (target, message.report_id, r["symbol"], r["date"], str(message),
                  json.dumps(r, ensure_ascii=False), time.time()))
    conn.execute("DELETE FROM market_alert_outbox WHERE target=? AND report_id=?", (target, message.report_id))
    conn.commit()


def deliver_market_alert(conn, message):
    if not isinstance(message, MarketAlert):
        raise TypeError("Market alerts require symbol/date metadata; wrap in MarketAlert")
    sent = False
    r = message.report
    for target in market_targets():
        if conn.execute("SELECT 1 FROM market_alert_receipts WHERE target=? AND report_id=?",
                        (target, message.report_id)).fetchone():
            sent = True
            continue
        conn.execute("INSERT OR IGNORE INTO market_alert_outbox VALUES(?,?,?,?,?,?,?)",
                     (target, message.report_id, r["symbol"], r["date"], str(message),
                      json.dumps(r, ensure_ascii=False), time.time()))
        conn.commit()
        if telegram_send_message(str(message), chat_id=target, parse_mode="HTML"):
            acknowledge_market_alert(conn, message, target)
            sent = True
    return sent


def retry_market_outbox(conn):
    day = int(tehran_now().strftime("%Y%m%d"))
    targets = market_targets()
    if not targets:
        return
    cutoff = int((tehran_now() - timedelta(days=7)).strftime("%Y%m%d"))
    rows = conn.execute("""SELECT * FROM market_alert_outbox WHERE date>=?
        ORDER BY (date=?) DESC,(target=?) DESC,created,rowid LIMIT 100""",
        (cutoff, day, targets[0])).fetchall()
    for row in rows:
        if row["target"] not in targets:
            continue
        report = json.loads(row["payload"])
        if row["date"] != day and report.get("kind") != "eod":
            continue  # Never send stale intraday book/flow signals tomorrow.
        if not telegram_send_message(row["text"], chat_id=row["target"], parse_mode="HTML"):
            break
        acknowledge_market_alert(conn, MarketAlert(row["text"], report), row["target"])


def _visible_order_volume(book, side, price):
    """Return volume or None if the old price is outside visible book depth.

    Absence is only consistent with zero *within* the currently displayed price
    range; a level falling out of TSETMC's limited depth is never a deletion.
    """
    price_key, volume_key = (("pMeDem", "qTitMeDem") if side == "buy"
                             else ("pMeOf", "qTitMeOf"))
    fallback_price, fallback_volume = (("buy_price", "buy_volume") if side == "buy"
                                       else ("sell_price", "sell_volume"))
    levels = {}
    for row in book or []:
        if not isinstance(row, dict):
            continue
        p = to_float(row.get(price_key, row.get(fallback_price)), 0)
        v = to_float(row.get(volume_key, row.get(fallback_volume)), float("nan"))
        if p > 0 and math.isfinite(v) and v >= 0:
            levels[p] = levels.get(p, 0) + v
    if price in levels:
        return levels[price], True
    if len(levels) < 2:
        return None, False
    displayed_prices = list(levels)
    # At an old bid price higher than the lowest current visible bid, a live
    # order would have to appear in depth. The sell side is symmetric.
    inside = ((price > min(displayed_prices)) if side == "buy"
              else (price < max(displayed_prices)))
    return (0.0, False) if inside else (None, False)


def inspect_order_reductions(conn, symbol, day, book_at, prior_book, current_book,
                             last_book_at, queue_shrink_reported=(), min_shares=0):
    """Only confirmed, sizable *visible* depth decreases; never assert cancellation.

    A visible same-price reduction is compared immediately. An absent level
    must remain absent in two consecutive *valid* snapshots. Any stale/unknown
    snapshot is ignored. Pending confirmation is persisted in collector metadata
    so the next Fast iteration can complete the check.
    """
    t_now, t_prev = _hms_to_seconds(book_at), _hms_to_seconds(last_book_at)
    if (t_now is None or t_prev is None or t_now <= t_prev
            or t_now-t_prev > ORDER_REDUCTION_MAX_BOOK_GAP_SEC
            or not prior_book or not current_book):
        return []
    minimum = max(ORDER_REDUCTION_MIN_SHARES, min_shares)
    results = []
    for side, persian in (("buy", "خرید"), ("sell", "فروش")):
        store_key = f"order_reduction_pending:{day}:{symbol}:{side}"
        try:
            pending = json.loads(meta_get(conn, store_key, "{}") or "{}")
            if not isinstance(pending, dict):
                pending = {}
        except (TypeError, ValueError):
            pending = {}
        new_pending = {}
        old_levels = {}
        for row in prior_book:
            p = to_float(row.get("buy_price" if side == "buy" else "sell_price"), 0)
            v = to_float(row.get("buy_volume" if side == "buy" else "sell_volume"), 0)
            if p > 0 and v > 0:
                old_levels[p] = old_levels.get(p, 0) + v

        # Confirm an already noted disappearance without needing its price in
        # the immediately previous (already-missing) book.
        candidates = {str(int(p)): dict(price=p, volume=v, time=last_book_at)
                      for p,v in old_levels.items()}
        for k, saved in pending.items():
            if not isinstance(saved, dict):
                continue
            if (t_now - (_hms_to_seconds(saved.get("first_missing_at")) or -1)
                    > ORDER_REDUCTION_CONFIRM_MAX_SEC):
                continue
            if k not in candidates or saved.get("first_missing_at"):
                candidates[k] = saved
        for k, item in candidates.items():
            original = to_float(item.get("volume"), 0)
            old_time = item.get("time", last_book_at)
            start_sec = _hms_to_seconds(old_time)
            if (original < minimum or start_sec is None or t_now-start_sec <= 0
                    or t_now-start_sec > ORDER_REDUCTION_CONFIRM_MAX_SEC):
                continue
            p = to_float(item.get("price"), 0)
            current, exact = _visible_order_volume(current_book, side, p)
            if current is None:  # outside visible depth, never a fake zero
                continue
            drop = original-current
            if drop < minimum or drop < ORDER_REDUCTION_MIN_PCT*original/100:
                continue
            if side in queue_shrink_reported:
                continue
            traded = official_volume_between_books(conn, symbol, day, old_time, book_at)
            if traded is None or traded < 0 or traded >= drop * 0.5:
                # We cannot distinguish trades from orders without aligned data.
                continue
            if exact:
                results.append(dict(side=side, label=persian, price=p,
                                    before=original, now=current, traded=traded,
                                    disappeared=False))
            else:
                first_missing = item.get("first_missing_at")
                if first_missing and first_missing != book_at:
                    results.append(dict(side=side, label=persian, price=p,
                                        before=original, now=None, traded=traded,
                                        disappeared=True))
                else:
                    new_pending[k] = dict(price=p, volume=original,
                                          time=old_time, first_missing_at=book_at)
        meta_set(conn, store_key, json.dumps(new_pending, ensure_ascii=False))
    return results


def _preopen_order_stats(book, side):
    """Visible orders, not completed trades or buyer/seller identities."""
    price_key, volume_key = (("pMeDem", "qTitMeDem") if side == "buy"
                             else ("pMeOf", "qTitMeOf"))
    rows = [(to_float(row.get(price_key), 0), to_float(row.get(volume_key), 0))
            for row in (book or []) if isinstance(row, dict)]
    rows = [(price, volume) for price, volume in rows if price > 0 and volume > 0]
    shares = sum(volume for _, volume in rows)
    value_toman = sum(price * volume / 10.0 for price, volume in rows)
    price = (max((p for p, _ in rows), default=0) if side == "buy"
             else min((p for p, _ in rows), default=0))
    return dict(shares=shares, value_toman=value_toman, price=price)


def exceptional_preopen_alert(conn, symbol, day, clock, book, previous_book):
    """One selective preopen signal; never label orders as actual buyer power.

    A signal needs 20 prior trading sessions (10 for a verified recent listing), a large visible order value,
    and either newly dominant demand/supply or a material 40% book-side change.
    No alert is generated for an unchanged ordinary preopen book.
    """
    if not is_preopen(clock) or not book:
        return None
    average, sessions = previous_volume_average(conn, symbol, day, sessions=20)
    if not alert_history_sufficient(symbol, sessions) or not average or average <= 0:
        return None
    minimum_total = max(PREOPEN_MIN_SHARES, average * PREOPEN_MIN_AVG20_FRACTION)
    minimum_delta = max(PREOPEN_MIN_SHARES, average * PREOPEN_CHANGE_AVG20_FRACTION)
    now = {side: _preopen_order_stats(book, side) for side in ("buy", "sell")}
    before = {side: _preopen_order_stats(previous_book, side) for side in ("buy", "sell")}
    candidates = []
    for side in ("buy", "sell"):
        other = "sell" if side == "buy" else "buy"
        current = now[side]
        prior = before[side]
        # Scale only the absolute share floor by price, not the relative-volume test.
        if current["price"] <= 0:
            continue
        side_floor = min(PREOPEN_MIN_SHARES, PREOPEN_MIN_VALUE_TOMAN * 10 / current["price"])
        side_min_total = max(side_floor, average * PREOPEN_MIN_AVG20_FRACTION)
        side_min_delta = max(side_floor, average * PREOPEN_CHANGE_AVG20_FRACTION)
        if current["shares"] < side_min_total or current["value_toman"] < PREOPEN_MIN_VALUE_TOMAN:
            continue
        dominance = current["shares"] >= PREOPEN_IMBALANCE_RATIO * max(1.0, now[other]["shares"])
        prev_dominance = prior["shares"] >= PREOPEN_IMBALANCE_RATIO * max(1.0, before[other]["shares"])
        newly_dominant = dominance and (not previous_book or not prev_dominance)
        delta = current["shares"] - prior["shares"]
        delta_significant = (bool(previous_book) and abs(delta) >= side_min_delta
                             and abs(delta) >= (PREOPEN_CHANGE_PCT/100.0) * max(1.0, prior["shares"])
                             and abs(delta) * (current["value_toman"] / current["shares"])
                             >= PREOPEN_MIN_VALUE_TOMAN)
        if newly_dominant or delta_significant:
            candidates.append((current["value_toman"], side, newly_dominant, delta))
    if not candidates:
        return None
    _, side, dominance, delta = max(candidates)
    if not alert_allowed(conn, f"{symbol}:preopen:{side}", PREOPEN_ALERT_COOLDOWN_SECONDS):
        return None
    current, other = now[side], now["sell" if side == "buy" else "buy"]
    direction = "خرید" if side == "buy" else "فروش"
    title = (("🟢 برتری غیرعادی سفارش‌های خرید" if side == "buy"
              else "🔴 فشار غیرعادی سفارش‌های فروش") if dominance
             else f"⚠️ تغییر سنگین حجم سفارش‌های {direction}")
    ratio_text = (alert_ltr(f"{current['shares']/other['shares']:.1f}") + " برابر"
                  if other["shares"] > 0 else "بدون سفارش سمت مقابل در عمق نمایشی")
    lines = [
        "📌 فقط سفارش‌های پیش‌گشایش؛ هنوز معامله‌ای انجام نشده است.",
        "قیمت برتر سفارش: " + alert_ltr(f"{current['price']:,.0f}") + " ریال",
        f"حجم سفارش‌های {direction}: " + book_shares(current["shares"]),
        "ارزش سفارش‌های قابل‌مشاهده: " + alert_money(current["value_toman"]),
        f"نسبت حجم سفارش‌های {direction} به سمت مقابل: " + ratio_text,
    ]
    if previous_book and abs(delta) >= max(min(PREOPEN_MIN_SHARES, PREOPEN_MIN_VALUE_TOMAN * 10 / current["price"]), average * PREOPEN_CHANGE_AVG20_FRACTION):
        lines.append("تغییر حجم سفارش‌ها نسبت به نمونه قبل: " +
                     alert_rtl_change(book_shares(before[side]["shares"]),
                                      book_shares(current["shares"])))
    if sessions < 20:
        lines.append(f"مبنای مقایسه: {sessions} جلسه معاملاتی؛ سابقه محدود")
    lines.append("قدرت خریدار حقیقی پیش از معامله قابل محاسبه نیست.")
    return format_market_alert(title + " — پیش‌گشایش", symbol, clock, ["\n".join(lines)])


def detect_fast_alerts(conn, live, captured_at):
    """Independent price, classified-flow and book signals with separate Fast baselines."""
    alerts = []
    current = live.get("current") or {}
    symbol = live.get("symbol") or "?"
    date_value = to_int(current.get("dEven"), 0)
    if date_value != int(tehran_now().strftime("%Y%m%d")):
        return alerts
    price_at = live.get("price_received_at") or captured_at
    client_at = live.get("client_received_at") or captured_at
    book_at = live.get("book_received_at") or captured_at
    price_yesterday = to_float(current.get("priceYesterday"), 0)
    last_price = to_float(current.get("pDrCotVal"), 0)
    official_volume = to_float(current.get("qTotTran5J"), 0)
    previous_price = alert_sample(conn, symbol, date_value, "price")
    prev = alert_sample(conn, symbol, date_value, "observation")
    official_delta = official_volume-prev["volume"] if prev else None
    market_time = to_int(current.get("hEven") or current.get("lastHEven"), 0)
    if prev and (official_delta < 0 or market_time < prev.get("market_time", 0)):
        official_delta = None

    # The received clock also gates trading signals, even if the API carries old counters.
    trading_active = current_has_trades(current) and not is_preopen(price_at) and not is_preopen(client_at)
    sample = accept_client_snapshot(conn, live, client_at) if trading_active else None
    if not trading_active:
        live["_client_sample"] = None
        live["_client_status"] = "BEFORE_TRADE"
        live["_flow_reference"] = None
    flow_ref = live.get("_flow_reference")
    change = client_interval(sample, flow_ref)
    threshold = alert_threshold_shares(conn, symbol, date_value=date_value)
    flow_candidates = []
    price_candidates = []
    observation = dict(captured_at=price_at, volume=official_volume,
                       last_price=last_price, market_time=market_time)
    # A first activation starts here, even when an old collector populated this DB.
    floor_key = f"coverage_price_floor:{date_value}:{symbol}"
    if trading_active and not meta_get(conn, floor_key):
        meta_set(conn, floor_key, json.dumps(observation, ensure_ascii=False))
        previous_price = None
    client_floor_key = f"coverage_client_floor:{date_value}:{symbol}"
    floor = json.loads(meta_get(conn, client_floor_key, "null"))
    if sample and (not floor or floor.get("epoch", 0) != sample.get("epoch", 0)):
        meta_set(conn, client_floor_key, json.dumps(sample, ensure_ascii=False))
        change = None
        flow_ref = None
    if change:
        flow_title = real_flow_signal(change, last_price, threshold)
        if flow_title and alert_allowed(conn, f"{symbol}:realflow"):
            flow_candidates.append(dict(reference=flow_ref, title=flow_title, kind="real", threshold=threshold))
        legal_net = change["legal_buy_volume"] - change["legal_sell_volume"]
        legal_threshold = alert_threshold_shares(conn, symbol, LEGAL_FLOW_DAILY_VOLUME_FRACTION, date_value)
        if last_price > 0:
            legal_threshold = min(legal_threshold, REAL_FLOW_HEAVY_TOMAN * 10 / last_price)
        if abs(legal_net) >= legal_threshold:
            side = "buy" if legal_net > 0 else "sell"
            if alert_allowed(conn, f"{symbol}:legalflow:{side}", LEGAL_FLOW_COOLDOWN_SECONDS):
                title = "🏢 خرید خالص سنگین حقوقی" if legal_net > 0 else "🏢 فروش خالص سنگین حقوقی"
                flow_candidates.append(dict(reference=flow_ref, title=title, kind="legal", threshold=legal_threshold))

        sample_threshold = alert_threshold_shares(conn, symbol, VOLUME_BURST_SAMPLE_FRACTION, date_value)
        window_threshold = alert_threshold_shares(conn, symbol, VOLUME_BURST_WINDOW_FRACTION, date_value)
        seconds = _hms_to_seconds(client_at)
        window_ref = alert_sample(conn, symbol, date_value, "client",
                                  lower=_seconds_to_hms(seconds-VOLUME_BURST_WINDOW_SECONDS),
                                  before=client_at, oldest=True)
        window_change = client_interval(sample, window_ref)
        bursts = []
        if change["classified_volume"] >= sample_threshold:
            bursts.append((flow_ref, sample_threshold))
        if window_change and window_change["classified_volume"] >= window_threshold:
            bursts.append((window_ref, window_threshold))
        pending_key = f"coverage_volume_pending:{date_value}:{symbol}"
        pending = json.loads(meta_get(conn, pending_key, "null"))
        if pending:
            pending_ref = pending["reference"]
            if window_ref and pending_ref["captured_at"] < window_ref["captured_at"]:
                pending_ref = window_ref
            if client_interval(sample, pending_ref) is not None:
                bursts.append((pending_ref, pending["threshold"]))
        # Suppress a tiny 3-5 minute interval even when an inherited low
        # absolute threshold or a pending aggregation would otherwise trigger.
        bursts = [(ref, minimum) for ref, minimum in bursts
                  if (client_interval(sample, ref) is not None
                      and client_interval(sample, ref)["classified_volume"] >= minimum
                      and material_volume_burst(conn, symbol, date_value,
                                                client_interval(sample, ref)["classified_volume"],
                                                official_volume))]
        if bursts and alert_allowed(conn, f"{symbol}:volume_burst", VOLUME_BURST_COOLDOWN_SECONDS):
            for ref, minimum in bursts:
                flow_candidates.append(dict(reference=ref, title="📊 حجم قابل‌توجه در بازهٔ کوتاه",
                                            kind="volume", threshold=minimum))
            meta_set(conn, pending_key, "null")
        elif bursts:
            ref, minimum = min(bursts, key=lambda r:r[0]["captured_at"])
            meta_set(conn, pending_key, json.dumps(dict(reference=ref, threshold=minimum), ensure_ascii=False))
        elif pending:
            # Keep a valid pending anchor only while the data is fresh; an
            # incomplete history must not emit low-volume backlog later.
            if not material_volume_burst(conn, symbol, date_value,
                                         (client_interval(sample, pending["reference"]) or {}).get("classified_volume", 0),
                                         official_volume):
                meta_set(conn, pending_key, "null")
        average, _ = previous_volume_average(conn, symbol, date_value)
        if average and flow_ref["classified_volume"]/average < VOLUME_RATIO_ALERT <= sample["classified_volume"]/average:
            if alert_allowed(conn, f"{symbol}:volumeratio"):
                flow_candidates.append(dict(reference=flow_ref, title="🔥 حجم غیرعادی", kind="ratio", threshold=1))

    price_valid = trading_active and price_yesterday > 0
    if previous_price and (price_at <= previous_price["captured_at"]
                           or official_volume < previous_price["volume"]
                           or market_time < previous_price["market_time"]):
        price_valid = False
    if price_valid and previous_price:
        fresh_ref = fresh_price_reference(conn, symbol, date_value, previous_price, observation)
        previous_last = fresh_ref["last_price"]
        last_pct = pct_change(last_price, price_yesterday)
        previous_pct = pct_change(previous_last, price_yesterday)
        move = pct_change(last_price, previous_last)
        sudden_evidence = (validated_bearish_price_move(conn, symbol, date_value,
                           fresh_ref, observation, sample, last_price)
                           if move is not None and move <= -SUDDEN_PRICE_PCT_30S else None)
        if sudden_evidence and alert_allowed(conn, f"{symbol}:pricedown"):
            price_candidates.append(dict(title="🔻 ریزش ناگهانی",
                                         reference=fresh_ref, direction=False, priority=2,
                                         bearish_evidence=sudden_evidence))
        price_ref = momentum_reference_snapshot(conn, symbol, date_value, price_at, kind="price")
        if price_ref:
            price_ref = fresh_price_reference(conn, symbol, date_value, price_ref, observation)
            movement = pct_change(last_price, price_ref["last_price"])
            momentum_evidence = (validated_bearish_price_move(conn, symbol, date_value,
                                 price_ref, observation, sample, last_price)
                                 if movement is not None and movement <= -MOMENTUM_PRICE_PCT else None)
            if momentum_evidence and alert_allowed(conn, f"{symbol}:momentumdown", MOMENTUM_ALERT_COOLDOWN_SECONDS):
                price_candidates.append(dict(title="📉 فروش رو به پایین / مومنتوم منفی",
                                             reference=price_ref, direction=False, priority=1,
                                             bearish_evidence=momentum_evidence))
        if (previous_pct is not None and last_pct is not None
                and previous_pct >= 0 > last_pct and previous_pct-last_pct >= .40):
            phase_evidence = validated_bearish_price_move(
                conn, symbol, date_value, fresh_ref, observation, sample, last_price)
            if (phase_evidence and phase_volume_allowed(conn, symbol, date_value, fresh_ref, sample, last_price)
                    and alert_allowed(conn, f"{symbol}:turnedred")):
                price_candidates.append(dict(title="🔴 تغییر فاز به منفی",
                                             reference=fresh_ref, direction=False, priority=3,
                                             bearish_evidence=phase_evidence))

    alerts.extend(compose_market_reports(conn, live, flow_candidates, price_candidates, observation, sample))
    observation = dict(captured_at=price_at, volume=official_volume,
                       last_price=last_price, market_time=market_time)
    if price_valid:
        save_alert_sample(conn, symbol, date_value, "price", observation)
    # Store raw official observations separately, solely for order-execution estimates.
    if not prev or price_at > prev["captured_at"]:
        save_alert_sample(conn, symbol, date_value, "observation", observation)

    queue_shrink_reported = set()
    prev_book_for_state = previous_book_snapshot(conn, symbol, date_value, book_at)
    cur_book_for_state = live.get("best") or []
    if is_preopen(book_at):
        # Quiet before 09:00 unless independently verified, exceptional order-book activity.
        preopen_message = exceptional_preopen_alert(
            conn, symbol, date_value, book_at, cur_book_for_state, prev_book_for_state)
        if preopen_message:
            alerts.append(preopen_message)
        return alerts
    if prev_book_for_state and cur_book_for_state:
        bounds = allowed_price_bounds(conn, live.get("inscode"), date_value)
        prev_state, prev_depth, prev_q_price = book_state(prev_book_for_state, bounds)
        cur_state, cur_depth, cur_q_price = book_state(cur_book_for_state, bounds)
        queue_threshold = alert_threshold_shares(conn, symbol, QUEUE_MIN_DAILY_VOLUME_FRACTION)

        if cur_state != prev_state:
            if cur_state == "buy_queue" and cur_depth >= queue_threshold:
                if alert_allowed(conn, f"{symbol}:buyqueue"):
                    alerts.append(format_book_alert(
                        "🟢 صف خرید تشکیل شد", symbol, book_at, price_yesterday,
                        now=cur_depth, now_price=cur_q_price
                    ))
            elif cur_state == "sell_queue" and cur_depth >= queue_threshold:
                if alert_allowed(conn, f"{symbol}:sellqueue"):
                    alerts.append(format_book_alert(
                        "🔴 صف فروش تشکیل شد", symbol, book_at, price_yesterday,
                        now=cur_depth, now_price=cur_q_price
                    ))
            elif prev_state == "buy_queue" and cur_state == "normal":
                if alert_allowed(conn, f"{symbol}:buyqueuebreak"):
                    alerts.append(format_book_alert(
                        "⚠️ صف خرید باز شد", symbol, book_at, price_yesterday,
                        before=prev_depth, before_price=prev_q_price
                    ))
            elif prev_state == "sell_queue" and cur_state == "normal":
                if alert_allowed(conn, f"{symbol}:sellqueuebreak"):
                    alerts.append(format_book_alert(
                        "⚠️ صف فروش جمع شد/باز شد", symbol, book_at, price_yesterday,
                        before=prev_depth, before_price=prev_q_price
                    ))

        # Queue size can change gradually without changing state. Compare with a
        # 3-5 minute reference so both heavier and lighter queues are reported.
        q_ref_book = queue_reference_snapshot(conn, symbol, date_value, book_at)
        if q_ref_book:
            ref_state, ref_depth, ref_q_price = book_state(q_ref_book, bounds)
            if cur_state == ref_state and cur_state in ("buy_queue", "sell_queue") and ref_depth > 0:
                q_delta = cur_depth - ref_depth
                q_change_pct = (q_delta / ref_depth) * 100.0
                q_abs_threshold = max(50_000.0, alert_threshold_shares(conn, symbol, QUEUE_CHANGE_MIN_DAILY_VOLUME_FRACTION))
                # Do not re-announce a 3-5 minute change on a later *unchanged*
                # 30-second book; the event may already have happened earlier.
                latest_depth_changed = abs(cur_depth-prev_depth) >= 1.0
                if latest_depth_changed and abs(q_change_pct) >= QUEUE_CHANGE_PCT and abs(q_delta) >= q_abs_threshold:
                    if cur_state == "sell_queue":
                        if q_delta > 0:
                            q_title = "🔴 صف فروش سنگین‌تر شد"
                            q_key = "sellqueuegrow"
                        else:
                            q_title = "🟡 صف فروش سبک‌تر شد"
                            q_key = "sellqueueshrink"
                    else:
                        if q_delta > 0:
                            q_title = "🟢 صف خرید سنگین‌تر شد"
                            q_key = "buyqueuegrow"
                        else:
                            q_title = "🟡 صف خرید سبک‌تر شد"
                            q_key = "buyqueueshrink"

                    if alert_allowed(conn, f"{symbol}:{q_key}", QUEUE_CHANGE_COOLDOWN_SECONDS):
                        traded_in_window = (official_volume_between_books(
                            conn, symbol, date_value, q_ref_book[0]["captured_at"], book_at)
                            if q_delta < 0 and not is_preopen(book_at) else None)
                        alerts.append(format_queue_change_alert(
                            q_title, symbol, book_at, price_yesterday,
                            ref_depth, cur_depth, ref_q_price, cur_q_price,
                            q_ref_book, cur_book_for_state, cur_state, traded=traded_in_window
                        ))
                        if q_delta < 0:
                            queue_shrink_reported.add("sell" if cur_state == "sell_queue" else "buy")

        # Significant SELL additions outside queue states. A newly visible deeper
        # price is not evidence of a new order; it may have been outside the old depth.
        if prev_state == cur_state == "normal":
            old_sells = {to_float(r.get("sell_price"), 0): to_float(r.get("sell_volume"), 0)
                         for r in prev_book_for_state if to_float(r.get("sell_price"), 0) > 0}
            worst_visible = max(old_sells, default=0)
            additions = []
            order_threshold = alert_threshold_shares(conn, symbol, ORDER_ALERT_DAILY_VOLUME_FRACTION, date_value)
            for row in cur_book_for_state:
                price = to_float(row.get("pMeOf"), 0)
                volume = to_float(row.get("qTitMeOf"), 0)
                if price <= 0 or price > worst_visible:
                    continue
                before = old_sells.get(price, 0)
                if volume - before >= order_threshold:
                    additions.append((price, before, volume))
            if additions and alert_allowed(conn, f"{symbol}:sellincrease"):
                if len(additions) == 1:
                    price, before, volume = additions[0]
                    alerts.append(format_book_alert(
                        "🔴 افزایش قابل‌توجه سفارش فروش", symbol, book_at, price_yesterday,
                        label="سفارش", before=before, now=volume, before_price=price, now_price=price))
                else:
                    preopen = is_preopen(book_at)
                    title = "🔴 افزایش قابل‌توجه سفارش فروش" + (" — پیش‌گشایش" if preopen else "")
                    sections = []
                    for price, before, volume in sorted(additions):
                        label = "قیمت سفارش" if preopen else "قیمت"
                        sections.append(label + ": " + alert_ltr(fmt_price_pct(price, price_yesterday))
                                        + "\nحجم سفارش: " + alert_rtl_change(book_shares(before), book_shares(volume))
                                        + "\nافزایش: " + alert_shares(volume-before) + " ≈ "
                                        + alert_money(estimate_trade_value_toman(volume-before, price)))
                    alerts.append(format_market_alert(title, symbol, book_at, sections))

    # Order reductions: never equate an absent price with a deleted order.
    # Use a fresh, aligned official volume comparison and two observations of
    # disappearing price levels. Significant exact-price reductions remain visible.
    prev_book = previous_book_snapshot(conn, symbol, date_value, book_at)
    cur_book = live.get("best") or []
    if prev_book and cur_book and trading_active:
        book_prev_at = prev_book[0]["captured_at"]
        min_order_volume = alert_threshold_shares(
            conn, symbol, ORDER_ALERT_DAILY_VOLUME_FRACTION, date_value)
        for change in inspect_order_reductions(
                conn, symbol, date_value, book_at, prev_book, cur_book,
                book_prev_at, queue_shrink_reported, min_order_volume):
            side, p = change["side"], change["price"]
            if not alert_allowed(conn, f"{symbol}:{side}cancel:{int(p)}"):
                continue
            if change["disappeared"]:
                lines = ["قیمت: " + alert_ltr(fmt_price_pct(p, price_yesterday)),
                         "حجم قبلی سفارش: " + book_shares(change["before"]),
                         "در دو نمونه متوالی در مظنه‌های قابل‌مشاهده نبود",
                         "معامله بازه: " + alert_shares(change["traded"])]
                alerts.append(format_market_alert(
                    f"⚠️ ناپدیدشدن سفارش بزرگ {change['label']} از مظنه‌ها",
                    symbol, book_at, ["\n".join(lines)]))
            else:
                alerts.append(format_book_alert(
                    f"⚠️ کاهش قابل‌توجه سفارش {change['label']}", symbol,
                    book_at, price_yesterday, label="سفارش",
                    before=change["before"], now=change["now"],
                    before_price=p, now_price=p, traded=change["traded"]))

    return alerts
# ============================================================
# ONE-TIME HISTORY BOOTSTRAP
# ============================================================

def locate_baseline_file():
    if BASELINE_XLSX:
        p = Path(BASELINE_XLSX)
        if p.exists():
            return p

    patterns = [
        "TSETMC_FINAL_V4_DATA_*.xlsx",
        "TSETMC_FINAL_DATA_*.xlsx",
        "TSETMC_FULL_DATA_*.xlsx",
    ]

    found = []
    for pat in patterns:
        found.extend(APP_DIR.glob(pat))

    found = [
        p for p in found
        if not p.name.startswith("~$")
        and not p.name.startswith("TSETMC_LIVE_")
    ]

    if not found:
        return None

    return max(found, key=lambda p: p.stat().st_mtime)


def import_v4_history(conn, baseline):
    print(f"One-time import from:\n{baseline}")

    wb = load_workbook(
        baseline,
        read_only=True,
        data_only=True,
    )

    if "ALL_DAILY" not in wb.sheetnames:
        wb.close()
        raise RuntimeError("ALL_DAILY sheet not found in baseline workbook.")

    ws = wb["ALL_DAILY"]
    it = ws.iter_rows(values_only=True)
    headers = list(next(it))
    idx = {str(h): i for i, h in enumerate(headers) if h is not None}

    required = [
        "Symbol", "dEven", "insCode",
        "priceMin", "priceMax", "priceYesterday", "priceFirst",
        "pClosing", "pDrCotVal",
        "zTotTran", "qTotTran5J", "qTotCap",
    ]

    missing = [x for x in required if x not in idx]
    if missing:
        wb.close()
        raise RuntimeError(f"Missing columns in ALL_DAILY: {missing}")

    sql = """
        INSERT INTO daily(
            symbol,date,inscode,heven,
            price_min,price_max,price_yesterday,price_first,
            pclosing,last_price,trades,volume,value_rial,finalized
        )
        VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,1)
        ON CONFLICT(symbol,date) DO UPDATE SET
            inscode=excluded.inscode,
            heven=excluded.heven,
            price_min=excluded.price_min,
            price_max=excluded.price_max,
            price_yesterday=excluded.price_yesterday,
            price_first=excluded.price_first,
            pclosing=excluded.pclosing,
            last_price=excluded.last_price,
            trades=excluded.trades,
            volume=excluded.volume,
            value_rial=excluded.value_rial,
            finalized=1
    """

    batch = []
    count = 0

    for values in it:
        symbol = values[idx["Symbol"]]
        if symbol not in SYMBOLS:
            continue

        date_value = to_int(values[idx["dEven"]], 0)
        volume = to_float(values[idx["qTotTran5J"]], 0)
        close = to_float(values[idx["pClosing"]], 0)

        if not date_value or close <= 0 or volume <= 0:
            continue

        inscode = str(values[idx["insCode"]] or "")

        batch.append((
            symbol,
            date_value,
            inscode,
            to_int(values[idx.get("hEven", -1)], 0) if "hEven" in idx else 0,
            to_float(values[idx["priceMin"]], 0),
            to_float(values[idx["priceMax"]], 0),
            to_float(values[idx["priceYesterday"]], 0),
            to_float(values[idx["priceFirst"]], 0),
            close,
            to_float(values[idx["pDrCotVal"]], 0),
            to_float(values[idx["zTotTran"]], 0),
            volume,
            to_float(values[idx["qTotCap"]], 0),
        ))

        if inscode:
            meta_set(conn, f"inscode:{symbol}", inscode)

        if len(batch) >= 1000:
            conn.executemany(sql, batch)
            conn.commit()
            count += len(batch)
            batch = []

    if batch:
        conn.executemany(sql, batch)
        conn.commit()
        count += len(batch)

    wb.close()

    meta_set(conn, "bootstrap_source", str(baseline))
    meta_set(conn, "bootstrap_time", datetime.now().isoformat(timespec="seconds"))

    print(f"Imported {count:,} historical daily rows into local DB.")


def find_symbol_online(symbol):
    if symbol in FIXED_INSCODES:
        return FIXED_INSCODES[symbol]
    encoded = requests.utils.quote(symbol, safe="")

    p = api_get(
        f"Instrument/GetInstrumentSearch/{encoded}",
        symbol,
        "InstrumentSearch",
        allow_fail=False,
    )

    rows = unwrap_list(p, ("instrumentSearch",))
    norm = fa_normalize(symbol)

    exact = [
        x for x in rows
        if fa_normalize(x.get("lVal18AFC")) == norm
        and str(x.get("insCode", "")).isdigit()
    ]

    if symbol in STRICT_INSTRUMENT_IDS:
        expected = STRICT_INSTRUMENT_IDS[symbol]
        verified = set()
        for candidate in exact:
            code = str(candidate["insCode"])
            payload = api_get(f"Instrument/GetInstrumentInfo/{code}", symbol,
                              "VerifyOrdinaryShare", allow_fail=False)
            info = unwrap_dict(payload, ("instrumentInfo",))
            if (str(info.get("insCode", "")) == code
                    and fa_normalize(info.get("lVal18AFC")) == norm
                    and str(info.get("instrumentID", "")).strip().upper() == expected):
                verified.add(code)
        if len(verified) != 1:
            raise RuntimeError(f"{symbol}: ordinary share {expected} not uniquely verified ({len(verified)} matches)")
        return verified.pop()

    choices = exact or [
        x for x in rows
        if str(x.get("insCode", "")).isdigit()
    ]

    if not choices:
        raise RuntimeError(f"No InsCode for {symbol}")

    choices.sort(
        key=lambda x: to_int(x.get("lastDate"), 0),
        reverse=True
    )

    return str(choices[0]["insCode"])


def resolve_inscode(conn, symbol):
    """Correct stale cached IDs as well as fresh lookups; never delete history."""
    cached = meta_get(conn, f"inscode:{symbol}")
    if symbol in FIXED_INSCODES:
        code = FIXED_INSCODES[symbol]
        if symbol in STRICT_INSTRUMENT_IDS and meta_get(conn, f"verified_ordinary:{symbol}") != f"{STRICT_INSTRUMENT_IDS[symbol]}:{code}":
            meta_set(conn, f"verified_ordinary:{symbol}", f"{STRICT_INSTRUMENT_IDS[symbol]}:{code}")
    elif symbol in STRICT_INSTRUMENT_IDS:
        key = f"verified_ordinary:{symbol}"
        expected = STRICT_INSTRUMENT_IDS[symbol]
        if cached and str(cached).isdigit() and meta_get(conn, key) == f"{expected}:{cached}":
            code = cached
        else:
            code = find_symbol_online(symbol)
            meta_set(conn, key, f"{expected}:{code}")
    else:
        code = FIXED_INSCODES.get(symbol) or cached or find_symbol_online(symbol)
    if not str(code).isdigit():
        raise RuntimeError(f"Invalid InsCode for {symbol}")
    if cached != code:
        meta_set(conn, f"inscode:{symbol}", code)
        print(f"Instrument resolved: {symbol} -> {code}")
    return code


def bootstrap_history_from_api(conn):
    print("No V4 workbook found.")
    print("Running ONE-TIME full-history bootstrap from TSETMC...")

    for symbol in SYMBOLS:
        print(f"  {symbol}")
        inscode = resolve_inscode(conn, symbol)

        rows,_,_=chart_full_source(conn,symbol,inscode,'raw')

        for r in rows:
            if not isinstance(r, dict):
                continue
            if (
                to_float(r.get("qTotTran5J"), 0) > 0
                and to_float(r.get("pClosing"), 0) > 0
            ):
                upsert_daily(conn, symbol, inscode, r, finalized=True)

    meta_set(conn, "bootstrap_source", "TSETMC API one-time")
    meta_set(conn, "bootstrap_time", datetime.now().isoformat(timespec="seconds"))


def backfill_missing_symbol_histories(conn, required_sessions=200):
    """Fill missing symbols in an *existing* DB without deleting older history.

    Earlier bootstraps only checked whether the daily table was nonempty.
    Adding a new tracked symbol later therefore left its rolling 20/60-day
    reference volumes (and technical indicators) uninitialized. This task
    fetches historical daily rows ONLY for symbols below the target count.

    The TSETMC raw daily closing-price endpoint is used deliberately: it
    carries historical official volumes needed by alert thresholds. Adjusted
    chart prices are NOT a replacement for raw daily volume history.
    """
    today = int(tehran_now().strftime("%Y%m%d"))
    for symbol in SYMBOLS:
        stat = conn.execute(
            "SELECT COUNT(*) AS n, MAX(date) AS newest FROM daily "
            "WHERE symbol=? AND volume>0 AND pclosing>0 AND date<?",
            (symbol, today),
        ).fetchone()
        before = int(stat["n"] or 0)
        cached = meta_get(conn, f"inscode:{symbol}")
        strict_ok = (symbol not in STRICT_INSTRUMENT_IDS or
                     (cached and meta_get(conn, f"verified_ordinary:{symbol}") ==
                      f"{STRICT_INSTRUMENT_IDS[symbol]}:{cached}"))
        if before >= required_sessions and strict_ok and (symbol not in FIXED_INSCODES or
                cached == FIXED_INSCODES[symbol]):
            continue

        print(f"  HISTORY BACKFILL needed: {symbol} ({before} existing trading days)")
        try:
            inscode = resolve_inscode(conn, symbol)

            rows,_,_=chart_full_source(conn,symbol,inscode,'raw')

            accepted = 0
            for r in rows:
                if not isinstance(r, dict):
                    continue
                d = to_int(r.get("dEven"), 0)
                if not (20000101 <= d < today):
                    continue  # Never finalize an in-progress trading day.
                if to_float(r.get("pClosing"), 0) <= 0 or to_float(r.get("qTotTran5J"), 0) <= 0:
                    continue
                upsert_daily(conn, symbol, inscode, r, finalized=True)
                accepted += 1
            if accepted == 0:
                raise RuntimeError("Official history has no valid traded sessions")

            result = conn.execute(
                "SELECT COUNT(*) AS n, MAX(date) AS newest FROM daily "
                "WHERE symbol=? AND volume>0 AND pclosing>0 AND date<?",
                (symbol, today),
            ).fetchone()
            count = int(result["n"] or 0)
            # A short-history IPO can legitimately have fewer than 200 sessions;
            # report observed coverage rather than making up missing dates.
            level = "READY" if count >= 20 else "INSUFFICIENT(<20)"
            print(f"  HISTORY {level}: {symbol}: {before} -> {count} trading days; "
                  f"latest={result['newest']}; accepted={accepted}")
            if count < 20:
                api_status_list().append({
                    "Symbol": symbol, "Endpoint": "HISTORY_COVERAGE",
                    "Status": "INCOMPLETE", "HTTP": "", "Attempts": "",
                    "Seconds": "", "Error": f"Only {count} valid sessions (<20)",
                })
        except Exception as exc:
            # Preserve the seven working symbols if the new symbol or endpoint fails.
            print(f"  HISTORY BACKFILL FAILED for {symbol}: {exc}")
            api_status_list().append({
                "Symbol": symbol, "Endpoint": "HISTORY_BACKFILL",
                "Status": "FAILED", "HTTP": "", "Attempts": "",
                "Seconds": "", "Error": str(exc),
            })


def ensure_bootstrap(conn):
    if daily_count(conn) == 0:
        baseline = locate_baseline_file()
        if baseline:
            import_v4_history(conn, baseline)
        elif ALLOW_ONE_TIME_API_BOOTSTRAP:
            bootstrap_history_from_api(conn)
        else:
            raise RuntimeError(
                "No local history DB and no V4 baseline workbook found."
            )

    # A nonempty DB may still be missing recently added symbols.
    backfill_missing_symbol_histories(conn)


# ============================================================
# TECHNICAL CALCULATIONS
# ============================================================

# ============================================================
# CUMULATIVE HISTORY: fixed project baselines, daily reconciliation
# ============================================================
HISTORY_START = {s: 20261112 for s in SYMBOLS}
HISTORY_START.update({s: 20261128 for s in ('آباد','مایکت','خزامیا')})
HISTORY_START.update({s: 20261129 for s in ('کاما','ثباغ')})
HISTORY_VALUE_FIELDS = ('buy_I_Value','sell_I_Value','buy_N_Value','sell_N_Value')


def history_schema(conn):
    conn.execute('''CREATE TABLE IF NOT EXISTS project_history_records (
        symbol TEXT NOT NULL, kind TEXT NOT NULL, day INTEGER NOT NULL,
        payload TEXT NOT NULL, PRIMARY KEY(symbol,kind,day))''')
    conn.execute('''CREATE TABLE IF NOT EXISTS project_history_sync (
        symbol TEXT NOT NULL, kind TEXT NOT NULL, checked_day INTEGER NOT NULL,
        status TEXT NOT NULL, detail TEXT NOT NULL, PRIMARY KEY(symbol,kind))''')
    conn.commit()


def history_put(conn, symbol, kind, day, row):
    conn.execute('''INSERT INTO project_history_records VALUES(?,?,?,?)
        ON CONFLICT(symbol,kind,day) DO UPDATE SET payload=excluded.payload''',
        (symbol,kind,day,json.dumps(row,ensure_ascii=False,allow_nan=False)))


def history_get(conn, symbol, kind, day=None):
    q='SELECT day,payload FROM project_history_records WHERE symbol=? AND kind=?'
    args=[symbol,kind]
    if day is not None:
        q+=' AND day=?'; args.append(day)
    return [(r['day'],json.loads(r['payload'])) for r in conn.execute(q+' ORDER BY day',args)]


def history_list(payload,key):
    rows=payload if isinstance(payload,list) else payload.get(key) if isinstance(payload,dict) else None
    if not isinstance(rows,list) or any(not isinstance(r,dict) for r in rows):
        raise ValueError('Invalid response: '+key)
    return rows


def history_number(value):
    try:
        n=float(value)
        return n if math.isfinite(n) and n>=0 else None
    except (ValueError,TypeError):
        return None


def history_day(row,key):
    day=to_int(row.get(key),0)
    try: datetime.strptime(str(day),'%Y%m%d')
    except ValueError: return 0
    return day


def history_client_row(raw, source, price=None):
    fields={k:history_number(next((raw[x] for x in keys if raw.get(x) is not None),None)) for k,keys in CLIENT_FIELDS.items()}
    if any(v is None or v!=int(v) for v in fields.values()): return None
    rb,rs,lb,ls=[fields[k] for k in ('real_buy_volume','real_sell_volume','legal_buy_volume','legal_sell_volume')]
    if rb+lb != rs+ls or rb+lb<=0: return None
    counts=[fields[k] for k in ('real_buy_count','real_sell_count','legal_buy_count','legal_sell_count')]
    if any(v>0 and c<=0 for v,c in zip((rb,rs,lb,ls),counts)): return None
    vals={k:history_number(raw.get(k)) for k in HISTORY_VALUE_FIELDS}
    for k,v in zip(HISTORY_VALUE_FIELDS,(rb,rs,lb,ls)):
        if vals[k] is not None and ((v>0 and vals[k]<=0) or (v==0 and vals[k]!=0)): vals[k]=None
    exact=vals['buy_I_Value'] is not None and vals['sell_I_Value'] is not None
    bv,sv=vals['buy_I_Value'],vals['sell_I_Value']
    bp=real_buyer_power(rb,rs,counts[0],counts[1])
    return dict(**fields,**vals,ClassifiedVolume=rb+lb,Source=source,
                ValueBasis='REPORTED_IRR' if exact else ('ESTIMATED_LAST_PRICE' if price and price>0 else 'UNKNOWN'),
                RealNetVolume=rb-rs, RealNetValue_Toman=(bv-sv)/10 if exact else ((rb-rs)*price/10 if price and price>0 else None),
                AvgRealBuy_Toman=safe_div(bv/10 if bv is not None else rb*price/10 if price and price>0 else None,counts[0]),
                AvgRealSell_Toman=safe_div(sv/10 if sv is not None else rs*price/10 if price and price>0 else None,counts[1]),
                BuyerPower=bp)


def history_status_set(conn,symbol,kind,day,status,detail):
    conn.execute('INSERT OR REPLACE INTO project_history_sync VALUES(?,?,?,?,?)',
                 (symbol,kind,day,status,json.dumps(detail,ensure_ascii=False)))
    conn.commit()


def project_adjusted_chart(code):
    url=f'https://members.tsetmc.com/tsev2/chart/data/Financial.aspx?i={code}&t=ph&a=1'
    last=None
    for attempt in range(2):
        if SERVICE_STOP.is_set(): raise RuntimeError('Service stopping')
        try:
            response=tsetmc_session().get(url,headers={'Accept':'*/*'},timeout=REQUEST_TIMEOUT)
            response.raise_for_status()
            rows=[]; seen=set()
            for line in re.split(r'[;\r\n]+',response.text.lstrip('\ufeff').strip()):
                if not line.strip(): continue
                parts=[x.strip() for x in line.split(',')]
                if len(parts)!=7: raise ValueError('Unexpected chart row')
                day=history_day({'day':parts[0]},'day')
                nums=[history_number(x) for x in parts[1:]]
                if not day or day in seen or any(x is None for x in nums): raise ValueError('Invalid chart row')
                seen.add(day)
                rows.append(dict(zip(('dEven','AdjHigh','AdjLow','AdjOpen','AdjLast','ChartVolume','AdjClose'),[day]+nums)))
            if not rows: raise ValueError('Empty adjusted chart')
            return rows
        except Exception as exc:
            last=exc; rotate_proxy()
    raise RuntimeError(str(last))


def sync_project_history(conn, stop_event=None):
    """Once per day per endpoint; only previous sessions, never overwrite live today.
    The API returns whole history; filter locally. Failed endpoints remain retryable.
    """
    today=int(tehran_now().strftime('%Y%m%d'))
    for symbol in SYMBOLS:
        if SERVICE_STOP.is_set() or (stop_event and stop_event.is_set()): return
        try: code=resolve_inscode(conn,symbol)
        except Exception as exc:
            history_status_set(conn,symbol,'raw',today,'FAILED',{'error':str(exc)}); continue
        start=HISTORY_START[symbol]
        for kind,path,key,datekey in (
            ('raw',f'ClosingPrice/GetClosingPriceDailyList/{code}/0','closingPriceDaily','dEven'),
            ('client',f'ClientType/GetClientTypeHistory/{code}','clientType','recDate'),
            ('adjust',f'ClosingPrice/GetPriceAdjustList/{code}','priceAdjust','dEven'),
            ('shares',f'Instrument/GetInstrumentShareChange/{code}','instrumentShareChange','dEven'),
            ('chart',None,None,'dEven')):
            if SERVICE_STOP.is_set() or (stop_event and stop_event.is_set()): return
            checked=conn.execute('SELECT * FROM project_history_sync WHERE symbol=? AND kind=?',(symbol,kind)).fetchone()
            if checked and checked['checked_day']==today and checked['status']=='OK': continue
            try:
                if kind in ('raw','chart'):
                    rows,_,_=chart_full_source(conn,symbol,code,'adjusted' if kind=='chart' else 'raw')
                else:
                    rows=history_list(api_get(path,symbol,'ProjectHistory_'+kind,allow_fail=False),key)
                anchor=max((history_day(r,datekey) for r in rows if history_day(r,datekey)<start),default=0) if kind=='chart' else 0
                if kind in ('raw','client') and not rows: raise ValueError('Empty history')
                dates=set(); invalid=0; accepted=0
                # New instruments (including short histories) are seeded in the same pass.
                existing=conn.execute('SELECT COUNT(*) FROM daily WHERE symbol=? AND inscode=? AND volume>0 AND date<?',(symbol,code,start)).fetchone()[0]
                seed_full=existing<200
                with conn:
                    for row in rows:
                        day=history_day(row,datekey)
                        rowcode=row.get('insCode')
                        if not day or (rowcode not in (None,'') and str(rowcode)!=str(code)):
                            invalid+=1; continue
                        if day>=today: continue
                        dates.add(day)
                        if kind=='raw':
                            vol=history_number(row.get('qTotTran5J')); close=history_number(row.get('pClosing'))
                            if vol is None or close is None or (vol>0 and close<=0): invalid+=1; continue
                            if day>=start:
                                history_put(conn,symbol,'session',day,{'Traded':vol>0,'InsCode':code,'OfficialVolume':vol})
                            # Preserve no-trade days as coverage only, not technical bars.
                            if vol<=0 or not (seed_full or day>=start): continue
                            values=[history_number(row.get(k)) for k in ('priceMin','priceMax','priceYesterday','priceFirst','pClosing','pDrCotVal','zTotTran','qTotTran5J','qTotCap')]
                            if any(v is None for v in values): invalid+=1; continue
                            conn.execute('''INSERT INTO daily VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,1)
                                ON CONFLICT(symbol,date) DO UPDATE SET inscode=excluded.inscode,heven=excluded.heven,
                                price_min=excluded.price_min,price_max=excluded.price_max,price_yesterday=excluded.price_yesterday,
                                price_first=excluded.price_first,pclosing=excluded.pclosing,last_price=excluded.last_price,
                                trades=excluded.trades,volume=excluded.volume,value_rial=excluded.value_rial,finalized=1''',
                                (symbol,day,str(code),to_int(row.get('hEven'),0),*values))
                            accepted+=1
                        elif kind=='client':
                            if day<start: continue
                            price_row=conn.execute('SELECT last_price FROM daily WHERE symbol=? AND date=? AND inscode=?',(symbol,day,code)).fetchone()
                            rec=history_client_row(row,'OFFICIAL_HISTORY',price_row[0] if price_row else None)
                            if rec is None: invalid+=1; continue
                            history_put(conn,symbol,kind,day,dict(rec,InsCode=code)); accepted+=1
                        elif kind=='chart':
                            if day>=start or day==anchor:
                                history_put(conn,symbol,kind,day,dict(row,InsCode=code)); accepted+=1
                        else:
                            # All event anchors are small and useful when rebasing the old source.
                            old=history_get(conn,symbol,kind,day)
                            entries=old[0][1].get('Events',[]) if old else []
                            if row not in entries: entries.append(row)
                            history_put(conn,symbol,kind,day,{'Events':entries,'InsCode':code}); accepted+=1
                            if kind=='shares':
                                a=history_number(row.get('numberOfShareOld')); b=history_number(row.get('numberOfShareNew'))
                                if a and b: conn.execute('INSERT OR IGNORE INTO instrument_share_changes VALUES(?,?,?,?)',(code,day,a,b))
                if kind in ('raw','client') and not dates: raise ValueError('No valid previous dates')
                # Do not claim exchange-calendar completeness: compare against returned sessions.
                expected={d for d,r in history_get(conn,symbol,'session') if r['Traded'] and d<today}
                if kind=='raw': actual={r['date'] for r in get_daily_rows(conn,symbol) if r['volume']>0}
                elif kind=='client': actual={d for d,r in history_get(conn,symbol,'client') if r.get('Source')=='OFFICIAL_HISTORY' and r.get('InsCode')==code}
                elif kind=='chart': actual={d for d,r in history_get(conn,symbol,'chart') if r.get('InsCode')==code}
                else: expected=set(); actual=set()
                missing=sorted(expected-actual)
                if kind=='raw':
                    missing=sorted(set(missing)|{r['date'] for r in get_daily_rows(conn,symbol) if start<=r['date']<today and r['date'] not in dates})
                detail=dict(source_rows=len(rows),accepted=accepted,invalid=invalid,latest_source_day=max(dates,default=None),missing_traded_dates=missing)
                history_status_set(conn,symbol,kind,today,'PARTIAL' if missing or invalid else 'OK',detail)
                print(f'History {symbol} {kind}: {accepted}, missing={len(missing)}, invalid={invalid}',flush=True)
            except Exception as exc:
                history_status_set(conn,symbol,kind,today,'FAILED',{'error':str(exc)})
                print(f'History {symbol} {kind} failed: {exc}',flush=True)


def save_project_live_client(conn,live):
    symbol=live['symbol']; current=live.get('current') or {}; day=to_int(current.get('dEven'),0)
    today=int(tehran_now().strftime('%Y%m%d'))
    if day!=today or day<HISTORY_START[symbol] or not current_has_trades(current): return
    code=live.get('inscode'); raw=live.get('client') or {}
    rec=history_client_row(raw,'LIVE_SNAPSHOT',to_float(current.get('pDrCotVal'),0))
    if rec is None: return
    previous=history_get(conn,symbol,'client',day)
    if previous:
        old=previous[0][1]
        if old.get('InsCode')==code and (old.get('Source')=='OFFICIAL_HISTORY' or old.get('ClassifiedVolume',0)>rec['ClassifiedVolume']): return
    history_put(conn,symbol,'client',day,dict(rec,InsCode=code,CapturedAt=live.get('client_received_at')))
    conn.commit()


def history_export(conn,wb,live_data,index_history):
    today=int(tehran_now().strftime('%Y%m%d')); prices=[]; clients=[]; events=[]; shares=[]; status=[]; sessions=[]; anchors=[]
    for symbol in SYMBOLS:
        start=HISTORY_START[symbol]; allrows=get_daily_rows(conn,symbol)
        # Recalculate from the full local raw series, export only fixed cumulative range.
        enriched=enrich_history([r for r in allrows if r['date']<=today]); bydate={r['date']:r for r in enriched}
        chart=dict(history_get(conn,symbol,'chart'))
        prior=[r for r in enriched if r['date']<start]
        if prior:
            a=prior[-1]; d=a['date']; anchors.append(dict(Symbol=symbol,Date=d,RawClose=a['pclosing'],LocalAdjClose=a['AdjClose'],ProviderAdjClose=chart.get(d,{}).get('AdjClose'),ProviderChartDate=d if d in chart else None,AdjFactor=a['AdjFactor']))
        for r in enriched:
            d=r['date']
            if d<start: continue
            prices.append(dict(Symbol=symbol,Date=d,Jalali=jalali_date(datetime.strptime(str(d),'%Y%m%d')),InsCode=r['inscode'],Finalized=bool(r['finalized']),Open=r['price_first'],High=r['price_max'],Low=r['price_min'],Last=r['last_price'],Close=r['pclosing'],Yesterday=r['price_yesterday'],Volume=r['volume'],Value_Rial=r['value_rial'],Trades=r['trades'],AdjFactor=r['AdjFactor'],AdjOpen=r['AdjOpen'],AdjHigh=r['AdjHigh'],AdjLow=r['AdjLow'],AdjLast=r['AdjLast'],AdjClose=r['AdjClose'],AdjustmentMethod='LOCAL_YESTERDAY_RATIO',Shares=share_count_on_date(conn,r['inscode'],d),ProviderAdjClose=chart.get(d,{}).get('AdjClose'),ProviderAdjOpen=chart.get(d,{}).get('AdjOpen'),ProviderAdjHigh=chart.get(d,{}).get('AdjHigh'),ProviderAdjLow=chart.get(d,{}).get('AdjLow'),ProviderAdjLast=chart.get(d,{}).get('AdjLast')))
        for d,r in history_get(conn,symbol,'client'):
            if start<=d<=today:
                raw=bydate.get(d); official=raw['volume'] if raw else None
                clients.append(dict(Symbol=symbol,Date=d,Jalali=jalali_date(datetime.strptime(str(d),'%Y%m%d')),**r,OfficialVolume=official,VolumeMismatch=(r['ClassifiedVolume']-official if official is not None else None)))
        for d,r in history_get(conn,symbol,'session'):
            if start<=d<=today: sessions.append(dict(Symbol=symbol,Date=d,**r))
        for kind,out in [('adjust',events),('shares',shares)]:
            for d,r in history_get(conn,symbol,kind):
                if d<=today:
                    for event in r['Events']: out.append(dict(Symbol=symbol,Date=d,InCumulativeRange=d>=start,**event))
        for kind in ('raw','client','adjust','shares','chart'):
            checked=conn.execute('SELECT * FROM project_history_sync WHERE symbol=? AND kind=?',(symbol,kind)).fetchone()
            detail=json.loads(checked['detail']) if checked else {}
            status.append(dict(Symbol=symbol,Dataset=kind,StartDate=start,StartJalali=jalali_date(datetime.strptime(str(start),'%Y%m%d')),CheckedDate=checked['checked_day'] if checked else None,Status=(checked['status'] if checked and checked['checked_day']==today else 'STALE_OR_NOT_CHECKED'),LatestLocalTraded=max(bydate,default=None),**detail))
    # Index history uses the existing source; keep dated past rows across reports.
    for r in index_history or []:
        d=to_int(r.get('Date'),0); label=r.get('Index'); val=history_number(r.get('IndexValue_Normalized'))
        if label in INDEX_TARGETS and 20261112<=d<=today and val and d<today:
            history_put(conn,label,'index',d,r)
    conn.commit()
    indices=[]
    for label in INDEX_TARGETS:
        indices.extend(r for d,r in history_get(conn,label,'index') if 20261112<=d<=today)
        indices.extend(dict(r,Source='CURRENT_HISTORY_PROVISIONAL') for r in index_history or [] if r.get('Index')==label and to_int(r.get('Date'),0)==today)
    for name,rows in [('HISTORY_UPDATE',prices),('CLIENT_HISTORY',clients),('HISTORY_SESSIONS',sessions),('HISTORY_ANCHORS',anchors),('PRICE_ADJUST_EVENTS',events),('SHARE_CHANGES',shares),('INDEX_HISTORY_UPDATE',indices),('HISTORY_STATUS',status)]:
        write_sheet(wb,name,rows)


def project_history_worker():
    conn=connect_db()
    try: sync_project_history(conn)
    except Exception as exc: print('Project history worker failed:',exc,flush=True)
    finally: conn.close()



def rolling_mean(values, period):
    out = []
    q = []

    for v in values:
        q.append(v)
        if len(q) > period:
            q.pop(0)

        valid = [float(x) for x in q if x is not None]
        out.append(sum(valid) / period if len(valid) == period else None)

    return out


def ema(values, period):
    alpha = 2.0 / (period + 1.0)
    out = []
    prev = None

    for v in values:
        if v is None:
            out.append(prev)
            continue

        x = float(v)
        prev = x if prev is None else alpha * x + (1 - alpha) * prev
        out.append(prev)

    return out


def rsi_wilder(values, period=14):
    n = len(values)
    out = [None] * n

    if n <= period:
        return out

    gains = [0.0] * n
    losses = [0.0] * n

    for i in range(1, n):
        d = values[i] - values[i - 1]
        gains[i] = max(d, 0.0)
        losses[i] = max(-d, 0.0)

    avg_gain = sum(gains[1:period + 1]) / period
    avg_loss = sum(losses[1:period + 1]) / period

    out[period] = (
        50.0 if avg_gain == 0 and avg_loss == 0 else 100.0
        if avg_loss == 0
        else 100.0 - 100.0 / (1.0 + avg_gain / avg_loss)
    )

    for i in range(period + 1, n):
        avg_gain = ((period - 1) * avg_gain + gains[i]) / period
        avg_loss = ((period - 1) * avg_loss + losses[i]) / period

        out[i] = (
            50.0 if avg_gain == 0 and avg_loss == 0 else 100.0
            if avg_loss == 0
            else 100.0 - 100.0 / (1.0 + avg_gain / avg_loss)
        )

    return out


def enrich_history(raw_rows):
    rows = [
        dict(r) for r in raw_rows
        if to_float(r.get("volume"), 0) > 0
        and to_float(r.get("pclosing"), 0) > 0
    ]

    rows.sort(key=lambda r: to_int(r.get("date"), 0))

    if not rows:
        return []

    # Back-adjust using next-session priceYesterday / previous close.
    multipliers = [1.0] * len(rows)
    mult = 1.0

    for i in range(len(rows) - 1, 0, -1):
        later_y = to_float(rows[i].get("price_yesterday"), 0)
        older_c = to_float(rows[i - 1].get("pclosing"), 0)

        if later_y > 0 and older_c > 0:
            factor = later_y / older_c

            if abs(factor - 1.0) > 0.001:
                mult *= factor

        multipliers[i - 1] = mult

    closes = []
    volumes = []

    for i, r in enumerate(rows):
        m = multipliers[i]

        r["AdjFactor"] = m
        r["AdjOpen"] = (
            to_float(r.get("price_first"), 0) * m
            if to_float(r.get("price_first"), 0) > 0 else None
        )
        r["AdjHigh"] = (
            to_float(r.get("price_max"), 0) * m
            if to_float(r.get("price_max"), 0) > 0 else None
        )
        r["AdjLow"] = (
            to_float(r.get("price_min"), 0) * m
            if to_float(r.get("price_min"), 0) > 0 else None
        )
        r["AdjClose"] = to_float(r.get("pclosing"), 0) * m
        r["AdjLast"] = (
            to_float(r.get("last_price"), 0) * m
            if to_float(r.get("last_price"), 0) > 0 else None
        )

        closes.append(r["AdjClose"])
        volumes.append(to_float(r.get("volume"), 0))

    sma20 = rolling_mean(closes, 20)
    sma50 = rolling_mean(closes, 50)
    sma200 = rolling_mean(closes, 200)

    avgvol5 = rolling_mean(volumes, 5)
    avgvol20 = rolling_mean(volumes, 20)
    avgvol60 = rolling_mean(volumes, 60)

    e12 = ema(closes, 12)
    e26 = ema(closes, 26)

    macd = [
        a - b if a is not None and b is not None else None
        for a, b in zip(e12, e26)
    ]

    signal = ema(macd, 9)

    hist = [
        m - s if m is not None and s is not None else None
        for m, s in zip(macd, signal)
    ]

    rsi = rsi_wilder(closes, 14)

    obv = []
    obv_value = 0.0

    for i in range(len(rows)):
        if i == 0:
            obv_value = volumes[i]
        elif closes[i] > closes[i - 1]:
            obv_value += volumes[i]
        elif closes[i] < closes[i - 1]:
            obv_value -= volumes[i]

        obv.append(obv_value)

    for i, r in enumerate(rows):
        r["Return1D_Pct"] = (
            pct_change(closes[i], closes[i - 1])
            if i > 0 else None
        )
        r["SMA20"] = sma20[i]
        r["SMA50"] = sma50[i]
        r["SMA200"] = sma200[i]
        r["RSI14"] = rsi[i]
        r["MACD"] = macd[i]
        r["MACD_Signal"] = signal[i]
        r["MACD_Hist"] = hist[i]
        r["AvgVol5"] = avgvol5[i]
        r["AvgVol20"] = avgvol20[i]
        r["AvgVol60"] = avgvol60[i]
        r["VolumeRatio20"] = safe_div(volumes[i], avgvol20[i])
        r["OBV"] = obv[i]

        start = max(0, i - 251)
        hvals = [
            rows[j]["AdjHigh"]
            for j in range(start, i + 1)
            if rows[j]["AdjHigh"] is not None
        ]
        lvals = [
            rows[j]["AdjLow"]
            for j in range(start, i + 1)
            if rows[j]["AdjLow"] is not None
        ]

        r["High52W"] = max(hvals) if hvals else None
        r["Low52W"] = min(lvals) if lvals else None

    return rows


def compact_daily_rows(enriched, symbol, limit=260):
    out = []

    for r in enriched[-limit:]:
        out.append({
            "Symbol": symbol,
            "Date": r.get("date"),
            "Finalized": bool(r.get("finalized")),
            "Open": r.get("price_first"),
            "High": r.get("price_max"),
            "Low": r.get("price_min"),
            "Last": r.get("last_price"),
            "Close": r.get("pclosing"),
            "Yesterday": r.get("price_yesterday"),
            "Volume": r.get("volume"),
            "Value_Rial": r.get("value_rial"),
            "Trades": r.get("trades"),
            "AdjOpen": r.get("AdjOpen"),
            "AdjHigh": r.get("AdjHigh"),
            "AdjLow": r.get("AdjLow"),
            "AdjClose": r.get("AdjClose"),
            "Return1D_Pct": r.get("Return1D_Pct"),
            "AvgVol20": r.get("AvgVol20"),
            "AvgVol60": r.get("AvgVol60"),
            "VolumeRatio20": r.get("VolumeRatio20"),
            "RSI14": r.get("RSI14"),
            "MACD": r.get("MACD"),
            "MACD_Signal": r.get("MACD_Signal"),
            "MACD_Hist": r.get("MACD_Hist"),
            "SMA20": r.get("SMA20"),
            "SMA50": r.get("SMA50"),
            "SMA200": r.get("SMA200"),
            "OBV": r.get("OBV"),
            "High52W": r.get("High52W"),
            "Low52W": r.get("Low52W"),
        })

    return out


def monthly_history(enriched, symbol):
    groups = defaultdict(list)

    for r in enriched:
        d = to_int(r.get("date"), 0)
        if d <= 0:
            continue
        ym = d // 100
        groups[ym].append(r)

    out = []

    for ym in sorted(groups):
        xs = groups[ym]
        first = xs[0]
        last = xs[-1]

        highs = [x["AdjHigh"] for x in xs if x.get("AdjHigh") is not None]
        lows = [x["AdjLow"] for x in xs if x.get("AdjLow") is not None]

        out.append({
            "Symbol": symbol,
            "YearMonth": ym,
            "FirstDate": first.get("date"),
            "LastDate": last.get("date"),
            "AdjOpen": first.get("AdjOpen"),
            "AdjHigh": max(highs) if highs else None,
            "AdjLow": min(lows) if lows else None,
            "AdjClose": last.get("AdjClose"),
            "RawClose": last.get("pclosing"),
            "Volume": sum(to_float(x.get("volume"), 0) for x in xs),
            "Value_Rial": sum(to_float(x.get("value_rial"), 0) for x in xs),
            "Trades": sum(to_float(x.get("trades"), 0) for x in xs),
            "TradingDays": len(xs),
        })

    return out


# ============================================================
# CACHED ENDPOINTS
# ============================================================

def cached_endpoint(
    conn,
    cache_key,
    ttl_minutes,
    fetch_callable,
):
    cached = cache_get(conn, cache_key, ttl_minutes)
    if cached is not None:
        return cached, True

    data = fetch_callable()

    if data is not None:
        cache_set(conn, cache_key, data)
        return data, False

    old = cache_get_any(conn, cache_key)
    return (old if old is not None else None), True


# ============================================================
# INTRADAY SNAPSHOT CACHE + 5-MIN BARS
# ============================================================

def insert_intraday_snapshots(conn, symbol, date_value, rows):
    inserted = 0

    for r in rows:
        if not isinstance(r, dict):
            continue

        h = to_int(r.get("hEven"), 0)

        if not (MARKET_START_HHMMSS <= h <= MARKET_END_HHMMSS):
            continue

        last_price = to_float(r.get("pDrCotVal"), 0)
        cum_volume = to_float(r.get("qTotTran5J"), 0)

        # Ignore obvious premarket/empty snapshots.
        if last_price <= 0:
            continue

        conn.execute("""
            INSERT INTO intraday_snapshots(
                symbol,date,heven,last_price,pclosing,
                price_yesterday,cum_volume,cum_value,cum_trades
            )
            VALUES(?,?,?,?,?,?,?,?,?)
            ON CONFLICT(symbol,date,heven) DO UPDATE SET
                last_price=excluded.last_price,
                pclosing=excluded.pclosing,
                price_yesterday=excluded.price_yesterday,
                cum_volume=MAX(intraday_snapshots.cum_volume,excluded.cum_volume),
                cum_value=MAX(intraday_snapshots.cum_value,excluded.cum_value),
                cum_trades=MAX(intraday_snapshots.cum_trades,excluded.cum_trades)
        """, (
            symbol,
            date_value,
            h,
            last_price,
            to_float(r.get("pClosing"), 0),
            to_float(r.get("priceYesterday"), 0),
            cum_volume,
            to_float(r.get("qTotCap"), 0),
            to_float(r.get("zTotTran"), 0),
        ))
        inserted += 1

    conn.commit()
    return inserted


def get_intraday_snapshots(conn, symbol, date_value):
    rows = conn.execute("""
        SELECT * FROM intraday_snapshots
        WHERE symbol=? AND date=?
        ORDER BY heven
    """, (symbol, date_value)).fetchall()

    return [dict(r) for r in rows]


def trades_to_snapshots(trades, current, market_date=None):
    """Convert TSETMC trade rows to cumulative time snapshots.

    TSETMC Trade/GetTradeHistory rows use fields such as:
        hEven    = HHMMSS
        pTran    = trade price
        qTitTran = trade volume

    There can be many trades in the same second. We aggregate those first,
    then build one cumulative snapshot per second so the existing 5-minute
    bar engine can be reused safely.

    Important: GetTradeHistory may not reproduce the official total daily
    volume perfectly. Therefore these snapshots are used for the PRICE/TIME
    path; ClosingPriceInfo remains the reference for official daily totals.
    """
    if not trades:
        return []

    by_second = defaultdict(list)

    for r in trades:
        if not isinstance(r, dict):
            continue
        row_date = to_int(r.get("dEven", r.get("date")), 0)
        if row_date and market_date and row_date != market_date:
            continue

        h = to_int(r.get("hEven", r.get("heven", r.get("time"))), 0)
        if not (MARKET_START_HHMMSS <= h <= MARKET_END_HHMMSS):
            continue

        price = to_float(
            r.get("pTran", r.get("price", r.get("pDrCotVal"))),
            0,
        )
        vol = to_float(
            r.get("qTitTran", r.get("volume", r.get("qTotTran5J"))),
            0,
        )

        if price <= 0:
            continue

        by_second[h].append((price, max(vol, 0.0), r))

    if not by_second:
        return []

    py = to_float(current.get("priceYesterday"), 0)
    cum_vol = 0.0
    cum_val = 0.0
    cum_trades = 0.0
    snapshots = []

    for h in sorted(by_second):
        xs = by_second[h]
        # Keep the last trade price within the second; sum trade volumes.
        last_price = xs[-1][0]
        sec_vol = sum(x[1] for x in xs)
        sec_val = sum(x[0] * x[1] for x in xs)
        sec_trades = float(len(xs))

        cum_vol += sec_vol
        cum_val += sec_val
        cum_trades += sec_trades

        snapshots.append({
            "hEven": h,
            "pDrCotVal": last_price,
            "pClosing": 0,
            "priceYesterday": py,
            "qTotTran5J": cum_vol,
            "qTotCap": cum_val,
            "zTotTran": cum_trades,
        })

    return snapshots


def fetch_intraday_trade_path(inscode, market_date, symbol, current):
    """Fetch real intraday trade-price path from TSETMC.

    Priority:
      1) historical intraday trades for the exact date
      2) compact intraday endpoint for the latest trading day
      3) latest-day raw trades
    """
    sources = [
        (
            f"Trade/GetTradeHistory/{inscode}/{market_date}/false",
            "TradeHistoryToday",
            ("tradeHistory", "trade"),
        ),
        (
            f"Trade/GetTradeIntraDay/{inscode}",
            "TradeIntraDayToday",
            ("tradeIntraDay", "trade"),
        ),
        (
            f"Trade/GetTrade/{inscode}",
            "TradeToday",
            ("trade",),
        ),
    ]

    today = int(tehran_now().strftime("%Y%m%d"))
    for index, (path, endpoint, keys) in enumerate(sources):
        # The fallback paths do not include a date; never mix another session's
        # transactions into a closed/historical trading day.
        if index and (market_date != today or to_int(current.get("dEven"), 0) != today):
            continue
        p = api_get(path, symbol, endpoint)
        rows = unwrap_list(p, keys)
        snaps = trades_to_snapshots(rows, current, market_date=market_date)
        if snaps:
            return snaps, endpoint, len(rows)

    return [], "NO_TRADE_SOURCE", 0


def aggregate_cached_intraday(
    snapshots,
    symbol,
    date_value,
    current_volume,
):
    if not snapshots:
        return [], {
            "Symbol": symbol,
            "Date": date_value,
            "SnapshotCount": 0,
            "FirstTime": None,
            "LastTime": None,
            "MaxGapMinutes": None,
            "CapturedCumVolume": 0,
            "CurrentVolume": current_volume,
            "CoveragePct": 0 if current_volume else None,
            "Status": "NO_DATA",
        }

    xs = sorted(snapshots, key=lambda r: to_int(r["heven"], 0))

    # Global cumulative deltas.
    points = []
    prev_vol = 0.0
    prev_val = 0.0
    prev_trades = 0.0
    prev_minute = None
    max_gap = 0

    for r in xs:
        h = to_int(r["heven"], 0)
        this_min = minute_of_day(h)

        if prev_minute is not None:
            max_gap = max(max_gap, this_min - prev_minute)

        cum_vol = to_float(r["cum_volume"], 0)
        cum_val = to_float(r["cum_value"], 0)
        cum_trades = to_float(r["cum_trades"], 0)

        dvol = max(cum_vol - prev_vol, 0)
        dval = max(cum_val - prev_val, 0)
        dtr = max(cum_trades - prev_trades, 0)

        points.append({
            **r,
            "Bucket": bucket_time(h),
            "DeltaVolume": dvol,
            "DeltaValue": dval,
            "DeltaTrades": dtr,
        })

        prev_vol = max(prev_vol, cum_vol)
        prev_val = max(prev_val, cum_val)
        prev_trades = max(prev_trades, cum_trades)
        prev_minute = this_min

    groups = defaultdict(list)
    for p in points:
        groups[p["Bucket"]].append(p)

    out = []
    day_open = None

    for b in sorted(
        groups,
        key=lambda x: int(x[:2]) * 60 + int(x[3:5])
    ):
        ps = groups[b]
        prices = [to_float(x["last_price"], 0) for x in ps]

        if day_open is None:
            day_open = prices[0]

        vol = sum(to_float(x["DeltaVolume"], 0) for x in ps)
        value = sum(to_float(x["DeltaValue"], 0) for x in ps)
        trades = sum(to_float(x["DeltaTrades"], 0) for x in ps)

        last_point = ps[-1]
        py = to_float(last_point.get("price_yesterday"), 0)

        out.append({
            "Symbol": symbol,
            "Date": date_value,
            "TimeBucket": b,
            "StartTime": format_time(ps[0]["heven"]),
            "EndTime": format_time(ps[-1]["heven"]),
            "Open": prices[0],
            "High": max(prices),
            "Low": min(prices),
            "Close": prices[-1],
            "IntervalVolume": vol,
            "IntervalValue_Rial": value,
            "VWAP": safe_div(value, vol),
            "IntervalTrades": trades,
            "CumVolume": to_float(last_point["cum_volume"], 0),
            "CumValue_Rial": to_float(last_point["cum_value"], 0),
            "CumTrades": to_float(last_point["cum_trades"], 0),
            "PriceVsYesterdayPct": pct_change(prices[-1], py),
            "PriceVsDayOpenPct": pct_change(prices[-1], day_open),
        })

    captured = max(to_float(x["cum_volume"], 0) for x in xs)
    coverage = (
        safe_div(captured, current_volume) * 100
        if current_volume > 0 else None
    )

    first_h = to_int(xs[0]["heven"], 0)
    last_h = to_int(xs[-1]["heven"], 0)

    status = "COMPLETE"

    if current_volume <= 0:
        status = "NO_TRADES_YET"
    elif coverage is None:
        status = "UNKNOWN"
    elif coverage > 100.5:
        status = "INVALID_OVERCOUNT"
    elif coverage < 90:
        status = "PARTIAL"
    elif max_gap > 15:
        status = "GAPS"
    elif coverage < 97:
        status = "GOOD_NOT_FULL"

    quality = {
        "Symbol": symbol,
        "Date": date_value,
        "SnapshotCount": len(xs),
        "FirstTime": format_time(first_h),
        "LastTime": format_time(last_h),
        "MaxGapMinutes": max_gap,
        "CapturedCumVolume": captured,
        "CurrentVolume": current_volume,
        "CoveragePct": coverage,
        "Status": status,
    }

    return out, quality


# ============================================================
# LIVE SYMBOL COLLECTION
# ============================================================

def collect_live_symbol(conn, symbol):
    inscode = resolve_inscode(conn, symbol)

    # --------------------------------------------------------
    # Current price
    # --------------------------------------------------------
    p = api_get(
        f"ClosingPrice/GetClosingPriceInfo/{inscode}",
        symbol,
        "ClosingPriceInfo",
        allow_fail=False,
    )
    current = unwrap_dict(p, ("closingPriceInfo",))
    price_received_at = received_clock()

    refresh_share_context(conn, symbol, inscode, current)

    market_date = to_int(
        current.get("dEven"),
        to_int(datetime.now().strftime("%Y%m%d"), 0)
    )

    current_volume = to_float(current.get("qTotTran5J"), 0)
    current_close = to_float(current.get("pClosing"), 0)

    final_last_date = to_int(current.get("finalLastDate"), 0)

    is_final = (
        market_date > 0
        and final_last_date == market_date
    )

    # Store today's evolving daily bar only after actual trades start.
    if current_volume > 0 and current_close > 0 and market_date == int(tehran_now().strftime("%Y%m%d")):
        upsert_daily(
            conn,
            symbol,
            inscode,
            current,
            finalized=is_final,
        )

    # --------------------------------------------------------
    # Client type
    # --------------------------------------------------------
    client = {}
    client_received_at = None

    if FETCH_CLIENT_TYPE:
        p = api_get(
            f"ClientType/GetClientType/{inscode}/1/0",
            symbol,
            "ClientTypeCurrent",
        )
        client = unwrap_dict(p, ("clientType",))
        client_received_at = received_clock()

    # --------------------------------------------------------
    # Best limits
    # --------------------------------------------------------
    best = []
    book_received_at = None

    if FETCH_BEST_LIMITS:
        p = api_get(
            f"BestLimits/{inscode}",
            symbol,
            "BestLimitsCurrent",
        )
        best = unwrap_list(p, ("bestLimits",))
        book_received_at = received_clock()

        for r in best:
            if isinstance(r, dict):
                r["Symbol"] = symbol

    # --------------------------------------------------------
    # Intraday snapshots
    # --------------------------------------------------------
    pv_rows = []
    pv_quality = {
        "Symbol": symbol,
        "Date": market_date,
        "Status": "DISABLED",
    }

    if FETCH_INTRADAY and market_date:
        # FIX: ClosingPrice/GetClosingPriceHistory is daily history and is not
        # the correct source for PRICE x TIME. Use TSETMC Trade endpoints.
        snapshots, intraday_source, raw_trade_rows = fetch_intraday_trade_path(
            inscode,
            market_date,
            symbol,
            current,
        )

        insert_intraday_snapshots(
            conn,
            symbol,
            market_date,
            snapshots,
        )

        cached_snaps = get_intraday_snapshots(
            conn,
            symbol,
            market_date,
        )

        pv_rows, pv_quality = aggregate_cached_intraday(
            cached_snaps,
            symbol,
            market_date,
            current_volume,
        )

        pv_quality["Source"] = intraday_source
        pv_quality["RawTradeRows"] = raw_trade_rows
        if pv_quality.get("Status") == "INVALID_OVERCOUNT":
            print(f"  Invalid intraday volume for {symbol}: "
                  f"{pv_quality.get('CoveragePct'):.1f}% of official; bars omitted.")
            pv_rows = []  # Do not publish inconsistent five-minute traded volumes.
        pv_quality["PricePathUsable"] = "YES" if pv_rows else "NO"

        for rr in pv_rows:
            rr["Source"] = intraday_source

    # --------------------------------------------------------
    # Holders - cached
    # --------------------------------------------------------
    holders = []

    if FETCH_HOLDERS:
        def fetch_holders():
            pp = api_get(
                f"Shareholder/GetInstrumentShareHolderLast/{inscode}",
                symbol,
                "MajorHolders",
            )
            return unwrap_list(pp, ("shareHolder",))

        holders, _ = cached_endpoint(
            conn,
            f"holders:{symbol}",
            HOLDERS_CACHE_MINUTES,
            fetch_holders,
        )

        holders = holders or []

        for r in holders:
            if isinstance(r, dict):
                r["Symbol"] = symbol

    # --------------------------------------------------------
    # Codal - cached
    # --------------------------------------------------------
    codal = []

    if FETCH_CODAL:
        def fetch_codal():
            pp = api_get(
                f"Codal/GetPreparedDataByInsCode/{CODAL_TOP}/{inscode}",
                symbol,
                "CodalRecent",
            )
            return unwrap_list(pp, ("preparedData", "codalData", "codal"))

        codal, _ = cached_endpoint(
            conn,
            f"codal:{symbol}",
            CODAL_CACHE_MINUTES,
            fetch_codal,
        )

        codal = codal or []

        for r in codal:
            if isinstance(r, dict):
                r["Symbol"] = symbol

    # --------------------------------------------------------
    # Messages - cached
    # --------------------------------------------------------
    messages = []

    if FETCH_MESSAGES:
        def fetch_messages():
            pp = api_get(
                f"Msg/GetMsgByInsCode/{inscode}",
                symbol,
                "MessagesRecent",
            )
            return unwrap_list(pp, ("msg", "tseMessage", "messages"))

        messages, _ = cached_endpoint(
            conn,
            f"messages:{symbol}",
            MESSAGES_CACHE_MINUTES,
            fetch_messages,
        )

        messages = messages or []

        for r in messages:
            if isinstance(r, dict):
                r["Symbol"] = symbol

    return {
        "symbol": symbol,
        "capture_source": "heavy",
        "price_received_at": price_received_at,
        "client_received_at": client_received_at,
        "book_received_at": book_received_at,
        "inscode": inscode,
        "current": current,
        "client": client,
        "best": best,
        "holders": holders,
        "codal": codal,
        "messages": messages,
        "pv": pv_rows,
        "pv_quality": pv_quality,
    }


# ============================================================
# MARKET INDICES (TEDPIX + EQUAL WEIGHT)
# ============================================================

def _pick_index_row(rows, label, spec):
    """Pick the desired index from TSETMC's current index list."""
    normalized = []
    for r in rows or []:
        if not isinstance(r, dict):
            continue
        name = fa_normalize(r.get("lVal30") or r.get("name") or "")
        normalized.append((name, r))

    # شاخص کل: exact match first so we do not accidentally select هم‌وزن.
    if label == "شاخص کل":
        exact_names = {"شاخصکل", "شاخصكل"}
        for name, r in normalized:
            if name in exact_names:
                return r
        for name, r in normalized:
            if "شاخصکل" in name and "هموزن" not in name:
                return r

    # Equal-weight: require both index and equal-weight wording.
    if label == "شاخص کل هم‌وزن":
        for name, r in normalized:
            if "هموزن" in name and "شاخص" in name:
                return r

    # Generic token fallback.
    tokens = tuple(spec.get("match", ()))
    for name, r in normalized:
        if all(tok in name for tok in tokens):
            return r
    return {}


def _index_value(row):
    """Read current/close-like index value across known TSETMC schemas."""
    for k in (
        "xDrNivJIdx004", "indexLastValue", "indexValue", "value",
        "xNivInuClMresIbs", "xNivInuPbMresIbs",
    ):
        if row.get(k) not in (None, ""):
            return to_float(row.get(k), 0)
    return 0.0


def _index_date(row):
    for k in ("dEven", "date", "DEven"):
        v = to_int(row.get(k), 0)
        if v:
            return v
    return 0


def _normalize_index_history(label, code, rows):
    """Keep raw index history fields and add stable helper columns."""
    out = []
    for r in rows or []:
        if not isinstance(r, dict):
            continue
        rr = dict(r)
        rr["Index"] = label
        rr["IndexCode"] = str(code)
        rr["Date"] = _index_date(r)
        val = _index_value(r)
        if val:
            rr["IndexValue_Normalized"] = val
        out.append(rr)

    out.sort(key=lambda x: to_int(x.get("Date"), 0))
    return out


def collect_market_indices(conn):
    """Collect TEDPIX and equal-weight index on every run.

    Design goals:
    - MARKET_INDICES always contains two rows, even if TSETMC is temporarily unavailable.
    - Current values prefer MarketOverview because it exposes both indices in one response.
    - Dedicated Index endpoints are used as a secondary source and for 260-day history.
    - If live endpoints are empty after market close, the latest history row is used as fallback.
    """
    # 1) Current market overview -- most robust source for the two headline indices.
    overview = {}
    try:
        pp = api_get(
            "MarketData/GetMarketOverview/1",
            "MARKET",
            "MarketOverview",
        )
        overview = unwrap_dict(pp, ("marketOverview",)) or {}
    except Exception:
        overview = {}

    # 2) Current full index list -- useful for exact code/name/current high-low/time.
    current_all = []
    try:
        p = api_get(
            "Index/GetIndexB1LastAll/All/1",
            "MARKET",
            "IndexCurrentAll",
        )
        current_all = unwrap_list(p, ("indexB1",)) or []
    except Exception:
        current_all = []

    summary_rows = []
    history_rows = []

    for label, spec in INDEX_TARGETS.items():
        row = _pick_index_row(current_all, label, spec) or {}
        discovered_code = str(row.get("insCode") or "")

        candidate_codes = []
        if discovered_code:
            candidate_codes.append(discovered_code)
        for c in spec.get("fallback_codes", ()):
            c = str(c)
            if c and c not in candidate_codes:
                candidate_codes.append(c)

        # 3) History. Try all known codes until a non-empty series is returned.
        hist = []
        used_code = discovered_code
        for c in candidate_codes:
            def fetch_hist(c=c):
                hh = api_get(
                    f"Index/GetIndexB2History/{c}",
                    label,
                    "IndexHistory",
                )
                return unwrap_list(hh, ("indexB2",))

            try:
                cached, _ = cached_endpoint(
                    conn,
                    f"indexhist:{label}:{c}",
                    INDEX_HISTORY_CACHE_MINUTES,
                    fetch_hist,
                )
                candidate_hist = cached or []
            except Exception:
                candidate_hist = []

            if candidate_hist:
                hist = candidate_hist
                used_code = c
                break

        normalized_hist = _normalize_index_history(label, used_code, hist)
        history_rows.extend(normalized_hist)
        latest_hist = normalized_hist[-1] if normalized_hist else {}

        # Dedicated current-row values.
        value = _index_value(row) if row else 0.0
        change = to_float(row.get("indexChange"), 0) if row else 0.0
        change_pct = None
        if row and row.get("xVarIdxJRfV") not in (None, ""):
            change_pct = to_float(row.get("xVarIdxJRfV"), 0)
        high = to_float(row.get("xPhNivJIdx004"), 0) if row else 0.0
        low = to_float(row.get("xPbNivJIdx004"), 0) if row else 0.0
        heven = row.get("hEven") if row else None
        deven = _index_date(row) if row else 0
        source = "IndexB1LastAll" if value else ""

        # MarketOverview is preferred for the headline current values.
        if overview:
            if label == "شاخص کل":
                ov_value = to_float(overview.get("indexLastValue"), 0)
                ov_change = to_float(overview.get("indexChange"), 0)
            else:
                ov_value = to_float(overview.get("indexEqualWeightedLastValue"), 0)
                ov_change = to_float(overview.get("indexEqualWeightedChange"), 0)

            if ov_value:
                value = ov_value
                change = ov_change
                source = "MarketOverview"
                prev = value - change
                if prev:
                    change_pct = pct_change(value, prev)

        # After-hours/temporary-empty fallback: use the latest history close.
        if not value and latest_hist:
            value = to_float(
                latest_hist.get("IndexValue_Normalized") or
                latest_hist.get("xNivInuClMresIbs") or
                latest_hist.get("xDrNivJIdx004"),
                0,
            )
            # Index history schemas commonly expose daily change in xVarIdxJRfV.
            if latest_hist.get("xVarIdxJRfV") not in (None, ""):
                change_pct = to_float(latest_hist.get("xVarIdxJRfV"), 0)
            if not deven:
                deven = to_int(latest_hist.get("Date"), 0)
            source = "IndexHistoryFallback"

        if change_pct is None and value and change:
            prev = value - change
            if prev:
                change_pct = pct_change(value, prev)

        status = "OK" if value else "NO_DATA"
        summary_rows.append({
            "Index": label,
            "IndexCode": used_code or discovered_code,
            "Value": value if value else None,
            "Change": change if (value or change) else None,
            "ChangePct": change_pct,
            "High": high if high else None,
            "Low": low if low else None,
            "Date": deven or None,
            "Time": heven,
            "Source": source or "TSETMC",
            "Status": status,
        })

    # Stable ordering: total index first, equal-weight second.
    order = {"شاخص کل": 0, "شاخص کل هم‌وزن": 1}
    summary_rows.sort(key=lambda r: order.get(r.get("Index"), 99))
    history_rows.sort(key=lambda r: (order.get(r.get("Index"), 99), to_int(r.get("Date"), 0)))
    return summary_rows, history_rows

# ============================================================
# SUMMARY
# ============================================================

def client_metric(client, *keys):
    for k in keys:
        if k in client and client.get(k) not in (None, ""):
            return to_float(client.get(k), 0)
    return 0.0


def make_summary(conn, live):
    symbol = live["symbol"]
    current = live["current"]
    client = live["client"] or {}

    history_raw = get_daily_rows(conn, symbol)
    enriched = enrich_history(history_raw)

    market_date = to_int(current.get("dEven"), 0)
    official_volume = to_float(current.get("qTotTran5J"), 0)
    sample = published_client_snapshot(conn, live)
    live_volume = sample["classified_volume"] if sample else None
    live_value = to_float(current.get("qTotCap"), 0)
    live_trades = to_float(current.get("zTotTran"), 0)
    live_last = to_float(current.get("pDrCotVal"), 0)
    live_close = to_float(current.get("pClosing"), 0)
    py = to_float(current.get("priceYesterday"), 0)

    # Previous finalized history for fair volume comparison.
    previous_rows = [
        r for r in enriched
        if to_int(r.get("date"), 0) < market_date
    ]

    avgvol20_prev, avgvol20_sessions = previous_volume_average(conn, symbol, market_date, 20)
    avgvol60_prev, avgvol60_sessions = previous_volume_average(conn, symbol, market_date, 60)

    tech = enriched[-1] if enriched else {}

    # If today's bar has not traded, technical values come from last traded day.
    last_hist = previous_rows[-1] if previous_rows else tech

    technical_source = tech
    provisional = False

    if official_volume > 0 and enriched and to_int(tech.get("date"), 0) == market_date:
        provisional = not bool(tech.get("finalized"))
    else:
        technical_source = last_hist

    buy_i_vol = sample["real_buy_volume"] if sample else None
    sell_i_vol = sample["real_sell_volume"] if sample else None
    buy_n_vol = sample["legal_buy_volume"] if sample else None
    sell_n_vol = sample["legal_sell_volume"] if sample else None

    buy_i_count = sample["real_buy_count"] if sample else None
    sell_i_count = sample["real_sell_count"] if sample else None

    buy_i_value = client_metric(client, "buy_I_Value")
    sell_i_value = client_metric(client, "sell_I_Value")
    raw_sample = client_snapshot(live)
    values_match_sample = sample and raw_sample["ready"] and all(
        sample[key] == raw_sample[key] for key in CLIENT_FIELDS
    )

    real_net_vol = buy_i_vol-sell_i_vol if sample else None

    real_net_value = (
        buy_i_value - sell_i_value
        if values_match_sample and (buy_i_value or sell_i_value)
        else None
    )

    real_net_approx = (
        real_net_vol * live_last
        if sample and live_last > 0 else None
    )

    avg_buy_vol_per_buyer = safe_div(buy_i_vol, buy_i_count)
    avg_sell_vol_per_seller = safe_div(sell_i_vol, sell_i_count)

    buyer_power = (
        safe_div(avg_buy_vol_per_buyer, avg_sell_vol_per_seller)
        if avg_buy_vol_per_buyer is not None
        and avg_sell_vol_per_seller is not None
        else None
    )

    holder_buy = 0.0
    holder_sell = 0.0

    for h in live.get("holders", []):
        if not isinstance(h, dict):
            continue
        ch = to_float(h.get("changeAmount"), 0)
        holder_buy += max(ch, 0)
        holder_sell += min(ch, 0)

    q = live.get("pv_quality", {})

    last_trade = get_last_daily_row(conn, symbol)

    return {
        "Symbol": symbol,
        "InsCode": live["inscode"],

        "MarketDate": market_date,
        "MarketTime": format_time(
            current.get("hEven") or current.get("lastHEven")
        ),
        "FinalLastDate": to_int(current.get("finalLastDate"), 0),
        "LastStoredTradeDate": last_trade.get("date"),

        "LastPrice": live_last,
        "ClosingPrice": live_close,
        "Yesterday": py,
        "LastChangePct": pct_change(live_last, py),
        "ClosingChangePct": pct_change(live_close, py),
        "Open": to_float(current.get("priceFirst"), 0),
        "Low": to_float(current.get("priceMin"), 0),
        "High": to_float(current.get("priceMax"), 0),

        "LiveVolume": live_volume,
        "OfficialVolume": official_volume,
        "VolumeBasis": "CLIENT_TYPE",
        "ClientStatus": "READY" if sample else "UNAVAILABLE",
        "ClientReceivedAt": sample["captured_at"] if sample else None,
        "LiveValue_Rial": live_value,
        "LiveValue_BnToman": live_value / 1e10,
        "LiveTrades": live_trades,

        "AvgVol20_Previous": avgvol20_prev,
        "AvgVol60_Previous": avgvol60_prev,
        "AvgVol20_Sessions": avgvol20_sessions,
        "AvgVol60_Sessions": avgvol60_sessions,
        "VolumeAverageBasis": ("SHARE_COUNT_COMPARABLE" if share_count_on_date(conn, live["inscode"], market_date)
                               else "RAW_NO_SHARE_CONTEXT"),
        "SharesOutstanding": share_count_on_date(conn, live["inscode"], market_date),
        "VolumeRatio20_Live": safe_div(live_volume, avgvol20_prev),
        "VolumeRatio60_Live": safe_div(live_volume, avgvol60_prev),

        "RealBuyVolume": buy_i_vol,
        "RealSellVolume": sell_i_vol,
        "RealNetVolume": real_net_vol,
        "RealBuyCount": buy_i_count,
        "RealSellCount": sell_i_count,
        "LegalBuyCount": sample["legal_buy_count"] if sample else None,
        "LegalSellCount": sample["legal_sell_count"] if sample else None,
        "AvgRealBuyVolume": avg_buy_vol_per_buyer,
        "AvgRealSellVolume": avg_sell_vol_per_seller,

        "RealNet_Rial": real_net_value,
        "RealNet_BnToman": (
            real_net_value / 1e10
            if real_net_value is not None else None
        ),

        "RealNetApprox_Rial": (
            real_net_approx
            if real_net_value is None else None
        ),
        "BuyerPower_Volume": buyer_power,

        "LegalBuyVolume": buy_n_vol,
        "LegalSellVolume": sell_n_vol,
        "LegalNetVolume": buy_n_vol-sell_n_vol if sample else None,

        "RSI14": technical_source.get("RSI14"),
        "MACD": technical_source.get("MACD"),
        "MACD_Signal": technical_source.get("MACD_Signal"),
        "MACD_Hist": technical_source.get("MACD_Hist"),
        "SMA20": technical_source.get("SMA20"),
        "SMA50": technical_source.get("SMA50"),
        "SMA200": technical_source.get("SMA200"),
        "OBV": technical_source.get("OBV"),
        "High52W": technical_source.get("High52W"),
        "Low52W": technical_source.get("Low52W"),
        "IndicatorsProvisional": provisional,

        "MajorHolderBuyShares": holder_buy,
        "MajorHolderSellShares": holder_sell,
        "MajorHolderNetShares": holder_buy + holder_sell,

        "PV_SnapshotCount": q.get("SnapshotCount"),
        "PV_FirstTime": q.get("FirstTime"),
        "PV_LastTime": q.get("LastTime"),
        "PV_MaxGapMinutes": q.get("MaxGapMinutes"),
        "PV_CoveragePct": q.get("CoveragePct"),
        "PV_Status": q.get("Status"),
    }


# ============================================================
# EXCEL WRITER
# ============================================================

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(color="FFFFFF", bold=True)


def clean_sheet_name(name):
    invalid = '[]:*?/\\'
    return "".join("_" if c in invalid else c for c in name)[:31]


def rows_to_table(rows):
    rows = rows or []

    if isinstance(rows, dict):
        rows = [rows]

    if not rows:
        return [], []

    dict_rows = [r for r in rows if isinstance(r, dict)]

    if not dict_rows:
        return ["value"], [[excel_safe(x)] for x in rows]

    headers = []
    seen = set()

    for r in dict_rows:
        for k in r:
            if k not in seen:
                seen.add(k)
                headers.append(k)

    matrix = [
        [excel_safe(r.get(h)) for h in headers]
        for r in dict_rows
    ]

    return headers, matrix


def write_sheet(wb, name, rows, rtl=False):
    ws = wb.create_sheet(clean_sheet_name(name))
    ws.sheet_view.rightToLeft = rtl

    headers, matrix = rows_to_table(rows)

    if not headers:
        ws["A1"] = "No data"
        return ws

    for c, h in enumerate(headers, 1):
        cell = ws.cell(1, c, h)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

    for r_idx, row in enumerate(matrix, 2):
        for c_idx, value in enumerate(row, 1):
            ws.cell(r_idx, c_idx, value)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    scan_rows = min(ws.max_row, 100)

    for c in range(1, ws.max_column + 1):
        max_len = 0

        for r in range(1, scan_rows + 1):
            v = ws.cell(r, c).value
            if v is not None:
                max_len = max(max_len, len(str(v)))

        ws.column_dimensions[get_column_letter(c)].width = min(
            max(max_len + 2, 10),
            32
        )

    return ws


def write_readme(wb):
    ws = wb.create_sheet("README", 0)

    rows = [
        ("TSETMC LIVE FAST", "Light intraday updater; full history is stored locally, not re-downloaded."),
        ("Persistent DB", str(DB_PATH)),
        ("SUMMARY", "LiveVolume/volume ratios use ClientType; OfficialVolume/LiveValue/LiveTrades retain the official feed. Daily history retains official finalized data."),
        ("MARKET_INDICES", "Current TSETMC شاخص کل and شاخص کل هم‌وزن on every run."),
        ("History export", "HISTORY_UPDATE and CLIENT_HISTORY: fixed per-symbol start through report date. HISTORY_STATUS: last sync, errors and known gaps. Other historical sheets remain optional."),
        ("History adjustment", "Adj fields use LOCAL_YESTERDAY_RATIO; ProviderAdj fields use official chart a=1 when available. HISTORY_ANCHORS links the earlier source to the new scale. PRICE_ADJUST_EVENTS contains official events. Today may be provisional."),
        ("Client history", "Official daily values in rial; derived money fields in toman. Live today may be provisional or estimated; missing values are blank, not zero."),
        ("History coverage", "No-trade records in HISTORY_SESSIONS; missing traded sessions checked against returned API dates, not an independent exchange calendar."),
        ("PV_5M_TODAY", "Today's real TSETMC trade-price path in 5-minute buckets (TradeHistory/TradeIntraDay)."),
        ("PV_QUALITY", "Intraday price-path quality; official daily volume still comes from ClosingPriceInfo."),
        ("CLIENT_INTRADAY", "Raw endpoint receipt times and source; volume=official, classified_volume=one ClientType side. Missing/stale packets carry quality flags."),
        ("CLIENT_CURRENT", "Current real/legal participation."),
        ("BEST_LIMITS", "Current top bid/ask levels."),
        ("BEST_LIMITS_INTRADAY", "30-second order-book history for cancellation/movement analysis."),
        ("HOLDERS", "Major holders, cached for speed."),
        ("CODAL", "Recent Codal metadata, cached for speed."),
        ("MESSAGES", "Recent TSETMC messages, cached for speed."),
        ("IMPORTANT", "Run once near/after market close too so today's daily bar becomes as final as possible."),
        ("V4", "Do not run V4 during every market check. Keep it only as baseline/backup or when rebuilding local DB."),
    ]

    for i, (a, b) in enumerate(rows, 1):
        ws.cell(i, 1, a)
        ws.cell(i, 2, b)

    ws["A1"].font = Font(bold=True, size=13)
    ws.column_dimensions["A"].width = 23
    ws.column_dimensions["B"].width = 105


def apply_summary_formats(ws):
    headers = {
        ws.cell(1, c).value: c
        for c in range(1, ws.max_column + 1)
    }

    fmt_cols = [
        "LastChangePct",
        "ClosingChangePct",
        "LiveValue_BnToman",
        "VolumeRatio20_Live",
        "VolumeRatio60_Live",
        "RealNet_BnToman",
        "BuyerPower_Volume",
        "RSI14",
        "MACD",
        "MACD_Signal",
        "MACD_Hist",
        "PV_CoveragePct",
    ]

    for h in fmt_cols:
        c = headers.get(h)
        if c:
            for r in range(2, ws.max_row + 1):
                ws.cell(r, c).number_format = "0.00"


def build_output(conn, live_data, output_path, market_indices=None, index_history=None):
    wb = Workbook()
    wb.remove(wb.active)

    write_readme(wb)

    summaries = []
    all_daily = []
    all_monthly = []
    all_pv = []
    all_quality = []
    all_clients = []
    all_best = []
    all_holders = []
    all_codal = []
    all_messages = []

    for live in live_data:
        symbol = live["symbol"]

        summaries.append(make_summary(conn, live))

        if EXPORT_HISTORY_SHEETS:
            enriched = enrich_history(get_daily_rows(conn, symbol))
            all_daily.extend(compact_daily_rows(enriched, symbol, DAILY_CONTEXT_DAYS))
            all_monthly.extend(monthly_history(enriched, symbol))

        all_pv.extend(live.get("pv", []))
        all_quality.append(live.get("pv_quality", {}))

        client = dict(live.get("client") or {})
        client["Symbol"] = symbol
        all_clients.append(client)

        all_best.extend(live.get("best", []))
        all_holders.extend(live.get("holders", []))
        all_codal.extend(live.get("codal", []))
        all_messages.extend(live.get("messages", []))

    ws = write_sheet(wb, "SUMMARY", summaries)
    apply_summary_formats(ws)

    ws_idx = write_sheet(wb, "MARKET_INDICES", market_indices or [], rtl=True)
    idx_headers = {ws_idx.cell(1, c).value: c for c in range(1, ws_idx.max_column + 1)}
    c = idx_headers.get("ChangePct")
    if c:
        for r in range(2, ws_idx.max_row + 1):
            ws_idx.cell(r, c).number_format = "0.00"
    if EXPORT_HISTORY_SHEETS:
        write_sheet(wb, "INDEX_HISTORY_260D", [r for label in INDEX_TARGETS for r in [x for x in (index_history or []) if x.get("Index")==label][-INDEX_CONTEXT_DAYS:]], rtl=True)

    write_sheet(wb, "PV_5M_TODAY", all_pv)
    write_sheet(wb, "PV_QUALITY", all_quality)
    if EXPORT_HISTORY_SHEETS:
        write_sheet(wb, "DAILY_260D", all_daily)
        write_sheet(wb, "MONTHLY_ALL", all_monthly)

    market_dates = [to_int((x.get("current") or {}).get("dEven"), 0) for x in live_data]
    market_dates = [d for d in market_dates if d]
    client_intraday = get_client_intraday_rows(conn, max(market_dates) if market_dates else None)
    write_sheet(wb, "CLIENT_INTRADAY", client_intraday)

    best_intraday = get_best_limits_intraday_rows(conn, max(market_dates) if market_dates else None)
    write_sheet(wb, "BEST_LIMITS_INTRADAY", best_intraday)

    write_sheet(wb, "CLIENT_CURRENT", all_clients)
    write_sheet(wb, "BEST_LIMITS", all_best)
    write_sheet(wb, "HOLDERS", all_holders, rtl=True)
    write_sheet(wb, "CODAL", all_codal, rtl=True)
    write_sheet(wb, "MESSAGES", all_messages, rtl=True)

    history_export(conn, wb, live_data, index_history)
    write_sheet(wb, "API_STATUS", api_status_list())

    temporary = Path(output_path).with_name("." + Path(output_path).name + ".tmp.xlsx")
    try:
        wb.save(temporary)
        os.replace(temporary, output_path)
    finally:
        temporary.unlink(missing_ok=True)


# ============================================================
# MAIN
# ============================================================

def tehran_now():
    return datetime.now(TEHRAN_TZ)


def hhmmss(dt):
    return dt.hour * 10000 + dt.minute * 100 + dt.second


def telegram_session():
    s = requests.Session()
    s.trust_env = False  # Never send Telegram traffic through the public TSETMC proxy.
    return s


def _telegram_fit(text, limit=4000):
    """Telegram refuses messages above 4096 characters; cut at a line boundary instead of failing forever."""
    text = str(text)
    if len(text) <= limit:
        return text
    cut = text[:limit]
    if "\n" in cut:
        cut = cut[:cut.rfind("\n")]
    return cut + "\n…"


def telegram_send_message(text, chat_id=None, parse_mode=None, silent=False, buttons=None):
    """Send one message.  Same True/False result as before, plus: no link preview, one retry after a
    429 (flood wait), and automatic fallbacks if Telegram rejects the HTML (collapsible quote ->
    plain quote -> plain text) so one formatting problem can never block the alert queue."""
    target = str(chat_id or TELEGRAM_CHAT_ID).strip()
    if not TELEGRAM_BOT_TOKEN or not target:
        return False
    body = _telegram_fit(text)
    variants = [body]
    if parse_mode == "HTML":
        if "<blockquote expandable>" in body:
            variants.append(body.replace("<blockquote expandable>", "<blockquote>"))
        variants.append(None)                       # last resort: plain text without tags
    s = telegram_session()
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage"
    for index, variant in enumerate(variants):
        mode = parse_mode
        if variant is None:
            variant, mode = html.unescape(re.sub(r"<[^>]+>", "", body)), None
        payload = {"chat_id": target, "text": variant,
                   "link_preview_options": json.dumps({"is_disabled": True})}
        if mode:
            payload["parse_mode"] = mode
        if silent:
            payload["disable_notification"] = "true"
        if buttons:
            payload["reply_markup"] = json.dumps({"inline_keyboard": buttons})
        response = None
        for attempt in range(2):
            try:
                response = s.post(url, data=payload, timeout=30)
            except Exception as e:
                print(f"Telegram message failed: {type(e).__name__}")
                return False
            if response.status_code == 429 and attempt == 0:
                try:
                    wait = int(response.json().get("parameters", {}).get("retry_after", 3))
                except Exception:
                    wait = 3
                time.sleep(min(max(wait, 1), 10))
                continue
            break
        try:
            if response.status_code == 200 and response.json().get("ok") is True:
                return True
        except Exception:
            pass
        if response.status_code == 400 and index < len(variants) - 1:
            continue                                  # formatting problem: try the simpler variant
        print(f"Telegram message failed for {target}: HTTP {response.status_code}")
        return False
    return False


def telegram_send_document(path, caption="", chat_id=None):
    target = str(chat_id or TELEGRAM_CHAT_ID).strip()
    if not TELEGRAM_BOT_TOKEN or not target or not Path(path).exists():
        return False
    try:
        s = telegram_session()
        with open(path, "rb") as f:
            r = s.post(
                f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendDocument",
                data={"chat_id": target, "caption": caption},
                files={"document": f},
                timeout=120,
            )
        r.raise_for_status()
        return bool(r.json().get("ok"))
    except Exception as e:
        print(f"Telegram document failed: {type(e).__name__}")
        return False


def telegram_broadcast_message(text, parse_mode=None):
    """Send intraday market alerts to the channel (private chat only if no channel is configured)."""
    ok = False
    for target in market_targets():
        ok = telegram_send_message(text, chat_id=target, parse_mode=parse_mode) or ok
    return ok


def telegram_get_updates(offset=None):
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        return [], offset
    try:
        s = telegram_session()
        params = {"timeout": 0}
        if offset is not None:
            params["offset"] = offset
        r = s.get(
            f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/getUpdates",
            params=params,
            timeout=20,
        )
        r.raise_for_status()
        result = r.json().get("result", [])
        next_offset = offset
        if result:
            next_offset = max(x.get("update_id", 0) for x in result) + 1
        return result, next_offset
    except Exception as e:
        print("Telegram getUpdates failed:", type(e).__name__, getattr(getattr(e, "response", None), "status_code", ""))
        return [], offset



def build_status_text(conn, live_data):
    lines = ["📊 TSETMC — وضعیت لحظه‌ای"]
    by_symbol = {live.get("symbol"): live for live in (live_data or [])}
    lines.append(f"نمادهای دریافت‌شده: {len(set(by_symbol) & set(SYMBOLS))} از {len(SYMBOLS)}")
    for symbol in SYMBOLS:
        live = by_symbol.get(symbol)
        if live is None:
            lines.extend(["", f"⚠️ {symbol_tag(symbol)}: داده در آخرین چرخه موجود نیست؛ لاگ Fast/Heavy بررسی شود."])
            continue
        try:
            s = make_summary(conn, live)
        except Exception as exc:
            lines.extend(["", f"⚠️ {symbol_tag(symbol)}: خطای ساخت خلاصه ({type(exc).__name__})"])
            continue
        last_price = to_float(s.get("LastPrice"), 0)
        close_price = to_float(s.get("ClosingPrice"), 0)
        last_pct = to_float(s.get("LastChangePct"), 0)
        close_pct = to_float(s.get("ClosingChangePct"), 0)
        volume = to_float(s.get("LiveVolume"), 0)
        vr20 = s.get("VolumeRatio20_Live")
        real_net = to_float(s.get("RealNetVolume"), 0)

        lines.append("")
        lines.append(f"▪️ {symbol_tag(symbol)}")
        lines.append(f"آخرین: {fmt_price_pct(last_price, pct=last_pct)} {pct_emoji(last_pct)}")
        lines.append(f"پایانی: {fmt_price_pct(close_price, pct=close_pct)} {pct_emoji(close_pct)}")
        date_value = to_int(live.get("current", {}).get("dEven"), 0)
        if date_value != int(tehran_now().strftime("%Y%m%d")):
            lines.append(f"⚠️ تاریخ داده: {date_value or 'نامشخص'}؛ داده امروز تأیید نشده")
        sessions = to_int(s.get("AvgVol20_Sessions"), 0)
        if s.get("LiveVolume") is None:
            lines.append("آمار حقیقی/حقوقی معتبر موجود نیست.")
            continue
        vr_txt = f"{to_float(vr20,0):.2f}×" if vr20 is not None else "-"
        basis = f"میانگین {sessions} جلسه" + (" (سابقه محدود)" if sessions < 20 else "")
        lines.append(f"حجم کل: {fmt_compact_num(volume)} | {vr_txt} {basis}")
        if real_net:
            lines.append(f"خالص حقیقی: {fmt_compact_num(real_net)} {'🟢' if real_net>0 else '🔴'}")
        legal_buy = to_float(s.get("LegalBuyVolume"), 0)
        legal_sell = to_float(s.get("LegalSellVolume"), 0)
        legal_net = to_float(s.get("LegalNetVolume"), 0)
        legal_parts = [f"{side} {alert_shares(amount)}"
                       for side, amount in (("خرید", legal_buy), ("فروش", legal_sell)) if amount > 0]
        if legal_net:
            legal_side = "خالص خرید" if legal_net > 0 else "خالص فروش"
            legal_value = alert_money(estimate_trade_value_toman(abs(legal_net), last_price))
            legal_parts.append(f"{legal_side} {alert_shares(abs(legal_net))} ≈ {legal_value}")
        if legal_parts:
            lines.append("حقوقی: " + " | ".join(legal_parts))

        buy_count = to_float(s.get("RealBuyCount"), 0)
        sell_count = to_float(s.get("RealSellCount"), 0)
        buy_vol = to_float(s.get("RealBuyVolume"), 0)
        sell_vol = to_float(s.get("RealSellVolume"), 0)

        avg_buy_shares = safe_div(buy_vol, buy_count)
        avg_sell_shares = safe_div(sell_vol, sell_count)
        avg_buy_toman = estimate_trade_value_toman(avg_buy_shares or 0, last_price)
        avg_sell_toman = estimate_trade_value_toman(avg_sell_shares or 0, last_price)

        if buy_count > 0 or sell_count > 0:
            lines.append(
                f"سرانه حقیقی: خرید {fmt_toman(avg_buy_toman)} | فروش {fmt_toman(avg_sell_toman)} تومان"
            )
            if avg_buy_toman > 0 and avg_sell_toman > 0:
                if avg_buy_toman >= avg_sell_toman:
                    lines.append(f"برتری سرانه: خریدار {avg_buy_toman/avg_sell_toman:.2f}× 🟢")
                else:
                    lines.append(f"برتری سرانه: فروشنده {avg_sell_toman/avg_buy_toman:.2f}× 🔴")

        # Only surface exceptional quick-decision context.
        gap = last_pct - close_pct
        if abs(gap) >= 1.0:
            direction = "آخرین بالاتر از پایانی" if gap > 0 else "آخرین پایین‌تر از پایانی"
            lines.append(f"⚠️ {direction}: {gap:+.2f} واحد درصد")
        if vr20 is not None and to_float(vr20,0) >= 2.0:
            lines.append(f"🔥 حجم غیرعادی: {to_float(vr20,0):.2f}× {basis}")

    return "\n".join(lines)


def split_telegram_text(text, max_units=3500):
    """Split at paragraph/line boundaries within Telegram's UTF-16 text budget."""
    def units(value):
        return len(value.encode("utf-16-le")) // 2

    chunks = []
    current = ""
    for paragraph in str(text).strip().split("\n\n"):
        candidate = current + ("\n\n" if current else "") + paragraph
        if units(candidate) <= max_units:
            current = candidate
            continue
        if current:
            chunks.append(current)
            current = ""
        if units(paragraph) <= max_units:
            current = paragraph
            continue
        for line in paragraph.splitlines():
            candidate = current + ("\n" if current else "") + line
            if units(candidate) <= max_units:
                current = candidate
                continue
            if current:
                chunks.append(current)
                current = ""
            for char in line:
                if units(current + char) > max_units:
                    chunks.append(current)
                    current = ""
                current += char
    if current:
        chunks.append(current)
    return chunks


def eod_client_history(conn, symbol, market_date):
    accepted = conn.execute("""SELECT payload FROM alert_samples
        WHERE symbol=? AND date=? AND kind='client' ORDER BY captured_at""",
                            (symbol, market_date)).fetchall()
    if accepted:
        return [json.loads(row["payload"]) for row in accepted]
    # Compatibility for a pre-upgrade database. Raw legacy data is never used for live alert baselines.
    rows = conn.execute("""SELECT * FROM client_intraday WHERE symbol=? AND date=? AND volume>0
        ORDER BY captured_at""", (symbol, market_date)).fetchall()
    result = []
    for row in map(dict, rows):
        if any(row.get(k) is None or not math.isfinite(row[k]) or row[k] < 0 for k in CLIENT_FIELDS):
            continue
        total = row["real_buy_volume"]+row["legal_buy_volume"]
        if total <= 0 or total != row["real_sell_volume"]+row["legal_sell_volume"]:
            continue
        if result and any(row[k] < result[-1][k] for k in CLIENT_FIELDS):
            continue
        row.update(ready=True, classified_volume=total, epoch=0)
        result.append(row)
    return result


def eod_bp_history_line(rows, final_bp):
    """Use only actual same-day samples; never synthesize missing morning BP."""
    readings = []
    for row in rows:
        bp = real_buyer_power(
            row.get("real_buy_volume"), row.get("real_sell_volume"),
            row.get("real_buy_count"), row.get("real_sell_count"),
        )
        seconds = _hms_to_seconds(row.get("captured_at"))
        if bp is not None and seconds is not None:
            readings.append((seconds, row["captured_at"], bp))
    if final_bp is None:
        return "قدرت خریدار امروز: نامشخص"
    if not readings:
        return "قدرت خریدار در پایان: " + alert_ltr(f"{final_bp:.2f}")
    if len(readings) == 1:
        return "قدرت خریدار در پایان: " + alert_ltr(f"{final_bp:.2f}")

    selected = [readings[0]]
    # A representative middle reading and a late reading show the day's shape
    # without pretending that missing hourly checkpoints were observed.
    span = readings[-1][0]-readings[0][0]
    if span >= 1800:
        for target in ((readings[0][0]+readings[-1][0])/2, readings[-1][0]-900):
            closest = min(readings, key=lambda item: abs(item[0]-target))
            if closest not in selected and closest[0] < readings[-1][0]-120:
                selected.append(closest)
    selected.sort(key=lambda item: item[0])
    points = [alert_ltr(f"{clock[:5]} ({bp:.2f})") for _, clock, bp in selected]
    points.append("پایان " + alert_ltr(f"{final_bp:.2f}"))
    return "قدرت خریدار امروز: " + "، ".join(points)


def eod_late_reference(rows):
    if len(rows) < 2:
        return None
    last_sec = _hms_to_seconds(rows[-1].get("captured_at"))
    if last_sec is None:
        return None
    candidates = [r for r in rows if _hms_to_seconds(r.get("captured_at")) is not None]
    if not candidates:
        return None
    reference = min(candidates, key=lambda r: abs(_hms_to_seconds(r["captured_at"])-(last_sec-900)))
    return reference if last_sec-_hms_to_seconds(reference["captured_at"]) >= 180 else None


def book_volume_at_price(book, price, side):
    price_key, volume_key = ("pMeDem", "qTitMeDem") if side == "buy" else ("pMeOf", "qTitMeOf")
    return sum(max(0, to_float(row.get(volume_key), row.get(f"{side}_volume", 0)))
               for row in book if to_float(row.get(price_key), row.get(f"{side}_price", 0)) == price)


def eod_previous_low_offer(conn, symbol, day):
    """Use the previous traded session's closing book when it was recorded locally."""
    prior = conn.execute("""SELECT * FROM daily WHERE symbol=? AND date<? AND volume>0
        ORDER BY date DESC LIMIT 1""", (symbol, day)).fetchone()
    if not prior or not prior["finalized"] or prior["last_price"] != prior["price_min"]:
        return 0
    price = prior["last_price"]
    if price <= 0 or prior["price_yesterday"] <= 0 or pct_change(price, prior["price_yesterday"]) > -2:
        return 0
    rows = conn.execute("""SELECT * FROM best_limits_intraday WHERE symbol=? AND date=?
        AND captured_at=(SELECT MAX(captured_at) FROM best_limits_intraday
            WHERE symbol=? AND date=? AND captured_at>='12:25:00')""",
                        (symbol, prior["date"], symbol, prior["date"])).fetchall()
    offered = book_volume_at_price(map(dict, rows), price, "sell")
    if offered >= max(ALERT_MIN_SHARES, 0.10 * prior["volume"]):
        return offered
    return 0


def eod_headline(conn, symbol, day, summary, rows, book, bp):
    last = summary["LastPrice"]
    high, low, yesterday = (to_float(summary.get(key), 0) for key in ("High", "Low", "Yesterday"))
    volume = summary["LiveVolume"]
    ratio = to_float(summary.get("VolumeRatio20_Live"), 0)
    day_pct = summary["LastChangePct"]
    minimum_order = max(ALERT_MIN_SHARES, 0.10 * volume)
    buy_at_high = book_volume_at_price(book, high, "buy") if last == high else 0
    sell_at_low = book_volume_at_price(book, low, "sell") if last == low else 0
    details = []
    if buy_at_high:
        details.append("سفارش خرید در سقف: " + alert_shares(buy_at_high))
    if sell_at_low:
        details.append("سفارش فروش در کف: " + alert_shares(sell_at_low))

    if (yesterday > 0 and 0 < low <= 0.99 * yesterday and high > low
            and last >= 1.01 * yesterday and last >= 0.998 * high):
        details.insert(0, "کف روز: " + alert_ltr(fmt_price_pct(low, yesterday)))
        if 0 < ratio <= 0.60:
            return "برگشت از کف با حجم کمتر از معمول", details
        return ("برگشت از کف تا سقف روز" if last == high else "برگشت از کف تا نزدیکی سقف روز"), details
    if buy_at_high >= max(minimum_order, 0.25 * volume) and day_pct >= 2:
        prior_offer = eod_previous_low_offer(conn, symbol, day)
        if prior_offer:
            details.insert(0, "عرضه در کف جلسهٔ قبل: " + alert_shares(prior_offer))
            return "از عرضه در کف جلسهٔ قبل تا تقاضا در سقف", details
        return "سفارش خرید پرحجم در سقف", details
    has_offer = any(0 < to_float(row.get("pMeOf"), 0) <= high
                    and to_float(row.get("qTitMeOf"), 0) > 0 for row in book)
    bounds = allowed_price_bounds(conn, summary.get("InsCode"), day)
    if (bounds and abs(high - bounds[1]) < 0.5 and yesterday > 0
            and high >= 1.02 * yesterday and last <= 0.99 * high and has_offer):
        prior_queue = conn.execute("""SELECT 1 FROM best_limits_intraday WHERE symbol=? AND date=?
            AND captured_at>='09:00:00' GROUP BY captured_at
            HAVING MAX(sell_volume)=0 AND SUM(CASE WHEN buy_price=? THEN buy_volume ELSE 0 END)>=?
            LIMIT 1""", (symbol, day, high, minimum_order)).fetchone()
        if prior_queue:
            details.insert(0, "سقف روز: " + alert_ltr(fmt_price_pct(high, yesterday)))
            return "صف خرید باز شد و قیمت از سقف عقب نشست", details
    if sell_at_low >= minimum_order and day_pct <= -2:
        return "عرضه پرحجم در کف روز", details
    if ratio >= 2:
        return "حجم معاملات بالاتر از معمول", details
    if ratio and ratio <= 0.60 and day_pct >= 1:
        return "رشد قیمت با حجم کمتر از معمول", details
    if rows and bp is not None:
        first = rows[0]
        first_bp = real_buyer_power(first["real_buy_volume"], first["real_sell_volume"],
                                    first["real_buy_count"], first["real_sell_count"])
        if first_bp and bp >= 1.20 and bp >= 1.25 * first_bp:
            return "تقویت قدرت خریدار در طول روز", details
        if first_bp and bp <= 0.85 and bp <= 0.80 * first_bp:
            return "افت قدرت خریدار در طول روز", details
    if bp is not None and bp <= 0.85:
        return "سرانه فروش بالاتر از خرید", details
    if bp is not None and bp >= 1.20:
        return "سرانه خرید بالاتر از فروش", details
    if day_pct > 0 and last == high:
        return "پایان معاملات در سقف روز", details
    return "مرور معاملات روز", details


def build_channel_eod_messages(conn, live_data, report_complete=True):
    """Factual Persian close commentary from collected prices, flows, BP and book.

    This intentionally does not send a workbook or reproduce the operational
    /status message. It interprets observed data without inventing news or BP
    history missing after a restart.
    """
    now = tehran_now()
    date_value = int(now.strftime("%Y%m%d"))
    title = "📊 جمع‌بندی پایان بازار" if report_complete else "📊 جمع‌بندی پایان بازار — آخرین داده موجود"
    header = [title, "تاریخ: " + alert_ltr(jalali_date(now))]
    try:
        indices = json.loads(meta_get(conn, f"market_indices:{date_value}", "[]"))
    except (ValueError, TypeError):
        indices = []
    for row in indices:
        if row.get("Status") == "OK" and row.get("ChangePct") is not None:
            index_pct = alert_ltr("{:+.2f}%".format(to_float(row["ChangePct"], 0)))
            header.append(f"{row.get('Index')}: {index_pct}")

    by_symbol = {live.get("symbol"): live for live in live_data or [] if live.get("symbol")}
    sections = ["\n".join(header)]
    for symbol in SYMBOLS:
        live = by_symbol.get(symbol)
        if not live:
            sections.append(f"▪️ {symbol_tag(symbol)}: داده پایان بازار دریافت نشد.")
            continue
        try:
            summary = make_summary(conn, live)
            current = live.get("current") or {}
            day = to_int(current.get("dEven"), 0)
            volume = to_float(summary.get("LiveVolume"), 0)
            if day != date_value:
                sections.append(f"▪️ {symbol_tag(symbol)}: داده تازه امروز موجود نیست.")
                continue
            if to_float(summary.get("OfficialVolume"), 0) <= 0:
                sections.append(f"▪️ {symbol_tag(symbol)}: امروز معامله‌ای ثبت نشد.")
                continue
            last = to_float(summary.get("LastPrice"), 0)
            close = to_float(summary.get("ClosingPrice"), 0)
            if last <= 0:
                sections.append(f"▪️ {symbol_tag(symbol)}: قیمت پایان بازار دریافت نشد.")
                continue
            day_pct = to_float(summary.get("LastChangePct"), 0)
            if summary.get("LiveVolume") is None:
                sections.append(f"{pct_emoji(day_pct)} {symbol_tag(symbol)}\nآخرین: " + alert_ltr(fmt_price_pct(last, pct=day_pct)))
                continue
            bp = real_buyer_power(
                summary.get("RealBuyVolume"), summary.get("RealSellVolume"),
                summary.get("RealBuyCount"), summary.get("RealSellCount"),
            )
            rows = eod_client_history(conn, symbol, day)
            book = [row for row in (live.get("best") or []) if isinstance(row, dict)]
            headline, details = eod_headline(conn, symbol, day, summary, rows, book, bp)
            lines = [f"{pct_emoji(day_pct)} {symbol_tag(symbol)} — {headline}"]
            lines.append("آخرین: " + alert_ltr(fmt_price_pct(last, pct=day_pct)))
            if close > 0 and close != last:
                lines.append("پایانی: " + alert_ltr(fmt_price_pct(close, pct=summary.get("ClosingChangePct"))))

            ratio = summary.get("VolumeRatio20_Live")
            activity = "حجم کل: " + alert_shares(volume)
            if ratio is not None:
                activity += "؛ " + alert_ltr(f"{ratio:.2f}") + " برابر میانگین ۲۰روزه"
            lines.extend((activity, eod_bp_history_line(rows, bp)))

            real_net = to_float(summary.get("RealNetVolume"), 0)
            if real_net:
                side = "ورود خالص حقیقی" if real_net > 0 else "خروج خالص حقیقی"
                value = alert_money(estimate_trade_value_toman(abs(real_net), last))
                lines.append(f"{side}: {alert_shares(abs(real_net))} ≈ {value}")
            legal_net = to_float(summary.get("LegalNetVolume"), 0)
            if legal_net:
                side = "خریدار" if legal_net > 0 else "فروشنده"
                lines.append(f"حقوقی‌ها {side} خالص روز بودند.")

            reference = eod_late_reference(rows)
            if reference and all(rows[-1].get(key) == summary.get(column) for key, column in (
                ("real_buy_volume", "RealBuyVolume"), ("real_sell_volume", "RealSellVolume")
            )):
                late = client_interval(rows[-1], reference)
                if late:
                    late_net = late["real_buy_volume"] - late["real_sell_volume"]
                    if late_net != real_net and abs(late_net) >= max(ALERT_MIN_SHARES, 0.05 * volume):
                        side = "خرید" if late_net > 0 else "فروش"
                        clock = alert_ltr(reference["captured_at"][:5])
                        details.append(f"خالص {side} حقیقی از {clock}: {alert_shares(abs(late_net))}")

            lines.extend(details)
            sections.append("\n".join(lines))
        except Exception as exc:
            print(f"EOD commentary unavailable for {symbol_tag(symbol)}: {exc}")
            sections.append(f"▪️ {symbol_tag(symbol)}: داده کافی برای جمع‌بندی موجود نیست.")
    # One complete, independently forwardable message per symbol, in SYMBOLS order.
    messages = [html.escape(sections[0])]
    date_line = "📅 " + alert_ltr(jalali_date(now))
    for section in sections[1:]:
        first, sep, rest = section.partition("\n")
        detail_lines = rest.splitlines() if sep else []
        price_lines = [line for line in detail_lines if line.startswith(("آخرین:", "پایانی:", "حجم کل:"))]
        other_lines = [line for line in detail_lines if line not in price_lines]
        blocks = [f"<b>{html.escape(first)}</b>\n{date_line}"]
        if price_lines:
            blocks.append("━━━━━━━━━━━━━━\n📊 <b>قیمت و حجم معاملات</b>\n\n" +
                          "\n".join(_decorate_alert_line(line) for line in price_lines))
        if other_lines:
            blocks.append("━━━━━━━━━━━━━━\n🔍 <b>قدرت خریدار، جریان پول و نکات مهم</b>\n\n" +
                          "\n".join(_decorate_alert_line(line) for line in other_lines))
        blocks.append("━━━━━━━━━━━━━━\n📌 قیمت‌ها ریال؛ ارزش‌ها برآورد با قیمت آخر.\n"
                      "📡 <b>نبض تابلو | هشدار بورس</b>\n@NabzTablo")
        messages.append("\n\n".join(blocks))
    return messages


def build_channel_eod_text(conn, live_data, report_complete=True):
    """Compatibility for local/private previews; channel delivery uses individual messages."""
    return "\n\n".join(build_channel_eod_messages(conn, live_data, report_complete))


def deliver_end_of_day_reports(conn, live_data, report_path=None, report_complete=True):
    """Private Excel/status; channel receives analytical text only, including fallback."""
    private_id = str(TELEGRAM_CHAT_ID or "").strip()
    channel_id = str(TELEGRAM_CHANNEL_ID or "").strip()
    result = {"private_document": False, "private_status": False, "channel_analysis": False}
    # Never leak private reports into a channel if the two secrets were mixed up.
    private_ok = private_id and not private_id.startswith(("-", "@")) and private_id != channel_id
    if private_ok:
        if report_path and Path(report_path).exists():
            caption = "گزارش نهایی بازار امروز" if report_complete else "آخرین گزارش کامل موجود امروز"
            result["private_document"] = telegram_send_document(report_path, caption, chat_id=private_id)
        try:
            status = build_status_text(conn, live_data)
            outcomes = [telegram_send_message(part, chat_id=private_id) for part in split_telegram_text(status)]
            result["private_status"] = bool(outcomes) and all(outcomes)
        except Exception as exc:
            print("Private final status failed:", exc)
    elif private_id:
        print("Private final reports skipped: configure a separate private TELEGRAM_CHAT_ID.")

    if channel_id:
        try:
            messages = build_channel_eod_messages(conn, live_data, report_complete=report_complete)
            day = int(tehran_now().strftime("%Y%m%d"))
            outcomes = []
            for index, message in enumerate(messages):
                symbol = SYMBOLS[index-1] if 0 < index <= len(SYMBOLS) else "MARKET"
                for part in split_telegram_text(message):
                    durable = MarketAlert(part, {"symbol": symbol, "date": day,
                                                 "flow": [], "kind": "eod"})
                    outcomes.append(deliver_market_alert(conn, durable))
            result["channel_analysis"] = bool(outcomes) and all(outcomes)
        except Exception as exc:
            print("Channel end-of-day analysis failed:", exc)
    return result


def collect_fast_symbol(conn, symbol):
    """Lightweight snapshot: price + client type + best limits only."""
    inscode = resolve_inscode(conn, symbol)

    p = api_get(
        f"ClosingPrice/GetClosingPriceInfo/{inscode}",
        symbol,
        "FAST_ClosingPriceInfo",
        allow_fail=False,
    )
    current = unwrap_dict(p, ("closingPriceInfo",))
    price_received_at = received_clock()

    refresh_share_context(conn, symbol, inscode, current)

    market_date = to_int(
        current.get("dEven"),
        to_int(tehran_now().strftime("%Y%m%d"), 0),
    )
    current_volume = to_float(current.get("qTotTran5J"), 0)
    current_close = to_float(current.get("pClosing"), 0)
    final_last_date = to_int(current.get("finalLastDate"), 0)
    is_final = market_date > 0 and final_last_date == market_date

    if current_volume > 0 and current_close > 0 and market_date == int(tehran_now().strftime("%Y%m%d")):
        upsert_daily(conn, symbol, inscode, current, finalized=is_final)

    client = {}
    client_received_at = None
    if FETCH_CLIENT_TYPE:
        p = api_get(
            f"ClientType/GetClientType/{inscode}/1/0",
            symbol,
            "FAST_ClientTypeCurrent",
        )
        client = unwrap_dict(p, ("clientType",))
        client_received_at = received_clock()

    best = []
    book_received_at = None
    if FETCH_BEST_LIMITS:
        p = api_get(
            f"BestLimits/{inscode}",
            symbol,
            "FAST_BestLimitsCurrent",
        )
        best = unwrap_list(p, ("bestLimits",))
        book_received_at = received_clock()
        for r in best:
            if isinstance(r, dict):
                r["Symbol"] = symbol

    return {
        "symbol": symbol,
        "capture_source": "fast",
        "price_received_at": price_received_at,
        "client_received_at": client_received_at,
        "book_received_at": book_received_at,
        "inscode": inscode,
        "current": current,
        "client": client,
        "best": best,
        "holders": [],
        "codal": [],
        "messages": [],
        "pv": [],
        "pv_quality": {"Symbol": symbol, "Date": market_date, "Status": "FAST_ONLY"},
    }


def run_fast_snapshot(conn):
    """Collect only the fast-changing fields. Designed for ~30-second cadence."""
    reset_api_status()
    started = time.time()
    live_data = []
    retry_market_outbox(conn)

    for symbol in SYMBOLS:
        if SERVICE_STOP.is_set(): break
        try:
            live = collect_fast_symbol(conn, symbol)
            live_data.append(live)
            captured_at = live.get("client_received_at") or received_clock()

            # Compare against the previous 30-second snapshot before persisting the current one.
            for alert_text in detect_fast_alerts(conn, live, captured_at):
                if not isinstance(alert_text, MarketAlert):
                    alert_text = MarketAlert(str(alert_text), {
                        "symbol": symbol, "date": to_int(live["current"].get("dEven"), 0),
                        "flow": [], "kind": "book",
                    })
                deliver_market_alert(conn, alert_text)

            save_client_intraday(conn, live, captured_at=captured_at)
            save_project_live_client(conn, live)
            save_best_limits_intraday(conn, live)
        except Exception as e:
            print(f"FAST {symbol} failed: {e}")
            api_status_list().append({
                "Symbol": symbol,
                "Endpoint": "FAST_SYMBOL_TOTAL",
                "Status": "FAILED",
                "HTTP": "",
                "Attempts": "",
                "Seconds": "",
                "Error": str(e),
            })

    print(f"Fast snapshot complete in {time.time()-started:.1f}s ({len(live_data)}/{len(SYMBOLS)} symbols)")
    return live_data


def run_once(conn, output_path=None):
    reset_api_status()
    start = time.time()
    now = tehran_now()
    stamp = now.strftime("%Y%m%d_%H%M%S")
    if output_path is None:
        output_path = APP_DIR / f"TSETMC_LIVE_{stamp}.xlsx"

    live_data = []

    for symbol in SYMBOLS:
        if SERVICE_STOP.is_set(): raise RuntimeError("Service stopping; preserving previous complete report")
        print(f"Fetching {symbol} ...")
        try:
            live = collect_live_symbol(conn, symbol)
            live_data.append(live)
            save_client_intraday(conn, live)
            save_project_live_client(conn, live)
            save_best_limits_intraday(conn, live)
        except Exception as e:
            print(f"  FAILED: {e}")
            api_status_list().append({
                "Symbol": symbol, "Endpoint": "SYMBOL_TOTAL", "Status": "FAILED",
                "HTTP": "", "Attempts": "", "Seconds": "", "Error": str(e),
            })

    if not live_data:
        raise RuntimeError("No live symbol data collected.")

    if SERVICE_STOP.is_set(): raise RuntimeError("Service stopping; preserving previous complete report")
    print("Fetching market indices ...")
    try:
        market_indices, index_history = collect_market_indices(conn)
    except Exception as e:
        print(f"  INDEX FAILED: {e}")
        api_status_list().append({
            "Symbol": "MARKET", "Endpoint": "INDEX_TOTAL", "Status": "FAILED",
            "HTTP": "", "Attempts": "", "Seconds": "", "Error": str(e),
        })
        market_indices, index_history = [], []

    if any(row.get("Status") == "OK" for row in market_indices):
        try:
            meta_set(conn, f"market_indices:{int(now.strftime('%Y%m%d'))}",
                     json.dumps(market_indices, ensure_ascii=False))
        except Exception as exc:
            print("Market index summary cache failed:", exc)

    build_output(
        conn, live_data, output_path,
        market_indices=market_indices,
        index_history=index_history,
    )
    print(f"Snapshot complete in {time.time()-start:.1f}s -> {output_path.name}")
    return Path(output_path), live_data


# ============================================================
# PRIVATE SUBSCRIBERS / OWNER MESSAGES (no change to channel HTML)
# ============================================================

BOT_ALERT_CATEGORIES = {
    "real_buy": "🟢 خرید سنگین حقیقی",
    "real_sell": "🔴 فروش سنگین حقیقی",
    "legal": "🏦 خریدوفروش حقوقی",
    "queue": "📊 تشکیل، بازشدن و تغییر صف",
    "order": "📘 تغییر سفارش‌های بزرگ",
    "bearish": "📉 ریزش و مومنتوم منفی",
    "volume": "📦 حجم غیرعادی",
    "eod": "📋 گزارش پایان بازار",
}


def bot_api(method, params=None, timeout=20):
    """Simple Bot API helper for *private* controls; market formatting remains untouched."""
    if not TELEGRAM_BOT_TOKEN:
        return None
    try:
        response = telegram_session().post(
            f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/{method}",
            data=params or {}, timeout=timeout)
        payload = response.json()
        return payload if response.status_code == 200 and payload.get("ok") else None
    except Exception as exc:
        print(f"Private Telegram {method} failed: {type(exc).__name__}")
        return None


def bot_send(chat_id, text, buttons=None, parse_mode=None):
    payload = {"chat_id": str(chat_id), "text": str(text)[:3900],
               "disable_web_page_preview": "true"}
    if parse_mode:
        payload["parse_mode"] = parse_mode
    if buttons is not None:
        payload["reply_markup"] = json.dumps({"inline_keyboard": buttons}, ensure_ascii=False)
    return bot_api("sendMessage", payload)


def bot_present(chat_id, text, buttons=None, edit_message_id=None, parse_mode=None):
    """Update an inline menu in place so each tap does not flood the user's chat."""
    if edit_message_id is not None:
        payload = {"chat_id": str(chat_id), "message_id": int(edit_message_id),
                   "text": str(text)[:3900], "disable_web_page_preview": "true"}
        if parse_mode:
            payload["parse_mode"] = parse_mode
        if buttons is not None:
            payload["reply_markup"] = json.dumps({"inline_keyboard": buttons}, ensure_ascii=False)
        outcome = bot_api("editMessageText", payload)
        if outcome:
            return outcome
        # "message is not modified" is benign; no duplicate message is needed.
        return None
    return bot_send(chat_id, text, buttons, parse_mode)


def bot_user_upsert(conn, actor):
    uid = int(actor.get("id") or 0)
    if uid <= 0 or actor.get("is_bot"):
        return None
    now = time.time()
    new = not conn.execute("SELECT 1 FROM bot_users WHERE user_id=?", (uid,)).fetchone()
    conn.execute("""INSERT INTO bot_users(user_id,username,first_name,created_at,last_seen)
        VALUES(?,?,?,?,?) ON CONFLICT(user_id) DO UPDATE SET
        username=excluded.username,first_name=excluded.first_name,last_seen=excluded.last_seen""",
        (uid, actor.get("username", ""), actor.get("first_name", ""), now, now))
    if new and not bot_is_admin(uid):
        name = actor.get("first_name") or "کاربر"
        username = ("@" + actor["username"]) if actor.get("username") else "بدون نام کاربری"
        conn.execute("INSERT OR IGNORE INTO bot_admin_events_v4(event_key,body) VALUES(?,?)",
                     (f"join:{uid}", f"👤 کاربر جدید نبض تابلو\n{name} | {username}\nشناسه: {uid}\n{jalali_date(tehran_now())} — {tehran_now():%H:%M}"))
    conn.commit()
    return uid


def bot_is_admin(uid):
    return bool(TELEGRAM_CHAT_ID and str(uid) == str(TELEGRAM_CHAT_ID))


def bot_channel_membership(conn, uid, force=False):
    """Return True/False/None. None = API cannot verify; never treat it as membership."""
    if bot_is_admin(uid):
        return True
    if not TELEGRAM_CHANNEL_ID:
        return None
    row = conn.execute("SELECT member_state,member_checked FROM bot_users WHERE user_id=?", (uid,)).fetchone()
    if row and not force and time.time()-row["member_checked"] < 300:
        return {1: True, 0: False}.get(row["member_state"])
    answer = bot_api("getChatMember", {"chat_id": TELEGRAM_CHANNEL_ID, "user_id": uid})
    if not answer:
        return None
    data = answer.get("result") or {}
    status = data.get("status")
    member = (status in ("creator", "administrator", "member") or
              (status == "restricted" and bool(data.get("is_member"))))
    conn.execute("UPDATE bot_users SET member_state=?,member_checked=? WHERE user_id=?",
                 (1 if member else 0, time.time(), uid))
    conn.commit()
    return member


_FA_DIGITS = str.maketrans("0123456789", "۰۱۲۳۴۵۶۷۸۹")

BOT_ALERT_HELP = {
    "real_buy": "خرید درشت از سوی حقیقی‌ها",
    "real_sell": "فروش درشت از سوی حقیقی‌ها",
    "legal": "معاملات حقوقی‌ها",
    "queue": "تشکیل، بازشدن و تغییر صف",
    "order": "کم یا زیاد شدن سفارش‌های بزرگ تابلو",
    "bearish": "ریزش قیمت و فشار فروش",
    "volume": "حجم معاملات بیش از حد معمول",
    "eod": "خلاصه‌ی بازار بعد از بسته‌شدن",
}


def fa_num(value):
    return str(value).translate(_FA_DIGITS)


def bot_user_state(conn, uid):
    """Everything a screen needs about one user, read once."""
    row = conn.execute("SELECT enabled,blocked,daily_limit FROM bot_users WHERE user_id=?", (uid,)).fetchone()
    symbols = [r["symbol"] for r in conn.execute(
        "SELECT symbol FROM bot_user_symbols WHERE user_id=? ORDER BY symbol", (uid,))]
    cats = [r["category"] for r in conn.execute(
        "SELECT category FROM bot_user_categories WHERE user_id=?", (uid,))
        if r["category"] in BOT_ALERT_CATEGORIES]
    return {"active": bool(row and row["enabled"] and not row["blocked"]),
            "blocked": bool(row and row["blocked"]),
            "limit": row["daily_limit"] if row else -1,
            "symbols": symbols, "cats": cats,
            "member": bot_channel_membership(conn, uid)}


def bot_home_buttons(active=None, member=True):
    """Main menu.  active=None keeps the old behaviour for callers that have no user state."""
    buttons = [[{"text": "⚡ شروع سریع", "callback_data": "p:quick"}],
               [{"text": "📈 نمادها", "callback_data": "p:menu:symbols"},
                {"text": "🔔 هشدارها", "callback_data": "p:menu:alerts"}],
               [{"text": "📋 تنظیمات من", "callback_data": "p:menu:settings"}]]
    if active is True:
        buttons[-1].append({"text": "🔕 توقف موقت", "callback_data": "p:pause"})
    elif active is False:
        buttons[-1].append({"text": "🔔 فعال‌سازی", "callback_data": "p:resume"})
    buttons.append([{"text": "📊 نمودار سهم", "callback_data": "p:chart"}])
    buttons.append([{"text": "ℹ️ راهنما", "callback_data": "p:help"},
                    {"text": "✉️ پیام به مدیر", "callback_data": "p:contact"}])
    if TELEGRAM_CHANNEL_USERNAME:
        buttons.append([{"text": "📢 کانال نبض تابلو", "url": f"https://t.me/{TELEGRAM_CHANNEL_USERNAME}"}])
    if member is not True:
        buttons.append([{"text": "✅ بررسی عضویت کانال", "callback_data": "p:member"}])
    return buttons


def bot_welcome(conn, uid, edit_message_id=None, force_check=False, name=None):
    member = bot_channel_membership(conn, uid, force=force_check)
    st = bot_user_state(conn, uid)
    n_sym, n_cat = len(st["symbols"]), len(st["cats"])
    tick = lambda ok: "✅" if ok else "⬜"
    member_line = ("عضویت در کانال" if member is not None else "عضویت در کانال (فعلاً قابل بررسی نیست ⚠️)")
    if member is not True:
        hint = "👈 اول در کانال عضو شوید، بعد «بررسی عضویت کانال» را بزنید."
    elif not n_sym:
        hint = "👈 گام بعد: روی «📈 نمادها» بزنید و نمادهای دلخواهتان را انتخاب کنید."
    elif not n_cat:
        hint = "👈 گام بعد: روی «🔔 هشدارها» بزنید و نوع هشدارها را انتخاب کنید."
    elif not st["active"]:
        hint = "🔕 هشدارهای خصوصی متوقف است؛ «🔔 فعال‌سازی» را بزنید."
    else:
        hint = "🎉 همه‌چیز آماده است؛ هشدارهای انتخابی را همین‌جا خصوصی دریافت می‌کنید."
    greet = f"سلام {html.escape(str(name))} 👋\n" if name else ""
    text = (f"📡 <b>نبض تابلو</b>\n{greet}"
            "هشدارهای بازار را فقط برای نمادها و موضوعاتی که خودتان انتخاب می‌کنید، خصوصی دریافت کنید.\n\n"
            "<b>راه‌اندازی در ۳ قدم</b>\n"
            f"{tick(member is True)} ۱) {member_line}\n"
            f"{tick(n_sym)} ۲) انتخاب نماد ({fa_num(n_sym)} از {fa_num(len(SYMBOLS))})\n"
            f"{tick(n_cat)} ۳) انتخاب هشدار ({fa_num(n_cat)} از {fa_num(len(BOT_ALERT_CATEGORIES))})\n\n"
            f"{hint}\n\n"
            f"ℹ️ هشدارهای عمومی هر {fa_num(len(SYMBOLS))} نماد مثل گذشته در کانال منتشر می‌شوند.")
    bot_present(uid, text, bot_home_buttons(st["active"], member), edit_message_id, "HTML")


def bot_symbols_menu(conn, uid, edit_message_id=None, note=""):
    selected = {r["symbol"] for r in conn.execute(
        "SELECT symbol FROM bot_user_symbols WHERE user_id=?", (uid,))}
    buttons = []
    for offset in range(0, len(SYMBOLS), 3):
        buttons.append([{"text": ("✅ " if symbol in selected else "▫️ ") + symbol,
                         "callback_data": "p:s:" + symbol}
                        for symbol in SYMBOLS[offset:offset+3]])
    buttons += [[{"text": "☑️ انتخاب همه", "callback_data": "p:s:all"},
                 {"text": "🧹 حذف همه", "callback_data": "p:s:none"}],
                [{"text": "🔔 بعدی: هشدارها", "callback_data": "p:menu:alerts"},
                 {"text": "🏠 منوی اصلی", "callback_data": "p:menu:home"}]]
    text = (f"📈 <b>انتخاب نمادها</b> ({fa_num(len(selected))} از {fa_num(len(SYMBOLS))})\n"
            + (f"{note}\n" if note else "")
            + "\nروی هر نماد بزنید تا فعال یا غیرفعال شود؛ تغییرات در بات ثبت می‌شود.\n"
            f"💡 نام نماد (مثلاً «{html.escape(SYMBOLS[0])}») را بنویسید تا سریع اضافه یا حذف شود.")
    bot_present(uid, text, buttons, edit_message_id, "HTML")


def bot_alerts_menu(conn, uid, edit_message_id=None):
    selected = {r["category"] for r in conn.execute(
        "SELECT category FROM bot_user_categories WHERE user_id=?", (uid,))}
    buttons = [[{"text": ("✅ " if cat in selected else "▫️ ") + label,
                "callback_data": "p:t:" + cat}]
               for cat, label in BOT_ALERT_CATEGORIES.items()]
    buttons.append([{"text": "☑️ همه هشدارها", "callback_data": "p:t:all"},
                    {"text": "🧹 حذف همه", "callback_data": "p:t:none"}])
    buttons.append([{"text": "📈 نمادها", "callback_data": "p:menu:symbols"},
                    {"text": "🏠 منوی اصلی", "callback_data": "p:menu:home"}])
    guide = "\n".join(f"• {BOT_ALERT_CATEGORIES[c].split(' ', 1)[0]} {BOT_ALERT_HELP.get(c, '')}"
                      for c in BOT_ALERT_CATEGORIES)
    text = (f"🔔 <b>انتخاب هشدارها</b> ({fa_num(len(selected))} از {fa_num(len(BOT_ALERT_CATEGORIES))})\n"
            "فقط موارد انتخاب‌شده برایتان ارسال می‌شود و هر تغییر در بات ثبت می‌شود.\n\n"
            f"{guide}")
    bot_present(uid, text, buttons, edit_message_id, "HTML")


def bot_settings(conn, uid, edit_message_id=None):
    row = conn.execute("SELECT 1 FROM bot_users WHERE user_id=?", (uid,)).fetchone()
    if not row:
        return
    st = bot_user_state(conn, uid)
    member = st["member"]
    mode = "🔔 فعال" if st["active"] else ("⛔ مسدود" if st["blocked"] else "🔕 متوقف")
    member_desc = "✅ تأیید شده" if member is True else ("⬜ عضو نیستید" if member is False else "⚠️ نامشخص")
    symbols = ("، ".join(st["symbols"]) if st["symbols"] else "هنوز انتخاب نشده")
    cats = "\n".join(f"  {BOT_ALERT_CATEGORIES[c]}" for c in st["cats"]) or "  هنوز انتخاب نشده"
    limit = "نامحدود" if st["limit"] < 0 else fa_num(st["limit"])
    ready = member is True and st["symbols"] and st["cats"] and st["active"]
    text = ("📋 <b>تنظیمات شخصی شما</b>\n\n"
            f"وضعیت هشدار: <b>{mode}</b>\n"
            f"عضویت کانال: {member_desc}\n"
            f"سقف روزانه: {limit}\n\n"
            f"📈 <b>نمادها</b> ({fa_num(len(st['symbols']))})\n{html.escape(symbols)}\n\n"
            f"🔔 <b>هشدارها</b> ({fa_num(len(st['cats']))})\n{cats}\n\n"
            + ("🎉 آماده‌ی دریافت هشدار خصوصی هستید."
               if ready else "⚠️ برای دریافت هشدار خصوصی، عضویت کانال، حداقل یک نماد و یک هشدار لازم است."))
    toggle = ({"text": "🔕 توقف موقت", "callback_data": "p:pause"} if st["active"]
              else {"text": "🔔 فعال‌سازی", "callback_data": "p:resume"})
    bot_present(uid, text,
                [[{"text": "📈 نمادها", "callback_data": "p:menu:symbols"},
                  {"text": "🔔 هشدارها", "callback_data": "p:menu:alerts"}],
                 [toggle, {"text": "🏠 منوی اصلی", "callback_data": "p:menu:home"}]],
                edit_message_id, "HTML")


def bot_help_text():
    return ("ℹ️ <b>راهنمای نبض تابلو</b>\n\n"
            "📊 /chart — نمودار قیمت و حجم با تقویم شمسی\n"
            "📈 /symbols — انتخاب نمادها\n"
            "🔔 /alerts — انتخاب هشدارها\n"
            "📋 /settings — تنظیمات من\n"
            "🔕 /stop — توقف موقت هشدارها\n"
            "🔔 /resume — فعال‌سازی دوباره\n"
            "✉️ /contact — پیام به مدیر\n"
            "🔒 /privacy — حریم خصوصی\n\n"
            f"💡 نام یک نماد (مثلاً «{html.escape(SYMBOLS[0])}») را بنویسید تا سریع اضافه یا حذف شود.")


def bot_match_symbol(text):
    """Match a typed symbol name (Arabic/Persian letter variants, spaces and # tolerated)."""
    def norm(value):
        value = str(value).replace("ي", "ی").replace("ك", "ک").lstrip("#")
        return "".join(ch for ch in value if ch not in " \u200c\u200f\u200e_")
    wanted = norm(text)
    if not wanted:
        return None
    for symbol in SYMBOLS:
        if norm(symbol) == wanted:
            return symbol
    return None


def bot_set_commands():
    """Fill Telegram's '/' menu once per run; failures are harmless."""
    user = [("start", "منوی اصلی"), ("chart", "نمودار سهم و تقویم شمسی"), ("symbols", "انتخاب نمادها"), ("alerts", "انتخاب هشدارها"),
            ("settings", "تنظیمات من"), ("stop", "توقف موقت هشدارها"), ("resume", "فعال‌سازی دوباره"),
            ("help", "راهنما"), ("contact", "پیام به مدیر"), ("privacy", "حریم خصوصی")]
    admin = [("stats", "آمار کاربران"), ("users", "فهرست کاربران"), ("inbox", "پیام‌های باز"),
             ("report", "گزارش اکسل"), ("status", "وضعیت سرویس"),
             ("saveandstop", "ذخیره و توقف امن"), ("history", "تاریخچه پیام"), ("cancelreply", "لغو پاسخ"), ("reopen", "بازگشایی پیام بسته‌شده")]
    def pack(items):
        return json.dumps([{"command": c, "description": d} for c, d in items], ensure_ascii=False)
    bot_api("setMyCommands", {"commands": pack(user)})
    if str(TELEGRAM_CHAT_ID or "").lstrip("-").isdigit():
        bot_api("setMyCommands", {"commands": pack(user + admin),
                                  "scope": json.dumps({"type": "chat", "chat_id": int(TELEGRAM_CHAT_ID)})})


def bot_stats(conn):
    total = conn.execute("SELECT COUNT(*) FROM bot_users").fetchone()[0]
    active24 = conn.execute("SELECT COUNT(*) FROM bot_users WHERE last_seen>=?", (time.time()-86400,)).fetchone()[0]
    active7 = conn.execute("SELECT COUNT(*) FROM bot_users WHERE last_seen>=?", (time.time()-7*86400,)).fetchone()[0]
    configured = conn.execute("""SELECT COUNT(*) FROM bot_users u
        WHERE u.enabled=1 AND u.blocked=0
        AND EXISTS(SELECT 1 FROM bot_user_symbols s WHERE s.user_id=u.user_id)
        AND EXISTS(SELECT 1 FROM bot_user_categories c WHERE c.user_id=u.user_id)""").fetchone()[0]
    contacts = conn.execute("SELECT COUNT(*) FROM bot_contact_log WHERE success=1").fetchone()[0]
    top = conn.execute("""SELECT symbol,COUNT(*) AS n FROM bot_user_symbols
        GROUP BY symbol ORDER BY n DESC LIMIT 5""").fetchall()
    start = tehran_now().replace(hour=0,minute=0,second=0,microsecond=0).timestamp()
    new_today = conn.execute("SELECT COUNT(*) FROM bot_users WHERE created_at>=?",(start,)).fetchone()[0]
    sent = conn.execute("SELECT COUNT(*) FROM bot_personal_sent_v4 WHERE sent_at>=?",(start,)).fetchone()[0]
    by_symbol = conn.execute("SELECT symbol,COUNT(*) n FROM bot_personal_sent_v4 WHERE sent_at>=? GROUP BY symbol ORDER BY n DESC",(start,)).fetchall()
    by_cat = conn.execute("SELECT category,COUNT(*) n FROM bot_personal_sent_v4 WHERE sent_at>=? GROUP BY category ORDER BY n DESC",(start,)).fetchall()
    popular = conn.execute("SELECT category,COUNT(*) n FROM bot_user_categories GROUP BY category ORDER BY n DESC").fetchall()
    pending = conn.execute("SELECT COUNT(*) FROM bot_tickets_v4 WHERE status IN ('pending','open')").fetchone()[0]
    today_contacts = conn.execute("SELECT COUNT(*) FROM bot_tickets_v4 WHERE created>=?",(start,)).fetchone()[0]
    extra = (f"\nکاربران جدید امروز: {new_today}\nپیام‌های امروز: {today_contacts} | بدون پاسخ: {pending}\nتحویل هشدار خصوصی امروز (از نصب V4): {sent}\n"
             + "\nبه تفکیک نماد: " + ("، ".join(f"{r['symbol']}: {r['n']}" for r in by_symbol) or "—")
             + "\nبه تفکیک هشدار: " + ("، ".join(f"{BOT_ALERT_CATEGORIES.get(r['category'],r['category'])}: {r['n']}" for r in by_cat) or "—")
             + "\nهشدارهای محبوب: " + ("، ".join(f"{BOT_ALERT_CATEGORIES.get(r['category'],r['category'])}: {r['n']}" for r in popular) or "—"))
    return ("📊 آمار اختصاصی مدیر نبض تابلو\n\n"
            f"👥 کل کاربران بات: {total}\n📅 فعال ۲۴ ساعت: {active24}\n"
            f"📅 فعال ۷ روز: {active7}\n🔔 دارای تنظیم هشدار: {configured}\n"
            f"✉️ پیام‌های ارسالی به مدیر: {contacts}\n\n"
            "📈 نمادهای محبوب:\n" +
            ("\n".join(f"• {r['symbol']}: {r['n']} نفر" for r in top) or "هنوز داده‌ای نیست") + extra)


def bot_toggle(conn, uid, table, column, value):
    existing = conn.execute(f"SELECT 1 FROM {table} WHERE user_id=? AND {column}=?",
                            (uid, value)).fetchone()
    if existing:
        conn.execute(f"DELETE FROM {table} WHERE user_id=? AND {column}=?", (uid, value))
    else:
        conn.execute(f"INSERT OR IGNORE INTO {table}(user_id,{column}) VALUES(?,?)", (uid, value))
    conn.commit()


# Private charts: Jalali calendar with persistent state and a separate worker.
CHART_DIGITS = str.maketrans('۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩','01234567890123456789')
CHART_MONTHS = ('فروردین','اردیبهشت','خرداد','تیر','مرداد','شهریور','مهر','آبان','آذر','دی','بهمن','اسفند')

class ChartMessage(Exception):
    pass


def chart_schema(conn):
    conn.execute('''CREATE TABLE IF NOT EXISTS bot_chart_calendar_v2 (user_id INTEGER PRIMARY KEY, state TEXT NOT NULL)''')
    conn.execute('''CREATE TABLE IF NOT EXISTS bot_chart_jobs (
        user_id INTEGER NOT NULL, request_id TEXT NOT NULL, symbol TEXT NOT NULL,
        first TEXT NOT NULL, last TEXT NOT NULL, created REAL NOT NULL, done INTEGER NOT NULL DEFAULT 0,
        attempts INTEGER NOT NULL DEFAULT 0, retry_after REAL NOT NULL DEFAULT 0,
        mode TEXT NOT NULL DEFAULT 'raw', PRIMARY KEY(user_id,request_id))''')
    if 'mode' not in {r[1] for r in conn.execute('PRAGMA table_info(bot_chart_jobs)')}:
        conn.execute("ALTER TABLE bot_chart_jobs ADD COLUMN mode TEXT NOT NULL DEFAULT 'raw'")
    conn.execute("""CREATE TABLE IF NOT EXISTS chart_source_cache_v1 (
        kind TEXT NOT NULL, cache_key TEXT NOT NULL, fetched REAL NOT NULL DEFAULT 0,
        retry_after REAL NOT NULL DEFAULT 0, payload BLOB,
        PRIMARY KEY(kind,cache_key))""")
    conn.commit()


# Shared persistent cache. Locks cover the source request, not the market collection loop.
_CHART_CACHE_LOCKS = [threading.Lock() for _ in range(64)]


def chart_cache_epoch(kind, stamp):
    local = datetime.fromtimestamp(stamp, TEHRAN_TZ)
    # Adjustments can restate all historical prices: refresh once after opening
    # and once after the close, in addition to the pre-opening daily refresh.
    return (local.date(), (0 if local.hour < 9 else 1 if (local.hour,local.minute) < (13,15) else 2) if kind == 'adjusted' else 0)


def chart_cache_read(conn,kind,key):
    r=conn.execute('SELECT fetched,retry_after,payload FROM chart_source_cache_v1 WHERE kind=? AND cache_key=?',(kind,key)).fetchone()
    if not r: return None,0,0
    try: data=json.loads(zlib.decompress(r['payload'])) if r['payload'] is not None else None
    except (ValueError,TypeError,zlib.error): data=None
    return data,r['fetched'],r['retry_after']


def chart_cache_save(conn,kind,key,data,stamp):
    payload=zlib.compress(json.dumps(data,ensure_ascii=False,allow_nan=False,separators=(',',':')).encode('utf-8'),3)
    with conn:
        conn.execute("""INSERT INTO chart_source_cache_v1(kind,cache_key,fetched,retry_after,payload) VALUES(?,?,?,0,?)
            ON CONFLICT(kind,cache_key) DO UPDATE SET fetched=excluded.fetched,retry_after=0,payload=excluded.payload""",(kind,key,stamp,payload))


def chart_cache_fetch(conn,kind,key,loader,fresh,allow_stale=False,validate=None):
    """Return (data, fetched timestamp, stale). Never replace good data on failure."""
    key=str(key)
    with _CHART_CACHE_LOCKS[hash((kind,key)) % len(_CHART_CACHE_LOCKS)]:
        data,stamp,retry=chart_cache_read(conn,kind,key); now=time.time()
        if data is not None and fresh(data,stamp,now): return data,stamp,False
        if now>=retry:
            try:
                new=loader()
                if new is None: raise ValueError('Empty cache source')
                if validate: validate(new,data)
                stamp=time.time(); chart_cache_save(conn,kind,key,new,stamp)
                return new,stamp,False
            except Exception as exc:
                # Short cooldown protects TSETMC during outages and repeated user requests.
                with conn:
                    conn.execute("""INSERT INTO chart_source_cache_v1(kind,cache_key,retry_after) VALUES(?,?,?)
                        ON CONFLICT(kind,cache_key) DO UPDATE SET retry_after=excluded.retry_after""",(kind,key,time.time()+120))
                print(f'Chart cache {kind} refresh failed: {type(exc).__name__}',flush=True)
        if data is not None and allow_stale: return data,stamp,True
        raise ChartMessage('منبع داده موقتاً در دسترس نیست؛ پس از چند دقیقه دوباره تلاش کنید.')


def chart_cache_date(stamp):
    dt=datetime.fromtimestamp(stamp,TEHRAN_TZ)
    return fa_num(jalali_date(dt)+' '+dt.strftime('%H:%M'))


def chart_full_source(conn,symbol,code,kind,allow_stale=False):
    def load():
        if kind=='adjusted': return project_adjusted_chart(code)
        return history_list(api_get(f'ClosingPrice/GetClosingPriceDailyList/{code}/0',symbol,'ChartDaily',allow_fail=False),'closingPriceDaily')
    def dates(rows):
        result=set()
        if not isinstance(rows,list) or not rows: raise ValueError('Empty history')
        for r in rows:
            day=history_day(r,'dEven')
            if not day or str(r.get('insCode') or code)!=str(code): raise ValueError('Invalid instrument/date')
            if kind=='adjusted':
                if history_number(r.get('AdjClose')) is None: raise ValueError('Invalid adjusted price')
                if history_number(r.get('AdjClose')): result.add(day)
            else:
                p,v=history_number(r.get('pClosing')),history_number(r.get('qTotTran5J'))
                if p is None or v is None or (v>0 and p<=0): raise ValueError('Invalid price/volume')
                if p and v: result.add(day)
        return result
    def validate(new,old):
        new_dates=dates(new)
        # Do not silently overwrite a complete history with a truncated response.
        if old is not None and not dates(old).issubset(new_dates): raise ValueError('History lost previously known sessions')
    return chart_cache_fetch(conn,kind,code,load,
        lambda data,stamp,now:chart_cache_epoch(kind,stamp)==chart_cache_epoch(kind,now),allow_stale,validate)


def chart_date(y,m,d):
    if not 1300 <= y <= 1500 or not 1 <= m <= 12 or not 1 <= d <= 31:
        raise ChartMessage('تاریخ شمسی معتبر نیست.')
    wanted=f'{y:04d}/{m:02d}/{d:02d}'
    lo=datetime(y+621,3,18).date(); hi=lo+timedelta(days=370)
    while lo<hi:
        mid=lo+(hi-lo)//2
        if jalali_date(mid)<wanted: lo=mid+timedelta(days=1)
        else: hi=mid
    if jalali_date(lo)!=wanted: raise ChartMessage('تاریخ شمسی معتبر نیست.')
    return lo


def chart_parse_dates(text,today):
    s=text.translate(CHART_DIGITS).strip().replace('.','/')
    quick={'امروز':1,'30 روزه':30,'90 روزه':90}
    if s in quick: return today-timedelta(days=quick[s]-1),today
    s=re.sub(r'(?<!\d)(\d{4})(\d{2})(\d{2})(?!\d)',r'\1/\2/\3',s)
    dates=re.fullmatch(r'(?:از\s+)?(\d{4}[-/]\d{1,2}[-/]\d{1,2})(?:\s*(?:تا|الی|–|—|\s)\s*(\d{4}[-/]\d{1,2}[-/]\d{1,2}))?',s)
    if not dates: raise ChartMessage('از تقویم استفاده کنید یا تاریخ شمسی مانند ۱۴۰۵/۰۹/۰۹ را وارد کنید.')
    a=chart_date(*map(int,re.split('[-/]',dates[1])))
    b=chart_date(*map(int,re.split('[-/]',dates[2]))) if dates[2] else a
    if b<a or b>today: raise ChartMessage('بازه نامعتبر است؛ پایان باید بعد از شروع و حداکثر امروز باشد.')
    return a,b


def chart_state(conn,uid):
    r=conn.execute('SELECT state FROM bot_chart_calendar_v2 WHERE user_id=?',(uid,)).fetchone()
    return json.loads(r[0]) if r else None


def chart_store(conn,uid,s):
    with conn:
        conn.execute('INSERT OR REPLACE INTO bot_chart_calendar_v2 VALUES(?,?)',(uid,json.dumps(s,ensure_ascii=False)))


def chart_clear(conn,uid):
    with conn: conn.execute('DELETE FROM bot_chart_calendar_v2 WHERE user_id=?',(uid,))


def chart_new(conn,uid):
    import secrets
    with conn:
        conn.execute('UPDATE bot_users SET contact_mode=0 WHERE user_id=?',(uid,))
        conn.execute('DELETE FROM bot_admin_reply_state_v4 WHERE admin_id=?',(uid,))
    s={'token':secrets.token_hex(4),'step':'symbol'}
    chart_store(conn,uid,s); return s


def chart_allowed(conn,uid):
    r=conn.execute('SELECT blocked FROM bot_users WHERE user_id=?',(uid,)).fetchone()
    return bool(r and not r[0])


def chart_screen(conn,uid,s,mid=None):
    # Rotate token for every screen so old keyboard taps cannot mutate new choices.
    import secrets
    s['token']=secrets.token_hex(4)
    chart_store(conn,uid,s)
    step=s['step']; today=tehran_now().date(); jy,jm,jd=map(int,jalali_date(today).split('/'))
    def b(label,action): return {'text':str(label),'callback_data':f"p:cc:{s['token']}:{action}"}
    def grid(items,n): return [items[i:i+n] for i in range(0,len(items),n)]
    def fmt(v): return fa_num(jalali_date(datetime.strptime(v,'%Y%m%d')))
    title='📊 نمودار سهم | '+s.get('symbol','انتخاب نماد')
    if step=='symbol':
        title+='\nنماد را انتخاب کنید؛ برای سایر نمادها نام دقیق را ارسال کنید.'
        rows=grid([b(x,f's{i}') for i,x in enumerate(SYMBOLS)],3)
        rows.append([b('🔎 سایر نمادها','other')])
    elif step=='other':
        title+='\nنام دقیق یا شناسه عددی نماد را ارسال کنید.'; rows=[[b('بازگشت','symbols')]]
    elif step=='period':
        title+='\nبازه زمانی را انتخاب کنید.'
        rows=[[b('امروز','q1'),b('۳۰ روزه','q30'),b('۹۰ روزه','q90')], [b('یک‌ساله','y1'),b('۳ ساله','y3'),b('۵ ساله','y5')],[b('۱۰ ساله','y10'),b('یک روز دلخواه','single')],[b('بازه دلخواه (از – تا)','custom')],[b('تغییر نماد','symbols')]]
    elif step in ('year','month','day'):
        end=s['phase']=='end'; lower=datetime.strptime(s['first'],'%Y%m%d').date() if end else chart_date(1300,1,1)
        ly,lm,ld=map(int,jalali_date(lower).split('/'))
        title+='\n'+('تاریخ پایان' if end else 'تاریخ شروع' if s['range']=='custom' else 'تاریخ موردنظر')
        if end: title+=' | از '+fmt(s['first'])
        if step=='year':
            top=max(ly,min(jy,int(s.get('top',jy))))
            bottom=max(ly,top-11)
            rows=grid([b(fa_num(y),f'Y{y}') for y in range(top,bottom-1,-1)],3)
            nav=[]
            if bottom>ly: nav.append(b('◀ سال‌های قبل',f'P{bottom-1}'))
            if top<jy: nav.append(b('سال‌های بعد ▶',f'P{min(jy,top+12)}'))
            if nav: rows.append(nav)
        elif step=='month':
            y=s['year']; title+='\nسال '+fa_num(y)
            rows=grid([b(name,f'M{i}') for i,name in enumerate(CHART_MONTHS,1) if (y,i)>=(ly,lm) and (y,i)<=(jy,jm)],3)
            rows.append([b('تغییر سال','backyear')])
        else:
            y,m=s['year'],s['month']; title+='\n'+CHART_MONTHS[m-1]+' '+fa_num(y)
            days=[]
            for d in range(1,32):
                try: dt=chart_date(y,m,d)
                except ChartMessage: continue
                if lower<=dt<=today: days.append(b(fa_num(d),f'D{d}'))
            rows=grid(days,7); rows.append([b('تغییر ماه','backmonth')])
        rows.append([b('انتخاب بازه دیگر','period')])
    elif step=='mode':
        title+=f"\nاز {fmt(s['first'])} تا {fmt(s['last'])}\nنوع قیمت را انتخاب کنید."
        rows=[[b('تعدیل‌شده (پیشنهادی)','adj')],[b('تعدیل‌نشده (قیمت واقعی)','raw')],[b('تغییر تاریخ','period')]]
    elif step=='intraday':
        title+='\n'+fmt(s['first'])+' | نمودار پنج‌دقیقه‌ای با قیمت واقعی معاملات'
        rows=[[b('رسم نمودار','raw')],[b('تغییر تاریخ','period')]]
    else: return
    rows.append([b('لغو / منوی اصلی','cancel')])
    bot_present(uid,title,rows,mid)


def chart_dates_set(conn,uid,s,first,last,mid=None):
    if not first<=last<=tehran_now().date(): raise ChartMessage('بازه زمانی نامعتبر است.')
    s.update(first=first.strftime('%Y%m%d'),last=last.strftime('%Y%m%d'),step='intraday' if first==last else 'mode')
    chart_screen(conn,uid,s,mid)


def chart_callback(conn,uid,data,mid,request_id):
    if not chart_allowed(conn,uid): bot_send(uid,'دسترسی این حساب به نمودار بسته است.'); return
    if data=='p:chart': chart_screen(conn,uid,chart_new(conn,uid),mid); return
    parts=data.split(':',3)
    s=chart_state(conn,uid)
    if len(parts)!=4 or not s or parts[2]!=s['token']:
        bot_send(uid,'این دکمه قدیمی است. از /chart دوباره شروع کنید.'); return
    a=parts[3]; step=s['step']; today=tehran_now().date(); jy,jm,jd=map(int,jalali_date(today).split('/'))
    try:
        if a=='cancel': chart_clear(conn,uid); bot_welcome(conn,uid,mid); return
        if a=='symbols': chart_screen(conn,uid,chart_new(conn,uid),mid); return
        if a=='other' and step=='symbol': s['step']='other'
        elif step=='symbol' and re.fullmatch(r's\d+',a) and int(a[1:])<len(SYMBOLS): s.update(symbol=SYMBOLS[int(a[1:])],step='period')
        elif a=='period' and s.get('symbol'): s['step']='period'
        elif step=='period' and a in ('q1','q30','q90'):
            return chart_dates_set(conn,uid,s,today-timedelta(days=int(a[1:])-1),today,mid)
        elif step=='period' and a in ('y1','y3','y5','y10'):
            year=jy-int(a[1:]); day=jd
            while day>0:
                try: first=chart_date(year,jm,day); break
                except ChartMessage: day-=1
            return chart_dates_set(conn,uid,s,first,today,mid)
        elif step=='period' and a in ('single','custom'): s.update(step='year',phase='start',range=a,top=jy)
        elif step=='year' and re.fullmatch(r'P\d{4}',a): s['top']=int(a[1:])
        elif step=='year' and re.fullmatch(r'Y\d{4}',a) and 1300<=int(a[1:])<=jy: s.update(step='month',year=int(a[1:]))
        elif step=='month' and a=='backyear': s.update(step='year',top=s['year'])
        elif step=='month' and re.fullmatch(r'M\d{1,2}',a) and 1<=int(a[1:])<=12: s.update(step='day',month=int(a[1:]))
        elif step=='day' and a=='backmonth': s['step']='month'
        elif step=='day' and re.fullmatch(r'D\d{1,2}',a):
            dt=chart_date(s['year'],s['month'],int(a[1:]))
            if dt>today: raise ChartMessage('تاریخ آینده مجاز نیست.')
            if s['phase']=='end': return chart_dates_set(conn,uid,s,datetime.strptime(s['first'],'%Y%m%d').date(),dt,mid)
            if s['range']=='single': return chart_dates_set(conn,uid,s,dt,dt,mid)
            s.update(first=dt.strftime('%Y%m%d'),step='year',phase='end',top=jy)
        elif (step=='mode' and a in ('adj','raw')) or (step=='intraday' and a=='raw'):
            with conn:
                added=conn.execute('INSERT OR IGNORE INTO bot_chart_jobs(user_id,request_id,symbol,first,last,created,mode) VALUES(?,?,?,?,?,?,?)',(uid,'cal:'+s['token'],s['symbol'],s['first'],s['last'],time.time(),a)).rowcount
                conn.execute('DELETE FROM bot_chart_calendar_v2 WHERE user_id=?',(uid,))
            if added: bot_present(uid,'درخواست نمودار '+s['symbol']+' ثبت شد.',[[{'text':'نمودار جدید','callback_data':'p:chart'},{'text':'منوی اصلی','callback_data':'p:menu:home'}]],mid)
            return
        else: raise ChartMessage('این انتخاب معتبر نیست؛ دوباره از منو استفاده کنید.')
        chart_screen(conn,uid,s,mid)
    except ChartMessage as exc: bot_send(uid,str(exc))


def chart_input(conn,uid,text,request_id,start=False):
    if not chart_allowed(conn,uid): bot_send(uid,'دسترسی این حساب به نمودار بسته است.'); return
    s=chart_new(conn,uid) if start else chart_state(conn,uid)
    if not s: return
    if not text: return chart_screen(conn,uid,s)
    parts=text.translate(CHART_DIGITS).strip().split(maxsplit=1)
    if not parts: return chart_screen(conn,uid,s)
    if s['step'] in ('symbol','other'):
        symbol=fa_normalize(parts[0].lstrip('#'))
        if not re.fullmatch(r'(?:[آ-یA-Za-z][آ-یA-Za-z0-9]{0,23}|[0-9]{1,20})',symbol): bot_send(uid,'نام دقیق نماد را ارسال کنید.'); return
        s.update(symbol=symbol,step='period'); chart_store(conn,uid,s)
        if len(parts)==1: return chart_screen(conn,uid,s)
        text=parts[1]
    try:
        first,last=chart_parse_dates(text,tehran_now().date()); chart_dates_set(conn,uid,s,first,last)
    except ChartMessage as exc: bot_send(uid,str(exc)); chart_screen(conn,uid,s)


def _chart_instrument_uncached(name):
    if name in FIXED_INSCODES: return name,FIXED_INSCODES[name]
    if re.fullmatch(r'[0-9]{1,20}',name):
        data=api_get(f'Instrument/GetInstrumentInfo/{name}',name,'ChartInstrument')
        row=(data or {}).get('instrumentInfo') if isinstance(data,dict) else None
        if not row or str(row.get('insCode'))!=name or not row.get('lVal18AFC'): raise ChartMessage('شناسه نماد تأیید نشد.')
        return str(row['lVal18AFC']).strip(),name
    payload=api_get('Instrument/GetInstrumentSearch/'+requests.utils.quote(name,safe=''),name,'ChartSearch')
    candidates=history_list(payload,'instrumentSearch')
    exact={str(r['insCode']):r for r in candidates if str(r.get('insCode','')).isdigit() and fa_normalize(r.get('lVal18AFC'))==fa_normalize(name)}
    if not exact: raise ChartMessage('نماد پیدا نشد؛ نام دقیق را ارسال کنید.')
    if len(exact)>1: raise ChartMessage('چند سابقه پیدا شد. شناسه موردنظر را وارد کنید:\n'+'\n'.join(f"{r.get('lVal30') or name} | {code}" for code,r in exact.items()))
    code,row=next(iter(exact.items())); return str(row['lVal18AFC']).strip(),code


def chart_instrument(name,conn=None):
    if name in FIXED_INSCODES or conn is None: return _chart_instrument_uncached(name)
    # A name may be reused after a listing change; do not keep mappings forever.
    key=fa_normalize(name)
    # Preserve the specific error/ambiguous-name result from the original resolver.
    cached,stamp,_=chart_cache_read(conn,'instrument',key)
    if cached is not None and 0<=time.time()-stamp<86400:
        return tuple(cached)
    result=_chart_instrument_uncached(name)
    chart_cache_save(conn,'instrument',key,result,time.time())
    return result


def chart_daily(conn,symbol,code,first,last,today):
    start,end=(int(d.strftime('%Y%m%d')) for d in (first,last)); rows={}; notes=[]
    def add(day,price,volume):
        price,volume=history_number(price),history_number(volume)
        if start<=day<=end and price and volume: rows[day]=(price,int(volume))
    try:
        daily,stamp,stale=chart_full_source(conn,symbol,code,'raw',allow_stale=True)
        if stale: notes.append('تاریخچه خام از حافظه؛ آخرین دریافت '+chart_cache_date(stamp)+'؛ ممکن است ناقص یا قدیمی باشد.')
    except ChartMessage: daily=None
    if daily is None: notes.append('تاریخچه رسمی خام دریافت نشد؛ پوشش داده ذخیره‌شده ممکن است ناقص باشد.')
    else:
        for r in daily:
            if str(r.get('insCode') or code)==code: add(history_day(r,'dEven'),r.get('pClosing'),r.get('qTotTran5J'))
    saved=0
    for r in conn.execute('SELECT date,pclosing,volume FROM daily WHERE inscode=? AND date BETWEEN ? AND ?',(code,start,end)):
        if r['date'] not in rows: add(*r); saved+=int(r['date'] in rows)
    if saved: notes.append('بخشی از جلسات از داده ذخیره‌شده همین نماد تکمیل شد.')
    latest_session=False
    if last==today:
        def live_load():
            data=api_get(f'ClosingPrice/GetClosingPriceInfo/{code}',symbol,'ChartLatest',allow_fail=False)
            row=data.get('closingPriceInfo') if isinstance(data,dict) else None
            if not isinstance(row,dict) or str(row.get('insCode') or code)!=str(code) or not history_day(row,'dEven'):
                raise ValueError('Invalid live data')
            return data
        try:
            live,live_stamp,live_stale=chart_cache_fetch(conn,'live',code,live_load,
                lambda data,stamp,now:0<=now-stamp<120 and chart_cache_epoch('raw',stamp)==chart_cache_epoch('raw',now),True)
            if live_stale: notes.append('آخرین تابلو از حافظه است؛ به‌روزرسانی زنده موفق نبود.')
        except ChartMessage: live=None; live_stale=True
        current=live.get('closingPriceInfo') if isinstance(live,dict) else None
        if isinstance(current,dict) and str(current.get('insCode') or code)==code and to_int(current.get('dEven'))==end:
            latest_session=True
            if end not in rows or (history_number(current.get('qTotTran5J')) or 0)>=rows[end][1]:
                add(end,current.get('pClosing'),current.get('qTotTran5J'))
        elif end not in rows: notes.append('آمار امروز تأیید نشد.')
    if latest_session and end in rows: notes.append('آمار امروز تا آخرین به‌روزرسانی تابلو است؛ حافظه لحظه‌ای حداکثر دو دقیقه اعتبار دارد.')
    return rows,notes,latest_session


def chart_adjusted(code,daily,first,last,conn=None,symbol=""):
    # Use a single official adjusted series (same adjustment basis across all dates).
    # Keep one coherent adjustment basis; a stale series is explicitly dated.
    stale=False; stamp=0
    try:
        if conn is None: source=project_adjusted_chart(code)
        else: source,stamp,stale=chart_full_source(conn,symbol,code,'adjusted',True)
    except Exception: raise ChartMessage('قیمت تعدیل‌شده رسمی دریافت نشد. بعداً دوباره تلاش کنید؛ قیمت خام جایگزین نشده است.')
    start,end=(int(d.strftime('%Y%m%d')) for d in (first,last))
    official={}
    for r in source:
        day=history_day(r,'dEven'); p=history_number(r.get('AdjClose'))
        if start<=day<=end and p and day in daily: official[day]=(p,daily[day][1])
    if not official: raise ChartMessage('در بازه انتخابی داده مشترک معتبر قیمت تعدیل‌شده و حجم واقعی پیدا نشد.')
    notes=[]
    if stale: notes.append('مبنای تعدیل ذخیره‌شده مربوط به '+chart_cache_date(stamp)+' است؛ تعدیلات جدید ممکن است اعمال نشده باشند.')
    missing=len(set(daily)-set(official))
    if missing: notes.append(f'{fa_num(missing)} جلسه فاقد قیمت تعدیل‌شده معتبر بود و نمایش داده نشد؛ از جمله امروز اگر هنوز به‌روزرسانی نشده باشد.')
    return official,notes


def _chart_intraday_uncached(conn,symbol,code,day,official_volume,latest_session=False):
    def trade_rows(payload,keys):
        if isinstance(payload,list): return payload
        if isinstance(payload,dict): return next((payload[k] for k in keys if isinstance(payload.get(k),list)),None)
    payload=api_get(f'Trade/GetTradeHistory/{code}/{day}/false',symbol,'ChartDatedTrades')
    rows=trade_rows(payload,('tradeHistory','trade'))
    if not rows and latest_session:
        recent=trade_rows(api_get(f'Trade/GetTradeIntraDay/{code}',symbol,'ChartTodayTrades'),('tradeIntraDay','trade'))
        if recent: rows=recent
    trades={}; cancelled=set()
    for index,r in enumerate(rows or ()):
        if not isinstance(r,dict) or str(r.get('insCode') or code)!=code or to_int(r.get('dEven') or day)!=day: continue
        seq=to_int(r.get('nTran'),0); key=seq if seq>0 else -(index+1)
        if str(r.get('canceled',0)).lower() in ('1','true'): cancelled.add(key); continue
        clock=to_int(r.get('hEven')); price,volume=history_number(r.get('pTran')),history_number(r.get('qTitTran'))
        if clock>0 and format_time(clock) and price and volume: trades[key]=(clock,seq or index,price,int(volume))
    buckets={}
    def add(clock,price,volume):
        minute=minute_of_day(clock)//5*5; buckets[minute]=(price,volume+buckets.get(minute,(0,0))[1])
    for clock,seq,price,volume in sorted(t for key,t in trades.items() if key not in cancelled): add(clock,price,volume)
    note='دریافت ریزمعاملات از منبع ممکن نشد.' if rows is None else ''
    if not buckets and FIXED_INSCODES.get(symbol)==code:
        previous=None
        for r in get_intraday_snapshots(conn,symbol,day):
            clock=r['heven']; minute=minute_of_day(clock); volume,price=history_number(r['cum_volume']),history_number(r['last_price'])
            if volume is None or not price: continue
            if previous:
                prev_min,prev_volume=previous
                if 0<=minute-prev_min<=5 and volume>prev_volume and (minute//5==prev_min//5 or minute==prev_min+1): add(clock,price,int(volume-prev_volume))
            previous=minute,volume
        if buckets: note='داده نمونه‌برداری‌شده بات؛ حجم فقط در فاصله‌های قابل‌اندازه‌گیری نمایش داده شده است.'
    observed=sum(v for _,v in buckets.values())
    if official_volume and observed>official_volume*1.005: return {},'حجم ریزمعاملات با حجم رسمی سازگار نبود.'
    if buckets and official_volume: note+=f"\nپوشش حجم رسمی: {fa_num(f'{100*observed/official_volume:.1f}')}٪"
    elif buckets: note+='\nحجم رسمی برای مقایسه در دسترس نیست.'
    return buckets,note.strip()


def chart_intraday(conn,symbol,code,day,official_volume,latest_session=False):
    key=f'{code}:{day}'
    today=int(tehran_now().strftime('%Y%m%d'))
    def complete(data):
        return bool(official_volume and data['buckets'] and data.get('source_complete') and
                    sum(v for p,v in data['buckets'].values())==official_volume)
    def fresh(data,stamp,now):
        age=now-stamp
        if not 0<=age: return False
        if day<today and complete(data): return True
        if day<today: return age<900 and data.get('official_volume')==official_volume
        return age<120 and data.get('official_volume')==official_volume
    def load():
        buckets,note=_chart_intraday_uncached(conn,symbol,code,day,official_volume,latest_session)
        if not buckets: raise ChartMessage(note or 'ریزمعاملات معتبر موجود نیست.')
        return {'buckets':buckets,'note':note,'official_volume':official_volume,
                'source_complete':'نمونه‌برداری' not in note and bool(official_volume) and sum(v for p,v in buckets.values())==official_volume}
    try:
        data,stamp,stale=chart_cache_fetch(conn,'intraday',key,load,fresh,True)
    except ChartMessage as exc: return {},str(exc)
    buckets={int(k):tuple(v) for k,v in data['buckets'].items()}
    observed=sum(v for _,v in buckets.values())
    if official_volume and observed>official_volume*1.005: return {},'حجم ذخیره‌شده با حجم رسمی سازگار نیست.'
    # Do not repeat a coverage percentage calculated for a different official total.
    note='\n'.join(x for x in data['note'].splitlines() if not x.startswith('پوشش حجم رسمی:') and x!='حجم رسمی برای مقایسه در دسترس نیست.')
    if official_volume: note+=f"\nپوشش حجم رسمی: {fa_num(f'{100*observed/official_volume:.1f}')}٪"
    else: note+='\nحجم رسمی برای مقایسه در دسترس نیست.'
    if stale: note+='\nریزمعاملات از حافظه؛ دریافت جدید موفق نبود.'
    return buckets,note.strip()


def chart_png(points,intraday,symbol,period,mode='raw'):
    from io import BytesIO
    from PIL import Image,ImageDraw,ImageFont,features
    image=Image.new('RGB',(1080,620),'#ffffff'); draw=ImageDraw.Draw(image)
    try: font=ImageFont.truetype('DejaVuSans.ttf',20); persian=features.check_feature('raqm')
    except OSError: font=ImageFont.load_default(); persian=False
    ink,grid,price_ink,vol_ink='#26394a','#dce5ea','#11655f','#568ba8'
    left,right,top,base=134,984,64,340; vtop,vbase=421,530
    xmin,xmax=points[0][0],points[-1][0]
    def xpos(x): return (left+right)//2 if xmin==xmax else round(left+(right-left)*(x-xmin)/(xmax-xmin))
    prices=[p for _,_,p,_ in points]; low,high=min(prices),max(prices); pad=max((high-low)*.08,high*.0005,1); low,high=max(0,low-pad),high+pad
    vmax=max(v for _,_,_,v in points)
    def txt(x,y,s,anchor='lm'): draw.text((x,y),s,font=font,fill=ink,anchor=anchor)
    if persian:
        txt(left,28,'آخرین معامله (ریال)' if intraday else 'قیمت تعدیل‌شده (ریال)' if mode=='adj' else 'قیمت تعدیل‌نشده (ریال)')
        txt(left,390,'حجم معاملات (سهم)'); draw.text((right,28),f'{symbol} | {period}',font=font,fill=ink,anchor='rm',direction='rtl')
    else:
        txt(left,28,('Last trade' if intraday else 'Adjusted close' if mode=='adj' else 'Raw close')+' / IRR'); txt(left,390,'Volume / shares'); txt(right,28,period.translate(CHART_DIGITS).replace('تا','-'),'rm')
    for i in range(5):
        y=round(top+(base-top)*i/4); draw.line((left,y,right,y),fill=grid); txt(left-10,y,f'{high-(high-low)*i/4:,.0f}','rm')
    for frac in (0,.5,1):
        v=vmax*frac; y=round(vbase-(vbase-vtop)*frac); label=f'{v/1e9:.2g}B' if v>=1e9 else f'{v/1e6:.3g}M' if v>=1e6 else f'{v/1e3:.3g}K' if v>=1e3 else f'{v:.0f}'
        draw.line((left,y,right,y),fill=grid); txt(left-10,y,label,'rm')
    width=max(1,min(18,int((5 if intraday else 1)*(right-left)/max(1,xmax-xmin)*.70))); previous=None
    for pos,label,price,vol in points:
        x,y=xpos(pos),round(base-(price-low)/(high-low)*(base-top)); draw.rectangle((x-width//2,round(vbase-(vbase-vtop)*vol/max(1,vmax)),x+(width-1)//2,vbase),fill=vol_ink)
        if previous and (not intraday or pos-previous[0]<=5): draw.line((previous[1],previous[2],x,y),fill=price_ink,width=3)
        if len(points)<90 or not previous or (intraday and pos-previous[0]>5): draw.ellipse((x-3,y-3,x+3,y+3),fill=price_ink)
        previous=pos,x,y
    last_tick=-1000
    for i,(pos,label,_,_) in enumerate(points):
        x=xpos(pos)
        if (i in (0,len(points)-1) or (x-last_tick>=170 and right-x>=160)) and x-last_tick>=95: txt(x,563,label,'mm'); last_tick=x
    txt(right,601,('ساعت تهران' if intraday else 'تاریخ شمسی | جلسات معاملاتی') if persian else ('Tehran time' if intraday else 'Solar Hijri / trading sessions'),'rm')
    # Keep the channel identity on the exported image, including forwarded/saved copies.
    try: brand_font=ImageFont.truetype('DejaVuSans.ttf',17)
    except OSError: brand_font=ImageFont.load_default()
    draw.text((left,601),'@NabzTablo',font=brand_font,fill='#568096',anchor='lm')
    out=BytesIO(); image.save(out,format='PNG'); return out.getvalue()


def chart_caption(symbol,period,intraday,mode,notes):
    kind='پنج‌دقیقه‌ای' if intraday else 'تعدیل‌شده' if mode=='adj' else 'تعدیل‌نشده'
    routine={
        'بخشی از جلسات از داده ذخیره‌شده همین نماد تکمیل شد.',
        'آمار امروز تا آخرین به‌روزرسانی تابلو است؛ حافظه لحظه‌ای حداکثر دو دقیقه اعتبار دارد.'
    }
    warnings=list(dict.fromkeys(line.strip() for note in notes for line in note.splitlines()
                               if line.strip() and line.strip() not in routine))
    heading=f'📊 {symbol} | نمودار {kind}\n{period}'
    footer='نبض تابلو؛ رصد هوشمند معاملات بورس\n📡 @NabzTablo\n🤖 @tsetmc_monitor_mr_bot'
    detail='\n'.join('⚠️ '+line for line in warnings)
    # Reserve room for branding even with many source warnings (Telegram caption limit).
    budget=980-len(heading)-len(footer)-4
    if len(detail)>budget: detail=detail[:max(0,budget-1)]+'…'
    return '\n\n'.join(part for part in (heading,detail,footer) if part)


def chart_reply(conn,job):
    symbol,code=chart_instrument(job['symbol'],conn); first,last=(datetime.strptime(job[k],'%Y%m%d').date() for k in ('first','last')); intraday=first==last; mode=job['mode']
    a,b=(fa_num(jalali_date(d)) for d in (first,last)); period=a if intraday else f'{a} تا {b}'; title=f'📊 {symbol} | {period}'
    daily,notes,latest=chart_daily(conn,symbol,code,first,last,tehran_now().date())
    if intraday:
        day=int(job['first']); price,volume=daily.get(day,(None,None)); buckets,note=chart_intraday(conn,symbol,code,day,volume,latest)
        if note: notes.append(note)
        if not buckets: return None,'\n'.join([title,'نمودار پنج‌دقیقه‌ای معتبر در دسترس نیست.']+notes)
        # A complete intraday series needs no routine coverage explanation.
        if volume and sum(v for _,v in buckets.values())==volume:
            notes=['\n'.join(line for line in n.splitlines() if not line.startswith('پوشش حجم رسمی:')) for n in notes]
        points=[(m,f'{m//60:02d}:{m%60:02d}',p,v) for m,(p,v) in sorted(buckets.items())]
    else:
        if mode=='adj': daily,extra=chart_adjusted(code,daily,first,last,conn,symbol); notes+=extra
        if not daily: return None,'\n'.join([title,'داده روزانه معتبر پیدا نشد.']+notes)
        points=[(i,jalali_date(datetime.strptime(str(day),'%Y%m%d')),p,v) for i,(day,(p,v)) in enumerate(sorted(daily.items()))]
        # Ordinary non-trading days at either edge do not need a coverage notice.
        actual_first=datetime.strptime(str(min(daily)),'%Y%m%d').date()
        actual_last=datetime.strptime(str(max(daily)),'%Y%m%d').date()
        if ((actual_first-first).days>7 or (last-actual_last).days>7 or
                any('تأیید نشد' in n or 'فاقد قیمت' in n or 'ناقص' in n or 'قدیمی' in n or 'تعدیلات جدید' in n for n in notes)):
            notes.append('بازه دارای داده: '+fa_num(points[0][1])+' تا '+fa_num(points[-1][1]))
    return chart_png(points,intraday,symbol,period,mode),chart_caption(symbol,period,intraday,mode,notes)


def chart_send_photo(uid,photo,caption):
    try:
        with telegram_session() as session:
            res=session.post(f'https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendPhoto',data={'chat_id':str(uid),'caption':caption[:1024]},files={'photo':('chart.png',photo,'image/png')},timeout=30)
            return res.ok and res.json().get('ok')
    except (ValueError,requests.RequestException): return False


def bot_chart_worker(stop):
    conn=connect_db()
    try:
        while not stop.is_set():
            try:
                job=conn.execute('SELECT * FROM bot_chart_jobs WHERE done=0 AND retry_after<=? ORDER BY rowid LIMIT 1',(time.time(),)).fetchone()
                if not job: stop.wait(1); continue
                reset_api_status()
                uid=job['user_id']
                if not chart_allowed(conn,uid): delivered=True
                else:
                    try: photo,caption=chart_reply(conn,job)
                    except ChartMessage as exc: photo,caption=None,str(exc)
                    except Exception as exc: print('Private chart failed:',type(exc).__name__); photo,caption=None,'دریافت یا رسم نمودار ممکن نشد. دوباره از /chart تلاش کنید.'
                    if stop.is_set(): break
                    if not chart_allowed(conn,uid): delivered=True
                    elif photo:
                        delivered=chart_send_photo(uid,photo,caption)
                        if not delivered and job['attempts']>=2: delivered=bot_send(uid,'ارسال تصویر موفق نبود. /chart را دوباره بزنید.')
                    else: delivered=bot_send(uid,caption)
                with conn:
                    attempts=job['attempts']+1
                    conn.execute('UPDATE bot_chart_jobs SET done=?,attempts=?,retry_after=? WHERE user_id=? AND request_id=?',(int(bool(delivered) or attempts>=3),attempts,time.time()+15*attempts,uid,job['request_id']))
                    conn.execute('DELETE FROM bot_chart_jobs WHERE done=1 AND created<?',(time.time()-172800,))
            except Exception as exc: conn.rollback(); print('Chart worker:',type(exc).__name__); stop.wait(2)
    finally: conn.close()


def bot_callback(conn, callback):
    actor = callback.get("from") or {}
    msg = callback.get("message") or {}
    if str(callback.get("data", "")).startswith("a:"):
        if bot_is_admin(actor.get("id")): chart_clear(conn,int(actor["id"]))
        bot_admin_callback(conn, callback)
        return
    if (msg.get("chat") or {}).get("type") != "private":
        return
    uid = bot_user_upsert(conn, actor)
    if not uid:
        return
    data = str(callback.get("data") or "")
    menu_id = msg.get("message_id")
    bot_api("answerCallbackQuery", {"callback_query_id": callback.get("id")})
    if data == "p:chart" or data.startswith("p:cc:"):
        chart_callback(conn,uid,data,menu_id,str(callback.get("id") or "")); return
    chart_clear(conn,uid)
    if data == "p:member":
        bot_welcome(conn, uid, menu_id, force_check=True)
    elif data == "p:menu:home":
        bot_welcome(conn, uid, menu_id)
    elif data == "p:menu:symbols":
        bot_symbols_menu(conn, uid, menu_id)
    elif data == "p:menu:alerts":
        bot_alerts_menu(conn, uid, menu_id)
    elif data == "p:menu:settings":
        bot_settings(conn, uid, menu_id)
    elif data == "p:contact":
        if bot_is_admin(uid): bot_send(uid,"برای تست تماس از حساب عضو استفاده کنید."); return
        conn.execute("UPDATE bot_users SET contact_mode=1 WHERE user_id=?", (uid,))
        conn.commit()
        bot_send(uid, "✉️ پیامتان را برای مدیر بنویسید و ارسال کنید.\n"
                 "متن یا عکس، فایل و پیام صوتی قابل ارسال است.\n"
                 "برای لغو، /cancel را بفرستید.")
    elif data == "p:quick":
        # One tap: every alert type on, then straight to choosing symbols.
        conn.executemany("INSERT OR IGNORE INTO bot_user_categories VALUES(?,?)",
                         [(uid, category) for category in BOT_ALERT_CATEGORIES])
        conn.execute("UPDATE bot_users SET enabled=1 WHERE user_id=? AND blocked=0", (uid,))
        conn.commit()
        bot_symbols_menu(conn, uid, menu_id, "⚡ همه‌ی انواع هشدار فعال شد؛ حالا نمادهایتان را انتخاب کنید.")
    elif data in ("p:pause", "p:resume"):
        conn.execute("UPDATE bot_users SET enabled=? WHERE user_id=?", (1 if data == "p:resume" else 0, uid))
        conn.commit()
        bot_welcome(conn, uid, menu_id)
    elif data == "p:help":
        bot_present(uid, bot_help_text(), [[{"text": "🏠 منوی اصلی", "callback_data": "p:menu:home"}]],
                    menu_id, "HTML")
    elif data.startswith("p:s:"):
        value = data[4:]
        if value == "all":
            conn.executemany("INSERT OR IGNORE INTO bot_user_symbols VALUES(?,?)",
                             [(uid, symbol) for symbol in SYMBOLS])
        elif value == "none":
            conn.execute("DELETE FROM bot_user_symbols WHERE user_id=?", (uid,))
        elif value in SYMBOLS:
            bot_toggle(conn, uid, "bot_user_symbols", "symbol", value)
        conn.commit()
        bot_symbols_menu(conn, uid, menu_id)
    elif data.startswith("p:t:"):
        value = data[4:]
        if value == "all":
            conn.executemany("INSERT OR IGNORE INTO bot_user_categories VALUES(?,?)",
                             [(uid, category) for category in BOT_ALERT_CATEGORIES])
        elif value == "none":
            conn.execute("DELETE FROM bot_user_categories WHERE user_id=?", (uid,))
        elif value in BOT_ALERT_CATEGORIES:
            bot_toggle(conn, uid, "bot_user_categories", "category", value)
        conn.commit()
        bot_alerts_menu(conn, uid, menu_id)


def bot_contact_send(conn, uid, message):
    if bot_is_admin(uid): return
    if not admin_inbox():
        bot_send(uid, "ارتباط با مدیر فعلاً در دسترس نیست."); return
    user = conn.execute("SELECT * FROM bot_users WHERE user_id=?", (uid,)).fetchone()
    now = time.time()
    mid = message.get("message_id")
    if not mid: return
    existing = conn.execute("SELECT id FROM bot_tickets_v4 WHERE user_id=? AND source_message_id=?", (uid,mid)).fetchone()
    if existing: return
    if user["blocked"]:
        bot_send(uid, "امکان ارسال پیام برای این حساب غیرفعال است."); return
    if now-user["last_contact"] < 12:
        bot_send(uid, "لطفاً بین دو پیام حداقل ۱۲ ثانیه فاصله بگذارید."); return
    if conn.execute("SELECT COUNT(*) FROM bot_tickets_v4 WHERE user_id=? AND created>=?", (uid,now-86400)).fetchone()[0] >= 15:
        bot_send(uid, "سهمیه پیام‌های امروز تکمیل شده است."); return
    kind = next((k for k in ("photo","document","voice","video","audio","animation","sticker","video_note") if message.get(k)), "text")
    text = str(message.get("text") or message.get("caption") or "")[:2800]
    if kind == "text" and not text:
        bot_send(uid, "لطفاً متن، عکس، فایل یا پیام صوتی بفرستید."); return
    cur = conn.execute("INSERT INTO bot_tickets_v4(user_id,source_message_id,created,kind,body) VALUES(?,?,?,?,?)", (uid,mid,now,kind,text))
    ticket = cur.lastrowid
    conn.execute("UPDATE bot_users SET contact_mode=0,last_contact=? WHERE user_id=?", (now,uid))
    conn.commit()
    bot_send(uid, f"✅ پیام شما ثبت شد. شماره پیگیری: {ticket}؛ پس از تحویل به صندوق مدیر بررسی می‌شود.", bot_home_buttons())


def admin_inbox():
    # Never put personal data in the public market channel.
    if ADMIN_INBOX_ID and ADMIN_INBOX_ID.startswith("-100") and ADMIN_INBOX_ID != TELEGRAM_CHANNEL_ID:
        return ADMIN_INBOX_ID
    return None


def admin_buttons(ticket, status="open"):
    if status == "closed":
        return [[{"text":"🔓 بازگشایی","callback_data":f"a:reopen:{ticket}"},
                 {"text":"📜 تاریخچه","callback_data":f"a:history:{ticket}"}]]
    if status == "confirm":
        return [[{"text":"تأیید بستن","callback_data":f"a:confirm:{ticket}"},
                 {"text":"لغو","callback_data":f"a:keep:{ticket}"}]]
    return [[{"text":"↩️ پاسخ به کاربر","callback_data":f"a:reply:{ticket}"},
             {"text":"✅ رسیدگی شد","callback_data":f"a:close:{ticket}"}],
            [{"text":"📜 تاریخچه","callback_data":f"a:history:{ticket}"}]]


def bot_admin_callback(conn, cb):
    actor = (cb.get("from") or {}).get("id")
    msg = cb.get("message") or {}
    chat = str((msg.get("chat") or {}).get("id", ""))
    def answer(text):
        bot_api("answerCallbackQuery", {"callback_query_id": cb.get("id"), "text":text})
    if not bot_is_admin(actor) or chat != admin_inbox():
        answer("فقط مدیر مجاز است."); return
    parts = str(cb.get("data", "")).split(":")
    if len(parts)!=3 or not parts[2].isdigit(): return
    ticket = int(parts[2]); row = conn.execute("SELECT * FROM bot_tickets_v4 WHERE id=?", (ticket,)).fetchone()
    if not row or row["header_id"] != msg.get("message_id") or row["status"] == "pending":
        answer("پیام هنوز آماده نیست."); return
    action = parts[1]
    def buttons(status):
        bot_api("editMessageReplyMarkup", {"chat_id":chat,"message_id":row["header_id"],
            "reply_markup":json.dumps({"inline_keyboard":admin_buttons(ticket,status)},ensure_ascii=False)})
    if action == "history":
        bot_ticket_history(conn, actor, ticket); answer("تاریخچه در پی‌وی بات"); return
    if action == "reopen" and row["status"] == "closed":
        conn.execute("UPDATE bot_tickets_v4 SET status='open' WHERE id=?",(ticket,)); conn.commit()
        buttons("open"); answer("بازگشایی شد"); return
    if row["status"] == "closed": answer("ابتدا پیام را بازگشایی کنید."); return
    if action == "reply":
        active = conn.execute("SELECT ticket_id FROM bot_admin_reply_state_v4 WHERE admin_id=?",(actor,)).fetchone()
        if active:
            answer("پاسخ همین پیام در پی‌وی باز است." if active[0]==ticket else "ابتدا پاسخ قبلی را ارسال یا /cancelreply کنید."); return
        prompt = bot_send(actor, f"✍️ پاسخ پیام شماره {ticket} را همین‌جا بنویسید؛ نیازی به Reply نیست. برای لغو /cancelreply را بزنید.")
        if prompt:
            conn.execute("INSERT OR REPLACE INTO bot_admin_reply_state_v4 VALUES(?,?,?)",(actor,ticket,prompt["result"]["message_id"]))
            conn.execute("UPDATE bot_users SET contact_mode=0 WHERE user_id=?",(actor,)); conn.commit()
            answer("به پی‌وی بات بروید.")
        else: answer("ابتدا پی‌وی بات را باز کنید.")
    elif action == "close":
        meta_set(conn, f"ticket_close_confirm:{ticket}", "1")
        buttons("confirm"); answer("بستن پیام را تأیید کنید.")
    elif action == "keep":
        meta_set(conn, f"ticket_close_confirm:{ticket}", "0")
        buttons(row["status"]); answer("لغو شد.")
    elif action == "confirm":
        if meta_get(conn, f"ticket_close_confirm:{ticket}") != "1": answer("ابتدا رسیدگی شد را بزنید."); return
        meta_set(conn, f"ticket_close_confirm:{ticket}", "0")
        conn.execute("UPDATE bot_tickets_v4 SET status='closed' WHERE id=?", (ticket,))
        conn.execute("DELETE FROM bot_admin_reply_state_v4 WHERE ticket_id=?", (ticket,)); conn.commit()
        buttons("closed"); answer("رسیدگی شد.")


def bot_ticket_history(conn, uid, ticket):
    if not bot_is_admin(uid): return
    row = conn.execute("SELECT * FROM bot_tickets_v4 WHERE id=?",(ticket,)).fetchone()
    if not row: bot_send(uid,"پیام یافت نشد."); return
    lines = [f"📜 تاریخچه پیام {ticket} | کاربر {row['user_id']} | وضعیت: {row['status']}",
             f"کاربر ({row['kind']}): {row['body'] or 'پیوست در صندوق مدیریت'}"]
    for r in conn.execute("SELECT * FROM bot_ticket_replies_v4 WHERE ticket_id=? ORDER BY created",(ticket,)):
        stamp=datetime.fromtimestamp(r['created'],TEHRAN_TZ)
        lines.append(f"مدیر | {jalali_date(stamp)} {stamp:%H:%M} | {r['kind']}: {r['body'] or 'پیوست'}")
    for part in split_telegram_text("\n\n".join(lines)): bot_send(uid,part)


def bot_admin_inbox_worker(conn):
    dest = admin_inbox()
    if not dest: return
    now = time.time()
    row = conn.execute("SELECT * FROM bot_tickets_v4 WHERE status='pending' AND next_retry<=? ORDER BY id LIMIT 1", (now,)).fetchone()
    if row:
        tid = row["id"]
        user = conn.execute("SELECT first_name,username FROM bot_users WHERE user_id=?", (row["user_id"],)).fetchone()
        ts = datetime.fromtimestamp(row["created"], TEHRAN_TZ)
        conn.execute("UPDATE bot_tickets_v4 SET next_retry=? WHERE id=?", (now+30,tid)); conn.commit()
        if not row["header_id"]:
            ident = ("@"+user["username"]) if user and user["username"] else "بدون نام کاربری"
            header = f"📩 پیام جدید | شماره {tid}\n👤 {(user['first_name'] or 'کاربر') if user else 'کاربر'} ({ident})\nشناسه: {row['user_id']}\n🕒 {jalali_date(ts)} — {ts:%H:%M}\n\n{row['body'] or 'پیوست در پیام بعدی'}"
            sent = bot_send(dest,header,admin_buttons(tid))
            if not sent: return
            conn.execute("UPDATE bot_tickets_v4 SET header_id=? WHERE id=?", (sent["result"]["message_id"],tid)); conn.commit()
        if row["kind"] != "text" and not row["media_id"]:
            media = bot_api("copyMessage", {"chat_id":dest,"from_chat_id":row["user_id"],"message_id":row["source_message_id"]})
            if not media: return
            conn.execute("UPDATE bot_tickets_v4 SET media_id=? WHERE id=?", (media["result"]["message_id"],tid)); conn.commit()
        conn.execute("UPDATE bot_tickets_v4 SET status='open' WHERE id=?", (tid,))
        conn.execute("INSERT INTO bot_contact_log(user_id,created_at,content_type,success) VALUES(?,?,?,1)",(row["user_id"],row["created"],row["kind"]))
        conn.commit()
    event = conn.execute("SELECT * FROM bot_admin_events_v4 WHERE sent=0 AND next_retry<=? ORDER BY rowid LIMIT 1", (now,)).fetchone()
    if event:
        conn.execute("UPDATE bot_admin_events_v4 SET next_retry=? WHERE event_key=?", (now+60,event["event_key"])); conn.commit()
        if bot_send(dest,event["body"]):
            conn.execute("UPDATE bot_admin_events_v4 SET sent=1 WHERE event_key=?", (event["event_key"],)); conn.commit()


def latest_report():
    # Filename date first; prefer final for the same session. Ignore incomplete/corrupt files.
    candidates = []
    for p in APP_DIR.glob("TSETMC_*.xlsx"):
        m = re.fullmatch(r"TSETMC_(FINAL|HEAVY|LIVE)_(\d{8})_(\d{4,6})\.xlsx", p.name)
        if m: candidates.append((m[2], m[1]=="FINAL",m[3].ljust(6,"0"),p))
    for _,_,_,p in sorted(candidates,reverse=True):
        try:
            with zipfile.ZipFile(p) as z:
                if "xl/workbook.xml" in z.namelist() and z.testzip() is None: return p
        except (OSError,zipfile.BadZipFile): pass
    return None


def admin_report(conn, uid, msg):
    mid = msg.get("message_id")
    if mid is None: return
    if conn.execute("SELECT 1 FROM bot_report_requests_v4 WHERE user_id=? AND message_id=?", (uid,mid)).fetchone(): return
    path = latest_report()
    if not path:
        bot_send(uid,"هیچ گزارش معتبر ذخیره‌شده‌ای در سرور پیدا نشد."); return
    # Mark before network call: duplicate updates cannot send a second Excel.
    conn.execute("INSERT INTO bot_report_requests_v4 VALUES(?,?,?)", (uid,mid,time.time())); conn.commit()
    date = datetime.strptime(path.name.split("_")[2], "%Y%m%d")
    if not telegram_send_document(path, f"آخرین گزارش موجود | {jalali_date(date)} | {path.name}", chat_id=uid):
        bot_send(uid,"ارسال فایل موفق نبود؛ /report را دوباره بفرستید.")

def bot_admin_reply(conn, uid, message):
    if not bot_is_admin(uid):
        return False
    text = str(message.get("text") or "")
    pending = conn.execute("SELECT s.ticket_id,s.prompt_id,t.user_id FROM bot_admin_reply_state_v4 s JOIN bot_tickets_v4 t ON t.id=s.ticket_id WHERE s.admin_id=?", (uid,)).fetchone()
    if text.strip() in ("/cancelreply", "/cancel") and (pending or text.strip()=="/cancelreply"):
        conn.execute("DELETE FROM bot_admin_reply_state_v4 WHERE admin_id=?", (uid,)); conn.execute("UPDATE bot_users SET contact_mode=0 WHERE user_id=?",(uid,)); conn.commit()
        bot_send(uid,"پاسخ لغو شد."); return True
    if pending and not text.startswith("/"):
        mid = message.get("message_id")
        if not mid: return True
        if conn.execute("SELECT 1 FROM bot_ticket_replies_v4 WHERE admin_id=? AND message_id=?",(uid,mid)).fetchone(): return True
        target = pending["user_id"]
        kind = next((k for k in ("photo","document","voice","video","audio","animation","sticker","video_note") if message.get(k)), "text")
        ok = bool(bot_send(target, "📨 پاسخ مدیر نبض تابلو:\n\n"+text)) if text else bool(bot_api("copyMessage", {"chat_id":target,"from_chat_id":uid,"message_id":mid}))
        if ok:
            conn.execute("INSERT INTO bot_ticket_replies_v4 VALUES(?,?,?,?,?,?)",(pending["ticket_id"],uid,mid,time.time(),kind,text or str(message.get("caption") or "")))
            conn.execute("UPDATE bot_tickets_v4 SET status='answered' WHERE id=?", (pending["ticket_id"],))
            conn.execute("DELETE FROM bot_admin_reply_state_v4 WHERE admin_id=?", (uid,)); conn.commit()
            bot_send(uid,"✅ پاسخ ارسال شد.")
            if admin_inbox(): bot_send(admin_inbox(),f"↩️ به پیام شماره {pending['ticket_id']} پاسخ داده شد.\n"+(text or "پیوست ارسال شد"))
        else: bot_send(uid,"⚠️ پاسخ تحویل نشد؛ دوباره تلاش کنید یا /cancelreply را بزنید.")
        return True

    reply_id = (message.get("reply_to_message") or {}).get("message_id")
    if not reply_id:
        return False
    if not pending and conn.execute("SELECT 1 FROM bot_ticket_replies_v4 WHERE admin_id=? AND message_id=?", (uid,message.get("message_id"))).fetchone(): return True
    row = conn.execute("SELECT user_id FROM bot_admin_replies WHERE admin_message_id=?",
                       (reply_id,)).fetchone()
    if not row:
        return False
    target = row["user_id"]
    text = str(message.get("text") or "")
    if text:
        ok = bool(bot_send(target, "📨 پاسخ مدیر نبض تابلو:\n\n" + text))
    else:
        ok = bool(bot_api("copyMessage", {"chat_id": target, "from_chat_id": uid,
                                           "message_id": message.get("message_id")}))
    bot_send(uid, "✅ پاسخ ارسال شد." if ok else "⚠️ پاسخ ارسال نشد؛ احتمالاً کاربر بات را مسدود کرده است.")
    return True


def bot_handle_message(conn, msg, live_data=None, report_state=None):
    chat = msg.get("chat") or {}
    if chat.get("type") != "private":
        return
    uid = bot_user_upsert(conn, msg.get("from") or {})
    if not uid:
        return
    text = str(msg.get("text") or "").strip()
    if text.startswith("/") and text.split(None,1)[0].split("@",1)[0].lower()=="/chart":
        chart_input(conn,uid,text.split(None,1)[1] if len(text.split(None,1))>1 else "",str(msg.get("message_id") or ""),start=True); return
    if chart_state(conn,uid):
        if text.startswith("/"):
            chart_clear(conn,uid)
            if text.split(None,1)[0].split("@",1)[0].lower()=="/cancel":
                bot_welcome(conn,uid); return
        elif text:
            chart_input(conn,uid,text,str(msg.get("message_id") or "")); return
        else:
            bot_send(uid,"برای نمودار از دکمه‌ها استفاده کنید یا /cancel را بزنید."); return
    if bot_admin_reply(conn, uid, msg):
        return
    command = text.split(None, 1)[0].split("@", 1)[0].lower() if text.startswith("/") else ""
    args = text.split(None, 1)[1].strip() if " " in text else ""
    if bot_is_admin(uid):
        if command == "/saveandstop":
            if not os.getenv("GITHUB_ACTIONS"):
                bot_send(uid,"این دستور ذخیره GitHub فقط در اجرای GitHub فعال است."); return
            bot_send(uid,"درخواست توقف ثبت شد؛ پس از پایان عملیات جاری و بارگذاری دیتابیس، پیام تأیید جداگانه دریافت می‌کنید.")
            (APP_DIR / ".saveandstop").touch()
            SERVICE_STOP.set(); return
        if command == "/reopen" and args.isdigit():
            ticket = int(args)
            row = conn.execute("SELECT header_id,status FROM bot_tickets_v4 WHERE id=?",(ticket,)).fetchone()
            if not row or row["status"] != "closed": bot_send(uid,"پیام بسته‌شده یافت نشد."); return
            conn.execute("UPDATE bot_tickets_v4 SET status='open' WHERE id=?",(ticket,)); conn.commit()
            if row["header_id"] and admin_inbox():
                bot_api("editMessageReplyMarkup", {"chat_id":admin_inbox(),"message_id":row["header_id"],"reply_markup":json.dumps({"inline_keyboard":admin_buttons(ticket)},ensure_ascii=False)})
            bot_send(uid,f"پیام {ticket} بازگشایی شد. /history {ticket}"); return
        if command == "/history" and args.isdigit():
            bot_ticket_history(conn,uid,int(args)); return
        if command == "/stats":
            bot_send(uid, bot_stats(conn)); return
        if command == "/users":
            page = min(100000,max(1,int(args))) if args.isdigit() and len(args)<8 else 1
            rows = conn.execute("SELECT * FROM bot_users ORDER BY last_seen DESC LIMIT 20 OFFSET ?", ((page-1)*20,)).fetchall()
            lines = [f"👥 کاربران | صفحه {page}"]
            for u in rows:
                ts = datetime.fromtimestamp(u["last_seen"],TEHRAN_TZ)
                name = (u["first_name"] or "کاربر")[:60]
                ident = ("@"+u["username"]) if u["username"] else "بدون نام کاربری"
                lines.append(f"{name} | {ident} | {u['user_id']} | {jalali_date(ts)} {ts:%H:%M} | {'فعال' if u['enabled'] and not u['blocked'] else 'متوقف'}")
            bot_send(uid,"\n".join(lines)+(f"\nصفحه بعد: /users {page+1}" if len(rows)==20 else "")); return
        if command == "/inbox":
            rows = conn.execute("SELECT id,user_id,created,status FROM bot_tickets_v4 WHERE status IN ('pending','open') ORDER BY id DESC LIMIT 30").fetchall()
            bot_send(uid,"📩 پیام‌های باز (حداکثر ۳۰ مورد)\n" + ("\n".join(f"#{r['id']} | کاربر {r['user_id']} | {jalali_date(datetime.fromtimestamp(r['created'],TEHRAN_TZ))} | {'در صف تحویل' if r['status']=='pending' else 'بدون پاسخ'}" for r in rows) or "پیام بازی وجود ندارد.")); return
        if command in ("/block", "/unblock") and args.isdigit():
            conn.execute("UPDATE bot_users SET blocked=? WHERE user_id=?",
                         (1 if command == "/block" else 0, int(args)))
            conn.commit(); bot_send(uid, "✅ تغییر وضعیت کاربر ثبت شد."); return
        if command == "/limit":
            parts = args.split()
            if len(parts) == 2 and parts[0].isdigit() and parts[1].lstrip("-").isdigit():
                conn.execute("UPDATE bot_users SET daily_limit=? WHERE user_id=?",
                             (max(-1,int(parts[1])), int(parts[0])))
                conn.commit(); bot_send(uid, "✅ محدودیت روزانه ذخیره شد."); return
        if command == "/report":
            admin_report(conn,uid,msg); return
        if command == "/status":
            if live_data:
                for part in split_telegram_text(build_status_text(conn, live_data)):
                    bot_send(uid, part)
            else:
                path = latest_report()
                bot_send(uid, "داده زنده در حافظه این اجرا موجود نیست. آخرین گزارش: " + (path.name if path else "ناموجود") + "\n/report")
                for part in split_telegram_text(build_status_text(conn, [])):
                    bot_send(uid, part)
            return
    if command in ("/start", "/menu"):
        bot_welcome(conn, uid, name=(msg.get("from") or {}).get("first_name"))
    elif command == "/help":
        bot_send(uid, bot_help_text(), [[{"text": "🏠 منوی اصلی", "callback_data": "p:menu:home"}]], "HTML")
    elif command in ("/symbols", "/shares"):
        bot_symbols_menu(conn, uid)
    elif command in ("/alerts", "/filters"):
        bot_alerts_menu(conn, uid)
    elif command == "/settings":
        bot_settings(conn, uid)
    elif command == "/contact":
        if bot_is_admin(uid): bot_send(uid,"حساب مدیر برای پاسخ‌گویی است؛ برای تست تماس از حساب عضو استفاده کنید."); return
        conn.execute("UPDATE bot_users SET contact_mode=1 WHERE user_id=?", (uid,)); conn.commit()
        bot_send(uid, "✉️ پیامتان را برای مدیر ارسال کنید؛ برای لغو /cancel را بزنید.")
    elif command == "/cancel":
        conn.execute("UPDATE bot_users SET contact_mode=0 WHERE user_id=?", (uid,)); conn.commit()
        bot_send(uid, "ارسال پیام لغو شد.", bot_home_buttons())
    elif command in ("/stop", "/pause"):
        conn.execute("UPDATE bot_users SET enabled=0 WHERE user_id=?", (uid,)); conn.commit()
        bot_send(uid, "🔕 هشدارهای خصوصی شما متوقف شد.\nهر وقت خواستید دوباره فعالش کنید.",
                 [[{"text": "🔔 فعال‌سازی دوباره", "callback_data": "p:resume"}]])
    elif command == "/resume":
        conn.execute("UPDATE bot_users SET enabled=1 WHERE user_id=?", (uid,)); conn.commit()
        bot_send(uid, "🔔 هشدارهای خصوصی فعال شد.\nدریافت پیام به انتخاب نماد، نوع هشدار و عضویت کانال بستگی دارد.",
                 [[{"text": "📋 تنظیمات من", "callback_data": "p:menu:settings"}]])
    elif command == "/privacy":
        bot_send(uid, "🔒 <b>حریم خصوصی</b>\n\nبرای ارائه هشدار شخصی، شناسه تلگرام، انتخاب نمادها، نوع هشدار و زمان استفاده ثبت می‌شود. "
                 "پیام‌های تماس برای مدیر ارسال می‌شوند.\nهشدارها را با /stop متوقف کنید.",
                 [[{"text": "🏠 منوی اصلی", "callback_data": "p:menu:home"}]], "HTML")
    elif not command:
        row = conn.execute("SELECT contact_mode FROM bot_users WHERE user_id=?", (uid,)).fetchone()
        if row and row["contact_mode"]:
            bot_contact_send(conn, uid, msg)
        else:
            symbol = bot_match_symbol(text)
            if symbol:
                bot_toggle(conn, uid, "bot_user_symbols", "symbol", symbol)
                now_on = bool(conn.execute("SELECT 1 FROM bot_user_symbols WHERE user_id=? AND symbol=?",
                                           (uid, symbol)).fetchone())
                bot_send(uid, (f"✅ <b>{html.escape(symbol)}</b> به نمادهای شما اضافه شد." if now_on
                               else f"➖ <b>{html.escape(symbol)}</b> از نمادهای شما حذف شد."),
                         [[{"text": "📈 نمادهای من", "callback_data": "p:menu:symbols"},
                           {"text": "🏠 منوی اصلی", "callback_data": "p:menu:home"}]], "HTML")
            else:
                bot_send(uid, "🤔 متوجه نشدم.\nاز منوی زیر ادامه دهید، یا نام یک نماد را بنویسید.\n"
                              "برای پیام به مدیر /contact را بزنید.", bot_home_buttons())
    else:
        bot_send(uid, "دستور شناخته نشد. 🙈\nاز /help فهرست دستورها را ببینید یا منوی اصلی را باز کنید.",
                 [[{"text": "🏠 منوی اصلی", "callback_data": "p:menu:home"}]])

def handle_telegram_commands(conn, live_data, offset, report_state=None):
    """Only one getUpdates reader is running; resume durable offset after restarts."""
    updates, _ = telegram_get_updates(offset)
    for update in updates:
        try:
            if update.get("callback_query"):
                cb = update["callback_query"]
                cid = str(cb.get("id") or "")
                if not cid or not conn.execute("SELECT 1 FROM bot_callbacks_v4 WHERE callback_id=?",(cid,)).fetchone():
                    bot_callback(conn, cb)
                    if cid:
                        conn.execute("INSERT OR IGNORE INTO bot_callbacks_v4 VALUES(?,?)",(cid,time.time())); conn.commit()
            else:
                msg = update.get("message") or {}
                if msg:
                    bot_handle_message(conn, msg, live_data, report_state)
        except Exception as exc:
            print("Private command processing failed:", exc)
            break
        offset = int(update.get("update_id", 0)) + 1
        meta_set(conn, "personal_bot_update_offset", offset)
        if SERVICE_STOP.is_set(): break
    return offset, live_data


def bot_receipt_categories(text, report):
    """Classify an existing published alert; never alter the channel's content."""
    if report.get("kind") == "eod":
        return ["eod"]
    headline = html.unescape(re.sub(r"<[^>]*>", "", str(text).split("\n", 1)[0]))
    categories = []
    if "حقوقی" in headline:
        categories.append("legal")
    if "حقیقی" in headline:
        if "خرید" in headline:
            categories.append("real_buy")
        if "فروش" in headline:
            categories.append("real_sell")
    if "صف" in headline:
        categories.append("queue")
    if "سفارش" in headline and "صف" not in headline:
        categories.append("order")
    if any(k in headline for k in ("ریزش", "مومنتوم منفی", "تغییر فاز به منفی")):
        categories.append("bearish")
    if "حجم" in headline and ("غیرعادی" in headline or "قابل‌توجه" in headline):
        categories.append("volume")
    return sorted(set(categories) | set(report.get("categories", ())) & set(BOT_ALERT_CATEGORIES))


def bot_expand_channel_receipts(conn):
    """Personal messages are built AFTER public channel delivery, by a separate worker."""
    if not TELEGRAM_CHANNEL_ID:
        return 0
    key = "personal_channel_cursor_v1"
    cursor = meta_get(conn, key)
    if cursor is None:
        latest = conn.execute("SELECT COALESCE(MAX(rowid),0) FROM market_alert_receipts WHERE target=?",
                              (TELEGRAM_CHANNEL_ID,)).fetchone()[0]
        meta_set(conn, key, latest)
        return 0  # First install: never replay the old public archive to new users.
    rows = conn.execute("""SELECT rowid,report_id,symbol,date,text,payload,created
        FROM market_alert_receipts WHERE target=? AND rowid>? ORDER BY rowid LIMIT 20""",
        (TELEGRAM_CHANNEL_ID, int(cursor))).fetchall()
    added = 0
    for row in rows:
        try:
            report = json.loads(row["payload"])
            categories = bot_receipt_categories(row["text"], report)
            if categories and time.time()-row["created"] < PERSONAL_ALERT_MAX_AGE_SECONDS:
                first = html.unescape(re.sub(r"<[^>]*>", "", row["text"].split("<blockquote", 1)[0].split("┈┈",1)[0])).strip()[:2400]
                text = (f"🔔 هشدار اختصاصی {symbol_tag(row['symbol'])}\n{first}\n\n"
                        "📡 جزئیات کامل این هشدار در کانال نبض تابلو:\n"
                        + (f"https://t.me/{TELEGRAM_CHANNEL_USERNAME}" if TELEGRAM_CHANNEL_USERNAME
                           else "کانال نبض تابلو"))
                placeholders = ",".join("?" for _ in categories)
                recipients = conn.execute(f"""SELECT u.user_id, MIN(c.category) AS matched_category FROM bot_users u
                    JOIN bot_user_symbols s ON s.user_id=u.user_id
                    JOIN bot_user_categories c ON c.user_id=u.user_id
                    WHERE u.enabled=1 AND u.blocked=0 AND u.created_at<=?
                      AND s.symbol=? AND c.category IN ({placeholders}) GROUP BY u.user_id""",
                    (row["created"],row["symbol"],*categories)).fetchall()
                for recipient in recipients:
                    conn.execute("""INSERT OR IGNORE INTO bot_personal_outbox
                        (user_id,report_id,symbol,category,text,created_at) VALUES(?,?,?,?,?,?)""",
                        (recipient["user_id"],row["report_id"],row["symbol"],
                         recipient["matched_category"],text,row["created"]))
                    added += 1
            meta_set(conn, key, row["rowid"])
        except Exception as exc:
            print("Personal receipt expansion failed:", exc)
            break
    return added


def bot_deliver_personal_queue(conn):
    now = time.time()
    # Drop stale private messages; never show 9:30 signals as live at 11:30.
    conn.execute("DELETE FROM bot_personal_outbox WHERE created_at<?",
                 (now-PERSONAL_ALERT_MAX_AGE_SECONDS,))
    conn.commit()
    row = conn.execute("""SELECT q.*,u.enabled,u.blocked,u.daily_limit,u.sent_day,u.sent_today
        FROM bot_personal_outbox q JOIN bot_users u ON u.user_id=q.user_id
        WHERE q.retry_after<=? ORDER BY q.id LIMIT 1""", (now,)).fetchone()
    if not row:
        return False
    uid = row["user_id"]
    day = tehran_now().strftime("%Y%m%d")
    sent_today = row["sent_today"] if row["sent_day"] == day else 0
    if (not row["enabled"] or row["blocked"] or
            (row["daily_limit"] >= 0 and sent_today >= row["daily_limit"])):
        conn.execute("DELETE FROM bot_personal_outbox WHERE id=?", (row["id"],)); conn.commit()
        return True
    receipt = conn.execute("SELECT text,payload FROM market_alert_receipts WHERE target=? AND report_id=?",
                           (TELEGRAM_CHANNEL_ID,row["report_id"])).fetchone()
    categories = bot_receipt_categories(receipt["text"], json.loads(receipt["payload"])) if receipt else [row["category"]]
    if receipt and (not conn.execute("SELECT 1 FROM bot_user_symbols WHERE user_id=? AND symbol=?", (uid,row["symbol"])).fetchone()
            or not set(categories).intersection(r[0] for r in conn.execute("SELECT category FROM bot_user_categories WHERE user_id=?", (uid,)))):
        conn.execute("DELETE FROM bot_personal_outbox WHERE id=?", (row["id"],)); conn.commit(); return True
    member = bot_channel_membership(conn, uid)
    if member is None:
        conn.execute("UPDATE bot_personal_outbox SET retry_after=? WHERE id=?", (now+60,row["id"])); conn.commit(); return True
    if member is not True:
        # No unverified alerts; user can subscribe again after joining the channel.
        conn.execute("DELETE FROM bot_personal_outbox WHERE id=?", (row["id"],)); conn.commit()
        return True
    if conn.execute("SELECT 1 FROM bot_personal_sent_v4 WHERE user_id=? AND report_id=?", (uid,row["report_id"])).fetchone():
        conn.execute("DELETE FROM bot_personal_outbox WHERE id=?",(row["id"],)); conn.commit(); return True
    delivered = bool(bot_send(uid, row["text"]))
    if delivered:
        conn.execute("INSERT OR IGNORE INTO bot_personal_sent_v4 VALUES(?,?,?,?,?)", (uid,row["report_id"],row["symbol"],row["category"],time.time()))
        conn.execute("DELETE FROM bot_personal_outbox WHERE id=?", (row["id"],))
        conn.execute("""UPDATE bot_users SET sent_day=?,sent_today=? WHERE user_id=?""",
                     (day, sent_today+1, uid))
    else:
        # Do not block public-channel delivery; retry privately with backoff.
        attempt = row["attempts"] + 1
        conn.execute("UPDATE bot_personal_outbox SET attempts=?,retry_after=? WHERE id=?",
                     (attempt, now+min(300,10*2**min(5,attempt)), row["id"]))
    conn.commit()
    return True


def bot_poll_worker(stop_event, runtime):
    conn = connect_db()
    try:
        offset_raw = meta_get(conn, "personal_bot_update_offset")
        offset = int(offset_raw) if offset_raw else None
        while not stop_event.is_set():
            try:
                offset, _ = handle_telegram_commands(
                    conn, runtime.get("live_data") or [], offset,
                    runtime.get("report_state") or {})
            except Exception as exc:
                print("Personal polling worker error:", exc)
            stop_event.wait(2)
    finally:
        conn.close()


def bot_personal_delivery_worker(stop_event):
    conn = connect_db()
    try:
        while not stop_event.is_set():
            try:
                bot_expand_channel_receipts(conn)
                worked = bot_deliver_personal_queue(conn)
            except Exception as exc:
                print("Personal delivery worker error:", exc)
                worked = False
            stop_event.wait(PERSONAL_SEND_GAP_SECONDS if worked else 2)
    finally:
        conn.close()


def bot_management_worker(stop_event):
    conn = connect_db()
    try:
        while not stop_event.is_set():
            try: bot_admin_inbox_worker(conn)
            except Exception as exc:
                conn.rollback(); print("Management worker:",type(exc).__name__)
            stop_event.wait(3)
    finally: conn.close()


def bot_launch_workers(stop_event, runtime):
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        print("Personal bot inactive: set TELEGRAM_BOT_TOKEN and numeric TELEGRAM_CHAT_ID")
        return []
    conn = connect_db()
    try:
        if meta_get(conn, "personal_channel_cursor_v1") is None:
            meta_set(conn, "personal_channel_cursor_v1", conn.execute(
                "SELECT COALESCE(MAX(rowid),0) FROM market_alert_receipts WHERE target=?",
                (TELEGRAM_CHANNEL_ID,)).fetchone()[0])
    finally: conn.close()
    bot_set_commands()
    threads = [threading.Thread(target=bot_poll_worker, args=(stop_event,runtime), daemon=True,
                                name="nabz-private-commands"),
               threading.Thread(target=bot_personal_delivery_worker, args=(stop_event,), daemon=True,
                                name="nabz-private-alerts"),
               threading.Thread(target=bot_management_worker,args=(stop_event,),daemon=True,name="nabz-management"),
               threading.Thread(target=bot_chart_worker,args=(stop_event,),daemon=True,name="nabz-private-charts")]
    for thread in threads:
        thread.start()
    return threads


def bot_offhours_service():
    """Keep the same bot responsive after close without market calls."""
    conn = connect_db()
    stop = threading.Event()
    runtime = {"live_data": [], "report_state": {}}
    workers = bot_launch_workers(stop, runtime)
    try:
        while True:
            now = tehran_now()
            if now.weekday() not in (3,4) and hhmmss(now) <= MARKET_END_HHMMSS:
                break
            stop.wait(2)
    finally:
        stop.set()
        for worker in workers:
            worker.join(timeout=5)
        conn.close()


def heavy_worker(stop_event, report_state, report_lock):
    """Run heavy collection/report generation every 5 minutes without blocking fast snapshots."""
    conn = connect_db()
    try:
        while not stop_event.is_set():
            started = time.time()
            out = APP_DIR / f"TSETMC_HEAVY_{tehran_now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            try:
                path, _ = run_once(conn, out)
                with report_lock:
                    report_state["path"] = str(path)
                    report_state["ts"] = time.time()
                print(f"Heavy refresh ready: {Path(path).name}")
            except Exception as e:
                print("Heavy refresh failed:", e)

            elapsed = time.time() - started
            wait_for = max(5, HEAVY_REFRESH_SECONDS - elapsed)
            stop_event.wait(wait_for)
    finally:
        conn.close()


def collector_main(shared_runtime=None):
    print("=" * 58)
    print(f"TSETMC AUTOMATIC COLLECTOR {COLLECTOR_VERSION} — FAST 30s / HEAVY 5m")
    print("=" * 58)
    print("Local DB:", DB_PATH)
    print("Iran proxies configured:", len(TSETMC_PROXIES))
    print("Fast interval:", SNAPSHOT_SECONDS, "sec")
    print("Heavy interval:", HEAVY_REFRESH_SECONDS, "sec")

    conn = connect_db()
    stop_event = threading.Event()
    report_state = {"path": None, "ts": 0.0}
    report_lock = threading.Lock()
    heavy_thread = None
    bot_workers = []
    runtime = shared_runtime if shared_runtime is not None else {"live_data": [], "report_state": report_state}
    runtime["report_state"] = report_state
    try:
        if shared_runtime is None:
            sync_project_history(conn)
        live_data = []
        last_fast_time = 0.0
        if shared_runtime is None:
            bot_workers = bot_launch_workers(stop_event, runtime)
        # No startup/test notification is posted to the channel.
        print("Collector initialized; private bot and channel delivery are independent.")

        while not SERVICE_STOP.is_set():
            now = tehran_now()
            clock = hhmmss(now)

            if clock < MARKET_START_HHMMSS:
                time.sleep(3)
                continue

            if clock > MARKET_END_HHMMSS:
                break

            if heavy_thread is None:
                heavy_thread = threading.Thread(
                    target=heavy_worker,
                    args=(stop_event, report_state, report_lock),
                    daemon=True,
                    name="tsetmc-heavy",
                )
                heavy_thread.start()

            # Fast snapshot cadence is measured from cycle start, not cycle end.
            now_ts = time.time()
            if now_ts - last_fast_time >= SNAPSHOT_SECONDS:
                last_fast_time = now_ts
                try:
                    live_data = run_fast_snapshot(conn)
                    runtime["live_data"] = live_data
                except Exception as e:
                    print("Fast cycle failed:", e)
                    telegram_send_message(f"هشدار Fast Collector: {e}")

            # Bot commands and personal messages are polled in another thread.
            time.sleep(2)

        stop_event.set()
        if heavy_thread is not None:
            heavy_thread.join()
        if SERVICE_STOP.is_set():
            return

        final_path = APP_DIR / f"TSETMC_FINAL_{tehran_now().strftime('%Y%m%d_%H%M')}.xlsx"
        final_live = live_data
        report_complete = False
        try:
            final_path, final_live = run_once(conn, final_path)
            report_complete = True
        except Exception as e:
            print("Final report failed:", e)
            with report_lock:
                fallback = report_state.get("path")
            final_path = fallback if fallback and Path(fallback).exists() else None

        if SERVICE_STOP.is_set(): return
        deliver_end_of_day_reports(
            conn, final_live, report_path=final_path, report_complete=report_complete
        )
        runtime["live_data"] = final_live
        if final_path and Path(final_path).exists():
            runtime["report_state"]["path"] = str(final_path)
        day = tehran_now().strftime("%Y%m%d")
        meta_set(conn,"v4_market_finished",day)
        # One last delivery attempt before the process exits.
        retry_market_outbox(conn)

        print("Collector finished for today.")
    finally:
        stop_event.set()
        if heavy_thread is not None and heavy_thread.is_alive():
            heavy_thread.join()
        for worker in bot_workers:
            worker.join(timeout=5)
        conn.close()


def persistent_service():
    # Linux file lock prevents duplicate local getUpdates processes. Disable GitHub separately.
    import fcntl
    APP_DIR.mkdir(parents=True,exist_ok=True)
    with open(APP_DIR / ".nabz-service.lock", "a") as lock:
        try: fcntl.flock(lock,fcntl.LOCK_EX|fcntl.LOCK_NB)
        except BlockingIOError: raise SystemExit("Another Nabz service already owns this database")
        if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID.isdigit() or not TELEGRAM_CHANNEL_ID:
            raise SystemExit("Telegram token, numeric private admin ID and channel ID required")
        if not admin_inbox(): raise SystemExit("Set a separate private TELEGRAM_ADMIN_INBOX_ID")
        info = bot_api("getChat", {"chat_id":ADMIN_INBOX_ID})
        if not info or info["result"].get("type") != "channel" or info["result"].get("username") or info["result"].get("active_usernames"):
            raise SystemExit("Management destination must be a private channel; verify bot administrator access")
        public = bot_api("getChat", {"chat_id":TELEGRAM_CHANNEL_ID})
        if not public or public["result"].get("id") == info["result"].get("id"):
            raise SystemExit("Cannot verify separate market and management channels")
        me = bot_api("getMe")
        member = bot_api("getChatMember", {"chat_id":ADMIN_INBOX_ID,"user_id":me["result"]["id"]}) if me else None
        if not member or member["result"].get("status") != "administrator" or not member["result"].get("can_post_messages"):
            raise SystemExit("Bot must be administrator with post permission in the private channel")
        wh = bot_api("getWebhookInfo")
        if not wh or wh["result"].get("url"):
            raise SystemExit("Active webhook or unable to verify webhook; do not run two receivers")
        signal.signal(signal.SIGTERM, lambda *_: SERVICE_STOP.set())
        signal.signal(signal.SIGINT, lambda *_: SERVICE_STOP.set())
        conn = connect_db()
        runtime = {"live_data":[],"report_state":{}}
        workers = bot_launch_workers(SERVICE_STOP,runtime)
        market = None
        history_thread = None
        try:
            while not SERVICE_STOP.is_set():
                now = tehran_now(); day = now.strftime("%Y%m%d"); clock = hhmmss(now)
                if now.weekday() in (3,4) or not 73000 <= clock < 220000:
                    break
                trading = now.weekday() not in (3,4) and day not in os.getenv("NABZ_MARKET_HOLIDAYS", "").split(",")
                if trading and history_thread is None:
                    history_thread = threading.Thread(target=project_history_worker,name="nabz-history-sync")
                    history_thread.start()
                if trading and MARKET_START_HHMMSS <= clock <= MARKET_END_HHMMSS and meta_get(conn,"v4_market_finished") != day and (market is None or not market.is_alive()):
                    market = threading.Thread(target=collector_main,args=(runtime,),name="nabz-market")
                    market.start()
                # Allow end-of-day alert delivery time; report when session actually ended.
                if meta_get(conn,"v4_market_finished") == day and clock >= 124000 and (market is None or not market.is_alive()):
                    key = "daily:"+day
                    if not conn.execute("SELECT 1 FROM bot_admin_events_v4 WHERE event_key=?",(key,)).fetchone():
                        conn.execute("INSERT OR IGNORE INTO bot_admin_events_v4(event_key,body) VALUES(?,?)", (key, "📅 گزارش روزانه | "+jalali_date(now)+"\n"+bot_stats(conn))); conn.commit()
                SERVICE_STOP.wait(3)
        finally:
            SERVICE_STOP.set()
            if market: market.join()
            if history_thread: history_thread.join()
            for worker in workers: worker.join()
            conn.close()


def main():
    if COLLECTOR_MODE and COLLECTOR_CONTINUOUS:
        persistent_service(); return
    if COLLECTOR_MODE:
        collector_main(); return
    conn = connect_db()
    try:
        sync_project_history(conn)
        output_path, _ = run_once(conn)
        print("Output:", output_path)
    finally: conn.close()


if __name__ == "__main__":
    main()
