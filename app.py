# -*- coding: utf-8 -*-
"""
Alocom Traffic & Attendance Reporter — Windows 10 Desktop Edition
نسخهٔ دسکتاپ سبک و سریع برای ویندوز ۱۰ (مبتنی بر API الوکام v1)

ویژگی‌ها:
- گزارش فاکتور (مدت اتصال در زنگ‌ها) با شیت‌های خام، محاسبه، پارامترها، زنگ‌ها و مجموع زنگ‌ها + فرمول‌های زنده اکسل
- گزارش تردد رویداد (۱۶ ستون استاندارد) با فیلتر تاریخ
- ذخیره‌سازی امن کلید API با رمزنگاری بومی ویندوز (DPAPI)
- دریافت موازی و سریع صفحات API با تلاش مجدد خودکار و حافظهٔ موقت ۱۰ دقیقه‌ای
"""

import base64
import csv
import ctypes
import ctypes.wintypes
import hashlib
import io
import json
import logging
from logging.handlers import RotatingFileHandler
import os
import re
import shutil
import socket
import subprocess
import sys
import threading
import time
import urllib.parse
import webbrowser
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import date, datetime, timezone, timedelta
from functools import lru_cache
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

import jdatetime
import openpyxl
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
import requests
from requests.adapters import HTTPAdapter

try:
    from zoneinfo import ZoneInfo
    TEHRAN_TZ = ZoneInfo("Asia/Tehran")
except Exception:
    TEHRAN_TZ = timezone(timedelta(hours=3, minutes=30))

APP_NAME = "AlocomReporter"
APP_VERSION = "3.11.4"
GITHUB_REPO = "AllamehHelli/AlocomReporter"
GITHUB_LATEST_RELEASE_URL = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"
ALOCOM_BASE_URL = "https://panel.alocom.co/api/v1"

GOOGLE_AUTH_URL = "https://accounts.google.com/o/oauth2/v2/auth"
GOOGLE_TOKEN_URL = "https://oauth2.googleapis.com/token"
GOOGLE_DRIVE_UPLOAD_URL = "https://www.googleapis.com/upload/drive/v3/files"
GOOGLE_DRIVE_FILES_URL = "https://www.googleapis.com/drive/v3/files"
GOOGLE_OAUTH_SCOPE = "https://www.googleapis.com/auth/drive.file"

LOGS_PAGE_SIZE = 500
EVENTS_PAGE_SIZE = 500
DEFAULT_PARALLEL_REQUESTS = 8
MAX_RETRIES = 3
CACHE_TTL_SECONDS = 600

INVOICE_MAX_BELLS = 10
INVOICE_LIST_LIMIT = 40
SH_RAW = "خام"
SH_CALC = "محاسبه"
SH_PARAMS = "پارامترها"
SH_TOTAL = "مجموع زنگ‌ها"
FMT_DURATION = "[h]:mm:ss"
FMT_CLOCK = "hh:mm:ss"

NOTE_CAPPED = "جمع از طول زنگ بیشتر شد و محدود شد."
NOTE_OVER60 = "بیش از ۶۰ ثانیه اضافه؛ به مدیر داده ارجاع شود."
NOTE_INCOMPLETE = "اتصال بدون خروج داخل زنگ (زمانش صفر)."
NOTE_NEGATIVE = "خروج قبل از ورود ثبت شده (زمانش صفر)."
NOTE_DUPLICATE = "ردیف تکراری دارد."

REPORT_HEADERS = [
    "نام",
    "نام خانوادگی",
    "نام کاربری",
    "شماره تماس",
    "نقش",
    "نام رویداد",
    "نوع رویداد",
    "تاریخ ورود (شمسی)",
    "ساعت ورود",
    "ساعت خروج",
    "مدت اتصال (دقیقه)",
    "مدت اتصال (HH:MM:SS)",
    "آی‌پی",
    "دستگاه",
    "سیستم‌عامل",
    "مرورگر",
]
COL_JALALI_DATE = 7


# ==================== مسیرها و تنظیمات امن ====================

def get_base_dir() -> Path:
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS)
    return Path(__file__).resolve().parent


def get_app_data_dir() -> Path:
    base = os.environ.get("APPDATA") or str(Path.home())
    p = Path(base) / APP_NAME
    p.mkdir(parents=True, exist_ok=True)
    return p


def get_default_output_dir() -> Path:
    docs = Path.home() / "Documents" / "AlocomReports"
    try:
        docs.mkdir(parents=True, exist_ok=True)
        return docs
    except Exception:
        fallback = get_app_data_dir() / "Reports"
        fallback.mkdir(parents=True, exist_ok=True)
        return fallback


LOG_DIR = get_app_data_dir() / "logs"
LOG_DIR.mkdir(parents=True, exist_ok=True)
LOG_FILE = LOG_DIR / "alocom_reporter.log"

logger = logging.getLogger(APP_NAME)
logger.setLevel(logging.INFO)
if not logger.handlers:
    _fh = RotatingFileHandler(LOG_FILE, maxBytes=2 * 1024 * 1024, backupCount=5, encoding="utf-8")
    _fh.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(threadName)s: %(message)s"))
    logger.addHandler(_fh)


def _sys_excepthook(exc_type, exc_value, exc_tb):
    if issubclass(exc_type, KeyboardInterrupt):
        sys.__excepthook__(exc_type, exc_value, exc_tb)
        return
    logger.critical("Unhandled exception", exc_info=(exc_type, exc_value, exc_tb))


def _thread_excepthook(args):
    logger.critical("Unhandled thread exception in %s", args.thread.name if args.thread else "unknown",
                    exc_info=(args.exc_type, args.exc_value, args.exc_traceback))


sys.excepthook = _sys_excepthook
threading.excepthook = _thread_excepthook


class DATA_BLOB(ctypes.Structure):
    _fields_ = [("cbData", ctypes.wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]


def dpapi_encrypt(plaintext: str) -> str:
    """رمزنگاری امن با Windows DPAPI (مخصوص کاربر فعلی ویندوز)."""
    raw = plaintext.encode("utf-8")
    if os.name != "nt":
        return "b64:" + base64.b64encode(raw).decode("ascii")
    try:
        crypt32 = ctypes.windll.crypt32
        kernel32 = ctypes.windll.kernel32
        in_blob = DATA_BLOB(len(raw), ctypes.create_string_buffer(raw, len(raw)))
        out_blob = DATA_BLOB()
        if crypt32.CryptProtectData(ctypes.byref(in_blob), APP_NAME, None, None, None, 0, ctypes.byref(out_blob)):
            try:
                encrypted = ctypes.string_at(out_blob.pbData, out_blob.cbData)
                return "dpapi:" + base64.b64encode(encrypted).decode("ascii")
            finally:
                kernel32.LocalFree(out_blob.pbData)
    except Exception:
        pass
    return "b64:" + base64.b64encode(raw).decode("ascii")


def dpapi_decrypt(encoded: str) -> str:
    if not encoded:
        return ""
    if encoded.startswith("dpapi:") and os.name == "nt":
        try:
            raw = base64.b64decode(encoded[6:])
            crypt32 = ctypes.windll.crypt32
            kernel32 = ctypes.windll.kernel32
            in_blob = DATA_BLOB(len(raw), ctypes.create_string_buffer(raw, len(raw)))
            out_blob = DATA_BLOB()
            if crypt32.CryptUnprotectData(ctypes.byref(in_blob), None, None, None, None, 0, ctypes.byref(out_blob)):
                try:
                    decrypted = ctypes.string_at(out_blob.pbData, out_blob.cbData)
                    return decrypted.decode("utf-8")
                finally:
                    kernel32.LocalFree(out_blob.pbData)
        except Exception:
            return ""
    if encoded.startswith("b64:"):
        try:
            return base64.b64decode(encoded[4:]).decode("utf-8")
        except Exception:
            return ""
    return encoded


CONFIG_FILE = get_app_data_dir() / "config.json"
CONFIG_LOCK = threading.Lock()
_CONFIG_CACHE: dict | None = None


def _atomic_write_json(path: Path, data):
    tmp = path.with_name(f".{path.name}.{threading.get_ident()}.tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(tmp, path)


def load_config() -> dict:
    global _CONFIG_CACHE
    with CONFIG_LOCK:
        if _CONFIG_CACHE is not None:
            return dict(_CONFIG_CACHE)
        defaults = {
            "api_key_enc": "",
            "output_dir": str(get_default_output_dir()),
            "parallel_requests": DEFAULT_PARALLEL_REQUESTS,
        }
        if CONFIG_FILE.exists():
            try:
                data = json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
                if isinstance(data, dict):
                    defaults.update(data)
            except Exception:
                logger.exception("Failed to read config.json")
        _CONFIG_CACHE = defaults
        return dict(defaults)


def save_config(updates: dict) -> dict:
    global _CONFIG_CACHE
    with CONFIG_LOCK:
        cfg = {
            "api_key_enc": "",
            "output_dir": str(get_default_output_dir()),
            "parallel_requests": DEFAULT_PARALLEL_REQUESTS,
        }
        if _CONFIG_CACHE is not None:
            cfg.update(_CONFIG_CACHE)
        elif CONFIG_FILE.exists():
            try:
                data = json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
                if isinstance(data, dict):
                    cfg.update(data)
            except Exception:
                logger.exception("Failed to read config.json before save")
        cfg.update(updates)
        _atomic_write_json(CONFIG_FILE, cfg)
        _CONFIG_CACHE = dict(cfg)
        return cfg


def get_api_key(require: bool = True) -> str:
    cfg = load_config()
    key = dpapi_decrypt(cfg.get("api_key_enc", "")).strip()
    if not key and require:
        raise ValueError("کلید API تنظیم نشده است. از بخش «تنظیمات» کلید API الوکام را وارد و ذخیره کنید.")
    return key


# ==================== تاریخ و ساعت تهران / شمسی ====================

_TRANS_DIGITS = str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789")
_RE_CLOCK = re.compile(r"^(\d{1,2}):(\d{2})(?::(\d{2}))?$")
_RE_SANITIZE_FILE = re.compile(r'[<>:"/\\|?*]')
_RE_SANITIZE_SHEET = re.compile(r"[:\\/?*\[\]]")
_RE_WS = re.compile(r"\s+")
_RE_STATUS_SEP = re.compile(r"[\s_-]+")
_RE_GREG_DATE = re.compile(r"^\d{4}-\d{2}-\d{2}$")


@lru_cache(maxsize=4096)
def _gregorian_to_jalali(y: int, m: int, d: int) -> str:
    jd = jdatetime.date.fromgregorian(year=y, month=m, day=d)
    return f"{jd.year:04d}-{jd.month:02d}-{jd.day:02d}"


@lru_cache(maxsize=65536)
def _parse_iso_to_tehran_cached(s: str) -> datetime | None:
    try:
        dt = datetime.fromisoformat(s)
    except ValueError:
        if s.endswith("Z"):
            try:
                dt = datetime.fromisoformat(s[:-1] + "+00:00")
            except ValueError:
                dt = None
        else:
            dt = None
        if dt is None:
            # fallback برای فرمت‌های بدون T یا با میلی‌ثانیه متفاوت
            for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%S.%f", "%Y-%m-%dT%H:%M:%S"):
                try:
                    dt = datetime.strptime(s[:26], fmt).replace(tzinfo=timezone.utc)
                    break
                except ValueError:
                    dt = None
            if dt is None:
                return None
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)
    return dt.astimezone(TEHRAN_TZ)


def parse_iso_to_tehran(iso_str) -> datetime | None:
    if not iso_str:
        return None
    s = iso_str.strip() if isinstance(iso_str, str) else str(iso_str).strip()
    if not s:
        return None
    return _parse_iso_to_tehran_cached(s)


def tehran_day(iso_str) -> dict | None:
    dt = parse_iso_to_tehran(iso_str)
    if dt is None:
        return None
    y, m, d = dt.year, dt.month, dt.day
    return {
        "jalali": _gregorian_to_jalali(y, m, d),
        "gregorian": f"{y:04d}-{m:02d}-{d:02d}",
    }


def format_jalali_date(iso_str) -> str:
    dt = parse_iso_to_tehran(iso_str)
    if dt is None:
        return ""
    return _gregorian_to_jalali(dt.year, dt.month, dt.day)


def format_tehran_time(iso_str) -> str:
    dt = parse_iso_to_tehran(iso_str)
    return f"{dt.hour:02d}:{dt.minute:02d}:{dt.second:02d}" if dt else ""


def tehran_clock(iso_str) -> dict | None:
    dt = parse_iso_to_tehran(iso_str)
    if dt is None:
        return None
    h, m, s = dt.hour, dt.minute, dt.second
    return {
        "text": f"{h:02d}:{m:02d}:{s:02d}",
        "seconds": h * 3600 + m * 60 + s,
        "gregorian": f"{dt.year:04d}-{dt.month:02d}-{dt.day:02d}",
        "date": dt.date(),
    }


def day_diff(greg_a: str, greg_b: str) -> int:
    da = date.fromisoformat(greg_a)
    db = date.fromisoformat(greg_b)
    return (da - db).days


def format_duration_hms(total_seconds) -> str:
    sec = max(0, int(total_seconds or 0))
    h = sec // 3600
    m = (sec % 3600) // 60
    s = sec % 60
    return f"{h:02d}:{m:02d}:{s:02d}"


def clock_text(seconds: int) -> str:
    return f"{seconds // 3600:02d}:{(seconds % 3600) // 60:02d}:{seconds % 60:02d}"


def to_latin_digits(text) -> str:
    s = str(text or "")
    return s.translate(_TRANS_DIGITS)


def parse_clock(text) -> int | None:
    t = to_latin_digits(text).strip()
    m = _RE_CLOCK.match(t)
    if not m:
        return None
    h = int(m.group(1))
    mi = int(m.group(2))
    s = int(m.group(3)) if m.group(3) else 0
    if h > 23 or mi > 59 or s > 59:
        return None
    return h * 3600 + mi * 60 + s


def sanitize_filename(name: str) -> str:
    clean = _RE_SANITIZE_FILE.sub(" ", str(name or "report"))
    clean = _RE_WS.sub(" ", clean).strip()
    return clean[:160] or "report"


def sanitize_sheet_name(name: str) -> str:
    clean = _RE_SANITIZE_SHEET.sub(" ", str(name or "Sheet"))
    clean = _RE_WS.sub(" ", clean).strip()
    return clean[:31] or "Sheet"


# ==================== حافظهٔ موقت درون‌برنامه‌ای ====================

ROW_CACHE: dict[str, tuple[float, list]] = {}
INVOICE_ITEMS_CACHE: dict[str, tuple[float, list]] = {}
CACHE_LOCK = threading.Lock()
_THREAD_LOCAL = threading.local()


def _get_thread_session() -> requests.Session:
    sess = getattr(_THREAD_LOCAL, "session", None)
    if sess is None:
        sess = requests.Session()
        adapter = HTTPAdapter(pool_connections=16, pool_maxsize=16)
        sess.mount("https://", adapter)
        sess.mount("http://", adapter)
        _THREAD_LOCAL.session = sess
    return sess


def cache_key(api_key: str, event_title: str, extra: str = "") -> str:
    return hashlib.md5(f"{api_key}\0{event_title}\0{extra}".encode("utf-8")).hexdigest()


def save_rows_cache(api_key: str, event_title: str, rows: list):
    with CACHE_LOCK:
        if len(ROW_CACHE) >= 16:
            ROW_CACHE.pop(next(iter(ROW_CACHE)), None)
        ROW_CACHE[cache_key(api_key, event_title)] = (time.time() + CACHE_TTL_SECONDS, rows)


def load_rows_cache(api_key: str, event_title: str) -> list | None:
    k = cache_key(api_key, event_title)
    with CACHE_LOCK:
        entry = ROW_CACHE.get(k)
        if not entry:
            return None
        exp, rows = entry
        if time.time() > exp:
            ROW_CACHE.pop(k, None)
            return None
        return rows


def save_invoice_items_cache(api_key: str, event_title: str, greg_date: str, items: list):
    with CACHE_LOCK:
        if len(INVOICE_ITEMS_CACHE) >= 16:
            INVOICE_ITEMS_CACHE.pop(next(iter(INVOICE_ITEMS_CACHE)), None)
        INVOICE_ITEMS_CACHE[cache_key(api_key, event_title, greg_date)] = (time.time() + CACHE_TTL_SECONDS, items)


def load_invoice_items_cache(api_key: str, event_title: str, greg_date: str) -> list | None:
    k = cache_key(api_key, event_title, greg_date)
    with CACHE_LOCK:
        entry = INVOICE_ITEMS_CACHE.get(k)
        if not entry:
            return None
        exp, items = entry
        if time.time() > exp:
            INVOICE_ITEMS_CACHE.pop(k, None)
            return None
        return items


# ==================== کلاینت موازی API الوکام ====================

def call_alocom_request(method: str, path: str, payload: dict | None, api_key: str, session: requests.Session | None = None) -> dict:
    sess = session or _get_thread_session()
    url = ALOCOM_BASE_URL + path
    headers = {
        "Authorization": f"Api-Key {api_key}",
        "Content-Type": "application/json",
    }
    last_err = None
    for attempt in range(MAX_RETRIES + 1):
        try:
            resp = sess.request(method.upper(), url, json=payload, headers=headers, timeout=45)
            code = resp.status_code
            if (code == 429 or code >= 500) and attempt < MAX_RETRIES:
                time.sleep(1.0 * (attempt + 1))
                continue
            if not resp.content and 200 <= code < 300:
                return {"ok": True}
            try:
                data = resp.json()
            except Exception:
                raise RuntimeError(f"پاسخ نامعتبر از سرور الوکام (کد {code})")
            if code < 200 or code >= 300:
                msg = data.get("message") if isinstance(data, dict) and data.get("message") else f"خطای HTTP {code}"
                logger.warning("Alocom API error method=%s path=%s status=%s msg=%s", method, path, code, msg)
                raise RuntimeError(f"خطای API الوکام: {msg}")
            return data if isinstance(data, dict) else {"data": data}
        except requests.RequestException as e:
            last_err = e
            if attempt < MAX_RETRIES:
                time.sleep(1.0 * (attempt + 1))
                continue
            logger.error("Alocom API connection failed method=%s path=%s err=%s", method, path, e)
            raise RuntimeError(f"ارتباط با سرور الوکام برقرار نشد: {e}") from e
    raise RuntimeError(f"ارتباط با سرور الوکام برقرار نشد: {last_err}")


def call_alocom_single(session: requests.Session | None, path: str, payload: dict, api_key: str) -> dict:
    return call_alocom_request("POST", path, payload, api_key, session=session)


def set_event_status(event_id: int, active: bool) -> dict:
    if not event_id:
        raise ValueError("شناسهٔ رویداد نامعتبر است.")
    api_key = get_api_key(True)
    res = call_alocom_request("PATCH", f"/agents/events/{int(event_id)}", {"status": bool(active)}, api_key)
    logger.info("Event status updated: event_id=%s active=%s", event_id, bool(active))
    return res


def terminate_event(event_id: int) -> dict:
    if not event_id:
        raise ValueError("شناسهٔ رویداد نامعتبر است.")
    api_key = get_api_key(True)
    res = call_alocom_request("DELETE", f"/agents/events/{int(event_id)}/terminate", None, api_key)
    logger.info("Event terminated: event_id=%s", event_id)
    return res


def fetch_all_pages(path: str, base_query: dict, page_size: int, api_key: str) -> list:
    cfg = load_config()
    workers = max(1, min(16, int(cfg.get("parallel_requests", DEFAULT_PARALLEL_REQUESTS))))

    first_payload = dict(base_query, take=page_size, skip=0)
    first = call_alocom_single(None, path, first_payload, api_key)
    all_items = list(first.get("data") or [])
    step = len(all_items)
    if step == 0:
        return all_items

    meta = first.get("meta") if isinstance(first, dict) else None
    total = meta.get("total_count") if isinstance(meta, dict) and isinstance(meta.get("total_count"), int) else None

    if total is None:
        skip = step
        last_len = step
        while last_len >= step:
            res = call_alocom_single(None, path, dict(base_query, take=step, skip=skip), api_key)
            items = res.get("data") or []
            all_items.extend(items)
            last_len = len(items)
            skip += step
        return all_items

    next_skip = step
    if total > step:
        skips = list(range(step, total, step))
        page_results: dict[int, dict] = {}
        with ThreadPoolExecutor(max_workers=workers) as ex:
            future_map = {
                ex.submit(call_alocom_single, None, path, dict(base_query, take=step, skip=sk), api_key): sk
                for sk in skips
            }
            for fut in as_completed(future_map):
                sk = future_map[fut]
                page_results[sk] = fut.result()

        for sk in skips:
            res = page_results[sk]
            all_items.extend(res.get("data") or [])
            m = res.get("meta") if isinstance(res, dict) else None
            if isinstance(m, dict) and isinstance(m.get("total_count"), int) and m["total_count"] > total:
                total = m["total_count"]
        next_skip = step * (len(skips) + 1)

    while next_skip < total:
        res = call_alocom_single(None, path, dict(base_query, take=step, skip=next_skip), api_key)
        items = res.get("data") or []
        all_items.extend(items)
        m = res.get("meta") if isinstance(res, dict) else None
        if isinstance(m, dict) and isinstance(m.get("total_count"), int) and m["total_count"] > total:
            total = m["total_count"]
        if not items:
            break
        next_skip += step

    return all_items


# ==================== گزارش تردد رویداد (حالت ۱) ====================

def build_report_row(item: dict, jalali_date: str) -> list:
    conn_seconds = float(item.get("totalConnectionTime") or 0)
    os_str = " ".join(str(x) for x in [item.get("os"), item.get("osVersion")] if x)
    br_str = " ".join(str(x) for x in [item.get("browser"), item.get("browserVersion")] if x)
    return [
        item.get("firstName") or "",
        item.get("lastName") or "",
        item.get("username") or "",
        item.get("phone") or "",
        item.get("role") or "",
        item.get("eventName") or "",
        item.get("eventType") or "",
        jalali_date,
        format_tehran_time(item.get("login_time")),
        format_tehran_time(item.get("exit")),
        round(conn_seconds / 60.0, 2),
        format_duration_hms(conn_seconds),
        item.get("addressIp") or "",
        item.get("deviceName") or "",
        os_str,
        br_str,
    ]


_STATUS_MAP = {
    "online": ("در حال برگزاری", "live"),
    "live": ("در حال برگزاری", "live"),
    "running": ("در حال برگزاری", "live"),
    "in progress": ("در حال برگزاری", "live"),
    "ongoing": ("در حال برگزاری", "live"),
    "started": ("در حال برگزاری", "live"),
    "holding": ("در حال برگزاری", "live"),
    "در حال برگزاری": ("در حال برگزاری", "live"),

    "ended": ("پایان یافته", "ended"),
    "finished": ("پایان یافته", "ended"),
    "expired": ("پایان یافته", "ended"),
    "closed": ("پایان یافته", "ended"),
    "done": ("پایان یافته", "ended"),
    "completed": ("پایان یافته", "ended"),
    "held": ("پایان یافته", "ended"),
    "archived": ("پایان یافته", "ended"),
    "پایان یافته": ("پایان یافته", "ended"),
    "تمام شده": ("پایان یافته", "ended"),

    "pending": ("در انتظار شروع", "pending"),
    "scheduled": ("در انتظار شروع", "pending"),
    "upcoming": ("در انتظار شروع", "pending"),
    "created": ("در انتظار شروع", "pending"),
    "waiting": ("در انتظار شروع", "pending"),
    "wait": ("در انتظار شروع", "pending"),
    "not started": ("شروع نشده", "pending"),
    "unstarted": ("شروع نشده", "pending"),
    "starting": ("در آستانهٔ شروع", "pending"),
    "draft": ("پیش‌نویس", "pending"),
    "در انتظار": ("در انتظار شروع", "pending"),
    "شروع نشده": ("شروع نشده", "pending"),

    "cancelled": ("لغو شده", "cancelled"),
    "canceled": ("لغو شده", "cancelled"),
    "suspended": ("معلق", "cancelled"),
    "inactive": ("غیرفعال", "cancelled"),
    "disabled": ("غیرفعال", "cancelled"),
    "لغو شده": ("لغو شده", "cancelled"),
    "غیرفعال": ("غیرفعال", "cancelled"),

    "active": ("فعال", "active"),
    "open": ("فعال", "active"),
    "ready": ("آماده", "active"),
    "published": ("منتشرشده", "active"),
    "enabled": ("فعال", "active"),
    "enable": ("فعال", "active"),
    "فعال": ("فعال", "active"),
}
_UNKNOWN_STATUSES_LOGGED: set[str] = set()


def translate_event_status(status_str: str, is_expired: bool, online_user: int) -> tuple[str, str]:
    raw = (status_str or "").strip()
    s = _RE_STATUS_SEP.sub(" ", raw.lower()).strip()

    if online_user > 0:
        return "در حال برگزاری", "live"
    if is_expired:
        return "پایان یافته", "ended"
    if not s:
        return "فعال", "active"

    mapped = _STATUS_MAP.get(s)
    if mapped is not None:
        return mapped

    if raw not in _UNKNOWN_STATUSES_LOGGED:
        _UNKNOWN_STATUSES_LOGGED.add(raw)
        logger.info("Unknown event status encountered from API: %r", raw)
    return raw, "other"


def get_events_list() -> list:
    api_key = get_api_key(True)
    with ThreadPoolExecutor(max_workers=2) as ex:
        fut_all = ex.submit(fetch_all_pages, "/agents/events/index", {}, EVENTS_PAGE_SIZE, api_key)
        fut_live = ex.submit(fetch_all_pages, "/agents/events/index", {"in_progress": True}, EVENTS_PAGE_SIZE, api_key)
        items = fut_all.result()
        try:
            live_items = fut_live.result()
        except Exception:
            logger.warning("Failed to fetch in_progress events", exc_info=True)
            live_items = []

    live_map: dict[int, int] = {}
    for lv in live_items:
        lid = lv.get("id")
        if lid is not None:
            live_map[int(lid)] = int(lv.get("online_user") or 0)

    out = []
    for ev in items:
        ev_id = ev.get("id")
        status_str = str(ev.get("status") or "").strip()
        is_expired = bool(ev.get("isExpired"))
        online_user = int(ev.get("online_user") or 0)
        is_in_progress = False
        if ev_id is not None and int(ev_id) in live_map:
            is_in_progress = True
            online_user = max(online_user, live_map[int(ev_id)])
        status_label, status_kind = translate_event_status(
            "running" if is_in_progress and online_user == 0 else status_str,
            is_expired,
            online_user,
        )
        if is_in_progress and status_kind != "live":
            status_label, status_kind = "در حال برگزاری", "live"
        is_ended = status_kind == "ended"
        out.append({
            "id": ev_id,
            "title": ev.get("title") or f"رویداد {ev_id}",
            "status": status_str,
            "statusLabel": status_label,
            "statusKind": status_kind,
            "isExpired": is_expired,
            "isEnded": is_ended,
            "onlineUser": online_user,
            "userCount": int(ev.get("user_count") or 0),
            "startedAtJalali": format_jalali_date(ev.get("started_at")),
        })
    return out


def get_live_dashboard_data() -> dict:
    events = get_events_list()
    now_dt = datetime.now(timezone.utc).astimezone(TEHRAN_TZ)
    jdate = _gregorian_to_jalali(now_dt.year, now_dt.month, now_dt.day)
    now_text = f"{jdate} — {now_dt.hour:02d}:{now_dt.minute:02d}:{now_dt.second:02d}"

    total_online = sum(e["onlineUser"] for e in events)
    total_users = sum(e["userCount"] for e in events)
    ended_count = sum(1 for e in events if e["isEnded"])
    active_count = len(events) - ended_count
    live_with_users = sum(1 for e in events if e["onlineUser"] > 0)

    # مرتب‌سازی: ابتدا رویدادهای دارای کاربر آنلاین، سپس فعال‌ها، سپس پایان‌یافته‌ها
    sorted_events = sorted(
        events,
        key=lambda e: (
            0 if e["onlineUser"] > 0 else (1 if not e["isEnded"] else 2),
            -e["onlineUser"],
            -e["userCount"],
        ),
    )

    return {
        "updatedAt": now_text,
        "summary": {
            "totalEvents": len(events),
            "activeEvents": active_count,
            "endedEvents": ended_count,
            "liveWithUsers": live_with_users,
            "totalOnlineUsers": total_online,
            "totalRegisteredUsers": total_users,
        },
        "events": sorted_events,
    }


def get_event_available_dates(event_title: str) -> dict:
    title = (event_title or "").strip()
    if not title:
        raise ValueError("لطفاً یک رویداد انتخاب کنید.")
    api_key = get_api_key(True)
    items = fetch_all_pages(
        "/agents/logs/traffics",
        {"eventName": title, "sortColumn": "enter", "sortBy": 1},
        LOGS_PAGE_SIZE,
        api_key,
    )
    rows = []
    date_map = {}
    total_rows = 0
    for item in items:
        day = tehran_day(item.get("login_date") or item.get("login_time"))
        rows.append(build_report_row(item, day["jalali"] if day else ""))
        if not day:
            continue
        total_rows += 1
        j = day["jalali"]
        if j not in date_map:
            date_map[j] = {"jalaliDate": j, "gregorianDate": day["gregorian"], "count": 0}
        date_map[j]["count"] += 1

    save_rows_cache(api_key, title, rows)
    dates = [date_map[k] for k in sorted(date_map.keys(), reverse=True)]
    return {"totalRows": total_rows, "dates": dates}


_HEADER_FILL = PatternFill(start_color="1A73E8", end_color="1A73E8", fill_type="solid")
_HEADER_FONT = Font(name="Tahoma", size=10, bold=True, color="FFFFFF")
_HEADER_ALIGN = Alignment(horizontal="center", vertical="center")
_BODY_FONT = Font(name="Tahoma", size=10)
_BOLD_FONT = Font(name="Tahoma", size=10, bold=True)
_WARN_FILL = PatternFill(start_color="FEF7E0", end_color="FEF7E0", fill_type="solid")


def style_header_row(ws, row_idx: int, col_count: int):
    for c in range(1, col_count + 1):
        cell = ws.cell(row=row_idx, column=c)
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
        cell.alignment = _HEADER_ALIGN


def auto_fit_columns(ws, max_col: int, min_width: int = 12, max_width: int = 44):
    for c in range(1, max_col + 1):
        col_letter = get_column_letter(c)
        best = min_width
        for r in range(1, min(ws.max_row, 250) + 1):
            val = ws.cell(row=r, column=c).value
            if val is None:
                continue
            s = str(val)
            if s.startswith("="):
                continue
            best = max(best, min(max_width, len(s) + 4))
        ws.column_dimensions[col_letter].width = best


def _set_col_widths_from_rows(ws, headers: list, sample_rows, min_width: int = 12, max_width: int = 44):
    max_col = len(headers)
    widths = [min_width] * max_col
    for c, h in enumerate(headers):
        if h is not None:
            s = str(h)
            if not s.startswith("="):
                w = len(s) + 4
                if w > widths[c]:
                    widths[c] = max_width if w > max_width else w
    for idx, row in enumerate(sample_rows):
        if idx >= 249:
            break
        for c in range(min(max_col, len(row))):
            val = row[c]
            if val is None:
                continue
            s = val if isinstance(val, str) else str(val)
            if s.startswith("="):
                continue
            w = len(s) + 4
            if w > widths[c]:
                widths[c] = max_width if w > max_width else w
    for c, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(c)].width = w


def _wo_header_cells(ws, headers: list) -> list:
    cells = []
    for h in headers:
        c = WriteOnlyCell(ws, value=h)
        c.fill = _HEADER_FILL
        c.font = _HEADER_FONT
        c.alignment = _HEADER_ALIGN
        cells.append(c)
    return cells


def _wo_cell(ws, val, font=_BODY_FONT, num_fmt: str | None = None, fill=None):
    c = WriteOnlyCell(ws, value=val)
    if font is not None:
        c.font = font
    if num_fmt is not None:
        c.number_format = num_fmt
    if fill is not None:
        c.fill = fill
    return c


def create_traffic_report_xlsx(params: dict) -> dict:
    t0 = time.perf_counter()
    title = (params.get("eventTitle") or "").strip()
    if not title:
        raise ValueError("لطفاً یک رویداد انتخاب کنید.")
    all_dates = bool(params.get("allDates"))
    selected_dates = params.get("selectedDates") or []
    if not all_dates and not selected_dates:
        raise ValueError("لطفاً حداقل یک تاریخ یا گزینه «همه تاریخ‌ها» را انتخاب کنید.")

    api_key = get_api_key(True)
    selected_jalali_set = {d["jalaliDate"] for d in selected_dates}
    gregs = [d["gregorianDate"] for d in selected_dates if d.get("gregorianDate")]
    min_greg = min(gregs) if gregs else None
    max_greg = max(gregs) if gregs else None

    source_rows = load_rows_cache(api_key, title)
    if source_rows is None:
        query = {"eventName": title, "sortColumn": "enter", "sortBy": 1}
        if not all_dates and min_greg and max_greg:
            query["from"] = min_greg
            query["to"] = max_greg
        items = fetch_all_pages("/agents/logs/traffics", query, LOGS_PAGE_SIZE, api_key)
        source_rows = [
            build_report_row(it, format_jalali_date(it.get("login_date") or it.get("login_time")))
            for it in items
        ]

    rows = source_rows if all_dates else [r for r in source_rows if r[COL_JALALI_DATE] in selected_jalali_set]
    date_label = "همه تاریخ‌ها" if all_dates else "، ".join(sorted(selected_jalali_set))

    wb = openpyxl.Workbook(write_only=True)
    wb._fonts[0] = _BODY_FONT
    ws = wb.create_sheet(title=sanitize_sheet_name(f"{title} - {date_label}"))
    ws.views.sheetView[0].rightToLeft = True
    ws.freeze_panes = "A2"
    _set_col_widths_from_rows(ws, REPORT_HEADERS, rows)

    ws.append(_wo_header_cells(ws, REPORT_HEADERS))
    ws_append = ws.append
    for r in rows:
        ws_append(r)

    out_dir = Path(load_config().get("output_dir") or get_default_output_dir())
    out_dir.mkdir(parents=True, exist_ok=True)
    file_name = sanitize_filename(f"گزارش تردد - {title} - {date_label}") + ".xlsx"
    file_path = out_dir / file_name
    wb.save(file_path)
    logger.info("Traffic report created: %s (%d rows) in %.2fs", file_name, len(rows), time.perf_counter() - t0)

    gs_url = ""
    gs_err = ""
    if is_google_connected():
        try:
            gs_url = upload_xlsx_to_google_sheet(file_path, file_path.stem)
            set_archive_report_link(file_name, gs_url)
        except Exception as e:
            gs_err = str(e)

    return {
        "fileName": file_name,
        "filePath": str(file_path),
        "sheetName": ws.title,
        "rowCount": len(rows),
        "googleSheetUrl": gs_url,
        "googleSheetError": gs_err,
    }


# ==================== گزارش فاکتور: مدت اتصال در زنگ‌ها (حالت ۲) ====================

REPORT_MODE_LABELS = {
    "hoosh": "کلاس هوش - پنجشنبه‌ها",
    "karsoogh": "کارسوق",
    "hamayesh": "همایش",
}


def validate_invoice_params(params: dict) -> dict:
    if not params or not params.get("eventTitle"):
        raise ValueError("لطفاً یک رویداد انتخاب کنید.")
    jalali_date = str(params.get("jalaliDate") or "").strip()
    greg_date = str(params.get("gregorianDate") or "").strip()
    if not jalali_date or not _RE_GREG_DATE.match(greg_date):
        raise ValueError("لطفاً یک تاریخ انتخاب کنید.")

    report_mode = str(params.get("reportMode") or "karsoogh").strip().lower()
    if report_mode not in REPORT_MODE_LABELS:
        report_mode = "karsoogh"

    raw_bells = params.get("bells") or []
    if not raw_bells:
        raise ValueError("ساعت حداقل یک زنگ را وارد کنید.")
    if len(raw_bells) > INVOICE_MAX_BELLS:
        raise ValueError(f"حداکثر {INVOICE_MAX_BELLS} زنگ پشتیبانی می‌شود.")

    bells = []
    for i, b in enumerate(raw_bells):
        s = parse_clock(b.get("start") if isinstance(b, dict) else None)
        e = parse_clock(b.get("end") if isinstance(b, dict) else None)
        if s is None or e is None:
            raise ValueError(f"ساعت زنگ {i + 1} درست وارد نشده است (نمونه: 13:30).")
        if e <= s:
            raise ValueError(f"در زنگ {i + 1} ساعت پایان باید بعد از ساعت شروع باشد.")
        bells.append({"start": s, "end": e})

    for i in range(1, len(bells)):
        if bells[i]["start"] < bells[i - 1]["end"]:
            raise ValueError(
                f"زنگ {i + 1} با زنگ {i} هم‌پوشانی دارد یا زودتر از آن است. زنگ‌ها را به ترتیب و بدون هم‌پوشانی وارد کنید."
            )

    bell1_cutoff = None
    if report_mode == "hoosh":
        raw_cutoff = params.get("bell1Cutoff")
        if raw_cutoff is None and isinstance(raw_bells[0], dict):
            raw_cutoff = raw_bells[0].get("cutoff")
        if raw_cutoff is not None and str(raw_cutoff).strip() != "":
            bell1_cutoff = parse_clock(raw_cutoff)
            if bell1_cutoff is None:
                raise ValueError("ساعت شرط ماندن زنگ ۱ درست وارد نشده است (نمونه: 12:05).")
        else:
            bell1_cutoff = min(bells[0]["end"], bells[0]["start"] + 300)
        if bell1_cutoff > bells[0]["end"]:
            raise ValueError("ساعت شرط ماندن زنگ ۱ نباید بعد از ساعت پایان زنگ ۱ باشد.")

    return {
        "eventTitle": str(params["eventTitle"]).strip(),
        "jalaliDate": jalali_date,
        "gregorianDate": greg_date,
        "reportMode": report_mode,
        "reportModeLabel": REPORT_MODE_LABELS[report_mode],
        "bell1Cutoff": bell1_cutoff,
        "bells": bells,
    }


def compute_invoice(items: list, inp: dict) -> dict:
    bells = inp["bells"]
    bell_pairs = [(b["start"], b["end"]) for b in bells]
    nB = len(bells)
    is_hoosh = inp.get("reportMode") == "hoosh"
    cutoff_sec = inp.get("bell1Cutoff")
    target_date = date.fromisoformat(inp["gregorianDate"])
    rows = []
    rows_append = rows.append
    key_count: dict[str, int] = {}
    totals = {
        "incomplete": 0,
        "negative": 0,
        "duplicates": 0,
        "ignoredBeforeCutoff": 0,
        "loginsWithSeconds": 0,
        "exitsWithSeconds": 0,
        "grand": 0,
    }

    for i, it in enumerate(items):
        login = tehran_clock(it.get("login_time"))
        exit_c = tehran_clock(it.get("exit"))
        off = (exit_c["date"] - target_date).days if exit_c else ""
        H = login["seconds"] if login else None
        I = (exit_c["seconds"] + 86400 * off) if exit_c else None
        J = 1 if (H is None or I is None) else 0
        K = 0 if J == 1 else (1 if I < H else 0)
        L = 0 if (J == 1 or K == 1) else (I - H)
        raw_u = it.get("username")
        username = "" if raw_u is None else str(raw_u)
        fn = it.get("firstName")
        ln = it.get("lastName")
        if fn is not None and str(fn) != "":
            if ln is not None and str(ln) != "":
                name = f"{fn} {ln}".strip()
            else:
                name = str(fn).strip()
        elif ln is not None and str(ln) != "":
            name = str(ln).strip()
        else:
            name = ""
        raw_ip = it.get("addressIp")
        ip = "" if raw_ip is None else str(raw_ip)
        login_text = login["text"] if login else ""
        exit_text = exit_c["text"] if exit_c else ""
        key = f"{username}#{login_text}#{exit_text}#{off}#{ip}"
        key_count[key] = key_count.get(key, 0) + 1

        if login and login["seconds"] % 60 != 0:
            totals["loginsWithSeconds"] += 1
        if exit_c and exit_c["seconds"] % 60 != 0:
            totals["exitsWithSeconds"] += 1

        inside = []
        pres = []
        ignored_bell1 = 0
        if J == 1:
            for k, (bs, be) in enumerate(bell_pairs):
                inside.append(0)
                if k == 0 and is_hoosh:
                    pres.append(0 if H is None else (1 if H < be else 0))
                else:
                    pres.append(0 if H is None else (1 if (bs <= H < be) else 0))
        else:
            for k, (bs, be) in enumerate(bell_pairs):
                if k == 0 and is_hoosh:
                    if K == 1:
                        ins = 0
                        p = 1 if H < be else 0
                    elif I < cutoff_sec:
                        ins = 0
                        p = 0
                        ignored_bell1 = 1
                    elif H >= be:
                        ins = 0
                        p = 0
                    else:
                        hi = I if I < be else be
                        ins = hi - H
                        p = 1
                    inside.append(ins)
                    pres.append(p)
                else:
                    hi = I if I < be else be
                    lo = H if H > bs else bs
                    ins = hi - lo if hi > lo else 0
                    inside.append(ins)
                    pres.append(1 if (ins > 0 or (L == 0 and bs <= H < be)) else 0)

        totals["incomplete"] += J
        totals["negative"] += K
        totals["ignoredBeforeCutoff"] += ignored_bell1
        rows_append({
            "rawRow": i + 2,
            "username": username,
            "name": name,
            "loginText": login_text,
            "exitText": exit_text,
            "off": off,
            "ip": ip,
            "H": H,
            "I": I,
            "J": J,
            "K": K,
            "L": L,
            "key": key,
            "inside": inside,
            "pres": pres,
            "ignoredBell1": ignored_bell1,
            "N": 0,
        })

    users: dict[str, dict] = {}
    for r in rows:
        r["N"] = 1 if key_count[r["key"]] > 1 else 0
        totals["duplicates"] += r["N"]
        u = users.get(r["username"])
        if u is None:
            u = users[r["username"]] = {
                "username": r["username"],
                "name": r["name"],
                "inside": [0] * nB,
                "present": [False] * nB,
                "inc": [False] * nB,
                "neg": [False] * nB,
                "dup": [False] * nB,
            }
        for k in range(nB):
            u["inside"][k] += r["inside"][k]
            if r["pres"][k] == 1:
                u["present"][k] = True
                if r["J"] == 1:
                    u["inc"][k] = True
                if r["K"] == 1:
                    u["neg"][k] = True
                if r["N"] == 1:
                    u["dup"][k] = True

    user_list = sorted(users.keys())
    bell_stats = []
    for k in range(nB):
        length = bells[k]["end"] - bells[k]["start"]
        has_cap = not (k == 0 and is_hoosh)
        st = {
            "len": length,
            "hasCap": has_cap,
            "users": [],
            "uncapped": sum(r["inside"][k] for r in rows),
            "uncappedListed": 0,
            "reportTotal": 0,
            "capped": 0,
            "over60": 0,
            "notes": {},
        }
        for uname in user_list:
            u = users[uname]
            if not u["present"][k]:
                continue
            st["users"].append(uname)
            e = u["inside"][k]
            st["uncappedListed"] += e
            st["reportTotal"] += min(e, length) if has_cap else e
            notes = []
            if has_cap:
                if e > length:
                    notes.append(NOTE_CAPPED)
                    st["capped"] += 1
                if e - length > 60:
                    notes.append(NOTE_OVER60)
                    st["over60"] += 1
            if u["inc"][k]:
                notes.append(NOTE_INCOMPLETE)
            if u["neg"][k]:
                notes.append(NOTE_NEGATIVE)
            if u["dup"][k]:
                notes.append(NOTE_DUPLICATE)
            st["notes"][uname] = " ".join(notes)

        if st["uncappedListed"] != st["uncapped"]:
            raise RuntimeError(f"خطای داخلی: زمان داخل زنگ {k + 1} به همهٔ کاربران نرسید.")
        bell_stats.append(st)

    all_users = [uname for uname in user_list if any(users[uname]["present"])]
    for uname in all_users:
        u = users[uname]
        for k in range(nB):
            if bell_stats[k]["hasCap"]:
                totals["grand"] += min(u["inside"][k], bell_stats[k]["len"])
            else:
                totals["grand"] += u["inside"][k]

    return {
        "rows": rows,
        "users": users,
        "allUsers": all_users,
        "bellStats": bell_stats,
        "totals": totals,
    }


def _q(sheet_name: str) -> str:
    return "'" + sheet_name.replace("'", "''") + "'"


def _list_rows(nums: list[int]) -> str:
    if not nums:
        return "—"
    shown = "، ".join(str(x) for x in nums[:INVOICE_LIST_LIMIT])
    if len(nums) > INVOICE_LIST_LIMIT:
        return f"{shown} و {len(nums) - INVOICE_LIST_LIMIT} ردیف دیگر"
    return shown


def write_invoice_xlsx(items: list, calc: dict, inp: dict, other_date: int, out_dir: Path) -> dict:
    bells = inp["bells"]
    nB = len(bells)
    n = len(calc["rows"])
    last = n + 1
    is_hoosh = inp.get("reportMode") == "hoosh"
    cutoff_sec = inp.get("bell1Cutoff")
    bell_names = [f"زنگ {k + 1}" for k in range(nB)]

    wb = openpyxl.Workbook(write_only=True)
    wb._fonts[0] = _BODY_FONT
    wb.calculation.fullCalcOnLoad = True

    order = bell_names + [SH_TOTAL, SH_CALC, SH_PARAMS, SH_RAW]
    sh = {name: wb.create_sheet(title=name) for name in order}
    for ws in sh.values():
        ws.views.sheetView[0].rightToLeft = True

    body_font = _BODY_FONT
    bold_font = _BOLD_FONT
    warn_fill = _WARN_FILL

    # ----- شیت خام -----
    raw_headers = REPORT_HEADERS
    raw = sh[SH_RAW]
    raw.freeze_panes = "A2"
    raw_rows = [build_report_row(it, inp["jalaliDate"]) for it in items]
    _set_col_widths_from_rows(raw, raw_headers, raw_rows)
    raw.append(_wo_header_cells(raw, raw_headers))
    raw_append = raw.append
    for r_vals in raw_rows:
        raw_append(r_vals)

    # ----- آماده‌سازی شیت پارامترها -----
    P = _q(SH_PARAMS)
    def bell_start_ref(k): return f"{P}!$D${k + 2}"
    def bell_end_ref(k): return f"{P}!$E${k + 2}"
    def bell_len_ref(k): return f"{P}!$F${k + 2}"

    bell_start_refs = [bell_start_ref(k) for k in range(nB)]
    bell_end_refs = [bell_end_ref(k) for k in range(nB)]
    bell_len_refs = [bell_len_ref(k) for k in range(nB)]
    cutoff_ref = f"{P}!$H$2"

    # ----- شیت محاسبه -----
    calc_sh = sh[SH_CALC]
    C = _q(SH_CALC)
    fixed_headers = [
        "ردیف در «خام»", "نام کاربری", "نام و نام خانوادگی", "ساعت ورود (تهران)", "ساعت خروج (تهران)",
        "خروج چند روز بعد از تاریخ جلسه", "آی‌پی", "شروع (دقیقه)", "پایان (دقیقه)",
        "ناقص؟ (1 = ورود یا خروج ندارد)", "خروج قبل از ورود؟ (1 = بله)", "مدت اتصال (دقیقه)",
        "کلید تکرار", "تکراری؟ (1 = بله)",
    ]
    calc_headers = list(fixed_headers)
    for k in range(nB):
        calc_headers.append(f"{bell_names[k]} (دقیقه)")
        calc_headers.append(f"حضور در {bell_names[k]}")

    def inside_col(k): return 15 + 2 * k
    def pres_col(k): return 16 + 2 * k
    def rng(col):
        col_l = get_column_letter(col)
        return f"{C}!${col_l}$2:${col_l}${last}"

    inside_letters = [get_column_letter(inside_col(k)) for k in range(nB)]
    inside_rngs = [rng(inside_col(k)) for k in range(nB)]
    pres_rngs = [rng(pres_col(k)) for k in range(nB)]
    rng_2 = rng(2)
    rng_3 = rng(3)
    rng_10 = rng(10)
    rng_11 = rng(11)
    rng_14 = rng(14)

    calc_sh.freeze_panes = "A2"
    calc_sample = [
        [r_data["rawRow"], r_data["username"], r_data["name"], r_data["loginText"], r_data["exitText"], r_data["off"], r_data["ip"]]
        for r_data in calc["rows"][:249]
    ]
    _set_col_widths_from_rows(calc_sh, calc_headers, calc_sample)
    calc_sh.append(_wo_header_cells(calc_sh, calc_headers))

    calc_append = calc_sh.append
    for i, r_data in enumerate(calc["rows"]):
        r = i + 2
        row_vals = [
            r_data["rawRow"], r_data["username"], r_data["name"],
            r_data["loginText"], r_data["exitText"], r_data["off"], r_data["ip"],
            f'=IF(D{r}="","",VALUE(LEFT(D{r},2))*60+VALUE(MID(D{r},4,2))+VALUE(RIGHT(D{r},2))/60)',
            f'=IF(E{r}="","",VALUE(LEFT(E{r},2))*60+VALUE(MID(E{r},4,2))+VALUE(RIGHT(E{r},2))/60+1440*F{r})',
            f'=IF(OR(H{r}="",I{r}=""),1,0)',
            f'=IF(J{r}=1,0,IF(I{r}<H{r},1,0))',
            f'=IF(OR(J{r}=1,K{r}=1),0,I{r}-H{r})',
            f'=B{r}&"#"&D{r}&"#"&E{r}&"#"&F{r}&"#"&G{r}',
            f'=IF(COUNTIF($M$2:$M${last},M{r})>1,1,0)',
        ]
        for k in range(nB):
            ins_cell = f"{inside_letters[k]}{r}"
            bs = bell_start_refs[k]
            be = bell_end_refs[k]
            if k == 0 and is_hoosh:
                row_vals.append(f"=IF(OR(J{r}=1,K{r}=1,I{r}<{cutoff_ref},H{r}>={be}),0,MIN(I{r},{be})-H{r})")
                row_vals.append(
                    f'=IF(J{r}=1,IF(AND(H{r}<>"",H{r}<{be}),1,0),'
                    f'IF(K{r}=1,IF(H{r}<{be},1,0),'
                    f'IF(AND(H{r}<{be},I{r}>={cutoff_ref}),1,0)))'
                )
            else:
                row_vals.append(f"=IF(J{r}=1,0,MAX(0,MIN(I{r},{be})-MAX(H{r},{bs})))")
                row_vals.append(
                    f'=IF(J{r}=1,IF(H{r}="",0,IF(AND(H{r}>={bs},H{r}<{be}),1,0)),'
                    f'IF(OR({ins_cell}>0,AND(L{r}=0,H{r}>={bs},H{r}<{be})),1,0))'
                )
        # فرمت عددی دو رقم اعشار برای ستون‌های دقیقه (H, I, L و ستون‌های زنگ)
        c_h = WriteOnlyCell(calc_sh, value=row_vals[7]); c_h.number_format = "0.00"; row_vals[7] = c_h
        c_i = WriteOnlyCell(calc_sh, value=row_vals[8]); c_i.number_format = "0.00"; row_vals[8] = c_i
        c_l = WriteOnlyCell(calc_sh, value=row_vals[11]); c_l.number_format = "0.00"; row_vals[11] = c_l
        for k in range(nB):
            idx_ins = 14 + 2 * k
            c_ins = WriteOnlyCell(calc_sh, value=row_vals[idx_ins]); c_ins.number_format = "0.00"; row_vals[idx_ins] = c_ins
        calc_append(row_vals)

    # ----- شیت هر زنگ -----
    for k in range(nB):
        s = sh[bell_names[k]]
        st = calc["bellStats"][k]
        has_cap = st["hasCap"]
        bell_headers = [
            "نام کاربری", "نام و نام خانوادگی", "مجموع مدت اتصال", "توضیحات",
            "جمع قبل از سقف (دقیقه)" if has_cap else "جمع کل (دقیقه)",
        ]
        s.freeze_panes = "A2"
        _set_col_widths_from_rows(s, bell_headers, [[u] for u in st["users"][:249]])
        s.append(_wo_header_cells(s, bell_headers))
        length_ref = bell_len_refs[k]
        ins_rng = inside_rngs[k]
        pres_rng = pres_rngs[k]
        s_append = s.append
        for i, uname in enumerate(st["users"]):
            r = i + 2
            crit = f"{rng_2},A{r},{pres_rng},1,"
            c1 = WriteOnlyCell(s, value=uname)
            c1.number_format = "@"
            c1.font = body_font
            c2 = WriteOnlyCell(s, value=f"=INDEX({rng_3},MATCH(A{r},{rng_2},0))")
            c2.font = body_font
            c3 = WriteOnlyCell(s, value=f"=MIN(E{r},{length_ref})/1440" if has_cap else f"=E{r}/1440")
            c3.number_format = FMT_DURATION
            c3.font = body_font
            if has_cap:
                note_f = (
                    f'=TRIM(IF(E{r}>{length_ref},"{NOTE_CAPPED} ","")'
                    f'&IF(E{r}-{length_ref}>1,"{NOTE_OVER60} ","")'
                    f'&IF(COUNTIFS({crit}{rng_10},1)>0,"{NOTE_INCOMPLETE} ","")'
                    f'&IF(COUNTIFS({crit}{rng_11},1)>0,"{NOTE_NEGATIVE} ","")'
                    f'&IF(COUNTIFS({crit}{rng_14},1)>0,"{NOTE_DUPLICATE} ",""))'
                )
            else:
                note_f = (
                    f'=TRIM(IF(COUNTIFS({crit}{rng_10},1)>0,"{NOTE_INCOMPLETE} ","")'
                    f'&IF(COUNTIFS({crit}{rng_11},1)>0,"{NOTE_NEGATIVE} ","")'
                    f'&IF(COUNTIFS({crit}{rng_14},1)>0,"{NOTE_DUPLICATE} ",""))'
                )
            c4 = WriteOnlyCell(s, value=note_f)
            c4.font = body_font
            c5 = WriteOnlyCell(s, value=f"=SUMIFS({ins_rng},{rng_2},A{r})")
            c5.number_format = "0.00"
            c5.font = body_font
            s_append([c1, c2, c3, c4, c5])

    # ----- شیت مجموع زنگ‌ها -----
    tot = sh[SH_TOTAL]
    t_headers = ["نام کاربری", "نام و نام خانوادگی"] + bell_names + ["مجموع زنگ‌ها"]
    tot.freeze_panes = "A2"
    _set_col_widths_from_rows(tot, t_headers, [[u] for u in calc["allUsers"][:249]])
    tot.append(_wo_header_cells(tot, t_headers))
    last_bell_col = get_column_letter(2 + nB)
    tot_append = tot.append
    for i, uname in enumerate(calc["allUsers"]):
        r = i + 2
        c1 = WriteOnlyCell(tot, value=uname)
        c1.number_format = "@"
        c1.font = body_font
        c2 = WriteOnlyCell(tot, value=f"=INDEX({rng_3},MATCH(A{r},{rng_2},0))")
        c2.font = body_font
        row_cells = [c1, c2]
        for k in range(nB):
            if calc["bellStats"][k]["hasCap"]:
                f_bell = f"=MIN(SUMIFS({inside_rngs[k]},{rng_2},A{r}),{bell_len_refs[k]})/1440"
            else:
                f_bell = f"=SUMIFS({inside_rngs[k]},{rng_2},A{r})/1440"
            ck = WriteOnlyCell(tot, value=f_bell)
            ck.number_format = FMT_DURATION
            ck.font = body_font
            row_cells.append(ck)
        c_sum = WriteOnlyCell(tot, value=f"=SUM(C{r}:{last_bell_col}{r})")
        c_sum.number_format = FMT_DURATION
        c_sum.font = body_font
        row_cells.append(c_sum)
        tot_append(row_cells)
    total_col = get_column_letter(3 + nB)

    # ----- شیت پارامترها: جدول زنگ‌ها، اطلاعات، کنترل‌ها، لاگ -----
    par = sh[SH_PARAMS]
    par_rows_data = []  # هر ردیف: لیست از (val, font, num_fmt, fill, is_header)
    par_headers = ["زنگ", "شروع", "پایان", "شروع (دقیقه)", "پایان (دقیقه)", "طول زنگ (دقیقه)"]
    if is_hoosh:
        par_headers.extend(["شرط ماندن", "شرط ماندن (دقیقه)"])
    par_rows_data.append([(h, _HEADER_FONT, None, _HEADER_FILL, True) for h in par_headers])
    for k, b in enumerate(bells):
        r = k + 2
        prow = [
            (bell_names[k], body_font, None, None, False),
            (b["start"] / 86400.0, body_font, FMT_CLOCK, None, False),
            (b["end"] / 86400.0, body_font, FMT_CLOCK, None, False),
            (f"=B{r}*1440", body_font, "0.00", None, False),
            (f"=C{r}*1440", body_font, "0.00", None, False),
            (f"=E{r}-D{r}", body_font, "0.00", None, False),
        ]
        if is_hoosh:
            if k == 0 and cutoff_sec is not None:
                prow.extend([
                    (cutoff_sec / 86400.0, body_font, FMT_CLOCK, None, False),
                    (f"=G{r}*1440", body_font, "0.00", None, False),
                ])
            else:
                prow.extend([("—", body_font, None, None, False), ("—", body_font, None, None, False)])
        par_rows_data.append(prow)

    par_rows_data.append([])  # ردیف خالی (nB + 2)
    now_iso = datetime.now(timezone.utc).isoformat()
    row = nB + 3
    bell_rule_txt = (
        f"مدل «{inp['reportModeLabel']}»: در زنگ ۱، رکوردهایی که خروجشان قبل از {clock_text(cutoff_sec)} باشد نادیده گرفته می‌شوند؛ رکوردهای معتبر از ساعت ورود واقعی تا پایان زنگ ۱ حساب می‌شوند."
        if is_hoosh else
        "فقط زمان داخل بازهٔ زنگ حساب می‌شود؛ جمع هر کاربر به طول زنگ محدود می‌شود."
    )
    info_rows = [
        ("اطلاعات گزارش", ""),
        ("رویداد", inp["eventTitle"]),
        ("نوع رویداد (مدل محاسبه)", inp["reportModeLabel"]),
        ("تاریخ جلسه (شمسی)", inp["jalaliDate"]),
        ("تاریخ جلسه (میلادی، به وقت تهران)", inp["gregorianDate"]),
        ("زمان ساخت گزارش (تهران)", f"{format_jalali_date(now_iso)} {format_tehran_time(now_iso)}"),
        ("منبع داده", "API الوکام: agents/logs/traffics (فیلتر نام رویداد و تاریخ)"),
        ("قاعدهٔ شروع و پایان", "شروع = ساعت ورود و پایان = ساعت خروج الوکام، هر دو با ثانیه (ساعت تهران). totalConnectionTime استفاده نمی‌شود. کسر ثانیه حساب نمی‌شود."),
        ("قاعدهٔ زنگ", bell_rule_txt),
        ("قاعدهٔ موارد خاص", "بدون ورود/خروج یا خروج قبل از ورود: زمان صفر و علامت. ردیف تکراری: حساب و علامت (قاعدهٔ موقت)."),
    ]
    for idx, (k_txt, v_txt) in enumerate(info_rows):
        fnt = bold_font if idx == 0 else body_font
        par_rows_data.append([(k_txt, fnt, "@", None, False), (v_txt, fnt, "@", None, False)])
    par_rows_data.append([])
    row += len(info_rows) + 1

    # کنترل‌ها
    qc_start = row
    qc = []
    def add_check(title, formula, script_val, cmp_type, is_dur=False):
        qc.append((title, formula, script_val, cmp_type, is_dur))

    first_ev = "" if not items or items[0].get("eventName") is None else str(items[0].get("eventName"))
    same_event = all(("" if it.get("eventName") is None else str(it.get("eventName"))) == first_ev for it in items)

    add_check("تعداد ردیف خام", f"=COUNTA({_q(SH_RAW)}!C2:C{last})", n, "eq")
    add_check("همهٔ ردیف‌ها یک رویداد؟", f"=COUNTIF({_q(SH_RAW)}!F2:F{last},{_q(SH_RAW)}!F2)={n}", same_event, "both")
    add_check("اتصال‌های ناقص (بدون ورود یا خروج)", f"=SUM({rng_10})", calc["totals"]["incomplete"], "eq")
    add_check("اتصال‌هایی که خروجشان قبل از ورود است", f"=SUM({rng_11})", calc["totals"]["negative"], "eq")
    add_check("ردیف‌های تکراری", f"=SUM({rng_14})", calc["totals"]["duplicates"], "eq")

    for k in range(nB):
        st = calc["bellStats"][k]
        B = _q(bell_names[k])
        m = len(st["users"])
        def b_range(col): return f"{B}!{col}2:{col}{m + 1}"
        add_check(f"{bell_names[k]}: جمع قبل از سقف", f"=SUM({inside_rngs[k]})/1440", st["uncapped"] / 86400.0, "durEq", True)
        add_check(
            f"{bell_names[k]}: همهٔ زمان داخل زنگ به کاربران فهرست رسیده؟",
            f"=ROUND(SUM({b_range('E')})*60,0)=ROUND(SUM({inside_rngs[k]})*60,0)" if m > 0 else f"=ROUND(SUM({inside_rngs[k]})*60,0)=0",
            st["uncappedListed"] == st["uncapped"],
            "both",
        )
        add_check(f"{bell_names[k]}: جمع گزارش", f"=SUM({b_range('C')})" if m > 0 else "=0", st["reportTotal"] / 86400.0, "durEq", True)
        add_check(f"{bell_names[k]}: تعداد کاربر", f"=COUNTA({b_range('A')})" if m > 0 else "=0", m, "eq")
        add_check(f"{bell_names[k]}: کاربران محدودشده", f'=COUNTIF({b_range("D")},"*محدود شد*")' if m > 0 else "=0", st["capped"], "eq")
        add_check(f"{bell_names[k]}: کاربران با بیش از ۶۰ ثانیه اضافه", f'=COUNTIF({b_range("D")},"*۶۰ ثانیه*")' if m > 0 else "=0", st["over60"], "eq")

    T = _q(SH_TOTAL)
    mt = len(calc["allUsers"])
    bell_sum_parts = [
        f"SUM({_q(nm)}!C2:C{len(calc['bellStats'][k]['users']) + 1})" if calc["bellStats"][k]["users"] else "0"
        for k, nm in enumerate(bell_names)
    ]
    bell_sum_expr = "+".join(bell_sum_parts)
    add_check("مجموع زنگ‌ها: تعداد کاربر", f"=COUNTA({T}!A2:A{mt + 1})" if mt > 0 else "=0", mt, "eq")
    add_check("مجموع زنگ‌ها: جمع (عدد فاکتور)", f"=SUM({T}!{total_col}2:{total_col}{mt + 1})" if mt > 0 else "=0", calc["totals"]["grand"] / 86400.0, "durEq", True)
    add_check(
        "مجموع زنگ‌ها = جمع شیت‌های زنگ؟",
        f"=ROUND(SUM({T}!{total_col}2:{total_col}{mt + 1})*86400,0)=ROUND(({bell_sum_expr})*86400,0)" if mt > 0 else "=TRUE",
        True,
        "both",
    )

    first_check_row = qc_start + 2
    check_cells = [f"D{first_check_row + i}" for i in range(len(qc))]

    par_rows_data.append([
        ("همهٔ کنترل‌ها درست؟", bold_font, None, warn_fill, False),
        (f"=AND({','.join(check_cells)})", bold_font, None, warn_fill, False),
    ])
    par_rows_data.append([
        (h, _HEADER_FONT, None, _HEADER_FILL, True)
        for h in ["کنترل", "نتیجهٔ فرمول‌ها", "محاسبهٔ مستقل برنامه", "درست؟"]
    ])

    for i, (title, formula, script_val, cmp_type, is_dur) in enumerate(qc):
        r = first_check_row + i
        if cmp_type == "durEq":
            cmp_f = f"=ROUND(B{r}*86400,0)=ROUND(C{r}*86400,0)"
        elif cmp_type == "both":
            cmp_f = f"=AND(B{r}=TRUE,C{r}=TRUE)"
        else:
            cmp_f = f"=B{r}=C{r}"
        fmt = FMT_DURATION if is_dur else None
        par_rows_data.append([
            (title, body_font, None, None, False),
            (formula, body_font, fmt, None, False),
            (script_val, body_font, fmt, None, False),
            (cmp_f, body_font, None, None, False),
        ])
    par_rows_data.append([])

    # اطلاعات کمکی
    extra = [
        ("اطلاعات کمکی", ""),
        ("ورودهایی که ثانیه‌شان صفر نیست", calc["totals"]["loginsWithSeconds"]),
        ("خروج‌هایی که ثانیه‌شان صفر نیست", calc["totals"]["exitsWithSeconds"]),
        ("ردیف‌هایی که الوکام داد ولی تاریخ ورودشان فرق داشت (کنار گذاشته شد)", other_date),
    ]
    for idx, (k_txt, v_val) in enumerate(extra):
        fnt = bold_font if idx == 0 else body_font
        par_rows_data.append([(k_txt, fnt, None, None, False), (v_val, fnt, None, None, False)])
    par_rows_data.append([])

    # لاگ اجرا
    today = format_jalali_date(now_iso).replace("-", "/")
    inc_rows = [r["rawRow"] for r in calc["rows"] if r["J"] == 1]
    neg_rows = [r["rawRow"] for r in calc["rows"] if r["K"] == 1]
    dup_rows = [r["rawRow"] for r in calc["rows"] if r["N"] == 1]
    ign_rows = [r["rawRow"] for r in calc["rows"] if r.get("ignoredBell1") == 1]

    def users_with(flag: str) -> str:
        parts = []
        for k, st in enumerate(calc["bellStats"]):
            cnt = sum(1 for u in st["users"] if calc["users"][u][flag][k])
            parts.append(f"{bell_names[k]}: {cnt} کاربر")
        return "، ".join(parts)

    log_rows = [
        ["لاگ اجرا", "", "", "", "", ""],
        ["تاریخ", "مورد", "وضعیت اصلی", "اقدام", "دلیل", "اثر"],
        [today, "اتصال ناقص (بدون ورود یا خروج)", f"{len(inc_rows)} ردیف؛ ردیف‌های خام: {_list_rows(inc_rows)}", "زمان صفر، علامت در توضیحات", "قاعدهٔ ۶", users_with("inc")],
        [today, "خروج قبل از ورود", f"{len(neg_rows)} ردیف؛ ردیف‌های خام: {_list_rows(neg_rows)}", "زمان صفر، علامت در توضیحات؛ ارجاع به مدیر داده", "قاعدهٔ ۷", users_with("neg")],
        [today, "ردیف تکراری", f"{len(dup_rows)} ردیف؛ ردیف‌های خام: {_list_rows(dup_rows)}", "همه حساب شد، علامت در توضیحات", "قاعدهٔ ۸ (موقت)", users_with("dup")],
    ]
    if is_hoosh:
        log_rows.append([
            today,
            "زنگ ۱: رکوردهای زیر شرط ماندن",
            f"{len(ign_rows)} ردیف؛ ردیف‌های خام: {_list_rows(ign_rows)}",
            f"نادیده گرفته شد (خروج قبل از {clock_text(cutoff_sec)})",
            "قاعدهٔ کلاس هوش - پنجشنبه‌ها",
            "در محاسبه وارد نشد",
        ])
    for k, st in enumerate(calc["bellStats"]):
        if not st["hasCap"]:
            log_rows.append([
                today,
                f"{bell_names[k]}: جمع کل بدون سقف ثابت",
                f"{len(st['users'])} کاربر",
                "محاسبه از زمان ورود واقعی تا پایان زنگ ۱",
                "قاعدهٔ کلاس هوش - پنجشنبه‌ها",
                f"جمع کل {format_duration_hms(st['reportTotal'])}",
            ])
        else:
            log_rows.append([
                today,
                f"{bell_names[k]}: جمع بیشتر از طول زنگ",
                f"{st['capped']} کاربر ({st['over60']} کاربر بیش از ۶۰ ثانیه)",
                "محدود به طول زنگ، علامت در توضیحات" + ("؛ ارجاع به مدیر داده" if st["over60"] > 0 else ""),
                "قاعدهٔ ۵",
                f"جمع قبل از سقف {format_duration_hms(st['uncapped'])}، بعد از سقف {format_duration_hms(st['reportTotal'])}",
            ])
    if other_date > 0:
        log_rows.append([today, "ردیف با تاریخ دیگر", f"{other_date} ردیف", "کنار گذاشته شد", "هر گزارش فقط یک تاریخ دارد", "—"])

    for idx, r_vals in enumerate(log_rows):
        if idx == 1:
            par_rows_data.append([(val, _HEADER_FONT, None, _HEADER_FILL, True) for val in r_vals])
        else:
            fnt = bold_font if idx == 0 else body_font
            par_rows_data.append([(val, fnt, "@", None, False) for val in r_vals])

    par_raw_vals = [[cell_spec[0] for cell_spec in r_specs] for r_specs in par_rows_data]
    _set_col_widths_from_rows(par, par_raw_vals[0], par_raw_vals[1:])
    par_append = par.append
    for r_specs in par_rows_data:
        if not r_specs:
            par_append([])
            continue
        row_cells = []
        for val, fnt, num_fmt, fill, is_hdr in r_specs:
            c = WriteOnlyCell(par, value=val)
            c.font = fnt
            if num_fmt is not None:
                c.number_format = num_fmt
            if fill is not None:
                c.fill = fill
            if is_hdr:
                c.alignment = _HEADER_ALIGN
            row_cells.append(c)
        par_append(row_cells)

    out_dir.mkdir(parents=True, exist_ok=True)
    file_name = sanitize_filename(f"گزارش مدت اتصال - {inp['eventTitle']} - {inp['jalaliDate']}") + ".xlsx"
    file_path = out_dir / file_name
    wb.save(file_path)

    return {
        "fileName": file_name,
        "filePath": str(file_path),
        "sameEvent": same_event,
    }


def create_invoice_report(params: dict) -> dict:
    t0 = time.perf_counter()
    inp = validate_invoice_params(params)
    api_key = get_api_key(True)

    items = load_invoice_items_cache(api_key, inp["eventTitle"], inp["gregorianDate"])
    if items is None:
        items = fetch_all_pages(
            "/agents/logs/traffics",
            {
                "eventName": inp["eventTitle"],
                "sortColumn": "enter",
                "sortBy": 1,
                "from": inp["gregorianDate"],
                "to": inp["gregorianDate"],
            },
            LOGS_PAGE_SIZE,
            api_key,
        )
        save_invoice_items_cache(api_key, inp["eventTitle"], inp["gregorianDate"], items)

    kept = []
    other_date = 0
    for it in items:
        day = tehran_day(it.get("login_date") or it.get("login_time"))
        if day and day["jalali"] == inp["jalaliDate"]:
            kept.append(it)
        else:
            other_date += 1

    if not kept:
        raise ValueError(f"برای رویداد «{inp['eventTitle']}» در تاریخ {inp['jalaliDate']} هیچ ردیفی از الوکام نیامد.")

    calc = compute_invoice(kept, inp)
    out_dir = Path(load_config().get("output_dir") or get_default_output_dir())
    out = write_invoice_xlsx(kept, calc, inp, other_date, out_dir)
    logger.info("Invoice report created: %s (%d rows, %d bells) in %.2fs",
                out["fileName"], len(kept), len(inp["bells"]), time.perf_counter() - t0)

    gs_url = ""
    gs_err = ""
    if is_google_connected():
        try:
            fp = Path(out["filePath"])
            gs_url = upload_xlsx_to_google_sheet(fp, fp.stem)
            set_archive_report_link(out["fileName"], gs_url)
        except Exception as e:
            gs_err = str(e)

    qc_all_ok = bool(out["sameEvent"]) and all(
        st["uncappedListed"] == st["uncapped"] for st in calc["bellStats"]
    )

    return {
        "fileName": out["fileName"],
        "filePath": out["filePath"],
        "googleSheetUrl": gs_url,
        "googleSheetError": gs_err,
        "reportMode": inp["reportMode"],
        "reportModeLabel": inp["reportModeLabel"],
        "ignoredBeforeCutoff": calc["totals"]["ignoredBeforeCutoff"],
        "rowCount": len(kept),
        "otherDate": other_date,
        "incomplete": calc["totals"]["incomplete"],
        "negative": calc["totals"]["negative"],
        "duplicates": calc["totals"]["duplicates"],
        "loginsWithSeconds": calc["totals"]["loginsWithSeconds"],
        "exitsWithSeconds": calc["totals"]["exitsWithSeconds"],
        "totalUsers": len(calc["allUsers"]),
        "grandTotalText": format_duration_hms(calc["totals"]["grand"]),
        "bells": [
            {
                "name": f"زنگ {k + 1}",
                "startText": clock_text(inp["bells"][k]["start"]),
                "endText": clock_text(inp["bells"][k]["end"]),
                "users": len(st["users"]),
                "totalText": format_duration_hms(st["reportTotal"]),
                "beforeCapText": format_duration_hms(st["uncapped"]),
                "capped": st["capped"],
                "over60": st["over60"],
            }
            for k, st in enumerate(calc["bellStats"])
        ],
        "qcAllOk": qc_all_ok,
    }


# ==================== سرور محلی و API رابط کاربری ====================

SERVER_REF = None


def open_path_in_windows(path_str: str, reveal_folder: bool = False):
    p = Path(path_str)
    if not p.exists():
        raise FileNotFoundError("فایل موردنظر پیدا نشد.")
    if os.name == "nt":
        if reveal_folder:
            subprocess.Popen(["explorer", "/select,", str(p)])
        else:
            os.startfile(str(p))
    else:
        webbrowser.open(p.parent.as_uri() if reveal_folder else p.as_uri())


def pick_folder_dialog() -> str:
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        folder = filedialog.askdirectory(title="انتخاب پوشهٔ ذخیرهٔ گزارش‌ها")
        root.destroy()
        return folder or ""
    except Exception:
        return ""


def _get_output_dir() -> Path:
    out_dir = Path(load_config().get("output_dir") or get_default_output_dir())
    out_dir.mkdir(parents=True, exist_ok=True)
    return out_dir


def _resolve_archive_file(file_path_str: str) -> Path:
    out_dir = _get_output_dir().resolve()
    target = Path(file_path_str or "").resolve()
    if out_dir not in target.parents or target.suffix.lower() != ".xlsx":
        raise ValueError("مسیر فایل نامعتبر است.")
    if not target.is_file():
        raise FileNotFoundError("فایل موردنظر پیدا نشد.")
    return target


def _format_size(size_bytes: int) -> str:
    if size_bytes < 1024:
        return f"{size_bytes} B"
    if size_bytes < 1024 * 1024:
        return f"{size_bytes / 1024:.1f} KB"
    return f"{size_bytes / (1024 * 1024):.2f} MB"


ARCHIVE_TAGS_FILE = get_app_data_dir() / "archive_tags.json"
ARCHIVE_TAGS_LOCK = threading.Lock()
ARCHIVE_LINKS_FILE = get_app_data_dir() / "archive_links.json"
ARCHIVE_LINKS_LOCK = threading.Lock()
SERVER_PORT = 0
_GOOGLE_LOCK = threading.Lock()
_GOOGLE_OAUTH_STATE = ""
_GOOGLE_ACCESS_TOKEN_CACHE = {"token": "", "expires_at": 0.0}

SCHEDULES_FILE = get_app_data_dir() / "room_schedules.json"
SCHEDULES_LOCK = threading.Lock()
_SCHEDULER_STOP = threading.Event()


def _load_schedules_raw() -> list[dict]:
    if not SCHEDULES_FILE.exists():
        return []
    try:
        data = json.loads(SCHEDULES_FILE.read_text(encoding="utf-8"))
        if isinstance(data, list):
            return [x for x in data if isinstance(x, dict)]
    except Exception:
        logger.exception("Failed to read room_schedules.json")
    return []


def load_schedules() -> list[dict]:
    with SCHEDULES_LOCK:
        return [dict(x) for x in _load_schedules_raw()]


def _save_schedules_raw(items: list[dict]):
    _atomic_write_json(SCHEDULES_FILE, items)


def save_schedule_rule(params: dict) -> dict:
    import uuid
    event_id = int(params.get("eventId") or 0)
    event_title = str(params.get("eventTitle") or "").strip()
    if not event_id or not event_title:
        raise ValueError("لطفاً یک رویداد معتبر انتخاب کنید.")

    act_raw = str(params.get("activateTime") or "").strip()
    deact_raw = str(params.get("deactivateTime") or "").strip()
    if not act_raw and not deact_raw:
        raise ValueError("حداقل یکی از ساعت‌های فعال‌سازی یا غیرفعال‌سازی را وارد کنید.")

    act_txt = ""
    if act_raw:
        sec = parse_clock(act_raw)
        if sec is None:
            raise ValueError("ساعت فعال‌سازی نامعتبر است (نمونه: 11:45).")
        act_txt = f"{sec // 3600:02d}:{(sec % 3600) // 60:02d}"

    deact_txt = ""
    if deact_raw:
        sec = parse_clock(deact_raw)
        if sec is None:
            raise ValueError("ساعت غیرفعال‌سازی نامعتبر است (نمونه: 13:30).")
        deact_txt = f"{sec // 3600:02d}:{(sec % 3600) // 60:02d}"

    raw_days = params.get("days") or []
    days = sorted({int(d) for d in raw_days if isinstance(d, (int, str)) and str(d).isdigit() and 0 <= int(d) <= 6})
    terminate_flag = bool(params.get("terminateOnDeactivate"))
    rule_id = str(params.get("id") or "").strip() or uuid.uuid4().hex[:10]

    with SCHEDULES_LOCK:
        items = _load_schedules_raw()
        existing = next((x for x in items if x.get("id") == rule_id), None)
        rule = {
            "id": rule_id,
            "eventId": event_id,
            "eventTitle": event_title,
            "enabled": bool(params.get("enabled", True)),
            "days": days,
            "activateTime": act_txt,
            "deactivateTime": deact_txt,
            "terminateOnDeactivate": terminate_flag,
            "lastActivateKey": existing.get("lastActivateKey", "") if existing else "",
            "lastDeactivateKey": existing.get("lastDeactivateKey", "") if existing else "",
            "lastResult": existing.get("lastResult", "") if existing else "",
        }
        if existing:
            items = [rule if x.get("id") == rule_id else x for x in items]
        else:
            items.append(rule)
        _save_schedules_raw(items)
        return rule


def toggle_schedule_rule(rule_id: str, enabled: bool) -> dict:
    with SCHEDULES_LOCK:
        items = _load_schedules_raw()
        for x in items:
            if x.get("id") == rule_id:
                x["enabled"] = bool(enabled)
                _save_schedules_raw(items)
                return dict(x)
    raise ValueError("قانون زمان‌بندی پیدا نشد.")


def delete_schedule_rule(rule_id: str) -> dict:
    with SCHEDULES_LOCK:
        items = _load_schedules_raw()
        new_items = [x for x in items if x.get("id") != rule_id]
        if len(new_items) == len(items):
            raise ValueError("قانون زمان‌بندی پیدا نشد.")
        _save_schedules_raw(new_items)
        return {"deleted": True}


def _run_scheduler_tick(now_dt: datetime | None = None):
    if now_dt is None:
        now_dt = datetime.now(timezone.utc).astimezone(TEHRAN_TZ)
    today_greg = f"{now_dt.year:04d}-{now_dt.month:02d}-{now_dt.day:02d}"
    jdate = _gregorian_to_jalali(now_dt.year, now_dt.month, now_dt.day)
    now_hms = f"{now_dt.hour:02d}:{now_dt.minute:02d}:{now_dt.second:02d}"
    cur_sec = now_dt.hour * 3600 + now_dt.minute * 60 + now_dt.second
    ir_wd = (now_dt.weekday() + 2) % 7  # 0=شنبه ... 6=جمعه

    with SCHEDULES_LOCK:
        items = _load_schedules_raw()

    actions = []
    for r in items:
        if not r.get("enabled"):
            continue
        days = r.get("days") or []
        if days and ir_wd not in days:
            continue
        act_t = r.get("activateTime") or ""
        if act_t:
            act_sec = parse_clock(act_t)
            act_key = f"{today_greg}@{act_t}"
            if act_sec is not None and act_sec <= cur_sec < act_sec + 120 and r.get("lastActivateKey") != act_key:
                actions.append(("activate", r["id"], int(r["eventId"]), r["eventTitle"], act_key, False))
        deact_t = r.get("deactivateTime") or ""
        if deact_t:
            deact_sec = parse_clock(deact_t)
            deact_key = f"{today_greg}@{deact_t}"
            if deact_sec is not None and deact_sec <= cur_sec < deact_sec + 120 and r.get("lastDeactivateKey") != deact_key:
                actions.append(("deactivate", r["id"], int(r["eventId"]), r["eventTitle"], deact_key, bool(r.get("terminateOnDeactivate"))))

    if not actions:
        return

    for kind, rid, eid, etitle, fire_key, term_flag in actions:
        # ابتدا کلید را ثبت می‌کنیم تا اجرای هم‌زمان یا تکرار در خطا تکرار نشود
        with SCHEDULES_LOCK:
            cur_items = _load_schedules_raw()
            for x in cur_items:
                if x.get("id") == rid:
                    if kind == "activate":
                        x["lastActivateKey"] = fire_key
                    else:
                        x["lastDeactivateKey"] = fire_key
            _save_schedules_raw(cur_items)

        try:
            if kind == "activate":
                set_event_status(eid, True)
                msg = f"✓ فعال‌سازی خودکار ({jdate} — {now_hms})"
            else:
                set_event_status(eid, False)
                if term_flag:
                    try:
                        terminate_event(eid)
                        msg = f"✓ غیرفعال‌سازی + بستن جلسه ({jdate} — {now_hms})"
                    except Exception as te:
                        msg = f"✓ غیرفعال شد (بستن جلسه: {te}) — {jdate} {now_hms}"
                else:
                    msg = f"✓ غیرفعال‌سازی خودکار ({jdate} — {now_hms})"
            logger.info("Scheduler executed %s for event_id=%s (%s)", kind, eid, etitle)
        except Exception as e:
            msg = f"✕ خطا در {('فعال‌سازی' if kind == 'activate' else 'غیرفعال‌سازی')} ({jdate} — {now_hms}): {e}"
            logger.exception("Scheduler failed %s for event_id=%s", kind, eid)

        with SCHEDULES_LOCK:
            cur_items = _load_schedules_raw()
            for x in cur_items:
                if x.get("id") == rid:
                    x["lastResult"] = msg
            _save_schedules_raw(cur_items)


def _scheduler_loop():
    logger.info("Room scheduler thread started")
    while not _SCHEDULER_STOP.is_set():
        try:
            if get_api_key(require=False):
                _run_scheduler_tick()
        except Exception:
            logger.exception("Scheduler loop tick error")
        _SCHEDULER_STOP.wait(10.0)
    logger.info("Room scheduler thread stopped")


# ==================== بررسی و نصب خودکار آپدیت از GitHub Releases ====================

def _parse_semver(v: str) -> tuple[int, ...]:
    nums = re.findall(r"\d+", str(v or ""))
    return tuple(int(x) for x in nums[:4]) if nums else (0,)


def check_for_updates() -> dict:
    sess = _get_thread_session()
    resp = sess.get(
        GITHUB_LATEST_RELEASE_URL,
        headers={
            "Accept": "application/vnd.github+json",
            "User-Agent": f"{APP_NAME}/{APP_VERSION}",
        },
        timeout=15,
    )
    if resp.status_code == 404:
        return {
            "currentVersion": APP_VERSION,
            "latestVersion": APP_VERSION,
            "hasUpdate": False,
            "notes": "هنوز هیچ Release منتشر نشده است.",
            "downloadUrl": "",
            "htmlUrl": f"https://github.com/{GITHUB_REPO}/releases",
            "isFrozen": getattr(sys, "frozen", False),
        }
    if resp.status_code != 200:
        raise RuntimeError(f"خطا در بررسی آپدیت از گیت‌هاب (کد {resp.status_code})")

    data = resp.json()
    tag = str(data.get("tag_name") or "").lstrip("vV").strip()
    assets = data.get("assets") or []
    exe_asset = next((a for a in assets if str(a.get("name") or "").lower().endswith(".exe")), None)
    dl_url = exe_asset.get("browser_download_url", "") if exe_asset else ""
    size_bytes = int(exe_asset.get("size") or 0) if exe_asset else 0
    has_update = bool(tag) and (_parse_semver(tag) > _parse_semver(APP_VERSION))

    return {
        "currentVersion": APP_VERSION,
        "latestVersion": tag or APP_VERSION,
        "hasUpdate": has_update,
        "releaseName": data.get("name") or f"v{tag}",
        "notes": str(data.get("body") or "").strip(),
        "downloadUrl": dl_url,
        "sizeText": _format_size(size_bytes) if size_bytes else "",
        "htmlUrl": data.get("html_url") or f"https://github.com/{GITHUB_REPO}/releases",
        "isFrozen": getattr(sys, "frozen", False),
    }


def apply_windows_update(download_url: str) -> dict:
    if not getattr(sys, "frozen", False) or os.name != "nt":
        raise ValueError("نصب خودکار فقط برای نسخهٔ اجرایی (AlocomReporter.exe) فعال است.")
    url = str(download_url or "").strip()
    allowed_prefixes = (
        f"https://github.com/{GITHUB_REPO}/",
        "https://objects.githubusercontent.com/",
        "https://release-assets.githubusercontent.com/",
    )
    if not url.startswith(allowed_prefixes):
        raise ValueError("آدرس دانلود آپدیت معتبر نیست.")

    exe_path = Path(sys.executable).resolve()
    if not os.access(exe_path.parent, os.W_OK):
        raise PermissionError(f"دسترسی نوشتن در پوشهٔ برنامه ({exe_path.parent}) وجود ندارد. لطفاً برنامه را در پوشه‌ای مثل Desktop یا Documents قرار دهید یا به‌صورت Administrator اجرا کنید.")
    tmp_exe = exe_path.with_name(f"{exe_path.stem}_new.exe")
    logger.info("Downloading update from %s to %s", url, tmp_exe)

    sess = _get_thread_session()
    with sess.get(url, stream=True, timeout=120, headers={"User-Agent": f"{APP_NAME}/{APP_VERSION}"}) as r:
        if r.status_code != 200:
            raise RuntimeError(f"دانلود فایل آپدیت ناموفق بود (کد {r.status_code}).")
        with open(tmp_exe, "wb") as f:
            for chunk in r.iter_content(chunk_size=65536):
                if chunk:
                    f.write(chunk)

    if tmp_exe.stat().st_size < 1024 * 1024:
        tmp_exe.unlink(missing_ok=True)
        raise RuntimeError("فایل دانلودشده ناقص است.")

    import tempfile
    bat_path = Path(tempfile.gettempdir()) / f"alocom_update_{os.getpid()}.bat"
    bat_content = (
        "@echo off\r\n"
        "chcp 65001 >nul\r\n"
        "ping 127.0.0.1 -n 3 >nul\r\n"
        "set RETRIES=0\r\n"
        ":retry\r\n"
        f'move /y "{tmp_exe}" "{exe_path}" >nul 2>&1\r\n'
        "if errorlevel 1 (\r\n"
        "  set /a RETRIES+=1\r\n"
        "  if %RETRIES% lss 20 (\r\n"
        "    ping 127.0.0.1 -n 2 >nul\r\n"
        "    goto retry\r\n"
        "  )\r\n"
        "  exit /b 1\r\n"
        ")\r\n"
        f'start "" "{exe_path}"\r\n'
        'del "%~f0"\r\n'
    )
    bat_path.write_text(bat_content, encoding="utf-8")
    subprocess.Popen(["cmd.exe", "/c", str(bat_path)], creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    logger.info("Update script launched, shutting down for restart")

    def _delayed_shutdown():
        time.sleep(0.5)
        _SCHEDULER_STOP.set()
        if SERVER_REF is not None:
            SERVER_REF.shutdown()

    threading.Thread(target=_delayed_shutdown, daemon=True).start()
    return {"restarting": True}


# ==================== ثبت‌نام گروهی و مدیریت نقش کاربران ====================

_RE_USERNAME = re.compile(r"^[A-Za-z0-9_.@-]{2,40}$")
_RE_CELLPHONE = re.compile(r"^09\d{9}$")
_VALID_ROLES = {"participant", "assistant", "teacher"}
_ROLE_ALIASES = {
    "participant": "participant",
    "student": "participant",
    "user": "participant",
    "شرکت کننده": "participant",
    "شرکت‌کننده": "participant",
    "دانش آموز": "participant",
    "دانش‌آموز": "participant",
    "کاربر": "participant",
    "assistant": "assistant",
    "support": "assistant",
    "دستیار": "assistant",
    "پشتیبان": "assistant",
    "teacher": "teacher",
    "admin": "teacher",
    "instructor": "teacher",
    "مدرس": "teacher",
    "استاد": "teacher",
    "معلم": "teacher",
    "مدیر": "teacher",
}
_ENROLL_JOBS: dict[str, dict] = {}
_ENROLL_JOBS_LOCK = threading.Lock()


def normalize_role(raw_role: str | None, default_role: str = "participant") -> str:
    d = default_role if default_role in _VALID_ROLES else "participant"
    if not raw_role:
        return d
    s = _RE_WS.sub(" ", str(raw_role).strip().lower())
    return _ROLE_ALIASES.get(s, d)


def build_enroll_sample_xlsx() -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "User Group"
    ws.freeze_panes = "A2"
    headers = ["username", "password", "name", "surname", "cellphone", "role"]
    ws.append(headers)
    style_header_row(ws, 1, len(headers))
    samples = [
        ["10721463819", "10721463819", "یسرا", "پورسلیمان", "", "participant"],
        ["10721445268", "10721445268", "ستاره", "الوندی", "09121112233", "assistant"],
        ["mehdi.karimi", "12345678", "مهدی", "کریمی", "09125556677", "teacher"],
    ]
    for row in samples:
        ws.append(row)
    for row_cells in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=len(headers)):
        for c in row_cells:
            c.font = _BODY_FONT
            c.number_format = "@"
    auto_fit_columns(ws, len(headers), min_width=16)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _detect_user_col_map(header_row: list) -> dict[str, int]:
    aliases = {
        "name": {"name", "firstname", "first_name", "first name", "نام"},
        "surname": {"surname", "lastname", "last_name", "last name", "نام خانوادگی", "نامخانوادگی", "فامیلی"},
        "username": {"username", "user", "user_name", "نام کاربری", "نامکاربری", "کد ملی", "کدملی"},
        "password": {"password", "pass", "pwd", "رمز", "رمز عبور", "پسورد"},
        "cellphone": {"cellphone", "phone", "mobile", "tel", "شماره تماس", "موبایل", "تلفن", "شماره"},
        "role": {"role", "access", "نقش", "سطح دسترسی"},
    }
    col_map: dict[str, int] = {}
    for idx, h in enumerate(header_row):
        norm = _RE_WS.sub(" ", str(h or "").strip().lower())
        for field, names in aliases.items():
            if norm in names and field not in col_map:
                col_map[field] = idx
    return col_map


def parse_enroll_file(file_name: str, content_b64: str) -> dict:
    raw_bytes = base64.b64decode(content_b64 or "")
    ext = Path(file_name or "").suffix.lower()
    raw_rows: list[list] = []

    if ext == ".csv":
        text = None
        for enc in ("utf-8-sig", "utf-8", "cp1256"):
            try:
                text = raw_bytes.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            raise ValueError("فرمت رمزگذاری فایل CSV پشتیبانی نمی‌شود (از UTF-8 استفاده کنید).")
        raw_rows = list(csv.reader(io.StringIO(text)))
    elif ext in (".xlsx", ".xlsm"):
        wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=True, data_only=True)
        try:
            ws = wb.active
            for r in ws.iter_rows(values_only=True):
                raw_rows.append(list(r))
        finally:
            wb.close()
    else:
        raise ValueError("فقط فایل‌های اکسل (.xlsx) یا CSV پشتیبانی می‌شوند.")

    if len(raw_rows) < 2:
        raise ValueError("فایل خالی است یا فقط ردیف سرستون دارد.")

    col_map = _detect_user_col_map(raw_rows[0])
    missing_cols = [f for f in ("name", "surname", "username") if f not in col_map]
    if missing_cols:
        raise ValueError(
            "ستون‌های اجباری در فایل پیدا نشدند. ستون‌ها باید شامل «نام» (name)، «نام خانوادگی» (surname) و «نام کاربری» (username) باشند."
        )

    valid_rows = []
    invalid_rows = []
    seen_usernames = set()

    for r_idx, row in enumerate(raw_rows[1:], start=2):
        if not any(v is not None and str(v).strip() != "" for v in row):
            continue

        def _cell(field: str) -> str:
            ci = col_map.get(field)
            if ci is None or ci >= len(row) or row[ci] is None:
                return ""
            val = row[ci]
            if isinstance(val, float) and val.is_integer():
                return str(int(val))
            return str(val).strip()

        name = _RE_WS.sub(" ", _cell("name")).strip()
        surname = _RE_WS.sub(" ", _cell("surname")).strip()
        username = to_latin_digits(_cell("username")).strip()
        password = to_latin_digits(_cell("password")).strip()
        phone = to_latin_digits(_cell("cellphone")).strip().replace(" ", "").replace("-", "")
        if phone.startswith("+98"):
            phone = "0" + phone[3:]
        elif phone.startswith("9") and len(phone) == 10:
            phone = "0" + phone
        raw_role = _cell("role")
        role_norm = normalize_role(raw_role, "") if raw_role else ""

        errs = []
        if len(name) < 2 or len(name) > 100:
            errs.append("نام باید بین ۲ تا ۱۰۰ کاراکتر باشد")
        if len(surname) < 2 or len(surname) > 100:
            errs.append("نام خانوادگی باید بین ۲ تا ۱۰۰ کاراکتر باشد")
        if not _RE_USERNAME.match(username):
            errs.append("نام کاربری باید ۲ تا ۴۰ کاراکتر انگلیسی، عدد یا _.@- باشد")
        if phone and not _RE_CELLPHONE.match(phone):
            errs.append("شماره تماس باید ۱۱ رقم با شروع 09 باشد")
        ukey = username.lower()
        if ukey in seen_usernames:
            errs.append("نام کاربری تکراری در فایل")

        if errs:
            invalid_rows.append({"row": r_idx, "username": username, "name": f"{name} {surname}".strip(), "error": "؛ ".join(errs)})
            continue

        seen_usernames.add(ukey)
        valid_rows.append({
            "name": name,
            "surname": surname,
            "username": username,
            "password": password or None,
            "cellphone": phone or None,
            "role": role_norm,
        })

    return {
        "totalRows": len(valid_rows) + len(invalid_rows),
        "validRows": valid_rows,
        "invalidRows": invalid_rows,
    }


def get_agent_labels() -> list:
    api_key = get_api_key(True)
    res = call_alocom_request("GET", "/agents/labels/list", None, api_key)
    return res.get("data") or []


def get_event_members(event_id: int) -> list:
    if not event_id:
        raise ValueError("شناسهٔ رویداد نامعتبر است.")
    api_key = get_api_key(True)
    res = call_alocom_request("GET", f"/agents/events/{int(event_id)}", None, api_key)
    ev = res.get("event") if isinstance(res, dict) and isinstance(res.get("event"), dict) else res
    users = (
        (res.get("enrolledUsers") if isinstance(res, dict) else None)
        or (ev.get("enrolledUsers") if isinstance(ev, dict) else None)
        or (ev.get("users") if isinstance(ev, dict) else None)
        or (res.get("users") if isinstance(res, dict) else None)
        or []
    )
    out = []
    for u in users:
        uid = u.get("userid") or u.get("user_id") or u.get("id")
        piv = u.get("pivot") if isinstance(u.get("pivot"), dict) else {}
        role = u.get("role") or piv.get("role") or "participant"
        out.append({
            "userid": uid,
            "name": u.get("name") or u.get("firstName") or "",
            "surname": u.get("surname") or u.get("lastName") or "",
            "username": u.get("username") or "",
            "cellphone": u.get("cellphone") or u.get("phone") or "",
            "role": role,
        })
    return out


def add_or_update_event_users(event_id: int, users_payload: list[dict]) -> dict:
    if not event_id:
        raise ValueError("شناسهٔ رویداد نامعتبر است.")
    if not users_payload:
        raise ValueError("هیچ کاربری انتخاب نشده است.")
    api_key = get_api_key(True)
    total = 0
    for i in range(0, len(users_payload), 250):
        chunk = users_payload[i:i + 250]
        call_alocom_request("POST", f"/agents/events/{int(event_id)}/add-users", {"users": chunk}, api_key)
        total += len(chunk)
    logger.info("add_or_update_event_users event_id=%s count=%d", event_id, total)
    return {"updatedCount": total}


def remove_event_users(event_id: int, user_ids: list[int]) -> dict:
    if not event_id:
        raise ValueError("شناسهٔ رویداد نامعتبر است.")
    clean_ids = [int(x) for x in user_ids if x]
    if not clean_ids:
        raise ValueError("هیچ کاربری برای حذف انتخاب نشده است.")
    api_key = get_api_key(True)
    total = 0
    for i in range(0, len(clean_ids), 250):
        chunk = clean_ids[i:i + 250]
        call_alocom_request("PATCH", f"/agents/events/{int(event_id)}/remove-users", {"users": chunk}, api_key)
        total += len(chunk)
    logger.info("remove_event_users event_id=%s count=%d", event_id, total)
    return {"removedCount": total}


def _fetch_panel_users_map(api_key: str) -> dict[str, int]:
    all_users = fetch_all_pages("/agents/users/index", {}, 500, api_key)
    umap: dict[str, int] = {}
    for u in all_users:
        uname = str(u.get("username") or "").strip().lower()
        uid = u.get("id")
        if uname and uid:
            umap[uname] = int(uid)
    return umap


def start_bulk_enroll_job(params: dict) -> str:
    import uuid
    event_ids = [int(x) for x in (params.get("eventIds") or []) if x]
    rows = params.get("rows") or []
    default_role = normalize_role(params.get("defaultRole"), "participant")
    override_role = bool(params.get("overrideRole"))
    labels = [int(x) for x in (params.get("labels") or []) if x]

    if not event_ids:
        raise ValueError("لطفاً حداقل یک رویداد مقصد انتخاب کنید.")
    if not rows:
        raise ValueError("هیچ ردیف معتبری برای ثبت‌نام وجود ندارد.")

    api_key = get_api_key(True)
    job_id = uuid.uuid4().hex[:12]
    with _ENROLL_JOBS_LOCK:
        _ENROLL_JOBS[job_id] = {
            "status": "running",
            "percent": 5,
            "message": "در حال دریافت لیست کاربران موجود پنل...",
            "addedExisting": 0,
            "enrolledNew": 0,
            "errors": [],
        }

    def _worker():
        try:
            existing_map = _fetch_panel_users_map(api_key)
            existing_list = []
            new_list = []
            for r in rows:
                uname = str(r.get("username") or "").strip()
                role = default_role if override_role else normalize_role(r.get("role"), default_role)
                uid = existing_map.get(uname.lower())
                if uid:
                    existing_list.append({"userid": uid, "role": role})
                else:
                    item = {
                        "name": r["name"],
                        "surname": r["surname"],
                        "username": uname,
                        "role": role,
                    }
                    if r.get("password"):
                        item["password"] = str(r["password"])
                    if r.get("cellphone"):
                        item["cellphone"] = r["cellphone"]
                    new_list.append(item)

            chunk_size = 250
            ex_chunks = [existing_list[i:i + chunk_size] for i in range(0, len(existing_list), chunk_size)]
            nw_chunks = [new_list[i:i + chunk_size] for i in range(0, len(new_list), chunk_size)]
            total_steps = max(1, len(event_ids) * (len(ex_chunks) + len(nw_chunks)))
            done_steps = 0
            added_cnt = 0
            enrolled_cnt = 0
            errs = []

            for eid in event_ids:
                for ch in ex_chunks:
                    done_steps += 1
                    with _ENROLL_JOBS_LOCK:
                        _ENROLL_JOBS[job_id]["percent"] = min(98, int((done_steps / total_steps) * 90) + 8)
                        _ENROLL_JOBS[job_id]["message"] = f"افزودن کاربران موجود به رویداد {eid} ({done_steps}/{total_steps})..."
                    try:
                        call_alocom_request("POST", f"/agents/events/{eid}/add-users", {"users": ch}, api_key)
                        added_cnt += len(ch)
                    except Exception as e:
                        errs.append(f"رویداد {eid} (کاربران موجود): {e}")

                for ch in nw_chunks:
                    done_steps += 1
                    with _ENROLL_JOBS_LOCK:
                        _ENROLL_JOBS[job_id]["percent"] = min(98, int((done_steps / total_steps) * 90) + 8)
                        _ENROLL_JOBS[job_id]["message"] = f"ثبت‌نام کاربران جدید در رویداد {eid} ({done_steps}/{total_steps})..."
                    try:
                        payload = {"users": ch}
                        if labels:
                            payload["labels"] = labels
                        call_alocom_request("POST", f"/agents/events/{eid}/enroll-users", payload, api_key)
                        enrolled_cnt += len(ch)
                        # پس از ساخت در رویداد اول، برای رویدادهای بعدی در لیست موجود قرار می‌گیرند
                    except Exception as e:
                        errs.append(f"رویداد {eid} (کاربران جدید): {e}")

                # اگر چند رویداد انتخاب شده باشد، کاربران جدید ساخته‌شده در رویداد اول را در پنل مپ می‌کنیم تا در رویداد بعدی دوباره enroll نشوند
                if nw_chunks and len(event_ids) > 1 and eid == event_ids[0]:
                    try:
                        refreshed = _fetch_panel_users_map(api_key)
                        still_new = []
                        for u_item in new_list:
                            uid2 = refreshed.get(u_item["username"].lower())
                            if uid2:
                                existing_list.append({"userid": uid2, "role": u_item["role"]})
                            else:
                                still_new.append(u_item)
                        new_list = still_new
                        ex_chunks = [existing_list[i:i + chunk_size] for i in range(0, len(existing_list), chunk_size)]
                        nw_chunks = [new_list[i:i + chunk_size] for i in range(0, len(new_list), chunk_size)]
                        total_steps = max(done_steps, len(event_ids) * (len(ex_chunks) + len(nw_chunks)))
                    except Exception:
                        pass

            with _ENROLL_JOBS_LOCK:
                _ENROLL_JOBS[job_id].update({
                    "status": "done",
                    "percent": 100,
                    "message": "ثبت‌نام گروهی به پایان رسید.",
                    "addedExisting": added_cnt,
                    "enrolledNew": enrolled_cnt,
                    "errors": errs,
                })
            logger.info("Bulk enroll job=%s done: existing=%d new=%d errors=%d", job_id, added_cnt, enrolled_cnt, len(errs))
        except Exception as e:
            logger.exception("Bulk enroll job=%s failed", job_id)
            with _ENROLL_JOBS_LOCK:
                _ENROLL_JOBS[job_id].update({
                    "status": "error",
                    "percent": 100,
                    "message": str(e),
                    "errors": [str(e)],
                })

    threading.Thread(target=_worker, name=f"EnrollJob-{job_id}", daemon=True).start()
    return job_id


def enroll_by_label(event_ids: list[int], label_id: int, role: str) -> dict:
    clean_eids = [int(x) for x in (event_ids or []) if x]
    if not clean_eids:
        raise ValueError("لطفاً حداقل یک رویداد انتخاب کنید.")
    if not label_id:
        raise ValueError("لطفاً یک برچسب (Label) انتخاب کنید.")
    norm_role = normalize_role(role, "participant")
    api_key = get_api_key(True)
    panel_users = fetch_all_pages("/agents/users/index", {}, 500, api_key)
    matched = []
    for u in panel_users:
        lbls = u.get("labels") or []
        has_lbl = any((isinstance(l, dict) and int(l.get("id") or 0) == int(label_id)) or l == label_id for l in lbls)
        if has_lbl and u.get("id"):
            matched.append({"userid": int(u["id"]), "role": norm_role})
    if not matched:
        raise ValueError("هیچ کاربری با این برچسب در پنل پیدا نشد.")
    total_added = 0
    for eid in clean_eids:
        res = add_or_update_event_users(eid, matched)
        total_added += res["updatedCount"]
    return {"userCount": len(matched), "totalAssignments": total_added}


def _normalize_tags(raw_tags) -> list[str]:
    if not isinstance(raw_tags, list):
        return []
    seen = set()
    out = []
    for t in raw_tags:
        s = _RE_WS.sub(" ", str(t or "")).strip()
        if not s or len(s) > 40:
            continue
        k = s.lower()
        if k not in seen:
            seen.add(k)
            out.append(s)
    return out


def _load_archive_tags() -> dict[str, list[str]]:
    with ARCHIVE_TAGS_LOCK:
        if not ARCHIVE_TAGS_FILE.exists():
            return {}
        try:
            data = json.loads(ARCHIVE_TAGS_FILE.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                return {str(k): _normalize_tags(v) for k, v in data.items() if isinstance(v, list)}
        except Exception:
            pass
        return {}


def _save_archive_tags(tags_map: dict[str, list[str]]):
    with ARCHIVE_TAGS_LOCK:
        cleaned = {k: v for k, v in tags_map.items() if v}
        _atomic_write_json(ARCHIVE_TAGS_FILE, cleaned)


def _load_archive_links() -> dict[str, str]:
    with ARCHIVE_LINKS_LOCK:
        if not ARCHIVE_LINKS_FILE.exists():
            return {}
        try:
            data = json.loads(ARCHIVE_LINKS_FILE.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                return {str(k): str(v) for k, v in data.items() if v}
        except Exception:
            pass
        return {}


def _save_archive_links(links_map: dict[str, str]):
    with ARCHIVE_LINKS_LOCK:
        cleaned = {k: v for k, v in links_map.items() if v}
        _atomic_write_json(ARCHIVE_LINKS_FILE, cleaned)


def set_archive_report_link(file_name: str, url: str):
    if not file_name or not url:
        return
    links = _load_archive_links()
    links[file_name] = url
    _save_archive_links(links)


# ==================== اتصال و آپلود به گوگل‌شیت (OAuth2 + Drive API) ====================

def is_google_connected() -> bool:
    cfg = load_config()
    cid = (cfg.get("google_client_id") or "").strip()
    csec = dpapi_decrypt(cfg.get("google_client_secret_enc", "")).strip()
    rtok = dpapi_decrypt(cfg.get("google_refresh_token_enc", "")).strip()
    return bool(cid and csec and rtok)


def start_google_oauth(client_id: str = "", client_secret: str = "") -> str:
    global _GOOGLE_OAUTH_STATE
    cfg = load_config()
    cid = (client_id or cfg.get("google_client_id") or "").strip()
    csec = (client_secret or dpapi_decrypt(cfg.get("google_client_secret_enc", ""))).strip()
    if not cid or not csec:
        raise ValueError("ابتدا Client ID و Client Secret گوگل (یا فایل credentials.json) را وارد کنید.")
    updates = {"google_client_id": cid, "google_client_secret_enc": dpapi_encrypt(csec)}
    save_config(updates)

    if not SERVER_PORT:
        raise RuntimeError("پورت سرور محلی مشخص نیست.")
    import secrets
    with _GOOGLE_LOCK:
        _GOOGLE_OAUTH_STATE = secrets.token_urlsafe(24)
        state = _GOOGLE_OAUTH_STATE
    redirect_uri = f"http://127.0.0.1:{SERVER_PORT}/oauth2callback"
    params = {
        "client_id": cid,
        "redirect_uri": redirect_uri,
        "response_type": "code",
        "scope": GOOGLE_OAUTH_SCOPE,
        "access_type": "offline",
        "prompt": "consent",
        "state": state,
    }
    auth_url = GOOGLE_AUTH_URL + "?" + urllib.parse.urlencode(params)
    webbrowser.open(auth_url)
    return auth_url


def handle_google_oauth_callback(code: str, state: str, error: str) -> tuple[bool, str]:
    global _GOOGLE_OAUTH_STATE
    if error:
        return False, f"گوگل اجازه نداد: {error}"
    with _GOOGLE_LOCK:
        if not code or not state or state != _GOOGLE_OAUTH_STATE:
            return False, "کد یا state نامعتبر است. دوباره تلاش کنید."
        _GOOGLE_OAUTH_STATE = ""

    cfg = load_config()
    cid = (cfg.get("google_client_id") or "").strip()
    csec = dpapi_decrypt(cfg.get("google_client_secret_enc", "")).strip()
    redirect_uri = f"http://127.0.0.1:{SERVER_PORT}/oauth2callback"
    resp = requests.post(
        GOOGLE_TOKEN_URL,
        data={
            "code": code,
            "client_id": cid,
            "client_secret": csec,
            "redirect_uri": redirect_uri,
            "grant_type": "authorization_code",
        },
        timeout=25,
    )
    data = resp.json() if resp.content else {}
    if resp.status_code != 200 or not data.get("access_token"):
        return False, data.get("error_description") or data.get("error") or "دریافت توکن گوگل ناموفق بود."

    refresh_tok = data.get("refresh_token") or dpapi_decrypt(cfg.get("google_refresh_token_enc", ""))
    if not refresh_tok:
        return False, "توکن ماندگار (refresh_token) از گوگل دریافت نشد."

    save_config({"google_refresh_token_enc": dpapi_encrypt(refresh_tok)})
    with _GOOGLE_LOCK:
        _GOOGLE_ACCESS_TOKEN_CACHE["token"] = data["access_token"]
        _GOOGLE_ACCESS_TOKEN_CACHE["expires_at"] = time.time() + int(data.get("expires_in", 3600)) - 60
    return True, "اتصال به حساب گوگل با موفقیت انجام شد! این پنجره را ببندید و به برنامه برگردید."


def disconnect_google_oauth():
    save_config({"google_refresh_token_enc": ""})
    with _GOOGLE_LOCK:
        _GOOGLE_ACCESS_TOKEN_CACHE["token"] = ""
        _GOOGLE_ACCESS_TOKEN_CACHE["expires_at"] = 0.0


def _get_google_access_token() -> str:
    with _GOOGLE_LOCK:
        if _GOOGLE_ACCESS_TOKEN_CACHE["token"] and time.time() < _GOOGLE_ACCESS_TOKEN_CACHE["expires_at"]:
            return _GOOGLE_ACCESS_TOKEN_CACHE["token"]
    cfg = load_config()
    cid = (cfg.get("google_client_id") or "").strip()
    csec = dpapi_decrypt(cfg.get("google_client_secret_enc", "")).strip()
    rtok = dpapi_decrypt(cfg.get("google_refresh_token_enc", "")).strip()
    if not (cid and csec and rtok):
        raise ValueError("حساب گوگل متصل نیست.")
    resp = requests.post(
        GOOGLE_TOKEN_URL,
        data={
            "client_id": cid,
            "client_secret": csec,
            "refresh_token": rtok,
            "grant_type": "refresh_token",
        },
        timeout=25,
    )
    data = resp.json() if resp.content else {}
    if resp.status_code != 200 or not data.get("access_token"):
        raise RuntimeError(data.get("error_description") or data.get("error") or "تمدید توکن گوگل ناموفق بود.")
    with _GOOGLE_LOCK:
        _GOOGLE_ACCESS_TOKEN_CACHE["token"] = data["access_token"]
        _GOOGLE_ACCESS_TOKEN_CACHE["expires_at"] = time.time() + int(data.get("expires_in", 3600)) - 60
    return data["access_token"]


def upload_xlsx_to_google_sheet(file_path: Path, title: str) -> str:
    if not file_path.is_file():
        raise FileNotFoundError("فایل اکسل برای آپلود پیدا نشد.")
    token = _get_google_access_token()
    boundary = "----AlocomReporterBoundary7MA4YWxkTrZu0gW"
    meta_json = json.dumps({
        "name": title,
        "mimeType": "application/vnd.google-apps.spreadsheet",
    }, ensure_ascii=False).encode("utf-8")
    xlsx_bytes = file_path.read_bytes()

    parts = [
        f"--{boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n".encode("utf-8"),
        meta_json,
        f"\r\n--{boundary}\r\nContent-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\r\n\r\n".encode("utf-8"),
        xlsx_bytes,
        f"\r\n--{boundary}--\r\n".encode("utf-8"),
    ]
    body = b"".join(parts)

    sess = _get_thread_session()
    resp = sess.post(
        GOOGLE_DRIVE_UPLOAD_URL + "?uploadType=multipart&fields=id,webViewLink",
        headers={
            "Authorization": f"Bearer {token}",
            "Content-Type": f"multipart/related; boundary={boundary}",
        },
        data=body,
        timeout=90,
    )
    data = resp.json() if resp.content else {}
    if resp.status_code not in (200, 201) or not data.get("id"):
        msg = (data.get("error") or {}).get("message") if isinstance(data.get("error"), dict) else None
        raise RuntimeError(f"خطای آپلود به گوگل‌شیت: {msg or resp.status_code}")

    file_id = data["id"]
    # دسترسی ویرایش برای هر کسی که لینک را دارد (Anyone with link - Editor)
    perm_resp = sess.post(
        f"{GOOGLE_DRIVE_FILES_URL}/{file_id}/permissions",
        headers={
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/json",
        },
        json={"type": "anyone", "role": "writer"},
        timeout=25,
    )
    if perm_resp.status_code not in (200, 201):
        # اگر تنظیم دسترسی عمومی توسط سیاست سازمان محدود شده بود، لینک خود فایل را برگردان
        pass

    return data.get("webViewLink") or f"https://docs.google.com/spreadsheets/d/{file_id}/edit"


def list_archive_reports() -> dict:
    out_dir = _get_output_dir()
    tags_map = _load_archive_tags()
    links_map = _load_archive_links()
    all_tags_set = set()
    items = []
    for p in out_dir.iterdir():
        if not p.is_file() or p.suffix.lower() != ".xlsx" or p.name.startswith("~$"):
            continue
        st = p.stat()
        dt = datetime.fromtimestamp(st.st_mtime, tz=timezone.utc).astimezone(TEHRAN_TZ)
        jdate = _gregorian_to_jalali(dt.year, dt.month, dt.day)
        mtime_text = f"{jdate} {dt.hour:02d}:{dt.minute:02d}:{dt.second:02d}"
        if p.name.startswith("گزارش مدت اتصال"):
            rtype = "invoice"
            rlabel = "فاکتور"
        elif p.name.startswith("گزارش تردد"):
            rtype = "traffic"
            rlabel = "تردد"
        else:
            rtype = "other"
            rlabel = "سایر"
        file_tags = tags_map.get(p.name, [])
        all_tags_set.update(file_tags)
        items.append({
            "fileName": p.name,
            "stem": p.stem,
            "filePath": str(p),
            "sizeBytes": st.st_size,
            "sizeText": _format_size(st.st_size),
            "mtime": st.st_mtime,
            "modifiedAt": mtime_text,
            "reportType": rtype,
            "reportLabel": rlabel,
            "tags": file_tags,
            "googleSheetUrl": links_map.get(p.name, ""),
        })
    items.sort(key=lambda x: x["mtime"], reverse=True)
    return {"outputDir": str(out_dir), "files": items, "allTags": sorted(all_tags_set)}


def set_archive_report_tags(file_path_str: str, raw_tags: list) -> dict:
    target = _resolve_archive_file(file_path_str)
    clean_tags = _normalize_tags(raw_tags)
    tags_map = _load_archive_tags()
    if clean_tags:
        tags_map[target.name] = clean_tags
    else:
        tags_map.pop(target.name, None)
    _save_archive_tags(tags_map)
    return {"fileName": target.name, "tags": clean_tags}


def rename_archive_report(file_path_str: str, new_name: str) -> dict:
    src = _resolve_archive_file(file_path_str)
    clean_stem = sanitize_filename(Path(str(new_name or "").strip()).stem if str(new_name or "").strip().lower().endswith(".xlsx") else str(new_name or "").strip())
    if not clean_stem or clean_stem == "report" and not str(new_name or "").strip():
        raise ValueError("نام جدید فایل نمی‌تواند خالی باشد.")
    dst = src.with_name(clean_stem + ".xlsx")
    if dst == src:
        return {"fileName": dst.name, "filePath": str(dst)}
    if dst.exists():
        raise ValueError("فایلی با این نام از قبل وجود دارد.")
    old_name = src.name
    src.rename(dst)
    tags_map = _load_archive_tags()
    if old_name in tags_map:
        tags_map[dst.name] = tags_map.pop(old_name)
        _save_archive_tags(tags_map)
    links_map = _load_archive_links()
    if old_name in links_map:
        links_map[dst.name] = links_map.pop(old_name)
        _save_archive_links(links_map)
    return {"fileName": dst.name, "filePath": str(dst)}


def delete_archive_reports(file_paths: list[str]) -> dict:
    if not file_paths:
        raise ValueError("فایلی برای حذف انتخاب نشده است.")
    deleted = 0
    tags_map = _load_archive_tags()
    links_map = _load_archive_links()
    tags_changed = False
    links_changed = False
    for fp in file_paths:
        target = _resolve_archive_file(fp)
        if target.name in tags_map:
            tags_map.pop(target.name, None)
            tags_changed = True
        if target.name in links_map:
            links_map.pop(target.name, None)
            links_changed = True
        target.unlink()
        deleted += 1
    if tags_changed:
        _save_archive_tags(tags_map)
    if links_changed:
        _save_archive_links(links_map)
    return {"deletedCount": deleted}


_STATIC_CACHE: dict[str, bytes] = {}


class AppHTTPServer(ThreadingHTTPServer):
    daemon_threads = True
    allow_reuse_address = True


class AppHandler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        pass  # بدون شلوغی لاگ کنسول

    def _safe_write(self, body: bytes):
        try:
            self.wfile.write(body)
        except (BrokenPipeError, ConnectionResetError, ConnectionAbortedError):
            pass

    def _send_json(self, data: dict, status: int = 200):
        body = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self._safe_write(body)

    def _read_json(self) -> dict:
        length = int(self.headers.get("Content-Length", "0") or "0")
        raw = self.rfile.read(length) if length > 0 else b"{}"
        text = raw.decode("utf-8", errors="ignore").strip()
        if not text:
            return {}
        try:
            return json.loads(text)
        except Exception:
            return {}

    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        if path == "/" or path == "/index.html":
            if getattr(sys, "frozen", False) and "html" in _STATIC_CACHE:
                content = _STATIC_CACHE["html"]
            else:
                content = (get_base_dir() / "ui" / "index.html").read_bytes()
                if getattr(sys, "frozen", False):
                    _STATIC_CACHE["html"] = content
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(content)))
            self.end_headers()
            self._safe_write(content)
            return

        if path == "/icon.ico" or path == "/favicon.ico":
            if "ico" in _STATIC_CACHE:
                content = _STATIC_CACHE["ico"]
            else:
                ico_file = get_base_dir() / "icon.ico"
                if not ico_file.is_file():
                    self.send_error(404)
                    return
                content = ico_file.read_bytes()
                _STATIC_CACHE["ico"] = content
            self.send_response(200)
            self.send_header("Content-Type", "image/x-icon")
            self.send_header("Content-Length", str(len(content)))
            self.end_headers()
            self._safe_write(content)
            return

        if path == "/api/settings":
            cfg = load_config()
            key = dpapi_decrypt(cfg.get("api_key_enc", ""))
            masked = (key[:4] + "••••••••" + key[-4:]) if len(key) >= 10 else ("••••••" if key else "")
            gc_sec = dpapi_decrypt(cfg.get("google_client_secret_enc", ""))
            self._send_json({
                "ok": True,
                "hasApiKey": bool(key),
                "maskedApiKey": masked,
                "outputDir": cfg.get("output_dir") or str(get_default_output_dir()),
                "parallelRequests": int(cfg.get("parallel_requests", DEFAULT_PARALLEL_REQUESTS)),
                "googleClientId": cfg.get("google_client_id") or "",
                "hasGoogleClientSecret": bool(gc_sec),
                "googleConnected": is_google_connected(),
                "version": APP_VERSION,
            })
            return

        if path == "/oauth2callback":
            qs = urllib.parse.parse_qs(parsed.query)
            code = (qs.get("code") or [""])[0]
            state = (qs.get("state") or [""])[0]
            err = (qs.get("error") or [""])[0]
            ok, msg = handle_google_oauth_callback(code, state, err)
            color = "#065f46" if ok else "#991b1b"
            bg = "#ecfdf5" if ok else "#fef2f2"
            html = f"""<!DOCTYPE html><html dir="rtl" lang="fa"><head><meta charset="utf-8"><title>اتصال به گوگل</title></head>
            <body style="font-family:Tahoma,sans-serif;background:#f4f6fb;display:flex;align-items:center;justify-content:center;height:100vh;margin:0;">
            <div style="background:{bg};color:{color};padding:24px 28px;border-radius:12px;max-width:460px;text-align:center;line-height:1.8;box-shadow:0 6px 20px rgba(0,0,0,.08);">
            <h3 style="margin:0 0 8px;">{'✓ اتصال موفق' if ok else '✕ خطا در اتصال'}</h3>
            <p style="margin:0 0 14px;">{msg}</p>
            <button onclick="window.close()" style="padding:8px 18px;border:none;border-radius:8px;background:#2563eb;color:#fff;cursor:pointer;font:inherit;">بستن پنجره</button>
            </div></body></html>""".encode("utf-8")
            self.send_response(200 if ok else 400)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(html)))
            self.end_headers()
            self.wfile.write(html)
            return

        if path == "/api/events":
            try:
                events = get_events_list()
                self._send_json({"ok": True, "events": events})
            except Exception as e:
                logger.exception("GET /api/events failed")
                self._send_json({"ok": False, "error": str(e)}, status=400)
            return

        if path == "/api/live-dashboard":
            try:
                res = get_live_dashboard_data()
                self._send_json({"ok": True, **res})
            except Exception as e:
                logger.exception("GET /api/live-dashboard failed")
                self._send_json({"ok": False, "error": str(e)}, status=400)
            return

        if path == "/api/schedules":
            try:
                self._send_json({"ok": True, "schedules": load_schedules()})
            except Exception as e:
                logger.exception("GET /api/schedules failed")
                self._send_json({"ok": False, "error": str(e)}, status=400)
            return

        if path == "/api/update/check":
            try:
                res = check_for_updates()
                self._send_json({"ok": True, **res})
            except Exception as e:
                logger.warning("Update check failed: %s", e)
                self._send_json({"ok": False, "error": str(e)}, status=400)
            return

        if path == "/api/labels":
            try:
                self._send_json({"ok": True, "labels": get_agent_labels()})
            except Exception as e:
                logger.exception("GET /api/labels failed")
                self._send_json({"ok": False, "error": str(e)}, status=400)
            return

        if path == "/api/users/sample-xlsx":
            try:
                content = build_enroll_sample_xlsx()
                fname = urllib.parse.quote("نمونه_ثبت_نام_گروهی_الوکام.xlsx")
                self.send_response(200)
                self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{fname}")
                self.send_header("Content-Length", str(len(content)))
                self.end_headers()
                self._safe_write(content)
            except Exception as e:
                logger.exception("GET /api/users/sample-xlsx failed")
                self._send_json({"ok": False, "error": str(e)}, status=400)
            return

        if path == "/api/users/job-status":
            qs = urllib.parse.parse_qs(parsed.query)
            jid = (qs.get("jobId") or [""])[0]
            with _ENROLL_JOBS_LOCK:
                job = dict(_ENROLL_JOBS.get(jid) or {})
            if not job:
                self._send_json({"ok": False, "error": "شناسهٔ عملیات پیدا نشد."}, status=404)
            else:
                self._send_json({"ok": True, **job})
            return

        if path == "/api/archive":
            try:
                res = list_archive_reports()
                self._send_json({"ok": True, **res})
            except Exception as e:
                logger.exception("GET /api/archive failed")
                self._send_json({"ok": False, "error": str(e)}, status=400)
            return

        if path == "/api/logs":
            try:
                qs = urllib.parse.parse_qs(parsed.query)
                n_lines = max(20, min(1000, int((qs.get("lines") or ["150"])[0])))
                text = ""
                if LOG_FILE.is_file():
                    all_lines = LOG_FILE.read_text(encoding="utf-8", errors="replace").splitlines()
                    text = "\n".join(all_lines[-n_lines:])
                self._send_json({"ok": True, "logPath": str(LOG_FILE), "content": text})
            except Exception as e:
                self._send_json({"ok": False, "error": str(e)}, status=400)
            return

        self.send_error(404)

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        try:
            body = self._read_json()

            if path == "/api/settings":
                updates = {}
                if "apiKey" in body and body["apiKey"] is not None:
                    k = str(body["apiKey"]).strip()
                    if k:
                        updates["api_key_enc"] = dpapi_encrypt(k)
                if body.get("clearApiKey"):
                    updates["api_key_enc"] = ""
                if "outputDir" in body and str(body["outputDir"]).strip():
                    out_p = Path(str(body["outputDir"]).strip())
                    out_p.mkdir(parents=True, exist_ok=True)
                    updates["output_dir"] = str(out_p)
                if "parallelRequests" in body:
                    pr = max(1, min(16, int(body["parallelRequests"])))
                    updates["parallel_requests"] = pr
                if "googleClientId" in body and body["googleClientId"] is not None:
                    updates["google_client_id"] = str(body["googleClientId"]).strip()
                if "googleClientSecret" in body and body["googleClientSecret"] is not None:
                    gs = str(body["googleClientSecret"]).strip()
                    if gs:
                        updates["google_client_secret_enc"] = dpapi_encrypt(gs)
                save_config(updates)
                self._send_json({"ok": True})
                return

            if path == "/api/google/start":
                url = start_google_oauth(body.get("clientId", ""), body.get("clientSecret", ""))
                self._send_json({"ok": True, "authUrl": url})
                return

            if path == "/api/google/disconnect":
                disconnect_google_oauth()
                self._send_json({"ok": True})
                return

            if path == "/api/archive/upload-gsheet":
                target = _resolve_archive_file(body.get("filePath", ""))
                url = upload_xlsx_to_google_sheet(target, target.stem)
                set_archive_report_link(target.name, url)
                self._send_json({"ok": True, "googleSheetUrl": url})
                return

            if path == "/api/pick-folder":
                folder = pick_folder_dialog()
                self._send_json({"ok": True, "folder": folder})
                return

            if path == "/api/event-dates":
                res = get_event_available_dates(body.get("eventTitle", ""))
                self._send_json({"ok": True, **res})
                return

            if path == "/api/events/status":
                res = set_event_status(int(body.get("eventId") or 0), bool(body.get("active")))
                self._send_json({"ok": True, **res})
                return

            if path == "/api/events/terminate":
                res = terminate_event(int(body.get("eventId") or 0))
                self._send_json({"ok": True, **res})
                return

            if path == "/api/schedules/save":
                rule = save_schedule_rule(body)
                self._send_json({"ok": True, "rule": rule})
                return

            if path == "/api/schedules/toggle":
                rule = toggle_schedule_rule(str(body.get("id") or ""), bool(body.get("enabled")))
                self._send_json({"ok": True, "rule": rule})
                return

            if path == "/api/schedules/delete":
                res = delete_schedule_rule(str(body.get("id") or ""))
                self._send_json({"ok": True, **res})
                return

            if path == "/api/update/install":
                res = apply_windows_update(str(body.get("downloadUrl") or ""))
                self._send_json({"ok": True, **res})
                return

            if path == "/api/users/parse-file":
                res = parse_enroll_file(body.get("fileName", ""), body.get("contentBase64", ""))
                self._send_json({"ok": True, **res})
                return

            if path == "/api/users/bulk-enroll":
                jid = start_bulk_enroll_job(body)
                self._send_json({"ok": True, "jobId": jid})
                return

            if path == "/api/users/enroll-by-label":
                res = enroll_by_label(body.get("eventIds") or [], int(body.get("labelId") or 0), body.get("role", "participant"))
                self._send_json({"ok": True, **res})
                return

            if path == "/api/events/members":
                members = get_event_members(int(body.get("eventId") or 0))
                self._send_json({"ok": True, "members": members})
                return

            if path == "/api/events/add-users":
                res = add_or_update_event_users(int(body.get("eventId") or 0), body.get("users") or [])
                self._send_json({"ok": True, **res})
                return

            if path == "/api/events/remove-users":
                res = remove_event_users(int(body.get("eventId") or 0), body.get("userIds") or [])
                self._send_json({"ok": True, **res})
                return

            if path == "/api/invoice-report":
                res = create_invoice_report(body)
                self._send_json({"ok": True, **res})
                return

            if path == "/api/traffic-report":
                res = create_traffic_report_xlsx(body)
                self._send_json({"ok": True, **res})
                return

            if path == "/api/open-file":
                open_path_in_windows(body.get("filePath", ""), reveal_folder=bool(body.get("reveal")))
                self._send_json({"ok": True})
                return

            if path == "/api/archive/rename":
                res = rename_archive_report(body.get("filePath", ""), body.get("newName", ""))
                self._send_json({"ok": True, **res})
                return

            if path == "/api/archive/tags":
                res = set_archive_report_tags(body.get("filePath", ""), body.get("tags") or [])
                self._send_json({"ok": True, **res})
                return

            if path == "/api/archive/delete":
                paths = body.get("filePaths")
                if paths is None and body.get("filePath"):
                    paths = [body.get("filePath")]
                res = delete_archive_reports(paths or [])
                self._send_json({"ok": True, **res})
                return

            if path == "/api/open-folder":
                out_dir = _get_output_dir()
                if os.name == "nt":
                    os.startfile(str(out_dir))
                else:
                    webbrowser.open(out_dir.as_uri())
                self._send_json({"ok": True})
                return

            if path == "/api/open-log-folder":
                if os.name == "nt":
                    if LOG_FILE.is_file():
                        subprocess.Popen(["explorer", "/select,", str(LOG_FILE)])
                    else:
                        os.startfile(str(LOG_DIR))
                else:
                    webbrowser.open(LOG_DIR.as_uri())
                self._send_json({"ok": True})
                return

            if path == "/api/shutdown":
                logger.info("Shutdown requested by UI")
                _SCHEDULER_STOP.set()
                self._send_json({"ok": True})
                if SERVER_REF is not None:
                    threading.Thread(target=SERVER_REF.shutdown, daemon=True).start()
                return

            self.send_error(404)
        except Exception as e:
            logger.exception("POST %s failed", path)
            self._send_json({"ok": False, "error": str(e)}, status=400)


# ==================== اجرای پنجرهٔ دسکتاپ روی ویندوز ۱۰ ====================

def find_chromium_browser() -> str | None:
    if os.name != "nt":
        return None
    pf = os.environ.get("PROGRAMFILES", "")
    pf86 = os.environ.get("PROGRAMFILES(X86)", "")
    la = os.environ.get("LOCALAPPDATA", "")
    candidates = [
        os.path.join(pf, "Google", "Chrome", "Application", "chrome.exe"),
        os.path.join(pf86, "Google", "Chrome", "Application", "chrome.exe"),
        os.path.join(la, "Google", "Chrome", "Application", "chrome.exe"),
        os.path.join(pf, "Microsoft", "Edge", "Application", "msedge.exe"),
        os.path.join(pf86, "Microsoft", "Edge", "Application", "msedge.exe"),
        os.path.join(la, "Microsoft", "Edge", "Application", "msedge.exe"),
    ]
    for path in candidates:
        if path and os.path.isfile(path):
            return path
    return shutil.which("chrome.exe") or shutil.which("msedge.exe")


def main():
    global SERVER_REF, SERVER_PORT
    logger.info("Starting %s v%s (frozen=%s)", APP_NAME, APP_VERSION, getattr(sys, "frozen", False))
    server = AppHTTPServer(("127.0.0.1", 0), AppHandler)
    SERVER_REF = server
    port = server.server_address[1]
    SERVER_PORT = port
    url = f"http://127.0.0.1:{port}/"
    logger.info("Local HTTP server listening on %s", url)

    server_thread = threading.Thread(target=server.serve_forever, daemon=True)
    server_thread.start()
    threading.Thread(target=_scheduler_loop, name="RoomScheduler", daemon=True).start()

    browser_exe = find_chromium_browser()
    if browser_exe:
        profile_dir = Path(os.environ.get("LOCALAPPDATA") or get_app_data_dir()) / APP_NAME / "WebProfile"
        profile_dir.mkdir(parents=True, exist_ok=True)
        cmd = [
            browser_exe,
            f"--app={url}",
            f"--user-data-dir={profile_dir}",
            "--window-size=1100,760",
            "--disable-extensions",
            "--no-first-run",
        ]
        try:
            t_start = time.time()
            proc = subprocess.Popen(cmd)
            proc.wait()
            # اگر Edge پنجره را به پردازش پس‌زمینه تحویل داده و سریع بسته شود، سرور را نبند
            if time.time() - t_start < 4.0:
                server_thread.join()
            else:
                _SCHEDULER_STOP.set()
                server.shutdown()
            return
        except Exception:
            pass

    webbrowser.open(url)
    try:
        server_thread.join()
    except KeyboardInterrupt:
        _SCHEDULER_STOP.set()
        server.shutdown()


if __name__ == "__main__":
    main()
