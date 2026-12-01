# -*- coding: utf-8 -*-
import os
import json
import secrets
import time
import io
import hashlib
import hmac
import subprocess
from datetime import datetime
from zoneinfo import ZoneInfo
from typing import Optional, List, Dict, Any

import pandas as pd
import psycopg2
from psycopg2.extras import DictCursor
from fastapi import FastAPI, Request, Response, UploadFile, File, Form, HTTPException, Query
from fastapi.responses import HTMLResponse, RedirectResponse, StreamingResponse, FileResponse
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel

MSK_TZ = ZoneInfo("Europe/Moscow")

# =========================
# КОНФИГ
# =========================
BASE_DIR = "/var/www/svod/data"
BACKUP_DIR = "/var/www/svod/backups"
BACKUP_SCRIPT = "/var/www/svod/make_backup.sh"
EXCEL_DB = os.path.join(BASE_DIR, "база_данных.xlsx")
SESSIONS_FILE = os.path.join(BASE_DIR, "sessions.json")
SHEET_USERS = "Пользователи"


# =========================
# КОНФИГ
# =========================
BASE_DIR = "/var/www/svod/data"
EXCEL_DB = os.path.join(BASE_DIR, "база_данных.xlsx")
SESSIONS_FILE = os.path.join(BASE_DIR, "sessions.json")
SHEET_USERS = "Пользователи"

# --- НАСТРОЙКИ POSTGRESQL ---
PG_HOST = os.getenv("PG_HOST", "localhost")
PG_PORT = os.getenv("PG_PORT", "5432")
PG_DB = os.getenv("PG_DB", "svod_db")
PG_USER = os.getenv("PG_USER", "svod_user")
PG_PASS = os.getenv("PG_PASS", "")

REPORT_YEAR = 2025
ALL_MONTH_KEYS = [f"m{i}" for i in range(1, 13)]
SESSION_TTL_SECONDS = 12 * 60 * 60
SESSION_TTL_L3_SECONDS = 30 * 60
SESSION_COOKIE_NAME = "session_id"

# =========================
# НОВАЯ ИЕРАРХИЯ СТАТУСОВ
# =========================
STATUS_OPEN = "Открыто"
STATUS_SAVED = "Сохранено"
STATUS_EDITED = "На редактировании"
STATUS_CHECKING = "На проверке"
STATUS_FORMED_L2 = "Сформирован свод Уровень 2"
STATUS_READY = "Готов к проверке"
STATUS_FORMED_L1 = "Сформирован свод консолидатором"
STATUS_APPROVED = "Утверждено"

STATUS_PRIORITY = {
    STATUS_APPROVED: 8,
    STATUS_FORMED_L1: 7,
    STATUS_READY: 6,
    STATUS_FORMED_L2: 5,
    STATUS_CHECKING: 4,
    STATUS_EDITED: 3,
    STATUS_SAVED: 2,
    STATUS_OPEN: 1,
}

LOCKED_STATUSES_FOR_PBS = {
    STATUS_SAVED, STATUS_CHECKING,
    STATUS_FORMED_L2, STATUS_READY, STATUS_FORMED_L1, STATUS_APPROVED
}

PBS_EDITABLE_FROM = {STATUS_SAVED, STATUS_EDITED}
PBS_CHECK_FROM = {STATUS_SAVED, STATUS_EDITED}
GRBS_FORM_FROM = {
    STATUS_OPEN, STATUS_SAVED, STATUS_CHECKING, STATUS_EDITED,
    STATUS_FORMED_L2,
}
GRBS_READY_FROM = {STATUS_FORMED_L2}
GRBS_EDIT_FROM = {STATUS_OPEN, STATUS_SAVED, STATUS_CHECKING, STATUS_EDITED, STATUS_FORMED_L2}
L1_FORM_FROM = {STATUS_READY, STATUS_EDITED}
L1_APPROVE_FROM = {STATUS_FORMED_L1}
L1_CANCEL_FROM = {STATUS_APPROVED}

DEFAULT_PERIOD = "2026-01-01"

MONTH_NAMES_RU = ["Январь", "Февраль", "Март", "Апрель", "Май", "Июнь",
                  "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"]
MONTH_NAMES_RU_GEN = ["января", "февраля", "марта", "апреля", "мая", "июня",
                      "июля", "августа", "сентября", "октября", "ноября", "декабря"]

os.makedirs(BASE_DIR, exist_ok=True)

# =========================
# УТИЛИТЫ
# =========================
def to_code_str(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float):
        if value != value:
            return ""
        if value.is_integer():
            return str(int(value))
        return str(value).strip()
    s = str(value).strip()
    if s.lower() in ("nan", "none", "nat"):
        return ""
    return s

def normalize_kod(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float):
        if value != value:
            return ""
        if value.is_integer():
            return str(int(value))
        return str(value).strip()
    s = str(value).strip()
    if s.lower() in ("nan", "none", "nat", ""):
        return ""
    return s

def now_iso() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def now_msk_iso() -> str:
    return datetime.now(MSK_TZ).strftime("%Y-%m-%d %H:%M:%S")


def hash_password(plain_password: str) -> str:
    pwd = to_code_str(plain_password)
    if not pwd:
        return ""
    if pwd.startswith("pbkdf2_sha256$"):
        return pwd
    salt = secrets.token_hex(16)
    dk = hashlib.pbkdf2_hmac("sha256", pwd.encode("utf-8"), salt.encode("utf-8"), 260_000)
    return f"pbkdf2_sha256${salt}${dk.hex()}"


def verify_password(plain_password: str, stored_password: str) -> bool:
    plain = to_code_str(plain_password)
    stored = to_code_str(stored_password)
    if not plain or not stored:
        return False
    if stored.startswith("pbkdf2_sha256$"):
        parts = stored.split("$")
        if len(parts) != 3:
            return False
        _, salt, expected_hex = parts
        dk = hashlib.pbkdf2_hmac("sha256", plain.encode("utf-8"), salt.encode("utf-8"), 260_000)
        return hmac.compare_digest(dk.hex(), expected_hex)
    return hmac.compare_digest(plain, stored)

def period_month(data_sreza: str) -> Optional[int]:
    if not data_sreza:
        return None
    try:
        s = str(data_sreza).strip()
        if len(s) >= 10:
            s = s[:10]
        dt = datetime.strptime(s, "%Y-%m-%d")
        return dt.month
    except Exception:
        return None

def period_year(data_sreza: str) -> Optional[int]:
    if not data_sreza:
        return None
    try:
        s = str(data_sreza).strip()
        if len(s) >= 10:
            s = s[:10]
        dt = datetime.strptime(s, "%Y-%m-%d")
        return dt.year
    except Exception:
        return None

def _prev_period(data_sreza: str) -> Optional[str]:
    if not data_sreza:
        return None
    try:
        s = str(data_sreza).strip()
        if len(s) >= 10:
            s = s[:10]
        dt = datetime.strptime(s, "%Y-%m-%d")
        year = dt.year
        month = dt.month - 1
        if month == 0:
            month = 12
            year -= 1
        return f"{year:04d}-{month:02d}-01"
    except Exception:
        return None

def locked_months_for_period(month: Optional[int]) -> List[str]:
    if month is None or month < 1:
        return []
    if month > 12:
        month = 12
    return [f"m{i}" for i in range(1, month + 1)]

def allowed_month_keys(month: Optional[int]) -> List[str]:
    if month is None or month >= 12:
        return []
    return [f"m{i}" for i in range(month + 1, 13)]

def _normalize_header(s: str) -> str:
    if s is None:
        return ""
    s = str(s)
    for ch in ("\u00a0", "\u2009", "\u202f", "\ufeff"):
        s = s.replace(ch, " ")
    s = " ".join(s.split()).strip().lower()
    return s

def _num_or_none(v) -> Optional[float]:
    s = to_code_str(v).replace(" ", "").replace("\u00a0", "").replace(",", ".")
    if not s:
        return None
    try:
        return float(s)
    except Exception:
        return None

def _is_counter_row(values: List[str]) -> bool:
    cleaned = []
    for v in values:
        s = to_code_str(v)
        if not s:
            continue
        cleaned.append(s)
    if len(cleaned) < 3:
        return False
    try:
        nums = [int(x) for x in cleaned]
    except Exception:
        return False
    if len(set(nums)) != len(nums):
        return False
    if nums != list(range(nums[0], nums[0] + len(nums))):
        return False
    return nums[0] == 1

# =========================
# БД
# =========================
class PGConnWrapper:
    def __init__(self, conn):
        self._conn = conn

    def execute(self, sql, params=None):
        cur = self._conn.cursor()
        if params is not None:
            cur.execute(sql, params)
        else:
            cur.execute(sql)
        return cur

    def cursor(self):
        return self._conn.cursor()

    def commit(self):
        self._conn.commit()

    def rollback(self):
        self._conn.rollback()

    def close(self):
        self._conn.close()


def get_db():
    conn = psycopg2.connect(
        host=PG_HOST, port=PG_PORT, dbname=PG_DB,
        user=PG_USER, password=PG_PASS
    )
    conn.cursor_factory = DictCursor
    return PGConnWrapper(conn)


def db_columns(conn, table: str) -> List[str]:
    try:
        cur = conn.cursor()
        cur.execute("""
            SELECT column_name 
            FROM information_schema.columns 
            WHERE table_name = %s
        """, (table,))
        rows = cur.fetchall()
        return [r["column_name"] for r in rows]
    except Exception as e:
        print(f"Error getting columns: {e}")
        return []

def init_db():
    conn = get_db()
    cur = conn.cursor()
    
    cur.execute("""
        CREATE TABLE IF NOT EXISTS users (
            username TEXT PRIMARY KEY,
            password TEXT,
            full_name TEXT,
            vedomstva TEXT,
            roles TEXT,
            id_uroven_1 TEXT,
            last_period TEXT
        )
    """)
    
    cur.execute("""
        CREATE TABLE IF NOT EXISTS kbk (
            id SERIAL PRIMARY KEY,
            data_sreza TEXT,
            kod_vedomstva TEXT,
            vid_rashoda TEXT,
            kod_meropriyatiya TEXT,
            kod_istochnika TEXT,
            summa_sbr DOUBLE PRECISION,
            grbs_m1 DOUBLE PRECISION, grbs_m2 DOUBLE PRECISION, grbs_m3 DOUBLE PRECISION, grbs_m4 DOUBLE PRECISION,
            grbs_m5 DOUBLE PRECISION, grbs_m6 DOUBLE PRECISION, grbs_m7 DOUBLE PRECISION, grbs_m8 DOUBLE PRECISION,
            grbs_m9 DOUBLE PRECISION, grbs_m10 DOUBLE PRECISION, grbs_m11 DOUBLE PRECISION, grbs_m12 DOUBLE PRECISION
        )
    """)
    
    cur.execute("""
        CREATE TABLE IF NOT EXISTS values_by_pbs (
            kbk_id INTEGER,
            id_uroven_1 TEXT,
            m1 DOUBLE PRECISION, m2 DOUBLE PRECISION, m3 DOUBLE PRECISION, m4 DOUBLE PRECISION,
            m5 DOUBLE PRECISION, m6 DOUBLE PRECISION, m7 DOUBLE PRECISION, m8 DOUBLE PRECISION,
            m9 DOUBLE PRECISION, m10 DOUBLE PRECISION, m11 DOUBLE PRECISION, m12 DOUBLE PRECISION,
            status TEXT,
            updated_at TEXT,
            PRIMARY KEY (kbk_id, id_uroven_1)
        )
    """)
    
    cur.execute("""
        CREATE TABLE IF NOT EXISTS pbs_status (
            data_sreza TEXT,
            id_uroven_1 TEXT,
            status TEXT,
            updated_at TEXT,
            PRIMARY KEY (data_sreza, id_uroven_1)
        )
    """)
    
    cur.execute("""
        CREATE TABLE IF NOT EXISTS grbs_status (
            data_sreza TEXT,
            id_grbs TEXT,
            status TEXT,
            updated_at TEXT,
            PRIMARY KEY (data_sreza, id_grbs)
        )
    """)
    
    cur.execute("""
        CREATE TABLE IF NOT EXISTS level1_status (
            data_sreza TEXT PRIMARY KEY,
            status TEXT,
            updated_at TEXT
        )
    """)
    
    cur.execute("""
        CREATE TABLE IF NOT EXISTS loaded_sreza (
            data_sreza TEXT PRIMARY KEY,
            loaded_at TEXT
        )
    """)
    
    cur.execute("""
        CREATE TABLE IF NOT EXISTS site_messages (
            key TEXT PRIMARY KEY,
            text TEXT,
            color TEXT,
            font_size INTEGER,
            updated_at TEXT,
            updated_by TEXT
        )
    """)
    
    cur.execute("""
        CREATE TABLE IF NOT EXISTS status_history (
            id SERIAL PRIMARY KEY,
            created_at TEXT,
            username TEXT,
            full_name TEXT,
            data_sreza TEXT,
            target_id TEXT,
            action TEXT,
            new_status TEXT
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS kbk_daily (
            id SERIAL PRIMARY KEY,
            data_sreza TEXT,
            kod_vedomstva TEXT,
            vid_rashoda TEXT,
            kod_meropriyatiya TEXT,
            kod_istochnika TEXT,
            summa_sbr DOUBLE PRECISION
        )
    """)

    cur.execute("ALTER TABLE kbk_daily ADD COLUMN IF NOT EXISTS is_custom INTEGER DEFAULT 0")

    cur.execute("""
        CREATE TABLE IF NOT EXISTS daily_locked_days (
            data_sreza TEXT PRIMARY KEY,
            locked_days TEXT,
            updated_at TEXT,
            updated_by TEXT
        )
    """)

    day_cols_sql = ", ".join([f"d{i} DOUBLE PRECISION" for i in range(1, 32)])
    cur.execute(f"""
        CREATE TABLE IF NOT EXISTS values_by_pbs_daily (
            kbk_id INTEGER,
            id_uroven_1 TEXT,
            {day_cols_sql},
            status TEXT,
            updated_at TEXT,
            PRIMARY KEY (kbk_id, id_uroven_1)
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS pbs_status_daily (
            data_sreza TEXT,
            id_uroven_1 TEXT,
            status TEXT,
            updated_at TEXT,
            PRIMARY KEY (data_sreza, id_uroven_1)
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS grbs_status_daily (
            data_sreza TEXT,
            id_grbs TEXT,
            status TEXT,
            updated_at TEXT,
            PRIMARY KEY (data_sreza, id_grbs)
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS level1_status_daily (
            data_sreza TEXT PRIMARY KEY,
            status TEXT,
            updated_at TEXT
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS chat_messages (
            id SERIAL PRIMARY KEY,
            sender TEXT NOT NULL,
            recipient TEXT NOT NULL,
            body TEXT NOT NULL,
            created_at TEXT NOT NULL,
            is_read INTEGER DEFAULT 0
        )
    """)
    cur.execute("CREATE INDEX IF NOT EXISTS idx_chat_recipient ON chat_messages(recipient, is_read)")

    conn.commit()
    conn.close()

def migrate_values_columns():
    conn = get_db()
    cols = db_columns(conn, "values_by_pbs")
    if not cols:
        conn.close()
        return
    added = False
    for i in range(1, 13):
        if f"m{i}" not in cols:
            conn.execute(f"ALTER TABLE values_by_pbs ADD COLUMN m{i} DOUBLE PRECISION")
            added = True
    if added:
        conn.commit()
    conn.close()

def migrate_kbk_grbs_months():
    conn = get_db()
    cols = db_columns(conn, "kbk")
    if not cols:
        conn.close()
        return
    added = False
    for i in range(1, 13):
        if f"grbs_m{i}" not in cols:
            conn.execute(f"ALTER TABLE kbk ADD COLUMN grbs_m{i} DOUBLE PRECISION")
            added = True
    if added:
        conn.commit()
    conn.close()

def migrate_users_last_period():
    conn = get_db()
    cols = db_columns(conn, "users")
    if not cols:
        conn.close()
        return
    if "last_period" not in cols:
        conn.execute("ALTER TABLE users ADD COLUMN last_period TEXT")
        conn.commit()
    conn.close()

def migrate_users_full_name():
    conn = get_db()
    cols = db_columns(conn, "users")
    if not cols:
        conn.close()
        return
    if "full_name" not in cols:
        conn.execute("ALTER TABLE users ADD COLUMN full_name TEXT")
        conn.commit()
    conn.close()

def migrate_site_messages_columns():
    conn = get_db()
    cols = db_columns(conn, "site_messages")
    if not cols:
        conn.close()
        return
    added = False
    if "color" not in cols:
        conn.execute("ALTER TABLE site_messages ADD COLUMN color TEXT")
        added = True
    if "font_size" not in cols:
        conn.execute("ALTER TABLE site_messages ADD COLUMN font_size INTEGER")
        added = True
    if added:
        conn.commit()
    conn.close()

def migrate_users_parent_user():
    conn = get_db()
    cols = db_columns(conn, "users")
    if cols and "parent_user" not in cols:
        conn.execute("ALTER TABLE users ADD COLUMN parent_user TEXT DEFAULT ''")
        conn.commit()
    conn.close()

def migrate_users_from_excel():
    try:
        if not os.path.exists(EXCEL_DB):
            return
        df = pd.read_excel(EXCEL_DB, sheet_name=SHEET_USERS, dtype=str)
    except Exception as e:
        print(f"[migrate_users_from_excel] skip: {e}")
        return
    if df is None or df.empty:
        return

    colmap = {}
    for c in df.columns:
        lc = str(c).strip().lower()
        if lc in ("username", "логин", "user"):
            colmap["username"] = c
        elif lc in ("password", "пароль", "pass"):
            colmap["password"] = c
        elif lc in ("full_name", "наименование", "фио", "название"):
            colmap["full_name"] = c
        elif lc in ("vedomstva", "ведомства", "ведомство"):
            colmap["vedomstva"] = c
        elif lc in ("roles", "роли", "роль"):
            colmap["roles"] = c
        elif lc in ("id_uroven_1", "id уровня 1", "id_uroven1", "id уровня1"):
            colmap["id_uroven_1"] = c

    if "username" not in colmap:
        return

    conn = get_db()
    has_fn = "full_name" in db_columns(conn, "users")
    for _, row in df.iterrows():
        uname = to_code_str(row.get(colmap.get("username", ""), ""))
        if not uname:
            continue
        pwd = to_code_str(row.get(colmap.get("password", ""), ""))
        fn = to_code_str(row.get(colmap.get("full_name", ""), ""))
        ved = to_code_str(row.get(colmap.get("vedomstva", ""), ""))
        roles = to_code_str(row.get(colmap.get("roles", ""), ""))
        id1 = to_code_str(row.get(colmap.get("id_uroven_1", ""), ""))
        
        if has_fn:
            conn.execute(
                """INSERT INTO users(username, password, full_name, vedomstva, roles, id_uroven_1) 
                   VALUES (%s,%s,%s,%s,%s,%s) 
                   ON CONFLICT (username) DO UPDATE 
                   SET password=EXCLUDED.password, full_name=EXCLUDED.full_name, vedomstva=EXCLUDED.vedomstva, roles=EXCLUDED.roles, id_uroven_1=EXCLUDED.id_uroven_1""",
                (uname, pwd, fn, ved, roles, id1),
            )
        else:
            conn.execute(
                """INSERT INTO users(username, password, vedomstva, roles, id_uroven_1) 
                   VALUES (%s,%s,%s,%s,%s) 
                   ON CONFLICT (username) DO UPDATE 
                   SET password=EXCLUDED.password, vedomstva=EXCLUDED.vedomstva, roles=EXCLUDED.roles, id_uroven_1=EXCLUDED.id_uroven_1""",
                (uname, pwd, ved, roles, id1),
            )
    conn.commit()
    conn.close()

# =========================
# СЕССИИ
# =========================
_sessions_cache: Dict[str, Dict[str, Any]] = {}
_sessions_loaded = False

def _load_sessions():
    global _sessions_cache, _sessions_loaded
    if _sessions_loaded:
        return
    _sessions_loaded = True
    try:
        if os.path.exists(SESSIONS_FILE):
            with open(SESSIONS_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                _sessions_cache = data
    except Exception as e:
        print(f"[sessions] load error: {e}")
        _sessions_cache = {}

def _save_sessions():
    try:
        tmp = SESSIONS_FILE + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(_sessions_cache, f, ensure_ascii=False, indent=2)
        os.replace(tmp, SESSIONS_FILE)
    except Exception as e:
        print(f"[sessions] save error: {e}")

def _cleanup_sessions():
    now_ts = time.time()
    expired = [sid for sid, s in _sessions_cache.items() if s.get("expires_at", 0) < now_ts]
    for sid in expired:
        _sessions_cache.pop(sid, None)
    if expired:
        _save_sessions()

def _ttl_for_user(user: Dict[str, Any]) -> int:
    if user_is_level3(user) and not is_admin_user(user):
        return SESSION_TTL_L3_SECONDS
    return SESSION_TTL_SECONDS


def get_session(session_id: Optional[str]) -> Optional[Dict[str, Any]]:
    if not session_id:
        return None
    _load_sessions()
    _cleanup_sessions()
    s = _sessions_cache.get(session_id)
    if not s:
        return None
    now_ts = time.time()
    if s.get("expires_at", 0) < now_ts:
        _sessions_cache.pop(session_id, None)
        _save_sessions()
        return None
    user_data = s.get("user") or {}
    # Продлеваем сессию и сбрасываем пометку о закрытии (если это было F5)
    s["expires_at"] = now_ts + _ttl_for_user(user_data)
    _sessions_cache[session_id] = s
    _save_sessions()
    return s


def put_session(user: Dict[str, Any]) -> str:
    _load_sessions()
    sid = secrets.token_urlsafe(32)
    _sessions_cache[sid] = {"user": user, "expires_at": time.time() + _ttl_for_user(user)}
    _save_sessions()
    return sid


def schedule_session_close(session_id: Optional[str], delay_sec: int = 5):
    """Ставит сессии время жизни 5 сек: при F5 она продлится, при закрытии окна — сгорит."""
    if not session_id:
        return
    _load_sessions()
    s = _sessions_cache.get(session_id)
    if not s:
        return
    s["expires_at"] = time.time() + delay_sec
    _sessions_cache[session_id] = s
    _save_sessions()



def delete_session(session_id: Optional[str]):
    if not session_id:
        return
    _load_sessions()
    if session_id in _sessions_cache:
        _sessions_cache.pop(session_id, None)
        _save_sessions()

def delete_sessions_by_username(username: str) -> int:
    target = to_code_str(username)
    if not target:
        return 0
    _load_sessions()
    to_remove = [
        sid for sid, s in _sessions_cache.items()
        if to_code_str((s.get("user") or {}).get("username")) == target
    ]
    for sid in to_remove:
        _sessions_cache.pop(sid, None)
    if to_remove:
        _save_sessions()
    return len(to_remove)


def active_sessions_count_map() -> Dict[str, int]:
    _load_sessions()
    _cleanup_sessions()
    counts: Dict[str, int] = {}
    for s in _sessions_cache.values():
        uname = to_code_str((s.get("user") or {}).get("username"))
        if uname:
            counts[uname] = counts.get(uname, 0) + 1
    return counts

# =========================
# ХЕЛПЕРЫ ПОЛЬЗОВАТЕЛЯ
# =========================
def _roles_list(user: Dict[str, Any]) -> List[str]:
    raw = (user or {}).get("roles") or ""
    parts = []
    for p in str(raw).replace(";", ",").split(","):
        p = p.strip().lower()
        if p:
            parts.append(p)
    return parts

def user_has_role(user: Dict[str, Any], role: str) -> bool:
    return role.strip().lower() in _roles_list(user or {})

def is_admin_user(user: Dict[str, Any]) -> bool:
    return user_has_role(user, "admin") or user_has_role(user, "админ")

def user_has_all_access(user: Dict[str, Any]) -> bool:
    if is_admin_user(user) or user_has_role(user, "all") or user_has_role(user, "все"):
        return True
    raw = (user or {}).get("vedomstva") or ""
    items = [p.strip().lower() for p in str(raw).replace(";", ",").split(",") if p.strip()]
    return any(v in ("all", "все") for v in items)

def user_is_level3(user: Dict[str, Any]) -> bool:
    return user_has_role(user, "level_3") or user_has_role(user, "3") or user_has_role(user, "3 уровень")

def user_is_level2(user: Dict[str, Any]) -> bool:
    return user_has_role(user, "level_2") or user_has_role(user, "2") or user_has_role(user, "2 уровень")

def user_is_level1(user: Dict[str, Any]) -> bool:
    return user_has_role(user, "level_1") or user_has_role(user, "1") or user_has_role(user, "1 уровень")

def user_vedomstva_list(user: Dict[str, Any]) -> List[str]:
    raw = (user or {}).get("vedomstva") or ""
    items = [p.strip() for p in str(raw).replace(";", ",").split(",") if p.strip()]
    return [v for v in items if v.lower() not in ("all", "все")]

def _first_ved(user: Dict[str, Any]) -> str:
    ved_list = user_vedomstva_list(user)
    return ved_list[0] if ved_list else ""

def _level_marker(user: Dict[str, Any]) -> str:
    raw = to_code_str((user or {}).get("id_uroven_1")).strip().lower()
    if raw in ("pbs", "grbs"):
        return raw
    return ""

def _resolve_uid(user: Dict[str, Any]) -> str:
    raw = to_code_str((user or {}).get("id_uroven_1")).strip()
    marker = _level_marker(user)
    ved = _first_ved(user)
    uname = to_code_str((user or {}).get("username")).strip()

    if marker == "pbs":
        return f"podved_{ved}_{uname}_1" if (ved and uname) else ""

    if marker == "grbs":
        return f"grbs{ved}" if ved else ""

    if raw and raw not in ("-", "pbs", "grbs"):
        return raw
    if user_is_level3(user) and not user_is_level2(user):
        return f"podved_{ved}_{uname}_1" if (ved and uname) else ""
    if user_is_level2(user):
        return f"grbs{ved}" if ved else ""
    return ""


def fallback_id_uroven_1(user: Dict[str, Any]) -> str:
    if user_is_level3(user):
        return _resolve_pbs_uid(user)
    return _resolve_uid(user)


def fallback_from_kod(row_kod: str) -> str:
    kod = to_code_str(row_kod)
    if not kod:
        return ""
    return f"podved_{kod}_1"

def get_current_user(request: Request) -> Dict[str, Any]:
    sid = request.cookies.get(SESSION_COOKIE_NAME)
    sess = get_session(sid)
    if not sess:
        return {}
    return sess.get("user") or {}

def require_user(request: Request) -> Dict[str, Any]:
    user = get_current_user(request)
    if not user:
        raise HTTPException(status_code=401, detail="Не авторизован")
    return user

# =========================
# APP
# =========================
app = FastAPI(title="ГИС Свод")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

ARCHIVE_DIR = os.path.join(BASE_DIR, "archive_svods")

def migrate_svod_archive():
    os.makedirs(ARCHIVE_DIR, exist_ok=True)
    conn = get_db()
    conn.execute("""
        CREATE TABLE IF NOT EXISTS svod_archive (
            id SERIAL PRIMARY KEY,
            filename TEXT NOT NULL,
            stored_name TEXT NOT NULL,
            svod_type TEXT NOT NULL,
            data_sreza TEXT NOT NULL,
            created_by TEXT NOT NULL,
            created_by_name TEXT NOT NULL,
            created_at TEXT NOT NULL
        )
    """)
    conn.commit()
    conn.close()

@app.on_event("startup")
def on_startup():
    init_db()
    migrate_values_columns()
    migrate_kbk_grbs_months()
    migrate_users_last_period()
    migrate_users_full_name()
    migrate_users_parent_user()
    migrate_users_from_excel()
    migrate_site_messages_columns()
    migrate_svod_archive()

# =========================
# СХЕМЫ
# =========================
class LoginPayload(BaseModel):
    username: str
    password: str

class SaveForecastRow(BaseModel):
    kbk_id: Optional[int] = None
    kod_vedomstva: Optional[str] = ""
    vid_rashoda: Optional[str] = ""
    kod_meropriyatiya: Optional[str] = ""
    kod_istochnika: Optional[str] = ""
    id_uroven_1: Optional[str] = ""
    m1: Optional[float] = None
    m2: Optional[float] = None
    m3: Optional[float] = None
    m4: Optional[float] = None
    m5: Optional[float] = None
    m6: Optional[float] = None
    m7: Optional[float] = None
    m8: Optional[float] = None
    m9: Optional[float] = None
    m10: Optional[float] = None
    m11: Optional[float] = None
    m12: Optional[float] = None

class SaveForecastPayload(BaseModel):
    data_sreza: str
    rows: List[SaveForecastRow] = []

class MarkReadyPayload(BaseModel):
    data_sreza: str

class FormSvodPayload(BaseModel):
    data_sreza: str

class SendToEditPayload(BaseModel):
    data_sreza: str
    id_uroven_1: Optional[str] = None

class UserPeriodPayload(BaseModel):
    data_sreza: str

class SiteMessagePayload(BaseModel):
    text: str = ""
    color: str = ""
    font_size: int = 0

class EditRequestPayload(BaseModel):
    data_sreza: str

class Level1ActionPayload(BaseModel):
    data_sreza: str
    id_grbs: Optional[str] = None

class AdminUserCreatePayload(BaseModel):
    username: str
    password: str
    full_name: Optional[str] = ""
    vedomstva: Optional[str] = ""
    id_uroven_1: Optional[str] = ""
    roles: List[str] = []
    parent_user: Optional[str] = ""

class AdminUserDeletePayload(BaseModel):
    username: str

class AdminUserPasswordPayload(BaseModel):
    username: str
    password: str

_VALID_ADMIN_ROLE_KEYS = {"level_1", "level_2", "level_3", "all", "admin"}

def _normalize_admin_roles(roles: List[str]) -> str:
    out: List[str] = []
    seen: set = set()
    for r in roles or []:
        key = str(r).strip().lower()
        if not key:
            continue
        if key in ("pbs_au", "пбс (ау)", "пбс ау", "pbs_bu", "пбс (бу)", "пбс бу"):
            key = "level_3"
        elif key in ("grbs", "грбс"):
            key = "level_2"
        elif key in ("consolidator", "консолидатор"):
            key = "level_1"
        if key not in _VALID_ADMIN_ROLE_KEYS:
            continue
        if key in seen:
            continue
        seen.add(key)
        out.append(key)
    return ",".join(out)

def migrate_passwords_to_hash():
    conn = get_db()
    rows = conn.execute("SELECT username, password FROM users").fetchall()
    updated = 0
    for r in rows:
        pwd = to_code_str(r["password"])
        if pwd and not pwd.startswith("pbkdf2_sha256$"):
            conn.execute(
                "UPDATE users SET password = %s WHERE username = %s",
                (hash_password(pwd), r["username"]),
            )
            updated += 1
    if updated:
        conn.commit()
        print(f"[security] Захешировано паролей: {updated}")
    conn.close()

# =========================
# АВТОРИЗАЦИЯ
# =========================
@app.get("/login", response_class=HTMLResponse)
def login_page(request: Request):
    html = """<!DOCTYPE html>
<html lang="ru">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>ИС Прогноз — Вход</title>
<style>
  body { font-family: system-ui, -apple-system, Segoe UI, Roboto, sans-serif; background:#f0f2f5; margin:0; min-height:100vh; }
  .card { background:#fff; border-radius:12px; box-shadow:0 6px 24px rgba(0,0,0,.08); padding:32px; width:360px; max-width:100%; box-sizing:border-box; }
  h1 { font-size:20px; margin:0 0 20px; color:#2d3436; }
  label { display:block; font-size:13px; color:#636e72; margin-bottom:6px; margin-top:14px; }
  input { width:100%; box-sizing:border-box; padding:10px 12px; border:1px solid #dfe6e9; border-radius:8px; font-size:14px; outline:none; }
  input:focus { border-color:#6c5ce7; }
  button { width:100%; margin-top:20px; padding:11px; border:none; border-radius:8px; background:#6c5ce7; color:#fff; font-size:15px; cursor:pointer; }
  button:hover { background:#5a4bd1; }
  .err { color:#e74c3c; font-size:13px; margin-top:10px; min-height:18px; }
  .credit {
    position: fixed;
    right: 16px;
    bottom: 12px;
    font-size: 11px;
    color: #636e72;
    text-align: right;
    line-height: 1.4;
    opacity: 0.85;
    pointer-events: none;
  }
  @media (max-width: 480px) {
    .login-wrap { justify-content: flex-start; }
    .card { padding: 22px 18px; }
    .info-card { padding: 14px 16px; }
    h1 { font-size: 18px; }
    .credit { font-size: 9px; right: 8px; bottom: 6px; opacity: 0.7; }
  }
      .info-card {
    width: 360px;
    max-width: 100%;
    margin: 0 auto 16px auto;
    background: #fff;
    border-radius: 12px;
    box-shadow: 0 6px 24px rgba(0,0,0,.08);
    padding: 18px 20px;
    line-height: 1.5;
    white-space: pre-wrap;
    box-sizing: border-box;
  }
    .info-card-title {
    font-weight: 700;
    font-size: 14px;
    color: #6c5ce7;
    margin-bottom: 8px;
    text-transform: uppercase;
    letter-spacing: 0.5px;
    text-align: center;
  }
  .info-card-text {
    white-space: pre-wrap;
    word-break: break-word;
    font-size: 13px;
    color: #2d3436;
  }
  .hidden { display: none !important; }
  .login-wrap {
    display: flex;
    flex-direction: column;
    align-items: center;
    justify-content: center;
    min-height: 100vh;
    width: 100%;
    padding: 20px 12px;
    box-sizing: border-box;
  }

/* ===== ФИКСАЦИЯ КОЛОНОК КБК + РЕСАЙЗ ===== */
.table-scroll {
  overflow: auto;
  max-height: 70vh;
  border: 1px solid #dfe6e9;
  border-radius: 8px;
  position: relative;
}
table.svod-table {
  border-collapse: separate;
  border-spacing: 0;
  width: max-content;
  min-width: 100%;
  font-size: 13px;
}
table.svod-table th,
table.svod-table td {
  border-right: 1px solid #e5e9ec;
  border-bottom: 1px solid #e5e9ec;
  padding: 6px 8px;
  white-space: nowrap;
  background: #fff;
}
table.svod-table thead th {
  position: sticky;
  top: 0;
  z-index: 30;
  background: #f5f6fa;
  font-weight: 600;
}
table.svod-table th.kbk-col,
table.svod-table td.kbk-col {
  position: sticky;
  z-index: 20;
  background: #fff;
}
table.svod-table thead th.kbk-col {
  z-index: 40;
  background: #eef0f7;
}
table.svod-table .kbk-col-1 { left: 0;     min-width: 110px; max-width: 110px; }
table.svod-table .kbk-col-2 { left: 110px; min-width: 130px; max-width: 130px; }
table.svod-table .kbk-col-3 { left: 240px; min-width: 220px; max-width: 220px; }
table.svod-table .kbk-col-4 { left: 460px; min-width: 160px; max-width: 160px; }
table.svod-table .kbk-col-5 { left: 620px; min-width: 150px; max-width: 150px; }
table.svod-table .kbk-col-last::after {
  content: "";
  position: absolute;
  top: 0; right: -1px;
  width: 1px; height: 100%;
  background: #cfd6dc;
  box-shadow: 4px 0 6px -2px rgba(0,0,0,.15);
}
.col-resizer {
  position: absolute;
  top: 0; right: 0;
  width: 6px; height: 100%;
  cursor: col-resize;
  user-select: none;
  z-index: 50;
}
.col-resizer:hover { background: rgba(108, 92, 231, .25); }
.th-inner { position: relative; display: block; padding-right: 6px; }
</style>
</head>
<body>
<div class="login-wrap">
<div class="info-card hidden" id="infoBanner">
  <div class="info-card-title">Информация</div>
  <div class="info-card-text" id="infoBannerText"></div>
</div>
<div class="card">
  <h1>ИС Прогноз — Вход</h1>
  <form id="loginForm">
    <label>Логин</label>
    <input id="username" type="text" autocomplete="username" required>
    <label>Пароль</label>
    <input id="password" type="password" autocomplete="current-password" required>
    <button type="submit">Войти</button>
    <div class="err" id="err"></div>
  </form>
</div>
</div><!-- /login-wrap -->

<div class="credit">
  Разработчик: Иванов Артем Александрович<br>
  © 2026 Иванов А.А. Все права защищены.
</div>

<script>
(async function loadSiteMessage() {
  try {
    const r = await fetch('/api/site_message');
    if (!r.ok) return;
    const data = await r.json();
    const text = (data.text || '').trim();
    if (!text) return;
    const banner = document.getElementById('infoBanner');
    const txt = document.getElementById('infoBannerText');
    if (banner && txt) {
      txt.textContent = text;
      if (data.color) {
        txt.style.color = data.color;
      }
      const fs = Number(data.font_size || 0);
      if (fs > 0) {
        txt.style.fontSize = fs + "px";
      }
      banner.classList.remove('hidden');
    }
  } catch (e) { /* тихо игнорируем */ }
})();
document.getElementById('loginForm').addEventListener('submit', async (e) => {
  e.preventDefault();
  const err = document.getElementById('err');
  err.textContent = '';
  const username = document.getElementById('username').value.trim();
  const password = document.getElementById('password').value;
  try {
    const r = await fetch('/api/auth/login', {
      method:'POST', headers:{'Content-Type':'application/json'},
      body: JSON.stringify({username, password})
    });
    const data = await r.json();
    if (!r.ok) { err.textContent = data.detail || 'Ошибка входа'; return; }
    window.location.href = '/lk';
  } catch (e) { err.textContent = 'Сетевая ошибка'; }
});
</script>
</body>
</html>"""
    return HTMLResponse(html)

@app.post("/api/auth/login")
def api_login(payload: LoginPayload, response: Response):
    conn = get_db()
    row = conn.execute(
        """SELECT username, password, full_name, vedomstva, roles, id_uroven_1
           FROM users WHERE username = %s""",
        (payload.username.strip(),),
    ).fetchone()
    conn.close()
    if not row:
        raise HTTPException(status_code=401, detail="Неверный логин или пароль")
    if not verify_password(payload.password, row["password"]):
        raise HTTPException(status_code=401, detail="Неверный логин или пароль")

    user = {
        "username": row["username"],
        "full_name": (row["full_name"] or "") if "full_name" in row.keys() else "",
        "vedomstva": row["vedomstva"] or "",
        "roles": row["roles"] or "",
        "id_uroven_1": row["id_uroven_1"] or "",
    }

    is_l3_only_or_pbs = user_is_level3(user) and not is_admin_user(user)
    if is_l3_only_or_pbs:
        active_cnt = active_sessions_count_map().get(user["username"], 0)
        if active_cnt > 0:
            raise HTTPException(
                status_code=403,
                detail="Под этим логином уже выполняется работа в системе. Повторный вход запрещён. Если предыдущее окно было закрыто некорректно, обратитесь к администратору для завершения сессии.",
            )

    sid = put_session(user)

    # Для 3 уровня не задаём max_age — cookie удалится при закрытии браузера
    cookie_kwargs: Dict[str, Any] = {
        "key": SESSION_COOKIE_NAME,
        "value": sid,
        "httponly": True,
        "samesite": "lax",
    }
    if not is_l3_only_or_pbs:
        cookie_kwargs["max_age"] = SESSION_TTL_SECONDS

    response.set_cookie(**cookie_kwargs)
    return {"ok": True, "user": user}

@app.post("/api/auth/logout")
def api_logout(request: Request, response: Response):
    sid = request.cookies.get(SESSION_COOKIE_NAME)
    delete_session(sid)
    response.delete_cookie(SESSION_COOKIE_NAME)
    return {"ok": True}

@app.post("/api/auth/beacon_close")
def api_beacon_close(request: Request):
    sid = request.cookies.get(SESSION_COOKIE_NAME)
    if sid:
        schedule_session_close(sid, delay_sec=5)
    return {"ok": True}

@app.get("/api/whoami")
def api_whoami(request: Request):
    user = get_current_user(request)
    if not user:
        return {"authenticated": False}
    return {
        "authenticated": True,
        "username": user.get("username", ""),
        "full_name": user.get("full_name", ""),
        "vedomstva": user.get("vedomstva", ""),
        "roles": user.get("roles", ""),
        "id_uroven_1": user.get("id_uroven_1", ""),
        "eff_id": fallback_id_uroven_1(user),
        "is_admin": is_admin_user(user),
        "all_access": user_has_all_access(user),
        "is_level3": user_is_level3(user),
        "is_level2": user_is_level2(user),
        "is_level1": user_is_level1(user),
    }

# =========================
# GET /api/user/period, POST /api/user/period
# =========================
@app.get("/api/user/period")
def api_get_user_period(request: Request):
    user = require_user(request)
    username = to_code_str(user.get("username"))
    conn = get_db()
    row = conn.execute(
        "SELECT last_period FROM users WHERE username = %s", (username,)
    ).fetchone()
    conn.close()
    period = ""
    if row and row["last_period"]:
        period = to_code_str(row["last_period"])
    if not period:
        period = DEFAULT_PERIOD
    return {"data_sreza": period}

@app.get("/api/site_message")
def api_get_site_message():
    conn = get_db()
    try:
        data = _get_site_message(conn)
        return {"ok": True, **data}
    finally:
        conn.close()

@app.post("/api/user/period")
def api_set_user_period(payload: UserPeriodPayload, request: Request):
    user = require_user(request)
    username = to_code_str(user.get("username"))
    period = to_code_str(payload.data_sreza) or DEFAULT_PERIOD
    conn = get_db()
    conn.execute(
        "UPDATE users SET last_period = %s WHERE username = %s",
        (period, username),
    )
    conn.commit()
    conn.close()
    return {"ok": True, "data_sreza": period}

# =========================
# ХЕЛПЕРЫ СТАТУСОВ
# =========================
def _get_pbs_status(conn, data_sreza: str, id_uroven_1: str) -> str:
    row = conn.execute(
        "SELECT status FROM pbs_status WHERE data_sreza=%s AND id_uroven_1=%s",
        (data_sreza, id_uroven_1),
    ).fetchone()
    return (row["status"] if row and row["status"] else STATUS_OPEN)

def _set_pbs_status(conn, data_sreza: str, id_uroven_1: str, status: str):
    conn.execute(
        """INSERT INTO pbs_status(data_sreza, id_uroven_1, status, updated_at) 
           VALUES (%s,%s,%s,%s) 
           ON CONFLICT (data_sreza, id_uroven_1) 
           DO UPDATE SET status=EXCLUDED.status, updated_at=EXCLUDED.updated_at""",
        (data_sreza, id_uroven_1, status, now_iso()),
    )

def _get_grbs_status(conn, data_sreza: str, id_grbs: str) -> str:
    row = conn.execute(
        "SELECT status FROM grbs_status WHERE data_sreza=%s AND id_grbs=%s",
        (data_sreza, id_grbs),
    ).fetchone()
    return (row["status"] if row and row["status"] else STATUS_OPEN)

def _set_grbs_status(conn, data_sreza: str, id_grbs: str, status: str):
    conn.execute(
        """INSERT INTO grbs_status(data_sreza, id_grbs, status, updated_at) 
           VALUES (%s,%s,%s,%s) 
           ON CONFLICT (data_sreza, id_grbs) 
           DO UPDATE SET status=EXCLUDED.status, updated_at=EXCLUDED.updated_at""",
        (data_sreza, id_grbs, status, now_iso()),
    )

def _get_level1_status(conn, data_sreza: str) -> str:
    row = conn.execute(
        "SELECT status FROM level1_status WHERE data_sreza=%s",
        (data_sreza,),
    ).fetchone()
    return (row["status"] if row and row["status"] else STATUS_OPEN)

def _set_level1_status(conn, data_sreza: str, status: str):
    conn.execute(
        """INSERT INTO level1_status(data_sreza, status, updated_at) 
           VALUES (%s,%s,%s) 
           ON CONFLICT (data_sreza) 
           DO UPDATE SET status=EXCLUDED.status, updated_at=EXCLUDED.updated_at""",
        (data_sreza, status, now_iso()),
    )

def _log_status_change(
    conn,
    user: Dict[str, Any],
    data_sreza: str,
    action: str,
    new_status: str,
    target_id: str = "",
):
    try:
        conn.execute(
            """INSERT INTO status_history(created_at, username, full_name, data_sreza, target_id, action, new_status)
               VALUES (%s, %s, %s, %s, %s, %s, %s)""",
            (
                now_msk_iso(),
                to_code_str((user or {}).get("username")),
                to_code_str((user or {}).get("full_name")),
                to_code_str(data_sreza),
                to_code_str(target_id),
                action,
                new_status,
            ),
        )
    except Exception as e:
        print(f"[history log error]: {e}")


@app.get("/api/admin/history")
def api_admin_history(
    request: Request,
    data_sreza: str = Query(""),
    username: str = Query(""),
    new_status: str = Query(""),
    date_from: str = Query(""),
    date_to: str = Query(""),
    limit: int = Query(500),
):
    user = require_user(request)
    if not is_admin_user(user):
        raise HTTPException(status_code=403, detail="Только для администратора")

    conn = get_db()
    where_parts = ["1=1"]
    params: List[Any] = []

    if data_sreza.strip():
        where_parts.append("data_sreza = %s")
        params.append(data_sreza.strip())

    if username.strip():
        where_parts.append("(lower(username) LIKE %s OR lower(full_name) LIKE %s OR lower(target_id) LIKE %s)")
        q = f"%{username.strip().lower()}%"
        params.extend([q, q, q])

    if new_status.strip():
        where_parts.append("new_status = %s")
        params.append(new_status.strip())

    if date_from.strip():
        # created_at хранится в формате YYYY-MM-DD HH:MM:SS
        where_parts.append("substr(created_at, 1, 10) >= %s")
        params.append(date_from.strip())

    if date_to.strip():
        where_parts.append("substr(created_at, 1, 10) <= %s")
        params.append(date_to.strip())

    safe_limit = max(1, min(int(limit or 500), 2000))
    params.append(safe_limit)

    rows = conn.execute(
        f"""SELECT id, created_at, username, full_name, data_sreza, target_id, action, new_status
            FROM status_history
            WHERE {' AND '.join(where_parts)}
            ORDER BY id DESC
            LIMIT %s""",
        params,
    ).fetchall()
    conn.close()

    return {
        "items": [
            {
                "id": r["id"],
                "created_at": r["created_at"] or "",
                "username": r["username"] or "",
                "full_name": r["full_name"] or "",
                "data_sreza": r["data_sreza"] or "",
                "target_id": r["target_id"] or "",
                "action": r["action"] or "",
                "new_status": r["new_status"] or "",
            }
            for r in rows
        ]
    }

def _get_site_message(conn) -> Dict[str, Any]:
    row = conn.execute(
        "SELECT text, color, font_size, updated_at, updated_by FROM site_messages WHERE key='login'"
    ).fetchone()
    if not row:
        return {"text": "", "color": "", "font_size": 0, "updated_at": "", "updated_by": ""}
    return {
        "text": row["text"] or "",
        "color": row["color"] or "",
        "font_size": int(row["font_size"]) if row["font_size"] else 0,
        "updated_at": row["updated_at"] or "",
        "updated_by": row["updated_by"] or "",
    }

def _set_site_message(conn, text: str, color: str, font_size: int, updated_by: str):
    conn.execute(
        """INSERT INTO site_messages(key, text, color, font_size, updated_at, updated_by) 
           VALUES ('login', %s, %s, %s, %s, %s) 
           ON CONFLICT (key) 
           DO UPDATE SET text=EXCLUDED.text, color=EXCLUDED.color, font_size=EXCLUDED.font_size, updated_at=EXCLUDED.updated_at, updated_by=EXCLUDED.updated_by""",
        (text, color, font_size, now_iso(), updated_by),
    )

def _grbs_id_from_ved(kod_ved: str) -> str:
    kod = to_code_str(kod_ved)
    if not kod:
        return ""
    return f"grbs{kod}"

def _grbs_list_from_users(conn) -> List[Dict[str, Any]]:
    cols = db_columns(conn, "users")
    has_fn = "full_name" in cols
    has_pu = "parent_user" in cols
    fn_col = "u.full_name" if has_fn else "'' AS full_name"
    pu_where = "AND COALESCE(u.parent_user, '') = ''" if has_pu else ""
    rows = conn.execute(
        f"""SELECT u.username, {fn_col}, u.vedomstva, u.id_uroven_1, u.roles
            FROM users u
            WHERE (lower(COALESCE(u.roles,'')) LIKE '%%level_2%%'
                   OR lower(COALESCE(u.roles,'')) LIKE '%%2 уровень%%'
                   OR lower(COALESCE(u.roles,'')) = '2')
              {pu_where}
            ORDER BY u.username"""
    ).fetchall()
    result = []
    for u in rows:
        ved_list = [p.strip() for p in str(u["vedomstva"] or "").replace(";", ",").split(",") if p.strip()]
        ved_list = [v for v in ved_list if v.lower() not in ("all", "все")]
        if not ved_list:
            continue
        user_dict = {
            "username": u["username"],
            "vedomstva": u["vedomstva"] or "",
            "id_uroven_1": u["id_uroven_1"] or "",
            "roles": u["roles"] or "",
        }
        gid = _resolve_uid(user_dict)
        if not gid:
            gid = _grbs_id_from_ved(ved_list[0])
        result.append({
            "id_grbs": gid,
            "username": u["username"],
            "full_name": (u["full_name"] or "") if has_fn else "",
            "vedomstva": u["vedomstva"] or "",
            "ved_list": ved_list,
        })
    return result


def _hierarchy_enabled_for_veds(conn, ved_list: List[str]) -> bool:
    if not ved_list:
        return False
    rows = conn.execute(
        "SELECT vedomstva, COALESCE(parent_user, '') AS parent_user FROM users WHERE COALESCE(parent_user, '') <> ''"
    ).fetchall()
    for r in rows:
        u_veds = [p.strip() for p in str(r["vedomstva"] or "").replace(";", ",").split(",") if p.strip()]
        if any(v in ved_list for v in u_veds):
            return True
    return False


def _get_subordinate_tree_users(conn, root_username: str) -> List[Dict[str, Any]]:
    """Возвращает всех пользователей в ветке root_username (включая самого root_username и все вложенные уровни)."""
    all_users = conn.execute(
        "SELECT username, COALESCE(full_name,'') AS full_name, vedomstva, roles, id_uroven_1, COALESCE(parent_user,'') AS parent_user FROM users"
    ).fetchall()
    by_parent: Dict[str, List[Dict[str, Any]]] = {}
    by_uname: Dict[str, Dict[str, Any]] = {}
    for u in all_users:
        d = dict(u)
        uname = to_code_str(d["username"])
        puser = to_code_str(d["parent_user"])
        by_uname[uname] = d
        by_parent.setdefault(puser, []).append(d)

    result: List[Dict[str, Any]] = []
    visited = set()
    stack = [to_code_str(root_username)]
    while stack:
        cur = stack.pop(0)
        if not cur or cur in visited:
            continue
        visited.add(cur)
        if cur in by_uname:
            result.append(by_uname[cur])
        for child in by_parent.get(cur, []):
            c_uname = to_code_str(child["username"])
            if c_uname not in visited:
                stack.append(c_uname)
    return result


def _allowed_pbs_uids_for_l2(conn, user: Dict[str, Any]) -> Optional[List[str]]:
    """
    Если в ведомствах пользователя настроена иерархия parent_user, возвращает список разрешённых id_uroven_1.
    Если иерархия не используется — возвращает None (работает стандартный фильтр по ведомству).
    """
    if user_has_all_access(user) or is_admin_user(user):
        return None
    if "parent_user" not in db_columns(conn, "users"):
        return None
    ved_list = user_vedomstva_list(user)
    if not _hierarchy_enabled_for_veds(conn, ved_list):
        return None
    tree_users = _get_subordinate_tree_users(conn, to_code_str(user.get("username")))
    uids = []
    for u in tree_users:
        uid = _resolve_pbs_uid(u)
        if uid and uid not in uids:
            uids.append(uid)
    return uids

def _resolve_pbs_uid(user: Dict[str, Any]) -> str:
    """Возвращает идентификатор пользователя для записи/поиска в values_by_pbs."""
    raw = to_code_str((user or {}).get("id_uroven_1")).strip()
    marker = _level_marker(user)
    ved = _first_ved(user)
    uname = to_code_str((user or {}).get("username")).strip()
    if raw and raw not in ("-", "pbs", "grbs"):
        return raw
    if marker == "grbs":
        return f"grbs{ved}" if ved else ""
    return f"podved_{ved}_{uname}_1" if (ved and uname) else ""


def _grbs_rows_for_kods(conn, data_sreza: str, kods: List[str]) -> List[Any]:
    if not kods:
        return []
    ph = ",".join(["%s"] * len(kods))
    sum_cols = ", ".join([f"SUM(COALESCE(v.m{i}, 0)) AS sum_m{i}" for i in range(1, 13)])
    sql = f"""
        SELECT
            k.id AS id,
            k.kod_vedomstva,
            k.vid_rashoda,
            k.kod_meropriyatiya,
            k.kod_istochnika,
            k.summa_sbr,
            k.grbs_m1, k.grbs_m2, k.grbs_m3, k.grbs_m4, k.grbs_m5, k.grbs_m6,
            k.grbs_m7, k.grbs_m8, k.grbs_m9, k.grbs_m10, k.grbs_m11, k.grbs_m12,
            {sum_cols}
        FROM kbk k
        LEFT JOIN values_by_pbs v ON v.kbk_id = k.id
        WHERE k.data_sreza = %s AND k.kod_vedomstva IN ({ph})
        GROUP BY k.id, k.kod_vedomstva, k.vid_rashoda, k.kod_meropriyatiya, k.kod_istochnika, k.summa_sbr,
                 k.grbs_m1, k.grbs_m2, k.grbs_m3, k.grbs_m4, k.grbs_m5, k.grbs_m6,
                 k.grbs_m7, k.grbs_m8, k.grbs_m9, k.grbs_m10, k.grbs_m11, k.grbs_m12
        ORDER BY k.kod_vedomstva, k.vid_rashoda, k.kod_meropriyatiya, k.kod_istochnika
    """
    return conn.execute(sql, [data_sreza] + kods).fetchall()

def _all_grbs_ready(conn, data_sreza: str) -> bool:
    grbs_list = _grbs_list_from_users(conn)
    for g in grbs_list:
        gid = g["id_grbs"]
        if not gid:
            continue
        st = _get_grbs_status(conn, data_sreza, gid)
        if st not in (STATUS_READY, STATUS_FORMED_L1, STATUS_APPROVED):
            return False
    return True

def _find_kbk_id(conn, data_sreza: str, kod_ved: str, vid_r: str, kod_mer: str, kod_ist: str) -> Optional[int]:
    row = conn.execute(
        """SELECT id FROM kbk
           WHERE data_sreza=%s AND kod_vedomstva=%s AND vid_rashoda=%s
             AND kod_meropriyatiya=%s AND kod_istochnika=%s
           LIMIT 1""",
        (data_sreza, kod_ved, vid_r, kod_mer, kod_ist),
    ).fetchone()
    return row["id"] if row else None

BACKUP_DIR = "/var/www/svod/backups"
BACKUP_SCRIPT = "/var/www/svod/make_backup.sh"


def _safe_backup_path(filename: str) -> str:
    clean_name = os.path.basename(filename or "")
    if not clean_name or not clean_name.endswith(".tar.gz"):
        raise HTTPException(status_code=400, detail="Некорректное имя файла")
    full_path = os.path.join(BACKUP_DIR, clean_name)
    if not os.path.isfile(full_path):
        raise HTTPException(status_code=404, detail="Файл бэкапа не найден")
    return full_path

@app.get("/api/admin/history/export")
def api_admin_history_export(
    request: Request,
    data_sreza: str = Query(""),
    username: str = Query(""),
    new_status: str = Query(""),
    date_from: str = Query(""),
    date_to: str = Query(""),
):
    user = require_user(request)
    if not is_admin_user(user):
        raise HTTPException(status_code=403, detail="Только для администратора")

    conn = get_db()
    where_parts = ["1=1"]
    params: List[Any] = []

    if data_sreza.strip():
        where_parts.append("data_sreza = %s")
        params.append(data_sreza.strip())

    if username.strip():
        where_parts.append("(lower(username) LIKE %s OR lower(full_name) LIKE %s OR lower(target_id) LIKE %s)")
        q = f"%{username.strip().lower()}%"
        params.extend([q, q, q])

    if new_status.strip():
        where_parts.append("new_status = %s")
        params.append(new_status.strip())

    if date_from.strip():
        where_parts.append("substr(created_at, 1, 10) >= %s")
        params.append(date_from.strip())

    if date_to.strip():
        where_parts.append("substr(created_at, 1, 10) <= %s")
        params.append(date_to.strip())

    rows = conn.execute(
        f"""SELECT created_at, data_sreza, username, full_name, target_id, action, new_status
            FROM status_history
            WHERE {' AND '.join(where_parts)}
            ORDER BY id DESC
            LIMIT 10000""",
        params,
    ).fetchall()
    conn.close()

    headers = [
        "Время (МСК)",
        "Период среза",
        "Пользователь",
        "Наименование",
        "Объект (ID)",
        "Действие",
        "Новый статус",
    ]

    bio = io.BytesIO()
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
        from openpyxl.utils import get_column_letter

        wb = Workbook()
        ws = wb.active
        ws.title = "История"

        thin = Side(style="thin", color="CCCCCC")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        header_font = Font(bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="6C5CE7", end_color="6C5CE7", fill_type="solid")
        center = Alignment(horizontal="center", vertical="center", wrap_text=True)
        left = Alignment(horizontal="left", vertical="center", wrap_text=True)

        ws.cell(row=1, column=1, value="История изменения статусов в системе «ИС Прогноз» (время МСК)")
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
        ws.cell(row=1, column=1).font = Font(bold=True, size=12)

        for col_idx, h in enumerate(headers, start=1):
            c = ws.cell(row=3, column=col_idx, value=h)
            c.font = header_font
            c.fill = header_fill
            c.alignment = center
            c.border = border

        for row_idx, r in enumerate(rows, start=4):
            vals = [
                r["created_at"] or "",
                r["data_sreza"] or "",
                r["username"] or "",
                r["full_name"] or "",
                r["target_id"] or "",
                r["action"] or "",
                r["new_status"] or "",
            ]
            for col_idx, val in enumerate(vals, start=1):
                c = ws.cell(row=row_idx, column=col_idx, value=val)
                c.alignment = center if col_idx in (1, 2, 5, 7) else left
                c.border = border

        widths = [20, 15, 18, 36, 24, 38, 28]
        for col_idx, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(col_idx)].width = w

        ws.freeze_panes = ws.cell(row=4, column=1)
        wb.save(bio)
    except Exception:
        bio = io.BytesIO()
        data_rows = [[
            r["created_at"] or "",
            r["data_sreza"] or "",
            r["username"] or "",
            r["full_name"] or "",
            r["target_id"] or "",
            r["action"] or "",
            r["new_status"] or "",
        ] for r in rows]
        pd.DataFrame(data_rows, columns=headers).to_excel(bio, index=False)

    bio.seek(0)
    ts_tag = datetime.now(MSK_TZ).strftime("%Y-%m-%d_%H-%M")
    filename = f"history_{ts_tag}.xlsx"
    return StreamingResponse(
        bio,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )

@app.get("/api/admin/backups")
def api_admin_list_backups(request: Request):
    user = require_user(request)
    if not is_admin_user(user):
        raise HTTPException(status_code=403, detail="Только для администратора")

    os.makedirs(BACKUP_DIR, exist_ok=True)
    items = []
    for fname in os.listdir(BACKUP_DIR):
        if not fname.endswith(".tar.gz"):
            continue
        fpath = os.path.join(BACKUP_DIR, fname)
        if not os.path.isfile(fpath):
            continue
        st = os.stat(fpath)
        created_msk = datetime.fromtimestamp(st.st_mtime, MSK_TZ).strftime("%Y-%m-%d %H:%M:%S")
        size_mb = round(st.st_size / (1024 * 1024), 2)
        items.append({
            "filename": fname,
            "created_at": created_msk,
            "size_bytes": st.st_size,
            "size_mb": size_mb,
        })

    items.sort(key=lambda x: x["filename"], reverse=True)
    return {"items": items}


@app.post("/api/admin/backups/create")
def api_admin_create_backup(request: Request):
    user = require_user(request)
    if not is_admin_user(user):
        raise HTTPException(status_code=403, detail="Только для администратора")

    if not os.path.isfile(BACKUP_SCRIPT):
        raise HTTPException(status_code=500, detail="Скрипт бэкапа не найден на сервере")

    try:
        res = subprocess.run([BACKUP_SCRIPT], capture_output=True, text=True, timeout=60)
        if res.returncode != 0:
            raise HTTPException(status_code=500, detail=f"Ошибка скрипта: {res.stderr}")
        return {"ok": True}
    except subprocess.TimeoutExpired:
        raise HTTPException(status_code=500, detail="Превышено время ожидания создания бэкапа")


@app.get("/api/admin/backups/download")
def api_admin_download_backup(request: Request, filename: str = Query(...)):
    user = require_user(request)
    if not is_admin_user(user):
        raise HTTPException(status_code=403, detail="Только для администратора")

    full_path = _safe_backup_path(filename)
    return FileResponse(
        full_path,
        media_type="application/gzip",
        filename=os.path.basename(full_path),
    )

@app.post("/api/admin/backups/delete")
def api_admin_delete_backup(request: Request, payload: Dict[str, Any]):
    user = require_user(request)
    if not is_admin_user(user):
        raise HTTPException(status_code=403, detail="Только для администратора")

    full_path = _safe_backup_path(payload.get("filename", ""))
    os.remove(full_path)
    return {"ok": True}

# =========================
# GET /user/get_my_rows (3 уровень)
# =========================
@app.get("/user/get_my_rows")
def get_my_rows(request: Request, data_sreza: str = Query(...)):
    user = require_user(request)
    month = period_month(data_sreza)
    if month is None:
        raise HTTPException(status_code=400, detail="Некорректный data_sreza")

    locked = locked_months_for_period(month)
    allowed = allowed_month_keys(month)
    user_eff_id = fallback_id_uroven_1(user)

    conn = get_db()
    ved_list = user_vedomstva_list(user)
    params: List[Any] = [user_eff_id, data_sreza]
    where_parts = ["k.data_sreza = %s"]

    if (user_is_level3(user) or user_is_level2(user)) and not user_has_all_access(user):
        if ved_list:
            placeholders = ",".join(["%s"] * len(ved_list))
            where_parts.append(f"k.kod_vedomstva IN ({placeholders})")
            params.extend(ved_list)

    where_sql = " AND ".join(where_parts)

    sql = f"""
        SELECT
            k.id AS id,
            k.kod_vedomstva, k.vid_rashoda, k.kod_meropriyatiya, k.kod_istochnika,
            k.summa_sbr,
            k.grbs_m1, k.grbs_m2, k.grbs_m3, k.grbs_m4, k.grbs_m5, k.grbs_m6,
            k.grbs_m7, k.grbs_m8, k.grbs_m9, k.grbs_m10, k.grbs_m11, k.grbs_m12,
            v.m1 AS v_m1, v.m2 AS v_m2, v.m3 AS v_m3, v.m4 AS v_m4, v.m5 AS v_m5, v.m6 AS v_m6,
            v.m7 AS v_m7, v.m8 AS v_m8, v.m9 AS v_m9, v.m10 AS v_m10, v.m11 AS v_m11, v.m12 AS v_m12,
            COALESCE(v.id_uroven_1, '') AS id_uroven_1,
            COALESCE(v.status, '{STATUS_OPEN}') AS status
        FROM kbk k
        LEFT JOIN values_by_pbs v ON v.kbk_id = k.id AND v.id_uroven_1 = %s
        WHERE {where_sql}
        ORDER BY k.kod_vedomstva, k.vid_rashoda, k.kod_meropriyatiya, k.kod_istochnika
    """.format(STATUS_OPEN=STATUS_OPEN)

    rows = conn.execute(sql, params).fetchall()

    pbs_status_val = _get_pbs_status(conn, data_sreza, user_eff_id) if user_eff_id else STATUS_OPEN
    conn.close()

    user_full_name = (user or {}).get("full_name", "") or ""
    result = []
    for r in rows:
        row = {
            "id": r["id"],
            "kod_vedomstva": r["kod_vedomstva"],
            "full_name": user_full_name,
            "vid_rashoda": r["vid_rashoda"],
            "kod_meropriyatiya": r["kod_meropriyatiya"],
            "kod_istochnika": r["kod_istochnika"],
            "summa_sbr": r["summa_sbr"],
            "id_uroven_1": r["id_uroven_1"],
            "status": pbs_status_val,
        }
        total_sum = 0.0
        for i in range(1, 13):
            if i <= month:
                v = r[f"grbs_m{i}"]
            else:
                v = r[f"v_m{i}"]                
            row[f"m{i}"] = v
            if v is not None:
                total_sum += float(v)
        sbr_val = float(row["summa_sbr"]) if row["summa_sbr"] is not None else 0.0
        row["ostatok"] = sbr_val - total_sum
        result.append(row)

    return {
        "rows": result,
        "locked_months": locked,
        "allowed_months": allowed,
        "period": data_sreza,
        "eff_id": user_eff_id,
        "pbs_status": pbs_status_val,
        "locked_statuses": list(LOCKED_STATUSES_FOR_PBS),
        "full_name": user_full_name,
    }

# =========================
# GET /api/prefill_prev_period — предзаполнение из предыдущего среза (3 уровень)
# =========================
@app.get("/api/prefill_prev_period")
def api_prefill_prev_period(request: Request, data_sreza: str = Query(...)):
    user = require_user(request)
    if not (user_is_level3(user) or is_admin_user(user) or user_has_all_access(user)):
        raise HTTPException(status_code=403, detail="Доступ запрещён")

    month = period_month(data_sreza)
    if month is None:
        raise HTTPException(status_code=400, detail="Некорректный data_sreza")

    user_eff_id = fallback_id_uroven_1(user)
    if not user_eff_id:
        raise HTTPException(status_code=400, detail="Не определён id_uroven_1")

    prev_period = _prev_period(data_sreza)
    if not prev_period:
        raise HTTPException(status_code=400, detail="Не удалось определить предыдущий период")

    conn = get_db()
    try:
        pbs_status_val = _get_pbs_status(conn, data_sreza, user_eff_id)
        if pbs_status_val != STATUS_OPEN:
            return {
                "ok": True,
                "applied": 0,
                "period": data_sreza,
                "prev_period": prev_period,
                "reason": f"Предзаполнение доступно только в статусе «{STATUS_OPEN}», текущий: «{pbs_status_val}»",
                "cells": {},
            }

        ved_list = user_vedomstva_list(user)
        params: List[Any] = [data_sreza]
        where_parts = ["k.data_sreza = %s"]
        if not user_has_all_access(user) and ved_list:
            placeholders = ",".join(["%s"] * len(ved_list))
            where_parts.append(f"k.kod_vedomstva IN ({placeholders})")
            params.extend(ved_list)
        where_sql = " AND ".join(where_parts)

        cur_kbk_rows = conn.execute(
            f"""SELECT k.id AS kbk_id, k.kod_vedomstva, k.vid_rashoda,
                       k.kod_meropriyatiya, k.kod_istochnika
                FROM kbk k
                WHERE {where_sql}""",
            params,
        ).fetchall()

        if not cur_kbk_rows:
            return {
                "ok": True, "applied": 0, "period": data_sreza,
                "prev_period": prev_period,
                "reason": "Нет КБК в текущем периоде",
                "cells": {},
            }

        prev_values_rows = conn.execute(
            """SELECT kbk_id, m1, m2, m3, m4, m5, m6, m7, m8, m9, m10, m11, m12
               FROM values_by_pbs
               WHERE id_uroven_1 = %s
                 AND kbk_id IN (SELECT id FROM kbk WHERE data_sreza = %s)""",
            (user_eff_id, prev_period),
        ).fetchall()

        prev_map: Dict[int, Dict[str, Optional[float]]] = {}
        for pr in prev_values_rows:
            prev_map[pr["kbk_id"]] = {f"m{i}": pr[f"m{i}"] for i in range(1, 13)}

        prev_by_key: Dict[tuple, Dict[str, Optional[float]]] = {}
        if prev_map:
            prev_kbk_rows = conn.execute(
                """SELECT id, kod_vedomstva, vid_rashoda, kod_meropriyatiya, kod_istochnika
                   FROM kbk WHERE data_sreza = %s""",
                (prev_period,),
            ).fetchall()
            for pk in prev_kbk_rows:
                key = (
                    to_code_str(pk["kod_vedomstva"]),
                    to_code_str(pk["vid_rashoda"]),
                    to_code_str(pk["kod_meropriyatiya"]),
                    to_code_str(pk["kod_istochnika"]),
                )
                if pk["id"] in prev_map:
                    prev_by_key[key] = prev_map[pk["id"]]

        allowed_keys = allowed_month_keys(month)
        allowed_idx = {int(k[1:]) for k in allowed_keys}

        cells: Dict[str, Dict[str, float]] = {}
        applied = 0
        for r in cur_kbk_rows:
            kbk_id = r["kbk_id"]
            key = (
                to_code_str(r["kod_vedomstva"]),
                to_code_str(r["vid_rashoda"]),
                to_code_str(r["kod_meropriyatiya"]),
                to_code_str(r["kod_istochnika"]),
            )
            src = prev_by_key.get(key)
            if not src:
                continue
            row_cells: Dict[str, float] = {}
            for i in allowed_idx:
                k = f"m{i}"
                v = src.get(k)
                if v is not None:
                    row_cells[k] = float(v)
            if row_cells:
                cells[str(kbk_id)] = row_cells
                applied += len(row_cells)

        return {
            "ok": True,
            "applied": applied,
            "period": data_sreza,
            "prev_period": prev_period,
            "reason": "",
            "cells": cells,
        }
    finally:
        conn.close()

# =========================
# GET /user/get_subordinate_rows (2 уровень / админ)
# =========================
@app.get("/user/get_subordinate_rows")
def get_subordinate_rows(request: Request, data_sreza: str = Query(...)):
    user = require_user(request)
    if not (user_is_level2(user) or is_admin_user(user) or user_has_all_access(user)):
        raise HTTPException(status_code=403, detail="Доступ запрещён")
    month = period_month(data_sreza)
    if month is None:
        raise HTTPException(status_code=400, detail="Некорректный data_sreza")

    locked = locked_months_for_period(month)
    conn = get_db()

    ved_list = user_vedomstva_list(user)
    params: List[Any] = [data_sreza]
    where_parts = ["k.data_sreza = %s"]
    if not user_has_all_access(user) and ved_list:
        placeholders = ",".join(["%s"] * len(ved_list))
        where_parts.append(f"k.kod_vedomstva IN ({placeholders})")
        params.extend(ved_list)

    allowed_uids = _allowed_pbs_uids_for_l2(conn, user)
    uid_filter_sql = ""
    uid_params: List[Any] = []
    if allowed_uids is not None:
        if allowed_uids:
            ph_u = ",".join(["%s"] * len(allowed_uids))
            uid_filter_sql = f" AND v.id_uroven_1 IN ({ph_u})"
            uid_params.extend(allowed_uids)
        else:
            uid_filter_sql = " AND 1=0"

    where_sql = " AND ".join(where_parts)
    sum_cols = ", ".join([f"SUM(COALESCE(v.m{i}, 0)) AS sum_m{i}" for i in range(1, 13)])

    sql = f"""
        WITH agg_kbk AS (
            SELECT
                kod_vedomstva, vid_rashoda, kod_meropriyatiya, kod_istochnika,
                MIN(id) AS id,
                SUM(COALESCE(summa_sbr, 0)) AS summa_sbr,
                MAX(COALESCE(grbs_m1, 0)) AS grbs_m1,
                MAX(COALESCE(grbs_m2, 0)) AS grbs_m2,
                MAX(COALESCE(grbs_m3, 0)) AS grbs_m3,
                MAX(COALESCE(grbs_m4, 0)) AS grbs_m4,
                MAX(COALESCE(grbs_m5, 0)) AS grbs_m5,
                MAX(COALESCE(grbs_m6, 0)) AS grbs_m6,
                MAX(COALESCE(grbs_m7, 0)) AS grbs_m7,
                MAX(COALESCE(grbs_m8, 0)) AS grbs_m8,
                MAX(COALESCE(grbs_m9, 0)) AS grbs_m9,
                MAX(COALESCE(grbs_m10, 0)) AS grbs_m10,
                MAX(COALESCE(grbs_m11, 0)) AS grbs_m11,
                MAX(COALESCE(grbs_m12, 0)) AS grbs_m12
            FROM kbk k
            WHERE {where_sql}
            GROUP BY kod_vedomstva, vid_rashoda, kod_meropriyatiya, kod_istochnika
        )
        SELECT
            a.id, a.kod_vedomstva, a.vid_rashoda, a.kod_meropriyatiya, a.kod_istochnika,
            a.summa_sbr,
            a.grbs_m1, a.grbs_m2, a.grbs_m3, a.grbs_m4, a.grbs_m5, a.grbs_m6,
            a.grbs_m7, a.grbs_m8, a.grbs_m9, a.grbs_m10, a.grbs_m11, a.grbs_m12,
            {sum_cols},
            COUNT(v.id_uroven_1) AS pbs_count,
            STRING_AGG(v.id_uroven_1, ',') AS pbs_list_concat,
            MAX(v.status) AS max_status
        FROM agg_kbk a
        LEFT JOIN values_by_pbs v ON v.kbk_id IN (
            SELECT id FROM kbk 
            WHERE data_sreza = %s AND kod_vedomstva = a.kod_vedomstva 
            AND vid_rashoda = a.vid_rashoda AND kod_meropriyatiya = a.kod_meropriyatiya 
            AND kod_istochnika = a.kod_istochnika
        ) {uid_filter_sql}
        GROUP BY a.kod_vedomstva, a.vid_rashoda, a.kod_meropriyatiya, a.kod_istochnika, a.id, a.summa_sbr,
                 a.grbs_m1, a.grbs_m2, a.grbs_m3, a.grbs_m4, a.grbs_m5, a.grbs_m6,
                 a.grbs_m7, a.grbs_m8, a.grbs_m9, a.grbs_m10, a.grbs_m11, a.grbs_m12
        ORDER BY a.kod_vedomstva, a.vid_rashoda, a.kod_meropriyatiya, a.kod_istochnika
    """
    sql_params = params + [data_sreza] + uid_params
    rows = conn.execute(sql, sql_params).fetchall()
    conn.close()

    result = []
    tot_sbr = 0.0
    tot_fact = 0.0
    tot_progn = 0.0

    for r in rows:
        row = {
            "id": r["id"],
            "kod_vedomstva": r["kod_vedomstva"],
            "vid_rashoda": r["vid_rashoda"],
            "kod_meropriyatiya": r["kod_meropriyatiya"],
            "kod_istochnika": r["kod_istochnika"],
            "summa_sbr": r["summa_sbr"] or 0.0,
            "pbs_count": r["pbs_count"] or 0,
            "pbs_list": [x for x in (r["pbs_list_concat"] or "").split(",") if x],
            "status": r["max_status"] or STATUS_OPEN,
        }

        fact_sum = 0.0
        progn_sum = 0.0
        for i in range(1, 13):
            if i <= month:
                val = r[f"grbs_m{i}"]
                row[f"m{i}"] = val
                if val is not None:
                    fact_sum += float(val)
            else:
                val = r[f"sum_m{i}"] if r[f"sum_m{i}"] is not None else 0.0
                row[f"m{i}"] = float(val)
                progn_sum += float(val)

        total_sum = fact_sum + progn_sum
        diff = float(row["summa_sbr"]) - total_sum
        row["sbr_control_diff"] = diff
        row["ostatok"] = diff
        if diff > 0.01:
            row["sbr_control"] = "ok"
        elif diff < -0.01:
            row["sbr_control"] = "excess"
        else:
            row["sbr_control"] = "equal"

        tot_sbr += float(row["summa_sbr"])
        tot_fact += fact_sum
        tot_progn += progn_sum
        result.append(row)

    total_diff = tot_sbr - (tot_fact + tot_progn)
    if total_diff > 0.01:
        tot_control = "ok"
    elif total_diff < -0.01:
        tot_control = "excess"
    else:
        tot_control = "equal"

    return {
        "rows": result,
        "locked_months": locked,
        "period": data_sreza,
        "totals": {
            "sbr": tot_sbr,
            "fact": tot_fact,
            "progn": tot_progn,
            "diff": total_diff,
            "ostatok": total_diff,
            "control": tot_control,
        },
    }


# =========================
# GET /api/user/grbs_status
# =========================
@app.get("/api/user/grbs_status")
def get_grbs_status_endpoint(request: Request, data_sreza: str = Query(...)):
    user = require_user(request)
    if not (user_is_level2(user) or is_admin_user(user) or user_has_all_access(user)):
        raise HTTPException(status_code=403, detail="Доступ запрещён")

    conn = get_db()
    ved_list = user_vedomstva_list(user)
    is_global = user_has_all_access(user) or is_admin_user(user)

    grbs_list = _grbs_list_from_users(conn)
    best_status = STATUS_OPEN
    best_prio = 0
    for g in grbs_list:
        gid = g["id_grbs"]
        if not gid:
            continue
        if not (is_global or any(v in ved_list for v in g["ved_list"])):
            continue
        st = _get_grbs_status(conn, data_sreza, gid)
        p = STATUS_PRIORITY.get(st, 0)
        if p > best_prio:
            best_prio = p
            best_status = st

    conn.close()
    return {"status": best_status, "priority": best_prio}

# =========================
# POST /api/save_forecast
# =========================
@app.post("/api/save_forecast")
def api_save_forecast(payload: SaveForecastPayload, request: Request):
    user = require_user(request)
    if not (user_is_level3(user) or user_is_level2(user)
            or is_admin_user(user) or user_has_all_access(user)):
        raise HTTPException(status_code=403, detail="Доступ запрещён")

    month = period_month(payload.data_sreza)
    if month is None:
        raise HTTPException(status_code=400, detail="Некорректный data_sreza")

    allowed = set(allowed_month_keys(month))
    user_eff_id = fallback_id_uroven_1(user)
    is_l3 = user_is_level3(user) and not user_has_all_access(user) and not is_admin_user(user)

    conn = get_db()
    updated = 0
    skipped_not_found = 0
    skipped_no_target = 0
    skipped_no_allowed = 0
    skipped_approved = 0
    skipped_locked = 0
    debug_missing: List[Dict[str, Any]] = []

    touched_pbs: set = set()

    for row in payload.rows:
        kod_ved = to_code_str(row.kod_vedomstva)
        vid_r = to_code_str(row.vid_rashoda)
        kod_mer = to_code_str(row.kod_meropriyatiya)
        kod_ist = to_code_str(row.kod_istochnika)

        kbk_id = row.kbk_id
        if not kbk_id:
            kbk_id = _find_kbk_id(conn, payload.data_sreza, kod_ved, vid_r, kod_mer, kod_ist)
        if not kbk_id:
            skipped_not_found += 1
            if len(debug_missing) < 5:
                debug_missing.append({
                    "kod_vedomstva": kod_ved,
                    "vid_rashoda": vid_r,
                    "kod_meropriyatiya": kod_mer,
                    "kod_istochnika": kod_ist,
                })
            continue

        if is_l3:
            target_id1 = user_eff_id
            if not target_id1:
                skipped_no_target += 1
                continue
        else:
            target_id1 = (
                to_code_str(row.id_uroven_1)
                or user_eff_id
                or fallback_from_kod(kod_ved)
            )
        if not target_id1:
            skipped_no_target += 1
            continue

        pbs_status = _get_pbs_status(conn, payload.data_sreza, target_id1)
        if pbs_status in LOCKED_STATUSES_FOR_PBS:
            skipped_locked += 1
            continue

        existing_status_row = conn.execute(
            "SELECT status FROM values_by_pbs WHERE kbk_id=%s AND id_uroven_1=%s",
            (kbk_id, target_id1),
        ).fetchone()
        cur_status = (existing_status_row["status"] if existing_status_row else "") or ""
        if cur_status == STATUS_APPROVED:
            skipped_approved += 1
            continue

        # Всегда пишем ВСЕ разрешённые месяцы для этой строки.
        set_values: Dict[str, Optional[float]] = {}
        for i in range(1, 13):
            key = f"m{i}"
            if key not in allowed:
                continue
            val = getattr(row, key, None)
            set_values[key] = None if val is None else float(val)

        if not set_values:
            skipped_no_allowed += 1
            continue

        if existing_status_row:
            set_sql = ", ".join([f"{k}=%s" for k in set_values.keys()])
            conn.execute(
                f"UPDATE values_by_pbs SET {set_sql}, status=%s, updated_at=%s WHERE kbk_id=%s AND id_uroven_1=%s",
                list(set_values.values()) + [STATUS_SAVED, now_iso(), kbk_id, target_id1],
            )
        else:
            cols = ["kbk_id", "id_uroven_1"] + list(set_values.keys()) + ["status", "updated_at"]
            placeholders = ",".join(["%s"] * len(cols))
            conn.execute(
                f"INSERT INTO values_by_pbs ({','.join(cols)}) VALUES ({placeholders})",
                [kbk_id, target_id1] + list(set_values.values()) + [STATUS_SAVED, now_iso()],
            )
        updated += 1
        touched_pbs.add(target_id1)

    for pid in touched_pbs:
        _set_pbs_status(conn, payload.data_sreza, pid, STATUS_SAVED)
        _log_status_change(conn, user, payload.data_sreza, "Сохранение прогноза (3 ур.)", STATUS_SAVED, pid)  # <-- ДОБАВИТЬ

    conn.commit()
    conn.close()


    return {
        "ok": True,
        "updated": updated,
        "skipped_not_found": skipped_not_found,
        "skipped_no_target": skipped_no_target,
        "skipped_no_allowed": skipped_no_allowed,
        "skipped_approved": skipped_approved,
        "skipped_locked": skipped_locked,
        "debug_missing": debug_missing,
    }

# =========================
# POST /api/request_edit (3 уровень)
# =========================
@app.post("/api/request_edit")
def api_request_edit(payload: EditRequestPayload, request: Request):
    user = require_user(request)
    if not user_is_level3(user):
        raise HTTPException(status_code=403, detail="Только для 3 уровня")

    month = period_month(payload.data_sreza)
    if month is None:
        raise HTTPException(status_code=400, detail="Некорректный data_sreza")

    eff_id = fallback_id_uroven_1(user)
    if not eff_id:
        raise HTTPException(status_code=400, detail="Не определён id_uroven_1")

    conn = get_db()
    cur_status = _get_pbs_status(conn, payload.data_sreza, eff_id)
    if cur_status not in PBS_EDITABLE_FROM:
        conn.close()
        raise HTTPException(
            status_code=400,
            detail=f"«На редактирование» доступно только из «{STATUS_SAVED}» или «{STATUS_EDITED}», текущий: «{cur_status}»",
        )

    _set_pbs_status(conn, payload.data_sreza, eff_id, STATUS_EDITED)
    conn.execute(
        """UPDATE values_by_pbs
           SET status=%s, updated_at=%s
           WHERE id_uroven_1=%s AND COALESCE(status,'') IN (%s, %s)
             AND kbk_id IN (SELECT id FROM kbk WHERE data_sreza=%s)""",
        (STATUS_EDITED, now_iso(), eff_id, STATUS_SAVED, STATUS_EDITED, payload.data_sreza),
    )
    _log_status_change(conn, user, payload.data_sreza, "Запрос редактирования (3 ур.)", STATUS_EDITED, eff_id)  # <-- ДОБАВИТЬ
    conn.commit()
    conn.close()
    return {"ok": True, "status": STATUS_EDITED}

# =========================
# POST /api/mark_ready (3 уровень)
# =========================
@app.post("/api/mark_ready")
def api_mark_ready(payload: MarkReadyPayload, request: Request):
    user = require_user(request)
    if not user_is_level3(user):
        raise HTTPException(status_code=403, detail="Только для 3 уровня")

    eff_id = fallback_id_uroven_1(user)
    if not eff_id:
        raise HTTPException(status_code=400, detail="Не определён id_uroven_1")

    conn = get_db()
    cur = _get_pbs_status(conn, payload.data_sreza, eff_id)
    if cur not in PBS_CHECK_FROM:
        conn.close()
        raise HTTPException(
            status_code=400,
            detail=f"«На проверку» доступно только из «{STATUS_SAVED}» или «{STATUS_EDITED}», текущий: «{cur}»",
        )

    conn.execute(
        """UPDATE values_by_pbs SET status=%s, updated_at=%s
           WHERE id_uroven_1=%s AND COALESCE(status,'') IN (%s, %s)
             AND kbk_id IN (SELECT id FROM kbk WHERE data_sreza=%s)""",
        (STATUS_CHECKING, now_iso(), eff_id, STATUS_SAVED, STATUS_EDITED, payload.data_sreza),
    )
    _set_pbs_status(conn, payload.data_sreza, eff_id, STATUS_CHECKING)
    _log_status_change(conn, user, payload.data_sreza, "Отправка на проверку (3 ур.)", STATUS_CHECKING, eff_id)  # <-- ДОБАВИТЬ
    conn.commit()
    conn.close()
    return {"ok": True, "status": STATUS_CHECKING}

# =========================
# GET /user/get_pbs_breakdown (2 уровень / админ)
# =========================
@app.get("/user/get_pbs_breakdown")
def get_pbs_breakdown(request: Request, data_sreza: str = Query(...)):
    user = require_user(request)
    if not (user_is_level2(user) or is_admin_user(user) or user_has_all_access(user)):
        raise HTTPException(status_code=403, detail="Доступ запрещён")
    month = period_month(data_sreza)
    if month is None:
        raise HTTPException(status_code=400, detail="Некорректный data_sreza")

    locked = locked_months_for_period(month)
    conn = get_db()

    ved_list = user_vedomstva_list(user)
    params: List[Any] = [data_sreza]
    where_parts = ["k.data_sreza = %s"]
    if not user_has_all_access(user) and ved_list:
        placeholders = ",".join(["%s"] * len(ved_list))
        where_parts.append(f"k.kod_vedomstva IN ({placeholders})")
        params.extend(ved_list)

    allowed_uids = _allowed_pbs_uids_for_l2(conn, user)
    if allowed_uids is not None:
        if allowed_uids:
            ph_u = ",".join(["%s"] * len(allowed_uids))
            where_parts.append(f"v.id_uroven_1 IN ({ph_u})")
            params.extend(allowed_uids)
        else:
            where_parts.append("1=0")

    where_sql = " AND ".join(where_parts)

    conn2_params: List[Any] = []
    ved_filter_sql = ""
    if not user_has_all_access(user) and ved_list:
        ved_like_parts = []
        for v in ved_list:
            ved_like_parts.append("(',' || REPLACE(COALESCE(u.vedomstva,''),' ','') || ',') LIKE %s")
            conn2_params.append(f"%,{v},%")
        ved_filter_sql = " AND (" + " OR ".join(ved_like_parts) + ")"

    cols = db_columns(conn, "users")
    has_fn = "full_name" in cols
    has_pu = "parent_user" in cols
    fn_col = "u.full_name" if has_fn else "'' AS full_name"
    pu_col = "COALESCE(u.parent_user, '') AS parent_user" if has_pu else "'' AS parent_user"

    users_rows = conn.execute(
        f"""SELECT u.username, {fn_col}, u.vedomstva, u.id_uroven_1, u.roles, {pu_col}
            FROM users u
            WHERE (lower(COALESCE(u.roles,'')) LIKE '%%level_3%%'
                   OR lower(COALESCE(u.roles,'')) LIKE '%%3 уровень%%'
                   OR lower(COALESCE(u.roles,'')) = '3')
            {ved_filter_sql}
            ORDER BY u.username""",
        conn2_params,
    ).fetchall()

    sql = f"""
        SELECT
            v.id_uroven_1 AS id_uroven_1,
            v.status AS status,
            k.id AS kbk_id,
            k.kod_vedomstva, k.vid_rashoda, k.kod_meropriyatiya, k.kod_istochnika,
            k.summa_sbr,
            v.m1, v.m2, v.m3, v.m4, v.m5, v.m6,
            v.m7, v.m8, v.m9, v.m10, v.m11, v.m12
        FROM values_by_pbs v
        INNER JOIN kbk k ON k.id = v.kbk_id
        WHERE {where_sql}
        ORDER BY v.id_uroven_1, k.kod_vedomstva, k.vid_rashoda
    """
    rows = conn.execute(sql, params).fetchall()

    status_rows = conn.execute(
        "SELECT id_uroven_1, status FROM pbs_status WHERE data_sreza=%s",
        (data_sreza,),
    ).fetchall()
    status_map: Dict[str, str] = {}
    for sr in status_rows:
        if sr["id_uroven_1"]:
            status_map[sr["id_uroven_1"]] = sr["status"] or STATUS_OPEN

    cur_uname = to_code_str(user.get("username"))
    rbs_subordinates: List[Dict[str, Any]] = []
    if allowed_uids is not None and has_pu:
        for u in users_rows:
            if to_code_str(u["parent_user"]) == cur_uname and user_is_level2(dict(u)):
                rbs_uname = to_code_str(u["username"])
                rbs_tree = _get_subordinate_tree_users(conn, rbs_uname)
                rbs_uids = [_resolve_pbs_uid(tu) for tu in rbs_tree if _resolve_pbs_uid(tu)]
                bundle = {
                    "rbs_username": rbs_uname,
                    "rbs_full_name": (u["full_name"] or "") if has_fn else rbs_uname,
                    "rbs_vedomstva": u["vedomstva"] or "",
                    "rbs_uid": _resolve_pbs_uid(dict(u)),
                    "uids": set(rbs_uids),
                }
                rbs_subordinates.append(bundle)

    conn.close()

    groups_map: Dict[str, Dict[str, Any]] = {}
    for r in rows:
        gid = r["id_uroven_1"] or ""
        if gid not in groups_map:
            groups_map[gid] = {"id_uroven_1": gid, "status": STATUS_OPEN, "rows": []}
        g = groups_map[gid]
        cur_prio = STATUS_PRIORITY.get(g["status"], 0)
        new_status = r["status"] or STATUS_OPEN
        new_prio = STATUS_PRIORITY.get(new_status, 0)
        if new_prio > cur_prio:
            g["status"] = new_status

        prow = {
            "kbk_id": r["kbk_id"],
            "kod_vedomstva": r["kod_vedomstva"],
            "vid_rashoda": r["vid_rashoda"],
            "kod_meropriyatiya": r["kod_meropriyatiya"],
            "kod_istochnika": r["kod_istochnika"],
            "summa_sbr": r["summa_sbr"],
            "status": r["status"] or STATUS_OPEN,
        }
        for i in range(1, 13):
            prow[f"pbs_m{i}"] = r[f"m{i}"]
        g["rows"].append(prow)

    result_groups: List[Dict[str, Any]] = []
    seen_usernames: set = set()
    seen_pids: set = set()

    for bundle in rbs_subordinates:
        agg_kbk: Dict[int, Dict[str, Any]] = {}
        agg_status = STATUS_OPEN
        for b_uid in bundle["uids"]:
            seen_pids.add(b_uid)
            st_b = status_map.get(b_uid, STATUS_OPEN)
            if STATUS_PRIORITY.get(st_b, 0) > STATUS_PRIORITY.get(agg_status, 0):
                agg_status = st_b
            base_g = groups_map.get(b_uid)
            if not base_g:
                continue
            for pr in base_g["rows"]:
                kid = pr["kbk_id"]
                if kid not in agg_kbk:
                    agg_kbk[kid] = dict(pr)
                    for i in range(1, 13):
                        agg_kbk[kid][f"pbs_m{i}"] = float(pr[f"pbs_m{i}"] or 0.0) if pr[f"pbs_m{i}"] is not None else None
                else:
                    for i in range(1, 13):
                        v_add = pr[f"pbs_m{i}"]
                        if v_add is not None:
                            cur_v = agg_kbk[kid][f"pbs_m{i}"]
                            agg_kbk[kid][f"pbs_m{i}"] = (float(cur_v) if cur_v is not None else 0.0) + float(v_add)
                    if STATUS_PRIORITY.get(pr["status"], 0) > STATUS_PRIORITY.get(agg_kbk[kid]["status"], 0):
                        agg_kbk[kid]["status"] = pr["status"]

        result_groups.append({
            "id_uroven_1": bundle["rbs_uid"] or bundle["rbs_username"],
            "username": bundle["rbs_username"],
            "full_name": f"Свод РБС: {bundle['rbs_full_name']}",
            "vedomstva": bundle["rbs_vedomstva"],
            "status": agg_status,
            "rows": list(agg_kbk.values()),
        })

    for u in users_rows:
        uname = u["username"]
        if uname in seen_usernames:
            continue
        seen_usernames.add(uname)

        user_dict = {
            "username": uname,
            "vedomstva": u["vedomstva"] or "",
            "id_uroven_1": u["id_uroven_1"] or "",
            "roles": u["roles"] or "",
        }
        pid = _resolve_pbs_uid(user_dict)
        if not pid:
            pid = f"user_{uname}"

        if allowed_uids is not None and pid not in allowed_uids:
            continue
        if pid in seen_pids:
            continue

        base = groups_map.get(pid)
        pst = status_map.get(pid)
        effective_status = pst if pst else (base["status"] if base else STATUS_OPEN)
        seen_pids.add(pid)

        result_groups.append({
            "id_uroven_1": pid,
            "username": uname,
            "full_name": (u["full_name"] or "") if has_fn else "",
            "vedomstva": u["vedomstva"] or "",
            "status": effective_status,
            "rows": base["rows"] if base else [],
        })

    for gid, g in groups_map.items():
        if gid in seen_pids:
            continue
        if allowed_uids is not None and gid not in allowed_uids:
            continue
        pst = status_map.get(gid) or g["status"]
        result_groups.append({
            "id_uroven_1": gid,
            "username": "",
            "full_name": "",
            "vedomstva": "",
            "status": pst,
            "rows": g["rows"],
        })

    return {
        "groups": result_groups,
        "locked_months": locked,
        "period": data_sreza,
    }

# =========================
# GET /user/get_level2_breakdown (для уровня 1)
# =========================
@app.get("/user/get_level2_breakdown")
def get_level2_breakdown(request: Request, data_sreza: str = Query(...)):
    user = require_user(request)
    if not (user_is_level1(user) or is_admin_user(user) or user_has_all_access(user)):
        raise HTTPException(status_code=403, detail="Доступ запрещён")
    month = period_month(data_sreza)
    if month is None:
        raise HTTPException(status_code=400, detail="Некорректный data_sreza")

    locked = locked_months_for_period(month)
    conn = get_db()

    grbs_list = _grbs_list_from_users(conn)

    status_rows = conn.execute(
        "SELECT id_grbs, status FROM grbs_status WHERE data_sreza=%s",
        (data_sreza,),
    ).fetchall()
    status_map: Dict[str, str] = {}
    for sr in status_rows:
        if sr["id_grbs"]:
            status_map[sr["id_grbs"]] = sr["status"] or STATUS_OPEN

    result_groups: List[Dict[str, Any]] = []
    for g in grbs_list:
        gid = g["id_grbs"]
        rows = _grbs_rows_for_kods(conn, data_sreza, g["ved_list"])
        prow_list = []
        for r in rows:
            prow = {
                "kod_vedomstva": r["kod_vedomstva"],
                "vid_rashoda": r["vid_rashoda"],
                "kod_meropriyatiya": r["kod_meropriyatiya"],
                "kod_istochnika": r["kod_istochnika"],
                "summa_sbr": r["summa_sbr"] or 0.0,
            }
            for i in range(1, 13):
                key = f"m{i}"
                if i <= month:
                    prow[key] = r[f"grbs_m{i}"]
                else:
                    prow[key] = r[f"sum_m{i}"]
            prow_list.append(prow)
        effective_status = status_map.get(gid, STATUS_OPEN)
        result_groups.append({
            "id_grbs": gid,
            "username": g["username"],
            "full_name": g.get("full_name", ""),
            "vedomstva": g["vedomstva"],
            "kod_vedomstva": ",".join(g["ved_list"]),
            "status": effective_status,
            "rows": prow_list,
        })

    sum_cols2 = ", ".join([f"SUM(COALESCE(v.m{i}, 0)) AS sum_m{i}" for i in range(1, 13)])

    ved_list = user_vedomstva_list(user)
    svod_params: List[Any] = [data_sreza]
    svod_where = ["k.data_sreza = %s"]
    if not user_has_all_access(user) and ved_list:
        ph = ",".join(["%s"] * len(ved_list))
        svod_where.append(f"k.kod_vedomstva IN ({ph})")
        svod_params.extend(ved_list)
    svod_where_sql = " AND ".join(svod_where)

    svod_sql = f"""
        WITH agg_kbk AS (
            SELECT
                TRIM(COALESCE(kod_vedomstva, '')) AS kod_vedomstva,
                TRIM(COALESCE(vid_rashoda, '')) AS vid_rashoda,
                TRIM(COALESCE(kod_meropriyatiya, '')) AS kod_meropriyatiya,
                TRIM(COALESCE(kod_istochnika, '')) AS kod_istochnika,
                MIN(id) AS id,
                SUM(COALESCE(summa_sbr, 0)) AS summa_sbr,
                MAX(COALESCE(grbs_m1, 0)) AS grbs_m1,
                MAX(COALESCE(grbs_m2, 0)) AS grbs_m2,
                MAX(COALESCE(grbs_m3, 0)) AS grbs_m3,
                MAX(COALESCE(grbs_m4, 0)) AS grbs_m4,
                MAX(COALESCE(grbs_m5, 0)) AS grbs_m5,
                MAX(COALESCE(grbs_m6, 0)) AS grbs_m6,
                MAX(COALESCE(grbs_m7, 0)) AS grbs_m7,
                MAX(COALESCE(grbs_m8, 0)) AS grbs_m8,
                MAX(COALESCE(grbs_m9, 0)) AS grbs_m9,
                MAX(COALESCE(grbs_m10, 0)) AS grbs_m10,
                MAX(COALESCE(grbs_m11, 0)) AS grbs_m11,
                MAX(COALESCE(grbs_m12, 0)) AS grbs_m12
            FROM kbk k
            WHERE {svod_where_sql}
            GROUP BY 
                TRIM(COALESCE(kod_vedomstva, '')),
                TRIM(COALESCE(vid_rashoda, '')),
                TRIM(COALESCE(kod_meropriyatiya, '')),
                TRIM(COALESCE(kod_istochnika, ''))
        )
        SELECT
            a.id, a.kod_vedomstva, a.vid_rashoda, a.kod_meropriyatiya, a.kod_istochnika,
            a.summa_sbr,
            a.grbs_m1, a.grbs_m2, a.grbs_m3, a.grbs_m4, a.grbs_m5, a.grbs_m6,
            a.grbs_m7, a.grbs_m8, a.grbs_m9, a.grbs_m10, a.grbs_m11, a.grbs_m12,
            {sum_cols2}
        FROM agg_kbk a
        LEFT JOIN values_by_pbs v ON v.kbk_id IN (
            SELECT id FROM kbk 
            WHERE data_sreza = %s AND TRIM(COALESCE(kod_vedomstva, '')) = a.kod_vedomstva 
            AND TRIM(COALESCE(vid_rashoda, '')) = a.vid_rashoda 
            AND TRIM(COALESCE(kod_meropriyatiya, '')) = a.kod_meropriyatiya 
            AND TRIM(COALESCE(kod_istochnika, '')) = a.kod_istochnika
        )
        GROUP BY 
            a.kod_vedomstva, a.vid_rashoda, a.kod_meropriyatiya, a.kod_istochnika,
            a.id, a.summa_sbr,
            a.grbs_m1, a.grbs_m2, a.grbs_m3, a.grbs_m4, a.grbs_m5, a.grbs_m6,
            a.grbs_m7, a.grbs_m8, a.grbs_m9, a.grbs_m10, a.grbs_m11, a.grbs_m12
        ORDER BY a.kod_vedomstva, a.vid_rashoda, a.kod_meropriyatiya, a.kod_istochnika
    """
    svod_params2 = svod_params + [data_sreza]
    svod_rows = conn.execute(svod_sql, svod_params2).fetchall()
    level1_status = _get_level1_status(conn, data_sreza)
    conn.close()

    svod_result = []
    for r in svod_rows:
        row = {
            "id": r["id"],
            "kod_vedomstva": r["kod_vedomstva"],
            "vid_rashoda": r["vid_rashoda"],
            "kod_meropriyatiya": r["kod_meropriyatiya"],
            "kod_istochnika": r["kod_istochnika"],
            "summa_sbr": r["summa_sbr"] or 0.0,
        }
        fact_sum = 0.0
        progn_sum = 0.0
        for i in range(1, 13):
            if i <= month:
                val = r[f"grbs_m{i}"]
                row[f"m{i}"] = val
                if val is not None:
                    fact_sum += float(val)
            else:
                val = r[f"sum_m{i}"] if r[f"sum_m{i}"] is not None else 0.0
                row[f"m{i}"] = float(val)
                progn_sum += float(val)
        total_sum = fact_sum + progn_sum
        diff = float(row["summa_sbr"]) - total_sum
        row["ostatok"] = diff
        if diff > 0.01:
            row["sbr_control"] = "ok"
        elif diff < -0.01:
            row["sbr_control"] = "excess"
        else:
            row["sbr_control"] = "equal"
        svod_result.append(row)

    tot_sbr = 0.0
    tot_fact = 0.0
    tot_progn = 0.0
    for row in svod_result:
        sbr_val = float(row["summa_sbr"]) if row["summa_sbr"] is not None else 0.0
        tot_sbr += sbr_val
        for i in range(1, 13):
            v = row.get(f"m{i}")
            if v is None:
                continue
            if i <= month:
                tot_fact += float(v)
            else:
                tot_progn += float(v)

    total_diff = tot_sbr - (tot_fact + tot_progn)
    if total_diff > 0.01:
        tot_control = "ok"
    elif total_diff < -0.01:
        tot_control = "excess"
    else:
        tot_control = "equal"

    return {
        "groups": result_groups,
        "svod_rows": svod_result,
        "locked_months": locked,
        "period": data_sreza,
        "level1_status": level1_status,
        "totals": {
            "sbr": tot_sbr,
            "fact": tot_fact,
            "progn": tot_progn,
            "diff": total_diff,
            "ostatok": total_diff,
            "control": tot_control,
        },
    }

# =========================
# POST /api/form_svod (2 уровень)
# =========================
@app.post("/api/form_svod")
def api_form_svod(payload: FormSvodPayload, request: Request):
    user = require_user(request)
    if not (user_is_level2(user) or is_admin_user(user) or user_has_all_access(user)):
        raise HTTPException(status_code=403, detail="Доступ запрещён")

    conn = get_db()
    ved_list = user_vedomstva_list(user)
    is_global = user_has_all_access(user) or is_admin_user(user)

    grbs_list = _grbs_list_from_users(conn)
    target_grbs = []
    for g in grbs_list:
        gid = g["id_grbs"]
        if not gid:
            continue
        if is_global or any(v in ved_list for v in g["ved_list"]):
            target_grbs.append(g)

    if not target_grbs:
        conn.close()
        return {"ok": True, "updated": 0}

    updated = 0
    for g in target_grbs:
        gid = g["id_grbs"]
        cur = _get_grbs_status(conn, payload.data_sreza, gid)
        if cur not in GRBS_FORM_FROM:
            continue

        _set_grbs_status(conn, payload.data_sreza, gid, STATUS_FORMED_L2)
        _log_status_change(conn, user, payload.data_sreza, "Формирование свода (2 ур.)", STATUS_FORMED_L2, gid)  # <-- ДОБАВИТЬ

        if not g["ved_list"]:
            updated += 1
            continue

        ph = ",".join(["%s"] * len(g["ved_list"]))
        cur_upd = conn.execute(
            f"""UPDATE values_by_pbs SET status=%s, updated_at=%s
                WHERE COALESCE(status,'') <> %s
                  AND kbk_id IN (
                      SELECT id FROM kbk WHERE data_sreza=%s AND kod_vedomstva IN ({ph})
                  )""",
            [STATUS_FORMED_L2, now_iso(), STATUS_APPROVED, payload.data_sreza] + g["ved_list"],
        )
        updated += cur_upd.rowcount or 0

        for ved in g["ved_list"]:
            pbs_rows = conn.execute(
                """SELECT u.username, u.vedomstva, u.id_uroven_1, u.roles
                   FROM users u
                   WHERE (lower(COALESCE(u.roles,'')) LIKE '%%level_3%%'
                          OR lower(COALESCE(u.roles,'')) LIKE '%%3 уровень%%'
                          OR lower(COALESCE(u.roles,'')) = '3')
                     AND (',' || REPLACE(COALESCE(u.vedomstva,''),' ','') || ',') LIKE %s""",
                (f"%,{ved},%",),
            ).fetchall()
            for pr in pbs_rows:
                pu = {
                    "username": pr["username"],
                    "vedomstva": pr["vedomstva"] or "",
                    "id_uroven_1": pr["id_uroven_1"] or "",
                    "roles": pr["roles"] or "level_3",
                }
                pid = _resolve_uid(pu)
                if pid:
                    _set_pbs_status(conn, payload.data_sreza, pid, STATUS_FORMED_L2)

    conn.commit()
    conn.close()
    return {"ok": True, "updated": updated}

# =========================
# POST /api/mark_ready_2 (2 уровень)
# =========================
@app.post("/api/mark_ready_2")
def api_mark_ready_2(payload: MarkReadyPayload, request: Request):
    user = require_user(request)
    if not (user_is_level2(user) or is_admin_user(user) or user_has_all_access(user)):
        raise HTTPException(status_code=403, detail="Доступ запрещён")

    conn = get_db()
    ved_list = user_vedomstva_list(user)
    is_global = user_has_all_access(user) or is_admin_user(user)

    grbs_list = _grbs_list_from_users(conn)
    target_grbs = []
    for g in grbs_list:
        gid = g["id_grbs"]
        if not gid:
            continue
        if is_global or any(v in ved_list for v in g["ved_list"]):
            target_grbs.append(g)

    updated = 0
    for g in target_grbs:
        gid = g["id_grbs"]
        cur = _get_grbs_status(conn, payload.data_sreza, gid)
        if cur not in GRBS_READY_FROM:
            continue

        _set_grbs_status(conn, payload.data_sreza, gid, STATUS_READY)
        _log_status_change(conn, user, payload.data_sreza, "Готов к проверке (2 ур.)", STATUS_READY, gid)  # <-- ДОБАВИТЬ

        if g["ved_list"]:
            ph = ",".join(["%s"] * len(g["ved_list"]))
            conn.execute(
                f"""UPDATE values_by_pbs SET status=%s, updated_at=%s
                    WHERE COALESCE(status,'') <> %s
                      AND kbk_id IN (
                          SELECT id FROM kbk WHERE data_sreza=%s AND kod_vedomstva IN ({ph})
                      )""",
                [STATUS_READY, now_iso(), STATUS_APPROVED, payload.data_sreza] + g["ved_list"],
            )

            for ved in g["ved_list"]:
                pbs_rows = conn.execute(
                    """SELECT u.username, u.vedomstva, u.id_uroven_1, u.roles
                       FROM users u
                       WHERE (lower(COALESCE(u.roles,'')) LIKE '%%level_3%%'
                              OR lower(COALESCE(u.roles,'')) LIKE '%%3 уровень%%'
                              OR lower(COALESCE(u.roles,'')) = '3')
                         AND (',' || REPLACE(COALESCE(u.vedomstva,''),' ','') || ',') LIKE %s""",
                    (f"%,{ved},%",),
                ).fetchall()
                for pr in pbs_rows:
                    pu = {
                        "username": pr["username"],
                        "vedomstva": pr["vedomstva"] or "",
                        "id_uroven_1": pr["id_uroven_1"] or "",
                        "roles": pr["roles"] or "level_3",
                    }
                    pid = _resolve_uid(pu)
                    if pid:
                        _set_pbs_status(conn, payload.data_sreza, pid, STATUS_READY)

        updated += 1

    if updated > 0 and _all_grbs_ready(conn, payload.data_sreza):
        cur_l1 = _get_level1_status(conn, payload.data_sreza)
        if cur_l1 in (STATUS_OPEN, STATUS_SAVED, STATUS_EDITED, STATUS_CHECKING):
            _set_level1_status(conn, payload.data_sreza, STATUS_READY)

    conn.commit()
    conn.close()
    return {"ok": True, "updated": updated}

# =========================
# POST /api/send_to_edit (2 уровень)
# =========================
@app.post("/api/send_to_edit")
def api_send_to_edit(payload: SendToEditPayload, request: Request):
    user = require_user(request)
    if not (user_is_level2(user) or is_admin_user(user) or user_has_all_access(user)):
        raise HTTPException(status_code=403, detail="Доступ запрещён")

    conn = get_db()
    ved_list = user_vedomstva_list(user)
    is_global = user_has_all_access(user) or is_admin_user(user)

    grbs_list = _grbs_list_from_users(conn)

    if payload.id_uroven_1:
        target_pbs = to_code_str(payload.id_uroven_1)
        pbs_status = _get_pbs_status(conn, payload.data_sreza, target_pbs)
        if pbs_status == STATUS_APPROVED:
            conn.close()
            raise HTTPException(
                status_code=400,
                detail=f"«На редактирование» недоступно из «{STATUS_APPROVED}»",
            )

        where = ["k.data_sreza = %s"]
        extra: List[Any] = []
        if not is_global:
            if not ved_list:
                conn.close()
                return {"ok": True, "updated": 0}
            ph = ",".join(["%s"] * len(ved_list))
            where.append(f"k.kod_vedomstva IN ({ph})")
            extra.extend(ved_list)
        where.append("v.id_uroven_1 = %s")
        extra.append(target_pbs)
        where_sql = " AND ".join(where)
        cur = conn.execute(
            f"""UPDATE values_by_pbs SET status=%s, updated_at=%s
                WHERE kbk_id IN (
                    SELECT k.id FROM kbk k
                    INNER JOIN values_by_pbs v ON v.kbk_id = k.id
                    WHERE {where_sql} AND COALESCE(v.status,'') <> %s
                )""",
            [STATUS_EDITED, now_iso(), payload.data_sreza] + extra + [STATUS_APPROVED],
        )
        updated = cur.rowcount or 0
        _set_pbs_status(conn, payload.data_sreza, target_pbs, STATUS_EDITED)
        _log_status_change(conn, user, payload.data_sreza, "Возврат на редактирование (2 ур.)", STATUS_EDITED, target_pbs)  # <-- ДОБАВИТЬ
        conn.commit()
        conn.close()
        return {"ok": True, "updated": updated}


    target_grbs = []
    for g in grbs_list:
        gid = g["id_grbs"]
        if not gid:
            continue
        if is_global or any(v in ved_list for v in g["ved_list"]):
            target_grbs.append(g)

    updated = 0
    for g in target_grbs:
        gid = g["id_grbs"]
        cur = _get_grbs_status(conn, payload.data_sreza, gid)
        if cur not in GRBS_EDIT_FROM:
            continue

        _set_grbs_status(conn, payload.data_sreza, gid, STATUS_EDITED)
        _log_status_change(conn, user, payload.data_sreza, "Возврат на редактирование (2 ур.)", STATUS_EDITED, gid)  # <-- ДОБАВИТЬ

        if not g["ved_list"]:
            updated += 1
            continue

        ph = ",".join(["%s"] * len(g["ved_list"]))
        cur_upd = conn.execute(
            f"""UPDATE values_by_pbs SET status=%s, updated_at=%s
                WHERE COALESCE(status,'') <> %s
                  AND kbk_id IN (
                      SELECT id FROM kbk WHERE data_sreza=%s AND kod_vedomstva IN ({ph})
                  )""",
            [STATUS_EDITED, now_iso(), STATUS_APPROVED, payload.data_sreza] + g["ved_list"],
        )
        updated += cur_upd.rowcount or 0

        for ved in g["ved_list"]:
            pbs_rows = conn.execute(
                """SELECT u.username, u.vedomstva, u.id_uroven_1, u.roles
                   FROM users u
                   WHERE (lower(COALESCE(u.roles,'')) LIKE '%%level_3%%'
                          OR lower(COALESCE(u.roles,'')) LIKE '%%3 уровень%%'
                          OR lower(COALESCE(u.roles,'')) = '3')
                     AND (',' || REPLACE(COALESCE(u.vedomstva,''),' ','') || ',') LIKE %s""",
                (f"%,{ved},%",),
            ).fetchall()
            for pr in pbs_rows:
                pu = {
                    "username": pr["username"],
                    "vedomstva": pr["vedomstva"] or "",
                    "id_uroven_1": pr["id_uroven_1"] or "",
                    "roles": pr["roles"] or "level_3",
                }
                pid = _resolve_uid(pu)
                if pid:
                    _set_pbs_status(conn, payload.data_sreza, pid, STATUS_EDITED)

    conn.commit()
    conn.close()
    return {"ok": True, "updated": updated}

# =========================
# POST /api/level1/form_svod
# =========================
@app.post("/api/level1/form_svod")
def api_level1_form_svod(payload: FormSvodPayload, request: Request):
    user = require_user(request)
    if not (user_is_level1(user) or is_admin_user(user) or user_has_all_access(user)):
        raise HTTPException(status_code=403, detail="Доступ запрещён")

    conn = get_db()
    cur_l1 = _get_level1_status(conn, payload.data_sreza)
    if cur_l1 == STATUS_APPROVED:
        conn.close()
        raise HTTPException(
            status_code=400,
            detail=f"«Сформировать свод» недоступно из «{STATUS_APPROVED}». Сначала отмените утверждение.",
        )

    grbs_list = _grbs_list_from_users(conn)
    grbs_ids = [g["id_grbs"] for g in grbs_list if g["id_grbs"]]

    _set_level1_status(conn, payload.data_sreza, STATUS_FORMED_L1)
    for gid in grbs_ids:
        _set_grbs_status(conn, payload.data_sreza, gid, STATUS_FORMED_L1)

    _log_status_change(conn, user, payload.data_sreza, "Формирование свода консолидатором (1 ур.)", STATUS_FORMED_L1, "level1")  # <-- ДОБАВИТЬ
    conn.commit()
    conn.close()

    return {"ok": True, "status": STATUS_FORMED_L1, "grbs_updated": len(grbs_ids)}

# =========================
# POST /api/level1/send_to_edit
# =========================
@app.post("/api/level1/send_to_edit")
def api_level1_send_to_edit(payload: Level1ActionPayload, request: Request):
    user = require_user(request)
    if not (user_is_level1(user) or is_admin_user(user) or user_has_all_access(user)):
        raise HTTPException(status_code=403, detail="Доступ запрещён")

    conn = get_db()
    try:
        cur_l1 = _get_level1_status(conn, payload.data_sreza)
        if cur_l1 == STATUS_APPROVED:
            raise HTTPException(
                status_code=400,
                detail=f"«На редактирование» недоступно из «{STATUS_APPROVED}»",
            )

        all_grbs = _grbs_list_from_users(conn)
        if payload.id_grbs:
            target_id = to_code_str(payload.id_grbs)
            target = [g for g in all_grbs if g["id_grbs"] == target_id]
            if not target:
                raise HTTPException(
                    status_code=404,
                    detail=f"ГРБС с id_grbs='{target_id}' не найден. Доступные: {[g['id_grbs'] for g in all_grbs]}",
                )
        else:
            target = all_grbs

        updated = 0
        changed_ids: List[str] = []

        for g in target:
            gid = g["id_grbs"]
            if not gid:
                continue

            _set_grbs_status(conn, payload.data_sreza, gid, STATUS_EDITED)
            changed_ids.append(gid)
            updated += 1

            pids_for_ved: List[str] = []
            for kod_ved in g["ved_list"]:
                pbs_rows = conn.execute(
                    """SELECT u.username, u.vedomstva, u.id_uroven_1, u.roles
                       FROM users u
                       WHERE (lower(COALESCE(u.roles,'')) LIKE '%%level_3%%'
                              OR lower(COALESCE(u.roles,'')) LIKE '%%3 уровень%%'
                              OR lower(COALESCE(u.roles,'')) = '3')
                         AND (',' || REPLACE(COALESCE(u.vedomstva,''),' ','') || ',') LIKE %s""",
                    (f"%,{kod_ved},%",),
                ).fetchall()
                for pr in pbs_rows:
                    pu = {
                        "username": pr["username"],
                        "vedomstva": pr["vedomstva"] or "",
                        "id_uroven_1": pr["id_uroven_1"] or "",
                        "roles": pr["roles"] or "level_3",
                    }
                    pid = _resolve_uid(pu)
                    if pid:
                        _set_pbs_status(conn, payload.data_sreza, pid, STATUS_EDITED)
                        pids_for_ved.append(pid)

            if pids_for_ved:
                ph = ",".join(["%s"] * len(pids_for_ved))
                conn.execute(
                    f"""UPDATE values_by_pbs SET status=%s, updated_at=%s
                        WHERE id_uroven_1 IN ({ph})
                          AND COALESCE(status,'') <> %s
                          AND kbk_id IN (SELECT id FROM kbk WHERE data_sreza=%s)""",
                    [STATUS_EDITED, now_iso()] + pids_for_ved + [STATUS_APPROVED, payload.data_sreza],
                )

        if not payload.id_grbs:
            _set_level1_status(conn, payload.data_sreza, STATUS_EDITED)

        target_label = payload.id_grbs if payload.id_grbs else "Все ГРБС"  # <-- ДОБАВИТЬ
        _log_status_change(conn, user, payload.data_sreza, "Возврат на редактирование консолидатором (1 ур.)", STATUS_EDITED, target_label)  # <-- ДОБАВИТЬ
        conn.commit()


        verify = {gid: _get_grbs_status(conn, payload.data_sreza, gid) for gid in changed_ids}
        return {
            "ok": True,
            "updated": updated,
            "changed_ids": changed_ids,
            "verify_statuses": verify,
        }
    except HTTPException:
        raise
    except Exception as e:
        conn.rollback()
        raise HTTPException(status_code=500, detail=f"Ошибка сервера: {type(e).__name__}: {e}")
    finally:
        conn.close()

# =========================
# POST /api/level1/approve
# =========================
@app.post("/api/level1/approve")
def api_level1_approve(payload: FormSvodPayload, request: Request):
    user = require_user(request)
    if not (user_is_level1(user) or is_admin_user(user) or user_has_all_access(user)):
        raise HTTPException(status_code=403, detail="Доступ запрещён")

    conn = get_db()
    cur_l1 = _get_level1_status(conn, payload.data_sreza)
    if cur_l1 not in L1_APPROVE_FROM:
        conn.close()
        raise HTTPException(
            status_code=400,
            detail=f"«Утвердить» доступно только из «{STATUS_FORMED_L1}», текущий: «{cur_l1}»",
        )

    conn.execute(
        """UPDATE values_by_pbs SET status=%s, updated_at=%s
           WHERE kbk_id IN (SELECT id FROM kbk WHERE data_sreza=%s)""",
        (STATUS_APPROVED, now_iso(), payload.data_sreza),
    )
    conn.execute(
        "UPDATE pbs_status SET status=%s, updated_at=%s WHERE data_sreza=%s",
        (STATUS_APPROVED, now_iso(), payload.data_sreza),
    )
    conn.execute(
        "UPDATE grbs_status SET status=%s, updated_at=%s WHERE data_sreza=%s",
        (STATUS_APPROVED, now_iso(), payload.data_sreza),
    )
    _set_level1_status(conn, payload.data_sreza, STATUS_APPROVED)
    _log_status_change(conn, user, payload.data_sreza, "Утверждение свода (1 ур.)", STATUS_APPROVED, "level1")  # <-- ДОБАВИТЬ

    conn.commit()
    conn.close()
    return {"ok": True, "status": STATUS_APPROVED}

# =========================
# POST /api/level1/cancel_approve
# =========================
@app.post("/api/level1/cancel_approve")
def api_level1_cancel_approve(payload: FormSvodPayload, request: Request):
    user = require_user(request)
    if not (user_is_level1(user) or is_admin_user(user) or user_has_all_access(user)):
        raise HTTPException(status_code=403, detail="Доступ запрещён")

    conn = get_db()
    cur_l1 = _get_level1_status(conn, payload.data_sreza)
    if cur_l1 not in L1_CANCEL_FROM:
        conn.close()
        raise HTTPException(
            status_code=400,
            detail=f"«Отменить утверждение» доступно только из «{STATUS_APPROVED}», текущий: «{cur_l1}»",
        )

    conn.execute(
        """UPDATE values_by_pbs SET status=%s, updated_at=%s
           WHERE kbk_id IN (SELECT id FROM kbk WHERE data_sreza=%s)""",
        (STATUS_FORMED_L1, now_iso(), payload.data_sreza),
    )
    conn.execute(
        "UPDATE pbs_status SET status=%s, updated_at=%s WHERE data_sreza=%s",
        (STATUS_FORMED_L1, now_iso(), payload.data_sreza),
    )
    conn.execute(
        "UPDATE grbs_status SET status=%s, updated_at=%s WHERE data_sreza=%s",
        (STATUS_FORMED_L1, now_iso(), payload.data_sreza),
    )
    _set_level1_status(conn, payload.data_sreza, STATUS_FORMED_L1)
    _log_status_change(conn, user, payload.data_sreza, "Отмена утверждения (1 ур.)", STATUS_FORMED_L1, "level1")  # <-- ДОБАВИТЬ

    conn.commit()
    conn.close()
    return {"ok": True, "status": STATUS_FORMED_L1}

# =========================
# GET /api/export/svod
# =========================
@app.get("/api/export/svod")
def api_export_svod(
    request: Request,
    data_sreza: str = Query(...),
    form: str = Query("full"),   # "full" | "short"
):
    user = require_user(request)
    if not (user_is_level2(user) or user_is_level1(user) or is_admin_user(user) or user_has_all_access(user)):
        raise HTTPException(status_code=403, detail="Доступ запрещён")
    month = period_month(data_sreza)
    year = period_year(data_sreza)
    if month is None or year is None:
        raise HTTPException(status_code=400, detail="Некорректный data_sreza")

    conn = get_db()
    ved_list = user_vedomstva_list(user)
    params: List[Any] = [data_sreza]
    where_parts = ["k.data_sreza = %s"]
    if not user_has_all_access(user) and not user_is_level1(user) and ved_list:
        placeholders = ",".join(["%s"] * len(ved_list))
        where_parts.append(f"k.kod_vedomstva IN ({placeholders})")
        params.extend(ved_list)
    where_sql = " AND ".join(where_parts)

    allowed_uids = None if user_is_level1(user) else _allowed_pbs_uids_for_l2(conn, user)
    uid_filter_sql = ""
    uid_params: List[Any] = []
    if allowed_uids is not None:
        if allowed_uids:
            ph_u = ",".join(["%s"] * len(allowed_uids))
            uid_filter_sql = f" AND v.id_uroven_1 IN ({ph_u})"
            uid_params.extend(allowed_uids)
        else:
            uid_filter_sql = " AND 1=0"

    sum_cols = ", ".join([f"SUM(COALESCE(v.m{i}, 0)) AS sum_m{i}" for i in range(1, 13)])

    sql = f"""
        WITH agg_kbk AS (
            SELECT
                kod_vedomstva, vid_rashoda, kod_meropriyatiya, kod_istochnika,
                MIN(id) AS id,
                SUM(COALESCE(summa_sbr, 0)) AS summa_sbr,
                MAX(COALESCE(grbs_m1, 0)) AS grbs_m1,
                MAX(COALESCE(grbs_m2, 0)) AS grbs_m2,
                MAX(COALESCE(grbs_m3, 0)) AS grbs_m3,
                MAX(COALESCE(grbs_m4, 0)) AS grbs_m4,
                MAX(COALESCE(grbs_m5, 0)) AS grbs_m5,
                MAX(COALESCE(grbs_m6, 0)) AS grbs_m6,
                MAX(COALESCE(grbs_m7, 0)) AS grbs_m7,
                MAX(COALESCE(grbs_m8, 0)) AS grbs_m8,
                MAX(COALESCE(grbs_m9, 0)) AS grbs_m9,
                MAX(COALESCE(grbs_m10, 0)) AS grbs_m10,
                MAX(COALESCE(grbs_m11, 0)) AS grbs_m11,
                MAX(COALESCE(grbs_m12, 0)) AS grbs_m12
            FROM kbk k
            WHERE {where_sql}
            GROUP BY kod_vedomstva, vid_rashoda, kod_meropriyatiya, kod_istochnika
        )
        SELECT
            a.id, a.kod_vedomstva, a.vid_rashoda, a.kod_meropriyatiya, a.kod_istochnika,
            a.summa_sbr,
            a.grbs_m1, a.grbs_m2, a.grbs_m3, a.grbs_m4, a.grbs_m5, a.grbs_m6,
            a.grbs_m7, a.grbs_m8, a.grbs_m9, a.grbs_m10, a.grbs_m11, a.grbs_m12,
            {sum_cols}
        FROM agg_kbk a
        LEFT JOIN values_by_pbs v ON v.kbk_id IN (
            SELECT id FROM kbk 
            WHERE data_sreza = %s AND kod_vedomstva = a.kod_vedomstva 
            AND vid_rashoda = a.vid_rashoda AND kod_meropriyatiya = a.kod_meropriyatiya 
            AND kod_istochnika = a.kod_istochnika
        ) {uid_filter_sql}
        GROUP BY a.kod_vedomstva, a.vid_rashoda, a.kod_meropriyatiya, a.kod_istochnika, a.id, a.summa_sbr,
                 a.grbs_m1, a.grbs_m2, a.grbs_m3, a.grbs_m4, a.grbs_m5, a.grbs_m6,
                 a.grbs_m7, a.grbs_m8, a.grbs_m9, a.grbs_m10, a.grbs_m11, a.grbs_m12
        ORDER BY a.kod_vedomstva, a.vid_rashoda, a.kod_meropriyatiya, a.kod_istochnika
    """
    sql_params = params + [data_sreza] + uid_params
    rows = conn.execute(sql, sql_params).fetchall()
    conn.close()

    if form == "short":
        return _export_svod_short(rows, data_sreza, month, year)
    return _export_svod_full(rows, data_sreza, month, year)


# =========================
# ФУНКЦИИ ЭКСПОРТА (Excel)
# =========================
def _export_svod_full(rows, data_sreza: str, month: int, year: int) -> StreamingResponse:
    header_title = "Прогноз кассового плана по расходам"
    header_date = f"на __ {MONTH_NAMES_RU_GEN[month - 1]} {year} года"
    header_unit = "Единица измерения: руб."

    columns_headers = [
        "Код ведомства",
        "Код вида расхода",
        "Код программной и непрограммной деятельности",
        "Источник финансирования",
        "Сводная бюджетная роспись",
        "Январь", "Февраль", "Март", "Апрель", "Май", "Июнь",
        "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь",
    ]
    counter_row = list(range(1, len(columns_headers) + 1))

    bio = io.BytesIO()
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, Alignment, Border, Side
        from openpyxl.utils import get_column_letter

        wb = Workbook()
        ws = wb.active
        ws.title = "Документ"

        thin = Side(style="thin", color="999999")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        bold = Font(bold=True)
        center = Alignment(horizontal="center", vertical="center", wrap_text=True)
        left = Alignment(horizontal="left", vertical="center", wrap_text=True)
        right = Alignment(horizontal="right", vertical="center")

        n_cols = len(columns_headers)

        ws.cell(row=1, column=1, value=header_title)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_cols)
        c = ws.cell(row=1, column=1); c.alignment = left; c.font = Font(bold=True, size=12)

        ws.cell(row=2, column=1, value=header_date)
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=n_cols)
        c = ws.cell(row=2, column=1); c.alignment = left; c.font = Font(bold=True, size=12)

        ws.cell(row=3, column=1, value=header_unit)
        ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=n_cols)
        c = ws.cell(row=3, column=1); c.alignment = left

        headers_row_idx = 4
        for j, h in enumerate(columns_headers, start=1):
            c = ws.cell(row=headers_row_idx, column=j, value=h)
            c.font = bold; c.alignment = center; c.border = border

        counter_row_idx = 5
        for j, v in enumerate(counter_row, start=1):
            c = ws.cell(row=counter_row_idx, column=j, value=v)
            c.alignment = center; c.border = border

        data_start_idx = 6
        for i, r in enumerate(rows, start=data_start_idx):
            vals: List[Any] = [
                r["kod_vedomstva"] or "",
                r["vid_rashoda"] or "",
                r["kod_meropriyatiya"] or "",
                r["kod_istochnika"] or "",
                r["summa_sbr"] if r["summa_sbr"] is not None else 0,
            ]
            for k in range(1, 13):
                v = r[f"grbs_m{k}"] if k <= month else r[f"sum_m{k}"]
                vals.append(v if v is not None else 0)
            for j, v in enumerate(vals, start=1):
                c = ws.cell(row=i, column=j, value=v)
                if j <= 4:
                    c.alignment = left
                else:
                    c.alignment = right; c.number_format = '#,##0.00'
                c.border = border

        total_sbr = sum((float(r["summa_sbr"]) if r["summa_sbr"] is not None else 0.0) for r in rows)
        total_months = [0.0] * 12
        for r in rows:
            for k in range(1, 13):
                v = r[f"grbs_m{k}"] if k <= month else r[f"sum_m{k}"]
                total_months[k - 1] += float(v) if v is not None else 0.0

        total_row_idx = data_start_idx + len(rows)
        total_line = ["Итого", "", "", "", total_sbr] + total_months
        for j, v in enumerate(total_line, start=1):
            c = ws.cell(row=total_row_idx, column=j, value=v)
            c.font = bold
            if j >= 5:
                c.number_format = '#,##0.00'; c.alignment = right
            else:
                c.alignment = left
            c.border = border

        widths = [12, 14, 34, 22, 22] + [13] * 12
        for j, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(j)].width = w

        ws.freeze_panes = ws.cell(row=data_start_idx, column=1)
        wb.save(bio)
    except Exception:
        bio = io.BytesIO()
        fallback_rows = [[header_title], [header_date], [header_unit], columns_headers, counter_row]
        for r in rows:
            line = [
                r["kod_vedomstva"] or "",
                r["vid_rashoda"] or "",
                r["kod_meropriyatiya"] or "",
                r["kod_istochnika"] or "",
                r["summa_sbr"] if r["summa_sbr"] is not None else 0,
            ]
            for k in range(1, 13):
                v = r[f"grbs_m{k}"] if k <= month else r[f"sum_m{k}"]
                line.append(v if v is not None else 0)
            fallback_rows.append(line)
        pd.DataFrame(fallback_rows).to_excel(bio, index=False, header=False)

    bio.seek(0)
    filename = f"svod_{data_sreza[:7]}.xlsx"
    return StreamingResponse(
        bio,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


def _export_svod_short(rows, data_sreza: str, month: int, year: int) -> StreamingResponse:
    header_title = "Прогноз кассового плана по расходам"
    header_date = f"на __ {MONTH_NAMES_RU_GEN[month - 1]} {year} года"
    header_unit = "Единица измерения: руб."

    columns_headers = [
        "Код ведомства",
        "Источник финансирования",
        "Сводная бюджетная роспись",
        "Январь", "Февраль", "Март", "Апрель", "Май", "Июнь",
        "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь",
    ]
    counter_row = list(range(1, len(columns_headers) + 1))

    # Группировка: ведомство -> источник -> список строк
    by_ved: Dict[str, Dict[str, List[Any]]] = {}
    ved_order: List[str] = []
    for r in rows:
        kod_ved = r["kod_vedomstva"] or ""
        kod_ist = r["kod_istochnika"] or ""
        if kod_ved not in by_ved:
            by_ved[kod_ved] = {}
            ved_order.append(kod_ved)
        if kod_ist not in by_ved[kod_ved]:
            by_ved[kod_ved][kod_ist] = []
        by_ved[kod_ved][kod_ist].append(r)

    bio = io.BytesIO()
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, Alignment, Border, Side
        from openpyxl.utils import get_column_letter

        wb = Workbook()
        ws = wb.active
        ws.title = "Документ"

        thin = Side(style="thin", color="999999")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        bold = Font(bold=True)
        center = Alignment(horizontal="center", vertical="center", wrap_text=True)
        left = Alignment(horizontal="left", vertical="center", wrap_text=True)
        right = Alignment(horizontal="right", vertical="center")

        n_cols = len(columns_headers)

        ws.cell(row=1, column=1, value=header_title)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_cols)
        c = ws.cell(row=1, column=1); c.alignment = left; c.font = Font(bold=True, size=12)

        ws.cell(row=2, column=1, value=header_date)
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=n_cols)
        c = ws.cell(row=2, column=1); c.alignment = left; c.font = Font(bold=True, size=12)

        ws.cell(row=3, column=1, value=header_unit)
        ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=n_cols)
        c = ws.cell(row=3, column=1); c.alignment = left

        headers_row_idx = 4
        for j, h in enumerate(columns_headers, start=1):
            c = ws.cell(row=headers_row_idx, column=j, value=h)
            c.font = bold; c.alignment = center; c.border = border

        counter_row_idx = 5
        for j, v in enumerate(counter_row, start=1):
            c = ws.cell(row=counter_row_idx, column=j, value=v)
            c.alignment = center; c.border = border

        row_idx = 6

        for kod_ved in ved_order:
            ist_map = by_ved[kod_ved]

            ved_sbr = 0.0
            ved_months = [0.0] * 12
            for kod_ist, ist_rows in ist_map.items():
                for r in ist_rows:
                    ved_sbr += float(r["summa_sbr"]) if r["summa_sbr"] is not None else 0.0
                    for k in range(1, 13):
                        v = r[f"grbs_m{k}"] if k <= month else r[f"sum_m{k}"]
                        ved_months[k - 1] += float(v) if v is not None else 0.0

            total_line = [kod_ved, "", ved_sbr] + ved_months
            for j, v in enumerate(total_line, start=1):
                c = ws.cell(row=row_idx, column=j, value=v)
                c.font = bold
                if j <= 2:
                    c.alignment = left
                else:
                    c.alignment = right; c.number_format = '#,##0.00'
                c.border = border
            row_idx += 1

            for kod_ist, ist_rows in ist_map.items():
                ist_sbr = 0.0
                ist_months = [0.0] * 12
                for r in ist_rows:
                    ist_sbr += float(r["summa_sbr"]) if r["summa_sbr"] is not None else 0.0
                    for k in range(1, 13):
                        v = r[f"grbs_m{k}"] if k <= month else r[f"sum_m{k}"]
                        ist_months[k - 1] += float(v) if v is not None else 0.0

                line = [kod_ved, kod_ist, ist_sbr] + ist_months
                for j, v in enumerate(line, start=1):
                    c = ws.cell(row=row_idx, column=j, value=v)
                    if j <= 2:
                        c.alignment = left
                    else:
                        c.alignment = right; c.number_format = '#,##0.00'
                    c.border = border
                row_idx += 1

        widths = [16, 22, 22] + [13] * 12
        for j, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(j)].width = w

        ws.freeze_panes = ws.cell(row=6, column=1)
        wb.save(bio)
    except Exception:
        bio = io.BytesIO()
        fallback_rows = [[header_title], [header_date], [header_unit], columns_headers, counter_row]
        for kod_ved in ved_order:
            ist_map = by_ved[kod_ved]
            ved_sbr = 0.0
            ved_months = [0.0] * 12
            for ist_rows in ist_map.values():
                for r in ist_rows:
                    ved_sbr += float(r["summa_sbr"]) if r["summa_sbr"] is not None else 0.0
                    for k in range(1, 13):
                        v = r[f"grbs_m{k}"] if k <= month else r[f"sum_m{k}"]
                        ved_months[k - 1] += float(v) if v is not None else 0.0
            fallback_rows.append([kod_ved, "", ved_sbr] + ved_months)
            for kod_ist, ist_rows in ist_map.items():
                ist_sbr = 0.0
                ist_months = [0.0] * 12
                for r in ist_rows:
                    ist_sbr += float(r["summa_sbr"]) if r["summa_sbr"] is not None else 0.0
                    for k in range(1, 13):
                        v = r[f"grbs_m{k}"] if k <= month else r[f"sum_m{k}"]
                        ist_months[k - 1] += float(v) if v is not None else 0.0
                fallback_rows.append([kod_ved, kod_ist, ist_sbr] + ist_months)
        pd.DataFrame(fallback_rows).to_excel(bio, index=False, header=False)

    bio.seek(0)
    filename = f"svod_short_{data_sreza[:7]}.xlsx"
    return StreamingResponse(
        bio,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )

# =========================
# GET /api/daily/export/svod (Печать по КБК для 2 и 1 уровней "По дням")
# =========================
@app.get("/api/daily/export/svod")
def api_daily_export_svod(
    request: Request,
    data_sreza: str = Query(...),
):
    user = require_user(request)
    if not (user_is_level2(user) or user_is_level1(user) or is_admin_user(user) or user_has_all_access(user)):
        raise HTTPException(status_code=403, detail="Доступ запрещён")

    month = period_month(data_sreza)
    year = period_year(data_sreza)
    if month is None or year is None:
        raise HTTPException(status_code=400, detail="Некорректный data_sreza")

    _, days_in_month = calendar.monthrange(year, month)

    conn = get_db()
    locked_days = set(_get_daily_locked_days(conn, data_sreza))

    ved_list = user_vedomstva_list(user)
    params: List[Any] = [data_sreza]
    where_parts = ["k.data_sreza = %s"]
    if not user_has_all_access(user) and not user_is_level1(user) and ved_list:
        placeholders = ",".join(["%s"] * len(ved_list))
        where_parts.append(f"k.kod_vedomstva IN ({placeholders})")
        params.extend(ved_list)

    allowed_uids = None if user_is_level1(user) else _allowed_pbs_uids_for_l2(conn, user)
    uid_filter_sql = ""
    uid_params: List[Any] = []
    if allowed_uids is not None:
        if allowed_uids:
            ph_u = ",".join(["%s"] * len(allowed_uids))
            uid_filter_sql = f" AND v.id_uroven_1 IN ({ph_u})"
            uid_params.extend(allowed_uids)
        else:
            uid_filter_sql = " AND 1=0"

    sum_cols = ", ".join([f"SUM(COALESCE(v.d{i}, 0)) AS sum_d{i}" for i in range(1, days_in_month + 1)])
    sql = f"""
        SELECT
            k.kod_vedomstva, k.vid_rashoda, k.kod_meropriyatiya, k.kod_istochnika,
            SUM(COALESCE(k.summa_sbr, 0)) AS summa_sbr,
            {sum_cols}
        FROM kbk_daily k
        LEFT JOIN values_by_pbs_daily v ON v.kbk_id = k.id {uid_filter_sql}
        WHERE {' AND '.join(where_parts)}
        GROUP BY k.kod_vedomstva, k.vid_rashoda, k.kod_meropriyatiya, k.kod_istochnika
        ORDER BY k.kod_vedomstva, k.vid_rashoda, k.kod_meropriyatiya, k.kod_istochnika
    """
    rows = conn.execute(sql, uid_params + params).fetchall()
    conn.close()

    header_title = "Прогноз кассового плана по расходам (по дням)"
    header_date = f"на {MONTH_NAMES_RU[month - 1].lower()} {year} года"
    header_unit = "Единица измерения: руб."

    day_headers = [f"{d} {MONTH_NAMES_RU_GEN[month - 1][:3]}." for d in range(1, days_in_month + 1)]
    columns_headers = [
        "Код ведомства",
        "Код вида расхода",
        "Код программной и непрограммной деятельности",
        "Источник финансирования",
        "Сводная бюджетная роспись",
        "Итого по дням",
        *day_headers,
    ]
    counter_row = list(range(1, len(columns_headers) + 1))

    bio = io.BytesIO()
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
        from openpyxl.utils import get_column_letter

        wb = Workbook()
        ws = wb.active
        ws.title = "По дням"

        thin = Side(style="thin", color="999999")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        bold = Font(bold=True)
        center = Alignment(horizontal="center", vertical="center", wrap_text=True)
        left = Alignment(horizontal="left", vertical="center", wrap_text=True)
        right = Alignment(horizontal="right", vertical="center")
        weekend_fill = PatternFill(start_color="F0F2F5", end_color="F0F2F5", fill_type="solid")

        n_cols = len(columns_headers)

        ws.cell(row=1, column=1, value=header_title)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_cols)
        c = ws.cell(row=1, column=1); c.alignment = left; c.font = Font(bold=True, size=12)

        ws.cell(row=2, column=1, value=header_date)
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=n_cols)
        c = ws.cell(row=2, column=1); c.alignment = left; c.font = Font(bold=True, size=12)

        ws.cell(row=3, column=1, value=header_unit)
        ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=n_cols)
        c = ws.cell(row=3, column=1); c.alignment = left

        for j, h in enumerate(columns_headers, start=1):
            c = ws.cell(row=4, column=j, value=h)
            c.font = bold; c.alignment = center; c.border = border
            if j > 6 and (j - 6) in locked_days:
                c.fill = weekend_fill

        for j, v in enumerate(counter_row, start=1):
            c = ws.cell(row=5, column=j, value=v)
            c.alignment = center; c.border = border

        data_start_idx = 6
        total_sbr = 0.0
        total_all_days = 0.0
        total_by_day = [0.0] * days_in_month

        for i, r in enumerate(rows, start=data_start_idx):
            sbr_val = float(r["summa_sbr"] or 0.0)
            row_days_sum = 0.0
            day_vals = []
            for d in range(1, days_in_month + 1):
                if d in locked_days:
                    day_vals.append("—")
                else:
                    v = float(r[f"sum_d{d}"] or 0.0)
                    day_vals.append(v)
                    row_days_sum += v
                    total_by_day[d - 1] += v

            total_sbr += sbr_val
            total_all_days += row_days_sum

            vals: List[Any] = [
                r["kod_vedomstva"] or "",
                r["vid_rashoda"] or "",
                r["kod_meropriyatiya"] or "",
                r["kod_istochnika"] or "",
                sbr_val,
                row_days_sum,
                *day_vals,
            ]
            for j, v in enumerate(vals, start=1):
                c = ws.cell(row=i, column=j, value=v)
                c.border = border
                if j <= 4:
                    c.alignment = left
                elif v == "—":
                    c.alignment = center
                    c.fill = weekend_fill
                else:
                    c.alignment = right
                    c.number_format = '#,##0.00'
                    if j == 6:
                        c.font = bold

        total_row_idx = data_start_idx + len(rows)
        total_day_cells = ["—" if (d in locked_days) else total_by_day[d - 1] for d in range(1, days_in_month + 1)]
        total_line = ["Итого", "", "", "", total_sbr, total_all_days, *total_day_cells]
        for j, v in enumerate(total_line, start=1):
            c = ws.cell(row=total_row_idx, column=j, value=v)
            c.font = bold
            c.border = border
            if j <= 4:
                c.alignment = left
            elif v == "—":
                c.alignment = center
                c.fill = weekend_fill
            else:
                c.alignment = right
                c.number_format = '#,##0.00'

        widths = [12, 14, 34, 22, 22, 18] + [13] * days_in_month
        for j, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(j)].width = w

        ws.freeze_panes = ws.cell(row=data_start_idx, column=5)
        wb.save(bio)
    except Exception:
        bio = io.BytesIO()
        fallback_rows = [[header_title], [header_date], [header_unit], columns_headers, counter_row]
        for r in rows:
            sbr_val = float(r["summa_sbr"] or 0.0)
            row_days_sum = sum(float(r[f"sum_d{d}"] or 0.0) for d in range(1, days_in_month + 1) if d not in locked_days)
            day_vals = ["—" if d in locked_days else float(r[f"sum_d{d}"] or 0.0) for d in range(1, days_in_month + 1)]
            fallback_rows.append([
                r["kod_vedomstva"] or "",
                r["vid_rashoda"] or "",
                r["kod_meropriyatiya"] or "",
                r["kod_istochnika"] or "",
                sbr_val,
                row_days_sum,
                *day_vals,
            ])
        pd.DataFrame(fallback_rows).to_excel(bio, index=False, header=False)

    bio.seek(0)
    filename = f"svod_daily_{data_sreza[:7]}.xlsx"
    return StreamingResponse(
        bio,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )

# =========================
# АДМИН: ЗАГРУЗКА ДАННЫХ
# =========================
@app.post("/api/admin/upload_primary")
async def api_upload_primary(
    request: Request,
    file: UploadFile = File(...),
    data_sreza: str = Form(...),
):
    user = require_user(request)
    if not is_admin_user(user):
        raise HTTPException(status_code=403, detail="Только для администратора")

    month = period_month(data_sreza)
    if month is None:
        raise HTTPException(status_code=400, detail="Некорректный data_sreza")
    if month < 1 or month > 11:
        raise HTTPException(status_code=400, detail="Месяц среза должен быть от 1 до 11")

    tmp_dir = os.path.join(BASE_DIR, "_tmp_upload")
    os.makedirs(tmp_dir, exist_ok=True)
    tmp_path = os.path.join(tmp_dir, f"upload_{secrets.token_hex(8)}.xlsx")
    try:
        content = await file.read()
        with open(tmp_path, "wb") as f:
            f.write(content)

        raw = pd.read_excel(tmp_path, dtype=str, header=None)
        if raw is None or raw.empty:
            raise HTTPException(status_code=400, detail="Файл пуст")

        header_row_idx = None
        for idx in range(min(len(raw), 100)):
            vals = [_normalize_header(x) for x in raw.iloc[idx].tolist()]
            if any("код ведомства" in v for v in vals):
                header_row_idx = idx
                break
        if header_row_idx is None:
            raise HTTPException(
                status_code=400,
                detail="Не найдена строка заголовков (Код ведомства). Проверьте, что в файле есть столбец 'Код ведомства'.",
            )

        df = pd.read_excel(tmp_path, dtype=str, header=header_row_idx)
        df.columns = [str(c) for c in df.columns]

        col_map: Dict[str, str] = {}
        for c in df.columns:
            lc = _normalize_header(c)
            if not lc:
                continue
            if "код ведомства" in lc:
                col_map["kod_vedomstva"] = c
            elif "код вида расхода" in lc or ("вид расхода" in lc and "код" in lc):
                col_map["vid_rashoda"] = c
            elif "программной" in lc or "мероприят" in lc or "целев" in lc:
                col_map["kod_meropriyatiya"] = c
            elif "источник" in lc:
                col_map["kod_istochnika"] = c
            elif "сводная бюджетная" in lc or "сбр" in lc:
                col_map["summa_sbr"] = c
            elif lc.startswith("январ"):
                col_map["m1"] = c
            elif lc.startswith("феврал"):
                col_map["m2"] = c
            elif lc.startswith("март"):
                col_map["m3"] = c
            elif lc.startswith("апрел"):
                col_map["m4"] = c
            elif lc.startswith("май") or lc.startswith("мая"):
                col_map["m5"] = c
            elif lc.startswith("июн"):
                col_map["m6"] = c
            elif lc.startswith("июл"):
                col_map["m7"] = c
            elif lc.startswith("август"):
                col_map["m8"] = c
            elif lc.startswith("сентябр"):
                col_map["m9"] = c
            elif lc.startswith("октябр"):
                col_map["m10"] = c
            elif lc.startswith("ноябр"):
                col_map["m11"] = c
            elif lc.startswith("декабр"):
                col_map["m12"] = c

        required = ["kod_vedomstva", "vid_rashoda", "kod_meropriyatiya", "kod_istochnika", "summa_sbr"]
        missing = [r for r in required if r not in col_map]
        if missing:
            raise HTTPException(status_code=400, detail="Не найдены колонки: " + ", ".join(missing))

        conn = get_db()
        conn.execute(
            "DELETE FROM values_by_pbs WHERE kbk_id IN (SELECT id FROM kbk WHERE data_sreza=%s)",
            (data_sreza,),
        )
        conn.execute("DELETE FROM kbk WHERE data_sreza=%s", (data_sreza,))
        conn.execute("DELETE FROM pbs_status WHERE data_sreza=%s", (data_sreza,))
        conn.execute("DELETE FROM grbs_status WHERE data_sreza=%s", (data_sreza,))
        conn.execute("DELETE FROM level1_status WHERE data_sreza=%s", (data_sreza,))

        inserted = 0
        started_data = False
        for _, r in df.iterrows():
            kod_ved = to_code_str(r.get(col_map["kod_vedomstva"]))
            if not kod_ved:
                continue

            if not started_data:
                row_values = [to_code_str(r.get(c)) for c in df.columns]
                if _is_counter_row(row_values):
                    continue
                vid_r_chk = to_code_str(r.get(col_map["vid_rashoda"]))
                if kod_ved == "1" and vid_r_chk == "2":
                    continue
                started_data = True

            vid_r = to_code_str(r.get(col_map["vid_rashoda"]))
            kod_mer = to_code_str(r.get(col_map["kod_meropriyatiya"]))
            kod_ist = to_code_str(r.get(col_map["kod_istochnika"]))
            sbr = _num_or_none(r.get(col_map["summa_sbr"]))
            mvals = {}
            for i in range(1, 13):
                key = f"m{i}"
                mvals[key] = _num_or_none(r.get(col_map[key])) if key in col_map else None

            exists = conn.execute(
                """SELECT 1 FROM kbk
                   WHERE data_sreza=%s AND kod_vedomstva=%s AND vid_rashoda=%s
                     AND kod_meropriyatiya=%s AND kod_istochnika=%s LIMIT 1""",
                (data_sreza, kod_ved, vid_r, kod_mer, kod_ist),
            ).fetchone()
            if exists:
                continue

            cols = ["data_sreza", "kod_vedomstva", "vid_rashoda", "kod_meropriyatiya",
                    "kod_istochnika", "summa_sbr"] + [f"grbs_m{i}" for i in range(1, 13)]
            placeholders = ",".join(["%s"] * len(cols))
            values = [data_sreza, kod_ved, vid_r, kod_mer, kod_ist, sbr] + [mvals[f"m{i}"] for i in range(1, 13)]
            conn.execute(f"INSERT INTO kbk ({','.join(cols)}) VALUES ({placeholders})", values)
            inserted += 1

        conn.execute(
            """INSERT INTO loaded_sreza(data_sreza, loaded_at) 
               VALUES (%s,%s) 
               ON CONFLICT (data_sreza) 
               DO UPDATE SET loaded_at=EXCLUDED.loaded_at""",
            (data_sreza, now_iso()),
        )
        conn.commit()
        conn.close()
        return {"ok": True, "inserted": inserted, "data_sreza": data_sreza}
    finally:
        try:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
        except Exception:
            pass

# =========================
# POST /api/admin/clear_forecast — очистка введённых прогнозных данных
# =========================
@app.post("/api/admin/clear_forecast")
def api_admin_clear_forecast(payload: UserPeriodPayload, request: Request):
    user = require_user(request)
    if not is_admin_user(user):
        raise HTTPException(status_code=403, detail="Только для администратора")

    data_sreza = to_code_str(payload.data_sreza)
    if not data_sreza:
        raise HTTPException(status_code=400, detail="Не указан период")

    conn = get_db()
    try:
        cur_vals = conn.execute(
            "DELETE FROM values_by_pbs WHERE kbk_id IN (SELECT id FROM kbk WHERE data_sreza=%s)",
            (data_sreza,),
        )
        cur_pbs = conn.execute("DELETE FROM pbs_status WHERE data_sreza=%s", (data_sreza,))
        cur_grbs = conn.execute("DELETE FROM grbs_status WHERE data_sreza=%s", (data_sreza,))
        cur_l1 = conn.execute("DELETE FROM level1_status WHERE data_sreza=%s", (data_sreza,))
        conn.commit()
        return {
            "ok": True,
            "deleted_values": cur_vals.rowcount or 0,
            "deleted_pbs_status": cur_pbs.rowcount or 0,
            "deleted_grbs_status": cur_grbs.rowcount or 0,
            "deleted_level1_status": cur_l1.rowcount or 0,
            "data_sreza": data_sreza,
        }
    except Exception as e:
        conn.rollback()
        raise HTTPException(status_code=500, detail=f"Ошибка сервера: {type(e).__name__}: {e}")
    finally:
        conn.close()


# =========================
# POST /api/admin/delete_period — полное удаление периода
# =========================
@app.post("/api/admin/delete_period")
def api_admin_delete_period(payload: UserPeriodPayload, request: Request):
    user = require_user(request)
    if not is_admin_user(user):
        raise HTTPException(status_code=403, detail="Только для администратора")

    data_sreza = to_code_str(payload.data_sreza)
    if not data_sreza:
        raise HTTPException(status_code=400, detail="Не указан период")

    conn = get_db()
    try:
        cur_vals = conn.execute(
            "DELETE FROM values_by_pbs WHERE kbk_id IN (SELECT id FROM kbk WHERE data_sreza=%s)",
            (data_sreza,),
        )
        cur_kbk = conn.execute("DELETE FROM kbk WHERE data_sreza=%s", (data_sreza,))
        cur_pbs = conn.execute("DELETE FROM pbs_status WHERE data_sreza=%s", (data_sreza,))
        cur_grbs = conn.execute("DELETE FROM grbs_status WHERE data_sreza=%s", (data_sreza,))
        cur_l1 = conn.execute("DELETE FROM level1_status WHERE data_sreza=%s", (data_sreza,))
        cur_loaded = conn.execute("DELETE FROM loaded_sreza WHERE data_sreza=%s", (data_sreza,))
        conn.commit()
        return {
            "ok": True,
            "deleted_values": cur_vals.rowcount or 0,
            "deleted_kbk": cur_kbk.rowcount or 0,
            "deleted_pbs_status": cur_pbs.rowcount or 0,
            "deleted_grbs_status": cur_grbs.rowcount or 0,
            "deleted_level1_status": cur_l1.rowcount or 0,
            "deleted_loaded": cur_loaded.rowcount or 0,
            "data_sreza": data_sreza,
        }
    except Exception as e:
        conn.rollback()
        raise HTTPException(status_code=500, detail=f"Ошибка сервера: {type(e).__name__}: {e}")
    finally:
        conn.close()

# =========================
# АДМИН: ПЕРВИЧНЫЕ ДАННЫЕ ПО ДНЯМ И ВЫХОДНЫЕ ДНИ
# =========================
import calendar


def _default_weekend_days(year: int, month: int) -> List[int]:
    """Возвращает список чисел месяца (1..31), которые являются СБ или ВС."""
    _, days_in_month = calendar.monthrange(year, month)
    weekends = []
    for d in range(1, days_in_month + 1):
        wd = datetime(year, month, d).weekday()  # 5 = СБ, 6 = ВС
        if wd in (5, 6):
            weekends.append(d)
    return weekends


def _get_daily_locked_days(conn, data_sreza: str) -> List[int]:
    month = period_month(data_sreza)
    year = period_year(data_sreza)
    if not month or not year:
        return []
    row = conn.execute(
        "SELECT locked_days FROM daily_locked_days WHERE data_sreza = %s",
        (data_sreza,),
    ).fetchone()
    if not row:
        return _default_weekend_days(year, month)
    raw = to_code_str(row["locked_days"])
    if not raw:
        return []
    out = []
    for part in raw.split(","):
        part = part.strip()
        if part.isdigit():
            out.append(int(part))
    return sorted(set(out))


@app.post("/api/admin/upload_primary_daily")
async def api_upload_primary_daily(
    request: Request,
    file: UploadFile = File(...),
    data_sreza: str = Form(...),
):
    user = require_user(request)
    if not is_admin_user(user):
        raise HTTPException(status_code=403, detail="Только для администратора")

    month = period_month(data_sreza)
    year = period_year(data_sreza)
    if month is None or year is None:
        raise HTTPException(status_code=400, detail="Некорректный data_sreza")

    tmp_dir = os.path.join(BASE_DIR, "_tmp_upload")
    os.makedirs(tmp_dir, exist_ok=True)
    tmp_path = os.path.join(tmp_dir, f"upload_daily_{secrets.token_hex(8)}.xlsx")
    try:
        content = await file.read()
        with open(tmp_path, "wb") as f:
            f.write(content)

        raw = pd.read_excel(tmp_path, dtype=str, header=None)
        if raw is None or raw.empty:
            raise HTTPException(status_code=400, detail="Файл пуст")

        header_row_idx = None
        for idx in range(min(len(raw), 100)):
            vals = [_normalize_header(x) for x in raw.iloc[idx].tolist()]
            if any("код ведомства" in v for v in vals):
                header_row_idx = idx
                break
        if header_row_idx is None:
            raise HTTPException(
                status_code=400,
                detail="Не найдена строка заголовков (Код ведомства). Проверьте, что в файле есть столбец 'Код ведомства'.",
            )

        df = pd.read_excel(tmp_path, dtype=str, header=header_row_idx)
        df.columns = [str(c) for c in df.columns]

        col_map: Dict[str, str] = {}
        for c in df.columns:
            lc = _normalize_header(c)
            if not lc:
                continue
            if "код ведомства" in lc:
                col_map["kod_vedomstva"] = c
            elif "код вида расхода" in lc or ("вид расхода" in lc and "код" in lc):
                col_map["vid_rashoda"] = c
            elif "программной" in lc or "мероприят" in lc or "целев" in lc:
                col_map["kod_meropriyatiya"] = c
            elif "источник" in lc:
                col_map["kod_istochnika"] = c
            elif "сводная бюджетная" in lc or "сбр" in lc:
                col_map["summa_sbr"] = c

        required = ["kod_vedomstva", "vid_rashoda", "kod_meropriyatiya", "kod_istochnika", "summa_sbr"]
        missing = [r for r in required if r not in col_map]
        if missing:
            raise HTTPException(status_code=400, detail="Не найдены колонки: " + ", ".join(missing))

        conn = get_db()
        conn.execute("DELETE FROM kbk_daily WHERE data_sreza=%s", (data_sreza,))

        inserted = 0
        started_data = False
        for _, r in df.iterrows():
            kod_ved = to_code_str(r.get(col_map["kod_vedomstva"]))
            if not kod_ved:
                continue

            if not started_data:
                row_values = [to_code_str(r.get(c)) for c in df.columns]
                if _is_counter_row(row_values):
                    continue
                vid_r_chk = to_code_str(r.get(col_map["vid_rashoda"]))
                if kod_ved == "1" and vid_r_chk == "2":
                    continue
                started_data = True

            vid_r = to_code_str(r.get(col_map["vid_rashoda"]))
            kod_mer = to_code_str(r.get(col_map["kod_meropriyatiya"]))
            kod_ist = to_code_str(r.get(col_map["kod_istochnika"]))
            sbr = _num_or_none(r.get(col_map["summa_sbr"]))

            exists = conn.execute(
                """SELECT 1 FROM kbk_daily
                   WHERE data_sreza=%s AND kod_vedomstva=%s AND vid_rashoda=%s
                     AND kod_meropriyatiya=%s AND kod_istochnika=%s LIMIT 1""",
                (data_sreza, kod_ved, vid_r, kod_mer, kod_ist),
            ).fetchone()
            if exists:
                continue

            conn.execute(
                """INSERT INTO kbk_daily (data_sreza, kod_vedomstva, vid_rashoda, kod_meropriyatiya, kod_istochnika, summa_sbr)
                   VALUES (%s, %s, %s, %s, %s, %s)""",
                (data_sreza, kod_ved, vid_r, kod_mer, kod_ist, sbr),
            )
            inserted += 1

        # Если для этого месяца ещё не настроены выходные дни — инициализируем СБ/ВС по умолчанию
        has_locked = conn.execute(
            "SELECT 1 FROM daily_locked_days WHERE data_sreza=%s", (data_sreza,)
        ).fetchone()
        if not has_locked:
            def_days = ",".join(str(d) for d in _default_weekend_days(year, month))
            conn.execute(
                """INSERT INTO daily_locked_days(data_sreza, locked_days, updated_at, updated_by)
                   VALUES (%s, %s, %s, %s)""",
                (data_sreza, def_days, now_msk_iso(), to_code_str(user.get("username"))),
            )

        conn.commit()
        conn.close()
        return {"ok": True, "inserted": inserted, "data_sreza": data_sreza}
    finally:
        try:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
        except Exception:
            pass


@app.post("/api/admin/delete_period_daily")
def api_admin_delete_period_daily(payload: UserPeriodPayload, request: Request):
    user = require_user(request)
    if not is_admin_user(user):
        raise HTTPException(status_code=403, detail="Только для администратора")

    data_sreza = to_code_str(payload.data_sreza)
    if not data_sreza:
        raise HTTPException(status_code=400, detail="Не указан период")

    conn = get_db()
    try:
        cur_kbk = conn.execute("DELETE FROM kbk_daily WHERE data_sreza=%s", (data_sreza,))
        cur_days = conn.execute("DELETE FROM daily_locked_days WHERE data_sreza=%s", (data_sreza,))
        conn.commit()
        return {
            "ok": True,
            "deleted_kbk": cur_kbk.rowcount or 0,
            "deleted_days": cur_days.rowcount or 0,
            "data_sreza": data_sreza,
        }
    except Exception as e:
        conn.rollback()
        raise HTTPException(status_code=500, detail=f"Ошибка сервера: {type(e).__name__}: {e}")
    finally:
        conn.close()


class DailyLockedDaysPayload(BaseModel):
    data_sreza: str
    locked_days: List[int] = []


@app.get("/api/daily/locked_days")
def api_get_daily_locked_days(request: Request, data_sreza: str = Query(...)):
    require_user(request)
    month = period_month(data_sreza)
    year = period_year(data_sreza)
    if month is None or year is None:
        raise HTTPException(status_code=400, detail="Некорректный data_sreza")

    _, days_in_month = calendar.monthrange(year, month)
    conn = get_db()
    locked = _get_daily_locked_days(conn, data_sreza)
    kbk_count_row = conn.execute(
        "SELECT COUNT(*) AS cnt FROM kbk_daily WHERE data_sreza=%s", (data_sreza,)
    ).fetchone()
    kbk_count = kbk_count_row["cnt"] if kbk_count_row else 0
    conn.close()

    return {
        "data_sreza": data_sreza,
        "year": year,
        "month": month,
        "days_in_month": days_in_month,
        "locked_days": locked,
        "kbk_count": kbk_count,
    }


@app.post("/api/admin/daily/locked_days")
def api_set_daily_locked_days(payload: DailyLockedDaysPayload, request: Request):
    user = require_user(request)
    if not is_admin_user(user):
        raise HTTPException(status_code=403, detail="Только для администратора")

    data_sreza = to_code_str(payload.data_sreza)
    month = period_month(data_sreza)
    year = period_year(data_sreza)
    if month is None or year is None:
        raise HTTPException(status_code=400, detail="Некорректный data_sreza")

    _, days_in_month = calendar.monthrange(year, month)
    clean_days = sorted({int(d) for d in payload.locked_days if 1 <= int(d) <= days_in_month})
    days_str = ",".join(str(d) for d in clean_days)

    conn = get_db()
    conn.execute(
        """INSERT INTO daily_locked_days(data_sreza, locked_days, updated_at, updated_by)
           VALUES (%s, %s, %s, %s)
           ON CONFLICT (data_sreza)
           DO UPDATE SET locked_days=EXCLUDED.locked_days, updated_at=EXCLUDED.updated_at, updated_by=EXCLUDED.updated_by""",
        (data_sreza, days_str, now_msk_iso(), to_code_str(user.get("username"))),
    )
    conn.commit()
    conn.close()
    return {"ok": True, "locked_days": clean_days}

# =========================
# БЭКЕНД: ПРОГНОЗ ПО ДНЯМ (УРОВНИ 3, 2, 1)
# =========================
def _get_pbs_status_daily(conn, data_sreza: str, id_uroven_1: str) -> str:
    row = conn.execute(
        "SELECT status FROM pbs_status_daily WHERE data_sreza=%s AND id_uroven_1=%s",
        (data_sreza, id_uroven_1),
    ).fetchone()
    return (row["status"] if row and row["status"] else STATUS_OPEN)


def _set_pbs_status_daily(conn, data_sreza: str, id_uroven_1: str, status: str):
    conn.execute(
        """INSERT INTO pbs_status_daily(data_sreza, id_uroven_1, status, updated_at)
           VALUES (%s,%s,%s,%s)
           ON CONFLICT (data_sreza, id_uroven_1)
           DO UPDATE SET status=EXCLUDED.status, updated_at=EXCLUDED.updated_at""",
        (data_sreza, id_uroven_1, status, now_msk_iso()),
    )


def _get_grbs_status_daily(conn, data_sreza: str, id_grbs: str) -> str:
    row = conn.execute(
        "SELECT status FROM grbs_status_daily WHERE data_sreza=%s AND id_grbs=%s",
        (data_sreza, id_grbs),
    ).fetchone()
    return (row["status"] if row and row["status"] else STATUS_OPEN)


def _set_grbs_status_daily(conn, data_sreza: str, id_grbs: str, status: str):
    conn.execute(
        """INSERT INTO grbs_status_daily(data_sreza, id_grbs, status, updated_at)
           VALUES (%s,%s,%s,%s)
           ON CONFLICT (data_sreza, id_grbs)
           DO UPDATE SET status=EXCLUDED.status, updated_at=EXCLUDED.updated_at""",
        (data_sreza, id_grbs, status, now_msk_iso()),
    )


def _get_level1_status_daily(conn, data_sreza: str) -> str:
    row = conn.execute(
        "SELECT status FROM level1_status_daily WHERE data_sreza=%s",
        (data_sreza,),
    ).fetchone()
    return (row["status"] if row and row["status"] else STATUS_OPEN)


def _set_level1_status_daily(conn, data_sreza: str, status: str):
    conn.execute(
        """INSERT INTO level1_status_daily(data_sreza, status, updated_at)
           VALUES (%s,%s,%s)
           ON CONFLICT (data_sreza)
           DO UPDATE SET status=EXCLUDED.status, updated_at=EXCLUDED.updated_at""",
        (data_sreza, status, now_msk_iso()),
    )


def _all_grbs_ready_daily(conn, data_sreza: str) -> bool:
    grbs_list = _grbs_list_from_users(conn)
    for g in grbs_list:
        gid = g["id_grbs"]
        if not gid:
            continue
        st = _get_grbs_status_daily(conn, data_sreza, gid)
        if st not in (STATUS_READY, STATUS_FORMED_L1, STATUS_APPROVED):
            return False
    return True


def _find_kbk_daily_id(conn, data_sreza: str, kod_ved: str, vid_r: str, kod_mer: str, kod_ist: str) -> Optional[int]:
    row = conn.execute(
        """SELECT id FROM kbk_daily
           WHERE data_sreza=%s AND kod_vedomstva=%s AND vid_rashoda=%s
             AND kod_meropriyatiya=%s AND kod_istochnika=%s
           LIMIT 1""",
        (data_sreza, kod_ved, vid_r, kod_mer, kod_ist),
    ).fetchone()
    return row["id"] if row else None


class SaveDailyForecastPayload(BaseModel):
    data_sreza: str
    rows: List[Dict[str, Any]] = []
# --- 3 УРОВЕНЬ: GET ---
@app.get("/user/daily/get_my_rows")
def daily_get_my_rows(request: Request, data_sreza: str = Query(...)):
    user = require_user(request)
    month = period_month(data_sreza)
    year = period_year(data_sreza)
    if month is None or year is None:
        raise HTTPException(status_code=400, detail="Некорректный data_sreza")

    _, days_in_month = calendar.monthrange(year, month)
    user_eff_id = fallback_id_uroven_1(user)

    conn = get_db()
    locked_days = _get_daily_locked_days(conn, data_sreza)

    ved_list = user_vedomstva_list(user)
    params: List[Any] = [user_eff_id, data_sreza]
    where_parts = ["k.data_sreza = %s"]
    if (user_is_level3(user) or user_is_level2(user)) and not user_has_all_access(user):
        if ved_list:
            ph = ",".join(["%s"] * len(ved_list))
            where_parts.append(f"k.kod_vedomstva IN ({ph})")
            params.extend(ved_list)

    v_cols = ", ".join([f"v.d{i} AS v_d{i}" for i in range(1, days_in_month + 1)])
    sql = f"""
        SELECT
            k.id AS id, k.kod_vedomstva, k.vid_rashoda, k.kod_meropriyatiya, k.kod_istochnika,
            k.summa_sbr, COALESCE(k.is_custom, 0) AS is_custom, {v_cols},
            COALESCE(v.id_uroven_1, '') AS id_uroven_1
        FROM kbk_daily k
        LEFT JOIN values_by_pbs_daily v ON v.kbk_id = k.id AND v.id_uroven_1 = %s
        WHERE {' AND '.join(where_parts)}
        ORDER BY k.kod_vedomstva, k.vid_rashoda, k.kod_meropriyatiya, k.kod_istochnika
    """
    rows = conn.execute(sql, params).fetchall()
    pbs_status_val = _get_pbs_status_daily(conn, data_sreza, user_eff_id) if user_eff_id else STATUS_OPEN
    conn.close()

    result = []
    for r in rows:
        row = {
            "id": r["id"],
            "kod_vedomstva": r["kod_vedomstva"],
            "vid_rashoda": r["vid_rashoda"],
            "kod_meropriyatiya": r["kod_meropriyatiya"],
            "kod_istochnika": r["kod_istochnika"],
            "summa_sbr": r["summa_sbr"],
            "is_custom": int(r["is_custom"] or 0),
            "id_uroven_1": r["id_uroven_1"],
            "status": pbs_status_val,
        }
        total_sum = 0.0
        for i in range(1, days_in_month + 1):
            v = r[f"v_d{i}"]
            row[f"d{i}"] = v
            if v is not None:
                total_sum += float(v)
        sbr_val = float(row["summa_sbr"]) if row["summa_sbr"] is not None else 0.0
        row["total_days"] = total_sum
        row["ostatok"] = sbr_val - total_sum
        result.append(row)

    return {
        "rows": result,
        "days_in_month": days_in_month,
        "locked_days": locked_days,
        "period": data_sreza,
        "pbs_status": pbs_status_val,
        "full_name": (user or {}).get("full_name", "") or "",
    }



# --- 3 УРОВЕНЬ: SAVE ---
@app.post("/api/daily/save_forecast")
def daily_save_forecast(payload: SaveDailyForecastPayload, request: Request):
    user = require_user(request)
    if not (user_is_level3(user) or user_is_level2(user) or is_admin_user(user) or user_has_all_access(user)):
        raise HTTPException(status_code=403, detail="Доступ запрещён")

    month = period_month(payload.data_sreza)
    year = period_year(payload.data_sreza)
    if month is None or year is None:
        raise HTTPException(status_code=400, detail="Некорректный data_sreza")

    _, days_in_month = calendar.monthrange(year, month)
    user_eff_id = fallback_id_uroven_1(user)
    is_l3 = user_is_level3(user) and not user_has_all_access(user) and not is_admin_user(user)

    conn = get_db()
    locked_days = set(_get_daily_locked_days(conn, payload.data_sreza))
    allowed_days = [d for d in range(1, days_in_month + 1) if d not in locked_days]

    updated = 0
    touched_pbs: set = set()

    for row in payload.rows:
        kod_ved = to_code_str(row.get("kod_vedomstva"))
        vid_r = to_code_str(row.get("vid_rashoda"))
        kod_mer = to_code_str(row.get("kod_meropriyatiya"))
        kod_ist = to_code_str(row.get("kod_istochnika"))

        kbk_id = row.get("kbk_id")
        if not kbk_id:
            kbk_id = _find_kbk_daily_id(conn, payload.data_sreza, kod_ved, vid_r, kod_mer, kod_ist)
        if not kbk_id:
            continue

        if is_l3:
            target_id1 = user_eff_id
        else:
            target_id1 = to_code_str(row.get("id_uroven_1")) or user_eff_id or fallback_from_kod(kod_ved)
        if not target_id1:
            continue

        if _get_pbs_status_daily(conn, payload.data_sreza, target_id1) in LOCKED_STATUSES_FOR_PBS:
            continue

        existing = conn.execute(
            "SELECT status FROM values_by_pbs_daily WHERE kbk_id=%s AND id_uroven_1=%s",
            (kbk_id, target_id1),
        ).fetchone()
        if existing and (existing["status"] or "") == STATUS_APPROVED:
            continue

        set_values: Dict[str, Optional[float]] = {}
        for d in allowed_days:
            key = f"d{d}"
            val = row.get(key)
            set_values[key] = None if val is None else float(val)

        if not set_values:
            continue

        if existing:
            set_sql = ", ".join([f"{k}=%s" for k in set_values.keys()])
            conn.execute(
                f"UPDATE values_by_pbs_daily SET {set_sql}, status=%s, updated_at=%s WHERE kbk_id=%s AND id_uroven_1=%s",
                list(set_values.values()) + [STATUS_SAVED, now_msk_iso(), kbk_id, target_id1],
            )
        else:
            cols = ["kbk_id", "id_uroven_1"] + list(set_values.keys()) + ["status", "updated_at"]
            ph = ",".join(["%s"] * len(cols))
            conn.execute(
                f"INSERT INTO values_by_pbs_daily ({','.join(cols)}) VALUES ({ph})",
                [kbk_id, target_id1] + list(set_values.values()) + [STATUS_SAVED, now_msk_iso()],
            )
        updated += 1
        touched_pbs.add(target_id1)

    for pid in touched_pbs:
        _set_pbs_status_daily(conn, payload.data_sreza, pid, STATUS_SAVED)
        _log_status_change(conn, user, payload.data_sreza, "Сохранение прогноза по дням (3 ур.)", STATUS_SAVED, pid)

    conn.commit()
    conn.close()
    return {"ok": True, "updated": updated}

class AddDailyRowPayload(BaseModel):
    data_sreza: str
    kod_vedomstva: str
    vid_rashoda: str
    kod_meropriyatiya: str
    kod_istochnika: str
    summa_sbr: Optional[float] = 0.0


@app.post("/api/daily/add_row")
def daily_add_row(payload: AddDailyRowPayload, request: Request):
    user = require_user(request)
    if not (user_is_level3(user) or user_is_level2(user) or is_admin_user(user) or user_has_all_access(user)):
        raise HTTPException(status_code=403, detail="Доступ запрещён")

    data_sreza = to_code_str(payload.data_sreza)
    if period_month(data_sreza) is None:
        raise HTTPException(status_code=400, detail="Некорректный период среза")

    kod_ved = to_code_str(payload.kod_vedomstva)
    vid_r = to_code_str(payload.vid_rashoda)
    kod_mer = to_code_str(payload.kod_meropriyatiya)
    kod_ist = to_code_str(payload.kod_istochnika)

    if not kod_ved:
        raise HTTPException(status_code=400, detail="Укажите код ведомства")
    if len(vid_r) != 3 or not vid_r.isdigit():
        raise HTTPException(status_code=400, detail="Поле «ВР» должно содержать ровно 3 цифры")
    if len(kod_mer) != 10 or not kod_mer.isalnum():
        raise HTTPException(status_code=400, detail="Поле «Мероприятие» должно содержать ровно 10 символов (цифры и/или буквы)")
    if kod_ist not in ("001", "002"):
        raise HTTPException(status_code=400, detail="Код источника должен быть '001' или '002'")

    ved_list = user_vedomstva_list(user)
    if not (user_has_all_access(user) or is_admin_user(user)):
        if ved_list and kod_ved not in ved_list:
            raise HTTPException(status_code=403, detail=f"Ведомство '{kod_ved}' недоступно для вашей учётной записи")

    eff_id = fallback_id_uroven_1(user)
    conn = get_db()

    if eff_id and _get_pbs_status_daily(conn, data_sreza, eff_id) in LOCKED_STATUSES_FOR_PBS:
        conn.close()
        raise HTTPException(status_code=400, detail="Редактирование запрещено в текущем статусе")

    has_primary = conn.execute(
        "SELECT 1 FROM kbk_daily WHERE data_sreza=%s AND COALESCE(is_custom, 0) = 0 LIMIT 1",
        (data_sreza,),
    ).fetchone()
    if not has_primary:
        conn.close()
        raise HTTPException(
            status_code=400,
            detail="Невозможно добавить строку: за выбранный период ещё не загружены первичные данные СБР",
        )

    existing = conn.execute(
        """SELECT id FROM kbk_daily
           WHERE data_sreza=%s AND kod_vedomstva=%s AND vid_rashoda=%s
             AND kod_meropriyatiya=%s AND kod_istochnika=%s
           LIMIT 1""",
        (data_sreza, kod_ved, vid_r, kod_mer, kod_ist),
    ).fetchone()

    if existing:
        conn.close()
        raise HTTPException(status_code=400, detail="Строка с таким КБК уже существует в таблице за этот период")

    sbr_val = float(payload.summa_sbr) if payload.summa_sbr is not None else 0.0
    cur = conn.execute(
        """INSERT INTO kbk_daily (data_sreza, kod_vedomstva, vid_rashoda, kod_meropriyatiya, kod_istochnika, summa_sbr, is_custom)
           VALUES (%s, %s, %s, %s, %s, %s, 1)
           RETURNING id""",
        (data_sreza, kod_ved, vid_r, kod_mer, kod_ist, sbr_val),
    )

    new_row = cur.fetchone()
    new_id = new_row["id"] if new_row else None

    if new_id and eff_id:
        conn.execute(
            """INSERT INTO values_by_pbs_daily (kbk_id, id_uroven_1, status, updated_at)
               VALUES (%s, %s, %s, %s)
               ON CONFLICT (kbk_id, id_uroven_1) DO NOTHING""",
            (new_id, eff_id, STATUS_OPEN, now_msk_iso()),
        )

    _log_status_change(
        conn, user, data_sreza,
        f"Добавлена строка КБК по дням ({kod_ved}/{vid_r}/{kod_mer}/{kod_ist})",
        _get_pbs_status_daily(conn, data_sreza, eff_id) if eff_id else STATUS_OPEN,
        eff_id or kod_ved,
    )
    conn.commit()
    conn.close()
    return {"ok": True, "id": new_id}

class DeleteDailyRowPayload(BaseModel):
    data_sreza: str
    kbk_id: int


@app.post("/api/daily/delete_row")
def daily_delete_row(payload: DeleteDailyRowPayload, request: Request):
    user = require_user(request)
    if not (user_is_level3(user) or user_is_level2(user) or is_admin_user(user) or user_has_all_access(user)):
        raise HTTPException(status_code=403, detail="Доступ запрещён")

    data_sreza = to_code_str(payload.data_sreza)
    eff_id = fallback_id_uroven_1(user)
    conn = get_db()

    if eff_id and _get_pbs_status_daily(conn, data_sreza, eff_id) in LOCKED_STATUSES_FOR_PBS:
        conn.close()
        raise HTTPException(status_code=400, detail="Удаление запрещено в текущем статусе")

    row = conn.execute(
        """SELECT id, kod_vedomstva, vid_rashoda, kod_meropriyatiya, kod_istochnika, COALESCE(is_custom, 0) AS is_custom
           FROM kbk_daily WHERE id=%s AND data_sreza=%s""",
        (payload.kbk_id, data_sreza),
    ).fetchone()

    if not row:
        conn.close()
        raise HTTPException(status_code=404, detail="Строка не найдена")

    if int(row["is_custom"] or 0) != 1 and not is_admin_user(user):
        conn.close()
        raise HTTPException(status_code=403, detail="Можно удалять только строки, добавленные вручную")

    conn.execute("DELETE FROM values_by_pbs_daily WHERE kbk_id=%s", (payload.kbk_id,))
    conn.execute("DELETE FROM kbk_daily WHERE id=%s", (payload.kbk_id,))

    _log_status_change(
        conn, user, data_sreza,
        f"Удалена добавленная строка КБК по дням ({row['kod_vedomstva']}/{row['vid_rashoda']}/{row['kod_meropriyatiya']}/{row['kod_istochnika']})",
        _get_pbs_status_daily(conn, data_sreza, eff_id) if eff_id else STATUS_OPEN,
        eff_id or row["kod_vedomstva"],
    )
    conn.commit()
    conn.close()
    return {"ok": True}


# --- 3 УРОВЕНЬ: СТАТУСЫ ---
@app.post("/api/daily/request_edit")
def daily_request_edit(payload: EditRequestPayload, request: Request):
    user = require_user(request)
    if not user_is_level3(user):
        raise HTTPException(status_code=403, detail="Только для 3 уровня")
    eff_id = fallback_id_uroven_1(user)
    conn = get_db()
    cur = _get_pbs_status_daily(conn, payload.data_sreza, eff_id)
    if cur not in PBS_EDITABLE_FROM:
        conn.close()
        raise HTTPException(status_code=400, detail=f"Недоступно из статуса «{cur}»")
    _set_pbs_status_daily(conn, payload.data_sreza, eff_id, STATUS_EDITED)
    conn.execute(
        """UPDATE values_by_pbs_daily SET status=%s, updated_at=%s
           WHERE id_uroven_1=%s AND kbk_id IN (SELECT id FROM kbk_daily WHERE data_sreza=%s)""",
        (STATUS_EDITED, now_msk_iso(), eff_id, payload.data_sreza),
    )
    _log_status_change(conn, user, payload.data_sreza, "Запрос редактирования по дням (3 ур.)", STATUS_EDITED, eff_id)
    conn.commit()
    conn.close()
    return {"ok": True, "status": STATUS_EDITED}


@app.post("/api/daily/mark_ready")
def daily_mark_ready(payload: MarkReadyPayload, request: Request):
    user = require_user(request)
    if not user_is_level3(user):
        raise HTTPException(status_code=403, detail="Только для 3 уровня")
    eff_id = fallback_id_uroven_1(user)
    conn = get_db()
    cur = _get_pbs_status_daily(conn, payload.data_sreza, eff_id)
    if cur not in PBS_CHECK_FROM:
        conn.close()
        raise HTTPException(status_code=400, detail=f"Недоступно из статуса «{cur}»")
    _set_pbs_status_daily(conn, payload.data_sreza, eff_id, STATUS_CHECKING)
    conn.execute(
        """UPDATE values_by_pbs_daily SET status=%s, updated_at=%s
           WHERE id_uroven_1=%s AND kbk_id IN (SELECT id FROM kbk_daily WHERE data_sreza=%s)""",
        (STATUS_CHECKING, now_msk_iso(), eff_id, payload.data_sreza),
    )
    _log_status_change(conn, user, payload.data_sreza, "Отправка на проверку по дням (3 ур.)", STATUS_CHECKING, eff_id)
    conn.commit()
    conn.close()
    return {"ok": True, "status": STATUS_CHECKING}


# --- 2 УРОВЕНЬ: СВОД + РАЗБИВКА ПБС + ДЕЙСТВИЯ ---
@app.get("/user/daily/get_level2_data")
def daily_get_level2_data(request: Request, data_sreza: str = Query(...)):
    user = require_user(request)
    if not (user_is_level2(user) or is_admin_user(user) or user_has_all_access(user)):
        raise HTTPException(status_code=403, detail="Доступ запрещён")
    month = period_month(data_sreza)
    year = period_year(data_sreza)
    if month is None or year is None:
        raise HTTPException(status_code=400, detail="Некорректный data_sreza")

    _, days_in_month = calendar.monthrange(year, month)
    conn = get_db()
    locked_days = _get_daily_locked_days(conn, data_sreza)

    ved_list = user_vedomstva_list(user)
    is_global = user_has_all_access(user) or is_admin_user(user)

    params: List[Any] = [data_sreza]
    where_parts = ["k.data_sreza = %s"]
    if not is_global and ved_list:
        ph = ",".join(["%s"] * len(ved_list))
        where_parts.append(f"k.kod_vedomstva IN ({ph})")
        params.extend(ved_list)

    allowed_uids = _allowed_pbs_uids_for_l2(conn, user)
    uid_join_sql = ""
    uid_params: List[Any] = []
    if allowed_uids is not None:
        if allowed_uids:
            ph_u = ",".join(["%s"] * len(allowed_uids))
            uid_join_sql = f" AND v.id_uroven_1 IN ({ph_u})"
            uid_params.extend(allowed_uids)
        else:
            uid_join_sql = " AND 1=0"

    sum_cols = ", ".join([f"SUM(COALESCE(v.d{i}, 0)) AS sum_d{i}" for i in range(1, days_in_month + 1)])
    sql = f"""
        SELECT
            MIN(k.id) AS id, k.kod_vedomstva, k.vid_rashoda, k.kod_meropriyatiya, k.kod_istochnika,
            SUM(COALESCE(k.summa_sbr, 0)) AS summa_sbr,
            {sum_cols},
            MAX(v.status) AS max_status
        FROM kbk_daily k
        LEFT JOIN values_by_pbs_daily v ON v.kbk_id = k.id {uid_join_sql}
        WHERE {' AND '.join(where_parts)}
        GROUP BY k.kod_vedomstva, k.vid_rashoda, k.kod_meropriyatiya, k.kod_istochnika
        ORDER BY k.kod_vedomstva, k.vid_rashoda, k.kod_meropriyatiya, k.kod_istochnika
    """
    rows = conn.execute(sql, uid_params + params).fetchall()

    grbs_list = _grbs_list_from_users(conn)
    best_status = STATUS_OPEN
    best_prio = 0
    for g in grbs_list:
        gid = g["id_grbs"]
        if gid and (is_global or any(v in ved_list for v in g["ved_list"])):
            st = _get_grbs_status_daily(conn, data_sreza, gid)
            p = STATUS_PRIORITY.get(st, 0)
            if p > best_prio:
                best_prio = p
                best_status = st

    d_cols = ", ".join([f"v.d{i}" for i in range(1, days_in_month + 1)])
    pbs_where = list(where_parts)
    pbs_params = list(params)
    if allowed_uids is not None:
        if allowed_uids:
            ph_u = ",".join(["%s"] * len(allowed_uids))
            pbs_where.append(f"v.id_uroven_1 IN ({ph_u})")
            pbs_params.extend(allowed_uids)
        else:
            pbs_where.append("1=0")

    pbs_rows = conn.execute(
        f"""SELECT v.id_uroven_1, v.status, k.id AS kbk_id, k.kod_vedomstva, k.vid_rashoda,
                   k.kod_meropriyatiya, k.kod_istochnika, k.summa_sbr, {d_cols}
            FROM values_by_pbs_daily v
            INNER JOIN kbk_daily k ON k.id = v.kbk_id
            WHERE {' AND '.join(pbs_where)}
            ORDER BY v.id_uroven_1, k.kod_vedomstva, k.vid_rashoda""",
        pbs_params,
    ).fetchall()

    st_rows = conn.execute("SELECT id_uroven_1, status FROM pbs_status_daily WHERE data_sreza=%s", (data_sreza,)).fetchall()
    st_map = {r["id_uroven_1"]: r["status"] for r in st_rows if r["id_uroven_1"]}

    # Карта соответствия id_uroven_1 -> full_name из таблицы users
    cols = db_columns(conn, "users")
    has_fn = "full_name" in cols
    has_pu = "parent_user" in cols
    fn_col = "COALESCE(full_name, '') AS full_name" if has_fn else "'' AS full_name"
    pu_col = "COALESCE(parent_user, '') AS parent_user" if has_pu else "'' AS parent_user"
    all_u = conn.execute(f"SELECT username, {fn_col}, vedomstva, roles, id_uroven_1, {pu_col} FROM users").fetchall()

    uid_to_fullname: Dict[str, str] = {}
    for u in all_u:
        ud = dict(u)
        fn = to_code_str(ud["full_name"])
        if fn:
            u1 = _resolve_pbs_uid(ud)
            u2 = _resolve_uid(ud)
            if u1:
                uid_to_fullname[u1] = fn
            if u2:
                uid_to_fullname[u2] = fn

    cur_uname = to_code_str(user.get("username"))
    uid_to_rbs_label: Dict[str, str] = {}
    if allowed_uids is not None and has_pu:
        for sr in all_u:
            if to_code_str(sr["parent_user"]) == cur_uname and user_is_level2(dict(sr)):
                r_uname = to_code_str(sr["username"])
                r_label = f"Свод РБС: {sr['full_name'] or r_uname}"
                for tu in _get_subordinate_tree_users(conn, r_uname):
                    t_uid = _resolve_pbs_uid(tu)
                    if t_uid:
                        uid_to_rbs_label[t_uid] = r_label

    conn.close()

    svod_rows = []
    tot_sbr = 0.0
    tot_days = 0.0
    for r in rows:
        item = {
            "id": r["id"],
            "kod_vedomstva": r["kod_vedomstva"],
            "vid_rashoda": r["vid_rashoda"],
            "kod_meropriyatiya": r["kod_meropriyatiya"],
            "kod_istochnika": r["kod_istochnika"],
            "summa_sbr": float(r["summa_sbr"] or 0.0),
            "status": r["max_status"] or STATUS_OPEN,
        }
        row_sum = 0.0
        for i in range(1, days_in_month + 1):
            val = float(r[f"sum_d{i}"] or 0.0)
            item[f"d{i}"] = val
            row_sum += val
        item["total_days"] = row_sum
        item["ostatok"] = item["summa_sbr"] - row_sum
        tot_sbr += item["summa_sbr"]
        tot_days += row_sum
        svod_rows.append(item)

    groups_map: Dict[str, Dict[str, Any]] = {}
    for r in pbs_rows:
        raw_gid = r["id_uroven_1"] or ""
        gid = uid_to_rbs_label.get(raw_gid, raw_gid)
        if gid not in groups_map:
            fn_display = gid if raw_gid in uid_to_rbs_label else uid_to_fullname.get(raw_gid, "")
            groups_map[gid] = {
                "id_uroven_1": gid,
                "full_name": fn_display,
                "status": st_map.get(raw_gid, r["status"] or STATUS_OPEN),
                "rows": [],
            }
        prow = {
            "kod_vedomstva": r["kod_vedomstva"],
            "vid_rashoda": r["vid_rashoda"],
            "kod_meropriyatiya": r["kod_meropriyatiya"],
            "kod_istochnika": r["kod_istochnika"],
            "summa_sbr": float(r["summa_sbr"] or 0.0),
            "status": st_map.get(raw_gid, r["status"] or STATUS_OPEN),
        }
        s_row = 0.0
        for i in range(1, days_in_month + 1):
            v = r[f"d{i}"]
            prow[f"d{i}"] = v
            if v is not None:
                s_row += float(v)
        prow["total_days"] = s_row
        groups_map[gid]["rows"].append(prow)

    return {
        "rows": svod_rows,
        "groups": list(groups_map.values()),
        "days_in_month": days_in_month,
        "locked_days": locked_days,
        "grbs_status": best_status,
        "totals": {"sbr": tot_sbr, "total_days": tot_days, "ostatok": tot_sbr - tot_days},
    }


@app.post("/api/daily/form_svod")
def daily_form_svod(payload: FormSvodPayload, request: Request):
    user = require_user(request)
    if not (user_is_level2(user) or is_admin_user(user) or user_has_all_access(user)):
        raise HTTPException(status_code=403, detail="Доступ запрещён")
    conn = get_db()
    ved_list = user_vedomstva_list(user)
    is_global = user_has_all_access(user) or is_admin_user(user)
    updated = 0
    for g in _grbs_list_from_users(conn):
        gid = g["id_grbs"]
        if not gid or not (is_global or any(v in ved_list for v in g["ved_list"])):
            continue
        if _get_grbs_status_daily(conn, payload.data_sreza, gid) not in GRBS_FORM_FROM:
            continue
        _set_grbs_status_daily(conn, payload.data_sreza, gid, STATUS_FORMED_L2)
        _log_status_change(conn, user, payload.data_sreza, "Формирование свода по дням (2 ур.)", STATUS_FORMED_L2, gid)
        if g["ved_list"]:
            ph = ",".join(["%s"] * len(g["ved_list"]))
            conn.execute(
                f"""UPDATE values_by_pbs_daily SET status=%s, updated_at=%s
                    WHERE COALESCE(status,'') <> %s AND kbk_id IN (
                        SELECT id FROM kbk_daily WHERE data_sreza=%s AND kod_vedomstva IN ({ph})
                    )""",
                [STATUS_FORMED_L2, now_msk_iso(), STATUS_APPROVED, payload.data_sreza] + g["ved_list"],
            )
            conn.execute(
                "UPDATE pbs_status_daily SET status=%s, updated_at=%s WHERE data_sreza=%s AND status <> %s",
                (STATUS_FORMED_L2, now_msk_iso(), payload.data_sreza, STATUS_APPROVED),
            )
        updated += 1
    conn.commit()
    conn.close()
    return {"ok": True, "updated": updated}


@app.post("/api/daily/mark_ready_2")
def daily_mark_ready_2(payload: MarkReadyPayload, request: Request):
    user = require_user(request)
    if not (user_is_level2(user) or is_admin_user(user) or user_has_all_access(user)):
        raise HTTPException(status_code=403, detail="Доступ запрещён")
    conn = get_db()
    ved_list = user_vedomstva_list(user)
    is_global = user_has_all_access(user) or is_admin_user(user)
    updated = 0
    for g in _grbs_list_from_users(conn):
        gid = g["id_grbs"]
        if not gid or not (is_global or any(v in ved_list for v in g["ved_list"])):
            continue
        if _get_grbs_status_daily(conn, payload.data_sreza, gid) not in GRBS_READY_FROM:
            continue
        _set_grbs_status_daily(conn, payload.data_sreza, gid, STATUS_READY)
        _log_status_change(conn, user, payload.data_sreza, "Готов к проверке по дням (2 ур.)", STATUS_READY, gid)
        if g["ved_list"]:
            ph = ",".join(["%s"] * len(g["ved_list"]))
            conn.execute(
                f"""UPDATE values_by_pbs_daily SET status=%s, updated_at=%s
                    WHERE COALESCE(status,'') <> %s AND kbk_id IN (
                        SELECT id FROM kbk_daily WHERE data_sreza=%s AND kod_vedomstva IN ({ph})
                    )""",
                [STATUS_READY, now_msk_iso(), STATUS_APPROVED, payload.data_sreza] + g["ved_list"],
            )
            conn.execute(
                "UPDATE pbs_status_daily SET status=%s, updated_at=%s WHERE data_sreza=%s AND status <> %s",
                (STATUS_READY, now_msk_iso(), payload.data_sreza, STATUS_APPROVED),
            )
        updated += 1
    if updated > 0 and _all_grbs_ready_daily(conn, payload.data_sreza):
        _set_level1_status_daily(conn, payload.data_sreza, STATUS_READY)
    conn.commit()
    conn.close()
    return {"ok": True, "updated": updated}


@app.post("/api/daily/send_to_edit")
def daily_send_to_edit(payload: SendToEditPayload, request: Request):
    user = require_user(request)
    if not (user_is_level2(user) or is_admin_user(user) or user_has_all_access(user)):
        raise HTTPException(status_code=403, detail="Доступ запрещён")
    conn = get_db()
    ved_list = user_vedomstva_list(user)
    is_global = user_has_all_access(user) or is_admin_user(user)

    if payload.id_uroven_1:
        target_pbs = to_code_str(payload.id_uroven_1)
        _set_pbs_status_daily(conn, payload.data_sreza, target_pbs, STATUS_EDITED)
        conn.execute(
            """UPDATE values_by_pbs_daily SET status=%s, updated_at=%s
               WHERE id_uroven_1=%s AND kbk_id IN (SELECT id FROM kbk_daily WHERE data_sreza=%s)""",
            (STATUS_EDITED, now_msk_iso(), target_pbs, payload.data_sreza),
        )
        _log_status_change(conn, user, payload.data_sreza, "Возврат на редактирование по дням (2 ур.)", STATUS_EDITED, target_pbs)
        conn.commit()
        conn.close()
        return {"ok": True, "updated": 1}

    updated = 0
    for g in _grbs_list_from_users(conn):
        gid = g["id_grbs"]
        if not gid or not (is_global or any(v in ved_list for v in g["ved_list"])):
            continue
        _set_grbs_status_daily(conn, payload.data_sreza, gid, STATUS_EDITED)
        _log_status_change(conn, user, payload.data_sreza, "Возврат на редактирование по дням (2 ур.)", STATUS_EDITED, gid)
        if g["ved_list"]:
            ph = ",".join(["%s"] * len(g["ved_list"]))
            conn.execute(
                f"""UPDATE values_by_pbs_daily SET status=%s, updated_at=%s
                    WHERE COALESCE(status,'') <> %s AND kbk_id IN (
                        SELECT id FROM kbk_daily WHERE data_sreza=%s AND kod_vedomstva IN ({ph})
                    )""",
                [STATUS_EDITED, now_msk_iso(), STATUS_APPROVED, payload.data_sreza] + g["ved_list"],
            )
            conn.execute(
                "UPDATE pbs_status_daily SET status=%s, updated_at=%s WHERE data_sreza=%s AND status <> %s",
                (STATUS_EDITED, now_msk_iso(), payload.data_sreza, STATUS_APPROVED),
            )
        updated += 1
    conn.commit()
    conn.close()
    return {"ok": True, "updated": updated}
# --- 1 УРОВЕНЬ: СВОД + ДЕЙСТВИЯ ---
@app.get("/user/daily/get_level1_data")
def daily_get_level1_data(request: Request, data_sreza: str = Query(...)):
    user = require_user(request)
    if not (user_is_level1(user) or is_admin_user(user) or user_has_all_access(user)):
        raise HTTPException(status_code=403, detail="Доступ запрещён")
    month = period_month(data_sreza)
    year = period_year(data_sreza)
    if month is None or year is None:
        raise HTTPException(status_code=400, detail="Некорректный data_sreza")

    _, days_in_month = calendar.monthrange(year, month)
    conn = get_db()
    locked_days = _get_daily_locked_days(conn, data_sreza)
    l1_status = _get_level1_status_daily(conn, data_sreza)

    sum_cols = ", ".join([f"SUM(COALESCE(v.d{i}, 0)) AS sum_d{i}" for i in range(1, days_in_month + 1)])
    rows = conn.execute(
        f"""SELECT MIN(k.id) AS id, k.kod_vedomstva, k.vid_rashoda, k.kod_meropriyatiya, k.kod_istochnika,
                   SUM(COALESCE(k.summa_sbr, 0)) AS summa_sbr, {sum_cols}
            FROM kbk_daily k
            LEFT JOIN values_by_pbs_daily v ON v.kbk_id = k.id
            WHERE k.data_sreza = %s
            GROUP BY k.kod_vedomstva, k.vid_rashoda, k.kod_meropriyatiya, k.kod_istochnika
            ORDER BY k.kod_vedomstva, k.vid_rashoda, k.kod_meropriyatiya, k.kod_istochnika""",
        (data_sreza,),
    ).fetchall()

    grbs_list = _grbs_list_from_users(conn)
    st_rows = conn.execute("SELECT id_grbs, status FROM grbs_status_daily WHERE data_sreza=%s", (data_sreza,)).fetchall()
    st_map = {r["id_grbs"]: r["status"] for r in st_rows if r["id_grbs"]}

    groups_out = []
    for g in grbs_list:
        gid = g["id_grbs"]
        if not g["ved_list"]:
            continue
        ph = ",".join(["%s"] * len(g["ved_list"]))
        g_rows = conn.execute(
            f"""SELECT k.kod_vedomstva, k.vid_rashoda, k.kod_meropriyatiya, k.kod_istochnika,
                       SUM(COALESCE(k.summa_sbr, 0)) AS summa_sbr, {sum_cols}
                FROM kbk_daily k
                LEFT JOIN values_by_pbs_daily v ON v.kbk_id = k.id
                WHERE k.data_sreza = %s AND k.kod_vedomstva IN ({ph})
                GROUP BY k.kod_vedomstva, k.vid_rashoda, k.kod_meropriyatiya, k.kod_istochnika
                ORDER BY k.kod_vedomstva, k.vid_rashoda""",
            [data_sreza] + g["ved_list"],
        ).fetchall()
        prows = []
        for r in g_rows:
            pr = {
                "kod_vedomstva": r["kod_vedomstva"],
                "vid_rashoda": r["vid_rashoda"],
                "kod_meropriyatiya": r["kod_meropriyatiya"],
                "kod_istochnika": r["kod_istochnika"],
                "summa_sbr": float(r["summa_sbr"] or 0.0),
            }
            s_d = 0.0
            for i in range(1, days_in_month + 1):
                val = float(r[f"sum_d{i}"] or 0.0)
                pr[f"d{i}"] = val
                s_d += val
            pr["total_days"] = s_d
            prows.append(pr)
        groups_out.append({
            "id_grbs": gid,
            "full_name": g.get("full_name", ""),
            "username": g["username"],
            "vedomstva": g["vedomstva"],
            "status": st_map.get(gid, STATUS_OPEN),
            "rows": prows,
        })
    conn.close()

    svod_rows = []
    tot_sbr = 0.0
    tot_days = 0.0
    for r in rows:
        item = {
            "id": r["id"],
            "kod_vedomstva": r["kod_vedomstva"],
            "vid_rashoda": r["vid_rashoda"],
            "kod_meropriyatiya": r["kod_meropriyatiya"],
            "kod_istochnika": r["kod_istochnika"],
            "summa_sbr": float(r["summa_sbr"] or 0.0),
        }
        s_d = 0.0
        for i in range(1, days_in_month + 1):
            val = float(r[f"sum_d{i}"] or 0.0)
            item[f"d{i}"] = val
            s_d += val
        item["total_days"] = s_d
        item["ostatok"] = item["summa_sbr"] - s_d
        tot_sbr += item["summa_sbr"]
        tot_days += s_d
        svod_rows.append(item)

    return {
        "svod_rows": svod_rows,
        "groups": groups_out,
        "days_in_month": days_in_month,
        "locked_days": locked_days,
        "level1_status": l1_status,
        "totals": {"sbr": tot_sbr, "total_days": tot_days, "ostatok": tot_sbr - tot_days},
    }
@app.post("/api/daily/level1/form_svod")
def daily_l1_form_svod(payload: FormSvodPayload, request: Request):
    user = require_user(request)
    if not (user_is_level1(user) or is_admin_user(user) or user_has_all_access(user)):
        raise HTTPException(status_code=403, detail="Доступ запрещён")
    conn = get_db()
    if _get_level1_status_daily(conn, payload.data_sreza) == STATUS_APPROVED:
        conn.close()
        raise HTTPException(status_code=400, detail="Сначала отмените утверждение")
    _set_level1_status_daily(conn, payload.data_sreza, STATUS_FORMED_L1)
    for g in _grbs_list_from_users(conn):
        if g["id_grbs"]:
            _set_grbs_status_daily(conn, payload.data_sreza, g["id_grbs"], STATUS_FORMED_L1)
    _log_status_change(conn, user, payload.data_sreza, "Формирование свода консолидатором по дням (1 ур.)", STATUS_FORMED_L1, "level1")
    conn.commit()
    conn.close()
    return {"ok": True}


@app.post("/api/daily/level1/send_to_edit")
def daily_l1_send_to_edit(payload: Level1ActionPayload, request: Request):
    user = require_user(request)
    if not (user_is_level1(user) or is_admin_user(user) or user_has_all_access(user)):
        raise HTTPException(status_code=403, detail="Доступ запрещён")
    conn = get_db()
    if _get_level1_status_daily(conn, payload.data_sreza) == STATUS_APPROVED:
        conn.close()
        raise HTTPException(status_code=400, detail="Недоступно из статуса Утверждено")
    all_grbs = _grbs_list_from_users(conn)
    target = [g for g in all_grbs if g["id_grbs"] == to_code_str(payload.id_grbs)] if payload.id_grbs else all_grbs
    for g in target:
        gid = g["id_grbs"]
        if not gid:
            continue
        _set_grbs_status_daily(conn, payload.data_sreza, gid, STATUS_EDITED)
        if g["ved_list"]:
            ph = ",".join(["%s"] * len(g["ved_list"]))
            conn.execute(
                f"""UPDATE values_by_pbs_daily SET status=%s, updated_at=%s
                    WHERE COALESCE(status,'') <> %s AND kbk_id IN (
                        SELECT id FROM kbk_daily WHERE data_sreza=%s AND kod_vedomstva IN ({ph})
                    )""",
                [STATUS_EDITED, now_msk_iso(), STATUS_APPROVED, payload.data_sreza] + g["ved_list"],
            )
            conn.execute(
                "UPDATE pbs_status_daily SET status=%s, updated_at=%s WHERE data_sreza=%s AND status <> %s",
                (STATUS_EDITED, now_msk_iso(), payload.data_sreza, STATUS_APPROVED),
            )
    if not payload.id_grbs:
        _set_level1_status_daily(conn, payload.data_sreza, STATUS_EDITED)
    lbl = payload.id_grbs if payload.id_grbs else "Все ГРБС"
    _log_status_change(conn, user, payload.data_sreza, "Возврат на редактирование консолидатором по дням (1 ур.)", STATUS_EDITED, lbl)
    conn.commit()
    conn.close()
    return {"ok": True}


@app.post("/api/daily/level1/approve")
def daily_l1_approve(payload: FormSvodPayload, request: Request):
    user = require_user(request)
    if not (user_is_level1(user) or is_admin_user(user) or user_has_all_access(user)):
        raise HTTPException(status_code=403, detail="Доступ запрещён")
    conn = get_db()
    if _get_level1_status_daily(conn, payload.data_sreza) not in L1_APPROVE_FROM:
        conn.close()
        raise HTTPException(status_code=400, detail="Доступно только после формирования свода")
    conn.execute("UPDATE values_by_pbs_daily SET status=%s, updated_at=%s WHERE kbk_id IN (SELECT id FROM kbk_daily WHERE data_sreza=%s)", (STATUS_APPROVED, now_msk_iso(), payload.data_sreza))
    conn.execute("UPDATE pbs_status_daily SET status=%s, updated_at=%s WHERE data_sreza=%s", (STATUS_APPROVED, now_msk_iso(), payload.data_sreza))
    conn.execute("UPDATE grbs_status_daily SET status=%s, updated_at=%s WHERE data_sreza=%s", (STATUS_APPROVED, now_msk_iso(), payload.data_sreza))
    _set_level1_status_daily(conn, payload.data_sreza, STATUS_APPROVED)
    _log_status_change(conn, user, payload.data_sreza, "Утверждение свода по дням (1 ур.)", STATUS_APPROVED, "level1")
    conn.commit()
    conn.close()
    return {"ok": True}


@app.post("/api/daily/level1/cancel_approve")
def daily_l1_cancel_approve(payload: FormSvodPayload, request: Request):
    user = require_user(request)
    if not (user_is_level1(user) or is_admin_user(user) or user_has_all_access(user)):
        raise HTTPException(status_code=403, detail="Доступ запрещён")
    conn = get_db()
    if _get_level1_status_daily(conn, payload.data_sreza) not in L1_CANCEL_FROM:
        conn.close()
        raise HTTPException(status_code=400, detail="Свод не утверждён")
    conn.execute("UPDATE values_by_pbs_daily SET status=%s, updated_at=%s WHERE kbk_id IN (SELECT id FROM kbk_daily WHERE data_sreza=%s)", (STATUS_FORMED_L1, now_msk_iso(), payload.data_sreza))
    conn.execute("UPDATE pbs_status_daily SET status=%s, updated_at=%s WHERE data_sreza=%s", (STATUS_FORMED_L1, now_msk_iso(), payload.data_sreza))
    conn.execute("UPDATE grbs_status_daily SET status=%s, updated_at=%s WHERE data_sreza=%s", (STATUS_FORMED_L1, now_msk_iso(), payload.data_sreza))
    _set_level1_status_daily(conn, payload.data_sreza, STATUS_FORMED_L1)
    _log_status_change(conn, user, payload.data_sreza, "Отмена утверждения по дням (1 ур.)", STATUS_FORMED_L1, "level1")
    conn.commit()
    conn.close()
    return {"ok": True}

# =========================
# АДМИН: УПРАВЛЕНИЕ ПОЛЬЗОВАТЕЛЯМИ
# =========================
@app.get("/api/admin/users")
def api_admin_list_users(request: Request):
    user = require_user(request)
    if not is_admin_user(user):
        raise HTTPException(status_code=403, detail="Только для администратора")

    conn = get_db()
    cols = db_columns(conn, "users")
    has_full_name = "full_name" in cols
    has_parent = "parent_user" in cols
    fn_expr = "COALESCE(full_name, '') AS full_name" if has_full_name else "'' AS full_name"
    pu_expr = "COALESCE(parent_user, '') AS parent_user" if has_parent else "'' AS parent_user"

    rows = conn.execute(
        f"""SELECT username, {fn_expr}, vedomstva, roles, id_uroven_1, last_period, {pu_expr}
            FROM users ORDER BY username"""
    ).fetchall()
    conn.close()

    sessions_map = active_sessions_count_map()
    result = []
    for r in rows:
        uname = r["username"]
        result.append({
            "username": uname,
            "full_name": r["full_name"] or "",
            "vedomstva": r["vedomstva"] or "",
            "roles": r["roles"] or "",
            "id_uroven_1": r["id_uroven_1"] or "",
            "parent_user": r["parent_user"] or "",
            "last_period": r["last_period"] or "",
            "password_masked": "********",
            "active_sessions": sessions_map.get(uname, 0),
        })
    return {"users": result}

@app.post("/api/admin/users")
def api_admin_create_user(payload: AdminUserCreatePayload, request: Request):
    user = require_user(request)
    if not is_admin_user(user):
        raise HTTPException(status_code=403, detail="Только для администратора")

    username = to_code_str(payload.username)
    if not username:
        raise HTTPException(status_code=400, detail="Логин обязателен")
    password = to_code_str(payload.password)
    if not password:
        raise HTTPException(status_code=400, detail="Пароль обязателен")

    roles_str = _normalize_admin_roles(payload.roles)
    vedomstva = to_code_str(payload.vedomstva)
    full_name = to_code_str(payload.full_name)
    parent_user = to_code_str(payload.parent_user)
    id1 = to_code_str(payload.id_uroven_1)

    if id1 not in ("", "-", "grbs", "pbs"):
        raise HTTPException(
            status_code=400,
            detail="Полномочия (id_uroven_1) должны быть одним из: '-', 'grbs', 'pbs'",
        )
    if id1 == "-":
        id1 = ""

    conn = get_db()
    exists = conn.execute(
        "SELECT 1 FROM users WHERE username = %s", (username,)
    ).fetchone()
    if exists:
        conn.close()
        raise HTTPException(status_code=400, detail=f"Пользователь '{username}' уже существует")

    cols = db_columns(conn, "users")
    has_fn = "full_name" in cols
    has_pu = "parent_user" in cols

    insert_cols = ["username", "password", "vedomstva", "roles", "id_uroven_1"]
    insert_vals: List[Any] = [username, hash_password(password), vedomstva, roles_str, id1]

    if has_fn:
        insert_cols.append("full_name")
        insert_vals.append(full_name)
    if has_pu:
        insert_cols.append("parent_user")
        insert_vals.append(parent_user)

    placeholders = ", ".join(["%s"] * len(insert_cols))
    conn.execute(
        f"INSERT INTO users ({', '.join(insert_cols)}) VALUES ({placeholders})",
        insert_vals,
    )
    conn.commit()
    conn.close()
    return {"ok": True, "username": username, "roles": roles_str}


# =========================
# АДМИН: УПРАВЛЕНИЕ ПОЛЬЗОВАТЕЛЯМИ (Продолжение)
# =========================
@app.post("/api/admin/users/delete")
def api_admin_delete_user(payload: AdminUserDeletePayload, request: Request):
    user = require_user(request)
    if not is_admin_user(user):
        raise HTTPException(status_code=403, detail="Только для администратора")

    target = to_code_str(payload.username)
    if not target:
        raise HTTPException(status_code=400, detail="Логин обязателен")

    current_username = to_code_str(user.get("username"))
    if target == current_username:
        raise HTTPException(status_code=400, detail="Нельзя удалить самого себя")

    conn = get_db()
    exists = conn.execute(
        "SELECT 1 FROM users WHERE username = %s", (target,)
    ).fetchone()
    if not exists:
        conn.close()
        raise HTTPException(status_code=404, detail=f"Пользователь '{target}' не найден")

    conn.execute("DELETE FROM users WHERE username = %s", (target,))
    conn.commit()
    conn.close()
    return {"ok": True, "username": target}

@app.post("/api/admin/users/terminate_session")
def api_admin_terminate_session(payload: AdminUserDeletePayload, request: Request):
    user = require_user(request)
    if not is_admin_user(user):
        raise HTTPException(status_code=403, detail="Только для администратора")

    target = to_code_str(payload.username)
    if not target:
        raise HTTPException(status_code=400, detail="Логин обязателен")

    closed_count = delete_sessions_by_username(target)
    return {"ok": True, "username": target, "closed": closed_count}

@app.post("/api/admin/users/password")
def api_admin_change_password(payload: AdminUserPasswordPayload, request: Request):
    user = require_user(request)
    if not is_admin_user(user):
        raise HTTPException(status_code=403, detail="Только для администратора")

    target = to_code_str(payload.username)
    new_pwd = to_code_str(payload.password)
    if not target:
        raise HTTPException(status_code=400, detail="Логин обязателен")
    if not new_pwd:
        raise HTTPException(status_code=400, detail="Пароль обязателен")

    conn = get_db()
    exists = conn.execute(
        "SELECT 1 FROM users WHERE username = %s", (target,)
    ).fetchone()
    if not exists:
        conn.close()
        raise HTTPException(status_code=404, detail=f"Пользователь '{target}' не найден")

    conn.execute(
        "UPDATE users SET password = %s WHERE username = %s",
        (hash_password(new_pwd), target),
    )

    conn.commit()
    conn.close()
    return {"ok": True, "username": target}

class AdminUserUpdatePayload(BaseModel):
    username: str
    full_name: Optional[str] = ""
    vedomstva: Optional[str] = ""
    id_uroven_1: Optional[str] = ""
    parent_user: Optional[str] = ""
    roles: List[str] = []
    password: Optional[str] = None


@app.post("/api/admin/users/update")
def api_admin_update_user(payload: AdminUserUpdatePayload, request: Request):
    user = require_user(request)
    if not is_admin_user(user):
        raise HTTPException(status_code=403, detail="Только для администратора")

    target = to_code_str(payload.username)
    if not target:
        raise HTTPException(status_code=400, detail="Логин обязателен")

    conn = get_db()
    try:
        row = conn.execute(
            "SELECT username FROM users WHERE username = %s", (target,)
        ).fetchone()
        if not row:
            raise HTTPException(status_code=404, detail=f"Пользователь '{target}' не найден")

        roles_str = _normalize_admin_roles(payload.roles)
        vedomstva = to_code_str(payload.vedomstva)
        full_name = to_code_str(payload.full_name)
        parent_user = to_code_str(payload.parent_user)
        id1 = to_code_str(payload.id_uroven_1)

        if id1 not in ("", "-", "grbs", "pbs"):
            raise HTTPException(
                status_code=400,
                detail="Полномочия (id_uroven_1) должны быть одним из: '-', 'grbs', 'pbs'",
            )
        if id1 == "-":
            id1 = ""

        cols = db_columns(conn, "users")
        has_fn = "full_name" in cols
        has_pu = "parent_user" in cols
        new_pwd = to_code_str(payload.password) if payload.password is not None else ""
        change_pwd = bool(new_pwd)

        set_parts = ["vedomstva = %s", "roles = %s", "id_uroven_1 = %s"]
        params: List[Any] = [vedomstva, roles_str, id1]

        if change_pwd:
            set_parts.append("password = %s")
            params.append(hash_password(new_pwd))
        if has_fn:
            set_parts.append("full_name = %s")
            params.append(full_name)
        if has_pu:
            set_parts.append("parent_user = %s")
            params.append(parent_user)

        params.append(target)
        conn.execute(
            f"UPDATE users SET {', '.join(set_parts)} WHERE username = %s",
            params,
        )
        conn.commit()

        cur_uname = to_code_str(user.get("username"))
        if target == cur_uname:
            updated = conn.execute(
                """SELECT username, full_name, vedomstva, roles, id_uroven_1
                   FROM users WHERE username = %s""",
                (target,),
            ).fetchone()
            if updated:
                new_user = {
                    "username": updated["username"],
                    "full_name": (updated["full_name"] or "") if has_fn else "",
                    "vedomstva": updated["vedomstva"] or "",
                    "roles": updated["roles"] or "",
                    "id_uroven_1": updated["id_uroven_1"] or "",
                }
                sid = request.cookies.get(SESSION_COOKIE_NAME)
                if sid:
                    _load_sessions()
                    sess = _sessions_cache.get(sid)
                    if sess:
                        sess["user"] = new_user
                        _sessions_cache[sid] = sess
                        _save_sessions()

        return {"ok": True, "username": target, "roles": roles_str, "password_changed": change_pwd}
    except HTTPException:
        raise
    except Exception as e:
        conn.rollback()
        raise HTTPException(status_code=500, detail=f"Ошибка сервера: {type(e).__name__}: {e}")
    finally:
        conn.close()

@app.post("/api/admin/site_message")
def api_admin_set_site_message(payload: SiteMessagePayload, request: Request):
    user = require_user(request)
    if not is_admin_user(user):
        raise HTTPException(status_code=403, detail="Только для администратора")

    text = str(payload.text or "")
    if len(text) > 5000:
        raise HTTPException(status_code=400, detail="Слишком длинное сообщение (макс. 5000 символов)")

    color = str(payload.color or "").strip()
    if color:
        if not (color.startswith("#") and len(color) in (4, 7)):
            raise HTTPException(status_code=400, detail="Цвет должен быть в формате #RGB или #RRGGBB")
        hex_part = color[1:]
        if any(c not in "0123456789abcdefABCDEF" for c in hex_part):
            raise HTTPException(status_code=400, detail="Цвет должен содержать только hex-символы")

    try:
        font_size = int(payload.font_size or 0)
    except Exception:
        font_size = 0
    if font_size < 0:
        font_size = 0
    if font_size > 48:
        font_size = 48
    if 0 < font_size < 10:
        font_size = 10

    conn = get_db()
    try:
        _set_site_message(conn, text, color, font_size, to_code_str(user.get("username")))
        conn.commit()
        return {"ok": True, "text": text, "color": color, "font_size": font_size, "updated_at": now_iso()}
    except Exception as e:
        conn.rollback()
        raise HTTPException(status_code=500, detail=f"Ошибка сервера: {type(e).__name__}: {e}")
    finally:
        conn.close()

# =========================
# ВСТРОЕННЫЙ ЧАТ (1-на-1 по иерархии)
# =========================
class ChatSendPayload(BaseModel):
    recipient: str
    body: str


def _get_allowed_chat_contacts(conn, user: Dict[str, Any]) -> List[Dict[str, Any]]:
    me = to_code_str(user.get("username"))
    cols = db_columns(conn, "users")
    has_fn = "full_name" in cols
    has_pu = "parent_user" in cols
    fn_col = "COALESCE(full_name, '') AS full_name" if has_fn else "'' AS full_name"
    pu_col = "COALESCE(parent_user, '') AS parent_user" if has_pu else "'' AS parent_user"

    all_rows = conn.execute(
        f"SELECT username, {fn_col}, vedomstva, roles, id_uroven_1, {pu_col} FROM users ORDER BY full_name, username"
    ).fetchall()
    users_by_name = {to_code_str(r["username"]): dict(r) for r in all_rows}
    me_row = users_by_name.get(me)
    if not me_row:
        return []

    allowed_unames: set = set()
    me_veds = set(user_vedomstva_list(me_row))
    me_parent = to_code_str(me_row.get("parent_user"))

    if is_admin_user(me_row) or user_has_all_access(me_row):
        for uname in users_by_name:
            if uname != me:
                allowed_unames.add(uname)
    else:
        # Всегда добавляем админов для техподдержки
        for uname, u in users_by_name.items():
            if uname != me and is_admin_user(u):
                allowed_unames.add(uname)

        # 1. Если текущий пользователь — ПБС (или РБС, у которого есть вышестоящий parent_user)
        if user_is_level3(me_row):
            if me_parent and me_parent in users_by_name:
                # Видит своего непосредственного куратора (РБС или ГРБС)
                allowed_unames.add(me_parent)
            else:
                # Если parent_user не задан — видит ГРБС своего ведомства (без чужих РБС)
                for uname, u in users_by_name.items():
                    if uname == me:
                        continue
                    if user_is_level2(u) and not to_code_str(u.get("parent_user")):
                        u_veds = set(user_vedomstva_list(u))
                        if me_veds & u_veds:
                            allowed_unames.add(uname)

        # 2. Если текущий пользователь — РБС или ГРБС (level_2)
        if user_is_level2(me_row):
            if me_parent:
                # Это РБС: видит только своих прямых подчиненных (у кого parent_user == me) и своего ГРБС
                allowed_unames.add(me_parent)
                for uname, u in users_by_name.items():
                    if uname != me and to_code_str(u.get("parent_user")) == me:
                        allowed_unames.add(uname)
            else:
                # Это верхний ГРБС: видит всех подчиненных своего ведомства (и ПБС, и РБС) + Консолидаторов (level_1)
                has_hierarchy = any(
                    to_code_str(u.get("parent_user")) and (set(user_vedomstva_list(u)) & me_veds)
                    for u in users_by_name.values()
                )
                for uname, u in users_by_name.items():
                    if uname == me:
                        continue
                    if user_is_level1(u):
                        allowed_unames.add(uname)
                    elif has_hierarchy:
                        # Видит тех, кто подчинен напрямую ему (parent_user == me)
                        if to_code_str(u.get("parent_user")) == me:
                            allowed_unames.add(uname)
                    else:
                        # Стандартный режим без РБС: видит всех ПБС своего ведомства
                        if user_is_level3(u) and (set(user_vedomstva_list(u)) & me_veds):
                            allowed_unames.add(uname)

        # 3. Если текущий пользователь — Консолидатор (level_1)
        if user_is_level1(me_row):
            for uname, u in users_by_name.items():
                if uname == me:
                    continue
                if user_is_level2(u) and not to_code_str(u.get("parent_user")):
                    allowed_unames.add(uname)

    sessions_map = active_sessions_count_map()
    unread_rows = conn.execute(
        "SELECT sender, COUNT(*) AS cnt FROM chat_messages WHERE recipient = %s AND is_read = 0 GROUP BY sender",
        (me,),
    ).fetchall()
    unread_map = {to_code_str(r["sender"]): int(r["cnt"] or 0) for r in unread_rows}

    contacts = []
    for uname in allowed_unames:
        u = users_by_name.get(uname)
        if not u:
            continue
        display_name = to_code_str(u.get("full_name")) or uname
        role_hint = ""
        if is_admin_user(u):
            role_hint = "Администратор"
        elif user_is_level1(u):
            role_hint = "Консолидатор"
        elif user_is_level2(u) and to_code_str(u.get("parent_user")):
            role_hint = "РБС"
        elif user_is_level2(u):
            role_hint = "ГРБС"
        elif user_is_level3(u):
            role_hint = "ПБС"

        contacts.append({
            "username": uname,
            "full_name": display_name,
            "role_hint": role_hint,
            "online": sessions_map.get(uname, 0) > 0,
            "unread": unread_map.get(uname, 0),
        })

    # Сортируем: сначала с непрочитанными, потом онлайн, потом по наименованию
    contacts.sort(key=lambda c: (-c["unread"], not c["online"], c["full_name"].lower()))
    return contacts


@app.get("/api/chat/contacts")
def api_chat_contacts(request: Request):
    user = require_user(request)
    conn = get_db()
    try:
        contacts = _get_allowed_chat_contacts(conn, user)
        total_unread = sum(c["unread"] for c in contacts)
        online_count = sum(1 for c in contacts if c["online"])
        return {"contacts": contacts, "total_unread": total_unread, "online_count": online_count}
    finally:
        conn.close()


@app.get("/api/chat/messages")
def api_chat_messages(request: Request, peer: str = Query(...)):
    user = require_user(request)
    me = to_code_str(user.get("username"))
    peer_clean = to_code_str(peer)
    if not peer_clean:
        raise HTTPException(status_code=400, detail="Не указан собеседник")

    conn = get_db()
    try:
        allowed = {c["username"] for c in _get_allowed_chat_contacts(conn, user)}
        if peer_clean not in allowed:
            raise HTTPException(status_code=403, detail="Диалог с этим пользователем недоступен")

        conn.execute(
            "UPDATE chat_messages SET is_read = 1 WHERE sender = %s AND recipient = %s AND is_read = 0",
            (peer_clean, me),
        )
        conn.commit()

        rows = conn.execute(
            """SELECT id, sender, recipient, body, created_at, is_read
               FROM chat_messages
               WHERE (sender = %s AND recipient = %s) OR (sender = %s AND recipient = %s)
               ORDER BY id DESC LIMIT 100""",
            (me, peer_clean, peer_clean, me),
        ).fetchall()

        msgs = [
            {
                "id": r["id"],
                "sender": r["sender"],
                "is_mine": (r["sender"] == me),
                "body": r["body"],
                "created_at": r["created_at"],
                "is_read": int(r["is_read"] or 0),
            }
            for r in reversed(rows)
        ]
        return {"messages": msgs}
    finally:
        conn.close()


@app.post("/api/chat/send")
def api_chat_send(payload: ChatSendPayload, request: Request):
    user = require_user(request)
    me = to_code_str(user.get("username"))
    recipient = to_code_str(payload.recipient)
    body = str(payload.body or "").strip()

    if not recipient:
        raise HTTPException(status_code=400, detail="Выберите получателя")
    if not body:
        raise HTTPException(status_code=400, detail="Введите текст сообщения")
    if len(body) > 2000:
        raise HTTPException(status_code=400, detail="Сообщение слишком длинное (макс. 2000 символов)")

    conn = get_db()
    try:
        allowed = {c["username"] for c in _get_allowed_chat_contacts(conn, user)}
        if recipient not in allowed:
            raise HTTPException(status_code=403, detail="Отправка этому пользователю запрещена")

        ts = now_msk_iso()
        conn.execute(
            """INSERT INTO chat_messages (sender, recipient, body, created_at, is_read)
               VALUES (%s, %s, %s, %s, 0)""",
            (me, recipient, body, ts),
        )
        conn.commit()
        return {"ok": True, "created_at": ts}
    finally:
        conn.close()

# =========================
# GET /lk — личный кабинет
# =========================
@app.get("/lk", response_class=HTMLResponse)
def lk_page(request: Request):
    user = get_current_user(request)
    if not user:
        return RedirectResponse(url="/login")

    username = user.get("username", "")
    full_name = user.get("full_name", "")
    roles_raw = user.get("roles", "")
    ved_raw = user.get("vedomstva", "")
    is_admin = is_admin_user(user)
    is_l3 = user_is_level3(user)
    is_l2 = user_is_level2(user)
    is_l1 = user_is_level1(user)
    all_access = user_has_all_access(user)

    if is_l3 and not is_l2 and not is_l1 and not all_access:
        default_mode = "l3"
    elif is_l1 or (all_access and not is_l2):
        default_mode = "l1"
    elif is_l2 or all_access:
        default_mode = "l2"
    else:
        default_mode = "l3"

    html = """<!DOCTYPE html>
<html lang="ru">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>ИС Прогноз — Личный кабинет</title>
<style>
  * { box-sizing: border-box; }
  body { font-family: system-ui, -apple-system, Segoe UI, Roboto, sans-serif; margin:0; background:#f0f2f5; color:#2d3436; font-size:13px; }
  
  /* ===== МОНОЛИТНЫЙ ВЕРХНИЙ БЛОК ===== */
  .top-panel {
    position: sticky;
    top: 0;
    z-index: 100;
    background: #f0f2f5; /* Цвет фона как у body, чтобы не было просветов */
    box-shadow: 0 4px 12px rgba(0,0,0,0.1); /* Тень для отрыва от контента */
  }

  header { background:#6c5ce7; color:#fff; padding:12px 20px; display:flex; align-items:center; justify-content:space-between; }
  header h1 { font-size:16px; margin:0; }
  header .user-info { font-size:13px; opacity:.95; }
  header button { background:rgba(255,255,255,.2); color:#fff; border:none; padding:7px 12px; border-radius:6px; cursor:pointer; font-size:12px; margin-left:10px; }
  header button:hover { background:rgba(255,255,255,.3); }
  
  .toolbar { background:#fff; padding:12px 20px; display:flex; flex-wrap:wrap; gap:12px; align-items:center; border-bottom:1px solid #e6e9ec; }
  .toolbar label { font-size:12px; color:#636e72; }
  .toolbar select { padding:6px 10px; border:1px solid #dfe6e9; border-radius:6px; font-size:13px; }
  .toolbar .preview { font-size:12px; color:#6c5ce7; font-weight:600; }
  
  .mode-switch { background:#fff; padding:12px 20px; display:flex; gap:10px; align-items:center; border-bottom:1px solid #e6e9ec; flex-wrap:wrap; }
  .mode-switch-label { font-size:13px; color:#636e72; font-weight:600; margin-right:6px; }
  .mode-btn { padding:9px 16px; border:2px solid #dfe6e9; background:#fff; border-radius:8px; cursor:pointer; font-size:13px; font-weight:600; color:#636e72; transition:all .15s; }
  .mode-btn:hover { border-color:#a29bfe; color:#6c5ce7; }
  .mode-btn.active { background:#6c5ce7; border-color:#6c5ce7; color:#fff; }
  .submode-switch { background:#f8f9fb; padding:8px 20px; display:flex; gap:8px; align-items:center; border-bottom:1px solid #e6e9ec; flex-wrap:wrap; }
  .submode-btn { padding:6px 14px; border:1px solid #dfe6e9; background:#fff; border-radius:6px; cursor:pointer; font-size:12px; font-weight:600; color:#636e72; transition:all .15s; }
  .submode-btn:hover { border-color:#a29bfe; color:#6c5ce7; }
  .submode-btn.active { background:#6c5ce7; border-color:#6c5ce7; color:#fff; }
  
  .tabs { display:flex; gap:0; background:#fff; padding:0 20px; border-bottom:1px solid #e6e9ec; }
  .tab { padding:12px 18px; cursor:pointer; font-size:13px; color:#636e72; border-bottom:3px solid transparent; }
  .tab.active { color:#6c5ce7; border-bottom-color:#6c5ce7; font-weight:600; }
  
  .content { padding:20px; }
  .top-panel > *:last-child {
    border-bottom: 1px solid #e6e9ec; /* Оставляем только одну нижнюю границу */
  }
  .panel { background:#fff; border-radius:10px; padding:16px; box-shadow:0 2px 8px rgba(0,0,0,.05); margin-bottom:20px; }
  .panel h3 { margin:0 0 12px; font-size:14px; color:#2d3436; }
  .panel-head { display:flex; align-items:center; justify-content:space-between; gap:10px; margin-bottom:12px; }
  .panel-head h3 { margin:0; }
  .panel-title-org { font-size:13px; color:#6c5ce7; font-weight:600; }

  .modal-backdrop { display:none; position:fixed; inset:0; background:rgba(0,0,0,.45); z-index:9999; align-items:center; justify-content:center; }
  .modal-backdrop.open { display:flex; }
  .modal { background:#fff; border-radius:10px; padding:20px 24px; width:100%; max-width:440px; box-shadow:0 10px 30px rgba(0,0,0,.2); }
  .modal h4 { margin:0 0 14px; font-size:15px; color:#2d3436; }
  .modal-actions { display:flex; justify-content:flex-end; gap:8px; margin-top:16px; }

  /* ========================================= */
  /* ТАБЛИЦА: ШАПКА, КБК, РЕСАЙЗЕР            */
  /* ========================================= */

  /* Контейнер таблицы (важно для sticky) */
  .table-wrap { 
    max-height: 65vh; 
    overflow: auto; 
    -webkit-overflow-scrolling: touch; 
    position: relative; 
    z-index: 1; 
  }
  
  /* Сама таблица */
  table.data { 
    min-width: 1100px; 
    border-collapse: separate; 
    border-spacing: 0; 
    position: relative; 
    table-layout: fixed; 
    width: max-content; 
  }

  /* Базовые стили ячеек */
  table.data th, table.data td { 
    padding: 6px 8px; 
    border-bottom: 1px solid #f0f2f5; 
    text-align: center; 
    white-space: nowrap; 
    background: #fff; 
    box-sizing: border-box; 
  }
  
  /* 1. ШАПКА ТАБЛИЦЫ (Фиксируется по вертикали ВНУТРИ контейнера) */
  table.data thead th { 
    background: #f8f9fb; 
    color: #636e72; 
    font-weight: 600; 
    height: 44px;
    vertical-align: middle;
    border-top: 1px solid #f0f2f5;
    border-bottom: 1px solid #e6e9ec;
    position: sticky; 
    top: 0; 
    z-index: 10; 
  }

  /* Обертка для текста в шапке (для работы ресайзера) */
  table.data thead th .th-inner {
    display: block;
    width: 100%;
    height: 100%;
    position: relative;
  }

  /* 2. ФИКСИРОВАННЫЕ КОЛОНКИ КБК В ШАПКЕ (Фиксируются влево и вверх) */
  table.data thead th.kbk-col { 
    position: sticky; 
    left: 0; 
    top: 0; /* Дублируем top для надежности */
    z-index: 20; /* Самый высокий приоритет (перекрывает всё) */
    background: #eef0f7; 
  }

  /* 3. ФИКСИРОВАННЫЕ КОЛОНКИ КБК В ТЕЛЕ (Фиксируются только влево) */
  table.data tbody td.kbk-col { 
    position: sticky; 
    left: 0; 
    z-index: 5; /* Ниже шапки, но выше обычных данных */
    background: #fff; 
  }

  /* 4. Тень после последней КБК колонки */
  table.data th.kbk-col-last, table.data td.kbk-col-last { 
    box-shadow: 4px 0 6px -2px rgba(0,0,0,.15); 
    border-right: 1px solid #cfd6dc; 
  }

  /* Убираем боковые отступы у зафиксированных колонок */
  table.data th.kbk-col, table.data td.kbk-col { 
    padding-left: 4px; 
    padding-right: 4px; 
  }

  /* Наведение на строку (включая КБК) */
  table.data tr:hover td { background: #fafbff; }
  table.data tr:hover td.kbk-col { background: #fafbff; }

  /* Месячные колонки */
  table.data th.month-col, table.data td.month-col { min-width: 120px; }
  
  /* Ячейки */
  table.data td.left { text-align:left; }
  table.data td.num { text-align:right; }
  td.locked { color:#b2bec3; }
  input.cell { width:100%; padding:4px 6px; border:1px solid #dfe6e9; border-radius:4px; font-size:12px; text-align:right; box-sizing: border-box; }
  input.cell:focus { border-color:#6c5ce7; outline:none; }
  input.cell:disabled { background:#f8f9fb; color:#b2bec3; cursor:not-allowed; }

  /* ========================================= */
  /* РЕСАЙЗЕР СТОЛБЦОВ                         */
  /* ========================================= */
  .col-resizer { 
    position: absolute; 
    top: 0; 
    right: -4px; 
    width: 8px; 
    height: 100%; 
    cursor: col-resize; 
    z-index: 50; 
    user-select: none; 
  }
  .col-resizer:hover { 
    background: rgba(108,92,231,.3); 
  }

  /* ===== ОСТАЛЬНЫЕ ЭЛЕМЕНТЫ ===== */
  .btn { padding:8px 14px; border:none; border-radius:6px; cursor:pointer; font-size:12px; font-weight:600; }
  .btn-primary { background:#6c5ce7; color:#fff; }
  .btn-primary:hover { background:#5a4bd1; }
  .btn-secondary { background:#dfe6e9; color:#2d3436; }
  .btn-secondary:hover { background:#cfd6da; }
  .btn-success { background:#00b894; color:#fff; }
  .btn-success:hover { background:#009e7f; }
  .btn-warning { background:#fdcb6e; color:#2d3436; }
  .btn-warning:hover { background:#f0b94f; }
  .btn-danger { background:#d63031; color:#fff; }
  .btn-danger:hover { background:#b02829; }
  .btn:disabled { opacity:.5; cursor:not-allowed; }
  .btn-row { display:flex; gap:10px; margin-bottom:12px; flex-wrap:wrap; align-items:center; }
  
  .badge { display:inline-block; padding:3px 8px; border-radius:12px; font-size:11px; font-weight:600; white-space:nowrap; }
  .badge-open { background:#dfe6e9; color:#636e72; }
  .badge-saved { background:#74b9ff; color:#fff; }
  .badge-check { background:#ffeaa7; color:#b8860b; }
  .badge-ready { background:#55efc4; color:#00795c; }
  .badge-formed2 { background:#6c5ce7; color:#fff; }
  .badge-formed1 { background:#a29bfe; color:#fff; }
  .badge-edited { background:#fab1a0; color:#6d3434; }
  .badge-approved { background:#00b894; color:#fff; }
  
  .sbr-ok { background:#0984e3; color:#fff; padding:2px 8px; border-radius:10px; font-size:11px; font-weight:600; }
  .sbr-equal { background:#00b894; color:#fff; padding:2px 8px; border-radius:10px; font-size:11px; font-weight:600; }
  .sbr-excess { background:#d63031; color:#fff; padding:2px 8px; border-radius:10px; font-size:11px; font-weight:600; }
  
   .totals-block { padding:12px; background:#f8f9fb; border-radius:8px; display:flex; gap:28px; flex-wrap:wrap; font-size:13px; margin-bottom:12px; }
  .totals-block b { color:#2d3436; }
  
  /* Блок поиска */
  .search-block { display:flex; gap:8px; align-items:center; flex-wrap:wrap; padding:10px 12px; background:#f8f9fb; border-radius:8px; margin-bottom:12px; }
  .search-label { font-size:12px; color:#636e72; font-weight:600; margin-right:4px; }
  .search-hint { font-size:12px; color:#6c5ce7; margin-left:4px; }

  /* ===== НОВЫЙ БЛОК: ГРУППА ПОИСКА ===== */
  
  /* Контейнер для группировки */
  .search-group {
    display: flex;
    align-items: stretch;
    border: 1px solid #dfe6e9;
    border-radius: 6px;
    overflow: hidden;
    background: #fff;
    transition: border-color 0.15s;
  }
  
  .search-group:focus-within {
    border-color: #6c5ce7;
  }

  /* Общие стили для внутренних элементов */
  .search-group .search-input,
  .search-group .search-cond {
    border: none !important;
    outline: none !important;
    border-radius: 0 !important;
    height: 30px;
    font-size: 12px;
  }

  /* Стили для выпадающего списка (теперь с текстом) */
  .search-cond {
    padding: 0 6px;
    color: #636e72;
    background: #f8f9fb;
    cursor: pointer;
    border-right: 1px solid #dfe6e9 !important;
    width: 100px; /* Жестко задаем ширину, чтобы текст не обрезался */
    text-align: left;
  }
  
  .search-cond:hover, .search-cond:focus {
    background: #eef0f7;
  }

  /* Инпут внутри группы */
  .search-group .search-input {
    width: 130px; /* Чуть шире, так как селект занимает много места */
    padding: 0 8px;
    color: #2d3436;
  }
  
  .pbs-group { margin-bottom:8px; border:1px solid #e6e9ec; border-radius:8px; overflow:hidden; }
  .pbs-group-header { padding:10px 14px; background:#f8f9fb; cursor:pointer; display:flex; align-items:center; gap:12px; font-size:13px; }
  .pbs-group-header:hover { background:#f0f2f5; }
  .pbs-group-header .arrow { font-size:11px; color:#b2bec3; transition:transform .2s; }
  .pbs-group-header.open .arrow { transform:rotate(90deg); }
  .pbs-group-header .spacer { flex:1; }
  .pbs-group-body { padding:0 8px 8px; }
  
  .admin-panel { border-top:3px solid #6c5ce7; }
  .admin-panel .row { display:flex; gap:10px; align-items:center; margin-bottom:10px; flex-wrap:wrap; }
  .msg { margin-top:10px; margin-bottom:10px; font-size:12px; }
  .msg.ok { color:#00b894; }
  .msg.err { color:#d63031; }
  .hidden { display:none !important; }
  .btn-small { padding:4px 10px; font-size:11px; }
  
  .form-grid { display:grid; grid-template-columns: 200px 1fr; gap:8px 12px; align-items:center; max-width:720px; }
  .form-grid label { font-size:12px; color:#636e72; }
  .form-grid input[type=text], .form-grid input[type=password], .form-grid select { padding:7px 10px; border:1px solid #dfe6e9; border-radius:6px; font-size:13px; width:100%; }
  .roles-box { display:flex; gap:14px; flex-wrap:wrap; padding:6px 0; }
  .roles-box label { display:flex; align-items:center; gap:6px; font-size:12px; color:#2d3436; cursor:pointer; }
  
  .dropdown { position: relative; display: inline-block; }
  .dropdown-menu {
    display: none; position: absolute; right: 0; top: 100%; margin-top: 4px;
    background: #fff; border: 1px solid #dfe6e9; border-radius: 6px;
    box-shadow: 0 4px 16px rgba(0,0,0,.08); min-width: 200px; z-index: 100;
  }
  .dropdown-menu.show { display: block; }
  .dropdown-menu button {
    display: block; width: 100%; text-align: left; padding: 10px 14px;
    border: none; background: none; font-size: 13px; color: #2d3436; cursor: pointer;
  }
  .dropdown-menu button:hover { background: #f0f2f5; }
  
  .credit {
    position: fixed;
    right: 16px;
    bottom: 12px;
    font-size: 11px;
    color: #636e72;
    text-align: right;
    line-height: 1.4;
    opacity: 0.85;
    pointer-events: none;
  }

  /* ===== Мобильная и планшетная адаптация ===== */
  body { overflow-x: hidden; }

  @media (max-width: 1024px) {
    .content { padding: 14px; }
    .panel { padding: 12px; }
  }

  @media (max-width: 768px) {
    .top-panel {
      position: static;
      box-shadow: none;
    }
    .toolbar, .mode-switch, .tabs { position: static; }

    header { padding: 10px 12px; flex-wrap: wrap; gap: 6px; }
    header h1 { font-size: 14px; }
    header .user-info { font-size: 11px; width: 100%; order: 3; }
    header button { margin-left: 0; }

    .toolbar { padding: 10px 12px; gap: 8px; }
    .toolbar select { flex: 1 1 45%; min-width: 0; }

    .mode-switch { padding: 10px 12px; gap: 8px; }
    .mode-switch-label { width: 100%; margin-bottom: 4px; }
    .mode-btn { flex: 1 1 45%; font-size: 12px; padding: 8px 10px; }

    .tabs { overflow-x: auto; white-space: nowrap; padding: 0 8px; -webkit-overflow-scrolling: touch; }
    .tab { padding: 10px 12px; font-size: 12px; flex: 0 0 auto; }

    .content { padding: 12px; }
    .panel { padding: 12px; border-radius: 8px; }
    .panel h3 { font-size: 13px; }
    .panel-head { flex-wrap: wrap; gap: 8px; }
    .panel-title-org { width: 100%; }

    .btn { padding: 10px 14px; font-size: 13px; }
    .btn-small { padding: 8px 10px; font-size: 12px; }
    .btn-row { gap: 8px; }

    .totals-block { gap: 12px; font-size: 12px; padding: 10px; }
    .totals-block > div { flex: 1 1 45%; }

    .search-block { padding: 8px; gap: 6px; }
    .search-label { width: 100%; margin-bottom: 4px; }
    .search-input { flex: 1 1 45%; width: auto; min-width: 0; font-size: 13px; padding: 8px 10px; }

    .pbs-group-header { padding: 8px 10px; flex-wrap: wrap; gap: 6px; font-size: 12px; }
    .pbs-group-header .spacer { flex-basis: 100%; }
    .pbs-group-header .btn-small { margin-top: 4px; }

    .form-grid { grid-template-columns: 1fr; max-width: 100%; }
    .form-grid label { margin-top: 8px; }
    .roles-box { gap: 10px; }

    table.data { min-width: 900px; }
    table.data th.kbk-col,
    table.data td.kbk-col {
      font-size: 11px;
      padding: 4px 3px;
      overflow: hidden;
      text-overflow: ellipsis;
    }
    input.cell { width: 110px; font-size: 16px; padding: 6px 8px; }

    .dropdown-menu { min-width: 160px; }

    .chat-window {
      top: 60px;
      right: 8px;
      left: 8px;
      width: auto !important;
      height: 75vh !important;
    }
    .chat-contacts {
      width: 115px;
    }
    .chat-emoji-popover {
      left: 10px;
      width: calc(100% - 20px);
    }
  }


  @media (max-width: 480px) {
    .mode-btn { flex: 1 1 100%; }
    .totals-block > div { flex: 1 1 100%; }
    .search-input { flex: 1 1 100%; }
    .table-wrap { 
      max-height: 65vh; 
      overflow: auto; 
      position: relative;
      -webkit-overflow-scrolling: touch; 
      z-index: 1; 
    }
    .credit { position: static; margin-top: 16px; text-align: center; }
  }

  .modal-overlay {
    position: fixed; inset: 0; background: rgba(0,0,0,.35);
    display: flex; align-items: center; justify-content: center;
    z-index: 500; padding: 16px;
  }
  .modal-overlay.hidden { display: none !important; }
  .modal-card {
    background: #fff; border-radius: 12px; padding: 20px;
    width: 100%; max-width: 520px;
    box-shadow: 0 8px 32px rgba(0,0,0,.18);
    max-height: 90vh; overflow-y: auto;
  }


  /* ===== ВСТРОЕННЫЙ ЧАТ (ICQ STYLE) ===== */
  .chat-trigger-btn {
    margin-left: auto;
    display: inline-flex;
    align-items: center;
    gap: 7px;
    padding: 6px 12px;
    background: #f8f9fb;
    border: 1px solid #dfe6e9;
    border-radius: 8px;
    cursor: pointer;
    font-size: 13px;
    font-weight: 600;
    color: #2d3436;
    transition: all .15s;
  }
  .chat-trigger-btn:hover { border-color: #6c5ce7; color: #6c5ce7; background: #fafbff; }
  .chat-unread-badge {
    background: #d63031;
    color: #fff;
    border-radius: 10px;
    padding: 1px 7px;
    font-size: 11px;
    font-weight: 700;
    animation: chatPulse 1.4s infinite;
  }
  @keyframes chatPulse {
    0%, 100% { transform: scale(1); }
    50% { transform: scale(1.12); }
  }
  .chat-window {
    position: fixed;
    top: 108px;
    right: 20px;
    width: 680px;
    height: 460px;
    min-width: 360px;
    min-height: 280px;
    max-width: calc(100vw - 24px);
    max-height: calc(100vh - 120px);
    background: #fff;
    border: 1px solid #dfe6e9;
    border-radius: 12px;
    box-shadow: 0 12px 36px rgba(0,0,0,.18);
    z-index: 1500;
    display: flex;
    flex-direction: column;
    overflow: hidden;
  }
  .chat-resizer-left {
    position: absolute;
    top: 0;
    left: 0;
    width: 6px;
    height: 100%;
    cursor: ew-resize;
    z-index: 10;
  }
  .chat-resizer-bottom {
    position: absolute;
    bottom: 0;
    left: 0;
    width: 100%;
    height: 6px;
    cursor: ns-resize;
    z-index: 10;
  }
  .chat-resizer-corner {
    position: absolute;
    bottom: 0;
    left: 0;
    width: 14px;
    height: 14px;
    cursor: nesw-resize;
    z-index: 20;
  }
  .chat-resizer-corner::after {
    content: "";
    position: absolute;
    left: 4px;
    bottom: 4px;
    width: 6px;
    height: 6px;
    border-left: 2px solid #b2bec3;
    border-bottom: 2px solid #b2bec3;
    opacity: 0.7;
  }
  .chat-win-header {
    background: #6c5ce7;
    color: #fff;
    padding: 10px 14px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    font-weight: 600;
    font-size: 13px;
  }
  .chat-win-close {
    background: rgba(255,255,255,.2);
    border: none;
    color: #fff;
    border-radius: 6px;
    padding: 3px 9px;
    cursor: pointer;
    font-size: 13px;
  }
  .chat-win-close:hover { background: rgba(255,255,255,.35); }
  .chat-win-body {
    flex: 1;
    display: flex;
    min-height: 0;
  }
  .chat-contacts {
    width: 250px;
    flex: 0 0 auto;
    background: #f8f9fb;
    overflow-y: auto;
    display: flex;
    flex-direction: column;
  }
  .chat-splitter {
    width: 5px;
    cursor: col-resize;
    background: #e6e9ec;
    flex: 0 0 5px;
    transition: background .15s;
    position: relative;
    z-index: 15;
  }
  .chat-splitter:hover,
  .chat-splitter.dragging {
    background: #6c5ce7;
  }
  .chat-contact-item {
    padding: 9px 11px;
    border-bottom: 1px solid #eef0f4;
    cursor: pointer;
    display: flex;
    align-items: center;
    gap: 8px;
    transition: background .12s;
  }
  .chat-contact-item:hover { background: #eef0f7; }
  .chat-contact-item.active { background: #e5e1ff; }
  .chat-status-dot {
    width: 9px;
    height: 9px;
    border-radius: 50%;
    flex-shrink: 0;
    background: #b2bec3;
  }
  .chat-status-dot.online { background: #00b894; box-shadow: 0 0 0 2px rgba(0,184,148,.2); }
  .chat-contact-info { flex: 1; min-width: 0; }
  .chat-contact-name {
    font-size: 12px;
    font-weight: 600;
    color: #2d3436;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
  }
  .chat-contact-role { font-size: 10px; color: #636e72; }
  .chat-dialog {
    flex: 1;
    display: flex;
    flex-direction: column;
    min-width: 0;
    background: #fff;
  }
  .chat-dialog-head {
    padding: 8px 12px;
    border-bottom: 1px solid #e6e9ec;
    font-size: 12px;
    font-weight: 600;
    color: #2d3436;
    background: #fafbff;
  }
  .chat-messages-list {
    flex: 1;
    padding: 12px;
    overflow-y: auto;
    display: flex;
    flex-direction: column;
    gap: 8px;
    background: #f4f6f9;
  }
  .chat-msg {
    max-width: 78%;
    padding: 7px 10px;
    border-radius: 10px;
    font-size: 12px;
    line-height: 1.4;
    word-wrap: break-word;
    white-space: pre-wrap;
    display: flex;
    flex-direction: row;
    align-items: flex-end;
    gap: 8px;
  }
  .chat-msg.in {
    align-self: flex-start;
    background: #fff;
    border: 1px solid #e6e9ec;
    color: #2d3436;
  }
  .chat-msg.out {
    align-self: flex-end;
    background: #6c5ce7;
    color: #fff;
  }
  .chat-msg-time {
    font-size: 10px;
    opacity: .72;
    white-space: nowrap;
    flex-shrink: 0;
  }
  .chat-input-bar {
    padding: 8px 10px;
    border-top: 1px solid #e6e9ec;
    display: flex;
    gap: 8px;
    background: #fff;
  }
  .chat-input-bar input {
    flex: 1;
    padding: 7px 10px;
    border: 1px solid #dfe6e9;
    border-radius: 6px;
    font-size: 12px;
    outline: none;
  }
  .chat-input-bar input:focus { border-color: #6c5ce7; }

  /* ===== СМАЙЛИКИ И АНИМАЦИИ В ЧАТЕ (ICQ STYLE) ===== */
  .chat-emoji-btn {
    background: #f8f9fb;
    border: 1px solid #dfe6e9;
    border-radius: 6px;
    padding: 0 9px;
    font-size: 16px;
    cursor: pointer;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    transition: all .15s;
  }
  .chat-emoji-btn:hover:not(:disabled) { border-color: #6c5ce7; background: #eef0f7; }
  .chat-emoji-btn:disabled { opacity: .5; cursor: not-allowed; }

  .chat-emoji-popover {
    position: absolute;
    bottom: 48px;
    left: 258px;
    width: 280px;
    background: #fff;
    border: 1px solid #dfe6e9;
    border-radius: 10px;
    box-shadow: 0 8px 24px rgba(0,0,0,.15);
    padding: 8px;
    z-index: 50;
  }
  .chat-emoji-section-title {
    font-size: 10px;
    font-weight: 700;
    color: #636e72;
    text-transform: uppercase;
    margin: 4px 2px 6px;
  }
  .chat-emoji-grid {
    display: grid;
    grid-template-columns: repeat(8, 1fr);
    gap: 4px;
    margin-bottom: 6px;
  }
  .chat-emoji-item {
    width: 28px;
    height: 28px;
    border: none;
    background: transparent;
    border-radius: 6px;
    font-size: 17px;
    cursor: pointer;
    display: flex;
    align-items: center;
    justify-content: center;
    padding: 0;
  }
  .chat-emoji-item:hover { background: #eef0f7; transform: scale(1.15); }

  .emo-anim {
    display: inline-block;
    font-size: 18px;
    line-height: 1;
    vertical-align: middle;
  }
  .emo-bounce { animation: emoBounce 0.9s infinite ease-in-out; }
  .emo-pulse  { animation: emoPulse 0.85s infinite ease-in-out; }
  .emo-swing  { animation: emoSwing 1.1s infinite ease-in-out; transform-origin: top center; }
  .emo-spin   { animation: emoSpin 2.4s infinite linear; }
  .emo-blink  { animation: emoBlink 1.2s infinite ease-in-out; }

  @keyframes emoBounce {
    0%, 100% { transform: translateY(0); }
    50%      { transform: translateY(-4px); }
  }
  @keyframes emoPulse {
    0%, 100% { transform: scale(1); }
    50%      { transform: scale(1.25); }
  }
  @keyframes emoSwing {
    0%, 100% { transform: rotate(0deg); }
    25%      { transform: rotate(16deg); }
    75%      { transform: rotate(-16deg); }
  }
  @keyframes emoSpin {
    0%   { transform: rotate(0deg); }
    100% { transform: rotate(360deg); }
  }
  @keyframes emoBlink {
    0%, 100% { opacity: 1; filter: brightness(1.1); }
    50%      { opacity: 0.45; filter: brightness(0.85); }
  }

  .emo-svg {
    display: inline-flex;
    align-items: center;
    justify-content: center;
    vertical-align: middle;
    width: 24px;
    height: 24px;
  }
  .emo-wall-head   { animation: emoWallBang 0.75s infinite ease-in; }
  .emo-scream-head { animation: emoScreamShake 0.18s infinite linear; }
  .emo-sos-badge   { animation: emoSosFlash 0.6s infinite steps(2, start); }
  .emo-dizzy-head  { animation: emoDizzyWobble 1.8s infinite ease-in-out; transform-origin: center; }

  @keyframes emoWallBang {
    0%, 100% { transform: translateX(0) rotate(0deg); }
    45%      { transform: translateX(-3px) rotate(-8deg); }
    75%      { transform: translateX(4px) rotate(12deg); }
  }
  @keyframes emoScreamShake {
    0%, 100% { transform: translate(0, 0); }
    25%      { transform: translate(-1px, 1px); }
    50%      { transform: translate(1px, -1px); }
    75%      { transform: translate(-1px, -1px); }
  }
  @keyframes emoSosFlash {
    0%   { opacity: 1; }
    50%  { opacity: 0.15; }
  }
  @keyframes emoDizzyWobble {
    0%, 100% { transform: rotate(-6deg); }
    50%      { transform: rotate(6deg); }
  }

  /* ===== АДАПТАЦИЯ ТАБЛИЦ И ДВУХЭКРАННЫЙ ЧАТ НА МОБИЛЬНЫХ ===== */
  .chat-back-btn {
    display: none;
    background: rgba(255,255,255,.2);
    border: none;
    color: #fff;
    border-radius: 6px;
    padding: 4px 10px;
    cursor: pointer;
    font-size: 12px;
    font-weight: 600;
    margin-right: 8px;
  }

  @media (max-width: 768px) {
    table.data {
      min-width: 720px !important;
    }
    table.data th.kbk-col,
    table.data td.kbk-col {
      font-size: 10px !important;
      padding: 4px 2px !important;
      overflow: hidden !important;
      text-overflow: ellipsis !important;
      white-space: nowrap !important;
    }
    table.data th.month-col,
    table.data td.month-col {
      min-width: 96px !important;
      font-size: 12px !important;
      padding: 4px 4px !important;
    }
    input.cell {
      width: 88px !important;
      font-size: 15px !important;
      padding: 5px 6px !important;
    }

    /* Полноэкранный чат в стиле мессенджеров */
    .chat-window {
      position: fixed !important;
      inset: 0 !important;
      top: 0 !important;
      left: 0 !important;
      right: 0 !important;
      bottom: 0 !important;
      width: 100vw !important;
      height: 100dvh !important;
      max-width: 100vw !important;
      max-height: 100dvh !important;
      border-radius: 0 !important;
      border: none !important;
      z-index: 9999 !important;
    }
    .chat-resizer-left,
    .chat-resizer-bottom,
    .chat-resizer-corner,
    .chat-splitter {
      display: none !important;
    }
    /* По умолчанию на телефоне показываем только список контактов на всю ширину */
    .chat-contacts {
      width: 100% !important;
      max-width: 100% !important;
      border-right: none !important;
    }
    .chat-dialog {
      display: none !important;
      width: 100% !important;
    }
    /* Когда выбран собеседник (.mobile-in-dialog) — прячем список и открываем диалог на весь экран */
    .chat-window.mobile-in-dialog .chat-contacts {
      display: none !important;
    }
    .chat-window.mobile-in-dialog .chat-dialog {
      display: flex !important;
    }
    .chat-window.mobile-in-dialog .chat-back-btn {
      display: inline-block !important;
    }
    .chat-emoji-popover {
      left: 8px !important;
      right: 8px !important;
      bottom: 54px !important;
      width: auto !important;
    }
    .chat-input-bar input {
      font-size: 16px !important;
    }
  }

</style>
</head>
<body>
<div class="top-panel">
  <header>
    <h1>ИС Прогноз</h1>
    <div>
      <span class="user-info">__FULL_NAME__ (__USERNAME__) [__ROLES__] Вед: __VED__</span>
      <button onclick="logout()">Выйти</button>
    </div>
  </header>

  <div class="toolbar">
    <label>Период среза:</label>
    <select id="selMonth">
      <option value="1">Январь</option>
      <option value="2">Февраль</option>
      <option value="3">Март</option>
      <option value="4">Апрель</option>
      <option value="5">Май</option>
      <option value="6">Июнь</option>
      <option value="7">Июль</option>
      <option value="8">Август</option>
      <option value="9">Сентябрь</option>
      <option value="10">Октябрь</option>
      <option value="11">Ноябрь</option>
      <option value="12">Декабрь</option>
    </select>
    <select id="selYear">
      <option value="2026">2026</option>
      <option value="2027">2027</option>
      <option value="2028">2028</option>
      <option value="2029">2029</option>
      <option value="2030">2030</option>
    </select>
    <span class="preview" id="srezPreview"></span>
    <button class="btn btn-secondary" onclick="reloadCurrent()">Обновить</button>
    <button type="button" class="chat-trigger-btn" id="chatTriggerBtn" onclick="toggleChatWindow()" title="Открыть чат">
      <span style="font-size:15px;">✉️</span>
      <span>Чат</span>
      <span style="font-size:11px; color:#00b894;" id="chatOnlineLabel"></span>
      <span class="chat-unread-badge hidden" id="chatUnreadBadge">0</span>
    </button>
  </div>

  <div class="mode-switch" id="modeSwitch">
    <label class="mode-switch-label">Режим:</label>
    <button class="mode-btn active" data-mode="forecast" onclick="switchWorkMode('forecast')">Прогноз кассового плана по расходам</button>
    <button class="mode-btn" data-mode="estimate" onclick="switchWorkMode('estimate')">Оценка исполнения по расходам</button>
  </div>

  <div class="submode-switch" id="forecastSubSwitch">
    <label class="mode-switch-label" style="font-size:12px;">Детализация прогноза:</label>
    <button class="submode-btn active" data-submode="monthly" onclick="switchForecastSubmode('monthly')">По месяцам</button>
    <button class="submode-btn" data-submode="daily" onclick="switchForecastSubmode('daily')">По дням</button>
  </div>

  <div class="tabs" id="tabs"></div>
</div> <!-- КОНЕЦ top-panel -->

<div class="content">
  <div id="panel-mode-forecast">
    <!-- ==================== ПОДВКЛАДКА: ПО МЕСЯЦАМ ==================== -->
    <div id="forecast-sub-monthly">
      <div id="panel-l3" class="hidden">
        <div class="panel">
          <div class="panel-head">
            <h3>Ввод прогноза (3 уровень) <span class="panel-title-org" id="l3OrgName"></span></h3>
            <span id="pbsStatusBadgeL3"></span>
          </div>
          <div class="btn-row">
            <button class="btn btn-primary" id="btnSaveL3" onclick="saveForecasts3()">Сохранить</button>
            <button class="btn btn-warning" id="btnCheckL3" onclick="markChecking3()">На проверку</button>
            <button class="btn btn-secondary" id="btnEditL3" onclick="requestEdit3()">На редактирование</button>
            <button class="btn btn-secondary" id="btnPrefillL3" onclick="prefillFromPrevPeriod()">Загрузить данные прошлого периода</button>
          </div>
          <div class="msg" id="msgL3"></div>
          <div class="search-block" id="searchBlockL3">
            <label class="search-label">Поиск по КБК:</label>
            
            <div class="search-group">
              <select class="search-cond" id="condVedL3">
                <option value="eq">Совпадает</option>
                <option value="con">Содержит</option>
                <option value="start">Начинается</option>
                <option value="end">Заканчивается</option>
              </select>
              <input class="search-input" id="fltVedL3" type="text" placeholder="Ведомство" oninput="applyL3Filter()">
            </div>

            <div class="search-group">
              <select class="search-cond" id="condVrL3">
                <option value="eq">Совпадает</option>
                <option value="con">Содержит</option>
                <option value="start">Начинается</option>
                <option value="end">Заканчивается</option>
              </select>
              <input class="search-input" id="fltVrL3" type="text" placeholder="ВР" oninput="applyL3Filter()">
            </div>

            <div class="search-group">
              <select class="search-cond" id="condMerL3">
                <option value="eq">Совпадает</option>
                <option value="con">Содержит</option>
                <option value="start">Начинается</option>
                <option value="end">Заканчивается</option>
              </select>
              <input class="search-input" id="fltMerL3" type="text" placeholder="Мероприятие" oninput="applyL3Filter()">
            </div>

            <div class="search-group">
              <select class="search-cond" id="condIstL3">
                <option value="eq">Совпадает</option>
                <option value="con">Содержит</option>
                <option value="start">Начинается</option>
                <option value="end">Заканчивается</option>
              </select>
              <input class="search-input" id="fltIstL3" type="text" placeholder="Источник" oninput="applyL3Filter()">
            </div>
            
            <button class="btn btn-secondary btn-small" onclick="clearL3Filter()">Сбросить</button>
            <span class="search-hint" id="fltHintL3"></span>
          </div>
          <div class="table-wrap">
            <table class="data" id="tableL3">
              <thead></thead>
              <tbody></tbody>
            </table>
          </div>
        </div>
      </div>
      <div id="panel-l2" class="hidden">
        <div class="panel">
          <div class="panel-head">
            <h3>Свод ГРБС (РБС)</h3>
            <span id="grbsStatusBadge"></span>
            <div class="dropdown" id="printDropdownL2">
              <button class="btn btn-primary" onclick="togglePrintMenu(event, 'printMenuL2')">Печать ▾</button>
              <div class="dropdown-menu" id="printMenuL2">
                <button onclick="printSvod('full')">По КБК</button>
                <button onclick="printSvod('short')">Сокращённая</button>
              </div>
            </div>
          </div>
          <div class="btn-row">
            <button class="btn btn-primary" id="btnFormSvod" onclick="formSvod()">Сформировать свод</button>
            <button class="btn btn-success" id="btnMarkReady2" onclick="markReady2()">Готов к проверке</button>
            <button class="btn btn-secondary" id="btnSendAllToEdit" onclick="sendToEditAll()">На редактирование</button>
            <button class="btn btn-secondary" onclick="loadRows2()">Обновить свод</button>
          </div>
          <div class="msg" id="msgL2"></div>
          <div class="totals-block" id="totalsL2"></div>
          <div class="search-block" id="searchBlockL2">
            <label class="search-label">Поиск по КБК:</label>
            
            <div class="search-group">
              <select class="search-cond" id="condVedL2">
                <option value="eq">Совпадает</option>
                <option value="con">Содержит</option>
                <option value="start">Начинается</option>
                <option value="end">Заканчивается</option>
              </select>
              <input class="search-input" id="fltVed" type="text" placeholder="Ведомство" oninput="applyL2Filter()">
            </div>

            <div class="search-group">
              <select class="search-cond" id="condVrL2">
                <option value="eq">Совпадает</option>
                <option value="con">Содержит</option>
                <option value="start">Начинается</option>
                <option value="end">Заканчивается</option>
              </select>
              <input class="search-input" id="fltVr" type="text" placeholder="ВР" oninput="applyL2Filter()">
            </div>

            <div class="search-group">
              <select class="search-cond" id="condMerL2">
                <option value="eq">Совпадает</option>
                <option value="con">Содержит</option>
                <option value="start">Начинается</option>
                <option value="end">Заканчивается</option>
              </select>
              <input class="search-input" id="fltMer" type="text" placeholder="Мероприятие" oninput="applyL2Filter()">
            </div>

            <div class="search-group">
              <select class="search-cond" id="condIstL2">
                <option value="eq">Совпадает</option>
                <option value="con">Содержит</option>
                <option value="start">Начинается</option>
                <option value="end">Заканчивается</option>
              </select>
              <input class="search-input" id="fltIst" type="text" placeholder="Источник" oninput="applyL2Filter()">
            </div>
            
            <button class="btn btn-secondary btn-small" onclick="clearL2Filter()">Сбросить</button>
            <span class="search-hint" id="fltHintL2"></span>
          </div>
          <div class="table-wrap">
            <table class="data" id="tableL2">
              <thead></thead>
              <tbody></tbody>
            </table>
          </div>
        </div>

        <div class="panel">
          <h3>Прогнозы ПБС (3 уровень)</h3>
          <div id="pbsGroups"></div>
        </div>
      </div>
      <div id="panel-l1" class="hidden">
        <div class="panel">
          <div class="panel-head">
            <h3>Свод ГРБС (Уровень 1)</h3>
            <span id="level1StatusBadge"></span>
            <div style="display:flex; gap:8px; align-items:center;">
              <div class="dropdown hidden" id="archiveDropdownL1">
                <button class="btn btn-success" onclick="togglePrintMenu(event, 'archiveMenuL1')">В архив ▾</button>
                <div class="dropdown-menu" id="archiveMenuL1">
                  <button onclick="saveSvodToArchive('full')">По КБК</button>
                  <button onclick="saveSvodToArchive('short')">Сокращённая</button>
                </div>
              </div>
              <div class="dropdown" id="printDropdownL1">
                <button class="btn btn-primary" onclick="togglePrintMenu(event, 'printMenuL1')">Печать ▾</button>
                <div class="dropdown-menu" id="printMenuL1">
                  <button onclick="printSvod('full')">По КБК</button>
                  <button onclick="printSvod('short')">Сокращённая</button>
                </div>
              </div>
            </div>
          </div>
          <div class="btn-row">
            <button class="btn btn-primary" id="btnL1FormSvod" onclick="level1FormSvod()">Сформировать свод</button>
            <button class="btn btn-secondary" id="btnL1SendAllToEdit" onclick="level1SendToEditAll()">На редактирование</button>
            <button class="btn btn-success" id="btnL1Approve" onclick="level1Approve()">Утвердить</button>
            <button class="btn btn-warning" id="btnL1CancelApprove" onclick="level1CancelApprove()">Отменить утверждение</button>
            <button class="btn btn-secondary" onclick="loadLevel1()">Обновить</button>
          </div>
          <div class="msg" id="msgL1"></div>
        
          <div class="totals-block" id="totalsL1"></div>
        
          <div class="search-block" id="searchBlockL1">
            <label class="search-label">Поиск по КБК:</label>
          
            <div class="search-group">
              <select class="search-cond" id="condVedL1">
                <option value="eq">Совпадает</option>
                <option value="con">Содержит</option>
                <option value="start">Начинается</option>
                <option value="end">Заканчивается</option>
              </select>
              <input class="search-input" id="fltVedL1" type="text" placeholder="Ведомство" oninput="applyL1Filter()">
            </div>

            <div class="search-group">
              <select class="search-cond" id="condVrL1">
                <option value="eq">Совпадает</option>
                <option value="con">Содержит</option>
                <option value="start">Начинается</option>
                <option value="end">Заканчивается</option>
              </select>
              <input class="search-input" id="fltVrL1" type="text" placeholder="ВР" oninput="applyL1Filter()">
            </div>

            <div class="search-group">
              <select class="search-cond" id="condMerL1">
                <option value="eq">Совпадает</option>
                <option value="con">Содержит</option>
                <option value="start">Начинается</option>
                <option value="end">Заканчивается</option>
              </select>
              <input class="search-input" id="fltMerL1" type="text" placeholder="Мероприятие" oninput="applyL1Filter()">
            </div>

            <div class="search-group">
              <select class="search-cond" id="condIstL1">
                <option value="eq">Совпадает</option>
                <option value="con">Содержит</option>
                <option value="start">Начинается</option>
                <option value="end">Заканчивается</option>
              </select>
              <input class="search-input" id="fltIstL1" type="text" placeholder="Источник" oninput="applyL1Filter()">
            </div>
          
            <button class="btn btn-secondary btn-small" onclick="clearL1Filter()">Сбросить</button>
            <span class="search-hint" id="fltHintL1"></span>
          </div>
        
          <div class="table-wrap">
            <table class="data" id="tableL1">
              <thead></thead>
              <tbody></tbody>
            </table>
          </div>
        </div>

        <div class="panel">
          <h3>ГРБС (2 уровень)</h3>
          <div id="grbsGroups"></div>
        </div>
      </div>
    </div><!-- /forecast-sub-monthly -->

    <!-- ==================== ПОДВКЛАДКА: ПО ДНЯМ ==================== -->
    <div id="forecast-sub-daily" class="hidden">
      <!-- 3 УРОВЕНЬ (ПО ДНЯМ) -->
      <div id="daily-panel-l3" class="hidden">
        <div class="panel">
          <div class="panel-head">
            <h3>Ввод прогноза по дням (3 уровень) <span class="panel-title-org" id="dailyL3OrgName"></span></h3>
            <span id="dailyPbsStatusBadge"></span>
          </div>
          <div class="btn-row">
            <button class="btn btn-primary" id="btnDailySaveL3" onclick="dailySaveForecasts3()">Сохранить</button>
            <button class="btn btn-warning" id="btnDailyCheckL3" onclick="dailyMarkChecking3()">На проверку</button>
            <button class="btn btn-secondary" id="btnDailyEditL3" onclick="dailyRequestEdit3()">На редактирование</button>
            <button class="btn btn-success" id="btnDailyAddRow" onclick="openAddDailyRowModal()">+ Добавить строку</button>
          </div>
          <div class="msg" id="msgDailyL3"></div>
          <div class="search-block">
            <label class="search-label">Поиск по КБК:</label>
            <div class="search-group">
              <select class="search-cond" id="dCondVedL3"><option value="eq">Совпадает</option><option value="con">Содержит</option><option value="start">Начинается</option><option value="end">Заканчивается</option></select>
              <input class="search-input" id="dFltVedL3" type="text" placeholder="Ведомство" oninput="applyDailyL3Filter()">
            </div>
            <div class="search-group">
              <select class="search-cond" id="dCondVrL3"><option value="eq">Совпадает</option><option value="con">Содержит</option><option value="start">Начинается</option><option value="end">Заканчивается</option></select>
              <input class="search-input" id="dFltVrL3" type="text" placeholder="ВР" oninput="applyDailyL3Filter()">
            </div>
            <div class="search-group">
              <select class="search-cond" id="dCondMerL3"><option value="eq">Совпадает</option><option value="con">Содержит</option><option value="start">Начинается</option><option value="end">Заканчивается</option></select>
              <input class="search-input" id="dFltMerL3" type="text" placeholder="Мероприятие" oninput="applyDailyL3Filter()">
            </div>
            <div class="search-group">
              <select class="search-cond" id="dCondIstL3"><option value="eq">Совпадает</option><option value="con">Содержит</option><option value="start">Начинается</option><option value="end">Заканчивается</option></select>
              <input class="search-input" id="dFltIstL3" type="text" placeholder="Источник" oninput="applyDailyL3Filter()">
            </div>
            <button class="btn btn-secondary btn-small" onclick="clearDailyL3Filter()">Сбросить</button>
            <span class="search-hint" id="dFltHintL3"></span>
          </div>
          <div class="table-wrap">
            <table class="data" id="tableDailyL3">
              <thead></thead>
              <tbody></tbody>
            </table>
          </div>
        </div>
      </div>
      <!-- 2 УРОВЕНЬ (ПО ДНЯМ) -->
      <div id="daily-panel-l2" class="hidden">
        <div class="panel">
          <div class="panel-head">
            <h3>Свод ГРБС (РБС) (По дням)</h3>
            <span id="dailyGrbsStatusBadge"></span>
            <button class="btn btn-primary" onclick="printDailySvod()">Печать (по КБК)</button>
          </div>
          <div class="btn-row">
            <button class="btn btn-primary" id="btnDailyFormSvod" onclick="dailyFormSvod()">Сформировать свод</button>
            <button class="btn btn-success" id="btnDailyMarkReady2" onclick="dailyMarkReady2()">Готов к проверке</button>
            <button class="btn btn-secondary" id="btnDailySendAllToEdit" onclick="dailySendToEditAll()">На редактирование</button>
            <button class="btn btn-secondary" onclick="loadDailyLevel2()">Обновить свод</button>
          </div>
          <div class="msg" id="msgDailyL2"></div>
          <div class="totals-block" id="dailyTotalsL2"></div>
          <div class="search-block">
            <label class="search-label">Поиск по КБК:</label>
            <div class="search-group">
              <select class="search-cond" id="dCondVedL2"><option value="eq">Совпадает</option><option value="con">Содержит</option><option value="start">Начинается</option><option value="end">Заканчивается</option></select>
              <input class="search-input" id="dFltVedL2" type="text" placeholder="Ведомство" oninput="applyDailyL2Filter()">
            </div>
            <div class="search-group">
              <select class="search-cond" id="dCondVrL2"><option value="eq">Совпадает</option><option value="con">Содержит</option><option value="start">Начинается</option><option value="end">Заканчивается</option></select>
              <input class="search-input" id="dFltVrL2" type="text" placeholder="ВР" oninput="applyDailyL2Filter()">
            </div>
            <div class="search-group">
              <select class="search-cond" id="dCondMerL2"><option value="eq">Совпадает</option><option value="con">Содержит</option><option value="start">Начинается</option><option value="end">Заканчивается</option></select>
              <input class="search-input" id="dFltMerL2" type="text" placeholder="Мероприятие" oninput="applyDailyL2Filter()">
            </div>
            <div class="search-group">
              <select class="search-cond" id="dCondIstL2"><option value="eq">Совпадает</option><option value="con">Содержит</option><option value="start">Начинается</option><option value="end">Заканчивается</option></select>
              <input class="search-input" id="dFltIstL2" type="text" placeholder="Источник" oninput="applyDailyL2Filter()">
            </div>
            <button class="btn btn-secondary btn-small" onclick="clearDailyL2Filter()">Сбросить</button>
            <span class="search-hint" id="dFltHintL2"></span>
          </div>
          <div class="table-wrap">
            <table class="data" id="tableDailyL2">
              <thead></thead>
              <tbody></tbody>
            </table>
          </div>
        </div>
        <div class="panel">
          <h3>Прогнозы ПБС по дням (3 уровень)</h3>
          <div id="dailyPbsGroups"></div>
        </div>
      </div>
      <!-- 1 УРОВЕНЬ (ПО ДНЯМ) -->
      <div id="daily-panel-l1" class="hidden">
        <div class="panel">
          <div class="panel-head">
            <h3>Свод ГРБС — Консолидатор (По дням)</h3>
            <span id="dailyLevel1StatusBadge"></span>
            <div style="display:flex; gap:8px; align-items:center;">
              <button class="btn btn-success hidden" id="btnDailyArchiveL1" onclick="saveSvodToArchive('daily')">В архив (по КБК)</button>
              <button class="btn btn-primary" onclick="printDailySvod()">Печать (по КБК)</button>
            </div>
          </div>
          <div class="btn-row">
            <button class="btn btn-primary" id="btnDailyL1FormSvod" onclick="dailyL1FormSvod()">Сформировать свод</button>
            <button class="btn btn-secondary" id="btnDailyL1SendAllToEdit" onclick="dailyL1SendToEditAll()">На редактирование</button>
            <button class="btn btn-success" id="btnDailyL1Approve" onclick="dailyL1Approve()">Утвердить</button>
            <button class="btn btn-warning" id="btnDailyL1CancelApprove" onclick="dailyL1CancelApprove()">Отменить утверждение</button>
            <button class="btn btn-secondary" onclick="loadDailyLevel1()">Обновить</button>
          </div>
          <div class="msg" id="msgDailyL1"></div>
          <div class="totals-block" id="dailyTotalsL1"></div>
          <div class="search-block">
            <label class="search-label">Поиск по КБК:</label>
            <div class="search-group">
              <select class="search-cond" id="dCondVedL1"><option value="eq">Совпадает</option><option value="con">Содержит</option><option value="start">Начинается</option><option value="end">Заканчивается</option></select>
              <input class="search-input" id="dFltVedL1" type="text" placeholder="Ведомство" oninput="applyDailyL2Filter()">
            </div>
            <div class="search-group">
              <select class="search-cond" id="dCondVrL1"><option value="eq">Совпадает</option><option value="con">Содержит</option><option value="start">Начинается</option><option value="end">Заканчивается</option></select>
              <input class="search-input" id="dFltVrL1" type="text" placeholder="ВР" oninput="applyDailyL2Filter()">
            </div>
            <div class="search-group">
              <select class="search-cond" id="dCondMerL1"><option value="eq">Совпадает</option><option value="con">Содержит</option><option value="start">Начинается</option><option value="end">Заканчивается</option></select>
              <input class="search-input" id="dFltMerL1" type="text" placeholder="Мероприятие" oninput="applyDailyL2Filter()">
            </div>
            <div class="search-group">
              <select class="search-cond" id="dCondIstL1"><option value="eq">Совпадает</option><option value="con">Содержит</option><option value="start">Начинается</option><option value="end">Заканчивается</option></select>
              <input class="search-input" id="dFltIstL1" type="text" placeholder="Источник" oninput="applyDailyL2Filter()">
            </div>
            <button class="btn btn-secondary btn-small" onclick="clearDailyL2Filter()">Сбросить</button>
            <span class="search-hint" id="dFltHintL1"></span>
          </div>
          <div class="table-wrap">
            <table class="data" id="tableDailyL1">
              <thead></thead>
              <tbody></tbody>
            </table>
          </div>
        </div>
        <div class="panel">
          <h3>ГРБС по дням (1 уровень)</h3>
          <div id="dailyGrbsGroups"></div>
        </div>
      </div>
    </div><!-- /forecast-sub-daily -->

    <!-- ==================== АДМИН-ПАНЕЛЬ ==================== -->
    <div id="panel-admin" class="hidden">
      <!-- 1. ЗАГРУЗКА ПО МЕСЯЦАМ -->
      <div class="panel admin-panel">
        <h3>Загрузка первичных данных — По месяцам (только админ)</h3>
        <div class="row">
          <label>Месяц:</label>
          <select id="adminMonth">
            <option value="1">Январь</option>
            <option value="2">Февраль</option>
            <option value="3">Март</option>
            <option value="4">Апрель</option>
            <option value="5">Май</option>
            <option value="6">Июнь</option>
            <option value="7">Июль</option>
            <option value="8">Август</option>
            <option value="9">Сентябрь</option>
            <option value="10">Октябрь</option>
            <option value="11">Ноябрь</option>
          </select>
          <label>Год:</label>
          <select id="adminYear">
            <option value="2026">2026</option>
            <option value="2027">2027</option>
            <option value="2028">2028</option>
            <option value="2029">2029</option>
            <option value="2030">2030</option>
          </select>
          <span class="preview" id="adminPreview"></span>
        </div>
        <div class="row">
          <input type="file" id="adminFile" accept=".xlsx,.xls">
          <button class="btn btn-primary" onclick="uploadPrimaryData()">Загрузить</button>
          <button class="btn btn-danger" onclick="deletePeriod()" title="Полностью удалить период: загрузку и все прогнозы">Удалить</button>
          <button class="btn btn-warning" onclick="clearForecast()" title="Очистить только введённые прогнозные данные (загрузка останется)">Очистить данные</button>
        </div>
        <div class="msg" id="msgAdmin"></div>
      </div>

      <!-- 2. ЗАГРУЗКА ПО ДНЯМ И КАЛЕНДАРЬ ВЫХОДНЫХ -->
      <div class="panel admin-panel" style="border-top-color:#00b894;">
        <h3>Загрузка первичных данных — По дням (только СБР)</h3>
        <div class="row">
          <label>Месяц:</label>
          <select id="adminDailyMonth" onchange="onAdminDailyPeriodChange()">
            <option value="1">Январь</option>
            <option value="2">Февраль</option>
            <option value="3">Март</option>
            <option value="4">Апрель</option>
            <option value="5">Май</option>
            <option value="6">Июнь</option>
            <option value="7">Июль</option>
            <option value="8">Август</option>
            <option value="9">Сентябрь</option>
            <option value="10">Октябрь</option>
            <option value="11">Ноябрь</option>
            <option value="12">Декабрь</option>
          </select>
          <label>Год:</label>
          <select id="adminDailyYear" onchange="onAdminDailyPeriodChange()">
            <option value="2026">2026</option>
            <option value="2027">2027</option>
            <option value="2028">2028</option>
            <option value="2029">2029</option>
            <option value="2030">2030</option>
          </select>
          <span class="preview" id="adminDailyPreview"></span>
          <span style="font-size:12px; color:#636e72;" id="adminDailyKbkCount"></span>
        </div>
        <div class="row">
          <input type="file" id="adminDailyFile" accept=".xlsx,.xls">
          <button class="btn btn-success" onclick="uploadPrimaryDailyData()">Загрузить СБР (по дням)</button>
          <button class="btn btn-danger" onclick="deletePeriodDaily()" title="Удалить загруженные СБР и настройки дней за этот период">Удалить период (по дням)</button>
        </div>
        <div class="msg" id="msgAdminDaily"></div>

        <hr style="border:none; border-top:1px solid #e6e9ec; margin:14px 0;">

        <h4 style="margin:0 0 8px; font-size:13px; color:#2d3436;">Запрет ввода данных по дням (выходные и праздничные дни)</h4>
        <div style="font-size:12px; color:#636e72; margin-bottom:10px;">
          Отметьте красным дни, в которые <b>запрещено</b> вводить прогноз (по умолчанию автоматически отмечены суббота и воскресенье):
        </div>
        <div id="dailyDaysGrid" style="display:flex; flex-wrap:wrap; gap:6px; margin-bottom:12px;"></div>
        <div class="row" style="margin-bottom:0;">
          <button class="btn btn-primary" onclick="saveDailyLockedDays()">Сохранить настройки дней</button>
          <button class="btn btn-secondary btn-small" onclick="resetDailyWeekendsDefault()">Отметить только СБ и ВС</button>
        </div>
        <div class="msg" id="msgDailyDays"></div>
      </div>

      <!-- 3. СООБЩЕНИЕ НА СТРАНИЦЕ ВХОДА -->
      <div class="panel admin-panel">
        <h3>Информационное сообщение на странице входа</h3>

        <div class="row" style="align-items:center;">
          <label style="font-size:12px; color:#636e72;">Цвет текста:</label>
          <input type="color" id="siteMessageColor" value="#2d3436" style="width:48px; height:34px; padding:2px; border:1px solid #dfe6e9; border-radius:6px; cursor:pointer;">
          <button class="btn btn-secondary btn-small" onclick="resetSiteMessageColor()" title="Сбросить цвет к стандартному">Сброс цвета</button>

          <label style="font-size:12px; color:#636e72; margin-left:16px;">Размер шрифта:</label>
          <input type="number" id="siteMessageFontSize" min="0" max="48" step="1" value="0" style="width:80px; padding:6px 8px; border:1px solid #dfe6e9; border-radius:6px; font-size:13px;">
          <span style="font-size:11px; color:#b2bec3;">px (0 — по умолчанию, 10–48)</span>
        </div>

        <div class="row" style="flex-direction:column; align-items:stretch; gap:8px; margin-top:8px;">
          <textarea id="siteMessageText" rows="4" style="width:100%; padding:8px 10px; border:1px solid #dfe6e9; border-radius:6px; font-size:13px; font-family:inherit; resize:vertical;" placeholder="Текст, который увидят пользователи над формой входа. Пустое поле — сообщение скрыто."></textarea>
          <div class="row" style="margin:0;">
            <button class="btn btn-primary" onclick="saveSiteMessage()">Сохранить сообщение</button>
            <button class="btn btn-secondary" onclick="clearSiteMessage()">Очистить</button>
            <span class="preview" id="siteMessageMeta" style="margin-left:auto; font-size:11px; color:#636e72;"></span>
          </div>
        </div>
        <div class="msg" id="msgSiteMessage"></div>
      </div>
    </div>


    <!-- ==================== ПОЛЬЗОВАТЕЛИ ==================== -->
    <div id="panel-users" class="hidden">
      <div class="panel admin-panel">
        <h3>Регистрация нового пользователя</h3>
        <div class="form-grid">
          <label>Логин</label>
          <input type="text" id="nuUsername" autocomplete="off">
          <label>Пароль</label>
          <input type="password" id="nuPassword" autocomplete="new-password">
          <label>Наименование</label>
          <input type="text" id="nuFullName" autocomplete="off" placeholder="например: Управление финансов">
          <label>Полномочия</label>
          <select id="nuIdUroven1">
            <option value="">-</option>
            <option value="grbs">grbs</option>
            <option value="pbs">pbs</option>
          </select>
          <label>Ведомства (через запятую)</label>
          <input type="text" id="nuVedomstva" autocomplete="off" placeholder="например: 001,002">
          <label>Вышестоящий (логин РБС/ГРБС)</label>
          <input type="text" id="nuParentUser" autocomplete="off" placeholder="Пусто для верхнего уровня">
          <label>Роли</label>
          <div class="roles-box" id="nuRoles">
            <label><input type="checkbox" value="admin"> admin</label>
            <label><input type="checkbox" value="level_1"> уровень 1</label>
            <label><input type="checkbox" value="level_2"> уровень 2</label>
            <label><input type="checkbox" value="level_3"> уровень 3</label>
          </div>
        </div>
        <div class="btn-row" style="margin-top:12px;">
          <button class="btn btn-primary" onclick="createUser()">Создать пользователя</button>
        </div>
        <div class="msg" id="msgUsers"></div>
      </div>

      <div class="panel admin-panel">
        <h3>Существующие пользователи</h3>
        <div class="btn-row">
          <button class="btn btn-secondary" onclick="loadUsers()">Обновить список</button>
        </div>

        <div class="search-block" style="gap:8px;">
          <label class="search-label">Фильтры:</label>

          <div class="search-group">
            <select class="search-cond" id="usrCondLogin" onchange="renderUsersTable()">
              <option value="con">Содержит</option>
              <option value="eq">Совпадает</option>
              <option value="start">Начинается</option>
              <option value="end">Заканчивается</option>
            </select>
            <input class="search-input" id="usrFltLogin" type="text" placeholder="Логин" oninput="renderUsersTable()">
          </div>

          <div class="search-group">
            <select class="search-cond" id="usrCondName" onchange="renderUsersTable()">
              <option value="con">Содержит</option>
              <option value="eq">Совпадает</option>
              <option value="start">Начинается</option>
              <option value="end">Заканчивается</option>
            </select>
            <input class="search-input" id="usrFltName" type="text" placeholder="Наименование" style="width:160px;" oninput="renderUsersTable()">
          </div>

          <div class="search-group">
            <select class="search-cond" id="usrCondVed" onchange="renderUsersTable()">
              <option value="eq">Совпадает</option>
              <option value="con">Содержит</option>
              <option value="start">Начинается</option>
              <option value="end">Заканчивается</option>
            </select>
            <input class="search-input" id="usrFltVed" type="text" placeholder="Ведомство" oninput="renderUsersTable()">
          </div>

          <select id="usrRoleFilter" onchange="renderUsersTable()"
                  style="height:30px; padding:0 8px; border:1px solid #dfe6e9; border-radius:6px; font-size:12px; background:#fff;">
            <option value="">Все роли</option>
            <option value="admin">admin</option>
            <option value="level_1">уровень 1</option>
            <option value="level_2">уровень 2</option>
            <option value="level_3">уровень 3</option>
          </select>

          <select id="usrAuthFilter" onchange="renderUsersTable()"
                  style="height:30px; padding:0 8px; border:1px solid #dfe6e9; border-radius:6px; font-size:12px; background:#fff;">
            <option value="">Все полномочия</option>
            <option value="grbs">grbs</option>
            <option value="pbs">pbs</option>
            <option value="none">без полномочий (-)</option>
          </select>

          <select id="usrOnlineFilter" onchange="renderUsersTable()"
                  style="height:30px; padding:0 8px; border:1px solid #dfe6e9; border-radius:6px; font-size:12px; background:#fff;">
            <option value="">Все статусы</option>
            <option value="online">Только онлайн</option>
            <option value="offline">Не в сети</option>
          </select>

          <button class="btn btn-secondary btn-small" onclick="clearUsersFilters()">Сбросить</button>
          <span class="search-hint" id="usrCountHint"></span>
        </div>

        <div class="table-wrap" style="max-height:55vh;">

          <table class="data" id="tableUsers">
            <thead>
              <tr>
                <th>Логин</th>
                <th>Наименование</th>
                <th>Роли</th>
                <th>Полномочия</th>
                <th>Ведомства</th>
                <th>Действия</th>
              </tr>
            </thead>
            <tbody></tbody>
          </table>
        </div>
      </div>
    </div>
    <!-- ==================== ИСТОРИЯ ==================== -->
    <div id="panel-history" class="hidden">
      <div class="panel admin-panel">
        <h3>История изменения статусов (время МСК)</h3>

        <div class="search-block" style="gap:10px;">
          <label class="search-label">Фильтры:</label>

          <select id="histSrezFilter" onchange="loadHistory()" style="padding:5px 8px; border:1px solid #dfe6e9; border-radius:6px; font-size:12px;">
            <option value="current">Текущий срез (из шапки)</option>
            <option value="all">Все срезы</option>
          </select>

          <select id="histStatusFilter" onchange="loadHistory()" style="padding:5px 8px; border:1px solid #dfe6e9; border-radius:6px; font-size:12px;">
            <option value="">Все статусы</option>
            <option value="Сохранено">Сохранено</option>
            <option value="На проверке">На проверке</option>
            <option value="На редактировании">На редактировании</option>
            <option value="Сформирован свод Уровень 2">Сформирован свод Уровень 2</option>
            <option value="Готов к проверке">Готов к проверке</option>
            <option value="Сформирован свод консолидатором">Сформирован свод консолидатором</option>
            <option value="Утверждено">Утверждено</option>
            <option value="В архиве">В архиве</option>
            <option value="Удалён из архива">Удалён из архива</option>
          </select>

          <input type="text" id="histUserFilter" placeholder="Логин, организация или ID..." oninput="loadHistory()" style="padding:5px 10px; border:1px solid #dfe6e9; border-radius:6px; font-size:12px; width:210px;">

          <label style="font-size:12px; color:#636e72;">С:</label>
          <input type="date" id="histDateFrom" onchange="loadHistory()" style="padding:4px 8px; border:1px solid #dfe6e9; border-radius:6px; font-size:12px;">

          <label style="font-size:12px; color:#636e72;">По:</label>
          <input type="date" id="histDateTo" onchange="loadHistory()" style="padding:4px 8px; border:1px solid #dfe6e9; border-radius:6px; font-size:12px;">

          <button class="btn btn-secondary btn-small" onclick="clearHistoryFilters()">Сбросить</button>
          <button class="btn btn-primary btn-small" onclick="loadHistory()">Обновить</button>
          <button class="btn btn-success btn-small" onclick="exportHistoryExcel()">Выгрузить в Excel</button>
          <span class="search-hint" id="histCountHint"></span>
        </div>

        <div class="table-wrap" style="max-height:65vh;">
          <table class="data" id="tableHistory">
            <thead>
              <tr>
                <th>Время (МСК)</th>
                <th>Срез</th>
                <th>Пользователь</th>
                <th>Наименование</th>
                <th>Объект (ID)</th>
                <th>Действие</th>
                <th>Новый статус</th>
              </tr>
            </thead>
            <tbody></tbody>
          </table>
        </div>
      </div>
    </div>

    <!-- ==================== БЭКАП ==================== -->
    <div id="panel-backup" class="hidden">
      <div class="panel admin-panel">
        <h3>Резервное копирование (Бэкап)</h3>
        <div style="font-size:12px; color:#636e72; margin-bottom:12px; line-height:1.5;">
          • <b>Автоматическое расписание:</b> каждую неделю с субботы на воскресенье в <b>03:00 (МСК)</b>.<br>
          • <b>Срок хранения:</b> копии старше <b>3 месяцев (90 дней)</b> удаляются автоматически.<br>
          • <b>Состав архива:</b> полная база данных PostgreSQL (<code>svod_db</code>), код сайта (<code>app.py</code>) и настройки (<code>.env</code>).
        </div>
        <div class="btn-row">
          <button class="btn btn-primary" id="btnCreateBackup" onclick="createBackupNow()">Создать бэкап сейчас</button>
          <button class="btn btn-secondary" onclick="loadBackups()">Обновить список</button>
        </div>
        <div class="msg" id="msgBackup"></div>
        <div class="table-wrap" style="max-height:60vh;">
          <table class="data" id="tableBackups">
            <thead>
              <tr>
                <th>Имя файла</th>
                <th>Дата создания (МСК)</th>
                <th>Размер</th>
                <th>Действия</th>
              </tr>
            </thead>
            <tbody></tbody>
          </table>
        </div>
      </div>
    </div>
    <!-- ==================== АРХИВ ==================== -->
    <div id="panel-archive" class="hidden">
      <div class="panel admin-panel">
        <h3>Архив сводов консолидатора</h3>

        <div class="search-block" style="gap:10px;">
          <label class="search-label">Фильтры:</label>

          <select id="archSrezFilter" onchange="renderArchiveTable()" style="padding:5px 8px; border:1px solid #dfe6e9; border-radius:6px; font-size:12px;">
            <option value="">Все срезы</option>
          </select>

          <select id="archTypeFilter" onchange="renderArchiveTable()" style="padding:5px 8px; border:1px solid #dfe6e9; border-radius:6px; font-size:12px;">
            <option value="">Все типы сводов</option>
            <option value="По месяцам (По КБК)">По месяцам (По КБК)</option>
            <option value="По месяцам (Сокращённый)">По месяцам (Сокращённый)</option>
            <option value="По дням (По КБК)">По дням (По КБК)</option>
          </select>

          <input type="text" id="archSearchFilter" placeholder="Поиск по файлу или автору..." oninput="renderArchiveTable()" style="padding:5px 10px; border:1px solid #dfe6e9; border-radius:6px; font-size:12px; width:230px;">

          <button class="btn btn-secondary btn-small" onclick="clearArchiveFilters()">Сбросить</button>
          <button class="btn btn-primary btn-small" onclick="loadArchive()">Обновить</button>
          <span class="search-hint" id="archCountHint"></span>
        </div>

        <div class="msg" id="msgArchive"></div>

        <div class="table-wrap" style="max-height:65vh;">
          <table class="data" id="tableArchive">
            <thead>
              <tr>
                <th>Наименование файла</th>
                <th>Тип свода</th>
                <th>Период среза</th>
                <th>Кто сохранил</th>
                <th>Дата сохранения (МСК)</th>
                <th>Действия</th>
              </tr>
            </thead>
            <tbody></tbody>
          </table>
        </div>
      </div>
    </div>
  </div><!-- /panel-mode-forecast -->

  <div id="panel-mode-estimate" class="hidden">
    <div class="mode-placeholder">
      <h3>Оценка исполнения по расходам</h3>
      <p>Раздел в разработке</p>
    </div>
  </div>
</div>

<div id="editUserModal" class="modal-overlay hidden">
  <div class="modal-card">
    <h3 style="margin:0 0 12px; font-size:15px;">Редактирование пользователя</h3>
    <div class="form-grid" style="grid-template-columns: 180px 1fr;">
      <label>Логин</label>
      <input type="text" id="euUsername" readonly style="background:#f8f9fb; color:#636e72;">
      <label>Пароль</label>
      <input type="password" id="euPassword" autocomplete="new-password" placeholder="Оставьте пустым, чтобы не менять">
      <label>Наименование</label>
      <input type="text" id="euFullName" autocomplete="off">
      <label>Полномочия</label>
      <select id="euIdUroven1">
        <option value="">-</option>
        <option value="grbs">grbs</option>
        <option value="pbs">pbs</option>
      </select>
      <label>Ведомства (через запятую)</label>
      <input type="text" id="euVedomstva" autocomplete="off">
      <label>Вышестоящий (логин РБС/ГРБС)</label>
      <input type="text" id="euParentUser" autocomplete="off" placeholder="Пусто для верхнего уровня">
      <label>Роли</label>
      <div class="roles-box" id="euRoles">
        <label><input type="checkbox" value="admin"> admin</label>
        <label><input type="checkbox" value="level_1"> уровень 1</label>
        <label><input type="checkbox" value="level_2"> уровень 2</label>
        <label><input type="checkbox" value="level_3"> уровень 3</label>
      </div>
    </div>
    <div class="msg" id="msgEditUser"></div>
    <div class="btn-row" style="margin-top:14px; justify-content:flex-end;">
      <button class="btn btn-secondary" onclick="closeEditUser()">Отмена</button>
      <button class="btn btn-primary" onclick="saveEditedUser()">Сохранить</button>
    </div>
  </div>
</div>

<div class="credit">
  Разработчик: Иванов Артем Александрович<br>
  © 2026 Иванов А.А. Все права защищены.
</div>

<div class="modal-backdrop" id="modalAddDailyRow">
  <div class="modal">
    <h4>Добавить строку КБК (Прогноз по дням)</h4>
    <div class="form-grid">
      <label>Ведомство</label>
      <div id="addDailyVedWrap">
        <input type="text" id="addDailyVed" placeholder="Например: 801">
      </div>
      <label>ВР (ровно 3 цифры)</label>
      <input type="text" id="addDailyVr" maxlength="3" inputmode="numeric"
             oninput="this.value = this.value.replace(/[^0-9]/g, '')"
             placeholder="Например: 121">
      <label>Мероприятие (10 символов: цифры и буквы)</label>
      <input type="text" id="addDailyMer" maxlength="10"
             oninput="this.value = this.value.replace(/[^0-9A-Za-zА-Яа-яЁё]/g, '')"
             placeholder="Например: 9910000001">
      <label>Код источника</label>
      <select id="addDailyIst">
        <option value="001">001</option>
        <option value="002">002</option>
      </select>
      <label>СБР (необязательно)</label>
      <input type="text" id="addDailySbr" placeholder="0,00" value="0">
    </div>
    <div class="msg" id="msgAddDailyRow"></div>
    <div class="modal-actions">
      <button class="btn btn-secondary" onclick="closeAddDailyRowModal()">Отмена</button>
      <button class="btn btn-primary" onclick="submitAddDailyRow()">Добавить</button>
    </div>
  </div>
</div>
<div class="chat-window hidden" id="chatWindow">
  <div class="chat-resizer-left" id="chatResizeLeft" title="Изменить ширину"></div>
  <div class="chat-resizer-bottom" id="chatResizeBottom" title="Изменить высоту"></div>
  <div class="chat-resizer-corner" id="chatResizeCorner" title="Изменить размер по диагонали"></div>
  <div class="chat-win-header">
    <span>✉️ Сообщения (ИС Прогноз)</span>
    <button type="button" class="chat-win-close" onclick="toggleChatWindow()">✕</button>
  </div>
  <div class="chat-win-body">
    <div class="chat-contacts" id="chatContactsList"></div>
    <div class="chat-splitter" id="chatSplitter" title="Изменить ширину списка контактов"></div>
    <div class="chat-dialog">
      <div class="chat-dialog-head" style="display:flex; align-items:center;">
        <button type="button" class="chat-back-btn" style="background:#6c5ce7;" onclick="backToChatContacts()">← Назад</button>
        <span id="chatDialogHead">Выберите собеседника</span>
      </div>
      <div class="chat-messages-list" id="chatMessagesList">
        <div style="margin:auto; color:#b2bec3; font-size:12px;">Нет открытого диалога</div>
      </div>
      <div class="chat-emoji-popover hidden" id="chatEmojiPopover">
        <div class="chat-emoji-section-title">Анимированные (ICQ)</div>
        <div class="chat-emoji-grid" id="chatAnimEmojiGrid"></div>
        <div class="chat-emoji-section-title">Обычные</div>
        <div class="chat-emoji-grid" id="chatStaticEmojiGrid"></div>
      </div>
      <div class="chat-input-bar">
        <button type="button" class="chat-emoji-btn" id="chatEmojiBtn" onclick="toggleChatEmojiPopover(event)" title="Вставить смайлик" disabled>😊</button>
        <input type="text" id="chatMsgInput" placeholder="Напишите сообщение и нажмите Enter..." disabled
               onkeydown="if(event.key==='Enter'){ event.preventDefault(); sendChatMessage(); }">
        <button type="button" class="btn btn-primary btn-small" id="chatSendBtn" onclick="sendChatMessage()" disabled>Отправить</button>
      </div>
    </div>
  </div>
</div>

<script>
const CURRENT_USER = {
  username: "__USERNAME__",
  full_name: "__FULL_NAME__",
  roles: "__ROLES__",
  vedomstva: "__VED__",
  is_admin: __IS_ADMIN__,
  is_l3: __IS_L3__,
  is_l2: __IS_L2__,
  is_l1: __IS_L1__,
  all_access: __ALL_ACCESS__,
  default_mode: "__DEFAULT_MODE__"
};

const MONTH_NAMES = ["Янв","Фев","Мар","Апр","Май","Июн","Июл","Авг","Сен","Окт","Ноя","Дек"];
const MONTH_NAMES_FULL = ["Январь","Февраль","Март","Апрель","Май","Июнь","Июль","Август","Сентябрь","Октябрь","Ноябрь","Декабрь"];

const STATUS_OPEN = "Открыто";
const STATUS_SAVED = "Сохранено";
const STATUS_EDITED = "На редактировании";
const STATUS_CHECKING = "На проверке";
const STATUS_FORMED_L2 = "Сформирован свод Уровень 2";
const STATUS_READY = "Готов к проверке";
const STATUS_FORMED_L1 = "Сформирован свод консолидатором";
const STATUS_APPROVED = "Утверждено";

const LOCKED_STATUSES = [
  STATUS_SAVED, STATUS_CHECKING,
  STATUS_FORMED_L2, STATUS_READY, STATUS_FORMED_L1, STATUS_APPROVED
];

function statusBadge(status) {
  const s = status || STATUS_OPEN;
  let cls = "badge-open";
  if (s === STATUS_SAVED) cls = "badge-saved";
  else if (s === STATUS_EDITED) cls = "badge-edited";
  else if (s === STATUS_CHECKING) cls = "badge-check";
  else if (s === STATUS_FORMED_L2) cls = "badge-formed2";
  else if (s === STATUS_READY) cls = "badge-ready";
  else if (s === STATUS_FORMED_L1) cls = "badge-formed1";
  else if (s === STATUS_APPROVED) cls = "badge-approved";
  return `<span class="badge ${cls}">${escapeHtml(s)}</span>`;
}

let CURRENT_MODE = CURRENT_USER.default_mode;
let CURRENT_WORK_MODE = "forecast";
let CURRENT_FORECAST_SUBMODE = "monthly";
let LOCKED_MONTHS = [];
let ADMIN_DAILY_LOCKED = [];
let ADMIN_DAILY_DAYS_COUNT = 31;
let DAILY_DAYS_COUNT = 31;
let DAILY_LOCKED_DAYS = [];
let DAILY_L3_ROWS = [];
let DAILY_L3_STATUS = STATUS_OPEN;
let DAILY_L2_DATA = null;
let DAILY_L1_DATA = null;
let DAILY_L3_FILTER = { ved: "", vr: "", mer: "", ist: "" };
let DAILY_L2_FILTER = { ved: "", vr: "", mer: "", ist: "" };
let DAILY_L1_FILTER = { ved: "", vr: "", mer: "", ist: "" };
let L3_ROWS = [];
let L3_PBS_STATUS = STATUS_OPEN;
let L2_ROWS = [];
let L2_TOTALS_LAST = null;
let PBS_GROUPS = [];
let L2_GRBS_STATUS = STATUS_OPEN;
let L1_SVOD_ROWS = [];
let L1_GROUPS = [];
let L1_TOTALS = null;
let L1_STATUS = STATUS_OPEN;
let L1_MONTH = 1;
let L2_MONTH = 1;
let ARCHIVE_ITEMS = [];

function monthToKey(year, month) {
  const m = String(Number(month)).padStart(2, "0");
  return String(year) + "-" + m + "-01";
}
function keyToMonthYear(key) {
  const s = String(key || "").slice(0, 10);
  const parts = s.split("-");
  if (parts.length < 2) {
    const now = new Date();
    return { year: now.getFullYear(), month: now.getMonth() + 1 };
  }
  return { year: Number(parts[0]), month: Number(parts[1]) };
}
function getCurrentDataSreza() {
  return monthToKey(el("selYear").value, el("selMonth").value);
}
function updateSrezPreview() {
  const y = el("selYear").value;
  const m = Number(el("selMonth").value);
  el("srezPreview").textContent = MONTH_NAMES_FULL[m - 1] + " " + y;
}
function updateAdminPreview() {
  const y = el("adminYear").value;
  const m = String(el("adminMonth").value).padStart(2, "0");
  el("adminPreview").textContent = y + "-" + m + "-01";
}

async function loadUserPeriod() {
  try {
    const r = await fetch("/api/user/period");
    if (!r.ok) return;
    const data = await r.json();
    const key = data.data_sreza || "2026-01-01";
    const my = keyToMonthYear(key);
    if (el("selYear").querySelector('option[value="' + my.year + '"]')) {
      el("selYear").value = String(my.year);
    }
    el("selMonth").value = String(my.month);
    updateSrezPreview();
    el("adminYear").value = String(my.year);
    if (my.month <= 11) el("adminMonth").value = String(my.month);
    updateAdminPreview();

    if (el("adminDailyYear") && el("adminDailyYear").querySelector('option[value="' + my.year + '"]')) {
      el("adminDailyYear").value = String(my.year);
    }
    if (el("adminDailyMonth")) {
      el("adminDailyMonth").value = String(my.month);
    }
    updateAdminDailyPreview();
  } catch (e) {}
}

async function saveUserPeriod() {
  try {
    const data_sreza = getCurrentDataSreza();
    await fetch("/api/user/period", {
      method: "POST",
      headers: {"Content-Type": "application/json"},
      body: JSON.stringify({data_sreza})
    });
  } catch (e) {}
}

function fmtNum(v) {
  if (v === null || v === undefined || v === "") return "";
  const n = Number(v);
  if (isNaN(n)) return String(v);
  return n.toLocaleString("ru-RU", {maximumFractionDigits: 2});
}

function fmtInputDisplay(v) {
  if (v === null || v === undefined || v === "") return "";
  const n = Number(v);
  if (isNaN(n)) return "";
  if (n === 0) return "0";
  const neg = n < 0 ? "-" : "";
  const abs = Math.abs(n);
  const intPart = Math.floor(abs);
  const frac = abs - intPart;
  const intStr = intPart.toLocaleString("ru-RU").replace(/\u00a0/g, " ");
  if (frac === 0) return neg + intStr;
  const fracStr = String(Math.round(frac * 100) / 100).split(".")[1] || "";
  return neg + intStr + (fracStr ? "," + fracStr : "");
}

function parseInputNum(s) {
  if (s === null || s === undefined) return null;
  let str = String(s).trim();
  if (!str) return null;
  str = str.replace(/\s+/g, "").replace(/\u00a0/g, "").replace(",", ".");
  const n = Number(str);
  if (isNaN(n)) return null;
  return n;
}

function el(id) { return document.getElementById(id); }
function escapeHtml(s) {
  if (s === null || s === undefined) return "";
  return String(s).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
}

function ensureColgroup(table) {
  const thCount = table.querySelectorAll("thead th").length;
  let cg = table.querySelector("colgroup");
  if (!cg) {
    cg = document.createElement("colgroup");
    table.insertBefore(cg, table.firstChild);
  }
  while (cg.children.length > thCount) cg.removeChild(cg.lastChild);
  while (cg.children.length < thCount) cg.appendChild(document.createElement("col"));
  return cg;
}

function enableColumnResize(tableId) {
  const table = document.getElementById(tableId);
  if (!table) return;

  const cg = ensureColgroup(table);
  const ths = table.querySelectorAll("thead th");
  const cols = cg.querySelectorAll("col");

  ths.forEach((th, idx) => {
    let w = parseFloat(cols[idx].style.width);
    if (!w || isNaN(w) || w < 40) {
      w = idx < 4 ? 120 : 140;
      cols[idx].style.width = w + "px";
    }
    if (th.querySelector(".col-resizer")) return;
    if (th.classList.contains("kbk-col")) return;

    const grip = document.createElement("div");
    grip.className = "col-resizer";
    
    // ВАЖНО: добавляем ползунок в .th-inner, а не в сам th
    const inner = th.querySelector(".th-inner") || th;
    inner.appendChild(grip);

    grip.addEventListener("mousedown", (e) => {
      e.preventDefault();
      e.stopPropagation();

      const startX = e.pageX;
      const col = cols[idx];
      const startW = parseFloat(col.style.width) || 140;

      const onMove = (ev) => {
        const delta = ev.pageX - startX;
        const newW = Math.max(60, startW + delta);
        col.style.width = newW + "px";
      };
      const onUp = () => {
        document.removeEventListener("mousemove", onMove);
        document.removeEventListener("mouseup", onUp);
      };
      document.addEventListener("mousemove", onMove);
      document.addEventListener("mouseup", onUp);
    });
  });

  updateStickyOffsets(table);
}

function updateStickyOffsets(table) {
  if (!table) return;
  const ths = table.querySelectorAll("thead th");
  const cols = table.querySelectorAll("colgroup col");
  
  const isMobile = window.innerWidth <= 768;
  const colWidths = isMobile ? new Array(38, 36, 76, 38) : new Array(80, 60, 180, 100);
  
  for (let i = 0; i < ths.length; i++) {
    const th = ths[i];
    if (!th.classList.contains("kbk-col")) break;
    
    const w = colWidths[i] + "px";
    if (cols[i]) {
      cols[i].style.width = w;
    }
    th.style.width = w;
    th.style.minWidth = w;
    th.style.maxWidth = w;
    
    table.querySelectorAll("tbody tr").forEach(function(tr) {
      const td = tr.children[i];
      if (td) {
        td.style.width = w;
        td.style.minWidth = w;
        td.style.maxWidth = w;
        if (i === 2 && !td.title) td.title = td.textContent.trim();
      }
    });
  }

  let acc = 0;
  for (let i = 0; i < ths.length; i++) {
    const th = ths[i];
    if (!th.classList.contains("kbk-col")) break;
    
    th.style.left = acc + "px";
    
    table.querySelectorAll("tbody tr").forEach(function(tr) {
      const td = tr.children[i];
      if (td) td.style.left = acc + "px";
    });
    
    acc += th.getBoundingClientRect().width || colWidths[i];
  }
}

window.addEventListener("resize", () => {
  document.querySelectorAll("table.data").forEach(t => updateStickyOffsets(t));
});

function recalcL3RowOstatok(tr) {
  if (!tr) return;
  
  let total = 0;
  
  // Проходим по всем ячейкам строки, начиная с 6-й (пропускаем 4 КБК и СБР)
  // В row.children: 0-3 — КБК, 4 — СБР, 5-16 — месяцы, 17 — остаток, 18 — статус
  for (let i = 5; i <= 16; i++) {
    const td = tr.children[i];
    if (!td) continue;

    const inp = td.querySelector("input.cell");
    if (inp) {
      // Берем значение прямо из инпута (то, что видит пользователь)
      // Используем parseInputNum, чтобы отбросить пробелы и заменить запятую
      const parsed = parseInputNum(inp.value);
      if (parsed !== null) {
        total += parsed;
      }
    } else {
      // Это заблокированная (фактическая) ячейка. Берем текст из TD.
      const txt = td.textContent.trim();
      if (txt && txt !== "—") {
        const clean = txt.replace(/\s+/g, "").replace(/\u00a0/g, "").replace(",", ".");
        const v = Number(clean);
        if (!isNaN(v)) total += v;
      }
    }
  }

  // Считаем остаток: СБР - сумма всех месяцев
  const sbrCell = tr.querySelector("td[data-sbr]");
  const sbr = sbrCell ? Number(sbrCell.getAttribute("data-sbr")) || 0 : 0;
  const ostatok = sbr - total;
  
  // Обновляем ячейку остатка (индекс 17)
  const ostatokCell = tr.querySelector("td[data-ostatok]");
  if (ostatokCell) {
    ostatokCell.textContent = fmtNum(ostatok);
    ostatokCell.setAttribute("data-ostatok", ostatok);
  }

  // Обновляем бейдж статуса (индекс 18)
  const statusCell = tr.children[18];
  if (statusCell) {
    let control = "equal";
    if (ostatok > 0.01) control = "ok";
    else if (ostatok < -0.01) control = "excess";
    statusCell.innerHTML = sbrControlBadge(control);
  }
}

function sbrControlBadge(control) {
  if (control === "ok") return `<span class="sbr-ok">Не распределено</span>`;
  if (control === "equal") return `<span class="sbr-equal">Ок</span>`;
  if (control === "excess") return `<span class="sbr-excess">Перерасход</span>`;
  return "";
}

function isRowEditable(status) {
  if (!status) return true;
  if (status === STATUS_OPEN || status === STATUS_EDITED) return true;
  return false;
}

function onCellFocus(inp) {
  let raw = inp.dataset.raw;
  if (raw === "" || raw === null || raw === undefined) {
    inp.value = "";
    return;
  }
  const n = Number(raw);
  if (isNaN(n)) { inp.value = ""; return; }
  if (n === 0) { inp.value = ""; return; }
  inp.value = String(n);
  setTimeout(() => inp.select(), 0);
}

function onCellBlur(inp) {
  const parsed = parseInputNum(inp.value);
  if (parsed === null) {
    inp.value = "";
    inp.dataset.raw = "";
  } else {
    inp.dataset.raw = String(parsed);
    inp.value = fmtInputDisplay(parsed);
  }
  const tr = inp.closest("tr");
  if (tr && tr.closest("#tableDailyL3")) {
    recalcDailyRowTotals(tr);
  } else {
    recalcL3RowOstatok(tr);
  }
}

function handleTablePaste(e) {
  const target = e.target;
  if (!target || !target.classList.contains("cell")) return;

  const clipText = (e.clipboardData || window.clipboardData)?.getData("text");
  if (!clipText) return;

  const TAB = String.fromCharCode(9);
  const LF = String.fromCharCode(10);
  const CR = String.fromCharCode(13);

  // Если в буфере нет ни табуляции (несколько колонок), ни переноса строки (несколько строк) —
  // оставляем стандартную вставку в одну ячейку
  if (!clipText.includes(TAB) && !clipText.includes(LF) && !clipText.includes(CR)) {
    return;
  }

  e.preventDefault();

  // Разбиваем текст из Excel на строки и столбцы
  const rawLines = clipText.split(CR + LF).join(LF).split(CR).join(LF).split(LF);
  // Убираем пустую завершающую строку, которую всегда добавляет Excel при копировании
  if (rawLines.length > 1 && rawLines[rawLines.length - 1] === "") {
    rawLines.pop();
  }
  const matrix = rawLines.map(line => line.split(TAB));

  const startTr = target.closest("tr");
  const tbody = startTr?.parentElement;
  if (!startTr || !tbody) return;

  const allRows = Array.from(tbody.querySelectorAll("tr"));
  const startRowIdx = allRows.indexOf(startTr);
  if (startRowIdx === -1) return;

  const startTd = target.closest("td");
  const startColIdx = Array.from(startTr.children).indexOf(startTd);
  if (startColIdx === -1) return;

  for (let r = 0; r < matrix.length; r++) {
    const tr = allRows[startRowIdx + r];
    if (!tr) break;

    const cellsData = matrix[r];
    let colOffset = 0;

    for (let c = 0; c < cellsData.length; c++) {
      const td = tr.children[startColIdx + colOffset];
      colOffset++;
      if (!td) break;

      const inp = td.querySelector("input.cell");
      if (!inp || inp.disabled) continue;

      const rawVal = cellsData[c];
      const parsed = parseInputNum(rawVal);

      if (parsed === null) {
        inp.value = "";
        inp.dataset.raw = "";
      } else {
        inp.dataset.raw = String(parsed);
        inp.value = fmtInputDisplay(parsed);
      }
    }

    if (tr.closest("#tableDailyL3")) {
      recalcDailyRowTotals(tr);
    } else {
      recalcL3RowOstatok(tr);
    }
  }
}

function renderCellHtml(row, i) {
  const key = "m" + i;
  const isLocked = LOCKED_MONTHS.includes(key);
  const val = row[key];
  if (isLocked) {
    if (val === null || val === undefined || val === "") return '<td class="locked month-col">—</td>';
    return '<td class="num locked month-col">' + fmtNum(val) + "</td>";
  }
  const editable = isRowEditable(row.status);
  if (!editable) {
    if (val === null || val === undefined || val === "") return '<td class="locked month-col">—</td>';
    return '<td class="num month-col">' + fmtNum(val) + "</td>";
  }
  const display = fmtInputDisplay(val);
  const rawAttr = (val === null || val === undefined) ? "" : val;
  return '<td class="month-col"><input class="cell" type="text" inputmode="decimal"' +
    ' data-kbk-id="' + (row.id || row.kbk_id) + '"' +
    ' data-month="' + key + '"' +
    ' data-raw="' + rawAttr + '"' +
    ' value="' + display + '"' +
    ' onfocus="onCellFocus(this)"' +
    ' oninput="recalcL3RowOstatok(this.closest(&quot;tr&quot;))"' +
    ' onblur="onCellBlur(this)"></td>';
}

function switchMode(mode) {
  CURRENT_MODE = mode;
  const isAdminTab = ["admin", "users", "history", "backup", "archive"].includes(mode);

  const mEl = el("forecast-sub-monthly");
  const dEl = el("forecast-sub-daily");
  if (mEl) mEl.classList.toggle("hidden", isAdminTab || CURRENT_FORECAST_SUBMODE !== "monthly");
  if (dEl) dEl.classList.toggle("hidden", isAdminTab || CURRENT_FORECAST_SUBMODE !== "daily");

  el("panel-l3").classList.toggle("hidden", mode !== "l3");
  el("panel-l2").classList.toggle("hidden", mode !== "l2");
  el("panel-l1").classList.toggle("hidden", mode !== "l1");

  el("panel-admin").classList.toggle("hidden", mode !== "admin");
  el("panel-users").classList.toggle("hidden", mode !== "users");
  el("panel-history").classList.toggle("hidden", mode !== "history");
  el("panel-backup").classList.toggle("hidden", mode !== "backup");
  if (el("panel-archive")) el("panel-archive").classList.toggle("hidden", mode !== "archive");

  document.querySelectorAll(".tab").forEach(t => t.classList.toggle("active", t.dataset.mode === mode));

  if (mode === "admin") {
    loadSiteMessage();
    updateAdminDailyPreview();
    loadAdminDailyConfig();
  } else if (mode === "users") {
    loadUsers();
  } else if (mode === "history") {
    loadHistory();
  } else if (mode === "backup") {
    loadBackups();
  } else if (mode === "archive") {
    loadArchive();
  } else {
    if (CURRENT_FORECAST_SUBMODE === "daily") {
      el("daily-panel-l3").classList.toggle("hidden", mode !== "l3");
      el("daily-panel-l2").classList.toggle("hidden", mode !== "l2");
      el("daily-panel-l1").classList.toggle("hidden", mode !== "l1");
      if (mode === "l3") loadDailyLevel3();
      else if (mode === "l2") loadDailyLevel2();
      else if (mode === "l1") loadDailyLevel1();
    } else {
      if (mode === "l3") loadRows3();
      else if (mode === "l2") { loadRows2(); loadPbsGroups(); }
      else if (mode === "l1") loadLevel1();
    }
  }
}


function switchForecastSubmode(submode) {
  CURRENT_FORECAST_SUBMODE = (submode === "daily") ? "daily" : "monthly";

  document.querySelectorAll(".submode-btn").forEach(b => {
    b.classList.toggle("active", b.dataset.submode === CURRENT_FORECAST_SUBMODE);
  });

  // Если сейчас открыта общая вкладка (включая Архив) — при клике на "По месяцам" или "По дням"
  // переводим пользователя на его рабочую вкладку уровня (l3 / l2 / l1)
  if (["admin", "users", "history", "backup", "archive"].includes(CURRENT_MODE)) {
    switchMode(CURRENT_USER.default_mode);
    return;
  }

  // Иначе просто обновляем отображение текущей рабочей вкладки
  switchMode(CURRENT_MODE);
}


function switchWorkMode(mode) {
  CURRENT_WORK_MODE = (mode === "estimate") ? "estimate" : "forecast";

  document.querySelectorAll(".mode-btn").forEach(b => {
    b.classList.toggle("active", b.dataset.mode === CURRENT_WORK_MODE);
  });

  const f = el("panel-mode-forecast");
  const e = el("panel-mode-estimate");
  if (f) f.classList.toggle("hidden", CURRENT_WORK_MODE !== "forecast");
  if (e) e.classList.toggle("hidden", CURRENT_WORK_MODE !== "estimate");

  const subSw = el("forecastSubSwitch");
  if (subSw) subSw.classList.toggle("hidden", CURRENT_WORK_MODE !== "forecast");

  const tabs = el("tabs");
  if (tabs) tabs.classList.toggle("hidden", CURRENT_WORK_MODE !== "forecast");

  if (CURRENT_WORK_MODE === "forecast") {
    if (typeof reloadCurrent === "function") {
      try { reloadCurrent(); } catch (err) {}
    }
  }
}

function buildTabs() {
  const tabs = [];
  
  if (CURRENT_USER.is_l3 && !CURRENT_USER.is_l1 && !CURRENT_USER.all_access) {
    tabs.push({mode:"l3", label:"Ввод прогноза"});
  }
  
  if (CURRENT_USER.is_l2 && !CURRENT_USER.is_l1 && !CURRENT_USER.all_access) {
    tabs.push({mode:"l2", label:"Свод ГРБС (РБС)"});
  }
  
  if (CURRENT_USER.is_l1 || CURRENT_USER.all_access) {
    tabs.push({mode:"l1", label:"Свод ГРБС (Консолидатор)"});
  }

  if (CURRENT_USER.is_l1 || CURRENT_USER.is_admin) {
    tabs.push({mode:"archive", label:"Архив"});
  }
  
  if (CURRENT_USER.is_admin) {
    tabs.push({mode:"admin", label:"Админ-панель"});
    tabs.push({mode:"users", label:"Пользователи"});
    tabs.push({mode:"history", label:"История"});
    tabs.push({mode:"backup", label:"Бэкап"});
  }

  // Показываем кнопки отправки в архив ТОЛЬКО для 1 уровня
  if (CURRENT_USER.is_l1) {
    if (el("archiveDropdownL1")) el("archiveDropdownL1").classList.remove("hidden");
    if (el("btnDailyArchiveL1")) el("btnDailyArchiveL1").classList.remove("hidden");
  }
  
  el("tabs").innerHTML = tabs.map(t =>
    `<div class="tab" data-mode="${t.mode}" onclick="switchMode('${t.mode}')">${t.label}</div>`
  ).join("");
  
  if (tabs.length) {
    const startMode = tabs.some(t => t.mode === CURRENT_USER.default_mode)
      ? CURRENT_USER.default_mode
      : tabs[0].mode;
    switchMode(startMode);
  }
}

async function onSrezChange() {
  updateSrezPreview();
  await saveUserPeriod();
  reloadCurrent();
}

function reloadCurrent() {
  if (typeof CURRENT_WORK_MODE !== "undefined" && CURRENT_WORK_MODE === "estimate") return;
  if (CURRENT_MODE === "l3") { clearL3Filter(); loadRows3(); }
  else if (CURRENT_MODE === "l2") { clearL2Filter(); loadRows2(); loadPbsGroups(); }
  else if (CURRENT_MODE === "l1") { clearL1Filter(); loadLevel1(); }
  else if (CURRENT_MODE === "users") loadUsers();
  else if (CURRENT_MODE === "history") loadHistory();
}

// ============ 3 УРОВЕНЬ ============
let L3_FILTER = { ved: "", vr: "", mer: "", ist: "" };

function _matchCondition(val, query, cond) {
  if (!query) return true;
  const v = _normFilterValue(val);
  const q = _normFilterValue(query);
  
  if (cond === "eq") return v === q;
  if (cond === "con") return v.includes(q);
  if (cond === "start") return v.startsWith(q);
  if (cond === "end") return v.endsWith(q);
  
  return v === q; // По умолчанию
}

function _rowMatchesFilterL3(row) {
  const f = L3_FILTER;
  if (f.ved && !_matchCondition(row.kod_vedomstva, f.ved, f.ved_cond)) return false;
  if (f.vr  && !_matchCondition(row.vid_rashoda, f.vr, f.vr_cond)) return false;
  if (f.mer && !_matchCondition(row.kod_meropriyatiya, f.mer, f.mer_cond)) return false;
  if (f.ist && !_matchCondition(row.kod_istochnika, f.ist, f.ist_cond)) return false;
  return true;
}

function _filterActiveL3() {
  const f = L3_FILTER;
  return !!(f.ved || f.vr || f.mer || f.ist);
}

function applyL3Filter() {
  L3_FILTER = {
    ved: (el("fltVedL3")?.value || "").trim(),
    vr:  (el("fltVrL3")?.value  || "").trim(),
    mer: (el("fltMerL3")?.value || "").trim(),
    ist: (el("fltIstL3")?.value || "").trim(),
    ved_cond: el("condVedL3")?.value || "eq",
    vr_cond:  el("condVrL3")?.value || "eq",
    mer_cond: el("condMerL3")?.value || "eq",
    ist_cond: el("condIstL3")?.value || "eq"
  };
  renderTableL3();
  const hint = el("fltHintL3");
  if (hint) hint.textContent = _filterActiveL3() ? "Фильтр активен" : "";
}

function clearL3Filter() {
  ["fltVedL3", "fltVrL3", "fltMerL3", "fltIstL3"].forEach(id => { const i = el(id); if (i) i.value = ""; });
  ["condVedL3", "condVrL3", "condMerL3", "condIstL3"].forEach(id => { const i = el(id); if (i) i.value = "eq"; });
  applyL3Filter();
}

async function loadRows3() {
  const data_sreza = getCurrentDataSreza();
  if (!data_sreza) { el("msgL3").textContent = "Выберите период"; return; }
  el("msgL3").textContent = "";
  try {
    const r = await fetch("/user/get_my_rows?data_sreza=" + encodeURIComponent(data_sreza));
    if (!r.ok) { el("msgL3").textContent = "Ошибка загрузки"; return; }
    const data = await r.json();
    LOCKED_MONTHS = data.locked_months || [];
    L3_ROWS = data.rows || [];
    L3_PBS_STATUS = data.pbs_status || STATUS_OPEN;
    const orgName = (data.full_name || "").trim();
    const orgEl = el("l3OrgName");
    if (orgEl) orgEl.textContent = orgName ? orgName : "";
    renderTableL3();
    updateL3Buttons();
  } catch(e) { el("msgL3").textContent = "Сетевая ошибка"; }
}

// Матрица 3 уровня:
// Открыто:            Сохранить ✅, На проверку ❌, На редактирование ❌
// Сохранено:          Сохранить ❌, На проверку ✅, На редактирование ✅
// На редактировании:  Сохранить ✅, На проверку ✅, На редактирование ❌
// На проверке и выше: всё ❌
function updateL3Buttons() {
  const st = L3_PBS_STATUS;
  const badge = el("pbsStatusBadgeL3");
  if (badge) badge.innerHTML = "Статус ПБС: " + statusBadge(st);

  const isOpen = (!st || st === STATUS_OPEN);
  const isSaved = (st === STATUS_SAVED);
  const isEdited = (st === STATUS_EDITED);

  el("btnSaveL3").disabled = !(isOpen || isEdited);
  el("btnCheckL3").disabled = !(isSaved || isEdited);
  el("btnEditL3").disabled = !isSaved;

  const btnPrefill = el("btnPrefillL3");
  if (btnPrefill) btnPrefill.disabled = !(isOpen || isEdited);
}

function renderTableL3() {
  const thead = el("tableL3").querySelector("thead");
  const tbody = el("tableL3").querySelector("tbody");

  // Заголовки: 4 КБК-колонки (фиксированные) + месяцы + остаток + статус
  const headDefs = [
    { label: "Ведомство",        cls: "kbk-col" },
    { label: "ВР",               cls: "kbk-col" },
    { label: "Мероприятие",      cls: "kbk-col" },
    { label: "Источник",         cls: "kbk-col kbk-col-last" },
    { label: "СБР",              cls: "month-col" },
  ];
  for (let i = 0; i < MONTH_NAMES.length; i++) {
    headDefs.push({ label: MONTH_NAMES[i], cls: "month-col" });
  }
  headDefs.push({ label: "Нераспр. остаток", cls: "month-col" });
  headDefs.push({ label: "Статус", cls: "" });

  thead.innerHTML = "<tr>" + headDefs.map(function(d) {
    return '<th class="' + d.cls + '"><span class="th-inner">' + d.label + "</span></th>";
  }).join("") + "</tr>";

  const rowsToRender = _filterActiveL3() ? L3_ROWS.filter(_rowMatchesFilterL3) : L3_ROWS;
  let html = "";
  for (const row of rowsToRender) {
    html += "<tr>";
    html += '<td class="left kbk-col">' + escapeHtml(row.kod_vedomstva) + "</td>";
    html += '<td class="kbk-col">' + escapeHtml(row.vid_rashoda) + "</td>";
    html += '<td class="kbk-col">' + escapeHtml(row.kod_meropriyatiya) + "</td>";
    html += '<td class="kbk-col kbk-col-last">' + escapeHtml(row.kod_istochnika) + "</td>";
    html += '<td class="num month-col" data-sbr="' + (row.summa_sbr ?? 0) + '">' + fmtNum(row.summa_sbr) + "</td>";
    for (let i = 1; i <= 12; i++) {
      html += renderCellHtml(row, i);
    }
    html += '<td class="num month-col" data-ostatok="' + (row.ostatok ?? 0) + '">' + fmtNum(row.ostatok) + "</td>";
    html += "<td>" + statusBadge(row.status) + "</td>";
    html += "</tr>";
  }

  tbody.innerHTML = html || '<tr><td colspan="19" style="text-align:center;color:#b2bec3;">Нет данных</td></tr>';
  enableColumnResize("tableL3");
}

async function saveForecasts3() {
  const data_sreza = getCurrentDataSreza();
  if (!data_sreza) return;
  const msg = el("msgL3");
  msg.textContent = "Сохранение..."; msg.className = "msg";

  // Собираем значения ТОЛЬКО из видимых инпутов. Для невидимых (отфильтрованных)
  // строк значения берём из L3_ROWS — они не должны затираться.
  const byKbk = {};
  document.querySelectorAll("#tableL3 input.cell").forEach(inp => {
    const kbkId = String(inp.dataset.kbkId);
    const month = inp.dataset.month;
    if (!byKbk[kbkId]) byKbk[kbkId] = {};
    const raw = inp.dataset.raw;
    byKbk[kbkId][month] = (raw === "" || raw === null || raw === undefined) ? null : Number(raw);
  });

  const rows = [];
  for (const row of L3_ROWS) {
    const payloadRow = {
      kbk_id: row.id,
      kod_vedomstva: row.kod_vedomstva,
      vid_rashoda: row.vid_rashoda,
      kod_meropriyatiya: row.kod_meropriyatiya,
      kod_istochnika: row.kod_istochnika,
      id_uroven_1: row.id_uroven_1,
    };
    for (let i = 1; i <= 12; i++) {
      const key = "m" + i;
      if (LOCKED_MONTHS.includes(key)) continue;

      const edited = byKbk[String(row.id)];
      let v;
      if (edited && Object.prototype.hasOwnProperty.call(edited, key)) {
        // Пользователь редактировал эту ячейку в текущей сессии — берём из инпута (может быть null)
        v = edited[key];
      } else {
        // Невидимая строка или не тронутая ячейка — берём текущее значение из row
        v = row[key];
        if (v === null || v === undefined || v === "") v = null;
        else v = Number(v);
      }
      // Отправляем ВСЕ разрешённые месяцы, включая null (очистка)
      payloadRow[key] = v;
    }
    rows.push(payloadRow);
  }

  try {
    const r = await fetch("/api/save_forecast", {
      method: "POST", headers: {"Content-Type":"application/json"},
      body: JSON.stringify({data_sreza, rows})
    });
    const data = await r.json();
    if (!r.ok) { msg.textContent = "Ошибка: " + (data.detail || r.status); msg.className = "msg err"; return; }
    let txt = `Сохранено строк: ${data.updated}`;
    if (data.skipped_not_found) txt += `, не найдено КБК: ${data.skipped_not_found}`;
    if (data.skipped_locked) txt += `, заблокировано: ${data.skipped_locked}`;
    if (data.skipped_approved) txt += `, утверждено: ${data.skipped_approved}`;
    msg.textContent = txt; msg.className = "msg ok";
    loadRows3();
  } catch(e) { msg.textContent = "Сетевая ошибка"; msg.className = "msg err"; }
}

async function markChecking3() {
  const data_sreza = getCurrentDataSreza();
  if (!data_sreza) return;
  if (!confirm("Отправить прогноз на проверку? После этого редактирование будет недоступно.")) return;
  const msg = el("msgL3");
  msg.textContent = "Отправка..."; msg.className = "msg";
  try {
    const r = await fetch("/api/mark_ready", {
      method: "POST", headers: {"Content-Type":"application/json"},
      body: JSON.stringify({data_sreza})
    });
    const data = await r.json();
    if (!r.ok) { msg.textContent = "Ошибка: " + (data.detail || r.status); msg.className = "msg err"; return; }
    msg.textContent = "Отправлено на проверку"; msg.className = "msg ok";
    loadRows3();
  } catch(e) { msg.textContent = "Сетевая ошибка"; msg.className = "msg err"; }
}

async function requestEdit3() {
  const data_sreza = getCurrentDataSreza();
  if (!data_sreza) return;
  const msg = el("msgL3");
  msg.textContent = "Переход в режим редактирования..."; msg.className = "msg";
  try {
    const r = await fetch("/api/request_edit", {
      method: "POST", headers: {"Content-Type":"application/json"},
      body: JSON.stringify({data_sreza})
    });
    const data = await r.json();
    if (!r.ok) { msg.textContent = "Ошибка: " + (data.detail || r.status); msg.className = "msg err"; return; }
    msg.textContent = "Можно редактировать"; msg.className = "msg ok";
    loadRows3();
  } catch(e) { msg.textContent = "Сетевая ошибка"; msg.className = "msg err"; }
}

async function prefillFromPrevPeriod() {
  const data_sreza = getCurrentDataSreza();
  if (!data_sreza) return;

  if (L3_PBS_STATUS !== STATUS_OPEN && L3_PBS_STATUS !== STATUS_EDITED) {
    alert("Загрузить данные прошлого периода можно только в статусе Открыто или На редактировании.");
    return;
  }

  var prefillMsg = "Загрузить данные из предыдущего периода в пустые разрешённые ячейки?";
  prefillMsg += String.fromCharCode(10) + String.fromCharCode(10);
  prefillMsg += "Уже заполненные значения не будут изменены.";
  if (!confirm(prefillMsg)) return;

  const msg = el("msgL3");
  msg.textContent = "Загрузка данных прошлого периода..."; msg.className = "msg";

  try {
    const r = await fetch("/api/prefill_prev_period?data_sreza=" + encodeURIComponent(data_sreza));
    let data = null;
    let rawText = "";
    try {
      rawText = await r.text();
      data = rawText ? JSON.parse(rawText) : {};
    } catch (parseErr) {
      msg.textContent = "Ошибка сервера (" + r.status + "): " + rawText.slice(0, 300);
      msg.className = "msg err";
      return;
    }
    if (!r.ok) {
      msg.textContent = "Ошибка: " + (data.detail || r.status);
      msg.className = "msg err";
      return;
    }

    const cells = data.cells || {};
    const isAllowed = (key) => !LOCKED_MONTHS.includes(key);

    let filledCells = 0;
    let touchedRows = 0;

    for (const row of L3_ROWS) {
      const kbkId = String(row.id);
      const rowCells = cells[kbkId];
      if (!rowCells) continue;

      let rowTouched = false;
      for (const key of Object.keys(rowCells)) {
        if (!isAllowed(key)) continue;
        const cur = row[key];
        if (cur === null || cur === undefined || cur === "") {
          row[key] = rowCells[key];
          filledCells += 1;
          rowTouched = true;
        }
      }
      if (rowTouched) touchedRows += 1;
    }

    renderTableL3();
    updateL3Buttons();

  if (filledCells === 0) {
      msg.textContent = data.reason || "Нет данных для заполнения: все разрешённые ячейки уже заполнены или в прошлом периоде нет значений.";
      msg.className = "msg";
    } else {
      msg.textContent = "Заполнено ячеек: " + filledCells
        + " (строк: " + touchedRows + "). Источник: " + data.prev_period
        + ". Не забудьте нажать Сохранить.";
      msg.className = "msg ok";
    }
  } catch (e) {
    msg.textContent = "Сетевая ошибка: " + e.message;
    msg.className = "msg err";
  }
}

// ============ 2 УРОВЕНЬ ============

// ============ 2 УРОВЕНЬ ============
let L2_FILTER = { ved: "", vr: "", mer: "", ist: "" };

function _normFilterValue(s) {
  return String(s || "").trim().toLowerCase();
}

function _rowMatchesFilter(row) {
  const f = L2_FILTER;
  if (f.ved && !_matchCondition(row.kod_vedomstva, f.ved, f.ved_cond)) return false;
  if (f.vr  && !_matchCondition(row.vid_rashoda, f.vr, f.vr_cond)) return false;
  if (f.mer && !_matchCondition(row.kod_meropriyatiya, f.mer, f.mer_cond)) return false;
  if (f.ist && !_matchCondition(row.kod_istochnika, f.ist, f.ist_cond)) return false;
  return true;
}

function _filterActive() {
  const f = L2_FILTER;
  return !!(f.ved || f.vr || f.mer || f.ist);
}

function applyL2Filter() {
  L2_FILTER = {
    ved: (el("fltVed")?.value || "").trim(),
    vr:  (el("fltVr")?.value  || "").trim(),
    mer: (el("fltMer")?.value || "").trim(),
    ist: (el("fltIst")?.value || "").trim(),
    ved_cond: el("condVedL2")?.value || "eq",
    vr_cond:  el("condVrL2")?.value || "eq",
    mer_cond: el("condMerL2")?.value || "eq",
    ist_cond: el("condIstL2")?.value || "eq"
  };
  renderTableL2(L2_TOTALS_LAST);
  renderPbsGroups();
  const hint = el("fltHintL2");
  if (hint) hint.textContent = _filterActive() ? "Фильтр активен" : "";
}

function clearL2Filter() {
  ["fltVed", "fltVr", "fltMer", "fltIst"].forEach(id => { const i = el(id); if (i) i.value = ""; });
  ["condVedL2", "condVrL2", "condMerL2", "condIstL2"].forEach(id => { const i = el(id); if (i) i.value = "eq"; });
  applyL2Filter();
}

async function loadRows2() {
  const data_sreza = getCurrentDataSreza();
  if (!data_sreza) return;
  el("msgL2").textContent = "";
  try {
    const r = await fetch("/user/get_subordinate_rows?data_sreza=" + encodeURIComponent(data_sreza));
    if (!r.ok) { el("msgL2").textContent = "Ошибка загрузки"; return; }
    const data = await r.json();
    LOCKED_MONTHS = data.locked_months || [];
    L2_ROWS = data.rows || [];
    L2_TOTALS_LAST = data.totals || null;
    L2_MONTH = keyToMonthYear(data_sreza).month;
    renderTableL2(L2_TOTALS_LAST);
    await loadGrbsStatus();
    updateL2Buttons();
  } catch(e) { el("msgL2").textContent = "Сетевая ошибка"; }
}

async function loadGrbsStatus() {
  const data_sreza = getCurrentDataSreza();
  if (!data_sreza) return;
  try {
    const r = await fetch("/api/user/grbs_status?data_sreza=" + encodeURIComponent(data_sreza));
    if (!r.ok) return;
    const data = await r.json();
    L2_GRBS_STATUS = data.status || STATUS_OPEN;
  } catch(e) {}
}

function renderTableL2(totals) {
  const thead = el("tableL2").querySelector("thead");
  const tbody = el("tableL2").querySelector("tbody");

  // Заголовки: 4 КБК (фиксированные) + Статус + СБР + 12 месяцев + Контроль СБР + Остаток
  const headDefs = [
    { label: "Ведомство",     cls: "kbk-col" },
    { label: "ВР",            cls: "kbk-col" },
    { label: "Мероприятие",   cls: "kbk-col" },
    { label: "Источник",      cls: "kbk-col kbk-col-last" },
    { label: "Статус",        cls: "" },
    { label: "СБР",           cls: "month-col" }
  ];
  for (let i = 0; i < MONTH_NAMES.length; i++) {
    headDefs.push({ label: MONTH_NAMES[i], cls: "month-col" });
  }
  headDefs.push({ label: "Контроль СБР", cls: "month-col" });
  headDefs.push({ label: "Остаток",      cls: "month-col" });

  thead.innerHTML = "<tr>" + headDefs.map(function(d) {
    return '<th class="' + d.cls + '"><span class="th-inner">' + d.label + "</span></th>";
  }).join("") + "</tr>";

  const rowsToRender = _filterActive() ? L2_ROWS.filter(_rowMatchesFilter) : L2_ROWS;
  let html = "";
  for (const row of rowsToRender) {
    html += "<tr>";
    html += '<td class="left kbk-col">' + escapeHtml(row.kod_vedomstva) + "</td>";
    html += '<td class="kbk-col">' + escapeHtml(row.vid_rashoda) + "</td>";
    html += '<td class="kbk-col">' + escapeHtml(row.kod_meropriyatiya) + "</td>";
    html += '<td class="kbk-col kbk-col-last">' + escapeHtml(row.kod_istochnika) + "</td>";
    html += "<td>" + statusBadge(row.status) + "</td>";
    html += '<td class="num month-col">' + fmtNum(row.summa_sbr) + "</td>";

    for (let i = 1; i <= 12; i++) {
      const key = "m" + i;
      const isLocked = LOCKED_MONTHS.includes(key);
      const v = row[key];
      if (isLocked) {
        html += '<td class="num locked month-col">' + (v === null || v === undefined ? "—" : fmtNum(v)) + "</td>";
      } else {
        html += '<td class="num month-col">' + fmtNum(v) + "</td>";
      }
    }

    html += '<td class="month-col">' + sbrControlBadge(row.sbr_control) + "</td>";
    html += '<td class="num month-col">' + fmtNum(row.ostatok) + "</td>";
    html += "</tr>";
  }

  tbody.innerHTML = html || '<tr><td colspan="19" style="text-align:center;color:#b2bec3;">Нет данных</td></tr>';
  enableColumnResize("tableL2");

  if (totals) {
    const t_sbr = Number(totals.sbr) || 0;
    const t_fact = Number(totals.fact) || 0;
    const t_progn = Number(totals.progn) || 0;
    const t_diff = Number(totals.diff) || 0;
    const t_control = totals.control || "ok";

    el("totalsL2").innerHTML =
      "<div>СБР: <b>" + fmtNum(t_sbr) + "</b></div>" +
      "<div>Факт: <b>" + fmtNum(t_fact) + "</b></div>" +
      "<div>Прогноз: <b>" + fmtNum(t_progn) + "</b></div>" +
      "<div>Остаток: <b>" + fmtNum(t_diff) + "</b> " + sbrControlBadge(t_control) + "</div>";
  }
}

function updateL2Buttons() {
  const st = L2_GRBS_STATUS || STATUS_OPEN;
  const badge = el("grbsStatusBadge");
  if (badge) badge.innerHTML = "Статус: " + statusBadge(st);

  const canForm = (
    st === STATUS_OPEN || st === STATUS_SAVED ||
    st === STATUS_CHECKING || st === STATUS_EDITED ||
    st === STATUS_FORMED_L2
  );
  const isFormed2 = (st === STATUS_FORMED_L2);
  const canEdit = (
    st === STATUS_OPEN || st === STATUS_SAVED ||
    st === STATUS_CHECKING || st === STATUS_EDITED ||
    st === STATUS_FORMED_L2
  );

  el("btnFormSvod").disabled = !canForm;
  el("btnMarkReady2").disabled = !isFormed2;
  el("btnSendAllToEdit").disabled = !canEdit;
}

async function formSvod() {
  const data_sreza = getCurrentDataSreza();
  if (!data_sreza) return;
  const msg = el("msgL2");
  msg.textContent = "Формирование свода..."; msg.className = "msg";
  try {
    const r = await fetch("/api/form_svod", {
      method: "POST", headers: {"Content-Type":"application/json"},
      body: JSON.stringify({data_sreza})
    });
    const data = await r.json();
    if (!r.ok) { msg.textContent = "Ошибка: " + (data.detail || r.status); msg.className = "msg err"; return; }
    msg.textContent = "Свод сформирован. Обновлено строк: " + data.updated; msg.className = "msg ok";
    loadRows2(); loadPbsGroups();
  } catch(e) { msg.textContent = "Сетевая ошибка"; msg.className = "msg err"; }
}

async function markReady2() {
  const data_sreza = getCurrentDataSreza();
  if (!data_sreza) return;
  if (!confirm("Отметить все прогнозы как «Готов к проверке»?")) return;
  const msg = el("msgL2");
  msg.textContent = "Отправка..."; msg.className = "msg";
  try {
    const r = await fetch("/api/mark_ready_2", {
      method: "POST", headers: {"Content-Type":"application/json"},
      body: JSON.stringify({data_sreza})
    });
    const data = await r.json();
    if (!r.ok) { msg.textContent = "Ошибка: " + (data.detail || r.status); msg.className = "msg err"; return; }
    msg.textContent = "Готов к проверке. Обновлено: " + data.updated; msg.className = "msg ok";
    loadRows2(); loadPbsGroups();
  } catch(e) { msg.textContent = "Сетевая ошибка"; msg.className = "msg err"; }
}

function togglePrintMenu(ev, menuId) {
  ev.stopPropagation();
  document.querySelectorAll(".dropdown-menu.show").forEach(m => m.classList.remove("show"));
  const menu = el(menuId);
  if (menu) menu.classList.toggle("show");
}

function printSvod(form) {
  document.querySelectorAll(".dropdown-menu.show").forEach(m => m.classList.remove("show"));
  const data_sreza = getCurrentDataSreza();
  if (!data_sreza) { alert("Выберите период"); return; }
  const url = "/api/export/svod?data_sreza=" + encodeURIComponent(data_sreza) + "&form=" + encodeURIComponent(form || "full");
  window.open(url, "_blank");
}

async function sendToEditAll() {
  const data_sreza = getCurrentDataSreza();
  if (!data_sreza) return;
  if (!confirm("Отправить всех ПБС на редактирование?")) return;
  await _postSendToEdit(data_sreza, null);
}

async function sendToEditOne(idUroven1) {
  const data_sreza = getCurrentDataSreza();
  if (!data_sreza) return;
  if (!confirm(`Отправить на редактирование ПБС "${idUroven1}"?`)) return;
  await _postSendToEdit(data_sreza, idUroven1);
}

async function _postSendToEdit(data_sreza, idUroven1) {
  const msg = el("msgL2");
  msg.textContent = "Отправка на редактирование..."; msg.className = "msg";
  try {
    const r = await fetch("/api/send_to_edit", {
      method: "POST", headers: {"Content-Type":"application/json"},
      body: JSON.stringify({data_sreza, id_uroven_1: idUroven1})
    });
    let data = null;
    let rawText = "";
    try {
      rawText = await r.text();
      data = rawText ? JSON.parse(rawText) : {};
    } catch (parseErr) {
      msg.textContent = "Ошибка сервера (" + r.status + "): " + rawText.slice(0, 300);
      msg.className = "msg err";
      return;
    }
    if (!r.ok) {
      msg.textContent = "Ошибка: " + (data.detail || r.status);
      msg.className = "msg err";
      return;
    }
    msg.textContent = "Отправлено на редактирование: " + (data.updated || 0);
    msg.className = "msg ok";
    loadRows2();
    loadPbsGroups();
  } catch(e) {
    msg.textContent = "Сетевая ошибка: " + e.message;
    msg.className = "msg err";
  }
}

async function loadPbsGroups() {
  const data_sreza = getCurrentDataSreza();
  if (!data_sreza) return;
  try {
    const r = await fetch("/user/get_pbs_breakdown?data_sreza=" + encodeURIComponent(data_sreza));
    if (!r.ok) return;
    const data = await r.json();
    PBS_GROUPS = data.groups || [];
    renderPbsGroups();
    updateL2Buttons();
  } catch(e) {}
}

function renderPbsGroups() {
  const container = el("pbsGroups");
  if (!PBS_GROUPS.length) {
    container.innerHTML = `<div style="color:#b2bec3;font-size:13px;">Нет данных по ПБС</div>`;
    updateL2Buttons();
    return;
  }

  const filtering = _filterActive();
  const filteredGroups = [];
  for (const g of PBS_GROUPS) {
    const visibleRows = filtering ? (g.rows || []).filter(_rowMatchesFilter) : (g.rows || []);
    if (filtering && visibleRows.length === 0) continue;
    filteredGroups.push({ g, visibleRows });
  }

  if (filtering && filteredGroups.length === 0) {
    container.innerHTML = `<div style="color:#b2bec3;font-size:13px;">По фильтру ничего не найдено</div>`;
    updateL2Buttons();
    return;
  }

  let html = "";
  filteredGroups.forEach((item, gi) => {
    const g = item.g;
    const rowsForRender = item.visibleRows;
    const canSend = (g.status === STATUS_FORMED_L2 || g.status === STATUS_READY);

    html += `<div class="pbs-group">`;
    html += `<div class="pbs-group-header" onclick="togglePbsGroup(${gi})" id="pbsHead${gi}">`;
    html += `<span class="arrow">▶</span>`;
    if (g.full_name) {
      html += `<b>${escapeHtml(g.full_name)}</b>`;
      html += `<span style="color:#b2bec3;font-size:12px;">(${escapeHtml(g.id_uroven_1)})</span>`;
    } else {
      html += `<b>${escapeHtml(g.id_uroven_1)}</b>`;
      if (g.username) html += `<span style="color:#b2bec3;font-size:12px;">(${escapeHtml(g.username)})</span>`;
    }
    html += ` ${statusBadge(g.status)}`;
    if (g.vedomstva) html += `<span style="color:#b2bec3;font-size:12px;">вед: ${escapeHtml(g.vedomstva)}</span>`;
    html += `<span style="color:#b2bec3;font-size:12px;">строк: ${rowsForRender.length}${filtering && rowsForRender.length !== (g.rows || []).length ? " / " + (g.rows || []).length : ""}</span>`;
    html += `<span class="spacer"></span>`;
    if (canSend) {
      html += `<button class="btn btn-secondary btn-small"
        onclick="event.stopPropagation(); sendToEditOne('${escapeHtml(g.id_uroven_1)}')"
        title="Отправить этого ПБС на редактирование">На редактирование</button>`;
    }
    html += `</div>`;

    html += `<div class="pbs-group-body${filtering ? "" : " hidden"}" id="pbsBody${gi}">`;
    if (!rowsForRender.length) {
      html += `<div style="padding:10px 6px;color:#b2bec3;font-size:12px;">Прогноз ещё не введён</div>`;
    } else {
      html += `<div class="table-wrap"><table class="data"><thead><tr>`;
      html += ["КБК ID","Ведомство","ВР","Мероприятие","Источник","СБР", ...MONTH_NAMES, "Статус"].map(c => `<th>${c}</th>`).join("");
      html += `</tr></thead><tbody>`;
      for (const row of rowsForRender) {
        html += "<tr>";
        html += `<td>${row.kbk_id}</td>`;
        html += `<td>${escapeHtml(row.kod_vedomstva)}</td>`;
        html += `<td>${escapeHtml(row.vid_rashoda)}</td>`;
        html += `<td>${escapeHtml(row.kod_meropriyatiya)}</td>`;
        html += `<td>${escapeHtml(row.kod_istochnika)}</td>`;
        html += `<td class="num">${fmtNum(row.summa_sbr)}</td>`;
        for (let i = 1; i <= 12; i++) {
          const v = row["pbs_m" + i];
          html += `<td class="num">${v === null || v === undefined ? "—" : fmtNum(v)}</td>`;
        }
        html += `<td>${statusBadge(row.status)}</td>`;
        html += "</tr>";
      }
      html += `</tbody></table></div>`;
    }
    html += `</div></div>`;
  });
  container.innerHTML = html;
  updateL2Buttons();
}

function togglePbsGroup(gi) {
  const head = el("pbsHead" + gi);
  const body = el("pbsBody" + gi);
  if (!head || !body) return;
  head.classList.toggle("open");
  body.classList.toggle("hidden");
}

// ============ 1 УРОВЕНЬ ============
let L1_FILTER = { ved: "", vr: "", mer: "", ist: "" };

function _rowMatchesFilterL1(row) {
  const f = L1_FILTER;
  if (f.ved && !_matchCondition(row.kod_vedomstva, f.ved, f.ved_cond)) return false;
  if (f.vr  && !_matchCondition(row.vid_rashoda, f.vr, f.vr_cond)) return false;
  if (f.mer && !_matchCondition(row.kod_meropriyatiya, f.mer, f.mer_cond)) return false;
  if (f.ist && !_matchCondition(row.kod_istochnika, f.ist, f.ist_cond)) return false;
  return true;
}

function _filterActiveL1() {
  const f = L1_FILTER;
  return !!(f.ved || f.vr || f.mer || f.ist);
}

function applyL1Filter() {
  L1_FILTER = {
    ved: (el("fltVedL1")?.value || "").trim(),
    vr:  (el("fltVrL1")?.value  || "").trim(),
    mer: (el("fltMerL1")?.value || "").trim(),
    ist: (el("fltIstL1")?.value || "").trim(),
    ved_cond: el("condVedL1")?.value || "eq",
    vr_cond:  el("condVrL1")?.value || "eq",
    mer_cond: el("condMerL1")?.value || "eq",
    ist_cond: el("condIstL1")?.value || "eq"
  };
  renderTableL1();
  renderGrbsGroups();
  const hint = el("fltHintL1");
  if (hint) hint.textContent = _filterActiveL1() ? "Фильтр активен" : "";
}

function clearL1Filter() {
  ["fltVedL1", "fltVrL1", "fltMerL1", "fltIstL1"].forEach(id => { const i = el(id); if (i) i.value = ""; });
  ["condVedL1", "condVrL1", "condMerL1", "condIstL1"].forEach(id => { const i = el(id); if (i) i.value = "eq"; });
  applyL1Filter();
}

async function loadLevel1() {
  const data_sreza = getCurrentDataSreza();
  if (!data_sreza) return;
  el("msgL1").textContent = "";
  try {
    const r = await fetch("/user/get_level2_breakdown?data_sreza=" + encodeURIComponent(data_sreza));
    if (!r.ok) { el("msgL1").textContent = "Ошибка загрузки"; return; }
    const data = await r.json();
    
    LOCKED_MONTHS = data.locked_months || [];
    L1_SVOD_ROWS = data.svod_rows || [];
    L1_TOTALS = data.totals || null;
    L1_GROUPS = data.groups || [];   // <-- Убедитесь, что данные групп сохраняются
    L1_STATUS = data.level1_status || STATUS_OPEN;
    L1_MONTH = keyToMonthYear(data_sreza).month;
    
    renderTableL1();
    renderTotalsL1();
    renderGrbsGroups();  // <-- ВОТ ЭТА СТРОКА ДОЛЖНА БЫТЬ!
    updateL1Buttons();
  } catch(e) { el("msgL1").textContent = "Сетевая ошибка"; }
}

function renderTableL1() {
  const thead = el("tableL1").querySelector("thead");
  const tbody = el("tableL1").querySelector("tbody");

  // Заголовки: 4 КБК (фиксированные) + СБР + 12 месяцев + Остаток + Контроль
  const headDefs = [
    { label: "Ведомство",     cls: "kbk-col" },
    { label: "ВР",            cls: "kbk-col" },
    { label: "Мероприятие",   cls: "kbk-col" },
    { label: "Источник",      cls: "kbk-col kbk-col-last" },
    { label: "СБР",           cls: "month-col" }
  ];
  for (let i = 0; i < MONTH_NAMES.length; i++) {
    headDefs.push({ label: MONTH_NAMES[i], cls: "month-col" });
  }
  headDefs.push({ label: "Остаток", cls: "month-col" });
  headDefs.push({ label: "Контроль СБР", cls: "month-col" });

  thead.innerHTML = "<tr>" + headDefs.map(function(d) {
    return '<th class="' + d.cls + '"><span class="th-inner">' + d.label + "</span></th>";
  }).join("") + "</tr>";

  // Фильтрация (если используется на L1) — _filterActiveL1, _rowMatchesFilterL1
  // Если переменные называются иначе, замените их на свои.
  let rowsToRender = L1_SVOD_ROWS;
  if (typeof _filterActiveL1 === "function" && _filterActiveL1()) {
      rowsToRender = L1_SVOD_ROWS.filter(_rowMatchesFilterL1);
  }

  let html = "";
  for (const row of rowsToRender) {
    html += "<tr>";
    html += '<td class="left kbk-col">' + escapeHtml(row.kod_vedomstva) + "</td>";
    html += '<td class="kbk-col">' + escapeHtml(row.vid_rashoda) + "</td>";
    html += '<td class="kbk-col">' + escapeHtml(row.kod_meropriyatiya) + "</td>";
    html += '<td class="kbk-col kbk-col-last">' + escapeHtml(row.kod_istochnika) + "</td>";
    
    html += '<td class="num month-col">' + fmtNum(row.summa_sbr) + "</td>";

    // Месяца
    for (let i = 1; i <= 12; i++) {
      const key = "m" + i;
      const isLocked = LOCKED_MONTHS.includes(key);
      const v = row[key];
      
      if (isLocked) {
        html += '<td class="num locked month-col">' + (v === null || v === undefined ? "—" : fmtNum(v)) + "</td>";
      } else {
        html += '<td class="num month-col">' + fmtNum(v) + "</td>";
      }
    }

    // Остаток и Контроль
    html += '<td class="num month-col">' + fmtNum(row.ostatok) + "</td>";
    html += '<td class="month-col">' + sbrControlBadge(row.sbr_control) + "</td>";
    html += "</tr>";
  }

  // 19 колонок (4 КБК + СБР + 12 мес + Остаток + Контроль)
  tbody.innerHTML = html || '<tr><td colspan="19" style="text-align:center;color:#b2bec3;">Нет данных</td></tr>';
  
  // Включаем фиксацию и ресайз
  enableColumnResize("tableL1");
}

function renderTotalsL1() {
  const block = el("totalsL1");
  if (!block || !L1_TOTALS) return;

  const t_sbr = Number(L1_TOTALS.sbr) || 0;
  const t_fact = Number(L1_TOTALS.fact) || 0;
  const t_progn = Number(L1_TOTALS.progn) || 0;
  const t_diff = Number(L1_TOTALS.diff) || 0;
  const t_control = L1_TOTALS.control || "ok";

  block.innerHTML = 
    "<div>СБР: <b>" + fmtNum(t_sbr) + "</b></div>" +
    "<div>Факт: <b>" + fmtNum(t_fact) + "</b></div>" +
    "<div>Прогноз: <b>" + fmtNum(t_progn) + "</b></div>" +
    "<div>Остаток: <b>" + fmtNum(t_diff) + "</b> " + sbrControlBadge(t_control) + "</div>";
}

function renderGrbsGroups() {
  const container = el("grbsGroups");
  if (!L1_GROUPS.length) {
    container.innerHTML = `<div style="color:#b2bec3;font-size:13px;">Нет данных по ГРБС</div>`;
    return;
  }

  const filtering = _filterActiveL1();
  const filteredGroups = [];
  for (const g of L1_GROUPS) {
    const visibleRows = filtering ? (g.rows || []).filter(_rowMatchesFilterL1) : (g.rows || []);
    if (filtering && visibleRows.length === 0) continue;
    filteredGroups.push({ g, visibleRows });
  }

  if (filtering && filteredGroups.length === 0) {
    container.innerHTML = `<div style="color:#b2bec3;font-size:13px;">По фильтру ничего не найдено</div>`;
    return;
  }

  let html = "";
  filteredGroups.forEach((item, gi) => {
    const g = item.g;
    const rowsForRender = item.visibleRows;
    const canSend = (g.status !== STATUS_APPROVED);

    html += `<div class="pbs-group">`;
    html += `<div class="pbs-group-header" onclick="toggleGrbsGroup(${gi})" id="grbsHead${gi}">`;
    html += `<span class="arrow">▶</span>`;
    if (g.full_name) {
      html += `<b>${escapeHtml(g.full_name)}</b>`;
      html += `<span style="color:#b2bec3;font-size:12px;">(${escapeHtml(g.id_grbs)})</span>`;
    } else {
      html += `<b>${escapeHtml(g.id_grbs)}</b>`;
      if (g.username) html += `<span style="color:#b2bec3;font-size:12px;">(${escapeHtml(g.username)})</span>`;
    }
    html += ` ${statusBadge(g.status)}`;
    if (g.vedomstva) html += `<span style="color:#b2bec3;font-size:12px;">вед: ${escapeHtml(g.vedomstva)}</span>`;
    html += `<span style="color:#b2bec3;font-size:12px;">строк: ${rowsForRender.length}${filtering && rowsForRender.length !== (g.rows || []).length ? " / " + (g.rows || []).length : ""}</span>`;
    html += `<span class="spacer"></span>`;
    if (canSend) {
      html += `<button class="btn btn-secondary btn-small"
        onclick="event.stopPropagation(); level1SendToEditOne('${escapeHtml(g.id_grbs)}')"
        title="Отправить этого ГРБС на редактирование">На редактирование</button>`;
    }
    html += `</div>`;

    html += `<div class="pbs-group-body${filtering ? "" : " hidden"}" id="grbsBody${gi}">`;
    if (!rowsForRender.length) {
      html += `<div style="padding:10px 6px;color:#b2bec3;font-size:12px;">Нет данных</div>`;
    } else {
      html += `<div class="table-wrap"><table class="data"><thead><tr>`;
      html += ["Ведомство","ВР","Мероприятие","Источник","СБР", ...MONTH_NAMES].map(c => `<th>${c}</th>`).join("");
      html += `</tr></thead><tbody>`;
      for (const row of rowsForRender) {
        html += "<tr>";
        html += `<td>${escapeHtml(row.kod_vedomstva)}</td>`;
        html += `<td>${escapeHtml(row.vid_rashoda)}</td>`;
        html += `<td>${escapeHtml(row.kod_meropriyatiya)}</td>`;
        html += `<td>${escapeHtml(row.kod_istochnika)}</td>`;
        html += `<td class="num">${fmtNum(row.summa_sbr)}</td>`;
        for (let i = 1; i <= 12; i++) {
          const v = row["m" + i];
          html += `<td class="num">${v === null || v === undefined ? "—" : fmtNum(v)}</td>`;
        }
        html += "</tr>";
      }
      html += `</tbody></table></div>`;
    }
    html += `</div></div>`;
  });
  container.innerHTML = html;
}

function toggleGrbsGroup(gi) {
  const head = el("grbsHead" + gi);
  const body = el("grbsBody" + gi);
  if (!head || !body) return;
  head.classList.toggle("open");
  body.classList.toggle("hidden");
}

function updateL1Buttons() {
  const badge = el("level1StatusBadge");
  if (badge) badge.innerHTML = "Статус свода: " + statusBadge(L1_STATUS);

  const isApproved = (L1_STATUS === STATUS_APPROVED);
  const isFormedL1 = (L1_STATUS === STATUS_FORMED_L1);

  el("btnL1FormSvod").disabled = isApproved;
  el("btnL1SendAllToEdit").disabled = isApproved;
  el("btnL1Approve").disabled = !isFormedL1;
  el("btnL1CancelApprove").disabled = !isApproved;
}

async function level1FormSvod() {
  const data_sreza = getCurrentDataSreza();
  if (!data_sreza) return;
  const msg = el("msgL1");
  msg.textContent = "Формирование свода..."; msg.className = "msg";
  try {
    const r = await fetch("/api/level1/form_svod", {
      method: "POST", headers: {"Content-Type":"application/json"},
      body: JSON.stringify({data_sreza})
    });
    const data = await r.json();
    if (!r.ok) { msg.textContent = "Ошибка: " + (data.detail || r.status); msg.className = "msg err"; return; }
    msg.textContent = "Свод сформирован"; msg.className = "msg ok";
    loadLevel1();
  } catch(e) { msg.textContent = "Сетевая ошибка"; msg.className = "msg err"; }
}

async function level1SendToEditAll() {
  const data_sreza = getCurrentDataSreza();
  if (!data_sreza) return;
  if (!confirm("Отправить всех ГРБС на редактирование?")) return;
  await _postLevel1SendToEdit(data_sreza, null);
}
async function level1SendToEditOne(idGrbs) {
  const data_sreza = getCurrentDataSreza();
  if (!data_sreza) return;
  if (!confirm(`Отправить на редактирование ГРБС "${idGrbs}"?`)) return;
  await _postLevel1SendToEdit(data_sreza, idGrbs);
}
async function _postLevel1SendToEdit(data_sreza, idGrbs) {
  const msg = el("msgL1");
  msg.textContent = "Отправка на редактирование..."; msg.className = "msg";
  try {
    const r = await fetch("/api/level1/send_to_edit", {
      method: "POST", headers: {"Content-Type":"application/json"},
      body: JSON.stringify({data_sreza, id_grbs: idGrbs})
    });
    let data = null;
    let rawText = "";
    try {
      rawText = await r.text();
      data = rawText ? JSON.parse(rawText) : {};
    } catch (parseErr) {
      msg.textContent = "Ошибка сервера (" + r.status + "): " + rawText.slice(0, 300);
      msg.className = "msg err";
      return;
    }
    if (!r.ok) {
      msg.textContent = "Ошибка: " + (data.detail || r.status);
      msg.className = "msg err";
      return;
    }
    let txt = "Отправлено на редактирование: " + data.updated;
    if (data.verify_statuses) {
      const parts = Object.entries(data.verify_statuses).map(([k, v]) => `${k}=${v}`);
      if (parts.length) txt += " | " + parts.join(", ");
    }
    msg.textContent = txt; msg.className = "msg ok";
    loadLevel1();
  } catch(e) { msg.textContent = "Сетевая ошибка: " + e.message; msg.className = "msg err"; }
}

async function level1Approve() {
  const data_sreza = getCurrentDataSreza();
  if (!data_sreza) return;
  if (!confirm("Утвердить свод? Все уровни перейдут в статус «Утверждено».")) return;
  const msg = el("msgL1");
  msg.textContent = "Утверждение..."; msg.className = "msg";
  try {
    const r = await fetch("/api/level1/approve", {
      method: "POST", headers: {"Content-Type":"application/json"},
      body: JSON.stringify({data_sreza})
    });
    const data = await r.json();
    if (!r.ok) { msg.textContent = "Ошибка: " + (data.detail || r.status); msg.className = "msg err"; return; }
    msg.textContent = "Свод утверждён"; msg.className = "msg ok";
    loadLevel1();
  } catch(e) { msg.textContent = "Сетевая ошибка"; msg.className = "msg err"; }
}
async function level1CancelApprove() {
  const data_sreza = getCurrentDataSreza();
  if (!data_sreza) return;
  if (!confirm("Отменить утверждение свода? Статус вернётся в «Сформирован свод консолидатором».")) return;
  const msg = el("msgL1");
  msg.textContent = "Отмена утверждения..."; msg.className = "msg";
  try {
    const r = await fetch("/api/level1/cancel_approve", {
      method: "POST", headers: {"Content-Type":"application/json"},
      body: JSON.stringify({data_sreza})
    });
    const data = await r.json();
    if (!r.ok) { msg.textContent = "Ошибка: " + (data.detail || r.status); msg.className = "msg err"; return; }
    msg.textContent = "Утверждение отменено. Статус: Сформирован свод консолидатором"; msg.className = "msg ok";
    loadLevel1();
  } catch(e) { msg.textContent = "Сетевая ошибка"; msg.className = "msg err"; }
}

async function uploadPrimaryData() {
  const msg = el("msgAdmin");
  const fileInput = el("adminFile");
  if (!fileInput.files.length) { msg.textContent = "Выберите файл"; msg.className = "msg err"; return; }
  const y = el("adminYear").value;
  const m = String(el("adminMonth").value).padStart(2, "0");
  const data_sreza = y + "-" + m + "-01";
  const fd = new FormData();
  fd.append("file", fileInput.files[0]);
  fd.append("data_sreza", data_sreza);
  msg.textContent = "Загрузка..."; msg.className = "msg";
  try {
    const r = await fetch("/api/admin/upload_primary", {method:"POST", body: fd});
    let data = {};
    try { data = await r.json(); } catch (e) {}
    if (!r.ok) { msg.textContent = "Ошибка: " + (data.detail || r.status); msg.className = "msg err"; return; }
    msg.textContent = "Загружено строк: " + data.inserted + " (" + data_sreza + ")"; msg.className = "msg ok";
    if (CURRENT_MODE === "l2") { loadRows2(); loadPbsGroups(); }
    if (CURRENT_MODE === "l3") loadRows3();
    if (CURRENT_MODE === "l1") loadLevel1();
  } catch(e) { msg.textContent = "Сетевая ошибка"; msg.className = "msg err"; }
}

function getAdminDailyDataSreza() {
  const y = el("adminDailyYear").value;
  const m = String(el("adminDailyMonth").value).padStart(2, "0");
  return y + "-" + m + "-01";
}

function updateAdminDailyPreview() {
  const ds = getAdminDailyDataSreza();
  if (el("adminDailyPreview")) el("adminDailyPreview").textContent = ds;
}

async function onAdminDailyPeriodChange() {
  updateAdminDailyPreview();
  await loadAdminDailyConfig();
}

async function loadAdminDailyConfig() {
  const ds = getAdminDailyDataSreza();
  const grid = el("dailyDaysGrid");
  const cntEl = el("adminDailyKbkCount");
  if (!grid) return;

  try {
    const r = await fetch("/api/daily/locked_days?data_sreza=" + encodeURIComponent(ds));
    if (!r.ok) return;
    const data = await r.json();
    ADMIN_DAILY_LOCKED = data.locked_days || [];
    ADMIN_DAILY_DAYS_COUNT = data.days_in_month || 31;
    if (cntEl) cntEl.textContent = `(Загружено строк КБК: ${data.kbk_count || 0})`;
    renderDailyDaysGrid();
  } catch (e) {}
}

function renderDailyDaysGrid() {
  const grid = el("dailyDaysGrid");
  if (!grid) return;
  const y = Number(el("adminDailyYear").value);
  const m = Number(el("adminDailyMonth").value);
  const wdNames = ["Вс", "Пн", "Вт", "Ср", "Чт", "Пт", "Сб"];

  let html = "";
  for (let d = 1; d <= ADMIN_DAILY_DAYS_COUNT; d++) {
    const dt = new Date(y, m - 1, d);
    const wdName = wdNames[dt.getDay()];
    const isLocked = ADMIN_DAILY_LOCKED.includes(d);
    const bg = isLocked ? "#d63031" : "#f8f9fb";
    const color = isLocked ? "#fff" : "#2d3436";
    const border = isLocked ? "#d63031" : "#dfe6e9";

    html += `<button type="button" onclick="toggleDailyDayLock(${d})"
      style="width:46px; padding:6px 4px; border:1px solid ${border}; border-radius:6px; background:${bg}; color:${color}; cursor:pointer; text-align:center; line-height:1.2;">
      <div style="font-weight:700; font-size:13px;">${d}</div>
      <div style="font-size:10px; opacity:0.85;">${wdName}</div>
    </button>`;
  }
  grid.innerHTML = html;
}

function toggleDailyDayLock(day) {
  const idx = ADMIN_DAILY_LOCKED.indexOf(day);
  if (idx >= 0) {
    ADMIN_DAILY_LOCKED.splice(idx, 1);
  } else {
    ADMIN_DAILY_LOCKED.push(day);
  }
  renderDailyDaysGrid();
}

function resetDailyWeekendsDefault() {
  const y = Number(el("adminDailyYear").value);
  const m = Number(el("adminDailyMonth").value);
  const arr = [];
  for (let d = 1; d <= ADMIN_DAILY_DAYS_COUNT; d++) {
    const wd = new Date(y, m - 1, d).getDay();
    if (wd === 0 || wd === 6) arr.push(d);
  }
  ADMIN_DAILY_LOCKED = arr;
  renderDailyDaysGrid();
}

async function saveDailyLockedDays() {
  const msg = el("msgDailyDays");
  const ds = getAdminDailyDataSreza();
  msg.textContent = "Сохранение настроек дней..."; msg.className = "msg";
  try {
    const r = await fetch("/api/admin/daily/locked_days", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ data_sreza: ds, locked_days: ADMIN_DAILY_LOCKED })
    });
    const data = await r.json();
    if (!r.ok) {
      msg.textContent = "Ошибка: " + (data.detail || r.status);
      msg.className = "msg err";
      return;
    }
    msg.textContent = `Сохранено. Закрытых дней: ${(data.locked_days || []).length}`;
    msg.className = "msg ok";
  } catch (e) {
    msg.textContent = "Сетевая ошибка";
    msg.className = "msg err";
  }
}

async function uploadPrimaryDailyData() {
  const msg = el("msgAdminDaily");
  const fileInput = el("adminDailyFile");
  if (!fileInput.files.length) { msg.textContent = "Выберите файл"; msg.className = "msg err"; return; }
  const ds = getAdminDailyDataSreza();
  const fd = new FormData();
  fd.append("file", fileInput.files[0]);
  fd.append("data_sreza", ds);
  msg.textContent = "Загрузка СБР (по дням)..."; msg.className = "msg";
  try {
    const r = await fetch("/api/admin/upload_primary_daily", { method: "POST", body: fd });
    const data = await r.json();
    if (!r.ok) { msg.textContent = "Ошибка: " + (data.detail || r.status); msg.className = "msg err"; return; }
    msg.textContent = `Загружено строк СБР (по дням): ${data.inserted} (${ds})`;
    msg.className = "msg ok";
    loadAdminDailyConfig();
  } catch (e) {
    msg.textContent = "Сетевая ошибка";
    msg.className = "msg err";
  }
}

async function deletePeriodDaily() {
  const msg = el("msgAdminDaily");
  const ds = getAdminDailyDataSreza();
  if (!confirm(`Удалить загруженные первичные данные «По дням» за ${ds}?`)) return;
  msg.textContent = "Удаление..."; msg.className = "msg";
  try {
    const r = await fetch("/api/admin/delete_period_daily", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ data_sreza: ds })
    });
    const data = await r.json();
    if (!r.ok) { msg.textContent = "Ошибка: " + (data.detail || r.status); msg.className = "msg err"; return; }
    msg.textContent = `Удалено строк КБК (по дням): ${data.deleted_kbk}`;
    msg.className = "msg ok";
    el("adminDailyFile").value = "";
    loadAdminDailyConfig();
  } catch (e) {
    msg.textContent = "Сетевая ошибка";
    msg.className = "msg err";
  }
}

async function clearForecast() {
  const msg = el("msgAdmin");
  const y = el("adminYear").value;
  const m = String(el("adminMonth").value).padStart(2, "0");
  const data_sreza = y + "-" + m + "-01";

  if (!confirm(`Очистить ВСЕ введённые прогнозные данные за ${y}-${m}?\n\nЗагруженные первичные данные (КБК) НЕ будут удалены.`)) return;

  msg.textContent = "Очистка прогнозных данных..."; msg.className = "msg";
  try {
    const r = await fetch("/api/admin/clear_forecast", {
      method: "POST",
      headers: {"Content-Type": "application/json"},
      body: JSON.stringify({data_sreza})
    });
    let data = {};
    try { data = await r.json(); } catch (e) {}
    if (!r.ok) {
      msg.textContent = "Ошибка: " + (data.detail || r.status);
      msg.className = "msg err";
      return;
    }
    msg.textContent = `Очищено: прогнозных строк ${data.deleted_values}, статусов ПБС ${data.deleted_pbs_status}, ГРБС ${data.deleted_grbs_status}`;
    msg.className = "msg ok";
    if (CURRENT_MODE === "l2") { loadRows2(); loadPbsGroups(); }
    if (CURRENT_MODE === "l3") loadRows3();
    if (CURRENT_MODE === "l1") loadLevel1();
  } catch (e) {
    msg.textContent = "Сетевая ошибка: " + e.message;
    msg.className = "msg err";
  }
}

async function loadSiteMessage() {
  const ta = el("siteMessageText");
  const meta = el("siteMessageMeta");
  const colorInp = el("siteMessageColor");
  const fsInp = el("siteMessageFontSize");
  if (!ta) return;
  try {
    const r = await fetch("/api/site_message");
    if (!r.ok) return;
    const data = await r.json();
    ta.value = data.text || "";
    if (colorInp) {
      colorInp.value = (data.color && /^#[0-9a-fA-F]{3,8}$/.test(data.color)) ? data.color : "#2d3436";
    }
    if (fsInp) {
      fsInp.value = String(Number(data.font_size || 0));
    }
    if (meta) {
      if (data.updated_at) {
        meta.textContent = "Обновлено: " + data.updated_at + (data.updated_by ? " (" + data.updated_by + ")" : "");
      } else {
        meta.textContent = "Сообщение не задано";
      }
    }
  } catch (e) {
    if (meta) meta.textContent = "Не удалось загрузить";
  }
}

async function saveSiteMessage() {
  const msg = el("msgSiteMessage");
  const ta = el("siteMessageText");
  const colorInp = el("siteMessageColor");
  const fsInp = el("siteMessageFontSize");
  if (!ta) return;

  const color = colorInp ? String(colorInp.value || "").trim() : "";
  let fontSize = 0;
  if (fsInp) {
    const n = parseInt(fsInp.value, 10);
    if (!isNaN(n)) fontSize = n;
  }

  msg.textContent = "Сохранение..."; msg.className = "msg";
  try {
    const r = await fetch("/api/admin/site_message", {
      method: "POST",
      headers: {"Content-Type": "application/json"},
      body: JSON.stringify({text: ta.value || "", color, font_size: fontSize})
    });
    let data = {};
    try { data = await r.json(); } catch (e) {}
    if (!r.ok) {
      msg.textContent = "Ошибка: " + (data.detail || r.status);
      msg.className = "msg err";
      return;
    }
    msg.textContent = "Сообщение сохранено";
    msg.className = "msg ok";
    loadSiteMessage();
  } catch (e) {
    msg.textContent = "Сетевая ошибка: " + e.message;
    msg.className = "msg err";
  }
}

async function clearSiteMessage() {
  if (!confirm("Очистить информационное сообщение?")) return;
  const ta = el("siteMessageText");
  const colorInp = el("siteMessageColor");
  const fsInp = el("siteMessageFontSize");
  if (ta) ta.value = "";
  if (colorInp) colorInp.value = "#2d3436";
  if (fsInp) fsInp.value = "0";
  await saveSiteMessage();
}

function resetSiteMessageColor() {
  const colorInp = el("siteMessageColor");
  if (colorInp) colorInp.value = "#2d3436";
}

async function deletePeriod() {
  const msg = el("msgAdmin");
  const y = el("adminYear").value;
  const m = String(el("adminMonth").value).padStart(2, "0");
  const data_sreza = y + "-" + m + "-01";

  if (!confirm(`ПОЛНОСТЬЮ удалить период ${y}-${m}?\n\nБудут удалены: загруженные первичные данные (КБК), все прогнозы, все статусы.\nДействие необратимо.`)) return;

  msg.textContent = "Удаление периода..."; msg.className = "msg";
  try {
    const r = await fetch("/api/admin/delete_period", {
      method: "POST",
      headers: {"Content-Type": "application/json"},
      body: JSON.stringify({data_sreza})
    });
    let data = {};
    try { data = await r.json(); } catch (e) {}
    if (!r.ok) {
      msg.textContent = "Ошибка: " + (data.detail || r.status);
      msg.className = "msg err";
      return;
    }
    msg.textContent = `Удалено: КБК ${data.deleted_kbk}, прогнозных строк ${data.deleted_values}, статусов ПБС ${data.deleted_pbs_status}, ГРБС ${data.deleted_grbs_status}, L1 ${data.deleted_level1_status}, отметка загрузки ${data.deleted_loaded}`;
    msg.className = "msg ok";
    el("adminFile").value = "";
    if (CURRENT_MODE === "l2") { loadRows2(); loadPbsGroups(); }
    if (CURRENT_MODE === "l3") loadRows3();
    if (CURRENT_MODE === "l1") loadLevel1();
  } catch (e) {
    msg.textContent = "Сетевая ошибка: " + e.message;
    msg.className = "msg err";
  }
}

// ============ АДМИН: ПОЛЬЗОВАТЕЛИ ============
function collectNewUserRoles() {
  const boxes = document.querySelectorAll("#nuRoles input[type=checkbox]:checked");
  const roles = [];
  boxes.forEach(b => { if (b.value) roles.push(b.value); });
  return roles;
}

async function createUser() {
  const msg = el("msgUsers");
  msg.textContent = ""; msg.className = "msg";
  const username = (el("nuUsername").value || "").trim();
  const password = el("nuPassword").value || "";
  const full_name = (el("nuFullName").value || "").trim();
  const id1 = el("nuIdUroven1").value || "";
  const vedomstva = (el("nuVedomstva").value || "").trim();
  const parent_user = (el("nuParentUser")?.value || "").trim();
  const roles = collectNewUserRoles();

  if (!username) { msg.textContent = "Логин обязателен"; msg.className = "msg err"; return; }
  if (!password) { msg.textContent = "Пароль обязателен"; msg.className = "msg err"; return; }
  if (!roles.length) { msg.textContent = "Выберите хотя бы одну роль"; msg.className = "msg err"; return; }

  try {
    const r = await fetch("/api/admin/users", {
      method: "POST",
      headers: {"Content-Type": "application/json"},
      body: JSON.stringify({username, password, full_name, vedomstva, id_uroven_1: id1, parent_user, roles})
    });
    const data = await r.json();
    if (!r.ok) { msg.textContent = "Ошибка: " + (data.detail || r.status); msg.className = "msg err"; return; }
    msg.textContent = "Пользователь '" + data.username + "' создан. Роли: " + (data.roles || "—");
    msg.className = "msg ok";
    el("nuUsername").value = "";
    el("nuPassword").value = "";
    el("nuFullName").value = "";
    el("nuIdUroven1").value = "";
    el("nuVedomstva").value = "";
    if (el("nuParentUser")) el("nuParentUser").value = "";
    document.querySelectorAll("#nuRoles input[type=checkbox]").forEach(b => b.checked = false);
    loadUsers();
  } catch(e) { msg.textContent = "Сетевая ошибка"; msg.className = "msg err"; }
}

let ALL_USERS = [];

function clearUsersFilters() {
  ["usrFltLogin", "usrFltName", "usrFltVed"].forEach(id => {
    if (el(id)) el(id).value = "";
  });
  if (el("usrCondLogin")) el("usrCondLogin").value = "con";
  if (el("usrCondName")) el("usrCondName").value = "con";
  if (el("usrCondVed")) el("usrCondVed").value = "eq";
  if (el("usrRoleFilter")) el("usrRoleFilter").value = "";
  if (el("usrAuthFilter")) el("usrAuthFilter").value = "";
  if (el("usrOnlineFilter")) el("usrOnlineFilter").value = "";
  renderUsersTable();
}

async function loadUsers() {
  const tbody = el("tableUsers").querySelector("tbody");
  try {
    const r = await fetch("/api/admin/users");
    if (!r.ok) {
      tbody.innerHTML = `<tr><td colspan="6" style="color:#d63031;">Ошибка загрузки</td></tr>`;
      return;
    }
    const data = await r.json();
    ALL_USERS = data.users || [];
    renderUsersTable();
  } catch (e) {
    tbody.innerHTML = `<tr><td colspan="6" style="color:#d63031;">Сетевая ошибка</td></tr>`;
  }
}

function renderUsersTable() {
  const tbody = el("tableUsers").querySelector("tbody");
  const hint = el("usrCountHint");

  const fLogin = (el("usrFltLogin")?.value || "").trim();
  const cLogin = el("usrCondLogin")?.value || "con";

  const fName = (el("usrFltName")?.value || "").trim();
  const cName = el("usrCondName")?.value || "con";

  const fVed = (el("usrFltVed")?.value || "").trim();
  const cVed = el("usrCondVed")?.value || "eq";

  const qRole = (el("usrRoleFilter")?.value || "").trim().toLowerCase();
  const qAuth = (el("usrAuthFilter")?.value || "").trim().toLowerCase();
  const qOnline = (el("usrOnlineFilter")?.value || "").trim();

  const filtered = ALL_USERS.filter(u => {
    if (fLogin && !_matchCondition(u.username, fLogin, cLogin)) return false;
    if (fName && !_matchCondition(u.full_name, fName, cName)) return false;

    if (fVed) {
      const vedItems = String(u.vedomstva || "").split(",").map(s => s.trim()).filter(Boolean);
      const matched = vedItems.some(v => _matchCondition(v, fVed, cVed))
        || _matchCondition(u.vedomstva, fVed, cVed);
      if (!matched) return false;
    }

    if (qRole) {
      const rolesArr = String(u.roles || "").split(",").map(s => s.trim().toLowerCase());
      if (!rolesArr.includes(qRole)) return false;
    }

    if (qAuth) {
      const auth = (u.id_uroven_1 || "").trim().toLowerCase();
      if (qAuth === "none" && auth !== "") return false;
      if (qAuth !== "none" && auth !== qAuth) return false;
    }

    if (qOnline === "online" && !(u.active_sessions > 0)) return false;
    if (qOnline === "offline" && (u.active_sessions > 0)) return false;

    return true;
  });

  if (hint) {
    hint.textContent = `Показано: ${filtered.length} из ${ALL_USERS.length}`;
  }

  if (!filtered.length) {
    tbody.innerHTML = `<tr><td colspan="6" style="text-align:center;color:#b2bec3;">Пользователи не найдены</td></tr>`;
    return;
  }

  let html = "";
  for (const u of filtered) {
    const isSelf = (u.username === CURRENT_USER.username);
    const onlineBadge = (u.active_sessions > 0)
      ? ` <span class="badge badge-approved" title="Активных сессий: ${u.active_sessions}">онлайн (${u.active_sessions})</span>`
      : "";
    html += "<tr>";
    html += `<td class="left">${escapeHtml(u.username)}${isSelf ? ' <span style="color:#6c5ce7;font-size:11px;">(вы)</span>' : ''}${onlineBadge}</td>`;
    html += `<td class="left">${escapeHtml(u.full_name || "—")}</td>`;
    html += `<td class="left">${escapeHtml(u.roles || "—")}</td>`;
    html += `<td class="left">${escapeHtml(u.id_uroven_1 || "—")}</td>`;
    html += `<td class="left">${escapeHtml(u.vedomstva || "—")}</td>`;
    html += `<td>`;
    html += `<button class="btn btn-primary btn-small" onclick='openEditUser(${JSON.stringify(u).replace(/'/g, "&apos;")})'>Редактировать</button> `;
    html += `<button class="btn btn-secondary btn-small" onclick="changePassword('${escapeHtml(u.username)}')">Сменить пароль</button> `;
    if (!isSelf) {
      html += `<button class="btn btn-warning btn-small" onclick="terminateUserSession('${escapeHtml(u.username)}')" ${u.active_sessions > 0 ? "" : "disabled"}>Завершить сессию</button> `;
      html += `<button class="btn btn-danger btn-small" onclick="deleteUser('${escapeHtml(u.username)}')">Удалить</button>`;
    }
    html += `</td>`;
    html += "</tr>";
  }
  tbody.innerHTML = html;
}

function formatSrezLabel(srez) {
  if (!srez) return "—";
  const my = keyToMonthYear(srez);
  return (MONTH_NAMES_FULL[my.month - 1] || "") + " " + my.year + " (" + srez + ")";
}

function clearHistoryFilters() {
  if (el("histSrezFilter")) el("histSrezFilter").value = "current";
  if (el("histStatusFilter")) el("histStatusFilter").value = "";
  if (el("histUserFilter")) el("histUserFilter").value = "";
  if (el("histDateFrom")) el("histDateFrom").value = "";
  if (el("histDateTo")) el("histDateTo").value = "";
  loadHistory();
}

async function loadHistory() {
  const tbody = el("tableHistory").querySelector("tbody");
  const hint = el("histCountHint");
  const srezMode = el("histSrezFilter")?.value || "current";
  const statusVal = (el("histStatusFilter")?.value || "").trim();
  const userQ = (el("histUserFilter")?.value || "").trim();
  const dateFrom = (el("histDateFrom")?.value || "").trim();
  const dateTo = (el("histDateTo")?.value || "").trim();

  const params = new URLSearchParams();
  if (srezMode === "current") params.set("data_sreza", getCurrentDataSreza());
  if (statusVal) params.set("new_status", statusVal);
  if (userQ) params.set("username", userQ);
  if (dateFrom) params.set("date_from", dateFrom);
  if (dateTo) params.set("date_to", dateTo);

  try {
    const r = await fetch("/api/admin/history?" + params.toString());
    if (!r.ok) {
      tbody.innerHTML = '<tr><td colspan="7" style="color:#d63031;">Ошибка загрузки истории</td></tr>';
      return;
    }
    const data = await r.json();
    const items = data.items || [];
    if (hint) hint.textContent = "Найдено: " + items.length;

    if (!items.length) {
      tbody.innerHTML = '<tr><td colspan="7" style="text-align:center;color:#b2bec3;">По выбранным фильтрам записей нет</td></tr>';
      return;
    }
    let html = "";
    for (const it of items) {
      html += "<tr>";
      html += `<td>${escapeHtml(it.created_at)}</td>`;
      html += `<td>${escapeHtml(formatSrezLabel(it.data_sreza))}</td>`;
      html += `<td class="left">${escapeHtml(it.username)}</td>`;
      html += `<td class="left">${escapeHtml(it.full_name || "—")}</td>`;
      html += `<td>${escapeHtml(it.target_id || "—")}</td>`;
      html += `<td class="left">${escapeHtml(it.action)}</td>`;
      html += `<td>${statusBadge(it.new_status)}</td>`;
      html += "</tr>";
    }
    tbody.innerHTML = html;
  } catch (e) {
    tbody.innerHTML = '<tr><td colspan="7" style="color:#d63031;">Сетевая ошибка</td></tr>';
  }
}

function exportHistoryExcel() {
  const srezMode = el("histSrezFilter")?.value || "current";
  const statusVal = (el("histStatusFilter")?.value || "").trim();
  const userQ = (el("histUserFilter")?.value || "").trim();
  const dateFrom = (el("histDateFrom")?.value || "").trim();
  const dateTo = (el("histDateTo")?.value || "").trim();

  const params = new URLSearchParams();
  if (srezMode === "current") params.set("data_sreza", getCurrentDataSreza());
  if (statusVal) params.set("new_status", statusVal);
  if (userQ) params.set("username", userQ);
  if (dateFrom) params.set("date_from", dateFrom);
  if (dateTo) params.set("date_to", dateTo);

  window.open("/api/admin/history/export?" + params.toString(), "_blank");
}

async function loadBackups() {
  const tbody = el("tableBackups").querySelector("tbody");
  try {
    const r = await fetch("/api/admin/backups");
    if (!r.ok) {
      tbody.innerHTML = '<tr><td colspan="4" style="color:#d63031;">Ошибка загрузки списка</td></tr>';
      return;
    }
    const data = await r.json();
    const items = data.items || [];
    if (!items.length) {
      tbody.innerHTML = '<tr><td colspan="4" style="text-align:center;color:#b2bec3;">Резервных копий пока нет</td></tr>';
      return;
    }
    let html = "";
    for (const it of items) {
      const sizeLabel = it.size_mb >= 0.1 ? (it.size_mb + " МБ") : (Math.round(it.size_bytes / 1024) + " КБ");
      html += "<tr>";
      html += `<td class="left"><code>${escapeHtml(it.filename)}</code></td>`;
      html += `<td>${escapeHtml(it.created_at)}</td>`;
      html += `<td>${escapeHtml(sizeLabel)}</td>`;
      html += `<td>`;
      html += `<a class="btn btn-primary btn-small" style="text-decoration:none; display:inline-block;" href="/api/admin/backups/download?filename=${encodeURIComponent(it.filename)}">Скачать</a> `;
      html += `<button class="btn btn-danger btn-small" onclick="deleteBackup('${escapeHtml(it.filename)}')">Удалить</button>`;
      html += `</td>`;
      html += "</tr>";
    }
    tbody.innerHTML = html;
  } catch (e) {
    tbody.innerHTML = '<tr><td colspan="4" style="color:#d63031;">Сетевая ошибка</td></tr>';
  }
}

async function createBackupNow() {
  const msg = el("msgBackup");
  const btn = el("btnCreateBackup");
  msg.textContent = "Создание резервной копии..."; msg.className = "msg";
  if (btn) btn.disabled = true;
  try {
    const r = await fetch("/api/admin/backups/create", { method: "POST" });
    const data = await r.json();
    if (!r.ok) {
      msg.textContent = "Ошибка: " + (data.detail || r.status);
      msg.className = "msg err";
      return;
    }
    msg.textContent = "Резервная копия успешно создана";
    msg.className = "msg ok";
    loadBackups();
  } catch (e) {
    msg.textContent = "Сетевая ошибка";
    msg.className = "msg err";
  } finally {
    if (btn) btn.disabled = false;
  }
}

async function deleteBackup(filename) {
  if (!confirm(`Удалить резервную копию "${filename}"?`)) return;
  const msg = el("msgBackup");
  msg.textContent = ""; msg.className = "msg";
  try {
    const r = await fetch("/api/admin/backups/delete", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ filename })
    });
    const data = await r.json();
    if (!r.ok) {
      msg.textContent = "Ошибка: " + (data.detail || r.status);
      msg.className = "msg err";
      return;
    }
    msg.textContent = "Файл удалён";
    msg.className = "msg ok";
    loadBackups();
  } catch (e) {
    msg.textContent = "Сетевая ошибка";
    msg.className = "msg err";
  }
}

async function deleteUser(username) {
  if (!confirm(`Удалить пользователя "${username}"?`)) return;
  const msg = el("msgUsers");
  msg.textContent = ""; msg.className = "msg";
  try {
    const r = await fetch("/api/admin/users/delete", {
      method: "POST",
      headers: {"Content-Type": "application/json"},
      body: JSON.stringify({username})
    });
    const data = await r.json();
    if (!r.ok) { msg.textContent = "Ошибка: " + (data.detail || r.status); msg.className = "msg err"; return; }
    msg.textContent = "Пользователь '" + data.username + "' удалён"; msg.className = "msg ok";
    loadUsers();
  } catch(e) { msg.textContent = "Сетевая ошибка"; msg.className = "msg err"; }
}

async function terminateUserSession(username) {
  if (!confirm(`Принудительно завершить все активные сессии пользователя "${username}"?`)) return;
  const msg = el("msgUsers");
  msg.textContent = ""; msg.className = "msg";
  try {
    const r = await fetch("/api/admin/users/terminate_session", {
      method: "POST",
      headers: {"Content-Type": "application/json"},
      body: JSON.stringify({username})
    });
    const data = await r.json();
    if (!r.ok) { msg.textContent = "Ошибка: " + (data.detail || r.status); msg.className = "msg err"; return; }
    msg.textContent = `Сессии пользователя '${data.username}' завершены (закрыто: ${data.closed})`;
    msg.className = "msg ok";
    loadUsers();
  } catch(e) { msg.textContent = "Сетевая ошибка"; msg.className = "msg err"; }
}

async function changePassword(username) {
  const newPwd = prompt(`Новый пароль для "${username}":`, "");
  if (newPwd === null) return;
  const pwd = String(newPwd);
  if (!pwd) { alert("Пароль не может быть пустым"); return; }
  const msg = el("msgUsers");
  msg.textContent = ""; msg.className = "msg";
  try {
    const r = await fetch("/api/admin/users/password", {
      method: "POST",
      headers: {"Content-Type": "application/json"},
      body: JSON.stringify({username, password: pwd})
    });
    const data = await r.json();
    if (!r.ok) { msg.textContent = "Ошибка: " + (data.detail || r.status); msg.className = "msg err"; return; }
    msg.textContent = "Пароль для '" + data.username + "' изменён"; msg.className = "msg ok";
  } catch(e) { msg.textContent = "Сетевая ошибка"; msg.className = "msg err"; }
}

let EDIT_USER_ORIGINAL = null;

function openEditUser(u) {
  EDIT_USER_ORIGINAL = u;
  el("euUsername").value = u.username || "";
  el("euPassword").value = "";
  el("euFullName").value = u.full_name || "";
  el("euIdUroven1").value = u.id_uroven_1 || "";
  el("euVedomstva").value = u.vedomstva || "";
  if (el("euParentUser")) el("euParentUser").value = u.parent_user || "";
  const roles = String(u.roles || "").split(",").map(s => s.trim().toLowerCase()).filter(Boolean);
  document.querySelectorAll("#euRoles input[type=checkbox]").forEach(b => {
    b.checked = roles.includes(b.value);
  });
  const msg = el("msgEditUser");
  msg.textContent = ""; msg.className = "msg";
  el("editUserModal").classList.remove("hidden");
}

function closeEditUser() {
  el("editUserModal").classList.add("hidden");
  EDIT_USER_ORIGINAL = null;
}

async function saveEditedUser() {
  if (!EDIT_USER_ORIGINAL) return;
  const msg = el("msgEditUser");
  msg.textContent = "Сохранение..."; msg.className = "msg";

  const username = EDIT_USER_ORIGINAL.username;
  const password = el("euPassword").value || "";
  const full_name = (el("euFullName").value || "").trim();
  const id1 = el("euIdUroven1").value || "";
  const vedomstva = (el("euVedomstva").value || "").trim();
  const parent_user = (el("euParentUser")?.value || "").trim();
  const roles = [];
  document.querySelectorAll("#euRoles input[type=checkbox]:checked").forEach(b => roles.push(b.value));

  if (!roles.length) {
    msg.textContent = "Выберите хотя бы одну роль";
    msg.className = "msg err";
    return;
  }

  const payload = { username, full_name, vedomstva, id_uroven_1: id1, parent_user, roles };
  if (password) payload.password = password;

  try {
    const r = await fetch("/api/admin/users/update", {
      method: "POST",
      headers: {"Content-Type": "application/json"},
      body: JSON.stringify(payload)
    });
    let data = {};
    try { data = await r.json(); } catch (e) {}
    if (!r.ok) {
      msg.textContent = "Ошибка: " + (data.detail || r.status);
      msg.className = "msg err";
      return;
    }
    closeEditUser();
    loadUsers();
    if (username === CURRENT_USER.username) {
      setTimeout(() => window.location.reload(), 300);
    }
  } catch (e) {
    msg.textContent = "Сетевая ошибка: " + e.message;
    msg.className = "msg err";
  }
}

async function logout() {
  try { await fetch("/api/auth/logout", {method:"POST"}); } catch(e) {}
  window.location.href = "/login";
}

document.addEventListener("click", (e) => {
  if (!e.target.closest(".dropdown")) {
    document.querySelectorAll(".dropdown-menu.show").forEach(m => m.classList.remove("show"));
  }
});

window.addEventListener("pagehide", () => {
  if (CURRENT_USER.is_l3 && !CURRENT_USER.is_admin) {
    if (navigator.sendBeacon) {
      navigator.sendBeacon("/api/auth/beacon_close");
    }
  }
});

// ==================== ЛОГИКА РАЗДЕЛА "ПО ДНЯМ" ====================
function recalcDailyRowTotals(tr) {
  if (!tr) return;
  let total = 0;
  // Суммируем все введённые значения в инпутах и заблокированных (если есть) ячейках дней
  tr.querySelectorAll("input.cell").forEach(inp => {
    const v = parseInputNum(inp.value);
    if (v !== null) total += v;
  });
  const totCell = tr.querySelector("td[data-daily-total]");
  if (totCell) totCell.textContent = fmtNum(total);
}

function applyDailyL3Filter() {
  DAILY_L3_FILTER = {
    ved: (el("dFltVedL3")?.value || "").trim(),
    vr:  (el("dFltVrL3")?.value  || "").trim(),
    mer: (el("dFltMerL3")?.value || "").trim(),
    ist: (el("dFltIstL3")?.value || "").trim(),
    ved_cond: el("dCondVedL3")?.value || "eq",
    vr_cond:  el("dCondVrL3")?.value || "eq",
    mer_cond: el("dCondMerL3")?.value || "eq",
    ist_cond: el("dCondIstL3")?.value || "eq"
  };
  renderDailyTableL3();
  const active = !!(DAILY_L3_FILTER.ved || DAILY_L3_FILTER.vr || DAILY_L3_FILTER.mer || DAILY_L3_FILTER.ist);
  if (el("dFltHintL3")) el("dFltHintL3").textContent = active ? "Фильтр активен" : "";
}


function clearDailyL3Filter() {
  ["dFltVedL3", "dFltVrL3", "dFltMerL3", "dFltIstL3"].forEach(id => { if (el(id)) el(id).value = ""; });
  ["dCondVedL3", "dCondVrL3", "dCondMerL3", "dCondIstL3"].forEach(id => { if (el(id)) el(id).value = "eq"; });
  applyDailyL3Filter();
}

async function loadDailyLevel3() {
  const ds = getCurrentDataSreza();
  el("msgDailyL3").textContent = "";
  try {
    const r = await fetch("/user/daily/get_my_rows?data_sreza=" + encodeURIComponent(ds));
    if (!r.ok) { el("msgDailyL3").textContent = "Ошибка загрузки"; return; }
    const data = await r.json();
    DAILY_DAYS_COUNT = data.days_in_month || 31;
    DAILY_LOCKED_DAYS = data.locked_days || [];
    DAILY_L3_ROWS = data.rows || [];
    DAILY_L3_STATUS = data.pbs_status || STATUS_OPEN;
    if (el("dailyL3OrgName")) el("dailyL3OrgName").textContent = data.full_name || "";
    renderDailyTableL3();
    updateDailyL3Buttons();
  } catch (e) { el("msgDailyL3").textContent = "Сетевая ошибка"; }
}

function updateDailyL3Buttons() {
  const st = DAILY_L3_STATUS;
  if (el("dailyPbsStatusBadge")) el("dailyPbsStatusBadge").innerHTML = "Статус ПБС: " + statusBadge(st);
  const isOpen = (!st || st === STATUS_OPEN);
  const isSaved = (st === STATUS_SAVED);
  const isEdited = (st === STATUS_EDITED);
  el("btnDailySaveL3").disabled = !(isOpen || isEdited);
  el("btnDailyCheckL3").disabled = !(isSaved || isEdited);
  el("btnDailyEditL3").disabled = !isSaved;
  if (el("btnDailyAddRow")) {
    const hasPrimarySbr = DAILY_L3_ROWS.some(r => Number(r.is_custom || 0) === 0);
    el("btnDailyAddRow").disabled = !isRowEditable(st) || !hasPrimarySbr;
    el("btnDailyAddRow").title = hasPrimarySbr ? "" : "Сначала администратор должен загрузить первичные данные СБР за этот период";
  }
}

function renderDailyTableL3() {
  const thead = el("tableDailyL3").querySelector("thead");
  const tbody = el("tableDailyL3").querySelector("tbody");
  const my = keyToMonthYear(getCurrentDataSreza());
  const wdNames = ["Вс", "Пн", "Вт", "Ср", "Чт", "Пт", "Сб"];

  // Порядок колонок: 4 КБК -> СБР -> Итого по дням -> Дни (1..31) -> Статус
  const headDefs = [
    { label: "Ведомство", cls: "kbk-col" },
    { label: "ВР", cls: "kbk-col" },
    { label: "Мероприятие", cls: "kbk-col" },
    { label: "Источник", cls: "kbk-col kbk-col-last" },
    { label: "СБР", cls: "month-col" },
    { label: "Итого по дням", cls: "month-col" },
  ];
  for (let d = 1; d <= DAILY_DAYS_COUNT; d++) {
    const dt = new Date(my.year, my.month - 1, d);
    const wd = wdNames[dt.getDay()];
    const locked = DAILY_LOCKED_DAYS.includes(d);
    const lbl = `${d} (${wd})${locked ? " 🔒" : ""}`;
    headDefs.push({ label: lbl, cls: "month-col" });
  }
  headDefs.push({ label: "Статус", cls: "" });

  thead.innerHTML = "<tr>" + headDefs.map(h => `<th class="${h.cls}"><span class="th-inner">${h.label}</span></th>`).join("") + "</tr>";

  const f = DAILY_L3_FILTER;
  const rowsToRender = DAILY_L3_ROWS.filter(row => {
    if (f.ved && !_matchCondition(row.kod_vedomstva, f.ved, f.ved_cond)) return false;
    if (f.vr  && !_matchCondition(row.vid_rashoda, f.vr, f.vr_cond)) return false;
    if (f.mer && !_matchCondition(row.kod_meropriyatiya, f.mer, f.mer_cond)) return false;
    if (f.ist && !_matchCondition(row.kod_istochnika, f.ist, f.ist_cond)) return false;
    return true;
  });

  const editable = isRowEditable(DAILY_L3_STATUS);
  let html = "";
  for (const row of rowsToRender) {
    html += "<tr>";
    html += `<td class="left kbk-col">${escapeHtml(row.kod_vedomstva)}</td>`;
    html += `<td class="kbk-col">${escapeHtml(row.vid_rashoda)}</td>`;
    html += `<td class="kbk-col">${escapeHtml(row.kod_meropriyatiya)}</td>`;
    html += `<td class="kbk-col kbk-col-last">${escapeHtml(row.kod_istochnika)}</td>`;
    html += `<td class="num month-col" data-sbr="${row.summa_sbr ?? 0}">${fmtNum(row.summa_sbr)}</td>`;
    html += `<td class="num month-col" style="font-weight:600; background:#fafbff;" data-daily-total="1">${fmtNum(row.total_days)}</td>`;

    for (let d = 1; d <= DAILY_DAYS_COUNT; d++) {
      const key = "d" + d;
      const isLocked = DAILY_LOCKED_DAYS.includes(d);
      const val = row[key];
      if (isLocked) {
        html += `<td class="locked month-col" style="background:#f8f9fb;" title="Выходной/праздничный день">—</td>`;
      } else if (!editable) {
        html += `<td class="num month-col">${val === null || val === undefined ? "—" : fmtNum(val)}</td>`;
      } else {
        const display = fmtInputDisplay(val);
        const rawAttr = (val === null || val === undefined) ? "" : val;
        html += `<td class="month-col"><input class="cell" type="text" inputmode="decimal"
          data-kbk-id="${row.id}" data-month="${key}" data-raw="${rawAttr}" value="${display}"
          onfocus="onCellFocus(this)" oninput="recalcDailyRowTotals(this.closest('tr'))" onblur="onCellBlur(this)"></td>`;
      }
    }
    const delBtn = (editable && row.is_custom === 1)
      ? ` <button type="button" class="btn btn-danger btn-small" style="padding:2px 6px; margin-left:4px;" title="Удалить добавленную строку" onclick="deleteDailyCustomRow(${row.id})">✕</button>`
      : "";
    html += `<td style="white-space:nowrap;">${statusBadge(row.status)}${delBtn}</td>`;
    html += "</tr>";
  }

  const colSpan = 7 + DAILY_DAYS_COUNT;
  tbody.innerHTML = html || `<tr><td colspan="${colSpan}" style="text-align:center;color:#b2bec3;">Нет загруженных данных по дням</td></tr>`;
  enableColumnResize("tableDailyL3");
}


function _filterDailyRowsByKbk(rows, f) {
  return (rows || []).filter(row => {
    if (f.ved && !_matchCondition(row.kod_vedomstva, f.ved, f.ved_cond)) return false;
    if (f.vr  && !_matchCondition(row.vid_rashoda, f.vr, f.vr_cond)) return false;
    if (f.mer && !_matchCondition(row.kod_meropriyatiya, f.mer, f.mer_cond)) return false;
    if (f.ist && !_matchCondition(row.kod_istochnika, f.ist, f.ist_cond)) return false;
    return true;
  });
}

function applyDailyL2Filter() {
  DAILY_L2_FILTER = {
    ved: (el("dFltVedL2")?.value || "").trim(),
    vr:  (el("dFltVrL2")?.value  || "").trim(),
    mer: (el("dFltMerL2")?.value || "").trim(),
    ist: (el("dFltIstL2")?.value || "").trim(),
    ved_cond: el("dCondVedL2")?.value || "eq",
    vr_cond:  el("dCondVrL2")?.value || "eq",
    mer_cond: el("dCondMerL2")?.value || "eq",
    ist_cond: el("dCondIstL2")?.value || "eq"
  };
  if (DAILY_L2_DATA) {
    const filtered = _filterDailyRowsByKbk(DAILY_L2_DATA.rows || [], DAILY_L2_FILTER);
    _renderDailySvodTable("tableDailyL2", filtered, DAILY_L2_DATA.days_in_month, DAILY_L2_DATA.locked_days || [], true);
  }
  const active = !!(DAILY_L2_FILTER.ved || DAILY_L2_FILTER.vr || DAILY_L2_FILTER.mer || DAILY_L2_FILTER.ist);
  if (el("dFltHintL2")) el("dFltHintL2").textContent = active ? "Фильтр активен" : "";
}

function clearDailyL2Filter() {
  ["dFltVedL2", "dFltVrL2", "dFltMerL2", "dFltIstL2"].forEach(id => { if (el(id)) el(id).value = ""; });
  ["dCondVedL2", "dCondVrL2", "dCondMerL2", "dCondIstL2"].forEach(id => { if (el(id)) el(id).value = "eq"; });
  applyDailyL2Filter();
}

async function dailySaveForecasts3() {
  const data_sreza = getCurrentDataSreza();
  const msg = el("msgDailyL3");
  msg.textContent = "Сохранение..."; msg.className = "msg";

  const byKbk = {};
  document.querySelectorAll("#tableDailyL3 input.cell").forEach(inp => {
    const kbkId = String(inp.dataset.kbkId);
    const dayKey = inp.dataset.month;
    if (!byKbk[kbkId]) byKbk[kbkId] = {};
    const raw = inp.dataset.raw;
    byKbk[kbkId][dayKey] = (raw === "" || raw === null || raw === undefined) ? null : Number(raw);
  });

  const rows = DAILY_L3_ROWS.map(row => {
    const payloadRow = {
      kbk_id: row.id,
      kod_vedomstva: row.kod_vedomstva,
      vid_rashoda: row.vid_rashoda,
      kod_meropriyatiya: row.kod_meropriyatiya,
      kod_istochnika: row.kod_istochnika,
      id_uroven_1: row.id_uroven_1,
    };
    for (let d = 1; d <= DAILY_DAYS_COUNT; d++) {
      if (DAILY_LOCKED_DAYS.includes(d)) continue;
      const key = "d" + d;
      const edited = byKbk[String(row.id)];
      if (edited && Object.prototype.hasOwnProperty.call(edited, key)) {
        payloadRow[key] = edited[key];
      } else {
        const v = row[key];
        payloadRow[key] = (v === null || v === undefined || v === "") ? null : Number(v);
      }
    }
    return payloadRow;
  });

  try {
    const r = await fetch("/api/daily/save_forecast", {
      method: "POST", headers: {"Content-Type": "application/json"},
      body: JSON.stringify({ data_sreza, rows })
    });
    const data = await r.json();
    if (!r.ok) { msg.textContent = "Ошибка: " + (data.detail || r.status); msg.className = "msg err"; return; }
    msg.textContent = `Сохранено строк: ${data.updated}`; msg.className = "msg ok";
    loadDailyLevel3();
  } catch (e) { msg.textContent = "Сетевая ошибка"; msg.className = "msg err"; }
}

function openAddDailyRowModal() {
  el("msgAddDailyRow").textContent = "";
  el("msgAddDailyRow").className = "msg";
  el("addDailyVr").value = "";
  el("addDailyMer").value = "";
  el("addDailyIst").value = "001";
  el("addDailySbr").value = "0";

  const rawVed = (CURRENT_USER.vedomstva || "").trim();
  const vedList = rawVed ? rawVed.split(",").map(s => s.trim()).filter(Boolean) : [];
  const wrap = el("addDailyVedWrap");

  if (!CURRENT_USER.all_access && vedList.length === 1) {
    wrap.innerHTML = `<input type="text" id="addDailyVed" value="${escapeHtml(vedList[0])}" readonly style="background:#f8f9fb; color:#636e72;">`;
  } else if (!CURRENT_USER.all_access && vedList.length > 1) {
    wrap.innerHTML = `<select id="addDailyVed">${vedList.map(v => `<option value="${escapeHtml(v)}">${escapeHtml(v)}</option>`).join("")}</select>`;
  } else {
    wrap.innerHTML = `<input type="text" id="addDailyVed" placeholder="Например: 801">`;
  }

  el("modalAddDailyRow").classList.add("open");
}

function closeAddDailyRowModal() {
  el("modalAddDailyRow").classList.remove("open");
}

async function submitAddDailyRow() {
  const msg = el("msgAddDailyRow");
  msg.textContent = ""; msg.className = "msg";

  const kod_vedomstva = (el("addDailyVed")?.value || "").trim();
  const vid_rashoda = (el("addDailyVr")?.value || "").trim();
  const kod_meropriyatiya = (el("addDailyMer")?.value || "").trim();
  const kod_istochnika = (el("addDailyIst")?.value || "").trim();
  const sbrParsed = parseInputNum(el("addDailySbr")?.value || "0");

  if (!kod_vedomstva) {
    msg.textContent = "Укажите код ведомства"; msg.className = "msg err"; return;
  }
  if (!/^\d{3}$/.test(vid_rashoda)) {
    msg.textContent = "Поле «ВР» должно содержать ровно 3 цифры"; msg.className = "msg err"; return;
  }
  if (!/^[0-9A-Za-zА-Яа-яЁё]{10}$/.test(kod_meropriyatiya)) {
    msg.textContent = "Поле «Мероприятие» должно содержать ровно 10 символов (цифры и/или буквы)"; msg.className = "msg err"; return;
  }
  if (kod_istochnika !== "001" && kod_istochnika !== "002") {
    msg.textContent = "Код источника должен быть 001 или 002"; msg.className = "msg err"; return;
  }

  try {
    const r = await fetch("/api/daily/add_row", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        data_sreza: getCurrentDataSreza(),
        kod_vedomstva,
        vid_rashoda,
        kod_meropriyatiya,
        kod_istochnika,
        summa_sbr: sbrParsed === null ? 0 : sbrParsed
      })
    });
    const data = await r.json();
    if (!r.ok) {
      msg.textContent = "Ошибка: " + (data.detail || r.status);
      msg.className = "msg err";
      return;
    }
    closeAddDailyRowModal();
    el("msgDailyL3").textContent = "Новая строка КБК добавлена";
    el("msgDailyL3").className = "msg ok";
    await loadDailyLevel3();
  } catch (e) {
    msg.textContent = "Сетевая ошибка";
    msg.className = "msg err";
  }
}

async function deleteDailyCustomRow(kbkId) {
  if (!confirm("Удалить эту добавленную вручную строку КБК?")) return;
  const msg = el("msgDailyL3");
  msg.textContent = ""; msg.className = "msg";
  try {
    const r = await fetch("/api/daily/delete_row", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ data_sreza: getCurrentDataSreza(), kbk_id: kbkId })
    });
    const data = await r.json();
    if (!r.ok) {
      msg.textContent = "Ошибка: " + (data.detail || r.status);
      msg.className = "msg err";
      return;
    }
    msg.textContent = "Строка удалена";
    msg.className = "msg ok";
    await loadDailyLevel3();
  } catch (e) {
    msg.textContent = "Сетевая ошибка";
    msg.className = "msg err";
  }
}

async function dailyMarkChecking3() {
  if (!confirm("Отправить прогноз по дням на проверку?")) return;
  const r = await fetch("/api/daily/mark_ready", { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({data_sreza: getCurrentDataSreza()}) });
  const data = await r.json();
  el("msgDailyL3").textContent = r.ok ? "Отправлено на проверку" : ("Ошибка: " + data.detail);
  el("msgDailyL3").className = r.ok ? "msg ok" : "msg err";
  if (r.ok) loadDailyLevel3();
}

async function dailyRequestEdit3() {
  const r = await fetch("/api/daily/request_edit", { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({data_sreza: getCurrentDataSreza()}) });
  const data = await r.json();
  el("msgDailyL3").textContent = r.ok ? "Переведено на редактирование" : ("Ошибка: " + data.detail);
  el("msgDailyL3").className = r.ok ? "msg ok" : "msg err";
  if (r.ok) loadDailyLevel3();
}

function printDailySvod() {
  const data_sreza = getCurrentDataSreza();
  if (!data_sreza) { alert("Выберите период"); return; }
  const url = "/api/daily/export/svod?data_sreza=" + encodeURIComponent(data_sreza);
  window.open(url, "_blank");
}

// --- 2 И 1 УРОВНИ (ПО ДНЯМ) ---
function _renderDailySvodTable(tableId, rows, daysCount, lockedDays, showStatusCol) {
  const thead = el(tableId).querySelector("thead");
  const tbody = el(tableId).querySelector("tbody");
  const my = keyToMonthYear(getCurrentDataSreza());
  const wdNames = ["Вс", "Пн", "Вт", "Ср", "Чт", "Пт", "Сб"];

  // Порядок колонок 1-в-1 как на 3 уровне: 4 КБК -> СБР -> Итого по дням -> Дни (1..31) -> (Статус)
  const headDefs = [
    { label: "Ведомство", cls: "kbk-col" },
    { label: "ВР", cls: "kbk-col" },
    { label: "Мероприятие", cls: "kbk-col" },
    { label: "Источник", cls: "kbk-col kbk-col-last" },
    { label: "СБР", cls: "month-col" },
    { label: "Итого по дням", cls: "month-col" },
  ];

  for (let d = 1; d <= daysCount; d++) {
    const dt = new Date(my.year, my.month - 1, d);
    const wd = wdNames[dt.getDay()];
    const locked = lockedDays.includes(d);
    const lbl = `${d} (${wd})${locked ? " 🔒" : ""}`;
    headDefs.push({ label: lbl, cls: "month-col" });
  }
  if (showStatusCol) headDefs.push({ label: "Статус", cls: "" });

  thead.innerHTML = "<tr>" + headDefs.map(h => `<th class="${h.cls}"><span class="th-inner">${h.label}</span></th>`).join("") + "</tr>";

  let html = "";
  for (const r of rows) {
    html += "<tr>";
    html += `<td class="left kbk-col">${escapeHtml(r.kod_vedomstva)}</td>`;
    html += `<td class="kbk-col">${escapeHtml(r.vid_rashoda)}</td>`;
    html += `<td class="kbk-col">${escapeHtml(r.kod_meropriyatiya)}</td>`;
    html += `<td class="kbk-col kbk-col-last">${escapeHtml(r.kod_istochnika)}</td>`;
    html += `<td class="num month-col">${fmtNum(r.summa_sbr)}</td>`;
    html += `<td class="num month-col" style="font-weight:600; background:#fafbff;">${fmtNum(r.total_days)}</td>`;

    for (let d = 1; d <= daysCount; d++) {
      const v = r["d" + d];
      if (lockedDays.includes(d)) {
        html += `<td class="locked month-col" style="background:#f8f9fb;">—</td>`;
      } else {
        html += `<td class="num month-col">${fmtNum(v)}</td>`;
      }
    }
    if (showStatusCol) html += `<td>${statusBadge(r.status)}</td>`;
    html += "</tr>";
  }
  tbody.innerHTML = html || `<tr><td colspan="${headDefs.length}" style="text-align:center;color:#b2bec3;">Нет данных</td></tr>`;
  enableColumnResize(tableId);
}

async function loadDailyLevel2() {
  const ds = getCurrentDataSreza();
  const r = await fetch("/user/daily/get_level2_data?data_sreza=" + encodeURIComponent(ds));
  if (!r.ok) return;
  const data = await r.json();
  DAILY_L2_DATA = data;
  const st = data.grbs_status || STATUS_OPEN;
  if (el("dailyGrbsStatusBadge")) el("dailyGrbsStatusBadge").innerHTML = "Статус: " + statusBadge(st);
  el("btnDailyFormSvod").disabled = ![STATUS_OPEN, STATUS_SAVED, STATUS_CHECKING, STATUS_EDITED, STATUS_FORMED_L2].includes(st);
  el("btnDailyMarkReady2").disabled = (st !== STATUS_FORMED_L2);
  el("btnDailySendAllToEdit").disabled = ![STATUS_OPEN, STATUS_SAVED, STATUS_CHECKING, STATUS_EDITED, STATUS_FORMED_L2].includes(st);

  if (data.totals) {
    el("dailyTotalsL2").innerHTML =
      `<div>СБР: <b>${fmtNum(data.totals.sbr)}</b></div>` +
      `<div>Итого по дням: <b>${fmtNum(data.totals.total_days)}</b></div>`;
  }
  applyDailyL2Filter();

  const cont = el("dailyPbsGroups");
  const groups = data.groups || [];
  if (!groups.length) { cont.innerHTML = '<div style="color:#b2bec3;">Нет данных по ПБС</div>'; return; }
  cont.innerHTML = groups.map((g, idx) => `
    <div class="pbs-group">
      <div class="pbs-group-header" onclick="el('dPbsBody${idx}').classList.toggle('hidden')">
        <b>${escapeHtml(g.full_name || g.id_uroven_1)}</b>
        ${g.full_name && g.full_name !== g.id_uroven_1 ? `<span style="color:#b2bec3;font-size:12px;">(${escapeHtml(g.id_uroven_1)})</span>` : ""}
        ${statusBadge(g.status)}
        <span style="color:#b2bec3;">строк: ${g.rows.length}</span>
        <span class="spacer"></span>
        <button class="btn btn-secondary btn-small" onclick="event.stopPropagation(); dailySendToEditOne('${escapeHtml(g.id_uroven_1)}')">На редактирование</button>
      </div>
      <div class="pbs-group-body hidden" id="dPbsBody${idx}" style="padding:8px; color:#636e72;">
        Строк в расчёте: ${g.rows.length} (суммы учтены в своде выше)
      </div>
    </div>
  `).join("");
}

async function dailyFormSvod() {
  await fetch("/api/daily/form_svod", { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({data_sreza: getCurrentDataSreza()}) });
  loadDailyLevel2();
}
async function dailyMarkReady2() {
  if (!confirm("Отметить дневной свод как «Готов к проверке»?")) return;
  await fetch("/api/daily/mark_ready_2", { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({data_sreza: getCurrentDataSreza()}) });
  loadDailyLevel2();
}
async function dailySendToEditAll() {
  if (!confirm("Отправить всех ПБС на редактирование (по дням)?")) return;
  await fetch("/api/daily/send_to_edit", { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({data_sreza: getCurrentDataSreza(), id_uroven_1: null}) });
  loadDailyLevel2();
}
async function dailySendToEditOne(id1) {
  await fetch("/api/daily/send_to_edit", { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({data_sreza: getCurrentDataSreza(), id_uroven_1: id1}) });
  loadDailyLevel2();
}

async function loadDailyLevel1() {
  const ds = getCurrentDataSreza();
  const r = await fetch("/user/daily/get_level1_data?data_sreza=" + encodeURIComponent(ds));
  if (!r.ok) return;
  const data = await r.json();
  DAILY_L1_DATA = data;
  const st = data.level1_status || STATUS_OPEN;
  if (el("dailyLevel1StatusBadge")) el("dailyLevel1StatusBadge").innerHTML = "Статус свода: " + statusBadge(st);
  el("btnDailyL1FormSvod").disabled = (st === STATUS_APPROVED);
  el("btnDailyL1SendAllToEdit").disabled = (st === STATUS_APPROVED);
  el("btnDailyL1Approve").disabled = (st !== STATUS_FORMED_L1);
  el("btnDailyL1CancelApprove").disabled = (st !== STATUS_APPROVED);

  if (data.totals) {
    el("dailyTotalsL1").innerHTML =
      `<div>СБР: <b>${fmtNum(data.totals.sbr)}</b></div>` +
      `<div>Итого по дням: <b>${fmtNum(data.totals.total_days)}</b></div>`;
  }
  _renderDailySvodTable("tableDailyL1", data.svod_rows || [], data.days_in_month, data.locked_days || [], false);

  const cont = el("dailyGrbsGroups");
  const groups = data.groups || [];
  if (!groups.length) { cont.innerHTML = '<div style="color:#b2bec3;">Нет данных по ГРБС</div>'; return; }
  cont.innerHTML = groups.map(g => `
    <div class="pbs-group">
      <div class="pbs-group-header">
        <b>${escapeHtml(g.full_name || g.id_grbs)}</b> ${statusBadge(g.status)}
        <span style="color:#b2bec3;">строк: ${g.rows.length}</span>
        <span class="spacer"></span>
        ${st !== STATUS_APPROVED ? `<button class="btn btn-secondary btn-small" onclick="dailyL1SendToEditOne('${escapeHtml(g.id_grbs)}')">На редактирование</button>` : ""}
      </div>
    </div>
  `).join("");
}

async function dailyL1FormSvod() {
  await fetch("/api/daily/level1/form_svod", { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({data_sreza: getCurrentDataSreza()}) });
  loadDailyLevel1();
}
async function dailyL1SendToEditAll() {
  if (!confirm("Отправить всех ГРБС на редактирование (по дням)?")) return;
  await fetch("/api/daily/level1/send_to_edit", { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({data_sreza: getCurrentDataSreza(), id_grbs: null}) });
  loadDailyLevel1();
}
async function dailyL1SendToEditOne(idGrbs) {
  await fetch("/api/daily/level1/send_to_edit", { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({data_sreza: getCurrentDataSreza(), id_grbs: idGrbs}) });
  loadDailyLevel1();
}
async function dailyL1Approve() {
  if (!confirm("Утвердить дневной свод?")) return;
  await fetch("/api/daily/level1/approve", { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({data_sreza: getCurrentDataSreza()}) });
  loadDailyLevel1();
}
async function dailyL1CancelApprove() {
  if (!confirm("Отменить утверждение дневного свода?")) return;
  await fetch("/api/daily/level1/cancel_approve", { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({data_sreza: getCurrentDataSreza()}) });
  loadDailyLevel1();
}

document.addEventListener("DOMContentLoaded", async () => {
  el("selMonth").addEventListener("change", onSrezChange);
  el("selYear").addEventListener("change", onSrezChange);
  el("adminMonth").addEventListener("change", updateAdminPreview);
  el("adminYear").addEventListener("change", updateAdminPreview);

  await loadUserPeriod();
  updateAdminPreview();

  buildTabs();
  updateSrezPreview();

  switchWorkMode("forecast");

  const tbl3 = el("tableL3");
  if (tbl3) tbl3.addEventListener("paste", handleTablePaste);

  const tblDaily3 = el("tableDailyL3");
  if (tblDaily3) tblDaily3.addEventListener("paste", handleTablePaste);

  if (CURRENT_USER.is_l3 && !CURRENT_USER.is_admin) {
    setInterval(() => {
      fetch("/api/whoami").catch(() => {});
    }, 5 * 60 * 1000);
  }
});
// ==================== ВСТРОЕННЫЙ ЧАТ (1-НА-1) ====================
let CHAT_OPEN = false;
let CHAT_CONTACTS = [];
let CHAT_ACTIVE_PEER = null;

const CHAT_ANIM_EMOJIS = [
  {
    code: "[wall]",
    title: "Бьётся об стену",
    html: `<span class="emo-svg"><svg viewBox="0 0 28 24" width="26" height="22">
      <rect x="21" y="2" width="5" height="20" rx="1" fill="#d63031"/>
      <line x1="21" y1="7" x2="26" y2="7" stroke="#fff" stroke-width="1"/>
      <line x1="21" y1="12" x2="26" y2="12" stroke="#fff" stroke-width="1"/>
      <line x1="21" y1="17" x2="26" y2="17" stroke="#fff" stroke-width="1"/>
      <g class="emo-wall-head">
        <circle cx="11" cy="13" r="8" fill="#ffeaa7" stroke="#e17055" stroke-width="1.2"/>
        <path d="M13 10 L16 12 M16 10 L13 12" stroke="#2d3436" stroke-width="1.3" stroke-linecap="round"/>
        <path d="M12 16 Q14 14 16 16" stroke="#2d3436" stroke-width="1.3" fill="none"/>
      </g>
    </svg></span>`
  },
  {
    code: "[scream]",
    title: "Кричит / Паника",
    html: `<span class="emo-svg"><svg viewBox="0 0 24 24" width="22" height="22">
      <g class="emo-scream-head">
        <circle cx="12" cy="12" r="9.5" fill="#fdcb6e" stroke="#e17055" stroke-width="1.2"/>
        <circle cx="8.5" cy="9" r="2.3" fill="#fff"/><circle cx="8.5" cy="9" r="1" fill="#2d3436"/>
        <circle cx="15.5" cy="9" r="2.3" fill="#fff"/><circle cx="15.5" cy="9" r="1" fill="#2d3436"/>
        <ellipse cx="12" cy="16" rx="3.5" ry="4.2" fill="#d63031" stroke="#2d3436" stroke-width="1"/>
      </g>
    </svg></span>`
  },
  {
    code: "[sos]",
    title: "SOS / Срочно нужна помощь",
    html: `<span class="emo-svg"><svg viewBox="0 0 24 26" width="22" height="24">
      <g class="emo-sos-badge">
        <rect x="2" y="0.5" width="20" height="7.5" rx="2" fill="#d63031"/>
        <text x="12" y="6.2" text-anchor="middle" font-size="6" font-weight="bold" fill="#fff" font-family="sans-serif">SOS</text>
      </g>
      <circle cx="12" cy="16.5" r="7.5" fill="#ffeaa7" stroke="#e17055" stroke-width="1.1"/>
      <circle cx="9.3" cy="15" r="1.3" fill="#2d3436"/>
      <circle cx="14.7" cy="15" r="1.3" fill="#2d3436"/>
      <ellipse cx="12" cy="19.5" rx="2.4" ry="2" fill="#d63031"/>
    </svg></span>`
  },
  {
    code: "[dizzy]",
    title: "Помятый / Устал",
    html: `<span class="emo-svg"><svg viewBox="0 0 24 24" width="22" height="22">
      <g class="emo-dizzy-head">
        <circle cx="12" cy="12" r="9.5" fill="#ffeaa7" stroke="#b2bec3" stroke-width="1.2"/>
        <circle cx="8.2" cy="9.5" r="3.1" fill="#fff" stroke="#2d3436" stroke-width="1"/>
        <circle cx="8.5" cy="9.8" r="1.2" fill="#2d3436"/>
        <circle cx="15.8" cy="10.2" r="1.5" fill="#fff" stroke="#2d3436" stroke-width="1"/>
        <circle cx="15.8" cy="10.2" r="0.7" fill="#2d3436"/>
        <path d="M8 16.5 Q11 18 13.5 15.5 T16.5 16.8" stroke="#2d3436" stroke-width="1.3" fill="none" stroke-linecap="round"/>
      </g>
    </svg></span>`
  },
  { code: "[dance]",  html: `<span class="emo-anim emo-bounce">🥳</span>`, title: "Ура / Праздник" },
  { code: "[heart]",  html: `<span class="emo-anim emo-pulse">❤️</span>`,  title: "Сердце" },
  { code: "[like]",   html: `<span class="emo-anim emo-bounce">👍</span>`, title: "Отлично / Согласовано" },
  { code: "[idea]",   html: `<span class="emo-anim emo-blink">💡</span>`,  title: "Есть идея!" },
  { code: "[bell]",   html: `<span class="emo-anim emo-swing">🔔</span>`,  title: "Напоминание / Внимание" },
  { code: "[work]",   html: `<span class="emo-anim emo-spin">⚙️</span>`,   title: "В работе" },
  { code: "[clap]",   html: `<span class="emo-anim emo-pulse">👏</span>`,  title: "Аплодисменты" },
  { code: "[fire]",   html: `<span class="emo-anim emo-pulse">🔥</span>`,  title: "Срочно / Огонь" }
];

const CHAT_STATIC_EMOJIS = [
  "😊", "😂", "😉", "🤔", "😅", "😢", "😮", "🙏",
  "✅", "❌", "⚠️", "❓", "📄", "📊", "☕", "🤝"
];

(function initChatEmojiPicker() {
  const animGrid = el("chatAnimEmojiGrid");
  const statGrid = el("chatStaticEmojiGrid");
  if (animGrid) {
    animGrid.innerHTML = CHAT_ANIM_EMOJIS.map(e =>
      `<button type="button" class="chat-emoji-item" title="${e.title}" onclick="insertChatEmoji('${e.code}')">${e.html}</button>`
    ).join("");
  }
  if (statGrid) {
    statGrid.innerHTML = CHAT_STATIC_EMOJIS.map(ch =>
      `<button type="button" class="chat-emoji-item" onclick="insertChatEmoji('${ch}')">${ch}</button>`
    ).join("");
  }
})();

function toggleChatEmojiPopover(ev) {
  if (ev) ev.stopPropagation();
  const pop = el("chatEmojiPopover");
  if (pop) pop.classList.toggle("hidden");
}

function insertChatEmoji(token) {
  const inp = el("chatMsgInput");
  if (!inp || inp.disabled) return;
  const start = inp.selectionStart ?? inp.value.length;
  const end = inp.selectionEnd ?? inp.value.length;
  const insertText = (start > 0 && inp.value[start - 1] !== " " ? " " : "") + token + " ";
  inp.value = inp.value.slice(0, start) + insertText + inp.value.slice(end);
  inp.focus();
  const pos = start + insertText.length;
  inp.setSelectionRange(pos, pos);
  const pop = el("chatEmojiPopover");
  if (pop) pop.classList.add("hidden");
}

function formatChatMessageBody(rawText) {
  let safe = escapeHtml(rawText);
  safe = safe
    .replace(/(^|\s):-\)/g, "$1😊")
    .replace(/(^|\s):\)/g, "$1😊")
    .replace(/(^|\s);-\)/g, "$1😉")
    .replace(/(^|\s);\)/g, "$1😉")
    .replace(/(^|\s):-\(/g, "$1😢")
    .replace(/(^|\s):\(/g, "$1😢")
    .replace(/(^|\s):-D/g, "$1😂")
    .replace(/(^|\s):D/g, "$1😂");

  for (const e of CHAT_ANIM_EMOJIS) {
    safe = safe.split(e.code).join(`<span title="${e.title}">${e.html}</span>`);
  }
  return safe;
}

function toggleChatWindow() {
  CHAT_OPEN = !CHAT_OPEN;
  const win = el("chatWindow");
  win.classList.toggle("hidden", !CHAT_OPEN);
  if (CHAT_OPEN) {
    const isMob = window.innerWidth <= 768;
    if (isMob) win.classList.remove("mobile-in-dialog");
    loadChatContacts(!isMob);
  }
}

async function loadChatContacts(autoSelectFirst = false) {
  try {
    const r = await fetch("/api/chat/contacts");
    if (!r.ok) return;
    const data = await r.json();
    CHAT_CONTACTS = data.contacts || [];

    const badge = el("chatUnreadBadge");
    if (badge) {
      if (data.total_unread > 0) {
        badge.textContent = String(data.total_unread);
        badge.classList.remove("hidden");
      } else {
        badge.classList.add("hidden");
      }
    }
    const onl = el("chatOnlineLabel");
    if (onl) {
      onl.textContent = data.online_count > 0 ? `(в сети: ${data.online_count})` : "";
    }

    renderChatContacts();

    if (CHAT_OPEN) {
      if (CHAT_ACTIVE_PEER) {
        await loadChatMessages(CHAT_ACTIVE_PEER, false);
      } else if (autoSelectFirst && CHAT_CONTACTS.length > 0) {
        selectChatPeer(CHAT_CONTACTS[0].username);
      }
    }
  } catch (e) {}
}

function renderChatContacts() {
  const list = el("chatContactsList");
  if (!list) return;
  if (!CHAT_CONTACTS.length) {
    list.innerHTML = '<div style="padding:14px; color:#b2bec3; font-size:12px;">Нет доступных собеседников</div>';
    return;
  }
  list.innerHTML = CHAT_CONTACTS.map(c => {
    const activeCls = (c.username === CHAT_ACTIVE_PEER) ? " active" : "";
    const dotCls = c.online ? " online" : "";
    const unreadHtml = c.unread > 0 ? `<span class="chat-unread-badge">${c.unread}</span>` : "";
    return `
      <div class="chat-contact-item${activeCls}" onclick="selectChatPeer('${escapeHtml(c.username)}')">
        <span class="chat-status-dot${dotCls}" title="${c.online ? 'В сети' : 'Не в сети'}"></span>
        <div class="chat-contact-info">
          <div class="chat-contact-name" title="${escapeHtml(c.full_name)}">${escapeHtml(c.full_name)}</div>
          <div class="chat-contact-role">${escapeHtml(c.role_hint)}</div>
        </div>
        ${unreadHtml}
      </div>
    `;
  }).join("");
}

function backToChatContacts() {
  const win = el("chatWindow");
  if (win) win.classList.remove("mobile-in-dialog");
}

async function selectChatPeer(username) {
  CHAT_ACTIVE_PEER = username;
  const win = el("chatWindow");
  if (win) win.classList.add("mobile-in-dialog");

  const peerObj = CHAT_CONTACTS.find(c => c.username === username);
  if (el("chatDialogHead")) {
    el("chatDialogHead").textContent = peerObj
      ? `${peerObj.full_name} (${peerObj.online ? "в сети" : "не в сети"})`
      : username;
  }
  el("chatMsgInput").disabled = false;
  el("chatSendBtn").disabled = false;
  if (el("chatEmojiBtn")) el("chatEmojiBtn").disabled = false;
  if (window.innerWidth > 768) {
    el("chatMsgInput").focus();
  }
  renderChatContacts();
  await loadChatMessages(username, true);
  await loadChatContacts(false);
}


async function loadChatMessages(peer, scrollToBottom = true) {
  if (!peer) return;
  try {
    const r = await fetch("/api/chat/messages?peer=" + encodeURIComponent(peer));
    if (!r.ok) return;
    const data = await r.json();
    const msgs = data.messages || [];
    const box = el("chatMessagesList");
    if (!box) return;

    const wasAtBottom = (box.scrollHeight - box.scrollTop - box.clientHeight) < 40;
    if (!msgs.length) {
      box.innerHTML = '<div style="margin:auto; color:#b2bec3; font-size:12px;">Сообщений пока нет. Напишите первым!</div>';
      return;
    }
    box.innerHTML = msgs.map(m => `
      <div class="chat-msg ${m.is_mine ? 'out' : 'in'}">
        <div>${formatChatMessageBody(m.body)}</div>
        <div class="chat-msg-time">${escapeHtml(m.created_at.slice(11, 16))}</div>
      </div>
    `).join("");

    if (scrollToBottom || wasAtBottom) {
      box.scrollTop = box.scrollHeight;
    }
  } catch (e) {}
}

async function sendChatMessage() {
  if (!CHAT_ACTIVE_PEER) return;
  const inp = el("chatMsgInput");
  const text = (inp.value || "").trim();
  if (!text) return;

  inp.value = "";
  try {
    const r = await fetch("/api/chat/send", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ recipient: CHAT_ACTIVE_PEER, body: text })
    });
    if (r.ok) {
      await loadChatMessages(CHAT_ACTIVE_PEER, true);
      await loadChatContacts(false);
    }
  } catch (e) {}
}

// Запускаем начальную проверку сообщений и периодический опрос каждые 5 секунд
setTimeout(() => loadChatContacts(false), 800);
setInterval(() => {
  if (!document.hidden) loadChatContacts(false);
}, 5000);

// Закрытие окна чата при клике вне его области
document.addEventListener("mousedown", (e) => {
  const pop = el("chatEmojiPopover");
  const eBtn = el("chatEmojiBtn");
  if (pop && !pop.classList.contains("hidden")) {
    if (!pop.contains(e.target) && (!eBtn || !eBtn.contains(e.target))) {
      pop.classList.add("hidden");
    }
  }
  if (!CHAT_OPEN) return;
  const win = el("chatWindow");
  const btn = el("chatTriggerBtn");
  if (!win) return;
  if (win.contains(e.target)) return;
  if (btn && btn.contains(e.target)) return;
  CHAT_OPEN = false;
  win.classList.add("hidden");
});

// Изменение размеров окна чата (ширина, высота, диагональ)
(function initChatResize() {
  const win = el("chatWindow");
  const leftGrip = el("chatResizeLeft");
  const bottomGrip = el("chatResizeBottom");
  const cornerGrip = el("chatResizeCorner");
  const splitter = el("chatSplitter");
  const contactsPane = el("chatContactsList");
  const emojiPopover = el("chatEmojiPopover");

  if (splitter && contactsPane) {
    splitter.addEventListener("mousedown", (e) => {
      e.preventDefault();
      e.stopPropagation();
      const startX = e.clientX;
      const startContactsW = contactsPane.getBoundingClientRect().width;
      const winW = win.getBoundingClientRect().width;
      splitter.classList.add("dragging");
      document.body.style.cursor = "col-resize";

      function onMove(ev) {
        const delta = ev.clientX - startX;
        // Ограничиваем ширину контактов: минимум 140px, максимум (ширина окна чата - 220px под диалог)
        const maxW = Math.max(180, winW - 220);
        const newW = Math.min(maxW, Math.max(140, startContactsW + delta));
        contactsPane.style.width = newW + "px";
        if (emojiPopover) {
          emojiPopover.style.left = (newW + 13) + "px";
        }
      }

      function onUp() {
        splitter.classList.remove("dragging");
        document.body.style.cursor = "";
        document.removeEventListener("mousemove", onMove);
        document.removeEventListener("mouseup", onUp);
      }

      document.addEventListener("mousemove", onMove);
      document.addEventListener("mouseup", onUp);
    });
  }
  if (!win) return;

  function startResize(e, modeX, modeY) {
    e.preventDefault();
    e.stopPropagation();
    const startX = e.clientX;
    const startY = e.clientY;
    const rect = win.getBoundingClientRect();
    const startW = rect.width;
    const startH = rect.height;

    function onMove(ev) {
      if (modeX) {
        // Окно прижато вправо, поэтому движение мыши влево (startX - ev.clientX) увеличивает ширину
        const newW = Math.min(window.innerWidth - 24, Math.max(360, startW + (startX - ev.clientX)));
        win.style.width = newW + "px";
      }
      if (modeY) {
        const newH = Math.min(window.innerHeight - 120, Math.max(280, startH + (ev.clientY - startY)));
        win.style.height = newH + "px";
      }
    }

    function onUp() {
      document.removeEventListener("mousemove", onMove);
      document.removeEventListener("mouseup", onUp);
    }

    document.addEventListener("mousemove", onMove);
    document.addEventListener("mouseup", onUp);
  }

  if (leftGrip) leftGrip.addEventListener("mousedown", (e) => startResize(e, true, false));
  if (bottomGrip) bottomGrip.addEventListener("mousedown", (e) => startResize(e, false, true));
  if (cornerGrip) cornerGrip.addEventListener("mousedown", (e) => startResize(e, true, true));
})();

// ==================== АРХИВ СВОДОВ ====================

async function saveSvodToArchive(svodType) {
  document.querySelectorAll(".dropdown-menu.show").forEach(m => m.classList.remove("show"));
  const data_sreza = getCurrentDataSreza();
  if (!data_sreza) { alert("Выберите период"); return; }

  const namesMap = {
    full: "По месяцам (По КБК)",
    short: "По месяцам (Сокращённый)",
    daily: "По дням (По КБК)"
  };
  const label = namesMap[svodType] || svodType;
  if (!confirm(`Сохранить текущий свод «${label}» за период ${formatSrezLabel(data_sreza)} в Архив?`)) return;

  const msgEl = (svodType === "daily") ? el("msgDailyL1") : el("msgL1");
  if (msgEl) { msgEl.textContent = "Сохранение в архив..."; msgEl.className = "msg"; }

  try {
    const r = await fetch("/api/archive/save", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ data_sreza, svod_type: svodType })
    });
    const data = await r.json();
    if (!r.ok) {
      if (msgEl) { msgEl.textContent = "Ошибка: " + (data.detail || r.status); msgEl.className = "msg err"; }
      return;
    }
    if (msgEl) {
      msgEl.textContent = `Свод успешно сохранён в архив: ${data.filename}`;
      msgEl.className = "msg ok";
    }
  } catch (e) {
    if (msgEl) { msgEl.textContent = "Сетевая ошибка"; msgEl.className = "msg err"; }
  }
}

function clearArchiveFilters() {
  if (el("archSrezFilter")) el("archSrezFilter").value = "";
  if (el("archTypeFilter")) el("archTypeFilter").value = "";
  if (el("archSearchFilter")) el("archSearchFilter").value = "";
  renderArchiveTable();
}

async function loadArchive() {
  const tbody = el("tableArchive")?.querySelector("tbody");
  if (!tbody) return;
  try {
    const r = await fetch("/api/archive/list");
    if (!r.ok) {
      tbody.innerHTML = '<tr><td colspan="6" style="color:#d63031;">Ошибка загрузки архива</td></tr>';
      return;
    }
    const data = await r.json();
    ARCHIVE_ITEMS = data.items || [];

    // Заполняем селект срезов из имеющихся записей
    const srezSel = el("archSrezFilter");
    if (srezSel) {
      const prevVal = srezSel.value;
      const uniqueSrez = [...new Set(ARCHIVE_ITEMS.map(x => x.data_sreza).filter(Boolean))];
      srezSel.innerHTML = '<option value="">Все срезы</option>' +
        uniqueSrez.map(s => `<option value="${escapeHtml(s)}">${escapeHtml(formatSrezLabel(s))}</option>`).join("");
      if (uniqueSrez.includes(prevVal)) srezSel.value = prevVal;
    }

    renderArchiveTable();
  } catch (e) {
    tbody.innerHTML = '<tr><td colspan="6" style="color:#d63031;">Сетевая ошибка</td></tr>';
  }
}

function renderArchiveTable() {
  const tbody = el("tableArchive")?.querySelector("tbody");
  const hint = el("archCountHint");
  if (!tbody) return;

  const fSrez = (el("archSrezFilter")?.value || "").trim();
  const fType = (el("archTypeFilter")?.value || "").trim();
  const fSearch = (el("archSearchFilter")?.value || "").trim().toLowerCase();

  const filtered = ARCHIVE_ITEMS.filter(it => {
    if (fSrez && it.data_sreza !== fSrez) return false;
    if (fType && it.svod_type !== fType) return false;
    if (fSearch) {
      const hay = `${it.filename} ${it.created_by} ${it.created_by_name}`.toLowerCase();
      if (!hay.includes(fSearch)) return false;
    }
    return true;
  });

  if (hint) hint.textContent = `Показано: ${filtered.length} из ${ARCHIVE_ITEMS.length}`;

  if (!filtered.length) {
    tbody.innerHTML = '<tr><td colspan="6" style="text-align:center;color:#b2bec3;">В архиве пока нет записей</td></tr>';
    return;
  }

  tbody.innerHTML = filtered.map(it => {
    const author = it.created_by_name && it.created_by_name !== it.created_by
      ? `${escapeHtml(it.created_by_name)} (${escapeHtml(it.created_by)})`
      : escapeHtml(it.created_by);
    return `<tr>
      <td class="left"><b>${escapeHtml(it.filename)}</b></td>
      <td>${escapeHtml(it.svod_type)}</td>
      <td>${escapeHtml(formatSrezLabel(it.data_sreza))}</td>
      <td class="left">${author}</td>
      <td>${escapeHtml(it.created_at)}</td>
      <td style="white-space:nowrap;">
        <a class="btn btn-success btn-small" style="text-decoration:none; display:inline-block;" href="/api/archive/download/${it.id}" target="_blank">Выгрузить в Excel</a>
        <button class="btn btn-danger btn-small" onclick="deleteArchiveItem(${it.id}, '${escapeHtml(it.filename)}')">Удалить</button>
      </td>
    </tr>`;
  }).join("");
}

async function deleteArchiveItem(itemId, filename) {
  if (!confirm(`Вы действительно хотите удалить файл из архива?\n\n${filename}\n\nДействие необратимо.`)) return;
  const msg = el("msgArchive");
  if (msg) { msg.textContent = ""; msg.className = "msg"; }
  try {
    const r = await fetch(`/api/archive/delete/${itemId}`, { method: "POST" });
    const data = await r.json();
    if (!r.ok) {
      if (msg) { msg.textContent = "Ошибка: " + (data.detail || r.status); msg.className = "msg err"; }
      return;
    }
    if (msg) { msg.textContent = `Файл «${filename}» удалён из архива`; msg.className = "msg ok"; }
    loadArchive();
  } catch (e) {
    if (msg) { msg.textContent = "Сетевая ошибка"; msg.className = "msg err"; }
  }
}

</script>
</body>
</html>"""

    html = (html
        .replace("__USERNAME__", str(username))
        .replace("__FULL_NAME__", str(full_name))
        .replace("__ROLES__", str(roles_raw))
        .replace("__VED__", str(ved_raw))
        .replace("__IS_ADMIN__", "true" if is_admin else "false")
        .replace("__IS_L3__", "true" if is_l3 else "false")
        .replace("__IS_L2__", "true" if is_l2 else "false")
        .replace("__IS_L1__", "true" if is_l1 else "false")
        .replace("__ALL_ACCESS__", "true" if all_access else "false")
        .replace("__DEFAULT_MODE__", default_mode)
    )
    return HTMLResponse(html)

# =========================
# АРХИВ СВОДОВ КОНСОЛИДАТОРА
# =========================
class ArchiveSavePayload(BaseModel):
    data_sreza: str
    svod_type: str  # "full" | "short" | "daily"


def _can_view_archive(user: Dict[str, Any]) -> bool:
    return bool(user_is_level1(user) or is_admin_user(user))


def _can_save_archive(user: Dict[str, Any]) -> bool:
    # Только пользователи с ролью 1 уровня
    return bool(user_is_level1(user))


@app.post("/api/archive/save")
def api_archive_save(payload: ArchiveSavePayload, request: Request):
    user = require_user(request)
    if not _can_save_archive(user):
        raise HTTPException(status_code=403, detail="Отправка в архив доступна только пользователям 1 уровня")

    data_sreza = to_code_str(payload.data_sreza)
    svod_type = to_code_str(payload.svod_type) or "full"
    month = period_month(data_sreza)
    year = period_year(data_sreza)
    if month is None or year is None:
        raise HTTPException(status_code=400, detail="Некорректный период среза")

    if svod_type not in ("full", "short", "daily"):
        raise HTTPException(status_code=400, detail="Некорректный тип свода")

    conn = get_db()
    try:
        # Генерируем Excel-байты через существующие функции экспорта
        if svod_type in ("full", "short"):
            sum_cols = ", ".join([f"SUM(COALESCE(v.m{i}, 0)) AS sum_m{i}" for i in range(1, 13)])
            sql = f"""
                WITH agg_kbk AS (
                    SELECT
                        kod_vedomstva, vid_rashoda, kod_meropriyatiya, kod_istochnika,
                        MIN(id) AS id,
                        SUM(COALESCE(summa_sbr, 0)) AS summa_sbr,
                        MAX(COALESCE(grbs_m1, 0)) AS grbs_m1,
                        MAX(COALESCE(grbs_m2, 0)) AS grbs_m2,
                        MAX(COALESCE(grbs_m3, 0)) AS grbs_m3,
                        MAX(COALESCE(grbs_m4, 0)) AS grbs_m4,
                        MAX(COALESCE(grbs_m5, 0)) AS grbs_m5,
                        MAX(COALESCE(grbs_m6, 0)) AS grbs_m6,
                        MAX(COALESCE(grbs_m7, 0)) AS grbs_m7,
                        MAX(COALESCE(grbs_m8, 0)) AS grbs_m8,
                        MAX(COALESCE(grbs_m9, 0)) AS grbs_m9,
                        MAX(COALESCE(grbs_m10, 0)) AS grbs_m10,
                        MAX(COALESCE(grbs_m11, 0)) AS grbs_m11,
                        MAX(COALESCE(grbs_m12, 0)) AS grbs_m12
                    FROM kbk k
                    WHERE k.data_sreza = %s
                    GROUP BY kod_vedomstva, vid_rashoda, kod_meropriyatiya, kod_istochnika
                )
                SELECT
                    a.id, a.kod_vedomstva, a.vid_rashoda, a.kod_meropriyatiya, a.kod_istochnika,
                    a.summa_sbr,
                    a.grbs_m1, a.grbs_m2, a.grbs_m3, a.grbs_m4, a.grbs_m5, a.grbs_m6,
                    a.grbs_m7, a.grbs_m8, a.grbs_m9, a.grbs_m10, a.grbs_m11, a.grbs_m12,
                    {sum_cols}
                FROM agg_kbk a
                LEFT JOIN values_by_pbs v ON v.kbk_id IN (
                    SELECT id FROM kbk
                    WHERE data_sreza = %s AND kod_vedomstva = a.kod_vedomstva
                    AND vid_rashoda = a.vid_rashoda AND kod_meropriyatiya = a.kod_meropriyatiya
                    AND kod_istochnika = a.kod_istochnika
                )
                GROUP BY a.kod_vedomstva, a.vid_rashoda, a.kod_meropriyatiya, a.kod_istochnika, a.id, a.summa_sbr,
                         a.grbs_m1, a.grbs_m2, a.grbs_m3, a.grbs_m4, a.grbs_m5, a.grbs_m6,
                         a.grbs_m7, a.grbs_m8, a.grbs_m9, a.grbs_m10, a.grbs_m11, a.grbs_m12
                ORDER BY a.kod_vedomstva, a.vid_rashoda, a.kod_meropriyatiya, a.kod_istochnika
            """
            rows = conn.execute(sql, [data_sreza, data_sreza]).fetchall()
            if not rows:
                raise HTTPException(status_code=400, detail="Нет данных свода за выбранный период")

            resp = _export_svod_short(rows, data_sreza, month, year) if svod_type == "short" else _export_svod_full(rows, data_sreza, month, year)
            excel_bytes = resp.body_iterator.read() if hasattr(resp.body_iterator, "read") else b"".join([chunk for chunk in resp.body_iterator])
            type_label = "По_месяцам_сокращенный" if svod_type == "short" else "По_месяцам_по_КБК"
            type_human = "По месяцам (Сокращённый)" if svod_type == "short" else "По месяцам (По КБК)"
        else:
            # Свод по дням
            resp = api_daily_export_svod(request=request, data_sreza=data_sreza)
            excel_bytes = resp.body_iterator.read() if hasattr(resp.body_iterator, "read") else b"".join([chunk for chunk in resp.body_iterator])
            type_label = "По_дням_по_КБК"
            type_human = "По дням (По КБК)"

        os.makedirs(ARCHIVE_DIR, exist_ok=True)
        now_dt = datetime.now(MSK_TZ)
        ts_file = now_dt.strftime("%Y-%m-%d_%H-%M")
        srez_tag = f"{MONTH_NAMES_RU[month - 1]}_{year}"
        display_filename = f"Свод_{type_label}_срез_{srez_tag}_{ts_file}.xlsx"
        stored_name = f"{secrets.token_hex(16)}.xlsx"
        full_path = os.path.join(ARCHIVE_DIR, stored_name)

        with open(full_path, "wb") as f:
            f.write(excel_bytes)

        created_at = now_dt.strftime("%Y-%m-%d %H:%M:%S")
        uname = to_code_str(user.get("username"))
        fname = to_code_str(user.get("full_name")) or uname

        conn.execute(
            """INSERT INTO svod_archive (filename, stored_name, svod_type, data_sreza, created_by, created_by_name, created_at)
               VALUES (%s, %s, %s, %s, %s, %s, %s)""",
            (display_filename, stored_name, type_human, data_sreza, uname, fname, created_at),
        )
        _log_status_change(
            conn,
            user,
            data_sreza,
            f"Сохранение свода в архив: {display_filename} ({type_human})",
            "В архиве",
            "archive",
        )
        conn.commit()
        return {"ok": True, "filename": display_filename}
    finally:
        conn.close()


@app.get("/api/archive/list")
def api_archive_list(request: Request):
    user = require_user(request)
    if not _can_view_archive(user):
        raise HTTPException(status_code=403, detail="Доступ только для администратора и 1 уровня")

    conn = get_db()
    try:
        rows = conn.execute(
            """SELECT id, filename, svod_type, data_sreza, created_by, created_by_name, created_at
               FROM svod_archive
               ORDER BY id DESC"""
        ).fetchall()
        return {"items": [dict(r) for r in rows]}
    finally:
        conn.close()


@app.get("/api/archive/download/{item_id}")
def api_archive_download(item_id: int, request: Request):
    user = require_user(request)
    if not _can_view_archive(user):
        raise HTTPException(status_code=403, detail="Доступ только для администратора и 1 уровня")

    conn = get_db()
    try:
        row = conn.execute(
            "SELECT filename, stored_name FROM svod_archive WHERE id = %s",
            (item_id,),
        ).fetchone()
    finally:
        conn.close()

    if not row:
        raise HTTPException(status_code=404, detail="Запись архива не найдена")

    full_path = os.path.join(ARCHIVE_DIR, os.path.basename(row["stored_name"]))
    if not os.path.isfile(full_path):
        raise HTTPException(status_code=404, detail="Файл на сервере не найден")

    return FileResponse(
        path=full_path,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=row["filename"],
    )


@app.post("/api/archive/delete/{item_id}")
def api_archive_delete(item_id: int, request: Request):
    user = require_user(request)
    if not _can_view_archive(user):
        raise HTTPException(status_code=403, detail="Доступ только для администратора и 1 уровня")

    conn = get_db()
    try:
        row = conn.execute(
            "SELECT filename, stored_name, svod_type, data_sreza FROM svod_archive WHERE id = %s",
            (item_id,),
        ).fetchone()
        if not row:
            raise HTTPException(status_code=404, detail="Запись архива не найдена")

        full_path = os.path.join(ARCHIVE_DIR, os.path.basename(row["stored_name"]))
        if os.path.isfile(full_path):
            os.remove(full_path)

        conn.execute("DELETE FROM svod_archive WHERE id = %s", (item_id,))
        _log_status_change(
            conn,
            user,
            row["data_sreza"] or "",
            f"Удаление свода из архива: {row['filename']} ({row['svod_type']})",
            "Удалён из архива",
            "archive",
        )
        conn.commit()
        return {"ok": True}
    finally:
        conn.close()

# =========================
# ROOT
# =========================
@app.get("/")
def root(request: Request):
    user = get_current_user(request)
    if user:
        return RedirectResponse(url="/lk")
    return RedirectResponse(url="/login")