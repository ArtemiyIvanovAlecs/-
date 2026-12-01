# -*- coding: utf-8 -*-
import os
import json
import sqlite3
import secrets
import time
import io
from datetime import datetime
from typing import Optional, List, Dict, Any

import pandas as pd
from fastapi import FastAPI, Request, Response, UploadFile, File, Form, HTTPException, Query
from fastapi.responses import HTMLResponse, RedirectResponse, StreamingResponse
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel

# =========================
# КОНФИГ
# =========================
BASE_DIR = "/var/www/svod/data"
EXCEL_DB = os.path.join(BASE_DIR, "база_данных.xlsx")
SQLITE_DB = os.path.join(BASE_DIR, "база_данных.db")
SESSIONS_FILE = os.path.join(BASE_DIR, "sessions.json")
SHEET_USERS = "Пользователи"

REPORT_YEAR = 2025
ALL_MONTH_KEYS = [f"m{i}" for i in range(1, 13)]
SESSION_TTL_SECONDS = 12 * 60 * 60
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

# Матрицы переходов
PBS_EDITABLE_FROM = {STATUS_SAVED, STATUS_EDITED}
PBS_CHECK_FROM = {STATUS_SAVED, STATUS_EDITED}
# «Сформировать свод» на 2 уровне разрешено из:
# Открыто / Сохранено / На проверке / На редактировании / Сформирован свод Уровень 2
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
def get_db():
    conn = sqlite3.connect(SQLITE_DB, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    return conn


def db_columns(conn, table: str) -> List[str]:
    try:
        rows = conn.execute(f"PRAGMA table_info({table})").fetchall()
        return [r["name"] for r in rows]
    except Exception:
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
            id_uroven_1 TEXT
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS kbk (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            data_sreza TEXT,
            kod_vedomstva TEXT,
            vid_rashoda TEXT,
            kod_meropriyatiya TEXT,
            kod_istochnika TEXT,
            summa_sbr REAL,
            grbs_m1 REAL, grbs_m2 REAL, grbs_m3 REAL, grbs_m4 REAL,
            grbs_m5 REAL, grbs_m6 REAL, grbs_m7 REAL, grbs_m8 REAL,
            grbs_m9 REAL, grbs_m10 REAL, grbs_m11 REAL, grbs_m12 REAL
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS values_by_pbs (
            kbk_id INTEGER,
            id_uroven_1 TEXT,
            m1 REAL, m2 REAL, m3 REAL, m4 REAL,
            m5 REAL, m6 REAL, m7 REAL, m8 REAL,
            m9 REAL, m10 REAL, m11 REAL, m12 REAL,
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
            updated_at TEXT,
            updated_by TEXT
        )
    """)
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
            conn.execute(f"ALTER TABLE values_by_pbs ADD COLUMN m{i} REAL")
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
            conn.execute(f"ALTER TABLE kbk ADD COLUMN grbs_m{i} REAL")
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
                "INSERT OR REPLACE INTO users(username, password, full_name, vedomstva, roles, id_uroven_1) VALUES (?,?,?,?,?,?)",
                (uname, pwd, fn, ved, roles, id1),
            )
        else:
            conn.execute(
                "INSERT OR REPLACE INTO users(username, password, vedomstva, roles, id_uroven_1) VALUES (?,?,?,?,?)",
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


def get_session(session_id: Optional[str]) -> Optional[Dict[str, Any]]:
    if not session_id:
        return None
    _load_sessions()
    _cleanup_sessions()
    s = _sessions_cache.get(session_id)
    if not s:
        return None
    if s.get("expires_at", 0) < time.time():
        _sessions_cache.pop(session_id, None)
        _save_sessions()
        return None
    s["expires_at"] = time.time() + SESSION_TTL_SECONDS
    _sessions_cache[session_id] = s
    _save_sessions()
    return s


def put_session(user: Dict[str, Any]) -> str:
    _load_sessions()
    sid = secrets.token_urlsafe(32)
    _sessions_cache[sid] = {"user": user, "expires_at": time.time() + SESSION_TTL_SECONDS}
    _save_sessions()
    return sid


def delete_session(session_id: Optional[str]):
    if not session_id:
        return
    _load_sessions()
    if session_id in _sessions_cache:
        _sessions_cache.pop(session_id, None)
        _save_sessions()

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
    return is_admin_user(user) or user_has_role(user, "all") or user_has_role(user, "все")


def user_is_level3(user: Dict[str, Any]) -> bool:
    return user_has_role(user, "level_3") or user_has_role(user, "3") or user_has_role(user, "3 уровень")


def user_is_level2(user: Dict[str, Any]) -> bool:
    return user_has_role(user, "level_2") or user_has_role(user, "2") or user_has_role(user, "2 уровень")


def user_is_level1(user: Dict[str, Any]) -> bool:
    return user_has_role(user, "level_1") or user_has_role(user, "1") or user_has_role(user, "1 уровень")


def user_vedomstva_list(user: Dict[str, Any]) -> List[str]:
    raw = (user or {}).get("vedomstva") or ""
    return [p.strip() for p in str(raw).replace(";", ",").split(",") if p.strip()]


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

    if marker == "pbs":
        return f"podved_{ved}_1" if ved else ""
    if marker == "grbs":
        return f"grbs{ved}" if ved else ""

    if raw and raw not in ("-", "pbs", "grbs"):
        return raw
    if user_is_level3(user):
        return f"podved_{ved}_1" if ved else ""
    if user_is_level2(user):
        return f"grbs{ved}" if ved else ""
    return ""


def fallback_id_uroven_1(user: Dict[str, Any]) -> str:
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


@app.on_event("startup")
def on_startup():
    init_db()
    migrate_values_columns()
    migrate_kbk_grbs_months()
    migrate_users_last_period()
    migrate_users_full_name()
    migrate_users_from_excel()
    migrate_site_messages_columns()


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
           FROM users WHERE username = ?""",
        (payload.username.strip(),),
    ).fetchone()
    conn.close()
    if not row:
        raise HTTPException(status_code=401, detail="Неверный логин или пароль")
    if to_code_str(row["password"]) != to_code_str(payload.password):
        raise HTTPException(status_code=401, detail="Неверный логин или пароль")
    user = {
        "username": row["username"],
        "full_name": (row["full_name"] or "") if "full_name" in row.keys() else "",
        "vedomstva": row["vedomstva"] or "",
        "roles": row["roles"] or "",
        "id_uroven_1": row["id_uroven_1"] or "",
    }
    sid = put_session(user)
    response.set_cookie(
        key=SESSION_COOKIE_NAME,
        value=sid,
        max_age=SESSION_TTL_SECONDS,
        httponly=True,
        samesite="lax",
    )
    return {"ok": True, "user": user}


@app.post("/api/auth/logout")
def api_logout(request: Request, response: Response):
    sid = request.cookies.get(SESSION_COOKIE_NAME)
    delete_session(sid)
    response.delete_cookie(SESSION_COOKIE_NAME)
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
        "SELECT last_period FROM users WHERE username = ?", (username,)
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
        "UPDATE users SET last_period = ? WHERE username = ?",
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
        "SELECT status FROM pbs_status WHERE data_sreza=? AND id_uroven_1=?",
        (data_sreza, id_uroven_1),
    ).fetchone()
    return (row["status"] if row and row["status"] else STATUS_OPEN)


def _set_pbs_status(conn, data_sreza: str, id_uroven_1: str, status: str):
    conn.execute(
        "INSERT OR REPLACE INTO pbs_status(data_sreza, id_uroven_1, status, updated_at) VALUES (?,?,?,?)",
        (data_sreza, id_uroven_1, status, now_iso()),
    )


def _get_grbs_status(conn, data_sreza: str, id_grbs: str) -> str:
    row = conn.execute(
        "SELECT status FROM grbs_status WHERE data_sreza=? AND id_grbs=?",
        (data_sreza, id_grbs),
    ).fetchone()
    return (row["status"] if row and row["status"] else STATUS_OPEN)


def _set_grbs_status(conn, data_sreza: str, id_grbs: str, status: str):
    conn.execute(
        "INSERT OR REPLACE INTO grbs_status(data_sreza, id_grbs, status, updated_at) VALUES (?,?,?,?)",
        (data_sreza, id_grbs, status, now_iso()),
    )


def _get_level1_status(conn, data_sreza: str) -> str:
    row = conn.execute(
        "SELECT status FROM level1_status WHERE data_sreza=?",
        (data_sreza,),
    ).fetchone()
    return (row["status"] if row and row["status"] else STATUS_OPEN)


def _set_level1_status(conn, data_sreza: str, status: str):
    conn.execute(
        "INSERT OR REPLACE INTO level1_status(data_sreza, status, updated_at) VALUES (?,?,?)",
        (data_sreza, status, now_iso()),
    )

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
        """INSERT OR REPLACE INTO site_messages(key, text, color, font_size, updated_at, updated_by)
           VALUES ('login', ?, ?, ?, ?, ?)""",
        (text, color, font_size, now_iso(), updated_by),
    )

def _grbs_id_from_ved(kod_ved: str) -> str:
    kod = to_code_str(kod_ved)
    if not kod:
        return ""
    return f"grbs{kod}"


def _grbs_list_from_users(conn) -> List[Dict[str, Any]]:
    has_fn = "full_name" in db_columns(conn, "users")
    fn_col = "u.full_name" if has_fn else "'' AS full_name"
    rows = conn.execute(
        f"""SELECT u.username, {fn_col}, u.vedomstva, u.id_uroven_1, u.roles
            FROM users u
            WHERE (lower(COALESCE(u.roles,'')) LIKE '%level_2%'
                   OR lower(COALESCE(u.roles,'')) LIKE '%2 уровень%'
                   OR lower(COALESCE(u.roles,'')) = '2')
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


def _grbs_rows_for_kods(conn, data_sreza: str, kods: List[str]) -> List[Any]:
    if not kods:
        return []
    ph = ",".join(["?"] * len(kods))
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
        WHERE k.data_sreza = ? AND k.kod_vedomstva IN ({ph})
        GROUP BY k.id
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
           WHERE data_sreza=? AND kod_vedomstva=? AND vid_rashoda=?
             AND kod_meropriyatiya=? AND kod_istochnika=?
           LIMIT 1""",
        (data_sreza, kod_ved, vid_r, kod_mer, kod_ist),
    ).fetchone()
    return row["id"] if row else None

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
    where_parts = ["k.data_sreza = ?"]

    if (user_is_level3(user) or user_is_level2(user)) and not user_has_all_access(user):
        if ved_list:
            placeholders = ",".join(["?"] * len(ved_list))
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
        LEFT JOIN values_by_pbs v ON v.kbk_id = k.id AND v.id_uroven_1 = ?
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
    where_parts = ["k.data_sreza = ?"]
    if not user_has_all_access(user) and ved_list:
        placeholders = ",".join(["?"] * len(ved_list))
        where_parts.append(f"k.kod_vedomstva IN ({placeholders})")
        params.extend(ved_list)

    where_sql = " AND ".join(where_parts)
    sum_cols = ", ".join([f"SUM(COALESCE(v.m{i}, 0)) AS sum_m{i}" for i in range(1, 13)])

    sql = f"""
        SELECT
            k.id AS id,
            k.kod_vedomstva, k.vid_rashoda, k.kod_meropriyatiya, k.kod_istochnika,
            k.summa_sbr,
            k.grbs_m1, k.grbs_m2, k.grbs_m3, k.grbs_m4, k.grbs_m5, k.grbs_m6,
            k.grbs_m7, k.grbs_m8, k.grbs_m9, k.grbs_m10, k.grbs_m11, k.grbs_m12,
            {sum_cols},
            COUNT(v.id_uroven_1) AS pbs_count,
            GROUP_CONCAT(v.id_uroven_1) AS pbs_list_concat,
            MAX(v.status) AS max_status
        FROM kbk k
        LEFT JOIN values_by_pbs v ON v.kbk_id = k.id
        WHERE {where_sql}
        GROUP BY k.id
        ORDER BY k.kod_vedomstva, k.vid_rashoda, k.kod_meropriyatiya, k.kod_istochnika
    """
    rows = conn.execute(sql, params).fetchall()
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
        if diff > 0:
            row["sbr_control"] = "ok"
        elif abs(diff) < 1e-6:
            row["sbr_control"] = "equal"
        else:
            row["sbr_control"] = "excess"

        tot_sbr += float(row["summa_sbr"])
        tot_fact += fact_sum
        tot_progn += progn_sum
        result.append(row)

    total_diff = tot_sbr - (tot_fact + tot_progn)
    if total_diff > 0:
        tot_control = "ok"
    elif abs(total_diff) < 1e-6:
        tot_control = "equal"
    else:
        tot_control = "excess"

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
            "SELECT status FROM values_by_pbs WHERE kbk_id=? AND id_uroven_1=?",
            (kbk_id, target_id1),
        ).fetchone()
        cur_status = (existing_status_row["status"] if existing_status_row else "") or ""
        if cur_status == STATUS_APPROVED:
            skipped_approved += 1
            continue

        set_values: Dict[str, float] = {}
        for i in range(1, 13):
            key = f"m{i}"
            if key not in allowed:
                continue
            val = getattr(row, key, None)
            if val is None:
                continue
            set_values[key] = float(val)

        if not set_values:
            skipped_no_allowed += 1
            continue

        if existing_status_row:
            set_sql = ", ".join([f"{k}=?" for k in set_values.keys()])
            conn.execute(
                f"UPDATE values_by_pbs SET {set_sql}, status=?, updated_at=? WHERE kbk_id=? AND id_uroven_1=?",
                list(set_values.values()) + [STATUS_SAVED, now_iso(), kbk_id, target_id1],
            )
        else:
            cols = ["kbk_id", "id_uroven_1"] + list(set_values.keys()) + ["status", "updated_at"]
            placeholders = ",".join(["?"] * len(cols))
            conn.execute(
                f"INSERT INTO values_by_pbs ({','.join(cols)}) VALUES ({placeholders})",
                [kbk_id, target_id1] + list(set_values.values()) + [STATUS_SAVED, now_iso()],
            )
        updated += 1
        touched_pbs.add(target_id1)

    for pid in touched_pbs:
        _set_pbs_status(conn, payload.data_sreza, pid, STATUS_SAVED)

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
           SET status=?, updated_at=?
           WHERE id_uroven_1=? AND COALESCE(status,'') IN (?, ?)
             AND kbk_id IN (SELECT id FROM kbk WHERE data_sreza=?)""",
        (STATUS_EDITED, now_iso(), eff_id, STATUS_SAVED, STATUS_EDITED, payload.data_sreza),
    )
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
        """UPDATE values_by_pbs SET status=?, updated_at=?
           WHERE id_uroven_1=? AND COALESCE(status,'') IN (?, ?)
             AND kbk_id IN (SELECT id FROM kbk WHERE data_sreza=?)""",
        (STATUS_CHECKING, now_iso(), eff_id, STATUS_SAVED, STATUS_EDITED, payload.data_sreza),
    )
    _set_pbs_status(conn, payload.data_sreza, eff_id, STATUS_CHECKING)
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
    where_parts = ["k.data_sreza = ?"]
    if not user_has_all_access(user) and ved_list:
        placeholders = ",".join(["?"] * len(ved_list))
        where_parts.append(f"k.kod_vedomstva IN ({placeholders})")
        params.extend(ved_list)

    where_sql = " AND ".join(where_parts)

    conn2_params: List[Any] = []
    ved_filter_sql = ""
    if not user_has_all_access(user) and ved_list:
        ved_like_parts = []
        for v in ved_list:
            ved_like_parts.append("(',' || REPLACE(COALESCE(u.vedomstva,''),' ','') || ',') LIKE ?")
            conn2_params.append(f"%,{v},%")
        ved_filter_sql = " AND (" + " OR ".join(ved_like_parts) + ")"

    has_fn = "full_name" in db_columns(conn, "users")
    fn_col = "u.full_name" if has_fn else "'' AS full_name"
    users_rows = conn.execute(
        f"""SELECT u.username, {fn_col}, u.vedomstva, u.id_uroven_1, u.roles
            FROM users u
            WHERE (lower(COALESCE(u.roles,'')) LIKE '%level_3%'
                   OR lower(COALESCE(u.roles,'')) LIKE '%3 уровень%'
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
        "SELECT id_uroven_1, status FROM pbs_status WHERE data_sreza=?",
        (data_sreza,),
    ).fetchall()
    status_map: Dict[str, str] = {}
    for sr in status_rows:
        if sr["id_uroven_1"]:
            status_map[sr["id_uroven_1"]] = sr["status"] or STATUS_OPEN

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
    seen_ids: set = set()

    for u in users_rows:
        user_dict = {
            "username": u["username"],
            "vedomstva": u["vedomstva"] or "",
            "id_uroven_1": u["id_uroven_1"] or "",
            "roles": u["roles"] or "",
        }
        pid = _resolve_uid(user_dict)
        if not pid:
            pid = f"user_{u['username']}"
        if pid in seen_ids:
            continue
        seen_ids.add(pid)

        base = groups_map.get(pid)
        pst = status_map.get(pid)
        if pst:
            effective_status = pst
        else:
            effective_status = base["status"] if base else STATUS_OPEN

        result_groups.append({
            "id_uroven_1": pid,
            "username": u["username"],
            "full_name": (u["full_name"] or "") if has_fn else "",
            "vedomstva": u["vedomstva"] or "",
            "status": effective_status,
            "rows": base["rows"] if base else [],
        })

    for gid, g in groups_map.items():
        if gid in seen_ids:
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
        "SELECT id_grbs, status FROM grbs_status WHERE data_sreza=?",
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
    svod_sql = f"""
        SELECT
            k.id AS id,
            k.kod_vedomstva, k.vid_rashoda, k.kod_meropriyatiya, k.kod_istochnika,
            k.summa_sbr,
            k.grbs_m1, k.grbs_m2, k.grbs_m3, k.grbs_m4, k.grbs_m5, k.grbs_m6,
            k.grbs_m7, k.grbs_m8, k.grbs_m9, k.grbs_m10, k.grbs_m11, k.grbs_m12,
            {sum_cols2}
        FROM kbk k
        LEFT JOIN values_by_pbs v ON v.kbk_id = k.id
        WHERE k.data_sreza = ?
        GROUP BY k.id
        ORDER BY k.kod_vedomstva, k.vid_rashoda, k.kod_meropriyatiya, k.kod_istochnika
    """
    svod_rows = conn.execute(svod_sql, (data_sreza,)).fetchall()
    level1_status = _get_level1_status(conn, data_sreza)
    conn.close()

    svod_result = []
    tot_sbr = 0.0
    tot_fact = 0.0
    tot_progn = 0.0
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
        if diff > 0:
            row["sbr_control"] = "ok"
        elif abs(diff) < 1e-6:
            row["sbr_control"] = "equal"
        else:
            row["sbr_control"] = "excess"
        tot_sbr += float(row["summa_sbr"])
        tot_fact += fact_sum
        tot_progn += progn_sum
        svod_result.append(row)

    total_diff = tot_sbr - (tot_fact + tot_progn)
    if total_diff > 0:
        tot_control = "ok"
    elif abs(total_diff) < 1e-6:
        tot_control = "equal"
    else:
        tot_control = "excess"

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

        if not g["ved_list"]:
            updated += 1
            continue

        ph = ",".join(["?"] * len(g["ved_list"]))
        cur_upd = conn.execute(
            f"""UPDATE values_by_pbs SET status=?, updated_at=?
                WHERE COALESCE(status,'') <> ?
                  AND kbk_id IN (
                      SELECT id FROM kbk WHERE data_sreza=? AND kod_vedomstva IN ({ph})
                  )""",
            [STATUS_FORMED_L2, now_iso(), STATUS_APPROVED, payload.data_sreza] + g["ved_list"],
        )
        updated += cur_upd.rowcount or 0

        for ved in g["ved_list"]:
            pbs_rows = conn.execute(
                """SELECT u.username, u.vedomstva, u.id_uroven_1, u.roles
                   FROM users u
                   WHERE (lower(COALESCE(u.roles,'')) LIKE '%level_3%'
                          OR lower(COALESCE(u.roles,'')) LIKE '%3 уровень%'
                          OR lower(COALESCE(u.roles,'')) = '3')
                     AND (',' || REPLACE(COALESCE(u.vedomstva,''),' ','') || ',') LIKE ?""",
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

        if g["ved_list"]:
            ph = ",".join(["?"] * len(g["ved_list"]))
            conn.execute(
                f"""UPDATE values_by_pbs SET status=?, updated_at=?
                    WHERE COALESCE(status,'') <> ?
                      AND kbk_id IN (
                          SELECT id FROM kbk WHERE data_sreza=? AND kod_vedomstva IN ({ph})
                      )""",
                [STATUS_READY, now_iso(), STATUS_APPROVED, payload.data_sreza] + g["ved_list"],
            )

            for ved in g["ved_list"]:
                pbs_rows = conn.execute(
                    """SELECT u.username, u.vedomstva, u.id_uroven_1, u.roles
                       FROM users u
                       WHERE (lower(COALESCE(u.roles,'')) LIKE '%level_3%'
                              OR lower(COALESCE(u.roles,'')) LIKE '%3 уровень%'
                              OR lower(COALESCE(u.roles,'')) = '3')
                         AND (',' || REPLACE(COALESCE(u.vedomstva,''),' ','') || ',') LIKE ?""",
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

        where = ["k.data_sreza = ?"]
        extra: List[Any] = []
        if not is_global:
            if not ved_list:
                conn.close()
                return {"ok": True, "updated": 0}
            ph = ",".join(["?"] * len(ved_list))
            where.append(f"k.kod_vedomstva IN ({ph})")
            extra.extend(ved_list)
        where.append("v.id_uroven_1 = ?")
        extra.append(target_pbs)
        where_sql = " AND ".join(where)
        cur = conn.execute(
            f"""UPDATE values_by_pbs SET status=?, updated_at=?
                WHERE kbk_id IN (
                    SELECT k.id FROM kbk k
                    INNER JOIN values_by_pbs v ON v.kbk_id = k.id
                    WHERE {where_sql} AND COALESCE(v.status,'') <> ?
                )""",
            [STATUS_EDITED, now_iso(), payload.data_sreza] + extra + [STATUS_APPROVED],
        )
        updated = cur.rowcount or 0
        _set_pbs_status(conn, payload.data_sreza, target_pbs, STATUS_EDITED)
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

        if not g["ved_list"]:
            updated += 1
            continue

        ph = ",".join(["?"] * len(g["ved_list"]))
        cur_upd = conn.execute(
            f"""UPDATE values_by_pbs SET status=?, updated_at=?
                WHERE COALESCE(status,'') <> ?
                  AND kbk_id IN (
                      SELECT id FROM kbk WHERE data_sreza=? AND kod_vedomstva IN ({ph})
                  )""",
            [STATUS_EDITED, now_iso(), STATUS_APPROVED, payload.data_sreza] + g["ved_list"],
        )
        updated += cur_upd.rowcount or 0

        for ved in g["ved_list"]:
            pbs_rows = conn.execute(
                """SELECT u.username, u.vedomstva, u.id_uroven_1, u.roles
                   FROM users u
                   WHERE (lower(COALESCE(u.roles,'')) LIKE '%level_3%'
                          OR lower(COALESCE(u.roles,'')) LIKE '%3 уровень%'
                          OR lower(COALESCE(u.roles,'')) = '3')
                     AND (',' || REPLACE(COALESCE(u.vedomstva,''),' ','') || ',') LIKE ?""",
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

            # 1. Статус ГРБС -> На редактировании
            _set_grbs_status(conn, payload.data_sreza, gid, STATUS_EDITED)
            changed_ids.append(gid)
            updated += 1

            # 2. Все ПБС этого ГРБС -> На редактировании
            pids_for_ved: List[str] = []
            for kod_ved in g["ved_list"]:
                pbs_rows = conn.execute(
                    """SELECT u.username, u.vedomstva, u.id_uroven_1, u.roles
                       FROM users u
                       WHERE (lower(COALESCE(u.roles,'')) LIKE '%level_3%'
                              OR lower(COALESCE(u.roles,'')) LIKE '%3 уровень%'
                              OR lower(COALESCE(u.roles,'')) = '3')
                         AND (',' || REPLACE(COALESCE(u.vedomstva,''),' ','') || ',') LIKE ?""",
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

            # 3. values_by_pbs для этих ПБС -> На редактировании (кроме Утверждено)
            if pids_for_ved:
                ph = ",".join(["?"] * len(pids_for_ved))
                conn.execute(
                    f"""UPDATE values_by_pbs SET status=?, updated_at=?
                        WHERE id_uroven_1 IN ({ph})
                          AND COALESCE(status,'') <> ?
                          AND kbk_id IN (SELECT id FROM kbk WHERE data_sreza=?)""",
                    [STATUS_EDITED, now_iso()] + pids_for_ved + [STATUS_APPROVED, payload.data_sreza],
                )

        if not payload.id_grbs:
            _set_level1_status(conn, payload.data_sreza, STATUS_EDITED)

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
        """UPDATE values_by_pbs SET status=?, updated_at=?
           WHERE kbk_id IN (SELECT id FROM kbk WHERE data_sreza=?)""",
        (STATUS_APPROVED, now_iso(), payload.data_sreza),
    )
    conn.execute(
        "UPDATE pbs_status SET status=?, updated_at=? WHERE data_sreza=?",
        (STATUS_APPROVED, now_iso(), payload.data_sreza),
    )
    conn.execute(
        "UPDATE grbs_status SET status=?, updated_at=? WHERE data_sreza=?",
        (STATUS_APPROVED, now_iso(), payload.data_sreza),
    )
    _set_level1_status(conn, payload.data_sreza, STATUS_APPROVED)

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
        """UPDATE values_by_pbs SET status=?, updated_at=?
           WHERE kbk_id IN (SELECT id FROM kbk WHERE data_sreza=?)""",
        (STATUS_FORMED_L1, now_iso(), payload.data_sreza),
    )
    conn.execute(
        "UPDATE pbs_status SET status=?, updated_at=? WHERE data_sreza=?",
        (STATUS_FORMED_L1, now_iso(), payload.data_sreza),
    )
    conn.execute(
        "UPDATE grbs_status SET status=?, updated_at=? WHERE data_sreza=?",
        (STATUS_FORMED_L1, now_iso(), payload.data_sreza),
    )
    _set_level1_status(conn, payload.data_sreza, STATUS_FORMED_L1)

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
    where_parts = ["k.data_sreza = ?"]
    if not user_has_all_access(user) and not user_is_level1(user) and ved_list:
        placeholders = ",".join(["?"] * len(ved_list))
        where_parts.append(f"k.kod_vedomstva IN ({placeholders})")
        params.extend(ved_list)
    where_sql = " AND ".join(where_parts)
    sum_cols = ", ".join([f"SUM(COALESCE(v.m{i}, 0)) AS sum_m{i}" for i in range(1, 13)])

    sql = f"""
        SELECT
            k.id AS id,
            k.kod_vedomstva, k.vid_rashoda, k.kod_meropriyatiya, k.kod_istochnika,
            k.summa_sbr,
            k.grbs_m1, k.grbs_m2, k.grbs_m3, k.grbs_m4, k.grbs_m5, k.grbs_m6,
            k.grbs_m7, k.grbs_m8, k.grbs_m9, k.grbs_m10, k.grbs_m11, k.grbs_m12,
            {sum_cols}
        FROM kbk k
        LEFT JOIN values_by_pbs v ON v.kbk_id = k.id
        WHERE {where_sql}
        GROUP BY k.id
        ORDER BY k.kod_vedomstva, k.vid_rashoda, k.kod_meropriyatiya, k.kod_istochnika
    """
    rows = conn.execute(sql, params).fetchall()
    conn.close()

    if form == "short":
        return _export_svod_short(rows, data_sreza, month, year)
    return _export_svod_full(rows, data_sreza, month, year)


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

            # 1. Итог по ведомству (сумма по всем источникам)
            ved_sbr = 0.0
            ved_months = [0.0] * 12
            for kod_ist, ist_rows in ist_map.items():
                for r in ist_rows:
                    ved_sbr += float(r["summa_sbr"]) if r["summa_sbr"] is not None else 0.0
                    for k in range(1, 13):
                        v = r[f"grbs_m{k}"] if k <= month else r[f"sum_m{k}"]
                        ved_months[k - 1] += float(v) if v is not None else 0.0

            # Строка итога: только код ведомства, источник пустой, жирным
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

            # 2. Итоги по каждому коду (источнику) внутри ведомства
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
# POST /api/admin/upload_primary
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
            "DELETE FROM values_by_pbs WHERE kbk_id IN (SELECT id FROM kbk WHERE data_sreza=?)",
            (data_sreza,),
        )
        conn.execute("DELETE FROM kbk WHERE data_sreza=?", (data_sreza,))
        conn.execute("DELETE FROM pbs_status WHERE data_sreza=?", (data_sreza,))
        conn.execute("DELETE FROM grbs_status WHERE data_sreza=?", (data_sreza,))
        conn.execute("DELETE FROM level1_status WHERE data_sreza=?", (data_sreza,))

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

            cols = ["data_sreza", "kod_vedomstva", "vid_rashoda", "kod_meropriyatiya",
                    "kod_istochnika", "summa_sbr"] + [f"grbs_m{i}" for i in range(1, 13)]
            placeholders = ",".join(["?"] * len(cols))
            values = [data_sreza, kod_ved, vid_r, kod_mer, kod_ist, sbr] + [mvals[f"m{i}"] for i in range(1, 13)]
            conn.execute(f"INSERT INTO kbk ({','.join(cols)}) VALUES ({placeholders})", values)
            inserted += 1

        conn.execute(
            "INSERT OR REPLACE INTO loaded_sreza(data_sreza, loaded_at) VALUES (?,?)",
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
            "DELETE FROM values_by_pbs WHERE kbk_id IN (SELECT id FROM kbk WHERE data_sreza=?)",
            (data_sreza,),
        )
        cur_pbs = conn.execute("DELETE FROM pbs_status WHERE data_sreza=?", (data_sreza,))
        cur_grbs = conn.execute("DELETE FROM grbs_status WHERE data_sreza=?", (data_sreza,))
        cur_l1 = conn.execute("DELETE FROM level1_status WHERE data_sreza=?", (data_sreza,))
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
            "DELETE FROM values_by_pbs WHERE kbk_id IN (SELECT id FROM kbk WHERE data_sreza=?)",
            (data_sreza,),
        )
        cur_kbk = conn.execute("DELETE FROM kbk WHERE data_sreza=?", (data_sreza,))
        cur_pbs = conn.execute("DELETE FROM pbs_status WHERE data_sreza=?", (data_sreza,))
        cur_grbs = conn.execute("DELETE FROM grbs_status WHERE data_sreza=?", (data_sreza,))
        cur_l1 = conn.execute("DELETE FROM level1_status WHERE data_sreza=?", (data_sreza,))
        cur_loaded = conn.execute("DELETE FROM loaded_sreza WHERE data_sreza=?", (data_sreza,))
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
# POST /api/admin/delete_period — полное удаление периода (загрузка + прогноз)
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
            "DELETE FROM values_by_pbs WHERE kbk_id IN (SELECT id FROM kbk WHERE data_sreza=?)",
            (data_sreza,),
        )
        cur_kbk = conn.execute("DELETE FROM kbk WHERE data_sreza=?", (data_sreza,))
        cur_pbs = conn.execute("DELETE FROM pbs_status WHERE data_sreza=?", (data_sreza,))
        cur_grbs = conn.execute("DELETE FROM grbs_status WHERE data_sreza=?", (data_sreza,))
        cur_l1 = conn.execute("DELETE FROM level1_status WHERE data_sreza=?", (data_sreza,))
        cur_loaded = conn.execute("DELETE FROM loaded_sreza WHERE data_sreza=?", (data_sreza,))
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
    if has_full_name:
        rows = conn.execute(
            """SELECT username, full_name, vedomstva, roles, id_uroven_1, last_period
               FROM users ORDER BY username"""
        ).fetchall()
    else:
        rows = conn.execute(
            """SELECT username, '' AS full_name, vedomstva, roles, id_uroven_1, last_period
               FROM users ORDER BY username"""
        ).fetchall()
    conn.close()

    result = []
    for r in rows:
        result.append({
            "username": r["username"],
            "full_name": r["full_name"] or "",
            "vedomstva": r["vedomstva"] or "",
            "roles": r["roles"] or "",
            "id_uroven_1": r["id_uroven_1"] or "",
            "last_period": r["last_period"] or "",
            "password_masked": "********",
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
        "SELECT 1 FROM users WHERE username = ?", (username,)
    ).fetchone()
    if exists:
        conn.close()
        raise HTTPException(status_code=400, detail=f"Пользователь '{username}' уже существует")

    has_fn = "full_name" in db_columns(conn, "users")
    if has_fn:
        conn.execute(
            """INSERT INTO users(username, password, full_name, vedomstva, roles, id_uroven_1)
               VALUES (?,?,?,?,?,?)""",
            (username, password, full_name, vedomstva, roles_str, id1),
        )
    else:
        conn.execute(
            """INSERT INTO users(username, password, vedomstva, roles, id_uroven_1)
               VALUES (?,?,?,?,?)""",
            (username, password, vedomstva, roles_str, id1),
        )
    conn.commit()
    conn.close()
    return {"ok": True, "username": username, "roles": roles_str}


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
        "SELECT 1 FROM users WHERE username = ?", (target,)
    ).fetchone()
    if not exists:
        conn.close()
        raise HTTPException(status_code=404, detail=f"Пользователь '{target}' не найден")

    conn.execute("DELETE FROM users WHERE username = ?", (target,))
    conn.commit()
    conn.close()
    return {"ok": True, "username": target}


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
        "SELECT 1 FROM users WHERE username = ?", (target,)
    ).fetchone()
    if not exists:
        conn.close()
        raise HTTPException(status_code=404, detail=f"Пользователь '{target}' не найден")

    conn.execute(
        "UPDATE users SET password = ? WHERE username = ?",
        (new_pwd, target),
    )
    conn.commit()
    conn.close()
    return {"ok": True, "username": target}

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
  header { background:#6c5ce7; color:#fff; padding:12px 20px; display:flex; align-items:center; justify-content:space-between; position:sticky; top:0; z-index:50; }
  header h1 { font-size:16px; margin:0; }
  header .user-info { font-size:13px; opacity:.95; }
  header button { background:rgba(255,255,255,.2); color:#fff; border:none; padding:7px 12px; border-radius:6px; cursor:pointer; font-size:12px; margin-left:10px; }
  header button:hover { background:rgba(255,255,255,.3); }
  .toolbar { background:#fff; padding:12px 20px; display:flex; flex-wrap:wrap; gap:12px; align-items:center; border-bottom:1px solid #e6e9ec; position:sticky; top:49px; z-index:40; }
  .toolbar label { font-size:12px; color:#636e72; }
  .toolbar select { padding:6px 10px; border:1px solid #dfe6e9; border-radius:6px; font-size:13px; }
  .toolbar .preview { font-size:12px; color:#6c5ce7; font-weight:600; }
  .mode-switch { background:#fff; padding:12px 20px; display:flex; gap:10px; align-items:center; border-bottom:1px solid #e6e9ec; position:sticky; top:105px; z-index:35; flex-wrap:wrap; }
  .mode-switch-label { font-size:13px; color:#636e72; font-weight:600; margin-right:6px; }
  .mode-btn { padding:9px 16px; border:2px solid #dfe6e9; background:#fff; border-radius:8px; cursor:pointer; font-size:13px; font-weight:600; color:#636e72; transition:all .15s; }
  .mode-btn:hover { border-color:#a29bfe; color:#6c5ce7; }
  .mode-btn.active { background:#6c5ce7; border-color:#6c5ce7; color:#fff; }
  .mode-placeholder { background:#fff; border-radius:10px; padding:40px 20px; text-align:center; box-shadow:0 2px 8px rgba(0,0,0,.05); }
  .mode-placeholder h3 { font-size:16px; color:#2d3436; margin:0 0 8px; }
  .mode-placeholder p { font-size:13px; color:#b2bec3; margin:0; }
  .tabs { display:flex; gap:0; background:#fff; padding:0 20px; border-bottom:1px solid #e6e9ec; position:sticky; top:165px; z-index:30; }
  .tab { padding:12px 18px; cursor:pointer; font-size:13px; color:#636e72; border-bottom:3px solid transparent; }
  .tab.active { color:#6c5ce7; border-bottom-color:#6c5ce7; font-weight:600; }
  .content { padding:20px; }
  .panel { background:#fff; border-radius:10px; padding:16px; box-shadow:0 2px 8px rgba(0,0,0,.05); margin-bottom:20px; }
  .panel h3 { margin:0 0 12px; font-size:14px; color:#2d3436; }
  .panel-head { display:flex; align-items:center; justify-content:space-between; gap:10px; margin-bottom:12px; }
  .panel-head h3 { margin:0; }
  .panel-title-org { font-size:13px; color:#6c5ce7; font-weight:600; }
  .table-wrap { max-height: 65vh; overflow: auto; -webkit-overflow-scrolling: touch; }
  table.data { min-width: 900px; } /* чтобы колонки не схлопывались */
  table.data th, table.data td { padding:6px 8px; border-bottom:1px solid #f0f2f5; text-align:center; white-space:nowrap; }
  table.data thead th { background:#f8f9fb; color:#636e72; font-weight:600; position:sticky; top:0; z-index:5; }
  table.data td.left { text-align:left; }
  table.data td.num { text-align:right; }
  table.data tr:hover td { background:#fafbff; }
  td.locked { color:#b2bec3; }
  input.cell { width:90px; padding:4px 6px; border:1px solid #dfe6e9; border-radius:4px; font-size:12px; text-align:right; }
  input.cell:focus { border-color:#6c5ce7; outline:none; }
  input.cell:disabled { background:#f8f9fb; color:#b2bec3; cursor:not-allowed; }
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
  .search-block { display:flex; gap:8px; align-items:center; flex-wrap:wrap; padding:10px 12px; background:#f8f9fb; border-radius:8px; margin-bottom:12px; }
  .search-label { font-size:12px; color:#636e72; font-weight:600; margin-right:4px; }
  .search-input { padding:6px 10px; border:1px solid #dfe6e9; border-radius:6px; font-size:12px; width:150px; outline:none; }
  .search-input:focus { border-color:#6c5ce7; }
  .search-hint { font-size:12px; color:#6c5ce7; margin-left:4px; }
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
    input.cell { width: 110px; font-size: 16px; padding: 6px 8px; }

    .dropdown-menu { min-width: 160px; }
  }

  @media (max-width: 480px) {
    .mode-btn { flex: 1 1 100%; }
    .totals-block > div { flex: 1 1 100%; }
    .search-input { flex: 1 1 100%; }
    .table-wrap { max-height: 60vh; }
    .credit { position: static; margin-top: 16px; text-align: center; }
  }
</style>
</head>
<body>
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
    <option value="2024">2024</option>
    <option value="2025">2025</option>
    <option value="2026">2026</option>
    <option value="2027">2027</option>
  </select>
  <span class="preview" id="srezPreview"></span>
  <button class="btn btn-secondary" onclick="reloadCurrent()">Обновить</button>
</div>

<div class="mode-switch" id="modeSwitch">
  <label class="mode-switch-label">Режим:</label>
  <button class="mode-btn active" data-mode="forecast" onclick="switchWorkMode('forecast')">Прогноз кассового плана по расходам</button>
  <button class="mode-btn" data-mode="estimate" onclick="switchWorkMode('estimate')">Оценка исполнения по расходам</button>
</div>

<div class="tabs" id="tabs"></div>

<div class="content">
  <div id="panel-mode-forecast">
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
      </div>
      <div class="msg" id="msgL3"></div>
      <div class="search-block" id="searchBlockL3">
        <label class="search-label">Поиск по КБК:</label>
        <input class="search-input" id="fltVedL3"  type="text" placeholder="Код ведомства" oninput="applyL3Filter()">
        <input class="search-input" id="fltVrL3"   type="text" placeholder="ВР" oninput="applyL3Filter()">
        <input class="search-input" id="fltMerL3"  type="text" placeholder="Мероприятие" oninput="applyL3Filter()">
        <input class="search-input" id="fltIstL3"  type="text" placeholder="Источник" oninput="applyL3Filter()">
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
        <h3>Свод ГРБС</h3>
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
        <input class="search-input" id="fltVed"  type="text" placeholder="Код ведомства" oninput="applyL2Filter()">
        <input class="search-input" id="fltVr"   type="text" placeholder="ВР" oninput="applyL2Filter()">
        <input class="search-input" id="fltMer"  type="text" placeholder="Мероприятие" oninput="applyL2Filter()">
        <input class="search-input" id="fltIst"  type="text" placeholder="Источник" oninput="applyL2Filter()">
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
        <h3>Свод ГРБС</h3>
        <span id="level1StatusBadge"></span>
        <div class="dropdown" id="printDropdownL1">
          <button class="btn btn-primary" onclick="togglePrintMenu(event, 'printMenuL1')">Печать ▾</button>
          <div class="dropdown-menu" id="printMenuL1">
            <button onclick="printSvod('full')">По КБК</button>
            <button onclick="printSvod('short')">Сокращённая</button>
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
        <input class="search-input" id="fltVedL1"  type="text" placeholder="Код ведомства" oninput="applyL1Filter()">
        <input class="search-input" id="fltVrL1"   type="text" placeholder="ВР" oninput="applyL1Filter()">
        <input class="search-input" id="fltMerL1"  type="text" placeholder="Мероприятие" oninput="applyL1Filter()">
        <input class="search-input" id="fltIstL1"  type="text" placeholder="Источник" oninput="applyL1Filter()">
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

    <div id="panel-admin" class="hidden">
    <div class="panel admin-panel">
      <h3>Загрузка первичных данных (только админ)</h3>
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
          <option value="2024">2024</option>
          <option value="2025">2025</option>
          <option value="2026">2026</option>
          <option value="2027">2027</option>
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
  </div><!-- /panel-mode-forecast -->

  <div id="panel-mode-estimate" class="hidden">
    <div class="mode-placeholder">
      <h3>Оценка исполнения по расходам</h3>
      <p>Раздел в разработке</p>
    </div>
  </div>
</div>

<div class="credit">
  Разработчик: Иванов Артем Александрович<br>
  для Министерства финансов Мурманской области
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
let LOCKED_MONTHS = [];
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
    return;
  }
  inp.dataset.raw = String(parsed);
  inp.value = fmtInputDisplay(parsed);
}

function renderCellHtml(row, i) {
  const key = "m" + i;
  const isLocked = LOCKED_MONTHS.includes(key);
  const val = row[key];
  if (isLocked) {
    if (val === null || val === undefined || val === "") return `<td class="locked">—</td>`;
    return `<td class="num locked">${fmtNum(val)}</td>`;
  }
  const editable = isRowEditable(row.status);
  if (!editable) {
    if (val === null || val === undefined || val === "") return `<td class="locked">—</td>`;
    return `<td class="num">${fmtNum(val)}</td>`;
  }
  const display = fmtInputDisplay(val);
  return `<td><input class="cell" type="text" inputmode="decimal"
    data-kbk-id="${row.id || row.kbk_id}" data-month="${key}"
    data-raw="${val === null || val === undefined ? "" : val}"
    value="${display}"
    onfocus="onCellFocus(this)"
    onblur="onCellBlur(this)"></td>`;
}

function switchMode(mode) {
  CURRENT_MODE = mode;
  el("panel-l3").classList.toggle("hidden", mode !== "l3");
  el("panel-l2").classList.toggle("hidden", mode !== "l2");
  el("panel-l1").classList.toggle("hidden", mode !== "l1");
  el("panel-admin").classList.toggle("hidden", mode !== "admin");
  el("panel-users").classList.toggle("hidden", mode !== "users");
  document.querySelectorAll(".tab").forEach(t => t.classList.toggle("active", t.dataset.mode === mode));
  if (mode === "l3") loadRows3();
  else if (mode === "l2") { loadRows2(); loadPbsGroups(); }
  else if (mode === "l1") loadLevel1();
  else if (mode === "users") loadUsers();
  else if (mode === "admin") loadSiteMessage();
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
  if (CURRENT_USER.is_l3) tabs.push({mode:"l3", label:"Ввод прогноза"});
  if (CURRENT_USER.is_l2 || CURRENT_USER.all_access) tabs.push({mode:"l2", label:"Свод ГРБС"});
  if (CURRENT_USER.is_l1 || CURRENT_USER.all_access) tabs.push({mode:"l1", label:"Свод ГРБС"});
  if (CURRENT_USER.is_admin) tabs.push({mode:"admin", label:"Админ-панель"});
  if (CURRENT_USER.is_admin) tabs.push({mode:"users", label:"Пользователи"});
  el("tabs").innerHTML = tabs.map(t =>
    `<div class="tab" data-mode="${t.mode}" onclick="switchMode('${t.mode}')">${t.label}</div>`
  ).join("");
  if (tabs.length) switchMode(CURRENT_USER.default_mode);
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
}

// ============ 3 УРОВЕНЬ ============
let L3_FILTER = { ved: "", vr: "", mer: "", ist: "" };

function _rowMatchesFilterL3(row) {
  const f = L3_FILTER;
  if (f.ved && _normFilterValue(row.kod_vedomstva)     !== _normFilterValue(f.ved)) return false;
  if (f.vr  && _normFilterValue(row.vid_rashoda)       !== _normFilterValue(f.vr))  return false;
  if (f.mer && _normFilterValue(row.kod_meropriyatiya) !== _normFilterValue(f.mer)) return false;
  if (f.ist && _normFilterValue(row.kod_istochnika)    !== _normFilterValue(f.ist)) return false;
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
  };
  renderTableL3();
  const hint = el("fltHintL3");
  if (hint) hint.textContent = _filterActiveL3() ? "Фильтр активен" : "";
}

function clearL3Filter() {
  ["fltVedL3", "fltVrL3", "fltMerL3", "fltIstL3"].forEach(id => { const i = el(id); if (i) i.value = ""; });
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
}

function renderTableL3() {
  const thead = el("tableL3").querySelector("thead");
  const tbody = el("tableL3").querySelector("tbody");
  const cols = ["Ведомство","ВР","Мероприятие","Источник","СБР", ...MONTH_NAMES, "Нераспр. остаток", "Статус"];
  thead.innerHTML = "<tr>" + cols.map(c => `<th>${c}</th>`).join("") + "</tr>";
  const rowsToRender = _filterActiveL3() ? L3_ROWS.filter(_rowMatchesFilterL3) : L3_ROWS;
  let html = "";
  for (const row of rowsToRender) {
    html += "<tr>";
    html += `<td class="left">${escapeHtml(row.kod_vedomstva)}</td>`;
    html += `<td>${escapeHtml(row.vid_rashoda)}</td>`;
    html += `<td>${escapeHtml(row.kod_meropriyatiya)}</td>`;
    html += `<td>${escapeHtml(row.kod_istochnika)}</td>`;
    html += `<td class="num">${fmtNum(row.summa_sbr)}</td>`;
    for (let i = 1; i <= 12; i++) html += renderCellHtml(row, i);
    html += `<td class="num">${fmtNum(row.ostatok)}</td>`;
    html += `<td>${statusBadge(row.status)}</td>`;
    html += "</tr>";
  }
  tbody.innerHTML = html || `<tr><td colspan="21" style="text-align:center;color:#b2bec3;">Нет данных</td></tr>`;
}

async function saveForecasts3() {
  const data_sreza = getCurrentDataSreza();
  if (!data_sreza) return;
  const msg = el("msgL3");
  msg.textContent = "Сохранение..."; msg.className = "msg";
  const byKbk = {};
  document.querySelectorAll("#tableL3 input.cell").forEach(inp => {
    const kbkId = inp.dataset.kbkId;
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
      const v = (byKbk[row.id] && byKbk[row.id][key] !== undefined) ? byKbk[row.id][key] : null;
      if (v !== null) payloadRow[key] = v;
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

// ============ 2 УРОВЕНЬ ============
let L2_FILTER = { ved: "", vr: "", mer: "", ist: "" };

function _normFilterValue(s) {
  return String(s || "").trim().toLowerCase();
}

function _rowMatchesFilter(row) {
  const f = L2_FILTER;
  if (f.ved && _normFilterValue(row.kod_vedomstva)      !== _normFilterValue(f.ved)) return false;
  if (f.vr  && _normFilterValue(row.vid_rashoda)        !== _normFilterValue(f.vr))  return false;
  if (f.mer && _normFilterValue(row.kod_meropriyatiya)  !== _normFilterValue(f.mer)) return false;
  if (f.ist && _normFilterValue(row.kod_istochnika)     !== _normFilterValue(f.ist)) return false;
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
  };
  renderTableL2(L2_TOTALS_LAST);
  renderPbsGroups();
  const hint = el("fltHintL2");
  if (hint) hint.textContent = _filterActive() ? "Фильтр активен" : "";
}

function clearL2Filter() {
  ["fltVed", "fltVr", "fltMer", "fltIst"].forEach(id => { const i = el(id); if (i) i.value = ""; });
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
  const cols = ["Ведомство","ВР","Мероприятие","Источник","Статус","СБР", ...MONTH_NAMES, "Контроль СБР", "Остаток"];
  thead.innerHTML = "<tr>" + cols.map(c => `<th>${c}</th>`).join("") + "</tr>";
  const rowsToRender = _filterActive() ? L2_ROWS.filter(_rowMatchesFilter) : L2_ROWS;
  let html = "";
  for (const row of rowsToRender) {
    html += "<tr>";
    html += `<td class="left">${escapeHtml(row.kod_vedomstva)}</td>`;
    html += `<td>${escapeHtml(row.vid_rashoda)}</td>`;
    html += `<td>${escapeHtml(row.kod_meropriyatiya)}</td>`;
    html += `<td>${escapeHtml(row.kod_istochnika)}</td>`;
    html += `<td>${statusBadge(row.status)}</td>`;
    html += `<td class="num">${fmtNum(row.summa_sbr)}</td>`;
    for (let i = 1; i <= 12; i++) {
      const key = "m" + i;
      const isLocked = LOCKED_MONTHS.includes(key);
      const v = row[key];
      if (isLocked) {
        html += `<td class="num locked">${v === null || v === undefined ? "—" : fmtNum(v)}</td>`;
      } else {
        html += `<td class="num">${fmtNum(v)}</td>`;
      }
    }
    html += `<td>${sbrControlBadge(row.sbr_control)}</td>`;
    html += `<td class="num">${fmtNum(row.ostatok)}</td>`;
    html += "</tr>";
  }
  tbody.innerHTML = html || `<tr><td colspan="21" style="text-align:center;color:#b2bec3;">Нет данных</td></tr>`;
  if (totals) {
    el("totalsL2").innerHTML = `
      <div>СБР: <b>${fmtNum(totals.sbr)}</b></div>
      <div>Факт: <b>${fmtNum(totals.fact)}</b></div>
      <div>Прогноз: <b>${fmtNum(totals.progn)}</b></div>
      <div>Остаток: <b>${fmtNum(totals.ostatok)}</b> ${sbrControlBadge(totals.control)}</div>
    `;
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
  if (f.ved && _normFilterValue(row.kod_vedomstva)     !== _normFilterValue(f.ved)) return false;
  if (f.vr  && _normFilterValue(row.vid_rashoda)       !== _normFilterValue(f.vr))  return false;
  if (f.mer && _normFilterValue(row.kod_meropriyatiya) !== _normFilterValue(f.mer)) return false;
  if (f.ist && _normFilterValue(row.kod_istochnika)    !== _normFilterValue(f.ist)) return false;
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
  };
  renderTableL1();
  renderGrbsGroups();
  const hint = el("fltHintL1");
  if (hint) hint.textContent = _filterActiveL1() ? "Фильтр активен" : "";
}

function clearL1Filter() {
  ["fltVedL1", "fltVrL1", "fltMerL1", "fltIstL1"].forEach(id => { const i = el(id); if (i) i.value = ""; });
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
    L1_GROUPS = data.groups || [];
    L1_SVOD_ROWS = data.svod_rows || [];
    L1_TOTALS = data.totals || null;
    L1_STATUS = data.level1_status || STATUS_OPEN;
    renderTableL1();
    renderGrbsGroups();
    updateL1Buttons();
  } catch(e) { el("msgL1").textContent = "Сетевая ошибка"; }
}

function renderTableL1() {
  const thead = el("tableL1").querySelector("thead");
  const tbody = el("tableL1").querySelector("tbody");
  const cols = ["Ведомство","ВР","Мероприятие","Источник","СБР", ...MONTH_NAMES, "Контроль СБР", "Остаток"];
  thead.innerHTML = "<tr>" + cols.map(c => `<th>${c}</th>`).join("") + "</tr>";
  const rowsToRender = _filterActiveL1() ? L1_SVOD_ROWS.filter(_rowMatchesFilterL1) : L1_SVOD_ROWS;
  let html = "";
  for (const row of rowsToRender) {
    html += "<tr>";
    html += `<td class="left">${escapeHtml(row.kod_vedomstva)}</td>`;
    html += `<td>${escapeHtml(row.vid_rashoda)}</td>`;
    html += `<td>${escapeHtml(row.kod_meropriyatiya)}</td>`;
    html += `<td>${escapeHtml(row.kod_istochnika)}</td>`;
    html += `<td class="num">${fmtNum(row.summa_sbr)}</td>`;
    for (let i = 1; i <= 12; i++) {
      const key = "m" + i;
      const isLocked = LOCKED_MONTHS.includes(key);
      const v = row[key];
      if (isLocked) {
        html += `<td class="num locked">${v === null || v === undefined ? "—" : fmtNum(v)}</td>`;
      } else {
        html += `<td class="num">${fmtNum(v)}</td>`;
      }
    }
    html += `<td>${sbrControlBadge(row.sbr_control)}</td>`;
    html += `<td class="num">${fmtNum(row.ostatok)}</td>`;
    html += "</tr>";
  }
  tbody.innerHTML = html || `<tr><td colspan="20" style="text-align:center;color:#b2bec3;">Нет данных</td></tr>`;
  if (L1_TOTALS) {
    el("totalsL1").innerHTML = `
      <div>СБР: <b>${fmtNum(L1_TOTALS.sbr)}</b></div>
      <div>Факт: <b>${fmtNum(L1_TOTALS.fact)}</b></div>
      <div>Прогноз: <b>${fmtNum(L1_TOTALS.progn)}</b></div>
      <div>Остаток: <b>${fmtNum(L1_TOTALS.ostatok)}</b> ${sbrControlBadge(L1_TOTALS.control)}</div>
    `;
  }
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
  const roles = collectNewUserRoles();

  if (!username) { msg.textContent = "Логин обязателен"; msg.className = "msg err"; return; }
  if (!password) { msg.textContent = "Пароль обязателен"; msg.className = "msg err"; return; }
  if (!roles.length) { msg.textContent = "Выберите хотя бы одну роль"; msg.className = "msg err"; return; }

  try {
    const r = await fetch("/api/admin/users", {
      method: "POST",
      headers: {"Content-Type": "application/json"},
      body: JSON.stringify({username, password, full_name, vedomstva, id_uroven_1: id1, roles})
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
    document.querySelectorAll("#nuRoles input[type=checkbox]").forEach(b => b.checked = false);
    loadUsers();
  } catch(e) { msg.textContent = "Сетевая ошибка"; msg.className = "msg err"; }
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
    const users = data.users || [];
    if (!users.length) {
      tbody.innerHTML = `<tr><td colspan="6" style="text-align:center;color:#b2bec3;">Нет пользователей</td></tr>`;
      return;
    }
    let html = "";
    for (const u of users) {
      const isSelf = (u.username === CURRENT_USER.username);
      html += "<tr>";
      html += `<td class="left">${escapeHtml(u.username)}${isSelf ? ' <span style="color:#6c5ce7;font-size:11px;">(вы)</span>' : ''}</td>`;
      html += `<td class="left">${escapeHtml(u.full_name || "—")}</td>`;
      html += `<td class="left">${escapeHtml(u.roles || "—")}</td>`;
      html += `<td class="left">${escapeHtml(u.id_uroven_1 || "—")}</td>`;
      html += `<td class="left">${escapeHtml(u.vedomstva || "—")}</td>`;
      html += `<td>`;
      html += `<button class="btn btn-secondary btn-small" onclick="changePassword('${escapeHtml(u.username)}')">Сменить пароль</button> `;
      if (!isSelf) {
        html += `<button class="btn btn-danger btn-small" onclick="deleteUser('${escapeHtml(u.username)}')">Удалить</button>`;
      }
      html += `</td>`;
      html += "</tr>";
    }
    tbody.innerHTML = html;
  } catch(e) {
    tbody.innerHTML = `<tr><td colspan="6" style="color:#d63031;">Сетевая ошибка</td></tr>`;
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

async function logout() {
  try { await fetch("/api/auth/logout", {method:"POST"}); } catch(e) {}
  window.location.href = "/login";
}

document.addEventListener("click", (e) => {
  if (!e.target.closest(".dropdown")) {
    document.querySelectorAll(".dropdown-menu.show").forEach(m => m.classList.remove("show"));
  }
});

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
});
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
# ROOT
# =========================
@app.get("/")
def root(request: Request):
    user = get_current_user(request)
    if user:
        return RedirectResponse(url="/lk")
    return RedirectResponse(url="/login")