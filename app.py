import datetime
import io
import json
import os
import re
import secrets
import sqlite3
import tempfile
import time
import unicodedata
from calendar import monthrange
from collections import Counter, OrderedDict
from copy import copy
from functools import cache
from hashlib import sha256
from math import ceil
from pathlib import Path
from shutil import copyfileobj
from uuid import uuid4
from zipfile import ZIP_DEFLATED, ZIP_STORED, BadZipFile, ZipFile
from zoneinfo import ZoneInfo

import click
import openpyxl
from lxml import etree
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
from openpyxl.utils.units import pixels_to_EMU, pixels_to_points
from openpyxl.worksheet.hyperlink import Hyperlink
from flask import (
    Flask, abort, flash, g, get_flashed_messages, redirect, render_template_string,
    request, send_file, session, url_for,
)
from itsdangerous import BadSignature, URLSafeTimedSerializer
from PIL import Image, ImageOps
from werkzeug.middleware.proxy_fix import ProxyFix
from werkzeug.security import check_password_hash, generate_password_hash

from drive_store import Database, StorageUnavailable
from excel_import import (
    CUSTOMER_TYPE_OPTIONS, MAX_FILE_BYTES, ExcelImportError, customer_type_matches, label_key, parse_excel,
)
from kpi_report import KpiTemplateError, WorkEntry, write_kpi_presentation

ROOT = Path(__file__).resolve().parent
PRODUCTION = os.environ.get("TDL_PRODUCTION") == "1"
SECRET = os.environ.get("TDL_SECRET_KEY")
if PRODUCTION and (not SECRET or len(SECRET) < 32):
    raise RuntimeError("Set TDL_SECRET_KEY to a random secret of at least 32 characters.")

app = Flask(__name__)
app.config.update(
    SECRET_KEY=SECRET or secrets.token_hex(32),
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=PRODUCTION,
    MAX_CONTENT_LENGTH=512 * 1024,
    PERMANENT_SESSION_LIFETIME=datetime.timedelta(hours=12),
)
if PRODUCTION and os.environ.get("TDL_TRUST_SSL_PROXY") == "1":
    app.wsgi_app = ProxyFix(app.wsgi_app, x_for=1, x_proto=1)
if os.environ.get("TDL_ALLOWED_HOST"):
    app.config["TRUSTED_HOSTS"] = [os.environ["TDL_ALLOWED_HOST"]]

DATA_DIR = (
    Path(os.environ["TDL_DATA_DIR"]) if "TDL_DATA_DIR" in os.environ
    else Path(tempfile.mkdtemp(prefix="tdl-")) if PRODUCTION else ROOT
)
store = Database.from_environment(DATA_DIR / "rd.sqlite", PRODUCTION)
db = store.transaction
FIELDS = [
    "專案類別", "負責人員", "業務", "客戶名稱", "客戶狀態", "客戶類型",
    "專案名稱", "專案內容", "進度說明", "執行狀態", "工程", "工程負責",
    "開案日期", "更新日期", "預計結案日期", "下階段追蹤日期", "圖", "備註",
]
REMOVED_FIELDS = {
    "市場", "統計專案數", "客戶編號", "專案編號", "產品料號", "Item", "研發或PM", "研發或 PM"
}
OPENING_DATE = "開案日期"
FOLLOW_UP_DATE = "下階段追蹤日期"
TAIPEI = ZoneInfo("Asia/Taipei")
EDIT_FIELDS = [field for field in FIELDS if field != "圖"]
EXCEL_FIELDS = [field for field in EDIT_FIELDS if field != "負責人員"]
RICH_FIELDS = ("專案內容", "進度說明")


def normalize_sales_name(name):
    if isinstance(name, str) and unicodedata.normalize("NFKC", name).strip().casefold() in ("eddie", "edison"):
        return "Edison"
    return name


SALES = tuple(dict.fromkeys(
    normalize_sales_name(name.strip()) for name in os.environ.get("TDL_SALES", "").split(",") if name.strip()
))
if PRODUCTION and not SALES:
    raise RuntimeError("Set TDL_SALES to the comma-separated sales roster.")
DROPDOWNS = {
    "專案類別": ("FAE", "研發", "PM", "FAE/客訴"),
    "業務": SALES,
    "客戶狀態": ("未導入", "已導入", "送樣中", "已量產"),
    "客戶類型": CUSTOMER_TYPE_OPTIONS,
    "執行狀態": ("已完成", "未完成", "暫停開發"),
    "工程": ("蘇州廠", "東莞廠", "台北廠"),
}
MIB = 1024 ** 2
REPORT_UPLOAD_LIMIT = 50 * MIB
ATTACHMENT_LIMITS = {"image": (10, 8 * MIB), "file": (10, 20 * MIB)}
IMAGE_TYPES = {
    "JPEG": ("image/jpeg", ".jpg"), "PNG": ("image/png", ".png"),
    "WEBP": ("image/webp", ".webp"), "GIF": ("image/gif", ".gif"),
}
IMAGE_EXTENSIONS = frozenset((".jpg", ".jpeg", ".png", ".webp", ".gif"))
DOCUMENT_TYPES = {
    ".pdf": ("application/pdf", None),
    ".doc": ("application/msword", None),
    ".docx": ("application/vnd.openxmlformats-officedocument.wordprocessingml.document", "word/document.xml"),
    ".xls": ("application/vnd.ms-excel", None),
    ".xlsx": ("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "xl/workbook.xml"),
    ".xlsm": ("application/vnd.ms-excel.sheet.macroEnabled.12", "xl/workbook.xml"),
    ".ppt": ("application/vnd.ms-powerpoint", None),
    ".pptx": ("application/vnd.openxmlformats-officedocument.presentationml.presentation", "ppt/presentation.xml"),
}
OLE_SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
EXCEL_PREVIEWS = OrderedDict()
EXCEL_PREVIEW_AGE = 15 * 60
EXCEL_PREVIEW_COUNT = 8
REPORT_STATES = ("草稿", "完成")
REPORT_GROUP_ANCHORS = {"草稿": "draft-reports", "完成": "completed-reports"}
LEGACY_REPORT_STATES = {"待審核": "完成", "已核准": "完成", "退回": "草稿"}
FAILED_LOGINS = OrderedDict()
PASSWORD_HASH_METHOD = "pbkdf2:sha256:1000000"
INVITE_LIFETIME = datetime.timedelta(hours=24)
ACCOUNT_PATTERN = r"[A-Za-z0-9][A-Za-z0-9_.\-]{2,63}"
ACCOUNT_COLUMNS = {
    "deleted": "INTEGER NOT NULL DEFAULT 0",
    "session_version": "TEXT NOT NULL DEFAULT ''",
    "export_profile": "TEXT NOT NULL DEFAULT ''",
}
ACCOUNT_ROLES = {"staff": "一般使用者", "admin": "管理員"}
INVITE_SCHEMA = (
    "CREATE TABLE IF NOT EXISTS registration_invites "
    "(digest TEXT PRIMARY KEY, expires_at INTEGER NOT NULL)"
)
REPORT_ATTACHMENT_CLEANUP_SCHEMA = (
    "CREATE TABLE IF NOT EXISTS report_attachment_cleanup (file TEXT PRIMARY KEY, owner TEXT NOT NULL)"
)
REPORT_ID_WATERMARK = "report_id_watermark"
SETTINGS_SCHEMA = "CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY, value TEXT)"


def hash_password(password):
    return generate_password_hash(password, method=PASSWORD_HASH_METHOD)


DUMMY_HASH = hash_password(secrets.token_urlsafe(24))

SCHEMA = (
    "CREATE TABLE IF NOT EXISTS users(name TEXT PRIMARY KEY, display TEXT, password TEXT, role TEXT)",
    INVITE_SCHEMA,
    "CREATE TABLE IF NOT EXISTS reports(id INTEGER PRIMARY KEY, owner TEXT, data TEXT, state TEXT, comment TEXT, source TEXT, updated TEXT, trashed_at TEXT, trash_revision TEXT)",
    "CREATE TABLE IF NOT EXISTS history(id INTEGER PRIMARY KEY, report INTEGER, actor TEXT, stamp TEXT, data TEXT, state TEXT, comment TEXT)",
    SETTINGS_SCHEMA,
)


def now():
    return datetime.datetime.now(datetime.timezone.utc).isoformat(timespec="microseconds")


def report_columns(conn):
    return {column["name"] for column in conn.execute("PRAGMA table_info(reports)")}


def active_reports(conn):
    return "reports.trashed_at IS NULL" if "trashed_at" in report_columns(conn) else "1=1"


def add_report_trash_columns(conn):
    existing = report_columns(conn)
    for column in ("trashed_at", "trash_revision"):
        if column not in existing:
            conn.execute(f"ALTER TABLE reports ADD COLUMN {column} TEXT")


def user_columns(conn):
    return {column["name"] for column in conn.execute("PRAGMA table_info(users)")}


def add_account_columns(conn):
    existing = user_columns(conn)
    for name, definition in ACCOUNT_COLUMNS.items():
        if name not in existing:
            conn.execute(f"ALTER TABLE users ADD COLUMN {name} {definition}")


def user_account(conn, name):
    row = conn.execute("SELECT * FROM users WHERE name=?", (name,)).fetchone()
    return dict(row) if row else None


def current_account(conn):
    account = user_account(conn, session.get("user"))
    if (
        account and not account.get("deleted")
        and account.get("session_version", "") == session.get("session_version", "")
    ):
        return account
    return None


def migrate_opening_date(data):
    if "日期" in data:
        data.setdefault(OPENING_DATE, data.pop("日期"))


def calendar_date(value):
    text = unicodedata.normalize("NFKC", value or "").strip()
    parts = re.fullmatch(
        r"(?:民國\s*)?(\d{2,4})[./年-](\d{1,2})[./月-](\d{1,2})日?(?:[ T]\d{1,2}:\d{2}(?::\d{2})?)?",
        text,
    )
    if not parts:
        return None
    year, month, day = map(int, parts.groups())
    if len(parts[1]) < 4:
        year += 1911
    try:
        return datetime.date(year, month, day)
    except ValueError:
        return None


def report_state(state):
    normalized = LEGACY_REPORT_STATES.get(state, state)
    return normalized if normalized in REPORT_STATES else "草稿"


def month_range(monthly=False):
    start = request.args.get("from_month", "")
    end = request.args.get("to_month", "")
    for value in (start, end):
        if value and (not re.fullmatch(r"[0-9]{4}-(0[1-9]|1[0-2])", value) or value.startswith("0000-")):
            raise ValueError("請選擇有效的月份。")
    if start and end and start > end:
        raise ValueError("起始月份不能晚於結束月份。")
    if monthly:
        current = datetime.datetime.now(TAIPEI).strftime("%Y-%m")
        return start or end or current, end or start or current
    return start, end


def report_activity_date(report, data):
    for field in ("更新日期", OPENING_DATE):
        date = calendar_date(data.get(field, ""))
        if date:
            return date
    updated = report_updated_at(report)
    return updated.date() if updated else None


def report_updated_at(report):
    try:
        updated = datetime.datetime.fromisoformat(report["updated"])
    except (TypeError, ValueError):
        return None
    return updated.astimezone(TAIPEI) if updated.tzinfo else updated.replace(tzinfo=TAIPEI)


def report_update_date(report, data):
    date = calendar_date(data.get("更新日期", ""))
    if date:
        return date
    updated = report_updated_at(report)
    return updated.date() if updated else None


def report_month(report, data):
    activity = report_activity_date(report, data)
    return activity.isoformat()[:7] if activity else ""


def init(source):
    if PRODUCTION:
        raise click.ClickException("Initialize an Excel workbook locally before deploying.")
    credentials = []
    credentials_path = DATA_DIR / "初始帳密.txt"
    with db(write=True) as conn:
        for statement in SCHEMA:
            conn.execute(statement)
        if conn.execute("SELECT 1 FROM users LIMIT 1").fetchone():
            return
        if credentials_path.exists():
            raise click.ClickException("The credential file already exists. Use a new local data directory.")
        if not source.is_file():
            raise click.ClickException("Provide the original workbook with --source.")
        workbook = openpyxl.load_workbook(source, data_only=True)
        try:
            for sheet in workbook:
                if "List" in sheet.title:
                    continue

                name = re.match(r"[A-Za-z]+", sheet.title)
                if not name:
                    continue
                username = name.group()
                password = secrets.token_urlsafe(16)
                credentials.append((username, password))
                conn.execute("INSERT INTO users VALUES (?, ?, ?, ?)", (username, sheet.title.strip(), hash_password(password), "staff"))
                headers = {cell.column: str(cell.value).strip() for cell in sheet[1] if cell.value and str(cell.value).strip() not in REMOVED_FIELDS}
                merged = {}
                for cells in sheet.merged_cells.ranges:
                    if cells.min_row <= 1:
                        continue
                    value = sheet.cell(cells.min_row, cells.min_col).value
                    for col in headers:
                        if cells.min_col <= col <= cells.max_col:
                            for row in range(cells.min_row, cells.max_row + 1):
                                merged[row, col] = value
                for row in range(2, sheet.max_row + 1):
                    raw = {h: sheet.cell(row, col).value for col, h in headers.items()}
                    if not any(raw.get(k) not in (None, "") for k in ("專案名稱", "專案內容", "進度說明", "備註")):
                        continue
                    data = {}
                    for col, header in headers.items():
                        value = raw[header] if raw[header] is not None else merged.get((row, col))
                        data[header] = "" if value is None else str(value)
                    migrate_opening_date(data)
                    data["負責人員"] = data.get("負責人員") or username
                    conn.execute(
                        "INSERT INTO reports(owner,data,state,comment,source,updated) VALUES (?,?,?,?,?,?)",
                        (username, json.dumps(data, ensure_ascii=False), "草稿", "", f"{sheet.title}!{row}", now()),
                    )
        finally:
            workbook.close()

        password = secrets.token_urlsafe(16)
        credentials.append(("admin", password))
        conn.execute("INSERT INTO users VALUES (?, ?, ?, ?)", ("admin", "研發主管", hash_password(password), "admin"))
        with os.fdopen(os.open(credentials_path, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600), "w", encoding="utf-8") as file:
            file.write("\n".join(f"{name}: {password}" for name, password in credentials))
    click.echo(f"初始帳密已寫入 {credentials_path}")


@app.cli.command("init-db")
@click.option("--source", type=click.Path(exists=True, dir_okay=False, path_type=Path), required=True)
def init_db_command(source):
    """Import the original workbook into a new local database."""
    init(source)


@app.errorhandler(StorageUnavailable)
def drive_unavailable(_error):
    return "暫時無法連線到資料儲存空間，請稍後重試。", 503


@app.get("/healthz")
def health():
    try:
        with db() as conn:
            ready = conn.execute("SELECT 1 FROM users LIMIT 1").fetchone()
    except (StorageUnavailable, sqlite3.DatabaseError):
        ready = False
    return ("OK", 200) if ready else ("Unavailable", 503)


@app.after_request
def add_response_headers(response):
    response.headers["Cache-Control"] = "no-store"
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["Referrer-Policy"] = "no-referrer"
    nonce = getattr(g, "csp_nonce", "")
    response.headers["Content-Security-Policy"] = (
        "default-src 'none'; img-src 'self'; style-src 'unsafe-inline'; "
        f"script-src 'nonce-{nonce}'; form-action 'self'; base-uri 'none'; frame-ancestors 'none'"
    )
    return response


BASE='''<!doctype html><html lang="zh-Hant"><meta charset="utf-8"><meta name="viewport" content="width=device-width"><title>RD & FAE</title><style>*{box-sizing:border-box}body{margin:0;background:#f1f5f9;color:#18324b;font:15px system-ui}header{background:#173752;color:white;padding:20px 5%;display:flex;justify-content:space-between;align-items:center}header a{color:white}main{max-width:1250px;margin:25px auto;padding:0 20px}section{background:white;border:1px solid #dce5ed;border-radius:10px;padding:22px;margin:16px 0}a{color:#245d98}button,.btn{background:#245d98;color:white;padding:10px 16px;border:0;border-radius:6px;text-decoration:none;cursor:pointer;display:inline-block}input,textarea,select{font:inherit;border:1px solid #cbd5e1;border-radius:5px;padding:9px;width:100%}label{display:block;margin:12px 0}textarea{min-height:80px}table{border-collapse:collapse;width:100%}td,th{padding:10px;text-align:left;border-bottom:1px solid #e2e8f0}th{background:#e8eff6}.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(240px,1fr));gap:14px}.stat{background:white;padding:18px;border-radius:8px;font-size:20px}.muted{color:#64748b}form.inline{display:inline}header form{margin:0}</style><header><b>RD & FAE ｜研發報告管理系統</b>{% if session.get('user') %}<span>{{session.user}}　<a href="/">總覽</a>　<a href="/password">修改密碼</a>　<a href="{{url_for('backup')}}">備份我的資料</a>　<form class="inline" method="post" action="/logout"><input type="hidden" name="csrf" value="{{session.csrf}}"><button>登出</button></form></span>{% endif %}</header><main>'''
def page(body,**kw): return render_template_string(BASE+body+'</main></html>',**kw)
@app.before_request
def guard():
    g.csp_nonce = secrets.token_urlsafe(18)
    if request.endpoint == "health":
        return
    if session.get("user"):
        with db() as conn:
            g.account = current_account(conn)
        if not g.account:
            session.clear()
    if request.endpoint not in ("login", "register") and not session.get("user"):
        return redirect("/login")
    if "csrf" not in session:
        session["csrf"] = secrets.token_hex(24)
    if request.method == "POST":
        if request.mimetype == "multipart/form-data":
            if request.endpoint == "edit":
                request.max_content_length = REPORT_UPLOAD_LIMIT
            elif request.endpoint == "import_reports":
                request.max_content_length = MAX_FILE_BYTES + MIB
        token = request.form.get("csrf", "").encode()
        if not secrets.compare_digest(token, session["csrf"].encode()):
            abort(400)


@app.errorhandler(413)
def request_too_large(_error):
    if request.endpoint == "import_reports":
        return render_excel_import(f"Excel 檔案不得超過 {MAX_FILE_BYTES // MIB} MB。", 413)
    return page("<section><p>這次上傳超過 50 MB，請分次上傳後再儲存。</p></section>"), 413


def admin():
    account = getattr(g, "account", None)
    return bool(account and account["role"] == "admin")
def getreport(i):
    with db() as conn:
        report = conn.execute(f"SELECT * FROM reports WHERE id=? AND {active_reports(conn)}", (i,)).fetchone()
    if not report or (not admin() and report["owner"] != session["user"]):
        abort(404)
    return report
TOKEN='<input type="hidden" name="csrf" value="{{session.csrf}}">'

LOGIN_TEMPLATE = """
<section style="max-width:420px;margin:50px auto">
  <h2>使用者登入</h2>
  {% for message in messages %}<p role="status">{{message}}</p>{% endfor %}
  <form method="post">
    """ + TOKEN + """
    <label>帳號<input name="name" autocomplete="username" maxlength="64" required></label>
    <label>密碼<input type="password" name="password" autocomplete="current-password" maxlength="256" required></label>
    {% if error %}<p role="alert">{{error}}</p>{% endif %}
    <button>登入</button>
    <a href="{{url_for('register')}}" style="margin-left:12px">新增帳號</a>
  </form>
</section>
"""


@app.route('/login',methods=['GET','POST'])
def login():
 error=''
 if request.method=='POST':
  name = request.form.get('name', '')[:64].strip()
  password = request.form.get('password', '')
  limit_key = (request.remote_addr, name.casefold())
  count, until = FAILED_LOGINS.get(limit_key, (0, 0))
  at = time.monotonic()
  if until <= at:
   count, until = 0, at + 300
  if count >= 8:
   abort(429)
  with db() as c:
   row = c.execute(
    "SELECT * FROM users WHERE name IN (?, ?) ORDER BY name = ? DESC LIMIT 1",
    (name, name.lower(), name),
   ).fetchone()
  u = dict(row) if row else {}
  active = bool(u) and not u.get("deleted")
  if len(password) <= 256 and check_password_hash(u["password"] if active else DUMMY_HASH, password) and active:
   FAILED_LOGINS.pop(limit_key, None)
   session.clear()
   session.update(user=u["name"], session_version=u.get("session_version", ""), csrf=secrets.token_hex(24))
   session.permanent = True
   return redirect('/')
  FAILED_LOGINS[limit_key] = (count + 1, until)
  FAILED_LOGINS.move_to_end(limit_key)
  if len(FAILED_LOGINS) > 4096:
   FAILED_LOGINS.popitem(last=False)
  error='帳號或密碼錯誤'
 return page(LOGIN_TEMPLATE, error=error, messages=get_flashed_messages())


REGISTRATION_TEMPLATE = """
<section style="max-width:460px;margin:50px auto">
  <h2>新增帳號</h2>
  <p>請向管理員索取一次性邀請碼。</p>
  <form method="post">
    """ + TOKEN + """
    <label>邀請碼<input name="invite" maxlength="32" autocapitalize="none" spellcheck="false" required></label>
    <label>姓名<input name="display" value="{{display}}" autocomplete="name" maxlength="64" required></label>
    <label>帳號
      <input name="name" value="{{name}}" autocomplete="username" autocapitalize="none" spellcheck="false"
        pattern="{{account_pattern}}" minlength="3" maxlength="64" aria-describedby="username-help" required>
    </label>
    <p id="username-help" class="muted">使用 3 至 64 個英文字母、數字、點、底線或連字號，開頭須為英文字母或數字。</p>
    <label>密碼<input type="password" name="password" autocomplete="new-password" minlength="12" maxlength="256" required></label>
    <label>確認密碼<input type="password" name="confirm_password" autocomplete="new-password" minlength="12" maxlength="256" required></label>
    <p class="muted">密碼至少 12 個字元。</p>
    {% if error %}<p role="alert">{{error}}</p>{% endif %}
    <button>建立帳號</button>
    <a href="{{url_for('login')}}" style="margin-left:12px">返回登入</a>
  </form>
</section>
"""


class RegistrationError(ValueError):
    pass


def validate_account_info(name, display, current_name=None):
    if name != current_name and not re.fullmatch(ACCOUNT_PATTERN, name):
        raise RegistrationError("請依照格式輸入帳號。")
    if not 1 <= len(display) <= 64 or any(unicodedata.category(char).startswith("C") for char in display):
        raise RegistrationError("請輸入有效姓名，最多 64 個字元。")


def register_user(name, display, password, confirmation, invite):
    validate_account_info(name, display)
    if not 12 <= len(password) <= 256:
        raise RegistrationError("密碼長度須為 12 至 256 個字元。")
    if password != confirmation:
        raise RegistrationError("兩次輸入的密碼不一致。")
    invalid_invite = "邀請碼無效、已使用或已過期，請向管理員索取新的邀請碼。"
    if not re.fullmatch(r"[A-Za-z0-9_-]{32}", invite):
        raise RegistrationError(invalid_invite)
    digest = sha256(invite.encode()).hexdigest()
    with db() as conn:
        # Existing deployments create this table when the admin first issues an invitation.
        ready = conn.execute(
            "SELECT 1 FROM sqlite_master WHERE type='table' AND name='registration_invites'"
        ).fetchone()
        if not ready or not conn.execute(
            "SELECT 1 FROM registration_invites WHERE digest=? AND expires_at>?",
            (digest, int(time.time())),
        ).fetchone():
            raise RegistrationError(invalid_invite)

    with db(write=True) as conn:
        add_account_columns(conn)
        used = conn.execute(
            "DELETE FROM registration_invites WHERE digest=? AND expires_at>?",
            (digest, int(time.time())),
        )
        if used.rowcount != 1:
            raise RegistrationError(invalid_invite)
        if conn.execute("SELECT 1 FROM users WHERE name=? COLLATE NOCASE", (name,)).fetchone():
            raise RegistrationError("此帳號已有人使用，請換一個帳號。")
        conn.execute(
            "INSERT INTO users(name, display, password, role, session_version) VALUES (?, ?, ?, 'staff', ?)",
            (name.lower(), display, hash_password(password), uuid4().hex),
        )


@app.route("/register", methods=["GET", "POST"])
def register():
    if session.get("user"):
        return redirect(url_for("home"))
    name = display = error = ""
    if request.method == "POST":
        name = request.form.get("name", "").strip()
        display = request.form.get("display", "").strip()
        try:
            register_user(
                name, display, request.form.get("password", ""),
                request.form.get("confirm_password", ""), request.form.get("invite", "").strip(),
            )
        except RegistrationError as problem:
            error = str(problem)
        else:
            flash("帳號已建立，請使用新帳號登入。")
            return redirect(url_for("login"))
    return page(
        REGISTRATION_TEMPLATE, name=name[:64], display=display[:64], error=error, account_pattern=ACCOUNT_PATTERN,
    ), (400 if error else 200)


@app.post('/logout')
def logout(): session.clear();return redirect('/login')
@app.route('/password',methods=['GET','POST'])
def password():
 msg=''
 if request.method=='POST':
  version = None
  with db(write=True) as c:
   u = current_account(c)
   p = request.form.get('new', '')
   old = request.form.get('old', '')
   if u and 12 <= len(p) <= 256 and len(old) <= 256 and check_password_hash(u['password'], old):
    add_account_columns(c)
    version = uuid4().hex
    c.execute('UPDATE users SET password=?, session_version=? WHERE name=?', (hash_password(p), version, u['name']))
    msg = '已更新密碼'
   else:
    msg = '原密碼錯誤或新密碼長度須為 12 至 256 字元'
  if version:
   session['session_version'] = version
 return page('<section><h2>修改密碼</h2><form method="post">'+TOKEN+'<label>原密碼<input type="password" name="old" required></label><label>新密碼（至少12字元）<input type="password" name="new" required></label><button>更新</button></form>{{msg}}</section>',msg=msg)
def report_values(data):
    values = {key: data.get(key, "") for key in FIELDS}
    values[OPENING_DATE] = data.get(OPENING_DATE, data.get("日期", ""))
    values["業務"] = normalize_sales_name(values["業務"])
    attachments = data.get("_attachments", [])
    pictures = [item["name"] for item in attachments if item["kind"] == "image"]
    values["圖"] = "\n".join(filter(None, [values["圖"], *pictures]))
    return values


def report_newlines(text):
    return text.replace("\r\n", "\n").replace("\r", "\n")


def rich_text_runs(runs, text):
    if not isinstance(runs, list) or len(runs) > 3000 or not isinstance(text, str):
        return []
    cleaned = []
    for run in runs:
        if not isinstance(run, dict) or not isinstance(run.get("text"), str):
            return []
        value = report_newlines(run["text"])
        if not value:
            continue
        style = {flag: True for flag in ("bold", "italic", "underline") if run.get(flag) is True}
        color = run.get("color")
        if isinstance(color, str) and re.fullmatch(r"#[0-9a-fA-F]{6}", color):
            style["color"] = color.lower()
        cleaned.append({"text": value, **style})
    if "".join(run["text"] for run in cleaned) != report_newlines(text):
        return []
    return cleaned if any(len(run) > 1 for run in cleaned) else []


def report_rich_text(data):
    stored = data.get("_rich_text")
    if not isinstance(stored, dict):
        return {}
    fields = {}
    for field in RICH_FIELDS:
        runs = rich_text_runs(stored.get(field), data.get(field, ""))
        if runs:
            fields[field] = runs
    return fields


def set_report_rich_text(data, fields):
    if fields:
        data["_rich_text"] = fields
    else:
        data.pop("_rich_text", None)


def update_report_fields(data, form):
    data.update({key: form[key] for key in EXCEL_FIELDS if key in form})
    if "業務" in data:
        data["業務"] = normalize_sales_name(data["業務"])
    for field in RICH_FIELDS:
        if field in form:
            data[field] = report_newlines(data[field])
    styling = report_rich_text(data)
    for field in RICH_FIELDS:
        key = "rich_" + field
        if field not in form or key not in form:
            continue
        try:
            runs = json.loads(form[key]) if form[key] else []
        except (ValueError, RecursionError):
            runs = []
        cleaned = rich_text_runs(runs, data[field])
        if cleaned:
            styling[field] = cleaned
        else:
            styling.pop(field, None)
    set_report_rich_text(data, styling)


def search_key(value):
    return unicodedata.normalize("NFKC", value or "").casefold()


def fuzzy_search_text(value):
    letters = unicodedata.normalize("NFD", search_key(value).replace("臺", "台"))
    return "".join(char for char in letters if unicodedata.category(char) != "Mn")


def compact_search_text(value):
    return "".join(char for char in value if char.isalnum())


def single_search_edit(left, right):
    if abs(len(left) - len(right)) > 1:
        return False
    if len(left) > len(right):
        left, right = right, left
    first = next((i for i, (a, b) in enumerate(zip(left, right)) if a != b), len(left))
    if len(left) < len(right):
        return left[first:] == right[first + 1:]
    return (left[first + 1:] == right[first + 1:]
            or (left[first:first + 2] == right[first:first + 2][::-1]
                and left[first + 2:] == right[first + 2:]))


def search_matcher(query, exact=False):
    query = query[:256].strip()
    if not query:
        return lambda _values: True
    if exact:
        phrase = search_key(query)
        return lambda values: any(phrase in search_key(str(value or "")) for value in values)
    terms = [compact_search_text(term) for term in re.split(r"[\s,，、;；]+", fuzzy_search_text(query))]
    terms = tuple(dict.fromkeys(term for term in terms if term))
    cjk_patterns = {
        term: re.compile(r"[\u3400-\u9fff]?".join(term))
        for term in terms if re.fullmatch(r"[\u3400-\u9fff]{3,8}", term)
    }

    def match(values):
        texts = [fuzzy_search_text(str(value or "")) for value in values if value]
        compact = [compact_search_text(value) for value in texts]
        return all(
            any(term in value for value in compact)
            or (term in cjk_patterns and any(cjk_patterns[term].search(value) for value in compact))
            or (re.fullmatch(r"[a-z]{5,30}", term) and any(
                single_search_edit(term, word) for value in texts for word in re.findall(r"[a-z0-9]+", value)
                if word.isalpha()
            ))
            for term in terms
        ) if terms else any(search_key(query) in search_key(value) for value in texts)

    return match


def matches(query, values):
    return search_matcher(query)(values)


USERS_TEMPLATE = """
<h1>使用者清單</h1>
{% for message in messages %}<p role="status">{{message}}</p>{% endfor %}
<section>
  <h2>邀請新使用者</h2>
  <p>將一次性邀請碼交給新使用者，有效期限為 24 小時。</p>
  <form method="post">
    """ + TOKEN + """
    <button>產生邀請碼</button>
  </form>
  {% if invite %}
    <label>新產生的邀請碼<input value="{{invite}}" readonly></label>
    <p role="status">有效至 {{expires_at.strftime('%Y/%m/%d %H:%M')}}（台灣時間）。請先複製邀請碼。</p>
  {% endif %}
</section>
<section style="overflow:auto">
  <form method="get">
    <label>搜尋帳號或姓名<input name="q" value="{{query}}" maxlength="64"></label>
    <button>搜尋</button>
  </form>
  <p>共 {{users|length}} 位使用者</p>
  {% if users %}
    <table>
      <thead><tr><th scope="col">帳號</th><th scope="col">姓名</th><th scope="col">權限</th>
        <th scope="col">狀態</th><th scope="col">操作</th></tr></thead>
      <tbody>
        {% for user in users %}
          <tr><td>{{user.name}}</td><td>{{user.display}}</td><td>{{roles[user.role]}}</td>
            <td>{{'已刪除' if user.deleted else '啟用中'}}</td>
            <td><a href="{{url_for('manage_user', account=user.name)}}">{{'復原' if user.deleted else '編輯'}}</a></td>
          </tr>
        {% endfor %}
      </tbody>
    </table>
  {% endif %}
</section>
"""


@app.route("/users", methods=["GET", "POST"])
def users():
    if not admin():
        abort(403)
    invite = expires_at = None
    if request.method == "POST":
        invite = secrets.token_urlsafe(24)
        issued_at = datetime.datetime.now(TAIPEI)
        expires_at = issued_at + INVITE_LIFETIME
        with db(write=True) as conn:
            require_current_admin(conn)
            conn.execute(INVITE_SCHEMA)
            conn.execute("DELETE FROM registration_invites WHERE expires_at<=?", (int(issued_at.timestamp()),))
            conn.execute(
                "INSERT INTO registration_invites(digest, expires_at) VALUES (?, ?)",
                (sha256(invite.encode()).hexdigest(), int(expires_at.timestamp())),
            )
    with db() as conn:
        status = "deleted" if "deleted" in user_columns(conn) else "0 AS deleted"
        accounts = conn.execute(
            f"SELECT name, display, role, {status} FROM users ORDER BY deleted, name COLLATE NOCASE"
        ).fetchall()
    query = request.args.get("q", "")[:64]
    return page(
        USERS_TEMPLATE, users=[account for account in accounts if matches(query, (account["name"], account["display"]))],
        query=query, invite=invite, expires_at=expires_at, roles=ACCOUNT_ROLES, messages=get_flashed_messages(),
    )


MANAGE_USER_TEMPLATE = """
<h1>管理帳號</h1>
<p><a href="{{url_for('users')}}">返回使用者清單</a></p>
{% if error %}<p role="alert">{{error}}</p>{% endif %}
<section style="max-width:550px">
{% if account.get('deleted') %}
  <h2>{{account.name}} 已刪除</h2>
  <p>復原後，使用者可用原帳號登入並存取原有的報告。</p>
  <form method="post">
    """ + TOKEN + """
    <input type="hidden" name="version" value="{{version}}">
    <button name="action" value="restore">復原帳號</button>
  </form>
{% else %}
  <h2>編輯 {{account.name}}</h2>
  <form method="post">
    """ + TOKEN + """
    <input type="hidden" name="version" value="{{version}}">
    <label>帳號<input name="name" value="{{fields.name}}" maxlength="64" required></label>
    <label>姓名<input name="display" value="{{fields.display}}" maxlength="64" required></label>
    <label>權限
      <select name="role">{% for value, label in roles.items() %}
        <option value="{{value}}" {% if value == fields.role %}selected{% endif %}>{{label}}</option>
      {% endfor %}</select>
    </label>
    <label>重設密碼（選填）<input type="password" name="password" autocomplete="new-password" minlength="12" maxlength="256"></label>
    <p class="muted">新密碼至少 12 個字元。帳號、權限或密碼變更後，使用者需重新登入。</p>
    <button name="action" value="save">儲存變更</button>
  </form>
</section>
<section style="max-width:550px">
  <h2>刪除帳號</h2>
  <p>刪除後會立即登出該使用者並停用登入。原有報告會保留，可由管理員復原帳號。</p>
  <form method="post">
    """ + TOKEN + """
    <input type="hidden" name="version" value="{{version}}">
    <label><input type="checkbox" style="width:auto" name="confirm_delete" value="yes" required> 確認刪除此帳號</label>
    <button name="action" value="delete">刪除帳號</button>
  </form>
{% endif %}
</section>
"""


def require_current_admin(conn):
    account = current_account(conn)
    if not account or account["role"] != "admin":
        abort(403)


def account_revision(account):
    values = [account["name"], account["display"], account["role"],
              account.get("deleted", 0), account.get("session_version", "")]
    return sha256(json.dumps(values, ensure_ascii=True).encode()).hexdigest()


def save_managed_account(conn, account, fields, password, action):
    name = account["name"]
    deleted = account["deleted"]
    role = account["role"]
    if action == "restore" and deleted:
        conn.execute("UPDATE users SET deleted=0, session_version=? WHERE name=?", (uuid4().hex, name))
        return "帳號已復原。", True
    if deleted or action not in ("save", "delete"):
        raise RegistrationError("此帳號的狀態已有變更，請重新操作。")
    if action == "save":
        validate_account_info(fields["name"], fields["display"], name)
        if fields["role"] not in ACCOUNT_ROLES:
            raise RegistrationError("請選擇有效的帳號權限。")
        if password and not 12 <= len(password) <= 256:
            raise RegistrationError("新密碼長度須為 12 至 256 個字元。")

    new_role = fields["role"] if action == "save" else role
    if role == "admin" and (action == "delete" or new_role != role):
        other = conn.execute("SELECT 1 FROM users WHERE role='admin' AND deleted=0 AND name<>? LIMIT 1", (name,)).fetchone()
        if not other:
            raise RegistrationError("系統至少需要保留一個啟用中的管理員帳號。")
    if action == "delete":
        conn.execute("UPDATE users SET deleted=1, session_version=? WHERE name=?", (uuid4().hex, name))
        return "帳號已刪除，原有報告已保留。", True

    new_name = fields["name"] if fields["name"] == name else fields["name"].lower()
    if new_name != name:
        if conn.execute("SELECT 1 FROM users WHERE name=? COLLATE NOCASE AND name<>?", (new_name, name)).fetchone():
            raise RegistrationError("此帳號已有人使用，請換一個帳號。")
        conn.execute("UPDATE reports SET owner=? WHERE owner=?", (new_name, name))
        if pending_report_attachment_cleanup(conn, name, limit=1):
            conn.execute("UPDATE report_attachment_cleanup SET owner=? WHERE owner=?", (new_name, name))
        conn.execute(
            """UPDATE reports SET data=json_set(data,'$."負責人員"',?) WHERE owner=? AND json_extract(data,'$."負責人員"')=?""",
            (new_name, new_name, name),
        )
        conn.execute("UPDATE history SET actor=? WHERE actor=?", (new_name, name))
    reauthenticate = bool(new_name != name or new_role != role or password)
    version = uuid4().hex if reauthenticate else account["session_version"]
    profile = account["export_profile"] or (name if new_name != name else "")
    conn.execute(
        "UPDATE users SET name=?, display=?, role=?, password=?, session_version=?, export_profile=? WHERE name=?",
        (new_name, fields["display"], new_role, hash_password(password) if password else account["password"], version, profile, name),
    )
    return "帳號資料已更新。", reauthenticate


@app.route("/users/<account>/manage", methods=["GET", "POST"])
def manage_user(account):
    if not admin():
        abort(403)
    with db() as conn:
        target = user_account(conn, account)
    if not target:
        abort(404)
    fields = {key: target[key] for key in ("name", "display", "role")}
    error = ""
    if request.method == "POST":
        action = request.form.get("action")
        if action == "save":
            fields = {key: request.form.get(key, "").strip() for key in fields}
        try:
            if action == "delete" and request.form.get("confirm_delete") != "yes":
                raise RegistrationError("請勾選確認再刪除帳號。")
            with db(write=True) as conn:
                require_current_admin(conn)
                add_account_columns(conn)
                fresh = user_account(conn, account)
                if not fresh or request.form.get("version") != account_revision(fresh):
                    abort(409, "帳號已有更新，請重新載入後再操作。")
                message, reauthenticate = save_managed_account(conn, fresh, fields, request.form.get("password", ""), action)
        except RegistrationError as problem:
            error = str(problem)
        else:
            if account == session["user"] and reauthenticate:
                session.clear()
                flash(message)
                return redirect(url_for("login"))
            flash(message)
            return redirect(url_for("users"))
    return page(
        MANAGE_USER_TEMPLATE, account=target, fields=fields, roles=ACCOUNT_ROLES,
        version=account_revision(target), error=error,
    ), (400 if error else 200)


def accessible_reports():
    with db() as connection:
        query = report_export_query(connection) + f" WHERE {active_reports(connection)}"
        args = ()
        if not admin():
            query += " AND reports.owner=?"
            args = (session["user"],)
        results = connection.execute(query + " ORDER BY reports.id DESC", args).fetchall()
    return [(row, report_values(json.loads(row["data"]))) for row in results]


def report_export_query(conn):
    profile = "users.export_profile" if "export_profile" in user_columns(conn) else "NULL"
    return (
        f"SELECT reports.*, users.display AS owner_display, {profile} AS export_profile "
        "FROM reports LEFT JOIN users ON users.name=reports.owner"
    )


SEARCH_FIELDS = {
    "": "所有欄位", "專案名稱": "專案名稱", "客戶名稱": "客戶名稱",
    "專案內容": "專案內容", "進度說明": "進度說明", "備註": "備註",
}


def registered_report_owners():
    with db() as conn:
        enabled = " WHERE deleted=0" if "deleted" in user_columns(conn) else ""
        return {
            row["name"]: row["display"]
            for row in conn.execute(f"SELECT name, display FROM users{enabled} ORDER BY name COLLATE NOCASE, name")
        }


def filter_reports(visible, months=("", ""), *, owner_accounts=None, update_date=False):
    find_keyword = search_matcher(request.args.get("q", ""), exact=request.args.get("search_mode") == "phrase")
    owner = request.args.get("owner", "")
    if owner and owner_accounts is None and admin():
        owner_accounts = registered_report_owners()
    exact_owner = owner in (owner_accounts or {})
    find_owner = search_matcher(owner)
    field = request.args.get("search_field", "")
    state = request.args.get("state", "")
    state = LEGACY_REPORT_STATES.get(state, state)
    find_state = search_matcher(state, exact=True)
    start, end = months
    reports = []
    for row, data in visible:
        personnel = (row["owner"], row["owner_display"])
        status = report_state(row["state"])
        if start or end:
            if update_date:
                date = report_update_date(row, data)
                month = date.isoformat()[:7] if date else ""
            else:
                month = report_month(row, data)
            if not month or (start and month < start) or (end and month > end):
                continue
        values = (data[field],) if field and field in SEARCH_FIELDS else (*personnel, status, *data.values())
        owner_matches = row["owner"] == owner if exact_owner else find_owner(personnel)
        if find_state((status,)) and owner_matches and find_keyword(values):
            reports.append((row, data))
    return reports


def customer_statistics(reports):
    counts = Counter()
    for _, data in reports:
        customer = data.get("客戶名稱", "").strip()
        if customer:
            counts[customer] += 1
    return counts


def next_follow_ups(reports, today):
    upcoming = []
    for report, data in reports:
        due = calendar_date(data[FOLLOW_UP_DATE])
        if due is None:
            continue
        if due < today:
            status = "已逾期"
        elif due == today:
            status = "今天"
        else:
            status = "待追蹤"
        upcoming.append((due, report, data, status))
    return sorted(upcoming, key=lambda item: (item[0], item[1]["id"]))


REPORT_LIST_STYLE = """
<style>
.report-actions {display:flex; align-items:center; flex-wrap:wrap; gap:.55rem}
.report-actions form {display:inline}
.report-actions button {white-space:nowrap}
.report-list-heading {display:flex; flex-wrap:wrap; align-items:center; justify-content:space-between; gap:.55rem; margin-bottom:.9rem}
.report-list-heading h2, .report-list-heading p {margin:.15rem 0}
.report-delete {background:#a12936}
.report-delete:disabled {opacity:.54; cursor:default}
.report-delete-row {background:white; border:1px solid #e1aab1; color:#a12936; padding:.37rem .65rem}
.report-select {width:auto; min-width:18px; min-height:18px; accent-color:#245d98}
.report-select-all-control {display:inline-flex; align-items:center; gap:.35rem; margin:0; white-space:nowrap}
.report-select-all-control[hidden] {display:none}
.report-selection {white-space:nowrap}
.report-updated {white-space:nowrap}
.report-group {overflow:auto}
.report-group-shortcuts a:hover {text-decoration:underline}
.report-customer {border:1px solid #dce5ed; border-radius:8px; margin:.55rem 0}
.report-customer summary {display:flex; align-items:center; gap:.65rem; cursor:pointer; padding:.7rem .85rem; border-radius:8px; background:#f6f9fc}
.report-customer summary::marker {content:""}
.report-customer summary::-webkit-details-marker {display:none}
.report-customer summary:hover {background:#eef4f9}
.report-customer summary:focus-visible {outline:2px solid #245d98; outline-offset:-2px}
.report-customer[open] summary {border-radius:8px 8px 0 0}
.report-customer-name {overflow-wrap:anywhere}
.report-customer-count {margin-left:auto; white-space:nowrap}
.report-customer-toggle {display:grid; place-items:center; flex:none; width:1.4rem; height:1.4rem; border:1px solid #cad9e6; border-radius:5px; background:white; color:#245d98; font-weight:700}
.report-customer-toggle::before {content:"＋"}
.report-customer[open] .report-customer-toggle::before {content:"−"}
.report-customer-table {overflow:auto}
.follow-up-list {border:0; margin:0}
.follow-up-list summary {flex-wrap:wrap}
.follow-up-title {font-size:1.35rem; font-weight:700}
.follow-up-counts {margin-left:auto; display:flex; flex-wrap:wrap; gap:.65rem; font-size:.92rem}
.follow-up-counts strong {color:#a12936}
.follow-up-list[open] .follow-up-expand, .follow-up-list:not([open]) .follow-up-collapse {display:none}
.follow-up-content {padding-top:.65rem}
</style>
"""


REPORT_SELECTION_SCRIPT = """
<script nonce="{{g.csp_nonce}}">
  for (const list of document.querySelectorAll("[data-report-selection]")) {
    const selectAll = list.querySelector("[data-report-select-all]");
    const selectedItems = [...list.querySelectorAll('input[name="selected"]')];
    const countLabel = list.querySelector("[data-report-selection-count]");
    const bulkActions = list.querySelectorAll("[data-report-bulk-action]");
    function syncReportSelection() {
      const count = selectedItems.filter(item => item.checked).length;
      selectAll.checked = count === selectedItems.length;
      selectAll.indeterminate = count > 0 && count < selectedItems.length;
      for (const action of bulkActions) action.disabled = count === 0;
      countLabel.textContent = `已選取 ${count} 筆`;
    }
    const selectAllControl = list.querySelector("[data-report-select-all-control]") || selectAll;
    selectAllControl.hidden = false;
    countLabel.hidden = false;
    const selectAllLabel = list.querySelector("[data-report-select-all-label]");
    if (selectAllLabel) selectAllLabel.hidden = true;
    list.addEventListener("change", event => {
      if (event.target === selectAll) for (const item of selectedItems) item.checked = selectAll.checked;
      syncReportSelection();
    });
    window.addEventListener("pageshow", syncReportSelection);
    syncReportSelection();
  }
</script>
"""


HOME_TEMPLATE = REPORT_LIST_STYLE + """
<h1>{{'部門總覽' if admin else '個人工作報告'}}</h1>
<div class="report-actions">
  <a class="btn" href="{{url_for('edit', i=0)}}">新增報告</a>
  <a href="{{url_for('report_trash')}}">報告回收桶</a>
  {% if admin %}<a class="btn" href="{{url_for('users')}}">使用者清單</a>{% endif %}
</div>
<section aria-labelledby="follow-up-title" style="overflow:auto">
  {% if admin %}
    <details class="report-customer follow-up-list">
      <summary>
        <span class="report-customer-toggle" aria-hidden="true"></span>
        <span class="follow-up-title" id="follow-up-title">下階段追蹤日期</span>
        <span class="follow-up-counts">
          <span>共 {{follow_ups|length}} 筆</span>
          {% if follow_up_counts['已逾期'] %}<strong>逾期 {{follow_up_counts['已逾期']}} 筆</strong>{% endif %}
          {% if follow_up_counts['今天'] %}<strong>今日 {{follow_up_counts['今天']}} 筆</strong>{% endif %}
        </span>
        <span class="follow-up-expand">展開</span><span class="follow-up-collapse">收合</span>
      </summary>
      <div class="follow-up-content">
  {% else %}
    <h2 id="follow-up-title">下階段追蹤日期</h2>
  {% endif %}
  {% if follow_ups %}
    <table>
      <thead>
        <tr><th scope="col">追蹤日期</th><th scope="col">提醒</th><th scope="col">專案</th><th scope="col">客戶</th>
        {% if admin %}<th scope="col">負責人員</th>{% endif %}</tr>
      </thead>
      <tbody>
      {% for due, report, data, status in follow_ups %}
        <tr>
          <td><time datetime="{{due.isoformat()}}">{{due.isoformat()}}</time></td>
          <td>{% if status == '待追蹤' %}{{status}}{% else %}<strong>{{status}}</strong>{% endif %}</td>
          <td><a href="{{url_for('edit', i=report.id)}}">{{data['專案名稱'] or data['專案內容']|truncate(65) or '工作報告 ' ~ report.id}}</a></td>
          <td>{{data['客戶名稱']}}</td>
          {% if admin %}<td>{{report.owner_display or report.owner}}</td>{% endif %}
        </tr>
      {% endfor %}
      </tbody>
    </table>
  {% else %}
    <p>目前沒有設定下階段追蹤日期的專案。</p>
  {% endif %}
  {% if admin %}</div></details>{% endif %}
</section>
<nav class="grid report-group-shortcuts" aria-label="報告分區">
  {% for state, rows in report_groups.items() %}
    <a class="stat" href="#{{report_group_anchors[state]}}">{{state}}報告<br><b>{{rows|length}} 筆</b></a>
  {% endfor %}
</nav>
<section>
  {% if month_error %}<p role="alert">{{month_error}}</p>{% endif %}
  <form>
    <div class="grid">
      <label>關鍵字<input type="search" name="q" value="{{request.args.get('q','')}}" maxlength="256" placeholder="可輸入多個關鍵字，例如「TRIO 伺服器」"></label>
      <label>搜尋欄位
        <select name="search_field">
          {% for field, label in search_fields.items() %}
            <option value="{{field}}" {% if request.args.get('search_field','') == field %}selected{% endif %}>{{label}}</option>
          {% endfor %}
        </select>
      </label>
      <label>比對方式
        <select name="search_mode">
          <option value="">模糊比對</option>
          <option value="phrase" {% if request.args.get('search_mode') == 'phrase' %}selected{% endif %}>精確詞組</option>
        </select>
      </label>
      {% if admin %}
        <label>人員帳號或姓名
          <select name="owner">
            <option value="">全部人員</option>
            {% if selected_owner and selected_owner not in owner_accounts %}
              <option value="{{selected_owner}}" selected>原篩選（{{selected_owner}}）</option>
            {% endif %}
            {% for account, display in owner_accounts.items() %}
              <option value="{{account}}" {% if selected_owner == account %}selected{% endif %}>{{display ~ '（' ~ account ~ '）' if display and display != account else account}}</option>
            {% endfor %}
          </select>
        </label>
      {% endif %}
      <label>報告狀態
        <select name="state">
          <option value="">全部</option>
          {% for state in report_groups %}<option {% if filter_state==state %}selected{% endif %}>{{state}}</option>{% endfor %}
        </select>
      </label>
      {% if admin %}
        <label>起始月份<input type="month" name="from_month" value="{{request.args.get('from_month','')}}" aria-describedby="report-month-note"></label>
        <label>結束月份<input type="month" name="to_month" value="{{request.args.get('to_month','')}}" aria-describedby="report-month-note"></label>
      {% endif %}
    </div>
    {% if admin %}
      <p id="report-month-note" class="muted">總覽與 PPT 月報依報告的更新日期判定月份，未填時依序採用開案日期和系統更新時間。Excel 匯出設定可另選更新日期範圍。</p>
    {% endif %}
    <button>搜尋</button>
    {% if export_filters %}<a href="{{url_for('home')}}">清除篩選</a>{% endif %}
    <a class="btn" href="{{url_for('import_reports')}}">匯入 Excel</a>
    <a class="btn" href="{{url_for('export_options', **export_filters)}}">匯出 Excel</a>
    <button type="submit" formaction="{{url_for('monthly_report_options')}}">產生月報（Excel）</button>
    {% if admin %}
      <button type="submit" formaction="{{url_for('monthly_kpi')}}">產生 KPI 月報（PPT）</button>
      <p class="muted">KPI 月報依所選月份統計所有人員的工作報告及六大市場專案件數。</p>
    {% endif %}
  </form>
</section>
{% if admin %}
  <section style="overflow:auto">
    <h2>客戶統計</h2>
    <p>目前篩選範圍內共有 {{customers|length}} 個客戶。</p>
    {% if customers %}
      <table>
        <thead><tr><th>客戶</th><th>報告數</th></tr></thead>
        <tbody>{% for customer, total in customers.most_common(10) %}<tr><td>{{customer}}</td><td>{{total}}</td></tr>{% endfor %}</tbody>
      </table>
    {% endif %}
  </section>
{% endif %}
<div id="reports-list">
  <h2>報告清單</h2>
  {% for message in messages %}<p role="status">{{message}}</p>{% endfor %}
</div>
{% for state, rows in report_groups.items() %}
{% set section_id = report_group_anchors[state] %}
{% set can_manage_reports = state in manageable_groups %}
<section id="{{section_id}}" class="report-group" aria-labelledby="{{section_id}}-title">
  {% if can_manage_reports %}<form data-report-selection method="post" action="{{url_for('delete_reports', **export_filters)}}">""" + TOKEN + """{% endif %}
  <div class="report-list-heading">
    <div><h2 id="{{section_id}}-title">{{state}}報告</h2><p class="muted">共 {{rows|length}} 筆</p></div>
    {% if can_manage_reports %}
      <div class="report-actions">
        <label class="report-select-all-control" data-report-select-all-control hidden>
          <input type="checkbox" class="report-select" data-report-select-all aria-label="全選自己的{{state}}報告（含收合）">
          全選本區（含收合）
        </label>
        <span data-report-selection-count class="report-selection" aria-live="polite" hidden></span>
        {% if state == '草稿' %}
        <button type="submit" formaction="{{url_for('complete_reports', **export_filters)}}"
                data-report-bulk-action title="將選取的草稿報告改為完成">批量已完成</button>
        {% endif %}
        <button type="submit" class="report-delete" data-report-bulk-action>批量刪除</button>
      </div>
    {% endif %}
  </div>
  {% if rows %}
    {% for customer, projects in customer_groups[state] %}
      <details class="report-customer">
        <summary>
          <span class="report-customer-toggle" aria-hidden="true"></span>
          <strong class="report-customer-name">{{customer or '未填客戶'}}</strong>
          <span class="muted report-customer-count">{{projects|length}} 筆報告</span>
        </summary>
        <div class="report-customer-table">
          <table aria-label="{{customer or '未填客戶'}}的{{state}}報告">
            <thead><tr>
              {% if can_manage_reports %}<th scope="col">選取</th>{% endif %}
              <th scope="col">人員</th><th scope="col">專案</th><th scope="col" aria-sort="descending">更新日期</th><th scope="col">執行狀態</th>{% if admin %}<th scope="col">報告月份</th>{% endif %}<th scope="col">操作</th>
            </tr></thead>
            <tbody>
              {% for r,d in projects %}
                {% set title = report_title(r,d) %}
                <tr>
                  {% if can_manage_reports %}
                    <td>{% if r.owner == session.user %}<input type="checkbox" class="report-select" name="selected" value="{{r.id}}" aria-label="選取 {{title}}（{{r.id}}）">{% endif %}</td>
                  {% endif %}
                  <td>{{r.owner}}</td><td>{{title}}</td>
                  {% set updated = updated_dates[r.id] %}
                  <td class="report-updated">{% if updated %}<time datetime="{{updated.isoformat()}}" title="系統最後更新（台灣時間）">{{updated.strftime('%Y-%m-%d %H:%M')}}</time>{% else %}—{% endif %}</td>
                  <td>{{d['執行狀態']}}</td>{% if admin %}<td>{{report_month(r,d)}}</td>{% endif %}
                  <td><div class="report-actions">
                    <a href="{{url_for('edit', i=r.id)}}">{% if r.owner != session.user %}查看{% elif state == '草稿' %}編輯{% else %}查看／編輯{% endif %}</a>
                    {% if r.owner == session.user %}<button type="submit" name="single" value="{{r.id}}" class="report-delete-row" aria-label="刪除 {{title}}（{{r.id}}）">刪除</button>{% endif %}
                  </div></td>
                </tr>
              {% endfor %}
            </tbody>
          </table>
        </div>
      </details>
    {% endfor %}
  {% else %}
    <p>目前沒有符合條件的{{state}}報告。</p>
  {% endif %}
  {% if can_manage_reports %}</form>{% endif %}
</section>
{% endfor %}
{% if manageable_groups %}
""" + REPORT_SELECTION_SCRIPT + """
{% endif %}
"""

def report_title(report, data):
    return data["專案名稱"] or str(data["專案內容"] or "")[:65] or f"工作報告 {report['id']}"


def overview_filters(manager):
    keys = ("q", "search_field", "search_mode", "state")
    if manager:
        keys += ("owner", "from_month", "to_month")
    return {key: request.args[key] for key in keys if request.args.get(key)}


def group_reports_by_customer(reports):
    customers = {}
    for row, data in reports:
        name = " ".join(str(data["客戶名稱"] or "").split())
        _, projects = customers.setdefault(search_key(name), (name, []))
        projects.append((row, data))
    return list(customers.values())


@app.get("/")
def home():
    accessible = accessible_reports()
    manager = admin()
    owner_accounts = registered_report_owners() if manager else {}
    month_error = ""
    months = ("", "")
    if manager:
        try:
            months = month_range()
        except ValueError as error:
            month_error = str(error)
    reports = filter_reports(accessible, months, owner_accounts=owner_accounts)
    updated_dates = {row["id"]: report_updated_at(row) for row, _ in reports}
    reports.sort(key=lambda item: (
        updated_dates[item[0]["id"]] or datetime.datetime.min.replace(tzinfo=TAIPEI), item[0]["id"],
    ), reverse=True)
    report_groups = {state: [] for state in REPORT_STATES}
    manageable_groups = set()
    follow_ups = next_follow_ups(accessible, datetime.datetime.now(TAIPEI).date())
    for row, data in reports:
        state = report_state(row["state"])
        report_groups[state].append((row, data))
        if row["owner"] == session["user"]:
            manageable_groups.add(state)
    return page(
        HOME_TEMPLATE, report_groups=report_groups, report_group_anchors=REPORT_GROUP_ANCHORS, admin=manager,
        customer_groups={state: group_reports_by_customer(rows) for state, rows in report_groups.items()},
        owner_accounts=owner_accounts, selected_owner=request.args.get("owner", ""),
        messages=get_flashed_messages(), report_title=report_title,
        manageable_groups=manageable_groups,
        customers=customer_statistics(reports) if manager else None,
        report_month=report_month, month_error=month_error,
        filter_state=LEGACY_REPORT_STATES.get(request.args.get("state"), request.args.get("state")),
        export_filters=overview_filters(manager),
        updated_dates=updated_dates, search_fields=SEARCH_FIELDS,
        follow_ups=follow_ups, follow_up_counts=Counter(item[3] for item in follow_ups),
    ), (400 if month_error else 200)


TRASH_REVIEW_TEMPLATE = REPORT_LIST_STYLE + """
<section aria-labelledby="delete-title" style="overflow:auto">
  <h1 id="delete-title">確認{{'永久' if permanent else ''}}刪除 {{rows|length}} 筆報告</h1>
  {% if permanent %}
    <p>所選報告及其歷史紀錄將永久刪除，無法從 TDL 還原。</p>
  {% else %}
    <p>報告會移入你的回收桶，可以從回收桶還原。</p>
  {% endif %}
  <table>
    <thead><tr><th scope="col">報告編號</th><th scope="col">專案</th><th scope="col">客戶</th><th scope="col">報告狀態</th></tr></thead>
    <tbody>{% for report, title, customer in rows %}
      <tr><td>{{report.id}}</td><td>{{title}}</td><td>{{customer}}</td><td>{{report_state(report.state)}}</td></tr>
    {% endfor %}</tbody>
  </table>
  <form class="report-actions" method="post" action="{{action}}" style="margin-top:1rem">
    """ + TOKEN + """
    <input type="hidden" name="confirmation" value="{{confirmation}}">
    <button class="report-delete">{{'確認永久刪除' if permanent else '確認移入回收桶'}}</button>
    <a href="{{back}}">取消</a>
  </form>
</section>
"""

REPORT_TRASH_TEMPLATE = REPORT_LIST_STYLE + """
<h1>報告回收桶</h1>
<a href="{{url_for('home', _anchor='reports-list')}}">返回報告清單</a>
{% for message in messages %}<p role="status">{{message}}</p>{% endfor %}
{% if pending_cleanup %}
  <form method="post" class="report-actions" action="{{url_for('retry_report_attachment_cleanup')}}">
    """ + TOKEN + """
    <span>部分已刪除報告的附件仍待清理。</span>
    <button>繼續清理附件</button>
  </form>
{% endif %}
<section style="overflow:auto">
  {% if rows %}
    <form data-report-selection method="post" action="{{url_for('purge_reports')}}">
      """ + TOKEN + """
      <div class="report-list-heading">
        <p class="muted">共 {{rows|length}} 筆</p>
        <div class="report-actions">
          <span data-report-selection-count class="report-selection" aria-live="polite" hidden></span>
          <button type="submit" class="report-delete" data-report-bulk-action>批量刪除</button>
        </div>
      </div>
    <table>
      <thead><tr>
        <th scope="col"><span data-report-select-all-label>選取</span><input type="checkbox" class="report-select" data-report-select-all aria-label="全選回收桶中的報告" hidden></th>
        <th scope="col">報告編號</th><th scope="col">專案</th><th scope="col">客戶</th><th scope="col">報告狀態</th><th scope="col">刪除時間（台灣）</th><th scope="col">操作</th>
      </tr></thead>
      <tbody>{% for report, title, customer in rows %}
        <tr>
        <td><input type="checkbox" class="report-select" name="selected" value="{{report.id}}" aria-label="選取 {{title}}（{{report.id}}）"></td>
        <td>{{report.id}}</td><td>{{title}}</td><td>{{customer}}</td><td>{{report_state(report.state)}}</td>
        <td><time datetime="{{report.trashed_at}}">{{trash_time(report.trashed_at)}}</time></td>
        <td><button type="submit" formaction="{{url_for('restore_report', report_id=report.id)}}"
                    aria-label="還原 {{title}}（{{report.id}}）">還原</button></td></tr>
      {% endfor %}</tbody>
    </table>
    </form>
    """ + REPORT_SELECTION_SCRIPT + """
  {% else %}
    <p>回收桶目前沒有報告。</p>
  {% endif %}
</section>
"""


def trash_display_rows(reports):
    rows = []
    for report in reports:
        data = report_values(json.loads(report["data"]))
        rows.append((report, report_title(report, data), data["客戶名稱"]))
    return rows


def selected_report_ids():
    single = request.form.get("single")
    values = [single] if single is not None else request.form.getlist("selected")
    if any(not re.fullmatch(r"[1-9][0-9]{0,18}", value) or int(value) > 2**63 - 1 for value in values):
        abort(400, "報告編號無效。")
    return sorted({int(value) for value in values})


def owned_selected_reports(conn, owner, ids, *, trashed=False):
    if trashed and "trashed_at" not in report_columns(conn):
        return []
    visibility = "reports.trashed_at IS NOT NULL" if trashed else active_reports(conn)
    return [dict(row) for row in conn.execute(
        f"SELECT * FROM reports WHERE owner=? AND {visibility} "
        "AND id IN (SELECT value FROM json_each(?)) ORDER BY id",
        (owner, json.dumps(ids)),
    )]


def deletion_revisions(rows):
    return [[row["id"], row["updated"], row.get("trash_revision")] for row in rows]


@app.post("/reports/complete")
def complete_reports():
    back = url_for("home", _anchor="reports-list", **overview_filters(admin()))
    ids = selected_report_ids()
    if not ids:
        flash("請先勾選要改為完成的草稿報告。")
        return redirect(back, code=303)

    owner = session["user"]
    changed = 0
    with db(write=True) as conn:
        if not current_account(conn):
            abort(403)
        rows = owned_selected_reports(conn, owner, ids)
        if len(rows) != len(ids):
            abort(404, "部分報告已不存在或不在你的清單中。")
        for report in rows:
            if report_state(report["state"]) == "完成":
                continue
            data = json.loads(report["data"])
            record_report(conn, report["id"], data, "完成", report["comment"], owner, report["source"])
            changed += 1
    messages = [f"已將 {changed} 筆草稿報告改為完成。"] if changed else []
    if unchanged := len(ids) - changed:
        messages.append(f"{unchanged} 筆報告原本已完成。")
    flash(" ".join(messages))
    return redirect(back, code=303)


@app.post("/reports/delete")
def delete_reports():
    filters = overview_filters(admin())
    back = url_for("home", _anchor="reports-list", **filters)
    owner = session["user"]
    signer = URLSafeTimedSerializer(app.secret_key, salt="report-trash-confirmation")
    if "confirmation" in request.form:
        try:
            review = signer.loads(request.form["confirmation"], max_age=30 * 60)
        except BadSignature:
            abort(400, "刪除確認已失效，請回總覽重新選取。")
        if review["owner"] != owner:
            abort(403)
        ids = [item[0] for item in review["reports"]]
        with db(write=True) as conn:
            if not current_account(conn):
                abort(403)
            rows = owned_selected_reports(conn, owner, ids)
            if deletion_revisions(rows) != review["reports"]:
                abort(409, "所選報告已有變更，請回總覽重新選取。")
            add_report_trash_columns(conn)
            conn.execute(
                "UPDATE reports SET trashed_at=?, trash_revision=? WHERE owner=? AND trashed_at IS NULL "
                "AND id IN (SELECT value FROM json_each(?))",
                (now(), uuid4().hex, owner, json.dumps(ids)),
            )
        flash(f"已將 {len(ids)} 筆報告移入回收桶。")
        return redirect(back, code=303)

    ids = selected_report_ids()
    if not ids:
        flash("請先勾選要刪除的報告。")
        return redirect(back, code=303)
    with db() as conn:
        rows = owned_selected_reports(conn, owner, ids)
    if len(rows) != len(ids):
        abort(404, "部分報告已不存在或不在你的清單中。")
    return page(
        TRASH_REVIEW_TEMPLATE, rows=trash_display_rows(rows), report_state=report_state, back=back,
        permanent=False, action=url_for("delete_reports", **filters),
        confirmation=signer.dumps({"owner": owner, "reports": deletion_revisions(rows)}),
    )


def trash_time(value):
    return datetime.datetime.fromisoformat(value).astimezone(TAIPEI).strftime("%Y/%m/%d %H:%M")


@app.get("/reports/trash")
def report_trash():
    with db() as conn:
        reports = conn.execute(
            "SELECT * FROM reports WHERE owner=? AND trashed_at IS NOT NULL ORDER BY trashed_at DESC, id DESC",
            (session["user"],),
        ).fetchall() if "trashed_at" in report_columns(conn) else []
        pending_cleanup = pending_report_attachment_cleanup(conn, session["user"], limit=1)
    return page(
        REPORT_TRASH_TEMPLATE, rows=trash_display_rows(reports), report_state=report_state,
        trash_time=trash_time, messages=get_flashed_messages(), pending_cleanup=pending_cleanup,
    )


def pending_report_attachment_cleanup(conn, owner, limit=24):
    if not conn.execute(
        "SELECT 1 FROM sqlite_master WHERE type='table' AND name='report_attachment_cleanup'",
    ).fetchone():
        return []
    return [row["file"] for row in conn.execute(
        "SELECT file FROM report_attachment_cleanup WHERE owner=? ORDER BY file LIMIT ?", (owner, limit),
    )]


def purge_selected_reports(conn, rows, owner):
    ids = json.dumps([row["id"] for row in rows])
    snapshots = [row["data"] for row in rows]
    snapshots.extend(row["data"] for row in conn.execute(
        "SELECT data FROM history WHERE report IN (SELECT value FROM json_each(?))", (ids,),
    ))
    files = {
        item.get("file", "") for snapshot in snapshots for item in json.loads(snapshot).get("_attachments", [])
    }
    conn.execute(SETTINGS_SCHEMA)
    conn.execute(
        "INSERT INTO settings(key,value) SELECT ?, CAST(MAX(id) AS TEXT) FROM reports WHERE id IN "
        "(SELECT value FROM json_each(?)) ON CONFLICT(key) DO UPDATE SET value=excluded.value "
        "WHERE CAST(excluded.value AS INTEGER) > CAST(settings.value AS INTEGER)",
        (REPORT_ID_WATERMARK, ids),
    )
    conn.execute("DELETE FROM history WHERE report IN (SELECT value FROM json_each(?))", (ids,))
    conn.execute("DELETE FROM reports WHERE id IN (SELECT value FROM json_each(?))", (ids,))
    queue_report_attachment_cleanup(conn, owner, files)


def queue_report_attachment_cleanup(conn, owner, files, *, removed_from=None):
    files = {file for file in files if isinstance(file, str) and re.fullmatch(r"[A-Za-z0-9_-]+", file)}
    if not files:
        return
    # Explicitly removed files keep their historical metadata without keeping their contents.
    linked = {row["file"] for row in conn.execute(
        """SELECT DISTINCT json_extract(attachment.value, '$.file') AS file
           FROM (SELECT data FROM reports UNION ALL
                 SELECT data FROM history WHERE ? IS NULL OR report<>?) AS snapshots,
                json_each(snapshots.data, '$._attachments') AS attachment
           WHERE json_extract(attachment.value, '$.file') IN (SELECT value FROM json_each(?))""",
        (removed_from, removed_from, json.dumps(sorted(files))),
    )}
    conn.execute(REPORT_ATTACHMENT_CLEANUP_SCHEMA)
    conn.executemany("INSERT OR IGNORE INTO report_attachment_cleanup(file,owner) VALUES (?,?)",
                     [(file, owner) for file in files - linked])


def finish_report_attachment_cleanup(owner):
    try:
        with db() as conn:
            files = pending_report_attachment_cleanup(conn, owner)
        finished = []
        deadline = time.monotonic() + 5
        for file in files:
            if time.monotonic() >= deadline:
                break
            try:
                store.discard_attachment(file)
            except (OSError, StorageUnavailable):
                app.logger.warning("Could not clean up a removed report attachment.")
                break
            finished.append(file)
        if finished:
            with db(write=True) as conn:
                conn.execute(
                    "DELETE FROM report_attachment_cleanup WHERE owner=? AND file IN (SELECT value FROM json_each(?))",
                    (owner, json.dumps(finished)),
                )
    except StorageUnavailable:
        app.logger.warning("Could not update the report attachment cleanup queue.")


@app.post("/reports/trash/attachments/cleanup")
def retry_report_attachment_cleanup():
    finish_report_attachment_cleanup(session["user"])
    return redirect(url_for("report_trash"), code=303)


@app.post("/reports/trash/purge")
def purge_reports():
    owner = session["user"]
    back = url_for("report_trash")
    signer = URLSafeTimedSerializer(app.secret_key, salt="report-permanent-deletion")
    if "confirmation" in request.form:
        try:
            review = signer.loads(request.form["confirmation"], max_age=30 * 60)
        except BadSignature:
            abort(400, "永久刪除的確認已失效，請回回收桶重新選取。")
        if review["owner"] != owner:
            abort(403)
        ids = [item[0] for item in review["reports"]]
        with db(write=True) as conn:
            if not current_account(conn):
                abort(403)
            rows = owned_selected_reports(conn, owner, ids, trashed=True)
            if deletion_revisions(rows) != review["reports"]:
                abort(409, "所選報告已有變更，請回回收桶重新選取。")
            purge_selected_reports(conn, rows, owner)
        finish_report_attachment_cleanup(owner)
        flash(f"已永久刪除 {len(ids)} 筆報告。")
        return redirect(back, code=303)

    ids = selected_report_ids()
    if not ids:
        flash("請先勾選要永久刪除的報告。")
        return redirect(back, code=303)
    with db() as conn:
        rows = owned_selected_reports(conn, owner, ids, trashed=True)
    if len(rows) != len(ids):
        abort(404, "部分報告已不存在或不在你的回收桶。")
    return page(
        TRASH_REVIEW_TEMPLATE, rows=trash_display_rows(rows), report_state=report_state, back=back,
        permanent=True, action=url_for("purge_reports"),
        confirmation=signer.dumps({"owner": owner, "reports": deletion_revisions(rows)}),
    )


@app.post("/reports/trash/<int:report_id>/restore")
def restore_report(report_id):
    with db(write=True) as conn:
        if not current_account(conn):
            abort(403)
        if "trashed_at" not in report_columns(conn):
            abort(404)
        add_report_trash_columns(conn)
        changed = conn.execute(
            "UPDATE reports SET trashed_at=NULL, trash_revision=? WHERE id=? AND owner=? AND trashed_at IS NOT NULL",
            (uuid4().hex, report_id, session["user"]),
        ).rowcount
        if changed != 1:
            abort(404)
    flash("已還原報告。")
    return redirect(url_for("report_trash"), code=303)


class ReportInputError(ValueError):
    pass


def attachment_name(value):
    leaf = value.replace("\\", "/").rsplit("/", 1)[-1]
    return "".join(char for char in leaf if not unicodedata.category(char).startswith("C")).strip()


def image_type(content):
    try:
        with Image.open(io.BytesIO(content), formats=list(IMAGE_TYPES)) as picture:
            if picture.width * picture.height > 24_000_000:
                raise ReportInputError("圖片解析度過高，請縮小後再上傳。")
            mime, extension = IMAGE_TYPES[picture.format]
            picture.verify()
    except (OSError, SyntaxError, Image.DecompressionBombError) as error:
        raise ReportInputError("圖片無法讀取。請上傳 JPG、PNG、WebP 或 GIF。") from error
    return mime, extension


def document_type(content, extension):
    mime, part = DOCUMENT_TYPES[extension]
    valid = False
    if part:
        try:
            # Inspect the package directory without extracting or opening document contents.
            with ZipFile(io.BytesIO(content)) as package:
                valid = package.getinfo("[Content_Types].xml").file_size > 0 and package.getinfo(part).file_size > 0
        except (BadZipFile, KeyError, UnicodeError):
            pass
    elif extension == ".pdf":
        valid = re.search(rb"%PDF-[12]\.[0-9]", content[:1024]) is not None
    else:
        valid = len(content) >= 512 and content.startswith(OLE_SIGNATURE)
    if not valid:
        raise ReportInputError(f"檔案內容與 {extension} 格式不符，請重新儲存原檔再上傳。")
    return mime


def pending_attachments(attachments):
    result = []
    counts = Counter(item["kind"] for item in attachments)
    for field in ("attachments", "images"):
        for file in request.files.getlist(field):
            if not file.filename:
                continue
            stem, extension = os.path.splitext(attachment_name(file.filename))
            extension = extension.lower()
            if field == "images" or extension in IMAGE_EXTENSIONS:
                kind, title = "image", "張圖片"
            elif extension in DOCUMENT_TYPES:
                kind, title = "file", "個檔案"
            else:
                raise ReportInputError("請上傳 JPG、PNG、WebP、GIF 圖片或 PDF、Word、Excel、PowerPoint 檔案。")
            limit, size = ATTACHMENT_LIMITS[kind]
            counts[kind] += 1
            if counts[kind] > limit:
                raise ReportInputError(f"每份報告最多可有 {limit} {title}。")
            content = file.stream.read(size + 1)
            if not content or len(content) > size:
                raise ReportInputError(f"每{title}須有內容且小於或等於 {size // MIB} MB。")
            if kind == "image":
                mime, extension = image_type(content)
            else:
                mime = document_type(content, extension)
            name = (stem.strip() or "附件")[:110] + extension
            result.append((kind, name, mime, content))
    return result


def record_report(connection, report_id, data, state, comment, owner, source):
    values = json.dumps(data, ensure_ascii=False)
    stamp = now()
    if report_id:
        connection.execute(
            "UPDATE reports SET data=?,state=?,comment=?,updated=? WHERE id=?",
            (values, state, comment, stamp, report_id),
        )
    else:
        connection.execute(SETTINGS_SCHEMA)
        report_id = connection.execute(
            """INSERT INTO reports(id,owner,data,state,comment,source,updated)
               SELECT MAX(COALESCE(MAX(id),0), COALESCE(
                   (SELECT CAST(value AS INTEGER) FROM settings WHERE key=?), 0
               )) + 1, ?, ?, ?, ?, ?, ? FROM reports""",
            (REPORT_ID_WATERMARK, owner, values, state, comment, source, stamp),
        ).lastrowid
    connection.execute(
        "INSERT INTO history(report,actor,stamp,data,state,comment) VALUES (?,?,?,?,?,?)",
        (report_id, session["user"], stamp, values, state, comment),
    )
    return report_id


def apply_report_change(report_id, original, data, state, comment, owner, uploads, *, removed=()):
    new_attachments = []
    sqlite_updated = False
    try:
        with db(write=True) as connection:
            if not current_account(connection):
                abort(403)
            if original:
                revision = request.form.get("revision")
                fresh = connection.execute(
                    f"SELECT updated FROM reports WHERE id=? AND owner=? AND {active_reports(connection)}",
                    (report_id, session["user"]),
                ).fetchone()
                if revision != original["updated"] or not fresh or fresh["updated"] != revision:
                    abort(409, "這份報告已有更新。請重新載入後再儲存。")

            for kind, name, mime, content in uploads:
                file_id = store.save_attachment(name, mime, content)
                new_attachments.append({
                    "id": uuid4().hex, "file": file_id, "kind": kind, "name": name, "mime": mime
                })
            if new_attachments:
                data.setdefault("_attachments", []).extend(new_attachments)
            report_id = record_report(connection, report_id, data, state, comment, owner, "網頁新增")
            if removed:
                queue_report_attachment_cleanup(
                    connection, owner, (item["file"] for item in removed), removed_from=report_id,
                )
            sqlite_updated = True
    except Exception as error:
        # A Drive timeout after the SQLite write can mean Drive already saved the references.
        if not (sqlite_updated and isinstance(error, StorageUnavailable)):
            for attachment in new_attachments:
                try:
                    store.discard_attachment(attachment["file"])
                except Exception:
                    app.logger.warning("Could not clean up an attachment from an unsuccessful report upload.")
        raise
    if removed:
        finish_report_attachment_cleanup(owner)
    return report_id


FOLLOW_UP_DIALOG = """
{% if follow_up_step %}
  <dialog id="follow-up-prompt" open aria-labelledby="follow-up-prompt-title">
    {% if follow_up_step == 'ask' %}
      <h2 id="follow-up-prompt-title">要設定下階段追蹤日期嗎？</h2>
      <p>報告已儲存。{% if current_follow_up %}目前的追蹤日期為 {{current_follow_up}}。{% endif %}</p>
      <div class="prompt-actions">
        <a class="btn" href="{{url_for('edit', i=i, follow_up='date')}}">是，設定日期</a>
        <a href="{{url_for('edit', i=i, follow_up='disable')}}">否，先不設定</a>
      </div>
    {% elif follow_up_step == 'date' %}
      <h2 id="follow-up-prompt-title">設定下階段追蹤日期</h2>
      <form method="post" action="{{url_for('save_follow_up', report_id=i)}}">
        """ + TOKEN + """
        <input type="hidden" name="revision" value="{{r.updated}}">
        <label>追蹤日期<input type="date" name="date" value="{{current_follow_up or ''}}" required autofocus></label>
        <div class="prompt-actions">
          <button name="action" value="date">儲存日期</button>
          <a href="{{url_for('edit', i=i)}}">取消</a>
        </div>
      </form>
    {% else %}
      <h2 id="follow-up-prompt-title">要關閉這個專案的提醒嗎？</h2>
      <p>可隨時在專案的編輯頁重新開啟儲存後的提醒。</p>
      <form class="prompt-actions" method="post" action="{{url_for('save_follow_up', report_id=i)}}">
        """ + TOKEN + """
        <input type="hidden" name="revision" value="{{r.updated}}">
        <button name="action" value="disable">關閉提醒</button>
        <a href="{{url_for('edit', i=i)}}">保留提醒</a>
      </form>
    {% endif %}
    <a class="prompt-overview" href="{{url_for('home', _anchor='reports-list')}}">返回總覽</a>
  </dialog>
  <script nonce="{{g.csp_nonce}}">
    const followUpPrompt = document.getElementById("follow-up-prompt");
    if (typeof followUpPrompt.showModal === "function") {
      followUpPrompt.removeAttribute("open");
      followUpPrompt.showModal();
      followUpPrompt.addEventListener("cancel", event => {
        event.preventDefault();
        location.replace({{url_for('edit', i=i)|tojson}});
      });
    }
  </script>
{% endif %}
"""


EDIT_TEMPLATE = """
<style>
.edit-heading {display:flex; align-items:center; justify-content:space-between; flex-wrap:wrap; gap:.65rem}
.edit-heading h2 {margin:.4rem 0}
.edit-back {background:#e8eff6; color:#18324b}
.uploads {margin: 1.3rem 0; display: grid; gap: 1rem}
.uploads h3 {margin: 0 0 .45rem}
.drop-zone {display:block; padding: .95rem; border: 2px dashed #a9bfd4; border-radius: 8px; background:#f6f9fc}
.drop-zone[data-dragging="true"] {background:#deedf9; border-color:#245d98}
.drop-zone input {margin-top:.55rem; background:white}
.upload-status {min-height:1.25em; margin:.45rem 0 0; color:#405974}
.report-images {display:flex; flex-wrap:wrap; gap: .75rem; padding:0; list-style:none}
.report-images li {width:min(160px, 100%)}
.report-images a {display:grid; gap:.35rem; overflow-wrap:anywhere}
.report-images img {width:100%; height:104px; object-fit:contain; border-radius:.4rem; background:#eef3f8}
.report-files, .pending-attachments {display:grid; gap:.4rem; padding:0; list-style:none}
.report-files li, .pending-attachments li {display:flex; align-items:center; flex-wrap:wrap; gap:.5rem; overflow-wrap:anywhere}
.report-files a {display:inline-block; max-width:100%; padding:.45rem .7rem; border:1px solid #dce5ed; border-radius:5px; overflow-wrap:anywhere}
.attachment-removal {display:inline-flex; align-items:center; gap:.4rem; margin:.35rem 0; cursor:pointer}
.attachment-removal input {width:auto; accent-color:#a12936}
.attachment-removal:has(input:checked) {color:#a12936}
.pending-attachments button, #clear-pending-attachments {padding:.35rem .6rem; color:#a12936; background:white; border:1px solid #e1aab1}
.pending-attachments[hidden] {display:none}
.rich-field {grid-column:1/-1}
.rich-toolbar {display:flex; flex-wrap:wrap; align-items:center; gap:.3rem; padding:.42rem; border:1px solid #cbd5e1; border-radius:5px 5px 0 0; background:#f6f9fc}
.rich-toolbar[hidden] {display:none}
.rich-toolbar button, .rich-toolbar select {width:auto; min-height:36px; padding:.3rem .65rem; border:1px solid #cbd5e1; background:white; color:#18324b; font:inherit}
.rich-toolbar button {min-width:40px}
.rich-toolbar button:hover, .rich-toolbar button[aria-pressed="true"] {background:#deedf9; border-color:#245d98}
.rich-area {min-height:100px; padding:9px; white-space:pre-wrap; overflow-wrap:anywhere; border:1px solid #cbd5e1; border-radius:5px; color:#18324b}
.rich-area[contenteditable="true"] {border-top:0; border-radius:0 0 5px 5px; background:white}
.rich-area:focus-visible {outline:2px solid #245d98; outline-offset:-2px}
.follow-up-preference input {width:auto}
#follow-up-prompt {width:min(30rem, calc(100% - 2rem)); border:1px solid #cbd5e1; border-radius:10px; color:#18324b; padding:1.25rem}
#follow-up-prompt::backdrop {background:rgba(23,55,82,.4)}
#follow-up-prompt h2 {margin-top:0}
.prompt-actions {display:flex; flex-wrap:wrap; align-items:center; gap:.85rem}
.prompt-overview {display:inline-block; margin-top:1rem}
</style>
""" + FOLLOW_UP_DIALOG + """
{% macro rich_value(field) -%}
  {%- for run in rich_text.get(field, []) -%}
    {%- if run.color %}<span style="color:{{run.color}}">{% endif -%}
    {%- if run.bold %}<strong>{% endif -%}
    {%- if run.italic %}<em>{% endif -%}
    {%- if run.underline %}<u>{% endif -%}
    {{- run.text -}}
    {%- if run.underline %}</u>{% endif -%}
    {%- if run.italic %}</em>{% endif -%}
    {%- if run.bold %}</strong>{% endif -%}
    {%- if run.color %}</span>{% endif -%}
  {%- else -%}
    {{- d.get(field, '') -}}
  {%- endfor -%}
{%- endmacro %}
{% macro attachment_removal(item) %}
  {% if editable %}
    <label class="attachment-removal">
      <input type="checkbox" name="remove_attachments" value="{{item.id}}" data-attachment-kind="{{item.kind}}"
        aria-label="移除 {{item.name}}" {% if item.id in removal_ids %}checked{% endif %}>
      儲存後移除
    </label>
  {% endif %}
{% endmacro %}
<section>
  <div class="edit-heading">
    <h2>工作報告 {{i or '新增'}}</h2>
    <a class="btn edit-back" href="{{url_for('home', _anchor='reports-list')}}">返回總覽</a>
  </div>
  <p>{{current_state}}　{{r.source if r else ''}}</p>
  {% if error %}<p role="alert">{{error}}</p>{% endif %}
  {% if notice %}<p role="status">{{notice}}</p>{% endif %}
  {% for message in messages %}<p role="status">{{message}}</p>{% endfor %}
  <form method="post" enctype="multipart/form-data">
    """ + TOKEN + r"""
    {% if r %}<input type="hidden" name="revision" value="{{r.updated}}">{% endif %}
    <div class="grid">
    {% for k in fields %}
      {% if k in rich_fields %}
        <div class="rich-field" {% if editable %}data-rich-field{% endif %}>
          <label id="rich-label-{{loop.index}}" for="plain-{{loop.index}}">{{k}}</label>
          {% if editable %}
            <textarea id="plain-{{loop.index}}" name="{{k}}">
{{d.get(k,'')}}</textarea>
            <input type="hidden" name="rich_{{k}}" value="{{rich_text.get(k, [])|tojson|forceescape}}" disabled>
            <div class="rich-toolbar" role="group" aria-label="{{k}}格式" hidden>
              <button type="button" data-format="bold" aria-label="粗體" title="粗體" aria-pressed="false"><strong>B</strong></button>
              <button type="button" data-format="italic" aria-label="斜體" title="斜體" aria-pressed="false"><em>I</em></button>
              <button type="button" data-format="underline" aria-label="底線" title="底線" aria-pressed="false"><u>U</u></button>
              <select aria-label="文字顏色">
                <option value="" disabled selected>文字顏色</option>
                <option value="#18324b">預設色</option>
                <option value="#a51d2d">深紅</option>
                <option value="#a34a00">橘色</option>
                <option value="#216346">綠色</option>
                <option value="#174ea6">藍色</option>
                <option value="#633b8a">紫色</option>
                <option value="#434b57">深灰</option>
              </select>
              <button type="button" data-format="removeFormat">清除格式</button>
            </div>
          {% endif %}
          <div class="rich-area" role="textbox" aria-multiline="true" aria-labelledby="rich-label-{{loop.index}}" {% if editable %}hidden{% else %}aria-readonly="true"{% endif %}>{{rich_value(k)}}</div>
        </div>
      {% else %}
      <label {% if k == '備註' %}style="grid-column:1/-1"{% endif %}>
        {{k}}
        {% if k == '備註' %}
          <textarea name="{{k}}" {% if not editable %}readonly{% endif %}>{{d.get(k,'')}}</textarea>
        {% elif k in dropdowns and editable %}
          {% set current = d.get(k, '') %}
          {% set previous = original_options[k] %}
          <select name="{{k}}">
            <option value="">請選擇{{k}}</option>
            {% if previous and previous not in dropdowns[k] %}
              <option value="{{previous}}" {% if current==previous %}selected{% endif %}>{{previous}}（既有）</option>
            {% endif %}
            {% for option in dropdowns[k] %}
              <option value="{{option}}" {% if current==option %}selected{% endif %}>{{option}}</option>
            {% endfor %}
          </select>
        {% elif k == follow_up_field and editable %}
          <input name="{{k}}" type="date" value="{{d.get(k,'')}}">
        {% else %}
          <input name="{{k}}" value="{{d.get(k,'')}}" {% if not editable or k=='負責人員' %}readonly{% endif %}>
        {% endif %}
      </label>
      {% if k == follow_up_field and editable and r %}
        <input type="hidden" name="follow_up_preference" value="1">
        <label class="follow-up-preference">
          <input type="checkbox" name="follow_up_enabled" value="1" {% if not d.get('_follow_up_reminder_disabled') %}checked{% endif %}>
          儲存後提醒我設定追蹤日期
        </label>
      {% endif %}
      {% endif %}
    {% endfor %}
    </div>
    <div class="uploads">
      <div>
        <h3>圖片與附件</h3>
        {% if d.get('圖') %}<p class="muted">{{d['圖']}}</p>{% endif %}
        {% if images %}
          <ul class="report-images">
          {% for item in images %}
            <li><a href="{{url_for('report_attachment', report_id=i, attachment_id=item.id)}}">
            <img loading="lazy" src="{{url_for('report_attachment', report_id=i, attachment_id=item.id)}}" alt=""><span>{{item.name}}</span></a>
            {{attachment_removal(item)}}</li>
          {% endfor %}
          </ul>
        {% endif %}
        {% if documents %}
          <ul class="report-files" aria-label="附件檔案">
            {% for item in documents %}
              <li><a href="{{url_for('report_attachment', report_id=i, attachment_id=item.id)}}">{{item.name}}</a>{{attachment_removal(item)}}</li>
            {% endfor %}
          </ul>
        {% endif %}
        {% if editable %}
          <label class="drop-zone" data-image-remaining="{{slots.image}}" data-file-remaining="{{slots.file}}"
                 data-image-size="{{attachment_limits.image[1]}}" data-file-size="{{attachment_limits.file[1]}}"
                 data-image-extensions="{{image_extensions|join(',')}}" data-file-extensions="{{document_extensions|join(',')}}"
                 data-upload-limit="{{upload_limit}}">
            將圖片或檔案拖到這裡，或點選檔案
            <input name="attachments" type="file" aria-describedby="attachments-help attachments-status" accept="{{accepted_attachments|join(',')}}" multiple>
            <small id="attachments-help">
              也可在這個頁面按 Ctrl+V 或 ⌘V 貼上圖片或截圖。<br>
              JPG、PNG、WebP、GIF，每張最多 {{attachment_limits.image[1] // mib}} MB。PDF、Word、Excel、PowerPoint，每個檔案最多 {{attachment_limits.file[1] // mib}} MB。<br>
              這份報告可新增 <span data-remaining-images>{{remaining.image}}</span> 張圖片及 <span data-remaining-files>{{remaining.file}}</span> 個檔案。
              按「儲存草稿」或「提交報告」即可套用上傳與移除。
            </small>
          </label>
          <p id="attachments-status" class="upload-status" aria-live="polite"></p>
          <ul id="pending-attachments" class="pending-attachments" aria-label="待上傳附件" hidden></ul>
          <button type="button" id="clear-pending-attachments" hidden>清除待上傳</button>
        {% elif r and r.owner == session.user and (images or documents) %}
          <p class="muted">如需補傳或移除附件，請先轉回草稿。</p>
        {% endif %}
      </div>
    </div>
    {% if editable %}
      <button name="action" value="save">儲存草稿</button>
      <button name="action" value="submit">提交報告</button>
      <a class="btn edit-back" href="{{url_for('home', _anchor='reports-list')}}">返回總覽</a>
      {% if not r %}
        <a class="btn" href="{{url_for('import_reports')}}">匯入 Excel</a>
      {% else %}
      <div id="excel-import" class="uploads">
        <h3>匯入既有 Excel 報告</h3>
        {% if excel_choices %}
          <input type="hidden" name="excel_token" value="{{excel_token}}">
          <label>要帶入的資料列
            <select name="excel_row">
              <option value="">請選擇工作表及資料列</option>
              {% for choice in excel_choices %}
                <option value="{{loop.index0}}">{{choice.label}}</option>
              {% endfor %}
            </select>
          </label>
          <button name="action" value="apply_excel">帶入選取列</button>
        {% endif %}
        <label>選擇 Excel 檔案
          <input name="excel" type="file" accept=".xlsx,.xlsm,.xls">
        </label>
        <small>上限 {{excel_limit}} MB。帶入後可核對欄位，再儲存這份報告。</small>
        <div><button name="action" value="import_excel">讀取 Excel 並帶入</button></div>
      </div>
      {% endif %}
    {% endif %}
    {% if r and r.owner==session.user and current_state=='完成' %}
      <button name="action" value="reopen">轉回草稿</button>
    {% endif %}
    {% if not editable %}
      <a class="btn edit-back" href="{{url_for('home', _anchor='reports-list')}}">返回總覽</a>
    {% endif %}
  </form>
</section>
<section>
  <h3>歷史紀錄</h3>
  {% for h, fields in hist %}
    <details>
      <summary>{{h.stamp}}　{{h.actor}}　{{report_state(h.state)}}</summary>
      <pre style="white-space:pre-wrap">{{fields}}</pre>
    </details>
  {% endfor %}
</section>
{% if editable %}
<script nonce="{{g.csp_nonce}}">
const editorBlocks = new Set(["DIV", "P"]);
const editorMarks = ["bold", "italic", "underline", "color"];
const defaultTextColor = "#18324b";

function readEditor(editor) {
  const runs = [];
  function append(text, style = {}) {
    if (!text) return;
    const last = runs.at(-1);
    if (last && editorMarks.every(mark => last[mark] === style[mark])) last.text += text;
    else runs.push({text, ...style});
  }
  function marks(element) {
    const css = getComputedStyle(element);
    const result = {};
    if (Number(css.fontWeight) >= 600) result.bold = true;
    if (css.fontStyle === "italic") result.italic = true;
    for (let node = element; node !== editor; node = node.parentElement) {
      if (getComputedStyle(node).textDecorationLine.includes("underline")) {
        result.underline = true;
        break;
      }
    }
    const rgb = /^rgb\((\d+), (\d+), (\d+)\)$/.exec(css.color);
    if (rgb) {
      const color = "#" + rgb.slice(1).map(part => Number(part).toString(16).padStart(2, "0")).join("");
      if (color !== defaultTextColor) result.color = color;
    }
    return result;
  }
  function walk(element) {
    let started = false;
    let previousBlock = false;
    for (const child of element.childNodes) {
      if (child.nodeType === Node.TEXT_NODE && !child.data) continue;
      const block = editorBlocks.has(child.nodeName);
      if (started && (block || previousBlock)) append("\n");
      if (child.nodeType === Node.TEXT_NODE) append(child.data, marks(element));
      else if (child.nodeName === "BR") {
        // Browsers use a trailing BR to keep the caret visible on the final line.
        if (child.nextSibling) append("\n");
      } else if (child.nodeType === Node.ELEMENT_NODE) walk(child);
      else continue;
      started = true;
      previousBlock = block;
    }
  }
  walk(editor);
  return runs;
}

for (const field of document.querySelectorAll("[data-rich-field]")) {
  const editor = field.querySelector(".rich-area");
  const toolbar = field.querySelector(".rich-toolbar");
  const textarea = field.querySelector("textarea");
  const rich = field.querySelector("input[type=hidden]");
  const colorMenu = toolbar.querySelector("select");
  const actions = [...toolbar.querySelectorAll("[data-format]")];
  const commands = [...actions.map(button => button.dataset.format), "foreColor", "insertText"];
  if (!document.queryCommandSupported || !commands.every(command => document.queryCommandSupported(command))) continue;
  let range;

  function remember() {
    const selection = window.getSelection();
    if (!selection.rangeCount || !editor.contains(selection.anchorNode) || !editor.contains(selection.focusNode)) return;
    range = selection.getRangeAt(0).cloneRange();
    for (const button of actions) {
      if (button.hasAttribute("aria-pressed")) button.setAttribute("aria-pressed", document.queryCommandState(button.dataset.format));
    }
  }
  function sync() {
    const runs = readEditor(editor);
    textarea.value = runs.map(run => run.text).join("");
    rich.value = runs.some(run => editorMarks.some(mark => run[mark])) ? JSON.stringify(runs) : "";
  }
  function format(command, value = null) {
    editor.focus();
    if (range && editor.contains(range.commonAncestorContainer)) {
      const selection = window.getSelection();
      selection.removeAllRanges();
      selection.addRange(range);
    }
    document.execCommand(command, false, value);
    sync();
    remember();
  }

  editor.contentEditable = "true";
  editor.hidden = false;
  toolbar.hidden = false;
  textarea.hidden = true;
  rich.disabled = false;
  field.querySelector("label").addEventListener("click", event => { event.preventDefault(); editor.focus(); });
  document.addEventListener("selectionchange", remember);
  editor.addEventListener("input", sync);
  editor.addEventListener("compositionend", sync);
  editor.addEventListener("paste", event => {
    event.preventDefault();
    document.execCommand("insertText", false, event.clipboardData.getData("text/plain"));
  });
  editor.addEventListener("drop", event => event.preventDefault());
  for (const button of actions) {
    button.addEventListener("mousedown", event => event.preventDefault());
    button.addEventListener("click", () => format(button.dataset.format));
  }
  colorMenu.addEventListener("change", () => {
    format("foreColor", colorMenu.value);
    colorMenu.selectedIndex = 0;
  });
}

for (const zone of document.querySelectorAll(".drop-zone")) {
  const input = zone.querySelector("input");
  const form = input.form;
  const status = document.getElementById("attachments-status");
  const pending = document.getElementById("pending-attachments");
  const clear = document.getElementById("clear-pending-attachments");
  const removal = [...form.querySelectorAll("input[data-attachment-kind]")];
  const imageExtensions = new Set(zone.dataset.imageExtensions.split(","));
  const fileExtensions = new Set(zone.dataset.fileExtensions.split(","));
  const remainingImages = zone.querySelector("[data-remaining-images]");
  const remainingFiles = zone.querySelector("[data-remaining-files]");
  let selected = Array.from(input.files);
  let pastedImageCount = 0;

  function attachmentExtension(file) {
    return file.name.trim().toLowerCase().match(/\.[^.]+$/)?.[0];
  }

  function remainingSlots() {
    const remaining = {image:Number(zone.dataset.imageRemaining), file:Number(zone.dataset.fileRemaining)};
    for (const item of removal) if (item.checked) remaining[item.dataset.attachmentKind] += 1;
    return {image:Math.max(0, remaining.image), file:Math.max(0, remaining.file)};
  }

  function attachmentError(files) {
    const remaining = remainingSlots();
    let imageCount = 0;
    let fileCount = 0;
    let totalSize = 0;
    for (const file of files) {
      const extension = attachmentExtension(file);
      const image = imageExtensions.has(extension);
      if (!image && !fileExtensions.has(extension)) return "有檔案的格式不支援。";
      const maxSize = Number(image ? zone.dataset.imageSize : zone.dataset.fileSize);
      if (!file.size || file.size > maxSize) return "有檔案沒有內容或超過該格式的大小限制。";
      if (image) imageCount += 1;
      else fileCount += 1;
      totalSize += file.size;
    }
    if (imageCount > remaining.image) return "已超過可新增的圖片張數。可移除待上傳的圖片或勾選要替換的附件。";
    if (fileCount > remaining.file) return "已超過可新增的檔案數量。可移除待上傳的檔案或勾選要替換的附件。";
    if (totalSize >= Number(zone.dataset.uploadLimit)) return "一次上傳須低於 50 MB，請分次儲存。";
    return "";
  }
  function updateCapacity() {
    const remaining = remainingSlots();
    remainingImages.textContent = remaining.image;
    remainingFiles.textContent = remaining.file;
    input.accept = [
      ...(remaining.image ? imageExtensions : []),
      ...(remaining.file ? fileExtensions : []),
    ].join(",");
    input.disabled = !remaining.image && !remaining.file && !selected.length;
    status.textContent = attachmentError(selected) || (selected.length ? `待上傳 ${selected.length} 個附件。` : "");
  }
  for (const item of removal) item.addEventListener("change", updateCapacity);

  if (typeof DataTransfer !== "function") {
    input.addEventListener("change", () => { selected = Array.from(input.files); updateCapacity(); });
    updateCapacity();
    continue;
  }

  function renderPending(error = "") {
    const transfer = new DataTransfer();
    for (const file of selected) transfer.items.add(file);
    input.files = transfer.files;
    pending.replaceChildren();
    for (const [index, file] of selected.entries()) {
      const item = document.createElement("li");
      const remove = document.createElement("button");
      remove.type = "button";
      remove.textContent = "移除";
      remove.setAttribute("aria-label", `移除待上傳附件 ${file.name}`);
      remove.addEventListener("click", () => {
        selected.splice(index, 1);
        renderPending();
        const nextControl = pending.children[Math.min(index, selected.length - 1)]?.lastElementChild;
        (nextControl || input).focus();
      });
      item.append(document.createTextNode(file.name), remove);
      pending.append(item);
    }
    pending.hidden = !selected.length;
    clear.hidden = !selected.length;
    updateCapacity();
    if (error) status.textContent = [error, status.textContent].filter(Boolean).join(" ");
  }
  function select(files, warning = "") {
    const next = [...selected];
    for (const file of files) {
      if (!next.some(item => item.name === file.name && item.size === file.size && item.lastModified === file.lastModified)) next.push(file);
    }
    const error = attachmentError(next);
    if (!error) selected = next;
    renderPending([warning, error].filter(Boolean).join(" "));
  }

  document.addEventListener("paste", event => {
    const clipboard = event.clipboardData;
    const target = event.target;
    if (!clipboard || document.querySelector("dialog[open]")) return;
    const textField = target instanceof Element
      && (target.isContentEditable || target.closest("textarea, input:not([type=file])"));
    if (textField && clipboard.getData("text/plain")) return;

    const isImage = file => file && (file.type.startsWith("image/") || imageExtensions.has(attachmentExtension(file)));
    let images = Array.from(clipboard.files || []).filter(isImage);
    if (!images.length) {
      images = Array.from(clipboard.items || [], item => item.kind === "file" ? item.getAsFile() : null).filter(isImage);
    }
    if (!images.length) return;

    event.preventDefault();
    event.stopPropagation();
    const files = [];
    for (const image of images) {
      const mimeExtension = "." + image.type.split("/")[1];
      const extension = imageExtensions.has(mimeExtension) ? mimeExtension : attachmentExtension(image);
      if (imageExtensions.has(extension)) {
        files.push(new File([image], `貼上圖片-${++pastedImageCount}${extension}`, {type:image.type}));
      }
    }
    const warning = files.length === images.length ? "" : "有剪貼簿圖片的格式不支援，請使用 JPG、PNG、WebP 或 GIF。";
    select(files, warning);
  }, true);

  clear.addEventListener("click", () => { selected = []; renderPending(); input.focus(); });
  input.addEventListener("change", () => select([...input.files]));
  form.addEventListener("submit", event => {
    if (!["save", "submit"].includes(event.submitter?.value)) return;
    if (attachmentError(selected)) {
      event.preventDefault();
      updateCapacity();
      input.focus();
    }
  });
  zone.addEventListener("dragover", event => { event.preventDefault(); zone.dataset.dragging = "true"; });
  zone.addEventListener("dragleave", event => { if (!(event.relatedTarget instanceof Node) || !zone.contains(event.relatedTarget)) delete zone.dataset.dragging; });
  zone.addEventListener("drop", event => {
    event.preventDefault();
    delete zone.dataset.dragging;
    select([...event.dataTransfer.files]);
  });
  renderPending();
}
</script>
{% endif %}
"""


def remember_excel_preview(report_id, revision, rows):
    instant = time.monotonic()
    while EXCEL_PREVIEWS and (
        len(EXCEL_PREVIEWS) >= EXCEL_PREVIEW_COUNT
        or instant - next(iter(EXCEL_PREVIEWS.values()))[0] >= EXCEL_PREVIEW_AGE
    ):
        EXCEL_PREVIEWS.popitem(last=False)
    token = secrets.token_urlsafe(24)
    EXCEL_PREVIEWS[token] = (instant, session["user"], report_id, revision, rows)
    return token


def read_excel_preview(report_id, revision, token):
    cached = EXCEL_PREVIEWS.get(token)
    if not cached:
        raise ExcelImportError("找不到這次匯入，請重新上傳 Excel。")
    created, owner, target, original_revision, rows = cached
    if time.monotonic() - created >= EXCEL_PREVIEW_AGE:
        EXCEL_PREVIEWS.pop(token, None)
        raise ExcelImportError("這次匯入已逾時，請重新上傳 Excel。")
    if (owner, target, original_revision) != (session["user"], report_id, revision):
        raise ExcelImportError("這次匯入與目前的報告不符，請重新上傳 Excel。")
    return rows


EXCEL_OPTION_ALIASES = {
    "專案類別": {
        "研发": "研發", "rd": "研發", "rnd": "研發", "researchanddevelopment": "研發",
        "fae客诉": "FAE/客訴", "委外開發": "研發", "蘇州開發": "研發", "東莞開發": "研發",
    },
    "執行狀態": {
        "完成": "已完成", "結案": "已完成", "已結案": "已完成", "completed": "已完成",
        "進行中": "未完成", "处理中": "未完成", "處理中": "未完成",
        "pending": "未完成", "inprogress": "未完成",
        "暫停": "暫停開發", "暫停異常": "暫停開發", "onhold": "暫停開發",
    },
    "客戶狀態": {"入bom": "已導入", "已入bom": "已導入", "已送樣": "送樣中", "量產": "已量產"},
}


def excel_option(field, supplied):
    if field == "業務":
        supplied = normalize_sales_name(supplied)
    key = label_key(supplied)
    match = next((option for option in DROPDOWNS[field] if label_key(option) == key), None)
    if not match:
        match = EXCEL_OPTION_ALIASES.get(field, {}).get(key)
    if not match and field == "工程":
        places = re.findall(r"蘇州|苏州|東莞|东莞|台北|臺北", supplied)
        plants = {place.translate(str.maketrans("苏东臺", "蘇東台")) + "廠" for place in places}
        if len(plants) == 1:
            match = plants.pop()
    return match


def excel_field_values(data, row):
    values = row.values.copy()
    messages = []
    unmapped = {}
    supplied_type = values.pop("客戶類型", "")
    matches = customer_type_matches(supplied_type)
    from_project = not matches and not data.get("客戶類型")
    if from_project:
        description = " ".join(values.get(field, "") for field in ("專案名稱", "專案內容"))
        matches = customer_type_matches(description)
    if len(matches) == 1:
        values["客戶類型"] = matches[0]
        if from_project:
            messages.append(f"已依專案名稱或內容帶入客戶類型「{matches[0]}」，請核對。")
        elif search_key(supplied_type) != search_key(matches[0]):
            messages.append(f"已依 Excel 填寫內容對應至客戶類型「{matches[0]}」，請核對。")
    elif matches:
        messages.append(f"客戶類型可能是{'、'.join(matches)}，請手動選擇。")
    elif supplied_type and supplied_type != data.get("客戶類型"):
        messages.append("Excel 的「客戶類型」不在選單中，請手動選擇。")
    if supplied_type and "客戶類型" not in values:
        unmapped["客戶類型"] = supplied_type
    for field in DROPDOWNS:
        if field == "客戶類型":
            continue
        supplied = values.pop(field, "")
        if supplied:
            match = excel_option(field, supplied)
            if match:
                values[field] = match
                if field == "工程" and label_key(supplied) != label_key(match) and not data.get("工程負責"):
                    values.setdefault("工程負責", supplied)
            elif supplied != data.get(field):
                unmapped[field] = supplied
                messages.append(f"Excel 的「{field}」不在選單中，請手動選擇。")
    for field in (OPENING_DATE, "更新日期", "預計結案日期", FOLLOW_UP_DATE):
        if field not in values:
            continue
        date = calendar_date(values[field])
        if date:
            values[field] = date.isoformat()
        elif field == FOLLOW_UP_DATE:
            unmapped[field] = values.pop(field)
            messages.append("Excel 的下階段追蹤日期無法辨識，請手動選擇日期。")
    return values, messages, unmapped


def fill_excel_fields(data, row):
    values, messages, _ = excel_field_values(data, row)
    data.update(values)
    set_report_rich_text(data, report_rich_text(data))
    notes = " ".join(messages)
    return f"已從「{row.sheet}」第 {row.number} 列帶入 {len(values)} 個欄位。確認後可儲存草稿或提交報告。 {notes}".strip()


EXCEL_IMPORT_TEMPLATE = """
<section>
  <h1>匯入 Excel 報告</h1>
  {% if error %}<p role="alert">{{error}}</p>{% endif %}
  <p>辨識到的專案會直接存為草稿。可重傳原始 Excel，補齊先前匯入時缺漏的專案內容或進度說明。</p>
  <form method="post" enctype="multipart/form-data">
    """ + TOKEN + """
    <label>選擇 Excel 檔案
      <input name="excel" type="file" accept=".xlsx,.xlsm,.xls" required aria-describedby="excel-help">
    </label>
    <p id="excel-help" class="muted">每檔上限 {{excel_limit}} MB。所有工作表的專案會匯入目前登入的帳號。</p>
    <button>匯入專案到總覽</button>
    <a href="{{url_for('home', _anchor='reports-list')}}">返回總覽</a>
  </form>
</section>
"""


def render_excel_import(error="", status=200):
    return page(EXCEL_IMPORT_TEMPLATE, error=error, excel_limit=MAX_FILE_BYTES // MIB), status


def excel_import_key(values):
    return sha256(json.dumps(values, ensure_ascii=False, sort_keys=True).encode("utf-8")).hexdigest()


def previous_excel_key(values, existing, source):
    fields = [field for field in ("專案內容", "進度說明") if field in values]
    omissions = [(field,) for field in fields]
    if len(fields) == 2:
        omissions.append(tuple(fields))
    for omitted in omissions:
        key = excel_import_key({field: value for field, value in values.items() if field not in omitted})
        if key in existing and existing[key]["source"] == source:
            return existing[key]
    return None


def save_excel_reports(rows):
    owner = session["user"]
    imported = repaired = skipped = needs_review = 0
    with db(write=True) as connection:
        if not current_account(connection):
            abort(403)
        existing = {item["import_key"]: item for item in connection.execute(
            "SELECT id, source, json_extract(data, '$._excel_import_key') AS import_key FROM reports "
            "WHERE owner=? AND source LIKE 'Excel｜%'", (owner,),
        ) if item["import_key"]}
        seen = set(existing)
        for row in rows:
            key = excel_import_key(row.values)
            if key in seen:
                skipped += 1
                continue
            seen.add(key)
            source = f"Excel｜{row.sheet}!{row.number}"
            if previous := previous_excel_key(row.values, existing, source):
                original = connection.execute(
                    f"SELECT * FROM reports WHERE id=? AND {active_reports(connection)}", (previous["id"],),
                ).fetchone()
                if original:
                    data = json.loads(original["data"])
                    missing = {field: row.values[field] for field in ("專案內容", "進度說明")
                               if row.values.get(field) and not data.get(field)}
                    if missing:
                        data.update(missing)
                        record_report(connection, original["id"], data, original["state"], original["comment"], owner, source)
                        repaired += 1
                        continue
                skipped += 1
                continue
            data, _, unmapped = excel_field_values({}, row)
            if not data.get("專案名稱"):
                description = data.get("專案內容") or data["進度說明"]
                data["專案名稱"] = description.splitlines()[0].strip()[:65]
            if unmapped:
                raw = [f"Excel 原值｜{field}：{value}" for field, value in unmapped.items()]
                data["備註"] = "\n".join(filter(None, (data.get("備註"), *raw)))
                needs_review += 1
            data.update({"負責人員": owner, "_excel_import_key": key})
            record_report(connection, 0, data, "草稿", "", owner, source)
            imported += 1
    return imported, repaired, skipped, needs_review


@app.route("/reports/import-excel", methods=["GET", "POST"])
def import_reports():
    if request.method == "GET":
        return render_excel_import()
    try:
        rows = parse_excel(request.files.get("excel"), EXCEL_FIELDS)
    except ExcelImportError as error:
        return render_excel_import(str(error), 400)
    imported, repaired, skipped, needs_review = save_excel_reports(rows)
    messages = [f"已匯入 {imported} 筆專案為草稿。"]
    if repaired:
        messages.append(f"已補齊 {repaired} 筆既有專案的缺漏欄位。")
    progress_count = sum(bool(row.values.get("進度說明")) for row in rows)
    if progress_count:
        messages.append(f"Excel 中辨識到 {progress_count} 筆專案含進度說明。")
    else:
        messages.append("這份 Excel 未辨識到進度說明，請核對欄名及儲存格內容。")
    if skipped:
        messages.append(f"已略過 {skipped} 筆重複專案。")
    if needs_review:
        messages.append(f"{needs_review} 筆專案有欄位需要核對，Excel 原值已保留在備註。")
    flash(" ".join(messages))
    return redirect(url_for("home", _anchor="reports-list"), code=303)


def validate_report_fields(data, original_options):
    for field, options in DROPDOWNS.items():
        if data.get(field, "") not in ("", original_options[field], *options):
            raise ReportInputError(f"請從下拉選單選擇{field}。")
    if data.get(FOLLOW_UP_DATE):
        follow_up = calendar_date(data[FOLLOW_UP_DATE])
        if not follow_up:
            raise ReportInputError("請選擇有效的下階段追蹤日期。")
        data[FOLLOW_UP_DATE] = follow_up.isoformat()


def follow_up_prompt_enabled(data):
    execution = label_key(data.get("執行狀態"))
    normalized = EXCEL_OPTION_ALIASES["執行狀態"].get(execution, execution)
    return not data.get("_follow_up_reminder_disabled") and normalized not in ("已完成", "暫停開發")


@app.post("/reports/<int:report_id>/follow-up")
def save_follow_up(report_id):
    report = getreport(report_id)
    if report["owner"] != session["user"]:
        abort(403)
    data = json.loads(report["data"])
    if not follow_up_prompt_enabled(data):
        abort(409, "追蹤提醒已有更新，請重新載入專案。")
    action = request.form.get("action")
    if action == "date":
        date = calendar_date(request.form.get("date"))
        if not date:
            abort(400, "請選擇有效的下階段追蹤日期。")
        data[FOLLOW_UP_DATE] = date.isoformat()
        message = f"已將下階段追蹤日期設為 {date.isoformat()}。"
    elif action == "disable":
        data["_follow_up_reminder_disabled"] = True
        message = "已關閉這個專案在儲存後的追蹤日期提醒。"
    else:
        abort(400)
    apply_report_change(
        report_id, report, data, report_state(report["state"]), report["comment"], report["owner"], [],
    )
    flash(message)
    return redirect(url_for("edit", i=report_id), code=303)


@app.route("/edit/<int:i>", methods=["GET", "POST"])
def edit(i):
    report = getreport(i) if i else None
    data = json.loads(report["data"]) if report else {"負責人員": session["user"]}
    current_state = report_state(report["state"]) if report else "草稿"
    editable = not report or (current_state == "草稿" and report["owner"] == session["user"])
    migrate_opening_date(data)
    if "業務" in data:
        data["業務"] = normalize_sales_name(data["業務"])
    previous_due = calendar_date(data.get(FOLLOW_UP_DATE))
    original_options = {field: data.get(field, "") for field in DROPDOWNS}
    error = ""
    notice = ""
    excel_choices = []
    excel_token = ""
    removal_ids = set()
    if request.method == "POST":
        action = request.form.get("action")
        if not i and action == "import_excel":
            return import_reports()
        state = current_state
        comment = report["comment"] if report else ""
        owner = report["owner"] if report else session["user"]
        uploads = []
        removed = []
        if action in ("save", "submit", "import_excel", "apply_excel") and editable:
            removal_ids = set(request.form.getlist("remove_attachments"))
            if OPENING_DATE not in request.form and "日期" in request.form:
                data[OPENING_DATE] = request.form["日期"]
            update_report_fields(data, request.form)
        if action in ("import_excel", "apply_excel") and editable:
            revision = report["updated"] if report else None
            if report and request.form.get("revision") != revision:
                abort(409, "這份報告已有更新。請重新載入後再匯入。")
            try:
                if action == "import_excel":
                    excel_choices = parse_excel(request.files.get("excel"), EXCEL_FIELDS)
                    if len(excel_choices) == 1:
                        notice = fill_excel_fields(data, excel_choices[0])
                        excel_choices = []
                    else:
                        excel_token = remember_excel_preview(i, revision, excel_choices)
                        notice = f"Excel 有 {len(excel_choices)} 筆可匯入的資料。請選擇要帶入的一筆。"
                else:
                    excel_token = request.form.get("excel_token", "")
                    excel_choices = read_excel_preview(i, revision, excel_token)
                    row_id = request.form.get("excel_row", "")
                    if not row_id.isascii() or not row_id.isdecimal() or len(row_id) > 4 or int(row_id) >= len(excel_choices):
                        raise ExcelImportError("請選擇要帶入的資料列。")
                    notice = fill_excel_fields(data, excel_choices[int(row_id)])
                    EXCEL_PREVIEWS.pop(excel_token, None)
                    excel_choices = []
            except ExcelImportError as problem:
                error = str(problem)
        elif action in ("save", "submit") and editable:
            for field in REMOVED_FIELDS:
                data.pop(field, None)
            if "follow_up_preference" in request.form:
                if request.form.get("follow_up_enabled") == "1":
                    data.pop("_follow_up_reminder_disabled", None)
                else:
                    data["_follow_up_reminder_disabled"] = True
            try:
                validate_report_fields(data, original_options)
                attachments = data.get("_attachments", [])
                if not removal_ids.issubset(item["id"] for item in attachments):
                    raise ReportInputError("要移除的附件不在這份報告中，請重新載入後再試。")
                retained = [item for item in attachments if item["id"] not in removal_ids]
                uploads = pending_attachments(retained)
                if removal_ids:
                    removed = [item for item in attachments if item["id"] in removal_ids]
                    if retained:
                        data["_attachments"] = retained
                    else:
                        data.pop("_attachments", None)
            except ReportInputError as problem:
                error = str(problem)
            state = "完成" if action == "submit" else "草稿"
        elif action == "reopen" and report and owner == session["user"] and state == "完成":
            state = "草稿"
        else:
            abort(403)
        if not error and action not in ("import_excel", "apply_excel"):
            report_id = apply_report_change(i, report, data, state, comment, owner, uploads, removed=removed)
            if action in ("save", "submit"):
                if removed:
                    flash(f"已移除 {len(removed)} 個附件。")
                due = calendar_date(data.get(FOLLOW_UP_DATE))
                if follow_up_prompt_enabled(data) and (not due or due == previous_due):
                    return redirect(url_for("edit", i=report_id, follow_up="ask"), code=303)
                flash("報告已儲存。")
            return redirect(url_for("edit", i=report_id), code=303)

    with db() as connection:
        history = connection.execute("SELECT * FROM history WHERE report=? ORDER BY id DESC", (i,)).fetchall()
    history = [
        (entry, json.dumps({key: value for key, value in report_values(json.loads(entry["data"])).items() if value}, ensure_ascii=False, indent=2))
        for entry in history
    ]
    attachments = data.get("_attachments", [])
    attachment_counts = Counter(item["kind"] for item in attachments)
    removal_counts = Counter(item["kind"] for item in attachments if item["id"] in removal_ids)
    slots = {kind: limit - attachment_counts[kind] for kind, (limit, _) in ATTACHMENT_LIMITS.items()}
    remaining = {kind: max(0, slots[kind] + removal_counts[kind]) for kind in slots}
    image_extensions = sorted(IMAGE_EXTENSIONS)
    document_extensions = list(DOCUMENT_TYPES)
    follow_up_step = request.args.get("follow_up") if request.method == "GET" else None
    if not (report and report["owner"] == session["user"] and follow_up_prompt_enabled(data)
            and follow_up_step in ("ask", "date", "disable")):
        follow_up_step = None
    return page(
        EDIT_TEMPLATE, i=i, r=report, d=data, fields=EDIT_FIELDS, editable=editable,
        rich_fields=RICH_FIELDS, rich_text=report_rich_text(data),
        current_state=current_state, report_state=report_state, hist=history,
        dropdowns=DROPDOWNS, original_options=original_options, follow_up_field=FOLLOW_UP_DATE,
        error=error, mib=MIB,
        images=[item for item in attachments if item["kind"] == "image"],
        documents=[item for item in attachments if item["kind"] == "file"],
        removal_ids=removal_ids, slots=slots, remaining=remaining,
        attachment_limits=ATTACHMENT_LIMITS, upload_limit=REPORT_UPLOAD_LIMIT,
        image_extensions=image_extensions, document_extensions=document_extensions,
        accepted_attachments=image_extensions + document_extensions,
        notice=notice, excel_choices=excel_choices, excel_token=excel_token, excel_limit=MAX_FILE_BYTES // MIB,
        follow_up_step=follow_up_step, current_follow_up=calendar_date(data.get(FOLLOW_UP_DATE)),
        messages=get_flashed_messages(),
    ), (400 if error else 200)


@app.get("/reports/<int:report_id>/attachments/<attachment_id>")
def report_attachment(report_id, attachment_id):
    report = getreport(report_id)
    attachments = json.loads(report["data"]).get("_attachments", [])
    item = next((item for item in attachments if item["id"] == attachment_id), None)
    if not item:
        abort(404)
    try:
        content = store.read_attachment(item["file"])
    except FileNotFoundError:
        abort(404)
    return send_file(
        io.BytesIO(content), mimetype=item["mime"], download_name=item["name"],
        as_attachment=item["kind"] != "image",
    )


def append_literal(sheet, values):
    sheet.append(values)
    for cell in sheet[sheet.max_row]:
        if isinstance(cell.value, str):
            cell.data_type = "s"


def manager_sheets(workbook, reports, selected_columns):
    if "客戶名稱" in selected_columns:
        customers = workbook.create_sheet("客戶統計")
        customers.append(["客戶名稱", "報告數"])
        for name, count in customer_statistics(reports).most_common():
            append_literal(customers, [name, count])

    dimensions = ["客戶名稱", "客戶類型", "執行狀態"]
    if set(dimensions).issubset(selected_columns):
        analysis = workbook.create_sheet("客戶分析")
        analysis.append([*dimensions, "報告數"])
        groups = Counter(tuple(data.get(k, "").strip() for k in dimensions) for _, data in reports)
        for key, count in sorted(groups.items()):
            append_literal(analysis, [*key, count])

    columns = ["客戶名稱", "專案名稱"]
    if {"系統編號", *columns}.issubset(selected_columns):
        sales = workbook.create_sheet("業績對應")
        sales.append(["系統編號", *columns])
        for row, data in reports:
            append_literal(sales, [row["id"], *(data.get(k, "") for k in columns)])


EXPORT_DATE_FIELDS = (OPENING_DATE, "更新日期", "預計結案日期", FOLLOW_UP_DATE)
EXPORT_METADATA_FIELDS = ("系統編號", "帳號", "報告狀態", "來源", "系統更新時間")
EXPORT_COLUMNS = (*FIELDS, *EXPORT_METADATA_FIELDS)
MONTHLY_EXPORT_COLUMNS = (*EXPORT_COLUMNS, "報告月份")
EXPORT_LONG_FIELDS = ("專案內容", "進度說明", "備註", "圖", "來源")
EXPORT_WIDTHS = {"圖": 39.6, "備註": 24, "來源": 28, "系統更新時間": 35}
EXPORT_WRAPPED_FIELDS = (*RICH_FIELDS, "專案名稱", "備註", "圖")
EXCEL_ROW_HEIGHT = 409


@cache
def export_layout():
    template = openpyxl.load_workbook(ROOT / "report_layout.xltx")
    # The numbered template tabs contain only styles. The deployment supplies the account order.
    accounts = os.environ.get("TDL_EXPORT_PROFILE_ORDER", "").split(",")
    profiles = {
        account.strip().casefold(): sheet
        for account, sheet in zip(accounts, template)
        if account.strip()
    }
    return template, profiles


def export_style(cell, sample):
    cell.font = copy(sample.font)
    cell.fill = copy(sample.fill)
    cell.border = copy(sample.border)
    cell.alignment = copy(sample.alignment)
    cell.number_format = sample.number_format


def wrapped_lines(text, width, font_size):
    capacity = max(1, (width - 2) * 11 / font_size)
    lines = 0
    for line in text.split("\n"):
        units = sum(2 if unicodedata.east_asian_width(char) in ("W", "F") else 1 for char in line)
        lines += max(1, ceil(units / capacity))
    return lines


def set_excel_text(cell, text, runs=(), start=0):
    if not text:
        cell.value = None
        return
    if not runs:
        cell.value = text
        cell.data_type = "s"
        return
    parts = []
    position = 0
    end = start + len(text)
    base = cell.font
    for run in runs:
        finish = position + len(run["text"])
        chunk = run["text"][max(0, start - position):min(finish, end) - position] if finish > start else ""
        if chunk:
            color = "FF" + run["color"][1:] if run.get("color") else base.color
            parts.append(TextBlock(InlineFont(
                rFont=base.name, sz=base.sz, family=base.family, color=color,
                b=run.get("bold", base.b), i=run.get("italic", base.i),
                u="single" if run.get("underline") else base.u,
            ), chunk))
        if finish >= end:
            break
        position = finish
    cell.value = CellRichText(parts)


def excel_cell_text(text):
    prefix = text.encode("utf-16-le")[:65534].decode("utf-16-le", errors="ignore")
    if prefix.count("\n") > 253:
        prefix = "\n".join(prefix.split("\n", 254)[:254])
    return prefix


def excel_text_chunks(text):
    start = breaks = 0
    for index, char in enumerate(text):
        if index - start == 480 or breaks == 12:
            yield start, text[start:index]
            start, breaks = index, 0
        breaks += char == "\n"
    if start < len(text):
        yield start, text[start:]


def write_full_text_sheet(workbook, overflow, *, show_report_id=True):
    if not overflow:
        return None
    sheet = workbook.create_sheet("完整文字")
    sheet.append(["報告編號" if show_report_id else "報告位置", "欄位", "分段", "全文"])
    for cell, width in zip(sheet[1], (16, 20, 10, 108)):
        cell.font = openpyxl.styles.Font(bold=True, color="FFFFFF")
        cell.fill = openpyxl.styles.PatternFill("solid", fgColor="23466D")
        sheet.column_dimensions[cell.column_letter].width = width
    sheet.freeze_panes = "D2"
    locations = {}
    for source, report_id, label, text, runs in overflow:
        key = (report_id, label)
        if key not in locations:
            locations[key] = sheet.max_row + 1
            for part, (start, chunk) in enumerate(excel_text_chunks(text), 1):
                identifier = report_id if show_report_id else f"{source.parent.title}!{source.coordinate}"
                sheet.append([identifier, label, part])
                cell = sheet.cell(sheet.max_row, 4)
                cell.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
                set_excel_text(cell, chunk, runs, start)
                sheet.row_dimensions[cell.row].height = wrapped_lines(chunk, 108, 11) * 16 + 5
        target = openpyxl.utils.quote_sheetname(sheet.title)
        source.hyperlink = Hyperlink(
            ref=source.coordinate, location=f"{target}!D{locations[key]}", tooltip="點擊查看完整文字",
        )
    sheet.auto_filter.ref = sheet.dimensions
    return sheet


def cache_excel_picture(file, image_cache, directory, content=None):
    if file not in image_cache:
        try:
            if content is None:
                content = store.read_attachment(file)
            with Image.open(io.BytesIO(content), formats=list(IMAGE_TYPES)) as original:
                image = ImageOps.exif_transpose(original)
                image.thumbnail((1280, 1280), Image.Resampling.LANCZOS)
                if image.mode not in ("RGB", "RGBA", "L", "LA", "P"):
                    image = image.convert("RGBA" if "A" in image.getbands() else "RGB")
                filename = Path(directory) / f"{len(image_cache)}.png"
                image.save(filename, format="PNG")
        except (OSError, SyntaxError, Image.DecompressionBombError):
            filename = None
        image_cache[file] = filename
    return image_cache[file]


def write_excel_pictures(sheet, cell, pictures, width, font_size):
    if not pictures:
        return 0, None
    captions = str(cell.value or "")
    unavailable = [name for name, filename in pictures if filename is None]
    if unavailable:
        captions = "\n".join(filter(None, (captions, *(f"無法讀取圖片｜{name}" for name in unavailable))))
    files = [filename for _, filename in pictures if filename is not None]
    caption_height = wrapped_lines(captions, width, font_size) * (font_size + 4) + 5
    full_caption = None
    if caption_height > 125:
        full_caption = captions
        captions = f"{len(pictures)} 張圖片，點擊查看完整檔名"
        if unavailable:
            captions += f"（{len(unavailable)} 張無法讀取）"
        caption_height = wrapped_lines(captions, width, font_size) * (font_size + 4) + 5
    set_excel_text(cell, captions)
    if not files:
        return caption_height, full_caption
    alignment = copy(cell.alignment)
    alignment.vertical = "bottom"
    cell.alignment = alignment
    columns = min(2, len(files))
    rows = ceil(len(files) / columns)
    gap = 7
    slot_width = (int(width * 7) - gap * (columns + 1)) // columns
    slot_height = min(149, int((EXCEL_ROW_HEIGHT - caption_height) / .75 - gap * (rows + 1)) // rows)
    for index, filename in enumerate(files):
        image = ExcelImage(str(filename))
        scale = min(slot_width / image.width, slot_height / image.height, 1)
        col, row = index % columns, index // columns
        left = gap + col * (slot_width + gap)
        top = gap + row * (slot_height + gap)
        right = left + max(1, int(image.width * scale))
        bottom = top + max(1, int(image.height * scale))
        image.anchor = TwoCellAnchor(
            editAs="twoCell",
            _from=AnchorMarker(
                col=cell.column - 1, row=cell.row - 1,
                colOff=pixels_to_EMU(left), rowOff=pixels_to_EMU(top),
            ),
            to=AnchorMarker(
                col=cell.column - 1, row=cell.row - 1,
                colOff=pixels_to_EMU(right), rowOff=pixels_to_EMU(bottom),
            ),
        )
        sheet.add_image(image)
    return caption_height + pixels_to_points(rows * slot_height + gap * (rows + 1)), full_caption


def write_report_table(sheet, reports, layout, monthly=False, *, prepared, overflow,
                       admin_summary=False, selected_columns=None, use_update_date=False):
    columns = {cell.value: cell.column for cell in layout[1]}
    headers = list(columns)
    headers.extend(field for field in FIELDS if field not in columns)
    if admin_summary:
        headers.remove("圖")
        headers.insert(headers.index("客戶名稱") + 1, "圖")
        with_pictures = {
            report_id for report_id, (_, pictures) in prepared.items()
            if any(filename for _, filename in pictures)
        }
        reports = sorted(reports, key=lambda entry: entry[0]["id"] not in with_pictures)
    headers.extend(EXPORT_METADATA_FIELDS)
    if monthly:
        headers.append("報告月份")
    if selected_columns is not None:
        headers = [label for label in headers if label in selected_columns]
    sheet.append(headers)
    sheet.sheet_view.zoomScale = layout.sheet_view.zoomScale
    sheet.sheet_view.showGridLines = layout.sheet_view.showGridLines
    sheet.sheet_format.defaultRowHeight = layout.sheet_format.defaultRowHeight
    sheet.row_dimensions[1].height = layout.row_dimensions[1].height
    sheet.freeze_panes = (layout.freeze_panes or "A2") if len(headers) > 1 else "A2"

    body_columns = []
    for header in sheet[1]:
        label = header.value
        sample_col = columns.get(label)
        export_style(header, layout.cell(1, sample_col or 1))
        fallback_col = columns["進度說明" if label in EXPORT_LONG_FIELDS else "專案名稱"]
        width = (
            layout.column_dimensions[layout.cell(1, sample_col).column_letter].width
            if sample_col else EXPORT_WIDTHS.get(label, 20)
        )
        sheet.column_dimensions[header.column_letter].width = width
        if reports:
            body = sheet.cell(2, header.column)
            export_style(body, layout.cell(2, sample_col or fallback_col))
            if label in EXPORT_WRAPPED_FIELDS:
                alignment = copy(body.alignment)
                alignment.wrap_text = True
                alignment.vertical = "top"
                body.alignment = alignment
            if label in EXPORT_DATE_FIELDS:
                body.number_format = "yyyy/mm/dd"
            # All body cells in a column reuse a style already registered in this workbook.
            body_columns.append((label, body._style, width, body.alignment.wrap_text, body.font.sz or 11))

    for row_number, (report, data) in enumerate(reports, 2):
        styles, pictures = prepared[report["id"]]
        values = {
            **data, "系統編號": report["id"], "帳號": report["owner"],
            "報告狀態": report_state(report["state"]), "來源": report["source"],
            "系統更新時間": report["updated"],
        }
        for label in EXPORT_DATE_FIELDS:
            raw = data.get(label, "")
            values[label] = calendar_date(raw) or raw
        if use_update_date:
            update_date = report_update_date(report, data)
            values["更新日期"] = update_date or values["更新日期"]
            if monthly:
                values["報告月份"] = update_date.isoformat()[:7] if update_date else ""
        elif monthly:
            values["報告月份"] = report_month(report, data)
        height = sheet.sheet_format.defaultRowHeight
        for index, (label, style, width, wrap, font_size) in enumerate(body_columns, 1):
            cell = sheet.cell(row_number, index)
            cell._style = style
            value = values.get(label, "")
            if not isinstance(value, str):
                cell.value = value
                continue
            text = report_newlines(value)
            visible = excel_cell_text(text)
            runs = styles.get(label, ())
            set_excel_text(cell, visible, runs)
            if label == "圖" and pictures:
                picture_height, full_caption = write_excel_pictures(sheet, cell, pictures, width, font_size)
                height = max(height, picture_height)
                if full_caption:
                    overflow.append((cell, report["id"], label, full_caption, ()))
            elif wrap:
                required = wrapped_lines(text, width, font_size) * (font_size + 5) + 5
                height = max(height, required)
                if label in EXPORT_WRAPPED_FIELDS and (visible != text or required > EXCEL_ROW_HEIGHT):
                    overflow.append((cell, report["id"], label, text, runs))
        sheet.row_dimensions[row_number].height = min(EXCEL_ROW_HEIGHT, height)
    sheet.auto_filter.ref = sheet.dimensions


def excel_report_parts(data, image_cache, directory, *, include_images=True):
    pictures = [
        (item["name"], cache_excel_picture(item["file"], image_cache, directory))
        for item in data.get("_attachments", []) if item["kind"] == "image"
    ] if include_images else []
    return report_rich_text(data), pictures


def write_report_sheets(workbook, reports, directory, summary=None, monthly=False, *,
                        admin_summary=False, selected_columns=None):
    template, profiles = export_layout()
    workbook.loaded_theme = template.loaded_theme
    default_layout = template["5"]
    image_cache = {}
    include_images = selected_columns is None or "圖" in selected_columns
    prepared = {
        report["id"]: excel_report_parts(json.loads(report["data"]), image_cache, directory,
                                         include_images=include_images)
        for report, _ in reports
    }
    overflow = []
    if summary is not None:
        write_report_table(
            summary, reports, default_layout, prepared=prepared, overflow=overflow, admin_summary=admin_summary,
            selected_columns=selected_columns, use_update_date=True,
        )
    personnel = {}
    for report, data in reports:
        personnel.setdefault(report["owner"], []).append((report, data))
    sheets = []
    layouts = {
        owner: profiles.get((rows[0][0]["export_profile"] or owner).casefold())
        for owner, rows in personnel.items()
    }
    ordered_owners = sorted(personnel, key=lambda owner: int(layouts[owner].title) if layouts[owner] else 10)
    for owner in ordered_owners:
        rows = personnel[owner]
        display = rows[0][0]["owner_display"] or owner
        title = re.sub(r"[\\/*?:\[\]]", "_", display)[:28].strip("'") or "使用者"
        sheet = workbook.create_sheet(title)
        write_report_table(
            sheet, rows, layouts[owner] or default_layout, monthly, prepared=prepared, overflow=overflow,
            selected_columns=selected_columns, use_update_date=True,
        )
        sheets.append(sheet)
    if monthly and not sheets:
        sheet = workbook.create_sheet("無符合資料")
        write_report_table(sheet, [], default_layout, monthly, prepared=prepared, overflow=overflow,
                           selected_columns=selected_columns, use_update_date=True)
        return [sheet]
    if detail := write_full_text_sheet(
        workbook, overflow, show_report_id=selected_columns is None or "系統編號" in selected_columns,
    ):
        sheets.append(detail)
    return sheets


def preserve_excel_rich_text(string, tag):
    # Separate whitespace-only runs can make Excel reject rich text. Attach them to
    # adjacent text while retaining every character and the visible runs' formatting.
    runs = string.findall(f"{tag}r")
    if runs and all(not (run.find(f"{tag}t").text or "").strip() for run in runs):
        text = "".join(run.find(f"{tag}t").text or "" for run in runs)
        for run in runs:
            string.remove(run)
        etree.SubElement(string, f"{tag}t").text = text
    else:
        for run in runs:
            value = run.find(f"{tag}t").text or ""
            if value.strip():
                continue
            if (previous := run.getprevious()) is not None:
                text = previous.find(f"{tag}t")
                text.text = (text.text or "") + value
            elif (following := run.getnext()) is not None:
                text = following.find(f"{tag}t")
                text.text = value + (text.text or "")
            string.remove(run)
    for text in string.iter(f"{tag}t"):
        if text.text and text.text.strip() != text.text:
            text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


def write_compatible_excel(original, result):
    """Use a shared string table for Excel interoperability, including rich text runs."""
    spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    content_type = "http://schemas.openxmlformats.org/package/2006/content-types"
    relationships = "http://schemas.openxmlformats.org/package/2006/relationships"
    string_relationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings"
    tag = f"{{{spreadsheet}}}"
    strings = etree.Element(f"{tag}sst", nsmap={None: spreadsheet})
    indices = {}
    count = 0

    with ZipFile(original) as source, ZipFile(result, "w", ZIP_DEFLATED) as target:
        for info in source.infolist():
            name = info.filename
            if name.startswith("xl/worksheets/sheet") and name.endswith(".xml"):
                sheet = etree.fromstring(source.read(info))
                for cell in sheet.iter(f"{tag}c"):
                    if cell.get("t") != "inlineStr":
                        continue
                    inline = cell.find(f"{tag}is")
                    if inline is None:
                        cell.attrib.pop("t")
                        continue
                    preserve_excel_rich_text(inline, tag)
                    inline.tag = f"{tag}si"
                    key = etree.tostring(inline, with_tail=False)
                    if key not in indices:
                        indices[key] = len(strings)
                        strings.append(copy(inline))
                    value = etree.Element(f"{tag}v")
                    value.text = str(indices[key])
                    cell.replace(inline, value)
                    cell.set("t", "s")
                    count += 1
                target.writestr(copy(info), etree.tostring(sheet, encoding="UTF-8"))
            elif name not in ("[Content_Types].xml", "xl/_rels/workbook.xml.rels"):
                with source.open(info) as file, target.open(copy(info), "w") as output:
                    copyfileobj(file, output)

        content_types = etree.fromstring(source.read("[Content_Types].xml"))
        workbook_rels = etree.fromstring(source.read("xl/_rels/workbook.xml.rels"))
        if count:
            strings.set("count", str(count))
            strings.set("uniqueCount", str(len(strings)))
            target.writestr("xl/sharedStrings.xml", etree.tostring(strings, encoding="UTF-8", xml_declaration=True, standalone=True))
            etree.SubElement(content_types, f"{{{content_type}}}Override", PartName="/xl/sharedStrings.xml",
                             ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml")
            ids = {relation.get("Id") for relation in workbook_rels}
            number = len(ids) + 1
            while f"rId{number}" in ids:
                number += 1
            etree.SubElement(workbook_rels, f"{{{relationships}}}Relationship",
                             Id=f"rId{number}", Type=string_relationship, Target="sharedStrings.xml")
        target.writestr("[Content_Types].xml", etree.tostring(content_types, encoding="UTF-8"))
        target.writestr("xl/_rels/workbook.xml.rels", etree.tostring(workbook_rels, encoding="UTF-8"))


def save_compatible_workbook(workbook, result):
    with tempfile.TemporaryFile() as original:
        workbook.save(original)
        original.seek(0)
        write_compatible_excel(original, result)


def send_workbook(workbook, filename, report_sheets):
    for sheet in workbook:
        if sheet in report_sheets:
            continue
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for cell in sheet[1]:
            cell.font = openpyxl.styles.Font(bold=True, color="FFFFFF")
            cell.fill = openpyxl.styles.PatternFill("solid", fgColor="23466D")
            sheet.column_dimensions[cell.column_letter].width = 55 if cell.value in ("專案內容", "進度說明") else 20
        for row in sheet.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
    result = tempfile.TemporaryFile()
    try:
        save_compatible_workbook(workbook, result)
        length = result.tell()
        result.seek(0)
        response = send_file(result, download_name=filename, as_attachment=True)
        response.content_length = length
        return response
    except Exception:
        result.close()
        raise


def backup_snapshot():
    with db() as connection:
        account = current_account(connection)
        if not account:
            abort(403)
        owner = account["name"]
        active = active_reports(connection)
        reports = connection.execute(
            report_export_query(connection) + f" WHERE reports.owner=? AND {active} ORDER BY reports.id", (owner,),
        ).fetchall()
        history = connection.execute(
            f"SELECT history.* FROM history JOIN reports ON reports.id=history.report WHERE reports.owner=? AND {active} ORDER BY history.id",
            (owner,),
        ).fetchall()
    return account, reports, history


def backup_report_data(data, paths):
    exported = dict(data)
    if "_attachments" in exported:
        exported["_attachments"] = [
            {
                **{key: item[key] for key in ("id", "kind", "name", "mime")},
                "backup_path": paths.get(item["id"]),
            }
            for item in exported["_attachments"]
        ]
    return exported


def write_personal_backup(archive, account, reports, history, stamp, directory):
    owner = account["name"]
    manifest = {
        "format_version": 1,
        "exported_at": stamp.isoformat(),
        "account": {"name": owner, "display": account["display"]},
        "reports": [],
        "history": [],
    }
    excel_rows = []
    attachment_paths = {}
    image_cache = {}
    prepared = {}
    for report in reports:
        data = json.loads(report["data"])
        paths = {}
        for index, item in enumerate(data.get("_attachments", []), 1):
            safe_name = re.sub(r'[<>:"|?*]', "_", attachment_name(item["name"])).strip(". ") or "附件"
            path = f"附件/{report['id']}/{index}_{safe_name}"
            content = store.read_attachment(item["file"])
            archive.writestr(path, content, compress_type=ZIP_STORED)
            if item["kind"] == "image":
                cache_excel_picture(item["file"], image_cache, directory, content)
            paths[item["id"]] = path
        attachment_paths[report["id"]] = paths
        excel_rows.append((report, report_values(data)))
        prepared[report["id"]] = excel_report_parts(data, image_cache, directory)
        entry = {key: report[key] for key in ("id", "owner", "state", "comment", "source", "updated")}
        entry["data"] = backup_report_data(data, paths)
        manifest["reports"].append(entry)
    for change in history:
        entry = dict(change)
        entry["data"] = backup_report_data(json.loads(change["data"]), attachment_paths[change["report"]])
        manifest["history"].append(entry)

    workbook = openpyxl.Workbook()
    template, profiles = export_layout()
    workbook.loaded_theme = template.loaded_theme
    sheet = workbook.active
    sheet.title = "個人工作報告"
    layout = profiles.get((account.get("export_profile") or owner).casefold(), template["5"])
    overflow = []
    write_report_table(sheet, excel_rows, layout, prepared=prepared, overflow=overflow)
    write_full_text_sheet(workbook, overflow)
    excel = Path(directory) / "工作報告.xlsx"
    with excel.open("wb") as result:
        save_compatible_workbook(workbook, result)
    archive.write(excel, "工作報告.xlsx", compress_type=ZIP_STORED)
    archive.writestr("報告與歷程.json", json.dumps(manifest, ensure_ascii=False, indent=2).encode("utf-8"))


@app.get("/backup")
def backup():
    account, reports, history = backup_snapshot()
    stamp = datetime.datetime.now(TAIPEI)
    result = tempfile.TemporaryFile()
    try:
        with tempfile.TemporaryDirectory(prefix="tdl-backup-excel-") as directory, ZipFile(result, "w", ZIP_DEFLATED) as archive:
            write_personal_backup(archive, account, reports, history, stamp, directory)
        length = result.tell()
        result.seek(0)
        response = send_file(
            result, mimetype="application/zip", as_attachment=True,
            download_name=f"TDL_個人備份_{stamp:%Y%m%d_%H%M%S}.zip",
        )
        response.content_length = length
        return response
    except FileNotFoundError:
        result.close()
        return page("<section><p>有附件暫時無法讀取，請稍後重新備份或聯絡管理員。</p></section>"), 409
    except Exception:
        result.close()
        raise


EXPORT_OPTIONS_TEMPLATE = """
<style>
  .export-settings{max-width:960px;margin:16px auto}
  .export-settings fieldset{border:1px solid #dce5ed;border-radius:8px;padding:16px;margin:18px 0;min-width:0}
  .export-settings legend{font-size:17px;font-weight:600;padding:0 6px}
  .export-fields{display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:8px 14px}
  .export-fields label{display:flex;align-items:center;gap:9px;margin:0;padding:8px;border-radius:5px;background:#f1f5f9;cursor:pointer}
  .export-fields input{width:auto;margin:0;accent-color:#245d98}
  .export-controls{display:flex;align-items:center;flex-wrap:wrap;gap:10px;margin:0 0 12px}
  .export-controls .secondary{background:#e8eff6;color:#18324b}
  .export-error{color:#a12222;font-weight:600}
</style>
<section class="export-settings" aria-labelledby="export-title">
  <h2 id="export-title">{{'Excel 月報設定' if monthly else '匯出 Excel 設定'}}</h2>
  {% if error %}<p class="export-error" role="alert">{{error}}</p>{% endif %}
  <form method="get" action="{{url_for('monthly_report' if monthly else 'export')}}">
    <input type="hidden" name="select_columns" value="1">
    {% for key, value in filters.items() if key not in ('from_month','to_month') %}
      <input type="hidden" name="{{key}}" value="{{value}}">
    {% endfor %}
    <fieldset>
      <legend>更新日期範圍</legend>
      <div class="grid">
        <label>起始月份<input type="month" name="from_month" value="{{filters.get('from_month','')}}"></label>
        <label>結束月份<input type="month" name="to_month" value="{{filters.get('to_month','')}}"></label>
      </div>
      <p class="muted">依報告的更新日期篩選，未填或無效時採系統更新時間。{{'兩欄留空使用本月，只填一欄則匯出該月份。' if monthly else '留空可匯出不限月份的報告。'}}</p>
      {% if extra_filters %}<p class="muted">已套用總覽的人員、關鍵字或報告狀態篩選條件。</p>{% endif %}
    </fieldset>
    <fieldset>
      <legend>選擇匯出欄位</legend>
      <div class="export-controls">
        <button type="button" class="secondary" id="export-select-all">全選</button>
        <button type="button" class="secondary" id="export-clear-all">取消全選</button>
        <span id="export-count" aria-live="polite">已選 {{selected|length}} 個欄位</span>
      </div>
      <div class="export-fields" id="export-fields">
        {% for column in columns %}
          <label><input type="checkbox" name="columns" value="{{column}}" {% if column in selected %}checked{% endif %}>{{column}}</label>
        {% endfor %}
      </div>
      <p class="muted">欄位設定套用至報告工作表。{% if manager and not monthly %}統計工作表依所選欄位產生。{% elif not manager %}匯出範圍為你的個人報告。{% endif %}</p>
    </fieldset>
    <div class="export-controls">
      <button type="submit">{{'下載 Excel 月報' if monthly else '下載 Excel'}}</button>
      <a href="{{url_for('home', **filters)}}">返回總覽</a>
    </div>
  </form>
</section>
<script nonce="{{g.csp_nonce}}">
  const fields = [...document.querySelectorAll('#export-fields input')];
  const count = document.getElementById('export-count');
  const updateCount = () => { count.textContent = `已選 ${fields.filter(field => field.checked).length} 個欄位`; };
  document.getElementById('export-select-all').addEventListener('click', () => {
    fields.forEach(field => { field.checked = true; }); updateCount();
  });
  document.getElementById('export-clear-all').addEventListener('click', () => {
    fields.forEach(field => { field.checked = false; }); updateCount();
  });
  fields.forEach(field => field.addEventListener('change', updateCount));
</script>
"""


def render_export_options(selected, error="", *, monthly=False):
    manager = admin()
    filters = overview_filters(manager)
    for key in ("from_month", "to_month"):
        if request.args.get(key):
            filters[key] = request.args[key]
    return page(
        EXPORT_OPTIONS_TEMPLATE, columns=MONTHLY_EXPORT_COLUMNS if monthly else EXPORT_COLUMNS,
        selected=selected, filters=filters, manager=manager, monthly=monthly,
        extra_filters=any(key not in ("from_month", "to_month") for key in filters), error=error,
    ), (400 if error else 200)


@app.get("/export/options")
def export_options():
    return render_export_options(set(EXPORT_COLUMNS))


@app.get("/monthly-report/options")
def monthly_report_options():
    return render_export_options(set(MONTHLY_EXPORT_COLUMNS), monthly=True)


def export_excel(monthly=False):
    manager = admin()
    available_columns = set(MONTHLY_EXPORT_COLUMNS if monthly else EXPORT_COLUMNS)
    selected_columns = available_columns
    if request.args.get("select_columns") == "1":
        selected_columns = set(request.args.getlist("columns"))
        if not selected_columns or not selected_columns.issubset(available_columns):
            return render_export_options(
                selected_columns.intersection(available_columns), "請至少選擇一個有效的匯出欄位。", monthly=monthly,
            )
    try:
        months = month_range(monthly=monthly)
    except ValueError as error:
        return render_export_options(selected_columns, str(error), monthly=monthly)
    reports = filter_reports(accessible_reports(), months, update_date=True)
    reports.sort(key=lambda entry: (
        report_update_date(*entry) or datetime.date.min, entry[0]["id"],
    ), reverse=True)
    with tempfile.TemporaryDirectory(prefix="tdl-report-excel-") as directory:
        workbook = openpyxl.Workbook()
        if monthly:
            workbook.remove(workbook.active)
            sheets = write_report_sheets(workbook, reports, directory, monthly=True, selected_columns=selected_columns)
            start, end = months
            period = start if start == end else f"{start}_{end}"
            return send_workbook(workbook, f"TDL_月報_{period}.xlsx", sheets)

        summary = workbook.active
        summary.title = "匯總"
        sheets = write_report_sheets(
            workbook, reports, directory, summary=summary, admin_summary=manager, selected_columns=selected_columns,
        )
        if manager:
            manager_sheets(workbook, reports, selected_columns)
        return send_workbook(workbook, "RD_reports.xlsx", [summary, *sheets])


@app.get("/export")
def export():
    return export_excel()


@app.get("/monthly-report")
def monthly_report():
    return export_excel(monthly=True)


@app.get("/monthly-kpi")
def monthly_kpi():
    if not admin():
        abort(403)
    try:
        start, end = month_range(monthly=True)
    except ValueError as error:
        abort(400, str(error))

    with db() as conn:
        status = " AND deleted=0" if "deleted" in user_columns(conn) else ""
        people = {
            row["name"]: (row["display"] or row["name"], [])
            for row in conn.execute(f"SELECT name, display FROM users WHERE role='staff'{status}")
        }
    for report, data in accessible_reports():
        activity = report_activity_date(report, data)
        if activity is None or not start <= activity.isoformat()[:7] <= end:
            continue
        owner = report["owner"]
        _, entries = people.setdefault(owner, (report["owner_display"] or owner, []))
        entries.append(WorkEntry(
            report["id"], activity, report["updated"], calendar_date(data[FOLLOW_UP_DATE]), data,
        ))
    if not people:
        return page("<section><h2>沒有可產生月報的人員</h2><a href=\"/\">返回總覽</a></section>"), 404

    year, month = map(int, end.split("-"))
    today = datetime.datetime.now(TAIPEI).date()
    cutoff = min(datetime.date(year, month, monthrange(year, month)[1]), today)
    ordered = [people[name] for name in sorted(people, key=str.casefold)]
    result = io.BytesIO()
    try:
        template = kpi_template()
        write_kpi_presentation(result, ordered, start, end, cutoff, template)
    except KpiTemplateError as error:
        return page(
            '<section><p role="alert">{{error}}</p><a href="{{url_for(\'home\')}}">返回總覽</a></section>',
            error=error,
        ), 503
    result.seek(0)
    period = start if start == end else f"{start}_{end}"
    return send_file(
        result, download_name=f"TDL_KPI月報_{period}.pptx", as_attachment=True,
        mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation",
    )


@cache
def kpi_template():
    try:
        if PRODUCTION:
            file_id = os.environ.get("TDL_KPI_TEMPLATE_FILE_ID", "")
            if not file_id:
                raise KpiTemplateError("尚未設定 TRIO PowerPoint 範本。")
            return store.read_attachment(file_id)
        path = Path(os.environ.get("TDL_KPI_TEMPLATE_PATH") or ROOT / "data" / "kpi_template.pptx")
        return path.read_bytes()
    except OSError as error:
        raise KpiTemplateError("找不到 TRIO PowerPoint 範本，請聯絡管理員。") from error


if __name__ == "__main__":
    init(Path(os.environ.get("TDL_SOURCE_XLSX", ROOT / "source.xlsx")))
    app.run(host="127.0.0.1", port=5000, debug=False)
