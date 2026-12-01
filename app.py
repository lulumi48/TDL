import datetime
import io
import json
import os
import re
import secrets
import sqlite3
import tempfile
import time
from collections import Counter, OrderedDict
from pathlib import Path

import click
import openpyxl
from flask import Flask, abort, redirect, render_template_string, request, send_file, session
from werkzeug.middleware.proxy_fix import ProxyFix
from werkzeug.security import check_password_hash, generate_password_hash

from drive_store import Database, StorageUnavailable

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
FIELDS = ['Item','專案類別','負責人員','業務','研發或PM','客戶名稱','客戶狀態','客戶類型','市場','專案名稱','專案內容','進度說明','執行狀態','工程','工程負責','日期','更新日期','預計結案日期','圖','備註','統計專案數','客戶編號','專案編號','產品料號']
REVIEW_STATES = ('草稿', '待審核', '已核准', '退回')
FAILED_LOGINS = OrderedDict()
PASSWORD_HASH_METHOD = "pbkdf2:sha256:1000000"


def hash_password(password):
    return generate_password_hash(password, method=PASSWORD_HASH_METHOD)


DUMMY_HASH = hash_password(secrets.token_urlsafe(24))

SCHEMA = (
    "CREATE TABLE IF NOT EXISTS users(name TEXT PRIMARY KEY, display TEXT, password TEXT, role TEXT)",
    "CREATE TABLE IF NOT EXISTS reports(id INTEGER PRIMARY KEY, owner TEXT, data TEXT, state TEXT, comment TEXT, source TEXT, updated TEXT)",
    "CREATE TABLE IF NOT EXISTS history(id INTEGER PRIMARY KEY, report INTEGER, actor TEXT, stamp TEXT, data TEXT, state TEXT, comment TEXT)",
    "CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY, value TEXT)",
)


def now():
    return datetime.datetime.now(datetime.timezone.utc).isoformat(timespec="microseconds")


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
                    customer_types = [str(c[0]) for c in sheet.iter_rows(min_row=2, max_col=1, values_only=True) if c[0]]
                    conn.execute("INSERT OR REPLACE INTO settings VALUES (?, ?)", ("types", json.dumps(customer_types, ensure_ascii=False)))
                    continue

                name = re.match(r"[A-Za-z]+", sheet.title)
                if not name:
                    continue
                username = name.group()
                password = secrets.token_urlsafe(16)
                credentials.append((username, password))
                conn.execute("INSERT INTO users VALUES (?, ?, ?, ?)", (username, sheet.title.strip(), hash_password(password), "staff"))
                headers = {cell.column: str(cell.value).strip() for cell in sheet[1] if cell.value}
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
    response.headers["Content-Security-Policy"] = "default-src 'none'; style-src 'unsafe-inline'; form-action 'self'; base-uri 'none'; frame-ancestors 'none'"
    return response


BASE='''<!doctype html><html lang="zh-Hant"><meta charset="utf-8"><meta name="viewport" content="width=device-width"><title>RD & FAE</title><style>*{box-sizing:border-box}body{margin:0;background:#f1f5f9;color:#18324b;font:15px system-ui}header{background:#173752;color:white;padding:20px 5%;display:flex;justify-content:space-between;align-items:center}header a{color:white}main{max-width:1250px;margin:25px auto;padding:0 20px}section{background:white;border:1px solid #dce5ed;border-radius:10px;padding:22px;margin:16px 0}a{color:#245d98}button,.btn{background:#245d98;color:white;padding:10px 16px;border:0;border-radius:6px;text-decoration:none;cursor:pointer;display:inline-block}input,textarea,select{font:inherit;border:1px solid #cbd5e1;border-radius:5px;padding:9px;width:100%}label{display:block;margin:12px 0}textarea{min-height:80px}table{border-collapse:collapse;width:100%}td,th{padding:10px;text-align:left;border-bottom:1px solid #e2e8f0}th{background:#e8eff6}.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(240px,1fr));gap:14px}.stat{background:white;padding:18px;border-radius:8px;font-size:20px}.muted{color:#64748b}form.inline{display:inline}header form{margin:0}</style><header><b>RD & FAE ｜研發報告管理系統</b>{% if session.get('user') %}<span>{{session.user}}　<a href="/">總覽</a>　<a href="/password">修改密碼</a>　<form class="inline" method="post" action="/logout"><input type="hidden" name="csrf" value="{{session.csrf}}"><button>登出</button></form></span>{% endif %}</header><main>'''
def page(body,**kw): return render_template_string(BASE+body+'</main></html>',**kw)
@app.before_request
def guard():
 if request.endpoint == 'health':
  return
 if 'csrf' not in session:
  session['csrf'] = secrets.token_hex(24)
 if request.method == 'POST' and not secrets.compare_digest(request.form.get('csrf', '').encode(), session['csrf'].encode()):
  abort(400)
 if request.endpoint != 'login' and not session.get('user'):
  return redirect('/login')
def admin(): return session.get('role')=='admin'
def getreport(i):
 with db() as c: r=c.execute('SELECT * FROM reports WHERE id=?',(i,)).fetchone()
 if not r or (not admin() and r['owner']!=session['user']): abort(404)
 return r
TOKEN='<input type="hidden" name="csrf" value="{{session.csrf}}">'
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
   u = c.execute('SELECT * FROM users WHERE name=?', (name,)).fetchone()
  if len(password) <= 256 and check_password_hash(u['password'] if u else DUMMY_HASH, password) and u:
   FAILED_LOGINS.pop(limit_key, None)
   session.clear()
   session.update(user=u['name'], role=u['role'], csrf=secrets.token_hex(24))
   session.permanent = True
   return redirect('/')
  FAILED_LOGINS[limit_key] = (count + 1, until)
  FAILED_LOGINS.move_to_end(limit_key)
  if len(FAILED_LOGINS) > 4096:
   FAILED_LOGINS.popitem(last=False)
  error='帳號或密碼錯誤'
 return page('<section style="max-width:420px;margin:50px auto"><h2>使用者登入</h2><form method="post">'+TOKEN+'<label>帳號<input name="name" autocomplete="username" maxlength="64" required></label><label>密碼<input type="password" name="password" autocomplete="current-password" maxlength="256" required></label><button>登入</button><p>{{error}}</p></form></section>',error=error)
@app.post('/logout')
def logout(): session.clear();return redirect('/login')
@app.route('/password',methods=['GET','POST'])
def password():
 msg=''
 if request.method=='POST':
  with db(write=True) as c:
   u = c.execute('SELECT * FROM users WHERE name=?', (session['user'],)).fetchone()
   p = request.form.get('new', '')
   old = request.form.get('old', '')
   if u and 12 <= len(p) <= 256 and len(old) <= 256 and check_password_hash(u['password'], old):
    c.execute('UPDATE users SET password=? WHERE name=?', (hash_password(p), session['user']))
    msg = '已更新密碼'
   else:
    msg = '原密碼錯誤或新密碼長度須為 12 至 256 字元'
 return page('<section><h2>修改密碼</h2><form method="post">'+TOKEN+'<label>原密碼<input type="password" name="old" required></label><label>新密碼（至少12字元）<input type="password" name="new" required></label><button>更新</button></form>{{msg}}</section>',msg=msg)
def rows():
 with db() as c: rr=c.execute('SELECT * FROM reports ORDER BY id DESC' if admin() else 'SELECT * FROM reports WHERE owner=? ORDER BY id DESC',() if admin() else (session['user'],)).fetchall()
 return [(r,json.loads(r['data'])) for r in rr if (not request.args.get('owner') or r['owner']==request.args['owner']) and (not request.args.get('state') or r['state']==request.args['state']) and request.args.get('q','').lower() in r['data'].lower()]
def customer_statistics(reports):
    counts = Counter()
    for _, data in reports:
        customer = data.get("客戶名稱", "").strip()
        if customer:
            counts[customer] += 1
    return counts


@app.get('/')
def home():
 rr=rows(); counts={s:sum(r['state']==s for r,d in rr) for s in REVIEW_STATES}
 return page('''<h1>{{'部門總覽' if admin else '個人工作報告'}}</h1><div class="grid">{% for k,v in counts.items() %}<div class="stat">{{k}}<br><b>{{v}}</b></div>{% endfor %}</div><section><form><div class="grid"><label>關鍵字<input name="q" value="{{request.args.get('q','')}}"></label>{% if admin %}<label>人員帳號<input name="owner" value="{{request.args.get('owner','')}}"></label>{% endif %}<label>審核狀態<select name="state"><option value="">全部</option>{% for s in counts %}<option {% if request.args.get('state')==s %}selected{% endif %}>{{s}}</option>{% endfor %}</select></label></div><button>搜尋</button> <a class="btn" href="/edit/0">新增報告</a> <a class="btn" href="/export?{{request.query_string.decode()}}">匯出 Excel</a></form></section>{% if admin %}<section style="overflow:auto"><h2>客戶統計</h2><p>目前篩選範圍內共有 {{customers|length}} 位客戶。</p>{% if customers %}<table><thead><tr><th>客戶</th><th>報告數</th></tr></thead><tbody>{% for customer, total in customers.most_common(10) %}<tr><td>{{customer}}</td><td>{{total}}</td></tr>{% endfor %}</tbody></table>{% endif %}</section>{% endif %}<section style="overflow:auto"><p>共 {{rr|length}} 筆</p><table><tr><th>人員</th><th>客戶</th><th>專案</th><th>執行狀態</th><th>審核</th><th>操作</th></tr>{% for r,d in rr %}<tr><td>{{r.owner}}</td><td>{{d.get('客戶名稱','')}}</td><td>{{d.get('專案名稱') or d.get('專案內容','')|truncate(65)}}</td><td>{{d.get('執行狀態','')}}</td><td>{{r.state}}</td><td><a href="/edit/{{r.id}}">查看／編輯</a></td></tr>{% endfor %}</table></section>''',rr=rr,counts=counts,admin=admin(),customers=customer_statistics(rr) if admin() else None)
@app.route('/edit/<int:i>',methods=['GET','POST'])
def edit(i):
 r=getreport(i) if i else None; d=json.loads(r['data']) if r else {'負責人員':session['user']}; editable=(not r or r['state'] in ['草稿','退回']) and (not r or r['owner']==session['user'])
 if request.method=='POST':
  action=request.form.get('action'); state=r['state'] if r else '草稿'; comment=r['comment'] if r else ''; owner=r['owner'] if r else session['user']
  if action in ['save','submit'] and editable:
   d.update({k:request.form.get(k,'') for k in FIELDS if k!='負責人員'});state='待審核' if action=='submit' else '草稿'
  elif action in ['approve','return'] and admin() and r and state=='待審核': state='已核准' if action=='approve' else '退回';comment=request.form.get('comment','')
  elif action=='reopen' and r and r['owner']==session['user'] and state=='已核准': state='草稿'
  else: abort(403)
  data=json.dumps(d,ensure_ascii=False)
  with db(write=True) as c:
   if r:
    revision = request.form.get('revision')
    if revision != r['updated']:
     abort(409, '這份報告已有更新。請重新載入後再儲存。')
    result = c.execute(
     'UPDATE reports SET data=?,state=?,comment=?,updated=? WHERE id=? AND updated=?',
     (data, state, comment, now(), i, revision),
    )
    if result.rowcount != 1:
     abort(409, '這份報告已有更新。請重新載入後再儲存。')
   else: i=c.execute('INSERT INTO reports(owner,data,state,comment,source,updated) VALUES (?,?,?,?,?,?)',(owner,data,state,comment,'網頁新增',now())).lastrowid
   c.execute('INSERT INTO history(report,actor,stamp,data,state,comment) VALUES (?,?,?,?,?,?)',(i,session['user'],now(),data,state,comment))
  return redirect('/edit/'+str(i))
 with db() as c: hist=c.execute('SELECT * FROM history WHERE report=? ORDER BY id DESC',(i,)).fetchall(); types=c.execute("SELECT value FROM settings WHERE key='types'").fetchone()
 return page('''<section><h2>工作報告 {{i or '新增'}}</h2><p>{{r.state if r else '草稿'}}　{{r.source if r else ''}}　{{r.comment if r else ''}}</p><form method="post">'''+TOKEN+'''{% if r %}<input type="hidden" name="revision" value="{{r.updated}}">{% endif %}<div class="grid">{% for k in fields %}<label {% if k in ['專案內容','進度說明','備註'] %}style="grid-column:1/-1"{% endif %}>{{k}}{% if k in ['專案內容','進度說明','備註'] %}<textarea name="{{k}}" {% if not editable %}readonly{% endif %}>{{d.get(k,'')}}</textarea>{% else %}<input name="{{k}}" value="{{d.get(k,'')}}" {% if k=='客戶類型' %}list="types"{% endif %} {% if not editable or k=='負責人員' %}readonly{% endif %}>{% endif %}</label>{% endfor %}</div><datalist id="types">{% for t in types %}<option value="{{t}}">{% endfor %}</datalist>{% if editable %}<button name="action" value="save">儲存草稿</button> <button name="action" value="submit">提交審核</button>{% endif %}{% if admin and r and r.state=='待審核' %}<label>主管意見<textarea name="comment"></textarea></label><button name="action" value="approve">核准</button> <button name="action" value="return">退回</button>{% endif %}{% if r and r.owner==session.user and r.state=='已核准' %}<button name="action" value="reopen">重新開啟更新</button>{% endif %}</form></section><section><h3>歷史紀錄</h3>{% for h in hist %}<details><summary>{{h.stamp}}　{{h.actor}}　{{h.state}}　{{h.comment}}</summary><pre style="white-space:pre-wrap">{{h.data}}</pre></details>{% endfor %}</section>''',i=i,r=r,d=d,fields=FIELDS,editable=editable,admin=admin(),hist=hist,types=json.loads(types[0]) if types else [])
def append_literal(sheet, values):
    sheet.append(values)
    for cell in sheet[sheet.max_row]:
        if isinstance(cell.value, str):
            cell.data_type = "s"


def manager_sheets(workbook, reports):
    customers = workbook.create_sheet("客戶統計")
    customers.append(["客戶名稱", "報告數"])
    for name, count in customer_statistics(reports).most_common():
        append_literal(customers, [name, count])

    analysis = workbook.create_sheet("客戶分析")
    analysis.append(["客戶名稱", "客戶類型", "市場", "執行狀態", "報告數"])
    dimensions = ["客戶名稱", "客戶類型", "市場", "執行狀態"]
    groups = Counter(tuple(data.get(k, "").strip() for k in dimensions) for _, data in reports)
    for key, count in sorted(groups.items()):
        append_literal(analysis, [*key, count])

    sales = workbook.create_sheet("業績對應")
    columns = ["客戶編號", "客戶名稱", "專案編號", "專案名稱", "產品料號"]
    sales.append(["系統編號", *columns])
    for row, data in reports:
        append_literal(sales, [row["id"], *(data.get(k, "") for k in columns)])


@app.get('/export')
def export():
    reports = rows()
    workbook = openpyxl.Workbook()
    summary = workbook.active
    summary.title = "匯總"
    personnel = {}
    headers = ["系統編號", "帳號", *FIELDS, "審核狀態", "主管意見", "來源", "系統更新時間"]
    summary.append(headers)

    for report, data in reports:
        owner = report["owner"]
        if owner not in personnel:
            # A collision with a reserved sheet name gets a unique Excel title.
            personnel[owner] = workbook.create_sheet(owner)
            personnel[owner].append(headers)
        values = [
            report["id"], owner, *(data.get(k, "") for k in FIELDS),
            report["state"], report["comment"], report["source"], report["updated"],
        ]
        append_literal(summary, values)
        append_literal(personnel[owner], values)
    if admin():
        manager_sheets(workbook, reports)

    for sheet in workbook:
        sheet.freeze_panes = "C2" if sheet is summary or sheet in personnel.values() else "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for cell in sheet[1]:
            cell.font = openpyxl.styles.Font(bold=True, color="FFFFFF")
            cell.fill = openpyxl.styles.PatternFill("solid", fgColor="23466D")
            sheet.column_dimensions[cell.column_letter].width = 55 if cell.value in ("專案內容", "進度說明") else 20
        for row in sheet.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
    result = io.BytesIO()
    workbook.save(result)
    result.seek(0)
    return send_file(result, download_name="RD_reports.xlsx", as_attachment=True)


if __name__ == "__main__":
    init(Path(os.environ.get("TDL_SOURCE_XLSX", ROOT / "source.xlsx")))
    app.run(host="127.0.0.1", port=5000, debug=False)
