#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
COT Dashboard — Flask сервер
Логін / реєстрація / збереження bias + report stances
"""

from flask import Flask, request, jsonify, session
from werkzeug.security import generate_password_hash, check_password_hash
import sqlite3, os, json, gzip, hashlib, threading
from pathlib import Path
from datetime import timedelta
from functools import wraps

import settings                         # DATA_DIR / LIVE_DIR + .env (локально)
from update_data import PRICE_SOURCES   # білий список SID для /api/price/<SID>

# ================================================================
# ⚙️  КОНФІГУРАЦІЯ
# ================================================================
BASE_DIR   = Path(__file__).parent
OUTPUT_DIR = BASE_DIR / "output"

# DB_PATH — у DATA_DIR (settings.py): сервер /app/data/users.db (volume), локально ./data/users.db
DB_PATH  = settings.DATA_DIR / "users.db"
LIVE_DIR = settings.LIVE_DIR
LIVE_MAX_AGE = 300                      # Cache-Control для live-даних, секунд

# static_folder=None: жодної автоматичної роздачі каталогу. Публічно лише явні роути нижче
# (/, /login, /api/...). Раніше весь output/ віддавався як /static/* разом з .bak і *_test.json.
app = Flask(__name__, static_folder=None)

# SECRET_KEY — тільки з оточення (Coolify / .env). Старий ключ був у публічному репо → скомпрометований.
# Немає змінної — не падаємо: випадковий ключ на час життя процесу (сесії скинуться при рестарті).
_secret = os.environ.get('SECRET_KEY', '').strip()
if not _secret:
    import secrets
    _secret = secrets.token_urlsafe(48)
    app.logger.warning('SECRET_KEY не задано — згенеровано тимчасовий випадковий ключ; '
                       'сесії скидатимуться при кожному рестарті. Задайте SECRET_KEY у Coolify.')
app.secret_key = _secret
del _secret
app.permanent_session_lifetime = timedelta(days=30)
# SESSION_COOKIE_SECURE=1 — cookie лише по HTTPS. Вмикати ТІЛЬКИ після переходу на HTTPS,
# інакше по http браузер не надішле cookie і логін «не триматиметься». За замовчуванням вимкнено.
app.config.update(SESSION_COOKIE_HTTPONLY=True, SESSION_COOKIE_SAMESITE='Lax',
                  SESSION_COOKIE_SECURE=os.environ.get('SESSION_COOKIE_SECURE', '').strip() == '1')

# ================================================================
# 🗄️  БАЗА ДАНИХ
# ================================================================
def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    """Створює таблиці якщо не існують"""
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    with get_db() as db:
        db.executescript("""
            CREATE TABLE IF NOT EXISTS users (
                id       INTEGER PRIMARY KEY AUTOINCREMENT,
                email    TEXT    UNIQUE NOT NULL,
                password TEXT    NOT NULL,
                role     TEXT    DEFAULT 'user',
                created  DATETIME DEFAULT CURRENT_TIMESTAMP
            );

            CREATE TABLE IF NOT EXISTS bias (
                id         INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id    INTEGER NOT NULL,
                instrument TEXT    NOT NULL,
                value      TEXT    NOT NULL,
                note       TEXT    DEFAULT '',
                updated    DATETIME DEFAULT CURRENT_TIMESTAMP,
                UNIQUE(user_id, instrument),
                FOREIGN KEY(user_id) REFERENCES users(id)
            );

            CREATE TABLE IF NOT EXISTS rpt_stances (
                id         INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id    INTEGER NOT NULL,
                instrument TEXT    NOT NULL,
                report     TEXT    NOT NULL,
                stance     TEXT    DEFAULT 'neutral',
                updated    DATETIME DEFAULT CURRENT_TIMESTAMP,
                UNIQUE(user_id, instrument, report),
                FOREIGN KEY(user_id) REFERENCES users(id)
            );
        """)
    print(f"✅  База даних: {DB_PATH}")

# ================================================================
# 🔐  ДЕКОРАТОР — перевірка логіну
# ================================================================
def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if 'user_id' not in session:
            return jsonify({'error': 'Unauthorized'}), 401
        return f(*args, **kwargs)
    return decorated

# ================================================================
# 🗜️  ВІДДАЧА ФАЙЛІВ ЗІ СТИСНЕННЯМ
#     Файл стискається ОДИН раз (gzip-9) після кожної зміни (mtime/розмір) і тримається
#     в пам'яті; далі кожен запит отримує готові байти — нуль CPU на стиснення.
#     ETag окремий для звичайної і gzip-версії; Vary: Accept-Encoding; 304 працює.
# ================================================================
DASHBOARD = OUTPUT_DIR / 'cot_dashboard.html'
_gz_lock = threading.Lock()
_gz_cache = {}          # str(path) -> (mtime_ns, size, raw, gz, etag)


def _cached(path):
    """(mtime_ns, size, raw, gz, etag) для файлу; FileNotFoundError, якщо його немає."""
    st = path.stat()
    ent = _gz_cache.get(str(path))
    if ent and ent[0] == st.st_mtime_ns and ent[1] == st.st_size:
        return ent
    with _gz_lock:                      # кілька потоків не стискають той самий файл паралельно
        ent = _gz_cache.get(str(path))
        if ent and ent[0] == st.st_mtime_ns and ent[1] == st.st_size:
            return ent
        raw = path.read_bytes()
        ent = (st.st_mtime_ns, st.st_size, raw, gzip.compress(raw, compresslevel=9, mtime=0),
               hashlib.sha1(raw).hexdigest()[:20])
        _gz_cache[str(path)] = ent
        return ent


def _send_compressed(path, mimetype, max_age=None):
    """Відповідь з файлу: gzip, якщо клієнт приймає. max_age=None — no-cache (завжди
    ревалідація через ETag → 304), інакше public, max-age. Немає файлу → FileNotFoundError."""
    _mt, _size, raw, gz, etag = _cached(path)
    use_gz = request.accept_encodings['gzip'] > 0
    resp = app.response_class(gz if use_gz else raw, mimetype=mimetype)
    if use_gz:
        resp.headers['Content-Encoding'] = 'gzip'
    resp.vary.add('Accept-Encoding')
    resp.set_etag(etag + ('-gz' if use_gz else ''))
    if max_age is None:
        resp.cache_control.no_cache = True
    else:
        resp.cache_control.public = True
        resp.cache_control.max_age = max_age
    return resp.make_conditional(request)


def _warm_dashboard():
    """Стиснути дашборд у фоні при старті, щоб перший відвідувач не чекав ~1 с."""
    try:
        _cached(DASHBOARD)
    except OSError:
        pass


threading.Thread(target=_warm_dashboard, daemon=True).start()

# ================================================================
# 📄  ГОЛОВНА СТОРІНКА — роздає дашборд
# ================================================================
@app.route('/')
def index():
    try:
        return _send_compressed(DASHBOARD, 'text/html')
    except FileNotFoundError:
        return 'Дашборд ще не згенеровано (python generate.py)', 404

@app.route('/login')
def login_page():
    return LOGIN_HTML

# ================================================================
# 🔑  API — АВТОРИЗАЦІЯ
# ================================================================
@app.route('/api/register', methods=['POST'])
def register():
    data     = request.get_json()
    email    = (data.get('email') or '').strip().lower()
    password = (data.get('password') or '').strip()

    if not email or not password:
        return jsonify({'error': 'Email та пароль обовʼязкові'}), 400
    if len(password) < 6:
        return jsonify({'error': 'Пароль мінімум 6 символів'}), 400

    hashed = generate_password_hash(password)
    try:
        with get_db() as db:
            db.execute("INSERT INTO users (email, password) VALUES (?,?)", (email, hashed))
        return jsonify({'ok': True})
    except sqlite3.IntegrityError:
        return jsonify({'error': 'Email вже зареєстровано'}), 409

@app.route('/api/login', methods=['POST'])
def login():
    data     = request.get_json()
    email    = (data.get('email') or '').strip().lower()
    password = (data.get('password') or '').strip()

    with get_db() as db:
        user = db.execute("SELECT * FROM users WHERE email=?", (email,)).fetchone()

    if not user or not check_password_hash(user['password'], password):
        return jsonify({'error': 'Невірний email або пароль'}), 401

    session.permanent = True
    session['user_id'] = user['id']
    session['email']   = user['email']
    return jsonify({'ok': True, 'email': user['email']})

@app.route('/api/logout', methods=['POST'])
def logout():
    session.clear()
    return jsonify({'ok': True})

@app.route('/api/me')
def me():
    if 'user_id' not in session:
        return jsonify({'logged_in': False})
    return jsonify({'logged_in': True, 'email': session.get('email')})

# ================================================================
# 📊  API — BIAS (загальний по інструменту)
# ================================================================
@app.route('/api/bias', methods=['GET'])
@login_required
def get_all_bias():
    with get_db() as db:
        rows = db.execute(
            "SELECT instrument, value, note FROM bias WHERE user_id=?",
            (session['user_id'],)
        ).fetchall()
    return jsonify({r['instrument']: {'value': r['value'], 'note': r['note']} for r in rows})

@app.route('/api/bias/<instrument>', methods=['POST'])
@login_required
def set_bias(instrument):
    data  = request.get_json()
    value = data.get('value', 'neutral')
    note  = data.get('note', '')[:200]

    if value not in ('long', 'short', 'neutral'):
        return jsonify({'error': 'Невірне значення'}), 400

    with get_db() as db:
        db.execute("""
            INSERT INTO bias (user_id, instrument, value, note, updated)
            VALUES (?,?,?,?, CURRENT_TIMESTAMP)
            ON CONFLICT(user_id, instrument)
            DO UPDATE SET value=excluded.value, note=excluded.note,
                          updated=CURRENT_TIMESTAMP
        """, (session['user_id'], instrument, value, note))
    return jsonify({'ok': True})

@app.route('/api/bias/<instrument>', methods=['DELETE'])
@login_required
def delete_bias(instrument):
    with get_db() as db:
        db.execute("DELETE FROM bias WHERE user_id=? AND instrument=?",
                   (session['user_id'], instrument))
    return jsonify({'ok': True})

# ================================================================
# 📋  API — RPT_STANCES (L/N/S по звітах для кожного інструменту)
# ================================================================
@app.route('/api/rpt_stance', methods=['POST'])
@login_required
def save_rpt_stance():
    """Зберігає stance (long/short/neutral) для конкретного звіту інструменту"""
    data       = request.get_json()
    instrument = (data.get('instrument') or '').strip()
    report     = (data.get('report') or '').strip()
    stance     = (data.get('stance') or 'neutral').strip()

    if not instrument or not report:
        return jsonify({'error': 'instrument і report обовʼязкові'}), 400
    if stance not in ('long', 'short', 'neutral'):
        return jsonify({'error': 'stance має бути: long / short / neutral'}), 400

    with get_db() as db:
        db.execute("""
            INSERT INTO rpt_stances (user_id, instrument, report, stance, updated)
            VALUES (?,?,?,?, CURRENT_TIMESTAMP)
            ON CONFLICT(user_id, instrument, report)
            DO UPDATE SET stance=excluded.stance, updated=CURRENT_TIMESTAMP
        """, (session['user_id'], instrument, report, stance))
    return jsonify({'ok': True})

@app.route('/api/rpt_stances', methods=['GET'])
@login_required
def get_rpt_stances():
    """Повертає всі stances для одного інструменту"""
    instrument = request.args.get('instrument', '').strip()
    if not instrument:
        return jsonify({'error': 'instrument обовʼязковий'}), 400

    with get_db() as db:
        rows = db.execute(
            "SELECT report, stance FROM rpt_stances WHERE user_id=? AND instrument=?",
            (session['user_id'], instrument)
        ).fetchall()

    return jsonify({'stances': {r['report']: r['stance'] for r in rows}})

@app.route('/api/rpt_stances/all', methods=['GET'])
@login_required
def get_all_rpt_stances():
    """Повертає всі stances поточного юзера (для initial load)"""
    with get_db() as db:
        rows = db.execute(
            "SELECT instrument, report, stance FROM rpt_stances WHERE user_id=?",
            (session['user_id'],)
        ).fetchall()

    # Групуємо: {instrument: {report: stance}}
    result = {}
    for r in rows:
        inst = r['instrument']
        if inst not in result:
            result[inst] = {}
        result[inst][r['report']] = r['stance']
    return jsonify(result)

# ================================================================
# 📈  LIVE-ДАНІ — пише update_data.py у DATA_DIR/live; тут лише читання.
#     Публічні (ринкові дані), тільки GET, Cache-Control: public, max-age=300.
# ================================================================
def _json_404(code, message):
    resp = jsonify({'error': code, 'message': message})
    resp.status_code = 404
    resp.headers['Cache-Control'] = 'no-cache'
    return resp


def _serve_live(path, mimetype):
    """Файл як є (без розбору/перебудови JSON), gzip + ETag (304 на повторний запит).
    Читаємо в пам'ять і не тримаємо відкритий дескриптор — тоді os.replace
    в update_data.py не впирається у відкритий файл (Windows). Після оновлення
    файлу змінюється mtime → кеш перечитується і стискається заново."""
    try:
        return _send_compressed(path, mimetype, max_age=LIVE_MAX_AGE)
    except FileNotFoundError:
        return _json_404('not_found', 'дані ще не згенеровані (update_data.py не запускався)')


@app.route('/api/etf/btc', methods=['GET'])
def api_etf_btc():
    return _serve_live(LIVE_DIR / 'etf_btc.json', 'application/json')


@app.route('/api/price/<sid>', methods=['GET'])
def api_price(sid):
    # шлях будується лише з ключа білого списку — введення користувача в шлях не потрапляє
    key = next((k for k in PRICE_SOURCES if k == sid.upper()), None)
    if key is None:
        return _json_404('unknown_sid', 'невідомий інструмент')
    return _serve_live(LIVE_DIR / f'price_{key}.csv', 'text/csv')


def _csv_last_date(path):
    """Дата останнього рядка CSV Date,Close (читаємо лише хвіст файлу)."""
    with open(path, 'rb') as f:
        f.seek(0, os.SEEK_END)
        f.seek(max(0, f.tell() - 256))
        lines = [l for l in f.read().decode('utf-8', 'replace').splitlines() if l.strip()]
    return lines[-1].split(',')[0].strip() if lines else None


_status_cache = {'key': None, 'data': None}


@app.route('/api/update-status', methods=['GET'])
def api_update_status():
    """Стан автооновлення для дашборду: meta ETF, остання дата ціни по кожному SID,
    результат останнього запуску. Без ключів і без серверних шляхів.
    Перераховується лише коли змінився mtime якогось із файлів."""
    etf = LIVE_DIR / 'etf_btc.json'
    state_f = LIVE_DIR / 'update_state.json'
    prices = {k: LIVE_DIR / f'price_{k}.csv' for k in PRICE_SOURCES}
    files = [etf, state_f, *prices.values()]
    key = tuple(p.stat().st_mtime_ns if p.exists() else 0 for p in files)
    if _status_cache['key'] != key:
        meta = None
        try:
            meta = json.loads(etf.read_text(encoding='utf-8')).get('meta')
            if isinstance(meta, dict) and isinstance(meta.get('price'), dict):
                meta['price'].pop('file', None)
        except (OSError, ValueError):
            pass
        last_run = None
        try:
            lr = json.loads(state_f.read_text(encoding='utf-8')).get('last_run') or {}
            last_run = {k: lr.get(k) for k in ('at', 'ok', 'failures')}
        except (OSError, ValueError):
            pass
        px = {}
        for k, p in prices.items():
            try:
                px[k] = {'last_date': _csv_last_date(p)}
            except OSError:
                pass
        _status_cache.update(key=key, data={'etf': meta, 'prices': px, 'last_run': last_run})
    resp = jsonify(_status_cache['data'])
    resp.cache_control.public = True
    resp.cache_control.max_age = 60
    return resp

# ================================================================
# 🖼️  LOGIN HTML
# ================================================================
LOGIN_HTML = """<!DOCTYPE html>
<html lang="uk">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>COT Dashboard — Вхід</title>
<style>
:root{--bg:#0b0d12;--bg2:#1a1e2d;--bd:#343d5a;--g:#20d483;--r:#f0515a;
  --t:#dde2ee;--d:#8090b0;--f:'Courier New',monospace;}
*{margin:0;padding:0;box-sizing:border-box;}
body{background:var(--bg);color:var(--t);font-family:var(--f);
  min-height:100vh;display:flex;align-items:center;justify-content:center;}
.box{background:var(--bg2);border:1px solid var(--bd);border-radius:8px;
  padding:40px;width:360px;}
.logo{text-align:center;margin-bottom:32px;}
.logo-t{font-size:22px;font-weight:bold;letter-spacing:3px;}
.logo-t em{color:var(--g);font-style:normal;}
.logo-s{font-size:9px;color:var(--d);letter-spacing:2px;margin-top:4px;}
.tabs{display:flex;margin-bottom:24px;border-bottom:1px solid var(--bd);}
.tab{flex:1;padding:8px;text-align:center;cursor:pointer;font-size:11px;
  color:var(--d);letter-spacing:1px;border-bottom:2px solid transparent;margin-bottom:-1px;}
.tab.active{color:#fff;border-bottom-color:var(--g);}
.field{margin-bottom:14px;}
.field label{display:block;font-size:9px;color:var(--d);letter-spacing:.8px;margin-bottom:5px;}
.field input{width:100%;background:var(--bg);border:1px solid var(--bd);
  border-radius:4px;padding:10px 12px;color:var(--t);font-family:var(--f);
  font-size:12px;outline:none;transition:border .15s;}
.field input:focus{border-color:var(--g);}
.btn{width:100%;padding:11px;background:var(--g);color:#000;
  border:none;border-radius:4px;cursor:pointer;font-family:var(--f);
  font-size:12px;font-weight:bold;letter-spacing:1px;margin-top:6px;}
.btn:hover{opacity:.85;}
.msg{font-size:11px;padding:8px 12px;border-radius:4px;margin-top:12px;
  text-align:center;display:none;}
.msg.err{background:rgba(240,81,90,.15);border:1px solid var(--r);color:var(--r);}
.msg.ok{background:rgba(32,212,131,.15);border:1px solid var(--g);color:var(--g);}
</style>
</head>
<body>
<div class="box">
  <div class="logo">
    <div class="logo-t">COT <em>DASHBOARD</em></div>
    <div class="logo-s">COMMITMENTS OF TRADERS</div>
  </div>
  <div class="tabs">
    <div class="tab active" onclick="showTab('login')">ВХІД</div>
    <div class="tab" onclick="showTab('reg')">РЕЄСТРАЦІЯ</div>
  </div>
  <div id="t-login">
    <div class="field"><label>EMAIL</label>
      <input type="email" id="l-email" placeholder="your@email.com"></div>
    <div class="field"><label>ПАРОЛЬ</label>
      <input type="password" id="l-pass" placeholder="••••••••"
             onkeydown="if(event.key==='Enter')doLogin()"></div>
    <button class="btn" onclick="doLogin()">УВІЙТИ</button>
    <div class="msg" id="l-msg"></div>
  </div>
  <div id="t-reg" style="display:none">
    <div class="field"><label>EMAIL</label>
      <input type="email" id="r-email" placeholder="your@email.com"></div>
    <div class="field"><label>ПАРОЛЬ</label>
      <input type="password" id="r-pass" placeholder="мінімум 6 символів"></div>
    <div class="field"><label>ПАРОЛЬ ЩЕ РАЗ</label>
      <input type="password" id="r-pass2" placeholder="••••••••"
             onkeydown="if(event.key==='Enter')doRegister()"></div>
    <button class="btn" onclick="doRegister()">ЗАРЕЄСТРУВАТИСЬ</button>
    <div class="msg" id="r-msg"></div>
  </div>
</div>
<script>
function showTab(t){
  document.querySelectorAll('.tab').forEach((el,i)=>
    el.classList.toggle('active',(i===0&&t==='login')||(i===1&&t==='reg')));
  document.getElementById('t-login').style.display=t==='login'?'':'none';
  document.getElementById('t-reg').style.display=t==='reg'?'':'none';
}
function showMsg(id,text,isErr){
  const el=document.getElementById(id);
  el.textContent=text; el.className='msg '+(isErr?'err':'ok'); el.style.display='block';
}
async function doLogin(){
  const email=document.getElementById('l-email').value.trim();
  const pass=document.getElementById('l-pass').value;
  const res=await fetch('/api/login',{method:'POST',
    headers:{'Content-Type':'application/json'},
    body:JSON.stringify({email,password:pass})});
  const data=await res.json();
  if(data.ok){window.location.href='/';}
  else{showMsg('l-msg',data.error||'Помилка',true);}
}
async function doRegister(){
  const email=document.getElementById('r-email').value.trim();
  const pass=document.getElementById('r-pass').value;
  const pass2=document.getElementById('r-pass2').value;
  if(pass!==pass2){showMsg('r-msg','Паролі не збігаються',true);return;}
  const res=await fetch('/api/register',{method:'POST',
    headers:{'Content-Type':'application/json'},
    body:JSON.stringify({email,password:pass})});
  const data=await res.json();
  if(data.ok){showMsg('r-msg','Успішно! Тепер увійдіть.',false);
    setTimeout(()=>showTab('login'),1500);}
  else{showMsg('r-msg',data.error||'Помилка',true);}
}
</script>
</body>
</html>
"""

# ================================================================
# 🚀  ЗАПУСК
# ================================================================
# Таблиці створюються при імпорті модуля: під gunicorn блок __main__ не виконується.
# CREATE TABLE IF NOT EXISTS — ідемпотентно.
init_db()

if __name__ == '__main__':
    # Локальний запуск. Debug (дебагер Werkzeug + автоперезапуск) — ЛИШЕ з FLASK_DEBUG=1.
    # На сервері працює gunicorn (Dockerfile), цей блок там не виконується взагалі.
    debug = os.environ.get('FLASK_DEBUG', '').strip() == '1'
    print("\n" + "="*50)
    print("   COT Dashboard Flask Server")
    print("="*50)
    print(f"   URL:  http://localhost:5000")
    print(f"   DB:   {DB_PATH}")
    print(f"   Debug: {'УВІМКНЕНО (FLASK_DEBUG=1)' if debug else 'вимкнено'}")
    print("="*50 + "\n")
    app.run(debug=debug, host='0.0.0.0', port=5000)