#!/usr/bin/env python3
"""Оновлення live-даних без редеплою: потоки US BTC spot ETF (SoSoValue API) + денні ціни.

Запуск:
    python update_data.py --etf --price            # звичайний запуск (Scheduled Task)
    python update_data.py --etf --price --dry-run  # показати, що отримано і що змінилось би
    python update_data.py --etf --import-csv F.csv # закрити дірку ручним CSV-експортом SoSoValue
    python update_data.py --price --sid all        # ціни для всіх SID з PRICE_SOURCES
    python update_data.py --make-seed              # seed/etf_btc_seed.csv з data/etf/import (локально)

Файли (DATA_DIR — див. settings.py; сервер /app/data, локально ./data):
    DATA_DIR/live/etf_btc.json        — ЄДИНЕ джерело правди ETF на сервері (формат графіка + meta)
    DATA_DIR/live/price_<SID>.csv     — денні закриття Date,Close
    DATA_DIR/live/update_state.json   — службове: стан джерел цін, коли надсилались сповіщення
    DATA_DIR/logs/update.log          — лог (ротація)

ETF: немає live-файлу -> ініціалізація з seed/etf_btc_seed.csv (повна історія з CSV).
API віддає лише ~1 місяць: нові дні дописуються, останні REWRITE_LAST днів бази
перезаписуються (SoSoValue ревізує свіжі дані), старші не чіпаються.

Ціни: основне джерело Yahoo; для крипти fallback Coinbase Exchange -> Kraken (без ключа),
бо Yahoo часто блокує IP дата-центрів. Сьогоднішня (незакрита) свічка не записується.

Надійність: валідація перед записом (інакше старий файл не чіпається), атомарний запис
tmp + os.replace з копією попередньої версії в .bak, lock-файл, таймаути + retry,
429 з retry_after. Вихідні/свята США — «без змін», не помилка.

Exit code: 0 — успіх або без змін; 1 — помилка хоча б однієї задачі; 2 — неправильні
аргументи; 3 — вже триває інший запуск (lock).

Секрети (SOSO_API_KEY, TG_BOT_TOKEN) ніколи не потрапляють у вивід і лог: усі
повідомлення проходять через scrub().
"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import io
import json
import logging
import os
import shutil
import socket
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from logging.handlers import RotatingFileHandler
from pathlib import Path

import settings
import etf_flows

# ─────────────────────────── КОНСТАНТИ ───────────────────────────
SOSO_BASE = os.environ.get('SOSO_BASE_URL', 'https://openapi.sosovalue.com/openapi/v1').rstrip('/')
ETF_SYMBOL = 'BTC'
ETF_PRICE_SID = 'BTC'                       # ціна, що малюється на ETF-графіку
ETF_FILE = settings.LIVE_DIR / 'etf_btc.json'
SEED_FILE = settings.SEED_DIR / 'etf_btc_seed.csv'
STATE_FILE = settings.LIVE_DIR / 'update_state.json'
LOCK_FILE = settings.LIVE_DIR / '.update.lock'
LOG_FILE = settings.LOGS_DIR / 'update.log'

REWRITE_LAST = 10          # скільки останніх днів бази API може перезаписати
STALE_TRADING_DAYS = 3     # last_date відстає більше — «API не віддає нові дані»
GAP_WARN_DAYS = 20         # календарних днів відставання — попередження (вікно API ≈ 30 днів)
API_WINDOW_DAYS = 30       # глибина summary-history за документацією («1 month»)
LOCK_STALE_SEC = 30 * 60   # lock старший — вважаємо завислим і знімаємо

HTTP_TIMEOUT = 25
HTTP_RETRIES = 3
HTTP_BACKOFF = (2, 5, 10)
RETRY_AFTER_MAX = 90
UA = 'cot-dashboard-updater/1.0'

# Джерела цін по SID: перелік (джерело, тікер) у порядку спроб.
# Наступним етапом сюди ж додаються SID сезонності (напр. 'GOLD': [('yahoo', 'GC=F')]).
PRICE_SOURCES: dict[str, list[tuple[str, str]]] = {
    'BTC':      [('yahoo', 'BTC-USD'), ('coinbase', 'BTC-USD'), ('kraken', 'XBTUSD')],
    'ETH_CASH': [('yahoo', 'ETH-USD'), ('coinbase', 'ETH-USD'), ('kraken', 'ETHUSD')],
}
PRICE_INIT_START = dt.date(2014, 9, 17)   # початок історії при першому завантаженні
PRICE_OVERLAP_DAYS = 7                    # скільки останніх днів перекачувати (ревізії/незакриті свічки)
PRICE_MAX_JUMP = 0.5                      # >50% за день у новому рядку — підозріло, не пишемо
# TODO: поріг стрибка зробити параметром per-SID у PRICE_SOURCES (для BTC 50% ок; для
#       валют/індексів/агро при підключенні сезонності потрібні інші значення, напр. 10–20%).

log = logging.getLogger('update')


class FetchError(Exception):
    """Мережа / відповідь джерела непридатні."""


class ValidationError(Exception):
    """Нові дані не пройшли перевірку — файл не перезаписується."""


class LockBusy(Exception):
    pass


# ─────────────────────────── СЕКРЕТИ / ЛОГ ───────────────────────────
def _secrets():
    return [v for v in (os.environ.get('SOSO_API_KEY', '').strip(),
                        os.environ.get('TG_BOT_TOKEN', '').strip()) if len(v) >= 6]


def scrub(s) -> str:
    s = str(s)
    for v in _secrets():
        s = s.replace(v, '***')
    return s


class _ScrubFilter(logging.Filter):
    def filter(self, record):
        record.msg = scrub(record.getMessage())
        record.args = ()
        return True


def setup_logging(to_file: bool):
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding='utf-8')
        except Exception:
            pass
    log.setLevel(logging.INFO)
    log.handlers.clear()
    fmt = logging.Formatter('%(asctime)s %(levelname)-7s %(message)s', '%Y-%m-%d %H:%M:%S')
    h = logging.StreamHandler(sys.stdout)
    h.setFormatter(fmt)
    h.addFilter(_ScrubFilter())
    log.addHandler(h)
    if to_file:
        settings.LOGS_DIR.mkdir(parents=True, exist_ok=True)
        fh = RotatingFileHandler(LOG_FILE, maxBytes=1_000_000, backupCount=5, encoding='utf-8')
        fh.setFormatter(fmt)
        fh.addFilter(_ScrubFilter())
        log.addHandler(fh)


# ─────────────────────────── ДАТИ ───────────────────────────
def utc_now() -> dt.datetime:
    return dt.datetime.now(dt.timezone.utc)


def utc_today() -> dt.date:
    return utc_now().date()


def prev_weekday(d: dt.date) -> dt.date:
    d -= dt.timedelta(days=1)
    while d.weekday() >= 5:
        d -= dt.timedelta(days=1)
    return d


def trading_lag(last: dt.date, today: dt.date) -> int:
    """Скільки торгових днів (пн–пт; свята США не враховуються — поріг 3 це покриває)
    мало б уже з'явитись після last. Дані за день D публікуються наступного дня, тому
    очікувана остання дата — попередній робочий день відносно today."""
    expected = prev_weekday(today)
    n, d = 0, last + dt.timedelta(days=1)
    while d <= expected:
        if d.weekday() < 5:
            n += 1
        d += dt.timedelta(days=1)
    return n


def _epoch(d: dt.date) -> int:
    return int(dt.datetime(d.year, d.month, d.day, tzinfo=dt.timezone.utc).timestamp())


# ─────────────────────────── HTTP ───────────────────────────
def _retry_after(body: bytes, headers) -> float:
    try:
        v = json.loads(body.decode('utf-8', 'replace')).get('details', {}).get('retry_after')
        if v is not None:
            return float(v)
    except Exception:
        pass
    try:
        return float(headers.get('Retry-After'))
    except Exception:
        return 30.0


def http_get(url: str, headers: dict | None = None, label: str = '',
             method: str = 'GET', data: bytes | None = None) -> bytes:
    """GET (або POST з data) з таймаутом і retry. 429 — чекаємо retry_after; 5xx і мережеві
    збої — backoff; інші 4xx — одразу FetchError. URL у лог не пишеться (може містити токен)."""
    hdrs = {'User-Agent': UA, 'Accept': 'application/json'}
    hdrs.update(headers or {})
    last = ''
    for attempt in range(1, HTTP_RETRIES + 1):
        req = urllib.request.Request(url, headers=hdrs, method=method, data=data)
        try:
            with urllib.request.urlopen(req, timeout=HTTP_TIMEOUT) as r:
                return r.read()
        except urllib.error.HTTPError as e:
            body = e.read()[:4000]
            last = f'HTTP {e.code}: {body[:300].decode("utf-8", "replace")}'
            if e.code == 429:
                wait = min(_retry_after(body, e.headers), RETRY_AFTER_MAX)
                log.warning(f'{label}: 429 Too Many Requests, чекаємо {wait:.0f} с (спроба {attempt}/{HTTP_RETRIES})')
                if attempt < HTTP_RETRIES:
                    time.sleep(wait)
                continue
            if 500 <= e.code < 600:
                log.warning(f'{label}: {last[:120]} (спроба {attempt}/{HTTP_RETRIES})')
                if attempt < HTTP_RETRIES:
                    time.sleep(HTTP_BACKOFF[attempt - 1])
                continue
            raise FetchError(f'{label}: {last}')
        except (urllib.error.URLError, socket.timeout, TimeoutError, ConnectionError, OSError) as e:
            last = f'{e.__class__.__name__}: {getattr(e, "reason", e)}'
            log.warning(f'{label}: мережа — {last} (спроба {attempt}/{HTTP_RETRIES})')
            if attempt < HTTP_RETRIES:
                time.sleep(HTTP_BACKOFF[attempt - 1])
    raise FetchError(f'{label}: не вдалося після {HTTP_RETRIES} спроб — {last}')


def get_json(url, headers=None, label=''):
    raw = http_get(url, headers, label)
    try:
        return json.loads(raw.decode('utf-8'))
    except ValueError:
        raise FetchError(f'{label}: відповідь не JSON ({raw[:120]!r})')


# ─────────────────────────── ФАЙЛИ ───────────────────────────
def atomic_write(path: Path, text: str):
    """tmp + fsync + os.replace; попередня версія -> <файл>.bak."""
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(path.name + '.tmp')
    with open(tmp, 'w', encoding='utf-8', newline='') as f:
        f.write(text)
        f.flush()
        os.fsync(f.fileno())
    if path.exists():
        shutil.copy2(path, path.with_name(path.name + '.bak'))
    os.replace(tmp, path)


def load_state() -> dict:
    try:
        return json.loads(STATE_FILE.read_text(encoding='utf-8'))
    except (OSError, ValueError):
        return {}


def save_state(state: dict):
    atomic_write(STATE_FILE, json.dumps(state, ensure_ascii=False, indent=1))


class Lock:
    """Lock-файл від паралельних запусків (O_EXCL). Завислий (> LOCK_STALE_SEC) знімається."""

    def __enter__(self):
        settings.LIVE_DIR.mkdir(parents=True, exist_ok=True)
        for _ in range(2):
            try:
                fd = os.open(LOCK_FILE, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
                os.write(fd, f'{os.getpid()} {utc_now().isoformat()}'.encode())
                os.close(fd)
                return self
            except FileExistsError:
                try:
                    age = time.time() - LOCK_FILE.stat().st_mtime
                except OSError:
                    continue
                if age > LOCK_STALE_SEC:
                    log.warning(f'Lock-файл завислий ({age / 60:.0f} хв) — знімаємо')
                    try:
                        LOCK_FILE.unlink()
                    except OSError:
                        pass
                    continue
                raise LockBusy(f'вже триває інший запуск (lock {age:.0f} с)')
        raise LockBusy('не вдалося взяти lock')

    def __exit__(self, *exc):
        try:
            LOCK_FILE.unlink()
        except OSError:
            pass


# ─────────────────────────── TELEGRAM ───────────────────────────
_tg_disabled_logged = False


def send_alert(state: dict, kind: str, text: str, dry: bool):
    """Одне повідомлення на тип проблеми на добу (UTC). Немає TG_* — тихо пропускаємо:
    у лог максимум один рядок «telegram disabled» за запуск (сама проблема й так
    залогована як ERROR/WARNING і видна на дашборді через meta)."""
    global _tg_disabled_logged
    token = os.environ.get('TG_BOT_TOKEN', '').strip()
    chat = os.environ.get('TG_CHAT_ID', '').strip()
    if not token or not chat:
        if not _tg_disabled_logged:
            log.info('telegram disabled (TG_BOT_TOKEN/TG_CHAT_ID не задані)')
            _tg_disabled_logged = True
        return
    today = utc_today().isoformat()
    sent = state.setdefault('alerts', {})
    if sent.get(kind) == today:
        log.info(f'Telegram [{kind}]: сьогодні вже надсилали — пропускаємо')
        return
    if dry:
        log.info(f'[DRY] Telegram [{kind}] надіслали б: {text}')
        return
    body = urllib.parse.urlencode({'chat_id': chat, 'text': f'COT dashboard · update_data\n{text}',
                                   'disable_web_page_preview': 'true'}).encode()
    try:
        http_get(f'https://api.telegram.org/bot{token}/sendMessage', {'Content-Type':
                 'application/x-www-form-urlencoded'}, 'Telegram', method='POST', data=body)
        sent[kind] = today
        log.info(f'Telegram [{kind}]: надіслано')
    except FetchError as e:
        log.error(f'Telegram [{kind}]: не вдалося надіслати — {e}')


# ─────────────────────────── ETF ───────────────────────────
F_API = (('ni', 'total_net_inflow'), ('cum', 'cum_net_inflow'),
         ('vt', 'total_value_traded'), ('na', 'total_net_assets'))


def _f2(v):
    if v is None or v == '':
        return None
    try:
        x = float(v)
    except (TypeError, ValueError):
        raise FetchError(f'нечислове значення «{v}»')
    if x != x or x in (float('inf'), float('-inf')):
        raise FetchError(f'нечислове значення «{v}»')
    return round(x, 2)


def fetch_soso(symbol: str) -> list[dict]:
    key = os.environ.get('SOSO_API_KEY', '').strip()
    if not key:
        raise FetchError('SOSO_API_KEY не задано (env або .env)')
    q = urllib.parse.urlencode({'symbol': symbol, 'country_code': 'US', 'limit': 300})
    j = get_json(f'{SOSO_BASE}/etfs/summary-history?{q}', {'x-soso-api-key': key}, 'SoSoValue')
    if not isinstance(j, dict):
        raise FetchError(f'SoSoValue: неочікуваний формат відповіді ({type(j).__name__})')
    if j.get('code') not in (0, '0'):
        raise FetchError(f'SoSoValue: code={j.get("code")} message={j.get("message")}')
    data = j.get('data')
    if isinstance(data, dict):
        data = data.get('list')
    if not isinstance(data, list) or not data:
        raise FetchError('SoSoValue: порожня відповідь (data без рядків)')
    out = {}
    for r in data:
        try:
            d = dt.date.fromisoformat(str(r['date'])[:10])
        except (KeyError, ValueError, TypeError):
            raise FetchError(f'SoSoValue: рядок без коректної дати: {str(r)[:120]}')
        out[d] = {'d': d, **{k: _f2(r.get(af)) for k, af in F_API}}
    return [out[k] for k in sorted(out)]


def _same(a, b):
    if a is None or b is None:
        return a is b
    return abs(a - b) <= 0.01


def merge_etf(base: list[dict], api: list[dict]):
    """Нові дні дописуються; дні з останніх REWRITE_LAST дат бази — перезаписуються
    (лише непорожні поля API); старші не чіпаються. Дірка всередині вікна API заповнюється."""
    by = {r['d']: dict(r) for r in base}
    dates = sorted(by)
    cutoff = dates[-REWRITE_LAST] if len(dates) >= REWRITE_LAST else dates[0]
    added, changed, skipped_old = [], [], 0
    for r in api:
        d = r['d']
        if d in by:
            if d < cutoff:
                skipped_old += 1
                continue
            old = by[d]
            diff = {k: (old[k], r[k]) for k, _ in F_API if r[k] is not None and not _same(old[k], r[k])}
            if diff:
                old.update({k: new for k, (_, new) in diff.items()})
                changed.append((d, diff))
        else:
            by[d] = dict(r)
            added.append(d)
    return [by[d] for d in sorted(by)], sorted(added), changed, skipped_old


def merge_csv_priority(base: list[dict], extra: list[dict]):
    """--import-csv: CSV має пріоритет на своїх датах (непорожні поля)."""
    by = {r['d']: dict(r) for r in base}
    added = changed = 0
    for r in extra:
        old = by.get(r['d'])
        if old is None:
            by[r['d']] = dict(r)
            added += 1
            continue
        upd = {k: r[k] for k, _ in F_API if r[k] is not None and not _same(old[k], r[k])}
        if upd:
            old.update(upd)
            changed += 1
    return [by[d] for d in sorted(by)], added, changed


def validate_etf(rows: list[dict], old: list[dict] | None):
    if not rows:
        raise ValidationError('ETF: порожній результат')
    ds = [r['d'] for r in rows]
    if len(set(ds)) != len(ds) or ds != sorted(ds):
        raise ValidationError('ETF: дублікати або порушене сортування дат')
    if old:
        if ds[-1] < old[-1]['d']:
            raise ValidationError(f'ETF: остання дата регресує {old[-1]["d"]} -> {ds[-1]}')
        if len(rows) < len(old):
            raise ValidationError(f'ETF: рядків поменшало {len(old)} -> {len(rows)}')
    for r in rows:
        ni, cum, vt, na = r['ni'], r['cum'], r['vt'], r['na']
        if ni is not None and abs(ni) > 50e9:
            raise ValidationError(f'ETF {r["d"]}: нереальний приток {ni}')
        if vt is not None and not (0 <= vt <= 1e12):
            raise ValidationError(f'ETF {r["d"]}: нереальний обсяг торгів {vt}')
        if na is not None and not (0 < na <= 5e12):
            raise ValidationError(f'ETF {r["d"]}: нереальні чисті активи {na}')
        if cum is not None and not (-1e12 <= cum <= 5e12):
            raise ValidationError(f'ETF {r["d"]}: нереальний сукупний приток {cum}')
    if rows[-1]['na'] is None or rows[-1]['ni'] is None:
        raise ValidationError(f'ETF: останній день {ds[-1]} без притоку/активів')


def etf_price_map() -> tuple[dict, str]:
    live = settings.LIVE_DIR / f'price_{ETF_PRICE_SID}.csv'
    px = etf_flows.read_prices_csv(live)
    if px:
        return px, str(live.name)
    local = settings.DATA_DIR / 'prices' / f'{ETF_PRICE_SID}.csv'
    return etf_flows.read_prices_csv(local), f'prices/{local.name}'


def load_etf_base():
    """(рядки, походження, старий payload). live -> seed; більше нічого (одне джерело правди)."""
    if ETF_FILE.exists():
        try:
            payload = json.loads(ETF_FILE.read_text(encoding='utf-8'))
            return etf_flows.daily_from_payload(payload), 'live', payload
        except (OSError, ValueError, KeyError, TypeError) as e:
            raise ValidationError(f'{ETF_FILE.name} пошкоджений ({e.__class__.__name__}: {e}) — '
                                  f'відновіть з {ETF_FILE.name}.bak або видаліть для ініціалізації з seed')
    if SEED_FILE.exists():
        return etf_flows.read_csv(SEED_FILE), 'seed', None
    raise ValidationError(f'немає ні {ETF_FILE}, ні seed {SEED_FILE}')


def _payload_meta(rows, old_payload, source, data_changed, price_src, today, now):
    last = rows[-1]['d']
    lag = trading_lag(last, today)
    old_meta = (old_payload or {}).get('meta', {})
    px_dates = [d for d, v in etf_price_map()[0].items() if v is not None]
    return {
        'updated_at': now.isoformat(timespec='seconds') if data_changed or not old_meta
        else old_meta.get('updated_at', now.isoformat(timespec='seconds')),
        'checked_at': now.isoformat(timespec='seconds'),
        'last_date': last.isoformat(),
        'source': source,
        'status': 'stale' if lag > STALE_TRADING_DAYS else ('ok' if data_changed else 'no_change'),
        'lag_trading_days': lag,
        'rows': len(rows),
        'price': {'sid': ETF_PRICE_SID, 'file': price_src,
                  'last_date': max(px_dates) if px_dates else None},
    }


def update_etf(args, state, results):
    today, now = utc_today(), utc_now()
    base, origin, old_payload = load_etf_base()
    old_rows = base if origin == 'live' else None
    log.info(f'ETF: база — {origin} ({len(base)} днів, {base[0]["d"]} … {base[-1]["d"]})')
    source = 'seed' if origin == 'seed' else (old_payload or {}).get('meta', {}).get('source', 'live')
    rows = base
    api_err = None
    try:
        api = fetch_soso(ETF_SYMBOL)
        log.info(f'ETF: API — {len(api)} днів ({api[0]["d"]} … {api[-1]["d"]})')
        rows, added, changed, skipped = merge_etf(rows, api)
        log.info(f'ETF: нових днів {len(added)}'
                 + (f' ({", ".join(d.isoformat() for d in added)})' if added else '')
                 + f', ревізій {len(changed)}, старших за вікно перезапису пропущено {skipped}')
        for d, diff in changed:
            log.info('ETF:   ревізія ' + d.isoformat() + ': ' + ', '.join(
                f'{k} {o if o is None else f"{o:,.2f}"} -> {n:,.2f}' for k, (o, n) in diff.items()))
        source = 'sosovalue-api'      # API відповіло і дані звірено (навіть якщо нових днів немає)
    except FetchError as e:
        api_err = e
    if api_err and not args.import_csv and origin == 'live':
        raise api_err
    # --import-csv ПІСЛЯ API: дати з CSV мають пріоритет навіть у вікні перезапису API
    if args.import_csv:
        extra = etf_flows.read_csv(args.import_csv)
        rows, a, c = merge_csv_priority(rows, extra)
        log.info(f'ETF: --import-csv {Path(args.import_csv).name}: {len(extra)} днів '
                 f'({extra[0]["d"]} … {extra[-1]["d"]}), додано {a}, змінено {c} (пріоритет CSV)')
        source = 'csv-import'
    validate_etf(rows, old_rows)

    px, price_src = etf_price_map()
    data_changed = origin == 'seed' or old_payload is None or \
        [(r['d'], r['ni'], r['cum'], r['vt'], r['na']) for r in rows] != \
        [(r['d'], r['ni'], r['cum'], r['vt'], r['na']) for r in (old_rows or [])]
    payload = etf_flows.build_payload(ETF_SYMBOL, rows, px)
    payload['meta'] = _payload_meta(rows, old_payload, source, data_changed, price_src, today, now)
    if api_err:
        # файл пишеться без API (ініціалізація з seed або --import-csv): це НЕ успішна перевірка —
        # checked_at порожній, тож дашборд одразу покаже «автооновлення не працює»
        payload['meta'].update(status='api_error', checked_at=None)
    m = payload['meta']
    px_changed = old_payload is not None and \
        (old_payload.get('daily', {}).get('px') != payload['daily']['px'])
    status_txt = 'оновлено' if data_changed else ('оновлено ціну' if px_changed else 'без змін')
    log.info(f'ETF: {status_txt}; last_date={m["last_date"]}, відставання {m["lag_trading_days"]} '
             f'торг. днів, ціна до {m["price"]["last_date"]} ({price_src})')
    if args.dry_run:
        log.info(f'[DRY] {ETF_FILE} не записано')
    else:
        atomic_write(ETF_FILE, json.dumps(payload, ensure_ascii=False, separators=(',', ':')))
        log.info(f'ETF: записано {ETF_FILE}')
    results['etf'] = m
    # ── сповіщення про відставання (окремо від помилок) ──
    last = rows[-1]['d']
    gap = (today - last).days
    if m['lag_trading_days'] > STALE_TRADING_DAYS:
        send_alert(state, 'etf_stale',
                   f'⚠ ETF BTC: API не віддає нові дані. Остання дата {last:%d.%m.%Y}, '
                   f'відставання {m["lag_trading_days"]} торг. днів.', args.dry_run)
    if gap >= GAP_WARN_DAYS:
        send_alert(state, 'etf_gap',
                   f'⚠ ETF BTC: відставання {gap} календарних днів. API віддає лише ~{API_WINDOW_DAYS} днів — '
                   f'скоро дірку не можна буде закрити з API, потрібен ручний CSV-експорт SoSoValue '
                   f'(update_data.py --etf --import-csv <файл>).', args.dry_run)
    if api_err:
        raise api_err


# ─────────────────────────── ЦІНИ ───────────────────────────
def fetch_yahoo(ticker: str, start: dt.date) -> dict[str, float]:
    q = urllib.parse.urlencode({'interval': '1d', 'period1': _epoch(start),
                                'period2': int(time.time()) + 86400})
    j = get_json(f'https://query1.finance.yahoo.com/v8/finance/chart/{urllib.parse.quote(ticker)}?{q}',
                 {'User-Agent': 'Mozilla/5.0'}, 'Yahoo')
    try:
        res = j['chart']['result'][0]
        meta = res['meta']
        ts = res.get('timestamp') or []
        closes = res['indicators']['quote'][0]['close']
    except (KeyError, IndexError, TypeError):
        err = (j.get('chart') or {}).get('error') if isinstance(j, dict) else None
        raise FetchError(f'Yahoo: неочікуваний формат ({err or "немає chart.result"})')
    if meta.get('dataGranularity') != '1d':
        raise FetchError(f'Yahoo: гранулярність {meta.get("dataGranularity")} замість 1d')
    off = int(meta.get('gmtoffset') or 0)
    out = {}
    for t, c in zip(ts, closes):
        if c is None:
            continue
        out[dt.datetime.fromtimestamp(t + off, dt.timezone.utc).date().isoformat()] = float(c)
    return out


def fetch_coinbase(product: str, start: dt.date) -> dict[str, float]:
    out, s, end = {}, start, utc_today()
    while s <= end:
        e = min(s + dt.timedelta(days=299), end)
        q = urllib.parse.urlencode({'granularity': 86400, 'start': s.isoformat(), 'end': e.isoformat()})
        rows = get_json(f'https://api.exchange.coinbase.com/products/{product}/candles?{q}', None, 'Coinbase')
        if not isinstance(rows, list):
            raise FetchError(f'Coinbase: неочікуваний формат ({str(rows)[:120]})')
        for r in rows:                         # [time, low, high, open, close, volume]
            out[dt.datetime.fromtimestamp(r[0], dt.timezone.utc).date().isoformat()] = float(r[4])
        s = e + dt.timedelta(days=1)
        time.sleep(0.4)
    return out


def fetch_kraken(pair: str, start: dt.date) -> dict[str, float]:
    q = urllib.parse.urlencode({'pair': pair, 'interval': 1440, 'since': _epoch(start)})
    j = get_json(f'https://api.kraken.com/0/public/OHLC?{q}', None, 'Kraken')
    if not isinstance(j, dict) or j.get('error'):
        raise FetchError(f'Kraken: {j.get("error") if isinstance(j, dict) else j}')
    res = {k: v for k, v in j.get('result', {}).items() if k != 'last'}
    if not res:
        raise FetchError('Kraken: порожній result')
    out = {}
    for r in next(iter(res.values())):          # [time, open, high, low, close, vwap, volume, count]
        out[dt.datetime.fromtimestamp(int(r[0]), dt.timezone.utc).date().isoformat()] = float(r[4])
    return out


FETCHERS = {'yahoo': fetch_yahoo, 'coinbase': fetch_coinbase, 'kraken': fetch_kraken}


def validate_price(sid, merged: dict, old: dict, touched: list[str]):
    if not merged:
        raise ValidationError(f'{sid}: порожній ряд цін')
    if old:
        if max(merged) < max(old):
            raise ValidationError(f'{sid}: остання дата регресує {max(old)} -> {max(merged)}')
        if len(merged) < len(old):
            raise ValidationError(f'{sid}: рядків поменшало {len(old)} -> {len(merged)}')
    keys = sorted(merged)
    pos = {d: i for i, d in enumerate(keys)}
    for d in touched:
        v = merged[d]
        if not (v > 0):
            raise ValidationError(f'{sid} {d}: невалідна ціна {v}')
        i = pos[d]
        if i > 0:
            p = merged[keys[i - 1]]
            if p > 0 and abs(v / p - 1) > PRICE_MAX_JUMP:
                raise ValidationError(f'{sid} {d}: стрибок {p:,.2f} -> {v:,.2f} (>{PRICE_MAX_JUMP:.0%})')


def update_price(sid: str, args, state, results):
    if sid not in PRICE_SOURCES:
        raise ValidationError(f'{sid}: немає в PRICE_SOURCES')
    path = settings.LIVE_DIR / f'price_{sid}.csv'
    old = etf_flows.read_prices_csv(path)
    base, origin = old, 'live'
    if not base:
        local = settings.DATA_DIR / 'prices' / f'{sid}.csv'
        base = etf_flows.read_prices_csv(local)
        origin = f'prices/{local.name}' if base else 'немає'
    today = utc_today()
    start = (dt.date.fromisoformat(max(base)) - dt.timedelta(days=PRICE_OVERLAP_DAYS)) if base else PRICE_INIT_START
    log.info(f'Ціна {sid}: база — {origin} ({len(base)} днів, до {max(base) if base else "—"}), запит від {start}')
    errors, fresh, used = [], None, None
    for src, ticker in PRICE_SOURCES[sid]:
        try:
            got = FETCHERS[src](ticker, start)
            # сьогоднішня свічка ще не закрита — не пишемо
            got = {d: v for d, v in got.items() if d < today.isoformat()}
            if not got:
                raise FetchError(f'{src}: порожня відповідь')
            fresh, used = got, f'{src}:{ticker}'
            break
        except FetchError as e:
            errors.append(str(e))
            log.warning(f'Ціна {sid}: джерело {src} не спрацювало — {e}')
    if fresh is None:
        raise FetchError(f'{sid}: усі джерела цін недоступні — ' + ' | '.join(errors))
    added = sorted(d for d in fresh if d not in base)
    changed = sorted(d for d in fresh if d in base and abs(base[d] - fresh[d]) > 1e-9)
    merged = dict(base)
    merged.update(fresh)
    validate_price(sid, merged, old, added + changed)
    log.info(f'Ціна {sid}: джерело {used}, отримано {len(fresh)} днів ({min(fresh)} … {max(fresh)}), '
             f'нових {len(added)}, виправлених {len(changed)}, остання {max(merged)} = {merged[max(merged)]:,.2f}')
    st = state.setdefault('price', {}).setdefault(sid, {})
    if not added and not changed and path.exists():
        log.info(f'Ціна {sid}: без змін')
        status = 'no_change'
    else:
        status = 'ok'
        if args.dry_run:
            log.info(f'[DRY] {path} не записано')
        else:
            text = 'Date,Close\n' + ''.join(f'{d},{merged[d]}\n' for d in sorted(merged))
            atomic_write(path, text)
            log.info(f'Ціна {sid}: записано {path}')
    if not args.dry_run:
        st.update({'source': used, 'last_date': max(merged), 'status': status,
                   'checked_at': utc_now().isoformat(timespec='seconds')})
        if status == 'ok':
            st['updated_at'] = st['checked_at']
    results.setdefault('price', {})[sid] = {'source': used, 'last_date': max(merged), 'status': status}


# ─────────────────────────── MAIN ───────────────────────────
def make_seed(args) -> int:
    rows = etf_flows.read_daily(ETF_SYMBOL)
    log.info(f'Seed: {len(rows)} днів ({rows[0]["d"]} … {rows[-1]["d"]}) з {etf_flows.IMPORT_DIR}')
    if args.dry_run:
        log.info(f'[DRY] {SEED_FILE} не записано')
        return 0
    etf_flows.write_seed(rows, SEED_FILE)
    back = etf_flows.read_csv(SEED_FILE)
    if [(r['d'], r['ni'], r['cum'], r['vt'], r['na']) for r in back] != \
            [(r['d'], *(None if r[k] is None else round(r[k], 2) for k in ('ni', 'cum', 'vt', 'na'))) for r in rows]:
        log.error('Seed: перечитаний файл не збігається з джерелом!')
        return 1
    log.info(f'Seed: записано {SEED_FILE} ({SEED_FILE.stat().st_size:,} байт), перевірено перечитуванням')
    return 0


def main() -> int:
    ap = argparse.ArgumentParser(description='Оновлення live-даних ETF + цін (без редеплою).')
    ap.add_argument('--etf', action='store_true', help='оновити потоки ETF BTC з SoSoValue')
    ap.add_argument('--price', action='store_true', help='оновити денні ціни (за замовчуванням BTC)')
    ap.add_argument('--sid', nargs='+', default=[ETF_PRICE_SID], metavar='SID',
                    help=f'SID для --price або "all" ({", ".join(PRICE_SOURCES)})')
    ap.add_argument('--import-csv', metavar='FILE', help='злити CSV-експорт SoSoValue (пріоритет на його датах)')
    ap.add_argument('--make-seed', action='store_true', help='записати seed/etf_btc_seed.csv з data/etf/import')
    ap.add_argument('--dry-run', action='store_true', help='нічого не записувати й не надсилати')
    args = ap.parse_args()
    setup_logging(to_file=True)

    if not (args.etf or args.price or args.make_seed):
        ap.print_usage()
        log.error('Потрібно хоча б одне з --etf / --price / --make-seed')
        return 2
    if args.import_csv and not args.etf:
        log.error('--import-csv працює лише разом з --etf')
        return 2
    if args.import_csv and not Path(args.import_csv).is_file():
        log.error(f'--import-csv: файл не знайдено: {args.import_csv}')
        return 2
    sids = list(PRICE_SOURCES) if [s.lower() for s in args.sid] == ['all'] else [s.upper() for s in args.sid]

    log.info(f'══ update_data {"(DRY-RUN) " if args.dry_run else ""}DATA_DIR={settings.DATA_DIR} '
             f'задачі: {" ".join(k for k in ("etf", "price", "make_seed") if getattr(args, k))}')
    if args.make_seed:
        rc = make_seed(args)
        if not (args.etf or args.price):
            return rc

    failures: list[tuple[str, str]] = []
    results: dict = {}
    try:
        lock = Lock() if not args.dry_run else None
        if lock:
            lock.__enter__()
    except LockBusy as e:
        log.warning(f'{e} — вихід без змін')
        return 3
    state = load_state()
    try:
        # ціни першими — тоді ETF-графік одразу отримає свіжу ціну
        if args.price:
            for sid in sids:
                try:
                    update_price(sid, args, state, results)
                except (FetchError, ValidationError, OSError) as e:
                    log.error(f'Ціна {sid}: ПОМИЛКА — {e}. Старий файл не змінено.')
                    failures.append((f'price_{sid}', str(e)))
        if args.etf:
            try:
                update_etf(args, state, results)
            except (FetchError, ValidationError, OSError, etf_flows.EtfParseError) as e:
                done = ('ETF-файл записано без API (seed/CSV), status=api_error'
                        if 'etf' in results else 'Старий файл не змінено')
                log.error(f'ETF: ПОМИЛКА — {e}. {done}.')
                failures.append(('etf', str(e)))
        elif args.price and ETF_PRICE_SID in sids and ETF_FILE.exists() and not failures:
            # лише --price: перебудувати px у ETF-файлі (без запиту до API)
            try:
                payload = json.loads(ETF_FILE.read_text(encoding='utf-8'))
                rows = etf_flows.daily_from_payload(payload)
                px, price_src = etf_price_map()
                new = etf_flows.build_payload(ETF_SYMBOL, rows, px)
                if new['daily']['px'] != payload['daily']['px']:
                    meta = payload.get('meta', {})
                    meta['price'] = {'sid': ETF_PRICE_SID, 'file': price_src,
                                     'last_date': max(px) if px else None}
                    new['meta'] = meta
                    if not args.dry_run:
                        atomic_write(ETF_FILE, json.dumps(new, ensure_ascii=False, separators=(',', ':')))
                    log.info(f'ETF: оновлено лише ціну на графіку ({price_src})')
            except (OSError, ValueError, KeyError) as e:
                log.error(f'ETF: не вдалося оновити ціну у {ETF_FILE.name} — {e}')
                failures.append(('etf_px', str(e)))
        for kind, msg in failures:
            send_alert(state, f'error_{kind}', f'❌ Помилка оновлення ({kind}): {msg[:500]}', args.dry_run)
        if not args.dry_run:
            state['last_run'] = {'at': utc_now().isoformat(timespec='seconds'),
                                 'ok': not failures, 'failures': [k for k, _ in failures]}
            try:
                save_state(state)
            except OSError as e:
                log.error(f'Не вдалося зберегти {STATE_FILE.name}: {e}')
    finally:
        if lock:
            lock.__exit__(None, None, None)

    if failures:
        log.error(f'══ Завершено з помилками: {", ".join(k for k, _ in failures)}')
        return 1
    log.info('══ Готово')
    return 0


if __name__ == '__main__':
    sys.exit(main())
