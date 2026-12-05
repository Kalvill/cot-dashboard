"""Потоки спотових ETF (US) з експорту SoSoValue.

Джерело — CSV-експорти SoSoValue у data/etf/import/ (заголовки російською).
Назва: <SYMBOL>_<остання дата>.csv, напр. BTC_2026-12-03.csv; приймається будь-який
файл, що починається з <SYMBOL> (BTC.csv, BTC.csv.csv, BTC (1).csv ...). Якщо файлів
кілька — вони зливаються по даті без дублікатів, новіший (за mtime) перекриває старіший.
Ніякого API: модуль тільки читає файли.

load_etf(symbol) -> {'daily': {...}, 'weekly': {...}, 'monthly': {...}, 'last': 'yyyy-mm-dd'}
Кожен період — колонкові масиви, від найстаршої дати до найновішої:
  d   — дата (yyyy-mm-dd; для тижня/місяця — останній торговий день періоду)
  ni  — чистий приток (сума за період)
  cum — сукупний чистий приток (останній день періоду)
  vt  — обсяг торгів (сума за період)
  na  — чисті активи (останній день періоду)
  px  — ціна close з data/prices/<SID>.csv на дату (None, якщо дати немає)

Запуск: python etf_flows.py — друкує перевірку парсингу, нічого не пише.
"""
import csv
from datetime import date
from pathlib import Path

BASE_DIR = Path(__file__).parent
IMPORT_DIR = BASE_DIR / 'data' / 'etf' / 'import'
PRICES_DIR = BASE_DIR / 'data' / 'prices'

# ETH додається одним рядком (+ PRICE_SID)
SYMBOLS = ['BTC']
PRICE_SID = {'BTC': 'BTC', 'ETH': 'ETH_CASH'}

# ключові слова в заголовку -> поле (нижній регістр). Перша альтернатива — експорт SoSoValue
# (рос.), друга — англійські назви полів API, ними записаний seed/etf_btc_seed.csv
COL_KEYS = [
    ('date',               ('дата', 'date')),
    ('total_net_inflow',   ('ежедневный приток', 'total_net_inflow')),
    ('cum_net_inflow',     ('совокупный', 'cum_net_inflow')),
    ('total_value_traded', ('стоимость торгов', 'total_value_traded')),
    ('total_net_assets',   ('чистая стоимость активов', 'total_net_assets')),
]
SEED_HEADER = [f for f, _ in COL_KEYS]


class EtfParseError(Exception):
    pass


def _src_files(symbol):
    """Усі експорти символу в data/etf/import: BTC.csv, BTC.csv.csv (Windows дописує
    друге розширення), BTC_2026-12-04.csv тощо. Від найстаршого до найновішого (mtime),
    щоб при злитті новіший файл перекривав старіший."""
    files = [p for p in IMPORT_DIR.glob(f'{symbol}*.csv')
             if p.is_file() and (p.name[len(symbol)] in '._ -')]
    if not files:
        raise FileNotFoundError(f'немає файлу {IMPORT_DIR / (symbol + ".csv")}')
    return sorted(files, key=lambda p: (p.stat().st_mtime, p.name))


def _src_file(symbol):
    """Найновіший експорт символу (для діагностичного виводу)."""
    return _src_files(symbol)[-1]


def _num(s):
    """'-715,607,611.59' -> -715607611.59; 'Not updated' / '' -> None."""
    s = (s or '').strip().replace(',', '')
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def _date(s):
    """'2026/12/3' (експорт SoSoValue) або '2026-12-03' (API / seed) -> date(2026, 12, 3)."""
    s = s.strip()
    y, m, d = (int(x) for x in s.replace('-', '/').split('/'))
    return date(y, m, d)


def _map_cols(header):
    low = [h.strip().lower() for h in header]
    idx = {}
    for field, keys in COL_KEYS:
        hits = [i for i, h in enumerate(low) if any(k in h for k in keys)]
        if len(hits) != 1:
            raise EtfParseError(
                f'колонку «{field}» (ключі {keys}) не розпізнано однозначно '
                f'(збігів: {len(hits)}). Заголовки файлу: {header}')
        idx[field] = hits[0]
    return idx


def read_csv(path):
    """Один CSV (експорт SoSoValue або seed) -> денні рядки, старші перші."""
    path = Path(path)
    rows = _read_file(path)
    if not rows:
        raise EtfParseError(f'{path.name}: немає рядків з даними')
    return [rows[k] for k in sorted(rows)]


def write_seed(rows, path):
    """Денні рядки -> CSV з англійськими заголовками полів API (для seed/)."""
    def f(v):
        return '' if v is None else f'{v:.2f}'
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, 'w', encoding='utf-8', newline='') as fh:
        w = csv.writer(fh)
        w.writerow(SEED_HEADER)
        for r in rows:
            w.writerow([r['d'].isoformat(), f(r['ni']), f(r['cum']), f(r['vt']), f(r['na'])])


def _read_file(path):
    """Один CSV-експорт -> {date: рядок}."""
    with open(path, encoding='utf-8-sig', newline='') as f:
        rows = list(csv.reader(f))
    if not rows:
        raise EtfParseError(f'{path.name}: порожній файл')
    idx = _map_cols(rows[0])
    out = {}
    for r in rows[1:]:
        if not r or not r[idx['date']].strip():
            continue
        try:
            dt = _date(r[idx['date']])
        except ValueError:
            raise EtfParseError(f'{path.name}: неочікувана дата «{r[idx["date"]]}» '
                                f'(очікується YYYY/M/D або YYYY-MM-DD)')
        out[dt] = {'d': dt,
                   'ni':  _num(r[idx['total_net_inflow']]),
                   'cum': _num(r[idx['cum_net_inflow']]),
                   'vt':  _num(r[idx['total_value_traded']]),
                   'na':  _num(r[idx['total_net_assets']])}
    return out


def read_daily(symbol):
    """Денні рядки з усіх експортів символу, злиті по даті (без дублікатів),
    відсортовані за датою (старші перші). Для однієї дати новіший файл перекриває
    старіший, але порожнє поле ('Not updated') не затирає вже відоме значення."""
    out = {}
    for path in _src_files(symbol):
        for dt, row in _read_file(path).items():
            old = out.get(dt)
            if old is None:
                out[dt] = row
            else:
                for k in ('ni', 'cum', 'vt', 'na'):
                    if row[k] is not None:
                        old[k] = row[k]
    if not out:
        raise EtfParseError(f'{symbol}: немає рядків з даними')
    return [out[k] for k in sorted(out)]


def _load_prices(symbol):
    """close з кешу data/prices/<SID>.csv: {'yyyy-mm-dd': float}. Немає файлу — {}."""
    return read_prices_csv(PRICES_DIR / f'{PRICE_SID.get(symbol, symbol)}.csv')


def _sum(vals):
    vals = [v for v in vals if v is not None]
    return sum(vals) if vals else None


def _last(vals):
    for v in reversed(vals):
        if v is not None:
            return v
    return None


def _aggregate(daily, keyfn):
    """Групування денних рядків: суми для ni/vt, останнє значення для cum/na."""
    groups, order = {}, []
    for r in daily:
        k = keyfn(r['d'])
        if k not in groups:
            groups[k] = []
            order.append(k)
        groups[k].append(r)
    out = []
    for k in order:
        g = groups[k]
        out.append({'d': g[-1]['d'],
                    'ni':  _sum(x['ni'] for x in g),
                    'vt':  _sum(x['vt'] for x in g),
                    'cum': _last([x['cum'] for x in g]),
                    'na':  _last([x['na'] for x in g])})
    return out


def _columns(rows, px):
    def r2(v):
        return None if v is None else round(v, 2)
    return {'d':   [r['d'].isoformat() for r in rows],
            'ni':  [r2(r['ni']) for r in rows],
            'cum': [r2(r['cum']) for r in rows],
            'vt':  [r2(r['vt']) for r in rows],
            'na':  [r2(r['na']) for r in rows],
            'px':  [px.get(r['d'].isoformat()) for r in rows]}


def build_payload(symbol, daily, px):
    """Денні рядки + ціни {'yyyy-mm-dd': close} -> payload для графіка (той самий формат,
    що вшивається в HTML і лежить у DATA_DIR/live/etf_<symbol>.json)."""
    # тиждень US-торгівлі пн–пт = ISO-тиждень; дата — останній торговий день
    weekly = _aggregate(daily, lambda d: d.isocalendar()[:2])
    monthly = _aggregate(daily, lambda d: (d.year, d.month))
    return {'symbol': symbol,
            'last': daily[-1]['d'].isoformat(),
            'daily': _columns(daily, px),
            'weekly': _columns(weekly, px),
            'monthly': _columns(monthly, px)}


def daily_from_payload(payload):
    """Зворотне до build_payload: колонки 'daily' -> денні рядки (для злиття з API)."""
    D = payload['daily']
    return [{'d': _date(D['d'][i]), 'ni': D['ni'][i], 'cum': D['cum'][i],
             'vt': D['vt'][i], 'na': D['na'][i]} for i in range(len(D['d']))]


def read_prices_csv(path):
    """CSV Date,Close -> {'yyyy-mm-dd': float}. Немає файлу — {}."""
    px = {}
    path = Path(path)
    if not path.exists():
        return px
    with open(path, encoding='utf-8-sig', newline='') as f:
        for r in csv.DictReader(f):
            v = _num(r.get('Close'))
            if r.get('Date') and v is not None:
                px[r['Date'].strip()[:10]] = v
    return px


def load_etf(symbol):
    return build_payload(symbol, read_daily(symbol), _load_prices(symbol))


def cum_check(daily, rel_tol=0.01, abs_tol=0.5e6):
    """cum[t] - cum[t-1] ≈ ni[t]. Повертає (перевірено, список розбіжностей)."""
    bad, n = [], 0
    for prev, cur in zip(daily, daily[1:]):
        if None in (prev['cum'], cur['cum'], cur['ni']):
            continue
        n += 1
        diff = cur['cum'] - prev['cum']
        if abs(diff - cur['ni']) > max(rel_tol * abs(cur['ni']), abs_tol):
            bad.append((cur['d'].isoformat(), cur['ni'], diff))
    return n, bad


def _fmt(v):
    return '—' if v is None else f'{v:,.2f}'


def main():
    for sym in SYMBOLS:
        print(f'═══ {sym} ═══')
        try:
            daily = read_daily(sym)
            data = load_etf(sym)
        except (FileNotFoundError, EtfParseError) as e:
            print(f'  ✗ {e}')
            continue
        for p in _src_files(sym):
            print(f'  файл: {p}')
        print(f'  рядків: {len(daily)}  діапазон: {daily[0]["d"]} … {daily[-1]["d"]}')
        print(f'  тижнів: {len(data["weekly"]["d"])}  місяців: {len(data["monthly"]["d"])}')
        px_n = sum(v is not None for v in data['daily']['px'])
        print(f'  ціна знайдена для {px_n}/{len(daily)} днів')
        print('  перші 3 рядки (найновіші):')
        for r in reversed(daily[-3:]):
            print(f'    {r["d"]}  приток={_fmt(r["ni"])}  сукупний={_fmt(r["cum"])}  '
                  f'торги={_fmt(r["vt"])}  активи={_fmt(r["na"])}')
        n, bad = cum_check(daily)
        print(f'  контроль cum: перевірено {n} днів, розбіжностей {len(bad)}')
        for d, ni, diff in bad[:10]:
            print(f'    {d}: приток={_fmt(ni)}  Δcum={_fmt(diff)}')


if __name__ == '__main__':
    main()
