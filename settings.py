"""Спільні налаштування для app.py / update_data.py / generate.py.

DATA_DIR — каталог даних:
  1) змінна оточення DATA_DIR, якщо задана;
  2) /app/data, якщо існує (persistent volume у Docker/Coolify);
  3) ./data поруч із кодом (локально).

.env (локально) підвантажується через python-dotenv, якщо він встановлений.
У контейнері .env немає — змінні задаються в Coolify. Значення секретів цей модуль
ніде не друкує.
"""
import os
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent

try:
    from dotenv import load_dotenv
    # override=False: змінні оточення (Coolify) мають пріоритет над .env
    load_dotenv(BASE_DIR / '.env', override=False)
except ImportError:
    pass


def _data_dir():
    env = os.environ.get('DATA_DIR', '').strip()
    if env:
        return Path(env).expanduser().resolve()
    docker = Path('/app/data')
    if docker.is_dir():
        return docker
    return BASE_DIR / 'data'


DATA_DIR = _data_dir()
LIVE_DIR = DATA_DIR / 'live'          # etf_btc.json, price_<SID>.csv, update_state.json
LOGS_DIR = DATA_DIR / 'logs'          # update.log
SEED_DIR = BASE_DIR / 'seed'          # у git: etf_btc_seed.csv (лише для ініціалізації)
