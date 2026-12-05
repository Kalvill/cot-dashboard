FROM python:3.12-slim
WORKDIR /app
COPY requirements.txt .
RUN pip install -r requirements.txt
COPY . .
RUN mkdir -p /app/output
EXPOSE 5000
# gunicorn замість dev-сервера Flask. 1 воркер × 4 потоки: SQLite (users.db) пише один процес,
# _status_cache спільний; при тимчасовому випадковому SECRET_KEY кілька воркерів мали б різні
# ключі й «губили» б сесії. Навантаження мале — потоків достатньо.
CMD ["gunicorn", "--workers", "1", "--threads", "4", "--bind", "0.0.0.0:5000", "--timeout", "60", "--access-logfile", "-", "--error-logfile", "-", "app:app"]