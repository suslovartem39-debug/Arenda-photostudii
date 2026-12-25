# -*- coding: utf-8 -*-
"""
Конфигурация приложения: секреты и параметры читаются из окружения
(файл .env или переменные среды). Образец — .env.example.
"""
import os

from dotenv import load_dotenv

load_dotenv()

# Ключ для подписи сессионных cookie
SECRET_KEY = os.environ.get("SECRET_KEY", "dev-secret-change-me")

# Учётная запись администратора
ADMIN_EMAIL = os.environ.get("ADMIN_EMAIL", "admin@example.com")
ADMIN_PASSWORD = os.environ.get("ADMIN_PASSWORD", "change-me")

# Путь к базе Access. Относительный путь разворачиваем от папки проекта,
# иначе ODBC-драйвер Access может не найти файл.
_DB_PATH = os.environ.get("DB_PATH", "Фотостудия.mdb")
if not os.path.isabs(_DB_PATH):
    _DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), _DB_PATH)
DB_PATH = _DB_PATH
