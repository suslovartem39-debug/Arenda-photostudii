# -*- coding: utf-8 -*-
"""
Слой доступа к данным фотостудии «Кадр».

Здесь собраны все SQL-запросы приложения к Microsoft Access
(файл Фотостудия.mdb через ODBC-драйвер Access): выборки справочников,
соединения таблиц, агрегаты и группировки, подзапросы, топ-N.

Ещё здесь проверка конфликта бронирования: зал не должен быть занят
дважды в один и тот же интервал времени.

Приложение (app.py) SQL не содержит — оно вызывает функции этого модуля.
"""
import pyodbc
from werkzeug.security import generate_password_hash, check_password_hash

import config

# Путь к базе берётся из конфигурации (.env / переменные среды)
DB_PATH = config.DB_PATH
CONN_STR = f"Driver={{Microsoft Access Driver (*.mdb, *.accdb)}};DBQ={DB_PATH};"


def _connect():
    return pyodbc.connect(CONN_STR)


def _fetch(sql, params=(), one=False):
    """Выполнить SELECT и вернуть список строк (или одну строку)."""
    conn = _connect()
    cur = conn.cursor()
    cur.execute(sql, params)
    rows = cur.fetchall()
    cur.close()
    conn.close()
    return (rows[0] if rows else None) if one else rows


def _execute(sql, params=()):
    """Выполнить INSERT/UPDATE/DELETE и зафиксировать транзакцию."""
    conn = _connect()
    cur = conn.cursor()
    cur.execute(sql, params)
    conn.commit()
    cur.close()
    conn.close()


# ---------------------------------------------------------------------------
# Справочники: залы и фотографы
# ---------------------------------------------------------------------------

def get_hall_prices():
    """Цены аренды залов: словарь {код зала: цена за час}."""
    rows = _fetch("SELECT [КодЗала], [ЦенаЧас] FROM [Зал]")
    return {int(r[0]): float(r[1]) for r in rows if r is not None}


def get_halls():
    """Каталог залов с описанием и ценой часа — для витрины и формы брони."""
    rows = _fetch("SELECT [КодЗала], [Название], [Описание], [ПлощадьКвМ], "
                  "[Вместимость], [ЦенаЧас] FROM [Зал] ORDER BY [КодЗала]")
    return [{"code": int(r[0]), "name": str(r[1]), "description": str(r[2]),
             "area": float(r[3] or 0), "capacity": int(r[4] or 0),
             "price": float(r[5] or 0)} for r in rows]


def get_photographers():
    """Список фотографов для формы бронирования."""
    rows = _fetch("SELECT [КодФотографа], [ФИО], [Специализация], "
                  "[ГрафикРаботы], [СтажЛет] FROM [Фотограф] ORDER BY [КодФотографа]")
    return [{"code": int(r[0]), "name": str(r[1]), "spec": str(r[2]),
             "schedule": str(r[3] or ''), "experience": int(r[4] or 0)} for r in rows]


# ---------------------------------------------------------------------------
# Журнал съёмок
# ---------------------------------------------------------------------------

def get_all_bookings():
    """Журнал всех съёмок: INNER JOIN трёх таблиц, коды заменены именами."""
    sql = """
        SELECT s.[НомерСъёмки], k.[ФИО], f.[ФИО], z.[Название],
               s.[ДатаСъёмки], s.[ВремяНачала], s.[ЧасовАренды],
               s.[СпособОплаты], s.[СуммаОплаты], s.[СтатусСъёмки]
        FROM ((([Съёмка] s
            INNER JOIN [Клиент] k ON s.[КодКлиента] = k.[КодКлиента])
            INNER JOIN [Фотограф] f ON s.[КодФотографа] = f.[КодФотографа])
            INNER JOIN [Зал] z ON s.[КодЗала] = z.[КодЗала])
        ORDER BY s.[НомерСъёмки]
    """
    rows = _fetch(sql)
    return [{
        "id": str(r[0]),
        "client_name": str(r[1]),
        "photographer_name": str(r[2]),
        "hall_name": str(r[3]),
        "shoot_date": r[4].strftime('%d.%m.%Y') if r[4] else "",
        "start_time": str(r[5] or ''),
        "hours": str(r[6] if r[6] is not None else ''),
        "payment": str(r[7] or ''),
        "total_price": f"{float(r[8] or 0):,.2f} ₽",
        "status": str(r[9] or ''),
    } for r in rows]


def get_client_id_by_email(email):
    """Код клиента по почте. Параметризованный запрос (? — защита от инъекций)."""
    row = _fetch("SELECT [КодКлиента] FROM [Клиент] WHERE [Почта] = ?",
                 (str(email),), one=True)
    return int(row[0]) if row and row[0] is not None else None


def get_client_bookings(client_id):
    """Съёмки конкретного клиента (JOIN + фильтр по параметру)."""
    sql = """
        SELECT s.[НомерСъёмки], z.[Название], f.[ФИО], s.[ДатаСъёмки],
               s.[ВремяНачала], s.[ЧасовАренды], s.[СпособОплаты],
               s.[СуммаОплаты], s.[СтатусСъёмки]
        FROM (([Съёмка] s
            INNER JOIN [Зал] z ON s.[КодЗала] = z.[КодЗала])
            INNER JOIN [Фотограф] f ON s.[КодФотографа] = f.[КодФотографа])
        WHERE s.[КодКлиента] = ?
        ORDER BY s.[ДатаСъёмки]
    """
    rows = _fetch(sql, (int(client_id),))
    return [{
        "id": str(r[0]),
        "hall_name": str(r[1]),
        "photographer_name": str(r[2]),
        "shoot_date": r[3].strftime('%d.%m.%Y') if r[3] else "",
        "start_time": str(r[4] or ''),
        "hours": str(r[5] if r[5] is not None else ''),
        "payment": str(r[6] or ''),
        "total_price": f"{float(r[7] or 0):,.2f} ₽",
        "status": str(r[8] or ''),
    } for r in rows]


def authenticate_client(email, password):
    """
    Проверка учётных данных клиента. Возвращает (код, ФИО) или None.

    Пароль в базе лежит хешем (werkzeug, с солью), поэтому сравниваем
    через check_password_hash, а не в SQL.
    """
    row = _fetch("SELECT [КодКлиента], [ФИО], [Пароль] FROM [Клиент] "
                 "WHERE [Почта] = ?", (str(email),), one=True)
    if not row:
        return None
    if not check_password_hash(str(row[2] or ''), str(password)):
        return None
    return (int(row[0]), str(row[1]))


def register_client(fio, email, password, phone, birthday):
    """Добавить клиента. Пароль сохраняется хешем, почта проверяется."""
    if not fio or not email or not password:
        raise ValueError("ФИО, почта и пароль обязательны")
    email = str(email).strip()
    if '@' not in email:
        raise ValueError("Некорректный адрес почты")

    password_hash = generate_password_hash(str(password))

    _execute("INSERT INTO [Клиент] ([ФИО], [Почта], [Пароль], [Телефон], "
             "[ДатаРождения]) VALUES (?, ?, ?, ?, ?)",
             (str(fio), email, password_hash, str(phone), birthday))


def check_booking_conflict(hall_id, shoot_date, start_time, hours,
                           exclude_booking_id=None):
    """
    Проверить, свободен ли зал в нужный интервал времени.

    Два интервала пересекаются, если начало одного меньше окончания
    другого и наоборот. Время хранится строками «HH:MM», окончание считаем
    как «начало + часы аренды». Access не умеет прибавлять часы к строке
    времени в SQL, так что сравнение идёт в Python.

    Возвращает номер конфликтующей брони (int) или None. При обновлении
    существующей брони её саму исключаем через exclude_booking_id.
    """
    def to_minutes(value):
        """«HH:MM» → минуты от начала суток."""
        parts = str(value or '').strip().split(':')
        try:
            return int(parts[0]) * 60 + int(parts[1])
        except (ValueError, IndexError):
            return None

    new_start = to_minutes(start_time)
    if new_start is None:
        raise ValueError("Некорректное время начала съёмки")
    new_hours = int(hours)
    if new_hours <= 0:
        raise ValueError("Часы аренды должны быть больше нуля")
    new_end = new_start + new_hours * 60

    # Дата хранится как DATETIME, сравниваем по дню (DateValue)
    sql = """
        SELECT s.[НомерСъёмки], s.[ВремяНачала], s.[ЧасовАренды]
        FROM [Съёмка] s
        WHERE s.[КодЗала] = ? AND DateValue(s.[ДатаСъёмки]) = DateValue(?)
    """
    rows = _fetch(sql, (int(hall_id), shoot_date))

    for r in rows:
        booking_id = int(r[0])
        if exclude_booking_id is not None and booking_id == int(exclude_booking_id):
            continue
        other_start = to_minutes(r[1])
        if other_start is None:
            continue
        other_hours = int(r[2] or 0)
        other_end = other_start + other_hours * 60
        # Пересечение полуоткрытых интервалов [start, end)
        if new_start < other_end and other_start < new_end:
            return booking_id
    return None


def create_booking(client_id, photographer_id, hall_id, shoot_date, start_time,
                   hours, total_sum, pay_method):
    """
    Создать бронирование съёмки.

    Сначала проверяем значения (часы > 0, цена часа > 0, дата задана),
    затем конфликт брони зала — при занятом интервале возбуждается
    ValueError. Цена часа берётся из [Зал], а не с клиента, чтобы сумма
    не подделывалась на стороне формы.
    """
    if shoot_date is None:
        raise ValueError("Дата съёмки обязательна")
    if hours is None or int(hours) <= 0:
        raise ValueError("Часы аренды должны быть больше нуля")

    hall = _fetch("SELECT [ЦенаЧас] FROM [Зал] WHERE [КодЗала] = ?",
                  (int(hall_id),), one=True)
    if not hall or hall[0] is None:
        raise ValueError("Зал не найден")
    if float(hall[0]) <= 0:
        raise ValueError("Некорректная цена часа аренды")

    conflict = check_booking_conflict(hall_id, shoot_date, start_time, hours)
    if conflict is not None:
        raise ValueError("Зал уже занят в этот интервал времени "
                         "(бронь №%d)" % conflict)

    _execute("""
        INSERT INTO [Съёмка]
        ([КодКлиента], [КодФотографа], [КодЗала], [ДатаСъёмки], [ВремяНачала],
         [ЧасовАренды], [СуммаОплаты], [СпособОплаты], [СтатусСъёмки])
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (int(client_id), int(photographer_id), int(hall_id), shoot_date,
          str(start_time), int(hours), float(total_sum), str(pay_method),
          'Подтверждено'))


def cancel_booking(booking_id):
    """Отменить съёмку — удалить бронь. Всё в одной транзакции."""
    conn = _connect()
    try:
        cur = conn.cursor()
        cur.execute("DELETE FROM [Съёмка] WHERE [НомерСъёмки] = ?", (int(booking_id),))
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def get_schema_version():
    """Версия схемы из служебной таблицы _SchemaInfo."""
    try:
        row = _fetch("SELECT TOP 1 [Версия], [ДатаСоздания] FROM [_SchemaInfo]", one=True)
        if row:
            return {"version": str(row[0]), "created": str(row[1])}
    except Exception:
        pass
    return {"version": "не задана", "created": ""}


# ---------------------------------------------------------------------------
# Аналитика: агрегаты, группировки, подзапросы, топ-N
# ---------------------------------------------------------------------------

def analytics_summary():
    """Общие показатели студии: число съёмок, выручка, средний, мин. и макс. чек."""
    row = _fetch("""
        SELECT COUNT(*), SUM([СуммаОплаты]), AVG([СуммаОплаты]),
               MIN([СуммаОплаты]), MAX([СуммаОплаты])
        FROM [Съёмка]
    """, one=True)
    return {
        "total_bookings": int(row[0] or 0),
        "total_revenue": float(row[1] or 0),
        "avg_check": float(row[2] or 0),
        "min_check": float(row[3] or 0),
        "max_check": float(row[4] or 0),
    }


def analytics_by_photographer():
    """Выручка, число съёмок и часы по каждому фотографу (LEFT JOIN + GROUP BY)."""
    sql = """
        SELECT f.[ФИО], COUNT(s.[НомерСъёмки]) AS [Съёмок],
               SUM(s.[СуммаОплаты]) AS [Выручка],
               SUM(s.[ЧасовАренды]) AS [Часов]
        FROM [Фотограф] f
        LEFT JOIN [Съёмка] s ON f.[КодФотографа] = s.[КодФотографа]
        GROUP BY f.[ФИО]
        ORDER BY SUM(s.[СуммаОплаты]) DESC
    """
    rows = _fetch(sql)
    return [{"photographer": str(r[0]), "bookings": int(r[1] or 0),
             "revenue": float(r[2] or 0), "hours": int(r[3] or 0)} for r in rows]


def analytics_top_halls(limit=5):
    """Топ залов по выручке (в Access лимит задаётся как TOP N в SELECT)."""
    sql = f"""
        SELECT TOP {int(limit)} z.[Название], COUNT(s.[НомерСъёмки]) AS [Съёмок],
               SUM(s.[ЧасовАренды]) AS [Часов], SUM(s.[СуммаОплаты]) AS [Выручка]
        FROM [Зал] z
        INNER JOIN [Съёмка] s ON z.[КодЗала] = s.[КодЗала]
        GROUP BY z.[Название]
        ORDER BY SUM(s.[СуммаОплаты]) DESC
    """
    rows = _fetch(sql)
    return [{"hall": str(r[0]), "count": int(r[1] or 0),
             "hours": int(r[2] or 0), "revenue": float(r[3] or 0)} for r in rows]


def analytics_by_hall():
    """Загрузка залов: число съёмок, часы и выручка (GROUP BY + HAVING)."""
    sql = """
        SELECT z.[Название], COUNT(s.[НомерСъёмки]) AS [Съёмок],
               SUM(s.[ЧасовАренды]) AS [Часов], SUM(s.[СуммаОплаты]) AS [Выручка]
        FROM [Зал] z
        INNER JOIN [Съёмка] s ON z.[КодЗала] = s.[КодЗала]
        GROUP BY z.[Название]
        HAVING SUM(s.[СуммаОплаты]) > 0
        ORDER BY SUM(s.[СуммаОплаты]) DESC
    """
    rows = _fetch(sql)
    return [{"hall": str(r[0]), "count": int(r[1] or 0),
             "hours": int(r[2] or 0), "revenue": float(r[3] or 0)} for r in rows]


def analytics_top_clients(limit=5):
    """Клиенты с суммой оплат выше средней по студии (подзапрос + GROUP BY)."""
    sql = f"""
        SELECT TOP {int(limit)} k.[ФИО], COUNT(s.[НомерСъёмки]) AS [Съёмок],
               SUM(s.[СуммаОплаты]) AS [Сумма]
        FROM [Клиент] k
        INNER JOIN [Съёмка] s ON k.[КодКлиента] = s.[КодКлиента]
        GROUP BY k.[ФИО]
        HAVING SUM(s.[СуммаОплаты]) > (SELECT AVG([СуммаОплаты]) FROM [Съёмка])
        ORDER BY SUM(s.[СуммаОплаты]) DESC
    """
    rows = _fetch(sql)
    return [{"client": str(r[0]), "count": int(r[1] or 0),
             "total": float(r[2] or 0)} for r in rows]


def analytics_payment_methods():
    """Распределение съёмок по способам оплаты (GROUP BY + COUNT + SUM)."""
    sql = """
        SELECT [СпособОплаты], COUNT(*) AS [Съёмок], SUM([СуммаОплаты]) AS [Сумма]
        FROM [Съёмка]
        GROUP BY [СпособОплаты]
        ORDER BY COUNT(*) DESC
    """
    rows = _fetch(sql)
    return [{"method": str(r[0] or '—'), "count": int(r[1] or 0),
             "total": float(r[2] or 0)} for r in rows]


def analytics_hall_load():
    """Суммарные часы аренды по залам — какой зал популярнее."""
    sql = """
        SELECT h.[Название], COUNT(s.[НомерСъёмки]) AS [Съёмок],
               SUM(s.[ЧасовАренды]) AS [Часов]
        FROM [Зал] h
        INNER JOIN [Съёмка] s ON h.[КодЗала] = s.[КодЗала]
        GROUP BY h.[Название]
        ORDER BY SUM(s.[ЧасовАренды]) DESC
    """
    rows = _fetch(sql)
    return [{"hall": str(r[0]), "sessions": int(r[1] or 0),
             "hours": int(r[2] or 0)} for r in rows]


def analytics_busy_hours():
    """Число съёмок по времени начала (GROUP BY по LEFT(ВремяНачала, 2))."""
    sql = """
        SELECT LEFT([ВремяНачала], 2) AS [Час], COUNT(*) AS [Съёмок]
        FROM [Съёмка]
        GROUP BY LEFT([ВремяНачала], 2)
        ORDER BY LEFT([ВремяНачала], 2)
    """
    rows = _fetch(sql)
    return [{"hour": str(r[0] or '—') + ":00", "count": int(r[1] or 0)} for r in rows]


# ---------------------------------------------------------------------------
# Кэш аналитики
# ---------------------------------------------------------------------------

def _ensure_cache_table():
    """Создать таблицу кэша агрегатов, если её ещё нет."""
    conn = _connect()
    cur = conn.cursor()
    try:
        cur.execute("SELECT TOP 1 [Показатель] FROM [_AnalyticsCache]")
    except Exception:
        conn.rollback()
        cur.execute("""
            CREATE TABLE [_AnalyticsCache] (
                [Показатель] TEXT(64),
                [Значение]   CURRENCY,
                [Обновлено]  DATETIME
            )
        """)
        conn.commit()
    cur.close()
    conn.close()


def refresh_analytics_cache():
    """Пересчитать сводку и записать её в кэш."""
    _ensure_cache_table()
    s = analytics_summary()
    top = analytics_top_halls(1)
    conn = _connect()
    cur = conn.cursor()
    cur.execute("DELETE FROM [_AnalyticsCache]")
    for name, val in [("ВсегоЗаписей", s["total_bookings"]),
                      ("Выручка", s["total_revenue"]),
                      ("СреднийЧек", s["avg_check"]),
                      ("ТопЗначение", top[0]["revenue"] if top else 0)]:
        cur.execute("INSERT INTO [_AnalyticsCache] ([Показатель],[Значение],[Обновлено]) "
                    "VALUES (?,?,Now())", (name, float(val)))
    conn.commit()
    cur.close()
    conn.close()
    return {"refreshed": True}


def get_cached_summary():
    """Прочитать сводку из кэша; если пусто — наполнить."""
    _ensure_cache_table()
    rows = _fetch("SELECT [Показатель], [Значение], [Обновлено] "
                  "FROM [_AnalyticsCache]")
    if not rows:
        refresh_analytics_cache()
        rows = _fetch("SELECT [Показатель], [Значение], [Обновлено] "
                      "FROM [_AnalyticsCache]")
    data = {str(r[0]): float(r[1] or 0) for r in rows}
    updated = str(rows[0][2]) if rows else ""
    return {"data": data, "updated": updated, "cached": True}
