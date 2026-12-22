# -*- coding: utf-8 -*-
"""
Слой доступа к данным фотостудии «Кадр».

Здесь собраны ВСЕ SQL-запросы приложения к СУБД Microsoft Access
(файл Фотостудия.mdb):
  - простые параметризованные выборки справочников;
  - многотабличные соединения (INNER/LEFT JOIN);
  - агрегаты (COUNT, SUM, AVG, MIN, MAX);
  - группировки (GROUP BY ... HAVING);
  - подзапросы (в т.ч. в условиях WHERE);
  - топ-N выборки (в Access — конструкция TOP N в SELECT).

Приложение (app.py) не содержит SQL — оно вызывает функции этого модуля.
Так разделяются «что хранится в БД» и «как это показывается» (шаблоны).
"""
import os
import pyodbc

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "Фотостудия.mdb")
# Строка подключения к Access через ODBC-драйвер
CONN_STR = f"Driver={{Microsoft Access Driver (*.mdb, *.accdb)}};DBQ={DB_PATH};"


def _connect():
    """Открыть соединение с базой Access."""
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
    """Выполнить INSERT/UPDATE/DELETE с параметрами и зафиксировать транзакцию."""
    conn = _connect()
    cur = conn.cursor()
    cur.execute(sql, params)
    conn.commit()
    cur.close()
    conn.close()


# ---------------------------------------------------------------------------
# Базовые выборки справочников (залы, фотографы)
# ---------------------------------------------------------------------------

def get_hall_prices():
    """Цены аренды залов: словарь {код зала: цена за час}. Простая выборка."""
    rows = _fetch("SELECT [КодЗала], [ЦенаЧас] FROM [Зал]")
    return {int(r[0]): float(r[1]) for r in rows if r is not None}


def get_halls():
    """
    Каталог залов с полным описанием и ценой часа.

    Простая выборка с упорядочиванием по коду — служит витриной залов
    и источником данных для выпадающего списка в форме бронирования.
    """
    rows = _fetch("SELECT [КодЗала], [Название], [Описание], [ПлощадьКвМ], "
                  "[Вместимость], [ЦенаЧас] FROM [Зал] ORDER BY [КодЗала]")
    return [{"code": int(r[0]), "name": str(r[1]), "description": str(r[2]),
             "area": float(r[3] or 0), "capacity": int(r[4] or 0),
             "price": float(r[5] or 0)} for r in rows]


def get_photographers():
    """Список фотографов (для формы бронирования)."""
    rows = _fetch("SELECT [КодФотографа], [ФИО], [Специализация], "
                  "[ГрафикРаботы], [СтажЛет] FROM [Фотограф] ORDER BY [КодФотографа]")
    return [{"code": int(r[0]), "name": str(r[1]), "spec": str(r[2]),
             "schedule": str(r[3] or ''), "experience": int(r[4] or 0)} for r in rows]


# ---------------------------------------------------------------------------
# Сложные выборки: журнал съёмок с соединением таблиц
# ---------------------------------------------------------------------------

def get_all_bookings():
    """
    Журнал всех съёмок студии.

    Демонстрирует INNER JOIN трёх таблиц (Клиент, Фотограф, Зал) —
    коды заменяются понятными именами прямо в СУБД, без «ручных»
    словарей в коде приложения.
    """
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
    """Найти код клиента по почте. Параметризованный запрос (? — защита от инъекций)."""
    row = _fetch("SELECT [КодКлиента] FROM [Клиент] WHERE [Почта] = ?",
                 (str(email),), one=True)
    return int(row[0]) if row and row[0] is not None else None


def get_client_bookings(client_id):
    """Съёмки конкретного клиента (JOIN + фильтр по параметру) с часами и статусом."""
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
    """Проверка учётных данных клиента. Возвращает (код, ФИО) или None."""
    row = _fetch("SELECT [КодКлиента], [ФИО] FROM [Клиент] "
                 "WHERE [Почта] = ? AND [Пароль] = ?",
                 (str(email), str(password)), one=True)
    return (int(row[0]), str(row[1])) if row else None


def register_client(fio, email, password, phone, birthday):
    """Добавить нового клиента (INSERT с параметрами)."""
    _execute("INSERT INTO [Клиент] ([ФИО], [Почта], [Пароль], [Телефон], "
             "[ДатаРождения]) VALUES (?, ?, ?, ?, ?)",
             (str(fio), str(email), str(password), str(phone), birthday))


def create_booking(client_id, photographer_id, hall_id, shoot_date, start_time,
                   hours, total_sum, pay_method):
    """Создать бронирование съёмки (INSERT с параметрами)."""
    _execute("""
        INSERT INTO [Съёмка]
        ([КодКлиента], [КодФотографа], [КодЗала], [ДатаСъёмки], [ВремяНачала],
         [ЧасовАренды], [СуммаОплаты], [СпособОплаты], [СтатусСъёмки])
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (int(client_id), int(photographer_id), int(hall_id), shoot_date,
          str(start_time), int(hours), float(total_sum), str(pay_method),
          'Подтверждено'))


# ---------------------------------------------------------------------------
# АНАЛИТИКА: агрегаты, группировки, подзапросы, топ-N
# ---------------------------------------------------------------------------

def analytics_summary():
    """
    Общие показатели студии одним запросом с агрегатными функциями:
    количество съёмок, общая выручка, средний чек, минимальная и
    максимальная сумма съёмки.
    """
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
    """
    Выручка, число съёмок и суммарные часы по каждому фотографу.

    Демонстрирует LEFT JOIN (фотограф без съёмок тоже попадёт в отчёт) + GROUP BY.
    """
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
    """
    ТОП залов по выручке.

    GROUP BY по залу + ORDER BY + TOP N (в Access ограничение строк
    задаётся в SELECT: TOP {limit}).
    """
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
    """
    Загрузка залов: число съёмок, суммарные часы и выручка по каждому залу.

    GROUP BY по залу + HAVING (оставляем только залы с выручкой больше 0).
    """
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
    """
    Самые активные клиенты по сумме оплат.

    GROUP BY по клиенту + подзапрос: оставляем только тех, чья суммарная
    оплата выше средней суммы съёмки по всей студии.
    """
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
    """
    Распределение съёмок по способам оплаты.

    GROUP BY по строковому полю + COUNT + SUM.
    """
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
    """
    Загрузка залов: суммарные часы аренды по каждому залу.

    Демонстрирует GROUP BY по залу с суммированием часов аренды —
    показывает, какой зал пользуется наибольшим спросом.
    """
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
    """
    Распределение съёмок по времени начала (загруженность по часам).

    GROUP BY по вычисляемому выражению LEFT([ВремяНачала], 2).
    """
    sql = """
        SELECT LEFT([ВремяНачала], 2) AS [Час], COUNT(*) AS [Съёмок]
        FROM [Съёмка]
        GROUP BY LEFT([ВремяНачала], 2)
        ORDER BY LEFT([ВремяНачала], 2)
    """
    rows = _fetch(sql)
    return [{"hour": str(r[0] or '—') + ":00", "count": int(r[1] or 0)} for r in rows]
