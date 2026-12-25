# -*- coding: utf-8 -*-
"""
Тесты слоя доступа к данным (db.py).

По одному тесту на каждую SQL-конструкцию из README: JOIN, GROUP BY/HAVING,
топ-N (TOP N), коррелированный подзапрос — плюс транзакции, проверка
конфликта бронирования и валидация (аналог CHECK). Все тесты идут на
временной копии базы Access (фикстура temp_db).
"""
import pytest


def test_bookings_join(temp_db):
    """INNER JOIN трёх таблиц: журнал съёмок непустой, имена раскрыты."""
    import db
    rows = db.get_all_bookings()
    assert len(rows) == 10
    assert all(r["client_name"] and r["photographer_name"] and r["hall_name"]
               for r in rows)


def test_summary_aggregates(temp_db):
    """COUNT/SUM/AVG/MIN/MAX: сводка по съёмкам содержит ожидаемые поля."""
    import db
    s = db.analytics_summary()
    assert s["total_bookings"] == 10
    assert s["total_revenue"] > 0
    assert s["min_check"] <= s["avg_check"] <= s["max_check"]


def test_top_halls_limit(temp_db):
    """Топ-N (TOP N): возвращается не больше limit строк, отсортированных."""
    import db
    top = db.analytics_top_halls(3)
    assert len(top) <= 3
    revenues = [t["revenue"] for t in top]
    assert revenues == sorted(revenues, reverse=True)


def test_group_by_having_hall(temp_db):
    """GROUP BY + HAVING: выручка по залам, только с положительной суммой."""
    import db
    rows = db.analytics_by_hall()
    assert len(rows) > 0
    assert all(r["revenue"] > 0 for r in rows)


def test_correlated_subquery_top_clients(temp_db):
    """Коррелированный подзапрос: клиенты с суммой выше средней."""
    import db
    clients = db.analytics_top_clients(10)
    avg = db.analytics_summary()["avg_check"]
    for c in clients:
        assert c["total"] / c["count"] > avg * 0.5


def test_booking_conflict_detected(temp_db):
    """Конфликт брони: зал занят в тот же интервал — повторная бронь отклоняется."""
    import db
    # Бронь №1: зал 1, 2026-05-10, начало 12:00, 2 часа
    conflict = db.check_booking_conflict(1, "2026-05-10", "13:00", 1)
    assert conflict == 1
    # Создание брони на это время тоже отклоняется
    with pytest.raises(ValueError):
        db.create_booking(1, 1, 1, "2026-05-10", "13:00", 1, 2500.0, "Карта")


def test_booking_no_conflict_other_time(temp_db):
    """Свободный интервал (другое время) конфликта не даёт."""
    import db
    # Время, не пересекающееся ни с одной бронью зала 1 на эту дату
    assert db.check_booking_conflict(1, "2026-05-10", "09:00", 2) is None


def test_booking_transaction(temp_db):
    """Транзакция: успешная бронь попадает в журнал, отмена её удаляет."""
    import db
    before = len(db.get_all_bookings())
    db.create_booking(1, 1, 1, "2026-12-31", "09:00", 2, 5000.0, "Карта")
    after = len(db.get_all_bookings())
    assert after == before + 1

    row = db._fetch("SELECT MAX([НомерСъёмки]) FROM [Съёмка]", one=True)
    db.cancel_booking(int(row[0]))
    assert len(db.get_all_bookings()) == before


def test_hours_validation_check(temp_db):
    """Валидация (аналог CHECK): часы аренды <= 0 отклоняются."""
    import db
    with pytest.raises(ValueError):
        db.create_booking(1, 1, 1, "2026-12-31", "09:00", 0, 0.0, "Карта")


def test_password_hashed_and_auth(temp_db):
    """Пароль хранится хешем; вход по верному паролю, отказ — по неверному."""
    import db, create_db
    row = db._fetch("SELECT [Пароль] FROM [Клиент] WHERE [Почта] = ?",
                    ("wizi-banike39@mail.ru",), one=True)
    assert row[0] != create_db.CLIENT_PASSWORD  # это хеш, не открытый текст
    assert db.authenticate_client("wizi-banike39@mail.ru", create_db.CLIENT_PASSWORD)
    assert db.authenticate_client("wizi-banike39@mail.ru", "wrong") is None


def test_analytics_cache(temp_db):
    """Кэш аналитики: после refresh сводка читается из кэша."""
    import db
    db.refresh_analytics_cache()
    cached = db.get_cached_summary()
    assert cached["cached"] is True
    assert "Выручка" in cached["data"]
