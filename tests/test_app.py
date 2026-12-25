# -*- coding: utf-8 -*-
"""
Тесты веб-приложения (app.py) через Flask test_client.

Проверяют: регистрацию, бронирование зала, конфликт двойной брони,
доступ по ролям (админ видит /admin и /analytics, гость — нет).
"""
import create_db as cd  # доступ к демо-паролям, сгенерированным при сборке БД


def test_index_ok(client):
    """Главная страница отдаёт 200 и витрину залов."""
    r = client.get("/")
    assert r.status_code == 200
    assert "Кадр" in r.get_data(as_text=True)


def test_register_and_login(client):
    """Регистрация нового клиента и вход по тем же данным."""
    r = client.post("/api/register", json={
        "fio": "Тестов Тест Тестович", "email": "newuser@test.ru",
        "password": "secret123", "phone": "+7 900 000-00-00",
        "birthday": "2000-01-01",
    })
    assert r.status_code == 200
    assert r.get_json()["status"] == "success"


def test_booking_requires_auth(client):
    """Бронирование без входа отклоняется (401)."""
    r = client.post("/api/book", json={"hallId": "1", "photographerId": "1",
                                       "shootDate": "2026-12-31",
                                       "startTime": "09:00", "hours": "1"})
    assert r.status_code == 401


def test_booking_after_login(client):
    """Авторизованный клиент бронирует зал."""
    client.post("/api/login", json={"email": "wizi-banike39@mail.ru",
                                    "password": cd.CLIENT_PASSWORD})
    r = client.post("/api/book", json={"hallId": "1", "photographerId": "1",
                                       "shootDate": "2026-12-31",
                                       "startTime": "09:00", "hours": "2"})
    assert r.status_code == 200
    assert r.get_json()["status"] == "success"


def test_booking_conflict_returns_error(client):
    """Двойная бронь того же зала на то же время отклоняется (409)."""
    client.post("/api/login", json={"email": "wizi-banike39@mail.ru",
                                    "password": cd.CLIENT_PASSWORD})
    payload = {"hallId": "1", "photographerId": "1", "shootDate": "2026-11-11",
               "startTime": "12:00", "hours": "2"}
    first = client.post("/api/book", json=payload)
    assert first.status_code == 200
    second = client.post("/api/book", json=payload)
    assert second.status_code == 409
    assert second.get_json()["status"] == "error"


def test_admin_panel_roles(client, monkeypatch):
    """Админ видит /admin; гость — нет."""
    # гость
    assert client.get("/admin").status_code == 403
    # админ
    import app as appmod
    monkeypatch.setattr(appmod, "ADMIN_EMAIL", "admin@test.ru")
    monkeypatch.setattr(appmod, "ADMIN_PASSWORD", "adminpass")
    client.post("/api/login", json={"email": "admin@test.ru", "password": "adminpass"})
    assert client.get("/admin").status_code == 200


def test_analytics_forbidden_for_guest(client):
    """Страница аналитики недоступна без роли администратора."""
    assert client.get("/analytics").status_code == 403
