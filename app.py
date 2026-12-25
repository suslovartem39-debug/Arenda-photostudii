# -*- coding: utf-8 -*-
"""
Веб-приложение фотостудии «Кадр».

Регистрация и вход клиентов, онлайн-бронирование зала с расчётом
стоимости, личный кабинет клиента, панель администратора и страница
аналитики. Данные — в Microsoft Access (файл Фотостудия.mdb), вся работа
с базой вынесена в модуль db.py; здесь SQL нет.
"""
from flask import Flask, render_template, request, jsonify, session, redirect, url_for
from datetime import datetime

import db
import config

app = Flask(__name__)
# Секретный ключ и доступы админа берём из окружения (.env), не из кода
app.secret_key = config.SECRET_KEY

ADMIN_EMAIL = config.ADMIN_EMAIL
ADMIN_PASSWORD = config.ADMIN_PASSWORD


@app.route('/')
def index():
    """Главная страница: витрина залов и форма бронирования."""
    if 'user_role' not in session:
        session['user_role'] = 'guest'
        session['user_name'] = 'Гость'

    halls = db.get_halls()
    photographers = db.get_photographers()
    user_bookings = []

    # Авторизованному клиенту показываем только его съёмки
    if session.get('user_role') == 'client_auth':
        client_id = db.get_client_id_by_email(session.get('user_email', ''))
        if client_id is not None:
            user_bookings = db.get_client_bookings(client_id)

    return render_template("index.html",
                           halls=halls,
                           photographers=photographers,
                           rows=db.get_all_bookings(),
                           user_bookings=user_bookings,
                           current_user=session.get('user_name'),
                           user_role=session.get('user_role'))


@app.route('/api/login', methods=['POST'])
def login_user():
    """Авторизация клиента или администратора."""
    try:
        data = request.json
        email = data.get('email', '').strip()
        password = data.get('password', '').strip()

        # Админ проверяется первым — его данные условные, вне базы
        if email == ADMIN_EMAIL and password == ADMIN_PASSWORD:
            session['user_role'] = 'admin'
            session['user_name'] = 'Администратор'
            session['user_email'] = email
            return jsonify({"status": "success", "role": "admin", "redirect": "/admin"}), 200

        # Иначе ищем клиента в базе
        client = db.authenticate_client(email, password)
        if client:
            session['user_role'] = 'client_auth'
            session['user_name'] = client[1] or "Клиент"
            session['user_email'] = str(email)
            return jsonify({"status": "success", "role": "client_auth",
                            "name": session['user_name']}), 200
        return jsonify({"status": "error", "message": "Неверная почта или пароль!"}), 401
    except Exception:
        return jsonify({"status": "error", "message": "Ошибка базы данных."}), 500


@app.route('/admin')
def admin_panel():
    """Журнал бронирований. Доступ только роли admin."""
    if session.get('user_role') != 'admin':
        return "<script>alert('Доступ заблокирован!'); window.location.href='/';</script>", 403
    return render_template("admin.html", rows=db.get_all_bookings())


@app.route('/analytics')
def analytics_page():
    """Отчёты на SQL-запросах (агрегаты, группировки, топ-N, подзапросы)."""
    if session.get('user_role') != 'admin':
        return "<script>alert('Доступ заблокирован!'); window.location.href='/';</script>", 403
    return render_template("analytics.html",
                           summary=db.analytics_summary(),
                           by_photographer=db.analytics_by_photographer(),
                           top_halls=db.analytics_top_halls(),
                           by_hall=db.analytics_by_hall(),
                           top_clients=db.analytics_top_clients(),
                           payments=db.analytics_payment_methods(),
                           hall_load=db.analytics_hall_load(),
                           busy_hours=db.analytics_busy_hours())


@app.route('/logout')
def logout():
    """Выход: очистка сессии."""
    session.clear()
    return redirect(url_for('index'))


@app.route('/api/register', methods=['POST'])
def register_client():
    """Регистрация нового клиента."""
    try:
        data = request.json
        fio = data.get('fio')
        email = data.get('email')
        password = data.get('password')
        phone = data.get('phone')
        birthday_raw = data.get('birthday')
        birthday = datetime.strptime(birthday_raw, "%Y-%m-%d").date() if birthday_raw else None

        db.register_client(fio, email, password, phone, birthday)

        session['user_role'] = 'client_auth'
        session['user_name'] = fio
        session['user_email'] = email
        return jsonify({"status": "success"}), 200
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route('/api/book', methods=['POST'])
def add_booking():
    """Бронирование зала; стоимость считается по цене часа из базы."""
    try:
        # Бронировать может только вошедший клиент
        if 'user_role' not in session or session.get('user_role') == 'guest':
            return jsonify({"status": "error", "message": "Необходимо войти в аккаунт!"}), 401

        data = request.json
        shoot_date = datetime.strptime(data.get('shootDate'), "%Y-%m-%d").date()
        start_time = str(data.get('startTime', '12:00'))
        photographer_id = int(data.get('photographerId', 1))
        hall_id = int(data.get('hallId', 1))
        hours = int(data.get('hours', 1))

        if hours <= 0:
            return jsonify({"status": "error", "message": "Количество часов должно быть больше нуля!"}), 400

        # Сумма = цена часа зала × часы (цену берём из базы)
        prices = db.get_hall_prices()
        price_per_hour = prices.get(hall_id, 2500.0)
        total_sum = price_per_hour * hours

        client_id = db.get_client_id_by_email(session.get('user_email', ''))
        if client_id is None:
            return jsonify({"status": "error", "message": "Пользователь не найден!"}), 404

        # create_booking сам проверяет конфликт брони и возбуждает ValueError
        db.create_booking(client_id, photographer_id, hall_id, shoot_date,
                          start_time, hours, total_sum, data.get('payMethod'))
        return jsonify({"status": "success",
                        "message": "Бронирование зала успешно оформлено!"}), 200
    except ValueError as e:
        # Сюда попадают конфликт брони и ошибки валидации
        return jsonify({"status": "error", "message": str(e)}), 409
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500


if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5003)
