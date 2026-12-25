<div align="center">

# 📸 Фотостудия «Кадр»

### Онлайн-бронирование зала (Flask + Microsoft Access)

![Python](https://img.shields.io/badge/Python-3.11+-3776AB?logo=python&logoColor=white)
![Flask](https://img.shields.io/badge/Flask-3.x-000000?logo=flask&logoColor=white)
![MS Access](https://img.shields.io/badge/DB-Microsoft%20Access-A4373A?logo=microsoftaccess&logoColor=white)
![License](https://img.shields.io/badge/License-MIT-green)

</div>

---

## 📸 Скриншоты

| Витрина | Аналитика (SQL-отчёты) |
|:---:|:---:|
| ![Витрина](screenshots/01_home.png) | ![Аналитика](screenshots/02_analytics.png) |

<details>
<summary><b>Показать все слайды презентации (10)</b></summary>

| | |
|:---:|:---:|
| <img src='screenshots/slides/slide-01.png' width='340'> | <img src='screenshots/slides/slide-02.png' width='340'> |
| <img src='screenshots/slides/slide-03.png' width='340'> | <img src='screenshots/slides/slide-04.png' width='340'> |
| <img src='screenshots/slides/slide-05.png' width='340'> | <img src='screenshots/slides/slide-06.png' width='340'> |
| <img src='screenshots/slides/slide-07.png' width='340'> | <img src='screenshots/slides/slide-08.png' width='340'> |
| <img src='screenshots/slides/slide-09.png' width='340'> | <img src='screenshots/slides/slide-10.png' width='340'> |

</details>

---

## 📄 Презентация проекта

Готовая презентация о программе (10 слайдов) — [`фото студия.pdf`](фото%20студия.pdf) (PDF).
Исходник PowerPoint — `*.pptx` в корне репозитория.

---

## 📖 О проекте

Веб-приложение фотостудии: бронирование съёмочных залов с выбором фотографа и количества часов аренды. Стоимость считается как цена часа × число часов, есть аналитика по загрузке залов.

Главный акцент — **база данных**: вся работа с СУБД вынесена в отдельный
слой (`db.py`), а приложение использует соединения таблиц, агрегаты,
группировки, подзапросы и топ-N выборки.

---

## 🗄️ База данных

СУБД — **Microsoft Access** (`Фотостудия.mdb`). Таблицы связаны реальными
ограничениями `FOREIGN KEY`.

| Сущность | Ключевые атрибуты |
|---|---|
| **Клиент** | КодКлиента (PK), ФИО, Почта, Пароль, Телефон, ДатаРождения |
| **Фотограф** | КодФотографа (PK), ФИО, Специализация, Телефон, ГрафикРаботы, СтажЛет |
| **Зал** | КодЗала (PK), Название, Описание, ПлощадьКвМ, Вместимость, ЦенаЧас |
| **Съёмка** | НомерСъёмки (PK), КодКлиента (FK), КодФотографа (FK), КодЗала (FK), ДатаСъёмки, ВремяНачала, ЧасовАренды, СуммаОплаты, СпособОплаты, СтатусСъёмки |

**Связи:**

| Связь | Тип | Пояснение |
|---|---|---|
| Клиент — Съёмка | 1:N | клиент бронирует много раз |
| Фотограф — Съёмка | 1:N | фотограф проводит много съёмок |
| Зал — Съёмка | 1:N | зал бронируется многократно |

---

## 🔍 SQL-запросы

В проекте используются все основные конструкции SQL:

- соединения таблиц (`INNER` / `LEFT JOIN`);
- агрегаты (`SUM`, `COUNT`, `AVG`, `MIN`, `MAX`);
- группировки (`GROUP BY` / `HAVING`);
- топ-N выборки (`TOP N`);
- подзапросы (в т.ч. коррелированные).

Все запросы вынесены в [`db.py`](db.py) (с комментариями) и продублированы
в [`queries.sql`](queries.sql). Все выборки **параметризованы (`?`)** —
защита от SQL-инъекций.

---

## 🛠 Технологии

- **Python 3** + **Flask** — веб-приложение;
- **pyodbc** — доступ к СУБД Microsoft Access;
- **Jinja2** — шаблоны;
- **HTML5 / CSS3 / Vanilla JS** — интерфейс;
- **Microsoft Access** — база данных.

---

## 🚀 Запуск

```bash
pip install -r requirements.txt
python app.py
```

Приложение откроется на `http://127.0.0.1:5003`.

### Доступы для входа

| Роль | Логин | Пароль |
|---|---|---|
| Администратор | `admin@kadr.ru` | `admin777` |
| Клиент | `wizi-banike39@mail.ru` | `222` |

### Пересоздание базы и документации

```bash
python create_db.py     # создаёт Фотостудия.mdb с демо-данными
python build_docs.py    # генерирует диаграмму (.mdj) и документацию (.docx)
```

---

## 📂 Структура проекта

```
├── app.py                  # Flask-приложение (маршруты, роли)
├── db.py                   # слой доступа к данным (все SQL-запросы)
├── create_db.py            # создание базы данных Access
├── build_docs.py           # генерация диаграммы и документации
├── queries.sql             # демонстрационные SQL-запросы
├── requirements.txt        # зависимости
├── templates/              # HTML-шаблоны (index, admin, analytics)
├── static/                 # стили и изображения
├── docs/                   # скриншоты
├── Фотостудия.mdb               # база данных
├── Фотостудия.mdj         # диаграмма классов (StarUML)
└── Фотостудия.docx        # документация по предметной области
```

---

<div align="center">

**Учебный проект.** Сделано для демонстрации работы с реляционной базой
данных в веб-приложении.

</div>
