-- ============================================================================
-- КАДР — эталонная схема БД (PostgreSQL)
--
-- Проект работает на Microsoft Access (файл Фотостудия.mdb), но эта схема
-- показывает, как та же модель выглядела бы в продакшн-СУБД.
-- Access не поддерживает CHECK/UNIQUE в SQL-конструкторе и не имеет
-- серверного планировщика, поэтому здесь собраны ограничения, которых
-- не хватает в Access-версии: CHECK, UNIQUE, явные индексы, SERIAL.
--
-- Версия схемы: 1.0.0
-- ============================================================================

-- Клиенты студии
CREATE TABLE Клиент (
    КодКлиента     SERIAL        PRIMARY KEY,
    ФИО            VARCHAR(255)  NOT NULL,
    Почта          VARCHAR(255)  NOT NULL UNIQUE,           -- уникальность
    Пароль         VARCHAR(255)  NOT NULL,                  -- хранится ХЕШ
    Телефон        VARCHAR(32),
    ДатаРождения   DATE,
    CONSTRAINT chk_возраст CHECK (ДатаРождения < CURRENT_DATE)
);

-- Фотографы студии
CREATE TABLE Фотограф (
    КодФотографа   SERIAL        PRIMARY KEY,
    ФИО            VARCHAR(255)  NOT NULL,
    Специализация  VARCHAR(255),
    Телефон        VARCHAR(32),
    ГрафикРаботы   VARCHAR(64),
    СтажЛет        INTEGER       CHECK (СтажЛет >= 0)       -- CHECK
);

-- Залы студии
CREATE TABLE Зал (
    КодЗала      SERIAL        PRIMARY KEY,
    Название     VARCHAR(255)  NOT NULL UNIQUE,
    Описание     VARCHAR(500),
    ПлощадьКвМ   INTEGER       CHECK (ПлощадьКвМ > 0),      -- CHECK
    Вместимость  INTEGER       CHECK (Вместимость > 0),     -- CHECK
    ЦенаЧас      NUMERIC(12,2) NOT NULL CHECK (ЦенаЧас > 0) -- CHECK
);

-- Съёмки (бронирования залов)
CREATE TABLE Съёмка (
    НомерСъёмки    SERIAL        PRIMARY KEY,
    КодКлиента     INTEGER       NOT NULL REFERENCES Клиент(КодКлиента),
    КодФотографа   INTEGER       NOT NULL REFERENCES Фотограф(КодФотографа),
    КодЗала        INTEGER       NOT NULL REFERENCES Зал(КодЗала),
    ДатаСъёмки     DATE          NOT NULL DEFAULT CURRENT_DATE,
    ВремяНачала    VARCHAR(16),
    ЧасовАренды    INTEGER       NOT NULL CHECK (ЧасовАренды > 0),   -- CHECK
    СуммаОплаты    NUMERIC(12,2) NOT NULL CHECK (СуммаОплаты >= 0),  -- CHECK
    СпособОплаты   VARCHAR(50),
    СтатусСъёмки   VARCHAR(50)
);

-- Индексы по FK-полям и дате съёмки (PostgreSQL сам создаёт не все)
CREATE INDEX ix_shoot_client   ON Съёмка(КодКлиента);
CREATE INDEX ix_shoot_photo    ON Съёмка(КодФотографа);
CREATE INDEX ix_shoot_hall     ON Съёмка(КодЗала);
CREATE INDEX ix_shoot_date     ON Съёмка(ДатаСъёмки);
CREATE INDEX ix_photographer_spec ON Фотограф(Специализация);
CREATE INDEX ix_hall_name      ON Зал(Название);

-- ============================================================================
-- Что даёт эталон против Access-версии:
--   • CHECK-ограничения (ЦенаЧас>0, ЧасовАренды>0, СуммаОплаты>=0) — в схеме;
--   • UNIQUE (Почта, Название зала) — на уровне БД;
--   • SERIAL/IDENTITY вместо COUNTER и NUMERIC вместо CURRENCY;
--   • серверные транзакции, права пользователей БД, репликация и бэкапы.
-- ============================================================================
