-- ============================================================================
-- КУБИК — эталонная схема БД (PostgreSQL)
--
-- Проект работает на Microsoft Access (файл НастольныеИгры.mdb); эта схема
-- показывает ту же модель в продакшн-СУБД с CHECK, UNIQUE и индексами.
--
-- Версия схемы: 1.0.0
-- ============================================================================

CREATE TABLE Покупатель (
    КодПокупателя  SERIAL       PRIMARY KEY,
    ФИО            VARCHAR(255) NOT NULL,
    Почта          VARCHAR(255) NOT NULL UNIQUE,      -- уникальность
    Пароль         VARCHAR(255) NOT NULL,             -- хранится ХЕШ
    Телефон        VARCHAR(32),
    ДатаРождения   DATE
);

CREATE TABLE Издатель (
    КодИздателя  SERIAL       PRIMARY KEY,
    Название     VARCHAR(100) NOT NULL UNIQUE,
    Страна       VARCHAR(100),
    Описание     VARCHAR(500)
);

CREATE TABLE Игра (
    КодИгры      SERIAL        PRIMARY KEY,
    КодИздателя  INTEGER       NOT NULL REFERENCES Издатель(КодИздателя),
    Название     VARCHAR(255)  NOT NULL,
    Жанр         VARCHAR(100),
    Возраст      VARCHAR(16),
    МинИгроков   INTEGER       CHECK (МинИгроков > 0),      -- CHECK
    МаксИгроков  INTEGER       CHECK (МаксИгроков >= МинИгроков),
    Цена         NUMERIC(12,2) NOT NULL CHECK (Цена > 0),    -- CHECK
    Остаток      INTEGER       NOT NULL CHECK (Остаток >= 0) -- CHECK
);

CREATE TABLE Заказ (
    НомерЗаказа    SERIAL        PRIMARY KEY,
    КодПокупателя  INTEGER       NOT NULL REFERENCES Покупатель(КодПокупателя),
    ДатаЗаказа     DATE          NOT NULL DEFAULT CURRENT_DATE,
    СпособОплаты   VARCHAR(50),
    СуммаЗаказа    NUMERIC(12,2) NOT NULL CHECK (СуммаЗаказа >= 0),
    СтатусЗаказа   VARCHAR(50)
);

CREATE TABLE ПозицияЗаказа (
    КодПозиции   SERIAL        PRIMARY KEY,
    НомерЗаказа  INTEGER       NOT NULL REFERENCES Заказ(НомерЗаказа) ON DELETE CASCADE,
    КодИгры      INTEGER       NOT NULL REFERENCES Игра(КодИгры),
    Количество   INTEGER       NOT NULL CHECK (Количество > 0),
    ЦенаПозиции  NUMERIC(12,2) NOT NULL CHECK (ЦенаПозиции >= 0)
);

CREATE INDEX ix_order_buyer   ON Заказ(КодПокупателя);
CREATE INDEX ix_order_date    ON Заказ(ДатаЗаказа);
CREATE INDEX ix_item_order    ON ПозицияЗаказа(НомерЗаказа);
CREATE INDEX ix_item_game     ON ПозицияЗаказа(КодИгры);
CREATE INDEX ix_igra_izdatel  ON Игра(КодИздателя);
CREATE INDEX ix_igra_zhanr    ON Игра(Жанр);

-- Что даёт эталон против Access-версии:
--   • CHECK (Цена>0, Остаток>=0, Количество>0, число игроков);
--   • UNIQUE (Почта, Название издателя);
--   • SERIAL/NUMERIC вместо COUNTER/CURRENCY; ON DELETE CASCADE;
--   • серверные транзакции, права пользователей БД, репликация, бэкапы.
