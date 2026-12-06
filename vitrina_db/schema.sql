-- =====================================================================
--  База данных объектов и клиентов офиса ТОО «ВИТРИНА FAMILY»
--  СУБД: SQLite 3
--  Автор: Утегенов А.С., группа ПО2407 (производственная практика, 2026)
-- =====================================================================

PRAGMA foreign_keys = ON;

-- Справочник районов города Астаны
CREATE TABLE IF NOT EXISTS districts (
    district_id INTEGER PRIMARY KEY,
    name        TEXT    NOT NULL UNIQUE
);

-- Агенты (риелторы) офиса
CREATE TABLE IF NOT EXISTS agents (
    agent_id    INTEGER PRIMARY KEY,
    full_name   TEXT    NOT NULL,
    phone       TEXT    UNIQUE,                 -- формат +7XXXXXXXXXX
    team        TEXT,                           -- отдел продаж
    is_active   INTEGER NOT NULL DEFAULT 1 CHECK (is_active IN (0, 1))
);

-- Клиенты: покупатели, арендаторы и собственники
CREATE TABLE IF NOT EXISTS clients (
    client_id   INTEGER PRIMARY KEY,
    full_name   TEXT    NOT NULL,
    phone       TEXT    NOT NULL UNIQUE,        -- ключ для поиска дублей
    source      TEXT,                           -- звонок, Instagram, Krisha.kz, сайт ...
    agent_id    INTEGER REFERENCES agents(agent_id),
    created_at  TEXT    NOT NULL                -- ГГГГ-ММ-ДД
);

-- Объекты недвижимости
CREATE TABLE IF NOT EXISTS objects (
    object_id    INTEGER PRIMARY KEY,
    deal_type    TEXT    NOT NULL CHECK (deal_type IN ('Продажа', 'Аренда')),
    district_id  INTEGER REFERENCES districts(district_id),
    address      TEXT    NOT NULL,
    rooms        INTEGER CHECK (rooms BETWEEN 1 AND 10),
    area         REAL    CHECK (area > 0),
    floor        INTEGER,
    floors_total INTEGER,
    finish       TEXT,                          -- черновая / чистовая / дизайнерский ремонт
    price        INTEGER NOT NULL CHECK (price > 0),   -- тенге (аренда — в месяц)
    owner_id     INTEGER REFERENCES clients(client_id),
    agent_id     INTEGER REFERENCES agents(agent_id),
    status       TEXT    NOT NULL DEFAULT 'Активен'
                 CHECK (status IN ('Активен', 'Задаток', 'Продан', 'Сдан', 'Снят')),
    listed_at    TEXT    NOT NULL,
    UNIQUE (deal_type, address, rooms, area)    -- защита от повторного ввода
);

-- Заявки клиентов на подбор объекта
CREATE TABLE IF NOT EXISTS requests (
    request_id  INTEGER PRIMARY KEY,
    client_id   INTEGER NOT NULL REFERENCES clients(client_id),
    deal_type   TEXT    NOT NULL CHECK (deal_type IN ('Продажа', 'Аренда')),
    district_id INTEGER REFERENCES districts(district_id),   -- NULL = любой район
    rooms       INTEGER,                                    -- NULL = не важно
    budget_max  INTEGER,
    status      TEXT    NOT NULL DEFAULT 'Активна' CHECK (status IN ('Активна', 'Закрыта')),
    created_at  TEXT    NOT NULL
);

-- Сделки
CREATE TABLE IF NOT EXISTS deals (
    deal_id     INTEGER PRIMARY KEY,
    object_id   INTEGER NOT NULL REFERENCES objects(object_id),
    client_id   INTEGER REFERENCES clients(client_id),
    agent_id    INTEGER REFERENCES agents(agent_id),
    deal_date   TEXT    NOT NULL,
    price_final INTEGER NOT NULL,
    commission  INTEGER,
    UNIQUE (object_id, deal_date)
);

-- Индексы для частых выборок
CREATE INDEX IF NOT EXISTS ix_objects_search  ON objects (deal_type, status, district_id, rooms, price);
CREATE INDEX IF NOT EXISTS ix_objects_listed  ON objects (listed_at);
CREATE INDEX IF NOT EXISTS ix_clients_created ON clients (created_at);
CREATE INDEX IF NOT EXISTS ix_requests_status ON requests (status);
CREATE INDEX IF NOT EXISTS ix_deals_date      ON deals (deal_date);

-- ---------------------------------------------------------------------
--  Представления (готовые запросы для офиса)
-- ---------------------------------------------------------------------

-- Подбор активных объектов под активные заявки клиентов
-- (бюджет допускается превысить не более чем на 5 %)
CREATE VIEW IF NOT EXISTS v_matches AS
SELECT r.request_id,
       c.full_name               AS client,
       r.deal_type,
       r.rooms                   AS want_rooms,
       r.budget_max,
       o.object_id,
       d.name                    AS district,
       o.address,
       o.rooms,
       o.area,
       o.price
FROM requests r
JOIN clients  c ON c.client_id = r.client_id
JOIN objects  o ON o.deal_type = r.deal_type
               AND o.status = 'Активен'
               AND (r.district_id IS NULL OR o.district_id = r.district_id)
               AND (r.rooms       IS NULL OR o.rooms       = r.rooms)
               AND (r.budget_max  IS NULL OR o.price <= r.budget_max * 1.05)
LEFT JOIN districts d ON d.district_id = o.district_id
WHERE r.status = 'Активна';

-- Средняя цена квадратного метра (продажа) по районам
CREATE VIEW IF NOT EXISTS v_price_per_m2 AS
SELECT d.name                                AS district,
       COUNT(*)                              AS objects_cnt,
       CAST(AVG(o.price / o.area) AS INTEGER) AS avg_price_m2
FROM objects o
JOIN districts d ON d.district_id = o.district_id
WHERE o.deal_type = 'Продажа' AND o.area > 0
GROUP BY d.name;

-- Нагрузка и результаты агентов
CREATE VIEW IF NOT EXISTS v_agent_stats AS
SELECT a.agent_id,
       a.full_name,
       a.team,
       (SELECT COUNT(*) FROM objects  o WHERE o.agent_id = a.agent_id AND o.status = 'Активен') AS active_objects,
       (SELECT COUNT(*) FROM requests r JOIN clients c ON c.client_id = r.client_id
         WHERE c.agent_id = a.agent_id AND r.status = 'Активна')                              AS active_requests,
       (SELECT COUNT(*) FROM deals    x WHERE x.agent_id = a.agent_id)                           AS deals_total
FROM agents a
WHERE a.is_active = 1;
