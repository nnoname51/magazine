# -*- coding: utf-8 -*-
"""
Слой доступа к данным магазина настольных игр «КУБИК».

Здесь весь SQL приложения к базе Microsoft Access (файл НастольныеИгры.mdb,
через pyodbc). Шесть таблиц: Покупатель, Издатель, ВозрастнойРейтинг, Игра,
Заказ, ПозицияЗаказа. В app.py SQL нет.

В Access нет CHECK-ограничений, поэтому проверки (цена > 0, количество > 0,
остаток достаточен, мин игроков <= макс) делаются в коде — см.
validate_game_players и create_order.

Ещё одна особенность Access: после SELECT на курсоре UPDATE по тому же
соединению не применяется, поэтому склад двигаем отдельным курсором.
"""
import os

import pyodbc
from werkzeug.security import generate_password_hash, check_password_hash

import config

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
# путь к базе приводим к абсолютному: драйвер Access не открывает .mdb
# по относительному пути (а в .env он обычно относительный)
DB_PATH = config.DB_PATH
if not os.path.isabs(DB_PATH):
    DB_PATH = os.path.join(BASE_DIR, DB_PATH)
# строка подключения к Access через ODBC
CONN_STR = f"Driver={{Microsoft Access Driver (*.mdb, *.accdb)}};DBQ={DB_PATH};"


def _connect():
    return pyodbc.connect(CONN_STR)


def _fetch(sql, params=(), one=False):
    # выполнить SELECT и вернуть список строк (или одну строку)
    conn = _connect()
    cur = conn.cursor()
    cur.execute(sql, params)
    rows = cur.fetchall()
    cur.close()
    conn.close()
    return (rows[0] if rows else None) if one else rows


def _fmt_date(value):
    # дата из базы в вид ДД.ММ.ГГГГ
    return value.strftime('%d.%m.%Y') if value else ""


def _fmt_money(value):
    # сумма в вид «12 990.00 ₽»
    return f"{float(value or 0):,.2f} ₽"


# ---------------------------------------------------------------------------
# Выборки для витрины и формы заказа
# ---------------------------------------------------------------------------

def get_game_prices():
    # {код игры: цена} — чтобы считать сумму по цене из базы, а не от клиента
    rows = _fetch("SELECT [КодИгры], [Цена] FROM [Игра]")
    return {int(r[0]): float(r[1]) for r in rows if r is not None}


def get_catalog():
    # каталог: издатель и возраст подтягиваются join-ом, а не хранятся текстом
    sql = """
        SELECT i.[КодИгры], i.[Название], i.[Жанр], vr.[Название] AS [Возраст],
               vr.[МинВозраст], i.[МинИгроков], i.[МаксИгроков],
               i.[Цена], i.[Остаток], iz.[Название] AS [Издатель]
        FROM ([Игра] i
            LEFT JOIN [Издатель] iz ON i.[КодИздателя] = iz.[КодИздателя])
            LEFT JOIN [ВозрастнойРейтинг] vr ON i.[КодРейтинга] = vr.[КодРейтинга]
        ORDER BY i.[КодИгры]
    """
    rows = _fetch(sql)
    # LEFT JOIN: без издателя/рейтинга игра всё равно попадёт в список
    dataset = []
    for r in rows:
        dataset.append({
            "code": int(r[0]),
            "name": str(r[1]),
            "genre": str(r[2]) if r[2] is not None else "—",
            "age": str(r[3]) if r[3] is not None else "—",
            "min_age": int(r[4]) if r[4] is not None else 0,
            "min_players": int(r[5]) if r[5] is not None else 0,
            "max_players": int(r[6]) if r[6] is not None else 0,
            "price": float(r[7]) if r[7] is not None else 0.0,
            "stock": int(r[8]) if r[8] is not None else 0,
            "publisher": str(r[9]) if r[9] is not None else "—",
        })
    return dataset


def get_age_ratings():
    rows = _fetch("SELECT [КодРейтинга], [Название], [МинВозраст] "
                  "FROM [ВозрастнойРейтинг] ORDER BY [МинВозраст]")
    return [{"code": int(r[0]), "name": str(r[1]),
             "min_age": int(r[2]) if r[2] is not None else 0} for r in rows]


# ---------------------------------------------------------------------------
# Заказы и их состав
# ---------------------------------------------------------------------------

def get_all_orders():
    # журнал всех заказов, вместо кода покупателя — его ФИО (INNER JOIN)
    sql = """
        SELECT z.[НомерЗаказа], k.[ФИО], z.[ДатаЗаказа], z.[СпособОплаты],
               z.[СуммаЗаказа], z.[СтатусЗаказа]
        FROM [Заказ] z
        INNER JOIN [Покупатель] k ON z.[КодПокупателя] = k.[КодПокупателя]
        ORDER BY z.[НомерЗаказа]
    """
    rows = _fetch(sql)
    return [{
        "id": str(r[0]),
        "buyer_name": str(r[1]),
        "order_date": _fmt_date(r[2]),
        "payment": str(r[3] or ''),
        "total_price": _fmt_money(r[4]),
        "status": str(r[5] or ''),
    } for r in rows]


def get_order_items(order_id):
    # состав одного заказа — какие игры и сколько
    sql = """
        SELECT p.[КодПозиции], i.[Название], i.[Жанр], vr.[Название] AS [Возраст],
               p.[Количество], p.[ЦенаПозиции]
        FROM ([ПозицияЗаказа] p
            INNER JOIN [Игра] i ON p.[КодИгры] = i.[КодИгры])
            LEFT JOIN [ВозрастнойРейтинг] vr ON i.[КодРейтинга] = vr.[КодРейтинга]
        WHERE p.[НомерЗаказа] = ?
        ORDER BY p.[КодПозиции]
    """
    rows = _fetch(sql, (int(order_id),))
    return [{
        "position_id": int(r[0]),
        "game_name": str(r[1]),
        "genre": str(r[2]) if r[2] is not None else "—",
        "age": str(r[3]) if r[3] is not None else "—",
        "quantity": int(r[4] or 0),
        "position_price": _fmt_money(r[5]),
    } for r in rows]


def get_buyer_id_by_email(email):
    row = _fetch("SELECT [КодПокупателя] FROM [Покупатель] WHERE [Почта] = ?",
                 (str(email),), one=True)
    return int(row[0]) if row and row[0] is not None else None


def get_buyer_orders(buyer_id):
    # заказы покупателя; состав каждого подтягиваем отдельным запросом
    sql = """
        SELECT [НомерЗаказа], [ДатаЗаказа], [СпособОплаты],
               [СуммаЗаказа], [СтатусЗаказа]
        FROM [Заказ]
        WHERE [КодПокупателя] = ?
        ORDER BY [ДатаЗаказа] DESC
    """
    rows = _fetch(sql, (int(buyer_id),))
    orders = []
    for r in rows:
        order_id = int(r[0])
        orders.append({
            "id": str(order_id),
            "order_date": _fmt_date(r[1]),
            "payment": str(r[2] or ''),
            "total_price": _fmt_money(r[3]),
            "status": str(r[4] or ''),
            "composition": get_order_items(order_id),
        })
    return orders


# ---------------------------------------------------------------------------
# Авторизация и регистрация
# ---------------------------------------------------------------------------

def authenticate_buyer(email, password):
    # пароль в базе — хеш, сверяем через check_password_hash
    row = _fetch("SELECT [КодПокупателя], [ФИО], [Пароль] FROM [Покупатель] "
                 "WHERE [Почта] = ?", (str(email),), one=True)
    if not row:
        return None
    if not check_password_hash(str(row[2] or ''), str(password)):
        return None
    return (int(row[0]), str(row[1]))


def register_buyer(fio, email, password, phone, birthday):
    if not fio or not email or not password:
        raise ValueError("ФИО, почта и пароль обязательны")
    email = str(email).strip()
    if '@' not in email:
        raise ValueError("Некорректный адрес почты")

    password_hash = generate_password_hash(str(password))

    conn = _connect()
    cur = conn.cursor()
    cur.execute("INSERT INTO [Покупатель] ([ФИО], [Почта], [Пароль], [Телефон], "
                "[ДатаРождения]) VALUES (?, ?, ?, ?, ?)",
                (str(fio), email, password_hash, str(phone), birthday))
    conn.commit()
    cur.close()
    conn.close()


def validate_game_players(min_players, max_players):
    """
    Проверяет диапазон игроков: мин > 0 и мин <= макс.

    В Access CHECK недоступен, так что ловим ошибку здесь — до вставки игры.
    """
    try:
        mn = int(min_players)
        mx = int(max_players)
    except (TypeError, ValueError):
        raise ValueError("Число игроков должно быть целым")
    if mn <= 0:
        raise ValueError("Минимальное число игроков должно быть больше нуля")
    if mn > mx:
        raise ValueError("Минимальное число игроков не может быть больше максимального")
    return True


# ---------------------------------------------------------------------------
# Оформление заказа
# ---------------------------------------------------------------------------

def create_order(buyer_id, game_id, quantity, pay_method):
    """
    Оформляет заказ, позицию и списание склада в одной транзакции.

    Цену и остаток берём из базы (клиенту доверять нельзя), при ошибке — rollback.
    """
    game = _fetch("SELECT [Цена], [Остаток] FROM [Игра] WHERE [КодИгры] = ?",
                  (int(game_id),), one=True)
    if not game or game[0] is None:
        raise ValueError("Игра не найдена")

    unit_price = float(game[0])
    stock = int(game[1] or 0)
    quantity = int(quantity)

    if unit_price <= 0:
        raise ValueError("Некорректная цена игры")
    if quantity <= 0:
        raise ValueError("Количество должно быть больше нуля")
    if quantity > stock:
        raise ValueError("Недостаточно игр на складе (доступно: %d)" % stock)

    total_sum = unit_price * quantity

    conn = _connect()
    try:
        cur = conn.cursor()
        cur.execute("""
            INSERT INTO [Заказ]
            ([КодПокупателя], [ДатаЗаказа], [СпособОплаты], [СуммаЗаказа], [СтатусЗаказа])
            VALUES (?, Date(), ?, ?, ?)
        """, (int(buyer_id), str(pay_method), total_sum, 'Оплачен'))

        cur.execute("SELECT MAX([НомерЗаказа]) FROM [Заказ] WHERE [КодПокупателя] = ?",
                    (int(buyer_id),))
        order_id = int(cur.fetchone()[0])

        cur.execute("""
            INSERT INTO [ПозицияЗаказа]
            ([НомерЗаказа], [КодИгры], [Количество], [ЦенаПозиции])
            VALUES (?, ?, ?, ?)
        """, (order_id, int(game_id), quantity, total_sum))

        # склад — отдельным курсором (Access не даёт UPDATE после SELECT)
        cur2 = conn.cursor()
        cur2.execute("UPDATE [Игра] SET [Остаток] = [Остаток] - ? WHERE [КодИгры] = ?",
                     (quantity, int(game_id)))
        cur2.close()

        conn.commit()
        return order_id
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def cancel_order(order_id):
    # отмена: возвращаем игры на склад и удаляем заказ, всё одной транзакцией
    conn = _connect()
    try:
        cur = conn.cursor()
        cur.execute("SELECT [КодИгры], [Количество] FROM [ПозицияЗаказа] "
                    "WHERE [НомерЗаказа] = ?", (int(order_id),))
        items = cur.fetchall()
        cur2 = conn.cursor()
        for code, qty in items:
            cur2.execute("UPDATE [Игра] SET [Остаток] = [Остаток] + ? "
                         "WHERE [КодИгры] = ?", (int(qty or 0), int(code)))
        cur2.close()
        cur.execute("DELETE FROM [ПозицияЗаказа] WHERE [НомерЗаказа] = ?", (int(order_id),))
        cur.execute("DELETE FROM [Заказ] WHERE [НомерЗаказа] = ?", (int(order_id),))
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


# ---------------------------------------------------------------------------
# Аналитика
# ---------------------------------------------------------------------------

def analytics_summary():
    # общие цифры одним запросом: COUNT / SUM / AVG / MIN / MAX
    row = _fetch("""
        SELECT COUNT(*), SUM([СуммаЗаказа]), AVG([СуммаЗаказа]),
               MIN([СуммаЗаказа]), MAX([СуммаЗаказа])
        FROM [Заказ]
    """, one=True)
    return {
        "total_orders": int(row[0] or 0),
        "total_revenue": float(row[1] or 0),
        "avg_check": float(row[2] or 0),
        "min_check": float(row[3] or 0),
        "max_check": float(row[4] or 0),
    }


def analytics_top_games(limit=5):
    # топ-5 игр по выручке (в Access вместо LIMIT — TOP N)
    sql = f"""
        SELECT TOP {int(limit)} i.[Название], i.[Жанр],
               SUM(p.[Количество]) AS [Продано],
               SUM(p.[ЦенаПозиции]) AS [Выручка]
        FROM [Игра] i
        INNER JOIN [ПозицияЗаказа] p ON i.[КодИгры] = p.[КодИгры]
        GROUP BY i.[Название], i.[Жанр]
        ORDER BY SUM(p.[ЦенаПозиции]) DESC
    """
    rows = _fetch(sql)
    return [{"game": str(r[0]), "genre": str(r[1]) if r[1] is not None else "—",
             "sold": int(r[2] or 0), "revenue": float(r[3] or 0)} for r in rows]


def analytics_by_publisher():
    # продажи по издателям — join трёх таблиц и GROUP BY
    sql = """
        SELECT iz.[Название], COUNT(p.[КодПозиции]) AS [Позиций],
               SUM(p.[Количество]) AS [Продано],
               SUM(p.[ЦенаПозиции]) AS [Выручка]
        FROM (([Издатель] iz
            INNER JOIN [Игра] i ON iz.[КодИздателя] = i.[КодИздателя])
            INNER JOIN [ПозицияЗаказа] p ON i.[КодИгры] = p.[КодИгры])
        GROUP BY iz.[Название]
        HAVING SUM(p.[ЦенаПозиции]) > 0
        ORDER BY SUM(p.[ЦенаПозиции]) DESC
    """
    rows = _fetch(sql)
    return [{"publisher": str(r[0]), "positions": int(r[1] or 0),
             "sold": int(r[2] or 0), "revenue": float(r[3] or 0)} for r in rows]


def analytics_by_genre():
    # продажи по жанрам (GROUP BY по текстовому полю)
    sql = """
        SELECT i.[Жанр], SUM(p.[Количество]) AS [Продано],
               SUM(p.[ЦенаПозиции]) AS [Выручка]
        FROM [Игра] i
        INNER JOIN [ПозицияЗаказа] p ON i.[КодИгры] = p.[КодИгры]
        GROUP BY i.[Жанр]
        ORDER BY SUM(p.[ЦенаПозиции]) DESC
    """
    rows = _fetch(sql)
    return [{"genre": str(r[0]), "sold": int(r[1] or 0),
             "revenue": float(r[2] or 0)} for r in rows]


def analytics_by_age_rating():
    # продажи по возрастным рейтингам — join справочника
    sql = """
        SELECT vr.[Название], vr.[МинВозраст],
               SUM(p.[Количество]) AS [Продано],
               SUM(p.[ЦенаПозиции]) AS [Выручка]
        FROM ([ВозрастнойРейтинг] vr
            INNER JOIN [Игра] i ON vr.[КодРейтинга] = i.[КодРейтинга])
            INNER JOIN [ПозицияЗаказа] p ON i.[КодИгры] = p.[КодИгры]
        GROUP BY vr.[Название], vr.[МинВозраст]
        ORDER BY SUM(p.[ЦенаПозиции]) DESC
    """
    rows = _fetch(sql)
    return [{"rating": str(r[0]), "min_age": int(r[1] or 0),
             "sold": int(r[2] or 0), "revenue": float(r[3] or 0)} for r in rows]


def analytics_top_buyers(limit=5):
    # покупатели, чья сумма заказов выше средней (подзапрос в HAVING)
    sql = f"""
        SELECT TOP {int(limit)} k.[ФИО], COUNT(z.[НомерЗаказа]) AS [Заказов],
               SUM(z.[СуммаЗаказа]) AS [Сумма]
        FROM [Покупатель] k
        INNER JOIN [Заказ] z ON k.[КодПокупателя] = z.[КодПокупателя]
        GROUP BY k.[ФИО]
        HAVING SUM(z.[СуммаЗаказа]) > (SELECT AVG([СуммаЗаказа]) FROM [Заказ])
        ORDER BY SUM(z.[СуммаЗаказа]) DESC
    """
    rows = _fetch(sql)
    return [{"buyer": str(r[0]), "orders": int(r[1] or 0),
             "total": float(r[2] or 0)} for r in rows]


def analytics_payment_methods():
    # сколько заказов и на какую сумму по каждому способу оплаты
    sql = """
        SELECT [СпособОплаты], COUNT(*) AS [Заказов], SUM([СуммаЗаказа]) AS [Сумма]
        FROM [Заказ]
        GROUP BY [СпособОплаты]
        ORDER BY COUNT(*) DESC
    """
    rows = _fetch(sql)
    return [{"method": str(r[0] or '—'), "count": int(r[1] or 0),
             "total": float(r[2] or 0)} for r in rows]


def analytics_low_stock(threshold=15):
    # игры, которые пора докупать — остаток ниже порога
    sql = """
        SELECT i.[Название], iz.[Название] AS [Издатель], i.[Жанр], i.[Остаток]
        FROM [Игра] i
        LEFT JOIN [Издатель] iz ON i.[КодИздателя] = iz.[КодИздателя]
        WHERE i.[Остаток] < ?
        ORDER BY i.[Остаток]
    """
    rows = _fetch(sql, (int(threshold),))
    return [{"name": str(r[0]), "publisher": str(r[1] or '—'),
             "genre": str(r[2] or '—'), "stock": int(r[3] or 0)} for r in rows]


def analytics_avg_items_per_order():
    # среднее число позиций в заказе: сначала COUNT по заказу, потом AVG
    sql = """
        SELECT AVG([cnt]) FROM (
            SELECT COUNT(*) AS [cnt]
            FROM [ПозицияЗаказа]
            GROUP BY [НомерЗаказа]
        )
    """
    row = _fetch(sql, one=True)
    return float(row[0] or 0) if row else 0.0


def analytics_stock_value():
    # сумма по всему складу: цена × остаток
    row = _fetch("SELECT SUM([Цена] * [Остаток]) FROM [Игра]", one=True)
    return float(row[0] or 0) if row else 0.0


def get_schema_version():
    # версия схемы из служебной таблицы _SchemaInfo
    try:
        row = _fetch("SELECT TOP 1 [Версия], [ДатаСоздания] FROM [_SchemaInfo]", one=True)
        if row:
            return {"version": str(row[0]), "created": str(row[1])}
    except Exception:
        pass
    return {"version": "не задана", "created": ""}


def analytics_stock_movement():
    # сколько каждой игры продано (движение склада, а не текущий остаток)
    sql = """
        SELECT i.[Название], i.[Остаток] AS [ОстатокСейчас],
               SUM(p.[Количество]) AS [Продано],
               SUM(p.[ЦенаПозиции]) AS [Выручка]
        FROM [Игра] i
        INNER JOIN [ПозицияЗаказа] p ON i.[КодИгры] = p.[КодИгры]
        GROUP BY i.[Название], i.[Остаток]
        ORDER BY SUM(p.[Количество]) DESC
    """
    rows = _fetch(sql)
    return [{"name": str(r[0]), "stock": int(r[1] or 0), "sold": int(r[2] or 0),
             "revenue": float(r[3] or 0)} for r in rows]


def check_order_integrity():
    # заказы, где сумма шапки не совпала с суммой позиций (в норме — пусто)
    sql = """
        SELECT z.[НомерЗаказа], z.[СуммаЗаказа],
               (SELECT SUM(p.[ЦенаПозиции]) FROM [ПозицияЗаказа] p
                WHERE p.[НомерЗаказа] = z.[НомерЗаказа]) AS [СуммаПозиций]
        FROM [Заказ] z
        WHERE z.[СуммаЗаказа] <> (SELECT SUM(p.[ЦенаПозиции]) FROM [ПозицияЗаказа] p
                                  WHERE p.[НомерЗаказа] = z.[НомерЗаказа])
    """
    rows = _fetch(sql)
    return [{"id": int(r[0]), "order_sum": float(r[1] or 0),
             "items_sum": float(r[2] or 0)} for r in rows]


# ---------------------------------------------------------------------------
# Кэш аналитики (сводку считаем редко, читаем часто)
# ---------------------------------------------------------------------------

def _ensure_cache_table():
    # в Access нет materialized view, поэтому сводка лежит в обычной таблице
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
    # пересчитываем сводку и кладём её в кэш
    _ensure_cache_table()
    s = analytics_summary()
    top = analytics_top_games(1)
    conn = _connect()
    cur = conn.cursor()
    cur.execute("DELETE FROM [_AnalyticsCache]")
    for name, val in [("ВсегоЗаказов", s["total_orders"]),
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
    # читаем сводку из кэша; если пусто — сначала наполняем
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
