# -*- coding: utf-8 -*-
"""
Слой доступа к данным магазина настольных игр «КУБИК».

Здесь собраны ВСЕ SQL-запросы приложения к СУБД Microsoft Access
(файл НастольныеИгры.mdb). База содержит пять таблиц:

    Покупатель    (КодПокупателя, ФИО, Почта, Пароль, Телефон, ДатаРождения)
    Издатель      (КодИздателя, Название, Страна, Описание)
    Игра          (КодИгры, КодИздателя, Название, Жанр, Возраст,
                   МинИгроков, МаксИгроков, Цена, Остаток)
    Заказ         (НомерЗаказа, КодПокупателя, ДатаЗаказа, СпособОплаты,
                   СуммаЗаказа, СтатусЗаказа)
    ПозицияЗаказа (КодПозиции, НомерЗаказа, КодИгры, Количество, ЦенаПозиции)

Модуль демонстрирует основные возможности SQL:
  - простые параметризованные выборки (WHERE ... = ?);
  - многотабличные соединения (INNER/LEFT JOIN);
  - агрегатные функции (COUNT, SUM, AVG, MIN, MAX);
  - группировки (GROUP BY ... HAVING ... ORDER BY);
  - топ-N выборки (в Access — TOP N в списке SELECT);
  - подзапросы и коррелированные подзапросы в скобках;
  - многошаговые операции с транзакцией (заказ + позиция заказа).

Приложение (app.py) не содержит SQL: оно вызывает функции этого модуля.
Так разделяются «что хранится в БД» (здесь) и «как это показывается»
(шаблоны Jinja2).
"""
import os
import pyodbc
from werkzeug.security import generate_password_hash, check_password_hash

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "НастольныеИгры.mdb")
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


def _fmt_date(value):
    """Дата из СУБД в вид ДД.ММ.ГГГГ (пустая строка, если даты нет)."""
    return value.strftime('%d.%m.%Y') if value else ""


def _fmt_money(value):
    """Сумма в вид «12 990.00 ₽»."""
    return f"{float(value or 0):,.2f} ₽"


# ---------------------------------------------------------------------------
# Выборки для витрины и формы заказа
# ---------------------------------------------------------------------------

def get_game_prices():
    """
    Цены игр: словарь {код игры: цена}.

    Простая выборка из одной таблицы. Используется при оформлении заказа,
    чтобы сумма считалась по актуальной цене из СУБД, а не по данным клиента.
    """
    rows = _fetch("SELECT [КодИгры], [Цена] FROM [Игра]")
    return {int(r[0]): float(r[1]) for r in rows if r is not None}


def get_catalog():
    """
    Каталог игр для витрины.

    Демонстрирует LEFT JOIN таблиц [Игра] и [Издатель]: код издателя
    заменяется его названием прямо в СУБД (LEFT — игра без издателя
    всё равно попадёт в каталог). Дополнительно выводятся игровые
    характеристики: жанр, возраст, число игроков.
    """
    sql = """
        SELECT i.[КодИгры], i.[Название], i.[Жанр], i.[Возраст],
               i.[МинИгроков], i.[МаксИгроков], i.[Цена], i.[Остаток],
               iz.[Название] AS [Издатель]
        FROM [Игра] i
        LEFT JOIN [Издатель] iz ON i.[КодИздателя] = iz.[КодИздателя]
        ORDER BY i.[КодИгры]
    """
    rows = _fetch(sql)
    return [{
        "code": int(r[0]),
        "name": str(r[1]),
        "genre": str(r[2]) if r[2] is not None else "—",
        "age": str(r[3]) if r[3] is not None else "—",
        "min_players": int(r[4]) if r[4] is not None else 0,
        "max_players": int(r[5]) if r[5] is not None else 0,
        "price": float(r[6]) if r[6] is not None else 0.0,
        "stock": int(r[7]) if r[7] is not None else 0,
        "publisher": str(r[8]) if r[8] is not None else "—",
    } for r in rows]


# ---------------------------------------------------------------------------
# Сложные выборки: заказы и их состав
# ---------------------------------------------------------------------------

def get_all_orders():
    """
    Журнал всех заказов магазина.

    Демонстрирует INNER JOIN двух таблиц ([Заказ] + [Покупатель]):
    код покупателя заменяется его ФИО прямо в СУБД.
    """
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
    """
    СОСТАВ одного заказа: какие игры и в каком количестве куплены.

    Демонстрирует INNER JOIN таблиц [ПозицияЗаказа] + [Игра] с фильтром
    по параметру (?): коды игр заменяются названиями прямо в СУБД.
    Результат используется для раскрытия состава заказа в личном кабинете.
    """
    sql = """
        SELECT p.[КодПозиции], i.[Название], i.[Жанр], i.[Возраст],
               p.[Количество], p.[ЦенаПозиции]
        FROM [ПозицияЗаказа] p
        INNER JOIN [Игра] i ON p.[КодИгры] = i.[КодИгры]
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
    """Найти код покупателя по почте. Параметризованный запрос (? — защита от инъекций)."""
    row = _fetch("SELECT [КодПокупателя] FROM [Покупатель] WHERE [Почта] = ?",
                 (str(email),), one=True)
    return int(row[0]) if row and row[0] is not None else None


def get_buyer_orders(buyer_id):
    """
    Заказы конкретного покупателя ВМЕСТЕ с составом каждого заказа.

    Основной запрос — параметризованная выборка из [Заказ]; для каждого
    заказа отдельным запросом (get_order_items) подтягивается его состав.
    Так в личном кабинете видно не только сумму, но и что именно куплено.
    """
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
# Авторизация и регистрация покупателя
# ---------------------------------------------------------------------------

def authenticate_buyer(email, password):
    """
    Проверка учётных данных покупателя. Возвращает (код, ФИО) или None.

    Пароль хранится как хеш (werkzeug, pbkdf2/scrypt + соль) — сравнение
    через check_password_hash, а не в SQL.
    """
    row = _fetch("SELECT [КодПокупателя], [ФИО], [Пароль] FROM [Покупатель] "
                 "WHERE [Почта] = ?", (str(email),), one=True)
    if not row:
        return None
    if not check_password_hash(str(row[2] or ''), str(password)):
        return None
    return (int(row[0]), str(row[1]))


def register_buyer(fio, email, password, phone, birthday):
    """
    Добавить нового покупателя (INSERT с параметрами).

    Пароль сохраняется как хеш; значения валидируются (аналог CHECK,
    т.к. Access не поддерживает CHECK в SQL).
    """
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


# ---------------------------------------------------------------------------
# Оформление заказа (две таблицы в одной транзакции)
# ---------------------------------------------------------------------------

def create_order(buyer_id, game_id, quantity, pay_method):
    """
    Создать заказ, позицию И уменьшить склад — всё в ОДНОЙ транзакции.

    Порядок:
      1) читаем цену и остаток игры из [Игра] (клиенту доверять нельзя);
      2) валидация (аналог CHECK, т.к. Access не поддерживает CHECK в SQL):
         цена > 0, количество > 0, остаток достаточен;
      3) INSERT в [Заказ];
      4) номер заказа (MAX по покупателю);
      5) INSERT в [ПозицияЗаказа] (цена позиции = цена × количество);
      6) UPDATE [Игра] — списание проданного количества (отдельным курсором:
         после SELECT на исходном курсоре Access не применяет UPDATE);
      7) commit(); при ошибке — rollback.
    """
    game = _fetch("SELECT [Цена], [Остаток] FROM [Игра] WHERE [КодИгры] = ?",
                  (int(game_id),), one=True)
    if not game or game[0] is None:
        raise ValueError("Игра не найдена")

    unit_price = float(game[0])
    stock = int(game[1] or 0)
    quantity = int(quantity)

    # --- Валидация (аналог CHECK: Цена>0, Остаток>=0, Количество>0) ---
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
        # 1) Сам заказ
        cur.execute("""
            INSERT INTO [Заказ]
            ([КодПокупателя], [ДатаЗаказа], [СпособОплаты], [СуммаЗаказа], [СтатусЗаказа])
            VALUES (?, Date(), ?, ?, ?)
        """, (int(buyer_id), str(pay_method), total_sum, 'Оплачен'))

        # 2) Номер только что созданного заказа этого покупателя
        cur.execute("SELECT MAX([НомерЗаказа]) FROM [Заказ] WHERE [КодПокупателя] = ?",
                    (int(buyer_id),))
        order_id = int(cur.fetchone()[0])

        # 3) Позиция заказа: количество и цена позиции = цена игры × количество
        cur.execute("""
            INSERT INTO [ПозицияЗаказа]
            ([НомерЗаказа], [КодИгры], [Количество], [ЦенаПозиции])
            VALUES (?, ?, ?, ?)
        """, (order_id, int(game_id), quantity, total_sum))

        # 4) Движение склада: списание проданного количества (отдельный курсор)
        cur2 = conn.cursor()
        cur2.execute("UPDATE [Игра] SET [Остаток] = [Остаток] - ? WHERE [КодИгры] = ?",
                     (quantity, int(game_id)))
        cur2.close()

        # 5) Фиксируем все операции одной транзакцией
        conn.commit()
        return order_id
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


# ---------------------------------------------------------------------------
# АНАЛИТИКА: агрегаты, группировки, топ-N и подзапросы
# ---------------------------------------------------------------------------

def analytics_summary():
    """
    Общие показатели магазина одним запросом с агрегатными функциями:
    количество заказов, общая выручка, средний чек, минимальная и
    максимальная сумма заказа.
    """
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
    """
    ТОП игр по выручке: сколько экземпляров продано и на какую сумму.

    Демонстрирует GROUP BY по игре + агрегаты SUM + сортировку
    и ограничение вывода. В Access вместо LIMIT используется TOP N
    в списке SELECT.
    """
    sql = f"""
        SELECT TOP {int(limit)} i.[Название],
               SUM(p.[Количество]) AS [Продано],
               SUM(p.[ЦенаПозиции]) AS [Выручка]
        FROM [Игра] i
        INNER JOIN [ПозицияЗаказа] p ON i.[КодИгры] = p.[КодИгры]
        GROUP BY i.[Название]
        ORDER BY SUM(p.[ЦенаПозиции]) DESC
    """
    rows = _fetch(sql)
    return [{"game": str(r[0]), "sold": int(r[1] or 0),
             "revenue": float(r[2] or 0)} for r in rows]


def analytics_by_publisher():
    """
    Продажи по издателям.

    Демонстрирует соединение ТРЁХ таблиц ([Издатель] + [Игра] +
    [ПозицияЗаказа]) и GROUP BY по названию издателя: продажи игр
    «свёртываются» до уровня издателя.
    """
    sql = """
        SELECT iz.[Название], COUNT(p.[НомерЗаказа]) AS [Позиций],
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
    """
    Продажи по жанрам игр (стратегии, семейные, карточные, ассоциативные и др.).

    Демонстрирует GROUP BY по текстовому полю [Игра].[Жанр]
    с агрегатами и сортировкой по убыванию выручки.
    """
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


def analytics_top_buyers(limit=5):
    """
    Самые активные покупатели по сумме заказов.

    Демонстрирует GROUP BY по покупателю и КОРРЕЛИРОВАННЫЙ ПОДЗАПРОС
    в скобках: в выборку попадают только те покупатели, чья сумма заказов
    выше средней по магазину (подзапрос считается по [Заказ]).
    """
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
    """
    Распределение заказов по способам оплаты.

    Демонстрирует GROUP BY по строковому полю + COUNT + SUM:
    видно, каким способом оплаты чаще платят и на какую сумму.
    """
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
    """
    Игры с остатком ниже порога (складская аналитика).

    WHERE + ORDER BY — простая, но полезная выборка для магазина:
    показывает позиции, которые пора пополнять.
    """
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
    """
    Среднее число позиций в заказе.

    Подзапрос с GROUP BY: сначала считается число позиций по каждому
    заказу, затем берётся среднее по этим значениям.
    """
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
    """
    Стоимость складских остатков игр (цена × остаток, всего).

    Агрегат SUM по вычисляемому выражению.
    """
    row = _fetch("SELECT SUM([Цена] * [Остаток]) FROM [Игра]", one=True)
    return float(row[0] or 0) if row else 0.0


def get_schema_version():
    """
    Версия схемы из служебной таблицы _SchemaInfo — «паспорт» базы,
    основа для будущих миграций.
    """
    try:
        row = _fetch("SELECT TOP 1 [Версия], [ДатаСоздания] FROM [_SchemaInfo]", one=True)
        if row:
            return {"version": str(row[0]), "created": str(row[1])}
    except Exception:
        pass
    return {"version": "не задана", "created": ""}


def cancel_order(order_id):
    """
    Отменить заказ: вернуть проданные позиции на склад (UPDATE) и удалить заказ.

    Всё — в одной транзакции. Позиции перебираем в Python и обновляем склад
    отдельным курсором (Access не применяет UPDATE на курсоре после SELECT).
    """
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


def analytics_stock_movement():
    """
    Движение склада: сколько каждой игры продано (по позициям заказов).

    GROUP BY по игре из [ПозицияЗаказа] — реальное движение, а не
    статичный остаток.
    """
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


# ---------------------------------------------------------------------------
# КЭШ АНАЛИТИКИ (замена materialized view)
# ---------------------------------------------------------------------------

def _ensure_cache_table():
    """
    Создать служебную таблицу кэша агрегатов, если её ещё нет.

    В Access нет MATERIALIZED VIEW, поэтому роль материализованного
    представления играет обычная таблица _AnalyticsCache: в неё один раз
    пишется сводка, а отчёты читают готовые числа — без полного скана.
    """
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
    """
    Пересчитать сводку и записать её в кэш (аналог REFRESH MATERIALIZED VIEW).

    Тяжёлый агрегатный запрос выполняется один раз, результат кладётся
    в _AnalyticsCache; последующие отчёты читают кэш без полного скана.
    """
    _ensure_cache_table()
    s = analytics_summary()
    top = analytics_top_games(1)
    conn = _connect()
    cur = conn.cursor()
    cur.execute("DELETE FROM [_AnalyticsCache]")
    for name, val in [("ВсегоЗаписей", s["total_orders"] if "total_orders" in s else s.get("total_bookings", 0)),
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
    """
    Прочитать сводку из кэша (без пересчёта); если пусто — наполнить.
    """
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
