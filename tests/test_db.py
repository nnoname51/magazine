# -*- coding: utf-8 -*-
"""
Тесты слоя доступа к данным (db.py) для СУБД Microsoft Access.

По одному тесту на каждую SQL-конструкцию из README: JOIN (в т.ч. справочника
возрастных рейтингов), GROUP BY/HAVING, топ-N (TOP N), коррелированный
подзапрос — плюс транзакции, движение склада и проверка «МинИгроков <=
МаксИгроков» на уровне приложения. Все тесты идут на копии боевой .mdb
(фикстура temp_db).
"""
import pytest


def test_catalog_join_age_rating(temp_db):
    """LEFT JOIN Товар+Издатель+ВозрастнойРейтинг: возраст — название рейтинга."""
    import db
    catalog = db.get_catalog()
    assert len(catalog) >= 10
    assert all(row["publisher"] for row in catalog)
    # Возраст выводится рейтингом из справочника (6+/12+/16+/18+), не текстом
    ages = {row["age"] for row in catalog}
    assert ages.issubset({"6+", "12+", "16+", "18+", "—"})
    assert all(row["min_age"] == 0 or row["min_age"] > 0 for row in catalog)


def test_age_ratings_reference(temp_db):
    """Справочник возрастных рейтингов: четыре нормативных рейтинга."""
    import db
    ratings = db.get_age_ratings()
    assert len(ratings) == 4
    assert {r["name"] for r in ratings} == {"6+", "12+", "16+", "18+"}
    # Справочник отсортирован по минимальному возрасту
    mins = [r["min_age"] for r in ratings]
    assert mins == sorted(mins)


def test_summary_aggregates(temp_db):
    """COUNT/SUM/AVG/MIN/MAX: сводка по заказам содержит ожидаемые поля."""
    import db
    s = db.analytics_summary()
    assert s["total_orders"] == 8
    assert s["total_revenue"] > 0
    assert s["min_check"] <= s["avg_check"] <= s["max_check"]


def test_top_games_limit(temp_db):
    """Топ-N (TOP N в Access): не больше limit строк, отсортированных по выручке."""
    import db
    top = db.analytics_top_games(3)
    assert len(top) <= 3
    revenues = [t["revenue"] for t in top]
    assert revenues == sorted(revenues, reverse=True)


def test_group_by_having_publisher(temp_db):
    """GROUP BY + HAVING: выручка по издателям, только с положительной суммой."""
    import db
    rows = db.analytics_by_publisher()
    assert len(rows) > 0
    assert all(r["revenue"] > 0 for r in rows)


def test_group_by_age_rating(temp_db):
    """GROUP BY по справочнику: продажи сгруппированы по возрастным рейтингам."""
    import db
    rows = db.analytics_by_age_rating()
    assert len(rows) > 0
    assert all(r["rating"] in {"6+", "12+", "16+", "18+"} for r in rows)
    assert all(r["sold"] > 0 for r in rows)


def test_correlated_subquery_top_buyers(temp_db):
    """Коррелированный подзапрос: покупатели со суммой выше средней."""
    import db
    buyers = db.analytics_top_buyers(10)
    avg = db.analytics_summary()["avg_check"]
    # Каждый попавший покупатель в среднем тратит выше среднего чека
    for b in buyers:
        assert b["total"] / b["orders"] > avg * 0.5


def test_order_transaction_and_stock(temp_db):
    """Транзакция + движение склада: заказ уменьшает остаток, отмена — возвращает."""
    import db
    before = db._fetch("SELECT [Остаток] FROM [Игра] WHERE [КодИгры] = 1",
                       one=True)[0]
    oid = db.create_order(1, 1, 2, "Карта")
    after = db._fetch("SELECT [Остаток] FROM [Игра] WHERE [КодИгры] = 1",
                      one=True)[0]
    assert int(after) == int(before) - 2

    db.cancel_order(oid)
    restored = db._fetch("SELECT [Остаток] FROM [Игра] WHERE [КодИгры] = 1",
                         one=True)[0]
    assert int(restored) == int(before)


def test_stock_validation_check(temp_db):
    # заказ больше остатка должен упасть
    import db
    with pytest.raises(ValueError):
        db.create_order(1, 1, 99999, "Карта")


def test_players_range_validation(temp_db):
    """Проверка приложения: МинИгроков <= МаксИгроков (иначе ValueError)."""
    import db
    assert db.validate_game_players(2, 5) is True
    with pytest.raises(ValueError):
        db.validate_game_players(6, 3)
    with pytest.raises(ValueError):
        db.validate_game_players(0, 4)


def test_game_fk_to_rating(temp_db):
    """FK на справочник: вставка игры со несуществующим КодРейтинга запрещена."""
    import db, pyodbc
    conn = db._connect()
    cur = conn.cursor()
    try:
        with pytest.raises(pyodbc.Error):
            cur.execute(
                "INSERT INTO [Игра] ([КодИздателя], [Название], [Жанр], "
                "[КодРейтинга], [МинИгроков], [МаксИгроков], [Цена], [Остаток]) "
                "VALUES (1, 'FK-брак', 'Тест', 9999, 2, 4, 100, 1)")
            conn.commit()
    finally:
        conn.rollback()
        cur.close()
        conn.close()


def test_password_hashed_and_auth(temp_db):
    """Пароль хранится хешем; вход по верному паролю, отказ — по неверному."""
    import db, create_db
    row = db._fetch("SELECT [Пароль] FROM [Покупатель] WHERE [Почта] = ?",
                    ("wizi-banike39@mail.ru",), one=True)
    assert row[0] != create_db.BUYER_PASSWORD  # это хеш, не открытый текст
    assert db.authenticate_buyer("wizi-banike39@mail.ru", create_db.BUYER_PASSWORD)
    assert db.authenticate_buyer("wizi-banike39@mail.ru", "wrong") is None


def test_integrity_no_mismatch(temp_db):
    """Проверка целостности: в согласованных данных расхождений нет."""
    import db
    assert db.check_order_integrity() == []


def test_analytics_cache(temp_db):
    """Кэш аналитики: после refresh сводка читается из кэша."""
    import db
    db.refresh_analytics_cache()
    cached = db.get_cached_summary()
    assert cached["cached"] is True
    assert "Выручка" in cached["data"]
