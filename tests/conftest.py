# -*- coding: utf-8 -*-
"""
Общие фикстуры pytest.

Тесты работают с Access (pyodbc). Боевой файл НастольныеИгры.mdb
КОПИРУЕТСЯ во временную папку (tmp_path), а фикстура подменяет db.DB_PATH
и строку подключения db.CONN_STR на копию: тесты не портят рабочие данные
и не зависят от их состояния. Копия удаляется вместе с временной папкой.
"""
import os
import shutil
import sys

import pytest

# Корень проекта — в sys.path, чтобы импортировать app/db/config/create_db
PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PROJECT_ROOT)

import create_db as cd  # noqa: E402  (нужны TABLES, DB_PATH и демо-пароли)


@pytest.fixture()
def temp_db(tmp_path, monkeypatch):
    """Скопировать боевую .mdb во временную папку и переключить db на копию."""
    db_file = str(tmp_path / "test.mdb")

    # Если боевой базы нет — собираем её описание заново (как create_db.py),
    # иначе копируем существующий файл .mdb.
    if not os.path.exists(cd.DB_PATH):
        from db_builder import build_database, write_schema_version
        build_database(db_file, cd.TABLES)
        write_schema_version(db_file)
    else:
        shutil.copy2(cd.DB_PATH, db_file)

    import db
    monkeypatch.setattr(db, "DB_PATH", db_file)
    monkeypatch.setattr(
        db, "CONN_STR",
        "Driver={Microsoft Access Driver (*.mdb, *.accdb)};DBQ=%s;" % db_file)

    # Боевой .mdb собран скриптом с ДРУГИМ (прошлым) случайным паролем,
    # поэтому в копии проставляем хеш текущего пароля create_db.BUYER_PASSWORD —
    # иначе тесты входа не смогли бы знать пароль демо-покупателя.
    conn = db._connect()
    cur = conn.cursor()
    cur.execute("UPDATE [Покупатель] SET [Пароль] = ?", (cd.BUYER_HASH,))
    conn.commit()
    cur.close()
    conn.close()

    yield db_file


@pytest.fixture()
def client(temp_db, monkeypatch):
    """Flask-клиент поверх временной базы."""
    import app as appmod
    appmod.app.config["TESTING"] = True
    # Подставляем временную базу в слой данных
    monkeypatch.setattr(appmod.db, "DB_PATH", temp_db)
    monkeypatch.setattr(
        appmod.db, "CONN_STR",
        "Driver={Microsoft Access Driver (*.mdb, *.accdb)};DBQ=%s;" % temp_db)
    return appmod.app.test_client()
