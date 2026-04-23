import pytest
import os
import sqlite3


def test_database_creation():
    """Тест создания базы данных при запуске"""
    db_path = 'compik.db'
    if os.path.exists(db_path):
        os.remove(db_path)

    # Импорт и создание экземпляра приложения
    import compik
    app = compik.CompikApp()
    app.update()

    assert os.path.exists(db_path), "База данных не создана"

    # Проверка наличия таблиц
    conn = sqlite3.connect(db_path)
    c = conn.cursor()
    c.execute("SELECT name FROM sqlite_master WHERE type='table'")
    tables = [row[0] for row in c.fetchall()]
    conn.close()

    assert 'parts' in tables, "Таблица parts не создана"
    assert 'builds' in tables, "Таблица builds не создана"

    app.destroy()