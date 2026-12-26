# -*- coding: utf-8 -*-
"""Общая подготовка тестов: отдельная папка данных и путь к модулям программы."""
import os
import sys
import tempfile

DATA = tempfile.mkdtemp(prefix="certtracker_tests_")
os.environ["CERTTRACKER_DATA"] = DATA
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)


def new_db():
    """Пустая база во временном файле."""
    from ct_core import Database
    return Database(os.path.join(tempfile.mkdtemp(dir=DATA), "t.db"))


def iso_in(days: int) -> str:
    """Дата через N дней (отрицательное - в прошлом) в формате ISO."""
    from datetime import date, timedelta
    return (date.today() + timedelta(days=days)).isoformat()
