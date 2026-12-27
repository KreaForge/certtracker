# -*- coding: utf-8 -*-
"""Ядро программы без интерфейса: пути, настройки, даты и статусы, база данных SQLite."""

import base64
import calendar
import csv
import hashlib
import html as html_lib
import json
import math
import os
import re
import shutil
import smtplib
import socket
import sqlite3
import subprocess
import sys
import threading
import time
import traceback
import urllib.request
from datetime import date, datetime, timedelta
from email.message import EmailMessage
from email.utils import formatdate

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    HAS_OPENPYXL = True
except Exception:                                               # noqa: BLE001
    HAS_OPENPYXL = False



import importlib.util


def _detect_legacy_edition() -> bool:
    """True в редакции для Windows 7/8 (PySide2): определяется по тому, какая библиотека Qt подключена."""
    mod = sys.modules.get("PySide6")
    if mod is not None:
        return getattr(mod, "__name__", "") == "PySide2"
    try:
        return (importlib.util.find_spec("PySide6") is None
                and importlib.util.find_spec("PySide2") is not None)
    except (ImportError, ValueError):
        return False


IS_LEGACY_EDITION = _detect_legacy_edition()
RELEASE_ASSET = "CertTracker_Win7.exe" if IS_LEGACY_EDITION else "CertTracker.exe"


APP_NAME = "CertTracker"


APP_TITLE = "Учёт служебных удостоверений"


COMPANY_NAME = "ООО «ТПЕС - Сервис»"


DEVELOPER_NAME = "Ведущий инженер Клишин В.В."


APP_CREATED_DATE = "26.06.2026"


APP_VERSION = "1.0.0"


UPDATE_REPO_MODERN = "KreaForge/certtracker"


UPDATE_REPO_LEGACY = "KreaForge/certtracker.7"


DEFAULT_UPDATE_REPO = UPDATE_REPO_LEGACY if IS_LEGACY_EDITION else UPDATE_REPO_MODERN


DEFAULT_NOTIFY_DAYS = 30


PERIOD_CHOICES = [
    ("Вручную", 0),
    ("6 месяцев", 6),
    ("1 год", 12),
    ("2 года", 24),
    ("3 года", 36),
    ("4 года", 48),
    ("5 лет", 60),
]


DEFAULT_TEMPLATES = [
    ("Работа на высоте III (не требуется)", 36),
    ("Работа на высоте II", 36),
    ("ГНВП", 24),
    ("Медицинский осмотр (МО)", 12),
    ("Углубленный медицинский осмотр (УМО)", 36),
    ("Охрана труда А", 36),
    ("Охрана труда Б", 36),
    ("Охрана труда В", 12),
    ("Оказание первой помощи", 36),
    ("Средства индивидуальной защиты (СИЗ)", 36),
    ("Промышленная безопасность", 60),
    ("Пожарно-технический минимум", 6),
    ("Газобезопасность/газоанализаторы (не требуется)", 12),
    ("Электробезопасность", 12),
    ("Рабочий люльки (не требуется)", 12),
    ("ВОЗ Электробезопасность", 12),
]


STATUS_TEXT = {"ok": "Действует", "warn": "Истекает", "expired": "Просрочено"}


STATUS_ORDER = {"ok": 0, "warn": 1, "expired": 2}


STATUS_COLORS = {
    "ok": ("#E3F3E9", "#1E7B4F", "#22A06B"),
    "warn": ("#FFF1D6", "#8A5800", "#F0A020"),
    "expired": ("#FDE3E3", "#C62828", "#E53935"),
}


BAR_COLORS = {
    "ok": ("#6FD3A6", "#22A06B"),
    "warn": ("#FFD27A", "#F0A020"),
    "expired": ("#FF8A80", "#E53935"),
}


def data_dir() -> str:
    override = os.environ.get("CERTTRACKER_DATA")  # используется только при самопроверке сборки
    if override:
        os.makedirs(override, exist_ok=True)
        return override
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    path = os.path.join(base, "CertTracker")
    os.makedirs(path, exist_ok=True)
    return path


DB_PATH = os.path.join(data_dir(), "certificates.db")


BACKUP_DIR = os.path.join(data_dir(), "backups")


LOG_PATH = os.path.join(data_dir(), "log.txt")


CONFIG_PATH = os.path.join(data_dir(), "config.json")


DEFAULT_CONFIG = {
    "smtp_host": "",
    "smtp_port": 465,
    "smtp_user": "",
    "smtp_password": "",
    "from_addr": "",
    "use_ssl": True,
    "report_recipient": "",
    "notify_days": DEFAULT_NOTIFY_DAYS,
    "autostart": False,
    "last_check": "",
    "tray_hint_shown": False,
    "auto_backup_enabled": True,
    "auto_backup_employee_id": 0,
    "auto_backup_days": 30,
    "auto_backup_last": "",
    "update_auto": True,
    "update_last_check": "",
    "telegram_role": "",             # "admin" (создаёт бота) или "user" (подключается к готовому)
    "telegram_token": "",            # токен бота от @BotFather (пусто - Telegram не используется)
    "telegram_bot_username": "",
    "wizard_done": False,            # мастер первого запуска пройден или пропущен
    "big_font": False,               # устарело: заменено на ui_scale (учитывается, если ui_scale не задан)
    "ui_scale": "1.0",               # масштаб интерфейса: по умолчанию 100%; "auto" или 1.0 / 1.25 / 1.5 / 1.75 / 2.0
    "theme": "light",                # тема оформления: light / dark / auto (как в Windows)
}


def load_config() -> dict:
    cfg = dict(DEFAULT_CONFIG)
    try:
        if os.path.exists(CONFIG_PATH):
            with open(CONFIG_PATH, encoding="utf-8") as f:
                cfg.update(json.load(f))
    except Exception:
        pass
    return cfg


def save_config(cfg: dict) -> None:
    try:
        with open(CONFIG_PATH, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def log_error(text: str) -> None:
    try:
        with open(LOG_PATH, "a", encoding="utf-8") as f:
            f.write(f"[{datetime.now():%Y-%m-%d %H:%M:%S}] {text}\n")
    except Exception:
        pass


def to_iso(d: date) -> str:
    return d.isoformat()


def iso_to_display(iso_s: str) -> str:
    try:
        return datetime.strptime(iso_s, "%Y-%m-%d").strftime("%d.%m.%Y")
    except Exception:
        return iso_s or ""


def days_left(end_iso: str) -> int:
    try:
        return (date.fromisoformat(end_iso) - date.today()).days
    except Exception:
        return 0


def status_of(end_iso: str, notify_days: int) -> str:
    d = days_left(end_iso)
    if d < 0:
        return "expired"
    if d <= notify_days:
        return "warn"
    return "ok"


def add_months_py(d: date, months: int) -> date:
    total = d.month - 1 + months
    year = d.year + total // 12
    month = total % 12 + 1
    day = min(d.day, calendar.monthrange(year, month)[1])
    return date(year, month, day)


def period_end_date(start_date: date, months: int) -> date:
    if not months or months <= 0:
        return start_date
    return add_months_py(start_date, months) - timedelta(days=1)


def period_title(months: int) -> str:
    for title, m in PERIOD_CHOICES:
        if m == months:
            return title
    return f"{months} мес." if months else ""


def split_emails(value: str) -> list:
    if not value:
        return []
    return [x.strip() for x in re.split(r"[;,]+", value) if x.strip()]


SCHEMA = """
CREATE TABLE IF NOT EXISTS employees (
    id    INTEGER PRIMARY KEY AUTOINCREMENT,
    name  TEXT NOT NULL DEFAULT '',
    email TEXT DEFAULT ''
);

CREATE TABLE IF NOT EXISTS certificates (
    id           INTEGER PRIMARY KEY AUTOINCREMENT,
    employee_id  INTEGER NOT NULL REFERENCES employees(id) ON DELETE CASCADE,
    name         TEXT NOT NULL,
    start_date   TEXT NOT NULL,
    end_date     TEXT NOT NULL,
    period_months INTEGER DEFAULT 0,
    period_text  TEXT DEFAULT '',
    warn_sent    INTEGER DEFAULT 0,
    expired_sent INTEGER DEFAULT 0,
    last_popup   TEXT DEFAULT ''
);

CREATE TABLE IF NOT EXISTS mail_log (
    id        INTEGER PRIMARY KEY AUTOINCREMENT,
    ts        TEXT NOT NULL,
    kind      TEXT NOT NULL,
    key       TEXT DEFAULT '',
    employee  TEXT DEFAULT '',
    subject   TEXT DEFAULT '',
    to_addrs  TEXT DEFAULT '',
    cc_addrs  TEXT DEFAULT '',
    status    TEXT NOT NULL,
    note      TEXT DEFAULT ''
);

CREATE TABLE IF NOT EXISTS templates (
    id     INTEGER PRIMARY KEY AUTOINCREMENT,
    name   TEXT NOT NULL,
    months INTEGER NOT NULL
);
"""


class Database:
    def __init__(self, path: str = DB_PATH):
        self.path = path
        self.conn = None
        self._connect()

    def _connect(self):
        self.conn = sqlite3.connect(self.path)
        self.conn.row_factory = sqlite3.Row
        self.conn.execute("PRAGMA foreign_keys = ON")
        self._repair_employees_table()
        self.conn.executescript(SCHEMA)
        self._migrate()
        self._seed_templates()

    def _repair_employees_table(self):
        try:
            row = self.conn.execute(
                "SELECT type FROM sqlite_master WHERE name='employees'"
            ).fetchone()

            if row and row["type"] != "table":
                try:
                    self.conn.execute("DROP VIEW employees")
                except Exception:
                    pass
                try:
                    self.conn.execute("DROP TABLE employees")
                except Exception:
                    pass
                row = None

            if not row:
                self.conn.execute(
                    """
                    CREATE TABLE IF NOT EXISTS employees (
                        id    INTEGER PRIMARY KEY AUTOINCREMENT,
                        name  TEXT NOT NULL DEFAULT '',
                        email TEXT DEFAULT ''
                    )
                    """
                )
                self.conn.commit()
                return

            cols = {r[1] for r in self.conn.execute("PRAGMA table_info(employees)")}

            if "id" not in cols:
                try:
                    self.conn.execute("DROP TABLE employees_old")
                except Exception:
                    pass

                self.conn.execute("ALTER TABLE employees RENAME TO employees_old")
                self.conn.execute(
                    """
                    CREATE TABLE employees (
                        id    INTEGER PRIMARY KEY AUTOINCREMENT,
                        name  TEXT NOT NULL DEFAULT '',
                        email TEXT DEFAULT ''
                    )
                    """
                )

                old_cols = {r[1] for r in self.conn.execute("PRAGMA table_info(employees_old)")}
                name_col = next(
                    (c for c in ("name", "full_name", "fio", "employee_name", "emp_name") if c in old_cols),
                    None
                )
                email_col = next(
                    (c for c in ("email", "e_mail", "mail") if c in old_cols),
                    None
                )

                if name_col and email_col:
                    self.conn.execute(
                        f"INSERT INTO employees (name, email) "
                        f"SELECT COALESCE({name_col}, ''), COALESCE({email_col}, '') FROM employees_old"
                    )
                elif name_col:
                    self.conn.execute(
                        f"INSERT INTO employees (name, email) "
                        f"SELECT COALESCE({name_col}, ''), '' FROM employees_old"
                    )
                elif email_col:
                    self.conn.execute(
                        f"INSERT INTO employees (name, email) "
                        f"SELECT '', COALESCE({email_col}, '') FROM employees_old"
                    )

                self.conn.execute("DROP TABLE employees_old")
                self.conn.commit()
                return

            if "name" not in cols:
                self.conn.execute("ALTER TABLE employees ADD COLUMN name TEXT DEFAULT ''")
                cols.add("name")

                for possible in ("full_name", "fio", "employee_name", "emp_name"):
                    if possible in cols:
                        self.conn.execute(
                            f"UPDATE employees SET name = COALESCE(NULLIF(name, ''), {possible})"
                        )
                        break

            if "email" not in cols:
                self.conn.execute("ALTER TABLE employees ADD COLUMN email TEXT DEFAULT ''")
                cols.add("email")

                for possible in ("e_mail", "mail"):
                    if possible in cols:
                        self.conn.execute(
                            f"UPDATE employees SET email = COALESCE(NULLIF(email, ''), {possible})"
                        )
                        break

            self.conn.execute(
                "UPDATE employees SET name = 'Без имени' WHERE COALESCE(name, '') = ''"
            )
            self.conn.commit()

        except Exception as e:
            log_error(f"Ошибка лечения таблицы employees: {e}")

            try:
                self.conn.execute("DROP VIEW employees")
            except Exception:
                pass

            try:
                self.conn.execute("DROP TABLE employees")
            except Exception:
                pass

            self.conn.execute(
                """
                CREATE TABLE IF NOT EXISTS employees (
                    id    INTEGER PRIMARY KEY AUTOINCREMENT,
                    name  TEXT NOT NULL DEFAULT '',
                    email TEXT DEFAULT ''
                )
                """
            )
            self.conn.commit()

    def _migrate(self):
        cols = {row[1] for row in self.conn.execute("PRAGMA table_info(certificates)")}
        if "period_months" not in cols:
            self.conn.execute("ALTER TABLE certificates ADD COLUMN period_months INTEGER DEFAULT 0")
        if "period_text" not in cols:
            self.conn.execute("ALTER TABLE certificates ADD COLUMN period_text TEXT DEFAULT ''")
        for col in ("tg_warn_sent", "tg_expired_sent"):          # Telegram-уведомления: отметки «отправлено»
            if col not in cols:
                self.conn.execute(f"ALTER TABLE certificates ADD COLUMN {col} INTEGER DEFAULT 0")
        ecols = {row[1] for row in self.conn.execute("PRAGMA table_info(employees)")}
        for col in ("telegram_chat_id", "tg_code", "tg_name"):   # привязка сотрудника к Telegram
            if col not in ecols:
                self.conn.execute(f"ALTER TABLE employees ADD COLUMN {col} TEXT DEFAULT ''")
        self.conn.commit()

    def _seed_templates(self):
        cnt = self.conn.execute("SELECT COUNT(*) AS c FROM templates").fetchone()["c"]
        if cnt == 0:
            for name, months in DEFAULT_TEMPLATES:
                self.conn.execute("INSERT INTO templates(name, months) VALUES (?, ?)", (name, months))
            self.conn.commit()

    def reopen(self):
        try:
            self.conn.close()
        except Exception:
            pass
        self._connect()

    def close(self):
        try:
            self.conn.close()
        except Exception:
            pass

    def employees(self):
        cur = self.conn.execute("SELECT * FROM employees ORDER BY name COLLATE NOCASE")
        return cur.fetchall()

    def add_employee(self, name: str, email: str) -> int:
        cur = self.conn.execute("INSERT INTO employees(name, email) VALUES (?, ?)", (name, email))
        self.conn.commit()
        return cur.lastrowid

    def update_employee(self, emp_id: int, name: str, email: str):
        self.conn.execute("UPDATE employees SET name=?, email=? WHERE id=?", (name, email, emp_id))
        self.conn.commit()

    def employee(self, emp_id: int):
        return self.conn.execute("SELECT * FROM employees WHERE id=?", (emp_id,)).fetchone()

    def set_employee_tg_code(self, emp_id: int, code: str):
        """Одноразовый код приглашения в Telegram (ссылка вида t.me/бот?start=КОД)."""
        self.conn.execute("UPDATE employees SET tg_code=? WHERE id=?", (code, emp_id))
        self.conn.commit()

    def set_employee_telegram(self, emp_id: int, chat_id: str, name: str = ""):
        """Привязывает сотрудника к чату Telegram; пустой chat_id отвязывает."""
        self.conn.execute("UPDATE employees SET telegram_chat_id=?, tg_name=?, tg_code='' WHERE id=?",
                          (str(chat_id or ""), name or "", emp_id))
        self.conn.commit()

    def employees_waiting_telegram(self):
        """Сотрудники, которым выдан код приглашения, но чат ещё не привязан."""
        return self.conn.execute(
            "SELECT * FROM employees WHERE tg_code<>'' AND telegram_chat_id=''").fetchall()

    def delete_employee(self, emp_id: int):
        self.conn.execute("DELETE FROM employees WHERE id=?", (emp_id,))
        self.conn.commit()

    def certs(self, employee_id=None):
        if employee_id is None:
            cur = self.conn.execute("SELECT * FROM certificates ORDER BY end_date")
        else:
            cur = self.conn.execute(
                "SELECT * FROM certificates WHERE employee_id=? ORDER BY end_date",
                (employee_id,)
            )
        return cur.fetchall()

    def cert(self, cert_id: int):
        return self.conn.execute("SELECT * FROM certificates WHERE id=?", (cert_id,)).fetchone()

    def add_cert(self, employee_id: int, name: str, start_iso: str, end_iso: str,
                 period_months: int = 0, period_text: str = "") -> int:
        cur = self.conn.execute(
            "INSERT INTO certificates(employee_id, name, start_date, end_date, period_months, period_text)"
            " VALUES (?, ?, ?, ?, ?, ?)",
            (employee_id, name, start_iso, end_iso, period_months, period_text)
        )
        self.conn.commit()
        return cur.lastrowid

    def update_cert(self, cert_id: int, name: str, start_iso: str, end_iso: str,
                    period_months: int, period_text: str, notify_days: int):
        old = self.conn.execute("SELECT end_date FROM certificates WHERE id=?", (cert_id,)).fetchone()
        if not old:
            return

        reset = old["end_date"] != end_iso

        if reset:
            self.conn.execute(
                "UPDATE certificates SET name=?, start_date=?, end_date=?, period_months=?, period_text=?,"
                " warn_sent=0, expired_sent=0, tg_warn_sent=0, tg_expired_sent=0, last_popup=''"
                " WHERE id=?",
                (name, start_iso, end_iso, period_months, period_text, cert_id)
            )
        else:
            self.conn.execute(
                "UPDATE certificates SET name=?, start_date=?, end_date=?, period_months=?, period_text=?"
                " WHERE id=?",
                (name, start_iso, end_iso, period_months, period_text, cert_id)
            )
        self.conn.commit()

    def delete_cert(self, cert_id: int):
        self.conn.execute("DELETE FROM certificates WHERE id=?", (cert_id,))
        self.conn.commit()

    def set_flags(self, cert_id: int, **flags):
        cols = ", ".join(f"{k}=?" for k in flags)
        self.conn.execute(
            f"UPDATE certificates SET {cols} WHERE id=?",
            (*flags.values(), cert_id)
        )
        self.conn.commit()

    def log_mail(self, kind: str, key: str, employee: str, subject: str,
                 to_addrs, cc_addrs, status: str, note: str = ""):
        self.conn.execute(
            "INSERT INTO mail_log(ts, kind, key, employee, subject, to_addrs, cc_addrs, status, note)"
            " VALUES (?,?,?,?,?,?,?,?,?)",
            (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), kind, str(key), employee, subject,
             ", ".join(to_addrs or []), ", ".join(cc_addrs or []), status, note)
        )
        # храним только последние 1000 записей
        self.conn.execute(
            "DELETE FROM mail_log WHERE id <= (SELECT MAX(id) FROM mail_log) - 1000"
        )
        self.conn.commit()

    def mail_log_rows(self, limit: int = 300):
        return self.conn.execute(
            "SELECT * FROM mail_log ORDER BY id DESC LIMIT ?", (limit,)
        ).fetchall()

    def last_failed_age_minutes(self, kind: str, key: str):
        """Сколько минут назад была последняя неудачная попытка (None — не было / после неё был успех)."""
        row = self.conn.execute(
            "SELECT ts, status FROM mail_log WHERE kind=? AND key=? ORDER BY id DESC LIMIT 1",
            (kind, str(key))
        ).fetchone()
        if not row or row["status"] != "failed":
            return None
        try:
            ts = datetime.strptime(row["ts"], "%Y-%m-%d %H:%M:%S")
        except ValueError:
            return None
        return (datetime.now() - ts).total_seconds() / 60.0

    def templates(self):
        return self.conn.execute("SELECT * FROM templates ORDER BY name COLLATE NOCASE").fetchall()

    def add_template(self, name: str, months: int):
        self.conn.execute("INSERT INTO templates(name, months) VALUES (?, ?)", (name, months))
        self.conn.commit()

    def delete_template(self, template_id: int):
        self.conn.execute("DELETE FROM templates WHERE id=?", (template_id,))
        self.conn.commit()

    def restore_default_templates(self):
        self.conn.execute("DELETE FROM templates")
        self.conn.commit()
        self._seed_templates()

os.makedirs(BACKUP_DIR, exist_ok=True)


# ---------------------------------------------------------------------------
# Удаление программы без скриптов: отдельная копия exe убирает файлы после выхода основной программы
# ---------------------------------------------------------------------------

def _safe_target(path: str) -> bool:
    """Не даём удалить корень диска и слишком «верхние» папки, даже если файл задания испорчен."""
    import ntpath
    text = str(path).replace("\\", "/")
    if re.match(r"^[A-Za-z]:", text):                 # путь Windows с буквой диска
        norm = ntpath.normpath(text).replace("\\", "/")
    else:
        norm = os.path.abspath(str(path)).replace("\\", "/")
    parts = [x for x in norm.split("/") if x and not re.match(r"^[A-Za-z]:$", x)]
    return len(parts) >= 2


def remove_path_retry(path: str, tries: int = 20, delay: float = 1.0) -> bool:
    """Удаляет файл или папку; пока файл занят (программа ещё закрывается), повторяет попытки."""
    if not _safe_target(path):
        return False
    for i in range(max(1, tries)):
        if not os.path.lexists(path):
            return True
        try:
            if os.path.isdir(path) and not os.path.islink(path):
                shutil.rmtree(path)
            else:
                os.remove(path)
        except OSError:
            pass
        if not os.path.lexists(path):
            return True
        if i + 1 < tries:
            time.sleep(delay)
    return not os.path.lexists(path)


def run_cleanup(job_path: str, tries: int = 30, delay: float = 1.0, first_wait: float = 3.0) -> bool:
    """Выполняет задание на удаление: {"remove": [пути], "remove_if_empty": [папки], "self_exe": "копия"}."""
    with open(job_path, encoding="utf-8") as f:
        job = json.load(f)
    time.sleep(first_wait)
    ok = True
    for p in job.get("remove", []):
        ok = remove_path_retry(str(p), tries, delay) and ok
    for d in job.get("remove_if_empty", []):
        try:
            if _safe_target(str(d)) and os.path.isdir(d) and not os.listdir(d):
                os.rmdir(d)
        except OSError:
            pass
    try:
        os.remove(job_path)
    except OSError:
        pass
    me = job.get("self_exe")
    if me and sys.platform == "win32":
        try:   # свою копию в TEMP удалит Windows при ближайшей перезагрузке
            import ctypes
            ctypes.windll.kernel32.MoveFileExW(str(me), None, 0x4)
        except Exception:
            pass
    return ok


# ---------------------------------------------------------------------------
# Масштаб интерфейса
# ---------------------------------------------------------------------------

UI_SCALE_CHOICES = (("1.0", "100% (по умолчанию)"), ("auto", "Авто (по размеру экрана)"), ("1.25", "125%"), ("1.5", "150%"),
                    ("1.75", "175%"), ("2.0", "200%"))


def auto_ui_scale(native_width_px: float, width_mm: float, dpr: float) -> float:
    """Дополнительный масштаб, если Windows показывает интерфейс мельче, чем нужно для размера экрана.

    Плотность экрана считаем по физическому размеру: большой 4K-монитор на 100% даёт ~140 ppi вместо
    привычных ~96, и интерфейс выглядит мелким. Если же Windows уже включил 125-150%, добавка не нужна."""
    try:
        if width_mm <= 0 or native_width_px <= 0 or dpr <= 0:
            return 1.0
        ppi = native_width_px / (width_mm / 25.4)
        if not 70 <= ppi <= 400:                 # EDID врёт (проекторы, переходники): не доверяем
            return 1.0
        ratio = ppi / (96.0 * dpr)
        if ratio < 1.2:
            return 1.0
        return max(1.0, min(1.5, round(ratio * 4) / 4))      # осторожно: не больше 150%
    except (TypeError, ValueError, ZeroDivisionError):
        return 1.0


def resolve_ui_scale(setting, auto_value: float = 1.0) -> float:
    """'auto' -> auto_value, число или строка с числом -> оно же (в пределах 0.75..2.5), мусор -> 1.0."""
    if str(setting).strip().lower() in ("", "auto"):
        return max(1.0, float(auto_value))
    try:
        v = float(str(setting).replace(",", "."))
    except ValueError:
        return 1.0
    return max(0.75, min(2.5, v))
