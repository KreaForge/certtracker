# -*- coding: utf-8 -*-
import json
import os
import sqlite3
import unittest
from datetime import date

import _env
from _env import iso_in, new_db
import ct_core as core


class DatesAndStatus(unittest.TestCase):
    def test_days_left(self):
        self.assertEqual(core.days_left(iso_in(0)), 0)
        self.assertEqual(core.days_left(iso_in(10)), 10)
        self.assertEqual(core.days_left(iso_in(-3)), -3)

    def test_status_boundaries(self):
        self.assertEqual(core.status_of(iso_in(31), 30), "ok")
        self.assertEqual(core.status_of(iso_in(30), 30), "warn")
        self.assertEqual(core.status_of(iso_in(0), 30), "warn")
        self.assertEqual(core.status_of(iso_in(-1), 30), "expired")

    def test_add_months_clamps_day(self):
        self.assertEqual(core.add_months_py(date(2026, 1, 31), 1), date(2026, 2, 28))
        self.assertEqual(core.add_months_py(date(2024, 1, 31), 1), date(2024, 2, 29))
        self.assertEqual(core.add_months_py(date(2026, 6, 15), 12), date(2027, 6, 15))

    def test_split_emails(self):
        self.assertEqual(core.split_emails("a@x.ru, b@y.ru; c@z.ru"), ["a@x.ru", "b@y.ru", "c@z.ru"])
        self.assertEqual(core.split_emails(""), [])

    def test_iso_to_display(self):
        self.assertEqual(core.iso_to_display("2026-04-09"), "09.04.2026")


class DatabaseTests(unittest.TestCase):
    def test_employee_and_cert_crud(self):
        db = new_db()
        eid = db.add_employee("Иванов И.И.", "ivanov@x.ru")
        cid = db.add_cert(eid, "ПТМ", iso_in(-100), iso_in(100), 0, "")
        self.assertEqual(len(db.certs(eid)), 1)
        db.update_employee(eid, "Иванов Иван", "i@x.ru")
        self.assertEqual(db.employee(eid)["email"], "i@x.ru")
        db.delete_cert(cid)
        self.assertEqual(db.certs(eid), [])
        db.delete_employee(eid)
        self.assertEqual(db.employees(), [])

    def test_flags_reset_when_end_date_changes(self):
        db = new_db()
        eid = db.add_employee("А", "a@x.ru")
        cid = db.add_cert(eid, "Д", iso_in(-10), iso_in(5), 0, "")
        db.set_flags(cid, warn_sent=1, expired_sent=1, tg_warn_sent=1, tg_expired_sent=1)
        db.update_cert(cid, "Д", iso_in(-10), iso_in(5), 0, "", 30)          # дата не менялась
        c = db.cert(cid)
        self.assertEqual((c["warn_sent"], c["tg_warn_sent"]), (1, 1))
        db.update_cert(cid, "Д", iso_in(-10), iso_in(400), 0, "", 30)        # продлили
        c = db.cert(cid)
        self.assertEqual((c["warn_sent"], c["expired_sent"], c["tg_warn_sent"], c["tg_expired_sent"]),
                         (0, 0, 0, 0))

    def test_migration_of_old_database(self):
        path = os.path.join(_env.DATA, "old.db")
        con = sqlite3.connect(path)
        con.executescript("""
            CREATE TABLE employees (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL DEFAULT '', email TEXT DEFAULT '');
            CREATE TABLE certificates (id INTEGER PRIMARY KEY AUTOINCREMENT, employee_id INTEGER NOT NULL,
                name TEXT NOT NULL, start_date TEXT NOT NULL, end_date TEXT NOT NULL,
                warn_sent INTEGER DEFAULT 0, expired_sent INTEGER DEFAULT 0, last_popup TEXT DEFAULT '');
            INSERT INTO employees(name, email) VALUES ('Старый', 'old@x.ru');
            INSERT INTO certificates(employee_id, name, start_date, end_date) VALUES (1, 'Удост', '2020-01-01', '2030-01-01');
        """)
        con.commit()
        con.close()
        db = core.Database(path)
        self.assertEqual(db.employees()[0]["name"], "Старый")
        c = db.certs()[0]
        for col in ("period_months", "tg_warn_sent", "tg_expired_sent"):
            self.assertIn(col, c.keys())
        self.assertIn("telegram_chat_id", db.employees()[0].keys())

    def test_telegram_binding(self):
        db = new_db()
        eid = db.add_employee("Т", "t@x.ru")
        self.assertEqual(db.employees_waiting_telegram(), [])
        db.set_employee_tg_code(eid, "abc123")
        self.assertEqual([e["id"] for e in db.employees_waiting_telegram()], [eid])
        db.set_employee_telegram(eid, "777", "Тестов (@t)")
        e = db.employee(eid)
        self.assertEqual((e["telegram_chat_id"], e["tg_name"], e["tg_code"]), ("777", "Тестов (@t)", ""))
        self.assertEqual(db.employees_waiting_telegram(), [])
        db.set_employee_telegram(eid, "", "")
        self.assertEqual(db.employee(eid)["telegram_chat_id"], "")

    def test_mail_log_keeps_last_failure_age(self):
        db = new_db()
        self.assertIsNone(db.last_failed_age_minutes("warn", 1))
        db.log_mail("warn", 1, "А", "s", ["a@x.ru"], [], "failed", "нет сети")
        self.assertLess(db.last_failed_age_minutes("warn", 1), 1)
        db.log_mail("warn", 1, "А", "s", ["a@x.ru"], [], "sent", "")
        self.assertIsNone(db.last_failed_age_minutes("warn", 1))


class SharedSettings(unittest.TestCase):
    def test_roundtrip_excludes_private_fields(self):
        path = os.path.join(_env.DATA, "shared.json")
        cfg = dict(core.DEFAULT_CONFIG, smtp_host="smtp.x.ru", smtp_password="SECRET", smtp_user="me@x.ru",
                   from_addr="me@x.ru", telegram_token="1:AAA", report_recipient="boss@x.ru", notify_days=45)
        core.export_shared_settings(cfg, path)
        raw = open(path, encoding="utf-8").read()
        self.assertNotIn("SECRET", raw)
        self.assertNotIn("me@x.ru", raw)
        target = dict(core.DEFAULT_CONFIG)
        applied = core.import_shared_settings(path, target)
        self.assertIn("smtp_host", applied)
        self.assertEqual((target["smtp_host"], target["notify_days"], target["telegram_token"]),
                         ("smtp.x.ru", 45, "1:AAA"))
        self.assertEqual(target["smtp_password"], "")

    def test_rejects_foreign_file_and_bad_types(self):
        path = os.path.join(_env.DATA, "bad.json")
        with open(path, "w", encoding="utf-8") as f:
            json.dump({"hello": 1}, f)
        with self.assertRaises(ValueError):
            core.import_shared_settings(path, {})
        with open(path, "w", encoding="utf-8") as f:
            json.dump({"kind": "shared-settings", "settings": {"smtp_port": "465", "notify_days": True,
                                                               "evil_key": "x", "smtp_host": " h "}}, f)
        cfg = {}
        applied = core.import_shared_settings(path, cfg)
        self.assertEqual(applied, ["smtp_host"])          # строка вместо числа, bool вместо int, чужой ключ - отброшены
        self.assertEqual(cfg, {"smtp_host": "h"})


class Edition(unittest.TestCase):
    def test_update_repo_depends_on_edition(self):
        self.assertEqual(core.UPDATE_REPO_MODERN, "KreaForge/certtracker")
        self.assertEqual(core.UPDATE_REPO_LEGACY, "KreaForge/certtracker.7")
        self.assertIn(core.DEFAULT_UPDATE_REPO, (core.UPDATE_REPO_MODERN, core.UPDATE_REPO_LEGACY))


if __name__ == "__main__":
    unittest.main()
