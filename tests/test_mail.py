# -*- coding: utf-8 -*-
import smtplib
import socket
import ssl
import unittest
from unittest import mock

import _env
from _env import iso_in, new_db
import ct_core as core
import ct_mail as mail
import ct_telegram as tg

CFG = dict(core.DEFAULT_CONFIG, smtp_host="smtp.x.ru", from_addr="robot@x.ru", smtp_user="robot@x.ru",
           report_recipient="boss@x.ru", notify_days=30, auto_backup_enabled=False)


def make(db, name="Иванов", email="iv@x.ru", end=5, chat=""):
    eid = db.add_employee(name, email)
    if chat:
        db.set_employee_telegram(eid, chat, "ТГ")
    cid = db.add_cert(eid, "ПТМ", iso_in(-100), iso_in(end), 0, "")
    return eid, cid


class JobBuilding(unittest.TestCase):
    def kinds(self, db, cfg=CFG, force=False):
        return sorted((j["kind"], j.get("channel", "mail")) for j in mail.build_mail_jobs(db, cfg, force))

    def test_warn_boundaries(self):
        for end, expected in ((31, []), (30, [("warn", "mail")]), (0, [("warn", "mail")]),
                              (-1, [("expired", "mail")])):
            db = new_db()
            make(db, end=end)
            self.assertEqual(self.kinds(db), expected, f"end={end}")

    def test_warn_is_sent_once(self):
        db = new_db()
        _, cid = make(db, end=10)
        jobs = mail.build_mail_jobs(db, CFG)
        self.assertEqual(len(jobs), 1)
        res = [{"job": jobs[0], "status": "sent", "note": "", "refused": {}}]
        mail.apply_mail_results(db, dict(CFG), res)
        self.assertEqual(mail.build_mail_jobs(db, CFG), [])
        self.assertEqual(db.cert(cid)["warn_sent"], 1)

    def test_failed_send_is_retried_after_throttle(self):
        db = new_db()
        _, cid = make(db, end=10)
        job = mail.build_mail_jobs(db, CFG)[0]
        mail.apply_mail_results(db, dict(CFG), [{"job": job, "status": "failed", "note": "нет сети", "refused": {}}])
        self.assertEqual(db.cert(cid)["warn_sent"], 0)                  # отметки нет
        self.assertEqual(mail.build_mail_jobs(db, CFG), [])             # пауза после неудачи
        self.assertEqual(len(mail.build_mail_jobs(db, CFG, force=True)), 1)   # ручная проверка игнорирует паузу

    def test_late_start_still_sends_warning(self):
        """ПК был выключен: осталось уже 12 дней, а предупреждение за 30 ещё не уходило - уходит сейчас."""
        db = new_db()
        make(db, end=12)
        self.assertEqual(self.kinds(db), [("warn", "mail")])

    def test_expired_after_warn(self):
        db = new_db()
        eid, cid = make(db, end=-2)
        db.set_flags(cid, warn_sent=1)
        self.assertEqual(self.kinds(db), [("expired", "mail")])
        db.set_flags(cid, expired_sent=1)
        self.assertEqual(self.kinds(db), [])

    def test_recipients_and_cc(self):
        db = new_db()
        make(db, email="iv@x.ru, iv2@x.ru", end=3)
        j = mail.build_mail_jobs(db, CFG)[0]
        self.assertEqual(j["to"], ["iv@x.ru", "iv2@x.ru"])
        self.assertEqual(j["cc"], ["boss@x.ru"])

    def test_no_employee_email_goes_to_managers(self):
        db = new_db()
        make(db, email="", end=3)
        j = mail.build_mail_jobs(db, CFG)[0]
        self.assertEqual((j["to"], j["cc"]), (["boss@x.ru"], []))

    def test_no_addresses_at_all_is_logged_not_sent(self):
        db = new_db()
        make(db, email="", end=3)
        self.assertEqual(mail.build_mail_jobs(db, dict(CFG, report_recipient="")), [])
        self.assertEqual(db.mail_log_rows()[0]["status"], "failed")

    def test_autobackup_once_per_interval(self):
        db = new_db()
        make(db, end=500)
        cfg = dict(CFG, auto_backup_enabled=True, auto_backup_days=30)
        jobs = mail.build_mail_jobs(db, cfg)
        self.assertEqual([j["kind"] for j in jobs], ["backup"])
        self.assertEqual(jobs[0]["to"], ["iv@x.ru"])                    # только сотруднику, не руководителям
        mail.apply_mail_results(db, cfg, [{"job": jobs[0], "status": "sent", "note": "", "refused": {}}])
        self.assertEqual(mail.build_mail_jobs(db, cfg), [])


class TelegramJobs(unittest.TestCase):
    CFGT = dict(CFG, telegram_token="1:TOKEN")

    def test_telegram_job_independent_of_mail_flags(self):
        db = new_db()
        _, cid = make(db, end=10, chat="555")
        db.set_flags(cid, warn_sent=1)                                  # письмо уже ушло
        jobs = mail.build_mail_jobs(db, self.CFGT)
        self.assertEqual([(j["kind"], j["channel"]) for j in jobs], [("tg_warn", "telegram")])
        self.assertEqual(jobs[0]["chat_id"], "555")
        self.assertIn("ПТМ", jobs[0]["body"])

    def test_no_job_without_token_or_chat(self):
        db = new_db()
        make(db, end=10, chat="555")
        self.assertEqual([j["kind"] for j in mail.build_mail_jobs(db, CFG)], ["warn"])
        db2 = new_db()
        make(db2, end=10)
        self.assertEqual([j["kind"] for j in mail.build_mail_jobs(db2, self.CFGT)], ["warn"])

    def test_works_without_employee_email(self):
        db = new_db()
        make(db, email="", end=-1, chat="555")
        cfg = dict(self.CFGT, report_recipient="")
        self.assertEqual([j["kind"] for j in mail.build_mail_jobs(db, cfg)], ["tg_expired"])

    def test_flags_after_send(self):
        db = new_db()
        _, cid = make(db, end=10, chat="555")
        jobs = mail.build_mail_jobs(db, self.CFGT)
        results = [{"job": j, "status": "sent", "note": "", "refused": {}} for j in jobs]
        mail.apply_mail_results(db, dict(self.CFGT), results)
        c = db.cert(cid)
        self.assertEqual((c["warn_sent"], c["tg_warn_sent"]), (1, 1))
        self.assertEqual(mail.build_mail_jobs(db, self.CFGT), [])

    def test_execute_uses_each_channel(self):
        db = new_db()
        make(db, end=10, chat="555")
        jobs = mail.build_mail_jobs(db, self.CFGT)
        with mock.patch.object(mail, "send_email", return_value={}) as se, \
                mock.patch.object(tg, "send_message") as sm:
            res = mail.execute_mail_jobs(self.CFGT, jobs)
        self.assertEqual(sorted(r["status"] for r in res), ["sent", "sent"])
        self.assertEqual(se.call_count, 1)
        sm.assert_called_once()

    def test_telegram_fatal_error_skips_other_telegram_but_not_mail(self):
        db = new_db()
        make(db, "А", "a@x.ru", 10, chat="1")
        make(db, "Б", "b@x.ru", 10, chat="2")
        jobs = mail.build_mail_jobs(db, self.CFGT)
        with mock.patch.object(mail, "send_email", return_value={}), \
                mock.patch.object(tg, "send_message", side_effect=tg.TelegramError("net", 0)):
            res = mail.execute_mail_jobs(self.CFGT, jobs)
        by = {}
        for r in res:
            by.setdefault(r["job"].get("channel", "mail"), []).append(r["status"])
        self.assertEqual(by["mail"], ["sent", "sent"])
        self.assertEqual(sorted(by["telegram"]), ["failed", "skipped"])

    def test_pending_count_includes_telegram(self):
        db = new_db()
        _, cid = make(db, end=10, chat="555")
        db.set_flags(cid, warn_sent=1)
        self.assertEqual(mail.pending_alert_count(db, CFG), 0)
        self.assertEqual(mail.pending_alert_count(db, self.CFGT), 1)


class MailErrors(unittest.TestCase):
    def test_explanations(self):
        cases = [
            (smtplib.SMTPAuthenticationError(535, b"bad"), "пароль приложения"),
            (smtplib.SMTPRecipientsRefused({"x@y.ru": (550, b"no")}), "x@y.ru"),
            (socket.gaierror(), "интернет"),
            (socket.timeout(), "не отвечает"),
            (ssl.SSLError(), "защищённое соединение"),
            (smtplib.SMTPServerDisconnected(), "разорвал"),
        ]
        for exc, word in cases:
            self.assertIn(word, mail.explain_mail_error(exc), repr(exc))

    def test_providers(self):
        self.assertEqual(mail.detect_provider("a@Yandex.ru")["host"], "smtp.yandex.ru")
        self.assertEqual(mail.detect_provider("a@inbox.ru")["host"], "smtp.mail.ru")
        self.assertEqual(mail.detect_provider("a@gmail.com")["port"], 465)
        self.assertIsNone(mail.detect_provider("a@company.ru"))
        self.assertIsNone(mail.detect_provider(""))

    def test_email_check(self):
        for ok in ("a@b.ru", "ivanov.i@mail.company.ru"):
            self.assertTrue(mail.looks_like_email(ok), ok)
        for bad in ("", "a@b", "a b@c.ru", "@b.ru", "a@b.ru,c@d.ru"):
            self.assertFalse(mail.looks_like_email(bad), bad)


if __name__ == "__main__":
    unittest.main()
