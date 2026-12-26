# -*- coding: utf-8 -*-
"""Отправка писем, тексты уведомлений, очередь рассылки с контролем доставки. Без интерфейса."""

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

from ct_core import *                                    # noqa: F401,F403
from ct_reports import make_backup, build_report_files             # noqa: F401
import ct_telegram as tg

def _mime_parts(path: str):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        return "text", "csv"
    if ext == ".txt":
        return "text", "plain"
    if ext == ".xlsx":
        return "application", "vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    return "application", "octet-stream"


def send_email(cfg: dict, to_addr, subject: str, body: str,
               attachments=None, cc=None, html=None) -> dict:
    """Отправляет письмо. Возвращает {адрес: ошибка} для адресов, отклонённых сервером."""
    to_list = to_addr if isinstance(to_addr, (list, tuple)) else split_emails(to_addr)
    cc_list = cc if isinstance(cc, (list, tuple)) else split_emails(cc or "")
    recipients = list(to_list) + list(cc_list)

    if not cfg.get("smtp_host") or not cfg.get("from_addr"):
        raise RuntimeError("SMTP не настроен (откройте «Настройки»).")
    if not recipients:
        raise RuntimeError("Не указан адрес получателя.")

    msg = EmailMessage()
    msg["From"] = cfg["from_addr"]
    if to_list:
        msg["To"] = ", ".join(to_list)
    if cc_list:
        msg["Cc"] = ", ".join(cc_list)
    msg["Subject"] = subject
    msg["Date"] = formatdate(localtime=True)
    msg.set_content(body)
    if html:
        msg.add_alternative(html, subtype="html")

    for path in attachments or []:
        if not path or not os.path.exists(path):
            continue
        maintype, subtype = _mime_parts(path)
        with open(path, "rb") as f:
            msg.add_attachment(
                f.read(),
                maintype=maintype,
                subtype=subtype,
                filename=os.path.basename(path)
            )

    host = cfg["smtp_host"]
    port = int(cfg.get("smtp_port") or 465)
    user = cfg.get("smtp_user", "")
    pwd = cfg.get("smtp_password", "")

    def _deliver(s) -> dict:
        s.ehlo_or_helo_if_needed()
        mail_opts, rcpt_opts = [], []
        if s.has_extn("dsn"):
            # просим сервер прислать уведомление о доставке/ошибке доставки
            mail_opts, rcpt_opts = ["RET=HDRS"], ["NOTIFY=SUCCESS,FAILURE,DELAY"]
        if user:
            s.login(user, pwd)
        return s.send_message(msg, from_addr=cfg["from_addr"], to_addrs=recipients,
                              mail_options=mail_opts, rcpt_options=rcpt_opts) or {}

    if cfg.get("use_ssl", True):
        with smtplib.SMTP_SSL(host, port, timeout=25) as s:
            return _deliver(s)
    with smtplib.SMTP(host, port, timeout=25) as s:
        s.ehlo()
        s.starttls()
        s.ehlo()
        return _deliver(s)


def mail_warn_body(emp_name: str, cert_name: str, end_iso: str, d: int) -> str:
    return (
        f"Здравствуйте, {emp_name}!\n\n"
        f"Напоминаем: у удостоверения «{cert_name}» истекает срок действия.\n"
        f"Дата окончания: {iso_to_display(end_iso)} (осталось {d} дн.).\n\n"
        "Пожалуйста, подготовьтесь к замене/продлению удостоверения заранее, "
        "чтобы не было перерыва в допуске к работе.\n\n"
        "— Система учёта удостоверений"
    )


def mail_expired_body(emp_name: str, cert_name: str, end_iso: str, d: int) -> str:
    return (
        f"Здравствуйте, {emp_name}!\n\n"
        f"СРОК ДЕЙСТВИЯ ИСТЁК: удостоверение «{cert_name}» просрочено.\n"
        f"Дата окончания: {iso_to_display(end_iso)} (просрочено на {-d} дн.).\n\n"
        "Работа с просроченным удостоверением невозможна — необходимо срочно оформить новое.\n\n"
        "— Система учёта удостоверений"
    )


def collect_notifications(db: Database, cfg: dict):
    """Экранные уведомления (раз в день на удостоверение). Письма отправляет контролируемая очередь."""
    notify_days = int(cfg.get("notify_days") or DEFAULT_NOTIFY_DAYS)
    today_s = to_iso(date.today())
    popup_items = []

    for emp in db.employees():
        for c in db.certs(emp["id"]):
            d = days_left(c["end_date"])
            st = "expired" if d < 0 else ("warn" if d <= notify_days else "ok")
            if st in ("warn", "expired") and c["last_popup"] != today_s:
                if d < 0:
                    line = f"{emp['name']} — «{c['name']}»: ПРОСРОЧЕНО на {-d} дн."
                elif d == 0:
                    line = f"{emp['name']} — «{c['name']}»: истекает СЕГОДНЯ"
                else:
                    line = f"{emp['name']} — «{c['name']}»: осталось {d} дн."
                popup_items.append((st, line, {
                    "id": c["id"], "emp": emp["name"], "cert": c["name"],
                    "days": d, "end": c["end_date"],
                }))
                db.set_flags(c["id"], last_popup=today_s)

    return popup_items, []


MAIL_RETRY_MINUTES = 30


KIND_TITLES = {"warn": "Предупреждение", "expired": "Просрочено", "backup": "Бэкап",
               "tg_warn": "Telegram: предупреждение", "tg_expired": "Telegram: просрочено"}


def alert_texts(kind: str, emp_name: str, cert_name: str, end_iso: str, d: int):
    end = iso_to_display(end_iso)
    if kind == "expired":
        subject = f"ПРОСРОЧЕНО удостоверение: {cert_name} — {emp_name}"
        head = "СРОК ДЕЙСТВИЯ УДОСТОВЕРЕНИЯ ИСТЁК"
        left = f"просрочено на {-d} дн."
        tail = ("Работа с просроченным удостоверением невозможна — необходимо срочно "
                "оформить новое.")
        color, bg = "#C62828", "#FDE3E3"
    else:
        subject = f"Истекает срок удостоверения: {cert_name} — {emp_name}"
        head = "СКОРО ИСТЕКАЕТ СРОК ДЕЙСТВИЯ УДОСТОВЕРЕНИЯ"
        left = "истекает сегодня" if d == 0 else f"осталось {d} дн."
        tail = ("Пожалуйста, заранее подготовьте замену или продление удостоверения, "
                "чтобы не было перерыва в допуске к работе. Это однократное предупреждение.")
        color, bg = "#8A5800", "#FFF1D6"
    text = (
        f"Здравствуйте!\n\n{head}\n\n"
        f"Сотрудник: {emp_name}\n"
        f"Удостоверение: «{cert_name}»\n"
        f"Дата окончания: {end} ({left})\n\n"
        f"{tail}\n\n— Система учёта удостоверений, {COMPANY_NAME}"
    )
    e = html_lib.escape
    html = (
        '<div style="font-family:Segoe UI,Arial,sans-serif;background:#F3F5F9;padding:20px;">'
        '<table role="presentation" width="560" align="center" cellpadding="0" cellspacing="0" '
        'style="background:#FFFFFF;border-radius:14px;border:1px solid #E4E7EF;">'
        f'<tr><td style="padding:20px 24px;background:{bg};border-radius:14px 14px 0 0;'
        f'color:{color};font-weight:700;font-size:15px;">{e(head)}</td></tr>'
        '<tr><td style="padding:20px 24px;color:#1F2A44;font-size:14px;line-height:1.6;">'
        f'<div style="color:#8A93AB;font-size:12px;">Сотрудник</div><div style="font-weight:600;">{e(emp_name)}</div>'
        f'<div style="color:#8A93AB;font-size:12px;margin-top:10px;">Удостоверение</div>'
        f'<div style="font-weight:600;">«{e(cert_name)}»</div>'
        f'<div style="color:#8A93AB;font-size:12px;margin-top:10px;">Действует до</div>'
        f'<div style="font-weight:700;color:{color};">{e(end)} — {e(left)}</div>'
        f'<p style="margin:16px 0 0;">{e(tail)}</p></td></tr>'
        f'<tr><td style="padding:12px 24px;color:#8A93AB;font-size:12px;border-top:1px solid #EEF0F5;">'
        f'Система учёта удостоверений · {e(COMPANY_NAME)}</td></tr></table></div>'
    )
    return subject, text, html


def restore_instruction_text() -> str:
    return (
        "КАК ВОССТАНОВИТЬ БАЗУ ИЗ ЭТОГО БЭКАПА\n"
        "1. Сохраните вложенный файл backup_….db на компьютер (например, на Рабочий стол).\n"
        "2. Откройте программу «Учёт служебных удостоверений» (значок в трее или ярлык).\n"
        "3. Нажмите «Настройки» → вкладка «Данные» → кнопка «Восстановить».\n"
        "4. Выберите сохранённый файл .db и подтвердите замену базы.\n"
        "5. Готово: сотрудники и удостоверения вернутся к состоянию на дату письма.\n\n"
        "Важно: при восстановлении текущая база заменяется данными из файла. "
        "Если программа ставится на новый компьютер — сначала установите её, "
        "затем выполните шаги выше. Настройки почты хранятся отдельно и в бэкап не входят."
    )


def backup_mail_texts():
    stamp = datetime.now().strftime("%d.%m.%Y %H:%M")
    subject = f"Бэкап базы удостоверений от {stamp}"
    instr = restore_instruction_text()
    text = (
        "Здравствуйте!\n\nВо вложении резервная копия базы программы учёта "
        f"служебных удостоверений ({COMPANY_NAME}) на {stamp}.\n"
        "Храните это письмо: с его помощью можно восстановить данные.\n\n"
        f"{instr}\n\n— Система учёта удостоверений"
    )
    e = html_lib.escape
    steps = [l for l in instr.split("\n") if l[:2] in ("1.", "2.", "3.", "4.", "5.")]
    items = "".join(f'<li style="margin:4px 0;">{e(l[3:])}</li>' for l in steps)
    note = e(instr.split("\n\n")[-1])
    html = (
        '<div style="font-family:Segoe UI,Arial,sans-serif;background:#F3F5F9;padding:20px;">'
        '<table role="presentation" width="580" align="center" cellpadding="0" cellspacing="0" '
        'style="background:#FFFFFF;border-radius:14px;border:1px solid #E4E7EF;">'
        '<tr><td style="padding:20px 24px;background:#EEF1FF;border-radius:14px 14px 0 0;'
        f'color:#3B55D9;font-weight:700;font-size:15px;">Резервная копия базы · {e(stamp)}</td></tr>'
        '<tr><td style="padding:20px 24px;color:#1F2A44;font-size:14px;line-height:1.6;">'
        f'<p style="margin:0 0 12px;">Во вложении резервная копия базы программы учёта служебных '
        f'удостоверений ({e(COMPANY_NAME)}). Храните это письмо: с его помощью можно восстановить данные.</p>'
        '<div style="font-weight:700;margin:14px 0 6px;">Как восстановить базу</div>'
        f'<ol style="margin:0;padding-left:20px;">{items}</ol>'
        f'<p style="margin:14px 0 0;color:#5A6482;font-size:13px;">{note}</p></td></tr>'
        '</table></div>'
    )
    return subject, text, html


def _snapshot_backup(db: Database, name: str = "") -> str:
    """Бэкап в папку backups; для автобэкапа имя фиксировано на день, чтобы повторы не плодили файлы."""
    if not name:
        return make_backup(db)
    dest = os.path.join(BACKUP_DIR, name)
    dest_conn = sqlite3.connect(dest)
    try:
        db.conn.backup(dest_conn)
    finally:
        dest_conn.close()
    return dest


def pick_backup_recipient(db: Database, cfg: dict):
    """Кому уходит автобэкап: выбранный сотрудник, иначе сотрудник с e-mail отправителя, иначе первый с e-mail."""
    emps = [e for e in db.employees() if split_emails(e["email"] or "")]
    wanted = int(cfg.get("auto_backup_employee_id") or 0)
    for e in emps:
        if e["id"] == wanted:
            return e
    sender = (cfg.get("from_addr") or "").strip().lower()
    if sender:
        for e in emps:
            if sender in [x.lower() for x in split_emails(e["email"])]:
                return e
    return emps[0] if emps else None


def build_mail_jobs(db: Database, cfg: dict, force: bool = False):
    """Список писем, которые сейчас нужно отправить (ещё не отправленные и не ожидающие повтора)."""
    jobs = []
    notify_days = int(cfg.get("notify_days") or DEFAULT_NOTIFY_DAYS)
    mgmt = split_emails(cfg.get("report_recipient") or "")

    def throttled(kind, key, minutes=MAIL_RETRY_MINUTES):
        if force:
            return False
        age = db.last_failed_age_minutes(kind, key)
        return age is not None and age < minutes

    tg_token = (cfg.get("telegram_token") or "").strip()
    for emp in db.employees():
        emp_mail = split_emails(emp["email"] or "")
        for c in db.certs(emp["id"]):
            d = days_left(c["end_date"])
            want = "expired" if d < 0 else ("warn" if d <= notify_days else None)
            if not want:
                continue

            # Telegram сотруднику (независимо от писем: свой контроль отправки и повтора)
            if (tg_token and (emp["telegram_chat_id"] or "")
                    and not c["tg_expired_sent" if want == "expired" else "tg_warn_sent"]
                    and not throttled("tg_" + want, c["id"])):
                jobs.append({"channel": "telegram", "kind": "tg_" + want, "key": c["id"],
                             "employee": emp["name"], "chat_id": emp["telegram_chat_id"],
                             "subject": f"Telegram: {c['name']}", "to": ["telegram:" + str(emp["telegram_chat_id"])],
                             "cc": [], "attachments": [], "html": None,
                             "body": tg.alert_text(want, emp["name"], c["name"],
                                                   iso_to_display(c["end_date"]), d)})

            kind = want if not c["expired_sent" if want == "expired" else "warn_sent"] else None
            if not kind:
                continue
            subject, text, html = alert_texts(kind, emp["name"], c["name"], c["end_date"], d)
            to = emp_mail or mgmt
            cc = [m for m in mgmt if m.lower() not in [t.lower() for t in to]] if emp_mail else []
            if not to:
                # адресов нет вообще: пишем в журнал не чаще раза в сутки
                if not throttled(kind, c["id"], 24 * 60):
                    db.log_mail(kind, c["id"], emp["name"], subject, [], [], "failed",
                                "Не указан e-mail сотрудника и руководителей — письмо некому отправить")
                continue
            if throttled(kind, c["id"]):
                continue
            jobs.append({"kind": kind, "key": c["id"], "employee": emp["name"], "subject": subject,
                         "body": text, "html": html, "to": to, "cc": cc, "attachments": []})

    # автобэкап раз в N дней
    if cfg.get("auto_backup_enabled", True):
        interval = max(1, int(cfg.get("auto_backup_days") or 30))
        last = cfg.get("auto_backup_last") or ""
        due = True
        if last:
            try:
                due = (date.today() - date.fromisoformat(last)).days >= interval
            except ValueError:
                due = True
        rec = pick_backup_recipient(db, cfg)
        if due and rec is not None and db.certs() and not throttled("backup", "auto"):
            try:
                path = _snapshot_backup(db, f"autobackup_{date.today():%Y%m%d}.db")
                subject, text, html = backup_mail_texts()
                jobs.append({"kind": "backup", "key": "auto", "employee": rec["name"], "subject": subject,
                             "body": text, "html": html, "to": split_emails(rec["email"]), "cc": [],
                             "attachments": [path]})
            except Exception as e:
                log_error(f"Автобэкап: не удалось создать копию: {e}")
    return jobs


def _is_fatal_mail_error(exc: Exception) -> bool:
    """Ошибки, при которых бессмысленно пробовать остальные письма (нет сети, неверный пароль…)."""
    if isinstance(exc, (smtplib.SMTPRecipientsRefused, smtplib.SMTPDataError)):
        return False
    return isinstance(exc, (smtplib.SMTPAuthenticationError, smtplib.SMTPConnectError,
                            smtplib.SMTPServerDisconnected, smtplib.SMTPHeloError,
                            smtplib.SMTPNotSupportedError, socket.timeout, TimeoutError,
                            ConnectionError, socket.gaierror, OSError, RuntimeError))


# Настройки популярных почтовых служб: подставляются автоматически по адресу отправителя.
PROVIDERS = [
    {"name": "Яндекс Почта", "domains": ["yandex.ru", "ya.ru", "yandex.com", "yandex.by", "yandex.kz",
                                        "yandex.ua"],
     "host": "smtp.yandex.ru", "port": 465, "ssl": True,
     "help": "Нужен «пароль приложения»: id.yandex.ru → Безопасность → Пароли приложений → "
             "Почта. Обычный пароль не подойдёт.",
     "url": "https://id.yandex.ru/security/app-passwords"},
    {"name": "Mail.ru", "domains": ["mail.ru", "inbox.ru", "list.ru", "bk.ru"],
     "host": "smtp.mail.ru", "port": 465, "ssl": True,
     "help": "Нужен «пароль для внешнего приложения»: аккаунт Mail.ru → Безопасность → "
             "Пароли для внешних приложений. Обычный пароль не подойдёт.",
     "url": "https://account.mail.ru/user/2-step-auth/passwords"},
    {"name": "Gmail", "domains": ["gmail.com", "googlemail.com"],
     "host": "smtp.gmail.com", "port": 465, "ssl": True,
     "help": "Нужен «пароль приложения»: аккаунт Google → Безопасность → двухэтапная аутентификация → "
             "Пароли приложений.",
     "url": "https://myaccount.google.com/apppasswords"},
    {"name": "Rambler", "domains": ["rambler.ru", "lenta.ru", "autorambler.ru", "myrambler.ru"],
     "host": "smtp.rambler.ru", "port": 465, "ssl": True,
     "help": "Используйте пароль от почты; в настройках Rambler должен быть включён доступ по SMTP.",
     "url": ""},
    {"name": "Outlook / Hotmail", "domains": ["outlook.com", "hotmail.com", "live.com", "outlook.ru"],
     "host": "smtp-mail.outlook.com", "port": 587, "ssl": False,
     "help": "Нужен пароль приложения, если включена двухэтапная проверка.",
     "url": "https://account.live.com/proofs/AppPassword"},
]


def detect_provider(email: str):
    """Настройки почтовой службы по адресу (или None, если служба неизвестна)."""
    dom = (email or "").strip().lower().rpartition("@")[2]
    for p in PROVIDERS:
        if dom in p["domains"]:
            return p
    return None


def looks_like_email(value: str) -> bool:
    return bool(re.fullmatch(r"[^@\s,;]+@[^@\s,;]+\.[^@\s,;]{2,}", (value or "").strip()))


def explain_mail_error(exc: Exception) -> str:
    """Понятное объяснение ошибки отправки письма для человека, а не для программиста."""
    import ssl
    raw = ""
    if isinstance(exc, smtplib.SMTPAuthenticationError):
        raw = (exc.smtp_error.decode("utf-8", "ignore") if isinstance(exc.smtp_error, bytes)
               else str(exc.smtp_error)).lower()
        hint = ("Сервер не принял логин или пароль. Для Яндекса, Mail.ru и Gmail нужен специальный "
                "«пароль приложения», а не пароль от входа в почту (подсказка есть в мастере настройки "
                "и в «Настройки → Почта»).")
        if "application-specific" in raw or "app password" in raw or "пароль приложения" in raw:
            hint = "Сервер требует «пароль приложения»: обычный пароль от почты не подходит."
        return hint
    if isinstance(exc, smtplib.SMTPSenderRefused):
        return "Сервер не принял адрес отправителя: он должен совпадать с логином почты"
    if isinstance(exc, smtplib.SMTPRecipientsRefused):
        return "Сервер отклонил адрес получателя: " + ", ".join(exc.recipients.keys())
    if isinstance(exc, smtplib.SMTPDataError) and getattr(exc, "smtp_code", 0) in (550, 552, 554):
        return "Сервер отклонил письмо (возможно, спам-фильтр или превышен размер): " + str(exc.smtp_error)[:120]
    if isinstance(exc, smtplib.SMTPServerDisconnected):
        return "Сервер почты разорвал соединение (проверьте порт и включённый SSL)"
    if isinstance(exc, smtplib.SMTPNotSupportedError):
        return "Сервер не поддерживает выбранный способ защиты соединения (попробуйте порт 465 с SSL)"
    if isinstance(exc, ssl.SSLError):
        return ("Не удалось установить защищённое соединение. Обычно это значит, что порт и галочка «SSL» "
                "не подходят друг другу: порт 465 — с SSL, порт 587 — без SSL")
    if isinstance(exc, socket.gaierror):
        return "Нет доступа к интернету или неверный адрес SMTP-сервера"
    if isinstance(exc, (socket.timeout, TimeoutError)):
        return "Сервер почты не отвечает (нет интернета или порт закрыт сетью предприятия)"
    if isinstance(exc, ConnectionRefusedError):
        return "Сервер почты отклонил подключение (проверьте адрес сервера и порт)"
    if isinstance(exc, PermissionError):
        return "Антивирус или брандмауэр запретил программе выход в сеть"
    if isinstance(exc, OSError) and getattr(exc, "errno", None) in (101, 113, 10051, 10065):
        return "Нет подключения к интернету"
    return str(exc) or exc.__class__.__name__


def execute_mail_jobs(cfg: dict, jobs: list) -> list:
    """Отправка писем. Не трогает базу данных, поэтому безопасно работает в отдельном потоке."""
    results, abort, tg_abort = [], None, None
    for job in jobs:
        if job.get("channel") == "telegram":
            if tg_abort:
                results.append({"job": job, "status": "skipped", "note": tg_abort, "refused": {}})
                continue
            try:
                tg.send_message(cfg.get("telegram_token"), job["chat_id"], job["body"])
                results.append({"job": job, "status": "sent", "note": "", "refused": {}})
            except Exception as e:                              # noqa: BLE001
                note = tg.explain_error(e)
                results.append({"job": job, "status": "failed", "note": note, "refused": {}})
                if tg.is_fatal(e):
                    tg_abort = "Пропущено: " + note
            continue
        if abort:
            results.append({"job": job, "status": "skipped", "note": abort, "refused": {}})
            continue
        try:
            refused = send_email(cfg, job["to"], job["subject"], job["body"],
                                 attachments=job["attachments"], cc=job["cc"], html=job["html"]) or {}
            note = ""
            if refused:
                note = "Сервер отклонил адреса: " + ", ".join(f"{a} ({v[0]} {v[1].decode(errors='ignore') if isinstance(v[1], bytes) else v[1]})"
                                                              for a, v in refused.items())
            results.append({"job": job, "status": "sent", "note": note, "refused": refused})
        except Exception as e:
            note = explain_mail_error(e)
            results.append({"job": job, "status": "failed", "note": note, "refused": {}})
            if _is_fatal_mail_error(e):
                abort = "Пропущено: " + note
    return results


def apply_mail_results(db: Database, cfg: dict, results: list) -> dict:
    """Записывает итоги в журнал и ставит отметки «отправлено» только после успеха."""
    summary = {"sent": [], "failed": [], "refused": []}
    for r in results:
        job = r["job"]
        if r["status"] == "skipped":
            r = dict(r, status="failed", note="Отложено: " + r["note"].replace("Пропущено: ", ""))
        db.log_mail(job["kind"], job["key"], job["employee"], job["subject"],
                    job["to"], job["cc"], r["status"], r["note"])
        title = f"{KIND_TITLES.get(job['kind'], job['kind'])}: {job['employee']}"
        if r["status"] == "sent":
            summary["sent"].append(title)
            if r["refused"]:
                summary["refused"].append(f"{title} — {r['note']}")
            if job["kind"] == "warn":
                db.set_flags(job["key"], warn_sent=1)
            elif job["kind"] == "expired":
                db.set_flags(job["key"], expired_sent=1)
            elif job["kind"] == "tg_warn":
                db.set_flags(job["key"], tg_warn_sent=1)
            elif job["kind"] == "tg_expired":
                db.set_flags(job["key"], tg_expired_sent=1)
            elif job["kind"] == "backup":
                cfg["auto_backup_last"] = to_iso(date.today())
                save_config(cfg)
        else:
            summary["failed"].append(f"{title} — {r['note']}")
    return summary


def pending_alert_count(db: Database, cfg: dict) -> int:
    notify_days = int(cfg.get("notify_days") or DEFAULT_NOTIFY_DAYS)
    n = 0
    chats = {e["id"] for e in db.employees() if (e["telegram_chat_id"] or "")}
    use_tg = bool((cfg.get("telegram_token") or "").strip())
    for c in db.certs():
        d = days_left(c["end_date"])
        if (d < 0 and not c["expired_sent"]) or (0 <= d <= notify_days and not c["warn_sent"]):
            n += 1
        elif use_tg and c["employee_id"] in chats and (
                (d < 0 and not c["tg_expired_sent"]) or (0 <= d <= notify_days and not c["tg_warn_sent"])):
            n += 1
    return n
