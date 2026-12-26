# -*- coding: utf-8 -*-
"""Отчёты (текст, HTML, CSV, Excel) и резервные копии базы. Без интерфейса."""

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

def filtered_employees(db: Database, employee_ids=None):
    employees = db.employees()
    if employee_ids is None:
        return employees
    ids = set(int(x) for x in employee_ids)
    return [e for e in employees if e["id"] in ids]


def build_csv(path: str, db: Database, notify_days: int, employee_ids=None) -> int:
    rows = 0
    employees = filtered_employees(db, employee_ids)

    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow([
            "Сотрудник", "E-mail", "Удостоверение", "Периодичность",
            "Дата выдачи", "Действует до", "Осталось дней", "Статус"
        ])

        for emp in employees:
            for c in sorted(db.certs(emp["id"]), key=lambda x: days_left(x["end_date"])):
                d = days_left(c["end_date"])
                st = status_of(c["end_date"], notify_days)
                w.writerow([
                    emp["name"], emp["email"], c["name"], c["period_text"] or "",
                    iso_to_display(c["start_date"]), iso_to_display(c["end_date"]),
                    d, STATUS_TEXT[st]
                ])
                rows += 1
    return rows


def report_groups(db: Database, notify_days: int, employee_ids=None):
    """
    Данные отчёта: [(сотрудник, [удостоверения])].
    Удостоверения внутри сотрудника идут от самого малого остатка дней к самому большому
    (просроченные — первыми). Сотрудники упорядочены по самому срочному их удостоверению.
    """
    groups = []
    for emp in filtered_employees(db, employee_ids):
        items = []
        for c in db.certs(emp["id"]):
            d = days_left(c["end_date"])
            items.append({"cert": c, "days": d, "status": status_of(c["end_date"], notify_days)})
        items.sort(key=lambda x: (x["days"], x["cert"]["name"].lower()))
        groups.append((emp, items))
    groups.sort(key=lambda g: (g[1][0]["days"] if g[1] else 10 ** 9, g[0]["name"].lower()))
    return groups


def days_text(d: int) -> str:
    return f"{'−' if d < 0 else ''}{abs(d)} дн."


def report_counts(groups) -> dict:
    counts = {"ok": 0, "warn": 0, "expired": 0}
    for _, items in groups:
        for it in items:
            counts[it["status"]] += 1
    return counts


def report_attention(groups):
    rows = [(emp, it) for emp, items in groups for it in items if it["status"] != "ok"]
    rows.sort(key=lambda x: (x[1]["days"], x[1]["cert"]["name"].lower()))
    return rows


def build_report_text(groups) -> str:
    today = f"{date.today():%d.%m.%Y}"
    single = len(groups) == 1
    lines = [f"Отчёт по удостоверениям на {today}"]
    if single:
        lines.append(f"Сотрудник: {groups[0][0]['name']}")
    c = report_counts(groups)
    lines.append(f"Действуют: {c['ok']} · Истекают: {c['warn']} · Просрочены: {c['expired']}")
    lines.append("Порядок: от меньшего оставшегося срока к большему.")

    attention = report_attention(groups)
    if attention:
        lines += ["", "ТРЕБУЮТ ВНИМАНИЯ:"]
        for emp, it in attention:
            cert = it["cert"]
            lines.append(
                f"  ! {cert['name']} — {emp['name']} — до {iso_to_display(cert['end_date'])}, "
                f"{days_text(it['days'])}, {STATUS_TEXT[it['status']]}"
            )

    for emp, items in groups:
        lines.append("")
        head = f"Сотрудник: {emp['name']}"
        if emp["email"]:
            head += f" ({emp['email']})"
        lines.append(head)
        if not items:
            lines.append("  удостоверений нет")
        for num, it in enumerate(items, 1):
            cert = it["cert"]
            lines.append(
                f"  {num}. {cert['name']} — до {iso_to_display(cert['end_date'])}, "
                f"осталось {days_text(it['days'])}, {STATUS_TEXT[it['status']]}"
            )
    lines += ["", "— Система учёта удостоверений"]
    return "\n".join(lines)


def build_report_html(groups) -> str:
    esc = html_lib.escape
    today = f"{date.today():%d.%m.%Y}"
    single = len(groups) == 1
    counts = report_counts(groups)
    font = "font-family:'Segoe UI',Arial,sans-serif;"

    title = "Отчёт по сотруднику" if single else "Отчёт по удостоверениям"
    subtitle = (
        f"{esc(groups[0][0]['name'])} · на {today}"
        if single else f"по состоянию на {today} · {esc(COMPANY_NAME)}"
    )

    def pill(st):
        bg, fg, _ = STATUS_COLORS[st]
        return (
            f'<span style="display:inline-block;padding:3px 10px;border-radius:999px;'
            f'background:{bg};color:{fg};font-size:12px;font-weight:700">{STATUS_TEXT[st]}</span>'
        )

    def stat(num, label, bg, fg):
        return (
            f'<td width="33%" style="background:{bg};border-radius:12px;padding:14px 16px">'
            f'<div style="font-size:30px;font-weight:700;line-height:1;color:{fg}">{num}</div>'
            f'<div style="font-size:12px;color:#4D5468;margin-top:6px">{label}</div></td>'
        )

    gap = '<td width="10" style="font-size:0;line-height:0">&nbsp;</td>'
    stats = (
        '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" '
        'style="border-collapse:separate"><tr>'
        + stat(counts["ok"], "Действуют", "#EAF6F0", "#1E7B4F") + gap
        + stat(counts["warn"], "Истекают скоро", "#FFF4DE", "#8A5800") + gap
        + stat(counts["expired"], "Просрочены", "#FDECEC", "#C62828")
        + "</tr></table>"
    )

    attention_html = ""
    attention = report_attention(groups)
    if attention:
        for emp, it in attention:
            cert = it["cert"]
            expired = it["status"] == "expired"
            bg, edge, fg = ("#FDF3F3", "#E53935", "#C62828") if expired else ("#FFF8EA", "#F0A020", "#8A5800")
            when = "срок истёк" if expired else "действует до"
            attention_html += (
                '<tr><td style="padding:0 32px 10px 32px">'
                '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" '
                f'style="border-collapse:collapse;background:{bg};border-left:4px solid {edge};border-radius:10px">'
                '<tr><td style="padding:12px 16px">'
                f'<div style="font-size:15px;font-weight:700;color:{fg}">{esc(cert["name"])}</div>'
                f'<div style="font-size:13px;color:#5B6275;margin-top:2px">{esc(emp["name"])} · '
                f'{when} {iso_to_display(cert["end_date"])}</div></td>'
                '<td align="right" valign="middle" style="padding:12px 16px;white-space:nowrap">'
                f'<div style="font-size:20px;font-weight:700;color:{fg}">{days_text(it["days"])}</div>'
                f'<div style="font-size:12px;font-weight:600;color:{fg}">{STATUS_TEXT[it["status"]]}</div>'
                "</td></tr></table></td></tr>"
            )
    else:
        attention_html = (
            '<tr><td style="padding:0 32px 10px 32px"><table role="presentation" width="100%" '
            'cellspacing="0" cellpadding="0" style="border-collapse:collapse;background:#EAF6F0;'
            'border-left:4px solid #22A06B;border-radius:10px"><tr><td style="padding:14px 16px;'
            'font-size:14px;font-weight:600;color:#1E7B4F">Всё в порядке — просроченных и '
            "истекающих удостоверений нет.</td></tr></table></td></tr>"
        )

    groups_html = ""
    for emp, items in groups:
        email = f' <span style="font-size:12.5px;font-weight:400;color:#5B6275">· {esc(emp["email"])}</span>' if emp["email"] else ""
        rows = ""
        if not items:
            rows = '<tr><td colspan="4" style="padding:11px 0;font-size:13px;color:#5B6275">Удостоверений нет</td></tr>'
        for i, it in enumerate(items):
            cert = it["cert"]
            st = it["status"]
            border = "border-bottom:1px solid #E6E9F0;" if i < len(items) - 1 else ""
            color = {"ok": "#1F2430", "warn": "#8A5800", "expired": "#C62828"}[st]
            weight = "700" if st == "expired" else "600"
            rows += (
                "<tr>"
                f'<td width="42%" style="padding:11px 0;{border}font-size:14px;font-weight:{weight};color:{color}">{esc(cert["name"])}</td>'
                f'<td width="20%" style="padding:11px 0;{border}font-size:13px;color:#4D5468">{iso_to_display(cert["end_date"])}</td>'
                f'<td width="14%" style="padding:11px 0;{border}font-size:13px;font-weight:600;color:{color}">{days_text(it["days"])}</td>'
                f'<td width="24%" align="right" style="padding:11px 0;{border}">{pill(st)}</td>'
                "</tr>"
            )
        groups_html += (
            '<tr><td style="padding:14px 32px 0 32px">'
            '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="border-collapse:collapse">'
            f'<tr><td colspan="4" style="padding:10px 0;border-bottom:2px solid #1F2430;font-size:15px;font-weight:700">{esc(emp["name"])}{email}</td></tr>'
            f"{rows}</table></td></tr>"
        )

    return (
        '<!DOCTYPE html><html lang="ru"><head><meta charset="utf-8">'
        '<meta name="viewport" content="width=device-width,initial-scale=1">'
        f"<title>{title}</title></head>"
        f'<body style="margin:0;padding:0;background:#EEF0F4;{font}color:#1F2430">'
        '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" bgcolor="#EEF0F4" '
        'style="background:#EEF0F4"><tr><td align="center" style="padding:24px 12px">'
        '<table role="presentation" width="640" cellspacing="0" cellpadding="0" bgcolor="#FFFFFF" '
        'style="width:640px;max-width:100%;background:#FFFFFF;border-radius:16px;border-top:4px solid #4C6FFF">'
        # шапка
        '<tr><td style="padding:26px 32px 22px 32px"><table role="presentation" width="100%" '
        'cellspacing="0" cellpadding="0"><tr>'
        '<td width="52" valign="middle"><div style="width:40px;height:40px;border-radius:12px;'
        'background:#4C6FFF;color:#FFFFFF;font-size:20px;font-weight:700;line-height:40px;text-align:center">✓</div></td>'
        f'<td valign="middle"><div style="font-size:20px;font-weight:700;color:#1F2430">{title}</div>'
        f'<div style="font-size:13px;color:#5B6275;margin-top:2px">{subtitle}</div></td>'
        "</tr></table></td></tr>"
        # счётчики
        f'<tr><td style="padding:0 32px 8px 32px">{stats}</td></tr>'
        # требуют внимания
        '<tr><td style="padding:22px 32px 8px 32px;font-size:12px;font-weight:700;letter-spacing:.7px;'
        'text-transform:uppercase;color:#5B6275">Требуют внимания</td></tr>'
        f"{attention_html}"
        # все удостоверения
        '<tr><td style="padding:22px 32px 0 32px;font-size:12px;font-weight:700;letter-spacing:.7px;'
        'text-transform:uppercase;color:#5B6275">'
        + ("Все удостоверения" if single else "Все удостоверения по сотрудникам")
        + '</td></tr>'
        '<tr><td style="padding:2px 32px 0 32px;font-size:12px;color:#6A7184">'
        "От меньшего оставшегося срока к большему</td></tr>"
        f"{groups_html}"
        # подвал
        '<tr><td style="padding:24px 0 0 0"><table role="presentation" width="100%" cellspacing="0" '
        'cellpadding="0"><tr><td style="padding:18px 32px 22px 32px;background:#F4F6FA;'
        'border-top:1px solid #E6E9F0;border-radius:0 0 16px 16px">'
        '<div style="font-size:13px;color:#4D5468;line-height:1.5">Подробный список с периодичностью '
        "и датами выдачи — во вложениях: таблица Excel и текстовый файл.</div>"
        '<div style="font-size:12px;color:#6A7184;margin-top:10px">Письмо сформировано автоматически · '
        f"Система учёта удостоверений · {esc(COMPANY_NAME)}</div>"
        "</td></tr></table></td></tr>"
        "</table></td></tr></table></body></html>"
    )


def build_report_files(base_path: str, db: Database, notify_days: int, employee_ids=None):
    """Возвращает (вложения, текст письма, HTML письма)."""
    attachments = []
    groups = report_groups(db, notify_days, employee_ids)

    if HAS_OPENPYXL:
        xlsx_path = base_path + ".xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "Удостоверения"

        warn_fill = PatternFill(start_color="FFFFF4E2", end_color="FFFFF4E2", fill_type="solid")
        exp_fill = PatternFill(start_color="FFFDE3E3", end_color="FFFDE3E3", fill_type="solid")

        row = 1
        for emp, items in groups:
            ws.cell(row=row, column=1, value=emp["name"]).font = Font(bold=True)
            if emp["email"]:      # e-mail нужен, чтобы файл можно было импортировать обратно в программу
                ws.cell(row=row, column=2, value=emp["email"])
            row += 1

            headers = ["№", "Наименование", "Периодичность", "Осталось дней",
                       "Дата выдачи", "Действителен до", "Статус"]
            for col, h in enumerate(headers, 1):
                ws.cell(row=row, column=col, value=h).font = Font(bold=True)
            row += 1

            for num, it in enumerate(items, 1):
                c = it["cert"]
                st = it["status"]
                values = [
                    num,
                    c["name"],
                    c["period_text"] or "",
                    it["days"],
                    iso_to_display(c["start_date"]),
                    iso_to_display(c["end_date"]),
                    STATUS_TEXT[st],
                ]
                for col, val in enumerate(values, 1):
                    cell = ws.cell(row=row, column=col, value=val)
                    if st == "warn":
                        cell.fill = warn_fill
                    elif st == "expired":
                        cell.fill = exp_fill
                        cell.font = Font(bold=True, color="FFC62828")
                row += 1
            row += 2

        widths = {"A": 6, "B": 48, "C": 18, "D": 14, "E": 14, "F": 16, "G": 14}
        for letter, width in widths.items():
            ws.column_dimensions[letter].width = width

        wb.save(xlsx_path)
        attachments.append(xlsx_path)
    else:
        csv_path = base_path + ".csv"
        build_csv(csv_path, db, notify_days, employee_ids)
        attachments.append(csv_path)

    text = build_report_text(groups)
    txt_path = base_path + ".txt"
    with open(txt_path, "w", encoding="utf-8") as f:
        f.write(text)
    attachments.append(txt_path)

    return attachments, text, build_report_html(groups)


def make_backup(db: Database = None) -> str:
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    dest = os.path.join(BACKUP_DIR, f"backup_{stamp}.db")

    if db is not None:
        dest_conn = sqlite3.connect(dest)
        db.conn.backup(dest_conn)
        dest_conn.close()
    else:
        shutil.copy2(DB_PATH, dest)

    return dest


def restore_backup(src: str) -> None:
    shutil.copy2(src, DB_PATH)
