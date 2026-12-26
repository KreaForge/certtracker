# -*- coding: utf-8 -*-
"""Массовый импорт сотрудников и удостоверений из Excel / CSV. Без интерфейса."""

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

IMPORT_HEADERS = ["Сотрудник", "E-mail", "Удостоверение", "Периодичность", "Дата выдачи", "Действует до"]


_HEADER_ALIASES = {
    "emp": ("сотрудник", "фио", "ф.и.о.", "ф.и.о", "работник"),
    "email": ("e-mail", "email", "почта", "электронная почта"),
    "cert": ("удостоверение", "название", "документ", "название удостоверения", "наименование"),
    "period": ("периодичность", "период"),
    "start": ("дата выдачи", "выдано", "выдача"),
    "end": ("действует до", "срок действия", "дата окончания", "окончание", "действительно до",
            "действителен до"),
}


def _norm(v) -> str:
    return " ".join(str(v or "").replace("ё", "е").replace("Ё", "Е").split()).casefold()


def parse_any_date(v):
    """Дата из Excel/текста -> 'YYYY-MM-DD' или None."""
    if v is None or v == "":
        return None
    d = None
    if isinstance(v, datetime):
        d = v.date()
    elif isinstance(v, date):
        d = v
    elif isinstance(v, (int, float)) and 20000 < float(v) < 80000:   # серийный номер даты Excel
        d = (datetime(1899, 12, 30) + timedelta(days=float(v))).date()
    else:
        txt = str(v).strip().split(" ")[0]
        for fmt in ("%d.%m.%Y", "%d.%m.%y", "%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d,%m,%Y"):
            try:
                d = datetime.strptime(txt, fmt).date()
                break
            except ValueError:
                continue
    if d is None or not (2000 <= d.year <= 2100):
        return None
    return to_iso(d)


def _map_header(cells):
    """Определяет, в каких колонках что лежит. None, если это не строка заголовков."""
    cols = {}
    for i, c in enumerate(cells):
        n = _norm(c)
        for key, names in _HEADER_ALIASES.items():
            if n in names and key not in cols:
                cols[key] = i
    return cols if {"emp", "cert", "end"} <= set(cols) else None


def _is_email(v) -> bool:
    return bool(re.fullmatch(r"[^@\s,;]+@[^@\s,;]+\.[^@\s,;]{2,}(\s*[,;]\s*[^@\s,;]+@[^@\s,;]+\.[^@\s,;]{2,})*",
                             str(v or "").strip()))


def _read_report_layout(raw_rows) -> list:
    """Отчёт, который программа присылает на почту (Excel): для каждого сотрудника строка с ФИО
    (во второй колонке может стоять e-mail), под ней заголовки таблицы и удостоверения.
    Возвращает строки в том же формате, что и обычная таблица; пусто, если это не отчёт."""
    rows = []
    n = len(raw_rows)
    i = 0
    while i < n:
        cols = _map_header_report(raw_rows[i])
        if not cols or i == 0:
            i += 1
            continue
        prev = raw_rows[i - 1]
        emp = str(prev[0] or "").strip() if prev else ""
        email = ""
        for v in prev[1:]:
            if _is_email(v):
                email = str(v).strip()
                break
        j = i + 1
        while j < n and any(str(x or "").strip() for x in raw_rows[j]):
            r = raw_rows[j]

            def get(k):
                idx = cols.get(k)
                return r[idx] if idx is not None and idx < len(r) else None
            rows.append({"line": j + 1, "emp": emp, "email": email, "cert": str(get("cert") or "").strip(),
                         "period": str(get("period") or "").strip(),
                         "start_raw": get("start"), "end_raw": get("end")})
            j += 1
        i = j
    return rows


def _map_header_report(cells):
    """Заголовок таблицы внутри отчёта: нет колонки «Сотрудник», есть название и срок."""
    cols = {}
    for i, c in enumerate(cells):
        nm = _norm(c)
        for key, names in _HEADER_ALIASES.items():
            if key != "emp" and nm in names and key not in cols:
                cols[key] = i
    return cols if {"cert", "start", "end"} <= set(cols) else None


def read_import_rows(path: str):
    """Читает .xlsx или .csv. Возвращает список строк-словарей."""
    raw_rows = []
    if path.lower().endswith((".xlsx", ".xlsm")):
        from openpyxl import load_workbook
        wb = load_workbook(path, data_only=True, read_only=True)
        ws = wb["Удостоверения"] if "Удостоверения" in wb.sheetnames else wb.worksheets[0]
        raw_rows = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()
    else:
        text = None
        for enc in ("utf-8-sig", "cp1251"):
            try:
                with open(path, encoding=enc, newline="") as f:
                    text = f.read()
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            raise ValueError("Не удалось прочитать файл: неизвестная кодировка.")
        first = text.splitlines()[0] if text.strip() else ""
        delim = max((";", ",", "\t"), key=first.count)
        raw_rows = list(csv.reader(text.splitlines(), delimiter=delim))

    cols, start_idx = None, 0
    for i, r in enumerate(raw_rows[:15]):
        cols = _map_header(r)
        if cols:
            start_idx = i + 1
            break
    if not cols:
        rows = _read_report_layout(raw_rows)      # файл отчёта из письма: блоки «сотрудник + таблица»
        if rows:
            return rows
        raise ValueError("Не найдена таблица с удостоверениями. Подойдёт файл отчёта из письма "
                         "(Excel или CSV), экспорт CSV из программы или шаблон из меню «Сотрудники».")
    rows = []
    for n, r in enumerate(raw_rows[start_idx:], start=start_idx + 1):
        def get(k):
            i = cols.get(k)
            return r[i] if i is not None and i < len(r) else None
        if not any(str(x or "").strip() for x in r):
            continue
        rows.append({
            "line": n, "emp": str(get("emp") or "").strip(), "email": str(get("email") or "").strip(),
            "cert": str(get("cert") or "").strip(), "period": str(get("period") or "").strip(),
            "start_raw": get("start"), "end_raw": get("end"),
        })
    return rows


def plan_import(db: Database, rows: list, update_existing: bool = True) -> list:
    """Сопоставляет строки с базой: new / update / dup / error."""
    emps = {_norm(e["name"]): e for e in db.employees()}
    cert_index = {}
    for e in emps.values():
        for c in db.certs(e["id"]):
            cert_index[(e["id"], _norm(c["name"]))] = c
    items = []
    seen = set()
    for r in rows:
        it = dict(r, status="new", note="", include=True, start=None, end=None)
        it["start"], it["end"] = parse_any_date(r["start_raw"]), parse_any_date(r["end_raw"])
        if not r["emp"]:
            it.update(status="error", note="не указан сотрудник")
        elif not r["cert"]:
            it.update(status="error", note="не указано удостоверение")
        elif not it["end"]:
            it.update(status="error", note="не распознана дата «Действует до»")
        elif not it["start"]:
            it.update(status="error", note="не распознана дата выдачи")
        elif it["end"] < it["start"]:
            it.update(status="error", note="срок окончания раньше даты выдачи")
        else:
            key = (_norm(r["emp"]), _norm(r["cert"]))
            emp = emps.get(key[0])
            old = cert_index.get((emp["id"], key[1])) if emp else None
            if key in seen:
                it.update(status="dup", note="повтор строки в файле")
            elif old is not None:
                if old["end_date"] == it["end"]:
                    it.update(status="dup", note="уже есть в базе")
                elif it["end"] > old["end_date"] and update_existing:
                    it.update(status="update",
                              note=f"продление: {iso_to_display(old['end_date'])} → {iso_to_display(it['end'])}")
                    it["cert_id"] = old["id"]
                else:
                    it.update(status="dup", note="в базе срок позже или такой же"
                              if it["end"] <= old["end_date"] else "обновление отключено")
            else:
                it["note"] = "новый сотрудник" if emp is None else ""
            seen.add(key)
        it["include"] = it["status"] in ("new", "update")
        items.append(it)
    return items


def apply_import(db: Database, items: list) -> dict:
    res = {"new": 0, "update": 0, "employees": 0}
    emps = {_norm(e["name"]): e for e in db.employees()}
    for it in items:
        if not it["include"] or it["status"] not in ("new", "update"):
            continue
        key = _norm(it["emp"])
        emp = emps.get(key)
        if emp is None:
            emp_id = db.add_employee(" ".join(it["emp"].split()), it["email"])
            emps[key] = {"id": emp_id, "name": it["emp"], "email": it["email"]}
            res["employees"] += 1
        else:
            emp_id = emp["id"]
            if it["email"] and not (emp["email"] or "").strip():
                db.update_employee(emp_id, emp["name"], it["email"])
        if it["status"] == "update":
            c = db.cert(it["cert_id"])
            nd = c["notify_days"] if "notify_days" in c.keys() and c["notify_days"] else 30
            db.update_cert(c["id"], c["name"], it["start"], it["end"], c["period_months"] or 0,
                           it["period"] or (c["period_text"] or ""), nd)
            res["update"] += 1
        else:
            db.add_cert(emp_id, it["cert"], it["start"], it["end"], 0, it["period"])
            res["new"] += 1
    return res


def write_import_template(path: str):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "Удостоверения"
    ws.append(IMPORT_HEADERS)
    for i, w in enumerate((32, 28, 44, 18, 16, 16), start=1):
        ws.column_dimensions[chr(64 + i)].width = w
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="4C6FFF")
        c.alignment = Alignment(vertical="center")
    for r in range(2, 202):
        ws.cell(r, 5).number_format = "DD.MM.YYYY"
        ws.cell(r, 6).number_format = "DD.MM.YYYY"
    ws.freeze_panes = "A2"
    h = wb.create_sheet("Как заполнять")
    for line in (
        "КАК ЗАПОЛНИТЬ ШАБЛОН",
        "",
        "1. На листе «Удостоверения» заполните по одной строке на каждое удостоверение.",
        "2. Сотрудник — полностью ФИО (одинаково во всех своих строках). E-mail можно указать в любой одной строке.",
        "3. Удостоверение — название, например: Охрана труда А; Электробезопасность.",
        "4. Периодичность — по желанию (например: раз в 3 года).",
        "5. Дата выдачи и Действует до — в формате ДД.ММ.ГГГГ, например 15.03.2026.",
        "6. Сохраните файл и отправьте руководителю. Строку с примером не нужно — просто заполняйте со второй строки.",
        "",
        "Руководитель загружает файл в программе: Сотрудники → Импорт из Excel/CSV.",
    ):
        h.append([line])
    h.column_dimensions["A"].width = 110
    h["A1"].font = Font(bold=True, size=13)
    wb.save(path)
