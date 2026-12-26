# -*- coding: utf-8 -*-
"""Автообновление через GitHub: проверка релиза, скачивание, замена файла. Без интерфейса."""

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

def parse_version(v: str) -> tuple:
    nums = [int(x) for x in re.findall(r"\d+", v or "")][:4]
    return tuple(nums + [0] * (4 - len(nums)))


def update_repo(cfg: dict = None) -> str:
    """Репозиторий с релизами задан жёстко в коде и в настройках не меняется."""
    return DEFAULT_UPDATE_REPO.strip().strip("/")


def _http_get(url: str, timeout: int = 20) -> bytes:
    req = urllib.request.Request(url, headers={"User-Agent": f"CertTracker/{APP_VERSION}",
                                               "Accept": "application/vnd.github+json"})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read()


def fetch_latest_release(repo: str) -> dict:
    """Последний релиз репозитория. Бросает исключение при ошибке сети или формата."""
    if not re.fullmatch(r"[\w.-]+/[\w.-]+", repo or ""):
        raise ValueError("Репозиторий указан неверно. Нужен формат: владелец/репозиторий")
    data = json.loads(_http_get(f"https://api.github.com/repos/{repo}/releases/latest").decode("utf-8"))
    assets = {a["name"]: a for a in data.get("assets", [])}
    exe, sha = assets.get(RELEASE_ASSET), assets.get(RELEASE_ASSET + ".sha256")
    prefix = f"https://github.com/{repo}/releases/download/"
    for a in (exe, sha):
        if a and not a["browser_download_url"].startswith(prefix):
            raise ValueError("Недопустимая ссылка на файл обновления")
    return {
        "version": (data.get("tag_name") or "").lstrip("vV"),
        "notes": data.get("body") or "",
        "exe_url": exe["browser_download_url"] if exe else "",
        "exe_size": exe["size"] if exe else 0,
        "sha_url": sha["browser_download_url"] if sha else "",
    }


def download_update(info: dict, dest: str, progress=None) -> None:
    """Скачивает новый exe, проверяет размер и SHA-256. Бросает исключение при любой проблеме."""
    if not info.get("exe_url") or not info.get("sha_url"):
        raise ValueError(f"В релизе нет {RELEASE_ASSET} или файла контрольной суммы {RELEASE_ASSET}.sha256")
    expected = _http_get(info["sha_url"]).decode("utf-8", "ignore").split()[0].lower()
    if not re.fullmatch(r"[0-9a-f]{64}", expected):
        raise ValueError("Файл контрольной суммы повреждён")
    h = hashlib.sha256()
    req = urllib.request.Request(info["exe_url"], headers={"User-Agent": f"CertTracker/{APP_VERSION}"})
    total = int(info.get("exe_size") or 0)
    done = 0
    with urllib.request.urlopen(req, timeout=30) as r, open(dest, "wb") as f:
        while True:
            chunk = r.read(256 * 1024)
            if not chunk:
                break
            f.write(chunk)
            h.update(chunk)
            done += len(chunk)
            if progress and total:
                progress(min(99, int(done * 100 / total)))
    if done < 5 * 1024 * 1024:
        raise ValueError("Скачанный файл слишком маленький")
    if total and done != total:
        raise ValueError("Файл скачан не полностью")
    if h.hexdigest() != expected:
        raise ValueError("Контрольная сумма не совпала: файл повреждён или подменён")


def install_update(new_path: str, exe_path: str = None) -> None:
    """Подменяет exe: работающий файл переименовывается, новый встаёт на его место."""
    exe = exe_path or sys.executable
    old = exe + ".old"
    try:
        if os.path.exists(old):
            os.remove(old)
    except OSError:
        pass
    os.replace(exe, old)
    try:
        os.replace(new_path, exe)
    except Exception:
        os.replace(old, exe)   # откат
        raise


def clean_child_env() -> dict:
    """Окружение для запуска новой копии программы из работающей.

    Собранный PyInstaller-ом exe кладёт в переменные окружения путь к своей
    временной папке _MEI.... Если дочерний процесс их унаследует, он попробует
    взять библиотеки Python из папки старого процесса, а та удаляется при его
    закрытии ("Failed to load Python DLL"). Поэтому служебные переменные
    убираем и просим загрузчик начать с чистого листа."""
    env = {k: v for k, v in os.environ.items()
           if not (k.startswith("_PYI") or k.startswith("_MEI")
                   or k == "_MEIPASS2")}
    env["PYINSTALLER_RESET_ENVIRONMENT"] = "1"
    return env


def restart_after_update() -> None:
    """Запускает обновлённую программу независимо от текущего процесса."""
    flags = 0
    if os.name == "nt":
        flags = (getattr(subprocess, "DETACHED_PROCESS", 0x00000008)
                 | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0x00000200)
                 | getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000))
    subprocess.Popen(
        [sys.executable, "--after-update"],
        env=clean_child_env(),
        cwd=os.path.dirname(sys.executable) or None,
        close_fds=True,
        creationflags=flags,
        stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )


def summarize_notes(body: str, max_items: int = 8, max_len: int = 120):
    """Описание релиза GitHub -> (список коротких пунктов, сколько пунктов не поместилось).

    Убирает разметку (#, **, ссылки), служебные строки GitHub («Full Changelog», «by @user in …»)
    и обрезает длинные строки, чтобы текст читался в уведомлении и в окне обновления."""
    items = []
    for raw in (body or "").splitlines():
        line = raw.strip()
        if not line or line.startswith("#") or set(line) <= set("-=_* "):
            continue                                     # пустые строки, заголовки, разделители
        low = line.lower()
        if "full changelog" in low or "new contributors" in low or low.startswith("<!--"):
            continue
        line = re.sub(r"^(>\s*)+", "", line)
        line = re.sub(r"^(?:[-*+\u2022]|\d+[.)])\s+", "", line)
        line = re.sub(r"\[([^\]]*)\]\([^)]*\)", r"\1", line)           # [текст](ссылка) -> текст
        line = re.sub(r"https?://\S+", "", line)
        line = re.sub(r"\s+by\s+@\S+\s*(?:in)?\s*$", "", line)          # «... by @user in <url>»
        line = re.sub(r"[*_`~]", "", line).strip(" -:\u2013")
        if len(line) < 3:
            continue
        if len(line) > max_len:
            line = line[:max_len - 1].rstrip() + "\u2026"
        items.append(line)
    return items[:max_items], max(0, len(items) - max_items)
