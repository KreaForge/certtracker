# -*- coding: utf-8 -*-
"""Уведомления в Telegram через Bot API (бесплатно, без сторонних библиотек). Без интерфейса.

Схема: администратор один раз создаёт бота у @BotFather и вводит его токен в настройках.
Сотрудник получает ссылку-приглашение t.me/<бот>?start=<код>, нажимает «Запустить» - и программа
по коду из getUpdates узнаёт его chat_id. Дальше уведомления уходят туда вместе с письмами.
"""

import base64
import html as html_lib
import json
import re
import secrets
import socket
import urllib.error
import urllib.parse
import urllib.request
import zlib
from datetime import datetime

API_BASE = "https://api.telegram.org"      # в тестах заменяется на локальный сервер
TIMEOUT = 20


CODE_PREFIX = "CT1-"
TOKEN_RE = re.compile(r"^\d{5,}:[A-Za-z0-9_-]{25,}$")


def make_invite_code(token: str, username: str = "") -> str:
    """Код подключения для сотрудников: токен и логин бота одной строкой с контрольной суммой.

    Это не шифрование, а удобная упаковка: код нужно передавать только своим сотрудникам."""
    token = (token or "").strip()
    if not TOKEN_RE.match(token):
        raise ValueError("Сначала введите и проверьте токен бота.")
    payload = json.dumps({"t": token, "b": (username or "").strip().lstrip("@")},
                         separators=(",", ":"), ensure_ascii=False)
    body = base64.urlsafe_b64encode(payload.encode("utf-8")).decode("ascii").rstrip("=")
    return f"{CODE_PREFIX}{body}-{zlib.crc32(body.encode('ascii')) & 0xFFFFFFFF:08X}"


def parse_invite_code(text: str):
    """Код подключения (или сам токен) -> (токен, логин бота). Ошибка: ValueError с понятным текстом."""
    raw = re.sub(r"\s+", "", text or "")
    if not raw:
        raise ValueError("Вставьте код подключения, который дал администратор.")
    if TOKEN_RE.match(raw):
        return raw, ""
    if not raw.upper().startswith(CODE_PREFIX):
        raise ValueError("Это не похоже на код подключения. Он начинается с «CT1-»: попросите администратора "
                         "скопировать его в «Настройки → Telegram».")
    body_crc = raw[len(CODE_PREFIX):]
    if "-" not in body_crc:
        raise ValueError("Код неполный: скопируйте его целиком.")
    body, crc = body_crc.rsplit("-", 1)
    try:
        ok = (zlib.crc32(body.encode("ascii")) & 0xFFFFFFFF) == int(crc, 16)
    except (ValueError, UnicodeEncodeError):
        ok = False
    if not ok:
        raise ValueError("Код повреждён или скопирован не полностью. Скопируйте его ещё раз целиком.")
    try:
        data = json.loads(base64.urlsafe_b64decode(body + "=" * (-len(body) % 4)).decode("utf-8"))
        token, user = str(data["t"]).strip(), str(data.get("b") or "").strip().lstrip("@")
    except Exception:                                           # noqa: BLE001
        raise ValueError("Код не читается. Скопируйте его ещё раз целиком.") from None
    if not TOKEN_RE.match(token):
        raise ValueError("В коде нет корректного токена бота. Попросите администратора скопировать код заново.")
    return token, user


class TelegramError(Exception):
    """Ошибка Bot API. code - HTTP-код (0 - нет связи), retry_after - пауза при 429."""

    def __init__(self, message: str, code: int = 0, retry_after: int = 0):
        super().__init__(message)
        self.code = code
        self.retry_after = retry_after


def call(token: str, method: str, params: dict = None, timeout: int = TIMEOUT):
    """Вызов метода Bot API. Возвращает поле result или бросает TelegramError."""
    token = (token or "").strip()
    if not token:
        raise TelegramError("Не указан токен бота", 401)
    url = f"{API_BASE}/bot{token}/{method}"
    data = json.dumps(params or {}).encode("utf-8")
    req = urllib.request.Request(url, data=data, headers={"Content-Type": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            payload = json.loads(r.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        try:
            payload = json.loads(e.read().decode("utf-8"))
        except Exception:                                       # noqa: BLE001
            payload = {}
        raise TelegramError(payload.get("description") or f"HTTP {e.code}", e.code,
                            int((payload.get("parameters") or {}).get("retry_after") or 0))
    except (urllib.error.URLError, socket.timeout, TimeoutError, OSError) as e:
        raise TelegramError(str(getattr(e, "reason", e)) or e.__class__.__name__, 0)
    except ValueError as e:
        raise TelegramError(f"Неверный ответ сервера: {e}", 0)
    if not payload.get("ok"):
        raise TelegramError(payload.get("description") or "Ошибка Telegram",
                            int(payload.get("error_code") or 0))
    return payload.get("result")


def get_me(token: str) -> dict:
    """Данные бота (проверка токена): id, username, first_name."""
    return call(token, "getMe")


def send_message(token: str, chat_id, text: str) -> None:
    call(token, "sendMessage", {"chat_id": str(chat_id), "text": text, "parse_mode": "HTML",
                                "disable_web_page_preview": True})


def explain_error(exc: Exception) -> str:
    """Понятное объяснение ошибки для человека."""
    if not isinstance(exc, TelegramError):
        return str(exc) or exc.__class__.__name__
    if exc.code == 0:
        return "Нет связи с Telegram (проверьте интернет; в некоторых сетях Telegram заблокирован)"
    if exc.code == 401:
        return "Telegram не принял токен бота (проверьте токен в «Настройки → Telegram»)"
    if exc.code == 403:
        return "Сотрудник заблокировал бота или не нажимал «Запустить» в чате с ботом"
    if exc.code == 400 and "chat not found" in str(exc).lower():
        return "Чат сотрудника не найден: пусть откроет бота и нажмёт «Запустить»"
    if exc.code == 429:
        return f"Telegram просит подождать {exc.retry_after or 'немного'} с. Повторим позже"
    return f"Telegram: {exc}"


def is_fatal(exc: Exception) -> bool:
    """Ошибки, при которых бессмысленно слать остальным: нет связи или неверный токен."""
    return isinstance(exc, TelegramError) and exc.code in (0, 401, 429)


# ---------------------------------------------------------------------------
# Привязка сотрудников
# ---------------------------------------------------------------------------

def new_code() -> str:
    return secrets.token_hex(5)          # 10 символов a-f0-9, подходит для параметра start


def invite_link(bot_username: str, code: str) -> str:
    return f"https://t.me/{(bot_username or '').lstrip('@')}?start={code}"


def _person(chat: dict) -> str:
    name = " ".join(x for x in (chat.get("first_name"), chat.get("last_name")) if x).strip()
    user = chat.get("username")
    return (name + (f" (@{user})" if user else "")).strip() or str(chat.get("id"))


def find_starts(token: str) -> list:
    """Сообщения «/start КОД» из очереди бота: [{chat_id, code, name, date}], новые первыми.

    Параметр offset намеренно не передаётся: так обновления не «съедаются», и бот можно
    использовать на нескольких компьютерах (Telegram хранит их до 24 часов)."""
    found = []
    for upd in call(token, "getUpdates", {"limit": 100, "timeout": 0}) or []:
        msg = upd.get("message") or {}
        chat = msg.get("chat") or {}
        text = (msg.get("text") or "").strip()
        if chat.get("type") != "private" or not text.startswith("/start"):
            continue
        parts = text.split(maxsplit=1)
        found.append({"chat_id": str(chat.get("id")), "code": parts[1].strip() if len(parts) > 1 else "",
                      "name": _person(chat), "date": msg.get("date") or 0})
    found.sort(key=lambda x: x["date"], reverse=True)
    return found


def match_code(starts: list, code: str):
    """Находит «/start КОД» среди сообщений; None - сотрудник пока не нажимал «Запустить»."""
    if not code:
        return None
    for s in starts:
        if s["code"] == code:
            return s
    return None


# ---------------------------------------------------------------------------
# Тексты уведомлений
# ---------------------------------------------------------------------------

def alert_text(kind: str, emp_name: str, cert_name: str, end_display: str, d: int) -> str:
    e = html_lib.escape
    if kind == "expired":
        head = "🔴 <b>Удостоверение просрочено</b>"
        left = f"просрочено на {-d} дн."
        tail = "Работа с просроченным удостоверением невозможна: оформите новое."
    else:
        head = "🟠 <b>Скоро истекает срок удостоверения</b>"
        left = "истекает сегодня" if d == 0 else f"осталось {d} дн."
        tail = "Заранее подготовьте продление или замену. Это однократное предупреждение."
    return (f"{head}\n\n👤 {e(emp_name)}\n🪪 «{e(cert_name)}»\n"
            f"📅 до <b>{e(end_display)}</b> — {left}\n\n{tail}")


def welcome_text(emp_name: str) -> str:
    return (f"✅ <b>Telegram подключён</b>\n\n{html_lib.escape(emp_name)}, теперь сюда будут приходить "
            "уведомления об истекающих и просроченных удостоверениях.")


def stamp() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")
