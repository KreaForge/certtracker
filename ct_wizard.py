# -*- coding: utf-8 -*-
"""Мастер первого запуска и панель привязки сотрудника к Telegram (интерфейс на Qt).

Модуль не зависит от cert_tracker.py: нужные действия (например, добавить удостоверение)
передаются в виде функций, поэтому его можно проверять отдельно."""

import html
import os

from PySide6.QtCore import QThread, QTimer, QUrl, Qt, Signal
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QApplication, QCheckBox, QDialog, QFileDialog, QFormLayout, QFrame, QGridLayout, QHBoxLayout, QLabel, QProgressBar,
    QLineEdit, QMessageBox, QPushButton, QRadioButton, QSpinBox, QStackedWidget, QVBoxLayout, QWidget
)

import ct_telegram as tg
import ct_theme as theme
from ct_core import APP_TITLE, log_error, save_config, split_emails
from ct_mail import detect_provider, explain_mail_error, looks_like_email, send_email

OK_COLOR, BAD_COLOR, MUTED = "#1E7B4F", "#C62828", "#6B7280"


def _open_url(url: str) -> None:
    try:
        QDesktopServices.openUrl(QUrl(url))
    except Exception as e:                                      # noqa: BLE001
        log_error(f"Не удалось открыть ссылку {url}: {e}")


def password_field(edit):
    """Поле пароля с кнопкой «Показать»/«Скрыть»: неопытным пользователям трудно вводить пароль вслепую."""
    box = QWidget()
    h = QHBoxLayout(box)
    h.setContentsMargins(0, 0, 0, 0)
    h.setSpacing(6)
    btn = QPushButton("Показать")
    btn.setCheckable(True)
    btn.setToolTip("Показать введённые символы, чтобы проверить пароль")
    btn.setMinimumWidth(96)

    def toggle(on):
        edit.setEchoMode(QLineEdit.EchoMode.Normal if on else QLineEdit.EchoMode.Password)
        btn.setText("Скрыть" if on else "Показать")

    btn.toggled.connect(toggle)
    h.addWidget(edit, 1)
    h.addWidget(btn)
    return box


class _FnThread(QThread):
    """Выполняет функцию в фоновом потоке и возвращает результат или ошибку сигналом."""
    done = Signal(object, object)

    def __init__(self, fn, parent=None):
        super().__init__(parent)
        self._fn = fn

    def run(self):
        try:
            self.done.emit(self._fn(), None)
        except Exception as e:                                  # noqa: BLE001
            self.done.emit(None, e)


class BusyDialog(QDialog):
    """Окно «Подождите…»: сетевой запрос идёт в фоне, окно программы не зависает и не принимает лишних нажатий."""

    def __init__(self, parent, text: str, fn):
        super().__init__(parent)
        self.setWindowTitle(APP_TITLE)
        self.setModal(True)
        self.setWindowFlags(Qt.WindowType.Dialog | Qt.WindowType.CustomizeWindowHint
                            | Qt.WindowType.WindowTitleHint)
        self.setMinimumWidth(360)
        self.result_value = None
        self.error = None
        self._finished = False
        lay = QVBoxLayout(self)
        lay.setSpacing(12)
        self.lbl = QLabel(text)
        self.lbl.setWordWrap(True)
        lay.addWidget(self.lbl)
        bar = QProgressBar()
        bar.setRange(0, 0)                    # «бегущая» полоса: ждём ответ сервера
        bar.setTextVisible(False)
        lay.addWidget(bar)
        hint = QLabel("Это может занять до минуты. Окно закроется само.")
        hint.setObjectName("caption")
        hint.setWordWrap(True)
        lay.addWidget(hint)
        self._thread = _FnThread(fn, self)
        self._thread.done.connect(self._on_done)
        self._started = False

    def showEvent(self, e):
        super().showEvent(e)
        if not self._started:
            self._started = True
            QTimer.singleShot(0, self._thread.start)

    def _on_done(self, result, error):
        self.result_value, self.error, self._finished = result, error, True
        self.accept()

    def reject(self):                         # Esc не должен закрывать окно, пока идёт запрос
        if self._finished:
            super().reject()

    def closeEvent(self, e):
        if self._finished:
            super().closeEvent(e)
        else:
            e.ignore()


def run_busy(parent, text: str, fn):
    """Выполняет fn() в фоне, показывая окно ожидания. Возвращает результат или бросает ту же ошибку.
    Вызывать надо только функции, которые не трогают базу данных и интерфейс (сеть, почта)."""
    dlg = BusyDialog(parent, text, fn)
    dlg.exec()
    dlg._thread.wait(5000)
    if dlg.error is not None:
        raise dlg.error
    return dlg.result_value


def _label(text: str, muted: bool = False, wrap: bool = True) -> QLabel:
    lb = QLabel(text)
    lb.setWordWrap(wrap)
    lb.setTextFormat(Qt.TextFormat.RichText)
    if muted:
        lb.setObjectName("caption")
    return lb


def _set_result(lb: QLabel, ok: bool, text: str) -> None:
    lb.setText(text)
    lb.setStyleSheet(f"color:{theme.T('ok_txt') if ok else theme.T('bad_txt')}; font-weight:600;")
    lb.setVisible(True)


# ---------------------------------------------------------------------------
# Настройка бота: администратор (токен) и сотрудник (код подключения)
# ---------------------------------------------------------------------------

class TelegramBotSetup(QWidget):
    """Две части одной настройки.

    Администратор создаёт бота у @BotFather, вводит токен и получает «код подключения для сотрудников».
    Обычный сотрудник токен не вводит: вставляет этот код один раз и дальше только подключает себя к боту."""

    bot_changed = Signal()

    def __init__(self, cfg: dict, parent=None):
        super().__init__(parent)
        self.cfg = cfg
        self._token = (cfg.get("telegram_token") or "").strip()
        self._username = (cfg.get("telegram_bot_username") or "").strip().lstrip("@")
        role = cfg.get("telegram_role") or ("admin" if self._token else "user")
        v = QVBoxLayout(self)
        v.setContentsMargins(0, 0, 0, 0)
        v.setSpacing(8)
        row = QVBoxLayout()
        self.rb_user = QRadioButton("Я сотрудник: подключаюсь к готовому боту")
        self.rb_admin = QRadioButton("Я администратор: создаю и настраиваю бота")
        row.addWidget(self.rb_user)
        row.addWidget(self.rb_admin)
        v.addLayout(row)
        self.stack = QStackedWidget()
        self.stack.addWidget(self._page_user())
        self.stack.addWidget(self._page_admin())
        v.addWidget(self.stack)
        (self.rb_admin if role == "admin" else self.rb_user).setChecked(True)
        self.rb_user.toggled.connect(lambda *a: self._switch())
        self._switch()
        self._refresh_state()

    # -- состояние
    def token(self) -> str:
        return self._token

    def username(self) -> str:
        return self._username

    def role(self) -> str:
        return "admin" if self.rb_admin.isChecked() else "user"

    def _switch(self):
        self.stack.setCurrentIndex(1 if self.rb_admin.isChecked() else 0)

    def _set_bot(self, token: str, username: str):
        self._token, self._username = token, username
        self.cfg["telegram_token"], self.cfg["telegram_bot_username"] = token, username
        self.cfg["telegram_role"] = self.role()
        self._refresh_state()
        self.bot_changed.emit()

    def _refresh_state(self):
        ok = bool(self._token)
        if ok:
            who = f"@{html.escape(self._username)}" if self._username else "бот"
            self.lbl_user_state.setText(f"✅ Подключено к боту: <b>{who}</b>. Теперь в карточке сотрудника "
                                        "доступны кнопки Telegram.")
        else:
            self.lbl_user_state.setText("Бот пока не подключён.")
        self.btn_forget.setVisible(ok)
        can_share = ok and bool(self._username)
        self.ed_code_out.setText(tg.make_invite_code(self._token, self._username) if can_share else "")
        self.btn_copy_code.setEnabled(can_share)
        self.lbl_code_hint.setVisible(not can_share)

    # -- часть для сотрудника
    def _page_user(self):
        w = QWidget()
        v = QVBoxLayout(w)
        v.setContentsMargins(0, 4, 0, 0)
        v.addWidget(_label(
            "Бота уже создал администратор: вам не нужно создавать его или вводить токен.<br>"
            "1. Попросите администратора скопировать <b>код подключения</b> "
            "(у него: «Настройки → Telegram → Я администратор → Скопировать код»).<br>"
            "2. Вставьте код ниже и нажмите «Подключиться» (делается один раз).<br>"
            "3. В карточке сотрудника нажмите «Пригласить в Telegram» и откройте ссылку на телефоне."))
        form = QFormLayout()
        self.ed_code_in = QLineEdit()
        self.ed_code_in.setPlaceholderText("код подключения вида CT1-…")
        form.addRow("Код подключения:", self.ed_code_in)
        v.addLayout(form)
        row = QHBoxLayout()
        self.btn_join = QPushButton("Подключиться")
        self.btn_join.setObjectName("primary")
        self.btn_join.clicked.connect(lambda *a: self._join())
        self.btn_forget = QPushButton("Отключиться от бота")
        self.btn_forget.clicked.connect(lambda *a: self._forget())
        row.addWidget(self.btn_join)
        row.addWidget(self.btn_forget)
        row.addStretch(1)
        v.addLayout(row)
        self.lbl_user_state = _label("")
        v.addWidget(self.lbl_user_state)
        self.lbl_user_res = _label("")
        self.lbl_user_res.setVisible(False)
        v.addWidget(self.lbl_user_res)
        return w

    def _join(self):
        try:
            token, user = tg.parse_invite_code(self.ed_code_in.text())
        except ValueError as e:
            _set_result(self.lbl_user_res, False, str(e))
            return
        try:
            me = run_busy(self, "Проверяю бота в Telegram…", lambda: tg.get_me(token))
        except Exception as e:                                  # noqa: BLE001
            _set_result(self.lbl_user_res, False, tg.explain_error(e))
            return
        self.ed_code_in.clear()
        self.ed_token.blockSignals(True)
        self.ed_token.setText(token)
        self.ed_token.blockSignals(False)
        self._set_bot(token, me.get("username") or user)
        _set_result(self.lbl_user_res, True, f"✔ Подключено к боту @{self._username}")

    def _forget(self):
        self.ed_token.blockSignals(True)
        self.ed_token.clear()
        self.ed_token.blockSignals(False)
        self._set_bot("", "")
        self.lbl_user_res.setVisible(False)
        self.lbl_bot.setVisible(False)

    # -- часть для администратора
    def _page_admin(self):
        w = QWidget()
        v = QVBoxLayout(w)
        v.setContentsMargins(0, 4, 0, 0)
        v.addWidget(_label(
            "<b>Один раз на всю организацию.</b><br>"
            "1. В Telegram найдите <b>@BotFather</b> и отправьте ему <code>/newbot</code>.<br>"
            "2. Придумайте имя и логин бота (логин заканчивается на <code>bot</code>).<br>"
            "3. BotFather пришлёт <b>токен</b> вида <code>123456:ABC…</code>. Вставьте его ниже и нажмите "
            "«Проверить бота».<br>"
            "4. Скопируйте <b>код подключения</b> и отправьте его сотрудникам: им токен вводить не нужно."))
        form = QFormLayout()
        self.ed_token = QLineEdit(self._token)
        self.ed_token.setPlaceholderText("токен бота от @BotFather")
        form.addRow("Токен бота:", password_field(self.ed_token))
        v.addLayout(form)
        row = QHBoxLayout()
        self.btn_bot = QPushButton("Проверить бота")
        self.btn_bot.clicked.connect(lambda *a: self._check_bot())
        row.addWidget(self.btn_bot)
        row.addStretch(1)
        v.addLayout(row)
        self.lbl_bot = _label(f"Бот: @{self._username}" if self._username else "")
        self.lbl_bot.setVisible(bool(self._username))
        v.addWidget(self.lbl_bot)
        v.addWidget(_label("Код подключения для сотрудников:", muted=True))
        crow = QHBoxLayout()
        self.ed_code_out = QLineEdit()
        self.ed_code_out.setReadOnly(True)
        self.ed_code_out.setPlaceholderText("код появится после проверки бота")
        self.btn_copy_code = QPushButton("Скопировать код")
        self.btn_copy_code.clicked.connect(lambda *a: self._copy_code())
        crow.addWidget(self.ed_code_out, 1)
        crow.addWidget(self.btn_copy_code)
        v.addLayout(crow)
        self.lbl_code_hint = _label("Нажмите «Проверить бота»: программа узнает логин бота и составит код.")
        v.addWidget(self.lbl_code_hint)
        v.addWidget(_label("Код содержит токен бота: передавайте его только своим сотрудникам и не публикуйте. "
                           "Если код попал не туда, у @BotFather выполните <code>/revoke</code> и раздайте новый.",
                           muted=True))
        self.ed_token.textChanged.connect(lambda *a: self._token_edited())
        return w

    def _token_edited(self):
        t = self.ed_token.text().strip()
        if t != self._token:
            self._token, self._username = t, ""
            self.lbl_bot.setVisible(False)
            self._refresh_state()

    def _check_bot(self):
        token = self.ed_token.text().strip()
        if not token:
            _set_result(self.lbl_bot, False, "Вставьте токен бота.")
            return
        try:
            me = run_busy(self, "Проверяю бота в Telegram…", lambda: tg.get_me(token))
        except Exception as e:                                  # noqa: BLE001
            _set_result(self.lbl_bot, False, tg.explain_error(e))
            return
        self._set_bot(token, me.get("username") or "")
        _set_result(self.lbl_bot, True, f"✔ Бот найден: @{self._username}")

    def _copy_code(self):
        code = self.ed_code_out.text()
        if not code:
            return
        try:
            QApplication.clipboard().setText(code)
        except Exception:                                       # noqa: BLE001
            pass
        _set_result(self.lbl_bot, True, "✔ Код скопирован. Отправьте его сотрудникам (письмо, мессенджер).")


# ---------------------------------------------------------------------------
# Панель привязки сотрудника к Telegram
# ---------------------------------------------------------------------------

class TelegramBindPanel(QFrame):
    """Статус и кнопки: пригласить сотрудника в бота, проверить подключение, отправить тест, отвязать."""

    changed = Signal()

    def __init__(self, db, cfg: dict, emp_id: int, parent=None):
        super().__init__(parent)
        self.db, self.cfg, self.emp_id = db, cfg, emp_id
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(6)
        self.lbl_status = _label("")
        self.lbl_result = _label("")
        self.lbl_result.setVisible(False)
        self.ed_link = QLineEdit()
        self.ed_link.setReadOnly(True)
        self.ed_link.setVisible(False)
        row = QGridLayout()           # две строки по две кнопки: подписи не обрезаются при крупном шрифте
        row.setHorizontalSpacing(8)
        row.setVerticalSpacing(6)
        self.btn_invite = QPushButton("Пригласить в Telegram")
        self.btn_check = QPushButton("Проверить подключение")
        self.btn_test = QPushButton("Тестовое сообщение")
        self.btn_unlink = QPushButton("Отвязать")
        for i, b in enumerate((self.btn_invite, self.btn_check, self.btn_test, self.btn_unlink)):
            row.addWidget(b, i // 2, i % 2)
        lay.addWidget(self.lbl_status)
        lay.addLayout(row)
        lay.addWidget(self.ed_link)
        lay.addWidget(self.lbl_result)
        self.btn_invite.clicked.connect(lambda *a: self.invite())
        self.btn_check.clicked.connect(lambda *a: self.check())
        self.btn_test.clicked.connect(lambda *a: self.test())
        self.btn_unlink.clicked.connect(lambda *a: self.unlink())
        self.refresh()

    # -- состояние
    def _emp(self):
        return self.db.employee(self.emp_id)

    def _token(self) -> str:
        return (self.cfg.get("telegram_token") or "").strip()

    def refresh(self):
        emp = self._emp()
        chat = (emp["telegram_chat_id"] or "") if emp else ""
        waiting = bool(emp and emp["tg_code"]) and not chat
        if not self._token():
            self.lbl_status.setText("Telegram не настроен. Откройте «Настройки → Telegram», выберите «Я сотрудник» "
                                    "и вставьте код подключения, который даст администратор.")
        elif chat:
            self.lbl_status.setText(f"✅ Подключён: <b>{html.escape(emp['tg_name'] or chat)}</b>")
        elif waiting:
            self.lbl_status.setText("⏳ Ждём: сотруднику нужно открыть ссылку-приглашение и нажать "
                                    "«Запустить». Подключение произойдёт автоматически.")
        else:
            self.lbl_status.setText("Telegram не подключён.")
        has_tok = bool(self._token())
        self.btn_invite.setEnabled(has_tok and not chat)
        self.btn_check.setEnabled(has_tok and waiting)
        self.btn_test.setEnabled(has_tok and bool(chat))
        self.btn_unlink.setEnabled(bool(chat or waiting))

    # -- действия
    def _bot_username(self) -> str:
        name = (self.cfg.get("telegram_bot_username") or "").strip()
        if not name:
            token = self._token()
            name = run_busy(self, "Связываюсь с Telegram…", lambda: tg.get_me(token).get("username") or "")
            self.cfg["telegram_bot_username"] = name
            save_config(self.cfg)
        return name

    def invite(self):
        try:
            bot = self._bot_username()
            emp = self._emp()
            code = (emp["tg_code"] if emp else "") or tg.new_code()
            self.db.set_employee_tg_code(self.emp_id, code)
            link = tg.invite_link(bot, code)
        except Exception as e:                                  # noqa: BLE001
            _set_result(self.lbl_result, False, tg.explain_error(e))
            return
        self.ed_link.setText(link)
        self.ed_link.setVisible(True)
        try:
            QApplication.clipboard().setText(link)
        except Exception:                                       # noqa: BLE001
            pass
        _open_url(link)
        _set_result(self.lbl_result, True,
                    "Ссылка скопирована и открыта. Сотруднику: нажмите «Запустить» (Start) в чате с ботом.")
        self.refresh()
        self.changed.emit()

    def check(self):
        emp = self._emp()
        try:
            token, code = self._token(), (emp["tg_code"] if emp else "")
            m = run_busy(self, "Проверяю подключение в Telegram…",
                         lambda: tg.match_code(tg.find_starts(token), code))
        except Exception as e:                                  # noqa: BLE001
            _set_result(self.lbl_result, False, tg.explain_error(e))
            return
        if not m:
            _set_result(self.lbl_result, False,
                        "Пока не видно. Откройте ссылку, нажмите «Запустить» в Telegram и повторите проверку.")
            return
        self.db.set_employee_telegram(self.emp_id, m["chat_id"], m["name"])
        try:
            token, chat, hello = self._token(), m["chat_id"], tg.welcome_text(emp["name"])
            run_busy(self, "Отправляю приветствие…", lambda: tg.send_message(token, chat, hello))
        except Exception as e:                                  # noqa: BLE001
            log_error(f"Приветствие в Telegram: {e}")
        _set_result(self.lbl_result, True, f"Подключено: {m['name']}")
        self.refresh()
        self.changed.emit()

    def test(self):
        emp = self._emp()
        try:
            token, chat = self._token(), emp["telegram_chat_id"]
            run_busy(self, "Отправляю тестовое сообщение…", lambda: tg.send_message(
                token, chat, "🔔 Проверка связи: уведомления из программы учёта удостоверений работают."))
        except Exception as e:                                  # noqa: BLE001
            _set_result(self.lbl_result, False, tg.explain_error(e))
            return
        _set_result(self.lbl_result, True, "Тестовое сообщение отправлено.")

    def unlink(self):
        self.db.set_employee_telegram(self.emp_id, "", "")
        self.db.set_employee_tg_code(self.emp_id, "")
        self.ed_link.setVisible(False)
        self.lbl_result.setVisible(False)
        self.refresh()
        self.changed.emit()


# ---------------------------------------------------------------------------
# Мастер первого запуска
# ---------------------------------------------------------------------------

class FirstRunWizard(QDialog):
    """Пошаговая настройка для неопытного пользователя: кто вы -> почта -> Telegram -> удостоверение."""

    STEPS = ["Начало", "О вас", "Почта", "Telegram", "Удостоверение", "Готово"]

    def __init__(self, parent, db, cfg: dict, add_cert_cb=None, big_font_cb=None):
        super().__init__(parent)
        self.db, self.cfg = db, cfg
        self.add_cert_cb = add_cert_cb          # функция(emp_id) -> bool: открыть окно удостоверения
        self.big_font_cb = big_font_cb
        self.emp_id = 0
        self.certs_added = 0
        self.mail_ok = False
        self.setWindowTitle("Первоначальная настройка")
        self.setMinimumSize(660, 540)
        self.setModal(True)

        root = QVBoxLayout(self)
        root.setSpacing(10)
        self.lbl_step = _label("", muted=True)
        root.addWidget(self.lbl_step)
        self.stack = QStackedWidget()
        root.addWidget(self.stack, 1)
        for build in (self._p_welcome, self._p_me, self._p_mail, self._p_tg, self._p_cert, self._p_done):
            self.stack.addWidget(build())

        foot = QHBoxLayout()
        self.btn_skip = QPushButton("Пропустить настройку")
        self.btn_back = QPushButton("Назад")
        self.btn_next = QPushButton("Далее")
        self.btn_next.setObjectName("primary")
        foot.addWidget(self.btn_skip)
        foot.addStretch(1)
        foot.addWidget(self.btn_back)
        foot.addWidget(self.btn_next)
        root.addLayout(foot)
        self.btn_skip.clicked.connect(lambda *a: self._skip())
        self.btn_back.clicked.connect(lambda *a: self._go(self.stack.currentIndex() - 1))
        self.btn_next.clicked.connect(lambda *a: self._next())
        self._go(0)

    # -- страницы
    def _page(self, title: str):
        w = QWidget()
        v = QVBoxLayout(w)
        v.setSpacing(10)
        t = QLabel(title)
        t.setStyleSheet("font-size:20px; font-weight:700;")
        v.addWidget(t)
        return w, v

    def _p_welcome(self):
        w, v = self._page("Добро пожаловать!")
        v.addWidget(_label(
            "Программа напомнит вам и руководителям, когда у вашего удостоверения подходит срок, "
            "и отправит письмо (и сообщение в Telegram) заранее. Настройка займёт пару минут: "
            "четыре коротких шага. Любой шаг можно пропустить и вернуться к нему позже в "
            "«Настройках»."))
        v.addStretch(1)
        return w

    def _p_me(self):
        w, v = self._page("Кто вы?")
        v.addWidget(_label("Укажите ваши данные. Письма о сроках будут приходить на этот адрес."))
        form = QFormLayout()
        form.setSpacing(10)
        self.ed_name = QLineEdit()
        self.ed_name.setPlaceholderText("Фамилия Имя Отчество, должность")
        self.ed_email = QLineEdit()
        self.ed_email.setPlaceholderText("ivanov@yandex.ru")
        form.addRow("ФИО:", self.ed_name)
        form.addRow("Ваш e-mail:", self.ed_email)
        v.addLayout(form)
        v.addWidget(_label("Лучше указать рабочую или личную почту, к которой у вас есть доступ: "
                           "с неё же программа будет отправлять письма.", muted=True))
        self.lbl_me_err = _label("")
        self.lbl_me_err.setVisible(False)
        v.addWidget(self.lbl_me_err)
        v.addStretch(1)
        return w

    def _p_mail(self):
        w, v = self._page("Почта")
        self.lbl_provider = _label("")
        v.addWidget(self.lbl_provider)
        form = QFormLayout()
        form.setSpacing(10)
        self.ed_pass = QLineEdit()
        self.ed_pass.setEchoMode(QLineEdit.EchoMode.Password)
        self.ed_pass.setPlaceholderText("пароль приложения")
        form.addRow("Пароль приложения:", password_field(self.ed_pass))
        v.addLayout(form)
        row = QHBoxLayout()
        self.btn_howto = QPushButton("Как получить пароль")
        self.btn_howto.clicked.connect(lambda *a: self._open_howto())
        self.btn_mail_test = QPushButton("Проверить почту")
        self.btn_mail_test.clicked.connect(lambda *a: self._test_mail())
        row.addWidget(self.btn_howto)
        row.addWidget(self.btn_mail_test)
        row.addStretch(1)
        v.addLayout(row)
        self.lbl_mail_res = _label("")
        self.lbl_mail_res.setVisible(False)
        v.addWidget(self.lbl_mail_res)

        self.cb_adv = QCheckBox("Дополнительные настройки сервера")
        v.addWidget(self.cb_adv)
        self.adv = QWidget()
        af = QFormLayout(self.adv)
        self.ed_host = QLineEdit()
        self.sp_port = QSpinBox()
        self.sp_port.setRange(1, 65535)
        self.cb_ssl = QCheckBox("SSL (порт 465). Без SSL используется порт 587")
        af.addRow("SMTP-сервер:", self.ed_host)
        af.addRow("Порт:", self.sp_port)
        af.addRow("", self.cb_ssl)
        self.adv.setVisible(False)
        self.cb_adv.toggled.connect(self.adv.setVisible)
        v.addWidget(self.adv)
        v.addStretch(1)
        return w

    def _p_tg(self):
        w, v = self._page("Telegram (по желанию)")
        v.addWidget(_label("Кроме письма уведомление придёт и в Telegram: так его проще не пропустить. "
                           "Выберите свою роль. Если Telegram не нужен, нажмите «Далее»."))
        self.tg_setup = TelegramBotSetup(self.cfg)
        self.tg_setup.bot_changed.connect(self._rebuild_tg_panel)
        v.addWidget(self.tg_setup)
        self.tg_holder = QVBoxLayout()
        v.addLayout(self.tg_holder)
        self.tg_panel = None
        v.addStretch(1)
        return w

    def _p_cert(self):
        w, v = self._page("Ваше первое удостоверение")
        v.addWidget(_label("Добавьте удостоверение, срок которого нужно контролировать: название, дату "
                           "выдачи и срок действия. Остальные можно добавить потом в главном окне."))
        self.btn_add_cert = QPushButton("Добавить удостоверение…")
        self.btn_add_cert.setObjectName("primary")
        self.btn_add_cert.clicked.connect(lambda *a: self._add_cert())
        v.addWidget(self.btn_add_cert, 0, Qt.AlignmentFlag.AlignLeft)
        self.lbl_certs = _label("")
        v.addWidget(self.lbl_certs)
        v.addStretch(1)
        return w

    def _p_done(self):
        w, v = self._page("Всё готово")
        self.lbl_summary = _label("")
        v.addWidget(self.lbl_summary)
        self.cb_big = QCheckBox("Увеличить текст и кнопки (удобнее читать; вступит в силу после перезапуска)")
        self.cb_big.setChecked(str(self.cfg.get("ui_scale", "1.0")) not in ("auto", "", "1.0") or bool(self.cfg.get("big_font")))
        v.addWidget(self.cb_big)
        v.addWidget(_label("Программа работает в фоне и сворачивается в значок у часов. Закрытие окна "
                           "крестиком не выключает её: так напоминания придут вовремя.", muted=True))
        v.addStretch(1)
        return w

    # -- навигация
    def _go(self, idx: int):
        idx = max(0, min(idx, self.stack.count() - 1))
        self.stack.setCurrentIndex(idx)
        self.lbl_step.setText(f"Шаг {idx + 1} из {self.stack.count()}: {self.STEPS[idx]}")
        last = idx == self.stack.count() - 1
        self.btn_back.setVisible(idx > 0)
        self.btn_skip.setVisible(not last)
        self.btn_next.setText("Начать работу" if last else ("Начать" if idx == 0 else "Далее"))
        if idx == 2:
            self._enter_mail()
        elif idx == 3:
            self._enter_tg()
        elif idx == 4:
            self._refresh_certs()
        elif last:
            self._enter_done()

    def _next(self):
        i = self.stack.currentIndex()
        if i == 1 and not self._leave_me():
            return
        if i == 2 and not self._leave_mail():
            return
        if i == 3:
            self._leave_tg()
        if i == self.stack.count() - 1:
            self._finish()
            return
        self._go(i + 1)

    def _skip(self):
        if QMessageBox.question(
                self, APP_TITLE, "Пропустить настройку? Её можно пройти позже: «Справка → Мастер настройки».",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No) == QMessageBox.StandardButton.Yes:
            self.cfg["wizard_done"] = True
            save_config(self.cfg)
            self.reject()

    def _finish(self):
        self.cfg["wizard_done"] = True
        before = str(self.cfg.get("ui_scale", "1.0"))
        if self.cb_big.isChecked():
            if before in ("auto", "", "1.0"):
                self.cfg["ui_scale"] = "1.25"
        elif before not in ("auto", "", "1.0"):
            self.cfg["ui_scale"] = "1.0"
        self.cfg["big_font"] = False
        save_config(self.cfg)
        if before != str(self.cfg["ui_scale"]) and self.big_font_cb:
            self.big_font_cb()
        self.accept()

    # -- шаг «О вас»
    def _leave_me(self) -> bool:
        name = " ".join(self.ed_name.text().split())
        email = self.ed_email.text().strip()
        if not name:
            _set_result(self.lbl_me_err, False, "Введите ваше ФИО.")
            return False
        if not looks_like_email(email):
            _set_result(self.lbl_me_err, False, "Проверьте адрес почты: он должен выглядеть как name@site.ru")
            return False
        self.lbl_me_err.setVisible(False)
        emp = next((e for e in self.db.employees()
                    if email.lower() in [x.lower() for x in split_emails(e["email"] or "")]), None)
        if emp:
            self.emp_id = emp["id"]
            self.db.update_employee(self.emp_id, name, email)
        else:
            self.emp_id = self.db.add_employee(name, email)
        self.cfg["smtp_user"] = self.cfg["from_addr"] = email
        prov = detect_provider(email)
        if prov:
            self.cfg.update(smtp_host=prov["host"], smtp_port=prov["port"], use_ssl=prov["ssl"])
        save_config(self.cfg)
        return True

    # -- шаг «Почта»
    def _enter_mail(self):
        email = self.cfg.get("from_addr") or ""
        prov = detect_provider(email)
        if prov:
            self.lbl_provider.setText(f"Почтовая служба определена автоматически: <b>{prov['name']}</b>.<br>"
                                      f"{prov['help']}")
            self.btn_howto.setVisible(bool(prov["url"]))
            self.cb_adv.setChecked(False)
        else:
            self.lbl_provider.setText("Не удалось определить почтовую службу по адресу. Укажите адрес "
                                      "SMTP-сервера и порт (их можно узнать в справке вашей почты "
                                      "или у администратора) и пароль.")
            self.btn_howto.setVisible(False)
            self.cb_adv.setChecked(True)
        self.ed_host.setText(self.cfg.get("smtp_host", ""))
        self.sp_port.setValue(int(self.cfg.get("smtp_port") or 465))
        self.cb_ssl.setChecked(bool(self.cfg.get("use_ssl", True)))
        if not self.ed_pass.text():
            self.ed_pass.setText(self.cfg.get("smtp_password", ""))

    def _open_howto(self):
        prov = detect_provider(self.cfg.get("from_addr") or "")
        if prov and prov["url"]:
            _open_url(prov["url"])

    def _store_mail(self):
        self.cfg.update(smtp_host=self.ed_host.text().strip(), smtp_port=self.sp_port.value(),
                        use_ssl=self.cb_ssl.isChecked(), smtp_password=self.ed_pass.text())
        save_config(self.cfg)

    def _test_mail(self):
        self._store_mail()
        if not self.cfg.get("smtp_host") or not self.ed_pass.text():
            _set_result(self.lbl_mail_res, False, "Введите пароль приложения.")
            return
        to = [self.cfg.get("from_addr")]
        try:
            cfg = dict(self.cfg)
            run_busy(self, "Отправляю тестовое письмо…", lambda: send_email(
                cfg, to, "Проверка почты — учёт удостоверений",
                "Почта настроена правильно. Это тестовое письмо можно удалить."))
        except Exception as e:                                  # noqa: BLE001
            self.mail_ok = False
            _set_result(self.lbl_mail_res, False, explain_mail_error(e))
            return
        self.mail_ok = True
        _set_result(self.lbl_mail_res, True, f"✔ Письмо отправлено на {to[0]}. Проверьте входящие.")

    def _leave_mail(self) -> bool:
        self._store_mail()
        if self.mail_ok:
            return True
        r = QMessageBox.question(
            self, APP_TITLE, "Почта ещё не проверена. Без работающей почты письма отправляться не будут.\n\n"
            "Продолжить без проверки?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No, QMessageBox.StandardButton.No)
        return r == QMessageBox.StandardButton.Yes

    # -- шаг «Telegram»
    def _enter_tg(self):
        self._rebuild_tg_panel()

    def _rebuild_tg_panel(self):
        if self.tg_panel is not None:
            self.tg_panel.setParent(None)
            self.tg_panel.deleteLater()
            self.tg_panel = None
        if self.emp_id and self.tg_setup.token():
            self.tg_panel = QWidget()
            lay = QVBoxLayout(self.tg_panel)
            lay.setContentsMargins(0, 0, 0, 0)
            lay.addWidget(_label("<b>Подключить Telegram вам лично:</b>"))
            lay.addWidget(TelegramBindPanel(self.db, self.cfg, self.emp_id))
            self.tg_holder.addWidget(self.tg_panel)

    def _leave_tg(self):
        self.cfg["telegram_token"] = self.tg_setup.token()
        self.cfg["telegram_bot_username"] = self.tg_setup.username()
        self.cfg["telegram_role"] = self.tg_setup.role()
        save_config(self.cfg)

    # -- шаг «Удостоверение»
    def _add_cert(self):
        if self.add_cert_cb and self.emp_id and self.add_cert_cb(self.emp_id):
            self.certs_added += 1
        self._refresh_certs()

    def _refresh_certs(self):
        n = len(self.db.certs(self.emp_id)) if self.emp_id else 0
        self.lbl_certs.setText(f"Добавлено удостоверений: <b>{n}</b>" if n else
                               "Пока ни одного. Этот шаг можно пропустить.")
        self.btn_add_cert.setText("Добавить ещё одно…" if n else "Добавить удостоверение…")

    # -- итог
    def _enter_done(self):
        emp = self.db.employee(self.emp_id) if self.emp_id else None
        n = len(self.db.certs(self.emp_id)) if self.emp_id else 0
        tg_on = bool(emp and (emp["telegram_chat_id"] or ""))
        lines = [
            f"{'✅' if self.cfg.get('from_addr') else '⬜'} Вы: <b>{html.escape(emp['name']) if emp else 'не указано'}</b>",
            f"{'✅' if self.mail_ok else '⚠️'} Почта: {'проверена' if self.mail_ok else 'не проверена (можно в «Настройки → Почта»)'}",
            f"{'✅' if tg_on else '⬜'} Telegram: {'подключён' if tg_on else 'не подключён'}",
            f"{'✅' if n else '⬜'} Удостоверений: {n}",
        ]
        self.lbl_summary.setText("<br>".join(lines))
