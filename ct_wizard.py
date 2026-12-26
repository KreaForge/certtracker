# -*- coding: utf-8 -*-
"""Мастер первого запуска и панель привязки сотрудника к Telegram (интерфейс на Qt).

Модуль не зависит от cert_tracker.py: нужные действия (например, добавить удостоверение)
передаются в виде функций, поэтому его можно проверять отдельно."""

import html
import os

from PySide6.QtCore import QUrl, Qt, Signal
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QApplication, QCheckBox, QDialog, QFileDialog, QFormLayout, QFrame, QGridLayout, QHBoxLayout, QLabel,
    QLineEdit, QMessageBox, QPushButton, QSpinBox, QStackedWidget, QVBoxLayout, QWidget
)

import ct_telegram as tg
import ct_theme as theme
from ct_core import APP_TITLE, import_shared_settings, log_error, save_config, split_emails
from ct_mail import detect_provider, explain_mail_error, looks_like_email, send_email

OK_COLOR, BAD_COLOR, MUTED = "#1E7B4F", "#C62828", "#6B7280"


def _open_url(url: str) -> None:
    try:
        QDesktopServices.openUrl(QUrl(url))
    except Exception as e:                                      # noqa: BLE001
        log_error(f"Не удалось открыть ссылку {url}: {e}")


class _Busy:
    """Курсор ожидания на время сетевого запроса."""

    def __enter__(self):
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        QApplication.processEvents()

    def __exit__(self, *a):
        QApplication.restoreOverrideCursor()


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
            self.lbl_status.setText("Telegram не настроен: токен бота вводится в «Настройки → Telegram» "
                                    "(или загружается из файла настроек администратора).")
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
            name = tg.get_me(self._token()).get("username") or ""
            self.cfg["telegram_bot_username"] = name
            save_config(self.cfg)
        return name

    def invite(self):
        try:
            with _Busy():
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
            with _Busy():
                m = tg.match_code(tg.find_starts(self._token()), emp["tg_code"] if emp else "")
        except Exception as e:                                  # noqa: BLE001
            _set_result(self.lbl_result, False, tg.explain_error(e))
            return
        if not m:
            _set_result(self.lbl_result, False,
                        "Пока не видно. Откройте ссылку, нажмите «Запустить» в Telegram и повторите проверку.")
            return
        self.db.set_employee_telegram(self.emp_id, m["chat_id"], m["name"])
        try:
            tg.send_message(self._token(), m["chat_id"], tg.welcome_text(emp["name"]))
        except Exception as e:                                  # noqa: BLE001
            log_error(f"Приветствие в Telegram: {e}")
        _set_result(self.lbl_result, True, f"Подключено: {m['name']}")
        self.refresh()
        self.changed.emit()

    def test(self):
        emp = self._emp()
        try:
            with _Busy():
                tg.send_message(self._token(), emp["telegram_chat_id"],
                                "🔔 Проверка связи: уведомления из программы учёта удостоверений работают.")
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
        v.addSpacing(8)
        v.addWidget(_label("Если администратор дал вам <b>файл настроек</b>, загрузите его: адрес почтового "
                           "сервера, получатели и Telegram заполнятся сами.", muted=True))
        self.btn_load = QPushButton("Загрузить файл настроек…")
        self.btn_load.clicked.connect(lambda *a: self._load_settings())
        v.addWidget(self.btn_load, 0, Qt.AlignmentFlag.AlignLeft)
        self.lbl_loaded = _label("")
        self.lbl_loaded.setVisible(False)
        v.addWidget(self.lbl_loaded)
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
        form.addRow("Пароль приложения:", self.ed_pass)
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
                           "Если Telegram не нужен или токена бота нет, нажмите «Далее»."))
        form = QFormLayout()
        self.ed_token = QLineEdit()
        self.ed_token.setPlaceholderText("токен бота (выдаёт администратор)")
        form.addRow("Токен бота:", self.ed_token)
        v.addLayout(form)
        row = QHBoxLayout()
        self.btn_bot = QPushButton("Проверить бота")
        self.btn_bot.clicked.connect(lambda *a: self._check_bot())
        row.addWidget(self.btn_bot)
        row.addStretch(1)
        v.addLayout(row)
        self.lbl_bot = _label("")
        self.lbl_bot.setVisible(False)
        v.addWidget(self.lbl_bot)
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
        self.cb_big = QCheckBox("Крупный шрифт (удобнее читать; вступит в силу после перезапуска)")
        self.cb_big.setChecked(bool(self.cfg.get("big_font")))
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
        was = bool(self.cfg.get("big_font"))
        self.cfg["big_font"] = self.cb_big.isChecked()
        save_config(self.cfg)
        if was != self.cfg["big_font"] and self.big_font_cb:
            self.big_font_cb()
        self.accept()

    # -- шаг «Начало»
    def _load_settings(self):
        path, _ = QFileDialog.getOpenFileName(self, "Файл настроек", "", "Файл настроек (*.json)")
        if not path:
            return
        try:
            applied = import_shared_settings(path, self.cfg)
        except Exception as e:                                  # noqa: BLE001
            _set_result(self.lbl_loaded, False, f"Не удалось прочитать файл: {e}")
            return
        save_config(self.cfg)
        _set_result(self.lbl_loaded, True, f"✔ Настройки загружены ({len(applied)} параметров).")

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
            with _Busy():
                send_email(self.cfg, to, "Проверка почты — учёт удостоверений",
                           "Почта настроена правильно. Это тестовое письмо можно удалить.")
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
        self.ed_token.setText(self.cfg.get("telegram_token", ""))
        self._rebuild_tg_panel()

    def _rebuild_tg_panel(self):
        if self.tg_panel is not None:
            self.tg_panel.setParent(None)
            self.tg_panel.deleteLater()
            self.tg_panel = None
        if self.emp_id and self.ed_token.text().strip():
            self.cfg["telegram_token"] = self.ed_token.text().strip()
            self.tg_panel = TelegramBindPanel(self.db, self.cfg, self.emp_id)
            self.tg_holder.addWidget(self.tg_panel)

    def _check_bot(self):
        token = self.ed_token.text().strip()
        if not token:
            _set_result(self.lbl_bot, False, "Вставьте токен бота.")
            return
        try:
            with _Busy():
                me = tg.get_me(token)
        except Exception as e:                                  # noqa: BLE001
            _set_result(self.lbl_bot, False, tg.explain_error(e))
            return
        self.cfg["telegram_token"] = token
        self.cfg["telegram_bot_username"] = me.get("username") or ""
        save_config(self.cfg)
        _set_result(self.lbl_bot, True, f"✔ Бот найден: @{me.get('username')}")
        self._rebuild_tg_panel()

    def _leave_tg(self):
        token = self.ed_token.text().strip()
        if token != (self.cfg.get("telegram_token") or ""):
            self.cfg["telegram_token"] = token
            self.cfg["telegram_bot_username"] = ""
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
