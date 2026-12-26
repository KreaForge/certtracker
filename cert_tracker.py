# -*- coding: utf-8 -*-
"""
Трекер служебных удостоверений.
Итоговая версия с исправлением stabilitи, отчётами, шаблонами,
интерактивными датами и защитой от случайных удалений.
"""

import base64
import calendar
import csv
import hashlib
import html as html_lib
import json
import os
import re
import shutil
import smtplib
import socket
import math
import threading
import time
import sqlite3
import subprocess
import sys
import traceback
import urllib.request
from datetime import date, datetime, timedelta
from email.message import EmailMessage
from email.utils import formatdate

try:
    import winreg
except ImportError:  # не Windows
    winreg = None

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    HAS_OPENPYXL = True
except Exception:
    HAS_OPENPYXL = False

# ---------------------------------------------------------------------------
# Две редакции одной программы:
#   * основная: Python 3.12 + PySide6 (Qt 6), Windows 10 (1809+) и 11;
#   * для старых систем: Python 3.8 + PySide2 (Qt 5.15), Windows 7 SP1, 8, 8.1 и старые Windows 10.
# Код написан под PySide6; для PySide2 ниже подставляются совместимые имена.
# ---------------------------------------------------------------------------
try:
    import PySide6  # noqa: F401
    QT_BINDING = "PySide6"
except ImportError:
    QT_BINDING = "PySide2"
    from PySide2 import QtCore as _qc, QtGui as _qg, QtWidgets as _qw
    import PySide2 as _pyside2
    sys.modules["PySide6"] = _pyside2
    sys.modules["PySide6.QtCore"] = _qc
    sys.modules["PySide6.QtGui"] = _qg
    sys.modules["PySide6.QtWidgets"] = _qw
    _qg.QAction = _qw.QAction            # в Qt 6 эти классы переехали из QtWidgets в QtGui
    _qg.QShortcut = _qw.QShortcut
    for _cls in (_qw.QApplication, _qw.QDialog, _qw.QMenu, _qc.QEventLoop):
        if not hasattr(_cls, "exec"):
            try:
                _cls.exec = _cls.exec_
            except (TypeError, AttributeError):
                pass

# Логика без интерфейса вынесена в отдельные модули (их же проверяют автотесты в папке tests).
# Импортируются после подстановки PySide2, чтобы модуль ct_core верно определил редакцию.
from ct_core import *                                           # noqa: F401,F403
from ct_reports import *                                        # noqa: F401,F403
from ct_mail import *                                           # noqa: F401,F403
from ct_import import *                                         # noqa: F401,F403
from ct_update import *                                         # noqa: F401,F403

# Сертификаты: на не обновлявшихся Windows 7/8 в системном хранилище нет новых корневых
# сертификатов, и проверка https (GitHub, почта) падает. Добавляем набор certifi.
try:
    import certifi
    os.environ.setdefault("SSL_CERT_FILE", certifi.where())
except Exception:
    pass

from PySide6.QtCore import (
    QDate, QEvent, QUrl, QObject, QPointF, QProcess, QProcessEnvironment, QPropertyAnimation, QRectF,
    QSize, QThread, QTimer, QVariantAnimation, Qt, Signal
)
from PySide6.QtGui import (
    QAction, QBrush, QColor, QFont, QIcon, QKeySequence, QLinearGradient, QPainter,
    QPainterPath, QPen, QPixmap, QRadialGradient, QShortcut
)
from PySide6.QtWidgets import (
    QApplication, QAbstractItemView, QCalendarWidget, QCheckBox, QComboBox,
    QDateEdit, QDialog, QDialogButtonBox, QFileDialog, QFormLayout, QFrame,
    QHBoxLayout, QHeaderView, QLabel, QLineEdit, QListWidget, QListWidgetItem,
    QMainWindow, QMenu, QMessageBox, QPushButton, QRadioButton, QSpinBox,
    QSystemTrayIcon, QTableWidget, QTableWidgetItem, QTabWidget, QVBoxLayout,
    QWidget, QButtonGroup, QGraphicsDropShadowEffect, QStyle, QStyledItemDelegate,
    QStyleOptionViewItem, QProgressBar, QTextEdit, QScrollArea
)

from ct_wizard import FirstRunWizard, TelegramBindPanel
import ct_telegram as tg
import ct_theme as theme


def TC(key: str) -> QColor:
    """Цвет текущей темы как QColor."""
    v = theme.T(key)
    return QColor(*v) if isinstance(v, tuple) else QColor(v)


def pill(st: str):
    """(фон, текст, точка) плашки статуса в текущей теме."""
    return theme.T("pill_" + st)

UI_SCALE = 1.0      # 1.25 при включённом «крупном шрифте»; задаётся при запуске


def S(n: float) -> int:
    """Размер в пикселях с учётом крупного шрифта."""
    return int(round(n * UI_SCALE))


def ev_pos(e):
    """Координаты события мыши в окне: Qt 6 даёт position(), Qt 5 только localPos()."""
    return e.position() if hasattr(e, "position") else e.localPos()


# Репозиторий GitHub с релизами для автообновления, формат "владелец/репозиторий".
# Впишите его здесь перед сборкой, чтобы обновления работали у всех без настройки.
# Редакция для Windows 7/8 берёт обновления из отдельного репозитория.
ID_ROLE = Qt.ItemDataRole.UserRole + 1


ACCENT = "#4C6FFF"
STATUS_ROLE = Qt.ItemDataRole.UserRole + 5
RATIO_ROLE = Qt.ItemDataRole.UserRole + 6
# фон плашки, цвет текста, цвет точки


# ---------------------------------------------------------------------------
# Пути и конфигурация
# ---------------------------------------------------------------------------


os.makedirs(BACKUP_DIR, exist_ok=True)


# ---------------------------------------------------------------------------
# Даты, статусы, периоды
# ---------------------------------------------------------------------------


def qdate_to_date(qd: QDate) -> date:
    return date(qd.year(), qd.month(), qd.day())


def date_to_qdate(d: date) -> QDate:
    return QDate(d.year, d.month, d.day)


# ---------------------------------------------------------------------------
# База данных
# ---------------------------------------------------------------------------


# ---------------------------------------------------------------------------
# Почта
# ---------------------------------------------------------------------------


# ---------------------------------------------------------------------------
# Ежедневная проверка
# ---------------------------------------------------------------------------


# ---------------------------------------------------------------------------
# Системные уведомления Windows 10/11 (остаются в Центре уведомлений)
# ---------------------------------------------------------------------------

TOAST_AUMID = "TPES.CertTracker"

TOAST_PS_SCRIPT = r"""
$ErrorActionPreference = 'Stop'
[void][Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, ContentType = WindowsRuntime]
[void][Windows.Data.Xml.Dom.XmlDocument, Windows.Data.Xml.Dom.XmlDocument, ContentType = WindowsRuntime]
$json = [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($env:CT_TOASTS))
$items = @($json | ConvertFrom-Json)
$notifier = [Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier($env:CT_AUMID)
foreach ($it in $items) {
    $xml = New-Object Windows.Data.Xml.Dom.XmlDocument
    $xml.LoadXml($it.xml)
    $toast = New-Object Windows.UI.Notifications.ToastNotification $xml
    $toast.Tag = [string]$it.tag
    $toast.Group = 'CertTracker'
    $notifier.Show($toast)
    Start-Sleep -Milliseconds 250
}
"""


def toast_icon_path() -> str:
    path = os.path.join(data_dir(), "app_icon.png")
    try:
        if not os.path.exists(path):
            make_icon().pixmap(128, 128).save(path, "PNG")
    except Exception:
        pass
    return path


def register_toast_app() -> None:
    """Регистрирует имя и значок приложения для уведомлений Windows (HKCU, права админа не нужны)."""
    if sys.platform != "win32" or winreg is None or not toasts_supported():
        return
    try:
        key = winreg.CreateKey(winreg.HKEY_CURRENT_USER,
                               r"Software\Classes\AppUserModelId\\" + TOAST_AUMID)
        winreg.SetValueEx(key, "DisplayName", 0, winreg.REG_SZ, APP_TITLE)
        winreg.SetValueEx(key, "IconUri", 0, winreg.REG_SZ, toast_icon_path())
        winreg.SetValueEx(key, "IconBackgroundColor", 0, winreg.REG_SZ, "FF4C6FFF")
        winreg.CloseKey(key)
    except Exception as e:
        log_error(f"Регистрация уведомлений Windows: {e}")


def build_toast_xml(title: str, text: str, icon_path: str = "") -> str:
    esc = lambda v: html_lib.escape(str(v), quote=True)
    image = ""
    if icon_path and os.path.exists(icon_path):
        image = f'<image placement="appLogoOverride" src="file:///{esc(icon_path.replace(chr(92), "/"))}"/>'
    return (
        '<toast duration="long"><visual><binding template="ToastGeneric">'
        f"{image}<text>{esc(title)}</text><text>{esc(text)}</text>"
        "</binding></visual><audio silent=\"true\"/></toast>"
    )


def toast_items_from_popup(popup_items, limit: int = 6):
    """По одному уведомлению на удостоверение (до limit штук), остальные — одной сводкой."""
    toasts = []
    for st, line, meta in popup_items[:limit]:
        d = meta["days"]
        if d < 0:
            phrase = f"просрочено на {-d} дн."
        elif d == 0:
            phrase = "истекает сегодня"
        else:
            phrase = f"осталось {d} дн."
        title = ("Просрочено: " if st == "expired" else "Истекает срок: ") + meta["cert"]
        toasts.append({
            "tag": f"cert-{meta['id']}",
            "title": title,
            "text": f"{meta['emp']} — {phrase} (до {iso_to_display(meta['end'])})",
        })
    rest = popup_items[limit:]
    if rest:
        toasts.append({
            "tag": "cert-more",
            "title": APP_TITLE,
            "text": f"И ещё уведомлений: {len(rest)}. Откройте программу, чтобы увидеть все.",
        })
    return toasts


def play_alert_sound():
    try:
        if sys.platform == "win32":
            import winsound

            try:
                winsound.PlaySound(
                    "SystemExclamation",
                    winsound.SND_ALIAS | winsound.SND_ASYNC
                )
            except Exception:
                try:
                    winsound.MessageBeep(winsound.MB_ICONEXCLAMATION)
                except Exception:
                    pass
        else:
            QApplication.beep()
    except Exception:
        pass


# ---------------------------------------------------------------------------
# Отчёты, экспорт, бэкапы
# ---------------------------------------------------------------------------


# ---------------------------------------------------------------------------
# Контролируемая отправка писем (предупреждения, просрочка, автобэкап)
# ---------------------------------------------------------------------------
# Принцип: письмо считается отправленным только после того, как SMTP-сервер его принял.
# До этого момента отметка «отправлено» не ставится, и программа повторяет попытку
# (каждые 30 минут, пока компьютер включён и есть интернет). Поэтому, если в нужный день
# компьютер был выключен или без сети, письмо уйдёт при первой же возможности.
# Каждая попытка записывается в журнал (Настройки → Данные → «Журнал отправки»).


class CallWorker(QThread):
    """Выполняет функцию в фоновом потоке (сетевой запрос) и возвращает результат сигналом."""
    done = Signal(object, object)       # (результат, ошибка)

    def __init__(self, fn, parent=None):
        super().__init__(parent)
        self._fn = fn

    def run(self):
        try:
            self.done.emit(self._fn(), None)
        except Exception as e:          # noqa: BLE001
            self.done.emit(None, e)


class MailWorker(QThread):
    finished_jobs = Signal(list)

    def __init__(self, cfg: dict, jobs: list, parent=None):
        super().__init__(parent)
        self._cfg = dict(cfg)
        self._jobs = jobs

    def run(self):
        try:
            res = execute_mail_jobs(self._cfg, self._jobs)
        except Exception as e:  # на всякий случай: поток не должен падать молча
            res = [{"job": j, "status": "failed", "note": str(e), "refused": {}} for j in self._jobs]
        self.finished_jobs.emit(res)


# ---------------------------------------------------------------------------
# Массовый импорт удостоверений из Excel / CSV
# ---------------------------------------------------------------------------


class ImportDialog(QDialog):
    """Предпросмотр импорта: что будет добавлено, обновлено или пропущено."""

    TEXT = {"new": "Новое", "update": "Продление", "dup": "Пропуск", "error": "Ошибка"}

    def __init__(self, parent, items: list, filename: str):
        super().__init__(parent)
        self.items = items
        self.setWindowTitle("Импорт удостоверений")
        self.resize(980, 560)
        lay = QVBoxLayout(self)
        self.info = QLabel()
        self.info.setWordWrap(True)
        lay.addWidget(self.info)

        self.table = QTableWidget(len(items), 6)
        self.table.setHorizontalHeaderLabels(["Статус", "Сотрудник", "Удостоверение", "Выдано", "Действует до", "Примечание"])
        self.table.verticalHeader().setVisible(False)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        hh = self.table.horizontalHeader()
        hh.setDefaultAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        hh.setStretchLastSection(True)
        for i, w in enumerate((110, 220, 260, 100, 110)):
            self.table.setColumnWidth(i, w)
        for row, it in enumerate(items):
            vals = [self.TEXT[it["status"]], it["emp"], it["cert"],
                    iso_to_display(it["start"]) if it["start"] else str(it["start_raw"] or ""),
                    iso_to_display(it["end"]) if it["end"] else str(it["end_raw"] or ""),
                    it["note"]]
            for c, v in enumerate(vals):
                cell = QTableWidgetItem(v)
                if c == 0:
                    cell.setForeground(TC({"new": "imp_new", "update": "imp_upd", "dup": "imp_dup", "error": "bad_txt"}[it["status"]]))
                    f = cell.font()
                    f.setBold(True)
                    cell.setFont(f)
                    if it["status"] in ("new", "update"):
                        cell.setFlags(cell.flags() | Qt.ItemFlag.ItemIsUserCheckable)
                        cell.setCheckState(Qt.CheckState.Checked)
                self.table.setItem(row, c, cell)
        self.table.itemChanged.connect(self._sync)
        lay.addWidget(self.table, stretch=1)

        row = QHBoxLayout()
        self.btn_ok = QPushButton()
        self.btn_ok.setObjectName("primary")
        btn_cancel = QPushButton("Отмена")
        row.addWidget(self.btn_ok)
        row.addStretch(1)
        row.addWidget(btn_cancel)
        lay.addLayout(row)
        self.btn_ok.clicked.connect(self.accept)
        btn_cancel.clicked.connect(self.reject)
        self._filename = filename
        self._sync()

    def _sync(self, *a):
        for row, it in enumerate(self.items):
            if it["status"] in ("new", "update"):
                it["include"] = self.table.item(row, 0).checkState() == Qt.CheckState.Checked
        cnt = {k: sum(1 for i in self.items if i["status"] == k) for k in self.TEXT}
        n = sum(1 for i in self.items if i["include"])
        self.info.setText(
            f"Файл: <b>{html_lib.escape(os.path.basename(self._filename))}</b>. "
            f"Новых: <b>{cnt['new']}</b>, продлений: <b>{cnt['update']}</b>, "
            f"пропущено: <b>{cnt['dup']}</b>, с ошибками: <b>{cnt['error']}</b>. "
            "Снимите галочку у строк, которые не нужно загружать. Перед импортом автоматически делается копия базы."
        )
        self.btn_ok.setText(f"Импортировать выбранное ({n})")
        self.btn_ok.setEnabled(n > 0)


def import_action(parent, db: Database) -> bool:
    start_dir = os.path.join(os.path.expanduser("~"), "Desktop")
    path, _ = QFileDialog.getOpenFileName(
        parent, "Импорт удостоверений", start_dir if os.path.isdir(start_dir) else os.path.expanduser("~"),
        "Отчёт из письма, Excel и CSV (*.xlsx *.xlsm *.csv);;Все файлы (*.*)")
    if not path:
        return False
    try:
        rows = read_import_rows(path)
        if not rows:
            QMessageBox.information(parent, APP_TITLE, "В файле нет строк с данными.")
            return False
        items = plan_import(db, rows)
    except Exception as e:
        log_error(f"Импорт: {e}")
        QMessageBox.critical(parent, APP_TITLE, f"Не удалось прочитать файл:\n{e}")
        return False
    dlg = ImportDialog(parent, items, path)
    if dlg.exec() != QDialog.DialogCode.Accepted:
        return False
    try:
        make_backup(db)
        res = apply_import(db, items)
    except Exception as e:
        log_error(f"Импорт (запись): {e}")
        QMessageBox.critical(parent, APP_TITLE, f"Ошибка при импорте:\n{e}")
        return False
    QMessageBox.information(
        parent, APP_TITLE,
        f"Импорт выполнен.\nДобавлено удостоверений: {res['new']}\nПродлено: {res['update']}\n"
        f"Новых сотрудников: {res['employees']}")
    return True


def save_template_action(parent) -> bool:
    start_dir = os.path.join(os.path.expanduser("~"), "Desktop")
    if not os.path.isdir(start_dir):
        start_dir = os.path.expanduser("~")
    path, _ = QFileDialog.getSaveFileName(parent, "Шаблон для сотрудника",
                                          os.path.join(start_dir, "Шаблон_удостоверения.xlsx"), "Excel (*.xlsx)")
    if not path:
        return False
    if not path.lower().endswith(".xlsx"):
        path += ".xlsx"
    try:
        write_import_template(path)
        QMessageBox.information(parent, APP_TITLE,
                                f"Шаблон сохранён:\n{path}\n\nОтправьте его сотруднику: он заполнит и вернёт файл, "
                                "а вы загрузите его через «Сотрудники → Импорт из файла».")
        return True
    except Exception as e:
        log_error(f"Шаблон: {e}")
        QMessageBox.critical(parent, APP_TITLE, f"Не удалось сохранить шаблон:\n{e}")
        return False


# ---------------------------------------------------------------------------
# Автообновление через GitHub Releases
# ---------------------------------------------------------------------------


class UpdateCheckWorker(QThread):
    result = Signal(object, str)   # (info | None, ошибка)

    def __init__(self, repo: str, parent=None):
        super().__init__(parent)
        self.repo = repo

    def run(self):
        try:
            self.result.emit(fetch_latest_release(self.repo), "")
        except Exception as e:
            self.result.emit(None, str(e))


class UpdateDownloadWorker(QThread):
    progress = Signal(int)
    finished_ok = Signal(bool, str)

    def __init__(self, info: dict, dest: str, parent=None):
        super().__init__(parent)
        self.info, self.dest = info, dest

    def run(self):
        try:
            download_update(self.info, self.dest, self.progress.emit)
            self.finished_ok.emit(True, "")
        except Exception as e:
            try:
                os.remove(self.dest)
            except OSError:
                pass
            self.finished_ok.emit(False, str(e))


class UpdateDialog(QDialog):
    def __init__(self, parent, info: dict):
        super().__init__(parent)
        self.info = info
        self.worker = None
        self.setWindowTitle("Обновление программы")
        self.setMinimumWidth(520)
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel(f"<b>Доступна новая версия {html_lib.escape(info['version'])}</b> "
                             f"(у вас {APP_VERSION})."))
        notes = QTextEdit()
        notes.setReadOnly(True)
        notes.setPlainText(info.get("notes") or "Описание изменений не указано.")
        notes.setMaximumHeight(160)
        lay.addWidget(notes)
        self.bar = QProgressBar()
        self.bar.setVisible(False)
        lay.addWidget(self.bar)
        self.msg = QLabel("Данные программы (база, настройки) не затрагиваются. После установки программа перезапустится.")
        self.msg.setWordWrap(True)
        self.msg.setObjectName("caption")
        lay.addWidget(self.msg)
        row = QHBoxLayout()
        self.btn = QPushButton("Скачать и установить")
        self.btn.setObjectName("primary")
        close = QPushButton("Позже")
        row.addWidget(self.btn)
        row.addStretch(1)
        row.addWidget(close)
        lay.addLayout(row)
        close.clicked.connect(self.reject)
        self.btn.clicked.connect(self._start)

    def _start(self):
        if not getattr(sys, "frozen", False):
            QMessageBox.information(self, APP_TITLE, "Автообновление работает только в собранной программе (exe). "
                                    "Сейчас программа запущена из исходников.")
            return
        self.btn.setEnabled(False)
        self.bar.setVisible(True)
        self.msg.setText("Скачиваю обновление...")
        dest = sys.executable + ".new"
        self.worker = UpdateDownloadWorker(self.info, dest, self)
        self.worker.progress.connect(self.bar.setValue)
        self.worker.finished_ok.connect(lambda ok, err: self._downloaded(ok, err, dest))
        self.worker.start()

    def _downloaded(self, ok: bool, err: str, dest: str):
        if not ok:
            log_error(f"Обновление: {err}")
            self.msg.setText("Не удалось скачать обновление: " + err)
            self.btn.setEnabled(True)
            self.btn.setText("Повторить")
            return
        try:
            install_update(dest)
        except Exception as e:
            log_error(f"Обновление (установка): {e}")
            self.msg.setText(f"Не удалось установить: {e}")
            self.btn.setEnabled(True)
            return
        self.bar.setValue(100)
        restart_after_update()
        app = cert_app()
        if hasattr(app, "quit_app"):
            app.quit_app()


# ---------------------------------------------------------------------------
# Автозапуск и удаление
# ---------------------------------------------------------------------------

RUN_KEY = r"Software\Microsoft\Windows\CurrentVersion\Run"


def _autostart_command() -> str:
    if getattr(sys, "frozen", False):
        return f'"{sys.executable}" --minimized'
    exe = sys.executable
    pythonw = exe.replace("python.exe", "pythonw.exe")
    if os.path.exists(pythonw):
        exe = pythonw
    script = os.path.abspath(__file__)
    return f'"{exe}" "{script}" --minimized'


def set_autostart(enable: bool) -> bool:
    if sys.platform != "win32":
        return False
    import winreg
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RUN_KEY, 0, winreg.KEY_SET_VALUE) as key:
            if enable:
                winreg.SetValueEx(key, APP_NAME, 0, winreg.REG_SZ, _autostart_command())
            else:
                try:
                    winreg.DeleteValue(key, APP_NAME)
                except FileNotFoundError:
                    pass
        return True
    except OSError:
        return False


START_FOLDER = "Учёт удостоверений"
LNK_NAMES = ("Учёт удостоверений.lnk", "Учёт удостоверений.url")
UNINSTALL_REG = r"Software\Microsoft\Windows\CurrentVersion\Uninstall\CertTracker"
INSTALL_MARKER = "install.marker"     # файл-метка: эту папку создал установщик, её можно удалять целиком


def _shortcut_locations():
    """(список файлов-ярлыков, папка в меню «Пуск»)."""
    desk = None
    try:
        import ctypes
        buf = ctypes.create_unicode_buffer(260)
        if ctypes.windll.shell32.SHGetFolderPathW(0, 0x10, 0, 0, buf) == 0:   # рабочий стол (с учётом OneDrive)
            desk = buf.value
    except Exception:
        pass
    desk = desk or os.path.join(os.path.expanduser("~"), "Desktop")
    start = os.path.join(os.environ.get("APPDATA", ""), "Microsoft", "Windows",
                         "Start Menu", "Programs")
    files = [os.path.join(desk, n) for n in LNK_NAMES] + [os.path.join(start, n) for n in LNK_NAMES]
    return files, os.path.join(start, START_FOLDER)


def full_uninstall(keep_data: bool = False) -> bool:
    """Удаляет программу. keep_data=True оставляет базу, настройки и резервные копии."""
    if sys.platform != "win32":
        return False
    import winreg

    set_autostart(False)
    for key_path in (UNINSTALL_REG, rf"Software\Classes\AppUserModelId\{TOAST_AUMID}"):
        try:
            winreg.DeleteKey(winreg.HKEY_CURRENT_USER, key_path)
        except OSError:
            pass

    files, folder = _shortcut_locations()
    for f in files:
        try:
            os.remove(f)
        except OSError:
            pass
    shutil.rmtree(folder, ignore_errors=True)

    frozen = bool(getattr(sys, "frozen", False))
    exe = sys.executable if frozen else ""
    app_dir = os.path.dirname(exe) if frozen else ""
    data = data_dir()
    temp = os.environ.get("TEMP", os.path.expanduser("~"))
    ps1 = os.path.join(temp, f"CertTracker_uninstall_{datetime.now():%Y%m%d%H%M%S}.ps1")

    def q(path: str) -> str:
        return "'" + path.replace("'", "''") + "'"

    lines = [
        "Start-Sleep -Seconds 3",
        "Get-Process -Name CertTracker -ErrorAction SilentlyContinue | Stop-Process -Force",
        "Start-Sleep -Seconds 1",
        "function Remove-Tree($p) {",
        "  for ($i = 0; $i -lt 20; $i++) {",
        "    if (-not (Test-Path -LiteralPath $p)) { return }",
        "    Remove-Item -LiteralPath $p -Recurse -Force -ErrorAction SilentlyContinue",
        "    if (-not (Test-Path -LiteralPath $p)) { return }",
        "    Start-Sleep -Seconds 1",
        "  }",
        "}",
    ]
    if app_dir:
        if os.path.exists(os.path.join(app_dir, INSTALL_MARKER)):
            lines.append(f"Remove-Tree {q(app_dir)}")             # папку создал установщик - удаляем целиком
            parent = os.path.dirname(app_dir)
            if os.path.basename(parent).lower() != "ai":
                parent = ""
            # пустую родительскую папку (например C:\\AI) убираем, чужое не трогаем
            if parent:
                lines.append(f"if ((Test-Path -LiteralPath {q(parent)}) -and "
                             f"-not (Get-ChildItem -LiteralPath {q(parent)} -Force -ErrorAction SilentlyContinue)) "
                             f"{{ Remove-Item -LiteralPath {q(parent)} -Force -ErrorAction SilentlyContinue }}")
        else:
            for name in ("CertTracker.exe", "CertTracker.exe.old", "CertTracker.exe.new"):
                lines.append(f"Remove-Tree {q(os.path.join(app_dir, name))}")   # чужие файлы рядом не трогаем
    if not keep_data:
        lines.append(f"Remove-Tree {q(data)}")
    lines.append("Remove-Item -LiteralPath $MyInvocation.MyCommand.Path -Force -ErrorAction SilentlyContinue")

    with open(ps1, "w", encoding="utf-8-sig") as f:
        f.write("\r\n".join(lines) + "\r\n")
    subprocess.Popen(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps1],
        creationflags=0x08000000 | 0x00000200, close_fds=True,
        stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    return True


class UninstallDialog(QDialog):
    """Выбор: удалить только программу или всё вместе с базой."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Удаление программы")
        self.setMinimumWidth(500)
        self.choice = None
        lay = QVBoxLayout(self)
        lay.setSpacing(12)
        title = QLabel("Что нужно удалить?")
        title.setStyleSheet("font-size:16px; font-weight:700;")
        lay.addWidget(title)
        hint = QLabel(f"{APP_TITLE}. Выберите вариант. Если сомневаетесь, выбирайте первый: "
                      "он ничего не стирает из ваших данных.")
        hint.setWordWrap(True)
        hint.setObjectName("caption")
        lay.addWidget(hint)

        b1 = QPushButton("Удалить только программу\nБаза, настройки и копии сохранятся, при установке вернутся")
        b1.setMinimumHeight(64)
        b1.clicked.connect(lambda *a: self._pick("program"))
        b2 = QPushButton("Удалить полностью\nВместе с базой, настройками и резервными копиями")
        b2.setObjectName("danger")
        b2.setMinimumHeight(64)
        b2.clicked.connect(lambda *a: self._pick("all"))
        cancel = QPushButton("Отмена")
        cancel.clicked.connect(self.reject)
        for b in (b1, b2):
            lay.addWidget(b)
        lay.addWidget(cancel)

    def _pick(self, what: str):
        self.choice = what
        self.accept()


def uninstall_flow(parent=None) -> bool:
    """Диалог выбора и запуск удаления. True, если удаление запущено (программу нужно закрыть)."""
    if sys.platform != "win32":
        QMessageBox.warning(parent, APP_TITLE, "Удаление поддерживается только в Windows.")
        return False
    dlg = UninstallDialog(parent)
    if dlg.exec() != QDialog.DialogCode.Accepted or not dlg.choice:
        return False
    keep = dlg.choice == "program"
    if not keep:
        r = QMessageBox.question(
            parent, APP_TITLE,
            "Вы уверены?\n\nБаза удостоверений, настройки и резервные копии будут удалены "
            "без возможности восстановления.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No)
        if r != QMessageBox.StandardButton.Yes:
            return False
    try:
        ok = full_uninstall(keep_data=keep)
    except Exception as e:
        log_error("Удаление: " + traceback.format_exc())
        QMessageBox.warning(parent, APP_TITLE, f"Не удалось выполнить удаление: {e}")
        return False
    if ok:
        QMessageBox.information(
            parent, APP_TITLE,
            "Программа удаляется, это займёт несколько секунд.\n\n" +
            (f"База и настройки сохранены в папке:\n{data_dir()}" if keep
             else "Все данные удалены."))
    return ok


# ---------------------------------------------------------------------------
# Стиль
# ---------------------------------------------------------------------------

STYLE = """
QWidget {
    font-family: 'Segoe UI', 'Inter', 'Roboto';
    font-size: 13px;
    color: #1F2430;
    background: transparent;
}
QDialog {
    background: #F3F5F9;
}
QMainWindow {
    background: transparent;
}
QTableWidget, QListWidget {
    background: rgba(255, 255, 255, 0.74);
    border: 1px solid rgba(255, 255, 255, 0.95);
    border-radius: 16px;
    gridline-color: transparent;
    selection-background-color: rgba(76, 111, 255, 0.14);
    selection-color: #1F2430;
    outline: 0;
}
QTableWidget::item, QListWidget::item {
    padding: 6px 10px;
    border: none;
    border-bottom: 1px solid rgba(30, 40, 70, 0.07);
}
QHeaderView::section {
    background: rgba(30, 40, 70, 0.035);
    color: #5B6275;
    font-weight: 600;
    font-size: 12px;
    padding: 10px 12px;
    border: none;
}
QHeaderView::section:first {
    border-top-left-radius: 15px;
}
QHeaderView::section:last {
    border-top-right-radius: 15px;
}
QPushButton {
    background: rgba(255, 255, 255, 0.78);
    border: 1px solid rgba(30, 40, 70, 0.12);
    border-radius: 11px;
    padding: 8px 16px;
    font-weight: 500;
}
QPushButton:hover {
    background: #FFFFFF;
    border-color: rgba(76, 111, 255, 0.5);
}
QPushButton:pressed {
    background: #EAEFFF;
}
QPushButton::menu-indicator {
    subcontrol-position: right center;
    subcontrol-origin: padding;
    right: 8px;
}
QPushButton#primary {
    background: qlineargradient(x1:0, y1:0, x2:1, y2:1, stop:0 #6B7BFF, stop:1 #4C6FFF);
    color: #FFFFFF;
    border: none;
    font-weight: 700;
    padding: 10px 20px;
}
QPushButton#primary:hover {
    background: qlineargradient(x1:0, y1:0, x2:1, y2:1, stop:0 #7A89FF, stop:1 #5A7BFF);
}
QPushButton#primary:pressed {
    background: #3F60EE;
}
QPushButton#danger {
    color: #C62828;
}
QPushButton#danger:hover {
    background: #FDECEC;
    border-color: rgba(198, 40, 40, 0.4);
}
QPushButton#flat {
    background: transparent;
    border: none;
    color: #4C6FFF;
    padding: 4px 8px;
}
QPushButton#flat:hover {
    background: #E9EEFF;
}
QPushButton:disabled, QPushButton#primary:disabled, QPushButton#danger:disabled {
    color: #A6ABBA;
    background: rgba(243, 244, 248, 0.8);
    border: 1px solid rgba(30, 40, 70, 0.08);
}
QPushButton#chip {
    background: transparent;
    border: none;
    border-radius: 15px;
    padding: 6px 14px;
    color: #5B6275;
    font-weight: 500;
}
QPushButton#chip:hover {
    color: #1F2430;
    background: transparent;
}
QPushButton#chip:checked {
    background: #FFFFFF;
    color: #3A4FD8;
    font-weight: 600;
    border: 1px solid rgba(76, 111, 255, 0.25);
}
QFrame#segment {
    background: rgba(255, 255, 255, 0.7);
    border: 1px solid rgba(255, 255, 255, 0.95);
    border-radius: 19px;
}
QPushButton#winbtn, QPushButton#winclose {
    background: transparent;
    border: none;
    border-radius: 0;
    padding: 0;
}
QPushButton#winbtn:hover {
    background: rgba(30, 40, 70, 0.09);
}
QPushButton#winclose {
    border-top-right-radius: 15px;
}
QPushButton#winclose:hover {
    background: #E53935;
}
QPushButton#dateBtn {
    background: rgba(76, 111, 255, 0.10);
    border: 1px solid rgba(76, 111, 255, 0.22);
    border-radius: 11px;
    padding: 0;
    min-height: 0;
}
QPushButton#dateBtn:hover {
    background: rgba(76, 111, 255, 0.20);
}
QPushButton#dateBtn:pressed {
    background: rgba(76, 111, 255, 0.30);
}
QLineEdit, QComboBox, QDateEdit, QSpinBox {
    background: rgba(255, 255, 255, 0.85);
    border: 1px solid rgba(30, 40, 70, 0.12);
    border-radius: 11px;
    padding: 8px 12px;
    selection-background-color: #4C6FFF;
    min-height: 20px;
}
QLineEdit:focus, QComboBox:focus, QDateEdit:focus, QSpinBox:focus {
    border: 1px solid #4C6FFF;
}
QComboBox::drop-down, QDateEdit::drop-down {
    border: none;
    width: 26px;
}
QComboBox::down-arrow, QDateEdit::down-arrow {
    image: url(@ARROW@);
    width: 10px;
    height: 10px;
}
QComboBox QAbstractItemView, QComboBox QFrame {
    background: #FFFFFF;
    border: 1px solid #E4E7EF;
    selection-background-color: #E9EEFF;
    selection-color: #1F2430;
    outline: none;
}
QLabel#caption {
    color: #5B6275;
    font-size: 12px;
}
QLabel#title {
    font-size: 17px;
    font-weight: 700;
    color: #1F2430;
}
QLabel#appTitle {
    font-size: 18px;
    font-weight: 700;
    color: #1F2430;
}
QLabel#cardCaption {
    color: #5B6275;
    font-size: 12px;
}
QMenu {
    background: #FFFFFF;
    border: 1px solid #E4E7EF;
    border-radius: 10px;
    padding: 5px;
}
QMenu::item {
    padding: 8px 20px;
    border-radius: 6px;
}
QMenu::item:selected {
    background: #E9EEFF;
}
QMenu::item:disabled {
    color: #A6ABBA;
}
QToolTip {
    background: #FFFFFF;
    color: #1F2430;
    border: 1px solid #D9DDE9;
}
QCheckBox, QRadioButton {
    spacing: 7px;
}
QTabWidget::pane {
    border: 1px solid #E4E7EF;
    border-radius: 12px;
    background: #FFFFFF;
}
QTabBar::tab {
    padding: 8px 14px;
    border-top-left-radius: 8px;
    border-top-right-radius: 8px;
    margin-right: 4px;
    color: #5B6275;
}
QTabBar::tab:selected {
    background: #FFFFFF;
    color: #1F2430;
    border: 1px solid #E4E7EF;
    border-bottom: none;
}
QMessageBox QPushButton {
    min-width: 80px;
}
QScrollBar:vertical {
    background: transparent;
    width: 10px;
    margin: 2px;
}
QScrollBar::handle:vertical {
    background: rgba(30, 40, 70, 0.22);
    border-radius: 4px;
    min-height: 30px;
}
QScrollBar::handle:vertical:hover {
    background: rgba(30, 40, 70, 0.38);
}
QScrollBar:horizontal {
    background: transparent;
    height: 10px;
    margin: 2px;
}
QScrollBar::handle:horizontal {
    background: rgba(30, 40, 70, 0.22);
    border-radius: 4px;
    min-width: 30px;
}
QScrollBar::handle:horizontal:hover {
    background: rgba(30, 40, 70, 0.38);
}
QScrollBar::add-line, QScrollBar::sub-line {
    width: 0;
    height: 0;
}
QScrollBar::add-page, QScrollBar::sub-page {
    background: transparent;
}
"""


def build_style(scale: float = 1.0) -> str:
    """STYLE + путь к иконке-стрелке (рисуется один раз и кладётся в папку данных)."""
    path = os.path.join(data_dir(), "arrow_down_dark.png" if theme.is_dark() else "arrow_down.png")
    try:
        if not os.path.exists(path):
            pm = QPixmap(20, 20)
            pm.fill(Qt.GlobalColor.transparent)
            p = QPainter(pm)
            p.setRenderHint(QPainter.RenderHint.Antialiasing)
            p.setPen(QPen(QColor(theme.T("arrow")), 2.4, Qt.PenStyle.SolidLine,
                          Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))
            p.drawPolyline([QPointF(4, 7), QPointF(10, 13), QPointF(16, 7)])
            p.end()
            pm.save(path, "PNG")
    except Exception:
        pass
    css = (theme.dark_css(STYLE) if theme.is_dark() else STYLE).replace("@ARROW@", path.replace("\\", "/"))
    if abs(scale - 1.0) > 0.01:
        css = re.sub(r"font-size:\s*(\d+)px", lambda m: f"font-size: {max(9, round(int(m.group(1)) * scale))}px", css)
    return css


def make_icon() -> QIcon:
    pm = QPixmap(64, 64)
    pm.fill(Qt.GlobalColor.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)

    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(QColor(ACCENT))
    p.drawRoundedRect(4, 4, 56, 56, 15, 15)

    p.setBrush(QColor("#FFFFFF"))
    p.drawRoundedRect(18, 15, 28, 34, 4, 4)

    p.setBrush(QColor(ACCENT))
    p.drawRoundedRect(22, 20, 8, 8, 2, 2)

    p.setPen(QPen(QColor(ACCENT), 3, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
    p.drawLine(34, 22, 42, 22)
    p.drawLine(34, 27, 42, 27)
    p.drawLine(22, 36, 42, 36)
    p.drawLine(22, 42, 36, 42)
    p.end()
    return QIcon(pm)


def resource_path(name: str) -> str:
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, name)


def open_help() -> None:
    from PySide6.QtCore import QUrl
    from PySide6.QtGui import QDesktopServices
    path = resource_path("instruction.html")
    if os.path.exists(path):
        QDesktopServices.openUrl(QUrl.fromLocalFile(path))
    else:
        QMessageBox.information(None, APP_TITLE, "Файл инструкции не найден.")


# ---------------------------------------------------------------------------
# Один экземпляр приложения
# ---------------------------------------------------------------------------

class SingleInstance:
    """
    Надёжная проверка одного экземпляра.
    Для Windows используется mutex: он автоматически освобождается,
    даже если программа аварийно завершилась.
    """

    def __init__(self, key: str):
        self.key = key
        self._mutex = None
        self._ok = False

        if sys.platform == "win32":
            import ctypes
            ERROR_ALREADY_EXISTS = 183

            self._mutex = ctypes.windll.kernel32.CreateMutexW(None, False, self.key)
            self._ok = self._mutex is not None and ctypes.GetLastError() != ERROR_ALREADY_EXISTS

            if not self._ok and self._mutex:
                try:
                    ctypes.windll.kernel32.CloseHandle(self._mutex)
                except Exception:
                    pass
                self._mutex = None
        else:
            self._ok = True

    def acquired(self) -> bool:
        return self._ok


def _global_excepthook(exc_type, exc_value, exc_tb):
    text = "".join(traceback.format_exception(exc_type, exc_value, exc_tb))
    log_error("Необработанная ошибка:\n" + text)

    if QApplication.instance() is not None:
        try:
            QMessageBox.critical(
                None,
                APP_TITLE,
                "Что-то пошло не так, но программа продолжает работу.\n\n"
                "Если ошибка повторяется, перешлите администратору файл log.txt из папки "
                f"{data_dir()}.\n\nКратко: {exc_value}"
            )
        except Exception:
            pass


# ---------------------------------------------------------------------------
# Подтверждение опасных действий
# ---------------------------------------------------------------------------

class ConfirmDialog(QDialog):
    def __init__(self, parent=None, title: str = "", text: str = "",
                 details=None, require_text: str = None,
                 confirm_label: str = "Удалить", danger: bool = True):
        super().__init__(parent)
        self.setWindowTitle(title)
        self.setMinimumWidth(480)

        self.require_text = require_text

        lay = QVBoxLayout(self)
        lay.setSpacing(10)

        lbl = QLabel(text)
        lbl.setWordWrap(True)
        lbl.setStyleSheet("font-weight:600;")
        lay.addWidget(lbl)

        for d in details or []:
            dl = QLabel(f"• {d}")
            dl.setWordWrap(True)
            dl.setObjectName("caption")
            lay.addWidget(dl)

        self.cb = QCheckBox("Я понимаю последствия и хочу продолжить")
        lay.addWidget(self.cb)

        if require_text:
            hint = QLabel(f"Для подтверждения введите: {require_text}")
            hint.setObjectName("caption")
            self.ed_require = QLineEdit()
            self.ed_require.setPlaceholderText(require_text)
            self.ed_require.textChanged.connect(self._update_ok)
            lay.addWidget(hint)
            lay.addWidget(self.ed_require)
        else:
            self.ed_require = None

        bb = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        self.ok_btn = bb.button(QDialogButtonBox.StandardButton.Ok)
        self.ok_btn.setText(confirm_label)
        self.ok_btn.setObjectName("danger" if danger else "primary")
        self.ok_btn.setEnabled(False)

        cancel_btn = bb.button(QDialogButtonBox.StandardButton.Cancel)
        cancel_btn.setText("Отмена")

        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        self.cb.toggled.connect(self._update_ok)
        lay.addWidget(bb)

        self._update_ok()

    def _update_ok(self):
        ok = self.cb.isChecked()
        if self.require_text:
            ok = ok and self.ed_require.text().strip().upper() == self.require_text.upper()
        self.ok_btn.setEnabled(ok)

    @staticmethod
    def ask(parent, title: str, text: str, details=None,
            require_text: str = None, confirm_label: str = "Удалить",
            danger: bool = True) -> bool:
        dlg = ConfirmDialog(parent, title, text, details, require_text, confirm_label, danger)
        return dlg.exec() == QDialog.DialogCode.Accepted


# ---------------------------------------------------------------------------
# Интерактивные даты
# ---------------------------------------------------------------------------

MONTHS_RU = ["Январь", "Февраль", "Март", "Апрель", "Май", "Июнь", "Июль",
             "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"]
MONTHS_SHORT = ["янв", "фев", "мар", "апр", "май", "июн", "июл", "авг", "сен", "окт", "ноя", "дек"]
WEEKDAYS_RU = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]


def make_calendar_icon(color: str = "#4C6FFF", size: int = 20) -> QIcon:
    pm = QPixmap(size * 2, size * 2)
    pm.fill(Qt.GlobalColor.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    p.scale(2, 2)
    pen = QPen(QColor(color), 1.6)
    pen.setCapStyle(Qt.PenCapStyle.RoundCap)
    p.setPen(pen)
    k = size / 20.0
    p.drawRoundedRect(QRectF(3 * k, 4.5 * k, 14 * k, 12.5 * k), 3 * k, 3 * k)
    p.drawLine(QPointF(3 * k, 8.5 * k), QPointF(17 * k, 8.5 * k))
    p.drawLine(QPointF(7 * k, 2.8 * k), QPointF(7 * k, 6 * k))
    p.drawLine(QPointF(13 * k, 2.8 * k), QPointF(13 * k, 6 * k))
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(QColor(color))
    for cx, cy in ((7, 12), (10, 12), (13, 12), (7, 14.8), (10, 14.8)):
        p.drawEllipse(QPointF(cx * k, cy * k), 0.9 * k, 0.9 * k)
    p.end()
    pm.setDevicePixelRatio(2)
    return QIcon(pm)


class CalendarGrid(QWidget):
    """Сетка календаря: дни / месяцы / годы, с анимацией перелистывания."""
    picked = Signal(QDate)
    viewChanged = Signal()

    CELL_W, CELL_H, HEAD_H = 42, 38, 26

    def __init__(self, selected: QDate, min_d: QDate, max_d: QDate, parent=None):
        super().__init__(parent)
        self.selected = selected
        self.min_d, self.max_d = min_d, max_d
        self.mode = "days"            # days | months | years
        self.year, self.month = selected.year(), selected.month()
        self.cursor = QDate(selected)  # клавиатурный курсор
        self._hover = None
        self._old_pm = None
        self._dir = 1
        self._t = 1.0
        self.setMouseTracking(True)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.setFixedSize(self.CELL_W * 7, self.HEAD_H + self.CELL_H * 6)
        self._anim = QVariantAnimation(self)
        self._anim.setDuration(220)
        self._anim.setStartValue(0.0)
        self._anim.setEndValue(1.0)
        self._anim.valueChanged.connect(self._on_anim)
        self._anim.finished.connect(self._anim_done)

    # -------- навигация
    def title(self) -> str:
        if self.mode == "days":
            return f"{MONTHS_RU[self.month - 1]} {self.year}"
        if self.mode == "months":
            return str(self.year)
        y0 = self.year - self.year % 12
        return f"{y0} – {y0 + 11}"

    def _snapshot(self):
        self._old_pm = self.grab()

    def _animate(self, direction: int):
        self._dir = direction
        self._t = 0.0
        self._anim.stop()
        self._anim.start()

    def _on_anim(self, v):
        self._t = float(v)
        self.update()

    def _anim_done(self):
        self._t = 1.0
        self._old_pm = None
        self.update()

    def step(self, direction: int):
        self._snapshot()
        if self.mode == "days":
            m = self.month - 1 + direction
            self.year += m // 12
            self.month = m % 12 + 1
        elif self.mode == "months":
            self.year += direction
        else:
            self.year += 12 * direction
        self._animate(direction)
        self.viewChanged.emit()

    def go_today(self):
        t = QDate.currentDate()
        self._snapshot()
        d = 1 if (t.year(), t.month()) >= (self.year, self.month) else -1
        self.mode = "days"
        self.year, self.month = t.year(), t.month()
        self.cursor = t
        self._animate(d)
        self.viewChanged.emit()

    def zoom_out(self):
        if self.mode == "years":
            return
        self._snapshot()
        self.mode = "months" if self.mode == "days" else "years"
        self._animate(1)
        self.viewChanged.emit()

    # -------- геометрия
    def _days_start(self) -> QDate:
        first = QDate(self.year, self.month, 1)
        return first.addDays(-(first.dayOfWeek() - 1))

    def _cell_rect(self, idx: int, cols: int, top: int) -> QRectF:
        w = self.width() / cols
        h = (self.height() - top) / (6 if cols == 7 else 4 if cols == 3 else 3)
        if cols == 7:
            h = self.CELL_H
        r, c = divmod(idx, cols)
        return QRectF(c * w, top + r * h, w, h)

    def _hit(self, pos):
        if self.mode == "days":
            if pos.y() < self.HEAD_H:
                return None
            c = int(pos.x() // self.CELL_W)
            r = int((pos.y() - self.HEAD_H) // self.CELL_H)
            if 0 <= c < 7 and 0 <= r < 6:
                return ("d", self._days_start().addDays(r * 7 + c))
        elif self.mode == "months":
            c = int(pos.x() // (self.width() / 3))
            r = int(pos.y() // (self.height() / 4))
            if 0 <= c < 3 and 0 <= r < 4:
                return ("m", r * 3 + c + 1)
        else:
            c = int(pos.x() // (self.width() / 3))
            r = int(pos.y() // (self.height() / 4))
            if 0 <= c < 3 and 0 <= r < 4:
                return ("y", self.year - self.year % 12 + r * 3 + c)
        return None

    def _allowed(self, d: QDate) -> bool:
        return self.min_d <= d <= self.max_d

    # -------- события
    def mouseMoveEvent(self, e):
        h = self._hit(ev_pos(e))
        if h != self._hover:
            self._hover = h
            self.setCursor(Qt.CursorShape.PointingHandCursor if h else Qt.CursorShape.ArrowCursor)
            self.update()

    def leaveEvent(self, e):
        self._hover = None
        self.update()

    def mouseReleaseEvent(self, e):
        h = self._hit(ev_pos(e))
        if not h:
            return
        kind, val = h
        if kind == "d":
            if self._allowed(val):
                self.selected = val
                self.picked.emit(val)
        elif kind == "m":
            self._snapshot()
            self.month = val
            self.mode = "days"
            self._animate(1)
            self.viewChanged.emit()
        else:
            self._snapshot()
            self.year = val
            self.mode = "months"
            self._animate(1)
            self.viewChanged.emit()

    def wheelEvent(self, e):
        if e.angleDelta().y() != 0 and self._anim.state() != QVariantAnimation.State.Running:
            self.step(-1 if e.angleDelta().y() > 0 else 1)

    def keyPressEvent(self, e):
        k = e.key()
        if self.mode != "days":
            if k in (Qt.Key.Key_Left, Qt.Key.Key_PageUp):
                self.step(-1)
            elif k in (Qt.Key.Key_Right, Qt.Key.Key_PageDown):
                self.step(1)
            else:
                super().keyPressEvent(e)
            return
        move = {Qt.Key.Key_Left: -1, Qt.Key.Key_Right: 1, Qt.Key.Key_Up: -7, Qt.Key.Key_Down: 7}
        if k in move:
            nd = self.cursor.addDays(move[k])
        elif k == Qt.Key.Key_PageUp:
            nd = self.cursor.addMonths(-1)
        elif k == Qt.Key.Key_PageDown:
            nd = self.cursor.addMonths(1)
        elif k in (Qt.Key.Key_Return, Qt.Key.Key_Enter, Qt.Key.Key_Space):
            if self._allowed(self.cursor):
                self.selected = self.cursor
                self.picked.emit(self.cursor)
            return
        else:
            super().keyPressEvent(e)
            return
        if self._allowed(nd):
            if (nd.year(), nd.month()) != (self.year, self.month):
                self._snapshot()
                d = 1 if (nd.year(), nd.month()) > (self.year, self.month) else -1
                self.year, self.month = nd.year(), nd.month()
                self._animate(d)
                self.viewChanged.emit()
            self.cursor = nd
            self.update()

    # -------- отрисовка
    def paintEvent(self, e):
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        w = self.width()
        if self._old_pm is not None and self._t < 1.0:
            t = 1 - (1 - self._t) ** 3  # ease-out
            shift = 26 * self._dir
            p.setOpacity(1 - t)
            p.drawPixmap(int(-shift * t), 0, self._old_pm)
            p.setOpacity(t)
            p.translate(shift * (1 - t), 0)
        self._paint_view(p)

    def _paint_view(self, p: QPainter):
        font = QFont(self.font())
        font.setPixelSize(S(14))
        p.setFont(font)
        accent, text, muted = QColor("#4C6FFF"), TC("cal_text"), TC("cal_muted")
        today = QDate.currentDate()

        def cell(rect, label, *, sel=False, hov=False, dim=False, off=False, weekend=False,
                 is_today=False, cur=False):
            r = rect.adjusted(3, 3, -3, -3)
            if sel:
                g = QLinearGradient(r.topLeft(), r.bottomRight())
                g.setColorAt(0, QColor("#6B86FF"))
                g.setColorAt(1, QColor("#4C6FFF"))
                p.setPen(Qt.PenStyle.NoPen)
                p.setBrush(g)
                p.drawRoundedRect(r, 11, 11)
            elif hov and not off:
                p.setPen(Qt.PenStyle.NoPen)
                p.setBrush(QColor(76, 111, 255, 30))
                p.drawRoundedRect(r, 11, 11)
            if is_today and not sel:
                p.setPen(QPen(accent, 1.6))
                p.setBrush(Qt.BrushStyle.NoBrush)
                p.drawRoundedRect(r.adjusted(0.8, 0.8, -0.8, -0.8), 10, 10)
            if cur and not sel and self.hasFocus():
                p.setPen(QPen(QColor(76, 111, 255, 120), 1, Qt.PenStyle.DashLine))
                p.setBrush(Qt.BrushStyle.NoBrush)
                p.drawRoundedRect(r.adjusted(0.5, 0.5, -0.5, -0.5), 11, 11)
            if sel:
                col = QColor("#FFFFFF")
            elif off:
                col = TC("cal_other")
            elif dim:
                col = muted
            elif weekend:
                col = TC("cal_wk")
            else:
                col = text
            f = QFont(font)
            f.setBold(sel or is_today)
            p.setFont(f)
            p.setPen(col)
            p.drawText(rect, Qt.AlignmentFlag.AlignCenter, label)

        if self.mode == "days":
            hf = QFont(font)
            hf.setPixelSize(S(12))
            hf.setBold(True)
            p.setFont(hf)
            for i, n in enumerate(WEEKDAYS_RU):
                p.setPen(TC("cal_head_wk") if i >= 5 else TC("cal_head"))
                p.drawText(QRectF(i * self.CELL_W, 0, self.CELL_W, self.HEAD_H),
                           Qt.AlignmentFlag.AlignCenter, n)
            start = self._days_start()
            for i in range(42):
                d = start.addDays(i)
                r = self._cell_rect(i, 7, self.HEAD_H)
                hov = self._hover == ("d", d)
                cell(r, str(d.day()),
                     sel=(d == self.selected), hov=hov,
                     dim=(d.month() != self.month),
                     off=(not self._allowed(d)),
                     weekend=(d.dayOfWeek() >= 6),
                     is_today=(d == today), cur=(d == self.cursor))
        elif self.mode == "months":
            for i in range(12):
                r = self._cell_rect(i, 3, 0)
                cell(r.adjusted(4, 8, -4, -8), MONTHS_RU[i],
                     sel=(self.selected.year() == self.year and self.selected.month() == i + 1),
                     hov=(self._hover == ("m", i + 1)),
                     is_today=(today.year() == self.year and today.month() == i + 1))
        else:
            y0 = self.year - self.year % 12
            for i in range(12):
                y = y0 + i
                r = self._cell_rect(i, 3, 0)
                cell(r.adjusted(4, 8, -4, -8), str(y),
                     sel=(self.selected.year() == y), hov=(self._hover == ("y", y)),
                     off=(y < self.min_d.year() or y > self.max_d.year()),
                     is_today=(today.year() == y))


class CalendarPopup(QFrame):
    """Всплывающий стеклянный календарь с анимацией."""
    dateSelected = Signal(QDate)
    M = 16  # поле под тень

    def __init__(self, initial: QDate, min_d: QDate, max_d: QDate, parent=None):
        super().__init__(parent, Qt.WindowType.Popup | Qt.WindowType.FramelessWindowHint
                         | Qt.WindowType.NoDropShadowWindowHint)
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)
        self.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose)
        self.min_d, self.max_d = min_d, max_d

        outer = QVBoxLayout(self)
        outer.setContentsMargins(self.M, self.M, self.M, self.M)
        self.panel = QFrame()
        self.panel.setObjectName("calPanel")
        outer.addWidget(self.panel)
        sh = QGraphicsDropShadowEffect()
        sh.setBlurRadius(34)
        sh.setOffset(0, 10)
        sh.setColor(QColor(30, 40, 90, 70))
        self.panel.setGraphicsEffect(sh)

        lay = QVBoxLayout(self.panel)
        lay.setContentsMargins(12, 12, 12, 12)
        lay.setSpacing(6)

        head = QHBoxLayout()
        head.setSpacing(4)
        self.btn_prev = QPushButton("‹")
        self.btn_next = QPushButton("›")
        self.btn_title = QPushButton()
        for b in (self.btn_prev, self.btn_next):
            b.setObjectName("calNav")
            b.setFixedSize(34, 34)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.setAutoRepeat(False)
            b.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.btn_title.setObjectName("calTitle")
        self.btn_title.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_title.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.btn_title.setToolTip("Нажмите, чтобы быстро выбрать месяц или год")
        head.addWidget(self.btn_prev)
        head.addWidget(self.btn_title, stretch=1)
        head.addWidget(self.btn_next)
        lay.addLayout(head)

        self.grid = CalendarGrid(initial, min_d, max_d)
        lay.addWidget(self.grid)

        foot = QHBoxLayout()
        self.btn_today = QPushButton("Сегодня")
        self.btn_today.setObjectName("calToday")
        self.btn_today.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_today.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        foot.addStretch(1)
        foot.addWidget(self.btn_today)
        lay.addLayout(foot)

        self.btn_prev.clicked.connect(lambda: self.grid.step(-1))
        self.btn_next.clicked.connect(lambda: self.grid.step(1))
        self.btn_title.clicked.connect(self.grid.zoom_out)
        self.btn_today.clicked.connect(self._today)
        self.grid.viewChanged.connect(self._sync_title)
        self.grid.picked.connect(self._picked)
        self._sync_title()
        self.grid.setFocus()

        self.setStyleSheet("""
            QFrame#calPanel { background: %s;
                border: 1px solid %s; border-radius: 18px; }
            QPushButton#calNav { background: transparent; border: none; border-radius: 17px;
                font-size: 22px; font-weight: 600; color: #4C6FFF; padding: 0 0 3px 0; min-height: 0; }
            QPushButton#calNav:hover { background: rgba(76,111,255,0.12); }
            QPushButton#calNav:pressed { background: rgba(76,111,255,0.22); }
            QPushButton#calTitle { background: transparent; border: none; border-radius: 12px;
                font-size: 15px; font-weight: 700; color: %s; padding: 6px 10px; min-height: 0; }
            QPushButton#calTitle:hover { background: rgba(76,111,255,0.10); }
            QPushButton#calToday { background: rgba(76,111,255,0.10); border: none; border-radius: 12px;
                color: #4C6FFF; font-weight: 600; padding: 6px 16px; min-height: 0; }
            QPushButton#calToday:hover { background: rgba(76,111,255,0.20); }
        """ % (theme.T("cal_panel"), theme.T("cal_border"), theme.T("cal_text")))

        self._anim = None

    def _sync_title(self):
        self.btn_title.setText(self.grid.title() + ("  ▾" if self.grid.mode != "years" else ""))

    def _today(self):
        t = QDate.currentDate()
        if self.min_d <= t <= self.max_d:
            self.grid.selected = t
            self._picked(t)

    def _picked(self, d: QDate):
        self.grid.update()
        self.dateSelected.emit(d)
        QTimer.singleShot(140, self.close)

    def popup_at(self, anchor: QWidget):
        self.adjustSize()
        g = anchor.mapToGlobal(anchor.rect().bottomLeft())
        scr = QApplication.screenAt(g) or QApplication.primaryScreen()
        area = scr.availableGeometry()
        x = g.x() - self.M
        y = g.y() - self.M + 6
        if y + self.height() > area.bottom():
            y = anchor.mapToGlobal(anchor.rect().topLeft()).y() - self.height() + self.M - 6
        x = max(area.left(), min(x, area.right() - self.width()))
        self.move(x, y)
        self.setWindowOpacity(0.0)
        self.show()
        # плавное появление со смещением вверх
        self._anim = QVariantAnimation(self)
        self._anim.setDuration(180)
        self._anim.setStartValue(0.0)
        self._anim.setEndValue(1.0)
        y_end = y

        def step(v):
            v = float(v)
            e = 1 - (1 - v) ** 3
            self.setWindowOpacity(e)
            self.move(x, int(y_end + 10 * (1 - e)))

        self._anim.valueChanged.connect(step)
        self._anim.start()


class DateEdit(QWidget):
    dateChanged = Signal(QDate)

    def __init__(self, parent=None):
        super().__init__(parent)
        lay = QHBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(6)

        self.edit = QDateEdit()
        self.edit.setCalendarPopup(False)
        self.edit.setButtonSymbols(QDateEdit.ButtonSymbols.NoButtons)
        self.edit.setDisplayFormat("dd.MM.yyyy")
        self.edit.setMinimumDate(QDate(2000, 1, 1))
        self.edit.setMaximumDate(QDate.currentDate().addYears(30))
        self.edit.setToolTip("Дату можно ввести с клавиатуры или выбрать в календаре (кнопка справа).")

        self.btn = QPushButton()
        self.btn.setObjectName("dateBtn")
        self.btn.setIcon(make_calendar_icon())
        self.btn.setIconSize(QSize(20, 20))
        self.btn.setFixedSize(42, 40)
        self.btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn.setToolTip("Открыть календарь")
        self.btn.clicked.connect(self._open_calendar)

        lay.addWidget(self.edit, stretch=1)
        lay.addWidget(self.btn)

        self.edit.dateChanged.connect(lambda d: self.dateChanged.emit(d))
        self._popup = None

    def _open_calendar(self):
        pop = CalendarPopup(self.edit.date(), self.edit.minimumDate(), self.edit.maximumDate(), self)
        pop.dateSelected.connect(self.edit.setDate)
        self._popup = pop
        pop.popup_at(self.edit)

    def date(self) -> QDate:
        return self.edit.date()

    def setDate(self, d: QDate):
        self.edit.setDate(d)


# ---------------------------------------------------------------------------
# Диалоги
# ---------------------------------------------------------------------------

class EmployeeDialog(QDialog):
    def __init__(self, parent=None, name="", email="", is_new=False, db=None, cfg=None, emp_id=None):
        super().__init__(parent)
        self.setWindowTitle("Сотрудник")
        self.setMinimumWidth(520)
        self._is_new = is_new

        lay = QVBoxLayout(self)
        form = QFormLayout()
        form.setSpacing(10)
        form.setLabelAlignment(Qt.AlignmentFlag.AlignRight)

        self.ed_name = QLineEdit(name)
        self.ed_name.setPlaceholderText("ООО «...» Должность Фамилия Имя Отчество")
        self.ed_name.setToolTip("Укажите организацию, должность и ФИО сотрудника.")

        self.ed_email = QLineEdit(email)
        self.ed_email.setPlaceholderText("employee@company.ru")
        self.ed_email.setToolTip("Можно указать один или несколько адресов через запятую.")

        self.cb_use_as_sender = QCheckBox("Использовать этот e-mail как отправителя (логин SMTP)")
        self.cb_use_as_sender.setChecked(is_new)
        self.cb_use_as_sender.setToolTip(
            "Если включено, e-mail сотрудника будет автоматически подставлен\n"
            "в настройки почты как логин и адрес отправителя."
        )

        form.addRow("ФИО:", self.ed_name)
        form.addRow("E-mail:", self.ed_email)
        form.addRow("", self.cb_use_as_sender)
        lay.addLayout(form)

        # Telegram: привязка возможна, когда сотрудник уже сохранён
        if db is not None and cfg is not None and emp_id and (cfg.get("telegram_token") or "").strip():
            cap = QLabel("Уведомления в Telegram")
            cap.setStyleSheet("font-weight:700; margin-top:6px;")
            lay.addWidget(cap)
            lay.addWidget(TelegramBindPanel(db, cfg, emp_id))
        elif cfg is not None and (cfg.get("telegram_token") or "").strip() and is_new:
            hint = QLabel("Telegram можно подключить после сохранения сотрудника: откройте его карточку ещё раз.")
            hint.setObjectName("caption")
            hint.setWordWrap(True)
            lay.addWidget(hint)

        bb = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        bb.button(QDialogButtonBox.StandardButton.Ok).setText("Сохранить")
        bb.button(QDialogButtonBox.StandardButton.Ok).setObjectName("primary")
        bb.button(QDialogButtonBox.StandardButton.Cancel).setText("Отмена")
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)

    def values(self):
        return self.ed_name.text().strip(), self.ed_email.text().strip()

    def use_as_sender(self) -> bool:
        return self.cb_use_as_sender.isChecked() and bool(self.ed_email.text().strip())


class TemplateDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Новый шаблон")
        self.setMinimumWidth(420)

        lay = QVBoxLayout(self)
        form = QFormLayout()
        form.setSpacing(10)
        form.setLabelAlignment(Qt.AlignmentFlag.AlignRight)

        self.ed_name = QLineEdit()
        self.ed_name.setPlaceholderText("Например: Удостоверение по промышленной безопасности")
        self.ed_name.setToolTip("Название удостоверения, которое будет подставляться из шаблона.")

        self.cb_period = QComboBox()
        for title, months in PERIOD_CHOICES[1:]:
            self.cb_period.addItem(title, months)
        self.cb_period.setCurrentIndex(2)
        self.cb_period.setToolTip("Типовой срок действия для этого шаблона.")

        form.addRow("Название:", self.ed_name)
        form.addRow("Период:", self.cb_period)
        lay.addLayout(form)

        bb = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        bb.button(QDialogButtonBox.StandardButton.Ok).setText("Добавить")
        bb.button(QDialogButtonBox.StandardButton.Ok).setObjectName("primary")
        bb.button(QDialogButtonBox.StandardButton.Cancel).setText("Отмена")
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)

    def values(self):
        return self.ed_name.text().strip(), int(self.cb_period.currentData() or 12)


class CertDialog(QDialog):
    def __init__(self, parent=None, templates=None, notify_days=DEFAULT_NOTIFY_DAYS,
                 name="", start_iso="", end_iso="", period_months=0):
        super().__init__(parent)
        self.templates = templates or []
        self.notify_days = int(notify_days or DEFAULT_NOTIFY_DAYS)
        self._sync = False

        self.setWindowTitle("Удостоверение")
        self.setMinimumWidth(560)

        lay = QVBoxLayout(self)
        form = QFormLayout()
        form.setSpacing(10)
        form.setLabelAlignment(Qt.AlignmentFlag.AlignRight)

        self.template_combo = QComboBox()
        self.template_combo.addItem("Другое / вручную", 0)
        for t in self.templates:
            self.template_combo.addItem(t["name"], t["months"])
        self.template_combo.setToolTip("Выберите шаблон удостоверения. Название и срок будут заполнены автоматически.")

        self.ed_name = QLineEdit(name)
        self.ed_name.setPlaceholderText("Например: Охрана труда А")
        self.ed_name.setToolTip("Название удостоверения. Можно выбрать шаблон или ввести своё название.")

        self.ed_start = DateEdit()
        self.ed_end = DateEdit()
        self.ed_start.setToolTip("Дата выдачи удостоверения. Можно выбрать мышью в календаре.")
        self.ed_end.setToolTip("Дата окончания действия. Можно выбрать мышью в календаре или рассчитать по периоду.")

        today = QDate.currentDate()
        self.ed_start.setDate(QDate.fromString(start_iso, "yyyy-MM-dd") if start_iso else today)
        self.ed_end.setDate(QDate.fromString(end_iso, "yyyy-MM-dd") if end_iso else today.addYears(1))

        self.period_combo = QComboBox()
        for title, months in PERIOD_CHOICES:
            self.period_combo.addItem(title, months)
        self.period_combo.setToolTip(
            "Выберите типовой срок: 6 месяцев, 1 год, 2 года, 3 года, 4 года, 5 лет.\n"
            "Дата окончания будет рассчитана автоматически."
        )

        self.lbl_days = QLabel("0")
        self.lbl_days.setToolTip("Сколько дней осталось до окончания действия удостоверения.")

        form.addRow("Шаблон:", self.template_combo)
        form.addRow("Название:", self.ed_name)
        form.addRow("Дата выдачи:", self.ed_start)
        form.addRow("Период:", self.period_combo)
        form.addRow("Действует до:", self.ed_end)
        form.addRow("Осталось дней:", self.lbl_days)
        lay.addLayout(form)

        self.template_combo.currentIndexChanged.connect(self._on_template)
        self.ed_start.dateChanged.connect(self._on_start_changed)
        self.period_combo.currentIndexChanged.connect(self._on_period_changed)
        self.ed_end.dateChanged.connect(self._on_end_changed)

        idx = self.period_combo.findData(int(period_months or 0))
        self._sync = True
        if idx >= 0:
            self.period_combo.setCurrentIndex(idx)
        else:
            self.period_combo.setCurrentIndex(0)
        self._sync = False

        self._update_preview()

        bb = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        bb.button(QDialogButtonBox.StandardButton.Ok).setText("Сохранить")
        bb.button(QDialogButtonBox.StandardButton.Ok).setObjectName("primary")
        bb.button(QDialogButtonBox.StandardButton.Cancel).setText("Отмена")
        bb.accepted.connect(self._on_accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)

    def _on_template(self, *args):
        if self._sync:
            return
        months = int(self.template_combo.currentData() or 0)
        if months > 0:
            self._sync = True
            self.ed_name.setText(self.template_combo.currentText())
            self._sync = False
            self._set_period(months)

    def _on_start_changed(self, *args):
        if self._sync:
            self._update_preview()
            return
        months = int(self.period_combo.currentData() or 0)
        if months > 0:
            self._set_period(months)
        else:
            self._update_preview()

    def _on_period_changed(self, *args):
        if self._sync:
            self._update_preview()
            return
        months = int(self.period_combo.currentData() or 0)
        if months > 0:
            self._set_period(months)
        else:
            self._update_preview()

    def _on_end_changed(self, *args):
        if self._sync:
            self._update_preview()
            return
        idx = self.period_combo.findData(0)
        if idx >= 0 and self.period_combo.currentIndex() != idx:
            self._sync = True
            self.period_combo.setCurrentIndex(idx)
            self._sync = False
        self._update_preview()

    def _set_period(self, months: int):
        self._sync = True
        idx = self.period_combo.findData(months)
        if idx < 0:
            idx = self.period_combo.findData(0)
        self.period_combo.setCurrentIndex(idx)

        if months and months > 0:
            start = qdate_to_date(self.ed_start.date())
            end = period_end_date(start, months)
            self.ed_end.setDate(date_to_qdate(end))

        self._sync = False
        self._update_preview()

    def _update_preview(self):
        end_iso = self.ed_end.date().toString("yyyy-MM-dd")
        d = days_left(end_iso)
        self.lbl_days.setText(str(d))
        if d < 0:
            self.lbl_days.setStyleSheet(f"color:{theme.T('bad_txt')}; font-weight:700;")
        elif d <= self.notify_days:
            self.lbl_days.setStyleSheet(f"color:{theme.T('warn_sm')}; font-weight:600;")
        else:
            self.lbl_days.setStyleSheet(f"color:{theme.T('ok_sm')}; font-weight:600;")

    def _on_accept(self):
        if not self.ed_name.text().strip():
            QMessageBox.warning(self, APP_TITLE, "Введите название удостоверения.")
            return
        if self.ed_end.date() < self.ed_start.date():
            QMessageBox.warning(self, APP_TITLE, "Дата окончания не может быть раньше даты выдачи.")
            return
        self.accept()

    def values(self):
        period_months = int(self.period_combo.currentData() or 0)
        period_text = period_title(period_months) if period_months else ""
        return (
            self.ed_name.text().strip(),
            self.ed_start.date().toString("yyyy-MM-dd"),
            self.ed_end.date().toString("yyyy-MM-dd"),
            period_months,
            period_text
        )


class ReportDialog(QDialog):
    """Выбор: отчёт по всем сотрудникам или по одному."""

    def __init__(self, parent, db: Database, cfg: dict, preselect_id=None):
        super().__init__(parent)
        self.db = db
        self.cfg = cfg

        self.setWindowTitle("Отчёт на почту")
        self.setMinimumWidth(520)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(22, 20, 22, 18)
        lay.setSpacing(12)

        title = QLabel("Отчёт по удостоверениям")
        title.setObjectName("title")
        lay.addWidget(title)

        self.radio_all = QRadioButton("По всем сотрудникам")
        self.radio_one = QRadioButton("По одному сотруднику")

        self.cb_emp = QComboBox()
        employees = db.employees()
        for emp in employees:
            self.cb_emp.addItem(emp["name"], emp["id"])

        self.radio_one.setEnabled(bool(employees))
        idx = self.cb_emp.findData(preselect_id) if preselect_id is not None else -1
        if idx >= 0:
            self.cb_emp.setCurrentIndex(idx)
            self.radio_one.setChecked(True)
        else:
            self.radio_all.setChecked(True)
        self.cb_emp.setEnabled(self.radio_one.isChecked())
        self.radio_one.toggled.connect(self.cb_emp.setEnabled)

        lay.addWidget(self.radio_all)
        lay.addWidget(self.radio_one)
        lay.addWidget(self.cb_emp)

        hint = QLabel(
            "В письме — все удостоверения, от самых срочных к самым дальним. "
            "Просроченные и истекающие вынесены в начало."
        )
        hint.setObjectName("caption")
        hint.setWordWrap(True)
        lay.addWidget(hint)

        form = QFormLayout()
        self.ed_to = QLineEdit(cfg.get("report_recipient", ""))
        self.ed_to.setPlaceholderText("hr@company.ru, boss@company.ru")
        self.ed_to.setToolTip("Можно указать несколько адресов через запятую или точку с запятой.")
        form.addRow("Получатели:", self.ed_to)
        lay.addLayout(form)

        bb = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        ok = bb.button(QDialogButtonBox.StandardButton.Ok)
        ok.setText("Отправить")
        ok.setObjectName("primary")
        cancel = bb.button(QDialogButtonBox.StandardButton.Cancel)
        cancel.setText("Отмена")
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)

    def values(self):
        to = self.ed_to.text().strip()
        if self.radio_all.isChecked():
            return None, to
        return [self.cb_emp.currentData()], to


# ---------------------------------------------------------------------------
# Действия
# ---------------------------------------------------------------------------

def export_csv_action(parent, db: Database, cfg: dict) -> bool:
    default_name = f"удостоверения_{date.today():%Y%m%d}.csv"
    start_dir = os.path.join(os.path.expanduser("~"), "Desktop")
    if not os.path.isdir(start_dir):
        start_dir = os.path.expanduser("~")

    path, _ = QFileDialog.getSaveFileName(
        parent, "Экспорт CSV", os.path.join(start_dir, default_name), "CSV (*.csv)"
    )
    if not path:
        return False
    if not path.lower().endswith(".csv"):
        path += ".csv"

    try:
        rows = build_csv(path, db, int(cfg.get("notify_days") or DEFAULT_NOTIFY_DAYS))
        QMessageBox.information(parent, APP_TITLE, f"Экспортировано записей: {rows}\n{path}")
        return True
    except Exception as e:
        log_error(f"Экспорт CSV: {e}")
        QMessageBox.critical(parent, APP_TITLE, f"Ошибка экспорта:\n{e}")
        return False


def send_report_action(parent, db: Database, cfg: dict,
                       employee_ids=None, recipients=None) -> bool:
    to = split_emails(recipients if recipients is not None else cfg.get("report_recipient", ""))
    if not to:
        QMessageBox.information(parent, APP_TITLE, "Укажите получателей отчёта.")
        return False

    employees = filtered_employees(db, employee_ids)
    if not employees:
        QMessageBox.information(parent, APP_TITLE, "Нет сотрудников для отчёта.")
        return False

    base = os.path.join(data_dir(), f"report_{datetime.now():%Y%m%d_%H%M%S}")
    try:
        attachments, text, html_body = build_report_files(
            base,
            db,
            int(cfg.get("notify_days") or DEFAULT_NOTIFY_DAYS),
            employee_ids
        )
        if employee_ids is not None and len(employees) == 1:
            subject = f"Отчёт по удостоверениям: {employees[0]['name']} на {date.today():%d.%m.%Y}"
        else:
            subject = f"Отчёт по удостоверениям на {date.today():%d.%m.%Y}"
        send_email(cfg, to, subject, text, attachments=attachments, html=html_body)
        QMessageBox.information(parent, APP_TITLE, f"Отчёт отправлен на: {', '.join(to)}")
        return True
    except Exception as e:
        log_error(f"Отчёт: {e}")
        QMessageBox.critical(parent, APP_TITLE, f"Не удалось отправить отчёт:\n{explain_mail_error(e)}")
        return False


def choose_and_send_report(parent, db: Database, cfg: dict) -> bool:
    preselect = None
    try:
        fn = getattr(parent, "current_employee_id", None)
        preselect = fn() if callable(fn) else None
    except Exception:
        preselect = None

    dlg = ReportDialog(parent, db, cfg, preselect)
    if dlg.exec() == QDialog.DialogCode.Accepted:
        employee_ids, recipients = dlg.values()
        return send_report_action(parent, db, cfg, employee_ids=employee_ids, recipients=recipients)
    return False


class BackupMailDialog(QDialog):
    """Кому отправить бэкап: сотруднику из списка или на произвольный адрес."""

    def __init__(self, parent, db: Database, cfg: dict):
        super().__init__(parent)
        self.setWindowTitle("Бэкап на почту")
        self.setMinimumWidth(520)
        lay = QVBoxLayout(self)

        info = QLabel("Выберите, кому отправить резервную копию базы. "
                      "В письмо добавится инструкция по восстановлению.")
        info.setWordWrap(True)
        info.setObjectName("caption")
        lay.addWidget(info)

        self.rb_emp = QRadioButton("Сотруднику:")
        self.cb_emp = QComboBox()
        self.rb_other = QRadioButton("На другой адрес:")
        self.ed_other = QLineEdit()
        self.ed_other.setPlaceholderText("name@company.ru")

        rec = pick_backup_recipient(db, cfg)
        for e in db.employees():
            mails = split_emails(e["email"] or "")
            if mails:
                self.cb_emp.addItem(f"{e['name']} — {', '.join(mails)}", mails)
                if rec is not None and e["id"] == rec["id"]:
                    self.cb_emp.setCurrentIndex(self.cb_emp.count() - 1)

        row1 = QHBoxLayout()
        row1.addWidget(self.rb_emp)
        row1.addWidget(self.cb_emp, stretch=1)
        row2 = QHBoxLayout()
        row2.addWidget(self.rb_other)
        row2.addWidget(self.ed_other, stretch=1)
        lay.addLayout(row1)
        lay.addLayout(row2)

        if self.cb_emp.count() == 0:
            self.rb_emp.setEnabled(False)
            self.cb_emp.setEnabled(False)
            self.rb_other.setChecked(True)
        else:
            self.rb_emp.setChecked(True)
        self.rb_emp.toggled.connect(self._sync)
        self._sync()

        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        ok = bb.button(QDialogButtonBox.StandardButton.Ok)
        ok.setText("Отправить")
        ok.setObjectName("primary")
        bb.button(QDialogButtonBox.StandardButton.Cancel).setText("Отмена")
        bb.accepted.connect(self._accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)

    def _sync(self, *a):
        emp = self.rb_emp.isChecked()
        self.cb_emp.setEnabled(emp and self.cb_emp.count() > 0)
        self.ed_other.setEnabled(not emp)

    def _accept(self):
        if not self.recipients():
            QMessageBox.warning(self, APP_TITLE, "Укажите получателя бэкапа.")
            return
        self.accept()

    def recipients(self) -> list:
        if self.rb_emp.isChecked():
            return list(self.cb_emp.currentData() or [])
        return split_emails(self.ed_other.text())


class MailLogDialog(QDialog):
    """Журнал отправки писем: что и когда ушло, что не ушло и почему."""

    def __init__(self, parent, db: Database, cfg: dict):
        super().__init__(parent)
        self.db, self.cfg = db, cfg
        self.setWindowTitle("Журнал отправки писем")
        self.resize(980, 520)
        lay = QVBoxLayout(self)

        self.info = QLabel()
        self.info.setWordWrap(True)
        lay.addWidget(self.info)

        self.table = QTableWidget(0, 6)
        self.table.setHorizontalHeaderLabels(["Время", "Тип", "Сотрудник", "Кому", "Статус", "Примечание"])
        self.table.verticalHeader().setVisible(False)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        hh = self.table.horizontalHeader()
        hh.setDefaultAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        hh.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        hh.setStretchLastSection(True)
        for i, w in enumerate((160, 140, 190, 230, 140)):
            self.table.setColumnWidth(i, w)
        lay.addWidget(self.table, stretch=1)

        row = QHBoxLayout()
        self.btn_retry = QPushButton("Отправить неотправленные сейчас")
        self.btn_retry.setObjectName("primary")
        self.btn_retry.setToolTip("Повторить отправку всех писем, которые ещё не ушли.")
        btn_close = QPushButton("Закрыть")
        row.addWidget(self.btn_retry)
        row.addStretch(1)
        row.addWidget(btn_close)
        lay.addLayout(row)

        btn_close.clicked.connect(self.accept)
        self.btn_retry.clicked.connect(self._retry)
        app = cert_app()
        if hasattr(app, "mail_processed"):
            app.mail_processed.connect(self.reload)
        self.reload()

    def _retry(self):
        app = cert_app()
        if hasattr(app, "process_mail"):
            self.btn_retry.setEnabled(False)
            started = app.process_mail(force=True)
            if not started:
                self.btn_retry.setEnabled(True)
                self.reload()

    def reload(self, *a):
        self.btn_retry.setEnabled(True)
        n = pending_alert_count(self.db, self.cfg)
        last = self.cfg.get("auto_backup_last") or "ещё не отправлялся"
        if last != "ещё не отправлялся":
            last = iso_to_display(last)
        self.info.setText(
            f"Ожидают отправки: <b>{n}</b>. Письмо считается отправленным, когда его принял почтовый сервер; "
            f"неотправленные повторяются автоматически каждые {MAIL_RETRY_MINUTES} мин. "
            f"Автобэкап: последний раз {last}."
        )
        self.table.setRowCount(0)
        for r in self.db.mail_log_rows():
            row = self.table.rowCount()
            self.table.insertRow(row)
            ok = r["status"] == "sent"
            recipients = r["to_addrs"] + (f" (копия: {r['cc_addrs']})" if r["cc_addrs"] else "")
            vals = [r["ts"], KIND_TITLES.get(r["kind"], r["kind"]), r["employee"], recipients,
                    "Отправлено" if ok else "Не отправлено", r["note"]]
            for c, v in enumerate(vals):
                it = QTableWidgetItem(v)
                if c == 4:
                    it.setForeground(TC("ok_sm") if ok else TC("bad_txt"))
                    f = it.font()
                    f.setBold(True)
                    it.setFont(f)
                self.table.setItem(row, c, it)


def backup_disk_action(parent, db: Database) -> bool:
    try:
        dest = make_backup(db)
        QMessageBox.information(parent, APP_TITLE, f"Резервная копия создана:\n{dest}")
        return True
    except Exception as e:
        QMessageBox.critical(parent, APP_TITLE, f"Ошибка бэкапа:\n{e}")
        return False


def backup_email_action(parent, db: Database, cfg: dict) -> bool:
    dlg = BackupMailDialog(parent, db, cfg)
    if dlg.exec() != QDialog.DialogCode.Accepted:
        return False
    to = dlg.recipients()

    try:
        dest = make_backup(db)
        subject, body, html = backup_mail_texts()
        refused = send_email(cfg, to, subject, body, attachments=[dest], html=html) or {}
        db.log_mail("backup", "manual", "", subject, to, [], "sent",
                    "Сервер отклонил: " + ", ".join(refused) if refused else "Отправлено вручную")
        msg = f"Бэкап отправлен на: {', '.join(to)}"
        if refused:
            msg += "\n\nСервер отклонил адреса: " + ", ".join(refused)
        QMessageBox.information(parent, APP_TITLE, msg)
        return True
    except Exception as e:
        log_error(f"Бэкап на почту: {e}")
        try:
            db.log_mail("backup", "manual", "", "Бэкап базы", to, [], "failed", explain_mail_error(e))
        except Exception:
            pass
        QMessageBox.critical(parent, APP_TITLE, f"Не удалось отправить бэкап:\n{explain_mail_error(e)}")
        return False


def restore_action(parent, db: Database) -> bool:
    src, _ = QFileDialog.getOpenFileName(
        parent, "Выберите файл бэкапа", BACKUP_DIR, "База данных (*.db)"
    )
    if not src:
        return False

    ok = ConfirmDialog.ask(
        parent,
        "Восстановление базы",
        "Текущая база будет заменена выбранной копией.",
        details=[
            "Все текущие сотрудники и удостоверения будут заменены данными из выбранной копии.",
            "Если текущие данные важны, сначала сделайте резервную копию.",
            "Действие нельзя отменить после замены файла."
        ],
        confirm_label="Восстановить",
        danger=False
    )
    if not ok:
        return False

    try:
        db.close()
        restore_backup(src)
        db.reopen()
        return True
    except Exception as e:
        try:
            db.reopen()
        except Exception:
            pass
        QMessageBox.critical(parent, APP_TITLE, f"Ошибка восстановления:\n{e}")
        return False


# ---------------------------------------------------------------------------
# Настройки
# ---------------------------------------------------------------------------

class SettingsDialog(QDialog):
    def __init__(self, parent, cfg: dict, db: Database):
        super().__init__(parent)
        self.main = parent
        self.cfg = cfg
        self.db = db

        self.setWindowTitle("Настройки")
        self.setMinimumSize(700, 580)

        lay = QVBoxLayout(self)
        self.tabs = QTabWidget()
        lay.addWidget(self.tabs)

        self.tabs.addTab(self._scrolled(self._basic_tab()), "Основные")
        self.tabs.addTab(self._scrolled(self._mail_tab()), "Почта")
        self.tabs.addTab(self._scrolled(self._telegram_tab()), "Telegram")
        self.tabs.addTab(self._scrolled(self._templates_tab()), "Шаблоны")
        self.tabs.addTab(self._scrolled(self._data_tab()), "Данные")

        bb = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        bb.button(QDialogButtonBox.StandardButton.Ok).setText("Сохранить")
        bb.button(QDialogButtonBox.StandardButton.Ok).setObjectName("primary")
        bb.button(QDialogButtonBox.StandardButton.Cancel).setText("Отмена")
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)

        self.refresh_templates()

    @staticmethod
    def _scrolled(page: QWidget) -> QScrollArea:
        """Вкладка в прокручиваемой области: на низких экранах (1366x768) и при крупном масштабе
        содержимое не сжимается и не наезжает друг на друга, а прокручивается."""
        sa = QScrollArea()
        sa.setWidgetResizable(True)
        sa.setFrameShape(QFrame.Shape.NoFrame)
        sa.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        sa.viewport().setAutoFillBackground(False)
        page.setAutoFillBackground(False)
        sa.setWidget(page)
        return sa

    def _basic_tab(self):
        w = QWidget()
        form = QFormLayout(w)
        form.setSpacing(10)
        form.setLabelAlignment(Qt.AlignmentFlag.AlignRight)

        self.sp_days = QSpinBox()
        self.sp_days.setRange(1, 365)
        self.sp_days.setSuffix(" дн.")
        self.sp_days.setValue(int(self.cfg.get("notify_days") or DEFAULT_NOTIFY_DAYS))
        self.sp_days.setToolTip("За сколько дней до окончания считать удостоверение истекающим.")

        self.cb_autostart = QCheckBox("Запускать вместе с Windows (свернуто в трей)")
        self.cb_autostart.setChecked(bool(self.cfg.get("autostart", False)))
        self.cb_autostart.setToolTip("При входе в Windows приложение будет запускаться автоматически.")

        self.cmb_theme = QComboBox()
        for title, key in (("Светлая", "light"), ("Тёмная", "dark"), ("Как в Windows", "auto")):
            self.cmb_theme.addItem(title, key)
        self.cmb_theme.setCurrentIndex(max(0, self.cmb_theme.findData(self.cfg.get("theme", "light"))))
        self.cmb_theme.setToolTip("«Как в Windows» следует настройке «Режим по умолчанию для приложений» "
                                  "в параметрах Windows 10/11 (определяется при запуске и при сохранении "
                                  "настроек).")
        self.cb_big = QCheckBox("Крупный шрифт (вступит в силу после перезапуска программы)")
        self.cb_big.setChecked(bool(self.cfg.get("big_font", False)))
        self.cb_big.setToolTip("Увеличивает текст и строки таблицы примерно на 25%.")

        btn_exp = QPushButton("Сохранить файл настроек для коллег…")
        btn_exp.setToolTip("Сервер почты, получатели и токен Telegram одним файлом. Логин и пароль "
                           "вашей почты в него не попадают.")
        btn_exp.clicked.connect(lambda *a: self._export_shared())
        btn_imp = QPushButton("Загрузить файл настроек…")
        btn_imp.clicked.connect(lambda *a: self._import_shared())
        row = QHBoxLayout()
        row.addWidget(btn_exp)
        row.addWidget(btn_imp)
        row.addStretch(1)

        form.addRow("Предупреждать за:", self.sp_days)
        form.addRow("", self.cb_autostart)
        form.addRow("Тема оформления:", self.cmb_theme)
        form.addRow("", self.cb_big)
        form.addRow("", row)
        return w

    def _export_shared(self):
        path, _ = QFileDialog.getSaveFileName(self, "Файл настроек", "CertTracker_settings.json",
                                              "Файл настроек (*.json)")
        if not path:
            return
        try:
            export_shared_settings(self._current_cfg(), path)
        except Exception as e:
            QMessageBox.critical(self, APP_TITLE, f"Не удалось сохранить файл:\n{e}")
            return
        QMessageBox.information(self, APP_TITLE, "Файл сохранён. Отправьте его коллегам: при первом "
                                "запуске они загрузят его в мастере настройки.\n\nВнимание: в файле есть "
                                "токен Telegram-бота, не публикуйте его в открытом доступе.")

    def _import_shared(self):
        path, _ = QFileDialog.getOpenFileName(self, "Файл настроек", "", "Файл настроек (*.json)")
        if not path:
            return
        tmp = dict(self.cfg)
        try:
            applied = import_shared_settings(path, tmp)
        except Exception as e:
            QMessageBox.critical(self, APP_TITLE, f"Не удалось прочитать файл настроек:\n{e}")
            return
        self.cfg.update(tmp)
        save_config(self.cfg)
        QMessageBox.information(self, APP_TITLE, f"Настройки загружены ({len(applied)} параметров). "
                                "Откройте окно настроек заново, чтобы увидеть изменения.")
        self.reject()

    def _telegram_tab(self):
        w = QWidget()
        v = QVBoxLayout(w)
        v.setSpacing(10)
        info = QLabel(
            "<b>Уведомления в Telegram</b> приходят сотруднику вместе с письмами: за "
            f"{int(self.cfg.get('notify_days') or DEFAULT_NOTIFY_DAYS)} дней до окончания и при просрочке "
            "(по одному разу, с контролем отправки). Бесплатно.<br><br>"
            "<b>Как создать бота (один раз, администратору):</b><br>"
            "1. В Telegram найдите <b>@BotFather</b> и отправьте ему <code>/newbot</code>.<br>"
            "2. Придумайте имя и логин бота (логин должен заканчиваться на <code>bot</code>).<br>"
            "3. BotFather пришлёт <b>токен</b> вида <code>123456:ABC…</code>. Вставьте его ниже.<br>"
            "4. Нажмите «Проверить бота». Затем в карточке сотрудника нажмите «Пригласить в Telegram».")
        info.setWordWrap(True)
        info.setTextFormat(Qt.TextFormat.RichText)
        v.addWidget(info)
        form = QFormLayout()
        self.ed_tg_token = QLineEdit(self.cfg.get("telegram_token", ""))
        self.ed_tg_token.setEchoMode(QLineEdit.EchoMode.Password)
        self.ed_tg_token.setPlaceholderText("токен бота от @BotFather")
        form.addRow("Токен бота:", self.ed_tg_token)
        v.addLayout(form)
        row = QHBoxLayout()
        btn = QPushButton("Проверить бота")
        btn.clicked.connect(lambda *a: self._check_bot())
        row.addWidget(btn)
        row.addStretch(1)
        v.addLayout(row)
        self.lbl_tg = QLabel(
            f"Бот: @{self.cfg['telegram_bot_username']}" if self.cfg.get("telegram_bot_username") else "")
        self.lbl_tg.setWordWrap(True)
        v.addWidget(self.lbl_tg)
        warn = QLabel("Токен даёт управление ботом. Не показывайте его посторонним и не публикуйте.")
        warn.setObjectName("caption")
        warn.setWordWrap(True)
        v.addWidget(warn)
        v.addStretch(1)
        return w

    def _check_bot(self):
        token = self.ed_tg_token.text().strip()
        if not token:
            self.lbl_tg.setText("Вставьте токен бота.")
            return
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            me = tg.get_me(token)
        except Exception as e:
            self.lbl_tg.setText("❌ " + tg.explain_error(e))
            return
        finally:
            QApplication.restoreOverrideCursor()
        self.cfg["telegram_bot_username"] = me.get("username") or ""
        self.lbl_tg.setText(f"✅ Бот найден: @{me.get('username')}")

    def _mail_tab(self):
        w = QWidget()
        form = QFormLayout(w)
        form.setSpacing(10)
        form.setLabelAlignment(Qt.AlignmentFlag.AlignRight)

        self.ed_host = QLineEdit(self.cfg.get("smtp_host", ""))
        self.ed_host.setPlaceholderText("smtp.yandex.ru")
        self.ed_host.setToolTip("Адрес SMTP-сервера, например smtp.yandex.ru")

        self.sp_port = QSpinBox()
        self.sp_port.setRange(1, 65535)
        self.sp_port.setValue(int(self.cfg.get("smtp_port") or 465))
        self.sp_port.setToolTip("Обычно 465 для SSL или 587 для STARTTLS.")

        self.cb_ssl = QCheckBox("SSL (обычно порт 465; без SSL — STARTTLS, порт 587)")
        self.cb_ssl.setChecked(bool(self.cfg.get("use_ssl", True)))
        self.cb_ssl.setToolTip("Включите для SMTP_SSL (465), выключите для STARTTLS (587).")

        self.ed_sender = QLineEdit(self.cfg.get("smtp_user") or self.cfg.get("from_addr") or "")
        self.ed_sender.setPlaceholderText("robot@company.ru")
        self.ed_sender.setToolTip(
            "Этот адрес используется одновременно как логин SMTP и как адрес отправителя."
        )

        self.ed_pass = QLineEdit(self.cfg.get("smtp_password", ""))
        self.ed_pass.setEchoMode(QLineEdit.EchoMode.Password)
        self.ed_pass.setPlaceholderText("пароль приложения (не пароль от почты)")
        self.ed_pass.setToolTip("Здесь нужен специальный «пароль приложения», который создаётся в настройках "
                                "безопасности почты. Обычный пароль для входа в почту не подойдёт.")

        # пояснение под полем пароля: общее + точная инструкция для почтовой службы отправителя
        self.lbl_pass_help = QLabel()
        self.lbl_pass_help.setObjectName("caption")
        self.lbl_pass_help.setWordWrap(True)
        self.lbl_pass_help.setTextFormat(Qt.TextFormat.RichText)
        self.btn_pass_howto = QPushButton("Открыть страницу создания пароля")
        self.btn_pass_howto.clicked.connect(lambda *a: self._open_pass_page())
        self.ed_sender.textChanged.connect(lambda *a: self._update_pass_help(autofill=True))

        self.ed_report = QLineEdit(self.cfg.get("report_recipient", ""))
        self.ed_report.setPlaceholderText("hr@company.ru, boss@company.ru")
        self.ed_report.setToolTip(
            "Руководители получают копии предупреждений (за 30 дней) и о просрочке, а также отчёты.\n"
            "Можно указать несколько адресов через запятую или точку с запятой."
        )

        btn_test = QPushButton("Отправить тестовое письмо")
        btn_test.clicked.connect(lambda *a: self._test_mail())
        btn_test.setToolTip("Проверить настройки SMTP отправкой тестового письма.")

        lbl = QLabel("Несколько адресов можно указывать через запятую.")
        lbl.setObjectName("caption")

        sender_hint = QLabel("Поле «E-mail отправителя» используется и как логин, и как адрес «От».")
        sender_hint.setObjectName("caption")
        sender_hint.setWordWrap(True)

        form.addRow("SMTP-сервер:", self.ed_host)
        form.addRow("Порт:", self.sp_port)
        form.addRow("", self.cb_ssl)
        form.addRow("E-mail отправителя:", self.ed_sender)
        form.addRow("", sender_hint)
        form.addRow("Пароль приложения:", self.ed_pass)
        form.addRow("", self.lbl_pass_help)
        form.addRow("", self.btn_pass_howto)
        form.addRow("Руководители:", self.ed_report)
        form.addRow("", lbl)
        form.addRow("", btn_test)
        self._update_pass_help(autofill=False)
        return w

    def _update_pass_help(self, autofill: bool = False):
        prov = detect_provider(self.ed_sender.text())
        base = ("<b>Важно:</b> в это поле вводится не пароль от вашей почты, а специальный "
                "<b>«пароль приложения»</b>: его создают в настройках безопасности почты, и он нужен только "
                "этой программе. Обычный пароль сервер не примет.<br>")
        if prov:
            how = f"<b>{prov['name']}:</b> {prov['help']}"
            if autofill and not self.ed_host.text().strip():       # подставляем сервер, если он ещё не задан
                self.ed_host.setText(prov["host"])
                self.sp_port.setValue(prov["port"])
                self.cb_ssl.setChecked(prov["ssl"])
        else:
            how = ("Как создать: откройте настройки безопасности вашей почты → «Пароли приложений» "
                   "(у Яндекса, Mail.ru, Gmail так называется раздел) → создайте пароль для почтовой "
                   "программы → скопируйте его сюда. Для почты компании пароль и адрес сервера уточните "
                   "у администратора.")
        self.lbl_pass_help.setText(base + how)
        self.btn_pass_howto.setVisible(bool(prov and prov["url"]))

    def _open_pass_page(self):
        prov = detect_provider(self.ed_sender.text())
        if prov and prov["url"]:
            from PySide6.QtGui import QDesktopServices
            QDesktopServices.openUrl(QUrl(prov["url"]))

    def _templates_tab(self):
        w = QWidget()
        v = QVBoxLayout(w)

        self.tpl_table = QTableWidget(0, 2)
        self.tpl_table.setHorizontalHeaderLabels(["Шаблон", "Период"])
        self.tpl_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        self.tpl_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        self.tpl_table.verticalHeader().setVisible(False)
        self.tpl_table.setAlternatingRowColors(True)
        self.tpl_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tpl_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tpl_table.setToolTip("Шаблоны удостоверений, доступные при добавлении.")
        v.addWidget(self.tpl_table, stretch=1)

        h = QHBoxLayout()
        btn_add = QPushButton("Добавить шаблон")
        btn_add.setObjectName("primary")
        btn_del = QPushButton("Удалить")
        btn_del.setObjectName("danger")
        btn_restore = QPushButton("Восстановить стандартные")

        btn_add.clicked.connect(lambda *a: self.add_template())
        btn_del.clicked.connect(lambda *a: self.delete_template())
        btn_restore.clicked.connect(lambda *a: self.restore_templates())

        h.addWidget(btn_add)
        h.addWidget(btn_del)
        h.addStretch(1)
        h.addWidget(btn_restore)
        v.addLayout(h)
        return w

    def _data_tab(self):
        w = QWidget()
        v = QVBoxLayout(w)

        info = QLabel(
            "Здесь находятся экспорт, отчёт на почту, резервное копирование, восстановление и удаление приложения."
        )
        info.setObjectName("caption")
        info.setWordWrap(True)
        v.addWidget(info)

        btn_export = QPushButton("Экспорт CSV")
        btn_report = QPushButton("Отчёт на почту")
        btn_backup_disk = QPushButton("Бэкап на диск")
        btn_backup_mail = QPushButton("Бэкап на почту")
        btn_restore = QPushButton("Восстановить")
        btn_uninstall = QPushButton("Удалить программу…")
        btn_uninstall.setObjectName("danger")

        btn_export.setToolTip("Выгрузить все удостоверения всех сотрудников в CSV для Excel.")
        btn_report.setToolTip("Отправить отчёт по выбранным сотрудникам.")
        btn_backup_disk.setToolTip("Создать резервную копию базы на диске.")
        btn_backup_mail.setToolTip("Отправить резервную копию базы сотруднику или на выбранный адрес.")
        btn_restore.setToolTip("Восстановить базу из файла резервной копии.")
        btn_uninstall.setToolTip("Удалить программу: только её или вместе с базой (на выбор).")

        btn_export.clicked.connect(lambda *a: export_csv_action(self, self.db, self._current_cfg()))
        btn_report.clicked.connect(lambda *a: choose_and_send_report(self, self.db, self._current_cfg()))
        btn_backup_disk.clicked.connect(lambda *a: backup_disk_action(self, self.db))
        btn_backup_mail.clicked.connect(lambda *a: backup_email_action(self, self.db, self._current_cfg()))
        btn_restore.clicked.connect(lambda *a: self.do_restore())
        btn_uninstall.clicked.connect(lambda *a: self.do_uninstall())

        # --- автобэкап
        self.cb_auto_backup = QCheckBox("Автоматически отправлять бэкап на почту")
        self.cb_auto_backup.setChecked(bool(self.cfg.get("auto_backup_enabled", True)))
        self.cb_auto_emp = QComboBox()
        self.cb_auto_emp.addItem("Автоматически (сотрудник с e-mail отправителя)", 0)
        for e in self.db.employees():
            if split_emails(e["email"] or ""):
                self.cb_auto_emp.addItem(f"{e['name']} — {e['email']}", e["id"])
        idx = self.cb_auto_emp.findData(int(self.cfg.get("auto_backup_employee_id") or 0))
        self.cb_auto_emp.setCurrentIndex(max(0, idx))
        self.sp_backup_days = QSpinBox()
        self.sp_backup_days.setRange(1, 365)
        self.sp_backup_days.setSuffix(" дн.")
        self.sp_backup_days.setValue(int(self.cfg.get("auto_backup_days") or 30))
        last = self.cfg.get("auto_backup_last") or ""
        lbl_last = QLabel("Последний автобэкап: " + (iso_to_display(last) if last else "ещё не отправлялся"))
        lbl_last.setObjectName("caption")
        form_ab = QFormLayout()
        form_ab.setLabelAlignment(Qt.AlignmentFlag.AlignRight)
        form_ab.addRow("", self.cb_auto_backup)
        form_ab.addRow("Получатель:", self.cb_auto_emp)
        form_ab.addRow("Раз в:", self.sp_backup_days)
        form_ab.addRow("", lbl_last)
        v.addLayout(form_ab)

        self.cb_update = QCheckBox("Автоматически проверять обновления (раз в сутки)")
        self.cb_update.setChecked(bool(self.cfg.get("update_auto", True)))
        btn_upd = QPushButton(f"Проверить обновления (сейчас v{APP_VERSION})")
        btn_upd.clicked.connect(lambda *a: self._check_updates_now())
        form_up = QFormLayout()
        form_up.setLabelAlignment(Qt.AlignmentFlag.AlignRight)
        form_up.addRow("", self.cb_update)
        v.addLayout(form_up)
        v.addWidget(btn_upd)

        btn_log = QPushButton("Журнал отправки писем")
        btn_log.setToolTip("Какие письма ушли, какие нет и почему.")
        btn_log.clicked.connect(lambda *a: MailLogDialog(self, self.db, self.cfg).exec())

        v.addWidget(btn_log)
        v.addWidget(btn_export)
        v.addWidget(btn_report)
        v.addWidget(btn_backup_disk)
        v.addWidget(btn_backup_mail)
        v.addWidget(btn_restore)
        v.addWidget(btn_uninstall)
        v.addStretch(1)
        return w

    def _check_updates_now(self):
        app = cert_app()
        if hasattr(app, "check_updates"):
            app.check_updates(manual=True, parent=self)

    def _collect(self):
        sender = self.ed_sender.text().strip()
        return {
            "smtp_host": self.ed_host.text().strip(),
            "smtp_port": self.sp_port.value(),
            "use_ssl": self.cb_ssl.isChecked(),
            "smtp_user": sender,
            "smtp_password": self.ed_pass.text(),
            "from_addr": sender,
            "report_recipient": self.ed_report.text().strip(),
            "notify_days": self.sp_days.value(),
            "autostart": self.cb_autostart.isChecked(),
            "auto_backup_enabled": self.cb_auto_backup.isChecked(),
            "auto_backup_employee_id": int(self.cb_auto_emp.currentData() or 0),
            "auto_backup_days": self.sp_backup_days.value(),
            "update_auto": self.cb_update.isChecked(),
            "big_font": self.cb_big.isChecked(),
            "theme": self.cmb_theme.currentData() or "light",
            "telegram_token": self.ed_tg_token.text().strip(),
            "telegram_bot_username": (self.cfg.get("telegram_bot_username", "")
                                      if self.ed_tg_token.text().strip() == (self.cfg.get("telegram_token") or "").strip()
                                      or self.lbl_tg.text().startswith("✅") else ""),
        }

    def _current_cfg(self):
        cfg = dict(self.cfg)
        cfg.update(self._collect())
        return cfg

    def _apply(self):
        self.cfg.update(self._collect())
        save_config(self.cfg)

    def accept(self):
        big_before = bool(self.cfg.get("big_font", False))
        theme_before = self.cfg.get("theme", "light")
        self._apply()
        if theme_before != self.cfg.get("theme", "light"):
            cert_app().apply_theme()
        if big_before != bool(self.cfg.get("big_font", False)):
            QMessageBox.information(self, APP_TITLE, "Размер шрифта изменится после перезапуска программы "
                                    "(значок в трее → «Выход», затем запустите её снова).")
        if sys.platform == "win32" and not set_autostart(self.cb_autostart.isChecked()):
            QMessageBox.warning(self, APP_TITLE, "Не удалось изменить автозапуск (нет доступа к реестру).")
        super().accept()

    def _test_mail(self):
        cfg = self._current_cfg()
        to = split_emails(cfg.get("report_recipient") or cfg.get("from_addr") or "")
        if not to:
            QMessageBox.warning(self, APP_TITLE, "Укажите адрес получателя или отправителя для теста.")
            return
        try:
            send_email(
                cfg,
                to,
                "Тестовое письмо — учёт удостоверений",
                "Настройки почты работают корректно.\n\n— Система учёта удостоверений"
            )
            QMessageBox.information(self, APP_TITLE, f"Тестовое письмо отправлено на: {', '.join(to)}")
        except Exception as e:
            QMessageBox.critical(self, APP_TITLE, f"Не удалось отправить письмо:\n{explain_mail_error(e)}")

    def refresh_templates(self):
        self.tpl_table.setRowCount(0)
        for t in self.db.templates():
            row = self.tpl_table.rowCount()
            self.tpl_table.insertRow(row)

            it_name = QTableWidgetItem(t["name"])
            it_name.setData(ID_ROLE, t["id"])
            it_period = QTableWidgetItem(period_title(t["months"]))

            self.tpl_table.setItem(row, 0, it_name)
            self.tpl_table.setItem(row, 1, it_period)

    def add_template(self):
        dlg = TemplateDialog(self)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            name, months = dlg.values()
            if not name:
                return
            self.db.add_template(name, months)
            self.refresh_templates()

    def delete_template(self):
        row = self.tpl_table.currentRow()
        if row < 0:
            QMessageBox.information(self, APP_TITLE, "Выберите шаблон для удаления.")
            return
        item = self.tpl_table.item(row, 0)
        if not item:
            return

        tid = item.data(ID_ROLE)
        name = item.text()

        ok = ConfirmDialog.ask(
            self,
            "Удаление шаблона",
            f"Удалить шаблон «{name}»?",
            details=[
                "Шаблон будет недоступен при добавлении удостоверений.",
                "Уже созданные удостоверения не изменятся."
            ],
            confirm_label="Удалить"
        )
        if ok:
            self.db.delete_template(tid)
            self.refresh_templates()

    def restore_templates(self):
        ok = ConfirmDialog.ask(
            self,
            "Восстановление шаблонов",
            "Заменить текущие шаблоны стандартным списком?",
            details=[
                "Добавленные вручную шаблоны будут удалены.",
                "Стандартный список будет восстановлен."
            ],
            confirm_label="Восстановить",
            danger=False
        )
        if ok:
            self.db.restore_default_templates()
            self.refresh_templates()

    def do_restore(self):
        if restore_action(self, self.db):
            self.main.load_employees()
            QMessageBox.information(self, APP_TITLE, "База восстановлена.")

    def do_uninstall(self):
        if uninstall_flow(self):
            app = cert_app()
            if hasattr(app, "quit_app"):
                app.quit_app()
            else:
                app.quit()


# ---------------------------------------------------------------------------
# Таблица
# ---------------------------------------------------------------------------

class SortItem(QTableWidgetItem):
    """
    Ячейка с безопасной сортировкой.
    Не использует super().__gt__, чтобы избежать падения в PySide6.
    """

    def _sort_key(self):
        return self.data(Qt.ItemDataRole.UserRole)

    def __lt__(self, other):
        a = self._sort_key()
        b = other.data(Qt.ItemDataRole.UserRole) if other is not None else None

        if a is not None and b is not None:
            try:
                return a < b
            except TypeError:
                return str(a) < str(b)

        return self.text() < (other.text() if other is not None else "")

    def __gt__(self, other):
        a = self._sort_key()
        b = other.data(Qt.ItemDataRole.UserRole) if other is not None else None

        if a is not None and b is not None:
            try:
                return a > b
            except TypeError:
                return str(a) > str(b)

        return self.text() > (other.text() if other is not None else "")


# ---------------------------------------------------------------------------
# Окно без системной рамки: скруглённые углы, тень, свои кнопки
# ---------------------------------------------------------------------------

def make_win_icon(kind: str, color: str = "#2A3042", size: int = 12) -> QIcon:
    scale = 3
    pm = QPixmap(size * scale, size * scale)
    pm.setDevicePixelRatio(scale)
    pm.fill(Qt.GlobalColor.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    p.setPen(QPen(QColor(color), 1.3, Qt.PenStyle.SolidLine,
                  Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))
    p.setBrush(Qt.BrushStyle.NoBrush)
    n = float(size)
    if kind == "min":
        p.drawLine(QPointF(1.5, n / 2 + 1), QPointF(n - 1.5, n / 2 + 1))
    elif kind == "max":
        p.drawRoundedRect(QRectF(1.5, 1.5, n - 3, n - 3), 1.5, 1.5)
    elif kind == "restore":
        p.drawRoundedRect(QRectF(1.5, 3.5, n - 5, n - 5), 1.2, 1.2)
        p.drawPolyline([
            QPointF(3.5, 3.5), QPointF(3.5, 1.5), QPointF(n - 1.5, 1.5),
            QPointF(n - 1.5, n - 3.5), QPointF(n - 3.5, n - 3.5),
        ])
    else:  # close
        p.drawLine(QPointF(2, 2), QPointF(n - 2, n - 2))
        p.drawLine(QPointF(n - 2, 2), QPointF(2, n - 2))
    p.end()
    return QIcon(pm)


class WinButton(QPushButton):
    def __init__(self, kind: str, parent=None):
        super().__init__(parent)
        self.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.setIconSize(QSize(12, 12))
        self.setFixedSize(42, 30)
        self.set_kind(kind)

    def set_kind(self, kind: str):
        self._kind = kind
        self.setObjectName("winclose" if kind == "close" else "winbtn")
        self._icon = make_win_icon(kind, theme.T("win_fg"))
        self._icon_hover = make_win_icon(kind, "#FFFFFF" if kind == "close" else theme.T("win_fg"))
        self.setIcon(self._icon)
        self.style().unpolish(self)
        self.style().polish(self)

    def retheme(self):
        self.set_kind(self._kind)

    def enterEvent(self, e):
        self.setIcon(self._icon_hover)
        super().enterEvent(e)

    def leaveEvent(self, e):
        self.setIcon(self._icon)
        super().leaveEvent(e)


class WindowFrame(QWidget):
    """Прозрачный контейнер: рисует тень и скруглённую панель, обрабатывает ресайз за края."""
    MARGIN = 14
    RADIUS = 16

    def __init__(self, win):
        super().__init__(win)
        self._max = False
        self.setMouseTracking(True)
        self.root = QVBoxLayout(self)
        self.root.setSpacing(0)
        m = self.MARGIN
        self.root.setContentsMargins(m, m, m, m)

    def is_maximized_mode(self) -> bool:
        return self._max

    def set_maximized(self, value: bool):
        self._max = bool(value)
        m = 0 if self._max else self.MARGIN
        self.root.setContentsMargins(m, m, m, m)
        self.update()

    def paintEvent(self, ev):
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        w, h = float(self.width()), float(self.height())

        # почти невидимая заливка, чтобы Windows считал область «своей» (ресайз за тень)
        p.fillRect(self.rect(), QColor(0, 0, 0, 1))

        if self._max:
            rect = QRectF(0, 0, w, h)
            radius = 0.0
        else:
            m = float(self.MARGIN)
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(TC("shadow"))
            for k in range(self.MARGIN):
                p.drawRoundedRect(
                    QRectF(k, k + 3, w - 2 * k, h - 2 * k - 1),
                    self.RADIUS + (m - k) * 0.5, self.RADIUS + (m - k) * 0.5
                )
            rect = QRectF(m, m, w - 2 * m, h - 2 * m)
            radius = float(self.RADIUS)

        path = QPainterPath()
        path.addRoundedRect(rect, radius, radius)

        grad = QLinearGradient(rect.topLeft(), rect.bottomRight())
        grad.setColorAt(0.0, TC("bg1"))
        grad.setColorAt(1.0, TC("bg2"))
        p.fillPath(path, QBrush(grad))

        p.save()
        p.setClipPath(path)
        blobs = (
            (QPointF(rect.left() + 60, rect.top() + 10), 480, TC("blob1")),
            (QPointF(rect.right() - 60, rect.bottom() + 10), 440, TC("blob2")),
            (QPointF(rect.right() - 200, rect.top() - 20), 300, TC("blob3")),
        )
        for center, r, color in blobs:
            g = QRadialGradient(center, r)
            g.setColorAt(0.0, color)
            end = QColor(color)
            end.setAlpha(0)
            g.setColorAt(1.0, end)
            p.fillRect(rect, QBrush(g))
        p.restore()

        p.setBrush(Qt.BrushStyle.NoBrush)
        if not self._max:
            p.setPen(QPen(TC("edge"), 1))
            p.drawRoundedRect(rect.adjusted(-0.5, -0.5, 0.5, 0.5), radius, radius)
        p.setPen(QPen(TC("edge_hi"), 1))
        p.drawPath(path)
        p.end()

    # ---- ресайз за прозрачную кайму
    def _edges(self, pos):
        e = Qt.Edge(0)
        if self._max or self.window().isMaximized() or self.window().isFullScreen():
            return e
        m = self.MARGIN
        x, y = pos.x(), pos.y()
        w, h = self.width(), self.height()
        if x < m:
            e |= Qt.Edge.LeftEdge
        elif x >= w - m:
            e |= Qt.Edge.RightEdge
        if y < m:
            e |= Qt.Edge.TopEdge
        elif y >= h - m:
            e |= Qt.Edge.BottomEdge
        return e

    @staticmethod
    def _cursor_for(edges):
        L, R, T, B = Qt.Edge.LeftEdge, Qt.Edge.RightEdge, Qt.Edge.TopEdge, Qt.Edge.BottomEdge
        if (edges & L and edges & T) or (edges & R and edges & B):
            return Qt.CursorShape.SizeFDiagCursor
        if (edges & R and edges & T) or (edges & L and edges & B):
            return Qt.CursorShape.SizeBDiagCursor
        if edges & (L | R):
            return Qt.CursorShape.SizeHorCursor
        return Qt.CursorShape.SizeVerCursor

    def mouseMoveEvent(self, e):
        edges = self._edges(ev_pos(e).toPoint())
        if edges:
            self.setCursor(self._cursor_for(edges))
        else:
            self.unsetCursor()
        super().mouseMoveEvent(e)

    def mousePressEvent(self, e):
        if e.button() == Qt.MouseButton.LeftButton:
            edges = self._edges(ev_pos(e).toPoint())
            if edges:
                h = self.window().windowHandle()
                if h is not None:
                    h.startSystemResize(edges)
                e.accept()
                return
        super().mousePressEvent(e)

    def leaveEvent(self, e):
        self.unsetCursor()
        super().leaveEvent(e)


class TitleBar(QWidget):
    """Шапка окна: логотип, название, выбор сотрудника, кнопка добавления, кнопки окна."""

    def __init__(self, win):
        super().__init__(win)
        self._win = win
        self.setFixedHeight(S(76))

        lay = QHBoxLayout(self)
        lay.setContentsMargins(22, 0, 0, 0)
        lay.setSpacing(14)

        logo = QLabel()
        logo.setPixmap(make_icon().pixmap(44, 44))
        logo.setFixedSize(44, 44)

        text = QVBoxLayout()
        text.setSpacing(1)
        title = QLabel(APP_TITLE)
        title.setObjectName("appTitle")
        company = QLabel(COMPANY_NAME)
        company.setObjectName("caption")
        text.addWidget(title)
        text.addWidget(company)

        lay.addWidget(logo, 0, Qt.AlignmentFlag.AlignVCenter)
        lay.addLayout(text)
        lay.addStretch(1)

        self.mid = QHBoxLayout()
        self.mid.setSpacing(10)
        lay.addLayout(self.mid)
        lay.addSpacing(10)

        btns = QWidget()
        bl = QHBoxLayout(btns)
        bl.setContentsMargins(0, 0, 0, 0)
        bl.setSpacing(0)
        self.btn_min = WinButton("min")
        self.btn_max = WinButton("max")
        self.btn_close = WinButton("close")
        self.btn_min.setToolTip("Свернуть")
        self.btn_max.setToolTip("Развернуть")
        self.btn_close.setToolTip("Закрыть в трей")
        self.btn_min.clicked.connect(lambda *a: self._win.showMinimized())
        self.btn_max.clicked.connect(lambda *a: self._win.toggle_maximize())
        self.btn_close.clicked.connect(lambda *a: self._win.close())
        for b in (self.btn_min, self.btn_max, self.btn_close):
            bl.addWidget(b)
        lay.addWidget(btns, 0, Qt.AlignmentFlag.AlignTop)

    def set_maximized(self, value: bool):
        self.btn_max.set_kind("restore" if value else "max")
        self.btn_max.setToolTip("Восстановить размер" if value else "Развернуть")

    def mousePressEvent(self, e):
        if e.button() == Qt.MouseButton.LeftButton:
            h = self._win.windowHandle()
            if h is not None:
                h.startSystemMove()
            e.accept()
            return
        super().mousePressEvent(e)

    def mouseDoubleClickEvent(self, e):
        if e.button() == Qt.MouseButton.LeftButton:
            self._win.toggle_maximize()
            e.accept()
            return
        super().mouseDoubleClickEvent(e)


class StatCard(QFrame):
    """Карточка со счётчиком: цветная полоска со свечением, анимация числа, клик = фильтр."""
    clicked = Signal()

    def __init__(self, caption: str, text_key: str, bar_color: str):
        super().__init__()
        self._text_key = text_key
        self._bar = QColor(bar_color)
        self._hover = False
        self._active = False
        self._n = 0
        self._anim = None
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setMinimumHeight(S(82))
        self.setToolTip("Нажмите, чтобы показать только эти удостоверения.")

        v = QVBoxLayout(self)
        v.setContentsMargins(26, 14, 18, 16)
        v.setSpacing(1)
        self.value = QLabel("0")
        self.retheme()
        cap = QLabel(caption)
        cap.setObjectName("cardCaption")
        v.addWidget(self.value)
        v.addWidget(cap)

    def retheme(self):
        self.value.setStyleSheet(
            f"color:{theme.T(self._text_key)}; font-size:{S(28)}px; font-weight:700; background:transparent;")
        self.update()

    def set_value(self, n: int):
        if n == self._n and self.value.text() == str(n):
            return
        start = self._n
        self._n = n
        self._anim = QVariantAnimation(self)
        self._anim.setStartValue(float(start))
        self._anim.setEndValue(float(n))
        self._anim.setDuration(380)
        self._anim.valueChanged.connect(lambda v: self.value.setText(str(int(round(v)))))
        self._anim.finished.connect(lambda: self.value.setText(str(self._n)))
        self._anim.start()

    def set_active(self, value: bool):
        self._active = bool(value)
        self.update()

    def enterEvent(self, e):
        self._hover = True
        self.update()
        super().enterEvent(e)

    def leaveEvent(self, e):
        self._hover = False
        self.update()
        super().leaveEvent(e)

    def mouseReleaseEvent(self, e):
        if e.button() == Qt.MouseButton.LeftButton and self.rect().contains(ev_pos(e).toPoint()):
            self.clicked.emit()
        super().mouseReleaseEvent(e)

    def paintEvent(self, ev):
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        w, h = float(self.width()), float(self.height())

        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(TC("card_shadow"))
        for i in range(4):
            p.drawRoundedRect(QRectF(3 - i * 0.5, 4 - i * 0.5 + 2, w - 6 + i, h - 10 + i), 17 + i, 17 + i)

        r = QRectF(3, 3, w - 6, h - 9)
        p.setBrush(TC("card_hover" if self._hover else "card"))
        if self._active:
            p.setPen(QPen(QColor(76, 111, 255, 170), 1.6))
        else:
            p.setPen(QPen(TC("card_border"), 1.2))
        p.drawRoundedRect(r, 16, 16)

        # полоска со свечением
        top, bottom = r.top() + 16, r.bottom() - 16
        p.setPen(Qt.PenStyle.NoPen)
        for grow, alpha in ((5, 18), (3, 34), (1.5, 60)):
            glow = QColor(self._bar)
            glow.setAlpha(alpha)
            p.setBrush(glow)
            p.drawRoundedRect(QRectF(r.left() + 10 - grow, top - grow, 3.5 + 2 * grow, bottom - top + 2 * grow), 3, 3)
        p.setBrush(self._bar)
        p.drawRoundedRect(QRectF(r.left() + 10, top, 3.5, bottom - top), 1.75, 1.75)
        p.end()


class StatusDelegate(QStyledItemDelegate):
    """Статус в виде цветной «таблетки» с точкой."""

    def paint(self, painter, option, index):
        opt = QStyleOptionViewItem(option)
        self.initStyleOption(opt, index)
        opt.text = ""
        widget = option.widget
        style = widget.style() if widget is not None else QApplication.style()
        style.drawControl(QStyle.ControlElement.CE_ItemViewItem, opt, painter, widget)

        st = index.data(STATUS_ROLE)
        if st not in STATUS_COLORS:
            return
        bg, fg, dot = (QColor(c) for c in pill(st))
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        font = QFont(option.font)
        font.setBold(True)
        painter.setFont(font)
        text = STATUS_TEXT[st]
        width = painter.fontMetrics().horizontalAdvance(text) + 38
        height = 24.0
        r = QRectF(option.rect.left() + 8, option.rect.center().y() - height / 2 + 0.5, width, height)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(bg)
        painter.drawRoundedRect(r, height / 2, height / 2)
        painter.setBrush(dot)
        painter.drawEllipse(QPointF(r.left() + 13, r.center().y()), 3.5, 3.5)
        painter.setPen(fg)
        painter.drawText(
            QRectF(r.left() + 24, r.top(), width - 26, height),
            int(Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft), text
        )
        painter.restore()


class DaysDelegate(QStyledItemDelegate):
    """Оставшиеся дни: полоска остатка срока + число."""

    def paint(self, painter, option, index):
        opt = QStyleOptionViewItem(option)
        self.initStyleOption(opt, index)
        text = opt.text
        opt.text = ""
        widget = option.widget
        style = widget.style() if widget is not None else QApplication.style()
        style.drawControl(QStyle.ControlElement.CE_ItemViewItem, opt, painter, widget)

        st = index.data(STATUS_ROLE)
        ratio = index.data(RATIO_ROLE)
        if st not in BAR_COLORS or ratio is None:
            return
        c1, c2 = (QColor(c) for c in BAR_COLORS[st])
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)

        text_w = 64
        rect = option.rect
        track = QRectF(rect.left() + 8, rect.center().y() - 3, max(20, rect.width() - text_w - 20), 6)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(TC("track"))
        painter.drawRoundedRect(track, 3, 3)

        fill = QRectF(track.left(), track.top(), track.width() * float(ratio), track.height())
        g = QLinearGradient(fill.topLeft(), fill.topRight())
        g.setColorAt(0, c1)
        g.setColorAt(1, c2)
        painter.setBrush(QBrush(g))
        painter.drawRoundedRect(fill, 3, 3)

        font = QFont(option.font)
        font.setBold(st != "ok")
        painter.setFont(font)
        painter.setPen(QColor(pill(st)[1]) if st != "ok" else TC("text"))
        painter.drawText(
            QRectF(track.right() + 8, rect.top(), text_w, rect.height()),
            int(Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft), text
        )
        painter.restore()


class _StatusShim:
    """Мини-замена QStatusBar: строка статуса внутри скруглённого окна."""

    def __init__(self, label):
        self.label = label

    def showMessage(self, text, timeout=0):
        self.label.setText(text)

    def clearMessage(self):
        self.label.setText("")


# ---------------------------------------------------------------------------
# Главное окно
# ---------------------------------------------------------------------------

class MainWindow(QMainWindow):
    def __init__(self, db: Database, cfg: dict):
        super().__init__()
        self.db = db
        self.cfg = cfg
        self._tray_hint_allowed = True
        self.filter_mode = "all"
        self._fade = None

        self.setWindowTitle(f"{APP_TITLE} — {COMPANY_NAME}")
        self.setWindowIcon(make_icon())
        self.setWindowFlags(
            Qt.WindowType.Window | Qt.WindowType.FramelessWindowHint |
            Qt.WindowType.WindowMinMaxButtonsHint
        )
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground, True)
        m = WindowFrame.MARGIN
        self.setMinimumSize(1080 + 2 * m, 620 + 2 * m)
        w0, h0 = 1180 + 2 * m, 740 + 2 * m
        try:
            avail = QApplication.primaryScreen().availableGeometry()
            w0, h0 = min(w0, avail.width()), min(h0, avail.height())
            self.setMinimumSize(min(1080 + 2 * m, avail.width()), min(620 + 2 * m, avail.height()))
        except Exception:
            pass
        self.resize(w0, h0)

        self.frame = WindowFrame(self)
        self.setCentralWidget(self.frame)

        self.titlebar = TitleBar(self)
        self.frame.root.addWidget(self.titlebar)

        body = QWidget()
        root = QVBoxLayout(body)
        root.setContentsMargins(22, 4, 22, 12)
        root.setSpacing(14)
        self.frame.root.addWidget(body, stretch=1)

        # --- шапка: сотрудник + добавить удостоверение
        self.emp_combo = QComboBox()
        self.emp_combo.setFixedWidth(200)
        self.emp_combo.setToolTip("Выберите сотрудника или «Все сотрудники».")
        self.emp_combo.currentIndexChanged.connect(lambda *a: self.refresh_table())

        self.act_add_emp = QAction("Добавить сотрудника", self)
        self.act_edit_emp = QAction("Изменить сотрудника", self)
        self.act_del_emp = QAction("Удалить сотрудника", self)
        self.act_add_emp.triggered.connect(lambda *a: self.add_employee())
        self.act_edit_emp.triggered.connect(lambda *a: self.edit_employee())
        self.act_del_emp.triggered.connect(lambda *a: self.delete_employee())
        menu_emp = QMenu(self)
        menu_emp.addAction(self.act_add_emp)
        menu_emp.addAction(self.act_edit_emp)
        menu_emp.addAction(self.act_del_emp)
        menu_emp.addSeparator()
        act_import = QAction("Импорт из файла (отчёт из письма, Excel, CSV)…", self)
        act_tpl = QAction("Шаблон для заполнения (Excel)…", self)
        act_import.triggered.connect(lambda *a: self.import_data())
        act_tpl.triggered.connect(lambda *a: save_template_action(self))
        menu_emp.addAction(act_import)
        menu_emp.addAction(act_tpl)
        menu_emp.addSeparator()
        act_wizard = QAction("Мастер настройки…", self)
        act_wizard.triggered.connect(lambda *a: cert_app().show_wizard())
        menu_emp.addAction(act_wizard)
        self.btn_emp_menu = QPushButton("Сотрудники")
        self.btn_emp_menu.setMinimumWidth(130)
        self.btn_emp_menu.setMenu(menu_emp)
        self.btn_emp_menu.setToolTip("Добавить, изменить или удалить сотрудника.")

        self.btn_add_cert = QPushButton("+ Удостоверение")
        self.btn_add_cert.setObjectName("primary")
        self.btn_add_cert.setMinimumWidth(160)
        self.btn_add_cert.setToolTip("Добавить удостоверение выбранному сотруднику (Ctrl+N).")
        self.btn_add_cert.clicked.connect(lambda *a: self.add_cert())
        self.add_shadow = QGraphicsDropShadowEffect()
        self.add_shadow.setBlurRadius(26)
        self.add_shadow.setOffset(0, 6)
        self.add_shadow.setColor(QColor(76, 111, 255, 110))
        self.btn_add_cert.setGraphicsEffect(self.add_shadow)

        self.titlebar.mid.addWidget(self.emp_combo)
        self.titlebar.mid.addWidget(self.btn_emp_menu)
        self.titlebar.mid.addSpacing(6)
        self.titlebar.mid.addWidget(self.btn_add_cert)

        # --- карточки со счётчиками
        cards = QHBoxLayout()
        cards.setSpacing(12)
        self.card_ok = StatCard("Действуют", "ok_txt", "#22A06B")
        self.card_warn = StatCard("Истекают скоро", "warn_txt", "#F0A020")
        self.card_exp = StatCard("Просрочены", "bad_txt", "#E53935")
        self._cards = {"ok": self.card_ok, "warn": self.card_warn, "expired": self.card_exp}
        for key, card in self._cards.items():
            card.clicked.connect(lambda k=key: self._toggle_filter(k))
            cards.addWidget(card)
        root.addLayout(cards)

        # --- поиск и фильтры
        flt = QHBoxLayout()
        flt.setSpacing(12)
        self.ed_search = QLineEdit()
        self.ed_search.setPlaceholderText("Поиск по названию или сотруднику (Ctrl+F)")
        self.ed_search.setClearButtonEnabled(True)
        self.ed_search.textChanged.connect(lambda *a: self.refresh_table())

        seg = QFrame()
        seg.setObjectName("segment")
        seg_lay = QHBoxLayout(seg)
        seg_lay.setContentsMargins(4, 4, 4, 4)
        seg_lay.setSpacing(2)
        self.chip_group = QButtonGroup(self)
        self.chip_group.setExclusive(True)
        self.chips = {}
        for key, text in (("all", "Все"), ("ok", "Действуют"), ("warn", "Истекают"),
                          ("expired", "Просрочены"), ("attention", "Требуют внимания")):
            b = QPushButton(text)
            b.setObjectName("chip")
            b.setCheckable(True)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.setChecked(key == "all")
            b.clicked.connect(lambda _=False, k=key: self.set_filter(k))
            self.chip_group.addButton(b)
            seg_lay.addWidget(b)
            self.chips[key] = b

        flt.addWidget(self.ed_search, stretch=1)
        flt.addWidget(seg)
        root.addLayout(flt)

        # --- таблица
        self.table = QTableWidget(0, 6)
        self.table.setHorizontalHeaderLabels([
            "Название", "Дата выдачи", "Действует до", "Осталось", "Статус", "Сотрудник"
        ])
        hh = self.table.horizontalHeader()
        hh.setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        for col in (1, 2, 5):
            hh.setSectionResizeMode(col, QHeaderView.ResizeMode.ResizeToContents)
        hh.setSectionResizeMode(3, QHeaderView.ResizeMode.Fixed)
        hh.setSectionResizeMode(4, QHeaderView.ResizeMode.Fixed)
        self.table.setColumnWidth(3, 200)
        self.table.setColumnWidth(4, 150)
        hh.setHighlightSections(False)
        hh.setDefaultAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        self.table.verticalHeader().setDefaultSectionSize(S(46))
        self.table.verticalHeader().setVisible(False)
        self.table.setAlternatingRowColors(False)
        self.table.setShowGrid(False)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setItemDelegateForColumn(3, DaysDelegate(self.table))
        self.table.setItemDelegateForColumn(4, StatusDelegate(self.table))
        # по умолчанию: самые срочные (наименьший остаток дней) сверху
        hh.setSortIndicator(3, Qt.SortOrder.AscendingOrder)
        self.table.setSortingEnabled(True)
        self.table.setToolTip("Двойной клик по строке — редактирование удостоверения.")
        self.table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.table.customContextMenuRequested.connect(self.table_context_menu)
        self.table.doubleClicked.connect(lambda *a: self.edit_cert())
        root.addWidget(self.table, stretch=1)

        # --- нижняя панель
        bottom = QHBoxLayout()
        bottom.setSpacing(8)

        self.btn_edit_cert = QPushButton("Изменить")
        self.btn_del_cert = QPushButton("Удалить")
        self.btn_del_cert.setObjectName("danger")
        self.btn_edit_cert.setToolTip("Изменить выбранное удостоверение (Enter).")
        self.btn_del_cert.setToolTip("Удалить выбранное удостоверение (Delete).")
        self.btn_edit_cert.clicked.connect(lambda *a: self.edit_cert())
        self.btn_del_cert.clicked.connect(lambda *a: self.delete_cert())

        btn_help = QPushButton("Справка")
        btn_help.setToolTip("Открыть полную инструкцию (F1).")
        btn_help.clicked.connect(lambda *a: open_help())

        btn_report = QPushButton("Отчёт на почту")
        btn_report.setToolTip("Отправить отчёт по всем сотрудникам или по одному.")
        btn_report.clicked.connect(lambda *a: choose_and_send_report(self, self.db, self.cfg))

        btn_settings = QPushButton("Настройки")
        btn_settings.setToolTip("Почта, шаблоны, экспорт, бэкап, восстановление и удаление приложения.")
        btn_settings.clicked.connect(lambda *a: self.open_settings())

        bottom.addWidget(self.btn_edit_cert)
        bottom.addWidget(self.btn_del_cert)
        bottom.addStretch(1)
        bottom.addWidget(btn_help)
        bottom.addWidget(btn_report)
        bottom.addWidget(btn_settings)
        root.addLayout(bottom)

        # --- строка статуса и подпись
        foot = QHBoxLayout()
        self.status_label = QLabel("Готово")
        self.status_label.setObjectName("caption")
        dev = QLabel(f"Разработал: {DEVELOPER_NAME} · {APP_CREATED_DATE} · v{APP_VERSION}")
        dev.setObjectName("caption")
        foot.addWidget(self.status_label, stretch=1)
        foot.addWidget(dev)
        root.addLayout(foot)
        self._status_shim = _StatusShim(self.status_label)

        self.table.itemSelectionChanged.connect(self._update_buttons)

        # --- горячие клавиши
        QShortcut(QKeySequence("Ctrl+F"), self, activated=lambda: (self.ed_search.setFocus(), self.ed_search.selectAll()))
        QShortcut(QKeySequence("Ctrl+N"), self, activated=self.add_cert)
        QShortcut(QKeySequence("F5"), self, activated=self.refresh_table)
        QShortcut(QKeySequence("F1"), self, activated=open_help)
        for key, fn in (("Delete", self.delete_cert), ("Return", self.edit_cert), ("Enter", self.edit_cert)):
            sc = QShortcut(QKeySequence(key), self.table, activated=fn)
            sc.setContext(Qt.ShortcutContext.WidgetShortcut)

        self.statusBar().showMessage("Готово")
        self.load_employees()

    # ---- служебное
    def statusBar(self):  # noqa: N802 — замена QStatusBar строкой внутри окна
        return self._status_shim

    def set_filter(self, key: str):
        self.filter_mode = key
        if key in self.chips and not self.chips[key].isChecked():
            self.chips[key].setChecked(True)
        for k, card in self._cards.items():
            card.set_active(k == key)
        self.refresh_table()

    def _toggle_filter(self, key: str):
        self.set_filter("all" if self.filter_mode == key else key)

    def toggle_maximize(self):
        if self.isMaximized():
            self.showNormal()
        else:
            self.showMaximized()

    def bring_to_front(self):
        state = self.windowState() & ~Qt.WindowState.WindowMinimized
        self.setWindowState(state)
        self.show()
        self.raise_()
        self.activateWindow()

    def changeEvent(self, e):
        if e.type() == QEvent.Type.WindowStateChange and hasattr(self, "frame"):
            mx = self.isMaximized() or self.isFullScreen()
            self.frame.set_maximized(mx)
            self.titlebar.set_maximized(mx)
        super().changeEvent(e)

    def showEvent(self, e):
        super().showEvent(e)
        try:
            self.setWindowOpacity(0.0)
            self._fade = QPropertyAnimation(self, b"windowOpacity", self)
            self._fade.setDuration(220)
            self._fade.setStartValue(0.0)
            self._fade.setEndValue(1.0)
            self._fade.finished.connect(lambda: self.setWindowOpacity(1.0))
            self._fade.start()
            QTimer.singleShot(700, lambda: self.setWindowOpacity(1.0))
        except Exception:
            self.setWindowOpacity(1.0)

    def _update_buttons(self):
        has_cert = self.selected_cert_id() is not None
        self.btn_edit_cert.setEnabled(has_cert)
        self.btn_del_cert.setEnabled(has_cert)
        single = bool(self.current_employee_id())
        self.btn_add_cert.setEnabled(single)
        self.add_shadow.setEnabled(single)
        self.act_edit_emp.setEnabled(single)
        self.act_del_emp.setEnabled(single)

    def load_employees(self, keep_id=None):
        current = keep_id if keep_id is not None else self.emp_combo.currentData()
        self.emp_combo.blockSignals(True)
        self.emp_combo.clear()
        self.emp_combo.addItem("Все сотрудники", -1)
        for emp in self.db.employees():
            self.emp_combo.addItem(emp["name"], emp["id"])
        if current:
            idx = self.emp_combo.findData(current)
            if idx >= 0:
                self.emp_combo.setCurrentIndex(idx)
        self.emp_combo.blockSignals(False)
        self.refresh_table()

    def current_employee_id(self):
        """ID выбранного сотрудника или None, если выбран режим «Все сотрудники»."""
        d = self.emp_combo.currentData()
        return d if d and d > 0 else None

    def _apply_sender_email(self, email: str):
        if not email:
            return
        self.cfg["smtp_user"] = email
        self.cfg["from_addr"] = email
        save_config(self.cfg)
        self.statusBar().showMessage(
            f"E-mail {email} установлен как отправитель/логин SMTP. Проверьте пароль в настройках."
        )

    def import_data(self):
        if import_action(self, self.db):
            self.load_employees(keep_id=self.current_employee_id())
            self.refresh_table()

    def add_employee(self):
        dlg = EmployeeDialog(self, is_new=True, cfg=self.cfg)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            name, email = dlg.values()
            if not name:
                return
            new_id = self.db.add_employee(name, email)

            if dlg.use_as_sender() and email:
                self._apply_sender_email(email)

            self.load_employees(keep_id=new_id)

    def edit_employee(self):
        emp_id = self.current_employee_id()
        if not emp_id:
            return
        emp = next((e for e in self.db.employees() if e["id"] == emp_id), None)
        if not emp:
            return

        dlg = EmployeeDialog(self, emp["name"], emp["email"], is_new=False,
                             db=self.db, cfg=self.cfg, emp_id=emp_id)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            name, email = dlg.values()
            if not name:
                return
            self.db.update_employee(emp_id, name, email)

            if dlg.use_as_sender() and email:
                self._apply_sender_email(email)

            self.load_employees(keep_id=emp_id)

    def delete_employee(self):
        emp_id = self.current_employee_id()
        if not emp_id:
            return
        name = self.emp_combo.currentText()

        ok = ConfirmDialog.ask(
            self,
            "Удаление сотрудника",
            f"Вы действительно хотите удалить сотрудника «{name}»?",
            details=[
                "Будут удалены все удостоверения этого сотрудника.",
                "Отправленные уведомления и история по ним будут потеряны.",
                "Действие нельзя отменить."
            ],
            require_text="УДАЛИТЬ",
            confirm_label="Удалить навсегда"
        )
        if not ok:
            return

        self.db.delete_employee(emp_id)
        self.load_employees()

    def selected_cert_id(self):
        row = self.table.currentRow()
        if row < 0:
            return None
        item = self.table.item(row, 0)
        return item.data(ID_ROLE) if item else None

    def add_cert(self):
        emp_id = self.current_employee_id()
        if not emp_id:
            if self.emp_combo.count() <= 1:
                QMessageBox.information(self, APP_TITLE, "Сначала добавьте сотрудника.")
            else:
                QMessageBox.information(self, APP_TITLE, "Выберите сотрудника в списке сверху — удостоверение добавляется конкретному человеку.")
            return

        dlg = CertDialog(
            self,
            templates=self.db.templates(),
            notify_days=int(self.cfg.get("notify_days") or DEFAULT_NOTIFY_DAYS)
        )
        if dlg.exec() == QDialog.DialogCode.Accepted:
            name, start_iso, end_iso, period_months, period_text = dlg.values()
            self.db.add_cert(emp_id, name, start_iso, end_iso, period_months, period_text)
            self.refresh_table()
            self._schedule_force_check()

    def edit_cert(self):
        cert_id = self.selected_cert_id()
        if not cert_id:
            return
        cert = self.db.cert(cert_id)
        if not cert:
            return

        dlg = CertDialog(
            self,
            templates=self.db.templates(),
            notify_days=int(self.cfg.get("notify_days") or DEFAULT_NOTIFY_DAYS),
            name=cert["name"],
            start_iso=cert["start_date"],
            end_iso=cert["end_date"],
            period_months=cert["period_months"] or 0
        )
        if dlg.exec() == QDialog.DialogCode.Accepted:
            name, start_iso, end_iso, period_months, period_text = dlg.values()
            self.db.update_cert(
                cert_id, name, start_iso, end_iso,
                period_months, period_text,
                int(self.cfg.get("notify_days") or DEFAULT_NOTIFY_DAYS)
            )
            self.refresh_table()
            self._schedule_force_check()

    def delete_cert(self):
        cert_id = self.selected_cert_id()
        if not cert_id:
            return

        ok = ConfirmDialog.ask(
            self,
            "Удаление удостоверения",
            "Удалить выбранное удостоверение?",
            details=[
                "Удостоверение будет удалено без возможности восстановления.",
                "Если запись нужна для истории, сначала сделайте бэкап."
            ],
            confirm_label="Удалить"
        )
        if not ok:
            return

        self.db.delete_cert(cert_id)
        self.refresh_table()

    def table_context_menu(self, pos):
        menu = QMenu(self)
        act_add = QAction("Добавить удостоверение", self)
        act_edit = QAction("Изменить", self)
        act_del = QAction("Удалить", self)

        cert_id = self.selected_cert_id()
        emp_id = self.current_employee_id()
        act_add.setEnabled(bool(emp_id))
        act_edit.setEnabled(bool(cert_id))
        act_del.setEnabled(bool(cert_id))

        act_add.triggered.connect(lambda *a: self.add_cert())
        act_edit.triggered.connect(lambda *a: self.edit_cert())
        act_del.triggered.connect(lambda *a: self.delete_cert())

        menu.addAction(act_add)
        menu.addAction(act_edit)
        menu.addAction(act_del)
        menu.exec(self.table.viewport().mapToGlobal(pos))

    def refresh_table(self):
        emp_id = self.current_employee_id()
        notify_days = int(self.cfg.get("notify_days") or DEFAULT_NOTIFY_DAYS)
        query = self.ed_search.text().strip().lower()
        mode = self.filter_mode

        names = {e["id"]: e["name"] for e in self.db.employees()}
        rows = self.db.certs(emp_id) if emp_id else self.db.certs()

        # Выбранную строку запоминаем, чтобы сохранить после обновления
        keep_id = self.selected_cert_id()

        self.table.setSortingEnabled(False)
        self.table.setRowCount(0)
        counts = {"ok": 0, "warn": 0, "expired": 0}
        shown = 0
        keep_row = -1

        for c in rows:
            d = days_left(c["end_date"])
            st = status_of(c["end_date"], notify_days)
            counts[st] += 1  # карточки показывают итог без учёта фильтров

            emp_name = names.get(c["employee_id"], "")
            if query and query not in c["name"].lower() and query not in emp_name.lower():
                continue
            if mode in ("ok", "warn", "expired") and st != mode:
                continue
            if mode == "attention" and st == "ok":
                continue

            row = self.table.rowCount()
            self.table.insertRow(row)
            shown += 1

            it_name = SortItem(c["name"])
            it_name.setData(ID_ROLE, c["id"])
            if c["period_text"]:
                it_name.setToolTip(f"Периодичность: {c['period_text']}")

            it_start = SortItem(iso_to_display(c["start_date"]))
            it_start.setData(Qt.ItemDataRole.UserRole, c["start_date"])

            it_end = SortItem(iso_to_display(c["end_date"]))
            it_end.setData(Qt.ItemDataRole.UserRole, c["end_date"])

            try:
                total_days = max(1, (date.fromisoformat(c["end_date"]) - date.fromisoformat(c["start_date"])).days)
            except Exception:
                total_days = 365
            ratio = 1.0 if st == "expired" else max(0.04, min(1.0, d / total_days))

            it_days = SortItem(days_text(d))
            it_days.setData(Qt.ItemDataRole.UserRole, d)
            it_days.setData(STATUS_ROLE, st)
            it_days.setData(RATIO_ROLE, ratio)

            it_status = SortItem(STATUS_TEXT[st])
            it_status.setData(Qt.ItemDataRole.UserRole, STATUS_ORDER[st])
            it_status.setData(STATUS_ROLE, st)

            it_emp = SortItem(emp_name)
            it_emp.setToolTip(emp_name)

            items = [it_name, it_start, it_end, it_days, it_status, it_emp]

            if st == "warn":
                for it in items:
                    it.setBackground(TC("row_warn_bg"))
                    it.setForeground(TC("warn_txt"))
            elif st == "expired":
                for it in items:
                    it.setBackground(TC("row_exp_bg"))
                    it.setForeground(TC("bad_txt"))
                    f = it.font()
                    f.setBold(True)
                    it.setFont(f)
            else:
                it_status.setForeground(TC("ok_sm"))

            for col, it in enumerate(items):
                self.table.setItem(row, col, it)
            if keep_id is not None and c["id"] == keep_id:
                keep_row = row

        self.table.setSortingEnabled(True)

        # Колонка «Сотрудник» нужна только в режиме «Все сотрудники»
        self.table.setColumnHidden(5, emp_id is not None)

        if keep_id is not None:
            for r in range(self.table.rowCount()):
                it = self.table.item(r, 0)
                if it is not None and it.data(ID_ROLE) == keep_id:
                    self.table.selectRow(r)
                    break

        for key, card in self._cards.items():
            card.set_value(counts[key])

        total = sum(counts.values())
        if not names:
            self.statusBar().showMessage("Добавьте сотрудника, чтобы начать учёт удостоверений.")
        elif total == 0:
            self.statusBar().showMessage("Удостоверений пока нет. Нажмите «Добавить удостоверение» (Ctrl+N).")
        elif shown == 0:
            self.statusBar().showMessage("Ничего не найдено — измените поиск или фильтр.")
        else:
            self.statusBar().showMessage(f"Показано: {shown} из {total}")

        self._update_buttons()
        app = cert_app()
        if hasattr(app, "update_tray_state"):
            app.update_tray_state()

    def open_settings(self):
        dlg = SettingsDialog(self, self.cfg, self.db)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            self.refresh_table()

    def _schedule_force_check(self):
        app = cert_app()
        if hasattr(app, "run_daily_check"):
            QTimer.singleShot(1200, lambda: self._safe_force_check(app))

    def _safe_force_check(self, app):
        try:
            app.run_daily_check(force=True)
        except Exception:
            log_error("Ошибка внеплановой проверки:\n" + traceback.format_exc())

    def closeEvent(self, event):
        if self._tray_hint_allowed:
            event.ignore()

            try:
                self.hide()

                if not self.cfg.get("tray_hint_shown"):
                    self.cfg["tray_hint_shown"] = True
                    save_config(self.cfg)

                    app = cert_app()
                    if hasattr(app, "notify_tray"):
                        app.notify_tray(
                            APP_TITLE,
                            "Приложение продолжает работать в трее. "
                            "Для выхода — меню иконки → «Выход»."
                        )
            except Exception:
                log_error("Ошибка closeEvent:\n" + traceback.format_exc())
        else:
            event.accept()


# ---------------------------------------------------------------------------
# Приложение и трей
# ---------------------------------------------------------------------------

class TrayIndicator(QObject):
    """Анимированная иконка в трее: цвет и скорость пульсации зависят от сроков удостоверений."""
    COLORS = {"none": "#8A93AB", "ok": "#22A06B", "warn": "#F0A020", "expired": "#E53935"}
    PERIOD = {"none": 4.0, "ok": 3.6, "warn": 1.8, "expired": 0.9}

    def __init__(self, tray: QSystemTrayIcon, parent=None):
        super().__init__(parent)
        self.tray = tray
        self.state = "none"
        self._t0 = time.monotonic()
        self._base = make_icon().pixmap(64, 64)
        self._timer = QTimer(self)
        self._timer.setInterval(100)
        self._timer.timeout.connect(self._tick)
        self._timer.start()

    def set_state(self, state: str, tooltip: str):
        if state != self.state:
            self.state = state
            self._t0 = time.monotonic()
        self.tray.setToolTip(tooltip)
        self._tick()

    def _tick(self):
        try:
            if self.tray.isVisible():
                self.tray.setIcon(QIcon(self.frame()))
        except Exception:
            pass

    def frame(self, phase: float = None) -> QPixmap:
        st = self.state
        if phase is None:
            phase = ((time.monotonic() - self._t0) / self.PERIOD[st]) % 1.0
        color = QColor(self.COLORS[st])
        pm = QPixmap(64, 64)
        pm.fill(Qt.GlobalColor.transparent)
        p = QPainter(pm)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
        p.drawPixmap(QRectF(0, 0, 54, 54), self._base, QRectF(0, 0, 64, 64))

        cx, cy = 45.0, 45.0
        # расходящееся кольцо
        ring = QColor(color)
        ring.setAlpha(int(190 * (1 - phase)))
        p.setPen(QPen(ring, 3.5))
        p.setBrush(Qt.BrushStyle.NoBrush)
        rr = 14 + 10 * phase
        p.drawEllipse(QPointF(cx, cy), rr, rr)

        # значок статуса (для просрочки слегка «бьётся»)
        scale = 1.0 + (0.10 * math.sin(phase * 2 * math.pi) if st == "expired" else
                       0.05 * math.sin(phase * 2 * math.pi))
        r = 14.5 * scale
        p.setPen(QPen(QColor("#FFFFFF"), 3))
        p.setBrush(color)
        p.drawEllipse(QPointF(cx, cy), r, r)

        p.setPen(QPen(QColor("#FFFFFF"), 3.6, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap,
                      Qt.PenJoinStyle.RoundJoin))
        if st in ("warn", "expired"):
            p.drawLine(QPointF(cx, cy - 7), QPointF(cx, cy + 1.5))
            p.drawPoint(QPointF(cx, cy + 7))
        elif st == "ok":
            p.drawPolyline([QPointF(cx - 6, cy + 0.5), QPointF(cx - 1.5, cy + 5), QPointF(cx + 6.5, cy - 5)])
        else:
            p.drawPoint(QPointF(cx, cy))
        p.end()
        return pm


def windows_version():
    """(major, build) для Windows, иначе (0, 0)."""
    try:
        v = sys.getwindowsversion()
        return v.major, v.build
    except AttributeError:
        return 0, 0


def toasts_supported() -> bool:
    """Уведомления в Центре уведомлений есть только в Windows 10 и новее."""
    return windows_version()[0] >= 10


def prepare_qt() -> None:
    """Настройки Qt до создания QApplication. В Qt 5 масштабирование под DPI надо включать вручную."""
    if not IS_LEGACY_EDITION:
        return
    try:
        QApplication.setAttribute(Qt.ApplicationAttribute.AA_EnableHighDpiScaling, True)
        QApplication.setAttribute(Qt.ApplicationAttribute.AA_UseHighDpiPixmaps, True)
    except Exception:
        pass
    try:
        from PySide6.QtGui import QGuiApplication
        QGuiApplication.setHighDpiScaleFactorRoundingPolicy(
            Qt.HighDpiScaleFactorRoundingPolicy.PassThrough)
    except Exception:
        pass


CERT_APP = None


def cert_app():
    """Контроллер программы (CertApp), а если его нет, обычный QApplication."""
    return CERT_APP or QApplication.instance()


class CertApp(QObject):
    """Главный объект программы: окно, трей, таймеры, письма, обновления.

    Намеренно НЕ наследует QApplication: в PySide2 (редакция для Windows 7/8) питоновские
    наследники QApplication портят память. Обычный QApplication лежит внутри (self.qapp),
    а все его методы доступны через этот объект (exec, quit, processEvents и т. д.)."""
    mail_processed = Signal()

    def __init__(self, argv):
        global CERT_APP
        prepare_qt()
        self.qapp = QApplication(argv)
        super().__init__()
        CERT_APP = self
        self.setApplicationName(APP_NAME)
        self.setQuitOnLastWindowClosed(False)
        self.setStyle("Fusion")

        self.cfg = load_config()
        global UI_SCALE
        if self.cfg.get("big_font"):
            UI_SCALE = 1.25
            f = QFont(self.qapp.font())
            if f.pointSizeF() > 0:
                f.setPointSizeF(f.pointSizeF() * UI_SCALE)
                self.qapp.setFont(f)
        theme.set_theme(theme.resolve(self.cfg.get("theme", "light")))
        self.setStyleSheet(build_style(UI_SCALE))
        self.db = Database()
        self._toast_procs = []
        self._mail_worker = None
        self.update_info = None
        self._upd_worker = None
        self._upd_parent = None
        self._fail_notified = set()
        register_toast_app()
        self.window = MainWindow(self.db, self.cfg)

        self.tray = QSystemTrayIcon(make_icon(), self)
        self.tray.setToolTip(f"{APP_TITLE} — {COMPANY_NAME}")

        menu = QMenu()
        act_open = QAction("Открыть", self)
        act_check = QAction("Проверить сроки сейчас", self)
        act_report = QAction("Отчёт руководству", self)
        act_log = QAction("Журнал отправки писем", self)
        self.act_update = QAction("Обновить", self)
        self.act_update.setVisible(False)
        self.act_update.triggered.connect(lambda *a: self.show_update_dialog())
        act_quit = QAction("Выход", self)

        act_open.triggered.connect(lambda *a: self.show_window())
        act_check.triggered.connect(lambda *a: self.run_daily_check(force=True))
        act_report.triggered.connect(lambda *a: choose_and_send_report(self.window, self.db, self.cfg))
        act_log.triggered.connect(lambda *a: self.show_mail_log())
        act_quit.triggered.connect(lambda *a: self.quit_app())

        menu.addAction(act_open)
        menu.addAction(act_check)
        menu.addAction(act_report)
        menu.addAction(act_log)
        menu.addAction(self.act_update)
        menu.addSeparator()
        menu.addAction(act_quit)

        self.tray.setContextMenu(menu)
        self.tray.activated.connect(self._on_tray_activated)
        self.tray.show()
        self.indicator = TrayIndicator(self.tray, self)
        self.update_tray_state()

        self.timer = QTimer(self)
        # каждые 10 минут: экранные уведомления + отправка писем (и повтор неудачных)
        self.timer.setInterval(10 * 60 * 1000)
        self.timer.timeout.connect(self.run_daily_check)
        self.timer.start()

        QTimer.singleShot(5000, self.run_daily_check)
        self._tg_worker = None
        self._wizard = None
        # существующим пользователям мастер не показываем: у них уже есть сотрудники или почта
        if not self.cfg.get("wizard_done") and (self.db.employees() or self.cfg.get("smtp_host")):
            self.cfg["wizard_done"] = True
            save_config(self.cfg)
        if (not self.cfg.get("wizard_done") and "--minimized" not in sys.argv
                and "--selftest" not in sys.argv):
            QTimer.singleShot(700, self.show_wizard)

    def apply_theme(self):
        """Переключает тему без перезапуска: стили, значки, карточки и таблица."""
        theme.set_theme(theme.resolve(self.cfg.get("theme", "light")))
        self.setStyleSheet(build_style(UI_SCALE))
        for w in self.qapp.allWidgets():
            if hasattr(w, "retheme"):
                try:
                    w.retheme()
                except Exception:                               # noqa: BLE001
                    log_error("retheme:\n" + traceback.format_exc())
        try:
            self.window.load_employees()
        except Exception:                                       # noqa: BLE001
            log_error("Обновление таблицы после смены темы:\n" + traceback.format_exc())
        for w in self.qapp.allWidgets():
            w.update()

    def show_wizard(self):
        """Мастер первоначальной настройки (почта, Telegram, первое удостоверение)."""
        if self._wizard is not None:
            return
        self.show_window()
        self._wizard = FirstRunWizard(self.window, self.db, self.cfg,
                                      add_cert_cb=self._wizard_add_cert)
        try:
            self._wizard.exec()
        finally:
            self._wizard = None
        self.window.load_employees()
        self.run_daily_check()

    def _wizard_add_cert(self, emp_id: int) -> bool:
        dlg = CertDialog(self._wizard, templates=self.db.templates(),
                         notify_days=int(self.cfg.get("notify_days") or DEFAULT_NOTIFY_DAYS))
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return False
        name, start_iso, end_iso, period_months, period_text = dlg.values()
        self.db.add_cert(emp_id, name, start_iso, end_iso, period_months, period_text)
        return True

    def poll_telegram_bindings(self):
        """Сотрудники, которым выдана ссылка-приглашение, подключаются автоматически, как только
        нажмут «Запустить» в чате с ботом (проверка в фоне, раз в 10 минут)."""
        token = (self.cfg.get("telegram_token") or "").strip()
        if not token or self._tg_worker is not None:
            return
        waiting = {e["tg_code"]: (e["id"], e["name"]) for e in self.db.employees_waiting_telegram()}
        if not waiting:
            return

        def job():
            starts = tg.find_starts(token)
            bound = []
            for code, (emp_id, name) in waiting.items():
                m = tg.match_code(starts, code)
                if m:
                    try:
                        tg.send_message(token, m["chat_id"], tg.welcome_text(name))
                    except Exception as e:                      # noqa: BLE001
                        log_error(f"Приветствие в Telegram: {e}")
                    bound.append((emp_id, m["chat_id"], m["name"]))
            return bound

        worker = CallWorker(job, self)
        worker.done.connect(self._on_tg_polled)
        self._tg_worker = worker
        worker.start()

    def _on_tg_polled(self, bound, err):
        worker, self._tg_worker = self._tg_worker, None
        if worker is not None:
            worker.wait(2000)
            worker.deleteLater()
        if err is not None:
            log_error("Опрос Telegram: " + tg.explain_error(err))
            return
        for emp_id, chat_id, name in bound or []:
            self.db.set_employee_telegram(emp_id, chat_id, name)
            emp = self.db.employee(emp_id)
            self.notify_tray("Telegram подключён", f"{emp['name']}: уведомления будут приходить в Telegram.",
                             QSystemTrayIcon.MessageIcon.Information, 8000)
        if bound:
            self.run_daily_check()

    def __getattr__(self, name):
        # вызывается только если у CertApp нет такого атрибута: отдаём QApplication
        qapp = self.__dict__.get("qapp")
        if qapp is None or name.startswith("__"):
            raise AttributeError(name)
        return getattr(qapp, name)

    def show_window(self):
        self.window.bring_to_front()

    def _on_tray_activated(self, reason):
        if reason in (
            QSystemTrayIcon.ActivationReason.DoubleClick,
            QSystemTrayIcon.ActivationReason.Trigger
        ):
            self.show_window()

    def notify_tray(self, title: str, text: str,
                    icon=QSystemTrayIcon.MessageIcon.Information,
                    msecs: int = 12000):
        try:
            if getattr(self, "tray", None) and self.tray.isVisible():
                self.tray.showMessage(title, text, icon, msecs)
        except Exception as e:
            log_error(f"Ошибка трей-уведомления: {e}")

    def notify_system(self, toasts, fallback):
        """
        Уведомления Windows 10/11: показываются и остаются в Центре уведомлений.
        Если это не Windows или показать не удалось — вызывается fallback (всплывашка из трея).
        """
        if (sys.platform == "win32" and toasts and toasts_supported()
                and self.cfg.get("windows_toasts", True)):
            try:
                if self._send_windows_toasts(toasts, fallback):
                    return
            except Exception:
                log_error("Ошибка уведомления Windows:\n" + traceback.format_exc())
        fallback()

    def _send_windows_toasts(self, toasts, fallback, program: str = "powershell.exe") -> bool:
        icon = toast_icon_path()
        payload = [
            {"tag": t["tag"], "xml": build_toast_xml(t["title"], t["text"], icon)}
            for t in toasts
        ]
        env = QProcessEnvironment.systemEnvironment()
        env.insert("CT_TOASTS", base64.b64encode(
            json.dumps(payload, ensure_ascii=False).encode("utf-8")).decode("ascii"))
        env.insert("CT_AUMID", TOAST_AUMID)

        script_path = os.path.join(data_dir(), "toast.ps1")
        with open(script_path, "w", encoding="utf-8") as f:
            f.write(TOAST_PS_SCRIPT)
        args = ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", script_path]

        proc = QProcess(self)
        proc.setProcessEnvironment(env)
        try:  # без мелькающего чёрного окна PowerShell
            def _no_window(a):
                a.flags |= 0x08000000  # CREATE_NO_WINDOW
            proc.setCreateProcessArgumentsModifier(_no_window)
        except Exception:
            pass
        state = {"handled": False}

        def fail(reason: str):
            if state["handled"]:
                return
            state["handled"] = True
            log_error(f"Уведомление Windows не показано: {reason}")
            fallback()

        def finished(code, status):
            err = bytes(proc.readAllStandardError()).decode("utf-8", "ignore").strip()
            if proc in self._toast_procs:
                self._toast_procs.remove(proc)
            proc.deleteLater()
            if code != 0 or status != QProcess.ExitStatus.NormalExit:
                fail(f"код {code}: {err[:300]}")
            else:
                state["handled"] = True

        proc.finished.connect(finished)
        proc.errorOccurred.connect(
            lambda e: fail("не удалось запустить PowerShell") if e == QProcess.ProcessError.FailedToStart else None
        )
        self._toast_procs.append(proc)
        proc.start(program, args)
        return True

    def quit_app(self):
        self.window._tray_hint_allowed = False
        self.window.close()
        self.tray.hide()
        self.quit()

    def update_tray_state(self):
        try:
            notify_days = int(self.cfg.get("notify_days") or DEFAULT_NOTIFY_DAYS)
            counts = {"ok": 0, "warn": 0, "expired": 0}
            for c in self.db.certs():
                counts[status_of(c["end_date"], notify_days)] += 1
            if counts["expired"]:
                state = "expired"
            elif counts["warn"]:
                state = "warn"
            elif counts["ok"]:
                state = "ok"
            else:
                state = "none"
            tip = (f"{APP_TITLE}\nПросрочено: {counts['expired']}\n"
                   f"Истекают: {counts['warn']}\nВ порядке: {counts['ok']}")
            self.indicator.set_state(state, tip)
        except Exception:
            log_error("update_tray_state:\n" + traceback.format_exc())

    def check_updates(self, manual: bool = False, parent=None):
        repo = update_repo(self.cfg)
        if not repo:
            if manual:
                QMessageBox.information(parent or self.window, APP_TITLE,
                                        "Адрес источника обновлений не задан в программе.")
            return
        if getattr(self, "_upd_worker", None) is not None:
            return
        self._upd_parent = parent
        w = UpdateCheckWorker(repo, self)
        self._upd_worker = w
        w.result.connect(lambda info, err: self._on_update_checked(info, err, manual))
        w.start()

    def _on_update_checked(self, info, err: str, manual: bool):
        w, self._upd_worker = self._upd_worker, None
        if w is not None:
            w.wait(2000)
            w.deleteLater()
        parent = self._upd_parent or self.window
        self.cfg["update_last_check"] = to_iso(date.today())
        save_config(self.cfg)
        if err or info is None:
            log_error(f"Проверка обновлений: {err}")
            if manual:
                QMessageBox.warning(parent, APP_TITLE, "Не удалось проверить обновления:\n" + err)
            return
        if not info.get("exe_url") or not info.get("sha_url"):
            # релиз уже создан, но GitHub ещё собирает exe — подождём до следующей проверки
            err = "в релизе пока нет файлов обновления (идёт сборка), попробуйте через несколько минут"
            if manual:
                QMessageBox.information(parent, APP_TITLE, err[0].upper() + err[1:] + ".")
            return
        if parse_version(info["version"]) <= parse_version(APP_VERSION):
            self.update_info = None
            self.act_update.setVisible(False)
            if manual:
                QMessageBox.information(parent, APP_TITLE, f"У вас последняя версия ({APP_VERSION}).")
            return
        self.update_info = info
        self.act_update.setText(f"Обновить до версии {info['version']}")
        self.act_update.setVisible(True)
        if manual:
            UpdateDialog(parent, info).exec()
        elif self.cfg.get("update_notified") != info["version"]:
            self.cfg["update_notified"] = info["version"]
            save_config(self.cfg)
            text = f"Доступна версия {info['version']}. Откройте меню значка в трее и выберите «Обновить»."
            self.notify_system([{"tag": "update", "title": "Доступно обновление", "text": text}],
                               lambda: self.notify_tray("Доступно обновление", text,
                                                        QSystemTrayIcon.MessageIcon.Information, 12000))

    def show_update_dialog(self):
        if self.update_info:
            self.show_window()
            UpdateDialog(self.window, self.update_info).exec()

    def show_mail_log(self):
        self.show_window()
        MailLogDialog(self.window, self.db, self.cfg).exec()

    def process_mail(self, force: bool = False) -> bool:
        """Отправляет всё, что должно было уйти (в фоне). Возвращает True, если отправка запущена."""
        if self._mail_worker is not None:
            return True
        mail_ok = bool(self.cfg.get("smtp_host") and self.cfg.get("from_addr"))
        tg_ok = bool((self.cfg.get("telegram_token") or "").strip())
        if not mail_ok:
            today = to_iso(date.today())
            if self._fail_notified.isdisjoint({("smtp", today)}) and (self.db.employees() or force):
                self._fail_notified.add(("smtp", today))
                self.notify_tray(APP_TITLE, "Почта не настроена: письма сотрудникам и руководителям "
                                 "не отправляются. Откройте «Настройки» → «Почта».",
                                 QSystemTrayIcon.MessageIcon.Warning, 12000)
            if not tg_ok:
                return False
        try:
            jobs = build_mail_jobs(self.db, self.cfg, force=force)
            if not mail_ok:      # без почты уходят только сообщения в Telegram
                jobs = [j for j in jobs if j.get("channel") == "telegram"]
        except Exception:
            log_error("Подготовка писем:\n" + traceback.format_exc())
            return False
        if not jobs:
            if force:
                self.notify_tray(APP_TITLE, "Все необходимые письма уже отправлены.",
                                 QSystemTrayIcon.MessageIcon.Information, 6000)
            return False
        worker = MailWorker(self.cfg, jobs, self)
        worker.finished_jobs.connect(self._on_mail_done)
        self._mail_worker = worker
        worker.start()
        return True

    def _on_mail_done(self, results):
        worker, self._mail_worker = self._mail_worker, None
        if worker is not None:
            worker.wait(2000)
            worker.deleteLater()
        try:
            summary = apply_mail_results(self.db, self.cfg, results)
        except Exception:
            log_error("Запись итогов отправки:\n" + traceback.format_exc())
            return

        for line in summary["failed"]:
            log_error("Почта: " + line)

        today = to_iso(date.today())
        new_fail = [x for x in summary["failed"] if (x, today) not in self._fail_notified]
        for x in new_fail:
            self._fail_notified.add((x, today))

        if summary["sent"]:
            text = "\n".join(summary["sent"][:6])
            self.notify_system(
                [{"tag": "mail-sent", "title": "Письма отправлены", "text": text}],
                lambda: self.notify_tray("Письма отправлены", text,
                                         QSystemTrayIcon.MessageIcon.Information, 8000)
            )
        problems = new_fail + summary["refused"]
        if problems:
            text = "\n".join(problems[:4]) + f"\nПовтор автоматически через {MAIL_RETRY_MINUTES} мин."
            self.notify_system(
                [{"tag": "mail-errors", "title": "Письмо не отправлено", "text": text}],
                lambda: self.notify_tray("Письмо не отправлено", text,
                                         QSystemTrayIcon.MessageIcon.Warning, 12000)
            )
        try:
            self.window.refresh_table()
        except Exception:
            log_error("refresh_table после отправки:\n" + traceback.format_exc())
        self.mail_processed.emit()

    def run_daily_check(self, force: bool = False):
        try:
            self.poll_telegram_bindings()
        except Exception:
            log_error("Опрос Telegram:\n" + traceback.format_exc())
        try:
            try:
                popup_items, _ = collect_notifications(self.db, self.cfg)
            except Exception:
                log_error("Ошибка проверки:\n" + traceback.format_exc())
                popup_items = []

            if popup_items:
                try:
                    has_expired = any(it[0] == "expired" for it in popup_items)
                    lines = [it[1] for it in popup_items]
                    text = "\n".join(lines[:8])

                    if len(lines) > 8:
                        text += f"\n… и ещё {len(lines) - 8}"

                    title = (
                        "ВНИМАНИЕ: просроченные удостоверения!"
                        if has_expired else
                        "Истекают сроки удостоверений"
                    )

                    play_alert_sound()

                    self.notify_system(
                        toast_items_from_popup(popup_items),
                        lambda: self.notify_tray(
                            title,
                            text,
                            QSystemTrayIcon.MessageIcon.Critical
                            if has_expired else
                            QSystemTrayIcon.MessageIcon.Warning,
                            15000
                        )
                    )
                except Exception:
                    log_error("Ошибка показа уведомления:\n" + traceback.format_exc())

            self.cfg["last_check"] = to_iso(date.today())
            save_config(self.cfg)

            self.process_mail(force=force)
            self.update_tray_state()
            if (self.cfg.get('update_auto', True) and update_repo(self.cfg)
                    and self.cfg.get('update_last_check') != to_iso(date.today())
                    and getattr(sys, 'frozen', False)):
                self.check_updates(manual=False)

            try:
                self.window.refresh_table()
            except Exception:
                log_error("Ошибка refresh_table после проверки:\n" + traceback.format_exc())

        except Exception:
            log_error("run_daily_check:\n" + traceback.format_exc())


def run_selftest() -> int:
    """Проверка собранного exe: запускается из build.bat. Ничего не пишет в рабочие данные."""
    out = os.environ.get("CERTTRACKER_SELFTEST_OUT") or os.path.join(data_dir(), "selftest.txt")
    try:
        import openpyxl  # noqa: F401  (должен быть внутри exe)
        app = CertApp(sys.argv[:1])
        app.window.refresh_table()
        assert os.path.exists(resource_path("instruction.html")), "в exe нет instruction.html"
        SettingsDialog(app.window, app.cfg, app.db)
        CalendarPopup(QDate.currentDate(), QDate(2000, 1, 1), QDate(2060, 1, 1))
        for st in ("none", "ok", "warn", "expired"):
            app.indicator.state = st
            app.indicator.frame(0.3)
        app.processEvents()
        app.tray.hide()
        msg, code = "OK", 0
    except Exception:
        msg, code = "FAIL\n" + traceback.format_exc(), 1
    try:
        with open(out, "w", encoding="utf-8") as f:
            f.write(msg)
    except Exception:
        pass
    return code


def main() -> int:
    sys.excepthook = _global_excepthook

    if "--selftest" in sys.argv:
        return run_selftest()

    if "--uninstall" in sys.argv:       # ярлык «Удалить программу» в меню «Пуск»
        prepare_qt()
        app = QApplication(sys.argv)
        app.setStyle("Fusion")
        app.setStyleSheet(build_style())
        app.setWindowIcon(make_icon())
        uninstall_flow(None)
        return 0

    single = SingleInstance("CertTracker_SingleInstance_Mutex_v2")
    if "--after-update" in sys.argv:
        for _ in range(40):   # старый экземпляр ещё закрывается
            if single.acquired():
                break
            time.sleep(0.5)
            single = SingleInstance("CertTracker_SingleInstance_Mutex_v2")
    try:
        if os.path.exists(sys.executable + ".old"):
            os.remove(sys.executable + ".old")
    except OSError:
        pass
    if not single.acquired():
        prepare_qt()
        app = QApplication(sys.argv)
        QMessageBox.information(
            None,
            APP_TITLE,
            "Программа уже запущена.\n\nПроверьте иконку в трее рядом с часами "
            "или скрытыми значками Windows."
        )
        return 0

    app = CertApp(sys.argv)
    app._single = single

    if "--minimized" not in sys.argv:
        app.window.show()
    if "--after-update" in sys.argv:
        QTimer.singleShot(2500, lambda: app.notify_tray(
            APP_TITLE, f"Программа обновлена до версии {APP_VERSION}.",
            QSystemTrayIcon.MessageIcon.Information, 8000))

    return app.exec()


if __name__ == "__main__":
    sys.exit(main())