# -*- coding: utf-8 -*-
"""
Установщик программы «Учёт служебных удостоверений» (CertTracker).

Что делает (всё автоматически, права администратора не нужны):
  1. скачивает с GitHub последнюю версию CertTracker.exe;
  2. проверяет контрольную сумму SHA-256 (файл не повреждён и не подменён);
  3. кладёт программу в выбранную папку (по умолчанию C:\\AI\\CertTracker);
  4. создаёт ярлыки на рабочем столе и в меню «Пуск»;
  5. включает автозапуск вместе с Windows (свёрнуто в трей);
  6. запускает программу.

Репозиторий для обновлений уже прописан внутри самой программы.

Запуск без окна (для опытных):
  CertTrackerSetup.exe --silent [--dir "D:\\Папка"] [--no-desktop] [--no-startmenu]
                       [--no-autostart] [--no-run]
"""
import hashlib
import json
import os
import queue
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import urllib.error
import urllib.request

# На не обновлявшихся Windows 7/8 в системном хранилище нет новых корневых сертификатов,
# и https к GitHub падает. Добавляем набор certifi, если он есть внутри установщика.
try:
    import certifi
    os.environ.setdefault("SSL_CERT_FILE", certifi.where())
except Exception:                                               # noqa: BLE001
    pass

REPO = "KreaForge/certtracker"           # редакция для Windows 10/11
REPO_LEGACY = "KreaForge/certtracker.7"  # редакция для Windows 7/8
APP_NAME = "CertTracker"
APP_TITLE = "Учёт служебных удостоверений"
SETUP_TITLE = "Установка: " + APP_TITLE
EXE_NAME = "CertTracker.exe"            # имя файла программы на диске (одинаково для обеих редакций)
ASSET_MODERN = "CertTracker.exe"        # в релизе: Windows 10 (1809+) и 11
ASSET_LEGACY = "CertTracker_Win7.exe"   # в релизе: Windows 7 SP1, 8, 8.1 и старые Windows 10
DEFAULT_DIR = r"C:\AI\CertTracker"
LNK_NAME = "Учёт удостоверений.lnk"
UNINSTALL_LNK = "Удалить программу.lnk"
START_FOLDER = "Учёт удостоверений"
UNINSTALL_REG = r"Software\Microsoft\Windows\CurrentVersion\Uninstall\CertTracker"
INSTALL_MARKER = "install.marker"      # метка: папку создал установщик, её можно удалять целиком
PUBLISHER = "ООО «ТПЕС - Сервис»"
RUN_KEY = r"Software\Microsoft\Windows\CurrentVersion\Run"
MIN_EXE_SIZE = 5 * 1024 * 1024        # настоящая программа заведомо больше
IS_WIN = sys.platform == "win32"
CREATE_NO_WINDOW = 0x08000000
DETACHED = 0x00000008 | 0x00000200

LOG_PATH = os.path.join(tempfile.gettempdir(), "CertTrackerSetup_log.txt")


def is_legacy_os() -> bool:
    """True для Windows 7, 8, 8.1 и Windows 10 старее 1809: им нужна редакция на Qt 5."""
    try:
        v = sys.getwindowsversion()
        return v.major < 10 or v.build < 17763
    except AttributeError:
        return False


def log(text: str) -> None:
    try:
        with open(LOG_PATH, "a", encoding="utf-8") as f:
            f.write(time.strftime("%Y-%m-%d %H:%M:%S ") + text + "\n")
    except OSError:
        pass


class SetupError(Exception):
    """Ошибка с понятным для человека текстом."""


class Cancelled(SetupError):
    pass


# ---------------------------------------------------------------------------
# Сеть
# ---------------------------------------------------------------------------

def _open(url: str):
    req = urllib.request.Request(url, headers={"User-Agent": "CertTrackerSetup/1.0"})
    return urllib.request.urlopen(req, timeout=30)


def _net_error(e: Exception) -> str:
    if isinstance(e, urllib.error.HTTPError):
        if e.code == 404:
            return ("На GitHub пока нет готовой версии программы. "
                    "Подождите несколько минут и повторите.")
        return f"Сервер GitHub ответил ошибкой {e.code}."
    return ("Нет связи с GitHub. Проверьте подключение к интернету "
            "(или попросите администратора открыть доступ к github.com) и повторите.")


def fetch_text(url: str, retries: int = 3) -> str:
    last = None
    for i in range(retries):
        try:
            with _open(url) as r:
                return r.read().decode("utf-8", "replace")
        except Exception as e:                                  # noqa: BLE001
            last = e
            log(f"fetch_text {url}: {e}")
            if isinstance(e, urllib.error.HTTPError) and e.code == 404:
                break
            time.sleep(1.5 * (i + 1))
    raise SetupError(_net_error(last))


def download(url: str, dest: str, progress=None, cancel=None, retries: int = 4) -> None:
    """Скачивает файл с повторами при сбоях сети. progress(done, total)."""
    last = None
    for attempt in range(1, retries + 1):
        try:
            with _open(url) as r, open(dest, "wb") as f:
                total = int(r.headers.get("Content-Length") or 0)
                done = 0
                while True:
                    if cancel and cancel():
                        raise Cancelled("Установка отменена.")
                    chunk = r.read(256 * 1024)
                    if not chunk:
                        break
                    f.write(chunk)
                    done += len(chunk)
                    if progress:
                        progress(done, total)
                if total and done != total:
                    raise OSError(f"файл скачан не полностью ({done} из {total} байт)")
            return
        except Cancelled:
            raise
        except Exception as e:                                  # noqa: BLE001
            last = e
            log(f"download попытка {attempt}: {e}")
            if isinstance(e, urllib.error.HTTPError) and e.code == 404:
                break
            time.sleep(2 * attempt)
    raise SetupError(_net_error(last))


def sha256_of(path: str) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for block in iter(lambda: f.read(1024 * 1024), b""):
            h.update(block)
    return h.hexdigest().lower()


def parse_sha(text: str) -> str:
    token = (text.strip().split() or [""])[0].lower()
    if len(token) != 64 or any(c not in "0123456789abcdef" for c in token):
        raise SetupError("Файл контрольной суммы на GitHub повреждён. Повторите позже.")
    return token


# ---------------------------------------------------------------------------
# Windows: ярлыки, автозапуск, окружение
# ---------------------------------------------------------------------------

def clean_env() -> dict:
    """Окружение без служебных переменных PyInstaller (иначе запущенная из
    установщика программа попытается взять библиотеки из его временной папки)."""
    env = {k: v for k, v in os.environ.items()
           if not (k.startswith("_PYI") or k.startswith("_MEI") or k == "_MEIPASS2")}
    env["PYINSTALLER_RESET_ENVIRONMENT"] = "1"
    return env


def _run_hidden(cmd: list, env: dict = None, timeout: int = 60) -> int:
    try:
        return subprocess.run(
            cmd, env=env, timeout=timeout, capture_output=True,
            creationflags=CREATE_NO_WINDOW if IS_WIN else 0).returncode
    except Exception as e:                                      # noqa: BLE001
        log(f"run {cmd[0]}: {e}")
        return 1


def _create_lnk_com(lnk: str, target: str, args: str, workdir: str, desc: str) -> str:
    """Создаёт ярлык .lnk системным COM-интерфейсом IShellLink (без скриптов).
    Возвращает пустую строку при успехе или текст ошибки."""
    import ctypes
    from ctypes import POINTER, byref, c_int, c_long, c_ulong, c_ushort, c_ubyte, c_void_p, c_wchar_p

    class GUID(ctypes.Structure):
        _fields_ = [("a", c_ulong), ("b", c_ushort), ("c", c_ushort), ("d", c_ubyte * 8)]

    ole32 = ctypes.windll.ole32

    def guid(text: str) -> "GUID":
        g = GUID()
        if ole32.CLSIDFromString(c_wchar_p(text), byref(g)) != 0:
            raise OSError("CLSIDFromString " + text)
        return g

    def method(obj, index, *argtypes):
        vtbl = ctypes.cast(ctypes.cast(obj, POINTER(c_void_p))[0], POINTER(c_void_p))
        return ctypes.WINFUNCTYPE(c_long, c_void_p, *argtypes)(vtbl[index])

    hr_init = ole32.CoInitializeEx(None, 2)           # COINIT_APARTMENTTHREADED
    link = c_void_p()
    persist = c_void_p()
    try:
        hr = ole32.CoCreateInstance(byref(guid("{00021401-0000-0000-C000-000000000046}")), None, 1,
                                    byref(guid("{000214F9-0000-0000-C000-000000000046}")), byref(link))
        if hr != 0 or not link.value:
            return f"CoCreateInstance: 0x{hr & 0xFFFFFFFF:08X}"
        for index, value in ((20, target), (11, args), (9, workdir), (7, desc)):   # SetPath, SetArguments, ...
            if value or index == 20:
                hr = method(link, index, c_wchar_p)(link, value)
                if hr != 0:
                    return f"IShellLink[{index}]: 0x{hr & 0xFFFFFFFF:08X}"
        hr = method(link, 17, c_wchar_p, c_int)(link, target, 0)                    # SetIconLocation
        if hr != 0:
            return f"SetIconLocation: 0x{hr & 0xFFFFFFFF:08X}"
        hr = method(link, 0, POINTER(GUID), POINTER(c_void_p))(
            link, byref(guid("{0000010B-0000-0000-C000-000000000046}")), byref(persist))
        if hr != 0 or not persist.value:
            return f"QueryInterface(IPersistFile): 0x{hr & 0xFFFFFFFF:08X}"
        hr = method(persist, 6, c_wchar_p, c_int)(persist, lnk, 1)                  # Save
        if hr != 0:
            return f"IPersistFile.Save: 0x{hr & 0xFFFFFFFF:08X}"
        return ""
    except Exception as e:                                      # noqa: BLE001
        return f"{type(e).__name__}: {e}"
    finally:
        for p in (persist, link):
            if p.value:
                try:
                    method(p, 2)(p)                              # Release
                except Exception:                                # noqa: BLE001
                    pass
        if hr_init in (0, 1):
            ole32.CoUninitialize()


def special_folder(csidl: int, fallback: str) -> str:
    """Системная папка Windows (рабочий стол, «Программы» меню «Пуск») с учётом перенаправлений."""
    if IS_WIN:
        try:
            import ctypes
            buf = ctypes.create_unicode_buffer(260)
            if ctypes.windll.shell32.SHGetFolderPathW(0, csidl, 0, 0, buf) == 0 and buf.value:
                return buf.value
        except Exception:                                       # noqa: BLE001
            pass
    return fallback


def start_programs_dir() -> str:
    return special_folder(0x02, os.path.join(os.environ.get("APPDATA", ""), "Microsoft",
                                             "Windows", "Start Menu", "Programs"))


def desktop_dir() -> str:
    return special_folder(0x00, os.path.join(os.environ.get("USERPROFILE", ""), "Desktop"))


def make_shortcut(kind: str, target: str, name: str = LNK_NAME, args: str = "",
                  desc: str = APP_TITLE) -> bool:
    """kind: 'desktop' (рабочий стол) или 'start' (папка в меню «Пуск»).
    Возвращает True только если файл ярлыка реально появился на диске."""
    if not IS_WIN:
        return False
    if kind == "desktop":
        folder = desktop_dir()
    else:
        folder = os.path.join(start_programs_dir(), START_FOLDER)
    try:
        os.makedirs(folder, exist_ok=True)
    except OSError as e:
        log(f"ярлык {name}: не создать папку {folder}: {e}")
    lnk = os.path.join(folder, name)
    err = _create_lnk_com(lnk, target, args, os.path.dirname(target), desc)
    rc = 0 if not err else 1
    ok = rc == 0 and os.path.exists(lnk)
    log(f"ярлык {kind} '{name}' -> {lnk}: rc={rc}, файл={'есть' if os.path.exists(lnk) else 'НЕТ'}"
        + (f", ошибка: {err}" if err else ""))
    if ok:
        return True
    if not args:                         # запасной вариант: файл-ссылка .url (без аргументов)
        try:
            url = os.path.join(folder, name.replace(".lnk", ".url"))
            with open(url, "w", encoding="utf-8") as f:
                f.write("[InternetShortcut]\nURL=file:///" + target.replace("\\", "/")
                        + f"\nIconFile={target}\nIconIndex=0\n")
            return True
        except OSError as e:
            log(f"url-ярлык: {e}")
    return False


def remove_legacy_start_shortcut() -> None:
    """Старые версии установщика клали ярлык прямо в «Пуск», теперь он в папке."""
    if not IS_WIN:
        return
    for base in {start_programs_dir(), os.path.join(os.environ.get("APPDATA", ""), "Microsoft",
                                                    "Windows", "Start Menu", "Programs")}:
        for n in (LNK_NAME, "Учёт служебных удостоверений.lnk", "CertTracker.lnk"):
            try:
                os.remove(os.path.join(base, n))
                log(f"удалён старый ярлык {os.path.join(base, n)}")
            except OSError:
                pass


def register_uninstall(exe: str) -> bool:
    """Запись в «Параметры → Приложения» (Программы и компоненты) с кнопкой «Удалить»."""
    if not IS_WIN:
        return False
    import winreg
    try:
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, UNINSTALL_REG) as k:
            def sv(name, val, typ=winreg.REG_SZ):
                winreg.SetValueEx(k, name, 0, typ, val)
            sv("DisplayName", APP_TITLE)
            sv("Publisher", PUBLISHER)
            sv("InstallLocation", os.path.dirname(exe))
            sv("DisplayIcon", exe)
            sv("UninstallString", f'"{exe}" --uninstall')
            sv("NoModify", 1, winreg.REG_DWORD)
            sv("NoRepair", 1, winreg.REG_DWORD)
        return True
    except OSError as e:
        log(f"реестр удаления: {e}")
        return False


def set_autostart(exe: str, enable: bool) -> bool:
    if not IS_WIN:
        return False
    import winreg
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RUN_KEY, 0,
                            winreg.KEY_SET_VALUE) as key:
            if enable:
                winreg.SetValueEx(key, APP_NAME, 0, winreg.REG_SZ,
                                  f'"{exe}" --minimized')
            else:
                try:
                    winreg.DeleteValue(key, APP_NAME)
                except FileNotFoundError:
                    pass
        return True
    except OSError as e:
        log(f"автозапуск: {e}")
        return False


def data_config_path() -> str:
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    return os.path.join(base, "CertTracker", "config.json")


def write_autostart_flag(enable: bool) -> None:
    """Чтобы галочка в настройках программы совпадала с автозапуском."""
    path = data_config_path()
    cfg = {}
    try:
        if os.path.exists(path):
            with open(path, encoding="utf-8") as f:
                cfg = json.load(f)
    except Exception:                                           # noqa: BLE001
        cfg = {}
    cfg["autostart"] = bool(enable)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)


def launch(exe: str) -> None:
    try:
        subprocess.Popen([exe], env=clean_env(), cwd=os.path.dirname(exe),
                         close_fds=True, creationflags=DETACHED if IS_WIN else 0,
                         stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
                         stderr=subprocess.DEVNULL)
    except OSError as e:
        log(f"запуск: {e}")


# ---------------------------------------------------------------------------
# Установка
# ---------------------------------------------------------------------------

class Options:
    def __init__(self, target_dir=DEFAULT_DIR, desktop=True, startmenu=True,
                 autostart=True, run=True, source=None, dir_is_default=True, edition=None):
        self.target_dir = target_dir
        self.desktop = desktop
        self.startmenu = startmenu
        self.autostart = autostart
        self.run = run
        self.dir_is_default = dir_is_default
        if edition is None:
            edition = "win7" if is_legacy_os() else "modern"
        self.edition = edition
        repo = REPO_LEGACY if edition == "win7" else REPO
        self.source = (source or f"https://github.com/{repo}/releases/latest/download").rstrip("/")
        self.asset = ASSET_LEGACY if edition == "win7" else ASSET_MODERN


def normalize_dir(path: str) -> str:
    """Если выбран корень диска или чужая непустая папка - ставим в подпапку CertTracker."""
    path = os.path.normpath(os.path.expandvars(path.strip().strip('"')))
    if not path or path in (".", os.sep):
        raise SetupError("Укажите папку для установки.")
    drive, tail = os.path.splitdrive(path)
    if not tail.strip("\\/"):
        return os.path.join(path, "CertTracker")
    try:
        if (os.path.isdir(path) and os.listdir(path)
                and not os.path.exists(os.path.join(path, EXE_NAME))
                and os.path.basename(path).lower() != "certtracker"):
            return os.path.join(path, "CertTracker")
    except OSError:
        pass
    return path


def ensure_writable(path: str) -> None:
    os.makedirs(path, exist_ok=True)
    probe = os.path.join(path, ".write_test")
    with open(probe, "w") as f:
        f.write("1")
    os.remove(probe)


def free_exe(exe: str, ask_close) -> None:
    """Освобождает exe, если программа сейчас запущена."""
    old = exe + ".old"
    for attempt in range(2):
        try:
            if os.path.exists(old):
                os.remove(old)
            if os.path.exists(exe):
                os.replace(exe, old)
            return
        except OSError as e:
            log(f"exe занят: {e}")
            if attempt == 1 or not IS_WIN:
                break
            if not ask_close():
                raise SetupError("Закройте программу «Учёт удостоверений» "
                                 "(значок в трее → «Выход») и повторите установку.")
            _run_hidden(["taskkill", "/F", "/IM", EXE_NAME])
            time.sleep(2)
    raise SetupError("Не удаётся заменить файл программы: он занят. "
                     "Закройте программу и повторите установку.")


def install(opt: Options, progress=None, status=None, cancel=None, ask_close=None) -> str:
    """Выполняет установку. progress(percent 0..100), status(text). Возвращает путь к exe."""
    progress = progress or (lambda p: None)
    status = status or (lambda t: None)
    ask_close = ask_close or (lambda: True)
    notes = []

    # 1. Папка
    status("Подготовка папки…")
    target = normalize_dir(opt.target_dir)
    try:
        ensure_writable(target)
    except OSError as e:
        log(f"папка {target}: {e}")
        if opt.dir_is_default and IS_WIN:
            alt = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")),
                               "CertTracker")
            try:
                ensure_writable(alt)
            except OSError:
                raise SetupError(f"Нет прав на запись в папку {target}. Выберите другую папку.")
            notes.append(f"В {target} писать нельзя, установлено в {alt}")
            target = alt
        else:
            raise SetupError(f"Нет прав на запись в папку {target}. Выберите другую папку.")
    exe = os.path.join(target, EXE_NAME)
    part = exe + ".part"
    progress(3)

    # 2. Контрольная сумма
    status("Проверяю последнюю версию на GitHub…")
    expected = parse_sha(fetch_text(f"{opt.source}/{opt.asset}.sha256"))
    progress(6)

    # 3. Скачивание
    status("Скачиваю программу…" + (" (версия для Windows 7/8)" if opt.edition == "win7" else ""))

    def on_dl(done, total):
        if total:
            progress(6 + int(done / total * 74))
            status(f"Скачиваю программу… {done / 1048576:.1f} из {total / 1048576:.1f} МБ")

    try:
        download(f"{opt.source}/{opt.asset}", part, on_dl, cancel)

        # 4. Проверка
        status("Проверяю целостность файла…")
        size = os.path.getsize(part)
        if size < MIN_EXE_SIZE:
            raise SetupError("Скачанный файл слишком мал и не является программой. Повторите позже.")
        with open(part, "rb") as f:
            if f.read(2) != b"MZ":
                raise SetupError("Скачанный файл не является программой Windows. Повторите позже.")
        if sha256_of(part) != expected:
            raise SetupError("Контрольная сумма файла не совпала: файл повреждён при скачивании "
                             "или подменён. Установка остановлена. Повторите позже.")
        progress(84)

        # 5. Установка файла
        status("Устанавливаю программу…")
        free_exe(exe, ask_close)
        os.replace(part, exe)
    finally:
        try:
            if os.path.exists(part):
                os.remove(part)
        except OSError:
            pass
    try:
        os.remove(exe + ".old")
    except OSError:
        pass
    progress(90)

    # 6. Ярлыки
    if opt.desktop:
        status("Создаю ярлык на рабочем столе…")
        if not make_shortcut("desktop", exe) and IS_WIN:
            notes.append("Ярлык на рабочем столе создать не удалось")
    if opt.startmenu:
        status("Создаю ярлыки в меню «Пуск»…")
        remove_legacy_start_shortcut()
        ok1 = make_shortcut("start", exe)
        ok2 = make_shortcut("start", exe, UNINSTALL_LNK, "--uninstall",
                            "Удалить программу «Учёт служебных удостоверений»")
        if not (ok1 and ok2) and IS_WIN:
            notes.append(f"Ярлыки в меню «Пуск» создать не удалось (подробности: {LOG_PATH})")
    progress(95)

    # метка папки установки и запись в «Приложения»
    try:
        with open(os.path.join(target, INSTALL_MARKER), "w", encoding="utf-8") as f:
            f.write("Папка создана установщиком CertTrackerSetup. Не удаляйте этот файл.\n")
    except OSError as e:
        log(f"метка: {e}")
    if not register_uninstall(exe) and IS_WIN:
        notes.append("Запись в списке «Приложения» создать не удалось")

    # 7. Автозапуск
    status("Настраиваю автозапуск…")
    try:
        write_autostart_flag(opt.autostart)
    except OSError as e:
        log(f"config: {e}")
    if not set_autostart(exe, opt.autostart) and opt.autostart and IS_WIN:
        notes.append("Автозапуск включить не удалось (можно включить в настройках программы)")
    progress(98)

    # 8. Запуск
    if opt.run:
        status("Запускаю программу…")
        launch(exe)
    progress(100)
    status("Готово.")
    log(f"Установлено: {exe}; заметки: {notes}")
    install.notes = notes
    return exe


install.notes = []


# ---------------------------------------------------------------------------
# Окно установщика
# ---------------------------------------------------------------------------

def resource_path(name: str) -> str:
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, name)


def run_gui(source=None, edition=None) -> int:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    if IS_WIN:
        try:
            import ctypes
            try:
                ctypes.windll.shcore.SetProcessDpiAwareness(1)
            except Exception:                                   # noqa: BLE001
                ctypes.windll.user32.SetProcessDPIAware()       # Windows 7 / 8.0
        except Exception:                                       # noqa: BLE001
            pass

    BG, FG, MUTED, ACCENT = "#f5f6fa", "#1f2430", "#6b7280", "#5b6cf6"
    root = tk.Tk()
    root.title(SETUP_TITLE)
    root.configure(bg=BG)
    root.resizable(False, False)
    try:
        root.iconbitmap(resource_path("app.ico"))
    except Exception:                                           # noqa: BLE001
        pass
    try:
        scale = max(1.0, float(root.winfo_fpixels("1i")) / 96.0)
    except Exception:                                           # noqa: BLE001
        scale = 1.0
    W = int(600 * scale)          # ширина с учётом масштаба экрана; высота - по содержимому
    PAD = int(60 * scale)

    style = ttk.Style(root)
    for theme in ("vista", "clam"):
        if theme in style.theme_names():
            style.theme_use(theme)
            break
    style.configure("TFrame", background=BG)
    style.configure("TLabel", background=BG, foreground=FG, font=("Segoe UI", 10))
    style.configure("TCheckbutton", background=BG, foreground=FG, font=("Segoe UI", 10))
    style.configure("Title.TLabel", font=("Segoe UI Semibold", 17))
    style.configure("Muted.TLabel", foreground=MUTED, font=("Segoe UI", 9))
    style.configure("TButton", font=("Segoe UI", 10), padding=(14, 7))
    style.configure("Accent.TButton", font=("Segoe UI Semibold", 10), padding=(18, 8))
    style.configure("TLabelframe", background=BG)
    style.configure("TLabelframe.Label", background=BG, foreground=FG,
                    font=("Segoe UI Semibold", 10))

    head = tk.Frame(root, bg=ACCENT, height=6)
    head.pack(fill="x")
    body = ttk.Frame(root, padding=(28, 20, 28, 18))
    body.pack(fill="both", expand=True)

    btns = ttk.Frame(body)
    btns.pack(side="bottom", fill="x")
    btn_cancel = ttk.Button(btns, text="Отмена")
    btn_cancel.pack(side="right")
    btn_go = ttk.Button(btns, text="Установить", style="Accent.TButton")
    btn_go.pack(side="right", padx=(0, 8))

    ttk.Label(body, text=APP_TITLE, style="Title.TLabel").pack(anchor="w")
    ttk.Label(body, text="Установка программы на этот компьютер",
              style="Muted.TLabel").pack(anchor="w", pady=(0, 10))
    intro = ttk.Label(
        body, wraplength=W - PAD, justify="left",
        text="Установщик сам скачает свежую версию программы из интернета и настроит её. "
             "Это займёт 1–2 минуты. Ничего вводить не нужно: просто нажмите «Установить».")
    intro.pack(anchor="w", pady=(0, 12))

    box = ttk.LabelFrame(body, text=" Папка установки ", padding=(12, 8))
    box.pack(fill="x")
    dir_var = tk.StringVar(value=DEFAULT_DIR)
    row = ttk.Frame(box)
    row.pack(fill="x")
    entry = ttk.Entry(row, textvariable=dir_var, font=("Segoe UI", 10))
    entry.pack(side="left", fill="x", expand=True, ipady=3)
    btn_browse = ttk.Button(row, text="Выбрать…")
    btn_browse.pack(side="left", padx=(8, 0))
    ttk.Label(box, text="Лучше оставить как есть. Свои данные программа хранит отдельно, "
                        "поэтому их можно не бояться потерять.",
              style="Muted.TLabel", wraplength=W - PAD - int(30 * scale), justify="left").pack(anchor="w", pady=(6, 0))

    # выбор редакции программы
    detected = "win7" if is_legacy_os() else "modern"
    v_ed = tk.StringVar(value=edition or "auto")
    ed_box = ttk.LabelFrame(body, text=" Версия программы ", padding=(10, 4, 10, 6))
    ed_box.pack(fill="x", pady=(12, 0))
    ed_buttons = [
        ttk.Radiobutton(ed_box, variable=v_ed, value="auto",
                        text="Подобрать автоматически (рекомендуется): "
                             + ("Windows 7 / 8" if detected == "win7" else "Windows 10 / 11")),
        ttk.Radiobutton(ed_box, variable=v_ed, value="modern", text="Для Windows 10 / 11"),
        ttk.Radiobutton(ed_box, variable=v_ed, value="win7", text="Для Windows 7 / 8 / 8.1"),
    ]
    for rb in ed_buttons:
        rb.pack(anchor="w", pady=1)

    v_desktop = tk.BooleanVar(value=True)
    v_start = tk.BooleanVar(value=True)
    v_auto = tk.BooleanVar(value=True)
    v_run = tk.BooleanVar(value=True)
    opts = ttk.Frame(body)
    opts.pack(fill="x", pady=(12, 0))
    checks = [
        ttk.Checkbutton(opts, text="Ярлык на рабочем столе", variable=v_desktop),
        ttk.Checkbutton(opts, text="Ярлык в меню «Пуск»", variable=v_start),
        ttk.Checkbutton(opts, text="Запускать вместе с Windows (свёрнуто в трей)", variable=v_auto),
        ttk.Checkbutton(opts, text="Запустить программу после установки", variable=v_run),
    ]
    for c in checks:
        c.pack(anchor="w", pady=1)

    status_var = tk.StringVar(value="")
    status_lbl = ttk.Label(body, textvariable=status_var, wraplength=W - PAD, justify="left")
    status_lbl.pack(anchor="w", pady=(14, 4))
    bar = ttk.Progressbar(body, maximum=100, mode="determinate")

    q: "queue.Queue" = queue.Queue()
    state = {"running": False, "cancel": False, "done": False}

    def browse():
        d = filedialog.askdirectory(title="Выберите папку для установки",
                                    initialdir=os.path.dirname(dir_var.get()) or "C:\\")
        if d:
            dir_var.set(os.path.normpath(d))

    def set_enabled(on: bool):
        st = "normal" if on else "disabled"
        for w in (entry, btn_browse, *checks, *ed_buttons):
            w.configure(state=st)

    def worker(opt):
        try:
            exe = install(
                opt,
                progress=lambda p: q.put(("p", p)),
                status=lambda t: q.put(("s", t)),
                cancel=lambda: state["cancel"],
                ask_close=lambda: _ask(q))
            q.put(("ok", exe))
        except Cancelled as e:
            q.put(("cancel", str(e)))
        except SetupError as e:
            log(f"ошибка: {e}")
            q.put(("err", str(e)))
        except Exception as e:                                  # noqa: BLE001
            import traceback
            log("неожиданная ошибка:\n" + traceback.format_exc())
            q.put(("err", f"Непредвиденная ошибка: {e}\n\nЖурнал: {LOG_PATH}"))

    def _ask(queue_):
        ev, holder = threading.Event(), {}
        queue_.put(("ask", ev, holder))
        ev.wait()
        return holder.get("yes", False)

    def poll():
        try:
            while True:
                m = q.get_nowait()
                kind = m[0]
                if kind == "p":
                    bar["value"] = m[1]
                elif kind == "s":
                    status_var.set(m[1])
                elif kind == "ask":
                    holder = m[2]
                    holder["yes"] = messagebox.askyesno(
                        SETUP_TITLE,
                        "Программа «Учёт удостоверений» сейчас запущена.\n\n"
                        "Закрыть её и продолжить установку? Данные не пострадают.",
                        parent=root)
                    m[1].set()
                elif kind == "ok":
                    finish_ok()
                elif kind in ("err", "cancel"):
                    finish_err(m[1], kind == "cancel")
        except queue.Empty:
            pass
        root.after(80, poll)

    def start():
        try:
            target = normalize_dir(dir_var.get())
        except SetupError as e:
            messagebox.showwarning(SETUP_TITLE, str(e), parent=root)
            return
        is_default = os.path.normcase(os.path.normpath(dir_var.get())) == \
            os.path.normcase(os.path.normpath(DEFAULT_DIR))
        if target != os.path.normpath(dir_var.get()):
            dir_var.set(target)
        if v_ed.get() == "modern" and detected == "win7" and not messagebox.askyesno(
                SETUP_TITLE, "Ваша система старее Windows 10 (1809). Версия для Windows 10 / 11 "
                "на ней, скорее всего, не запустится.\n\nВсё равно установить её?",
                icon="warning", parent=root):
            return
        if v_ed.get() == "win7" and detected == "modern" and not messagebox.askyesno(
                SETUP_TITLE, "У вас Windows 10 / 11, для неё предназначена другая версия.\n\n"
                "Версия для Windows 7 / 8 на вашей системе запустится, но без уведомлений "
                "в Центре уведомлений Windows. Подходящую версию установщик выбирает "
                "автоматически.\n\nВсё равно установить версию для Windows 7 / 8?",
                icon="warning", parent=root):
            return
        opt = Options(target, v_desktop.get(), v_start.get(), v_auto.get(),
                      v_run.get(), source, is_default,
                      None if v_ed.get() == "auto" else v_ed.get())
        state.update(running=True, cancel=False)
        set_enabled(False)
        btn_go.configure(state="disabled")
        bar["value"] = 0
        bar.pack(fill="x", before=btns, pady=(0, 10))
        status_var.set("Начинаю установку…")
        threading.Thread(target=worker, args=(opt,), daemon=True).start()

    def finish_ok():
        state.update(running=False, done=True)
        bar["value"] = 100
        notes = list(install.notes)
        text = "Готово! Программа установлена."
        if v_run.get():
            text += " Она запущена: окно открыто, значок ищите в трее рядом с часами."
        text += "\n\nМожно сразу вводить свои удостоверения."
        if notes:
            text += "\n\nОбратите внимание:\n• " + "\n• ".join(notes)
        status_var.set(text)
        status_lbl.configure(foreground="#15803d")
        btn_go.pack_forget()
        btn_cancel.configure(text="Закрыть", style="Accent.TButton")

    def finish_err(msg, cancelled):
        state.update(running=False)
        bar.pack_forget()
        status_var.set(msg)
        status_lbl.configure(foreground="#b91c1c" if not cancelled else MUTED)
        set_enabled(True)
        btn_go.configure(state="normal", text="Повторить")

    def cancel():
        if state["running"]:
            if messagebox.askyesno(SETUP_TITLE, "Прервать установку?", parent=root):
                state["cancel"] = True
            return
        root.destroy()

    btn_browse.configure(command=browse)
    btn_go.configure(command=start)
    btn_cancel.configure(command=cancel)
    root.protocol("WM_DELETE_WINDOW", cancel)
    root.after(80, poll)
    # размер окна по содержимому (с запасом под полосу прогресса и текст результата)
    root.update_idletasks()
    H = root.winfo_reqheight() + int(70 * scale)
    W = max(W, root.winfo_reqwidth())
    root.minsize(W, H)
    root.geometry(f"{W}x{H}+{max(0, (root.winfo_screenwidth() - W) // 2)}+"
                  f"{max(0, (root.winfo_screenheight() - H) // 3)}")
    root.mainloop()
    return 0


# ---------------------------------------------------------------------------
# Точка входа
# ---------------------------------------------------------------------------

def run_silent(argv: list, source=None, edition=None) -> int:
    def val(flag):
        return argv[argv.index(flag) + 1] if flag in argv and argv.index(flag) + 1 < len(argv) else None
    target = val("--dir")
    opt = Options(target or DEFAULT_DIR,
                  desktop="--no-desktop" not in argv,
                  startmenu="--no-startmenu" not in argv,
                  autostart="--no-autostart" not in argv,
                  run="--no-run" not in argv,
                  source=source, dir_is_default=target is None, edition=edition)
    try:
        install(opt)
        return 0
    except SetupError as e:
        log(f"тихая установка: {e}")
        return 1
    except Exception as e:                                      # noqa: BLE001
        log(f"тихая установка, сбой: {e}")
        return 2


def run_selftest() -> int:
    try:
        import tkinter as tk
        root = tk.Tk()
        root.withdraw()
        root.destroy()
        assert parse_sha("a" * 64 + "  x") == "a" * 64
        log("selftest OK")
        return 0
    except Exception as e:                                      # noqa: BLE001
        log(f"selftest FAIL: {e}")
        return 1


def main() -> int:
    argv = sys.argv[1:]
    source = argv[argv.index("--source") + 1] if "--source" in argv else None
    edition = argv[argv.index("--edition") + 1] if "--edition" in argv else None   # win7 | modern
    if "--selftest" in argv:
        return run_selftest()
    if "--silent" in argv:
        return run_silent(argv, source, edition)
    return run_gui(source, edition)


if __name__ == "__main__":
    sys.exit(main())
