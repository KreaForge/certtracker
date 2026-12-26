# -*- coding: utf-8 -*-
"""
Автоматическая сборка CertTracker.exe.

Запускается из build.bat, вручную запускать не нужно.
Что делает (по шагам, с пояснениями на экране):
  1. проверяет компьютер и файлы проекта;
  2. проверяет интернет (нужен для скачивания компонентов);
  3. создаёт изолированное окружение .build_env (ничего не ломает в системе);
  4. докачивает нужные компоненты (PySide6, openpyxl, PyInstaller) с повторами при сбоях;
  5. собирает exe;
  6. проверяет, что собранная программа запускается (самопроверка);
  7. кладёт CertTracker.exe рядом и создаёт ярлык на рабочем столе.

Коды выхода: 0 — успех, 20 — Python не подходит, 30 — нет интернета,
40 — не удалось поставить компоненты, 50 — сборка/самопроверка не прошла, 10 — прочее.
"""
import ctypes
import os
import platform
import shutil
import struct
import subprocess
import sys
import tempfile
import time
import urllib.request
from datetime import datetime

ROOT = os.path.dirname(os.path.abspath(__file__))
os.chdir(ROOT)
LOG = os.path.join(ROOT, "build_log.txt")
IS_WIN = os.name == "nt"
VENV = os.path.join(ROOT, ".build_env")
VENV_PY = os.path.join(VENV, "Scripts" if IS_WIN else "bin", "python.exe" if IS_WIN else "python")
TOTAL = 7
FOLDER_MODE = os.environ.get("CT_ONEDIR") == "1"

REQUIRED = ["cert_tracker.py", "ct_core.py", "ct_reports.py", "ct_mail.py", "ct_import.py",
            "ct_update.py", "ct_telegram.py", "ct_wizard.py", "ct_theme.py", "CertTracker.spec", "instruction.html",
            "app.ico", "version_info.txt", "requirements.txt"]


class BuildError(Exception):
    def __init__(self, code, message):
        super().__init__(message)
        self.code = code
        self.message = message


def _log(text):
    try:
        with open(LOG, "a", encoding="utf-8") as f:
            f.write(text + "\n")
    except Exception:
        pass


def out(text=""):
    """print, который не падает на кодировке консоли (например, cp1252 на сервере сборки)."""
    try:
        print(text, flush=True)
    except Exception:
        try:
            print(text.encode("ascii", "replace").decode("ascii"), flush=True)
        except Exception:
            pass


def say(text=""):
    out(text)
    _log(text)


def step(n, title, why=""):
    say("")
    say(f"[{n}/{TOTAL}] {title}")
    if why:
        say(f"      {why}")


def run(cmd, env=None, timeout=None, show=True):
    """Запускает команду, пишет вывод в журнал (и на экран, если show). Возвращает код выхода."""
    _log("$ " + " ".join(str(c) for c in cmd))
    e = dict(os.environ)
    e["PYTHONUTF8"] = "1"
    e["PYTHONIOENCODING"] = "utf-8"
    e["PIP_DISABLE_PIP_VERSION_CHECK"] = "1"
    if env:
        e.update(env)
    try:
        p = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, env=e,
                             text=True, encoding="utf-8", errors="replace", cwd=ROOT)
    except OSError as ex:
        _log(f"не удалось запустить: {ex}")
        raise
    started = time.time()
    last_dot = 0
    assert p.stdout is not None
    for line in p.stdout:
        line = line.rstrip()
        _log(line)
        if show and line:
            low = line.lower()
            # на экран — только значимое, чтобы не пугать длинными простынями
            if any(k in low for k in ("error", "ошибка", "failed", "warning: ", "downloading", "installing collected")) \
                    or low.startswith(("collecting", "successfully")):
                out("      " + line[:150])
        if timeout and time.time() - started > timeout:
            p.kill()
            _log("превышено время ожидания")
            return 124
        if show and time.time() - last_dot > 20:
            last_dot = time.time()
            out("      ...работаю, подождите...")
    return p.wait()


def is_admin():
    if not IS_WIN:
        return False
    try:
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        return False


# ---------------------------------------------------------------------------
# Шаг 1. Проверка компьютера и файлов
# ---------------------------------------------------------------------------

def check_system():
    step(1, "Проверка компьютера и файлов проекта")
    say(f"      Python {sys.version.split()[0]} ({'64' if struct.calcsize('P') == 8 else '32'} бит), "
        f"{platform.system()} {platform.release()}")

    if not ((3, 9) <= sys.version_info[:2] <= (3, 13)) or struct.calcsize("P") != 8:
        raise BuildError(20, "Нужен 64-битный Python версий 3.9-3.13.")

    missing = [f for f in REQUIRED if not os.path.exists(os.path.join(ROOT, f))]
    if missing:
        raise BuildError(10, "В папке не хватает файлов: " + ", ".join(missing) +
                         ".\n      Распакуйте архив целиком (правый клик -> Извлечь всё) и запустите build.bat из распакованной папки.")

    free_gb = shutil.disk_usage(ROOT).free / 1024 ** 3
    say(f"      Свободно на диске: {free_gb:.1f} ГБ")
    if free_gb < 1.5:
        raise BuildError(10, "Мало места на диске: для сборки нужно не менее 1,5 ГБ. Освободите место и повторите.")
    say("      Всё в порядке.")


# ---------------------------------------------------------------------------
# Шаг 2. Интернет
# ---------------------------------------------------------------------------

def venv_ready():
    if not os.path.exists(VENV_PY):
        return False
    return run([VENV_PY, "-c", "import PySide6.QtWidgets, openpyxl, PyInstaller"], show=False) == 0


def check_internet():
    step(2, "Проверка интернета", "Нужен, чтобы скачать недостающие компоненты (один раз).")
    last = None
    for attempt in range(1, 4):
        try:
            urllib.request.urlopen("https://pypi.org/simple/pip/", timeout=20).read(100)
            say("      Интернет есть.")
            return
        except Exception as ex:  # noqa: BLE001
            last = ex
            _log(f"нет связи с pypi.org (попытка {attempt}): {ex}")
            say(f"      Нет связи с сервером компонентов, повтор {attempt}/3...")
            time.sleep(5)
    if venv_ready():
        say("      Интернета нет, но все компоненты уже скачаны ранее - продолжаю без него.")
        return
    raise BuildError(30,
                     "Нет доступа к интернету (сервер pypi.org недоступен).\n"
                     "      Проверьте подключение. Если интернет через прокси или VPN - включите его\n"
                     "      и запустите build.bat снова. Уже скачанное не пропадёт.\n"
                     f"      Техническая причина: {last}")


# ---------------------------------------------------------------------------
# Шаг 3-4. Окружение и компоненты
# ---------------------------------------------------------------------------

def prepare_env():
    step(3, "Создание изолированного окружения", "Папка .build_env: так сборка не влияет на другие программы.")
    if os.path.exists(VENV_PY) and run([VENV_PY, "-c", "import sys"], show=False) == 0:
        say("      Окружение уже есть - использую его.")
        return
    if os.path.exists(VENV):
        say("      Старое окружение повреждено - пересоздаю.")
        shutil.rmtree(VENV, ignore_errors=True)
    code = run([sys.executable, "-m", "venv", VENV])
    if code != 0 or not os.path.exists(VENV_PY):
        raise BuildError(40, "Не удалось создать окружение (python -m venv). Подробности в build_log.txt.")
    say("      Готово.")


def install_requirements():
    step(4, "Загрузка компонентов (PySide6, openpyxl, PyInstaller)",
         "Это самый долгий шаг: скачивается около 100 МБ. Не закрывайте окно.")
    if venv_ready():
        say("      Все компоненты уже установлены - пропускаю загрузку.")
        return

    run([VENV_PY, "-m", "pip", "install", "--upgrade", "pip", "--retries", "6", "--timeout", "60"], show=False)

    for attempt in range(1, 5):
        say(f"      Попытка {attempt} из 4...")
        args = [VENV_PY, "-m", "pip", "install", "-r", "requirements.txt", "--prefer-binary",
                "--retries", "10", "--timeout", str(60 + 30 * attempt)]
        if attempt >= 3:
            args.append("--no-cache-dir")
        code = run(args)
        if code == 0 and venv_ready():
            say("      Компоненты установлены.")
            return
        say("      Не получилось, жду 10 секунд и пробую снова...")
        time.sleep(10)
    raise BuildError(40,
                     "Не удалось скачать компоненты. Чаще всего это нестабильный интернет\n"
                     "      или блокировка антивирусом/фаерволом. Попробуйте позже или запустите build.bat ещё раз -\n"
                     "      докачка продолжится. Подробности в build_log.txt.")


# ---------------------------------------------------------------------------
# Шаг 5. Сборка
# ---------------------------------------------------------------------------

def add_defender_exclusion():
    """Только если уже запущено от администратора: исключаем папку сборки из проверки Defender."""
    if not (IS_WIN and is_admin()):
        return
    code = run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command",
                f"Add-MpPreference -ExclusionPath '{ROOT}'"], show=False)
    if code == 0:
        say("      Папка проекта добавлена в исключения защитника Windows (чтобы он не удалял собранный файл).")


def build_exe():
    step(5, "Сборка программы", "PyInstaller упаковывает программу в exe. Обычно 2-5 минут.")
    add_defender_exclusion()
    for d in ("build", "dist"):
        shutil.rmtree(os.path.join(ROOT, d), ignore_errors=True)
        if os.path.exists(os.path.join(ROOT, d)):
            raise BuildError(50, f"Не удаётся очистить папку {d}. Закройте программу CertTracker "
                                 "(в том числе в трее) и запустите сборку снова.")
    env = {"CT_ONEDIR": "1" if FOLDER_MODE else "0"}
    code = run([VENV_PY, "-m", "PyInstaller", "--noconfirm", "--clean", "--log-level", "WARN",
                "CertTracker.spec"], env=env)
    if code != 0:
        raise BuildError(50, "Сборка завершилась с ошибкой. Подробности в build_log.txt.")


# ---------------------------------------------------------------------------
# Шаг 6. Проверка результата
# ---------------------------------------------------------------------------

AV_HINT = (
    "Похоже, антивирус заблокировал или удалил собранный файл (это ложное срабатывание:\n"
    "      программы, собранные PyInstaller, антивирусы иногда принимают за подозрительные).\n"
    "      Что сделать: 1) откройте защиту Windows -> Защита от вирусов и угроз -> Журнал защиты\n"
    "      и восстановите файл, 2) добавьте эту папку в исключения, 3) запустите build.bat заново.\n"
    "      Либо запустите build.bat от имени администратора - тогда исключение добавится само."
)


def exe_path():
    if FOLDER_MODE:
        return os.path.join(ROOT, "dist", "CertTracker", "CertTracker.exe" if IS_WIN else "CertTracker")
    return os.path.join(ROOT, "dist", "CertTracker.exe" if IS_WIN else "CertTracker")


def verify():
    step(6, "Проверка готовой программы", "Запускаю её в тестовом режиме, чтобы убедиться, что всё работает.")
    exe = exe_path()
    time.sleep(2)  # даём антивирусу шанс проверить файл
    if not os.path.exists(exe):
        raise BuildError(50, "Файл программы не найден после сборки.\n      " + AV_HINT)
    size_mb = os.path.getsize(exe) / 1024 ** 2
    say(f"      Файл создан: {size_mb:.0f} МБ")
    if size_mb < 5:
        raise BuildError(50, "Файл получился подозрительно маленьким - вероятно, его изменил антивирус.\n      " + AV_HINT)

    tmp = tempfile.mkdtemp(prefix="ct_selftest_")
    out = os.path.join(tmp, "result.txt")
    env = dict(os.environ)
    env["CERTTRACKER_DATA"] = os.path.join(tmp, "data")
    env["CERTTRACKER_SELFTEST_OUT"] = out
    if not IS_WIN or os.environ.get("CT_SELFTEST_OFFSCREEN") == "1":
        env["QT_QPA_PLATFORM"] = "offscreen"   # без экрана (сервер сборки)
    try:
        p = subprocess.run([exe, "--selftest"], env=env, timeout=180, cwd=tmp)
        code = p.returncode
    except subprocess.TimeoutExpired:
        raise BuildError(50, "Тестовый запуск завис (больше 3 минут). Возможно, антивирус проверяет файл. "
                             "Подождите минуту и запустите build.bat ещё раз.")
    except OSError as ex:
        raise BuildError(50, f"Windows не дала запустить собранный файл ({ex}).\n      " + AV_HINT)

    result = ""
    try:
        with open(out, encoding="utf-8") as f:
            result = f.read().strip()
    except OSError:
        pass
    shutil.rmtree(tmp, ignore_errors=True)
    if code != 0 or not result.startswith("OK"):
        _log("самопроверка: " + result)
        raise BuildError(50, "Собранная программа не прошла самопроверку.\n      " +
                         (result.splitlines()[-1] if result else f"код выхода {code}; возможно, файл заблокирован антивирусом"))
    say("      Самопроверка пройдена: программа запускается и работает.")


# ---------------------------------------------------------------------------
# Шаг 7. Готовый результат
# ---------------------------------------------------------------------------

def finish():
    step(7, "Готовая программа", "Копирую exe в папку проекта и создаю ярлык на рабочем столе.")
    if FOLDER_MODE:
        target_dir = os.path.join(ROOT, "CertTracker_папка")
        shutil.rmtree(target_dir, ignore_errors=True)
        shutil.copytree(os.path.join(ROOT, "dist", "CertTracker"), target_dir)
        final = os.path.join(target_dir, "CertTracker.exe")
    else:
        final = os.path.join(ROOT, "CertTracker.exe")
        shutil.copy2(exe_path(), final)
    say(f"      Готово: {final}")

    if IS_WIN:
        ps = (
            "$d=[Environment]::GetFolderPath('Desktop');"
            "$s=(New-Object -ComObject WScript.Shell).CreateShortcut((Join-Path $d 'Учёт удостоверений.lnk'));"
            f"$s.TargetPath='{final}';$s.WorkingDirectory='{os.path.dirname(final)}';"
            f"$s.IconLocation='{final},0';$s.Description='Учёт служебных удостоверений';$s.Save()"
        )
        if run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps], show=False) == 0:
            say("      Ярлык «Учёт удостоверений» создан на рабочем столе.")
        else:
            say("      Ярлык создать не удалось - запускайте CertTracker.exe из папки.")
    for d in ("build",):
        shutil.rmtree(os.path.join(ROOT, d), ignore_errors=True)

    say("")
    say("=" * 62)
    say("  СБОРКА ЗАВЕРШЕНА УСПЕШНО")
    say("=" * 62)
    say(f"  Программа: {final}")
    say("  Запустите её двойным щелчком. Не удаляйте эту папку, если включён автозапуск.")
    say("  Папку .build_env можно удалить (освободит место) - она нужна только для пересборки.")


def main():
    try:  # вывод не в консоль (сервер сборки, перенаправление) — в UTF-8
        if not sys.stdout.isatty():
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
    open(LOG, "w", encoding="utf-8").close()
    _log(f"Сборка начата {datetime.now():%Y-%m-%d %H:%M:%S}, режим: {'папка' if FOLDER_MODE else 'один файл'}")
    try:
        check_system()
        check_internet()
        prepare_env()
        install_requirements()
        build_exe()
        verify()
        finish()
        return 0
    except BuildError as e:
        say("")
        say("!" * 62)
        say("  СБОРКА НЕ УДАЛАСЬ")
        say("!" * 62)
        say("  " + e.message)
        say("")
        say(f"  Полный отчёт: {LOG}")
        say("  Если не получается разобраться - отправьте этот файл разработчику.")
        return e.code
    except KeyboardInterrupt:
        say("Сборка прервана пользователем.")
        return 10
    except Exception as e:  # noqa: BLE001
        import traceback
        _log(traceback.format_exc())
        say(f"  Непредвиденная ошибка: {e}\n  Полный отчёт: {LOG}")
        return 10


if __name__ == "__main__":
    sys.exit(main())
