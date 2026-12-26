# -*- coding: utf-8 -*-
import csv
import json
import os
import unittest
from datetime import date
from unittest import mock

import _env
from _env import iso_in, new_db
import ct_core as core
import ct_import as imp
import ct_reports as rep
import ct_update as upd

HAS_XLSX = core.HAS_OPENPYXL if hasattr(core, "HAS_OPENPYXL") else False


def write_csv(rows, name="in.csv"):
    path = os.path.join(_env.DATA, name)
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(imp.IMPORT_HEADERS)
        w.writerows(rows)
    return path


class ImportTests(unittest.TestCase):
    def test_dates(self):
        self.assertEqual(imp.parse_any_date("31.12.2026"), "2026-12-31")
        self.assertEqual(imp.parse_any_date("2026-12-31"), "2026-12-31")
        self.assertEqual(imp.parse_any_date(date(2026, 1, 2)), "2026-01-02")
        self.assertIsNone(imp.parse_any_date("завтра"))
        self.assertIsNone(imp.parse_any_date(""))

    def test_csv_import_new_update_dup_error(self):
        db = new_db()
        eid = db.add_employee("Петров П.П.", "p@x.ru")
        db.add_cert(eid, "ПТМ", "2024-01-01", "2026-01-01", 0, "")
        path = write_csv([
            ["Петров П.П.", "p@x.ru", "ПТМ", "", "01.01.2026", "01.01.2028"],        # продление
            ["Сидоров С.С.", "s@x.ru", "Электробезопасность", "1 год", "01.03.2026", "01.03.2027"],
            ["Сидоров С.С.", "s@x.ru", "Электробезопасность", "1 год", "01.03.2026", "01.03.2027"],   # повтор
            ["", "", "Без сотрудника", "", "01.01.2026", "01.01.2027"],                # ошибка
            ["Кузнецов К.К.", "", "Медосмотр", "", "05.05.2027", "05.05.2026"],        # конец раньше начала
        ])
        items = imp.plan_import(db, imp.read_import_rows(path))
        self.assertEqual([i["status"] for i in items], ["update", "new", "dup", "error", "error"])
        res = imp.apply_import(db, items)
        self.assertEqual(res, {"new": 1, "update": 1, "employees": 1})
        names = {e["name"] for e in db.employees()}
        self.assertEqual(names, {"Петров П.П.", "Сидоров С.С."})
        petrov = next(e for e in db.employees() if e["name"].startswith("Петров"))
        self.assertEqual(db.certs(petrov["id"])[0]["end_date"], "2028-01-01")

    def test_missing_headers_raise(self):
        path = os.path.join(_env.DATA, "nohead.csv")
        with open(path, "w", encoding="utf-8") as f:
            f.write("а;б;в\n1;2;3\n")
        with self.assertRaises(ValueError):
            imp.read_import_rows(path)

    @unittest.skipUnless(HAS_XLSX, "нет openpyxl")
    def test_xlsx_template_is_readable(self):
        path = os.path.join(_env.DATA, "tpl.xlsx")
        imp.write_import_template(path)
        rows = imp.read_import_rows(path)           # шаблон содержит строки-примеры
        self.assertIsInstance(rows, list)


class ReportRoundTrip(unittest.TestCase):
    """Файл отчёта из письма можно загрузить обратно в программу (например, у руководителя)."""

    def make_source(self):
        src = new_db()
        a = src.add_employee("ООО «Ромашка» Инженер Иванов Иван Иванович", "ivanov@x.ru")
        b = src.add_employee("Петров Пётр", "")
        src.add_cert(a, "Допуск по электробезопасности", "2025-03-01", iso_in(20), 0, "1 год")
        src.add_cert(a, "ПТМ", "2024-01-01", iso_in(400), 0, "5 лет")
        src.add_cert(b, "Медосмотр", "2023-01-01", iso_in(-7), 0, "")
        return src

    def check(self, path):
        rows = imp.read_import_rows(path)
        self.assertEqual(len(rows), 3)
        dst = new_db()
        items = imp.plan_import(dst, rows)
        self.assertEqual([i["status"] for i in items], ["new"] * 3)
        self.assertEqual(imp.apply_import(dst, items), {"new": 3, "update": 0, "employees": 2})
        emps = {e["name"]: e for e in dst.employees()}
        ivanov = emps["ООО «Ромашка» Инженер Иванов Иван Иванович"]
        self.assertEqual(sorted(c["name"] for c in dst.certs(ivanov["id"])), sorted(["ПТМ", "Допуск по электробезопасности"]))
        medical = dst.certs(emps["Петров Пётр"]["id"])[0]
        self.assertEqual((medical["start_date"], medical["end_date"]), ("2023-01-01", iso_in(-7)))
        # повторная загрузка того же файла ничего не дублирует
        again = imp.plan_import(dst, imp.read_import_rows(path))
        self.assertEqual([i["status"] for i in again], ["dup"] * 3)
        return ivanov

    @unittest.skipUnless(HAS_XLSX, "нет openpyxl")
    def test_xlsx_report_from_email(self):
        base = os.path.join(_env.DATA, "report_mail")
        files, _, _ = rep.build_report_files(base, self.make_source(), 30)
        xlsx = next(f for f in files if f.endswith(".xlsx"))
        ivanov = self.check(xlsx)
        self.assertEqual(ivanov["email"], "ivanov@x.ru")          # e-mail тоже приезжает в отчёте

    @unittest.skipUnless(HAS_XLSX, "нет openpyxl")
    def test_xlsx_report_without_email_column_still_imports(self):
        """Отчёты старых версий: без e-mail рядом с ФИО."""
        from openpyxl import Workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "Удостоверения"
        ws.append(["Сидоров С.С."])
        ws.append(["№", "Наименование", "Периодичность", "Осталось дней", "Дата выдачи", "Действителен до", "Статус"])
        ws.append([1, "ПТМ", "", 40, "01.02.2025", "01.02.2027", "Действует"])
        path = os.path.join(_env.DATA, "old_report.xlsx")
        wb.save(path)
        rows = imp.read_import_rows(path)
        self.assertEqual((rows[0]["emp"], rows[0]["email"], rows[0]["cert"]), ("Сидоров С.С.", "", "ПТМ"))
        self.assertEqual(imp.plan_import(new_db(), rows)[0]["status"], "new")

    def test_csv_export_roundtrip(self):
        path = os.path.join(_env.DATA, "export.csv")
        rep.build_csv(path, self.make_source(), 30)
        ivanov = self.check(path)
        self.assertEqual(ivanov["email"], "ivanov@x.ru")

    def test_txt_report_gives_clear_error(self):
        path = os.path.join(_env.DATA, "r.txt")
        with open(path, "w", encoding="utf-8") as f:
            f.write("Отчёт по удостоверениям\nСотрудник: А\n  1. ПТМ — до 01.01.2027\n")
        with self.assertRaises(ValueError):
            imp.read_import_rows(path)


class ReportTests(unittest.TestCase):
    def setUp(self):
        self.db = new_db()
        a = self.db.add_employee("Алексеев", "a@x.ru")
        b = self.db.add_employee("Борисов", "b@x.ru")
        self.db.add_cert(a, "Дальний", "2025-01-01", iso_in(300), 0, "")
        self.db.add_cert(a, "Ближний", "2025-01-01", iso_in(10), 0, "")
        self.db.add_cert(b, "Просроченный", "2020-01-01", iso_in(-5), 0, "")

    def test_sorting_smallest_remaining_first(self):
        groups = rep.report_groups(self.db, 30)
        self.assertEqual([g[0]["name"] for g in groups], ["Борисов", "Алексеев"])   # у Борисова просрочка срочнее
        names = [i["cert"]["name"] for i in groups[1][1]]
        self.assertEqual(names, ["Ближний", "Дальний"])

    def test_counts_and_single_employee(self):
        groups = rep.report_groups(self.db, 30)
        c = rep.report_counts(groups)
        self.assertEqual((c["ok"], c["warn"], c["expired"]), (1, 1, 1))
        one = rep.report_groups(self.db, 30, employee_ids=[groups[1][0]["id"]])
        self.assertEqual(len(one), 1)

    def test_text_and_html_contain_data_and_escape(self):
        eid = self.db.add_employee("Тест <script>", "t@x.ru")
        self.db.add_cert(eid, "Док & Ко", "2025-01-01", iso_in(3), 0, "")
        groups = rep.report_groups(self.db, 30)
        txt, html = rep.build_report_text(groups), rep.build_report_html(groups)
        self.assertIn("Ближний", txt)
        self.assertIn("&lt;script&gt;", html)
        self.assertNotIn("<script>", html)

    def test_csv_export(self):
        path = os.path.join(_env.DATA, "out.csv")
        n = rep.build_csv(path, self.db, 30)
        self.assertEqual(n, 3)
        self.assertIn("Просроченный", open(path, encoding="utf-8-sig").read())

    def test_backup_and_restore(self):
        db = core.Database()                         # база по умолчанию во временной папке данных
        eid = db.add_employee("Для бэкапа", "")
        path = rep.make_backup(db)
        self.assertTrue(os.path.exists(path))
        db.delete_employee(eid)
        self.assertEqual(db.employees(), [])
        db.close()
        rep.restore_backup(path)
        db.reopen()
        self.assertEqual([e["name"] for e in db.employees()], ["Для бэкапа"])


class UpdateTests(unittest.TestCase):
    def release(self, tag, assets, repo="KreaForge/certtracker"):
        base = f"https://github.com/{repo}/releases/download/{tag}/"
        data = {"tag_name": tag, "body": "заметки",
                "assets": [{"name": n, "size": 10, "browser_download_url": base + n} for n in assets]}
        return json.dumps(data).encode()

    def test_version_compare(self):
        self.assertLess(upd.parse_version("1.0.0"), upd.parse_version("1.0.1"))
        self.assertLess(upd.parse_version("1.0.9"), upd.parse_version("1.1.0"))
        self.assertLess(upd.parse_version("v1.9"), upd.parse_version("v1.10"))
        self.assertEqual(upd.parse_version("1.2"), upd.parse_version("1.2.0"))

    def test_fetch_picks_asset_of_edition(self):
        raw = self.release("v1.2.0", ["CertTracker.exe", "CertTracker.exe.sha256",
                                      "CertTracker_Win7.exe", "CertTracker_Win7.exe.sha256", "CertTrackerSetup.exe"])
        for asset in ("CertTracker.exe", "CertTracker_Win7.exe"):
            with mock.patch.object(upd, "_http_get", return_value=raw), mock.patch.object(upd, "RELEASE_ASSET", asset):
                info = upd.fetch_latest_release("KreaForge/certtracker")
            self.assertEqual(info["version"], "1.2.0")
            self.assertTrue(info["exe_url"].endswith("/" + asset))
            self.assertTrue(info["sha_url"].endswith("/" + asset + ".sha256"))

    def test_fetch_rejects_foreign_download_url(self):
        data = json.loads(self.release("v1.0.1", ["CertTracker.exe", "CertTracker.exe.sha256"]))
        data["assets"][0]["browser_download_url"] = "https://evil.example/CertTracker.exe"
        with mock.patch.object(upd, "_http_get", return_value=json.dumps(data).encode()), \
                mock.patch.object(upd, "RELEASE_ASSET", "CertTracker.exe"):
            with self.assertRaises(ValueError):
                upd.fetch_latest_release("KreaForge/certtracker")

    def test_fetch_rejects_bad_repo_name(self):
        for bad in ("", "no-slash", "a/b/c", "a b/c"):
            with self.assertRaises(ValueError):
                upd.fetch_latest_release(bad)

    def test_clean_child_env_drops_pyinstaller_vars(self):
        with mock.patch.dict(os.environ, {"_MEIPASS2": "x", "_PYI_APPLICATION_HOME_DIR": "y", "KEEP": "1"}):
            env = upd.clean_child_env()
        self.assertNotIn("_MEIPASS2", env)
        self.assertNotIn("_PYI_APPLICATION_HOME_DIR", env)
        self.assertEqual(env["KEEP"], "1")
        self.assertEqual(env["PYINSTALLER_RESET_ENVIRONMENT"], "1")


if __name__ == "__main__":
    unittest.main()


class ReleaseNotes(unittest.TestCase):
    def test_clean_markdown_and_github_noise(self):
        body = ("## Что нового\n\n- **Тёмная тема** в настройках\n* Исправлено [удаление](https://x.y/z) программы\n"
                "1. Кнопка «Показать» у пароля\n\n## What's Changed\n* Fix bug by @user in https://github.com/a/b/pull/1\n"
                "\n**Full Changelog**: https://github.com/a/b/compare/v1...v2\n")
        items, more = upd.summarize_notes(body)
        self.assertEqual(items, ["Тёмная тема в настройках", "Исправлено удаление программы",
                                 "Кнопка «Показать» у пароля", "Fix bug"])
        self.assertEqual(more, 0)

    def test_limits(self):
        body = "\n".join(f"- пункт номер {i}" for i in range(1, 12))
        items, more = upd.summarize_notes(body, max_items=3)
        self.assertEqual(len(items), 3)
        self.assertEqual(more, 8)
        items, _ = upd.summarize_notes("- " + "слово " * 60, max_len=40)
        self.assertLessEqual(len(items[0]), 40)
        self.assertTrue(items[0].endswith("\u2026"))

    def test_empty(self):
        self.assertEqual(upd.summarize_notes(""), ([], 0))
        self.assertEqual(upd.summarize_notes("---\n\n##\n"), ([], 0))
