# -*- coding: utf-8 -*-
import json
import threading
import unittest
from http.server import BaseHTTPRequestHandler, HTTPServer

import _env  # noqa: F401
import ct_telegram as tg

STATE = {"sent": [], "updates": []}


class FakeTelegram(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def _reply(self, code, obj):
        body = json.dumps(obj).encode()
        self.send_response(code)
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_POST(self):
        n = int(self.headers.get("Content-Length") or 0)
        params = json.loads(self.rfile.read(n) or b"{}")
        parts = self.path.strip("/").split("/")
        token, method = parts[0][3:], parts[1]
        if token == "BAD":
            return self._reply(401, {"ok": False, "error_code": 401, "description": "Unauthorized"})
        if method == "getMe":
            return self._reply(200, {"ok": True, "result": {"id": 1, "username": "uchet_bot"}})
        if method == "getUpdates":
            return self._reply(200, {"ok": True, "result": STATE["updates"]})
        if method == "sendMessage":
            if params["chat_id"] == "403":
                return self._reply(403, {"ok": False, "error_code": 403,
                                         "description": "Forbidden: bot was blocked by the user"})
            if params["chat_id"] == "429":
                return self._reply(429, {"ok": False, "error_code": 429, "description": "Too Many Requests",
                                         "parameters": {"retry_after": 7}})
            STATE["sent"].append(params)
            return self._reply(200, {"ok": True, "result": {}})
        self._reply(404, {"ok": False, "error_code": 404, "description": "Not Found"})


def upd(chat_id, text, name="Иван", user="ivan", ctype="private", date=100):
    return {"message": {"text": text, "date": date,
                        "chat": {"id": chat_id, "type": ctype, "first_name": name, "username": user}}}


class TelegramTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.srv = HTTPServer(("127.0.0.1", 0), FakeTelegram)
        threading.Thread(target=cls.srv.serve_forever, daemon=True).start()
        cls.old = tg.API_BASE
        tg.API_BASE = f"http://127.0.0.1:{cls.srv.server_port}"

    @classmethod
    def tearDownClass(cls):
        cls.srv.shutdown()
        cls.srv.server_close()
        tg.API_BASE = cls.old

    def setUp(self):
        STATE["sent"].clear()
        STATE["updates"].clear()

    def test_get_me_and_bad_token(self):
        self.assertEqual(tg.get_me("GOOD")["username"], "uchet_bot")
        with self.assertRaises(tg.TelegramError) as cm:
            tg.get_me("BAD")
        self.assertEqual(cm.exception.code, 401)
        self.assertIn("токен", tg.explain_error(cm.exception))
        with self.assertRaises(tg.TelegramError):
            tg.get_me("")

    def test_send_message(self):
        tg.send_message("GOOD", 555, "<b>привет</b>")
        self.assertEqual(STATE["sent"][0]["chat_id"], "555")
        self.assertEqual(STATE["sent"][0]["parse_mode"], "HTML")

    def test_error_mapping(self):
        with self.assertRaises(tg.TelegramError) as cm:
            tg.send_message("GOOD", "403", "x")
        self.assertIn("заблокировал", tg.explain_error(cm.exception))
        self.assertFalse(tg.is_fatal(cm.exception))
        with self.assertRaises(tg.TelegramError) as cm:
            tg.send_message("GOOD", "429", "x")
        self.assertEqual(cm.exception.retry_after, 7)
        self.assertTrue(tg.is_fatal(cm.exception))

    def test_network_error(self):
        old = tg.API_BASE
        tg.API_BASE = "http://127.0.0.1:1"
        try:
            with self.assertRaises(tg.TelegramError) as cm:
                tg.get_me("GOOD")
        finally:
            tg.API_BASE = old
        self.assertEqual(cm.exception.code, 0)
        self.assertTrue(tg.is_fatal(cm.exception))
        self.assertIn("Нет связи", tg.explain_error(cm.exception))

    def test_find_starts_and_match(self):
        STATE["updates"].extend([
            upd(11, "/start aaa111", "Анна", "anna", date=100),
            upd(12, "/start bbb222", "Борис", None, date=200),
            upd(13, "просто текст", date=300),
            upd(14, "/start ccc333", ctype="group", date=400),       # группы игнорируются
            upd(15, "/start", "Без кода", date=500),
        ])
        starts = tg.find_starts("GOOD")
        self.assertEqual([s["chat_id"] for s in starts], ["15", "12", "11"])      # новые первыми
        m = tg.match_code(starts, "aaa111")
        self.assertEqual((m["chat_id"], m["name"]), ("11", "Анна (@anna)"))
        self.assertEqual(tg.match_code(starts, "bbb222")["name"], "Борис")
        self.assertIsNone(tg.match_code(starts, "zzz"))
        self.assertIsNone(tg.match_code(starts, ""))

    def test_texts(self):
        t = tg.alert_text("warn", "Иванов <b>", "ПТМ & Ко", "01.02.2027", 12)
        self.assertIn("осталось 12 дн.", t)
        self.assertIn("&lt;b&gt;", t)
        self.assertIn("&amp;", t)
        self.assertIn("просрочено на 3 дн.", tg.alert_text("expired", "А", "Б", "01.01.2026", -3))
        self.assertIn("истекает сегодня", tg.alert_text("warn", "А", "Б", "01.01.2026", 0))

    def test_code_and_link(self):
        c = tg.new_code()
        self.assertRegex(c, r"^[0-9a-f]{10}$")
        self.assertNotEqual(c, tg.new_code())
        self.assertEqual(tg.invite_link("@uchet_bot", c), f"https://t.me/uchet_bot?start={c}")


if __name__ == "__main__":
    unittest.main()


class InviteCode(unittest.TestCase):
    """Код подключения: администратор копирует, сотрудник вставляет, токен вручную вводить не нужно."""

    TOKEN = "123456789:AAH_abcdefghijklmnopqrstuvwxyz0123456"

    def test_roundtrip(self):
        code = tg.make_invite_code(self.TOKEN, "@my_bot")
        self.assertTrue(code.startswith("CT1-"))
        self.assertEqual(tg.parse_invite_code(code), (self.TOKEN, "my_bot"))

    def test_survives_line_breaks_and_spaces(self):
        code = tg.make_invite_code(self.TOKEN, "my_bot")
        wrapped = code[:30] + "\n  " + code[30:60] + " \r\n" + code[60:]
        self.assertEqual(tg.parse_invite_code("  " + wrapped + "  "), (self.TOKEN, "my_bot"))

    def test_raw_token_is_accepted(self):
        self.assertEqual(tg.parse_invite_code(self.TOKEN), (self.TOKEN, ""))

    def test_damaged_code_is_rejected(self):
        code = tg.make_invite_code(self.TOKEN, "my_bot")
        for bad in ("", "привет", "CT1-", code[:-1] + ("0" if code[-1] != "0" else "1"), code[:40]):
            with self.assertRaises(ValueError):
                tg.parse_invite_code(bad)

    def test_make_requires_valid_token(self):
        with self.assertRaises(ValueError):
            tg.make_invite_code("", "bot")
        with self.assertRaises(ValueError):
            tg.make_invite_code("не токен", "bot")
