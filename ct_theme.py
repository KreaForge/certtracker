# -*- coding: utf-8 -*-
"""Цветовые темы оформления (светлая и тёмная). Без Qt: только цвета и преобразование стилей."""

import re
import sys

# Значение: строка "#RRGGBB" или кортеж (r, g, b, a)
PALETTES = {
    "light": {
        "text": "#1F2430", "muted": "#5B6275", "dim": "#A6ABBA",
        "cal_text": "#1F2A44", "cal_muted": "#B2B8C8", "cal_other": "#D5D9E4",
        "cal_head": "#8A93AB", "cal_head_wk": "#E58A87", "cal_wk": "#D9534F",
        "win_fg": "#2A3042", "arrow": "#5B6275",
        "ok_txt": "#1E7B4F", "ok_sm": "#2E7D32", "warn_txt": "#8A5800", "warn_sm": "#9A6200",
        "bad_txt": "#C62828", "imp_new": "#1B7F57", "imp_upd": "#3B55D9", "imp_dup": "#8A93AB",
        "bg1": "#F7F8FB", "bg2": "#E9ECF2",
        "blob1": (169, 184, 245, 120), "blob2": (160, 220, 208, 105), "blob3": (217, 205, 242, 80),
        "edge": (30, 40, 70, 45), "edge_hi": (255, 255, 255, 210), "shadow": (25, 35, 70, 3),
        "card": (255, 255, 255, 182), "card_hover": (255, 255, 255, 225), "card_border": (255, 255, 255, 240),
        "card_shadow": (30, 40, 70, 5), "track": (30, 40, 70, 24),
        "row_warn_bg": (255, 244, 226, 210), "row_exp_bg": (253, 227, 227, 200),
        "cal_panel": "rgba(255,255,255,0.97)", "cal_border": "rgba(76,111,255,0.18)",
        "pill_ok": ("#E3F3E9", "#1E7B4F", "#22A06B"), "pill_warn": ("#FFF1D6", "#8A5800", "#F0A020"),
        "pill_expired": ("#FDE3E3", "#C62828", "#E53935"),
    },
    "dark": {
        "text": "#E6E9F2", "muted": "#A3AABD", "dim": "#5E6578",
        "cal_text": "#E6E9F2", "cal_muted": "#6B7389", "cal_other": "#474E63",
        "cal_head": "#8D95AB", "cal_head_wk": "#C9777A", "cal_wk": "#FF8A80",
        "win_fg": "#C9CEDC", "arrow": "#A3AABD",
        "ok_txt": "#5FD3A1", "ok_sm": "#5FD3A1", "warn_txt": "#FFC857", "warn_sm": "#FFC857",
        "bad_txt": "#FF8A80", "imp_new": "#5FD3A1", "imp_upd": "#8FA6FF", "imp_dup": "#8A93AB",
        "bg1": "#1B2030", "bg2": "#10131B",
        "blob1": (76, 111, 255, 70), "blob2": (34, 160, 140, 48), "blob3": (140, 100, 220, 45),
        "edge": (0, 0, 0, 140), "edge_hi": (255, 255, 255, 26), "shadow": (0, 0, 0, 4),
        "card": (36, 42, 60, 190), "card_hover": (48, 56, 80, 235), "card_border": (255, 255, 255, 30),
        "card_shadow": (0, 0, 0, 40), "track": (255, 255, 255, 28),
        "row_warn_bg": (96, 72, 22, 150), "row_exp_bg": (104, 36, 38, 150),
        "cal_panel": "rgba(30,35,50,0.98)", "cal_border": "rgba(255,255,255,0.10)",
        "pill_ok": ("#17382B", "#7BE0B0", "#22A06B"), "pill_warn": ("#3D3016", "#FFC857", "#F0A020"),
        "pill_expired": ("#40201F", "#FF8A80", "#E53935"),
    },
}

_current = "light"


def set_theme(name: str) -> None:
    global _current
    _current = name if name in PALETTES else "light"


def current() -> str:
    return _current


def is_dark() -> bool:
    return _current == "dark"


def T(key: str):
    """Цвет текущей темы."""
    return PALETTES[_current][key]


def system_prefers_dark() -> bool:
    """Тёмная ли тема приложений в Windows 10/11 (на Windows 7/8 и других системах: False)."""
    if not sys.platform.startswith("win"):
        return False
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                            r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize") as k:
            return winreg.QueryValueEx(k, "AppsUseLightTheme")[0] == 0
    except Exception:                                           # noqa: BLE001
        return False


def resolve(setting: str) -> str:
    """'light' | 'dark' | 'auto' (как в Windows) -> 'light' | 'dark'."""
    if setting == "dark":
        return "dark"
    if setting == "auto":
        return "dark" if system_prefers_dark() else "light"
    return "light"


# --- тёмная версия таблицы стилей: замена цветов светлой темы -----------------

_HEX_MAP = {
    "#1F2430": "#E6E9F2", "#5B6275": "#A3AABD", "#A6ABBA": "#5E6578", "#F3F5F9": "#141720",
    "#E9EEFF": "#2A3350", "#EAEFFF": "#2A3350", "#E4E7EF": "#2C3244", "#D9DDE9": "#343B50",
    "#FDECEC": "#3A2326", "#C62828": "#FF8A80", "#3A4FD8": "#9DB0FF",
}


def dark_css(css: str) -> str:
    """Превращает светлую таблицу стилей в тёмную (текст, фоны, границы, полупрозрачные панели)."""
    out = []
    for line in css.split("\n"):
        s = line.strip()
        is_border = s.startswith("border")
        # белые полупрозрачные поверхности: границы -> светлая тонкая линия, фоны -> тёмное стекло
        if "rgba(255, 255, 255," in line:
            line = re.sub(r"rgba\(255, 255, 255, [\d.]+\)",
                          "rgba(255, 255, 255, 0.09)" if is_border else "rgba(34, 39, 56, 0.78)", line)
        if "rgba(243, 244, 248," in line:
            line = "    background: rgba(255, 255, 255, 0.05);" if s.startswith("background") else line.replace(
                "rgba(243, 244, 248, 0.8)", "rgba(255, 255, 255, 0.05)")
        line = re.sub(r"rgba\(30, 40, 70, ([\d.]+)\)",
                      lambda m: f"rgba(255, 255, 255, {min(0.45, float(m.group(1)) * 1.25):.3f})", line)
        line = re.sub(r"rgba\(76, 111, 255, 0\.14\)", "rgba(76, 111, 255, 0.34)", line)
        if re.match(r"\s*background:\s*#FFFFFF", line):
            line = line.replace("#FFFFFF", "#1E2333", 1)
        line = re.sub(r"#[0-9A-Fa-f]{6}", lambda m: _HEX_MAP.get(m.group(0).upper(), m.group(0)), line)
        out.append(line)
    return "\n".join(out)
