#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Windows-приложение (GUI) для автоматизации таблицы КПД сотрудников из YCLIENTS.
Использует общую логику расчётов и генерации Excel из модуля kpd_automation.py.

Запуск: start_kpd_gui.bat или pythonw kpd_app.py
Сборка в .exe: build_exe.bat
"""

import base64
import collections
import io
import threading
import platform
import urllib.parse
import urllib.request
import ctypes
import datetime
import json
import os
import shutil
import time
import re
import subprocess
import sys
import tempfile
from pathlib import Path
import traceback
import uuid
import webbrowser
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, font as tkfont

try:
    from tkinterdnd2 import DND_FILES as _TKDND_FILES, TkinterDnD as _TkinterDnD
    _HAS_TKDND = True
except Exception:
    _TKDND_FILES = None
    _TkinterDnD = None
    _HAS_TKDND = False

try:
    import sv_ttk as _sv_ttk
    _HAS_SV_TTK = True
except Exception:
    _sv_ttk = None
    _HAS_SV_TTK = False

_TK_BASE_CLS = _TkinterDnD.Tk if _HAS_TKDND else tk.Tk


def get_app_dir() -> Path:
    """Возвращает папку, где лежит .exe (если собрано через PyInstaller) или .py."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


APP_DIR = get_app_dir()
REPORTS_DIR = APP_DIR / "Отчеты"
os.chdir(APP_DIR)

try:
    import kpd_automation as ka
except ImportError as e:
    root = tk.Tk()
    root.withdraw()
    messagebox.showerror(
        "Ошибка запуска",
        f"Не найден модуль kpd_automation.py рядом с программой.\n\nПодробности: {e}",
    )
    sys.exit(1)

# Синхронизируем пути конфигов с папкой приложения
ka.CONFIG_FILE = APP_DIR / "prices.json"
ka.NEW_CLIENTS_FILE = APP_DIR / "new_clients.json"
ka.COMPLETED_RECORDS_FILE = APP_DIR / "completed_records.json"
ka.SKIPPED_MASTERS_FILE = APP_DIR / "skipped_masters.json"
ka.SETTINGS_FILE = APP_DIR / "settings.json"
ka.HISTORY_FILE = APP_DIR / "history.json"
ka.SERVICES_FILE = APP_DIR / "services.json"
ka.TELEGRAM_CONTACTS_FILE = APP_DIR / "telegram_contacts.json"
ka.TELEGRAM_LOG_FILE = APP_DIR / "telegram_log.json"
ka.REPORTS_DIR = REPORTS_DIR
REPORTS_DIR.mkdir(parents=True, exist_ok=True)

APP_NAME = getattr(ka, "APP_NAME", "Аналитика")
APP_VERSION = getattr(ka, "APP_VERSION", "2.23.2")
APP_DEVELOPER = getattr(ka, "APP_DEVELOPER", "Iman Yanturin")
APP_DEVELOPER_TG = getattr(ka, "APP_DEVELOPER_TG", "@imanuil")
APP_DEVELOPER_TG_URL = getattr(ka, "APP_DEVELOPER_TG_URL", "https://t.me/imanuil")
# Встроенные PNG-иконки Telegram (синий круг с белым самолётиком) — не требуют внешних файлов
TELEGRAM_ICON_18_B64 = (
    "iVBORw0KGgoAAAANSUhEUgAAABIAAAASCAYAAABWzo5XAAADeklEQVR42nWUz2uUZxDHP/O8776bZLNZs0ajVtKESn8iBUupWFDwUgyN0oNFvFopPVRQr/0XquA1eLREPRTU2oMgSFEKRaWHqm2V1cRaY36s2WR3333f55npITFIa+c4zHwHZr7zEV6EmQAgYtvPTVYpxmMKuwh+BIAorjm4Rsdf/PnzofmX6wFkVWQl8eH3k8dFCkckjoZEBFNdrncOM8N8mDTLT/3y2dC3L/fKC+Udp+/1Zv09E3G5fzQ0G2jeUUQMWxkmGGbiCkUX91bIG/XLSb154Maht5cA3P7zOEDScnI2Kq0Z7cxP56GTmhnO1CIzc2bmMIuciLMstcbM01xKfaNpOTkLyP7zOAF4/7s/jibV9Sfy+kwmIgnYyuIEJyACeTCauVKIhOFywnzqs1AeSEL92bHbB988KVvPPOp3Lr0rheI6yzNgWT0SQc1oeyMNyrrumJ2v9bJzQzdru2O+/umJWpSA78wE7XonRtK9kvQMhvaSOuecE8iC8TxXkkh4t9rF2Egfn7xexuWewd6EH6aazLe9qxZVrVgapNPaG5vqbsUMw9p5oOWVTaUCYyMV9o1U2L6xBMCDvxskxRgXR9x81sJMURMDM1PdHZvaMMFLpkG2VLr4cusAe4b7KCyvj0Y75+5fCwwNlNi4phsD7sy1iQFVE7wXUxuOgwVEDcxodDzXnyyiZny0oYRlObXpJUYGe1dF6qmntpBScBBUcaYECzhTe6iIOcOeNjPO3J3jiysP+epKjUfPFtlY7WFTfw95WL7kn/WU2VZOJIaqmeLM1B46MXfVNIhakFigkjjWd0fce54y21GmZp5z+0mDQiQI8OtMi7YPiBlmQUyDiLmrrpXqBd9emrY4QVXVB0VVaeXKtadNJmqL7Lt0n2+uT5GrcWeuDWYEU7U4wbeXplupXhCALeM3j8aVgRP5wmwm4lYMueyj3KDohHrq2bm5zEzbM7XYoeDI4r6BxC/MHrt/+IOTwrlzEb/ttzc237oUlat7fGMuF4gRkRdfbSsGbeaBWLDYiY/61hbC4vyPDx5v+5T3zsvq0751+npvRmkiKlVGtdXAfKYgtkoIMCcIUcFJT5nQbFxOaB74/dDHS6/EyMj4reMm7ohE/4ORECbF9FTt8LZ/YeQVYNs8fqMa0zWGsUt1GWzOxTWEa5704uPDO/4Dtn8AwCYCPvLFrNsAAAAASUVORK5CYII="
)
TELEGRAM_ICON_16_B64 = (
    "iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAYAAAAf8/9hAAADAUlEQVR42k2TT2tcZRTGf+d978y9M5mZ1EqNqKU2sSAFxZBFpVuFLhIxFBIEwUUJ9AM0q34AcWF2bgQ/gEyhVGgCXeimUgWJQatBSJNU2kbU/LHJzdxM7j3nuEgjnuXD8zuHB54jPJuprscb06Jvd+81qJ+57BIuuZWvAUioPRC3Oxz+fvP76YvFsRdA/g+P3Vh5P9RbH4cQziMBTI+2hwhumNmyHebXF6fOfXXMyH/wlyvXYvu5T706RA96hojLswMOHkCSrBk81qj2dmYXPzg3N9X1KABj3dXx0Ozcrnq7ijkixONoQQSAg8roq2uzFklbndjv7U78ND0yL2OfP2lW7fznmDWH9aAwEYlBQAQqg/3yKMbZwZR3Xh5g9Wlf725ZaNjBWnjaejPRgf1JSZsjVZFbDDGC0yuNojJOpJF3T7eYHO4wMhAZPpHx0ddPYlXkFtqdER3Yn0wqsfHo7m74P4cl7vD6yYzxVzu8NzzImXaNja19Wo2E7dL5bbtHKsHV3Cux8cTNRlwrqdxk4myHK+ef561TDQDKUvlxfYuXTg7Qadb5diNnu6ho1YOoVuJWjSSuipqBG4/3+nzzaJfSjNNp4OHfOWdfaDM0mOHAL5sF/UppJWBmqDrB3FddxN3cl/7c55Mf/uDDhTW+e7jDUDtlaDDD3HGH+5s9Ao6Zu4s4zmpw93lTFTOVLMKLjUihykpecn9jm88WNzCHIPDrZo8kgJqKqYq7zSe7ZXmrZboqaWNY+wdqRkyAhUd7LOAsbfW5u7HPlTdO8VfvkOiuXsuCFflqrnZLAIa/WBpPGq3bWuSKGRIkluYANKKwe2jUolAT1AnEZitWRT6xNjM6H+h6XJsZnS/z7VlJm5FaGlXVEndNcOtXas2IRjfzJI2SNWOZb8+uzYzO0/UYmBal243rVy/MVfnOpKkuSz0LnmbRknqglgarZ5F6Fkx1ucp3JtevXpij241Mi8px54+EaX1l7l4jtBuXBb/kqkfvHOMDR+7YXnHz8bWLxbEX4F/p4LonEtae6QAAAABJRU5ErkJggg=="
)

try:
    from PIL import Image as _PIL_Image, ImageTk as _PIL_ImageTk
    _HAS_PIL_TK = True
except Exception:
    _PIL_Image = None
    _PIL_ImageTk = None
    _HAS_PIL_TK = False

SIDEBAR_ICONS_DIR = APP_DIR / "assets" / "icons"
APPLE_EMOJI_CDN_BASES = (
    "https://cdn.jsdelivr.net/npm/emoji-datasource-apple@15.1.2/img/apple/64/",
    "https://unpkg.com/emoji-datasource-apple@15.1.2/img/apple/64/",
)

# Единый реестр всех 23 цветных Apple-иконок (7 для бокового меню + 16 для кнопок и подвкладок)
# ключ: (возможные имена PNG в паке Apple Color Emoji, базовый размер при 100% DPI)
APPLE_UI_ICONS = {
    "main":       (["1f4ca.png"], 20),
    "motivation": (["1f3c6.png"], 20),
    "yearly":     (["1f4c8.png"], 20),
    "services":   (["2702-fe0f.png", "2702.png"], 20),
    "settings":   (["2699-fe0f.png", "2699.png"], 20),
    "help":       (["1f4d8.png"], 17),
    "history":    (["2139-fe0f.png", "2139.png"], 17),
    "sun":        (["2600-fe0f.png", "2600.png"], 16),
    "moon":       (["1f319.png"], 16),
    "bolt":       (["26a1.png"], 16),
    "check":      (["2705.png"], 16),
    "picture":    (["1f5bc-fe0f.png", "1f5bc.png"], 16),
    "clipboard":  (["1f4cb.png"], 16),
    "bag":        (["1f6cd-fe0f.png", "1f6cd.png"], 16),
    "scroll":     (["1f4dc.png"], 16),
    "refresh":    (["1f504.png"], 16),
    "key":        (["1f511.png"], 16),
    "lock":       (["1f512.png"], 16),
    "lock_key":   (["1f510.png"], 16),
    "unlock":     (["1f513.png"], 16),
    "search":     (["1f50d.png"], 16),
    "mail":       (["2709-fe0f.png", "2709.png"], 16),
    "trash":      (["1f5d1-fe0f.png", "1f5d1.png"], 16),
    "bulb":       (["1f4a1.png"], 16),
    "bug":        (["1f41e.png"], 16),
    "question":   (["2753.png"], 16),
    "chat":       (["1f4ac.png"], 16),
    "excel":      ([], 16),
    "rocket":     (["1f680.png"], 16),
}
SIDEBAR_APPLE_ICONS = {k: APPLE_UI_ICONS[k] for k in ("main", "motivation", "yearly", "services", "settings", "help", "history")}

# Встроенные цветные PNG-иконки в стиле Apple (работают мгновенно даже без интернета и в .exe)
APPLE_FALLBACK_ICONS_B64 = {
    "main": (
        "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"
        "3z1nzNmAYlAliR0agWkawmpIUgwZLo9w+s2z2NgzlxrBVRyiGUQ8PjTU1FF2Dd7L5tEzH+B0ntR8iebpCVIlIV8SfFnRegltLLLH"
        "WN46VUfdla5SF5s4f/yu27+wWigUApmZUfPgg+ijj/993/Su3Sdef/31seMvPJ+M58dtsxmtN5PtSBYEDDSTJiqCpFI4r52Mkc4T"
        "DIJvNBA8KSuoU4xZP2qu9V02DFherfjbbr3N3/ylW+z5ixe+/O27D75YKBQC2Xh5+ciRZ745umvqianJMbt7Iucy6RBjulwxaLtD"
        "blcf6dPNiBGUdpci22up916iOGFxtRoUKxEL8+cfuO/eOx4qFArBoUOHXGfutRcP//LoHXs/89mfj09M3DA+OkwQBJf1bto5T6lS"
        "ZWlp6aPF+YuHf/Ctux5Zs2Ubv6p27qhHfvyTX31jZHLXTUbMkMf36iv+i+ExGLz6erm4/Nafjv322TdfeunCBhu6j87N5v9hFAqF"
        "HW+XFAoaqKr5NKStq2so/xt9vJasgZDzjwAAAABJRU5ErkJggg=="
    ),
    "motivation": (
        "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"
        "TkSuQmCC"
    ),
    "yearly": (
        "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"
    ),
    "services": (
        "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"
    ),
    "settings": (
        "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"
        "d7f/A7s8canqXHM/AAAAAElFTkSuQmCC"
    ),
    "help": (
        "iVBORw0KGgoAAAANSUhEUgAAACIAAAAiCAYAAAA6RwvCAAAE1klEQVR42rWYT4gcRRTGf6+6Z2b/ObibQBKTGJRVQsAgKop4iEJO"
        "ggQCm7MRghfBowdZ4gqegofgIRAP4kGULHgQPHhQzMVAyBIhJmqiBjV/NFnMv92dmZ6ueh6quqdnt2d3nTEF3byhq6e+/t73vlfd"
        "UD4EVLhv47ApWbAMBArwyHPv7XZxddJBbBsNGgv/EEVR1+QoP3WPqOSCVKopaevc1e+PXCquUwJEhakDZseNXRV1mz+Ryvh+qU7g"
        "TJ3hUUO9voCzgirh0EIcfjt6XFecU+zd35N08a9Xr5ye/pSpExGzB+xKIFNTEbOzdvsLR4/Ho9sPpSlWKnXadoTNjz3M5FNbaTQs"
        "6hRrwVrF2ZLYKS71sXOKtYpNFUfF6uKNauvSZxf/OHVmF5xwIAoQd0B4dNueP3Iwqgwfsq07icRjFXAi4rBpQnNxiXbT4lxYOABy"
        "GQhHDsY57YqtVdCmENWUeHRsy9PjtetzspSlKF4hEIn2gyiCAZFi1lx+ZHkVBPW0io9DGKj2MnDOq0ERUBXyf+iMuESqLUD8DQX1"
        "qOJCClBotJRmK7CShnTYDkM2xKLKcFVQ1VCMSllFrgSiJZUU7rfWi7GZKFvHDTs2Cu12JsSQDgcaUmcEbt52nP01oRoRwJSPeH11"
        "70lXB61E2VQXjh4cZmLUYJ0iIihaaj1xBG8eu8sXpxo8MBJhU+0fiNB5Si9SwSDEEQUZCWjnpwLOQa0ijNY8W3kt98+Ip9VaJTbw"
        "503LGx8usnOrIWln6VCcEoTp/SMyMH/H8t35hLEhyfXVF5DifdYqaapUIrh4LeX0zy4HkbGlORDvHcM1YXSIwMbyf+yLEXDWP7GP"
        "lZd2V9n7ZJWkrfkc8MVZq8APvyV8fnLJp1Y14BgEiHRrBIUkUR4cESYfilhqdUpNw9zhqrDUdDhVjCusrwzISBCfs14TtVj46kyL"
        "UxcSJO8pmtMnKHcWXLC0gkh14KrJKsanyIYqmL/tvGsWup+G+bEBI4o6zawVHVgjLO8pnqFKZlSdtfzJZN04u6Coim9xOqBYfWft"
        "pAdVXKEaOqwsT0cWak93XbdYcR1GXKFEu0HQDUKL81YvX8M6jURR39icrgKik4aVIDQApE8g4c5MpDnNPUBoDyZyMga1+EwoWjCE"
        "lSDoBtGZ2QE0qI90lSiszQQlqVHyzVPfPlJU/LrSwTJvycG5UsXGawKQsFsSMAgubBF9zyc8ZfBPyWIPQgp7GRFADRCjaGXdQIwx"
        "WDVYayCKUSvQbqNZ18s1sXoVqXYZmsbtq5A2zl2fO97wL1ozrseeVdQ5pdFcpF4XqrUUTAuSa8jSPIjpUYLaHZXMMWK12UxIkK8B"
        "ZQ8RJykHokqtFqe8+9YzvPjsJMaASNj4Sn9voc4pQ9WYy1du8Pr0N1y/txj1Ts3seQVotxber8bpyzsnJ3THtgnt8Vra12gkieLU"
        "IrIKEGYchw+bv2emv5144u0vZz6Ye+W1/bfchvGxrF31DUBViSPD/K17JqpUonbb/rjGS7gKCht27ttCbfdHQyP1vbWhqhn4w4B4"
        "MJEB204+vtz45RBzW2wm1LW+BoxufHTfHqqbHhcT1RCnA1AiIrVWYtOzt386dvI/PsP9+jxSTm+8iqELqv/f+u8gXDggzIotu/wv"
        "VDPynIxxQX8AAAAASUVORK5CYII="
    ),
    "history": (
        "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"
        "roV3BPgv0FPqCV1WZxAAAAAASUVORK5CYII="
    ),
    "sun": (
        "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"
    ),
    "moon": (
        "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"
    ),
    "bolt": (
        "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"
        "t/zP1nhex/8EM7Wy0g89Y64AAAAASUVORK5CYII="
    ),
    "check": (
        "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"
        "YII="
    ),
    "picture": (
        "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"
        "TkSuQmCC"
    ),
    "clipboard": (
        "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"
    ),
    "bag": (
        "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"
        "/y8Fuh6BqHLIYAAAAABJRU5ErkJggg=="
    ),
    "scroll": (
        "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"
    ),
    "refresh": (
        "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"
    ),
    "key": (
        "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"
    ),
    "lock": (
        "iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAG/UlEQVR42qVXb4xUVxX/nfvezM6y02U7sIsFKpVQiV2FWGitpBbW"
        "YtTGGsDshkSb2oaisRJiST9Uio9HNFGqicSkSbXtB1MrLh8s7QdIugprqxQKhhLYSquEAmVhgf0zOzsz7717zvHDe7MzsLsw6E1u"
        "3nv33XPO75zzO/cPUH+jzu5u50aTkjlUt9L6pikBpADw7fU/vW3MRl9Pp819KdeZAwCR5Y/DMHqnyc3s+cNvn+2/Vub/A6BKINJ9"
        "+/a5L3T/7SctLdM3LGpf2HLn/E+ipTkLABjOF/DhqTM4dvzk8PDIyG++1/XAto6ODluR/d8BqJK3dSuhtX3ah//64LX7ln7+wa+t"
        "uAefaMuFA1eG0/lCEQDQnJ2Gthkt4YWBwfTe/e/i4JGjPQsW3rkal04U/a1b9XogrptTDzDbtvkya177zq903P/QI99aGfQPDLp/"
        "2v1X5429+y++deDIewfefe/swSPHG06duTD99jltWPmlu4NiwJ8+eOjwZ57/lb/TU5je3l7FzbblnucCQOe6Lav9Ha/q4GgQ7D/Y"
        "p489tX141eObn3h0o9dSmfvoRq9l1eObn3jsqe3D+w/26eBoEPg7XtXOdVtW1+qarE35YwUgvQCcdGpjx7IlWhgrme7X/xIUCiPf"
        "eO3ln70NAJ7nGQDwfX8YwO86129+v/v1np7582Y7HcuW6Psn/70RwJ8ruupuqkoA8PDaZ2Y9uXlH4ezFEdndc1jXrNvyEgBs2LCh"
        "IWZ5tUriMWDNumdf3t1zWM9eHJEnN+8oPLz2mVm1Oq9tZrLBrq4uAwDshnfMnHFr07TGDH90rh8B2z2e55ljuRxfXWKkx3I59jzP"
        "WGv3fHSuH9MaG3jmjFub2A3vqNVZFwCgM/YLblNjJgMioFgsQSIZ9H1f2vraJ5Cqra9dfd+XyOqVYrEEIkJjJgOF21Srs24O1OQD"
        "qgpA4aiQB5j+Uz3GA64CURk7okJAIqM3Jv+kAAYGTlB3J5wXjVG4KbjpBsBJoZhqCX1AcORFmSCUjH051RLCqcoAQHcnnF03A6B3"
        "xVbp9X3peqTk0Ogl5M+fBvIDmDN0dPbP722cGznTnRSPcK1MZezE0NHZyM9E/vxpUOEyMm6ArlfAy5efcOtZCQkADr+wxO19qW+L"
        "k0p9N92cmWsMgVlIOQpJlYkAaDUHlLzFiSKHnFTacYwqqwZj0RlW3rHp76O/9gDjAzIlAM+D2bYN8oul0/5412eb1y5edRuyORdq"
        "GUaSnIoAIlDm+J2TbxGAGSoCtRZqBQTB0CXB0QOC0/3yy6ffyT/teTC+XwUxDqC7E07XLvD2pU0rZ8/NvLlmy8KwMZdypRAZUoFa"
        "hjIrEsPKHBtnhrIAEn8rM0iElGOZhhTLxfMsb+yGmy/jC5veyh/q7ISzaxf4Kg6cGIjBBIFdOX9RszTmHBNcKhlDWuMtU8WY2hoQ"
        "IiCZCAQiKIyxmZkTWfApR//xT/0mgEN3DVQdn0AMIsq4aTKIrJAyIFpVHnsHtYyUEThGAIdhQ0EUMkir81AByoooANIpEBFlb1gF"
        "BChYAMtQyyDIVUqFY+MXPo7Q82YJUMXK5Q5mzQTCMtdEQiBWYaN4zWQGzDUEnHohUgGsjUGgalyFQSywEWNXdwH/OcUAAUNDjO9/"
        "x4ASPihLLGKBKEoqRgA1E88fEwEYE7PdWihbkApq824gKI1ZDA8rstlY39CIolxkZFIMtgq2sXHLgI0QR4PNpOcfM3kANJGO0zCu"
        "jRkcWNzSKLjnboMoAiIL3LtIkW1ghEEc8ijpNgRspIjCmMOm7s1I4hSorbqilpOoMDSyWLwQcFzAdYDPLRBEiaEoir22kcZjCRiR"
        "ya25U21AsDaucZUaRss4MYeGBCpxVC8PArlsbEgZYFaMY7fxCilc515AxihEgCipAq0aBzNgBWQYVwaB0aKBIeDKEIHnKGwIiCQc"
        "4ITHESA0dQomRkBhqBIBywCqxivPsKxobSF89YsCUSDXrCiVYq8lMTwOIoprTwRQqqMKBDRWKsZLrkQWqJShxNUgrChGwJxWxe1t"
        "CraKchkoFZOVOap6X0mBAWAtBKDylCTsa4u3tMYs7f7gpKWL50JkG1mMWDVgJWFVUZWYFhoE0NGCar4ALQfxHsQJR9lWOwRSGIMO"
        "jpJxDXoAoL2tepgZvxf09UE9D+bHvw/OPdCayuYv0P3pBiGHmIKiUqmEuBfjZ7kMCsugMCAKAqKgnDyTHoZEYQAqjBFdGXSdgVHd"
        "uent/HOeB/PD5yfZDWsvIz4gzy275Udpgx+kGjB7An+uc9LSmv8EiCoNsOgri2nUX9ELpms00HWubHp4PVIHjs9oHbNq6j7TN1Zf"
        "pzvQeenByw/tRXDTNyNveR0H1pvTNamz/wW50Zz7K4eL8QAAAABJRU5ErkJggg=="
    ),
    "lock_key": (
        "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"
        "RK5CYII="
    ),
    "unlock": (
        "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"
        "+8L79DS8ff0PkLwX29ics5gAAAAASUVORK5CYII="
    ),
    "search": (
        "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"
        "9/SoBh8AAAAASUVORK5CYII="
    ),
    "mail": (
        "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"
    ),
    "trash": (
        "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"
    ),
    "bulb": (
        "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"
    ),
    "bug": (
        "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"
        "AAYYUQbqTDVHAAAAAElFTkSuQmCC"
    ),
    "question": (
        "iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAFKklEQVR42rVXW2xUVRRd+5x7OzPt0KnYB9NSB4oorxANKkowJhC/"
        "jAkhgj8mJn6o8REwlh8xKTVBTQqRxGj0w+iHiQQSDRojP2oIkURSDag8FMqr7ZROS9vpzJ07c+85e/vB1PSHMjPS83nuvmev/Vjr"
        "7EOoYQlAhwF15okn6L/NY8cAgHsBxjwuOgTouQy2AboHUBUfWI3zm8EDPYlE04RSj4L0ClJIsEiegIsQ+e3DiYmhGSCHAXtHAAhA"
        "BEj/unXuwcHBtxKx2EtddyWSi+INiCiNwBiMFXxczU7nbvj+d6zUO33p9N+VgKBKnO8BaNnatbEzmcyRxxa3b97QlcLCWJS1UhYs"
        "gGUy1lLeL+pzmXH8NDScyxrzXF86/W0PoObqC307AGcB/THASwWfPbk0teWpNSuDmFJKs0iuUHQKxZIWa0mxgFjQ1dho2uvrYwNT"
        "2WfW1dd//24+n94G6LPl8lUFYCaFO9ra1i9ravxw65qVBta6Ob+EHy9dUUcvXQ77R0bz/0xMRkmEWiJReKVAL4pGTdzR7pns9Opf"
        "crkvzgA4dgsAc3brqnKJSOT5h5NtEiEFExj+4cIA/TBw5dPLufyqa5634vT4+KaDFy72nxy5TlGAs37RWRpr4MWx2MbXW1rW9gJ8"
        "K2Y4cwHoLTdQg+uu74jHARFOZ6f1H2Pjf340Mf7yLNPr3anU0ycymXP3xeOJCJE4AKdiMXUhl3sUwOlysFxNBgiAvNLSEo86Tkqx"
        "kO/5biaXp4D5OADqAeoA0IuAu+/q1eueMaemikUSazkMQ8SI4CrVNleQzhzdDwLQAsAyj355/h/FIqEDuA2ue65swgCQLNdXEd0t"
        "zCgZQ8QsJWtFRIo1AaDyob1jY/k329oeGZ2erssCuCeRwMDQ0HTZjA8BajtgdrS1PbsoGl3TQMR+GColItdLJYJSpwBg9S2a0KlE"
        "iPaPjnoAPABANgsAmM3v7vb2V5scZ//6xkYYa0kx25EgUNeKxcuk9fGykHHNAACQzGqMbTed210dHctdok+6otFND8TjWEAEawxP"
        "GyP9+TyFzG98MDLiD92ku/0/AGRGMsuR27dTqQdd5qPrGxtbuyIRY5i1NYbHjNG/FwoqHQTdfSMjR24nx0611zAAiXV1JfJB8PXG"
        "pqbWJa4besa4xlp7JQz1X74/URB5rS+d/uoQoLff5i5Q1QDYA2gCZNz3X1pdX79ksdbhVBC4fhjyr4WCPul535SIHnp/aKgi51Vn"
        "YIZ2Ea23JLWWQhgqMNuLYagHguDzfcPDLwBApc6rBUC9AL+YTNZHlEppZiqJUMBMw2FoCXivfHPq7YCp9FCnivqDAGjXjSjA1dYa"
        "YmZhViWRrBaZIEAEsL1VRFVtCZAAYESaB5mJmSE3+bUwopTUMuNVDGBGGSPXruVsR8fOU0HQaohMHZGjmDNqeHh6tt28DqZ3YL6s"
        "7aeZ2XBXe/v9ZO3OOse5N2C+KEQH+tLpv2e+zwuAsgLK7s7OrghwYvOSe1qT8QYMT2bx83A6UwI27B0cvNRTZkul51YjRAqA+EHQ"
        "vamzo3VDe3sxqV27sbm5+Hhzc6tvTHeZLArzxAIGgDqtVyTdOpu7MelOFYtaWYsFIraOaMVsu/nKAIzI+UuTU7roeaHvedbL58NB"
        "z9NMdL4Wea82AxRxnH0nJie3Fkql1noRTBmjz4ZhxlVqX7mneN5ZsLuzcxmYd2qlljNwQYADewcHB2phQU0v42r277gUEyDlGX9m"
        "zFYAmGp8lv8L1g2Mu9Is6M0AAAAASUVORK5CYII="
    ),
    "chat": (
        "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"
        "VdF/AMaKuGGxg6fJAAAAAElFTkSuQmCC"
    ),
    "excel": (
        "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"
    ),
    "rocket": (
        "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"
    ),
}
SIDEBAR_FALLBACK_ICONS_B64 = {k: APPLE_FALLBACK_ICONS_B64[k] for k in SIDEBAR_APPLE_ICONS}


def get_widget_dpi_scale(widget) -> float:
    """Возвращает коэффициент масштабирования экрана Windows (1.0 при 100%, 1.25 при 125% и т.д.)."""
    try:
        dpi = float(widget.winfo_fpixels("1i"))
        if dpi > 0:
            return max(1.0, min(2.0, dpi / 96.0))
    except Exception:
        pass
    return 1.0


def load_apple_icon_image(icon_key: str, scale: float = 1.0, base_px: int = None):
    """
    Загружает цветную PNG-иконку в стиле Apple (для бокового меню, кнопок и подвкладок):
      1) сначала проверяет локальный файл assets/icons/<key>.png (скачанный Apple Emoji или свой PNG);
      2) если файла ещё нет — берёт встроенную цветную PNG-иконку в стиле Apple (работает оффлайн).
    """
    if icon_key not in APPLE_UI_ICONS:
        return None
    _cands, default_px = APPLE_UI_ICONS[icon_key]
    eff_base = int(base_px) if base_px is not None else int(default_px)
    px_size = max(12, int(round(eff_base * max(1.0, min(2.0, float(scale or 1.0))))))

    png_path = SIDEBAR_ICONS_DIR / f"{icon_key}.png"
    raw_bytes = None
    if png_path.is_file():
        try:
            data = png_path.read_bytes()
            if data.startswith(b"\x89PNG\r\n\x1a\n"):
                raw_bytes = data
        except Exception:
            raw_bytes = None

    if raw_bytes is None:
        b64_str = APPLE_FALLBACK_ICONS_B64.get(icon_key)
        if b64_str:
            try:
                raw_bytes = base64.b64decode(b64_str)
            except Exception:
                raw_bytes = None

    if not raw_bytes:
        return None

    if _HAS_PIL_TK and _PIL_Image is not None and _PIL_ImageTk is not None:
        try:
            with _PIL_Image.open(io.BytesIO(raw_bytes)) as im:
                im_rgba = im.convert("RGBA").resize((px_size, px_size), _PIL_Image.Resampling.LANCZOS)
                return _PIL_ImageTk.PhotoImage(im_rgba)
        except Exception:
            pass

    # Резерв без Pillow: встроенные PNG уже 2x (40px / 34px / 32px), уменьшаем ровно вдвое
    b64_fb = APPLE_FALLBACK_ICONS_B64.get(icon_key)
    if b64_fb:
        try:
            return tk.PhotoImage(data=b64_fb).subsample(2, 2)
        except Exception:
            pass
    return None


def load_sidebar_icon_image(icon_key: str, scale: float = 1.0):
    return load_apple_icon_image(icon_key, scale=scale)


def ensure_sidebar_apple_icons_async(app_root, on_icon_ready):
    """
    В фоновом потоке (один раз) докачивает официальные Apple Color Emoji PNG (64x64)
    в папку assets/icons/ (сначала 7 иконок бокового меню, затем 16 иконок кнопок и подвкладок)
    и плавно обновляет их в интерфейсе. При отсутствии сети тихо оставляет встроенные цветные иконки.
    """
    if not _HAS_PIL_TK:
        return

    def _worker():
        try:
            SIDEBAR_ICONS_DIR.mkdir(parents=True, exist_ok=True)
        except Exception:
            return
        for key, (candidates, _sz) in APPLE_UI_ICONS.items():
            if not candidates:
                continue
            target = SIDEBAR_ICONS_DIR / f"{key}.png"
            if target.is_file():
                try:
                    if target.stat().st_size > 200:
                        continue
                except OSError:
                    pass
            downloaded = False
            for cdn_base in APPLE_EMOJI_CDN_BASES:
                if downloaded:
                    break
                for fname in candidates:
                    url = cdn_base + fname
                    try:
                        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
                        with urllib.request.urlopen(req, timeout=8) as resp:
                            raw = resp.read()
                        if raw.startswith(b"\x89PNG\r\n\x1a\n") and len(raw) > 200:
                            tmp_path = SIDEBAR_ICONS_DIR / f"{key}.png.tmp"
                            tmp_path.write_bytes(raw)
                            os.replace(tmp_path, target)
                            try:
                                app_root.after(0, lambda k=key: on_icon_ready(k))
                            except Exception:
                                pass
                            downloaded = True
                            break
                    except Exception:
                        continue

    threading.Thread(target=_worker, daemon=True).start()

THEMES = {
    "light": {
        "bg": "#F5F7FA", "surface": "#FFFFFF", "zebra": "#F7F9FC",
        "fg": "#1F2937", "fg_strong": "#111827", "muted": "#5B6472", "muted_alt": "#6B7280",
        "title": "#1E3A5F", "header_bg": "#2F5597", "header_fg": "#FFFFFF",
        "section_bg": "#EDF2F8", "section_fg": "#1F4E78",
        "status_bg": "#E6ECF5", "status_fg": "#1F3A60", "status_ver": "#4B5563",
        "banner_bg": "#EBF3FE", "banner_fg": "#1E3A5F", "banner_border": "#BFD7FA",
        "warn_bg": "#FEF3C7", "warn_fg": "#92400E", "warn_border": "#F59E0B",
        "input_bg": "#FFFFFF", "input_fg": "#111827",
        "btn_bg": "#E2E8F0", "btn_fg": "#1F2937", "btn_active": "#CBD5E1",
        "accent_bg": "#2F5597", "accent_fg": "#FFFFFF", "accent_active": "#1E3A5F",
        "tab_bg": "#E2E8F0", "tab_sel_bg": "#F5F7FA", "tab_fg": "#334155", "tab_sel_fg": "#1E3A5F",
        "bad_bg": "#FFC7CE", "bad_fg": "#9C0006", "good_bg": "#C6EFCE", "good_fg": "#006100",
        "ok_bg": "#EDF2F8", "ok_fg": "#1E3A5F", "ret_ok_bg": "#DDEBF7", "ret_ok_fg": "#1E3A5F",
        "typo_bg": "#FEF3C7", "typo_fg": "#92400E",
        "chart_bg": "#FFFFFF", "chart_border": "#CBD5E1", "chart_grid": "#E5E7EB",
        "chart_axis": "#94A3B8", "chart_text": "#374151", "chart_line": "#2F5597",
        "chart_bar": "#3B82F6", "chart_bar_out": "#1D4ED8", "chart_avg": "#D97706", "chart_avg_txt": "#92400E",
        "link_fg": "#1D4ED8", "sep_fg": "#CBD5E1",
        "sidebar_bg": "#EEF2F7", "sidebar_border": "#D6DFE9", "sidebar_fg": "#334155",
        "sidebar_muted": "#64748B", "sidebar_hover_bg": "#E2E8F0",
        "sidebar_active_bg": "#FFFFFF", "sidebar_active_fg": "#1E3A5F", "sidebar_accent": "#2F5597",
        "card_bg": "#FFFFFF", "card_border": "#D8E1EC", "card_title": "#64748B", "card_val": "#0F172A", "card_sub": "#64748B",
        "toast_ok_bg": "#065F46", "toast_ok_fg": "#ECFDF5", "toast_ok_border": "#10B981",
        "toast_info_bg": "#1E3A5F", "toast_info_fg": "#EFF6FF", "toast_info_border": "#3B82F6",
        "toast_warn_bg": "#92400E", "toast_warn_fg": "#FEF3C7", "toast_warn_border": "#F59E0B",
        "fresh_bg": "#DCFCE7", "fresh_fg": "#166534",
        "recent_bg": "#E0F2FE", "recent_fg": "#075985",
        "stale_bg": "#FEF3C7", "stale_fg": "#92400E",
        "tooltip_bg": "#0F172A", "tooltip_fg": "#F8FAFC", "tooltip_muted": "#CBD5E1", "tooltip_border": "#334155",
    },
    "dark": {
        "bg": "#0F172A", "surface": "#1E293B", "zebra": "#263348",
        "fg": "#E2E8F0", "fg_strong": "#F8FAFC", "muted": "#94A3B8", "muted_alt": "#94A3B8",
        "title": "#93C5FD", "header_bg": "#1E3A5F", "header_fg": "#F8FAFC",
        "section_bg": "#283548", "section_fg": "#93C5FD",
        "status_bg": "#162033", "status_fg": "#CBD5E1", "status_ver": "#94A3B8",
        "banner_bg": "#172554", "banner_fg": "#DBEAFE", "banner_border": "#1D4ED8",
        "warn_bg": "#451A03", "warn_fg": "#FDE68A", "warn_border": "#D97706",
        "input_bg": "#334155", "input_fg": "#F8FAFC",
        "btn_bg": "#334155", "btn_fg": "#F1F5F9", "btn_active": "#475569",
        "accent_bg": "#2563EB", "accent_fg": "#FFFFFF", "accent_active": "#1D4ED8",
        "tab_bg": "#1E293B", "tab_sel_bg": "#0F172A", "tab_fg": "#94A3B8", "tab_sel_fg": "#93C5FD",
        "bad_bg": "#7F1D1D", "bad_fg": "#FECACA", "good_bg": "#14532D", "good_fg": "#BBF7D0",
        "ok_bg": "#1E3A5F", "ok_fg": "#DBEAFE", "ret_ok_bg": "#1E3A5F", "ret_ok_fg": "#BAE6FD",
        "typo_bg": "#78350F", "typo_fg": "#FEF3C7",
        "chart_bg": "#1E293B", "chart_border": "#334155", "chart_grid": "#334155",
        "chart_axis": "#64748B", "chart_text": "#CBD5E1", "chart_line": "#60A5FA",
        "chart_bar": "#3B82F6", "chart_bar_out": "#60A5FA", "chart_avg": "#FBBF24", "chart_avg_txt": "#FDE68A",
        "link_fg": "#60A5FA", "sep_fg": "#334155",
        "sidebar_bg": "#131C2E", "sidebar_border": "#263348", "sidebar_fg": "#CBD5E1",
        "sidebar_muted": "#64748B", "sidebar_hover_bg": "#1E293B",
        "sidebar_active_bg": "#1E3A5F", "sidebar_active_fg": "#FFFFFF", "sidebar_accent": "#60A5FA",
        "card_bg": "#1E293B", "card_border": "#334155", "card_title": "#94A3B8", "card_val": "#F8FAFC", "card_sub": "#94A3B8",
        "toast_ok_bg": "#065F46", "toast_ok_fg": "#ECFDF5", "toast_ok_border": "#34D399",
        "toast_info_bg": "#1E3A5F", "toast_info_fg": "#EFF6FF", "toast_info_border": "#60A5FA",
        "toast_warn_bg": "#78350F", "toast_warn_fg": "#FEF3C7", "toast_warn_border": "#FBBF24",
        "fresh_bg": "#14532D", "fresh_fg": "#BBF7D0",
        "recent_bg": "#1E3A5F", "recent_fg": "#BAE6FD",
        "stale_bg": "#78350F", "stale_fg": "#FDE68A",
        "tooltip_bg": "#020617", "tooltip_fg": "#F8FAFC", "tooltip_muted": "#94A3B8", "tooltip_border": "#475569",
    },
}


def find_app_icon_path():
    candidates = [APP_DIR / "app_icon.ico"]
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        candidates.append(Path(meipass) / "app_icon.ico")
    for p in candidates:
        if p.exists() and p.is_file():
            return p
    return None


def apply_window_icon(win) -> None:
    ico = find_app_icon_path()
    if not ico:
        return
    try:
        if sys.platform.startswith("win"):
            win.iconbitmap(default=str(ico))
        else:
            win.iconbitmap(str(ico))
    except Exception:
        pass


def enable_windows_dpi_awareness() -> None:
    """Чёткий шрифт на Full HD / 4K экранах Windows."""
    if sys.platform.startswith("win"):
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            try:
                ctypes.windll.user32.SetProcessDPIAware()
            except Exception:
                pass


def enable_windows_drag_and_drop(tk_root: tk.Tk, drop_queue: collections.deque) -> bool:
    """
    Безопасный резервный Drag & Drop для Windows (когда tkinterdnd2 не установлен):
      - Использует официальный API comctl32.SetWindowSubclass / DefSubclassProc / RemoveWindowSubclass
        (не перезаписывает GWL_WNDPROC напрямую);
      - Внутри Win32-колбэка НЕ вызывает ни одной функции Tkinter/Tcl (полностью исключает
        реентерабельные падения Python/Tk при WM_DROPFILES) — только кладёт пути в Python deque;
      - Разрешает WM_DROPFILES через ChangeWindowMessageFilterEx (UIPI).
    """
    if not sys.platform.startswith("win"):
        return False
    try:
        from ctypes import wintypes

        api = getattr(tk_root, "_win_dnd_api", None)
        if api is None:
            user32 = ctypes.WinDLL("user32", use_last_error=True)
            shell32 = ctypes.WinDLL("shell32", use_last_error=True)
            comctl32 = ctypes.WinDLL("comctl32", use_last_error=True)

            LRESULT = ctypes.c_ssize_t
            WPARAM = ctypes.c_size_t
            LPARAM = ctypes.c_ssize_t
            UINT_PTR = ctypes.c_size_t
            DWORD_PTR = ctypes.c_size_t

            SUBCLASSPROC = ctypes.WINFUNCTYPE(
                LRESULT, wintypes.HWND, wintypes.UINT, WPARAM, LPARAM, UINT_PTR, DWORD_PTR
            )

            user32.GetParent.argtypes = [wintypes.HWND]
            user32.GetParent.restype = wintypes.HWND

            user32.GetAncestor.argtypes = [wintypes.HWND, wintypes.UINT]
            user32.GetAncestor.restype = wintypes.HWND

            shell32.DragAcceptFiles.argtypes = [wintypes.HWND, wintypes.BOOL]
            shell32.DragAcceptFiles.restype = None

            shell32.DragQueryFileW.argtypes = [ctypes.c_void_p, wintypes.UINT, ctypes.c_void_p, wintypes.UINT]
            shell32.DragQueryFileW.restype = wintypes.UINT

            shell32.DragFinish.argtypes = [ctypes.c_void_p]
            shell32.DragFinish.restype = None

            comctl32.SetWindowSubclass.argtypes = [wintypes.HWND, SUBCLASSPROC, UINT_PTR, DWORD_PTR]
            comctl32.SetWindowSubclass.restype = wintypes.BOOL

            comctl32.RemoveWindowSubclass.argtypes = [wintypes.HWND, SUBCLASSPROC, UINT_PTR]
            comctl32.RemoveWindowSubclass.restype = wintypes.BOOL

            comctl32.DefSubclassProc.argtypes = [wintypes.HWND, wintypes.UINT, WPARAM, LPARAM]
            comctl32.DefSubclassProc.restype = LRESULT

            chg_filter_ex = getattr(user32, "ChangeWindowMessageFilterEx", None)
            if chg_filter_ex is not None:
                chg_filter_ex.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.DWORD, ctypes.c_void_p]
                chg_filter_ex.restype = wintypes.BOOL

            chg_filter = getattr(user32, "ChangeWindowMessageFilter", None)
            if chg_filter is not None:
                chg_filter.argtypes = [wintypes.UINT, wintypes.DWORD]
                chg_filter.restype = wintypes.BOOL

            api = {
                "user32": user32,
                "shell32": shell32,
                "comctl32": comctl32,
                "SUBCLASSPROC": SUBCLASSPROC,
                "chg_filter_ex": chg_filter_ex,
                "chg_filter": chg_filter,
            }
            tk_root._win_dnd_api = api
            tk_root._win_dnd_hooks = {}

        user32 = api["user32"]
        shell32 = api["shell32"]
        comctl32 = api["comctl32"]
        SUBCLASSPROC = api["SUBCLASSPROC"]
        chg_filter_ex = api["chg_filter_ex"]
        chg_filter = api["chg_filter"]
        hooks = tk_root._win_dnd_hooks

        WM_NCDESTROY = 0x0082
        WM_DROPFILES = 0x0233
        WM_COPYDATA = 0x004A
        WM_COPYGLOBALDATA = 0x0049
        MSGFLT_ALLOW = 1
        MSGFLT_ADD = 1
        GA_ROOT = 2
        SUBCLASS_ID = 0x4B504401

        tk_root.update_idletasks()
        inner_hwnd = int(tk_root.winfo_id() or 0)
        if not inner_hwnd:
            return False

        parent_hwnd = int(user32.GetParent(inner_hwnd) or 0)
        root_hwnd = int(user32.GetAncestor(inner_hwnd, GA_ROOT) or 0)

        target_hwnds = []
        for h in (root_hwnd, parent_hwnd, inner_hwnd):
            if h and h not in target_hwnds:
                target_hwnds.append(h)

        if chg_filter is not None:
            for m_id in (WM_DROPFILES, WM_COPYDATA, WM_COPYGLOBALDATA):
                try:
                    chg_filter(m_id, MSGFLT_ADD)
                except Exception:
                    pass

        any_ok = False
        for hwnd in target_hwnds:
            if chg_filter_ex is not None:
                for m_id in (WM_DROPFILES, WM_COPYDATA, WM_COPYGLOBALDATA):
                    try:
                        chg_filter_ex(hwnd, m_id, MSGFLT_ALLOW, None)
                    except Exception:
                        pass

            shell32.DragAcceptFiles(hwnd, True)

            if hwnd in hooks:
                any_ok = True
                continue

            proc_ref = [None]

            def _make_subproc(p_ref):
                def _subproc(h, msg, wparam, lparam, uid, _ref_data):
                    if msg == WM_DROPFILES:
                        hdrop = ctypes.c_void_p(wparam)
                        try:
                            count = shell32.DragQueryFileW(hdrop, 0xFFFFFFFF, None, 0)
                            if 0 < count < 512:
                                paths = []
                                for i in range(count):
                                    length = shell32.DragQueryFileW(hdrop, i, None, 0)
                                    if 0 < length < 32768:
                                        buf = ctypes.create_unicode_buffer(length + 1)
                                        shell32.DragQueryFileW(
                                            hdrop, i, ctypes.c_void_p(ctypes.addressof(buf)), length + 1
                                        )
                                        if buf.value:
                                            paths.append(buf.value)
                                if paths:
                                    # Только чистый Python deque — НИКАКИХ вызовов Tkinter/Tcl внутри WNDPROC!
                                    drop_queue.append(paths)
                        except Exception:
                            pass
                        finally:
                            try:
                                shell32.DragFinish(hdrop)
                            except Exception:
                                pass
                        return 0
                    if msg == WM_NCDESTROY:
                        try:
                            if p_ref[0] is not None:
                                comctl32.RemoveWindowSubclass(h, p_ref[0], uid)
                        except Exception:
                            pass
                        hooks.pop(int(h or 0), None)
                    return comctl32.DefSubclassProc(h, msg, wparam, lparam)

                return SUBCLASSPROC(_subproc)

            sub_proc = _make_subproc(proc_ref)
            proc_ref[0] = sub_proc
            ok = comctl32.SetWindowSubclass(hwnd, sub_proc, SUBCLASS_ID, 0)
            if ok:
                hooks[hwnd] = sub_proc
                any_ok = True

        return any_ok
    except Exception:
        try:
            (APP_DIR / "kpd_app_error.log").write_text(
                ka.mask_secrets("Drag & Drop init error:\n" + traceback.format_exc()),
                encoding="utf-8",
            )
        except Exception:
            pass
        return False


def get_system_downloads_dir() -> Path:
    """
    Возвращает путь к системной папке «Загрузки» (в том числе если она
    перенесена на другой диск в Windows). Если не найдена — возвращает APP_DIR.
    """
    if sys.platform.startswith("win"):
        try:
            class GUID(ctypes.Structure):
                _fields_ = [
                    ("Data1", ctypes.c_uint32),
                    ("Data2", ctypes.c_uint16),
                    ("Data3", ctypes.c_uint16),
                    ("Data4", ctypes.c_ubyte * 8),
                ]

            folder_id = uuid.UUID("{374DE290-123F-4565-9164-39C4925E467B}")
            guid = GUID(
                folder_id.time_low,
                folder_id.time_mid,
                folder_id.time_hi_version,
                (ctypes.c_ubyte * 8)(*folder_id.bytes[8:]),
            )
            p_path = ctypes.c_wchar_p()
            hr = ctypes.windll.shell32.SHGetKnownFolderPath(
                ctypes.byref(guid), 0, None, ctypes.byref(p_path)
            )
            if hr == 0 and p_path.value:
                dl_path = Path(p_path.value)
                try:
                    ctypes.windll.ole32.CoTaskMemFree(p_path)
                except Exception:
                    pass
                if dl_path.exists():
                    return dl_path
        except Exception:
            pass

    for candidate in (Path.home() / "Downloads", Path.home() / "Загрузки"):
        if candidate.exists():
            return candidate
    return APP_DIR


def get_downloads_dir(settings: dict = None) -> Path:
    """Возвращает выбранную пользователем папку выгрузок или системные «Загрузки»."""
    custom = str((settings or {}).get("downloads_dir") or "").strip()
    if custom:
        p = Path(custom)
        if p.exists() and p.is_dir():
            return p
    return get_system_downloads_dir()


def get_reports_dir(settings: dict = None) -> Path:
    """Возвращает выбранную пользователем папку отчётов или папку «Отчеты» активного филиала."""
    return ka.get_effective_reports_dir(settings=settings, default_dir=ka.REPORTS_DIR)


def open_file_in_os(filepath: str) -> None:
    """Открывает готовый Excel-файл или папку в системе."""
    try:
        if sys.platform.startswith("win"):
            os.startfile(filepath)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", filepath])
        else:
            subprocess.Popen(["xdg-open", filepath])
    except Exception as e:
        messagebox.showwarning(
            "Не удалось открыть автоматически",
            f"Путь:\n{filepath}\n\nОткройте вручную.\n({e})",
        )


def open_url_in_browser(url: str) -> None:
    """Открывает ссылку в браузере по умолчанию."""
    try:
        webbrowser.open_new_tab(url)
    except Exception as e:
        messagebox.showwarning(
            "Не удалось открыть ссылку",
            f"Откройте ссылку вручную в браузере:\n{url}\n\n({e})",
        )


def compute_preview_row(
    master_obj: dict,
    period_name: str,
    completed_val_str: str,
    new_clients_val_str: str,
    prices: dict,
    retention_map: dict,
    kpd_threshold: float = None,
    kpd_good_threshold: float = None,
    retention_threshold_pct: float = None,
    retention_good_threshold_pct: float = None,
    prev_metrics: dict = None,
    services: list = None,
) -> dict:
    sname = master_obj["short_name"]
    comp = int(completed_val_str) if completed_val_str.isdigit() else 0
    new_cl = int(new_clients_val_str) if new_clients_val_str.isdigit() else 0

    met = ka._calc_master_metrics(master_obj, period_name, comp, prices, new_clients_cnt=new_cl, services=services)

    k_min = ka.KPD_MIN_THRESHOLD if kpd_threshold is None else float(kpd_threshold)
    k_good = ka.KPD_GOOD_THRESHOLD if kpd_good_threshold is None else float(kpd_good_threshold)
    r_min = (ka.RETENTION_MIN_THRESHOLD_PCT if retention_threshold_pct is None else float(retention_threshold_pct)) / 100.0
    r_good = (ka.RETENTION_GOOD_THRESHOLD_PCT if retention_good_threshold_pct is None else float(retention_good_threshold_pct)) / 100.0

    norm_s = ka._norm_key(sname)
    ret_pct = retention_map.get(norm_s)
    prev = (prev_metrics or {}).get(norm_s) or {}

    if comp <= 0:
        kpd_text = "—"
        kpd_state = "empty"
    else:
        kv = met["kpd"]
        dk = (kv - prev["kpd"]) if isinstance(prev.get("kpd"), (int, float)) else None
        kpd_text = f"{kv:.2f} ({'+' if dk >= 0 else ''}{dk:.2f})" if dk is not None else f"{kv:.2f}"
        kpd_state = "bad" if kv < k_min else ("good" if kv >= k_good else "ok")

    if ret_pct is None:
        ret_text = "—"
        ret_state = "empty"
    else:
        dr = (ret_pct - prev["retention_pct"]) if isinstance(prev.get("retention_pct"), (int, float)) else None
        if dr is not None:
            dp = int(round(dr * 100))
            ret_text = f"{ret_pct * 100:.0f}% ({'+' if dp >= 0 else ''}{dp}%)"
        else:
            ret_text = f"{ret_pct * 100:.0f}%"
        ret_state = "bad" if ret_pct < r_min else ("good" if ret_pct >= r_good else "ok")

    return {
        "dopy_sum": met["dopy_sum"],
        "dopy_text": f"{met['dopy_sum']:,.0f} ₽".replace(",", " "),
        "kpd": met["kpd"],
        "kpd_text": kpd_text,
        "kpd_state": kpd_state,
        "ret_pct": ret_pct,
        "ret_text": ret_text,
        "ret_state": ret_state,
    }



def format_file_freshness(filepath: str) -> tuple:
    """
    Возвращает (текст_бейджа, состояние) по дате изменения .xls файла:
      - 'fresh'  — сегодня
      - 'recent' — 1–2 дня назад
      - 'stale'  — 3 и более дней назад
      - 'empty'  — файл не выбран или не найден
    """
    fp = str(filepath or "").strip()
    if not fp or not os.path.isfile(fp):
        return "", "empty"
    try:
        mtime = datetime.datetime.fromtimestamp(os.path.getmtime(fp))
    except OSError:
        return "", "empty"
    today = datetime.date.today()
    delta_days = (today - mtime.date()).days
    if delta_days <= 0:
        return f"✓ сегодня {mtime.strftime('%H:%M')}", "fresh"
    if delta_days == 1:
        return f"• вчера {mtime.strftime('%H:%M')}", "recent"
    if delta_days == 2:
        return f"• 2 дн. назад ({mtime.strftime('%d.%m')})", "recent"
    return f"⚠ {delta_days} дн. назад ({mtime.strftime('%d.%m')})", "stale"



def _parse_grid_pad(pad_val) -> int:
    """Возвращает суммарный отступ padx/pady из grid_info() (учитывает int, tuple и строку)."""
    if not pad_val:
        return 0
    if isinstance(pad_val, (int, float)):
        return int(pad_val) * 2
    if isinstance(pad_val, (tuple, list)):
        if len(pad_val) >= 2:
            return int(float(pad_val[0])) + int(float(pad_val[1]))
        return int(float(pad_val[0])) * 2 if pad_val else 0
    parts = str(pad_val).strip().split()
    if len(parts) >= 2:
        try:
            return int(float(parts[0])) + int(float(parts[1]))
        except ValueError:
            return 0
    if len(parts) == 1:
        try:
            return int(float(parts[0])) * 2
        except ValueError:
            return 0
    return 0


def sync_table_header_and_rows(
    header_frame: tk.Frame,
    row_frames: list,
    col_specs: list,
    spacer_frame: tk.Frame = None,
    vsb_widget=None,
) -> None:
    """
    Синхронизирует ширину фиксированных столбцов (weight=0) в синей шапке таблицы
    и во всех строках ниже по фактическому максимуму ширины виджетов (с учётом sv-ttk и DPI),
    чтобы подписи на шапке стояли строго над своими столбцами.
    """
    try:
        if not header_frame or not header_frame.winfo_exists():
            return
    except Exception:
        return

    n_cols = len(col_specs)
    alive_rows = []
    for rf in (row_frames or []):
        try:
            if rf is not None and rf.winfo_exists():
                alive_rows.append(rf)
        except Exception:
            continue

    eff_widths = [int(spec[1]) for spec in col_specs]

    for c_idx, (_title, min_px, weight, _anchor) in enumerate(col_specs):
        if weight > 0:
            eff_widths[c_idx] = int(min_px)
            continue
        max_w = int(min_px)
        try:
            for w in header_frame.grid_slaves(row=0, column=c_idx):
                gi = w.grid_info()
                max_w = max(max_w, int(w.winfo_reqwidth()) + _parse_grid_pad(gi.get("padx", 0)))
        except Exception:
            pass
        for rf in alive_rows:
            try:
                for w in rf.grid_slaves(row=0, column=c_idx):
                    gi = w.grid_info()
                    max_w = max(max_w, int(w.winfo_reqwidth()) + _parse_grid_pad(gi.get("padx", 0)))
            except Exception:
                pass
        eff_widths[c_idx] = max_w

    for c_idx, (_title, _min_px, weight, _anchor) in enumerate(col_specs):
        try:
            header_frame.columnconfigure(c_idx, minsize=eff_widths[c_idx], weight=weight)
        except Exception:
            pass
        for rf in alive_rows:
            try:
                rf.columnconfigure(c_idx, minsize=eff_widths[c_idx], weight=weight)
            except Exception:
                pass

    if spacer_frame is not None and vsb_widget is not None:
        try:
            sb_w = int(vsb_widget.winfo_width())
            if sb_w <= 1:
                sb_w = int(vsb_widget.winfo_reqwidth())
            if sb_w > 0:
                spacer_frame.configure(width=sb_w)
                header_frame.columnconfigure(n_cols, minsize=sb_w, weight=0)
        except Exception:
            pass

class SidebarPageHost(tk.Frame):
    """
    Современное боковое меню + контейнер страниц.
    Поддерживает совместимый интерфейс .select(), .index(), .tab(), .bind('<<NotebookTabChanged>>'),
    чтобы все проверки несохранённых данных и блокировка PIN-кодом работали прозрачно.
    """

    def __init__(self, parent, palette_getter, version_text: str = ""):
        super().__init__(parent)
        self._get_pal = palette_getter
        self._pages = []
        self._items = []
        self._selected_idx = 0
        self._change_callbacks = []
        self._locked_badges = {}
        self._dpi_scale = get_widget_dpi_scale(self)
        self._ico_col_w = max(24, int(round(26 * self._dpi_scale)))

        p = self._get_pal()
        self.configure(bg=p["bg"])

        self.sidebar = tk.Frame(self, width=206, bg=p["sidebar_bg"])
        self.sidebar.pack(side="left", fill="y")
        self.sidebar.pack_propagate(False)

        self.divider = tk.Frame(self, width=1, bg=p["sidebar_border"])
        self.divider.pack(side="left", fill="y")

        self.content_area = tk.Frame(self, bg=p["bg"])
        self.content_area.pack(side="left", fill="both", expand=True)

        self.top_nav = tk.Frame(self.sidebar, bg=p["sidebar_bg"])
        self.top_nav.pack(side="top", fill="x", padx=8, pady=(10, 6))

        self.bottom_nav = tk.Frame(self.sidebar, bg=p["sidebar_bg"])
        self.bottom_nav.pack(side="bottom", fill="x", padx=8, pady=(6, 8))

        self.bottom_sep = tk.Frame(self.bottom_nav, height=1, bg=p["sidebar_border"])
        self.bottom_sep.pack(side="top", fill="x", pady=(0, 8))

        self.lbl_ver_small = tk.Label(
            self.bottom_nav,
            text=version_text,
            bg=p["sidebar_bg"],
            fg=p["sidebar_muted"],
            font=("Segoe UI", 8),
            anchor="w",
            padx=10,
            pady=2,
        )
        self.lbl_ver_small.pack(side="bottom", fill="x", pady=(6, 0))

    def add(self, frame, text: str = "", icon: str = "", bottom: bool = False,
            icon_key: str = None, icon_image=None):
        idx = len(self._pages)
        self._pages.append(frame)
        parent_box = self.bottom_nav if bottom else self.top_nav
        p = self._get_pal()

        btn_wrap = tk.Frame(parent_box, bg=p["sidebar_bg"], cursor="hand2")
        btn_wrap.pack(side="top", fill="x", pady=2)

        accent = tk.Frame(btn_wrap, width=4, bg=p["sidebar_bg"])
        accent.pack(side="left", fill="y")

        inner = tk.Frame(btn_wrap, bg=p["sidebar_bg"])
        inner.pack(side="left", fill="both", expand=True)

        clean_txt = str(text or "").strip()
        if icon_image is not None:
            lbl_ico = tk.Label(
                inner,
                image=icon_image,
                width=self._ico_col_w,
                bg=p["sidebar_bg"],
                anchor="center",
                padx=0,
                pady=6 if not bottom else 4,
            )
            lbl_ico.pack(side="left", padx=(6, 4))
        else:
            lbl_ico = tk.Label(
                inner,
                text=icon,
                width=2,
                bg=p["sidebar_bg"],
                fg=p["sidebar_fg"],
                font=("Segoe UI", 11),
                anchor="center",
                padx=4,
                pady=7 if not bottom else 5,
            )
            lbl_ico.pack(side="left")

        lbl_txt = tk.Label(
            inner,
            text=clean_txt,
            bg=p["sidebar_bg"],
            fg=p["sidebar_fg"],
            font=("Segoe UI", 10 if not bottom else 9),
            anchor="w",
            padx=2,
            pady=7 if not bottom else 5,
        )
        lbl_txt.pack(side="left", fill="x", expand=True)

        lbl_badge = tk.Label(
            inner,
            text="",
            bg=p["sidebar_bg"],
            fg=p["sidebar_accent"],
            font=("Segoe UI", 9, "bold"),
            anchor="e",
            padx=6,
        )
        lbl_badge.pack(side="right")

        item = {
            "idx": idx,
            "base_text": clean_txt,
            "icon": icon,
            "icon_key": icon_key,
            "icon_image": icon_image,
            "bottom": bottom,
            "dirty": False,
            "hover": False,
            "wrap": btn_wrap,
            "accent": accent,
            "inner": inner,
            "lbl_ico": lbl_ico,
            "lbl_txt": lbl_txt,
            "lbl_badge": lbl_badge,
        }
        self._items.append(item)

        def _on_click(_e=None, i=idx):
            self.select(i)

        def _on_enter(_e=None, it=item):
            it["hover"] = True
            self._paint_item(it)

        def _on_leave(_e=None, it=item):
            it["hover"] = False
            self._paint_item(it)

        for w in (btn_wrap, accent, inner, lbl_ico, lbl_txt, lbl_badge):
            w.bind("<Button-1>", _on_click)
            w.bind("<Enter>", _on_enter)
            w.bind("<Leave>", _on_leave)

        if idx == 0:
            frame.pack(in_=self.content_area, fill="both", expand=True)
            self._selected_idx = 0
        self._paint_item(item)

    def _paint_item(self, it: dict):
        p = self._get_pal()
        is_sel = (it["idx"] == self._selected_idx)
        is_bottom = it["bottom"]
        if is_sel:
            bg = p["sidebar_active_bg"]
            fg = p["sidebar_active_fg"]
            acc = p["sidebar_accent"]
            fnt = ("Segoe UI", 10 if not is_bottom else 9, "bold")
        elif it["hover"]:
            bg = p["sidebar_hover_bg"]
            fg = p["sidebar_active_fg"]
            acc = p["sidebar_hover_bg"]
            fnt = ("Segoe UI", 10 if not is_bottom else 9)
        else:
            bg = p["sidebar_bg"]
            fg = p["sidebar_muted"] if is_bottom else p["sidebar_fg"]
            acc = p["sidebar_bg"]
            fnt = ("Segoe UI", 10 if not is_bottom else 9)

        it["wrap"].configure(bg=bg)
        it["inner"].configure(bg=bg)
        it["accent"].configure(bg=acc)
        it["lbl_ico"].configure(bg=bg, fg=fg)
        it["lbl_txt"].configure(bg=bg, fg=fg, font=fnt)

        badge_parts = []
        if self._locked_badges.get(it["idx"]):
            badge_parts.append("🔒")
        if it["dirty"]:
            badge_parts.append("●")
        it["lbl_badge"].configure(
            text=" ".join(badge_parts),
            bg=bg,
            fg="#F59E0B" if it["dirty"] else p["sidebar_muted"],
        )

    def apply_theme(self):
        p = self._get_pal()
        self.configure(bg=p["bg"])
        self.sidebar.configure(bg=p["sidebar_bg"])
        self.divider.configure(bg=p["sidebar_border"])
        self.content_area.configure(bg=p["bg"])
        self.top_nav.configure(bg=p["sidebar_bg"])
        self.bottom_nav.configure(bg=p["sidebar_bg"])
        self.bottom_sep.configure(bg=p["sidebar_border"])
        self.lbl_ver_small.configure(bg=p["sidebar_bg"], fg=p["sidebar_muted"])
        for it in self._items:
            self._paint_item(it)

    def set_item_icon(self, icon_key: str, icon_image):
        """Горячая подмена иконки вкладки на цветной PNG (с сохранением ссылки от GC)."""
        if icon_image is None:
            return
        for it in self._items:
            if it.get("icon_key") == icon_key:
                it["icon_image"] = icon_image
                it["lbl_ico"].configure(
                    image=icon_image,
                    text="",
                    width=self._ico_col_w,
                    padx=0,
                    pady=6 if not it["bottom"] else 4,
                )
                it["lbl_ico"].pack_configure(padx=(6, 4))
                self._paint_item(it)
                break

    def set_locked_badge(self, idx: int, is_locked: bool):
        self._locked_badges[int(idx)] = bool(is_locked)
        if 0 <= int(idx) < len(self._items):
            self._paint_item(self._items[int(idx)])

    def bind(self, sequence=None, func=None, add=None):
        if sequence == "<<NotebookTabChanged>>" and callable(func):
            self._change_callbacks.append(func)
            return None
        return super().bind(sequence, func, add)

    def index(self, tab_id):
        if isinstance(tab_id, int):
            return tab_id
        for i, pg in enumerate(self._pages):
            if pg == tab_id:
                return i
        return self._selected_idx

    def tab(self, tab_id, text=None, **_kw):
        idx = self.index(tab_id)
        if 0 <= idx < len(self._items) and text is not None:
            raw = str(text).strip()
            is_dirty = raw.endswith("*")
            clean = raw[:-1].strip() if is_dirty else raw
            it = self._items[idx]
            it["dirty"] = is_dirty
            if clean:
                it["base_text"] = clean
                it["lbl_txt"].configure(text=clean)
            self._paint_item(it)

    def select(self, tab_id=None):
        if tab_id is None:
            return self._selected_idx
        new_idx = self.index(tab_id)
        if not (0 <= new_idx < len(self._pages)):
            return self._selected_idx
        if new_idx == self._selected_idx:
            return self._selected_idx

        old_idx = self._selected_idx
        self._pages[old_idx].pack_forget()
        self._pages[new_idx].pack(in_=self.content_area, side="top", fill="both", expand=True)
        self._selected_idx = new_idx
        self._paint_item(self._items[old_idx])
        self._paint_item(self._items[new_idx])

        for cb in list(self._change_callbacks):
            try:
                cb(None)
            except Exception:
                pass
        return self._selected_idx


class ScrollableFrame(ttk.Frame):
    """Прокручиваемый контейнер для списков мастеров, услуг и настроек (поддерживает вложенную прокрутку)."""

    _wheel_bound_roots = set()

    def __init__(self, parent, height=260, *args, **kwargs):
        super().__init__(parent, *args, **kwargs)
        self.canvas = tk.Canvas(self, borderwidth=0, highlightthickness=0, height=height, bg="#FFFFFF")
        self.vsb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.inner = ttk.Frame(self.canvas)

        self.inner_id = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.canvas.configure(yscrollcommand=self.vsb.set)

        self.canvas.pack(side="left", fill="both", expand=True)
        self.vsb.pack(side="right", fill="y")

        self.inner.bind("<Configure>", self._on_frame_configure)
        self.canvas.bind("<Configure>", self._on_canvas_configure)
        self._ensure_global_mousewheel()

    def _ensure_global_mousewheel(self):
        try:
            root = self.winfo_toplevel().nametowidget(".")
        except Exception:
            root = self
        key = id(root)
        if key in ScrollableFrame._wheel_bound_roots:
            return
        ScrollableFrame._wheel_bound_roots.add(key)
        for seq in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            try:
                root.bind_all(seq, ScrollableFrame._global_mousewheel_dispatch, add="+")
            except Exception:
                pass

    @staticmethod
    def _event_scroll_delta(event) -> int:
        if getattr(event, "num", None) == 4:
            return -1
        if getattr(event, "num", None) == 5:
            return 1
        d = getattr(event, "delta", 0) or 0
        if not d:
            return 0
        if sys.platform.startswith("win"):
            steps = int(-1 * (d / 120))
            if steps == 0:
                steps = -1 if d > 0 else 1
            return steps
        if sys.platform == "darwin":
            return int(-1 * d)
        return -1 if d > 0 else 1

    @staticmethod
    def _global_mousewheel_dispatch(event):
        delta = ScrollableFrame._event_scroll_delta(event)
        if delta == 0:
            return None

        w = None
        try:
            w = event.widget.winfo_containing(event.x_root, event.y_root)
        except Exception:
            w = None
        if w is None:
            w = getattr(event, "widget", None)
        if isinstance(w, str):
            try:
                w = event.widget.nametowidget(w)
            except Exception:
                return None

        cur = w
        while cur is not None:
            try:
                cls = cur.winfo_class()
            except Exception:
                break
            # Не мешаем прокрутке открытого выпадающего списка Combobox (popdown Listbox)
            if cls == "Listbox" and "popdown" in str(cur).lower():
                return None
            # Если курсор над Text / Listbox / Treeview, который сам умеет прокручиваться — уступаем ему
            if cls in ("Text", "Listbox", "Treeview"):
                try:
                    first, last = cur.yview()
                    if (last - first) < 0.999 and ((delta < 0 and first > 0.001) or (delta > 0 and last < 0.999)):
                        return None
                except Exception:
                    return None
            if isinstance(cur, ScrollableFrame):
                try:
                    if cur.canvas.winfo_exists():
                        first, last = cur.canvas.yview()
                        if (last - first) < 0.999 and ((delta < 0 and first > 0.001) or (delta > 0 and last < 0.999)):
                            cur.canvas.yview_scroll(delta, "units")
                            return "break"
                except tk.TclError:
                    pass
            # Не передаём прокрутку из всплывающего окна (Toplevel) в родительское окно
            if isinstance(cur, (tk.Toplevel, tk.Tk)):
                break
            cur = getattr(cur, "master", None)
        return None

    def _on_frame_configure(self, _event=None):
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def _on_canvas_configure(self, event):
        self.canvas.itemconfig(self.inner_id, width=event.width)

    def set_bg(self, color: str):
        try:
            self.canvas.configure(bg=color)
        except Exception:
            pass


class SetupWizardDialog(tk.Toplevel):
    """
    Пошаговый гид первоначальной настройки программы (4 шага):
      Шаг 1: Профиль заведения и способ старта (новый салон из .xls / шаблон / бэкап)
      Шаг 2: Услуги и правила расчёта КПД (категории, В КПД, коэффициенты, допы, цены)
      Шаг 3: Пороги KPI (красный/зелёный), папки по умолчанию и скрытые сотрудники
      Шаг 4: Итоговая проверка настроек и краткая шпаргалка
    """

    STEP_TITLES = [
        ("Шаг 1 из 4 — Добро пожаловать и профиль заведения", "Укажите название салона и выберите, откуда взять список услуг"),
        ("Шаг 2 из 4 — Услуги и коэффициенты КПД", "Настройте, какие услуги учитывать в КПД, их множители, допы и цены"),
        ("Шаг 3 из 4 — Пороги KPI и папки", "Задайте красные и зелёные пороги, папки по умолчанию и исключения"),
        ("Шаг 4 из 4 — Всё готово к работе!", "Проверьте настройки и сохраните — при следующих запусках гид не появится"),
    ]

    WIZARD_SVC_COLS = [
        ("Категория", 112, 0, "center"),
        ("Название услуги (как в YCLIENTS)", 240, 1, "w"),
        ("В КПД", 54, 0, "center"),
        ("Коэфф.", 64, 0, "center"),
        ("Допов", 64, 0, "center"),
        ("Цена ₽", 78, 0, "center"),
        ("Удал.", 44, 0, "center"),
    ]

    def __init__(self, parent: "KPDApplication", is_first_run: bool = True):
        super().__init__(parent)
        self.app = parent
        self.is_first_run = is_first_run
        self.current_step = 0
        self.completed = False
        self.imported_xls_path = ""
        self.discovered_staff_names = []

        # Рабочие копии данных (сохраняются только при нажатии «Завершить и сохранить»)
        self.work_services = [dict(s) for s in parent.services]
        self.work_settings = dict(parent.settings)
        self.svc_rows_ui = []

        # Переменные интерфейса гида
        self.salon_name_var = tk.StringVar(value=self.work_settings.get("salon_name", ""))
        self.start_mode_var = tk.StringVar(value="keep")
        self.xls_pick_var = tk.StringVar(value=parent.dyn_filepath.get().strip())

        self.new_cat_var = tk.StringVar(value="Доп. услуга")
        self.new_name_var = tk.StringVar()
        self.new_inc_var = tk.BooleanVar(value=True)
        self.new_w_var = tk.StringVar(value="1")
        self.new_d_var = tk.StringVar(value="1")
        self.new_p_var = tk.StringVar(value="0")

        self.kmin_var = tk.StringVar(value=f"{float(self.work_settings.get('kpd_min_threshold', ka.KPD_MIN_THRESHOLD)):.2f}")
        self.kgood_var = tk.StringVar(value=f"{float(self.work_settings.get('kpd_good_threshold', ka.KPD_GOOD_THRESHOLD)):.2f}")
        self.rmin_var = tk.StringVar(value=ka._format_threshold_pct(self.work_settings.get("retention_min_threshold_pct", ka.RETENTION_MIN_THRESHOLD_PCT)))
        self.rgood_var = tk.StringVar(value=ka._format_threshold_pct(self.work_settings.get("retention_good_threshold_pct", ka.RETENTION_GOOD_THRESHOLD_PCT)))
        self.dl_var = tk.StringVar(value=self.work_settings.get("downloads_dir", ""))
        self.rep_var = tk.StringVar(value=self.work_settings.get("reports_dir", ""))
        self.open_var = tk.BooleanVar(value=bool(self.work_settings.get("open_after_save", True)))
        self.excl_str_var = tk.StringVar(value=", ".join(self.work_settings.get("excluded_staff") or []))

        apply_window_icon(self)
        self.title(f"Первоначальная настройка — {APP_NAME} v {APP_VERSION}")
        self.configure(bg="#F5F7FA")
        self.transient(parent)
        self.grab_set()
        self.protocol("WM_DELETE_WINDOW", self._on_skip_or_close)

        self._build_shell()
        self._center_dialog()
        self._show_step(0)

    def _center_dialog(self):
        self.update_idletasks()
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        w = min(880, max(sw - 80, 740))
        h = min(650, max(sh - 100, 540))
        self.minsize(740, 540)
        x = max((sw - w) // 2, 0)
        y = max((sh - h) // 2 - 20, 0)
        self.geometry(f"{w}x{h}+{x}+{y}")

    def _build_shell(self):
        # Верхний баннер шага
        top_bar = tk.Frame(self, bg="#1E3A5F", padx=18, pady=12)
        top_bar.pack(side="top", fill="x")

        self.lbl_step_title = tk.Label(
            top_bar, text="", bg="#1E3A5F", fg="#FFFFFF",
            font=("Segoe UI", 12, "bold"), anchor="w",
        )
        self.lbl_step_title.pack(fill="x")
        self.lbl_step_sub = tk.Label(
            top_bar, text="", bg="#1E3A5F", fg="#CBD5E1",
            font=("Segoe UI", 9), anchor="w",
        )
        self.lbl_step_sub.pack(fill="x", pady=(2, 0))

        # Полоса прогресса (4 сегмента)
        prog_bar = tk.Frame(self, bg="#E2E8F0", height=5)
        prog_bar.pack(side="top", fill="x")
        self.prog_segments = []
        for i in range(4):
            prog_bar.columnconfigure(i, weight=1)
            seg = tk.Frame(prog_bar, bg="#CBD5E1", height=5)
            seg.grid(row=0, column=i, sticky="ew", padx=(0 if i == 0 else 2, 0))
            self.prog_segments.append(seg)

        # Нижняя панель навигации (упаковывается ДО основного контента!)
        nav = tk.Frame(self, bg="#E6ECF5", padx=16, pady=10)
        nav.pack(side="bottom", fill="x")

        self.btn_skip = ttk.Button(
            nav,
            text="Пропустить гид" if self.is_first_run else "Отмена",
            command=self._on_skip_or_close,
        )
        self.btn_skip.pack(side="left")

        self.btn_next = ttk.Button(nav, text="Далее →", style="Accent.TButton", command=self._on_next)
        self.btn_next.pack(side="right")

        self.btn_back = ttk.Button(nav, text="← Назад", command=self._on_back)
        self.btn_back.pack(side="right", padx=(0, 8))

        # Контейнер текущего шага
        self.body = ttk.Frame(self, padding=(18, 14))
        self.body.pack(side="top", fill="both", expand=True)

    def _clear_body(self):
        for w in self.body.winfo_children():
            w.destroy()
        self.svc_rows_ui.clear()

    def _show_step(self, step_idx: int):
        self.current_step = step_idx
        title, sub = self.STEP_TITLES[step_idx]
        self.lbl_step_title.config(text=title)
        self.lbl_step_sub.config(text=sub)

        for i, seg in enumerate(self.prog_segments):
            seg.config(bg="#2F5597" if i <= step_idx else "#CBD5E1")

        self.btn_back.config(state="normal" if step_idx > 0 else "disabled")
        if step_idx == 3:
            chk_img = self.app._get_ui_icon("check", base_px=16)
            if chk_img is not None:
                self.btn_next.config(text=" Завершить и сохранить", image=chk_img, compound="left")
            else:
                self.btn_next.config(text="✓ Завершить и сохранить", image="", compound="none")
        else:
            self.btn_next.config(text="Далее →", image="", compound="none")

        self._clear_body()
        if step_idx == 0:
            self._render_step1()
        elif step_idx == 1:
            self._render_step2()
        elif step_idx == 2:
            self._render_step3()
        else:
            self._render_step4()

    # ---------- ШАГ 1: ПРИВЕТСТВИЕ И ПРОФИЛЬ ЗАВЕДЕНИЯ ----------
    def _render_step1(self):
        welcome = tk.Frame(self.body, bg="#EBF3FE", highlightbackground="#BFD7FA", highlightthickness=1)
        welcome.pack(fill="x", pady=(0, 12))
        tk.Label(
            welcome,
            text=(
                "Добро пожаловать! Этот гид поможет за 1–2 минуты настроить программу под ваше заведение:\n"
                "подключить список ваших услуг из YCLIENTS, задать коэффициенты КПД, цены допов и целевые пороги.\n"
                "После завершения настройки сохранятся, и при следующих запусках программа сразу откроется в рабочем режиме."
            ),
            bg="#EBF3FE", fg="#1E3A5F", font=("Segoe UI", 9),
            justify="left", anchor="w", padx=12, pady=8,
        ).pack(fill="x")

        # Название заведения
        prof_box = ttk.LabelFrame(self.body, text="1. Название вашего заведения (опционально)", padding=(12, 8))
        prof_box.pack(fill="x", pady=(0, 12))
        prof_box.columnconfigure(1, weight=1)
        ttk.Label(prof_box, text="Название:").grid(row=0, column=0, sticky="w", padx=(0, 10))
        ttk.Entry(prof_box, textvariable=self.salon_name_var).grid(row=0, column=1, sticky="ew")
        ttk.Label(
            prof_box,
            text="Например: «Барбершоп TopGun» или «Салон Красоты». Отобразится в шапке программы и в сводке для чата.",
            style="Muted.TLabel",
        ).grid(row=1, column=1, sticky="w", pady=(4, 0))

        # Выбор стартового набора услуг
        mode_box = ttk.LabelFrame(self.body, text="2. Как заполнить список услуг на следующем шаге?", padding=(12, 8))
        mode_box.pack(fill="x", pady=(0, 12))

        ttk.Radiobutton(
            mode_box,
            text="Использовать текущий / готовый шаблон услуг (можно отредактировать на Шаге 2)",
            variable=self.start_mode_var,
            value="keep",
        ).pack(anchor="w", pady=3)

        ttk.Radiobutton(
            mode_box,
            text="Новое заведение — очистить шаблон и загрузить услуги из моей выгрузки YCLIENTS (.xls)",
            variable=self.start_mode_var,
            value="from_xls",
        ).pack(anchor="w", pady=3)

        xls_row = ttk.Frame(mode_box, padding=(22, 4, 0, 4))
        xls_row.pack(fill="x")
        ttk.Entry(xls_row, textvariable=self.xls_pick_var, state="readonly").pack(side="left", fill="x", expand=True, padx=(0, 8))
        ttk.Button(xls_row, text="Выбрать выгрузку (.xls)...", command=self._wizard_pick_xls_step1).pack(side="right")

        ttk.Label(
            mode_box,
            text="   Где взять выгрузку: YCLIENTS → Аналитика → Отчёты → По сотрудникам в динамике → Выгрузить в Excel",
            style="Muted.TLabel",
        ).pack(anchor="w", pady=(0, 4))

        # Быстрое восстановление из бэкапа
        bkp_box = ttk.LabelFrame(self.body, text="Уже настраивали программу на другом компьютере?", padding=(12, 8))
        bkp_box.pack(fill="x")
        ttk.Label(
            bkp_box,
            text="Вы можете сразу восстановить все услуги, цены, пороги и историю из архива бэкапа (.zip).",
            style="Muted.TLabel",
        ).pack(side="left")
        ttk.Button(bkp_box, text="Восстановить из бэкапа (.zip)...", command=self._wizard_restore_backup).pack(side="right")

    def _wizard_pick_xls_step1(self):
        path = filedialog.askopenfilename(
            parent=self,
            title="Выберите выгрузку YCLIENTS «Динамика по сотрудникам» (.xls)",
            initialdir=str(get_downloads_dir(self.work_settings)),
            filetypes=[("Файлы Excel 97-2003 (*.xls)", "*.xls"), ("Все файлы", "*.*")],
        )
        if path:
            self.xls_pick_var.set(path)
            self.start_mode_var.set("from_xls")

    def _wizard_restore_backup(self):
        zip_path = filedialog.askopenfilename(
            parent=self,
            title="Выберите архив резервной копии (.zip)",
            initialdir=str(APP_DIR),
            filetypes=[("Архив ZIP (*.zip)", "*.zip")],
        )
        if not zip_path:
            return
        try:
            restored = ka.restore_backup_zip(
                zip_path=zip_path,
                app_dir=self.app.current_branch_dir,
                reports_dir=get_reports_dir(self.work_settings),
            )
            if not restored:
                messagebox.showwarning("Архив пуст", "В выбранном архиве не найдено файлов резервной копии.", parent=self)
                return
        except Exception as e:
            messagebox.showerror("Ошибка восстановления", f"Не удалось восстановить бэкап:\n{e}", parent=self)
            return

        # Перезагружаем состояние родительского окна и помечаем первый запуск пройденным
        self.app.prices = ka.load_prices()
        self.app.services = ka.load_services(fallback_prices=self.app.prices)
        self.app.prices = ka.services_to_prices_dict(self.app.services)
        self.app.settings = ka.load_settings()
        self.app.telegram_contacts = ka.load_telegram_contacts(settings=self.app.settings)
        self.app.settings["first_run_completed"] = True
        ka.save_settings(self.app.settings)
        self.app.new_clients_store = ka.load_new_clients_store()
        self.app.completed_store = ka.load_completed_records_store()
        self.app.skipped_masters_store = ka.load_skipped_masters_store()
        self.app.history_store = ka.load_history_store()
        self.app._apply_post_wizard_refresh()
        self.completed = True
        messagebox.showinfo("Готово", f"Бэкап восстановлен ({len(restored)} файлов). Программа готова к работе!", parent=self)
        self.destroy()

    # ---------- ШАГ 2: УСЛУГИ И ПРАВИЛА КПД ----------
    def _render_step2(self):
        hint = tk.Frame(self.body, bg="#EBF3FE", highlightbackground="#BFD7FA", highlightthickness=1)
        hint.pack(fill="x", pady=(0, 8))
        tk.Label(
            hint,
            text=(
                "• Галочка «В КПД» — учитывать ли услугу при расчёте КПД (снимите, если не нужно).\n"
                "• «Коэфф.» — вес услуги (обычная = 1, комплекс из 2 услуг = 2, премиум-комплекс = 4 или 5).\n"
                "• «Допов» и «Цена ₽» — сколько допов и какая сумма начисляется за услугу (для обычной стрижки: 0 и 0)."
            ),
            bg="#EBF3FE", fg="#1E3A5F", font=("Segoe UI", 8),
            justify="left", anchor="w", padx=10, pady=5,
        ).pack(fill="x")

        # Панель добавления + импорта
        add_bar = ttk.Frame(self.body)
        add_bar.pack(fill="x", pady=(0, 6))
        add_bar.columnconfigure(1, weight=1)

        cat_vals = [ka.CATEGORY_LABELS[c] for c in ka.SERVICE_CATEGORIES]
        ttk.Combobox(add_bar, textvariable=self.new_cat_var, values=cat_vals, state="readonly", width=11).grid(row=0, column=0, padx=(0, 4))
        e_n = ttk.Entry(add_bar, textvariable=self.new_name_var)
        e_n.grid(row=0, column=1, sticky="ew", padx=4)
        ttk.Checkbutton(add_bar, text="В КПД", variable=self.new_inc_var).grid(row=0, column=2, padx=4)
        ttk.Label(add_bar, text="×").grid(row=0, column=3)
        ttk.Entry(add_bar, textvariable=self.new_w_var, width=4, justify="center").grid(row=0, column=4, padx=(2, 4))
        ttk.Label(add_bar, text="Доп:").grid(row=0, column=5)
        ttk.Entry(add_bar, textvariable=self.new_d_var, width=4, justify="center").grid(row=0, column=6, padx=(2, 4))
        ttk.Label(add_bar, text="₽:").grid(row=0, column=7)
        ttk.Entry(add_bar, textvariable=self.new_p_var, width=7, justify="right").grid(row=0, column=8, padx=(2, 6))
        ttk.Button(add_bar, text="+ Добавить", command=self._wizard_add_service).grid(row=0, column=9)
        e_n.bind("<Return>", lambda _e: self._wizard_add_service())

        # Нижняя панель быстрых действий внутри шага 2 (ДО прокрутки)
        act_row = ttk.Frame(self.body)
        act_row.pack(side="bottom", fill="x", pady=(6, 0))
        ttk.Button(act_row, text="Загрузить услуги из .xls...", command=self._wizard_import_xls_step2).pack(side="left", padx=(0, 6))
        ttk.Button(act_row, text="Очистить список", command=self._wizard_clear_services).pack(side="left", padx=(0, 6))
        ttk.Button(act_row, text="Шаблон по умолчанию", command=self._wizard_reset_services_default).pack(side="left")
        self.lbl_svc_count = ttk.Label(act_row, text="", style="Muted.TLabel")
        self.lbl_svc_count.pack(side="right")

        # Шапка таблицы
        hdr = tk.Frame(self.body, bg="#2F5597")
        self.wiz_svc_hdr = hdr
        hdr.pack(side="top", fill="x")
        for idx, (text, min_px, weight, anchor) in enumerate(self.WIZARD_SVC_COLS):
            hdr.columnconfigure(idx, minsize=min_px, weight=weight)
            tk.Label(
                hdr, text=text, bg="#2F5597", fg="#FFFFFF",
                font=("Segoe UI", 9, "bold"), anchor=anchor, padx=6 if idx == 1 else 3, pady=4,
            ).grid(row=0, column=idx, sticky="nsew")
        self.wiz_svc_spacer = tk.Frame(hdr, bg="#2F5597", width=17)
        self.wiz_svc_spacer.grid(row=0, column=len(self.WIZARD_SVC_COLS), sticky="ns")
        hdr.columnconfigure(len(self.WIZARD_SVC_COLS), minsize=17, weight=0)

        self.wiz_svc_scroll = ScrollableFrame(self.body, height=220)
        self.wiz_svc_scroll.pack(side="top", fill="both", expand=True)
        self.wiz_svc_scroll.vsb.bind("<Configure>", lambda _e: self._sync_wizard_svc_columns())
        self.wiz_svc_container = self.wiz_svc_scroll.inner
        self.wiz_svc_container.configure(style="White.TFrame")

        self._render_wizard_services_rows()

    def _sync_wizard_svc_columns(self):
        if hasattr(self, "wiz_svc_hdr") and hasattr(self, "wiz_svc_scroll"):
            sync_table_header_and_rows(
                self.wiz_svc_hdr,
                [it["frame"] for it in self.svc_rows_ui],
                self.WIZARD_SVC_COLS,
                spacer_frame=getattr(self, "wiz_svc_spacer", None),
                vsb_widget=self.wiz_svc_scroll.vsb,
            )

    def _render_wizard_services_rows(self):
        for w in self.wiz_svc_container.winfo_children():
            w.destroy()
        self.svc_rows_ui.clear()

        if hasattr(self, "lbl_svc_count"):
            self.lbl_svc_count.config(text=f"Всего услуг: {len(self.work_services)}")

        if not self.work_services:
            ttk.Label(
                self.wiz_svc_container,
                text="Список пуст. Нажмите «Загрузить услуги из .xls...» или добавьте услуги вручную выше.",
                style="WhiteMuted.TLabel", padding=20,
            ).pack()
            return

        cat_vals = [ka.CATEGORY_LABELS[c] for c in ka.SERVICE_CATEGORIES]
        sec_names = {"main": "Основные услуги", "complex": "Комплексные услуги", "addon": "Дополнительные услуги"}

        for cat in ka.SERVICE_CATEGORIES:
            items = [s for s in self.work_services if s.get("category") == cat]
            if not items:
                continue
            p_w = self.app._pal()
            sec = tk.Frame(self.wiz_svc_container, bg=p_w["section_bg"])
            sec.pack(fill="x", pady=(3 if cat != "main" else 0, 0))
            tk.Label(
                sec, text=f"{sec_names[cat]} ({len(items)})",
                bg=p_w["section_bg"], fg=p_w["section_fg"], font=("Segoe UI", 9, "bold"), anchor="w", padx=8, pady=3,
            ).pack(fill="x")

            for idx, svc in enumerate(items):
                bg = p_w["zebra"] if idx % 2 == 1 else p_w["surface"]
                chk_style = "Zebra.TCheckbutton" if idx % 2 == 1 else "Surface.TCheckbutton"
                rf = tk.Frame(self.wiz_svc_container, bg=bg, pady=2)
                rf.pack(fill="x")
                for ci, (_t, min_px, weight, _a) in enumerate(self.WIZARD_SVC_COLS):
                    rf.columnconfigure(ci, minsize=min_px, weight=weight)

                c_var = tk.StringVar(value=ka.CATEGORY_LABELS.get(svc.get("category", "main"), "Основная"))
                n_var = tk.StringVar(value=svc.get("name", ""))
                i_var = tk.BooleanVar(value=bool(svc.get("include_in_kpd", True)))
                w_var = tk.StringVar(value=str(svc.get("kpi_weight", 1)))
                d_var = tk.StringVar(value=str(svc.get("dopy_count", 0)))
                p_var = tk.StringVar(value=str(svc.get("price", 0)))

                ttk.Combobox(rf, textvariable=c_var, values=cat_vals, state="readonly", width=11).grid(row=0, column=0, padx=(4, 3))
                ttk.Entry(rf, textvariable=n_var).grid(row=0, column=1, sticky="ew", padx=3)
                cw = tk.Frame(rf, bg=bg)
                cw.grid(row=0, column=2)
                ttk.Checkbutton(cw, variable=i_var, style=chk_style, cursor="hand2").pack()
                ttk.Entry(rf, textvariable=w_var, width=5, justify="center").grid(row=0, column=3, padx=3)
                ttk.Entry(rf, textvariable=d_var, width=5, justify="center").grid(row=0, column=4, padx=3)
                ttk.Entry(rf, textvariable=p_var, width=7, justify="right").grid(row=0, column=5, padx=3)

                row_item = {
                    "cat_var": c_var, "name_var": n_var, "inc_var": i_var,
                    "weight_var": w_var, "dopy_var": d_var, "price_var": p_var, "frame": rf,
                }
                ttk.Button(rf, text="×", width=3, command=lambda it=row_item: self._wizard_delete_service(it)).grid(row=0, column=6, padx=3)
                self.svc_rows_ui.append(row_item)
        self.after_idle(self._sync_wizard_svc_columns)

    def _collect_wizard_services(self, silent_empty_ok: bool = True):
        if not self.svc_rows_ui:
            return list(self.work_services) if silent_empty_ok else []
        out = []
        seen = set()
        for it in self.svc_rows_ui:
            nm = " ".join(it["name_var"].get().strip().split())
            if not nm:
                messagebox.showerror("Пустое название", "У одной из услуг не указано название.", parent=self)
                return None
            nk = ka._norm_key(nm)
            if nk in seen:
                messagebox.showerror("Дубликат", f"Услуга «{nm}» указана дважды.", parent=self)
                return None
            seen.add(nk)
            cat_c = ka.LABEL_TO_CATEGORY.get(it["cat_var"].get().strip().lower(), "main")
            vals = []
            for raw_s, fld in ((it["weight_var"].get(), "Коэфф."), (it["dopy_var"].get(), "Допов"), (it["price_var"].get(), "Цена")):
                s = str(raw_s).strip().replace(" ", "").replace(",", ".") or "0"
                try:
                    fv = float(s)
                    if fv < 0:
                        raise ValueError()
                    vals.append(int(fv) if fv.is_integer() else round(fv, 2))
                except ValueError:
                    messagebox.showerror("Некорректное число", f"Проверьте поле «{fld}» для «{nm}».", parent=self)
                    return None
            out.append({
                "name": nm, "category": cat_c, "include_in_kpd": bool(it["inc_var"].get()),
                "kpi_weight": vals[0], "dopy_count": vals[1], "price": vals[2],
            })
        return out

    def _wizard_add_service(self):
        nm = " ".join(self.new_name_var.get().strip().split())
        if not nm:
            messagebox.showwarning("Введите название", "Укажите название услуги.", parent=self)
            return
        cur = self._collect_wizard_services()
        if cur is None:
            return
        if any(ka._norm_key(s["name"]) == ka._norm_key(nm) for s in cur):
            messagebox.showwarning("Дубликат", f"Услуга «{nm}» уже есть в списке.", parent=self)
            return
        cat_c = ka.LABEL_TO_CATEGORY.get(self.new_cat_var.get().strip().lower(), "addon")
        cur.append({
            "name": nm,
            "category": cat_c,
            "include_in_kpd": bool(self.new_inc_var.get()),
            "kpi_weight": ka._clean_num(self.new_w_var.get(), default=1),
            "dopy_count": ka._clean_num(self.new_d_var.get(), default=0),
            "price": ka._clean_num(self.new_p_var.get(), default=0),
        })
        self.work_services = cur
        self.new_name_var.set("")
        self._render_wizard_services_rows()

    def _wizard_delete_service(self, row_item: dict):
        row_item["frame"].destroy()
        self.svc_rows_ui = [r for r in self.svc_rows_ui if r is not row_item]
        cur = self._collect_wizard_services(silent_empty_ok=False)
        if cur is not None:
            self.work_services = cur
            if hasattr(self, "lbl_svc_count"):
                self.lbl_svc_count.config(text=f"Всего услуг: {len(self.work_services)}")

    def _wizard_import_xls_step2(self):
        path = filedialog.askopenfilename(
            parent=self,
            title="Выберите выгрузку YCLIENTS «Динамика по сотрудникам» (.xls)",
            initialdir=str(get_downloads_dir(self.work_settings)),
            filetypes=[("Файлы Excel 97-2003 (*.xls)", "*.xls"), ("Все файлы", "*.*")],
        )
        if not path:
            return
        self._import_xls_into_wizard(path, replace_existing=False, show_msg=True)
        self._render_wizard_services_rows()

    def _import_xls_into_wizard(self, xls_path: str, replace_existing: bool = False, show_msg: bool = False):
        try:
            discovered = ka.discover_services_from_xls(
                xls_path,
                service_aliases=self.work_settings.get("service_aliases"),
                ignored_services=self.work_settings.get("ignored_services"),
            )
            _periods, masters_found = ka.parse_yclients_xls(
                xls_path,
                service_aliases=self.work_settings.get("service_aliases"),
                ignored_services=self.work_settings.get("ignored_services"),
            )
            self.discovered_staff_names = [m["short_name"] for m in masters_found]
            self.imported_xls_path = xls_path
        except Exception as e:
            messagebox.showerror("Ошибка чтения .xls", f"Не удалось прочитать выгрузку:\n{e}", parent=self)
            return False

        if replace_existing:
            self.work_services = list(discovered)
            added_cnt = len(discovered)
        else:
            cur = self._collect_wizard_services() if self.svc_rows_ui else list(self.work_services)
            if cur is None:
                return False
            existing = {ka._norm_key(s["name"]) for s in cur}
            added = [s for s in discovered if ka._norm_key(s["name"]) not in existing]
            cur.extend(added)
            self.work_services = cur
            added_cnt = len(added)

        if show_msg:
            messagebox.showinfo(
                "Услуги загружены",
                f"Из файла «{Path(xls_path).name}» добавлено услуг: {added_cnt}.",
                parent=self,
            )
        return True

    def _wizard_clear_services(self):
        self.work_services = []
        self._render_wizard_services_rows()

    def _wizard_reset_services_default(self):
        self.work_services = ka.make_default_services_catalog()
        self._render_wizard_services_rows()

    # ---------- ШАГ 3: ПОРОГИ KPI, ПАПКИ И ИСКЛЮЧЕНИЯ ----------
    def _render_step3(self):
        sc = ScrollableFrame(self.body, height=340)
        sc.pack(fill="both", expand=True)
        sc.canvas.configure(bg="#F5F7FA")
        content = sc.inner

        # 1. Пороги KPI
        thr_box = ttk.LabelFrame(content, text="1. Пороги подсветки KPI (красная и зелёная зоны)", padding=(12, 8))
        thr_box.pack(fill="x", pady=(0, 10))
        thr_box.columnconfigure(3, weight=1)

        ttk.Label(thr_box, text="Показатель", font=("Segoe UI", 9, "bold")).grid(row=0, column=0, sticky="w", padx=(0, 12), pady=(0, 4))
        tk.Label(thr_box, text="Красный (<)", bg="#FFC7CE", fg="#9C0006", font=("Segoe UI", 9, "bold"), padx=8, pady=2).grid(row=0, column=1, padx=6, pady=(0, 4))
        tk.Label(thr_box, text="Зелёный (≥)", bg="#C6EFCE", fg="#006100", font=("Segoe UI", 9, "bold"), padx=8, pady=2).grid(row=0, column=2, padx=6, pady=(0, 4))
        ttk.Label(thr_box, text="Подсказка", font=("Segoe UI", 9, "bold")).grid(row=0, column=3, sticky="w", padx=(10, 0), pady=(0, 4))

        ttk.Label(thr_box, text="КПД сотрудника:").grid(row=1, column=0, sticky="w", padx=(0, 12), pady=5)
        ttk.Entry(thr_box, textvariable=self.kmin_var, width=9, justify="center").grid(row=1, column=1, padx=6, pady=5)
        ttk.Entry(thr_box, textvariable=self.kgood_var, width=9, justify="center").grid(row=1, column=2, padx=6, pady=5)
        ttk.Label(thr_box, text="Обычно: ниже 1.30 — зона внимания, от 1.50 — отличный результат.", style="Muted.TLabel").grid(row=1, column=3, sticky="w", padx=(10, 0))

        ttk.Label(thr_box, text="Возвращаемость (%):").grid(row=2, column=0, sticky="w", padx=(0, 12), pady=5)
        ttk.Entry(thr_box, textvariable=self.rmin_var, width=9, justify="center").grid(row=2, column=1, padx=6, pady=5)
        ttk.Entry(thr_box, textvariable=self.rgood_var, width=9, justify="center").grid(row=2, column=2, padx=6, pady=5)
        ttk.Label(thr_box, text="Обычно: ниже 50% — низкая, от 70% — отличная.", style="Muted.TLabel").grid(row=2, column=3, sticky="w", padx=(10, 0))

        # 2. Папки по умолчанию
        dir_box = ttk.LabelFrame(content, text="2. Папки по умолчанию (можно оставить пустыми)", padding=(12, 8))
        dir_box.pack(fill="x", pady=(0, 10))
        dir_box.columnconfigure(1, weight=1)

        ttk.Label(dir_box, text="Папка выгрузок (.xls):").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(dir_box, textvariable=self.dl_var).grid(row=0, column=1, sticky="ew", padx=(0, 6), pady=4)
        ttk.Button(dir_box, text="Выбрать...", command=self._wizard_pick_dl_dir).grid(row=0, column=2, pady=4)

        ttk.Label(dir_box, text="Папка готовых отчётов:").grid(row=1, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(dir_box, textvariable=self.rep_var).grid(row=1, column=1, sticky="ew", padx=(0, 6), pady=4)
        ttk.Button(dir_box, text="Выбрать...", command=self._wizard_pick_rep_dir).grid(row=1, column=2, pady=4)

        ttk.Checkbutton(
            dir_box,
            text="Открывать готовый Excel-файл автоматически сразу после создания",
            variable=self.open_var,
        ).grid(row=2, column=0, columnspan=3, sticky="w", pady=(6, 0))

        # 3. Скрытые сотрудники
        ex_box = ttk.LabelFrame(content, text="3. Скрыть сотрудников из отчёта (опционально)", padding=(12, 8))
        ex_box.pack(fill="x")
        ex_box.columnconfigure(1, weight=1)

        ttk.Label(ex_box, text="Имена через запятую:").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(ex_box, textvariable=self.excl_str_var).grid(row=0, column=1, sticky="ew", pady=4)

        staff_hint = (
            f"Найдены в выгрузке: {', '.join(self.discovered_staff_names)}"
            if self.discovered_staff_names
            else "Например: стажёры, администраторы или уволенные сотрудники (можно настроить позже в «Настройках»)."
        )
        ttk.Label(ex_box, text=staff_hint, style="Muted.TLabel").grid(row=1, column=0, columnspan=2, sticky="w", pady=(2, 0))

    def _wizard_pick_dl_dir(self):
        d = filedialog.askdirectory(parent=self, title="Выберите папку выгрузок YCLIENTS (.xls)", initialdir=str(get_downloads_dir(self.work_settings)))
        if d:
            self.dl_var.set(d)

    def _wizard_pick_rep_dir(self):
        d = filedialog.askdirectory(parent=self, title="Выберите папку готовых отчётов (.xlsx)", initialdir=str(get_reports_dir(self.work_settings)))
        if d:
            self.rep_var.set(d)

    # ---------- ШАГ 4: ИТОГИ И ШПАРГАЛКА ----------
    def _render_step4(self):
        main_c = sum(1 for s in self.work_services if s["category"] == "main")
        cplx_c = sum(1 for s in self.work_services if s["category"] == "complex")
        add_c = sum(1 for s in self.work_services if s["category"] == "addon")
        in_kpi = sum(1 for s in self.work_services if s.get("include_in_kpd", True))

        salon_lbl = self.work_settings.get("salon_name") or "(не указано)"
        dl_lbl = self.work_settings.get("downloads_dir") or f"Загрузки ({get_system_downloads_dir()})"
        rep_lbl = self.work_settings.get("reports_dir") or str(REPORTS_DIR)
        excl_lbl = ", ".join(self.work_settings.get("excluded_staff") or []) or "(нет)"

        sum_box = ttk.LabelFrame(self.body, text="Проверьте настроенные параметры", padding=(14, 10))
        sum_box.pack(fill="x", pady=(0, 12))

        summary_lines = (
            f"• Заведение: {salon_lbl}\n"
            f"• Каталог услуг: {len(self.work_services)} шт. (основных: {main_c}, комплексов: {cplx_c}, доп. услуг: {add_c}; в КПД: {in_kpi})\n"
            f"• Пороги КПД: красный < {self.work_settings['kpd_min_threshold']:.2f}  |  зелёный ≥ {self.work_settings['kpd_good_threshold']:.2f}\n"
            f"• Пороги возвращаемости: красный < {ka._format_threshold_pct(self.work_settings['retention_min_threshold_pct'])}%  |  "
            f"зелёный ≥ {ka._format_threshold_pct(self.work_settings['retention_good_threshold_pct'])}%\n"
            f"• Папка выгрузок: {dl_lbl}\n"
            f"• Папка отчётов: {rep_lbl}\n"
            f"• Скрытые сотрудники: {excl_lbl}"
        )
        tk.Label(
            sum_box, text=summary_lines, bg="#F5F7FA", fg="#1F2937",
            font=("Segoe UI", 10), justify="left", anchor="w",
        ).pack(fill="x")

        guide_box = ttk.LabelFrame(self.body, text="Как работать каждый месяц (3 простых шага)", padding=(14, 10))
        guide_box.pack(fill="both", expand=True)

        tk.Label(
            guide_box,
            text=(
                "1. Выгрузите из YCLIENTS «Динамика по сотрудникам (.xls)» (и при желании «Статистика возвращаемости (.xls)»)\n"
                "   и выберите их на главной вкладке.\n\n"
                "2. Введите по мастерам «Завершённые записи» (кол-во людей) и фактических «Новых клиентов» —\n"
                "   КПД, сумма допов и сравнение Δ с прошлым месяцем пересчитаются мгновенно.\n\n"
                "3. Нажмите «Сформировать отчёт Excel» или «Итоги для чата».\n\n"
                "Все настройки всегда можно изменить позже во вкладках «Услуги и КПД» и «Настройки»."
            ),
            bg="#F5F7FA", fg="#1E3A5F", font=("Segoe UI", 9),
            justify="left", anchor="nw",
        ).pack(fill="both", expand=True)

    # ---------- НАВИГАЦИЯ ПО ШАГАМ ----------
    def _validate_and_save_step(self, step_idx: int) -> bool:
        if step_idx == 0:
            self.work_settings["salon_name"] = self.salon_name_var.get().strip()
            if self.start_mode_var.get() == "from_xls":
                xls_p = self.xls_pick_var.get().strip()
                if not xls_p or not os.path.exists(xls_p):
                    messagebox.showwarning(
                        "Выберите файл .xls",
                        "Вы выбрали режим «Новое заведение» — укажите файл выгрузки YCLIENTS (.xls) или переключитесь на готовый шаблон.",
                        parent=self,
                    )
                    return False
                if xls_p != self.imported_xls_path:
                    ok = self._import_xls_into_wizard(xls_p, replace_existing=True, show_msg=False)
                    if not ok:
                        return False
            return True

        if step_idx == 1:
            collected = self._collect_wizard_services()
            if collected is None:
                return False
            self.work_services = collected
            return True

        if step_idx == 2:
            raw_kmin = self.kmin_var.get().strip().replace(" ", "").replace(",", ".")
            raw_kgood = self.kgood_var.get().strip().replace(" ", "").replace(",", ".")
            raw_rmin = self.rmin_var.get().strip().replace(" ", "").replace(",", ".").replace("%", "")
            raw_rgood = self.rgood_var.get().strip().replace(" ", "").replace(",", ".").replace("%", "")
            try:
                k_min = round(float(raw_kmin), 2)
                k_good = round(float(raw_kgood), 2)
                if not (0 < k_min <= 10 and 0 < k_good <= 10) or k_good < k_min:
                    raise ValueError()
            except ValueError:
                messagebox.showerror("Некорректные пороги КПД", "Оба числа должны быть > 0, зелёный ≥ красного (например, 1.30 и 1.50).", parent=self)
                return False
            try:
                r_min = float(raw_rmin)
                r_good = float(raw_rgood)
                if not (0 <= r_min <= 100 and 0 <= r_good <= 100) or r_good < r_min:
                    raise ValueError()
                r_min_c = int(r_min) if r_min.is_integer() else round(r_min, 2)
                r_good_c = int(r_good) if r_good.is_integer() else round(r_good, 2)
            except ValueError:
                messagebox.showerror("Некорректные пороги возвращаемости", "Укажите проценты 0..100, зелёный ≥ красного (например, 50 и 70).", parent=self)
                return False

            dl_dir = self.dl_var.get().strip()
            if dl_dir and not Path(dl_dir).is_dir():
                messagebox.showerror("Папка не найдена", f"Папка выгрузок не существует:\n{dl_dir}", parent=self)
                return False

            rep_dir = self.rep_var.get().strip()
            if rep_dir:
                try:
                    Path(rep_dir).mkdir(parents=True, exist_ok=True)
                except Exception as e:
                    messagebox.showerror("Ошибка папки отчётов", f"Не удалось создать папку:\n{rep_dir}\n\n{e}", parent=self)
                    return False

            excl_list = [x.strip() for x in self.excl_str_var.get().split(",") if x.strip()]
            self.work_settings["kpd_min_threshold"] = k_min
            self.work_settings["kpd_good_threshold"] = k_good
            self.work_settings["retention_min_threshold_pct"] = r_min_c
            self.work_settings["retention_good_threshold_pct"] = r_good_c
            self.work_settings["downloads_dir"] = dl_dir
            self.work_settings["reports_dir"] = rep_dir
            self.work_settings["open_after_save"] = bool(self.open_var.get())
            self.work_settings["excluded_staff"] = excl_list
            return True

        return True

    def _on_back(self):
        if self.current_step == 1:
            collected = self._collect_wizard_services()
            if collected is not None:
                self.work_services = collected
        if self.current_step > 0:
            self._show_step(self.current_step - 1)

    def _on_next(self):
        if not self._validate_and_save_step(self.current_step):
            return
        if self.current_step < 3:
            self._show_step(self.current_step + 1)
        else:
            self._finish_and_save()

    def _finish_and_save(self):
        self.work_settings["first_run_completed"] = True
        self.app.services = [ka.normalize_service_entry(s) for s in self.work_services]
        self.app.prices = ka.services_to_prices_dict(self.app.services)
        ka.save_services(self.app.services)

        self.app.settings.clear()
        self.app.settings.update(self.work_settings)
        ka.save_settings(self.app.settings)

        self.app._apply_post_wizard_refresh(loaded_xls_path=self.imported_xls_path)
        self.completed = True
        self.destroy()

    def _on_skip_or_close(self):
        if self.is_first_run:
            self.app.settings["first_run_completed"] = True
            ka.save_settings(self.app.settings)
            self.app.status_text.set("Гид пропущен. Вы всегда можете запустить его во вкладке «Настройки → Безопасность и бэкап».")
        self.destroy()


class MasterCardsDialog(tk.Toplevel):
    """
    Личные сообщения и достижения мастеров (разбор 1-на-1 + отправка в личку Telegram):
      - режимы: «Полный разбор» и «Личные достижения»
      - калькулятор цели, точки роста, личные рекорды и серии
      - персональная PNG-карточка мастера
      - привязка личного Telegram ID мастера и отправка в личку (одному или всем сразу)
    """

    def __init__(self, parent: "KPDApplication", period_name: str, cards: list):
        super().__init__(parent)
        self.app = parent
        self.period_name = period_name
        self.cards = cards
        self.current_idx = 0
        self.mode_var = tk.StringVar(value="full")
        self.attach_png_var = tk.BooleanVar(value=True)
        self.master_tg_var = tk.StringVar(value="")

        apply_window_icon(self)
        self.title(f"Личные сообщения и достижения — {period_name}")
        self.configure(bg=parent._pal()["bg"])
        self.transient(parent)
        self.grab_set()

        self._build_ui()
        self._center_dialog()
        if self.cards:
            self.listbox.selection_set(0)
            self._show_card(0)

    def _center_dialog(self):
        self.update_idletasks()
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        w = min(940, max(sw - 60, 760))
        h = min(650, max(sh - 80, 520))
        self.minsize(740, 500)
        x = max((sw - w) // 2, 0)
        y = max((sh - h) // 2 - 20, 0)
        self.geometry(f"{w}x{h}+{x}+{y}")

    def _build_ui(self):
        p = self.app._pal()
        top = tk.Frame(self, bg=p["header_bg"], padx=16, pady=10)
        top.pack(side="top", fill="x")
        tk.Label(
            top, text=f"Личные сообщения и достижения — {self.period_name}",
            bg=p["header_bg"], fg=p["header_fg"], font=("Segoe UI", 12, "bold"), anchor="w",
        ).pack(fill="x")
        tk.Label(
            top, text="Выберите мастера слева — отправьте персональный разбор или личные достижения прямо в личку Telegram.",
            bg=p["header_bg"], fg="#CBD5E1", font=("Segoe UI", 9), anchor="w",
        ).pack(fill="x", pady=(2, 0))

        # Нижняя панель из 2 аккуратных рядов
        btn_wrap = ttk.Frame(self, padding=(14, 8, 14, 12))
        btn_wrap.pack(side="bottom", fill="x")

        tg_row = ttk.Frame(btn_wrap)
        tg_row.pack(side="top", fill="x", pady=(0, 6))

        self.app._make_tg_button(
            tg_row, "Отправить мастеру в личку", self._send_current_to_tg, style="Accent.TButton"
        ).pack(side="left", padx=(0, 8))
        self.app._make_tg_button(
            tg_row, "Отправить всем в личку", self._send_all_to_tg
        ).pack(side="left", padx=(0, 8))
        ttk.Checkbutton(
            tg_row, text="Прикрепить PNG-карточку мастера", variable=self.attach_png_var
        ).pack(side="left", padx=(4, 0))
        ttk.Button(tg_row, text="Сохранить PNG мастера", command=self._save_current_png).pack(side="right")

        btn_f = ttk.Frame(btn_wrap)
        btn_f.pack(side="top", fill="x")
        ttk.Button(btn_f, text="Скопировать все карточки", command=self._copy_all).pack(side="left")
        ttk.Button(btn_f, text="Закрыть", command=self.destroy).pack(side="right")
        ttk.Button(btn_f, text="Скопировать для этого мастера", command=self._copy_current).pack(side="right", padx=(0, 8))

        main_f = ttk.Frame(self, padding=(14, 10, 14, 4))
        main_f.pack(side="top", fill="both", expand=True)
        main_f.columnconfigure(0, minsize=230, weight=0)
        main_f.columnconfigure(1, weight=1)
        main_f.rowconfigure(0, weight=1)

        left_box = ttk.LabelFrame(main_f, text="Мастера (✉ = привязан TG)", padding=(6, 6))
        left_box.grid(row=0, column=0, sticky="nsew", padx=(0, 10))

        self.listbox = tk.Listbox(
            left_box, font=("Segoe UI", 10), bg=p["surface"], fg=p["fg"],
            selectbackground=p["accent_bg"], selectforeground=p["accent_fg"], activestyle="none",
            relief="flat", highlightthickness=1, highlightcolor=p["chart_border"],
        )
        lb_vsb = ttk.Scrollbar(left_box, orient="vertical", command=self.listbox.yview)
        self.listbox.configure(yscrollcommand=lb_vsb.set)
        self.listbox.pack(side="left", fill="both", expand=True)
        lb_vsb.pack(side="right", fill="y")

        self._refresh_master_listbox()
        self.listbox.bind("<<ListboxSelect>>", self._on_select)

        right_f = ttk.Frame(main_f)
        right_f.grid(row=0, column=1, sticky="nsew")

        self.goal_banner = tk.Frame(right_f, bg="#EBF3FE", highlightbackground="#BFD7FA", highlightthickness=1)
        self.goal_banner.pack(side="top", fill="x", pady=(0, 6))
        self.lbl_goal = tk.Label(
            self.goal_banner, text="", bg="#EBF3FE", fg="#1E3A5F",
            font=("Segoe UI", 9, "bold"), justify="left", anchor="w", padx=10, pady=6,
        )
        self.lbl_goal.pack(fill="x")

        # Строка режима и статуса привязки Telegram для выбранного мастера
        ctrl_row = ttk.Frame(right_f)
        ctrl_row.pack(side="top", fill="x", pady=(0, 6))
        ttk.Label(ctrl_row, text="Формат:").pack(side="left", padx=(0, 6))
        ttk.Radiobutton(ctrl_row, text="Полный разбор", variable=self.mode_var, value="full", command=self._reload_current_text).pack(side="left", padx=(0, 10))
        ttk.Radiobutton(ctrl_row, text="Личные достижения", variable=self.mode_var, value="achievements", command=self._reload_current_text).pack(side="left", padx=(0, 12))

        ttk.Button(ctrl_row, text="Привязать Telegram", command=self._link_current_master_tg).pack(side="right")
        ttk.Label(ctrl_row, textvariable=self.master_tg_var, style="Muted.TLabel").pack(side="right", padx=(0, 8))

        msg_box = ttk.LabelFrame(right_f, text="Текст сообщения мастеру (можно отредактировать перед отправкой)", padding=(8, 6))
        msg_box.pack(side="top", fill="both", expand=True)

        self.txt_msg = tk.Text(
            msg_box, wrap="word", font=("Segoe UI", 10),
            bg=p["surface"], fg=p["fg"], relief="solid", bd=1, padx=10, pady=8,
        )
        vsb = ttk.Scrollbar(msg_box, orient="vertical", command=self.txt_msg.yview)
        self.txt_msg.configure(yscrollcommand=vsb.set)
        self.txt_msg.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

    def _refresh_master_listbox(self):
        cur_sel = self.current_idx
        self.listbox.delete(0, "end")
        for c in self.cards:
            k_str = f"{c['metrics']['kpd']:.2f}" if c["completed"] > 0 else "—"
            tg_ok = "✉ " if ka.get_master_tg_chat_id(self.app.settings, c["master"], contacts=self.app.telegram_contacts) else "   "
            mark = " 🔥" if c["records"]["badges"] else (" ⚠" if c["missing_to_min"] > 0 else "")
            self.listbox.insert("end", f"{tg_ok}{c['master']} ({k_str}){mark}")
        if self.cards and 0 <= cur_sel < len(self.cards):
            self.listbox.selection_set(cur_sel)

    def _on_select(self, _event=None):
        sel = self.listbox.curselection()
        if sel:
            self._show_card(int(sel[0]))

    def _get_card_text(self, card: dict) -> str:
        if self.mode_var.get() == "achievements":
            return card.get("achievements_message") or card["message"]
        return card["message"]

    def _reload_current_text(self):
        if 0 <= self.current_idx < len(self.cards):
            c = self.cards[self.current_idx]
            self.txt_msg.delete("1.0", "end")
            self.txt_msg.insert("1.0", self._get_card_text(c))

    def _update_master_tg_status(self, master_name: str):
        cid = ka.get_master_tg_chat_id(self.app.settings, master_name, contacts=self.app.telegram_contacts)
        if cid:
            self.master_tg_var.set(f"TG: ✅ ID {cid}")
        else:
            self.master_tg_var.set("TG: не привязан")

    def _show_card(self, idx: int):
        if not (0 <= idx < len(self.cards)):
            return
        self.current_idx = idx
        c = self.cards[idx]
        s = self.app.settings
        k_min = float(s.get("kpd_min_threshold", ka.KPD_MIN_THRESHOLD))
        k_good = float(s.get("kpd_good_threshold", ka.KPD_GOOD_THRESHOLD))

        if c["completed"] <= 0:
            bg, fg = "#F3F4F6", "#374151"
            g_txt = f"{c['master']}: не указаны завершённые записи — цель КПД не рассчитана."
        elif c["missing_to_min"] > 0:
            bg, fg = "#FEE2E2", "#991B1B"
            g_txt = f"⚠ {c['master']}: КПД {c['metrics']['kpd']:.2f} — до порога {k_min:.2f} не хватило {c['missing_to_min']} доп. усл. (до {k_good:.2f}: {c['missing_to_good']} шт.)"
        elif c["missing_to_good"] > 0:
            bg, fg = "#EBF3FE", "#1E3A5F"
            g_txt = f"✅ {c['master']}: КПД {c['metrics']['kpd']:.2f} — норма выполнена! До отличного {k_good:.2f} осталось {c['missing_to_good']} доп. усл."
        else:
            bg, fg = "#DCFCE7", "#166534"
            g_txt = f"🏆 {c['master']}: КПД {c['metrics']['kpd']:.2f} — отличный результат (≥ {k_good:.2f})!"

        if c["bonus"] and (s.get("bonuses") or {}).get("enabled", False):
            g_txt += f"\n💵 Расчётная премия: {c['bonus']['total_bonus']:,.0f} ₽".replace(",", " ")

        self.goal_banner.config(bg=bg)
        self.lbl_goal.config(text=g_txt, bg=bg, fg=fg)
        self._update_master_tg_status(c["master"])
        self._reload_current_text()

    def _link_current_master_tg(self):
        if not (0 <= self.current_idx < len(self.cards)):
            return
        master_name = self.cards[self.current_idx]["master"]
        saved_cid = self.app._open_link_master_tg_dialog(master_name, parent_dlg=self)
        if saved_cid is not None:
            self._update_master_tg_status(master_name)
            self._refresh_master_listbox()

    def _get_bot_token_or_prompt(self):
        tok = self.app._get_effective_tg_token()
        if not tok:
            messagebox.showwarning(
                "Бот не настроен",
                "Сначала укажите токен Telegram-бота во вкладке «Настройки → Telegram-бот».",
                parent=self,
            )
            return None
        return tok

    def _send_one_master_dm(self, tok: str, cid: str, card: dict, text: str, attach_png: bool):
        if attach_png:
            safe_m = re.sub(r"[^\w\-. ]+", "_", card["master"]).strip() or "master"
            with tempfile.TemporaryDirectory() as tmpd:
                tmp_png = str(Path(tmpd) / f"Достижения_{safe_m}.png")
                ka.render_master_personal_card_png(tmp_png, card, self.period_name, settings=self.app.settings)
                cap = f"🏅 {card['master']} — личные итоги ({self.period_name})"
                ka.tg_send_file(tok, cid, tmp_png, caption=cap, as_photo=True)
        if text:
            ka.tg_send_message(tok, cid, text)

    def _send_current_to_tg(self):
        if not (0 <= self.current_idx < len(self.cards)):
            return
        tok = self._get_bot_token_or_prompt()
        if not tok:
            return
        c = self.cards[self.current_idx]
        mn = c["master"]
        cid = ka.get_master_tg_chat_id(self.app.settings, mn, contacts=self.app.telegram_contacts)
        if not cid:
            if messagebox.askyesno(
                "Telegram мастера не привязан",
                f"У мастера «{mn}» ещё не указан личный Telegram ID.\n\nПривязать его сейчас?",
                parent=self,
            ):
                cid = self.app._open_link_master_tg_dialog(mn, parent_dlg=self) or ""
                self._update_master_tg_status(mn)
                self._refresh_master_listbox()
            if not cid:
                return

        content = self.txt_msg.get("1.0", "end").strip()
        try:
            self.config(cursor="wait")
            self.update_idletasks()
            self._send_one_master_dm(tok, cid, c, content, attach_png=bool(self.attach_png_var.get()))
        except Exception as e:
            messagebox.showerror(
                "Ошибка отправки в личку",
                f"Не удалось отправить сообщение мастеру «{mn}»:\n{e}\n\n"
                "Убедитесь, что мастер хотя бы один раз нажал /start в личке с вашим ботом.",
                parent=self,
            )
            return
        finally:
            self.config(cursor="")
        self.app._record_tg_send("Личка мастерам", self.period_name, [f"Личка ({mn})"])
        self.app.status_text.set(f"Личное сообщение отправлено мастеру «{mn}» в Telegram!")
        self.app.show_toast(f"Личное сообщение отправлено мастеру «{mn}»")

    def _send_all_to_tg(self):
        tok = self._get_bot_token_or_prompt()
        if not tok:
            return
        linked = []
        unlinked = []
        for c in self.cards:
            cid = ka.get_master_tg_chat_id(self.app.settings, c["master"], contacts=self.app.telegram_contacts)
            if cid:
                linked.append((c, cid))
            else:
                unlinked.append(c["master"])

        if not linked:
            messagebox.showwarning(
                "Нет привязанных мастеров",
                "Ни у одного мастера пока не указан личный Telegram ID.\n\n"
                "Нажмите «Привязать Telegram» для нужных мастеров (или настройте их в «Настройки → Telegram-бот»).\n"
                "Напоминание: каждый мастер должен один раз написать боту /start в личку.",
                parent=self,
            )
            return

        mode_lbl = "Личные достижения" if self.mode_var.get() == "achievements" else "Полный разбор"
        png_lbl = " + PNG-карточка" if self.attach_png_var.get() else ""
        msg_confirm = f"Отправить в личку Telegram ({mode_lbl}{png_lbl}) для {len(linked)} мастеров:\n• " + ", ".join(c["master"] for c, _ in linked)
        if unlinked:
            msg_confirm += f"\n\nБудут пропущены (не привязан Telegram):\n• " + ", ".join(unlinked)
        if not messagebox.askyesno("Массовая отправка в личку", msg_confirm, parent=self):
            return

        sent_ok = []
        failed = []
        try:
            self.config(cursor="wait")
            self.update_idletasks()
            for c, cid in linked:
                try:
                    txt_to_send = self._get_card_text(c)
                    self._send_one_master_dm(tok, cid, c, txt_to_send, attach_png=bool(self.attach_png_var.get()))
                    sent_ok.append(c["master"])
                except Exception as exc:
                    failed.append(f"{c['master']} ({exc})")
        finally:
            self.config(cursor="")

        report = [f"Доставлено успешно ({len(sent_ok)}): " + (", ".join(sent_ok) if sent_ok else "—")]
        if failed:
            report.append("\nОшибки отправки:\n• " + "\n• ".join(failed))
        if unlinked:
            report.append("\nПропущены (нет Telegram ID): " + ", ".join(unlinked))
        if sent_ok:
            self.app._record_tg_send("Личка мастерам", self.period_name, [f"Мастера ({len(sent_ok)} чел.): " + ", ".join(sent_ok[:4]) + ("…" if len(sent_ok) > 4 else "")])
        self.app.status_text.set(f"Отправлено личных сообщений в Telegram: {len(sent_ok)} из {len(linked)}.")
        messagebox.showinfo("Итоги рассылки в личку", "\n".join(report), parent=self)

    def _save_current_png(self):
        if not (0 <= self.current_idx < len(self.cards)):
            return
        c = self.cards[self.current_idx]
        eff_rep = get_reports_dir(self.app.settings)
        safe_m = re.sub(r"[^\w\-. ]+", "_", c["master"]).strip()
        safe_p = re.sub(r"[^\w\-. ]+", "_", self.period_name).strip()
        out_png = filedialog.asksaveasfilename(
            parent=self,
            title=f"Сохранить PNG-карточку — {c['master']}",
            initialdir=str(eff_rep),
            initialfile=f"Достижения_{safe_m} ({safe_p}).png",
            defaultextension=".png",
            filetypes=[("PNG изображение (*.png)", "*.png")],
        )
        if not out_png:
            return
        try:
            ka.render_master_personal_card_png(out_png, c, self.period_name, settings=self.app.settings)
        except Exception as e:
            messagebox.showerror("Ошибка PNG", f"Не удалось создать картинку:\n{e}", parent=self)
            return
        messagebox.showinfo("Готово", f"Персональная PNG-карточка сохранена:\n{out_png}", parent=self)
        if self.app.open_after_save.get():
            open_file_in_os(out_png)

    def _copy_current(self):
        content = self.txt_msg.get("1.0", "end").strip()
        if not content:
            return
        self.app.clipboard_clear()
        self.app.clipboard_append(content)
        self.app.update()
        mn = self.cards[self.current_idx]["master"]
        self.app.status_text.set(f"Личная карточка для «{mn}» скопирована в буфер обмена.")
        self.app.show_toast(f"Карточка мастера «{mn}» скопирована в буфер обмена")

    def _copy_all(self):
        if not self.cards:
            return
        all_txt = ("\n\n" + "─" * 34 + "\n\n").join(self._get_card_text(c) for c in self.cards)
        self.app.clipboard_clear()
        self.app.clipboard_append(all_txt)
        self.app.update()
        self.app.status_text.set(f"Все личные карточки ({len(self.cards)} шт.) скопированы в буфер обмена.")
        self.app.show_toast(f"Скопированы карточки всех мастеров ({len(self.cards)} шт.)")


class BranchesDialog(tk.Toplevel):
    """Управление профилями филиалов (мультисалон): добавление, переименование, удаление, переключение."""

    def __init__(self, parent: "KPDApplication"):
        super().__init__(parent)
        self.app = parent
        self.title("Профили филиалов (мультисалон)")
        self.transient(parent)
        self.grab_set()
        apply_window_icon(self)

        p = parent._pal()
        self.configure(bg=p["bg"])

        self.new_name_var = tk.StringVar()
        self.clone_var = tk.BooleanVar(value=True)
        self.rename_var = tk.StringVar()

        self._build_ui()
        self._center_dialog()
        self._refresh_list()

    def _center_dialog(self):
        self.update_idletasks()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        req_w = self.winfo_reqwidth()
        req_h = self.winfo_reqheight()
        w = min(max(req_w + 24, 580), max(sw - 60, 520))
        h = min(max(req_h + 24, 500), max(sh - 80, 460))
        self.minsize(min(540, w), min(460, h))
        self.geometry(f"{w}x{h}+{max((sw - w) // 2, 0)}+{max((sh - h) // 2 - 20, 0)}")

    def _build_ui(self):
        p = self.app._pal()
        top = tk.Frame(self, bg=p["header_bg"], padx=14, pady=10)
        top.pack(side="top", fill="x")
        tk.Label(top, text="Профили филиалов (мультисалон)", bg=p["header_bg"], fg=p["header_fg"], font=("Segoe UI", 11, "bold"), anchor="w").pack(fill="x")
        tk.Label(top, text="У каждого филиала свои услуги, цены, пороги KPI, история месяцев и отдельная папка отчётов.", bg=p["header_bg"], fg="#CBD5E1", font=("Segoe UI", 8), anchor="w").pack(fill="x", pady=(2, 0))

        btn_bot = ttk.Frame(self, padding=(12, 8, 12, 10))
        btn_bot.pack(side="bottom", fill="x")
        ttk.Button(btn_bot, text="Закрыть", command=self.destroy).pack(side="right")
        ttk.Button(btn_bot, text="Переключиться на выбранный", style="Accent.TButton", command=self._switch_selected).pack(side="right", padx=(0, 8))

        body = ttk.Frame(self, padding=(12, 10, 12, 4))
        body.pack(side="top", fill="both", expand=True)

        # Нижние блоки упаковываем ДО списка филиалов, чтобы они никогда не обрезались при сжатии окна
        add_box = ttk.LabelFrame(body, text="Добавить новый филиал", padding=(10, 8))
        add_box.pack(side="bottom", fill="x")
        row_a = ttk.Frame(add_box)
        row_a.pack(fill="x", pady=(0, 6))
        ttk.Label(row_a, text="Название:").pack(side="left", padx=(0, 6))
        e_new = ttk.Entry(row_a, textvariable=self.new_name_var)
        e_new.pack(side="left", fill="x", expand=True, padx=(0, 6))
        ttk.Button(row_a, text="+ Создать", command=self._create_branch).pack(side="right")
        e_new.bind("<Return>", lambda _e: self._create_branch())
        ttk.Checkbutton(add_box, text="Скопировать каталог услуг, цены и настройки из текущего филиала", variable=self.clone_var).pack(anchor="w")

        edit_row = ttk.Frame(body)
        edit_row.pack(side="bottom", fill="x", pady=(0, 10))
        ttk.Label(edit_row, text="Переименовать:").pack(side="left", padx=(0, 6))
        ttk.Entry(edit_row, textvariable=self.rename_var).pack(side="left", fill="x", expand=True, padx=(0, 6))
        ttk.Button(edit_row, text="Сохранить имя", command=self._rename_selected).pack(side="left", padx=(0, 6))
        ttk.Button(edit_row, text="Удалить", command=self._delete_selected).pack(side="left")

        list_box = ttk.LabelFrame(body, text="Существующие филиалы", padding=(8, 6))
        list_box.pack(side="top", fill="both", expand=True, pady=(0, 10))

        self.lb = tk.Listbox(
            list_box, height=6, font=("Segoe UI", 10), bg=p["surface"], fg=p["fg"],
            selectbackground=p["accent_bg"], selectforeground=p["accent_fg"],
            activestyle="none", relief="flat", highlightthickness=1, highlightcolor=p["chart_border"],
        )
        vsb = ttk.Scrollbar(list_box, orient="vertical", command=self.lb.yview)
        self.lb.configure(yscrollcommand=vsb.set)
        self.lb.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        self.lb.bind("<<ListboxSelect>>", self._on_select)
        self.lb.bind("<Double-1>", lambda _e: self._switch_selected())

    def _refresh_list(self):
        self.lb.delete(0, "end")
        cfg = self.app.branches_cfg
        active_id = cfg.get("active_branch", "default")
        self._branches = list(cfg.get("branches") or [])
        sel_idx = 0
        for idx, b in enumerate(self._branches):
            mark = "★ " if b["id"] == active_id else "   "
            dir_hint = "корневая папка" if b["id"] == "default" else b["dir"]
            self.lb.insert("end", f"{mark}{b['name']}   [{dir_hint}]")
            if b["id"] == active_id:
                sel_idx = idx
        if self._branches:
            self.lb.selection_set(sel_idx)
            self.rename_var.set(self._branches[sel_idx]["name"])

    def _get_selected_branch(self):
        sel = self.lb.curselection()
        if not sel:
            return None
        idx = int(sel[0])
        return self._branches[idx] if 0 <= idx < len(self._branches) else None

    def _on_select(self, _event=None):
        b = self._get_selected_branch()
        if b:
            self.rename_var.set(b["name"])

    def _create_branch(self):
        name = self.new_name_var.get().strip()
        if not name:
            messagebox.showwarning("Введите название", "Укажите название нового филиала (например, «Точка Север»).", parent=self)
            return
        try:
            clone_dir = self.app.current_branch_dir if self.clone_var.get() else None
            new_b = ka.create_branch(APP_DIR, name, clone_from_dir=clone_dir)
        except Exception as e:
            messagebox.showerror("Ошибка создания", str(e), parent=self)
            return
        self.new_name_var.set("")
        self.app.branches_cfg = ka.load_branches_config(APP_DIR)
        self.app._refresh_branch_combo()
        self._refresh_list()
        if messagebox.askyesno("Филиал создан", f"Филиал «{new_b['name']}» создан.\n\nПереключиться на него сейчас?", parent=self):
            if self.app._switch_to_branch_id(new_b["id"]):
                self.destroy()

    def _rename_selected(self):
        b = self._get_selected_branch()
        if not b:
            return
        try:
            ka.rename_branch(APP_DIR, b["id"], self.rename_var.get().strip())
        except Exception as e:
            messagebox.showerror("Ошибка", str(e), parent=self)
            return
        self.app.branches_cfg = ka.load_branches_config(APP_DIR)
        self.app._refresh_branch_combo()
        self.app._refresh_header_title()
        self._refresh_list()

    def _delete_selected(self):
        b = self._get_selected_branch()
        if not b:
            return
        if b["id"] == "default":
            messagebox.showinfo("Нельзя удалить", "Основной филиал удалить нельзя — его можно только переименовать.", parent=self)
            return
        ans = messagebox.askyesnocancel(
            "Удалить филиал?",
            f"Удалить филиал «{b['name']}» из списка?\n\n"
            "• Да — удалить филиал вместе с его папкой и файлами\n"
            "• Нет — убрать только из списка (файлы на диске останутся)\n"
            "• Отмена — не удалять",
            parent=self,
        )
        if ans is None:
            return
        was_active = (self.app.branches_cfg.get("active_branch") == b["id"])
        try:
            self.app.branches_cfg = ka.delete_branch(APP_DIR, b["id"], delete_files=bool(ans))
        except Exception as e:
            messagebox.showerror("Ошибка удаления", str(e), parent=self)
            return
        self.app._refresh_branch_combo()
        if was_active:
            self.app._switch_to_branch_id("default", force=True)
        self._refresh_list()

    def _switch_selected(self):
        b = self._get_selected_branch()
        if not b:
            return
        if b["id"] == self.app.branches_cfg.get("active_branch"):
            self.destroy()
            return
        if self.app._switch_to_branch_id(b["id"]):
            self.destroy()



class MotivationChallengeDialog(tk.Toplevel):
    """
    Окно гибкой настройки ежемесячной мотивации («зарубы») во вкладке «Инструменты мотивации»:
      - выбор конкретных услуг галочками или быстрые пресеты (чистые допы, уходы, воск и т.д.)
      - способ оценки победителя: по проценту (конверсии), количеству (шт.) или сумме (₽)
      - база для % (записи в .xls / осн. услуги и комплексы / завершённые) и порог «мин. визитов»
      - название зарубы, приз и сохранение своих пресетов для переключения в один клик
    """

    BASE_UI_OPTIONS = [
        ("xls_records", "Записи в .xls (без ручного ввода)"),
        ("main_and_complex", "Основные услуги и комплексы"),
        ("completed", "Завершённые записи (иначе .xls)"),
    ]

    def __init__(self, parent: "KPDApplication"):
        super().__init__(parent)
        self.app = parent
        self.saved = False

        cfg = ka.normalize_motivation_challenge(parent.settings.get("motivation_challenge"))
        self.work_cfg = json.loads(json.dumps(cfg))
        self.custom_presets = list(self.work_cfg.get("custom_presets") or [])

        # Определяем исходный набор отмеченных услуг
        resolved = ka.resolve_challenge_services(parent.services, self.work_cfg)
        self.selected_keys = {ka._norm_key(s["name"]) for s in resolved}

        self.title_var = tk.StringVar(value=self.work_cfg.get("title", ""))
        self.prize_var = tk.StringVar(value=self.work_cfg.get("prize", ""))
        self.metric_var = tk.StringVar(value=self.work_cfg.get("metric", "qty"))
        self.base_label_by_code = dict(self.BASE_UI_OPTIONS)
        self.base_code_by_label = {v: k for k, v in self.BASE_UI_OPTIONS}
        self.base_var = tk.StringVar(
            value=self.base_label_by_code.get(self.work_cfg.get("pct_base", "xls_records"), self.BASE_UI_OPTIONS[0][1])
        )
        self.min_visits_var = tk.StringVar(value=str(int(self.work_cfg.get("min_visits", 0) or 0)))
        self.use_mult_var = tk.BooleanVar(value=bool(self.work_cfg.get("use_dopy_multipliers", True)))
        self.active_preset_id = self.work_cfg.get("preset_id", "all_dopy_premium")

        self.search_var = tk.StringVar()
        self.count_var = tk.StringVar(value="")
        self.saved_preset_var = tk.StringVar()
        self.new_preset_name_var = tk.StringVar()
        self._svc_check_vars = {}

        apply_window_icon(self)
        self.title("Настройка мотивации / зарубы месяца")
        self.configure(bg=parent._pal()["bg"])
        self.transient(parent)
        self.grab_set()
        self.protocol("WM_DELETE_WINDOW", self._on_cancel)

        self._build_ui()
        self._center_dialog()
        self._refresh_saved_presets_combo()
        self._render_services_checklist()

    def _center_dialog(self):
        self.update_idletasks()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w = min(820, max(sw - 60, 680))
        h = min(700, max(sh - 80, 560))
        self.minsize(680, 540)
        self.geometry(f"{w}x{h}+{max((sw - w) // 2, 0)}+{max((sh - h) // 2 - 20, 0)}")

    def _build_ui(self):
        p = self.app._pal()

        top = tk.Frame(self, bg=p["header_bg"], padx=16, pady=10)
        top.pack(side="top", fill="x")
        tk.Label(
            top, text="Гибкая настройка мотивации месяца (зарубы)",
            bg=p["header_bg"], fg=p["header_fg"], font=("Segoe UI", 12, "bold"), anchor="w",
        ).pack(fill="x")
        tk.Label(
            top, text="Выберите, какие услуги идут в зачёт, как определять победителя (%, шт. или ₽) и порог визитов.",
            bg=p["header_bg"], fg="#CBD5E1", font=("Segoe UI", 9), anchor="w",
        ).pack(fill="x", pady=(2, 0))

        # Нижняя панель кнопок (упаковывается ДО основного тела)
        bot = ttk.Frame(self, padding=(14, 8, 14, 12))
        bot.pack(side="bottom", fill="x")
        ttk.Button(bot, text="Отмена", command=self._on_cancel).pack(side="right")
        self.app._make_icon_button(bot, "check", "Применить и сохранить", self._apply_and_save, style="Accent.TButton", fallback_icon="✓").pack(side="right", padx=(0, 8))

        body = ttk.Frame(self, padding=(14, 10, 14, 4))
        body.pack(side="top", fill="both", expand=True)

        # Блок 1: Правила и способ оценки
        rules = ttk.LabelFrame(body, text="1. Правила и способ оценки победителя", padding=(10, 7))
        rules.pack(side="top", fill="x", pady=(0, 8))
        rules.columnconfigure(1, weight=2)
        rules.columnconfigure(3, weight=1)

        ttk.Label(rules, text="Название зарубы (опц.):").grid(row=0, column=0, sticky="w", padx=(0, 6), pady=3)
        ttk.Entry(rules, textvariable=self.title_var).grid(row=0, column=1, sticky="ew", padx=(0, 12), pady=3)
        ttk.Label(rules, text="Приз (опц.):").grid(row=0, column=2, sticky="w", padx=(0, 6), pady=3)
        ttk.Entry(rules, textvariable=self.prize_var, width=16).grid(row=0, column=3, sticky="ew", pady=3)

        m_row = ttk.Frame(rules)
        m_row.grid(row=1, column=0, columnspan=4, sticky="ew", pady=(4, 3))
        ttk.Label(m_row, text="Победитель определяется:").pack(side="left", padx=(0, 10))
        ttk.Radiobutton(m_row, text="По проценту (%)", variable=self.metric_var, value="pct").pack(side="left", padx=(0, 12))
        ttk.Radiobutton(m_row, text="По количеству (шт.)", variable=self.metric_var, value="qty").pack(side="left", padx=(0, 12))
        ttk.Radiobutton(m_row, text="По сумме (₽)", variable=self.metric_var, value="sum").pack(side="left")

        b_row = ttk.Frame(rules)
        b_row.grid(row=2, column=0, columnspan=4, sticky="ew", pady=(3, 3))
        ttk.Label(b_row, text="База для %:").pack(side="left", padx=(0, 6))
        ttk.Combobox(
            b_row,
            textvariable=self.base_var,
            values=[lbl for _c, lbl in self.BASE_UI_OPTIONS],
            state="readonly",
            width=31,
        ).pack(side="left", padx=(0, 14))

        ttk.Label(b_row, text="Мин. визитов в зачёт:").pack(side="left", padx=(0, 6))
        ttk.Entry(b_row, textvariable=self.min_visits_var, width=6, justify="center").pack(side="left", padx=(0, 6))
        ttk.Label(b_row, text="(0 = участвуют все)", style="Muted.TLabel").pack(side="left")

        ttk.Checkbutton(
            rules,
            text="Учитывать коэффициенты допов из каталога (снимите галочку, чтобы считать строго 1 продажа = 1 шт.)",
            variable=self.use_mult_var,
        ).grid(row=3, column=0, columnspan=4, sticky="w", pady=(3, 0))

        # Блок 3: Сохранённые пресеты (упаковываем снизу body, чтобы список услуг занял всё оставшееся место)
        pr_box = ttk.LabelFrame(body, text="3. Сохранённые пресеты (для быстрой смены зарубы каждый месяц)", padding=(10, 6))
        pr_box.pack(side="bottom", fill="x", pady=(8, 0))

        pr_r1 = ttk.Frame(pr_box)
        pr_r1.pack(fill="x", pady=(0, 4))
        ttk.Label(pr_r1, text="Мои пресеты:").pack(side="left", padx=(0, 6))
        self.cb_saved_presets = ttk.Combobox(pr_r1, textvariable=self.saved_preset_var, state="readonly", width=26)
        self.cb_saved_presets.pack(side="left", padx=(0, 6))
        ttk.Button(pr_r1, text="Загрузить", command=self._load_saved_preset).pack(side="left", padx=(0, 6))
        ttk.Button(pr_r1, text="Удалить", command=self._delete_saved_preset).pack(side="left")

        pr_r2 = ttk.Frame(pr_box)
        pr_r2.pack(fill="x")
        ttk.Label(pr_r2, text="Сохранить текущие настройки как:").pack(side="left", padx=(0, 6))
        e_pn = ttk.Entry(pr_r2, textvariable=self.new_preset_name_var, width=26)
        e_pn.pack(side="left", fill="x", expand=True, padx=(0, 6))
        ttk.Button(pr_r2, text="+ Сохранить пресет", command=self._save_as_preset).pack(side="right")
        e_pn.bind("<Return>", lambda _e: self._save_as_preset())

        # Блок 2: Выбор услуг галочками
        svc_box = ttk.LabelFrame(body, text="2. Какие услуги участвуют в зачёте", padding=(10, 6))
        svc_box.pack(side="top", fill="both", expand=True)

        q_row = ttk.Frame(svc_box)
        q_row.pack(fill="x", pady=(0, 5))
        ttk.Button(q_row, text="Все допы + PREMIUM", command=lambda: self._apply_quick_preset("all_dopy_premium")).pack(side="left", padx=(0, 4))
        ttk.Button(q_row, text="Чистые допы", command=lambda: self._apply_quick_preset("pure_addons")).pack(side="left", padx=(0, 4))
        ttk.Button(q_row, text="PREMIUM", command=lambda: self._apply_quick_preset("premium_only")).pack(side="left", padx=(0, 4))
        ttk.Button(q_row, text="Уходы", command=lambda: self._apply_quick_preset("care_only")).pack(side="left", padx=(0, 4))
        ttk.Button(q_row, text="Воск", command=lambda: self._apply_quick_preset("wax_only")).pack(side="left", padx=(0, 8))
        ttk.Button(q_row, text="Все", width=5, command=self._select_all_services).pack(side="left", padx=(0, 4))
        ttk.Button(q_row, text="Снять", width=6, command=self._clear_all_services).pack(side="left")

        s_row = ttk.Frame(svc_box)
        s_row.pack(fill="x", pady=(0, 5))
        ttk.Label(s_row, text="Поиск:").pack(side="left", padx=(0, 4))
        ttk.Entry(s_row, textvariable=self.search_var, width=26).pack(side="left", padx=(0, 4))
        ttk.Button(s_row, text="×", width=3, command=lambda: self.search_var.set("")).pack(side="left")
        ttk.Label(s_row, textvariable=self.count_var, style="Muted.TLabel").pack(side="right")
        self.search_var.trace_add("write", lambda *_a: self._render_services_checklist())

        self.svc_scroll = ScrollableFrame(svc_box, height=170)
        self.svc_scroll.set_bg(p["surface"])
        self.svc_scroll.pack(fill="both", expand=True)
        self.svc_container = self.svc_scroll.inner
        self.svc_container.configure(style="White.TFrame")

    def _update_count_lbl(self):
        self.count_var.set(f"Выбрано услуг: {len(self.selected_keys)} из {len(self.app.services)}")

    def _render_services_checklist(self):
        p = self.app._pal()
        for w in self.svc_container.winfo_children():
            w.destroy()
        self._svc_check_vars.clear()

        q = self.search_var.get().strip().lower().replace("ё", "е")
        sec_names = {"addon": "Дополнительные услуги", "complex": "Комплексные услуги", "main": "Основные услуги"}
        order_cats = ("addon", "complex", "main")

        for cat in order_cats:
            items = [
                s for s in self.app.services
                if s.get("category") == cat and (not q or q in ka._norm_key(s.get("name", "")))
            ]
            if not items:
                continue
            sec = tk.Frame(self.svc_container, bg=p["section_bg"])
            sec.pack(fill="x", pady=(3, 0))
            tk.Label(
                sec, text=f"{sec_names[cat]} ({len(items)})",
                bg=p["section_bg"], fg=p["section_fg"], font=("Segoe UI", 9, "bold"), anchor="w", padx=8, pady=2,
            ).pack(fill="x")

            for idx, svc in enumerate(items):
                nm = svc["name"]
                nk = ka._norm_key(nm)
                bg = p["surface"] if idx % 2 == 0 else p["zebra"]
                rf = tk.Frame(self.svc_container, bg=bg, pady=1)
                rf.pack(fill="x")

                var = tk.BooleanVar(value=(nk in self.selected_keys))
                self._svc_check_vars[nk] = (var, nm)

                def _on_chk(key=nk, v=var):
                    if v.get():
                        self.selected_keys.add(key)
                    else:
                        self.selected_keys.discard(key)
                    self.active_preset_id = "custom"
                    self._update_count_lbl()

                pr = float(svc.get("price", 0) or 0)
                pr_s = f"  ({pr:,.0f} ₽)".replace(",", " ") if pr > 0 else ""
                chk_style = "SmallSurface.TCheckbutton" if idx % 2 == 0 else "SmallZebra.TCheckbutton"
                cb = ttk.Checkbutton(
                    rf, text=f"{nm}{pr_s}", variable=var, command=_on_chk,
                    style=chk_style, cursor="hand2",
                )
                cb.pack(side="left", fill="x", expand=True, padx=6, pady=1)

        self._update_count_lbl()

    def _apply_quick_preset(self, preset_id: str):
        self.active_preset_id = preset_id
        resolved = ka.resolve_challenge_services(self.app.services, {"preset_id": preset_id})
        self.selected_keys = {ka._norm_key(s["name"]) for s in resolved}
        if preset_id in ("pure_addons", "premium_only", "care_only", "wax_only"):
            self.use_mult_var.set(False)
        elif preset_id == "all_dopy_premium":
            self.use_mult_var.set(True)
        self._render_services_checklist()

    def _select_all_services(self):
        self.selected_keys = {ka._norm_key(s["name"]) for s in self.app.services}
        self.active_preset_id = "custom"
        self._render_services_checklist()

    def _clear_all_services(self):
        self.selected_keys.clear()
        self.active_preset_id = "custom"
        self._render_services_checklist()

    def _build_current_cfg_dict(self):
        raw_mv = self.min_visits_var.get().strip() or "0"
        if not raw_mv.isdigit():
            messagebox.showerror("Некорректное число", "Поле «Мин. визитов в зачёт» должно быть целым числом (например, 0 или 20).", parent=self)
            return None
        if not self.selected_keys:
            messagebox.showwarning("Не выбраны услуги", "Отметьте хотя бы одну услугу, которая идёт в зачёт.", parent=self)
            return None

        sel_names = [s["name"] for s in self.app.services if ka._norm_key(s["name"]) in self.selected_keys]
        base_code = self.base_code_by_label.get(self.base_var.get(), "xls_records")

        return ka.normalize_motivation_challenge({
            "preset_id": self.active_preset_id,
            "title": self.title_var.get().strip(),
            "prize": self.prize_var.get().strip(),
            "metric": self.metric_var.get(),
            "pct_base": base_code,
            "min_visits": int(raw_mv),
            "use_dopy_multipliers": bool(self.use_mult_var.get()),
            "selected_services": sel_names,
            "custom_presets": self.custom_presets,
        })

    def _refresh_saved_presets_combo(self):
        names = [p["name"] for p in self.custom_presets]
        self.cb_saved_presets["values"] = names
        if names and self.saved_preset_var.get() not in names:
            self.saved_preset_var.set(names[0])
        elif not names:
            self.saved_preset_var.set("")

    def _save_as_preset(self):
        pname = " ".join(self.new_preset_name_var.get().strip().split())
        if not pname:
            messagebox.showwarning("Введите название", "Укажите имя пресета (например, «Воск + уходы» или «Заруба по уходам»).", parent=self)
            return
        cur = self._build_current_cfg_dict()
        if cur is None:
            return
        new_p = {
            "name": pname,
            "title": cur["title"] or pname,
            "prize": cur["prize"],
            "metric": cur["metric"],
            "pct_base": cur["pct_base"],
            "min_visits": cur["min_visits"],
            "use_dopy_multipliers": cur["use_dopy_multipliers"],
            "selected_services": cur["selected_services"],
        }
        self.custom_presets = [p for p in self.custom_presets if ka._norm_key(p["name"]) != ka._norm_key(pname)]
        self.custom_presets.append(new_p)
        self.active_preset_id = f"user:{pname}"
        self.new_preset_name_var.set("")
        self._refresh_saved_presets_combo()
        self.saved_preset_var.set(pname)
        messagebox.showinfo("Пресет сохранён", f"Пресет «{pname}» добавлен! Нажмите «✓ Применить и сохранить», чтобы активировать его.", parent=self)

    def _load_saved_preset(self):
        pname = self.saved_preset_var.get().strip()
        if not pname:
            return
        p_obj = next((p for p in self.custom_presets if ka._norm_key(p["name"]) == ka._norm_key(pname)), None)
        if not p_obj:
            return
        self.active_preset_id = f"user:{p_obj['name']}"
        self.title_var.set(p_obj.get("title", ""))
        self.prize_var.set(p_obj.get("prize", ""))
        self.metric_var.set(p_obj.get("metric", "qty"))
        self.base_var.set(self.base_label_by_code.get(p_obj.get("pct_base", "xls_records"), self.BASE_UI_OPTIONS[0][1]))
        self.min_visits_var.set(str(int(p_obj.get("min_visits", 0) or 0)))
        self.use_mult_var.set(bool(p_obj.get("use_dopy_multipliers", False)))
        self.selected_keys = {ka._norm_key(x) for x in (p_obj.get("selected_services") or [])}
        self._render_services_checklist()

    def _delete_saved_preset(self):
        pname = self.saved_preset_var.get().strip()
        if not pname:
            return
        if not messagebox.askyesno("Удалить пресет?", f"Удалить сохранённый пресет «{pname}»?", parent=self):
            return
        self.custom_presets = [p for p in self.custom_presets if ka._norm_key(p["name"]) != ka._norm_key(pname)]
        if self.active_preset_id == f"user:{pname}":
            self.active_preset_id = "custom"
        self._refresh_saved_presets_combo()

    def _apply_and_save(self):
        final_cfg = self._build_current_cfg_dict()
        if final_cfg is None:
            return
        self.app.settings["motivation_challenge"] = final_cfg
        ka.save_settings(self.app.settings)
        self.app._sync_motivation_challenge_controls()
        self.app._refresh_motivation_tab()
        self.app.status_text.set(
            f"Мотивация обновлена: «{ka.get_challenge_display_title(final_cfg)}» "
            f"({ka.CHALLENGE_METRIC_LABELS.get(final_cfg['metric'], '')}, услуг: {len(final_cfg['selected_services'])})."
        )
        self.saved = True
        self.destroy()

    def _on_cancel(self):
        self.destroy()
        self.app._sync_motivation_challenge_controls()


class PinPromptDialog(tk.Toplevel):
    """Модальный запрос PIN-кода для разблокировки вкладки «Настройки»."""

    def __init__(self, parent: "KPDApplication", title: str = "Вход в «Настройки»", prompt_text: str = "Введите PIN-код руководителя для доступа к настройкам:"):
        super().__init__(parent)
        self.app = parent
        self.verified = False
        self.attempts = 0
        self._lock_until = 0.0
        self.pin_var = tk.StringVar()
        self.err_var = tk.StringVar(value="")

        apply_window_icon(self)
        self.title(title)
        p = parent._pal()
        self.configure(bg=p["bg"])
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()
        self.protocol("WM_DELETE_WINDOW", self._on_cancel)

        top = tk.Frame(self, bg=p["header_bg"], padx=16, pady=10)
        top.pack(side="top", fill="x")
        tk.Label(top, text="🔒 " + title, bg=p["header_bg"], fg=p["header_fg"], font=("Segoe UI", 11, "bold"), anchor="w").pack(fill="x")

        body = ttk.Frame(self, padding=(16, 12, 16, 12))
        body.pack(fill="both", expand=True)

        ttk.Label(body, text=prompt_text, wraplength=360).pack(anchor="w", pady=(0, 8))
        self.ent_pin = ttk.Entry(body, textvariable=self.pin_var, show="•", justify="center", font=("Segoe UI", 12, "bold"), width=20)
        self.ent_pin.pack(fill="x", pady=(0, 6))
        self.ent_pin.bind("<Return>", lambda _e: self._on_submit())

        self.lbl_err = tk.Label(body, textvariable=self.err_var, bg=p["bg"], fg="#DC2626", font=("Segoe UI", 9, "bold"), anchor="w")
        self.lbl_err.pack(fill="x", pady=(0, 10))

        bf = ttk.Frame(body)
        bf.pack(side="bottom", fill="x")
        ttk.Button(bf, text="Отмена", command=self._on_cancel).pack(side="right")
        ttk.Button(bf, text="Разблокировать", style="Accent.TButton", command=self._on_submit).pack(side="right", padx=(0, 8))

        self.update_idletasks()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w = max(410, self.winfo_reqwidth() + 24)
        h = max(230, self.winfo_reqheight() + 18)
        self.geometry(f"{w}x{h}+{max((sw - w) // 2, 0)}+{max((sh - h) // 2 - 20, 0)}")
        self.after(30, lambda: self.ent_pin.focus_set())

    def _on_submit(self):
        now = time.monotonic()
        if now < self._lock_until:
            rem = int(self._lock_until - now) + 1
            self.err_var.set(f"Слишком много попыток. Подождите {rem} сек.")
            return
        sec = (self.app.settings.get("security") or {})
        entered = self.pin_var.get().strip()
        if ka.verify_pin(entered, sec.get("pin_salt", ""), sec.get("pin_hash", "")):
            self.verified = True
            self.destroy()
            return
        self.attempts += 1
        self.pin_var.set("")
        if self.attempts >= 5:
            self._lock_until = now + 5.0
            self.attempts = 0
            self.err_var.set("Неверный PIN-код (5 ошибок подряд). Пауза 5 сек.")
        else:
            self.err_var.set(f"Неверный PIN-код (попытка {self.attempts} из 5).")
        self.ent_pin.focus_set()

    def _on_cancel(self):
        self.verified = False
        self.destroy()


class PinSetupDialog(tk.Toplevel):
    """Окно установки или смены PIN-кода на вкладку «Настройки»."""

    def __init__(self, parent: "KPDApplication", is_change: bool = False):
        super().__init__(parent)
        self.app = parent
        self.new_pin = None
        self.pin1_var = tk.StringVar()
        self.pin2_var = tk.StringVar()
        self.err_var = tk.StringVar(value="")

        apply_window_icon(self)
        title = "Смена PIN-кода настроек" if is_change else "Установка PIN-кода на «Настройки»"
        self.title(title)
        p = parent._pal()
        self.configure(bg=p["bg"])
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()
        self.protocol("WM_DELETE_WINDOW", self.destroy)

        top = tk.Frame(self, bg=p["header_bg"], padx=16, pady=10)
        top.pack(side="top", fill="x")
        tk.Label(top, text="🔐 " + title, bg=p["header_bg"], fg=p["header_fg"], font=("Segoe UI", 11, "bold"), anchor="w").pack(fill="x")

        body = ttk.Frame(self, padding=(16, 12, 16, 12))
        body.pack(fill="both", expand=True)

        ttk.Label(body, text="PIN-код защитит только вкладку «Настройки» (минимум 4 символа).", style="Muted.TLabel").pack(anchor="w", pady=(0, 8))
        ttk.Label(body, text="Новый PIN-код:").pack(anchor="w")
        self.e1 = ttk.Entry(body, textvariable=self.pin1_var, show="•", justify="center", font=("Segoe UI", 11, "bold"))
        self.e1.pack(fill="x", pady=(2, 8))

        ttk.Label(body, text="Повторите PIN-код:").pack(anchor="w")
        self.e2 = ttk.Entry(body, textvariable=self.pin2_var, show="•", justify="center", font=("Segoe UI", 11, "bold"))
        self.e2.pack(fill="x", pady=(2, 6))
        self.e1.bind("<Return>", lambda _e: self.e2.focus_set())
        self.e2.bind("<Return>", lambda _e: self._on_save())

        tk.Label(body, textvariable=self.err_var, bg=p["bg"], fg="#DC2626", font=("Segoe UI", 9, "bold"), anchor="w").pack(fill="x", pady=(0, 8))

        bf = ttk.Frame(body)
        bf.pack(side="bottom", fill="x")
        ttk.Button(bf, text="Отмена", command=self.destroy).pack(side="right")
        ttk.Button(bf, text="Сохранить PIN", style="Accent.TButton", command=self._on_save).pack(side="right", padx=(0, 8))

        self.update_idletasks()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w = max(420, self.winfo_reqwidth() + 24)
        h = max(295, self.winfo_reqheight() + 18)
        self.geometry(f"{w}x{h}+{max((sw - w) // 2, 0)}+{max((sh - h) // 2 - 20, 0)}")
        self.after(30, lambda: self.e1.focus_set())

    def _on_save(self):
        p1 = self.pin1_var.get().strip()
        p2 = self.pin2_var.get().strip()
        if len(p1) < 4:
            self.err_var.set("Введите минимум 4 символа (например, 4–6 цифр).")
            self.e1.focus_set()
            return
        if p1 != p2:
            self.err_var.set("PIN-коды не совпадают. Повторите ввод.")
            self.pin2_var.set("")
            self.e2.focus_set()
            return
        self.new_pin = p1
        self.destroy()



class TelegramLogDialog(tk.Toplevel):
    """Окно просмотра журнала последних отправок в Telegram (telegram_log.json)."""

    def __init__(self, parent: "KPDApplication"):
        super().__init__(parent)
        self.app = parent
        apply_window_icon(self)
        self.title("Журнал отправок в Telegram")
        p = parent._pal()
        self.configure(bg=p["bg"])
        self.transient(parent)
        self.grab_set()

        top = tk.Frame(self, bg=p["header_bg"], padx=16, pady=10)
        top.pack(side="top", fill="x")
        tk.Label(top, text="📜 Журнал отправок в Telegram", bg=p["header_bg"], fg=p["header_fg"], font=("Segoe UI", 12, "bold"), anchor="w").pack(fill="x")
        tk.Label(top, text="Фиксируются все успешные рассылки, чтобы админ и руководитель не дублировали сводки.", bg=p["header_bg"], fg="#CBD5E1", font=("Segoe UI", 9), anchor="w").pack(fill="x", pady=(2, 0))

        bf = ttk.Frame(self, padding=(14, 8, 14, 12))
        bf.pack(side="bottom", fill="x")
        ttk.Button(bf, text="Очистить журнал", command=self._clear_log).pack(side="left")
        ttk.Button(bf, text="Закрыть", style="Accent.TButton", command=self.destroy).pack(side="right")

        body = ttk.Frame(self, padding=(14, 10, 14, 4))
        body.pack(side="top", fill="both", expand=True)

        cols = ("ts", "kind", "period", "targets")
        self.tree = ttk.Treeview(body, columns=cols, show="headings", height=12)
        for cid, htxt, w_px, stretch, anc in (
            ("ts", "Дата и время", 118, False, "center"),
            ("kind", "Что отправлено", 165, False, "w"),
            ("period", "Период", 130, False, "center"),
            ("targets", "Получатели", 280, True, "w"),
        ):
            self.tree.heading(cid, text=htxt)
            self.tree.column(cid, width=w_px, minwidth=70, stretch=stretch, anchor=anc)
        vsb = ttk.Scrollbar(body, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        self._populate()
        self.update_idletasks()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w, h = min(780, max(sw - 80, 620)), min(470, max(sh - 100, 380))
        self.minsize(600, 360)
        self.geometry(f"{w}x{h}+{max((sw - w) // 2, 0)}+{max((sh - h) // 2 - 20, 0)}")

    def _populate(self):
        for iid in self.tree.get_children():
            self.tree.delete(iid)
        entries = list(reversed(self.app.telegram_log or []))
        if not entries:
            self.tree.insert("", "end", values=("—", "Отправок пока не было", "—", "—"))
            return
        for item in entries:
            self.tree.insert(
                "",
                "end",
                values=(
                    item.get("display_ts") or item.get("ts") or "",
                    item.get("kind") or "",
                    item.get("period") or "—",
                    ", ".join(item.get("targets") or []),
                ),
            )

    def _clear_log(self):
        if not self.app.telegram_log:
            return
        if not messagebox.askyesno("Очистить журнал?", "Удалить всю историю отправок в Telegram для текущего филиала?", parent=self):
            return
        self.app.telegram_log = []
        ka.save_telegram_log([])
        self._populate()
        self.app.show_toast("Журнал отправок очищен", kind="info")


class CloseMonthDialog(tk.Toplevel):
    """
    Мастер «Закрыть месяц» (5-шаговый чеклист с автопроверкой статусов):
      1. Проверка цифр и опечаток + сохранение
      2. Сборка и сохранение итогового Excel
      3. Отправка сводки и PNG в общий рабочий чат
      4. Отправка полного Excel руководителям
      5. Рассылка личных достижений мастерам в личку
    """

    def __init__(self, parent: "KPDApplication"):
        super().__init__(parent)
        self.app = parent
        self.period_name = parent.selected_period.get()
        self._manual_done = [tk.BooleanVar(value=False) for _ in range(5)]
        self._step_widgets = []

        apply_window_icon(self)
        self.title(f"Мастер «Закрыть месяц» — {self.period_name}")
        p = parent._pal()
        self.configure(bg=p["bg"])
        self.transient(parent)
        self.grab_set()

        self._build_ui()
        self._refresh_statuses()
        self.update_idletasks()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w, h = min(780, max(sw - 60, 680)), min(620, max(sh - 80, 520))
        self.minsize(660, 500)
        self.geometry(f"{w}x{h}+{max((sw - w) // 2, 0)}+{max((sh - h) // 2 - 20, 0)}")

    def _build_ui(self):
        p = self.app._pal()
        top = tk.Frame(self, bg=p["header_bg"], padx=16, pady=12)
        top.pack(side="top", fill="x")
        tk.Label(
            top,
            text=f"✓ Мастер «Закрыть месяц» — {self.period_name}",
            bg=p["header_bg"],
            fg=p["header_fg"],
            font=("Segoe UI", 12, "bold"),
            anchor="w",
        ).pack(fill="x")
        self.lbl_progress = tk.Label(
            top,
            text="",
            bg=p["header_bg"],
            fg="#CBD5E1",
            font=("Segoe UI", 9),
            anchor="w",
        )
        self.lbl_progress.pack(fill="x", pady=(2, 0))

        bf = ttk.Frame(self, padding=(14, 8, 14, 12))
        bf.pack(side="bottom", fill="x")
        self.app._make_icon_button(bf, "scroll", "Журнал отправок TG", lambda: TelegramLogDialog(self.app), fallback_icon="📜").pack(side="left", padx=(0, 8))
        self.app._make_icon_button(bf, "refresh", "Обновить статусы", self._refresh_statuses, fallback_icon="↻").pack(side="left")
        ttk.Button(bf, text="Готово / Закрыть", style="Accent.TButton", command=self.destroy).pack(side="right")

        body = ttk.Frame(self, padding=(14, 10, 14, 4))
        body.pack(side="top", fill="both", expand=True)

        step_specs = [
            (0, "1. Проверка данных и опечаток", "Проверить заполненность завершённых записей, отсутствие опечаток и сохранить цифры.", "Проверить и сохранить", self._run_step1),
            (1, "2. Сформировать итоговый Excel (.xlsx)", "Собрать и сохранить отчёт КПД в папку «Отчеты» (с записью в историю месяца).", "Сформировать Excel", self._run_step2),
            (2, "3. Отправить сводку и PNG в общий чат", "Опубликовать итоги месяца и PNG-карточку в рабочий чат салона.", "Отправить в чат...", self._run_step3),
            (3, "4. Отправить полный Excel руководителям", "Отправить готовый .xlsx с детализацией и премиями всем руководителям.", "Отправить руководителям", self._run_step4),
            (4, "5. Рассылка личных достижений мастерам", "Открыть персональные карточки и отправить каждому мастеру в личку Telegram.", "Личные карточки...", self._run_step5),
        ]

        for idx, title, desc, btn_lbl, cmd in step_specs:
            card = tk.Frame(body, bg=p["card_bg"], highlightbackground=p["card_border"], highlightthickness=1, padx=12, pady=9)
            card.pack(fill="x", pady=(0, 8))
            card.columnconfigure(1, weight=1)

            chk = ttk.Checkbutton(
                card,
                variable=self._manual_done[idx],
                command=self._update_progress_header,
                style="Card.TCheckbutton",
                cursor="hand2",
            )
            chk.grid(row=0, column=0, rowspan=2, sticky="n", padx=(0, 8), pady=2)

            lbl_t = tk.Label(card, text=title, bg=p["card_bg"], fg=p["fg_strong"], font=("Segoe UI", 10, "bold"), anchor="w")
            lbl_t.grid(row=0, column=1, sticky="ew")

            lbl_st = tk.Label(card, text=desc, bg=p["card_bg"], fg=p["muted"], font=("Segoe UI", 9), anchor="w", justify="left", wraplength=430)
            lbl_st.grid(row=1, column=1, sticky="ew", pady=(2, 0))

            btn = ttk.Button(card, text=btn_lbl, width=23, command=cmd)
            btn.grid(row=0, column=2, rowspan=2, sticky="e", padx=(10, 0))

            self._step_widgets.append({"card": card, "lbl_title": lbl_t, "lbl_status": lbl_st, "btn": btn})

    def _get_expected_xlsx(self) -> Path:
        eff_rep = get_reports_dir(self.app.settings)
        safe_p = re.sub(r"[^\w\-. ]+", "_", self.period_name).strip()
        return eff_rep / f"КПД сотрудников ({safe_p}).xlsx"

    def _refresh_statuses(self):
        p = self.app._pal()
        period = self.period_name
        act_m, _, _, skipped = self.app._get_active_masters_and_retention(period)
        skip_s = f" (в отпуске: {len(skipped)})" if skipped else ""
        comp, new_cl, missing = self.app._collect_manual_inputs(require_completed=True)
        warns = ka.validate_manual_inputs(
            act_m, period, comp, new_cl, services=self.app.services, prices=self.app.prices
        ) if (act_m and not missing) else []

        if not act_m:
            s1_ok, s1_txt, s1_col = False, "⚠ Все мастера отмечены галочкой «Отпуск».", p["bad_fg"]
        elif missing:
            s1_ok, s1_txt, s1_col = False, f"⚠ Не заполнены завершённые записи: {', '.join(missing[:4])}" + ("…" if len(missing) > 4 else ""), p["bad_fg"]
        elif warns:
            s1_ok, s1_txt, s1_col = False, f"⚠ Найдено предупреждений об опечатках ({len(warns)}): {warns[0]['message']}", p["warn_fg"]
        elif self.app.dirty_manual:
            s1_ok, s1_txt, s1_col = False, "Есть несохранённые цифры — нажмите «Проверить и сохранить».", p["title"]
        else:
            s1_ok, s1_txt, s1_col = True, f"✅ Все мастера заполнены ({len(act_m)} чел.{skip_s}), опечаток нет, данные сохранены.", p["good_fg"]
        self._set_step_state(0, s1_ok, s1_txt, s1_col)

        xlsx_p = self._get_expected_xlsx()
        if xlsx_p.exists():
            f_txt, _f_st = format_file_freshness(str(xlsx_p))
            s2_ok, s2_txt, s2_col = True, f"✅ Файл готов: {xlsx_p.name} ({f_txt})", p["good_fg"]
            self._step_widgets[1]["btn"].configure(text="Пересобрать Excel")
        else:
            s2_ok, s2_txt, s2_col = False, f"⏳ Файл «{xlsx_p.name}» ещё не создан.", p["muted"]
            self._step_widgets[1]["btn"].configure(text="Сформировать Excel")
        self._set_step_state(1, s2_ok, s2_txt, s2_col)

        last_chat = None
        for entry in reversed(self.app.telegram_log or []):
            if ka._norm_key(entry.get("period", "")) == ka._norm_key(period) and entry.get("kind") in ("Итоги месяца", "Итоги для чата"):
                if any("Рабочий чат" in t for t in (entry.get("targets") or [])):
                    last_chat = entry
                    break
        if last_chat:
            s3_ok, s3_txt, s3_col = True, f"✅ Отправлено {last_chat['display_ts']} → {', '.join(last_chat['targets'])}", p["good_fg"]
        else:
            s3_ok, s3_txt, s3_col = False, "⏳ Сводка итогов в рабочий чат за этот период ещё не отправлялась.", p["muted"]
        self._set_step_state(2, s3_ok, s3_txt, s3_col)

        mgrs = ka.get_contacts_by_role(self.app.telegram_contacts, "manager")
        last_mgr = None
        for entry in reversed(self.app.telegram_log or []):
            if ka._norm_key(entry.get("period", "")) == ka._norm_key(period):
                if any("Руководитель" in t and "+Excel" in t for t in (entry.get("targets") or [])) or entry.get("kind") == "Excel руководителям":
                    last_mgr = entry
                    break
        if last_mgr:
            s4_ok, s4_txt, s4_col = True, f"✅ Отправлено {last_mgr['display_ts']} → {', '.join(last_mgr['targets'])}", p["good_fg"]
        elif not mgrs:
            s4_ok, s4_txt, s4_col = False, "⚠ В справочнике Telegram пока не добавлены руководители.", p["warn_fg"]
        else:
            s4_ok, s4_txt, s4_col = False, f"⏳ Готово к отправке руководителям ({len(mgrs)} чел.).", p["muted"]
        self._set_step_state(3, s4_ok, s4_txt, s4_col)

        linked_cnt = sum(
            1 for m in act_m
            if ka.get_master_tg_chat_id(self.app.settings, m["short_name"], contacts=self.app.telegram_contacts)
        )
        last_dm = ka.get_last_telegram_send(self.app.telegram_log, kind="Личка мастерам", period=period)
        if last_dm:
            s5_ok, s5_txt, s5_col = True, f"✅ Рассылка выполнена {last_dm['display_ts']} ({', '.join(last_dm['targets'])})", p["good_fg"]
        else:
            s5_ok, s5_txt, s5_col = False, f"⏳ Привязано мастеров к Telegram: {linked_cnt} из {len(act_m)}.", p["muted"]
        self._set_step_state(4, s5_ok, s5_txt, s5_col)
        self._update_progress_header()

    def _set_step_state(self, idx: int, is_done: bool, text: str, fg_col: str):
        if is_done:
            self._manual_done[idx].set(True)
        self._step_widgets[idx]["lbl_status"].configure(text=text, fg=fg_col)

    def _update_progress_header(self):
        done = sum(1 for v in self._manual_done if v.get())
        tail = " — месяц полностью закрыт! 🎉" if done == 5 else " — идите по шагам сверху вниз."
        self.lbl_progress.configure(text=f"Выполнено шагов: {done} из 5{tail}")

    def _run_step1(self):
        comp, new_cl, missing = self.app._collect_manual_inputs(require_completed=True)
        if missing:
            messagebox.showwarning("Не все мастера заполнены", "Заполните «Завершённые записи» на главной вкладке для:\n• " + "\n• ".join(missing), parent=self)
            return
        act_m, _, _, _ = self.app._get_active_masters_and_retention(self.period_name)
        if not act_m:
            messagebox.showwarning("Все в отпуске", "Все мастера отмечены галочкой «Отпуск».", parent=self)
            return
        warns = ka.validate_manual_inputs(act_m, self.period_name, comp, new_cl, services=self.app.services, prices=self.app.prices)
        if warns:
            messagebox.showwarning("Проверьте опечатки", "Найдены возможные опечатки:\n• " + "\n• ".join(w["message"] for w in warns), parent=self)
            return
        self.app._save_manual_inputs_only(show_dialog=False, target_period=self.period_name)
        self.app.show_toast(f"Данные за «{self.period_name}» проверены и сохранены")
        self._refresh_statuses()

    def _run_step2(self):
        self.app._generate_report(ask_path=False)
        self._refresh_statuses()

    def _run_step3(self):
        self.app._open_telegram_send_dialog(preset_mode="work_chat", parent_override=self)
        self._refresh_statuses()

    def _run_step4(self):
        xlsx_p = self._get_expected_xlsx()
        if not xlsx_p.exists():
            if not messagebox.askyesno("Файл Excel ещё не создан", "Сначала сформировать итоговый Excel, а затем отправить его руководителям?", parent=self):
                return
            self.app._generate_report(ask_path=False)
            if not xlsx_p.exists():
                self._refresh_statuses()
                return
        self.app._send_full_excel_to_managers(str(xlsx_p), self.period_name, parent_dlg=self)
        self._refresh_statuses()

    def _run_step5(self):
        self.app._open_master_cards_dialog(parent_override=self)
        self._refresh_statuses()



class FeedbackDialog(tk.Toplevel):
    """
    Окно «Связаться с разработчиком» (обратная связь, идеи и сообщения об ошибках в Telegram):
      - Выбор типа обращения (идея / ошибка / вопрос)
      - Автоподстановка названия салона/филиала
      - Опциональное прикрепление тех. информации и файла kpd_app_error.log (с маскировкой секретов)
      - Отправка напрямую через настроенного Telegram-бота (если ID разработчика найден в справочнике)
        или мгновенный переход в диалог @imanuil с автокопированием текста в буфер обмена.
    """

    TOPIC_CHOICES = [
        ("idea", "bulb", "💡", "Идея / предложение"),
        ("bug", "bug", "🐞", "Сообщить об ошибке"),
        ("question", "question", "❓", "Вопрос по работе"),
    ]

    def __init__(self, parent: "KPDApplication"):
        super().__init__(parent)
        self.app = parent
        apply_window_icon(self)
        self.title(f"Связаться с разработчиком — {APP_DEVELOPER} ({APP_DEVELOPER_TG})")
        p = parent._pal()
        self.configure(bg=p["bg"])
        self.transient(parent)
        self.grab_set()

        self.topic_var = tk.StringVar(value="idea")
        salon = str(parent.settings.get("salon_name") or "").strip()
        branch = str(parent._get_active_branch_obj().get("name") or "").strip()
        default_sender = salon or (branch if branch and branch != "Основной филиал" else "")
        self.sender_var = tk.StringVar(value=default_sender)
        self.include_sys_var = tk.BooleanVar(value=True)

        self.error_log_path = APP_DIR / "kpd_app_error.log"
        self.has_error_log = self.error_log_path.is_file() and self.error_log_path.stat().st_size > 0
        self.attach_log_var = tk.BooleanVar(value=False)

        self._bot_token = parent._get_effective_tg_token()
        self._dev_target = self._find_developer_tg_target()

        self._build_ui()
        self._center_dialog()
        self.after(40, lambda: self.txt_msg.focus_set())

    def _find_developer_tg_target(self):
        """Ищет личный Telegram chat_id разработчика в telegram_contacts.json (для отправки через бота)."""
        contacts = list(self.app.telegram_contacts or [])
        dev_keywords = ("иман", "iman", "янтурин", "yanturin", "imanuil")
        # 1. Ищем контакт с именем разработчика (сначала среди руководителей, затем в любой роли)
        for role_pref in ("manager", None):
            for c in contacts:
                if role_pref and c.get("role") != role_pref:
                    continue
                nk = ka._norm_key(c.get("name", ""))
                cid = str(c.get("chat_id") or "").strip()
                if cid and any(kw in nk for kw in dev_keywords):
                    return {"name": c["name"], "chat_id": cid, "thread_id": str(c.get("thread_id") or "").strip()}
        # 2. Если руководитель в справочнике один — используем его (часто это владелец/разработчик)
        mgrs = ka.get_contacts_by_role(contacts, "manager")
        if len(mgrs) == 1 and str(mgrs[0].get("chat_id") or "").strip():
            return {
                "name": mgrs[0]["name"],
                "chat_id": str(mgrs[0]["chat_id"]).strip(),
                "thread_id": str(mgrs[0].get("thread_id") or "").strip(),
            }
        return None

    def _center_dialog(self):
        self.update_idletasks()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w = min(650, max(sw - 80, 540))
        h = min(560, max(sh - 100, 460))
        self.minsize(520, 440)
        self.geometry(f"{w}x{h}+{max((sw - w) // 2, 0)}+{max((sh - h) // 2 - 20, 0)}")

    def _on_topic_changed(self):
        if self.topic_var.get() == "bug" and self.has_error_log:
            self.attach_log_var.set(True)

    def _build_ui(self):
        p = self.app._pal()

        top = tk.Frame(self, bg=p["header_bg"], padx=16, pady=12)
        top.pack(side="top", fill="x")
        tk.Label(
            top,
            text=f"Связаться с разработчиком — {APP_DEVELOPER}",
            bg=p["header_bg"],
            fg=p["header_fg"],
            font=("Segoe UI", 12, "bold"),
            anchor="w",
        ).pack(fill="x")
        tk.Label(
            top,
            text=f"Предложения по улучшению, идеи новых функций или сообщения об ошибках • Telegram: {APP_DEVELOPER_TG}",
            bg=p["header_bg"],
            fg="#CBD5E1",
            font=("Segoe UI", 9),
            anchor="w",
        ).pack(fill="x", pady=(2, 0))

        # Нижняя панель кнопок (упаковывается ДО основного тела)
        bot_wrap = ttk.Frame(self, padding=(14, 6, 14, 12))
        bot_wrap.pack(side="bottom", fill="x")

        can_bot_send = bool(self._bot_token and self._dev_target)
        if can_bot_send:
            hint_ico_key, hint_fb = "bolt", "⚡"
            route_hint = f"Бот подключён — можно отправить напрямую в Telegram ({self._dev_target['name']}, ID {self._dev_target['chat_id']}) или открыть диалог {APP_DEVELOPER_TG}."
        else:
            hint_ico_key, hint_fb = "chat", "💬"
            route_hint = f"Откроется диалог {APP_DEVELOPER_TG} в Telegram, а полный текст автоматически скопируется в буфер обмена."
        hint_row = ttk.Frame(bot_wrap)
        hint_row.pack(fill="x", pady=(0, 8))
        hint_img = self.app._get_ui_icon(hint_ico_key, base_px=15)
        if hint_img is not None:
            lbl_h_ico = ttk.Label(hint_row, image=hint_img)
            lbl_h_ico.pack(side="left", anchor="n", padx=(0, 6), pady=(1, 0))
            self.app._ui_icon_bindings.append((lbl_h_ico, "lbl", hint_ico_key, 15, None))
            ttk.Label(hint_row, text=route_hint, style="Muted.TLabel", wraplength=575, justify="left").pack(side="left", fill="x", expand=True)
        else:
            ttk.Label(hint_row, text=f"{hint_fb} {route_hint}", style="Muted.TLabel", wraplength=600, justify="left").pack(side="left", fill="x", expand=True)

        bf = ttk.Frame(bot_wrap)
        bf.pack(fill="x")

        if can_bot_send:
            self.app._make_tg_button(
                bf, "Отправить через бота", self._send_via_bot, style="Accent.TButton"
            ).pack(side="left", padx=(0, 8))
            self.app._make_tg_button(
                bf, f"Открыть {APP_DEVELOPER_TG}", self._open_in_telegram
            ).pack(side="left", padx=(0, 8))
        else:
            self.app._make_tg_button(
                bf, f"Написать {APP_DEVELOPER_TG} в Telegram", self._open_in_telegram, style="Accent.TButton"
            ).pack(side="left", padx=(0, 8))

        self.app._make_icon_button(
            bf, "clipboard", "Скопировать", self._copy_only, fallback_icon="📋"
        ).pack(side="left")
        ttk.Button(bf, text="Закрыть", command=self.destroy).pack(side="right")

        body = ttk.Frame(self, padding=(14, 10, 14, 4))
        body.pack(side="top", fill="both", expand=True)

        # Тип обращения
        t_row = ttk.Frame(body)
        t_row.pack(fill="x", pady=(0, 8))
        ttk.Label(t_row, text="Тема:").pack(side="left", padx=(0, 8))
        for code, ico_key, fb_ico, clean_lbl in self.TOPIC_CHOICES:
            opt_f = ttk.Frame(t_row)
            opt_f.pack(side="left", padx=(0, 14))
            t_img = self.app._get_ui_icon(ico_key, base_px=16)
            if t_img is not None:
                ttk.Radiobutton(
                    opt_f,
                    text="",
                    variable=self.topic_var,
                    value=code,
                    command=self._on_topic_changed,
                ).pack(side="left")
                lbl_opt = ttk.Label(
                    opt_f,
                    image=t_img,
                    text=f" {clean_lbl}",
                    compound="left",
                    cursor="hand2",
                )
                lbl_opt.pack(side="left", padx=(1, 0))
                self.app._ui_icon_bindings.append((lbl_opt, "lbl", ico_key, 16, None))
                lbl_opt.bind("<Button-1>", lambda _e, c=code: (self.topic_var.set(c), self._on_topic_changed()))
            else:
                ttk.Radiobutton(
                    opt_f,
                    text=f"{fb_ico} {clean_lbl}",
                    variable=self.topic_var,
                    value=code,
                    command=self._on_topic_changed,
                ).pack(side="left")

        # От кого
        s_row = ttk.Frame(body)
        s_row.pack(fill="x", pady=(0, 8))
        ttk.Label(s_row, text="От кого (имя / салон):").pack(side="left", padx=(0, 8))
        ttk.Entry(s_row, textvariable=self.sender_var).pack(side="left", fill="x", expand=True)

        # Текст сообщения
        msg_box = ttk.LabelFrame(body, text="Ваше сообщение, идея или описание проблемы", padding=(8, 6))
        msg_box.pack(fill="both", expand=True, pady=(0, 8))

        self.txt_msg = tk.Text(
            msg_box,
            wrap="word",
            font=("Segoe UI", 10),
            bg=p["surface"],
            fg=p["fg"],
            insertbackground=p["fg"],
            relief="solid",
            bd=1,
            padx=10,
            pady=8,
            height=8,
        )
        vsb = ttk.Scrollbar(msg_box, orient="vertical", command=self.txt_msg.yview)
        self.txt_msg.configure(yscrollcommand=vsb.set)
        self.txt_msg.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        # Опции вложений
        opt_f = ttk.Frame(body)
        opt_f.pack(fill="x")
        ttk.Checkbutton(
            opt_f,
            text=f"Приложить тех. информацию ({APP_NAME} v {APP_VERSION}, ОС {platform.system()} {platform.release()})",
            variable=self.include_sys_var,
        ).pack(anchor="w", pady=1)

        log_lbl = (
            "Приложить файл лога ошибок (kpd_app_error.log)"
            if self.has_error_log
            else "Приложить лог ошибок (kpd_app_error.log не найден — ошибок не было)"
        )
        cb_log = ttk.Checkbutton(opt_f, text=log_lbl, variable=self.attach_log_var)
        cb_log.pack(anchor="w", pady=1)
        if not self.has_error_log:
            cb_log.configure(state="disabled")

    def _compose_message(self) -> str:
        raw_text = self.txt_msg.get("1.0", "end").strip()
        if not raw_text:
            return ""
        topic_map = {code: f"{fb_ico} {clean_lbl}" for code, _ik, fb_ico, clean_lbl in self.TOPIC_CHOICES}
        topic_lbl = topic_map.get(self.topic_var.get(), "Обратная связь")
        sender = " ".join(self.sender_var.get().strip().split())

        lines = [f"📩 ОБРАТНАЯ СВЯЗЬ — {APP_NAME} v {APP_VERSION}", f"Тема: {topic_lbl}"]
        if sender:
            lines.append(f"От: {sender}")
        lines.append("")
        lines.append(raw_text)

        if self.include_sys_var.get():
            branch_nm = str(self.app._get_active_branch_obj().get("name") or "")
            lines.append("")
            lines.append("— Техническая информация —")
            lines.append(
                f"Версия: {APP_NAME} v {APP_VERSION} | ОС: {platform.system()} {platform.release()} | "
                f"Python {platform.python_version()}" + (f" | Филиал: {branch_nm}" if branch_nm else "")
            )

        return ka.mask_secrets("\n".join(lines).strip())

    def _copy_only(self):
        msg = self._compose_message()
        if not msg:
            messagebox.showwarning("Пустое сообщение", "Напишите текст предложения или вопроса.", parent=self)
            self.txt_msg.focus_set()
            return
        self.app.clipboard_clear()
        self.app.clipboard_append(msg)
        self.app.update()
        self.app.show_toast("Текст обращения скопирован в буфер обмена")

    def _open_in_telegram(self):
        msg = self._compose_message()
        if msg:
            self.app.clipboard_clear()
            self.app.clipboard_append(msg)
            self.app.update()
            url_text = msg if len(msg) <= 1200 else (msg[:1180] + "...")
            url = f"{APP_DEVELOPER_TG_URL}?text={urllib.parse.quote(url_text)}"
            open_url_in_browser(url)
            self.app.status_text.set(f"Открыт диалог {APP_DEVELOPER_TG} в Telegram (текст также скопирован в буфер обмена).")
            self.app.show_toast(f"Открыт Telegram {APP_DEVELOPER_TG} (текст скопирован в буфер)")
            if self.attach_log_var.get() and self.has_error_log:
                messagebox.showinfo(
                    "Лог ошибок",
                    f"Диалог с {APP_DEVELOPER_TG} открыт.\n\nЕсли хотите приложить файл лога вручную, он находится здесь:\n{self.error_log_path}",
                    parent=self,
                )
        else:
            open_url_in_browser(APP_DEVELOPER_TG_URL)
            self.app.status_text.set(f"Открыт диалог с разработчиком ({APP_DEVELOPER_TG}).")

    def _send_via_bot(self):
        msg = self._compose_message()
        if not msg:
            messagebox.showwarning("Пустое сообщение", "Напишите текст предложения, идеи или описания проблемы.", parent=self)
            self.txt_msg.focus_set()
            return
        if not (self._bot_token and self._dev_target):
            self._open_in_telegram()
            return

        cid = self._dev_target["chat_id"]
        tid = self._dev_target.get("thread_id", "")
        try:
            self.config(cursor="wait")
            self.app.config(cursor="wait")
            self.update_idletasks()
            ka.tg_send_message(self._bot_token, cid, msg, thread_id=tid)
            if self.attach_log_var.get() and self.has_error_log:
                with tempfile.TemporaryDirectory() as tmpd:
                    safe_log = Path(tmpd) / "kpd_app_error.log"
                    raw_log = self.error_log_path.read_text(encoding="utf-8", errors="replace")
                    safe_log.write_text(ka.mask_secrets(raw_log), encoding="utf-8")
                    ka.tg_send_file(
                        self._bot_token,
                        cid,
                        str(safe_log),
                        caption=f"Лог ошибок {APP_NAME} v {APP_VERSION}",
                        as_photo=False,
                        thread_id=tid,
                    )
        except Exception as exc:
            if messagebox.askyesno(
                "Не удалось отправить через бота",
                f"Ошибка отправки через бота:\n{exc}\n\nОткрыть диалог {APP_DEVELOPER_TG} в Telegram напрямую (текст скопируется в буфер)?",
                parent=self,
            ):
                self._open_in_telegram()
            return
        finally:
            self.config(cursor="")
            self.app.config(cursor="")

        self.app.status_text.set(f"Обращение успешно отправлено разработчику ({self._dev_target['name']}) в Telegram!")
        self.app.show_toast("Спасибо! Сообщение отправлено разработчику")
        self.destroy()


class UpdateDialog(tk.Toplevel):
    """
    Окно информации о новой версии на GitHub и установки обновления в 1 клик.
    """

    def __init__(self, parent: "KPDApplication", info: dict):
        super().__init__(parent)
        self.app = parent
        self.info = dict(info)
        self._busy = False

        apply_window_icon(self)
        latest_v = self.info.get("latest_version") or ""
        self.title(f"Доступно обновление — {APP_NAME} v {latest_v}")
        p = parent._pal()
        self.configure(bg=p["bg"])
        self.transient(parent)
        self.grab_set()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

        self.progress_var = tk.DoubleVar(value=0.0)
        self.status_var = tk.StringVar(
            value="Перед установкой автоматически создастся резервная копия в Backups/. Ваши базы и настройки не изменятся."
        )

        self._build_ui()
        self._center_dialog()

    def _center_dialog(self):
        self.update_idletasks()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w = min(640, max(sw - 80, 520))
        h = min(520, max(sh - 100, 420))
        self.minsize(500, 400)
        self.geometry(f"{w}x{h}+{max((sw - w) // 2, 0)}+{max((sh - h) // 2 - 20, 0)}")

    def _on_close(self):
        if not self._busy:
            self.destroy()

    def _build_ui(self):
        p = self.app._pal()
        latest_v = self.info.get("latest_version") or "?"
        cur_v = self.info.get("current_version") or APP_VERSION
        pub_dt = self.info.get("published_at") or ""
        repo = self.info.get("repo") or ""

        top = tk.Frame(self, bg=p["header_bg"], padx=16, pady=12)
        top.pack(side="top", fill="x")
        tk.Label(
            top,
            text=f"Доступно обновление: {APP_NAME} v {latest_v}",
            bg=p["header_bg"],
            fg=p["header_fg"],
            font=("Segoe UI", 12, "bold"),
            anchor="w",
        ).pack(fill="x")
        sub_parts = [f"У вас сейчас: v {cur_v}"]
        if pub_dt:
            sub_parts.append(f"Дата релиза: {pub_dt}")
        if repo:
            sub_parts.append(f"GitHub: {repo}")
        tk.Label(
            top,
            text="  •  ".join(sub_parts),
            bg=p["header_bg"],
            fg="#CBD5E1",
            font=("Segoe UI", 9),
            anchor="w",
        ).pack(fill="x", pady=(2, 0))

        bot = ttk.Frame(self, padding=(14, 6, 14, 12))
        bot.pack(side="bottom", fill="x")

        self.pb = ttk.Progressbar(bot, mode="determinate", maximum=100.0, variable=self.progress_var)
        self.pb.pack(fill="x", pady=(0, 5))

        ttk.Label(bot, textvariable=self.status_var, style="Muted.TLabel", wraplength=590, justify="left").pack(anchor="w", pady=(0, 8))

        bf = ttk.Frame(bot)
        bf.pack(fill="x")

        can_auto_install = bool(self.info.get("download_url"))
        self.btn_install = self.app._make_icon_button(
            bf,
            "rocket",
            "Установить обновление",
            self._start_install,
            style="Accent.TButton",
            fallback_icon="🚀",
        )
        self.btn_install.pack(side="left", padx=(0, 8))
        if not can_auto_install:
            self.btn_install.configure(state="disabled")

        self.btn_open_gh = ttk.Button(
            bf,
            text="Открыть на GitHub",
            command=lambda: open_url_in_browser(self.info.get("html_url") or f"https://github.com/{repo}/releases"),
        )
        self.btn_open_gh.pack(side="left", padx=(0, 8))

        self.btn_skip = ttk.Button(bf, text="Пропустить эту версию", command=self._skip_version)
        self.btn_skip.pack(side="left")

        self.btn_later = ttk.Button(bf, text="Позже", command=self._on_close)
        self.btn_later.pack(side="right")

        body = ttk.Frame(self, padding=(14, 10, 14, 4))
        body.pack(side="top", fill="both", expand=True)

        notes_box = ttk.LabelFrame(body, text=f"Что нового в {self.info.get('release_name') or ('v ' + latest_v)}", padding=(8, 6))
        notes_box.pack(fill="both", expand=True)

        txt = tk.Text(
            notes_box,
            wrap="word",
            font=("Segoe UI", 10),
            bg=p["surface"],
            fg=p["fg"],
            relief="solid",
            bd=1,
            padx=12,
            pady=10,
        )
        vsb = ttk.Scrollbar(notes_box, orient="vertical", command=txt.yview)
        txt.configure(yscrollcommand=vsb.set)
        txt.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        notes_text = self.info.get("notes") or "Описание изменений не указано в релизе GitHub."
        txt.insert("1.0", notes_text)
        txt.configure(state="disabled")

    def _skip_version(self):
        latest_v = str(self.info.get("latest_version") or "").strip()
        if latest_v:
            up_cfg = dict(ka.DEFAULT_UPDATES)
            up_cfg.update(self.app.settings.get("updates") or {})
            up_cfg["skipped_version"] = latest_v
            self.app.settings["updates"] = up_cfg
            ka.save_settings(self.app.settings)
            self.app._dismiss_update_banner()
            self.app.show_toast(f"Версия v {latest_v} пропущена (напоминания скрыты)", kind="info")
        self.destroy()

    def _set_busy(self, busy: bool):
        self._busy = busy
        st = "disabled" if busy else "normal"
        for b in (self.btn_install, self.btn_skip, self.btn_later):
            try:
                b.configure(state=st)
            except Exception:
                pass
        try:
            self.config(cursor="wait" if busy else "")
        except Exception:
            pass

    def _start_install(self):
        if self._busy:
            return
        dl_url = self.info.get("download_url")
        if not dl_url:
            open_url_in_browser(self.info.get("html_url") or "")
            return

        if self.app.dirty_manual or self.app.dirty_services or self.app.dirty_settings:
            if not messagebox.askyesno(
                "Несохранённые изменения",
                "В программе есть несохранённые изменения. Перед установкой обновления лучше сохранить их.\n\nПродолжить установку без сохранения?",
                parent=self,
            ):
                return

        self._set_busy(True)
        self.progress_var.set(0.0)
        self.status_var.set("1/3. Создаю резервную копию данных в Backups/...")
        self.update_idletasks()

        try:
            ka.run_auto_backup(
                app_dir=self.app.current_branch_dir,
                settings=self.app.settings,
                reason="update",
                force=True,
            )
            self.app._refresh_auto_backup_status()
        except Exception:
            pass

        is_frozen = bool(getattr(sys, "frozen", False))
        asset_type = self.info.get("asset_type") or ("exe" if is_frozen else "zip")
        asset_name = self.info.get("asset_name") or ("update.exe" if asset_type == "exe" else "update.zip")

        def _worker():
            tmp_dir = Path(tempfile.mkdtemp(prefix="analitika_upd_"))
            dl_path = tmp_dir / asset_name
            try:
                def _on_prog(got, total):
                    if total > 0:
                        pct = min(95.0, (got / total) * 95.0)
                        kb_g, kb_t = got // 1024, max(1, total // 1024)
                        self.after(0, lambda p=pct, g=kb_g, t=kb_t: (
                            self.progress_var.set(p),
                            self.status_var.set(f"2/3. Скачивание обновления: {g} / {t} КБ..."),
                        ))
                    else:
                        kb_g = got // 1024
                        self.after(0, lambda g=kb_g: self.status_var.set(f"2/3. Скачивание обновления: {g} КБ..."))

                self.after(0, lambda: self.status_var.set("2/3. Подключаюсь к GitHub и скачиваю файлы..."))
                ka.download_update_file(dl_url, dl_path, progress_cb=_on_prog)

                self.after(0, lambda: (
                    self.progress_var.set(97.0),
                    self.status_var.set("3/3. Проверяю и устанавливаю обновление..."),
                ))

                if is_frozen:
                    bat_path = ka.prepare_exe_update_script(dl_path, Path(sys.executable), asset_type=asset_type)
                    self.after(0, lambda bp=bat_path: self._on_install_done_exe(bp))
                else:
                    updated_files = ka.apply_zip_update_py(dl_path, APP_DIR)
                    self.after(0, lambda uf=updated_files: self._on_install_done_py(uf))
            except Exception as exc:
                err_s = str(exc)
                self.after(0, lambda e=err_s: self._on_install_error(e))
            finally:
                if not is_frozen:
                    try:
                        shutil.rmtree(tmp_dir, ignore_errors=True)
                    except Exception:
                        pass

        threading.Thread(target=_worker, daemon=True).start()

    def _on_install_error(self, err_msg: str):
        self._set_busy(False)
        self.progress_var.set(0.0)
        self.status_var.set("Ошибка установки обновления.")
        messagebox.showerror(
            "Не удалось установить обновление",
            f"{err_msg}\n\nВаши файлы не пострадали. Вы можете открыть страницу релиза на GitHub и скачать архив вручную.",
            parent=self,
        )

    def _on_install_done_py(self, updated_files: list):
        self._set_busy(False)
        self.progress_var.set(100.0)
        latest_v = self.info.get("latest_version") or ""
        self.status_var.set(f"Готово! Обновлено файлов: {len(updated_files)} ({', '.join(updated_files)}).")
        self.app._dismiss_update_banner()
        if messagebox.askyesno(
            "Обновление установлено!",
            f"Аналитика обновлена до версии v {latest_v}.\n"
            f"Обновлено файлов: {len(updated_files)} ({', '.join(updated_files)}).\n"
            "Все настройки, услуги, история и контакты Telegram сохранены.\n\n"
            "Перезапустить программу прямо сейчас?",
            parent=self,
        ):
            self.destroy()
            self.app._restart_application()
        else:
            self.destroy()

    def _on_install_done_exe(self, bat_path: Path):
        self._set_busy(False)
        self.progress_var.set(100.0)
        latest_v = self.info.get("latest_version") or ""
        self.status_var.set(f"Обновление v {latest_v} готово к применению.")
        messagebox.showinfo(
            "Перезапуск для завершения обновления",
            f"Новая версия v {latest_v} скачана.\n\n"
            "Сейчас программа закроется, заменит Аналитика.exe и запустится снова автоматически.",
            parent=self,
        )
        self.app._save_window_state()
        try:
            creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
            subprocess.Popen(["cmd", "/c", str(bat_path)], cwd=str(APP_DIR), creationflags=creationflags)
        except Exception:
            os.startfile(str(bat_path))  # type: ignore[attr-defined]
        self.destroy()
        self.app.destroy()

class KPDApplication(_TK_BASE_CLS):
    TAB_MAIN = 0
    TAB_MOTIVATION = 1
    TAB_YEARLY = 2
    TAB_SERVICES = 3
    TAB_SETTINGS = 4
    TAB_HELP = 5
    TAB_ABOUT = 6
    TAB_HISTORY = 6

    # Единая геометрия колонок шапки и строк таблицы мастеров: (заголовок, minsize_px, weight, anchor)
    MASTER_TABLE_COLS = [
        ("Мастер", 130, 1, "w"),
        ("В .xls\nзаписей", 74, 0, "center"),
        ("Завершённых\nзаписей", 110, 0, "center"),
        ("Новые клиенты\n(факт)", 110, 0, "center"),
        ("Допы (₽)", 98, 0, "center"),
        ("КПД", 114, 0, "center"),
        ("Возвращ.", 104, 0, "center"),
        ("Отпуск", 58, 0, "center"),
    ]

    # Единая геометрия колонок универсальной вкладки «Услуги и КПД»
    SERVICES_TABLE_COLS = [
        ("☑", 34, 0, "center"),
        ("Категория", 112, 0, "center"),
        ("Название услуги (как в YCLIENTS)", 240, 1, "w"),
        ("В КПД", 54, 0, "center"),
        ("Коэфф.\nКПД", 68, 0, "center"),
        ("Допов\n(шт.)", 68, 0, "center"),
        ("Цена\nдопа (₽)", 84, 0, "center"),
        ("Удал.", 44, 0, "center"),
    ]

    def __init__(self):
        super().__init__()
        apply_window_icon(self)
        self.title(f"{APP_NAME}  v {APP_VERSION}")

        self.branches_cfg = ka.load_branches_config(APP_DIR)
        active_b = self._get_active_branch_obj()
        self.current_branch_dir = ka.apply_branch_paths(ka.get_branch_dir(APP_DIR, active_b))

        self.prices = ka.load_prices()
        self.services = ka.load_services(fallback_prices=self.prices)
        self.prices = ka.services_to_prices_dict(self.services)
        self.settings = ka.load_settings()
        self.telegram_contacts = ka.load_telegram_contacts(settings=self.settings)
        self.telegram_log = ka.load_telegram_log()
        self.new_clients_store = ka.load_new_clients_store()
        self.completed_store = ka.load_completed_records_store()
        self.skipped_masters_store = ka.load_skipped_masters_store()
        self.history_store = ka.load_history_store()

        self.theme_name = self.settings.get("theme", "light")
        if self.theme_name not in THEMES:
            self.theme_name = "light"
        self.branch_name_var = tk.StringVar(value=active_b["name"])
        self.theme_btn_var = tk.StringVar()

        self._svc_working = [dict(s) for s in self.services]
        self._svc_selected_keys = set()
        self.svc_search_var = tk.StringVar()
        self.svc_filter_var = tk.StringVar(value="Все")
        self.svc_bulk_action_var = tk.StringVar(value="Категория → Доп. услуга")
        self.svc_bulk_val_var = tk.StringVar(value="1")
        self.svc_count_var = tk.StringVar(value="")
        self.svc_sel_count_var = tk.StringVar(value="Выбрано: 0")
        self._unknown_services_in_xls = []

        self.dyn_filepath = tk.StringVar()
        self.ret_filepath = tk.StringVar()
        self.selected_period = tk.StringVar()
        self.selected_period.trace_add("write", lambda *_a: self._refresh_header_title())
        self.open_after_save = tk.BooleanVar(value=bool(self.settings.get("open_after_save", True)))
        self.backup_include_reports = tk.BooleanVar(value=False)
        self.backup_include_secrets = tk.BooleanVar(value=False)
        self.ab_enabled_var = tk.BooleanVar(value=True)
        self.ab_on_report_var = tk.BooleanVar(value=True)
        self.ab_interval_var = tk.StringVar(value="7")
        self.ab_max_copies_var = tk.StringVar(value="10")
        self.ab_status_var = tk.StringVar(value="")
        self.upd_enabled_var = tk.BooleanVar(value=True)
        self.upd_repo_var = tk.StringVar(value=ka.DEFAULT_GITHUB_REPO)
        self.upd_status_var = tk.StringVar(value="")
        self._pending_update_info = None
        self._update_check_running = False
        self._settings_unlocked = False
        self._saved_tg_token = ""
        self.tg_saved_token_hint_var = tk.StringVar(value="")
        self.sec_warn_excel_var = tk.BooleanVar(value=True)
        self.sec_pin_status_var = tk.StringVar(value="")
        self.sec_token_status_var = tk.StringVar(value="")

        self.salon_name_var = tk.StringVar()
        self.header_title_var = tk.StringVar()
        self.header_period_var = tk.StringVar()
        self.kpd_thr_var = tk.StringVar()
        self.kpd_good_var = tk.StringVar()
        self.ret_thr_var = tk.StringVar()
        self.ret_good_var = tk.StringVar()
        self.dl_dir_var = tk.StringVar()
        self.rep_dir_var = tk.StringVar()

        self.bon_enabled_var = tk.BooleanVar(value=False)
        self.bon_t1_kpd_var = tk.StringVar()
        self.bon_t1_pct_var = tk.StringVar()
        self.bon_t2_kpd_var = tk.StringVar()
        self.bon_t2_pct_var = tk.StringVar()
        self.bon_goods_pct_var = tk.StringVar()
        self.bon_lead_kpd_var = tk.StringVar()
        self.bon_lead_dopy_var = tk.StringVar()
        self.bon_ret_enabled_var = tk.BooleanVar(value=False)
        self.bon_ret_pct_var = tk.StringVar()
        self.bon_ret_amt_var = tk.StringVar()
        self.bon_goods_plan_enabled_var = tk.BooleanVar(value=False)
        self.bon_goods_min_sales_var = tk.StringVar()
        self.bon_goods_plan_amt_var = tk.StringVar()
        self.bon_team_goods_goal_var = tk.StringVar()
        self.bon_team_goods_amt_var = tk.StringVar()
        self.bon_team_dopy_goal_var = tk.StringVar()
        self.bon_team_dopy_amt_var = tk.StringVar()

        self.tg_enabled_var = tk.BooleanVar(value=False)
        self.tg_token_var = tk.StringVar()
        self.tg_chat_id_var = tk.StringVar()
        self.tg_thread_id_var = tk.StringVar()
        self.tg_send_png_var = tk.BooleanVar(value=True)
        self.tg_send_xlsx_var = tk.BooleanVar(value=False)
        self.tg_send_xlsx_mgr_var = tk.BooleanVar(value=True)
        self.tg_status_var = tk.StringVar(value="Токен пока не проверен.")
        self.tg_new_role_var = tk.StringVar(value="Руководитель")
        self.tg_new_name_var = tk.StringVar()
        self.tg_new_cid_var = tk.StringVar()
        self.tg_role_filter_var = tk.StringVar(value="Все роли")
        self.tg_roles_summary_var = tk.StringVar(value="")

        self.mot_preset_var = tk.StringVar(value="Все допы + PREMIUM")
        self.mot_sort_var = tk.StringVar(value="По количеству (шт.)")
        self.mot_base_var = tk.StringVar(value="Записи в .xls")
        self.mot_detail_var = tk.BooleanVar(value=True)
        self._mot_preset_label_to_id = {}
        self.mot_summary_var = tk.StringVar(value="Загрузите свежую выгрузку «Динамика по сотрудникам (.xls)» — здесь сразу появится сводка по допам для доски в стаффе.")
        self._mot_board_cache = None

        self.mot_goods_sort_var = tk.StringVar(value="По продажам (₽)")
        self.mot_goods_summary_var = tk.StringVar(value="Загрузите выгрузку «Динамика по сотрудникам (.xls)» — здесь появится сводка по продажам товаров (косметики) и прогресс планов.")
        self._mot_goods_cache = None

        self.yr_year_var = tk.StringVar(value="Все годы")
        self.yr_mode_var = tk.StringVar(value="Весь салон")
        self.yr_metric_var = tk.StringVar(value="КПД")
        self._yr_cache = None
        self._yr_chart_points = []
        self._yr_chart_plot_box = None
        self._yr_hover_idx = None
        self._toast_frame = None
        self._toast_after_id = None
        self.kpi_card_widgets = []

        self.new_excl_staff_var = tk.StringVar()
        self.new_alias_from_var = tk.StringVar()
        self.new_alias_to_var = tk.StringVar()
        self.new_ignored_var = tk.StringVar()

        self.banner_info_var = tk.StringVar()
        self.status_text = tk.StringVar(value="Выберите выгрузку «Динамика по сотрудникам (.xls)» для начала работы.")

        self.new_svc_cat = tk.StringVar(value="Доп. услуга")
        self.new_svc_name = tk.StringVar()
        self.new_svc_inc = tk.BooleanVar(value=True)
        self.new_svc_weight = tk.StringVar(value="1")
        self.new_svc_dopy = tk.StringVar(value="1")
        self.new_svc_price = tk.StringVar(value="0")

        # Отслеживание несохранённых изменений по вкладкам
        self._suspend_dirty = True
        self.dirty_manual = False
        self.dirty_services = False
        self.dirty_settings = False
        self._last_tab_index = 0
        self._suppress_tab_guard = False
        self._active_period = ""

        self.periods = []
        self.all_masters = []
        self.masters = []
        self.all_retention_data = None
        self.retention_data = None
        self.retention_map = {}
        self.prev_period_name = None
        self.prev_metrics = {}

        self._sync_settings_vars()

        # Виджеты строк мастеров
        self.master_rows_ui = []
        # Строки редактора услуг и цен: list of dicts {is_premium, fixed_key, name_var, price_var, frame}
        self.price_rows_ui = []

        self._tg_icon_18 = None
        self._tg_icon_16 = None
        try:
            self._tg_icon_18 = tk.PhotoImage(data=TELEGRAM_ICON_18_B64)
            self._tg_icon_16 = tk.PhotoImage(data=TELEGRAM_ICON_16_B64)
        except Exception:
            self._tg_icon_18 = None
            self._tg_icon_16 = None
        self._dpi_scale = get_widget_dpi_scale(self)
        self._ui_icon_cache = {}
        self._ui_icon_bindings = []
        self._setup_styles()
        self._build_ui()
        self._setup_universal_clipboard_bindings()
        self._attach_settings_dirty_traces()
        self.protocol("WM_DELETE_WINDOW", self._on_app_close)
        self._restore_or_center_window()
        self._last_focus_check_ts = 0.0
        self._loaded_dyn_sig = None
        self._loaded_ret_sig = None
        self._pending_fresh_files = {}
        self._dismissed_fresh_sigs = set()
        self.bind("<FocusIn>", self._on_window_focus_in, add="+")
        self.bind_all("<F5>", self._on_hotkey_f5, add="+")
        self._drop_queue = collections.deque()
        self._last_drop_sig = ((), 0.0)
        self._dnd_enabled = False
        self._dnd_mode = "none"
        self._init_drag_and_drop()
        self._auto_discover_files()
        self._suspend_dirty = False
        if not self.settings.get("first_run_completed", False):
            self.after(150, lambda: self._open_setup_wizard(is_first_run=True))
        else:
            self.after(800, lambda: self._run_auto_backup(reason="startup", silent=True))
            self.after(2000, lambda: self._check_updates_async(manual=False))

    def report_callback_exception(self, exc, val, tb):
        err_text = ka.mask_secrets("".join(traceback.format_exception(exc, val, tb)))
        safe_val = ka.mask_secrets(str(val))
        log_path = APP_DIR / "kpd_app_error.log"
        try:
            log_path.write_text(err_text, encoding="utf-8")
        except Exception:
            pass
        messagebox.showerror(
            "Ошибка в приложении",
            f"Произошла ошибка:\n{safe_val}\n\nПодробности записаны в файл:\n{log_path}",
        )

    def _pal(self) -> dict:
        return THEMES.get(getattr(self, "theme_name", "light"), THEMES["light"])

    def _get_active_branch_obj(self) -> dict:
        active_id = self.branches_cfg.get("active_branch", "default")
        for b in (self.branches_cfg.get("branches") or []):
            if b["id"] == active_id:
                return b
        return {"id": "default", "name": "Основной филиал", "dir": "."}

    def _setup_styles(self):
        style = ttk.Style(self)
        p = self._pal()
        using_sv = False
        if _HAS_SV_TTK and _sv_ttk is not None:
            try:
                _sv_ttk.set_theme("dark" if self.theme_name == "dark" else "light")
                using_sv = True
            except Exception:
                using_sv = False
        if not using_sv:
            available = style.theme_names()
            if self.theme_name == "dark":
                if "clam" in available:
                    style.theme_use("clam")
            else:
                for preferred in ("vista", "winnative", "clam"):
                    if preferred in available:
                        style.theme_use(preferred)
                        break

        base_font = ("Segoe UI", 10)
        bold_font = ("Segoe UI", 10, "bold")
        title_font = ("Segoe UI", 13, "bold")
        hint_font = ("Segoe UI", 8)

        for fname in ("TkDefaultFont", "TkTextFont", "TkHeadingFont", "TkMenuFont"):
            try:
                tkfont.nametofont(fname).configure(family="Segoe UI", size=10)
            except Exception:
                pass

        style.configure("TFrame", background=p["bg"])
        style.configure("White.TFrame", background=p["surface"])
        style.configure("TLabel", background=p["bg"], foreground=p["fg"], font=base_font)
        style.configure("White.TLabel", background=p["surface"], foreground=p["fg"], font=base_font)
        style.configure("WhiteBold.TLabel", background=p["surface"], foreground=p["fg_strong"], font=bold_font)
        style.configure("Muted.TLabel", background=p["bg"], foreground=p["muted"], font=hint_font)
        style.configure("WhiteMuted.TLabel", background=p["surface"], foreground=p["muted_alt"], font=base_font)
        style.configure("Title.TLabel", background=p["bg"], foreground=p["title"], font=title_font)
        style.configure("HeaderPeriod.TLabel", background=p["bg"], foreground=p["muted"], font=base_font)
        style.configure("TLabelframe", background=p["bg"])
        style.configure("TLabelframe.Label", background=p["bg"], foreground=p["title"], font=bold_font)
        style.configure("TCheckbutton", background=p["bg"], foreground=p["fg"], font=base_font)
        for st_name, st_bg, st_font in (
            ("Surface.TCheckbutton", p["surface"], base_font),
            ("Zebra.TCheckbutton", p["zebra"], base_font),
            ("Card.TCheckbutton", p["card_bg"], base_font),
            ("SmallSurface.TCheckbutton", p["surface"], ("Segoe UI", 9)),
            ("SmallZebra.TCheckbutton", p["zebra"], ("Segoe UI", 9)),
        ):
            style.configure(st_name, background=st_bg, foreground=p["fg"], font=st_font)
            style.map(
                st_name,
                background=[("active", st_bg), ("selected", st_bg), ("disabled", st_bg)],
                foreground=[("active", p["fg_strong"]), ("disabled", p["muted"])],
            )
        style.configure("TRadiobutton", background=p["bg"], foreground=p["fg"], font=base_font)
        style.configure("TNotebook", background=p["bg"])
        if using_sv:
            # В теме Windows 11 (sv-ttk) жирный шрифт и большой padding на TNotebook.Tab
            # обрезают последние буквы в подписях вкладок — оставляем обычный шрифт и аккуратный отступ.
            style.configure("TNotebook.Tab", font=("Segoe UI", 9), padding=(12, 6))
            style.configure("Accent.TButton", font=bold_font)
            style.configure("Treeview", background=p["surface"], fieldbackground=p["surface"], foreground=p["fg"])
            style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"))
            style.map("Treeview", background=[("selected", p["accent_bg"])], foreground=[("selected", p["accent_fg"])])
        elif self.theme_name == "dark":
            style.configure("TNotebook.Tab", padding=(14, 7), font=bold_font)
            style.configure("Accent.TButton", font=bold_font, padding=(16, 8))
            style.configure("TButton", padding=(10, 5))
            style.configure("TNotebook", borderwidth=0)
            style.configure("TNotebook.Tab", background=p["tab_bg"], foreground=p["tab_fg"])
            style.map("TNotebook.Tab", background=[("selected", p["tab_sel_bg"])], foreground=[("selected", p["tab_sel_fg"])])
            style.configure("TButton", background=p["btn_bg"], foreground=p["btn_fg"], bordercolor=p["chart_border"])
            style.map("TButton", background=[("active", p["btn_active"])], foreground=[("disabled", p["muted"])])
            style.configure("Accent.TButton", background=p["accent_bg"], foreground=p["accent_fg"], bordercolor=p["accent_bg"])
            style.map("Accent.TButton", background=[("active", p["accent_active"])])
            style.configure("TEntry", fieldbackground=p["input_bg"], foreground=p["input_fg"], insertcolor=p["input_fg"])
            style.map("TEntry", fieldbackground=[("readonly", p["surface"])], foreground=[("readonly", p["fg"])])
            style.configure("TCombobox", fieldbackground=p["input_bg"], foreground=p["input_fg"], background=p["btn_bg"], arrowcolor=p["fg"])
            style.map("TCombobox", fieldbackground=[("readonly", p["input_bg"])], foreground=[("readonly", p["input_fg"])])
            style.configure("TCheckbutton", indicatorbackground=p["input_bg"], indicatorforeground=p["accent_bg"])
            style.map("TCheckbutton", background=[("active", p["bg"])], foreground=[("active", p["fg_strong"])])
            for st_name in (
                "Surface.TCheckbutton", "Zebra.TCheckbutton", "Card.TCheckbutton",
                "SmallSurface.TCheckbutton", "SmallZebra.TCheckbutton",
            ):
                style.configure(st_name, indicatorbackground=p["input_bg"], indicatorforeground=p["accent_bg"])
            style.configure("Treeview", background=p["surface"], fieldbackground=p["surface"], foreground=p["fg"])
            style.configure("Treeview.Heading", background=p["header_bg"], foreground=p["header_fg"], font=("Segoe UI", 9, "bold"))
            style.map("Treeview", background=[("selected", p["accent_bg"])], foreground=[("selected", p["accent_fg"])])
            style.configure("Vertical.TScrollbar", background=p["btn_bg"], troughcolor=p["bg"], arrowcolor=p["fg"])
        else:
            style.configure("TNotebook.Tab", padding=(14, 7), font=bold_font)
            style.configure("Accent.TButton", font=bold_font, padding=(16, 8))
            style.configure("TButton", padding=(10, 5))
            style.configure("Treeview", background="#FFFFFF", fieldbackground="#FFFFFF", foreground="#1F2937")
            style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"))

        self.configure(bg=p["bg"])
        # Отключаем случайную смену значения в закрытых выпадающих списках (ttk.Combobox) колёсиком мыши,
        # чтобы при прокрутке страниц и таблиц роли/категории не сбивались
        for _wheel_seq in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            try:
                self.unbind_class("TCombobox", _wheel_seq)
            except Exception:
                pass
        self._update_theme_button()

    def _center_window(self):
        self.update_idletasks()
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        req_w = self.winfo_reqwidth()
        req_h = self.winfo_reqheight()

        # Берём достаточный размер под всё содержимое (с учётом DPI-масштабирования),
        # но не выходим за пределы экрана и панели задач
        w = min(max(req_w + 24, 1180), max(sw - 60, 920))
        h = min(max(req_h + 24, 820), max(sh - 80, 620))

        self.minsize(min(880, w), min(620, h))
        x = max((sw - w) // 2, 0)
        y = max((sh - h) // 2 - 20, 0)
        self.geometry(f"{w}x{h}+{x}+{y}")

    def _restore_or_center_window(self):
        self._center_window()
        geom = str(self.settings.get("window_geometry") or "").strip()
        is_max = bool(self.settings.get("window_maximized", False))
        if geom:
            m = re.match(r"^(\d+)x(\d+)\+(-?\d+)\+(-?\d+)$", geom)
            if m:
                w, h, x, y = int(m.group(1)), int(m.group(2)), int(m.group(3)), int(m.group(4))
                sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
                if 760 <= w <= sw + 40 and 540 <= h <= sh + 40 and -40 <= x <= sw - 120 and -20 <= y <= sh - 100:
                    self.geometry(f"{w}x{h}+{x}+{y}")
        if is_max:
            try:
                if sys.platform.startswith("win"):
                    self.after(30, lambda: self.state("zoomed"))
                else:
                    self.attributes("-zoomed", True)
            except Exception:
                pass

    def _save_window_state(self):
        try:
            st = str(self.state()).lower()
            is_max = (st == "zoomed")
            self.settings["window_maximized"] = is_max
            if not is_max:
                g = self.geometry()
                if re.match(r"^\d+x\d+\+-?\d+\+-?\d+$", str(g)):
                    self.settings["window_geometry"] = g
            ka.save_settings(self.settings)
        except Exception:
            pass

    def _build_ui(self):
        p = self._pal()
        header = ttk.Frame(self, padding=(16, 10, 16, 6))
        self.top_header = header
        header.pack(side="top", fill="x")
        self._refresh_header_title()
        left_hdr = ttk.Frame(header)
        left_hdr.pack(side="left")
        ttk.Label(left_hdr, textvariable=self.header_title_var, style="Title.TLabel").pack(side="left")
        ttk.Label(left_hdr, textvariable=self.header_period_var, style="HeaderPeriod.TLabel").pack(side="left", padx=(8, 0), pady=(2, 0))

        right_hdr = ttk.Frame(header)
        right_hdr.pack(side="right")
        ttk.Label(right_hdr, text="Филиал:", style="Muted.TLabel").pack(side="left", padx=(0, 4))
        self.branch_combo = ttk.Combobox(right_hdr, textvariable=self.branch_name_var, state="readonly", width=18)
        self.branch_combo.pack(side="left", padx=(0, 4))
        self.branch_combo.bind("<<ComboboxSelected>>", self._on_branch_combo_selected)
        self._refresh_branch_combo()
        self._make_icon_button(right_hdr, "settings", "", self._open_branches_dialog, fallback_icon="⚙", width=3).pack(side="left", padx=(0, 8))
        self.btn_theme = ttk.Button(right_hdr, width=11, command=self._toggle_theme)
        self.btn_theme.pack(side="left")
        self._update_theme_button()

        self.status_bar = tk.Frame(self, bg=p["status_bg"])
        self.status_bar.pack(fill="x", side="bottom")
        self.lbl_status_main = tk.Label(self.status_bar, textvariable=self.status_text, bg=p["status_bg"], fg=p["status_fg"], font=("Segoe UI", 9), anchor="w", padx=14, pady=5)
        self.lbl_status_main.pack(side="left", fill="x", expand=True)
        self.lbl_status_ver = tk.Label(
            self.status_bar,
            text=f"Разработчик: {APP_DEVELOPER} ({APP_DEVELOPER_TG})",
            bg=p["status_bg"],
            fg=p["status_ver"],
            font=("Segoe UI", 9),
            anchor="e",
            padx=14,
            pady=5,
            cursor="hand2",
        )
        self.lbl_status_ver.pack(side="right")
        self.lbl_status_ver.bind("<Button-1>", lambda _e: self._open_feedback_dialog())
        self.lbl_status_ver.bind("<Enter>", lambda _e: self.lbl_status_ver.config(font=("Segoe UI", 9, "underline"), fg=self._pal()["link_fg"]))
        self.lbl_status_ver.bind("<Leave>", lambda _e: self.lbl_status_ver.config(font=("Segoe UI", 9), fg=self._pal()["status_ver"]))

        # Верхняя тонкая разделительная линия под шапкой
        self.hdr_sep = tk.Frame(self, height=1, bg=p["sidebar_border"])
        self.hdr_sep.pack(side="top", fill="x")

        # Современное боковое меню + рабочая область страниц
        self.notebook = SidebarPageHost(self, palette_getter=self._pal, version_text=f"{APP_NAME}  v {APP_VERSION}")
        self.notebook.pack(side="top", fill="both", expand=True)

        # Плашка автоподхвата свежих .xls при возврате в окно (видна поверх любой вкладки)
        self.fresh_banner_holder = tk.Frame(self.notebook.content_area, bg=p["bg"])
        self.fresh_banner = tk.Frame(
            self.fresh_banner_holder,
            bg=p["fresh_bg"],
            highlightbackground=p["toast_ok_border"],
            highlightthickness=1,
            padx=12,
            pady=6,
        )
        self.fresh_banner.pack(fill="x", padx=14, pady=(8, 0))
        self.lbl_fresh_banner = tk.Label(
            self.fresh_banner,
            text="",
            bg=p["fresh_bg"],
            fg=p["fresh_fg"],
            font=("Segoe UI", 9, "bold"),
            anchor="w",
            justify="left",
        )
        self.lbl_fresh_banner.pack(side="left", fill="x", expand=True)
        ttk.Button(self.fresh_banner, text="×", width=3, command=self._dismiss_fresh_xls_banner).pack(side="right", padx=(6, 0))
        self._make_icon_button(
            self.fresh_banner,
            "bolt",
            "Загрузить в 1 клик",
            self._apply_pending_fresh_xls,
            style="Accent.TButton",
            fallback_icon="⚡",
        ).pack(side="right", padx=(8, 0))

        # Плашка доступного обновления с GitHub (появляется сверху при обнаружении новой версии)
        self.update_banner_holder = tk.Frame(self.notebook.content_area, bg=p["bg"])
        self.update_banner = tk.Frame(
            self.update_banner_holder,
            bg=p["banner_bg"],
            highlightbackground=p["banner_border"],
            highlightthickness=1,
            padx=12,
            pady=6,
        )
        self.update_banner.pack(fill="x", padx=14, pady=(8, 0))
        self.lbl_update_banner = tk.Label(
            self.update_banner,
            text="",
            bg=p["banner_bg"],
            fg=p["banner_fg"],
            font=("Segoe UI", 9, "bold"),
            anchor="w",
            justify="left",
        )
        self.lbl_update_banner.pack(side="left", fill="x", expand=True)
        ttk.Button(self.update_banner, text="×", width=3, command=self._dismiss_update_banner).pack(side="right", padx=(6, 0))
        self._make_icon_button(
            self.update_banner,
            "rocket",
            "Подробнее / Обновить",
            self._open_pending_update_dialog,
            style="Accent.TButton",
            fallback_icon="🚀",
        ).pack(side="right", padx=(8, 0))

        self.tab_main = ttk.Frame(self.notebook.content_area, padding=(14, 10, 14, 10))
        self.tab_motivation = ttk.Frame(self.notebook.content_area, padding=(14, 10, 14, 10))
        self.tab_yearly = ttk.Frame(self.notebook.content_area, padding=(14, 10, 14, 10))
        self.tab_prices = ttk.Frame(self.notebook.content_area, padding=(14, 10, 14, 10))
        self.tab_settings = ttk.Frame(self.notebook.content_area, padding=(14, 10, 14, 10))
        self.tab_help = ttk.Frame(self.notebook.content_area, padding=(14, 10, 14, 10))
        self.tab_history = ttk.Frame(self.notebook.content_area, padding=(14, 10, 14, 10))

        self.BASE_TAB_TITLES = {
            self.TAB_MAIN: "Отчет и КПД",
            self.TAB_MOTIVATION: "Мотивация",
            self.TAB_YEARLY: "Динамика за год",
            self.TAB_SERVICES: "Услуги и КПД",
            self.TAB_SETTINGS: "Настройки",
            self.TAB_HELP: "Справка (YCLIENTS)",
            self.TAB_HISTORY: "О программе",
        }
        sidebar_specs = [
            (self.tab_main,       self.TAB_MAIN,       "main",       "📊", False),
            (self.tab_motivation, self.TAB_MOTIVATION, "motivation", "🏆", False),
            (self.tab_yearly,     self.TAB_YEARLY,     "yearly",     "📈", False),
            (self.tab_prices,     self.TAB_SERVICES,   "services",   "✂",  False),
            (self.tab_settings,   self.TAB_SETTINGS,   "settings",   "⚙",  False),
            (self.tab_help,       self.TAB_HELP,       "help",       "📘", True),
            (self.tab_history,    self.TAB_HISTORY,    "history",    "ℹ",  True),
        ]
        for tab_frame, tab_id, ico_key, fallback_ch, is_bottom in sidebar_specs:
            self.notebook.add(
                tab_frame,
                text=self.BASE_TAB_TITLES[tab_id],
                icon=fallback_ch,
                bottom=is_bottom,
                icon_key=ico_key,
                icon_image=load_sidebar_icon_image(ico_key, scale=self.notebook._dpi_scale),
            )

        ensure_sidebar_apple_icons_async(self, self._on_apple_icon_ready)
        self.notebook.bind("<<NotebookTabChanged>>", self._on_tab_changed)

        self._build_main_tab()
        self._build_motivation_tab()
        self._build_yearly_tab()
        self._build_prices_tab()
        self._build_settings_tab()
        self._build_help_tab()
        self._build_history_tab()

    def show_toast(self, message: str, kind: str = "success", duration_ms: int = 2800):
        """Показывает ненавязчивую всплывающую плашку (тост) в правом нижнем углу вместо окна «ОК»."""
        try:
            if self._toast_after_id is not None:
                self.after_cancel(self._toast_after_id)
                self._toast_after_id = None
            if self._toast_frame is not None and self._toast_frame.winfo_exists():
                self._toast_frame.destroy()
        except Exception:
            pass

        p = self._pal()
        palette_map = {
            "success": (p["toast_ok_bg"], p["toast_ok_fg"], p["toast_ok_border"], "✓"),
            "warning": (p["toast_warn_bg"], p["toast_warn_fg"], p["toast_warn_border"], "⚠"),
            "info": (p["toast_info_bg"], p["toast_info_fg"], p["toast_info_border"], "ℹ"),
        }
        bg, fg, bdr, ico = palette_map.get(kind, palette_map["info"])

        tf = tk.Frame(self, bg=bg, highlightbackground=bdr, highlightthickness=1, padx=14, pady=9, cursor="hand2")
        lbl = tk.Label(
            tf,
            text=f"{ico}  {message}",
            bg=bg,
            fg=fg,
            font=("Segoe UI", 9, "bold"),
            justify="left",
            wraplength=420,
        )
        lbl.pack()

        def _dismiss(_e=None):
            try:
                if self._toast_after_id is not None:
                    self.after_cancel(self._toast_after_id)
                    self._toast_after_id = None
                if self._toast_frame is not None and self._toast_frame.winfo_exists():
                    self._toast_frame.destroy()
                    self._toast_frame = None
            except Exception:
                pass

        tf.bind("<Button-1>", _dismiss)
        lbl.bind("<Button-1>", _dismiss)
        tf.place(relx=1.0, rely=1.0, x=-18, y=-38, anchor="se")
        tf.lift()
        self._toast_frame = tf
        self._toast_after_id = self.after(max(1200, int(duration_ms)), _dismiss)

    def _file_sig(self, filepath: str):
        fp = str(filepath or "").strip()
        if not fp or not os.path.isfile(fp):
            return None
        try:
            st = os.stat(fp)
            return (str(Path(fp).resolve()), round(st.st_mtime, 1), st.st_size)
        except OSError:
            return None

    def _on_window_focus_in(self, event=None):
        if event is not None and event.widget is not self:
            return
        now = time.monotonic()
        if now - getattr(self, "_last_focus_check_ts", 0.0) < 1.5:
            return
        self._last_focus_check_ts = now
        self.after(200, self._check_for_newer_xls_on_focus)

    def _check_for_newer_xls_on_focus(self):
        if not self.winfo_exists():
            return
        try:
            dl_dir = get_downloads_dir(self.settings)
            latest = ka.find_latest_yclients_files([dl_dir])
        except Exception:
            return

        pending = {}
        cur_dyn_sig = self._loaded_dyn_sig or self._file_sig(self.dyn_filepath.get())
        cur_ret_sig = self._loaded_ret_sig or self._file_sig(self.ret_filepath.get())

        for kind, cur_sig in (("dynamics", cur_dyn_sig), ("retention", cur_ret_sig)):
            cand = latest.get(kind)
            if not cand:
                continue
            cand_sig = self._file_sig(str(cand))
            if not cand_sig or cand_sig in self._dismissed_fresh_sigs:
                continue
            if cur_sig is None:
                if time.time() - cand_sig[1] <= 86400:
                    pending[kind] = (str(cand), cand_sig)
            else:
                if cand_sig != cur_sig and cand_sig[1] > cur_sig[1] + 2.0:
                    pending[kind] = (str(cand), cand_sig)

        if not pending:
            return

        self._pending_fresh_files = pending
        parts = []
        if "dynamics" in pending:
            fp, _ = pending["dynamics"]
            ft, _ = format_file_freshness(fp)
            parts.append(f"Динамика: {Path(fp).name} ({ft})")
        if "retention" in pending:
            fp, _ = pending["retention"]
            ft, _ = format_file_freshness(fp)
            parts.append(f"Возвращаемость: {Path(fp).name} ({ft})")

        p = self._pal()
        self.fresh_banner_holder.configure(bg=p["bg"])
        self.fresh_banner.configure(bg=p["fresh_bg"], highlightbackground=p["toast_ok_border"])
        self.lbl_fresh_banner.configure(
            text="⚡ Найден новый файл в «Загрузках» — " + "  |  ".join(parts),
            bg=p["fresh_bg"],
            fg=p["fresh_fg"],
        )
        if not self.fresh_banner_holder.winfo_ismapped():
            cur_page = self.notebook._pages[self.notebook.select()]
            self.fresh_banner_holder.pack(in_=self.notebook.content_area, side="top", fill="x", before=cur_page)

    def _apply_pending_fresh_xls(self):
        pending = dict(self._pending_fresh_files or {})
        self._pending_fresh_files = {}
        self.fresh_banner_holder.pack_forget()
        loaded = []
        if "retention" in pending:
            fp, _ = pending["retention"]
            if os.path.isfile(fp):
                self._load_retention_file(fp, silent=False)
                loaded.append("Возвращаемость")
        if "dynamics" in pending:
            fp, _ = pending["dynamics"]
            if os.path.isfile(fp):
                self._load_dynamics_file(fp, silent=False)
                loaded.append("Динамика")
        if loaded:
            self.show_toast("Загружены свежие выгрузки: " + ", ".join(loaded))

    def _dismiss_fresh_xls_banner(self):
        for _k, (_fp, sig) in (self._pending_fresh_files or {}).items():
            self._dismissed_fresh_sigs.add(sig)
        self._pending_fresh_files = {}
        self.fresh_banner_holder.pack_forget()

    def _open_close_month_wizard(self):
        period_name = self.selected_period.get()
        if not self.masters or not period_name:
            messagebox.showwarning("Нет данных", "Сначала загрузите выгрузку «Динамика по сотрудникам (.xls)».")
            return
        CloseMonthDialog(self)

    def _record_tg_send(self, kind: str, period: str, targets: list, details: str = ""):
        if not targets:
            return
        self.telegram_log = ka.append_telegram_log(
            kind=kind,
            period=period,
            targets=targets,
            details=details,
            log_entries=self.telegram_log,
        )

    def _build_tg_last_send_bar(self, parent, kind: str, period: str):
        p = self._pal()
        txt, is_today = ka.format_last_tg_send_hint(self.telegram_log, kind=kind, period=period)
        bg = p["warn_bg"] if is_today else p["status_bg"]
        fg = p["warn_fg"] if is_today else p["status_fg"]
        bar = tk.Frame(parent, bg=bg, padx=10, pady=4)
        lbl = tk.Label(bar, text=txt, bg=bg, fg=fg, font=("Segoe UI", 8, "bold" if is_today else "normal"), anchor="w")
        lbl.pack(fill="x")
        return bar, lbl

    def _on_hotkey_f5(self, _event=None):
        if self.focus_get() is None:
            return None
        top = self.focus_get().winfo_toplevel()
        if top is not self:
            return None
        self._load_latest_from_downloads()
        return "break"

    def _on_hotkey_save(self):
        cur = self.notebook.index(self.notebook.select())
        if cur == self.TAB_MAIN:
            self._save_manual_inputs_only(show_dialog=True)
        elif cur == self.TAB_SERVICES:
            self._save_prices_from_ui(show_dialog=True)
        elif cur == self.TAB_SETTINGS:
            if not ka.is_settings_pin_active(self.settings) or self._settings_unlocked:
                self._save_settings_from_ui(show_dialog=True)
        else:
            self.show_toast("На этой вкладке нечего сохранять", kind="info", duration_ms=1600)

    # ------------------------------------------------------------------
    # ВКЛАДКА 1: ФОРМИРОВАНИЕ ОТЧЁТА
    # ------------------------------------------------------------------
    def _build_main_tab(self):
        # Блок 1: Выбор файлов выгрузок
        files_box = ttk.LabelFrame(self.tab_main, text="1. Выгрузки из YCLIENTS (.xls)", padding=(12, 8))
        files_box.pack(fill="x", pady=(0, 10))
        files_box.columnconfigure(1, weight=1)

        ttk.Label(files_box, text="Динамика по сотрудникам:").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=3)
        dyn_in_f = ttk.Frame(files_box)
        dyn_in_f.grid(row=0, column=1, sticky="ew", padx=(0, 8), pady=3)
        ent_dyn = ttk.Entry(dyn_in_f, textvariable=self.dyn_filepath, state="readonly")
        ent_dyn.pack(side="left", fill="x", expand=True)
        self.lbl_dyn_fresh = tk.Label(dyn_in_f, text="", font=("Segoe UI", 8, "bold"), padx=7, pady=2)
        ttk.Button(files_box, text="Выбрать файл...", command=self._browse_dynamics).grid(row=0, column=2, sticky="ew", pady=3)

        ttk.Label(
            files_box,
            text="Где взять: YCLIENTS → Аналитика → Отчёты → По сотрудникам в динамике → Выбрать период → Выгрузить в Excel",
            style="Muted.TLabel",
        ).grid(row=1, column=1, columnspan=2, sticky="w", pady=(0, 6))

        ttk.Label(files_box, text="Период из отчёта:").grid(row=2, column=0, sticky="w", padx=(0, 8), pady=3)
        period_row = ttk.Frame(files_box)
        period_row.grid(row=2, column=1, columnspan=2, sticky="ew", pady=3)
        self.period_combo = ttk.Combobox(period_row, textvariable=self.selected_period, state="readonly", width=26)
        self.period_combo.pack(side="left")
        self.period_combo.bind("<<ComboboxSelected>>", self._on_period_changed)
        self._make_icon_button(
            period_row,
            "bolt",
            "Подхватить свежие (.xls)",
            self._load_latest_from_downloads,
            fallback_icon="⚡",
        ).pack(side="right")
        ttk.Label(
            period_row,
            text="Можно перетащить .xls в окно",
            style="Muted.TLabel",
        ).pack(side="right", padx=(0, 10))

        ttk.Label(files_box, text="Возвращаемость (опц.):").grid(row=3, column=0, sticky="w", padx=(0, 8), pady=(8, 3))
        ret_in_f = ttk.Frame(files_box)
        ret_in_f.grid(row=3, column=1, sticky="ew", padx=(0, 8), pady=(8, 3))
        ent_ret = ttk.Entry(ret_in_f, textvariable=self.ret_filepath, state="readonly")
        ent_ret.pack(side="left", fill="x", expand=True)
        self.lbl_ret_fresh = tk.Label(ret_in_f, text="", font=("Segoe UI", 8, "bold"), padx=7, pady=2)

        ret_btns = ttk.Frame(files_box)
        ret_btns.grid(row=3, column=2, sticky="ew", pady=(8, 3))
        ttk.Button(ret_btns, text="Выбрать...", command=self._browse_retention).pack(side="left", padx=(0, 4))
        ttk.Button(ret_btns, text="Очистить", command=self._clear_retention).pack(side="left")

        ttk.Label(
            files_box,
            text="Где взять: YCLIENTS → Аналитика → Отчёты → Возвращаемость → Выбрать период за 3 месяца → Выгрузить в Excel",
            style="Muted.TLabel",
        ).grid(row=4, column=1, columnspan=2, sticky="w", pady=(0, 2))

        # Блок 3: Чистая панель генерации Excel (отчёты мотивации вынесены во вкладку «Инструменты мотивации»)
        bottom = ttk.Frame(self.tab_main)
        bottom.pack(side="bottom", fill="x", pady=(8, 0))

        ttk.Checkbutton(
            bottom,
            text="Открыть Excel после создания",
            variable=self.open_after_save,
            command=self._on_open_after_save_toggled,
        ).pack(side="left")

        ttk.Button(
            bottom,
            text="Сформировать отчёт Excel",
            style="Accent.TButton",
            command=lambda: self._generate_report(ask_path=False),
        ).pack(side="right", padx=(6, 0))

        ttk.Button(
            bottom,
            text="Сохранить как...",
            command=lambda: self._generate_report(ask_path=True),
        ).pack(side="right", padx=(6, 0))

        self._make_icon_button(
            bottom,
            "check",
            "Закрыть месяц",
            self._open_close_month_wizard,
            fallback_icon="✓",
        ).pack(side="right", padx=(6, 0))

        ttk.Button(
            bottom,
            text="Папка «Отчеты»",
            command=self._open_reports_folder,
        ).pack(side="right")

        p = self._pal()
        self.unknown_banner_holder = ttk.Frame(self.tab_main)
        self.unknown_banner_holder.pack(side="top", fill="x")
        self.unknown_svc_banner = tk.Frame(
            self.unknown_banner_holder, bg=p["warn_bg"], highlightbackground=p["warn_border"], highlightthickness=1, padx=10, pady=6,
        )
        self.lbl_unknown_svc = tk.Label(self.unknown_svc_banner, text="", bg=p["warn_bg"], fg=p["warn_fg"], font=("Segoe UI", 9, "bold"), justify="left", anchor="w")
        self.lbl_unknown_svc.pack(side="left", fill="x", expand=True)
        ttk.Button(self.unknown_svc_banner, text="Открыть каталог", command=lambda: self.notebook.select(self.TAB_SERVICES)).pack(side="right", padx=(6, 0))
        ttk.Button(self.unknown_svc_banner, text="+ Добавить в каталог", style="Accent.TButton", command=self._quick_add_unknown_services).pack(side="right", padx=(8, 0))

        # 4 живые KPI-карточки итогов салона (обновляются мгновенно при вводе цифр)
        self.kpi_cards_frame = ttk.Frame(self.tab_main)
        self.kpi_cards_frame.pack(side="top", fill="x", pady=(0, 8))
        self.kpi_card_widgets = []
        kpi_defs = [
            ("kpd", "СРЕДНИЙ КПД САЛОНА", "—", "Введите завершённые записи", "#2F5597"),
            ("dopy", "ДОП. УСЛУГИ", "0 ₽", "0 шт.", "#2563EB"),
            ("goods", "ПРОДАЖИ ТОВАРОВ", "0 ₽", "0 шт.", "#D97706"),
            ("alert", "КОНТРОЛЬ KPI", "—", "Нет загруженных данных", "#16A34A"),
        ]
        for ci, (ckey, ctitle, cval, csub, cacc) in enumerate(kpi_defs):
            self.kpi_cards_frame.columnconfigure(ci, weight=1, uniform="kpi_card")
            card = tk.Frame(
                self.kpi_cards_frame,
                bg=p["card_bg"],
                highlightbackground=p["card_border"],
                highlightthickness=1,
            )
            card.grid(row=0, column=ci, sticky="nsew", padx=(0 if ci == 0 else 6, 0))
            bar = tk.Frame(card, height=3, bg=cacc)
            bar.pack(side="top", fill="x")
            inner_c = tk.Frame(card, bg=p["card_bg"], padx=10, pady=5)
            inner_c.pack(fill="both", expand=True)
            l_t = tk.Label(inner_c, text=ctitle, bg=p["card_bg"], fg=p["card_title"], font=("Segoe UI", 8, "bold"), anchor="w")
            l_t.pack(fill="x")
            l_v = tk.Label(inner_c, text=cval, bg=p["card_bg"], fg=p["card_val"], font=("Segoe UI", 13, "bold"), anchor="w")
            l_v.pack(fill="x", pady=(1, 0))
            l_s = tk.Label(inner_c, text=csub, bg=p["card_bg"], fg=p["card_sub"], font=("Segoe UI", 8), anchor="w")
            l_s.pack(fill="x")
            self.kpi_card_widgets.append({
                "key": ckey, "card": card, "bar": bar, "inner": inner_c,
                "lbl_title": l_t, "lbl_val": l_v, "lbl_sub": l_s, "accent": cacc,
            })

        masters_box = ttk.LabelFrame(self.tab_main, text="2. Ручной ввод по мастерам: завершённые записи и новые клиенты", padding=(12, 8))
        masters_box.pack(side="top", fill="both", expand=True)

        self._refresh_banner_text()
        self.info_banner = tk.Frame(masters_box, bg=p["banner_bg"], highlightbackground=p["banner_border"], highlightthickness=1)
        self.info_banner.pack(side="top", fill="x", pady=(0, 8))
        self.lbl_info_banner = tk.Label(self.info_banner, textvariable=self.banner_info_var, bg=p["banner_bg"], fg=p["banner_fg"], font=("Segoe UI", 9), justify="left", anchor="w", padx=10, pady=6)
        self.lbl_info_banner.pack(fill="x")
        self.lbl_team_plan = tk.Label(self.info_banner, text="", bg=p["banner_bg"], fg=p["banner_fg"], font=("Segoe UI", 9, "bold"), anchor="w", padx=10, pady=2)

        # Нижняя панель внутри блока мастеров (упаковывается ДО прокручиваемого списка)
        sub_actions = ttk.Frame(masters_box)
        sub_actions.pack(side="bottom", fill="x", pady=(8, 0))
        ttk.Button(
            sub_actions,
            text="Сохранить введённые данные (без создания Excel)",
            command=self._save_manual_inputs_only,
        ).pack(side="left")
        ttk.Label(
            sub_actions,
            text="Все цифры автоматически запоминаются по периодам в completed_records.json и new_clients.json",
            style="Muted.TLabel",
        ).pack(side="right")

        # Шапка таблицы мастеров (единая пиксельная сетка со строками ниже)
        self.hdr_frame = tk.Frame(masters_box, bg="#2F5597")
        self.hdr_frame.pack(side="top", fill="x")
        for idx, (text, min_px, weight, anchor) in enumerate(self.MASTER_TABLE_COLS):
            self.hdr_frame.columnconfigure(idx, minsize=min_px, weight=weight)
            tk.Label(
                self.hdr_frame,
                text=text,
                bg="#2F5597",
                fg="#FFFFFF",
                font=("Segoe UI", 9, "bold"),
                anchor=anchor,
                justify="left" if anchor == "w" else "center",
                padx=8 if idx == 0 else 4,
                pady=6,
            ).grid(row=0, column=idx, sticky="nsew")

        self.hdr_scroll_spacer = tk.Frame(self.hdr_frame, bg="#2F5597", width=17)
        self.hdr_scroll_spacer.grid(row=0, column=len(self.MASTER_TABLE_COLS), sticky="ns")
        self.hdr_frame.columnconfigure(len(self.MASTER_TABLE_COLS), minsize=17, weight=0)

        self.masters_scroll = ScrollableFrame(masters_box, height=175)
        self.masters_scroll.pack(side="top", fill="both", expand=True)
        self.masters_scroll.vsb.bind("<Configure>", self._sync_header_scrollbar)
        self.masters_container = self.masters_scroll.inner
        self.masters_container.configure(style="White.TFrame")

        self.empty_masters_lbl = ttk.Label(
            self.masters_container,
            text="Загрузите файл «Динамика по сотрудникам (.xls)» выше — здесь появится список мастеров.",
            style="WhiteMuted.TLabel",
            padding=24,
        )
        self.empty_masters_lbl.pack()

    # ------------------------------------------------------------------
    # ВКЛАДКА «ИНСТРУМЕНТЫ МОТИВАЦИИ» (ДОСКА ДОПОВ + ДОСКА ТОВАРОВ + МОТИВАЦИЯ)
    # ------------------------------------------------------------------
    MOT_SORT_MAP = {
        "По проценту (%)": "dopy_pct",
        "По количеству (шт.)": "dopy_qty",
        "По сумме (₽)": "dopy_sum",
        "По товарам (₽)": "goods_sum",
        "По имени (А–Я)": "name",
    }
    MOT_METRIC_TO_SORT_LABEL = {
        "pct": "По проценту (%)",
        "qty": "По количеству (шт.)",
        "sum": "По сумме (₽)",
    }
    MOT_SORT_TO_METRIC = {
        "dopy_pct": "pct",
        "dopy_qty": "qty",
        "dopy_sum": "sum",
    }
    MOT_BASE_LABEL_TO_CODE = {v: k for k, v in ka.CHALLENGE_BASE_LABELS.items()}

    MOT_GOODS_SORT_MAP = {
        "По продажам (₽)": "goods_sum",
        "По кол-ву (шт.)": "goods_qty",
        "По ср. чеку товара": "avg_item",
        "По имени (А–Я)": "name",
    }

    def _build_motivation_tab(self):
        p = self._pal()

        # Верхний блок: свежая выгрузка динамики для админа (синхронизирована с главной вкладкой)
        src_box = ttk.LabelFrame(
            self.tab_motivation,
            text="Источник данных (выгрузка YCLIENTS «Динамика по сотрудникам» .xls)",
            padding=(12, 7),
        )
        self.mot_src_box = src_box
        src_box.pack(side="top", fill="x", pady=(0, 8))
        src_box.columnconfigure(1, weight=1)

        ttk.Label(src_box, text="Файл динамики:").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=2)
        mot_dyn_f = ttk.Frame(src_box)
        mot_dyn_f.grid(row=0, column=1, sticky="ew", padx=(0, 8), pady=2)
        ttk.Entry(mot_dyn_f, textvariable=self.dyn_filepath, state="readonly").pack(side="left", fill="x", expand=True)
        self.lbl_mot_dyn_fresh = tk.Label(mot_dyn_f, text="", font=("Segoe UI", 8, "bold"), padx=7, pady=2)
        src_btns = ttk.Frame(src_box)
        src_btns.grid(row=0, column=2, pady=2)
        ttk.Button(src_btns, text="Выбрать .xls...", command=self._browse_dynamics).pack(side="left", padx=(0, 6))
        self._make_icon_button(src_btns, "bolt", "Подхватить свежий (.xls)", self._load_latest_from_downloads, style="Accent.TButton", fallback_icon="⚡").pack(side="left")

        ctrl_row = ttk.Frame(src_box)
        ctrl_row.grid(row=1, column=0, columnspan=3, sticky="ew", pady=(5, 0))
        ttk.Label(ctrl_row, text="Период:").pack(side="left", padx=(0, 6))
        self.mot_period_combo = ttk.Combobox(ctrl_row, textvariable=self.selected_period, state="readonly", width=22)
        self.mot_period_combo.pack(side="left", padx=(0, 14))
        self.mot_period_combo.bind("<<ComboboxSelected>>", self._on_period_changed)
        ttk.Label(
            ctrl_row,
            text="Без ручного ввода — можно перетащить .xls в окно и сразу отправить детализацию админу в Telegram",
            style="Muted.TLabel",
        ).pack(side="left")

        # Нижний блок: Другие отчёты мотивации (упаковывается ДО подвкладок, чтобы не обрезался)
        other_box = ttk.LabelFrame(
            self.tab_motivation,
            text="Другие отчёты и инструменты мотивации",
            padding=(10, 7),
        )
        self.mot_other_box = other_box
        other_box.pack(side="bottom", fill="x", pady=(8, 0))
        for ci in range(3):
            other_box.columnconfigure(ci, weight=1, uniform="mot_tools")

        self._make_tg_button(other_box, "Отправить итоги в Telegram", self._open_telegram_send_dialog).grid(row=0, column=0, sticky="ew", padx=(0, 6), pady=(0, 5))
        self._make_tg_button(other_box, "Личные достижения (в личку)", self._open_master_cards_dialog).grid(row=0, column=1, sticky="ew", padx=3, pady=(0, 5))
        ttk.Button(other_box, text="Итоги месяца для чата", command=self._open_chat_summary_dialog).grid(row=0, column=2, sticky="ew", padx=(6, 0), pady=(0, 5))

        ttk.Button(other_box, text="PNG-карточка итогов месяца", command=self._export_summary_png).grid(row=1, column=0, sticky="ew", padx=(0, 6))
        ttk.Button(other_box, text="Темп месяца (прогноз планов)", command=self._open_month_pace_dialog).grid(row=1, column=1, sticky="ew", padx=3)
        ttk.Button(other_box, text="Сеть салонов (сравнение точек)", command=self._open_network_summary_dialog).grid(row=1, column=2, sticky="ew", padx=(6, 0))
        self._make_icon_button(other_box, "check", "Мастер «Закрыть месяц» (Ctrl+M)", self._open_close_month_wizard, style="Accent.TButton", fallback_icon="✓").grid(row=2, column=0, columnspan=3, sticky="ew", pady=(6, 0))

        # Центральный блок: 2 подвкладки дашбордов для доски в стаффе
        self.mot_nb = ttk.Notebook(self.tab_motivation)
        self.mot_nb.pack(side="top", fill="both", expand=True)

        self.mot_tab_addons = ttk.Frame(self.mot_nb, padding=8)
        self.mot_tab_goods = ttk.Frame(self.mot_nb, padding=8)
        self._add_notebook_icon_tab(self.mot_nb, self.mot_tab_addons, "clipboard", "Доска доп. услуг", fallback_icon="📋")
        self._add_notebook_icon_tab(self.mot_nb, self.mot_tab_goods, "bag", "Доска продаж товаров", fallback_icon="🛍")

        # --- Подвкладка 1: Доска доп. услуг / Заруба месяца ---
        add_r1 = ttk.Frame(self.mot_tab_addons)
        self.mot_add_r1 = add_r1
        add_r1.pack(side="top", fill="x", pady=(0, 4))
        ttk.Label(add_r1, text="Заруба / фокус:").pack(side="left", padx=(0, 6))
        self.mot_preset_combo = ttk.Combobox(
            add_r1,
            textvariable=self.mot_preset_var,
            state="readonly",
            width=36,
        )
        self.mot_preset_combo.pack(side="left", padx=(0, 8))
        self.mot_preset_combo.bind("<<ComboboxSelected>>", self._on_mot_preset_selected)
        self._make_icon_button(
            add_r1,
            "settings",
            "Настроить зарубу...",
            self._open_motivation_challenge_dialog,
            style="Accent.TButton",
            fallback_icon="⚙",
        ).pack(side="left")

        add_top = ttk.Frame(self.mot_tab_addons)
        self.mot_add_top = add_top
        add_top.pack(side="top", fill="x", pady=(0, 6))
        ttk.Label(add_top, text="Оценка:").pack(side="left", padx=(0, 5))
        cb_sort = ttk.Combobox(
            add_top,
            textvariable=self.mot_sort_var,
            values=list(self.MOT_SORT_MAP.keys()),
            state="readonly",
            width=19,
        )
        cb_sort.pack(side="left", padx=(0, 10))
        cb_sort.bind("<<ComboboxSelected>>", self._on_mot_sort_selected)

        ttk.Label(add_top, text="База %:").pack(side="left", padx=(0, 5))
        cb_base = ttk.Combobox(
            add_top,
            textvariable=self.mot_base_var,
            values=list(ka.CHALLENGE_BASE_LABELS.values()),
            state="readonly",
            width=21,
        )
        cb_base.pack(side="left", padx=(0, 10))
        cb_base.bind("<<ComboboxSelected>>", self._on_mot_base_selected)

        ttk.Checkbutton(add_top, text="Расшифровка в текст", variable=self.mot_detail_var).pack(side="left")

        self.mot_banner = tk.Frame(self.mot_tab_addons, bg=p["banner_bg"], highlightbackground=p["banner_border"], highlightthickness=1)
        self.mot_banner.pack(side="top", fill="x", pady=(0, 6))
        self.lbl_mot_banner = tk.Label(
            self.mot_banner,
            textvariable=self.mot_summary_var,
            bg=p["banner_bg"],
            fg=p["banner_fg"],
            font=("Segoe UI", 9, "bold"),
            justify="left",
            anchor="w",
            padx=10,
            pady=6,
        )
        self.lbl_mot_banner.pack(fill="x")

        board_actions = ttk.Frame(self.mot_tab_addons)
        board_actions.pack(side="bottom", fill="x", pady=(6, 0))
        self._make_tg_button(board_actions, "Отправить в Telegram", self._open_addons_board_tg_dialog, style="Accent.TButton").pack(side="left", padx=(0, 6))
        self._make_icon_button(board_actions, "picture", "PNG детализация", self._export_addons_detail_png, fallback_icon="🖼").pack(side="left", padx=(0, 6))
        self._make_icon_button(board_actions, "picture", "PNG рейтинг", self._export_addons_board_png, fallback_icon="🖼").pack(side="left", padx=(0, 6))
        self._make_icon_button(board_actions, "clipboard", "Скопировать текст", self._copy_addons_board_text, fallback_icon="📋").pack(side="left", padx=(0, 6))
        self._make_icon_button(board_actions, "excel", "Excel", self._export_addons_board_excel, fallback_icon="📗").pack(side="left")

        tbl_wrap = ttk.Frame(self.mot_tab_addons)
        tbl_wrap.pack(side="top", fill="both", expand=True)

        cols = ("rank", "master", "dopy_qty", "dopy_sum", "main_cnt", "pct", "goods", "breakdown")
        self.mot_addons_tree = ttk.Treeview(tbl_wrap, columns=cols, show="headings", height=7)
        for cid, htxt, w_px, stretch, anc in (
            ("rank", "#", 40, False, "center"),
            ("master", "Мастер", 158, False, "w"),
            ("dopy_qty", "Допов (шт.)", 92, False, "center"),
            ("dopy_sum", "Сумма допов", 112, False, "e"),
            ("main_cnt", "Осн. усл.", 76, False, "center"),
            ("pct", "% допов", 74, False, "center"),
            ("goods", "Товары (₽)", 104, False, "e"),
            ("breakdown", "Расшифровка допов (кол-во)", 250, True, "w"),
        ):
            self.mot_addons_tree.heading(cid, text=htxt)
            self.mot_addons_tree.column(cid, width=w_px, minwidth=36, stretch=stretch, anchor=anc)

        mot_vsb = ttk.Scrollbar(tbl_wrap, orient="vertical", command=self.mot_addons_tree.yview)
        self.mot_addons_tree.configure(yscrollcommand=mot_vsb.set)
        self.mot_addons_tree.pack(side="left", fill="both", expand=True)
        mot_vsb.pack(side="right", fill="y")

        # --- Подвкладка 2: Доска продаж товаров (косметики) ---
        g_top = ttk.Frame(self.mot_tab_goods)
        self.mot_g_top = g_top
        g_top.pack(side="top", fill="x", pady=(0, 6))
        ttk.Label(g_top, text="Сортировка:").pack(side="left", padx=(0, 6))
        cb_gsort = ttk.Combobox(
            g_top,
            textvariable=self.mot_goods_sort_var,
            values=list(self.MOT_GOODS_SORT_MAP.keys()),
            state="readonly",
            width=20,
        )
        cb_gsort.pack(side="left", padx=(0, 12))
        cb_gsort.bind("<<ComboboxSelected>>", lambda _e: self._refresh_motivation_tab())
        ttk.Label(
            g_top,
            text="Личный и командный планы по товарам настраиваются в «Настройки → Премии и мотивация»",
            style="Muted.TLabel",
        ).pack(side="left")

        self.mot_goods_banner = tk.Frame(self.mot_tab_goods, bg=p["banner_bg"], highlightbackground=p["banner_border"], highlightthickness=1)
        self.mot_goods_banner.pack(side="top", fill="x", pady=(0, 6))
        self.lbl_mot_goods_banner = tk.Label(
            self.mot_goods_banner,
            textvariable=self.mot_goods_summary_var,
            bg=p["banner_bg"],
            fg=p["banner_fg"],
            font=("Segoe UI", 9, "bold"),
            justify="left",
            anchor="w",
            padx=10,
            pady=6,
        )
        self.lbl_mot_goods_banner.pack(fill="x")

        g_actions = ttk.Frame(self.mot_tab_goods)
        self.mot_g_actions = g_actions
        g_actions.pack(side="bottom", fill="x", pady=(6, 0))
        self._make_icon_button(g_actions, "clipboard", "Скопировать для доски / чата", self._copy_goods_board_text, style="Accent.TButton", fallback_icon="📋").pack(side="left", padx=(0, 6))
        self._make_tg_button(g_actions, "Отправить сводку товаров", self._open_goods_board_tg_dialog).pack(side="left", padx=(0, 6))
        self._make_icon_button(g_actions, "picture", "PNG для доски", self._export_goods_board_png, fallback_icon="🖼").pack(side="left", padx=(0, 6))
        self._make_icon_button(g_actions, "excel", "Выгрузить в Excel", self._export_goods_board_excel, fallback_icon="📗").pack(side="left")

        gtbl_wrap = ttk.Frame(self.mot_tab_goods)
        gtbl_wrap.pack(side="top", fill="both", expand=True)

        gcols = ("rank", "master", "goods_sum", "goods_qty", "avg_item", "share", "plan_pct", "status")
        self.mot_goods_tree = ttk.Treeview(gtbl_wrap, columns=gcols, show="headings", height=7)
        for cid, htxt, w_px, stretch, anc in (
            ("rank", "#", 40, False, "center"),
            ("master", "Мастер", 158, False, "w"),
            ("goods_sum", "Продажи (₽)", 122, False, "e"),
            ("goods_qty", "Шт.", 64, False, "center"),
            ("avg_item", "Ср. товар", 104, False, "e"),
            ("share", "Доля %", 78, False, "center"),
            ("plan_pct", "Личн. план %", 100, False, "center"),
            ("status", "Статус / остаток до плана", 230, True, "w"),
        ):
            self.mot_goods_tree.heading(cid, text=htxt)
            self.mot_goods_tree.column(cid, width=w_px, minwidth=36, stretch=stretch, anchor=anc)

        g_vsb = ttk.Scrollbar(gtbl_wrap, orient="vertical", command=self.mot_goods_tree.yview)
        self.mot_goods_tree.configure(yscrollcommand=g_vsb.set)
        self.mot_goods_tree.pack(side="left", fill="both", expand=True)
        g_vsb.pack(side="right", fill="y")

        self._style_motivation_tree_tags()
        self._sync_motivation_challenge_controls()

    def _style_motivation_tree_tags(self):
        p = self._pal()
        for tree_attr in ("mot_addons_tree", "mot_goods_tree"):
            tw = getattr(self, tree_attr, None)
            if tw is None:
                continue
            tw.tag_configure("leader", background=p["good_bg"], foreground=p["good_fg"], font=("Segoe UI", 10, "bold"))
            tw.tag_configure("zebra", background=p["zebra"], foreground=p["fg"])
            tw.tag_configure("normal", background=p["surface"], foreground=p["fg"])
            tw.tag_configure("zero", background=p["surface"], foreground=p["muted_alt"])
            tw.tag_configure("ineligible", background=p["surface"], foreground=p["muted_alt"], font=("Segoe UI", 9, "italic"))
            tw.tag_configure("total", background=p["section_bg"], foreground=p["section_fg"], font=("Segoe UI", 10, "bold"))

    def _open_motivation_challenge_dialog(self):
        MotivationChallengeDialog(self)

    def _sync_motivation_challenge_controls(self):
        cfg = ka.normalize_motivation_challenge(self.settings.get("motivation_challenge"))
        self.settings["motivation_challenge"] = cfg
        if not hasattr(self, "mot_preset_combo"):
            return

        options = []
        l2id = {}
        for pid, lbl in ka.BUILTIN_CHALLENGE_PRESETS:
            if pid == "custom":
                continue
            options.append(lbl)
            l2id[lbl] = pid
        for cp in (cfg.get("custom_presets") or []):
            lbl = f"★ {cp['name']}"
            options.append(lbl)
            l2id[lbl] = f"user:{cp['name']}"
        custom_lbl = ka.BUILTIN_CHALLENGE_PRESET_MAP["custom"]
        options.append(custom_lbl)
        l2id[custom_lbl] = "custom"

        self._mot_preset_label_to_id = l2id
        self.mot_preset_combo["values"] = options

        cur_pid = cfg.get("preset_id", "all_dopy_premium")
        cur_lbl = next((l for l, i in l2id.items() if i == cur_pid), custom_lbl)
        self.mot_preset_var.set(cur_lbl)

        cur_sort_lbl = self.MOT_METRIC_TO_SORT_LABEL.get(cfg.get("metric", "qty"), "По количеству (шт.)")
        if self.mot_sort_var.get() not in self.MOT_SORT_MAP or self.MOT_SORT_MAP.get(self.mot_sort_var.get()) in self.MOT_SORT_TO_METRIC:
            self.mot_sort_var.set(cur_sort_lbl)

        self.mot_base_var.set(ka.CHALLENGE_BASE_LABELS.get(cfg.get("pct_base", "xls_records"), "Записи в .xls"))

    def _on_mot_preset_selected(self, _event=None):
        lbl = self.mot_preset_var.get()
        pid = self._mot_preset_label_to_id.get(lbl, "all_dopy_premium")
        cfg = ka.normalize_motivation_challenge(self.settings.get("motivation_challenge"))

        if pid == "custom":
            self._open_motivation_challenge_dialog()
            return

        cfg["preset_id"] = pid
        if pid.startswith("user:"):
            uname = pid[5:]
            p_obj = next((p for p in (cfg.get("custom_presets") or []) if ka._norm_key(p["name"]) == ka._norm_key(uname)), None)
            if p_obj:
                cfg["title"] = p_obj.get("title", "")
                cfg["prize"] = p_obj.get("prize", "")
                cfg["metric"] = p_obj.get("metric", "qty")
                cfg["pct_base"] = p_obj.get("pct_base", "xls_records")
                cfg["min_visits"] = int(p_obj.get("min_visits", 0) or 0)
                cfg["use_dopy_multipliers"] = bool(p_obj.get("use_dopy_multipliers", False))
                cfg["selected_services"] = list(p_obj.get("selected_services") or [])
        else:
            cfg["title"] = ""
            if pid in ("pure_addons", "premium_only", "care_only", "wax_only"):
                cfg["use_dopy_multipliers"] = False
            elif pid == "all_dopy_premium":
                cfg["use_dopy_multipliers"] = True

        self.settings["motivation_challenge"] = cfg
        ka.save_settings(self.settings)
        self._sync_motivation_challenge_controls()
        self._refresh_motivation_tab()
        self.status_text.set(f"Выбран режим мотивации: {ka.get_challenge_display_title(cfg)}.")

    def _on_mot_sort_selected(self, _event=None):
        s_key = self.MOT_SORT_MAP.get(self.mot_sort_var.get(), "dopy_qty")
        if s_key in self.MOT_SORT_TO_METRIC:
            cfg = ka.normalize_motivation_challenge(self.settings.get("motivation_challenge"))
            cfg["metric"] = self.MOT_SORT_TO_METRIC[s_key]
            self.settings["motivation_challenge"] = cfg
            ka.save_settings(self.settings)
        self._refresh_motivation_tab()

    def _on_mot_base_selected(self, _event=None):
        b_code = self.MOT_BASE_LABEL_TO_CODE.get(self.mot_base_var.get(), "xls_records")
        cfg = ka.normalize_motivation_challenge(self.settings.get("motivation_challenge"))
        cfg["pct_base"] = b_code
        self.settings["motivation_challenge"] = cfg
        ka.save_settings(self.settings)
        self._refresh_motivation_tab()

    def _refresh_motivation_tab(self):
        if not hasattr(self, "mot_addons_tree"):
            return
        if hasattr(self, "mot_period_combo"):
            self.mot_period_combo["values"] = self.periods
        for item in self.mot_addons_tree.get_children():
            self.mot_addons_tree.delete(item)
        if hasattr(self, "mot_goods_tree"):
            for item in self.mot_goods_tree.get_children():
                self.mot_goods_tree.delete(item)

        period_name = self.selected_period.get()
        if not self.masters or not period_name:
            self._mot_board_cache = None
            self._mot_goods_cache = None
            self.mot_summary_var.set("Загрузите свежую выгрузку «Динамика по сотрудникам (.xls)» — здесь сразу появится сводка по допам для доски в стаффе.")
            self.mot_goods_summary_var.set("Загрузите выгрузку «Динамика по сотрудникам (.xls)» — здесь появится сводка по продажам товаров (косметики) и прогресс планов.")
            return

        def _fmt_r(v):
            return f"{float(v):,.0f} ₽".replace(",", " ")

        self._style_motivation_tree_tags()

        # 1. Доска доп. услуг / Заруба месяца
        ch_cfg = ka.normalize_motivation_challenge(self.settings.get("motivation_challenge"))
        sort_key = self.MOT_SORT_MAP.get(self.mot_sort_var.get(), "dopy_qty")
        comp_for_period = dict((self.completed_store or {}).get(period_name) or {})
        if self.master_rows_ui and self._active_period == period_name:
            live_c, _, _ = self._collect_manual_inputs(require_completed=False)
            comp_for_period.update(live_c)

        act_m, _, _, skipped_mot = self._get_active_masters_and_retention(period_name)
        board = ka.build_addons_board_data(
            masters=act_m,
            period_name=period_name,
            prices=self.prices,
            services=self.services,
            sort_by=sort_key,
            challenge_cfg=ch_cfg,
            completed_records=comp_for_period,
        )
        self._mot_board_cache = board
        ch_meta = board["challenge"]
        self.mot_addons_tree.heading("main_cnt", text=ch_meta["pct_base_short"])
        self.mot_addons_tree.heading("pct", text="Конв. %")

        lead = board.get("leader")
        if lead:
            if sort_key == "dopy_pct":
                leader_txt = f"Лидер: {lead['master']} ({lead['pct_dopy'] * 100:.1f}%)"
            elif sort_key == "dopy_sum":
                leader_txt = f"Лидер: {lead['master']} ({_fmt_r(lead['dopy_sum'])})"
            elif sort_key == "goods_sum":
                leader_txt = f"Лидер: {lead['master']} ({_fmt_r(lead['goods_sum'])})"
            else:
                leader_txt = f"Лидер: {lead['master']} ({lead['total_dopy']} шт.)"
        else:
            leader_txt = ""

        b_parts = [f"{ch_meta['title']} ({ch_meta['services_count']} усл.)"]
        if ch_meta["prize"]:
            b_parts.append(f"🎁 {ch_meta['prize']}")
        if ch_meta["min_visits"] > 0:
            b_parts.append(f"в зачёт от {ch_meta['min_visits']} {ch_meta['pct_base_short'].lower()}")
        b_parts.append(
            f"Итого: {board['total_dopy']} шт. / {_fmt_r(board['total_dopy_sum'])} / {board['salon_pct_dopy'] * 100:.1f}%"
        )
        if leader_txt:
            b_parts.append(leader_txt)
        if skipped_mot:
            b_parts.append(f"Отпуск: {', '.join(skipped_mot)}")
        self.mot_summary_var.set("  |  ".join(b_parts))

        lead_name = lead["master"] if lead else None
        for idx, r in enumerate(board["rows"], start=1):
            is_elig = bool(r.get("eligible", True))
            is_leader = (is_elig and r["master"] == lead_name and sort_key != "name")
            if not is_elig:
                tag = "ineligible"
            elif is_leader:
                tag = "leader"
            elif r["total_dopy"] == 0:
                tag = "zero"
            else:
                tag = "zebra" if idx % 2 == 0 else "normal"

            rk_disp = str(r["rank"]) if (is_elig and r.get("rank") is not None) else "—"
            nm_disp = r["master"] if is_elig else f"{r['master']} (вне зачёта)"
            self.mot_addons_tree.insert(
                "",
                "end",
                values=(
                    rk_disp,
                    nm_disp,
                    f"{r['total_dopy']} шт.",
                    _fmt_r(r["dopy_sum"]),
                    str(r["base_count"]),
                    f"{r['pct_dopy'] * 100:.1f}%",
                    _fmt_r(r["goods_sum"]) if r["goods_sum"] > 0 else "—",
                    r["breakdown_text"],
                ),
                tags=(tag,),
            )

        self.mot_addons_tree.insert(
            "",
            "end",
            values=(
                "—",
                "ИТОГО ПО САЛОНУ",
                f"{board['total_dopy']} шт.",
                _fmt_r(board["total_dopy_sum"]),
                str(board["total_base_count"]),
                f"{board['salon_pct_dopy'] * 100:.1f}%",
                _fmt_r(board["total_goods_sum"]),
                "",
            ),
            tags=("total",),
        )

        # 2. Доска продаж товаров
        if hasattr(self, "mot_goods_tree"):
            g_sort = self.MOT_GOODS_SORT_MAP.get(self.mot_goods_sort_var.get(), "goods_sum")
            gboard = ka.build_goods_board_data(
                masters=act_m,
                period_name=period_name,
                settings=self.settings,
                sort_by=g_sort,
            )
            self._mot_goods_cache = gboard

            g_parts = [
                f"Товары ({period_name}): {_fmt_r(gboard['total_goods_sum'])} ({gboard['total_goods_qty']} шт., ср. {_fmt_r(gboard['salon_avg_item'])})",
            ]
            if gboard["team_plan_enabled"]:
                st_t = "ВЫПОЛНЕН!" if gboard["team_plan_done"] else f"осталось {_fmt_r(gboard['team_remaining'])}"
                g_parts.append(f"План салона: {gboard['team_plan_pct'] * 100:.0f}% из {_fmt_r(gboard['team_plan_goal'])} ({st_t})")
            if gboard["personal_plan_enabled"]:
                g_parts.append(f"Личный план ≥ {_fmt_r(gboard['personal_plan_goal'])} (выполнили: {gboard['plan_done_count']})")
            elif gboard.get("leader_sum"):
                g_parts.append(f"Лидер: {gboard['leader_sum']['master']} ({_fmt_r(gboard['leader_sum']['goods_sum'])})")
            self.mot_goods_summary_var.set("  |  ".join(g_parts))

            for idx, r in enumerate(gboard["rows"], start=1):
                is_top = r["plan_done"] or (idx == 1 and r["goods_sum"] > 0 and g_sort != "name")
                tag = "leader" if is_top else ("zero" if r["goods_sum"] == 0 else ("zebra" if idx % 2 == 0 else "normal"))
                p_str = f"{r['plan_pct'] * 100:.0f}%" if r["plan_pct"] is not None else "—"
                self.mot_goods_tree.insert(
                    "",
                    "end",
                    values=(
                        str(idx),
                        r["master"],
                        _fmt_r(r["goods_sum"]),
                        str(r["goods_qty"]),
                        _fmt_r(r["avg_item"]) if r["goods_qty"] > 0 else "—",
                        f"{r['share_pct'] * 100:.0f}%",
                        p_str,
                        r["status_text"],
                    ),
                    tags=(tag,),
                )

            tot_plan_s = f"{gboard['team_plan_pct'] * 100:.0f}%" if gboard["team_plan_enabled"] else "—"
            tot_stat_s = (
                "✅ Командный план выполнен!"
                if gboard["team_plan_done"]
                else (f"до плана салона {_fmt_r(gboard['team_remaining'])}" if gboard["team_plan_enabled"] else "")
            )
            self.mot_goods_tree.insert(
                "",
                "end",
                values=(
                    "—",
                    "ИТОГО ПО САЛОНУ",
                    _fmt_r(gboard["total_goods_sum"]),
                    str(gboard["total_goods_qty"]),
                    _fmt_r(gboard["salon_avg_item"]),
                    "100%",
                    tot_plan_s,
                    tot_stat_s,
                ),
                tags=("total",),
            )

    def _ensure_addons_board_data(self):
        period_name = self.selected_period.get()
        if not self.masters or not period_name:
            messagebox.showwarning("Нет данных", "Сначала загрузите выгрузку «Динамика по сотрудникам (.xls)» (кнопка «⚡ Подхватить свежий (.xls)» или «Выбрать .xls...»).")
            return None
        self._refresh_motivation_tab()
        return self._mot_board_cache

    def _ensure_goods_board_data(self):
        period_name = self.selected_period.get()
        if not self.masters or not period_name:
            messagebox.showwarning("Нет данных", "Сначала загрузите выгрузку «Динамика по сотрудникам (.xls)» (кнопка «⚡ Подхватить свежий (.xls)» или «Выбрать .xls...»).")
            return None
        self._refresh_motivation_tab()
        return self._mot_goods_cache

    def _copy_addons_board_text(self):
        board = self._ensure_addons_board_data()
        if not board:
            return
        txt = ka.format_addons_board_text(
            board,
            board["period_name"],
            settings=self.settings,
            include_breakdown=bool(self.mot_detail_var.get()),
        )
        self.clipboard_clear()
        self.clipboard_append(txt)
        self.update()
        self.status_text.set("Сводка по допам скопирована в буфер обмена — можно вставлять в чат или переносить на доску.")
        self.show_toast("Сводка по доп. услугам скопирована в буфер обмена")

    def _export_addons_detail_png(self):
        board = self._ensure_addons_board_data()
        if not board:
            return
        eff_rep = get_reports_dir(self.settings)
        safe_p = re.sub(r"[^\w\-. ]+", "_", board["period_name"]).strip()
        out_png = filedialog.asksaveasfilename(
            title="Сохранить PNG-матрицу «Детализация допов» (для доски в стаффе)",
            initialdir=str(eff_rep),
            initialfile=f"Детализация допов ({safe_p}).png",
            defaultextension=".png",
            filetypes=[("PNG изображение (*.png)", "*.png")],
        )
        if not out_png:
            return
        try:
            ka.render_addons_detail_matrix_png(out_png, board, board["period_name"], settings=self.settings)
        except Exception as e:
            messagebox.showerror("Ошибка PNG", f"Не удалось создать картинку детализации:\n{e}")
            return
        self.status_text.set(f"PNG-матрица детализации сохранена: {Path(out_png).name}")
        self.show_toast(f"PNG-детализация сохранена: {Path(out_png).name}")
        if self.open_after_save.get():
            open_file_in_os(out_png)

    def _export_addons_board_png(self):
        board = self._ensure_addons_board_data()
        if not board:
            return
        eff_rep = get_reports_dir(self.settings)
        safe_p = re.sub(r"[^\w\-. ]+", "_", board["period_name"]).strip()
        out_png = filedialog.asksaveasfilename(
            title="Сохранить PNG-таблицу «Доска доп. услуг»",
            initialdir=str(eff_rep),
            initialfile=f"Доска допов ({safe_p}).png",
            defaultextension=".png",
            filetypes=[("PNG изображение (*.png)", "*.png")],
        )
        if not out_png:
            return
        try:
            ka.render_addons_board_png(out_png, board, board["period_name"], settings=self.settings)
        except Exception as e:
            messagebox.showerror("Ошибка PNG", f"Не удалось создать картинку:\n{e}")
            return
        self.status_text.set(f"PNG-доска допов сохранена: {Path(out_png).name}")
        messagebox.showinfo("Готово", f"PNG-карточка для доски сохранена:\n{out_png}")
        if self.open_after_save.get():
            open_file_in_os(out_png)

    def _export_addons_board_excel(self):
        board = self._ensure_addons_board_data()
        if not board:
            return
        eff_rep = get_reports_dir(self.settings)
        safe_p = re.sub(r"[^\w\-. ]+", "_", board["period_name"]).strip()
        out_xlsx = filedialog.asksaveasfilename(
            title="Сохранить отчёт по доп. услугам (Excel)",
            initialdir=str(eff_rep),
            initialfile=f"Сводка по допам ({safe_p}).xlsx",
            defaultextension=".xlsx",
            filetypes=[("Книга Excel (*.xlsx)", "*.xlsx")],
        )
        if not out_xlsx:
            return
        try:
            ka.build_addons_board_workbook(board, board["period_name"], out_xlsx, settings=self.settings)
        except PermissionError:
            messagebox.showerror("Файл занят", f"Закройте файл «{Path(out_xlsx).name}» в Excel и повторите.")
            return
        except Exception as e:
            messagebox.showerror("Ошибка Excel", f"Не удалось создать файл:\n{e}")
            return
        self.status_text.set(f"Отчёт по доп. услугам сохранён: {Path(out_xlsx).name}")
        messagebox.showinfo("Отчёт готов", f"Файл успешно создан:\n{out_xlsx}")
        if self.open_after_save.get():
            open_file_in_os(out_xlsx)

    def _copy_goods_board_text(self):
        gboard = self._ensure_goods_board_data()
        if not gboard:
            return
        txt = ka.format_goods_board_text(gboard, gboard["period_name"], settings=self.settings)
        self.clipboard_clear()
        self.clipboard_append(txt)
        self.update()
        self.status_text.set("Сводка по продажам товаров скопирована в буфер обмена.")
        self.show_toast("Сводка по продажам товаров скопирована в буфер обмена")

    def _export_goods_board_png(self):
        gboard = self._ensure_goods_board_data()
        if not gboard:
            return
        eff_rep = get_reports_dir(self.settings)
        safe_p = re.sub(r"[^\w\-. ]+", "_", gboard["period_name"]).strip()
        out_png = filedialog.asksaveasfilename(
            title="Сохранить PNG-таблицу «Доска продаж товаров»",
            initialdir=str(eff_rep),
            initialfile=f"Доска товаров ({safe_p}).png",
            defaultextension=".png",
            filetypes=[("PNG изображение (*.png)", "*.png")],
        )
        if not out_png:
            return
        try:
            ka.render_goods_board_png(out_png, gboard, gboard["period_name"], settings=self.settings)
        except Exception as e:
            messagebox.showerror("Ошибка PNG", f"Не удалось создать картинку:\n{e}")
            return
        self.status_text.set(f"PNG-доска товаров сохранена: {Path(out_png).name}")
        messagebox.showinfo("Готово", f"PNG-карточка продаж товаров сохранена:\n{out_png}")
        if self.open_after_save.get():
            open_file_in_os(out_png)

    def _export_goods_board_excel(self):
        gboard = self._ensure_goods_board_data()
        if not gboard:
            return
        eff_rep = get_reports_dir(self.settings)
        safe_p = re.sub(r"[^\w\-. ]+", "_", gboard["period_name"]).strip()
        out_xlsx = filedialog.asksaveasfilename(
            title="Сохранить отчёт по продажам товаров (Excel)",
            initialdir=str(eff_rep),
            initialfile=f"Сводка по товарам ({safe_p}).xlsx",
            defaultextension=".xlsx",
            filetypes=[("Книга Excel (*.xlsx)", "*.xlsx")],
        )
        if not out_xlsx:
            return
        try:
            ka.build_goods_board_workbook(gboard, gboard["period_name"], out_xlsx, settings=self.settings)
        except PermissionError:
            messagebox.showerror("Файл занят", f"Закройте файл «{Path(out_xlsx).name}» в Excel и повторите.")
            return
        except Exception as e:
            messagebox.showerror("Ошибка Excel", f"Не удалось создать файл:\n{e}")
            return
        self.status_text.set(f"Отчёт по продажам товаров сохранён: {Path(out_xlsx).name}")
        messagebox.showinfo("Отчёт готов", f"Файл успешно создан:\n{out_xlsx}")
        if self.open_after_save.get():
            open_file_in_os(out_xlsx)

    def _open_addons_board_tg_dialog(self):
        board = self._ensure_addons_board_data()
        if not board:
            return
        self._open_board_tg_send_dialog(
            kind="addons",
            board=board,
            title_prefix="Отправка сводки допов в Telegram",
            png_chk_label="Прикрепить PNG-таблицу «Доска допов»",
            png_caption=f"🏆 {(board.get('challenge') or {}).get('title') or 'Доска доп. услуг'} — {board['period_name']}",
            text_body=ka.format_addons_board_text(
                board,
                board["period_name"],
                settings=self.settings,
                include_breakdown=bool(self.mot_detail_var.get()),
            ),
        )

    def _open_goods_board_tg_dialog(self):
        gboard = self._ensure_goods_board_data()
        if not gboard:
            return
        self._open_board_tg_send_dialog(
            kind="goods",
            board=gboard,
            title_prefix="Отправка сводки товаров в Telegram",
            png_chk_label="Прикрепить PNG-таблицу «Доска товаров»",
            png_caption=f"🛍 Доска продаж товаров — {gboard['period_name']}",
            text_body=ka.format_goods_board_text(gboard, gboard["period_name"], settings=self.settings),
        )

    def _open_board_tg_send_dialog(self, kind: str, board: dict, title_prefix: str, png_chk_label: str, png_caption: str, text_body: str):
        creds = self._get_telegram_creds()
        if not creds:
            return
        period_name = board["period_name"]

        dlg = tk.Toplevel(self)
        apply_window_icon(dlg)
        dlg.title(f"{title_prefix} — {period_name}")
        dlg.geometry("660x560")
        dlg.minsize(540, 440)
        dlg.transient(self)
        dlg.grab_set()
        dlg.configure(bg=self._pal()["bg"])

        is_addons = (kind == "addons")
        send_detail_png_var = tk.BooleanVar(value=is_addons)
        send_png_var = tk.BooleanVar(value=not is_addons)
        send_txt_var = tk.BooleanVar(value=True)
        send_xlsx_var = tk.BooleanVar(value=False)

        top_f = ttk.Frame(dlg, padding=(14, 10, 14, 6))
        top_f.pack(side="top", fill="x")

        has_admins = bool(creds["admins"])
        rec_frame, rec_vars = self._build_tg_recipients_row(
            top_f,
            creds=creds,
            default_work=not has_admins,
            default_manager=False,
            default_admins=has_admins,
        )
        rec_frame.pack(fill="x", pady=(0, 6))

        if is_addons:
            chk_r1 = ttk.Frame(top_f)
            chk_r1.pack(fill="x", pady=(0, 3))
            ttk.Checkbutton(
                chk_r1,
                text="PNG-матрица детализации (все услуги для доски)",
                variable=send_detail_png_var,
            ).pack(side="left", padx=(0, 12))
            ttk.Checkbutton(
                chk_r1,
                text="PNG-карточка рейтинга",
                variable=send_png_var,
            ).pack(side="left")

            chk_r2 = ttk.Frame(top_f)
            chk_r2.pack(fill="x")
            ttk.Checkbutton(chk_r2, text="Текст сводки", variable=send_txt_var).pack(side="left", padx=(0, 14))
            ttk.Checkbutton(chk_r2, text="Excel (.xlsx)", variable=send_xlsx_var).pack(side="left")
        else:
            chk_r = ttk.Frame(top_f)
            chk_r.pack(fill="x")
            ttk.Checkbutton(chk_r, text="Текст сводки", variable=send_txt_var).pack(side="left", padx=(0, 12))
            ttk.Checkbutton(chk_r, text=png_chk_label, variable=send_png_var).pack(side="left", padx=(0, 12))
            ttk.Checkbutton(chk_r, text="Excel (.xlsx)", variable=send_xlsx_var).pack(side="left")

        board_kind_lbl = "Сводка товаров" if kind == "goods" else "Сводка допов"
        b_last, _ = self._build_tg_last_send_bar(dlg, kind=board_kind_lbl, period=period_name)
        b_last.pack(side="bottom", fill="x")

        btn_f = ttk.Frame(dlg, padding=(14, 8, 14, 10))
        btn_f.pack(side="bottom", fill="x")

        box = ttk.Frame(dlg, padding=(14, 0, 14, 0))
        box.pack(side="top", fill="both", expand=True)
        txt = tk.Text(box, wrap="word", font=("Segoe UI", 10), bg=self._pal()["surface"], fg=self._pal()["fg"], insertbackground=self._pal()["fg"], relief="solid", bd=1, padx=12, pady=10)
        vsb = ttk.Scrollbar(box, orient="vertical", command=txt.yview)
        txt.configure(yscrollcommand=vsb.set)
        txt.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        txt.insert("1.0", text_body)

        def _send():
            targets = self._resolve_selected_tg_targets(creds, rec_vars, parent_dlg=dlg)
            if not targets:
                return
            want_detail = bool(is_addons and send_detail_png_var.get())
            if not (send_txt_var.get() or send_png_var.get() or want_detail or send_xlsx_var.get()):
                messagebox.showwarning("Ничего не выбрано", "Отметьте текст, PNG-таблицу и/или Excel.", parent=dlg)
                return
            content = txt.get("1.0", "end").strip() if send_txt_var.get() else ""
            try:
                self.config(cursor="wait")
                dlg.config(cursor="wait")
                dlg.update_idletasks()
                with tempfile.TemporaryDirectory() as tmpd:
                    safe_p = re.sub(r"[^\w\-. ]+", "_", period_name).strip()
                    photos = []
                    tmp_xlsx = None
                    xlsx_cap = ""
                    if want_detail:
                        tmp_det = str(Path(tmpd) / f"Детализация_допов_{safe_p}.png")
                        ka.render_addons_detail_matrix_png(tmp_det, board, period_name, settings=self.settings)
                        ch_t = (board.get("challenge") or {}).get("title") or "Детализация допов"
                        photos.append((tmp_det, f"📋 Детализация для доски: {ch_t} — {period_name}"))
                    if send_png_var.get():
                        tmp_png = str(Path(tmpd) / f"board_{kind}_{safe_p}.png")
                        if kind == "goods":
                            ka.render_goods_board_png(tmp_png, board, period_name, settings=self.settings)
                        else:
                            ka.render_addons_board_png(tmp_png, board, period_name, settings=self.settings)
                        photos.append((tmp_png, png_caption))
                    if send_xlsx_var.get():
                        if kind == "goods":
                            tmp_xlsx = str(Path(tmpd) / f"Сводка по товарам ({safe_p}).xlsx")
                            ka.build_goods_board_workbook(board, period_name, tmp_xlsx, settings=self.settings)
                            xlsx_cap = f"📊 Сводка по товарам — {period_name}"
                        else:
                            tmp_xlsx = str(Path(tmpd) / f"Сводка по допам ({safe_p}).xlsx")
                            ka.build_addons_board_workbook(board, period_name, tmp_xlsx, settings=self.settings)
                            xlsx_cap = f"📊 Сводка по допам — {period_name}"
                    first_png, first_cap = photos[0] if photos else (None, "")
                    more_photos = photos[1:] if len(photos) > 1 else None
                    res = ka.tg_broadcast_payload(
                        bot_token=creds["bot_token"],
                        targets=targets,
                        text=content,
                        png_path=first_png,
                        png_caption=first_cap,
                        xlsx_path=tmp_xlsx,
                        xlsx_caption=xlsx_cap,
                        extra_photos=more_photos,
                    )
            finally:
                self.config(cursor="")
                dlg.config(cursor="")

            self._show_tg_broadcast_result(res, parent_dlg=dlg, close_on_success=True, log_kind=board_kind_lbl, log_period=period_name)

        ttk.Button(btn_f, text="Отмена", command=dlg.destroy).pack(side="right")
        self._make_tg_button(btn_f, "Отправить сейчас", _send, style="Accent.TButton").pack(side="right", padx=(0, 8))

    # ------------------------------------------------------------------
    # ВКЛАДКА «ДИНАМИКА ЗА ГОД» (ГРАФИКИ В ПРОГРАММЕ + ГОДОВОЙ EXCEL)
    # ------------------------------------------------------------------
    YEARLY_METRICS_SALON = [
        ("КПД", "avg_kpd", "float2", True),
        ("Допы (₽)", "total_dopy_sum", "rub", False),
        ("Возвращаемость (%)", "avg_retention_pct", "pct", True),
        ("Средний чек (₽)", "avg_check", "rub", True),
        ("Продажи товаров (₽)", "total_goods_sum", "rub", False),
        ("Завершённых записей", "total_completed", "int", False),
        ("Новые клиенты", "total_new_clients", "int", False),
    ]

    YEARLY_METRICS_MASTER = [
        ("КПД", "kpd", "avg_kpd", "float2"),
        ("Допы (₽)", "dopy_sum", None, "rub"),
        ("Возвращаемость (%)", "retention_pct", "avg_retention_pct", "pct"),
        ("Средний чек (₽)", "avg_check", "avg_check", "rub"),
        ("Продажи товаров (₽)", "goods_sum", None, "rub"),
        ("Завершённых записей", "completed_records", None, "int"),
        ("Новые клиенты", "new_clients", None, "int"),
    ]

    def _build_yearly_tab(self):
        ctrl = ttk.Frame(self.tab_yearly)
        ctrl.pack(side="top", fill="x", pady=(0, 8))

        ttk.Label(ctrl, text="Год:").pack(side="left", padx=(0, 4))
        self.yr_year_combo = ttk.Combobox(ctrl, textvariable=self.yr_year_var, state="readonly", width=11)
        self.yr_year_combo.pack(side="left", padx=(0, 10))
        self.yr_year_combo.bind("<<ComboboxSelected>>", lambda _e: self._refresh_yearly_tab())

        ttk.Label(ctrl, text="Режим:").pack(side="left", padx=(0, 4))
        self.yr_mode_combo = ttk.Combobox(ctrl, textvariable=self.yr_mode_var, state="readonly", width=18)
        self.yr_mode_combo.pack(side="left", padx=(0, 10))
        self.yr_mode_combo.bind("<<ComboboxSelected>>", lambda _e: self._redraw_yearly_views())

        ttk.Label(ctrl, text="Показатель:").pack(side="left", padx=(0, 4))
        self.yr_metric_combo = ttk.Combobox(ctrl, textvariable=self.yr_metric_var, values=[m[0] for m in self.YEARLY_METRICS_SALON], state="readonly", width=20)
        self.yr_metric_combo.pack(side="left", padx=(0, 10))
        self.yr_metric_combo.bind("<<ComboboxSelected>>", lambda _e: self._redraw_yearly_views())

        ttk.Button(ctrl, text="Собрать из .xlsx", command=self._import_yearly_from_xlsx).pack(side="right")

        yr_actions = ttk.Frame(self.tab_yearly)
        yr_actions.pack(side="bottom", fill="x", pady=(8, 0))
        self._make_tg_button(
            yr_actions,
            "Отправить год руководителям",
            self._open_send_yearly_tg_dialog,
            style="Accent.TButton",
        ).pack(side="left")
        ttk.Button(
            yr_actions,
            text="Выгрузить год в Excel",
            command=self._export_yearly_excel,
        ).pack(side="right")

        tbl_box = ttk.LabelFrame(self.tab_yearly, text="Сводка по месяцам", padding=(8, 6))
        tbl_box.pack(side="bottom", fill="x", pady=(8, 0))

        cols = ("period", "kpd", "dopy_sum", "dopy_cnt", "goods", "avg_chk", "comp", "new_cl", "ret")
        self.yr_tree = ttk.Treeview(tbl_box, columns=cols, show="headings", height=6)
        headings = [
            ("period", "Период", 140, "w"), ("kpd", "КПД", 72, "center"),
            ("dopy_sum", "Допы (₽)", 104, "e"), ("dopy_cnt", "Допы шт.", 74, "center"),
            ("goods", "Товары (₽)", 96, "e"), ("avg_chk", "Ср. чек", 88, "e"),
            ("comp", "Заверш.", 76, "center"), ("new_cl", "Новые", 66, "center"),
            ("ret", "Возвращ.", 78, "center"),
        ]
        for cid, htxt, w_px, anc in headings:
            self.yr_tree.heading(cid, text=htxt)
            self.yr_tree.column(cid, width=w_px, minwidth=54, anchor=anc)

        yr_vsb = ttk.Scrollbar(tbl_box, orient="vertical", command=self.yr_tree.yview)
        self.yr_tree.configure(yscrollcommand=yr_vsb.set)
        self.yr_tree.pack(side="left", fill="both", expand=True)
        yr_vsb.pack(side="right", fill="y")

        chart_box = ttk.LabelFrame(self.tab_yearly, text="График динамики", padding=(8, 6))
        chart_box.pack(side="top", fill="both", expand=True)

        self.yr_summary_lbl = ttk.Label(chart_box, text="", style="Muted.TLabel")
        self.yr_summary_lbl.pack(side="top", anchor="w", pady=(0, 4))

        self.yr_canvas = tk.Canvas(chart_box, bg="#FFFFFF", highlightthickness=1, highlightbackground="#CBD5E1", height=230)
        self.yr_canvas.pack(side="top", fill="both", expand=True)
        self.yr_canvas.bind("<Configure>", lambda _e: self._draw_yearly_chart())
        self.yr_canvas.bind("<Motion>", self._on_yr_chart_motion)
        self.yr_canvas.bind("<Leave>", self._clear_yr_chart_tooltip)

    def _import_yearly_from_xlsx(self):
        eff_rep = get_reports_dir(self.settings)
        res = ka.import_history_from_reports([eff_rep, REPORTS_DIR, APP_DIR], self.history_store, overwrite=False)
        self._refresh_history_info_label()
        self._refresh_yearly_tab()
        self.status_text.set(
            f"Импорт истории завершён: проверено файлов {res['files_scanned']}, добавлено периодов {res['periods_added']}, обновлено {res['periods_updated']}."
        )
        messagebox.showinfo(
            "История собрана",
            f"Проверено отчётов .xlsx: {res['files_scanned']}\n"
            f"Добавлено новых месяцев: {res['periods_added']}\n"
            f"Дополнено существующих: {res['periods_updated']}\n"
            f"Всего периодов в истории: {len(self.history_store)}",
        )

    def _refresh_yearly_tab(self):
        yr_raw = self.yr_year_var.get()
        yr_filter = "all" if (not yr_raw or yr_raw == "Все годы") else yr_raw
        data = ka.build_yearly_analytics(self.history_store, year_filter=yr_filter, excluded_staff=self.settings.get("excluded_staff"))
        self._yr_cache = data

        year_opts = ["Все годы"] + data["years"]
        self.yr_year_combo["values"] = year_opts
        if yr_raw not in year_opts:
            self.yr_year_var.set("Все годы")

        mode_opts = ["Весь салон"] + data["masters"]
        self.yr_mode_combo["values"] = mode_opts
        if self.yr_mode_var.get() not in mode_opts:
            self.yr_mode_var.set("Весь салон")

        self._redraw_yearly_views()

    def _redraw_yearly_views(self):
        self._populate_yearly_table()
        self._refresh_motivation_tab()
        self._refresh_file_freshness_badges()
        self._refresh_kpi_cards()
        self._draw_yearly_chart()

    def _populate_yearly_table(self):
        for item in self.yr_tree.get_children():
            self.yr_tree.delete(item)
        data = self._yr_cache
        if not data or not data["periods"]:
            self.yr_summary_lbl.config(text="История пока пуста. Нажмите «Собрать из .xlsx», чтобы подтянуть готовые отчёты, или сформируйте отчёт за месяц.")
            return

        mode = self.yr_mode_var.get()
        def _fmt_r(v):
            return f"{float(v):,.0f} ₽".replace(",", " ")

        if mode == "Весь салон":
            rows = data["salon_by_period"]
            kpds = [r["avg_kpd"] for r in rows if r["avg_kpd"] is not None]
            tot_d = sum(r["total_dopy_sum"] for r in rows)
            tot_c = sum(r["total_completed"] for r in rows)
            avg_k = f"{sum(kpds) / len(kpds):.2f}" if kpds else "—"
            self.yr_summary_lbl.config(text=f"Весь салон ({len(rows)} мес.): ср. КПД {avg_k}  |  сумма допов {_fmt_r(tot_d)}  |  завершённых записей {tot_c}")
            for sr in rows:
                self.yr_tree.insert("", "end", values=(
                    sr["period"],
                    f"{sr['avg_kpd']:.2f}" if sr["avg_kpd"] is not None else "—",
                    _fmt_r(sr["total_dopy_sum"]), str(sr["total_dopy"]),
                    _fmt_r(sr["total_goods_sum"]), _fmt_r(sr["avg_check"]),
                    str(sr["total_completed"]), str(sr["total_new_clients"]),
                    f"{sr['avg_retention_pct'] * 100:.0f}%" if sr["avg_retention_pct"] is not None else "—",
                ))
        else:
            ser = (data["master_series"] or {}).get(mode) or {}
            m_kpds = [float(v["kpd"]) for v in ser.values() if isinstance(v.get("kpd"), (int, float)) and float(v["kpd"]) > 0]
            tot_d = sum(float(v.get("dopy_sum") or 0) for v in ser.values())
            avg_k = f"{sum(m_kpds) / len(m_kpds):.2f}" if m_kpds else "—"
            best_k = f"{max(m_kpds):.2f}" if m_kpds else "—"
            self.yr_summary_lbl.config(text=f"Мастер {mode} ({len(ser)} мес.): ср. КПД {avg_k}  |  личный рекорд {best_k}  |  сумма допов {_fmt_r(tot_d)}")
            for p in data["periods"]:
                v = ser.get(p)
                if not v:
                    continue
                kv, rv = v.get("kpd"), v.get("retention_pct")
                self.yr_tree.insert("", "end", values=(
                    p,
                    f"{float(kv):.2f}" if isinstance(kv, (int, float)) else "—",
                    _fmt_r(v.get("dopy_sum") or 0), str(int(v.get("total_dopy") or 0)),
                    _fmt_r(v.get("goods_sum") or 0), _fmt_r(v.get("avg_check") or 0),
                    str(int(v.get("completed_records") or 0)), str(int(v.get("new_clients") or 0)),
                    f"{float(rv) * 100:.0f}%" if isinstance(rv, (int, float)) else "—",
                ))

    def _draw_yearly_chart(self):
        c = self.yr_canvas
        p_ch = self._pal()
        c.config(bg=p_ch["chart_bg"])
        c.delete("all")
        self._yr_chart_points = []
        self._yr_chart_plot_box = None
        self._yr_hover_idx = None
        w = max(int(c.winfo_width()), 400)
        h = max(int(c.winfo_height()), 180)
        data = self._yr_cache
        if not data or not data["periods"]:
            c.create_text(w // 2, h // 2, text="Нет данных за выбранный период.\nНажмите «Собрать из .xlsx» или сформируйте первый отчёт.", fill="#6B7280", font=("Segoe UI", 10), justify="center")
            return

        mode = self.yr_mode_var.get()
        metric_label = self.yr_metric_var.get()
        periods = data["periods"]
        labels = [ka.compact_month_label(p) for p in periods]

        primary_vals, salon_avg_vals = [], []
        fmt_kind, is_line = "float2", True

        if mode == "Весь салон":
            _lbl, skey, fmt_kind, is_line = next((x for x in self.YEARLY_METRICS_SALON if x[0] == metric_label), self.YEARLY_METRICS_SALON[0])
            for sr in data["salon_by_period"]:
                val = sr.get(skey)
                if val is not None and fmt_kind == "pct":
                    val = float(val) * 100.0
                primary_vals.append(float(val) if isinstance(val, (int, float)) else None)
        else:
            _lbl, mkey, skey_avg, fmt_kind = next((x for x in self.YEARLY_METRICS_MASTER if x[0] == metric_label), self.YEARLY_METRICS_MASTER[0])
            ser = (data["master_series"] or {}).get(mode) or {}
            salon_by_p = {sr["period"]: sr for sr in data["salon_by_period"]}
            for p in periods:
                mv = (ser.get(p) or {}).get(mkey)
                if mv is not None and fmt_kind == "pct":
                    mv = float(mv) * 100.0
                primary_vals.append(float(mv) if isinstance(mv, (int, float)) else None)
                if skey_avg:
                    sv = (salon_by_p.get(p) or {}).get(skey_avg)
                    if sv is not None and fmt_kind == "pct":
                        sv = float(sv) * 100.0
                    salon_avg_vals.append(float(sv) if isinstance(sv, (int, float)) else None)
                else:
                    salon_avg_vals.append(None)

        ref_lines = []
        if metric_label == "КПД":
            k_min = float(self.settings.get("kpd_min_threshold", ka.KPD_MIN_THRESHOLD))
            k_good = float(self.settings.get("kpd_good_threshold", ka.KPD_GOOD_THRESHOLD))
            ref_lines.extend([(k_min, f"Мин. {k_min:.2f}", "#DC2626"), (k_good, f"Цель {k_good:.2f}", "#16A34A")])
        elif metric_label == "Возвращаемость (%)":
            r_min = float(self.settings.get("retention_min_threshold_pct", ka.RETENTION_MIN_THRESHOLD_PCT))
            r_good = float(self.settings.get("retention_good_threshold_pct", ka.RETENTION_GOOD_THRESHOLD_PCT))
            ref_lines.extend([(r_min, f"Мин. {r_min:g}%", "#DC2626"), (r_good, f"Цель {r_good:g}%", "#16A34A")])

        all_nums = [v for v in primary_vals if v is not None] + [v for v in salon_avg_vals if v is not None]
        if not all_nums:
            c.create_text(w // 2, h // 2, text=f"Нет данных по показателю «{metric_label}».", fill="#6B7280", font=("Segoe UI", 10))
            return

        ref_nums = [rv for rv, _, _ in ref_lines]
        min_v, max_v = min(all_nums + ref_nums), max(all_nums + ref_nums)

        if not is_line or fmt_kind in ("rub", "int"):
            y_min, y_max = 0.0, max(max_v * 1.18, 1.0)
        elif fmt_kind == "pct":
            y_min, y_max = max(0.0, min(min_v - 10.0, 30.0)), min(100.0, max(max_v + 10.0, 80.0))
        else:
            span = max(max_v - min_v, 0.4)
            y_min, y_max = max(0.0, min_v - span * 0.25), max_v + span * 0.25

        pad_l, pad_r, pad_t, pad_b = 64, 24, 30, 34
        plot_w, plot_h = max(w - pad_l - pad_r, 80), max(h - pad_t - pad_b, 60)

        def _val_to_y(val: float) -> float:
            return pad_t + plot_h * (1.0 - (val - y_min) / max(y_max - y_min, 1e-6))

        def _fmt_val(val: float) -> str:
            if fmt_kind == "rub":
                return f"{val:,.0f}".replace(",", " ")
            if fmt_kind == "pct":
                return f"{val:.0f}%"
            if fmt_kind == "int":
                return f"{val:.0f}"
            return f"{val:.2f}"

        for i in range(5):
            yv = y_min + (y_max - y_min) * i / 4.0
            yy = _val_to_y(yv)
            c.create_line(pad_l, yy, w - pad_r, yy, fill=p_ch["chart_grid"])
            c.create_text(pad_l - 8, yy, text=_fmt_val(yv), anchor="e", fill="#6B7280", font=("Segoe UI", 8))

        c.create_line(pad_l, pad_t, pad_l, pad_t + plot_h, fill=p_ch["chart_axis"])
        c.create_line(pad_l, pad_t + plot_h, w - pad_r, pad_t + plot_h, fill=p_ch["chart_axis"])

        for rv, r_lbl, r_col in ref_lines:
            ry = _val_to_y(rv)
            if pad_t <= ry <= pad_t + plot_h:
                c.create_line(pad_l, ry, w - pad_r, ry, fill=r_col, dash=(5, 4), width=1)
                c.create_text(w - pad_r - 2, ry - 8, text=r_lbl, anchor="e", fill=r_col, font=("Segoe UI", 8, "bold"))

        n = len(periods)
        xs = [pad_l + plot_w * (i + 0.5) / max(n, 1) for i in range(n)]
        for i, lbl in enumerate(labels):
            c.create_text(xs[i], pad_t + plot_h + 14, text=lbl, anchor="n", fill=p_ch["chart_text"], font=("Segoe UI", 8))

        if is_line:
            if any(v is not None for v in salon_avg_vals):
                s_pts = [(xs[i], _val_to_y(v)) for i, v in enumerate(salon_avg_vals) if v is not None]
                if len(s_pts) >= 2:
                    c.create_line(*[coord for pt in s_pts for coord in pt], fill=p_ch["chart_avg"], width=2, dash=(6, 3))
                for sx, sy in s_pts:
                    c.create_oval(sx - 3, sy - 3, sx + 3, sy + 3, fill=p_ch["chart_avg"], outline="#FFFFFF")

            p_pts = [(i, xs[i], _val_to_y(v), v) for i, v in enumerate(primary_vals) if v is not None]
            if len(p_pts) >= 2:
                c.create_line(*[coord for (_i, x, y, _v) in p_pts for coord in (x, y)], fill=p_ch["chart_line"], width=3)
            for _i, px, py, pv in p_pts:
                c.create_oval(px - 4, py - 4, px + 4, py + 4, fill=p_ch["chart_line"], outline="#FFFFFF", width=1)
                c.create_text(px, py - 12, text=_fmt_val(pv), fill=p_ch["title"], font=("Segoe UI", 8, "bold"))
        else:
            bar_w = min(max(int(plot_w / max(n, 1) * 0.52), 14), 54)
            y0 = pad_t + plot_h
            for i, v in enumerate(primary_vals):
                if v is None:
                    continue
                yb = _val_to_y(v)
                c.create_rectangle(xs[i] - bar_w / 2, yb, xs[i] + bar_w / 2, y0, fill="#3B82F6", outline="#1D4ED8")
                c.create_text(xs[i], yb - 10, text=_fmt_val(v), fill=p_ch["title"], font=("Segoe UI", 8, "bold"))

        leg_x = pad_l + 8
        c.create_rectangle(leg_x, 8, leg_x + 12, 16, fill=p_ch["chart_line"], outline="")
        c.create_text(leg_x + 16, 12, text=f"{mode}: {metric_label}", anchor="w", fill=p_ch["title"], font=("Segoe UI", 8, "bold"))
        if any(v is not None for v in salon_avg_vals):
            ox = leg_x + 220
            c.create_line(ox, 12, ox + 16, 12, fill=p_ch["chart_avg"], width=2, dash=(4, 2))
            c.create_text(ox + 20, 12, text="Среднее по салону", anchor="w", fill=p_ch["chart_avg_txt"], font=("Segoe UI", 8, "bold"))

        # Подготавливаем интерактивные точки для всплывающей подсказки при наведении мыши
        self._yr_chart_plot_box = (pad_l, pad_t, w - pad_r, pad_t + plot_h)
        salon_by_p_map = {sr["period"]: sr for sr in data["salon_by_period"]}
        ser_cur = ((data["master_series"] or {}).get(mode) or {}) if mode != "Весь салон" else {}
        prev_val_seen = None
        bar_w_eff = min(max(int(plot_w / max(n, 1) * 0.52), 14), 54)
        y0_base = pad_t + plot_h

        def _fmt_rub_s(val_r):
            return f"{float(val_r):,.0f} ₽".replace(",", " ")

        for i, p_name in enumerate(periods):
            v = primary_vals[i]
            if v is None:
                continue
            py_pt = _val_to_y(v)
            delta_str = ""
            delta_pos = None
            if prev_val_seen is not None:
                diff = v - prev_val_seen
                delta_pos = diff >= 0
                sign = "+" if diff >= 0 else ""
                if fmt_kind == "rub":
                    delta_str = f"{sign}{diff:,.0f} ₽".replace(",", " ")
                elif fmt_kind == "pct":
                    delta_str = f"{sign}{diff:.0f}%"
                elif fmt_kind == "int":
                    delta_str = f"{sign}{diff:.0f}"
                else:
                    delta_str = f"{sign}{diff:.2f}"
            prev_val_seen = v

            extra = []
            if mode == "Весь салон":
                sr = salon_by_p_map.get(p_name) or {}
                extra.append(f"Мастеров: {sr.get('active_masters', 0)}  |  Заверш.: {sr.get('total_completed', 0)}")
                if metric_label != "Допы (₽)":
                    extra.append(f"Допы: {_fmt_rub_s(sr.get('total_dopy_sum', 0))}  ({sr.get('total_dopy', 0)} шт.)")
                if sr.get("avg_check"):
                    extra.append(f"Ср. чек: {_fmt_rub_s(sr.get('avg_check', 0))}")
            else:
                mv_d = ser_cur.get(p_name) or {}
                if i < len(salon_avg_vals) and salon_avg_vals[i] is not None:
                    extra.append(f"Ср. по салону: {_fmt_val(salon_avg_vals[i])}")
                if metric_label != "Допы (₽)":
                    extra.append(f"Допы: {_fmt_rub_s(mv_d.get('dopy_sum', 0))}  ({int(mv_d.get('total_dopy') or 0)} шт.)")
                if mv_d.get("completed_records"):
                    extra.append(f"Завершённых визитов: {int(mv_d.get('completed_records') or 0)}")

            val_disp = (_fmt_val(v) + " ₽") if fmt_kind == "rub" else _fmt_val(v)
            self._yr_chart_points.append({
                "idx": i,
                "x": xs[i],
                "y": py_pt,
                "period": p_name,
                "metric_label": metric_label,
                "val_disp": val_disp,
                "delta_str": delta_str,
                "delta_pos": delta_pos,
                "extra": extra,
                "is_line": is_line,
                "bar_rect": None if is_line else (xs[i] - bar_w_eff / 2, py_pt, xs[i] + bar_w_eff / 2, y0_base),
            })

    def _clear_yr_chart_tooltip(self, _event=None):
        if hasattr(self, "yr_canvas"):
            self.yr_canvas.delete("yr_tooltip")
        self._yr_hover_idx = None

    def _on_yr_chart_motion(self, event):
        if not self._yr_chart_points or not self._yr_chart_plot_box:
            return
        x1, y1, x2, y2 = self._yr_chart_plot_box
        if not (x1 - 12 <= event.x <= x2 + 12 and y1 - 12 <= event.y <= y2 + 16):
            if self._yr_hover_idx is not None:
                self._clear_yr_chart_tooltip()
            return

        n = max(len(self._yr_chart_points), 1)
        max_dx = max(28.0, (x2 - x1) / n * 0.6)
        best = min(self._yr_chart_points, key=lambda pt: abs(event.x - pt["x"]))
        if abs(event.x - best["x"]) > max_dx:
            if self._yr_hover_idx is not None:
                self._clear_yr_chart_tooltip()
            return

        if self._yr_hover_idx == best["idx"]:
            return
        self._yr_hover_idx = best["idx"]

        c = self.yr_canvas
        c.delete("yr_tooltip")
        p = self._pal()
        px, py = best["x"], best["y"]

        c.create_line(px, y1, px, y2, fill=p["chart_axis"], dash=(3, 3), width=1, tags="yr_tooltip")
        if best["is_line"]:
            c.create_oval(px - 7, py - 7, px + 7, py + 7, outline=p["chart_line"], width=2, fill=p["chart_bg"], tags="yr_tooltip")
            c.create_oval(px - 4, py - 4, px + 4, py + 4, fill=p["chart_line"], outline="", tags="yr_tooltip")
        elif best["bar_rect"]:
            bx1, by1, bx2, by2 = best["bar_rect"]
            c.create_rectangle(bx1, by1, bx2, by2, outline=p["chart_avg"], width=2, tags="yr_tooltip")

        lines = [
            (best["period"], p["tooltip_fg"], ("Segoe UI", 9, "bold")),
            (
                f"{best['metric_label']}: {best['val_disp']}" + (f"  ({best['delta_str']})" if best["delta_str"] else ""),
                "#34D399" if best["delta_pos"] is True else ("#F87171" if best["delta_pos"] is False else "#60A5FA"),
                ("Segoe UI", 9, "bold"),
            ),
        ]
        for ex in best["extra"][:3]:
            lines.append((ex, p["tooltip_muted"], ("Segoe UI", 8)))

        max_len = max(len(t) for t, _, _ in lines)
        box_w = max(170, min(295, max_len * 7 + 22))
        box_h = 14 + len(lines) * 17
        cw = max(int(c.winfo_width()), 400)
        ch = max(int(c.winfo_height()), 180)

        tx = px + 14 if (px + 14 + box_w <= cw - 8) else max(8, px - box_w - 14)
        ty = max(8, min(py - box_h / 2, ch - box_h - 8))

        c.create_rectangle(tx, ty, tx + box_w, ty + box_h, fill=p["tooltip_bg"], outline=p["tooltip_border"], width=1, tags="yr_tooltip")
        cy_t = ty + 12
        for txt_l, col_l, fnt_l in lines:
            c.create_text(tx + 10, cy_t, text=txt_l, fill=col_l, font=fnt_l, anchor="w", tags="yr_tooltip")
            cy_t += 17

    def _export_yearly_excel(self):
        yr_raw = self.yr_year_var.get()
        yr_filter = "all" if (not yr_raw or yr_raw == "Все годы") else yr_raw
        eff_rep = get_reports_dir(self.settings)
        yr_tag = yr_filter if yr_filter != "all" else "Все периоды"
        out_path = filedialog.asksaveasfilename(
            title="Сохранить годовой отчёт Excel",
            initialdir=str(eff_rep),
            initialfile=f"Годовая динамика КПД ({yr_tag}).xlsx",
            defaultextension=".xlsx",
            filetypes=[("Книга Excel (*.xlsx)", "*.xlsx")],
        )
        if not out_path:
            return
        try:
            ka.build_yearly_workbook(self.history_store, output_path=out_path, year_filter=yr_filter, settings=self.settings)
        except PermissionError:
            messagebox.showerror("Файл занят", f"Закройте файл «{Path(out_path).name}» в Excel и повторите.")
            return
        except Exception as e:
            messagebox.showerror("Ошибка выгрузки", f"Не удалось создать годовой отчёт:\n{e}")
            return
        self.status_text.set(f"Годовой отчёт сохранён: {Path(out_path).name}")
        messagebox.showinfo("Годовой отчёт готов", f"Файл успешно создан:\n{out_path}")
        if self.open_after_save.get():
            open_file_in_os(out_path)

    def _open_send_yearly_tg_dialog(self):
        yr_raw = self.yr_year_var.get()
        yr_filter = "all" if (not yr_raw or yr_raw == "Все годы") else yr_raw
        yr_tag = f"{yr_filter} год" if yr_filter != "all" else "Все периоды"

        data = ka.build_yearly_analytics(
            self.history_store,
            year_filter=yr_filter,
            excluded_staff=self.settings.get("excluded_staff"),
        )
        if not data["periods"]:
            messagebox.showwarning(
                "Нет данных за год",
                "В истории пока нет сохранённых месяцев за выбранный период.\n\n"
                "Нажмите «Собрать из .xlsx», чтобы загрузить готовые отчёты, или сформируйте отчёт на вкладке «Отчет и КПД».",
            )
            return

        creds = self._get_telegram_creds()
        if not creds:
            return

        has_mgrs = bool(creds["managers"])
        summary_text = ka.format_yearly_summary_text(
            self.history_store,
            year_filter=yr_filter,
            settings=self.settings,
        )

        dlg = tk.Toplevel(self)
        apply_window_icon(dlg)
        dlg.title(f"Отправка годового отчёта в Telegram — {yr_tag}")
        dlg.geometry("620x480")
        dlg.minsize(480, 380)
        dlg.transient(self)
        dlg.grab_set()
        dlg.configure(bg=self._pal()["bg"])

        send_txt_var = tk.BooleanVar(value=True)
        send_xlsx_var = tk.BooleanVar(value=True)

        top_f = ttk.Frame(dlg, padding=(14, 10, 14, 6))
        top_f.pack(side="top", fill="x")
        rec_row, rec_vars = self._build_tg_recipients_row(
            top_f,
            creds=creds,
            default_work=not has_mgrs,
            default_manager=has_mgrs,
            default_admins=False,
        )
        rec_row.pack(fill="x", pady=(0, 6))

        chk_r = ttk.Frame(top_f)
        chk_r.pack(fill="x")
        ttk.Checkbutton(chk_r, text="Сопроводительный текст с итогами", variable=send_txt_var).pack(side="left", padx=(0, 14))
        ttk.Checkbutton(chk_r, text=f"Полный годовой Excel ({yr_tag}).xlsx", variable=send_xlsx_var).pack(side="left")

        y_last, _ = self._build_tg_last_send_bar(dlg, kind="Годовой отчёт", period=yr_tag)
        y_last.pack(side="bottom", fill="x")

        btn_f = ttk.Frame(dlg, padding=(14, 8, 14, 10))
        btn_f.pack(side="bottom", fill="x")

        box = ttk.Frame(dlg, padding=(14, 0, 14, 0))
        box.pack(side="top", fill="both", expand=True)
        txt = tk.Text(box, wrap="word", font=("Segoe UI", 10), bg=self._pal()["surface"], fg=self._pal()["fg"], relief="solid", bd=1, padx=12, pady=10)
        vsb = ttk.Scrollbar(box, orient="vertical", command=txt.yview)
        txt.configure(yscrollcommand=vsb.set)
        txt.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        txt.insert("1.0", summary_text)

        def _send():
            targets = self._resolve_selected_tg_targets(creds, rec_vars, parent_dlg=dlg)
            if not targets:
                return
            if not (send_txt_var.get() or send_xlsx_var.get()):
                messagebox.showwarning("Ничего не выбрано", "Отметьте текст и/или Excel-файл.", parent=dlg)
                return

            content = txt.get("1.0", "end").strip() if send_txt_var.get() else ""
            salon_nm = str(self.settings.get("salon_name") or "").strip()
            salon_sfx = f" ({salon_nm})" if salon_nm else ""
            safe_tag = re.sub(r"[^\w\-. ]+", "_", yr_filter if yr_filter != "all" else "Все периоды").strip()

            try:
                self.config(cursor="wait")
                dlg.config(cursor="wait")
                dlg.update_idletasks()
                with tempfile.TemporaryDirectory() as tmpd:
                    tmp_xlsx = None
                    if send_xlsx_var.get():
                        tmp_xlsx = str(Path(tmpd) / f"Годовая динамика КПД ({safe_tag}).xlsx")
                        ka.build_yearly_workbook(
                            self.history_store,
                            output_path=tmp_xlsx,
                            year_filter=yr_filter,
                            settings=self.settings,
                        )
                    res = ka.tg_broadcast_payload(
                        bot_token=creds["bot_token"],
                        targets=targets,
                        text=content,
                        xlsx_path=tmp_xlsx,
                        xlsx_caption=f"📈 Годовая аналитика{salon_sfx} — {yr_tag}",
                    )
            finally:
                self.config(cursor="")
                dlg.config(cursor="")

            self._show_tg_broadcast_result(res, parent_dlg=dlg, close_on_success=True, log_kind="Годовой отчёт", log_period=yr_tag)

        ttk.Button(btn_f, text="Отмена", command=dlg.destroy).pack(side="right")
        self._make_tg_button(btn_f, "Отправить сейчас", _send, style="Accent.TButton").pack(side="right", padx=(0, 8))

    # ------------------------------------------------------------------
    # ВКЛАДКА 2: УСЛУГИ И ПРАВИЛА КПД (УНИВЕРСАЛЬНЫЙ КАТАЛОГ ДЛЯ ЛЮБОГО САЛОНА)
    # ------------------------------------------------------------------
    def _on_new_svc_cat_changed(self, _event=None):
        cat_code = ka.LABEL_TO_CATEGORY.get(self.new_svc_cat.get().strip().lower(), "main")
        if cat_code == "main":
            self.new_svc_weight.set("1")
            self.new_svc_dopy.set("0")
            self.new_svc_price.set("0")
        elif cat_code == "complex":
            self.new_svc_weight.set("2")
            self.new_svc_dopy.set("0")
            self.new_svc_price.set("0")
        else:
            self.new_svc_weight.set("1")
            self.new_svc_dopy.set("1")

    def _build_prices_tab(self):
        p = self._pal()
        ttk.Label(self.tab_prices, text="Каталог всех услуг и правила расчёта КПД", style="Title.TLabel").pack(anchor="w", pady=(0, 3))
        ttk.Label(
            self.tab_prices,
            text="Управляйте всеми услугами заведения: «В КПД», «Коэфф. КПД» (×1, ×2, ×4, ×5...), «Допов (шт.)» и «Цена допа (₽)».",
            style="Muted.TLabel",
        ).pack(anchor="w", pady=(0, 6))

        add_box = ttk.LabelFrame(self.tab_prices, text="Добавить услугу в каталог", padding=(10, 5))
        add_box.pack(fill="x", pady=(0, 6))
        add_box.columnconfigure(1, weight=1)
        cat_values = [ka.CATEGORY_LABELS[c] for c in ka.SERVICE_CATEGORIES]

        ttk.Label(add_box, text="Категория", style="Muted.TLabel").grid(row=0, column=0, sticky="w", padx=(0, 6))
        ttk.Label(add_box, text="Название услуги (как в YCLIENTS)", style="Muted.TLabel").grid(row=0, column=1, sticky="w", padx=(0, 6))
        ttk.Label(add_box, text="В КПД", style="Muted.TLabel").grid(row=0, column=2, padx=4)
        ttk.Label(add_box, text="Коэфф.", style="Muted.TLabel").grid(row=0, column=3, padx=4)
        ttk.Label(add_box, text="Допов", style="Muted.TLabel").grid(row=0, column=4, padx=4)
        ttk.Label(add_box, text="Цена ₽", style="Muted.TLabel").grid(row=0, column=5, padx=4)

        cb_cat = ttk.Combobox(add_box, textvariable=self.new_svc_cat, values=cat_values, state="readonly", width=11)
        cb_cat.grid(row=1, column=0, sticky="w", padx=(0, 6))
        cb_cat.bind("<<ComboboxSelected>>", self._on_new_svc_cat_changed)
        ent_new_name = ttk.Entry(add_box, textvariable=self.new_svc_name)
        ent_new_name.grid(row=1, column=1, sticky="ew", padx=(0, 6))
        ttk.Checkbutton(add_box, variable=self.new_svc_inc).grid(row=1, column=2, padx=4)
        ttk.Entry(add_box, textvariable=self.new_svc_weight, width=5, justify="center").grid(row=1, column=3, padx=4)
        ttk.Entry(add_box, textvariable=self.new_svc_dopy, width=5, justify="center").grid(row=1, column=4, padx=4)
        ent_new_price = ttk.Entry(add_box, textvariable=self.new_svc_price, width=8, justify="right")
        ent_new_price.grid(row=1, column=5, padx=(4, 8))
        ttk.Button(add_box, text="+ Добавить", command=self._add_new_addon_row).grid(row=1, column=6)
        ent_new_name.bind("<Return>", lambda _e: self._add_new_addon_row())
        ent_new_price.bind("<Return>", lambda _e: self._add_new_addon_row())

        filter_bar = ttk.Frame(self.tab_prices)
        filter_bar.pack(fill="x", pady=(0, 4))
        ttk.Label(filter_bar, text="Поиск:").pack(side="left", padx=(0, 4))
        ttk.Entry(filter_bar, textvariable=self.svc_search_var, width=26).pack(side="left", padx=(0, 4))
        ttk.Button(filter_bar, text="×", width=3, command=lambda: self.svc_search_var.set("")).pack(side="left", padx=(0, 10))
        ttk.Label(filter_bar, text="Фильтр:").pack(side="left", padx=(0, 4))
        cb_flt = ttk.Combobox(filter_bar, textvariable=self.svc_filter_var, values=["Все", "Основные", "Комплексы", "Доп. услуги", "В КПД", "Исключённые из КПД"], state="readonly", width=19)
        cb_flt.pack(side="left", padx=(0, 10))
        cb_flt.bind("<<ComboboxSelected>>", lambda _e: self._on_svc_filter_changed())
        ttk.Label(filter_bar, textvariable=self.svc_count_var, style="Muted.TLabel").pack(side="right")
        self.svc_search_var.trace_add("write", lambda *_a: self._on_svc_filter_changed())

        bulk_bar = ttk.Frame(self.tab_prices)
        bulk_bar.pack(fill="x", pady=(0, 6))
        ttk.Button(bulk_bar, text="Выбрать видимые", command=self._select_all_visible_services).pack(side="left", padx=(0, 4))
        ttk.Button(bulk_bar, text="Снять", command=self._clear_service_selection).pack(side="left", padx=(0, 8))
        ttk.Label(bulk_bar, textvariable=self.svc_sel_count_var, style="Muted.TLabel").pack(side="left", padx=(0, 10))

        bulk_actions = [
            "Категория → Основная", "Категория → Комплекс", "Категория → Доп. услуга",
            "Включить в КПД", "Исключить из КПД",
            "Задать коэфф. КПД =", "Задать допов (шт.) =", "Задать цену допа (₽) =",
            "Удалить выбранные",
        ]
        cb_bulk = ttk.Combobox(bulk_bar, textvariable=self.svc_bulk_action_var, values=bulk_actions, state="readonly", width=23)
        cb_bulk.pack(side="left", padx=(0, 4))
        cb_bulk.bind("<<ComboboxSelected>>", self._on_bulk_action_changed)
        self.ent_bulk_val = ttk.Entry(bulk_bar, textvariable=self.svc_bulk_val_var, width=7, justify="center")
        self.ent_bulk_val.pack(side="left", padx=(0, 6))
        self._on_bulk_action_changed()
        ttk.Button(bulk_bar, text="Применить", command=self._apply_bulk_service_action).pack(side="left")

        btn_bar = ttk.Frame(self.tab_prices)
        btn_bar.pack(side="bottom", fill="x", pady=(8, 0))
        ttk.Button(btn_bar, text="Загрузить услуги из .xls", command=self._import_services_from_xls).pack(side="left", padx=(0, 6))
        ttk.Button(btn_bar, text="Очистить (новый салон)", command=self._clear_all_services).pack(side="left", padx=(0, 6))
        ttk.Button(btn_bar, text="Сбросить по умолчанию", command=self._reset_prices).pack(side="left")
        ttk.Button(btn_bar, text="Сохранить услуги и правила КПД", style="Accent.TButton", command=self._save_prices_from_ui).pack(side="right")

        self.prices_hdr = tk.Frame(self.tab_prices, bg=p["header_bg"])
        self.prices_hdr.pack(side="top", fill="x")
        self.prices_hdr_labels = []
        for idx, (text, min_px, weight, anchor) in enumerate(self.SERVICES_TABLE_COLS):
            self.prices_hdr.columnconfigure(idx, minsize=min_px, weight=weight)
            lbl = tk.Label(self.prices_hdr, text=text, bg=p["header_bg"], fg=p["header_fg"], font=("Segoe UI", 9, "bold"), anchor=anchor, justify="left" if anchor == "w" else "center", padx=8 if idx == 2 else 4, pady=5)
            lbl.grid(row=0, column=idx, sticky="nsew")
            self.prices_hdr_labels.append(lbl)
        self.prices_hdr_spacer = tk.Frame(self.prices_hdr, bg=p["header_bg"], width=17)
        self.prices_hdr_spacer.grid(row=0, column=len(self.SERVICES_TABLE_COLS), sticky="ns")
        self.prices_hdr.columnconfigure(len(self.SERVICES_TABLE_COLS), minsize=17, weight=0)

        self.prices_scroll = ScrollableFrame(self.tab_prices, height=220)
        self.prices_scroll.set_bg(p["surface"])
        self.prices_scroll.pack(side="top", fill="both", expand=True)
        self.prices_scroll.vsb.bind("<Configure>", self._sync_prices_scrollbar)
        self.prices_container = self.prices_scroll.inner
        self.prices_container.configure(style="White.TFrame")

        self._render_prices_list(reset_working=True)

    def _sync_prices_columns(self):
        if hasattr(self, "prices_hdr") and hasattr(self, "prices_scroll"):
            sync_table_header_and_rows(
                self.prices_hdr,
                [it["frame"] for it in self.price_rows_ui],
                self.SERVICES_TABLE_COLS,
                spacer_frame=getattr(self, "prices_hdr_spacer", None),
                vsb_widget=self.prices_scroll.vsb,
            )

    def _sync_prices_scrollbar(self, event=None):
        sb_w = event.width if (event and event.width > 1) else self.prices_scroll.vsb.winfo_reqwidth()
        if sb_w > 0:
            self.prices_hdr_spacer.configure(width=sb_w)
            self.prices_hdr.columnconfigure(len(self.SERVICES_TABLE_COLS), minsize=sb_w, weight=0)
        self.after_idle(self._sync_prices_columns)

    def _on_bulk_action_changed(self, _event=None):
        self.ent_bulk_val.configure(state="normal" if self.svc_bulk_action_var.get().endswith("=") else "disabled")

    def _sync_visible_services_to_working(self):
        if not self.price_rows_ui:
            return
        for item in self.price_rows_ui:
            w_ref = item["work_ref"]
            old_k = ka._norm_key(w_ref.get("name", ""))
            new_nm = " ".join(item["name_var"].get().strip().split())
            w_ref["name"] = new_nm
            w_ref["category"] = ka.LABEL_TO_CATEGORY.get(item["cat_var"].get().strip().lower(), "main")
            w_ref["include_in_kpd"] = bool(item["inc_var"].get())
            w_ref["kpi_weight_raw"] = item["weight_var"].get().strip()
            w_ref["dopy_count_raw"] = item["dopy_var"].get().strip()
            w_ref["price_raw"] = item["price_var"].get().strip()
            w_ref["kpi_weight"] = ka._clean_num(w_ref["kpi_weight_raw"], allow_float=True, default=w_ref.get("kpi_weight", 1))
            w_ref["dopy_count"] = ka._clean_num(w_ref["dopy_count_raw"], allow_float=True, default=w_ref.get("dopy_count", 0))
            w_ref["price"] = ka._clean_num(w_ref["price_raw"], allow_float=True, default=w_ref.get("price", 0))
            new_k = ka._norm_key(new_nm)
            if item["sel_var"].get():
                self._svc_selected_keys.discard(old_k)
                if new_k:
                    self._svc_selected_keys.add(new_k)
            else:
                self._svc_selected_keys.discard(old_k)
                self._svc_selected_keys.discard(new_k)

    def _on_svc_filter_changed(self):
        if getattr(self, "_rendering_services", False):
            return
        self._sync_visible_services_to_working()
        self._render_prices_list(reset_working=False, keep_dirty=True)

    def _service_matches_filter(self, svc: dict) -> bool:
        q = self.svc_search_var.get().strip().lower().replace("ё", "е")
        if q and q not in ka._norm_key(svc.get("name", "")):
            return False
        flt = self.svc_filter_var.get()
        if flt == "Основные":
            return svc.get("category") == "main"
        if flt == "Комплексы":
            return svc.get("category") == "complex"
        if flt == "Доп. услуги":
            return svc.get("category") == "addon"
        if flt == "В КПД":
            return bool(svc.get("include_in_kpd", True))
        if flt == "Исключённые из КПД":
            return not bool(svc.get("include_in_kpd", True))
        return True

    def _update_sel_count_label(self):
        self.svc_sel_count_var.set(f"Выбрано: {len(self._svc_selected_keys)}")

    def _select_all_visible_services(self):
        for item in self.price_rows_ui:
            item["sel_var"].set(True)
            nk = ka._norm_key(item["name_var"].get())
            if nk:
                self._svc_selected_keys.add(nk)
        self._update_sel_count_label()

    def _clear_service_selection(self):
        self._svc_selected_keys.clear()
        for item in self.price_rows_ui:
            item["sel_var"].set(False)
        self._update_sel_count_label()

    def _apply_bulk_service_action(self):
        self._sync_visible_services_to_working()
        if not self._svc_selected_keys:
            messagebox.showinfo("Ничего не выбрано", "Отметьте галочками нужные услуги слева (или нажмите «Выбрать видимые»).")
            return
        act = self.svc_bulk_action_var.get()
        targets = [s for s in self._svc_working if ka._norm_key(s.get("name", "")) in self._svc_selected_keys]
        if not targets:
            self._svc_selected_keys.clear()
            self._update_sel_count_label()
            return
        if act == "Удалить выбранные":
            if not messagebox.askyesno("Массовое удаление", f"Удалить выбранные услуги ({len(targets)} шт.) из каталога?"):
                return
            self._svc_working = [s for s in self._svc_working if ka._norm_key(s.get("name", "")) not in self._svc_selected_keys]
            self._svc_selected_keys.clear()
        elif act == "Категория → Основная":
            for s in targets:
                s["category"] = "main"
        elif act == "Категория → Комплекс":
            for s in targets:
                s["category"] = "complex"
        elif act == "Категория → Доп. услуга":
            for s in targets:
                s["category"] = "addon"
        elif act == "Включить в КПД":
            for s in targets:
                s["include_in_kpd"] = True
        elif act == "Исключить из КПД":
            for s in targets:
                s["include_in_kpd"] = False
        elif act in ("Задать коэфф. КПД =", "Задать допов (шт.) =", "Задать цену допа (₽) ="):
            val = self._parse_service_num(self.svc_bulk_val_var.get(), act, "массовое редактирование")
            if val is None:
                return
            k_num, k_raw = {
                "Задать коэфф. КПД =": ("kpi_weight", "kpi_weight_raw"),
                "Задать допов (шт.) =": ("dopy_count", "dopy_count_raw"),
                "Задать цену допа (₽) =": ("price", "price_raw"),
            }[act]
            for s in targets:
                s[k_num] = val
                s[k_raw] = str(val)
        self._mark_dirty("services")
        self._render_prices_list(reset_working=False, keep_dirty=True)
        self.status_text.set(f"Массовое действие «{act}» применено к услугам ({len(targets)} шт.). Нажмите «Сохранить услуги и правила КПД».")

    def _render_prices_list(self, reset_working: bool = True, keep_dirty: bool = False):
        if reset_working:
            self._svc_working = [dict(s) for s in self.services]
            self._svc_selected_keys.clear()
        prev_susp = self._suspend_dirty
        self._suspend_dirty = True
        self._rendering_services = True
        try:
            self._render_prices_list_inner()
        finally:
            self._rendering_services = False
            self._suspend_dirty = prev_susp
        if not keep_dirty:
            self._set_dirty("services", False)

    def _render_prices_list_inner(self):
        p = self._pal()
        for w in self.prices_container.winfo_children():
            w.destroy()
        self.price_rows_ui.clear()

        total_cnt = len(self._svc_working)
        visible_list = [s for s in self._svc_working if self._service_matches_filter(s)]
        self.svc_count_var.set(f"Показано {len(visible_list)} из {total_cnt}")
        self._update_sel_count_label()

        if total_cnt == 0:
            ttk.Label(self.prices_container, text="Каталог пуст. Нажмите «Загрузить услуги из .xls» или добавьте услуги вручную выше.", style="WhiteMuted.TLabel", padding=24).pack()
            return
        if not visible_list:
            ttk.Label(self.prices_container, text="По заданному поиску или фильтру услуг не найдено.", style="WhiteMuted.TLabel", padding=24).pack()
            return

        section_titles = {"main": "Основные услуги", "complex": "Комплексные услуги", "addon": "Дополнительные услуги"}
        shown_any_sec = False
        for cat in ka.SERVICE_CATEGORIES:
            cat_items = [s for s in visible_list if s.get("category") == cat]
            if not cat_items:
                continue
            sec = tk.Frame(self.prices_container, bg=p["section_bg"])
            sec.pack(fill="x", pady=(4 if shown_any_sec else 0, 0))
            shown_any_sec = True
            tk.Label(sec, text=f"{section_titles[cat]} ({len(cat_items)})", bg=p["section_bg"], fg=p["section_fg"], font=("Segoe UI", 9, "bold"), anchor="w", padx=10, pady=4).pack(fill="x")
            for idx, svc in enumerate(cat_items):
                self._append_service_row(svc, zebra=(idx % 2 == 1))
        self.after_idle(self._sync_prices_columns)

    def _append_service_row(self, svc: dict, zebra: bool):
        p = self._pal()
        bg = p["zebra"] if zebra else p["surface"]
        row_f = tk.Frame(self.prices_container, bg=bg, pady=2)
        row_f.pack(fill="x")
        for c_idx, (_t, min_px, weight, _a) in enumerate(self.SERVICES_TABLE_COLS):
            row_f.columnconfigure(c_idx, minsize=min_px, weight=weight)

        cat_values = [ka.CATEGORY_LABELS[c] for c in ka.SERVICE_CATEGORIES]
        cat_label = ka.CATEGORY_LABELS.get(svc.get("category", "main"), "Основная")
        nk = ka._norm_key(svc.get("name", ""))

        sel_var = tk.BooleanVar(value=(nk in self._svc_selected_keys))
        cat_var = tk.StringVar(value=cat_label)
        name_var = tk.StringVar(value=svc.get("name", ""))
        inc_var = tk.BooleanVar(value=bool(svc.get("include_in_kpd", True)))
        weight_var = tk.StringVar(value=str(svc.get("kpi_weight_raw", svc.get("kpi_weight", 1))))
        dopy_var = tk.StringVar(value=str(svc.get("dopy_count_raw", svc.get("dopy_count", 0))))
        price_var = tk.StringVar(value=str(svc.get("price_raw", svc.get("price", 0))))

        def _on_sel_toggle():
            cur_k = ka._norm_key(name_var.get())
            if sel_var.get():
                if cur_k:
                    self._svc_selected_keys.add(cur_k)
            else:
                self._svc_selected_keys.discard(cur_k)
            self._update_sel_count_label()

        chk_style = "Zebra.TCheckbutton" if zebra else "Surface.TCheckbutton"
        sel_wrap = tk.Frame(row_f, bg=bg)
        sel_wrap.grid(row=0, column=0)
        ttk.Checkbutton(sel_wrap, variable=sel_var, command=_on_sel_toggle, style=chk_style, cursor="hand2").pack()
        ttk.Combobox(row_f, textvariable=cat_var, values=cat_values, state="readonly", width=11).grid(row=0, column=1, padx=(4, 4), pady=1)
        ttk.Entry(row_f, textvariable=name_var).grid(row=0, column=2, sticky="ew", padx=4, pady=1)
        chk_wrap = tk.Frame(row_f, bg=bg)
        chk_wrap.grid(row=0, column=3)
        ttk.Checkbutton(chk_wrap, variable=inc_var, style=chk_style, cursor="hand2").pack()
        ttk.Entry(row_f, textvariable=weight_var, width=5, justify="center").grid(row=0, column=4, padx=4, pady=1)
        ttk.Entry(row_f, textvariable=dopy_var, width=5, justify="center").grid(row=0, column=5, padx=4, pady=1)
        ttk.Entry(row_f, textvariable=price_var, width=8, justify="right").grid(row=0, column=6, padx=4, pady=1)

        row_item = {
            "work_ref": svc, "sel_var": sel_var, "cat_var": cat_var, "name_var": name_var,
            "inc_var": inc_var, "weight_var": weight_var, "dopy_var": dopy_var, "price_var": price_var, "frame": row_f,
        }
        for v in (cat_var, name_var, inc_var, weight_var, dopy_var, price_var):
            v.trace_add("write", lambda *_a: self._mark_dirty("services"))
        ttk.Button(row_f, text="×", width=3, command=lambda item=row_item: self._remove_addon_row(item)).grid(row=0, column=7, padx=4, pady=1)
        self.price_rows_ui.append(row_item)

    def _parse_service_num(self, raw_str: str, field_title: str, svc_name: str):
        s = str(raw_str).strip().replace(" ", "").replace(",", ".")
        if s == "":
            return 0
        try:
            v = float(s)
            if v < 0:
                raise ValueError()
            return int(v) if v.is_integer() else round(v, 2)
        except ValueError:
            messagebox.showerror("Некорректное число", f"Проверьте поле «{field_title}» для услуги:\n«{svc_name}»")
            return None

    def _add_new_addon_row(self):
        name = " ".join(self.new_svc_name.get().strip().split())
        if not name:
            messagebox.showwarning("Введите название", "Укажите название услуги (точно как в YCLIENTS).")
            return
        cat_code = ka.LABEL_TO_CATEGORY.get(self.new_svc_cat.get().strip().lower(), "addon")
        w_val = self._parse_service_num(self.new_svc_weight.get(), "Коэфф. КПД", name)
        if w_val is None:
            return
        d_val = self._parse_service_num(self.new_svc_dopy.get(), "Допов (шт.)", name)
        if d_val is None:
            return
        p_val = self._parse_service_num(self.new_svc_price.get(), "Цена допа", name)
        if p_val is None:
            return

        cur_list = self._collect_services_from_ui()
        if cur_list is None:
            return
        if any(ka._norm_key(s["name"]) == ka._norm_key(name) for s in cur_list):
            messagebox.showwarning("Дубликат услуги", f"Услуга «{name}» уже есть в каталоге.")
            return
        cur_list.append({"name": name, "category": cat_code, "include_in_kpd": bool(self.new_svc_inc.get()), "kpi_weight": w_val, "dopy_count": d_val, "price": p_val})
        self.services = cur_list
        self.prices = ka.services_to_prices_dict(self.services)
        ka.save_services(self.services)
        self.new_svc_name.set("")
        self._render_prices_list(reset_working=True)
        self._refresh_unknown_services_banner()
        self._refresh_previews()
        self.status_text.set(f"Добавлена услуга «{name}» и сохранена в services.json.")

    def _remove_addon_row(self, row_item: dict):
        name = row_item["name_var"].get().strip() or "(без названия)"
        if not messagebox.askyesno("Удалить услугу?", f"Удалить услугу «{name}» из каталога?"):
            return
        self._sync_visible_services_to_working()
        w_ref = row_item["work_ref"]
        self._svc_working = [s for s in self._svc_working if s is not w_ref]
        self._svc_selected_keys.discard(ka._norm_key(name))
        self._save_prices_from_ui(show_dialog=False, skip_sync=True)
        self.status_text.set(f"Удалена услуга «{name}».")

    def _import_services_from_xls(self):
        xls_path = self.dyn_filepath.get().strip()
        if not xls_path or not os.path.exists(xls_path):
            xls_path = filedialog.askopenfilename(
                title="Выберите выгрузку YCLIENTS «Динамика по сотрудникам» (.xls)",
                initialdir=str(get_downloads_dir(self.settings)),
                filetypes=[("Файлы Excel 97-2003 (*.xls)", "*.xls"), ("Все файлы", "*.*")],
            )
            if not xls_path:
                return
        try:
            discovered = ka.discover_services_from_xls(xls_path, service_aliases=self.settings.get("service_aliases"), ignored_services=self.settings.get("ignored_services"))
        except Exception as e:
            messagebox.showerror("Ошибка чтения .xls", f"Не удалось прочитать услуги из файла:\n{e}")
            return
        if not discovered:
            messagebox.showinfo("Услуги не найдены", "В выбранном файле не удалось найти услуги.")
            return
        cur_list = self._collect_services_from_ui()
        if cur_list is None:
            return
        existing_keys = {ka._norm_key(s["name"]) for s in cur_list}
        added = [s for s in discovered if ka._norm_key(s["name"]) not in existing_keys]
        if not added:
            messagebox.showinfo("Новых услуг нет", "Все услуги из этого .xls файла уже есть в вашем каталоге.")
            return
        cur_list.extend(added)
        self.services = cur_list
        self.prices = ka.services_to_prices_dict(self.services)
        ka.save_services(self.services)
        self._render_prices_list(reset_working=True)
        self._refresh_unknown_services_banner()
        self._refresh_previews()
        self.status_text.set(f"Загружено новых услуг из .xls: {len(added)}. Проверьте их коэффициенты и цены.")
        messagebox.showinfo("Услуги импортированы", f"Добавлено новых услуг из файла «{Path(xls_path).name}»: {len(added)}.\n\nПроверьте для них категорию, галочку «В КПД», коэффициент, кол-во допов и цену, затем нажмите «Сохранить».")

    def _clear_all_services(self):
        if not messagebox.askyesno("Очистить весь каталог услуг?", "Удалить все услуги из списка (удобно при настройке программы для нового заведения)?\n\nПосле очистки вы сможете сразу нажать «Загрузить услуги из .xls»."):
            return
        self.services = []
        self.prices = {}
        ka.save_services(self.services)
        self._render_prices_list(reset_working=True)
        self._refresh_unknown_services_banner()
        self._refresh_previews()
        self.status_text.set("Каталог услуг очищен. Нажмите «Загрузить услуги из .xls» для импорта услуг вашего салона.")

    # ------------------------------------------------------------------
    # ВКЛАДКА 3: НАСТРОЙКИ (3 ПОДВКЛАДКИ)
    # ------------------------------------------------------------------
    def _refresh_header_title(self):
        self.title(f"{APP_NAME}  v {APP_VERSION}")
        salon = str(self.settings.get("salon_name") or "").strip()
        active_b = self._get_active_branch_obj()
        display_lbl = salon or str(active_b.get("name") or "").strip() or APP_NAME
        self.header_title_var.set(display_lbl)
        if hasattr(self, "header_period_var"):
            period = str(self.selected_period.get() or "").strip() if hasattr(self, "selected_period") else ""
            self.header_period_var.set(f"•  {period}" if period else "")

    def _refresh_branch_combo(self):
        if not hasattr(self, "branch_combo"):
            return
        branches = self.branches_cfg.get("branches") or []
        self.branch_combo["values"] = [b["name"] for b in branches]
        self.branch_name_var.set(self._get_active_branch_obj()["name"])

    def _open_branches_dialog(self):
        BranchesDialog(self)

    def _on_branch_combo_selected(self, _event=None):
        chosen_name = self.branch_name_var.get()
        target = next((b for b in (self.branches_cfg.get("branches") or []) if b["name"] == chosen_name), None)
        if not target or target["id"] == self.branches_cfg.get("active_branch"):
            return
        if not self._switch_to_branch_id(target["id"]):
            self._refresh_branch_combo()

    def _switch_to_branch_id(self, branch_id: str, force: bool = False) -> bool:
        if not force:
            dirty_items = []
            if self.dirty_manual and self.masters and self.selected_period.get():
                dirty_items.append("введённые цифры по мастерам")
            if self.dirty_services:
                dirty_items.append("каталог услуг и правил КПД")
            if self.dirty_settings:
                dirty_items.append("настройки программы")
            if dirty_items:
                ans = messagebox.askyesnocancel(
                    "Несохранённые изменения",
                    "Перед переключением филиала остались несохранённые изменения:\n• "
                    + "\n• ".join(dirty_items)
                    + "\n\nСохранить их перед переключением?",
                )
                if ans is None:
                    return False
                if ans is True:
                    if self.dirty_services and not self._save_prices_from_ui(show_dialog=False):
                        return False
                    if self.dirty_settings and not self._save_settings_from_ui(show_dialog=False):
                        return False
                    if self.dirty_manual and self.masters and self.selected_period.get():
                        self._save_manual_inputs_only(show_dialog=False)

        target = next((b for b in (self.branches_cfg.get("branches") or []) if b["id"] == branch_id), None)
        if not target:
            return False

        self.branches_cfg["active_branch"] = target["id"]
        ka.save_branches_config(APP_DIR, self.branches_cfg)
        self.current_branch_dir = ka.apply_branch_paths(ka.get_branch_dir(APP_DIR, target))

        prev_susp = self._suspend_dirty
        self._suspend_dirty = True
        try:
            self.prices = ka.load_prices()
            self.services = ka.load_services(fallback_prices=self.prices)
            self.prices = ka.services_to_prices_dict(self.services)
            self.settings = ka.load_settings()
            self.telegram_contacts = ka.load_telegram_contacts(settings=self.settings)
            self.telegram_log = ka.load_telegram_log()
            self.new_clients_store = ka.load_new_clients_store()
            self.completed_store = ka.load_completed_records_store()
            self.skipped_masters_store = ka.load_skipped_masters_store()
            self.history_store = ka.load_history_store()

            self.dyn_filepath.set("")
            self.ret_filepath.set("")
            self.selected_period.set("")
            self.period_combo["values"] = []
            self.periods, self.all_masters, self.masters = [], [], []
            self.all_retention_data = self.retention_data = None
            self.retention_map, self.prev_period_name, self.prev_metrics = {}, None, {}
            self._unknown_services_in_xls = []

            for w in self.masters_container.winfo_children():
                w.destroy()
            self.master_rows_ui.clear()
            ttk.Label(self.masters_container, text=f"Филиал «{target['name']}». Загрузите файл «Динамика по сотрудникам (.xls)» выше.", style="WhiteMuted.TLabel", padding=24).pack()

            self._sync_settings_vars()
            self._refresh_branch_combo()
            self._refresh_header_title()
            self._render_prices_list(reset_working=True)
            self._render_filters_lists()
            self._refresh_history_info_label()
            self._refresh_banner_text()
            self._refresh_unknown_services_banner()
            self._refresh_file_freshness_badges()
            self._refresh_kpi_cards()
            self._sync_motivation_challenge_controls()
            self._refresh_motivation_tab()
            self._refresh_yearly_tab()

            new_theme = self.settings.get("theme", "light")
            if new_theme in THEMES and new_theme != self.theme_name:
                self.theme_name = new_theme
                self._apply_theme()

            self._settings_unlocked = False
            self._apply_settings_lock_view()
            if ka.is_settings_pin_active(self.settings):
                try:
                    if self.notebook.index(self.notebook.select()) == self.TAB_SETTINGS:
                        self._suppress_tab_guard = True
                        self.notebook.select(self.TAB_MAIN)
                        self._last_tab_index = self.TAB_MAIN
                        self._suppress_tab_guard = False
                except Exception:
                    pass
            self._set_dirty("manual", False)
            self._set_dirty("services", False)
            self._set_dirty("settings", False)
        finally:
            self._suspend_dirty = prev_susp

        self._auto_discover_files()
        self.status_text.set(f"Переключено на филиал «{target['name']}» ({self.current_branch_dir}).")
        return True

    def _toggle_theme(self):
        self.theme_name = "dark" if self.theme_name == "light" else "light"
        self.settings["theme"] = self.theme_name
        ka.save_settings(self.settings)
        self._apply_theme()
        msg_t = "Включена тёмная тема" if self.theme_name == "dark" else "Включена светлая тема"
        self.status_text.set(msg_t + ".")
        self.show_toast(msg_t, kind="info", duration_ms=1800)

    def _apply_theme(self):
        self._setup_styles()
        p = self._pal()
        try:
            if hasattr(self, "hdr_sep"):
                self.hdr_sep.config(bg=p["sidebar_border"])
            if hasattr(self, "fresh_banner_holder"):
                self.fresh_banner_holder.config(bg=p["bg"])
                self.fresh_banner.config(bg=p["fresh_bg"], highlightbackground=p["toast_ok_border"])
                self.lbl_fresh_banner.config(bg=p["fresh_bg"], fg=p["fresh_fg"])
            if hasattr(self, "update_banner_holder"):
                self.update_banner_holder.config(bg=p["bg"])
                self.update_banner.config(bg=p["banner_bg"], highlightbackground=p["banner_border"])
                self.lbl_update_banner.config(bg=p["banner_bg"], fg=p["banner_fg"])
            if hasattr(self.notebook, "apply_theme"):
                self.notebook.apply_theme()
            self.status_bar.config(bg=p["status_bg"])
            self.lbl_status_main.config(bg=p["status_bg"], fg=p["status_fg"])
            self.lbl_status_ver.config(bg=p["status_bg"], fg=p["status_ver"])
            self.info_banner.config(bg=p["banner_bg"], highlightbackground=p["banner_border"])
            self.lbl_info_banner.config(bg=p["banner_bg"], fg=p["banner_fg"])
            if hasattr(self, "mot_banner"):
                self.mot_banner.config(bg=p["banner_bg"], highlightbackground=p["banner_border"])
                self.lbl_mot_banner.config(bg=p["banner_bg"], fg=p["banner_fg"])
                if hasattr(self, "mot_goods_banner"):
                    self.mot_goods_banner.config(bg=p["banner_bg"], highlightbackground=p["banner_border"])
                    self.lbl_mot_goods_banner.config(bg=p["banner_bg"], fg=p["banner_fg"])
                self._style_motivation_tree_tags()
            self.unknown_svc_banner.config(bg=p["warn_bg"], highlightbackground=p["warn_border"])
            self.lbl_unknown_svc.config(bg=p["warn_bg"], fg=p["warn_fg"])
            self.hdr_frame.config(bg=p["header_bg"])
            self.hdr_scroll_spacer.config(bg=p["header_bg"])
            for w in self.hdr_frame.winfo_children():
                if isinstance(w, tk.Label):
                    w.config(bg=p["header_bg"], fg=p["header_fg"])
            self.prices_hdr.config(bg=p["header_bg"])
            self.prices_hdr_spacer.config(bg=p["header_bg"])
            for lbl in getattr(self, "prices_hdr_labels", []):
                lbl.config(bg=p["header_bg"], fg=p["header_fg"])
            for sc_attr, col_key in (
                ("masters_scroll", "surface"), ("prices_scroll", "surface"),
                ("excl_scroll", "surface"), ("ign_scroll", "surface"), ("alias_scroll", "surface"), ("tg_contacts_scroll", "surface"),
                ("gen_settings_scroll", "bg"), ("bon_settings_scroll", "bg"), ("tg_settings_scroll", "bg"), ("bkp_settings_scroll", "bg"),
            ):
                sc_w = getattr(self, sc_attr, None)
                if sc_w is not None and hasattr(sc_w, "set_bg"):
                    sc_w.set_bg(p[col_key])
            if hasattr(self, "yr_canvas"):
                self.yr_canvas.config(bg=p["chart_bg"], highlightbackground=p["chart_border"])
            if hasattr(self, "about_hero_card"):
                self.about_hero_card.config(bg=p["card_bg"], highlightbackground=p["card_border"])
                for w_a in getattr(self, "_about_hero_bgs", []):
                    w_a.config(bg=p["card_bg"])
                if hasattr(self, "lbl_about_title"):
                    self.lbl_about_title.config(bg=p["card_bg"], fg=p["title"])
                if hasattr(self, "lbl_about_sub"):
                    self.lbl_about_sub.config(bg=p["card_bg"], fg=p["fg"])
                if hasattr(self, "lbl_about_dev"):
                    self.lbl_about_dev.config(bg=p["card_bg"], fg=p["link_fg"])
            for txt_attr in ("help_txt", "about_txt", "history_txt"):
                tw = getattr(self, txt_attr, None)
                if tw is not None:
                    tw.config(bg=p["surface"], fg=p["fg"])
                    for tag_n, fg_k in (("heading", "title"), ("body", "fg"), ("ver_latest", "title"), ("ver_old", "fg"), ("desc", "fg"), ("sep", "sep_fg")):
                        try:
                            tw.tag_configure(tag_n, foreground=p[fg_k])
                        except Exception:
                            pass
                    for link_t in ("link_dyn", "link_ret"):
                        try:
                            tw.tag_configure(link_t, foreground=p["link_fg"])
                        except Exception:
                            pass
        except Exception:
            pass

        self._sync_visible_services_to_working()
        self._render_prices_list(reset_working=False, keep_dirty=self.dirty_services)
        self._render_filters_lists()
        if self.masters and self.selected_period.get():
            cur_comp, cur_new, _ = self._collect_manual_inputs(require_completed=False)
            was_dirty = self.dirty_manual
            self._populate_masters_table()
            prev_susp = self._suspend_dirty
            self._suspend_dirty = True
            try:
                for row_entry in self.master_rows_ui:
                    sn = row_entry["sname"]
                    if sn in cur_comp:
                        row_entry["comp_var"].set(str(cur_comp[sn]))
                    if sn in cur_new:
                        row_entry["new_var"].set(str(cur_new[sn]))
            finally:
                self._suspend_dirty = prev_susp
            self._set_dirty("manual", was_dirty)
            self._refresh_previews()
        self._draw_yearly_chart()

    def _refresh_unknown_services_banner(self):
        if not hasattr(self, "unknown_svc_banner"):
            return
        period_name = self.selected_period.get()
        if not self.masters:
            self._unknown_services_in_xls = []
            self.unknown_svc_banner.pack_forget()
            return
        unknown = ka.find_unknown_services_in_masters(
            masters=self.masters, services=self.services,
            period_name=period_name or None, ignored_services=self.settings.get("ignored_services"),
        )
        self._unknown_services_in_xls = unknown
        if not unknown:
            self.unknown_svc_banner.pack_forget()
            return
        preview_list = ", ".join(unknown[:4]) + (f" и ещё {len(unknown) - 4}" if len(unknown) > 4 else "")
        self.lbl_unknown_svc.config(text=f"⚠ В выгрузке найдено новых услуг ({len(unknown)} шт., пока не учитываются в КПД): {preview_list}")
        self.unknown_svc_banner.pack(fill="x", pady=(0, 8))

    def _quick_add_unknown_services(self):
        if not self._unknown_services_in_xls:
            return
        new_entries = ka.build_entries_for_unknown_services(
            unknown_names=self._unknown_services_in_xls,
            xls_path=self.dyn_filepath.get().strip(),
            service_aliases=self.settings.get("service_aliases"),
            ignored_services=self.settings.get("ignored_services"),
        )
        existing_keys = {ka._norm_key(s["name"]) for s in self.services}
        added = [e for e in new_entries if ka._norm_key(e["name"]) not in existing_keys]
        if not added:
            self._refresh_unknown_services_banner()
            return
        self.services.extend(added)
        self.prices = ka.services_to_prices_dict(self.services)
        ka.save_services(self.services)
        self._render_prices_list(reset_working=True)
        self._refresh_unknown_services_banner()
        self._refresh_previews()
        self.status_text.set(f"Добавлено новых услуг в каталог: {len(added)}. Проверьте их цены и коэффициенты во вкладке «Услуги и КПД».")
        if messagebox.askyesno(
            "Услуги добавлены в каталог",
            f"Добавлено новых услуг: {len(added)} шт.\n• "
            + "\n• ".join(e["name"] for e in added[:8])
            + (f"\n... и ещё {len(added) - 8}" if len(added) > 8 else "")
            + "\n\nОткрыть вкладку «Услуги и КПД», чтобы сразу задать им коэффициенты и цены?",
        ):
            self.notebook.select(self.TAB_SERVICES)

    def _open_setup_wizard(self, is_first_run: bool = False):
        SetupWizardDialog(self, is_first_run=is_first_run)

    def _apply_post_wizard_refresh(self, loaded_xls_path: str = ""):
        self._sync_settings_vars()
        self._refresh_header_title()
        self._render_prices_list()
        self._render_filters_lists()
        self._refresh_history_info_label()
        if loaded_xls_path and os.path.exists(loaded_xls_path):
            self._load_dynamics_file(loaded_xls_path, silent=True)
        else:
            self._apply_staff_filters_and_refresh()
        self._refresh_banner_text()
        self._refresh_previews()
        self.status_text.set("Первоначальная настройка сохранена! Программа готова к работе.")

    def _sync_settings_vars(self):
        prev_susp = self._suspend_dirty
        self._suspend_dirty = True
        try:
            self.salon_name_var.set(self.settings.get("salon_name", ""))
            self.kpd_thr_var.set(f"{float(self.settings.get('kpd_min_threshold', ka.KPD_MIN_THRESHOLD)):.2f}")
            self.kpd_good_var.set(f"{float(self.settings.get('kpd_good_threshold', ka.KPD_GOOD_THRESHOLD)):.2f}")
            self.ret_thr_var.set(ka._format_threshold_pct(self.settings.get("retention_min_threshold_pct", ka.RETENTION_MIN_THRESHOLD_PCT)))
            self.ret_good_var.set(ka._format_threshold_pct(self.settings.get("retention_good_threshold_pct", ka.RETENTION_GOOD_THRESHOLD_PCT)))
            self.open_after_save.set(bool(self.settings.get("open_after_save", True)))
            self.dl_dir_var.set(self.settings.get("downloads_dir", ""))
            self.rep_dir_var.set(self.settings.get("reports_dir", ""))
            b = dict(ka.DEFAULT_BONUSES)
            b.update(self.settings.get("bonuses") or {})
            self.bon_enabled_var.set(bool(b["enabled"]))
            self.bon_t1_kpd_var.set(f"{float(b['tier1_min_kpd']):.2f}")
            self.bon_t1_pct_var.set(f"{float(b['tier1_dopy_pct']):g}")
            self.bon_t2_kpd_var.set(f"{float(b['tier2_min_kpd']):.2f}")
            self.bon_t2_pct_var.set(f"{float(b['tier2_dopy_pct']):g}")
            self.bon_goods_pct_var.set(f"{float(b['goods_pct']):g}")
            self.bon_lead_kpd_var.set(f"{float(b['leader_kpd_bonus']):g}")
            self.bon_lead_dopy_var.set(f"{float(b['leader_dopy_bonus']):g}")
            self.bon_ret_enabled_var.set(bool(b["retention_bonus_enabled"]))
            self.bon_ret_pct_var.set(ka._format_threshold_pct(b["retention_min_pct"]))
            self.bon_ret_amt_var.set(f"{float(b['retention_bonus_amount']):g}")
            self.bon_goods_plan_enabled_var.set(bool(b.get("goods_bonus_enabled", False)))
            self.bon_goods_min_sales_var.set(f"{float(b.get('goods_min_sales', 50000)):g}")
            self.bon_goods_plan_amt_var.set(f"{float(b.get('goods_bonus_amount', 20000)):g}")
            self.bon_team_goods_goal_var.set(f"{float(b.get('team_goods_goal', 0)):g}")
            self.bon_team_goods_amt_var.set(f"{float(b.get('team_goods_bonus', 0)):g}")
            self.bon_team_dopy_goal_var.set(f"{float(b.get('team_dopy_goal', 0)):g}")
            self.bon_team_dopy_amt_var.set(f"{float(b.get('team_dopy_bonus', 0)):g}")
            t = dict(ka.DEFAULT_TELEGRAM)
            t.update(self.settings.get("telegram") or {})
            self.tg_enabled_var.set(bool(t["enabled"]))
            self._saved_tg_token = str(t.get("bot_token") or "").strip()
            self.tg_token_var.set("")
            self.tg_chat_id_var.set(str(t.get("chat_id") or ""))
            self.tg_thread_id_var.set(str(t.get("thread_id") or ""))
            self.tg_send_png_var.set(bool(t.get("send_png", True)))
            self.tg_send_xlsx_var.set(bool(t.get("send_xlsx", False)))
            self.tg_send_xlsx_mgr_var.set(bool(t.get("send_xlsx_to_managers", True)))
            sec = dict(ka.DEFAULT_SECURITY)
            sec.update(self.settings.get("security") or {})
            self.sec_warn_excel_var.set(bool(sec.get("warn_excel_in_work_chat", True)))
            ab = dict(ka.DEFAULT_AUTO_BACKUP)
            ab.update(self.settings.get("auto_backup") or {})
            self.ab_enabled_var.set(bool(ab.get("enabled", True)))
            self.ab_on_report_var.set(bool(ab.get("on_report", True)))
            self.ab_interval_var.set(str(int(ab.get("interval_days", 7))))
            self.ab_max_copies_var.set(str(int(ab.get("max_copies", 10))))
            up = dict(ka.DEFAULT_UPDATES)
            up.update(self.settings.get("updates") or {})
            self.upd_enabled_var.set(bool(up.get("enabled", True)))
            self.upd_repo_var.set(str(up.get("github_repo") or ka.DEFAULT_GITHUB_REPO))
            self._refresh_security_ui_state()
            self._refresh_auto_backup_status()
            self._refresh_update_status_hint()
        finally:
            self._suspend_dirty = prev_susp
        if hasattr(self, "notebook"):
            self._set_dirty("settings", False)

    def _attach_settings_dirty_traces(self):
        for v in (
            self.salon_name_var,
            self.kpd_thr_var,
            self.kpd_good_var,
            self.ret_thr_var,
            self.ret_good_var,
            self.dl_dir_var,
            self.rep_dir_var,
            self.bon_enabled_var,
            self.bon_t1_kpd_var,
            self.bon_t1_pct_var,
            self.bon_t2_kpd_var,
            self.bon_t2_pct_var,
            self.bon_goods_pct_var,
            self.bon_lead_kpd_var,
            self.bon_lead_dopy_var,
            self.bon_ret_enabled_var,
            self.bon_ret_pct_var,
            self.bon_ret_amt_var,
            self.bon_goods_plan_enabled_var,
            self.bon_goods_min_sales_var,
            self.bon_goods_plan_amt_var,
            self.bon_team_goods_goal_var,
            self.bon_team_goods_amt_var,
            self.bon_team_dopy_goal_var,
            self.bon_team_dopy_amt_var,
            self.tg_enabled_var,
            self.tg_token_var,
            self.tg_chat_id_var,
            self.tg_thread_id_var,
            self.tg_send_png_var,
            self.tg_send_xlsx_var,
            self.tg_send_xlsx_mgr_var,
            self.sec_warn_excel_var,
            self.ab_enabled_var,
            self.ab_on_report_var,
            self.ab_interval_var,
            self.ab_max_copies_var,
            self.upd_enabled_var,
            self.upd_repo_var,
        ):
            v.trace_add("write", lambda *_a: self._mark_dirty("settings"))

    def _mark_dirty(self, section: str):
        if self._suspend_dirty:
            return
        self._set_dirty(section, True)

    def _set_dirty(self, section: str, is_dirty: bool):
        if section == "manual":
            self.dirty_manual = is_dirty
            tab_idx = self.TAB_MAIN
        elif section == "services":
            self.dirty_services = is_dirty
            tab_idx = self.TAB_SERVICES
        elif section == "settings":
            self.dirty_settings = is_dirty
            tab_idx = self.TAB_SETTINGS
        else:
            return
        if hasattr(self, "notebook") and hasattr(self, "BASE_TAB_TITLES"):
            base = self.BASE_TAB_TITLES[tab_idx].rstrip()
            title = f"{base} *  " if is_dirty else self.BASE_TAB_TITLES[tab_idx]
            try:
                self.notebook.tab(tab_idx, text=title)
            except Exception:
                pass

    def _on_tab_changed(self, _event=None):
        if self._suppress_tab_guard:
            return
        try:
            new_idx = self.notebook.index(self.notebook.select())
        except Exception:
            return
        old_idx = self._last_tab_index
        if new_idx == old_idx:
            return

        if old_idx == self.TAB_SERVICES and self.dirty_services:
            ans = messagebox.askyesnocancel(
                "Несохранённые изменения",
                "На вкладке «Услуги и КПД» есть несохранённые изменения.\n\n"
                "Сохранить их перед переходом?\n"
                "• Да — сохранить и перейти\n"
                "• Нет — отменить изменения и перейти\n"
                "• Отмена — остаться на вкладке",
            )
            if ans is None:
                self._suppress_tab_guard = True
                self.notebook.select(old_idx)
                self._suppress_tab_guard = False
                return
            elif ans is True:
                if not self._save_prices_from_ui(show_dialog=False):
                    self._suppress_tab_guard = True
                    self.notebook.select(old_idx)
                    self._suppress_tab_guard = False
                    return
            else:
                self._render_prices_list()

        elif old_idx == self.TAB_SETTINGS and self.dirty_settings:
            ans = messagebox.askyesnocancel(
                "Несохранённые настройки",
                "На вкладке «Настройки» есть несохранённые изменения.\n\n"
                "Сохранить их перед переходом?\n"
                "• Да — сохранить и перейти\n"
                "• Нет — отменить изменения и перейти\n"
                "• Отмена — остаться на вкладке",
            )
            if ans is None:
                self._suppress_tab_guard = True
                self.notebook.select(old_idx)
                self._suppress_tab_guard = False
                return
            elif ans is True:
                if not self._save_settings_from_ui(show_dialog=False):
                    self._suppress_tab_guard = True
                    self.notebook.select(old_idx)
                    self._suppress_tab_guard = False
                    return
            else:
                self._sync_settings_vars()

        if old_idx == self.TAB_SETTINGS and new_idx != self.TAB_SETTINGS:
            self._settings_unlocked = False
            self._apply_settings_lock_view()

        if new_idx == self.TAB_SETTINGS and ka.is_settings_pin_active(self.settings) and not self._settings_unlocked:
            self._apply_settings_lock_view()
            if not self._prompt_unlock_settings():
                self._suppress_tab_guard = True
                self.notebook.select(old_idx)
                self._suppress_tab_guard = False
                return
            self._settings_unlocked = True
            self._apply_settings_lock_view()

        self._last_tab_index = new_idx
        if new_idx == self.TAB_MAIN:
            self.after_idle(self._sync_masters_columns)
        elif new_idx == self.TAB_SERVICES:
            self.after_idle(self._sync_prices_columns)
        elif new_idx == self.TAB_MOTIVATION:
            self._refresh_motivation_tab()
        elif new_idx == self.TAB_YEARLY:
            self._refresh_yearly_tab()

    def _on_app_close(self):
        dirty_items = []
        if self.dirty_manual and self.masters and self.selected_period.get():
            dirty_items.append("введённые цифры по мастерам")
        if self.dirty_services:
            dirty_items.append("каталог услуг и правил КПД")
        if self.dirty_settings:
            dirty_items.append("настройки программы")

        if dirty_items:
            ans = messagebox.askyesnocancel(
                "Несохранённые изменения",
                "Перед выходом остались несохранённые изменения:\n• "
                + "\n• ".join(dirty_items)
                + "\n\nСохранить их перед закрытием программы?",
            )
            if ans is None:
                return
            if ans is True:
                if self.dirty_services:
                    if not self._save_prices_from_ui(show_dialog=False):
                        return
                if self.dirty_settings:
                    if not self._save_settings_from_ui(show_dialog=False):
                        return
                if self.dirty_manual and self.masters and self.selected_period.get():
                    self._save_manual_inputs_only(show_dialog=False)
        self._save_window_state()
        self.destroy()

    def _refresh_banner_text(self):
        k_min = float(self.settings.get("kpd_min_threshold", ka.KPD_MIN_THRESHOLD))
        k_good = float(self.settings.get("kpd_good_threshold", ka.KPD_GOOD_THRESHOLD))
        r_min = ka._format_threshold_pct(self.settings.get("retention_min_threshold_pct", ka.RETENTION_MIN_THRESHOLD_PCT))
        r_good = ka._format_threshold_pct(self.settings.get("retention_good_threshold_pct", ka.RETENTION_GOOD_THRESHOLD_PCT))
        prev_hint = (
            f"  |  Сравнение Δ к {ka.short_period_label(self.prev_period_name)}"
            if (self.prev_period_name and self.prev_metrics)
            else ""
        )
        self.banner_info_var.set(
            "• Завершённые записи: YCLIENTS → Аналитика → Основные показатели → выбрать период → выбрать мастера → «Завершённых».\n"
            f"• Пороги: красный КПД < {k_min:.2f} / Возвращ. < {r_min}%  |  зелёный КПД ≥ {k_good:.2f} / Возвращ. ≥ {r_good}%{prev_hint}"
        )

    def _on_open_after_save_toggled(self):
        self.settings["open_after_save"] = bool(self.open_after_save.get())
        ka.save_settings(self.settings)

    def _build_settings_tab(self):
        # Экран-заглушка при включённом PIN-коде (чтобы настройки не мелькали до ввода PIN)
        self.settings_lock_frame = ttk.Frame(self.tab_settings, padding=40)
        ttk.Label(self.settings_lock_frame, text="🔒 Вкладка «Настройки» защищена PIN-кодом", style="Title.TLabel").pack(pady=(60, 8))
        ttk.Label(
            self.settings_lock_frame,
            text="Рабочие вкладки («Отчет и КПД», «Инструменты мотивации», «Динамика за год», «Услуги и КПД»)\nдоступны без пароля. Для изменения настроек введите PIN-код руководителя.",
            style="Muted.TLabel",
            justify="center",
        ).pack(pady=(0, 16))
        self._make_icon_button(
            self.settings_lock_frame,
            "key",
            "Ввести PIN-код",
            self._unlock_settings_from_placeholder,
            style="Accent.TButton",
            fallback_icon="🔑",
        ).pack()

        self.settings_content_frame = ttk.Frame(self.tab_settings)
        ttk.Label(self.settings_content_frame, text="Настройки программы", style="Title.TLabel").pack(anchor="w", pady=(0, 4))
        ttk.Label(
            self.settings_content_frame,
            text="Все параметры сохраняются в settings.json (токен бота шифруется средствами Windows DPAPI).",
            style="Muted.TLabel",
        ).pack(anchor="w", pady=(0, 8))

        btn_bar = ttk.Frame(self.settings_content_frame)
        btn_bar.pack(side="bottom", fill="x", pady=(10, 0))
        ttk.Button(btn_bar, text="Сбросить все настройки", command=self._reset_settings).pack(side="left")
        self.btn_lock_settings = self._make_icon_button(btn_bar, "lock", "Заблокировать", self._lock_settings_now, fallback_icon="🔒")
        self.btn_lock_settings.pack(side="left", padx=(8, 0))
        ttk.Button(
            btn_bar,
            text="Сохранить настройки",
            style="Accent.TButton",
            command=self._save_settings_from_ui,
        ).pack(side="right")

        self.settings_nb = ttk.Notebook(self.settings_content_frame)
        self.settings_nb.pack(side="top", fill="both", expand=True)

        self.stab_general = ttk.Frame(self.settings_nb, padding=10)
        self.stab_bonuses = ttk.Frame(self.settings_nb, padding=10)
        self.stab_telegram = ttk.Frame(self.settings_nb, padding=10)
        self.stab_filters = ttk.Frame(self.settings_nb, padding=10)
        self.stab_backup = ttk.Frame(self.settings_nb, padding=10)

        self.settings_nb.add(self.stab_general, text="Пороги и папки")
        self.settings_nb.add(self.stab_bonuses, text="Премии и мотивация")
        self.settings_nb.add(self.stab_telegram, text=" Telegram-бот", image=self._tg_icon_16, compound="left") if self._tg_icon_16 is not None else self.settings_nb.add(self.stab_telegram, text="Telegram-бот")
        self.settings_nb.add(self.stab_filters, text="Сотрудники и синонимы")
        self.settings_nb.add(self.stab_backup, text="Безопасность и бэкап")

        self._build_settings_general_subtab()
        self._build_settings_bonuses_subtab()
        self._build_settings_telegram_subtab()
        self._build_settings_filters_subtab()
        self._build_settings_backup_subtab()
        self._refresh_security_ui_state()
        self._apply_settings_lock_view()

    def _build_settings_general_subtab(self):
        sc = ScrollableFrame(self.stab_general, height=340)
        self.gen_settings_scroll = sc
        sc.pack(fill="both", expand=True)
        sc.set_bg(self._pal()["bg"])
        content = sc.inner

        thr_box = ttk.LabelFrame(content, text="1. Пороги цветовой подсветки KPI (красная и зелёная зоны)", padding=(12, 8))
        thr_box.pack(fill="x", pady=(0, 10))
        thr_box.columnconfigure(3, weight=1)

        ttk.Label(thr_box, text="Показатель", font=("Segoe UI", 9, "bold")).grid(row=0, column=0, sticky="w", padx=(0, 12), pady=(0, 4))
        tk.Label(thr_box, text="Красный (<)", bg="#FFC7CE", fg="#9C0006", font=("Segoe UI", 9, "bold"), padx=8, pady=2).grid(row=0, column=1, padx=6, pady=(0, 4))
        tk.Label(thr_box, text="Зелёный (≥)", bg="#C6EFCE", fg="#006100", font=("Segoe UI", 9, "bold"), padx=8, pady=2).grid(row=0, column=2, padx=6, pady=(0, 4))
        ttk.Label(thr_box, text="Пояснение", font=("Segoe UI", 9, "bold")).grid(row=0, column=3, sticky="w", padx=(10, 0), pady=(0, 4))

        ttk.Label(thr_box, text="КПД сотрудника:").grid(row=1, column=0, sticky="w", padx=(0, 12), pady=5)
        e_kmin = ttk.Entry(thr_box, textvariable=self.kpd_thr_var, width=10, justify="center")
        e_kmin.grid(row=1, column=1, padx=6, pady=5)
        e_kgood = ttk.Entry(thr_box, textvariable=self.kpd_good_var, width=10, justify="center")
        e_kgood.grid(row=1, column=2, padx=6, pady=5)
        ttk.Label(thr_box, text="По умолчанию: красный < 1.30, зелёный ≥ 1.50 (лидер всегда ярко-зелёный).", style="Muted.TLabel").grid(row=1, column=3, sticky="w", padx=(10, 0), pady=5)

        ttk.Label(thr_box, text="Возвращаемость (%):").grid(row=2, column=0, sticky="w", padx=(0, 12), pady=5)
        e_rmin = ttk.Entry(thr_box, textvariable=self.ret_thr_var, width=10, justify="center")
        e_rmin.grid(row=2, column=1, padx=6, pady=5)
        e_rgood = ttk.Entry(thr_box, textvariable=self.ret_good_var, width=10, justify="center")
        e_rgood.grid(row=2, column=2, padx=6, pady=5)
        ttk.Label(thr_box, text="По умолчанию: красный < 50%, зелёный ≥ 70%.", style="Muted.TLabel").grid(row=2, column=3, sticky="w", padx=(10, 0), pady=5)

        for ent in (e_kmin, e_kgood, e_rmin, e_rgood):
            ent.bind("<Return>", lambda _e: self._save_settings_from_ui())

        dir_box = ttk.LabelFrame(content, text="2. Папки по умолчанию (оставьте пустым для стандартных)", padding=(12, 8))
        dir_box.pack(fill="x", pady=(0, 10))
        dir_box.columnconfigure(1, weight=1)

        ttk.Label(dir_box, text="Папка выгрузок (.xls):").grid(row=0, column=0, sticky="w", padx=(0, 10), pady=4)
        ttk.Entry(dir_box, textvariable=self.dl_dir_var).grid(row=0, column=1, sticky="ew", padx=(0, 8), pady=4)
        dl_btns = ttk.Frame(dir_box)
        dl_btns.grid(row=0, column=2, pady=4)
        ttk.Button(dl_btns, text="Выбрать...", command=self._choose_custom_downloads_dir).pack(side="left", padx=(0, 4))
        ttk.Button(dl_btns, text="Сброс", width=7, command=lambda: self.dl_dir_var.set("")).pack(side="left")

        ttk.Label(dir_box, text=f"По умолчанию: «Загрузки» ({get_system_downloads_dir()}).", style="Muted.TLabel").grid(row=1, column=1, columnspan=2, sticky="w", pady=(0, 6))

        ttk.Label(dir_box, text="Папка готовых отчётов (.xlsx):").grid(row=2, column=0, sticky="w", padx=(0, 10), pady=4)
        ttk.Entry(dir_box, textvariable=self.rep_dir_var).grid(row=2, column=1, sticky="ew", padx=(0, 8), pady=4)
        rep_btns = ttk.Frame(dir_box)
        rep_btns.grid(row=2, column=2, pady=4)
        ttk.Button(rep_btns, text="Выбрать...", command=self._choose_custom_reports_dir).pack(side="left", padx=(0, 4))
        ttk.Button(rep_btns, text="Сброс", width=7, command=lambda: self.rep_dir_var.set("")).pack(side="left")

        ttk.Label(dir_box, text=f"По умолчанию: {REPORTS_DIR}.", style="Muted.TLabel").grid(row=3, column=1, columnspan=2, sticky="w", pady=(0, 2))

        beh_box = ttk.LabelFrame(content, text="3. Профиль заведения и поведение программы", padding=(12, 8))
        beh_box.pack(fill="x")
        salon_row = ttk.Frame(beh_box)
        salon_row.pack(fill="x", pady=(0, 6))
        ttk.Label(salon_row, text="Название заведения (опц.):").pack(side="left", padx=(0, 8))
        ttk.Entry(salon_row, textvariable=self.salon_name_var).pack(side="left", fill="x", expand=True)

        ttk.Checkbutton(
            beh_box,
            text="Открывать готовый Excel-файл автоматически сразу после формирования отчёта",
            variable=self.open_after_save,
            command=self._on_open_after_save_toggled,
        ).pack(anchor="w")

    def _build_settings_bonuses_subtab(self):
        sc = ScrollableFrame(self.stab_bonuses, height=340)
        self.bon_settings_scroll = sc
        sc.pack(fill="both", expand=True)
        sc.set_bg(self._pal()["bg"])
        content = sc.inner

        en_box = ttk.LabelFrame(content, text="1. Включение модуля премий", padding=(12, 8))
        en_box.pack(fill="x", pady=(0, 10))
        ttk.Checkbutton(
            en_box,
            text="Включить расчёт премий (автоматически добавляет лист «Премии» с живыми формулами в Excel и строку в карточку мастера)",
            variable=self.bon_enabled_var,
        ).pack(anchor="w")

        tier_box = ttk.LabelFrame(content, text="2. Ступенчатая шкала премии от суммы доп. услуг и товаров", padding=(12, 8))
        tier_box.pack(fill="x", pady=(0, 10))
        tier_box.columnconfigure(4, weight=1)

        ttk.Label(tier_box, text="Уровень 1 (базовый): при КПД от").grid(row=0, column=0, sticky="w", padx=(0, 6), pady=4)
        ttk.Entry(tier_box, textvariable=self.bon_t1_kpd_var, width=8, justify="center").grid(row=0, column=1, padx=4, pady=4)
        ttk.Label(tier_box, text="→ ставка с допов:").grid(row=0, column=2, padx=(10, 6), pady=4)
        ttk.Entry(tier_box, textvariable=self.bon_t1_pct_var, width=8, justify="center").grid(row=0, column=3, padx=4, pady=4)
        ttk.Label(tier_box, text="%   (ниже Уровня 1 — 0%)", style="Muted.TLabel").grid(row=0, column=4, sticky="w", padx=(4, 0), pady=4)

        ttk.Label(tier_box, text="Уровень 2 (высокий): при КПД от").grid(row=1, column=0, sticky="w", padx=(0, 6), pady=4)
        ttk.Entry(tier_box, textvariable=self.bon_t2_kpd_var, width=8, justify="center").grid(row=1, column=1, padx=4, pady=4)
        ttk.Label(tier_box, text="→ ставка с допов:").grid(row=1, column=2, padx=(10, 6), pady=4)
        ttk.Entry(tier_box, textvariable=self.bon_t2_pct_var, width=8, justify="center").grid(row=1, column=3, padx=4, pady=4)
        ttk.Label(tier_box, text="%   (повышенная ставка)", style="Muted.TLabel").grid(row=1, column=4, sticky="w", padx=(4, 0), pady=4)

        ttk.Label(tier_box, text="Процент с продаж товаров (косметика):").grid(row=2, column=0, columnspan=3, sticky="w", padx=(0, 6), pady=4)
        ttk.Entry(tier_box, textvariable=self.bon_goods_pct_var, width=8, justify="center").grid(row=2, column=3, padx=4, pady=4)
        ttk.Label(tier_box, text="%   (0 = не начислять)", style="Muted.TLabel").grid(row=2, column=4, sticky="w", padx=(4, 0), pady=4)

        fix_box = ttk.LabelFrame(content, text="3. Фиксированные бонусы за лидерство, продажи товаров и возвращаемость", padding=(12, 8))
        fix_box.pack(fill="x")
        fix_box.columnconfigure(4, weight=1)

        ttk.Label(fix_box, text="Бонус за 1-е место по КПД:").grid(row=0, column=0, sticky="w", padx=(0, 6), pady=4)
        ttk.Entry(fix_box, textvariable=self.bon_lead_kpd_var, width=10, justify="right").grid(row=0, column=1, padx=4, pady=4)
        ttk.Label(fix_box, text="₽   (при условии КПД ≥ Уровня 1)", style="Muted.TLabel").grid(row=0, column=2, columnspan=3, sticky="w", padx=(4, 0), pady=4)

        ttk.Label(fix_box, text="Бонус за 1-е место по сумме допов:").grid(row=1, column=0, sticky="w", padx=(0, 6), pady=4)
        ttk.Entry(fix_box, textvariable=self.bon_lead_dopy_var, width=10, justify="right").grid(row=1, column=1, padx=4, pady=4)
        ttk.Label(fix_box, text="₽   (0 = отключено)", style="Muted.TLabel").grid(row=1, column=2, columnspan=3, sticky="w", padx=(4, 0), pady=4)

        ttk.Checkbutton(fix_box, text="Премия за продажи товаров от", variable=self.bon_goods_plan_enabled_var).grid(row=2, column=0, sticky="w", padx=(0, 6), pady=5)
        ttk.Entry(fix_box, textvariable=self.bon_goods_min_sales_var, width=10, justify="right").grid(row=2, column=1, padx=4, pady=5)
        ttk.Label(fix_box, text="₽  →  +").grid(row=2, column=2, padx=2, pady=5)
        ttk.Entry(fix_box, textvariable=self.bon_goods_plan_amt_var, width=10, justify="right").grid(row=2, column=3, padx=4, pady=5)
        ttk.Label(fix_box, text="₽   (например: от 50 000 ₽ → +20 000 ₽)", style="Muted.TLabel").grid(row=2, column=4, sticky="w", padx=(4, 0), pady=5)

        ttk.Checkbutton(fix_box, text="Надбавка за возвращаемость от", variable=self.bon_ret_enabled_var).grid(row=3, column=0, sticky="w", padx=(0, 6), pady=5)
        ttk.Entry(fix_box, textvariable=self.bon_ret_pct_var, width=7, justify="center").grid(row=3, column=1, padx=4, pady=5)
        ttk.Label(fix_box, text="%  →  +").grid(row=3, column=2, padx=2, pady=5)
        ttk.Entry(fix_box, textvariable=self.bon_ret_amt_var, width=10, justify="right").grid(row=3, column=3, padx=4, pady=5)
        ttk.Label(fix_box, text="₽", style="Muted.TLabel").grid(row=3, column=4, sticky="w", padx=(4, 0), pady=5)

        team_box = ttk.LabelFrame(content, text="4. План салона и командный бонус (каждому мастеру при выполнении)", padding=(12, 8))
        team_box.pack(fill="x", pady=(10, 0))
        team_box.columnconfigure(4, weight=1)

        ttk.Label(team_box, text="План салона по товарам от").grid(row=0, column=0, sticky="w", padx=(0, 6), pady=4)
        ttk.Entry(team_box, textvariable=self.bon_team_goods_goal_var, width=10, justify="right").grid(row=0, column=1, padx=4, pady=4)
        ttk.Label(team_box, text="₽  →  +").grid(row=0, column=2, padx=2, pady=4)
        ttk.Entry(team_box, textvariable=self.bon_team_goods_amt_var, width=10, justify="right").grid(row=0, column=3, padx=4, pady=4)
        ttk.Label(team_box, text="₽ каждому (0 = выкл)", style="Muted.TLabel").grid(row=0, column=4, sticky="w", padx=(4, 0), pady=4)

        ttk.Label(team_box, text="План салона по допам от").grid(row=1, column=0, sticky="w", padx=(0, 6), pady=4)
        ttk.Entry(team_box, textvariable=self.bon_team_dopy_goal_var, width=10, justify="right").grid(row=1, column=1, padx=4, pady=4)
        ttk.Label(team_box, text="₽  →  +").grid(row=1, column=2, padx=2, pady=4)
        ttk.Entry(team_box, textvariable=self.bon_team_dopy_amt_var, width=10, justify="right").grid(row=1, column=3, padx=4, pady=4)
        ttk.Label(team_box, text="₽ каждому (0 = выкл)", style="Muted.TLabel").grid(row=1, column=4, sticky="w", padx=(4, 0), pady=4)

    def _build_settings_telegram_subtab(self):
        sc = ScrollableFrame(self.stab_telegram, height=340)
        self.tg_settings_scroll = sc
        sc.pack(fill="both", expand=True)
        sc.set_bg(self._pal()["bg"])
        content = sc.inner

        en_box = ttk.LabelFrame(content, text="1. Подключение Telegram-бота и общий рабочий чат", padding=(12, 8))
        en_box.pack(fill="x", pady=(0, 10))
        en_box.columnconfigure(1, weight=1)

        ttk.Checkbutton(
            en_box,
            text="Включить отправку отчётов и сводок в Telegram",
            variable=self.tg_enabled_var,
        ).grid(row=0, column=0, columnspan=5, sticky="w", pady=(0, 8))

        ttk.Label(en_box, text="Токен бота (@BotFather):").grid(row=1, column=0, sticky="w", padx=(0, 8), pady=4)
        self.ent_tg_token = ttk.Entry(en_box, textvariable=self.tg_token_var, show="*")
        self.ent_tg_token.grid(row=1, column=1, sticky="ew", padx=(0, 4), pady=4)
        self._make_icon_button(en_box, "clipboard", "Вставить", self._paste_tg_token_from_clipboard, fallback_icon="📋").grid(row=1, column=2, padx=(0, 4), pady=4)
        self._make_icon_button(en_box, "trash", "", self._clear_tg_token, fallback_icon="🗑", width=3).grid(row=1, column=3, padx=(0, 6), pady=4)
        ttk.Button(en_box, text="Проверить токен", command=self._test_tg_token).grid(row=1, column=4, pady=4)

        ttk.Label(en_box, textvariable=self.tg_saved_token_hint_var, style="Muted.TLabel").grid(row=2, column=1, columnspan=4, sticky="w", pady=(0, 4))

        ttk.Label(en_box, text="ID рабочего чата (chat_id):").grid(row=3, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(en_box, textvariable=self.tg_chat_id_var).grid(row=3, column=1, columnspan=3, sticky="ew", padx=(0, 6), pady=4)
        self._make_icon_button(en_box, "search", "Найти чаты", self._discover_tg_chats, fallback_icon="🔍").grid(row=3, column=4, pady=4)

        ttk.Label(en_box, text="ID ветки / топика (опц.):").grid(row=4, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(en_box, textvariable=self.tg_thread_id_var, width=18).grid(row=4, column=1, sticky="w", padx=(0, 6), pady=4)
        ttk.Label(en_box, text="Нужно только если в группе включены темы (форум)", style="Muted.TLabel").grid(row=4, column=2, columnspan=3, sticky="w", pady=4)

        act_row = ttk.Frame(en_box)
        act_row.grid(row=5, column=0, columnspan=5, sticky="ew", pady=(8, 2))
        self._make_icon_button(act_row, "mail", "Отправить тест в чат", self._send_tg_test_message, style="Accent.TButton", fallback_icon="✉").pack(side="left", padx=(0, 8))
        self._make_icon_button(act_row, "scroll", "Журнал отправок", lambda: TelegramLogDialog(self), fallback_icon="📜").pack(side="left", padx=(0, 10))
        ttk.Label(act_row, textvariable=self.tg_status_var, style="Muted.TLabel").pack(side="left", fill="x", expand=True)

        # Блок 2: Единый справочник получателей и ролей (telegram_contacts.json)
        roles_box = ttk.LabelFrame(
            content,
            text="2. Справочник получателей и ролей (telegram_contacts.json — сохраняется при обновлениях)",
            padding=(12, 8),
        )
        roles_box.pack(fill="x", pady=(0, 10))

        add_r = ttk.Frame(roles_box)
        add_r.pack(fill="x", pady=(0, 6))
        ttk.Label(add_r, text="Роль:").pack(side="left", padx=(0, 4))
        role_vals = [ka.TG_ROLE_LABELS[c] for c in ka.TG_ROLE_CODES]
        ttk.Combobox(add_r, textvariable=self.tg_new_role_var, values=role_vals, state="readonly", width=15).pack(side="left", padx=(0, 8))

        ttk.Label(add_r, text="Имя:").pack(side="left", padx=(0, 4))
        self.tg_contact_name_combo = ttk.Combobox(add_r, textvariable=self.tg_new_name_var, width=16)
        self.tg_contact_name_combo.pack(side="left", padx=(0, 8))

        ttk.Label(add_r, text="Chat ID:").pack(side="left", padx=(0, 4))
        ttk.Entry(add_r, textvariable=self.tg_new_cid_var, width=15).pack(side="left", padx=(0, 6))

        self._make_icon_button(add_r, "search", "Найти", self._pick_tg_contact_for_roles, fallback_icon="🔍").pack(side="left", padx=(0, 4))
        ttk.Button(add_r, text="+ Добавить", style="Accent.TButton", command=self._add_tg_role_contact).pack(side="left")

        flt_r = ttk.Frame(roles_box)
        flt_r.pack(fill="x", pady=(0, 6))
        ttk.Label(flt_r, text="Показать:").pack(side="left", padx=(0, 4))
        cb_rf = ttk.Combobox(
            flt_r,
            textvariable=self.tg_role_filter_var,
            values=["Все роли", "Руководители", "Администраторы", "Мастера"],
            state="readonly",
            width=16,
        )
        cb_rf.pack(side="left", padx=(0, 12))
        cb_rf.bind("<<ComboboxSelected>>", lambda _e: self._render_tg_role_contacts())
        ttk.Label(flt_r, textvariable=self.tg_roles_summary_var, style="Muted.TLabel").pack(side="left")

        ttk.Label(
            roles_box,
            text=(
                "Можно добавить сколько угодно руководителей (например, всех 3), админов и мастеров. "
                "Один человек может быть сразу в двух ролях (например, Мастер + Руководитель). "
                "Чтобы бот мог писать в личку, человек должен один раз нажать /start у бота."
            ),
            style="Muted.TLabel",
            justify="left",
            wraplength=740,
        ).pack(anchor="w", pady=(0, 6))

        self.tg_contacts_scroll = ScrollableFrame(roles_box, height=160)
        self.tg_contacts_scroll.set_bg(self._pal()["surface"])
        self.tg_contacts_scroll.pack(fill="x")
        self.tg_contacts_container = self.tg_contacts_scroll.inner
        self.tg_contacts_container.configure(style="White.TFrame")
        self._render_tg_role_contacts()

        # Блок 3: Что отправлять по умолчанию
        opt_box = ttk.LabelFrame(content, text="3. Что прикреплять по умолчанию при отправке в Telegram", padding=(12, 8))
        opt_box.pack(fill="x", pady=(0, 10))
        ttk.Checkbutton(opt_box, text="Прикреплять PNG-карточку с итогами месяца", variable=self.tg_send_png_var).pack(anchor="w", pady=2)
        ttk.Checkbutton(
            opt_box,
            text="Автоматически прикреплять полный Excel-отчёт (.xlsx) при отправке руководителям",
            variable=self.tg_send_xlsx_mgr_var,
        ).pack(anchor="w", pady=2)
        ttk.Checkbutton(
            opt_box,
            text="Также прикреплять полный Excel-отчёт (.xlsx) в общий рабочий чат и админам",
            variable=self.tg_send_xlsx_var,
        ).pack(anchor="w", pady=2)

        help_box = ttk.LabelFrame(content, text="4. Как подключить рабочий чат, руководителей и мастеров", padding=(12, 8))
        help_box.pack(fill="x")
        ttk.Label(
            help_box,
            text=(
                "1. Вставьте токен от @BotFather и нажмите «Проверить токен».\n"
                "2. Добавьте бота в рабочий чат салона, напишите там /start и нажмите «🔍 Найти чаты».\n"
                "3. Попросите руководителей, админов и мастеров открыть вашего бота в Telegram и нажать /start —\n"
                "   затем добавьте их в справочник выше через «🔍 Найти» и выберите каждому роль.\n"
                "4. Список ролей сохраняется в отдельный файл telegram_contacts.json и не пропадает при обновлениях программы."
            ),
            style="Muted.TLabel",
            justify="left",
        ).pack(anchor="w")

    def _make_tg_button(self, parent, label: str, command, style: str = None):
        kw = {"command": command}
        if style:
            kw["style"] = style
        if self._tg_icon_18 is not None:
            kw["text"] = f" {label}"
            kw["image"] = self._tg_icon_18
            kw["compound"] = "left"
        else:
            kw["text"] = f"✈ {label}"
        return ttk.Button(parent, **kw)

    def _get_ui_icon(self, icon_key: str, base_px: int = 16):
        """Возвращает кэшированную цветную Apple-иконку PhotoImage (защищена от GC)."""
        cache_key = (icon_key, int(base_px))
        if cache_key not in self._ui_icon_cache:
            self._ui_icon_cache[cache_key] = load_apple_icon_image(
                icon_key, scale=getattr(self, "_dpi_scale", 1.0), base_px=base_px
            )
        return self._ui_icon_cache[cache_key]

    def _make_icon_button(
        self,
        parent,
        icon_key: str,
        label: str,
        command,
        style: str = None,
        fallback_icon: str = "",
        width: int = None,
        base_px: int = 16,
    ):
        """Создаёт ttk.Button с цветной Apple PNG-иконкой и автообновлением после фоновой загрузки."""
        img = self._get_ui_icon(icon_key, base_px=base_px)
        kw = {"command": command}
        if style:
            kw["style"] = style
        clean_lbl = str(label or "").strip()
        if img is not None:
            kw["image"] = img
            if clean_lbl:
                kw["text"] = f" {clean_lbl}"
                kw["compound"] = "left"
                if width is not None:
                    kw["width"] = width
            else:
                kw["text"] = ""
        else:
            prefix = f"{fallback_icon} " if (fallback_icon and clean_lbl) else fallback_icon
            kw["text"] = f"{prefix}{clean_lbl}"
            if width is not None:
                kw["width"] = width
        btn = ttk.Button(parent, **kw)
        self._ui_icon_bindings.append((btn, "btn", icon_key, int(base_px), clean_lbl))
        return btn

    def _add_notebook_icon_tab(
        self,
        nb: ttk.Notebook,
        frame,
        icon_key: str,
        label: str,
        fallback_icon: str = "",
        base_px: int = 16,
    ):
        """Добавляет вкладку в ttk.Notebook с цветной Apple PNG-иконкой слева от текста."""
        img = self._get_ui_icon(icon_key, base_px=base_px)
        if img is not None:
            nb.add(frame, text=f" {label}", image=img, compound="left")
        else:
            nb.add(frame, text=f"{fallback_icon} {label}" if fallback_icon else label)
        self._ui_icon_bindings.append((nb, "nb_tab", icon_key, int(base_px), frame))

    def _update_theme_button(self):
        """Обновляет иконку (☀️ / 🌙) и подпись на кнопке переключения темы."""
        is_dark = (self.theme_name == "dark")
        txt_plain = "Светлая" if is_dark else "Тёмная"
        fb_ico = "☀️" if is_dark else "🌙"
        self.theme_btn_var.set(f"{fb_ico} {txt_plain}")
        btn = getattr(self, "btn_theme", None)
        if btn is not None:
            try:
                if not btn.winfo_exists():
                    return
                ico_key = "sun" if is_dark else "moon"
                img = self._get_ui_icon(ico_key, base_px=16)
                if img is not None:
                    btn.configure(text=f" {txt_plain}", image=img, compound="left")
                else:
                    btn.configure(text=f"{fb_ico} {txt_plain}", image="", compound="none")
            except Exception:
                pass

    def _on_apple_icon_ready(self, icon_key: str):
        """Вызывается в главном потоке, когда фоновая загрузка сохранила официальную Apple PNG-иконку."""
        try:
            if not self.winfo_exists():
                return
        except Exception:
            return
        # Сбрасываем кэш всех размеров этой иконки, чтобы перечитать файл с диска
        for ck in [k for k in list(self._ui_icon_cache.keys()) if k[0] == icon_key]:
            self._ui_icon_cache.pop(ck, None)
        # 1. Боковое меню
        if icon_key in SIDEBAR_APPLE_ICONS and hasattr(self, "notebook"):
            try:
                s_img = load_sidebar_icon_image(icon_key, scale=self.notebook._dpi_scale)
                if s_img is not None:
                    self.notebook.set_item_icon(icon_key, s_img)
            except Exception:
                pass
        # 2. Кнопка темы (☀️ / 🌙)
        if icon_key in ("sun", "moon"):
            self._update_theme_button()
        # 3. Все живые кнопки и подвкладки
        alive = []
        for entry in self._ui_icon_bindings:
            widget, kind, ikey, bpx, extra = entry
            try:
                if not widget.winfo_exists():
                    continue
            except Exception:
                continue
            alive.append(entry)
            if ikey == icon_key:
                try:
                    new_img = self._get_ui_icon(ikey, base_px=bpx)
                    if new_img is not None:
                        if kind == "btn":
                            if extra:
                                widget.configure(image=new_img, compound="left")
                            else:
                                widget.configure(image=new_img)
                        elif kind == "nb_tab":
                            widget.tab(extra, image=new_img)
                        elif kind == "lbl":
                            widget.configure(image=new_img)
                except Exception:
                    pass
        self._ui_icon_bindings = alive

    def _setup_universal_clipboard_bindings(self):
        """Включает Ctrl+C/V/X/A при русской раскладке и контекстное меню ПКМ для всех полей ввода."""
        self.bind_all("<Control-KeyPress>", self._on_ctrl_keypress_any_layout, add="+")
        self.bind_all("<Button-3>", self._on_right_click_editable, add="+")

    def _is_editable_widget(self, w) -> bool:
        if w is None:
            return False
        cls = w.winfo_class()
        return cls in ("Entry", "TEntry", "Text", "TCombobox", "Spinbox", "TSpinbox")

    def _is_widget_readonly(self, w) -> bool:
        try:
            st = str(w.cget("state"))
            if st in ("readonly", "disabled"):
                return True
        except Exception:
            pass
        try:
            if hasattr(w, "instate") and (w.instate(["readonly"]) or w.instate(["disabled"])):
                return True
        except Exception:
            pass
        return False

    def _on_ctrl_keypress_any_layout(self, event):
        w = event.widget
        ks = (event.keysym or "").lower()
        kc = getattr(event, "keycode", 0)

        # Глобальные горячие клавиши главного окна (работают на RU и EN раскладках)
        try:
            is_main_win = (w is not None and w.winfo_toplevel() is self)
        except Exception:
            is_main_win = False
        if is_main_win:
            if kc == 83 or ks in ("s", "cyrillic_yeru"):
                self._on_hotkey_save()
                return "break"
            if kc == 69 or ks in ("e", "cyrillic_u"):
                self._generate_report(ask_path=False)
                return "break"
            if kc == 77 or ks in ("m", "cyrillic_softsign"):
                self._open_close_month_wizard()
                return "break"

        if not self._is_editable_widget(w):
            return None
        # На английской раскладке стандартные биндинги Tk уже работают — перехватываем только не-латинские keysym
        if ks in ("c", "v", "x", "a"):
            return None
        # Windows virtual key codes: A=65, C=67, V=86, X=88 (или кириллические keysym для Linux/macOS)
        if kc == 86 or ks == "cyrillic_em":
            if not self._is_widget_readonly(w):
                w.event_generate("<<Paste>>")
            return "break"
        if kc == 67 or ks == "cyrillic_es":
            w.event_generate("<<Copy>>")
            return "break"
        if kc == 88 or ks == "cyrillic_che":
            if not self._is_widget_readonly(w):
                w.event_generate("<<Cut>>")
            return "break"
        if kc == 65 or ks == "cyrillic_ef":
            self._select_all_in_widget(w)
            return "break"
        return None

    def _select_all_in_widget(self, w):
        try:
            if w.winfo_class() == "Text":
                w.tag_add("sel", "1.0", "end-1c")
                w.mark_set("insert", "end-1c")
            else:
                w.selection_range(0, "end")
                w.icursor("end")
        except Exception:
            pass

    def _on_right_click_editable(self, event):
        w = event.widget
        if not self._is_editable_widget(w):
            return None
        try:
            w.focus_set()
        except Exception:
            pass
        readonly = self._is_widget_readonly(w)
        menu = tk.Menu(self, tearoff=0)
        menu.add_command(
            label="Вставить",
            state="disabled" if readonly else "normal",
            command=lambda tgt=w: tgt.event_generate("<<Paste>>"),
        )
        menu.add_command(label="Копировать", command=lambda tgt=w: tgt.event_generate("<<Copy>>"))
        menu.add_command(
            label="Вырезать",
            state="disabled" if readonly else "normal",
            command=lambda tgt=w: tgt.event_generate("<<Cut>>"),
        )
        menu.add_separator()
        menu.add_command(label="Выделить всё", command=lambda tgt=w: self._select_all_in_widget(tgt))
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            try:
                menu.grab_release()
            except Exception:
                pass
        return "break"

    def _paste_tg_token_from_clipboard(self):
        try:
            raw = self.clipboard_get()
        except Exception:
            messagebox.showwarning("Буфер пуст", "В буфере обмена нет текста. Скопируйте токен у @BotFather и нажмите «📋 Вставить» снова.")
            return
        cleaned = "".join(str(raw).split())
        if not cleaned:
            messagebox.showwarning("Буфер пуст", "В буфере обмена нет текста.")
            return
        self.tg_token_var.set(cleaned)
        self.tg_status_var.set("Токен вставлен из буфера обмена. Нажмите «Проверить токен».")

    def _get_effective_tg_token(self) -> str:
        return (self.tg_token_var.get().strip() or self._saved_tg_token or "").strip()

    def _clear_tg_token(self):
        if not (self._saved_tg_token or self.tg_token_var.get().strip()):
            return
        if not messagebox.askyesno("Удалить токен бота?", "Очистить сохранённый токен Telegram-бота?"):
            return
        self._saved_tg_token = ""
        self.tg_token_var.set("")
        self._mark_dirty("settings")
        self._refresh_security_ui_state()
        self.tg_status_var.set("Токен очищен. Нажмите «Сохранить настройки» для подтверждения.")

    def _test_tg_token(self):
        tok = self._get_effective_tg_token()
        if not tok:
            messagebox.showwarning("Нет токена", "Вставьте токен бота от @BotFather.")
            return
        try:
            self.config(cursor="wait")
            self.update_idletasks()
            info = ka.tg_check_bot(tok)
        except Exception as e:
            self.tg_status_var.set(f"Ошибка: {e}")
            messagebox.showerror("Проверка токена не прошла", str(e))
            return
        finally:
            self.config(cursor="")
        uname = f"@{info['username']}" if info.get("username") else info.get("first_name", "Бот")
        self.tg_status_var.set(f"Бот подключён: {uname} (ID {info.get('id')})")
        messagebox.showinfo("Токен действителен", f"Бот успешно найден:\nИмя: {info.get('first_name')}\nЮзернейм: {uname}")

    def _discover_tg_chats(self):
        tok = self._get_effective_tg_token()
        if not tok:
            messagebox.showwarning("Нет токена", "Сначала вставьте токен бота от @BotFather.")
            return
        try:
            self.config(cursor="wait")
            self.update_idletasks()
            chats = ka.tg_discover_chats(tok)
        except Exception as e:
            messagebox.showerror("Ошибка поиска чатов", str(e))
            return
        finally:
            self.config(cursor="")

        if not chats:
            messagebox.showinfo(
                "Чаты пока не найдены",
                "Telegram пока не вернул сообщений от вашего бота.\n\n"
                "Сделайте так:\n"
                "1. Добавьте бота в ваш рабочий чат.\n"
                "2. Напишите в этом чате команду /start (или любое сообщение).\n"
                "3. Снова нажмите «🔍 Найти чаты».",
            )
            return

        dlg = tk.Toplevel(self)
        apply_window_icon(dlg)
        dlg.title("Выбор Telegram-чата")
        dlg.geometry("520x320")
        dlg.transient(self)
        dlg.grab_set()
        dlg.configure(bg=self._pal()["bg"])

        ttk.Label(dlg, text="Найденные чаты (выберите нужный и нажмите «Выбрать»):", style="Muted.TLabel").pack(anchor="w", padx=12, pady=(10, 6))
        lb = tk.Listbox(dlg, font=("Segoe UI", 10), bg=self._pal()["surface"], fg=self._pal()["fg"], selectbackground=self._pal()["accent_bg"], selectforeground=self._pal()["accent_fg"])
        lb.pack(fill="both", expand=True, padx=12, pady=(0, 8))

        type_ru = {"supergroup": "Группа", "group": "Группа", "channel": "Канал", "private": "Личка"}
        for ch in chats:
            t_lbl = type_ru.get(ch["type"], ch["type"])
            th_s = f" | ветка {ch['thread_id']}" if ch["thread_id"] else ""
            lb.insert("end", f"[{t_lbl}] {ch['title']}   (ID: {ch['chat_id']}{th_s})")
        lb.selection_set(0)

        def _pick(_e=None):
            sel = lb.curselection()
            if not sel:
                return
            ch = chats[int(sel[0])]
            self.tg_chat_id_var.set(ch["chat_id"])
            self.tg_thread_id_var.set(ch["thread_id"])
            self.tg_enabled_var.set(True)
            self.tg_status_var.set(f"Выбран чат: {ch['title']} ({ch['chat_id']})")
            dlg.destroy()

        lb.bind("<Double-1>", _pick)
        bf = ttk.Frame(dlg, padding=(12, 4, 12, 10))
        bf.pack(fill="x")
        ttk.Button(bf, text="Отмена", command=dlg.destroy).pack(side="right")
        ttk.Button(bf, text="Выбрать чат", style="Accent.TButton", command=_pick).pack(side="right", padx=(0, 8))



    def _choose_any_tg_chat_popup(self, title: str = "Выбор Telegram-чата", parent_dlg=None):
        tok = self._get_effective_tg_token()
        if not tok:
            messagebox.showwarning("Нет токена", "Сначала вставьте токен бота в «Настройки → Telegram-бот».", parent=parent_dlg or self)
            return None
        try:
            self.config(cursor="wait")
            self.update_idletasks()
            chats = ka.tg_discover_chats(tok)
        except Exception as e:
            messagebox.showerror("Ошибка поиска чатов", str(e), parent=parent_dlg or self)
            return None
        finally:
            self.config(cursor="")

        if not chats:
            messagebox.showinfo(
                "Чаты не найдены",
                "Telegram пока не вернул сообщений от вашего бота.\n\n"
                "Напишите боту /start в нужной личке или группе, затем нажмите «🔍 Найти» снова.",
                parent=parent_dlg or self,
            )
            return None

        result = [None]
        dlg = tk.Toplevel(parent_dlg or self)
        apply_window_icon(dlg)
        dlg.title(title)
        dlg.geometry("510x310")
        dlg.transient(parent_dlg or self)
        dlg.grab_set()
        dlg.configure(bg=self._pal()["bg"])

        ttk.Label(dlg, text="Найденные диалоги и группы (выберите нужный):", style="Muted.TLabel").pack(anchor="w", padx=12, pady=(10, 6))
        lb = tk.Listbox(dlg, font=("Segoe UI", 10), bg=self._pal()["surface"], fg=self._pal()["fg"], selectbackground=self._pal()["accent_bg"], selectforeground=self._pal()["accent_fg"])
        lb.pack(fill="both", expand=True, padx=12, pady=(0, 8))

        type_ru = {"supergroup": "Группа", "group": "Группа", "channel": "Канал", "private": "Личка"}
        for ch in chats:
            t_lbl = type_ru.get(ch["type"], ch["type"])
            lb.insert("end", f"[{t_lbl}] {ch['title']}   (ID: {ch['chat_id']})")
        lb.selection_set(0)

        def _ok(_e=None):
            sel = lb.curselection()
            if sel:
                result[0] = chats[int(sel[0])]
            dlg.destroy()

        lb.bind("<Double-1>", _ok)
        bf = ttk.Frame(dlg, padding=(12, 4, 12, 10))
        bf.pack(fill="x")
        ttk.Button(bf, text="Отмена", command=dlg.destroy).pack(side="right")
        ttk.Button(bf, text="Выбрать", style="Accent.TButton", command=_ok).pack(side="right", padx=(0, 8))
        dlg.wait_window()
        return result[0]

    def _pick_tg_contact_for_roles(self):
        picked = self._choose_any_tg_chat_popup("Выбор диалога или группы в боте", parent_dlg=self)
        if picked:
            self.tg_new_cid_var.set(picked["chat_id"])
            if not self.tg_new_name_var.get().strip():
                self.tg_new_name_var.set(picked["title"])

    def _add_tg_role_contact(self):
        role_code = ka.normalize_tg_role(self.tg_new_role_var.get())
        nm = " ".join(self.tg_new_name_var.get().strip().split())
        cid = self.tg_new_cid_var.get().strip()
        if not nm or not cid:
            messagebox.showwarning("Заполните поля", "Укажите имя (или выберите из списка) и Telegram Chat ID.")
            return
        self.telegram_contacts = ka.upsert_telegram_contact(
            self.telegram_contacts, nm, role_code, cid, settings=self.settings
        )
        ka.save_settings(self.settings)
        self.tg_new_name_var.set("")
        self.tg_new_cid_var.set("")
        self._render_tg_role_contacts()
        self.status_text.set(f"Сохранено в telegram_contacts.json: {ka.TG_ROLE_LABELS[role_code]} «{nm}» (ID {cid}).")

    def _remove_tg_role_contact(self, name: str, role_code: str):
        self.telegram_contacts = ka.remove_telegram_contact(
            self.telegram_contacts, name, role_code, settings=self.settings
        )
        ka.save_settings(self.settings)
        self._render_tg_role_contacts()
        self.status_text.set(f"Удалён получатель «{name}» ({ka.TG_ROLE_LABELS.get(role_code, role_code)}).")

    def _change_tg_role_contact(self, name: str, old_role: str, new_role_label: str):
        new_role = ka.normalize_tg_role(new_role_label)
        if new_role == old_role:
            return
        self.telegram_contacts = ka.change_telegram_contact_role(
            self.telegram_contacts, name, old_role, new_role, settings=self.settings
        )
        ka.save_settings(self.settings)
        self._render_tg_role_contacts()
        self.status_text.set(f"Роль «{name}» изменена на «{ka.TG_ROLE_LABELS[new_role]}».")

    def _test_tg_role_contact(self, name: str, role_code: str, cid: str):
        tok = self._get_effective_tg_token()
        if not tok:
            messagebox.showwarning("Нет токена", "Сначала укажите токен бота выше.")
            return
        role_lbl = ka.TG_ROLE_LABELS.get(role_code, role_code)
        try:
            self.config(cursor="wait")
            self.update_idletasks()
            ka.tg_send_message(
                tok,
                cid,
                f"✅ Привет, {name}! Ваша роль в боте «{APP_NAME}»: «{role_lbl}». Тестовое сообщение доставлено.",
            )
        except Exception as e:
            messagebox.showerror("Ошибка отправки", str(e))
            return
        finally:
            self.config(cursor="")
        messagebox.showinfo("Доставлено", f"Тестовое сообщение отправлено ({role_lbl}: {name})!")

    def _get_known_master_names(self) -> list:
        names = {m["short_name"] for m in self.all_masters}
        for p_map in (self.history_store or {}).values():
            if isinstance(p_map, dict):
                names.update(p_map.keys())
        for c in (self.telegram_contacts or []):
            if c.get("name"):
                names.add(c["name"])
        return sorted(names, key=lambda x: x.lower())

    def _render_tg_role_contacts(self):
        if not hasattr(self, "tg_contacts_container"):
            return
        if hasattr(self, "tg_contact_name_combo"):
            self.tg_contact_name_combo["values"] = self._get_known_master_names()

        for w in self.tg_contacts_container.winfo_children():
            w.destroy()

        mgr_c = len(ka.get_contacts_by_role(self.telegram_contacts, "manager"))
        adm_c = len(ka.get_contacts_by_role(self.telegram_contacts, "admin"))
        mst_c = len(ka.get_contacts_by_role(self.telegram_contacts, "master"))
        self.tg_roles_summary_var.set(f"Руководителей: {mgr_c}  |  Админов: {adm_c}  |  Мастеров: {mst_c}")

        flt_map = {
            "Руководители": "manager",
            "Администраторы": "admin",
            "Мастера": "master",
        }
        flt_code = flt_map.get(self.tg_role_filter_var.get())
        items = [c for c in self.telegram_contacts if (not flt_code or c["role"] == flt_code)]

        if not items:
            ttk.Label(
                self.tg_contacts_container,
                text="Список пуст. Добавьте руководителей, админов или мастеров выше через «🔍 Найти» и «+ Добавить».",
                style="WhiteMuted.TLabel",
                padding=10,
            ).pack(anchor="w")
            return

        p = self._pal()
        role_vals = [ka.TG_ROLE_LABELS[c] for c in ka.TG_ROLE_CODES]
        for idx, c in enumerate(items):
            bg = p["surface"] if idx % 2 == 0 else p["zebra"]
            rf = tk.Frame(self.tg_contacts_container, bg=bg, pady=2)
            rf.pack(fill="x")

            badge_bg = {"manager": p["warn_bg"], "admin": p["banner_bg"], "master": p["good_bg"]}.get(c["role"], bg)
            badge_fg = {"manager": p["warn_fg"], "admin": p["banner_fg"], "master": p["good_fg"]}.get(c["role"], p["fg"])
            tk.Label(
                rf,
                text=ka.TG_ROLE_BADGES.get(c["role"], c["role"]),
                bg=badge_bg,
                fg=badge_fg,
                font=("Segoe UI", 8, "bold"),
                width=16,
                anchor="w",
                padx=6,
                pady=2,
            ).pack(side="left", padx=(6, 8))

            tk.Label(
                rf,
                text=f"{c['name']}   (ID: {c['chat_id']})",
                bg=bg,
                fg=p["fg"],
                font=("Segoe UI", 9, "bold" if c["role"] == "manager" else "normal"),
                anchor="w",
            ).pack(side="left", fill="x", expand=True)

            r_var = tk.StringVar(value=ka.TG_ROLE_LABELS.get(c["role"], "Мастер"))
            cb_r = ttk.Combobox(rf, textvariable=r_var, values=role_vals, state="readonly", width=14)
            cb_r.pack(side="right", padx=(4, 4))
            cb_r.bind(
                "<<ComboboxSelected>>",
                lambda _e, nm=c["name"], old_r=c["role"], rv=r_var: self._change_tg_role_contact(nm, old_r, rv.get()),
            )

            ttk.Button(
                rf,
                text="×",
                width=3,
                command=lambda nm=c["name"], rc=c["role"]: self._remove_tg_role_contact(nm, rc),
            ).pack(side="right", padx=(2, 4))
            self._make_icon_button(
                rf,
                "mail",
                "Тест",
                lambda nm=c["name"], rc=c["role"], cid=c["chat_id"]: self._test_tg_role_contact(nm, rc, cid),
                fallback_icon="✉",
                width=7,
            ).pack(side="right", padx=2)

    def _build_tg_recipients_row(
        self,
        parent,
        creds: dict,
        default_work: bool = True,
        default_manager: bool = False,
        default_admins: bool = False,
        compact: bool = False,
    ):
        row = ttk.Frame(parent)
        has_work = bool(creds.get("chat_id"))
        mgr_cnt = len(creds.get("managers") or [])
        adm_cnt = len(creds.get("admins") or [])
        has_mgr = mgr_cnt > 0
        has_adm = adm_cnt > 0

        w_val = bool(default_work and has_work)
        m_val = bool(default_manager and has_mgr)
        a_val = bool(default_admins and has_adm)
        if not (w_val or m_val or a_val):
            if has_work:
                w_val = True
            elif has_mgr:
                m_val = True
            elif has_adm:
                a_val = True

        v_work = tk.BooleanVar(value=w_val)
        v_mgr = tk.BooleanVar(value=m_val)
        v_adm = tk.BooleanVar(value=a_val)

        if not compact:
            ttk.Label(row, text="Куда отправить:").pack(side="left", padx=(0, 8))

        cb_w = ttk.Checkbutton(row, text="Чат" if compact else "Рабочий чат", variable=v_work)
        cb_w.pack(side="left", padx=(0, 8 if compact else 12))
        if not has_work:
            cb_w.configure(state="disabled")

        mgr_lbl = f"Руководителям ({mgr_cnt})" if has_mgr else "Руководителям"
        cb_m = ttk.Checkbutton(row, text=mgr_lbl, variable=v_mgr)
        cb_m.pack(side="left", padx=(0, 8 if compact else 12))
        if not has_mgr:
            cb_m.configure(state="disabled")

        adm_lbl = f"Админам ({adm_cnt})" if has_adm else "Админам"
        cb_a = ttk.Checkbutton(row, text=adm_lbl, variable=v_adm)
        cb_a.pack(side="left")
        if not has_adm:
            cb_a.configure(state="disabled")

        return row, {"work": v_work, "manager": v_mgr, "admins": v_adm}

    def _resolve_selected_tg_targets(self, creds: dict, rec_vars: dict, parent_dlg=None) -> list:
        targets = ka.get_telegram_targets(
            self.settings,
            include_work=bool(rec_vars["work"].get()),
            include_manager=bool(rec_vars["manager"].get()),
            include_admins=bool(rec_vars["admins"].get()),
            overrides={
                "chat_id": creds.get("chat_id", ""),
                "thread_id": creds.get("thread_id", ""),
            },
            contacts=self.telegram_contacts,
        )
        if not targets:
            messagebox.showwarning(
                "Не выбраны получатели",
                "Отметьте хотя бы одного получателя (Рабочий чат, Руководителям или Админам).\n"
                "Настроить их можно в «Настройки → Telegram-бот».",
                parent=parent_dlg or self,
            )
            return []
        return targets

    def _show_tg_broadcast_result(self, res: dict, parent_dlg=None, close_on_success: bool = False, log_kind: str = None, log_period: str = None):
        sent = res.get("sent") or []
        failed = res.get("failed") or []
        if sent and log_kind:
            self._record_tg_send(log_kind, log_period if log_period is not None else self.selected_period.get(), sent)
        if sent and not failed:
            self.status_text.set("Отправлено в Telegram: " + ", ".join(sent))
            messagebox.showinfo(
                "Отправлено в Telegram",
                "Успешно доставлено получателям:\n• " + "\n• ".join(sent),
                parent=parent_dlg or self,
            )
            if close_on_success and parent_dlg is not None:
                parent_dlg.destroy()
        elif sent and failed:
            msg = "Доставлено:\n• " + "\n• ".join(sent) + "\n\nОшибки:\n• " + "\n• ".join(f"{l}: {e}" for l, e in failed)
            self.status_text.set(f"Отправлено в Telegram частично ({len(sent)} из {len(sent) + len(failed)}).")
            messagebox.showwarning("Отправлено частично", msg, parent=parent_dlg or self)
        else:
            err_lines = "\n• ".join(f"{l}: {e}" for l, e in failed) or "Неизвестная ошибка"
            messagebox.showerror("Ошибка отправки в Telegram", f"Не удалось отправить:\n• {err_lines}", parent=parent_dlg or self)

    def _choose_private_tg_chat_popup(self, parent_dlg=None):
        tok = self._get_effective_tg_token()
        if not tok:
            messagebox.showwarning("Нет токена", "Сначала вставьте токен бота в «Настройки → Telegram-бот».", parent=parent_dlg or self)
            return None
        try:
            self.config(cursor="wait")
            self.update_idletasks()
            chats = ka.tg_discover_chats(tok)
        except Exception as e:
            messagebox.showerror("Ошибка поиска диалогов", str(e), parent=parent_dlg or self)
            return None
        finally:
            self.config(cursor="")

        priv = [c for c in chats if c.get("type") == "private"]
        if not priv:
            messagebox.showinfo(
                "Личные диалоги не найдены",
                "Пока никто из мастеров не написал вашему боту в личку.\n\n"
                "Попросите мастера открыть вашего бота в Telegram и нажать Start (/start), после чего нажмите «🔍 Найти в личке бота» снова.",
                parent=parent_dlg or self,
            )
            return None

        result = [None]
        dlg = tk.Toplevel(parent_dlg or self)
        apply_window_icon(dlg)
        dlg.title("Выбор личного чата мастера")
        dlg.geometry("480x300")
        dlg.transient(parent_dlg or self)
        dlg.grab_set()
        dlg.configure(bg=self._pal()["bg"])

        ttk.Label(dlg, text="Пользователи, которые написали боту /start в личку:", style="Muted.TLabel").pack(anchor="w", padx=12, pady=(10, 6))
        lb = tk.Listbox(dlg, font=("Segoe UI", 10), bg=self._pal()["surface"], fg=self._pal()["fg"], selectbackground=self._pal()["accent_bg"], selectforeground=self._pal()["accent_fg"])
        lb.pack(fill="both", expand=True, padx=12, pady=(0, 8))
        for ch in priv:
            lb.insert("end", f"{ch['title']}   (ID: {ch['chat_id']})")
        lb.selection_set(0)

        def _ok(_e=None):
            sel = lb.curselection()
            if sel:
                result[0] = priv[int(sel[0])]
            dlg.destroy()

        lb.bind("<Double-1>", _ok)
        bf = ttk.Frame(dlg, padding=(12, 4, 12, 10))
        bf.pack(fill="x")
        ttk.Button(bf, text="Отмена", command=dlg.destroy).pack(side="right")
        ttk.Button(bf, text="Выбрать", style="Accent.TButton", command=_ok).pack(side="right", padx=(0, 8))
        dlg.wait_window()
        return result[0]

    def _open_link_master_tg_dialog(self, master_name: str, parent_dlg=None):
        cur_cid = ka.get_master_tg_chat_id(self.settings, master_name, contacts=self.telegram_contacts)
        saved = [None]

        dlg = tk.Toplevel(parent_dlg or self)
        apply_window_icon(dlg)
        dlg.title(f"Telegram ID — {master_name}")
        dlg.resizable(False, False)
        dlg.transient(parent_dlg or self)
        dlg.grab_set()
        dlg.configure(bg=self._pal()["bg"])

        body = ttk.Frame(dlg, padding=14)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text=f"Личный Telegram Chat ID для мастера «{master_name}»:", font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(0, 6))

        cid_var = tk.StringVar(value=cur_cid)
        row = ttk.Frame(body)
        row.pack(fill="x", pady=(0, 6))
        ttk.Entry(row, textvariable=cid_var).pack(side="left", fill="x", expand=True, padx=(0, 6))

        def _find():
            picked = self._choose_private_tg_chat_popup(parent_dlg=dlg)
            if picked:
                cid_var.set(picked["chat_id"])

        self._make_icon_button(row, "search", "Найти в личке бота", _find, fallback_icon="🔍").pack(side="right")
        ttk.Label(
            body,
            text="Мастер должен один раз открыть вашего бота в Telegram и нажать /start.\nОставьте поле пустым и нажмите «Сохранить», чтобы отвязать.",
            style="Muted.TLabel",
            justify="left",
        ).pack(anchor="w", pady=(0, 12))

        def _save():
            val = cid_var.get().strip()
            self.telegram_contacts = ka.set_master_tg_chat_id(
                self.settings, master_name, val, contacts=self.telegram_contacts
            )
            ka.save_settings(self.settings)
            self._render_tg_role_contacts()
            saved[0] = val
            dlg.destroy()

        bf = ttk.Frame(body)
        bf.pack(side="bottom", fill="x")
        ttk.Button(bf, text="Отмена", command=dlg.destroy).pack(side="right")
        ttk.Button(bf, text="Сохранить", style="Accent.TButton", command=_save).pack(side="right", padx=(0, 8))
        dlg.update_idletasks()
        sw, sh = dlg.winfo_screenwidth(), dlg.winfo_screenheight()
        w = max(490, dlg.winfo_reqwidth() + 24)
        h = max(225, dlg.winfo_reqheight() + 18)
        dlg.geometry(f"{w}x{h}+{max((sw - w) // 2, 0)}+{max((sh - h) // 2 - 20, 0)}")
        dlg.wait_window()
        return saved[0]

    def _send_tg_test_message(self):
        tok = self._get_effective_tg_token()
        cid = self.tg_chat_id_var.get().strip()
        tid = self.tg_thread_id_var.get().strip()
        if not tok or not cid:
            messagebox.showwarning("Заполните поля", "Укажите токен бота и ID рабочего чата (можно через «🔍 Найти чаты»).")
            return
        try:
            self.config(cursor="wait")
            self.update_idletasks()
            ka.tg_send_test(tok, cid, thread_id=tid, salon_name=self.salon_name_var.get().strip())
        except Exception as e:
            self.tg_status_var.set(f"Ошибка отправки: {e}")
            messagebox.showerror("Не удалось отправить тест", str(e))
            return
        finally:
            self.config(cursor="")
        self.tg_enabled_var.set(True)
        self.tg_status_var.set("Тестовое сообщение доставлено в чат!")
        messagebox.showinfo("Успешно", "Тестовое сообщение отправлено в ваш Telegram-чат!\n\nНе забудьте нажать «Сохранить настройки».")

    def _build_settings_filters_subtab(self):
        grid_f = ttk.Frame(self.stab_filters)
        grid_f.pack(fill="both", expand=True)
        grid_f.columnconfigure(0, weight=1)
        grid_f.columnconfigure(1, weight=2)
        grid_f.rowconfigure(0, weight=1)
        grid_f.rowconfigure(1, weight=1)

        excl_box = ttk.LabelFrame(grid_f, text="Скрытые сотрудники (исключить из отчёта)", padding=(10, 6))
        excl_box.grid(row=0, column=0, sticky="nsew", padx=(0, 8), pady=(0, 8))

        add_e = ttk.Frame(excl_box)
        add_e.pack(fill="x", pady=(0, 6))
        self.excl_combo = ttk.Combobox(add_e, textvariable=self.new_excl_staff_var, width=18)
        self.excl_combo.pack(side="left", fill="x", expand=True, padx=(0, 6))
        ttk.Button(add_e, text="+ Скрыть", command=self._add_excluded_staff).pack(side="right")
        self.excl_combo.bind("<Return>", lambda _e: self._add_excluded_staff())

        self.excl_scroll = ScrollableFrame(excl_box, height=100)
        self.excl_scroll.pack(fill="both", expand=True)
        self.excl_container = self.excl_scroll.inner
        self.excl_container.configure(style="White.TFrame")

        ign_box = ttk.LabelFrame(grid_f, text="Игнорируемые услуги (не считать в КПД)", padding=(10, 6))
        ign_box.grid(row=1, column=0, sticky="nsew", padx=(0, 8))

        add_i = ttk.Frame(ign_box)
        add_i.pack(fill="x", pady=(0, 6))
        ent_i = ttk.Entry(add_i, textvariable=self.new_ignored_var)
        ent_i.pack(side="left", fill="x", expand=True, padx=(0, 6))
        ttk.Button(add_i, text="+ Игнор.", command=self._add_ignored_service).pack(side="right")
        ent_i.bind("<Return>", lambda _e: self._add_ignored_service())

        self.ign_scroll = ScrollableFrame(ign_box, height=100)
        self.ign_scroll.pack(fill="both", expand=True)
        self.ign_container = self.ign_scroll.inner
        self.ign_container.configure(style="White.TFrame")

        alias_box = ttk.LabelFrame(grid_f, text="Синонимы названий услуг (из YCLIENTS → правильное название)", padding=(10, 6))
        alias_box.grid(row=0, column=1, rowspan=2, sticky="nsew")

        add_a = ttk.Frame(alias_box)
        add_a.pack(fill="x", pady=(0, 6))
        add_a.columnconfigure(0, weight=1)
        add_a.columnconfigure(1, weight=1)

        ttk.Label(add_a, text="Из YCLIENTS:", style="Muted.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(add_a, text="Заменить на:", style="Muted.TLabel").grid(row=0, column=1, sticky="w", padx=(6, 0))

        ttk.Entry(add_a, textvariable=self.new_alias_from_var).grid(row=1, column=0, sticky="ew", padx=(0, 6))
        e_ato = ttk.Entry(add_a, textvariable=self.new_alias_to_var)
        e_ato.grid(row=1, column=1, sticky="ew", padx=(6, 6))
        ttk.Button(add_a, text="+ Добавить", command=self._add_service_alias).grid(row=1, column=2)
        e_ato.bind("<Return>", lambda _e: self._add_service_alias())

        self.alias_scroll = ScrollableFrame(alias_box, height=240)
        self.alias_scroll.pack(fill="both", expand=True)
        self.alias_container = self.alias_scroll.inner
        self.alias_container.configure(style="White.TFrame")

        self._render_filters_lists()

    def _build_settings_backup_subtab(self):
        sc = ScrollableFrame(self.stab_backup, height=340)
        self.bkp_settings_scroll = sc
        sc.pack(fill="both", expand=True)
        sc.set_bg(self._pal()["bg"])
        content = sc.inner

        sec_box = ttk.LabelFrame(content, text="1. Безопасность: PIN-код на «Настройки», шифрование токена и предохранитель", padding=(12, 8))
        sec_box.pack(fill="x", pady=(0, 10))

        ttk.Label(sec_box, textvariable=self.sec_pin_status_var, font=("Segoe UI", 9, "bold")).pack(anchor="w", pady=(0, 4))
        pin_btns = ttk.Frame(sec_box)
        pin_btns.pack(fill="x", pady=(0, 6))
        self.btn_pin_set = self._make_icon_button(pin_btns, "lock_key", "Установить PIN-код", self._setup_or_change_pin, style="Accent.TButton", fallback_icon="🔐")
        self.btn_pin_set.pack(side="left", padx=(0, 8))
        self.btn_pin_disable = self._make_icon_button(pin_btns, "unlock", "Отключить PIN-код", self._disable_pin, fallback_icon="🔓")
        self.btn_pin_disable.pack(side="left")

        ttk.Label(
            sec_box,
            text="PIN-код защищает только вкладку «Настройки» (с автоблокировкой при выходе). Если PIN забыт — удалите блок «security» в settings.json.",
            style="Muted.TLabel",
            wraplength=760,
        ).pack(anchor="w", pady=(0, 6))

        ttk.Label(sec_box, textvariable=self.sec_token_status_var, style="Muted.TLabel").pack(anchor="w", pady=(0, 6))
        ttk.Checkbutton(
            sec_box,
            text="Предупреждать перед отправкой полного Excel-отчёта в общий рабочий чат (защита от случайной отправки премий)",
            variable=self.sec_warn_excel_var,
        ).pack(anchor="w")

        bk_box = ttk.LabelFrame(content, text="2. Резервная копия настроек, прайса и истории (Бэкап / Восстановление)", padding=(12, 8))
        bk_box.pack(fill="x", pady=(0, 10))

        ttk.Label(
            bk_box,
            text="Сохраняются: services.json, prices.json, settings.json, telegram_contacts.json, completed_records.json, new_clients.json и history.json.",
            style="Muted.TLabel",
        ).pack(anchor="w", pady=(0, 6))

        ttk.Checkbutton(
            bk_box,
            text="Также включить в бэкап все готовые отчёты (.xlsx) из папки отчётов",
            variable=self.backup_include_reports,
        ).pack(anchor="w", pady=(0, 4))

        ttk.Checkbutton(
            bk_box,
            text="Включить токен Telegram-бота в архив (по умолчанию выключено — безопасно для облака; включайте только при переносе на другой ПК)",
            variable=self.backup_include_secrets,
        ).pack(anchor="w", pady=(0, 8))

        bk_btns = ttk.Frame(bk_box)
        bk_btns.pack(fill="x", pady=(0, 10))
        ttk.Button(bk_btns, text="Создать бэкап (.zip)...", style="Accent.TButton", command=self._create_backup).pack(side="left", padx=(0, 10))
        ttk.Button(bk_btns, text="Восстановить из бэкапа...", command=self._restore_backup).pack(side="left")

        ttk.Separator(bk_box, orient="horizontal").pack(fill="x", pady=(2, 8))
        ttk.Label(bk_box, text="Автоматический бэкап (папка Backups, всегда без токена бота):", font=("Segoe UI", 9, "bold")).pack(anchor="w", pady=(0, 4))

        ab_chk_row = ttk.Frame(bk_box)
        ab_chk_row.pack(fill="x", pady=(0, 4))
        ttk.Checkbutton(
            ab_chk_row,
            text="Включить автобэкап",
            variable=self.ab_enabled_var,
        ).pack(side="left", padx=(0, 14))
        ttk.Checkbutton(
            ab_chk_row,
            text="Создавать при каждом формировании Excel-отчёта",
            variable=self.ab_on_report_var,
        ).pack(side="left")

        ab_num_row = ttk.Frame(bk_box)
        ab_num_row.pack(fill="x", pady=(2, 6))
        ttk.Label(ab_num_row, text="При запуске раз в").pack(side="left", padx=(0, 5))
        ttk.Entry(ab_num_row, textvariable=self.ab_interval_var, width=5, justify="center").pack(side="left", padx=(0, 5))
        ttk.Label(ab_num_row, text="дн.    Хранить последних копий:").pack(side="left", padx=(0, 5))
        ttk.Entry(ab_num_row, textvariable=self.ab_max_copies_var, width=5, justify="center").pack(side="left", padx=(0, 12))
        ttk.Button(ab_num_row, text="Сделать автобэкап сейчас", command=lambda: self._run_auto_backup(reason="manual", force=True, silent=False)).pack(side="left", padx=(0, 6))
        ttk.Button(ab_num_row, text="Папка Backups", command=self._open_backups_folder).pack(side="left")

        ttk.Label(bk_box, textvariable=self.ab_status_var, style="Muted.TLabel").pack(anchor="w")
        self._refresh_auto_backup_status()

        upd_box = ttk.LabelFrame(content, text="3. Обновления программы (GitHub Releases)", padding=(12, 8))
        upd_box.pack(fill="x", pady=(0, 10))
        upd_box.columnconfigure(1, weight=1)

        ttk.Checkbutton(
            upd_box,
            text="Проверять обновления на GitHub автоматически при запуске программы",
            variable=self.upd_enabled_var,
        ).grid(row=0, column=0, columnspan=4, sticky="w", pady=(0, 6))

        ttk.Label(upd_box, text="Репозиторий GitHub:").grid(row=1, column=0, sticky="w", padx=(0, 8), pady=3)
        ttk.Entry(upd_box, textvariable=self.upd_repo_var).grid(row=1, column=1, sticky="ew", padx=(0, 6), pady=3)
        self._make_icon_button(
            upd_box,
            "refresh",
            "Проверить сейчас",
            lambda: self._check_updates_async(manual=True),
            style="Accent.TButton",
            fallback_icon="↻",
        ).grid(row=1, column=2, padx=(0, 6), pady=3)
        ttk.Button(upd_box, text="Открыть GitHub", command=self._open_github_repo_in_browser).grid(row=1, column=3, pady=3)

        ttk.Label(
            upd_box,
            text="Формат: логин/репозиторий (например, iman-yan/analitika-yclients) или полная ссылка https://github.com/...",
            style="Muted.TLabel",
        ).grid(row=2, column=1, columnspan=3, sticky="w", pady=(0, 4))

        ttk.Label(upd_box, textvariable=self.upd_status_var, style="Muted.TLabel").grid(row=3, column=0, columnspan=4, sticky="w")
        self._refresh_update_status_hint()

        tools_box = ttk.LabelFrame(content, text="4. Папки и диагностика", padding=(12, 8))
        tools_box.pack(fill="x")

        tools_row = ttk.Frame(tools_box)
        tools_row.pack(fill="x")
        ttk.Button(tools_row, text="Открыть рабочую папку", command=lambda: open_file_in_os(str(APP_DIR))).pack(side="left", padx=(0, 8))
        ttk.Button(tools_row, text="Открыть папку отчётов", command=self._open_reports_folder).pack(side="left", padx=(0, 8))
        ttk.Button(tools_row, text="Открыть лог ошибок", command=self._open_error_log).pack(side="left", padx=(0, 8))
        ttk.Button(tools_row, text="Запустить гид настройки...", command=lambda: self._open_setup_wizard(is_first_run=False)).pack(side="left")

        self.history_info_lbl = ttk.Label(tools_box, text="", style="Muted.TLabel")
        self.history_info_lbl.pack(anchor="w", pady=(10, 0))
        self._refresh_history_info_label()

    def _refresh_security_ui_state(self):
        pin_on = ka.is_settings_pin_active(self.settings)
        self.sec_pin_status_var.set(
            "🔒 Вход во вкладку «Настройки» защищён PIN-кодом (хэш PBKDF2-SHA256)."
            if pin_on
            else "🔓 PIN-код на вкладку «Настройки» не установлен (свободный доступ)."
        )
        if hasattr(self, "btn_pin_set"):
            has_img = bool(self._get_ui_icon("lock_key", base_px=16))
            p_lbl = (" Сменить PIN-код" if pin_on else " Установить PIN-код") if has_img else ("🔐 Сменить PIN-код" if pin_on else "🔐 Установить PIN-код")
            self.btn_pin_set.configure(text=p_lbl)
        if hasattr(self, "btn_pin_disable"):
            self.btn_pin_disable.configure(state="normal" if pin_on else "disabled")
        if hasattr(self, "btn_lock_settings"):
            if pin_on:
                self.btn_lock_settings.pack(side="left", padx=(8, 0))
            else:
                self.btn_lock_settings.pack_forget()

        tg = self.settings.get("telegram") or {}
        if self._saved_tg_token:
            prev_tok = ka.mask_token_preview(self._saved_tg_token)
            method_lbl = "Windows DPAPI" if sys.platform.startswith("win") else "локальное шифрование"
            self.tg_saved_token_hint_var.set(f"🔒 Токен сохранён ({prev_tok}, {method_lbl}). Вставьте новый выше, чтобы заменить.")
            self.sec_token_status_var.set(f"🔐 Токен Telegram-бота защищён ({method_lbl}), скрыт в логах и не попадает в обычный бэкап.")
        elif tg.get("_token_unreadable"):
            self.tg_saved_token_hint_var.set("⚠ Сохранённый токен зашифрован на другом ПК/учётке Windows — вставьте токен заново.")
            self.sec_token_status_var.set("⚠ Токен бота перенесён с другого ПК — требуется повторный ввод во вкладке «Telegram-бот».")
        else:
            self.tg_saved_token_hint_var.set("Токен пока не задан. После сохранения он автоматически зашифруется на диске.")
            self.sec_token_status_var.set("🔐 Шифрование токена (Windows DPAPI) и маскировка логов активны (токен бота пока не задан).")

    def _apply_settings_lock_view(self):
        if not (hasattr(self, "settings_lock_frame") and hasattr(self, "settings_content_frame")):
            return
        locked = ka.is_settings_pin_active(self.settings) and (not self._settings_unlocked)
        if hasattr(self.notebook, "set_locked_badge"):
            self.notebook.set_locked_badge(self.TAB_SETTINGS, locked)
        if locked:
            self.settings_content_frame.pack_forget()
            self.settings_lock_frame.pack(fill="both", expand=True)
        else:
            self.settings_lock_frame.pack_forget()
            self.settings_content_frame.pack(fill="both", expand=True)

    def _prompt_unlock_settings(self, title: str = "Вход в «Настройки»", prompt_text: str = "Введите PIN-код руководителя для доступа к настройкам:") -> bool:
        dlg = PinPromptDialog(self, title=title, prompt_text=prompt_text)
        dlg.wait_window()
        return bool(dlg.verified)

    def _unlock_settings_from_placeholder(self):
        if not ka.is_settings_pin_active(self.settings) or self._prompt_unlock_settings():
            self._settings_unlocked = True
            self._apply_settings_lock_view()

    def _lock_settings_now(self):
        if self.dirty_settings:
            ans = messagebox.askyesnocancel(
                "Несохранённые настройки",
                "Сохранить изменения перед блокировкой настроек?",
            )
            if ans is None:
                return
            if ans is True:
                if not self._save_settings_from_ui(show_dialog=False):
                    return
            else:
                self._sync_settings_vars()
        self._settings_unlocked = False
        self._apply_settings_lock_view()
        self._suppress_tab_guard = True
        self.notebook.select(self.TAB_MAIN)
        self._last_tab_index = self.TAB_MAIN
        self._suppress_tab_guard = False
        self.status_text.set("Вкладка «Настройки» заблокирована PIN-кодом.")
        self.show_toast("Вкладка «Настройки» заблокирована", kind="info")

    def _setup_or_change_pin(self):
        is_change = ka.is_settings_pin_active(self.settings)
        if is_change:
            if not self._prompt_unlock_settings(
                title="Подтверждение текущего PIN-кода",
                prompt_text="Введите текущий PIN-код, чтобы задать новый:",
            ):
                return
        dlg = PinSetupDialog(self, is_change=is_change)
        dlg.wait_window()
        if not dlg.new_pin:
            return
        salt_hex, hash_hex = ka.hash_pin(dlg.new_pin)
        sec = dict(ka.DEFAULT_SECURITY)
        sec.update(self.settings.get("security") or {})
        sec["pin_enabled"] = True
        sec["pin_salt"] = salt_hex
        sec["pin_hash"] = hash_hex
        self.settings["security"] = sec
        ka.save_settings(self.settings)
        self._settings_unlocked = True
        self._refresh_security_ui_state()
        self._apply_settings_lock_view()
        self.status_text.set("PIN-код на вкладку «Настройки» успешно сохранён.")
        messagebox.showinfo("PIN-код установлен", "Вкладка «Настройки» теперь защищена PIN-кодом.\nПри переходе на любую другую вкладку она будет автоматически блокироваться.")

    def _disable_pin(self):
        if not ka.is_settings_pin_active(self.settings):
            return
        if not self._prompt_unlock_settings(
            title="Отключение PIN-кода",
            prompt_text="Введите текущий PIN-код, чтобы отключить защиту вкладки «Настройки»:",
        ):
            return
        sec = dict(ka.DEFAULT_SECURITY)
        sec.update(self.settings.get("security") or {})
        sec["pin_enabled"] = False
        sec["pin_salt"] = ""
        sec["pin_hash"] = ""
        self.settings["security"] = sec
        ka.save_settings(self.settings)
        self._settings_unlocked = True
        self._refresh_security_ui_state()
        self._apply_settings_lock_view()
        self.status_text.set("PIN-код на вкладку «Настройки» отключён.")
        messagebox.showinfo("PIN-код отключён", "Защита вкладки «Настройки» PIN-кодом отключена.")

    def _refresh_history_info_label(self):
        cnt = len(self.history_store)
        periods_str = ", ".join(sorted(self.history_store.keys())) if cnt else "пока пусто (заполняется при создании отчётов)"
        if hasattr(self, "history_info_lbl"):
            self.history_info_lbl.config(text=f"Сохранено периодов в history.json ({cnt}): {periods_str}")

    def _render_filters_lists(self):
        for w in self.excl_container.winfo_children():
            w.destroy()
        excl_list = self.settings.get("excluded_staff") or []
        if not excl_list:
            ttk.Label(self.excl_container, text="Нет скрытых сотрудников", style="WhiteMuted.TLabel", padding=8).pack(anchor="w")
        else:
            for idx, name in enumerate(excl_list):
                p = self._pal()
                bg = p["surface"] if idx % 2 == 0 else p["zebra"]
                rf = tk.Frame(self.excl_container, bg=bg, pady=2)
                rf.pack(fill="x")
                tk.Label(rf, text=name, bg=bg, fg=p["fg"], anchor="w", padx=6).pack(side="left", fill="x", expand=True)
                ttk.Button(rf, text="×", width=3, command=lambda n=name: self._remove_excluded_staff(n)).pack(side="right", padx=4)

        if hasattr(self, "excl_combo"):
            candidates = sorted(
                {m["short_name"] for m in self.all_masters}
                | {r["name"] for r in (self.all_retention_data or {}).get("rows", [])}
            )
            self.excl_combo["values"] = candidates
        if hasattr(self, "tg_contacts_container"):
            self._render_tg_role_contacts()

        for w in self.ign_container.winfo_children():
            w.destroy()
        ign_list = self.settings.get("ignored_services") or []
        if not ign_list:
            ttk.Label(self.ign_container, text="Нет игнорируемых услуг", style="WhiteMuted.TLabel", padding=8).pack(anchor="w")
        else:
            for idx, svc in enumerate(ign_list):
                p = self._pal()
                bg = p["surface"] if idx % 2 == 0 else p["zebra"]
                rf = tk.Frame(self.ign_container, bg=bg, pady=2)
                rf.pack(fill="x")
                tk.Label(rf, text=svc, bg=bg, fg=p["fg"], anchor="w", padx=6).pack(side="left", fill="x", expand=True)
                ttk.Button(rf, text="×", width=3, command=lambda s=svc: self._remove_ignored_service(s)).pack(side="right", padx=4)

        for w in self.alias_container.winfo_children():
            w.destroy()
        aliases = self.settings.get("service_aliases") or {}
        if not aliases:
            ttk.Label(self.alias_container, text="Нет синонимов", style="WhiteMuted.TLabel", padding=8).pack(anchor="w")
        else:
            for idx, (src_k, dst_v) in enumerate(aliases.items()):
                p = self._pal()
                bg = p["surface"] if idx % 2 == 0 else p["zebra"]
                rf = tk.Frame(self.alias_container, bg=bg, pady=2)
                rf.pack(fill="x")
                tk.Label(rf, text=f"{src_k}  →  {dst_v}", bg=bg, fg=p["fg"], anchor="w", padx=6).pack(side="left", fill="x", expand=True)
                ttk.Button(rf, text="×", width=3, command=lambda k=src_k: self._remove_service_alias(k)).pack(side="right", padx=4)

    def _add_excluded_staff(self):
        name = " ".join(self.new_excl_staff_var.get().strip().split())
        if not name:
            return
        cur = list(self.settings.get("excluded_staff") or [])
        if any(ka._norm_key(x) == ka._norm_key(name) for x in cur):
            return
        cur.append(name)
        self.settings["excluded_staff"] = cur
        ka.save_settings(self.settings)
        self.new_excl_staff_var.set("")
        self._render_filters_lists()
        self._apply_staff_filters_and_refresh()
        self.status_text.set(f"Сотрудник «{name}» скрыт из отчёта.")

    def _remove_excluded_staff(self, name: str):
        cur = [x for x in (self.settings.get("excluded_staff") or []) if ka._norm_key(x) != ka._norm_key(name)]
        self.settings["excluded_staff"] = cur
        ka.save_settings(self.settings)
        self._render_filters_lists()
        self._apply_staff_filters_and_refresh()
        self.status_text.set(f"Сотрудник «{name}» возвращён в отчёт.")

    def _add_ignored_service(self):
        svc = " ".join(self.new_ignored_var.get().strip().split())
        if not svc:
            return
        cur = list(self.settings.get("ignored_services") or [])
        if any(ka._norm_key(x) == ka._norm_key(svc) for x in cur):
            return
        cur.append(svc)
        self.settings["ignored_services"] = cur
        ka.save_settings(self.settings)
        self.new_ignored_var.set("")
        self._render_filters_lists()
        self._reload_current_dynamics_if_loaded()
        self.status_text.set(f"Услуга «{svc}» добавлена в игнорируемые.")

    def _remove_ignored_service(self, svc: str):
        cur = [x for x in (self.settings.get("ignored_services") or []) if ka._norm_key(x) != ka._norm_key(svc)]
        self.settings["ignored_services"] = cur
        ka.save_settings(self.settings)
        self._render_filters_lists()
        self._reload_current_dynamics_if_loaded()
        self.status_text.set(f"Услуга «{svc}» убрана из игнорируемых.")

    def _add_service_alias(self):
        src = " ".join(self.new_alias_from_var.get().strip().split())
        dst = " ".join(self.new_alias_to_var.get().strip().split())
        if not src or not dst:
            messagebox.showwarning("Заполните оба поля", "Укажите исходное название из YCLIENTS и название для замены.")
            return
        aliases = dict(self.settings.get("service_aliases") or {})
        aliases[src] = dst
        self.settings["service_aliases"] = aliases
        ka.save_settings(self.settings)
        self.new_alias_from_var.set("")
        self.new_alias_to_var.set("")
        self._render_filters_lists()
        self._reload_current_dynamics_if_loaded()
        self.status_text.set(f"Добавлен синоним: «{src}» → «{dst}».")

    def _remove_service_alias(self, src_key: str):
        aliases = dict(self.settings.get("service_aliases") or {})
        aliases.pop(src_key, None)
        self.settings["service_aliases"] = aliases
        ka.save_settings(self.settings)
        self._render_filters_lists()
        self._reload_current_dynamics_if_loaded()
        self.status_text.set(f"Удалён синоним «{src_key}».")

    def _choose_custom_downloads_dir(self):
        chosen = filedialog.askdirectory(
            title="Выберите папку по умолчанию для выгрузок YCLIENTS (.xls)",
            initialdir=str(get_downloads_dir(self.settings)),
        )
        if chosen:
            self.dl_dir_var.set(chosen)

    def _choose_custom_reports_dir(self):
        chosen = filedialog.askdirectory(
            title="Выберите папку по умолчанию для сохранения отчётов (.xlsx)",
            initialdir=str(get_reports_dir(self.settings)),
        )
        if chosen:
            self.rep_dir_var.set(chosen)

    def _open_error_log(self):
        log_path = APP_DIR / "kpd_app_error.log"
        if log_path.exists():
            open_file_in_os(str(log_path))
        else:
            messagebox.showinfo("Лог ошибок пуст", "Ошибок при работе программы не зафиксировано.")

    def _save_settings_from_ui(self, show_dialog: bool = True) -> bool:
        raw_kmin = self.kpd_thr_var.get().strip().replace(" ", "").replace(",", ".")
        raw_kgood = self.kpd_good_var.get().strip().replace(" ", "").replace(",", ".")
        raw_rmin = self.ret_thr_var.get().strip().replace(" ", "").replace(",", ".").replace("%", "")
        raw_rgood = self.ret_good_var.get().strip().replace(" ", "").replace(",", ".").replace("%", "")

        try:
            k_min = round(float(raw_kmin), 2)
            k_good = round(float(raw_kgood), 2)
            if not (0 < k_min <= 10 and 0 < k_good <= 10) or k_good < k_min:
                raise ValueError()
        except ValueError:
            messagebox.showerror("Некорректные пороги КПД", "Оба порога должны быть > 0, а зелёный ≥ красного (например, 1.30 и 1.50).")
            return False

        try:
            r_min = float(raw_rmin)
            r_good = float(raw_rgood)
            if not (0 <= r_min <= 100 and 0 <= r_good <= 100) or r_good < r_min:
                raise ValueError()
            r_min_c = int(r_min) if r_min.is_integer() else round(r_min, 2)
            r_good_c = int(r_good) if r_good.is_integer() else round(r_good, 2)
        except ValueError:
            messagebox.showerror("Некорректные пороги возвращаемости", "Укажите проценты 0..100, зелёный ≥ красного (например, 50 и 70).")
            return False

        dl_dir = self.dl_dir_var.get().strip()
        if dl_dir and not Path(dl_dir).is_dir():
            messagebox.showerror("Папка не найдена", f"Папка выгрузок не существует:\n{dl_dir}")
            return False

        rep_dir = self.rep_dir_var.get().strip()
        if rep_dir:
            try:
                Path(rep_dir).mkdir(parents=True, exist_ok=True)
            except Exception as e:
                messagebox.showerror("Ошибка папки отчётов", f"Не удалось открыть/создать папку:\n{rep_dir}\n\n{e}")
                return

        self.settings["salon_name"] = self.salon_name_var.get().strip()
        self.settings["first_run_completed"] = True
        self.settings["kpd_min_threshold"] = k_min
        self.settings["kpd_good_threshold"] = k_good
        self.settings["retention_min_threshold_pct"] = r_min_c
        self.settings["retention_good_threshold_pct"] = r_good_c
        self.settings["open_after_save"] = bool(self.open_after_save.get())
        try:
            bt1_k = round(float(self.bon_t1_kpd_var.get().strip().replace(" ", "").replace(",", ".")), 2)
            bt1_p = round(float(self.bon_t1_pct_var.get().strip().replace(" ", "").replace(",", ".").replace("%", "")), 2)
            bt2_k = round(float(self.bon_t2_kpd_var.get().strip().replace(" ", "").replace(",", ".")), 2)
            bt2_p = round(float(self.bon_t2_pct_var.get().strip().replace(" ", "").replace(",", ".").replace("%", "")), 2)
            bg_p = round(float(self.bon_goods_pct_var.get().strip().replace(" ", "").replace(",", ".").replace("%", "") or "0"), 2)
            blk = round(float(self.bon_lead_kpd_var.get().strip().replace(" ", "").replace(",", ".") or "0"), 2)
            bld = round(float(self.bon_lead_dopy_var.get().strip().replace(" ", "").replace(",", ".") or "0"), 2)
            br_p = round(float(self.bon_ret_pct_var.get().strip().replace(" ", "").replace(",", ".").replace("%", "") or "70"), 2)
            br_a = round(float(self.bon_ret_amt_var.get().strip().replace(" ", "").replace(",", ".") or "0"), 2)
            bg_min = round(float(self.bon_goods_min_sales_var.get().strip().replace(" ", "").replace(",", ".") or "0"), 2)
            bg_amt = round(float(self.bon_goods_plan_amt_var.get().strip().replace(" ", "").replace(",", ".") or "0"), 2)
            tgg = round(float(self.bon_team_goods_goal_var.get().strip().replace(" ", "").replace(",", ".") or "0"), 2)
            tga = round(float(self.bon_team_goods_amt_var.get().strip().replace(" ", "").replace(",", ".") or "0"), 2)
            tdg = round(float(self.bon_team_dopy_goal_var.get().strip().replace(" ", "").replace(",", ".") or "0"), 2)
            tda = round(float(self.bon_team_dopy_amt_var.get().strip().replace(" ", "").replace(",", ".") or "0"), 2)
            if not (0 <= bt1_k <= 10 and 0 <= bt2_k <= 10 and bt2_k >= bt1_k):
                raise ValueError("kpd_tier")
            if not (0 <= bt1_p <= 100 and 0 <= bt2_p <= 100 and 0 <= bg_p <= 100 and 0 <= br_p <= 100):
                raise ValueError("pct")
            if min(blk, bld, br_a, bg_min, bg_amt, tgg, tga, tdg, tda) < 0:
                raise ValueError("neg")
        except ValueError:
            messagebox.showerror(
                "Некорректные настройки премий",
                "Проверьте значения на вкладке «Настройки → Премии и мотивация»:\n"
                "• КПД Уровня 2 должен быть ≥ Уровня 1;\n• Проценты от 0 до 100, суммы бонусов ≥ 0.",
            )
            return False

        self.settings["downloads_dir"] = dl_dir
        self.settings["reports_dir"] = rep_dir
        self.settings["bonuses"] = {
            "enabled": bool(self.bon_enabled_var.get()),
            "tier1_min_kpd": bt1_k,
            "tier1_dopy_pct": bt1_p,
            "tier2_min_kpd": bt2_k,
            "tier2_dopy_pct": bt2_p,
            "goods_pct": bg_p,
            "leader_kpd_bonus": int(blk) if blk.is_integer() else blk,
            "leader_dopy_bonus": int(bld) if bld.is_integer() else bld,
            "retention_bonus_enabled": bool(self.bon_ret_enabled_var.get()),
            "retention_min_pct": int(br_p) if br_p.is_integer() else br_p,
            "retention_bonus_amount": int(br_a) if br_a.is_integer() else br_a,
            "goods_bonus_enabled": bool(self.bon_goods_plan_enabled_var.get()),
            "goods_min_sales": int(bg_min) if bg_min.is_integer() else bg_min,
            "goods_bonus_amount": int(bg_amt) if bg_amt.is_integer() else bg_amt,
            "team_goods_goal": int(tgg) if tgg.is_integer() else tgg,
            "team_goods_bonus": int(tga) if tga.is_integer() else tga,
            "team_dopy_goal": int(tdg) if tdg.is_integer() else tdg,
            "team_dopy_bonus": int(tda) if tda.is_integer() else tda,
        }
        tg_tid = self.tg_thread_id_var.get().strip()
        if tg_tid and not tg_tid.isdigit():
            messagebox.showerror("Некорректный ID ветки", "ID ветки (топика) Telegram должен быть целым числом или пустым.")
            return False
        eff_tok = self._get_effective_tg_token()
        self._saved_tg_token = eff_tok
        self.settings["telegram"] = {
            "enabled": bool(self.tg_enabled_var.get()),
            "bot_token": eff_tok,
            "chat_id": self.tg_chat_id_var.get().strip(),
            "thread_id": tg_tid,
            "send_png": bool(self.tg_send_png_var.get()),
            "send_xlsx": bool(self.tg_send_xlsx_var.get()),
            "send_xlsx_to_managers": bool(self.tg_send_xlsx_mgr_var.get()),
            "manager_chat_id": "",
            "manager_thread_id": "",
            "admin_chats": {},
            "master_chats": {},
        }
        raw_ab_iv = self.ab_interval_var.get().strip() or "7"
        raw_ab_mc = self.ab_max_copies_var.get().strip() or "10"
        if not raw_ab_iv.isdigit() or not (1 <= int(raw_ab_iv) <= 90):
            messagebox.showerror("Некорректный интервал автобэкапа", "Укажите период автобэкапа в днях от 1 до 90.")
            return False
        if not raw_ab_mc.isdigit() or not (1 <= int(raw_ab_mc) <= 50):
            messagebox.showerror("Некорректное число копий", "Укажите количество хранимых копий автобэкапа от 1 до 50.")
            return False
        sec = dict(ka.DEFAULT_SECURITY)
        sec.update(self.settings.get("security") or {})
        sec["warn_excel_in_work_chat"] = bool(self.sec_warn_excel_var.get())
        self.settings["security"] = sec
        ab_cfg = dict(ka.DEFAULT_AUTO_BACKUP)
        ab_cfg.update(self.settings.get("auto_backup") or {})
        ab_cfg["enabled"] = bool(self.ab_enabled_var.get())
        ab_cfg["on_report"] = bool(self.ab_on_report_var.get())
        ab_cfg["interval_days"] = int(raw_ab_iv)
        ab_cfg["max_copies"] = int(raw_ab_mc)
        self.settings["auto_backup"] = ab_cfg
        raw_repo = self.upd_repo_var.get().strip()
        try:
            norm_repo = ka.normalize_github_repo(raw_repo, strict=True) if raw_repo else ka.DEFAULT_GITHUB_REPO
        except ValueError as exc:
            messagebox.showerror("Некорректный репозиторий GitHub", str(exc))
            return False
        up_cfg = dict(ka.DEFAULT_UPDATES)
        up_cfg.update(self.settings.get("updates") or {})
        up_cfg["enabled"] = bool(self.upd_enabled_var.get())
        up_cfg["github_repo"] = norm_repo
        self.settings["updates"] = up_cfg
        ka._sync_contacts_to_settings_mirror(self.telegram_contacts, self.settings)
        ka.save_settings(self.settings)

        self._sync_settings_vars()
        self._refresh_header_title()
        self._refresh_prev_month_context()
        self._refresh_banner_text()
        self._refresh_previews()
        self.status_text.set(
            f"Настройки сохранены: КПД (< {k_min:.2f} / ≥ {k_good:.2f}), Возвращаемость (< {ka._format_threshold_pct(r_min_c)}% / ≥ {ka._format_threshold_pct(r_good_c)}%)."
        )
        self._set_dirty("settings", False)
        if show_dialog:
            self.show_toast("Настройки сохранены и применены")
        return True

    def _reset_settings(self):
        if not messagebox.askyesno(
            "Сбросить все настройки?",
            "Вернуть пороги KPI, папки по умолчанию, список скрытых сотрудников, синонимы и игнорируемые услуги к исходным значениям?",
        ):
            return
        prev_tg = dict(self.settings.get("telegram") or {})
        prev_sec = dict(self.settings.get("security") or {})
        prev_upd = dict(self.settings.get("updates") or {})
        self.settings = ka.make_default_settings()
        self.settings["first_run_completed"] = True
        if prev_tg.get("bot_token") or prev_tg.get("chat_id"):
            self.settings["telegram"].update(prev_tg)
        if prev_sec:
            self.settings["security"].update(prev_sec)
        if prev_upd:
            self.settings["updates"].update(prev_upd)
        ka._sync_contacts_to_settings_mirror(self.telegram_contacts, self.settings)
        ka.save_settings(self.settings)
        self._sync_settings_vars()
        self._sync_motivation_challenge_controls()
        self._refresh_header_title()
        self._render_filters_lists()
        self._reload_current_dynamics_if_loaded()
        self._apply_staff_filters_and_refresh()
        self._refresh_banner_text()
        self._refresh_previews()
        self.status_text.set("Все настройки сброшены к значениям по умолчанию.")

    def _refresh_auto_backup_status(self):
        if not hasattr(self, "ab_status_var"):
            return
        try:
            files = ka.list_auto_backups(self.current_branch_dir)
            if files:
                newest = files[0]
                dt_s = datetime.datetime.fromtimestamp(newest.stat().st_mtime).strftime("%d.%m.%Y %H:%M")
                self.ab_status_var.set(f"Копий в Backups: {len(files)}  •  последний: {newest.name} ({dt_s})")
            else:
                self.ab_status_var.set("Автобэкапов в папке Backups пока нет.")
        except Exception:
            self.ab_status_var.set("")

    def _open_backups_folder(self):
        bdir = ka.get_backups_dir(self.current_branch_dir, create=True)
        open_file_in_os(str(bdir))

    def _run_auto_backup(self, reason: str = "startup", force: bool = False, silent: bool = True):
        try:
            res = ka.run_auto_backup(
                app_dir=self.current_branch_dir,
                settings=self.settings,
                reason=reason,
                force=force,
            )
        except Exception as exc:
            if not silent:
                messagebox.showerror("Ошибка автобэкапа", f"Не удалось создать автобэкап:\n{exc}")
            return None
        self._refresh_auto_backup_status()
        if res.get("created") and not silent:
            self.status_text.set(f"Автобэкап сохранён: Backups/{res['filename']} (копий: {res['total_copies']}).")
            self.show_toast(f"Автобэкап сохранён: {res['filename']}")
        return res

    def _get_effective_github_repo(self) -> str:
        raw = self.upd_repo_var.get().strip() if hasattr(self, "upd_repo_var") else ""
        if raw:
            return ka.normalize_github_repo(raw, strict=False)
        return ka.normalize_github_repo((self.settings.get("updates") or {}).get("github_repo") or ka.DEFAULT_GITHUB_REPO, strict=False)

    def _refresh_update_status_hint(self):
        if not hasattr(self, "upd_status_var"):
            return
        repo = self._get_effective_github_repo()
        up_cfg = self.settings.get("updates") or {}
        last_d = str(up_cfg.get("last_check_date") or "").strip()
        if not repo:
            self.upd_status_var.set("Репозиторий GitHub не указан — введите его выше и нажмите «Сохранить настройки».")
        elif self._pending_update_info and self._pending_update_info.get("has_update"):
            lv = self._pending_update_info.get("latest_version")
            self.upd_status_var.set(f"Доступна новая версия: v {lv} (у вас v {APP_VERSION}).")
        elif last_d:
            self.upd_status_var.set(f"Репозиторий: {repo}  •  Последняя проверка: {last_d} (установлена v {APP_VERSION}).")
        else:
            self.upd_status_var.set(f"Репозиторий: {repo}  •  Установлена версия v {APP_VERSION}.")

    def _open_github_repo_in_browser(self):
        repo = self._get_effective_github_repo()
        if not repo:
            messagebox.showinfo("Репозиторий не указан", "Сначала введите адрес репозитория GitHub (например, iman-yan/analitika-yclients).")
            return
        open_url_in_browser(f"https://github.com/{repo}/releases")

    def _show_update_banner(self, info: dict):
        self._pending_update_info = info
        if not hasattr(self, "update_banner_holder"):
            return
        p = self._pal()
        lv = info.get("latest_version") or ""
        self.update_banner_holder.configure(bg=p["bg"])
        self.update_banner.configure(bg=p["banner_bg"], highlightbackground=p["banner_border"])
        self.lbl_update_banner.configure(
            text=f"Доступно обновление: {APP_NAME} v {lv} (у вас v {APP_VERSION}) — можно обновить в 1 клик",
            bg=p["banner_bg"],
            fg=p["banner_fg"],
        )
        if not self.update_banner_holder.winfo_ismapped():
            cur_page = self.notebook._pages[self.notebook.select()]
            self.update_banner_holder.pack(in_=self.notebook.content_area, side="top", fill="x", before=cur_page)
        self._refresh_update_status_hint()

    def _dismiss_update_banner(self):
        if hasattr(self, "update_banner_holder"):
            self.update_banner_holder.pack_forget()

    def _open_pending_update_dialog(self):
        if self._pending_update_info:
            UpdateDialog(self, self._pending_update_info)

    def _check_updates_async(self, manual: bool = False):
        if self._update_check_running:
            if manual:
                self.show_toast("Проверка обновлений уже выполняется...", kind="info", duration_ms=1600)
            return

        up_cfg = dict(ka.DEFAULT_UPDATES)
        up_cfg.update(self.settings.get("updates") or {})
        raw_repo = (self.upd_repo_var.get().strip() if manual else str(up_cfg.get("github_repo") or "").strip()) or ka.DEFAULT_GITHUB_REPO

        if not raw_repo:
            if manual:
                if messagebox.askyesno(
                    "Репозиторий GitHub не настроен",
                    "Адрес репозитория GitHub ещё не указан.\n\n"
                    "Открыть «Настройки → Безопасность и бэкап», чтобы указать ваш репозиторий (например, iman-yan/analitika-yclients)?",
                ):
                    self.notebook.select(self.TAB_SETTINGS)
                    if hasattr(self, "settings_nb") and hasattr(self, "stab_backup"):
                        self.settings_nb.select(self.stab_backup)
            return

        try:
            repo = ka.normalize_github_repo(raw_repo, strict=True)
        except ValueError as exc:
            if manual:
                messagebox.showerror("Некорректный репозиторий GitHub", str(exc))
            return

        if not manual and not up_cfg.get("enabled", True):
            return

        self._update_check_running = True
        if manual:
            self.status_text.set(f"Проверяю обновления на GitHub ({repo})...")
            self.upd_status_var.set("Проверяю обновления на GitHub...")

        is_frozen = bool(getattr(sys, "frozen", False))

        def _worker():
            try:
                info = ka.check_github_update(repo, current_version=APP_VERSION, is_frozen=is_frozen)
                self.after(0, lambda res=info: self._on_update_check_finished(res, None, manual))
            except Exception as exc:
                err_s = str(exc)
                self.after(0, lambda e=err_s: self._on_update_check_finished(None, e, manual))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_update_check_finished(self, info, error_msg, manual: bool):
        self._update_check_running = False
        try:
            if not self.winfo_exists():
                return
        except Exception:
            return

        if error_msg:
            if manual:
                self.status_text.set("Не удалось проверить обновления.")
                self.upd_status_var.set("Ошибка проверки обновлений.")
                messagebox.showwarning("Проверка обновлений", error_msg)
            return

        today_s = datetime.date.today().strftime("%Y-%m-%d")
        up_cfg = dict(ka.DEFAULT_UPDATES)
        up_cfg.update(self.settings.get("updates") or {})
        up_cfg["last_check_date"] = today_s
        if manual and info.get("repo"):
            up_cfg["github_repo"] = info["repo"]
        self.settings["updates"] = up_cfg
        try:
            ka.save_settings(self.settings)
        except Exception:
            pass

        if info.get("has_update"):
            skipped = str(up_cfg.get("skipped_version") or "").strip()
            self._pending_update_info = info
            self._refresh_update_status_hint()
            if manual:
                self.status_text.set(f"Найдено обновление: {APP_NAME} v {info['latest_version']}!")
                self._show_update_banner(info)
                UpdateDialog(self, info)
            elif skipped != info.get("latest_version"):
                self._show_update_banner(info)
        else:
            self._pending_update_info = None
            self._dismiss_update_banner()
            self._refresh_update_status_hint()
            if manual:
                self.status_text.set(f"У вас установлена актуальная версия ({APP_NAME} v {APP_VERSION}).")
                self.show_toast(f"У вас актуальная версия v {APP_VERSION}")

    def _restart_application(self):
        """Сохраняет состояние окна и перезапускает программу после обновления."""
        self._save_window_state()
        try:
            if getattr(sys, "frozen", False):
                subprocess.Popen([sys.executable], cwd=str(APP_DIR))
            else:
                bat_p = APP_DIR / "start_kpd_gui.bat"
                if sys.platform.startswith("win") and bat_p.is_file():
                    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
                    subprocess.Popen(["cmd", "/c", str(bat_p)], cwd=str(APP_DIR), creationflags=creationflags)
                else:
                    subprocess.Popen([sys.executable, str(APP_DIR / "kpd_app.py")], cwd=str(APP_DIR))
        except Exception as exc:
            messagebox.showwarning(
                "Перезапуск",
                f"Не удалось перезапустить автоматически ({exc}). Запустите start_kpd_gui.bat вручную.",
            )
            return
        self.destroy()

    def _create_backup(self):
        stamp = datetime.datetime.now().strftime("%Y-%m-%d_%H-%M")
        out_zip = filedialog.asksaveasfilename(
            title="Сохранить резервную копию (.zip)",
            initialdir=str(APP_DIR),
            initialfile=f"kpd_backup_{stamp}.zip",
            defaultextension=".zip",
            filetypes=[("Архив ZIP (*.zip)", "*.zip")],
        )
        if not out_zip:
            return
        inc_sec = bool(self.backup_include_secrets.get())
        if inc_sec and self._saved_tg_token:
            if not messagebox.askyesno(
                "Токен бота в архиве",
                "Вы включили опцию «Включить токен Telegram-бота в архив».\n\n"
                "Не отправляйте такой архив в общие чаты и не загружайте в публичное облако — используйте его только для переноса на другой ПК.\n\nПродолжить?",
            ):
                return
        try:
            saved = ka.create_backup_zip(
                target_zip=out_zip,
                app_dir=self.current_branch_dir,
                include_reports=bool(self.backup_include_reports.get()),
                reports_dir=get_reports_dir(self.settings),
                include_secrets=inc_sec,
            )
        except Exception as e:
            messagebox.showerror("Ошибка бэкапа", f"Не удалось создать архив:\n{e}")
            return
        self.status_text.set(f"Бэкап создан: {Path(out_zip).name} (файлов: {len(saved)}).")
        messagebox.showinfo("Бэкап создан", f"Резервная копия сохранена:\n{out_zip}\n\nФайлов в архиве: {len(saved)}")

    def _restore_backup(self):
        zip_path = filedialog.askopenfilename(
            title="Выберите архив резервной копии (.zip)",
            initialdir=str(APP_DIR),
            filetypes=[("Архив ZIP (*.zip)", "*.zip")],
        )
        if not zip_path:
            return
        if not messagebox.askyesno(
            "Восстановить из бэкапа?",
            f"Текущие настройки, прайс и сохранённые базы будут заменены данными из:\n{Path(zip_path).name}\n\nПродолжить?",
        ):
            return
        try:
            restored = ka.restore_backup_zip(
                zip_path=zip_path,
                app_dir=self.current_branch_dir,
                reports_dir=get_reports_dir(self.settings),
            )
            if not restored:
                messagebox.showwarning("Архив пуст", "В выбранном архиве не найдено файлов резервной копии программы.")
                return
        except Exception as e:
            messagebox.showerror("Ошибка восстановления", f"Не удалось восстановить бэкап:\n{e}")
            return

        self.prices = ka.load_prices()
        self.services = ka.load_services(fallback_prices=self.prices)
        self.prices = ka.services_to_prices_dict(self.services)
        self.settings = ka.load_settings()
        self.telegram_contacts = ka.load_telegram_contacts(settings=self.settings)
        self.telegram_log = ka.load_telegram_log()
        self.new_clients_store = ka.load_new_clients_store()
        self.completed_store = ka.load_completed_records_store()
        self.skipped_masters_store = ka.load_skipped_masters_store()
        self.history_store = ka.load_history_store()

        self._sync_settings_vars()
        self._sync_motivation_challenge_controls()
        self._render_prices_list()
        self._render_filters_lists()
        self._refresh_history_info_label()
        self._reload_current_dynamics_if_loaded()
        self._apply_staff_filters_and_refresh()
        self._refresh_banner_text()
        self._refresh_previews()
        self.status_text.set(f"Бэкап восстановлен ({len(restored)} файлов).")
        messagebox.showinfo(
            "Восстановлено",
            "Восстановлены файлы:\n• " + "\n• ".join(restored[:15])
            + (f"\n... и ещё {len(restored) - 15}" if len(restored) > 15 else ""),
        )

    # ------------------------------------------------------------------
    # ВКЛАДКА 3: СПРАВКА
    # ------------------------------------------------------------------
    def _build_help_tab(self):
        ttk.Label(
            self.tab_help,
            text="Где брать данные в YCLIENTS и как считается КПД",
            style="Title.TLabel",
        ).pack(anchor="w", pady=(0, 8))

        dyn_url = getattr(
            ka,
            "YCLIENTS_HELP_DYNAMICS_URL",
            "https://support.yclients.ru/45-46-401--dinamika-po-sotrudnikam/",
        )
        ret_url = getattr(
            ka,
            "YCLIENTS_HELP_RETENTION_URL",
            "https://support.yclients.ru/45-46-386--statistika-vozvrashaemosti/",
        )

        # Нижняя панель быстрых ссылок на базу знаний YCLIENTS (упаковывается ДО текста)
        links_box = ttk.LabelFrame(
            self.tab_help,
            text="Официальные инструкции службы поддержки YCLIENTS",
            padding=(10, 6),
        )
        links_box.pack(side="bottom", fill="x", pady=(10, 0))

        ttk.Button(
            links_box,
            text="Открыть: Динамика по сотрудникам",
            command=lambda u=dyn_url: open_url_in_browser(u),
        ).pack(side="left", padx=(0, 8))

        ttk.Button(
            links_box,
            text="Открыть: Статистика возвращаемости",
            command=lambda u=ret_url: open_url_in_browser(u),
        ).pack(side="left")

        ttk.Label(
            links_box,
            text="Откроется в браузере по умолчанию",
            style="Muted.TLabel",
        ).pack(side="right")

        box = ttk.Frame(self.tab_help)
        box.pack(side="top", fill="both", expand=True)

        p_h = self._pal()
        txt = tk.Text(box, wrap="word", font=("Segoe UI", 10), bg=p_h["surface"], fg=p_h["fg"], relief="solid", bd=1, padx=14, pady=12, spacing1=1, spacing3=2)
        self.help_txt = txt
        vsb = ttk.Scrollbar(box, orient="vertical", command=txt.yview)
        txt.configure(yscrollcommand=vsb.set)
        txt.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        txt.tag_configure("heading", font=("Segoe UI", 10, "bold"), foreground="#1E3A5F")
        txt.tag_configure("body", font=("Segoe UI", 10), foreground="#1F2937")

        def _insert_link(tag_name: str, label: str, url: str):
            txt.tag_configure(tag_name, font=("Segoe UI", 10, "underline"), foreground="#1D4ED8")
            txt.tag_bind(tag_name, "<Button-1>", lambda _e, u=url: open_url_in_browser(u))
            txt.tag_bind(tag_name, "<Enter>", lambda _e: txt.config(cursor="hand2"))
            txt.tag_bind(tag_name, "<Leave>", lambda _e: txt.config(cursor=""))
            txt.insert("end", label, tag_name)

        # Раздел 1
        txt.insert("end", "1. ОТЧЁТ «ДИНАМИКА ПО СОТРУДНИКАМ» (.xls)\n", "heading")
        txt.insert(
            "end",
            "   YCLIENTS → Аналитика → Отчёты → По сотрудникам в динамике → Выбрать период → Выгрузить в Excel.\n"
            "   Из этого файла автоматически берутся: список мастеров, количество всех услуг, допы, продажи товаров и средний чек.\n"
            "   Строка «Чаевые» исключается из расчёта автоматически.\n"
            "   Подробная инструкция YCLIENTS: ",
            "body",
        )
        _insert_link("link_dyn", dyn_url, dyn_url)
        txt.insert("end", "\n\n", "body")

        # Раздел 2
        txt.insert("end", "2. ОТЧЁТ «СТАТИСТИКА ВОЗВРАЩАЕМОСТИ» (.xls, опционально)\n", "heading")
        txt.insert(
            "end",
            "   YCLIENTS → Аналитика → Отчёты → Возвращаемость → Выбрать период за 3 месяца → Выгрузить в Excel.\n"
            "   Создаёт отдельную вкладку «Возвращаемость» с графиком и подтягивает процент возвращаемости на главную\n"
            "   вкладку «Допы» и в рейтинг на вкладке «Топы».\n"
            "   Подробная инструкция YCLIENTS: ",
            "body",
        )
        _insert_link("link_ret", ret_url, ret_url)
        txt.insert("end", "\n\n", "body")

        # Раздел 3
        txt.insert("end", "3. КОЛИЧЕСТВО ЛЮДЕЙ (ЗАВЕРШЁННЫЕ ЗАПИСИ) — ВВОД ВРУЧНУЮ\n", "heading")
        txt.insert(
            "end",
            "   YCLIENTS → Аналитика → Основные показатели → выбрать нужный период → выбрать мастера → блок «Завершённых».\n"
            "   Этот показатель не выгружается из YCLIENTS, поэтому вводится на главной вкладке.\n\n",
            "body",
        )

        # Раздел 4
        txt.insert("end", "4. НОВЫЕ КЛИЕНТЫ (ФАКТ) — ВВОД ВРУЧНУЮ\n", "heading")
        txt.insert(
            "end",
            "   Вводится фактическое количество новых клиентов без учёта повторных клиентов с пометкой «ранее был».\n\n",
            "body",
        )

        # Раздел 5
        txt.insert("end", "5. ДОП. УСЛУГИ И ЦЕНЫ\n", "heading")
        txt.insert(
            "end",
            "   Во вкладке «Доп. услуги и цены» можно менять стоимость, переименовывать существующие доп. услуги,\n"
            "   добавлять новые и удалять неактуальные. Все формулы Excel подстраиваются автоматически.\n\n",
            "body",
        )

        # Раздел 6
        txt.insert("end", "6. ФОРМУЛА КПД И ЦВЕТОВЫЕ ПОРОГИ\n", "heading")
        txt.insert(
            "end",
            "   • КПД = Всего услуг выполнено (с коэффициентами) / Завершённых записей.\n"
            "   • Коэффициенты: PREMIUM стрижка / борода = ×2 (+1 доп); Комплекс = ×2;\n"
            "     PREMIUM Комплекс стрижка = ×4 (+3 допа); PREMIUM Комплекс стрижка + борода = ×5 (+3 допа).\n"
            "   • Зелёный — лидер по показателю среди мастеров.\n"
            "   • Красный — КПД или Возвращаемость ниже заданного порога (по умолчанию 1.30 и 50%; настраиваются во вкладке «Настройки»).\n\n",
            "body",
        )

        # Раздел 7: Горячие клавиши
        txt.insert("end", "7. ГОРЯЧИЕ КЛАВИШИ (РАБОТАЮТ НА RU И EN РАСКЛАДКАХ)\n", "heading")
        txt.insert(
            "end",
            "   • Ctrl + S — сохранить данные на текущей вкладке (цифры мастеров / каталог услуг / настройки).\n"
            "   • Ctrl + E — сформировать итоговый отчёт Excel.\n"
            "   • Ctrl + M — открыть мастер «Закрыть месяц» (пошаговый чеклист закрытия месяца).\n"
            "   • F5 — подхватить свежие .xls выгрузки из «Загрузок».\n\n",
            "body",
        )

        # Раздел 8
        txt.insert("end", "8. О ПРОГРАММЕ\n", "heading")
        txt.insert(
            "end",
            f"   {APP_NAME} — YCLIENTS (версия {APP_VERSION})\n"
            f"   Разработчик: {APP_DEVELOPER}",
            "body",
        )

        txt.configure(state="disabled")

    # ------------------------------------------------------------------
    # ВКЛАДКА «О ПРОГРАММЕ» (ОПИСАНИЕ, ОБРАТНАЯ СВЯЗЬ И ИСТОРИЯ ВЕРСИЙ)
    # ------------------------------------------------------------------
    def _open_feedback_dialog(self):
        FeedbackDialog(self)

    def _load_about_logo_image(self):
        """Загружает логотип приложения (app_icon.ico) 48x48 px для карточки «О программе»."""
        size_px = max(44, int(round(48 * getattr(self, "_dpi_scale", 1.0))))
        ico_p = find_app_icon_path()
        if ico_p and _HAS_PIL_TK and _PIL_Image is not None and _PIL_ImageTk is not None:
            try:
                with _PIL_Image.open(ico_p) as im:
                    im_rgba = im.convert("RGBA").resize((size_px, size_px), _PIL_Image.Resampling.LANCZOS)
                    return _PIL_ImageTk.PhotoImage(im_rgba)
            except Exception:
                pass
        return self._get_ui_icon("history", base_px=40)

    def _build_history_tab(self):
        p = self._pal()

        # Верхняя карточка «О программе» с логотипом, версией и кнопкой связи
        hero = tk.Frame(
            self.tab_history,
            bg=p["card_bg"],
            highlightbackground=p["card_border"],
            highlightthickness=1,
            padx=16,
            pady=12,
        )
        self.about_hero_card = hero
        hero.pack(side="top", fill="x", pady=(0, 10))

        self._about_logo_img = self._load_about_logo_image()
        self._about_hero_bgs = []

        if self._about_logo_img is not None:
            lbl_logo = tk.Label(hero, image=self._about_logo_img, bg=p["card_bg"])
            lbl_logo.pack(side="left", padx=(0, 14))
            self._about_hero_bgs.append(lbl_logo)

        info_col = tk.Frame(hero, bg=p["card_bg"])
        info_col.pack(side="left", fill="both", expand=True)
        self._about_hero_bgs.append(info_col)

        self.lbl_about_title = tk.Label(
            info_col,
            text=f"{APP_NAME}  v {APP_VERSION}",
            bg=p["card_bg"],
            fg=p["title"],
            font=("Segoe UI", 14, "bold"),
            anchor="w",
        )
        self.lbl_about_title.pack(fill="x")

        self.lbl_about_sub = tk.Label(
            info_col,
            text="Настольное приложение для автоматизации расчёта КПД, мотивации мастеров, годовой аналитики и рассылок в Telegram из выгрузок YCLIENTS.",
            bg=p["card_bg"],
            fg=p["fg"],
            font=("Segoe UI", 9),
            anchor="w",
            justify="left",
            wraplength=540,
        )
        self.lbl_about_sub.pack(fill="x", pady=(2, 4))

        self.lbl_about_dev = tk.Label(
            info_col,
            text=f"Разработчик: {APP_DEVELOPER}  •  Telegram: {APP_DEVELOPER_TG}",
            bg=p["card_bg"],
            fg=p["link_fg"],
            font=("Segoe UI", 9, "bold"),
            anchor="w",
            cursor="hand2",
        )
        self.lbl_about_dev.pack(anchor="w")
        self.lbl_about_dev.bind("<Button-1>", lambda _e: self._open_feedback_dialog())

        actions_col = tk.Frame(hero, bg=p["card_bg"])
        actions_col.pack(side="right", padx=(12, 0))
        self._about_hero_bgs.append(actions_col)

        self._make_tg_button(
            actions_col,
            "Связаться с разработчиком",
            self._open_feedback_dialog,
            style="Accent.TButton",
        ).pack(side="top", fill="x", pady=(0, 6))
        self._make_icon_button(
            actions_col,
            "refresh",
            "Проверить обновления",
            lambda: self._check_updates_async(manual=True),
            fallback_icon="↻",
        ).pack(side="top", fill="x")

        # Внутренние подвкладки: «Описание и возможности» + «История версий»
        self.about_nb = ttk.Notebook(self.tab_history)
        self.about_nb.pack(side="top", fill="both", expand=True)

        self.about_tab_overview = ttk.Frame(self.about_nb, padding=(10, 10))
        self.about_tab_changelog = ttk.Frame(self.about_nb, padding=(10, 10))
        self._add_notebook_icon_tab(self.about_nb, self.about_tab_overview, "history", "Описание и возможности", fallback_icon="ℹ")
        self._add_notebook_icon_tab(self.about_nb, self.about_tab_changelog, "scroll", "История версий", fallback_icon="📜")

        # --- Подвкладка 1: Описание и возможности ---
        ov_bot = ttk.Frame(self.about_tab_overview)
        ov_bot.pack(side="bottom", fill="x", pady=(8, 0))
        self._make_tg_button(
            ov_bot,
            f"Оставить отзыв или идею ({APP_DEVELOPER_TG})",
            self._open_feedback_dialog,
            style="Accent.TButton",
        ).pack(side="left")
        ttk.Button(
            ov_bot,
            text="Открыть «Историю версий»",
            command=lambda: self.about_nb.select(self.about_tab_changelog),
        ).pack(side="right")

        ov_box = ttk.Frame(self.about_tab_overview)
        ov_box.pack(side="top", fill="both", expand=True)

        about_txt = tk.Text(
            ov_box,
            wrap="word",
            font=("Segoe UI", 10),
            bg=p["surface"],
            fg=p["fg"],
            relief="solid",
            bd=1,
            padx=16,
            pady=12,
            spacing1=2,
            spacing3=2,
        )
        self.about_txt = about_txt
        ov_vsb = ttk.Scrollbar(ov_box, orient="vertical", command=about_txt.yview)
        about_txt.configure(yscrollcommand=ov_vsb.set)
        about_txt.pack(side="left", fill="both", expand=True)
        ov_vsb.pack(side="right", fill="y")

        about_txt.tag_configure("heading", font=("Segoe UI", 11, "bold"), foreground=p["title"], spacing1=6, spacing3=3)
        about_txt.tag_configure("body", font=("Segoe UI", 10), foreground=p["fg"])
        about_txt.tag_configure("sep", foreground=p["sep_fg"])

        overview_sections = [
            (
                "1. Отчёт и расчёт КПД в один клик",
                "• Подхватывает стандартные выгрузки YCLIENTS (.xls) перетаскиванием в окно, кнопкой «Подхватить свежие» (F5) или автоматически при возврате в программу.\n"
                "• Показывает 4 живые KPI-карточки итогов салона, подсветку порогов KPI, сравнение Δ с прошлым месяцем, контроль опечаток и галочку «Отпуск» на месяц.\n"
                "• Формирует готовый Excel (.xlsx) с живыми формулами, графиками и рейтингами, а мастер «Закрыть месяц» (Ctrl+M) ведёт по 5 шагам закрытия периода.",
            ),
            (
                "2. Мотивация команды и доски для стаффа",
                "• «Доска доп. услуг» с гибкой настройкой ежемесячных «заруб» (пресеты, ручной выбор услуг, оценка по %, шт. или ₽, минимум визитов и приз).\n"
                "• PNG-матрица детализации всех услуг — администратор открывает картинку в Telegram на телефоне и обновляет доску в стаффе без Excel.\n"
                "• «Доска продаж товаров», прогноз «Темп месяца», сводка для чата с рекордами/сериями и персональные карточки достижений мастеров.",
            ),
            (
                "3. Динамика за год и сеть филиалов",
                "• Интерактивные графики по месяцам (весь салон или отдельный мастер на фоне среднего по салону и целевых порогов KPI) с подсказками при наведении.\n"
                "• Автосбор истории из готовых отчётов .xlsx и выгрузка сводного годового отчёта Excel.\n"
                "• Поддержка нескольких филиалов с раздельными прайсами, историей и сравнением точек в отчёте «Сеть салонов».",
            ),
            (
                "4. Универсальный каталог услуг и премии",
                "• Настройка основных, комплексных и доп. услуг под любое заведение (импорт из .xls, коэффициенты КПД, допы, цены, поиск и массовое редактирование).\n"
                "• Редактор синонимов, список игнорируемых услуг («Чаевые») и скрытие сотрудников.\n"
                "• Опциональный ступенчатый расчёт премий (КПД, товары, лидерство, возвращаемость и командный план салона) с отдельным листом «Премии» в Excel.",
            ),
            (
                "5. Встроенный Telegram-бот с ролями и безопасностью",
                "• Единый справочник ролей (Руководитель / Администратор / Мастер): сводка и PNG уходят в общий чат, полный Excel — только руководителям, матрица доски — админам, личные карточки — мастерам в личку.\n"
                "• Журнал отправок защищает от дублей, токен бота шифруется средствами Windows DPAPI, а вкладку «Настройки» можно закрыть PIN-кодом.\n"
                "• Вся база хранится локально на компьютере, поддерживаются резервные копии (.zip), светлая и тёмная темы оформления.",
            ),
        ]

        for idx_s, (h_txt, b_txt) in enumerate(overview_sections):
            if idx_s > 0:
                about_txt.insert("end", "─" * 72 + "\n", "sep")
            about_txt.insert("end", h_txt + "\n", "heading")
            about_txt.insert("end", b_txt + "\n\n", "body")
        about_txt.configure(state="disabled")

        # --- Подвкладка 2: История версий ---
        box = ttk.Frame(self.about_tab_changelog)
        box.pack(fill="both", expand=True)

        txt = tk.Text(
            box,
            wrap="word",
            font=("Segoe UI", 10),
            bg=p["surface"],
            fg=p["fg"],
            relief="solid",
            bd=1,
            padx=16,
            pady=12,
            spacing1=2,
            spacing3=2,
        )
        self.history_txt = txt
        vsb = ttk.Scrollbar(box, orient="vertical", command=txt.yview)
        txt.configure(yscrollcommand=vsb.set)
        txt.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        # Стили для версий и категорий изменений
        txt.tag_configure("ver_latest", font=("Segoe UI", 11, "bold"), foreground=p["title"], spacing1=4, spacing3=4)
        txt.tag_configure("ver_old", font=("Segoe UI", 11, "bold"), foreground=p["fg"], spacing1=10, spacing3=4)
        txt.tag_configure("lbl_add", font=("Segoe UI", 10, "bold"), foreground="#006100")
        txt.tag_configure("lbl_fix", font=("Segoe UI", 10, "bold"), foreground="#9C0006")
        txt.tag_configure("lbl_imp", font=("Segoe UI", 10, "bold"), foreground="#1D4ED8")
        txt.tag_configure("lbl_rep", font=("Segoe UI", 10, "bold"), foreground="#92400E")
        txt.tag_configure("lbl_del", font=("Segoe UI", 10, "bold"), foreground="#6B7280")
        txt.tag_configure("desc", font=("Segoe UI", 10), foreground=p["fg"])
        txt.tag_configure("sep", foreground=p["sep_fg"])

        tag_by_kind = {
            "добавлено": "lbl_add",
            "исправлено": "lbl_fix",
            "улучшено": "lbl_imp",
            "заменено": "lbl_rep",
            "изменено": "lbl_rep",
            "удалено": "lbl_del",
        }

        for idx, (ver, items) in enumerate(ka.VERSION_HISTORY):
            if idx > 0:
                txt.insert("end", "─" * 72 + "\n", "sep")
            ver_tag = "ver_latest" if idx == 0 else "ver_old"
            suffix = "  (текущая)" if idx == 0 else ""
            txt.insert("end", f"{ver}{suffix}\n", ver_tag)
            for kind, desc in items:
                k_tag = tag_by_kind.get(kind.strip().lower(), "lbl_imp")
                txt.insert("end", f"{kind}: ", k_tag)
                txt.insert("end", f"{desc}\n", "desc")
            txt.insert("end", "\n")

        txt.configure(state="disabled")
    # ------------------------------------------------------------------
    # ЛОГИКА ЗАГРУЗКИ ФАЙЛОВ И ОБНОВЛЕНИЯ ТАБЛИЦЫ
    # ------------------------------------------------------------------
    def _auto_discover_files(self):
        """Автоматически подхватывает свежие .xls выгрузки из выбранной папки выгрузок или рабочей папки."""
        search_dirs = []
        custom_dl = str(self.settings.get("downloads_dir") or "").strip()
        if custom_dl and Path(custom_dl).is_dir():
            search_dirs.append(Path(custom_dl))
        search_dirs.extend([self.current_branch_dir, APP_DIR])

        latest = ka.find_latest_yclients_files(search_dirs)
        if latest.get("retention"):
            self._load_retention_file(str(latest["retention"]), silent=True)
        if latest.get("dynamics"):
            self._load_dynamics_file(str(latest["dynamics"]), silent=True)

    def _load_latest_from_downloads(self):
        """Кнопка «Подхватить свежие (.xls)»: находит самые новые по дате выгрузки в Загрузках и рабочей папке."""
        dl_dir = get_downloads_dir(self.settings)
        latest = ka.find_latest_yclients_files([dl_dir, self.current_branch_dir, APP_DIR])
        loaded = []
        if latest.get("retention"):
            self._load_retention_file(str(latest["retention"]), silent=False)
            loaded.append(f"Возвращаемость: {latest['retention'].name}")
        if latest.get("dynamics"):
            self._load_dynamics_file(str(latest["dynamics"]), silent=False)
            loaded.append(f"Динамика: {latest['dynamics'].name}")

        if loaded:
            self.status_text.set("Подхвачены свежие файлы: " + " | ".join(loaded))
            self.show_toast("Подхвачены свежие выгрузки .xls")
        else:
            messagebox.showinfo(
                "Выгрузки не найдены",
                f"В папке «{dl_dir}» и рабочей папке не найдено свежих .xls выгрузок YCLIENTS.\n\n"
                "Выгрузите отчёт из YCLIENTS или перетащите .xls файл прямо в окно программы.",
            )

    def _init_drag_and_drop(self):
        """
        Подключает Drag & Drop:
          1) Приоритетно через нативный tkinterdnd2 (OLE tkdnd, без Win32 WNDPROC);
          2) Если tkinterdnd2 не установлен — через безопасный comctl32.SetWindowSubclass + очередь deque.
        """
        if _HAS_TKDND and _TKDND_FILES is not None and hasattr(self, "drop_target_register"):
            try:
                self.drop_target_register(_TKDND_FILES)
                self.dnd_bind("<<Drop>>", self._on_tkdnd_drop)
                self._dnd_enabled = True
                self._dnd_mode = "tkdnd"
                return
            except Exception:
                pass

        if sys.platform.startswith("win"):
            self._dnd_mode = "win32"
            self.bind("<Map>", self._ensure_windows_dnd, add="+")
            self.after(250, self._ensure_windows_dnd)
            self.after(1200, self._ensure_windows_dnd)
            self.after(120, self._poll_drop_queue)

    def _on_tkdnd_drop(self, event):
        """Обработчик перетаскивания от нативного tkinterdnd2."""
        raw_data = getattr(event, "data", "") or ""
        try:
            raw_paths = list(self.tk.splitlist(raw_data))
        except Exception:
            raw_paths = [
                m.group(1) if m.group(1) is not None else m.group(2)
                for m in re.finditer(r"\{([^}]+)\}|(\S+)", str(raw_data))
            ]
        cleaned = [str(p).strip() for p in raw_paths if str(p).strip()]
        if cleaned:
            self.after(10, lambda p=cleaned: self._handle_dropped_files(p))
        return getattr(event, "action", "copy")

    def _ensure_windows_dnd(self, _event=None):
        """Подключает/поддерживает резервный Win32 Drag & Drop после отображения окна."""
        if _event is not None and _event.widget is not self:
            return
        if enable_windows_drag_and_drop(self, self._drop_queue):
            self._dnd_enabled = True

    def _poll_drop_queue(self):
        """Безопасно забирает перетащенные файлы из очереди в основном потоке Tkinter."""
        try:
            while self._drop_queue:
                paths = self._drop_queue.popleft()
                self._handle_dropped_files(paths)
        except Exception as e:
            self.report_callback_exception(type(e), e, e.__traceback__)
        finally:
            try:
                if self.winfo_exists():
                    self.after(120, self._poll_drop_queue)
            except Exception:
                pass

    def _handle_dropped_files(self, paths: list):
        """Обрабатывает перетаскивание одного или нескольких .xls файлов прямо в окно программы."""
        now = time.monotonic()
        sig = tuple(paths)
        last_sig, last_ts = self._last_drop_sig
        if sig == last_sig and (now - last_ts) < 0.35:
            return
        self._last_drop_sig = (sig, now)

        loaded_any = []
        skipped = []
        for raw_path in paths:
            p = Path(raw_path)
            if not p.is_file():
                continue
            if p.suffix.lower() != ".xls":
                skipped.append(p.name)
                continue
            ftype = ka.detect_yclients_xls_type(str(p))
            if ftype == "dynamics":
                self._load_dynamics_file(str(p), silent=False)
                loaded_any.append(f"Динамика: {p.name}")
            elif ftype == "retention":
                self._load_retention_file(str(p), silent=False)
                loaded_any.append(f"Возвращаемость: {p.name}")
            else:
                skipped.append(p.name)

        if loaded_any:
            try:
                cur_tab = self.notebook.index(self.notebook.select())
                if cur_tab not in (self.TAB_MAIN, self.TAB_MOTIVATION):
                    self.notebook.select(self.TAB_MAIN)
            except Exception:
                pass
            self.status_text.set("Загружено перетаскиванием: " + " | ".join(loaded_any))
        elif skipped:
            messagebox.showwarning(
                "Неподходящий файл",
                "Перетащите .xls выгрузки YCLIENTS («Динамика по сотрудникам» или «Статистика возвращаемости»).\n\n"
                "Не распознаны: " + ", ".join(skipped),
            )

    def _browse_dynamics(self):
        path = filedialog.askopenfilename(
            title="Выберите выгрузку «Динамика по сотрудникам» (.xls)",
            initialdir=str(get_downloads_dir(self.settings)),
            filetypes=[("Файлы Excel 97-2003 (*.xls)", "*.xls"), ("Все файлы", "*.*")],
        )
        if path:
            self._load_dynamics_file(path, silent=False)

    def _browse_retention(self):
        path = filedialog.askopenfilename(
            title="Выберите выгрузку «Статистика возвращаемости» (.xls)",
            initialdir=str(get_downloads_dir(self.settings)),
            filetypes=[("Файлы Excel 97-2003 (*.xls)", "*.xls"), ("Все файлы", "*.*")],
        )
        if path:
            self._load_retention_file(path, silent=False)

    def _clear_retention(self):
        self.ret_filepath.set("")
        self.all_retention_data = None
        self._refresh_file_freshness_badges()
        self.retention_data = None
        self.retention_map = {}
        self._refresh_previews()
        self.status_text.set("Выгрузка возвращаемости очищена (вкладка «Возвращаемость» не будет добавлена).")

    def _reload_current_dynamics_if_loaded(self):
        cur_path = self.dyn_filepath.get().strip()
        if cur_path and os.path.exists(cur_path):
            self._load_dynamics_file(cur_path, silent=True, preferred_period=self.selected_period.get())

    def _load_dynamics_file(self, path: str, silent: bool = False, preferred_period: str = None):
        try:
            periods, masters = ka.parse_yclients_xls(
                path,
                service_aliases=self.settings.get("service_aliases"),
                ignored_services=self.settings.get("ignored_services"),
            )
            if not periods or not masters:
                raise ValueError("Не удалось найти мастеров или периоды в выбранном файле.")
        except Exception as e:
            if not silent:
                messagebox.showerror("Ошибка чтения файла", f"Не удалось разобрать файл динамики:\n{e}")
            return

        self.dyn_filepath.set(path)
        self._loaded_dyn_sig = self._file_sig(path)
        if hasattr(self, "fresh_banner_holder") and "dynamics" in (self._pending_fresh_files or {}):
            self._pending_fresh_files.pop("dynamics", None)
            if not self._pending_fresh_files:
                self.fresh_banner_holder.pack_forget()
        self._refresh_file_freshness_badges()
        self.periods = periods
        self.all_masters = masters
        self.period_combo["values"] = periods
        self.selected_period.set(preferred_period if (preferred_period and preferred_period in periods) else periods[0])
        self._render_filters_lists()
        self._apply_staff_filters_and_refresh()
        self.status_text.set(
            f"Загружена динамика: {Path(path).name} (мастеров: {len(self.masters)} из {len(self.all_masters)}, периодов: {len(periods)})."
        )

    def _load_retention_file(self, path: str, silent: bool = False):
        try:
            ret_data = ka.parse_retention_xls(path)
            if not ret_data.get("rows"):
                raise ValueError("В файле возвращаемости не найдено данных по мастерам.")
        except Exception as e:
            if not silent:
                messagebox.showerror("Ошибка чтения файла", f"Не удалось разобрать файл возвращаемости:\n{e}")
            return

        self.ret_filepath.set(path)
        self._loaded_ret_sig = self._file_sig(path)
        if hasattr(self, "fresh_banner_holder") and "retention" in (self._pending_fresh_files or {}):
            self._pending_fresh_files.pop("retention", None)
            if not self._pending_fresh_files:
                self.fresh_banner_holder.pack_forget()
        self._refresh_file_freshness_badges()
        self.all_retention_data = ret_data
        self._render_filters_lists()
        self._apply_staff_filters_and_refresh(repopulate_masters=False)
        self.status_text.set(
            f"Загружена возвращаемость: {Path(path).name} ({len(self.retention_data['rows'])} мастеров, {ret_data['period_label']})."
        )

    def _apply_staff_filters_and_refresh(self, repopulate_masters: bool = True):
        excl = self.settings.get("excluded_staff") or []
        self.masters = ka.filter_masters(self.all_masters, excl)
        self.retention_data = ka.filter_retention_data(self.all_retention_data, excl) if self.all_retention_data else None
        self.retention_map = (
            {ka._norm_key(r["name"]): r["retention_pct"] for r in self.retention_data.get("rows", [])}
            if self.retention_data
            else {}
        )
        self._refresh_prev_month_context()
        self._refresh_banner_text()
        self._refresh_unknown_services_banner()
        self._refresh_motivation_tab()
        if repopulate_masters and self.masters:
            self._populate_masters_table()
        else:
            self._refresh_previews()

    def _refresh_prev_month_context(self):
        period_name = self.selected_period.get()
        if not period_name:
            self.prev_period_name, self.prev_metrics = None, {}
            return
        eff_rep = get_reports_dir(self.settings)
        self.prev_period_name, self.prev_metrics = ka.get_previous_month_metrics(
            period_name,
            self.history_store,
            search_dirs=[eff_rep, REPORTS_DIR, APP_DIR],
        )

    def _on_period_changed(self, _event=None):
        new_period = self.selected_period.get()
        if self.dirty_manual and self._active_period and self._active_period != new_period and self.masters:
            ans = messagebox.askyesnocancel(
                "Несохранённые цифры по мастерам",
                f"Вы изменили цифры за период «{self._active_period}», но не сохранили их.\n\n"
                "Сохранить перед переключением на другой период?",
            )
            if ans is None:
                self.selected_period.set(self._active_period)
                return
            elif ans is True:
                self._save_manual_inputs_only(show_dialog=False, target_period=self._active_period)
        self._refresh_prev_month_context()
        self._refresh_banner_text()
        self._refresh_unknown_services_banner()
        self._refresh_motivation_tab()
        self._populate_masters_table()
        self.status_text.set(f"Выбран период: {self.selected_period.get()}")

    def _sync_masters_columns(self):
        if hasattr(self, "hdr_frame") and hasattr(self, "masters_scroll"):
            sync_table_header_and_rows(
                self.hdr_frame,
                [it["row_frame"] for it in self.master_rows_ui],
                self.MASTER_TABLE_COLS,
                spacer_frame=getattr(self, "hdr_scroll_spacer", None),
                vsb_widget=self.masters_scroll.vsb,
            )

    def _sync_header_scrollbar(self, event=None):
        sb_w = event.width if (event and event.width > 1) else self.masters_scroll.vsb.winfo_reqwidth()
        if sb_w > 0:
            self.hdr_scroll_spacer.configure(width=sb_w)
            self.hdr_frame.columnconfigure(len(self.MASTER_TABLE_COLS), minsize=sb_w, weight=0)
        self.after_idle(self._sync_masters_columns)

    def _validate_int_input(self, proposed: str) -> bool:
        return proposed == "" or proposed.isdigit()

    def _get_skipped_names_for_period(self, period_name: str = None) -> list:
        p_name = period_name or self.selected_period.get()
        if not p_name:
            return []
        if self.master_rows_ui and self._active_period == p_name:
            return [
                r["sname"]
                for r in self.master_rows_ui
                if r.get("skip_var") is not None and r["skip_var"].get()
            ]
        return ka.get_skipped_for_period(self.skipped_masters_store, p_name)

    def _get_active_masters_and_retention(self, period_name: str = None):
        """
        Возвращает (active_masters, active_retention_data, active_retention_map, skipped_names)
        с учётом мастеров, отмеченных галочкой «Отпуск» за указанный месяц.
        """
        skipped = self._get_skipped_names_for_period(period_name)
        if not skipped:
            return list(self.masters), self.retention_data, dict(self.retention_map), []
        excl_keys = {ka._norm_key(x) for x in skipped if str(x).strip()}
        act_m = [m for m in self.masters if ka._norm_key(m["short_name"]) not in excl_keys]
        act_ret = ka.filter_retention_data(self.retention_data, skipped) if self.retention_data else None
        act_rmap = {k: v for k, v in self.retention_map.items() if k not in excl_keys}
        return act_m, act_ret, act_rmap, skipped

    def _on_master_skip_toggled(self, row_entry: dict):
        period_name = self.selected_period.get()
        if period_name:
            skipped = self._get_skipped_names_for_period(period_name)
            if skipped:
                self.skipped_masters_store[period_name] = skipped
            else:
                self.skipped_masters_store.pop(period_name, None)
            ka.save_skipped_masters_store(self.skipped_masters_store)
        self._update_single_preview(row_entry, announce_warning=False)
        self._refresh_team_plan_bar()
        self._refresh_kpi_cards()
        self._refresh_motivation_tab()
        sn = row_entry["sname"]
        if row_entry["skip_var"].get():
            self.status_text.set(f"Мастер «{sn}» отмечен как «В отпуске» — исключён из расчёта только за «{period_name}».")
            self.show_toast(f"«{sn}» в отпуске — пропущен в «{period_name}»", kind="info", duration_ms=2200)
        else:
            self.status_text.set(f"Мастер «{sn}» возвращён в расчёт за «{period_name}».")
            self.show_toast(f"«{sn}» возвращён в расчёт за «{period_name}»", duration_ms=2000)

    def _populate_masters_table(self):
        prev_susp = self._suspend_dirty
        self._suspend_dirty = True
        try:
            self._populate_masters_table_inner()
        finally:
            self._suspend_dirty = prev_susp
        self._set_dirty("manual", False)

    def _populate_masters_table_inner(self):
        for w in self.masters_container.winfo_children():
            w.destroy()
        self.master_rows_ui.clear()

        period_name = self.selected_period.get()
        self._active_period = period_name
        if not self.masters or not period_name:
            return

        saved_comp = dict(self.completed_store.get(period_name) or {})
        saved_new = dict(self.new_clients_store.get(period_name) or {})
        saved_skipped_keys = {ka._norm_key(x) for x in ka.get_skipped_for_period(self.skipped_masters_store, period_name)}

        safe_period = re.sub(r"[^\w\-. ]+", "_", period_name).strip()
        if not saved_comp:
            eff_rep = get_reports_dir(self.settings)
            for candidate in (
                eff_rep / f"КПД сотрудников ({safe_period}).xlsx",
                REPORTS_DIR / f"КПД сотрудников ({safe_period}).xlsx",
                APP_DIR / f"КПД сотрудников ({safe_period}).xlsx",
            ):
                if candidate.exists():
                    ext_comp, _ = ka._extract_existing_xlsx_context(
                        str(candidate), [m["short_name"] for m in self.masters]
                    )
                    saved_comp.update(ext_comp)
                    break

        vcmd = (self.register(self._validate_int_input), "%P")

        for idx, m in enumerate(self.masters):
            sname = m["short_name"]
            xls_rec = m["periods"][period_name]["xls_records"]
            p = self._pal()
            bg = p["surface"] if idx % 2 == 0 else p["zebra"]
            row_f = tk.Frame(self.masters_container, bg=bg, pady=4)
            row_f.pack(fill="x")
            for c_idx, (_t, min_px, weight, _a) in enumerate(self.MASTER_TABLE_COLS):
                row_f.columnconfigure(c_idx, minsize=min_px, weight=weight)
            lbl_name = tk.Label(row_f, text=sname, bg=bg, fg=p["fg_strong"], font=("Segoe UI", 10, "bold"), anchor="w", padx=8)
            lbl_name.grid(row=0, column=0, sticky="ew")
            lbl_xls = tk.Label(row_f, text=str(xls_rec), bg=bg, fg=p["muted_alt"], font=("Segoe UI", 10), anchor="center")
            lbl_xls.grid(row=0, column=1, sticky="ew")

            init_comp = str(saved_comp[sname]) if sname in saved_comp else ""
            comp_var = tk.StringVar(value=init_comp)
            ent_comp = ttk.Entry(
                row_f, textvariable=comp_var, width=9, justify="center",
                validate="key", validatecommand=vcmd,
            )
            ent_comp.grid(row=0, column=2, padx=12, pady=1)

            init_new = str(saved_new.get(sname, 0))
            new_var = tk.StringVar(value=init_new)
            ent_new = ttk.Entry(
                row_f, textvariable=new_var, width=9, justify="center",
                validate="key", validatecommand=vcmd,
            )
            ent_new.grid(row=0, column=3, padx=12, pady=1)

            lbl_dopy = tk.Label(row_f, text="0 ₽", bg=bg, fg=p["fg"], font=("Segoe UI", 10), anchor="center")
            lbl_dopy.grid(row=0, column=4, sticky="ew")

            lbl_kpd = tk.Label(
                row_f, text="—", bg=bg, fg="#6B7280",
                font=("Segoe UI", 9, "bold"), anchor="center", pady=2,
            )
            lbl_kpd.grid(row=0, column=5, sticky="ew", padx=6, pady=1)

            lbl_ret = tk.Label(
                row_f, text="—", bg=bg, fg="#1F2937",
                font=("Segoe UI", 9, "bold"), anchor="center", pady=2,
            )
            lbl_ret.grid(row=0, column=6, sticky="ew", padx=6, pady=1)

            skip_var = tk.BooleanVar(value=(ka._norm_key(sname) in saved_skipped_keys))
            skip_wrap = tk.Frame(row_f, bg=bg)
            skip_wrap.grid(row=0, column=7)

            row_entry = {
                "idx": idx,
                "master": m,
                "sname": sname,
                "base_bg": bg,
                "row_frame": row_f,
                "lbl_name": lbl_name,
                "lbl_xls": lbl_xls,
                "ent_comp": ent_comp,
                "ent_new": ent_new,
                "comp_var": comp_var,
                "new_var": new_var,
                "lbl_dopy": lbl_dopy,
                "lbl_kpd": lbl_kpd,
                "lbl_ret": lbl_ret,
                "skip_var": skip_var,
            }
            skip_chk_style = "Surface.TCheckbutton" if idx % 2 == 0 else "Zebra.TCheckbutton"
            ttk.Checkbutton(
                skip_wrap,
                variable=skip_var,
                command=lambda re_item=row_entry: self._on_master_skip_toggled(re_item),
                style=skip_chk_style,
                cursor="hand2",
            ).pack()
            self.master_rows_ui.append(row_entry)

            for col_name, ent_w in (("comp", ent_comp), ("new", ent_new)):
                ent_w.bind("<FocusIn>", lambda _e, w=ent_w, r_i=idx: self._on_master_entry_focus(w, r_i))
                ent_w.bind("<Return>", lambda _e, r_i=idx, c=col_name: self._move_master_focus(r_i, c, +1, wrap_next_col=True))
                ent_w.bind("<KP_Enter>", lambda _e, r_i=idx, c=col_name: self._move_master_focus(r_i, c, +1, wrap_next_col=True))
                ent_w.bind("<Down>", lambda _e, r_i=idx, c=col_name: self._move_master_focus(r_i, c, +1, wrap_next_col=False))
                ent_w.bind("<Up>", lambda _e, r_i=idx, c=col_name: self._move_master_focus(r_i, c, -1, wrap_next_col=False))
                ent_w.bind("<Right>", lambda e, r_i=idx, c=col_name: self._move_master_horiz(e, r_i, c, +1))
                ent_w.bind("<Left>", lambda e, r_i=idx, c=col_name: self._move_master_horiz(e, r_i, c, -1))

            comp_var.trace_add("write", lambda *_a, re_item=row_entry: self._on_manual_field_changed(re_item))
            new_var.trace_add("write", lambda *_a, re_item=row_entry: self._on_manual_field_changed(re_item))

        self._refresh_previews()

    def _on_master_entry_focus(self, widget, row_idx: int):
        try:
            widget.after_idle(lambda w=widget: (w.selection_range(0, "end"), w.icursor("end")) if w.winfo_exists() else None)
            self._scroll_master_row_into_view(row_idx)
        except Exception:
            pass

    def _scroll_master_row_into_view(self, row_idx: int):
        try:
            if not self.master_rows_ui or not (0 <= row_idx < len(self.master_rows_ui)):
                return
            canvas = self.masters_scroll.canvas
            rf = self.master_rows_ui[row_idx]["row_frame"]
            canvas.update_idletasks()
            bbox = canvas.bbox("all")
            if not bbox or bbox[3] <= 0:
                return
            total_h = float(bbox[3])
            vis_h = float(canvas.winfo_height())
            if total_h <= vis_h:
                return
            y_top = float(rf.winfo_y())
            y_bot = y_top + float(rf.winfo_height())
            cur_top = canvas.yview()[0] * total_h
            cur_bot = canvas.yview()[1] * total_h
            if y_top < cur_top:
                canvas.yview_moveto(max(0.0, y_top / total_h))
            elif y_bot > cur_bot:
                canvas.yview_moveto(min(1.0, max(0.0, (y_bot - vis_h) / total_h)))
        except Exception:
            pass

    def _move_master_focus(self, row_idx: int, col_name: str, delta: int, wrap_next_col: bool = False):
        n = len(self.master_rows_ui)
        if n == 0:
            return "break"
        step = 1 if delta >= 0 else -1
        target_col = col_name
        target_row = row_idx + step
        while 0 <= target_row < n:
            sv = self.master_rows_ui[target_row].get("skip_var")
            if sv is None or not sv.get():
                key = "ent_comp" if target_col == "comp" else "ent_new"
                self.master_rows_ui[target_row][key].focus_set()
                return "break"
            target_row += step
        if step > 0 and wrap_next_col and col_name == "comp":
            for i in range(n):
                sv = self.master_rows_ui[i].get("skip_var")
                if sv is None or not sv.get():
                    self.master_rows_ui[i]["ent_new"].focus_set()
                    return "break"
        return "break"

    def _move_master_horiz(self, event, row_idx: int, col_name: str, direction: int):
        w = event.widget
        pos = w.index("insert")
        length = len(w.get())
        if direction > 0 and col_name == "comp" and pos >= length:
            self.master_rows_ui[row_idx]["ent_new"].focus_set()
            return "break"
        if direction < 0 and col_name == "new" and pos <= 0:
            self.master_rows_ui[row_idx]["ent_comp"].focus_set()
            return "break"
        return None

    def _on_manual_field_changed(self, row_entry: dict):
        self._mark_dirty("manual")
        self._update_single_preview(row_entry, announce_warning=True)
        self._refresh_kpi_cards()

    def _update_single_preview(self, row_entry: dict, announce_warning: bool = False):
        period_name = self.selected_period.get()
        if not period_name:
            return
        p = self._pal()
        is_skipped = bool(row_entry.get("skip_var") is not None and row_entry["skip_var"].get())
        if is_skipped:
            row_entry["ent_comp"].configure(state="disabled")
            row_entry["ent_new"].configure(state="disabled")
            if row_entry.get("lbl_name") is not None:
                row_entry["lbl_name"].configure(text=f"{row_entry['sname']} (отпуск)", fg=p["muted_alt"])
            row_entry["lbl_dopy"].config(text="—", fg=p["muted_alt"])
            row_entry["lbl_kpd"].config(text="отпуск", bg=p["section_bg"], fg=p["muted_alt"])
            row_entry["lbl_ret"].config(text="—", bg=row_entry["base_bg"], fg=p["muted_alt"])
            return
        row_entry["ent_comp"].configure(state="normal")
        row_entry["ent_new"].configure(state="normal")
        if row_entry.get("lbl_name") is not None:
            row_entry["lbl_name"].configure(text=row_entry["sname"], fg=p["fg_strong"])
        row_entry["lbl_dopy"].config(fg=p["fg"])
        prev = compute_preview_row(
            master_obj=row_entry["master"],
            period_name=period_name,
            completed_val_str=row_entry["comp_var"].get().strip(),
            new_clients_val_str=row_entry["new_var"].get().strip(),
            prices=self.prices,
            retention_map=self.retention_map,
            kpd_threshold=self.settings.get("kpd_min_threshold", ka.KPD_MIN_THRESHOLD),
            kpd_good_threshold=self.settings.get("kpd_good_threshold", ka.KPD_GOOD_THRESHOLD),
            retention_threshold_pct=self.settings.get("retention_min_threshold_pct", ka.RETENTION_MIN_THRESHOLD_PCT),
            retention_good_threshold_pct=self.settings.get("retention_good_threshold_pct", ka.RETENTION_GOOD_THRESHOLD_PCT),
            prev_metrics=self.prev_metrics,
            services=self.services,
        )
        row_entry["lbl_dopy"].config(text=prev["dopy_text"])

        c_raw = row_entry["comp_var"].get().strip()
        n_raw = row_entry["new_var"].get().strip()
        row_warns = []
        if c_raw.isdigit():
            row_warns = ka.validate_manual_inputs(
                [row_entry["master"]],
                period_name,
                {row_entry["sname"]: int(c_raw)},
                {row_entry["sname"]: int(n_raw) if n_raw.isdigit() else 0},
                services=self.services,
                prices=self.prices,
            )

        p = self._pal()
        lbl_kpd = row_entry["lbl_kpd"]
        if row_warns:
            disp_kpd = f"⚠ {prev['kpd_text']}" if prev["kpd_text"] != "—" else "⚠ проверьте"
            lbl_kpd.config(text=disp_kpd, bg=p["typo_bg"], fg=p["typo_fg"])
            if announce_warning:
                self.status_text.set("⚠ " + row_warns[0]["message"])
        elif prev["kpd_state"] == "bad":
            lbl_kpd.config(text=prev["kpd_text"], bg=p["bad_bg"], fg=p["bad_fg"])
        elif prev["kpd_state"] == "good":
            lbl_kpd.config(text=prev["kpd_text"], bg=p["good_bg"], fg=p["good_fg"])
        elif prev["kpd_state"] == "ok":
            lbl_kpd.config(text=prev["kpd_text"], bg=p["ok_bg"], fg=p["ok_fg"])
        else:
            lbl_kpd.config(text="—", bg=row_entry["base_bg"], fg=p["muted_alt"])

        lbl_ret = row_entry["lbl_ret"]
        if prev["ret_state"] == "bad":
            lbl_ret.config(text=prev["ret_text"], bg=p["bad_bg"], fg=p["bad_fg"])
        elif prev["ret_state"] == "good":
            lbl_ret.config(text=prev["ret_text"], bg=p["good_bg"], fg=p["good_fg"])
        elif prev["ret_state"] == "ok":
            lbl_ret.config(text=prev["ret_text"], bg=p["ret_ok_bg"], fg=p["ret_ok_fg"])
        else:
            lbl_ret.config(text="—", bg=row_entry["base_bg"], fg=p["muted_alt"])

    def _open_master_cards_dialog(self, parent_override=None):
        period_name = self.selected_period.get()
        if not self.masters or not period_name:
            messagebox.showwarning("Нет данных", "Сначала выберите файл «Динамика по сотрудникам (.xls)».", parent=parent_override or self)
            return

        act_m, act_ret, act_rmap, _ = self._get_active_masters_and_retention(period_name)
        if not act_m:
            messagebox.showwarning("Все в отпуске", "Все мастера отмечены галочкой «Отпуск» за этот месяц.", parent=parent_override or self)
            return
        completed_records, new_clients_map, _ = self._collect_manual_inputs(require_completed=False)
        bonuses_map = ka.calculate_master_bonuses(
            masters=act_m,
            period_name=period_name,
            completed_records=completed_records,
            prices=self.prices,
            retention_data=act_ret,
            new_clients_map=new_clients_map,
            settings=self.settings,
            services=self.services,
        )

        cards = []
        for m in act_m:
            sn = m["short_name"]
            comp = int(completed_records.get(sn, 0) or 0)
            new_cl = int(new_clients_map.get(sn, 0) or 0)
            ret_pct = self.retention_map.get(ka._norm_key(sn))
            card = ka.build_master_personal_card(
                master_obj=m,
                period_name=period_name,
                completed_rec=comp,
                new_clients_cnt=new_cl,
                prices=self.prices,
                retention_pct=ret_pct,
                settings=self.settings,
                services=self.services,
                prev_metrics=self.prev_metrics,
                prev_period_name=self.prev_period_name,
                history_store=self.history_store,
                bonus_info=bonuses_map.get(sn),
            )
            cards.append(card)

        mc_dlg = MasterCardsDialog(self, period_name=period_name, cards=cards)
        if parent_override is not None:
            mc_dlg.wait_window()

    def _open_chat_summary_dialog(self):
        period_name = self.selected_period.get()
        if not self.masters or not period_name:
            messagebox.showwarning("Нет данных", "Сначала выберите файл «Динамика по сотрудникам (.xls)».")
            return

        act_m, act_ret, _, _ = self._get_active_masters_and_retention(period_name)
        if not act_m:
            messagebox.showwarning("Все в отпуске", "Все мастера отмечены галочкой «Отпуск» за этот месяц.")
            return
        completed_records, new_clients_map, _ = self._collect_manual_inputs(require_completed=False)
        summary = ka.build_chat_summary(
            masters=act_m,
            period_name=period_name,
            completed_records=completed_records,
            prices=self.prices,
            retention_data=act_ret,
            new_clients_map=new_clients_map,
            settings=self.settings,
            prev_metrics=self.prev_metrics,
            prev_period_name=self.prev_period_name,
            services=self.services,
            history_store=self.history_store,
        )

        p = self._pal()
        dlg = tk.Toplevel(self)
        apply_window_icon(dlg)
        dlg.title(f"Итоги для чата — {period_name}")
        dlg.geometry("640x540")
        dlg.minsize(540, 420)
        dlg.transient(self)
        dlg.grab_set()
        dlg.configure(bg=p["bg"])

        ttk.Label(
            dlg,
            text="Готовая сводка для Telegram / WhatsApp (текст можно отредактировать перед копированием):",
            style="Muted.TLabel",
        ).pack(anchor="w", padx=14, pady=(10, 6))

        last_bar, _ = self._build_tg_last_send_bar(dlg, kind="Итоги для чата", period=period_name)
        last_bar.pack(side="bottom", fill="x")

        bot_wrap = ttk.Frame(dlg, padding=(14, 8, 14, 10))
        bot_wrap.pack(side="bottom", fill="x")

        box = ttk.Frame(dlg, padding=(14, 0, 14, 0))
        box.pack(side="top", fill="both", expand=True)

        txt = tk.Text(box, wrap="word", font=("Segoe UI", 10), bg=p["surface"], fg=p["fg"], insertbackground=p["fg"], relief="solid", bd=1, padx=12, pady=10)
        vsb = ttk.Scrollbar(box, orient="vertical", command=txt.yview)
        txt.configure(yscrollcommand=vsb.set)
        txt.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        txt.insert("1.0", summary)

        def _copy():
            content = txt.get("1.0", "end").strip()
            self.clipboard_clear()
            self.clipboard_append(content)
            self.update()
            self.status_text.set("Сводка скопирована в буфер обмена — можно вставлять в чат (Ctrl+V).")
            self.show_toast("Текст сводки скопирован в буфер обмена")

        chat_creds = self._get_telegram_creds(silent=True)
        chat_rec_vars = None
        if chat_creds:
            r_row, chat_rec_vars = self._build_tg_recipients_row(bot_wrap, chat_creds, default_work=True, compact=False)
            r_row.pack(side="top", fill="x", pady=(0, 8))

        def _send_tg():
            content = txt.get("1.0", "end").strip()
            self._send_text_quick_to_telegram(content, parent_dlg=dlg, rec_vars=chat_rec_vars)

        btn_f = ttk.Frame(bot_wrap)
        btn_f.pack(side="top", fill="x")
        self._make_tg_button(btn_f, "В Telegram", _send_tg).pack(side="left")
        ttk.Button(btn_f, text="Закрыть", command=dlg.destroy).pack(side="right")
        ttk.Button(btn_f, text="Скопировать в буфер обмена", style="Accent.TButton", command=_copy).pack(side="right", padx=(0, 8))

    def _refresh_file_freshness_badges(self):
        p = self._pal()
        style_by_st = {
            "fresh": (p["fresh_bg"], p["fresh_fg"]),
            "recent": (p["recent_bg"], p["recent_fg"]),
            "stale": (p["stale_bg"], p["stale_fg"]),
        }
        dyn_txt, dyn_st = format_file_freshness(self.dyn_filepath.get())
        for attr in ("lbl_dyn_fresh", "lbl_mot_dyn_fresh"):
            lbl = getattr(self, attr, None)
            if lbl is None:
                continue
            if dyn_st == "empty":
                lbl.pack_forget()
            else:
                bg, fg = style_by_st[dyn_st]
                lbl.config(text=dyn_txt, bg=bg, fg=fg)
                lbl.pack(side="right", padx=(6, 0))

        ret_txt, ret_st = format_file_freshness(self.ret_filepath.get())
        lbl_r = getattr(self, "lbl_ret_fresh", None)
        if lbl_r is not None:
            if ret_st == "empty":
                lbl_r.pack_forget()
            else:
                bg, fg = style_by_st[ret_st]
                lbl_r.config(text=ret_txt, bg=bg, fg=fg)
                lbl_r.pack(side="right", padx=(6, 0))

    def _refresh_kpi_cards(self):
        if not getattr(self, "kpi_card_widgets", None):
            return
        p = self._pal()
        period_name = self.selected_period.get()

        def _fmt_r(v):
            return f"{float(v):,.0f} ₽".replace(",", " ")

        def _set_card(key, val_s, sub_s, accent_col, val_col=None):
            for cw in self.kpi_card_widgets:
                if cw["key"] == key:
                    cw["card"].configure(bg=p["card_bg"], highlightbackground=p["card_border"])
                    cw["inner"].configure(bg=p["card_bg"])
                    cw["bar"].configure(bg=accent_col)
                    cw["lbl_title"].configure(bg=p["card_bg"], fg=p["card_title"])
                    cw["lbl_val"].configure(text=val_s, bg=p["card_bg"], fg=val_col or p["card_val"])
                    cw["lbl_sub"].configure(text=sub_s, bg=p["card_bg"], fg=p["card_sub"])
                    break

        if not self.masters or not period_name:
            _set_card("kpd", "—", "Загрузите выгрузку .xls", p["sidebar_accent"])
            _set_card("dopy", "0 ₽", "0 шт.", "#2563EB")
            _set_card("goods", "0 ₽", "0 шт.", "#D97706")
            _set_card("alert", "—", "Нет данных", p["muted"])
            return

        act_masters, _act_ret, act_rmap, skipped_names = self._get_active_masters_and_retention(period_name)
        skip_sfx = f" • отп.: {len(skipped_names)}" if skipped_names else ""
        if not act_masters:
            _set_card("kpd", "—", f"Все в отпуске ({len(skipped_names)})", p["muted"])
            _set_card("dopy", "0 ₽", "0 шт.", "#2563EB")
            _set_card("goods", "0 ₽", "0 шт.", "#D97706")
            _set_card("alert", "Все пропущены", "Снимите галочку «Отпуск»", p["muted"])
            return

        comp_map, new_map, _ = self._collect_manual_inputs(require_completed=False)
        k_min = float(self.settings.get("kpd_min_threshold", ka.KPD_MIN_THRESHOLD))
        k_good = float(self.settings.get("kpd_good_threshold", ka.KPD_GOOD_THRESHOLD))
        r_min = float(self.settings.get("retention_min_threshold_pct", ka.RETENTION_MIN_THRESHOLD_PCT)) / 100.0

        kpd_vals = []
        tot_dopy_sum, tot_dopy_cnt, tot_main_cplx = 0.0, 0, 0
        tot_goods_sum, tot_goods_qty, tot_new = 0.0, 0, 0
        attention_masters = set()
        best_kpd_master, best_kpd_val = None, -1.0

        for m in act_masters:
            sn = m["short_name"]
            pdata = (m.get("periods") or {}).get(period_name) or {}
            comp = int(comp_map.get(sn, 0) or 0)
            new_cl = int(new_map.get(sn, 0) or 0)
            met = ka._calc_master_metrics(m, period_name, comp, prices=self.prices, new_clients_cnt=new_cl, services=self.services)

            tot_dopy_sum += float(met["dopy_sum"])
            tot_dopy_cnt += float(met["total_dopy"])
            tot_goods_sum += float(met["goods_sum"])
            tot_goods_qty += int(pdata.get("goods_qty") or 0)
            tot_new += new_cl

            if comp > 0:
                kv = float(met["kpd"])
                kpd_vals.append(kv)
                if kv > best_kpd_val:
                    best_kpd_val = kv
                    best_kpd_master = sn
                if kv < k_min:
                    attention_masters.add(sn)
            rp = act_rmap.get(ka._norm_key(sn))
            if rp is not None and rp < r_min:
                attention_masters.add(sn)

            for svc in self.services:
                if svc.get("category") in ("main", "complex"):
                    tot_main_cplx += ka._lookup_service_count(pdata.get("services") or {}, svc["name"])

        if kpd_vals:
            avg_k = sum(kpd_vals) / len(kpd_vals)
            k_acc = "#16A34A" if avg_k >= k_good else ("#DC2626" if avg_k < k_min else "#2563EB")
            k_sub = f"Лидер: {best_kpd_master} ({best_kpd_val:.2f}) • {len(kpd_vals)}/{len(act_masters)}{skip_sfx}"
            _set_card("kpd", f"{avg_k:.2f}", k_sub, k_acc, val_col=k_acc)
        else:
            _set_card("kpd", "—", f"Введите завершённые ({len(act_masters)} маст.{skip_sfx})", p["sidebar_accent"])

        dopy_cnt_disp = int(tot_dopy_cnt) if float(tot_dopy_cnt).is_integer() else round(tot_dopy_cnt, 1)
        pct_d = (tot_dopy_cnt / tot_main_cplx * 100.0) if tot_main_cplx > 0 else 0.0
        _set_card("dopy", _fmt_r(tot_dopy_sum), f"{dopy_cnt_disp} шт. • {pct_d:.1f}% от осн.", "#2563EB")

        b_cfg = self.settings.get("bonuses") or {}
        tg_goal = float(b_cfg.get("team_goods_goal") or 0)
        if tg_goal > 0:
            g_pct = tot_goods_sum / tg_goal * 100.0
            g_sub = f"{tot_goods_qty} шт. • план салона {g_pct:.0f}%"
            g_acc = "#16A34A" if tot_goods_sum >= tg_goal else "#D97706"
        else:
            g_sub = f"{tot_goods_qty} шт. • новых кл.: {tot_new}"
            g_acc = "#D97706"
        _set_card("goods", _fmt_r(tot_goods_sum), g_sub, g_acc)

        if not kpd_vals and not act_rmap:
            _set_card("alert", f"{len(act_masters)} маст.", f"Новых клиентов: {tot_new}{skip_sfx}", p["sidebar_accent"])
        elif attention_masters:
            att_n = len(attention_masters)
            att_list = ", ".join(sorted(attention_masters)[:2]) + ("…" if att_n > 2 else "")
            _set_card("alert", f"⚠ {att_n} в зоне риска", att_list, "#DC2626", val_col="#DC2626")
        else:
            _set_card("alert", "Все в норме ✓", f"Новых клиентов: {tot_new}", "#16A34A", val_col="#16A34A")

    def _refresh_previews(self):
        for row_entry in self.master_rows_ui:
            self._update_single_preview(row_entry)
        self._refresh_team_plan_bar()
        self._refresh_kpi_cards()
        self.after_idle(self._sync_masters_columns)

    def _refresh_team_plan_bar(self):
        if not hasattr(self, "lbl_team_plan"):
            return
        b_cfg = self.settings.get("bonuses") or {}
        tg_goal = float(b_cfg.get("team_goods_goal") or 0)
        tg_bonus = float(b_cfg.get("team_goods_bonus") or 0)
        td_goal = float(b_cfg.get("team_dopy_goal") or 0)
        td_bonus = float(b_cfg.get("team_dopy_bonus") or 0)
        period_name = self.selected_period.get()
        if not self.masters or not period_name or (tg_goal <= 0 and td_goal <= 0):
            self.lbl_team_plan.pack_forget()
            return
        act_m, _, _, _ = self._get_active_masters_and_retention(period_name)
        tot_g = sum(float(m["periods"][period_name].get("goods_sum") or 0) for m in act_m)
        tot_d = sum(float(ka._calc_master_metrics(m, period_name, 0, prices=self.prices, services=self.services)["dopy_sum"]) for m in act_m)
        parts = []
        if tg_goal > 0:
            st_g = "✅ выполнен!" if tot_g >= tg_goal else f"{tot_g / tg_goal * 100.0:.0f}%"
            parts.append(f"План салона (товары): {tot_g:,.0f} / {tg_goal:,.0f} ₽ ({st_g}, +{tg_bonus:,.0f} ₽)".replace(",", " "))
        if td_goal > 0:
            st_d = "✅ выполнен!" if tot_d >= td_goal else f"{tot_d / td_goal * 100.0:.0f}%"
            parts.append(f"План салона (допы): {tot_d:,.0f} / {td_goal:,.0f} ₽ ({st_d}, +{td_bonus:,.0f} ₽)".replace(",", " "))
        self.lbl_team_plan.config(text="  |  ".join(parts))
        self.lbl_team_plan.pack(fill="x", pady=(0, 4))

    def _open_month_pace_dialog(self):
        period_name = self.selected_period.get()
        if not self.masters or not period_name:
            messagebox.showwarning("Нет данных", "Сначала выберите файл «Динамика по сотрудникам (.xls)».")
            return
        act_m, _, _, _ = self._get_active_masters_and_retention(period_name)
        if not act_m:
            messagebox.showwarning("Все в отпуске", "Все мастера отмечены галочкой «Отпуск» за этот месяц.")
            return
        comp, _new_cl, _ = self._collect_manual_inputs(require_completed=False)
        pace = ka.compute_month_pace_forecast(
            masters=act_m, period_name=period_name, completed_records=comp,
            prices=self.prices, settings=self.settings, services=self.services,
        )
        p = self._pal()
        dlg = tk.Toplevel(self)
        apply_window_icon(dlg)
        dlg.title(f"Темп месяца — {period_name}")
        dlg.geometry("680x500")
        dlg.minsize(560, 400)
        dlg.transient(self)
        dlg.grab_set()
        dlg.configure(bg=p["bg"])

        last_bar, _ = self._build_tg_last_send_bar(dlg, kind="Темп месяца", period=period_name)
        last_bar.pack(side="bottom", fill="x")

        bot_wrap = ttk.Frame(dlg, padding=(14, 8, 14, 10))
        bot_wrap.pack(side="bottom", fill="x")

        box = ttk.Frame(dlg, padding=(14, 10, 14, 0))
        box.pack(side="top", fill="both", expand=True)
        txt = tk.Text(box, wrap="word", font=("Segoe UI", 10), bg=p["surface"], fg=p["fg"], insertbackground=p["fg"], relief="solid", bd=1, padx=12, pady=10)
        vsb = ttk.Scrollbar(box, orient="vertical", command=txt.yview)
        txt.configure(yscrollcommand=vsb.set)
        txt.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        txt.insert("1.0", pace["summary_text"])

        def _copy():
            self.clipboard_clear()
            self.clipboard_append(txt.get("1.0", "end").strip())
            self.update()
            self.show_toast("Прогноз темпа месяца скопирован в буфер обмена")

        pace_creds = self._get_telegram_creds(silent=True)
        pace_rec_vars = None
        if pace_creds:
            pr_row, pace_rec_vars = self._build_tg_recipients_row(bot_wrap, pace_creds, default_work=True, compact=False)
            pr_row.pack(side="top", fill="x", pady=(0, 8))

        def _send_tg_pace():
            content = txt.get("1.0", "end").strip()
            self._send_text_quick_to_telegram(content, parent_dlg=dlg, rec_vars=pace_rec_vars, log_kind="Темп месяца")

        btn_f = ttk.Frame(bot_wrap)
        btn_f.pack(side="top", fill="x")
        self._make_tg_button(btn_f, "В Telegram", _send_tg_pace).pack(side="left")
        ttk.Button(btn_f, text="Закрыть", command=dlg.destroy).pack(side="right")
        ttk.Button(btn_f, text="Скопировать для чата", style="Accent.TButton", command=_copy).pack(side="right", padx=(0, 8))

    def _open_network_summary_dialog(self):
        period_name = self.selected_period.get() or None
        net = ka.build_network_summary(APP_DIR, period_name=period_name)
        dlg = tk.Toplevel(self)
        apply_window_icon(dlg)
        dlg.title("Сводка по сети филиалов")
        dlg.geometry("760x420")
        dlg.transient(self)
        dlg.grab_set()
        dlg.configure(bg="#F5F7FA")
        btn_f = ttk.Frame(dlg, padding=(12, 8))
        btn_f.pack(side="bottom", fill="x")
        cols = ("branch", "period", "masters", "kpd", "dopy", "goods", "leader")
        tree = ttk.Treeview(dlg, columns=cols, show="headings", height=10)
        for cid, htxt, w_px, anc in (
            ("branch", "Филиал", 175, "w"), ("period", "Период", 130, "center"),
            ("masters", "Мастеров", 75, "center"), ("kpd", "Ср. КПД", 80, "center"),
            ("dopy", "Сумма допов", 115, "e"), ("goods", "Товары", 115, "e"),
            ("leader", "Лидер КПД", 130, "center"),
        ):
            tree.heading(cid, text=htxt)
            tree.column(cid, width=w_px, anchor=anc)
        tree.pack(fill="both", expand=True, padx=12, pady=(12, 0))
        def _fmt_r(v):
            return f"{float(v):,.0f} ₽".replace(",", " ")
        for b in net["branches"]:
            tree.insert("", "end", values=(
                b["salon_name"], b["period"], str(b["masters_count"]),
                f"{b['avg_kpd']:.2f}" if b["avg_kpd"] > 0 else "—",
                _fmt_r(b["total_dopy_sum"]), _fmt_r(b["total_goods_sum"]),
                f"{b['best_master']} ({b['best_kpd']:.2f})" if b["best_kpd"] > 0 else "—",
            ))
        def _export_net():
            eff_rep = get_reports_dir(self.settings)
            out_p = filedialog.asksaveasfilename(
                parent=dlg, title="Сохранить отчёт по сети филиалов",
                initialdir=str(eff_rep), initialfile="Сеть салонов — КПД.xlsx",
                defaultextension=".xlsx", filetypes=[("Книга Excel (*.xlsx)", "*.xlsx")],
            )
            if not out_p:
                return
            ka.build_network_workbook(APP_DIR, output_path=out_p, period_name=period_name)
            messagebox.showinfo("Готово", "Сводный отчёт по сети сохранён:\n" + out_p, parent=dlg)
            if self.open_after_save.get():
                open_file_in_os(out_p)
        ttk.Button(btn_f, text="Закрыть", command=dlg.destroy).pack(side="right")
        ttk.Button(btn_f, text="Выгрузить сеть в Excel", style="Accent.TButton", command=_export_net).pack(side="right", padx=(0, 8))

    def _export_summary_png(self):
        period_name = self.selected_period.get()
        if not self.masters or not period_name:
            messagebox.showwarning("Нет данных", "Сначала выберите файл «Динамика по сотрудникам (.xls)».")
            return
        comp, new_cl, _ = self._collect_manual_inputs(require_completed=False)
        eff_rep = get_reports_dir(self.settings)
        safe_p = re.sub(r"[^\w\-. ]+", "_", period_name).strip()
        out_png = filedialog.asksaveasfilename(
            title="Сохранить PNG-карточку итогов месяца",
            initialdir=str(eff_rep),
            initialfile=f"Итоги ({safe_p}).png",
            defaultextension=".png",
            filetypes=[("PNG изображение (*.png)", "*.png")],
        )
        if not out_png:
            return
        try:
            act_m, act_ret, _, _ = self._get_active_masters_and_retention(period_name)
            ka.render_summary_card_png(
                output_path=out_png, period_name=period_name, masters=act_m,
                completed_records=comp, prices=self.prices, retention_data=act_ret,
                new_clients_map=new_cl, settings=self.settings, services=self.services,
                history_store=self.history_store,
            )
        except Exception as e:
            messagebox.showerror("Ошибка PNG", f"Не удалось создать картинку:\n{e}")
            return
        self.status_text.set(f"PNG-карточка сохранена: {Path(out_png).name}")
        messagebox.showinfo("Карточка готова", "PNG-карточка сохранена:\n" + out_png)
        if self.open_after_save.get():
            open_file_in_os(out_png)

    def _get_telegram_creds(self, parent_dlg=None, silent: bool = False):
        tg = dict(ka.DEFAULT_TELEGRAM)
        tg.update(self.settings.get("telegram") or {})
        tok = self._get_effective_tg_token()
        cid = (self.tg_chat_id_var.get().strip() or tg.get("chat_id") or "").strip()
        tid = (self.tg_thread_id_var.get().strip() or tg.get("thread_id") or "").strip()
        managers = ka.get_contacts_by_role(self.telegram_contacts, "manager")
        admins = ka.get_contacts_by_role(self.telegram_contacts, "admin")
        has_any_dest = bool(cid or managers or admins)
        if not tok or not has_any_dest:
            if not silent and messagebox.askyesno(
                "Telegram-бот не настроен",
                "Не указан токен бота или ни одного получателя (Рабочий чат, Руководители, Админы).\n\n"
                "Открыть вкладку «Настройки → Telegram-бот», чтобы подключить бота?",
                parent=parent_dlg or self,
            ):
                if parent_dlg is not None:
                    try:
                        parent_dlg.destroy()
                    except Exception:
                        pass
                self.notebook.select(self.TAB_SETTINGS)
                try:
                    self.settings_nb.select(2)
                except Exception:
                    pass
            return None
        return {
            "bot_token": tok,
            "chat_id": cid,
            "thread_id": tid,
            "managers": managers,
            "admins": admins,
            "send_png": bool(tg.get("send_png", True)),
            "send_xlsx": bool(tg.get("send_xlsx", False)),
            "send_xlsx_to_managers": bool(tg.get("send_xlsx_to_managers", True)),
        }

    def _send_text_quick_to_telegram(self, text: str, parent_dlg=None, rec_vars: dict = None, log_kind: str = "Итоги для чата"):
        creds = self._get_telegram_creds(parent_dlg=parent_dlg)
        if not creds:
            return
        if not text:
            messagebox.showwarning("Пустой текст", "Нечего отправлять.", parent=parent_dlg or self)
            return
        if rec_vars is not None:
            targets = self._resolve_selected_tg_targets(creds, rec_vars, parent_dlg=parent_dlg)
        else:
            targets = ka.get_telegram_targets(
                self.settings,
                include_work=bool(creds["chat_id"]),
                include_manager=not bool(creds["chat_id"]) and bool(creds["managers"]),
                include_admins=not bool(creds["chat_id"]) and not bool(creds["managers"]) and bool(creds["admins"]),
                overrides=creds,
                contacts=self.telegram_contacts,
            )
        if not targets:
            return
        try:
            self.config(cursor="wait")
            self.update_idletasks()
            res = ka.tg_broadcast_payload(creds["bot_token"], targets, text=text)
        finally:
            self.config(cursor="")
        self._show_tg_broadcast_result(res, parent_dlg=parent_dlg, close_on_success=False, log_kind=log_kind, log_period=self.selected_period.get())

    def _send_full_excel_to_managers(self, xlsx_path: str, period_name: str, parent_dlg=None):
        """Отправляет готовый полный Excel-файл (.xlsx) всем контактам с ролью «Руководитель»."""
        creds = self._get_telegram_creds(parent_dlg=parent_dlg)
        if not creds:
            return
        targets = ka.get_telegram_targets(
            self.settings,
            include_work=False,
            include_manager=True,
            include_admins=False,
            overrides=creds,
            contacts=self.telegram_contacts,
        )
        if not targets:
            if messagebox.askyesno(
                "Нет руководителей в справочнике",
                "В справочнике Telegram пока нет получателей с ролью «Руководитель».\n\n"
                "Открыть «Настройки → Telegram-бот», чтобы добавить руководителей?",
                parent=parent_dlg or self,
            ):
                if parent_dlg is not None:
                    try:
                        parent_dlg.destroy()
                    except Exception:
                        pass
                self.notebook.select(self.TAB_SETTINGS)
                try:
                    self.settings_nb.select(2)
                except Exception:
                    pass
            return

        salon = str(self.settings.get("salon_name") or "").strip()
        salon_sfx = f" ({salon})" if salon else ""
        cap = f"📑 Полный отчёт КПД сотрудников{salon_sfx} — {period_name}"
        try:
            self.config(cursor="wait")
            if parent_dlg is not None:
                parent_dlg.config(cursor="wait")
                parent_dlg.update_idletasks()
            else:
                self.update_idletasks()
            res = ka.tg_broadcast_payload(
                bot_token=creds["bot_token"],
                targets=targets,
                xlsx_path=xlsx_path,
                xlsx_caption=cap,
            )
        finally:
            self.config(cursor="")
            if parent_dlg is not None:
                try:
                    parent_dlg.config(cursor="")
                except Exception:
                    pass
        self._show_tg_broadcast_result(res, parent_dlg=parent_dlg, close_on_success=False, log_kind="Excel руководителям", log_period=period_name)

    def _open_telegram_send_dialog(self, preset_mode: str = None, parent_override=None):
        period_name = self.selected_period.get()
        if not self.masters or not period_name:
            messagebox.showwarning("Нет данных", "Сначала выберите файл «Динамика по сотрудникам (.xls)».", parent=parent_override or self)
            return
        creds = self._get_telegram_creds(parent_dlg=parent_override)
        if not creds:
            return

        act_m, act_ret, _, _ = self._get_active_masters_and_retention(period_name)
        if not act_m:
            messagebox.showwarning("Все в отпуске", "Все мастера отмечены галочкой «Отпуск» за этот месяц.", parent=parent_override or self)
            return
        comp, new_cl, _ = self._collect_manual_inputs(require_completed=False)
        summary_text = ka.build_chat_summary(
            masters=act_m, period_name=period_name, completed_records=comp,
            prices=self.prices, retention_data=act_ret, new_clients_map=new_cl,
            settings=self.settings, prev_metrics=self.prev_metrics, prev_period_name=self.prev_period_name,
            services=self.services, history_store=self.history_store,
        )
        pace_text = ka.compute_month_pace_forecast(
            masters=act_m, period_name=period_name, completed_records=comp,
            prices=self.prices, settings=self.settings, services=self.services,
        )["summary_text"]

        eff_rep = get_reports_dir(self.settings)
        safe_p = re.sub(r"[^\w\-. ]+", "_", period_name).strip()
        existing_xlsx = eff_rep / f"КПД сотрудников ({safe_p}).xlsx"
        has_mgrs = bool(creds["managers"])

        owner_w = parent_override or self
        dlg = tk.Toplevel(owner_w)
        apply_window_icon(dlg)
        dlg.title(f"Отправка в Telegram — {period_name}")
        dlg.geometry("660x610")
        dlg.minsize(540, 480)
        dlg.transient(owner_w)
        dlg.grab_set()
        dlg.configure(bg=self._pal()["bg"])

        only_work = (preset_mode == "work_chat")
        mode_var = tk.StringVar(value="summary")
        send_txt_var = tk.BooleanVar(value=True)
        send_png_var = tk.BooleanVar(value=True if only_work else creds["send_png"])
        send_xlsx_mgr_var = tk.BooleanVar(value=False if only_work else bool(creds["send_xlsx_to_managers"] and has_mgrs))
        send_xlsx_all_var = tk.BooleanVar(value=False if only_work else bool(creds["send_xlsx"]))

        top_opt = ttk.Frame(dlg, padding=(14, 10, 14, 6))
        top_opt.pack(side="top", fill="x")
        rec_row, rec_vars = self._build_tg_recipients_row(
            top_opt,
            creds=creds,
            default_work=bool(creds["chat_id"]),
            default_manager=False if only_work else has_mgrs,
            default_admins=False,
        )
        rec_row.pack(fill="x", pady=(0, 4))

        mode_row = ttk.Frame(top_opt)
        mode_row.pack(fill="x", pady=(4, 4))
        ttk.Label(mode_row, text="Текст:").pack(side="left", padx=(0, 8))
        ttk.Radiobutton(mode_row, text="Итоги месяца", variable=mode_var, value="summary").pack(side="left", padx=(0, 12))
        ttk.Radiobutton(mode_row, text="Темп месяца (прогноз)", variable=mode_var, value="pace").pack(side="left")

        chk_row = ttk.Frame(top_opt)
        chk_row.pack(fill="x", pady=(2, 2))
        ttk.Checkbutton(chk_row, text="Текст", variable=send_txt_var).pack(side="left", padx=(0, 12))
        ttk.Checkbutton(chk_row, text="PNG-карточка", variable=send_png_var).pack(side="left", padx=(0, 12))

        xlsx_row = ttk.Frame(top_opt)
        xlsx_row.pack(fill="x", pady=(2, 0))
        xlsx_state_hint = "(готовый файл)" if existing_xlsx.exists() else "(соберётся автоматически)"
        cb_xm = ttk.Checkbutton(
            xlsx_row,
            text=f"Полный Excel (.xlsx) руководителям {xlsx_state_hint}",
            variable=send_xlsx_mgr_var,
        )
        cb_xm.pack(side="left", padx=(0, 12))
        if not has_mgrs:
            cb_xm.configure(state="disabled")
        ttk.Checkbutton(xlsx_row, text="Excel также в чат / админам", variable=send_xlsx_all_var).pack(side="left")

        last_bar, _last_lbl = self._build_tg_last_send_bar(dlg, kind="Итоги месяца", period=period_name)
        last_bar.pack(side="bottom", fill="x")

        btn_f = ttk.Frame(dlg, padding=(14, 8, 14, 10))
        btn_f.pack(side="bottom", fill="x")

        box = ttk.Frame(dlg, padding=(14, 0, 14, 0))
        box.pack(side="top", fill="both", expand=True)
        txt = tk.Text(box, wrap="word", font=("Segoe UI", 10), bg=self._pal()["surface"], fg=self._pal()["fg"], relief="solid", bd=1, padx=12, pady=10)
        vsb = ttk.Scrollbar(box, orient="vertical", command=txt.yview)
        txt.configure(yscrollcommand=vsb.set)
        txt.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        txt.insert("1.0", summary_text)

        def _on_mode_change(*_a):
            txt.delete("1.0", "end")
            txt.insert("1.0", summary_text if mode_var.get() == "summary" else pace_text)

        mode_var.trace_add("write", _on_mode_change)

        def _do_send():
            targets = self._resolve_selected_tg_targets(creds, rec_vars, parent_dlg=dlg)
            if not targets:
                return
            need_xlsx = bool(send_xlsx_mgr_var.get() or send_xlsx_all_var.get())
            if not (send_txt_var.get() or send_png_var.get() or need_xlsx):
                messagebox.showwarning("Ничего не выбрано", "Отметьте хотя бы один пункт (текст, PNG или Excel).", parent=dlg)
                return

            warn_on = bool((self.settings.get("security") or {}).get("warn_excel_in_work_chat", True))
            if warn_on and send_xlsx_all_var.get() and rec_vars["work"].get():
                bon_on = bool((self.settings.get("bonuses") or {}).get("enabled", False))
                prem_hint = " (включая лист «Премии» и расчёт бонусов всех мастеров)" if bon_on else " (с подробными цифрами по всем мастерам)"
                if not messagebox.askyesno(
                    "⚠ Внимание — полный Excel в общий чат!",
                    f"Вы собираетесь отправить полный Excel-отчёт{prem_hint} в ОБЩИЙ рабочий чат.\n\n"
                    "Обычно полный Excel отправляют только руководителям (галочка «Полный Excel руководителям»), а в общий чат — текст и PNG.\n\n"
                    "Вы уверены, что хотите отправить Excel в общий рабочий чат?",
                    parent=dlg,
                ):
                    return

            content = txt.get("1.0", "end").strip() if send_txt_var.get() else ""
            xlsx_roles = None if send_xlsx_all_var.get() else ("manager",)

            try:
                self.config(cursor="wait")
                dlg.config(cursor="wait")
                dlg.update_idletasks()
                with tempfile.TemporaryDirectory() as tmpd:
                    tmp_png = None
                    if send_png_var.get():
                        tmp_png = str(Path(tmpd) / f"Итоги ({safe_p}).png")
                        ka.render_summary_card_png(
                            output_path=tmp_png, period_name=period_name, masters=act_m,
                            completed_records=comp, prices=self.prices, retention_data=act_ret,
                            new_clients_map=new_cl, settings=self.settings, services=self.services,
                            history_store=self.history_store,
                        )

                    xlsx_to_send = None
                    xlsx_cap = ""
                    if need_xlsx:
                        if existing_xlsx.exists():
                            xlsx_to_send = str(existing_xlsx)
                        else:
                            # Собираем свежий полный Excel во временный файл
                            auto_xlsx = str(Path(tmpd) / f"КПД сотрудников ({safe_p}).xlsx")
                            self._refresh_prev_month_context()
                            ka.build_kpd_workbook(
                                masters=act_m,
                                period_name=period_name,
                                completed_records=comp,
                                prices=self.prices,
                                output_path=auto_xlsx,
                                retention_data=act_ret,
                                new_clients_map=new_cl,
                                kpd_threshold=self.settings.get("kpd_min_threshold", ka.KPD_MIN_THRESHOLD),
                                retention_threshold_pct=self.settings.get("retention_min_threshold_pct", ka.RETENTION_MIN_THRESHOLD_PCT),
                                kpd_good_threshold=self.settings.get("kpd_good_threshold", ka.KPD_GOOD_THRESHOLD),
                                retention_good_threshold_pct=self.settings.get("retention_good_threshold_pct", ka.RETENTION_GOOD_THRESHOLD_PCT),
                                prev_metrics=self.prev_metrics,
                                prev_period_name=self.prev_period_name,
                                services=self.services,
                                bonuses_config=self.settings.get("bonuses"),
                            )
                            xlsx_to_send = auto_xlsx
                        salon_nm = str(self.settings.get("salon_name") or "").strip()
                        sfx = f" ({salon_nm})" if salon_nm else ""
                        xlsx_cap = f"📑 Полный отчёт КПД{sfx} — {period_name}"

                    res = ka.tg_broadcast_payload(
                        bot_token=creds["bot_token"],
                        targets=targets,
                        text=content,
                        png_path=tmp_png,
                        png_caption=f"📊 Итоги — {period_name}",
                        xlsx_path=xlsx_to_send,
                        xlsx_caption=xlsx_cap,
                        xlsx_for_roles=xlsx_roles,
                    )
            finally:
                self.config(cursor="")
                dlg.config(cursor="")

            kind_lbl = "Итоги месяца" if mode_var.get() == "summary" else "Темп месяца"
            self._show_tg_broadcast_result(res, parent_dlg=dlg, close_on_success=True, log_kind=kind_lbl, log_period=period_name)

        ttk.Button(btn_f, text="Отмена", command=dlg.destroy).pack(side="right")
        self._make_tg_button(btn_f, "Отправить сейчас", _do_send, style="Accent.TButton").pack(side="right", padx=(0, 8))
        if parent_override is not None:
            dlg.wait_window()


    # ------------------------------------------------------------------
    # СОХРАНЕНИЕ ЦЕН, УСЛУГ И РУЧНЫХ ДАННЫХ
    # ------------------------------------------------------------------
    def _collect_services_from_ui(self, skip_sync: bool = False):
        if not skip_sync:
            self._sync_visible_services_to_working()
        new_services = []
        seen_norm = set()
        for entry in self._svc_working:
            svc_name = " ".join(str(entry.get("name", "")).strip().split())
            if not svc_name:
                messagebox.showerror("Пустое название", "У одной из услуг не заполнено название.")
                return None
            norm_k = ka._norm_key(svc_name)
            if norm_k in seen_norm:
                messagebox.showerror("Дубликат услуги", f"В списке повторяется название:\n«{svc_name}»")
                return None
            seen_norm.add(norm_k)

            cat_code = entry.get("category", "main")
            if cat_code not in ka.SERVICE_CATEGORIES:
                cat_code = ka.LABEL_TO_CATEGORY.get(str(cat_code).strip().lower(), "main")
            w_val = self._parse_service_num(str(entry.get("kpi_weight_raw", entry.get("kpi_weight", 1))), "Коэфф. КПД", svc_name)
            if w_val is None:
                return None
            d_val = self._parse_service_num(str(entry.get("dopy_count_raw", entry.get("dopy_count", 0))), "Допов (шт.)", svc_name)
            if d_val is None:
                return None
            p_val = self._parse_service_num(str(entry.get("price_raw", entry.get("price", 0))), "Цена допа", svc_name)
            if p_val is None:
                return None
            new_services.append({"name": svc_name, "category": cat_code, "include_in_kpd": bool(entry.get("include_in_kpd", True)), "kpi_weight": w_val, "dopy_count": d_val, "price": p_val})
        return new_services

    def _save_prices_from_ui(self, show_dialog: bool = True, skip_sync: bool = False) -> bool:
        collected = self._collect_services_from_ui(skip_sync=skip_sync)
        if collected is None:
            return False
        self.services = collected
        self.prices = ka.services_to_prices_dict(self.services)
        ka.save_services(self.services)
        self._render_prices_list(reset_working=True)
        self._refresh_unknown_services_banner()
        self._refresh_motivation_tab()
        self._refresh_previews()
        self._set_dirty("services", False)
        self.status_text.set(f"Каталог услуг ({len(self.services)}) и правила КПД сохранены в services.json.")
        if show_dialog:
            self.show_toast(f"Каталог услуг ({len(self.services)} шт.) и правила КПД сохранены")
        return True

    def _reset_prices(self):
        if not messagebox.askyesno(
            "Сбросить каталог услуг?",
            "Вернуть исходный каталог услуг, коэффициенты КПД и цены по умолчанию?",
        ):
            return
        self.services = ka.make_default_services_catalog()
        self.prices = ka.services_to_prices_dict(self.services)
        ka.save_services(self.services)
        self._render_prices_list(reset_working=True)
        self._refresh_unknown_services_banner()
        self._refresh_previews()
        self.status_text.set("Каталог услуг и правила КПД сброшены к значениям по умолчанию.")

    def _collect_manual_inputs(self, require_completed: bool = True):
        completed_records = {}
        new_clients_map = {}
        missing = []

        for row_entry in self.master_rows_ui:
            if row_entry.get("skip_var") is not None and row_entry["skip_var"].get():
                continue
            sname = row_entry["sname"]
            c_str = row_entry["comp_var"].get().strip()
            n_str = row_entry["new_var"].get().strip()

            if c_str.isdigit():
                completed_records[sname] = int(c_str)
            else:
                if require_completed:
                    missing.append(sname)

            new_clients_map[sname] = int(n_str) if n_str.isdigit() else 0

        return completed_records, new_clients_map, missing

    def _save_manual_inputs_only(self, show_dialog: bool = True, target_period: str = None):
        period_name = target_period or self.selected_period.get()
        if not self.masters or not period_name:
            if show_dialog:
                messagebox.showwarning("Нет данных", "Сначала выберите файл «Динамика по сотрудникам».")
            return
        act_m, act_ret, _, skipped = self._get_active_masters_and_retention(period_name)
        if skipped:
            self.skipped_masters_store[period_name] = skipped
        else:
            self.skipped_masters_store.pop(period_name, None)
        ka.save_skipped_masters_store(self.skipped_masters_store)
        comp, new_cl, _ = self._collect_manual_inputs(require_completed=False)
        if comp:
            self.completed_store[period_name] = comp
            ka.save_completed_records_store(self.completed_store)
            ka.save_period_snapshot(self.history_store, period_name, act_m, comp, self.prices, act_ret, new_cl, services=self.services)
            self._refresh_history_info_label()
        self.new_clients_store[period_name] = new_cl
        ka.save_new_clients_store(self.new_clients_store)
        self._set_dirty("manual", False)
        self.status_text.set(f"Введённые данные за «{period_name}» сохранены.")
        if show_dialog:
            self.show_toast(f"Данные по мастерам за «{period_name}» сохранены")

    # ------------------------------------------------------------------
    # ГЕНЕРАЦИЯ EXCEL
    # ------------------------------------------------------------------
    def _open_reports_folder(self):
        eff_rep = get_reports_dir(self.settings)
        open_file_in_os(str(eff_rep))

    def _generate_report(self, ask_path: bool = False):
        period_name = self.selected_period.get()
        if not self.masters or not period_name:
            messagebox.showwarning("Нет файла", "Сначала выберите выгрузку «Динамика по сотрудникам (.xls)».")
            return

        act_m, act_ret, _, skipped = self._get_active_masters_and_retention(period_name)
        if not act_m:
            messagebox.showwarning(
                "Все мастера в отпуске",
                "Все мастера отмечены галочкой «Отпуск» — некого включать в отчёт за этот месяц.",
            )
            return
        if skipped:
            self.skipped_masters_store[period_name] = skipped
        else:
            self.skipped_masters_store.pop(period_name, None)
        ka.save_skipped_masters_store(self.skipped_masters_store)

        completed_records, new_clients_map, missing = self._collect_manual_inputs(require_completed=True)
        if missing:
            messagebox.showwarning(
                "Не заполнены завершённые записи",
                "Укажите количество завершённых записей (кол-во людей) для мастеров:\n• "
                + "\n• ".join(missing)
                + "\n\nЕсли мастер был в отпуске — отметьте галочку «Отпуск» справа от его строки.",
            )
            return

        typo_warnings = ka.validate_manual_inputs(
            act_m,
            period_name,
            completed_records,
            new_clients_map,
            services=self.services,
            prices=self.prices,
        )
        if typo_warnings:
            warn_text = "\n• ".join(w["message"] for w in typo_warnings)
            proceed = messagebox.askyesno(
                "Проверьте цифры — возможна опечатка",
                f"Обнаружены подозрительные значения:\n• {warn_text}\n\n"
                "Нажмите «Нет», чтобы вернуться и исправить, или «Да», чтобы всё равно сформировать отчёт.",
                icon="warning",
                default="no",
            )
            if not proceed:
                return

        self.completed_store[period_name] = completed_records
        ka.save_completed_records_store(self.completed_store)
        self.new_clients_store[period_name] = new_clients_map
        ka.save_new_clients_store(self.new_clients_store)
        self._set_dirty("manual", False)

        eff_rep = get_reports_dir(self.settings)
        safe_period = re.sub(r"[^\w\-. ]+", "_", period_name).strip()
        default_filename = f"КПД сотрудников ({safe_period}).xlsx"

        if ask_path:
            out_path = filedialog.asksaveasfilename(
                title="Сохранить отчёт КПД как...",
                initialdir=str(eff_rep),
                initialfile=default_filename,
                defaultextension=".xlsx",
                filetypes=[("Книга Excel (*.xlsx)", "*.xlsx")],
            )
            if not out_path:
                return
        else:
            out_path = str(eff_rep / default_filename)

        self._refresh_prev_month_context()
        try:
            unknown = ka.build_kpd_workbook(
                masters=act_m,
                period_name=period_name,
                completed_records=completed_records,
                prices=self.prices,
                output_path=out_path,
                retention_data=act_ret,
                new_clients_map=new_clients_map,
                kpd_threshold=self.settings.get("kpd_min_threshold", ka.KPD_MIN_THRESHOLD),
                retention_threshold_pct=self.settings.get("retention_min_threshold_pct", ka.RETENTION_MIN_THRESHOLD_PCT),
                kpd_good_threshold=self.settings.get("kpd_good_threshold", ka.KPD_GOOD_THRESHOLD),
                retention_good_threshold_pct=self.settings.get("retention_good_threshold_pct", ka.RETENTION_GOOD_THRESHOLD_PCT),
                prev_metrics=self.prev_metrics,
                prev_period_name=self.prev_period_name,
                services=self.services,
                bonuses_config=self.settings.get('bonuses'),
            )
            ka.save_period_snapshot(self.history_store, period_name, act_m, completed_records, self.prices, act_ret, new_clients_map, services=self.services)
            self._refresh_history_info_label()
            self._run_auto_backup(reason="report", silent=True)
        except PermissionError:
            messagebox.showerror(
                "Файл занят",
                f"Файл «{Path(out_path).name}» сейчас открыт в Excel.\nЗакройте его и нажмите «Сформировать отчёт Excel» снова.",
            )
            return
        except Exception as e:
            messagebox.showerror("Ошибка формирования", f"Не удалось создать Excel-файл:\n{e}")
            return

        self.status_text.set(f"Готово! Отчёт сохранён в «{Path(out_path).parent.name}»: {Path(out_path).name}")

        msg = f"Отчёт успешно сформирован:\n{out_path}"
        if unknown:
            msg += (
                "\n\nВнимание! В выгрузке встретились новые услуги (нет в шаблоне):\n• "
                + "\n• ".join(unknown)
                + "\n\nВы можете импортировать их в один клик во вкладке «Услуги и КПД» → «Загрузить услуги из .xls»."
            )

        if self.open_after_save.get():
            open_file_in_os(out_path)

        self._show_report_ready_dialog(out_path, period_name, msg)

    def _show_report_ready_dialog(self, out_path: str, period_name: str, msg: str):
        mgrs = ka.get_contacts_by_role(self.telegram_contacts, "manager")
        dlg = tk.Toplevel(self)
        apply_window_icon(dlg)
        dlg.title("Отчёт готов")
        dlg.geometry("560x260")
        dlg.minsize(480, 220)
        dlg.transient(self)
        dlg.grab_set()
        dlg.configure(bg=self._pal()["bg"])

        body = ttk.Frame(dlg, padding=(16, 14))
        body.pack(fill="both", expand=True)
        ttk.Label(body, text="✅ Excel-отчёт успешно сформирован", style="Title.TLabel").pack(anchor="w", pady=(0, 8))
        ttk.Label(body, text=msg, justify="left", wraplength=520).pack(anchor="w", fill="x", expand=True)

        bf = ttk.Frame(body, padding=(0, 12, 0, 0))
        bf.pack(side="bottom", fill="x")
        mgr_btn_lbl = f"Excel руководителям ({len(mgrs)})" if mgrs else "Excel руководителям"
        self._make_tg_button(
            bf,
            mgr_btn_lbl,
            lambda: self._send_full_excel_to_managers(out_path, period_name, parent_dlg=dlg),
            style="Accent.TButton",
        ).pack(side="left", padx=(0, 8))
        ttk.Button(bf, text="Открыть Excel", command=lambda: open_file_in_os(out_path)).pack(side="left")
        ttk.Button(bf, text="Закрыть", command=dlg.destroy).pack(side="right")


def main():
    enable_windows_dpi_awareness()
    try:
        app = KPDApplication()
        app.mainloop()
    except Exception as exc:
        err_text = traceback.format_exc()
        log_path = APP_DIR / "kpd_app_error.log"
        try:
            log_path.write_text(err_text, encoding="utf-8")
        except Exception:
            pass
        try:
            r = tk.Tk()
            r.withdraw()
            messagebox.showerror(
                "Ошибка запуска приложения",
                f"Не удалось запустить окно программы:\n{exc}\n\nПолный текст ошибки сохранён в:\n{log_path}",
            )
            r.destroy()
        except Exception:
            print(err_text, file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
