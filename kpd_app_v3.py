#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Аналитика YCLIENTS v 3.0.0 — современная десктоп-оболочка на HTML/CSS/JS + pywebview.
Работает поверх общего расчётного движка kpd_automation.py и использует те же .json-базы и филиалы,
что и классическая версия v 2.34.6 (можно запускать параллельно из той же папки!).

Запуск: start_v3.bat или python kpd_app_v3.py
"""

import base64
import ctypes
import datetime
import http.server
import io
import json
import math
import mimetypes
import os
import re
import shutil
import socket
import socketserver
import subprocess
import sys
import tempfile
import threading
import traceback
import urllib.parse
import webbrowser
from pathlib import Path

APP_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
os.chdir(APP_DIR)
if str(APP_DIR) not in sys.path:
    sys.path.insert(0, str(APP_DIR))

# В pythonw.exe (без консоли) sys.stdout/sys.stderr могут быть None — защищаем библиотеки от краша при print()
if sys.stdout is None:
    try:
        sys.stdout = open(os.devnull, "w", encoding="utf-8")
    except Exception:
        pass
if sys.stderr is None:
    try:
        sys.stderr = open(os.devnull, "w", encoding="utf-8")
    except Exception:
        pass

def _run_bootstrap_launcher():
    """
    Надёжный лаунчер (вызывается из start_v3.bat с флагом --launch):
    1) Проверяет наличие файлов и библиотек в ТОМ ЖЕ Python, который запустил батник;
    2) Запускает окно через парный pythonw.exe без чёрной консоли;
    3) Проверяет через 1.2 сек, что pythonw не упал — если упал, показывает причину и запускает напрямую.
    """
    import importlib
    import time

    if not (APP_DIR / "ui_v3" / "index.html").is_file():
        print(f"[ОШИБКА] Не найдена папка ui_v3 в: {APP_DIR}")
        print("Распакуйте архив целиком вместе с папкой ui_v3.")
        sys.exit(1)

    if not (APP_DIR / "kpd_automation.py").is_file():
        print(f"[ОШИБКА] Не найден файл kpd_automation.py в: {APP_DIR}")
        sys.exit(1)

    req_pkgs = [("xlrd", "xlrd"), ("openpyxl", "openpyxl"), ("PIL", "pillow"), ("webview", "pywebview")]
    missing = []
    for mod_nm, pip_nm in req_pkgs:
        try:
            importlib.import_module(mod_nm)
        except Exception:
            missing.append(pip_nm)

    if missing:
        print(f"Установка недостающих библиотек ({', '.join(missing)})...")
        subprocess.run([sys.executable, "-m", "pip", "install", "--quiet", *missing], check=False)

    # Быстрая проверка импорта движка до фонового запуска
    try:
        import kpd_automation  # noqa: F401
    except Exception:
        traceback.print_exc()
        sys.exit(1)

    py_path = Path(sys.executable)
    pyw_path = py_path.with_name("pythonw.exe")
    if sys.platform.startswith("win") and pyw_path.is_file():
        creation = 0x00000008 | 0x00000200  # DETACHED_PROCESS | CREATE_NEW_PROCESS_GROUP
        env = os.environ.copy()
        env["PYTHONUTF8"] = "1"
        proc = subprocess.Popen(
            [str(pyw_path), str(Path(__file__).resolve())],
            cwd=str(APP_DIR),
            env=env,
            creationflags=creation,
            close_fds=True,
        )
        time.sleep(1.2)
        rc = proc.poll()
        if rc is None:
            # pythonw успешно работает — закрываем консоль!
            sys.exit(0)
        print(f"[Предупреждение] pythonw.exe завершился с кодом {rc}, запускаю напрямую...")

    # Фолбэк: запускаем прямо в текущем python-процессе (100% рабочий режим)
    return


if "--launch" in sys.argv:
    _run_bootstrap_launcher()

try:
    import kpd_automation as ka
except BaseException as _imp_err:
    _tb = traceback.format_exc()
    _log = APP_DIR / "kpd_app_v3_error.log"
    try:
        _log.write_text(_tb, encoding="utf-8")
    except Exception:
        pass
    if sys.platform.startswith("win"):
        try:
            ctypes.windll.user32.MessageBoxW(
                0,
                f"Не удалось загрузить модуль kpd_automation.py:\n{_imp_err}\n\nПроверьте, что установлены библиотеки xlrd и openpyxl.\nЛог: {_log}",
                "Ошибка запуска Аналитики v 3.0",
                0x10,
            )
        except Exception:
            pass
    sys.exit(1)

V3_VERSION = "3.2.8"
BUNDLE_DIR = Path(getattr(sys, "_MEIPASS", APP_DIR)) if getattr(sys, "frozen", False) else APP_DIR
UI_DIR = (APP_DIR / "ui_v3") if (APP_DIR / "ui_v3" / "index.html").is_file() else (BUNDLE_DIR / "ui_v3")
APPLE_ICONS_DIR = APP_DIR / "assets" / "icons"
APPLE_EMOJI_CDN_BASES = (
    "https://cdn.jsdelivr.net/npm/emoji-datasource-apple@15.1.2/img/apple/64/",
    "https://unpkg.com/emoji-datasource-apple@15.1.2/img/apple/64/",
)
V3_APPLE_ICON_MAP = {
    "fire":      ("1f525.png",),
    "bolt":      ("26a1.png",),
    "duels":     ("2694-fe0f.png", "2694.png"),
    "bingo":     ("1f3af.png",),
    "thermo":    ("1f321-fe0f.png", "1f321.png"),
    "medal":     ("1f3c5.png",),
    "coaching":  ("1f91d.png",),
    "sliders":   ("1f39b-fe0f.png", "1f39b.png"),
    "printer":   ("1f5a8-fe0f.png", "1f5a8.png"),
    "rocket":    ("1f680.png",),
    "bag":       ("1f6cd-fe0f.png", "1f6cd.png"),
    "picture":   ("1f5bc-fe0f.png", "1f5bc.png"),
    "clipboard": ("1f4cb.png",),
    "calendar":  ("1f4c5.png",),
    "dice":      ("1f3b2.png",),
    "question":  ("2753.png",),
    "help":      ("1f4d8.png",),
    "star":      ("2b50.png",),
    "yearly":    ("1f4c8.png",),
    "marathon":  ("1f3c6.png",),
    "network":   ("1f3e2.png",),
    "pin":       ("1f4cc.png",),
    "flag":      ("1f3c1.png",),
    "services":  ("2702-fe0f.png", "2702.png"),
    "settings":  ("2699-fe0f.png", "2699.png"),
    "check":     ("2705.png",),
    "megaphone": ("1f4e3.png",),
    "scroll":    ("1f4dc.png",),
    "trash":     ("1f5d1-fe0f.png", "1f5d1.png"),
    "search":    ("1f50d.png",),
    "palette":   ("1f3a8.png",),
    "refresh":   ("1f504.png",),
    "history":   ("2139-fe0f.png", "2139.png"),
}


def ensure_apple_icons_async():
    """Тихо в фоне докачивает официальные 64x64 Apple Color Emoji PNG в assets/icons/ (общая папка с v2)."""
    def _worker():
        import urllib.request as _ureq
        try:
            APPLE_ICONS_DIR.mkdir(parents=True, exist_ok=True)
        except Exception:
            return
        for key, cands in V3_APPLE_ICON_MAP.items():
            target = APPLE_ICONS_DIR / f"{key}.png"
            if target.is_file():
                try:
                    if target.stat().st_size > 200:
                        continue
                except OSError:
                    pass
            done = False
            for base_url in APPLE_EMOJI_CDN_BASES:
                if done:
                    break
                for fname in cands:
                    try:
                        req = _ureq.Request(base_url + fname, headers={"User-Agent": "Mozilla/5.0"})
                        with _ureq.urlopen(req, timeout=7, context=ka.build_system_ssl_context()) as resp:
                            raw = resp.read()
                        if raw.startswith(b"\x89PNG\r\n\x1a\n") and len(raw) > 200:
                            tmp = APPLE_ICONS_DIR / f"{key}.png.tmp"
                            tmp.write_bytes(raw)
                            os.replace(tmp, target)
                            done = True
                            break
                    except Exception:
                        continue
    threading.Thread(target=_worker, daemon=True).start()


def _get_windows_known_downloads():
    """Определяет реальную системную папку «Загрузки» Windows (включая OneDrive и перенос на D:/E:)."""
    if not sys.platform.startswith("win"):
        return None
    # 1. Windows Shell API: SHGetKnownFolderPath(FOLDERID_Downloads)
    try:
        import uuid
        class _GUID(ctypes.Structure):
            _fields_ = [
                ("Data1", ctypes.c_ulong),
                ("Data2", ctypes.c_ushort),
                ("Data3", ctypes.c_ushort),
                ("Data4", ctypes.c_ubyte * 8),
            ]
        g_uuid = uuid.UUID("{374DE290-123F-4565-9164-39C4925E467B}")
        guid = _GUID()
        guid.Data1, guid.Data2, guid.Data3 = g_uuid.fields[0], g_uuid.fields[1], g_uuid.fields[2]
        for idx_b, b_val in enumerate(g_uuid.bytes[8:]):
            guid.Data4[idx_b] = b_val
        p_path = ctypes.c_wchar_p()
        hr = ctypes.windll.shell32.SHGetKnownFolderPath(ctypes.byref(guid), 0, None, ctypes.byref(p_path))
        try:
            if hr == 0 and p_path.value:
                cand = Path(p_path.value)
                if cand.is_dir():
                    return cand
        finally:
            if p_path.value:
                ctypes.windll.ole32.CoTaskMemFree(p_path)
    except Exception:
        pass

    # 2. Резерв: реестр HKCU\...\User Shell Folders
    try:
        import winreg
        key_path = r"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders"
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key_path) as k:
            for val_name in ("{374DE290-123F-4565-9164-39C4925E467B}", "{7D83EE9B-2244-4E70-B1F5-5393042AF1E4}"):
                try:
                    raw_val, _ = winreg.QueryValueEx(k, val_name)
                    expanded = os.path.expandvars(str(raw_val or "").strip())
                    if expanded and os.path.isdir(expanded):
                        return Path(expanded)
                except OSError:
                    continue
    except Exception:
        pass
    return None


def _get_onedrive_roots() -> list:
    roots = []
    for env_k in ("OneDrive", "OneDriveConsumer", "OneDriveCommercial"):
        ev = str(os.environ.get(env_k) or "").strip()
        if ev:
            p = Path(ev)
            if p.is_dir() and p not in roots:
                roots.append(p)
    home_od = Path.home() / "OneDrive"
    if home_od.is_dir() and home_od not in roots:
        roots.append(home_od)
    # Также проверим папки вида C:\Users\<User>\OneDrive - <Org>
    try:
        for child in Path.home().iterdir():
            if child.is_dir() and child.name.lower().startswith("onedrive") and child not in roots:
                roots.append(child)
    except Exception:
        pass
    return roots


def get_system_downloads_dir() -> Path:
    win_dl = _get_windows_known_downloads()
    if win_dl is not None and win_dl.is_dir():
        return win_dl
    cands = [
        Path.home() / "Downloads",
        Path.home() / "Загрузки",
    ]
    if os.environ.get("USERPROFILE"):
        up = Path(os.environ["USERPROFILE"])
        cands.extend([up / "Downloads", up / "Загрузки"])
    for od in _get_onedrive_roots():
        cands.extend([od / "Downloads", od / "Загрузки"])
    for cand in cands:
        try:
            if cand.is_dir():
                return cand
        except Exception:
            continue
    return APP_DIR


def get_downloads_dir(settings: dict) -> Path:
    custom = str((settings or {}).get("downloads_dir") or "").strip()
    if custom and os.path.isdir(custom):
        return Path(custom)
    return get_system_downloads_dir()


def get_downloads_search_dirs(settings: dict) -> list:
    """Возвращает упорядоченный список папок для автоподхвата .xls/.xlsx выгрузок YCLIENTS (включая OneDrive)."""
    cands = []
    custom = str((settings or {}).get("downloads_dir") or "").strip()
    if custom and os.path.isdir(custom):
        cands.append(Path(custom))
    win_dl = _get_windows_known_downloads()
    if win_dl is not None:
        cands.append(win_dl)
    for od in _get_onedrive_roots():
        cands.extend([od / "Downloads", od / "Загрузки", od / "Desktop", od / "Рабочий стол"])
    cands.extend([
        Path.home() / "Downloads",
        Path.home() / "Загрузки",
        Path.home() / "Desktop",
        Path.home() / "Рабочий стол",
        APP_DIR,
    ])
    out = []
    seen = set()
    for p in cands:
        try:
            rp = p.resolve()
            if rp.is_dir() and rp not in seen:
                seen.add(rp)
                out.append(rp)
        except Exception:
            continue
    return out


def get_reports_dir(settings: dict) -> Path:
    return ka.ensure_reports_dir(settings)


def open_file_in_os(filepath: str) -> None:
    try:
        if sys.platform.startswith("win"):
            os.startfile(filepath)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", filepath])
        else:
            subprocess.Popen(["xdg-open", filepath])
    except Exception:
        pass


def copy_image_to_clipboard(image_path: str) -> tuple:
    """Копирует PNG напрямую в буфер обмена Windows (CF_DIB) / macOS / Linux."""
    if not image_path or not os.path.isfile(image_path):
        return False, "Файл изображения не найден."
    try:
        from PIL import Image as _PILImage
    except Exception as e:
        return False, f"Pillow недоступен: {e}"

    if sys.platform.startswith("win"):
        try:
            from ctypes import wintypes

            with _PILImage.open(image_path) as im:
                rgb = im.convert("RGB")
                buf = io.BytesIO()
                rgb.save(buf, format="BMP")
                dib_data = buf.getvalue()[14:]

            CF_DIB = 8
            GMEM_MOVEABLE = 0x0002
            k32 = ctypes.windll.kernel32
            u32 = ctypes.windll.user32
            k32.GlobalAlloc.argtypes = [wintypes.UINT, ctypes.c_size_t]
            k32.GlobalAlloc.restype = wintypes.HGLOBAL
            k32.GlobalLock.argtypes = [wintypes.HGLOBAL]
            k32.GlobalLock.restype = ctypes.c_void_p
            k32.GlobalUnlock.argtypes = [wintypes.HGLOBAL]
            k32.GlobalUnlock.restype = wintypes.BOOL
            k32.GlobalFree.argtypes = [wintypes.HGLOBAL]
            k32.GlobalFree.restype = wintypes.HGLOBAL
            u32.OpenClipboard.argtypes = [wintypes.HWND]
            u32.OpenClipboard.restype = wintypes.BOOL
            u32.EmptyClipboard.argtypes = []
            u32.EmptyClipboard.restype = wintypes.BOOL
            u32.SetClipboardData.argtypes = [wintypes.UINT, wintypes.HANDLE]
            u32.SetClipboardData.restype = wintypes.HANDLE
            u32.CloseClipboard.argtypes = []
            u32.CloseClipboard.restype = wintypes.BOOL

            h_mem = k32.GlobalAlloc(GMEM_MOVEABLE, len(dib_data))
            if not h_mem:
                return False, "Не удалось выделить память для буфера."
            p_mem = k32.GlobalLock(h_mem)
            ctypes.memmove(p_mem, dib_data, len(dib_data))
            k32.GlobalUnlock(h_mem)
            if not u32.OpenClipboard(None):
                k32.GlobalFree(h_mem)
                return False, "Буфер обмена занят."
            try:
                u32.EmptyClipboard()
                if not u32.SetClipboardData(CF_DIB, h_mem):
                    k32.GlobalFree(h_mem)
                    return False, "Не удалось записать картинку в буфер."
                return True, "Картинка скопирована — нажмите Ctrl+V в Telegram!"
            finally:
                u32.CloseClipboard()
        except Exception as e:
            return False, f"Ошибка копирования: {e}"

    if sys.platform == "darwin":
        try:
            abs_p = os.path.abspath(image_path).replace('"', '\\"')
            subprocess.run(["osascript", "-e", f'set the clipboard to (read (POSIX file "{abs_p}") as «class PNGf»)'], check=True, timeout=5)
            return True, "Картинка скопирована — нажмите Cmd+V!"
        except Exception as e:
            return False, str(e)

    return False, "Используйте «Сохранить PNG...» на этой ОС."


def _format_webview_filetypes(filetypes: list) -> tuple:
    """Форматирует фильтры файлов без дублирования скобок (исправляет WinForms OpenFileDialog в pywebview)."""
    out = []
    for lbl, pat in (filetypes or []):
        clean_lbl = re.sub(r"\s*\([^)]*\)\s*$", "", str(lbl or "Файлы")).strip() or "Файлы"
        clean_pat = ";".join(p.strip() for p in str(pat or "*.*").replace(";", " ").split() if p.strip()) or "*.*"
        out.append(f"{clean_lbl} ({clean_pat})")
    return tuple(out)


def _pick_file_dialog(title: str, initial_dir: str, filetypes: list, webview_window=None) -> str:
    init_d = str(initial_dir or "") if (initial_dir and os.path.isdir(str(initial_dir))) else str(APP_DIR)
    if webview_window is not None:
        try:
            import webview
            ft_strs = _format_webview_filetypes(filetypes)
            res = webview_window.create_file_dialog(webview.OPEN_DIALOG, directory=init_d, allow_multiple=False, file_types=ft_strs)
            if res and len(res) > 0:
                return str(res[0])
            return ""
        except Exception:
            pass
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        try:
            root.attributes("-topmost", True)
        except Exception:
            pass
        fp = filedialog.askopenfilename(title=title, initialdir=init_d, filetypes=filetypes)
        root.destroy()
        return str(fp or "")
    except Exception:
        return ""


def _pick_folder_dialog(title: str, initial_dir: str, webview_window=None) -> str:
    init_d = str(initial_dir or "") if (initial_dir and os.path.isdir(str(initial_dir))) else str(APP_DIR)
    if webview_window is not None:
        try:
            import webview
            res = webview_window.create_file_dialog(webview.FOLDER_DIALOG, directory=init_d)
            if res and len(res) > 0:
                return str(res[0])
            return ""
        except Exception:
            pass
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        try:
            root.attributes("-topmost", True)
        except Exception:
            pass
        fp = filedialog.askdirectory(title=title, initialdir=init_d)
        root.destroy()
        return str(fp or "")
    except Exception:
        return ""


def _save_file_dialog(title: str, initial_dir: str, initial_file: str, default_ext: str, filetypes: list, webview_window=None) -> str:
    init_d = str(initial_dir or "") if (initial_dir and os.path.isdir(str(initial_dir))) else str(APP_DIR)
    if webview_window is not None:
        try:
            import webview
            ft_strs = _format_webview_filetypes(filetypes)
            res = webview_window.create_file_dialog(webview.SAVE_DIALOG, directory=init_d, save_filename=initial_file, file_types=ft_strs)
            if res:
                return str(res[0] if isinstance(res, (list, tuple)) else res)
            return ""
        except Exception:
            pass
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        try:
            root.attributes("-topmost", True)
        except Exception:
            pass
        fp = filedialog.asksaveasfilename(title=title, initialdir=init_d, initialfile=initial_file, defaultextension=default_ext, filetypes=filetypes)
        root.destroy()
        return str(fp or "")
    except Exception:
        return ""


def format_freshness(fp: str) -> dict:
    if not fp or not os.path.isfile(fp):
        return {"text": "не выбран", "state": "empty"}
    try:
        mtime = datetime.datetime.fromtimestamp(os.path.getmtime(fp))
        now = datetime.datetime.now()
        days = (now.date() - mtime.date()).days
        if days <= 0:
            return {"text": f"сегодня {mtime.strftime('%H:%M')}", "state": "fresh"}
        if days == 1:
            return {"text": f"вчера {mtime.strftime('%H:%M')}", "state": "recent"}
        return {"text": mtime.strftime("%d.%m %H:%M"), "state": "stale"}
    except Exception:
        return {"text": "загружен", "state": "fresh"}


UI_PREFS_FILE = APP_DIR / "data" / "ui_prefs.json"
VALID_WALLPAPERS = ("cobalt", "sunset", "aurora", "obsidian", "minimal")


def load_global_ui_prefs() -> dict:
    """
    Загружает глобальные настройки внешнего вида (тема + стиль Liquid Glass) из APP_DIR/data/ui_prefs.json.
    Они едины для всех филиалов и не сбрасываются при переключении филиала или перезапуске.
    По умолчанию используется светлая тема («light»).
    """
    import uuid
    prefs = {"theme": "light", "liquid_wallpaper": "cobalt", "install_id": ""}
    cand_files = [UI_PREFS_FILE, APP_DIR / "ui_prefs.json"]
    src_ui = next((p for p in cand_files if p.is_file()), None)
    if src_ui is not None:
        try:
            raw = json.loads(src_ui.read_text(encoding="utf-8"))
            if isinstance(raw, dict):
                th = str(raw.get("theme") or "").strip().lower()
                if th in ("light", "dark"):
                    prefs["theme"] = th
                wp = str(raw.get("liquid_wallpaper") or "").strip().lower()
                if wp in VALID_WALLPAPERS:
                    prefs["liquid_wallpaper"] = wp
                iid = str(raw.get("install_id") or "").strip()
                if iid:
                    prefs["install_id"] = iid[:64]
                else:
                    prefs["install_id"] = uuid.uuid4().hex
                    save_global_ui_prefs(prefs)
                return prefs
        except Exception:
            pass
    # Мягкая миграция: если ui_prefs.json ещё нет, попробуем прочитать старые значения из корневого settings.json
    root_set = (APP_DIR / "data" / "settings.json") if (APP_DIR / "data" / "settings.json").is_file() else (APP_DIR / "settings.json")
    if root_set.is_file():
        try:
            raw_s = json.loads(root_set.read_text(encoding="utf-8"))
            if isinstance(raw_s, dict):
                th = str(raw_s.get("ui_theme") or raw_s.get("theme") or "").strip().lower()
                if th in ("light", "dark"):
                    prefs["theme"] = th
                wp = str(raw_s.get("liquid_wallpaper") or "").strip().lower()
                if wp in VALID_WALLPAPERS:
                    prefs["liquid_wallpaper"] = wp
        except Exception:
            pass
    if not prefs.get("install_id"):
        prefs["install_id"] = uuid.uuid4().hex
        save_global_ui_prefs(prefs)
    return prefs


def save_global_ui_prefs(prefs: dict) -> None:
    import uuid
    iid = str((prefs or {}).get("install_id") or "").strip()[:64] or uuid.uuid4().hex
    clean = {
        "theme": "dark" if str((prefs or {}).get("theme") or "light").strip().lower() == "dark" else "light",
        "liquid_wallpaper": str((prefs or {}).get("liquid_wallpaper") or "cobalt").strip().lower(),
        "install_id": iid,
    }
    if clean["liquid_wallpaper"] not in VALID_WALLPAPERS:
        clean["liquid_wallpaper"] = "cobalt"
    try:
        UI_PREFS_FILE.parent.mkdir(parents=True, exist_ok=True)
        UI_PREFS_FILE.write_text(json.dumps(clean, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass


class AnalitikaV3Controller:
    """Хранит состояние приложения v3 и связывает веб-интерфейс со всеми инструментами kpd_automation.py."""

    def __init__(self):
        self._lock = threading.RLock()
        self.webview_window = None
        try:
            ka.migrate_root_jsons_to_data_dir(APP_DIR)
        except Exception:
            pass
        self.active_role = "admin"  # "admin" | "director" | "owner"
        self.ui_prefs = load_global_ui_prefs()
        self.branches_cfg = ka.load_branches_config(APP_DIR)
        self._apply_active_branch()

        self.dyn_filepath = ""
        self.ret_filepath = ""
        self.periods = []
        self.selected_period = ""
        self.raw_masters = []
        self.masters = []
        self.raw_retention = None
        self.retention_data = None
        self.retention_map = {}

        self.mot_addons_sort = ""
        self.mot_goods_sort = "goods_sum"
        self.mot_growth_scope = "pure_addons"
        self.mot_race_style = "drive"
        self.last_sales_analysis = None
        self.last_roulette_title = ""
        self.shift_date = ""

        self.sim_params = {"kpd": None, "prem": None, "sales": None}
        self.marathon_cfg = {"periods": [], "metric": "total_sum", "title": "Большой марафон сезона", "prize": "15 000 ₽ на инструмент", "min_months": 1}
        self.battle_sort = "avg_kpd"
        self.a4_theme = "light"
        self.a4_rules = list(ka.DEFAULT_STAFF_WALL_RULES)

        self._tmp_dir = Path(tempfile.mkdtemp(prefix="analitika_v3_"))
        self._png_cache = {}
        self._last_main_order = []
        self._last_personal_cards = {}
        self._last_bingos = {}
        self._last_coaching = {}
        self._last_sim = None
        self._last_marathon = None
        self._last_battle = None

        self.install_stats_cache = {
            "ok": True,
            "mode": "loading",
            "endpoint": "",
            "total": 0,
            "russia_total": 0,
            "regions": {},
            "countries": {},
            "github_downloads": 0,
            "error": "",
        }
        self.load_latest_from_downloads(silent=True)
        threading.Thread(target=self._bg_refresh_install_stats, daemon=True).start()

    def _get_telemetry_cfg(self) -> dict:
        t_cfg = dict(ka.DEFAULT_TELEMETRY)
        if isinstance(self.settings.get("telemetry"), dict):
            t_cfg.update(self.settings["telemetry"])
        if not str(t_cfg.get("endpoint") or "").strip():
            t_cfg["endpoint"] = str(getattr(ka, "DEFAULT_TELEMETRY_URL", "") or "").strip()
        return t_cfg

    def refresh_install_stats(self, send_ping: bool = True) -> dict:
        t_cfg = self._get_telemetry_cfg()
        enabled = bool(t_cfg.get("enabled", True))
        ep = str(t_cfg.get("endpoint") or "").strip()
        iid = str(self.ui_prefs.get("install_id") or "")
        repo = str(self.settings.get("github_repo") or ka.DEFAULT_GITHUB_REPO)
        res = ka.ping_and_fetch_install_stats(
            endpoint=ep,
            install_id=iid,
            version=V3_VERSION,
            send_ping=(send_ping and enabled),
            github_repo=repo,
        )
        with self._lock:
            self.install_stats_cache = res
        return res

    def _bg_refresh_install_stats(self):
        try:
            self.refresh_install_stats(send_ping=True)
        except Exception:
            pass

    def _sync_shifts_into_history(self, period_name: str, shifts_map: dict):
        if not period_name or not isinstance(shifts_map, dict):
            return
        p_hist = (self.history_store or {}).get(period_name)
        if not isinstance(p_hist, dict):
            return
        sh_norm = {ka._norm_key(k): v for k, v in shifts_map.items()}
        changed = False
        for mn, slot in p_hist.items():
            if not isinstance(slot, dict):
                continue
            nk = ka._norm_key(mn)
            if nk in sh_norm:
                try:
                    sh_v = max(0, int(round(float(sh_norm[nk] or 0))))
                except Exception:
                    sh_v = 0
                if sh_v > 0:
                    slot["shifts"] = sh_v
                    tr = float(slot.get("total_revenue") or 0)
                    if tr > 0:
                        slot["avg_daily_revenue"] = round(tr / sh_v, 2)
                    changed = True
        if changed:
            ka.save_history_store(self.history_store)

    def is_pin_enabled(self) -> bool:
        return ka.is_settings_pin_active(self.settings)

    def is_director_pin_enabled(self) -> bool:
        return ka.is_director_pin_active(self.settings)

    def get_effective_role(self) -> str:
        if not self.is_pin_enabled():
            return "owner"
        r = str(getattr(self, "active_role", "admin") or "admin")
        return r if r in ("admin", "director", "owner") else "admin"

    def can_access_director(self) -> bool:
        return self.get_effective_role() in ("director", "owner")

    def can_access_owner(self) -> bool:
        return self.get_effective_role() == "owner"

    def is_pin_locked(self) -> bool:
        return not self.can_access_owner()

    def get_access_info(self) -> dict:
        eff = self.get_effective_role()
        labels = {"admin": "Администратор", "director": "Управляющий", "owner": "Руководитель"}
        can_dir = eff in ("director", "owner")
        can_own = eff == "owner"
        return {
            "pin_enabled": self.is_pin_enabled(),
            "director_pin_enabled": self.is_director_pin_enabled(),
            "role": eff,
            "role_label": labels.get(eff, "Администратор"),
            "can_director": can_dir,
            "can_owner": can_own,
            "unlocked": can_own,
            "locked": not can_own,
        }

    def _apply_active_branch(self):
        active_id = self.branches_cfg.get("active_id", "default")
        b_obj = next((b for b in self.branches_cfg.get("branches", []) if b["id"] == active_id), None)
        if b_obj is None and self.branches_cfg.get("branches"):
            b_obj = self.branches_cfg["branches"][0]
            self.branches_cfg["active_id"] = b_obj["id"]
        b_dir = ka.get_branch_dir(APP_DIR, b_obj) if b_obj else APP_DIR
        ka.apply_branch_paths(b_dir)
        self.active_branch = b_obj or {"id": "default", "name": "Основной филиал", "folder": ""}
        self._reload_stores()

    def _reload_stores(self):
        self.settings = ka.load_settings()
        # Глобальные настройки оформления (тема + обои) всегда имеют приоритет над файлом филиала
        self.settings["theme"] = self.ui_prefs.get("theme", "light")
        self.settings["ui_theme"] = self.ui_prefs.get("theme", "light")
        self.settings["liquid_wallpaper"] = self.ui_prefs.get("liquid_wallpaper", "cobalt")
        legacy_prices = ka.load_prices()
        self.services = ka.load_services(fallback_prices=legacy_prices)
        self.prices = ka.services_to_prices_dict(self.services)
        self.completed_store = ka.load_completed_records_store()
        self.new_clients_store = ka.load_new_clients_store()
        self.new_clients_log_store = ka.load_new_clients_log_store()
        self.skipped_store = ka.load_skipped_masters_store()
        self.history_store = ka.load_history_store()
        self.service_history_store = ka.load_service_history_store()
        self.mot_history_store = ka.load_motivation_history_store()
        self.reviews_store = ka.load_reviews_store()
        self.red_races_store = ka.load_red_races_store()
        self.coaching_store = ka.load_coaching_notes_store()
        self.telegram_contacts = ka.load_telegram_contacts(self.settings)

    def _apply_filters(self):
        excl = self.settings.get("excluded_staff")
        self.masters = ka.filter_masters(self.raw_masters, excl) if self.raw_masters else []
        self.retention_data = ka.filter_retention_data(self.raw_retention, excl) if self.raw_retention else None
        self.retention_map = {}
        if self.retention_data and self.retention_data.get("rows"):
            for r in self.retention_data["rows"]:
                self.retention_map[ka._norm_key(r["name"])] = float(r["retention_pct"])

    def load_dynamics_file(self, fp: str) -> dict:
        with self._lock:
            periods, raw_m = ka.parse_yclients_xls(
                fp,
                service_aliases=self.settings.get("service_aliases"),
                ignored_services=self.settings.get("ignored_services"),
            )
            if not raw_m or not periods:
                raise ValueError("Не удалось распознать сотрудников и периоды в файле.")
            self.dyn_filepath = str(fp)
            self.periods = periods
            self.raw_masters = raw_m
            if self.selected_period not in periods:
                self.selected_period = periods[-1]
            self._apply_filters()
            ka.update_service_history_from_masters(self.service_history_store, self.masters, services=self.services, prices=self.prices)
            self.sim_params = {"kpd": None, "prem": None, "sales": None}
            return {"ok": True, "filename": os.path.basename(fp), "periods": periods, "selected_period": self.selected_period}

    def load_retention_file(self, fp: str) -> dict:
        with self._lock:
            self.raw_retention = ka.parse_retention_xls(fp)
            self.ret_filepath = str(fp)
            self._apply_filters()
            return {"ok": True, "filename": os.path.basename(fp), "count": len((self.retention_data or {}).get("rows") or [])}

    def load_latest_from_downloads(self, silent: bool = False) -> dict:
        with self._lock:
            search_dirs = get_downloads_search_dirs(self.settings)
            primary_dl = str(get_downloads_dir(self.settings))
            found = ka.find_latest_yclients_files(search_dirs)
            loaded = []
            errors = []
            if found.get("dynamics"):
                try:
                    self.load_dynamics_file(str(found["dynamics"]))
                    loaded.append(f"Динамика: {Path(found['dynamics']).name}")
                except Exception as exc:
                    errors.append(f"Динамика ({Path(found['dynamics']).name}): {exc}")
            if found.get("retention"):
                try:
                    self.load_retention_file(str(found["retention"]))
                    loaded.append(f"Возвращаемость: {Path(found['retention']).name}")
                except Exception as exc:
                    errors.append(f"Возвращаемость ({Path(found['retention']).name}): {exc}")

            if loaded:
                msg = " | ".join(loaded)
                if errors:
                    msg += f" (ошибка: {errors[0]})"
                return {"ok": True, "loaded": loaded, "message": msg, "searched_dir": primary_dl}
            if errors:
                return {"ok": False, "loaded": [], "message": f"Не удалось открыть файл: {errors[0]}", "searched_dir": primary_dl}
            return {
                "ok": False,
                "loaded": [],
                "message": f"В «{primary_dl}» выгрузки YCLIENTS (.xls) не найдены — проверьте папку в Настройках.",
                "searched_dir": primary_dl,
            }

    def _get_active_for_period(self, period_name: str):
        skipped = ka.get_skipped_for_period(self.skipped_store, period_name) if period_name else []
        excl_k = {ka._norm_key(x) for x in skipped}
        act_m = [m for m in self.masters if ka._norm_key(m["short_name"]) not in excl_k and period_name in (m.get("periods") or {})]
        act_ret = ka.filter_retention_data(self.retention_data, skipped) if (self.retention_data and skipped) else self.retention_data
        comp_map = dict(self.completed_store.get(period_name) or {})
        new_map = dict(self.new_clients_store.get(period_name) or {})
        return act_m, act_ret, comp_map, new_map, excl_k

    def _build_boards_bundle(self, per: str):
        act_m, act_ret, comp_map, new_map, skipped_keys = self._get_active_for_period(per) if per else ([], None, {}, {}, set())
        rboard = ka.build_reviews_board_data(self.reviews_store, per or "Текущий месяц", masters=act_m, telegram_contacts=self.telegram_contacts)
        board = ka.build_addons_board_data(act_m, per, prices=self.prices, services=self.services, sort_by=(self.mot_addons_sort or None), challenge_cfg=self.settings.get("motivation_challenge"), completed_records=comp_map) if (act_m and per) else None
        gboard = ka.build_goods_board_data(act_m, per, settings=self.settings, sort_by=self.mot_goods_sort, completed_records=comp_map) if (act_m and per) else None
        diag = ka.build_service_growth_diagnostics(act_m, per, prices=self.prices, services=self.services, completed_records=comp_map, service_history=self.service_history_store, scope=self.mot_growth_scope, sort_by="potential", settings=self.settings) if (act_m and per) else None
        thermo = ka.compute_team_thermometer(per or "", board=board, gboard=gboard, rboard=rboard, settings=self.settings)
        return act_m, act_ret, comp_map, new_map, skipped_keys, board, gboard, diag, rboard, thermo

    def get_full_state(self) -> dict:
        with self._lock:
            per = self.selected_period
            k_min = float(self.settings.get("kpd_min_threshold", ka.KPD_MIN_THRESHOLD))
            k_good = float(self.settings.get("kpd_good_threshold", ka.KPD_GOOD_THRESHOLD))
            r_min = float(self.settings.get("retention_min_threshold_pct", ka.RETENTION_MIN_THRESHOLD_PCT)) / 100.0
            r_good = float(self.settings.get("retention_good_threshold_pct", ka.RETENTION_GOOD_THRESHOLD_PCT)) / 100.0

            prev_per = ka.get_previous_period_name(per) if per else None
            prev_raw = (self.history_store or {}).get(prev_per) if prev_per else {}
            prev_by_norm = {ka._norm_key(k): v for k, v in (prev_raw or {}).items() if isinstance(v, dict)}

            act_m, act_ret, comp_map, new_map, skipped_keys, board, gboard, diag, rboard, thermo = self._build_boards_bundle(per)

            table_rows = []
            tot_xls, tot_comp, tot_new = 0, 0, 0
            tot_dopy, tot_goods = 0.0, 0.0
            kpds, rets = [], []

            for m in self.masters:
                if per not in (m.get("periods") or {}):
                    continue
                sn = m["short_name"]
                nk = ka._norm_key(sn)
                is_skip = nk in skipped_keys
                pdata = m["periods"][per]
                xls_rec = int(pdata.get("xls_records") or 0)
                comp = int(comp_map.get(sn, 0) or 0)
                new_c = int(new_map.get(sn, 0) or 0)
                met = ka._calc_master_metrics(m, per, comp, prices=self.prices, new_clients_cnt=new_c, services=self.services)
                ret_v = self.retention_map.get(nk)
                pm = prev_by_norm.get(nk) or {}
                prev_kpd = float(pm["kpd"]) if isinstance(pm.get("kpd"), (int, float)) and float(pm["kpd"]) > 0 else None
                dk = round(met["kpd"] - prev_kpd, 2) if (comp > 0 and prev_kpd is not None) else None

                if is_skip:
                    k_state, k_tip = "skip", "В отпуске — исключён из расчёта этого месяца"
                elif comp <= 0:
                    k_state, k_tip = "empty", "Введите завершённые записи для расчёта КПД"
                else:
                    kv = met["kpd"]
                    tw_v = kv * comp
                    if kv < k_min:
                        k_state = "bad"
                        nm = max(1, int(math.ceil(k_min * comp - tw_v - 1e-9)))
                        ng = max(1, int(math.ceil(k_good * comp - tw_v - 1e-9)))
                        k_tip = f"До нормы {k_min:.2f} не хватает +{nm} доп. (до {k_good:.2f}: +{ng})"
                    elif kv < k_good:
                        k_state = "ok"
                        ng = max(1, int(math.ceil(k_good * comp - tw_v - 1e-9)))
                        k_tip = f"Норма выполнена! До {k_good:.2f} осталось +{ng} доп."
                    else:
                        k_state = "good"
                        sp = max(0, int(round(tw_v - k_good * comp)))
                        k_tip = f"Отличный уровень! Запас выше {k_good:.2f}: +{sp} доп."

                r_state = "empty" if ret_v is None else ("bad" if ret_v < r_min else ("good" if ret_v >= r_good else "ok"))
                if not is_skip:
                    tot_xls += xls_rec
                    tot_comp += comp
                    tot_new += new_c
                    tot_dopy += float(met["dopy_sum"])
                    tot_goods += float(met["goods_sum"])
                    if comp > 0 and met["kpd"] > 0:
                        kpds.append(float(met["kpd"]))
                    if ret_v is not None:
                        rets.append(float(ret_v))

                table_rows.append({
                    "name": sn,
                    "xls_records": xls_rec,
                    "completed": comp if sn in comp_map else None,
                    "new_clients": new_c,
                    "dopy_sum": round(float(met["dopy_sum"]), 2),
                    "dopy_qty": int(met["total_dopy"]),
                    "goods_sum": round(float(met["goods_sum"]), 2),
                    "avg_check": round(float(met["avg_check"]), 2),
                    "kpd": round(float(met["kpd"]), 2) if comp > 0 else None,
                    "delta_kpd": dk,
                    "kpd_state": k_state,
                    "kpd_tip": k_tip,
                    "ret_pct": round(ret_v * 100.0, 1) if ret_v is not None else None,
                    "ret_state": r_state,
                    "skipped": is_skip,
                })

            # Сортировка лидеров на «Отчёт и КПД» по КПД (сверху вниз), затем товары и допы; «В отпуске» — внизу
            table_rows.sort(
                key=lambda r: (
                    1 if r.get("skipped") else 0,
                    0 if r.get("kpd") is not None else 1,
                    -float(r.get("kpd") or 0.0),
                    -float(r.get("goods_sum") or 0.0),
                    -float(r.get("dopy_sum") or 0.0),
                    str(r.get("name") or "").lower(),
                )
            )
            self._last_main_order = [r["name"] for r in table_rows]

            kpi_good_cnt = sum(1 for r in table_rows if not r.get("skipped") and r.get("kpd_state") == "good")
            kpi_ok_cnt = sum(1 for r in table_rows if not r.get("skipped") and r.get("kpd_state") == "ok")
            kpi_bad_cnt = sum(1 for r in table_rows if not r.get("skipped") and r.get("kpd_state") == "bad")
            kpi_total_cnt = kpi_good_cnt + kpi_ok_cnt + kpi_bad_cnt
            kpi_in_norm_cnt = kpi_good_cnt + kpi_ok_cnt
            kpi_pct = int(round(kpi_in_norm_cnt / kpi_total_cnt * 100)) if kpi_total_cnt > 0 else None

            avg_kpd = round(sum(kpds) / len(kpds), 2) if kpds else 0.0
            avg_ret = round(sum(rets) / len(rets) * 100.0, 1) if rets else None

            race, red_data, sprint_res, duels_res = None, None, None, None
            if act_m and per:
                race = ka.build_midmonth_race_summary(
                    masters=act_m, period_name=per, board=board, gboard=gboard, diag=diag,
                    completed_records=comp_map, prices=self.prices, services=self.services,
                    settings=self.settings, mot_history=self.mot_history_store,
                    style=self.mot_race_style, include_script=True,
                )
                red_data = ka.build_red_races_data(
                    masters=act_m, period_name=per, completed_records=comp_map, prices=self.prices,
                    services=self.services, retention_data=act_ret, new_clients_map=new_map,
                    history_store=self.history_store, reviews_store=self.reviews_store,
                    telegram_contacts=self.telegram_contacts, red_store=self.red_races_store,
                    diag=diag, settings=self.settings,
                )
            sp_act = ((self.mot_history_store or {}).get("sprints") or {}).get("active")
            if isinstance(sp_act, dict):
                sprint_res = ka.compute_weekend_sprint_results(
                    sp_act, board=board, gboard=gboard, rboard=rboard, masters=act_m, period_name=per,
                )
            dl_act = ((self.mot_history_store or {}).get("duels") or {}).get("active")
            if isinstance(dl_act, dict):
                duels_res = ka.compute_duels_results(dl_act, board=board, gboard=gboard, rboard=rboard)
            pulse = ka.compute_live_pulse_summary(
                period_name=per or "", board=board, gboard=gboard, rboard=rboard,
                mot_history=self.mot_history_store, masters=act_m, settings=self.settings,
            )

            personal_list, bingos_list, coaching_list = [], [], []
            hof_data, sim_data, pace_data = None, None, None
            self._last_personal_cards.clear()
            self._last_bingos.clear()
            self._last_coaching.clear()

            if act_m and per:
                rev_by_norm = {ka._norm_key(r["name"]): r for r in (rboard.get("rows") or [])}
                bon_map = ka.calculate_master_bonuses(
                    masters=act_m, period_name=per, completed_records=comp_map, prices=self.prices,
                    retention_data=act_ret, new_clients_map=new_map, settings=self.settings, services=self.services,
                )
                for m in act_m:
                    sn = m["short_name"]
                    nk = ka._norm_key(sn)
                    comp = int(comp_map.get(sn, 0) or 0)
                    nc = int(new_map.get(sn, 0) or 0)
                    rv_row = rev_by_norm.get(nk) or {}
                    r_cnt = int(rv_row.get("total") or 0)
                    r_bon = float(rv_row.get("bonus_rub") or 0)
                    ret_v = self.retention_map.get(nk)
                    cid_tg = ka.get_master_tg_chat_id(self.settings, sn, contacts=self.telegram_contacts)

                    card = ka.build_master_personal_card(
                        master_obj=m, period_name=per, completed_rec=comp, new_clients_cnt=nc,
                        prices=self.prices, retention_pct=ret_v, settings=self.settings, services=self.services,
                        prev_metrics=prev_by_norm, prev_period_name=prev_per, history_store=self.history_store,
                        bonus_info=bon_map.get(sn), reviews_count=r_cnt, reviews_bonus=r_bon,
                    )
                    self._last_personal_cards[sn] = card
                    personal_list.append({
                        "master": sn,
                        "kpd": round(float(card["metrics"]["kpd"]), 2) if comp > 0 else None,
                        "completed": comp,
                        "tg_linked": bool(cid_tg),
                        "tg_id": cid_tg or "",
                        "goal_banner": card.get("goal_line") or "",
                        "message": card["message"],
                        "achievements_message": card.get("achievements_message") or card["message"],
                        "money_message": card.get("money_message") or card["message"],
                        "profile_message": card.get("profile_message") or card["message"],
                        "profile_achievements": card.get("profile_achievements") or {},
                    })

                    bingo = ka.evaluate_master_bingo(
                        master_obj=m, period_name=per, completed_rec=comp, prices=self.prices,
                        retention_pct=ret_v, new_clients_cnt=nc, services=self.services,
                        settings=self.settings, reviews_count=r_cnt,
                    )
                    self._last_bingos[sn] = bingo
                    bingos_list.append({
                        "master": sn,
                        "tg_linked": bool(cid_tg),
                        "done_count": bingo["done_count"],
                        "lines_count": bingo["lines_count"],
                        "full_bingo": bingo["full_bingo"],
                        "line_prize": bingo["line_prize"],
                        "full_prize": bingo["full_prize"],
                        "cells": bingo["cells"],
                        "text": ka.format_master_bingo_text(bingo, per, self.settings),
                    })

                    _rr_in_coach = ka.get_red_period_inputs(self.red_races_store, per) if per else {}
                    coach = ka.build_one_on_one_review(
                        master_obj=m, masters=act_m, period_name=per, completed_records=comp_map,
                        prices=self.prices, services=self.services, retention_data=act_ret,
                        history_store=self.history_store, coaching_store=self.coaching_store, settings=self.settings,
                        new_clients_map=new_map, shifts_map=(_rr_in_coach.get("shifts") or {}),
                    )
                    coach["tg_linked"] = bool(cid_tg)
                    coach["text"] = ka.format_one_on_one_text(coach, self.settings)
                    self._last_coaching[sn] = coach
                    coaching_list.append(coach)

                coaching_list.sort(key=lambda x: (0 if x["needs_attention"] else 1, x["kpd"], x["master"].lower()))

                _kpd_rank = {
                    r["name"]: (
                        0 if r.get("kpd") is not None else 1,
                        -float(r.get("kpd") or 0.0),
                        -float(r.get("goods_sum") or 0.0),
                        -float(r.get("dopy_sum") or 0.0),
                        str(r.get("name") or "").lower(),
                    )
                    for r in table_rows
                }
                personal_list.sort(key=lambda x: _kpd_rank.get(x.get("master"), (2, 0.0, 0.0, 0.0, str(x.get("master") or "").lower())))
                bingos_list.sort(key=lambda x: _kpd_rank.get(x.get("master"), (2, 0.0, 0.0, 0.0, str(x.get("master") or "").lower())))
                coaching_list.sort(key=lambda x: _kpd_rank.get(x.get("master"), (2, 0.0, 0.0, 0.0, str(x.get("master") or "").lower())))

                hof_data = ka.build_hall_of_fame(
                    masters=act_m, period_name=per, completed_records=comp_map, prices=self.prices,
                    retention_data=act_ret, services=self.services, history_store=self.history_store,
                    board=board, gboard=gboard, rboard=rboard, settings=self.settings,
                )
                hof_data["text"] = ka.format_hall_of_fame_text(hof_data, self.settings)

                base_sim = ka.simulate_what_if_plan(
                    act_m, per, completed_records=comp_map, prices=self.prices, services=self.services,
                    red_store=self.red_races_store, settings=self.settings,
                )
                tk = self.sim_params["kpd"] if self.sim_params["kpd"] is not None else min(2.0, round(base_sim["cur_kpd"] + 0.15, 2))
                tp = self.sim_params["prem"] if self.sim_params["prem"] is not None else min(40.0, round(base_sim["cur_prem_pct"] + 5.0, 1))
                ts = self.sim_params["sales"] if self.sim_params["sales"] is not None else min(400.0, round(base_sim["cur_sales_kpd"] + 40.0, 0))
                sim_data = ka.simulate_what_if_plan(
                    act_m, per, completed_records=comp_map, prices=self.prices, services=self.services,
                    red_store=self.red_races_store, settings=self.settings,
                    target_kpd=tk, target_prem_pct=tp, target_sales_kpd=ts,
                )
                sim_data["text"] = ka.format_what_if_text(sim_data, self.settings)
                self._last_sim = sim_data

                pace_data = ka.compute_month_pace_forecast(
                    masters=act_m, period_name=per, completed_records=comp_map,
                    prices=self.prices, settings=self.settings, services=self.services,
                )

            avail_pers = set((self.history_store or {}).keys())
            if per and act_m:
                avail_pers.add(per)
            all_mar_periods = sorted(avail_pers, key=ka.parse_period_sort_key)
            sel_mar = [p for p in (self.marathon_cfg.get("periods") or []) if p in all_mar_periods]
            if not sel_mar:
                sel_mar = all_mar_periods[-3:]
                self.marathon_cfg["periods"] = sel_mar
            marathon_data = ka.build_long_marathon_data(
                history_store=self.history_store,
                periods_selected=sel_mar,
                metric=self.marathon_cfg.get("metric", "total_sum"),
                title=self.marathon_cfg.get("title", "Большой марафон сезона"),
                prize=self.marathon_cfg.get("prize", "15 000 ₽ на инструмент"),
                min_months=int(self.marathon_cfg.get("min_months") or 1),
                excluded_staff=self.settings.get("excluded_staff"),
                live_period_name=per if act_m else None,
                live_masters=act_m,
                live_completed=comp_map,
                live_prices=self.prices,
                live_services=self.services,
            ) if sel_mar else None
            if marathon_data:
                marathon_data["text"] = ka.format_long_marathon_text(marathon_data, self.settings)
                marathon_data["all_periods"] = all_mar_periods
            self._last_marathon = marathon_data

            try:
                battle_data = ka.build_branch_battle_data(APP_DIR, period_name=per or None, sort_by=self.battle_sort)
                battle_data["text"] = ka.format_branch_battle_text(battle_data)
            except Exception:
                battle_data = {"rows": [], "text": "", "period_name": per or "", "sort_by": self.battle_sort}
            self._last_battle = battle_data

            yearly_rows = []
            for hp in sorted((self.history_store or {}).keys(), key=ka.parse_period_sort_key):
                pmap = self.history_store.get(hp) or {}
                if not isinstance(pmap, dict) or not pmap:
                    continue
                vals = [v for v in pmap.values() if isinstance(v, dict)]
                hk = [float(v["kpd"]) for v in vals if float(v.get("kpd") or 0) > 0]
                hr = [float(v["retention_pct"]) for v in vals if isinstance(v.get("retention_pct"), (int, float))]
                yearly_rows.append({
                    "period": hp,
                    "short_label": ka.short_period_label(hp),
                    "kpd": round(sum(hk) / len(hk), 2) if hk else 0.0,
                    "dopy_sum": round(sum(float(v.get("dopy_sum") or 0) for v in vals), 0),
                    "goods_sum": round(sum(float(v.get("goods_sum") or 0) for v in vals), 0),
                    "ret_pct": round(sum(hr) / len(hr) * 100.0, 1) if hr else None,
                    "masters_cnt": len(vals),
                })

            kpd_bar_pct = min(100, int(round((avg_kpd / max(0.1, k_good)) * 100))) if avg_kpd > 0 else 0
            thermo_bar_pct = min(100, int(round(thermo["overall_pct"] * 100))) if thermo else 0
            adm_load = (red_data or {}).get("admins", {}).get("load_pct")
            load_bar_pct = min(100, int(round(adm_load))) if adm_load is not None else min(100, int(round((rboard["total_reviews"] / 10.0) * 100)))

            rev_participants = [m["short_name"] for m in act_m]
            for c in (self.telegram_contacts or []):
                if isinstance(c, dict) and c.get("role") == "admin" and c.get("name"):
                    if c["name"] not in rev_participants:
                        rev_participants.append(c["name"])
            for rr in (rboard.get("rows") or []):
                if rr["name"] not in rev_participants:
                    rev_participants.append(rr["name"])

            # Unknown services detection for active period
            unknown_svcs = ka.find_unknown_services_in_masters(
                act_m, self.services, period_name=per, ignored_services=self.settings.get("ignored_services")
            ) if (act_m and per) else []

            # Close-Month validation & status
            cm_missing = [m["short_name"] for m in act_m if int(comp_map.get(m["short_name"], 0) or 0) <= 0] if (act_m and per) else []
            cm_warns = ka.validate_manual_inputs(
                act_m, per, comp_map, new_map, services=self.services, prices=self.prices
            ) if (act_m and per and not cm_missing) else []
            safe_p_cm = re.sub(r"[^\w\-. ]+", "_", per or "").strip()
            exp_xlsx = get_reports_dir(self.settings) / f"КПД сотрудников ({safe_p_cm}).xlsx" if safe_p_cm else None
            cm_xlsx_exists = bool(exp_xlsx and exp_xlsx.is_file())
            cm_managers = [c for c in (self.telegram_contacts or []) if c.get("role") == "manager" and c.get("chat_id")]
            cm_directors = [c for c in (self.telegram_contacts or []) if c.get("role") == "director" and c.get("chat_id")]

            # Reviews raw entries for log modal
            rev_entries = list((((self.reviews_store or {}).get("periods") or {}).get(per or "Текущий месяц") or {}).get("entries") or [])
            today_dt = datetime.datetime.now()
            cal_today_iso = today_dt.strftime("%Y-%m-%d")
            cal_today_label = today_dt.strftime("%d.%m.%Y")
            cal_yest_dt = today_dt.date() - datetime.timedelta(days=1)
            cal_yest_iso = cal_yest_dt.strftime("%Y-%m-%d")
            cal_yest_label = cal_yest_dt.strftime("%d.%m.%Y")
            now_time = today_dt.strftime("%H:%M")

            # Умное определение рабочей даты смены:
            # если пользователь выбрал дату вручную — берём её;
            # иначе после полуночи (00:00–05:59) или если активная игра стартовала вчера,
            # а за новый календарный день ещё 0 записей — автоматически показываем вчерашнюю смену!
            eff_shift_iso = str(self.shift_date or "").strip()
            if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", eff_shift_iso):
                eff_shift_iso = cal_today_iso
                raw_nc_entries = list((((self.new_clients_log_store or {}).get("periods") or {}).get(per or "Текущий месяц") or {}).get("entries") or [])
                has_today_nc = any(str(e.get("date") or "") == cal_today_iso for e in raw_nc_entries)
                has_today_rev = any(ka.review_matches_iso_date(e, cal_today_iso) for e in rev_entries)
                sp_started_yest = False
                if sprint_res and sprint_res.get("active"):
                    st_at = str(((sprint_res.get("sprint") or {}).get("started_at")) or "")
                    if st_at.startswith(cal_yest_label):
                        sp_started_yest = True
                if (not has_today_nc and not has_today_rev) and (today_dt.hour < 6 or sp_started_yest):
                    eff_shift_iso = cal_yest_iso

            today_iso = eff_shift_iso
            today_label = f"{eff_shift_iso[8:10]}.{eff_shift_iso[5:7]}.{eff_shift_iso[0:4]}"

            nc_summary = ka.build_new_clients_log_summary(
                self.new_clients_log_store,
                per or "Текущий месяц",
                masters=act_m,
                new_clients_map=new_map,
                today_iso=today_iso,
            )
            today_reviews = [
                e for e in reversed(rev_entries)
                if ka.review_matches_iso_date(e, today_iso)
            ]

            shift_masters = [m["short_name"] for m in act_m]
            if not shift_masters:
                shift_masters = [
                    c["name"] for c in (self.telegram_contacts or [])
                    if c.get("role") == "master" and c.get("name")
                ]

            focus_services = []
            if diag and diag.get("rows"):
                weak_svcs = [r for r in diag["rows"] if r.get("status") != "ok"] or diag["rows"]
                for r in weak_svcs[:3]:
                    focus_services.append({
                        "name": r.get("short_name") or r.get("service", ""),
                        "full_name": r.get("service", ""),
                        "price": float(r.get("price") or 0),
                        "status": r.get("status", "ok"),
                        "status_clean": r.get("status_clean", ""),
                        "potential_rub": float(r.get("potential_rub") or 0),
                    })

            focus_masters = []
            for mr in sorted(table_rows, key=lambda x: (99 if x.get("kpd") is None else x["kpd"])):
                if mr.get("skipped"):
                    continue
                if mr.get("kpd") is not None and mr["kpd"] < float(self.settings.get("kpd_min_threshold", 1.3)):
                    focus_masters.append({
                        "name": mr["name"],
                        "kpd": mr["kpd"],
                        "dopy_rub": mr.get("dopy_sum", 0),
                        "hint": f"КПД {mr['kpd']:.2f} ниже нормы — предложить гостям доп на записи/оплате",
                    })
                elif float(mr.get("dopy_sum") or 0) <= 0 and int(mr.get("xls_records") or 0) > 0:
                    focus_masters.append({
                        "name": mr["name"],
                        "kpd": mr.get("kpd"),
                        "dopy_rub": 0,
                        "hint": "Пока без доп. услуг — поддержать рекомендацией у кресла",
                    })
                if len(focus_masters) >= 3:
                    break

            evening_summary_text = ka.format_shift_evening_summary_text(
                nc_summary=nc_summary,
                rboard=rboard,
                today_reviews=today_reviews,
                sprint_res=sprint_res,
                thermo=thermo,
                settings=self.settings,
                period_name=per or "Текущий месяц",
                shift_date_iso=today_iso,
            )
            rev_entries_sorted = list(reversed(rev_entries))
            rev_bonus_per = float(((self.reviews_store or {}).get("settings") or {}).get("bonus_per_review") or 0)

            # Backups list (convert Path objects to rich dicts for UI!)
            backups_list = []
            try:
                for bp in ka.list_auto_backups(APP_DIR):
                    try:
                        st_b = bp.stat()
                        dt_s = datetime.datetime.fromtimestamp(st_b.st_mtime).strftime("%d.%m.%Y %H:%M")
                        sz_b = st_b.st_size
                        sz_s = f"{max(1, round(sz_b / 1024))} КБ" if sz_b < 1024 * 1024 else f"{sz_b / (1024 * 1024):.1f} МБ"
                        backups_list.append({
                            "name": bp.name,
                            "path": str(bp),
                            "date_label": dt_s,
                            "size_label": sz_s,
                        })
                    except Exception:
                        continue
            except Exception:
                backups_list = []
            ab_cfg = dict(ka.DEFAULT_AUTO_BACKUP)
            if isinstance(self.settings.get("auto_backup"), dict):
                ab_cfg.update(self.settings["auto_backup"])

            tg_cfg = dict(self.settings.get("telegram") or {})
            bon_cfg = dict(ka.DEFAULT_BONUSES)
            if isinstance(self.settings.get("bonuses"), dict):
                bon_cfg.update(self.settings["bonuses"])

            ch_cfg = ka.normalize_motivation_challenge(self.settings.get("motivation_challenge"))
            red_p_in = ka.get_red_period_inputs(self.red_races_store, per) if per else {}
            red_cfg_full = dict(ka.DEFAULT_RED_RACES_CONFIG)
            if isinstance((self.red_races_store or {}).get("config"), dict):
                red_cfg_full.update(self.red_races_store["config"])

            try:
                local_upd = ka.find_local_update_archive(
                    get_downloads_search_dirs(self.settings),
                    current_version=V3_VERSION,
                    is_frozen=getattr(sys, "frozen", False),
                )
            except Exception:
                local_upd = None

            return {
                "version": V3_VERSION,
                "local_update": local_upd,
                "engine_version": ka.APP_VERSION,
                "salon_name": str(self.settings.get("salon_name") or "").strip(),
                "theme": str(self.ui_prefs.get("theme") or "light"),
                "liquid_wallpaper": str(self.ui_prefs.get("liquid_wallpaper") or "cobalt"),
                "open_after_save": bool(self.settings.get("open_after_save", True)),
                "branches": self.branches_cfg.get("branches") or [],
                "active_branch_id": self.branches_cfg.get("active_id", "default"),
                "active_branch_name": self.active_branch.get("name", "Основной филиал"),
                "files": {
                    "dynamics": os.path.basename(self.dyn_filepath) if self.dyn_filepath else "",
                    "dynamics_fresh": format_freshness(self.dyn_filepath),
                    "retention": os.path.basename(self.ret_filepath) if self.ret_filepath else "",
                    "retention_fresh": format_freshness(self.ret_filepath),
                },
                "periods": self.periods,
                "selected_period": per,
                "thresholds": {"kpd_min": k_min, "kpd_good": k_good},
                "sidebar_meters": [
                    {
                        "label": "КПД салона",
                        "value": f"{avg_kpd:.2f}" if avg_kpd > 0 else "—",
                        "pct": kpd_bar_pct,
                        "tone": "good" if avg_kpd >= k_good else ("bad" if 0 < avg_kpd < k_min else "accent"),
                        "view": "main",
                        "subtab": "",
                        "tip": "КПД салона|Нажмите, чтобы перейти в «Отчёт и КПД» (таблица мастеров и контроль KPI).",
                    },
                    {
                        "label": "Термометр",
                        "value": f"{thermo['current']} / {thermo['max_target']}" if thermo else "—",
                        "pct": thermo_bar_pct,
                        "tone": "accent",
                        "view": "tools",
                        "subtab": "thermo",
                        "tip": "Командный термометр|Нажмите, чтобы открыть шкалу прогресса салона и 3 ступени наград.",
                    },
                    {
                        "label": "Загрузка" if adm_load is not None else "Отзывы 5★",
                        "value": f"{adm_load:.1f}%" if adm_load is not None else f"{rboard['total_reviews']} шт.",
                        "pct": load_bar_pct,
                        "tone": "good" if (adm_load is not None and adm_load >= 85) else "accent",
                        "view": "races" if adm_load is not None else "reports",
                        "subtab": "monday" if adm_load is not None else "reviews",
                        "tip": (
                            "Загрузка филиала|Нажмите, чтобы открыть «Заезды месяца» (зачёт админов и смены из «Заполненности»)."
                            if adm_load is not None
                            else "Отзывы 5★|Нажмите, чтобы открыть «Сводки → Отзывы 5★» (рейтинг и журнал отзывов)."
                        ),
                    },
                ],
                "pulse": pulse,
                "main": {
                    "rows": table_rows,
                    "totals": {
                        "active_count": len(act_m),
                        "xls_records": tot_xls,
                        "completed": tot_comp,
                        "new_clients": tot_new,
                        "dopy_sum": round(tot_dopy, 2),
                        "goods_sum": round(tot_goods, 2),
                        "avg_kpd": avg_kpd,
                        "avg_ret": avg_ret,
                        "kpi_good": kpi_good_cnt,
                        "kpi_ok": kpi_ok_cnt,
                        "kpi_bad": kpi_bad_cnt,
                        "kpi_in_norm": kpi_in_norm_cnt,
                        "kpi_total": kpi_total_cnt,
                        "kpi_pct": kpi_pct,
                    },
                },
                "motivation": {
                    "addons_sort": self.mot_addons_sort,
                    "goods_sort": self.mot_goods_sort,
                    "growth_scope": self.mot_growth_scope,
                    "race_style": self.mot_race_style,
                    "addons": board,
                    "goods": gboard,
                    "growth": diag,
                    "race": race,
                    "reviews": rboard,
                    "reviews_participants": rev_participants,
                    "reviews_platforms": ka.DEFAULT_REVIEWS_PLATFORMS,
                    "thermometer": thermo,
                    "sprint": sprint_res,
                    "sprint_presets": ka.EASY_MONEY_PRESETS,
                    "sales_analysis": self.last_sales_analysis,
                },
                "access": self.get_access_info(),
                "tools": {
                    "personal": personal_list if self.can_access_director() else [],
                    "bingos": bingos_list,
                    "thermometer": thermo,
                    "thermometer_cfg": (self.settings.get("thermometer") or ka.DEFAULT_THERMOMETER_CONFIG),
                    "hof": hof_data,
                    "duels": duels_res,
                    "duels_archive": (((self.mot_history_store or {}).get("duels") or {}).get("archive") or [])[:10],
                    "coaching": coaching_list if self.can_access_director() else [],
                    "simulator": sim_data if self.can_access_director() else None,
                    "a4": {"theme": self.a4_theme, "rules": self.a4_rules},
                    "pace": pace_data,
                    "marathon": marathon_data if self.can_access_director() else None,
                    "marathon_cfg": self.marathon_cfg,
                    "battle": battle_data,
                    "battle_sort": self.battle_sort,
                },
                "red_races": {
                    "data": (
                        red_data
                        if (self.can_access_director() or not isinstance(red_data, dict))
                        else {
                            **red_data,
                            "team_pot": {**(red_data.get("team_pot") or {}), "revenue_actual": None},
                        }
                    ),
                    "summary_text": (
                        ka.format_red_7block_summary_text(red_data, self.settings)
                        if (red_data and self.can_access_director())
                        else ""
                    ),
                    "announce_text": ka.format_red_announcement_text(red_data, self.settings) if red_data else "",
                    "monday_text": ka.format_red_monday_text(red_data, self.settings) if red_data else "",
                },
                "yearly": yearly_rows if self.can_access_director() else [],
                "settings": {
                    "salon_name": self.settings.get("salon_name", ""),
                    "kpd_min_threshold": k_min,
                    "kpd_good_threshold": k_good,
                    "branding": ka.get_branding_config(self.settings),
                    "branding_presets": [{"id": k, "label": v[0], "header_hex": v[1]} for k, v in ka.BRANDING_PRESETS.items()],
                    "report_sheets": {**ka.DEFAULT_REPORT_SHEETS, **(self.settings.get("report_sheets") or {})},
                    "tg_configured": bool(self._get_tg_token() and str((self.settings.get("telegram") or {}).get("chat_id") or "").strip()),
                    "start_on_shift_tab": bool(self.settings.get("start_on_shift_tab", True)),
                },
                "shift": {
                    "today_iso": today_iso,
                    "today_label": today_label,
                    "calendar_today_iso": cal_today_iso,
                    "calendar_today_label": cal_today_label,
                    "calendar_yesterday_iso": cal_yest_iso,
                    "calendar_yesterday_label": cal_yest_label,
                    "is_calendar_today": (today_iso == cal_today_iso),
                    "now_time": now_time,
                    "masters": shift_masters,
                    "new_clients": nc_summary,
                    "today_reviews": today_reviews,
                    "today_reviews_count": len(today_reviews),
                    "focus_services": focus_services,
                    "focus_masters": focus_masters,
                    "evening_summary_text": evening_summary_text,
                },
                "unknown_services": unknown_svcs,
                "services_catalog": list(self.services),
                "close_month": {
                    "active_masters": len(act_m),
                    "missing": cm_missing,
                    "warnings": [w["message"] for w in cm_warns],
                    "xlsx_exists": cm_xlsx_exists,
                    "xlsx_name": exp_xlsx.name if exp_xlsx else "",
                    "managers_count": len(cm_managers),
                    "directors_count": len(cm_directors),
                    "leadership_count": len(cm_managers) + len(cm_directors),
                },
                "challenge_cfg": ch_cfg,
                "challenge_presets": [{"id": pid, "label": plbl} for pid, plbl in ka.BUILTIN_CHALLENGE_PRESETS],
                "reviews_log": rev_entries_sorted,
                "reviews_bonus_per": rev_bonus_per,
                "red_races_edit": {
                    "period_inputs": red_p_in,
                    "config": red_cfg_full,
                },
                "settings_full": {
                    "salon_name": self.settings.get("salon_name", ""),
                    "downloads_dir": str(self.settings.get("downloads_dir") or "").strip(),
                    "effective_downloads_dir": str(get_downloads_dir(self.settings)),
                    "kpd_min_threshold": k_min,
                    "kpd_good_threshold": k_good,
                    "retention_min_threshold_pct": float(self.settings.get("retention_min_threshold_pct", ka.RETENTION_MIN_THRESHOLD_PCT)),
                    "retention_good_threshold_pct": float(self.settings.get("retention_good_threshold_pct", ka.RETENTION_GOOD_THRESHOLD_PCT)),
                    "branding": ka.get_branding_config(self.settings),
                    "branding_presets": [{"id": k, "label": v[0], "header_hex": v[1]} for k, v in ka.BRANDING_PRESETS.items()],
                    "start_on_shift_tab": bool(self.settings.get("start_on_shift_tab", True)),
                    "liquid_wallpaper": str(self.ui_prefs.get("liquid_wallpaper") or "cobalt"),
                    "report_sheets": {**ka.DEFAULT_REPORT_SHEETS, **(self.settings.get("report_sheets") or {})},
                    "security": self.get_access_info(),
                    "telegram": (
                        {"bot_token": "", "chat_id": "", "thread_id": ""}
                        if self.is_pin_locked()
                        else {
                            "bot_token": str(tg_cfg.get("bot_token") or ""),
                            "chat_id": str(tg_cfg.get("chat_id") or ""),
                            "thread_id": str(tg_cfg.get("thread_id") or ""),
                        }
                    ),
                    "telegram_contacts": [] if self.is_pin_locked() else list(self.telegram_contacts or []),
                    "telegram_log": [] if self.is_pin_locked() else list(reversed(ka.load_telegram_log()))[:60],
                    "service_aliases": dict(self.settings.get("service_aliases") or {}),
                    "ignored_services": list(self.settings.get("ignored_services") or []),
                    "bonuses": bon_cfg,
                    "reviews_bonus_per": rev_bonus_per,
                    "excluded_staff": list(self.settings.get("excluded_staff") or []),
                    "auto_backup": ab_cfg,
                    "backups": [] if self.is_pin_locked() else backups_list[:15],
                    "github_repo": str(self.settings.get("github_repo") or ka.DEFAULT_GITHUB_REPO),
                    "telemetry": self._get_telemetry_cfg(),
                    "install_stats": dict(self.install_stats_cache or {}),
                    "developer_name": getattr(ka, "APP_DEVELOPER", "Iman Yanturin"),
                    "developer_tg": getattr(ka, "APP_DEVELOPER_TG", "@imanuil"),
                    "developer_tg_url": getattr(ka, "APP_DEVELOPER_TG_URL", "https://t.me/imanuil"),
                    "donate_url": str(self.settings.get("donate_url") or getattr(ka, "APP_DONATE_URL", "") or "").strip(),
                    "has_error_log": (APP_DIR / "kpd_app_v3_error.log").is_file(),
                    "version_history": ka.format_version_history_text(),
                },
                "guides": {
                    "admin_rhythm": ka.MOTIVATION_ADMIN_RHYTHM,
                    "admin_catalog": [
                        {"id": x[0], "cat": x[1], "name": x[2], "desc": x[3], "when": x[4]}
                        for x in ka.MOTIVATION_GUIDE_CATALOG
                    ],
                    "admin_copy_text": ka.format_admin_onboarding_guide_text(self.settings),
                    "custom_goods_guide": ka.YCLIENTS_CUSTOM_GOODS_GUIDE_TEXT,
                },
            }

    def _get_tg_token(self) -> str:
        tg = self.settings.get("telegram") or {}
        return str(tg.get("bot_token") or "").strip()

    def update_manual(self, payload: dict) -> dict:
        with self._lock:
            per = self.selected_period
            if not per:
                return {"ok": False, "error": "Нет выбранного периода."}
            name = str(payload.get("name") or "").strip()
            field = str(payload.get("field") or "")
            val = payload.get("value")
            if field == "completed":
                p_d = self.completed_store.setdefault(per, {})
                if val is None or str(val).strip() == "":
                    p_d.pop(name, None)
                else:
                    p_d[name] = max(0, int(round(float(str(val).replace(",", ".")))))
                ka.save_completed_records_store(self.completed_store)
            elif field == "new_clients":
                p_d = self.new_clients_store.setdefault(per, {})
                p_d[name] = max(0, int(round(float(str(val or 0).replace(",", ".")))))
                ka.save_new_clients_store(self.new_clients_store)
            elif field == "skipped":
                cur_sk = list(ka.get_skipped_for_period(self.skipped_store, per))
                nk = ka._norm_key(name)
                cur_sk = [x for x in cur_sk if ka._norm_key(x) != nk]
                if bool(val):
                    cur_sk.append(name)
                if cur_sk:
                    self.skipped_store[per] = cur_sk
                else:
                    self.skipped_store.pop(per, None)
                ka.save_skipped_masters_store(self.skipped_store)
            return {"ok": True}

    def paste_column(self, payload: dict) -> dict:
        with self._lock:
            per = self.selected_period
            if not per or not self.masters:
                return {"ok": False, "error": "Сначала загрузите выгрузку .xls"}
            clip = str(payload.get("text") or "")
            col = str(payload.get("col") or "completed")
            start_idx = int(payload.get("start_index") or 0)
            parsed = ka.parse_clipboard_column_numbers(clip)
            if parsed["mode"] == "empty" or not parsed["rows"]:
                return {"ok": False, "error": "В буфере не найдены числа."}

            p_comp = self.completed_store.setdefault(per, {})
            p_new = self.new_clients_store.setdefault(per, {})
            raw_names = [m["short_name"] for m in self.masters if per in (m.get("periods") or {})]
            if self._last_main_order:
                order_idx = {nm: i for i, nm in enumerate(self._last_main_order)}
                names_in_per = sorted(raw_names, key=lambda nm: (order_idx.get(nm, 9999), nm.lower()))
            else:
                names_in_per = raw_names
            skipped_k = {ka._norm_key(x) for x in ka.get_skipped_for_period(self.skipped_store, per)}
            filled = 0

            if parsed["mode"] == "named":
                by_norm = {ka._norm_key(n): n for n in names_in_per}
                for raw_nm, nums in parsed["rows"]:
                    tgt = by_norm.get(ka._norm_key(raw_nm)) or (by_norm.get(ka._norm_key(raw_nm.split()[0])) if raw_nm.split() else None)
                    if not tgt:
                        continue
                    if col == "completed":
                        p_comp[tgt] = nums[0]
                        if len(nums) >= 2:
                            p_new[tgt] = nums[1]
                    else:
                        p_new[tgt] = nums[0]
                    filled += 1
            else:
                ptr = start_idx
                for nums in parsed["rows"]:
                    while ptr < len(names_in_per) and ka._norm_key(names_in_per[ptr]) in skipped_k:
                        ptr += 1
                    if ptr >= len(names_in_per):
                        break
                    tgt = names_in_per[ptr]
                    if col == "completed":
                        p_comp[tgt] = nums[0]
                        if len(nums) >= 2:
                            p_new[tgt] = nums[1]
                    else:
                        p_new[tgt] = nums[0]
                    filled += 1
                    ptr += 1

            ka.save_completed_records_store(self.completed_store)
            ka.save_new_clients_store(self.new_clients_store)
            return {"ok": True, "filled": filled}

    def export_excel(self, kind: str, ask_path: bool = False) -> dict:
        with self._lock:
            per = self.selected_period or "Отчёт"
            safe_p = re.sub(r"[^\w\-. ]+", "_", per).strip()
            eff_rep = get_reports_dir(self.settings)
            act_m, act_ret, comp_map, new_map, _, board, gboard, diag, rboard, _ = self._build_boards_bundle(per)

            default_names = {
                "kpd": f"КПД сотрудников ({safe_p}).xlsx",
                "addons": f"Доска допов ({safe_p}).xlsx",
                "goods": f"Доска товаров ({safe_p}).xlsx",
                "growth": f"Точки роста ({safe_p}).xlsx",
                "reviews": f"Отзывы ({safe_p}).xlsx",
                "yearly": f"Годовая динамика ({safe_p}).xlsx",
                "network": f"Битва филиалов ({safe_p}).xlsx",
            }
            def_name = default_names.get(kind, f"Отчёт ({safe_p}).xlsx")
            if ask_path:
                out_p = _save_file_dialog("Сохранить Excel (.xlsx)", str(eff_rep), def_name, ".xlsx", [("Excel (*.xlsx)", "*.xlsx")], self.webview_window)
                if not out_p:
                    return {"ok": False, "cancelled": True}
            else:
                out_p = str(eff_rep / def_name)

            if kind == "kpd":
                if not act_m:
                    raise ValueError("Сначала загрузите выгрузку «Динамика по сотрудникам (.xls)».")
                prev_per = ka.get_previous_period_name(per)
                prev_raw = (self.history_store or {}).get(prev_per) if prev_per else {}
                prev_by_norm = {ka._norm_key(k): v for k, v in (prev_raw or {}).items() if isinstance(v, dict)}
                ka.build_kpd_workbook(
                    masters=act_m, period_name=per, completed_records=comp_map, prices=self.prices,
                    output_path=out_p, retention_data=act_ret, new_clients_map=new_map,
                    kpd_threshold=self.settings.get("kpd_min_threshold", ka.KPD_MIN_THRESHOLD),
                    retention_threshold_pct=self.settings.get("retention_min_threshold_pct", ka.RETENTION_MIN_THRESHOLD_PCT),
                    kpd_good_threshold=self.settings.get("kpd_good_threshold", ka.KPD_GOOD_THRESHOLD),
                    retention_good_threshold_pct=self.settings.get("retention_good_threshold_pct", ka.RETENTION_GOOD_THRESHOLD_PCT),
                    prev_metrics=prev_by_norm, prev_period_name=prev_per, services=self.services,
                    bonuses_config=self.settings.get("bonuses"), reviews_store=self.reviews_store,
                    new_clients_log_store=self.new_clients_log_store,
                    service_history=self.service_history_store, telegram_contacts=self.telegram_contacts,
                    settings=self.settings, report_sheets_config=self.settings.get("report_sheets"),
                )
                _rr_sh_exp = (ka.get_red_period_inputs(self.red_races_store, per).get("shifts") or {}) if per else {}
                ka.save_period_snapshot(self.history_store, per, act_m, comp_map, self.prices, act_ret, new_map, services=self.services, shifts_map=_rr_sh_exp)
                try:
                    ka.run_auto_backup(APP_DIR, self.settings, reason="report", force=False)
                except Exception:
                    pass
            elif kind == "addons":
                ka.build_addons_board_workbook(board, per, out_p, settings=self.settings)
            elif kind == "goods":
                ka.build_goods_board_workbook(gboard, per, out_p, settings=self.settings)
            elif kind == "growth":
                ka.build_growth_diagnostics_workbook(diag, per, out_p, settings=self.settings)
            elif kind == "reviews":
                ka.build_reviews_board_workbook(rboard, per, out_p, self.settings)
            elif kind == "yearly":
                ka.build_yearly_workbook(self.history_store, output_path=out_p, year_filter="all", settings=self.settings, red_races_store=self.red_races_store)
            elif kind == "network":
                ka.build_network_workbook(APP_DIR, output_path=out_p, period_name=per or None)
            else:
                raise ValueError(f"Неизвестный тип отчёта: {kind}")

            if self.settings.get("open_after_save", True):
                open_file_in_os(out_p)
            return {"ok": True, "path": out_p, "filename": os.path.basename(out_p)}

    def render_preview_png(self, kind: str, master: str = "") -> dict:
        with self._lock:
            per = self.selected_period or "Текущий месяц"
            safe_p = re.sub(r"[^\w\-. ]+", "_", per).strip()
            act_m, act_ret, comp_map, new_map, _, board, gboard, diag, rboard, thermo = self._build_boards_bundle(per)
            token = f"{kind}_{int(datetime.datetime.now().timestamp() * 1000)}"
            out_p = str(self._tmp_dir / f"{token}.png")
            title_s, def_nm = "Карточка PNG", f"{kind} ({safe_p}).png"

            if kind == "summary":
                ka.render_summary_card_png(out_p, per, act_m, comp_map, self.prices, retention_data=act_ret, new_clients_map=new_map, settings=self.settings, services=self.services, history_store=self.history_store)
                title_s, def_nm = f"Итоги месяца — {per}", f"Итоги ({safe_p}).png"
            elif kind == "addons":
                ka.render_addons_board_png(out_p, board, per, settings=self.settings)
                title_s, def_nm = f"Рейтинг допов — {per}", f"Доска допов ({safe_p}).png"
            elif kind == "addons_detail":
                ka.render_addons_detail_matrix_png(out_p, board, per, settings=self.settings)
                title_s, def_nm = f"Детализация допов — {per}", f"Детализация допов ({safe_p}).png"
            elif kind == "goods":
                ka.render_goods_board_png(out_p, gboard, per, settings=self.settings)
                title_s, def_nm = f"Продажи товаров — {per}", f"Доска товаров ({safe_p}).png"
            elif kind == "growth":
                ka.render_growth_diagnostics_png(out_p, diag, per, settings=self.settings)
                title_s, def_nm = f"Точки роста — {per}", f"Точки роста ({safe_p}).png"
            elif kind == "reviews":
                ka.render_reviews_board_png(out_p, rboard, per, self.settings)
                title_s, def_nm = f"Отзывы 5★ — {per}", f"Отзывы ({safe_p}).png"
            elif kind == "sprint":
                sp_act = ((self.mot_history_store or {}).get("sprints") or {}).get("active")
                if not isinstance(sp_act, dict):
                    raise ValueError("Нет активного квеста Easy Money / блица.")
                sres = ka.compute_weekend_sprint_results(sp_act, board=board, gboard=gboard, rboard=rboard, masters=act_m, period_name=per)
                ka.render_weekend_sprint_png(out_p, sres, settings=self.settings)
                title_s, def_nm = sp_act.get("title", "Easy Money"), "Easy_Money.png"
            elif kind == "red_monday":
                rd = ka.build_red_races_data(act_m, per, comp_map, prices=self.prices, services=self.services, retention_data=act_ret, new_clients_map=new_map, history_store=self.history_store, reviews_store=self.reviews_store, telegram_contacts=self.telegram_contacts, red_store=self.red_races_store, settings=self.settings)
                ka.render_red_monday_png(out_p, rd, settings=self.settings)
                title_s, def_nm = f"Заезды месяца — {per}", f"Заезды месяца ({safe_p}).png"
            elif kind == "sales_analysis":
                if not self.last_sales_analysis:
                    raise ValueError("Сначала загрузите выгрузку «Анализ продаж товаров (.xls)».")
                ka.render_sales_analysis_png(out_p, self.last_sales_analysis, per, settings=self.settings)
                title_s, def_nm = f"Разбор полки — {per}", "Разбор_полки.png"
            elif kind == "personal":
                card = self._last_personal_cards.get(master) or (next(iter(self._last_personal_cards.values()), None))
                if not card:
                    raise ValueError("Нет данных для личной карточки мастера.")
                ka.render_master_personal_card_png(out_p, card, per, settings=self.settings)
                title_s, def_nm = f"Личные итоги — {card['master']} ({per})", f"Достижения_{card['master']} ({safe_p}).png"
            elif kind == "bingo":
                bg = self._last_bingos.get(master) or (next(iter(self._last_bingos.values()), None))
                if not bg:
                    raise ValueError("Нет данных для Бинго 3×3.")
                ka.render_master_bingo_png(out_p, bg, per, self.settings)
                title_s, def_nm = f"Бинго 3×3 — {bg['master']} ({per})", f"Бинго_{bg['master']}.png"
            elif kind == "thermo":
                ka.render_team_thermometer_png(out_p, thermo, self.settings)
                title_s, def_nm = f"Командный термометр — {thermo['title']}", "Командный_термометр.png"
            elif kind == "hof":
                hof = ka.build_hall_of_fame(act_m, per, comp_map, self.prices, retention_data=act_ret, services=self.services, history_store=self.history_store, board=board, gboard=gboard, rboard=rboard, settings=self.settings)
                ka.render_hall_of_fame_png(out_p, hof, self.settings)
                title_s, def_nm = f"Аллея славы — {per}", f"Аллея_славы ({safe_p}).png"
            elif kind == "duels":
                dl_act = ((self.mot_history_store or {}).get("duels") or {}).get("active")
                if not isinstance(dl_act, dict):
                    raise ValueError("Нет активных дуэлей / дуэтов.")
                dres = ka.compute_duels_results(dl_act, board=board, gboard=gboard, rboard=rboard)
                ka.render_duels_png(out_p, dres, settings=self.settings)
                title_s, def_nm = dl_act.get("title", "Дуэли"), "Дуэли_недели.png"
            elif kind == "coaching":
                rev = self._last_coaching.get(master) or (next(iter(self._last_coaching.values()), None))
                if not rev:
                    raise ValueError("Нет данных для разбора 1-на-1.")
                ka.render_one_on_one_png(out_p, rev, self.settings)
                title_s, def_nm = f"Разбор 1-на-1 — {rev['master']} ({per})", f"Разбор_1на1_{rev['master']}.png"
            elif kind == "simulator":
                if not self._last_sim:
                    raise ValueError("Симулятор не рассчитан.")
                ka.render_what_if_png(out_p, self._last_sim, self.settings)
                title_s, def_nm = f"Симулятор «Что если» — {per}", f"Симулятор ({safe_p}).png"
            elif kind == "a4":
                sp_act = ((self.mot_history_store or {}).get("sprints") or {}).get("active")
                sres = ka.compute_weekend_sprint_results(sp_act, board=board, gboard=gboard, rboard=rboard, masters=act_m, period_name=per) if isinstance(sp_act, dict) else None
                ka.render_staff_board_a4_png(out_p, per, board=board, gboard=gboard, th=thermo, rboard=rboard, sprint_res=sres, settings=self.settings, theme=self.a4_theme, rules_lines=self.a4_rules)
                title_s, def_nm = f"Лист А4 в стафф — {per}", f"Доска_в_стафф_А4 ({safe_p}).png"
            elif kind == "marathon":
                if not self._last_marathon:
                    raise ValueError("Нет данных для марафона.")
                ka.render_long_marathon_png(out_p, self._last_marathon, self.settings)
                title_s, def_nm = self._last_marathon["title"], "Марафон_сезона.png"
            elif kind == "battle":
                if not self._last_battle:
                    raise ValueError("Нет данных по филиалам.")
                ka.render_branch_battle_png(out_p, self._last_battle, settings=self.settings)
                title_s, def_nm = "Битва филиалов — рейтинг сети", "Битва_филиалов.png"
            elif kind == "challenge_poster":
                ch_c = ka.normalize_motivation_challenge(self.settings.get("motivation_challenge"))
                ka.render_challenge_poster_png(out_p, ch_c, self.services, per, settings=self.settings)
                title_s, def_nm = f"Анонс зарубы — {per}", f"Анонс_зарубы ({safe_p}).png"
            else:
                raise ValueError(f"Неизвестный тип PNG: {kind}")

            b64 = base64.b64encode(Path(out_p).read_bytes()).decode("ascii")
            self._png_cache[token] = {"path": out_p, "title": title_s, "default_name": def_nm}
            return {"ok": True, "token": token, "title": title_s, "data_url": f"data:image/png;base64,{b64}"}

    def copy_png_by_token(self, token: str) -> dict:
        slot = self._png_cache.get(token)
        if not slot:
            return {"ok": False, "error": "Картинка не найдена."}
        ok, msg = copy_image_to_clipboard(slot["path"])
        return {"ok": ok, "message": msg}

    def save_png_by_token(self, token: str) -> dict:
        slot = self._png_cache.get(token)
        if not slot:
            return {"ok": False, "error": "Картинка не найдена."}
        eff_rep = get_reports_dir(self.settings)
        out_p = _save_file_dialog("Сохранить PNG", str(eff_rep), slot["default_name"], ".png", [("PNG (*.png)", "*.png")], self.webview_window)
        if not out_p:
            return {"ok": False, "cancelled": True}
        shutil.copy2(slot["path"], out_p)
        return {"ok": True, "path": out_p, "filename": os.path.basename(out_p)}

    def send_telegram(self, payload: dict) -> dict:
        with self._lock:
            tok = self._get_tg_token()
            tg = self.settings.get("telegram") or {}
            if not tok:
                return {"ok": False, "error": "Не указан токен Telegram-бота (Настройки → Telegram и контакты)."}
            target_mode = payload.get("target", "work")
            master_dm = str(payload.get("master") or "").strip()
            targets = []
            if target_mode == "master" and master_dm:
                cid = ka.get_master_tg_chat_id(self.settings, master_dm, contacts=self.telegram_contacts)
                if not cid:
                    return {"ok": False, "error": f"У мастера «{master_dm}» не привязан Telegram ID."}
                targets = [{"label": master_dm, "chat_id": str(cid), "thread_id": "", "role": "master"}]
            elif target_mode == "admins":
                admins = ka.get_contacts_by_role(self.telegram_contacts, "admin")
                if not admins:
                    return {"ok": False, "error": "Не добавлены контакты с ролью «Администратор» (Настройки → Telegram и контакты)."}
                targets = [
                    {"label": f"Админ: {c['name']}", "chat_id": str(c["chat_id"]).strip(), "thread_id": str(c.get("thread_id") or "").strip(), "role": "admin"}
                    for c in admins if str(c.get("chat_id") or "").strip()
                ]
            else:
                cid = str(tg.get("chat_id") or "").strip()
                tid = str(tg.get("thread_id") or "").strip()
                if not cid:
                    return {"ok": False, "error": "Не указан ID рабочего чата Telegram (Настройки → Telegram и контакты)."}
                targets = [{"label": "Рабочий чат", "chat_id": cid, "thread_id": tid, "role": "work"}]

            text = str(payload.get("text") or "").strip()
            png_path = None
            png_token = payload.get("png_token")
            if png_token and png_token in self._png_cache:
                png_path = self._png_cache[png_token]["path"]
            elif payload.get("png_kind"):
                res_p = self.render_preview_png(payload["png_kind"], master=master_dm)
                if res_p.get("ok"):
                    png_path = self._png_cache[res_p["token"]]["path"]

            res = ka.tg_broadcast_payload(
                bot_token=tok, targets=targets, text=text,
                png_path=png_path, png_caption=str(payload.get("png_caption") or ""),
            )
            sent_list = list(res.get("sent") or []) if isinstance(res, dict) else []
            failed_list = list(res.get("failed") or []) if isinstance(res, dict) else []
            ok_cnt = len(sent_list)
            if ok_cnt > 0:
                try:
                    kind_lbl = str(payload.get("log_kind") or payload.get("png_kind") or ("Личное сообщение" if target_mode == "master" else "Отправка в Telegram")).strip()
                    det_s = "PNG + текст" if (png_path and text) else ("PNG" if png_path else "Текст")
                    ka.append_telegram_log(kind_lbl, self.selected_period or "", sent_list, details=det_s)
                except Exception:
                    pass
            err_msg = ""
            if ok_cnt == 0:
                if failed_list:
                    first_f = failed_list[0]
                    err_msg = f"{first_f[0]}: {first_f[1]}" if isinstance(first_f, (list, tuple)) and len(first_f) >= 2 else str(first_f)
                else:
                    err_msg = "Telegram не принял отправку (пустой текст и изображение)."
            return {"ok": ok_cnt > 0, "sent": ok_cnt, "total": len(targets), "error": err_msg, "details": res}


def build_http_server(ctrl: AnalitikaV3Controller):
    class V3Handler(http.server.BaseHTTPRequestHandler):
        def log_message(self, fmt, *args):
            pass

        def _send_json(self, data: dict, status: int = 200):
            raw = json.dumps(data, ensure_ascii=False, default=str).encode("utf-8")
            self.send_response(status)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(raw)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(raw)

        def _read_json(self) -> dict:
            ln = int(self.headers.get("Content-Length") or 0)
            if ln <= 0:
                return {}
            return json.loads(self.rfile.read(ln).decode("utf-8"))

        def do_GET(self):
            path = urllib.parse.urlparse(self.path).path
            if path == "/api/state":
                try:
                    return self._send_json(ctrl.get_full_state())
                except Exception as e:
                    return self._send_json({"ok": False, "error": str(e), "trace": traceback.format_exc()}, 500)

            if path.startswith("/icons/") and path.endswith(".png"):
                key = path[len("/icons/"):-4]
                if re.fullmatch(r"[a-z0-9_]+", key):
                    cand_cache = APPLE_ICONS_DIR / f"{key}.png"
                    cand_bundle = UI_DIR / "icons" / f"{key}.png"
                    chosen = cand_cache if (cand_cache.is_file() and cand_cache.stat().st_size > 200) else cand_bundle
                    if chosen.is_file():
                        raw = chosen.read_bytes()
                        self.send_response(200)
                        self.send_header("Content-Type", "image/png")
                        self.send_header("Content-Length", str(len(raw)))
                        self.send_header("Cache-Control", "no-cache")
                        self.end_headers()
                        self.wfile.write(raw)
                        return
                self.send_error(404)
                return

            rel = "index.html" if path in ("/", "") else path.lstrip("/")
            if ".." in rel:
                self.send_error(403)
                return
            fpath = UI_DIR / rel
            if not fpath.is_file():
                self.send_error(404)
                return
            mime, _ = mimetypes.guess_type(str(fpath))
            raw = fpath.read_bytes()
            self.send_response(200)
            ct = f"{mime or 'application/octet-stream'}; charset=utf-8" if str(mime or "").startswith("text/") or str(mime or "").endswith("javascript") else (mime or "application/octet-stream")
            self.send_header("Content-Type", ct)
            self.send_header("Content-Length", str(len(raw)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(raw)

        def do_POST(self):
            path = urllib.parse.urlparse(self.path).path
            try:
                body = self._read_json()

                if path == "/api/load-latest":
                    return self._send_json(ctrl.load_latest_from_downloads())

                if path == "/api/browse-file":
                    kind = body.get("kind", "dynamics")
                    dl = str(get_downloads_dir(ctrl.settings))
                    titles = {
                        "dynamics": "Выберите «Динамика по сотрудникам» (.xls)",
                        "retention": "Выберите «Статистика возвращаемости» (.xls)",
                        "occupancy": "Выберите «Заполненность» (.xls / .xlsx)",
                        "sales": "Выберите «Анализ продаж товаров» (.xls / .xlsx)",
                    }
                    fp = _pick_file_dialog(titles.get(kind, "Выберите файл"), dl, [("Excel (*.xls;*.xlsx)", "*.xls *.xlsx"), ("Все файлы", "*.*")], ctrl.webview_window)
                    if not fp:
                        return self._send_json({"ok": False, "cancelled": True})
                    if kind == "dynamics":
                        return self._send_json(ctrl.load_dynamics_file(fp))
                    if kind == "retention":
                        return self._send_json(ctrl.load_retention_file(fp))
                    if kind == "occupancy":
                        occ = ka.parse_occupancy_xls(fp)
                        per = ctrl.selected_period or "Текущий месяц"
                        p_slot = dict((ctrl.red_races_store.get("periods") or {}).get(per) or {})
                        p_slot["shifts"] = {k: int(v) for k, v in occ["shifts_by_master"].items()}
                        p_slot["admin_load_pct"] = occ["salon_occupancy_pct"]
                        p_slot["occupancy_by_master"] = occ["occupancy_by_master"]
                        p_slot["occupancy_admins"] = occ["admins"]
                        p_slot["occupancy_meta"] = {
                            "filename": occ["filename"],
                            "total_scheduled_hours": occ["total_scheduled_hours"],
                            "total_filled_hours": occ["total_filled_hours"],
                            "total_idle_hours": occ["total_idle_hours"],
                            "total_future_records": occ["total_future_records"],
                        }
                        ctrl.red_races_store.setdefault("periods", {})[per] = p_slot
                        ka.save_red_races_store(ctrl.red_races_store)
                        ctrl._sync_shifts_into_history(per, p_slot.get("shifts") or {})
                        return self._send_json({"ok": True, "occupancy": occ})
                    if kind == "sales":
                        sa = ka.parse_sales_analysis_xls(fp)
                        ctrl.last_sales_analysis = sa
                        if body.get("apply_to_races") and sa.get("skus_by_master") and ctrl.selected_period:
                            per = ctrl.selected_period
                            p_slot = dict((ctrl.red_races_store.get("periods") or {}).get(per) or {})
                            p_slot["skus"] = {k: int(v) for k, v in sa["skus_by_master"].items()}
                            if sa.get("has_salon_revenue") and sa.get("salon_revenue_no_tips"):
                                p_slot["revenue_override"] = round(float(sa["salon_revenue_no_tips"]), 0)
                            ctrl.red_races_store.setdefault("periods", {})[per] = p_slot
                            ka.save_red_races_store(ctrl.red_races_store)
                        return self._send_json({"ok": True, "sales": sa})

                if path == "/api/set-period":
                    per = str(body.get("period") or "")
                    if per in ctrl.periods:
                        ctrl.selected_period = per
                    return self._send_json({"ok": True})

                if path == "/api/update-manual":
                    return self._send_json(ctrl.update_manual(body))

                if path == "/api/paste-column":
                    return self._send_json(ctrl.paste_column(body))

                if path == "/api/branch/switch":
                    bid = str(body.get("id") or "")
                    if any(b["id"] == bid for b in ctrl.branches_cfg.get("branches", [])):
                        ctrl.branches_cfg["active_id"] = bid
                        ka.save_branches_config(APP_DIR, ctrl.branches_cfg)
                        ctrl._apply_active_branch()
                        ctrl._apply_filters()
                        return self._send_json({"ok": True})
                    return self._send_json({"ok": False, "error": "Филиал не найден."})

                if path == "/api/branch/create":
                    if not ctrl.can_access_owner():
                        return self._send_json({"ok": False, "pin_required": True, "min_role": "owner", "error": "Создание филиалов доступно только Руководителю."})
                    nm = str(body.get("name") or "").strip()
                    if not nm:
                        return self._send_json({"ok": False, "error": "Введите название филиала."})
                    new_b = ka.create_branch(APP_DIR, nm, clone_from_dir=ka.get_branch_dir(APP_DIR, ctrl.active_branch))
                    ctrl.branches_cfg = ka.load_branches_config(APP_DIR)
                    ctrl.branches_cfg["active_id"] = new_b["id"]
                    ka.save_branches_config(APP_DIR, ctrl.branches_cfg)
                    ctrl._apply_active_branch()
                    ctrl._apply_filters()
                    return self._send_json({"ok": True, "branch": new_b})

                if path == "/api/mot/options":
                    for k_attr, k_in in (("mot_addons_sort", "addons_sort"), ("mot_goods_sort", "goods_sort"), ("mot_growth_scope", "growth_scope"), ("mot_race_style", "race_style")):
                        if k_in in body:
                            setattr(ctrl, k_attr, str(body[k_in]))
                    return self._send_json({"ok": True})

                if path == "/api/mot/copy-text":
                    kind = body.get("kind", "addons")
                    per = ctrl.selected_period or ""
                    act_m, _, comp_map, _, _, board, gboard, diag, rboard, thermo = ctrl._build_boards_bundle(per)
                    txt = ""
                    if kind == "addons" and board:
                        txt = ka.format_addons_board_text(board, per, settings=ctrl.settings, include_breakdown=True)
                    elif kind == "goods" and gboard:
                        txt = ka.format_goods_board_text(gboard, per, settings=ctrl.settings)
                    elif kind == "growth" and diag:
                        txt = ka.format_growth_diagnostics_text(diag, per, settings=ctrl.settings, mode=body.get("mode", "team"))
                    elif kind == "reviews":
                        txt = ka.format_reviews_board_text(rboard, per, settings=ctrl.settings)
                    elif kind == "thermo":
                        txt = ka.format_team_thermometer_text(thermo, ctrl.settings)
                    elif kind == "sprint":
                        sp_act = ((ctrl.mot_history_store or {}).get("sprints") or {}).get("active")
                        if sp_act:
                            sr = ka.compute_weekend_sprint_results(sp_act, board=board, gboard=gboard, rboard=rboard, masters=act_m, period_name=per)
                            txt = ka.format_weekend_sprint_text(sr, settings=ctrl.settings, mode=body.get("mode", "results"))
                    elif kind == "duels":
                        dl_act = ((ctrl.mot_history_store or {}).get("duels") or {}).get("active")
                        if dl_act:
                            dr = ka.compute_duels_results(dl_act, board=board, gboard=gboard, rboard=rboard)
                            txt = ka.format_duels_text(dr, settings=ctrl.settings, mode=body.get("mode", "results"))
                    elif kind == "sales_analysis" and ctrl.last_sales_analysis:
                        txt = ka.format_sales_analysis_text(ctrl.last_sales_analysis, per, settings=ctrl.settings)
                    return self._send_json({"ok": True, "text": txt})

                if path == "/api/reviews/decrement":
                    per = ctrl.selected_period or "Текущий месяц"
                    person = str(body.get("person") or "").strip()
                    if not person:
                        return self._send_json({"ok": False, "error": "Не выбран сотрудник."})
                    ok_d = ka.decrement_person_review(ctrl.reviews_store, per, person)
                    return self._send_json({"ok": bool(ok_d)})

                if path == "/api/new-clients/add":
                    per = ctrl.selected_period or "Текущий месяц"
                    master = str(body.get("master") or "").strip()
                    v_date = str(body.get("date") or "").strip()
                    v_time = str(body.get("time") or "").strip()
                    note = str(body.get("note") or "").strip()
                    if not master:
                        return self._send_json({"ok": False, "error": "Выберите мастера."})
                    ent = ka.add_new_client_log_entry(
                        ctrl.new_clients_log_store,
                        per,
                        master,
                        visit_date=v_date,
                        visit_time=v_time,
                        note=note,
                        new_clients_store=ctrl.new_clients_store,
                    )
                    return self._send_json({"ok": True, "entry": ent})

                if path == "/api/new-clients/decrement":
                    per = ctrl.selected_period or "Текущий месяц"
                    master = str(body.get("master") or "").strip()
                    if not master:
                        return self._send_json({"ok": False, "error": "Выберите мастера."})
                    ok_dec = ka.decrement_master_new_client(
                        ctrl.new_clients_log_store,
                        per,
                        master,
                        new_clients_store=ctrl.new_clients_store,
                    )
                    if not ok_dec:
                        return self._send_json({"ok": False, "error": f"У «{master}» нет записей в журнале новых клиентов за этот период."})
                    return self._send_json({"ok": True})

                if path == "/api/new-clients/delete":
                    per = ctrl.selected_period or "Текущий месяц"
                    eid = str(body.get("id") or "").strip()
                    ok_del, rm_m = ka.delete_new_client_log_entry(
                        ctrl.new_clients_log_store,
                        per,
                        eid,
                        new_clients_store=ctrl.new_clients_store,
                    )
                    return self._send_json({"ok": bool(ok_del), "master": rm_m})

                if path == "/api/new-clients/sync-from-log":
                    per = ctrl.selected_period or "Текущий месяц"
                    cnts = ka.sync_new_clients_table_from_log(ctrl.new_clients_log_store, per, ctrl.new_clients_store)
                    return self._send_json({"ok": True, "counts": cnts})

                if path == "/api/shift/set-date":
                    d_in = str(body.get("date") or "").strip()
                    if d_in and not re.fullmatch(r"\d{4}-\d{2}-\d{2}", d_in):
                        return self._send_json({"ok": False, "error": "Неверный формат даты (ожидается ГГГГ-ММ-ДД)."})
                    ctrl.shift_date = d_in
                    return self._send_json({"ok": True, "date": ctrl.shift_date})

                if path == "/api/shift/send-evening":
                    txt = str(body.get("text") or "").strip()
                    if not txt:
                        return self._send_json({"ok": False, "error": "Текст итога смены пуст."})
                    tg_pl = {"target": "work", "text": txt, "log_kind": "Итог смены"}
                    if bool(body.get("with_game_png", False)):
                        sp_act = ((ctrl.mot_history_store or {}).get("sprints") or {}).get("active")
                        if sp_act:
                            tg_pl["png_kind"] = "sprint"
                            tg_pl["png_caption"] = str(sp_act.get("title") or "Игра смены")
                    return self._send_json(ctrl.send_telegram(tg_pl))

                if path == "/api/reviews/add":
                    per = ctrl.selected_period or "Текущий месяц"
                    person = str(body.get("person") or "").strip()
                    plat = str(body.get("platform") or "Яндекс").strip()
                    comm = str(body.get("comment") or "").strip()
                    is_adm = any(c.get("role") == "admin" and ka._norm_key(c.get("name", "")) == ka._norm_key(person) for c in (ctrl.telegram_contacts or []))
                    role = "admin" if (body.get("role") == "admin" or is_adm) else "master"
                    ka.add_review_entry(ctrl.reviews_store, per, person, role=role, platform=plat, rating=5, comment=comm, review_date=str(body.get("date") or ""))
                    return self._send_json({"ok": True})

                if path == "/api/race/checkpoint":
                    per = ctrl.selected_period
                    _, _, _, _, _, board, gboard, _, _, _ = ctrl._build_boards_bundle(per)
                    ka.save_race_checkpoint(ctrl.mot_history_store, board, gboard)
                    return self._send_json({"ok": True})

                if path == "/api/sprint/roulette":
                    per = ctrl.selected_period
                    _, _, _, _, _, _, _, diag, _, _ = ctrl._build_boards_bundle(per)
                    picked = ka.roll_easy_money_roulette(diag=diag, services=ctrl.services, settings=ctrl.settings, last_title=ctrl.last_roulette_title)
                    ctrl.last_roulette_title = picked["title"]
                    return self._send_json({"ok": True, "picked": {k: v for k, v in picked.items() if k != "pool"}})

                if path == "/api/sprint/start":
                    per = ctrl.selected_period or "Текущий месяц"
                    act_m, _, _, _, _, board, gboard, _, rboard, _ = ctrl._build_boards_bundle(per)
                    sel_svcs = list(body.get("selected_services") or [])
                    kws = [ka._norm_key(k) for k in (body.get("service_keywords") or []) if str(k).strip()]
                    if body.get("metric") == "selected_services" and not sel_svcs:
                        eff_kws = kws or ["воск", "wax"]
                        sel_svcs = [s["name"] for s in ctrl.services if any(k in ka._norm_key(s["name"]) for k in eff_kws)]
                    ka.start_weekend_sprint(
                        ctrl.mot_history_store,
                        title=str(body.get("title") or "Easy Money"),
                        metric=str(body.get("metric") or "dopy_qty"),
                        prize=str(body.get("prize") or ""),
                        period_name=per, board=board, gboard=gboard, rboard=rboard,
                        note=str(body.get("note") or ""),
                        mode=str(body.get("mode") or "easy_personal"),
                        target=float(body.get("target") or 0),
                        selected_services=sel_svcs,
                        masters=act_m,
                    )
                    return self._send_json({"ok": True})

                if path == "/api/sprint/finish":
                    sp_act = ((ctrl.mot_history_store or {}).get("sprints") or {}).get("active")
                    if sp_act:
                        per = ctrl.selected_period or ""
                        act_m, _, _, _, _, board, gboard, _, rboard, _ = ctrl._build_boards_bundle(per)
                        sr = ka.compute_weekend_sprint_results(sp_act, board=board, gboard=gboard, rboard=rboard, masters=act_m, period_name=per)
                        ka.finish_weekend_sprint(ctrl.mot_history_store, sr)
                    return self._send_json({"ok": True})

                if path == "/api/tools/thermo/save":
                    th_cfg = dict(ctrl.settings.get("thermometer") or ka.DEFAULT_THERMOMETER_CONFIG)
                    if "title" in body:
                        th_cfg["title"] = str(body["title"] or "").strip() or "Командная цель месяца"
                    if "metric" in body:
                        th_cfg["metric"] = str(body["metric"])
                    if isinstance(body.get("levels"), list) and len(body["levels"]) == 3:
                        th_cfg["levels"] = [
                            {"target": max(1, int(round(float(str(lv.get("target") or 1).replace(" ", "").replace(",", "."))))), "reward": str(lv.get("reward") or "").strip()}
                            for lv in body["levels"]
                        ]
                    ctrl.settings["thermometer"] = th_cfg
                    ka.save_settings(ctrl.settings)
                    return self._send_json({"ok": True})

                if path == "/api/tools/duels/autopairs":
                    per = ctrl.selected_period or ""
                    _, _, _, _, _, board, gboard, _, rboard, _ = ctrl._build_boards_bundle(per)
                    pairs = ka.auto_generate_duel_pairs(
                        mode=str(body.get("mode") or "duel"),
                        metric=str(body.get("metric") or "dopy_qty"),
                        board=board, gboard=gboard, rboard=rboard,
                    )
                    return self._send_json({"ok": True, "pairs_text": "\n".join(", ".join(g) for g in pairs)})

                if path == "/api/tools/duels/start":
                    per = ctrl.selected_period or "Текущий месяц"
                    _, _, _, _, _, board, gboard, _, rboard, _ = ctrl._build_boards_bundle(per)
                    raw_lines = str(body.get("pairs_text") or "").splitlines()
                    pairs = []
                    for ln in raw_lines:
                        nms = [p.strip() for p in re.split(r"[,;/+|]|\bvs\b", ln, flags=re.IGNORECASE) if p.strip()]
                        if len(nms) >= 2:
                            pairs.append(nms)
                    if not pairs:
                        return self._send_json({"ok": False, "error": "Добавьте хотя бы одну пару из 2 участников."})
                    ka.start_duels_battle(
                        ctrl.mot_history_store,
                        title=str(body.get("title") or "Дуэли недели"),
                        mode=str(body.get("mode") or "duel"),
                        metric=str(body.get("metric") or "dopy_qty"),
                        pairs=pairs,
                        prize=str(body.get("prize") or ""),
                        period_name=per, board=board, gboard=gboard, rboard=rboard,
                        note=str(body.get("note") or ""),
                    )
                    return self._send_json({"ok": True})

                if path == "/api/tools/duels/finish":
                    dl_act = ((ctrl.mot_history_store or {}).get("duels") or {}).get("active")
                    if dl_act:
                        per = ctrl.selected_period or ""
                        _, _, _, _, _, board, gboard, _, rboard, _ = ctrl._build_boards_bundle(per)
                        dr = ka.compute_duels_results(dl_act, board=board, gboard=gboard, rboard=rboard)
                        ka.finish_duels_battle(ctrl.mot_history_store, dr)
                    return self._send_json({"ok": True})

                # --- 3-Role Access Gate (Director / Owner only for confidential & pricing endpoints) ---
                if not ctrl.can_access_director():
                    if path in (
                        "/api/tools/coaching/note/add",
                        "/api/tools/coaching/note/toggle",
                        "/api/tools/coaching/note/delete",
                        "/api/tools/simulator",
                        "/api/yearly/import-xlsx",
                        "/api/services/save",
                        "/api/services/add-unknown",
                        "/api/services/reset-default",
                        "/api/services/rules/save",
                    ):
                        return self._send_json({"ok": False, "pin_required": True, "min_role": "director", "error": "Раздел доступен только Управляющему и Руководителю. Введите PIN-код."})
                    if path == "/api/export/excel" and str(body.get("kind") or "") in ("yearly", "network"):
                        return self._send_json({"ok": False, "pin_required": True, "min_role": "director", "error": "Годовой и сетевой Excel доступны только Управляющему и Руководителю."})
                    if path == "/api/export/docx" and str(body.get("kind") or "") == "summary":
                        return self._send_json({"ok": False, "pin_required": True, "min_role": "director", "error": "7-блочные итоги с выручкой доступны только Управляющему и Руководителю."})
                    if path == "/api/preview/png" and str(body.get("kind") or "") in ("coaching", "personal", "simulator", "marathon"):
                        return self._send_json({"ok": False, "pin_required": True, "min_role": "director", "error": "Эта карточка содержит конфиденциальные показатели и доступна Управляющему / Руководителю."})
                    if path == "/api/telegram/send" and (
                        str(body.get("png_kind") or "") in ("coaching", "personal", "simulator", "marathon")
                        or str(body.get("target") or "") in ("coaching", "personal")
                    ):
                        return self._send_json({"ok": False, "pin_required": True, "min_role": "director", "error": "Отправка личных карточек и 1-на-1 доступна Управляющему и Руководителю."})

                if path == "/api/tools/coaching/note/add":
                    ka.add_coaching_note(
                        ctrl.coaching_store,
                        master_name=str(body.get("master") or ""),
                        period_name=ctrl.selected_period or "",
                        kpd_at_talk=float(body.get("kpd") or 0),
                        agreement_text=str(body.get("text") or ""),
                        due_label=str(body.get("due") or "через 2 недели"),
                    )
                    return self._send_json({"ok": True})

                if path == "/api/tools/coaching/note/toggle":
                    ka.toggle_coaching_note_done(ctrl.coaching_store, str(body.get("id") or ""))
                    return self._send_json({"ok": True})

                if path == "/api/tools/coaching/note/delete":
                    ka.delete_coaching_note(ctrl.coaching_store, str(body.get("id") or ""))
                    return self._send_json({"ok": True})

                if path == "/api/tools/simulator":
                    ctrl.sim_params = {
                        "kpd": float(body["kpd"]) if body.get("kpd") is not None else None,
                        "prem": float(body["prem"]) if body.get("prem") is not None else None,
                        "sales": float(body["sales"]) if body.get("sales") is not None else None,
                    }
                    per = ctrl.selected_period
                    act_m, _, comp_map, _, _ = ctrl._get_active_for_period(per)
                    sim = ka.simulate_what_if_plan(
                        act_m, per, completed_records=comp_map, prices=ctrl.prices, services=ctrl.services,
                        red_store=ctrl.red_races_store, settings=ctrl.settings,
                        target_kpd=ctrl.sim_params["kpd"], target_prem_pct=ctrl.sim_params["prem"], target_sales_kpd=ctrl.sim_params["sales"],
                    )
                    sim["text"] = ka.format_what_if_text(sim, ctrl.settings)
                    ctrl._last_sim = sim
                    return self._send_json({"ok": True, "simulator": sim})

                if path == "/api/tools/a4/config":
                    if "theme" in body:
                        ctrl.a4_theme = "dark" if body["theme"] == "dark" else "light"
                    if isinstance(body.get("rules"), list):
                        clean_r = [str(x).strip() for x in body["rules"] if str(x).strip()][:5]
                        if clean_r:
                            ctrl.a4_rules = clean_r
                    return self._send_json({"ok": True})

                if path == "/api/tools/a4/pdf":
                    if "theme" in body:
                        ctrl.a4_theme = "dark" if body["theme"] == "dark" else "light"
                    if isinstance(body.get("rules"), list):
                        clean_r = [str(x).strip() for x in body["rules"] if str(x).strip()][:5]
                        if clean_r:
                            ctrl.a4_rules = clean_r
                    per = ctrl.selected_period or "Текущий месяц"
                    safe_p = re.sub(r"[^\w\-. ]+", "_", per).strip()
                    eff_rep = get_reports_dir(ctrl.settings)
                    out_pdf = _save_file_dialog("Сохранить лист А4 в PDF", str(eff_rep), f"Доска_в_стафф_А4 ({safe_p}).pdf", ".pdf", [("PDF (*.pdf)", "*.pdf")], ctrl.webview_window)
                    if not out_pdf:
                        return self._send_json({"ok": False, "cancelled": True})
                    act_m, _, _, _, _, board, gboard, _, rboard, thermo = ctrl._build_boards_bundle(per)
                    sp_act = ((ctrl.mot_history_store or {}).get("sprints") or {}).get("active")
                    sres = ka.compute_weekend_sprint_results(sp_act, board=board, gboard=gboard, rboard=rboard, masters=act_m, period_name=per) if isinstance(sp_act, dict) else None
                    ka.export_staff_board_a4_pdf(out_pdf, per, board=board, gboard=gboard, th=thermo, rboard=rboard, sprint_res=sres, settings=ctrl.settings, theme=ctrl.a4_theme, rules_lines=ctrl.a4_rules)
                    if ctrl.settings.get("open_after_save", True):
                        open_file_in_os(out_pdf)
                    return self._send_json({"ok": True, "filename": os.path.basename(out_pdf)})

                if path == "/api/tools/marathon/config":
                    for k in ("periods", "metric", "title", "prize", "min_months"):
                        if k in body:
                            ctrl.marathon_cfg[k] = body[k]
                    return self._send_json({"ok": True})

                if path == "/api/tools/battle/sort":
                    ctrl.battle_sort = str(body.get("sort_by") or "avg_kpd")
                    return self._send_json({"ok": True})

                if path == "/api/tools/weekly/run":
                    per = ctrl.selected_period or ""
                    act_m, act_ret, comp_map, new_map, _, board, gboard, diag, rboard, thermo = ctrl._build_boards_bundle(per)
                    if not act_m or not board:
                        return self._send_json({"ok": False, "error": "Сначала загрузите выгрузку .xls."})
                    sent_cnt = 0
                    errors = []
                    if body.get("send_race"):
                        rc = ka.build_midmonth_race_summary(act_m, per, board, gboard=gboard, diag=diag, completed_records=comp_map, prices=ctrl.prices, services=ctrl.services, settings=ctrl.settings, mot_history=ctrl.mot_history_store, style=ctrl.mot_race_style, include_script=True)
                        r1 = ctrl.send_telegram({"target": "work", "text": rc["team_text"], "png_kind": "addons" if body.get("with_png", True) else ""})
                        if r1.get("ok"): sent_cnt += 1
                        else: errors.append(r1.get("error", "Гонка"))
                    if body.get("send_monday"):
                        rd = ka.build_red_races_data(act_m, per, comp_map, prices=ctrl.prices, services=ctrl.services, retention_data=act_ret, new_clients_map=new_map, history_store=ctrl.history_store, reviews_store=ctrl.reviews_store, telegram_contacts=ctrl.telegram_contacts, red_store=ctrl.red_races_store, diag=diag, settings=ctrl.settings)
                        r2 = ctrl.send_telegram({"target": "work", "text": ka.format_red_monday_text(rd, ctrl.settings), "png_kind": "red_monday" if body.get("with_png", True) else ""})
                        if r2.get("ok"): sent_cnt += 1
                        else: errors.append(r2.get("error", "Заезды"))
                    if body.get("send_thermo"):
                        r3 = ctrl.send_telegram({"target": "work", "text": ka.format_team_thermometer_text(thermo, ctrl.settings), "png_kind": "thermo" if body.get("with_png", True) else ""})
                        if r3.get("ok"): sent_cnt += 1
                        else: errors.append(r3.get("error", "Термометр"))
                    if body.get("send_admin"):
                        rc = ka.build_midmonth_race_summary(act_m, per, board, gboard=gboard, diag=diag, completed_records=comp_map, prices=ctrl.prices, services=ctrl.services, settings=ctrl.settings, mot_history=ctrl.mot_history_store, style=ctrl.mot_race_style, include_script=True)
                        r4 = ctrl.send_telegram({"target": "admins", "text": rc["admin_text"]})
                        if r4.get("ok"): sent_cnt += 1
                        else: errors.append(r4.get("error", "Админам"))
                    if body.get("save_checkpoint") and sent_cnt > 0:
                        ka.save_race_checkpoint(ctrl.mot_history_store, board, gboard)
                    return self._send_json({"ok": sent_cnt > 0, "sent_blocks": sent_cnt, "errors": errors})

                if path == "/api/export/excel":
                    return self._send_json(ctrl.export_excel(str(body.get("kind") or "kpd"), ask_path=bool(body.get("ask_path", False))))

                if path == "/api/export/docx":
                    eff_rep = get_reports_dir(ctrl.settings)
                    per = ctrl.selected_period or "Месяц"
                    safe_p = re.sub(r"[^\w\-. ]+", "_", per).strip()
                    kind = body.get("kind", "summary")
                    def_nm = f"Итоги месяца ({safe_p}).docx" if kind == "summary" else f"Мотивация месяца ({safe_p}).docx"
                    out_p = _save_file_dialog("Сохранить Word (.docx)", str(eff_rep), def_nm, ".docx", [("Word (*.docx)", "*.docx")], ctrl.webview_window)
                    if not out_p:
                        return self._send_json({"ok": False, "cancelled": True})
                    ka.export_text_as_docx(out_p, f"{'Итоги месяца' if kind == 'summary' else 'Мотивация месяца'} — {per}", str(body.get("text") or ""))
                    if ctrl.settings.get("open_after_save", True):
                        open_file_in_os(out_p)
                    return self._send_json({"ok": True, "filename": os.path.basename(out_p)})

                if path == "/api/preview/png":
                    return self._send_json(ctrl.render_preview_png(str(body.get("kind") or "summary"), master=str(body.get("master") or "")))

                if path == "/api/png/copy":
                    return self._send_json(ctrl.copy_png_by_token(str(body.get("token") or "")))

                if path == "/api/png/save":
                    return self._send_json(ctrl.save_png_by_token(str(body.get("token") or "")))

                if path == "/api/telegram/send":
                    return self._send_json(ctrl.send_telegram(body))

                # --- Services & KPD Catalog CRUD ---
                if path == "/api/services/save":
                    raw_list = body.get("services") or []
                    cleaned = []
                    seen_k = set()
                    for item in raw_list:
                        if not isinstance(item, dict) or not str(item.get("name") or "").strip():
                            continue
                        norm_e = ka.normalize_service_entry(item)
                        nk = ka._norm_key(norm_e["name"])
                        if nk in seen_k:
                            continue
                        seen_k.add(nk)
                        cleaned.append(norm_e)
                    if not cleaned:
                        return self._send_json({"ok": False, "error": "Каталог не может быть пустым."})
                    ka.save_services(cleaned)
                    ctrl.services = cleaned
                    ctrl.prices = ka.services_to_prices_dict(cleaned)
                    return self._send_json({"ok": True, "count": len(cleaned)})

                if path == "/api/services/add-unknown":
                    per = ctrl.selected_period
                    act_m, _, _, _, _ = ctrl._get_active_for_period(per)
                    unk = ka.find_unknown_services_in_masters(act_m, ctrl.services, period_name=per, ignored_services=ctrl.settings.get("ignored_services"))
                    if not unk:
                        return self._send_json({"ok": True, "added": 0})
                    new_entries = ka.build_entries_for_unknown_services(
                        unk, xls_path=ctrl.dyn_filepath or None,
                        service_aliases=ctrl.settings.get("service_aliases"),
                        ignored_services=ctrl.settings.get("ignored_services"),
                    )
                    merged = list(ctrl.services) + new_entries
                    ka.save_services(merged)
                    ctrl.services = merged
                    ctrl.prices = ka.services_to_prices_dict(merged)
                    return self._send_json({"ok": True, "added": len(new_entries)})

                if path == "/api/services/reset-default":
                    def_cat = ka.make_default_services_catalog()
                    ka.save_services(def_cat)
                    ctrl.services = def_cat
                    ctrl.prices = ka.services_to_prices_dict(def_cat)
                    return self._send_json({"ok": True, "count": len(def_cat)})

                if path == "/api/services/rules/save":
                    raw_aliases = body.get("service_aliases")
                    raw_ignored = body.get("ignored_services")
                    if isinstance(raw_aliases, dict):
                        clean_al = {}
                        for k, v in raw_aliases.items():
                            ks = " ".join(str(k or "").strip().split())
                            vs = " ".join(str(v or "").strip().split())
                            if ks and vs and ka._norm_key(ks) != ka._norm_key(vs):
                                clean_al[ks] = vs
                        ctrl.settings["service_aliases"] = clean_al
                    if isinstance(raw_ignored, list):
                        seen_ig = set()
                        clean_ig = []
                        for x in raw_ignored:
                            xs = " ".join(str(x or "").strip().split())
                            nk = ka._norm_key(xs)
                            if xs and nk not in seen_ig:
                                seen_ig.add(nk)
                                clean_ig.append(xs)
                        ctrl.settings["ignored_services"] = clean_ig
                    ka.save_settings(ctrl.settings)
                    if ctrl.dyn_filepath and os.path.isfile(ctrl.dyn_filepath):
                        try:
                            ctrl.load_dynamics_file(ctrl.dyn_filepath)
                        except Exception:
                            pass
                    return self._send_json({"ok": True})

                # --- Motivation Challenge Config & Announcement ---
                if path == "/api/challenge/save":
                    ch_new = ka.normalize_motivation_challenge(body)
                    ctrl.settings["motivation_challenge"] = ch_new
                    ctrl.mot_addons_sort = ""
                    ka.save_settings(ctrl.settings)
                    return self._send_json({"ok": True, "challenge": ch_new})

                if path == "/api/challenge/announce-text":
                    ch_c = ka.normalize_motivation_challenge(ctrl.settings.get("motivation_challenge"))
                    txt = ka.format_challenge_announcement_text(
                        ch_c, ctrl.services, ctrl.selected_period or "Текущий месяц",
                        settings=ctrl.settings, tone=str(body.get("tone") or "drive"),
                    )
                    return self._send_json({"ok": True, "text": txt})

                # --- Reviews Delete & Bonus ---
                if path == "/api/reviews/delete":
                    per = ctrl.selected_period or "Текущий месяц"
                    eid = str(body.get("id") or "")
                    ok_del = ka.delete_review_entry(ctrl.reviews_store, per, eid)
                    return self._send_json({"ok": bool(ok_del)})

                # --- Red Races Full Config & Period Inputs Save ---
                if path == "/api/red-races/save":
                    per = ctrl.selected_period or "Текущий месяц"
                    store = ctrl.red_races_store
                    if isinstance(body.get("config"), dict):
                        cfg = dict(ka.DEFAULT_RED_RACES_CONFIG)
                        if isinstance(store.get("config"), dict):
                            cfg.update(store["config"])
                        in_c = body["config"]
                        for sk in ("race_title", "team_pot_perk", "summary_date_label"):
                            if sk in in_c:
                                cfg[sk] = str(in_c[sk] or "").strip()
                        for fk in ("kpd_stop_min", "kpd_tie_delta", "kpd_min_first", "kpd_plan", "prem_min_first_pct", "prem_min_second_pct", "admin_load_target_pct", "admin_prize_each", "assortment_prize", "team_pot_revenue_target", "team_pot_avg_check_target", "team_pot_amount"):
                            if fk in in_c and str(in_c[fk]).strip() != "":
                                cfg[fk] = float(str(in_c[fk]).replace(" ", "").replace(",", "."))
                        if "min_shifts_full_prize" in in_c and str(in_c["min_shifts_full_prize"]).strip() != "":
                            cfg["min_shifts_full_prize"] = max(1, int(round(float(str(in_c["min_shifts_full_prize"]).replace(",", ".")))))
                        if "prem_include_care" in in_c:
                            cfg["prem_include_care"] = bool(in_c["prem_include_care"])
                        store["config"] = cfg

                    if isinstance(body.get("period_inputs"), dict):
                        p_in = body["period_inputs"]
                        prev_p = dict((store.get("periods") or {}).get(per) or {})
                        if isinstance(p_in.get("shifts"), dict):
                            prev_p["shifts"] = {k: max(0, int(round(float(str(v).replace(",", "."))))) for k, v in p_in["shifts"].items() if str(v).strip() != ""}
                        if isinstance(p_in.get("skus"), dict):
                            prev_p["skus"] = {k: max(0, int(round(float(str(v).replace(",", "."))))) for k, v in p_in["skus"].items() if str(v).strip() != ""}
                        if "admin_load_pct" in p_in:
                            raw_ld = str(p_in["admin_load_pct"] or "").strip().replace(",", ".")
                            prev_p["admin_load_pct"] = float(raw_ld) if raw_ld else None
                        if "revenue_override" in p_in:
                            raw_rv = str(p_in["revenue_override"] or "").strip().replace(" ", "").replace(",", ".")
                            prev_p["revenue_override"] = float(raw_rv) if raw_rv else None
                        if "month_comment" in p_in:
                            prev_p["month_comment"] = str(p_in["month_comment"] or "").strip()
                        if "next_month_focus" in p_in:
                            prev_p["next_month_focus"] = str(p_in["next_month_focus"] or "").strip()
                        store.setdefault("periods", {})[per] = prev_p

                    ka.save_red_races_store(store)
                    if per and isinstance((store.get("periods") or {}).get(per), dict):
                        ctrl._sync_shifts_into_history(per, (store["periods"][per]).get("shifts") or {})
                    return self._send_json({"ok": True})

                # --- Yearly History Import from existing .xlsx ---
                if path == "/api/yearly/import-xlsx":
                    rep_dir = get_reports_dir(ctrl.settings)
                    res_imp = ka.import_history_from_reports([rep_dir, APP_DIR], ctrl.history_store, overwrite=False)
                    return self._send_json({"ok": True, "imported": res_imp})

                # --- Close Month / Meeting: Send Full KPD Excel to Managers & Directors (Управляющий) ---
                if path == "/api/close-month/send-managers-excel":
                    per = ctrl.selected_period or ""
                    if not per:
                        return self._send_json({"ok": False, "error": "Нет выбранного периода (сначала загрузите .xls)."})
                    tok = ctrl._get_tg_token()
                    if not tok:
                        return self._send_json({"ok": False, "error": "Не указан токен Telegram-бота (Настройки → Telegram)."})
                    scope = str(body.get("scope") or "all").strip().lower()
                    allowed_roles = {"manager"} if scope == "managers" else ({"director"} if scope == "directors" else {"manager", "director"})
                    recips = [c for c in (ctrl.telegram_contacts or []) if c.get("role") in allowed_roles and c.get("chat_id")]
                    if not recips:
                        role_hint = "«Управляющий»" if scope == "directors" else ("«Руководитель»" if scope == "managers" else "«Руководитель» или «Управляющий»")
                        return self._send_json({"ok": False, "error": f"Не добавлено ни одного контакта с ролью {role_hint} (Настройки → Telegram)."})
                    safe_p = re.sub(r"[^\w\-. ]+", "_", per).strip()
                    xlsx_p = get_reports_dir(ctrl.settings) / f"КПД сотрудников ({safe_p}).xlsx"
                    if not xlsx_p.is_file() or bool(body.get("rebuild", False)):
                        ctrl.export_excel("kpd", ask_path=False)
                    if not xlsx_p.is_file():
                        return self._send_json({"ok": False, "error": "Не удалось сформировать Excel-отчёт КПД."})
                    seen_cids = set()
                    targets = []
                    for c in recips:
                        cid_s = str(c["chat_id"]).strip()
                        if not cid_s or cid_s in seen_cids:
                            continue
                        seen_cids.add(cid_s)
                        r_code = str(c.get("role") or "manager")
                        r_lbl = "Управляющий" if r_code == "director" else "Руководитель"
                        targets.append({
                            "label": f"{r_lbl}: {c['name']}",
                            "chat_id": cid_s,
                            "thread_id": str(c.get("thread_id") or "").strip(),
                            "role": r_code,
                        })
                    salon_nm = str(ctrl.settings.get("salon_name") or "").strip()
                    cap = f"📑 Полный отчёт КПД ({salon_nm}) — {per}" if salon_nm else f"📑 Полный отчёт КПД — {per}"
                    res = ka.tg_broadcast_payload(bot_token=tok, targets=targets, text="", xlsx_path=str(xlsx_p), xlsx_caption=cap)
                    sent_list = list(res.get("sent") or []) if isinstance(res, dict) else []
                    failed_list = list(res.get("failed") or []) if isinstance(res, dict) else []
                    ok_cnt = len(sent_list)
                    if ok_cnt > 0:
                        try:
                            log_t = "Excel управляющему" if scope == "directors" else "Excel руководству и управляющему"
                            ka.append_telegram_log(log_t, per, sent_list, details=xlsx_p.name)
                        except Exception:
                            pass
                    err_msg = ""
                    if ok_cnt == 0 and failed_list:
                        first_f = failed_list[0]
                        err_msg = f"{first_f[0]}: {first_f[1]}" if isinstance(first_f, (list, tuple)) and len(first_f) >= 2 else str(first_f)
                    return self._send_json({
                        "ok": ok_cnt > 0,
                        "sent": ok_cnt,
                        "total": len(targets),
                        "error": err_msg,
                        "recipients": [t["label"] for t in targets],
                    })

                # --- 3-Role PIN Security Management (Admin / Director / Owner) ---
                if path == "/api/security/unlock":
                    pin_in = str(body.get("pin") or "").strip()
                    sec = ctrl.settings.get("security") or {}
                    if not ctrl.is_pin_enabled():
                        ctrl.active_role = "owner"
                        return self._send_json({"ok": True, "role": "owner", "role_label": "Руководитель"})
                    if ka.verify_pin(pin_in, sec.get("pin_salt", ""), sec.get("pin_hash", "")):
                        ctrl.active_role = "owner"
                        return self._send_json({"ok": True, "role": "owner", "role_label": "Руководитель"})
                    if ctrl.is_director_pin_enabled() and ka.verify_pin(
                        pin_in, sec.get("director_pin_salt", ""), sec.get("director_pin_hash", "")
                    ):
                        ctrl.active_role = "director"
                        return self._send_json({"ok": True, "role": "director", "role_label": "Управляющий"})
                    return self._send_json({"ok": False, "error": "Неверный PIN-код."})

                if path == "/api/security/lock":
                    ctrl.active_role = "admin"
                    return self._send_json({"ok": True, "role": ctrl.get_effective_role()})

                if path == "/api/security/set-pin":
                    new_pin = str(body.get("new_pin") or "").strip()
                    old_pin = str(body.get("old_pin") or "").strip()
                    if len(new_pin) < 4 or len(new_pin) > 12:
                        return self._send_json({"ok": False, "error": "PIN-код должен содержать от 4 до 12 символов."})
                    sec_cur = dict(ka.DEFAULT_SECURITY)
                    sec_cur.update(ctrl.settings.get("security") or {})
                    if ctrl.is_pin_enabled():
                        if not ctrl.can_access_owner() and not ka.verify_pin(old_pin, sec_cur.get("pin_salt", ""), sec_cur.get("pin_hash", "")):
                            return self._send_json({"ok": False, "pin_required": True, "min_role": "owner", "error": "Сначала войдите как Руководитель или введите текущий PIN Руководителя."})
                    if ctrl.is_director_pin_enabled() and ka.verify_pin(new_pin, sec_cur.get("director_pin_salt", ""), sec_cur.get("director_pin_hash", "")):
                        return self._send_json({"ok": False, "error": "PIN Руководителя должен отличаться от PIN Управляющего."})
                    salt_hex, hash_hex = ka.hash_pin(new_pin)
                    sec_cur.update({"pin_enabled": True, "pin_salt": salt_hex, "pin_hash": hash_hex})
                    ctrl.settings["security"] = sec_cur
                    ka.save_settings(ctrl.settings)
                    ctrl.active_role = "owner"
                    return self._send_json({"ok": True, "role": "owner"})

                if path == "/api/security/set-director-pin":
                    if not ctrl.is_pin_enabled():
                        return self._send_json({"ok": False, "error": "Сначала установите главный PIN Руководителя."})
                    if not ctrl.can_access_owner():
                        return self._send_json({"ok": False, "pin_required": True, "min_role": "owner", "error": "Настраивать PIN Управляющего может только Руководитель."})
                    new_pin = str(body.get("new_pin") or "").strip()
                    if len(new_pin) < 4 or len(new_pin) > 12:
                        return self._send_json({"ok": False, "error": "PIN-код Управляющего должен содержать от 4 до 12 символов."})
                    sec_cur = dict(ka.DEFAULT_SECURITY)
                    sec_cur.update(ctrl.settings.get("security") or {})
                    if ka.verify_pin(new_pin, sec_cur.get("pin_salt", ""), sec_cur.get("pin_hash", "")):
                        return self._send_json({"ok": False, "error": "PIN Управляющего должен отличаться от PIN Руководителя."})
                    salt_hex, hash_hex = ka.hash_pin(new_pin)
                    sec_cur.update({"director_pin_enabled": True, "director_pin_salt": salt_hex, "director_pin_hash": hash_hex})
                    ctrl.settings["security"] = sec_cur
                    ka.save_settings(ctrl.settings)
                    return self._send_json({"ok": True})

                if path == "/api/security/disable-director-pin":
                    if not ctrl.can_access_owner():
                        return self._send_json({"ok": False, "pin_required": True, "min_role": "owner", "error": "Отключить PIN Управляющего может только Руководитель."})
                    sec_cur = dict(ka.DEFAULT_SECURITY)
                    sec_cur.update(ctrl.settings.get("security") or {})
                    sec_cur.update({"director_pin_enabled": False, "director_pin_salt": "", "director_pin_hash": ""})
                    ctrl.settings["security"] = sec_cur
                    ka.save_settings(ctrl.settings)
                    return self._send_json({"ok": True})

                if path == "/api/security/disable-pin":
                    pin_in = str(body.get("pin") or "").strip()
                    if ctrl.is_pin_enabled():
                        sec_cur = ctrl.settings.get("security") or {}
                        if not ka.verify_pin(pin_in, sec_cur.get("pin_salt", ""), sec_cur.get("pin_hash", "")):
                            return self._send_json({"ok": False, "error": "Для отключения защиты введите верный PIN Руководителя."})
                    ctrl.settings["security"] = dict(ka.DEFAULT_SECURITY)
                    ka.save_settings(ctrl.settings)
                    ctrl.active_role = "admin"
                    return self._send_json({"ok": True})

                # --- PIN Gate for Telegram Config/Contacts & Backups ---
                if path in (
                    "/api/telegram/save-config",
                    "/api/telegram/check-bot",
                    "/api/telegram/discover",
                    "/api/telegram/test",
                    "/api/telegram/contact/upsert",
                    "/api/telegram/contact/delete",
                    "/api/telegram/contact/role",
                    "/api/telegram/log/clear",
                    "/api/backup/create",
                    "/api/backup/restore",
                ) and ctrl.is_pin_locked():
                    return self._send_json({"ok": False, "pin_required": True, "error": "Раздел защищён PIN-кодом. Разблокируйте доступ."})

                # --- Telegram Bot & Contacts Management ---
                if path == "/api/telegram/save-config":
                    tg = dict(ctrl.settings.get("telegram") or {})
                    tg["bot_token"] = str(body.get("bot_token") or "").strip()
                    tg["chat_id"] = str(body.get("chat_id") or "").strip()
                    tg["thread_id"] = str(body.get("thread_id") or "").strip()
                    ctrl.settings["telegram"] = tg
                    ka.save_settings(ctrl.settings)
                    return self._send_json({"ok": True})

                if path == "/api/telegram/check-bot":
                    _rt = str(body.get("bot_token") or "").strip()
                    tok = ctrl._get_tg_token() if (not _rt or "•" in _rt) else _rt
                    if not tok:
                        return self._send_json({"ok": False, "error": "Токен бота не указан."})
                    info = ka.tg_check_bot(tok)
                    return self._send_json({"ok": True, **(info if isinstance(info, dict) else {})})

                if path == "/api/telegram/discover":
                    _rt = str(body.get("bot_token") or "").strip()
                    tok = ctrl._get_tg_token() if (not _rt or "•" in _rt) else _rt
                    chats = ka.tg_discover_chats(tok)
                    return self._send_json({"ok": True, "chats": chats})

                if path == "/api/telegram/test":
                    raw_tok = str(body.get("bot_token") or "").strip()
                    tok = ctrl._get_tg_token() if (not raw_tok or "•" in raw_tok) else raw_tok
                    cid = str(body.get("chat_id") or (ctrl.settings.get("telegram") or {}).get("chat_id") or "").strip()
                    tid = str(body.get("thread_id") or (ctrl.settings.get("telegram") or {}).get("thread_id") or "").strip()
                    contact_name = str(body.get("contact_name") or "").strip()
                    if not tok:
                        return self._send_json({"ok": False, "error": "Токен бота не задан."})
                    if not cid:
                        return self._send_json({"ok": False, "error": "Не указан Chat ID."})
                    salon_nm = str(ctrl.settings.get("salon_name") or "").strip()
                    if contact_name:
                        hdr = f" ({salon_nm})" if salon_nm else ""
                        msg = f"🔔 Тестовое сообщение из Аналитики{hdr} для {contact_name} — личный Telegram ID подключён корректно."
                        res_t = ka.tg_send_message(tok, cid, msg)
                        if isinstance(res_t, list) and res_t and isinstance(res_t[0], dict):
                            return self._send_json({"ok": bool(res_t[0].get("ok", True)), "result": res_t[0]})
                        return self._send_json(res_t if isinstance(res_t, dict) else {"ok": bool(res_t)})
                    return self._send_json(ka.tg_send_test(tok, cid, thread_id=tid, salon_name=salon_nm))

                if path == "/api/telegram/contact/upsert":
                    nm = str(body.get("name") or "").strip()
                    role = str(body.get("role") or "master").strip()
                    cid = str(body.get("chat_id") or "").strip()
                    if not nm or not cid:
                        return self._send_json({"ok": False, "error": "Укажите имя и Telegram Chat ID."})
                    ctrl.telegram_contacts = ka.upsert_telegram_contact(ctrl.telegram_contacts, nm, role, cid, settings=ctrl.settings)
                    return self._send_json({"ok": True})

                if path == "/api/telegram/contact/delete":
                    nm = str(body.get("name") or "").strip()
                    role = str(body.get("role") or "master").strip()
                    ctrl.telegram_contacts = ka.remove_telegram_contact(ctrl.telegram_contacts, nm, role, settings=ctrl.settings)
                    return self._send_json({"ok": True})

                if path == "/api/telegram/contact/role":
                    nm = str(body.get("name") or "").strip()
                    old_r = str(body.get("old_role") or "master").strip()
                    new_r = str(body.get("new_role") or "master").strip()
                    ctrl.telegram_contacts = ka.change_telegram_contact_role(ctrl.telegram_contacts, nm, old_r, new_r, settings=ctrl.settings)
                    return self._send_json({"ok": True})

                if path == "/api/telegram/log/clear":
                    ka.save_telegram_log([])
                    return self._send_json({"ok": True})

                # --- Custom Downloads Folder Picker ---
                if path == "/api/settings/pick-downloads":
                    cur_dl = str(get_downloads_dir(ctrl.settings))
                    folder = _pick_folder_dialog("Выберите папку «Загрузки» с выгрузками YCLIENTS", cur_dl, ctrl.webview_window)
                    if not folder:
                        return self._send_json({"ok": False, "cancelled": True})
                    ctrl.settings["downloads_dir"] = folder
                    ka.save_settings(ctrl.settings)
                    return self._send_json({"ok": True, "downloads_dir": folder})

                # --- Branding Logo Picker ---
                if path == "/api/branding/pick-logo":
                    fp = _pick_file_dialog("Выберите логотип (PNG / JPG)", str(APP_DIR), [("Изображения (*.png;*.jpg;*.jpeg)", "*.png *.jpg *.jpeg"), ("Все файлы", "*.*")], ctrl.webview_window)
                    if not fp:
                        return self._send_json({"ok": False, "cancelled": True})
                    br = dict(ka.get_branding_config(ctrl.settings))
                    br["logo_path"] = fp
                    ctrl.settings["branding"] = br
                    ka.save_settings(ctrl.settings)
                    return self._send_json({"ok": True, "logo_path": fp})

                # --- Backups & GitHub Update Check ---
                if path == "/api/backup/create":
                    ts = datetime.datetime.now().strftime("%Y-%m-%d_%H-%M")
                    out_z = str(body.get("out_path") or "").strip()
                    if not out_z:
                        out_z = _save_file_dialog("Сохранить бэкап (.zip)", str(ka.get_backups_dir(APP_DIR, create=True)), f"Analitika_Backup_{ts}.zip", ".zip", [("ZIP (*.zip)", "*.zip")], ctrl.webview_window)
                    if not out_z:
                        return self._send_json({"ok": False, "cancelled": True})
                    files_inc = ka.create_backup_zip(
                        out_z,
                        APP_DIR,
                        include_reports=bool(body.get("include_reports", False)),
                        reports_dir=get_reports_dir(ctrl.settings),
                        include_secrets=bool(body.get("include_secrets", False)),
                    )
                    return self._send_json({"ok": True, "filename": os.path.basename(out_z), "count": len(files_inc)})

                if path == "/api/backup/restore":
                    zp = str(body.get("path") or "").strip()
                    if not zp:
                        zp = _pick_file_dialog("Выберите файл бэкапа (.zip)", str(ka.get_backups_dir(APP_DIR)), [("ZIP (*.zip)", "*.zip")], ctrl.webview_window)
                    if not zp:
                        return self._send_json({"ok": False, "cancelled": True})
                    restored = ka.restore_backup_zip(zp, APP_DIR, reports_dir=get_reports_dir(ctrl.settings))
                    ctrl.ui_prefs = load_global_ui_prefs()
                    ctrl.branches_cfg = ka.load_branches_config(APP_DIR)
                    ctrl._apply_active_branch()
                    ctrl._apply_filters()
                    return self._send_json({"ok": True, "count": len(restored)})

                if path == "/api/stats/refresh":
                    st_res = ctrl.refresh_install_stats(send_ping=bool(body.get("ping", True)))
                    return self._send_json({"ok": True, "stats": st_res})

                if path == "/api/stats/config":
                    t_cfg = ctrl._get_telemetry_cfg()
                    if "enabled" in body:
                        t_cfg["enabled"] = bool(body["enabled"])
                    if "endpoint" in body:
                        ep = str(body["endpoint"] or "").strip().rstrip("/")
                        if ep and not ep.startswith(("http://", "https://")):
                            ep = "https://" + ep
                        t_cfg["endpoint"] = ep or ka.DEFAULT_TELEMETRY_URL
                    ctrl.settings["telemetry"] = t_cfg
                    ka.save_settings(ctrl.settings)
                    st_res = ctrl.refresh_install_stats(send_ping=bool(t_cfg.get("enabled", True)))
                    return self._send_json({"ok": True, "telemetry": t_cfg, "stats": st_res})

                if path == "/api/update/check":
                    repo = str(body.get("github_repo") or ctrl.settings.get("github_repo") or ka.DEFAULT_GITHUB_REPO).strip()
                    res_u = ka.check_github_update(repo, current_version=V3_VERSION, is_frozen=getattr(sys, "frozen", False))
                    return self._send_json({"ok": True, "update": res_u})

                if path == "/api/update/install":
                    dl_url = str(body.get("download_url") or "").strip()
                    asset_type = str(body.get("asset_type") or "zip").strip()
                    asset_name = str(body.get("asset_name") or "update.zip").strip()
                    if not dl_url:
                        repo = str(ctrl.settings.get("github_repo") or ka.DEFAULT_GITHUB_REPO).strip()
                        info_u = ka.check_github_update(repo, current_version=V3_VERSION, is_frozen=getattr(sys, "frozen", False))
                        dl_url = str(info_u.get("download_url") or "").strip()
                        asset_type = str(info_u.get("asset_type") or "zip").strip()
                        asset_name = str(info_u.get("asset_name") or "update.zip").strip()
                    if not dl_url:
                        return self._send_json({"ok": False, "error": "В релизе GitHub не найден файл обновления для скачивания."})

                    # Автобэкап баз перед обновлением (на всякий случай)
                    try:
                        ka.run_auto_backup(APP_DIR, ctrl.settings, reason="pre_update", force=True)
                    except Exception:
                        pass

                    tmp_dl = ctrl._tmp_dir / re.sub(r"[^\w\-.]+", "_", asset_name or "update.zip")
                    ka.download_update_file(dl_url, tmp_dl)

                    if getattr(sys, "frozen", False):
                        bat_p = ka.prepare_exe_update_script(tmp_dl, Path(sys.executable), asset_type=asset_type or "exe")
                        subprocess.Popen(["cmd.exe", "/c", str(bat_p)], cwd=str(APP_DIR), creationflags=0x08000000 if sys.platform.startswith("win") else 0)
                        def _delayed_exit():
                            import time as _t
                            _t.sleep(0.6)
                            if ctrl.webview_window is not None:
                                try:
                                    ctrl.webview_window.destroy()
                                except Exception:
                                    pass
                            os._exit(0)
                        threading.Thread(target=_delayed_exit, daemon=True).start()
                        return self._send_json({"ok": True, "mode": "exe", "restarting": True})

                    updated = ka.apply_zip_update_py(tmp_dl, APP_DIR)
                    return self._send_json({"ok": True, "mode": "py", "updated": updated, "count": len(updated)})

                if path == "/api/update/install-file":
                    fp = str(body.get("path") or "").strip()
                    if not fp:
                        dl_init = str(get_downloads_dir(ctrl.settings))
                        if getattr(sys, "frozen", False):
                            ft = [("Обновление (*.zip;*.exe)", "*.zip *.exe"), ("ZIP-архив (*.zip)", "*.zip"), ("Все файлы", "*.*")]
                            dlg_title = "Выберите файл обновления (.zip или .exe)"
                        else:
                            ft = [("Архив обновления (*.zip)", "*.zip"), ("Все файлы", "*.*")]
                            dlg_title = "Выберите архив обновления Analitika_YCLIENTS (.zip)"
                        fp = _pick_file_dialog(dlg_title, dl_init, ft, ctrl.webview_window)
                    if not fp:
                        return self._send_json({"ok": False, "cancelled": True})
                    src_path = Path(fp)
                    if not src_path.is_file():
                        return self._send_json({"ok": False, "error": f"Файл не найден: {fp}"})

                    # Автобэкап всех .json-баз перед установкой обновления
                    try:
                        ka.run_auto_backup(APP_DIR, ctrl.settings, reason="pre_update", force=True)
                    except Exception:
                        pass

                    low_ext = src_path.suffix.lower()
                    if getattr(sys, "frozen", False):
                        if low_ext not in (".exe", ".zip"):
                            return self._send_json({"ok": False, "error": "Для .exe-версии выберите файл .exe или .zip с приложением."})
                        atype = "zip_exe" if low_ext == ".zip" else "exe"
                        bat_p = ka.prepare_exe_update_script(src_path, Path(sys.executable), asset_type=atype)
                        subprocess.Popen(["cmd.exe", "/c", str(bat_p)], cwd=str(APP_DIR), creationflags=0x08000000 if sys.platform.startswith("win") else 0)
                        def _delayed_exit_file():
                            import time as _t
                            _t.sleep(0.6)
                            if ctrl.webview_window is not None:
                                try:
                                    ctrl.webview_window.destroy()
                                except Exception:
                                    pass
                            os._exit(0)
                        threading.Thread(target=_delayed_exit_file, daemon=True).start()
                        return self._send_json({"ok": True, "mode": "exe", "restarting": True, "filename": src_path.name})

                    if low_ext != ".zip":
                        return self._send_json({"ok": False, "error": "Выберите ZIP-архив обновления (например, Analitika_YCLIENTS_v3.x.x.zip)."})

                    updated = ka.apply_zip_update_py(src_path, APP_DIR)
                    return self._send_json({
                        "ok": True,
                        "mode": "py",
                        "filename": src_path.name,
                        "updated": updated,
                        "count": len(updated),
                    })

                if path == "/api/app/restart":
                    def _do_restart():
                        import time as _t
                        _t.sleep(0.35)
                        try:
                            if getattr(sys, "frozen", False):
                                subprocess.Popen([sys.executable], cwd=str(APP_DIR))
                            else:
                                py_path = Path(sys.executable)
                                pyw = py_path.with_name("pythonw.exe")
                                exe = str(pyw) if (sys.platform.startswith("win") and pyw.is_file()) else sys.executable
                                subprocess.Popen([exe, str(APP_DIR / "kpd_app_v3.py")], cwd=str(APP_DIR))
                        except Exception:
                            pass
                        if ctrl.webview_window is not None:
                            try:
                                ctrl.webview_window.destroy()
                            except Exception:
                                pass
                        os._exit(0)
                    threading.Thread(target=_do_restart, daemon=True).start()
                    return self._send_json({"ok": True})

                if path == "/api/settings/save":
                    if not ctrl.can_access_director():
                        for _rk in ("kpd_min_threshold", "kpd_good_threshold", "retention_min_threshold_pct", "retention_good_threshold_pct", "bonuses", "reviews_bonus_per"):
                            if _rk in body:
                                return self._send_json({"ok": False, "pin_required": True, "min_role": "director", "error": "Изменение порогов KPI и премий доступно Управляющему и Руководителю."})
                    if not ctrl.can_access_owner():
                        for _ok in ("auto_backup", "excluded_staff"):
                            if _ok in body:
                                return self._send_json({"ok": False, "pin_required": True, "min_role": "owner", "error": "Этот параметр настроек доступен только Руководителю."})
                    if "salon_name" in body:
                        ctrl.settings["salon_name"] = str(body["salon_name"] or "").strip()
                    if "downloads_dir" in body:
                        ctrl.settings["downloads_dir"] = str(body["downloads_dir"] or "").strip()
                    if "start_on_shift_tab" in body:
                        ctrl.settings["start_on_shift_tab"] = bool(body["start_on_shift_tab"])
                    ui_prefs_changed = False
                    if "theme" in body:
                        th_val = "dark" if str(body["theme"]).strip().lower() == "dark" else "light"
                        ctrl.ui_prefs["theme"] = th_val
                        ctrl.settings["theme"] = th_val
                        ctrl.settings["ui_theme"] = th_val
                        ui_prefs_changed = True
                    if "liquid_wallpaper" in body:
                        wp = str(body["liquid_wallpaper"] or "cobalt").strip().lower()
                        if wp in VALID_WALLPAPERS:
                            ctrl.ui_prefs["liquid_wallpaper"] = wp
                            ctrl.settings["liquid_wallpaper"] = wp
                            ui_prefs_changed = True
                    if ui_prefs_changed:
                        save_global_ui_prefs(ctrl.ui_prefs)
                    if "open_after_save" in body:
                        ctrl.settings["open_after_save"] = bool(body["open_after_save"])
                    if "kpd_min_threshold" in body:
                        ctrl.settings["kpd_min_threshold"] = round(float(body["kpd_min_threshold"]), 2)
                    if "kpd_good_threshold" in body:
                        ctrl.settings["kpd_good_threshold"] = round(float(body["kpd_good_threshold"]), 2)
                    if "brand_preset" in body and body["brand_preset"] in ka.BRANDING_PRESETS:
                        p_code = body["brand_preset"]
                        _, h_hex, c_hex = ka.BRANDING_PRESETS[p_code]
                        br = dict(ka.get_branding_config(ctrl.settings))
                        br.update({"preset": p_code, "header_hex": h_hex, "canvas_hex": c_hex})
                        ctrl.settings["branding"] = br
                    if isinstance(body.get("report_sheets"), dict):
                        rs = dict(ka.DEFAULT_REPORT_SHEETS)
                        rs.update({k: bool(v) for k, v in body["report_sheets"].items() if k in rs})
                        ctrl.settings["report_sheets"] = rs
                    if "retention_min_threshold_pct" in body:
                        ctrl.settings["retention_min_threshold_pct"] = round(float(body["retention_min_threshold_pct"]), 1)
                    if "retention_good_threshold_pct" in body:
                        ctrl.settings["retention_good_threshold_pct"] = round(float(body["retention_good_threshold_pct"]), 1)
                    if "brand_tagline" in body or "brand_logo_path" in body:
                        br = dict(ka.get_branding_config(ctrl.settings))
                        if "brand_tagline" in body:
                            br["tagline"] = str(body["brand_tagline"] or "").strip()
                        if "brand_logo_path" in body:
                            br["logo_path"] = str(body["brand_logo_path"] or "").strip()
                        ctrl.settings["branding"] = br
                    if isinstance(body.get("bonuses"), dict):
                        bon = dict(ka.DEFAULT_BONUSES)
                        if isinstance(ctrl.settings.get("bonuses"), dict):
                            bon.update(ctrl.settings["bonuses"])
                        for bk, bv in body["bonuses"].items():
                            if bk in bon:
                                if isinstance(bon[bk], bool):
                                    bon[bk] = bool(bv)
                                else:
                                    bon[bk] = float(str(bv or 0).replace(" ", "").replace(",", "."))
                        ctrl.settings["bonuses"] = bon
                    if "reviews_bonus_per" in body:
                        ctrl.reviews_store.setdefault("settings", {})["bonus_per_review"] = max(0.0, float(str(body["reviews_bonus_per"] or 0).replace(" ", "").replace(",", ".")))
                        ka.save_reviews_store(ctrl.reviews_store)
                    if isinstance(body.get("excluded_staff"), list):
                        ctrl.settings["excluded_staff"] = [str(x).strip() for x in body["excluded_staff"] if str(x).strip()]
                        ctrl._apply_filters()
                    if isinstance(body.get("auto_backup"), dict):
                        if ctrl.is_pin_locked():
                            return self._send_json({"ok": False, "pin_required": True, "error": "Раздел «Бэкапы» защищён PIN-кодом."})
                        ab = dict(ka.DEFAULT_AUTO_BACKUP)
                        if isinstance(ctrl.settings.get("auto_backup"), dict):
                            ab.update(ctrl.settings["auto_backup"])
                        for ak in ("enabled", "on_report"):
                            if ak in body["auto_backup"]:
                                ab[ak] = bool(body["auto_backup"][ak])
                        for ak in ("interval_days", "max_copies"):
                            if ak in body["auto_backup"]:
                                ab[ak] = max(1, int(body["auto_backup"][ak]))
                        ctrl.settings["auto_backup"] = ab
                    if "github_repo" in body:
                        ctrl.settings["github_repo"] = ka.normalize_github_repo(str(body["github_repo"] or ""))
                    ka.save_settings(ctrl.settings)
                    return self._send_json({"ok": True})

                if path == "/api/open-url":
                    u = str(body.get("url") or "").strip()
                    if not (u.startswith("https://") or u.startswith("http://")):
                        return self._send_json({"ok": False, "error": "Некорректная ссылка."})
                    webbrowser.open(u)
                    return self._send_json({"ok": True})

                if path == "/api/feedback/send":
                    topic = str(body.get("topic") or "Идея / предложение").strip()
                    sender = str(body.get("sender") or ctrl.settings.get("salon_name") or "").strip()
                    msg_txt = str(body.get("message") or "").strip()
                    inc_sys = bool(body.get("include_sys", True))
                    if not msg_txt:
                        return self._send_json({"ok": False, "error": "Введите текст сообщения."})
                    lines = [f"💬 Обратная связь ({topic})"]
                    if sender:
                        lines.append(f"От: {sender}")
                    lines.append("")
                    lines.append(msg_txt)
                    if inc_sys:
                        lines.append("")
                        lines.append(f"--- Тех. данные: Аналитика v {V3_VERSION} (движок {ka.APP_VERSION}) | Период: {ctrl.selected_period or '—'} | Филиал: {ctrl.active_branch.get('name', '—')}")
                    full_msg = "\n".join(lines)

                    tok = ctrl._get_tg_token()
                    if not tok:
                        return self._send_json({"ok": False, "fallback": True, "formatted": full_msg, "error": "Бот не настроен — скопируйте текст и откройте @imanuil."})

                    # Ищем контакт разработчика в справочнике (как в v2 FeedbackDialog)
                    dev_cid = ""
                    dev_kws = ("иман", "iman", "янтурин", "yanturin", "imanuil")
                    for role_pref in ("manager", None):
                        for c in (ctrl.telegram_contacts or []):
                            if role_pref and c.get("role") != role_pref:
                                continue
                            nk = ka._norm_key(c.get("name", ""))
                            cid_c = str(c.get("chat_id") or "").strip()
                            if cid_c and any(kw in nk for kw in dev_kws):
                                dev_cid = cid_c
                                break
                        if dev_cid:
                            break
                    if not dev_cid:
                        mgrs = [c for c in (ctrl.telegram_contacts or []) if c.get("role") == "manager" and c.get("chat_id")]
                        if len(mgrs) == 1:
                            dev_cid = str(mgrs[0]["chat_id"]).strip()
                    if not dev_cid:
                        return self._send_json({"ok": False, "fallback": True, "formatted": full_msg, "error": "Контакт разработчика не найден в списке контактов — текст скопирован, откройте @imanuil."})

                    res_fb = ka.tg_send_message(tok, dev_cid, full_msg)
                    ok_fb = bool(res_fb and (not isinstance(res_fb[0], dict) or res_fb[0].get("ok", True)))
                    return self._send_json({"ok": ok_fb, "formatted": full_msg})

                if path == "/api/open-folder":
                    open_file_in_os(str(get_reports_dir(ctrl.settings)))
                    return self._send_json({"ok": True})

                return self._send_json({"ok": False, "error": f"Неизвестный маршрут: {path}"}, 404)
            except Exception as e:
                return self._send_json({"ok": False, "error": str(e)}, 400)

    class _ThreadedServer(socketserver.ThreadingMixIn, http.server.HTTPServer):
        daemon_threads = True
        allow_reuse_address = True

    sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    sock.bind(("127.0.0.1", 0))
    port = sock.getsockname()[1]
    sock.close()
    server = _ThreadedServer(("127.0.0.1", port), V3Handler)
    return server, port


def _find_edge_or_chrome() -> str:
    for p in (
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
    ):
        if os.path.isfile(p):
            return p
    return ""


def _show_fatal_error(title: str, message: str):
    """Показывает нативное окно ошибки (не зависит от tkinter) и пишет в stderr."""
    print(f"[{title}]\n{message}", file=sys.stderr)
    if sys.platform.startswith("win"):
        try:
            ctypes.windll.user32.MessageBoxW(0, str(message), str(title), 0x10)
            return
        except Exception:
            pass
    try:
        import tkinter as tk
        from tkinter import messagebox
        r = tk.Tk()
        r.withdraw()
        messagebox.showerror(title, message)
        r.destroy()
    except Exception:
        pass


def main():
    err_log = APP_DIR / "kpd_app_v3_error.log"
    server = None
    ctrl = None
    try:
        if not (UI_DIR / "index.html").is_file():
            raise FileNotFoundError(
                f"Не найдена папка интерфейса ui_v3 (ожидался файл {UI_DIR / 'index.html'}).\n"
                "Распакуйте архив полностью вместе с папкой ui_v3."
            )

        ensure_apple_icons_async()
        ctrl = AnalitikaV3Controller()
        server, port = build_http_server(ctrl)
        url = f"http://127.0.0.1:{port}/"
        threading.Thread(target=server.serve_forever, daemon=True).start()

        launched_webview = False
        try:
            import webview
            win = webview.create_window(
                title=f"Аналитика v {V3_VERSION} — YCLIENTS",
                url=url,
                width=1300,
                height=860,
                min_size=(1060, 680),
                background_color="#121215",
            )
            ctrl.webview_window = win
            ico_cand = (APP_DIR / "app_icon.ico") if (APP_DIR / "app_icon.ico").is_file() else (BUNDLE_DIR / "app_icon.ico")
            ico_p = str(ico_cand)
            try:
                webview.start(debug=False, icon=ico_p if os.path.isfile(ico_p) else None)
            except TypeError:
                webview.start(debug=False)
            launched_webview = True
        except Exception as wv_err:
            # Если pywebview не установлен или не смог поднять WebView2 — открываем через Edge/Chrome (--app=)
            try:
                err_log.write_text(f"pywebview fallback ({wv_err}):\n{traceback.format_exc()}", encoding="utf-8")
            except Exception:
                pass
            browser_exe = _find_edge_or_chrome()
            if browser_exe:
                proc = subprocess.Popen([browser_exe, f"--app={url}", "--window-size=1300,860"])
                try:
                    proc.wait()
                except KeyboardInterrupt:
                    pass
                launched_webview = True
            else:
                webbrowser.open(url)
                launched_webview = True
                try:
                    input("Нажмите Enter, чтобы закрыть Аналитику v3...\n")
                except (EOFError, KeyboardInterrupt):
                    pass

        if not launched_webview:
            raise RuntimeError("Не удалось открыть окно приложения.")
    except Exception as exc:
        tb = traceback.format_exc()
        try:
            err_log.write_text(tb, encoding="utf-8")
        except Exception:
            pass
        _show_fatal_error(
            "Ошибка запуска Аналитики v 3.0",
            f"Не удалось запустить программу:\n{exc}\n\nПодробности записаны в файл:\n{err_log}",
        )
        sys.exit(1)
    finally:
        if server is not None:
            try:
                server.shutdown()
            except Exception:
                pass
        if ctrl is not None:
            try:
                shutil.rmtree(ctrl._tmp_dir, ignore_errors=True)
            except Exception:
                pass


if __name__ == "__main__":
    main()
