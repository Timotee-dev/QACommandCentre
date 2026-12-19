"""Loads settings and finds files next to the app (works both as .py and as a PyInstaller .exe)."""
import copy
import json
import os
import sys


def app_folder():
    """Folder the user sees: next to the .exe when frozen, else the project folder."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def bundled_folder():
    """Folder holding files bundled inside the .exe (PyInstaller unpacks them here)."""
    return getattr(sys, "_MEIPASS", app_folder())


def find_file(name):
    """Look next to the app first (so the user can replace files), then inside the bundle."""
    if not name:
        return None
    if os.path.isabs(name) and os.path.exists(name):
        return name
    for folder in (app_folder(), bundled_folder()):
        path = os.path.join(folder, name)
        if os.path.exists(path):
            return path
    return None


def _merge(base, extra):
    for key, value in extra.items():
        if isinstance(value, dict) and isinstance(base.get(key), dict):
            _merge(base[key], value)
        else:
            base[key] = value
    return base


def load_config():
    """Bundled defaults, overridden by config.json next to the app, then by config.local.json (private, not in git)."""
    cfg = {}
    paths = []
    bundled = os.path.join(bundled_folder(), "config.json")
    local = os.path.join(app_folder(), "config.json")
    if os.path.exists(bundled):
        paths.append(bundled)
    if os.path.exists(local) and os.path.abspath(local) != os.path.abspath(bundled):
        paths.append(local)
    # Private settings (bank name etc.) kept out of GitHub - see .gitignore
    for folder in (bundled_folder(), app_folder()):
        private = os.path.join(folder, "config.local.json")
        if os.path.exists(private) and private not in paths:
            paths.append(private)
    for path in paths:
        with open(path, "r", encoding="utf-8") as fh:
            _merge(cfg, json.load(fh))
    if not cfg:
        raise RuntimeError("config.json is missing. Put it in the same folder as the app.")
    cfg.pop("_note", None)
    return copy.deepcopy(cfg)
