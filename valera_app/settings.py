"""Настройки программы: небольшой JSON-файл рядом с журналом."""
import json
import os
import sys

from valera_app import APP_DIR_NAME, ORG_NAME
from valera_app.runtime import LOGGER

SETTINGS_FILE = "settings.json"


def settings_path() -> str:
    """Windows: %APPDATA%\\ValeraSoft\\Valera\\settings.json, Linux и macOS — в каталоге
    конфигураций пользователя."""
    if sys.platform == "win32":
        base = os.environ.get("APPDATA") or os.path.join(os.path.expanduser("~"), "AppData", "Roaming")
    elif sys.platform == "darwin":
        base = os.path.join(os.path.expanduser("~"), "Library", "Application Support")
    else:
        base = os.environ.get("XDG_CONFIG_HOME") or os.path.join(os.path.expanduser("~"), ".config")
    return os.path.join(base, ORG_NAME, APP_DIR_NAME, SETTINGS_FILE)


def load_settings() -> dict:
    """Сохранённые настройки; отсутствующий или испорченный файл — пустые настройки."""
    try:
        with open(settings_path(), encoding="utf-8") as f:
            data = json.load(f)
    except FileNotFoundError:
        return {}
    except Exception as e:
        LOGGER.warning("Настройки не прочитаны, используются стандартные: %s", e)
        return {}
    return data if isinstance(data, dict) else {}


def save_settings(values: dict) -> None:
    """Недоступный каталог не должен мешать работе программы — ошибка только в журнал."""
    try:
        path = settings_path()
        os.makedirs(os.path.dirname(path), exist_ok=True)
        temporary = path + ".tmp"
        with open(temporary, "w", encoding="utf-8") as f:
            json.dump(values, f, ensure_ascii=False, indent=2)
        os.replace(temporary, path)
    except Exception as e:
        LOGGER.warning("Настройки не сохранены: %s", e)
