# -*- coding: utf-8 -*-
"""
plugin_settings.py — Persistent preferences of the plugin (JSON file).

The file lives next to the log, in the per-user data folder:
    Windows → %APPDATA%\\EzyPlugin\\settings.json
    macOS   → ~/Library/Application Support/EzyPlugin/settings.json
"""

import json
import logging
import os

from backend_impresora import obtener_directorio_plugins

logger = logging.getLogger('MiPluginLogger')

SETTINGS_FILE_NAME = 'settings.json'


def _settings_path() -> str:
    return os.path.join(obtener_directorio_plugins(), SETTINGS_FILE_NAME)


def load() -> dict:
    """Reads every stored preference. Returns an empty dict when missing."""
    path = _settings_path()
    if not os.path.exists(path):
        return {}
    try:
        with open(path, 'r', encoding='utf-8') as settings_file:
            data = json.load(settings_file)
    except (OSError, ValueError) as error:
        logger.warning(f'No se pudo leer la configuración del plugin: {error}')
        return {}
    return data if isinstance(data, dict) else {}


def save(settings: dict) -> None:
    """Writes the whole preferences dictionary."""
    try:
        with open(_settings_path(), 'w', encoding='utf-8') as settings_file:
            json.dump(settings, settings_file, ensure_ascii=False, indent=2)
    except OSError as error:
        logger.warning(f'No se pudo guardar la configuración del plugin: {error}')


def get_value(key: str, default=None):
    """Returns a single preference."""
    return load().get(key, default)


def set_value(key: str, value) -> None:
    """Stores a single preference."""
    settings = load()
    settings[key] = value
    save(settings)
