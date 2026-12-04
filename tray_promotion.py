# -*- coding: utf-8 -*-
"""
tray_promotion.py — Keeps the plugin icon next to the clock on Windows 11.

Windows 11 files every new notification icon into the overflow panel ("mostrar
íconos ocultos"), so right after installing the plugin the merchant sees nothing
in the taskbar and cannot quit it. The switch "Otros íconos de la bandeja del
sistema" in the taskbar settings only writes IsPromoted under
HKCU\\Control Panel\\NotifyIconSettings, and that is exactly what this module does
on the plugin's behalf: per user, best effort and idempotent.

The entry is keyed by a hash of the executable path, so it must be looked up by
its ExecutablePath value instead of guessing the key name. Every new .exe (its
file name carries the version) gets its own entry, hence the promotion runs on
each start.
"""

import enum
import logging
import os
import sys

logger = logging.getLogger('MiPluginLogger')

SETTINGS_KEY_PATH = r'Control Panel\NotifyIconSettings'
EXECUTABLE_PATH_VALUE = 'ExecutablePath'
PROMOTED_VALUE = 'IsPromoted'
PROMOTED_YES = 1


class PromotionResult(enum.Enum):
    """Outcome of a promotion attempt."""

    UNSUPPORTED = 'no compatible'
    PENDING = 'pendiente'
    VISIBLE = 'ya visible'
    PROMOTED = 'movido junto al reloj'
    FAILED = 'fallido'


def is_supported() -> bool:
    """Only Windows keeps the notification area settings in the registry."""
    return sys.platform == 'win32'


def promote_icon(executable_path: str = None) -> PromotionResult:
    """
    Moves the plugin icon out of the overflow panel, next to the clock.

    Returns PENDING when Windows has not filed the icon yet: the taskbar creates
    the settings entry the first time the icon is added, so the caller retries a
    few seconds later.
    """
    if not is_supported():
        return PromotionResult.UNSUPPORTED

    import winreg

    target = _normalize_path(executable_path or sys.executable)
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, SETTINGS_KEY_PATH) as settings:
            for subkey_name in _subkey_names(settings, winreg):
                entry_path = _read_executable_path(settings, subkey_name, winreg)
                if entry_path is None or _normalize_path(entry_path) != target:
                    continue
                return _promote_entry(settings, subkey_name, winreg)
    except OSError as error:
        logger.warning(f'No se pudo revisar la configuración de la bandeja: {error}')
        return PromotionResult.FAILED

    return PromotionResult.PENDING


def _subkey_names(settings, winreg) -> list:
    """Names of every notification icon entry stored for this user."""
    names = []
    index = 0
    while True:
        try:
            names.append(winreg.EnumKey(settings, index))
        except OSError:
            return names
        index += 1


def _read_executable_path(settings, subkey_name: str, winreg) -> str:
    """Executable path of one entry, or None when it cannot be read."""
    try:
        with winreg.OpenKey(settings, subkey_name) as entry:
            path, _ = winreg.QueryValueEx(entry, EXECUTABLE_PATH_VALUE)
    except OSError:
        return None
    return path if isinstance(path, str) else None


def _promote_entry(settings, subkey_name: str, winreg) -> PromotionResult:
    """Sets IsPromoted on one entry, unless the icon is already next to the clock."""
    try:
        with winreg.OpenKey(settings, subkey_name, 0,
                            winreg.KEY_READ | winreg.KEY_SET_VALUE) as entry:
            if _is_promoted(entry, winreg):
                return PromotionResult.VISIBLE
            winreg.SetValueEx(entry, PROMOTED_VALUE, 0, winreg.REG_DWORD,
                              PROMOTED_YES)
    except OSError as error:
        logger.warning(f'No se pudo mostrar el ícono junto al reloj: {error}')
        return PromotionResult.FAILED
    logger.info('Ícono de la bandeja fijado junto al reloj.')
    return PromotionResult.PROMOTED


def _is_promoted(entry, winreg) -> bool:
    """Reads IsPromoted from one entry, treating any read error as "not yet"."""
    try:
        stored, _ = winreg.QueryValueEx(entry, PROMOTED_VALUE)
        return int(stored) == PROMOTED_YES
    except (OSError, TypeError, ValueError):
        return False


def _normalize_path(path: str) -> str:
    """Comparison key: Windows paths are case insensitive and may be quoted."""
    return os.path.normcase(os.path.normpath(path.strip().strip('"')))
