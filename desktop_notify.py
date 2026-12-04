# -*- coding: utf-8 -*-
"""
desktop_notify.py — User facing feedback (dialogs and tray balloons).

The plugin runs without a console window, so every message the merchant has to
read is delivered through the operating system: MessageBoxW on Windows,
osascript on macOS and the tray balloon when it is available. When there is no
graphical session (CI, remote shells) the message only goes to the log.
"""

import ctypes
import logging
import os
import subprocess
import sys
import threading

logger = logging.getLogger('MiPluginLogger')

APP_TITLE = 'Ezy Plugin de Impresión'

MESSAGE_BOX_ICON_INFORMATION = 0x00000040
MESSAGE_BOX_ICON_QUESTION = 0x00000020
MESSAGE_BOX_YES_NO = 0x00000004
MESSAGE_BOX_SET_FOREGROUND = 0x00010000
MESSAGE_BOX_TOPMOST = 0x00040000
MESSAGE_BOX_ANSWER_YES = 6
OSASCRIPT_TIMEOUT_SECONDS = 1800


def show_message(message: str, title: str = APP_TITLE) -> None:
    """Blocking informational dialog. It never raises."""
    if sys.platform == 'win32':
        try:
            flags = (MESSAGE_BOX_ICON_INFORMATION | MESSAGE_BOX_SET_FOREGROUND
                     | MESSAGE_BOX_TOPMOST)
            ctypes.windll.user32.MessageBoxW(None, message, title, flags)
            return
        except Exception as error:
            logger.warning(f'No se pudo mostrar el cuadro de diálogo: {error}')
    elif sys.platform == 'darwin':
        script = (f'display dialog {_applescript_string(message)} '
                  f'with title {_applescript_string(title)} '
                  'buttons {"Aceptar"} default button "Aceptar" with icon note')
        if _run_osascript(script):
            return
    logger.info(f'{title}: {message}')


def show_message_async(message: str, title: str = APP_TITLE) -> None:
    """
    Shows the informational dialog without blocking the caller.

    Tray menu actions run inside the message loop of the notification area:
    while such an action is blocked the icon stops answering, and the dialog is
    created in the middle of the menu modal state, which leaves a window that is
    painted but ignores the clicks on "Aceptar" and on the close button. A
    dedicated thread avoids both problems.
    """
    threading.Thread(target=show_message, args=(message, title),
                     name='ezy-dialog', daemon=True).start()


def ask_yes_no(message: str, title: str = APP_TITLE) -> bool | None:
    """
    Blocking question dialog.

    Returns True for yes, False for no and None when no graphical session is
    available (so the caller can ask again on the next run).
    """
    if sys.platform == 'win32':
        try:
            flags = (MESSAGE_BOX_YES_NO | MESSAGE_BOX_ICON_QUESTION
                     | MESSAGE_BOX_SET_FOREGROUND | MESSAGE_BOX_TOPMOST)
            answer = ctypes.windll.user32.MessageBoxW(None, message, title, flags)
            return answer == MESSAGE_BOX_ANSWER_YES
        except Exception as error:
            logger.warning(f'No se pudo mostrar la pregunta: {error}')
            return None

    if sys.platform == 'darwin':
        script = (f'display dialog {_applescript_string(message)} '
                  f'with title {_applescript_string(title)} '
                  'buttons {"Ahora no", "Sí, activar"} '
                  'default button "Sí, activar" with icon note')
        output = _run_osascript(script, capture_output=True)
        if output is None:
            return None
        return 'Sí, activar' in output

    logger.info(f'{title}: {message}')
    return None


def notify_tray(icon, message: str, title: str = APP_TITLE) -> None:
    """
    Shows a balloon next to the tray icon.

    pystray only implements it on some platforms, so failures are logged and
    ignored: the plugin must keep working with no notification.
    """
    if icon is None:
        logger.info(f'{title}: {message}')
        return
    try:
        icon.notify(message, title)
    except Exception as error:
        logger.info(f'{title}: {message} (aviso no mostrado: {error})')


def notify_user(icon, message: str, title: str = APP_TITLE,
                non_blocking: bool = False) -> None:
    """
    Tells the merchant something happened, through a channel he can see.

    The tray balloon is used on macOS. On Windows 11 the balloon that pystray
    sends with Shell_NotifyIcon is accepted and then dropped by the notification
    area, so the message goes to a dialog instead: the merchant must always get
    a visible confirmation that the plugin is listening.

    ``non_blocking`` must be used from tray menu actions: the dialog then opens
    in its own thread and stays clickable.
    """
    if is_quiet_environment():
        logger.info(f'{title}: {message}')
        return
    if sys.platform == 'darwin' and _show_tray_balloon(icon, message, title):
        return
    if non_blocking:
        show_message_async(message, title)
        return
    show_message(message, title)


def is_quiet_environment() -> bool:
    """True when no human is looking at a screen (CI, tests, dry-run checks)."""
    return bool(os.environ.get('CI')
                or os.environ.get('EZYPLUGIN_NO_PROMPT') == '1'
                or os.environ.get('EZYPLUGIN_DRYRUN') == '1')


def _show_tray_balloon(icon, message: str, title: str) -> bool:
    """Sends the message to the tray. Returns whether the balloon went out."""
    if icon is None or not getattr(icon, 'HAS_NOTIFICATION', False):
        return False
    try:
        icon.notify(message, title)
        return True
    except Exception as error:
        logger.info(f'Aviso de bandeja no mostrado: {error}')
        return False


def _run_osascript(script: str, capture_output: bool = False):
    """Runs an AppleScript snippet. Returns True/output on success, None on failure."""
    try:
        result = subprocess.run(['osascript', '-e', script],
                                capture_output=True, text=True,
                                timeout=OSASCRIPT_TIMEOUT_SECONDS)
    except Exception as error:
        logger.warning(f'No se pudo ejecutar osascript: {error}')
        return None
    if result.returncode != 0:
        logger.info(f'osascript no mostró el diálogo: {result.stderr.strip()}')
        return None
    return result.stdout if capture_output else True


def _applescript_string(text: str) -> str:
    """Quotes a Python string as an AppleScript string literal."""
    escaped = (text.replace('\\', '\\\\')
                   .replace('"', '\\"')
                   .replace('\r\n', '\n')
                   .replace('\n', '\\n'))
    return f'"{escaped}"'
