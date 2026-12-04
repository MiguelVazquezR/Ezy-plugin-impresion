# -*- coding: utf-8 -*-
"""
autostart.py — Opens the plugin automatically when the user signs in.

Windows  → HKEY_CURRENT_USER\\Software\\Microsoft\\Windows\\CurrentVersion\\Run
macOS    → ~/Library/LaunchAgents/com.ezyventas.ezyplugin.plist

The startup entry always adds the ``--autostart`` flag, so the boot sequence
stays silent (no dialogs, no questions) while a manual double click keeps
showing the full feedback.
"""

import logging
import os
import plistlib
import subprocess
import sys

logger = logging.getLogger('MiPluginLogger')

AUTOSTART_FLAG = '--autostart'
WINDOWS_RUN_KEY = r'Software\Microsoft\Windows\CurrentVersion\Run'
WINDOWS_VALUE_NAME = 'EzyPluginImpresion'
MACOS_LAUNCH_AGENT_LABEL = 'com.ezyventas.ezyplugin'
MACOS_OPEN_BINARY = '/usr/bin/open'


def is_supported() -> bool:
    """True when the current operating system can open the plugin on sign-in."""
    return sys.platform in ('win32', 'darwin')


def is_enabled() -> bool:
    """True when the plugin is registered to open with the operating system."""
    if sys.platform == 'win32':
        return _read_windows_entry() is not None
    if sys.platform == 'darwin':
        return os.path.exists(_macos_plist_path())
    return False


def enable() -> bool:
    """Registers the plugin to open on sign-in. Returns True when it worked."""
    if sys.platform == 'win32':
        return _enable_windows()
    if sys.platform == 'darwin':
        return _enable_macos()
    logger.warning(f'El inicio automático no está soportado en {sys.platform}.')
    return False


def disable() -> bool:
    """Removes the startup entry. Returns True when it worked."""
    if sys.platform == 'win32':
        return _disable_windows()
    if sys.platform == 'darwin':
        return _disable_macos()
    return False


def refresh_entry() -> None:
    """
    Rewrites an existing entry when the executable moved to another folder.

    The .exe is often downloaded to a temporary folder and moved later, so the
    stored path may point to a file that no longer exists. The entry is only
    rewritten when the command really changed: re-registering it on every start
    would reload the launch agent on macOS for nothing.
    """
    if not is_supported():
        return
    stored_command = _stored_command()
    if stored_command is None or stored_command == _expected_command():
        return
    if enable():
        logger.info('Entrada de inicio automático actualizada con la ruta actual.')


def menu_label() -> str:
    """Tray menu text for the current platform (user facing, Spanish)."""
    if sys.platform == 'darwin':
        return 'Abrir al iniciar sesión'
    return 'Abrir al iniciar Windows'


def launch_command() -> list[str]:
    """Command that starts the plugin, including the silent start flag."""
    if getattr(sys, 'frozen', False):
        if sys.platform == 'darwin':
            bundle_path = _macos_bundle_path()
            if bundle_path:
                return [MACOS_OPEN_BINARY, '-na', bundle_path,
                        '--args', AUTOSTART_FLAG]
        return [sys.executable, AUTOSTART_FLAG]

    script_path = os.path.abspath(sys.argv[0])
    return [sys.executable, script_path, AUTOSTART_FLAG]


def _stored_command():
    """Command currently registered by the operating system, if any."""
    if sys.platform == 'win32':
        return _read_windows_entry()
    if sys.platform == 'darwin':
        arguments = _read_macos_arguments()
        return arguments if arguments else None
    return None


def _expected_command():
    """Shape of the command that the current installation should register."""
    if sys.platform == 'win32':
        return _windows_command(launch_command())
    return launch_command()


# --- Windows ---------------------------------------------------------------

def _read_windows_entry() -> str | None:
    """Returns the command stored in the Run key, if any."""
    try:
        import winreg
    except ImportError:
        return None
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, WINDOWS_RUN_KEY, 0,
                            winreg.KEY_READ) as key:
            value, _ = winreg.QueryValueEx(key, WINDOWS_VALUE_NAME)
            return value
    except FileNotFoundError:
        return None
    except OSError as error:
        logger.warning(f'No se pudo leer el registro de inicio automático: {error}')
        return None


def _write_windows_entry(command: str) -> None:
    import winreg
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, WINDOWS_RUN_KEY) as key:
        winreg.SetValueEx(key, WINDOWS_VALUE_NAME, 0, winreg.REG_SZ, command)


def _enable_windows() -> bool:
    try:
        command = _windows_command(launch_command())
        _write_windows_entry(command)
        logger.info(f'Inicio automático activado: {command}')
        return True
    except Exception as error:
        logger.error(f'No se pudo activar el inicio automático: {error}')
        return False


def _disable_windows() -> bool:
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, WINDOWS_RUN_KEY, 0,
                            winreg.KEY_SET_VALUE) as key:
            try:
                winreg.DeleteValue(key, WINDOWS_VALUE_NAME)
            except FileNotFoundError:
                pass
        logger.info('Inicio automático desactivado.')
        return True
    except FileNotFoundError:
        logger.info('El inicio automático ya estaba desactivado.')
        return True
    except OSError as error:
        logger.error(f'No se pudo desactivar el inicio automático: {error}')
        return False


def _windows_command(command: list[str]) -> str:
    """Quotes every argument so paths with spaces survive the registry."""
    return ' '.join(f'"{argument}"' if ' ' in argument else argument
                    for argument in command)


# --- macOS -----------------------------------------------------------------

def _macos_plist_path() -> str:
    return os.path.join(os.path.expanduser('~'), 'Library', 'LaunchAgents',
                        f'{MACOS_LAUNCH_AGENT_LABEL}.plist')


def _macos_bundle_path() -> str | None:
    """Returns the .app bundle that contains the running binary, if any."""
    executable = os.path.abspath(sys.executable)
    marker = '.app/Contents/MacOS/'
    if marker not in executable:
        return None
    return executable.split(marker)[0] + '.app'


def _read_macos_arguments() -> list[str] | None:
    """ProgramArguments stored in the launch agent, if any."""
    plist_path = _macos_plist_path()
    if not os.path.exists(plist_path):
        return None
    try:
        with open(plist_path, 'rb') as plist_file:
            payload = plistlib.load(plist_file)
    except Exception as error:
        logger.warning(f'No se pudo leer el inicio automático: {error}')
        return None
    arguments = payload.get('ProgramArguments')
    return arguments if isinstance(arguments, list) else None


def _enable_macos() -> bool:
    plist_path = _macos_plist_path()
    try:
        os.makedirs(os.path.dirname(plist_path), exist_ok=True)
        payload = {
            'Label': MACOS_LAUNCH_AGENT_LABEL,
            'ProgramArguments': launch_command(),
            'RunAtLoad': True,
            'ProcessType': 'Interactive',
        }
        with open(plist_path, 'wb') as plist_file:
            plistlib.dump(payload, plist_file)
        _run_launchctl('load', plist_path)
        logger.info(f'Inicio automático activado en macOS: {plist_path}')
        return True
    except Exception as error:
        logger.error(f'No se pudo activar el inicio automático en macOS: {error}')
        return False


def _disable_macos() -> bool:
    plist_path = _macos_plist_path()
    try:
        if os.path.exists(plist_path):
            _run_launchctl('unload', plist_path)
            os.remove(plist_path)
        logger.info('Inicio automático desactivado en macOS.')
        return True
    except Exception as error:
        logger.error(f'No se pudo desactivar el inicio automático en macOS: {error}')
        return False


def _run_launchctl(action: str, plist_path: str) -> None:
    try:
        result = subprocess.run(['launchctl', action, '-w', plist_path],
                                capture_output=True, text=True, timeout=20)
        if result.returncode != 0:
            logger.warning(f'launchctl {action} devolvió {result.returncode}: '
                           f'{result.stderr.strip()}')
    except Exception as error:
        logger.warning(f'No se pudo ejecutar launchctl: {error}')
