# -*- coding: utf-8 -*-
"""
single_instance.py — Guarantees that only one copy of the plugin runs.

Two independent guards are used because both failure modes are common:

  * an operating system lock (Windows mutex / POSIX file lock) catches the case
    where the merchant double clicks the .exe more than once;
  * an HTTP probe on the plugin port catches copies started by an older
    version, by another Windows session or by a process that never released
    its lock.

When a second copy is detected the running instance is asked to show a balloon
(POST /instance/notice) so the merchant knows the plugin was already active.
"""

import ctypes
import logging
import os
import sys

import requests

from backend_impresora import obtener_directorio_plugins

logger = logging.getLogger('MiPluginLogger')

DEFAULT_PORT = 8000
LOCK_FILE_NAME = 'ezyplugin.lock'
WINDOWS_MUTEX_NAME = 'EzyPluginImpresionInstance'
ERROR_ALREADY_EXISTS = 183


class SingleInstanceGuard:
    """Holds an operating system level lock while the plugin is running."""

    def __init__(self, name: str = WINDOWS_MUTEX_NAME):
        self._name = name
        self._mutex_handle = None
        self._lock_file = None

    def acquire(self) -> bool:
        """Tries to take the lock. Returns False when another copy holds it."""
        if sys.platform == 'win32':
            return self._acquire_windows_mutex()
        return self._acquire_file_lock()

    def release(self) -> None:
        """Releases the lock (safe to call more than once)."""
        if self._mutex_handle is not None:
            try:
                _close_windows_handle(self._mutex_handle)
            except Exception as error:
                logger.warning(f'No se pudo liberar el mutex de instancia: {error}')
            self._mutex_handle = None

        if self._lock_file is not None:
            try:
                import fcntl
                fcntl.flock(self._lock_file.fileno(), fcntl.LOCK_UN)
            except Exception as error:
                logger.warning(f'No se pudo liberar el bloqueo de archivo: {error}')
            try:
                self._lock_file.close()
            except OSError:
                pass
            self._lock_file = None

    def _acquire_windows_mutex(self) -> bool:
        try:
            kernel32 = _windows_kernel32()
            handle = kernel32.CreateMutexW(None, 0, self._name)
            error_code = ctypes.get_last_error()
        except Exception as error:
            # The guard must never stop the plugin from starting.
            logger.warning(f'No se pudo crear el mutex de instancia: {error}')
            return True

        if not handle:
            logger.warning(f'CreateMutexW falló (código {error_code}).')
            return True

        if error_code == ERROR_ALREADY_EXISTS:
            kernel32.CloseHandle(handle)
            logger.info('El mutex de instancia ya estaba tomado.')
            return False

        self._mutex_handle = handle
        return True

    def _acquire_file_lock(self) -> bool:
        try:
            import fcntl
        except ImportError:
            logger.info('fcntl no disponible; se omite el bloqueo de archivo.')
            return True

        lock_path = os.path.join(obtener_directorio_plugins(), LOCK_FILE_NAME)
        try:
            lock_file = open(lock_path, 'a+')
        except OSError as error:
            logger.warning(f'No se pudo abrir el archivo de bloqueo: {error}')
            return True

        try:
            fcntl.flock(lock_file.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
        except OSError:
            lock_file.close()
            logger.info('El archivo de bloqueo ya estaba tomado.')
            return False

        self._lock_file = lock_file
        return True


def _windows_kernel32():
    """
    kernel32 with explicit prototypes.

    Handles are pointer sized, so CloseHandle must receive a c_void_p: without
    argtypes ctypes would truncate the handle to 32 bits and leak the mutex.
    """
    kernel32 = ctypes.WinDLL('kernel32', use_last_error=True)
    kernel32.CreateMutexW.argtypes = (ctypes.c_void_p, ctypes.c_int,
                                      ctypes.c_wchar_p)
    kernel32.CreateMutexW.restype = ctypes.c_void_p
    kernel32.CloseHandle.argtypes = (ctypes.c_void_p,)
    kernel32.CloseHandle.restype = ctypes.c_int
    return kernel32


def _close_windows_handle(handle) -> None:
    _windows_kernel32().CloseHandle(handle)


def is_server_responding(port: int = DEFAULT_PORT, timeout: float = 1.5) -> bool:
    """True when a plugin instance already answers on the local port."""
    try:
        response = requests.get(f'http://127.0.0.1:{port}/version',
                                timeout=timeout)
    except requests.RequestException:
        return False
    return response.ok


def running_version(port: int = DEFAULT_PORT,
                    timeout: float = 1.5) -> str | None:
    """Version reported by the instance that is already running, if any."""
    try:
        response = requests.get(f'http://127.0.0.1:{port}/version',
                                timeout=timeout)
        data = response.json()
    except (requests.RequestException, ValueError):
        return None
    if not isinstance(data, dict):
        return None
    return data.get('version')


def notify_running_instance(port: int = DEFAULT_PORT,
                            timeout: float = 2.0) -> bool:
    """Asks the instance that is already running to show a balloon."""
    try:
        response = requests.post(f'http://127.0.0.1:{port}/instance/notice',
                                 json={'event': 'second_launch'},
                                 timeout=timeout)
    except requests.RequestException as error:
        logger.info(f'No se pudo avisar a la instancia activa: {error}')
        return False
    return response.ok
