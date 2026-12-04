# -*- mode: python ; coding: utf-8 -*-
"""
ezy_plugin_windows.spec — Configuración de PyInstaller para Windows.

Genera un único .exe sin ventana de consola, con el ícono Ezy incrustado.
Los íconos también se empaquetan como datos (icon.ico / icon.png) para que el
ícono de la bandeja del sistema los encuentre en tiempo de ejecución.

El nombre del archivo se toma de VERSION en mi_servidor_impresion.py, así
ezy_plugin_v1.3.1.exe siempre coincide con lo que responde /version.

Uso (desde Windows, con el entorno virtual activo):
    pyinstaller ezy_plugin_windows.spec --noconfirm
"""

import os
import re

import escpos

# Versión de la aplicación: única fuente de verdad en el servidor.
with open(os.path.join(SPECPATH, 'mi_servidor_impresion.py'),
          encoding='utf-8') as version_source:
    VERSION_MATCH = re.search(r"^VERSION\s*=\s*'([^']+)'", version_source.read(),
                              re.MULTILINE)
if VERSION_MATCH is None:
    raise SystemExit('No se encontró VERSION en mi_servidor_impresion.py')

APP_NAME = f'ezy_plugin_v{VERSION_MATCH.group(1)}'

# Ruta portable del capabilities.json de python-escpos (varía entre equipos).
capabilities_path = os.path.join(os.path.dirname(escpos.__file__),
                                 'capabilities.json')

a = Analysis(
    ['mi_servidor_impresion.py'],
    pathex=[],
    binaries=[],
    datas=[
        (capabilities_path, 'escpos'),
        (os.path.join(SPECPATH, 'icon.ico'), '.'),   # Ícono de la bandeja del sistema
        (os.path.join(SPECPATH, 'icon.png'), '.'),   # Respaldo si el .ico no se puede leer
    ],
    hiddenimports=[
        # pystray carga el backend de Windows de forma dinámica.
        'pystray._win32',
        'pystray._base',
        # backend_impresora importa win32print dentro del constructor.
        'win32print',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name=APP_NAME,
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,          # Sin ventana negra: el plugin vive en la bandeja
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=os.path.join(SPECPATH, 'icon.ico'),   # Ícono del .exe en el explorador y accesos directos
)
