# -*- coding: utf-8 -*-
"""
mi_servidor_impresion.py — Local printing server for Ezy Ventas.

Flask + Waitress listening on http://127.0.0.1:8000. The process lives in the
system tray so the merchant can confirm the plugin is active, toggle the
automatic start with the operating system and quit it. Only one copy can run
per machine at a time (see single_instance.py).

Command line flags:
    --autostart   Started by the operating system: no dialogs are shown.
"""

import logging
import os
import subprocess
import sys
import threading
import time

import requests
from escpos.printer import Dummy
from flask import Flask, jsonify, request
from flask_cors import CORS
from PIL import Image
from waitress import serve

import autostart
import desktop_notify
import plugin_settings
import single_instance
import tray_promotion
from backend_impresora import crear_backend, obtener_directorio_plugins

# Tray icon is optional: without pystray (or PyObjC on macOS) the server keeps
# working exactly the same, only with no icon next to the clock.
try:
    from pystray import Icon, Menu, MenuItem
except Exception:
    Icon = None
    Menu = None
    MenuItem = None

VERSION = '1.3.1'
APP_TITLE = desktop_notify.APP_TITLE
PORT = single_instance.DEFAULT_PORT
TRAY_ICON_FILES = ('icon.ico', 'icon.png')
TRAY_ICON_SIZE = 64
# icon.ico paints a halo of almost invisible pixels (alpha 1) around the artwork,
# so the crop uses a minimum alpha to keep that halo out of the tray bitmap.
TRAY_ICON_ALPHA_THRESHOLD = 8
# The printer logo is wider than tall: it may hang this much over the cell so it
# keeps the same visual weight as the square icons of the notification area.
TRAY_ICON_WIDTH_OVERFLOW = 1.10
TRAY_ICON_NAME = 'EzyPluginImpresion'
TRAY_DEBUG_ENV_VAR = 'EZYPLUGIN_TRAY_DEBUG'
TRAY_PROMOTION_RETRY_SECONDS = (1.0, 2.0, 4.0, 8.0)
DEFAULT_ICON_COLOR = (255, 106, 0, 255)
AUTOSTART_QUESTION_KEY = 'autostart_question_answered'
SERVER_START_TIMEOUT_SECONDS = 15.0
IMAGE_CHUNK_HEIGHT = 60

logger = logging.getLogger('MiPluginLogger')

app = Flask(__name__)
CORS(app)

# Set once the tray icon is visible so HTTP handlers can push notifications.
tray_icon = None


def setup_logging() -> None:
    """Logs to the plugin data folder (Windows: %APPDATA%\\EzyPlugin)."""
    logger.setLevel(logging.INFO)
    try:
        log_path = os.path.join(obtener_directorio_plugins(), 'impresion.log')
        file_handler = logging.FileHandler(log_path, encoding='utf-8')
        file_handler.setLevel(logging.INFO)
        file_handler.setFormatter(
            logging.Formatter('%(asctime)s - %(levelname)s - %(message)s'))
        logger.addHandler(file_handler)
        logger.info('Sistema de logging inicializado correctamente.')
    except Exception as error:
        logger.addHandler(logging.NullHandler())
        logger.warning(f'No se pudo inicializar el archivo de log: {error}')


def resolve_backend():
    """
    Print backend for the current environment:
      - EZYPLUGIN_DRYRUN=1  → writes the bytes to a .bin file (tests)
      - Windows             → win32print
      - macOS               → native CUPS (lp / lpstat)
    """
    mode = 'dryrun' if os.environ.get('EZYPLUGIN_DRYRUN') == '1' else 'auto'
    return crear_backend(mode)


def resource_path(relative_path: str) -> str:
    """
    Absolute path of a bundled resource, both in source and frozen builds.

    When the plugin runs from source the base is the folder that holds this
    file (not the current working directory), so a shortcut or the Run key can
    start it from any folder and the icon is still found.
    """
    base_path = getattr(sys, '_MEIPASS',
                        os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base_path, relative_path)


def is_silent_start() -> bool:
    """True when the plugin was opened by the operating system, not by hand."""
    return autostart.AUTOSTART_FLAG in sys.argv[1:]


# --- Endpoints -------------------------------------------------------------

@app.route('/version', methods=['GET'])
def get_version():
    logger.info('Solicitud de versión recibida.')
    return jsonify({
        'ok': True,
        'version': VERSION,
        'name': APP_TITLE,
        'port': PORT,
        'autostart': autostart.is_enabled(),
    })


@app.route('/impresoras', methods=['GET'])
def get_printers():
    logger.info('Se solicitaron las impresoras.')
    try:
        backend = resolve_backend()
        printer_names = backend.listar_impresoras()
        logger.info(f'Encontradas: {printer_names}')
        return jsonify(printer_names)
    except Exception as error:
        logger.error(f'Error al obtener la lista de impresoras: {error}')
        return jsonify({'ok': False, 'message': str(error)}), 500


@app.route('/instance/notice', methods=['POST'])
def post_instance_notice():
    """
    A second copy of the plugin was launched.

    The new copy calls this endpoint right before closing itself, so the icon
    that is already in the tray tells the merchant that nothing else is needed.
    """
    logger.info('Se detectó un segundo intento de ejecución del plugin.')
    # The copy that was launched twice shows the dialog itself: here a balloon is
    # enough, so the merchant is not asked to close two windows.
    desktop_notify.notify_tray(
        tray_icon,
        'El plugin de impresión ya estaba activo en este equipo.',
    )
    return jsonify({'ok': True})


@app.route('/imprimir', methods=['POST'])
def post_print():
    backend = None
    try:
        payload = request.get_json(silent=True) or {}
        printer_name = payload.get('nombreImpresora')
        operations = payload.get('operaciones', [])
        canvas_width, safe_width = resolve_canvas_width(
            payload.get('anchoImpresora'))

        if not printer_name:
            raise ValueError("El campo 'nombreImpresora' es requerido.")

        logger.info(f"Petición para '{printer_name}'. Canvas: {canvas_width}px, "
                    f'Zona Segura: {safe_width}px')

        backend = resolve_backend()
        backend.abrir(printer_name)
        run_operations(backend, operations, canvas_width, safe_width)
        backend.cerrar()

        logger.info(f'Impresión finalizada en {printer_name}.')
        return jsonify({'ok': True, 'message': 'Operaciones enviadas correctamente'})

    except Exception as error:
        logger.error(f'Error crítico durante impresión: {error}')
        try:
            if backend:
                backend.cancelar()
        except Exception:
            pass
        return jsonify({'ok': False, 'message': str(error)}), 500


# --- ESC/POS rendering -----------------------------------------------------

def resolve_canvas_width(paper_width) -> tuple[int, int]:
    """
    Canvas width and safe content width in pixels for the paper size.

    58mm → 384px canvas (48 bytes) with 300px of safe content.
    80mm → 576px canvas (72 bytes) with 512px of safe content.
    """
    if paper_width == '58mm':
        return 384, 300
    return 576, 512


def run_operations(backend, operations, canvas_width: int,
                   safe_width: int) -> None:
    """Translates the operation list sent by Ezy Ventas into ESC/POS bytes."""
    text_buffer = Dummy()

    for operation in operations:
        operation_name = operation.get('nombre')
        arguments = operation.get('argumentos', [])
        logger.info(f'Procesando operación: {operation_name}')

        if operation_name == 'EscribirTexto':
            text_buffer.text(arguments[0] if arguments else '')

        elif operation_name == 'AbrirCajon':
            # Pin 2 is the standard ESC/POS cash drawer connector. The command
            # is queued in the text buffer so it travels with the ticket.
            try:
                text_buffer.cashdraw(2)
            except Exception as error:
                logger.error(f'Error generando comando cajón: {error}')

        elif operation_name == 'Feed':
            text_buffer.text('\n' * (int(arguments[0]) if arguments else 1))

        elif operation_name == 'TextoSegunPaginaDeCodigos':
            if len(arguments) >= 3:
                try:
                    text_buffer.codepage = arguments[1]
                except Exception:
                    pass
                text_buffer.text(arguments[2])

        elif operation_name == 'DescargarImagenDeInternetEImprimir':
            # Text queued before the logo must reach the printer first.
            pending_text = text_buffer.output
            if pending_text:
                backend.escribir(pending_text)
                text_buffer = Dummy()
            print_remote_image(backend, arguments, canvas_width, safe_width)

    remaining_text = text_buffer.output
    if remaining_text:
        backend.escribir(remaining_text)


def print_remote_image(backend, arguments, canvas_width: int,
                       safe_width: int) -> None:
    """
    Downloads an image, flattens it over white, centres it on a safe canvas and
    streams it in chunks so the printer buffer never overflows.
    """
    if not arguments or not arguments[0]:
        return

    image_url = arguments[0]
    requested_width = (arguments[1]
                       if len(arguments) > 1 and arguments[1] is not None
                       else None)

    try:
        logger.info(f'Descargando imagen: {image_url}')
        response = requests.get(image_url, stream=True, timeout=20)
        response.raise_for_status()

        # 1. Load and flatten transparency over a white background.
        source_image = Image.open(response.raw).convert('RGBA')
        white_background = Image.new('RGB', source_image.size, (255, 255, 255))
        white_background.paste(source_image, mask=source_image.split()[3])
        cleaned_image = white_background

        # 2. Resize keeping the content inside the safe zone.
        original_width, original_height = cleaned_image.size
        if requested_width is not None:
            target_width = int(requested_width)
        else:
            target_width = original_width

        content_width = min(target_width, safe_width)
        ratio = original_height / float(original_width)
        content_height = int(content_width * ratio)

        resized_image = cleaned_image.resize((content_width, content_height),
                                             Image.Resampling.LANCZOS)

        # 3. Centre the content on a white canvas of the paper width.
        canvas_image = Image.new('RGB', (canvas_width, content_height),
                                 (255, 255, 255))
        offset_x = (canvas_width - content_width) // 2
        canvas_image.paste(resized_image, (offset_x, 0))

        # 4. Dither and stream the image.
        final_image = canvas_image.convert('1',
                                           dither=Image.Dither.FLOYDSTEINBERG)
        logger.info(f'Enviando contenido de {content_width}px centrado en '
                    f'canvas de {canvas_width}px...')

        position_y = 0
        while position_y < content_height:
            bottom = min(position_y + IMAGE_CHUNK_HEIGHT, content_height)
            fragment = final_image.crop((0, position_y, canvas_width, bottom))

            chunk_buffer = Dummy()
            chunk_buffer.image(fragment, impl='bitImageRaster')
            backend.escribir(chunk_buffer.output)
            time.sleep(0.15)
            position_y += IMAGE_CHUNK_HEIGHT

        # Safety feed so the last lines come out of the printer.
        safety_feed = Dummy()
        safety_feed.text('\n')
        backend.escribir(safety_feed.output)
        time.sleep(0.1)

    except Exception as error:
        logger.error(f'Error procesando imagen: {error}')


# --- Tray icon -------------------------------------------------------------

def load_tray_image():
    """Loads icon.ico (fallback icon.png) and prepares it for the tray."""
    for file_name in TRAY_ICON_FILES:
        path = resource_path(file_name)
        if not os.path.exists(path):
            continue
        try:
            image = Image.open(path)
            select_icon_frame(image)
            image.load()
            return fit_tray_image(image.convert('RGBA'))
        except Exception as error:
            logger.warning(f'No se pudo cargar el ícono {file_name}: {error}')

    logger.warning(f'No se encontró {TRAY_ICON_FILES[0]}; usando ícono por defecto.')
    return Image.new('RGBA', (TRAY_ICON_SIZE, TRAY_ICON_SIZE), DEFAULT_ICON_COLOR)


def fit_tray_image(image):
    """
    Fills the tray bitmap with the artwork instead of keeping its margins.

    The logo ships inside a 256px canvas that paints only 248x197, and most of
    that rectangle is a halo of almost invisible pixels (alpha 1): the artwork
    itself is 183x163. The notification area shrinks the icon to 16px, so both
    margins made the logo look smaller than the icons next to it. The halo is
    trimmed with an alpha threshold, and the artwork is then scaled until it
    reaches the edges of the cell; the sides that no longer fit are centered and
    clipped by the canvas.
    """
    mask = image.split()[3].point(
        lambda value: 255 if value >= TRAY_ICON_ALPHA_THRESHOLD else 0)
    alpha_bbox = mask.getbbox()
    if alpha_bbox:
        image = image.crop(alpha_bbox)

    width, height = image.size
    scale_by_height = TRAY_ICON_SIZE / height
    scale_by_width = (TRAY_ICON_SIZE * TRAY_ICON_WIDTH_OVERFLOW) / width
    scale = min(scale_by_height, scale_by_width)
    scaled_size = (max(1, round(width * scale)), max(1, round(height * scale)))
    image = image.resize(scaled_size, Image.Resampling.LANCZOS)

    canvas = Image.new('RGBA', (TRAY_ICON_SIZE, TRAY_ICON_SIZE), (0, 0, 0, 0))
    canvas.paste(image, ((TRAY_ICON_SIZE - scaled_size[0]) // 2,
                         (TRAY_ICON_SIZE - scaled_size[1]) // 2))
    return canvas


def select_icon_frame(image) -> None:
    """
    Picks the frame of the .ico that is closest to the tray size.

    Pillow loads the first frame of a multi-size .ico, which may be a huge
    256px bitmap that the operating system has to shrink with poor results.
    """
    frame_sizes = list(getattr(image, 'info', {}).get('sizes') or [])
    if not frame_sizes:
        return
    image.size = min(frame_sizes,
                     key=lambda size: abs(size[0] - TRAY_ICON_SIZE))


def on_toggle_autostart(icon, item) -> None:
    """Tray menu action: turns the automatic start with the OS on or off."""
    if autostart.is_enabled():
        if autostart.disable():
            desktop_notify.notify_user(
                icon, 'El plugin ya no se abrirá al iniciar el sistema.',
                non_blocking=True)
    elif autostart.enable():
        desktop_notify.notify_user(
            icon,
            'Listo: el plugin se abrirá automáticamente al iniciar el sistema.',
            non_blocking=True)


def on_open_logs(icon, item) -> None:
    """Tray menu action: opens the folder that holds impresion.log."""
    directory = obtener_directorio_plugins()
    try:
        if sys.platform == 'win32':
            os.startfile(directory)
        elif sys.platform == 'darwin':
            subprocess.run(['open', directory], check=False)
        else:
            subprocess.run(['xdg-open', directory], check=False)
    except Exception as error:
        logger.warning(f'No se pudo abrir la carpeta de registros: {error}')


def on_quit(icon, item) -> None:
    logger.info('Petición de salida recibida. Deteniendo...')
    icon.stop()


def build_tray_menu():
    """Menu: automatic start, logs folder and quit."""
    items = []
    if autostart.is_supported():
        items.append(MenuItem(autostart.menu_label(), on_toggle_autostart,
                              checked=lambda item: autostart.is_enabled()))
    items.append(MenuItem('Abrir carpeta de registros', on_open_logs))
    items.append(Menu.SEPARATOR)
    items.append(MenuItem('Salir', on_quit))
    return Menu(*items)


def on_tray_ready(icon) -> None:
    """
    Runs once the loop is alive: shows the icon and greets the merchant.

    pystray only shows the icon when its default setup callback runs; with a
    custom setup it must be made visible explicitly, otherwise the icon is never
    added to the notification area and every notification is dropped silently.
    """
    global tray_icon
    tray_icon = icon
    icon.visible = True
    logger.info('Ícono de la bandeja listo.')
    keep_icon_next_to_clock(icon)
    if not is_silent_start():
        desktop_notify.notify_user(
            icon,
            f'El plugin de impresión ya está activo (versión {VERSION}) y '
            f'escuchando en el puerto {PORT}.\n\n'
            'Lo encontrarás en la bandeja del sistema, junto al reloj. Si no '
            'ves su ícono, pulsa la flecha para mostrar los íconos ocultos y '
            'arrástralo a la barra.\n\n'
            'Para cerrarlo, haz clic derecho en el ícono y elige "Salir".')
    ask_autostart_once()


def promote_tray_icon() -> tray_promotion.PromotionResult:
    """
    Asks Windows to keep the icon next to the clock.

    It runs before the icon is added, so a plugin the merchant already promoted
    opens straight in the taskbar. The very first run returns PENDING because
    the taskbar files the settings entry only after the icon shows up, and then
    keep_icon_next_to_clock() retries.
    """
    result = tray_promotion.promote_icon()
    logger.info(f'Visibilidad del ícono en la bandeja: {result.value}.')
    return result


def keep_icon_next_to_clock(icon) -> None:
    """
    Retries the promotion in the background and refreshes the icon afterwards.

    Windows 11 sends every new icon to the overflow panel, so the plugin moves
    its own icon to the taskbar; re-adding it is what makes the taskbar read the
    new setting.
    """
    if not tray_promotion.is_supported():
        return
    threading.Thread(target=_promote_icon_until_visible, args=(icon,),
                     name='tray-promotion', daemon=True).start()


def _promote_icon_until_visible(icon) -> None:
    """Waits for the taskbar to file the icon, then promotes it once."""
    for delay in TRAY_PROMOTION_RETRY_SECONDS:
        time.sleep(delay)
        result = tray_promotion.promote_icon()
        if result is tray_promotion.PromotionResult.PENDING:
            continue
        if result is tray_promotion.PromotionResult.PROMOTED:
            icon.visible = False
            icon.visible = True
        logger.info(f'Visibilidad del ícono en la bandeja: {result.value}.')
        return
    logger.info('Visibilidad del ícono en la bandeja: sin cambios.')


def enable_tray_diagnostics() -> None:
    """
    Logs every Shell_NotifyIcon call when EZYPLUGIN_TRAY_DEBUG=1.

    The Windows notification area fails silently: Shell_NotifyIcon returns 0 and
    nothing else reports why the icon never showed up, so the return code is the
    only evidence available while diagnosing a missing tray icon.
    """
    if os.environ.get(TRAY_DEBUG_ENV_VAR) != '1':
        return
    try:
        from pystray import _win32 as tray_backend
        original_notify_icon = tray_backend.win32.Shell_NotifyIcon
    except Exception as error:
        logger.warning(f'No se pudo activar el diagnóstico de la bandeja: {error}')
        return

    def traced_notify_icon(code, *args, **kwargs):
        result = original_notify_icon(code, *args, **kwargs)
        logger.info(f'Diagnóstico de bandeja: Shell_NotifyIcon({code}) -> {result}')
        return result

    tray_backend.win32.Shell_NotifyIcon = traced_notify_icon
    logger.info('Diagnóstico de bandeja activado.')


def run_tray_icon() -> bool:
    """
    Blocks while the tray icon is alive.

    Returns True when the merchant chose "Salir" and False when the tray could
    not be created, so the caller keeps the server alive.
    """
    image = load_tray_image()
    icon = Icon(TRAY_ICON_NAME, image,
                f'{APP_TITLE} · puerto {PORT}', build_tray_menu())
    logger.info(f'Iniciando ícono en la bandeja del sistema ({image.size[0]}px).')
    promote_tray_icon()
    enable_tray_diagnostics()
    try:
        icon.run(setup=on_tray_ready)
        return True
    except Exception as error:
        # pystray fails on sessions without a graphical interface (SSH, CI).
        logger.warning(f'No se pudo mostrar el ícono de la bandeja: {error}')
        logger.info('Manteniendo el servidor activo sin ícono de bandeja.')
        return False


# --- Startup ---------------------------------------------------------------

def ask_autostart_once() -> None:
    """
    Asks once (first manual run) whether the plugin should open with the OS.

    The answer is stored in settings.json so the merchant is never asked again;
    the tray menu keeps the setting available at any time.
    """
    if not autostart.is_supported() or autostart.is_enabled():
        return
    if plugin_settings.get_value(AUTOSTART_QUESTION_KEY):
        return
    if os.environ.get('CI') or os.environ.get('EZYPLUGIN_NO_PROMPT') == '1':
        return

    answer = desktop_notify.ask_yes_no(
        '¿Quieres que el plugin de impresión se abra solo al iniciar el '
        'sistema?\n\nAsí tus tickets se imprimen sin abrirlo a mano cada día.\n\n'
        'Podrás cambiarlo cuando quieras desde el ícono del plugin.'
    )
    if answer is None:
        # No graphical session: ask again on the next run.
        return

    plugin_settings.set_value(AUTOSTART_QUESTION_KEY, True)
    if answer and autostart.enable():
        desktop_notify.notify_user(
            tray_icon,
            'Listo: el plugin se abrirá automáticamente al iniciar el sistema.')


def handle_duplicate_start() -> None:
    """Tells the merchant that the plugin is already running and exits."""
    logger.info('El plugin ya está activo en este equipo; '
                'se cierra esta nueva copia.')
    single_instance.notify_running_instance(PORT)

    if is_silent_start():
        return

    running_version = single_instance.running_version(PORT)
    version_detail = f' (versión {running_version})' if running_version else ''
    desktop_notify.show_message(
        f'El plugin de impresión ya está activo en este equipo{version_detail}.\n\n'
        'Búscalo en la bandeja del sistema, junto al reloj: desde ahí puedes '
        'cambiar sus opciones o cerrarlo.\n\n'
        'No hace falta abrirlo dos veces.'
    )


def run_server() -> None:
    logger.info(f'Iniciando servidor Waitress en el puerto {PORT}.')
    serve(app, host='127.0.0.1', port=PORT)


def wait_until_ready(timeout: float = SERVER_START_TIMEOUT_SECONDS) -> bool:
    """Waits until the local server answers, so failures are not silent."""
    deadline = time.time() + timeout
    while time.time() < deadline:
        if single_instance.is_server_responding(PORT, timeout=0.5):
            return True
        time.sleep(0.3)
    return False


def wait_forever() -> None:
    """Keeps the process alive while the server thread is serving."""
    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        logger.info('Detenido por el usuario.')


def main() -> None:
    logger.info(f'--- Iniciando {APP_TITLE} v{VERSION} ---')
    logger.info(f'Argumentos de inicio: {sys.argv[1:] or "ninguno"}')

    guard = single_instance.SingleInstanceGuard()
    lock_acquired = guard.acquire()

    if not lock_acquired or single_instance.is_server_responding(PORT):
        handle_duplicate_start()
        if lock_acquired:
            guard.release()
        return

    try:
        # The .exe is often moved after the first run: keep the entry honest.
        autostart.refresh_entry()

        server_thread = threading.Thread(target=run_server, name='waitress',
                                         daemon=True)
        server_thread.start()

        if not wait_until_ready():
            logger.error(f'El servidor no respondió en el puerto {PORT}.')
            if not is_silent_start():
                desktop_notify.show_message(
                    f'No se pudo iniciar el plugin en el puerto {PORT}.\n\n'
                    'Revisa si otro programa está usando ese puerto y vuelve a '
                    'abrirlo. Los detalles quedaron en impresion.log.'
                )
            return

        logger.info(f'Servidor activo en http://127.0.0.1:{PORT}')

        if Icon is None or MenuItem is None:
            logger.info('pystray no disponible; ejecutando sin ícono de bandeja.')
            ask_autostart_once()
            wait_forever()
            return

        tray_closed_by_user = run_tray_icon()
        if tray_closed_by_user:
            return
        wait_forever()
    finally:
        guard.release()
        logger.info('Plugin detenido.')


if __name__ == '__main__':
    setup_logging()
    main()
