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

import ipaddress
import logging
import os
import ssl
import subprocess
import sys
import threading
import time
from collections import OrderedDict
from functools import lru_cache
from urllib.parse import parse_qs, urlparse

import requests
import urllib3
from escpos.printer import Dummy
from flask import Flask, jsonify, request
from flask_cors import CORS
from PIL import Image
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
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

VERSION = '1.3.4'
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
# Bands keep a single write small enough for the buffer of these printers; the
# pause is only a cushion, because the head cannot burn paper faster than a few
# kilobytes per second. It used to be the 150 ms the head needs for a band, which
# made a picture wait for the paper twice and was the whole delay on a fast
# printer (90 mm/s). The cushion is now half of what it was, and the last band
# never waits: nothing is queued behind it.
IMAGE_CHUNK_PAUSE_SECONDS = 0.01
# A ticket repeats the same logo on every sale, and a camera photo can weigh
# megabytes: the bands are kept in memory so the next print of that picture only
# writes them again, with no download, resize or dithering.
IMAGE_CACHE_SECONDS = 900
IMAGE_CACHE_SIZE = 8
# A camera photo is decoded at 1/2, 1/4 or 1/8 of its size for free (JPEG only);
# it is going to be shrunk to a few hundred dots anyway.
IMAGE_DRAFT_FACTOR = 2
# Every ticket downloads its logo from the same server, and a TLS handshake is
# the slowest part of that download over the internet: one client is kept alive
# between prints, so only the first ticket of the day pays for the handshake.
# A connection left open by the server shows up as a read error, which is why the
# client retries once before it gives up.
HTTP_RETRY_TOTAL = 1
HTTP_RETRY_BACKOFF_SECONDS = 0.1
HTTP_CONNECTIONS = 4
# The download is checked against the public roots that come inside the package,
# which is all a server of the internet needs. A merchant that serves the POS on
# the local network, or a developer whose site is signed by a local authority,
# has a certificate that no package knows: the picture was thrown away and the
# ticket printed with no logo. The client therefore also trusts the roots of the
# operating system, and as a last resort accepts a server of this machine or of
# its network, where the picture that travels is all that is at stake.
TLS_BUNDLE_FILENAME = 'ca_bundle.pem'
LOCAL_HOST_NAMES = ('localhost', '127.0.0.1', '::1')
LOCAL_HOST_SUFFIXES = ('.test', '.localhost', '.local', '.internal')
TLS_STRICT_ENV_VAR = 'EZYPLUGIN_TLS_STRICT'

logger = logging.getLogger('MiPluginLogger')

# Prepared images: key of the picture and its size -> (moment, ESC/POS bands).
IMAGE_CACHE = OrderedDict()
IMAGE_CACHE_LOCK = threading.Lock()


# --- HTTP ------------------------------------------------------------------

def build_http_session() -> requests.Session:
    """
    Client that keeps the connection to the server open between tickets.

    A ticket used to open a socket and shake hands with the server on every
    print, which over the internet is the longest part of fetching a logo: the
    picture itself is a few kilobytes. The session reuses the connection the
    previous print left ready, and the images are asked for as they are stored —
    a JPEG or a PNG gains nothing from being compressed again.
    """
    session = requests.Session()
    session.headers.update({'Accept-Encoding': 'identity'})

    # Trusted certificates of this machine, not only the public ones.
    bundle = certificate_bundle()

    if bundle:
        session.verify = bundle

    retry = Retry(total=HTTP_RETRY_TOTAL, connect=HTTP_RETRY_TOTAL,
                  read=HTTP_RETRY_TOTAL, status=0,
                  backoff_factor=HTTP_RETRY_BACKOFF_SECONDS,
                  allowed_methods=None)
    adapter = HTTPAdapter(pool_connections=2, pool_maxsize=HTTP_CONNECTIONS,
                          max_retries=retry)
    session.mount('http://', adapter)
    session.mount('https://', adapter)

    return session


# The server answers with several threads at once and a session is not shared
# between them: each thread keeps its own client, and therefore its own open
# connection, from one ticket to the next.
HTTP_CLIENTS = threading.local()


def http_client() -> requests.Session:
    """Client of this thread, opened the first time it needs one."""
    client = getattr(HTTP_CLIENTS, 'session', None)

    if client is None:
        client = build_http_session()
        HTTP_CLIENTS.session = client

    return client


@lru_cache(maxsize=1)
def certificate_bundle() -> str:
    """
    File with every certificate this machine trusts, or an empty text.

    The package only carries the public roots, so a certificate signed by the
    authority of a company network or of a local development site was refused
    and the picture never reached the paper. The roots of the operating system
    are copied next to the public ones once per launch; an empty answer means
    there was nothing to add and the download keeps its usual check.
    """
    try:
        bundle = system_certificates() + public_certificates()
    except Exception as error:
        logger.warning(f'No se pudieron leer los certificados del sistema: {error}')
        return ''

    try:
        path = os.path.join(obtener_directorio_plugins(), TLS_BUNDLE_FILENAME)
        with open(path, 'w', encoding='ascii') as file:
            file.write(bundle)
    except OSError as error:
        logger.warning(f'No se pudo guardar el paquete de certificados: {error}')
        return ''

    return path


def system_certificates() -> str:
    """Roots trusted by the operating system, as PEM (Windows keeps them here)."""
    certificates = []
    seen = set()

    for store in ('ROOT', 'CA'):
        for encoded, kind, trusted in ssl.enum_certificates(store):
            if kind != 'x509_asn' or not trusted or encoded in seen:
                continue

            certificate = ssl.DER_cert_to_PEM_cert(encoded)

            if certificate.startswith('-----BEGIN CERTIFICATE-----'):
                seen.add(encoded)
                certificates.append(certificate)

    return ''.join(certificates)


def public_certificates() -> str:
    """Public roots that come inside the package."""
    with open(requests.certs.where(), 'r', encoding='ascii') as file:
        return file.read()


def is_local_host(host) -> bool:
    """Whether the address is of this machine or of its local network."""
    if not host:
        return False

    host = host.lower().strip('[]')

    if host in LOCAL_HOST_NAMES or host.endswith(LOCAL_HOST_SUFFIXES):
        return True

    try:
        address = ipaddress.ip_address(host)
    except ValueError:
        return False

    return address.is_private or address.is_loopback or address.is_link_local


def may_skip_verification(image_url: str) -> bool:
    """
    Whether the picture may be downloaded without checking the certificate.

    Only for a server of the local network: the picture is the only thing that
    travels, so the worst a false certificate could do is change the logo of a
    ticket. EZYPLUGIN_TLS_STRICT=1 forbids it even there.
    """
    if os.environ.get(TLS_STRICT_ENV_VAR) == '1':
        return False

    try:
        host = urlparse(image_url).hostname
    except ValueError:
        return False

    return is_local_host(host)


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

# GS v 0 m xL xH yL yH: the raster image command every ESC/POS printer reads,
# with the dots of a row running left to right and a set bit meaning ink.
RASTER_COMMAND = b'\x1d\x76\x30\x00'
# The picture of Pillow keeps a black dot as a zero; the printer wants a one.
INK_BITS_TABLE = bytes(255 - value for value in range(256))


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
    Prints an image of the ticket: white paper, black ink, centred on the safe
    zone and sent in bands so the printer buffer never overflows.

    The picture is downloaded and rasterized only once. A logo repeats on every
    sale and a camera photo can weigh megabytes, so the next print of the same
    picture writes the bands it already knows.
    """
    if not arguments or not arguments[0]:
        return

    image_url = arguments[0]
    requested_width = (arguments[1]
                       if len(arguments) > 1 and arguments[1] is not None
                       else None)

    started = time.monotonic()
    cache_key = image_cache_key(image_url, canvas_width, safe_width,
                                requested_width)

    bands = cached_image_bands(cache_key)

    if bands is None:
        bands = build_image_bands(image_url, canvas_width, safe_width,
                                  requested_width)
        if bands:
            remember_image_bands(cache_key, bands)
    else:
        logger.info('Imagen ya preparada en memoria: no se descarga otra vez.')

    if not bands:
        return

    logger.info(f'Imagen lista en {(time.monotonic() - started) * 1000:.0f} ms '
                f'({len(bands)} bandas de {IMAGE_CHUNK_HEIGHT} filas).')

    last_band = len(bands) - 1

    for index, band in enumerate(bands):
        backend.escribir(band)

        # The cushion separates one write from the next one; the last band has
        # nothing behind it, so waiting there only delayed the answer.
        if index < last_band:
            time.sleep(IMAGE_CHUNK_PAUSE_SECONDS)

    # Safety feed so the last lines come out of the printer.
    safety_feed = Dummy()
    safety_feed.text('\n')
    backend.escribir(safety_feed.output)


def image_cache_key(image_url: str, canvas_width: int, safe_width: int,
                    requested_width) -> tuple:
    """
    Identity of the picture, not of the link that carries it.

    The server signs the link of every print with a fresh signature, so the
    address changes on every ticket while the picture does not: the `src`
    parameter is what the picture really is.
    """
    try:
        query = parse_qs(urlparse(image_url).query)
    except ValueError:
        query = {}

    source = (query.get('src') or [image_url])[0]

    return (source, canvas_width, safe_width, requested_width)


def cached_image_bands(cache_key: tuple):
    """Bands prepared for the same picture a moment ago, or None."""
    with IMAGE_CACHE_LOCK:
        entry = IMAGE_CACHE.get(cache_key)

        if entry is None:
            return None

        stored_at, bands = entry

        if time.monotonic() - stored_at > IMAGE_CACHE_SECONDS:
            IMAGE_CACHE.pop(cache_key, None)
            return None

        IMAGE_CACHE.move_to_end(cache_key)
        return bands


def remember_image_bands(cache_key: tuple, bands: list) -> None:
    """Keeps the bands of a picture, dropping the oldest ones."""
    with IMAGE_CACHE_LOCK:
        IMAGE_CACHE[cache_key] = (time.monotonic(), bands)
        IMAGE_CACHE.move_to_end(cache_key)

        while len(IMAGE_CACHE) > IMAGE_CACHE_SIZE:
            IMAGE_CACHE.popitem(last=False)


def build_image_bands(image_url: str, canvas_width: int, safe_width: int,
                      requested_width) -> list:
    """
    ESC/POS bytes of every band of the image, already dithered.

    An empty list means the picture could not be read: a broken logo must never
    stop the ticket from printing.
    """
    try:
        downloaded_at = time.monotonic()
        source_image = download_image(image_url, requested_width, safe_width)
        logger.info(f'Imagen descargada en '
                    f'{(time.monotonic() - downloaded_at) * 1000:.0f} ms '
                    f'({source_image.size[0]}x{source_image.size[1]} px).')

        prepared_at = time.monotonic()
        printed_image = prepare_image(source_image, canvas_width, safe_width,
                                      requested_width)
        logger.info(f'Imagen preparada en '
                    f'{(time.monotonic() - prepared_at) * 1000:.0f} ms '
                    f'({printed_image.size[0]}x{printed_image.size[1]} px).')

        return encode_image_bands(printed_image, canvas_width)

    except Exception as error:
        logger.error(f'Error procesando imagen: {error}')
        return []


def request_image(image_url: str):
    """
    Answer of the server with the picture, ready to be read.

    A certificate that cannot be checked stops a logo from printing, and the
    servers that raise it are the ones of a company network or of a machine
    being set up: the request is repeated without the check when that is the
    case, so the ticket still comes out with its picture.
    """
    try:
        return http_client().get(image_url, stream=True, timeout=(3.05, 20))
    except requests.exceptions.SSLError as error:
        if not may_skip_verification(image_url):
            raise

        # The warning of urllib3 is turned into a line of the plugin log: it
        # would otherwise be written to an output that a window-less program
        # does not have.
        urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
        logger.warning(f'El certificado de {urlparse(image_url).hostname} no se '
                       f'pudo verificar ({error}); se descarga la imagen sin '
                       f'comprobarlo porque el servidor es local.')

        return http_client().get(image_url, stream=True, timeout=(3.05, 20),
                                 verify=False)


def download_image(image_url: str, requested_width, safe_width: int):
    """
    Picture of the address, decoded at the smallest size worth reading.

    A camera photo is normally printed a few hundred dots wide, so Pillow is
    asked to decode a JPEG at 1/2, 1/4 or 1/8 of its size: it looks the same on
    paper and the wait disappears.
    """
    logger.info(f'Descargando imagen: {image_url}')
    response = request_image(image_url)

    try:
        response.raise_for_status()

        image = Image.open(response.raw)
        width, height = image.size

        if width < 1 or height < 1:
            raise ValueError('La imagen no tiene tamaño.')

        if image.format == 'JPEG':
            # The box keeps the shape of the picture: a square one would let the
            # shorter side stop the reduction, which is how a portrait photo
            # ended up decoded at full size.
            draft_width = content_width_for(width, requested_width, safe_width)
            draft_height = max(1, round(draft_width * height / width))
            image.draft(image.mode, (draft_width * IMAGE_DRAFT_FACTOR,
                                     draft_height * IMAGE_DRAFT_FACTOR))

        image.load()
    finally:
        # The picture is already in memory: releasing the answer puts the
        # connection back in the pool, ready for the next ticket.
        response.close()

    return image


def content_width_for(source_width: int, requested_width,
                      safe_width: int) -> int:
    """Width in dots the picture is printed at, never wider than the paper."""
    target_width = (int(requested_width) if requested_width is not None
                    else source_width)

    return max(1, min(target_width, safe_width))


def prepare_image(source_image, canvas_width: int, safe_width: int,
                  requested_width):
    """
    The picture as the printer draws it: transparency is paper, the content fits
    the safe zone, the paper around it is white and only ink is left.
    """
    source_width, source_height = source_image.size
    content_width = content_width_for(source_width, requested_width, safe_width)
    content_height = max(1, round(content_width * source_height / source_width))

    scaled_image = shrink_image(flatten_image(source_image), content_width,
                                content_height)

    # A picture as wide as the paper has no margin to paint: the canvas, its
    # white fill and the copy would only be thrown away.
    if content_width == canvas_width:
        return dither_image(scaled_image)

    canvas_image = Image.new('L', (canvas_width, content_height), 255)
    canvas_image.paste(scaled_image, ((canvas_width - content_width) // 2, 0))

    return dither_image(canvas_image)


def dither_image(image):
    """Black ink or paper, the way the single-colour head sees the picture."""
    return image.convert('1', dither=Image.Dither.FLOYDSTEINBERG)


def flatten_image(image):
    """
    Draws the picture over white paper as a single tone, so no transparency is
    left.

    The head has one ink, so the colour of a pixel is already lost: a lone tone
    carries what the paper will show, and moving a third of the bytes of an
    RGB picture around is what made a camera photo feel slow.
    """
    has_alpha = image.mode in ('RGBA', 'LA') or (
        image.mode == 'P' and 'transparency' in image.info)

    if not has_alpha:
        return image.convert('L')

    with_alpha = image.convert('RGBA')
    paper = Image.new('L', with_alpha.size, 255)
    paper.paste(with_alpha.convert('L'), mask=with_alpha.split()[3])

    return paper


def shrink_image(image, width: int, height: int):
    """
    Scales the picture to the printed size.

    A big downscale is done in two steps —an integer box reduction, which is
    very fast, and one last Lanczos resize— because a single Lanczos pass over a
    camera photo is what made printing a picture feel slow.
    """
    factor = image.width // width if width > 0 else 1

    if factor >= 2 and image.height // factor >= height:
        image = image.reduce(factor)

    if image.size != (width, height):
        image = image.resize((width, height), Image.Resampling.LANCZOS)

    return image


def encode_image_bands(image, canvas_width: int) -> list:
    """
    ESC/POS bytes of the picture, band by band.

    The command is written here instead of asking python-escpos for it: the
    library rebuilds every band as a new picture —RGBA, then white paper, then
    grey, then inverted, then black and white again— before it emits the same
    eight bytes of header that this function needs.
    """
    rows = ink_bits(image, canvas_width)
    row_bytes = (canvas_width + 7) // 8
    bands = []

    for top in range(0, image.size[1], IMAGE_CHUNK_HEIGHT):
        height = min(IMAGE_CHUNK_HEIGHT, image.size[1] - top)
        band_rows = rows[top * row_bytes:(top + height) * row_bytes]

        bands.append(RASTER_COMMAND
                     + row_bytes.to_bytes(2, 'little')
                     + height.to_bytes(2, 'little')
                     + band_rows)

    return bands


def ink_bits(image, canvas_width: int) -> bytes:
    """
    The picture as the head reads it: one bit per dot, rows left to right, and a
    bit set where paper is burned.
    """
    row_bytes = (canvas_width + 7) // 8
    padded_width = row_bytes * 8

    bits = image

    if bits.width != padded_width:
        # The bits that fill the last byte of a row are paper, never ink.
        bits = Image.new('1', (padded_width, bits.height), 1)
        bits.paste(image, (0, 0))

    # A black dot is a zero in the picture of Pillow and a one for the printer.
    return bits.tobytes().translate(INK_BITS_TABLE)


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
