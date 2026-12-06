"""
PodArca 1.1 — descargador de iVoox: canales completos, listas y episodios sueltos.
"Tus podcasts, a salvo."

Requisitos:  pip install -r requirements.txt
Compilar:    construir.bat   (podarca.ico y podarca.png deben estar junto al script)
"""
NOMBRE_CONFIG = "PodArca"
import csv
import datetime
import io
import json
import os
import queue
import random
import re
import subprocess
import sys
import threading
import time
from collections import deque
from pathlib import Path
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup

# curl_cffi imita la conexión TLS de un Chrome real. iVoox responde 502 a los
# programas que no "parecen" un navegador, así que es MUY recomendable instalarlo.
try:
    from curl_cffi import requests as cffi_requests
except ImportError:  # sin curl_cffi se usa requests con cabeceras de navegador
    cffi_requests = None

try:
    import browser_cookie3
except ImportError:
    browser_cookie3 = None

try:
    from playwright.sync_api import sync_playwright
except ImportError:
    sync_playwright = None

try:  # etiquetas ID3 y carátula (opcional)
    from mutagen.id3 import ID3, ID3NoHeaderError, TIT2, TALB, TPE1, TDRC, TRCK, APIC, WOAS
except ImportError:
    ID3 = None
try:
    from mutagen.mp3 import MP3
except ImportError:
    MP3 = None

try:  # Excel con portadas (opcional: sin ellos se genera un CSV)
    from openpyxl import Workbook
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.comments import Comment
    from PIL import Image as PILImage
except ImportError:
    Workbook = None

import tkinter as tk
from tkinter import ttk, messagebox, filedialog, scrolledtext

# ---------------------------------------------------------------------------
# Configuración
# ---------------------------------------------------------------------------
BASE_URL = "https://www.ivoox.com"
DOMINIO_COOKIES = ".ivoox.com"
URL_USUARIO = BASE_URL + "/ajx-render_v9_getSessionUserId_1.html"   # {"userId": 0} sin sesión
USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/130.0.0.0 Safari/537.36"
)
TIMEOUT = (10, 30)          # (conexión, lectura) en segundos
MAX_PAGINAS = 1000          # tope de seguridad para no entrar en bucle infinito
CHUNK = 64 * 1024           # 64 KB por bloque de descarga
REGISTRO = ".ivoox_descargados.txt"   # ids ya descargados (permite reanudar rápido)
LIMITE_LOGIN = 15 * 60      # segundos máximos con la ventana de inicio de sesión abierta
ARCHIVO_LOG = "ivoox_descarga.log"    # registro de cada ejecución, en la carpeta del canal
AVISO_SIN_ACCESO = 3        # "sin acceso" seguidos que hacen sospechar de la sesión
INTENTOS_AUDIO = 3          # intentos por episodio cuando se corta la descarga
MAX_IMAGEN = 5 * 1024 * 1024

# Lista de episodios
ARCHIVO_XLSX = "episodios.xlsx"
ARCHIVO_CSV = "episodios.csv"         # alternativa sin imágenes
ARCHIVO_DATOS = ".ivoox_episodios.json"   # datos de la lista (el Excel se genera a partir de ellos)
CARPETA_PORTADAS = "portadas"
PORTADA_CANAL = "_canal.jpg"          # portada del propio canal (para la Biblioteca)
CAMPOS = ["Número", "Título", "Fecha publicación", "Duración", "Mecenas", "Estado", "Detalle", "Archivo",
          "Portada", "URL portada", "URL episodio", "ID iVoox", "Descripción"]
ESTADO_OK = "Descargado"
ESTADO_FALLIDO = "Descarga fallida"
ESTADO_SIN_ACCESO = "Sin acceso (mecenas)"
SIN_PORTADA = "(sin portada)"
SIN_DESCRIPCION = "(sin descripción)"
MAX_CELDA = 32767                     # máximo de caracteres de una celda de Excel
MECENAS_SI = "Sí"
MECENAS_BLOQUEADO = "Sí 🔒 requiere mecenas"
AVISO_SIN_SESION = ("Episodio exclusivo para mecenas: no se ha descargado porque no había sesión "
                    "iniciada. Inicia sesión con tu cuenta de mecenas y pulsa «Reintentar fallidos».")
AVISO_SIN_PERMISO = ("Episodio exclusivo para mecenas, pero iVoox no lo entrega con tu sesión: "
                     "tu cuenta no apoya este canal o la sesión ha caducado.")
LADO_MINIATURA = 80                   # píxeles de la portada dentro del Excel
EXPORTAR_CADA = 20                    # regenerar el Excel cada N cambios durante la descarga
EXTENSIONES_IMAGEN = {"image/jpeg": ".jpg", "image/jpg": ".jpg", "image/png": ".png",
                      "image/webp": ".webp", "image/gif": ".gif"}

RE_EPISODIO = re.compile(r"_rf_(\d+)_")
RE_PAGINA = re.compile(r"_(\d+)\.html$")
RE_PUBDATE = re.compile(r'data-prm-pubdate="(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})')
RE_DURACION_ISO = re.compile(r'"duration"\s*:\s*"PT(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?"')


class DescargaCancelada(Exception):
    """Se lanza cuando el usuario pulsa Finalizar."""


class NoDisponible(Exception):
    """El servidor responde con un error HTTP para esa URL (no merece la pena reintentar)."""


# ---------------------------------------------------------------------------
# Cookies de sesión (autenticación de mecenas)
# ---------------------------------------------------------------------------
def parsear_cookies(texto):
    """
    Convierte en {nombre: valor} cualquiera de estos formatos:
      - cabecera "Cookie" copiada del navegador:  a=1; b=2
      - archivo cookies.txt (formato Netscape, extensiones "Get cookies.txt")
      - JSON exportado por extensiones tipo "Cookie-Editor"
    Solo se quedan las cookies de ivoox.com.
    """
    texto = (texto or "").strip()
    if not texto:
        return {}
    if texto.lower().startswith("cookie:"):
        texto = texto[7:].strip()

    # JSON (Cookie-Editor, EditThisCookie...)
    if texto[:1] in "[{":
        try:
            datos = json.loads(texto)
            if isinstance(datos, dict):
                datos = datos.get("cookies", [datos])
            return {c["name"]: str(c["value"]) for c in datos
                    if "name" in c and "value" in c and "ivoox" in c.get("domain", "ivoox")}
        except (ValueError, TypeError, KeyError):
            pass

    # Netscape cookies.txt: dominio \t flag \t ruta \t secure \t expira \t nombre \t valor
    lineas = [l for l in texto.splitlines() if l.strip()]
    if any(l.count("\t") >= 6 for l in lineas):
        cookies = {}
        for l in lineas:
            if l.startswith("#") and not l.startswith("#HttpOnly_"):
                continue
            partes = l.split("\t")
            if len(partes) >= 7 and "ivoox" in partes[0]:
                cookies[partes[5]] = partes[6].strip()
        return cookies

    # Cabecera "a=1; b=2"
    cookies = {}
    for trozo in re.split(r";\s*|\n", texto):
        if "=" in trozo:
            nombre, valor = trozo.split("=", 1)
            if nombre.strip():
                cookies[nombre.strip()] = valor.strip()
    return cookies


def cookies_del_navegador(navegador):
    """Lee las cookies de ivoox.com del navegador indicado (requiere browser_cookie3)."""
    if browser_cookie3 is None:
        raise RuntimeError("Falta el módulo browser_cookie3.\nInstálalo con:  pip install browser_cookie3")
    funciones = {"Firefox": browser_cookie3.firefox, "Chrome": browser_cookie3.chrome,
                 "Edge": browser_cookie3.edge, "Brave": browser_cookie3.brave,
                 "Opera": browser_cookie3.opera}
    try:
        tarro = funciones[navegador](domain_name="ivoox.com")
    except Exception as e:
        raise RuntimeError(
            f"No se pudieron leer las cookies de {navegador}: {e}\n\n"
            "Cierra el navegador del todo y vuelve a intentarlo. Chrome y Edge recientes cifran "
            "sus cookies y suelen impedirlo: usa mejor el botón 'Iniciar sesión…'."
        ) from e
    return {c.name: c.value for c in tarro}


def sesion_con_navegador(listo, cancelar, avisar=lambda msg: None, limite=LIMITE_LOGIN):
    """
    Abre una ventana de navegador real (Edge, Chrome o Chromium) en iVoox para que
    el usuario inicie sesión con normalidad. Termina cuando:
      - se activa `listo` (el usuario pulsó "Ya he iniciado sesión"), o
      - el usuario cierra la ventana del navegador.
    Devuelve las cookies de ivoox.com, o {} si se canceló.
    La contraseña la teclea el usuario en la web de iVoox: el programa nunca la ve.
    """
    if sync_playwright is None:
        raise RuntimeError("Falta el módulo playwright.\nInstálalo con:  pip install playwright")

    with sync_playwright() as p:
        navegador, fallos = None, []
        for canal in ("msedge", "chrome", None):   # None = Chromium de Playwright, si está instalado
            try:
                opciones = {"headless": False, "args": ["--disable-blink-features=AutomationControlled"]}
                if canal:
                    opciones["channel"] = canal
                navegador = p.chromium.launch(**opciones)
                break
            except Exception as e:
                fallos.append(f"{canal or 'chromium'}: {str(e).splitlines()[0]}")
        if navegador is None:
            raise RuntimeError("No se pudo abrir ningún navegador (Edge, Chrome ni Chromium).\n\n"
                               + "\n".join(fallos))

        cookies = {}
        try:
            contexto = navegador.new_context(locale="es-ES", viewport=None)
            pagina = contexto.new_page()
            avisar("Abriendo iVoox…")
            try:
                pagina.goto(BASE_URL + "/", wait_until="domcontentloaded", timeout=60_000)
            except Exception:
                pass  # si la portada tarda, el usuario puede seguir navegando igualmente
            avisar("Inicia sesión en la ventana del navegador y después pulsa 'Ya he iniciado sesión'.")

            fin = time.monotonic() + limite
            while time.monotonic() < fin:
                if cancelar.is_set():
                    return {}
                try:
                    abiertas = [pg for pg in contexto.pages if not pg.is_closed()]
                    if not navegador.is_connected() or not abiertas:
                        break                                   # ventana cerrada por el usuario
                    cookies = {c["name"]: c["value"] for c in contexto.cookies(BASE_URL)}
                    if listo.is_set():
                        break
                    abiertas[0].wait_for_timeout(700)           # deja a Playwright atender eventos
                except Exception:
                    break                                       # el navegador se ha cerrado
            else:
                raise RuntimeError("Se agotó el tiempo para iniciar sesión.")
        finally:
            try:
                navegador.close()
            except Exception:
                pass
        return cookies


def sesion_activa(cookies):
    """True si iVoox reconoce la sesión; False si no; None si no se pudo comprobar."""
    if not cookies:
        return False
    uid = ClienteHTTP(reintentos=2, cookies=cookies).usuario_id()
    return None if uid is None else uid > 0


# ---------------------------------------------------------------------------
# Guardar la sesión y la configuración entre ejecuciones
# ---------------------------------------------------------------------------
def _carpeta_config():
    if sys.platform == "win32":
        base = Path(os.environ.get("APPDATA") or Path.home())
    else:
        base = Path(os.environ.get("XDG_CONFIG_HOME") or Path.home() / ".config")
    return base / NOMBRE_CONFIG


ARCHIVO_SESION = _carpeta_config() / "sesion.dat"
ARCHIVO_CONFIG = _carpeta_config() / "config.json"


def _dpapi(datos, cifrar):
    """Cifra/descifra con DPAPI: solo tu usuario de Windows, en este equipo, puede leerlo."""
    import ctypes
    from ctypes import wintypes

    class BLOB(ctypes.Structure):
        _fields_ = [("cbData", wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]

    buf = ctypes.create_string_buffer(datos, len(datos))
    entrada = BLOB(len(datos), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)))
    salida = BLOB()
    crypt32 = ctypes.windll.crypt32
    if cifrar:
        ok = crypt32.CryptProtectData(ctypes.byref(entrada), "PodArca", None, None,
                                      None, 0, ctypes.byref(salida))
    else:
        ok = crypt32.CryptUnprotectData(ctypes.byref(entrada), None, None, None,
                                        None, 0, ctypes.byref(salida))
    if not ok:
        raise OSError("DPAPI no pudo procesar la sesión guardada")
    try:
        return ctypes.string_at(salida.pbData, salida.cbData)
    finally:
        ctypes.windll.kernel32.LocalFree(salida.pbData)


def guardar_sesion(cookies, archivo=ARCHIVO_SESION):
    archivo.parent.mkdir(parents=True, exist_ok=True)
    datos = json.dumps({"cookies": cookies, "guardada": time.time()}).encode("utf-8")
    if sys.platform == "win32":
        datos = b"DPAPI1" + _dpapi(datos, cifrar=True)
    archivo.write_bytes(datos)
    if sys.platform != "win32":
        os.chmod(archivo, 0o600)   # fuera de Windows, al menos que solo lo lea tu usuario


def cargar_sesion(archivo=ARCHIVO_SESION):
    """Devuelve (cookies, fecha) o ({}, None) si no hay sesión guardada o no se puede leer."""
    try:
        datos = archivo.read_bytes()
        if datos.startswith(b"DPAPI1"):
            datos = _dpapi(datos[6:], cifrar=False)
        info = json.loads(datos.decode("utf-8"))
        return dict(info.get("cookies") or {}), info.get("guardada")
    except (OSError, ValueError, AttributeError):
        return {}, None


def borrar_sesion(archivo=ARCHIVO_SESION):
    try:
        archivo.unlink()
    except FileNotFoundError:
        pass


def cargar_config(archivo=ARCHIVO_CONFIG):
    try:
        datos = json.loads(archivo.read_text(encoding="utf-8"))
        return datos if isinstance(datos, dict) else {}
    except (OSError, ValueError):
        return {}


def guardar_config(datos, archivo=ARCHIVO_CONFIG):
    try:
        archivo.parent.mkdir(parents=True, exist_ok=True)
        archivo.write_text(json.dumps(datos, ensure_ascii=False, indent=2), encoding="utf-8")
    except OSError:
        pass


# ---------------------------------------------------------------------------
# Utilidades HTTP
# ---------------------------------------------------------------------------
CABECERAS_NAVEGADOR = {
    "User-Agent": USER_AGENT,
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8",
    "Accept-Language": "es-ES,es;q=0.9,en;q=0.8",
    "Upgrade-Insecure-Requests": "1",
    "Sec-Fetch-Dest": "document",
    "Sec-Fetch-Mode": "navigate",
    "Sec-Fetch-Site": "same-origin",
    "Sec-Fetch-User": "?1",
    "sec-ch-ua": '"Chromium";v="130", "Google Chrome";v="130", "Not?A_Brand";v="99"',
    "sec-ch-ua-mobile": "?0",
    "sec-ch-ua-platform": '"Windows"',
}
REINTENTABLES = {429, 500, 502, 503, 504}
ERRORES_RED = (requests.RequestException,) + ((cffi_requests.RequestsError,) if cffi_requests else ())
ERRORES_DESCARGA = (OSError, ValueError) + ERRORES_RED


class ClienteHTTP:
    """Sesión HTTP que se hace pasar por Chrome, reintenta errores y lleva las cookies de sesión."""

    def __init__(self, dormir=time.sleep, reintentos=5, cookies=None):
        self.dormir = dormir                # función de espera (interrumpible desde la UI)
        self.reintentos = reintentos
        self.usa_cffi = cffi_requests is not None
        if self.usa_cffi:
            self.s = cffi_requests.Session(impersonate="chrome")
            self.s.headers.update({"Accept-Language": CABECERAS_NAVEGADOR["Accept-Language"]})
            self.timeout = 30
        else:
            self.s = requests.Session()
            self.s.headers.update(CABECERAS_NAVEGADOR)
            self.timeout = TIMEOUT
        self.poner_cookies(cookies)

    def poner_cookies(self, cookies):
        for nombre, valor in (cookies or {}).items():
            self.s.cookies.set(nombre, valor, domain=DOMINIO_COOKIES, path="/")

    def calentar(self):
        """Visita la portada para obtener cookies, como haría un navegador."""
        try:
            self.get(BASE_URL + "/", reintentos=1).close()
        except ERRORES_RED:
            pass

    def usuario_id(self):
        """Id del usuario de la sesión (0 = sin sesión) o None si no se pudo comprobar."""
        try:
            r = self.get(URL_USUARIO, reintentos=2,
                         headers={"X-Requested-With": "XMLHttpRequest", "Accept": "application/json"})
            datos = r.json() if r.status_code == 200 else None
            r.close()
            return int(datos["userId"]) if isinstance(datos, dict) and "userId" in datos else None
        except (ValueError, TypeError, KeyError) + ERRORES_RED:
            return None

    def get(self, url, stream=False, reintentos=None, headers=None):
        intentos = reintentos or self.reintentos
        for intento in range(1, intentos + 1):
            try:
                r = self.s.get(url, stream=stream, timeout=self.timeout, allow_redirects=True,
                               headers=headers)
            except ERRORES_RED:
                if intento == intentos:
                    raise
                self.dormir(3 * intento)
                continue
            if r.status_code in REINTENTABLES and intento < intentos:
                espera = r.headers.get("Retry-After", "")
                r.close()
                self.dormir(int(espera) if espera.isdigit() else 3 * intento + random.uniform(0, 2))
                continue
            return r


# ---------------------------------------------------------------------------
# Lectura de las páginas de iVoox
# ---------------------------------------------------------------------------
def limpiar_nombre(texto, max_len=180):
    """Nombre de archivo válido en Windows: sin caracteres prohibidos ni punto/espacio final."""
    limpio = re.sub(r'[\\/*?:"<>|\x00-\x1f]', "", texto or "")
    limpio = re.sub(r"\s+", " ", limpio).strip()
    limpio = limpio[:max_len].rstrip(". ")
    return limpio or "sin_titulo"


def url_pagina(url_canal, n):
    """Devuelve la URL de la página n del canal (…_1.html, …_2.html, …)."""
    url = url_canal.strip().split("#")[0].split("?")[0]
    if RE_PAGINA.search(url):
        return RE_PAGINA.sub(f"_{n}.html", url)
    if url.endswith(".html"):
        return url[:-5] + f"_{n}.html"
    raise ValueError("La URL no parece la de un canal de iVoox (debe terminar en .html).")


def extraer_episodios(html):
    """
    Lista ordenada y sin duplicados de (audio_id, url_episodio, titulo_provisional).
    Cada episodio tiene varios enlaces (portada, título...): se usa el que tenga texto.
    """
    soup = BeautifulSoup(html, "html.parser")
    orden, datos = [], {}
    for a in soup.find_all("a", href=RE_EPISODIO):
        href = a.get("href") or ""
        m = RE_EPISODIO.search(href)
        if not m:
            continue
        audio_id = m.group(1)
        titulo, prioridad = (a.get("title") or a.get_text(" ", strip=True) or "").strip(), 2
        if not titulo:                       # enlace de la portada: el título está en el "alt"
            img = a.find("img", alt=True)
            titulo, prioridad = (img["alt"] if img else "").strip(), 1
        if audio_id not in datos:
            orden.append(audio_id)
            datos[audio_id] = [urljoin(BASE_URL, href), titulo, prioridad if titulo else 0]
        elif titulo and prioridad > datos[audio_id][2]:
            datos[audio_id][1:] = [titulo, prioridad]
    return [(i, datos[i][0], datos[i][1]) for i in orden]


def urls_audio(audio_id, html=""):
    """
    Posibles URLs del MP3, por orden de preferencia.

    /listen_mn_<id>_1.mp3 es la "mediaUrl"/"downloadUrl" que usa la propia web y
    redirige al MP3 real. En episodios exclusivos para fans, iVoox solo entrega el
    audio si la petición lleva la sesión del mecenas.
    (La ruta "_md_<id>_wp_1.mp3" que aparece en la página NO es audio: redirige a la
    ficha del episodio, por eso ya no se usa.)
    """
    candidatas = [f"{BASE_URL}/listen_mn_{audio_id}_1.mp3"]
    texto = html.replace("\\u002F", "/").replace("\\/", "/")
    for ruta in re.findall(rf'["\'](/?[^"\'\s<>]*_{audio_id}_[^"\'\s<>]*\.mp3[^"\'\s<>]*)["\']', texto):
        if "_md_" not in ruta:
            candidatas.append(urljoin(BASE_URL + "/", ruta))
    return list(dict.fromkeys(candidatas))  # sin duplicados, conservando el orden


# --- Datos internos de la página (window.__NUXT__) -------------------------
def _saltar_cadena(s, i):
    """s[i] es una comilla: devuelve la posición justo después de la cadena."""
    q, i = s[i], i + 1
    while i < len(s):
        if s[i] == "\\":
            i += 2
            continue
        if s[i] == q:
            return i + 1
        i += 1
    return i


def _cerrar(s, i, abre, cierra):
    """s[i] == abre: devuelve la posición del cierre correspondiente (saltando cadenas)."""
    nivel = 0
    while i < len(s):
        c = s[i]
        if c in "\"'":
            i = _saltar_cadena(s, i)
            continue
        if c in "{[(":
            nivel += 1
        elif c in "}])":
            nivel -= 1
            if nivel == 0:
                return i
        i += 1
    return -1


def _literal_js(t):
    t = t.strip()
    if not t:
        return None
    if t[0] in "\"'":
        try:
            return json.loads(t if t[0] == '"' else '"' + t[1:-1].replace('"', '\\"') + '"')
        except ValueError:
            return t[1:-1]
    if t in ("!0", "true"):
        return True
    if t in ("!1", "false"):
        return False
    if t in ("null", "void 0", "undefined"):
        return None
    try:
        return float(t) if any(c in t for c in ".eE") else int(t)
    except ValueError:
        try:
            return json.loads(t)
        except ValueError:
            return t


def leer_nuxt(html):
    """
    La web de iVoox (Nuxt) incluye sus datos como
        window.__NUXT__=(function(a,b,…){return {…audio:{title:E,uploadDate:t,…}…}}(false,null,…))
    Devuelve (cuerpo, valores) donde `valores` asigna cada parámetro a su valor, o (None, {}).
    """
    ini = html.find("window.__NUXT__=(function(")
    if ini < 0:
        return None, {}
    p_ini = html.index("(", ini + len("window.__NUXT__=(function"))
    p_fin = html.index(")", p_ini)
    params = [p.strip() for p in html[p_ini + 1:p_fin].split(",")]
    c_ini = html.index("{", p_fin)
    c_fin = _cerrar(html, c_ini, "{", "}")
    if c_fin < 0 or html[c_fin + 1:c_fin + 2] != "(":
        return None, {}
    a_fin = _cerrar(html, c_fin + 1, "(", ")")
    if a_fin < 0:
        return None, {}
    args, nivel, actual, i, s = [], 0, c_fin + 2, c_fin + 2, html
    while i < a_fin:
        c = s[i]
        if c in "\"'":
            i = _saltar_cadena(s, i)
            continue
        if c in "{[(":
            nivel += 1
        elif c in "}])":
            nivel -= 1
        elif c == "," and nivel == 0:
            args.append(s[actual:i])
            actual = i + 1
        i += 1
    args.append(s[actual:a_fin])
    valores = {p: _literal_js(a) for p, a in zip(params, args)}
    return html[c_ini:c_fin + 1], valores


RE_VALOR_JS = r'("(?:[^"\\]|\\.)*"|!0|!1|-?\d+(?:\.\d+)?|[A-Za-z_$][\w$]*)'


def datos_audio_nuxt(html):
    """Campos del episodio principal según los datos internos: title, uploadDate, duration…"""
    try:
        cuerpo, valores = leer_nuxt(html)
    except ValueError:
        return {}
    if not cuerpo:
        return {}
    pos = cuerpo.find("audio:{id:")
    if pos < 0:
        return {}
    trozo = cuerpo[pos:pos + 6000]
    datos = {}
    for campo in ("title", "uploadDate", "duration", "image", "audioPaid", "isSample"):
        m = re.search(r"[{,]" + campo + r":" + RE_VALOR_JS, trozo)
        if not m:
            continue
        token = m.group(1)
        if re.fullmatch(r"[A-Za-z_$][\w$]*", token) and token not in ("true", "false", "null"):
            datos[campo] = valores.get(token)
        else:
            datos[campo] = _literal_js(token)
    return datos


def _hora_espana(anio, mes, dia, hora, minuto):
    """Convierte una fecha UTC a la hora peninsular (CET/CEST) sin depender de tzdata."""
    utc = datetime.datetime(anio, mes, dia, hora, minuto)

    def ultimo_domingo(m):
        d = datetime.datetime(anio, m + 1, 1) - datetime.timedelta(days=1)
        return d - datetime.timedelta(days=(d.weekday() + 1) % 7)

    verano = ultimo_domingo(3).replace(hour=1) <= utc < ultimo_domingo(10).replace(hour=1)
    return utc + datetime.timedelta(hours=2 if verano else 1)


def _texto_plano(texto):
    """Quita el HTML de una descripción conservando los párrafos y las direcciones de los enlaces."""
    texto = (texto or "").replace("\r\n", "\n").replace("\r", "\n")
    if re.search(r"</?(a|p|br|div|span|b|i|em|strong|ul|ol|li)\b[^>]*>", texto, re.I):
        texto = re.sub(r"(?i)<br\s*/?>|</(p|div|li)>", "\n", texto)
        soup = BeautifulSoup(texto, "html.parser")
        for a in soup.find_all("a", href=True):
            visible, href = a.get_text(strip=True), a["href"].strip()
            sin_esquema = re.sub(r"^https?://(www\.)?", "", href).rstrip("/")
            if href.startswith("http") and re.sub(r"^https?://(www\.)?|/$", "", visible) not in sin_esquema:
                a.append(f" ({href})")
        texto = soup.get_text()
    texto = re.sub(r"[\x00-\x08\x0b-\x1f]", "", texto.replace("\xa0", " "))   # Excel no los admite
    texto = re.sub(r"[ \t]+\n", "\n", texto)
    return re.sub(r"\n{3,}", "\n\n", texto).strip()


def extraer_descripcion(html):
    """
    Descripción completa del episodio, con los enlaces que iVoox añade antes y después.
    Devuelve "" si el episodio no tiene, o None si la página no permite saberlo.
    """
    try:
        cuerpo, valores = leer_nuxt(html or "")
    except ValueError:
        cuerpo, valores = None, {}
    pos = cuerpo.find("audio:{id:") if cuerpo else -1
    if pos >= 0:
        fin = _cerrar(cuerpo, pos + len("audio:"), "{", "}")
        audio = cuerpo[pos:fin] if fin > 0 else cuerpo[pos:]

        def campo(nombre):
            m = re.search(r"[{,]" + nombre + r":" + RE_VALOR_JS, audio)
            v = _resolver(m.group(1), valores) if m else None
            return v if isinstance(v, str) else ""

        def enlaces(nombre):
            m = re.search(r"[{,]" + nombre + r":\[", audio)
            if not m:
                return []
            ini = m.end() - 1
            dentro = audio[ini + 1:max(ini + 1, _cerrar(audio, ini, "[", "]"))]
            vals = [_resolver(t, valores) for t in re.findall(RE_VALOR_JS, dentro)]
            return [v for v in vals if isinstance(v, str)]

        partes = enlaces("preDescriptionLinks") + [campo("description")] + enlaces("postDescriptionLinks")
        return "\n\n".join(t for t in (_texto_plano(p) for p in partes) if t)

    # de reserva: los datos estructurados (JSON-LD) de la página
    soup = BeautifulSoup(html or "", "html.parser")
    for script in soup.find_all("script", type="application/ld+json"):
        try:
            datos = json.loads(script.string or "", strict=False)
        except ValueError:
            continue
        nodos = datos.get("@graph", [datos]) if isinstance(datos, dict) else datos
        for nodo in nodos if isinstance(nodos, list) else []:
            if isinstance(nodo, dict) and nodo.get("@type") == "PodcastEpisode" and nodo.get("description"):
                return _texto_plano(str(nodo["description"]))
    return None


def extraer_info_episodio(html, audio_id, titulo_provisional):
    """
    Título, fecha (AAAA-MM-DD), duración (segundos), portada y si es de pago/muestra,
    a partir de la ficha del episodio. Usa los datos internos y, de reserva, las
    etiquetas visibles de la página.
    """
    info = {"titulo": None, "fecha": None, "duracion": None, "imagen": None,
            "de_pago": False, "muestra": False, "podcast": None, "descripcion": None}
    if not html:
        info["titulo"] = titulo_provisional or f"audio_{audio_id}"
        return info
    nuxt = datos_audio_nuxt(html)
    soup = BeautifulSoup(html, "html.parser")

    # Título
    titulo = nuxt.get("title") if isinstance(nuxt.get("title"), str) else None
    if not titulo:
        prm = soup.find(attrs={"data-prm-title": True})
        titulo = prm["data-prm-title"].strip() if prm else None
    if not titulo:
        h1 = soup.find("h1")
        titulo = h1.get_text(strip=True) if h1 else None
    if not titulo:
        og = soup.find("meta", property="og:title")
        titulo = og["content"].split(" - ")[0].strip() if og and og.get("content") else None
    info["titulo"] = titulo or titulo_provisional or f"audio_{audio_id}"

    # Fecha de publicación (uploadDate ya viene en hora española)
    fecha = nuxt.get("uploadDate")
    if isinstance(fecha, str) and re.match(r"\d{4}-\d{2}-\d{2}", fecha):
        info["fecha"] = fecha[:10]
    else:
        m = RE_PUBDATE.search(html)          # viene en UTC: 23:01Z del 3 = 00:01 del 4 en España
        if m:
            info["fecha"] = _hora_espana(*map(int, m.groups())).strftime("%Y-%m-%d")

    # Duración
    dur = nuxt.get("duration")
    if isinstance(dur, (int, float)) and dur > 0:
        info["duracion"] = int(dur)
    else:
        m = RE_DURACION_ISO.search(html)
        if m and any(m.groups()):
            h, mi, s = (int(x or 0) for x in m.groups())
            info["duracion"] = h * 3600 + mi * 60 + s

    # Portada
    img = nuxt.get("image") if isinstance(nuxt.get("image"), str) else None
    if not img:
        og = soup.find("meta", property="og:image") or soup.find("meta", attrs={"name": "twitter:image"})
        img = (og.get("content") or "").strip() if og else None
    if img and img.startswith("//"):
        img = "https:" + img
    info["imagen"] = img if img and img.startswith("http") else None

    prm = soup.find(attrs={"data-prm-podname": True})
    if prm and prm["data-prm-podname"].strip():
        info["podcast"] = prm["data-prm-podname"].strip()
    info["de_pago"] = nuxt.get("audioPaid") is True
    info["muestra"] = nuxt.get("isSample") is True
    descripcion = extraer_descripcion(html)
    if descripcion is not None:
        info["descripcion"] = descripcion[:MAX_CELDA] or SIN_DESCRIPCION
    return info


def extraer_nombre_canal(html):
    """Nombre del podcast a partir de la página del canal."""
    soup = BeautifulSoup(html, "html.parser")
    h1 = soup.find("h1")
    if h1 and h1.get_text(strip=True):
        return h1.get_text(strip=True)
    og = soup.find("meta", property="og:title")
    if og and og.get("content"):
        return og["content"].split(" - ")[0].strip()
    return ""


def extraer_info_canal(html):
    """Nombre, autor, portada y nº de episodios de la página de un canal."""
    soup = BeautifulSoup(html or "", "html.parser")
    info = {"nombre": extraer_nombre_canal(html or ""), "autor": "", "imagen": None, "episodios": None}
    og = soup.find("meta", property="og:image")
    if og and (og.get("content") or "").startswith("http"):
        info["imagen"] = og["content"].strip()
    for div in soup.find_all("div"):
        texto = div.get_text(" ", strip=True)
        if texto.startswith("Por ") and len(texto) < 120 and div.find("a"):
            info["autor"] = re.sub(r"^Por\s+", "", div.find("a").get_text(" ", strip=True))
            break
    try:
        cuerpo, valores = leer_nuxt(html or "")
    except ValueError:
        cuerpo, valores = None, {}
    if not cuerpo:      # listas (páginas antiguas): "N Episodios" en el texto
        m = re.search(r"(\d[\d.]*)\s*Episodios", soup.get_text(" ", strip=True))
        if m:
            info["episodios"] = int(m.group(1).replace(".", ""))
    if cuerpo:
        m = re.search(r"numAudios:" + RE_VALOR_JS, cuerpo)
        if m:
            v = valores.get(m.group(1)) if re.fullmatch(r"[A-Za-z_$][\w$]*", m.group(1)) else _literal_js(m.group(1))
            if isinstance(v, int):
                info["episodios"] = v
    return info


# --- Tipos de URL: canal, lista o episodio ---------------------------------
RE_LISTA = re.compile(r"_bk_list_(\d+)")
RE_URL_IVOOX = re.compile(r"https?://(?:www\.)?ivoox\.com/[^\s\"'<>]+", re.I)
TIPOS_TEXTO = {"canal": "Canal", "lista": "Lista", "episodios": "Episodios sueltos"}
CARPETA_SUELTOS = "Episodios sueltos"


def tipo_url(url):
    """'canal', 'lista', 'episodio' o None si no parece una URL de iVoox utilizable."""
    u = (url or "").strip().split("#")[0].split("?")[0]
    if not RE_URL_IVOOX.fullmatch(u):
        return None
    if RE_EPISODIO.search(u):
        return "episodio"
    if RE_LISTA.search(u):
        return "lista"
    if u.endswith(".html"):
        return "canal"
    return None


def separar_urls(texto):
    """
    Saca las URLs de iVoox de un texto (una por línea o mezcladas con otro texto).
    Devuelve (urls, no_validas) con urls = [(tipo, url)] sin duplicados y en orden.
    """
    urls, vistas, malas = [], set(), []
    for bruto in RE_URL_IVOOX.findall(texto or ""):
        url = bruto.rstrip(".,;)").split("#")[0]
        tipo = tipo_url(url)
        if not tipo:
            malas.append(url)
            continue
        clave = RE_EPISODIO.search(url).group(1) if tipo == "episodio" else url.split("?")[0]
        if clave not in vistas:
            vistas.add(clave)
            urls.append((tipo, url.split("?")[0]))
    for otra in re.findall(r"https?://\S+", texto or ""):
        if not RE_URL_IVOOX.match(otra):
            malas.append(otra)
    return urls, malas


def normalizar_fecha(texto):
    """Acepta AAAA-MM-DD o DD/MM/AAAA (también con '-' o '.') y devuelve AAAA-MM-DD, o None."""
    texto = (texto or "").strip()
    if not texto:
        return None
    m = re.fullmatch(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", texto)
    if m:
        a, me, d = m.groups()
    else:
        m = re.fullmatch(r"(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})", texto)
        if not m:
            raise ValueError(f"Fecha no válida: «{texto}». Usa DD/MM/AAAA.")
        d, me, a = m.groups()
    try:
        return datetime.date(int(a), int(me), int(d)).isoformat()
    except ValueError as e:
        raise ValueError(f"Fecha no válida: «{texto}».") from e


def _plano(s):
    """Texto de un objeto JS sin lo que hay dentro de sus objetos/listas anidados."""
    out, nivel, i = [], 0, 0
    while i < len(s):
        c = s[i]
        if c in "\"'":
            j = _saltar_cadena(s, i)
            if nivel == 0:
                out.append(s[i:j])
            i = j
            continue
        if c in "{[(":
            nivel += 1
        elif c in "}])":
            nivel -= 1
        elif nivel == 0:
            out.append(c)
        i += 1
    return "".join(out)


def _resolver(token, valores):
    if re.fullmatch(r"[A-Za-z_$][\w$]*", token) and token not in ("true", "false", "null"):
        return valores.get(token)
    return _literal_js(token)


def extraer_detalles_listado(html):
    """
    Fecha, duración, título y si es de mecenas de cada episodio de una página de canal,
    sacado de los datos internos (no hace falta abrir la ficha de cada uno).
    Devuelve {id: {"titulo", "fecha", "duracion", "de_pago"}}. Las listas antiguas no
    tienen estos datos: entonces devuelve {}.
    """
    try:
        cuerpo, valores = leer_nuxt(html or "")
    except ValueError:
        return {}
    if not cuerpo:
        return {}
    res = {}
    for m in re.finditer(r"\{id:(\d+),", cuerpo):
        fin = _cerrar(cuerpo, m.start(), "{", "}")
        if fin < 0:
            continue
        obj = _plano(cuerpo[m.start() + 1:fin])
        if "uploadDate:" not in obj or "title:" not in obj:
            continue
        datos = {}
        for campo in ("title", "uploadDate", "duration", "audioPaid"):
            mm = re.search(r"(?:^|,)" + campo + r":" + RE_VALOR_JS, obj)
            if mm:
                datos[campo] = _resolver(mm.group(1), valores)
        fecha = datos.get("uploadDate")
        res.setdefault(m.group(1), {
            "titulo": datos.get("title") if isinstance(datos.get("title"), str) else None,
            "fecha": fecha[:10] if isinstance(fecha, str) and re.match(r"\d{4}-\d{2}-\d{2}", fecha) else None,
            "duracion": int(datos["duration"]) if isinstance(datos.get("duration"), (int, float)) else None,
            "de_pago": datos.get("audioPaid") if isinstance(datos.get("audioPaid"), bool) else None,
        })
    return res


def filtro_activo(filtro):
    return bool(filtro) and any(v not in (None, "", False, set()) for v in filtro.values())


def describir_filtro(filtro):
    if not filtro_activo(filtro):
        return "todos los episodios"
    partes = []
    if filtro.get("ids"):
        partes.append(f"{len(filtro['ids'])} elegidos a mano")
    if filtro.get("ultimos"):
        partes.append(f"los {filtro['ultimos']} últimos")
    if filtro.get("num_desde") or filtro.get("num_hasta"):
        partes.append(f"nº {filtro.get('num_desde') or 1}–{filtro.get('num_hasta') or '…'}")
    if filtro.get("fecha_desde") or filtro.get("fecha_hasta"):
        partes.append(f"fechas {filtro.get('fecha_desde') or '…'} a {filtro.get('fecha_hasta') or '…'}")
    if filtro.get("solo_mecenas"):
        partes.append("solo mecenas")
    return ", ".join(partes)


def cumple_filtro(filtro, fecha, de_pago):
    """True / False según fecha y mecenas; None si falta algún dato para decidirlo."""
    if not filtro:
        return True
    desconocido = False
    if filtro.get("fecha_desde") or filtro.get("fecha_hasta"):
        if not fecha:
            desconocido = True
        else:
            if filtro.get("fecha_desde") and fecha < filtro["fecha_desde"]:
                return False
            if filtro.get("fecha_hasta") and fecha > filtro["fecha_hasta"]:
                return False
    if filtro.get("solo_mecenas"):
        if de_pago is None:
            desconocido = True
        elif not de_pago:
            return False
    return None if desconocido else True


def filtrar_trabajos(trabajos, f):
    """Episodios que cumplen el filtro. Fecha/mecenas desconocidos (listas) se dejan pasar."""
    sel = trabajos
    if f.get("ids"):
        sel = [t for t in sel if t["id"] in f["ids"]]
    if f.get("num_desde"):
        sel = [t for t in sel if t["numero"] >= f["num_desde"]]
    if f.get("num_hasta"):
        sel = [t for t in sel if t["numero"] <= f["num_hasta"]]
    sel = [t for t in sel if cumple_filtro(f, t["meta"].get("fecha"), t["meta"].get("de_pago")) is not False]
    if f.get("ultimos"):
        elegidos = {t["id"] for t in sorted(sel, key=lambda t: t["numero"], reverse=True)[:f["ultimos"]]}
        sel = [t for t in sel if t["id"] in elegidos]
    return sel


def leer_entero(texto, nombre):
    texto = (texto or "").strip()
    if not texto:
        return None
    if not texto.isdigit() or int(texto) < 1:
        raise ValueError(f"«{nombre}» debe ser un número mayor que 0.")
    return int(texto)


ESPERAS = ["Sin espera", "30 s", "1 min", "2 min", "5 min", "10 min"]
AL_TERMINAR = ["No hacer nada", "Apagar", "Hibernar"]
CUENTA_ATRAS = 60                     # segundos para cancelar antes de apagar o hibernar


def leer_espera(texto):
    """Segundos de espera entre episodios: «Sin espera», «30 s», «2 min» o un número de minutos."""
    t = (texto or "").strip().lower().replace(",", ".")
    if t in ("", "sin espera"):
        return 0
    m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*(s|seg|segundos?|m|min|minutos?|h|horas?)?", t)
    if not m:
        raise ValueError(f"Espera no válida: «{texto}». Escribe los minutos (p. ej. 2) o «30 s».")
    unidad = (m.group(2) or "min")[0]
    segundos = int(round(float(m.group(1)) * {"s": 1, "m": 60, "h": 3600}[unidad]))
    if segundos > 24 * 3600:
        raise ValueError("La espera entre episodios no puede pasar de 24 horas.")
    return segundos


def orden_de_energia(accion):
    """Comando del sistema para «Apagar» o «Hibernar»."""
    apagar = accion == "Apagar"
    if sys.platform == "win32":
        return ["shutdown", "/s", "/t", "0"] if apagar else ["shutdown", "/h"]
    if sys.platform == "darwin":
        return (["osascript", "-e", 'tell application "System Events" to shut down'] if apagar
                else ["pmset", "sleepnow"])
    return ["systemctl", "poweroff" if apagar else "hibernate"]


def apagar_o_hibernar(accion):
    extra = {"creationflags": 0x08000000} if sys.platform == "win32" else {}   # sin ventana de consola
    r = subprocess.run(orden_de_energia(accion), capture_output=True, timeout=60, **extra)
    if r.returncode != 0:
        detalle = (r.stderr or r.stdout or b"").decode("cp850" if sys.platform == "win32" else "utf-8",
                                                       "replace").strip()
        raise OSError(detalle or f"el sistema devolvió el código {r.returncode}")


def mantener_despierto(activar):
    """En Windows, evita que el equipo se suspenda solo mientras este hilo está trabajando."""
    if sys.platform == "win32":
        import ctypes
        ES_CONTINUOUS, ES_SYSTEM_REQUIRED = 0x80000000, 0x00000001
        ctypes.windll.kernel32.SetThreadExecutionState(ES_CONTINUOUS | (ES_SYSTEM_REQUIRED if activar else 0))


def formato_duracion(segundos):
    try:
        s = int(segundos)
    except (TypeError, ValueError):
        return ""
    return f"{s // 3600}:{s % 3600 // 60:02d}:{s % 60:02d}"


def etiquetar_mp3(ruta, titulo, album, fecha, pista, url, imagen):
    """Escribe las etiquetas ID3. Respeta el autor y la carátula que ya traiga el archivo."""
    try:
        tags = ID3(ruta)
    except ID3NoHeaderError:
        tags = ID3()
    tags.setall("TIT2", [TIT2(encoding=3, text=[titulo])])
    if album:
        tags.setall("TALB", [TALB(encoding=3, text=[album])])
        if not tags.getall("TPE1"):
            tags.setall("TPE1", [TPE1(encoding=3, text=[album])])
    if fecha:
        tags.setall("TDRC", [TDRC(encoding=3, text=[fecha])])
    if pista:
        tags.setall("TRCK", [TRCK(encoding=3, text=[str(pista)])])
    if url:
        tags.setall("WOAS", [WOAS(url=url)])
    if imagen and not tags.getall("APIC"):
        datos, mime = imagen
        tags.setall("APIC", [APIC(encoding=3, mime=mime, type=3, desc="Cover", data=datos)])
    tags.save(ruta, v2_version=3)


# ---------------------------------------------------------------------------
# Lista de episodios (Excel con portadas)
# ---------------------------------------------------------------------------
class IndiceEpisodios:
    """
    Lista de episodios del canal (descargados y fallidos), identificados por su id de iVoox.

    * Los datos se guardan tras cada episodio en ".ivoox_episodios.json" (rápido y seguro).
    * "episodios.xlsx" se genera a partir de ellos, con la miniatura de la portada en cada
      fila. Se regenera al terminar y cada cierto número de episodios.
    * Sin openpyxl/Pillow se genera "episodios.csv" (sin imágenes) como alternativa.
    * Si hay un episodios.csv y todavía no hay datos guardados, se importa.
    """

    def __init__(self, carpeta, log):
        self.carpeta = Path(carpeta)
        self.datos = self.carpeta / ARCHIVO_DATOS
        self.log = log
        self.filas = {}             # id -> {campo: valor}
        self.cambios = False        # pendientes de guardar en el JSON
        self.sin_exportar = 0       # cambios desde el último Excel
        self.ruta = None            # último archivo exportado (xlsx o csv)
        self._aviso_bloqueo = False
        self._miniaturas = {}       # ruta de imagen -> (bytes jpeg, (ancho, alto))
        if self.datos.exists():
            try:
                for fila in json.loads(self.datos.read_text(encoding="utf-8")):
                    self.filas[fila["ID iVoox"]] = {c: str(fila.get(c) or "") for c in CAMPOS}
            except (OSError, ValueError, KeyError, TypeError) as e:
                self.log(f"⚠️ No se pudo leer {ARCHIVO_DATOS} ({e}); se creará de nuevo.", "error")
        else:
            self._importar_csv(self.carpeta / ARCHIVO_CSV)

    def _importar_csv(self, ruta):
        try:
            with open(ruta, encoding="utf-8-sig", newline="") as f:
                for fila in csv.DictReader(f, delimiter=";"):
                    if fila.get("ID iVoox"):   # las columnas que falten quedan vacías
                        self.filas[fila["ID iVoox"]] = {c: fila.get(c) or "" for c in CAMPOS}
            if self.filas:
                self.cambios, self.sin_exportar = True, 1
        except FileNotFoundError:
            pass
        except (OSError, csv.Error, UnicodeDecodeError) as e:
            self.log(f"⚠️ No se pudo importar {ruta.name} ({e}).", "error")

    def numero(self, audio_id):
        f = self.filas.get(audio_id)
        return int(f["Número"]) if f and f["Número"].isdigit() else None

    def completa(self, audio_id, con_portada=True):
        """True si el episodio ya figura como descargado con sus datos rellenos."""
        f = self.filas.get(audio_id)
        if not f:
            return False
        portada = f["Portada"] if con_portada else (f["Portada"] or f["URL portada"])
        return bool(f["Estado"] == ESTADO_OK and f["Título"] and f["Duración"] and f["Descripción"]
                    and (f["Fecha publicación"] or f["Archivo"]) and portada)

    def anotar(self, audio_id, **campos):
        """Añade o actualiza un episodio. Los valores None no cambian lo que hubiera."""
        fila = self.filas.setdefault(audio_id, {c: "" for c in CAMPOS})
        antes = dict(fila)
        fila["ID iVoox"] = audio_id
        for campo, valor in campos.items():
            if valor is not None:
                fila[campo] = str(valor)
        if fila != antes:
            self.cambios = True
            self.sin_exportar += 1

    def ordenadas(self):
        def orden(f):
            return (0, int(f["Número"])) if f["Número"].isdigit() else (1, f["Título"].lower())
        return sorted(self.filas.values(), key=orden)

    # --- guardado ------------------------------------------------------------
    def guardar(self):
        """Guarda los datos (JSON). Rápido: se llama tras cada episodio."""
        if not self.cambios:
            return
        tmp = self.datos.with_name(self.datos.name + ".tmp")
        try:
            tmp.write_text(json.dumps(self.ordenadas(), ensure_ascii=False, indent=1), encoding="utf-8")
            tmp.replace(self.datos)
            self.cambios = False
        except OSError as e:
            self.log(f"⚠️ No se pudieron guardar los datos de la lista ({e})", "error")

    def exportar(self, forzar=False):
        """Genera episodios.xlsx (o episodios.csv si falta openpyxl/Pillow)."""
        self.guardar()
        if not (forzar or self.sin_exportar) or not self.filas:
            return
        if Workbook is not None:
            destino, escribir = self.carpeta / ARCHIVO_XLSX, self._escribir_xlsx
        else:
            destino, escribir = self.carpeta / ARCHIVO_CSV, self._escribir_csv
        tmp = destino.with_name("~tmp_" + destino.name)
        try:
            escribir(tmp)
            tmp.replace(destino)
            self.ruta, self.sin_exportar, self._aviso_bloqueo = destino, 0, False
        except OSError as e:
            tmp.unlink(missing_ok=True)
            if not self._aviso_bloqueo:     # típico: el archivo está abierto en Excel
                self._aviso_bloqueo = True
                self.log(f"⚠️ No se pudo actualizar {destino.name} ({e}). ¿Está abierto en Excel? "
                         "Ciérralo: se volverá a intentar más adelante.", "error")

    def _escribir_csv(self, ruta):
        with open(ruta, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.DictWriter(f, fieldnames=CAMPOS, delimiter=";")
            w.writeheader()
            for fila in self.ordenadas():
                w.writerow({**fila, "Duración": formato_duracion(fila["Duración"])})

    def _miniatura(self, relativa):
        """JPEG pequeño de la portada (se calcula una vez por imagen)."""
        ruta = self.carpeta / relativa
        if ruta not in self._miniaturas:
            try:
                with PILImage.open(ruta) as im:
                    im = im.convert("RGB")
                    im.thumbnail((LADO_MINIATURA, LADO_MINIATURA))
                    buf = io.BytesIO()
                    im.save(buf, "JPEG", quality=85)
                    self._miniaturas[ruta] = (buf.getvalue(), im.size)
            except Exception:           # imagen dañada o formato raro: fila sin miniatura
                self._miniaturas[ruta] = None
        return self._miniaturas[ruta]

    def _escribir_xlsx(self, ruta):
        wb = Workbook()
        ws = wb.active
        ws.title = "Episodios"
        columnas = [("Portada", 13), ("Nº", 6), ("Título", 58), ("Fecha publicación", 18),
                    ("Duración", 10), ("Mecenas", 22), ("Estado", 20), ("Detalle", 32), ("Archivo", 45),
                    ("Descripción", 90), ("ID iVoox", 12)]
        cabecera = (Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="4F4F4F"))
        for col, (nombre, ancho) in enumerate(columnas, start=1):
            celda = ws.cell(row=1, column=col, value=nombre)
            celda.font, celda.fill = cabecera
            celda.alignment = Alignment(horizontal="center", vertical="center")
            ws.column_dimensions[get_column_letter(col)].width = ancho
        ws.freeze_panes = "A2"
        centrado = Alignment(vertical="center", wrap_text=True)
        enlace = Font(color="0563C1", underline="single")
        colores = {ESTADO_OK: "C6EFCE", ESTADO_FALLIDO: "FFC7CE", ESTADO_SIN_ACCESO: "FFEB9C"}
        cuenta, segundos, mecenas_sin_bajar = {}, 0, 0

        for r, f in enumerate(self.ordenadas(), start=2):
            fecha = f["Fecha publicación"]
            try:
                fecha = datetime.date.fromisoformat(fecha)
            except ValueError:
                pass
            dur = int(f["Duración"]) if f["Duración"].isdigit() else None
            descripcion = "" if f["Descripción"] == SIN_DESCRIPCION else f["Descripción"]
            valores = [None, int(f["Número"]) if f["Número"].isdigit() else f["Número"],
                       f["Título"], fecha or None, dur / 86400 if dur else None, f["Mecenas"],
                       f["Estado"], f["Detalle"], f["Archivo"], descripcion or None, f["ID iVoox"]]
            for col, valor in enumerate(valores, start=1):
                ws.cell(row=r, column=col, value=valor).alignment = centrado
            if descripcion:
                celda = ws.cell(row=r, column=10)
                celda.data_type = "s"                   # aunque empiece por «=», es texto
                celda.alignment = Alignment(vertical="top", wrap_text=True)
                ws.row_dimensions[r].height = LADO_MINIATURA * 0.75 + 4   # que no se dispare la fila
            if isinstance(fecha, datetime.date):
                ws.cell(row=r, column=4).number_format = "DD/MM/YYYY"
            if dur:
                ws.cell(row=r, column=5).number_format = "[h]:mm:ss"
            ws.cell(row=r, column=6).alignment = Alignment(horizontal="center", vertical="center")
            if f["URL episodio"]:                       # título → página del episodio
                ws.cell(row=r, column=3).hyperlink = f["URL episodio"]
                ws.cell(row=r, column=3).font = enlace
            if f["Mecenas"].startswith(MECENAS_SI) and f["Estado"] != ESTADO_OK:
                # aviso bien visible: candado en el título, fila en ámbar y nota al pasar el ratón
                ws.cell(row=r, column=3).value = "🔒 " + f["Título"]
                for col in (3, 6):
                    ws.cell(row=r, column=col).fill = PatternFill("solid", fgColor="FFE699")
                ws.cell(row=r, column=6).font = Font(bold=True, color="9C5700")
                nota = Comment(f["Detalle"] or "Episodio exclusivo para mecenas.", "PodArca")
                nota.width, nota.height = 320, 90
                ws.cell(row=r, column=3).comment = nota
                mecenas_sin_bajar += 1
            if f["Archivo"]:                            # archivo → abre el MP3
                ws.cell(row=r, column=9).hyperlink = f["Archivo"]
                ws.cell(row=r, column=9).font = enlace
            if f["Estado"] in colores:
                ws.cell(row=r, column=7).fill = PatternFill("solid", fgColor=colores[f["Estado"]])
            cuenta[f["Estado"] or "—"] = cuenta.get(f["Estado"] or "—", 0) + 1
            if f["Estado"] == ESTADO_OK and dur:
                segundos += dur

            mini = (self._miniatura(f["Portada"])
                    if f["Portada"] and f["Portada"] != SIN_PORTADA else None)
            if mini:
                datos, (ancho, alto) = mini
                img = XLImage(io.BytesIO(datos))
                img.width, img.height = ancho, alto
                ws.add_image(img, f"A{r}")
                ws.row_dimensions[r].height = LADO_MINIATURA * 0.75 + 4   # píxeles → puntos
            elif f["URL portada"]:                      # sin imagen local: enlace a la portada
                ws.cell(row=r, column=1, value="ver").hyperlink = f["URL portada"]
        ws.auto_filter.ref = f"A1:K{max(ws.max_row, 2)}"

        res = wb.create_sheet("Resumen")
        res.column_dimensions["A"].width = 28
        res.column_dimensions["B"].width = 16
        filas = [("Episodios en la lista", len(self.filas))]
        filas += [(estado, n) for estado, n in sorted(cuenta.items())]
        if mecenas_sin_bajar:
            filas.append(("Mecenas sin descargar (🔒)", mecenas_sin_bajar))
        filas += [("Horas descargadas", round(segundos / 3600, 1)),
                  ("Actualizado", datetime.datetime.now().strftime("%d/%m/%Y %H:%M"))]
        for r, (k, v) in enumerate(filas, start=1):
            res.cell(row=r, column=1, value=k).font = Font(bold=True)
            res.cell(row=r, column=2, value=v)
        wb.save(ruta)


# ---------------------------------------------------------------------------
# Lógica de descarga (independiente de la interfaz)
# ---------------------------------------------------------------------------
class DescargadorCanal:
    def __init__(self, url_canal, destino, notificar, stop_event, pause_event,
                 numerar=False, cookies=None, fechar=False, etiquetar=True,
                 trabajos=None, nombre_canal="", portadas=True, solo_novedades=False,
                 tipo="canal", urls_episodios=None, filtro=None, motivo="reintento",
                 pausa_entre=0, reloj=None):
        self.pausa_entre = pausa_entre      # segundos entre una descarga y la siguiente
        self.reloj = {} if reloj is None else reloj   # fin de la última descarga (común a la cola)
        self.url_canal = url_canal
        self.tipo = tipo                    # "canal", "lista" o "episodios" (sueltos)
        self.urls_episodios = list(urls_episodios or [])
        self.filtro = filtro if filtro_activo(filtro) else None
        self.motivo = motivo                # por qué llegan `trabajos` hechos: reintento / seleccion
        self.meta = {}                      # id -> fecha, duración, mecenas… sacados del listado
        self._solo_listar = False
        self.destino = Path(destino)
        self.notificar = notificar          # función(tipo, *datos) -> se envía a la cola de la UI
        self.stop_event = stop_event
        self.pause_event = pause_event
        self.numerar = numerar
        self.fechar = fechar
        self.etiquetar = etiquetar
        self.portadas = portadas            # guardar portadas (y meterlas en el Excel)
        self.solo_novedades = solo_novedades
        self.trabajos = trabajos            # episodios ya conocidos (al reintentar fallidos)
        self.nombre_canal = nombre_canal
        self.con_sesion = bool(cookies)
        self.http = ClienteHTTP(dormir=lambda s: self.esperar(s, s), cookies=cookies)
        self.stats = {"ok": 0, "omitidos": 0, "errores": 0, "sin_acceso": 0, "filtrados": 0}
        self.fallidos = []                  # episodios que no se pudieron descargar
        self.cookies_pendientes = None      # sesión renovada desde la UI durante la descarga
        self._sesion_fiable = False         # la sesión se pudo confirmar al empezar
        self._caducidad_avisada = False
        self._img_cache = (None, None)      # (url, (datos, mime)) de la última imagen bajada
        self._img_archivos = {}             # url de portada -> archivo ya guardado
        self._mp3s = None                   # nombres de los .mp3 de la carpeta (caché)
        self.ancho = 3
        self.indice = None
        self._logf = None

    # --- helpers de control --------------------------------------------------
    def log(self, msg, tag="normal"):
        self.notificar("log", msg, tag)
        self._escribir_log(msg)

    def _escribir_log(self, msg):
        if self._logf:
            try:
                self._logf.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')}  {msg.strip()}\n")
                self._logf.flush()
            except OSError:
                pass

    def punto_control(self):
        """Lanza DescargaCancelada si se pulsó Finalizar y se bloquea mientras haya pausa."""
        if self.stop_event.is_set():
            raise DescargaCancelada
        while self.pause_event.is_set():
            if self.stop_event.is_set():
                raise DescargaCancelada
            time.sleep(0.3)

    def esperar(self, minimo, maximo):
        """Pausa aleatoria anti-baneo que se puede interrumpir con Finalizar."""
        fin = time.monotonic() + random.uniform(minimo, maximo)
        while time.monotonic() < fin:
            self.punto_control()
            time.sleep(0.2)

    def esperar_turno(self):
        """Espera el tiempo elegido desde que acabó la descarga anterior. Se puede cambiar sobre la marcha."""
        fin_anterior = self.reloj.get("fin")
        if fin_anterior is None or time.monotonic() >= fin_anterior + self.pausa_entre:
            return
        self.log(f"   ⏳ Esperando {formato_duracion(self.pausa_entre)} entre episodios…")
        mostrado = None
        while True:
            self.punto_control()
            quedan = fin_anterior + self.pausa_entre - time.monotonic()
            if quedan <= 0:
                break
            if int(quedan) != mostrado:
                mostrado = int(quedan)
                self.notificar("archivo", None, f"⏳ Siguiente descarga en {formato_duracion(mostrado + 1)}")
            time.sleep(0.2)
        self.notificar("archivo", 0, "")
        self._aplicar_cookies_pendientes()

    # --- fases ---------------------------------------------------------------
    def listar_episodios(self, conocidos=None):
        """
        Recorre las páginas del canal y recoge los episodios (lo más nuevo primero).
        Con `conocidos`, se detiene en la primera página que contenga alguno de ellos.
        Devuelve (episodios, completo) — completo=False si se paró antes del final.
        """
        episodios, vistos = [], set()
        for n in range(1, MAX_PAGINAS + 1):
            self.punto_control()
            url = url_pagina(self.url_canal, n)
            try:
                r = self.http.get(url)
                estado, html = r.status_code, r.text
                r.close()
            except ERRORES_RED as e:
                if n == 1:
                    raise RuntimeError(f"No se pudo conectar con iVoox: {e}") from e
                self.log(f"⚠️ Error al leer la página {n}: {e}", "error")
                break
            if estado != 200:
                if n == 1:
                    raise RuntimeError(self._diagnostico(estado))
                break  # se acabaron las páginas (iVoox responde 404)
            if n == 1:
                self._guardar_portada_canal(html)
            self.meta.update(extraer_detalles_listado(html))
            nuevos = [ep for ep in extraer_episodios(html) if ep[0] not in vistos]
            # Sin episodios nuevos = página vacía o iVoox nos devolvió otra vez la 1ª
            if not nuevos:
                break
            vistos.update(ep[0] for ep in nuevos)
            episodios.extend(nuevos)
            self.log(f"📄 Página {n}: {len(nuevos)} episodios (total {len(episodios)})")
            if conocidos and any(ep[0] in conocidos for ep in nuevos):
                self.log("📌 Llegado a episodios ya descargados: no hace falta seguir buscando.")
                return episodios, False
            self.esperar(0.5, 1.5)
        return episodios, True

    def _diagnostico(self, estado):
        if estado == 404:
            return "iVoox dice que esa página no existe (404). Revisa la URL del canal."
        msg = (f"iVoox ha rechazado la petición (código {estado}), aunque la página "
               "se vea bien en el navegador: está bloqueando al programa por no parecer un navegador.")
        if not self.http.usa_cffi:
            msg += ("\n\nSolución: instala curl_cffi con\n    pip install curl_cffi\n"
                    "y vuelve a ejecutar (o recompila el .exe con él instalado).")
        else:
            msg += "\n\nEspera unos minutos y vuelve a intentarlo (puede ser un bloqueo temporal)."
        return msg

    def descargar_audio(self, url, ruta):
        """
        Descarga en streaming a un .part y lo renombra al terminar (nunca deja MP3 a medias).
        Si de un intento anterior quedó un .part de esta misma URL, continúa desde donde se cortó.
        """
        tmp = ruta.with_name(ruta.name + ".part")
        origen = ruta.with_name(ruta.name + ".part.url")
        inicio = 0
        try:
            if tmp.exists() and origen.read_text(encoding="utf-8") == url:
                inicio = tmp.stat().st_size
        except OSError:
            inicio = 0
        if not inicio:
            tmp.unlink(missing_ok=True)

        r = self.http.get(url, stream=True, headers={"Range": f"bytes={inicio}-"} if inicio else None)
        try:
            if r.status_code == 416:      # el .part no sirve: la próxima vez se empieza de cero
                tmp.unlink(missing_ok=True)
                raise IOError("no se pudo reanudar la descarga")
            if r.status_code in (401, 403):
                raise PermissionError(f"acceso denegado ({r.status_code})")
            if r.status_code >= 400:
                raise NoDisponible(f"el servidor respondió {r.status_code}")
            tipo = r.headers.get("Content-Type", "").lower()
            if "text/html" in tipo:
                raise PermissionError("el servidor devolvió una página web en lugar del audio")
            if inicio and r.status_code != 206:
                inicio = 0                # el servidor ignora la reanudación y lo manda entero
            resto = int(r.headers.get("Content-Length") or 0)
            total = inicio + resto if resto else 0
            if inicio:
                self.log(f"   ↪️ Reanudando desde {inicio/1e6:.1f} MB")
            origen.write_text(url, encoding="utf-8")
            bajado, ultimo_pct = inicio, -1
            with open(tmp, "ab" if inicio else "wb") as f:
                for bloque in r.iter_content(CHUNK):
                    self.punto_control()
                    if not bloque:
                        continue
                    f.write(bloque)
                    bajado += len(bloque)
                    if total:
                        pct = int(bajado * 100 / total)
                        if pct != ultimo_pct:
                            ultimo_pct = pct
                            self.notificar("archivo", pct, f"{bajado/1e6:.1f} / {total/1e6:.1f} MB")
                    else:
                        self.notificar("archivo", None, f"{bajado/1e6:.1f} MB")
        finally:
            r.close()
        if total and bajado < total:      # el .part se conserva para reanudar
            raise IOError(f"descarga incompleta ({bajado} de {total} bytes)")
        tmp.replace(ruta)
        origen.unlink(missing_ok=True)

    def _comprobar_sesion(self):
        if not self.con_sesion:
            self.log("👤 Sin sesión: solo se descargarán los episodios públicos.")
            return
        uid = self.http.usuario_id()
        if uid:
            self._sesion_fiable = True
            self.log("🔑 Sesión de iVoox activa: se intentarán también los episodios de mecenas.", "green")
        elif uid == 0:
            self.log("⚠️ La sesión guardada ha caducado: iVoox no te reconoce. Vuelve a "
                     "'Iniciar sesión…' para los episodios de mecenas.", "error")
        else:
            self.log("⚠️ No se ha podido comprobar la sesión. Se intentará igualmente.", "error")

    def ejecutar(self):
        self.destino.mkdir(parents=True, exist_ok=True)
        try:
            self._logf = open(self.destino / ARCHIVO_LOG, "a", encoding="utf-8")
        except OSError:
            self._logf = None
        self._escribir_log(f"===== Inicio: {self.url_canal or TIPOS_TEXTO[self.tipo]} =====")
        self.indice = IndiceEpisodios(self.destino, self.log)
        try:
            self._ejecutar()
        finally:  # también al pulsar Finalizar o si algo falla
            self.indice.exportar()
            if self.indice.ruta:
                self.log(f"📋 Lista de episodios: {self.indice.ruta}")
            pendientes = sum(1 for t in self.fallidos
                             if self.indice.filas.get(t["id"], {}).get("Mecenas") == MECENAS_BLOQUEADO)
            if pendientes:
                consejo = ("comprueba que tu cuenta apoya este canal o vuelve a iniciar sesión"
                           if self.con_sesion else "inicia sesión con tu cuenta de mecenas")
                self.log(f"🔒 {pendientes} episodios son exclusivos para mecenas y no se han "
                         f"descargado: {consejo} y pulsa «Reintentar fallidos». Están marcados en la lista.",
                         "error")
            e = self.stats
            self._escribir_log(f"Resumen: descargados {e['ok']}, omitidos {e['omitidos']}, "
                               f"sin acceso {e['sin_acceso']}, errores {e['errores']}")
            if self._logf:
                self._logf.close()
                self._logf = None

    def _ejecutar(self):
        registro = self.destino / REGISTRO
        hechos = set(registro.read_text(encoding="utf-8").split()) if registro.exists() else set()

        modo = "curl_cffi (imitando a Chrome)" if self.http.usa_cffi else \
               "requests (sin curl_cffi: iVoox podría bloquearlo)"
        self.log(f"🌐 Conexión: {modo}")
        self.http.calentar()
        self._comprobar_sesion()
        if self.etiquetar and ID3 is None:
            self.log("ℹ️ No se escribirán etiquetas ID3: falta el módulo mutagen (pip install mutagen).")
            self.etiquetar = False
        if Workbook is None:
            self.log("ℹ️ Para el Excel con portadas instala:  pip install openpyxl pillow  "
                     "(mientras tanto se genera episodios.csv).")

        if self.trabajos is None:
            self.trabajos = self._preparar_trabajos(hechos)
        else:
            if self.motivo == "seleccion":
                self.log(f"☑️ Descargando {len(self.trabajos)} episodios elegidos.\n", "green")
            else:
                self.log(f"🔁 Reintentando {len(self.trabajos)} episodios fallidos.\n", "green")
            self._portada_canal_si_falta()
        if not self.trabajos:
            self.log("ℹ️ Ningún episodio cumple lo pedido: no hay nada que descargar.", "error")
            return
        self.ancho = max(3, len(str(max(t["numero"] for t in self.trabajos))))

        pendientes = sum(1 for t in self.trabajos
                         if t["id"] in hechos and not self.indice.completa(t["id"], self.portadas))
        if pendientes:
            self.log(f"📋 {pendientes} episodios ya descargados se completarán en la lista "
                     "(hay que abrir su ficha: tardará un poco más esta vez).")

        cola = deque(self.trabajos)
        n_total = len(cola)
        nombres_usados = {Path(f["Archivo"]).stem.lower()
                          for f in self.indice.filas.values() if f["Archivo"]}
        seguidos, umbral = [], AVISO_SIN_ACCESO      # episodios seguidos "sin acceso"

        while cola:
            self.punto_control()
            self._aplicar_cookies_pendientes()
            t = cola.popleft()
            hecho = n_total - len(cola)
            self.notificar("total", hecho, n_total)
            estado = self._procesar(t, f"{hecho}/{n_total}", hechos, registro, nombres_usados)
            self.indice.guardar()
            if self.indice.sin_exportar >= EXPORTAR_CADA:
                self.indice.exportar()

            if estado == "ok":
                seguidos, umbral = [], AVISO_SIN_ACCESO
                self.esperar(1.0, 2.5)
            elif estado == "sin_acceso":
                seguidos.append(t)
                if self._sesion_fiable and not self._caducidad_avisada and len(seguidos) >= umbral:
                    if self.http.usuario_id():
                        umbral = len(seguidos) + 10      # la sesión sigue viva: es falta de acceso
                    else:
                        self._pausar_por_caducidad(seguidos, cola)
                        seguidos, umbral = [], AVISO_SIN_ACCESO

    # --- completar datos sin descargar audio -----------------------------------
    def _faltan_datos(self, f):
        """Nombres de los datos que le faltan a una fila de la lista."""
        faltan = [c for c in ("Título", "Fecha publicación", "Duración", "Descripción", "URL portada") if not f[c]]
        if self.portadas and f["Portada"] != SIN_PORTADA and (
                not f["Portada"] or not (self.destino / f["Portada"]).exists()):
            faltan.append("Portada")
        if f["Portada"] == SIN_PORTADA and "URL portada" in faltan:
            faltan.remove("URL portada")
        if f["Estado"] == ESTADO_OK and not f["Archivo"]:
            faltan.append("Archivo")
        return faltan

    def completar_datos(self):
        """Abre en iVoox la ficha de cada episodio con huecos y los rellena. No descarga audio."""
        self.stats["incompletos"] = 0
        try:
            self._logf = open(self.destino / ARCHIVO_LOG, "a", encoding="utf-8")
        except OSError:
            self._logf = None
        self._escribir_log("===== Completar datos =====")
        self.indice = IndiceEpisodios(self.destino, self.log)
        try:
            self._completar_datos()
        finally:  # también al pulsar Finalizar o si algo falla
            self.indice.exportar(forzar=True)
            if self.indice.ruta:
                self.log(f"📋 Lista de episodios: {self.indice.ruta}")
            if self._logf:
                self._logf.close()
                self._logf = None

    def _completar_datos(self):
        pendientes = [f for f in self.indice.ordenadas() if self._faltan_datos(f)]
        completas = len(self.indice.filas) - len(pendientes)
        self.stats["omitidos"] = completas
        if not pendientes:
            self.log("✔️ No falta ningún dato en la lista.", "green")
            return
        self.log(f"🧩 {len(pendientes)} episodios con datos por completar ({completas} ya estaban completos).", "green")
        self._portada_canal_si_falta()
        self.http.calentar()
        fallos_seguidos = 0
        for k, f in enumerate(pendientes, start=1):
            self.punto_control()
            self._aplicar_cookies_pendientes()
            self.notificar("total", k, len(pendientes))
            audio_id, antes = f["ID iVoox"], dict(f)
            t = {"id": audio_id, "numero": int(f["Número"]) if f["Número"].isdigit() else 0,
                 "url": f["URL episodio"] or f"https://go.ivoox.com/rf/{audio_id}", "titulo": f["Título"]}
            info, html = self._ficha(t, f"{k}/{len(pendientes)}")
            if not html:
                self.stats["errores"] += 1
                fallos_seguidos += 1
                if fallos_seguidos >= 5:
                    raise RuntimeError("iVoox no responde (5 fallos seguidos). Lo completado ya está guardado: "
                                       "vuelve a intentarlo dentro de unos minutos.")
                self.esperar(2, 4)
                continue
            fallos_seguidos = 0
            titulo = info["titulo"] if info["titulo"] != f"audio_{audio_id}" else None
            nuevos = {"Título": titulo, "Fecha publicación": info["fecha"], "Duración": info["duracion"],
                      "Descripción": info["descripcion"], "URL episodio": t["url"],
                      "Mecenas": MECENAS_SI if info["de_pago"] else None}
            if "Portada" in self._faltan_datos(f) or not f["URL portada"]:
                f["Portada"] = f["Portada"] if f["Portada"] and (self.destino / f["Portada"]).exists() else ""
                nuevos.update(self._portada(audio_id, info, html))
            if f["Estado"] == ESTADO_OK and not f["Archivo"] and titulo:
                nuevos["Archivo"] = self._buscar_archivo(t, info) or None
            # solo se rellenan huecos: lo que ya había no se toca
            self.indice.anotar(audio_id, **{c: v for c, v in nuevos.items() if not f[c]})
            fila = self.indice.filas[audio_id]
            puestos = [c for c in CAMPOS if fila[c] and fila[c] != antes[c]]
            quedan = self._faltan_datos(fila)
            self.stats["ok" if puestos else "incompletos"] += 1
            detalle = ("Completado: " + ", ".join(puestos) if puestos
                       else "iVoox no ofrece: " + ", ".join(quedan))
            self.log(f"{'✔️' if puestos else '⚠️'} [{k}/{len(pendientes)}] {fila['Título'] or audio_id} — {detalle}")
            self._avisar("ep_fin", t, fila["Título"] or audio_id, fila["Estado"], detalle, fila["Portada"])
            self.indice.guardar()
            if self.indice.sin_exportar >= EXPORTAR_CADA:
                self.indice.exportar()
            self.esperar(0.8, 1.8)

    def _preparar_trabajos(self, hechos):
        """Lista lo que hay que bajar y lo numera. Canal: 1 = el más antiguo. Lista: su orden."""
        if self.tipo == "episodios":
            return self._trabajos_sueltos()
        canal = self.tipo == "canal"
        novedades = (canal and self.solo_novedades and not self.filtro
                     and any(self.indice.numero(i) for i in hechos))
        if self.solo_novedades and not novedades and not self._solo_listar:
            motivo = ("en una lista los episodios no van de nuevo a viejo" if not canal else
                      "hay un filtro de episodios" if self.filtro else "aún no hay lista de este canal")
            self.log(f"ℹ️ Solo novedades no se aplica ({motivo}): se recorre entero.")
        self.log("🔍 Buscando episodios " + ("del canal..." if canal else "de la lista..."))
        episodios, completo = self.listar_episodios(hechos if novedades else None)
        if not completo:
            # Numeración a partir de un episodio ya conocido (la página va de nuevo a viejo)
            ancla = next((k for k, ep in enumerate(episodios) if self.indice.numero(ep[0])), None)
            if ancla is None:
                self.log("ℹ️ No se pudo numerar a partir de lo descargado: se recorre el canal entero.")
                episodios, completo = self.listar_episodios()
            else:
                base = self.indice.numero(episodios[ancla][0])
                numeros = [base + (ancla - k) for k in range(len(episodios))]
                nuevos = sum(1 for ep in episodios if ep[0] not in hechos)
                self.log(f"🆕 {nuevos} episodios nuevos.\n", "green")
        if completo:
            if not episodios:
                raise RuntimeError("No se encontraron episodios. Revisa que la URL sea la del canal o la lista.")
            n = len(episodios)
            numeros = [n - k for k in range(n)] if canal else [k + 1 for k in range(n)]
            self.log(f"🎧 {n} episodios encontrados.\n", "green")
        trabajos = [{"numero": num, "id": audio_id, "url": url, "titulo": titulo, "nombre": None,
                     "meta": self.meta.get(audio_id, {})}
                    for num, (audio_id, url, titulo) in zip(numeros, episodios)]
        return self._aplicar_filtro(trabajos) if self.filtro else trabajos

    def _trabajos_sueltos(self):
        """Episodios pegados uno a uno: se numeran por orden de llegada a la carpeta."""
        siguiente = max([self.indice.numero(i) or 0 for i in self.indice.filas] + [0])
        trabajos, vistos = [], set()
        for url in self.urls_episodios:
            m = RE_EPISODIO.search(url)
            if not m or m.group(1) in vistos:
                continue
            vistos.add(m.group(1))
            numero = self.indice.numero(m.group(1))
            if not numero:
                siguiente += 1
                numero = siguiente
            trabajos.append({"numero": numero, "id": m.group(1), "url": url, "titulo": "",
                             "nombre": None, "meta": {}})
        self.log(f"🎧 {len(trabajos)} episodios sueltos.\n", "green")
        return trabajos

    def _aplicar_filtro(self, trabajos):
        """Aplica lo que el usuario quiere bajar (casillas, últimos N, rango, fechas, mecenas)."""
        f = self.filtro
        sel = filtrar_trabajos(trabajos, f)
        self.log(f"🎯 Qué descargar: {describir_filtro(f)} → {len(sel)} de {len(trabajos)} episodios.\n", "green")
        return sel

    def solo_listar(self):
        """Para el selector: lista todo el canal/lista sin descargar. Devuelve (trabajos, descargados)."""
        self._solo_listar = True
        self.filtro = None
        self.indice = IndiceEpisodios(self.destino, lambda *a, **k: None)
        registro = self.destino / REGISTRO
        hechos = set(registro.read_text(encoding="utf-8").split()) if registro.exists() else set()
        hechos |= {i for i, f in self.indice.filas.items() if f["Estado"] == ESTADO_OK}
        self.http.calentar()
        guardado, self.solo_novedades = self.solo_novedades, False
        try:
            return self._preparar_trabajos(hechos), hechos
        finally:
            self.solo_novedades = guardado

    def _portada_canal_si_falta(self):
        """Al bajar episodios elegidos o reintentos no se lista el canal: se recoge su portada aparte."""
        if self.tipo == "episodios" or not self.url_canal:
            return
        if (self.destino / CARPETA_PORTADAS / PORTADA_CANAL).exists() and self.nombre_canal:
            return
        try:
            r = self.http.get(url_pagina(self.url_canal, 1), reintentos=2)
            if r.status_code == 200:
                self._guardar_portada_canal(r.text)
            r.close()
        except (ValueError,) + ERRORES_RED:
            pass

    def _aplicar_cookies_pendientes(self):
        cookies, self.cookies_pendientes = self.cookies_pendientes, None
        if cookies:
            self.http.poner_cookies(cookies)
            self.con_sesion = True
            self._sesion_fiable = True
            self._caducidad_avisada = False
            self.log("🔑 Sesión actualizada.", "green")

    def _pausar_por_caducidad(self, seguidos, cola):
        """La sesión ha caducado: se pausa y los últimos episodios vuelven a la cola."""
        self._caducidad_avisada = True
        self.log("⏸️ La sesión de iVoox ha caducado. Descarga en pausa: "
                 "vuelve a iniciar sesión para continuar.", "error")
        ids = {t["id"] for t in seguidos}
        for t in reversed(seguidos):
            cola.appendleft(t)
        self.stats["sin_acceso"] -= len(seguidos)
        self.fallidos = [f for f in self.fallidos if f["id"] not in ids]
        self.pause_event.set()
        self.notificar("sesion_caducada")
        self.punto_control()                 # espera aquí hasta que se pulse Continuar

    # --- un episodio ---------------------------------------------------------
    def _ficha(self, t, pos):
        """Abre la página del episodio y devuelve (info, html)."""
        html = ""
        try:
            r = self.http.get(t["url"])
            r.raise_for_status()
            html = r.text
            r.close()
        except ERRORES_RED as e:
            self.log(f"⚠️ [{pos}] No se pudo abrir la ficha ({e}); uso el título del listado")
        return extraer_info_episodio(html, t["id"], t["titulo"]), html

    def _nombre_archivo(self, t, info, nombres_usados):
        if not t["nombre"]:            # se fija una vez: un reintento reanuda el mismo archivo
            nombre = limpiar_nombre(info["titulo"])
            if self.fechar and info["fecha"]:
                nombre = f"{info['fecha']} - {nombre}"
            if self.numerar:
                nombre = f"{str(t['numero']).zfill(self.ancho)} - {nombre}"
            if nombre.lower() in nombres_usados:          # títulos repetidos en el canal
                nombre = f"{nombre} [{t['id']}]"
            t["nombre"] = nombre
        nombres_usados.add(t["nombre"].lower())
        return t["nombre"]

    def _buscar_archivo(self, t, info):
        """Localiza el MP3 de un episodio bajado en otra ejecución (con o sin número/fecha)."""
        if self._mp3s is None:
            self._mp3s = {p.name for p in self.destino.glob("*.mp3")}
        bases = list(dict.fromkeys([limpiar_nombre(info["titulo"]), limpiar_nombre(t["titulo"])]))
        prefijos = [""]
        if info["fecha"]:
            prefijos.append(f"{info['fecha']} - ")
        numero = [str(t["numero"]).zfill(a) for a in range(1, 5)]
        for base in bases:
            for pre in prefijos:
                candidatos = [f"{pre}{base}", f"{pre}{base} [{t['id']}]"]
                candidatos += [f"{n} - {pre}{base}" for n in numero]
                for c in candidatos:
                    if f"{c}.mp3" in self._mp3s:
                        return f"{c}.mp3"
        clave = limpiar_nombre(info["titulo"]).lower()
        parecidos = [m for m in self._mp3s if clave in m.lower()]
        return parecidos[0] if len(parecidos) == 1 else ""

    def _imagen(self, url):
        """(datos, mime) de una imagen; recuerda la última para no bajarla dos veces seguidas."""
        if not url:
            return None
        if self._img_cache[0] != url:
            self._img_cache = (url, self._bajar_imagen(url))
        return self._img_cache[1]

    def _bajar_imagen(self, url):
        try:
            r = self.http.get(url, reintentos=2)
            tipo = r.headers.get("Content-Type", "").split(";")[0].strip().lower()
            datos = r.content if r.status_code == 200 and tipo.startswith("image/") else b""
            r.close()
            return (datos, tipo) if 0 < len(datos) <= MAX_IMAGEN else None
        except ERRORES_RED:
            return None

    def _portada(self, audio_id, info, html):
        """
        Campos de la lista sobre la portada. Con la opción activada, guarda la imagen en
        "portadas/<id>.jpg". Si varios episodios comparten imagen, se guarda una sola vez.
        """
        url = info["imagen"]
        if not url:
            # sin ficha (error de red) no se sabe: se deja vacío para intentarlo otra vez
            return {"Portada": SIN_PORTADA if html else None, "URL portada": None}
        campos = {"URL portada": url, "Portada": None}
        if not self.portadas:
            return campos
        carpeta = self.destino / CARPETA_PORTADAS
        existente = next(iter(carpeta.glob(f"{audio_id}.*")), None) if carpeta.exists() else None
        existente = existente or self._img_archivos.get(url)
        if not existente:
            img = self._imagen(url)
            if img:
                datos, tipo = img
                existente = (carpeta / audio_id).with_suffix(EXTENSIONES_IMAGEN.get(tipo, ".jpg"))
                try:
                    carpeta.mkdir(exist_ok=True)
                    existente.write_bytes(datos)
                except OSError as e:
                    self.log(f"   ⚠️ No se pudo guardar la portada ({e})")
                    existente = None
        if existente:
            self._img_archivos[url] = existente
            campos["Portada"] = f"{CARPETA_PORTADAS}/{existente.name}"
        return campos

    def _avisar(self, tipo, t, titulo, estado="", detalle="", portada=None):
        """Evento para la lista de episodios de la interfaz."""
        ruta = str(self.destino / portada) if portada and portada != SIN_PORTADA else None
        self.notificar(tipo, t["id"], t["numero"], titulo, estado, str(detalle or ""), ruta)

    def _guardar_portada_canal(self, html):
        """Guarda la portada del canal (para la Biblioteca) y avisa a la interfaz."""
        info = extraer_info_canal(html)
        if info["nombre"] and not self.nombre_canal:
            self.nombre_canal = info["nombre"]
        if self._solo_listar:
            return
        ruta = self.destino / CARPETA_PORTADAS / PORTADA_CANAL
        if not ruta.exists() and info["imagen"]:
            img = self._bajar_imagen(info["imagen"])
            if img:
                try:
                    ruta.parent.mkdir(exist_ok=True)
                    ruta.write_bytes(img[0])
                except OSError:
                    pass
        self.notificar("canal", self.nombre_canal, str(ruta) if ruta.exists() else None)

    def _procesar(self, t, pos, hechos, registro, nombres_usados):
        """Descarga un episodio. Devuelve 'ok', 'omitido', 'sin_acceso' o 'error'."""
        audio_id = t["id"]

        if audio_id in hechos:               # descargado en otra ejecución
            self.stats["omitidos"] += 1
            if self.indice.completa(audio_id, self.portadas):
                self.indice.anotar(audio_id, **{"Número": t["numero"], "URL episodio": t["url"]})
                return "omitido"
            info, html = self._ficha(t, pos)
            if not html and audio_id in self.indice.filas:   # sin conexión: no pisar lo que ya había
                return "omitido"
            archivo = self._buscar_archivo(t, info)
            portada = self._portada(audio_id, info, html)
            self.indice.anotar(audio_id, **{
                "Número": t["numero"], "Título": info["titulo"], "Fecha publicación": info["fecha"],
                "Duración": info["duracion"], "Mecenas": MECENAS_SI if info["de_pago"] else "",
                "Descripción": info["descripcion"], "Estado": ESTADO_OK, "Detalle": "",
                "Archivo": archivo or None, "URL episodio": t["url"]}, **portada)
            self.log(f"📋 [{pos}] Ya descargado, añadido a la lista: {info['titulo']}")
            self._avisar("ep_fin", t, info["titulo"], ESTADO_OK, "Ya estaba descargado",
                         self.indice.filas[audio_id]["Portada"])
            self.esperar(0.5, 1.2)
            return "omitido"

        info, html_ep = self._ficha(t, pos)
        titulo = info["titulo"]
        if self.filtro and cumple_filtro(self.filtro, info["fecha"], info["de_pago"]) is False:
            self.stats["filtrados"] += 1
            self.log(f"⏭️  [{pos}] No entra en lo pedido ({describir_filtro(self.filtro)}): {titulo}")
            return "omitido"
        ruta = self.destino / f"{self._nombre_archivo(t, info, nombres_usados)}.mp3"
        datos = {"Número": t["numero"], "Título": titulo, "Fecha publicación": info["fecha"],
                 "Duración": info["duracion"], "Mecenas": MECENAS_SI if info["de_pago"] else "",
                 "URL episodio": t["url"], "Descripción": info["descripcion"],
                 **self._portada(audio_id, info, html_ep)}

        if ruta.exists():
            self.log(f"⏭️  [{pos}] Ya existe: {titulo}")
            self._marcar_hecho(registro, hechos, audio_id)
            self.indice.anotar(audio_id, **datos, Estado=ESTADO_OK, Detalle="", Archivo=ruta.name)
            self.stats["omitidos"] += 1
            self._avisar("ep_fin", t, titulo, ESTADO_OK, "Ya existía en la carpeta",
                         self.indice.filas[audio_id]["Portada"])
            return "omitido"

        if info["de_pago"] and not self.con_sesion:
            # sin sesión iVoox no lo entrega completo: se anota el aviso sin perder tiempo
            error, denegado = PermissionError("episodio exclusivo para mecenas"), True
        elif info["de_pago"] and info["muestra"]:
            # iVoox solo ofrece un fragmento: no se descarga para no guardarlo como si fuera completo
            error, denegado = PermissionError("iVoox solo ofrece una muestra del episodio"), True
        else:
            self.esperar_turno()
            self.log(f"⬇️  [{pos}] {titulo}", "green")
            self._avisar("ep_inicio", t, titulo, portada=self.indice.filas.get(audio_id, {}).get("Portada")
                         or datos.get("Portada"))
            error, denegado = None, False
            for url_audio in urls_audio(audio_id, html_ep):
                for intento in range(1, INTENTOS_AUDIO + 1):
                    try:
                        self.descargar_audio(url_audio, ruta)
                        self._comprobar_completo(ruta, info)
                        error = None
                        break
                    except (PermissionError, NoDisponible) as e:
                        error = e                # esta URL no vale: se prueba la siguiente
                        denegado = denegado or isinstance(e, PermissionError)
                        break
                    except ERRORES_DESCARGA as e:
                        error = e                # corte de red: se reintenta reanudando
                        if intento < INTENTOS_AUDIO:
                            self.log(f"   ↻ Se cortó la descarga ({e}); intento {intento + 1} "
                                     f"de {INTENTOS_AUDIO}")
                            self.esperar(2, 4)
                if error is None:
                    break
            self.reloj["fin"] = time.monotonic()

        if error is not None:
            self.fallidos.append(t)
            if denegado:
                self.stats["sin_acceso"] += 1
                if info["de_pago"]:
                    aviso = AVISO_SIN_PERMISO if self.con_sesion else AVISO_SIN_SESION
                    if not self.con_sesion:
                        self.log(f"🔒 [{pos}] Exclusivo para mecenas (sin sesión, no se descarga): {titulo}",
                                 "error")
                    else:
                        self.log(f"🔒 Sin acceso a «{titulo}» ({error})", "error")
                    self.indice.anotar(audio_id, **{**datos, "Mecenas": MECENAS_BLOQUEADO},
                                       Estado=ESTADO_SIN_ACCESO, Detalle=aviso, Archivo="")
                    self._avisar("ep_fin", t, titulo, ESTADO_SIN_ACCESO, aviso,
                                 self.indice.filas[audio_id]["Portada"])
                else:
                    pista = ("tu cuenta no tiene acceso o la sesión ha caducado"
                             if self.con_sesion else "puede ser exclusivo para mecenas: inicia sesión")
                    self.log(f"🔒 Sin acceso a «{titulo}» ({pista})", "error")
                    self.indice.anotar(audio_id, **datos, Estado=ESTADO_SIN_ACCESO,
                                       Detalle=f"{error} — {pista}", Archivo="")
                    self._avisar("ep_fin", t, titulo, ESTADO_SIN_ACCESO, f"{error} — {pista}",
                                 self.indice.filas[audio_id]["Portada"])
                return "sin_acceso"
            self.stats["errores"] += 1
            self.log(f"⚠️ Error al descargar «{titulo}»: {error}", "error")
            self.indice.anotar(audio_id, **datos, Estado=ESTADO_FALLIDO, Detalle=error, Archivo="")
            self._avisar("ep_fin", t, titulo, ESTADO_FALLIDO, error, self.indice.filas[audio_id]["Portada"])
            return "error"

        if self.etiquetar:
            self._etiquetar(ruta, t, info)
        self._marcar_hecho(registro, hechos, audio_id)
        self.indice.anotar(audio_id, **datos, Estado=ESTADO_OK, Detalle="", Archivo=ruta.name)
        self._avisar("ep_fin", t, titulo, ESTADO_OK, "", self.indice.filas[audio_id]["Portada"])
        self.stats["ok"] += 1
        self.log("   ✔️ Completado", "green")
        return "ok"

    def _comprobar_completo(self, ruta, info):
        """
        En episodios de mecenas, iVoox podría servir solo un fragmento a quien no tiene
        acceso. Si el MP3 dura mucho menos de lo que dice la ficha, se borra y se trata
        como "sin acceso" (con la sesión de un mecenas llega completo).
        """
        if not (info["de_pago"] and info["duracion"] and MP3 is not None):
            return
        try:
            real = MP3(ruta).info.length
        except Exception:
            return                          # no se pudo medir: se da por bueno
        if real < info["duracion"] * 0.5:
            ruta.unlink(missing_ok=True)
            raise PermissionError(f"solo se ha recibido un fragmento ({formato_duracion(real)} "
                                  f"de {formato_duracion(info['duracion'])})")

    def _etiquetar(self, ruta, t, info):
        """Etiquetas ID3 y carátula. Si algo falla, el MP3 se queda como estaba."""
        try:
            pista = t["numero"] if self.numerar else None
            album = self.nombre_canal if self.tipo == "canal" else (info["podcast"] or self.nombre_canal)
            etiquetar_mp3(ruta, info["titulo"], album, info["fecha"], pista, t["url"],
                          self._imagen(info["imagen"]))
        except DescargaCancelada:
            raise
        except Exception as e:
            self.log(f"   ⚠️ No se pudieron escribir las etiquetas: {e}")

    @staticmethod
    def _marcar_hecho(registro, hechos, audio_id):
        hechos.add(audio_id)
        with open(registro, "a", encoding="utf-8") as f:
            f.write(audio_id + "\n")


# ---------------------------------------------------------------------------
# Comprobación de librerías al arrancar
# ---------------------------------------------------------------------------
# (módulo que se importa, paquete de pip, qué falla sin él, imprescindible)
DEPENDENCIAS = [
    ("curl_cffi", "curl_cffi",
     "iVoox puede bloquear las descargas (error 502) porque el programa no parece un navegador.", True),
    ("openpyxl", "openpyxl",
     "No se generará episodios.xlsx con las portadas: solo un episodios.csv sin imágenes.", True),
    ("PIL", "pillow",
     "No se generará episodios.xlsx con las portadas: solo un episodios.csv sin imágenes.", True),
    ("mutagen", "mutagen",
     "Los MP3 no llevarán etiquetas ni carátula, y no se detectarán los episodios de mecenas "
     "que lleguen recortados.", True),
    ("playwright", "playwright",
     "No funcionará el botón «Iniciar sesión…» (podrás usar Importar, Pegar o Archivo).", True),
    ("browser_cookie3", "browser_cookie3",
     "No funcionará el botón «Importar» de la sesión (es opcional).", False),
]


def dependencias_que_faltan():
    """Lista de (paquete, qué falla, imprescindible) de las librerías que no se pueden cargar."""
    import importlib
    faltan = []
    for modulo, paquete, efecto, imprescindible in DEPENDENCIAS:
        try:
            importlib.import_module(modulo)
        except Exception:
            faltan.append((paquete, efecto, imprescindible))
    return faltan


def texto_aviso_dependencias(faltan):
    """Mensaje para el usuario: qué puede fallar por cada librería y cómo instalarlas."""
    lineas = ["El programa funciona, pero faltan librerías y esto puede fallar:\n"]
    for paquete, efecto, _ in faltan:
        lineas.append(f"•  {paquete}: {efecto}")
    paquetes = " ".join(dict.fromkeys(p for p, _, _ in faltan))
    lineas.append(f"\nPara instalarlas, abre una terminal y ejecuta:\n\n    pip install {paquetes}")
    if getattr(sys, "frozen", False):
        lineas.append("\nEste .exe se generó sin ellas: instálalas y vuelve a generarlo "
                      "(construir.bat o el comando de PyInstaller).")
    else:
        lineas.append("\nDespués, cierra y vuelve a abrir el programa.")
    return "\n".join(lineas)


def regenerar_lista(carpeta, log=lambda msg, tag="normal": None):
    """
    Vuelve a generar episodios.xlsx (o .csv) con los datos ya guardados de un canal,
    sin conectarse a iVoox. Devuelve (ruta del archivo, nº de episodios).
    """
    carpeta = Path(carpeta)
    if not (carpeta / ARCHIVO_DATOS).exists() and not (carpeta / ARCHIVO_CSV).exists():
        raise FileNotFoundError(
            "En esa carpeta no hay datos de episodios.\n\n"
            "Elige la carpeta de un canal descargado con este programa (la que contiene los MP3).")
    indice = IndiceEpisodios(carpeta, log)
    if not indice.filas:
        raise ValueError("La lista de episodios de esa carpeta está vacía.")
    indice.exportar(forzar=True)
    if not indice.ruta:
        raise OSError(f"No se pudo escribir {ARCHIVO_XLSX}.\n\n"
                      "¿Lo tienes abierto en Excel? Ciérralo y vuelve a pulsar «Actualizar Excel».")
    return indice.ruta, len(indice.filas)


# ---------------------------------------------------------------------------
# Selector de episodios con casillas (común a las dos interfaces)
# ---------------------------------------------------------------------------
class SelectorEpisodios:
    """
    Ventana para elegir a mano qué episodios bajar de un canal o lista.
    Clic en una fila = marcar/desmarcar. «Marcar estos» marca según un criterio.
    `al_aceptar(lista_de_trabajos_marcados)` se llama al pulsar Descargar.
    """
    CASILLA = {True: "☑", False: "☐"}

    def __init__(self, padre, titulo, tipo, trabajos, descargados, al_aceptar, tema=None):
        self.trabajos = sorted(trabajos, key=lambda t: t["numero"], reverse=(tipo == "canal"))
        self.descargados = set(descargados)
        self.al_aceptar = al_aceptar
        self.marcados = {t["id"] for t in self.trabajos if t["id"] not in self.descargados}
        self.por_id = {t["id"]: t for t in self.trabajos}

        v = self.v = tk.Toplevel(padre)
        v.title(f"Elegir episodios — {titulo}")
        v.geometry("1060x680")
        v.minsize(820, 480)
        v.transient(padre)
        estilo = ttk.Style(v)
        fondo = None
        if tema:                                    # colores de la aplicación (modo oscuro)
            fondo = tema["fondo"]
            v.configure(bg=fondo)
            estilo.theme_use("clam")
            for w in ("Sel.TFrame", "Sel.TLabelframe"):
                estilo.configure(w, background=fondo)
            estilo.configure("Sel.TLabelframe.Label", background=fondo, foreground=tema["suave"])
            estilo.configure("Sel.TLabel", background=fondo, foreground=tema["texto"])
            estilo.configure("Sel.TCheckbutton", background=fondo, foreground=tema["texto"])
            estilo.map("Sel.TCheckbutton", background=[("active", fondo)])
            estilo.configure("Sel.TButton", background=tema["tarjeta2"], foreground=tema["texto"],
                             bordercolor=tema["borde"], padding=(10, 5))
            estilo.map("Sel.TButton", background=[("active", tema["borde"])])
            estilo.configure("Sel.Accent.TButton", background=tema["violeta"], foreground="white", padding=(14, 6))
            estilo.map("Sel.Accent.TButton", background=[("active", tema["violeta_hover"])])
            estilo.configure("Sel.Treeview", background=tema["tarjeta"], fieldbackground=tema["tarjeta"],
                             foreground=tema["texto"], rowheight=26, bordercolor=tema["borde"])
            estilo.map("Sel.Treeview", background=[("selected", tema["tarjeta2"])],
                       foreground=[("selected", tema["texto"])])
            estilo.configure("Sel.Treeview.Heading", background=tema["tarjeta2"], foreground=tema["texto"],
                             relief="flat")
            estilo.configure("Sel.TEntry", fieldbackground=tema["tarjeta"], foreground=tema["texto"],
                             insertcolor=tema["texto"])
        else:
            estilo.configure("Sel.Treeview", rowheight=24)
            estilo.configure("Sel.Accent.TButton", padding=(14, 6))
        E = {"style": "Sel.TEntry"} if tema else {}

        cab = ttk.Frame(v, padding=(14, 12, 14, 4), style="Sel.TFrame")
        cab.pack(fill="x")
        ttk.Label(cab, text=titulo, font=(None, 14, "bold"), style="Sel.TLabel").pack(side="left")
        self.lbl_cuenta = ttk.Label(cab, text="", style="Sel.TLabel")
        self.lbl_cuenta.pack(side="right")

        fila = ttk.Frame(v, padding=(14, 4), style="Sel.TFrame")
        fila.pack(fill="x")
        ttk.Label(fila, text="Buscar:", style="Sel.TLabel").pack(side="left")
        self.buscar = tk.StringVar()
        ttk.Entry(fila, textvariable=self.buscar, width=34, **E).pack(side="left", padx=(6, 12))
        self.buscar.trace_add("write", lambda *a: self._pintar())
        for texto, orden in (("Todos", self._todos), ("Ninguno", self._ninguno), ("Invertir", self._invertir),
                             ("Solo los no descargados", self._no_descargados)):
            ttk.Button(fila, text=texto, command=orden, style="Sel.TButton").pack(side="left", padx=2)

        crit = ttk.LabelFrame(v, text="Marcar por criterio (sustituye lo marcado)", padding=8,
                              style="Sel.TLabelframe")
        crit.pack(fill="x", padx=14, pady=6)
        self.c_ultimos, self.c_n1, self.c_n2, self.c_f1, self.c_f2 = (tk.StringVar() for _ in range(5))
        self.c_mecenas = tk.BooleanVar(value=False)
        for texto, var, ancho in (("Últimos", self.c_ultimos, 5), ("Nº del", self.c_n1, 6), ("al", self.c_n2, 6),
                                  ("Fecha del", self.c_f1, 11), ("al", self.c_f2, 11)):
            ttk.Label(crit, text=texto, style="Sel.TLabel").pack(side="left", padx=(8, 3))
            ttk.Entry(crit, textvariable=var, width=ancho, **E).pack(side="left")
        ttk.Checkbutton(crit, text="Solo mecenas", variable=self.c_mecenas,
                        style="Sel.TCheckbutton").pack(side="left", padx=12)
        ttk.Button(crit, text="Marcar estos", command=self._por_criterio, style="Sel.TButton").pack(side="left")

        marco = ttk.Frame(v, padding=(14, 0), style="Sel.TFrame")
        marco.pack(fill="both", expand=True)
        cols = (("sel", "", 36, "center"), ("num", "Nº", 60, "e"), ("fecha", "Fecha", 96, "center"),
                ("dur", "Duración", 80, "e"), ("mec", "Mecenas", 74, "center"),
                ("titulo", "Título", 460, "w"), ("estado", "Estado", 110, "w"))
        self.tree = ttk.Treeview(marco, columns=[c[0] for c in cols], show="headings",
                                 selectmode="extended", style="Sel.Treeview")
        for clave, texto, ancho, anc in cols:
            self.tree.heading(clave, text=texto)
            self.tree.column(clave, width=ancho, anchor=anc, stretch=(clave == "titulo"))
        barra = ttk.Scrollbar(marco, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=barra.set)
        self.tree.pack(side="left", fill="both", expand=True)
        barra.pack(side="right", fill="y")
        for t in self.trabajos:
            m = t.get("meta") or {}
            fecha = m.get("fecha")
            self.tree.insert("", "end", iid=t["id"], values=(
                "", t["numero"], datetime.date.fromisoformat(fecha).strftime("%d/%m/%Y") if fecha else "",
                formato_duracion(m["duracion"]) if m.get("duracion") else "",
                "🔒" if m.get("de_pago") else "", m.get("titulo") or t["titulo"],
                "Descargado" if t["id"] in self.descargados else ""))
        self.tree.bind("<Button-1>", self._clic)
        self.tree.bind("<space>", self._espacio)

        pie = ttk.Frame(v, padding=14, style="Sel.TFrame")
        pie.pack(fill="x")
        nota = "Clic en una fila para marcarla o desmarcarla (o selecciona varias y pulsa Espacio)."
        if tipo == "lista" and not any((t.get("meta") or {}).get("fecha") for t in self.trabajos):
            nota += "  En las listas, iVoox no da la fecha ni si es de mecenas hasta abrir cada episodio."
        ttk.Label(pie, text=nota, style="Sel.TLabel", foreground=(tema or {}).get("suave", "gray")).pack(side="left")
        self.btn_ok = ttk.Button(pie, text="Descargar", command=self._aceptar, style="Sel.Accent.TButton")
        self.btn_ok.pack(side="right")
        ttk.Button(pie, text="Cancelar", command=v.destroy, style="Sel.TButton").pack(side="right", padx=8)
        self._pintar()
        try:                                        # centrada sobre la ventana principal
            padre.update_idletasks()
            x = padre.winfo_rootx() + max(0, (padre.winfo_width() - 1060) // 2)
            y = padre.winfo_rooty() + max(0, (padre.winfo_height() - 680) // 2)
            v.geometry(f"+{x}+{y}")
        except tk.TclError:
            pass
        v.grab_set()

    # --- marcar ----------------------------------------------------------------
    def _visibles(self):
        texto = self.buscar.get().strip().lower()
        return [t for t in self.trabajos
                if not texto or texto in ((t.get("meta") or {}).get("titulo") or t["titulo"] or "").lower()
                or texto == str(t["numero"])]

    def _pintar(self):
        visibles = self._visibles()
        ids = {t["id"] for t in visibles}
        for k, t in enumerate(self.trabajos):            # ocultar lo que no coincide con la búsqueda
            if t["id"] in ids:
                self.tree.reattach(t["id"], "", k)
                self.tree.set(t["id"], "sel", self.CASILLA[t["id"] in self.marcados])
            else:
                self.tree.detach(t["id"])
        n = len(self.marcados)
        self.lbl_cuenta.configure(text=f"{len(self.trabajos)} episodios · {n} marcados"
                                  + (f" · mostrando {len(visibles)}" if len(visibles) != len(self.trabajos) else ""))
        self.btn_ok.configure(text=f"Descargar {n} marcados", state="normal" if n else "disabled")

    def _alternar(self, ids):
        ids = list(ids)
        poner = any(i not in self.marcados for i in ids)
        for i in ids:
            (self.marcados.add if poner else self.marcados.discard)(i)
        self._pintar()

    def _clic(self, evento):
        if self.tree.identify_region(evento.x, evento.y) != "cell":
            return
        fila = self.tree.identify_row(evento.y)
        if fila:
            self._alternar([fila])
            return "break"

    def _espacio(self, _evento):
        self._alternar(self.tree.selection())
        return "break"

    def _todos(self):
        self.marcados |= {t["id"] for t in self._visibles()}
        self._pintar()

    def _ninguno(self):
        self.marcados -= {t["id"] for t in self._visibles()}
        self._pintar()

    def _invertir(self):
        for t in self._visibles():
            (self.marcados.discard if t["id"] in self.marcados else self.marcados.add)(t["id"])
        self._pintar()

    def _no_descargados(self):
        self.marcados = {t["id"] for t in self.trabajos if t["id"] not in self.descargados}
        self._pintar()

    def _por_criterio(self):
        try:
            f = {"ultimos": leer_entero(self.c_ultimos.get(), "Últimos"),
                 "num_desde": leer_entero(self.c_n1.get(), "Nº del"),
                 "num_hasta": leer_entero(self.c_n2.get(), "Nº al"),
                 "fecha_desde": normalizar_fecha(self.c_f1.get()),
                 "fecha_hasta": normalizar_fecha(self.c_f2.get()),
                 "solo_mecenas": self.c_mecenas.get()}
        except ValueError as e:
            messagebox.showwarning("Criterio no válido", str(e), parent=self.v)
            return
        self.marcados = {t["id"] for t in filtrar_trabajos(self.trabajos, f)}
        self._pintar()

    def _aceptar(self):
        elegidos = [t for t in self.trabajos if t["id"] in self.marcados]
        self.v.destroy()
        if elegidos:
            self.al_aceptar(elegidos)


# ---------------------------------------------------------------------------
# Interfaz gráfica (CustomTkinter)
# ---------------------------------------------------------------------------
try:
    import customtkinter as ctk
except ImportError:                     # sin CustomTkinter no hay ventana: se avisa al arrancar
    ctk = None

try:
    from PIL import Image as PILImg, ImageDraw
except ImportError:
    PILImg = None

VERSION = "1.1"
NOMBRE_APP = "PodArca"
LEMA = "Tus podcasts, a salvo."
ICONO_ICO = "podarca.ico"
LOGO_PNG = "podarca.png"
LOGO_INCLUIDO = (          # copia de podarca.png (192 px) en base64
    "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"
    "f0AH6eRCWqzYAAAAAElFTkSuQmCC"
)
MAX_FILAS_LISTA = 250                   # filas visibles en la lista de episodios

# Paleta de la identidad visual (azul eléctrico → violeta sobre fondo casi negro)
C = {
    "fondo": "#0A0C1B",
    "lateral": "#0F1230",
    "tarjeta": "#151937",
    "tarjeta2": "#1C2147",
    "borde": "#262C5C",
    "azul": "#3D5AFE",
    "azul_hover": "#2F47D6",
    "violeta": "#8B5CF6",
    "violeta_hover": "#7444E6",
    "texto": "#F3F4FF",
    "suave": "#8D93C2",
    "ok": "#22C55E",
    "aviso": "#F5A524",
    "error": "#F04438",
}
ESTILO_ESTADO = {
    "descargando": ("⬇  Descargando", C["azul"]),
    ESTADO_OK: ("✓  Descargado", C["ok"]),
    ESTADO_FALLIDO: ("✕  Error", C["error"]),
    ESTADO_SIN_ACCESO: ("🔒  Mecenas", C["aviso"]),
}


def recurso(nombre):
    """Ruta de un recurso, tanto ejecutando el .py como dentro del .exe de PyInstaller."""
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    ruta = base / nombre
    if nombre == LOGO_PNG and not ruta.exists():       # falta el archivo: se usa el incluido
        return _logo_de_reserva()
    return ruta


def _logo_de_reserva():
    """Escribe en la carpeta de configuración el logo que va dentro del programa."""
    import base64
    ruta = _carpeta_config() / LOGO_PNG
    try:
        if not ruta.exists():
            ruta.parent.mkdir(parents=True, exist_ok=True)
            ruta.write_bytes(base64.b64decode(LOGO_INCLUIDO))
    except OSError:
        pass
    return ruta


def abrir_en_sistema(ruta):
    ruta = str(ruta)
    if sys.platform == "win32":
        os.startfile(ruta)
    elif sys.platform == "darwin":
        os.system(f'open "{ruta}"')
    else:
        os.system(f'xdg-open "{ruta}" >/dev/null 2>&1 &')


class Imagenes:
    """Carga y recuerda imágenes para la interfaz (miniaturas, logo, marcador de posición)."""

    def __init__(self):
        self._cache = {}

    def logo(self, lado):
        return self._abrir(recurso(LOGO_PNG), lado, redondear=lado // 5)

    def miniatura(self, ruta, lado):
        if ruta and Path(ruta).exists():
            img = self._abrir(Path(ruta), lado, redondear=max(4, lado // 8))
            if img:
                return img
        return self.marcador(lado)

    def marcador(self, lado):
        clave = ("marcador", lado)
        if clave not in self._cache and PILImg is not None:
            base = PILImg.new("RGB", (lado, lado), C["tarjeta2"])
            dib = ImageDraw.Draw(base)
            for y in range(lado):                         # degradado azul → violeta
                t = y / max(1, lado - 1)
                r = int(0x2A + (0x5A - 0x2A) * t)
                g = int(0x34 + (0x2A - 0x34) * t)
                b = int(0xD8 + (0x9A - 0xD8) * t)
                dib.line([(0, y), (lado, y)], fill=(r, g, b))
            logo = recurso(LOGO_PNG)
            if logo.exists():
                with PILImg.open(logo) as im:
                    im = im.convert("RGBA").resize((int(lado * 0.8),) * 2)
                    base.paste(im, ((lado - im.width) // 2,) * 2, im)
            self._cache[clave] = self._ctk(self._esquinas(base, max(4, lado // 8)), lado)
        return self._cache.get(clave)

    def _abrir(self, ruta, lado, redondear=0):
        clave = (str(ruta), lado)
        if clave not in self._cache:
            try:
                with PILImg.open(ruta) as im:
                    im = im.convert("RGBA")
                    ancho, alto = im.size                 # recorte cuadrado centrado
                    m = min(ancho, alto)
                    im = im.crop(((ancho - m) // 2, (alto - m) // 2, (ancho + m) // 2, (alto + m) // 2))
                    im = im.resize((lado * 2, lado * 2))  # x2 para pantallas con escala
                    self._cache[clave] = self._ctk(self._esquinas(im, redondear * 2), lado)
            except Exception:
                self._cache[clave] = None
        return self._cache[clave]

    @staticmethod
    def _esquinas(im, radio):
        if not radio:
            return im
        mascara = PILImg.new("L", im.size, 0)
        ImageDraw.Draw(mascara).rounded_rectangle([0, 0, im.width - 1, im.height - 1], radio, fill=255)
        im = im.convert("RGBA")
        im.putalpha(mascara)
        return im

    @staticmethod
    def _ctk(im, lado):
        return ctk.CTkImage(light_image=im, dark_image=im, size=(lado, lado))


BaseVentana = ctk.CTk if ctk else object


class App(BaseVentana):
    def __init__(self):
        super().__init__()
        ctk.set_appearance_mode("dark")
        self.title(f"{NOMBRE_APP} — {LEMA}")
        self.geometry("1280x960")
        self.minsize(1080, 840)
        self.configure(fg_color=C["fondo"])
        self._poner_icono()

        self.img = Imagenes()
        self.fuente = "Segoe UI" if sys.platform == "win32" else "Helvetica"
        self.cola = queue.Queue()          # los hilos de trabajo solo escriben aquí
        self.stop_event = threading.Event()
        self.pause_event = threading.Event()
        self.hilo = None
        self.hilo_sesion = None
        self.dlg_login = None
        self.cookies = {}                  # sesión del mecenas
        self.sesion_estado = None          # True / False / None (sin comprobar)
        self.descargador = None
        self.fallidos = []
        self.ultimo = None
        self.biblioteca = {}               # carpeta -> {url, nombre}
        self.filas = {}                    # id de episodio -> widgets de su fila
        self._orden_filas = []
        self._vista_previa_url = None
        self._reanudar_tras_login = False
        self._stats = {"ok": 0, "omitidos": 0, "errores": 0, "sin_acceso": 0}
        self.cola_trabajos = []            # cola de descargas pendientes (canales, listas, sueltos)
        self.hechos_cola = []              # resultado de cada trabajo de la cola actual
        self.total_cola = 0
        self.nombres_url = {}              # url -> nombre del canal/lista (vista previa)
        self._previa_pendiente = None
        self.listando = None               # hilo que lista un canal para el selector

        self._variables()
        self._construir()
        self._cargar_sesion_guardada()
        self._cargar_config()
        self._mostrar("descargar")
        self.protocol("WM_DELETE_WINDOW", self._al_cerrar)
        self.after(100, self._procesar_cola)
        self.after(800, self._avisar_dependencias)

    def _avisar_dependencias(self):
        """Avisa al arrancar de las librerías que faltan y de lo que dejará de funcionar."""
        faltan = dependencias_que_faltan()
        for paquete, efecto, _ in faltan:
            self._log(f"⚠️ Falta la librería {paquete}: {efecto}", "error")
        if any(imprescindible for _, _, imprescindible in faltan):
            messagebox.showwarning("Faltan librerías", texto_aviso_dependencias(faltan))

    # --- utilidades de estilo ------------------------------------------------
    def F(self, tam=13, peso="normal"):
        return ctk.CTkFont(family=self.fuente, size=tam, weight=peso)

    def _poner_icono(self):
        ico = recurso(ICONO_ICO)
        try:
            if sys.platform == "win32" and ico.exists():
                self.iconbitmap(str(ico))
                # que la barra de tareas muestre el icono propio y no el de Python
                import ctypes
                ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("PodArca.Descargador")
            elif recurso(LOGO_PNG).exists():
                self._icono_tk = tk.PhotoImage(file=str(recurso(LOGO_PNG)))
                self.iconphoto(True, self._icono_tk)
        except Exception:
            pass

    def _tarjeta(self, padre, **kw):
        return ctk.CTkFrame(padre, fg_color=C["tarjeta"], corner_radius=16,
                            border_width=1, border_color=C["borde"], **kw)

    def _boton(self, padre, texto, orden, principal=False, **kw):
        estilo = dict(fg_color=C["violeta"], hover_color=C["violeta_hover"], text_color="white",
                      font=self.F(15, "bold"), height=44, corner_radius=22) if principal else \
            dict(fg_color=C["tarjeta2"], hover_color=C["borde"], text_color=C["texto"],
                 font=self.F(13), height=34, corner_radius=17, border_width=1, border_color=C["borde"])
        estilo.update(kw)
        return ctk.CTkButton(padre, text=texto, command=orden, **estilo)

    def _interruptor(self, padre, texto, var, ayuda=None):
        fila = ctk.CTkFrame(padre, fg_color="transparent")
        ctk.CTkSwitch(fila, text=texto, variable=var, font=self.F(13), text_color=C["texto"],
                      progress_color=C["violeta"], button_color="white",
                      button_hover_color="#E5E7FF").pack(anchor="w")
        if ayuda:
            ctk.CTkLabel(fila, text=ayuda, font=self.F(11), text_color=C["suave"],
                         justify="left", anchor="w").pack(anchor="w", padx=(50, 0))
        return fila

    def _entrada(self, padre, placeholder="", **kw):
        return ctk.CTkEntry(padre, placeholder_text=placeholder, height=40, corner_radius=12,
                            fg_color=C["fondo"], border_color=C["borde"], text_color=C["texto"],
                            placeholder_text_color=C["suave"], font=self.F(13), **kw)

    # --- construcción --------------------------------------------------------
    def _variables(self):
        self.novedades_var = tk.BooleanVar(value=True)
        self.numerar_var = tk.BooleanVar(value=False)
        self.fechar_var = tk.BooleanVar(value=False)
        self.etiquetar_var = tk.BooleanVar(value=True)
        self.portadas_var = tk.BooleanVar(value=True)
        self.recordar_var = tk.BooleanVar(value=True)
        self.navegador_var = tk.StringVar(value="Firefox")
        self.espera_var = tk.StringVar(value=ESPERAS[0])
        self.al_terminar_var = tk.StringVar(value=AL_TERMINAR[0])   # no se guarda: siempre empieza así
        self.reloj = {}
        self.dlg_apagado = None

    def _construir(self):
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)
        self._lateral()
        self.contenido = ctk.CTkFrame(self, fg_color="transparent")
        self.contenido.grid(row=0, column=1, sticky="nsew", padx=24, pady=20)
        self.contenido.grid_columnconfigure(0, weight=1)
        self.contenido.grid_rowconfigure(0, weight=1)
        self.paginas = {
            "descargar": self._pagina_descargar(),
            "biblioteca": self._pagina_biblioteca(),
            "ajustes": self._pagina_ajustes(),
        }

    def _lateral(self):
        lat = ctk.CTkFrame(self, fg_color=C["lateral"], corner_radius=0, width=250)
        lat.grid(row=0, column=0, sticky="nsw")
        lat.grid_propagate(False)
        lat.grid_columnconfigure(0, weight=1)
        lat.grid_rowconfigure(5, weight=1)

        cab = ctk.CTkFrame(lat, fg_color="transparent")
        cab.grid(row=0, column=0, pady=(28, 6))
        logo = self.img.logo(84)
        if logo:
            ctk.CTkLabel(cab, image=logo, text="").pack()
        marca = ctk.CTkFrame(cab, fg_color="transparent")
        marca.pack(pady=(10, 0))
        ctk.CTkLabel(marca, text="POD", font=self.F(26, "bold"), text_color=C["texto"]).pack(side="left")
        ctk.CTkLabel(marca, text="ARCA", font=self.F(26, "bold"), text_color=C["violeta"]).pack(side="left")
        ctk.CTkLabel(lat, text=LEMA.upper(), font=self.F(9), text_color=C["suave"]).grid(row=1, column=0)

        self.nav = {}
        for fila, (clave, texto) in enumerate((("descargar", "⬇   Descargar"),
                                                ("biblioteca", "▤   Biblioteca"),
                                                ("ajustes", "⚙   Ajustes")), start=2):
            b = ctk.CTkButton(lat, text=texto, anchor="w", height=44, corner_radius=12,
                              font=self.F(14, "bold"), fg_color="transparent", hover_color=C["tarjeta2"],
                              text_color=C["suave"], command=lambda c=clave: self._mostrar(c))
            b.grid(row=fila, column=0, sticky="ew", padx=16, pady=(28 if fila == 2 else 4, 0))
            self.nav[clave] = b

        # ritmo de descarga y qué hacer al acabar
        op = ctk.CTkFrame(lat, fg_color="transparent")
        op.grid(row=5, column=0, sticky="sew", padx=16, pady=(0, 14))
        estilo = dict(height=34, corner_radius=12, fg_color=C["tarjeta2"], button_color=C["borde"],
                      button_hover_color=C["violeta"], dropdown_fg_color=C["tarjeta2"], text_color=C["texto"],
                      font=self.F(13), dropdown_font=self.F(13))
        ctk.CTkLabel(op, text="Espera entre episodios (min)", font=self.F(11), text_color=C["suave"]).pack(anchor="w")
        self.combo_espera = ctk.CTkComboBox(op, values=ESPERAS, variable=self.espera_var,
                                            command=lambda _v: self._cambio_espera(), border_width=1,
                                            border_color=C["borde"], **estilo)
        self.combo_espera.pack(fill="x", pady=(2, 10))
        for evento in ("<Return>", "<FocusOut>"):
            self.combo_espera.bind(evento, lambda e: self._cambio_espera())
        ctk.CTkLabel(op, text="Al terminar", font=self.F(11), text_color=C["suave"]).pack(anchor="w")
        ctk.CTkOptionMenu(op, values=AL_TERMINAR, variable=self.al_terminar_var, **estilo).pack(fill="x", pady=(2, 0))

        # estado de la sesión de mecenas, abajo
        chip = ctk.CTkFrame(lat, fg_color=C["tarjeta"], corner_radius=14,
                            border_width=1, border_color=C["borde"])
        chip.grid(row=6, column=0, sticky="ew", padx=16, pady=(0, 8))
        self.chip_punto = ctk.CTkLabel(chip, text="●", font=self.F(16), text_color=C["suave"], width=20)
        self.chip_punto.pack(side="left", padx=(12, 4), pady=10)
        textos = ctk.CTkFrame(chip, fg_color="transparent")
        textos.pack(side="left", fill="x", expand=True, pady=8)
        ctk.CTkLabel(textos, text="Cuenta de mecenas", font=self.F(11), text_color=C["suave"],
                     anchor="w").pack(anchor="w")
        self.chip_texto = ctk.CTkLabel(textos, text="Sin sesión", font=self.F(13, "bold"),
                                       text_color=C["texto"], anchor="w")
        self.chip_texto.pack(anchor="w")
        for w in (chip, self.chip_punto, textos, self.chip_texto):
            w.bind("<Button-1>", lambda e: self._mostrar("ajustes"))
        ctk.CTkLabel(lat, text=f"v{VERSION}", font=self.F(10), text_color=C["suave"]).grid(
            row=7, column=0, pady=(0, 14))

    def _mostrar(self, clave):
        for nombre, pagina in self.paginas.items():
            pagina.grid_forget()
        self.paginas[clave].grid(row=0, column=0, sticky="nsew")
        for nombre, boton in self.nav.items():
            activo = nombre == clave
            boton.configure(fg_color=C["tarjeta2"] if activo else "transparent",
                            text_color=C["texto"] if activo else C["suave"])
        if clave == "biblioteca":
            self._pintar_biblioteca()

    def _titulo(self, padre, texto, sub):
        caja = ctk.CTkFrame(padre, fg_color="transparent")
        ctk.CTkLabel(caja, text=texto, font=self.F(26, "bold"), text_color=C["texto"],
                     anchor="w").pack(anchor="w")
        ctk.CTkLabel(caja, text=sub, font=self.F(13), text_color=C["suave"], anchor="w").pack(anchor="w")
        return caja

    # --- página Descargar ----------------------------------------------------
    def _pagina_descargar(self):
        pag = ctk.CTkFrame(self.contenido, fg_color="transparent")
        pag.grid_columnconfigure(0, weight=1)
        pag.grid_rowconfigure(4, weight=1)
        self._titulo(pag, "Descargar", "Canales, listas o episodios sueltos de iVoox: pega una o varias URLs, una por línea.").grid(
            row=0, column=0, sticky="w", pady=(0, 14))

        # Canal: URL + vista previa
        t = self._tarjeta(pag)
        t.grid(row=1, column=0, sticky="ew")
        t.grid_columnconfigure(1, weight=1)
        self.prev_img = ctk.CTkLabel(t, text="", image=self.img.marcador(96))
        self.prev_img.grid(row=0, column=0, rowspan=3, padx=16, pady=16)
        fila = ctk.CTkFrame(t, fg_color="transparent")
        fila.grid(row=0, column=1, sticky="ew", padx=(0, 16), pady=(16, 6))
        fila.grid_columnconfigure(0, weight=1)
        self.url_entrada = ctk.CTkTextbox(fila, height=78, corner_radius=12, fg_color=C["fondo"],
                                          border_width=2, border_color=C["borde"], text_color=C["texto"],
                                          font=self.F(13), wrap="none")
        self.url_entrada.grid(row=0, column=0, sticky="ew")
        self._boton(fila, "Ver", self._vista_previa, height=40, width=80).grid(row=0, column=1, padx=(8, 0), sticky="n")
        self.prev_nombre = ctk.CTkLabel(t, text="Nada seleccionado todavía", font=self.F(18, "bold"),
                                        text_color=C["texto"], anchor="w")
        self.prev_nombre.grid(row=1, column=1, sticky="ew", padx=(0, 16))
        self.prev_detalle = ctk.CTkLabel(t, text="Pega la URL de un canal, una lista o uno o varios episodios (uno por línea).",
                                         font=self.F(12), text_color=C["suave"], anchor="w", justify="left")
        self.prev_detalle.grid(row=2, column=1, sticky="ew", padx=(0, 16), pady=(0, 16))
        self.url_entrada.bind("<KeyRelease>", lambda e: self._programar_previa())
        self.url_entrada.bind("<<Paste>>", lambda e: self._programar_previa(150))
        self.url_entrada.bind("<FocusOut>", lambda e: self._vista_previa(silencioso=True))

        # Destino + botón principal
        t2 = self._tarjeta(pag)
        t2.grid(row=2, column=0, sticky="ew", pady=10)
        t2.grid_columnconfigure(0, weight=3)
        t2.grid_columnconfigure(1, weight=2)
        ctk.CTkLabel(t2, text="Carpeta de descarga", font=self.F(12), text_color=C["suave"]).grid(
            row=0, column=0, sticky="w", padx=16, pady=(12, 2))
        ctk.CTkLabel(t2, text="Nombre de la carpeta (opcional)", font=self.F(12), text_color=C["suave"]).grid(
            row=0, column=1, sticky="w", padx=(0, 16), pady=(12, 2))
        f_dir = ctk.CTkFrame(t2, fg_color="transparent")
        f_dir.grid(row=1, column=0, sticky="ew", padx=16, pady=(0, 14))
        f_dir.grid_columnconfigure(0, weight=1)
        self.directorio_entrada = self._entrada(f_dir, "Elige dónde guardar los audios")
        self.directorio_entrada.grid(row=0, column=0, sticky="ew")
        self._boton(f_dir, "Elegir…", self._seleccionar_directorio, height=40, width=90).grid(
            row=0, column=1, padx=(8, 0))
        self.carpeta_entrada = self._entrada(t2, "Se usa el nombre del canal o lista")
        self.carpeta_entrada.grid(row=1, column=1, sticky="ew", padx=(0, 16), pady=(0, 14))

        que = ctk.CTkFrame(t2, fg_color="transparent")
        que.grid(row=2, column=0, columnspan=2, sticky="ew", padx=16, pady=(0, 12))
        ctk.CTkLabel(que, text="Qué descargar", font=self.F(12), text_color=C["suave"]).pack(side="left", padx=(0, 10))
        self.modo = ctk.CTkSegmentedButton(que, values=["Todo", "Últimos", "Nº", "Fechas", "Mecenas"],
                                           command=self._cambio_modo, font=self.F(12),
                                           selected_color=C["violeta"], selected_hover_color=C["violeta_hover"],
                                           unselected_color=C["tarjeta2"], unselected_hover_color=C["borde"],
                                           fg_color=C["tarjeta2"], text_color=C["texto"])
        self.modo.pack(side="left")
        self.modo_param = ctk.CTkFrame(que, fg_color="transparent")
        self.modo_param.pack(side="left", padx=12)
        self.btn_elegir = self._boton(que, "☑  Elegir a mano…", self._elegir_episodios, width=160)
        self.btn_elegir.pack(side="right")
        self.param = {}
        self.modo.set("Todo")
        self._cambio_modo("Todo")

        acciones = ctk.CTkFrame(t2, fg_color="transparent")
        acciones.grid(row=3, column=0, columnspan=2, sticky="ew", padx=16, pady=(0, 16))
        acciones.grid_columnconfigure(1, weight=1)
        self._interruptor(acciones, "Solo novedades", self.novedades_var).grid(row=0, column=0, sticky="w")
        self.btn_completar = self._boton(acciones, "🧩  Completar datos del Excel", self._completar_datos, width=230)
        self.btn_completar.grid(row=0, column=1, sticky="e", padx=12)
        self.btn_descargar = self._boton(acciones, "Descargar  →", self._iniciar, principal=True, width=220)
        self.btn_descargar.grid(row=0, column=2, sticky="e")

        # Progreso
        t3 = self._tarjeta(pag)
        t3.grid(row=3, column=0, sticky="ew", pady=(0, 6))
        t3.grid_columnconfigure(1, weight=1)
        self.ahora_img = ctk.CTkLabel(t3, text="", image=self.img.marcador(64))
        self.ahora_img.grid(row=0, column=0, rowspan=3, padx=16, pady=14)
        self.ahora_titulo = ctk.CTkLabel(t3, text="Esperando…", font=self.F(14, "bold"),
                                         text_color=C["texto"], anchor="w")
        self.ahora_titulo.grid(row=0, column=1, sticky="ew", pady=(14, 2))
        self.barra_archivo = ctk.CTkProgressBar(t3, height=8, corner_radius=4,
                                                progress_color=C["azul"], fg_color=C["tarjeta2"])
        self.barra_archivo.set(0)
        self.barra_archivo.grid(row=1, column=1, sticky="ew")
        self.lbl_archivo = ctk.CTkLabel(t3, text="", font=self.F(11), text_color=C["suave"], anchor="w")
        self.lbl_archivo.grid(row=2, column=1, sticky="ew", pady=(0, 10))
        der = ctk.CTkFrame(t3, fg_color="transparent")
        der.grid(row=0, column=2, rowspan=3, padx=16, pady=10, sticky="e")
        self.lbl_cola = ctk.CTkLabel(der, text="", font=self.F(11, "bold"), text_color=C["violeta"])
        self.lbl_cola.pack(anchor="e")
        self.lbl_total = ctk.CTkLabel(der, text="—", font=self.F(22, "bold"), text_color=C["texto"])
        self.lbl_total.pack(anchor="e")
        ctk.CTkLabel(der, text="episodios", font=self.F(11), text_color=C["suave"]).pack(anchor="e")
        self.barra_total = ctk.CTkProgressBar(der, width=180, height=6, corner_radius=3,
                                              progress_color=C["violeta"], fg_color=C["tarjeta2"])
        self.barra_total.set(0)
        self.barra_total.pack(anchor="e", pady=(6, 0))
        self.lbl_stats = ctk.CTkLabel(der, text="", font=self.F(11), text_color=C["suave"],
                                      justify="right", wraplength=300)
        self.lbl_stats.pack(anchor="e", pady=(4, 0))

        ctrl = ctk.CTkFrame(t3, fg_color="transparent")
        ctrl.grid(row=3, column=0, columnspan=3, sticky="ew", padx=16, pady=(0, 14))
        self.btn_pausar = self._boton(ctrl, "⏸  Pausar", self._pausar_o_continuar, width=110, state="disabled")
        self.btn_pausar.pack(side="left")
        self.btn_finalizar = self._boton(ctrl, "■  Finalizar", self._finalizar, width=110, state="disabled")
        self.btn_finalizar.pack(side="left", padx=8)
        self.btn_reintentar = self._boton(ctrl, "↻  Reintentar fallidos", self._reintentar, width=170,
                                          state="disabled")
        self.btn_reintentar.pack(side="left")
        self.btn_carpeta = self._boton(ctrl, "Abrir carpeta", self._abrir_carpeta, width=120, state="disabled")
        self.btn_carpeta.pack(side="right")
        self.btn_abrir = self._boton(ctrl, "Abrir lista Excel", self._abrir_lista, width=140, state="disabled")
        self.btn_abrir.pack(side="right", padx=8)
        self.btn_excel = self._boton(ctrl, "↻  Actualizar Excel", self._actualizar_excel, width=150)
        self.btn_excel.pack(side="right")

        # Episodios / Detalles
        tabs = ctk.CTkTabview(pag, fg_color=C["tarjeta"], corner_radius=16, border_width=1,
                              border_color=C["borde"], segmented_button_fg_color=C["tarjeta2"],
                              segmented_button_selected_color=C["violeta"],
                              segmented_button_selected_hover_color=C["violeta_hover"],
                              segmented_button_unselected_color=C["tarjeta2"],
                              segmented_button_unselected_hover_color=C["borde"],
                              text_color=C["texto"], anchor="w")
        tabs.grid(row=4, column=0, sticky="nsew")
        tabs.add("Episodios")
        tabs.add("Detalles")
        self.lista = ctk.CTkScrollableFrame(tabs.tab("Episodios"), fg_color="transparent",
                                            scrollbar_button_color=C["borde"])
        self.lista.pack(fill="both", expand=True)
        self.lista.grid_columnconfigure(0, weight=1)
        self.lista_vacia = ctk.CTkLabel(self.lista, text="Aquí irán apareciendo los episodios.",
                                        font=self.F(13), text_color=C["suave"])
        self.lista_vacia.grid(row=0, column=0, pady=30)
        self.log_text = ctk.CTkTextbox(tabs.tab("Detalles"), fg_color=C["fondo"], text_color=C["texto"],
                                       font=ctk.CTkFont(family="Consolas", size=12), corner_radius=12,
                                       wrap="word")
        self.log_text.pack(fill="both", expand=True)
        self.log_text.tag_config("normal", foreground=C["texto"])
        self.log_text.tag_config("green", foreground="#7CF0A8")
        self.log_text.tag_config("error", foreground="#FF8A80")
        return pag

    # --- página Biblioteca ---------------------------------------------------
    def _pagina_biblioteca(self):
        pag = ctk.CTkFrame(self.contenido, fg_color="transparent")
        pag.grid_columnconfigure(0, weight=1)
        pag.grid_rowconfigure(1, weight=1)
        self._titulo(pag, "Biblioteca", "Tus canales, listas y episodios sueltos. Busca novedades con un clic.").grid(
            row=0, column=0, sticky="w", pady=(0, 14))
        self.biblio_marco = ctk.CTkScrollableFrame(pag, fg_color="transparent",
                                                   scrollbar_button_color=C["borde"])
        self.biblio_marco.grid(row=1, column=0, sticky="nsew")
        for col in range(3):
            self.biblio_marco.grid_columnconfigure(col, weight=1, uniform="b")
        return pag

    def _datos_canal(self, carpeta):
        """Recuentos de un canal a partir de su lista de episodios."""
        datos = {"total": 0, "ok": 0, "mecenas": 0, "fallos": 0}
        try:
            for f in json.loads((Path(carpeta) / ARCHIVO_DATOS).read_text(encoding="utf-8")):
                datos["total"] += 1
                if f.get("Estado") == ESTADO_OK:
                    datos["ok"] += 1
                elif f.get("Mecenas") == MECENAS_BLOQUEADO:
                    datos["mecenas"] += 1
                else:
                    datos["fallos"] += 1
        except (OSError, ValueError, TypeError):
            pass
        return datos

    def _pintar_biblioteca(self):
        for w in self.biblio_marco.winfo_children():
            w.destroy()
        canales = [(c, d) for c, d in self.biblioteca.items() if Path(c).exists()]
        if not canales:
            ctk.CTkLabel(self.biblio_marco, text="Todavía no has descargado ningún canal ni lista.",
                         font=self.F(14), text_color=C["suave"]).grid(row=0, column=0, columnspan=3, pady=60)
            return
        for k, (carpeta, info) in enumerate(sorted(canales, key=lambda x: x[1].get("nombre", "").lower())):
            d = self._datos_canal(carpeta)
            t = self._tarjeta(self.biblio_marco)
            t.grid(row=k // 3, column=k % 3, sticky="nsew", padx=8, pady=8)
            portada = Path(carpeta) / CARPETA_PORTADAS / PORTADA_CANAL
            ctk.CTkLabel(t, text="", image=self.img.miniatura(portada, 150)).pack(pady=(18, 10))
            tipo = info.get("tipo") or "canal"
            ctk.CTkLabel(t, text=TIPOS_TEXTO.get(tipo, "Canal").upper(), font=self.F(10, "bold"),
                         text_color=C["violeta"]).pack()
            ctk.CTkLabel(t, text=info.get("nombre") or Path(carpeta).name, font=self.F(15, "bold"),
                         text_color=C["texto"], wraplength=230).pack(padx=14)
            resumen = f"{d['ok']} descargados"
            if d["mecenas"]:
                resumen += f"  ·  🔒 {d['mecenas']} de mecenas"
            if d["fallos"]:
                resumen += f"  ·  {d['fallos']} con error"
            ctk.CTkLabel(t, text=resumen, font=self.F(11), text_color=C["suave"],
                         wraplength=230).pack(pady=(4, 12))
            if info.get("url"):
                self._boton(t, "Buscar novedades" if tipo == "canal" else "Actualizar lista",
                            lambda c=carpeta, i=info: self._actualizar_canal(c, i),
                            principal=True, height=36, font=self.F(13, "bold")).pack(fill="x", padx=16)
            fila = ctk.CTkFrame(t, fg_color="transparent")
            fila.pack(fill="x", padx=16, pady=(8, 16))
            self._boton(fila, "Carpeta", lambda c=carpeta: abrir_en_sistema(c), width=80).pack(
                side="left", expand=True, fill="x")
            lista = Path(carpeta) / ARCHIVO_XLSX
            self._boton(fila, "Lista", lambda r=lista: r.exists() and abrir_en_sistema(r), width=70).pack(
                side="left", expand=True, fill="x", padx=6)
            self._boton(fila, "Quitar", lambda c=carpeta: self._quitar_canal(c), width=70,
                        text_color=C["suave"]).pack(side="left", expand=True, fill="x")
            fila.pack_configure(pady=(8, 6))
            self._boton(t, "↻  Actualizar Excel", lambda c=carpeta: self._actualizar_excel(Path(c)),
                        height=30).pack(fill="x", padx=16, pady=(0, 6))
            self._boton(t, "🧩  Completar datos", lambda c=carpeta: self._completar_datos(Path(c)),
                        height=30).pack(fill="x", padx=16, pady=(0, 16))

    def _actualizar_canal(self, carpeta, info):
        if self.hilo and self.hilo.is_alive():
            messagebox.showinfo(NOMBRE_APP, "Ya hay una descarga en curso.")
            return
        self._poner_urls(info["url"])
        self._mostrar("descargar")
        self._vista_previa(silencioso=True)
        tipo = info.get("tipo") or "canal"
        self._empezar_cola([{"tipo": tipo, "url": info["url"], "urls": None, "destino": Path(carpeta),
                             "nombre": info.get("nombre", ""), "trabajos": None, "filtro": None,
                             "motivo": None, "novedades": True}])

    def _quitar_canal(self, carpeta):
        if messagebox.askyesno(NOMBRE_APP, "¿Quitar este canal de la Biblioteca?\n\n"
                                           "No se borra nada de la carpeta."):
            self.biblioteca.pop(carpeta, None)
            self._guardar_config()
            self._pintar_biblioteca()

    # --- página Ajustes ------------------------------------------------------
    def _pagina_ajustes(self):
        pag = ctk.CTkScrollableFrame(self.contenido, fg_color="transparent", scrollbar_button_color=C["borde"])
        pag.grid_columnconfigure((0, 1), weight=1, uniform="a")
        self._titulo(pag, "Ajustes", "Opciones de descarga y tu cuenta de mecenas.").grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(0, 14))

        op = self._tarjeta(pag)
        op.grid(row=1, column=0, sticky="nsew", padx=(0, 8))
        ctk.CTkLabel(op, text="Descargas", font=self.F(16, "bold"), text_color=C["texto"]).pack(
            anchor="w", padx=18, pady=(16, 8))
        for texto, var, ayuda in (
                ("Solo novedades", self.novedades_var, "Para al llegar a lo ya descargado."),
                ("Numerar episodios", self.numerar_var, "001 = el más antiguo."),
                ("Fecha delante del nombre", self.fechar_var, "AAAA-MM-DD - Título.mp3"),
                ("Etiquetas y carátula en el MP3", self.etiquetar_var, "Título, podcast, fecha y portada (ID3)."),
                ("Portadas en la lista Excel", self.portadas_var, "Se guardan en la carpeta «portadas».")):
            self._interruptor(op, texto, var, ayuda).pack(anchor="w", padx=18, pady=6)
        ctk.CTkFrame(op, fg_color="transparent", height=10).pack()

        cu = self._tarjeta(pag)
        cu.grid(row=1, column=1, sticky="nsew", padx=(8, 0))
        ctk.CTkLabel(cu, text="Cuenta de mecenas", font=self.F(16, "bold"), text_color=C["texto"]).pack(
            anchor="w", padx=18, pady=(16, 4))
        ctk.CTkLabel(cu, text="Inicia sesión en iVoox para bajar los episodios exclusivos de los "
                              "canales que apoyas. La contraseña la escribes en la web de iVoox: "
                              "el programa no la ve.", font=self.F(12), text_color=C["suave"],
                     wraplength=360, justify="left", anchor="w").pack(anchor="w", fill="x", padx=18)
        self.lbl_sesion = ctk.CTkLabel(cu, text="Sin sesión (solo episodios públicos)", font=self.F(13, "bold"),
                                       text_color=C["suave"])
        self.lbl_sesion.pack(anchor="w", padx=18, pady=(12, 8))
        fila = ctk.CTkFrame(cu, fg_color="transparent")
        fila.pack(fill="x", padx=18)
        self.btn_login = self._boton(fila, "🔑  Iniciar sesión…", self._iniciar_sesion, principal=True,
                                     height=38, font=self.F(13, "bold"))
        self.btn_login.pack(side="left", fill="x", expand=True)
        self.btn_comprobar = self._boton(fila, "Comprobar", self._comprobar_sesion, width=100, height=38)
        self.btn_comprobar.pack(side="left", padx=8)
        self._boton(fila, "Cerrar sesión", self._cerrar_sesion, width=110, height=38).pack(side="left")
        rec = ctk.CTkFrame(cu, fg_color="transparent")
        rec.pack(anchor="w", padx=18, pady=(12, 4))
        ctk.CTkSwitch(rec, text="Recordar sesión en este equipo", variable=self.recordar_var,
                      command=self._cambio_recordar, font=self.F(13), text_color=C["texto"],
                      progress_color=C["violeta"], button_color="white",
                      button_hover_color="#E5E7FF").pack(anchor="w")
        ctk.CTkLabel(cu, text="Otras formas de cargar la sesión", font=self.F(12), text_color=C["suave"]).pack(
            anchor="w", padx=18, pady=(10, 4))
        otras = ctk.CTkFrame(cu, fg_color="transparent")
        otras.pack(fill="x", padx=18, pady=(0, 18))
        ctk.CTkOptionMenu(otras, variable=self.navegador_var, values=["Firefox", "Chrome", "Edge", "Brave", "Opera"],
                          width=110, height=34, corner_radius=17, fg_color=C["tarjeta2"],
                          button_color=C["borde"], button_hover_color=C["violeta"],
                          dropdown_fg_color=C["tarjeta2"], font=self.F(13)).pack(side="left")
        self._boton(otras, "Importar", self._importar_navegador, width=86).pack(side="left", padx=6)
        self._boton(otras, "Pegar…", self._pegar_cookies, width=76).pack(side="left")
        self._boton(otras, "Archivo…", self._cargar_archivo_cookies, width=86).pack(side="left", padx=6)

        ac = self._tarjeta(pag)
        ac.grid(row=2, column=0, columnspan=2, sticky="ew", pady=16)
        fila = ctk.CTkFrame(ac, fg_color="transparent")
        fila.pack(fill="x", padx=18, pady=16)
        logo = self.img.logo(56)
        if logo:
            ctk.CTkLabel(fila, image=logo, text="").pack(side="left")
        txt = ctk.CTkFrame(fila, fg_color="transparent")
        txt.pack(side="left", padx=14)
        ctk.CTkLabel(txt, text=f"{NOMBRE_APP} {VERSION}", font=self.F(15, "bold"), text_color=C["texto"]).pack(anchor="w")
        ctk.CTkLabel(txt, text=f"{LEMA}  ·  Configuración en {_carpeta_config()}", font=self.F(11),
                     text_color=C["suave"]).pack(anchor="w")
        return pag

    # --- lista de episodios --------------------------------------------------
    def _limpiar_lista(self):
        for fila in self.filas.values():
            fila["marco"].destroy()
        self.filas.clear()
        self._orden_filas.clear()
        self.lista_vacia.grid(row=0, column=0, pady=30)

    def _fila_episodio(self, audio_id, numero, titulo, estado, detalle, portada):
        if audio_id in self.filas:
            fila = self.filas[audio_id]
        else:
            self.lista_vacia.grid_forget()
            marco = ctk.CTkFrame(self.lista, fg_color=C["tarjeta2"], corner_radius=12, height=60)
            marco.grid_columnconfigure(2, weight=1)
            img = ctk.CTkLabel(marco, text="", image=self.img.miniatura(portada, 44))
            img.grid(row=0, column=0, rowspan=2, padx=(10, 10), pady=8)
            num = ctk.CTkLabel(marco, text=f"#{numero}", font=self.F(11), text_color=C["suave"], width=46)
            num.grid(row=0, column=1, rowspan=2, sticky="w")
            tit = ctk.CTkLabel(marco, text="", font=self.F(13, "bold"), text_color=C["texto"], anchor="w")
            tit.grid(row=0, column=2, sticky="ew", pady=(8, 0))
            det = ctk.CTkLabel(marco, text="", font=self.F(11), text_color=C["suave"], anchor="w")
            det.grid(row=1, column=2, sticky="ew", pady=(0, 8))
            pill = ctk.CTkLabel(marco, text="", font=self.F(12, "bold"), corner_radius=12,
                                width=130, height=26)
            pill.grid(row=0, column=3, rowspan=2, padx=12)
            fila = {"marco": marco, "img": img, "tit": tit, "det": det, "pill": pill, "portada": portada}
            self.filas[audio_id] = fila
            self._orden_filas.append(audio_id)
            if len(self._orden_filas) > MAX_FILAS_LISTA:          # se quitan las más antiguas
                viejo = self._orden_filas.pop(0)
                self.filas.pop(viejo)["marco"].destroy()
            # la más reciente arriba
            for k, i in enumerate(reversed(self._orden_filas)):
                self.filas[i]["marco"].grid(row=k, column=0, sticky="ew", pady=3, padx=2)
        fila["tit"].configure(text=titulo if len(titulo) <= 95 else titulo[:92] + "…")
        texto, color = ESTILO_ESTADO.get(estado, (estado or "", C["suave"]))
        fila["pill"].configure(text=texto, fg_color=color, text_color="white" if estado != ESTADO_SIN_ACCESO else "#2B1700")
        corto = detalle if len(detalle) <= 120 else detalle[:117] + "…"
        fila["det"].configure(text=corto, text_color=C["aviso"] if estado == ESTADO_SIN_ACCESO else C["suave"])
        if portada and portada != fila["portada"]:
            fila["img"].configure(image=self.img.miniatura(portada, 44))
            fila["portada"] = portada

    # --- vista previa del canal ----------------------------------------------
    def _texto_urls(self):
        return self.url_entrada.get("1.0", "end").strip()

    def _poner_urls(self, texto):
        self.url_entrada.delete("1.0", "end")
        self.url_entrada.insert("1.0", texto or "")

    def _programar_previa(self, espera=900):
        if self._previa_pendiente:
            self.after_cancel(self._previa_pendiente)
        self._previa_pendiente = self.after(espera, lambda: self._vista_previa(silencioso=True))

    def _vista_previa(self, silencioso=False):
        self._previa_pendiente = None
        texto = self._texto_urls()
        urls, malas = separar_urls(texto)
        clave = "\n".join(u for _, u in urls)
        if clave == self._vista_previa_url:
            return
        self._vista_previa_url = clave
        if not urls:
            self.prev_img.configure(image=self.img.marcador(96))
            self.prev_nombre.configure(text="Nada seleccionado todavía" if not texto else "No hay URLs de iVoox")
            self.prev_detalle.configure(text="Pega la URL de un canal, una lista o uno o varios episodios (uno por línea)."
                                        if not malas else f"No reconozco: {malas[0][:80]}")
            return
        if len(urls) > 1:
            cuenta = {}
            for tipo, _ in urls:
                cuenta[tipo] = cuenta.get(tipo, 0) + 1
            partes = [f"{n} {nombre}{'s' if n > 1 else ''}" for tipo, nombre in
                      (("canal", "canal"), ("lista", "lista"), ("episodio", "episodio"))
                      for n in [cuenta.get(tipo, 0)] if n]
            self.prev_img.configure(image=self.img.marcador(96))
            self.prev_nombre.configure(text=f"Cola de descargas: {len(urls)} URLs")
            self._resumen_cola = "  ·  ".join(partes) + "  ·  se bajarán una tras otra" + (
                f"  ·  {len(malas)} no válidas" if malas else "")
            self.prev_detalle.configure(text=self._resumen_cola)
            faltan = [u for t, u in urls if t != "episodio" and u not in self.nombres_url]
            if faltan:                       # nombres de canales/listas para sus carpetas
                cookies = dict(self.cookies)

                def nombres():
                    http, hallados = ClienteHTTP(reintentos=2, cookies=cookies), {}
                    for u in faltan:
                        try:
                            r = http.get(url_pagina(u, 1))
                            if r.status_code == 200:
                                hallados[u] = extraer_info_canal(r.text)["nombre"]
                            r.close()
                        except Exception:
                            pass
                    self.cola.put(("nombres", clave, hallados))

                threading.Thread(target=nombres, daemon=True).start()
            return
        tipo, url = urls[0]
        self.prev_nombre.configure(text="Buscando…")
        self.prev_detalle.configure(text=url)
        cookies = dict(self.cookies)

        def trabajo():
            try:
                http = ClienteHTTP(reintentos=2, cookies=cookies)
                r = http.get(url_pagina(url, 1) if tipo != "episodio" else url)
                if r.status_code != 200:
                    raise RuntimeError(f"iVoox respondió {r.status_code}")
                html = r.text
                r.close()
                if tipo == "episodio":
                    ep = extraer_info_episodio(html, RE_EPISODIO.search(url).group(1), "")
                    info = {"nombre": ep["titulo"], "autor": ep["podcast"] or "", "imagen": ep["imagen"],
                            "episodios": None, "fecha": ep["fecha"], "duracion": ep["duracion"],
                            "de_pago": ep["de_pago"]}
                else:
                    info = extraer_info_canal(html)
                info["tipo"] = tipo
                datos = None
                if info["imagen"]:
                    ri = http.get(info["imagen"], reintentos=2)
                    datos = ri.content if ri.status_code == 200 else None
                    ri.close()
                self.cola.put(("vista_previa", clave, url, info, datos, None))
            except Exception as e:
                self.cola.put(("vista_previa", clave, url, None, None, e))

        threading.Thread(target=trabajo, daemon=True).start()

    def _pintar_vista_previa(self, clave, url, info, datos, error):
        if clave != self._vista_previa_url:
            return
        if error or not info:
            self.prev_nombre.configure(text="No se pudo cargar")
            self.prev_detalle.configure(text=str(error) if error else "")
            self.prev_img.configure(image=self.img.marcador(96))
            self._vista_previa_url = None
            return
        tipo = info["tipo"]
        if tipo != "episodio" and info["nombre"]:
            self.nombres_url[url] = info["nombre"]
        self.prev_nombre.configure(text=info["nombre"] or "iVoox")
        partes = [{"canal": "Canal", "lista": "Lista", "episodio": "Episodio"}[tipo]]
        if info.get("autor"):
            partes.append(("de " if tipo == "episodio" else "Por ") + info["autor"])
        if info.get("episodios"):
            partes.append(f"{info['episodios']:,} episodios".replace(",", "."))
        if info.get("fecha"):
            partes.append(datetime.date.fromisoformat(info["fecha"]).strftime("%d/%m/%Y"))
        if info.get("duracion"):
            partes.append(formato_duracion(info["duracion"]))
        if info.get("de_pago"):
            partes.append("🔒 de mecenas")
        self.prev_detalle.configure(text="  ·  ".join(partes))
        if datos and PILImg is not None:
            try:
                im = PILImg.open(io.BytesIO(datos)).convert("RGBA").resize((192, 192))
                foto = ctk.CTkImage(light_image=Imagenes._esquinas(im, 24), dark_image=Imagenes._esquinas(im, 24),
                                    size=(96, 96))
                self.prev_img.configure(image=foto)
                self._foto_previa = foto
            except Exception:
                pass
        if tipo != "episodio" and info["nombre"]:
            self.carpeta_entrada.configure(placeholder_text=limpiar_nombre(info["nombre"]))
        elif tipo == "episodio":
            self.carpeta_entrada.configure(placeholder_text=CARPETA_SUELTOS)

    def _mostrar_estado_sesion(self, texto, color, chip=None):
        self.lbl_sesion.configure(text=texto, text_color=color)
        if chip:
            self.chip_texto.configure(text=chip)
            self.chip_punto.configure(text_color=color)

    def _cargar_sesion_guardada(self):
        cookies, fecha = cargar_sesion()
        if cookies:
            self.cookies = cookies
            cuando = time.strftime("%d/%m/%Y", time.localtime(fecha)) if fecha else "antes"
            self._mostrar_estado_sesion(f"🔑 Sesión recordada (guardada el {cuando})", C["ok"], "Sesión guardada")
            self._comprobar_sesion(silencioso=True)

    def _fijar_cookies(self, cookies, origen, verificada=None):
        if not cookies:
            messagebox.showwarning("Sin cookies",
                                   "No se encontraron cookies de ivoox.com. ¿Has iniciado sesión en iVoox?")
            return
        self.cookies = cookies
        if verificada is False:
            self._mostrar_estado_sesion(f"⚠ Sesión cargada ({origen}), pero iVoox no te reconoce",
                                        C["aviso"], "Sin confirmar")
        else:
            self._mostrar_estado_sesion(f"🔑 Sesión cargada ({origen})", C["ok"], "Sesión activa")
        if self.hilo and self.hilo.is_alive() and self.descargador:
            self.descargador.cookies_pendientes = dict(cookies)
        if self.recordar_var.get():
            try:
                guardar_sesion(cookies)
            except OSError as e:
                self._log(f"⚠️ No se pudo guardar la sesión: {e}", "error")

    def _cambio_recordar(self):
        if not self.recordar_var.get():
            borrar_sesion()
        elif self.cookies:
            try:
                guardar_sesion(self.cookies)
            except OSError:
                pass

    def _iniciar_sesion(self):
        if self.hilo_sesion and self.hilo_sesion.is_alive():
            return
        if sync_playwright is None:
            messagebox.showerror(
                "Falta un componente",
                "Para iniciar sesión desde el programa hace falta Playwright:\n\n"
                "    pip install playwright\n\n"
                "Mientras tanto puedes usar 'Importar', 'Pegar…' o 'Archivo…'.")
            return
        listo, cancelar = threading.Event(), threading.Event()

        dlg = ctk.CTkToplevel(self)
        dlg.title("Iniciar sesión en iVoox")
        dlg.configure(fg_color=C["fondo"])
        dlg.transient(self)
        dlg.resizable(False, False)
        caja = self._tarjeta(dlg)
        caja.pack(padx=16, pady=16)
        lbl = ctk.CTkLabel(caja, text="Abriendo el navegador…", font=self.F(14, "bold"),
                           text_color=C["texto"], wraplength=400, justify="left")
        lbl.pack(anchor="w", padx=18, pady=(16, 6))
        ctk.CTkLabel(caja, text="Inicia sesión como siempre (email y contraseña, Google, Apple…). "
                                "La contraseña la escribes en la web de iVoox: el programa no la ve ni la guarda.",
                     font=self.F(12), text_color=C["suave"], wraplength=400, justify="left").pack(anchor="w", padx=18)
        botones = ctk.CTkFrame(caja, fg_color="transparent")
        botones.pack(fill="x", padx=18, pady=16)

        def ya():
            listo.set()
            btn_ok.configure(state="disabled")
            lbl.configure(text="Comprobando la sesión…")

        def cancelar_login():
            cancelar.set()
            dlg.destroy()

        btn_ok = self._boton(botones, "Ya he iniciado sesión", ya, principal=True, height=38,
                             font=self.F(13, "bold"))
        btn_ok.pack(side="left", fill="x", expand=True)
        self._boton(botones, "Cancelar", cancelar_login, width=100, height=38).pack(side="left", padx=(8, 0))
        dlg.protocol("WM_DELETE_WINDOW", cancelar_login)
        self.dlg_login, self.lbl_login = dlg, lbl
        self.btn_login.configure(state="disabled")

        def trabajo():
            try:
                cookies = sesion_con_navegador(listo, cancelar,
                                               avisar=lambda m: self.cola.put(("login_aviso", m)))
                if cancelar.is_set():
                    self.cola.put(("sesion", {}, None, None))
                    return
                self.cola.put(("login_aviso", "Comprobando la sesión…"))
                self.cola.put(("sesion", cookies, sesion_activa(cookies), None))
            except Exception as e:
                self.cola.put(("sesion", {}, None, e))

        self.hilo_sesion = threading.Thread(target=trabajo, daemon=True)
        self.hilo_sesion.start()

    def _fin_login(self, cookies, verificada, error):
        self.btn_login.configure(state="normal")
        if self.dlg_login is not None and self.dlg_login.winfo_exists():
            self.dlg_login.destroy()
        self.dlg_login = None
        if error:
            messagebox.showerror("No se pudo iniciar sesión", str(error))
            return
        if verificada is None and not cookies:
            return
        if not cookies:
            messagebox.showwarning("Sin sesión", "No se obtuvo ninguna cookie de iVoox.")
            return
        self._fijar_cookies(cookies, "inicio de sesión", verificada)
        if self._reanudar_tras_login and self.pause_event.is_set() and self.hilo and self.hilo.is_alive():
            self._pausar_o_continuar()
        self._reanudar_tras_login = False
        if verificada:
            self._log("🔑 Sesión de iVoox iniciada correctamente.", "green")
        else:
            messagebox.showwarning("Sesión sin confirmar",
                                   "Se ha guardado la sesión, pero iVoox no te reconoce como identificado.\n"
                                   "¿Llegaste a completar el inicio de sesión antes de pulsar el botón?")

    def _comprobar_sesion(self, silencioso=False):
        if not self.cookies:
            if not silencioso:
                messagebox.showinfo("Sin sesión", "No hay ninguna sesión cargada.")
            return
        self.btn_comprobar.configure(state="disabled")
        if not silencioso:
            self._mostrar_estado_sesion("Comprobando…", C["suave"])
        cookies = dict(self.cookies)
        threading.Thread(target=lambda: self.cola.put(("comprobacion", sesion_activa(cookies))),
                         daemon=True).start()

    def _resultado_comprobacion(self, activa):
        self.btn_comprobar.configure(state="normal")
        if activa:
            self._mostrar_estado_sesion("🔑 Sesión activa", C["ok"], "Sesión activa")
        elif activa is None:
            self._mostrar_estado_sesion("⚠ No se pudo comprobar (¿sin conexión?)", C["aviso"], "Sin comprobar")
        else:
            self._mostrar_estado_sesion("⚠ La sesión ha caducado: vuelve a iniciarla", C["error"], "Caducada")

    def _importar_navegador(self):
        nav = self.navegador_var.get()
        try:
            self._fijar_cookies(cookies_del_navegador(nav), nav)
        except RuntimeError as e:
            messagebox.showerror("No se pudo importar", str(e))

    def _cargar_archivo_cookies(self):
        ruta = filedialog.askopenfilename(title="Archivo de cookies",
                                          filetypes=[("Cookies", "*.txt *.json"), ("Todos", "*.*")])
        if ruta:
            try:
                texto = Path(ruta).read_text(encoding="utf-8", errors="ignore")
            except OSError as e:
                messagebox.showerror("Error", str(e))
                return
            self._fijar_cookies(parsear_cookies(texto), Path(ruta).name)

    def _pegar_cookies(self):
        ventana = ctk.CTkToplevel(self)
        ventana.title("Pegar cookies de iVoox")
        ventana.configure(fg_color=C["fondo"])
        ventana.transient(self)
        ctk.CTkLabel(ventana, justify="left", font=self.F(12), text_color=C["suave"], text=(
            "En el navegador, con la sesión de iVoox iniciada: F12 → pestaña Red (Network) →\n"
            "recarga la página → pulsa la primera petición → copia el valor de la cabecera 'Cookie'.\n"
            "También vale el contenido de un cookies.txt o el JSON de la extensión Cookie-Editor."
        )).pack(anchor="w", padx=16, pady=(16, 8))
        caja = ctk.CTkTextbox(ventana, width=640, height=160, fg_color=C["tarjeta"], corner_radius=12)
        caja.pack(fill="both", expand=True, padx=16)
        caja.focus_set()

        def aceptar():
            cookies = parsear_cookies(caja.get("1.0", tk.END))
            ventana.destroy()
            self._fijar_cookies(cookies, "pegadas")

        self._boton(ventana, "Aceptar", aceptar, principal=True, height=38, width=160).pack(pady=16)

    def _cerrar_sesion(self):
        self.cookies = {}
        borrar_sesion()
        self._mostrar_estado_sesion("Sin sesión (solo episodios públicos)", C["suave"], "Sin sesión")

    def _aviso_caducidad(self):
        self.btn_pausar.configure(text="▶  Continuar")
        self._mostrar_estado_sesion("⚠ La sesión ha caducado", C["error"], "Caducada")
        if messagebox.askyesno(
                "Sesión caducada",
                "iVoox ha dejado de reconocer tu sesión.\n\n"
                "La descarga está en pausa. ¿Quieres iniciar sesión ahora?\n\n"
                "Si eliges No, pulsa 'Continuar' para seguir sin sesión, o 'Finalizar'."):
            self._reanudar_tras_login = True
            self._iniciar_sesion()

    # --- ritmo y apagado -----------------------------------------------------
    def _espera_actual(self):
        try:
            self._espera_valida = leer_espera(self.espera_var.get())
        except ValueError:
            pass
        return getattr(self, "_espera_valida", 0)

    def _cambio_espera(self):
        try:
            segundos = leer_espera(self.espera_var.get())
        except ValueError:
            return                              # a medio escribir: se avisa al empezar
        if self.descargador:
            self.descargador.pausa_entre = segundos      # vale también para la descarga en curso

    def _cuenta_atras(self, accion, segundos=CUENTA_ATRAS):
        """Ventana con cuenta atrás antes de apagar o hibernar."""
        dlg = self.dlg_apagado = ctk.CTkToplevel(self)
        dlg.title(f"{accion} el equipo")
        dlg.configure(fg_color=C["fondo"])
        dlg.resizable(False, False)
        dlg.attributes("-topmost", True)
        caja = self._tarjeta(dlg)
        caja.pack(padx=16, pady=16)
        lbl = ctk.CTkLabel(caja, text="", font=self.F(15, "bold"), text_color=C["texto"], width=380)
        lbl.pack(padx=18, pady=(18, 6))
        ctk.CTkLabel(caja, text="La tarea ha terminado.", font=self.F(12), text_color=C["suave"]).pack()
        estado = {"quedan": segundos, "tarea": None}

        def cerrar():
            if estado["tarea"]:
                dlg.after_cancel(estado["tarea"])
            self.dlg_apagado = None
            dlg.destroy()

        def cancelar():
            cerrar()
            self.al_terminar_var.set(AL_TERMINAR[0])
            self._log(f"✋ Cancelado: el equipo no se va a {accion.lower()}.")

        def ejecutar():
            cerrar()
            self.al_terminar_var.set(AL_TERMINAR[0])    # al volver de hibernar no se repite
            self._guardar_config()
            self._log(f"⏻ {accion} el equipo…")
            try:
                apagar_o_hibernar(accion)
            except (OSError, subprocess.SubprocessError) as e:
                self._log(f"❌ No se pudo {accion.lower()}: {e}", "error")
                ayuda = ("\n\n¿Está activada la hibernación? Se activa con «powercfg /h on» "
                         "en un terminal de administrador.") if accion == "Hibernar" else ""
                messagebox.showerror(NOMBRE_APP, f"No se pudo {accion.lower()} el equipo:\n{e}{ayuda}")

        def tic():
            if estado["quedan"] <= 0:
                estado["tarea"] = None
                ejecutar()
                return
            lbl.configure(text=f"{accion} el equipo en {estado['quedan']} s")
            estado["quedan"] -= 1
            estado["tarea"] = dlg.after(1000, tic)

        botones = ctk.CTkFrame(caja, fg_color="transparent")
        botones.pack(fill="x", padx=18, pady=16)
        self._boton(botones, "Cancelar", cancelar, principal=True, height=38).pack(side="left", fill="x", expand=True)
        self._boton(botones, f"{accion} ahora", ejecutar, width=140, height=38).pack(side="left", padx=(8, 0))
        dlg.protocol("WM_DELETE_WINDOW", cancelar)
        tic()
        self.update_idletasks()                      # centrada sobre la ventana principal
        dlg.geometry(f"+{self.winfo_rootx() + max(0, self.winfo_width() // 2 - 220)}"
                     f"+{self.winfo_rooty() + max(0, self.winfo_height() // 2 - 90)}")

        def bloquear():
            try:
                dlg.lift()
                dlg.grab_set()
            except tk.TclError:
                pass
        dlg.after(200, bloquear)

    def _al_acabar(self, cancelado):
        """Si se pidió apagar o hibernar y no se ha detenido a mano, inicia la cuenta atrás."""
        accion = self.al_terminar_var.get()
        if cancelado or accion == AL_TERMINAR[0]:
            return False
        self._cuenta_atras(accion)
        return True

    # --- configuración -------------------------------------------------------
    def _cargar_config(self):
        cfg = cargar_config()
        if cfg.get("url"):
            self._poner_urls(str(cfg["url"]))
            self.after(600, lambda: self._vista_previa(silencioso=True))
        if cfg.get("directorio"):
            self.directorio_entrada.insert(0, str(cfg["directorio"]))
        for clave, var, defecto in (("novedades", self.novedades_var, True), ("numerar", self.numerar_var, False),
                                    ("fechar", self.fechar_var, False), ("etiquetar", self.etiquetar_var, True),
                                    ("portadas", self.portadas_var, True)):
            var.set(bool(cfg.get(clave, defecto)))
        if cfg.get("navegador") in ("Firefox", "Chrome", "Edge", "Brave", "Opera"):
            self.navegador_var.set(cfg["navegador"])
        try:
            leer_espera(str(cfg.get("espera") or ""))
            self.espera_var.set(str(cfg.get("espera") or ESPERAS[0]))
        except ValueError:
            pass
        if isinstance(cfg.get("biblioteca"), dict):
            self.biblioteca = {k: v for k, v in cfg["biblioteca"].items()
                               if isinstance(v, dict) and (v.get("url") or v.get("tipo") == "episodios")}

    def _guardar_config(self):
        guardar_config({
            "url": self._texto_urls(),
            "directorio": self.directorio_entrada.get().strip(),
            "novedades": self.novedades_var.get(),
            "numerar": self.numerar_var.get(),
            "fechar": self.fechar_var.get(),
            "etiquetar": self.etiquetar_var.get(),
            "portadas": self.portadas_var.get(),
            "navegador": self.navegador_var.get(),
            "espera": self.espera_var.get(),
            "biblioteca": self.biblioteca,
        })

    # --- acciones ------------------------------------------------------------
    def _cambio_modo(self, valor):
        for w in self.modo_param.winfo_children():
            w.destroy()
        self.param = {}

        def caja(clave, ancho, ayuda):
            e = ctk.CTkEntry(self.modo_param, width=ancho, height=32, corner_radius=10, fg_color=C["fondo"],
                             border_color=C["borde"], text_color=C["texto"], placeholder_text=ayuda,
                             placeholder_text_color=C["suave"], font=self.F(12))
            e.pack(side="left", padx=3)
            self.param[clave] = e

        def texto(t):
            ctk.CTkLabel(self.modo_param, text=t, font=self.F(12), text_color=C["suave"]).pack(side="left", padx=3)

        if valor == "Últimos":
            caja("ultimos", 60, "10")
            texto("episodios más recientes")
        elif valor == "Nº":
            texto("del")
            caja("num_desde", 70, "100")
            texto("al")
            caja("num_hasta", 70, "150")
        elif valor == "Fechas":
            texto("del")
            caja("fecha_desde", 110, "DD/MM/AAAA")
            texto("al")
            caja("fecha_hasta", 110, "DD/MM/AAAA")
        elif valor == "Mecenas":
            texto("solo los episodios exclusivos para mecenas")
        else:
            texto("todos los episodios")

    def _filtro_ui(self):
        """Lo elegido en «Qué descargar» como filtro (lanza ValueError si algo no es válido)."""
        modo = self.modo.get()
        v = {k: e.get() for k, e in self.param.items()}
        if modo == "Últimos":
            n = leer_entero(v.get("ultimos"), "Últimos")
            if not n:
                raise ValueError("Escribe cuántos episodios recientes quieres bajar.")
            return {"ultimos": n}
        if modo == "Nº":
            f = {"num_desde": leer_entero(v.get("num_desde"), "Nº del"),
                 "num_hasta": leer_entero(v.get("num_hasta"), "Nº al")}
            if not any(f.values()):
                raise ValueError("Escribe al menos un número de episodio (del … al …).")
            return f
        if modo == "Fechas":
            f = {"fecha_desde": normalizar_fecha(v.get("fecha_desde")),
                 "fecha_hasta": normalizar_fecha(v.get("fecha_hasta"))}
            if not any(f.values()):
                raise ValueError("Escribe al menos una fecha (DD/MM/AAAA).")
            return f
        if modo == "Mecenas":
            return {"solo_mecenas": True}
        return None

    def _seleccionar_directorio(self):
        carpeta = filedialog.askdirectory(title="Selecciona directorio de descarga")
        if carpeta:
            self.directorio_entrada.delete(0, tk.END)
            self.directorio_entrada.insert(0, carpeta)

    def _log(self, msg, tag="normal"):
        self.log_text.insert(tk.END, msg + "\n", tag)
        self.log_text.see(tk.END)

    def _iniciar(self):
        if self.hilo and self.hilo.is_alive():
            return
        urls, malas = separar_urls(self._texto_urls())
        if not urls:
            messagebox.showwarning("Falta la URL", "Pega la URL de un canal, una lista o uno o varios episodios de iVoox."
                                   + (f"\n\nNo reconozco: {malas[0]}" if malas else ""))
            return
        if malas and not messagebox.askyesno(NOMBRE_APP, f"{len(malas)} líneas no son URLs de iVoox y se ignorarán:\n\n"
                                             + "\n".join(m[:90] for m in malas[:5]) + "\n\n¿Seguir?"):
            return
        if not self.directorio_entrada.get().strip():
            messagebox.showwarning("Falta la carpeta", "Elige dónde guardar los audios.")
            return
        try:
            filtro = self._filtro_ui()
        except ValueError as e:
            messagebox.showwarning("Qué descargar", str(e))
            return
        self._guardar_config()
        episodios = [u for t, u in urls if t == "episodio"]
        otros = [(t, u) for t, u in urls if t != "episodio"]
        n = len(otros) + (1 if episodios else 0)
        cola = [dict(self._trabajo_para(t, u, n), filtro=filtro) for t, u in otros]
        if episodios:
            cola.append(self._trabajo_para("episodios", None, n, episodios))
        if filtro and not otros:
            self._log("ℹ️ «Qué descargar» solo se aplica a canales y listas.")
        self._empezar_cola(cola)

    def _trabajo_para(self, tipo, url, n_trabajos, urls=None):
        """Trabajo de la cola con su carpeta: el nombre escrito (si solo hay uno) o el del canal/lista."""
        directorio = Path(self.directorio_entrada.get().strip())
        escrito = self.carpeta_entrada.get().strip()
        if tipo == "episodios":
            nombre = escrito if escrito and n_trabajos == 1 else CARPETA_SUELTOS
        elif escrito and n_trabajos == 1:
            nombre = escrito
        else:
            nombre = self.nombres_url.get(url) or re.sub(
                r"(_sq_f\d+|_bk_list_\d+)?(_\d+)?\.html$", "", url.rstrip("/").split("/")[-1]) or "iVoox"
        return {"tipo": tipo, "url": url, "urls": urls, "destino": directorio / limpiar_nombre(nombre),
                "nombre": self.nombres_url.get(url, "") if url else "", "trabajos": None,
                "filtro": None, "motivo": None, "novedades": self.novedades_var.get()}

    def _empezar_cola(self, cola):
        try:
            leer_espera(self.espera_var.get())
        except ValueError as e:
            messagebox.showwarning("Espera entre episodios", str(e))
            return
        self.reloj = {}                     # la primera descarga no espera
        self.cola_trabajos = list(cola)
        self.total_cola = len(cola)
        self.hechos_cola = []
        self.fallidos = []
        self._limpiar_lista()
        self.log_text.delete("1.0", tk.END)
        self._siguiente_trabajo()

    def _siguiente_trabajo(self):
        trabajo = self.cola_trabajos.pop(0)
        k = self.total_cola - len(self.cola_trabajos)
        self.lbl_cola.configure(text=f"Descarga {k} de {self.total_cola}" if self.total_cola > 1 else "")
        self._lanzar(trabajo)

    def _reintentar(self):
        if (self.hilo and self.hilo.is_alive()) or not self.fallidos:
            return
        self._empezar_cola([dict(trabajo, trabajos=list(fallidos), filtro=None, motivo="reintento")
                            for trabajo, fallidos in self.fallidos])

    def _elegir_episodios(self):
        """Lista el canal o lista completo y abre el selector con casillas."""
        if (self.hilo and self.hilo.is_alive()) or (self.listando and self.listando.is_alive()):
            return
        urls, _ = separar_urls(self._texto_urls())
        canales = [(t, u) for t, u in urls if t in ("canal", "lista")]
        if len(urls) != 1 or not canales:
            messagebox.showinfo(NOMBRE_APP, "Para elegir episodios a mano, pega la URL de un solo canal o lista.")
            return
        if not self.directorio_entrada.get().strip():
            messagebox.showwarning("Falta la carpeta", "Elige primero dónde guardar los audios.")
            return
        tipo, url = canales[0]
        trabajo = self._trabajo_para(tipo, url, 1)
        self._parar_listado = threading.Event()
        dlg = ctk.CTkToplevel(self)
        dlg.title("Leyendo episodios")
        dlg.configure(fg_color=C["fondo"])
        dlg.transient(self)
        dlg.resizable(False, False)
        caja = self._tarjeta(dlg)
        caja.pack(padx=16, pady=16)
        ctk.CTkLabel(caja, text=f"Leyendo {'el canal' if tipo == 'canal' else 'la lista'}…",
                     font=self.F(15, "bold"), text_color=C["texto"]).pack(anchor="w", padx=18, pady=(16, 4))
        self.lbl_listando = ctk.CTkLabel(caja, text="Conectando con iVoox…", font=self.F(12),
                                         text_color=C["suave"], width=380, anchor="w")
        self.lbl_listando.pack(anchor="w", padx=18)
        self._boton(caja, "Cancelar", lambda: (self._parar_listado.set(), dlg.destroy()), width=110).pack(
            anchor="e", padx=18, pady=16)
        self.dlg_listando = dlg
        avisar = lambda tipo_ev, *datos: (self.cola.put(("sel_progreso", datos[0]))
                                          if tipo_ev == "log" else None)
        d = DescargadorCanal(url, trabajo["destino"], avisar, self._parar_listado, threading.Event(),
                             cookies=dict(self.cookies), tipo=tipo, nombre_canal=trabajo["nombre"])

        def listar():
            try:
                trabajos, hechos = d.solo_listar()
                self.cola.put(("sel_fin", trabajo, d.nombre_canal, trabajos, hechos, None))
            except DescargaCancelada:
                self.cola.put(("sel_fin", trabajo, "", [], set(), "cancelado"))
            except Exception as e:
                self.cola.put(("sel_fin", trabajo, "", [], set(), e))

        self.listando = threading.Thread(target=listar, daemon=True)
        self.listando.start()

    def _fin_listado(self, trabajo, nombre, trabajos, hechos, error):
        if getattr(self, "dlg_listando", None) is not None and self.dlg_listando.winfo_exists():
            self.dlg_listando.destroy()
        if error == "cancelado":
            return
        if error:
            messagebox.showerror("No se pudo leer", str(error))
            return
        if not trabajos:
            messagebox.showinfo(NOMBRE_APP, "No se encontraron episodios.")
            return
        if nombre:
            trabajo["nombre"] = nombre
            self.nombres_url[trabajo["url"]] = nombre
            if not self.carpeta_entrada.get().strip():
                trabajo["destino"] = Path(self.directorio_entrada.get().strip()) / limpiar_nombre(nombre)

        def aceptar(elegidos):
            self._empezar_cola([dict(trabajo, trabajos=elegidos, motivo="seleccion", filtro=None)])

        SelectorEpisodios(self, trabajo["nombre"] or "Episodios", trabajo["tipo"], trabajos, hechos, aceptar, tema=C)

    def _abrir_lista(self):
        ruta = self.ultimo and self.ultimo.get("lista")
        if ruta and Path(ruta).exists():
            abrir_en_sistema(ruta)

    def _abrir_carpeta(self):
        if self.ultimo and Path(self.ultimo["destino"]).exists():
            abrir_en_sistema(self.ultimo["destino"])

    def _carpeta_actual(self):
        """Carpeta del canal: la de la última descarga o la que indican los campos de la ventana."""
        if self.ultimo:
            return Path(self.ultimo["destino"])
        directorio = self.directorio_entrada.get().strip()
        if not directorio:
            return None
        urls, _ = separar_urls(self._texto_urls())
        if len(urls) == 1:
            tipo, url = urls[0]
            return self._trabajo_para("episodios" if tipo == "episodio" else tipo, url, 1)["destino"]
        carpeta = self.carpeta_entrada.get().strip()
        return Path(directorio) / limpiar_nombre(carpeta) if carpeta else Path(directorio)

    def _actualizar_excel(self, carpeta=None):
        """Regenera episodios.xlsx con los datos guardados, sin descargar nada."""
        if self.hilo and self.hilo.is_alive():
            messagebox.showinfo(NOMBRE_APP, "Espera a que termine la descarga: el Excel se actualiza solo al final.")
            return
        carpeta = carpeta or self._carpeta_actual()
        if not carpeta or not (Path(carpeta) / ARCHIVO_DATOS).exists() and not (Path(carpeta) / ARCHIVO_CSV).exists():
            inicial = carpeta if carpeta and carpeta.exists() else (carpeta.parent if carpeta else "")
            elegida = filedialog.askdirectory(title="Elige la carpeta del canal (la que contiene los MP3)",
                                              initialdir=str(inicial))
            if not elegida:
                return
            carpeta = Path(elegida)
        self.btn_excel.configure(state="disabled", text="Actualizando…")
        self._log(f"📋 Actualizando la lista de {carpeta}…")
        avisar = lambda msg, tag="normal": self.cola.put(("log", msg, tag))

        def trabajo():
            try:
                ruta, n = regenerar_lista(carpeta, avisar)
                self.cola.put(("excel", str(ruta), n, None))
            except Exception as e:
                self.cola.put(("excel", None, 0, e))

        threading.Thread(target=trabajo, daemon=True).start()

    def _fin_excel(self, ruta, n, error):
        self.btn_excel.configure(state="normal", text="↻  Actualizar Excel")
        if error:
            self._log(f"❌ {error}", "error")
            messagebox.showerror("No se pudo actualizar el Excel", str(error))
            return
        self._log(f"📋 Lista actualizada: {ruta} ({n} episodios)", "green")
        if self.ultimo is None:
            self.ultimo = {"url": "", "tipo": "canal", "destino": Path(ruta).parent, "canal": "", "nombre": "", "lista": ruta}
        else:
            self.ultimo["lista"] = ruta
        self.btn_abrir.configure(state="normal")
        self.btn_carpeta.configure(state="normal")
        aviso = "" if ruta.endswith(".xlsx") else "\n\n(Sin openpyxl/pillow se ha generado un CSV sin portadas.)"
        if messagebox.askyesno(NOMBRE_APP, f"Lista actualizada con {n} episodios:\n{ruta}{aviso}\n\n¿Abrirla ahora?"):
            self._abrir_lista()

    def _completar_datos(self, carpeta=None):
        """Va a iVoox a por los datos que faltan en la lista de una carpeta, sin descargar audio."""
        if self.hilo and self.hilo.is_alive():
            messagebox.showinfo(NOMBRE_APP, "Espera a que termine la tarea en curso.")
            return
        carpeta = Path(carpeta) if carpeta else self._carpeta_actual()
        hay = lambda c: c and ((c / ARCHIVO_DATOS).exists() or (c / ARCHIVO_CSV).exists())
        if not hay(carpeta):
            inicial = carpeta if carpeta and carpeta.exists() else (carpeta.parent if carpeta else "")
            elegida = filedialog.askdirectory(title="Elige la carpeta del canal (la que contiene los MP3)",
                                              initialdir=str(inicial))
            if not elegida:
                return
            carpeta = Path(elegida)
            if not hay(carpeta):
                messagebox.showwarning(NOMBRE_APP, "En esa carpeta no hay datos de episodios.\n\n"
                                       "Elige la carpeta de un canal descargado con este programa.")
                return
        info = self.biblioteca.get(str(carpeta), {})
        self._mostrar("descargar")
        self.cola_trabajos = [{"tipo": info.get("tipo") or "canal", "url": info.get("url") or "", "urls": None,
                               "destino": carpeta, "nombre": info.get("nombre", ""), "trabajos": None,
                               "filtro": None, "motivo": None, "completar": True}]
        self.total_cola, self.hechos_cola = 1, []      # los fallidos pendientes de reintento se conservan
        self._limpiar_lista()
        self.log_text.delete("1.0", tk.END)
        self._siguiente_trabajo()

    def _lanzar(self, trabajo):
        self.stop_event.clear()
        self.pause_event.clear()
        destino = trabajo["destino"]
        etiqueta = {"canal": "Canal", "lista": "Lista", "episodios": "Episodios sueltos"}[trabajo["tipo"]]
        completar = trabajo.get("completar", False)
        if completar:
            etiqueta = "Completar datos"
        self._log(f"\n━━━ {etiqueta}: {trabajo['nombre'] or trabajo['url'] or destino.name} ━━━", "green")
        self._log(f"📁 Destino: {destino}")
        if trabajo.get("filtro"):
            self._log(f"🎯 Qué descargar: {describir_filtro(trabajo['filtro'])}")
        self.barra_total.set(0)
        self.barra_archivo.set(0)
        self.lbl_total.configure(text="—")
        self.lbl_archivo.configure(text="")
        self.ahora_titulo.configure(text="Preparando…")
        self._estado_botones(descargando=True)

        clave = str(destino)
        previo = self.biblioteca.get(clave, {})
        if not completar:
            self.biblioteca[clave] = {"url": trabajo["url"], "tipo": trabajo["tipo"],
                                      "nombre": previo.get("nombre") or trabajo["nombre"] or destino.name}
            self._guardar_config()

        descargador = DescargadorCanal(
            trabajo["url"], destino, lambda *d: self.cola.put(d),
            self.stop_event, self.pause_event,
            numerar=self.numerar_var.get(), cookies=dict(self.cookies),
            fechar=self.fechar_var.get(), etiquetar=self.etiquetar_var.get(),
            trabajos=trabajo["trabajos"], nombre_canal=trabajo["nombre"],
            portadas=self.portadas_var.get(), solo_novedades=trabajo.get("novedades", True),
            tipo=trabajo["tipo"], urls_episodios=trabajo["urls"], filtro=trabajo.get("filtro"),
            motivo=trabajo.get("motivo") or "reintento",
            pausa_entre=0 if completar else self._espera_actual(), reloj=self.reloj)
        self.descargador = descargador
        self.ultimo = dict(trabajo, canal=trabajo["nombre"], lista=None)

        def tarea():
            cancelado, error = False, None
            try:
                mantener_despierto(True)
                descargador.completar_datos() if completar else descargador.ejecutar()
            except DescargaCancelada:
                cancelado = True
            except Exception as e:
                error = e
            finally:
                mantener_despierto(False)
            self.cola.put(("fin", descargador.stats, str(destino), cancelado, error))

        self.hilo = threading.Thread(target=tarea, daemon=True)
        self.hilo.start()

    def _pausar_o_continuar(self):
        if self.pause_event.is_set():
            self.pause_event.clear()
            self.btn_pausar.configure(text="⏸  Pausar")
            self._log("▶️ Continuando...", "green")
        else:
            self.pause_event.set()
            self.btn_pausar.configure(text="▶  Continuar")
            self._log("⏸️ Pausado.")

    def _finalizar(self):
        self.stop_event.set()
        self.btn_pausar.configure(state="disabled")
        self.btn_finalizar.configure(state="disabled")
        self._log("🛑 Finalizando...", "error")

    def _estado_botones(self, descargando):
        self.btn_descargar.configure(state="disabled" if descargando else "normal",
                                     text="Trabajando…" if descargando else "Descargar  →")
        self.btn_pausar.configure(state="normal" if descargando else "disabled", text="⏸  Pausar")
        self.btn_finalizar.configure(state="normal" if descargando else "disabled")
        self.btn_excel.configure(state="disabled" if descargando else "normal")
        self.btn_elegir.configure(state="disabled" if descargando else "normal")
        self.btn_completar.configure(state="disabled" if descargando else "normal")
        if descargando:
            for b in (self.btn_reintentar, self.btn_abrir, self.btn_carpeta):
                b.configure(state="disabled")

    def _al_cerrar(self):
        if self.hilo and self.hilo.is_alive():
            if not messagebox.askyesno("Salir", "Hay una descarga en curso. ¿Cerrar de todas formas?"):
                return
            self.stop_event.set()
        self._guardar_config()
        self.destroy()

    # --- comunicación con los hilos (solo el hilo principal toca la ventana) --
    def _procesar_cola(self):
        try:
            while True:
                tipo, *datos = self.cola.get_nowait()
                if tipo == "log":
                    self._log(*datos)
                elif tipo == "total":
                    i, total = datos
                    self.barra_total.set(i / max(1, total))
                    self.lbl_total.configure(text=f"{i} / {total}")
                    self.barra_archivo.set(0)
                elif tipo == "archivo":
                    pct, texto = datos
                    if pct is not None:
                        self.barra_archivo.set(pct / 100)
                    self.lbl_archivo.configure(text=texto)
                elif tipo == "ep_inicio":
                    audio_id, numero, titulo, estado, detalle, portada = datos
                    self.ahora_titulo.configure(text=titulo if len(titulo) <= 80 else titulo[:77] + "…")
                    self.ahora_img.configure(image=self.img.miniatura(portada, 64))
                    self._fila_episodio(audio_id, numero, titulo, "descargando", "", portada)
                elif tipo == "ep_fin":
                    audio_id, numero, titulo, estado, detalle, portada = datos
                    self._fila_episodio(audio_id, numero, titulo, estado, detalle, portada)
                    self._contar(estado, detalle)
                elif tipo == "canal":
                    nombre, portada = datos
                    if self.ultimo and nombre:
                        self.ultimo["canal"] = nombre
                        self.biblioteca.setdefault(str(self.ultimo["destino"]),
                                                   {"url": self.ultimo["url"], "tipo": self.ultimo["tipo"]})["nombre"] = nombre
                        self._guardar_config()
                elif tipo == "vista_previa":
                    self._pintar_vista_previa(*datos)
                elif tipo == "nombres":
                    clave, hallados = datos
                    self.nombres_url.update({u: n for u, n in hallados.items() if n})
                    if clave == self._vista_previa_url and hallados:
                        nombres = [n for n in hallados.values() if n]
                        self.prev_detalle.configure(text=self._resumen_cola + "\n" + " · ".join(nombres[:4])
                                                    + ("…" if len(nombres) > 4 else ""))
                elif tipo == "sel_progreso":
                    if getattr(self, "dlg_listando", None) is not None and self.dlg_listando.winfo_exists():
                        self.lbl_listando.configure(text=datos[0].strip()[:70])
                elif tipo == "sel_fin":
                    self._fin_listado(*datos)
                elif tipo == "login_aviso":
                    if self.dlg_login is not None and self.dlg_login.winfo_exists():
                        self.lbl_login.configure(text=datos[0])
                elif tipo == "sesion":
                    self._fin_login(*datos)
                elif tipo == "sesion_caducada":
                    self._aviso_caducidad()
                elif tipo == "comprobacion":
                    self._resultado_comprobacion(*datos)
                elif tipo == "excel":
                    self._fin_excel(*datos)
                elif tipo == "fin":
                    self._terminar(*datos)
        except queue.Empty:
            pass
        self.after(100, self._procesar_cola)

    def _contar(self, estado, detalle):
        base = {"ok": 0, "omitidos": 0, "errores": 0, "sin_acceso": 0, "filtrados": 0}
        for _, stats, _, _ in self.hechos_cola:
            for k in base:
                base[k] += stats.get(k, 0)
        if self.descargador and (self.hilo and self.hilo.is_alive()):
            for k in base:
                base[k] += self.descargador.stats.get(k, 0)
        completar = bool(self.ultimo and self.ultimo.get("completar"))
        partes = [f"✓ {base['ok']} {'completados' if completar else 'nuevos'}"]
        if base["omitidos"]:
            partes.append(f"{base['omitidos']} ya estaban")
        if base["sin_acceso"]:
            partes.append(f"🔒 {base['sin_acceso']} mecenas")
        if base["errores"]:
            partes.append(f"✕ {base['errores']} errores")
        self.lbl_stats.configure(text="   ".join(partes))

    def _terminar(self, stats, destino, cancelado, error):
        d = self.descargador
        if d and self.ultimo:
            self.ultimo["canal"] = d.nombre_canal
            self.ultimo["lista"] = d.indice.ruta if d.indice else None
            if d.nombre_canal and not self.ultimo.get("completar"):
                entrada = self.biblioteca.setdefault(str(self.ultimo["destino"]),
                                                     {"url": self.ultimo["url"], "tipo": self.ultimo["tipo"]})
                entrada["nombre"] = d.nombre_canal
                self._guardar_config()
            if d.fallidos:
                trabajo = {k: v for k, v in self.ultimo.items() if k not in ("canal", "lista")}
                trabajo["nombre"] = d.nombre_canal or trabajo["nombre"]
                self.fallidos.append((trabajo, list(d.fallidos)))
        self.hechos_cola.append((self.ultimo, dict(stats), cancelado, error))
        if error:
            self._log(f"❌ {error}", "error")
        if self.cola_trabajos and not cancelado:
            self._log(f"\n⏭️ Siguiente descarga de la cola ({len(self.cola_trabajos)} pendientes)…")
            self.after(1200, self._siguiente_trabajo)
            return
        if cancelado and self.cola_trabajos:
            self._log(f"🛑 Se cancelan también las {len(self.cola_trabajos)} descargas pendientes de la cola.", "error")
            self.cola_trabajos = []
        self._fin_de_cola()

    def _fin_completar(self):
        trabajo, stats, cancelado, error = self.hechos_cola[-1]
        resumen = (f"Completados: {stats['ok']}   Ya estaban completos: {stats['omitidos']}   "
                   f"Sin datos nuevos: {stats.get('incompletos', 0)}   Errores: {stats['errores']}")
        self._contar(None, None)
        apagando = self._al_acabar(cancelado)
        if error:
            self.ahora_titulo.configure(text="Terminado con errores")
            self._log(f"{resumen}", "error")
            if not apagando:
                messagebox.showerror(NOMBRE_APP, f"{resumen}\n\n{error}")
            return
        self.ahora_titulo.configure(text="Detenido" if cancelado else "¡Listo!")
        self._log(f"\n{'🛑 Detenido por el usuario.' if cancelado else '✔️ Datos completados.'}\n{resumen}",
                  "error" if cancelado else "green")
        if not cancelado:
            self.barra_total.set(1)
            if not self.filas:
                self.lista_vacia.configure(text="No faltaba ningún dato.")
            if not apagando:
                messagebox.showinfo(NOMBRE_APP, resumen)

    def _fin_de_cola(self):
        self._estado_botones(descargando=False)
        n = sum(len(f) for _, f in self.fallidos)
        self.btn_reintentar.configure(text=f"↻  Reintentar fallidos ({n})" if n else "↻  Reintentar fallidos",
                                      state="normal" if n else "disabled")
        self.btn_abrir.configure(state="normal" if self.ultimo and self.ultimo.get("lista") else "disabled")
        self.btn_carpeta.configure(state="normal")
        self.barra_archivo.set(0)
        self.lbl_archivo.configure(text="")
        if self.hechos_cola and self.hechos_cola[-1][0].get("completar"):
            self._fin_completar()
            return
        total = {"ok": 0, "omitidos": 0, "sin_acceso": 0, "errores": 0, "filtrados": 0}
        cancelado, errores = False, []
        for trabajo, stats, canc, err in self.hechos_cola:
            for k in total:
                total[k] += stats.get(k, 0)
            cancelado = cancelado or canc
            if err:
                errores.append(f"• {trabajo.get('nombre') or trabajo.get('url') or 'Episodios sueltos'}: {err}")
        self._contar(None, None)
        resumen = (f"Descargados: {total['ok']}   Ya estaban: {total['omitidos']}   "
                   f"Mecenas sin acceso: {total['sin_acceso']}   Errores: {total['errores']}")
        if total["filtrados"]:
            resumen += f"   Fuera de lo pedido: {total['filtrados']}"
        if len(self.hechos_cola) > 1:
            resumen = f"{len(self.hechos_cola)} descargas de la cola.\n" + resumen
        apagando = self._al_acabar(cancelado)
        if errores:
            self.ahora_titulo.configure(text="Terminado con errores")
            self._log(resumen + "\n" + "\n".join(errores), "error")
            if not apagando:
                messagebox.showerror(NOMBRE_APP, resumen + "\n\n" + "\n".join(errores))
        elif cancelado:
            self.ahora_titulo.configure(text="Descarga detenida")
            self._log(f"🛑 Descarga detenida por el usuario.\n{resumen}", "error")
        else:
            self.ahora_titulo.configure(text="¡Listo!")
            self.barra_total.set(1)
            self._log(f"\n✔️ Descarga completada.\n{resumen}", "green")
            if not self.filas:
                self.lista_vacia.configure(text="No había episodios nuevos: todo estaba al día.")
            if not apagando:
                messagebox.showinfo(NOMBRE_APP, resumen)

def main():
    if ctk is None:
        import tkinter.messagebox as mb
        raiz = tk.Tk()
        raiz.withdraw()
        mb.showerror("PodArca", "Falta CustomTkinter.\n\nInstálalo con:\n    pip install customtkinter")
        return
    App().mainloop()


if __name__ == "__main__":
    main()
