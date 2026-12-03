"""Imagen de cada SKU: primero el feed de la web (se actualiza a diario), después listado_productos.

El feed (FEED_URL) trae la foto actual de cada producto publicado en la web (~17.500). listado_productos
cubre muchos más SKU (también los que ya no están en la web) pero puede tener rutas viejas: en ese caso
la web devuelve la imagen genérica «Estamos preparando la imagen de tu producto».

Regla para cada SKU (elegir):
  1. La primera opción (feed, luego listado) cuya imagen YA está en la caché de la laptop y no es la
     genérica: así un cambio de link nunca deja sin foto a un producto que ya la tenía.
  2. Si ninguna está en caché: el link del feed (es el vigente); si no hay, el de listado_productos.
Las que no están en caché quedan en la lista imagenes_necesarias.txt que baja herramientas/actualizar_imagenes.bat.

Este archivo es igual en los repos de OBSOLETOS y de LENTO MOVIMIENTO: si se cambia en uno, copiarlo al otro.
"""
import csv
import hashlib
import io
import os
import urllib.parse

import requests

FEED_URL = "https://www.lacuracao.pe/media/feed/google_curacao.txt"
# Si la web corta la descarga a GitHub, se pide el feed por la nube de MKT SISTEMA (solo baja de la web).
PROXY_NUBE = "https://mkt-sistemas.analytics-data-jg-2025.workers.dev/proxy"
# Link sin archivo: la web responde con la imagen genérica
SIN_FOTO = {"https://lacuracao.pe/media/catalog/product", "https://www.lacuracao.pe/media/catalog/product"}
# md5 del JPEG de la imagen genérica tal como lo guarda actualizar_imagenes.ps1 (520 px)
GENERICAS = {"12435733ed380a6d5546552e6544f1a3"}


def norm_sku(s):
    return str(s).strip().upper().replace("-EX", "")


def es_sin_foto(url):
    u = str(url or "").strip()
    return not u.lower().startswith("http") or u.rstrip("/") in SIN_FOTO


def leer_feed(texto):
    """Texto del feed (separado por tabulaciones, con cabecera) -> {sku normalizado: link de imagen}."""
    filas = csv.reader(io.StringIO(texto), delimiter="\t", quoting=csv.QUOTE_NONE)
    cab = None
    out = {}
    for f in filas:
        if not f or f[0].startswith("#"):
            continue
        if cab is None:
            cab = [c.strip().lower() for c in f]
            if "id" not in cab or "image_link" not in cab:
                raise ValueError("el feed no tiene las columnas id e image_link")
            i_id, i_img = cab.index("id"), cab.index("image_link")
            continue
        if len(f) <= max(i_id, i_img):
            continue
        sku, img = norm_sku(f[i_id]), f[i_img].strip()
        if sku and not es_sin_foto(img) and sku not in out:
            out[sku] = img
    return out


def bajar_feed(timeout=90):
    """-> (dict sku->imagen, de dónde salió, error). Nunca lanza: sin feed se sigue con listado_productos."""
    errores = []
    intentos = [("web", FEED_URL), ("nube", f"{PROXY_NUBE}?url={urllib.parse.quote(FEED_URL, safe='')}")]
    for origen, url in intentos:
        try:
            r = requests.get(url, headers={"User-Agent": "Mozilla/5.0"}, timeout=timeout)
            if r.status_code != 200:
                errores.append(f"{origen}: HTTP {r.status_code}")
                continue
            r.encoding = "utf-8"
            feed = leer_feed(r.text)
            if len(feed) < 1000:  # un feed recortado o una página de error no reemplaza a listado_productos
                errores.append(f"{origen}: solo {len(feed)} productos")
                continue
            return feed, origen, ""
        except Exception as e:
            errores.append(f"{origen}: {type(e).__name__}")
    return {}, "", "; ".join(errores)


def nombre_cache(url):
    return hashlib.md5(url.encode("utf-8")).hexdigest() + ".jpg"


class CacheLaptop:
    """Caché de imágenes de la laptop (carpeta con md5(url).jpg): dice si una URL ya tiene foto real."""

    def __init__(self, carpeta):
        self.carpeta = carpeta
        self.genericas = set(GENERICAS)
        self._memo = {}
        for u in SIN_FOTO:  # la genérica guardada en esta caché, por si cambia de tamaño o calidad
            h = self._md5(u)
            if h:
                self.genericas.add(h)

    def _md5(self, url):
        ruta = os.path.join(self.carpeta, nombre_cache(url))
        if not os.path.exists(ruta):
            return None
        with open(ruta, "rb") as f:
            return hashlib.md5(f.read()).hexdigest()

    def _estado(self, url):
        """None: no está en la caché · True: está, pero es la imagen genérica · False: está y es foto real."""
        if url not in self._memo:
            h = self._md5(url) if url else None
            self._memo[url] = None if h is None else h in self.genericas
        return self._memo[url]

    def real(self, url):
        return self._estado(url) is False

    def tiene_foto(self, url, disponible):
        """Para ordenar el catálogo: True si la imagen se va a dibujar (disponible) y no es la genérica."""
        return bool(disponible) and not es_sin_foto(url) and self._estado(url) is not True


def elegir(sku_norm, feed, listado, cache):
    """-> (link, fuente) con fuente 'feed', 'listado' o ''. Ver la regla arriba."""
    opciones = []
    for fuente, url in (("feed", feed.get(sku_norm, "")), ("listado", listado.get(sku_norm, ""))):
        url = str(url or "").strip()
        if url and url.lower() not in ("nan", "none") and url not in [u for _, u in opciones]:
            opciones.append((fuente, url))
    for fuente, url in opciones:
        if cache is not None and cache.real(url):
            return url, fuente
    for fuente, url in opciones:
        if not es_sin_foto(url):
            return url, fuente
    # Solo queda el link sin archivo de listado_productos: sale la imagen genérica, como antes
    return (opciones[0][1], opciones[0][0]) if opciones else ("", "")
