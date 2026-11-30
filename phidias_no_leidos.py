# -*- coding: utf-8 -*-
"""
Cuenta los mensajes NO LEIDOS (Tipo de mensaje = "Mensaje")
de cada colaborador de un Excel, en Phidias (lcb.phidias.co).

Optimizaciones de velocidad:
  - Modo oculto (headless) por defecto (usa --ver para mostrar el navegador).
  - Varias pestanas en paralelo compartiendo la misma sesion (--hilos 5 por defecto).
  - Salto directo a /communications?person=...&_ach=... (evita cargar el perfil y clic en Mensajeria).
  - Bloqueo de imagenes, fuentes y chat externo.
  - Solo aplica el filtro Ver = No leidos cuando se usa --contar.

Uso:
    python phidias_no_leidos.py lista.xlsx             -> todos (rapido, 5 hilos, oculto)
    python phidias_no_leidos.py lista.xlsx --hilos 8   -> 8 pestanas en paralelo
    python phidias_no_leidos.py lista.xlsx --ver       -> muestra el navegador
    python phidias_no_leidos.py lista.xlsx --prueba 3  -> solo los 3 primeros
    python phidias_no_leidos.py lista.xlsx --contar    -> ademas cuenta la lista pagina por pagina

Credenciales: variables de entorno PHIDIAS_USER / PHIDIAS_PASS, o se piden al iniciar.
"""
import argparse
import asyncio
import csv
import datetime as dt
import getpass
from html.parser import HTMLParser
import os
import re
import sys
import time
from typing import Any
import unicodedata
from urllib.parse import urlsplit
import xml.etree.ElementTree as ET
from pathlib import Path

import openpyxl  # type: ignore
from openpyxl.styles import Font, PatternFill  # type: ignore
from playwright.async_api import TimeoutError as PWTimeout
from playwright.async_api import async_playwright

BASE = "https://lcb.phidias.co"
CARPETA_DIAG = Path("diagnostico")
VACIAS = {"de", "del", "la", "las", "los", "y"}
HOSTS_BLOQUEADOS = (
    "zdassets.com",
    "zendesk.com",
    "googletagmanager.com",
    "google-analytics.com",
    "fonts.googleapis.com",
    "fonts.gstatic.com",
    "amazonaws.com",
    "intercom.io",
    "crisp.chat",
)


# ------------------------------------------------------------------ utilidades
def normalizar(texto):
    texto = (texto or "").replace("\xa0", " ")
    texto = unicodedata.normalize("NFKD", texto)
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    texto = re.sub(r"[^a-zA-Z ]", " ", texto).lower()
    return re.sub(r"\s+", " ", texto).strip()


def tokens(texto):
    return [t for t in normalizar(texto).split() if len(t) > 1 and t not in VACIAS]


def limpiar(nombre):
    return re.sub(r"\s+", " ", str(nombre).replace("\xa0", " ")).replace(" ,", ",").strip()


async def guardar_diag(page, etiqueta):
    CARPETA_DIAG.mkdir(exist_ok=True)
    seguro = re.sub(r"[^a-z0-9]+", "_", normalizar(etiqueta))[:60]
    try:
        await page.screenshot(path=str(CARPETA_DIAG / f"{seguro}.png"))
        (CARPETA_DIAG / f"{seguro}.html").write_text(await page.content(), encoding="utf-8")
    except Exception:
        pass


def paso(texto):
    print(f"   {dt.datetime.now():%H:%M:%S}  {texto}", flush=True)


async def _bloquear_recursos(route):
    req = route.request
    if req.resource_type in ("image", "media", "font"):
        await route.abort()
        return
    host = (urlsplit(req.url).hostname or "").lower()
    if any(host == h or host.endswith("." + h) for h in HOSTS_BLOQUEADOS):
        await route.abort()
        return
    await route.continue_()


async def esperar_carga(page, timeout=15000):
    """Espera a que desaparezca el indicador 'Cargando...' de Phidias sin pausas muertas."""
    cargando = page.locator(".UiLoading--loading")
    try:
        await cargando.wait_for(state="hidden", timeout=timeout)
    except PWTimeout:
        pass
    await page.wait_for_timeout(60)
    if await cargando.is_visible():
        try:
            await cargando.wait_for(state="hidden", timeout=timeout)
        except PWTimeout:
            pass


# JS: entre los resultados de Buscar, elige el que mejor coincide con el nombre
JS_ELEGIR_RESULTADO = r"""
(objetivo) => {
  const norm = s => (s||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase()
                     .replace(/[^a-z ]/g,' ').replace(/\s+/g,' ').trim();
  const items = [...document.querySelectorAll('#phidias_search .phidias_result_div')];
  let mejor = null, puntos = 0;
  for (const it of items) {
    const a = it.querySelector('a');
    if (!a) continue;
    const palabras = new Set(norm(it.innerText).split(' '));
    const p = objetivo.filter(w => palabras.has(w)).length;
    if (p > puntos) { puntos = p; mejor = {href: a.href, texto: it.innerText.trim().split('\n')[0]}; }
  }
  const vacio = /no hay resultados/i.test(document.querySelector('#phidias_search .InterfaceSearch__results')?.innerText || '');
  return {puntos, total: items.length, vacio, ...(mejor || {})};
}
"""


# ------------------------------------------------------------------ pasos
def boton_buscar(page):
    return page.locator(".phidias_search_button").first


async def iniciar_sesion(page, usuario, clave):
    paso("Abriendo Phidias...")
    await page.goto(BASE, wait_until="domcontentloaded")
    try:
        await page.locator(".phidias_search_button, input[type=password], input[type=text], input[type=email]").first.wait_for(timeout=15000)
    except PWTimeout:
        pass
    if await boton_buscar(page).is_visible():
        paso("Ya habia sesion iniciada")
        return
    campo_usuario = page.locator("input[type=text]:visible, input[type=email]:visible, input:not([type]):visible").first
    campo_clave = page.locator("input[type=password]:visible").first
    if await campo_clave.count() == 0 and await campo_usuario.count() > 0:
        await campo_usuario.fill(usuario)
        await campo_usuario.press("Enter")
        await page.locator("input[type=password]:visible").first.wait_for(timeout=10000)
        campo_clave = page.locator("input[type=password]:visible").first
    else:
        await campo_usuario.fill(usuario)
    paso("Iniciando sesion...")
    await campo_clave.fill(clave)
    await campo_clave.press("Enter")
    try:
        await boton_buscar(page).wait_for(timeout=8000)
        paso("Sesion iniciada")
        return
    except PWTimeout:
        pass
    if await page.locator("input[type=password]:visible").count() > 0:
        boton = page.locator("button[type=submit]:visible, input[type=submit]:visible, button:has-text('Ingresar'), button:has-text('Entrar')").first
        if await boton.count() > 0:
            await boton.click()
    try:
        await boton_buscar(page).wait_for(timeout=15000)
    except PWTimeout:
        if await page.locator("input[type=password]:visible").count() > 0:
            await guardar_diag(page, "login_fallido")
            sys.exit("No se pudo iniciar sesion. Revisa usuario y contrasena (captura en 'diagnostico').")
        await guardar_diag(page, "despues_del_login")
        sys.exit("Entro, pero no aparece el boton 'Buscar'. Envia la captura de la carpeta 'diagnostico'.")
    paso("Sesion iniciada")


async def abrir_buscador(page):
    caja = page.locator("#phidias_search input[type=search]")
    if not await caja.is_visible():
        await boton_buscar(page).click()
    await caja.wait_for(state="visible", timeout=8000)
    return caja


async def poner_colaboradores(page):
    seleccionada = page.locator("#phidias_search .UiTab--selected .UiItem[value=employees]")
    if await seleccionada.count() > 0:
        return
    pestana = page.locator("#phidias_search .UiItem[value=employees]")
    for _ in range(3):
        await pestana.click()
        try:
            await seleccionada.wait_for(state="attached", timeout=1000)
            return
        except PWTimeout:
            pass
    raise RuntimeError("No se pudo seleccionar la pestana Colaboradores")


async def esperar_resultados(page, objetivo, minimo, timeout_s=4.5):
    r = {}
    t0 = time.monotonic()
    while time.monotonic() - t0 < timeout_s:
        await page.wait_for_timeout(80)
        r = await page.evaluate(JS_ELEGIR_RESULTADO, objetivo)
        if r.get("puntos", 0) >= minimo:
            return r
        # Phidias tiene debounce de ~0.6 s; si ya salio 'No hay resultados' no esperar de mas
        if r.get("vacio") and (time.monotonic() - t0) >= 1.2:
            return r
    return r


async def buscar_colaborador(page, nombre):
    objetivo = tokens(nombre)
    minimo = max(2, len(objetivo) - 1) if len(objetivo) > 2 else len(objetivo)
    caja = await abrir_buscador(page)
    await poner_colaboradores(page)
    await caja.fill(nombre)
    r = await esperar_resultados(page, objetivo, minimo)
    if r.get("puntos", 0) < minimo:
        partes = [x.strip() for x in nombre.split(",")]
        if len(partes) == 2 and partes[0] and partes[1]:
            corto = f"{partes[1].split()[0]} {partes[0].split()[0]}"
        else:
            corto = " ".join(nombre.split()[:2])
        if normalizar(corto) != normalizar(nombre):
            await caja.fill(corto)
            r = await esperar_resultados(page, objetivo, minimo)
    if r.get("puntos", 0) < minimo:
        await guardar_diag(page, f"sin_resultado_{nombre}")
        raise RuntimeError("No aparece en Buscar > Colaboradores")
    return r["texto"], r["href"]


async def abrir_mensajeria_directo(page, href):
    """Salta directo a /communications?person=...&_ach=...; si no aplica, usa el menu Mensajeria."""
    u = urlsplit(href)
    if "person=" in u.query:
        url_msg = f"{u.scheme}://{u.netloc}/communications?{u.query}"
        await page.goto(url_msg, wait_until="domcontentloaded")
        try:
            await page.locator(".CommunicationFeedTypeFilter").first.wait_for(state="visible", timeout=12000)
            await esperar_carga(page)
            return
        except PWTimeout:
            pass

    # Fallback: abrir perfil y hacer clic en Mensajeria
    await page.goto(href, wait_until="domcontentloaded")
    item = page.get_by_text("Mensajería", exact=True).locator("visible=true").first
    await item.click(timeout=10000)
    await page.locator(".CommunicationFeedTypeFilter").first.wait_for(state="visible", timeout=15000)
    await esperar_carga(page)
                                                       

async def elegir_desplegable(page, contenedor, etiqueta, texto_objetivo, esperar_post=True):
    """Abre el UiDropdown dentro de `contenedor` y hace clic en la opcion exacta `texto_objetivo`.
    Devuelve el texto completo de la opcion elegida (incluye la insignia numerica si la hay)."""
    objetivo = normalizar(texto_objetivo)
    box = page.locator(contenedor).first
    await box.wait_for(state="visible", timeout=10000)
    trigger = box.locator(".UiDropdown__trigger button").first
    items = box.locator(".UiDropdown__container .selection_dropdown .UiItem")

    for intento in range(2):
        await esperar_carga(page)
        if await box.locator(".UiDropdown--open").count() == 0:
            await trigger.click(timeout=8000)
        try:
            await items.first.wait_for(state="visible", timeout=8000)
            break
        except PWTimeout:
            if intento == 0:
                await page.keyboard.press("Escape")
                await page.wait_for_timeout(200)
            else:
                raise RuntimeError(f"Se abrio '{etiqueta}' pero la lista de opciones siguio vacia")

    disponibles = []
    for it in await items.all():
        texto_bruto = re.sub(r"\s+", " ", await it.inner_text()).strip()
        etiqueta_item = it.locator(".UiItem__text").first
        texto_label = await etiqueta_item.inner_text() if await etiqueta_item.count() > 0 else texto_bruto
        disponibles.append(texto_bruto)
        if normalizar(texto_label) == objetivo or normalizar(texto_bruto) == objetivo:
            await it.click(timeout=8000)
            if esperar_post:
                await esperar_carga(page)
            else:
                try:
                    await page.wait_for_function(
                        "([sel, txt]) => (document.querySelector(sel)?.innerText || '').toLowerCase().includes(txt)",
                        arg=[f"{contenedor} .UiDropdown__trigger button", objetivo],
                        timeout=3000,
                    )
                except PWTimeout:
                    pass
            return texto_bruto

    raise RuntimeError(f"No aparece '{texto_objetivo}' en '{etiqueta}' (visibles: {', '.join(disponibles)})")


async def leer_no_leidos(page, contar_lista):
    texto_op = await elegir_desplegable(
        page,
        ".CommunicationFeedTypeFilter",
        "Tipo de mensaje",
        "Mensaje",
        esperar_post=contar_lista,
    )
    if contar_lista:
        await elegir_desplegable(page, ".CommunicationFeed__options--see", "Ver", "No leídos", esperar_post=True)

    texto_boton = re.sub(
        r"\s+",
        " ",
        await page.locator(".CommunicationFeedTypeFilter .UiDropdown__trigger button").first.inner_text(),
    ).strip()
    m = re.search(r"\d+\+?", texto_boton) or re.search(r"\d+\+?", texto_op)
    if not m:
        insignia = 0
    elif m.group().endswith("+"):
        insignia = m.group()
    else:
        insignia = int(m.group())

    contados = None
    if contar_lista:
        hilos = set()
        for _ in range(60):
            antes = len(hilos)
            for a in await page.locator("a[href*='thread=']").all():
                t = re.search(r"thread=([^&]+)", (await a.get_attribute("href")) or "")
                if t:
                    hilos.add(t.group(1))
            sig = page.locator(".CommunicationFeed__options--paginator").locator("button, a").last
            if (
                await sig.count() == 0
                or len(hilos) == antes
                or "disabled" in (((await sig.get_attribute("class")) or "") + str(await sig.get_attribute("disabled")))
            ):
                break
            await sig.click()
            await esperar_carga(page)
        contados = len(hilos)
    return insignia, contados


async def cerrar_pestanas(page):
    """Cierra las pestanas amarillas de personas abiertas (menu 'Cerrar todos')."""
    try:
        await page.locator(".InterfaceTabs__button").first.click(timeout=2000)
        await page.locator(".close_all_tabs").first.click(timeout=2000)
        await page.wait_for_timeout(200)
    except Exception:
        try:
            await page.keyboard.press("Escape")
        except Exception:
            pass


# ------------------------------------------------------------------ excel
class _TablaHTML(HTMLParser):
    def __init__(self):
        super().__init__()
        self.filas = []
        self._fila = None
        self._celda = None

    def handle_starttag(self, tag, attrs):
        t = tag.lower()
        if t == "tr":
            self._fila = []
        elif t in ("td", "th") and self._fila is not None:
            self._celda = []

    def handle_data(self, data):
        if self._celda is not None:
            self._celda.append(data)

    def handle_endtag(self, tag):
        t = tag.lower()
        if t in ("td", "th") and self._celda is not None and self._fila is not None:
            self._fila.append("".join(self._celda).strip())
            self._celda = None
        elif t == "tr" and self._fila is not None:
            if any(c.strip() for c in self._fila):
                self.filas.append(self._fila)
            self._fila = None


def _decodificar(raw):
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("latin-1", errors="replace")


def _leer_filas_archivo(ruta):
    """Lee filas de .xlsx, .xls binario (xlrd), .xls en HTML/XML (exportaciones web) o .csv."""
    p = Path(ruta)
    raw = p.read_bytes()
    cab_bytes = raw[:2048].lstrip()
    cab_low = cab_bytes.lower()

    if raw.startswith(b"PK\x03\x04"):
        with p.open("rb") as fh:
            ws = openpyxl.load_workbook(fh, data_only=True).worksheets[0]
            return [list(f) for f in ws.iter_rows(values_only=True)]

    if raw.startswith(b"\xd0\xcf\x11\xe0"):
        try:
            import xlrd  # type: ignore
        except ImportError:
            sys.exit("El archivo es un .xls antiguo y falta 'xlrd'. Ejecuta de nuevo ejecutar.bat o instala xlrd.")
        wb = xlrd.open_workbook(str(p))
        sh = wb.sheet_by_index(0)
        return [sh.row_values(r) for r in range(sh.nrows)]

    if b"<table" in cab_low or b"<html" in cab_low or b"<!doctype html" in cab_low or b"<tr" in cab_low:
        parser = _TablaHTML()
        parser.feed(_decodificar(raw))
        if parser.filas:
            return parser.filas

    if cab_low.startswith(b"<?xml") or b"<workbook" in cab_low:
        root = ET.fromstring(_decodificar(raw))
        filas = []
        for row in root.iter():
            if row.tag.endswith("}Row") or row.tag == "Row":
                celdas = []
                for cell in row:
                    if cell.tag.endswith("}Cell") or cell.tag == "Cell":
                        texto = "".join(cell.itertext()).strip()
                        celdas.append(texto)
                if any(celdas):
                    filas.append(celdas)
        if filas:
            return filas

    texto = _decodificar(raw)
    try:
        dialecto = csv.Sniffer().sniff(texto[:4096], delimiters=",;\t")
        return list(csv.reader(texto.splitlines(), dialecto))
    except csv.Error:
        return list(csv.reader(texto.splitlines()))


def leer_lista(ruta):
    filas = [f for f in _leer_filas_archivo(ruta) if any(c is not None and str(c).strip() for c in f)]
    if not filas:
        return [], 0

    claves_cab = ("colaborador", "nombre completo", "nombre", "docente", "empleado", "persona")
    fila_cab, col = 0, 0
    encontrado_cab = False
    for idx, f in enumerate(filas[:5]):
        cab = [normalizar(str(c or "")) for c in f]
        for clave in claves_cab:
            for c_idx, val in enumerate(cab):
                if val == clave or (clave in ("colaborador", "nombre") and clave in val):
                    fila_cab, col, encontrado_cab = idx, c_idx, True
                    break
            if encontrado_cab:
                break
        if encontrado_cab:
            break

    inicio = fila_cab + 1
    nombres = [
        limpiar(f[col])
        for f in filas[inicio:]
        if len(f) > col and f[col] is not None and str(f[col]).strip()
    ]
    vistos, unicos = set(), []
    for n in nombres:
        clave = frozenset(tokens(n))
        if clave not in vistos:
            vistos.add(clave)
            unicos.append(n)
    return unicos, len(nombres) - len(unicos)


def guardar_resultado(filas, ruta, con_conteo):
    wb = openpyxl.Workbook()
    ws = wb.worksheets[0]
    ws.title = "No leidos"
    cab = ["Colaborador (Excel)", "Nombre en Phidias", "No leídos (Mensaje)"]
    if con_conteo:
        cab.append("Contados en la lista")
    cab += ["Estado", "Consultado"]
    ws.append(cab)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2E7D32")
    for f in filas:
        if not con_conteo:
            f = f[:3] + f[4:]
        ws.append(f)
        if not str(f[-2]).startswith("OK"):
            for c in ws[ws.max_row]:
                c.fill = PatternFill("solid", fgColor="FFF3CD")
    for i, ancho in enumerate([38, 38, 18] + ([18] if con_conteo else []) + [45, 17]):
        ws.column_dimensions[chr(65 + i)].width = ancho
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(ruta)


# ------------------------------------------------------------------ principal
async def _procesar_colaborador(page, nombre, contar):
    encontrado, href = await buscar_colaborador(page, nombre)
    await abrir_mensajeria_directo(page, href)
    insignia, contados = await leer_no_leidos(page, contar)
    estado = "OK"
    if isinstance(insignia, str) and contados is None:
        estado = "OK - insignia con '+', usa --contar para exacto"
    elif contados is not None and str(contados) != str(insignia):
        estado = "OK - el número rojo y la lista no coinciden, revisar"
    return encontrado, insignia, contados, estado


async def ejecutar_async(a, nombres, usuario, clave):
    total = len(nombres)
    n_hilos = max(1, min(a.hilos, total)) if total else 1
    filas: list[list[Any]] = [[] for _ in range(total)]
    progreso = {"hechos": 0}
    cola = asyncio.Queue()
    for idx, nombre in enumerate(nombres):
        cola.put_nowait((idx, nombre))

    async with async_playwright() as p:
        nav = await p.chromium.launch(headless=not a.ver)
        ctx = await nav.new_context(viewport={"width": 1440, "height": 900})
        await ctx.route("**/*", _bloquear_recursos)

        page0 = await ctx.new_page()
        page0.set_default_timeout(10000)
        await iniciar_sesion(page0, usuario, clave)

        paginas = [page0]
        if n_hilos > 1:
            paso(f"Abriendo {n_hilos} pestanas en paralelo...")
            extras = [await ctx.new_page() for _ in range(n_hilos - 1)]
            for pg in extras:
                pg.set_default_timeout(10000)
            await asyncio.gather(*(pg.goto(BASE, wait_until="domcontentloaded") for pg in extras))
            await asyncio.gather(*(boton_buscar(pg).wait_for(timeout=15000) for pg in extras))
            paginas.extend(extras)

        async def worker(pg):
            while True:
                try:
                    idx, nombre = cola.get_nowait()
                except asyncio.QueueEmpty:
                    return
                hora = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
                encontrado = ""
                try:
                    encontrado, insignia, contados, estado = await _procesar_colaborador(pg, nombre, a.contar)
                    filas[idx] = [nombre, encontrado, insignia, contados, estado, hora]
                    progreso["hechos"] += 1
                    print(f"[{progreso['hechos']}/{total}] {nombre} => {insignia}", flush=True)
                except Exception as e:
                    await guardar_diag(pg, f"error_{nombre}")
                    err = str(e).splitlines()[0]
                    filas[idx] = [nombre, encontrado, None, None, "ERROR: " + err[:110], hora]
                    progreso["hechos"] += 1
                    print(f"[{progreso['hechos']}/{total}] {nombre} => ERROR: {err}", flush=True)
                    try:
                        await pg.keyboard.press("Escape")
                        if not await boton_buscar(pg).is_visible():
                            await pg.goto(BASE, wait_until="domcontentloaded")
                    except Exception:
                        pass
                finally:
                    cola.task_done()

        await asyncio.gather(*(worker(pg) for pg in paginas))
        await cerrar_pestanas(page0)
        await nav.close()

    return filas


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("excel")
    ap.add_argument("--prueba", type=int, default=0)
    ap.add_argument("--hilos", type=int, default=5, help="Pestanas en paralelo (default: 5)")
    ap.add_argument("--ver", action="store_true", help="Mostrar el navegador (por defecto va oculto)")
    ap.add_argument("--oculto", action="store_true", help=argparse.SUPPRESS)
    ap.add_argument("--contar", action="store_true")
    a = ap.parse_args()

    nombres, dup = leer_lista(a.excel)
    if a.prueba:
        nombres = nombres[: a.prueba]
    print(f"{len(nombres)} colaboradores a consultar ({dup} repetidos omitidos) | hilos={min(a.hilos, max(1, len(nombres)))}")

    usuario = os.environ.get("PHIDIAS_USER") or input("Usuario Phidias: ").strip()
    clave = os.environ.get("PHIDIAS_PASS") or getpass.getpass("Contraseña Phidias (no se ve al escribir): ")

    inicio = time.monotonic()
    filas = asyncio.run(ejecutar_async(a, nombres, usuario, clave))

    salida = Path(a.excel).with_name(f"no_leidos_{dt.datetime.now():%Y-%m-%d_%H%M}.xlsx")
    guardar_resultado(filas, salida, a.contar)
    seg = int(time.monotonic() - inicio)
    print(f"\nListo en {seg // 60} min {seg % 60} s. Resultado: {salida}")
    if CARPETA_DIAG.exists():
        print("Hubo casos con problemas: revisa las capturas en la carpeta 'diagnostico'.")


if __name__ == "__main__":
    main()
