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
import io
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
from openpyxl.chart import BarChart, Reference  # type: ignore
from openpyxl.chart.label import DataLabelList  # type: ignore
from openpyxl.formatting.rule import DataBarRule  # type: ignore
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side  # type: ignore
from openpyxl.utils import get_column_letter  # type: ignore
from playwright.async_api import TimeoutError as PWTimeout
from playwright.async_api import async_playwright

BASE = "https://lcb.phidias.co"
CARPETA_DIAG = Path("diagnostico")
VACIAS = {"de", "del", "la", "las", "los", "y"}
UMBRAL_ALERTA_DEFAULT = 10
PALABRAS_CICLO = (
    "preescolar",
    "preschool",
    "primaria",
    "primary",
    "escuela media",
    "escuela alta",
    "middle school",
    "high school",
    "bachillerato",
    "secundaria",
    "administrativo",
    "administracion",
    "coordinacion",
    "direccion",
    "transicion",
    "jardin",
    "ciclo",
    "seccion",
)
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


def limpiar_para_busqueda(nombre):
    sin_par = re.sub(r"\([^)]*\)", " ", nombre)
    return limpiar(sin_par)


def inferir_ciclo_desde_cargo(subtexto):
    t = normalizar(subtexto)
    if not t:
        return "Sin ciclo"
    if any(k in t for k in ("preescolar", "preschool", "kinder", "early years")):
        return "PREESCOLAR"
    if any(k in t for k in ("lower primary", "primaria baja")):
        return "PRIMARIA BAJA"
    if any(k in t for k in ("upper primary", "primaria alta")):
        return "PRIMARIA ALTA"
    if any(k in t for k in ("middle", "escuela media")):
        return "ESCUELA MEDIA"
    if any(k in t for k in ("high school", "escuela alta", "bachillerato")):
        return "ESCUELA ALTA"
    return "Sin ciclo"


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
    if (p > puntos) {
      const lineas = it.innerText.trim().split('\n').map(x => x.trim()).filter(Boolean);
      puntos = p;
      mejor = {href: a.href, texto: lineas[0] || '', subtexto: lineas.slice(1).join(' ')};
    }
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
    consulta = limpiar_para_busqueda(nombre)
    objetivo = tokens(consulta)
    minimo = max(2, len(objetivo) - 1) if len(objetivo) > 2 else len(objetivo)
    caja = await abrir_buscador(page)
    await poner_colaboradores(page)
    await caja.fill(consulta)
    r = await esperar_resultados(page, objetivo, minimo)
    if r.get("puntos", 0) < minimo:
        partes = [x.strip() for x in consulta.split(",")]
        if len(partes) == 2 and partes[0] and partes[1]:
            corto = f"{partes[1].split()[0]} {partes[0].split()[0]}"
        else:
            corto = " ".join(consulta.split()[:2])
        if normalizar(corto) != normalizar(consulta):
            await caja.fill(corto)
            r = await esperar_resultados(page, objetivo, minimo)
    if r.get("puntos", 0) < minimo:
        await guardar_diag(page, f"sin_resultado_{nombre}")
        raise RuntimeError("No aparece en Buscar > Colaboradores")
    return r["texto"], r["href"], r.get("subtexto", "")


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
        return list(csv.reader(io.StringIO(texto), dialecto))
    except csv.Error:
        return list(csv.reader(io.StringIO(texto)))


def _es_fila_total(texto_norm):
    return texto_norm.startswith(("total", "gran total", "subtotal", "promedio", "resumen"))


def _es_encabezado_ciclo(texto_bruto, resto_vacio):
    if not resto_vacio:
        return False
    t_norm = normalizar(texto_bruto)
    if not t_norm or "," in texto_bruto or _es_fila_total(t_norm):
        return False
    if any(p in t_norm for p in PALABRAS_CICLO):
        return True
    palabras = t_norm.split()
    return texto_bruto.isupper() and 1 <= len(palabras) <= 2


def _extraer_historial(fila, excluir_cols):
    nums = []
    for idx, val in enumerate(fila):
        if idx in excluir_cols or val is None:
            continue
        if isinstance(val, bool):
            continue
        if isinstance(val, (int, float)):
            if val >= 0:
                nums.append(float(val))
            continue
        s = str(val).strip()
        if re.fullmatch(r"\d+(?:[.,]\d+)?", s):
            nums.append(float(s.replace(",", ".")))
    return nums


def leer_lista(ruta):
    """Devuelve (colaboradores, duplicados_omitidos), donde cada colaborador es un dict:
    {'nombre': str, 'ciclo': str, 'prom_hist': float | None}."""
    filas = [f for f in _leer_filas_archivo(ruta) if any(c is not None and str(c).strip() for c in f)]
    if not filas:
        return [], 0

    claves_cab = (
        "colaborador",
        "colaboradores",
        "docente",
        "docentes",
        "nombre completo",
        "nombre",
        "empleado",
        "persona",
    )
    claves_ciclo = ("ciclo", "seccion", "area", "nivel", "departamento", "grupo")

    fila_cab, col, col_ciclo = 0, 0, None
    encontrado_cab = False
    for idx, f in enumerate(filas[:6]):
        cab = [normalizar(str(c or "")) for c in f]
        for clave in claves_cab:
            for c_idx, val in enumerate(cab):
                if val == clave or (clave in ("colaborador", "docente", "nombre") and clave in val):
                    fila_cab, col, encontrado_cab = idx, c_idx, True
                    break
            if encontrado_cab:
                break
        if encontrado_cab:
            for c_idx, val in enumerate(cab):
                if c_idx != col and any(val == kc or kc in val for kc in claves_ciclo):
                    col_ciclo = c_idx
                    break
            break

    inicio = fila_cab + 1 if encontrado_cab else 1
    ciclo_actual: str = ""
    registros: list[dict[str, Any]] = []
    excluir_base = {col} | ({col_ciclo} if col_ciclo is not None else set())

    for f in filas[inicio:]:
        if len(f) <= col or f[col] is None or not str(f[col]).strip():
            continue
        bruto = limpiar(f[col])
        t_norm = normalizar(bruto)
        if not t_norm or _es_fila_total(t_norm):
            continue

        resto_vacio = all(
            (c is None or not str(c).strip())
            for i_c, c in enumerate(f)
            if i_c != col
        )
        if col_ciclo is None and _es_encabezado_ciclo(bruto, resto_vacio):
            ciclo_actual = bruto.upper()
            continue

        if col_ciclo is not None and len(f) > col_ciclo and f[col_ciclo] is not None:
            ciclo = limpiar(f[col_ciclo]).upper()
        else:
            ciclo = ciclo_actual

        hist = _extraer_historial(f, excluir_base)
        prom_hist = round(sum(hist[-4:]) / len(hist[-4:]), 2) if len(hist) >= 2 else None
        registros.append({"nombre": bruto, "ciclo": ciclo, "prom_hist": prom_hist})

    vistos, unicos = set(), []
    for reg in registros:
        clave = frozenset(tokens(limpiar_para_busqueda(reg["nombre"])))
        if clave and clave not in vistos:
            vistos.add(clave)
            unicos.append(reg)
    return unicos, len(registros) - len(unicos)


def _valor_numerico(val):
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return int(val)
    m = re.search(r"\d+", str(val))
    return int(m.group()) if m else None


def _diagnostico_ciclo(en_alerta, total_validos, promedio, umbral):
    if total_validos == 0:
        return "SIN DATOS", "FFF3CD", "664D03"
    pct_alerta = en_alerta / total_validos
    if en_alerta == 0 and promedio < (umbral / 2):
        return "● BIEN — Sin novedad (no requiere acción)", "D1E7DD", "0F5132"
    if pct_alerta >= 0.25 or promedio >= umbral or en_alerta >= 3:
        return "■ ALERTA — Tendencia alta a no leer", "F8D7DA", "842029"
    return "▲ PRECAUCIÓN — Tendencia a acumular", "FFF3CD", "664D03"


def _configurar_impresion(ws):
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def _aplicar_tarjeta_kpi(ws, col_ini, col_fin, fila_ini, titulo, formula_o_valor, subtitulo, acento, fondo, fmt=None):
    borde_suave = Side(style="thin", color="DCE1E7")
    borde_top = Side(style="medium", color=acento)
    for r in range(fila_ini, fila_ini + 3):
        ws.merge_cells(start_row=r, start_column=col_ini, end_row=r, end_column=col_fin)
        for c in range(col_ini, col_fin + 1):
            cell = ws.cell(row=r, column=c)
            cell.fill = PatternFill("solid", fgColor=fondo)
            cell.border = Border(
                top=borde_top if r == fila_ini else None,
                bottom=borde_suave if r == fila_ini + 2 else None,
                left=borde_suave if c == col_ini else None,
                right=borde_suave if c == col_fin else None,
            )

    c_tit = ws.cell(row=fila_ini, column=col_ini, value=titulo)
    c_tit.font = Font(name="Segoe UI", size=8, bold=True, color="495057")
    c_tit.alignment = Alignment(horizontal="center", vertical="bottom")

    c_val = ws.cell(row=fila_ini + 1, column=col_ini, value=formula_o_valor)
    c_val.font = Font(name="Segoe UI", size=19, bold=True, color=acento)
    c_val.alignment = Alignment(horizontal="center", vertical="center")
    if fmt:
        c_val.number_format = fmt

    c_sub = ws.cell(row=fila_ini + 2, column=col_ini, value=subtitulo)
    c_sub.font = Font(name="Segoe UI", size=8, italic=True, color="6C757D")
    c_sub.alignment = Alignment(horizontal="center", vertical="top")


def guardar_resultado(filas, ruta, con_conteo, umbral=UMBRAL_ALERTA_DEFAULT):
    wb = openpyxl.Workbook()
    fuente = "Segoe UI"
    umbral_critico = max(umbral * 2, umbral + 10)
    tiene_hist = any(r.get("prom_hist") is not None for r in filas)

    # Paleta corporativa limpia
    borde_fino = Side(style="thin", color="D8DEE9")
    borde_med = Side(style="medium", color="1B4332")
    borde = Border(left=borde_fino, right=borde_fino, top=borde_fino, bottom=borde_fino)
    borde_tot = Border(left=borde_fino, right=borde_fino, top=borde_med, bottom=borde_med)

    fill_banner = PatternFill("solid", fgColor="1B4332")
    fill_subbanner = PatternFill("solid", fgColor="E8F5E9")
    fill_header = PatternFill("solid", fgColor="2E7D32")
    fill_header_det = PatternFill("solid", fgColor="334155")
    fill_header_alerta = PatternFill("solid", fgColor="842029")
    fill_banner_alerta = PatternFill("solid", fgColor="B02A37")
    fill_zebra = PatternFill("solid", fgColor="F8FAFC")
    fill_alerta = PatternFill("solid", fgColor="F8D7DA")
    fill_critico = PatternFill("solid", fgColor="F5C2C7")
    fill_warn = PatternFill("solid", fgColor="FFF3CD")
    fill_ok = PatternFill("solid", fgColor="D1E7DD")
    fill_ok_suave = PatternFill("solid", fgColor="EAF7EE")
    fill_total = PatternFill("solid", fgColor="E9ECEF")

    font_titulo = Font(name=fuente, bold=True, color="FFFFFF", size=14)
    font_sub = Font(name=fuente, italic=True, color="1B4332", size=9)
    font_sec = Font(name=fuente, bold=True, color="FFFFFF", size=10)
    font_header = Font(name=fuente, bold=True, color="FFFFFF", size=9)
    font_base = Font(name=fuente, size=9, color="1E293B")
    font_bold = Font(name=fuente, bold=True, size=9, color="1E293B")
    font_alerta = Font(name=fuente, bold=True, size=9, color="842029")
    font_alerta_txt = Font(name=fuente, size=9, color="842029")
    font_warn = Font(name=fuente, bold=True, size=9, color="664D03")
    font_ok = Font(name=fuente, bold=True, size=9, color="0F5132")

    # Crear las 3 hojas en orden ejecutivo: Dashboard -> Alertas -> Detalle
    ws_dash = wb.worksheets[0]
    ws_dash.title = "Dashboard"
    ws_dash.sheet_properties.tabColor = "1B5E20"
    ws_dash.views.sheetView[0].showGridLines = False

    ws_alerta = wb.create_sheet("Alertas")
    ws_alerta.views.sheetView[0].showGridLines = False

    ws_det = wb.create_sheet("Detalle")
    ws_det.sheet_properties.tabColor = "334155"

    # ---------------------------------------------------- Hoja 3: Detalle
    cab_det = ["Ciclo", "Colaborador (Excel)", "Nombre en Phidias", "No leídos (Mensaje)"]
    if con_conteo:
        cab_det.append("Contados en la lista")
    if tiene_hist:
        cab_det.append("Prom. hist. (4 sem.)")
    cab_det += ["Alerta", "Estado", "Consultado"]
    ws_det.append(cab_det)
    ws_det.row_dimensions[1].height = 26
    for c in ws_det[1]:
        c.font = font_header
        c.fill = fill_header_det
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = borde

    for i_reg, reg in enumerate(filas):
        num = _valor_numerico(reg["no_leidos"])
        es_plus = isinstance(reg["no_leidos"], str) and reg["no_leidos"].endswith("+")
        es_error = not str(reg["estado"]).startswith("OK")
        en_alerta = (not es_error) and (num is not None) and (num >= umbral)
        alerta_txt = "Sin dato" if es_error else ("ALERTA - Tener cuidado" if en_alerta else "")

        val_celda: Any = num if num is not None else reg["no_leidos"]
        fila_out: list[Any] = [reg["ciclo"] or "Sin ciclo", reg["nombre_excel"], reg["nombre_phidias"], val_celda]
        if con_conteo:
            fila_out.append(reg["contados"])
        if tiene_hist:
            fila_out.append(reg["prom_hist"] if reg.get("prom_hist") is not None else None)
        fila_out += [alerta_txt, reg["estado"], reg["hora"]]
        ws_det.append(fila_out)

        r_cur = ws_det.max_row
        ws_det.row_dimensions[r_cur].height = 20
        for c in ws_det[r_cur]:
            c.border = borde
            c.font = font_base
            if es_error:
                c.fill = fill_warn
                c.font = font_warn
            elif en_alerta:
                c.fill = fill_critico if (num is not None and num >= umbral_critico) else fill_alerta
                c.font = font_alerta
            elif i_reg % 2 == 1:
                c.fill = fill_zebra

        c_num = ws_det.cell(row=r_cur, column=4)
        c_num.alignment = Alignment(horizontal="center")
        if es_plus:
            c_num.number_format = '0"+"'
        if con_conteo:
            ws_det.cell(row=r_cur, column=5).alignment = Alignment(horizontal="center")
        if tiene_hist:
            col_h = 6 if con_conteo else 5
            c_h = ws_det.cell(row=r_cur, column=col_h)
            c_h.alignment = Alignment(horizontal="center")
            if c_h.value is not None:
                c_h.number_format = "0.0"

    fin_det = max(2, ws_det.max_row)
    anchos_det = (
        [20, 34, 34, 17]
        + ([17] if con_conteo else [])
        + ([18] if tiene_hist else [])
        + [24, 38, 17]
    )
    for i, ancho in enumerate(anchos_det, start=1):
        ws_det.column_dimensions[get_column_letter(i)].width = ancho
    ws_det.freeze_panes = "A2"
    ws_det.auto_filter.ref = ws_det.dimensions
    _configurar_impresion(ws_det)

    # ---------------------------------------------------- Calculos estadisticos
    por_ciclo: dict[str, list[dict[str, Any]]] = {}
    for reg in filas:
        ciclo = reg["ciclo"] or "Sin ciclo"
        por_ciclo.setdefault(ciclo, []).append(reg)

    validos_global = [r for r in filas if _valor_numerico(r["no_leidos"]) is not None]
    errores_global = len(filas) - len(validos_global)
    nums_global_clean = [n for n in (_valor_numerico(r["no_leidos"]) for r in validos_global) if n is not None]
    alertas_global = [r for r in validos_global if (_valor_numerico(r["no_leidos"]) or 0) >= umbral]
    sin_alerta_global = len(validos_global) - len(alertas_global)
    pct_alerta_glob = (len(alertas_global) / len(validos_global)) if validos_global else 0.0
    pct_ok_glob = (sin_alerta_global / len(validos_global)) if validos_global else 0.0

    resumen_ciclos: list[dict[str, Any]] = []
    for ciclo, regs in por_ciclo.items():
        vals_ok = [v for v in (_valor_numerico(r["no_leidos"]) for r in regs) if v is not None]
        n_ok = len(vals_ok)
        tot_c = sum(vals_ok)
        prom_c = round(tot_c / n_ok, 2) if n_ok else 0.0
        max_c = max(vals_ok) if vals_ok else 0
        en_alerta_c = sum(1 for v in vals_ok if v >= umbral)
        pct_alerta_c = (en_alerta_c / n_ok) if n_ok else 0.0
        diag_txt, diag_bg, diag_fg = _diagnostico_ciclo(en_alerta_c, n_ok, prom_c, umbral)

        hist_vals = [float(r["prom_hist"]) for r in regs if r.get("prom_hist") is not None]
        prom_hist_c = round(sum(hist_vals) / len(hist_vals), 2) if hist_vals else None
        tendencia_hist = "—"
        if prom_hist_c is not None and n_ok:
            diff = prom_c - prom_hist_c
            if diff >= 1.5:
                tendencia_hist = f"↑ Subiendo (+{diff:.1f})"
            elif diff <= -1.5:
                tendencia_hist = f"↓ Bajando ({diff:.1f})"
            else:
                tendencia_hist = "→ Estable"

        resumen_ciclos.append(
            {
                "ciclo": ciclo,
                "validos": n_ok,
                "total": tot_c,
                "promedio": prom_c,
                "maximo": max_c,
                "en_alerta": en_alerta_c,
                "pct_alerta": pct_alerta_c,
                "prom_hist": prom_hist_c,
                "tendencia_hist": tendencia_hist,
                "diag_txt": diag_txt,
                "diag_bg": diag_bg,
                "diag_fg": diag_fg,
            }
        )

    resumen_ciclos.sort(key=lambda x: (x["pct_alerta"], x["promedio"], x["total"]), reverse=True)
    mejor_rc = min(resumen_ciclos, key=lambda x: (x["pct_alerta"], x["promedio"], x["total"])) if resumen_ciclos else None
    peor_rc = resumen_ciclos[0] if resumen_ciclos else None

    # ---------------------------------------------------- Hoja 1: Dashboard
    total_cols_dash = 12 if tiene_hist else 10
    ultima_col_dash = get_column_letter(total_cols_dash)

    # Banner superior
    ws_dash.merge_cells(f"A1:{ultima_col_dash}1")
    ws_dash["A1"] = "REPORTE EJECUTIVO DE CORRESPONDENCIA NO LEÍDA — PHIDIAS"
    ws_dash["A1"].font = font_titulo
    ws_dash["A1"].fill = fill_banner
    ws_dash["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_dash.row_dimensions[1].height = 34

    ws_dash.merge_cells(f"A2:{ultima_col_dash}2")
    ws_dash["A2"] = (
        f"Generado: {dt.datetime.now():%d/%m/%Y %H:%M}   |   "
        f"Regla: >= {umbral} correos = ALERTA (Tener cuidado)   |   "
        f"< {umbral} correos = Sin alerta"
    )
    ws_dash["A2"].font = font_sub
    ws_dash["A2"].fill = fill_subbanner
    ws_dash["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws_dash.row_dimensions[2].height = 20
    ws_dash.row_dimensions[3].height = 8

    # 5 Tarjetas KPI (filas 4-6, columnas A-J) con formulas en vivo hacia Detalle
    ws_dash.row_dimensions[4].height = 17
    ws_dash.row_dimensions[5].height = 30
    ws_dash.row_dimensions[6].height = 16
    rango_num = f"Detalle!$D$2:$D${fin_det}"
    rango_ciclo = f"Detalle!$A$2:$A${fin_det}"

    _aplicar_tarjeta_kpi(
        ws_dash, 1, 2, 4,
        "EVALUADOS",
        f'=COUNTIF({rango_num}, ">=0")',
        f"{errores_global} con error" if errores_global else "100% consultados",
        "1B4332", "F8FAFC", "#,##0",
    )
    _aplicar_tarjeta_kpi(
        ws_dash, 3, 4, 4,
        "TOTAL SIN LEER",
        f"=SUM({rango_num})",
        "Acumulado en todos los ciclos",
        "0D6EFD", "F0F6FF", "#,##0",
    )
    _aplicar_tarjeta_kpi(
        ws_dash, 5, 6, 4,
        "PROMEDIO X PERSONA",
        f"=IFERROR(AVERAGE({rango_num}), 0)",
        "Correos por colaborador",
        "6F42C1", "F7F3FF", "0.00",
    )
    _aplicar_tarjeta_kpi(
        ws_dash, 7, 8, 4,
        f"EN ALERTA (>= {umbral})",
        f'=COUNTIF({rango_num}, ">={umbral}")',
        f"{pct_alerta_glob:.1%} — Tener cuidado",
        "B02A37" if alertas_global else "198754",
        "FDF2F2" if alertas_global else "EAF7EE",
        "#,##0",
    )
    _aplicar_tarjeta_kpi(
        ws_dash, 9, 10, 4,
        f"AL DÍA (< {umbral})",
        f'=COUNTIF({rango_num}, "<{umbral}")',
        f"{pct_ok_glob:.1%} — Sin alerta",
        "198754", "EAF7EE", "#,##0",
    )
    ws_dash.row_dimensions[7].height = 8

    # 2 Tarjetas de Lectura Rapida de Ciclos (filas 8-9)
    ws_dash.row_dimensions[8].height = 17
    ws_dash.row_dimensions[9].height = 22
    mitad = total_cols_dash // 2
    col_izq_fin = get_column_letter(mitad)
    col_der_ini = get_column_letter(mitad + 1)

    ws_dash.merge_cells(f"A8:{col_izq_fin}8")
    ws_dash.merge_cells(f"A9:{col_izq_fin}9")
    ws_dash["A8"] = "CICLO MEJOR POSICIONADO (NO REQUIERE ACCIÓN)"
    ws_dash["A8"].font = Font(name=fuente, size=8, bold=True, color="0F5132")
    ws_dash["A8"].alignment = Alignment(horizontal="center", vertical="bottom")
    ws_dash["A9"] = (
        f"{mejor_rc['ciclo']}   —   Promedio: {mejor_rc['promedio']:.2f}   |   "
        f"En alerta: {mejor_rc['en_alerta']} ({mejor_rc['pct_alerta']:.0%})"
        if mejor_rc else "Sin datos"
    )
    ws_dash["A9"].font = Font(name=fuente, size=10, bold=True, color="0F5132")
    ws_dash["A9"].alignment = Alignment(horizontal="center", vertical="center")
    for r in (8, 9):
        for c in range(1, mitad + 1):
            cell = ws_dash.cell(row=r, column=c)
            cell.fill = fill_ok
            cell.border = borde

    peor_en_alerta = bool(peor_rc and int(peor_rc["en_alerta"]) > 0)
    fill_peor = fill_alerta if peor_en_alerta else fill_warn
    color_peor = "842029" if peor_en_alerta else "664D03"
    ws_dash.merge_cells(f"{col_der_ini}8:{ultima_col_dash}8")
    ws_dash.merge_cells(f"{col_der_ini}9:{ultima_col_dash}9")
    ws_dash[f"{col_der_ini}8"] = "CICLO CON MAYOR TENDENCIA A ACUMULAR"
    ws_dash[f"{col_der_ini}8"].font = Font(name=fuente, size=8, bold=True, color=color_peor)
    ws_dash[f"{col_der_ini}8"].alignment = Alignment(horizontal="center", vertical="bottom")
    ws_dash[f"{col_der_ini}9"] = (
        f"{peor_rc['ciclo']}   —   Promedio: {peor_rc['promedio']:.2f}   |   "
        f"En alerta: {peor_rc['en_alerta']} ({peor_rc['pct_alerta']:.0%})"
        if peor_rc else "Sin datos"
    )
    ws_dash[f"{col_der_ini}9"].font = Font(name=fuente, size=10, bold=True, color=color_peor)
    ws_dash[f"{col_der_ini}9"].alignment = Alignment(horizontal="center", vertical="center")
    for r in (8, 9):
        for c in range(mitad + 1, total_cols_dash + 1):
            cell = ws_dash.cell(row=r, column=c)
            cell.fill = fill_peor
            cell.border = borde

    ws_dash.row_dimensions[10].height = 10

    # Tabla principal: Estadistica por Ciclo (fila 11 titulo, fila 12 cabeceras)
    ws_dash.merge_cells(f"A11:{ultima_col_dash}11")
    ws_dash["A11"] = "ESTADÍSTICA POR CICLO (ORDENADA DE MAYOR A MENOR RIESGO)"
    ws_dash["A11"].font = font_sec
    ws_dash["A11"].fill = fill_banner
    ws_dash["A11"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_dash.row_dimensions[11].height = 24

    fila_hdr_ciclos = 12
    cab_ciclos = [
        "Ciclo",
        "Evaluados",
        "Total sin leer",
        "Promedio",
        "Máximo",
        "0 sin leer",
        f"1 a {umbral - 1} (Bien)",
        f"Alerta (>={umbral})",
        "% Alerta",
    ]
    if tiene_hist:
        cab_ciclos += ["Prom. hist. (4 sem.)", "Tendencia vs hist."]
    cab_ciclos.append("Diagnóstico / Tendencia del Ciclo")

    ws_dash.row_dimensions[fila_hdr_ciclos].height = 28
    for c_idx, titulo in enumerate(cab_ciclos, start=1):
        cell = ws_dash.cell(row=fila_hdr_ciclos, column=c_idx, value=titulo)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = borde

    inicio_ciclos = fila_hdr_ciclos + 1
    for i_c, rc in enumerate(resumen_ciclos):
        r_num = inicio_ciclos + i_c
        ws_dash.row_dimensions[r_num].height = 22
        vals_ciclo: list[Any] = [
            rc["ciclo"],
            f'=COUNTIFS({rango_ciclo}, A{r_num}, {rango_num}, ">=0")',
            f"=SUMIFS({rango_num}, {rango_ciclo}, A{r_num})",
            f"=IFERROR(C{r_num}/B{r_num}, 0)",
            int(rc["maximo"]),
            f"=COUNTIFS({rango_ciclo}, A{r_num}, {rango_num}, 0)",
            f'=COUNTIFS({rango_ciclo}, A{r_num}, {rango_num}, ">=1", {rango_num}, "<{umbral}")',
            f'=COUNTIFS({rango_ciclo}, A{r_num}, {rango_num}, ">={umbral}")',
            f"=IFERROR(H{r_num}/B{r_num}, 0)",
        ]
        if tiene_hist:
            vals_ciclo += [rc["prom_hist"] if rc["prom_hist"] is not None else "—", rc["tendencia_hist"]]
        vals_ciclo.append(rc["diag_txt"])

        for c_idx, val in enumerate(vals_ciclo, start=1):
            cell = ws_dash.cell(row=r_num, column=c_idx, value=val)
            cell.border = borde
            cell.font = font_bold if c_idx == 1 else font_base
            if i_c % 2 == 1:
                cell.fill = fill_zebra
            if 2 <= c_idx < len(vals_ciclo):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

        ws_dash.cell(row=r_num, column=3).number_format = "#,##0"
        ws_dash.cell(row=r_num, column=4).number_format = "0.00"
        ws_dash.cell(row=r_num, column=9).number_format = "0.0%"
        if int(rc["en_alerta"]) > 0:
            c_al = ws_dash.cell(row=r_num, column=8)
            c_al.font = font_alerta
            c_al.fill = fill_alerta
        if tiene_hist and rc["prom_hist"] is not None:
            ws_dash.cell(row=r_num, column=10).number_format = "0.00"
            c_tend = ws_dash.cell(row=r_num, column=11)
            if str(rc["tendencia_hist"]).startswith("↑"):
                c_tend.font = font_alerta
            elif str(rc["tendencia_hist"]).startswith("↓"):
                c_tend.font = font_ok

        c_diag = ws_dash.cell(row=r_num, column=len(vals_ciclo))
        c_diag.fill = PatternFill("solid", fgColor=str(rc["diag_bg"]))
        c_diag.font = Font(name=fuente, bold=True, size=9, color=str(rc["diag_fg"]))

    fin_ciclos = inicio_ciclos + len(resumen_ciclos) - 1
    fila_tot = fin_ciclos + 1 if resumen_ciclos else inicio_ciclos
    ws_dash.row_dimensions[fila_tot].height = 24

    if resumen_ciclos:
        tot_vals: list[Any] = [
            "TOTAL GENERAL",
            f"=SUM(B{inicio_ciclos}:B{fin_ciclos})",
            f"=SUM(C{inicio_ciclos}:C{fin_ciclos})",
            f"=IFERROR(C{fila_tot}/B{fila_tot}, 0)",
            max(nums_global_clean) if nums_global_clean else 0,
            f"=SUM(F{inicio_ciclos}:F{fin_ciclos})",
            f"=SUM(G{inicio_ciclos}:G{fin_ciclos})",
            f"=SUM(H{inicio_ciclos}:H{fin_ciclos})",
            f"=IFERROR(H{fila_tot}/B{fila_tot}, 0)",
        ]
    else:
        tot_vals = ["TOTAL GENERAL", 0, 0, 0, 0, 0, 0, 0, 0]
    if tiene_hist:
        tot_vals += ["—", "—"]
    tot_vals.append(f"{len(alertas_global)} alerta(s) en {len(resumen_ciclos)} ciclo(s)")

    for c_idx, val in enumerate(tot_vals, start=1):
        cell = ws_dash.cell(row=fila_tot, column=c_idx, value=val)
        cell.font = font_bold
        cell.fill = fill_total
        cell.border = borde_tot
        if 2 <= c_idx < len(tot_vals):
            cell.alignment = Alignment(horizontal="center", vertical="center")
    ws_dash.cell(row=fila_tot, column=3).number_format = "#,##0"
    ws_dash.cell(row=fila_tot, column=4).number_format = "0.00"
    ws_dash.cell(row=fila_tot, column=9).number_format = "0.0%"

    # Tabla de Distribucion por Rangos (cols A:F, con E:F combinadas para 'Accion')
    fila_dist_tit = fila_tot + 2
    ws_dash.merge_cells(f"A{fila_dist_tit}:F{fila_dist_tit}")
    ws_dash.cell(row=fila_dist_tit, column=1, value="DISTRIBUCIÓN POR RANGOS DE CORREOS SIN LEER")
    ws_dash.cell(row=fila_dist_tit, column=1).font = font_sec
    ws_dash.cell(row=fila_dist_tit, column=1).fill = fill_banner
    ws_dash.cell(row=fila_dist_tit, column=1).alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_dash.row_dimensions[fila_dist_tit].height = 24

    fila_dist_hdr = fila_dist_tit + 1
    ws_dash.row_dimensions[fila_dist_hdr].height = 24
    ws_dash.merge_cells(f"E{fila_dist_hdr}:F{fila_dist_hdr}")
    for c_idx, titulo in enumerate(["Rango", "Personas", "% del total", "Estado", "Acción"], start=1):
        cell = ws_dash.cell(row=fila_dist_hdr, column=c_idx, value=titulo)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = borde
    ws_dash.cell(row=fila_dist_hdr, column=6).fill = fill_header
    ws_dash.cell(row=fila_dist_hdr, column=6).border = borde

    corte_bajo = max(1, umbral // 2 - 1)
    rangos_def = [
        ("0 correos", f"=COUNTIF({rango_num}, 0)", "Excelente", "No alertar", fill_ok, font_ok),
        (f"1 a {corte_bajo} correos", f'=COUNTIFS({rango_num}, ">=1", {rango_num}, "<={corte_bajo}")', "Bien", "No alertar", fill_ok_suave, font_ok),
        (f"{corte_bajo + 1} a {umbral - 1} correos", f'=COUNTIFS({rango_num}, ">={corte_bajo + 1}", {rango_num}, "<{umbral}")', "Normal", "Sin alerta aún", fill_zebra, font_base),
        (f"{umbral} a {umbral_critico - 1} correos", f'=COUNTIFS({rango_num}, ">={umbral}", {rango_num}, "<{umbral_critico}")', "ALERTA", "Tener cuidado", fill_alerta, font_alerta),
        (f"{umbral_critico} o más correos", f'=COUNTIF({rango_num}, ">={umbral_critico}")', "CRÍTICA", "Seguimiento prioritario", fill_critico, font_alerta),
    ]
    for offset, (etq, formula, est_r, acc_r, fl_r, fn_r) in enumerate(rangos_def, start=1):
        r_num = fila_dist_hdr + offset
        ws_dash.row_dimensions[r_num].height = 22
        ws_dash.merge_cells(f"E{r_num}:F{r_num}")
        vals_r: list[Any] = [etq, formula, f"=IFERROR(B{r_num}/$B${fila_tot}, 0)", est_r, acc_r]
        for c_idx, val in enumerate(vals_r, start=1):
            cell = ws_dash.cell(row=r_num, column=c_idx, value=val)
            cell.border = borde
            cell.fill = fl_r
            cell.font = fn_r if c_idx in (1, 4, 5) else font_base
            cell.alignment = Alignment(horizontal="center" if c_idx in (2, 3, 4) else "left", vertical="center")
        ws_dash.cell(row=r_num, column=6).fill = fl_r
        ws_dash.cell(row=r_num, column=6).border = borde
        ws_dash.cell(row=r_num, column=3).number_format = "0.0%"

    # Tres Graficos horizontales limpios (solo valor numerico, ejes visibles, sin superposicion)
    def _etiqueta_valor():
        dl = DataLabelList()
        dl.showVal = True
        dl.showCatName = False
        dl.showSerName = False
        dl.showPercent = False
        dl.showLegendKey = False
        return dl

    def _preparar_ejes_barra(chart, titulo_val):
        chart.type = "bar"
        chart.style = 10
        chart.x_axis.delete = False
        chart.y_axis.delete = False
        chart.x_axis.tickLblPos = "low"
        chart.y_axis.tickLblPos = "low"
        chart.x_axis.scaling.orientation = "maxMin"
        chart.y_axis.title = titulo_val
        chart.x_axis.title = None

    if resumen_ciclos:
        cats = Reference(ws_dash, min_col=1, min_row=inicio_ciclos, max_row=fin_ciclos)
        alto_grafico = max(8, min(12, 5 + len(resumen_ciclos)))

        # Grafico 1: Composicion horizontal apilada por Ciclo (cols G:J, al lado de Distribucion)
        chart_comp = BarChart()
        _preparar_ejes_barra(chart_comp, "Colaboradores")
        chart_comp.grouping = "stacked"
        chart_comp.overlap = 100
        chart_comp.title = f"Composición por Ciclo: Al Día vs Alerta (>={umbral})"
        data_comp = Reference(ws_dash, min_col=6, max_col=8, min_row=fila_hdr_ciclos, max_row=fin_ciclos)
        chart_comp.add_data(data_comp, titles_from_data=True)
        chart_comp.set_categories(cats)
        colores_comp = ("198754", "74C69D", "DC3545")
        for s_idx, serie in enumerate(chart_comp.series):
            serie.graphicalProperties.solidFill = colores_comp[s_idx]
        if chart_comp.legend is not None:
            chart_comp.legend.position = "b"
        chart_comp.width = 16
        chart_comp.height = alto_grafico
        ws_dash.add_chart(chart_comp, f"G{fila_dist_tit}")

        # Segunda fila de graficos con margen amplio debajo de tabla y Grafico 1
        fila_chart2 = fila_dist_tit + int(alto_grafico * 1.8) + 3

        # Grafico 2: Total de correos sin leer por Ciclo (cols A:F)
        chart_tot = BarChart()
        _preparar_ejes_barra(chart_tot, "Correos sin leer")
        chart_tot.legend = None
        chart_tot.title = "Total de correos sin leer por Ciclo"
        data_tot = Reference(ws_dash, min_col=3, min_row=fila_hdr_ciclos, max_row=fin_ciclos)
        chart_tot.add_data(data_tot, titles_from_data=True)
        chart_tot.set_categories(cats)
        chart_tot.series[0].graphicalProperties.solidFill = "1B4332"
        chart_tot.series[0].dLbls = _etiqueta_valor()
        chart_tot.width = 17
        chart_tot.height = alto_grafico
        ws_dash.add_chart(chart_tot, f"A{fila_chart2}")

        # Grafico 3: Promedio de correos sin leer por persona por Ciclo (cols G:J)
        chart_prom = BarChart()
        _preparar_ejes_barra(chart_prom, "Promedio por persona")
        chart_prom.legend = None
        chart_prom.title = "Promedio de correos sin leer por persona"
        data_prom = Reference(ws_dash, min_col=4, min_row=fila_hdr_ciclos, max_row=fin_ciclos)
        chart_prom.add_data(data_prom, titles_from_data=True)
        chart_prom.set_categories(cats)
        chart_prom.series[0].graphicalProperties.solidFill = "0D6EFD"
        chart_prom.series[0].dLbls = _etiqueta_valor()
        chart_prom.width = 16
        chart_prom.height = alto_grafico
        ws_dash.add_chart(chart_prom, f"G{fila_chart2}")

    anchos_dash = [22, 13, 15, 15, 13, 13, 14, 15, 12] + ([16, 17] if tiene_hist else []) + [38]
    for i, ancho in enumerate(anchos_dash, start=1):
        ws_dash.column_dimensions[get_column_letter(i)].width = ancho
    ws_dash.freeze_panes = "A3"
    _configurar_impresion(ws_dash)

    # ---------------------------------------------------- Hoja 2: Alertas (>=umbral)
    alertas_ordenadas = sorted(
        alertas_global,
        key=lambda r: _valor_numerico(r["no_leidos"]) or 0,
        reverse=True,
    )
    ws_alerta.sheet_properties.tabColor = "B02A37" if alertas_ordenadas else "198754"
    cols_alerta = 8 if tiene_hist else 6
    ult_col_a = get_column_letter(cols_alerta)

    ws_alerta.merge_cells(f"A1:{ult_col_a}1")
    ws_alerta["A1"] = f"COLABORADORES EN ALERTA — TENER CUIDADO (>= {umbral} CORREOS SIN LEER)"
    ws_alerta["A1"].font = font_titulo
    ws_alerta["A1"].fill = fill_banner_alerta if alertas_ordenadas else fill_banner
    ws_alerta["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_alerta.row_dimensions[1].height = 32

    ws_alerta.merge_cells(f"A2:{ult_col_a}2")
    ws_alerta["A2"] = (
        f"{len(alertas_ordenadas)} colaborador(es) en alerta sobre {len(validos_global)} evaluados ({pct_alerta_glob:.1%})   |   "
        f"Los colaboradores con menos de {umbral} correos no se muestran aquí."
    )
    ws_alerta["A2"].font = Font(name=fuente, italic=True, size=9, color="842029" if alertas_ordenadas else "0F5132")
    ws_alerta["A2"].fill = fill_alerta if alertas_ordenadas else fill_subbanner
    ws_alerta["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws_alerta.row_dimensions[2].height = 20
    ws_alerta.row_dimensions[3].height = 8

    cab_alerta = ["#", "Ciclo", "Colaborador", "No leídos", "Prioridad"]
    if tiene_hist:
        cab_alerta += ["Prom. hist. (4 sem.)", "Variación"]
    cab_alerta.append("Acción sugerida")

    ws_alerta.row_dimensions[4].height = 26
    for c_idx, titulo in enumerate(cab_alerta, start=1):
        cell = ws_alerta.cell(row=4, column=c_idx, value=titulo)
        cell.font = font_header
        cell.fill = fill_header_alerta if alertas_ordenadas else fill_header
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = borde

    if alertas_ordenadas:
        for rank, reg in enumerate(alertas_ordenadas, start=1):
            r_num = 4 + rank
            ws_alerta.row_dimensions[r_num].height = 21
            num_a = _valor_numerico(reg["no_leidos"]) or 0
            es_plus = isinstance(reg["no_leidos"], str) and reg["no_leidos"].endswith("+")
            es_crit = num_a >= umbral_critico
            prioridad = f"CRÍTICA (>= {umbral_critico})" if es_crit else "ALERTA — Tener cuidado"
            accion = "Seguimiento prioritario" if es_crit else "Enviar recordatorio / revisar"

            vals_a: list[Any] = [rank, reg["ciclo"] or "Sin ciclo", reg["nombre_excel"], num_a, prioridad]
            if tiene_hist:
                ph = reg.get("prom_hist")
                var_txt = f"{num_a - ph:+.1f}" if ph is not None else "—"
                vals_a += [ph if ph is not None else "—", var_txt]
            vals_a.append(accion)

            for c_idx, val in enumerate(vals_a, start=1):
                cell = ws_alerta.cell(row=r_num, column=c_idx, value=val)
                cell.border = borde
                cell.fill = fill_critico if es_crit else (fill_alerta if rank % 2 == 1 else PatternFill("solid", fgColor="FFF5F5"))
                cell.font = font_alerta if c_idx in (1, 4, 5) else font_alerta_txt
                cell.alignment = Alignment(horizontal="center" if c_idx in (1, 4, 5, 6, 7) else "left", vertical="center")
            if es_plus:
                ws_alerta.cell(row=r_num, column=4).number_format = '0"+"'
            if tiene_hist and reg.get("prom_hist") is not None:
                ws_alerta.cell(row=r_num, column=6).number_format = "0.0"

        fin_a = 4 + len(alertas_ordenadas)
        ws_alerta.conditional_formatting.add(
            f"D5:D{fin_a}",
            DataBarRule(start_type="num", start_value=0, end_type="max", color="E63946"),
        )
        ws_alerta.auto_filter.ref = f"A4:{ult_col_a}{fin_a}"
    else:
        ws_alerta.merge_cells(f"A5:{ult_col_a}5")
        cell = ws_alerta.cell(
            row=5,
            column=1,
            value=f"¡Excelente! Ningún colaborador supera el umbral de {umbral} correos sin leer.",
        )
        cell.fill = fill_ok
        cell.font = font_ok
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = borde
        ws_alerta.row_dimensions[5].height = 28

    anchos_a = [6, 20, 36, 14, 24] + ([18, 13] if tiene_hist else []) + [30]
    for i, ancho in enumerate(anchos_a, start=1):
        ws_alerta.column_dimensions[get_column_letter(i)].width = ancho
    ws_alerta.freeze_panes = "A5"
    _configurar_impresion(ws_alerta)

    wb.save(ruta)


# ------------------------------------------------------------------ principal
async def _procesar_colaborador(page, nombre, contar):
    encontrado, href, subtexto = await buscar_colaborador(page, nombre)
    await abrir_mensajeria_directo(page, href)
    insignia, contados = await leer_no_leidos(page, contar)
    estado = "OK"
    if isinstance(insignia, str) and contados is None:
        estado = "OK - insignia con '+', usa --contar para exacto"
    elif contados is not None and str(contados) != str(insignia):
        estado = "OK - el número rojo y la lista no coinciden, revisar"
    return encontrado, subtexto, insignia, contados, estado


async def ejecutar_async(a, colaboradores, usuario, clave):
    total = len(colaboradores)
    n_hilos = max(1, min(a.hilos, total)) if total else 1
    filas: list[dict[str, Any]] = [{} for _ in range(total)]
    progreso = {"hechos": 0}
    cola: asyncio.Queue[tuple[int, dict[str, Any]]] = asyncio.Queue()
    for idx, reg in enumerate(colaboradores):
        cola.put_nowait((idx, reg))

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
                    idx, reg = cola.get_nowait()
                except asyncio.QueueEmpty:
                    return
                nombre = reg["nombre"]
                ciclo = reg["ciclo"]
                prom_hist = reg["prom_hist"]
                hora = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
                encontrado = ""
                try:
                    encontrado, subtexto, insignia, contados, estado = await _procesar_colaborador(pg, nombre, a.contar)
                    ciclo_final = ciclo or inferir_ciclo_desde_cargo(subtexto)
                    filas[idx] = {
                        "ciclo": ciclo_final,
                        "nombre_excel": nombre,
                        "nombre_phidias": encontrado,
                        "no_leidos": insignia,
                        "contados": contados,
                        "prom_hist": prom_hist,
                        "estado": estado,
                        "hora": hora,
                    }
                    progreso["hechos"] += 1
                    num = _valor_numerico(insignia)
                    marca = " [ALERTA]" if (num is not None and num >= a.alerta) else ""
                    print(f"[{progreso['hechos']}/{total}] {nombre} ({ciclo_final}) => {insignia}{marca}", flush=True)
                except Exception as e:
                    await guardar_diag(pg, f"error_{nombre}")
                    err = str(e).splitlines()[0]
                    filas[idx] = {
                        "ciclo": ciclo or "Sin ciclo",
                        "nombre_excel": nombre,
                        "nombre_phidias": encontrado,
                        "no_leidos": None,
                        "contados": None,
                        "prom_hist": prom_hist,
                        "estado": "ERROR: " + err[:110],
                        "hora": hora,
                    }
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
    ap.add_argument("--alerta", type=int, default=UMBRAL_ALERTA_DEFAULT, help="Umbral de alerta (default: 10)")
    ap.add_argument("--ver", action="store_true", help="Mostrar el navegador (por defecto va oculto)")
    ap.add_argument("--oculto", action="store_true", help=argparse.SUPPRESS)
    ap.add_argument("--contar", action="store_true")
    a = ap.parse_args()

    colaboradores, dup = leer_lista(a.excel)
    if not colaboradores:
        sys.exit("No se encontraron colaboradores en el archivo.")
    if a.prueba:
        colaboradores = colaboradores[: a.prueba]
    ciclos_detectados = len({c["ciclo"] for c in colaboradores if c["ciclo"]})
    print(
        f"{len(colaboradores)} colaboradores a consultar ({dup} repetidos omitidos) | "
        f"ciclos={ciclos_detectados or 'auto'} | hilos={min(a.hilos, len(colaboradores))} | alerta>={a.alerta}"
    )

    usuario = os.environ.get("PHIDIAS_USER") or input("Usuario Phidias: ").strip()
    clave = os.environ.get("PHIDIAS_PASS") or getpass.getpass("Contraseña Phidias (no se ve al escribir): ")

    inicio = time.monotonic()
    filas = asyncio.run(ejecutar_async(a, colaboradores, usuario, clave))

    salida = Path(a.excel).with_name(f"no_leidos_{dt.datetime.now():%Y-%m-%d_%H%M}.xlsx")
    guardar_resultado(filas, salida, a.contar, umbral=a.alerta)
    seg = int(time.monotonic() - inicio)
    en_alerta = sum(1 for f in filas if (_valor_numerico(f["no_leidos"]) or 0) >= a.alerta)
    print(f"\nListo en {seg // 60} min {seg % 60} s. Alertas (>={a.alerta}): {en_alerta}. Resultado: {salida}")
    if CARPETA_DIAG.exists():
        print("Hubo casos con problemas: revisa las capturas en la carpeta 'diagnostico'.")


if __name__ == "__main__":
    main()
