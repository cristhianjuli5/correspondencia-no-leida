# -*- coding: utf-8 -*-
"""
Cuenta los mensajes NO LEIDOS (Tipo de mensaje = "Mensaje", Ver = "No leidos")
de cada colaborador de un Excel, en Phidias (lcb.phidias.co).

Recorrido por persona (igual que a mano):
  Buscar -> pestana Colaboradores -> escribir nombre -> clic en el resultado
  -> Mensajeria (menu izquierdo) -> Tipo de mensaje = Mensaje -> Ver = No leidos
  -> se anota el numero rojo de "Mensaje".

Uso:
    python phidias_no_leidos.py lista.xlsx             -> todos
    python phidias_no_leidos.py lista.xlsx --prueba 3  -> solo los 3 primeros
    python phidias_no_leidos.py lista.xlsx --oculto    -> sin mostrar el navegador (mas rapido)
    python phidias_no_leidos.py lista.xlsx --contar    -> ademas cuenta la lista pagina por pagina

Credenciales: variables de entorno PHIDIAS_USER / PHIDIAS_PASS, o se piden al iniciar.
"""
import argparse
import csv
import datetime as dt
import getpass
from html.parser import HTMLParser
import os
import re
import sys
import unicodedata
import xml.etree.ElementTree as ET
from pathlib import Path

import openpyxl  # type: ignore
from openpyxl.styles import Font, PatternFill  # type: ignore
from playwright.sync_api import TimeoutError as PWTimeout
from playwright.sync_api import sync_playwright

BASE = "https://lcb.phidias.co"
CARPETA_DIAG = Path("diagnostico")
VACIAS = {"de", "del", "la", "las", "los", "y"}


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


def guardar_diag(page, etiqueta):
    CARPETA_DIAG.mkdir(exist_ok=True)
    seguro = re.sub(r"[^a-z0-9]+", "_", normalizar(etiqueta))[:60]
    try:
        page.screenshot(path=str(CARPETA_DIAG / f"{seguro}.png"))
        (CARPETA_DIAG / f"{seguro}.html").write_text(page.content(), encoding="utf-8")
    except Exception:
        pass


def quieto(page, ms=500):
    try:
        page.wait_for_load_state("domcontentloaded", timeout=5000)
    except PWTimeout:
        pass
    page.wait_for_timeout(ms)


def paso(texto):
    print(f"   {dt.datetime.now():%H:%M:%S}  {texto}", flush=True)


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


def iniciar_sesion(page, usuario, clave):
    paso("Abriendo Phidias...")
    page.goto(BASE, wait_until="domcontentloaded")
    quieto(page, 1500)
    if boton_buscar(page).is_visible():
        paso("Ya habia sesion iniciada")
        return
    campo_usuario = page.locator("input[type=text]:visible, input[type=email]:visible, input:not([type]):visible").first
    campo_clave = page.locator("input[type=password]:visible").first
    if campo_clave.count() == 0 and campo_usuario.count() > 0:
        # login en dos pasos: primero usuario, luego contrasena
        campo_usuario.fill(usuario)
        campo_usuario.press("Enter")
        page.locator("input[type=password]:visible").first.wait_for(timeout=10000)
        campo_clave = page.locator("input[type=password]:visible").first
    else:
        campo_usuario.fill(usuario)
    paso("Iniciando sesion...")
    campo_clave.fill(clave)
    campo_clave.press("Enter")
    quieto(page, 1500)
    if page.locator("input[type=password]:visible").count() > 0:
        boton = page.locator("button[type=submit]:visible, input[type=submit]:visible, button:has-text('Ingresar'), button:has-text('Entrar')").first
        if boton.count() > 0:
            boton.click()
            quieto(page, 1500)
    if page.locator("input[type=password]:visible").count() > 0:
        guardar_diag(page, "login_fallido")
        sys.exit("No se pudo iniciar sesion. Revisa usuario y contrasena (captura en 'diagnostico').")
    try:
        boton_buscar(page).wait_for(timeout=20000)
    except PWTimeout:
        guardar_diag(page, "despues_del_login")
        sys.exit("Entro, pero no aparece el boton 'Buscar'. Envia la captura de la carpeta 'diagnostico'.")
    paso("Sesion iniciada")


def abrir_buscador(page):
    caja = page.locator("#phidias_search input[type=search]")
    if not caja.is_visible():
        boton_buscar(page).click()
    caja.wait_for(state="visible", timeout=8000)
    return caja


def poner_colaboradores(page):
    pestana = page.locator("#phidias_search .UiItem[value=employees]")
    for _ in range(3):
        pestana.click()
        page.wait_for_timeout(300)
        if page.locator("#phidias_search .UiTab--selected .UiItem[value=employees]").count() > 0:
            return
    raise RuntimeError("No se pudo seleccionar la pestana Colaboradores")


def esperar_resultados(page, objetivo, minimo):
    r = {}
    for _ in range(30):  # hasta ~6 s (Phidias espera 0.6 s antes de buscar)
        page.wait_for_timeout(200)
        r = page.evaluate(JS_ELEGIR_RESULTADO, objetivo)
        if r.get("puntos", 0) >= minimo:
            return r
    return r


def buscar_y_abrir(page, nombre):
    objetivo = tokens(nombre)
    minimo = max(2, len(objetivo) - 1) if len(objetivo) > 2 else len(objetivo)
    paso("Buscar > Colaboradores")
    caja = abrir_buscador(page)
    poner_colaboradores(page)
    caja.fill(nombre)
    r = esperar_resultados(page, objetivo, minimo)
    if r.get("puntos", 0) < minimo:
        # segundo intento: primer nombre + primer apellido
        partes = [x.strip() for x in nombre.split(",")]
        if len(partes) == 2 and partes[0] and partes[1]:
            corto = f"{partes[1].split()[0]} {partes[0].split()[0]}"
        else:
            corto = " ".join(nombre.split()[:2])
        caja.fill(corto)
        r = esperar_resultados(page, objetivo, minimo)
    if r.get("puntos", 0) < minimo:
        guardar_diag(page, f"sin_resultado_{nombre}")
        raise RuntimeError("No aparece en Buscar > Colaboradores")
    paso(f"Abriendo perfil: {r['texto']}")
    page.goto(r["href"], wait_until="domcontentloaded")
    quieto(page)
    return r["texto"]


def esperar_carga(page, timeout=15000):
    """Espera a que desaparezca el indicador 'Cargando...' de Phidias."""
    cargando = page.locator(".UiLoading--loading")
    try:
        cargando.wait_for(state="hidden", timeout=timeout)
    except PWTimeout:
        pass
    page.wait_for_timeout(300)
    if cargando.is_visible():
        try:
            cargando.wait_for(state="hidden", timeout=timeout)
        except PWTimeout:
            pass


def abrir_mensajeria(page):
    item = page.get_by_text("Mensajería", exact=True).locator("visible=true").first
    paso("Mensajeria")
    item.click(timeout=10000)
    page.locator(".CommunicationFeedTypeFilter").first.wait_for(state="visible", timeout=15000)
    esperar_carga(page)


def elegir_desplegable(page, contenedor, etiqueta, texto_objetivo):
    """Abre el UiDropdown dentro de `contenedor` y hace clic en la opcion exacta `texto_objetivo`.
    Devuelve el texto completo de la opcion elegida (incluye la insignia numerica si la hay)."""
    objetivo = normalizar(texto_objetivo)
    box = page.locator(contenedor).first
    box.wait_for(state="visible", timeout=10000)
    trigger = box.locator(".UiDropdown__trigger button").first
    items = box.locator(".UiDropdown__container .selection_dropdown .UiItem")

    for intento in range(2):
        esperar_carga(page)
        if box.locator(".UiDropdown--open").count() == 0:
            trigger.click(timeout=8000)
        try:
            items.first.wait_for(state="visible", timeout=8000)
            break
        except PWTimeout:
            if intento == 0:
                page.keyboard.press("Escape")
                page.wait_for_timeout(400)
            else:
                raise RuntimeError(f"Se abrio '{etiqueta}' pero la lista de opciones siguio vacia")

    disponibles = []
    for it in items.all():
        texto_bruto = re.sub(r"\s+", " ", it.inner_text()).strip()
        etiqueta_item = it.locator(".UiItem__text").first
        texto_label = etiqueta_item.inner_text() if etiqueta_item.count() > 0 else texto_bruto
        disponibles.append(texto_bruto)
        if normalizar(texto_label) == objetivo or normalizar(texto_bruto) == objetivo:
            it.click(timeout=8000)
            esperar_carga(page)
            return texto_bruto

    raise RuntimeError(f"No aparece '{texto_objetivo}' en '{etiqueta}' (visibles: {', '.join(disponibles)})")


def leer_no_leidos(page, contar_lista):
    paso("Filtro: Tipo de mensaje = Mensaje")
    texto_op = elegir_desplegable(page, ".CommunicationFeedTypeFilter", "Tipo de mensaje", "Mensaje")
    paso(f"   opcion elegida: '{texto_op}'")
    paso("Filtro: Ver = No leidos")
    elegir_desplegable(page, ".CommunicationFeed__options--see", "Ver", "No leídos")

    texto_boton = re.sub(
        r"\s+",
        " ",
        page.locator(".CommunicationFeedTypeFilter .UiDropdown__trigger button").first.inner_text(),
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
            for a in page.locator("a[href*='thread=']").all():
                t = re.search(r"thread=([^&]+)", a.get_attribute("href") or "")
                if t:
                    hilos.add(t.group(1))
            sig = page.locator(".CommunicationFeed__options--paginator").locator("button, a").last
            if sig.count() == 0 or len(hilos) == antes or "disabled" in ((sig.get_attribute("class") or "") + str(sig.get_attribute("disabled"))):
                break
            sig.click()
            esperar_carga(page)
        contados = len(hilos)
    return insignia, contados


def cerrar_pestanas(page):
    """Cierra las pestanas amarillas de personas abiertas (menu 'Cerrar todos')."""
    try:
        page.locator(".InterfaceTabs__button").first.click(timeout=2000)
        page.locator(".close_all_tabs").first.click(timeout=2000)
        page.wait_for_timeout(300)
    except Exception:
        page.keyboard.press("Escape")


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

    # 1) XLSX / XLSM real (archivo ZIP)
    if raw.startswith(b"PK\x03\x04"):
        with p.open("rb") as fh:
            ws = openpyxl.load_workbook(fh, data_only=True).worksheets[0]
            return [list(f) for f in ws.iter_rows(values_only=True)]

    # 2) XLS binario antiguo (OLE2)
    if raw.startswith(b"\xd0\xcf\x11\xe0"):
        try:
            import xlrd  # type: ignore
        except ImportError:
            sys.exit("El archivo es un .xls antiguo y falta 'xlrd'. Ejecuta de nuevo ejecutar.bat o instala xlrd.")
        wb = xlrd.open_workbook(str(p))
        sh = wb.sheet_by_index(0)
        return [sh.row_values(r) for r in range(sh.nrows)]

    # 3) Exportacion web HTML guardada con extension .xls
    if b"<table" in cab_low or b"<html" in cab_low or b"<!doctype html" in cab_low or b"<tr" in cab_low:
        parser = _TablaHTML()
        parser.feed(_decodificar(raw))
        if parser.filas:
            return parser.filas

    # 4) SpreadsheetML XML guardado como .xls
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

    # 5) CSV / texto delimitado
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
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("excel")
    ap.add_argument("--prueba", type=int, default=0)
    ap.add_argument("--oculto", action="store_true")
    ap.add_argument("--contar", action="store_true")
    a = ap.parse_args()

    nombres, dup = leer_lista(a.excel)
    if a.prueba:
        nombres = nombres[: a.prueba]
    print(f"{len(nombres)} colaboradores a consultar ({dup} repetidos omitidos)")

    usuario = os.environ.get("PHIDIAS_USER") or input("Usuario Phidias: ").strip()
    clave = os.environ.get("PHIDIAS_PASS") or getpass.getpass("Contraseña Phidias (no se ve al escribir): ")

    filas, inicio = [], dt.datetime.now()
    with sync_playwright() as p:
        nav = p.chromium.launch(headless=a.oculto)
        page = nav.new_page(viewport={"width": 1600, "height": 950})
        page.set_default_timeout(10000)
        iniciar_sesion(page, usuario, clave)

        for i, nombre in enumerate(nombres, 1):
            hora = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
            encontrado = ""
            print(f"[{i}/{len(nombres)}] {nombre}", flush=True)
            try:
                encontrado = buscar_y_abrir(page, nombre)
                abrir_mensajeria(page)
                insignia, contados = leer_no_leidos(page, a.contar)
                estado = "OK"
                if isinstance(insignia, str) and contados is None:
                    estado = "OK - insignia con '+', usa --contar para exacto"
                elif contados is not None and str(contados) != str(insignia):
                    estado = "OK - el número rojo y la lista no coinciden, revisar"
                filas.append([nombre, encontrado, insignia, contados, estado, hora])
                print(f"   => {insignia} no leidos", flush=True)
            except Exception as e:
                guardar_diag(page, f"error_{nombre}")
                filas.append([nombre, encontrado, None, None, "ERROR: " + str(e).splitlines()[0][:110], hora])
                print(f"   => ERROR: {str(e).splitlines()[0]}", flush=True)
                page.keyboard.press("Escape")
            if i % 5 == 0:
                cerrar_pestanas(page)
        nav.close()

    salida = Path(a.excel).with_name(f"no_leidos_{dt.datetime.now():%Y-%m-%d_%H%M}.xlsx")
    guardar_resultado(filas, salida, a.contar)
    seg = (dt.datetime.now() - inicio).seconds
    print(f"\nListo en {seg // 60} min {seg % 60} s. Resultado: {salida}")
    if CARPETA_DIAG.exists():
        print("Hubo casos con problemas: revisa las capturas en la carpeta 'diagnostico'.")


if __name__ == "__main__":
    main()