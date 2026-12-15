#!/usr/bin/env python3
"""
Reasigna casos de Pega a la work queue que corresponde a su LOB, a partir de un XLSX (una pasada por fila).

Por cada fila:
  1. Hace click en el JPV (columna C en el formato anterior, B en el nuevo) en la basket (popup). El caso se abre en la ventana principal.
  2. Pestaña Work: si el case owner no es FX1213, la fila se saltea sin tocar el caso.
  3. Actions > Reassign. Si Reassign no está en el menú, Actions > Perform research (con el nombre del empleado) > Reassign.
  4. Elige la work queue en el dropdown "Work Queue" según la columna A (y, en el formato anterior, el caso especial con B).
     Ver destino_para.
  5. Submit y Close. En DRY_RUN, en cambio, Close y Discard (no se guarda nada).

Antes de la primera fila, vos hacés el login en la ventana principal, abrís la basket
desde "View Queue for" (popup) y después volvés a la terminal y presionás Enter.

Uso:
    python ui_automation.py anterior            (usa XLSX_RUTAS["anterior"] y el formato anterior)
    python ui_automation.py nuevo               (usa XLSX_RUTAS["nuevo"] y el formato nuevo)
    python ui_automation.py ruta.xlsx --formato nuevo   (un archivo cualquiera, con el formato indicado)
    python ui_automation.py                     (usa XLSX_RUTA y FORMATO_DEFAULT)
    python ui_automation.py nuevo --instancias 3  (3 ventanas en paralelo, en vez de INSTANCIAS)
    python ui_automation.py --buscar JPV-XXXX   (prueba: solo busca el JPV, no reasigna)

Por defecto corre con DRY_RUN = False (reasigna de verdad). Genera resultados.csv y una captura (error_fila_N.png)
por cada fila que falle.

Multiinstancias: con INSTANCIAS > 1 (o --instancias N) abre una ventana de Edge por instancia. Cada una procesa
un tramo contiguo de filas, y al final los resultados se unen en resultados.csv. Cada ventana hace su propio login
SSO y MFA, con una pausa entre arranques (ESPERA_ENTRE_INSTANCIAS_MS). Si AUTO_ABRIR_BASKET es False, corre con 1.
"""

import argparse
import csv
import logging
import os
import re
import subprocess
import sys
import time
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string
from playwright.sync_api import BrowserContext, Page, sync_playwright
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError

# =====================================================================
# CONFIGURACIÓN: completar con los selectores reales de Pega.
# Tip: `playwright codegen --channel msedge <URL>` graba los clicks y devuelve selectores.
# Los valores marcados PLACEHOLDER todavía no se confirmaron.
# =====================================================================
APP_URL = "https://TU-APP-PEGA"
try:
    # URL real, en config_local.py (ver config_local.example.py). No se sube al repo.
    from config_local import APP_URL
except ImportError:
    pass
XLSX_RUTA = None  # ruta del XLSX por defecto, en config_local.py (carpeta de red). None = pasar el archivo como argumento
try:
    from config_local import XLSX_RUTA
except ImportError:
    pass
XLSX_RUTAS = {}  # rutas por formato, en config_local.py: {"anterior": "...", "nuevo": "..."}
try:
    from config_local import XLSX_RUTAS
except ImportError:
    pass

# --- Excel ---
# Dos formatos de XLSX. Se elige con "python ui_automation.py anterior" / "nuevo", o con --formato.
FORMATOS = {
    "anterior": {
        "col_jpv": "C",                        # columna "ID": JPV
        "col_b": "B",                          # se usa solo en el caso especial
        "mapa": {                              # LOB (columna A) -> value de la work queue en el dropdown
            "Corp&FI": "WDPCTSTWRKFX12",
            "Retail": "WDPCTSRWRKFX13",
        },
        "caso_especial_activo": False,         # EN PAUSA: con False, las filas "To check" se omiten
    },
    "nuevo": {
        "col_jpv": "B",                        # JPV
        "col_b": None,                         # no se usa
        "mapa": {
            "Corp&FI": "WDPCTSTWRKFX12",
            "FX Retail": "WDPCTSRWRKFX13",     # "Unknown" no tiene work queue: se omite
        },
        "caso_especial_activo": False,         # no aplica en este formato
    },
}
FORMATO_DEFAULT = "anterior"   # formato si no se indica (cuando se pasa una ruta sin --formato, o sin argumentos)
COL_LOB = "A"                  # columna "Comments": LOB, en los dos formatos
NOTA_COLUMNAS = ("D", "E")    # texto de la nota (Subject): D; si D está vacía, E. Nunca se combinan
XLSX_SHEET = None              # None = primera hoja; o el nombre de la hoja, por ejemplo "Hoja1"
XLSX_HAS_HEADER = True         # True: la primera fila es encabezado y se saltea
# Caso especial (formato anterior): se cumplen las dos condiciones a la vez (A y B) -> work queue destino.
CASO_ESPECIAL = {
    "lob": "To check",
    "col_b": "FX Retail Inv",
    "destino": "WDPCTSRWRKFX13",  # TSFX13
}

# --- Basket (popup) ---
JPV_LINK_NTH = 2               # índice del link del JPV en la basket, según codegen
POST_OPEN_CASE_PAUSE_MS = 2000 # espera a que el caso cargue en la ventana principal

# --- Caso (ventana principal, dentro de iframes PegaGadget*) ---
OWNER_EXPECTED = "FX1213"                                       # el case owner tiene que ser exactamente este valor
WORK_TAB = 'text="Work" >> visible=true'                          # pestaña Work del caso
WORK_PANEL = "role=tabpanel[name='Work'] >> visible=true"         # contenido de Work: ahí figura el case owner
ACTIONS_MENU = "role=button[name='Actions'] >> visible=true"
REASSIGN_OPTION = "role=menuitem[name='Reassign'] >> visible=true"
PERFORM_RESEARCH_OPTION = "role=menuitem[name=/^Perform research/i] >> visible=true"  # tiene el nombre del empleado después
MESSAGE_ATTACHED_OPTIONS = (  # puede ser menuitem o botón
    "role=menuitem[name=/^MessageAttached/i] >> visible=true",
    "role=button[name=/^MessageAttached/i] >> visible=true",
)
MENU_CHECK_MS = 2000           # cuánto esperar a que aparezca una opción del menú Actions antes de decidir cuál usar
WORK_QUEUE_SELECTOR = 'internal:label="Work Queue"i'              # dropdown de la work queue destino (igual que get_by_label del codegen)
SUBMIT_BUTTON = "role=button[name='Submit'] >> visible=true"
CLOSE_BUTTON = "role=button[name='Close'] >> visible=true"
DISCARD_BUTTON = "role=button[name='Discard'] >> visible=true"    # confirma el descarte en DRY_RUN
NOTA_ADD_LINK = "role=link[name='Add'] >> visible=true"             # Add: abre el menú de notas
NOTA_ATTACH_OPTION = "role=menuitem[name='Attach A Note'] >> visible=true"
NOTA_SUBJECT = "role=textbox[name='Subject*'] >> visible=true"      # Subject: texto de la columna D o E
NOTA_BODY = "role=textbox[name='Note*'] >> visible=true"            # Note
NOTA_NOTIFY_OWNER = "role=checkbox[name='Notify Owner'] >> visible=true"  # se desmarca siempre
NOTA_PREFIJO_SUBJECT = "Alteryx - "  # el Subject es este prefijo + el texto de la columna D o E
PEGA_TIMEOUT_MS = 15000        # cuánto buscar un elemento dentro de los iframes de Pega

# --- Login ---
AUTO_SSO_CLICKS = True         # True: el script hace los clicks de SSO. Usuario, contraseña y MFA los completás vos.
SSO_LINK_NAME = "Login with SSO"
SSO_PROVIDER_NAME = "JPMorgan Chase (Default)"

# --- Abrir la basket ---
AUTO_ABRIR_BASKET = True       # True: el script abre la basket (My teams > View Queue for). False: la abrís a mano.
BASKET_MENU_ITEM_NAME = "My teams"                    # menuitem de la ventana principal (texto, sin el ícono)
BASKET_QUEUE_LABEL = "View Queue for"                 # dropdown que abre la basket como popup
BASKET_QUEUE_VALUE = "WDPCTSXWRKFX1213"               # basket a abrir (confirmado)

# --- Ejecución ---
DRY_RUN = False                # True: hace todo hasta Close y Discard, sin guardar. False: reasigna de verdad.
BROWSER_CHANNEL = "msedge"     # "chrome" o "msedge": navegador ya instalado; None: Chromium de Playwright
HEADLESS = False               # False: ves la automatización corriendo
MAXIMIZAR_VENTANA = True       # True: maximiza el navegador y la basket, para que Pega muestre todos los dropdowns
ZOOM_BASKET = 0.5             # zoom aplicado a la basket (0.5 = 50%, más filas a la vista). None o 1 para no aplicar
SCROLL_PASO_PX = 150           # cuánto baja la grilla en cada paso chico al buscar un JPV
SCROLL_ESPERA_MS = 300         # pausa después de cada paso de scroll, para que Pega renderice las filas
SCROLL_MAX_PASOS = 400         # tope de seguridad de pasos por página (el recorrido termina solo al llegar al final)
MAX_PAGINAS_BASKET = 50        # tope de seguridad de páginas por búsqueda
PAGINA_ESPERA_MS = 1000        # pausa después de cambiar de página, para que Pega cargue la grilla
SIGUIENTE_PAGINA_SELECTORES = (  # botón "página siguiente" de la grilla, probados en orden
    'role=button[name=/^(next|siguiente)/i] >> visible=true',
    '[aria-label*="Next" i] >> visible=true',
    '[title*="Next" i] >> visible=true',
)
ANTERIOR_PAGINA_SELECTORES = (  # botón "página anterior", para volver a la página 1
    'role=button[name=/^(previous|prev|anterior)/i] >> visible=true',
    '[aria-label*="Previous" i] >> visible=true',
    '[title*="Previous" i] >> visible=true',
)
STEP_PAUSE_MS = 500            # pausa breve entre pasos
PAUSE_BETWEEN_ROWS_MS = 1500   # pausa entre una fila y la siguiente
SALIDA_CSV = "resultados.csv"
INSTANCIAS = 2                       # ventanas de Edge en paralelo (se puede cambiar con --instancias N)
ESPERA_ENTRE_INSTANCIAS_MS = 15000   # pausa entre el arranque de cada ventana (evita que dos logins SSO se pisen)
LOGIN_TIMEOUT_MS = 300000            # tiempo para completar usuario, contraseña y MFA en una instancia hija

# Colores para la terminal: verde = OK, amarillo = simulado u omitido, rojo = error
RED = "\033[91m"
GREEN = "\033[92m"
YELLOW = "\033[93m"
RESET = "\033[0m"
if sys.platform == "win32":
    os.system("")  # activa los colores ANSI en la terminal de Windows

logging.basicConfig(level=logging.INFO, format="%(asctime)s  %(levelname)-7s %(message)s")
log = logging.getLogger("reasignar_pega")


class SkipRow(Exception):
    """La fila no se procesa a propósito (no es un error)."""


def to_text(value) -> str:
    """Convierte una celda de Excel a texto. Los enteros no quedan con '.0'."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip()


def contiene_valor(texto: str, valor: str) -> bool:
    """True si valor aparece como palabra completa: FX1213 no es FX12."""
    return re.search(rf"(?<![A-Za-z0-9]){re.escape(valor)}(?![A-Za-z0-9])", texto) is not None


def login_sso(page: Page) -> None:
    """Clicks de SSO. Usuario, contraseña y MFA los completa la persona."""
    page.get_by_role("link", name=SSO_LINK_NAME, exact=True).click()
    page.get_by_role("button", name=SSO_PROVIDER_NAME).click()
    page.wait_for_timeout(STEP_PAUSE_MS)


def diagnosticar_dropdowns(page: Page) -> str:
    """Lista los dropdowns (select) de cada frame con su label, para ver cómo se llaman en pantalla."""
    partes = []
    for frame in page.frames:
        try:
            labels = frame.evaluate(
                """() => [...document.querySelectorAll('select')].map(s => {
                    const l = (s.labels && s.labels[0]) ? s.labels[0].textContent : (s.getAttribute('aria-label') || s.name || s.id);
                    return (l || '').trim().slice(0, 60);
                })"""
            )
        except Exception:
            continue
        if labels:
            partes.append(f"  frame '{frame.name or 'principal'}': {labels}")
    return "\n".join(partes) or "  ningún dropdown (select) en ningún frame"


def aplicar_zoom_basket(basket: Page) -> None:
    """Achica la vista de la basket con zoom CSS, para que entren más filas y el scroll sea más corto.

    Se aplica una sola vez al cargar la basket. Si ya hiciste Ctrl + - a mano en el mismo sitio,
    el efecto se suma: en ese caso poné ZOOM_BASKET = None.
    """
    if ZOOM_BASKET is None or ZOOM_BASKET == 1:
        return
    basket.evaluate(
        "(zoom) => { document.documentElement.style.zoom = String(zoom); }",
        ZOOM_BASKET,
    )
    basket.wait_for_timeout(STEP_PAUSE_MS)


def maximizar_ventana(page: Page) -> None:
    """Maximiza la ventana del navegador donde está la página (Chromium, por CDP)."""
    if not MAXIMIZAR_VENTANA:
        return
    try:
        cdp = page.context.new_cdp_session(page)
        window = cdp.send("Browser.getWindowForTarget")
        cdp.send(
            "Browser.setWindowBounds",
            {"windowId": window["windowId"], "bounds": {"windowState": "maximized"}},
        )
    except Exception as exc:  # noqa: BLE001
        log.warning("No pude maximizar la ventana (%s). Sigo igual.", exc)


def desplazar_grillas(page: Page, pixeles=None) -> float:
    """Desplaza por código todos los contenedores con scroll de la página.

    Con pixeles=None los lleva al inicio. Devuelve cuántos píxeles se movió en total.
    Si devuelve 0, la grilla ya está al final (o no hay nada para desplazar).
    No depende de dónde está el mouse, a diferencia de la rueda.
    """
    return page.evaluate(
        """(pixeles) => {
            const contenedores = [...document.querySelectorAll('*')].filter(e => {
                const estilo = getComputedStyle(e);
                return /(auto|scroll)/.test(estilo.overflowY) && e.scrollHeight > e.clientHeight;
            });
            let movido = 0;
            for (const e of contenedores) {
                const antes = e.scrollTop;
                e.scrollTop = (pixeles === null) ? 0 : antes + pixeles;
                movido += Math.abs(e.scrollTop - antes);
            }
            const yAntes = window.scrollY;
            if (pixeles === null) { window.scrollTo(0, 0); } else { window.scrollBy(0, pixeles); }
            movido += Math.abs(window.scrollY - yAntes);
            return movido;
        }""",
        pixeles,
    )


def link_jpv_visible(basket: Page, jpv: str):
    """Devuelve el link visible del JPV en la basket, o None si no hay ninguno a la vista.

    Prefiere el link con ese nombre. Si no lo hay, usa el texto exacto visible. Busca en la
    página de la basket y en todos sus iframes, porque la grilla puede estar dentro de uno.
    """
    for frame in basket.frames:
        for selector in (f'role=link[name="{jpv}"s] >> visible=true', f'text="{jpv}" >> visible=true'):
            try:
                candidatos = frame.locator(selector)
                if candidatos.count() > 0:
                    return candidatos.first
            except Exception:  # noqa: BLE001 - un frame que se cerró o cambió no corta la búsqueda
                continue
    return None


def desplazar_todo(basket: Page, pixeles=None) -> float:
    """Aplica desplazar_grillas en la página de la basket y en todos sus iframes.

    Devuelve el movimiento total. Si devuelve 0, ninguna parte de la basket se movió.
    """
    movido = 0.0
    for frame in basket.frames:
        try:
            movido += desplazar_grillas(frame, pixeles)
        except Exception:  # noqa: BLE001
            continue
    return movido


def boton_pagina(basket: Page, selectores):
    """Devuelve el primer botón de paginación visible y habilitado, o None.

    Busca en la página de la basket y en sus iframes. Un botón deshabilitado no cuenta.
    """
    for frame in basket.frames:
        for selector in selectores:
            try:
                botones = frame.locator(selector)
                for indice in range(botones.count()):
                    boton = botones.nth(indice)
                    clase = (boton.get_attribute("class") or "").lower()
                    deshabilitado = (
                        boton.get_attribute("disabled") is not None
                        or boton.get_attribute("aria-disabled") == "true"
                        or "disabled" in clase
                    )
                    if not deshabilitado:
                        return boton
            except Exception:  # noqa: BLE001
                continue
    return None


def ir_a_siguiente_pagina(basket: Page) -> bool:
    """Pasa a la página siguiente de la grilla. Devuelve False si ya es la última."""
    boton = boton_pagina(basket, SIGUIENTE_PAGINA_SELECTORES)
    if boton is None:
        return False
    boton.click()
    basket.wait_for_timeout(PAGINA_ESPERA_MS)
    return True


def ir_a_primera_pagina(basket: Page) -> None:
    """Vuelve a la página 1 yendo hacia atrás hasta que no haya botón anterior habilitado."""
    for _ in range(MAX_PAGINAS_BASKET):
        boton = boton_pagina(basket, ANTERIOR_PAGINA_SELECTORES)
        if boton is None:
            return
        boton.click()
        basket.wait_for_timeout(PAGINA_ESPERA_MS)


def recorrer_pagina_actual(basket: Page, jpv: str):
    """Recorre la página actual de la grilla de arriba hacia abajo, en pasos chicos.

    Después de cada paso revisa si el JPV está a la vista. Para cuando la grilla ya no se mueve.
    """
    desplazar_todo(basket, None)
    basket.wait_for_timeout(SCROLL_ESPERA_MS)
    for _ in range(SCROLL_MAX_PASOS):
        link = link_o_traerlo(basket, jpv)
        if link is not None:
            return link
        movido = desplazar_todo(basket, SCROLL_PASO_PX)
        basket.wait_for_timeout(SCROLL_ESPERA_MS)
        if movido == 0:
            break  # llegó al final de la grilla de esta página
    return None


pagina_del_ultimo_jpv = None  # página donde se encontró el último JPV buscado (None si no apareció)


def buscar_jpv_en_basket(basket: Page, jpv: str):
    """Busca el link visible del JPV en toda la grilla de la basket.

    Cada búsqueda empieza en la página 1. Recorre cada página de arriba hacia abajo y, si no
    está, pasa a la página siguiente, hasta la última. Devuelve el locator del link o None.
    """
    global pagina_del_ultimo_jpv
    pagina_del_ultimo_jpv = None
    ir_a_primera_pagina(basket)
    for numero_pagina in range(1, MAX_PAGINAS_BASKET + 1):
        link = recorrer_pagina_actual(basket, jpv)
        if link is not None:
            pagina_del_ultimo_jpv = numero_pagina
            return link
        if not ir_a_siguiente_pagina(basket):
            break
    return None


def link_o_traerlo(basket: Page, jpv: str):
    """Devuelve el link visible del JPV. Si el texto existe pero está fuera de la vista, lo trae."""
    link = link_jpv_visible(basket, jpv)
    if link is not None:
        return link
    for frame in basket.frames:
        try:
            texto = frame.get_by_text(jpv, exact=True)
            if texto.count() > 0:
                try:
                    texto.first.scroll_into_view_if_needed(timeout=PEGA_TIMEOUT_MS)
                except PlaywrightTimeoutError:
                    pass
                return link_jpv_visible(basket, jpv)
        except Exception:  # noqa: BLE001
            continue
    return None


def diagnosticar_basket(basket: Page, jpv: str) -> str:
    """Guarda diagnostico_basket.txt y error_fila_basket_diagnostico.png con la estructura de la grilla.

    No guarda el contenido de las filas: solo contenedores con scroll, contadores y textos de paginación.
    """
    info = basket.evaluate(
        """() => {
            const es = [...document.querySelectorAll('*')];
            const contenedores = es.filter(e => {
                const s = getComputedStyle(e);
                return /(auto|scroll)/.test(s.overflowY) && e.scrollHeight > e.clientHeight;
            }).map(e => `${e.tagName} clase='${String(e.className).slice(0, 60)}' ` +
                        `scrollTop=${Math.round(e.scrollTop)} scrollHeight=${e.scrollHeight} ` +
                        `clientHeight=${e.clientHeight}`);
            const paginacion = es.filter(e => e.children.length === 0 &&
                /\\d+\\s*[-–]\\s*\\d+\\s*(de|of)\\s*\\d+/i.test(e.textContent || ''))
                .map(e => e.textContent.trim().slice(0, 40)).slice(0, 5);
            return {
                contenedores: contenedores,
                filas: document.querySelectorAll('[role=row], tr').length,
                iframes: document.querySelectorAll('iframe').length,
                paginacion: paginacion,
                botonesNext: document.querySelectorAll('[aria-label*="Next" i], [title*="Next" i]').length,
            };
        }"""
    )
    lineas = [
        f"Coincidencias del JPV en el DOM: {basket.get_by_text(jpv, exact=True).count()}",
        f"Coincidencias del JPV visibles: {basket.locator(f'text=\"{jpv}\" >> visible=true').count()}",
        f"Filas (role=row o tr): {info['filas']}",
        f"Iframes: {info['iframes']}",
        f"Textos de paginación: {info['paginacion'] or 'ninguno'}",
        f"Botones Next: {info['botonesNext']}",
        "Contenedores con scroll:",
        *[f"  {c}" for c in info["contenedores"]],
    ]
    lineas.append(f"Frames de la basket: {len(basket.frames)}")
    for indice, frame in enumerate(basket.frames):
        try:
            en_frame = frame.get_by_text(jpv, exact=True).count()
            filas_frame = frame.evaluate("() => document.querySelectorAll('[role=row], tr').length")
            lineas.append(f"  frame {indice} (nombre '{frame.name}'): JPV en texto={en_frame}, filas={filas_frame}")
        except Exception as error:  # noqa: BLE001
            lineas.append(f"  frame {indice}: no se pudo leer ({type(error).__name__})")
    texto = "\n".join(lineas)
    with open("diagnostico_basket.txt", "w", encoding="utf-8") as archivo:
        archivo.write(texto + "\n")
    basket.screenshot(path="error_fila_basket_diagnostico.png")
    return texto


def abrir_basket(main_page: Page) -> Page:
    """My teams > View Queue for. La basket se abre como popup y se devuelve esa página."""
    main_page.get_by_role("menuitem", name=re.compile(BASKET_MENU_ITEM_NAME)).click()
    main_page.wait_for_timeout(STEP_PAUSE_MS)
    selector = f'internal:label="{BASKET_QUEUE_LABEL}"i'
    with main_page.expect_popup() as popup_info:
        # Primero el mismo camino del codegen: el iframe PegaGadget1Ifr.
        try:
            main_page.locator('iframe[name="PegaGadget1Ifr"]').content_frame.get_by_label(
                BASKET_QUEUE_LABEL
            ).select_option(value=BASKET_QUEUE_VALUE, timeout=PEGA_TIMEOUT_MS)
        except PlaywrightTimeoutError:
            # Si Pega cambió el número del iframe, busca el dropdown en todos los frames.
            frame = buscar_frame(main_page, selector, PEGA_TIMEOUT_MS)
            if frame is None:
                main_page.screenshot(path="error_abrir_basket.png")
                raise RuntimeError(
                    f"no apareció el dropdown '{BASKET_QUEUE_LABEL}'. Dropdowns encontrados:\n"
                    + diagnosticar_dropdowns(main_page)
                    + "\nCaptura: error_abrir_basket.png"
                )
            frame.locator(selector).select_option(value=BASKET_QUEUE_VALUE)
    basket = popup_info.value
    basket.wait_for_load_state()
    maximizar_ventana(basket)
    aplicar_zoom_basket(basket)
    return basket


def normalizar(texto: str) -> str:
    """Compara textos sin distinguir mayúsculas ni espacios de más."""
    return " ".join(texto.split()).casefold()


def destino_para(lob: str, col_b: str, formato: dict):
    """Work queue destino de la fila según el formato, o None si no corresponde.

    El caso especial (solo formato anterior, y solo si está activo) exige A y B a la vez.
    Si no se cumple, rige el mapeo de la columna A.
    """
    if (
        formato["caso_especial_activo"]
        and normalizar(lob) == normalizar(CASO_ESPECIAL["lob"])
        and normalizar(col_b) == normalizar(CASO_ESPECIAL["col_b"])
    ):
        return CASO_ESPECIAL["destino"]
    for lob_mapeada, destino in formato["mapa"].items():
        if normalizar(lob) == normalizar(lob_mapeada):
            return destino
    return None


def texto_de_nota(row) -> str:
    """Texto de la nota: la primera columna de NOTA_COLUMNAS que tenga algo (D, y si D está vacía, E)."""
    for letra in NOTA_COLUMNAS:
        idx = column_index_from_string(letra) - 1
        valor = to_text(row[idx]) if idx < len(row) else ""
        if valor:
            return valor
    return ""


def read_rows(path: Path, formato: dict):
    """Devuelve [(nro_fila, lob, col_b, jpv, nota)] para cada fila del XLSX que tenga algún dato.

    col_b queda vacía si el formato no usa la columna B. nota sale de NOTA_COLUMNAS.
    """
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb[XLSX_SHEET] if XLSX_SHEET else wb.active
        idx_lob = column_index_from_string(COL_LOB) - 1
        idx_jpv = column_index_from_string(formato["col_jpv"]) - 1
        idx_b = column_index_from_string(formato["col_b"]) - 1 if formato["col_b"] else None
        first_row = 2 if XLSX_HAS_HEADER else 1
        rows = []
        for nro, row in enumerate(ws.iter_rows(min_row=first_row, values_only=True), start=first_row):
            lob = to_text(row[idx_lob]) if idx_lob < len(row) else ""
            col_b = to_text(row[idx_b]) if idx_b is not None and idx_b < len(row) else ""
            jpv = to_text(row[idx_jpv]) if idx_jpv < len(row) else ""
            nota = texto_de_nota(row)
            if lob or col_b or jpv:
                rows.append((nro, lob, col_b, jpv, nota))
        return rows
    finally:
        wb.close()


def find_basket(context: BrowserContext, main_page: Page) -> Page:
    """La basket es el popup abierto desde la ventana principal de Pega."""
    popups = [p for p in context.pages if p is not main_page and not p.is_closed()]
    if not popups:
        raise RuntimeError("No encontré la basket: abrila como popup desde View Queue for y volvé a intentar.")
    return popups[-1]


def buscar_frame(page: Page, selector: str, timeout_ms: int):
    """Busca el iframe de Pega que contiene el selector. Pega cambia el número del iframe, así que no se fija."""
    deadline = time.monotonic() + timeout_ms / 1000
    while True:
        for frame in page.frames:
            try:
                if frame.locator(selector).count() > 0:
                    return frame
            except Exception:
                continue
        if time.monotonic() >= deadline:
            return None
        page.wait_for_timeout(500)


def primera_opcion_visible(page: Page, selectores, timeout_ms: int):
    """Devuelve el primer selector de la lista que aparece en Pega, o None."""
    for selector in selectores:
        if buscar_frame(page, selector, timeout_ms) is not None:
            return selector
    return None


def clic(page: Page, selector: str, paso: str) -> None:
    """Hace click en el elemento dentro del iframe de Pega que lo contiene."""
    frame = buscar_frame(page, selector, PEGA_TIMEOUT_MS)
    if frame is None:
        raise RuntimeError(f"no apareció {paso}")
    frame.locator(selector).click()
    page.wait_for_timeout(STEP_PAUSE_MS)


def escribir(page: Page, selector: str, texto: str, paso: str) -> None:
    """Hace click en el campo dentro del iframe de Pega y escribe el texto."""
    frame = buscar_frame(page, selector, PEGA_TIMEOUT_MS)
    if frame is None:
        raise RuntimeError(f"no apareció {paso}")
    campo = frame.locator(selector)
    campo.click()
    campo.fill(texto)
    page.wait_for_timeout(STEP_PAUSE_MS)


def desmarcar(page: Page, selector: str, paso: str) -> None:
    """Desmarca la checkbox dentro del iframe de Pega."""
    frame = buscar_frame(page, selector, PEGA_TIMEOUT_MS)
    if frame is None:
        raise RuntimeError(f"no apareció {paso}")
    frame.locator(selector).uncheck()
    page.wait_for_timeout(STEP_PAUSE_MS)


def reasignar_fila(main_page: Page, basket: Page, jpv: str, destino: str, dry_run: bool, nota: str):
    """Procesa una fila. Devuelve (estado, detalle). Lanza SkipRow si la fila no corresponde."""
    # 1. Abrir el caso desde la basket: se carga en la ventana principal
    basket.bring_to_front()
    link_jpv = buscar_jpv_en_basket(basket, jpv)
    if link_jpv is None:
        diagnosticar_basket(basket, jpv)
        raise SkipRow(
            "el JPV no aparece visible en la basket, en ninguna página de la grilla. "
            "Diagnóstico en diagnostico_basket.txt"
        )
    link_jpv.click()
    main_page.bring_to_front()
    main_page.wait_for_timeout(POST_OPEN_CASE_PAUSE_MS)

    # 2. Case owner: debe ser FX1213
    # PROVISIONAL: busca el valor como palabra completa dentro del panel Work.
    # Cambiar por igualdad exacta cuando tengamos el locator del campo Case owner.
    clic(main_page, WORK_TAB, "pestaña Work")
    frame = buscar_frame(main_page, WORK_PANEL, PEGA_TIMEOUT_MS)
    if frame is None:
        raise RuntimeError("no apareció el panel Work")
    owner = frame.locator(WORK_PANEL).inner_text()
    if not contiene_valor(owner, OWNER_EXPECTED):
        raise SkipRow(f"el case owner no es {OWNER_EXPECTED}")

    # 3. Actions > Reassign. Si Reassign no está en el menú, primero Perform research.
    clic(main_page, ACTIONS_MENU, "botón Actions")
    # Mismo orden que en asignar-casos-empleados: Reassign directo, después MessageAttached,
    # y por último Perform research. En MessageAttached y Perform research, Reassign queda dentro.
    if buscar_frame(main_page, REASSIGN_OPTION, MENU_CHECK_MS) is not None:
        clic(main_page, REASSIGN_OPTION, "opción Reassign")
    else:
        message_attached = primera_opcion_visible(main_page, MESSAGE_ATTACHED_OPTIONS, MENU_CHECK_MS)
        if message_attached is not None:
            clic(main_page, message_attached, "opción MessageAttached")
            clic(main_page, REASSIGN_OPTION, "opción Reassign (dentro de MessageAttached)")
        elif buscar_frame(main_page, PERFORM_RESEARCH_OPTION, MENU_CHECK_MS) is not None:
            clic(main_page, PERFORM_RESEARCH_OPTION, "opción Perform research")
            clic(main_page, REASSIGN_OPTION, "opción Reassign (dentro de Perform research)")
        else:
            raise RuntimeError("no apareció Reassign, MessageAttached ni Perform research en el menú Actions")

    # 4. Work queue destino según LOB
    frame = buscar_frame(main_page, WORK_QUEUE_SELECTOR, PEGA_TIMEOUT_MS)
    if frame is None:
        raise RuntimeError("no apareció el dropdown Work Queue")
    try:
        frame.locator(WORK_QUEUE_SELECTOR).select_option(value=destino)
    except Exception as error:
        # Muestra qué opciones tiene el dropdown, para comparar con el value configurado.
        opciones = frame.locator(WORK_QUEUE_SELECTOR).evaluate(
            "s => [...s.options].map(o => o.value + ' | ' + o.text.trim())"
        )
        raise RuntimeError(
            f"no pude elegir {destino} en Work Queue. Opciones del dropdown: {opciones}"
        ) from error
    main_page.wait_for_timeout(STEP_PAUSE_MS)

    # 5. Guardar y cerrar (o descartar en DRY_RUN). En DRY_RUN no hay Submit, así que no se agrega nota.
    if dry_run:
        clic(main_page, CLOSE_BUTTON, "botón Close")
        clic(main_page, DISCARD_BUTTON, "botón Discard")
        return "SIMULADO", f"Destino {destino}"
    clic(main_page, SUBMIT_BUTTON, "botón Submit")
    if not nota:
        clic(main_page, CLOSE_BUTTON, "botón Close")
        return "OK", f"Reasignado a {destino} (sin nota: columnas D y E vacías)"

    # 6. Nota: Add > Attach a note > Subject (texto de D o E) > Note > Submit > Close
    clic(main_page, NOTA_ADD_LINK, "link Add")
    clic(main_page, NOTA_ATTACH_OPTION, "opción Attach A Note")
    texto_nota = NOTA_PREFIJO_SUBJECT + nota  # Subject y Note llevan el mismo texto
    escribir(main_page, NOTA_SUBJECT, texto_nota, "campo Subject de la nota")
    escribir(main_page, NOTA_BODY, texto_nota, "campo Note")
    desmarcar(main_page, NOTA_NOTIFY_OWNER, "checkbox Notify Owner")
    clic(main_page, SUBMIT_BUTTON, "botón Submit de la nota")
    clic(main_page, CLOSE_BUTTON, "botón Close")
    return "OK", f"Reasignado a {destino} con nota"


def imprimir(fila, lob, jpv, estado, detalle):
    color = {"OK": GREEN, "ERROR": RED}.get(estado, YELLOW)
    print(f"{color}{estado} - fila {fila}: JPV {jpv} (LOB {lob}) {detalle}{RESET}")


def abrir_sesion(p, instancia_hija: bool = False):
    """Abre el navegador, hace el login y deja lista la basket. Devuelve (browser, main_page, basket).

    En una instancia hija no hay terminal para el Enter: espera a que aparezca el menú de Pega.
    """
    args = ["--start-maximized"] if MAXIMIZAR_VENTANA else []
    browser = p.chromium.launch(channel=BROWSER_CHANNEL, headless=HEADLESS, args=args)
    # no_viewport: la página usa el tamaño real de la ventana, así que queda maximizada
    context = browser.new_context(no_viewport=MAXIMIZAR_VENTANA)
    main_page = context.new_page()
    main_page.goto(APP_URL)
    if AUTO_SSO_CLICKS:
        login_sso(main_page)

    if AUTO_ABRIR_BASKET:
        if instancia_hija:
            log.info("Completá usuario, contraseña y MFA en la ventana de esta instancia. El script sigue solo cuando aparezca Pega.")
            main_page.get_by_role("menuitem", name=re.compile(BASKET_MENU_ITEM_NAME)).wait_for(
                state="visible", timeout=LOGIN_TIMEOUT_MS)
        else:
            input("Completá usuario, contraseña y MFA. Cuando se vea Pega, presioná Enter acá... ")
        basket = abrir_basket(main_page)
    else:
        input("Completá usuario, contraseña y MFA, abrí la basket desde 'View Queue for' (popup) y después presioná Enter acá... ")
        basket = find_basket(context, main_page)
        maximizar_ventana(basket)
        aplicar_zoom_basket(basket)
    return browser, main_page, basket


def buscar_solo(jpv: str) -> None:
    """Modo prueba: busca el JPV en toda la basket. No hace clic en el caso ni reasigna nada."""
    with sync_playwright() as p:
        browser, _main_page, basket = abrir_sesion(p)
        try:
            link = buscar_jpv_en_basket(basket, jpv)
            if link is None:
                diagnosticar_basket(basket, jpv)
                print(f"NO ENCONTRADO: {jpv} no está en ninguna página de la basket. Diagnóstico en diagnostico_basket.txt")
            else:
                print(f"ENCONTRADO: {jpv} está en la página {pagina_del_ultimo_jpv}. No se hizo clic ni se reasignó nada.")
        finally:
            browser.close()


def resolver_xlsx(archivo, formato_pedido):
    """Devuelve (ruta, nombre_de_formato). Ruta None si no hay ninguna configurada."""
    if archivo in FORMATOS:
        ruta = XLSX_RUTAS.get(archivo)
        return (Path(ruta) if ruta else None), archivo
    formato = formato_pedido or FORMATO_DEFAULT
    if archivo:
        return Path(archivo), formato
    return (Path(XLSX_RUTA) if XLSX_RUTA else None), formato


def procesar_filas(rows: list, formato: dict, resultados: list, instancia_hija: bool = False) -> None:
    """Abre un navegador, hace el login y reasigna las filas. Agrega cada resultado a `resultados`."""
    with sync_playwright() as p:
        browser, main_page, basket = abrir_sesion(p, instancia_hija)
        try:
            for idx, (nro, lob, col_b, jpv, nota) in enumerate(rows):
                if basket.is_closed():
                    log.error("La basket se cerró. Se marcan las filas restantes como NO PROCESADA.")
                    for nro_r, lob_r, col_b_r, jpv_r, _nota in rows[idx:]:
                        resultados.append((nro_r, lob_r, jpv_r, "", "NO PROCESADA", "La basket se cerró"))
                    break

                destino = destino_para(lob, col_b, formato)
                if not jpv:
                    resultados.append((nro, lob, jpv, "", "OMITIDA", "JPV vacío"))
                    imprimir(nro, lob, jpv, "OMITIDA", "JPV vacío")
                    continue
                if destino is None:
                    detalle = f"sin work queue: A='{lob}', B='{col_b}'"
                    resultados.append((nro, lob, jpv, "", "OMITIDA", detalle))
                    imprimir(nro, lob, jpv, "OMITIDA", detalle)
                    continue

                try:
                    estado, detalle = reasignar_fila(main_page, basket, jpv, destino, DRY_RUN, nota)
                except SkipRow as e:
                    estado, detalle = "OMITIDA", str(e)
                except Exception as e:
                    estado, detalle = "ERROR", str(e).splitlines()[0][:200]
                    try:
                        main_page.screenshot(path=f"error_fila_{nro}.png")
                    except Exception:
                        pass

                resultados.append((nro, lob, jpv, destino, estado, detalle))
                imprimir(nro, lob, jpv, estado, detalle)
                main_page.wait_for_timeout(PAUSE_BETWEEN_ROWS_MS)
        finally:
            browser.close()


def guardar_resultados(resultados: list, destino: Path) -> None:
    """Escribe el CSV de resultados. Se llama también si la corrida se corta a mitad."""
    with destino.open("w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["fila_excel", "LOB", "JPV", "work_queue_destino", "estado", "detalle"])
        w.writerows(resultados)


def mostrar_resumen(resultados: list) -> None:
    total = {}
    for r in resultados:
        total[r[4]] = total.get(r[4], 0) + 1
    log.info("Resumen: %s. Detalle en %s", total, SALIDA_CSV)


def tramo_de_filas(rows: list, parte: int, instancias: int) -> list:
    """Parte contigua número `parte` (1 a instancias) de las filas. Todas las instancias calculan lo mismo."""
    n = len(rows)
    return rows[(parte - 1) * n // instancias: parte * n // instancias]


def unir_resultados(lanzadas: list) -> None:
    """Junta los resultados_parteK.csv en resultados.csv y muestra el resumen."""
    filas, faltan = [], []
    for k in lanzadas:
        parte = Path(f"resultados_parte{k}.csv")
        if not parte.exists():
            faltan.append(k)
            continue
        with parte.open(newline="", encoding="utf-8-sig") as f:
            lector = csv.reader(f)
            next(lector, None)  # encabezado
            filas.extend(tuple(fila) for fila in lector if fila)
        parte.unlink()
    if faltan:
        log.error(f"{RED}Faltan los resultados de la(s) instancia(s): %s{RESET}", ", ".join(map(str, faltan)))
    guardar_resultados(filas, Path(SALIDA_CSV))
    mostrar_resumen(filas)


def lanzar_instancias(ruta: Path, formato_nombre: str, rows: list, instancias: int) -> None:
    """Lanza una instancia del script por cada tramo, con una pausa entre arranques, y después une los resultados."""
    script = Path(__file__).resolve()
    procesos, lanzadas = [], []
    try:
        for k in range(1, instancias + 1):
            tramo = tramo_de_filas(rows, k, instancias)
            if not tramo:
                continue
            if lanzadas:
                time.sleep(ESPERA_ENTRE_INSTANCIAS_MS / 1000)
            log.info("Lanzando instancia %d de %d: %d filas (de la fila %s a la %s)",
                     k, instancias, len(tramo), tramo[0][0], tramo[-1][0])
            procesos.append(subprocess.Popen([
                sys.executable, str(script), str(ruta), "--formato", formato_nombre,
                "--parte", str(k), "--instancias", str(instancias),
            ]))
            lanzadas.append(k)
        for proceso in procesos:
            proceso.wait()
    except KeyboardInterrupt:
        log.error(f"{RED}Interrumpido. Se cierran las instancias.{RESET}")
        for proceso in procesos:
            proceso.terminate()
        for proceso in procesos:
            proceso.wait()
    finally:
        unir_resultados(lanzadas)


def main():
    parser = argparse.ArgumentParser(description="Reasigna casos de Pega a la work queue según la LOB, desde un XLSX.")
    parser.add_argument("archivo", nargs="?",
                        help="'anterior', 'nuevo' o la ruta de un .xlsx. Sin valor, usa XLSX_RUTA.")
    parser.add_argument("--formato", choices=list(FORMATOS),
                        help="formato del XLSX cuando se pasa una ruta (si no, FORMATO_DEFAULT)")
    parser.add_argument("--buscar", metavar="JPV",
                        help="prueba: solo busca el JPV en la basket, no reasigna nada")
    parser.add_argument("--instancias", type=int, default=INSTANCIAS,
                        help=f"ventanas de Edge en paralelo (por defecto {INSTANCIAS})")
    parser.add_argument("--parte", type=int, help="uso interno: número de la instancia hija")
    args = parser.parse_args()

    if args.buscar:
        buscar_solo(args.buscar)
        return
    if args.instancias < 1:
        sys.exit("--instancias tiene que ser 1 o más")

    inicio = time.monotonic()
    ruta, formato_nombre = resolver_xlsx(args.archivo, args.formato)
    formato = FORMATOS[formato_nombre]
    if ruta is None:
        print(f"Falta la ruta del XLSX. Completá XLSX_RUTAS['{formato_nombre}'] en config_local.py, o pasala como argumento.")
        sys.exit(1)
    if not ruta.exists():
        print(f"No encuentro el XLSX: {ruta}")
        print("Revisá la ruta en config_local.py y que la carpeta de red esté conectada.")
        sys.exit(1)

    rows = read_rows(ruta, formato)
    log.info("Formato: %s. Filas a procesar: %d (DRY_RUN=%s)", formato_nombre, len(rows), DRY_RUN)
    if not rows:
        return

    if args.parte:  # instancia hija: procesa su tramo y deja su propio CSV
        for handler in logging.getLogger().handlers:
            handler.setFormatter(logging.Formatter(f"%(asctime)s  %(levelname)-7s [parte {args.parte}] %(message)s"))
        tramo = tramo_de_filas(rows, args.parte, args.instancias)
        if not tramo:
            return
        resultados = []
        try:
            procesar_filas(tramo, formato, resultados, instancia_hija=True)
        finally:
            guardar_resultados(resultados, Path(f"resultados_parte{args.parte}.csv"))
        return

    instancias = args.instancias
    if instancias > 1 and not AUTO_ABRIR_BASKET:
        log.warning("AUTO_ABRIR_BASKET es False: la basket se abre a mano, así que se corre con 1 instancia.")
        instancias = 1
    instancias = min(instancias, len(rows))

    if instancias == 1:
        resultados = []
        try:
            procesar_filas(rows, formato, resultados)
        finally:
            guardar_resultados(resultados, Path(SALIDA_CSV))
            mostrar_resumen(resultados)
    else:
        log.info("Multiinstancias: %d ventanas de Edge en paralelo", instancias)
        lanzar_instancias(ruta, formato_nombre, rows, instancias)

    horas, resto = divmod(int(round(time.monotonic() - inicio)), 3600)
    minutos, segundos = divmod(resto, 60)
    log.info("Tiempo total de ejecución: %02d:%02d:%02d", horas, minutos, segundos)


if __name__ == "__main__":
    main()
