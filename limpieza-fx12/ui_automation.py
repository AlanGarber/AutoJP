#!/usr/bin/env python3
"""
Limpia la basket FX12 de Pega, caso a caso. Corre en dos fases:

FASE 1 - reasignar a personas (basket sin filtro), para cada JPV de la basket:
  1. Lee el work type de la fila. Si es Return of funds, no se toca.
  2. Busca el JPV en la primera hoja del Excel de reasignación (JPV en columna B, owner en columna A).
     Si no está, o no tiene owner, o el owner no está en el listado de nombres, no se toca.
  3. Si pasa todo, abre el caso y lo reasigna al owner (Actions > Reassign > dropdown "operator").

FASE 2 - limpieza (basket filtrada por Miscellaneous), para cada JPV que quedó en la basket:
  1. Si el work type es Return of funds, no se toca.
  2. Abre el caso y busca PAYPAL en la pestaña Overview (contiene, sin distinguir mayúsculas).
     Si no aparece, el caso se saltea sin tocarlo.
  3. Si aparece PAYPAL: Actions > Change case type > "Beneficiary Claims Non-Receipt" > Submit.
     Después Actions > Reassign (o MessageAttached > Reassign), elige la work queue FXACH y Submit y Close.
     Si Actions no tiene Change case type, reasigna directo a FXACH.

Antes de empezar, el script hace los clicks de SSO. Usuario, contraseña y MFA los completás vos.
Cuando aparezca Pega, abre la basket FX12, la maximiza y sigue solo.

Uso:
    python ui_automation.py               (recorre toda la basket en las dos fases)
    python ui_automation.py --limite 1    (procesa como máximo N casos por fase, para probar)

Genera resultados.csv y una captura (error_fila_<fase>_N.png) por cada caso que falle.
"""

import argparse
import csv
import logging
import os
import re
import sys
import time
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string
from playwright.sync_api import Page, sync_playwright
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError

# =====================================================================
# CONFIGURACIÓN: los selectores marcados PLACEHOLDER todavía no se confirmaron con codegen.
# Tip: `playwright codegen --channel msedge <URL>` graba los clicks y devuelve selectores.
# =====================================================================
APP_URL = "https://TU-APP-PEGA"
RUTA_EXCEL_REASIGNACION = None
try:
    # URL y ruta del Excel, en config_local.py (ver config_local.example.py). No se sube al repo.
    import config_local as _config_local

    APP_URL = _config_local.APP_URL
    RUTA_EXCEL_REASIGNACION = getattr(_config_local, "RUTA_EXCEL_REASIGNACION", None)
except ImportError:
    pass

# --- Basket ---
BASKET_MENU_ITEM_NAME = "My teams"                    # menuitem de la ventana principal (texto, sin el ícono)
BASKET_QUEUE_LABEL = "View Queue for"                 # dropdown que abre la basket como popup
BASKET_QUEUE_VALUE = "WDPCTSTWRKFX12"                 # basket FX12 (confirmado 2026-12-09)
PATRON_JPV = r"^JPV\d+-\d+$"                          # forma del JPV en la grilla (según codegen)
CELDA_JPV = 'td[data-attribute-name="ID"]'            # celda del JPV en la grilla (según el HTML de la fila)
CELDA_WORK_TYPE = 'td[data-attribute-name="Work Type"]'  # celda del work type, en la misma fila que el JPV
POST_OPEN_CASE_PAUSE_MS = 2000                        # espera a que el caso cargue en la ventana principal

# --- Filtro de la basket (se aplica después de la fase de reasignar) ---
# Los selectores vienen del codegen. FILTRO_ICONO_INDEX depende del orden de las columnas de la grilla.
FILTRO_ICONO_SELECTOR = (
    ".wk > .harnessBody > #PEGA_HARNESS > form > #HARNESS_CONTENT > .workarea-view-scroll-wrapper"
    " > .workarea-view-content > #RULE_KEY > div:nth-child(2) > div > .flex.content.layout-content-display_no_spacing"
    " > .content-item.content-layout.item-2 > #EXPAND-OUTERFRAME > tbody > tr > td > #PEGA_GRID1 > #PEGA_GRID_SKIN"
    " > #PEGA_GRID_CONTENT > #gridLayoutTable > tbody > tr > td:nth-child(2) > #gridBody_right > #bodyTbl_right"
    " > tbody > tr > #a1 > .oflowDiv > span > #pui_filter"
)
FILTRO_ICONO_INDEX = 7
FILTRO_VALOR = "Miscellaneous"                        # checkbox del popup del filtro
FILTRO_OK_SELECTOR = '[data-test-id="filterPopupOkButton"]'

# --- Regla: work type que no se toca (ni se reasigna ni se limpia) ---
WORK_TYPE_EXCLUIDO = "return of funds"

# --- Fase 1: reasignar a personas ---
RUTA_LISTADO = Path(__file__).resolve().parent.parent / "asignar-casos-empleados" / "listado_nombres.txt"  # el mismo que usa asignar-casos-empleados
COL_OWNER = "A"                                       # columna con el owner en el Excel de reasignación
COL_JPV = "B"                                         # columna con el JPV en el Excel de reasignación
OPERATOR_LABEL = "operator"                           # dropdown del reassign donde se elige la persona
# Nombres del Excel que no coinciden con el dropdown de la app: {nombre_en_excel: nombre_en_app}
NAME_ALIASES = {
    "Iara Mañani": "Iara Belen Manani",
    "Luciana Scarone": "Luciana Veronica Scarone",
}

# --- Caso (ventana principal, dentro de iframes PegaGadget*) ---
TAB_OVERVIEW = 'text="Overview" >> visible=true'      # pestaña Overview del caso. PLACEHOLDER: confirmar con codegen
OVERVIEW_PANEL = "role=tabpanel[name='Overview'] >> visible=true"  # contenido de Overview. PLACEHOLDER: confirmar con codegen
TEXTO_BUSCADO = "PAYPAL"                              # texto que tiene que aparecer en la pestaña Overview
TEXTO_SIN_MAYUSCULAS = True                           # True: "paypal", "PayPal" también cuentan
CASE_TYPE_DESTINO_NOMBRE = "Beneficiary Claims Non-Receipt"        # solo para los mensajes
CASE_TYPE_DESTINO_VALUE = "JPM-Work-Shared-WDPC-Exp-BCNR"          # VALUE de la opción en el dropdown (confirmado 2026-12-09)
WORK_QUEUE_DESTINO = "WDPCTSXWRKFXACH"                             # work queue FXACH (confirmado 2026-12-09)

ACTIONS_MENU = "role=button[name='Actions'] >> visible=true"
CHANGE_CASE_TYPE_OPTION = "role=menuitem[name='Change case type'] >> visible=true"
NEW_CASE_TYPE_SELECTOR = 'internal:label="Select New Case Type"i'  # dropdown del nuevo tipo
REASSIGN_OPTION = "role=menuitem[name='Reassign'] >> visible=true"
MESSAGE_ATTACHED_OPTIONS = (  # puede ser menuitem o botón
    "role=menuitem[name=/^MessageAttached/i] >> visible=true",
    "role=button[name=/^MessageAttached/i] >> visible=true",
)
WORK_QUEUE_SELECTOR = 'internal:label="Work Queue"i'  # dropdown de la work queue destino
SUBMIT_BUTTON = "role=button[name='Submit'] >> visible=true"
CLOSE_BUTTON = "role=button[name='Close'] >> visible=true"
MENU_CHECK_MS = 2000                                  # cuánto esperar a que aparezca una opción del menú Actions
PEGA_TIMEOUT_MS = 15000                               # cuánto buscar un elemento dentro de los iframes de Pega

# --- Login ---
AUTO_SSO_CLICKS = True                                # True: el script hace los clicks de SSO
SSO_LINK_NAME = "Login with SSO"
SSO_PROVIDER_NAME = "JPMorgan Chase (Default)"
LOGIN_TIMEOUT_MS = 300000                             # tiempo para completar usuario, contraseña y MFA (5 min)

# --- Ejecución ---
BROWSER_CHANNEL = "msedge"                            # navegador ya instalado: "msedge", "chrome" o None (Chromium de Playwright)
HEADLESS = False                                      # False: ves la automatización corriendo
MAXIMIZAR_VENTANA = True                              # True: maximiza el navegador y la basket
ZOOM_BASKET = 0.5                                     # zoom de la basket (0.5 = 50%). None o 1 para no aplicar
SCROLL_PASO_PX = 150                                  # cuánto baja la grilla en cada paso chico al buscar un JPV
SCROLL_ESPERA_MS = 300                                # pausa después de cada paso de scroll
SCROLL_MAX_PASOS = 400                                # tope de seguridad de pasos por página
MAX_PAGINAS_BASKET = 50                               # tope de seguridad de páginas
PAGINA_ESPERA_MS = 1000                               # pausa después de cambiar de página
SIGUIENTE_PAGINA_SELECTORES = (
    'role=button[name=/^(next|siguiente)/i] >> visible=true',
    '[aria-label*="Next" i] >> visible=true',
    '[title*="Next" i] >> visible=true',
)
ANTERIOR_PAGINA_SELECTORES = (
    'role=button[name=/^(previous|prev|anterior)/i] >> visible=true',
    '[aria-label*="Previous" i] >> visible=true',
    '[title*="Previous" i] >> visible=true',
)
STEP_PAUSE_MS = 500                                   # pausa breve entre pasos
PAUSE_BETWEEN_CASES_MS = 1500                         # pausa entre un caso y el siguiente
MAX_CASOS = 5000                                      # tope de seguridad de casos por fase
SALIDA_CSV = "resultados.csv"

# Colores para la terminal: verde = OK, amarillo = omitido, rojo = error
RED = "\033[91m"
GREEN = "\033[92m"
YELLOW = "\033[93m"
RESET = "\033[0m"
if sys.platform == "win32":
    os.system("")  # activa los colores ANSI en la terminal de Windows

logging.basicConfig(level=logging.INFO, format="%(asctime)s  %(levelname)-7s %(message)s")
log = logging.getLogger("limpieza_fx12")


class SkipCase(Exception):
    """El caso no se procesa a propósito (no es un error)."""


def to_text(value) -> str:
    """Convierte una celda de Excel a texto. Los enteros no quedan con '.0'."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip()


def normalizar(texto: str) -> str:
    """Texto sin espacios de más y sin distinguir mayúsculas."""
    return " ".join((texto or "").split()).casefold()


def contiene_texto(texto: str, buscado: str) -> bool:
    """True si buscado aparece en texto. Sin distinguir mayúsculas si TEXTO_SIN_MAYUSCULAS."""
    if TEXTO_SIN_MAYUSCULAS:
        return buscado.casefold() in texto.casefold()
    return buscado in texto


def es_return_of_funds(tipo: str) -> bool:
    return normalizar(tipo) == normalizar(WORK_TYPE_EXCLUIDO)


def cargar_listado() -> set:
    """Nombres del listado (un nombre por línea, en la ortografía de la app). Líneas vacías y # se ignoran."""
    if not RUTA_LISTADO.exists():
        sys.exit(f"Falta el listado de nombres: {RUTA_LISTADO}")
    nombres = set()
    for linea in RUTA_LISTADO.read_text(encoding="utf-8").splitlines():
        linea = linea.strip()
        if linea and not linea.startswith("#"):
            nombres.add(linea)
    log.info("Listado de nombres: %d nombres", len(nombres))
    return nombres


def cargar_owners() -> dict:
    """Lee la primera hoja del Excel de reasignación. Devuelve {JPV: owner}. Si un JPV se repite, vale la primera fila."""
    if not RUTA_EXCEL_REASIGNACION:
        sys.exit("Falta RUTA_EXCEL_REASIGNACION en config_local.py")
    ruta = Path(RUTA_EXCEL_REASIGNACION)
    if not ruta.exists():
        sys.exit(f"No encuentro el Excel de reasignación: {ruta}")
    idx_owner = column_index_from_string(COL_OWNER) - 1
    idx_jpv = column_index_from_string(COL_JPV) - 1
    wb = load_workbook(ruta, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        owners = {}
        for fila in ws.iter_rows(min_row=2, values_only=True):
            jpv = to_text(fila[idx_jpv]) if len(fila) > idx_jpv else ""
            owner = to_text(fila[idx_owner]) if len(fila) > idx_owner else ""
            if jpv and jpv not in owners:
                owners[jpv] = owner
    finally:
        wb.close()
    log.info("Excel de reasignación: %d JPV", len(owners))
    return owners


def login_sso(page: Page) -> None:
    """Clicks de SSO. Usuario, contraseña y MFA los completa la persona."""
    page.get_by_role("link", name=SSO_LINK_NAME, exact=True).click()
    page.get_by_role("button", name=SSO_PROVIDER_NAME).click()
    page.wait_for_timeout(STEP_PAUSE_MS)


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


def aplicar_zoom_basket(basket: Page) -> None:
    """Achica la vista de la basket con zoom CSS, para que entren más filas."""
    if ZOOM_BASKET is None or ZOOM_BASKET == 1:
        return
    basket.evaluate(
        "(zoom) => { document.documentElement.style.zoom = String(zoom); }",
        ZOOM_BASKET,
    )
    basket.wait_for_timeout(STEP_PAUSE_MS)


def desplazar_grillas(page, pixeles=None) -> float:
    """Desplaza por código los contenedores con scroll de la página. pixeles=None los lleva al inicio.

    Devuelve cuántos píxeles se movió. Si devuelve 0, la grilla ya está al final.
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


def desplazar_todo(basket: Page, pixeles=None) -> float:
    """Aplica desplazar_grillas en la página de la basket y en todos sus iframes."""
    movido = 0.0
    for frame in basket.frames:
        try:
            movido += desplazar_grillas(frame, pixeles)
        except Exception:  # noqa: BLE001
            continue
    return movido


def boton_pagina(basket: Page, selectores):
    """Primer botón de paginación visible y habilitado, o None."""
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
    """Pasa a la página siguiente. Devuelve False si ya es la última."""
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


def primer_jpv_no_procesado(basket: Page, procesados: set):
    """Devuelve (jpv, elemento) del primer caso visible de la página actual que no se procesó, o None.

    El JPV está en la celda de ID de cada fila de la grilla (en la página o en sus iframes).
    """
    patron = re.compile(PATRON_JPV)
    for frame in basket.frames:
        try:
            celdas = frame.locator(CELDA_JPV)
            for indice in range(celdas.count()):
                celda = celdas.nth(indice)
                jpv = (celda.text_content() or "").strip()
                if patron.match(jpv) and jpv not in procesados and celda.is_visible():
                    return jpv, celda.locator("div").first
        except Exception:  # noqa: BLE001 - un frame que cambió no corta la búsqueda
            continue
    return None


def siguiente_caso(basket: Page, procesados: set):
    """Recorre la basket desde la página 1 y devuelve (jpv, elemento) del primer caso no procesado.

    Baja la grilla en pasos chicos y pasa de página hasta la última. Devuelve None si no quedan casos.
    """
    ir_a_primera_pagina(basket)
    for _ in range(MAX_PAGINAS_BASKET):
        desplazar_todo(basket, None)
        basket.wait_for_timeout(SCROLL_ESPERA_MS)
        for _ in range(SCROLL_MAX_PASOS):
            encontrado = primer_jpv_no_procesado(basket, procesados)
            if encontrado is not None:
                return encontrado
            movido = desplazar_todo(basket, SCROLL_PASO_PX)
            basket.wait_for_timeout(SCROLL_ESPERA_MS)
            if movido == 0:
                break  # llegó al final de la grilla de esta página
        if not ir_a_siguiente_pagina(basket):
            break
    return None


def tipo_de_trabajo(elemento) -> str:
    """Work type de la fila del elemento (la celda Work Type está en el mismo tr que el JPV)."""
    fila = elemento.locator("xpath=ancestor::tr[1]")
    return (fila.locator(CELDA_WORK_TYPE).first.text_content() or "").strip()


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


def valor_opcion(select, nombre: str) -> str:
    """Value de la opción del dropdown cuyo texto es el nombre, sin distinguir mayúsculas ni espacios de más."""
    patron = re.compile(r"^\s*" + r"\s+".join(re.escape(p) for p in nombre.split()) + r"\s*$", re.IGNORECASE)
    opcion = select.locator("option").filter(has_text=patron).first
    try:
        opcion.wait_for(state="attached", timeout=PEGA_TIMEOUT_MS)
    except PlaywrightTimeoutError:
        primeras = select.evaluate("s => Array.from(s.options).map(o => o.textContent.trim()).slice(0, 10)")
        raise ValueError(f"no encontré '{nombre}' en el dropdown (primeras opciones: {primeras})")
    return opcion.get_attribute("value") or opcion.text_content().strip()


def abrir_basket(main_page: Page) -> Page:
    """My teams > View Queue for. La basket se abre como popup: la maximiza y le aplica el zoom."""
    main_page.get_by_role("menuitem", name=re.compile(BASKET_MENU_ITEM_NAME)).click()
    main_page.wait_for_timeout(STEP_PAUSE_MS)
    selector = f'internal:label="{BASKET_QUEUE_LABEL}"i'
    with main_page.expect_popup() as popup_info:
        frame = buscar_frame(main_page, selector, PEGA_TIMEOUT_MS)
        if frame is None:
            main_page.screenshot(path="error_abrir_basket.png")
            raise RuntimeError(
                f"no apareció el dropdown '{BASKET_QUEUE_LABEL}'. Captura: error_abrir_basket.png"
            )
        frame.locator(selector).select_option(value=BASKET_QUEUE_VALUE)
    basket = popup_info.value
    basket.wait_for_load_state()
    maximizar_ventana(basket)
    aplicar_zoom_basket(basket)
    return basket


def aplicar_filtro_miscellaneous(basket: Page) -> None:
    """Filtra la basket por Miscellaneous: abre el filtro, marca el checkbox y confirma con OK."""
    basket.locator(FILTRO_ICONO_SELECTOR).nth(FILTRO_ICONO_INDEX).click()
    basket.wait_for_timeout(STEP_PAUSE_MS)
    basket.get_by_role("checkbox", name=FILTRO_VALOR).check()
    basket.locator(FILTRO_OK_SELECTOR).click()
    basket.wait_for_timeout(PAGINA_ESPERA_MS)


def abrir_sesion(p):
    """Abre el navegador, hace el login y abre la basket FX12. Devuelve (browser, main_page, basket)."""
    args = ["--start-maximized"] if MAXIMIZAR_VENTANA else []
    browser = p.chromium.launch(channel=BROWSER_CHANNEL, headless=HEADLESS, args=args)
    context = browser.new_context(no_viewport=MAXIMIZAR_VENTANA)
    main_page = context.new_page()
    main_page.goto(APP_URL)
    if AUTO_SSO_CLICKS:
        login_sso(main_page)
    log.info("Completá usuario, contraseña y MFA en el navegador. El script sigue solo cuando aparezca Pega.")
    main_page.get_by_role("menuitem", name=re.compile(BASKET_MENU_ITEM_NAME)).wait_for(
        state="visible", timeout=LOGIN_TIMEOUT_MS)
    basket = abrir_basket(main_page)
    return browser, main_page, basket


def diagnosticar_basket(basket: Page) -> None:
    """Muestra qué ve el script en la basket cuando no encuentra JPV. Sirve para depurar."""
    for indice, frame in enumerate(basket.frames):
        try:
            celdas = frame.locator(CELDA_JPV).count()
            log.info("Frame %d: celdas de JPV (%s)=%d", indice, CELDA_JPV, celdas)
        except Exception as error:  # noqa: BLE001
            log.info("Frame %d: no pude leerlo (%s)", indice, error)
    try:
        basket.screenshot(path="diagnostico_basket.png")
        log.info("Captura de la basket guardada en diagnostico_basket.png")
    except Exception as error:  # noqa: BLE001
        log.info("No pude guardar la captura de la basket (%s)", error)


def reasignar_a_persona(main_page: Page, elemento, owner: str) -> None:
    """Abre el caso y lo reasigna a la persona del dropdown "operator". Submit y Close al final."""
    elemento.click()
    main_page.bring_to_front()
    main_page.wait_for_timeout(POST_OPEN_CASE_PAUSE_MS)

    clic(main_page, ACTIONS_MENU, "botón Actions")
    if buscar_frame(main_page, REASSIGN_OPTION, MENU_CHECK_MS) is None:
        # Reassign está dentro de MessageAttached: se pasa el mouse para abrir el submenú; si no abre, se clickea.
        message = primera_opcion_visible(main_page, MESSAGE_ATTACHED_OPTIONS, MENU_CHECK_MS)
        if message is None:
            raise RuntimeError("no apareció Reassign ni MessageAttached en el menú Actions")
        frame = buscar_frame(main_page, message, PEGA_TIMEOUT_MS)
        frame.locator(message).hover()
        main_page.wait_for_timeout(STEP_PAUSE_MS)
        if buscar_frame(main_page, REASSIGN_OPTION, MENU_CHECK_MS) is None:
            frame.locator(message).click()
            main_page.wait_for_timeout(STEP_PAUSE_MS)
            if buscar_frame(main_page, REASSIGN_OPTION, MENU_CHECK_MS) is None:
                raise RuntimeError("no apareció Reassign dentro de MessageAttached, ni con hover ni con click")
    clic(main_page, REASSIGN_OPTION, "opción Reassign")

    frame = buscar_frame(main_page, f'internal:label="{OPERATOR_LABEL}"i', PEGA_TIMEOUT_MS)
    if frame is None:
        raise RuntimeError(f"no apareció el dropdown '{OPERATOR_LABEL}'")
    operador = frame.get_by_label(OPERATOR_LABEL)
    operador.select_option(value=valor_opcion(operador, owner))
    main_page.wait_for_timeout(STEP_PAUSE_MS)

    clic(main_page, SUBMIT_BUTTON, "botón Submit (reasignación a persona)")
    clic(main_page, CLOSE_BUTTON, "botón Close")


def accion_reasignar(main_page: Page, elemento, jpv: str, owners: dict, listado: set):
    """Fase 1: reasigna el caso al owner del Excel, si corresponde. Lanza SkipCase si no se toca."""
    if es_return_of_funds(tipo_de_trabajo(elemento)):
        raise SkipCase("Return of funds: no se reasigna")
    if jpv not in owners:
        raise SkipCase("no está en el Excel de reasignación")
    owner = NAME_ALIASES.get(owners[jpv], owners[jpv]).strip()
    if not owner:
        raise SkipCase("sin owner en el Excel")
    if owner not in listado:
        raise SkipCase(f"el owner no está en el listado de nombres ({owner})")
    reasignar_a_persona(main_page, elemento, owner)
    return "OK", f"reasignado a {owner}"


def procesar_caso(main_page: Page, elemento):
    """Fase 2: regla PAYPAL sobre un caso abierto desde la basket. Devuelve (estado, detalle). Lanza SkipCase si no tiene PAYPAL."""
    elemento.click()
    main_page.bring_to_front()
    main_page.wait_for_timeout(POST_OPEN_CASE_PAUSE_MS)

    # 1. El texto tiene que estar en la pestaña Overview
    clic(main_page, TAB_OVERVIEW, "pestaña Overview")
    frame = buscar_frame(main_page, OVERVIEW_PANEL, PEGA_TIMEOUT_MS)
    if frame is None:
        raise RuntimeError("no apareció el panel Overview")
    texto = frame.locator(OVERVIEW_PANEL).inner_text()
    if not contiene_texto(texto, TEXTO_BUSCADO):
        raise SkipCase(f"no aparece {TEXTO_BUSCADO} en Overview")

    # 2. Actions: si aparece Change case type, se cambia el case type y después se reasigna.
    #    Si no aparece, se busca Reassign y se reasigna directo.
    clic(main_page, ACTIONS_MENU, "botón Actions")
    hay_change_case_type = buscar_frame(main_page, CHANGE_CASE_TYPE_OPTION, MENU_CHECK_MS) is not None
    if hay_change_case_type:
        clic(main_page, CHANGE_CASE_TYPE_OPTION, "opción Change case type")
        frame = buscar_frame(main_page, NEW_CASE_TYPE_SELECTOR, PEGA_TIMEOUT_MS)
        if frame is None:
            raise RuntimeError("no apareció el dropdown Select New Case Type")
        frame.locator(NEW_CASE_TYPE_SELECTOR).select_option(value=CASE_TYPE_DESTINO_VALUE)
        main_page.wait_for_timeout(STEP_PAUSE_MS)
        clic(main_page, SUBMIT_BUTTON, "botón Submit (cambio de case type)")
        clic(main_page, ACTIONS_MENU, "botón Actions (tras el cambio de case type)")
    elif buscar_frame(main_page, REASSIGN_OPTION, MENU_CHECK_MS) is None:
        raise RuntimeError("no apareció Change case type ni Reassign en el menú Actions")

    # 3. Reassign. Si no aparece, MessageAttached y después Reassign.
    if buscar_frame(main_page, REASSIGN_OPTION, MENU_CHECK_MS) is not None:
        clic(main_page, REASSIGN_OPTION, "opción Reassign")
    else:
        message_attached = primera_opcion_visible(main_page, MESSAGE_ATTACHED_OPTIONS, MENU_CHECK_MS)
        if message_attached is None:
            raise RuntimeError("no apareció Reassign ni MessageAttached en el menú Actions")
        clic(main_page, message_attached, "opción MessageAttached")
        clic(main_page, REASSIGN_OPTION, "opción Reassign (dentro de MessageAttached)")

    # 4. Work queue FXACH
    frame = buscar_frame(main_page, WORK_QUEUE_SELECTOR, PEGA_TIMEOUT_MS)
    if frame is None:
        raise RuntimeError("no apareció el dropdown Work Queue")
    try:
        frame.locator(WORK_QUEUE_SELECTOR).select_option(value=WORK_QUEUE_DESTINO)
    except Exception as error:
        opciones = frame.locator(WORK_QUEUE_SELECTOR).evaluate(
            "s => [...s.options].map(o => o.value + ' | ' + o.text.trim())"
        )
        raise RuntimeError(
            f"no pude elegir {WORK_QUEUE_DESTINO} en Work Queue. Opciones del dropdown: {opciones}"
        ) from error
    main_page.wait_for_timeout(STEP_PAUSE_MS)

    # 5. Submit y Close
    clic(main_page, SUBMIT_BUTTON, "botón Submit (reasignación)")
    clic(main_page, CLOSE_BUTTON, "botón Close")
    if hay_change_case_type:
        return "OK", f"Case type a {CASE_TYPE_DESTINO_NOMBRE} y reasignado a {WORK_QUEUE_DESTINO}"
    return "OK", f"Reasignado a {WORK_QUEUE_DESTINO} (sin cambio de case type)"


def accion_limpieza(main_page: Page, elemento, jpv: str):
    """Fase 2: la regla PAYPAL, salvo Return of funds."""
    if es_return_of_funds(tipo_de_trabajo(elemento)):
        raise SkipCase("Return of funds: no se toca")
    return procesar_caso(main_page, elemento)


def imprimir(n: int, jpv: str, estado: str, detalle: str) -> None:
    color = {"OK": GREEN, "ERROR": RED}.get(estado, YELLOW)
    print(f"{color}{estado} - caso {n} - {jpv}: {detalle}{RESET}")


def recorrer_fase(nombre: str, main_page: Page, basket: Page, limite, accion) -> list:
    """Recorre la basket caso a caso aplicando accion. Cada caso se procesa una sola vez por fase."""
    resultados = []
    procesados = set()
    n = 0
    while len(procesados) < MAX_CASOS:
        if basket.is_closed():
            log.error("La basket se cerró. Fase %s cortada.", nombre)
            break
        if limite is not None and n >= limite:
            break
        basket.bring_to_front()
        encontrado = siguiente_caso(basket, procesados)
        if encontrado is None:
            log.info("Fase %s: no quedan casos por procesar en la basket.", nombre)
            if n == 0:
                diagnosticar_basket(basket)
            break
        jpv, elemento = encontrado
        procesados.add(jpv)
        n += 1
        try:
            estado, detalle = accion(main_page, elemento, jpv)
        except SkipCase as e:
            estado, detalle = "OMITIDA", str(e)
        except Exception as e:  # noqa: BLE001
            estado, detalle = "ERROR", str(e).splitlines()[0][:200]
            try:
                main_page.screenshot(path=f"error_fila_{nombre}_{n}.png")
            except Exception:  # noqa: BLE001
                pass
        resultados.append((nombre, n, jpv, estado, detalle))
        imprimir(n, jpv, estado, detalle)
        main_page.wait_for_timeout(PAUSE_BETWEEN_CASES_MS)
    return resultados


def recorrer_basket(limite, owners: dict, listado: set) -> list:
    """Abre la sesión y corre las dos fases. Devuelve la lista de resultados."""
    resultados = []
    with sync_playwright() as p:
        browser, main_page, basket = abrir_sesion(p)
        try:
            log.info("Fase 1: reasignar a personas del listado (basket sin filtro).")
            resultados += recorrer_fase(
                "reasignar", main_page, basket, limite,
                lambda mp, el, jpv: accion_reasignar(mp, el, jpv, owners, listado),
            )
            log.info("Fase 2: filtro Miscellaneous y limpieza PAYPAL.")
            basket.bring_to_front()
            aplicar_filtro_miscellaneous(basket)
            resultados += recorrer_fase("limpieza", main_page, basket, limite, accion_limpieza)
        finally:
            browser.close()
    return resultados


def guardar_resultados(resultados: list) -> None:
    """Escribe el CSV de resultados. Se llama también si la corrida se corta a mitad."""
    with Path(SALIDA_CSV).open("w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["fase", "caso", "JPV", "estado", "detalle"])
        w.writerows(resultados)


def mostrar_resumen(resultados: list) -> None:
    total = {}
    for r in resultados:
        clave = f"{r[0]}:{r[3]}"
        total[clave] = total.get(clave, 0) + 1
    log.info("Resumen: %s. Detalle en %s", total, SALIDA_CSV)


def main():
    parser = argparse.ArgumentParser(description="Limpia la basket FX12 de Pega: reasignar a personas y regla PAYPAL.")
    parser.add_argument("--limite", type=int, default=None,
                        help="procesar como máximo N casos por fase (para probar)")
    args = parser.parse_args()
    if args.limite is not None and args.limite < 1:
        sys.exit("--limite tiene que ser 1 o más")

    owners = cargar_owners()
    listado = cargar_listado()
    log.info("Basket FX12. Work type excluido: %s. Limpieza: %s en Overview -> %s -> %s",
             WORK_TYPE_EXCLUIDO, TEXTO_BUSCADO, CASE_TYPE_DESTINO_NOMBRE, WORK_QUEUE_DESTINO)
    resultados = []
    try:
        resultados = recorrer_basket(args.limite, owners, listado)
    finally:
        guardar_resultados(resultados)
        mostrar_resumen(resultados)


if __name__ == "__main__":
    main()
