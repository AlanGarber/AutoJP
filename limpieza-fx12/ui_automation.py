#!/usr/bin/env python3
"""
Limpia la basket FX12 de Pega, caso a caso. No usa XLSX: recorre todos los casos de la basket.

Por cada caso:
  1. Hace click en el JPV de la grilla. El caso se abre en la ventana principal de Pega.
  2. Pestaña Overview: busca el texto PAYPAL en cualquier parte de la pestaña (contiene, sin distinguir
     mayúsculas). Si no aparece, el caso se saltea sin tocarlo.
  3. Si aparece PAYPAL:
       a. Actions > Change case type > "Beneficiary Claims Non-Receipt" > Submit.
       b. Actions > Reassign (o MessageAttached > Reassign), elige la work queue FXACH en "Work Queue".
       c. Submit y Close.

En DRY_RUN el script llega hasta elegir el nuevo case type y después hace Close y Discard.
No cambia ni reasigna nada. En ese caso, la reasignación no se prueba.

Antes de la primera pasada, el script hace los clicks de SSO y abre la basket FX12 (My teams > View Queue for).
Usuario, contraseña y MFA los completás vos. Cuando se vea Pega, presioná Enter en la terminal.

Uso:
    python ui_automation.py               (recorre toda la basket)
    python ui_automation.py --limite 1    (procesa solo los primeros N casos, para probar)

Genera resultados.csv y una captura (error_fila_N.png) por cada caso que falle.
"""

import argparse
import csv
import logging
import os
import re
import sys
import time
from pathlib import Path

from playwright.sync_api import Page, sync_playwright
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError

# =====================================================================
# CONFIGURACIÓN: los selectores marcados PLACEHOLDER todavía no se confirmaron con codegen.
# Tip: `playwright codegen --channel msedge <URL>` graba los clicks y devuelve selectores.
# =====================================================================
APP_URL = "https://TU-APP-PEGA"
try:
    # URL real, en config_local.py (ver config_local.example.py). No se sube al repo.
    from config_local import APP_URL
except ImportError:
    pass

# --- Basket ---
BASKET_MENU_ITEM_NAME = "My teams"                    # menuitem de la ventana principal (texto, sin el ícono)
BASKET_QUEUE_LABEL = "View Queue for"                 # dropdown que abre la basket como popup
BASKET_QUEUE_VALUE = "WDPCTSTWRKFX12"                 # basket FX12 (confirmado 2026-12-09)
GRILLA_BASKET = "#PEGA_GRID1"                         # grilla de la basket (id, según codegen)
PATRON_JPV = r"^JPV\d+-\d+$"                          # forma del JPV en la grilla, por ejemplo JPV261130-004813 (según codegen)
POST_OPEN_CASE_PAUSE_MS = 2000                        # espera a que el caso cargue en la ventana principal

# --- Regla PAYPAL ---
TEXTO_BUSCADO = "PAYPAL"                              # texto que tiene que aparecer en la pestaña Overview
TEXTO_SIN_MAYUSCULAS = True                           # True: "paypal", "PayPal" también cuentan
TAB_OVERVIEW = 'text="Overview" >> visible=true'      # pestaña Overview del caso. PLACEHOLDER: confirmar con codegen
OVERVIEW_PANEL = "role=tabpanel[name='Overview'] >> visible=true"  # contenido de Overview. PLACEHOLDER: confirmar con codegen
CASE_TYPE_DESTINO_NOMBRE = "Beneficiary Claims Non-Receipt"        # solo para los mensajes
CASE_TYPE_DESTINO_VALUE = "JPM-Work-Shared-WDPC-Exp-BCNR"          # VALUE de la opción en el dropdown (confirmado 2026-12-09)
WORK_QUEUE_DESTINO = "WDPCTSXWRKFXACH"                             # work queue FXACH (confirmado 2026-12-09)

# --- Caso (ventana principal, dentro de iframes PegaGadget*) ---
ACTIONS_MENU = "role=button[name='Actions'] >> visible=true"
CHANGE_CASE_TYPE_OPTION = "role=menuitem[name='Change case type'] >> visible=true"
NEW_CASE_TYPE_SELECTOR = 'internal:label="Select New Case Type"i'  # dropdown del nuevo tipo (igual que en asignar-casos-empleados)
REASSIGN_OPTION = "role=menuitem[name='Reassign'] >> visible=true"
MESSAGE_ATTACHED_OPTIONS = (  # puede ser menuitem o botón
    "role=menuitem[name=/^MessageAttached/i] >> visible=true",
    "role=button[name=/^MessageAttached/i] >> visible=true",
)
WORK_QUEUE_SELECTOR = 'internal:label="Work Queue"i'  # dropdown de la work queue destino
SUBMIT_BUTTON = "role=button[name='Submit'] >> visible=true"
CLOSE_BUTTON = "role=button[name='Close'] >> visible=true"
DISCARD_BUTTON = "role=button[name='Discard'] >> visible=true"  # confirma el descarte en DRY_RUN
MENU_CHECK_MS = 2000                                  # cuánto esperar a que aparezca una opción del menú Actions
PEGA_TIMEOUT_MS = 15000                               # cuánto buscar un elemento dentro de los iframes de Pega

# --- Filtro de la basket (después de maximizar) ---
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

# --- Login ---
AUTO_SSO_CLICKS = True                                # True: el script hace los clicks de SSO. Usuario, contraseña y MFA los completás vos.
SSO_LINK_NAME = "Login with SSO"
SSO_PROVIDER_NAME = "JPMorgan Chase (Default)"
LOGIN_TIMEOUT_MS = 300000                             # tiempo para completar usuario, contraseña y MFA (5 min)

# --- Ejecución ---
DRY_RUN = False                                       # True: simula (no cambia ni reasigna nada). False: lo hace de verdad.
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
MAX_CASOS = 5000                                      # tope de seguridad de casos por corrida
SALIDA_CSV = "resultados.csv"

# Colores para la terminal: verde = OK, amarillo = simulado u omitido, rojo = error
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


def contiene_texto(texto: str, buscado: str) -> bool:
    """True si buscado aparece en texto. Sin distinguir mayúsculas si TEXTO_SIN_MAYUSCULAS."""
    if TEXTO_SIN_MAYUSCULAS:
        return buscado.casefold() in texto.casefold()
    return buscado in texto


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

    Busca el texto JPV dentro de la grilla de la basket (en la página y en sus iframes).
    """
    patron = re.compile(PATRON_JPV)
    for frame in basket.frames:
        try:
            grilla = frame.locator(GRILLA_BASKET)
            if grilla.count() == 0:
                continue
            celdas = grilla.get_by_text(patron)
            for indice in range(celdas.count()):
                celda = celdas.nth(indice)
                jpv = (celda.text_content() or "").strip()
                if jpv and jpv not in procesados and celda.is_visible():
                    return jpv, celda
        except Exception:  # noqa: BLE001 - un frame que cambió no corta la búsqueda
            continue
    return None


def siguiente_caso(basket: Page, procesados: set):
    """Recorre la basket desde la página 1 y devuelve (jpv, link) del primer caso no procesado.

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


def aplicar_filtro_miscellaneous(basket: Page) -> None:
    """Filtra la basket por Miscellaneous: abre el filtro, marca el checkbox y confirma con OK."""
    basket.locator(FILTRO_ICONO_SELECTOR).nth(FILTRO_ICONO_INDEX).click()
    basket.wait_for_timeout(STEP_PAUSE_MS)
    basket.get_by_role("checkbox", name=FILTRO_VALOR).check()
    basket.locator(FILTRO_OK_SELECTOR).click()
    basket.wait_for_timeout(PAGINA_ESPERA_MS)


def abrir_basket(main_page: Page) -> Page:
    """My teams > View Queue for. La basket se abre como popup y se devuelve esa página."""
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
    aplicar_filtro_miscellaneous(basket)
    aplicar_zoom_basket(basket)
    return basket


def abrir_sesion(p):
    """Abre el navegador, hace el login y deja lista la basket FX12. Devuelve (browser, main_page, basket)."""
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


def procesar_caso(main_page: Page, link, dry_run: bool):
    """Procesa un caso abierto desde la basket. Devuelve (estado, detalle). Lanza SkipCase si no tiene PAYPAL."""
    link.click()
    main_page.bring_to_front()
    main_page.wait_for_timeout(POST_OPEN_CASE_PAUSE_MS)

    # 1. Regla PAYPAL: el texto tiene que estar en la pestaña Overview
    clic(main_page, TAB_OVERVIEW, "pestaña Overview")
    frame = buscar_frame(main_page, OVERVIEW_PANEL, PEGA_TIMEOUT_MS)
    if frame is None:
        raise RuntimeError("no apareció el panel Overview")
    texto = frame.locator(OVERVIEW_PANEL).inner_text()
    if not contiene_texto(texto, TEXTO_BUSCADO):
        raise SkipCase(f"no aparece {TEXTO_BUSCADO} en Overview")

    # 2. Actions > Change case type > Submit
    clic(main_page, ACTIONS_MENU, "botón Actions")
    if buscar_frame(main_page, CHANGE_CASE_TYPE_OPTION, MENU_CHECK_MS) is None:
        raise RuntimeError("no apareció Change case type en el menú Actions")
    clic(main_page, CHANGE_CASE_TYPE_OPTION, "opción Change case type")
    frame = buscar_frame(main_page, NEW_CASE_TYPE_SELECTOR, PEGA_TIMEOUT_MS)
    if frame is None:
        raise RuntimeError("no apareció el dropdown Select New Case Type")
    frame.locator(NEW_CASE_TYPE_SELECTOR).select_option(value=CASE_TYPE_DESTINO_VALUE)
    main_page.wait_for_timeout(STEP_PAUSE_MS)

    if dry_run:
        # En DRY_RUN no se hace el Submit del cambio de case type: se descarta todo.
        clic(main_page, CLOSE_BUTTON, "botón Close")
        clic(main_page, DISCARD_BUTTON, "botón Discard")
        return "SIMULADO", (
            f"Cambiaría a {CASE_TYPE_DESTINO_NOMBRE} y reasignaría a {WORK_QUEUE_DESTINO} "
            "(no se reasignó)"
        )

    clic(main_page, SUBMIT_BUTTON, "botón Submit (cambio de case type)")
    clic(main_page, ACTIONS_MENU, "botón Actions (tras el cambio de case type)")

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
    return "OK", f"Case type a {CASE_TYPE_DESTINO_NOMBRE} y reasignado a {WORK_QUEUE_DESTINO}"


def imprimir(n: int, jpv: str, estado: str, detalle: str) -> None:
    color = {"OK": GREEN, "ERROR": RED}.get(estado, YELLOW)
    if estado == "OK":
        # El JPV queda en la terminal para cada caso reasignado a FXACH
        print(f"{color}{estado} - caso {n}: {jpv} reasignado a FXACH{RESET}")
        return
    print(f"{color}{estado} - caso {n}: {detalle}{RESET}")


def guardar_resultados(resultados: list) -> None:
    """Escribe el CSV de resultados. Se llama también si la corrida se corta a mitad."""
    with Path(SALIDA_CSV).open("w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["caso", "JPV", "estado", "detalle"])
        w.writerows(resultados)


def mostrar_resumen(resultados: list) -> None:
    total = {}
    for r in resultados:
        total[r[2]] = total.get(r[2], 0) + 1
    log.info("Resumen: %s. Detalle en %s", total, SALIDA_CSV)


def diagnosticar_basket(basket: Page) -> None:
    """Muestra qué ve el script en la basket cuando no encuentra JPV. Sirve para depurar."""
    patron = re.compile(PATRON_JPV)
    for indice, frame in enumerate(basket.frames):
        try:
            grillas = frame.locator(GRILLA_BASKET).count()
            textos = frame.get_by_text(patron).count()
            log.info("Frame %d: grillas %s=%d, textos con forma de JPV=%d", indice, GRILLA_BASKET, grillas, textos)
        except Exception as error:  # noqa: BLE001
            log.info("Frame %d: no pude leerlo (%s)", indice, error)
    try:
        basket.screenshot(path="diagnostico_basket.png")
        log.info("Captura de la basket guardada en diagnostico_basket.png")
    except Exception as error:  # noqa: BLE001
        log.info("No pude guardar la captura de la basket (%s)", error)


def recorrer_basket(limite) -> list:
    """Abre la sesión y procesa los casos de la basket uno por uno. Devuelve la lista de resultados."""
    resultados = []
    procesados = set()
    with sync_playwright() as p:
        browser, main_page, basket = abrir_sesion(p)
        try:
            n = 0
            while len(procesados) < MAX_CASOS:
                if basket.is_closed():
                    log.error("La basket se cerró. Corrida cortada.")
                    break
                if limite is not None and n >= limite:
                    break
                basket.bring_to_front()
                encontrado = siguiente_caso(basket, procesados)
                if encontrado is None:
                    log.info("No quedan casos por procesar en la basket.")
                    if n == 0:
                        diagnosticar_basket(basket)
                    break
                jpv, link = encontrado
                procesados.add(jpv)
                n += 1
                try:
                    estado, detalle = procesar_caso(main_page, link, DRY_RUN)
                except SkipCase as e:
                    estado, detalle = "OMITIDA", str(e)
                except Exception as e:  # noqa: BLE001
                    estado, detalle = "ERROR", str(e).splitlines()[0][:200]
                    try:
                        main_page.screenshot(path=f"error_fila_{n}.png")
                    except Exception:  # noqa: BLE001
                        pass
                resultados.append((n, jpv, estado, detalle))
                imprimir(n, jpv, estado, detalle)
                main_page.wait_for_timeout(PAUSE_BETWEEN_CASES_MS)
        finally:
            browser.close()
    return resultados


def main():
    parser = argparse.ArgumentParser(description="Limpia la basket FX12 de Pega, caso a caso (regla PAYPAL).")
    parser.add_argument("--limite", type=int, default=None,
                        help="procesar solo los primeros N casos (para probar)")
    args = parser.parse_args()
    if args.limite is not None and args.limite < 1:
        sys.exit("--limite tiene que ser 1 o más")

    log.info("Basket FX12. Regla: %s en Overview -> %s -> %s (DRY_RUN=%s)",
             TEXTO_BUSCADO, CASE_TYPE_DESTINO_NOMBRE, WORK_QUEUE_DESTINO, DRY_RUN)
    resultados = []
    try:
        resultados = recorrer_basket(args.limite)
    finally:
        guardar_resultados(resultados)
        mostrar_resumen(resultados)


if __name__ == "__main__":
    main()
