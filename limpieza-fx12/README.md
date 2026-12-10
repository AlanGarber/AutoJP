# Limpieza de la basket FX12

Recorre la basket **FX12** de Pega, caso a caso, y aplica las reglas de limpieza. No usa XLSX: procesa todos los casos que hay en la basket.

Hoy hay una regla. Se van a sumar más.

## Regla 1: PAYPAL en Overview

Para cada caso:

1. Abre el caso desde la basket.
2. Busca el texto **PAYPAL** en cualquier parte de la pestaña **Overview** (contiene, sin distinguir mayúsculas).
3. Si aparece:
   - **Actions > Change case type** > **Beneficiary Claims Non-Receipt** > **Submit**.
   - **Actions > Reassign** (o **MessageAttached** > **Reassign**), y en **Work Queue** elige la basket **FXACH**.
   - **Submit** y **Close**.
4. Si no aparece, el caso se saltea y no se toca.

> **Estado: borrador.** Desde 2026-12-09 el script arranca con `DRY_RUN = False`: cambia el case type y reasigna de verdad. Ver "Modo simulación" más abajo.

## 1. Instalación

Necesitás Python 3.9 o superior.

```bash
pip install playwright
```

El script usa `BROWSER_CHANNEL = "msedge"`, así que no hace falta `playwright install`.

## 2. Configurar

1. Copiá `config_local.example.py` como `config_local.py`, en esta misma carpeta.
2. Completá `APP_URL` con la URL real de Pega.

`config_local.py` está en `.gitignore`, así que no se sube.

Los valores de negocio ya están en la sección `CONFIGURACIÓN` de `ui_automation.py`:

| Variable | Valor | Qué es |
|---|---|---|
| `BASKET_QUEUE_VALUE` | `WDPCTSTWRKFX12` | Basket FX12, en el dropdown **View Queue for** |
| `TEXTO_BUSCADO` | `PAYPAL` | Texto que se busca en Overview |
| `CASE_TYPE_DESTINO_VALUE` | `JPM-Work-Shared-WDPC-Exp-BCNR` | Value de **Beneficiary Claims Non-Receipt** |
| `WORK_QUEUE_DESTINO` | `WDPCTSXWRKFXACH` | Work queue **FXACH** |

Los selectores marcados `PLACEHOLDER` en el script todavía no se confirmaron con codegen: `TAB_OVERVIEW` y `OVERVIEW_PANEL`. La grilla (`GRILLA_BASKET`, `#PEGA_GRID1`) y la forma del JPV (`PATRON_JPV`) salen del codegen.

## 3. Ejecutar

Probá primero con un solo caso:

```bash
cd limpieza-fx12
python ui_automation.py --limite 1
```

Después, la basket completa:

```bash
python ui_automation.py
```

Al arrancar, el script hace los clicks de SSO. Completá usuario, contraseña y MFA en el navegador. Cuando aparezca Pega, el script abre la basket FX12 solo, sin pedir nada en la terminal. Tenés `LOGIN_TIMEOUT_MS` (5 minutos) para completar el login. Después de abrir la basket, la maximiza y la filtra por **Miscellaneous**. Cuando reasigna un caso PAYPAL a FXACH, imprime su JPV en la terminal.

## Modo simulación

Con `DRY_RUN = True`:

- Si el caso tiene PAYPAL, el script elige el nuevo case type y después hace **Close** y **Discard**.
- No hace el Submit del cambio de case type, así que **la reasignación no se prueba** en simulación.
- Queda `SIMULADO` en `resultados.csv`.

Con `DRY_RUN = False` (valor por defecto desde 2026-12-09) el script reasigna de verdad.

## Salida

- `resultados.csv`: una fila por caso procesado, con `caso`, `JPV`, `estado` y `detalle`.
  - `SIMULADO`: tiene PAYPAL, pero en DRY_RUN no se cambió nada.
  - `OK`: se cambió el case type y se reasignó a FXACH.
  - `OMITIDA`: no tiene PAYPAL en Overview. No se tocó.
  - `ERROR`: falló un paso. Se guarda `error_fila_N.png` con la captura de la ventana principal.
- Si el script corta a mitad, `resultados.csv` queda con lo procesado hasta ese momento.

## Pendientes

- Confirmar `TAB_OVERVIEW` y `OVERVIEW_PANEL` con codegen.
- Confirmar en la VDI el flujo completo con `DRY_RUN = False`, con un caso de prueba.
- Sumar las próximas reglas.
