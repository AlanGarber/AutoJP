# Limpieza de la basket FX12

Recorre la basket **FX12** de Pega, caso a caso, y aplica las reglas de limpieza. No usa XLSX: procesa todos los casos que hay en la basket.

Hoy hay una regla. Se van a sumar más.

## Fase 1: reasignar a personas

Antes de la limpieza, para cada JPV de la basket FX12 (sin filtro):

1. Lee el work type de la fila. Si es **Return of funds**, no se reasigna.
2. Busca el JPV en la **primera hoja** del Excel de `RUTA_EXCEL_REASIGNACION` (JPV en columna B, owner en columna A).
3. Si no está, o no tiene owner, o el owner no está en el listado de nombres (`listado_nombres.txt` de `asignar-casos-empleados/`), queda en la basket y se deja un mensaje en la terminal.
4. Si pasa todo, abre el caso y lo reasigna al owner (Actions > Reassign, dropdown "operator").

Después aplica el filtro de Miscellaneous y corre la fase 2.

## Regla 1: PAYPAL en Overview

Para cada caso:

1. Abre el caso desde la basket.
2. Busca el texto **PAYPAL** en cualquier parte de la pestaña **Overview** (contiene, sin distinguir mayúsculas).
3. Si aparece:
   - **Actions > Change case type** > **Beneficiary Claims Non-Receipt** > **Submit**.
   - **Actions > Reassign** (o **MessageAttached** > **Reassign**), y en **Work Queue** elige la basket **FXACH**.
   - **Submit** y **Close**.
4. Si no aparece, el caso se saltea y no se toca.

> **Estado: borrador.** Desde 2026-12-10 el script no tiene modo simulación: cambia el case type y reasigna de verdad.

## 1. Instalación

Necesitás Python 3.9 o superior.

```bash
pip install playwright openpyxl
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

## Salida

- `resultados.csv`: una fila por caso procesado, con `caso`, `JPV`, `estado` y `detalle`.
  - `OK`: se cambió el case type y se reasignó a FXACH.
  - `OMITIDA`: no tiene PAYPAL en Overview. No se tocó.
  - `ERROR`: falló un paso. Se guarda `error_fila_N.png` con la captura de la ventana principal.
- Si el script corta a mitad, `resultados.csv` queda con lo procesado hasta ese momento.

## Pendientes

- Confirmar `TAB_OVERVIEW` y `OVERVIEW_PANEL` con codegen.
- Confirmar en la VDI el flujo completo con un caso de prueba.
- Sumar las próximas reglas.
