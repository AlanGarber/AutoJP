# Reasignar casos en Pega según LOB

Reasigna casos de Pega a la work queue que corresponde a su LOB, a partir de un XLSX. Por cada fila:

1. Hace click en el JPV en la basket (columna C en el formato anterior, B en el nuevo). La basket es un popup.
2. El caso se abre en la ventana principal de Pega. Pestaña **Work**: si el case owner no es `FX1213`, la fila se saltea.
3. **Actions** > **Reassign**. Si **Reassign** no aparece en el menú, elige **MessageAttached** y después **Reassign** (flujo directo, igual que en la automatización A). Si tampoco hay MessageAttached, elige **Perform research** (la opción tiene el nombre del empleado después) y después **Reassign**.
4. Elige la work queue en el dropdown **Work Queue**:
   - Columna A (**Comments**) `Corp&FI` → `WDPCTSTWRKFX12`.
   - Formato anterior: `Retail` → `WDPCTSRWRKFX13`. Formato nuevo: `FX Retail` → `WDPCTSRWRKFX13`.
   - `Unknown` (o cualquier otro valor de A) no tiene work queue: la fila se omite.
   - Caso especial (solo formato anterior, **en pausa**): si A es `To check` **y** B es `FX Retail Inv` a la vez → `WDPCTSRWRKFX13` (TSFX13). En pausa, esas filas se omiten. Para reactivarlo, poné `"caso_especial_activo": True` en `FORMATOS["anterior"]`.
5. **Submit** y **Close**. En modo simulación, **Close** y **Discard** (no se guarda nada).

Todo está en un solo archivo: `ui_automation.py`.

> **Estado: borrador.** Los valores marcados `PLACEHOLDER` en el script todavía no están confirmados. Desde 2026-11-18 el script arranca con `DRY_RUN = False`: hace Submit y Close de verdad.

Cómo se ejecuta: ver el [README raíz](../README.md).

## 1. Instalación

Necesitás Python 3.9 o superior.

```bash
pip install playwright openpyxl
```

El script usa `BROWSER_CHANNEL = "msedge"` por defecto, así que no hace falta `playwright install`. Si preferís el Chromium de Playwright, poné `BROWSER_CHANNEL = None` y ejecutá `playwright install chromium`.

## 2. Sacar los selectores con codegen

```bash
playwright codegen --channel msedge --target python -o pasada_pega.py https://TU-APP-PEGA
```

Hacé el flujo a mano una vez: login, abrir la basket desde **View Queue for**, clickear el JPV, Actions > Reassign, elegir la Work Queue y cerrar con Close y Discard (no confirmes sobre un caso real). El Inspector muestra una línea por acción.

Codegen graba lo que tipeás en el login. No dejes contraseñas en el archivo antes de compartirlo.

## 3. Configurar el script

**URL de la app (sin subirla al repo)**

1. Copiá `config_local.example.py` como `config_local.py`, en esta misma carpeta.
2. Completá `APP_URL` con la URL real de Pega.
3. Completá `XLSX_RUTAS` con la ruta de cada XLSX en la carpeta de red (`"anterior"` y `"nuevo"`). Así no hace falta copiar los archivos a esta carpeta.

`config_local.py` está en `.gitignore`, así que no se sube.

**Excel y mapeo**
- `FORMATOS`: los dos formatos del XLSX. Cada uno tiene la columna del JPV (`col_jpv`), la columna B (`col_b`, solo para el caso especial), el mapeo LOB → work queue (`mapa`) y si el caso especial está activo (`caso_especial_activo`).
- `FORMATO_DEFAULT`: formato que se usa si pasás una ruta sin `--formato`, o si no pasás nada.
- `COL_LOB`: columna de la LOB (`A`, en los dos formatos).
- Las comparaciones no distinguen mayúsculas ni espacios de más.
- `XLSX_HAS_HEADER`: `True` si la primera fila es encabezado.

**Selectores (sección `CONFIGURACIÓN` de `ui_automation.py`)**
- `JPV_LINK_NTH`: el índice del link del JPV en la basket (`2`, según codegen).
- `BASKET_QUEUE_VALUE`: el value del dropdown **View Queue for** que abre la basket. Hoy está `WDPCTSXWRKFX1213`.
- `OWNER_EXPECTED`: case owner que tiene que tener el caso para reasignarse.
- `WORK_QUEUE_SELECTOR`: dropdown de la work queue destino.

**Parámetros de corrida**
- `DRY_RUN`: `True` simula. `False` reasigna de verdad.
- `ZOOM_BASKET`: zoom de la basket (0.5 = 50%). El script lo aplica solo, para ver más filas. `None` para no aplicar.
- `INSTANCIAS`: cantidad de ventanas de Edge en paralelo (por defecto `10`). Cada una procesa un tramo contiguo del XLSX y tiene su propio login. Con `AUTO_ABRIR_BASKET = False` se usa 1.
- `ESPERA_ENTRE_INSTANCIAS_MS`: pausa entre el arranque de una ventana y la siguiente (por defecto 15 s), para que los logins SSO no se pisen.
- `LOGIN_TIMEOUT_MS`: tiempo que cada ventana espera para que completes usuario, contraseña y MFA.
- `BROWSER_CHANNEL`: `"msedge"`, `"chrome"` o `None`.

## 4. Preparar el XLSX

Hay dos formatos. El archivo tiene que ser `.xlsx` y las demás columnas se ignoran. No subas archivos con datos al repo.

**Formato anterior** (`anterior`):

| Comments (A) | B | ID (C) | … |
|---|---|---|---|
| Corp&FI | … | JPV2026118-000000 | … |
| Retail | … | JPV2026118-000001 | … |
| To check | FX Retail Inv | JPV2026118-000002 | … |

**Formato nuevo** (`nuevo`):

| Comments (A) | ID (B) | … |
|---|---|---|
| Corp&FI | JPV2026118-000000 | … |
| FX Retail | JPV2026118-000001 | … |
| Unknown | JPV2026118-000002 | … |

## Pendiente (validar en la VDI)

- Cambiar la validación del case owner por igualdad exacta, con el locator del campo **Case owner** en la pestaña Work. Hoy busca `FX1213` como palabra completa dentro de todo el panel.
- Confirmar los selectores `PLACEHOLDER` contra la app real.
