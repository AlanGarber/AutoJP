# Asignar casos a cada empleado según XLSX

Reasigna casos a empleados en Pega a partir de un archivo XLSX. Por cada fila:

1. Busca el JPV (columna B) en la search bar y confirma la búsqueda.
2. Si el tipo de caso (columna D) es **Miscellaneous** y aparece **Change case type** en el menú **Actions**: elige **Amendment** en el dropdown **Select New Case Type** y hace click en **Submit**. Si no aparece, sigue con Reassign.
3. Abre **Actions** y elige **Reassign**. Si **Reassign** no aparece en el menú, elige **Step By Step:**; si tampoco aparece, elige **Perform research:**. Después elige **Reassign**.
4. Elige el assignee (columna A) en el dropdown **operator**.
5. Hace click en **Submit** y **Close**. No hace falta **Save**: al reasignar no hay cambios que guardar.

Solo se procesan las filas de los equipos permitidos (columna C); el resto de las columnas se ignoran. Todo está en un solo archivo: `ui_automation.py`.

Cómo se ejecuta: ver el [README raíz](../README.md).

## 1. Instalación

Necesitás Python 3.9 o superior.

```bash
pip install playwright openpyxl
playwright install chromium
```

Si `playwright install chromium` falla con `ETIMEDOUT` o un error de descarga, la red corporativa está bloqueando la descarga. Dos opciones:

- **Usar Chrome o Edge ya instalados (recomendado):** en `ui_automation.py` poné `BROWSER_CHANNEL = "msedge"` (o `"chrome"`). No hace falta descargar nada. Para codegen, usá `--channel chrome` o `--channel msedge` (ver paso 2).
- **Configurar el proxy y reintentar:** en PowerShell, `$env:HTTPS_PROXY="http://PROXY:PUERTO"` y después `playwright install chromium`. La dirección del proxy la pide IT.

## 2. Sacar los selectores con codegen

Playwright tiene un grabador que escribe el código por vos.

```bash
playwright codegen --channel msedge https://TU-APP-INTERNA
```

Si no usás Edge, cambiá `msedge` por `chrome`. Si no tenés ninguno de los dos, quitá `--channel` y usá el Chromium de Playwright, que requiere el paso de descarga de la sección 1.

Se abren dos ventanas: el navegador con la app y el **Inspector**. Hacé el flujo a mano una vez: login, búsqueda del JPV, Actions, Change Case Type (si corresponde), Reassign, assignee, Submit y Close. El Inspector muestra una línea por cada acción, por ejemplo:

```python
page.get_by_role("button", name="Actions").click()
page.get_by_role("menuitem", name="Reassign").click()
```

Pasá esos valores a la sección `CONFIGURACIÓN` de `ui_automation.py` usando strings:

| Codegen | En el script |
|---|---|
| `get_by_role("textbox", name="Search")` | `"role=textbox[name='Search']"` |
| `get_by_role("button", name="Actions")` | `"role=button[name='Actions']"` |

Si no querés usar codegen, en el navegador: F12, clic derecho sobre el elemento, **Copy > Copy selector**.

Si la app es interna, necesitás estar en la red o en la VPN.

## 3. Configurar el script

Abrí `ui_automation.py` y completá la sección `CONFIGURACIÓN`:

**Búsqueda por JPV**
- `SEARCH_INPUT`: la search bar donde va el JPV.
- `SEARCH_BUTTON`: la lupa. Solo se usa si `SEARCH_WITH_ENTER` es `False`.
- `SEARCH_WITH_ENTER`: `True` confirma la búsqueda con Enter. `False` hace click en la lupa.

**Acciones sobre el caso**
- `ACTIONS_MENU`: el menú **Actions**.
- `REASSIGN_OPTION`: la opción **Reassign** dentro del menú.
- `OPERATOR_LABEL`: el label del dropdown **operator**, donde se elige el assignee. Por defecto `"operator"`.
- `SUBMIT_BUTTON` y `CLOSE_BUTTON`: los botones de cada paso.
- `CHANGE_CASE_TYPE_OPTION`: la opción **Change case type** dentro del menú Actions.
- `STEP_BY_STEP_OPTION`: el menuitem **Step By Step:** (se usa si **Reassign** no aparece en el menú).
- `MENU_CHECK_MS`: cuánto esperar a que aparezca una opción del menú **Actions** antes de decidir si se usa.
- `NEW_CASE_TYPE_LABEL`: el label del dropdown **Select New Case Type**.

**Archivo y navegador**
- `APP_URL`: la URL de la app. No la pongas en el script: usá `config_local.py` (ver abajo).
- `AUTO_SSO_CLICKS`: `True` hace los clicks de SSO (**Login with SSO** y **JPMorgan Chase (Default)**). `False` si preferís hacerlos a mano.
- `LOGIN_TIMEOUT_MS`: cuánto espera el script a que completes usuario, contraseña y MFA. Al terminar aparece la búsqueda y el script arranca solo.
- `XLSX_SHEETS`: nombres de hoja aceptados, en orden de preferencia. Por defecto `("Cases Distribution", "Distribution")`.
- `XLSX_HAS_HEADER`: `True` si la primera fila es de encabezado (se saltea).
- `COL_ASSIGNEE`, `COL_JPV`, `COL_TEAM` y `COL_CASE_TYPE`: letras de las columnas. Por defecto `A`, `B`, `C` y `D`.
- `CASE_TYPE_TRIGGER` y `NEW_CASE_TYPE`: si el tipo de caso es `CASE_TYPE_TRIGGER` (por defecto `"Miscellaneous"`), antes de reasignar se cambia a `NEW_CASE_TYPE`. `NEW_CASE_TYPE` es el **value** de la opción en el dropdown, no el texto visible.
- `TEAMS_ALLOWED`: conjunto de equipos que se procesan. La comparación distingue mayúsculas y minúsculas.
- `INSTANCIAS`: ventanas de Edge en paralelo. Por defecto `10`. Se puede cambiar por línea de comandos (ver el README raíz).
- `ESPERA_ENTRE_INSTANCIAS_MS`: pausa entre el arranque de una ventana y la siguiente (por defecto 15 s), para que los logins SSO no se pisen.
- `NAME_ALIASES`: nombres del XLSX que no coinciden con el dropdown, como `{"Nombre en XLSX": "Nombre en la app"}`.
- `BROWSER_CHANNEL`: `"chrome"` o `"msedge"` usa el navegador que ya tenés instalado. `None` usa el Chromium de Playwright.

**URL de la app (sin subirla al repo)**

1. Copiá `config_local.example.py` como `config_local.py`, en esta misma carpeta.
2. Completá `APP_URL` con la URL real.

`config_local.py` está en `.gitignore`, así que no se sube. El script lo usa automáticamente si existe.

**Checklist antes de la primera corrida:**
1. Todos los selectores tienen valores reales, no los de ejemplo.
2. `SEARCH_WITH_ENTER` coincide con cómo se confirma la búsqueda en la app.
3. El nombre de la columna A coincide exactamente con el texto de la opción en el dropdown **operator**, o está en `NAME_ALIASES`.
4. `BROWSER_CHANNEL` está como querés.

## 4. Preparar el XLSX

La columna A es el assignee, la columna B es el JPV, la columna C es el equipo y la columna D es el tipo de caso. Solo se procesan las filas cuyo equipo está en `TEAMS_ALLOWED`. El resto de las columnas no se usa, así que pueden quedar como estén.

| Assignee | JPV | Equipo | Tipo de caso | (otras columnas, se ignoran) |
|---|---|---|---|---|
| Alan David Garber | JPV2026113-000000 | AUTOCV | Miscellaneous | ... |
| Alan David Garber | JPV2026113-000001 | FX ChaseTr | Other | ... |

Armá tu XLSX con esa estructura. Los archivos `.xlsx` no se suben al repo. Las filas sin assignee o sin JPV se omiten y el script lo avisa en la terminal.

**Nombre del archivo y hoja.** El script decide cómo leer el archivo según su nombre:

- La hoja tiene que llamarse `Cases Distribution` o `Distribution`. Si no está ninguna, el script se detiene antes de abrir el navegador.
- Si el nombre contiene `failed` (sin distinguir mayúsculas), se lee como archivo de failed: columna A = investigator, columna B = JPV, columna E = Sub LOB (`12` o `13`). Usa la hoja `Distribution`. No cuenta ni el equipo ni el tipo de caso.
- Si el nombre es exactamente `Distribution.xlsx`, se asignan todos los tipos de caso (OFAC, Miscellaneous y combinaciones). Con cualquier otro nombre, aplican las restricciones por equipo para `Miscellaneous` y `OFAC`. Renombrar el archivo cambia el comportamiento.

## Notas

- `listado_nombres.txt` es obligatorio en cualquier corrida: va al lado de `ui_automation.py`, un nombre por línea, en la ortografía de la app. No se sube al repo (está en `.gitignore`). Si falta, el script se detiene. `limpieza-fx12` usa el mismo archivo.
- Los selectores que vienen en el script son placeholders. Hay que reemplazarlos antes de usarlo.
- Si un assignee de la columna A no existe en el dropdown **operator**, esa fila queda en `ERROR` y el script sigue con la siguiente.
- El archivo de entrada tiene que ser `.xlsx`. Otros formatos (CSV, XLS) no se aceptan.
