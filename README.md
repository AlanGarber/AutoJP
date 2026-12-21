# AutoJP

Repositorio de automatizaciones para el flujo diario del equipo. Cada automatización está en su propia carpeta, con su README de instalación, configuración y formato de entrada. Este README tiene cómo se ejecuta cada una.

## Automatizaciones

| Carpeta | Job del runner | Qué hace |
|---|---|---|
| [`asignar-casos-empleados`](asignar-casos-empleados/README.md) | `asignar` | Asigna casos a cada empleado en Pega según un XLSX, fila por fila. Dos corridas por día con reglas distintas. |
| [`mails-sin-responder`](mails-sin-responder/README.md) | `outlook` | Arma un reporte diario con los mails de las casillas compartidas de Outlook que nadie del equipo respondió. Solo lee. |
| [`reasignar-casos-pega-lob`](reasignar-casos-pega-lob/README.md) | `fx1213` | Reasigna casos de Pega a la basket de cada LOB, fila por fila, desde un XLSX. Borrador. |
| [`limpieza-fx12`](limpieza-fx12/README.md) | `limpiezaEOD` | Recorre la basket FX12 de Pega caso a caso. Regla: si Overview tiene PAYPAL, cambia el case type y reasigna a FXACH. Borrador. |

## Instalación (una sola vez)

### 1. Requisitos

- Python 3.9 o superior. Verificalo con `python --version`.
- Edge o Chrome instalados. Las automatizaciones de Pega usan `msedge` por defecto.
- Acceso a la app de Pega desde la red corporativa o la VPN.
- Clonar el repo con `git clone`, no con ZIP:

  ```
  git clone https://github.com/AlanGarber/AutoJP.git
  cd AutoJP
  ```

### 2. Dependencias de Python

Desde la carpeta raíz del repo:

```
pip install playwright openpyxl
```

- `playwright install chromium` **no hace falta** mientras `BROWSER_CHANNEL` sea `"msedge"` o `"chrome"`, que es el valor por defecto en las tres automatizaciones de Pega. Solo corrélo si cambiás `BROWSER_CHANNEL` a `None`.
- `outlook` no usa pip: necesita PowerShell y Outlook de escritorio.
- Si `pip` o `playwright install` fallan por la red corporativa, pedí a IT la dirección del proxy y configurala con `$env:HTTPS_PROXY="http://PROXY:PUERTO"` (PowerShell) antes de reintentar.

### 3. Archivos locales: copiar, completar y no subir

Los archivos `*.example` son plantillas. Hay que copiarlos con el nombre sin `.example`, en la misma carpeta, y completarlos con los datos reales. Todos están en `.gitignore`: no se suben al repo.

| Automatización | Copiar | Completar | ¿Obligatorio? |
|---|---|---|---|
| `asignar-casos-empleados` | `config_local.example.py` → `config_local.py` | `APP_URL` con la URL real de la app. | Sí |
| `asignar-casos-empleados` | (crear a mano) `listado_nombres.txt` | Un nombre por línea, en la ortografía de la app. Las líneas que empiezan con `#` se ignoran. | Sí. Sin este archivo el script se detiene. |
| `reasignar-casos-pega-lob` | `config_local.example.py` → `config_local.py` | `APP_URL`; `XLSX_RUTAS` con la ruta de red de los formatos `"anterior"` y `"nuevo"`; `XLSX_RUTA` si querés un archivo por defecto. | Sí (`XLSX_RUTAS` para `anterior` y `nuevo`) |
| `limpieza-fx12` | `config_local.example.py` → `config_local.py` | `APP_URL` y `RUTA_EXCEL_REASIGNACION` (ruta del Excel de reasignación, primera hoja). | Sí |
| `limpieza-fx12` | Usa el mismo `listado_nombres.txt` de `asignar-casos-empleados` | Nada más. | Sí |
| `mails-sin-responder` | `casillas_local.example.ps1` → `casillas_local.ps1` | Las casillas compartidas, tal como aparecen en Outlook. Si existe, reemplaza `$Casillas` del script. | Sí, en este archivo o en `$Casillas` de `reporte_no_respondidos.ps1`. |
| `mails-sin-responder` | `equipo_local.example.ps1` → `equipo_local.ps1` | Los correos SMTP de las personas que responden desde las casillas. Si existe, reemplaza `$Equipo`. | Recomendado |
| `mails-sin-responder` | `asignacion_local.example.ps1` → `asignacion_local.ps1` | `$ArchivoCasos` (All_Cases.csv) y `$ArchivoHorarios` (Back Ups.xlsx), con las rutas reales. | Solo para la columna Asignado |
| `mails-sin-responder` | `horario_local.example.ps1` → `horario_local.ps1` | La tabla `$HorarioFijo` (celdas D4:H7) con el responsable de cada horario. Si existe, reemplaza la lectura de Back Ups.xlsx. | No |

Notas:

- En `mails-sin-responder`, guardá los `.ps1` con codificación **UTF-8 con BOM** (en el Bloc de notas: **Guardar como > Codificación: UTF-8 con BOM**). Los `.example` ya vienen así.
- Los `.ps1` de `mails-sin-responder` van en la misma carpeta que `reporte_no_respondidos.ps1`.
- Si una ruta de red cambia, actualizala en el `_local` correspondiente. No hace falta tocar el script.

### 4. Verificar la instalación

```
python autojp.py list
```

Tiene que mostrar las cuatro automatizaciones. Después, probá cada una con un caso de prueba antes de usarla en el día a día (ver las secciones de abajo).

## Correr las automatizaciones

Todo se lanza desde esta carpeta raíz con `autojp.py`:

```
python autojp.py list
python autojp.py <job> [argumentos]
```

`list` muestra los jobs disponibles. Lo que va después del nombre del job se pasa tal cual al script de esa automatización. Cada script corre desde su propia carpeta, y las rutas de archivos que existen desde la raíz se resuelven solas. Si una ruta tiene espacios, va entre comillas.

Cada job tiene su sección abajo, con sus comandos, pasos y salidas.

## asignar: asignar casos (`asignar-casos-empleados`)

Asigna cada caso del XLSX al assignee indicado, desde la search bar de Pega.

```
python autojp.py asignar Distribution.xlsx                  # corrida del mediodía (por defecto)
python autojp.py asignar Distribution.xlsx --corrida tarde  # corrida de las 18 hs
python autojp.py asignar Distribution.xlsx --instancias 4   # ventanas en paralelo (por defecto 10)
python autojp.py asignar Distribution.xlsx --instancias 1   # una sola ventana, para probar
```

- `--corrida mediodia|tarde`: elige las reglas del momento. El mediodía usa `Prior Cases` por listado de nombres y `Cases Distribution` solo para algunos equipos. La tarde filtra ambas hojas por el listado de nombres.
- `--instancias N`: cuántas ventanas de Edge abre en paralelo. Cada una procesa un tramo contiguo del XLSX y tiene su propio login.

**Pasos:**

1. Se abren las ventanas de Edge y el script hace los clicks de SSO.
2. Completá usuario, contraseña y MFA en cada ventana. Las ventanas se abren con 15 s de diferencia.
3. El script espera a que aparezca la búsqueda de Pega y procesa las filas. No hace falta Enter en la terminal.

**Archivo de entrada:** tiene que ser `.xlsx`. Según el nombre y la hoja, el script lo trata distinto:

- La hoja tiene que llamarse `Cases Distribution` o `Distribution`. Si no está ninguna, el script se detiene antes de abrir el navegador.
- Si el nombre contiene `failed`, se lee como archivo de failed: columna A = investigator, B = JPV, E = Sub LOB (`12` o `13`), con la hoja `Distribution`.
- Si el nombre es exactamente `Distribution.xlsx`, se asignan todos los tipos de caso. Con cualquier otro nombre, aplican las restricciones por equipo. Renombrar el archivo cambia el comportamiento.

Columnas y reglas completas: ver el README de la automatización.

**Probá primero** con un XLSX de una sola fila, con un caso que puedas revertir, y con `--instancias 1`.

**Salida:**

- `resultados.csv`: estado de cada fila. `OK`, `ERROR`, `OMITIDA` (equipo fuera de `TEAMS_ALLOWED` o regla que no aplica), `COPIA` (la fila tiene una copia que impide asignar; va al reporte de copias al final de la corrida) o `NO PROCESADA` (la corrida se detuvo antes).
- `resultados_parteK.csv`: el resultado de cada instancia. Al terminar se unen en `resultados.csv`.
- `error_fila_N.png`: captura de la fila N si falló.

Confirmá en la app que la reasignación quedó guardada. `OK` indica que los pasos corrieron sin error.

## fx1213: reasignar casos por LOB (`reasignar-casos-pega-lob`)

Reasigna cada caso a la work queue de su LOB. El script trabaja sobre la basket de Pega.

```
python autojp.py fx1213 anterior                       # usa XLSX_RUTAS["anterior"], formato anterior
python autojp.py fx1213 nuevo                          # usa XLSX_RUTAS["nuevo"], formato nuevo
python autojp.py fx1213 ruta.xlsx --formato nuevo      # un archivo cualquiera, con el formato indicado
python autojp.py fx1213 nuevo --instancias 3           # ventanas en paralelo (por defecto 10)
python autojp.py fx1213 --buscar JPV-XXXX              # prueba: solo busca el JPV en la basket, no reasigna
```

**Pasos:**

1. Se abre Pega y el script hace los clicks de SSO (**Login with SSO** y **JPMorgan Chase (Default)**). Con `AUTO_SSO_CLICKS = False` los hacés a mano.
2. Completá usuario, contraseña y MFA en el navegador. Con una sola ventana, cuando veas Pega, presioná Enter en la terminal. Con varias, las ventanas hijas no piden Enter: el script espera a que cada una llegue al menú de Pega.
3. El script abre la basket solo (**My teams** > **View Queue for**) y maximiza la grilla. Con `AUTO_ABRIR_BASKET = False` la abrís a mano desde **View Queue for**.
4. Procesa cada fila. Si el JPV no está a la vista, lo busca desde la página 1 de la grilla, bajando en pasos chicos y después pasando a las páginas siguientes hasta la última. Si no aparece, la fila se omite.

Con varias instancias, cada ventana tiene su propio login. Al final, `resultados.csv` une los resultados de todas.

**Probá primero** con un XLSX de una sola fila.

**Salida:**

- `resultados.csv`: estado de cada fila. `SIMULADO` (si `DRY_RUN` es `True`), `OK`, `ERROR`, `OMITIDA` (case owner distinto de `FX1213`, JPV que no aparece en la basket, sin work queue según A y B, o JPV vacío) o `NO PROCESADA` (la basket se cerró antes).
- `resultados_parteK.csv`: el resultado de cada instancia, si hubo varias.
- `error_fila_N.png`: captura de la ventana principal en la fila N, si falló.
- `diagnostico_basket.txt`: se genera cuando un JPV no aparece en ninguna página de la basket. Indica en qué frame está el texto buscado.

## limpiezaEOD: limpieza de la basket FX12 (`limpieza-fx12`)

No usa XLSX. Recorre la basket FX12 y aplica las reglas caso a caso.

```
python autojp.py limpiezaEOD --limite 1    # procesa como máximo 1 caso por fase, para probar
python autojp.py limpiezaEOD               # basket completa
```

`--limite N` limita a N casos por fase. Sin el flag, procesa todos los casos.

**Pasos:**

1. El script hace los clicks de SSO. Completá usuario, contraseña y MFA en el navegador. Tenés `LOGIN_TIMEOUT_MS` (5 minutos) para completar el login.
2. Cuando aparezca Pega, el script abre la basket FX12 solo, sin pedir nada en la terminal.
3. Maximiza la basket y la filtra por **Miscellaneous**.
4. Procesa cada caso según las reglas del README de la automatización. Cuando reasigna un caso PAYPAL a FXACH, imprime su JPV en la terminal.

**Salida:**

- `resultados.csv`: una fila por caso procesado, con `caso`, `JPV`, `estado` y `detalle`.
  - `OK`: se cambió el case type y se reasignó a FXACH.
  - `OMITIDA`: no tiene PAYPAL en Overview. No se tocó.
  - `ERROR`: falló un paso. Se guarda `error_fila_N.png`.
- Si el script corta a mitad, `resultados.csv` queda con lo procesado hasta ese momento.

## outlook: reporte de mails sin responder (`mails-sin-responder`)

Lee las casillas compartidas de Outlook y arma un reporte con los mails que nadie del equipo respondió. Solo lee: no mueve, marca ni borra mails.

**Requisitos:** Outlook de escritorio (clásico) abierto en la VDI, con permiso de lectura sobre las casillas. El nuevo Outlook no deja que otros programas lean los mails.

```
python autojp.py outlook                    # hoy
python autojp.py outlook -Fecha 2026-11-12  # un día anterior
```

Con el runner hace falta Python en la VDI. Si no está, abrí Outlook y hacé doble click en `mails-sin-responder/ejecutar.bat`. Para un día anterior, desde una terminal en esa carpeta: `ejecutar.bat -Fecha 2026-11-12`. El `.bat` termina con una pausa para que veas el resultado.

**Salida:**

- `reporte_no_respondidos_AAAA-MM-DD.html`: resumen por casilla y detalle. Se abre en el navegador al terminar. Tiene filtros por *Para nosotros*, *En copia* o *Lista/otro*, por casilla, por carpeta, por asignado y por horas. El botón *Copiar TXT de los visibles* copia la lista de los mails visibles, para pasársela al asignado.
- `reporte_no_respondidos_AAAA-MM-DD.csv`: el detalle, para abrir en Excel. Columnas: casilla, hora de recepción, remitente, email, asunto, carpeta, si la casilla estaba en Para/CC, horas sin respuesta y cuántos mails del hilo quedaron sin responder.

**Si algo falla:**

- **"No se puede cargar el archivo... la ejecución de scripts está deshabilitada"**: la VDI bloquea scripts `.ps1`. Abrí PowerShell en la carpeta `mails-sin-responder` y corré:

  ```powershell
  & ([scriptblock]::Create((Get-Content -Raw -Encoding UTF8 .\reporte_no_respondidos.ps1)))
  ```

- **"Se saltea la casilla..."**: el nombre o el email en `$Casillas` no coincide con ninguna casilla, o no tenés permiso. Copiá el email exacto desde Outlook.
- **"No pude abrir los Enviados de..."**: tenés permiso sobre la Bandeja de entrada de la casilla, pero no sobre Enviados. El reporte igual funciona con la marca de "Respondido".
- **"No pude conectarme a Outlook"**: abrí Outlook antes de correr el script y verificá que sea el clásico. Si PowerShell está en modo restringido, este comando muestra `ConstrainedLanguage`:

  ```powershell
  $ExecutionContext.SessionState.LanguageMode
  ```

  En ese caso, PowerShell no puede usar Outlook y hay que hablar con IT.
- **Outlook muestra "Un programa está intentando acceder a la información de correo"**: elegí **Permitir**. Si no aparece la opción, la política de la empresa lo bloquea.

## Agregar una automatización nueva

1. Creá una carpeta con un nombre descriptivo, en minúsculas y con guiones.
2. Adentro, poné el script con su sección `CONFIGURACIÓN` arriba, y un `README.md` con instalación, configuración y formato de entrada. La ejecución no va ahí.
3. Sumala a la tabla de arriba.
4. Registrala como job en `autojp.py`, en el diccionario `JOBS`, con su carpeta, archivo, motor (`python` o `powershell`) y descripción.
5. Documentá sus comandos y su salida en la sección de este README.
