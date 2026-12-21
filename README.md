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

### 1. Requisitos y dependencias

1. Abrir el dev shell. Se encuentra como cualquier app de Windows: buscalo en el menú Inicio.
2. Ejecutar `ds tool install python3.15`: instala Python 3.15 en el dev shell.
3. Ejecutar:

   ```
   cd "C:\Users\SID\OneDrive - JPMorgan Chase\Desktop"
   git clone https://github.com/AlanGarber/AutoJP.git
   cd AutoJP
   ```

   `cd` (primera línea) ubica la terminal en el Escritorio. `git clone` descarga el repo. `cd AutoJP` entra a su carpeta, desde donde se corren los comandos.

4. Ejecutar `pip install playwright openpyxl`: instala Playwright, que maneja el navegador, y openpyxl, que lee los XLSX.

### 2. Archivos locales: copiar, completar y no subir

Estos archivos no están en el repo: los creás en tu PC. Los `config_local.py` salen de una plantilla `.example`. Todos están en `.gitignore`, así que no se suben.

Antes de empezar, activá las extensiones en el Explorador: **Vista > Mostrar > Extensiones de nombre de archivo**. Si no, Windows puede esconder `.py` o `.txt` y el archivo termina con otro nombre.

**a) `config_local.py` en `asignar-casos-empleados`**

1. Abrí la carpeta `asignar-casos-empleados`.
2. Seleccioná `config_local.example.py` y presioná Ctrl+C. Después, hacé clic en un lugar vacío de la carpeta y presioná Ctrl+V. Aparece una copia llamada `config_local.example - copia.py`.
3. Seleccioná la copia, presioná F2 y renombrala a `config_local.py`. Si Windows pide confirmar el cambio de extensión, aceptá.
4. Abrí `config_local.py` con el Bloc de notas y reemplazá solo el texto entre comillas de la URL:

   ```python
   APP_URL = "URL DE PRPC"
   ```

   Dejá las comillas. Pegá la URL real entre ellas.

**b) `listado_nombres.txt` en `asignar-casos-empleados`**

Este archivo no tiene plantilla: lo creás vos.

1. En la carpeta `asignar-casos-empleados`, hacé clic derecho en un lugar vacío > **Nuevo > Documento de texto**.
2. Renombralo a `listado_nombres.txt` con F2. Aceptá el cambio de extensión si Windows lo pide.
3. Abrilo con el Bloc de notas y escribí un nombre por línea, igual que aparece en la app. No uses comillas ni comas. Las líneas que empiezan con `#` se ignoran:

   ```
   Nombre Apellido
   Otro Nombre
   # esta línea se ignora
   ```

4. Guardá con Ctrl+S.

**c) `config_local.py` en `reasignar-casos-pega-lob`**

Copiá, pegá y renombrá igual que en el paso a), pero dentro de la carpeta `reasignar-casos-pega-lob`. Después, abrilo con el Bloc de notas y completá:

```python
APP_URL = "URL DE PRPC"
XLSX_RUTAS = {
    "nuevo": r"\\SERVIDOR\CARPETA\FX1213 Output.xlsx",
}
XLSX_RUTA = r"\\SERVIDOR\CARPETA\FX1213 Output.xlsx"
```

- `APP_URL`: la URL real de PRPC, entre comillas.
- `XLSX_RUTAS`: reemplazá la ruta del archivo. Va así: `r"ruta"`. Dejá la `r`, las comillas, la coma y las llaves.
- `XLSX_RUTA`: se usa solo si corrés `fx1213` sin argumento. Si no la usás, dejala como está.

Para copiar la ruta de un archivo de red: mantené Mayús y hacé clic derecho sobre el archivo > **Copiar como ruta**. Te da la ruta entre comillas dobles. Quitá esas dos comillas, dejá las tuyas y pegá la ruta adentro de `r"..."`.

**d) `config_local.py` en `limpieza-fx12`**

Copiá, pegá y renombrá igual que en el paso a), pero dentro de la carpeta `limpieza-fx12`. Después, abrilo con el Bloc de notas y completá:

```python
APP_URL = "URL DE PRPC"
RUTA_EXCEL_REASIGNACION = r"\\SERVIDOR\CARPETA DE RETAIL\Archivo prior.xlsx"
```

- `APP_URL`: la URL real de PRPC, entre comillas.
- `RUTA_EXCEL_REASIGNACION`: la ruta del Excel de reasignación, con el mismo formato `r"ruta"` y el mismo método de **Copiar como ruta**.

Esta automatización usa el `listado_nombres.txt` del paso b), así que no necesita más archivos.

## Correr las automatizaciones

Todo se lanza desde esta carpeta raíz con `autojp.py`:

```
python autojp.py list
python autojp.py <job> [argumentos]
```

`list` muestra los jobs disponibles. Lo que va después del nombre del job se pasa tal cual al script de esa automatización. Cada script corre desde su propia carpeta, y las rutas de archivos que existen desde la raíz se resuelven solas. Si una ruta tiene espacios, va entre comillas.

Cada job tiene su sección abajo, con sus comandos.

## asignar: asignar casos (`asignar-casos-empleados`)

```
python autojp.py asignar Distribution.xlsx                       # corrida del mediodía (por defecto)
python autojp.py asignar Distribution.xlsx --corrida tarde       # corrida de las 18 hs
python autojp.py asignar "Distribution Failed.xlsx"              # archivo de failed (Sub LOB 12 y 13)
python autojp.py asignar "Distribution of cases (Today).xlsx"   # archivo del día, con las reglas por equipo
```

## fx1213: reasignar casos por LOB (`reasignar-casos-pega-lob`)

```
python autojp.py fx1213 nuevo                     # reasigna con el XLSX del formato nuevo
```

## limpiezaEOD: limpieza de la basket FX12 (`limpieza-fx12`)

```
python autojp.py limpiezaEOD             # procesa toda la basket
```

## Agregar una automatización nueva

1. Creá una carpeta con un nombre descriptivo, en minúsculas y con guiones.
2. Adentro, poné el script con su sección `CONFIGURACIÓN` arriba, y un `README.md` con instalación, configuración y formato de entrada. La ejecución no va ahí.
3. Sumala a la tabla de arriba.
4. Registrala como job en `autojp.py`, en el diccionario `JOBS`, con su carpeta, archivo, motor (`python` o `powershell`) y descripción.
5. Agregá sus comandos en una sección de este README, con una línea de descripción por comando.
