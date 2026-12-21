# AutoJP: instrucciones para Claude

Repo de automatizaciones de UI para el flujo diario del equipo. Todo el contenido, comentarios y documentación están en español (rioplatense, con voseo). Los nombres de variables y funciones de Python van en inglés, como en el script actual.

Antes de tocar cualquier automatización, leer `CONOCIMIENTO.md`: contiene las decisiones tomadas, el estado de cada automatización y los pendientes.

## Estructura

- `README.md` (raíz): índice de automatizaciones y cómo se ejecuta cada una (comandos del runner `autojp.py`, pasos, salidas). Hay que sumar cada nueva a su tabla y documentar ahí su ejecución.
- `autojp.py` (raíz): runner que lanza cada automatización desde su carpeta. Los jobs están en el diccionario `JOBS`.
- `<nombre-en-minusculas-con-guiones>/`: una carpeta por automatización, con:
  - `README.md`: instalación, configuración y archivo de entrada, en pasos simples. La ejecución no va acá: va en el README raíz.
  - `ui_automation.py` (u otro script): un solo archivo, con una sección `CONFIGURACIÓN` arriba de todo.
  - `config_local.example.py`: plantilla para la URL real (la copia local `config_local.py` no se sube).

## Stack

- Python 3.9+ con Playwright (API sincrónica), `openpyxl` para leer los XLSX y el módulo `csv` para el resultado.
- Los archivos de entrada son siempre `.xlsx`.
- No agregues dependencias nuevas sin preguntar.
- Los selectores del script son placeholders hasta que el usuario los complete con codegen o con las DevTools.

## Reglas de trabajo

- **Commits y push:** solo cuando el usuario lo pida explícitamente. Mensajes de commit en español, cortos y descriptivos.
- **No correr contra la app real** sin confirmación. El script pide login SSO y un Enter manual, así que el usuario lo ejecuta en su propia terminal.
- **Verificación mínima:** antes de dar un cambio por listo, correr `python -m py_compile <script>`. Si hay Playwright instalado, probar con un XLSX de prueba local.
- **Datos sensibles:** los XLSX tienen assignees y JPV. No pegarlos en commits, issues ni respuestas a servicios externos. Los XLSX (`*.xlsx`), los archivos generados (`resultados.csv`, `error_fila_*.png`) y `config_local.py` están en `.gitignore` y no se suben.
- **Credenciales:** nunca guardar usuarios, contraseñas, tokens ni cookies en el repo.

## Conocimiento del proyecto

- Todo conocimiento nuevo del proyecto se registra en `CONOCIMIENTO.md`, sin que el usuario lo pida. Incluye decisiones de negocio o diseño, cambios de estado de una automatización, descubrimientos sobre las apps (Pega, Outlook), pendientes nuevos o resueltos y preferencias de trabajo acordadas.
- Antes de escribir, leer `CONOCIMIENTO.md` y actualizar la sección que corresponda, sin duplicar entradas. Reemplazar lo que quedó obsoleto.
- Entradas en español rioplatense, cortas, con fecha `AAAA-MM-DD` en decisiones y cambios de estado.
- Esta instrucción permanente del usuario autoriza commit y push de `CONOCIMIENTO.md` a `main` (fast-forward). No aplica a otros archivos: esos siguen necesitando pedido explícito.
- No guardar en `CONOCIMIENTO.md` datos sensibles: nombres de compañeros, correos, IDs de casos, contenido de los XLSX, credenciales ni rutas personales. El repo puede ser público.
- Solo registrar lo confirmado por el usuario o verificado en la app o en el código. No registrar charla, borradores ni hipótesis.
- Si el repo no está disponible en la sesión, no guardar el conocimiento en el chat: avisar en una línea qué falta.

## Cómo agregar una automatización nueva

1. Crear la carpeta con nombre descriptivo en minúsculas y guiones.
2. Escribir el script con la sección `CONFIGURACIÓN` arriba, y los selectores como placeholders.
3. Escribir su `README.md` (instalación, configuración y formato de entrada) siguiendo el formato de `asignar-casos-empleados/README.md`, sin la ejecución.
4. Documentar en el README el formato del XLSX con una tabla, sin subir archivos con datos.
5. Sumarla a la tabla del `README.md` raíz y documentar sus comandos, pasos y salidas ahí.
6. Registrarla como job en `JOBS` de `autojp.py`.

## Cómo pedir cosas al usuario

- Si falta un dato (URL, selector, nombre de columna), preguntarlo en una sola pregunta concreta.
- Si una decisión es difícil de revertir (push, borrar archivos, cambiar el formato de entrada), confirmarla antes.
