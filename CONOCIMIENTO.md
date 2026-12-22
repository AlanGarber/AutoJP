# Conocimiento del proyecto AutoJP

Documento de contexto para retomar el trabajo en este repo desde cualquier sesión de Claude (incluida la de la VDI), sin depender del historial de chats. Resume las decisiones, el estado de cada automatización y los pendientes.

Fecha de corte: 2026-11-18. Estado del código: `main` en el commit de la búsqueda por pasos chicos (ver historial). Si el código cambió después, manda el código: este documento puede quedar desactualizado.

Datos sensibles: no agregar acá nombres de compañeros, correos, IDs de casos ni rutas personales. Los valores de negocio están en la sección `CONFIGURACIÓN` de cada script.

---

## 1. Objetivo

Automatizar tareas repetitivas del flujo diario del equipo, con UI web (Playwright) o Outlook de escritorio (PowerShell). Cada automatización vive en su propia carpeta con su propio README. El índice está en el `README.md` de la raíz.

## 2. Estado de cada automatización

| Carpeta | Qué hace | Estado |
|---|---|---|
| `asignar-casos-empleados` | Asigna casos a empleados en Pega desde un XLSX, fila por fila. | Código completo, con selectores ajustados con codegen y DevTools. Hay un problema abierto con el botón Actions (ver sección 9). |
| `reasignar-casos-pega-lob` | Reasigna casos de Pega a la work queue de cada LOB, desde un XLSX. | Borrador, en uso. `DRY_RUN = False` desde 2026-11-18 (reasigna de verdad). Caso especial "To check" en pausa desde 2026-11-18. Varios valores `PLACEHOLDER` sin confirmar. |
| `mails-sin-responder` | Reporte diario de mails de casillas compartidas de Outlook que nadie del equipo respondió. | En uso. Falta completar `$Equipo`. Solo lectura. |
| `limpieza-fx12` | Limpieza de la basket FX12 en Pega, caso a caso. Regla inicial: PAYPAL en Overview. | Borrador de código. Sin modo simulación desde 2026-12-10 (reasigna de verdad). Fase de reasignar a persona escrita el 2026-12-15, sin probar en la app. Ver sección 4 bis. |

## 3. asignar-casos-empleados

- Ejecución en paralelo (2026-11-25): `INSTANCIAS = 10` desde 2026-12-21 (antes 2; `--instancias N` para cambiar). El script reparte las filas en tramos contiguos y lanza una instancia por tramo, cada una con su ventana de Edge, con `ESPERA_ENTRE_INSTANCIAS_MS` entre arranques. Cada instancia escribe `resultados_parteK.csv` y al final se unen en `resultados.csv`. PRPC acepta varias sesiones del mismo operador (confirmado por Alan el 2026-12-21).

### Qué hace
Por cada fila del XLSX, busca el JPV en la search bar y reasigna el caso al assignee indicado.

### Archivo de entrada (XLSX)
- Columna A: assignee (persona a la que se asigna).
- Columna B: JPV (identificador del caso, lo que se busca).
- Columna C: equipo. Solo se procesan los equipos de `TEAMS_ALLOWED`; el resto queda `OMITIDA`.
- Columna D: tipo de caso. Los tipos `Miscellaneous` y `OFAC` solo se procesan si el equipo es AUTOCV (regla del 2026-11-19); para otros equipos la fila queda `OMITIDA` sin tocar el caso. Excepciones: desde 2026-11-20, `iFX` + `Miscellaneous` (Change case type a Amendment y después Reassign). Desde 2026-11-25, `FX Retail Inv` se reasigna con cualquier tipo: `Miscellaneous` con Change case type a Amendment, y `OFAC` directo a Reassign (`EQUIPOS_TODOS_LOS_TIPOS`). Sin distinguir mayúsculas. Desde 2026-12-02, en el archivo `Distribution.xlsx` (nombre exacto, `ARCHIVO_TODOS_LOS_TIPOS`) se asignan todos los tipos de caso (OFAC, Miscellaneous y cualquier combinación) para AUTOCV, `FX ChaseTr` e iFX. Es un revert de la restricción de solo AUTOCV, pedido por Alan.
- Las demás columnas se ignoran.
- Hoja: `Cases Distribution` o `Distribution` (`XLSX_SHEETS`, nombres exactos, en ese orden). Desde 2026-11-20 se acepta también `Distribution`, porque llegó un XLSX con esa hoja. Si no está ninguna, el script se detiene antes de abrir el navegador (regla del 2026-11-19). Con encabezado (`XLSX_HAS_HEADER`).

### Archivo failed (2026-11-20)
- Se reconoce porque el nombre del archivo contiene `failed` (`FAILED_FILE_MARK`).
- Columna A: Investigator (assignee). Columna B: JPV. Columna E: Sub LOB. No tiene equipo ni tipo de caso.
- La columna E solo tiene dos valores: `12` y `13`. Desde 2026-11-25 se procesan las filas con `12` o `13` (`FAILED_SUB_LOBS`). Antes, solo `12` (2026-11-20).
- Hoja: `Distribution` (confirmado por Alan el 2026-11-20).
- Las demás reglas (Work, Reopen, Reassign) son las mismas que para el archivo normal. Owner: `FX12` o `AutoCV` para Sub LOB 12; `FX13` para Sub LOB 13 (`OWNERS_POR_SUB_LOB`, 2026-11-25, pedido por Alan).

### Flujo por fila
1. Escribe el JPV en la search bar y confirma con Enter (`SEARCH_WITH_ENTER`). Espera `POST_SEARCH_PAUSE_MS`.
2. Abre la pestaña **Work** y verifica el caso. Si la fila no cumple, se saltea sin tocar el caso:
   - Si el asignado actual contiene el ID del bot (`BOT_ID`), se saltea.
   - Si el campo Work no contiene ninguno de los owners permitidos (`OWNERS_ALLOWED`), se saltea.
   - Desde 2026-11-25 los equipos incluyen `FX Retail Inv` sin punto final (`TEAMS_ALLOWED`). Para ese equipo el campo Work tiene que decir `FX13` (`OWNERS_POR_EQUIPO`). Los demás equipos siguen con `FX12` o `AutoCV`. Pedido por Alan.
   - Si el campo Work dice `AutoCV Automation`, se saltea aunque también diga `AutoCV` (`OWNER_NO_REASIGNAR`, regla del 2026-11-20). Se reasigna solo si dice `AutoCV`.
   - Hoja `Prior Cases` (2026-12-02, corrida de las 18 h, pedido por Alan): solo se procesan las filas con el assignee en el listado `listado_nombres.txt` (al lado del script, no se sube, comparación exacta después de `NAME_ALIASES`). Si el nombre no está en el listado, se saltea. Sin filtro de equipo. Se revisan el owner en Work (`FX12` o `AutoCV`), el botón Reopen y la copia. Si la columna D es `Miscellaneous`, se hace Change case type a Amendment si aparece en el menú (no se aplican las reglas de equipo). Si la copia es de Retail (`CIG`/`CAW`), no se asigna y va al reporte de copias. Con copia de Tr, vacía o sin copia reconocida, se asigna.
   - Dos corridas con el mismo `Distribution.xlsx` (2026-12-02, pedido por Alan), con `--corrida mediodia` (por defecto) o `--corrida tarde`:
     - Mediodía: `Prior Cases` por listado de nombres. `Cases Distribution` solo para `FX ChaseTr` (Trader), `AUTOCV`, `iFX` y `FX Retail Inv`, sin listado.
     - Mediodía, `FX ChaseTr` con tipo `Miscellaneous`, `OFAC` o `Unable to Apply credit`: no se reasigna (2026-12-03, pedido por Alan). Va como omitida con motivo descriptivo en el log. El tipo se compara normalizado (sin distinguir mayúsculas, espacios internos colapsados). Si un tipo se parece pero no coincide exacto, queda aviso en el log (2026-12-04).
     - Unable to apply credit (2026-12-11, pedido por Alan): no se reasigna en `Prior Cases`, en las dos corridas (`TIPOS_NO_REASIGNAR_PRIOR_CASES`). En `Cases Distribution`, solo `FX ChaseTr` al mediodía lo bloquea, junto con Miscellaneous y OFAC. Para los demás equipos, no se bloquea.
     - 18 hs: `Prior Cases` y `Cases Distribution` solo por listado de nombres, sin filtro de equipo.
   - Desde 2026-12-02, copias en la pestaña **FXPM Txn** (`COPIAS_POR_EQUIPO`, solo flujo normal; el owner sigue en **Work**). Grupo Retail: `FX Retail Inv`. Grupo Tr: `FX ChaseTr`, `AUTOCV` e `iFX` (2026-12-02, pedido por Alan). Formato de la copia: código de 3 letras seguido de 10 números (2026-12-03, pedido por Alan; `contiene_copia`). Va en mayúsculas, como palabra completa, y nunca aparecen dos copias juntas. Reglas, pedidas por Alan:
     - Sin copia en FXPM Txn (vacía o sin ninguna copia): se asigna al assignee del Excel, si Work está OK. (2026-12-03, pedido por Alan)
     - `FX Retail Inv`: si aparece una copia de Tr (`SWW`, `ATS`, `PAW`, `FDW`, `WLT`, `PDC`, `GAX`, `IFX`), no se asigna. Va al reporte de copias.
     - Tr (`FX ChaseTr`, `AUTOCV`, `iFX`): si aparece `CIG` o `CAW`, no se asigna. Va al reporte de copias.
     - Copia propia del equipo: se asigna.
     - Todas las corridas, grupo Tr (2026-12-04, pedido por Alan): si el assignee está en el listado y el campo Work dice `FX13`, no se reasigna. Va al reporte de copias en violeta.
     - Todas las corridas, Cases Distribution (2026-12-03, pedido por Alan): si el assignee está en `listado_nombres.txt` y el equipo (columna C) no es `FX ChaseTr`, `AUTOCV` ni `iFX`, no se asigna. Va al reporte de copias en violeta. No aplica a Prior Cases. Los assignees del listado son todos del grupo Tr.
     - Todas las corridas (2026-12-03, pedido por Alan), solo para el grupo Tr (`FX ChaseTr`, `AUTOCV`, `iFX`): si el assignee está en `listado_nombres.txt` y la pestaña tiene una copia de Retail (`CIG` o `CAW`), no se asigna. Va al reporte de copias en violeta, con motivo "pertenece a Retail". Vacía se asigna. Las filas de `FX Retail Inv` con `CIG`/`CAW` se asignan. El listado es obligatorio en todas las corridas.
     - El reporte de copias sale al final del run, en una tabla aparte de los errores (estado `COPIA` en `resultados.csv`), en color violeta, con el motivo "pertenece a otro equipo". Pendiente: verificar en la VDI que el texto del panel `FXPM Txn` se lee bien.
   - Si aparece el botón de reabrir (`REOPEN_BUTTON`), se saltea.
   - Suspensión de Retail (2026-12-11, pedido por Alan): ninguna fila de `FX Retail Inv` se reasigna, en ninguna corrida (`EQUIPOS_SUSPENDIDOS`). Esas filas se saltean sin revisarlas y no quedan en `resultados.csv` ni en el log.
   - Archivo failed (2026-12-15, pedido por Alan): solo se procesan las filas cuyo assignee (columna A) está en `listado_nombres.txt`. Reemplaza la suspensión del 2026-12-11. Las reglas de Work y Sub LOB siguen igual.
2a. Si Actions tiene **ReviewPymtPaidCorrectly**, el flujo es: Actions > ReviewPymtPaidCorrectly > Actions > **Cancel this Assignment** > Submit > Actions, y sigue el flujo normal. Pedido por Alan el 2026-11-24.
2b. Optimización del 2026-11-24: una sola espera para que aparezca el menú Actions (en vez de 2 s por cada opción que no está). Pausas bajadas: `POST_SEARCH_PAUSE_MS` 1000 y `STEP_PAUSE_MS` 200. El log muestra el tiempo por fila y los pasos más lentos. Si vuelve a tocar el caso anterior o falla un click, subir las pausas. Reopen sigue esperando 2 s a propósito: un falso negativo reasignaría un caso reabierto.
3. Si el tipo de caso es `CASE_TYPE_TRIGGER` y aparece **Change case type** en Actions, cambia el tipo a `NEW_CASE_TYPE` (se elige por *value*, no por texto visible), hace Submit y vuelve a abrir Actions.
4. **Reassign**: si la opción no está en el menú, prueba en este orden **MessageAttached**, **Step By Step** y **Perform research**. Luego clickea **Reassign**. Cambio pedido por Alan el 2026-11-23: MessageAttached va primero, porque es el flujo directo.
   - Descubrimiento (2026-12-08, confirmado por Alan): en el menú Actions, **Reassign** no está en el primer nivel. Es un `menuitem` dentro de **MessageAttached:** y de **Step By Step:**, y se abre con click o con hover.
   - Desde 2026-12-08 (código en `43c1445`, sin probar en la VDI): se pasa el mouse sobre la alternativa (MessageAttached o Step By Step) y se espera hasta 4 s a que aparezca Reassign. Si no aparece, se clickea la alternativa como respaldo. Si tampoco aparece, el error lo dice. El click primero no se usa porque, según la prueba de Alan, dejaba el menú sin Reassign y el hover después fallaba. El log muestra el detalle completo del error de Playwright.
5. Elige el assignee en el dropdown **operator**. Si el nombre del XLSX no coincide con el de la app, se usa `NAME_ALIASES`.
6. **Submit** y **Close**. No hace falta Save.
7. Espera `PAUSE_BETWEEN_ROWS_MS` antes de la siguiente fila. Se decidió una pausa mínima porque el script iba demasiado rápido.

### Login
- `AUTO_SSO_CLICKS = True`: el script hace los clicks de SSO (**Login with SSO** y **JPMorgan Chase (Default)**).
- Usuario, contraseña y MFA los completa la persona. El script espera hasta `LOGIN_TIMEOUT_MS` a que aparezca la búsqueda.

### Errores y recuperación
- Si una fila falla, guarda `error_fila_N.png`, presiona Escape, recarga y vuelve a la búsqueda.
- Si no logra volver a la búsqueda, detiene la corrida y marca las filas restantes como `NO PROCESADA`.
- Un assignee que no existe en el dropdown deja la fila en `ERROR` y el script sigue.

### Salida: `resultados.csv`
Estados: `OK`, `ERROR`, `OMITIDA` (equipo fuera de `TEAMS_ALLOWED`) y `NO PROCESADA` (la corrida se detuvo antes).

### Uso (VDI)
Se corre desde la carpeta `asignar-casos-empleados` con el XLSX del día, por ejemplo `python ui_automation.py "Distribution.xlsx"`. El archivo de la mañana y el de la tarde tienen nombres distintos; el de *failed* se reconoce porque su nombre contiene `failed` (`FAILED_FILE_MARK`) y se lee con sus propias columnas (ver sección 3, "Archivo failed"). Las instrucciones paso a paso para personas no técnicas están en `INSTRUCCIONES.MD`.

### Documentación de apoyo
- `FLUJOS_PEGA.md` (en la carpeta): selectores, orden de pasos y funciones reutilizables de PRPC. Sirve de referencia para otras automatizaciones de Pega.

## 4. reasignar-casos-pega-lob (borrador)

### Qué hace
Reasigna cada caso a la work queue que corresponde a su LOB.

### Archivo de entrada (XLSX)
Dos formatos, elegidos con `python ui_automation.py anterior` o `nuevo` (2026-12-02):
- `anterior` (`FORMATO_DEFAULT`): A (**Comments**) = LOB; B = solo para el caso especial; C (**ID**) = JPV.
- `nuevo`: A (**Comments**) = LOB; B (**ID**) = JPV. Sin caso especial.
- Cada formato tiene su ruta en `XLSX_RUTAS` de `config_local.py`. Ninguna ruta ni archivo se sube al repo.

### Reglas de negocio
- `Corp&FI` → work queue `WDPCTSTWRKFX12` (en los dos formatos).
- Formato anterior: `Retail` → `WDPCTSRWRKFX13`. Formato nuevo: `FX Retail` → `WDPCTSRWRKFX13` (2026-12-02).
- `Unknown` (o cualquier otro valor de A) no tiene work queue: la fila se omite.
- Nota en la basket (2026-12-04): después de asignar el caso a su basket, se agrega una nota. El texto sale de la columna D. Si D está vacía, sale de la columna E. Las dos columnas son excluyentes: nunca se combinan. En `DRY_RUN` no se agrega nota, porque no hay Submit. Si D y E están vacías, se omite la nota y el detalle de la fila lo dice. Orden confirmado en la app (2026-12-04): Actions > Reassign > basket correspondiente > Submit > Add > Attach a note > Subject ("Alteryx - " + texto de D o E) > Note > Submit > Close. Pendiente: confirmar si la regla es igual en los dos formatos y qué texto va en Note. Note lleva el mismo texto que Subject (2026-12-10). Después de escribir Subject y Note se desmarca la checkbox Notify Owner (2026-12-15).
- Work queue FX13 (2026-11-18): el value correcto es `WDPCTSRWRKFX13` (con `SR`, no `ST`). Lo confirmó Alan en la app. FX12 sigue siendo `WDPCTSTWRKFX12`.
- **Caso especial (en pausa desde 2026-11-18):** si A es `To check` **y** B es `FX Retail Inv` a la vez, iría a `WDPCTSRWRKFX13`. Mientras esté en pausa (`FORMATOS["anterior"]["caso_especial_activo"] = False`), esas filas se omiten. Solo existe en el formato anterior. Si solo se cumple una de las dos, la fila se omite.
- El caso solo se reasigna si su case owner es exactamente `FX1213`. Hoy la validación busca ese valor como palabra completa dentro del panel Work; falta pasarla a igualdad exacta con el locator del campo **Case owner**.

### Flujo
1. La basket se abre como popup desde el dropdown **View Queue for** de la ventana principal (confirmado con codegen el 2026-11-18). Hace click en el JPV dentro de la basket.
2. El caso se abre en la ventana principal de Pega, dentro de iframes `PegaGadget*`.
3. Pestaña Work, verificación del owner.
4. **Actions** > **Reassign** (la opción está dentro del menú Actions, es un menuitem). Si Reassign no aparece en el menú, **MessageAttached** y después **Reassign**; si tampoco, **Perform research** (con el nombre del empleado después) y **Reassign**. Orden actualizado el 2026-11-23 (antes era Perform research primero, desde 2026-11-18).
5. Elige la work queue en el dropdown **Work Queue** (`label=Work Queue`, por `value`).
6. **Submit** y **Close**. En modo simulación, **Close** y **Discard** (no se guarda nada).

### Salida: `resultados.csv`
Estados: `SIMULADO` (DRY_RUN), `OK`, `ERROR`, `OMITIDA` (owner distinto de `FX1213`, sin work queue según A y B, o JPV vacío) y `NO PROCESADA`.

### Configuración
- `DRY_RUN = False` desde 2026-11-18: el script hace Submit y Close de verdad. Antes estaba en `True` (Close y Discard). Se cambió a pedido del usuario, con los selectores PLACEHOLDER todavía sin validar.
- `ZOOM_BASKET = 0.5` (2026-11-18): la basket se achica al 50% por CSS al cargarla, para que entren más filas y el scroll sea más corto. Alan confirmó que el zoom manual funciona. Si se hace Ctrl + - a mano en el mismo sitio, el efecto se suma: poner `None`.
- `JPV_LINK_NTH = 2`: índice del link del JPV en la basket, según codegen. Confirmado el 2026-11-18.
- `FORMATOS["anterior"]["caso_especial_activo"] = False`: pausa del caso "To check" (formato anterior). Decidido el 2026-11-18 para testear.
- Ventana maximizada (2026-11-18): con el navegador en tamaño chico no aparece el dropdown **View Queue for**. Por eso el script abre el navegador maximizado (`MAXIMIZAR_VENTANA = True`).
- Grilla de la basket (2026-11-18): tiene muchos JPV y hay que bajar para verlos. El scroll se hace por JavaScript sobre los contenedores con scroll, no con la rueda del mouse (la rueda no llegaba a la grilla). Desde 2026-11-18 recorre la grilla desde arriba en pasos chicos y revisa después de cada paso hasta el final; se probó sobre una grilla de prueba local. El click va sobre el link visible del JPV (no sobre el elemento número 2, que puede no ser el visible). El script busca bajando y, si no aparece, desde el inicio. La basket se maximiza por CDP (`Browser.setWindowBounds`). Pendiente de verificar contra Pega.
- Multiinstancias (2026-12-02): igual que en la A, `INSTANCIAS = 10` desde 2026-12-21 (antes 2; `--instancias N`). Cada ventana de Edge hace su propio login y procesa un tramo contiguo del XLSX. Las instancias hijas esperan el menú de Pega en vez de pedir Enter en la terminal. PRPC acepta varias sesiones del mismo operador (confirmado por Alan el 2026-12-21).
- `DRY_RUN = False` se mantiene (confirmado por Alan el 2026-12-21).
- Instrucciones (2026-11-19): `INSTRUCCIONES.MD` cubre las dos automatizaciones, cada una en su sección. La B (reasignar-casos-pega-lob) tiene instrucciones de uso diario, separadas de la A.
- Excel (2026-11-19): el XLSX se lee directo de la carpeta de red del equipo, sin copiarlo a la carpeta del script. Desde 2026-12-02 las rutas van en `XLSX_RUTAS` de `config_local.py` (una por formato) y no se suben al repo. `anterior` y `nuevo` eligen archivo y formato; con una ruta, se usa `--formato` (por defecto, `FORMATO_DEFAULT`). Sin argumento, se usa `XLSX_RUTA`.
- Actions (2026-11-23): en la automatización B, si Reassign no está en el menú, primero se prueba **MessageAttached** (Reassign dentro), y después **Perform research**. Mismo orden que en la A, pedido por Alan. Finalizar sigue igual: Submit y Close.
- Modo prueba (2026-11-19): `--buscar JPV` buscaba un JPV sin reasignar. Quitado el 2026-12-22: la búsqueda por la barra ya es el flujo normal.
- Basket (2026-11-18): la grilla tiene paginación al final (botones Next y Previous), confirmado por Alan. Cada búsqueda de JPV empieza en la página 1, recorre la página de arriba hacia abajo y pasa a la siguiente hasta la última. Si no aparece, la fila se omite y la siguiente fila arranca otra vez desde la página 1. Puede estar dentro de un iframe de la basket, así que el script busca y hace scroll en la página y en todos sus frames. Los selectores de Next y Previous son suposiciones, a validar en la VDI. Si un JPV no aparece, `diagnostico_basket.txt` indica en qué frame está el texto.
- Case owner (2026-11-18): el valor que tiene que figurar en el caso para reasignarlo pasó a ser `FX1213`. Antes se había definido como `TSFX1213`.
- Criterio de omisión (2026-11-18): si el JPV no aparece en la basket, la fila queda `OMITIDA` y el script sigue con la siguiente.
- Login y basket automáticos (2026-11-18): el script hace los clicks de SSO, espera el Enter después del login y abre la basket (My teams > View Queue for). `BASKET_QUEUE_VALUE = "WDPCTSXWRKFX1213"`, confirmado el 2026-11-18.
- `WORK_QUEUE_SELECTOR = 'internal:label="Work Queue"i'` (mismo criterio que `get_by_label` del codegen).

## 4 bis. limpieza-fx12 (borrador)

### Qué hace
Recorre la basket FX12 (al abrirla solo muestra FX12) y limpia cada caso según reglas. Las reglas se van sumando de a una.

### Decisiones (2026-12-08)
- No usa XLSX: procesa todos los casos de la basket, caso a caso.
- Regla 1: si el texto `PAYPAL` aparece en cualquier parte de la tab **Overview** del caso (búsqueda por "contiene"), cambiar el case type a **Beneficiary Claims Non-Receipt** (Actions > Change case type, Submit) y después reasignar a la basket **FXACH** (Actions > Reassign, Submit y Close).
- Caso que no cumple ninguna regla: no se toca y queda `OMITIDA` en `resultados.csv`.
- Sin modo simulación desde 2026-12-10: reasigna de verdad.
- Login: el script hace los clicks de SSO, como en `asignar-casos-empleados`. Navegador: `msedge`.

### Reasignar a persona, antes de la limpieza (2026-12-15)
- Primero se leen todos los JPV de la basket FX12, sin filtro.
- Work type en la grilla de la basket (columna 7). Si es Return of funds, no se reasigna: el caso queda en la basket.
- Si el JPV está en la primera hoja del Excel de reasignación y la columna A tiene un owner que está en el listado de nombres, se reasigna a esa persona (dropdown "operator").
- Si no hay owner, no está en el listado o no se encuentra el JPV en el Excel: el caso queda en la basket y se deja un mensaje en la terminal.
- Después se aplica el filtro de Miscellaneous y corre la limpieza PAYPAL sobre lo que quedó.
- El Excel y su ruta van en `config_local.py` (no se sube).

### Reglas nuevas (2026-12-21)
- Se entra a los casos con Work Type `Statement Credit` o `Return of funds`, y a ellos se les aplican las reglas de abajo. Pendiente: si Return of funds sigue fuera de la reasignación a persona, y cómo entra a la limpieza PAYPAL.
- FXPM Txn: si aparece `CIG` o `CAW` como palabra completa, en mayúsculas, el caso va a la work queue `WDPCTSRWRKFX13`. Tiene prioridad sobre PAYPAL, sin cambio de case type (pedido por Alan).
- GFP Txn: si un monto en USD es mayor o igual a 50,000.00, se deja una nota con Subject y Note `Over 50,000.00/USD`. El monto se lee del texto de la pestaña (`Debit Amount` / `Credit Amount`, formato `50,000.00/USD`).
- Parties, primera fila de la grilla: si el nombre de un cliente de la lista de SharePoint (columna `Client Full Name`) está contenido en el texto de esa fila, se deja una nota con Subject `Special client` y Note `Special Client`. Coincidencia por contiene, sin distinguir mayúsculas.
- Las notas usan el mismo flujo que la automatización de reasignar, y el caso queda en la basket. Si un caso cumple varias reglas de nota, se dejan todas.
- Mini informe al final: solo en la terminal, con JPV y acción realizada.
- La lista de SharePoint es una página `.aspx`. La URL y el acceso van en `config_local.py`, no en el repo. Pendiente: URL y cómo leer la lista.

### Confirmaciones (2026-12-21)
- Statement Credit y Return of funds quedan fuera de la reasignación a persona (fase 1). Con estos casos solo se dejan notas (2026-12-21, pedido por Alan).
- La regla de CIG/CAW a FX13 aplica a todos los casos, no solo a Statement Credit y Return of funds (2026-12-21, pedido por Alan).
- Statement Credit y Return of funds con PAYPAL en Overview van directo a FX13, sin cambio de case type ni FXACH.
- Las notas de monto y de cliente especial dejan el caso en la basket.
- Los nombres de la lista de SharePoint se comparan con la primera fila de Parties por contiene. Pendiente: confirmar la tabla de SharePoint y la fila de Parties con codegen.
- El informe final sale solo por terminal, con JPV y acción realizada.

### Valores confirmados (2026-12-09)
- Basket FX12 (`View Queue for`): `WDPCTSTWRKFX12`.
- Work queue FXACH: `WDPCTSXWRKFXACH`.
- Value de Beneficiary Claims Non-Receipt en Change case type: `JPM-Work-Shared-WDPC-Exp-BCNR`.

### Decisiones (2026-12-10)
- Los casos PAYPAL siempre son de la categoría Miscellaneous. Se va a filtrar la basket por Miscellaneous antes de recorrerla.
- El filtro se aplica después de maximizar la basket y de la fase de reasignar (orden actualizado el 2026-12-15).
- Al reasignar un caso PAYPAL a FXACH, el JPV queda impreso en la terminal.
- Si Actions no tiene Change case type, busca Reassign y reasigna directo, sin cambiar el case type.

### Pendientes de esta automatización
- Confirmar con codegen los selectores `PLACEHOLDER`: la pestaña Overview y su panel.
- Confirmar con codegen los pasos del filtro por Miscellaneous.
- Probar el flujo completo en la VDI, con un caso de prueba.
- Confirmar si Return of funds también se excluye de la limpieza PAYPAL. Hoy el código lo excluye (supuesto, sin confirmar).
- Probar la fase de reasignar en la VDI con `--limite 1` y revisar que el Excel (columnas A y B, primera hoja) se lea bien.
- Alan tiene que poner la ruta real del Excel de reasignación en `config_local.py` (`RUTA_EXCEL_REASIGNACION`).
- Definir cómo queda PAYPAL en Statement Credit y Return of funds. Alan dijo que si es PAYPAL va directo a FX13 (pendiente de confirmar).

## 5. mails-sin-responder

### Qué hace
Para un día (por defecto hoy, o el que se pase con `-Fecha`), lee los mails recibidos en casillas compartidas de Outlook y arma un reporte con los que nadie del equipo respondió. **Solo lee**: no marca, mueve ni borra mails.

### Requisitos
- Outlook de escritorio (clásico) abierto en la VDI, con permiso de lectura sobre las casillas. El nuevo Outlook no permite que otros programas lean los mails.
- PowerShell. Si la VDI bloquea scripts `.ps1`, el README tiene la alternativa.

### Cómo se decide que un mail está respondido (mismo día)
1. Outlook lo marca como respondido o respondido a todos (vale sin importar quién respondió).
2. Hay un mail posterior en la misma conversación, en los Enviados de la casilla o en los de la persona que corre el script.
3. Llegó a la casilla un mail de alguien de `$Equipo` en la misma conversación, después del original (respuesta a todos con la casilla en copia).

Se ignoran: mails del propio equipo, respuestas automáticas, avisos de entrega, invitaciones, remitentes tipo `noreply`, y los remitentes y asuntos de `$RemitentesIgnorados` y `$AsuntosIgnorados`.

### Configuración (sección `CONFIGURACIÓN` del `.ps1`)
- `$Casillas` (obligatorio): casillas compartidas tal como aparecen en Outlook. Se puede agregar `'PERSONAL'`.
- `$Equipo` (recomendado): correos SMTP de quienes responden desde las casillas. **Hoy está vacío.**
- `$IncluirSubcarpetas = $true`: revisa también las subcarpetas de la Bandeja de entrada.
- `$SoloSiEstaEnPara = $false`, `$ContarReenvioComoRespuesta = $false`, `$AgruparPorConversacion = $true`.

### Salida
- `reporte_no_respondidos_AAAA-MM-DD.html`: resumen por casilla y detalle. Se abre al terminar.
- `reporte_no_respondidos_AAAA-MM-DD.csv`: detalle para Excel (casilla, hora de recepción, remitente, asunto, carpeta, si estaba en Para o CC, horas sin respuesta y mails del hilo sin responder).

### Uso
Abrir Outlook y hacer doble click en `ejecutar.bat`. Para otro día: `ejecutar.bat -Fecha AAAA-MM-DD`.

### Límites conocidos
- No detecta una respuesta de un compañero desde su casilla personal, sin la compartida en copia y sin responder el mail original.
- No detecta una respuesta enviada como mail nuevo con otro asunto.

### Diagnóstico de la primera corrida
Al revisar un caso concreto se vio que casi todas las respuestas del equipo llegan como mails recibidos en la casilla compartida. Con `$Equipo` vacío, esas respuestas no cuentan y los mails quedan como pendientes. Por eso el reporte marcaba como pendientes casi todos los casos que sí tenían respuesta. La corrección es completar `$Equipo`.

## 6. Reglas de trabajo acordadas

- **Commits y push:** solo cuando la persona lo pide explícitamente. Mensajes de commit en español, cortos y descriptivos.
- **Cambios terminados:** se mergean siempre a `main` (fast-forward) y se pushean. Esta regla vale para todo cambio futuro en AutoJP.
- **Ejecución contra la app real:** no correrla sin confirmación. El usuario la ejecuta en su propia terminal (VDI), porque pide login SSO y MFA.
- **Verificación mínima:** `python -m py_compile <script>` antes de dar un cambio por listo. Si Playwright está instalado, probar con un XLSX de prueba local.
- **Stack:** Python 3.9+, Playwright (API sincrónica), `openpyxl` para leer XLSX. Sin dependencias nuevas sin preguntar.
- **Entrada:** siempre `.xlsx`. No se aceptan CSV ni XLS.
- **Datos sensibles:** los XLSX (`*.xlsx`), `resultados.csv`, `error_fila_*.png`, los reportes de Outlook y `config_local.py` están en `.gitignore` y no se suben. No pegar datos reales en commits, issues ni servicios externos.
- **Credenciales:** nunca guardar usuarios, contraseñas, tokens ni cookies en el repo.
- **Instrucciones para el equipo:** que bajen el repo con `git clone`, no con ZIP.
- **Idioma:** todo el contenido en español rioplatense (voseo). Los nombres de variables y funciones de Python, en inglés.
- **Preguntas al usuario:** una sola pregunta concreta cuando falta un dato. Confirmar antes de algo difícil de revertir (push, borrar, cambiar el formato de entrada).

## 7. Instalación y configuración (resumen)

1. `git clone https://github.com/AlanGarber/AutoJP.git`.
2. `pip install playwright openpyxl`.
3. Usar el navegador ya instalado: `BROWSER_CHANNEL = "msedge"` (o `"chrome"`). Si no hay navegador, `playwright install chromium` (puede fallar por la red corporativa; en ese caso, pedir el proxy a IT).
4. Copiar `config_local.example.py` como `config_local.py` y completar `APP_URL`. Este archivo no se sube.
5. Sacar selectores con codegen: `playwright codegen --channel msedge <URL>`. Si la app es interna, hace falta la VDI o la VPN.

## 8. Historial de decisiones (resumido)

- **Tecnología:** se eligió Python con Playwright en lugar de Selenium, por la espera automática y por `codegen`. Si la app fuera de escritorio o Citrix, Playwright no serviría y habría que usar pyautogui o pywinauto.
- **Repo:** se creó AutoJP y se reorganizó en una carpeta por automatización, con un README raíz como índice.
- **Renombrado:** la primera automatización se llamaba `ui-desde-csv` y pasó a `asignar-casos-empleados`.
- **Entrada:** el archivo cambió de CSV a XLSX. Primera columna, assignee; segunda, JPV.
- **Login:** se agregaron los clicks automáticos de SSO. Usuario, contraseña y MFA los completa la persona.
- **Ritmo:** se agregó una pausa entre filas porque el script iba demasiado rápido.
- **Pega:** se diagnosticó la estructura. La basket es un popup y el caso se abre en la ventana principal, con los controles dentro de iframes `PegaGadget*`. Por eso el script trabaja con dos páginas.
- **2026-11-18, reasignar-casos-pega-lob:** se confirmó con codegen el flujo de work queue. Retail → `WDPCTSRWRKFX13` y el índice del JPV en la basket quedaron confirmados. Se decidió que el caso especial "To check" queda en pausa para testear el resto del flujo.
- **2026-12-02, reasignar-casos-pega-lob:** conviven dos formatos de XLSX, `anterior` (por defecto) y `nuevo`, elegidos por argumento sin tocar código. El caso especial "To check" existe solo en el formato anterior y sigue en pausa. Pedido de Alan.
- **2026-11-19, asignar-casos-empleados:** los tipos `Miscellaneous` y `OFAC` solo se reasignan si el equipo es AUTOCV. Para otros equipos, la fila se omite sin tocar el caso. Pedido de Alan.
- **Outlook:** `mails-sin-responder` se creó y se revisó su código. Quedó como solo lectura.
- **Instrucciones para el equipo:** se quitó la opción de ZIP. Se usa solo `git clone`.
- **2026-12-21, todas las automatizaciones:** decisión de usar un solo runner en Python que lance cada automatización desde un punto de entrada. Objetivo: bajar la cantidad de corridas. Todavía no hay código; el diseño va antes de tocar los scripts.
- **2026-12-21, asignar-casos-empleados y reasignar-casos-pega-lob:** `INSTANCIAS = 10` y `DRY_RUN = False` en el código. El cambio de código (sin commit todavía) espera pedido explícito de Alan para commitear. `limpieza-fx12` no tiene instancias; `mails-sin-responder` es PowerShell y no aplica.

## 9. Pendientes abiertos

### Runner único (2026-12-21)
- Envoltorio `autojp.py` en la raíz (2026-12-21): lanza cada automatización desde su carpeta, con `python autojp.py <job> [args]`. Jobs: `asignar`, `fx1213` (antes `reasignar`), `limpiezaEOD` (antes `limpieza`), `outlook`. Renombrados el 2026-12-21, pedido por Alan; las carpetas no cambiaron. No cambia los scripts. Falta probarlo en la VDI, sobre todo `outlook` (PowerShell).
- Decidir si el runner comparte la sesión del navegador entre automatizaciones. Hoy cada script hace su propio login SSO y MFA, así que cada corrida (y cada instancia en paralelo) pide MFA de nuevo. Compartir sesión reduce logins, pero exige sacar el login a un módulo común.
- El Programador de tareas de Windows solo sirve para lanzar. El usuario completa usuario, contraseña y MFA, así que las corridas de Pega y de asignar no son desatendidas.
- `mails-sin-responder` es el candidato a correr sin intervención: su README pide Outlook de escritorio abierto y no menciona login SSO. Falta confirmarlo en la VDI.

### asignar-casos-empleados
- Problema con el botón **Actions** en el segundo caso: su estructura no coincide con el selector. Quedó pendiente de revisar el HTML o el codegen de ese botón.
- Archivo de *failed* implementado (2026-11-20): hoja `Distribution`, Sub LOB `12` (2026-11-20) y `13` desde 2026-11-25. Falta probarlo en la VDI.
- Prior Cases: pendiente definir cómo identificar las filas de Retail para suspenderlas (2026-12-11). Hoy la hoja no tiene columna de equipo. Opciones: una columna del Excel, o revisar el caso (copia CIG/CAW u owner FX13). Hoy las filas de Prior con copia CIG/CAW van al reporte de copias.
- Falla en el paso **Reassign** (reportada por Alan el 2026-12-08, en filas Retail y de otros equipos). El fix con hover primero está en `43c1445`. Pendiente: confirmar en la VDI con el log nuevo. Si sigue fallando, revisar el detalle completo del error.

### reasignar-casos-pega-lob
- Cambiar la validación del owner a igualdad exacta, con el locator del campo **Case owner** en la pestaña Work.
- Confirmar los selectores `PLACEHOLDER` contra la app real.
- Caso especial "To check" en pausa (`FORMATOS["anterior"]["caso_especial_activo"] = False`). Antes de reactivarlo, confirmar que TSFX13 = `WDPCTSRWRKFX13` y si la validación de owner aplica también a ese caso.
- Validar selectores y el campo Case owner en la VDI, con casos de prueba controlados (DRY_RUN ya está en `False`).
- Flujo de nota (2026-12-04): implementar el orden confirmado y la lectura de la columna D o E. Definir el texto de Note.
- Diseño B como A (2026-12-22): la B funciona igual que la A, pero con una LOB en lugar de un assignee. Busca cada JPV en la search bar (mismos selectores que la A: `SEARCH_INPUT`, `SEARCH_WITH_ENTER`), revisa el caso y lo reasigna a la work queue de su LOB. Supuesto a confirmar: después de buscar el caso se abre directo, como en la A. La B también revisa que el owner sea `FX1213` en la pestaña Work antes de reasignar (2026-12-22).
- Búsqueda directa (2026-12-22): en vez de abrir la basket 1213, buscar cada JPV del Excel en la barra de búsqueda de Pega. Implementado en la rama `busqueda-directa-b` (2026-12-22), sin probar contra Pega: usa los selectores de la barra de búsqueda de la A y mantiene la validación del owner `FX1213`. Pendiente: confirmar en la VDI que al buscar el caso se abre directo.

### mails-sin-responder
- Completar `$Equipo` con los correos de quienes responden desde las casillas. Para copiarlos, abrir un mail de cada persona y tomar la dirección del campo "De" (no el nombre).
- Volver a correr el mismo día y comparar cuántos pendientes bajan.
- Propuesta sin implementar: agregar contadores de diagnóstico al reporte (cuántos Enviados se leyeron por casilla, cuántos mails tienen marca de respondido, cuántos se resolvieron por marca y cuántos por hilo). Sirve para ver dónde se pierden las respuestas.

## 10. Cómo retomar el trabajo

1. Leer este documento, el `README.md` raíz y `CLAUDE.md`.
2. Leer el README de la automatización que se va a tocar.
3. Antes de tocar código, verificar el estado con `git status` y `git log`.
4. Al terminar un cambio: `py_compile`, commit en español, y merge a `main` solo si la persona lo pidió.
