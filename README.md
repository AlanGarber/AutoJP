# AutoJP

Repositorio de automatizaciones para el flujo diario del equipo. Cada automatización está en su propia carpeta con su propio README.

## Automatizaciones

| Carpeta | Qué hace |
|---|---|
| [`asignar-casos-empleados`](asignar-casos-empleados/README.md) | Asigna casos a cada empleado en una UI web según un XLSX, fila por fila. |
| [`mails-sin-responder`](mails-sin-responder/README.md) | Arma un reporte diario con los mails de las casillas compartidas de Outlook que nadie del equipo respondió. |
| [`reasignar-casos-pega-lob`](reasignar-casos-pega-lob/README.md) | Reasigna casos de Pega a la basket de cada LOB, fila por fila, desde un XLSX. Borrador. |
| [`limpieza-fx12`](limpieza-fx12/README.md) | Recorre la basket FX12 de Pega caso a caso. Regla: si Overview tiene PAYPAL, cambia el case type y reasigna a FXACH. Borrador. |

## Correr las automatizaciones

Desde esta carpeta raíz, con el runner `autojp.py`:

```
python autojp.py list
python autojp.py asignar Distribution.xlsx --corrida tarde
python autojp.py reasignar nuevo
python autojp.py limpieza --limite 1
python autojp.py outlook -Fecha 2026-12-20
```

Todo lo que va después del nombre se pasa al script de esa automatización. Cada script corre desde su carpeta, y las rutas de archivos que existen desde la raíz se resuelven solas. Las opciones de cada automatización están en su README.

## Agregar una nueva

1. Creá una carpeta nueva con un nombre descriptivo, en minúsculas y con guiones.
2. Adentro, poné el script y un `README.md` con instalación, configuración y uso.
3. Sumala a la tabla de arriba.
