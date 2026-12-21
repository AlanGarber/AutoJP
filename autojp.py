#!/usr/bin/env python3
"""
Runner unificado de AutoJP. Lanza cada automatización desde la carpeta raíz.

Uso:
    python autojp.py list
    python autojp.py asignar Distribution.xlsx --corrida tarde
    python autojp.py fx1213 nuevo --instancias 3
    python autojp.py limpiezaEOD --limite 1
    python autojp.py outlook -Fecha 2026-12-20

Todo lo que va después del nombre del job se pasa tal cual al script. Cada script corre con su
carpeta como directorio de trabajo, igual que si lo ejecutaras a mano desde ahí. Las rutas de
archivos que existen desde la carpeta raíz se convierten a rutas absolutas para que no se rompan.

La entrada y salida (Enter, login SSO, MFA) va directo a esta terminal. El runner no cambia nada
de los scripts: solo los lanza y devuelve su código de salida.
"""

import subprocess
import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parent

JOBS = {
    "asignar": {
        "carpeta": "asignar-casos-empleados",
        "archivo": "ui_automation.py",
        "motor": "python",
        "descripcion": "Asigna casos en Pega desde un XLSX (corridas mediodía y tarde).",
    },
    "fx1213": {
        "carpeta": "reasignar-casos-pega-lob",
        "archivo": "ui_automation.py",
        "motor": "python",
        "descripcion": "Reasigna casos de Pega a la basket de cada LOB, desde un XLSX.",
    },
    "limpiezaEOD": {
        "carpeta": "limpieza-fx12",
        "archivo": "ui_automation.py",
        "motor": "python",
        "descripcion": "Limpia la basket FX12 caso a caso (regla PAYPAL).",
    },
    "outlook": {
        "carpeta": "mails-sin-responder",
        "archivo": "reporte_no_respondidos.ps1",
        "motor": "powershell",
        "descripcion": "Reporte de mails de casillas compartidas sin responder.",
    },
}


def listar() -> None:
    print("Automatizaciones disponibles:")
    for nombre, job in JOBS.items():
        print(f"  {nombre:<13} {job['descripcion']}")


def comando_de(job: dict) -> list:
    """Comando base para lanzar el script del job (sin argumentos)."""
    if job["motor"] == "python":
        return [sys.executable, job["archivo"]]
    return ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", job["archivo"]]


def argumentos_absolutos(args: list) -> list:
    """Convierte en absoluta cada ruta que exista desde donde se ejecutó el runner."""
    resueltos = []
    for arg in args:
        ruta = Path(arg)
        if not arg.startswith("-") and ruta.exists():
            resueltos.append(str(ruta.resolve()))
        else:
            resueltos.append(arg)
    return resueltos


def correr(nombre: str, args: list) -> int:
    job = JOBS[nombre]
    carpeta = RAIZ / job["carpeta"]
    if not (carpeta / job["archivo"]).is_file():
        print(f"No encuentro {job['carpeta']}/{job['archivo']}", file=sys.stderr)
        return 2

    comando = comando_de(job) + argumentos_absolutos(args)
    print(f"[autojp] {nombre} en {job['carpeta']}: {' '.join(comando[1:])}", flush=True)
    try:
        return subprocess.call(comando, cwd=carpeta)
    except FileNotFoundError:
        print(f"No encuentro el programa '{comando[0]}' para lanzar {nombre}.", file=sys.stderr)
        return 2
    except KeyboardInterrupt:
        print("[autojp] Interrumpido por el usuario.", file=sys.stderr)
        return 130


def main(argv: list) -> int:
    if not argv or argv[0] in ("-h", "--help", "help"):
        print(__doc__)
        listar()
        return 0
    if argv[0] == "list":
        listar()
        return 0
    nombre, args = argv[0], argv[1:]
    if nombre not in JOBS:
        print(f"Job desconocido: {nombre}", file=sys.stderr)
        listar()
        return 2
    return correr(nombre, args)


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
