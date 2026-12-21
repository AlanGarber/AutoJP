# Copiá este archivo como config_local.py (en esta misma carpeta) y completá los valores reales.
# config_local.py está en .gitignore: ni la URL ni la ruta de red se suben al repo.

# URL de PRPC
APP_URL = "URL DE PRPC"

# Ruta del XLSX de casos por LOB (carpeta de red).
# "nuevo" se usa con: python ui_automation.py nuevo
XLSX_RUTAS = {
    "nuevo": r"\\SERVIDOR\CARPETA\FX1213 Output.xlsx",
}

# Ruta por defecto (sin argumentos: python ui_automation.py). Se lee con FORMATO_DEFAULT.
XLSX_RUTA = r"\\SERVIDOR\CARPETA\FX1213 Output.xlsx"
