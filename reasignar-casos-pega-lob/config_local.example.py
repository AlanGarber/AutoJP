# Copiá este archivo como config_local.py (en esta misma carpeta) y completá los valores reales.
# config_local.py está en .gitignore: ni la URL ni la ruta de red se suben al repo.

# URL real de Pega
APP_URL = "https://URL-REAL-DE-PEGA"

# Rutas de los XLSX de casos por LOB (carpeta de red), una por formato.
# "anterior" se usa con: python ui_automation.py anterior
# "nuevo" se usa con:    python ui_automation.py nuevo
XLSX_RUTAS = {
    "anterior": r"\\SERVIDOR\CARPETA\archivo_anterior.xlsx",
    "nuevo": r"\\SERVIDOR\CARPETA\archivo_nuevo.xlsx",
}

# Ruta por defecto (sin argumentos: python ui_automation.py). Se lee con FORMATO_DEFAULT.
XLSX_RUTA = r"\\SERVIDOR\CARPETA\archivo_anterior.xlsx"
