"""
CONFIGURACION MENSUAL — IDD-20251114194324
==========================================
Para generar los reportes de un nuevo mes, editar SOLO las 3 variables
de la seccion CONFIGURACION y luego ejecutar:

    py generar_todo.py

Los archivos RC01-RC04 se detectan automaticamente dentro de DIR_BASE.
"""

from pathlib import Path

# ============================================================
# CONFIGURACION — Cambiar estas variables para cada nuevo mes
# ============================================================

MES_ANALISIS   = "Marzo 2024"    # Mes de los RC08 diarios a analizar
MES_REFERENCIA = "Febrero 2024"  # Mes anterior (fuente de RC01-RC04)

# Carpeta donde estan los archivos RC01-RC04 de referencia
DIR_BASE = Path(r"C:\RC08\MARZO 2024")

# Carpeta donde estan los RC08 diarios a analizar.
# Si los RC08 corregidos estan en una subcarpeta, especificarla aqui.
# Si estan en DIR_BASE, dejar como: DIR_BASE
DIR_RC08_OVERRIDE = DIR_BASE / "RC08-MAR-FIX"

# ============================================================
# NO MODIFICAR A PARTIR DE AQUI
# ============================================================

# Ejemplo para Abril 2024 (RC08 en la misma carpeta que los RC):
#   MES_ANALISIS      = "Abril 2024"
#   MES_REFERENCIA    = "Marzo 2024"
#   DIR_BASE          = Path(r"C:\RC08\ABRIL 2024")
#   DIR_RC08_OVERRIDE = DIR_BASE   # <- sin subcarpeta

def _unico(patron):
    """Encuentra un unico archivo que coincida con el patron en DIR_BASE."""
    resultados = sorted(DIR_BASE.glob(patron))
    if not resultados:
        raise FileNotFoundError(
            f"\nNo se encontro ningun archivo con patron '{patron}' en:\n  {DIR_BASE}"
        )
    if len(resultados) > 1:
        nombres = [r.name for r in resultados]
        raise ValueError(
            f"\nMultiples archivos para '{patron}' en {DIR_BASE}:\n  {nombres}"
            "\nRenombrar o eliminar los duplicados antes de continuar."
        )
    return resultados[0]


ARCHIVO_RC01   = _unico("RC01 *.xlsx")
ARCHIVO_RC02   = _unico("RC02 *.xlsx")
ARCHIVO_RC03   = _unico("RC03 *.xlsx")
ARCHIVO_RC04   = _unico("RC04 *.xlsx")
DIR_RC08       = DIR_RC08_OVERRIDE
DIR_RESULTADOS = Path(r"C:\RC08\resultados")

UMBRAL_DIAS    = 31   # Dias de diferencia para clasificar como inconsistencia SB

# Slug para nombres de archivos de salida: "marzo_2024", "abril_2024", etc.
SLUG = MES_ANALISIS.lower().replace(" ", "_")
