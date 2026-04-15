"""
Generador de reportes mensual — IDD-20251114194324
===================================================
Genera todos los reportes del mes configurado en configuracion.py:

  1. Consolidado Tarjeta   → resultados/consolidado_tarjeta_SLUG.xlsx
  2. Comparacion Mora      → resultados/inconsistencias_mora_SLUG.xlsx
                           → resultados/presentacion_SLUG.xlsx

Uso:
    py generar_todo.py

Para cambiar de mes, editar configuracion.py (solo 3 lineas).
"""

import sys
from pathlib import Path

# Agregar carpeta reportes/ al path para importar los modulos
sys.path.insert(0, str(Path(__file__).parent / "reportes"))

import configuracion as cfg

print("=" * 60)
print(f"  MES ANALISIS  : {cfg.MES_ANALISIS}")
print(f"  MES REFERENCIA: {cfg.MES_REFERENCIA}")
print(f"  CARPETA       : {cfg.DIR_BASE}")
print(f"  RC01: {cfg.ARCHIVO_RC01.name}")
print(f"  RC02: {cfg.ARCHIVO_RC02.name}")
print(f"  RC03: {cfg.ARCHIVO_RC03.name}")
print(f"  RC04: {cfg.ARCHIVO_RC04.name}")
print("=" * 60)

respuesta = input("\nConfirmar configuracion? (s/n): ").strip().lower()
if respuesta != "s":
    print("Cancelado.")
    sys.exit(0)

import reporte_consolidado_completo
import reporte_consolidado_tarjeta
import reporte_comparacion_mora

print("\n" + "=" * 60)
print("REPORTE 1/3 — CONSOLIDADO COMPLETO (todas las carteras, para Abraham)")
print("=" * 60)
reporte_consolidado_completo.main(cfg)

print("\n" + "=" * 60)
print("REPORTE 2/3 — CONSOLIDADO TARJETA (solo Tarjeta, para Francelys)")
print("=" * 60)
reporte_consolidado_tarjeta.main(cfg)

print("\n" + "=" * 60)
print("REPORTE 3/3 — INCONSISTENCIAS > 31 DIAS (todas las carteras)")
print("=" * 60)
reporte_comparacion_mora.main(cfg)

print("\n" + "=" * 60)
print(f"COMPLETADO — {cfg.MES_ANALISIS}")
print(f"Archivos generados en: {cfg.DIR_RESULTADOS}")
print(f"  consolidado_completo_{cfg.SLUG}.xlsx   ← Abraham")
print(f"  consolidado_tarjeta_{cfg.SLUG}.xlsx    ← Francelys")
print(f"  inconsistencias_mora_{cfg.SLUG}.xlsx   ← SB / IDD")
print(f"  presentacion_{cfg.SLUG}.xlsx           ← SB / IDD")
print("=" * 60)
