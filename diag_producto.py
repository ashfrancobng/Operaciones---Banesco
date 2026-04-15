"""
Busca si 001-0192299-5 y su producto aparecen en el reporte de marzo generado.
"""
import pandas as pd
from pathlib import Path

ID      = "001-0192299-5"
SALIDA  = Path(r"C:\RC08\resultados\inconsistencias_mora_marzo2024.xlsx")

f = open(r"C:\RC08\resultados\diag_producto.txt", "w", encoding="utf-8")

def log(msg=""):
    print(msg)
    f.write(str(msg) + "\n")

if not SALIDA.exists():
    log(f"Archivo no encontrado: {SALIDA}")
    log("Corre primero comparacion_mora_marzo2024.py")
    f.close()
    exit()

df = pd.read_excel(SALIDA, sheet_name="Inconsistencias")
df.columns = df.columns.str.strip()
df["Identificacion Deudor"] = df["Identificacion Deudor"].astype(str).str.strip()

filas = df[df["Identificacion Deudor"] == ID]

log(f"ID buscado: {ID}")
log(f"Total filas en reporte: {len(df):,}")
log(f"Filas para este cliente: {len(filas)}")
log()

if filas.empty:
    log("El cliente NO aparece en el reporte de inconsistencias de Marzo.")
    log("Razon: sus diferencias en Consumo nunca superan 31 dias (max ~19 dias).")
else:
    log(filas.to_string(index=False))

f.close()
