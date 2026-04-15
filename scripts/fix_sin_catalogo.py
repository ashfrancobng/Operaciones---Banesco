"""
Parche: corrige celdas 'Sin registro en catalogo' en los Excel ya generados.
- Comercial (1 caso): cliente esta en RC03 -> rellena con sus productos de RC03
- Consumo y Tarjeta:  se dejan como estan (genuinamente sin catalogo)
"""
import pandas as pd
from pathlib import Path
from openpyxl import load_workbook

BASE_MARZO      = Path(r"C:\RC08\MARZO 2024")
BASE_RESULTADOS = Path(r"C:\RC08\resultados")

DETALLE      = str(BASE_RESULTADOS / "inconsistencias_mora_marzo2024.xlsx")
PRESENTACION = str(BASE_RESULTADOS / "presentacion_marzo2024.xlsx")

# ── Construir catalogo RC03 para fallback Comercial ───────────────────────────
rc03 = pd.read_excel(BASE_MARZO / "RC03 FEBRERO 2024 (1).xlsx",
                     usecols=["IDENTIFICACION", "CODIGO_CREDITO"])
rc03["IDENTIFICACION"] = rc03["IDENTIFICACION"].astype(str).str.strip()
rc03["CODIGO_CREDITO"] = rc03["CODIGO_CREDITO"].astype(str).str.strip()

catalogo_rc03 = (
    rc03.groupby("IDENTIFICACION")["CODIGO_CREDITO"]
    .apply(lambda x: ", ".join(sorted(set(x.dropna()))) + " (Fuente: RC03)")
    .to_dict()
)

def col_idx(ws, nombre):
    """Devuelve el indice (1-based) de la columna con ese encabezado."""
    for cell in ws[1]:
        if cell.value and str(cell.value).strip() == nombre:
            return cell.column
    return None

def parchear_hoja(ws, cartera_fix="Comercial"):
    """Reemplaza 'Sin registro en catalogo' en filas de cartera_fix si hay producto en RC03."""
    col_id      = col_idx(ws, "Identificacion Deudor")
    col_cartera = col_idx(ws, "Cartera")
    col_prod    = col_idx(ws, "Numeros de Producto")

    if not all([col_id, col_cartera, col_prod]):
        print(f"  [{ws.title}] No se encontraron las columnas necesarias, omitiendo.")
        return 0

    fixes = 0
    for row in ws.iter_rows(min_row=2):
        if (row[col_cartera - 1].value == cartera_fix and
                row[col_prod - 1].value == "Sin registro en catalogo"):
            cliente = str(row[col_id - 1].value).strip()
            if cliente in catalogo_rc03:
                row[col_prod - 1].value = catalogo_rc03[cliente]
                fixes += 1
    return fixes

# ── Parchear detalle ──────────────────────────────────────────────────────────
print("Parcheando detalle...")
wb = load_workbook(DETALLE)
total = 0
for nombre in wb.sheetnames:
    n = parchear_hoja(wb[nombre])
    if n:
        print(f"  [{nombre}] {n} celda(s) corregida(s)")
        total += n
wb.save(DETALLE)
print(f"  Total corregido en detalle: {total}")

# ── Parchear presentacion ─────────────────────────────────────────────────────
print("\nParcheando presentacion...")
wb = load_workbook(PRESENTACION)
total = 0
for nombre in wb.sheetnames:
    n = parchear_hoja(wb[nombre])
    if n:
        print(f"  [{nombre}] {n} celda(s) corregida(s)")
        total += n
wb.save(PRESENTACION)
print(f"  Total corregido en presentacion: {total}")

print("\nListo. Los archivos han sido actualizados.")
