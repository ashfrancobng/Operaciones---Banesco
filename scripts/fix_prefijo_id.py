"""
Parche: corrige clientes con prefijo de documento distinto entre RC08 y RC01/RC03.
- Busca por la parte numerica del ID
- Corrige la Identificacion con el prefijo oficial de RC01/RC03
- Rellena los productos sin nota adicional
"""
import pandas as pd
from pathlib import Path
from openpyxl import load_workbook

BASE         = Path(r"C:\RC08\MARZO 2024")
DETALLE      = Path(r"C:\RC08\resultados\inconsistencias_mora_marzo2024.xlsx")
PRESENTACION = Path(r"C:\RC08\resultados\presentacion_marzo2024.xlsx")

TIPOS_COMERCIAL   = {'C', 'D', 'M', 'R'}
TIPOS_CONSUMO     = {'O'}
TIPOS_HIPOTECARIA = {'H', 'A'}
TIPOS_TARJETA     = {'E', 'T'}

# ── Cargar RC01/RC03 con clave numerica ───────────────────────────────────────
rc01 = pd.read_excel(BASE / "RC01 FEBRERO 2024 (1).xlsx",
                     usecols=["Identificacion", "CodigoCredito", "TipodeCredito"])
rc01["Identificacion"] = rc01["Identificacion"].astype(str).str.strip()
rc01["CodigoCredito"]  = rc01["CodigoCredito"].astype(str).str.strip()
rc01["TipodeCredito"]  = rc01["TipodeCredito"].astype(str).str.strip().str.upper()
rc01["id_num"]         = rc01["Identificacion"].str.extract(r"(\d+)")[0]

rc03 = pd.read_excel(BASE / "RC03 FEBRERO 2024 (1).xlsx",
                     usecols=["IDENTIFICACION", "CODIGO_CREDITO"])
rc03["IDENTIFICACION"] = rc03["IDENTIFICACION"].astype(str).str.strip()
rc03["CODIGO_CREDITO"] = rc03["CODIGO_CREDITO"].astype(str).str.strip()
rc03["id_num"]         = rc03["IDENTIFICACION"].str.extract(r"(\d+)")[0]

# Mapa id_num -> Identificacion oficial (primer match en RC01, luego RC03)
id_oficial_rc01 = rc01.drop_duplicates("id_num").set_index("id_num")["Identificacion"].to_dict()
id_oficial_rc03 = rc03.drop_duplicates("id_num").set_index("id_num")["IDENTIFICACION"].to_dict()

def id_correcto(id_num):
    """Devuelve el Identificacion oficial segun RC01 o RC03."""
    return id_oficial_rc01.get(id_num) or id_oficial_rc03.get(id_num)

def productos_por_cartera_num(id_num, cartera):
    """Busca productos por numero de ID y cartera."""
    if cartera == "Tarjeta":
        m1 = rc01[(rc01["id_num"] == id_num) & rc01["TipodeCredito"].isin(TIPOS_TARJETA)]
        m3 = rc03[rc03["id_num"] == id_num]
        codigos = set(m1["CodigoCredito"]) | set(m3["CODIGO_CREDITO"])
    elif cartera == "Comercial":
        m = rc01[(rc01["id_num"] == id_num) & rc01["TipodeCredito"].isin(TIPOS_COMERCIAL)]
        codigos = set(m["CodigoCredito"])
    elif cartera == "Consumo":
        m = rc01[(rc01["id_num"] == id_num) & rc01["TipodeCredito"].isin(TIPOS_CONSUMO)]
        codigos = set(m["CodigoCredito"])
    elif cartera == "Hipotecaria":
        m = rc01[(rc01["id_num"] == id_num) & rc01["TipodeCredito"].isin(TIPOS_HIPOTECARIA)]
        codigos = set(m["CodigoCredito"])
    else:
        codigos = set()
    return ", ".join(sorted(codigos)) if codigos else None

def parchear(wb):
    fixes = 0
    for ws in wb.worksheets:
        col_id = col_cartera = col_prod = None
        for cell in ws[1]:
            if cell.value == "Identificacion Deudor": col_id      = cell.column
            if cell.value == "Cartera":               col_cartera = cell.column
            if cell.value == "Numeros de Producto":   col_prod    = cell.column
        if not all([col_id, col_cartera, col_prod]):
            continue
        for row in ws.iter_rows(min_row=2):
            prod_cell = row[col_prod - 1]
            val = str(prod_cell.value) if prod_cell.value else ""
            if "Sin registro en catalogo" not in val and "(ID normalizado)" not in val:
                continue
            cliente = str(row[col_id - 1].value).strip()
            cartera = str(row[col_cartera - 1].value).strip()
            id_num  = "".join(filter(str.isdigit, cliente))
            if not id_num:
                continue
            prod       = productos_por_cartera_num(id_num, cartera)
            id_oficial = id_correcto(id_num)
            if prod and id_oficial:
                row[col_id   - 1].value = id_oficial   # corregir prefijo
                row[col_prod - 1].value = prod          # productos sin nota
                fixes += 1
                print(f"  [{ws.title}] {cliente} -> {id_oficial} ({cartera}): {prod}")
            elif prod and not id_oficial:
                row[col_prod - 1].value = prod
                fixes += 1
                print(f"  [{ws.title}] {cliente} ({cartera}): {prod} [ID sin corrección]")
    return fixes

for archivo in [DETALLE, PRESENTACION]:
    print(f"\nParcheando {archivo.name}...")
    wb = load_workbook(archivo)
    n = parchear(wb)
    wb.save(archivo)
    print(f"  {n} celda(s) corregida(s)")

print("\nListo.")
