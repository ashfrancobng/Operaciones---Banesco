"""
Fix rapido: actualiza la columna Numeros de Producto en la hoja
"Delta RC08 Nuevo vs Anterior" usando el catalogo por cartera.
No regenera todo el Excel — solo modifica esa hoja.
"""
import pandas as pd
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

_BASE = Path(__file__).parent

ARCHIVO_ENERO  = str(_BASE / "datos" / "RC02 Y RC04 ENERO 2024 - CONSOLIDADO.xlsx")
ARCHIVO_RC01   = str(_BASE / "datos" / "RC01 FEBRERO 2024.xlsx")
ARCHIVO_RC03   = str(_BASE / "datos" / "RC03 FEBRERO 2024.xlsx")
SALIDA         = str(_BASE / "resultados" / "validacion_v5.xlsx")

TIPOS_COMERCIAL   = {'C', 'D', 'M', 'R'}
TIPOS_CONSUMO_RC1 = {'O'}
TIPOS_HIPOTECARIA = {'H', 'A'}
TIPOS_TARJETA_RC1 = {'E', 'T'}

# ── Cargar catalogos ──────────────────────────────────────────────────────────
print("Cargando catalogos...")
rc01 = pd.read_excel(ARCHIVO_RC01, usecols=["Identificacion", "CodigoCredito", "TipodeCredito"])
rc01["Identificacion"] = rc01["Identificacion"].astype(str).str.strip()
rc01["CodigoCredito"]  = rc01["CodigoCredito"].astype(str).str.strip()
rc01["TipodeCredito"]  = rc01["TipodeCredito"].astype(str).str.strip().str.upper()

rc03 = pd.read_excel(ARCHIVO_RC03, usecols=["IDENTIFICACION", "CODIGO_CREDITO"])
rc03 = rc03.rename(columns={"IDENTIFICACION": "Identificacion", "CODIGO_CREDITO": "CodigoCredito"})
rc03["Identificacion"] = rc03["Identificacion"].astype(str).str.strip()
rc03["CodigoCredito"]  = rc03["CodigoCredito"].astype(str).str.strip()

enero_cat = pd.read_excel(ARCHIVO_ENERO, usecols=["Identificacion", "Credito", "ARCHIVO"])
enero_cat["Identificacion"] = enero_cat["Identificacion"].astype(str).str.strip()
enero_cat["Credito"]        = enero_cat["Credito"].astype(str).str.strip()
enero_cat["ARCHIVO"]        = enero_cat["ARCHIVO"].astype(str).str.strip().str.upper()

def agrupar(df_cat, col_id="Identificacion", col_prod="CodigoCredito"):
    return (
        df_cat.groupby(col_id)[col_prod]
        .apply(lambda x: ", ".join(sorted(set(str(v) for v in x.dropna()))))
        .reset_index()
        .rename(columns={col_prod: "Numeros de Producto"})
    )

def fallback_cat(archivo_filtro):
    sub = enero_cat[enero_cat["ARCHIVO"] == archivo_filtro]
    return (
        sub.groupby("Identificacion")["Credito"]
        .apply(lambda x: ", ".join(sorted(set(str(v) for v in x.dropna()))) + " (Fuente: Enero 2024)")
        .reset_index()
        .rename(columns={"Credito": "Numeros de Producto"})
    )

catalogo = {
    "Comercial":   agrupar(rc01[rc01["TipodeCredito"].isin(TIPOS_COMERCIAL)]),
    "Hipotecaria": agrupar(rc01[rc01["TipodeCredito"].isin(TIPOS_HIPOTECARIA)]),
    "Consumo":     pd.concat([
                       agrupar(rc01[rc01["TipodeCredito"].isin(TIPOS_CONSUMO_RC1)]),
                       agrupar(rc03)
                   ], ignore_index=True).groupby("Identificacion")["Numeros de Producto"]
                   .apply(lambda x: ", ".join(sorted(set(
                       c.strip() for e in x for c in e.split(",") if c.strip()
                   )))).reset_index(),
    "Tarjeta":     pd.concat([
                       agrupar(rc01[rc01["TipodeCredito"].isin(TIPOS_TARJETA_RC1)]),
                       agrupar(rc03)
                   ], ignore_index=True).groupby("Identificacion")["Numeros de Producto"]
                   .apply(lambda x: ", ".join(sorted(set(
                       c.strip() for e in x for c in e.split(",") if c.strip()
                   )))).reset_index(),
}
fallback = {
    "Comercial":   fallback_cat("RC02"),
    "Hipotecaria": fallback_cat("RC02"),
    "Consumo":     fallback_cat("RC02"),
    "Tarjeta":     fallback_cat("RC04"),
}

def buscar_producto(identificacion, cartera):
    cat = catalogo.get(cartera, pd.DataFrame())
    if not cat.empty:
        row = cat[cat["Identificacion"] == identificacion]
        if not row.empty:
            return row.iloc[0]["Numeros de Producto"]
    fb = fallback.get(cartera, pd.DataFrame())
    if not fb.empty:
        row = fb[fb["Identificacion"] == identificacion]
        if not row.empty:
            return row.iloc[0]["Numeros de Producto"]
    return "Sin registro en catalogo"

# ── Modificar Excel ───────────────────────────────────────────────────────────
print(f"Abriendo {SALIDA}...")
wb = load_workbook(SALIDA)
ws = wb["Delta RC08 Nuevo vs Anterior"]

# Encontrar columnas por header
headers = {cell.value: cell.column for cell in ws[1]}
print(f"  Columnas: {list(headers.keys())}")

col_id      = headers.get("Identificacion Deudor")
col_cartera = headers.get("Cartera RC08") or headers.get("Cartera")
col_prod    = headers.get("Numeros de Producto")

if not col_prod:
    # Agregar columna nueva al final
    col_prod = ws.max_column + 1
    ws.cell(row=1, column=col_prod, value="Numeros de Producto")
    header_cell = ws.cell(row=1, column=col_prod)
    header_cell.font = Font(bold=True, color="FFFFFF", name="Arial", size=10)
    header_cell.fill = PatternFill("solid", fgColor="1F4E79")
    header_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    from openpyxl.utils import get_column_letter
    ws.column_dimensions[get_column_letter(col_prod)].width = 50
    print(f"  Columna Numeros de Producto agregada en posicion {col_prod}")

print(f"  Actualizando {ws.max_row - 1} filas...")
for row in ws.iter_rows(min_row=2):
    identificacion = str(row[col_id - 1].value).strip() if row[col_id - 1].value else ""
    cartera        = str(row[col_cartera - 1].value).strip() if row[col_cartera - 1].value else ""
    if identificacion and cartera:
        producto = buscar_producto(identificacion, cartera)
        row[col_prod - 1].value = producto
        row[col_prod - 1].font = Font(name="Arial", size=9)
        row[col_prod - 1].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

wb.save(SALIDA)
print("Listo.")
