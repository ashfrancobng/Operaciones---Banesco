"""
Genera Excel de presentacion para Francely con los casos mas significativos.
"""
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

RUTA_INCONSISTENCIAS = r"C:\RC08\inconsistencias_mora.xlsx"
RUTA_SALIDA = r"C:\RC08\presentacion_inconsistencias.xlsx"

# ── Cargar datos ─────────────────────────────────────────────────────────────
df = pd.read_excel(RUTA_INCONSISTENCIAS, sheet_name="Inconsistencias")
df["fecha_rc08"] = pd.to_datetime(df["fecha_rc08"])

# ── Hoja 1: Resumen ejecutivo ────────────────────────────────────────────────
resumen = (
    df.groupby("cartera")
    .agg(
        cantidad_casos=("identificacion", "count"),
        diferencia_maxima=("diferencia", "max"),
        diferencia_promedio=("diferencia", "mean"),
        diferencia_minima=("diferencia", "min"),
    )
    .reset_index()
    .sort_values("diferencia_maxima", ascending=False)
)
resumen["diferencia_promedio"] = resumen["diferencia_promedio"].round(1)

total_row = pd.DataFrame([{
    "cartera": "TOTAL",
    "cantidad_casos": resumen["cantidad_casos"].sum(),
    "diferencia_maxima": resumen["diferencia_maxima"].max(),
    "diferencia_promedio": resumen["diferencia_promedio"].mean().round(1),
    "diferencia_minima": resumen["diferencia_minima"].min(),
}])
resumen = pd.concat([resumen, total_row], ignore_index=True)

# ── Hoja 2: Top 100 casos mas criticos ───────────────────────────────────────
top_casos = (
    df.sort_values("diferencia", ascending=False)
    .head(100)[["fecha_rc08", "identificacion", "cartera", "mora_rc08", "mora_mensual", "diferencia"]]
    .copy()
)
top_casos.columns = [
    "Fecha RC08", "Identificacion Deudor", "Cartera",
    "Mora RC08 (dias)", "Mora Mensual RC02/RC04 (dias)", "Diferencia (dias)"
]
top_casos["Fecha RC08"] = top_casos["Fecha RC08"].dt.strftime("%d/%m/%Y")

# ── Hoja 3: Casos criticos por cartera (top 25 por cartera) ──────────────────
top_por_cartera = (
    df.sort_values("diferencia", ascending=False)
    .groupby("cartera")
    .head(25)
    .sort_values(["cartera", "diferencia"], ascending=[True, False])
    [["fecha_rc08", "identificacion", "cartera", "mora_rc08", "mora_mensual", "diferencia"]]
    .copy()
)
top_por_cartera.columns = [
    "Fecha RC08", "Identificacion Deudor", "Cartera",
    "Mora RC08 (dias)", "Mora Mensual RC02/RC04 (dias)", "Diferencia (dias)"
]
top_por_cartera["Fecha RC08"] = top_por_cartera["Fecha RC08"].dt.strftime("%d/%m/%Y")

# ── Hoja 4: Resumen por fecha ────────────────────────────────────────────────
por_fecha = (
    df.groupby(["fecha_rc08", "cartera"])
    .agg(cantidad=("identificacion", "count"), diferencia_max=("diferencia", "max"))
    .reset_index()
    .sort_values(["fecha_rc08", "cartera"])
)
por_fecha["fecha_rc08"] = por_fecha["fecha_rc08"].dt.strftime("%d/%m/%Y")

# ── Escribir Excel ───────────────────────────────────────────────────────────
with pd.ExcelWriter(RUTA_SALIDA, engine="openpyxl") as writer:
    resumen.to_excel(writer, sheet_name="Resumen Ejecutivo", index=False)
    top_casos.to_excel(writer, sheet_name="Top 100 Casos Criticos", index=False)
    top_por_cartera.to_excel(writer, sheet_name="Top 25 por Cartera", index=False)
    por_fecha.to_excel(writer, sheet_name="Casos por Fecha", index=False)

# ── Aplicar formato ──────────────────────────────────────────────────────────
wb = load_workbook(RUTA_SALIDA)

AZUL_HEADER = "1F4E79"
AZUL_CLARO  = "D6E4F0"
ROJO        = "C00000"
NARANJA     = "FF6600"
BLANCO      = "FFFFFF"
GRIS        = "F2F2F2"

thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)

def formato_hoja(ws, anchos):
    # Header
    for cell in ws[1]:
        cell.font = Font(bold=True, color=BLANCO, name="Arial", size=10)
        cell.fill = PatternFill("solid", fgColor=AZUL_HEADER)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    ws.row_dimensions[1].height = 35

    # Datos con filas alternas
    for i, row in enumerate(ws.iter_rows(min_row=2), start=2):
        color = GRIS if i % 2 == 0 else BLANCO
        for cell in row:
            cell.fill = PatternFill("solid", fgColor=color)
            cell.font = Font(name="Arial", size=9)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border

    # Anchos de columna
    for col_idx, ancho in enumerate(anchos, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = ancho

    ws.freeze_panes = "A2"

# Resumen Ejecutivo
ws = wb["Resumen Ejecutivo"]
formato_hoja(ws, [18, 18, 18, 18, 18])
# Fila TOTAL en negrita
ultima = ws.max_row
for cell in ws[ultima]:
    cell.font = Font(bold=True, name="Arial", size=10, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor=AZUL_HEADER)

# Top 100
ws = wb["Top 100 Casos Criticos"]
formato_hoja(ws, [14, 22, 14, 18, 26, 16])
# Colorear diferencias muy altas en rojo
for row in ws.iter_rows(min_row=2):
    dif_cell = row[5]
    try:
        val = float(dif_cell.value)
        if val >= 300:
            dif_cell.fill = PatternFill("solid", fgColor=ROJO)
            dif_cell.font = Font(bold=True, color=BLANCO, name="Arial", size=9)
        elif val >= 150:
            dif_cell.fill = PatternFill("solid", fgColor=NARANJA)
            dif_cell.font = Font(bold=True, color=BLANCO, name="Arial", size=9)
    except (TypeError, ValueError):
        pass

# Top 25 por Cartera
ws = wb["Top 25 por Cartera"]
formato_hoja(ws, [14, 22, 14, 18, 26, 16])

# Casos por Fecha
ws = wb["Casos por Fecha"]
formato_hoja(ws, [14, 16, 16, 16])

wb.save(RUTA_SALIDA)
print(f"Archivo guardado en: {RUTA_SALIDA}")
print(f"\nContenido:")
print(f"  - Hoja 'Resumen Ejecutivo': totales por cartera")
print(f"  - Hoja 'Top 100 Casos Criticos': los 100 deudores con mayor diferencia")
print(f"  - Hoja 'Top 25 por Cartera': los 25 peores casos de cada cartera")
print(f"  - Hoja 'Casos por Fecha': cantidad de inconsistencias por dia")
