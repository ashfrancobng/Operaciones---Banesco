"""
Genera analisis_completo.xlsx y actualiza presentacion_v3.xlsx con fila TOTAL.
"""

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.formatting.rule import CellIsRule

AZUL  = "1F4E79"
BLANC = "FFFFFF"
GRIS  = "F2F2F2"
thin  = Side(style="thin", color="BFBFBF")
borde = Border(left=thin, right=thin, top=thin, bottom=thin)

# ── 1. Actualizar presentacion_v3: fila TOTAL en Casos por Fecha ─────────────

print("Actualizando presentacion_v3.xlsx...")
wb_pres = load_workbook(r"C:\RC08\presentacion_v3.xlsx")
ws_f = wb_pres["Casos por Fecha"]

# Remover TOTAL previo si existe
ultima = ws_f.max_row
if ws_f.cell(row=ultima, column=1).value == "TOTAL FEBRERO 2024":
    ws_f.delete_rows(ultima)

data = [r for r in ws_f.iter_rows(min_row=2, values_only=True)
        if r[0] != "TOTAL FEBRERO 2024"]
total_cant = sum(r[2] for r in data if isinstance(r[2], (int, float)))
max_dif    = max(r[3] for r in data if isinstance(r[3], (int, float)))

ft = ws_f.max_row + 1
for col, val in enumerate(["TOTAL FEBRERO 2024", "TODAS", total_cant, max_dif], 1):
    c = ws_f.cell(row=ft, column=col, value=val)
    c.font = Font(bold=True, color=BLANC, name="Arial", size=10)
    c.fill = PatternFill("solid", fgColor=AZUL)
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border = borde

wb_pres.save(r"C:\RC08\presentacion_v3.xlsx")
print(f"  TOTAL: {total_cant:,} casos")

# ── 2. Cargar datos ──────────────────────────────────────────────────────────

print("\nCargando datos...")
df = pd.read_excel(r"C:\RC08\inconsistencias_mora_v3.xlsx", sheet_name="Inconsistencias")
df["Fecha RC08"] = pd.to_datetime(df["Fecha RC08"]).dt.strftime("%d/%m/%Y")
df = df.sort_values(["Fecha RC08","Cartera","Diferencia (dias)"], ascending=[True,True,False])
df = df[["Fecha RC08","Cartera","Identificacion Deudor",
         "Mora RC08 (dias)","Mora Max Enero (dias)","Diferencia (dias)","Fuente Referencia"]]
print(f"  {len(df):,} registros")

# ── 3. Resumen por fecha ─────────────────────────────────────────────────────

resumen = (
    df.groupby(["Fecha RC08","Cartera"])
    .agg(
        Casos=("Identificacion Deudor","count"),
        Dif_Max=("Diferencia (dias)","max"),
        Dif_Prom=("Diferencia (dias)","mean"),
    )
    .reset_index()
)
resumen["Dif_Prom"] = resumen["Dif_Prom"].round(1)
total_row = pd.DataFrame([{
    "Fecha RC08": "TOTAL FEBRERO 2024", "Cartera": "TODAS",
    "Casos": resumen["Casos"].sum(),
    "Dif_Max": resumen["Dif_Max"].max(),
    "Dif_Prom": round(resumen["Dif_Prom"].mean(), 1),
}])
resumen = pd.concat([resumen, total_row], ignore_index=True)
resumen.columns = ["Fecha RC08","Cartera","Cantidad de Casos",
                   "Diferencia Maxima (dias)","Diferencia Promedio (dias)"]

# ── 4. Escribir Excel ────────────────────────────────────────────────────────

SALIDA = r"C:\RC08\analisis_completo.xlsx"
print(f"\nEscribiendo {SALIDA}...")

with pd.ExcelWriter(SALIDA, engine="openpyxl") as writer:
    df.to_excel(writer, sheet_name="Casos > 31 dias", index=False)

print("  Datos escritos. Aplicando formato...")
wb = load_workbook(SALIDA)
ws = wb["Casos > 31 dias"]

# Encabezado
anchos = [14, 14, 22, 18, 22, 16, 16]
for i, cell in enumerate(ws[1]):
    cell.font = Font(bold=True, color=BLANC, name="Arial", size=10)
    cell.fill = PatternFill("solid", fgColor=AZUL)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = borde
    ws.column_dimensions[get_column_letter(i+1)].width = anchos[i]
ws.row_dimensions[1].height = 35
ws.freeze_panes = "A2"

# Formato condicional en columna F (Diferencia) — sin iterar filas
rango = f"F2:F{ws.max_row}"
ws.conditional_formatting.add(rango, CellIsRule(
    operator="greaterThan", formula=["365"],
    fill=PatternFill(bgColor="FFC7CE"),
    font=Font(bold=True, color="9C0006", name="Arial", size=9)
))
ws.conditional_formatting.add(rango, CellIsRule(
    operator="between", formula=["181","365"],
    fill=PatternFill(bgColor="FFCC99"),
    font=Font(color="833C00", name="Arial", size=9)
))
ws.conditional_formatting.add(rango, CellIsRule(
    operator="between", formula=["91","180"],
    fill=PatternFill(bgColor="FFEB9C"),
    font=Font(color="9C5700", name="Arial", size=9)
))
ws.conditional_formatting.add(rango, CellIsRule(
    operator="greaterThan", formula=["31"],
    fill=PatternFill(bgColor="C6EFCE"),
    font=Font(color="276221", name="Arial", size=9)
))

print("  Colores aplicados.")

# ── Hoja Resumen por Fecha ───────────────────────────────────────────────────

ws2 = wb.create_sheet("Resumen por Fecha")
for r_idx, row in enumerate(dataframe_to_rows(resumen, index=False, header=True), 1):
    es_total = (r_idx == len(resumen) + 1)
    es_header = (r_idx == 1)
    for c_idx, val in enumerate(row, 1):
        c = ws2.cell(row=r_idx, column=c_idx, value=val)
        c.border = borde
        c.alignment = Alignment(horizontal="center", vertical="center")
        if es_header or es_total:
            c.font = Font(bold=True, color=BLANC, name="Arial", size=10)
            c.fill = PatternFill("solid", fgColor=AZUL)
        else:
            c.font = Font(name="Arial", size=9)
            c.fill = PatternFill("solid", fgColor=GRIS if r_idx % 2 == 0 else BLANC)

for i, w in enumerate([18,14,18,22,24], 1):
    ws2.column_dimensions[get_column_letter(i)].width = w
ws2.row_dimensions[1].height = 35
ws2.freeze_panes = "A2"

# ── Hoja Leyenda ─────────────────────────────────────────────────────────────

ws3 = wb.create_sheet("Leyenda")
ws3.column_dimensions["A"].width = 35
ws3.column_dimensions["B"].width = 45

ws3.merge_cells("A1:B1")
c = ws3["A1"]
c.value = "LEYENDA DE COLORES — Columna 'Diferencia (dias)'"
c.font = Font(name="Arial", size=12, bold=True, color=BLANC)
c.fill = PatternFill("solid", fgColor=AZUL)
c.alignment = Alignment(horizontal="center", vertical="center")
ws3.row_dimensions[1].height = 30

encab = [("Color / Rango","Significado")]
filas_ley = [
    ("Verde  (32 – 90 dias)",    "C6EFCE","276221", "Diferencia moderada"),
    ("Amarillo  (91 – 180 dias)","FFEB9C","9C5700", "Diferencia significativa"),
    ("Naranja  (181 – 365 dias)","FFCC99","833C00", "Diferencia alta"),
    ("Rojo  (mas de 365 dias)",  "FFC7CE","9C0006", "Diferencia critica"),
]
for i, (e1, e2) in enumerate(encab, 2):
    ws3.cell(row=i, column=1, value=e1).font = Font(bold=True, name="Arial", size=10)
    ws3.cell(row=i, column=2, value=e2).font = Font(bold=True, name="Arial", size=10)

for i, (nombre, bg, fg, desc) in enumerate(filas_ley, 3):
    c1 = ws3.cell(row=i, column=1, value=nombre)
    c1.font = Font(bold=True, name="Arial", size=10, color=fg)
    c1.fill = PatternFill("solid", fgColor=bg)
    c1.alignment = Alignment(horizontal="left", vertical="center")
    c1.border = borde
    c2 = ws3.cell(row=i, column=2, value=desc)
    c2.font = Font(name="Arial", size=10)
    c2.alignment = Alignment(horizontal="left", vertical="center")
    c2.border = borde
    ws3.row_dimensions[i].height = 25

# Reordenar hojas: Leyenda, Resumen, Datos
wb._sheets = [ws3, ws2, ws]
wb.save(SALIDA)

print(f"\n{'='*50}")
print(f"Listo.")
print(f"  presentacion_v3.xlsx   — TOTAL agregado en Casos por Fecha")
print(f"  analisis_completo.xlsx — 3 hojas:")
print(f"    1. Leyenda           — colores explicados")
print(f"    2. Resumen por Fecha — totales por dia y cartera")
print(f"    3. Casos > 31 dias   — {len(df):,} registros con colores")
